# Genera el proyecto Power BI (formato PBIP: modelo TMDL + reporte PBIR) del dashboard de ventas.
# Uso: python scripts/crear_dashboard_powerbi.py   -> dashboard/powerbi/VENTAS.pbip (abrir con Power BI Desktop)
import json, shutil, uuid
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
OUT = RAIZ / 'dashboard' / 'powerbi'
NOMBRE = 'VENTAS'
SM = OUT / f'{NOMBRE}.SemanticModel'
RP = OUT / f'{NOMBRE}.Report'
if (RP / 'definition' / 'pages').exists():
    shutil.rmtree(RP / 'definition' / 'pages')   # se rehacen las paginas; se conserva la cache de datos (.pbi)
(SM / 'definition' / 'tables').mkdir(parents=True, exist_ok=True)
(RP / 'definition' / 'pages').mkdir(parents=True, exist_ok=True)

def w(path, text):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text, encoding='utf-8')

def wj(path, obj):
    w(path, json.dumps(obj, ensure_ascii=False, indent=2))

# ------------------------------------------------------------------ PBIP
wj(OUT / f'{NOMBRE}.pbip', {
    "$schema": "https://developer.microsoft.com/json-schemas/fabric/pbip/pbipProperties/1.0.0/schema.json",
    "version": "1.0", "artifacts": [{"report": {"path": f"{NOMBRE}.Report"}}],
    "settings": {"enableAutoRecovery": True}})

# ------------------------------------------------------------------ MODELO (TMDL)
wj(SM / 'definition.pbism', {"version": "4.2", "settings": {}})
w(SM / 'definition' / 'database.tmdl', 'database\n\tcompatibilityLevel: 1600\n')

carpeta = str(RAIZ).replace('\\', '\\\\') + '\\\\'
w(SM / 'definition' / 'expressions.tmdl',
  f'expression CarpetaProyecto = "{str(RAIZ)}\\" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]\n'
  '\tlineageTag: ' + str(uuid.uuid4()) + '\n\n\tannotation PBI_ResultType = Text\n')

def col(nombre, tipo, fmt=None, oculto=False, orden=None, resumen='none'):
    s = f"\n\tcolumn {q(nombre)}\n\t\tdataType: {tipo}\n"
    if fmt: s += f"\t\tformatString: {fmt}\n"
    if oculto: s += "\t\tisHidden\n"
    if orden: s += f"\t\tsortByColumn: {q(orden)}\n"
    s += f"\t\tsummarizeBy: {resumen}\n\t\tsourceColumn: {nombre}\n"
    return s

def q(n):
    return f"'{n}'" if (' ' in n or not n.replace('_', '').isalnum()) else n

def medida(nombre, dax, fmt=None, carpeta_m=None):
    dax = dax.strip()
    if '\n' in dax:
        cuerpo = '\n'.join('\t\t\t' + l for l in dax.split('\n'))
        s = f"\n\tmeasure {q(nombre)} = ```\n{cuerpo}\n\t\t\t```\n"
    else:
        s = f"\n\tmeasure {q(nombre)} = {dax}\n"
    if fmt: s += f"\t\tformatString: {fmt}\n"
    if carpeta_m: s += f"\t\tdisplayFolder: {carpeta_m}\n"
    return s

def particion(tabla, m):
    cuerpo = '\n'.join('\t\t\t\t' + l for l in m.strip().split('\n'))
    return f"\n\tpartition {q(tabla)} = m\n\t\tmode: import\n\t\tsource =\n{cuerpo}\n"

def sql(tabla, pasos=''):
    return f'''let
    Origen = Sql.Database("localhost", "DW_Andina"),
    Tabla = Origen{{[Schema="dbo",Item="{tabla}"]}}[Data]{pasos}
in
    Resultado'''

def csv(rel, tipos, pasos=''):
    t = ', '.join('{"%s", %s}' % (c, ty) for c, ty in tipos)
    return f'''let
    Origen = Csv.Document(File.Contents(CarpetaProyecto & "{rel}"), [Delimiter=";", Encoding=65001, QuoteStyle=QuoteStyle.Csv]),
    Encabezados = Table.PromoteHeaders(Origen, [PromoteAllScalars=true]),
    Tipos = Table.TransformColumnTypes(Encabezados, {{{t}}}, "en-US"){pasos}
in
    Resultado'''

tablas = {}

# --- DimTiempo (se agregan Periodo, AnioMes y Temporada en Power Query)
tablas['DimTiempo'] = ("table DimTiempo\n"
    + col('TiempoKey', 'int64', oculto=True) + col('Fecha', 'dateTime', 'dd/mm/yyyy')
    + col('Anio', 'int64', '0') + col('Mes', 'int64', '0') + col('NombreMes', 'string', orden='Mes')
    + col('AnioMes', 'int64', '0', oculto=True) + col('Periodo', 'string', orden='AnioMes') + col('Temporada', 'string')
    + particion('DimTiempo', sql('DimTiempo', ''',
    Periodo = Table.SelectRows(Tabla, each [Anio] <= 2025),   // solo los años con ventas (2023-2025)
    ConAnioMes = Table.AddColumn(Periodo, "AnioMes", each [Anio] * 100 + [Mes], Int64.Type),
    ConPeriodo = Table.AddColumn(ConAnioMes, "Periodo", each Text.From([Anio]) & "-" & Text.PadStart(Text.From([Mes]), 2, "0"), type text),
    ConTemporada = Table.AddColumn(ConPeriodo, "Temporada", each if [EsCampana] then "CAMPAÑA NOV-DIC" else "REGULAR", type text),
    Resultado = Table.SelectColumns(ConTemporada, {"TiempoKey", "Fecha", "Anio", "Mes", "NombreMes", "AnioMes", "Periodo", "Temporada"})''')))

tablas['DimProducto'] = ("table DimProducto\n"
    + col('ProductoKey', 'int64', oculto=True) + col('Nombre', 'string') + col('Categoria', 'string')
    + particion('DimProducto', sql('DimProducto', ''',
    Resultado = Table.SelectColumns(Tabla, {"ProductoKey", "Nombre", "Categoria"})''')))

tablas['DimSede'] = ("table DimSede\n"
    + col('SedeKey', 'int64', oculto=True) + col('Sede', 'string') + col('Region', 'string')
    + particion('DimSede', sql('DimSede', ''',
    Resultado = Table.SelectColumns(Tabla, {"SedeKey", "Sede", "Region"})''')))

tablas['DimCliente'] = ("table DimCliente\n"
    + col('ClienteKey', 'int64', oculto=True) + col('Segmento', 'string')
    + particion('DimCliente', sql('DimCliente', ''',
    Resultado = Table.SelectColumns(Tabla, {"ClienteKey", "Segmento"})''')))

kpi_fold = 'KPI'
tablas['FactVentas'] = ("table FactVentas\n"
    + medida('Ventas Totales', 'SUM(FactVentas[Importe])', '"S/ "#,0')
    + medida('Unidades', 'SUM(FactVentas[Cantidad])', '#,0')
    + medida('Precio Promedio', 'DIVIDE([Ventas Totales], [Unidades])', '"S/ "0.00')
    + medida('Ventas 2025', 'CALCULATE([Ventas Totales], DimTiempo[Anio] = 2025)', '"S/ "#,0', kpi_fold)
    + medida('Ventas 2024', 'CALCULATE([Ventas Totales], DimTiempo[Anio] = 2024)', '"S/ "#,0', kpi_fold)
    + medida('Meta Ventas 2025', '[Ventas 2024] * 1.05', '"S/ "#,0', kpi_fold)
    + medida('KPI Crecimiento', 'DIVIDE([Ventas 2025], [Ventas 2024]) - 1', '0.00%', kpi_fold)
    + medida('KPI Cumplimiento Meta', 'DIVIDE([Ventas 2025], [Meta Ventas 2025])', '0.0%', kpi_fold)
    + medida('KPI Precio 2025', 'DIVIDE([Ventas 2025], CALCULATE([Unidades], DimTiempo[Anio] = 2025))', '"S/ "0.00', kpi_fold)
    + medida('Estado Crecimiento', 'IF([KPI Crecimiento] >= 0.05, "✔ CUMPLE · meta ≥ +5 %", "✖ NO CUMPLE · meta ≥ +5 %")', None, kpi_fold)
    + medida('Estado Cumplimiento', 'IF([KPI Cumplimiento Meta] >= 1, "✔ CUMPLE · meta 100 %", "✖ NO CUMPLE · meta 100 %")', None, kpi_fold)
    + medida('Estado Precio', 'IF([KPI Precio 2025] >= 24, "✔ CUMPLE · meta ≥ S/ 24,00", "✖ NO CUMPLE · meta ≥ S/ 24,00")', None, kpi_fold)
    + medida('Color Crecimiento', 'IF([KPI Crecimiento] >= 0.05, "#2E7D32", "#C62828")', None, kpi_fold)
    + medida('Color Cumplimiento', 'IF([KPI Cumplimiento Meta] >= 1, "#2E7D32", "#C62828")', None, kpi_fold)
    + medida('Color Precio', 'IF([KPI Precio 2025] >= 24, "#2E7D32", "#C62828")', None, kpi_fold)
    + medida('KPI Cumplidos', '''VAR n = INT([KPI Crecimiento] >= 0.05) + INT([KPI Cumplimiento Meta] >= 1) + INT([KPI Precio 2025] >= 24)
RETURN n & " de 3 KPI cumplidos"''', None, kpi_fold)
    + col('TiempoKey', 'int64', oculto=True) + col('ProductoKey', 'int64', oculto=True)
    + col('ClienteKey', 'int64', oculto=True) + col('SedeKey', 'int64', oculto=True)
    + col('VentaID', 'int64', oculto=True) + col('Cantidad', 'int64', '#,0', oculto=True)
    + col('Importe', 'double', '"S/ "#,0.00', oculto=True)
    + particion('FactVentas', sql('FactVentas', ''',
    SoloPeriodo = Table.SelectRows(Tabla, each [TiempoKey] < 20260101),   // solo 2023-2025 (excluye ventas de prueba)
    Resultado = Table.TransformColumnTypes(Table.SelectColumns(SoloPeriodo, {"TiempoKey", "ProductoKey", "ClienteKey", "SedeKey", "VentaID", "Cantidad", "Importe"}), {{"Importe", type number}})''')))

# --- Resultados de Spark (CSV generados por el notebook)
tablas['Spark Top10'] = ("table 'Spark Top10'\n"
    + medida('Ventas Producto', "SUM('Spark Top10'[Ventas_S])", '"S/ "#,0')
    + col('Nombre', 'string') + col('Categoria', 'string') + col('Ventas_S', 'double', oculto=True) + col('Puesto', 'int64', oculto=True)
    + particion('Spark Top10', csv('resultados\\spark\\spark_ranking_productos.csv',
        [('Ventas_S', 'type number'), ('Unidades', 'Int64.Type'), ('Puesto', 'Int64.Type')], ''',
    Top = Table.SelectRows(Tipos, each [Puesto] <= 10),
    Resultado = Table.SelectColumns(Top, {"Nombre", "Categoria", "Ventas_S", "Puesto"})''')))

tablas['Spark Estacionalidad'] = ("table 'Spark Estacionalidad'\n"
    + medida('Venta Promedio Mes', "SUM('Spark Estacionalidad'[VentaPromedioMes])", '"S/ "#,0')
    + col('Mes', 'int64', '0', oculto=True) + col('NombreMes', 'string', orden='Mes') + col('VentaPromedioMes', 'double', oculto=True)
    + particion('Spark Estacionalidad', csv('resultados\\spark\\spark_estacionalidad.csv',
        [('Mes', 'Int64.Type'), ('VentaPromedioMes', 'type number')], ''',
    Resultado = Table.SelectColumns(Tipos, {"Mes", "NombreMes", "VentaPromedioMes"})''')))

tablas['Spark Escalabilidad'] = ("table 'Spark Escalabilidad'\n"
    + medida('Tiempo ms', "AVERAGE('Spark Escalabilidad'[TiempoPromedio_ms])", '#,0')
    + col('Volumen', 'string', orden='Filas') + col('Filas', 'int64', '#,0', oculto=True)
    + col('Nucleos', 'string', orden='Particiones') + col('Particiones', 'int64', '0', oculto=True) + col('TiempoPromedio_ms', 'double', oculto=True)
    + particion('Spark Escalabilidad', csv('resultados\\spark\\spark_escalabilidad.csv',
        [('Factor', 'Int64.Type'), ('Filas', 'Int64.Type'), ('Particiones', 'Int64.Type'), ('TiempoPromedio_ms', 'type number')], ''',
    ConVolumen = Table.AddColumn(Tipos, "Volumen", each Number.ToText([Filas] / 1000000, "0.0", "es-PE") & " M filas", type text),
    ConNucleos = Table.AddColumn(ConVolumen, "Nucleos", each Text.From([Particiones]) & " núcleos", type text),
    Resultado = Table.SelectColumns(ConNucleos, {"Volumen", "Filas", "Nucleos", "Particiones", "TiempoPromedio_ms"})''')))

tablas['MongoDB Satisfaccion'] = ("table 'MongoDB Satisfaccion'\n"
    + medida('Calificacion Promedio', "AVERAGE('MongoDB Satisfaccion'[CalificacionPromedio])", '0.00')
    + medida('% Reclamos', "DIVIDE(SUM('MongoDB Satisfaccion'[Reclamos]), SUM('MongoDB Satisfaccion'[Comentarios]))", '0.0%')
    + col('Sede', 'string') + col('Region', 'string') + col('Comentarios', 'int64', oculto=True)
    + col('CalificacionPromedio', 'double', oculto=True) + col('Reclamos', 'int64', oculto=True)
    + particion('MongoDB Satisfaccion', csv('resultados\\mongodb\\satisfaccion_por_sede.csv',
        [('Comentarios', 'Int64.Type'), ('CalificacionPromedio', 'type number'), ('Reclamos', 'Int64.Type')], ''',
    Resultado = Table.SelectColumns(Tipos, {"Sede", "Region", "Comentarios", "CalificacionPromedio", "Reclamos"})''')))

for viejo in (SM / 'definition' / 'tables').glob('*.tmdl'):
    viejo.unlink()   # borra tablas automaticas de fechas que crea Power BI
for nombre, txt in tablas.items():
    w(SM / 'definition' / 'tables' / f'{nombre}.tmdl', txt)

rels = [('FactVentas', 'TiempoKey', 'DimTiempo', 'TiempoKey'), ('FactVentas', 'ProductoKey', 'DimProducto', 'ProductoKey'),
        ('FactVentas', 'SedeKey', 'DimSede', 'SedeKey'), ('FactVentas', 'ClienteKey', 'DimCliente', 'ClienteKey')]
w(SM / 'definition' / 'relationships.tmdl', ''.join(
    f"relationship {uuid.uuid4()}\n\tfromColumn: {a}.{b}\n\ttoColumn: {c}.{d}\n\n" for a, b, c, d in rels))

w(SM / 'definition' / 'model.tmdl', 'model Model\n\tculture: es-PE\n\tdefaultPowerBIDataSourceVersion: powerBI_V3\n'
  '\tdiscourageImplicitMeasures\n\tsourceQueryCulture: es-PE\n\n\tannotation __PBI_TimeIntelligenceEnabled = 0\n\n'
  + ''.join(f"ref table {q(n)}\n" for n in tablas) + '\nref expression CarpetaProyecto\n')

# ------------------------------------------------------------------ REPORTE (PBIR)
S = 'https://developer.microsoft.com/json-schemas/fabric/item/report/definition'
wj(RP / 'definition.pbir', {"$schema": "https://developer.microsoft.com/json-schemas/fabric/item/report/definitionProperties/2.0.0/schema.json",
                            "version": "4.0", "datasetReference": {"byPath": {"path": f"../{NOMBRE}.SemanticModel"}}})
wj(RP / 'definition' / 'version.json', {"$schema": f"{S}/versionMetadata/1.0.0/schema.json", "version": "2.0.0"})
wj(RP / 'definition' / 'report.json', {"$schema": f"{S}/report/1.0.0/schema.json",
                                        "themeCollection": {}, "layoutOptimization": "None",
                                        "settings": {"useStylableVisualContainerHeader": True, "defaultDrillFilterOtherVisuals": True}})

def lit(v):
    return {"expr": {"Literal": {"Value": v}}}

def txt(s):
    return lit("'" + s.replace("'", "''") + "'")

def med(ent, prop):
    return {"field": {"Measure": {"Expression": {"SourceRef": {"Entity": ent}}, "Property": prop}},
            "queryRef": f"{ent}.{prop}", "nativeQueryRef": prop}

def cc(ent, prop):
    return {"field": {"Column": {"Expression": {"SourceRef": {"Entity": ent}}, "Property": prop}},
            "queryRef": f"{ent}.{prop}", "nativeQueryRef": prop}

def titulo(t, size=11):
    return {"title": [{"properties": {"show": lit("true"), "text": txt(t), "fontSize": lit(f"{size}D"), "bold": lit("true")}}],
            "background": [{"properties": {"show": lit("true"), "color": {"solid": {"color": lit("'#FFFFFF'")}}}}],
            "border": [{"properties": {"show": lit("true"), "color": {"solid": {"color": lit("'#D9D9D9'")}}, "radius": lit("6D")}}]}

paginas = []
def pagina(nombre, visible, visuales, fondo='#F3EFE6'):
    d = RP / 'definition' / 'pages' / nombre
    wj(d / 'page.json', {"$schema": f"{S}/page/1.0.0/schema.json", "name": nombre, "displayName": visible,
                         "displayOption": "FitToPage", "height": 720, "width": 1280,
                         "objects": {"background": [{"properties": {"color": {"solid": {"color": lit(f"'{fondo}'")}}, "transparency": lit("0D")}}]}})
    for i, v in enumerate(visuales):
        v['position']['z'] = i * 1000; v['position']['tabOrder'] = i * 1000
        v["$schema"] = f"{S}/visualContainer/1.0.0/schema.json"
        wj(d / 'visuals' / v['name'] / 'visual.json', v)
    paginas.append(nombre)

def vis(nombre, tipo, x, y, wdt, hgt, roles, tit=None, objects=None, extra=None, orden=None):
    v = {"name": nombre, "position": {"x": x, "y": y, "width": wdt, "height": hgt},
         "visual": {"visualType": tipo, "query": {"queryState": {r: {"projections": p} for r, p in roles.items()}},
                    "drillFilterOtherVisuals": True}}
    if tit: v['visual']['visualContainerObjects'] = titulo(tit)
    if objects: v['visual']['objects'] = objects
    if extra: v['visual'].update(extra)
    if orden:   # orden = (campo, 'Descending' o 'Ascending')
        v['visual']['query']['sortDefinition'] = {"sort": [{"field": orden[0]['field'], "direction": orden[1]}], "isDefaultSort": False}
    return v

def texto(nombre, x, y, wdt, hgt, s, size=20, color='#1F3864', bold=True):
    return {"name": nombre, "position": {"x": x, "y": y, "width": wdt, "height": hgt},
            "visual": {"visualType": "textbox", "objects": {"general": [{"properties": {"paragraphs": [
                {"textRuns": [{"value": s, "textStyle": {"fontWeight": "bold" if bold else "normal", "fontSize": f"{size}pt", "color": color}}]}]}}]}}}

def tarjeta(nombre, x, y, ent, prop, tit, color_med=None, size=22):
    obj = {"labels": [{"properties": {"fontSize": lit(f"{size}D"), "labelDisplayUnits": lit("1D")}}], "categoryLabels": [{"properties": {"show": lit("false")}}]}
    if color_med:
        obj['labels'][0]['properties']['color'] = {"solid": {"color": {"expr": {"Measure": {"Expression": {"SourceRef": {"Entity": "FactVentas"}}, "Property": color_med}}}}}
    return vis(nombre, 'card', x, y, 200, 95, {"Values": [med(ent, prop)]}, tit, obj)

def segmentador(nombre, x, ent, prop, tit):
    return vis(nombre, 'slicer', x, 62, 150, 62, {"Values": [cc(ent, prop)]}, tit,
               {"data": [{"properties": {"mode": txt("Dropdown")}}]})

etiquetas = {"labels": [{"properties": {"show": lit("true")}}]}

# ---------- Página 1: ventas del Data Warehouse ----------
p1 = [
    texto('titulo', 10, 4, 1260, 50, 'Dashboard de ventas 2023-2025 · Distribuidora Andina Comercial S.A.C.', 20),
    segmentador('fAnio', 10, 'DimTiempo', 'Anio', 'Año'),
    segmentador('fRegion', 165, 'DimSede', 'Region', 'Región'),
    segmentador('fSegmento', 320, 'DimCliente', 'Segmento', 'Segmento'),
    segmentador('fTemporada', 475, 'DimTiempo', 'Temporada', 'Temporada'),
    tarjeta('mVentas', 10, 135, 'FactVentas', 'Ventas Totales', 'Ventas totales (medida)'),
    tarjeta('mUnidades', 215, 135, 'FactVentas', 'Unidades', 'Unidades (medida)'),
    tarjeta('mPrecio', 420, 135, 'FactVentas', 'Precio Promedio', 'Precio promedio (medida)'),
    tarjeta('k1', 640, 62, 'FactVentas', 'KPI Crecimiento', 'KPI 1 · Crecimiento 2025 vs 2024', 'Color Crecimiento'),
    tarjeta('k2', 850, 62, 'FactVentas', 'KPI Cumplimiento Meta', 'KPI 2 · Cumplimiento meta ventas', 'Color Cumplimiento'),
    tarjeta('k3', 1060, 62, 'FactVentas', 'KPI Precio 2025', 'KPI 3 · Precio promedio 2025', 'Color Precio'),
    tarjeta('e1', 640, 162, 'FactVentas', 'Estado Crecimiento', None, 'Color Crecimiento', 10),
    tarjeta('e2', 850, 162, 'FactVentas', 'Estado Cumplimiento', None, 'Color Cumplimiento', 10),
    tarjeta('e3', 1060, 162, 'FactVentas', 'Estado Precio', None, 'Color Precio', 10),
    vis('tendencia', 'lineChart', 10, 240, 760, 230, {"Category": [cc('DimTiempo', 'Periodo')], "Y": [med('FactVentas', 'Ventas Totales')]},
        'Tendencia mensual de ventas (S/)'),
    vis('regionAnio', 'clusteredColumnChart', 780, 240, 490, 230,
        {"Category": [cc('DimSede', 'Region')], "Y": [med('FactVentas', 'Ventas Totales')], "Series": [cc('DimTiempo', 'Anio')]},
        'OLAP: ventas por región y año (S/)'),
    vis('categoria', 'donutChart', 10, 480, 420, 230, {"Category": [cc('DimProducto', 'Categoria')], "Y": [med('FactVentas', 'Ventas Totales')]},
        'Participación por categoría'),
    vis('sedeCat', 'barChart', 440, 480, 830, 230,
        {"Category": [cc('DimSede', 'Sede')], "Y": [med('FactVentas', 'Ventas Totales')]}, 'Ventas por sede (S/)', etiquetas, orden=(med('FactVentas', 'Ventas Totales'), 'Descending')),
]
p1[5]['position']['width'] = 200
pagina('ventas', 'Ventas (Data Warehouse)', p1)

# ---------- Página 2: Big Data (Spark) y clientes (MongoDB) ----------
p2 = [
    texto('titulo2', 10, 4, 1260, 50, 'Resultados Big Data (Spark) y satisfacción de clientes (MongoDB)', 20),
    vis('top10', 'barChart', 10, 62, 620, 320, {"Category": [cc('Spark Top10', 'Nombre')], "Y": [med('Spark Top10', 'Ventas Producto')]},
        'Spark · Top 10 productos por ventas (S/)', etiquetas, orden=(med('Spark Top10', 'Ventas Producto'), 'Descending')),
    vis('estac', 'lineChart', 640, 62, 630, 320, {"Category": [cc('Spark Estacionalidad', 'NombreMes')], "Y": [med('Spark Estacionalidad', 'Venta Promedio Mes')]},
        'Spark · Estacionalidad: venta promedio por mes (S/)'),
    vis('escala', 'clusteredColumnChart', 10, 392, 620, 320,
        {"Category": [cc('Spark Escalabilidad', 'Volumen')], "Y": [med('Spark Escalabilidad', 'Tiempo ms')], "Series": [cc('Spark Escalabilidad', 'Nucleos')]},
        'Spark · Escalabilidad: tiempo (ms) según volumen y núcleos', etiquetas),
    vis('mongo', 'clusteredBarChart', 640, 392, 630, 320,
        {"Category": [cc('MongoDB Satisfaccion', 'Sede')], "Y": [med('MongoDB Satisfaccion', 'Calificacion Promedio')]},
        'MongoDB · Calificación promedio de clientes por sede (1 a 5)', etiquetas, orden=(med('MongoDB Satisfaccion', 'Calificacion Promedio'), 'Ascending')),
]
pagina('bigdata', 'Big Data y clientes', p2)

wj(RP / 'definition' / 'pages' / 'pages.json', {"$schema": f"{S}/pagesMetadata/1.0.0/schema.json",
                                                 "pageOrder": paginas, "activePageName": paginas[0]})
print('Proyecto Power BI creado en', OUT)







