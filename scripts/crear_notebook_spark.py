# Arma el notebook spark/analisis_ventas_spark.ipynb (celdas de texto + codigo comentado).
# Uso: python scripts/crear_notebook_spark.py   y luego se ejecuta con jupyter nbconvert --execute
import nbformat as nbf
from pathlib import Path

nb = nbf.v4.new_notebook()
md = nbf.v4.new_markdown_cell
code = nbf.v4.new_code_cell
c = []

c.append(md("""# DataShield 360 – Análisis Big Data con Apache Spark (PySpark)
**Caso:** Distribuidora Andina Comercial S.A.C. (datos ficticios)

Este notebook procesa las ventas del Data Warehouse con Spark y obtiene:
1. **Ranking de productos** (cuáles venden más).
2. **Estacionalidad** (en qué meses se vende más).
3. **Tendencia por región** (cómo cambia cada región año a año).
4. **Prueba de escalabilidad** (si Spark aprovecha más núcleos cuando crecen los datos).

Dataset: `FactVentas.csv` (más de 590 000 líneas de venta 2023‑2025) y sus dimensiones."""))

c.append(md("## 1. Preparar el entorno\nSe crea la sesión de Spark en modo local: usa todos los núcleos de la laptop como si fueran varios nodos."))
c.append(code("""import os, sys, time
from pathlib import Path
os.environ.setdefault('JAVA_HOME', r'C:\\Program Files\\Eclipse Adoptium\\jdk-17.0.21.10002-hotspot')  # Java 17 que usa Spark
os.environ['PYSPARK_PYTHON'] = sys.executable          # Spark usa este mismo Python para sus procesos
from pyspark.sql import SparkSession, functions as F, Window

spark = (SparkSession.builder
         .appName('DataShield360_Ventas')              # nombre del trabajo
         .master('local[*]')                           # local[*] = todos los núcleos disponibles
         .config('spark.sql.shuffle.partitions', '12') # particiones al agrupar (12 = núcleos de la PC)
         .config('spark.driver.memory', '6g')          # memoria para trabajar con millones de filas
         .config('spark.ui.showConsoleProgress', 'false')
         .getOrCreate())
spark.sparkContext.setLogLevel('ERROR')                # oculta mensajes técnicos
print('Spark', spark.version, '| núcleos:', spark.sparkContext.defaultParallelism)

DATOS = Path('..') / 'DATOS_FICTICIOS' / '2_Data_Warehouse (DW)'   # carpeta de los CSV
SALIDA = Path('..') / 'resultados' / 'spark'                         # carpeta de resultados
SALIDA.mkdir(parents=True, exist_ok=True)"""))

c.append(md("## 2. Cargar el dataset (DataFrames)\nCada CSV se lee como un DataFrame (una tabla repartida en particiones)."))
c.append(code("""def leer(nombre):
    # lee un CSV separado por ';' y deja que Spark deduzca el tipo de cada columna
    return spark.read.csv(str(DATOS / nombre), sep=';', header=True, inferSchema=True)

fact = leer('FactVentas.csv')      # hechos: una fila = un producto dentro de una venta
prod = leer('DimProducto.csv')     # dimensión producto
tiempo = leer('DimTiempo.csv')     # dimensión tiempo (año, mes, campaña)
sede = leer('DimSede.csv')         # dimensión sede y región

print('Filas FactVentas :', f"{fact.count():,}")
print('Particiones      :', fact.rdd.getNumPartitions())
fact.printSchema()"""))

c.append(md("## 3. Control de calidad\nAntes de analizar se verifica que no haya vacíos, duplicados ni cantidades negativas."))
c.append(code("""calidad = fact.agg(
    F.count('*').alias('filas'),
    F.sum(F.when(F.col('Importe').isNull(), 1).otherwise(0)).alias('importes_vacios'),
    F.sum(F.when(F.col('Cantidad') <= 0, 1).otherwise(0)).alias('cantidades_no_validas'),
    F.countDistinct('VentaID').alias('ventas_distintas'),
    F.round(F.sum('Importe'), 2).alias('importe_total'))
calidad.show()
duplicados = fact.count() - fact.dropDuplicates(['VentaID', 'ProductoKey']).count()   # mismo producto repetido en una venta
print('Líneas con el mismo producto repetido en una venta:', duplicados, '(son compras separadas: se suman, no se borran)')"""))

c.append(md("## 4. Unir hechos con dimensiones\nSe juntan las tablas por sus claves (igual que un JOIN en SQL) y se guarda en memoria (`cache`) porque se usará varias veces."))
c.append(code("""ventas = (fact
          .join(prod.select('ProductoKey', 'Nombre', 'Categoria'), 'ProductoKey')   # agrega nombre y categoría
          .join(tiempo.select('TiempoKey', 'Anio', 'Mes', 'NombreMes', 'EsCampana'), 'TiempoKey')
          .join(sede.select('SedeKey', 'Region'), 'SedeKey')
          .cache())                                    # guarda el resultado en memoria
print('Filas unidas:', f"{ventas.count():,}")
ventas.select('Anio', 'Mes', 'Region', 'Categoria', 'Nombre', 'Cantidad', 'Importe').show(5)"""))

c.append(md("## 5. Resultado analítico 1 – Ranking de productos (API de DataFrames)\nSuma el importe por producto y ordena de mayor a menor. También calcula el puesto dentro de su categoría con una *ventana*."))
c.append(code("""ranking = (ventas.groupBy('Nombre', 'Categoria')
           .agg(F.round(F.sum('Importe'), 2).alias('Ventas_S'),
                F.sum('Cantidad').alias('Unidades'))
           .withColumn('Puesto', F.dense_rank().over(Window.orderBy(F.desc('Ventas_S'))))        # puesto general
           .withColumn('PuestoCategoria',
                       F.dense_rank().over(Window.partitionBy('Categoria').orderBy(F.desc('Ventas_S')))))  # puesto en su categoría
top10 = ranking.orderBy('Puesto').limit(10)
top10.show(truncate=False)
participacion = top10.agg(F.sum('Ventas_S')).first()[0] / ventas.agg(F.sum('Importe')).first()[0]
print(f'El top 10 de productos concentra el {participacion:.1%} de las ventas')"""))

c.append(md("## 6. Resultado analítico 2 – Estacionalidad (SparkSQL)\nSe registra la tabla como vista y se consulta con SQL: venta promedio de cada mes en los 3 años."))
c.append(code("""ventas.createOrReplaceTempView('ventas')               # permite usar SQL sobre el DataFrame
estacionalidad = spark.sql('''
    SELECT Mes, NombreMes,
           ROUND(SUM(Importe) / COUNT(DISTINCT Anio), 2) AS VentaPromedioMes,   -- promedio de los 3 años
           ROUND(SUM(Importe) / (SELECT SUM(Importe) FROM ventas) * 100, 2) AS PctDelTotal
    FROM ventas
    WHERE Anio BETWEEN 2023 AND 2025
    GROUP BY Mes, NombreMes
    ORDER BY Mes
''')
estacionalidad.show(12)
campana = spark.sql('''
    SELECT CASE WHEN EsCampana THEN 'CAMPANA NOV-DIC' ELSE 'RESTO DEL ANIO' END AS Periodo,
           ROUND(SUM(Importe) / COUNT(DISTINCT Anio * 100 + Mes), 2) AS VentaPromedioMes
    FROM ventas WHERE Anio BETWEEN 2023 AND 2025
    GROUP BY EsCampana
''')
campana.show()
c_ = {r['Periodo']: r['VentaPromedioMes'] for r in campana.collect()}
print(f"En campaña se vende {c_['CAMPANA NOV-DIC'] / c_['RESTO DEL ANIO']:.2f} veces más por mes")"""))

c.append(md("## 7. Resultado analítico 3 – Tendencia por región y año (SparkSQL)"))
c.append(code("""tendencia = spark.sql('''
    SELECT Region, Anio, ROUND(SUM(Importe), 2) AS Ventas_S
    FROM ventas WHERE Anio BETWEEN 2023 AND 2025
    GROUP BY Region, Anio ORDER BY Region, Anio
''')
tendencia.show()
# variación 2025 vs 2024 por región (función de ventana LAG = valor del año anterior)
var = (tendencia.withColumn('AnioAnterior', F.lag('Ventas_S').over(Window.partitionBy('Region').orderBy('Anio')))
                .withColumn('Variacion_pct', F.round((F.col('Ventas_S') / F.col('AnioAnterior') - 1) * 100, 2))
                .filter(F.col('Anio') == 2025))
var.select('Region', 'Ventas_S', 'AnioAnterior', 'Variacion_pct').show()"""))

c.append(md("## 8. Prueba de escalabilidad\nSe repite la misma agregación (ventas por región, categoría y mes) cambiando:\n- **el tamaño de los datos** (×1, ×4 y ×16 copias del dataset: hasta 9,3 millones de filas), y\n- **el número de núcleos/particiones** (1, 4 y 12).\n\nCada combinación se ejecuta 1 vez para calentar y 5 veces para medir; se reporta el promedio y la desviación."))
c.append(code("""import statistics
base = ventas.select('Region', 'Categoria', 'Anio', 'Mes', 'VentaID', 'Importe')

def medir(df, particiones, repeticiones=5):
    spark.conf.set('spark.sql.shuffle.partitions', str(particiones))
    datos = df.repartition(particiones).cache(); datos.count()           # reparte y deja los datos en memoria
    consulta = lambda: datos.groupBy('Region', 'Categoria', 'Anio', 'Mes').agg(F.sum('Importe'), F.count('*')).collect()   # suma importes y cuenta lineas
    consulta()                                                           # corrida de calentamiento (no se mide)
    tiempos = []
    for _ in range(repeticiones):
        t0 = time.perf_counter(); consulta(); tiempos.append((time.perf_counter() - t0) * 1000)
    datos.unpersist()
    return statistics.mean(tiempos), statistics.stdev(tiempos)

filas_esc = []
for factor in (1, 4, 16):
    df = base
    for _ in range(factor - 1):
        df = df.unionAll(base)                                           # duplica el volumen
    n = df.count()
    for p in (1, 4, 12):
        prom, desv = medir(df, p)
        filas_esc.append((factor, n, p, round(prom, 1), round(desv, 1)))
        print(f'x{factor} ({n:,} filas) | {p} particiones -> {prom:8.1f} ms ± {desv:.1f}')

import pandas as pd
esc = pd.DataFrame(filas_esc, columns=['Factor', 'Filas', 'Particiones', 'TiempoPromedio_ms', 'Desviacion_ms'])
spark.conf.set('spark.sql.shuffle.partitions', '12')
esc"""))

c.append(md("## 9. Guardar resultados y gráficos\nLos resultados se guardan en CSV para el dashboard de Power BI y como imágenes para el informe."))
c.append(code("""import matplotlib.pyplot as plt

top10_pd = top10.toPandas(); est_pd = estacionalidad.toPandas(); ten_pd = tendencia.toPandas()
ranking.toPandas().to_csv(SALIDA / 'spark_ranking_productos.csv', index=False, sep=';')
est_pd.to_csv(SALIDA / 'spark_estacionalidad.csv', index=False, sep=';')
ten_pd.to_csv(SALIDA / 'spark_tendencia_region.csv', index=False, sep=';')
esc.to_csv(SALIDA / 'spark_escalabilidad.csv', index=False, sep=';')

fig, ax = plt.subplots(1, 3, figsize=(16, 4.6))
t = top10_pd.sort_values('Ventas_S')
ax[0].barh(t['Nombre'], t['Ventas_S'] / 1e6, color='#2E75B6'); ax[0].set_title('Top 10 productos (S/ millones)')
ax[1].plot(est_pd['Mes'], est_pd['VentaPromedioMes'] / 1e6, marker='o', color='#C55A11')
ax[1].set_xticks(range(1, 13)); ax[1].set_title('Venta promedio por mes (S/ millones)'); ax[1].set_xlabel('Mes'); ax[1].grid(alpha=.3)
for p, col in zip((1, 4, 12), ('#A5A5A5', '#5B9BD5', '#2E75B6')):
    d = esc[esc['Particiones'] == p]
    ax[2].plot(d['Filas'] / 1e6, d['TiempoPromedio_ms'], marker='o', label=f'{p} particiones', color=col)
ax[2].set_title('Escalabilidad: tiempo vs volumen'); ax[2].set_xlabel('Millones de filas'); ax[2].set_ylabel('ms'); ax[2].legend(); ax[2].grid(alpha=.3)
plt.tight_layout(); plt.savefig(SALIDA / 'spark_graficos.png', dpi=130); plt.close()
from IPython.display import Image, display
display(Image(filename=str(SALIDA / 'spark_graficos.png')))   # muestra el gráfico en el notebook
print('Archivos guardados en', SALIDA.resolve())"""))

c.append(md("## 10. Cerrar la sesión"))
c.append(code("spark.stop()   # libera la memoria y los núcleos usados por Spark\nprint('Sesión de Spark cerrada')"))

nb['cells'] = c
nb['metadata']['kernelspec'] = {'name': 'python3', 'display_name': 'Python 3', 'language': 'python'}
destino = Path(__file__).resolve().parent.parent / 'spark' / 'analisis_ventas_spark.ipynb'
nbf.write(nb, destino)
print('Notebook creado:', destino)


