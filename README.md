# DataShield 360 – Distribuidora Andina Comercial S.A.C.

Proyecto final del curso **Base de Datos Avanzadas y Big Data (CIIN1487R)**: ecosistema de datos seguro e
inteligente con SQL Server, MongoDB, Data Warehouse, Power BI y Apache Spark (datos 100 % ficticios).

**Integrantes:** Channel Jennifer Oblea Ukuncham · Jean Pool Alexander Vasquez Valderrama ·
Luiz Orlando Gutierrez Cabanillas · David Estevan Domingues Pairazaman · **Versión:** `v1.0-final`

## ¿Qué hay aquí? (en simple)

| Carpeta | Contenido |
|---|---|
| `sql/` | Scripts 01–11 en orden: base transaccional, datos, procedimientos y triggers, roles, validación, ETL + Data Warehouse, experimento, pruebas, respaldos, vista y reconciliación. `sql/demo/` = consultas para la demostración en vivo. |
| `mongodb/` | Componente NoSQL: 01 crea la colección `comentarios_clientes` (600 documentos), 02–05 = CREATE, READ, UPDATE y DELETE, 06 = resumen para Power BI. |
| `spark/` | `analisis_ventas_spark.ipynb`: PySpark con DataFrames y SparkSQL (ranking, estacionalidad, tendencia y escalabilidad). |
| `dashboard/` | `VENTAS.pbix` (Power BI) y el proyecto editable `powerbi/VENTAS.pbip`. |
| `DATOS_FICTICIOS/` | Datos inventados exportados a CSV (base diaria, Data Warehouse, experimento). Empezar por `LEEME_PRIMERO.txt`. |
| `resultados/` | Salidas de los scripts, logs y resultados de Spark (`resultados/spark`) y MongoDB (`resultados/mongodb`). |
| `diagramas/`, `evidencias/` | Arquitectura, ER, esquema estrella y capturas marcadas con cuadros rojos (E-xx). |
| `scripts/` | Automatización: exportación de datos, creación del dashboard y del notebook, capturas. |
| `informe/` | Informe final (`INFORME_CIIN1487R_EF`) e Informe de Medición. |

## Requisitos

- SQL Server 2025 (Developer) con autenticación de Windows y `sqlcmd` 18.
- MongoDB Community 9.0 y `mongosh`.
- Python 3.12, Java 17, `pip install pyspark==3.5.5 pandas==2.2.3 matplotlib jupyter setuptools`.
- Power BI Desktop (noviembre 2026 o posterior).

## Cómo reproducir todo

```bash
# 1) Base de datos, seguridad, ETL y experimento (≈ 3 min)
sqlcmd -S localhost -E -C -I -i sql/01_crear_bd_oltp.sql
sqlcmd -S localhost -E -C -I -i sql/02_generar_datos.sql
sqlcmd -S localhost -E -C -I -i sql/05_validacion_dataset.sql
sqlcmd -S localhost -E -C -I -i sql/03_procedimientos_triggers.sql
sqlcmd -S localhost -E -C -I -i sql/04_seguridad_roles.sql
sqlcmd -S localhost -E -C -I -i sql/08_pruebas_calidad_seguridad.sql
sqlcmd -S localhost -E -C -I -i sql/06_dw_etl.sql
sqlcmd -S localhost -E -C -I -i sql/11_reconciliacion_etl.sql
sqlcmd -S localhost -E -C -I -i sql/09_politica_respaldo.sql
sqlcmd -S localhost -E -C -I -i sql/07_experimento.sql
sqlcmd -S localhost -E -C -I -i sql/10_vista_dashboard.sql
powershell -ExecutionPolicy Bypass -File scripts/exportar_datos.ps1

# 2) MongoDB
mongosh --file mongodb/01_crear_coleccion.js
mongosh --file mongodb/02_create.js
mongosh --file mongodb/03_read.js
mongosh --file mongodb/04_update.js
mongosh --file mongodb/05_delete.js
mongosh --quiet --file mongodb/06_resumen_para_dashboard.js > resultados/mongodb/satisfaccion_por_sede.csv

# 3) Spark (ejecuta el notebook completo y guarda resultados en resultados/spark)
cd spark && jupyter nbconvert --to notebook --execute --inplace analisis_ventas_spark.ipynb

# 4) Power BI: abrir dashboard/VENTAS.pbix (o powerbi/VENTAS.pbip) y pulsar Actualizar
```

**Comprobación de reproducibilidad:** el script 05 muestra la huella `V0`:
`HuellaVenta = 2115345625` y `HuellaDetalle = -1892332103`.

## Resultados clave

- ETL: 599 808 líneas extraídas → 17 667 anuladas rechazadas → 582 141 cargadas; reconciliación S/ 0,00.
- Data Warehouse con índice columnar: **9,5 a 11,5 veces más rápido** que la base transaccional en los reportes.
- KPI 2025: crecimiento −0,41 % (meta +5 %), cumplimiento 94,8 %, precio S/ 24,77 → 1 de 3 KPI cumplidos.
- Spark: 9,3 millones de filas en 1,75 s con 4 núcleos (1,7 veces más rápido que con 1 núcleo).
- MongoDB: Trujillo tiene la menor satisfacción (2,65 de 5) y 40 % de reclamos.
- 13 pruebas (T-01 a T-13): todas PASA.

> Las contraseñas del script 04 son solo de laboratorio. Cámbielas antes de usar la base fuera del aula.
