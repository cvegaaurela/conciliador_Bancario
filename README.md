Conciliador Bancario (Python)

Herramienta automatizada en Python para cruzar registros contables internos (data/datos_Ejemplo.csv) contra extractos bancarios en PDF multipágina (data/extracto ejemplo.pdf) y generar un reporte gerencial en Excel (salida/reporte_conciliacion.xlsx).

El proyecto está construido sobre la librería estándar de Python (csv, datetime, pathlib, re) junto con pypdf y openpyxl, garantizando portabilidad y ejecución fluida incluso en entornos corporativos con políticas estrictas de seguridad (AppLocker / WDAC) que bloquean binarios compilados externos.

Características principales

Extracción híbrida de PDF multipágina: soporta tanto páginas con filas alineadas en una sola línea como páginas con extracción columnar apilada, reconstruyendo los movimientos.

Saneamiento y normalización contable:

Detección dinámica del periodo del extracto (DESDE / HASTA) para asignar el año correcto a fechas cortas (DD/MM).

Limpieza de formatos numéricos irregulares en extractos bancarios (montos menores a 1 sin cero inicial como .96, o errores tipográficos de coma decimal como -140,000,00).

Estandarización de fechas (YYYY-MM-DD) y montos redondeados a 2 decimales.

Cruce 1 a 1 de alta precisión: concilia movimientos que coinciden exactamente en fecha y valor, evitando falsos positivos. La fecha debe ser exacta por decisión de diseño: no hay tolerancia de días. También detecta automáticamente posibles registros duplicados en contabilidad.

Reporte Excel formateado: genera un libro .xlsx con encabezados estilizados, paneles inmovilizados, ajuste automático de ancho de columnas y formato numérico contable (#,##0.00).

Estructura del proyecto

Conciliador bancario/
├── data/
│   ├── datos_Ejemplo.csv          # Movimientos registrados en contabilidad
│   └── extracto ejemplo.pdf       # Extracto bancario en formato PDF
├── salida/
│   └── reporte_conciliacion.xlsx  # Reporte generado tras la ejecución
├── src/
│   └── conciliador.py             # Script principal modularizado
├── README.md
└── requirements.txt


Requisitos e instalación

Tener instalado Python 3.10 o superior.

Instalar las dependencias externas desde la raíz del proyecto:

python -m pip install -r requirements.txt


Ejecución

Desde la carpeta raíz del proyecto, ejecuta:

python src\conciliador.py


Salida en consola

Al finalizar, verás un resumen con el conteo de registros procesados:

Conciliación completada.
- Movimientos CSV leídos:       18
- Movimientos Extracto leídos:  23
- Conciliados:                  14
- Diferencias en Contabilidad:  4 (hoja 'Dif_Contabilidad')
- Diferencias en Extracto:      9 (hoja 'Dif_Extracto')
- Reporte generado en:          ...\salida\reporte_conciliacion.xlsx


Estructura del reporte Excel (reporte_conciliacion.xlsx)

El archivo generado contiene tres hojas de trabajo:

Conciliados: movimientos emparejados 1 a 1 que coinciden en fecha y valor entre el CSV contable y el extracto PDF.

Dif_Contabilidad: partidas registradas en el CSV que no encontraron contrapartida disponible en el extracto (incluye alertas explícitas cuando una fecha + valor ya fue conciliada y sobra un posible registro duplicado).

Dif_Extracto: movimientos presentes en el extracto bancario (intereses, gravamen 4x1000, comisiones o transacciones no contabilizadas) que no figuran en el CSV.

Posibles mejoras futuras

Incorporar reglas secundarias de cruce por concepto / descripción o tercero para identificar diferencias de valor en transacciones de la misma fecha.

Datos de ejemplo

El extracto PDF y el CSV incluidos en data/ son ficticios. No publiques extractos ni movimientos reales.
