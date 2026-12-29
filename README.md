# Automatización de Control de Gastos de Obra — Reformas Morales e Hijos

Pipeline ETL en Python diseñado para automatizar el control semanal de gastos de materiales de una pequeña empresa de reformas. Sustituye 3–4 horas semanales de entrada manual en hojas de cálculo por una ejecución de pocos segundos con trazabilidad completa y control de incidencias.

![Vista del reporte generado](docs/captura_resumen.png)

## Problema que resuelve

La empresa gestiona 4–5 obras simultáneas y recibe entre 25 y 35 documentos semanales en formatos heterogéneos (facturas PDF digitales de distintos proveedores y albaranes en CSV/Excel). El proceso manual provocaba errores habituales: mezcla de importes con y sin IVA, facturas duplicadas reenviadas por proveedores y referencias de obra inconsistentes escritas a mano por los encargados (por ejemplo, `"C/ Mayor 14"`, `"Piso Mayor"` o `"Reforma Mayor"`).

## Reglas de negocio implementadas

- **Base Imponible estricta:** extrae exclusivamente importes sin IVA, descartando totales con impuestos.
- **Soporte de abonos:** procesa facturas rectificativas con importe negativo que restan del gasto acumulado de la obra.
- **Normalización con _Fuzzy Matching_ (`RapidFuzz`):** limpia tildes, símbolos y palabras genéricas del sector antes de cruzar referencias sucias contra el catálogo oficial de obras.
- **Detección de duplicados:** identifica documentos repetidos por clave de negocio `(proveedor, nº documento)`, independientemente del nombre del archivo o del formato (PDF, CSV o Excel).
- **Cuarentena de incidencias:** cualquier documento duplicado o cuya obra no alcance el umbral mínimo de similitud se excluye de los totales y pasa a una hoja dedicada indicando el motivo exacto.
- **Reporte Excel listo para gerencia (`OpenPyXL`):** genera 3 hojas (_Resumen por Obra_, _Detalle de Gastos_ y _Revisar - Incidencias_) con fórmulas dinámicas de totales, formato de moneda/porcentaje y alertas condicionales (**amarillo > 80 %** y **rojo > 100 %**).

## Arquitectura del proyecto

```text
reformas-morales-automatizacion/
├── data/
│   ├── entrada/                 # Excel maestro + documentos semanales (PDF, CSV, XLSX)
│   └── salida/                  # Reporte Excel generado automáticamente
├── docs/
│   └── captura_resumen.png      # Captura del entregable final
├── scripts/
│   └── generar_datos.py         # Generador de datos sintéticos realistas con casos límite
├── src/
│   ├── __init__.py
│   ├── extractores.py           # Capa E: lectura de PDF, CSV y Excel bajo un esquema común
│   ├── procesador.py            # Capa T: limpieza, fuzzy matching, duplicados e incidencias
│   ├── reporte.py               # Capa L: maquetación Excel con fórmulas y formato condicional
│   └── main.py                  # Orquestador CLI con argparse y gestión de errores
├── requirements.txt
└── README.md
```

## Stack tecnológico

- **Python 3.13**
- **pandas** — transformación tabular, agrupación y control de duplicados
- **pdfplumber** — extracción de texto en facturas PDF digitales
- **RapidFuzz** — coincidencia aproximada (_fuzzy matching_) con `token_set_ratio`
- **OpenPyXL** — generación de libros Excel, estilos, fórmulas y reglas condicionales
- **fpdf2** — generación de facturas PDF de prueba para el entorno de testing

## Instalación y uso

### 1. Clonar e instalar dependencias

```bash
git clone https://github.com/Ivan28691/reformas-morales-automatizacion.git
cd reformas-morales-automatizacion
python -m venv venv
# En Windows (PowerShell):
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

### 2. Generar datos de prueba (opcional)

El repositorio ya incluye datos ficticios de ejemplo, pero puedes regenerarlos en cualquier momento ejecutando:

```bash
python scripts/generar_datos.py
```

### 3. Ejecutar el flujo completo

```bash
python -m src.main
```

También admite rutas personalizadas y ajuste del umbral de similitud por línea de comandos:

```bash
python -m src.main --umbral 80 --salida data/salida/cierre_semanal.xlsx
```

Consulta todas las opciones disponibles con `python -m src.main --help`.
