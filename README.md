# Automatización de Control de Gastos de Obra — Reformas Morales e Hijos

Aplicación de escritorio para Windows (empaquetable en `.exe`) y pipeline ETL en Python diseñados para automatizar el control semanal de gastos de materiales de una pequeña empresa de reformas. Sustituye 3–4 horas semanales de entrada manual en hojas de cálculo por una ejecución local de pocos segundos, con interfaz gráfica pensada para usuarios no técnicos, trazabilidad completa y control de incidencias.

### Interfaz de escritorio (v2.0)
![Interfaz gráfica de escritorio](docs/captura_gui.png)

### Reporte Excel generado automáticamente
![Vista del reporte generado](docs/captura_resumen.png)

## Problema que resuelve
La empresa gestiona 4–5 obras simultáneas y recibe entre 25 y 35 documentos semanales en formatos heterogéneos (facturas PDF digitales de distintos proveedores y albaranes en CSV/Excel). El proceso manual provocaba errores habituales: mezcla de importes con y sin IVA, facturas duplicadas reenviadas por proveedores y referencias de obra inconsistentes escritas a mano por los encargados (por ejemplo, `"C/ Mayor 14"`, `"Piso Mayor"` o `"Reforma Mayor"`).

## Funcionalidades y reglas de negocio
* **Aplicación de escritorio 100 % local (`CustomTkinter`):** interfaz moderna con selectores guiados, validación previa de entradas, ejecución en hilo secundario (`threading`) para evitar bloqueos de ventana, resumen visual de alertas y acceso directo al archivo generado.
* **Distribución sin dependencias (`PyInstaller`):** compilable en un único `.exe` para Windows que no requiere Python ni Microsoft Office instalados en el equipo del cliente, manteniendo toda la facturación en local.
* **Arquitectura desacoplada:** el núcleo del proceso (`src/pipeline.py`) devuelve resultados tipados (`@dataclass`) e informa del progreso mediante *callbacks*, permitiendo compartir exactamente la misma lógica entre la GUI y la CLI.
* **Base Imponible estricta:** extrae exclusivamente importes sin IVA, descartando totales con impuestos.
* **Soporte de abonos:** procesa facturas rectificativas con importe negativo que restan del gasto acumulado de la obra.
* **Normalización con *Fuzzy Matching* (`RapidFuzz`):** limpia tildes, símbolos y palabras genéricas del sector antes de cruzar referencias sucias contra el catálogo oficial de obras.
* **Detección de duplicados:** identifica documentos repetidos por clave de negocio `(proveedor, nº documento)`, independientemente del nombre del archivo o del formato (PDF, CSV o Excel).
* **Cuarentena de incidencias:** cualquier documento duplicado o cuya obra no alcance el umbral mínimo de similitud se excluye de los totales y pasa a una hoja dedicada indicando el motivo exacto.
* **Reporte Excel listo para gerencia (`OpenPyXL`):** genera 3 hojas (*Resumen por Obra*, *Detalle de Gastos* y *Revisar - Incidencias*) con fórmulas dinámicas de totales, formato de moneda/porcentaje y alertas condicionales (**amarillo > 80 %** y **rojo > 100 %**).

## Arquitectura del proyecto

```text
reformas-morales-automatizacion/
├── app.py                       # Punto de entrada de la app de escritorio (y target de PyInstaller)
├── data/
│   ├── entrada/                 # Excel maestro + documentos semanales (PDF, CSV, XLSX)
│   └── salida/                  # Reporte Excel generado en modo CLI
├── docs/
│   ├── captura_gui.png          # Captura de la aplicación de escritorio
│   └── captura_resumen.png      # Captura del reporte Excel generado
├── scripts/
│   └── generar_datos.py         # Generador de datos sintéticos realistas con casos límite
├── src/
│   ├── __init__.py
│   ├── extractores.py           # Capa E: lectura de PDF, CSV y Excel bajo un esquema común
│   ├── procesador.py            # Capa T: limpieza, fuzzy matching, duplicados e incidencias
│   ├── reporte.py               # Capa L: maquetación Excel con fórmulas y formato condicional
│   ├── pipeline.py              # Orquestador desacoplado (devuelve ResultadoPipeline)
│   ├── gui.py                   # Interfaz de escritorio en CustomTkinter con hilos
│   └── main.py                  # Interfaz CLI con argparse y gestión de errores
├── requirements.txt
└── README.md
```

## Stack tecnológico
* **Python 3.13**
* **CustomTkinter** — interfaz gráfica moderna de escritorio para Windows
* **PyInstaller** — empaquetado en ejecutable único (`.exe`) sin dependencias externas
* **pandas** — transformación tabular, agrupación y control de duplicados
* **pdfplumber** — extracción de texto en facturas PDF digitales
* **RapidFuzz** — coincidencia aproximada (*fuzzy matching*) con `token_set_ratio`
* **OpenPyXL** — generación de libros Excel, estilos, fórmulas y reglas condicionales
* **fpdf2** — generación de facturas PDF de prueba para el entorno de testing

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

### 2. Ejecutar la aplicación de escritorio (GUI)
```bash
python app.py
```

### 3. Ejecutar en modo línea de comandos (CLI)
```bash
python -m src.main
```
También admite rutas personalizadas y ajuste del umbral de similitud:
```bash
python -m src.main --umbral 80 --salida data/salida/cierre_semanal.xlsx
```
Consulta todas las opciones disponibles con `python -m src.main --help`.

### 4. Compilar el ejecutable para Windows (`.exe`)
Con el entorno virtual activo y `pyinstaller` instalado (`pip install pyinstaller`):
```powershell
pyinstaller --noconfirm --onefile --windowed --name "ControlGastos_ReformasMorales" --collect-all customtkinter app.py
```
El archivo listo para distribuir se genera en `dist/ControlGastos_ReformasMorales.exe`.

### 5. Regenerar datos de prueba (opcional)
```bash
python scripts/generar_datos.py
```