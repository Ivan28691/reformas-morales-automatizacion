import re
from pathlib import Path
import pandas as pd
import pdfplumber

# Contrato de datos: todas las fuentes devolverán exactamente estas columnas
COLUMNAS_GASTOS = [
    "archivo_origen",
    "num_documento",
    "fecha",
    "proveedor",
    "obra_sucia",
    "concepto",
    "base_imponible",
]


def cargar_maestro_obras(ruta_excel: Path) -> pd.DataFrame:
    """Lee el archivo maestro presupuestos_obras.xlsx y valida sus columnas."""
    df = pd.read_excel(ruta_excel)
    columnas_esperadas = {"codigo_obra", "nombre_obra", "presupuesto_sin_iva", "estado"}

    faltantes = columnas_esperadas - set(df.columns)
    if faltantes:
        raise ValueError(f"Al Excel maestro le faltan columnas obligatorias: {faltantes}")

    return df


def limpiar_importe_espanol(texto_importe: str) -> float:
    """Convierte '1.250,50 EUR' o '-450,00' en un float válido de Python (1250.5 / -450.0)."""
    limpio = texto_importe.replace("EUR", "").replace("€", "").strip()
    limpio = limpio.replace(".", "").replace(",", ".")
    return float(limpio)


def extraer_pdf(ruta_pdf: Path) -> dict:
    """Extrae los campos clave de una factura en PDF digital usando pdfplumber y regex."""
    with pdfplumber.open(ruta_pdf) as pdf:
        texto_completo = "\n".join(pagina.extract_text() or "" for pagina in pdf.pages)

    lineas = [linea.strip() for linea in texto_completo.splitlines() if linea.strip()]
    proveedor = lineas[0] if lineas else "DESCONOCIDO"

    def buscar_campo(patron: str) -> str:
        coincidencia = re.search(patron, texto_completo)
        return coincidencia.group(1).strip() if coincidencia else ""

    num_documento = buscar_campo(r"Numero Factura:\s*(.+)")
    fecha = buscar_campo(r"Fecha:\s*(\d{4}-\d{2}-\d{2})")
    obra_sucia = buscar_campo(r"Referencia Obra:\s*(.+)")
    concepto = buscar_campo(r"Concepto:\s*(.+)")
    base_texto = buscar_campo(r"Base Imponible:\s*(-?[\d\.]+,\d{2})")

    if not base_texto:
        raise ValueError(f"No se encontró la Base Imponible en el PDF: {ruta_pdf.name}")

    return {
        "archivo_origen": ruta_pdf.name,
        "num_documento": num_documento,
        "fecha": fecha,
        "proveedor": proveedor,
        "obra_sucia": obra_sucia,
        "concepto": concepto,
        "base_imponible": limpiar_importe_espanol(base_texto),
    }


def extraer_tabular(ruta_archivo: Path) -> pd.DataFrame:
    """Extrae albaranes de archivos CSV (separador ';') o Excel (.xlsx) ignorando el IVA."""
    extension = ruta_archivo.suffix.lower()

    if extension == ".csv":
        df = pd.read_csv(ruta_archivo, sep=";", encoding="utf-8-sig")
    elif extension in (".xlsx", ".xls"):
        df = pd.read_excel(ruta_archivo)
    else:
        raise ValueError(f"Formato tabular no soportado: {ruta_archivo.name}")

    # Renombramos 'obra_referencia' a 'obra_sucia' para cumplir nuestro contrato de datos
    df = df.rename(columns={"obra_referencia": "obra_sucia"})
    df["archivo_origen"] = ruta_archivo.name
    df["fecha"] = df["fecha"].astype(str)
    df["base_imponible"] = pd.to_numeric(df["base_imponible"], errors="coerce")

    # Al seleccionar solo COLUMNAS_GASTOS descartamos automáticamente 'total_con_iva'
    return df[COLUMNAS_GASTOS]


def cargar_documentos_semana(carpeta_docs: Path) -> pd.DataFrame:
    """Recorre todos los PDFs, CSVs y Excels de la carpeta y los unifica en un DataFrame."""
    registros_pdf = []
    tablas_extraidas = []

    for ruta in sorted(carpeta_docs.iterdir()):
        # Ignoramos carpetas y archivos temporales ocultos de Excel (~$...)
        if not ruta.is_file() or ruta.name.startswith("~$"):
            continue

        extension = ruta.suffix.lower()

        if extension == ".pdf":
            registros_pdf.append(extraer_pdf(ruta))
        elif extension in (".csv", ".xlsx", ".xls"):
            tablas_extraidas.append(extraer_tabular(ruta))
        else:
            print(f"[AVISO] Archivo ignorado por formato no soportado: {ruta.name}")

    if registros_pdf:
        tablas_extraidas.insert(0, pd.DataFrame(registros_pdf, columns=COLUMNAS_GASTOS))

    if not tablas_extraidas:g
        return pd.DataFrame(columns=COLUMNAS_GASTOS)

    return pd.concat(tablas_extraidas, ignore_index=True)


# Bloque de prueba rápida para testear este módulo de forma aislada
if __name__ == "__main__":
    raiz = Path(__file__).resolve().parent.parent
    ruta_maestro = raiz / "data" / "entrada" / "presupuestos_obras.xlsx"
    carpeta_docs = raiz / "data" / "entrada" / "documentos_semana"

    print("=== 1. MAESTRO DE OBRAS ===")
    df_maestro = cargar_maestro_obras(ruta_maestro)
    print(df_maestro.to_string(index=False))

    print("\n=== 2. GASTOS EXTRAÍDOS EN BRUTO ===")
    df_gastos = cargar_documentos_semana(carpeta_docs)
    print(f"Total filas extraídas: {len(df_gastos)}\n")
    print(df_gastos[["archivo_origen", "num_documento", "obra_sucia", "base_imponible"]].to_string(index=False))