import re
import unicodedata
import pandas as pd
from rapidfuzz import fuzz, process

# Palabras genéricas del sector reformas/direcciones que meten ruido al comparar nombres
PALABRAS_RUIDO = {
    "reforma", "integral", "piso", "local", "comercial", "chalet", "adosado",
    "oficina", "bano", "cocina", "calle", "c", "av", "avda", "avenida",
    "pza", "plaza", "y", "de", "del", "la", "el", "las", "los",
}

UMBRAL_SIMILITUD_DEFECTO = 75


def normalizar_para_busqueda(texto: str) -> str:
    """Limpia tildes, símbolos y palabras genéricas para mejorar el fuzzy matching."""
    if not isinstance(texto, str):
        return ""

    # 1. Quitar tildes y pasar a minúsculas ('España' -> 'espana')
    sin_tildes = unicodedata.normalize("NFKD", texto).encode("ascii", "ignore").decode("utf-8")
    limpio = re.sub(r"[^a-z0-9\s]", " ", sin_tildes.lower())

    # 2. Quedarnos solo con las palabras distintivas de la obra (ej. 'mayor 14', 'europa 8')
    palabras_clave = [p for p in limpio.split() if p not in PALABRAS_RUIDO]
    return " ".join(palabras_clave)


def buscar_obra_oficial(
    obra_sucia: str,
    catalogo_busqueda: dict[str, tuple[str, str]],
    umbral: int,
) -> tuple[str | None, str | None, float]:
    """
    Cruza un nombre de obra sucio con el catálogo oficial usando RapidFuzz.
    Devuelve (codigo_obra, nombre_oficial, porcentaje_similitud).
    """
    texto_limpio = normalizar_para_busqueda(obra_sucia)
    if not texto_limpio:
        return None, None, 0.0

    # Comparamos contra las claves normalizadas del maestro usando token_set_ratio
    resultado = process.extractOne(
        texto_limpio,
        list(catalogo_busqueda.keys()),
        scorer=fuzz.token_set_ratio,
    )

    if not resultado:
        return None, None, 0.0

    clave_ganadora, puntuacion, _ = resultado

    if puntuacion >= umbral:
        codigo, nombre_oficial = catalogo_busqueda[clave_ganadora]
        return codigo, nombre_oficial, round(puntuacion, 1)

    return None, None, round(puntuacion, 1)


def construir_resumen_obras(df_maestro: pd.DataFrame, df_validos: pd.DataFrame) -> pd.DataFrame:
    """Agrupa los gastos válidos por obra y calcula restante y porcentaje consumido."""
    if df_validos.empty:
        gastos_por_obra = pd.DataFrame(columns=["codigo_obra", "gastado_real"])
    else:
        gastos_por_obra = (
            df_validos.groupby("codigo_obra", as_index=False)["base_imponible"]
            .sum()
            .rename(columns={"base_imponible": "gastado_real"})
        )

    # Left merge: mantiene todas las obras del maestro aunque tengan 0 € de gasto
    resumen = df_maestro.merge(gastos_por_obra, on="codigo_obra", how="left")
    resumen["gastado_real"] = resumen["gastado_real"].fillna(0.0).round(2)
    resumen["restante"] = (resumen["presupuesto_sin_iva"] - resumen["gastado_real"]).round(2)

    # Porcentaje en formato decimal (0.8624 = 86.24%) para el formato % de Excel
    resumen["porcentaje_consumido"] = (
        resumen["gastado_real"] / resumen["presupuesto_sin_iva"]
    ).round(4)

    columnas_orden = [
        "codigo_obra",
        "nombre_obra",
        "estado",
        "presupuesto_sin_iva",
        "gastado_real",
        "restante",
        "porcentaje_consumido",
    ]
    return resumen[columnas_orden]


def procesar_gastos(
    df_maestro: pd.DataFrame,
    df_gastos: pd.DataFrame,
    umbral_similitud: int = UMBRAL_SIMILITUD_DEFECTO,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """
    Aplica las reglas de negocio:
    1. Separa documentos duplicados.
    2. Valida que el importe sea numérico (acepta negativos para abonos).
    3. Asigna la obra oficial mediante fuzzy matching o envía a incidencias.
    4. Genera el resumen presupuestario por obra.
    """
    # Preparamos el diccionario de búsqueda: {'mayor 14': ('OB-001', 'Reforma Integral...')}
    catalogo_busqueda: dict[str, tuple[str, str]] = {}
    for _, fila in df_maestro.iterrows():
        clave = normalizar_para_busqueda(fila["nombre_obra"]) or str(fila["nombre_obra"]).lower()
        catalogo_busqueda[clave] = (fila["codigo_obra"], fila["nombre_obra"])

    df = df_gastos.copy()
    df["_clave_prov"] = df["proveedor"].astype(str).str.strip().str.upper()
    df["_clave_doc"] = df["num_documento"].astype(str).str.strip().str.upper()

    # Regla 1: Detectar duplicados (mismo proveedor + mismo número de documento)
    es_duplicado = df.duplicated(subset=["_clave_prov", "_clave_doc"], keep="first")

    filas_validas = []
    filas_incidencias = []

    for idx, fila in df.iterrows():
        registro = fila.drop(labels=["_clave_prov", "_clave_doc"]).to_dict()

        if es_duplicado.loc[idx]:
            registro["motivo_incidencia"] = "Documento duplicado (mismo proveedor y nº documento)"
            filas_incidencias.append(registro)
            continue

        if pd.isna(registro["base_imponible"]):
            registro["motivo_incidencia"] = "Importe base imponible vacío o no numérico"
            filas_incidencias.append(registro)
            continue

        # Regla 2: Normalización de nombre de obra con fuzzy matching
        codigo, nombre_oficial, similitud = buscar_obra_oficial(
            registro["obra_sucia"], catalogo_busqueda, umbral_similitud
        )

        if codigo is None:
            registro["motivo_incidencia"] = (
                f"Obra no identificada con seguridad (mejor similitud: {similitud:.0f}%)"
            )
            filas_incidencias.append(registro)
        else:
            registro["codigo_obra"] = codigo
            registro["nombre_obra"] = nombre_oficial
            registro["similitud_pct"] = similitud
            filas_validas.append(registro)

    columnas_validos = [
        "fecha",
        "codigo_obra",
        "nombre_obra",
        "proveedor",
        "num_documento",
        "concepto",
        "base_imponible",
        "obra_sucia",
        "similitud_pct",
        "archivo_origen",
    ]
    columnas_incidencias = [
        "fecha",
        "proveedor",
        "num_documento",
        "obra_sucia",
        "base_imponible",
        "motivo_incidencia",
        "archivo_origen",
    ]

    df_validos = pd.DataFrame(filas_validas, columns=columnas_validos)
    if not df_validos.empty:
        df_validos = df_validos.sort_values(by=["codigo_obra", "fecha"]).reset_index(drop=True)

    df_incidencias = pd.DataFrame(filas_incidencias, columns=columnas_incidencias)
    df_resumen = construir_resumen_obras(df_maestro, df_validos)

    return df_resumen, df_validos, df_incidencias


# Bloque de prueba aislada para verificar las reglas de negocio
if __name__ == "__main__":
    from pathlib import Path
    from src.extractores import cargar_maestro_obras, cargar_documentos_semana

    raiz = Path(__file__).resolve().parent.parent
    df_maestro = cargar_maestro_obras(raiz / "data" / "entrada" / "presupuestos_obras.xlsx")
    df_gastos = cargar_documentos_semana(raiz / "data" / "entrada" / "documentos_semana")

    df_resumen, df_validos, df_incidencias = procesar_gastos(df_maestro, df_gastos)

    print("=== HOJA 1: RESUMEN POR OBRA ===")
    print(df_resumen.to_string(index=False))

    print(f"\n=== HOJA 2: GASTOS VÁLIDOS ({len(df_validos)} filas) ===")
    print(df_validos[["codigo_obra", "num_documento", "obra_sucia", "base_imponible", "similitud_pct"]].to_string(index=False))

    print(f"\n=== HOJA 3: INCIDENCIAS ({len(df_incidencias)} filas) ===")
    print(df_incidencias[["num_documento", "obra_sucia", "base_imponible", "motivo_incidencia"]].to_string(index=False))