from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path

from src.extractores import cargar_documentos_semana, cargar_maestro_obras
from src.procesador import UMBRAL_SIMILITUD_DEFECTO, procesar_gastos
from src.reporte import generar_excel_reporte


@dataclass
class ResultadoPipeline:
    """Resumen estructurado del proceso para consumir desde CLI o interfaz gráfica."""

    registros_leidos: int
    gastos_validos: int
    incidencias: int
    duplicados: int
    obras_en_alerta: int
    ruta_salida: Path


def ejecutar_pipeline(
    ruta_maestro: Path,
    carpeta_docs: Path,
    ruta_salida: Path,
    umbral: int = UMBRAL_SIMILITUD_DEFECTO,
    on_progreso: Callable[[str], None] | None = None,
) -> ResultadoPipeline:
    """Ejecuta el flujo completo ETL y devuelve un objeto con los contadores finales."""

    def notificar(mensaje: str) -> None:
        if on_progreso is not None:
            on_progreso(mensaje)

    if not ruta_maestro.is_file():
        raise FileNotFoundError(f"No se encontró el Excel maestro en: {ruta_maestro}")

    if not carpeta_docs.is_dir():
        raise FileNotFoundError(f"No se encontró la carpeta de documentos en: {carpeta_docs}")

    notificar("1/3 Leyendo Excel maestro y documentos de la semana...")
    df_maestro = cargar_maestro_obras(ruta_maestro)
    df_gastos = cargar_documentos_semana(carpeta_docs)

    if df_gastos.empty:
        raise ValueError(
            "No se encontraron documentos válidos (PDF, CSV o Excel) en la carpeta seleccionada."
        )

    notificar(f"2/3 Aplicando reglas de negocio (umbral fuzzy: {umbral}%)...")
    df_resumen, df_validos, df_incidencias = procesar_gastos(
        df_maestro, df_gastos, umbral_similitud=umbral
    )

    notificar("3/3 Generando reporte Excel con formato condicional...")
    archivo_generado = generar_excel_reporte(
        df_resumen, df_validos, df_incidencias, ruta_salida
    )

    if df_incidencias.empty:
        num_duplicados = 0
    else:
        num_duplicados = int(
            df_incidencias["motivo_incidencia"]
            .str.contains("duplicado", case=False, na=False)
            .sum()
        )

    obras_en_alerta = int((df_resumen["porcentaje_consumido"] > 0.8).sum())

    return ResultadoPipeline(
        registros_leidos=len(df_gastos),
        gastos_validos=len(df_validos),
        incidencias=len(df_incidencias),
        duplicados=num_duplicados,
        obras_en_alerta=obras_en_alerta,
        ruta_salida=archivo_generado,
    )