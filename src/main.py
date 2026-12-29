import argparse
import sys
from pathlib import Path

from src.extractores import cargar_documentos_semana, cargar_maestro_obras
from src.procesador import UMBRAL_SIMILITUD_DEFECTO, procesar_gastos
from src.reporte import generar_excel_reporte

RAIZ_PROYECTO = Path(__file__).resolve().parent.parent


def parsear_argumentos() -> argparse.Namespace:
    """Define las opciones configurables por línea de comandos."""
    parser = argparse.ArgumentParser(
        description="Automatización de control de gastos semanales - Reformas Morales e Hijos."
    )
    parser.add_argument(
        "--maestro",
        type=Path,
        default=RAIZ_PROYECTO / "data" / "entrada" / "presupuestos_obras.xlsx",
        help="Ruta al Excel maestro de presupuestos por obra.",
    )
    parser.add_argument(
        "--documentos",
        type=Path,
        default=RAIZ_PROYECTO / "data" / "entrada" / "documentos_semana",
        help="Carpeta que contiene los PDFs, CSVs y Excels de la semana.",
    )
    parser.add_argument(
        "--salida",
        type=Path,
        default=RAIZ_PROYECTO / "data" / "salida" / "reporte_gastos_semanal.xlsx",
        help="Ruta donde se guardará el Excel resumen final.",
    )
    parser.add_argument(
        "--umbral",
        type=int,
        default=UMBRAL_SIMILITUD_DEFECTO,
        help="Similitud mínima (0-100) para asignar una obra automáticamente (defecto: 75).",
    )
    return parser.parse_args()


def ejecutar_pipeline(
    ruta_maestro: Path,
    carpeta_docs: Path,
    ruta_salida: Path,
    umbral: int,
) -> None:
    """Ejecuta el flujo completo ETL: Extracción -> Transformación -> Reporte Excel."""
    if not ruta_maestro.exists():
        raise FileNotFoundError(f"No se encontró el Excel maestro en: {ruta_maestro}")

    if not carpeta_docs.exists() or not carpeta_docs.is_dir():
        raise FileNotFoundError(f"No se encontró la carpeta de documentos en: {carpeta_docs}")

    print("1/3 Leyendo Excel maestro y documentos de la semana...")
    df_maestro = cargar_maestro_obras(ruta_maestro)
    df_gastos = cargar_documentos_semana(carpeta_docs)

    if df_gastos.empty:
        print("[AVISO] No se encontraron documentos válidos (PDF/CSV/Excel) para procesar.")
        return

    print(f"2/3 Aplicando reglas de negocio (umbral fuzzy: {umbral}%)...")
    df_resumen, df_validos, df_incidencias = procesar_gastos(
        df_maestro, df_gastos, umbral_similitud=umbral
    )

    print("3/3 Generando reporte Excel con formato condicional...")
    archivo_generado = generar_excel_reporte(
        df_resumen, df_validos, df_incidencias, ruta_salida
    )

    # Resumen ejecutivo en terminal
    obras_en_alerta = df_resumen[df_resumen["porcentaje_consumido"] > 0.8]
    print("\n" + "=" * 55)
    print("  PROCESO COMPLETADO - REFORMAS MORALES E HIJOS")
    print("=" * 55)
    print(f"  Registros leídos en bruto : {len(df_gastos)}")
    print(f"  Gastos válidos imputados  : {len(df_validos)}")
    print(f"  Incidencias a revisar     : {len(df_incidencias)}")
    print(f"  Obras en alerta (>80%)    : {len(obras_en_alerta)}")
    print(f"  Reporte guardado en       : {archivo_generado}")
    print("=" * 55)


def main() -> None:
    args = parsear_argumentos()
    try:
        ejecutar_pipeline(
            ruta_maestro=args.maestro,
            carpeta_docs=args.documentos,
            ruta_salida=args.salida,
            umbral=args.umbral,
        )
    except PermissionError:
        print(
            f"\n[ERROR] No se pudo escribir '{args.salida.name}'. "
            "Comprueba que no lo tienes abierto en otro programa."
        )
        sys.exit(1)
    except (FileNotFoundError, ValueError) as error:
        print(f"\n[ERROR] {error}")
        sys.exit(1)


if __name__ == "__main__":
    main()