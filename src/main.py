import argparse
import sys
from pathlib import Path

from src.pipeline import ejecutar_pipeline
from src.procesador import UMBRAL_SIMILITUD_DEFECTO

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


def main() -> None:
    args = parsear_argumentos()
    try:
        resultado = ejecutar_pipeline(
            ruta_maestro=args.maestro,
            carpeta_docs=args.documentos,
            ruta_salida=args.salida,
            umbral=args.umbral,
            on_progreso=print,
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

    print("\n" + "=" * 55)
    print("  PROCESO COMPLETADO - REFORMAS MORALES E HIJOS")
    print("=" * 55)
    print(f"  Registros leídos en bruto : {resultado.registros_leidos}")
    print(f"  Gastos válidos imputados  : {resultado.gastos_validos}")
    print(f"  Incidencias a revisar     : {resultado.incidencias} ({resultado.duplicados} duplicados)")
    print(f"  Obras en alerta (>80%)    : {resultado.obras_en_alerta}")
    print(f"  Reporte guardado en       : {resultado.ruta_salida}")
    print("=" * 55)


if __name__ == "__main__":
    main()