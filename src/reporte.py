from pathlib import Path
import pandas as pd
from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Paleta corporativa sobria (azul marino + alertas suaves legibles)
RELLENO_CABECERA = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
RELLENO_TOTAL = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
RELLENO_AMARILLO = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
RELLENO_ROJO = PatternFill(start_color="F8CBAD", end_color="F8CBAD", fill_type="solid")

FUENTE_CABECERA = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
FUENTE_NORMAL = Font(name="Calibri", size=11, color="000000")
FUENTE_NEGRITA = Font(name="Calibri", size=11, bold=True, color="000000")
FUENTE_AMARILLA = Font(name="Calibri", size=11, bold=True, color="9C6500")
FUENTE_ROJA = Font(name="Calibri", size=11, bold=True, color="9C0006")

BORDE_SUAVE = Border(
    left=Side(style="thin", color="D9D9D9"),
    right=Side(style="thin", color="D9D9D9"),
    top=Side(style="thin", color="D9D9D9"),
    bottom=Side(style="thin", color="D9D9D9"),
)

FORMATO_EUROS = '#,##0.00 "€"'
FORMATO_PORCENTAJE = "0.0%"


def escribir_tabla_en_hoja(ws, df: pd.DataFrame, mapa_cabeceras: dict[str, str]) -> int:
    """Vuelca un DataFrame en una hoja de openpyxl con cabeceras estilizadas y bordes."""
    df_limpio = df.rename(columns=mapa_cabeceras)
    columnas = list(df_limpio.columns)

    # Fila 1: Cabeceras
    ws.append(columnas)
    for col_idx in range(1, len(columnas) + 1):
        celda = ws.cell(row=1, column=col_idx)
        celda.fill = RELLENO_CABECERA
        celda.font = FUENTE_CABECERA
        celda.alignment = Alignment(horizontal="center", vertical="center")
        celda.border = BORDE_SUAVE
    ws.row_dimensions[1].height = 24

    # Filas de datos (convertimos NaN en None para evitar errores en Excel)
    for fila in df_limpio.itertuples(index=False, name=None):
        fila_segura = [None if pd.isna(v) else v for v in fila]
        ws.append(fila_segura)

    ultima_fila = ws.max_row

    # Estilos básicos para todas las celdas de datos
    for fila_idx in range(2, ultima_fila + 1):
        for col_idx in range(1, len(columnas) + 1):
            celda = ws.cell(row=fila_idx, column=col_idx)
            celda.font = FUENTE_NORMAL
            celda.border = BORDE_SUAVE

    # Inmovilizar fila superior y activar autofiltros
    ws.freeze_panes = "A2"
    ultima_col_letra = get_column_letter(len(columnas))
    ws.auto_filter.ref = f"A1:{ultima_col_letra}{ultima_fila}"

    return ultima_fila


def ajustar_anchos(ws) -> None:
    """Calcula un ancho cómodo para cada columna según el texto más largo."""
    for col in ws.columns:
        letra_col = get_column_letter(col[0].column)
        max_largo = 12

        for celda in col:
            valor = "" if celda.value is None else str(celda.value)
            # Si es una fórmula (=SUM...) no medimos la fórmula sino un ancho estándar
            if valor.startswith("="):
                continue
            max_largo = max(max_largo, len(valor))

        ws.column_dimensions[letra_col].width = min(max_largo + 4, 48)


def generar_excel_reporte(
    df_resumen: pd.DataFrame,
    df_validos: pd.DataFrame,
    df_incidencias: pd.DataFrame,
    ruta_salida: Path,
) -> Path:
    """Crea el libro Excel final con las 3 hojas solicitadas por el cliente."""
    ruta_salida.parent.mkdir(parents=True, exist_ok=True)
    wb = Workbook()

    # =========================================================================
    # HOJA 1: RESUMEN POR OBRA
    # =========================================================================
    ws_resumen = wb.active
    assert ws_resumen is not None
    ws_resumen.title = "Resumen por Obra"
    ws_resumen.sheet_properties.tabColor = "1F4E78"

    cabeceras_resumen = {
        "codigo_obra": "Código Obra",
        "nombre_obra": "Nombre Oficial de la Obra",
        "estado": "Estado",
        "presupuesto_sin_iva": "Presupuestado (sin IVA)",
        "gastado_real": "Gastado Real (sin IVA)",
        "restante": "Restante",
        "porcentaje_consumido": "% Consumido",
    }
    ultima_fila_datos = escribir_tabla_en_hoja(ws_resumen, df_resumen, cabeceras_resumen)

    # Formato de moneda (cols D, E, F) y porcentaje (col G)
    for fila_idx in range(2, ultima_fila_datos + 1):
        for col_idx in (4, 5, 6):
            ws_resumen.cell(row=fila_idx, column=col_idx).number_format = FORMATO_EUROS
        ws_resumen.cell(row=fila_idx, column=7).number_format = FORMATO_PORCENTAJE
        ws_resumen.cell(row=fila_idx, column=7).alignment = Alignment(horizontal="center")

    # Formato condicional en la columna G (% Consumido): rojo > 100%, amarillo > 80%
    if ultima_fila_datos >= 2:
        rango_pct = f"G2:G{ultima_fila_datos}"
        regla_roja = CellIsRule(
            operator="greaterThan",
            formula=["1"],
            stopIfTrue=True,
            fill=RELLENO_ROJO,
            font=FUENTE_ROJA,
        )
        regla_amarilla = CellIsRule(
            operator="greaterThan",
            formula=["0.8"],
            stopIfTrue=True,
            fill=RELLENO_AMARILLO,
            font=FUENTE_AMARILLA,
        )
        ws_resumen.conditional_formatting.add(rango_pct, regla_roja)
        ws_resumen.conditional_formatting.add(rango_pct, regla_amarilla)

        # Fila de TOTALES dinámicos al final de la tabla
        fila_total = ultima_fila_datos + 1
        ws_resumen.cell(row=fila_total, column=1, value="TOTAL")
        ws_resumen.cell(row=fila_total, column=4, value=f"=SUM(D2:D{ultima_fila_datos})")
        ws_resumen.cell(row=fila_total, column=5, value=f"=SUM(E2:E{ultima_fila_datos})")
        ws_resumen.cell(row=fila_total, column=6, value=f"=SUM(F2:F{ultima_fila_datos})")
        ws_resumen.cell(row=fila_total, column=7, value=f"=IF(D{fila_total}=0,0,E{fila_total}/D{fila_total})")

        for col_idx in range(1, 8):
            celda = ws_resumen.cell(row=fila_total, column=col_idx)
            celda.fill = RELLENO_TOTAL
            celda.font = FUENTE_NEGRITA
            celda.border = BORDE_SUAVE
            if col_idx in (4, 5, 6):
                celda.number_format = FORMATO_EUROS
            elif col_idx == 7:
                celda.number_format = FORMATO_PORCENTAJE
                celda.alignment = Alignment(horizontal="center")

    ajustar_anchos(ws_resumen)

    # =========================================================================
    # HOJA 2: DETALLE DE GASTOS
    # =========================================================================
    ws_detalle = wb.create_sheet(title="Detalle de Gastos")
    ws_detalle.sheet_properties.tabColor = "2E75B6"

    cabeceras_detalle = {
        "fecha": "Fecha",
        "codigo_obra": "Código Obra",
        "nombre_obra": "Obra Oficial",
        "proveedor": "Proveedor",
        "num_documento": "Nº Documento",
        "concepto": "Concepto",
        "base_imponible": "Base Imponible (sin IVA)",
        "obra_sucia": "Referencia Original",
        "similitud_pct": "Similitud (%)",
        "archivo_origen": "Archivo Origen",
    }
    ultima_fila_det = escribir_tabla_en_hoja(ws_detalle, df_validos, cabeceras_detalle)

    for fila_idx in range(2, ultima_fila_det + 1):
        ws_detalle.cell(row=fila_idx, column=7).number_format = FORMATO_EUROS
        ws_detalle.cell(row=fila_idx, column=9).number_format = "0.0"
        ws_detalle.cell(row=fila_idx, column=9).alignment = Alignment(horizontal="center")

    ajustar_anchos(ws_detalle)

    # =========================================================================
    # HOJA 3: REVISAR / INCIDENCIAS
    # =========================================================================
    ws_incidencias = wb.create_sheet(title="Revisar - Incidencias")
    ws_incidencias.sheet_properties.tabColor = "C00000" if not df_incidencias.empty else "70AD47"

    cabeceras_incidencias = {
        "fecha": "Fecha",
        "proveedor": "Proveedor",
        "num_documento": "Nº Documento",
        "obra_sucia": "Referencia Original",
        "base_imponible": "Base Imponible (sin IVA)",
        "motivo_incidencia": "Motivo de Revisión",
        "archivo_origen": "Archivo Origen",
    }
    ultima_fila_inc = escribir_tabla_en_hoja(ws_incidencias, df_incidencias, cabeceras_incidencias)

    for fila_idx in range(2, ultima_fila_inc + 1):
        ws_incidencias.cell(row=fila_idx, column=5).number_format = FORMATO_EUROS

    ajustar_anchos(ws_incidencias)

    wb.save(ruta_salida)
    return ruta_salida


# Bloque de prueba aislada para generar el Excel y revisarlo visualmente
if __name__ == "__main__":
    from src.extractores import cargar_maestro_obras, cargar_documentos_semana
    from src.procesador import procesar_gastos

    raiz = Path(__file__).resolve().parent.parent
    df_maestro = cargar_maestro_obras(raiz / "data" / "entrada" / "presupuestos_obras.xlsx")
    df_gastos = cargar_documentos_semana(raiz / "data" / "entrada" / "documentos_semana")

    df_resumen, df_validos, df_incidencias = procesar_gastos(df_maestro, df_gastos)

    ruta_excel = raiz / "data" / "salida" / "reporte_gastos_semanal.xlsx"
    generar_excel_reporte(df_resumen, df_validos, df_incidencias, ruta_excel)
    print(f"[OK] Reporte generado en: {ruta_excel}")