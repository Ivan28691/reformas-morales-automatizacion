from pathlib import Path
import pandas as pd
from fpdf import FPDF

# Rutas principales usando pathlib (se calculan respecto a la raíz del proyecto)
RAIZ_PROYECTO = Path(__file__).resolve().parent.parent
CARPETA_ENTRADA = RAIZ_PROYECTO / "data" / "entrada"
CARPETA_DOCS = CARPETA_ENTRADA / "documentos_semana"


def formatear_euros(valor: float) -> str:
    """Convierte 1250.5 a '1.250,50 EUR' (formato español habitual en facturas)."""
    return f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".") + " EUR"


def crear_excel_maestro() -> None:
    """Genera el archivo presupuestos_obras.xlsx con los datos oficiales."""
    obras = [
        {
            "codigo_obra": "OB-001",
            "nombre_obra": "Reforma Integral Calle Mayor 14",
            "presupuesto_sin_iva": 12000.00,
            "estado": "Activa",
        },
        {
            "codigo_obra": "OB-002",
            "nombre_obra": "Baño y Cocina Avenida Europa 8",
            "presupuesto_sin_iva": 8500.00,
            "estado": "Activa",
        },
        {
            "codigo_obra": "OB-003",
            "nombre_obra": "Local Comercial Plaza España 3",
            "presupuesto_sin_iva": 15000.00,
            "estado": "Activa",
        },
        {
            "codigo_obra": "OB-004",
            "nombre_obra": "Chalet Adosado Las Rozas",
            "presupuesto_sin_iva": 6000.00,
            "estado": "Activa",
        },
        {
            "codigo_obra": "OB-005",
            "nombre_obra": "Reforma Oficina Gran Vía 22",
            "presupuesto_sin_iva": 10000.00,
            "estado": "Terminada",
        },
    ]

    df = pd.DataFrame(obras)
    ruta_excel = CARPETA_ENTRADA / "presupuestos_obras.xlsx"
    df.to_excel(ruta_excel, index=False)
    print(f"[OK] Maestro creado: {ruta_excel.name}")


def generar_pdf_factura(datos: dict) -> None:
    """Crea un PDF digital con texto seleccionable simulando una factura real."""
    base = datos["base_imponible"]
    iva = round(base * 0.21, 2)
    total = round(base + iva, 2)

    pdf = FPDF()
    pdf.add_page()

    # Cabecera del proveedor
    pdf.set_font("Helvetica", "B", 16)
    pdf.cell(0, 10, datos["proveedor"], new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 11)
    pdf.cell(0, 7, f"Tipo Documento: {datos['tipo']}", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 7, f"Numero Factura: {datos['num_factura']}", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 7, f"Fecha: {datos['fecha']}", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(5)

    # Datos del cliente y obra (aquí vienen los nombres sucios)
    pdf.set_font("Helvetica", "B", 12)
    pdf.cell(0, 8, "Cliente: Reformas Morales e Hijos S.L.", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 11)
    pdf.cell(0, 7, f"Referencia Obra: {datos['obra_sucia']}", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 7, f"Concepto: {datos['concepto']}", new_x="LMARGIN", new_y="NEXT")
    pdf.ln(8)

    # Desglose económico
    pdf.set_font("Helvetica", "B", 12)
    pdf.cell(0, 8, "RESUMEN DE IMPORTES", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "", 11)
    pdf.cell(0, 7, f"Base Imponible: {formatear_euros(base)}", new_x="LMARGIN", new_y="NEXT")
    pdf.cell(0, 7, f"IVA (21%): {formatear_euros(iva)}", new_x="LMARGIN", new_y="NEXT")
    pdf.set_font("Helvetica", "B", 11)
    pdf.cell(0, 8, f"Total Factura: {formatear_euros(total)}", new_x="LMARGIN", new_y="NEXT")

    ruta_pdf = CARPETA_DOCS / datos["archivo"]
    pdf.output(str(ruta_pdf))


def crear_facturas_pdf() -> None:
    """Genera un lote de facturas PDF con casos normales, abonos, duplicados e incidencias."""
    facturas = [
        # --- OB-001 (Calle Mayor 14) -> quedará en VERDE ---
        {
            "archivo": "obramat_FAC-OBR-1001.pdf",
            "proveedor": "OBRAMAT MATERIALES S.A.",
            "tipo": "FACTURA",
            "num_factura": "FAC-OBR-1001",
            "fecha": "2026-12-21",
            "obra_sucia": "C/ Mayor 14",
            "concepto": "Pladur, perfiles metalicos y pasta de juntas",
            "base_imponible": 3200.00,
        },
        {
            "archivo": "leroy_FAC-LM-2001.pdf",
            "proveedor": "LEROY MERLIN PRO",
            "tipo": "FACTURA",
            "num_factura": "FAC-LM-2001",
            "fecha": "2026-12-22",
            "obra_sucia": "Piso Mayor",
            "concepto": "Tarima flotante roble y rodapies",
            "base_imponible": 1850.50,
        },
        {
            "archivo": "obramat_AB-OBR-1001_abono.pdf",
            "proveedor": "OBRAMAT MATERIALES S.A.",
            "tipo": "FACTURA RECTIFICATIVA / ABONO",
            "num_factura": "AB-OBR-1001",
            "fecha": "2026-12-23",
            "obra_sucia": "Reforma Mayor 14",
            "concepto": "Devolucion de 12 placas de pladur sobrantes",
            "base_imponible": -450.00,
        },
        {
            "archivo": "fontaneria_FAC-FG-301.pdf",
            "proveedor": "ALMACEN FONTANERIA GARCIA",
            "tipo": "FACTURA",
            "num_factura": "FAC-FG-301",
            "fecha": "2026-12-23",
            "obra_sucia": "Calle Mayor 14",
            "concepto": "Tuberia multicapa, llaves de paso y griferia",
            "base_imponible": 1400.00,
        },
        # --- OB-002 (Avenida Europa 8) -> quedará en AMARILLO (>80%) ---
        {
            "archivo": "obramat_FAC-OBR-1002.pdf",
            "proveedor": "OBRAMAT MATERIALES S.A.",
            "tipo": "FACTURA",
            "num_factura": "FAC-OBR-1002",
            "fecha": "2026-12-21",
            "obra_sucia": "Avda Europa 8",
            "concepto": "Azulejos porcelanicos, cemento cola y mortero",
            "base_imponible": 3900.00,
        },
        {
            "archivo": "fontaneria_FAC-FG-302.pdf",
            "proveedor": "ALMACEN FONTANERIA GARCIA",
            "tipo": "FACTURA",
            "num_factura": "FAC-FG-302",
            "fecha": "2026-12-22",
            "obra_sucia": "Baño Av. Europa",
            "concepto": "Plato de ducha resina, mampara e inodoro",
            "base_imponible": 2150.00,
        },
        # --- OB-003 (Plaza España 3) -> quedará en VERDE ---
        {
            "archivo": "leroy_FAC-LM-2002.pdf",
            "proveedor": "LEROY MERLIN PRO",
            "tipo": "FACTURA",
            "num_factura": "FAC-LM-2002",
            "fecha": "2026-12-22",
            "obra_sucia": "Local Pza España",
            "concepto": "Falso techo registrable y pintura plastica",
            "base_imponible": 4100.00,
        },
        {
            "archivo": "obramat_FAC-OBR-1003.pdf",
            "proveedor": "OBRAMAT MATERIALES S.A.",
            "tipo": "FACTURA",
            "num_factura": "FAC-OBR-1003",
            "fecha": "2026-12-24",
            "obra_sucia": "Plaza España 3",
            "concepto": "Ladrillo hueco, yeso y sacos de arena",
            "base_imponible": 2300.00,
        },
        # --- OB-004 (Chalet Las Rozas) -> quedará en ROJO (>100%) ---
        {
            "archivo": "obramat_FAC-OBR-1004.pdf",
            "proveedor": "OBRAMAT MATERIALES S.A.",
            "tipo": "FACTURA",
            "num_factura": "FAC-OBR-1004",
            "fecha": "2026-12-21",
            "obra_sucia": "Chalet Las Rozas",
            "concepto": "Aislamiento termico SATE y revestimiento fachada",
            "base_imponible": 3850.00,
        },
        {
            "archivo": "leroy_FAC-LM-2003.pdf",
            "proveedor": "LEROY MERLIN PRO",
            "tipo": "FACTURA",
            "num_factura": "FAC-LM-2003",
            "fecha": "2026-12-23",
            "obra_sucia": "Adosado Rozas",
            "concepto": "Ventanas PVC doble acristalamiento",
            "base_imponible": 2100.00,
        },
        # --- TRAMPA 1: DUPLICADO (misma factura que FAC-OBR-1001, reenviada) ---
        {
            "archivo": "obramat_FAC-OBR-1001_REENVIADA.pdf",
            "proveedor": "OBRAMAT MATERIALES S.A.",
            "tipo": "FACTURA",
            "num_factura": "FAC-OBR-1001",
            "fecha": "2026-12-21",
            "obra_sucia": "C/ Mayor 14",
            "concepto": "Pladur, perfiles metalicos y pasta de juntas",
            "base_imponible": 3200.00,
        },
        # --- TRAMPA 2: OBRA NO IDENTIFICABLE (irá a Incidencias) ---
        {
            "archivo": "fontaneria_FAC-FG-303.pdf",
            "proveedor": "ALMACEN FONTANERIA GARCIA",
            "tipo": "FACTURA",
            "num_factura": "FAC-FG-303",
            "fecha": "2026-12-24",
            "obra_sucia": "Nave Almacen / Varios",
            "concepto": "Material de stock y herramientas varias",
            "base_imponible": 890.00,
        },
    ]

    for factura in facturas:
        generar_pdf_factura(factura)

    print(f"[OK] {len(facturas)} facturas PDF creadas en: {CARPETA_DOCS.name}/")


def crear_archivos_electricidad() -> None:
    """Genera un CSV y un Excel simulando los albaranes del almacén de electricidad."""
    # Archivo 1: CSV con separador ';' (típico en España)
    albaranes_csv = [
        {
            "num_documento": "ALB-EL-01",
            "fecha": "2026-12-21",
            "proveedor": "ELECTRICIDAD NORTE S.L.",
            "obra_referencia": "Reforma Mayor",
            "concepto": "Cableado 2.5mm, mecanismos Simon y cuadro magnetotermicos",
            "base_imponible": 620.00,
            "total_con_iva": 750.20,
        },
        {
            "num_documento": "ALB-EL-02",
            "fecha": "2026-12-22",
            "proveedor": "ELECTRICIDAD NORTE S.L.",
            "obra_referencia": "Cocina Europa 8",
            "concepto": "Tiras LED, enchufes encimera y diferenciales",
            "base_imponible": 1280.00,
            "total_con_iva": 1548.80,
        },
        # Trampa: obra sin asignar
        {
            "num_documento": "ALB-EL-03",
            "fecha": "2026-12-23",
            "proveedor": "ELECTRICIDAD NORTE S.L.",
            "obra_referencia": "Pedido sin asignar",
            "concepto": "Focos de obra portatiles y alargadores",
            "base_imponible": 310.00,
            "total_con_iva": 375.10,
        },
    ]
    ruta_csv = CARPETA_DOCS / "electricidad_albaranes_lunes_miercoles.csv"
    pd.DataFrame(albaranes_csv).to_csv(ruta_csv, index=False, sep=";", encoding="utf-8-sig")

    # Archivo 2: Excel con varios albaranes (incluye un duplicado del CSV: ALB-EL-02)
    albaranes_xlsx = [
        {
            "num_documento": "ALB-EL-10",
            "fecha": "2026-12-23",
            "proveedor": "ELECTRICIDAD NORTE S.L.",
            "obra_referencia": "Local Plaza Espana",
            "concepto": "Paneles LED 60x60 y luces de emergencia",
            "base_imponible": 950.00,
            "total_con_iva": 1149.50,
        },
        {
            "num_documento": "ALB-EL-11",
            "fecha": "2026-12-24",
            "proveedor": "ELECTRICIDAD NORTE S.L.",
            "obra_referencia": "Chalet Rozas",
            "concepto": "Acometida exterior y caja estanca jardin",
            "base_imponible": 780.00,
            "total_con_iva": 943.80,
        },
        # Trampa: duplicado de ALB-EL-02 que ya estaba en el CSV
        {
            "num_documento": "ALB-EL-02",
            "fecha": "2026-12-22",
            "proveedor": "ELECTRICIDAD NORTE S.L.",
            "obra_referencia": "Cocina Europa 8",
            "concepto": "Tiras LED, enchufes encimera y diferenciales",
            "base_imponible": 1280.00,
            "total_con_iva": 1548.80,
        },
    ]
    ruta_xlsx = CARPETA_DOCS / "electricidad_albaranes_jueves_viernes.xlsx"
    pd.DataFrame(albaranes_xlsx).to_excel(ruta_xlsx, index=False)

    print("[OK] CSV y Excel de electricidad creados.")


def main() -> None:
    CARPETA_DOCS.mkdir(parents=True, exist_ok=True)
    crear_excel_maestro()
    crear_facturas_pdf()
    crear_archivos_electricidad()
    print("\nDatos de prueba listos en data/entrada/.")


if __name__ == "__main__":
    main()