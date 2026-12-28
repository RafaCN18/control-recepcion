import io
import math
import pandas as pd
import openpyxl
import streamlit as st
from openpyxl.styles import Font, Alignment, Border, Side

# ==============================================================================
# CONFIGURACIÓN DE LA PÁGINA
# ==============================================================================
st.set_page_config(
    page_title="Recepción Punta Negra",
    page_icon="🚚",
    layout="centered",
)

if st.button("← Volver al menú principal"):
    st.switch_page("app.py")

st.title("🚚 Recepción Punta Negra")
st.write("Completa los datos del despacho, sube tu archivo CSV o Excel y descarga la plantilla lista para imprimir.")

# ==============================================================================
# FUNCIONES AUXILIARES
# ==============================================================================
def leer_archivo(uploaded_file):
    nombre = uploaded_file.name.lower()
    raw_bytes = uploaded_file.getvalue()
    if not nombre.endswith(".csv"):
        return pd.read_excel(io.BytesIO(raw_bytes), dtype=str, keep_default_na=False)
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            texto = raw_bytes.decode(enc)
            primera_linea = texto.splitlines()[0] if texto.splitlines() else ""
            sep = max([";", ",", "\t"], key=lambda s: primera_linea.count(s))
            return pd.read_csv(io.StringIO(texto), sep=sep, dtype=str, keep_default_na=False)
        except UnicodeDecodeError:
            continue
    raise ValueError("No se pudo leer la codificación del archivo CSV.")

def limpiar_codigo(serie):
    """Limpia espacios y posibles formatos de Excel tipo ='5000...'"""
    return (
        serie.astype(str)
        .str.strip()
        .str.replace(r'^="?', "", regex=True)
        .str.replace(r'"$', "", regex=True)
        .str.strip()
    )

def generar_plantilla_punta_negra(uploaded_file, sede, unidad_transporte, nr_placa, nr_orden_manual, unidades_manual):
    TITULOS_SEDE = {
        "930": "RECEPCION PUNTA NEGRA -HUANCAYO 930",
        "960": "RECEPCION PUNTA NEGRA -HUANCAYO 960",
        "988": "RECEPCION PUNTA NEGRA -HUANCAYO 988",
    }
    TITULO_FINAL = TITULOS_SEDE.get(str(sede), f"RECEPCION PUNTA NEGRA -HUANCAYO {sede}")

    df = leer_archivo(uploaded_file)
    df.columns = [c.strip() for c in df.columns]

    for col_req in ("Nro LPN", "Nro Pallet", "Un Env", "Std Case Qty"):
        if col_req not in df.columns:
            raise ValueError(f"El archivo no contiene la columna requerida: '{col_req}'.")

    # LPNs y Pallets únicos manteniendo el orden y SIN perder los que son solo números
    lpns_unicos = (
        limpiar_codigo(df["Nro LPN"])
        .loc[lambda s: s != ""]
        .drop_duplicates()
        .tolist()
    )
    pallets_unicos = (
        limpiar_codigo(df["Nro Pallet"])
        .loc[lambda s: s != ""]
        .drop_duplicates()
        .tolist()
    )

    cant_lpns = len(lpns_unicos)
    cant_pallets = len(pallets_unicos)

    # Cálculo de BULTOS: suma de (Un Env / Std Case Qty) redondeado hacia arriba
    un_env = pd.to_numeric(df["Un Env"], errors="coerce").fillna(0)
    std_case_qty = pd.to_numeric(df["Std Case Qty"], errors="coerce").replace(0, float("nan"))
    bultos_total = math.ceil((un_env / std_case_qty).sum())

    nr_orden = nr_orden_manual.strip()
    if not nr_orden and "ASN Entrada" in df.columns:
        asns = limpiar_codigo(df["ASN Entrada"]).loc[lambda s: s != ""]
        if len(asns) > 0:
            nr_orden = asns.iloc[0]

    unidades_enviadas = int(unidades_manual) if unidades_manual is not None else int(un_env.sum())

    # ==========================================================================
    # CREACIÓN DE LA PLANTILLA CON MEDIDAS EXACTAS Y TODO CENTRADO
    # ==========================================================================
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Hoja1"

    font_titulo = Font(name="Calibri", size=14, bold=True)
    font_negrita = Font(name="Calibri", size=11, bold=True)
    font_normal = Font(name="Calibri", size=11)
    font_shipto = Font(name="Calibri", size=18, bold=True)

    align_centro = Alignment(horizontal="center", vertical="center", wrap_text=True)

    thin = Side(border_style="thin", color="000000")
    thick = Side(border_style="medium", color="000000")
    none_side = Side(border_style=None)
    borde_delgado = Border(left=thin, right=thin, top=thin, bottom=thin)

    # --- TÍTULO (A1:E2) ---
    ws.merge_cells("A1:E2")
    ws["A1"] = TITULO_FINAL
    ws["A1"].font = font_titulo
    ws["A1"].alignment = align_centro

    # --- CABECERA (Filas 3 a 5) ---
    datos_cabecera = [
        ("A3", "NR DE PLACA", "B3", nr_placa.strip(), "C3", "BULTOS", "D3", bultos_total),
        ("A4", "NR DE ORDEN", "B4", nr_orden, "C4", "PALETAS", "D4", cant_pallets),
        ("A5", "NRO DE LPNS", "B5", cant_lpns, "C5", "UNIDADES ENVIADAS", "D5", unidades_enviadas),
    ]
    for col_lbl1, lbl1, col_val1, val1, col_lbl2, lbl2, col_val2, val2 in datos_cabecera:
        ws[col_lbl1] = lbl1; ws[col_lbl1].font = font_negrita; ws[col_lbl1].alignment = align_centro
        ws[col_val1] = val1; ws[col_val1].font = font_normal;  ws[col_val1].alignment = align_centro
        ws[col_lbl2] = lbl2; ws[col_lbl2].font = font_negrita; ws[col_lbl2].alignment = align_centro
        ws[col_val2] = val2; ws[col_val2].font = font_normal;  ws[col_val2].alignment = align_centro

    # --- ENCABEZADO DE TABLA (Fila 6) ---
    for col_idx, texto in enumerate(["TIPO", "Nro", "Nro de pallet", "CHECK", "NRO DE LPNS"], start=1):
        cell = ws.cell(row=6, column=col_idx, value=texto)
        cell.font = font_negrita
        cell.alignment = align_centro

    # --- LLENADO DE PALLETS Y LPNS (COMO TEXTO) ---
    max_filas_datos = max(cant_lpns, cant_pallets, 1)
    fila_inicio = 7
    fila_fin = fila_inicio + max_filas_datos - 1

    for i in range(max_filas_datos):
        fila = fila_inicio + i
        c_nro = ws.cell(row=fila, column=2, value=i + 1)
        c_nro.alignment = align_centro

        c_pal = ws.cell(row=fila, column=3, value=pallets_unicos[i] if i < cant_pallets else None)
        c_pal.number_format = "@"
        c_pal.alignment = align_centro

        c_chk = ws.cell(row=fila, column=4, value=None)
        c_chk.alignment = align_centro

        c_lpn = ws.cell(row=fila, column=5, value=lpns_unicos[i] if i < cant_lpns else None)
        c_lpn.number_format = "@"
        c_lpn.alignment = align_centro

    ws.merge_cells(start_row=fila_inicio, start_column=1, end_row=fila_fin, end_column=1)
    cell_shipto = ws.cell(row=fila_inicio, column=1, value="SHIPTO")
    cell_shipto.font = font_shipto
    cell_shipto.alignment = align_centro

    # --- BORDES ---
    for r in range(1, fila_fin + 1):
        for c in range(1, 6):
            ws.cell(row=r, column=c).border = borde_delgado

    for r in range(fila_inicio, fila_fin + 1):
        val_pallet = ws.cell(row=r, column=3).value
        val_lpn = ws.cell(row=r, column=5).value
        if val_pallet is None or val_lpn is None:
            ws.cell(row=r, column=4).border = Border(
                left=thin if val_pallet is not None else none_side,
                right=thin if val_lpn is not None else none_side,
                top=none_side,
                bottom=none_side,
            )

    for r in range(1, fila_fin + 1):
        for c in range(1, 6):
            cell = ws.cell(row=r, column=c)
            b = cell.border
            cell.border = Border(
                top=thick if r == 1 else b.top,
                bottom=thick if r == fila_fin else b.bottom,
                left=thick if c == 1 else b.left,
                right=thick if c == 5 else b.right,
            )

    # --- MEDIDAS EXACTAS DE COLUMNAS Y FILAS ---
    ws.column_dimensions["A"].width = 26.38
    ws.column_dimensions["B"].width = 27.18
    ws.column_dimensions["C"].width = 31.55
    ws.column_dimensions["D"].width = 10.27
    ws.column_dimensions["E"].width = 21.45

    for r in range(1, fila_fin + 1):
        ws.row_dimensions[r].height = 2.3 if r == 2 else 13.5

    # --- ÁREA DE IMPRESIÓN, MARGEN SUPERIOR NORMAL Y AJUSTE A 1 SOLA PÁGINA ---
    ws.print_area = f"A1:E{fila_fin}"
    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4

    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1

    ws.page_margins.top = 0.75
    ws.page_margins.bottom = 0.25
    ws.page_margins.left = 0.25
    ws.page_margins.right = 0.25
    ws.page_margins.header = 0.3
    ws.page_margins.footer = 0.1
    ws.print_options.horizontalCentered = True

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    transporte_nombre = unidad_transporte.strip() if unidad_transporte.strip() else "X DEFINIR"
    nombre_salida = f"RECEPCION PN_{transporte_nombre}_{nr_orden}_{nr_placa.strip()}.xlsx"

    resumen = {
        "sede": sede,
        "lpns": cant_lpns,
        "pallets": cant_pallets,
        "bultos": bultos_total,
        "unidades": unidades_enviadas,
        "orden": nr_orden,
    }
    return buffer.getvalue(), nombre_salida, resumen

# ==============================================================================
# INTERFAZ DE USUARIO
# ==============================================================================
col1, col2 = st.columns(2)
with col1:
    sede_input = st.selectbox("Sede", options=["988", "960", "930"], index=0)
    nr_placa_input = st.text_input("Nro. de placa", placeholder="Ej: A4G-977")
    unidad_input = st.text_input("Unidad de transporte (opcional)", placeholder='Vacío = "X DEFINIR"')

with col2:
    nr_orden_input = st.text_input("Nro. de orden / ASN (opcional)", placeholder="Vacío = automático de ASN Entrada")
    unidades_txt = st.text_input("Unidades enviadas (opcional)", placeholder="Vacío = suma automática de Un Env")

archivo_subido = st.file_uploader("Sube tu archivo CSV o Excel de recepción", type=["csv", "xlsx", "xls"])

if archivo_subido:
    if st.button("Generar Plantilla Punta Negra", type="primary", use_container_width=True):
        try:
            unidades_manual = None
            if unidades_txt.strip():
                unidades_manual = int(float(unidades_txt.strip().replace(",", "")))

            excel_bytes, nombre_salida, resumen = generar_plantilla_punta_negra(
                archivo_subido,
                sede_input,
                unidad_input,
                nr_placa_input,
                nr_orden_input,
                unidades_manual,
            )

            st.success(f"¡Plantilla lista! Sede: **{resumen['sede']}** | Orden: **{resumen['orden']}**")

            m1, m2, m3, m4 = st.columns(4)
            m1.metric("LPNs únicos", resumen["lpns"])
            m2.metric("Pallets únicos", resumen["pallets"])
            m3.metric("Bultos", resumen["bultos"])
            m4.metric("Unidades", resumen["unidades"])

            st.download_button(
                label="📥 Descargar Excel",
                data=excel_bytes,
                file_name=nombre_salida,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"Error al procesar el archivo: {e}")
