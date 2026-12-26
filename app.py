import io
import re
from datetime import datetime
from zoneinfo import ZoneInfo

import pandas as pd
import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins

# ==============================================================================
# CONFIGURACIÓN DE LA PÁGINA WEB
# ==============================================================================
st.set_page_config(
    page_title="Control de Recepción por Vueltas",
    page_icon="📦",
    layout="centered",
)

st.title("📦 Control de Recepción por Vueltas")
st.write("Sube tu archivo **IBShipmentDtl** (CSV o Excel), escribe opcionalmente el proveedor y descarga el reporte listo para imprimir.")

# ==============================================================================
# FUNCIONES AUXILIARES
# ==============================================================================
def leer_tabla_archivo(uploaded_file):
    nombre = uploaded_file.name.lower()
    raw_bytes = uploaded_file.getvalue()
    if not nombre.endswith(".csv"):
        xls = pd.ExcelFile(io.BytesIO(raw_bytes))
        return pd.read_excel(xls, sheet_name=xls.sheet_names[0], dtype=str, keep_default_na=False)
    for enc in ("utf-8-sig", "utf-8", "latin-1"):
        try:
            texto = raw_bytes.decode(enc)
            primera_linea = texto.splitlines()[0] if texto.splitlines() else ""
            sep = max([";", ",", "\t"], key=lambda s: primera_linea.count(s))
            return pd.read_csv(io.StringIO(texto), sep=sep, dtype=str, keep_default_na=False)
        except UnicodeDecodeError:
            continue
    raise ValueError("No se pudo leer la codificación del archivo CSV.")

def limpiar(v):
    v = str(v).strip()
    v = re.sub(r'^="?', "", v)
    v = re.sub(r'"$', "", v)
    return v.strip()

def limpiar_nombre_archivo(val):
    v = re.sub(r"[^A-Za-z0-9_-]+", "_", str(val).strip())
    return v.strip("_") or "SIN_ASN"

def valores_unicos(df, col):
    if col not in df.columns:
        return []
    return list(dict.fromkeys([limpiar(x) for x in df[col] if limpiar(x)]))

def formatear_num(n):
    return str(int(round(n))) if abs(n - round(n)) < 1e-6 else f"{n:.2f}".rstrip("0").rstrip(".")

def ancho_auto_fecha(serie, minimo=13, maximo=34):
    max_len = max([len(str(x)) for x in serie] + [9])
    return min(max(max_len + 3, minimo), maximo)

def generar_reporte_excel(uploaded_file, proveedor_val=""):
    df = leer_tabla_archivo(uploaded_file)
    df.columns = [str(c).strip() for c in df.columns]

    for col_req in ("Codigo", "Un Env", "Un Rcb", "Std Case Qty", "Estado de LPN"):
        if col_req not in df.columns:
            raise ValueError(f"El archivo no contiene la columna requerida: '{col_req}'.")

    df["Codigo_c"] = df["Codigo"].apply(limpiar)
    df = df[df["Codigo_c"] != ""].copy()

    df["Descrip_c"] = df["Descrip Artíc"].apply(limpiar) if "Descrip Artíc" in df.columns else ""
    df["Estado_c"] = df["Estado de LPN"].apply(limpiar)
    df["LPN_c"] = df["Nro LPN"].apply(limpiar) if "Nro LPN" in df.columns else ""
    df["Fecha_cad_c"] = df["Fecha de caducidad"].apply(limpiar) if "Fecha de caducidad" in df.columns else ""

    df["UnEnv_n"] = pd.to_numeric(df["Un Env"], errors="coerce").fillna(0.0)
    df["UnRcb_n"] = pd.to_numeric(df["Un Rcb"], errors="coerce").fillna(0.0)
    df["Std_n"] = pd.to_numeric(df["Std Case Qty"], errors="coerce").fillna(0.0)

    df["Bultos_Env"] = df.apply(lambda r: r["UnEnv_n"] / r["Std_n"] if r["Std_n"] > 0 else 0.0, axis=1)
    df["Bultos_Rcb"] = df.apply(lambda r: r["UnRcb_n"] / r["Std_n"] if r["Std_n"] > 0 else 0.0, axis=1)

    ESTADOS_NO_RECIBIDOS = {"", "NO RECIBIDO", "NO RECIBIDOS", "PENDIENTE"}
    df["Es_Recibido"] = ~df["Estado_c"].str.upper().isin(ESTADOS_NO_RECIBIDOS)
    df["Clasificacion"] = df["Es_Recibido"].map({True: "RECIBIDO", False: "PENDIENTE"})

    filas_resumen = []
    for cod, g in df.groupby("Codigo_c", sort=False):
        desc = next((x for x in g["Descrip_c"] if x), "Sin descripción")
        std_val = next((int(x) for x in g["Std_n"] if x > 0), 0)
        prog_b = float(g["Bultos_Env"].sum())
        rec_b = float(g.loc[g["Es_Recibido"], "Bultos_Rcb"].sum())
        pend_b = prog_b - rec_b
        estados_u = list(dict.fromkeys([e if e else "(En blanco)" for e in g["Estado_c"]]))
        fechas_u = list(dict.fromkeys([f for f in g["Fecha_cad_c"] if f]))

        if pend_b <= 0:
            situacion, ord_sit = "Completo", 3
        elif rec_b == 0:
            situacion, ord_sit = "Pendiente", 1
        else:
            situacion, ord_sit = "Parcial", 2

        filas_resumen.append({
            "Codigo": cod, "Descripcion": desc, "Std": std_val,
            "Filas_Agrupadas": len(g), "Programado": prog_b, "Recibido": rec_b,
            "Pendiente": pend_b, "Situacion": situacion, "Ord_Sit": ord_sit,
            "Estados": ", ".join(estados_u), "Fechas": " | ".join(fechas_u) if fechas_u else "—",
        })

    res_df = (
        pd.DataFrame(filas_resumen)
        .sort_values(["Ord_Sit", "Pendiente", "Descripcion"], ascending=[True, False, True])
        .reset_index(drop=True)
    )
    pend_df = res_df[res_df["Situacion"].isin(["Pendiente", "Parcial"])].reset_index(drop=True)

    asns = valores_unicos(df, "ASN Entrada")
    asn_val = ", ".join(asns) if asns else "SIN_ASN"
    asn_archivo = limpiar_nombre_archivo(asns[0] if asns else "SIN_ASN")
    oc_val = ", ".join(valores_unicos(df, "Nro OC")) or "Sin O/C"
    inst_base = ", ".join(valores_unicos(df, "Nombre de instalación")) or "No especificada"
    suc_val = ", ".join(valores_unicos(df, "Sucurs"))
    inst_val = f"{inst_base} (Suc. {suc_val})" if suc_val else inst_base
    fecha_val = datetime.now(ZoneInfo("America/Lima")).strftime("%d/%m/%Y")

    proveedor_val = proveedor_val.strip()
    sufijo_proveedor = f" - {proveedor_val.upper()}" if proveedor_val else ""

    # Estilos Excel
    C_NAVY, C_HEADER, C_META_BG, C_ZEBRA = "1B365D", "2C4D75", "F4F6F9", "F9FAFC"
    C_TOTAL, C_BORDER, C_BORDER_DK = "E9EDF2", "D0D7DE", "1B365D"
    font_title = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=9.5, italic=True, color="E2E8F0")
    font_meta_lbl = Font(name="Calibri", size=9.5, bold=True, color=C_NAVY)
    font_meta_val = Font(name="Calibri", size=9.5, color="1F2937")
    font_hdr = Font(name="Calibri", size=9.5, bold=True, color="FFFFFF")
    font_reg = Font(name="Calibri", size=9.5, color="1F2937")
    font_reg_sm = Font(name="Calibri", size=8.5, color="374151")
    font_bold = Font(name="Calibri", size=9.5, bold=True, color="111827")
    font_pend = Font(name="Calibri", size=9.5, bold=True, color="9B1C1C")
    font_parc = Font(name="Calibri", size=9.5, bold=True, color="9A6700")
    font_comp = Font(name="Calibri", size=9.5, bold=True, color="1E6B38")

    fill_navy = PatternFill("solid", fgColor=C_NAVY)
    fill_hdr = PatternFill("solid", fgColor=C_HEADER)
    fill_meta = PatternFill("solid", fgColor=C_META_BG)
    fill_zebra = PatternFill("solid", fgColor=C_ZEBRA)
    fill_white = PatternFill("solid", fgColor="FFFFFF")
    fill_total = PatternFill("solid", fgColor=C_TOTAL)
    fill_pend = PatternFill("solid", fgColor="FDECEC")
    fill_parc = PatternFill("solid", fgColor="FEF5E7")
    fill_comp = PatternFill("solid", fgColor="E8F5E9")

    thin_light = Side(border_style="thin", color=C_BORDER)
    thin_dark = Side(border_style="thin", color=C_BORDER_DK)
    med_dark = Side(border_style="medium", color=C_BORDER_DK)
    double_dark = Side(border_style="double", color=C_BORDER_DK)

    border_cell = Border(left=thin_light, right=thin_light, top=thin_light, bottom=thin_light)
    border_hdr = Border(left=thin_light, right=thin_light, top=med_dark, bottom=med_dark)
    border_total = Border(left=thin_light, right=thin_light, top=thin_dark, bottom=double_dark)
    border_meta = Border(left=thin_light, right=thin_light, top=thin_light, bottom=thin_light)

    align_c = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_l = Alignment(horizontal="left", vertical="center", wrap_text=True)
    align_r = Alignment(horizontal="right", vertical="center", wrap_text=True)

    def configurar_impresion(ws, orientacion="landscape", ajustar_una_hoja=True, last_col="J", last_row=None):
        ws.views.sheetView[0].showGridLines = False
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.orientation = orientacion
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 1 if ajustar_una_hoja else 0
        ws.page_margins = PageMargins(left=0.25, right=0.25, top=0.35, bottom=0.35, header=0.18, footer=0.18)
        ws.print_options.horizontalCentered = True
        ws.print_options.verticalCentered = False
        if last_row:
            ws.print_area = f"A1:{last_col}{last_row}"
        ws.oddFooter.left.text = f"ASN: {asn_val}  |  O/C: {oc_val}"
        ws.oddFooter.center.text = f"Control de Recepción en Bultos{sufijo_proveedor}"
        ws.oddFooter.right.text = "Pág. &P de &N"

    wb = Workbook()

    def armar_hoja_control(ws, data_df, titulo_hoja, subtitulo, es_pendientes=False):
        ws.merge_cells("A1:J1")
        ws["A1"] = titulo_hoja
        ws["A1"].font, ws["A1"].fill, ws["A1"].alignment = font_title, fill_navy, align_c
        ws.row_dimensions[1].height = 26

        ws.merge_cells("A2:J2")
        ws["A2"] = subtitulo
        ws["A2"].font, ws["A2"].fill, ws["A2"].alignment = font_sub, fill_navy, align_c
        ws.row_dimensions[2].height = 15

        n_pend_loc = int((data_df["Situacion"] == "Pendiente").sum())
        n_parc_loc = int((data_df["Situacion"] == "Parcial").sum())
        n_comp_loc = int((data_df["Situacion"] == "Completo").sum())

        meta_rows = [
            [("ASN:", 1, 1), (asn_val, 2, 2), ("O/C:", 3, 3), (oc_val, 4, 5), ("Instalación:", 6, 6), (inst_val, 7, 10)],
            [("Fecha:", 1, 1), (fecha_val, 2, 2), ("Productos:", 3, 3), (f"{len(data_df)} ítems  ({n_pend_loc} pend. | {n_parc_loc} parc. | {n_comp_loc} comp.)", 4, 6), ("Unidad Base:", 7, 7), ("Bultos (Unidades / Std Case Qty)", 8, 10)],
        ]
        for offset, items in enumerate(meta_rows):
            rr = 3 + offset
            ws.row_dimensions[rr].height = 17
            for val, c_ini, c_fin in items:
                if c_fin > c_ini:
                    ws.merge_cells(start_row=rr, start_column=c_ini, end_row=rr, end_column=c_fin)
                cell = ws.cell(rr, c_ini, val)
                es_etiqueta = isinstance(val, str) and val.endswith(":")
                cell.font = font_meta_lbl if es_etiqueta else font_meta_val
                cell.alignment = align_r if es_etiqueta else align_l
                for ci in range(c_ini, c_fin + 1):
                    ws.cell(rr, ci).fill = fill_meta
                    ws.cell(rr, ci).border = border_meta

        ws.row_dimensions[5].height = 6
        headers = (
            ["N°", "Código", "Descripción del Producto", "Std\nCase", "Programado\n(Bultos)", "Recibido\n(Bultos)", "Pendiente\n(Bultos)", "Estado\nControl", "Fecha\nCaducidad", "Conteo\n(Manual)"]
            if es_pendientes
            else ["N°", "Código", "Descripción del Producto", "Std\nCase", "Programado\n(Bultos)", "Recibido\n(Bultos)", "Pendiente\n(Bultos)", "Estado\nControl", "Estados LPN\n(en WMS)", "Fecha\nCaducidad"]
        )
        ws.row_dimensions[6].height = 26
        for ci, h in enumerate(headers, start=1):
            cell = ws.cell(6, ci, h)
            cell.font, cell.fill, cell.alignment, cell.border = font_hdr, fill_hdr, align_c, border_hdr

        start_r = 7
        for idx, r in data_df.iterrows():
            rr = start_r + idx
            fondo_fila = fill_zebra if idx % 2 == 1 else fill_white
            c1 = ws.cell(rr, 1, idx + 1)
            c2 = ws.cell(rr, 2, r["Codigo"])
            c3 = ws.cell(rr, 3, r["Descripcion"])
            c4 = ws.cell(rr, 4, r["Std"])
            c5 = ws.cell(rr, 5, r["Programado"])
            c6 = ws.cell(rr, 6, r["Recibido"])
            c7 = ws.cell(rr, 7, f"=E{rr}-F{rr}")
            c8 = ws.cell(rr, 8, f'=IF(G{rr}<=0,"Completo",IF(F{rr}=0,"Pendiente","Parcial"))')
            c9 = ws.cell(rr, 9, r["Fechas"] if es_pendientes else r["Estados"])
            c10 = ws.cell(rr, 10, "" if es_pendientes else r["Fechas"])

            c1.alignment, c1.font = align_c, font_reg
            c2.alignment, c2.font, c2.number_format = align_c, font_reg, "@"
            c3.alignment, c3.font = align_l, font_reg
            c4.alignment, c4.font, c4.number_format = align_c, font_reg, "#,##0"
            c5.alignment, c5.font, c5.number_format = align_r, font_reg, "#,##0.##"
            c6.alignment, c6.font, c6.number_format = align_r, font_reg, "#,##0.##"
            c7.alignment, c7.font, c7.number_format = align_r, font_bold, "#,##0.##"
            c8.alignment = align_c
            c9.alignment, c9.font = align_c, font_reg_sm
            c10.alignment, c10.font = align_c, font_reg_sm

            for ci in range(1, 11):
                ws.cell(rr, ci).fill = fondo_fila
                ws.cell(rr, ci).border = border_cell
            if es_pendientes:
                c10.fill = fill_white

            if r["Situacion"] == "Pendiente":
                c8.fill, c8.font = fill_pend, font_pend
            elif r["Situacion"] == "Parcial":
                c8.fill, c8.font = fill_parc, font_parc
            else:
                c8.fill, c8.font = fill_comp, font_comp

            ws.row_dimensions[rr].height = 24 if es_pendientes else (20 if len(str(r["Estados"])) > 28 or len(str(r["Descripcion"])) > 42 else 17.5)

        tot_r = start_r + len(data_df)
        ws.merge_cells(start_row=tot_r, start_column=1, end_row=tot_r, end_column=4)
        ws.cell(tot_r, 1, "TOTAL GENERAL (BULTOS)").font = font_bold
        ws.cell(tot_r, 1).alignment = align_r

        for col_i, col_let in ((5, "E"), (6, "F"), (7, "G")):
            c_obj = ws.cell(tot_r, col_i, f"=SUM({col_let}{start_r}:{col_let}{tot_r-1})" if len(data_df) else 0)
            c_obj.number_format, c_obj.font, c_obj.alignment = "#,##0.##", font_bold, align_r

        ws.merge_cells(start_row=tot_r, start_column=8, end_row=tot_r, end_column=10)
        ws.cell(tot_r, 8, "Regla: En blanco / No Recibido = Pendiente  |  Otros estados = Recibido").font = Font(name="Calibri", size=8, italic=True, color="4B5563")
        ws.cell(tot_r, 8).alignment = align_c

        for ci in range(1, 11):
            ws.cell(tot_r, ci).fill = fill_total
            ws.cell(tot_r, ci).border = border_total
        ws.row_dimensions[tot_r].height = 21

        if len(data_df):
            ws.auto_filter.ref = f"A6:J{tot_r-1}"
        ws.freeze_panes = "A7"

        w_fecha = ancho_auto_fecha(data_df["Fechas"], minimo=13, maximo=34)
        widths = [4.5, 15.5, 39, 7.5, 11.5, 11.5, 11.5, 11.5, w_fecha, 22] if es_pendientes else [4.5, 15.5, 38, 7.5, 11.5, 11.5, 11.5, 11.5, 25, w_fecha]
        for i, w in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = w
        configurar_impresion(ws, orientacion="landscape", ajustar_una_hoja=True, last_col="J", last_row=tot_r)

    ws1 = wb.active
    ws1.title = "Control_Bultos"
    armar_hoja_control(ws1, res_df, f"CONTROL DE RECEPCIÓN POR VUELTAS{sufijo_proveedor}", "Resumen consolidado por producto único expresado en bultos", es_pendientes=False)

    ws2 = wb.create_sheet("Solo_Pendientes")
    armar_hoja_control(ws2, pend_df, f"GUÍA DE PENDIENTES Y PARCIALES{sufijo_proveedor}", "Productos pendientes de recepcionar para la siguiente vuelta (en bultos)", es_pendientes=True)

    ws3 = wb.create_sheet("Detalle_LPN")
    det_cols = ["LPN", "Código", "Descripción del Producto", "Estado LPN\n(WMS)", "Clasificación", "Std\nCase", "Prog.\n(Bultos)", "Recib.\n(Bultos)", "Pend.\n(Bultos)", "Fecha\nCaducidad"]
    ws3.merge_cells("A1:J1")
    ws3["A1"] = f"DETALLE DE LPNs PROCESADOS{sufijo_proveedor}"
    ws3["A1"].font, ws3["A1"].fill, ws3["A1"].alignment = font_title, fill_navy, align_c
    ws3.row_dimensions[1].height = 24
    ws3.row_dimensions[2].height = 26
    for ci, h in enumerate(det_cols, start=1):
        cell = ws3.cell(2, ci, h)
        cell.font, cell.fill, cell.alignment, cell.border = font_hdr, fill_hdr, align_c, border_hdr

    for i, (_, r) in enumerate(df.iterrows()):
        rr = i + 3
        fondo_fila = fill_zebra if i % 2 == 1 else fill_white
        estado_lbl = r["Estado_c"] if r["Estado_c"] else "(En blanco)"
        vals = [r["LPN_c"] if r["LPN_c"] else "—", r["Codigo_c"], r["Descrip_c"], estado_lbl, r["Clasificacion"], int(r["Std_n"]), float(r["Bultos_Env"]), float(r["Bultos_Rcb"]) if r["Es_Recibido"] else 0.0, f"=G{rr}-H{rr}", r["Fecha_cad_c"] if r["Fecha_cad_c"] else "—"]
        for ci, v in enumerate(vals, start=1):
            cell = ws3.cell(rr, ci, v)
            cell.border, cell.fill, cell.font = border_cell, fondo_fila, font_reg
            if ci in (1, 2, 4, 5, 6, 10):
                cell.alignment = align_c
            elif ci == 3:
                cell.alignment = align_l
            else:
                cell.alignment, cell.number_format = align_r, "#,##0.##"
        ws3.cell(rr, 2).number_format = "@"
        ws3.cell(rr, 5).fill = fill_comp if r["Es_Recibido"] else fill_pend
        ws3.cell(rr, 5).font = font_comp if r["Es_Recibido"] else font_pend
        ws3.row_dimensions[rr].height = 17

    ws3.auto_filter.ref = f"A2:J{len(df)+2}"
    ws3.freeze_panes = "A3"
    w_fecha_det = ancho_auto_fecha(df["Fecha_cad_c"], minimo=13, maximo=20)
    for i, w in enumerate([16, 15.5, 38, 14, 12.5, 7.5, 11.5, 11.5, 11.5, w_fecha_det], start=1):
        ws3.column_dimensions[get_column_letter(i)].width = w
    ws3.print_title_rows = "1:2"
    configurar_impresion(ws3, orientacion="landscape", ajustar_una_hoja=(len(df) <= 45), last_col="J", last_row=len(df)+2)

    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)

    prov_archivo = f"_{limpiar_nombre_archivo(proveedor_val)}" if proveedor_val else ""
    nombre_salida = f"Control_Recepcion_{asn_archivo}{prov_archivo}.xlsx"

    resumen = {
        "ASN": asn_val,
        "O/C": oc_val,
        "Fecha": fecha_val,
        "SKUs": len(res_df),
        "Programado": float(res_df["Programado"].sum()),
        "Recibido": float(res_df["Recibido"].sum()),
        "Pendiente": float(res_df["Pendiente"].sum()),
        "Pend_Count": int((res_df["Situacion"] == "Pendiente").sum()),
        "Parc_Count": int((res_df["Situacion"] == "Parcial").sum()),
        "Comp_Count": int((res_df["Situacion"] == "Completo").sum()),
    }
    return buffer.getvalue(), nombre_salida, resumen

# ==============================================================================
# INTERFAZ DE USUARIO
# ==============================================================================
archivo_subido = st.file_uploader("1. Sube tu archivo CSV o Excel (IBShipmentDtl...)", type=["csv", "xlsx", "xls"])
proveedor_input = st.text_input("2. Nombre del proveedor (opcional)", placeholder="Ej: AC COMERCIAL DEL PERU S A C")

if archivo_subido:
    if st.button("Generar Reporte Excel", type="primary", use_container_width=True):
        try:
            excel_bytes, nombre_salida, resumen = generar_reporte_excel(archivo_subido, proveedor_input)
            st.success(f"¡Reporte listo! ASN: **{resumen['ASN']}** | Fecha: **{resumen['Fecha']}**")

            c1, c2, c3 = st.columns(3)
            c1.metric("Programado", f"{formatear_num(resumen['Programado'])} bultos")
            c2.metric("Recibido", f"{formatear_num(resumen['Recibido'])} bultos")
            c3.metric("Pendiente", f"{formatear_num(resumen['Pendiente'])} bultos")

            st.caption(
                f"Productos únicos: {resumen['SKUs']} — "
                f"{resumen['Pend_Count']} pendientes | {resumen['Parc_Count']} parciales | {resumen['Comp_Count']} completos"
            )

            st.download_button(
                label="📥 Descargar Excel",
                data=excel_bytes,
                file_name=nombre_salida,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )
        except Exception as e:
            st.error(f"Error al procesar el archivo: {e}")
