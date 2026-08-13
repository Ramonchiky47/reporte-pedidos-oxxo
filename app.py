"""
App local para cargar Purchase Order Reports (Oracle Retail / FEMSA Comercio) en PDF,
generar un reporte de Detalle y un Resumen por Código de artículo, y exportarlos a Excel o PDF.

Ejecutar con:
    streamlit run app.py
"""

import io
import re
from datetime import datetime

import pandas as pd
import pdfplumber
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.pagesizes import letter, landscape
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
)

st.set_page_config(page_title="Reporte de Pedidos (PO)", layout="wide")

# ------------------------------------------------------------------
# Parsing
# ------------------------------------------------------------------

MONEY = r"[\d,]+\.\d{2}"
# Una partida arranca con: cantidad, pack, UOP, inicio de descripción, código de
# artículo (11 dígitos), departamento y los 3 costos — todo en la misma línea física,
# porque el layout del PDF coloca esas columnas alineadas en el primer renglón visual.
ITEM_LINE_RE = re.compile(
    r"^(?P<qty>\d{1,4})\s+(?P<pack>\d{1,3})\s+(?P<uop>[A-Z]{2,4})\s+(?P<desc>.+?)\s*"
    r"(?P<code1>\d{11})\s+(?P<dept>\d{3,5})\s+(?P<cost>" + MONEY + r")\s+"
    r"(?P<vendor>" + MONEY + r")\s+(?P<net>" + MONEY + r")\s*$"
)
# El sufijo (2 dígitos) del código de artículo aparece pegado al final del PRIMER
# renglón de continuación de la descripción (donde la columna ITEM hace su 2ª línea).
SUFFIX_LINE_RE = re.compile(r"^(?P<rest>.*\S)\s+(?P<suffix>\d{1,3})\s*$")
STOP_MARKERS = ("SUMMARY", "THIS ORDER IS PLACED", "END OF REPORT")


def parse_money(s):
    return float(s.replace(",", ""))


def extract_header(full_text, filename):
    def grab(pattern, default=""):
        m = re.search(pattern, full_text)
        return m.group(1).strip() if m else default

    order_no = grab(r"Order No:\s*(\S+)")
    report_date = grab(r"Report Date:\s*([\d\-A-Za-z]+)")
    vendor_no = grab(r"VENDOR:\s*(\d+)")
    vendor_name = grab(r"VENDOR SITE:\s*([A-Z0-9 ,\.]+?)\s*\n")
    not_before = grab(r"NOT BEFORE DATE:\s*([\d\-A-Za-z]+)")
    not_after = grab(r"NOT AFTER DATE:\s*([\d\-A-Za-z]+)")
    terms = grab(r"TERMS:\s*([^\n]+)")
    discount = grab(r"DISCOUNT % APPLIED:\s*([\d\.]+)")
    net_of_discount = grab(r"NET OF DISCOUNT:\s*([\d,\.]+)")
    currency = grab(r"ORDER CURRENCY:\s*([A-Z]{3})")
    ship_to = grab(r"SHIP TO:\s*([^\n]+)").split(" PO COST")[0].strip()

    if not order_no:
        m = re.match(r"^(\d+)", filename)
        order_no = m.group(1) if m else filename

    return {
        "archivo": filename,
        "orden": order_no,
        "fecha_reporte": report_date,
        "proveedor_no": vendor_no,
        "proveedor": vendor_name or filename,
        "not_before": not_before,
        "not_after": not_after,
        "terminos": terms,
        "descuento_pct": parse_money(discount) if discount else 0.0,
        "po_total_neto": parse_money(net_of_discount) if net_of_discount else 0.0,
        "moneda": currency or "MXN",
        "ship_to": ship_to,
    }


def extract_items(full_text):
    lines = [l.strip() for l in full_text.split("\n") if l.strip()]
    items = []
    current = None
    awaiting_suffix = False

    def finalize():
        nonlocal current
        if current is not None:
            current["descripcion"] = " ".join(current.pop("desc_parts")).strip()
            current["codigo_item"] = current.pop("code1") + current.pop("suffix")
            items.append(current)
            current = None

    for line in lines:
        if line.upper().startswith(STOP_MARKERS):
            finalize()
            awaiting_suffix = False
            continue

        m = ITEM_LINE_RE.match(line)
        if m:
            finalize()
            current = {
                "cantidad": int(m.group("qty")),
                "pack_size": int(m.group("pack")),
                "uop": m.group("uop"),
                "desc_parts": [m.group("desc").strip()],
                "code1": m.group("code1"),
                "suffix": "",
                "departamento": m.group("dept"),
                "costo_uop": parse_money(m.group("cost")),
                "vendor_ext_cost": parse_money(m.group("vendor")),
                "net_ext_cost": parse_money(m.group("net")),
            }
            awaiting_suffix = True
            continue

        if current is None:
            continue  # fuera de un bloque de partida (p.ej. tabla de resumen)

        if awaiting_suffix:
            m2 = SUFFIX_LINE_RE.match(line)
            if m2:
                current["desc_parts"].append(m2.group("rest"))
                current["suffix"] = m2.group("suffix")
            else:
                current["desc_parts"].append(line)
            awaiting_suffix = False
            continue

        current["desc_parts"].append(line)

    finalize()
    return items


def process_pdf(uploaded_file):
    warnings = []
    file_bytes = uploaded_file.read()
    with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
        full_text = "\n".join(page.extract_text() or "" for page in pdf.pages)

    header = extract_header(full_text, uploaded_file.name)
    items = extract_items(full_text)

    if not items:
        warnings.append(f"'{uploaded_file.name}': no se detectaron partidas.")

    if items and header["po_total_neto"]:
        suma = sum(it["net_ext_cost"] for it in items)
        if abs(suma - header["po_total_neto"]) > 1.0:
            warnings.append(
                f"'{uploaded_file.name}': la suma de partidas ({suma:,.2f}) no "
                f"coincide con el total del PO ({header['po_total_neto']:,.2f}). Verifica el detalle."
            )

    for it in items:
        it["archivo"] = header["archivo"]
        it["orden"] = header["orden"]
        it["cedis"] = header["ship_to"]
        it["proveedor"] = header["proveedor"]

    return header, items, warnings, full_text


# ------------------------------------------------------------------
# Export helpers
# ------------------------------------------------------------------

def build_excel(detalle_df, resumen_codigo_df, resumen_orden_df, resumen_cedis_df):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        resumen_orden_df.to_excel(writer, sheet_name="Resumen por Orden", index=False)
        resumen_codigo_df.to_excel(writer, sheet_name="Resumen por Codigo", index=False)
        resumen_cedis_df.to_excel(writer, sheet_name="Resumen por Codigo y Cedis", index=False)
        detalle_df.to_excel(writer, sheet_name="Detalle", index=False)

        from openpyxl.styles import Font, PatternFill, Alignment

        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill("solid", fgColor="1F3864")
        for sheet in writer.sheets.values():
            for cell in sheet[1]:
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = Alignment(horizontal="center", wrap_text=True)
            for col in sheet.columns:
                max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
                sheet.column_dimensions[col[0].column_letter].width = min(max(max_len + 2, 10), 45)
            sheet.freeze_panes = "A2"

    buf.seek(0)
    return buf.getvalue()


def df_to_table_data(df, money_cols=()):
    data = [list(df.columns)]
    for _, row in df.iterrows():
        r = []
        for c in df.columns:
            v = row[c]
            if c in money_cols and isinstance(v, (int, float)):
                r.append(f"{v:,.2f}")
            else:
                r.append("" if pd.isna(v) else str(v))
        data.append(r)
    return data


def build_pdf(detalle_df, resumen_codigo_df, resumen_orden_df, resumen_cedis_df):
    buf = io.BytesIO()
    doc = SimpleDocTemplate(
        buf, pagesize=landscape(letter),
        leftMargin=1.2 * cm, rightMargin=1.2 * cm, topMargin=1.2 * cm, bottomMargin=1.2 * cm,
    )
    styles = getSampleStyleSheet()
    title_style = styles["Heading1"]
    sub_style = styles["Heading2"]
    story = []

    def add_table(title, df, money_cols):
        story.append(Paragraph(title, sub_style))
        story.append(Spacer(1, 0.3 * cm))
        if df is None or df.empty or len(df.columns) == 0:
            story.append(Paragraph("Sin datos.", styles["Normal"]))
            story.append(Spacer(1, 0.8 * cm))
            return
        data = df_to_table_data(df, money_cols)
        t = Table(data, repeatRows=1)
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F3864")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("FONTSIZE", (0, 0), (-1, -1), 7),
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#BFBFBF")),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F2F2F2")]),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ]))
        story.append(t)
        story.append(Spacer(1, 0.8 * cm))

    story.append(Paragraph("Reporte de Pedidos (Purchase Orders)", title_style))
    story.append(Paragraph(datetime.now().strftime("Generado: %d-%b-%Y %H:%M"), styles["Normal"]))
    story.append(Spacer(1, 0.5 * cm))

    add_table("Resumen por Orden", resumen_orden_df, money_cols={"vendor_ext_cost", "net_ext_cost", "po_total_neto"})
    story.append(PageBreak())
    add_table("Resumen por Código de Artículo", resumen_codigo_df, money_cols={"vendor_ext_cost", "net_ext_cost"})
    story.append(PageBreak())
    add_table("Resumen por Código y CEDIS", resumen_cedis_df, money_cols={"vendor_ext_cost", "net_ext_cost"})
    story.append(PageBreak())
    add_table("Detalle de Partidas", detalle_df, money_cols={"costo_uop", "vendor_ext_cost", "net_ext_cost"})

    doc.build(story)
    buf.seek(0)
    return buf.getvalue()


# ------------------------------------------------------------------
# UI
# ------------------------------------------------------------------

st.markdown(
    "<h1>Reporte de Pedidos "
    "<span style='font-size:6pt; font-family:Calibri, sans-serif;'>By Ing Ramón Villanueva</span></h1>",
    unsafe_allow_html=True,
)
st.caption("Carga uno o varios PDF de pedido, genera el reporte y descárgalo en Excel o PDF.")

if "uploader_key" not in st.session_state:
    st.session_state["uploader_key"] = 0

uploaded_files = st.file_uploader(
    "Arrastra o selecciona los PDF de pedido", type="pdf", accept_multiple_files=True,
    key=f"pdf_uploader_{st.session_state['uploader_key']}",
)

if uploaded_files:
    st.write(f"{len(uploaded_files)} archivo(s) cargado(s).")

col_gen, col_clear = st.columns([3, 1])
with col_gen:
    generar = st.button("Generar reporte", type="primary", disabled=not uploaded_files, use_container_width=True)
with col_clear:
    limpiar = st.button("Limpiar", use_container_width=True)

if limpiar:
    for k in ("detalle_df", "resumen_codigo_df", "resumen_orden_df", "resumen_cedis_df", "warnings", "raw_texts"):
        st.session_state.pop(k, None)
    st.session_state["uploader_key"] += 1
    st.rerun()

DETALLE_COLUMNS = [
    "archivo", "orden", "cedis", "proveedor", "codigo_item", "descripcion", "departamento",
    "cantidad", "pack_size", "uop", "costo_uop", "vendor_ext_cost", "net_ext_cost",
]

if generar:
    all_headers, all_items, all_warnings, raw_texts = [], [], [], {}
    for f in uploaded_files:
        header, items, warnings, full_text = process_pdf(f)
        all_headers.append(header)
        all_items.extend(items)
        all_warnings.extend(warnings)
        raw_texts[f.name] = full_text

    detalle_df = pd.DataFrame(all_items)
    if not detalle_df.empty:
        detalle_df = detalle_df[DETALLE_COLUMNS]
    else:
        detalle_df = pd.DataFrame(columns=DETALLE_COLUMNS)

    resumen_orden_df = pd.DataFrame(all_headers)
    if not resumen_orden_df.empty:
        qty_by_order = detalle_df.groupby("orden")["cantidad"].sum() if not detalle_df.empty else pd.Series(dtype=float)
        vendor_by_order = detalle_df.groupby("orden")["vendor_ext_cost"].sum() if not detalle_df.empty else pd.Series(dtype=float)
        net_by_order = detalle_df.groupby("orden")["net_ext_cost"].sum() if not detalle_df.empty else pd.Series(dtype=float)
        resumen_orden_df["cajas_totales"] = resumen_orden_df["orden"].map(qty_by_order).fillna(0)
        resumen_orden_df["vendor_ext_cost"] = resumen_orden_df["orden"].map(vendor_by_order).fillna(0)
        resumen_orden_df["net_ext_cost"] = resumen_orden_df["orden"].map(net_by_order).fillna(0)

    if not detalle_df.empty:
        resumen_codigo_df = (
            detalle_df.groupby(["codigo_item", "descripcion"], as_index=False)
            .agg(
                num_ordenes=("orden", "nunique"),
                cantidad_total=("cantidad", "sum"),
                vendor_ext_cost=("vendor_ext_cost", "sum"),
                net_ext_cost=("net_ext_cost", "sum"),
            )
            .sort_values("net_ext_cost", ascending=False)
        )
    else:
        resumen_codigo_df = pd.DataFrame(
            columns=["codigo_item", "descripcion", "num_ordenes", "cantidad_total", "vendor_ext_cost", "net_ext_cost"]
        )

    if not detalle_df.empty:
        resumen_cedis_df = (
            detalle_df.groupby(["cedis", "codigo_item", "descripcion"], as_index=False)
            .agg(
                num_ordenes=("orden", "nunique"),
                cantidad_total=("cantidad", "sum"),
                vendor_ext_cost=("vendor_ext_cost", "sum"),
                net_ext_cost=("net_ext_cost", "sum"),
            )
            .sort_values(["cedis", "net_ext_cost"], ascending=[True, False])
        )
    else:
        resumen_cedis_df = pd.DataFrame(
            columns=["cedis", "codigo_item", "descripcion", "num_ordenes", "cantidad_total", "vendor_ext_cost", "net_ext_cost"]
        )

    st.session_state["detalle_df"] = detalle_df
    st.session_state["resumen_codigo_df"] = resumen_codigo_df
    st.session_state["resumen_orden_df"] = resumen_orden_df
    st.session_state["resumen_cedis_df"] = resumen_cedis_df
    st.session_state["warnings"] = all_warnings
    st.session_state["raw_texts"] = raw_texts
    st.session_state["report_key"] = st.session_state.get("report_key", 0) + 1

if "detalle_df" in st.session_state:
    for w in st.session_state["warnings"]:
        st.warning(w)

    detalle_df = st.session_state["detalle_df"]
    resumen_codigo_df = st.session_state["resumen_codigo_df"]
    resumen_orden_df = st.session_state["resumen_orden_df"]
    resumen_cedis_df = st.session_state["resumen_cedis_df"]

    if detalle_df.empty:
        with st.expander("No se detectaron partidas — ver texto extraído del PDF (diagnóstico)"):
            for name, text in st.session_state["raw_texts"].items():
                st.text(f"--- {name} ---")
                st.text_area(name, text, height=300, key=f"raw_{name}")

    tab1, tab2, tab3, tab4 = st.tabs(
        ["Resumen por Orden", "Resumen por Código", "Resumen por Código y CEDIS", "Detalle"]
    )

    with tab1:
        st.dataframe(resumen_orden_df, use_container_width=True, hide_index=True)
    with tab2:
        st.dataframe(resumen_codigo_df, use_container_width=True, hide_index=True)
    with tab3:
        st.dataframe(resumen_cedis_df, use_container_width=True, hide_index=True)
    with tab4:
        edited_detalle = st.data_editor(
            detalle_df, use_container_width=True, hide_index=True, num_rows="dynamic",
            key=f"detalle_editor_{st.session_state.get('report_key', 0)}",
        )
        st.session_state["detalle_df"] = edited_detalle

    st.divider()
    col1, col2 = st.columns(2)

    excel_bytes = build_excel(
        st.session_state["detalle_df"], resumen_codigo_df, resumen_orden_df, resumen_cedis_df
    )
    pdf_bytes = build_pdf(
        st.session_state["detalle_df"], resumen_codigo_df, resumen_orden_df, resumen_cedis_df
    )

    with col1:
        st.download_button(
            "Descargar Excel",
            data=excel_bytes,
            file_name=f"reporte_pedidos_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
        )
    with col2:
        st.download_button(
            "Descargar PDF",
            data=pdf_bytes,
            file_name=f"reporte_pedidos_{datetime.now().strftime('%Y%m%d_%H%M')}.pdf",
            mime="application/pdf",
            use_container_width=True,
        )
else:
    st.info("Carga los PDF y presiona 'Generar reporte' para ver el detalle y el resumen por código.")
