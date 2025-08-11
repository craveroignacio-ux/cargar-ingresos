
import io
import json
from datetime import datetime

import streamlit as st
from openpyxl import load_workbook, Workbook

st.set_page_config(page_title="Carga de Ingresos", page_icon="💼", layout="centered")

HEADERS = [
    "ID/IN", "Fecha", "Razón Social", "Concepto", "Centro Costo", "Unidad Negocio",
    "Tipo Comprobante", "Tipo", "Número", "Col J", "Col K", "Col L", "Otros Importes",
    "Descripción", "Flag 105", "Flag 21", "IVA", "Percepciones", "Moneda es PESO",
    "Monto", "TC", "¿Tiene PDF?", "Col V", "Col W", "Ruta PDF", "Campaña"
]

COL_MAP = {
    "AFIP": "P",
    "Servicios": "Q",
    "Aportes": "R",
    "Alquiler": "S",
    "Venta Maquinaria": "T",
    "Prestamos": "U",
}

def read_col(ws, addr):
    data = []
    for row in ws[addr]:
        for c in row:
            v = c.value
            if v is not None and str(v).strip() != "":
                data.append(str(v).strip())
    return data

def ensure_headers(ws):
    if ws.max_row == 1 and all((ws.cell(1, c).value is None for c in range(1, 27))):
        for i, h in enumerate(HEADERS, start=1):
            ws.cell(1, i).value = h

def load_lists_from_bytes(xlsx_bytes):
    wb = load_workbook(io.BytesIO(xlsx_bytes), data_only=True)
    lists = {}

    def get_ws(name):
        if name not in wb.sheetnames:
            raise RuntimeError(f"No se encuentra la hoja '{name}' en el libro.")
        return wb[name]

    wsDatos = get_ws("Datos")
    wsDL = get_ws("DATOLISTAS")
    wsComp = get_ws("DATOS_COMPROBANTES")

    lists["razon"] = read_col(wsDatos, "C6:C900")
    lists["concepto"] = read_col(wsDL, "B5:B10")
    lists["centro"] = read_col(wsDL, "B11:B19")
    lists["tipoComp"] = read_col(wsComp, "B4:B9")
    lists["tipo"] = read_col(wsComp, "B12:B20")
    lists["campania"] = read_col(wsDL, "C70:C78")

    unidades = {}
    for centro, col in COL_MAP.items():
        unidades[centro.upper()] = read_col(wsDL, f"{col}22:{col}34")
    lists["unidades"] = unidades

    return lists

def append_row_to_workbook(xlsx_bytes, row_values):
    # Abrimos el libro existente y escribimos una fila nueva en FACTURACION.
    wb = load_workbook(io.BytesIO(xlsx_bytes))
    ws = wb["FACTURACION"] if "FACTURACION" in wb.sheetnames else wb.create_sheet("FACTURACION")
    ensure_headers(ws)
    next_row = ws.max_row + 1
    for col_idx, val in enumerate(row_values, start=1):
        ws.cell(next_row, col_idx).value = val
    ws.cell(next_row, 20).number_format = "#,##0.00"
    ws.cell(next_row, 21).number_format = "#,##0.00"
    out = io.BytesIO()
    wb.save(out)
    out.seek(0)
    return out.getvalue()

st.title("💼 Carga de Ingresos (versión web)")
st.caption("Subí tu Excel maestro (con hojas DATOS, DATOLISTAS y DATOS_COMPROBANTES) para poder cargar facturas desde el celular.")

uploaded = st.file_uploader("Subí tu archivo Excel (.xlsx o .xlsm)", type=["xlsx", "xlsm"])

if "lists" not in st.session_state:
    st.session_state.lists = None
if "xlsx_bytes" not in st.session_state:
    st.session_state.xlsx_bytes = None

if uploaded is not None:
    xbytes = uploaded.read()
    try:
        lists = load_lists_from_bytes(xbytes)
        st.session_state.lists = lists
        st.session_state.xlsx_bytes = xbytes
        st.success("Listas cargadas correctamente.")
    except Exception as e:
        st.error(f"No se pudieron cargar las listas: {e}")

if st.session_state.lists is None:
    st.stop()

lists = st.session_state.lists

# Formulario
st.subheader("Nueva carga")
with st.form("form_carga", clear_on_submit=False):
    c1, c2, c3 = st.columns(3)
    with c1:
        fecha = st.date_input("Fecha", value=datetime.today())
        razon = st.selectbox("Razón Social", lists.get("razon", []))
        concepto = st.selectbox("Concepto", lists.get("concepto", []))

    with c2:
        centro = st.selectbox("Centro de costo", lists.get("centro", []))
        # dependiente
        unidades = lists.get("unidades", {}).get(str(centro).strip().upper(), [])
        unidad = st.selectbox("Unidad de negocio", unidades)
        campania = st.selectbox("Campaña", lists.get("campania", []))

    with c3:
        tipocomp = st.selectbox("Tipo de comprobante", lists.get("tipoComp", []))
        tipo = st.selectbox("Tipo (C/D/E…)", lists.get("tipo", []))
        numero = st.text_input("Número")

    c4, c5, c6 = st.columns(3)
    with c4:
        monto = st.number_input("Monto", min_value=0.0, step=1.0, format="%.2f")
        otros = st.number_input("Otros importes", min_value=0.0, step=1.0, format="%.2f")
    with c5:
        iva = st.number_input("IVA", min_value=0.0, step=1.0, format="%.2f")
        perc = st.number_input("Percepciones", min_value=0.0, step=1.0, format="%.2f")
    with c6:
        moneda = st.selectbox("Moneda", ["PESO", "DOLAR"], index=0)
        tc = st.number_input("Tipo de cambio (si Dólar)", min_value=0.0, step=0.1, format="%.2f")

    ruta_pdf = st.text_input("Ruta/URL PDF (opcional)")
    desc = st.text_input("Descripción (opcional)")

    guardar = st.form_submit_button("Guardar")

if guardar:
    if not razon or not tipocomp or not numero or monto is None:
        st.warning("Completá Razón Social, Tipo Comprobante, Número y Monto.")
    elif moneda == "DOLAR" and (tc is None or tc <= 0):
        st.warning("Si la moneda es Dólar, indicá un tipo de cambio válido.")
    else:
        row = [None] * 26
        # Notar que guardamos la fecha al estilo de tu macro (mm/dd/YYYY)
        row[1]  = fecha.strftime("%m/%d/%Y")
        row[2]  = razon
        row[3]  = concepto
        row[4]  = centro
        row[5]  = unidad
        row[6]  = tipocomp
        row[7]  = tipo
        row[8]  = numero
        row[12] = otros if otros > 0 else None
        row[13] = desc if desc else None
        row[14] = False   # Flag 105 por defecto
        row[15] = True    # Flag 21 por defecto
        row[16] = iva if iva > 0 else None
        row[17] = perc if perc > 0 else None
        row[18] = True if moneda == "PESO" else False
        row[19] = float(monto)
        row[20] = float(tc) if tc > 0 else None
        row[21] = True if ruta_pdf else False
        row[24] = ruta_pdf if ruta_pdf else None
        row[25] = campania

        try:
            new_bytes = append_row_to_workbook(st.session_state.xlsx_bytes, row)
            st.success("Comprobante agregado.")
            st.download_button("Descargar Excel actualizado", data=new_bytes, file_name="FACTURACION_actualizado.xlsx", mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
        except Exception as e:
            st.error(f"No se pudo guardar: {e}")
