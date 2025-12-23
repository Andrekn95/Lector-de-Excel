import streamlit as st
import pandas as pd
from openpyxl import load_workbook
from PIL import Image
from io import BytesIO
import json
import tempfile
import os

st.set_page_config(page_title="Excel Processor", layout="wide")


def detectar_fila_encabezados(df):
    keywords = ['ITEM', 'DESCRIPTION', 'PACKAGE', 'QUANTITY', 'PRICE', 'AMOUNT']
    for i, row in df.iterrows():
        texto = ' '.join(str(c).upper() for c in row if pd.notna(c))
        if sum(k in texto for k in keywords) >= 2:
            return i
    return 0



def es_fila_administrativa(row):
    texto = ' '.join(str(c).upper() for c in row if pd.notna(c))
    claves = ['CONDITIONS', 'BANK', 'ACCOUNT', 'PAYMENT', 'ADDRESS']
    return any(c in texto for c in claves)



def procesar_tabla(df_raw):
    fila_header = detectar_fila_encabezados(df_raw)

    df = df_raw.iloc[fila_header:].copy()
    df.columns = df.iloc[0]
    df = df.iloc[1:].reset_index(drop=True)
    df.columns = [str(c).strip() for c in df.columns]

    col_item = next(c for c in df.columns if 'ITEM' in c.upper())

    productos = []
    producto_actual = None
    item_actual = None 
    for _, row in df.iterrows():

        if es_fila_administrativa(row):
            break

        item_val = row[col_item]

        # NUEVO ITEM
        if pd.notna(item_val) and str(item_val).strip() != '':
            if producto_actual:
                productos.append(producto_actual)

            item_actual = str(item_val).strip()
            producto_actual = {
                "ITEM": item_actual,
                "FILAS": [],
                "IMAGENES": []
            }

        # SUBFILA → USAR ÚLTIMO ITEM
        if producto_actual:
            fila_limpia = {}

            for col, val in row.items():
                if col == col_item:
                    fila_limpia[col] = item_actual
                elif pd.notna(val) and str(val).strip().lower() not in ['none', 'nan', '']:
                    fila_limpia[col] = str(val).strip()

            if len(fila_limpia) > 1:
                producto_actual["FILAS"].append(fila_limpia)

    if producto_actual:
        productos.append(producto_actual)

    return productos


def extraer_imagenes(path_excel, productos):
    wb = load_workbook(path_excel)
    ws = wb.active

    item_por_fila = {}
    ultimo_item = None

    for i, row in enumerate(ws.iter_rows(), start=1):
        if row and row[0].value:
            ultimo_item = str(row[0].value).strip()
        if ultimo_item:
            item_por_fila[i] = ultimo_item

    for img in ws._images:
        fila = img.anchor._from.row + 1
        img_bytes = img._data()
        pil = Image.open(BytesIO(img_bytes))
        pil.thumbnail((300, 300))

        item = item_por_fila.get(fila)
        if item:
            for p in productos:
                if p["ITEM"] == item:
                    p["IMAGENES"].append(pil)

    return productos


# --------------------------------------------------
# UI
# --------------------------------------------------
def main():
    st.title("📊 Excel Visual + JSON")

    file = st.file_uploader("Sube Excel", type=["xlsx"])

    if not file:
        return

    with tempfile.NamedTemporaryFile(delete=False, suffix=".xlsx") as tmp:
        tmp.write(file.getvalue())
        path = tmp.name

    df_raw = pd.read_excel(file, header=None)
    productos = procesar_tabla(df_raw)
    productos = extraer_imagenes(path, productos)

    tabs = st.tabs(["📋 Tabla", "🖼️ Imágenes", "📦 JSON"])

    # ---------------- TABLA ----------------
    with tabs[0]:
        for prod in productos:
            st.subheader(f"ITEM: {prod['ITEM']}")
            st.dataframe(pd.DataFrame(prod["FILAS"]), use_container_width=True)

    # ---------------- IMÁGENES ----------------
    with tabs[1]:
        for prod in productos:
            if prod["IMAGENES"]:
                st.subheader(f"ITEM: {prod['ITEM']}")
                cols = st.columns(len(prod["IMAGENES"]))
                for i, img in enumerate(prod["IMAGENES"]):
                    cols[i].image(img)

    # ---------------- JSON ----------------
    with tabs[2]:
        json_data = {
            "productos": [
                {
                    "item": p["ITEM"],
                    "detalles": p["FILAS"],
                    "imagenes": len(p["IMAGENES"])
                }
                for p in productos
            ]
        }
        st.code(json.dumps(json_data, indent=2, ensure_ascii=False), language="json")

    os.unlink(path)


if __name__ == "__main__":
    main()
