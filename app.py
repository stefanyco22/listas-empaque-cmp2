import streamlit as st
import pandas as pd
import io
from datetime import datetime

st.set_page_config(page_title="📦 Sistema de Consolidación de Listas de Empaque CMP", layout="centered")

st.markdown("<h1 style='color:#004080;text-align:center;'>📦 Sistema de Consolidación de Listas de Empaque CMP</h1>", unsafe_allow_html=True)
st.write("Sube primero el archivo **CONSOLIDADO.xlsx** y luego una o varias **Listas de Empaque**.")

# --- Subir consolidado ---
st.subheader("1️⃣ Subir archivo CONSOLIDADO (.xlsx) – columnas: DESPACHO, COD., DESCRIPCION")
file_consol = st.file_uploader("Cargar CONSOLIDADO", type=["xlsx"], key="consol")

df_consol = None
if file_consol:
    df_consol_raw = pd.read_excel(file_consol, dtype=str)
    df_consol_raw.columns = df_consol_raw.columns.str.strip().str.upper()

    # Buscar columnas similares
    col_cod = next((c for c in df_consol_raw.columns if "COD" in c), None)
    col_desc = next((c for c in df_consol_raw.columns if "DESC" in c), None)

    if not col_cod or not col_desc:
        st.error("❌ No se encontraron las columnas 'COD.' y 'DESCRIPCION' en el CONSOLIDADO.")
    else:
        df_consol = df_consol_raw[[col_cod, col_desc]].dropna()
        st.success("✅ Consolidado cargado correctamente.")
        if st.checkbox("Ver primeras filas del CONSOLIDADO"):
            st.dataframe(df_consol.head())

# --- Subir listas de empaque ---
st.subheader("2️⃣ Subir una o varias Listas de Empaque (.xlsx)")
files_empaque = st.file_uploader("Cargar Listas de Empaque", type=["xlsx"], accept_multiple_files=True, key="listas")

if df_consol is not None and files_empaque:
    consol_map = dict(zip(df_consol.iloc[:,0].astype(str).str.strip(), df_consol.iloc[:,1]))

    resultados = {}
    for f in files_empaque:
        try:
            df_raw = pd.read_excel(f, header=None, dtype=str)
            header_row, cols = None, []

            # Detectar encabezados
            for i, row in df_raw.iterrows():
                joined = " ".join(str(v).upper() for v in row.tolist())
                if "NO." in joined and "PARTE" in joined and "EMPACADA" in joined:
                    header_row = i
                    break

            if header_row is None:
                st.warning(f"⚠️ No se encontraron encabezados en {f.name}. Saltado.")
                continue

            df = pd.read_excel(f, skiprows=header_row + 1, dtype=str)
            df.columns = df.columns.str.strip().str.upper()

            col_caja = next((c for c in df.columns if "CAJA" in c), None)
            col_parte = next((c for c in df.columns if "PARTE" in c), None)
            col_cant = next((c for c in df.columns if "EMPACADA" in c), None)

            if not all([col_caja, col_parte, col_cant]):
                st.warning(f"⚠️ Columnas esperadas no encontradas en {f.name}.")
                continue

            df_extract = df[[col_caja, col_parte, col_cant]].copy()
            df_extract.columns = ["No. de Caja", "Número de Parte", "Cantidad Empacada"]
            df_extract["No. de Caja"].fillna(method="ffill", inplace=True)
            df_extract["Descripción"] = df_extract["Número de Parte"].astype(str).str.strip().map(consol_map).fillna("NO ENCONTRADO")

            # Agregar columnas vacías
            for c in ["CANTIDAD FISICA","U/M","U/M POR CADA","ORDEN DE PRODUCCION","LOTE","OBSERVACION"]:
                df_extract[c] = ""

            resultados[f.name] = df_extract

        except Exception as e:
            st.error(f"Error procesando {f.name}: {e}")

    if resultados:
        fecha = datetime.now().strftime("%Y%m%d")
        with pd.ExcelWriter(f"LISTAS_EMPAQUE_CMP_{fecha}.xlsx", engine="xlsxwriter") as writer:
            for nombre, df in resultados.items():
                hoja = nombre.replace(".xlsx", "")[:30]
                df.to_excel(writer, index=False, sheet_name=hoja)

        with open(f"LISTAS_EMPAQUE_CMP_{fecha}.xlsx", "rb") as f_out:
            st.download_button("⬇️ Descargar Consolidado Final", f_out, file_name=f"LISTAS_EMPAQUE_CMP_{fecha}.xlsx")
        st.success("✅ Procesamiento completado correctamente.")
