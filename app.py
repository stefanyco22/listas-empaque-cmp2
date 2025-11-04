import streamlit as st
import pandas as pd
import io
import unicodedata
from datetime import datetime

st.set_page_config(page_title="📦 Sistema de Consolidación de Listas de Empaque CMP", layout="centered")

# --- Helpers ---
def normalize_text(s):
    if pd.isna(s):
        return ""
    s = str(s)
    s = s.strip().lower()
    # remove accents
    s = ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')
    return s

def find_header_row(sheet_df, max_search_rows=60):
    """
    sheet_df: DataFrame read with header=None
    returns: header_row index (int) and dict of column indices {'caja':i, 'parte':j, 'cant':k}
    """
    for r in range(min(max_search_rows, sheet_df.shape[0])):
        row = sheet_df.iloc[r].fillna("").astype(str).tolist()
        norm = [normalize_text(x) for x in row]
        # find columns containing keywords
        col_caja = next((i for i, v in enumerate(norm) if 'caja' in v), None)
        col_parte = next((i for i, v in enumerate(norm) if 'parte' in v), None)
        col_cant = next((i for i, v in enumerate(norm) if 'cantidad' in v), None)
        # require at least the three keywords present somewhere in row
        has_caja = any('caja' in v for v in norm)
        has_parte = any('parte' in v for v in norm)
        has_cant = any('cantidad' in v for v in norm)
        if has_caja and has_parte and has_cant:
            return r, {'caja': col_caja, 'parte': col_parte, 'cantidad': col_cant}
    return None, {}

# --- Styles ---
st.markdown(
    """
    <style>
    .stApp { background-color: #f6fbff; }
    .header {background:#0b5ed7; padding:14px; border-radius:8px; color:white}
    .card {background: white; padding:12px; border-radius:8px; box-shadow:0 1px 3px rgba(0,0,0,0.08);}
    .small {font-size:13px; color:#334155}
    .btn {background:#0b5ed7; color:white; padding:8px 12px; border-radius:6px;}
    </style>
    """, unsafe_allow_html=True
)

st.markdown('<div class="header"><h2>📦 Sistema de Consolidación de Listas de Empaque CMP</h2></div>', unsafe_allow_html=True)
st.write("Sube primero el archivo **CONSOLIDADO.xlsx** y luego una o varias **Listas de Empaque**. La app detecta automáticamente la fila de encabezado y extrae los datos debajo (rellenando No. de Caja).")

# Upload consolidated file
consolidado_file = st.file_uploader("📘 Subir archivo CONSOLIDADO (.xlsx) — columnas: DESPACHO, COD., DESCRIPCION", type=["xlsx"])
if consolidado_file:
    try:
        df_consol_raw = pd.read_excel(consolidado_file)
    except Exception as e:
        st.error(f"Error leyendo CONSOLIDADO: {e}")
        st.stop()

    # normalize consolidated columns
    cols = [normalize_text(c) for c in df_consol_raw.columns]
    df_consol_raw.columns = cols
    # find cod. and descripcion columns
    cod_col = next((c for c in df_consol_raw.columns if 'cod' in c), None)
    desc_col = next((c for c in df_consol_raw.columns if 'descripcion' in c), None)
    if cod_col is None or desc_col is None:
        st.error("El CONSOLIDADO debe contener columnas que incluyan 'COD' y 'DESCRIPCION'. Revisa nombres.")
        st.stop()
    else:
        st.success("✅ Consolidado cargado correctamente.")
        if st.checkbox("Ver primeras filas del CONSOLIDADO"):
            st.dataframe(df_consol_raw.head())

        mapping = dict(zip(df_consol_raw[cod_col].astype(str).str.strip(), df_consol_raw[desc_col].astype(str).str.strip()))

        lista_files = st.file_uploader("📄 Subir Listas de Empaque (.xlsx) - puedes seleccionar varias", type=["xlsx"], accept_multiple_files=True)
        if lista_files:
            st.info(f"Se han subido {len(lista_files)} archivo(s). Procesando...")
            resultados = {}
            problemas = []
            for lista_file in lista_files:
                try:
                    # read entire sheet without header
                    raw = pd.read_excel(lista_file, header=None)
                except Exception as e:
                    problemas.append((lista_file.name, f"Error lectura: {e}"))
                    continue

                header_row, cols_idx = find_header_row(raw, max_search_rows=60)
                if header_row is None or not cols_idx:
                    problemas.append((lista_file.name, "No se encontró la fila de encabezado con 'No. de Caja', 'Número de Parte' y 'Cantidad Empacada'"))
                    continue

                col_caja = cols_idx.get('caja')
                col_parte = cols_idx.get('parte')
                col_cant = cols_idx.get('cantidad')

                # slice data below header row
                data = raw.iloc[header_row+1:, [col_caja, col_parte, col_cant]].copy()
                data.columns = ["No. de Caja", "Número de Parte", "Cantidad Empacada"]

                # forward fill box numbers
                data["No. de Caja"] = data["No. de Caja"].ffill()

                # ensure Numero de Parte as string
                data["Número de Parte"] = data["Número de Parte"].astype(str).str.strip()

                # map descriptions
                data["Descripción"] = data["Número de Parte"].map(mapping).fillna("NO ENCONTRADO")

                # add empty columns
                data["CANTIDAD FISICA"] = ""
                data["U/M"] = ""
                data["U/M POR CADA"] = ""
                data["ORDEN DE PRODUCCION"] = ""
                data["LOTE"] = ""
                data["OBSERVACION"] = ""

                resultados[lista_file.name.replace(".xlsx","")] = data

            if len(resultados) == 0:
                st.warning("No se pudo procesar ninguna lista. Revisa los errores:")
                for p in problemas:
                    st.write("•", p[0], "-", p[1])
            else:
                # build excel in memory
                buffer = io.BytesIO()
                timestamp = datetime.now().strftime("%Y-%m-%d")
                out_fname = f"LISTAS_DE_EMPAQUE_{timestamp}.xlsx"
                with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                    for sheet_name, df_out in resultados.items():
                        safe_name = sheet_name[:31]
                        df_out.to_excel(writer, sheet_name=safe_name, index=False)
                buffer.seek(0)

                st.success("✅ Consolidación completada correctamente.")
                st.download_button("⬇️ Descargar Excel consolidado", data=buffer, file_name=out_fname, mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
                if problemas:
                    st.warning("Algunos archivos tuvieron problemas:")
                    for p in problemas:
                        st.write("•", p[0], "-", p[1])