import streamlit as st
import pandas as pd
import io
import unicodedata
from datetime import datetime

st.set_page_config(page_title="📦 Sistema de Consolidación de Listas de Empaque CMP", layout="centered")

def normalize_text(s):
    if pd.isna(s):
        return ""
    s = str(s)
    s = s.strip().lower()
    s = ''.join(c for c in unicodedata.normalize('NFD', s) if unicodedata.category(c) != 'Mn')
    return s

def find_exact_header_row(df_no_header, targets):
    max_search = min(80, df_no_header.shape[0])
    for r in range(max_search):
        row = df_no_header.iloc[r].fillna("").astype(str).tolist()
        norm = [normalize_text(x) for x in row]
        mapping = {}
        found_all = True
        for t_norm, key in targets.items():
            idx = next((i for i, v in enumerate(norm) if v == normalize_text(t_norm)), None)
            if idx is None:
                # fallback: contains
                idx = next((i for i, v in enumerate(norm) if normalize_text(t_norm).replace('.','').split()[0] in v), None)
            if idx is None:
                found_all = False
                break
            mapping[key] = idx
        if found_all:
            return r, mapping
    return None, {}

# Styles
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
st.write("Sube primero el archivo **CONSOLIDADO.xlsx** y luego una o varias **Listas de Empaque**. La app detecta la fila de encabezado exacta y extrae los datos debajo (rellenando No. de Caja).")

consolidado_file = st.file_uploader("📘 Subir archivo CONSOLIDADO (.xlsx) — columnas: DESPACHO, COD., DESCRIPCION", type=["xlsx"])
if consolidado_file:
    try:
        df_consol_raw = pd.read_excel(consolidado_file)
    except Exception as e:
        st.error(f"Error leyendo CONSOLIDADO: {e}")
        st.stop()

    cols_norm = [normalize_text(c) for c in df_consol_raw.columns]
    df_consol_raw.columns = cols_norm
    cod_col = next((c for c in df_consol_raw.columns if 'cod' in c), None)
    desc_col = next((c for c in df_consol_raw.columns if 'descripcion' in c), None)
    if cod_col is None or desc_col is None:
        st.error("El CONSOLIDADO debe contener columnas que incluyan 'COD' y 'DESCRIPCION'.")
        st.stop()
    st.success("✅ Consolidado cargado correctamente.")
    if st.checkbox("Ver primeras filas del CONSOLIDADO"):
        st.dataframe(df_consol_raw.head())

    mapping = dict(zip(df_consol_raw[cod_col].astype(str).str.strip(), df_consol_raw[desc_col].astype(str).str_strip() if hasattr(df_consol_raw[desc_col],'astype') else df_consol_raw[desc_col].astype(str)))

    lista_files = st.file_uploader("📄 Subir Listas de Empaque (.xlsx) - puedes seleccionar varias", type=["xlsx"], accept_multiple_files=True)
    if lista_files:
        st.info(f"Se han subido {len(lista_files)} archivo(s). Procesando...")
        resultados = {}
        problemas = []
        targets = {"No. de Caja":"caja", "Número de Parte":"parte", "Numero de Parte":"parte", "Cantidad Empacada":"cantidad", "Cantidad Empac.":"cantidad"}
        for lista_file in lista_files:
            try:
                raw = pd.read_excel(io.BytesIO(lista_file.getvalue()), header=None)
            except Exception as e:
                problemas.append((lista_file.name, f"Error lectura: {e}"))
                continue

            header_row, cols_idx = find_exact_header_row(raw, targets)
            if header_row is None or not cols_idx:
                problemas.append((lista_file.name, "No se encontró la fila de encabezado exacta con 'No. de Caja', 'Número de Parte' y 'Cantidad Empacada'"))
                continue

            col_caja = cols_idx.get('caja')
            col_parte = cols_idx.get('parte')
            col_cant = cols_idx.get('cantidad')

            data = raw.iloc[header_row+1:, [col_caja, col_parte, col_cant]].copy()
            data.columns = ["No. de Caja", "Número de Parte", "Cantidad Empacada"]

            data["No. de Caja"] = data["No. de Caja"].ffill()
            data["Número de Parte"] = data["Número de Parte"].astype(str).str.strip()
            data["Descripción"] = data["Número de Parte"].map(mapping).fillna("NO ENCONTRADO")

            data["CANTIDAD FISICA"] = ""
            data["U/M"] = ""
            data["U/M POR CADA"] = ""
            data["ORDEN DE PRODUCCION"] = ""
            data["LOTE"] = ""
            data["OBSERVACION"] = ""

            sheet_name = lista_file.name.replace(".xlsx","")
            resultados[sheet_name[:31]] = data

        if len(resultados) == 0:
            st.warning("No se pudo procesar ninguna lista. Revisa los errores:")
            for p in problemas:
                st.write("•", p[0], "-", p[1])
        else:
            buffer = io.BytesIO()
            timestamp = datetime.now().strftime("%Y-%m-%d")
            out_fname = f"Listas_Empaque_CMP_{timestamp}.xlsx"
            with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
                for sheet_name, df_out in resultados.items():
                    df_out.to_excel(writer, sheet_name=sheet_name, index=False)
            buffer.seek(0)
            st.success("✅ Consolidación completada correctamente.")
            st.download_button("⬇️ Descargar Excel consolidado", data=buffer, file_name=out_fname, mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
            if problemas:
                st.warning("Algunos archivos tuvieron problemas:")
                for p in problemas:
                    st.write("•", p[0], "-", p[1])