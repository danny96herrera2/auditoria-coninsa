import io
import re
from datetime import datetime, date
import streamlit as st
import pandas as pd
import numpy as np
import altair as alt
from streamlit_drawable_canvas import st_canvas
import streamlit.components.v1 as components

# 1. CONFIGURACIÓN DE PÁGINA
st.set_page_config(page_title="Auditoría Coninsa", page_icon="🏗️", layout="wide")

# ==========================================
# 2. DISEÑO VISUAL Y REGLAS ESTRICTAS DE IMPRESIÓN (CSS)
# ==========================================
st.markdown("""
<style>
.stApp { background-color: #f4f6f9; }
.header-corporativo {
    background-color: #002856;
    padding: 25px;
    border-radius: 10px;
    border-bottom: 6px solid #8CC63F;
    margin-bottom: 25px;
    text-align: center;
    box-shadow: 0px 4px 15px rgba(0, 0, 0, 0.1);
}
.header-corporativo h1 {
    color: #FFFFFF !important;
    font-size: 2.5rem;
    font-weight: 800;
    margin: 0;
    text-transform: uppercase;
}
.header-corporativo p {
    color: #8CC63F !important;
    font-size: 1.4rem;
    margin-top: 8px;
    font-weight: 600;
}
.subtitulo {
    color: #002856;
    font-size: 1.5rem;
    font-weight: bold;
    margin-bottom: 15px;
    margin-top: 30px;
    border-bottom: 2px solid #8CC63F;
    padding-bottom: 5px;
}
.titulo-tabla {
    color: #002856;
    font-size: 1.2rem;
    font-weight: bold;
    margin-top: 20px;
    margin-bottom: 10px;
}
/* REGLAS MÁGICAS PARA IMPRESIÓN (PDF) */
@media print {
    section[data-testid="stSidebar"] { display: none !important; }
    header[data-testid="stHeader"] { display: none !important; }
    button { display: none !important; }
    .stApp { background-color: white !important; }
    .header-corporativo { box-shadow: none !important; border: 2px solid #002856 !important; padding: 15px !important; }
    .block-container { max-width: 100% !important; padding: 1rem !important; }
    .stDataFrame, .stDataFrame > div { height: auto !important; max-height: none !important; overflow: visible !important; }
    .stTabs [data-baseweb="tab-panel"] { display: block !important; visibility: visible !important; height: auto !important; }
    .stTabs [role="tablist"] { display: none !important; } 
    .salto-impresion { page-break-before: always; }
}
</style>
""", unsafe_allow_html=True)

# 3. CARGA DE DATOS MULTI-ARCHIVO
st.sidebar.markdown("<h2 style='color: #002856; text-align: center;'>Panel de Control</h2>", unsafe_allow_html=True)
uploaded_file = st.sidebar.file_uploader("1. Archivo PRINCIPAL (.xls / .xlsx)", type=['xls', 'xlsx'])
st.sidebar.markdown("---")
uploaded_causas = st.sidebar.file_uploader("2. Archivo CAUSAS (Opcional)", type=['xls', 'xlsx'], help="Sube el archivo de Causas para sumar el ajuste de BASE PPTO.")
st.sidebar.markdown("---")
uploaded_sucursales = st.sidebar.file_uploader("3. Costeo Sucursales (Múltiple)", type=['xls', 'xlsx'], accept_multiple_files=True, help="Sube los informes de relación de pagos (Ej: 5139, 5374, 5366) para cruzar saldos automáticamente.")

def combinar_filas_encabezado(df_raw):
    """Detecta las filas 5 y 6 (grupos y subcolumnas) y construye encabezados limpios."""
    proyecto_detectado = None
    for i in range(min(8, len(df_raw))):
        for val in df_raw.iloc[i].dropna().astype(str):
            val_clean = val.replace('\xa0', ' ').strip()
            if "PROYECTO:" in val_clean.upper():
                proyecto_detectado = re.sub(r'(?i)proyecto:\s*', '', val_clean).strip()
                break
        if proyecto_detectado:
            break

    fila_hdr = None
    for i in range(min(15, len(df_raw))):
        row_str = " ".join(df_raw.iloc[i].fillna("").astype(str).values).upper()
        if "DESCRIP" in row_str and ("VALOR" in row_str or "CANT" in row_str or "TIPO" in row_str or "CONSU" in row_str):
            fila_hdr = i
            break

    if fila_hdr is None and len(df_raw) > 5:
        fila_hdr = 5

    if fila_hdr is not None and fila_hdr > 0:
        row_sup = df_raw.iloc[fila_hdr - 1].replace(r'^\s*$', np.nan, regex=True).ffill().fillna("").astype(str).str.replace('\xa0', ' ', regex=False).str.strip()
        row_inf = df_raw.iloc[fila_hdr].fillna("").astype(str).str.replace('\xa0', ' ', regex=False).str.strip()
        nuevas_cols = []
        seen = {}
        for s, inf in zip(row_sup, row_inf):
            if "UNNAMED" in s.upper(): s = ""
            if "UNNAMED" in inf.upper(): inf = ""
            if s and inf and s.upper() != inf.upper():
                col_name = f"{s} {inf}"
            else:
                col_name = inf or s or "COL"
            if col_name in seen:
                seen[col_name] += 1
                col_name = f"{col_name}_{seen[col_name]}"
            else:
                seen[col_name] = 0
            nuevas_cols.append(col_name)
        df_clean = df_raw.iloc[fila_hdr + 1:].copy()
        df_clean.columns = nuevas_cols
        df_clean.reset_index(drop=True, inplace=True)
        return df_clean, proyecto_detectado

    df_raw.columns = df_raw.iloc[0].astype(str)
    return df_raw.iloc[1:].reset_index(drop=True), proyecto_detectado

def leer_archivo_excel_o_html(file_obj):
    file_obj.seek(0)
    content = file_obj.getvalue()
    
    # 1. Intentar como HTML (formato estándar exportado por ADPRO)
    for enc in ['utf-8', 'latin-1']:
        try:
            texto = content.decode(enc, errors='ignore')
            if '<table' in texto.lower():
                dfs = pd.read_html(io.StringIO(texto))
                if dfs:
                    df_html = dfs[0]
                    if isinstance(df_html.columns, pd.MultiIndex):
                        proyecto_detectado = None
                        for col in df_html.columns:
                            for lvl in col:
                                lvl_s = str(lvl).replace('\xa0', ' ').strip()
                                if "PROYECTO:" in lvl_s.upper():
                                    proyecto_detectado = re.sub(r'(?i)proyecto:\s*', '', lvl_s).strip()
                                    break
                            if proyecto_detectado:
                                break
                        # Tomar únicamente los últimos 2 niveles (equivalentes a fila 5 y 6 de Excel)
                        clean_cols = []
                        seen = {}
                        for col in df_html.columns:
                            ultimos_niveles = col[-2:] if len(col) >= 2 else col
                            levels = [str(x).replace('\xa0', ' ').strip() for x in ultimos_niveles if "Unnamed" not in str(x) and str(x).strip() != ""]
                            final_levels = []
                            for lvl in levels:
                                if not final_levels or final_levels[-1].upper() != lvl.upper():
                                    final_levels.append(lvl)
                            col_name = " ".join(final_levels) if final_levels else "COL"
                            if col_name in seen:
                                seen[col_name] += 1
                                col_name = f"{col_name}_{seen[col_name]}"
                            else:
                                seen[col_name] = 0
                            clean_cols.append(col_name)
                        df_html.columns = clean_cols
                        return df_html, True, proyecto_detectado
                    else:
                        top_row = pd.DataFrame([list(df_html.columns)], columns=range(df_html.shape[1]))
                        body = df_html.copy()
                        body.columns = range(df_html.shape[1])
                        df_full = pd.concat([top_row, body], ignore_index=True)
                        df_clean, proy = combinar_filas_encabezado(df_full)
                        return df_clean, True, proy
        except Exception:
            pass
            
    # 2. Intentar como Excel real (.xlsx o .xls)
    if file_obj.name.lower().endswith('.xlsx'):
        df_ex = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=None)
    else:
        try:
            df_ex = pd.read_excel(io.BytesIO(content), engine='xlrd', header=None)
        except Exception:
            df_ex = pd.read_excel(io.BytesIO(content), engine='openpyxl', header=None)
            
    df_clean, proy = combinar_filas_encabezado(df_ex)
    return df_clean, False, proy

def limpiar_numero(valor):
    if pd.isna(valor): return 0.0
    if isinstance(valor, (int, float)): return float(valor)
    val_str = str(valor).replace('$', '').replace(' ', '').replace('\xa0', '').strip()
    if not val_str: return 0.0
    val_str = val_str.replace(',', '')
    if val_str.startswith('(') and val_str.endswith(')'):
        val_str = '-' + val_str[1:-1]
    try: return float(val_str)
    except: return 0.0

def limpiar_texto_celda(serie):
    return (
        serie.fillna("")
        .astype(str)
        .str.replace('\xa0', ' ', regex=False)
        .str.strip()
        .replace({'nan': '', 'NaN': '', 'None': '', 'NONE': '', 'null': ''})
    )

def tiene_x(serie):
    """Detecta la marca de incumplimiento en ADPRO ('☓' \u2613) además de 'X', 'x', '×', '✗', '✘'."""
    s = limpiar_texto_celda(serie).str.upper()
    marcas_x = ('☓', 'X', '×', '✗', '✘', '✕', '✖')
    return s.apply(lambda v: any(m in v for m in marcas_x))

def div_segura(valor, cantidad):
    return np.where(cantidad != 0, valor / cantidad, 0.0)

def colorear_por_item(df_vista, col_item_name='Ítem'):
    paleta = [
        '#E8F8F5', '#FEF9E7', '#F4ECF7', '#EBF5FB', '#FDEDEC',
        '#EAFAF1', '#FEF5E7', '#F2F4F4', '#E8DAEF', '#D6EAF8',
        '#D1F2EB', '#FCF3CF', '#FADBD8', '#D5F5E3', '#FDEBD0'
    ]
    unicos = df_vista[col_item_name].dropna().unique()
    mapa_colores = {item: paleta[i % len(paleta)] for i, item in enumerate(unicos)}
    
    def estilo_celda(val):
        color = mapa_colores.get(val, '#FFFFFF')
        return f'background-color: {color}; color: #002856; font-weight: bold;'
    
    return df_vista.style.map(estilo_celda, subset=[col_item_name])

def extraer_ajuste_causas(file_causas):
    df_c, _, _ = leer_archivo_excel_o_html(file_causas)
    df_c.columns = [str(c) for c in df_c.columns]

    meses_es = {'Enero': 1, 'Febrero': 2, 'Marzo': 3, 'Abril': 4, 'Mayo': 5, 'Junio': 6, 
                'Julio': 7, 'Agosto': 8, 'Septiembre': 9, 'Octubre': 10, 'Noviembre': 11, 'Diciembre': 12}
    date_cols = {}
    for col in df_c.columns:
        match = re.search(r'([A-Za-z]+)-(\d{2,4})', col)
        if match:
            mes_str = match.group(1).capitalize()
            year_str = match.group(2)
            if mes_str in meses_es:
                year = int(year_str)
                if year < 100: year += 2000
                date_cols[col] = datetime(year, meses_es[mes_str], 1)
                
    if not date_cols: return 0.0, "Sin fechas detectadas"
        
    hoy = datetime.now()
    most_recent_col = min(date_cols, key=lambda k: abs((date_cols[k] - hoy).days))
    
    col_desc_c = df_c.columns[0]
    base_row = df_c[df_c[col_desc_c].astype(str).str.upper().str.contains("BASE PPTO", na=False)]
    
    total_ajuste = 0.0
    if not base_row.empty:
        for val in base_row[most_recent_col]:
            try:
                val_clean = str(val).replace(',', '').replace('$', '').replace('*', '').strip()
                if val_clean:
                    total_ajuste += float(val_clean)
            except:
                pass
        return total_ajuste, most_recent_col
        
    return 0.0, most_recent_col

if uploaded_file is not None:
    try:
        # CÁLCULOS CAUSAS
        ajuste_ppto = 0.0
        info_col_causas = ""
        if uploaded_causas is not None:
            try:
                ajuste_ppto, info_col_causas = extraer_ajuste_causas(uploaded_causas)
            except Exception as e:
                st.sidebar.warning(f"Error leyendo Causas: {e}")
                
        # CÁLCULOS SUCURSALES (Contrato eléctrico control: 51390192)
        val_concretos_suc = 0.0
        val_concretos_ctrl = 0.0
        val_electrica_suc = 0.0
        val_electrica_ctrl = 0.0
        
        if uploaded_sucursales:
            for f in uploaded_sucursales:
                try:
                    f.seek(0)
                    content = f.getvalue()
                    texto_busqueda = content.decode('utf-8', errors='ignore').upper()
                    f.seek(0)
                    try:
                        dfs_s = pd.read_html(io.StringIO(content.decode('utf-8', errors='ignore')))
                        df_suc = dfs_s[0]
                    except Exception:
                        df_suc = pd.read_excel(io.BytesIO(content))
                        texto_busqueda = " ".join(df_suc.head(20).astype(str).values.flatten()).upper()
                    
                    totales_row = df_suc[df_suc.iloc[:, 0].astype(str).str.contains('Totales', case=False, na=False)]
                    
                    if not totales_row.empty:
                        total_val = limpiar_numero(totales_row.iloc[-1, 6])
                        
                        if '51390140' in texto_busqueda: val_concretos_ctrl = total_val
                        elif '53740007' in texto_busqueda: val_concretos_suc = total_val
                        elif '51390192' in texto_busqueda: val_electrica_ctrl = total_val
                        elif '53660006' in texto_busqueda: val_electrica_suc = total_val
                except Exception as e:
                    st.sidebar.warning(f"Error leyendo archivo de sucursal {f.name}: {e}")
                    
        dif_concretos = val_concretos_ctrl + val_concretos_suc
        dif_electrica = val_electrica_ctrl + val_electrica_suc

        # CÁLCULOS ARCHIVO PRINCIPAL
        df, es_html_main, proy_detectado = leer_archivo_excel_o_html(uploaded_file)

        nombre_proyecto = proy_detectado or "PROYECTO EN AUDITORÍA"
        if nombre_proyecto == "PROYECTO EN AUDITORÍA":
            for c in df.columns:
                if "-" in str(c) and len(str(c)) > 10 and "UNNAMED" not in str(c).upper():
                    nombre_proyecto = str(c)
                    break

        st.markdown(f"""
        <div class="header-corporativo">
            <h1>AUDITORÍA DE COSTOS</h1>
            <p>📁 {nombre_proyecto}</p>
        </div>
        """, unsafe_allow_html=True)

        df.columns = [str(c).upper().strip() for c in df.columns]
        
        def encontrar_col(palabras):
            for c in df.columns:
                if all(p in c for p in palabras): return c
            return None

        col_desc = encontrar_col(['DESCRIP']) or df.columns[0]
        col_item = encontrar_col(['ITEM']) or encontrar_col(['ÍTEM'])
        col_tipo = encontrar_col(['TIPO'])
        col_cod = encontrar_col(['CODIGO']) or encontrar_col(['CÓDIGO'])
        col_um = encontrar_col(['UM']) or encontrar_col(['U.M'])
        col_norma1 = encontrar_col(['NORMA1']) or encontrar_col(['NORMA 1']) or encontrar_col(['CONSU<PRO']) or encontrar_col(['CONSU>PRO'])
        col_norma2 = encontrar_col(['NORMA2']) or encontrar_col(['NORMA 2']) or encontrar_col(['ASEG<PRO']) or encontrar_col(['ASEG>PRO'])

        c_pres_v = encontrar_col(['PRESUPUESTO', 'VALOR']) or encontrar_col(['PRESUP', 'VALOR'])
        c_proy_c = encontrar_col(['PROYECTADO', 'CANT']) or encontrar_col(['PROY', 'CANT'])
        c_proy_v = encontrar_col(['PROYECTADO', 'VALOR']) or encontrar_col(['PROY', 'VALOR'])
        c_cont_c = encontrar_col(['CONTRATADO', 'CANT']) or encontrar_col(['CONTRATO', 'CANT'])
        c_cont_v = encontrar_col(['CONTRATADO', 'VALOR']) or encontrar_col(['CONTRATO', 'VALOR'])
        c_comp_c = encontrar_col(['COMPRADO', 'CANT']) or encontrar_col(['COMPRA', 'CANT'])
        c_comp_v = encontrar_col(['COMPRADO', 'VALOR']) or encontrar_col(['COMPRA', 'VALOR'])
        c_aseg_v = encontrar_col(['ASEGURADO', 'VALOR']) or encontrar_col(['ASEG', 'VALOR'])
        c_cons_c = encontrar_col(['CONSUMIDO', 'CANT']) or encontrar_col(['CONS', 'CANT'])
        c_cons_v = encontrar_col(['CONSUMIDO', 'VALOR']) or encontrar_col(['CONS', 'VALOR'])

        cols_num_todas = [c for c in [c_pres_v, c_proy_c, c_proy_v, c_cont_c, c_cont_v, c_comp_c, c_comp_v, c_aseg_v, c_cons_c, c_cons_v] if c is not None]
        for c in cols_num_todas:
            df[c] = df[c].apply(limpiar_numero)

        cols_num = [c for c in [c_pres_v, c_proy_v, c_aseg_v, c_cons_v] if c is not None]

        df[col_desc] = limpiar_texto_celda(df[col_desc])
        fila_total = df[df[col_desc].str.upper().str.match(r'^\s*TOTAL(ES)?\s*$', na=False)]
        
        if not fila_total.empty:
            tot_pres = fila_total.iloc[-1][c_pres_v] if c_pres_v else 0
            tot_proy = fila_total.iloc[-1][c_proy_v] if c_proy_v else 0
            tot_aseg = fila_total.iloc[-1][c_aseg_v] if c_aseg_v else 0
            tot_cons = fila_total.iloc[-1][c_cons_v] if c_cons_v else 0
        else:
            tot_pres = df[c_pres_v].sum() if c_pres_v else 0
            tot_proy = df[c_proy_v].sum() if c_proy_v else 0
            tot_aseg = df[c_aseg_v].sum() if c_aseg_v else 0
            tot_cons = df[c_cons_v].sum() if c_cons_v else 0

        fila_cd = df[df[col_desc].str.upper() == "COSTOS DIRECTOS"]
        if fila_cd.empty:
            fila_cd = df[df[col_desc].str.upper().str.contains("COSTOS DIRECTOS", na=False)]
            
        if not fila_cd.empty and c_aseg_v:
            tot_aseg = limpiar_numero(fila_cd.iloc[0][c_aseg_v])

        tot_pres += ajuste_ppto
        por_consumir = tot_proy - tot_cons
        
        pct_cons = (tot_cons / tot_proy * 100) if tot_proy > 0 else 0
        pct_aseg = (tot_aseg / tot_proy * 100) if tot_proy > 0 else 0
        pct_por_consumir = (por_consumir / tot_proy * 100) if tot_proy > 0 else 0
        idx_proy = (tot_proy / tot_pres * 100) if tot_pres > 0 else 0

        val_imprevistos = 0.0
        val_reajustes = 0.0
        if c_proy_v:
            for idx, row in df.iterrows():
                desc_val = str(row[col_desc]).strip().upper()
                if desc_val.startswith("39."):
                    if "IMPREVISTOS DE OBRA" in desc_val:
                        val_imprevistos = limpiar_numero(row[c_proy_v])
                    elif "REAJUSTE DE OBRA" in desc_val or "REAJUSTES DE OBRA" in desc_val:
                        val_reajustes = limpiar_numero(row[c_proy_v])

        # ==========================================
        # RESERVAR ESPACIOS EN EL ORDEN CORRECTO
        # ==========================================
        banner_container = st.container()
        chart_historico_container = st.container()

        # ==========================================
        # PREPARACIÓN DE DATOS BASE PARA HOJA 1 Y HOJA 2
        # ==========================================
        patron_capitulos = r'^\s*\d{1,2}\s*[-]'
        es_capitulo = df[col_desc].str.contains(patron_capitulos, regex=True, na=False)
        es_fila_resumen = df[col_desc].str.upper().str.match(r'^\s*(TOTAL|TOTALES|SALDO ANTICIPOS|COSTOS DIRECTOS|COSTOS INDIRECTOS|TE-)', na=False)
        
        df_capitulos = df[es_capitulo & ~es_fila_resumen].copy()
        if df_capitulos.empty:
            patron_capitulos_flexible = r'^\s*\d{1,2}\s+[A-Za-z]'
            es_capitulo = df[col_desc].str.contains(patron_capitulos_flexible, regex=True, na=False)
            df_capitulos = df[es_capitulo & ~es_fila_resumen].copy()

        df_items = df[(~es_capitulo) & (~es_fila_resumen) & (df[col_desc] != "")].copy()
        if c_pres_v and c_proy_v:
            df_items = df_items[(df_items[c_pres_v] > 0) | (df_items[c_proy_v] > 0)]

        for c in cols_num:
            if not df_capitulos.empty: df_capitulos[c] = df_capitulos[c] / 1000.0
            if not df_items.empty: df_items[c] = df_items[c] / 1000.0

        # ==========================================
        # JERARQUÍA ÍTEM -> INSUMO Y PROPAGACIÓN DE NORMA1 / NORMA2
        # ==========================================
        df_aud = df.copy()
        df_aud['_DESC_LIMPIA'] = limpiar_texto_celda(df_aud[col_desc])
        df_aud['_TIPO_LIMPIO'] = limpiar_texto_celda(df_aud[col_tipo]) if col_tipo else pd.Series("", index=df_aud.index)
        df_aud['_COD_LIMPIO'] = limpiar_texto_celda(df_aud[col_cod]) if col_cod else pd.Series("", index=df_aud.index)
        df_aud['_UM_LIMPIA'] = limpiar_texto_celda(df_aud[col_um]) if col_um else pd.Series("", index=df_aud.index)

        # Identificar filas de Capítulo/Resumen vs filas de Ítem padre vs filas de Insumo
        es_cap_o_res = df_aud['_DESC_LIMPIA'].str.match(r'^(\d{1,2}\s*[-]|TE-|COSTOS\s|TOTAL|SALDO\s+ANTICIPOS)', case=False, na=False)
        # En HTML con colspan (ej. 'Totales', 'Saldo Anticipos'), Tipo repite la misma cadena larga de Descripción
        es_colspan_resumen = (df_aud['_TIPO_LIMPIO'] != "") & (df_aud['_TIPO_LIMPIO'] == df_aud['_DESC_LIMPIA'])
        es_cap_o_res = es_cap_o_res | es_colspan_resumen

        es_encabezado_item = (~es_cap_o_res) & (df_aud['_TIPO_LIMPIO'] == "") & (df_aud['_COD_LIMPIO'] == "") & (df_aud['_DESC_LIMPIA'] != "")
        es_insumo_real = (~es_cap_o_res) & (~es_encabezado_item) & ((df_aud['_TIPO_LIMPIO'] != "") | (df_aud['_COD_LIMPIO'] != ""))

        # Propagar nombre del Ítem padre y sus marcas Norma1 / Norma2 hacia sus insumos hijos
        if col_item:
            s_item = limpiar_texto_celda(df_aud[col_item]).replace('', np.nan)
            df_aud['_ITEM_BASE'] = s_item.ffill().fillna("")
        else:
            s_item = pd.Series(np.nan, index=df_aud.index, dtype=object)
            s_item[es_cap_o_res] = ""
            s_item[es_encabezado_item] = df_aud.loc[es_encabezado_item, '_DESC_LIMPIA']
            df_aud['_ITEM_BASE'] = s_item.ffill().fillna("")

        if col_norma1:
            s_n1 = pd.Series(np.nan, index=df_aud.index, dtype=object)
            s_n1[es_cap_o_res] = ""
            s_n1[es_encabezado_item] = limpiar_texto_celda(df_aud.loc[es_encabezado_item, col_norma1])
            df_aud['_NORMA1_PADRE'] = s_n1.ffill().fillna("")
        else:
            df_aud['_NORMA1_PADRE'] = ""

        if col_norma2:
            s_n2 = pd.Series(np.nan, index=df_aud.index, dtype=object)
            s_n2[es_cap_o_res] = ""
            s_n2[es_encabezado_item] = limpiar_texto_celda(df_aud.loc[es_encabezado_item, col_norma2])
            df_aud['_NORMA2_PADRE'] = s_n2.ffill().fillna("")
        else:
            df_aud['_NORMA2_PADRE'] = ""

        df_insumos_aud = df_aud[es_insumo_real].copy()

        # Almacén persistente de ediciones por proyecto en memoria
        if "saved_tables" not in st.session_state:
            st.session_state.saved_tables = {}
        if nombre_proyecto not in st.session_state.saved_tables:
            st.session_state.saved_tables[nombre_proyecto] = {}

        def obtener_o_inicializar_tabla(table_key, df_base):
            store = st.session_state.saved_tables[nombre_proyecto]
            if table_key not in store or len(store[table_key]) != len(df_base):
                store[table_key] = df_base.reset_index(drop=True).copy()
            return store[table_key]

        def generar_tablas(df_datos, key_prefix):
            if c_pres_v and c_proy_v:
                df_datos['VAR_PPTO_%'] = np.where(df_datos[c_pres_v] > 0, ((df_datos[c_proy_v] - df_datos[c_pres_v]) / df_datos[c_pres_v]) * 100, 0.0)
            else: df_datos['VAR_PPTO_%'] = 0.0

            if c_proy_v and c_aseg_v:
                df_datos['VAR_ASEG_%'] = np.where(df_datos[c_proy_v] > 0, ((df_datos[c_aseg_v] - df_datos[c_proy_v]) / df_datos[c_proy_v]) * 100, 0.0)
            else: df_datos['VAR_ASEG_%'] = 0.0

            altura_dinamica = max((len(df_datos) * 38) + 45, 150) 

            st.markdown('<div class="titulo-tabla">1. PROYECTADO VS PRESUPUESTADO</div>', unsafe_allow_html=True)
            if c_pres_v and c_proy_v and not df_datos.empty:
                df_t1_base = df_datos[[col_desc, c_pres_v, c_proy_v, 'VAR_PPTO_%']].copy()
                df_t1_base.columns = ['Descripción', 'Presupuestado', 'Proyectado', 'Diferencia (%)']
                df_t1_base['Observaciones'] = ""
                df_t1_guardada = obtener_o_inicializar_tabla(f"{key_prefix}_1", df_t1_base)
                df_t1_edit = st.data_editor(
                    df_t1_guardada,
                    disabled=['Descripción', 'Presupuestado', 'Proyectado', 'Diferencia (%)'],
                    column_config={
                        "Presupuestado": st.column_config.NumberColumn(format="$ %,.0f"),
                        "Proyectado": st.column_config.NumberColumn(format="$ %,.0f"),
                        "Diferencia (%)": st.column_config.NumberColumn(format="%.1f %%"),
                        "Observaciones": st.column_config.TextColumn(width="large")
                    },
                    use_container_width=True,
                    hide_index=True,
                    height=altura_dinamica,
                    key=f"editor_{nombre_proyecto}_{key_prefix}_1"
                )
                st.session_state.saved_tables[nombre_proyecto][f"{key_prefix}_1"] = df_t1_edit

            st.markdown('<br>', unsafe_allow_html=True) 
            st.markdown('<div class="titulo-tabla">2. ASEGURADO VS PROYECTADO</div>', unsafe_allow_html=True)
            if c_proy_v and c_aseg_v and not df_datos.empty:
                df_t2_base = df_datos[[col_desc, c_proy_v, c_aseg_v, 'VAR_ASEG_%']].copy()
                df_t2_base.columns = ['Descripción', 'Proyectado', 'Asegurado', 'Diferencia (%)']
                df_t2_base['Observaciones'] = ""
                df_t2_guardada = obtener_o_inicializar_tabla(f"{key_prefix}_2", df_t2_base)
                df_t2_edit = st.data_editor(
                    df_t2_guardada,
                    disabled=['Descripción', 'Proyectado', 'Asegurado', 'Diferencia (%)'],
                    column_config={
                        "Proyectado": st.column_config.NumberColumn(format="$ %,.0f"),
                        "Asegurado": st.column_config.NumberColumn(format="$ %,.0f"),
                        "Diferencia (%)": st.column_config.NumberColumn(format="%.1f %%"),
                        "Observaciones": st.column_config.TextColumn(width="large")
                    },
                    use_container_width=True,
                    hide_index=True,
                    height=altura_dinamica,
                    key=f"editor_{nombre_proyecto}_{key_prefix}_2"
                )
                st.session_state.saved_tables[nombre_proyecto][f"{key_prefix}_2"] = df_t2_edit

        # ==========================================
        # INTERFAZ DE PESTAÑAS (8 HOJAS)
        # ==========================================
        (tab_capitulos, tab_items, tab_prog, tab_hist,
         tab_cons_proy, tab_aseg_proy, tab_vru_menor, tab_vru_mayor) = st.tabs([
            "📑 Hoja 1: Capítulos",
            "🗂️ Hoja 2: Ítems",
            "🗓️ Hoja 3: Programación",
            "📈 Hoja 4: Histórico",
            "🔴 CONSUMO>PROYEC ITEMS",
            "🟠 ASEGURADO>PROYEC ITEMS",
            "🔽 VR.U CONTRATADO <",
            "🔼 VR.U CONTRATADO >"
        ])

        with tab_prog:
            st.markdown('<div class="subtitulo">🗓️ % Programa Vs % Consumido</div>', unsafe_allow_html=True)
            st.info("Digita las fechas y porcentajes. Se actualizarán inmediatamente en el banner superior.")
            
            c1, c2, c3 = st.columns(3)
            val_f_inicio = c1.date_input("Fecha inicio", value=None)
            val_f_fin = c2.date_input("Fecha fin", value=None)
            val_f_auditoria = c3.date_input("Fecha de auditoría", value=datetime.today())

            meses_tot = 0.0
            meses_ejec = 0.0
            meses_falt = 0.0
            
            if val_f_inicio and val_f_fin:
                meses_tot = (val_f_fin - val_f_inicio).days / 30.0
            if val_f_inicio and val_f_auditoria:
                meses_ejec = (val_f_auditoria - val_f_inicio).days / 30.0
            meses_falt = meses_tot - meses_ejec

            st.session_state['meses_falt'] = meses_falt

            st.markdown(f"""
            <div style="background-color: #E2EFD9; padding: 15px; border-radius: 5px; text-align: center; color: black; font-weight: bold; margin-bottom: 20px;">
                Meses de ejecución total: <span style="color: #257A72; font-size: 1.2rem;">{meses_tot:.1f}</span> &nbsp; | &nbsp; 
                Meses ejecutados: <span style="color: #257A72; font-size: 1.2rem;">{meses_ejec:.1f}</span> &nbsp; | &nbsp; 
                Meses por ejecutar: <span style="color: #257A72; font-size: 1.2rem;">{meses_falt:.1f}</span>
            </div>
            """, unsafe_allow_html=True)

            c4, c5, c6 = st.columns(3)
            st.session_state['val_av_real'] = c4.number_input("% avance real", value=0.0, step=0.1, format="%.1f")
            st.session_state['val_av_prog'] = c5.number_input("% avance programado", value=0.0, step=0.1, format="%.1f")
            st.session_state['val_dias_atr'] = c6.number_input("Días de atraso", value=0, step=1)

        with tab_hist:
            st.markdown('<div class="subtitulo">📝 Digitación del Histórico de Proyecciones</div>', unsafe_allow_html=True)
            st.info("Sube el archivo de Excel con el histórico o digítalo manualmente en la tabla.")
            
            uploaded_hist = st.file_uploader("📥 Subir archivo de Histórico (Opcional)", type=['xls', 'xlsx', 'csv'], key='hist_uploader')
            
            if 'hist_data' not in st.session_state or st.session_state.get('hist_project') != nombre_proyecto:
                if '5183' in str(nombre_proyecto) and 'VIDA PARK' in str(nombre_proyecto).upper():
                    datos_por_defecto = pd.DataFrame({
                        "Auditoría": ["Valor Ppto", "Aud Ago-25", "Aud Nov-25", "Aud Mar-26", "Aud Jun-26"],
                        "Valor PPTO +Adicionales": [38412924281.0, 40037800036.0, 40105673096.0, 44831742490.0, 43792412209.0],
                        "Valor proyección": [38412924281.0, 40140547915.0, 40047627996.0, 44685998777.0, 43452442156.0]
                    })
                else:
                    datos_por_defecto = pd.DataFrame({
                        "Auditoría": ["Valor Ppto"],
                        "Valor PPTO +Adicionales": [float(tot_pres)],
                        "Valor proyección": [float(tot_proy)]
                    })
                st.session_state.hist_data = datos_por_defecto
                st.session_state.hist_project = nombre_proyecto

            if uploaded_hist is not None and st.session_state.get('last_uploaded_hist') != uploaded_hist.name:
                try:
                    if uploaded_hist.name.endswith('csv'):
                        df_up = pd.read_csv(uploaded_hist)
                    else:
                        df_up, _, _ = leer_archivo_excel_o_html(uploaded_hist)
                    
                    cols_needed = ["Auditoría", "Valor PPTO +Adicionales", "Valor proyección"]
                    if all(c in df_up.columns for c in cols_needed):
                        st.session_state.hist_data = df_up[cols_needed].copy()
                        st.session_state.last_uploaded_hist = uploaded_hist.name
                        st.rerun()
                    else:
                        st.warning("El archivo no contiene las columnas requeridas.")
                except Exception as e:
                    st.error(f"Error procesando archivo histórico: {e}")

            hist_editado = st.data_editor(
                st.session_state.hist_data,
                num_rows="dynamic",
                column_config={
                    "Auditoría": st.column_config.TextColumn(required=True),
                    "Valor PPTO +Adicionales": st.column_config.NumberColumn(step=1),
                    "Valor proyección": st.column_config.NumberColumn(step=1)
                },
                use_container_width=True,
                key="hist_editor_table"
            )
            
            st.session_state.hist_data = hist_editado
            
            df_mostrar = hist_editado.copy()
            df_mostrar['Diferencia ($)'] = df_mostrar['Valor proyección'].diff().fillna(0)
            df_mostrar['%'] = (df_mostrar['Diferencia ($)'] / df_mostrar['Valor proyección'].shift(1)).fillna(0) * 100
            
            st.markdown("**Vista Previa Numérica (Calculada Automáticamente):**")
            st.dataframe(
                df_mostrar,
                column_config={
                    "Valor PPTO +Adicionales": st.column_config.NumberColumn(format="$ %,.0f"),
                    "Valor proyección": st.column_config.NumberColumn(format="$ %,.0f"),
                    "Diferencia ($)": st.column_config.NumberColumn(format="$ %,.0f"),
                    "%": st.column_config.NumberColumn(format="%.1f %%")
                },
                use_container_width=True, hide_index=True
            )

        with tab_capitulos:
            st.markdown('<div class="subtitulo">📊 COMPARATIVA GERENCIAL (Capítulos)</div>', unsafe_allow_html=True)
            todos_los_capitulos = df_capitulos[col_desc].dropna().unique().tolist() if not df_capitulos.empty else []
            modo_filtro = st.radio("Configuración de Visualización:", ["Mostrar Todos los Capítulos", "Seleccionar Manualmente"], horizontal=True)
            
            if modo_filtro == "Mostrar Todos los Capítulos":
                capitulos_seleccionados = todos_los_capitulos
            else:
                capitulos_seleccionados = st.multiselect("🔍 Selecciona los Capítulos que deseas analizar:", options=todos_los_capitulos, default=[])

            cols_grafica = []
            nombres_grafica = []
            if c_pres_v: cols_grafica.append(c_pres_v); nombres_grafica.append("Presupuestado")
            if c_proy_v: cols_grafica.append(c_proy_v); nombres_grafica.append("Proyectado")
            if c_aseg_v: cols_grafica.append(c_aseg_v); nombres_grafica.append("Asegurado")
            
            if cols_grafica and not df_capitulos.empty and capitulos_seleccionados:
                df_grafica = df_capitulos.set_index(col_desc)[cols_grafica].copy()
                df_grafica.columns = nombres_grafica
                df_grafica.index.name = "Capítulo" 
                
                df_grafica_filtrada = df_grafica[df_grafica.index.isin(capitulos_seleccionados)].reset_index()
                df_fin_melt = df_grafica_filtrada.melt(id_vars="Capítulo", var_name="Métrica", value_name="Valor")
                colores_coninsa = ["#002856", "#8CC63F", "#FFC112"][:len(cols_grafica)]
                
                st.markdown("**Cifras Financieras (En Miles)**")
                chart_fin = alt.Chart(df_fin_melt).mark_bar().encode(
                    x=alt.X('Capítulo:N', title="", axis=alt.Axis(labelAngle=-45)),
                    xOffset='Métrica:N', 
                    y=alt.Y('Valor:Q', title="Valor ($ Miles)", axis=alt.Axis(format="$,.0f")),
                    color=alt.Color('Métrica:N', scale=alt.Scale(domain=nombres_grafica, range=colores_coninsa), legend=alt.Legend(title="Métrica", orient="top")),
                    tooltip=['Capítulo', 'Métrica', alt.Tooltip('Valor:Q', title='Miles', format="$,.0f")]
                )
                st.altair_chart(chart_fin, use_container_width=True)

            cols_porcentajes = []
            nombres_pct = []
            if c_proy_v and c_aseg_v:
                df_capitulos['% Aseg vs Proy'] = np.where(df_capitulos[c_proy_v] > 0, df_capitulos[c_aseg_v] / df_capitulos[c_proy_v], 0.0)
                cols_porcentajes.append('% Aseg vs Proy')
                nombres_pct.append("Asegurado / Proyectado")
                
            if c_cons_v and c_proy_v:
                df_capitulos['% Cons vs Proy'] = np.where(df_capitulos[c_proy_v] > 0, df_capitulos[c_cons_v] / df_capitulos[c_proy_v], 0.0)
                cols_porcentajes.append('% Cons vs Proy')
                nombres_pct.append("Consumido / Proyectado")
                
            if cols_porcentajes and not df_capitulos.empty and capitulos_seleccionados:
                df_grafica_pct = df_capitulos.set_index(col_desc)[cols_porcentajes].copy()
                df_grafica_pct.columns = nombres_pct
                df_grafica_pct.index.name = "Capítulo"
                
                df_grafica_pct_filtrada = df_grafica_pct[df_grafica_pct.index.isin(capitulos_seleccionados)].reset_index()
                df_pct_melt = df_grafica_pct_filtrada.melt(id_vars="Capítulo", var_name="Métrica", value_name="Porcentaje")
                df_pct_melt['Posicion_Texto'] = df_pct_melt['Porcentaje'] / 2
                
                colores_pct = ["#E74C3C", "#3498DB"][:len(cols_porcentajes)]
                
                st.markdown("**Índices de Ejecución (%)**")
                base_pct = alt.Chart(df_pct_melt).encode(
                    x=alt.X('Capítulo:N', title="", axis=alt.Axis(labelAngle=-45)),
                    xOffset='Métrica:N', 
                    color=alt.Color('Métrica:N', scale=alt.Scale(domain=nombres_pct, range=colores_pct), legend=alt.Legend(title="Indicador", orient="top")),
                    tooltip=['Capítulo', 'Métrica', alt.Tooltip('Porcentaje:Q', format=".1%")]
                )
                bar_pct = base_pct.mark_bar().encode(y=alt.Y('Porcentaje:Q', title="Porcentaje (%)", axis=alt.Axis(format=".0%")))
                text_pct = base_pct.mark_text(align='center', baseline='middle', color='white', fontWeight='bold', fontSize=11).encode(
                    y=alt.Y('Posicion_Texto:Q'), text=alt.Text('Porcentaje:Q', format=".1%")
                )
                chart_pct = (bar_pct + text_pct).configure_view(strokeWidth=0)
                st.altair_chart(chart_pct, use_container_width=True)
                
            elif not capitulos_seleccionados:
                st.info("👈 Selecciona al menos un capítulo en el filtro para ver las gráficas.")
            
            st.markdown('<div class="subtitulo">📋 TABLAS DE CONTROL - Nivel Capítulo</div>', unsafe_allow_html=True)
            generar_tablas(df_capitulos, "capitulos")

        with tab_items:
            st.markdown('<div class="subtitulo">🔍 DESGLOSE DETALLADO - Nivel Ítem</div>', unsafe_allow_html=True)
            if df_items.empty:
                st.info("No se detectaron ítems desglosados en el archivo Excel.")
            else:
                generar_tablas(df_items, "items")

        # ==========================================
        # HOJA 5: CONSUMO > PROYEC ITEMS
        # ==========================================
        with tab_cons_proy:
            st.markdown('<div class="subtitulo">🔴 CONSUMO > PROYEC ITEMS</div>', unsafe_allow_html=True)
            if not col_norma1:
                st.warning("No se encontró la columna 'Norma1' en el archivo principal.")
            else:
                df_c5 = df_insumos_aud.copy()
                # Reconoce '☓' en el Ítem padre heredado o directamente en la fila del insumo
                mask_n1 = tiene_x(df_c5['_NORMA1_PADRE']) | tiene_x(df_c5[col_norma1])
                mask_cant = ~df_c5[c_proy_c].isin([0, 1]) if c_proy_c else True
                df_c5 = df_c5[mask_n1 & mask_cant].copy()

                if df_c5.empty:
                    st.info("No se encontraron insumos con 'X' en Norma1 y Proyectado Cantidad diferente de 0 o 1.")
                else:
                    st.caption("💡 Puedes escribir en **Observaciones** y editar o borrar (`Supr`) celdas en **Valor ajuste por precio unitario** que no apliquen.")
                    proy_c = df_c5[c_proy_c] if c_proy_c else 0.0
                    proy_v = df_c5[c_proy_v] if c_proy_v else 0.0
                    cont_c = df_c5[c_cont_c] if c_cont_c else 0.0
                    cont_v = df_c5[c_cont_v] if c_cont_v else 0.0
                    comp_c = df_c5[c_comp_c] if c_comp_c else 0.0
                    comp_v = df_c5[c_comp_v] if c_comp_v else 0.0
                    cons_c = df_c5[c_cons_c] if c_cons_c else 0.0
                    cons_v = df_c5[c_cons_v] if c_cons_v else 0.0

                    df_res5_base = pd.DataFrame({
                        'Ítem': df_c5['_ITEM_BASE'],
                        'Descripción': df_c5['_DESC_LIMPIA'],
                        'Tipo': df_c5['_TIPO_LIMPIO'],
                        'Código': df_c5['_COD_LIMPIO'],
                        'UM': df_c5['_UM_LIMPIA'],
                        'Proy. Cant': proy_c,
                        'Proy. Vr. Unitario': div_segura(proy_v, proy_c),
                        'Proy. Valor': proy_v,
                        'Cont. Cant': cont_c,
                        'Cont. Vr. Unitario': div_segura(cont_v, cont_c),
                        'Cont. Valor': cont_v,
                        'Comp. Cant': comp_c,
                        'Comp. Vr. Unitario': div_segura(comp_v, comp_c),
                        'Comp. Valor': comp_v,
                        'Cons. Cant': cons_c,
                        'Cons. Vr. Unitario': div_segura(cons_v, cons_c),
                        'Cons. Valor': cons_v,
                        'Vr.Proyectado - Consumido': proy_v - cons_v,
                        'Valor ajuste por precio unitario': (cons_v - proy_v).astype(float),
                        'Observaciones': ""
                    }).reset_index(drop=True)

                    df_res5_guardada = obtener_o_inicializar_tabla("tab_cons_proy", df_res5_base)
                    cols_bloqueadas_5 = [c for c in df_res5_guardada.columns if c not in ['Valor ajuste por precio unitario', 'Observaciones']]

                    # Nota: en columnas editables numéricas se omite el prefijo '$' para evitar el bug validateInput de Streamlit al borrar celdas
                    cfg_5 = {
                        'Ítem': st.column_config.TextColumn(width="medium"),
                        'Descripción': st.column_config.TextColumn(width="large"),
                        'Tipo': st.column_config.TextColumn(width="small"),
                        'Código': st.column_config.TextColumn(width="small"),
                        'UM': st.column_config.TextColumn(width="small"),
                        'Proy. Cant': st.column_config.NumberColumn(format="%.2f"),
                        'Proy. Vr. Unitario': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Proy. Valor': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Cont. Cant': st.column_config.NumberColumn(format="%.2f"),
                        'Cont. Vr. Unitario': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Cont. Valor': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Comp. Cant': st.column_config.NumberColumn(format="%.2f"),
                        'Comp. Vr. Unitario': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Comp. Valor': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Cons. Cant': st.column_config.NumberColumn(format="%.2f"),
                        'Cons. Vr. Unitario': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Cons. Valor': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Vr.Proyectado - Consumido': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Valor ajuste por precio unitario': st.column_config.NumberColumn("Valor ajuste PU ($)", required=False, step=1.0),
                        'Observaciones': st.column_config.TextColumn(width="large")
                    }

                    df_res5_edit = st.data_editor(
                        colorear_por_item(df_res5_guardada),
                        disabled=cols_bloqueadas_5,
                        column_config=cfg_5,
                        use_container_width=True,
                        hide_index=True,
                        height=520,
                        key=f"editor_{nombre_proyecto}_cons_proy"
                    )
                    st.session_state.saved_tables[nombre_proyecto]["tab_cons_proy"] = df_res5_edit
                    tot_aj5 = pd.to_numeric(df_res5_edit['Valor ajuste por precio unitario'], errors='coerce').fillna(0).sum()
                    st.markdown(f"<div style='background-color:#E2EFD9; padding:10px 15px; border-radius:6px; font-weight:bold; color:#002856; text-align:right;'>Total Valor Ajuste por Precio Unitario (Aplicable): <span style='font-size:1.15rem;'>$ {tot_aj5:,.0f}</span></div>", unsafe_allow_html=True)

        # ==========================================
        # HOJA 6: ASEGURADO > PROYEC ITEMS
        # ==========================================
        with tab_aseg_proy:
            st.markdown('<div class="subtitulo">🟠 ASEGURADO > PROYEC ITEMS</div>', unsafe_allow_html=True)
            if not col_norma2:
                st.warning("No se encontró la columna 'Norma2' en el archivo principal.")
            else:
                df_c6 = df_insumos_aud.copy()
                mask_n2 = tiene_x(df_c6['_NORMA2_PADRE']) | tiene_x(df_c6[col_norma2])
                mask_cont_gt = (df_c6[c_cont_v] > df_c6[c_proy_v]) if (c_cont_v and c_proy_v) else True
                df_c6 = df_c6[mask_n2 & mask_cont_gt].copy()

                if df_c6.empty:
                    st.info("No se encontraron insumos con 'X' en Norma2 y Contratado Valor > Proyectado Valor.")
                else:
                    st.caption("💡 Puedes escribir en **Observaciones** y editar o borrar (`Supr`) celdas en **Valor ajuste por precio unitario** que no apliquen.")
                    proy_c = df_c6[c_proy_c] if c_proy_c else 0.0
                    proy_v = df_c6[c_proy_v] if c_proy_v else 0.0
                    cont_c = df_c6[c_cont_c] if c_cont_c else 0.0
                    cont_v = df_c6[c_cont_v] if c_cont_v else 0.0
                    cons_c = df_c6[c_cons_c] if c_cons_c else 0.0
                    cons_v = df_c6[c_cons_v] if c_cons_v else 0.0

                    df_res6_base = pd.DataFrame({
                        'Ítem': df_c6['_ITEM_BASE'],
                        'Descripción': df_c6['_DESC_LIMPIA'],
                        'Tipo': df_c6['_TIPO_LIMPIO'],
                        'Código': df_c6['_COD_LIMPIO'],
                        'UM': df_c6['_UM_LIMPIA'],
                        'Proy. Cant': proy_c,
                        'Proy. Vr. Unitario': div_segura(proy_v, proy_c),
                        'Proy. Valor': proy_v,
                        'Cont. Cant': cont_c,
                        'Cont. Vr. Unitario': div_segura(cont_v, cont_c),
                        'Cont. Valor': cont_v,
                        'Cons. Cant': cons_c,
                        'Cons. Vr. Unitario': div_segura(cons_v, cons_c),
                        'Cons. Valor': cons_v,
                        'Vr.Proyectado - Contratado': proy_v - cont_v,
                        'Valor ajuste por precio unitario': (cont_v - proy_v).astype(float),
                        'Observaciones': ""
                    }).reset_index(drop=True)

                    df_res6_guardada = obtener_o_inicializar_tabla("tab_aseg_proy", df_res6_base)
                    cols_bloqueadas_6 = [c for c in df_res6_guardada.columns if c not in ['Valor ajuste por precio unitario', 'Observaciones']]

                    cfg_6 = {
                        'Ítem': st.column_config.TextColumn(width="medium"),
                        'Descripción': st.column_config.TextColumn(width="large"),
                        'Tipo': st.column_config.TextColumn(width="small"),
                        'Código': st.column_config.TextColumn(width="small"),
                        'UM': st.column_config.TextColumn(width="small"),
                        'Proy. Cant': st.column_config.NumberColumn(format="%.2f"),
                        'Proy. Vr. Unitario': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Proy. Valor': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Cont. Cant': st.column_config.NumberColumn(format="%.2f"),
                        'Cont. Vr. Unitario': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Cont. Valor': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Cons. Cant': st.column_config.NumberColumn(format="%.2f"),
                        'Cons. Vr. Unitario': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Cons. Valor': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Vr.Proyectado - Contratado': st.column_config.NumberColumn(format="$ %,.0f"),
                        'Valor ajuste por precio unitario': st.column_config.NumberColumn("Valor ajuste PU ($)", required=False, step=1.0),
                        'Observaciones': st.column_config.TextColumn(width="large")
                    }

                    df_res6_edit = st.data_editor(
                        colorear_por_item(df_res6_guardada),
                        disabled=cols_bloqueadas_6,
                        column_config=cfg_6,
                        use_container_width=True,
                        hide_index=True,
                        height=520,
                        key=f"editor_{nombre_proyecto}_aseg_proy"
                    )
                    st.session_state.saved_tables[nombre_proyecto]["tab_aseg_proy"] = df_res6_edit
                    tot_aj6 = pd.to_numeric(df_res6_edit['Valor ajuste por precio unitario'], errors='coerce').fillna(0).sum()
                    st.markdown(f"<div style='background-color:#E2EFD9; padding:10px 15px; border-radius:6px; font-weight:bold; color:#002856; text-align:right;'>Total Valor Ajuste por Precio Unitario (Aplicable): <span style='font-size:1.15rem;'>$ {tot_aj6:,.0f}</span></div>", unsafe_allow_html=True)

        # ==========================================
        # BASE COMÚN PARA HOJA 7 Y HOJA 8 (VR.U CONTRATADO < y >)
        # ==========================================
        def construir_tabla_vru(es_mayor=False):
            df_vru = df_insumos_aud.copy()
            if col_um:
                um_excluir = ['GLO', 'MES', 'U-DIA', 'U-MES']
                df_vru = df_vru[~df_vru['_UM_LIMPIA'].str.upper().isin(um_excluir)]
            
            prefijos_excluir = ('17.', '18.', '19.', '30.', '39.')
            df_vru = df_vru[~df_vru['_ITEM_BASE'].astype(str).str.strip().str.startswith(prefijos_excluir)]

            proy_c = df_vru[c_proy_c] if c_proy_c else pd.Series(0.0, index=df_vru.index)
            proy_v = df_vru[c_proy_v] if c_proy_v else pd.Series(0.0, index=df_vru.index)
            cont_c = df_vru[c_cont_c] if c_cont_c else pd.Series(0.0, index=df_vru.index)
            cont_v = df_vru[c_cont_v] if c_cont_v else pd.Series(0.0, index=df_vru.index)
            cons_c = df_vru[c_cons_c] if c_cons_c else pd.Series(0.0, index=df_vru.index)
            cons_v = df_vru[c_cons_v] if c_cons_v else pd.Series(0.0, index=df_vru.index)

            vru_proy = div_segura(proy_v, proy_c)
            vru_cont = div_segura(cont_v, cont_c)
            vru_cons = div_segura(cons_v, cons_c)

            cant_proy_x_vru_cont = proy_c * vru_cont
            val_ajuste_pu = (cant_proy_x_vru_cont - proy_v).astype(float)

            df_res = pd.DataFrame({
                'Ítem': df_vru['_ITEM_BASE'],
                'Descripción': df_vru['_DESC_LIMPIA'],
                'Tipo': df_vru['_TIPO_LIMPIO'],
                'Código': df_vru['_COD_LIMPIO'],
                'UM': df_vru['_UM_LIMPIA'],
                'Proy. Cant': proy_c,
                'Proy. Vr. Unitario': vru_proy,
                'Proy. Valor': proy_v,
                'Cont. Cant': cont_c,
                'Cont. Vr. Unitario': vru_cont,
                'Cont. Valor': cont_v,
                'Cons. Cant': cons_c,
                'Cons. Vr. Unitario': vru_cons,
                'Cons. Valor': cons_v,
                'Diferencia VR.PROY - VR.CONTRATADO': vru_proy - vru_cont,
                'Diferencia VR.PROY - VR.CONSUMIDO': vru_proy - vru_cons,
                'Cant proyección x Vr.unitario contratado': cant_proy_x_vru_cont,
                'Valor ajuste por precio unitario': val_ajuste_pu,
                'Observaciones': ""
            })

            df_res = df_res[(df_res['Proy. Valor'] != 0) & (df_res['Cont. Valor'] != 0) & (df_res['Proy. Cant'] != 0) & (df_res['Cont. Cant'] != 0)]

            if es_mayor:
                df_res = df_res[df_res['Valor ajuste por precio unitario'] >= 1000000]
            else:
                df_res = df_res[df_res['Valor ajuste por precio unitario'] <= -1000000]

            return df_res.reset_index(drop=True)

        cfg_vru = {
            'Ítem': st.column_config.TextColumn(width="medium"),
            'Descripción': st.column_config.TextColumn(width="large"),
            'Tipo': st.column_config.TextColumn(width="small"),
            'Código': st.column_config.TextColumn(width="small"),
            'UM': st.column_config.TextColumn(width="small"),
            'Proy. Cant': st.column_config.NumberColumn(format="%.2f"),
            'Proy. Vr. Unitario': st.column_config.NumberColumn(format="$ %,.0f"),
            'Proy. Valor': st.column_config.NumberColumn(format="$ %,.0f"),
            'Cont. Cant': st.column_config.NumberColumn(format="%.2f"),
            'Cont. Vr. Unitario': st.column_config.NumberColumn(format="$ %,.0f"),
            'Cont. Valor': st.column_config.NumberColumn(format="$ %,.0f"),
            'Cons. Cant': st.column_config.NumberColumn(format="%.2f"),
            'Cons. Vr. Unitario': st.column_config.NumberColumn(format="$ %,.0f"),
            'Cons. Valor': st.column_config.NumberColumn(format="$ %,.0f"),
            'Diferencia VR.PROY - VR.CONTRATADO': st.column_config.NumberColumn(format="$ %,.0f"),
            'Diferencia VR.PROY - VR.CONSUMIDO': st.column_config.NumberColumn(format="$ %,.0f"),
            'Cant proyección x Vr.unitario contratado': st.column_config.NumberColumn(format="$ %,.0f"),
            'Valor ajuste por precio unitario': st.column_config.NumberColumn("Valor ajuste PU ($)", required=False, step=1.0),
            'Observaciones': st.column_config.TextColumn(width="large")
        }

        with tab_vru_menor:
            st.markdown('<div class="subtitulo">🔽 VR.U CONTRATADO < (Ajuste <= -$1.000.000)</div>', unsafe_allow_html=True)
            df_res7_base = construir_tabla_vru(es_mayor=False)
            if df_res7_base.empty:
                st.info("No se encontraron insumos que cumplan los filtros para VR.U CONTRATADO <.")
            else:
                st.caption("💡 Puedes escribir en **Observaciones** y editar o borrar (`Supr`) celdas en **Valor ajuste por precio unitario** que no apliquen.")
                df_res7_guardada = obtener_o_inicializar_tabla("tab_vru_menor", df_res7_base)
                cols_bloqueadas_7 = [c for c in df_res7_guardada.columns if c not in ['Valor ajuste por precio unitario', 'Observaciones']]
                df_res7_edit = st.data_editor(
                    colorear_por_item(df_res7_guardada),
                    disabled=cols_bloqueadas_7,
                    column_config=cfg_vru,
                    use_container_width=True,
                    hide_index=True,
                    height=520,
                    key=f"editor_{nombre_proyecto}_vru_menor"
                )
                st.session_state.saved_tables[nombre_proyecto]["tab_vru_menor"] = df_res7_edit
                tot_aj7 = pd.to_numeric(df_res7_edit['Valor ajuste por precio unitario'], errors='coerce').fillna(0).sum()
                st.markdown(f"<div style='background-color:#E2EFD9; padding:10px 15px; border-radius:6px; font-weight:bold; color:#002856; text-align:right;'>Total Valor Ajuste por Precio Unitario (Aplicable): <span style='font-size:1.15rem;'>$ {tot_aj7:,.0f}</span></div>", unsafe_allow_html=True)

        with tab_vru_mayor:
            st.markdown('<div class="subtitulo">🔼 VR.U CONTRATADO > (Ajuste >= $1.000.000)</div>', unsafe_allow_html=True)
            df_res8_base = construir_tabla_vru(es_mayor=True)
            if df_res8_base.empty:
                st.info("No se encontraron insumos que cumplan los filtros para VR.U CONTRATADO >.")
            else:
                st.caption("💡 Puedes escribir en **Observaciones** y editar o borrar (`Supr`) celdas en **Valor ajuste por precio unitario** que no apliquen.")
                df_res8_guardada = obtener_o_inicializar_tabla("tab_vru_mayor", df_res8_base)
                cols_bloqueadas_8 = [c for c in df_res8_guardada.columns if c not in ['Valor ajuste por precio unitario', 'Observaciones']]
                df_res8_edit = st.data_editor(
                    colorear_por_item(df_res8_guardada),
                    disabled=cols_bloqueadas_8,
                    column_config=cfg_vru,
                    use_container_width=True,
                    hide_index=True,
                    height=520,
                    key=f"editor_{nombre_proyecto}_vru_mayor"
                )
                st.session_state.saved_tables[nombre_proyecto]["tab_vru_mayor"] = df_res8_edit
                tot_aj8 = pd.to_numeric(df_res8_edit['Valor ajuste por precio unitario'], errors='coerce').fillna(0).sum()
                st.markdown(f"<div style='background-color:#E2EFD9; padding:10px 15px; border-radius:6px; font-weight:bold; color:#002856; text-align:right;'>Total Valor Ajuste por Precio Unitario (Aplicable): <span style='font-size:1.15rem;'>$ {tot_aj8:,.0f}</span></div>", unsafe_allow_html=True)

        # ==========================================
        # LLENADO DEL BANNER
        # ==========================================
        with banner_container:
            html_banner = f"""<div style="display: flex; flex-wrap: wrap; width: 100%; gap: 12px; font-family: sans-serif; margin-bottom: 20px; overflow-x: auto;">
<div style="display: flex; flex: 2.8; min-width: 280px; background-color: #9DBB61; padding: 12px; border-radius: 8px; box-shadow: 2px 2px 5px rgba(0,0,0,0.1);">
<div style="flex: 1; text-align: center; border-right: 1px solid rgba(255,255,255,0.4); padding-right: 5px; display: flex; flex-direction: column; justify-content: center;">
<div style="color: black; font-weight: 800; font-size: 0.9rem; line-height: 1.2;">Vr. PPTO<br>+Adicionales</div>
<div style="color: white; font-weight: bold; font-size: 1.25rem; margin-top: 4px;">$ {(tot_pres/1000):,.0f}</div>
</div>
<div style="flex: 1; text-align: center; padding-left: 5px; display: flex; flex-direction: column; justify-content: center;">
<div style="color: black; font-weight: 800; font-size: 0.9rem; line-height: 1.2;"><br>Vr. Proyección</div>
<div style="color: white; font-weight: bold; font-size: 1.25rem; margin-top: 4px;">$ {(tot_proy/1000):,.0f}</div>
</div>
<div style="flex: 0.4; display: flex; align-items: center; justify-content: center; border-left: 4px solid white; margin-left: 10px; padding-left: 8px;">
<span style="color: black; font-weight: 900; font-size: 1.15rem;">{idx_proy:,.0f}%</span>
</div>
</div>
<div style="display: flex; flex-direction: column; flex: 4.2; min-width: 340px; gap: 8px;">
<div style="display: flex; gap: 8px; flex: 1;">
<div style="flex: 1; background-color: #E2EFD9; padding: 8px 10px; border-radius: 5px; display: flex; justify-content: space-between; align-items: center;">
<div>
<div style="color: black; font-weight: 800; font-size: 0.85rem;">Vr. Consumido</div>
<div style="font-size: 1rem; color: #333; font-weight: bold; margin-top: 2px;">$ {(tot_cons/1000):,.0f}</div>
</div>
<div style="font-size: 1.1rem; color: #555; font-weight: bold;">{pct_cons:.0f}%</div>
</div>
<div style="flex: 1; background-color: #E2EFD9; padding: 8px 10px; border-radius: 5px; display: flex; justify-content: space-between; align-items: center;">
<div>
<div style="color: black; font-weight: 800; font-size: 0.85rem;">Vr. Asegurado</div>
<div style="font-size: 1rem; color: #333; font-weight: bold; margin-top: 2px;">$ {(tot_aseg/1000):,.0f}</div>
</div>
<div style="font-size: 1.1rem; color: #555; font-weight: bold;">{pct_aseg:.0f}%</div>
</div>
</div>
<div style="display: flex; gap: 8px; flex: 1;">
<div style="flex: 1.2; background-color: #E2EFD9; padding: 8px 10px; border-radius: 5px; display: flex; justify-content: space-between; align-items: center;">
<div>
<div style="color: black; font-weight: 800; font-size: 0.85rem;">Vr. Por consumir</div>
<div style="font-size: 1rem; color: #333; font-weight: bold; margin-top: 2px;">$ {(por_consumir/1000):,.0f}</div>
</div>
<div style="font-size: 1.1rem; color: #555; font-weight: bold;">{pct_por_consumir:.0f}%</div>
</div>
<div style="flex: 0.9; background-color: #E2EFD9; padding: 8px; border-radius: 5px; display: flex; flex-direction: column; justify-content: center;">
<div style="color: black; font-weight: 800; font-size: 0.8rem; text-align: center;">Imprevistos</div>
<div style="color: #333; font-weight: bold; font-size: 0.95rem; text-align: center; margin-top: 2px;">$ {(val_imprevistos/1000):,.0f}</div>
</div>
<div style="flex: 0.9; background-color: #E2EFD9; padding: 8px; border-radius: 5px; display: flex; flex-direction: column; justify-content: center;">
<div style="color: black; font-weight: 800; font-size: 0.8rem; text-align: center;">Reajustes</div>
<div style="color: #333; font-weight: bold; font-size: 0.95rem; text-align: center; margin-top: 2px;">$ {(val_reajustes/1000):,.0f}</div>
</div>
</div>
</div>
<div style="display: flex; flex-direction: column; flex: 3; min-width: 240px; gap: 8px;">
<div style="display: flex; gap: 8px; flex: 1;">
<div style="flex: 1; background-color: #257A72; color: white; padding: 8px; border-radius: 5px; display: flex; flex-direction: column; justify-content: center; text-align: center;">
<div style="font-weight: 800; color: black; font-size: 0.8rem;">% avance real</div>
<div style="font-size: 1.1rem; font-weight: bold; margin-top: 2px;">{st.session_state.get('val_av_real', '0.0')}%</div>
</div>
<div style="flex: 1; background-color: #257A72; color: white; padding: 8px; border-radius: 5px; display: flex; flex-direction: column; justify-content: center; text-align: center;">
<div style="font-weight: 800; color: black; font-size: 0.8rem;">Días de atraso</div>
<div style="font-size: 1.1rem; font-weight: bold; margin-top: 2px;">{st.session_state.get('val_dias_atr', '0')}</div>
</div>
</div>
<div style="display: flex; gap: 8px; flex: 1;">
<div style="flex: 1; background-color: #257A72; color: white; padding: 8px; border-radius: 5px; display: flex; flex-direction: column; justify-content: center; text-align: center;">
<div style="font-weight: 800; color: black; font-size: 0.8rem;">% avance programado</div>
<div style="font-size: 1.1rem; font-weight: bold; margin-top: 2px;">{st.session_state.get('val_av_prog', '0.0')}%</div>
</div>
<div style="flex: 1; background-color: #257A72; color: white; padding: 8px; border-radius: 5px; display: flex; flex-direction: column; justify-content: center; text-align: center;">
<div style="font-weight: 800; color: black; font-size: 0.8rem;">Meses faltantes</div>
<div style="font-size: 1.1rem; font-weight: bold; margin-top: 2px;">{st.session_state.get('meses_falt', 0.0):.1f}</div>
</div>
</div>
</div>
</div>"""
            st.markdown(html_banner, unsafe_allow_html=True)

        # ==========================================
        # LLENADO DE GRÁFICAS HISTÓRICAS Y SECCIÓN TRIPLE
        # ==========================================
        with chart_historico_container:
            st.markdown('<div class="salto-impresion"></div>', unsafe_allow_html=True)
            col_g1, col_g2 = st.columns(2)
            
            df_chart = st.session_state.hist_data.copy()
            df_chart['Valor PPTO +Adicionales'] = df_chart['Valor PPTO +Adicionales'] / 1000
            df_chart['Valor proyección'] = df_chart['Valor proyección'] / 1000
            
            with col_g1:
                st.markdown('<div class="titulo-tabla" style="margin-top:0; color:#002856;">Movimiento proyecciones:</div>', unsafe_allow_html=True)
                df_melt_hist = df_chart.melt(id_vars='Auditoría', value_vars=['Valor PPTO +Adicionales', 'Valor proyección'], var_name='Indicador', value_name='Valor')
                
                orden_x = list(df_chart['Auditoría'])
                base_line = alt.Chart(df_melt_hist).encode(
                    x=alt.X('Auditoría:N', sort=orden_x, title="", axis=alt.Axis(labelAngle=0, grid=False, domainOpacity=0)),
                    color=alt.Color('Indicador:N', scale=alt.Scale(domain=['Valor PPTO +Adicionales', 'Valor proyección'], range=['#2E86C1', '#8CC63F']), legend=alt.Legend(title="", orient="bottom"))
                )
                
                lines = base_line.mark_line(point=alt.OverlayMarkDef(size=80, filled=True, opacity=1), strokeWidth=3).encode(
                    y=alt.Y('Valor:Q', title="", axis=alt.Axis(labels=False, ticks=False, grid=True, domainOpacity=0), scale=alt.Scale(zero=False))
                )
                
                labels_proy = base_line.transform_filter(alt.datum.Indicador == 'Valor proyección').mark_text(
                    align='center', baseline='bottom', dy=-12, fontWeight='bold', fontSize=11, color='#8CC63F'
                ).encode(
                    y=alt.Y('Valor:Q'), text=alt.Text('Valor:Q', format="$,.0f")
                )
                
                labels_ppto = base_line.transform_filter(alt.datum.Indicador == 'Valor PPTO +Adicionales').mark_text(
                    align='center', baseline='top', dy=12, fontWeight='bold', fontSize=11, color='#2E86C1'
                ).encode(
                    y=alt.Y('Valor:Q'), text=alt.Text('Valor:Q', format="$,.0f")
                )
                
                chart1 = (lines + labels_proy + labels_ppto).properties(height=280).configure_view(strokeWidth=0)
                st.altair_chart(chart1, use_container_width=True)

            with col_g2:
                st.markdown('<div class="titulo-tabla" style="margin-top:0; color:#002856;">Desviación proyecciones:</div>', unsafe_allow_html=True)
                
                if len(df_chart) > 1:
                    df_chart['Diferencia'] = df_chart['Valor proyección'].diff().fillna(0)
                    df_chart['Porcentaje'] = (df_chart['Diferencia'] / df_chart['Valor proyección'].shift(1)).fillna(0)
                    
                    data_chart2 = df_chart.iloc[1:].copy() 
                    orden_x2 = list(data_chart2['Auditoría'])
                    
                    base2 = alt.Chart(data_chart2).encode(
                        x=alt.X('Auditoría:N', sort=orden_x2, title="", axis=alt.Axis(labelAngle=0, grid=False, domainOpacity=0))
                    )
                    
                    bar = base2.mark_bar(size=35, color='#8CC63F').encode(
                        y=alt.Y('Diferencia:Q', title="", axis=alt.Axis(labels=False, ticks=False, grid=True, domainOpacity=0))
                    )
                    
                    text_bar_pos = base2.transform_filter(alt.datum.Diferencia >= 0).mark_text(
                        align='center', baseline='bottom', dy=-15, fontWeight='bold', color='#002856', fontSize=11
                    ).encode(
                        y=alt.Y('Diferencia:Q'), text=alt.Text('Diferencia:Q', format="$,.0f")
                    )
                    
                    text_bar_neg = base2.transform_filter(alt.datum.Diferencia < 0).mark_text(
                        align='center', baseline='top', dy=15, fontWeight='bold', color='#002856', fontSize=11
                    ).encode(
                        y=alt.Y('Diferencia:Q'), text=alt.Text('Diferencia:Q', format="$,.0f")
                    )
                    
                    line2 = base2.mark_line(color='#B5C689', strokeWidth=3, point=alt.OverlayMarkDef(color='#B5C689', size=80, filled=True, opacity=1)).encode(
                        y=alt.Y('Porcentaje:Q', title="", axis=alt.Axis(labels=False, ticks=False, grid=False, domainOpacity=0))
                    )
                    
                    text_line_pos = base2.transform_filter(alt.datum.Porcentaje >= 0).mark_text(
                        align='center', baseline='top', dy=15, fontWeight='bold', color='#002856', fontSize=11
                    ).encode(
                        y=alt.Y('Porcentaje:Q'), text=alt.Text('Porcentaje:Q', format=".1%")
                    )
                    
                    text_line_neg = base2.transform_filter(alt.datum.Porcentaje < 0).mark_text(
                        align='center', baseline='bottom', dy=-15, fontWeight='bold', color='#002856', fontSize=11
                    ).encode(
                        y=alt.Y('Porcentaje:Q'), text=alt.Text('Porcentaje:Q', format=".1%")
                    )
                    
                    chart2 = alt.layer(bar + text_bar_pos + text_bar_neg, line2 + text_line_pos + text_line_neg).resolve_scale(y='independent').properties(height=280).configure_view(strokeWidth=0)
                    st.altair_chart(chart2, use_container_width=True)
                else:
                    st.info("Agrega más de una auditoría en la Hoja 4 para ver la gráfica de desviación.")

            st.markdown("<hr style='margin-top: 5px; margin-bottom: 20px;'>", unsafe_allow_html=True)
            
            # --- SECCIÓN TRIPLE: AHORROS, POR CONSUMIR Y SUCURSALES ---
            col_bot1, col_bot2, col_bot3 = st.columns([1.3, 1, 1])
            
            # --- 1. AHORROS Y DESFASES ---
            with col_bot1:
                if c_pres_v and c_proy_v and not df_capitulos.empty:
                    df_diff = df_capitulos[[col_desc, c_pres_v, c_proy_v]].copy()
                    df_diff['Diferencia'] = df_diff[c_proy_v] - df_diff[c_pres_v]
                    
                    df_ahorros = df_diff[df_diff['Diferencia'] < 0].sort_values(by='Diferencia', ascending=True).head(3)
                    df_desfases = df_diff[df_diff['Diferencia'] > 0].sort_values(by='Diferencia', ascending=False).head(3)
                    
                    html_ah = "<div style='font-family: sans-serif;'>"
                    html_ah += "<div style='color: #002856; font-size: 1.05rem; font-weight: 800; margin-bottom: 10px;'>Capítulos con ahorros y desfases respecto al PPTO:</div>"
                    
                    max_ah = abs(df_ahorros['Diferencia'].min()) if not df_ahorros.empty else 1
                    if max_ah == 0: max_ah = 1
                    
                    max_des = df_desfases['Diferencia'].max() if not df_desfases.empty else 1
                    if max_des == 0: max_des = 1
                    
                    html_ah += "<div style='text-align: center; color: #002856; font-weight: 900; font-size: 0.9rem; margin-top: 5px; margin-bottom: 8px;'>Ahorros</div>"
                    for _, row in df_ahorros.iterrows():
                        val = row['Diferencia']
                        width = (abs(val) / max_ah) * 100
                        html_ah += f'''<div style="display: flex; align-items: center; margin-bottom: 4px;">
<div style="flex: 4; text-align: right; padding-right: 8px; font-size: 0.8rem; color: #002856; text-transform: uppercase; word-break: break-word;">{str(row[col_desc]).strip()}</div>
<div style="flex: 1.8; text-align: right; padding-right: 8px; font-size: 0.8rem; font-weight: bold; color: #002856; white-space: nowrap;">-${abs(val):,.0f}</div>
<div style="flex: 3.2;">
<div style="background-color: #087E78; height: 15px; width: {width}%;"></div>
</div>
</div>'''
                    
                    html_ah += "<div style='text-align: center; color: #002856; font-weight: 900; font-size: 0.9rem; margin-top: 12px; margin-bottom: 8px;'>Desfases</div>"
                    for _, row in df_desfases.iterrows():
                        val = row['Diferencia']
                        width = (val / max_des) * 100
                        html_ah += f'''<div style="display: flex; align-items: center; margin-bottom: 4px;">
<div style="flex: 4; text-align: right; padding-right: 8px; font-size: 0.8rem; color: #002856; text-transform: uppercase; word-break: break-word;">{str(row[col_desc]).strip()}</div>
<div style="flex: 1.8; text-align: right; padding-right: 8px; font-size: 0.8rem; font-weight: bold; color: #002856; white-space: nowrap;">${val:,.0f}</div>
<div style="flex: 3.2;">
<div style="background-color: #8CC63F; height: 15px; width: {width}%;"></div>
</div>
</div>'''
                    html_ah += "</div>"
                    st.markdown(html_ah, unsafe_allow_html=True)
                    
            # --- 2. POR CONSUMIR ---
            with col_bot2:
                if c_proy_v and c_cons_v and not df_capitulos.empty:
                    df_por_cons = df_capitulos[[col_desc, c_proy_v, c_cons_v]].copy()
                    df_por_cons = df_por_cons[~df_por_cons[col_desc].astype(str).str.strip().str.startswith('39')]
                    df_por_cons['Por_Consumir'] = df_por_cons[c_proy_v] - df_por_cons[c_cons_v]
                    df_top4_cons = df_por_cons.sort_values(by='Por_Consumir', ascending=False).head(4)
                    
                    html_pc = "<div style='font-family: sans-serif;'>"
                    html_pc += "<div style='color: #002856; font-size: 1.05rem; font-weight: 800; margin-bottom: 12px;'>Capítulos por consumir - mayor valor:</div>"
                    
                    max_pc = df_top4_cons['Por_Consumir'].max() if not df_top4_cons.empty else 1
                    if max_pc <= 0: max_pc = 1
                    
                    for _, row in df_top4_cons.iterrows():
                        val = row['Por_Consumir']
                        width = (val / max_pc) * 100 if val > 0 else 0
                        desc_limpio = str(row[col_desc]).strip().upper()
                        
                        html_pc += f'''<div style="margin-bottom: 10px;">
<div style="text-align: center; font-size: 0.82rem; font-weight: bold; color: #002856; margin-bottom: 2px; word-break: break-word;">{desc_limpio}</div>
<div style="display: flex; align-items: center;">
<div style="flex: 1.2; text-align: right; padding-right: 8px; font-size: 0.85rem; font-weight: 600; color: #002856; white-space: nowrap;">${val:,.0f}</div>
<div style="flex: 1.8;">
<div style="background-color: #DDE5B6; height: 16px; width: {width}%;"></div>
</div>
</div>
</div>'''
                    html_pc += "</div>"
                    st.markdown(html_pc, unsafe_allow_html=True)

            # --- 3. COSTEO ENTRE SUCURSALES ---
            with col_bot3:
                def fmt_miles(val):
                    v = val / 1000.0
                    return f"-${abs(v):,.0f}" if v < 0 else f"${v:,.0f}"

                color_conc = "#8CC63F" if round(abs(dif_concretos/1000)) == 0 else "#E74C3C"
                color_elec = "#8CC63F" if round(abs(dif_electrica/1000)) == 0 else "#E74C3C"

                html_suc = f"""<div style='font-family: sans-serif;'>
<div style='color: #002856; font-size: 1.05rem; font-weight: 800; margin-bottom: 12px;'>Costeo entre sucursales:</div>
<div style='background-color: #F8F9F9; border-top: 2px solid #DDE5B6; padding-top: 5px; padding-bottom: 5px;'>
<div style='text-align: center; color: #002856; font-weight: bold; font-size: 0.9rem; margin-bottom: 5px;'>UIV Concretos</div>
<div style='display: flex; justify-content: space-between; padding: 2px 10px; font-size: 0.82rem; color: #333;'>
<span>UIV Concretos</span><span>{fmt_miles(val_concretos_suc)}</span>
</div>
<div style='display: flex; justify-content: space-between; padding: 2px 10px; font-size: 0.82rem; color: #333;'>
<span>Control</span><span>{fmt_miles(val_concretos_ctrl)}</span>
</div>
<div style='display: flex; justify-content: space-between; padding: 4px 10px; font-size: 0.85rem; font-weight: bold; color: {color_conc}; border-top: 1px dashed #ccc; margin-top: 2px;'>
<span>Diferencia</span><span>{fmt_miles(dif_concretos)}</span>
</div>
</div>
<div style='background-color: #F8F9F9; border-top: 2px solid #DDE5B6; padding-top: 5px; padding-bottom: 5px; margin-top: 12px;'>
<div style='text-align: center; color: #002856; font-weight: bold; font-size: 0.9rem; margin-bottom: 5px;'>UIV Eléctrica</div>
<div style='display: flex; justify-content: space-between; padding: 2px 10px; font-size: 0.82rem; color: #333;'>
<span>UIV Eléctrica</span><span>{fmt_miles(val_electrica_suc)}</span>
</div>
<div style='display: flex; justify-content: space-between; padding: 2px 10px; font-size: 0.82rem; color: #333;'>
<span>Control</span><span>{fmt_miles(val_electrica_ctrl)}</span>
</div>
<div style='display: flex; justify-content: space-between; padding: 4px 10px; font-size: 0.85rem; font-weight: bold; color: {color_elec}; border-top: 1px dashed #ccc; margin-top: 2px;'>
<span>Diferencia</span><span>{fmt_miles(dif_electrica)}</span>
</div>
</div>
</div>"""
                st.markdown(html_suc, unsafe_allow_html=True)
                
            st.markdown("<hr style='margin-top: 20px; margin-bottom: 30px;'>", unsafe_allow_html=True)

        # ==========================================
        # FIRMA DEL AUDITOR, EXPORTACIÓN EXCEL Y BOTÓN DE IMPRIMIR
        # ==========================================
        st.markdown('<div class="salto-impresion"></div>', unsafe_allow_html=True)
        st.markdown('<div class="subtitulo">📝 CIERRE Y FIRMA EN OBRA</div>', unsafe_allow_html=True)
        
        col_izq, col_der = st.columns([2, 1])
        with col_izq:
            obs = st.text_area("Conclusiones Generales de la Auditoría:", height=110)
        with col_der:
            nombre_auditor = st.text_input("👤 Nombre del Auditor Responsable:")
            st.write("**Firma:**")
            st_canvas(fill_color="rgba(140, 198, 63, 0.3)", stroke_width=2, stroke_color="#002856", background_color="#ffffff", height=150, width=300, drawing_mode="freedraw", key="canvas")
            
        col_bot1, col_bot2, col_bot3 = st.columns([1, 1, 1])
        with col_bot1:
            if st.button("💾 Guardar Auditoría", type="primary", use_container_width=True):
                st.session_state["auditoria_guardada_flag"] = True
                st.success(f"Auditoría y observaciones guardadas con éxito por {nombre_auditor if nombre_auditor else 'el auditor'}.")

        with col_bot2:
            buffer_excel = io.BytesIO()
            with pd.ExcelWriter(buffer_excel, engine='openpyxl') as writer:
                tablas_guardadas = st.session_state.saved_tables.get(nombre_proyecto, {})
                nombres_hojas_exp = {
                    "capitulos_1": "Cap_Proy_vs_Ppto",
                    "capitulos_2": "Cap_Aseg_vs_Proy",
                    "items_1": "Items_Proy_vs_Ppto",
                    "items_2": "Items_Aseg_vs_Proy",
                    "tab_cons_proy": "Consumo_Mayor_Proy",
                    "tab_aseg_proy": "Asegurado_Mayor_Proy",
                    "tab_vru_menor": "VrU_Contratado_Menor",
                    "tab_vru_mayor": "VrU_Contratado_Mayor"
                }
                for k_tab, hoja_nombre in nombres_hojas_exp.items():
                    if k_tab in tablas_guardadas and not tablas_guardadas[k_tab].empty:
                        tablas_guardadas[k_tab].to_excel(writer, sheet_name=hoja_nombre[:31], index=False)
                if "hist_data" in st.session_state:
                    st.session_state.hist_data.to_excel(writer, sheet_name="Historico", index=False)
                pd.DataFrame({
                    "Proyecto": [nombre_proyecto],
                    "Auditor": [nombre_auditor],
                    "Fecha": [datetime.today().strftime("%Y-%m-%d")],
                    "Conclusiones": [obs]
                }).to_excel(writer, sheet_name="Cierre_Auditoria", index=False)

            st.download_button(
                label="📥 Descargar Auditoría (.xlsx)",
                data=buffer_excel.getvalue(),
                file_name=f"Auditoria_{re.sub(r'[^A-Za-z0-9_-]', '_', nombre_proyecto)[:30]}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )
                
        with col_bot3:
            components.html(
                """
                <script>
                function printPage() {
                    try { window.parent.print(); } 
                    catch (e) {
                        try { window.top.print(); } 
                        catch (e2) { window.print(); }
                    }
                }
                </script>
                <button onclick="printPage()" style="
                    background-color:#002856;
                    color:white;
                    padding:10px 20px;
                    border:none;
                    border-radius:5px;
                    cursor:pointer;
                    font-weight:bold;
                    font-family:sans-serif;
                    width: 100%;
                ">🖨️ Imprimir Reporte (o Ctrl+P)</button>
                """, height=55
            )

    except Exception as e:
        st.error(f"Error procesando el archivo: {e}")
else:
    st.markdown("""
    <div style='text-align: center; margin-top: 50px;'>
        <h1 style='color: #002856; font-size: 4rem;'>🏗️</h1>
        <h2 style='color: #002856;'>Bienvenido a la Herramienta de Auditoría</h2>
        <p style='color: #666; font-size: 1.2rem;'>Usa el panel izquierdo para cargar tu archivo de Excel de proyecciones y comenzar.</p>
    </div>
    """, unsafe_allow_html=True)
