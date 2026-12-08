# -*- coding: utf-8 -*-
import pypdf
import pandas as pd
import numpy as np
import re
import unicodedata
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from reportlab.lib.pagesizes import letter
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib import colors
import io
import datetime
from zoneinfo import ZoneInfo
from xml.sax.saxutils import escape
import streamlit as st

TZ_EC = ZoneInfo("America/Guayaquil")
def ahora():
    return datetime.datetime.now(TZ_EC)
def esc(v):
    return escape(str(v))

# ==========================================
# CONFIGURACIÓN DE PÁGINA STREAMLIT
# ==========================================
st.set_page_config(
    page_title="Sistema FEFO | Hospital Vicente Corral Moscoso",
    page_icon="🏥",
    layout="wide",
    initial_sidebar_state="collapsed"
)

# ==========================================
# INICIO DE SESIÓN (usuarios definidos en Settings > Secrets de Streamlit)
# ==========================================
import hmac

def verificar_login():
    if st.session_state.get("usuario_autenticado"):
        return True
    usuarios = dict(st.secrets.get("usuarios", {})) if hasattr(st, "secrets") else {}
    col_a, col_b, col_c = st.columns([1, 1.2, 1])
    with col_b:
        st.markdown("<br><br>", unsafe_allow_html=True)
        with st.container(border=True):
            st.markdown("### 🔒 Acceso restringido")
            st.caption("Sistema FEFO · Hospital Vicente Corral Moscoso")
            with st.form("form_login"):
                u = st.text_input("Usuario")
                c = st.text_input("Contraseña", type="password")
                entrar = st.form_submit_button("Ingresar")
            if entrar:
                clave_ok = usuarios.get(u.strip())
                if clave_ok and hmac.compare_digest(str(c), str(clave_ok)):
                    st.session_state["usuario_autenticado"] = u.strip()
                    st.rerun()
                else:
                    st.error("Usuario o contraseña incorrectos.")
            if not usuarios:
                st.warning("No hay usuarios configurados en Secrets.")
    return False

if not verificar_login():
    st.stop()

# ==========================================
# DISEÑO Y ESTILOS CSS (ESTÉTICA INSTITUCIONAL & NAVBAR FIJA)
# ==========================================
st.markdown("""
<style>
    /* Fondo: Difuminado en azul cielo al 70% en la izquierda y nítido a todo color en la derecha */
    .stApp {
        background: linear-gradient(to right, rgba(224, 239, 254, 0.75) 0%, rgba(224, 239, 254, 0.55) 45%, rgba(255, 255, 255, 0.05) 75%, rgba(255, 255, 255, 0) 100%), 
                    url("https://www.metroecuador.com.ec/resizer/v2/JPWRHUMSIRGCDIHJTUBWDHGKJU.jpg?auth=5e0819a9b2036e60b75f706117b2939a852dfd313c77b0cc4feb0e1e423b24c0&width=1440&height=752");
        background-size: cover;
        background-position: center;
        background-attachment: fixed;
    }

    /* Ocultar margen superior predeterminado y dar espacio para la barra fija */
    .block-container {
        padding-top: 4.2rem !important;
    }

    /* Ocultar elementos predeterminados de Streamlit */
    .st-emotion-cache-1wmy9hl, header {
        visibility: hidden;
    }

    /* Animación de Revelación Progresiva */
    @keyframes revealText {
        from { 
            opacity: 0;
            transform: translateY(15px);
        }
        to { 
            opacity: 1;
            transform: translateY(0);
        }
    }

    .typewriter-title {
        color: #1f4e78;
        font-weight: 700;
        font-size: 3rem;
        margin-bottom: 0;
        opacity: 0;
        animation: revealText 1.2s ease-out forwards;
    }

    .typewriter-hospital {
        color: #1f4e78;
        font-weight: 800;
        font-size: 5rem;
        margin-top: 10px;
        line-height: 1.05;
        max-width: 650px;
        opacity: 0;
        animation: revealText 1.5s ease-out 0.4s forwards;
    }

    /* Estilos del texto institucional derecho */
    .header-right-text {
        font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
        color: #3f5973;
        font-size: 0.9rem;
        font-weight: 500;
        display: inline-block;
        margin-top: 8px;
        text-align: right;
    }

    /* Cabecera Principal */
    .hospital-header {
        background: linear-gradient(135deg, #163a5f 0%, #1f4e78 100%);
        padding: 24px 28px;
        border-radius: 12px;
        color: white;
        margin-top: 10px;
        margin-bottom: 25px;
        box-shadow: 0 6px 18px rgba(0, 0, 0, 0.12);
        border-left: 6px solid #007bff;
    }
    .hospital-header h1 {
        color: #ffffff !important;
        font-weight: 700;
        font-size: 1.85rem;
        margin: 0;
    }
    .hospital-header p {
        color: #e0effe;
        font-size: 0.95rem;
        margin-top: 6px;
        margin-bottom: 0;
    }

    /* Botón Ejecutar Estilizado */
    .stButton > button {
        background: linear-gradient(135deg, #1f4e78 0%, #163a5f 100%);
        color: white !important;
        border: none;
        border-radius: 10px;
        font-weight: 600;
        padding: 12px 24px;
        transition: all 0.3s ease;
        width: 100%;
        box-shadow: 0 4px 10px rgba(0,0,0,0.15);
    }
    .stButton > button:hover {
        transform: translateY(-2px);
        box-shadow: 0 6px 15px rgba(0,0,0,0.22);
    }

    /* Botones de menú: el activo oscuro, los demás claros */
    .stButton > button[kind="secondary"] {
        background: rgba(255,255,255,0.85);
        color: #1f4e78 !important;
        border: 1px solid #c9d8e8;
        box-shadow: 0 2px 6px rgba(0,0,0,0.08);
        padding: 8px 14px;
    }
    [data-testid="stPopover"] button {
        background: linear-gradient(135deg, #1f4e78 0%, #163a5f 100%);
        color: white !important;
        border-radius: 10px;
        font-weight: 700;
    }
    [data-testid="stPopoverBody"] { min-width: 260px; }
</style>
""", unsafe_allow_html=True)


# ==========================================
# BARRA SUPERIOR FIJA & NAVEGACIÓN EN LA MISMA LÍNEA
# ==========================================
col_nav, col_header_right = st.columns([8.3, 1.7])

with col_nav:
    # Menú principal: Inicio | PEDIDO SERVICIOS (desplegable) | Normativa FEFO
    if 'pagina_activa' not in st.session_state:
        st.session_state['pagina_activa'] = "🏠 Inicio"

    def ir_a(pagina):
        st.session_state['pagina_activa'] = pagina
        st.rerun()

    PAGINAS_PEDIDOS = ["📚 Cruce de Lote", "📊 Lotes & Bodega", "📄 Actas Oficiales"]
    actual = st.session_state['pagina_activa']

    PAGINAS_ROTACION = ["🚫 Sin Rotación", "🐢 Baja Rotación", "⏱️ Análisis de Tiempo de Consumo"]
    PAGINAS_CUADRE = ["1️⃣ Medisys vs SNI", "2️⃣ Medisys vs eSbye", "3️⃣ Medisys, SNI y eSbye", "4️⃣ PRESSUP"]
    m1, m2, m4, m5, m3 = st.columns([1.0, 2.2, 1.8, 2.0, 1.8])
    with m1:
        if st.button("🏠 Inicio", key="nav_inicio", use_container_width=True,
                     type="primary" if actual == "🏠 Inicio" else "secondary"):
            ir_a("🏠 Inicio")
    with m2:
        etiqueta = "📋 PEDIDO SERVICIOS" + (f" · {actual.split(' ', 1)[1]}" if actual in PAGINAS_PEDIDOS else "")
        with st.popover(etiqueta, use_container_width=True):
            for pag in PAGINAS_PEDIDOS:
                if st.button(pag, key=f"nav_{pag}", use_container_width=True,
                             type="primary" if actual == pag else "secondary"):
                    ir_a(pag)
    with m4:
        etiqueta_r = "🔄 ROTACIÓN" + (f" · {actual.split(' ', 1)[1]}" if actual in PAGINAS_ROTACION else "")
        with st.popover(etiqueta_r, use_container_width=True):
            for pag in PAGINAS_ROTACION:
                if st.button(pag, key=f"nav_{pag}", use_container_width=True,
                             type="primary" if actual == pag else "secondary"):
                    ir_a(pag)
    with m5:
        etiqueta_c = "⚖️ CUADRE" + (f" · {actual.split(' ', 1)[1]}" if actual in PAGINAS_CUADRE else "")
        with st.popover(etiqueta_c, use_container_width=True):
            for pag in PAGINAS_CUADRE:
                if st.button(pag, key=f"nav_{pag}", use_container_width=True,
                             type="primary" if actual == pag else "secondary"):
                    ir_a(pag)
    with m3:
        if st.button("🛡️ Normativa FEFO", key="nav_normativa", use_container_width=True,
                     type="primary" if actual == "🛡️ Normativa FEFO" else "secondary"):
            ir_a("🛡️ Normativa FEFO")

    selected_tab = st.session_state['pagina_activa']

with col_header_right:
    if selected_tab == "📚 Cruce de Lote":
        c_btn, c_txt = st.columns([1.2, 1.8])
        with c_btn:
            if st.button("🔄 Reiniciar", key="btn_reset_page", use_container_width=True):
                keys_to_reset = [
                    'unique_pdfs_key', 'unique_lotes_key', 'unique_unificado_key', 
                    'excel_res', 'pdf_res', 'df_resultado', 'show_firmantes_config',
                    'df_lotes_raw', 'df_unif_raw', 'df_lotes_fefo_view', 'productos_pedidos_set', 'metadata_actas_store', 'firmantes_individuales_store', 'vista_acta_activa', 'df_lotes_vencidos'
                ]
                for k in keys_to_reset:
                    if k in st.session_state:
                        del st.session_state[k]
                st.rerun()
        with c_txt:
            st.markdown('<div class="header-right-text">MSP Ecuador · Cuenca · v2026-12-07</div>', unsafe_allow_html=True)
    else:
        st.markdown('<div style="text-align: right;" class="header-right-text">MSP Ecuador · Cuenca · v2026-12-07</div>', unsafe_allow_html=True)

st.markdown("<hr style='margin-top: 2px; margin-bottom: 15px; border-color: #e1e8f0;'>", unsafe_allow_html=True)


# ==========================================
# FUNCIONES LÓGICAS (LECTURA, LIMPIEZA EXACTA Y MOTOR FEFO)
# ==========================================
def cargar_excel_seguro(file_bytes, columna_clave="Producto"):
    df_raw = None
    for engine in ['openpyxl', 'xlrd', None]:
        try:
            if engine:
                df_raw = pd.read_excel(io.BytesIO(file_bytes), header=None, engine=engine)
            else:
                df_raw = pd.read_excel(io.BytesIO(file_bytes), header=None)
            break
        except Exception:
            continue

    if df_raw is None or df_raw.empty:
        # Respaldo: .xls exportados por Medisys con estructura dañada
        try:
            df_raw = leer_excel_crudo(file_bytes)
            df_raw = df_raw.replace('', np.nan)
        except Exception:
            df_raw = None
    if df_raw is None or df_raw.empty:
        return pd.DataFrame()

    header_idx = 0
    claves_busqueda = [columna_clave.upper(), 'PRODUCTO', 'DETALLE', 'DISPOSITIVO']
    for idx, row in df_raw.iterrows():
        valores = [str(v).strip().upper() for v in row.values if pd.notna(v)]
        if any(c in valores for c in claves_busqueda):
            header_idx = idx
            break

    df = df_raw.iloc[header_idx + 1:].copy()
    df.columns = [str(c).strip() if pd.notna(c) else f"Unnamed_{i}" for i, c in enumerate(df_raw.iloc[header_idx])]
    df = df.reset_index(drop=True)
    return df

def extraer_nombre_y_presentacion_pedido(texto):
    if pd.isna(texto):
        return "", ""
    s = str(texto).strip()
    presentacion_detectada = ""

    # Eliminar bloques (AUTORIZADA ...) o (AUTORIZADO ...)
    s = re.sub(r'\(\s*AUTORIZAD[AO]\s*[^\)]*\)?', '', s, flags=re.IGNORECASE).strip()
    s = re.sub(r'\[\s*NO\s+AUTORIZAD[AO]\s*\]', '', s, flags=re.IGNORECASE).strip()
    # Formato nuevo: "NOMBRE [UNIDAD] / ( AUTORIZADA 30 )" -> quitar la barra separadora final
    s = re.sub(r'[\s/|\-]+$', '', s).strip()
    # Formato nuevo: presentación entre corchetes en medio del nombre, p. ej. "BATA MANGA LARGA [UNIDAD] (MULTIUSO)"
    m_pres = re.search(r'\[\s*(UNIDAD(?:ES)?|ROLLOS?|CAJAS?[^\]]*|FRASCOS?|SOBRES?|GALON(?:ES)?|AMPOLLAS?|TABLETAS?|TUBOS?|PAQUETES?|PARES?|KITS?|JUEGOS?|BOLSAS?|LITROS?|METROS?|SET)\s*\]', s, flags=re.IGNORECASE)
    if m_pres:
        presentacion_detectada = m_pres.group(1).strip().upper()
        s = (s[:m_pres.start()] + ' ' + s[m_pres.end():]).strip()
        s = re.sub(r'\s+', ' ', s)

    # Quitar etiquetas de unidad/presentación al final preservando paréntesis propios del producto
    patron_etiqueta_final = re.compile(
        r'(?:[\[\(]\s*(?:UNIDAD(?:ES)?|ROLLOS?|CAJAS?(?:\s*X\s*[\d\w\s\.\-]+)?|FRASCOS?|SOBRES?|GALON(?:ES)?|AMPOLLAS?|TABLETAS?|TUBOS?|PAQUETES?|PARES?|KITS?|JUEGOS?|BOLSAS?|LITROS?|METROS?|SET)\s*[\]\)]?'
        r'|\b(?:UNIDAD(?:ES)?|ROLLOS?|CAJAS?|PARES?)\s*[\]\)]?)\s*$',
        flags=re.IGNORECASE
    )

    while True:
        m = patron_etiqueta_final.search(s)
        if not m:
            break
        etiq = re.sub(r'[\[\]\(\)]', '', m.group(0)).strip().upper()
        if etiq and not presentacion_detectada:
            presentacion_detectada = etiq
        s = s[:m.start()].strip()

    s = re.sub(r'[\[\(]\s*$', '', s).strip()
    return s, presentacion_detectada

def clean_exact(s):
    if pd.isna(s):
        return ""
    if not isinstance(s, str):
        s = str(s)
    try:
        if isinstance(s, bytes):
            s = s.decode('utf-8', errors='ignore')
    except Exception:
        pass

    s, _ = extraer_nombre_y_presentacion_pedido(s)

    s = unicodedata.normalize('NFD', s).encode('ascii', 'ignore').decode("utf-8", errors='ignore')
    s = s.upper().strip()
    s = re.sub(r'P\s*\.\s*V\s*\.?', 'PV', s)
    s = s.replace('N°', 'N').replace('°', '')
    s = re.sub(r'JERING\s*\.\s*DESC\s*\.?', 'JERING DESC ', s)
    s = re.sub(r'[^A-Z0-9\s]', ' ', s)
    s = re.sub(r'(\d)([A-Z])', r'\1 \2', s)
    s = re.sub(r'([A-Z]{2,})(\d)', r'\1 \2', s)
    s = re.sub(r'\s+', ' ', s).strip()
    return s

def buscar_producto_inteligente(p_name_limpio, df_unificado, df_lotes_grouped):
    if not p_name_limpio:
        return pd.DataFrame(), p_name_limpio

    match = df_unificado[df_unificado['clean_name'] == p_name_limpio]
    if not match.empty:
        return match, p_name_limpio

    return pd.DataFrame(), p_name_limpio

def _extraer_items_por_marcadores(blob):
    """Lee los ítems usando como separador la marca de autorización de cada fila:
    '( AUTORIZADA N )' o '[ NO AUTORIZADO ]'. Después de la marca vienen 'solicitada aprobada' y, a veces,
    el número del siguiente ítem pegado (p. ej. '200 2003 CATETER' = aprobada 200, ítem 3)."""
    marcas = list(re.finditer(r'\(\s*AUTORIZAD[AO]\s*(\d+)\s*\)|\[\s*NO\s+AUTORIZAD[AO]\s*\]', blob, re.IGNORECASE))
    if not marcas:
        return []
    items = []
    cur = 0
    for i, mk in enumerate(marcas, start=1):
        desc = blob[cur:mk.start()].strip()
        m_ini = re.match(rf'{i}\s+', desc)
        if not m_ini:
            return []   # la numeración no calza: usar el lector anterior
        desc = desc[m_ini.end():].strip()
        autorizado = mk.group(1) is not None
        resto = blob[mk.end():]
        m_q = re.match(r'\s*(\d+)\s+(\d+)', resto)
        if not m_q:
            return []
        sol = int(m_q.group(1))
        a_txt = m_q.group(2)
        nxt = str(i + 1)
        fin = mk.end() + m_q.end()
        es_ultimo = i == len(marcas)
        siguiente_token = re.match(r'\s+(\S+)', blob[fin:])
        if not es_ultimo and siguiente_token and siguiente_token.group(1) == nxt:
            aprob = int(a_txt)                      # el siguiente número viene separado
        elif not es_ultimo and a_txt.endswith(nxt) and len(a_txt) > len(nxt):
            aprob = int(a_txt[:-len(nxt)])          # número del siguiente ítem pegado
            fin -= len(nxt)
        else:
            aprob = int(a_txt)
        cur = fin
        desc_limpia, pres = extraer_nombre_y_presentacion_pedido(desc)
        items.append({'Nro.': i, 'Dispositivo Médico': desc_limpia, 'Presentación Pedido': pres,
                      'Cantidades Solicitadas': sol, 'Cantidades Aprobadas': aprob,
                      'Autorización': 'AUTORIZADO' if autorizado else 'NO AUTORIZADO'})
    return items

def extraer_items_pedido_pdf(pdf_text):
    idx_tabla = pdf_text.find("Nro.")
    if idx_tabla == -1:
        idx_tabla = pdf_text.find("N°")
    texto_items = pdf_text[idx_tabla:] if idx_tabla != -1 else pdf_text

    m_hdr = re.search(r'Cantidades\s+Aprobadas\s*\(Unidades\)', texto_items, re.IGNORECASE)
    if m_hdr:
        texto_items = texto_items[m_hdr.end():]

    for stop in ["OBSERVACIONES:", "NOTA:", "Elaborado por:"]:
        if stop in texto_items:
            texto_items = texto_items[:texto_items.find(stop)]

    clean_blob = re.sub(r'\s+', ' ', texto_items).strip()
    nuevos = _extraer_items_por_marcadores(clean_blob)
    if nuevos:
        return nuevos
    items_extraidos = []
    pos = 0
    i = 1

    while pos < len(clean_blob):
        m_start = re.match(rf'\s*{i}\s+', clean_blob[pos:])
        if not m_start:
            break
        content_start = pos + m_start.end()

        m_aut = re.search(r'\(\s*AUTORIZAD[AO]\s*(\d+)\s*\)', clean_blob[content_start:], re.IGNORECASE)
        m_sig = re.search(rf'\s{i + 1}\s+(?=[A-ZÁÉÍÓÚÑ])', clean_blob[content_start:])
        # El siguiente número solo marca un nuevo ítem si antes vienen las cantidades (evita cortar en "MÍNIMO 9 M")
        if m_sig and m_aut and m_sig.start() < m_aut.start() and not re.search(r'\d+\s*$', clean_blob[content_start:content_start + m_sig.start()]):
            m_sig = None
        if not m_aut or (m_sig and m_sig.start() < m_aut.start()):
            # Ítem sin "(AUTORIZADO N)": no se descarta, se toman los números finales
            fin = content_start + m_sig.start() if m_sig else len(clean_blob)
            bloque = clean_blob[content_start:fin].strip()
            m_nums = re.search(r'((?:\s+\d+){1,2})\s*$', bloque)
            nums = re.findall(r'\d+', m_nums.group(1)) if m_nums else []
            desc_cruda = bloque[:m_nums.start()].strip() if m_nums else bloque
            if not desc_cruda:
                break
            sol = int(nums[0]) if nums else 0
            aprob = int(nums[1]) if len(nums) > 1 else sol
            desc_limpia, pres_pedido = extraer_nombre_y_presentacion_pedido(desc_cruda)
            items_extraidos.append({
                'Nro.': i,
                'Dispositivo Médico': desc_limpia + (' [REVISAR: SIN AUTORIZADO]' if not nums else ''),
                'Presentación Pedido': pres_pedido,
                'Cantidades Solicitadas': sol,
                'Cantidades Aprobadas': aprob
            })
            pos = fin
            i += 1
            continue

        desc_cruda = clean_blob[content_start : content_start + m_aut.start()].strip()
        aut_qty = int(m_aut.group(1))
        after_aut = content_start + m_aut.end()

        next_i = i + 1
        m_next = re.search(rf'({next_i})\s+(?=[A-ZÁÉÍÓÚÑ])', clean_blob[after_aut:])
        if m_next:
            qty_chunk = clean_blob[after_aut : after_aut + m_next.start()].strip()
            pos = after_aut + m_next.start()
        else:
            qty_chunk = clean_blob[after_aut:].strip()
            pos = len(clean_blob)

        nums = re.findall(r'\d+', qty_chunk)
        if len(nums) >= 2:
            sol, aprob = int(nums[0]), int(nums[1])
        elif len(nums) == 1:
            sol = aprob = int(nums[0])
        else:
            sol = aprob = aut_qty

        desc_limpia, pres_pedido = extraer_nombre_y_presentacion_pedido(desc_cruda)
        items_extraidos.append({
            'Nro.': i,
            'Dispositivo Médico': desc_limpia,
            'Presentación Pedido': pres_pedido,
            'Cantidades Solicitadas': sol,
            'Cantidades Aprobadas': aprob
        })
        i += 1

    return items_extraidos

def extraer_items_pedido_excel(excel_bytes, nombre_archivo):
    df_ped = cargar_excel_seguro(excel_bytes, columna_clave="DETALLE")
    if df_ped.empty:
        return [], nombre_archivo

    servicio_detectado = nombre_archivo
    try:
        df_top = pd.read_excel(io.BytesIO(excel_bytes), header=None).head(8)
        for _, r in df_top.iterrows():
            vals = [str(v).strip() for v in r.values if pd.notna(v) and str(v).strip()]
            if len(vals) == 1 and "PEDIDO" not in vals[0].upper():
                servicio_detectado = vals[0].upper()
    except Exception:
        pass

    col_det = next((c for c in df_ped.columns if any(k in c.upper() for k in ['DETALLE', 'PRODUCTO', 'DISPOSITIVO'])), None)
    col_pres = next((c for c in df_ped.columns if 'PRESENT' in c.upper()), None)
    col_sol = next((c for c in df_ped.columns if 'SOLICIT' in c.upper()), None)
    col_aprob = next((c for c in df_ped.columns if 'APROB' in c.upper()), None)

    items_extraidos = []
    if col_det:
        for _, row in df_ped.iterrows():
            raw_prod = row.get(col_det)
            if pd.isna(raw_prod) or not str(raw_prod).strip():
                continue
            desc_limpia, pres_inline = extraer_nombre_y_presentacion_pedido(str(raw_prod))
            pres_col = str(row.get(col_pres)).strip() if col_pres and pd.notna(row.get(col_pres)) else pres_inline

            sol_val = pd.to_numeric(row.get(col_sol), errors='coerce') if col_sol else 0
            aprob_val = pd.to_numeric(row.get(col_aprob), errors='coerce') if col_aprob else sol_val
            sol = int(sol_val) if pd.notna(sol_val) else 0
            aprob = int(aprob_val) if pd.notna(aprob_val) else sol

            items_extraidos.append({
                'Nro.': len(items_extraidos) + 1,
                'Dispositivo Médico': desc_limpia,
                'Presentación Pedido': pres_col,
                'Cantidades Solicitadas': sol,
                'Cantidades Aprobadas': aprob
            })

    return items_extraidos, servicio_detectado

def consolidar_lotes_texto(texto_lotes_crudo):
    if not isinstance(texto_lotes_crudo, str) or not texto_lotes_crudo or 'SIN LOTE' in texto_lotes_crudo or 'FALTAN' in texto_lotes_crudo:
        return str(texto_lotes_crudo)
    
    segmentos = re.split(r'[/|]', texto_lotes_crudo)
    acumulador_lotes = {}
    
    for seg in segmentos:
        seg = seg.strip()
        if not seg:
            continue
        match = re.search(r'^(.*?)\s*\((\d+)\s*unids?\)', seg, re.IGNORECASE)
        if match:
            lote_nombre = match.group(1).strip()
            cantidad = int(match.group(2))
            acumulador_lotes[lote_nombre] = acumulador_lotes.get(lote_nombre, 0) + cantidad
        else:
            acumulador_lotes[seg] = acumulador_lotes.get(seg, 0)
            
    resultado_final = []
    for lote, cant in acumulador_lotes.items():
        if cant > 0:
            resultado_final.append(f"{lote} ({cant} unids)")
        else:
            resultado_final.append(lote)
            
    return " / ".join(resultado_final)

def obtener_firmantes_acta(meta):
    pdf_key = meta['nombre_pdf']
    if 'firmantes_individuales_store' in st.session_state and pdf_key in st.session_state['firmantes_individuales_store']:
        return st.session_state['firmantes_individuales_store'][pdf_key]
    return {
        'elaborado_por': meta['elaborado_por'],
        'entregado_por': meta['entregado_por'],
        'validado_por': meta['validado_por']
    }

def generar_pdf_individual_acta(meta, df_acta_actual):
    firmantes = obtener_firmantes_acta(meta)
    output_pdf = io.BytesIO()
    doc = SimpleDocTemplate(output_pdf, pagesize=letter, rightMargin=18, leftMargin=18, topMargin=20, bottomMargin=20)
    elements = []
    
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle('TitleStyle', parent=styles['Heading1'], fontName='Helvetica-Bold', fontSize=10, alignment=1, textColor=colors.HexColor('#1F4E78'))
    subtitle_style = ParagraphStyle('SubStyle', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=7.5, alignment=1, textColor=colors.darkgray)
    meta_style = ParagraphStyle('MetaStyle', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=8, alignment=0, textColor=colors.black)
    cell_style = ParagraphStyle('CellStyle', parent=styles['Normal'], fontName='Helvetica', fontSize=7)
    cell_center = ParagraphStyle('CellCenter', parent=styles['Normal'], fontName='Helvetica', fontSize=7, alignment=1)
    cell_red = ParagraphStyle('CellRed', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=7, textColor=colors.HexColor('#C00000'))
    cell_red_center = ParagraphStyle('CellRedCenter', parent=styles['Normal'], fontName='Helvetica-Bold', fontSize=7, textColor=colors.HexColor('#C00000'), alignment=1)
    sig_style = ParagraphStyle('SigStyle', parent=styles['Normal'], fontName='Helvetica', fontSize=6.5, alignment=1)

    elements.append(Paragraph("HOSPITAL PROVINCIAL GENERAL DOCENTE VICENTE CORRAL MOSCOSO", title_style))
    elements.append(Paragraph(f"ACTA OFICIAL DE DISPENSACIÓN Y CRUCE DE STOCK (FEFO) - Archivo: {esc(meta['nombre_pdf'])}", subtitle_style))
    elements.append(Spacer(1, 4))

    elements.append(Paragraph(f"<b>SERVICIO:</b> {esc(meta['servicio'])} &nbsp;&nbsp;|&nbsp;&nbsp; <b>EMISIÓN:</b> {ahora().strftime('%d/%m/%Y %H:%M')}", meta_style))
    elements.append(Spacer(1, 4))

    table_data = [['Nro.', 'Código', 'Dispositivo Médico', 'Cant. Ap.', 'Lotes y Cantidades a Despachar', 'Fechas Caducidad', 'Stock']]
    
    for _, row in df_acta_actual.iterrows():
        is_red = row['Alerta_Rojo'] or (row['Stock Bodega'] <= 0)
        c_style = cell_red if is_red else cell_style
        c_style_ctr = cell_red_center if is_red else cell_center
        
        table_data.append([
            str(row['Nro.']),
            Paragraph(esc(row['Código']), c_style_ctr),
            Paragraph(esc(row['Dispositivo Médico']), c_style),
            str(int(row['Cant. Aprobada'])),
            Paragraph(esc(row['Lotes y Cantidades a Despachar']), c_style),
            Paragraph(esc(row['Fechas de Caducidad']), c_style),
            Paragraph(f"{row['Stock Bodega']:,.0f}", c_style_ctr)
        ])

    t = Table(table_data, colWidths=[22, 50, 180, 38, 150, 75, 45])
    t.setStyle(TableStyle([
        ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1F4E78')),
        ('TEXTCOLOR', (0,0), (-1,0), colors.white),
        ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
        ('FONTSIZE', (0,0), (-1,0), 7.5),
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
        ('BOTTOMPADDING', (0,0), (-1,0), 3),
        ('TOPPADDING', (0,0), (-1,0), 3),
        ('GRID', (0,0), (-1,-1), 0.5, colors.lightgrey),
    ]))
    
    elements.append(t)
    elements.append(Spacer(1, 10))

    firma_data = [
        [
            Paragraph(f"<b>ELABORÓ / RECIBIDO:</b><br/><br/><br/>_________________________________<br/><b>{esc(firmantes['elaborado_por'])}</b>", sig_style),
            Paragraph(f"<b>ENTREGADO BODEGA:</b><br/><br/><br/>_________________________________<br/><b>{esc(firmantes['entregado_por'])}</b>", sig_style),
            Paragraph(f"<b>VALIDÓ / AUTORIZÓ:</b><br/><br/><br/>_________________________________<br/><b>{esc(firmantes['validado_por'])}</b>", sig_style)
        ]
    ]
    
    t_firmas = Table(firma_data, colWidths=[185, 185, 185])
    t_firmas.setStyle(TableStyle([
        ('ALIGN', (0,0), (-1,-1), 'CENTER'),
        ('VALIGN', (0,0), (-1,-1), 'TOP'),
        ('LEFTPADDING', (0,0), (-1,-1), 4),
        ('RIGHTPADDING', (0,0), (-1,-1), 4),
    ]))

    elements.append(t_firmas)
    doc.build(elements)
    output_pdf.seek(0)
    return output_pdf.getvalue()

def generar_pdf_consolidado_actualizado(metadata_list, df_res):
    pdf_gen_bytes = io.BytesIO()
    doc_gen = SimpleDocTemplate(pdf_gen_bytes, pagesize=letter, rightMargin=18, leftMargin=18, topMargin=20, bottomMargin=20)
    elements_gen = []
    
    styles_g = getSampleStyleSheet()
    t_style_g = ParagraphStyle('TSG', parent=styles_g['Heading1'], fontName='Helvetica-Bold', fontSize=10, alignment=1, textColor=colors.HexColor('#1F4E78'))
    sub_style_g = ParagraphStyle('SSG', parent=styles_g['Normal'], fontName='Helvetica-Bold', fontSize=7.5, alignment=1, textColor=colors.darkgray)
    meta_style_g = ParagraphStyle('MSG', parent=styles_g['Normal'], fontName='Helvetica-Bold', fontSize=8, alignment=0, textColor=colors.black)
    cell_style_g = ParagraphStyle('CSG', parent=styles_g['Normal'], fontName='Helvetica', fontSize=7)
    cell_center_g = ParagraphStyle('CCG', parent=styles_g['Normal'], fontName='Helvetica', fontSize=7, alignment=1)
    cell_red_g = ParagraphStyle('CRG', parent=styles_g['Normal'], fontName='Helvetica-Bold', fontSize=7, textColor=colors.HexColor('#C00000'))
    cell_red_center_g = ParagraphStyle('CRCG', parent=styles_g['Normal'], fontName='Helvetica-Bold', fontSize=7, textColor=colors.HexColor('#C00000'), alignment=1)
    sig_style_g = ParagraphStyle('SGG', parent=styles_g['Normal'], fontName='Helvetica', fontSize=6.5, alignment=1)

    for i, meta_g in enumerate(metadata_list):
        p_name_g = meta_g['nombre_pdf']
        df_acta_g = df_res[df_res['PDF Origen'] == p_name_g]
        if df_acta_g.empty:
            continue

        firmantes_g = obtener_firmantes_acta(meta_g)

        elements_gen.append(Paragraph("HOSPITAL PROVINCIAL GENERAL DOCENTE VICENTE CORRAL MOSCOSO", t_style_g))
        elements_gen.append(Paragraph(f"ACTA OFICIAL DE DISPENSACIÓN Y CRUCE DE STOCK (FEFO) - Archivo: {esc(p_name_g)}", sub_style_g))
        elements_gen.append(Spacer(1, 4))
        elements_gen.append(Paragraph(f"<b>SERVICIO:</b> {esc(meta_g['servicio'])} &nbsp;&nbsp;|&nbsp;&nbsp; <b>EMISIÓN:</b> {ahora().strftime('%d/%m/%Y %H:%M')}", meta_style_g))
        elements_gen.append(Spacer(1, 4))

        table_data_g = [['Nro.', 'Código', 'Dispositivo Médico', 'Cant. Ap.', 'Lotes y Cantidades a Despachar', 'Fechas Caducidad', 'Stock']]
        for _, row_g in df_acta_g.iterrows():
            is_red_g = row_g['Alerta_Rojo'] or (row_g['Stock Bodega'] <= 0)
            c_s = cell_red_g if is_red_g else cell_style_g
            c_s_c = cell_red_center_g if is_red_g else cell_center_g
            
            table_data_g.append([
                str(row_g['Nro.']),
                Paragraph(esc(row_g['Código']), c_s_c),
                Paragraph(esc(row_g['Dispositivo Médico']), c_s),
                str(int(row_g['Cant. Aprobada'])),
                Paragraph(esc(row_g['Lotes y Cantidades a Despachar']), c_s),
                Paragraph(esc(row_g['Fechas de Caducidad']), c_s),
                Paragraph(f"{row_g['Stock Bodega']:,.0f}", c_s_c)
            ])

        t_g = Table(table_data_g, colWidths=[22, 50, 180, 38, 150, 75, 45])
        t_g.setStyle(TableStyle([
            ('BACKGROUND', (0,0), (-1,0), colors.HexColor('#1F4E78')),
            ('TEXTCOLOR', (0,0), (-1,0), colors.white),
            ('FONTNAME', (0,0), (-1,0), 'Helvetica-Bold'),
            ('FONTSIZE', (0,0), (-1,0), 7.5),
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ('VALIGN', (0,0), (-1,-1), 'MIDDLE'),
            ('BOTTOMPADDING', (0,0), (-1,0), 3),
            ('TOPPADDING', (0,0), (-1,0), 3),
            ('GRID', (0,0), (-1,-1), 0.5, colors.lightgrey),
        ]))
        elements_gen.append(t_g)
        elements_gen.append(Spacer(1, 10))

        firma_data_g = [
            [
                Paragraph(f"<b>ELABORÓ / RECIBIDO:</b><br/><br/><br/>_________________________________<br/><b>{esc(firmantes_g['elaborado_por'])}</b>", sig_style_g),
                Paragraph(f"<b>ENTREGADO BODEGA:</b><br/><br/><br/>_________________________________<br/><b>{esc(firmantes_g['entregado_por'])}</b>", sig_style_g),
                Paragraph(f"<b>VALIDÓ / AUTORIZÓ:</b><br/><br/><br/>_________________________________<br/><b>{esc(firmantes_g['validado_por'])}</b>", sig_style_g)
            ]
        ]
        t_firmas_g = Table(firma_data_g, colWidths=[185, 185, 185])
        t_firmas_g.setStyle(TableStyle([
            ('ALIGN', (0,0), (-1,-1), 'CENTER'),
            ('VALIGN', (0,0), (-1,-1), 'TOP'),
            ('LEFTPADDING', (0,0), (-1,-1), 4),
            ('RIGHTPADDING', (0,0), (-1,-1), 4),
        ]))
        elements_gen.append(t_firmas_g)

        if i < len(metadata_list) - 1:
            elements_gen.append(PageBreak())

    doc_gen.build(elements_gen)
    pdf_gen_bytes.seek(0)
    return pdf_gen_bytes.getvalue()

def validar_columnas(df, requeridas, nombre_archivo):
    faltan = [c for c in requeridas if c not in df.columns]
    if faltan:
        st.error(f"❌ En el archivo **{nombre_archivo}** faltan las columnas: **{', '.join(faltan)}**. "
                 f"Columnas encontradas: {', '.join(map(str, df.columns))}")
        return False
    return True


def _cmap_tounicode(font):
    """Construye el mapa código→carácter desde el /ToUnicode de una fuente."""
    mapa = {}
    try:
        data = font.get_object()['/ToUnicode'].get_object().get_data().decode('latin-1', errors='ignore')
    except Exception:
        return mapa
    for bloque in re.findall(r'beginbfchar(.*?)endbfchar', data, re.S):
        for a, b in re.findall(r'<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>', bloque):
            try:
                mapa[int(a, 16)] = bytes.fromhex(b).decode('utf-16-be', errors='ignore')
            except Exception:
                pass
    for bloque in re.findall(r'beginbfrange(.*?)endbfrange', data, re.S):
        for a, b, c in re.findall(r'<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>\s*<([0-9A-Fa-f]+)>', bloque):
            ini, fin, dst = int(a, 16), int(b, 16), int(c, 16)
            for k in range(ini, min(fin, ini + 500) + 1):
                mapa[k] = chr(dst + (k - ini))
    return mapa

def _textos_de_stream(obj, profundidad=0):
    """Extrae los textos de un stream de apariencia PDF (sello de firma), incluyendo XObjects anidados
    y fuentes con codificación Identity-H (como las de FirmaEC)."""
    textos = []
    if profundidad > 5 or obj is None:
        return textos
    try:
        obj = obj.get_object()
    except Exception:
        pass
    try:
        data = obj.get_data().decode('latin-1', errors='ignore')
    except Exception:
        data = ''
    fuentes = {}
    try:
        res = obj.get('/Resources')
        res = res.get_object() if res is not None else {}
        for k, f in (res.get('/Font') or {}).items():
            fo = f.get_object()
            fuentes[k] = (_cmap_tounicode(fo) if '/ToUnicode' in fo else {}, str(fo.get('/Subtype', '')) == '/Type0')
    except Exception:
        res = {}
    fuente_actual = (None, False)
    for m in re.finditer(r'(/[A-Za-z0-9_.+-]+)\s+[\d.]+\s+Tf|<([0-9A-Fa-f\s]+)>\s*Tj|\(((?:\\.|[^\\)])*)\)\s*Tj', data):
        if m.group(1):
            fuente_actual = fuentes.get(m.group(1), (None, False))
        elif m.group(2) is not None:
            h = re.sub(r'\s', '', m.group(2))
            mapa, doble = fuente_actual
            paso = 4 if (doble or len(h) % 4 == 0) else 2
            txt = ''
            for i in range(0, len(h) - paso + 1, paso):
                cod = int(h[i:i + paso], 16)
                txt += mapa.get(cod, chr(cod) if mapa == {} or mapa is None else '') if mapa is not None else chr(cod)
            textos.append(txt)
        elif m.group(3) is not None:
            textos.append(re.sub(r'\\([()\\])', r'\1', m.group(3)))
    try:
        for k, x in (res.get('/XObject') or {}).items():
            textos += _textos_de_stream(x, profundidad + 1)
    except Exception:
        pass
    return textos

def extraer_firmas_electronicas_pdf(pdf_bytes):
    """Lee las firmas electrónicas (FirmaEC) del PDF.
    Devuelve los nombres ordenados de izquierda a derecha (izquierda = Elaborado, derecha = Validado)."""
    encontrados = []
    try:
        reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    except Exception:
        return []
    for n_pag, page in enumerate(reader.pages):
        try:
            annots = page.get('/Annots') or []
        except Exception:
            annots = []
        for a in annots:
            try:
                a = a.get_object()
                es_firma = a.get('/FT') == '/Sig' or (a.get('/Parent') and a['/Parent'].get_object().get('/FT') == '/Sig')
                if not es_firma:
                    continue
                rect = [float(x) for x in a.get('/Rect', [0, 0, 0, 0])]
                nombre = ''
                # 1) Texto visible del sello ("Firmado electrónicamente por: NOMBRE")
                ap = a.get('/AP')
                if ap:
                    txt = ' '.join(_textos_de_stream(ap.get_object().get('/N')))
                    txt = re.sub(r'\s+', ' ', txt)
                    m = re.search(r'Firmado\s+electr\S*\s+por\s*:?\s*(.+)', txt, re.IGNORECASE)
                    if m:
                        nombre = m.group(1)
                # 2) Nombre guardado en la firma digital
                if not nombre:
                    v = a.get('/V') or (a['/Parent'].get_object().get('/V') if a.get('/Parent') else None)
                    if v:
                        nombre = str(v.get_object().get('/Name', '') or '')
                nombre = re.sub(r'(?i)validar\s+.*', '', nombre)
                nombre = re.sub(r'[^A-Za-zÁÉÍÓÚÑáéíóúñ\s]', ' ', nombre)
                nombre = re.sub(r'\s+', ' ', nombre).strip().upper()
                if len(nombre.split()) >= 2:
                    encontrados.append((n_pag, -rect[1] if False else 0, rect[0], nombre))
            except Exception:
                continue
    encontrados.sort(key=lambda x: (x[0], x[2]))
    nombres = []
    for *_, nom in encontrados:
        if nom not in nombres:
            nombres.append(nom)
    return nombres

def procesar_cruce_hospitalario_lote(lista_pdfs, excel_lotes_bytes, excel_unificado_bytes, firmantes_custom=None, descuento_secuencial=True):
    try:
        df_lotes = cargar_excel_seguro(excel_lotes_bytes, columna_clave="Producto")
        df_unificado = cargar_excel_seguro(excel_unificado_bytes, columna_clave="Producto")
        if not validar_columnas(df_lotes, ['Producto', 'Lote', 'F. Cad', 'Existen'], "Excel de Lotes"):
            return None, None, None
        if not validar_columnas(df_unificado, ['Producto'], "Excel Unificado"):
            return None, None, None

        # Nombres de archivo duplicados: se les agrega un sufijo para no mezclarlos
        vistos = {}
        lista_unica = []
        for nombre, data in lista_pdfs:
            vistos[nombre] = vistos.get(nombre, 0) + 1
            if vistos[nombre] > 1:
                base, ext = (nombre.rsplit('.', 1) + [''])[:2]
                nombre = f"{base} ({vistos[nombre]}).{ext}" if ext else f"{nombre} ({vistos[nombre]})"
            lista_unica.append((nombre, data))
        lista_pdfs = lista_unica

        df_lotes = df_lotes[df_lotes['Producto'].notna() & (df_lotes['Producto'].astype(str).str.strip() != '')].copy()
        df_lotes = df_lotes[df_lotes['Lote'].notna() & (df_lotes['Lote'].astype(str).str.strip() != '')].copy()
        df_unificado = df_unificado[df_unificado['Producto'].notna() & (df_unificado['Producto'].astype(str).str.strip() != '')].copy()

        st.session_state['df_lotes_raw'] = df_lotes
        st.session_state['df_unif_raw'] = df_unificado

        df_lotes['Producto'] = df_lotes['Producto'].astype(str).str.strip()
        df_lotes['Lote'] = df_lotes['Lote'].astype(str).str.strip()
        df_lotes['Existen'] = pd.to_numeric(df_lotes['Existen'], errors='coerce').fillna(0.0)
        df_unificado['Producto'] = df_unificado['Producto'].astype(str).str.strip()

        df_lotes['clean_name'] = df_lotes['Producto'].apply(clean_exact)
        df_unificado['clean_name'] = df_unificado['Producto'].apply(clean_exact)

        # Normalizar la fecha de caducidad (sin hora) antes de agrupar
        _fc = df_lotes['F. Cad']
        _fn = pd.to_numeric(_fc, errors='coerce')
        _fdt = pd.to_datetime(_fn.where(_fn > 20000), unit='D', origin='1899-12-30', errors='coerce').fillna(
            pd.to_datetime(_fc.where(_fn.isna()), errors='coerce', dayfirst=True))
        df_lotes['F. Cad'] = _fdt.dt.strftime('%d/%m/%Y').where(_fdt.notna(), _fc.astype(str))
        df_lotes_grouped = df_lotes.groupby(['clean_name', 'Lote', 'F. Cad'], as_index=False)['Existen'].sum()
        # Acepta fechas como texto dd/mm/aaaa o como número de serie de Excel
        _num = pd.to_numeric(df_lotes_grouped['F. Cad'], errors='coerce')
        df_lotes_grouped['F. Cad DT'] = pd.to_datetime(_num.where(_num > 20000), unit='D', origin='1899-12-30', errors='coerce').fillna(
            pd.to_datetime(df_lotes_grouped['F. Cad'].where(_num.isna()), errors='coerce', dayfirst=True)).dt.floor('D')
        # Excluir lotes vencidos (FEFO nunca despacha caducados)
        hoy = pd.Timestamp(ahora().date())
        vencidos = df_lotes_grouped[df_lotes_grouped['F. Cad DT'].notna() & (df_lotes_grouped['F. Cad DT'] < hoy) & (df_lotes_grouped['Existen'] > 0)]
        st.session_state['df_lotes_vencidos'] = vencidos.copy()
        df_lotes_grouped = df_lotes_grouped[~df_lotes_grouped.index.isin(vencidos.index)]
        df_lotes_grouped = df_lotes_grouped.sort_values(by=['clean_name', 'F. Cad DT'], ascending=[True, True], na_position='last')

        map_nombres = df_lotes[['clean_name', 'Producto']].drop_duplicates(subset=['clean_name']).set_index('clean_name')['Producto'].to_dict()
        df_lotes_grouped['Producto'] = df_lotes_grouped['clean_name'].map(map_nombres)

        stock_disponible_dict = {}
        for _, row in df_lotes_grouped.iterrows():
            key = (row['clean_name'], row['Lote'], row['F. Cad'])
            stock_disponible_dict[key] = float(row['Existen']) if pd.notna(row['Existen']) else 0.0

        nombres_servicios_raw = []
        for idx_pdf, (nombre_pdf, pdf_bytes) in enumerate(lista_pdfs):
            es_excel = nombre_pdf.lower().endswith(('.xlsx', '.xls'))
            pdf_text = ""
            base_servicio = f"SERVICIO {idx_pdf + 1}"

            if es_excel:
                _, serv_xl = extraer_items_pedido_excel(pdf_bytes, nombre_pdf)
                if serv_xl:
                    base_servicio = serv_xl
            else:
                try:
                    reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
                    for page in reader.pages:
                        text_page = page.extract_text()
                        if text_page:
                            pdf_text += text_page + "\n"
                except Exception:
                    pdf_text = ""

                match_serv = re.search(r'Servicio\s*[:]\s*([^\r\n]+)', pdf_text, re.IGNORECASE)
                if match_serv:
                    raw_serv = match_serv.group(1).strip()
                    for stop_word in ['FECHA', 'NRO', 'VERSIÓN', 'VERSION', 'CÓDIGO', 'CODIGO']:
                        if stop_word in raw_serv.upper():
                            raw_serv = raw_serv.upper().split(stop_word)[0].strip()
                    if len(raw_serv) > 1:
                        base_servicio = raw_serv.upper().strip()

            nombres_servicios_raw.append((idx_pdf, nombre_pdf, pdf_bytes, base_servicio, pdf_text))

        conteo_servicios = {}
        asignaciones_servicios = []
        for idx_pdf, nombre_pdf, pdf_bytes, base_serv, pdf_text in nombres_servicios_raw:
            conteo_servicios[base_serv] = conteo_servicios.get(base_serv, 0) + 1
            freq = conteo_servicios[base_serv]
            if freq == 1:
                serv_final = base_serv
            else:
                serv_final = f"{base_serv} ({freq})"
            asignaciones_servicios.append((idx_pdf, nombre_pdf, pdf_bytes, serv_final, pdf_text))

        stock_original_dict = dict(stock_disponible_dict)
        todos_los_resultados = []
        metadata_actas = [] 
        productos_pedidos_set = set()

        for idx_pdf, nombre_pdf, pdf_bytes, servicio_nombre, pdf_text in asignaciones_servicios:
            if not descuento_secuencial:
                stock_disponible_dict = dict(stock_original_dict)
            # Primero: firmas electrónicas reales del pedido (FirmaEC)
            firmantes_encontrados = [] if nombre_pdf.lower().endswith(('.xlsx', '.xls')) else extraer_firmas_electronicas_pdf(pdf_bytes)
            texto_plano_continuo = re.sub(r'[\r\n]+', ' ', pdf_text)
            matches_firma = [] if len(firmantes_encontrados) >= 2 else re.finditer(r'(?:Firmado\s+electr[oó]nicamente\s+por|por\s*[:])\s*([A-ZÁÉÍÓÚÑ\s]{5,50})', texto_plano_continuo, re.IGNORECASE)
            for m in matches_firma:
                candidato = m.group(1).strip()
                palabras = [w for w in candidato.split() if w.isalpha() and len(w) > 1 and w.upper() not in ['VALIDAR', 'UNICAMENTE', 'FIRMAEC', 'TIME', 'STAMPING', 'SECURITY', 'DATA', 'QR', 'POR', 'DE', 'DEL', 'LA', 'LAS', 'LOS', 'EL', 'Y']]
                if len(palabras) >= 2:
                    nombre_valido = " ".join(palabras[:4]).upper()
                    if nombre_valido not in firmantes_encontrados:
                        firmantes_encontrados.append(nombre_valido)

            if len(firmantes_encontrados) < 2:
                for linea in pdf_text.split('\n'):
                    l_up = linea.strip().upper()
                    if any(n in l_up for n in ['CANTOS ESPINOZA', 'DELEG SARI', 'YUQUILIMA PUMA', 'CABRERA ZENTENO', 'ROJAS BURI']):
                        if l_up not in firmantes_encontrados:
                            firmantes_encontrados.append(l_up)

            elaborado_por = firmantes_encontrados[0] if len(firmantes_encontrados) > 0 else "RESPONSABLE DE SERVICIO"
            validado_por = firmantes_encontrados[1] if len(firmantes_encontrados) > 1 else ("DANIEL GUILLERMO DELEG SARI" if "EMERGENCIA" in servicio_nombre.upper() else "XIMENA KARINA CABRERA ZENTENO")
            entregado_por = "GUARDALMACÉN / DESPACHADOR"

            if firmantes_custom:
                if isinstance(firmantes_custom, dict):
                    if nombre_pdf in firmantes_custom and isinstance(firmantes_custom[nombre_pdf], dict):
                        cfg = firmantes_custom[nombre_pdf]
                        elaborado_por = cfg.get('elaborado_por', elaborado_por)
                        validado_por = cfg.get('validado_por', validado_por)
                        entregado_por = cfg.get('entregado_por', entregado_por)
                    elif any(k in firmantes_custom for k in ['elaborado_por', 'validado_por', 'entregado_por']):
                        elaborado_por = firmantes_custom.get('elaborado_por', elaborado_por)
                        validado_por = firmantes_custom.get('validado_por', validado_por)
                        entregado_por = firmantes_custom.get('entregado_por', entregado_por)

            if nombre_pdf.lower().endswith(('.xlsx', '.xls')):
                items_extraidos, _ = extraer_items_pedido_excel(pdf_bytes, nombre_pdf)
            else:
                items_extraidos = extraer_items_pedido_pdf(pdf_text)

            if not items_extraidos:
                items_extraidos.append({
                    'Nro.': 1,
                    'Dispositivo Médico': f'ADVERTENCIA: REVISAR ARCHIVO {nombre_pdf}',
                    'Presentación Pedido': '',
                    'Cantidades Solicitadas': 0,
                    'Cantidades Aprobadas': 0
                })

            df_pdf = pd.DataFrame(items_extraidos)
            df_pdf['Nro.'] = range(1, len(df_pdf) + 1)
            df_pdf['clean_name'] = df_pdf['Dispositivo Médico'].apply(clean_exact)

            for _, pdf_row in df_pdf.iterrows():
                p_name_raw = pdf_row['clean_name']
                productos_pedidos_set.add(p_name_raw)
                cant_pendiente = pdf_row['Cantidades Aprobadas']
                
                match_unif, _ = buscar_producto_inteligente(p_name_raw, df_unificado, df_lotes_grouped)
                match_lotes_directo = df_lotes[df_lotes['clean_name'] == p_name_raw]

                if not match_unif.empty or not match_lotes_directo.empty:
                    ref_df = match_unif if not match_unif.empty else match_lotes_directo
                    codigo = ref_df.iloc[0].get('Código', ref_df.iloc[0].get('Codigo', 'SIN-CODIGO'))
                    sku = ref_df.iloc[0].get('SKU', ref_df.iloc[0].get('Sku', ref_df.iloc[0].get('SKU.', 'SIN-SKU')))
                    
                    presentacion = "N/A"
                    for col_p in ['Presentacion', 'PRESENTACION', 'Presentación', 'PRESENTACIÓN']:
                        if col_p in ref_df.columns:
                            val_p = ref_df.iloc[0][col_p]
                            if pd.notna(val_p) and str(val_p).strip():
                                presentacion = str(val_p).strip()
                                break
                    if presentacion == "N/A" and not match_lotes_directo.empty:
                        for col_p in ['Presentacion', 'PRESENTACION', 'Presentación', 'PRESENTACIÓN']:
                            if col_p in match_lotes_directo.columns:
                                val_p = match_lotes_directo.iloc[0][col_p]
                                if pd.notna(val_p) and str(val_p).strip():
                                    presentacion = str(val_p).strip()
                                    break

                    if not match_unif.empty:
                        cols_bod = [c for c in match_unif.columns if 'BOD' in str(c).upper() and 'FARM' in str(c).upper()]
                        cols_tot = [c for c in match_unif.columns if 'TOTAL' in str(c).upper()]
                        cols_posibles = cols_bod + cols_tot + [c for c in match_unif.columns if any(w in str(c).upper() for w in ['BOD', 'FARM', 'STOCK', 'EXIST', 'TOTAL'])]
                        col_bodega = cols_posibles[0] if cols_posibles else match_unif.columns[-1]
                        stock_bodega = pd.to_numeric(match_unif.iloc[0][col_bodega], errors='coerce')
                        if pd.isna(stock_bodega):
                            stock_bodega = 0.0
                    else:
                        stock_bodega = float(match_lotes_directo['Existen'].sum())
                else:
                    codigo = 'SIN-CODIGO'
                    sku = 'SIN-SKU'
                    presentacion = 'N/A'
                    stock_bodega = 0.0

                _, matched_key_lotes = buscar_producto_inteligente(p_name_raw, df_lotes_grouped.drop_duplicates(subset=['clean_name']), df_lotes_grouped)
                lotes_prod = df_lotes_grouped[df_lotes_grouped['clean_name'] == matched_key_lotes]

                if float(stock_bodega) <= 0 and not lotes_prod.empty:
                    stock_bodega = float(lotes_prod['Existen'].sum())
                if lotes_prod.empty:
                    item_data = {
                        'PDF Origen': nombre_pdf,
                        'Servicio': servicio_nombre,
                        'Nro.': pdf_row['Nro.'],
                        'Código': str(codigo),
                        'SKU': str(sku),
                        'Presentación': str(presentacion),
                        'Dispositivo Médico': pdf_row['Dispositivo Médico'],
                        'Cant. Solicitada': pdf_row['Cantidades Solicitadas'],
                        'Cant. Aprobada': pdf_row['Cantidades Aprobadas'],
                        'Lotes y Cantidades a Despachar': 'SIN LOTE DISPONIBLE (0 unids)',
                        'Fechas de Caducidad': 'S/F',
                        'Stock Bodega': float(stock_bodega),
                        'Alerta_Rojo': True
                    }
                else:
                    lotes_info = []
                    fechas_info = []
                    for _, l_row in lotes_prod.iterrows():
                        if cant_pendiente <= 0:
                            break
                        key = (matched_key_lotes, l_row['Lote'], l_row['F. Cad'])
                        disp_lote = stock_disponible_dict.get(key, 0.0)
                        if disp_lote <= 0:
                            continue
                        if disp_lote >= cant_pendiente:
                            cant_a_usar = cant_pendiente
                            stock_disponible_dict[key] -= cant_pendiente  
                            cant_pendiente = 0
                        else:
                            cant_a_usar = disp_lote
                            stock_disponible_dict[key] = 0  
                            cant_pendiente -= disp_lote
                        
                        lotes_info.append(f"{l_row['Lote']} ({int(cant_a_usar)} unids)")
                        fecha_fmt = l_row['F. Cad DT'].strftime('%d/%m/%Y') if pd.notna(l_row['F. Cad DT']) else str(l_row['F. Cad'])
                        fechas_info.append(f"{l_row['Lote']}: {fecha_fmt}")
                    
                    if cant_pendiente > 0:
                        lotes_info.append(f"FALTAN ({int(cant_pendiente)} unids)")
                        fechas_info.append("STOCK INSUFICIENTE")
                        
                    lotes_crudos_str = " / ".join(lotes_info)
                    lotes_consolidados_str = consolidar_lotes_texto(lotes_crudos_str)
                        
                    item_data = {
                        'PDF Origen': nombre_pdf,
                        'Servicio': servicio_nombre,
                        'Nro.': pdf_row['Nro.'],
                        'Código': str(codigo),
                        'SKU': str(sku),
                        'Presentación': str(presentacion),
                        'Dispositivo Médico': pdf_row['Dispositivo Médico'],
                        'Cant. Solicitada': pdf_row['Cantidades Solicitadas'],
                        'Cant. Aprobada': pdf_row['Cantidades Aprobadas'],
                        'Lotes y Cantidades a Despachar': lotes_consolidados_str,
                        'Fechas de Caducidad': " / ".join(fechas_info),
                        'Stock Bodega': float(stock_bodega),
                        'Alerta_Rojo': False
                    }
                
                todos_los_resultados.append(item_data)

            metadata_actas.append({
                'nombre_pdf': nombre_pdf,
                'servicio': servicio_nombre,
                'elaborado_por': elaborado_por,
                'validado_por': validado_por,
                'entregado_por': entregado_por
            })

        st.session_state['productos_pedidos_set'] = productos_pedidos_set
        st.session_state['metadata_actas_store'] = metadata_actas

        # CONSTRUCCIÓN DE LA TABLA LOTES FEFO FILTRADA
        lista_lotes_fefo_view = []
        df_lotes_filtrados = df_lotes_grouped[df_lotes_grouped['clean_name'].isin(productos_pedidos_set)]

        for idx_l, row_l in df_lotes_filtrados.iterrows():
            key_l = (row_l['clean_name'], row_l['Lote'], row_l['F. Cad'])
            inicial_val = float(row_l['Existen']) if pd.notna(row_l['Existen']) else 0.0
            restante_val = stock_disponible_dict.get(key_l, 0.0)
            
            f_cad_str = row_l['F. Cad DT'].strftime('%d/%m/%Y') if pd.notna(row_l['F. Cad DT']) else str(row_l['F. Cad'])
            
            if restante_val <= 0:
                estado_din = f"Consumido en Lote ({int(inicial_val)})"
            else:
                estado_din = "Disponible"

            lista_lotes_fefo_view.append({
                '#': len(lista_lotes_fefo_view) + 1,
                'PRODUCTO (NORMALIZADO)': str(row_l['Producto']).upper(),
                'LOTE': str(row_l['Lote']),
                'FECHA DE CADUCIDAD': f_cad_str,
                'EXISTENCIAS INICIALES': int(inicial_val),
                'STOCK RESTANTE POST-LOTE': int(restante_val),
                'ESTADO DINÁMICO': estado_din,
                'clean_name': row_l['clean_name']
            })

        df_lotes_fefo_final = pd.DataFrame(lista_lotes_fefo_view)
        st.session_state['df_lotes_fefo_view'] = df_lotes_fefo_final

        df_final = pd.DataFrame(todos_los_resultados)
        if df_final.empty:
            return None, None, None

        # MATRIZ EXCEL
        output_excel = io.BytesIO()
        wb = Workbook()
        ws = wb.active
        ws.title = "ConsolidadoPedidos"

        servicios_unicos = sorted(df_final['Servicio'].unique())
        
        header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        red_fill = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")
        red_font = Font(name="Calibri", size=11, bold=True, color="C00000")
        normal_font = Font(name="Calibri", size=11)
        border_thin = Border(left=Side(style='thin', color='D9D9D9'), right=Side(style='thin', color='D9D9D9'), top=Side(style='thin', color='D9D9D9'), bottom=Side(style='thin', color='D9D9D9'))

        ws.append([f"DETALLE DE PEDIDOS Y LOTES ASIGNADOS POR SERVICIO (Generado el {ahora().strftime('%Y-%m-%d')})"])
        ws.cell(row=1, column=1).font = Font(name="Calibri", size=12, bold=True, color="1F4E78")
        ws.append([]) 

        headers_matriz = ['DISPOSITIVO / INSUMO', 'CÓDIGO', 'SKU', 'PRESENTACIÓN', 'STOCK BODEGA', 'LOTE Y CADUCIDAD ASIGNADA (FEFO)'] + servicios_unicos + ['TOTAL APROBADO']
        ws.append(headers_matriz)

        for col_num, _ in enumerate(headers_matriz, 1):
            cell = ws.cell(row=3, column=col_num)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

        productos_unicos = df_final[['Código', 'SKU', 'Presentación', 'Dispositivo Médico', 'Stock Bodega']].drop_duplicates(subset=['Dispositivo Médico'])
        productos_unicos = productos_unicos.sort_values(by='Dispositivo Médico', ascending=True)

        for idx, p_row in productos_unicos.iterrows():
            prod_nombre = p_row['Dispositivo Médico']
            prod_codigo = p_row['Código']
            prod_sku = p_row['SKU']
            prod_pres = p_row['Presentación']
            prod_stock = p_row['Stock Bodega']
            
            df_prod_all = df_final[df_final['Dispositivo Médico'] == prod_nombre]
            
            lotes_brutos_totales = " / ".join(df_prod_all['Lotes y Cantidades a Despachar'].dropna().astype(str))
            lotes_str = consolidar_lotes_texto(lotes_brutos_totales)

            fila_datos = [prod_nombre, prod_codigo, prod_sku, prod_pres, prod_stock, lotes_str]
            
            total_aprob_prod = 0
            for serv in servicios_unicos:
                match_serv = df_prod_all[df_prod_all['Servicio'] == serv]
                if not match_serv.empty:
                    cant = match_serv['Cant. Aprobada'].sum()
                    fila_datos.append(cant)
                    total_aprob_prod += cant
                else:
                    fila_datos.append("")
            
            fila_datos.append(total_aprob_prod)
            ws.append(fila_datos)

            current_row = ws.max_row
            is_alert = (prod_stock <= 0) or ('FALTAN' in lotes_str) or ('SIN LOTE' in lotes_str) or ('REVISAR' in prod_nombre)

            for col_num in range(1, len(headers_matriz) + 1):
                cell = ws.cell(row=current_row, column=col_num)
                cell.border = border_thin
                if is_alert:
                    cell.fill = red_fill
                    cell.font = red_font
                else:
                    cell.font = normal_font

        wb.save(output_excel)
        output_excel.seek(0)

        output_pdf_bytes = generar_pdf_consolidado_actualizado(metadata_actas, df_final)

        return output_excel.getvalue(), output_pdf_bytes, df_final
    except Exception as e:
        st.error(f"Error interno en el procesamiento: {e}")
        return None, None, None



# ==========================================
# MÓDULO ROTACIÓN: LECTURA DE LOS 4 ARCHIVOS Y CÁLCULOS
# ==========================================
def leer_excel_crudo(file_bytes):
    """Lee .xls (incluso los exportados por Medisys con estructura dañada) o .xlsx sin encabezado."""
    try:
        import xlrd
        import xlrd.book as _xb
        if not getattr(_xb.Book, "_parche_fefo", False):
            _orig = _xb.Book.handle_externsheet
            def _seguro(self, data):
                try:
                    _orig(self, data)
                except Exception:
                    pass
            _xb.Book.handle_externsheet = _seguro
            _xb.Book._parche_fefo = True
        for _intento in range(3):   # reintento: archivos grandes pueden fallar por memoria temporal
            try:
                wb = xlrd.open_workbook(file_contents=file_bytes, ignore_workbook_corruption=True, logfile=io.StringIO(), on_demand=True)
                sh = wb.sheet_by_index(0)
                df_ = pd.DataFrame([sh.row_values(r) for r in range(sh.nrows)])
                wb.release_resources()
                del wb, sh
                return df_
            except MemoryError:
                continue
    except Exception:
        pass
    try:
        return pd.read_excel(io.BytesIO(file_bytes), header=None)
    except Exception:
        return pd.DataFrame()

def tabla_con_encabezado(df_raw, claves):
    """Busca la fila de encabezado (la que contiene todas las claves) y devuelve la tabla limpia."""
    if df_raw.empty:
        return pd.DataFrame()
    claves_up = [c.upper() for c in claves]
    for idx in range(min(len(df_raw), 40)):
        vals = [str(v).strip().upper() for v in df_raw.iloc[idx].values]
        if all(any(v == c or v.startswith(c) for v in vals) for c in claves_up):
            cols, usados = [], {}
            for i, v in enumerate(df_raw.iloc[idx].values):
                n = str(v).strip() or f"_vacia_{i}"
                usados[n] = usados.get(n, 0) + 1
                cols.append(n if usados[n] == 1 else f"{n}_{usados[n]}")
            df = df_raw.iloc[idx + 1:].copy()
            df.columns = cols
            df = df[[c for c in cols if not c.startswith("_vacia_")]]
            return df.reset_index(drop=True)
    return pd.DataFrame()

def a_fecha(serie):
    """Convierte números de serie de Excel o textos dd/mm/aaaa a fecha."""
    num = pd.to_numeric(serie, errors='coerce')
    f_num = pd.to_datetime(num, unit='D', origin='1899-12-30', errors='coerce')
    f_txt = pd.to_datetime(serie.where(num.isna()), errors='coerce', dayfirst=True)
    return f_num.fillna(f_txt).dt.floor('D')

def periodo_reporte(df_raw):
    """Lee 'Desde: d/m/aaaa Hasta: d/m/aaaa' del encabezado del reporte."""
    for idx in range(min(len(df_raw), 15)):
        texto = " ".join(str(v) for v in df_raw.iloc[idx].values)
        m = re.search(r'Desde:\s*(\d{1,2}/\d{1,2}/\d{4}).*?Hasta:\s*(\d{1,2}/\d{1,2}/\d{4})', texto)
        if m:
            return (pd.to_datetime(m.group(1), dayfirst=True), pd.to_datetime(m.group(2), dayfirst=True))
    return None, None

def col_codigo(df):
    return next((c for c in df.columns if c.upper().startswith('CÓDIGO') or c.upper().startswith('CODIGO')), None)

def cargar_archivos_rotacion(b_consumo, b_existencias, b_ingresos, b_unificado):
    errores = []
    raw_c = leer_excel_crudo(b_consumo)
    raw_e = leer_excel_crudo(b_existencias)
    raw_i = leer_excel_crudo(b_ingresos)
    raw_u = leer_excel_crudo(b_unificado)

    cons = tabla_con_encabezado(raw_c, ['Tipo Egreso', 'Producto', 'Cantidad', 'Fecha'])
    exis = tabla_con_encabezado(raw_e, ['Codigo', 'Producto', 'Lote', 'F. Cad', 'Existen'])
    ingr = tabla_con_encabezado(raw_i, ['Tipo de Ingreso', 'Producto', 'Cantidad', 'Fecha'])
    unif = tabla_con_encabezado(raw_u, ['Código', 'Producto', 'Total'])

    for nombre, df in [("Consumo detallado", cons), ("Existencias en stock", exis),
                       ("Ingreso mensual", ingr), ("Reporte stock unificado", unif)]:
        if df.empty:
            errores.append(f"No se reconoció la estructura del archivo **{nombre}**. ¿Lo subió en la casilla correcta?")
    if errores:
        return None, errores

    desde, hasta = periodo_reporte(raw_c)

    # --- Consumo ---
    cons = cons.rename(columns={col_codigo(cons): 'Codigo', 'Tipo Egreso': 'Tipo'})
    cons = cons[cons['Codigo'].astype(str).str.strip() != ''].copy()
    cons['Codigo'] = cons['Codigo'].astype(str).str.strip()
    cons['Cantidad'] = pd.to_numeric(cons['Cantidad'], errors='coerce').fillna(0)
    cons['Fecha'] = a_fecha(cons['Fecha'])
    cons['Tipo'] = cons['Tipo'].astype(str).str.strip().str.upper()
    col_dep = next((c for c in cons.columns if c.upper().startswith('DEPARTAMENTO')), None)
    cons['Servicio'] = cons[col_dep].astype(str).str.strip() if col_dep else ''

    # --- Existencias por lote ---
    exis = exis.rename(columns={col_codigo(exis): 'Codigo'})
    exis = exis[exis['Codigo'].astype(str).str.strip() != ''].copy()
    exis['Codigo'] = exis['Codigo'].astype(str).str.strip()
    exis['Existen'] = pd.to_numeric(exis['Existen'], errors='coerce').fillna(0)
    exis['Costo'] = pd.to_numeric(exis.get('Costo'), errors='coerce').fillna(0) if 'Costo' in exis else 0
    exis['F. Cad'] = a_fecha(exis['F. Cad'])
    # Lotes repetidos (mismo código + mismo lote): se suman cantidad y valor
    exis['Lote'] = exis['Lote'].astype(str).str.strip()
    exis['Valor_Total'] = pd.to_numeric(exis['Total'], errors='coerce').fillna(exis['Existen'] * exis['Costo']) if 'Total' in exis else exis['Existen'] * exis['Costo']
    filas_antes = len(exis)
    exis = (exis.groupby(['Codigo', 'Lote'], as_index=False)
                .agg(Producto=('Producto', 'first'), **{'F. Cad': ('F. Cad', 'min')},
                     Existen=('Existen', 'sum'), Valor_Total=('Valor_Total', 'sum')))
    exis['Costo'] = (exis['Valor_Total'] / exis['Existen'].where(exis['Existen'] > 0)).fillna(0)
    lotes_fusionados = filas_antes - len(exis)

    # --- Ingresos ---
    ingr = ingr.rename(columns={col_codigo(ingr): 'Codigo', 'Tipo de Ingreso': 'Tipo'})
    ingr = ingr[ingr['Codigo'].astype(str).str.strip() != ''].copy()
    ingr['Codigo'] = ingr['Codigo'].astype(str).str.strip()
    ingr['Cantidad'] = pd.to_numeric(ingr['Cantidad'], errors='coerce').fillna(0)
    ingr['Fecha'] = a_fecha(ingr['Fecha'])
    ingr['Tipo'] = ingr['Tipo'].astype(str).str.strip().str.upper()

    # --- Unificado ---
    unif = unif.rename(columns={col_codigo(unif): 'Codigo'})
    unif = unif[unif['Codigo'].astype(str).str.strip() != ''].copy()
    unif['Codigo'] = unif['Codigo'].astype(str).str.strip()
    # Solo interesa el stock de BODEGA (BOD FARM MEDICINAS Y PROC.MEDICOS)
    col_bod = next((c for c in unif.columns if c.upper().startswith('BOD FARM')), None)
    if col_bod is None:
        return None, ["En el **Reporte stock unificado** no se encontró la columna **BOD FARM MEDICINAS Y PROC.MEDICOS**."]
    unif['Stock Total'] = pd.to_numeric(unif[col_bod], errors='coerce').fillna(0)

    if desde is None:
        desde = cons['Fecha'].min()
    if hasta is None:
        hasta = cons['Fecha'].max()

    return {'consumo': cons, 'existencias': exis, 'ingresos': ingr, 'unificado': unif,
            'desde': desde, 'hasta': hasta, 'lotes_fusionados': lotes_fusionados}, []

def calcular_rotacion(datos, tipos_consumo, dias_sin_rot, meses_baja, meses_riesgo):
    cons, exis, ingr, unif = datos['consumo'], datos['existencias'], datos['ingresos'], datos['unificado']
    hasta = datos['hasta'] + pd.Timedelta(days=1)
    desde = datos['desde']
    dias_periodo = max((hasta - desde).days, 1)
    meses_periodo = dias_periodo / 30.4

    c_real = cons[cons['Tipo'].isin(tipos_consumo)]
    g_cons = c_real.groupby('Codigo').agg(Consumo_Periodo=('Cantidad', 'sum'),
                                          Ultimo_Egreso=('Fecha', 'max'),
                                          Servicios=('Servicio', lambda s: s.nunique())).reset_index()
    g_ing = ingr.groupby('Codigo').agg(Ultimo_Ingreso=('Fecha', 'max'),
                                       Total_Ingresado=('Cantidad', 'sum')).reset_index()
    exis_pos = exis[exis['Existen'] > 0]
    g_exis = exis_pos.groupby('Codigo').agg(Stock_Bodega=('Existen', 'sum'),
                                            Proxima_Caducidad=('F. Cad', 'min'),
                                            Lotes=('Lote', 'nunique')).reset_index()
    exis_pos = exis_pos.assign(Valor=exis_pos['Valor_Total'])
    g_val = exis_pos.groupby('Codigo')['Valor'].sum().reset_index(name='Valor_Stock')

    base = unif[['Codigo', 'Producto', 'Presentación', 'Stock Total']].copy() if 'Presentación' in unif else unif[['Codigo', 'Producto', 'Stock Total']].copy()
    base = base.merge(g_exis, on='Codigo', how='left').merge(g_val, on='Codigo', how='left')
    base = base.merge(g_cons, on='Codigo', how='left').merge(g_ing, on='Codigo', how='left')
    base['Consumo_Periodo'] = base['Consumo_Periodo'].fillna(0)
    base['Stock_Bodega'] = base['Stock_Bodega'].fillna(0)
    base['Valor_Stock'] = base['Valor_Stock'].fillna(0)
    base = base[base['Stock Total'] > 0].copy()

    base['Consumo_Mensual'] = (base['Consumo_Periodo'] / meses_periodo).round(1)
    base['Meses_Cobertura'] = (base['Stock Total'] / base['Consumo_Mensual'].where(base['Consumo_Mensual'] > 0)).round(1)
    base['Dias_Sin_Movimiento'] = (hasta - base['Ultimo_Egreso']).dt.days
    base['Dias_Sin_Movimiento'] = base['Dias_Sin_Movimiento'].fillna(dias_periodo).astype(int)
    dias_cob = (base['Meses_Cobertura'] * 30.4).where(base['Meses_Cobertura'] <= 1200)
    base['Fecha_Agotamiento'] = hasta + pd.to_timedelta(dias_cob, unit='D')

    sin_rot = base[base['Dias_Sin_Movimiento'] >= dias_sin_rot].sort_values('Valor_Stock', ascending=False)
    baja = base[(base['Dias_Sin_Movimiento'] < dias_sin_rot) & (base['Meses_Cobertura'] > meses_baja)].sort_values('Meses_Cobertura', ascending=False)

    # --- Tiempo de consumo por lote (FEFO): ¿se consumirá antes de caducar? ---
    tasa = base.set_index('Codigo')['Consumo_Mensual'].to_dict()
    nombres = base.set_index('Codigo')['Producto'].to_dict()
    filas = []
    for cod, lotes in exis_pos.sort_values(['Codigo', 'F. Cad']).groupby('Codigo'):
        t = tasa.get(cod, 0) / 30.4
        acumulado = 0.0
        for _, l in lotes.iterrows():
            dias_cad = (l['F. Cad'] - hasta).days if pd.notna(l['F. Cad']) else None
            inicio = acumulado
            acumulado += l['Existen']
            if t > 0:
                dias_fin = acumulado / t
                consumible = max(0.0, min(l['Existen'], t * dias_cad - inicio)) if dias_cad is not None else l['Existen']
            else:
                dias_fin = None
                consumible = 0.0
            riesgo = max(0.0, l['Existen'] - consumible) if dias_cad is not None else 0.0
            filas.append({
                'Codigo': cod, 'Producto': nombres.get(cod, l.get('Producto', '')), 'Lote': l['Lote'],
                'Caducidad': l['F. Cad'], 'Existen': int(l['Existen']),
                'Consumo Mensual': round(tasa.get(cod, 0), 1),
                'Días para caducar': dias_cad,
                'Días para consumirse': int(dias_fin) if dias_fin is not None else None,
                'Unidades en riesgo': int(round(riesgo)),
                'Valor en riesgo $': round(riesgo * float(l['Costo']), 2),
            })
    lotes_df = pd.DataFrame(filas)
    if not lotes_df.empty:
        def estado(r):
            if r['Días para caducar'] is not None and r['Días para caducar'] < 0:
                return "⛔ VENCIDO"
            if r['Unidades en riesgo'] > 0 and r['Días para caducar'] is not None and r['Días para caducar'] <= meses_riesgo * 30.4:
                return "🔴 RIESGO ALTO"
            if r['Unidades en riesgo'] > 0:
                return "🟠 RIESGO"
            return "🟢 SE CONSUME A TIEMPO"
        lotes_df['Estado'] = lotes_df.apply(estado, axis=1)
        lotes_df = lotes_df.sort_values(['Valor en riesgo $'], ascending=False)

    return {'base': base, 'sin_rot': sin_rot, 'baja': baja, 'lotes': lotes_df,
            'meses_periodo': meses_periodo}

def excel_rotacion(res, datos, lotes_enr=None):
    out = io.BytesIO()
    fmt_cols = {'Ultimo_Egreso': 'Último egreso', 'Ultimo_Ingreso': 'Último ingreso', 'Stock Total': 'Stock total (todas las bodegas)',
                'Stock_Bodega': 'Stock bodega principal', 'Proxima_Caducidad': 'Próxima caducidad', 'Valor_Stock': 'Valor stock $',
                'Consumo_Periodo': 'Consumo del período', 'Consumo_Mensual': 'Consumo mensual prom.',
                'Meses_Cobertura': 'Meses de cobertura', 'Dias_Sin_Movimiento': 'Días sin movimiento',
                'Fecha_Agotamiento': 'Fecha estimada de agotamiento', 'Total_Ingresado': 'Total ingresado'}
    with pd.ExcelWriter(out, engine='openpyxl') as w:
        for hoja, df in [('Sin Rotación', res['sin_rot']), ('Baja Rotación', res['baja']),
                         ('Tiempo de Consumo', res['base']), ('Riesgo por Lote', lotes_enr if lotes_enr is not None else res['lotes'])]:
            d = df.rename(columns=fmt_cols).copy()
            for c in d.columns:
                if pd.api.types.is_datetime64_any_dtype(d[c]):
                    d[c] = d[c].dt.strftime('%d/%m/%Y')
            d.to_excel(w, sheet_name=hoja, index=False, startrow=2)
            ws = w.sheets[hoja]
            ws.cell(row=1, column=1, value=f"{hoja.upper()} · Período {datos['desde']:%d/%m/%Y} - {datos['hasta']:%d/%m/%Y} · Generado {ahora():%d/%m/%Y %H:%M}").font = Font(bold=True, color="1F4E78", size=12)
            for cell in ws[3]:
                cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(wrap_text=True, horizontal='center')
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 16
            ws.column_dimensions['B'].width = 45
    out.seek(0)
    return out.getvalue()

def normalizar_lote(x):
    s = str(x).strip().upper()
    if s.endswith('.0') and s[:-2].isdigit():
        s = s[:-2]
    return s

def trazabilidad_lotes(datos):
    """Une cada lote en stock con su(s) ingreso(s): proveedor, tipo, cantidad, factura, fecha."""
    ingr = datos['ingresos'].copy()
    ingr['LoteN'] = ingr['Lote'].map(normalizar_lote)
    col_prov = next((c for c in ingr.columns if c.upper().startswith('PROVEEDOR')), None)
    col_fact = next((c for c in ingr.columns if 'FACTURA' in c.upper()), None)
    ingr['Proveedor'] = ingr[col_prov].astype(str).str.strip() if col_prov else ''
    ingr['Factura'] = ingr[col_fact].astype(str).str.strip() if col_fact else ''
    ingr['Precio'] = pd.to_numeric(ingr.get('Precio'), errors='coerce') if 'Precio' in ingr else None

    def unir(s):
        vals = [v for v in dict.fromkeys(str(x).strip() for x in s) if v and v.lower() != 'nan']
        return " / ".join(vals)

    agg = dict(Tipo_Ingreso=('Tipo', unir), Proveedor=('Proveedor', unir), Factura=('Factura', unir),
               Cant_Ingresada=('Cantidad', 'sum'), Fecha_Ingreso=('Fecha', 'min'), N_Ingresos=('Cantidad', 'size'))
    por_cod = ingr.groupby(['Codigo', 'LoteN']).agg(**agg).reset_index()
    por_lote = ingr.groupby('LoteN').agg(**agg).reset_index()
    return por_cod, por_lote

def enriquecer_lotes(lotes_df, datos, base):
    if lotes_df.empty:
        return lotes_df
    por_cod, por_lote = trazabilidad_lotes(datos)
    df = lotes_df.copy()
    df['LoteN'] = df['Lote'].map(normalizar_lote)
    df = df.merge(por_cod, on=['Codigo', 'LoteN'], how='left')
    # Si no coincide código + lote, se intenta solo por lote
    faltan = df['Proveedor'].isna()
    if faltan.any():
        alt = df.loc[faltan, ['LoteN']].merge(por_lote, on='LoteN', how='left')
        for c in ['Tipo_Ingreso', 'Proveedor', 'Factura', 'Cant_Ingresada', 'Fecha_Ingreso', 'N_Ingresos']:
            df.loc[faltan, c] = alt[c].values
    df['Origen trazabilidad'] = df['Proveedor'].isna().map({True: 'SIN REGISTRO DE INGRESO', False: 'OK'})
    for c in ['Tipo_Ingreso', 'Proveedor', 'Factura']:
        df[c] = df[c].fillna('SIN REGISTRO')
    df['Cant_Ingresada'] = df['Cant_Ingresada'].fillna(0)
    ref = df['Cant_Ingresada'].where(df['Cant_Ingresada'] > 0, df['Existen'])
    df['% Pérdida/Canje'] = (df['Unidades en riesgo'] / ref * 100).clip(upper=100).round(1)
    df['% Lote consumido'] = ((ref - df['Existen']) / ref * 100).clip(lower=0, upper=100).round(1)
    serv = base.set_index('Codigo')['Servicios'].to_dict() if 'Servicios' in base else {}
    df['Servicios que lo usan'] = df['Codigo'].map(serv).fillna(0).astype(int)

    def accion(r):
        if r['Estado'] == "⛔ VENCIDO":
            return "Dar de baja / gestionar canje inmediato"
        if r['Estado'] == "🔴 RIESGO ALTO":
            if any(t in str(r['Tipo_Ingreso']) for t in ['PROVEEDOR', 'COMPRA']):
                return "Solicitar CANJE al proveedor (Acuerdo 00015-2019)"
            if 'PRESTAMO' in str(r['Tipo_Ingreso']):
                return "Devolver préstamo o redistribuir a otra unidad"
            return "Redistribuir a otra unidad de la red / priorizar uso"
        if r['Estado'] == "🟠 RIESGO":
            return "Priorizar uso en servicios / monitorear mensual"
        return "Sin acción"
    df['Acción sugerida'] = df.apply(accion, axis=1)
    orden = ['Estado', 'Codigo', 'Producto', 'Lote', 'Caducidad', 'Días para caducar', 'Existen',
             'Cant_Ingresada', '% Lote consumido', 'Consumo Mensual', 'Días para consumirse',
             'Unidades en riesgo', '% Pérdida/Canje', 'Valor en riesgo $', 'Tipo_Ingreso', 'Proveedor',
             'Factura', 'Fecha_Ingreso', 'Servicios que lo usan', 'Acción sugerida', 'Origen trazabilidad']
    df = df[orden].rename(columns={'Codigo': 'Código', 'Cant_Ingresada': 'Cant. ingresada del lote',
                                   'Tipo_Ingreso': 'Tipo de ingreso', 'Fecha_Ingreso': 'Fecha de ingreso'})
    return df

def pdf_informe_jefatura(lotes_enr, res, datos, dias_sr, meses_br, top_n=40):
    """Informe ejecutivo en PDF horizontal para enviar a jefaturas."""
    from reportlab.lib.pagesizes import landscape
    out = io.BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(letter), rightMargin=18, leftMargin=18, topMargin=20, bottomMargin=20)
    ss = getSampleStyleSheet()
    t1 = ParagraphStyle('t1', parent=ss['Heading1'], fontSize=12, alignment=1, textColor=colors.HexColor('#1F4E78'))
    t2 = ParagraphStyle('t2', parent=ss['Heading2'], fontSize=10, textColor=colors.HexColor('#1F4E78'), spaceBefore=8)
    nor = ParagraphStyle('n', parent=ss['Normal'], fontSize=8)
    cel = ParagraphStyle('c', parent=ss['Normal'], fontSize=6.5, leading=8)
    el = []
    el.append(Paragraph("HOSPITAL PROVINCIAL GENERAL DOCENTE VICENTE CORRAL MOSCOSO", t1))
    el.append(Paragraph("INFORME DE ROTACIÓN Y RIESGO DE CADUCIDAD - BODEGA DE FARMACIA", t1))
    el.append(Paragraph(f"Período de consumo analizado: {datos['desde']:%d/%m/%Y} al {datos['hasta']:%d/%m/%Y} · Emitido: {ahora():%d/%m/%Y %H:%M}", nor))
    el.append(Spacer(1, 6))

    alto = lotes_enr[lotes_enr['Estado'] == "🔴 RIESGO ALTO"]
    riesgo = lotes_enr[lotes_enr['Estado'].isin(["🔴 RIESGO ALTO", "🟠 RIESGO", "⛔ VENCIDO"])]
    venc = lotes_enr[lotes_enr['Estado'] == "⛔ VENCIDO"]
    resumen = [
        ['Indicador', 'Valor'],
        ['Productos con stock', f"{len(res['base']):,}"],
        [f'Productos sin rotación (≥ {dias_sr} días sin egresos)', f"{len(res['sin_rot']):,}  ·  ${res['sin_rot']['Valor_Stock'].sum():,.2f} inmovilizados"],
        [f'Productos de baja rotación (cobertura > {meses_br} meses)', f"{len(res['baja']):,}"],
        ['Lotes en RIESGO ALTO de caducar', f"{len(alto):,}  ·  ${alto['Valor en riesgo $'].sum():,.2f}"],
        ['Lotes vencidos con existencias', f"{len(venc):,}  ·  ${venc['Valor en riesgo $'].sum():,.2f}"],
        ['Valor total en riesgo de pérdida / canje', f"${riesgo['Valor en riesgo $'].sum():,.2f}"],
    ]
    tr = Table(resumen, colWidths=[330, 300])
    tr.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F4E78')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                            ('FONTSIZE', (0, 0), (-1, -1), 8), ('GRID', (0, 0), (-1, -1), 0.5, colors.lightgrey),
                            ('BACKGROUND', (0, 4), (-1, 6), colors.HexColor('#FCE4D6'))]))
    el.append(tr)

    # Por proveedor
    if not riesgo.empty:
        el.append(Paragraph("Valor en riesgo por proveedor / origen", t2))
        gp = riesgo.groupby(['Proveedor', 'Tipo de ingreso']).agg(Lotes=('Lote', 'size'), Valor=('Valor en riesgo $', 'sum')).reset_index().sort_values('Valor', ascending=False).head(12)
        data = [['Proveedor', 'Tipo de ingreso', 'Lotes', 'Valor en riesgo $']] + [[Paragraph(esc(r.Proveedor), cel), Paragraph(esc(r._2), cel), str(r.Lotes), f"${r.Valor:,.2f}"] for r in gp.itertuples()]
        tp = Table(data, colWidths=[300, 200, 50, 90])
        tp.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F4E78')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
                                ('FONTSIZE', (0, 0), (-1, -1), 7), ('GRID', (0, 0), (-1, -1), 0.5, colors.lightgrey)]))
        el.append(tp)

    el.append(Paragraph(f"Lotes prioritarios (top {top_n} por valor en riesgo)", t2))
    cols = ['Estado', 'Producto', 'Lote', 'Caducidad', 'Existen', 'Cant. ingresada del lote', 'Unidades en riesgo',
            '% Pérdida/Canje', 'Valor en riesgo $', 'Tipo de ingreso', 'Proveedor', 'Acción sugerida']
    hdr = ['Estado', 'Producto', 'Lote', 'Caduca', 'Exist.', 'Ingres.', 'Riesgo', '% Pérd.', 'Valor $', 'Tipo ingreso', 'Proveedor', 'Acción sugerida']
    top = riesgo.sort_values('Valor en riesgo $', ascending=False).head(top_n)
    data = [hdr]
    for _, r in top.iterrows():
        cad = r['Caducidad'].strftime('%d/%m/%Y') if pd.notna(r['Caducidad']) else '—'
        estado_txt = str(r['Estado']).split(' ', 1)[-1]
        data.append([Paragraph(esc(estado_txt), cel), Paragraph(esc(r['Producto']), cel), Paragraph(esc(r['Lote']), cel), cad,
                     f"{int(r['Existen']):,}", f"{int(r['Cant. ingresada del lote']):,}", f"{int(r['Unidades en riesgo']):,}",
                     f"{r['% Pérdida/Canje']:.0f}%", f"${r['Valor en riesgo $']:,.2f}", Paragraph(esc(r['Tipo de ingreso']), cel),
                     Paragraph(esc(r['Proveedor']), cel), Paragraph(esc(r['Acción sugerida']), cel)])
    tt = Table(data, colWidths=[48, 150, 52, 46, 36, 38, 36, 34, 52, 60, 100, 104], repeatRows=1)
    estilo = [('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F4E78')), ('TEXTCOLOR', (0, 0), (-1, 0), colors.white),
              ('FONTSIZE', (0, 0), (-1, -1), 6.5), ('GRID', (0, 0), (-1, -1), 0.4, colors.lightgrey), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE')]
    for i, (_, r) in enumerate(top.iterrows(), start=1):
        if r['Estado'] in ("🔴 RIESGO ALTO", "⛔ VENCIDO"):
            estilo.append(('BACKGROUND', (0, i), (-1, i), colors.HexColor('#FCE4D6')))
    tt.setStyle(TableStyle(estilo))
    el.append(tt)
    el.append(Spacer(1, 18))
    firmas = Table([[Paragraph("_____________________________<br/><b>ELABORADO POR</b><br/>Responsable de Bodega", ParagraphStyle('f', fontSize=7, alignment=1)),
                     Paragraph("_____________________________<br/><b>REVISADO POR</b><br/>Jefatura de Farmacia", ParagraphStyle('f', fontSize=7, alignment=1))]], colWidths=[300, 300])
    el.append(firmas)
    doc.build(el)
    out.seek(0)
    return out.getvalue()


def excel_una_hoja(df, titulo, datos):
    out = io.BytesIO()
    d = df.copy()
    for c in d.columns:
        if pd.api.types.is_datetime64_any_dtype(d[c]):
            d[c] = d[c].dt.strftime('%d/%m/%Y')
    hoja = titulo[:31]
    with pd.ExcelWriter(out, engine='openpyxl') as w:
        d.to_excel(w, sheet_name=hoja, index=False, startrow=2)
        ws = w.sheets[hoja]
        ws.cell(row=1, column=1, value=f"{titulo.upper()} · BODEGA BOD FARM · Período {datos['desde']:%d/%m/%Y} - {datos['hasta']:%d/%m/%Y} · Generado {ahora():%d/%m/%Y %H:%M}").font = Font(bold=True, color="1F4E78", size=12)
        for cell in ws[3]:
            cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(wrap_text=True, horizontal='center')
        for col in ws.columns:
            ws.column_dimensions[col[0].column_letter].width = 16
        ws.column_dimensions['B'].width = 45
    out.seek(0)
    return out.getvalue()

def _tabla_pdf(df, anchos_max=736):
    cel = ParagraphStyle('c', fontSize=6.3, leading=7.5)
    d = df.copy()
    for c in d.columns:
        if pd.api.types.is_datetime64_any_dtype(d[c]):
            d[c] = d[c].dt.strftime('%d/%m/%Y')
    data = [[Paragraph(f"<b>{esc(c)}</b>", ParagraphStyle('h', fontSize=6.3, leading=7.5, textColor=colors.white)) for c in d.columns]]
    for _, r in d.iterrows():
        fila = []
        for c in d.columns:
            v = r[c]
            if isinstance(v, float):
                v = '—' if pd.isna(v) else (f"${v:,.2f}" if '$' in c else (f"{v:.0f}%" if '%' in c else f"{v:,.1f}".rstrip('0').rstrip('.')))
            fila.append(Paragraph(esc('—' if v is None or (not isinstance(v, str) and pd.isna(v)) else v), cel))
        data.append(fila)
    n = len(d.columns)
    pesos = [3.2 if c == 'Producto' else (2.2 if c in ('Proveedor', 'Acción sugerida') else 1.0) for c in d.columns]
    anchos = [anchos_max * p / sum(pesos) for p in pesos]
    t = Table(data, colWidths=anchos, repeatRows=1)
    estilo = [('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1F4E78')), ('GRID', (0, 0), (-1, -1), 0.4, colors.lightgrey),
              ('VALIGN', (0, 0), (-1, -1), 'MIDDLE')]
    if 'Estado' in d.columns:
        for i, est in enumerate(d['Estado'], start=1):
            if 'ALTO' in str(est) or 'VENCIDO' in str(est):
                estilo.append(('BACKGROUND', (0, i), (-1, i), colors.HexColor('#FCE4D6')))
    t.setStyle(TableStyle(estilo))
    return t

def pdf_seccion(titulo, subtitulo, df, datos, max_filas=300):
    """PDF horizontal de una sola pestaña."""
    from reportlab.lib.pagesizes import landscape
    out = io.BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(letter), rightMargin=18, leftMargin=18, topMargin=20, bottomMargin=20)
    ss = getSampleStyleSheet()
    t1 = ParagraphStyle('t1', parent=ss['Heading1'], fontSize=12, alignment=1, textColor=colors.HexColor('#1F4E78'))
    nor = ParagraphStyle('n', parent=ss['Normal'], fontSize=8)
    el = [Paragraph("HOSPITAL PROVINCIAL GENERAL DOCENTE VICENTE CORRAL MOSCOSO", t1),
          Paragraph(esc(titulo.upper()) + " - BODEGA BOD FARM MEDICINAS Y PROC. MÉDICOS", t1),
          Paragraph(f"{esc(subtitulo)}<br/>Período: {datos['desde']:%d/%m/%Y} al {datos['hasta']:%d/%m/%Y} · Emitido: {ahora():%d/%m/%Y %H:%M} · Registros: {len(df):,}"
                    + (f" (se muestran los primeros {max_filas}; el Excel contiene todos)" if len(df) > max_filas else ""), nor),
          Spacer(1, 6)]
    if df.empty:
        el.append(Paragraph("Sin registros con los criterios actuales.", nor))
    else:
        el.append(_tabla_pdf(df.head(max_filas)))
    el.append(Spacer(1, 18))
    el.append(Table([[Paragraph("_____________________________<br/><b>ELABORADO POR</b><br/>Responsable de Bodega", ParagraphStyle('f', fontSize=7, alignment=1)),
                      Paragraph("_____________________________<br/><b>REVISADO POR</b><br/>Jefatura de Farmacia", ParagraphStyle('f', fontSize=7, alignment=1))]], colWidths=[300, 300]))
    doc.build(el)
    out.seek(0)
    return out.getvalue()

def pdf_unir(lista_pdfs):
    from pypdf import PdfWriter, PdfReader
    w = PdfWriter()
    for b in lista_pdfs:
        for pg in PdfReader(io.BytesIO(b)).pages:
            w.add_page(pg)
    out = io.BytesIO()
    w.write(out)
    return out.getvalue()


def excel_completo_rot(t_sin, t_baja, t_prod, t_lotes, datos):
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as w:
        for hoja, df in [('Sin Rotación', t_sin), ('Baja Rotación', t_baja), ('Tiempo de Consumo', t_prod), ('Riesgo por Lote', t_lotes)]:
            d = df.copy()
            for c in d.columns:
                if pd.api.types.is_datetime64_any_dtype(d[c]):
                    d[c] = d[c].dt.strftime('%d/%m/%Y')
            d.to_excel(w, sheet_name=hoja, index=False, startrow=2)
            ws = w.sheets[hoja]
            ws.cell(row=1, column=1, value=f"{hoja.upper()} · BODEGA BOD FARM · Período {datos['desde']:%d/%m/%Y} - {datos['hasta']:%d/%m/%Y} · Generado {ahora():%d/%m/%Y %H:%M}").font = Font(bold=True, color="1F4E78", size=12)
            for cell in ws[3]:
                cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
                cell.font = Font(bold=True, color="FFFFFF")
                cell.alignment = Alignment(wrap_text=True, horizontal='center')
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 16
            ws.column_dimensions['B'].width = 45
    out.seek(0)
    return out.getvalue()


# ==========================================
# SIN ROTACIÓN: FORMATO OFICIAL DE NOTIFICACIÓN (por lote)
# ==========================================
MESES_ES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO', 'JULIO', 'AGOSTO',
            'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE']
ALERTA_CUARTA = "🔴 REDISTRIBUIR: caduca en ≤ 6 meses sin consumo (AM 00015-2019, Disp. Gral. CUARTA)"
ALERTA_VENCIDO = "⛔ VENCIDO: dar de baja / gestionar canje (AM 00015-2019)"

def tabla_sin_rotacion_oficial(res, lotes_enr, datos, meses_ingreso_reciente=5, meses_alerta=6):
    """Una fila por lote de los productos sin rotación. Excluye lotes con ingreso reciente."""
    if lotes_enr.empty or res['sin_rot'].empty:
        return pd.DataFrame(), 0
    hasta = datos['hasta']
    codigos = set(res['sin_rot']['Codigo'])
    df = lotes_enr[lotes_enr['Código'].isin(codigos)].copy()

    # Último ingreso de cada lote (para la regla de ingreso reciente)
    ingr = datos['ingresos'].copy()
    ingr['LoteN'] = ingr['Lote'].map(normalizar_lote)
    ult = ingr.groupby(['Codigo', 'LoteN'])['Fecha'].max()
    df['LoteN'] = df['Lote'].map(normalizar_lote)
    df['Último ingreso lote'] = [ult.get((c, l), pd.NaT) for c, l in zip(df['Código'], df['LoteN'])]
    df['Último ingreso lote'] = pd.to_datetime(df['Último ingreso lote']).fillna(df['Fecha de ingreso'])
    limite = hasta - pd.DateOffset(months=meses_ingreso_reciente)
    recientes = df['Último ingreso lote'].notna() & (df['Último ingreso lote'] > limite)
    excluidos = int(recientes.sum())
    df = df[~recientes]

    base = res['base'].set_index('Codigo')
    pres = base['Presentación'] if 'Presentación' in base else pd.Series(dtype=str)
    df['Presentación'] = df['Código'].map(pres).fillna('')
    df['Consumo'] = df['Código'].map(base['Consumo_Periodo']).fillna(0)
    df['Valor lote $'] = df['Existen'] * 0.0
    exis = datos['existencias'].copy()
    exis['LoteN'] = exis['Lote'].map(normalizar_lote)
    val = exis.groupby(['Codigo', 'LoteN'])['Valor_Total'].sum()
    df['Valor lote $'] = [round(float(val.get((c, l), 0)), 2) for c, l in zip(df['Código'], df['LoteN'])]

    def alerta(d):
        if d is None or pd.isna(d):
            return ""
        if d < 0:
            return ALERTA_VENCIDO
        if d <= meses_alerta * 30.4:
            return ALERTA_CUARTA
        return ""
    df['Alerta normativa'] = df['Días para caducar'].apply(alerta)
    df['ÚLTIMA SALIDA'] = df['Código'].map(base['Ultimo_Egreso'])
    df['CLASIFICACIÓN'] = df['Consumo'].map(lambda c: 'NUNCA SALIÓ' if c <= 0 else 'SIN SALIDAS ≥ 6 MESES')

    out = df[['Código', 'Producto', 'Presentación', 'CLASIFICACIÓN', 'ÚLTIMA SALIDA', 'Lote', 'Caducidad', 'Días para caducar', 'Cant. ingresada del lote', 'Existen',
              'Valor lote $', 'Consumo', '% Pérdida/Canje', 'Proveedor', 'Tipo de ingreso', 'Fecha de ingreso',
              'Alerta normativa']].copy()
    out = out.rename(columns={'Caducidad': 'F. Caducidad', 'Existen': 'BOD FARM MEDICINAS Y PROC.MEDICOS',
                              'Consumo': f"CONSUMO DESDE {datos['desde']:%d/%m/%Y} HASTA LA FECHA",
                              '% Pérdida/Canje': '% DE PÉRDIDA', 'Proveedor': 'PROVEEDOR', 'Tipo de ingreso': 'TIPO INGRESO',
                              'Fecha de ingreso': 'FECHA INGRESO A BODEGA', 'Lote': 'LOTE',
                              'Cant. ingresada del lote': 'CANT. INGRESADA LOTE'})
    out['CANT. INGRESADA LOTE'] = out['CANT. INGRESADA LOTE'].fillna(0).astype(int)
    out = out.sort_values(['F. Caducidad', 'Producto'], na_position='last').reset_index(drop=True)
    return out, excluidos

def titulo_corte(datos):
    h = datos['hasta']
    return f"REPORTE DE STOCK DE PRODUCTOS SIN ROTACIÓN CON CORTE AL {h.day:02d} DE {MESES_ES[h.month - 1]} DE {h.year}"

def excel_sin_rotacion_oficial(df, datos):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Sin Rotación"
    cols = list(df.columns)
    n = len(cols)
    borde = Border(*(Side(style='thin', color='999999'),) * 4)
    ws.append([titulo_corte(datos)])
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n)
    ws.append(["BODEGA MEDICAMENTOS Y DISPO. MEDICOS"])
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=n)
    for r_, sz in ((1, 13), (2, 11)):
        c = ws.cell(row=r_, column=1)
        c.font = Font(bold=True, size=sz, color="FFFFFF")
        c.fill = PatternFill(start_color="163A5F", end_color="163A5F", fill_type="solid")
        c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 24
    ws.append(cols)
    for i in range(1, n + 1):
        c = ws.cell(row=3, column=i)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = borde
    rojo = Font(color="C00000", bold=True)
    for _, r in df.iterrows():
        fila = []
        for c in cols:
            v = r[c]
            if isinstance(v, pd.Timestamp):
                v = v.strftime('%d/%m/%Y')
            elif v is None or (not isinstance(v, str) and pd.isna(v)):
                v = ''
            fila.append(v)
        ws.append(fila)
        es_rojo = bool(r['Alerta normativa'])
        for i in range(1, n + 1):
            c = ws.cell(row=ws.max_row, column=i)
            c.border = borde
            c.alignment = Alignment(wrap_text=True, vertical='center')
            if es_rojo:
                c.font = rojo
                c.fill = PatternFill(start_color="FDECEC", end_color="FDECEC", fill_type="solid")
            elif ws.max_row % 2 == 0:
                c.fill = PatternFill(start_color="F3F6F9", end_color="F3F6F9", fill_type="solid")
    anchos = {'Producto': 45, 'PROVEEDOR': 30, 'Alerta normativa': 45}
    for i, c in enumerate(cols, start=1):
        ws.column_dimensions[ws.cell(row=3, column=i).column_letter].width = anchos.get(c, 14)
    ws.freeze_panes = "A4"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()

def pdf_sin_rotacion_oficial(df, datos, excluidos, meses_ing):
    """Reporte institucional (formato apto para adjuntar en Quipux)."""
    from reportlab.lib.pagesizes import landscape
    from reportlab.platypus import KeepTogether
    AZUL = colors.HexColor('#163A5F')
    AZUL2 = colors.HexColor('#1F4E78')
    GRIS = colors.HexColor('#F3F6F9')
    ROJO = colors.HexColor('#B00020')
    ROJO_BG = colors.HexColor('#FDECEC')
    W, H = landscape(letter)
    ancho_util = W - 48

    def encabezado_pie(canv, doc_):
        canv.saveState()
        # Franja superior institucional
        canv.setFillColor(AZUL)
        canv.rect(0, H - 46, W, 46, stroke=0, fill=1)
        canv.setFillColor(colors.HexColor('#FFD100'))
        canv.rect(0, H - 50, W / 3, 4, stroke=0, fill=1)
        canv.setFillColor(colors.HexColor('#0033A0'))
        canv.rect(W / 3, H - 50, W / 3, 4, stroke=0, fill=1)
        canv.setFillColor(colors.HexColor('#EF3340'))
        canv.rect(2 * W / 3, H - 50, W / 3, 4, stroke=0, fill=1)
        canv.setFillColor(colors.white)
        canv.setFont('Helvetica-Bold', 11)
        canv.drawString(24, H - 22, "MINISTERIO DE SALUD PÚBLICA DEL ECUADOR")
        canv.setFont('Helvetica', 8.5)
        canv.drawString(24, H - 36, "Hospital Provincial General Docente Vicente Corral Moscoso · Bodega de Medicamentos y Dispositivos Médicos")
        canv.setFont('Helvetica-Bold', 8.5)
        canv.drawRightString(W - 24, H - 22, "GESTIÓN DE BODEGA · FARMACIA")
        canv.setFont('Helvetica', 8)
        canv.drawRightString(W - 24, H - 36, f"Emitido: {ahora():%d/%m/%Y %H:%M}")
        # Pie
        canv.setStrokeColor(AZUL2)
        canv.setLineWidth(0.6)
        canv.line(24, 30, W - 24, 30)
        canv.setFillColor(colors.HexColor('#555555'))
        canv.setFont('Helvetica', 7)
        canv.drawString(24, 19, "Documento generado por el Sistema FEFO · Base normativa: Acuerdo Ministerial 00015-2019 (Reglamento de Canje) · Uso institucional")
        canv.drawRightString(W - 24, 19, f"Página {doc_.page}")
        canv.restoreState()

    out = io.BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(letter), rightMargin=24, leftMargin=24, topMargin=64, bottomMargin=40,
                            title="Reporte de productos sin rotación", author="Bodega HVCM")
    titulo = ParagraphStyle('ti', fontName='Helvetica-Bold', fontSize=13, alignment=1, textColor=AZUL, leading=16)
    subt = ParagraphStyle('st', fontName='Helvetica', fontSize=8.5, alignment=1, textColor=colors.HexColor('#444444'), leading=11)
    sec = ParagraphStyle('se', fontName='Helvetica-Bold', fontSize=9, textColor=AZUL, spaceBefore=6, spaceAfter=3)
    nor = ParagraphStyle('no', fontName='Helvetica', fontSize=7.6, leading=10, alignment=4)
    k_lbl = ParagraphStyle('kl', fontName='Helvetica', fontSize=7, alignment=1, textColor=colors.HexColor('#555555'))
    k_val = ParagraphStyle('kv', fontName='Helvetica-Bold', fontSize=13, alignment=1, textColor=AZUL, leading=15)
    k_valr = ParagraphStyle('kvr', parent=k_val, textColor=ROJO)
    hdr = ParagraphStyle('h', fontName='Helvetica-Bold', fontSize=6.6, leading=8, alignment=1, textColor=colors.white)
    cel = ParagraphStyle('c', fontName='Helvetica', fontSize=6.6, leading=8)
    celc = ParagraphStyle('cc', parent=cel, alignment=1)
    celr_ = ParagraphStyle('cr', parent=cel, alignment=2)
    rojo_c = ParagraphStyle('rc', parent=celc, textColor=ROJO, fontName='Helvetica-Bold')

    n_lotes = len(df)
    n_prod = df['Código'].nunique() if n_lotes else 0
    n_rojo = int((df['Alerta normativa'] != '').sum()) if n_lotes else 0
    valor = float(df['Valor lote $'].sum()) if n_lotes else 0.0
    valor_rojo = float(df.loc[df['Alerta normativa'] != '', 'Valor lote $'].sum()) if n_lotes else 0.0
    col_cons = next((c for c in df.columns if c.startswith('CONSUMO')), None)

    el = [Paragraph(esc(titulo_corte(datos)), titulo),
          Paragraph(f"Bodega: BOD FARM MEDICINAS Y PROC. MÉDICOS · Período de consumo analizado: {datos['desde']:%d/%m/%Y} al {datos['hasta']:%d/%m/%Y}", subt),
          Spacer(1, 8)]

    # Tarjetas resumen
    def tarjeta(lbl, val, estilo=k_val):
        return [Paragraph(val, estilo), Paragraph(lbl, k_lbl)]
    n_nunca = df.loc[df['CLASIFICACIÓN'] == 'NUNCA SALIÓ', 'Código'].nunique() if n_lotes else 0
    kpis = [tarjeta(f"PRODUCTOS SIN ROTACIÓN ({n_nunca} NUNCA SALIERON)", f"{n_prod:,}"),
            tarjeta("LOTES REPORTADOS", f"{n_lotes:,}"),
            tarjeta("VALOR INMOVILIZADO", f"${valor:,.2f}"),
            tarjeta("LOTES A REDISTRIBUIR (≤ 6 MESES)", f"{n_rojo:,}", k_valr),
            tarjeta("VALOR A REDISTRIBUIR", f"${valor_rojo:,.2f}", k_valr)]
    tk = Table([[Table([[k[0]], [k[1]]], colWidths=[ancho_util / 5 - 8]) for k in kpis]], colWidths=[ancho_util / 5] * 5)
    tk.setStyle(TableStyle([('BOX', (0, 0), (-1, -1), 0.6, AZUL2), ('INNERGRID', (0, 0), (-1, -1), 0.6, colors.HexColor('#C9D8E8')),
                            ('BACKGROUND', (0, 0), (-1, -1), GRIS), ('TOPPADDING', (0, 0), (-1, -1), 6), ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                            ('BACKGROUND', (3, 0), (4, 0), ROJO_BG)]))
    el += [tk, Spacer(1, 8)]

    # Tabla de detalle (encabezados cortos)
    columnas = [('N°', 0.4, celc), ('CÓDIGO', 1.0, celc), ('PRODUCTO', 2.5, cel), ('PRESENT.', 0.85, celc), ('CLASIFIC.', 1.05, celc),
                ('ÚLTIMA SALIDA', 1.15, celc), ('LOTE', 1.1, celc),
                ('F. CADUC.', 1.05, celc), ('CANT. ING.', 0.8, celr_), ('STOCK', 0.75, celr_), ('VALOR $', 1.05, celr_),
                ('CONSUMO', 0.9, celr_), ('% PÉRD.', 0.75, celc), ('PROVEEDOR', 1.8, cel), ('TIPO INGRESO', 1.35, celc),
                ('F. INGRESO', 1.05, celc), ('ALERTA', 1.25, celc)]
    data = [[Paragraph(c[0], hdr) for c in columnas]]
    estilo = [('BACKGROUND', (0, 0), (-1, 0), AZUL2), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
              ('LINEBELOW', (0, 0), (-1, -1), 0.3, colors.HexColor('#C9D8E8')), ('BOX', (0, 0), (-1, -1), 0.6, AZUL2),
              ('TOPPADDING', (0, 0), (-1, -1), 3), ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
              ('LEFTPADDING', (0, 0), (-1, -1), 2.5), ('RIGHTPADDING', (0, 0), (-1, -1), 2.5)]
    def f(v):
        return v.strftime('%d/%m/%Y') if isinstance(v, pd.Timestamp) and pd.notna(v) else '—'
    for i, (_, r) in enumerate(df.iterrows(), start=1):
        alerta = r['Alerta normativa']
        txt_al = 'VENCIDO' if 'VENCIDO' in alerta else ('REDISTRIBUIR*' if alerta else '')
        txt_al = txt_al.replace('REDISTRIBUIR*', 'REDISTRIB.*')
        vals = [str(i), r['Código'], r['Producto'], r['Presentación'], r['CLASIFICACIÓN'],
                f(r['ÚLTIMA SALIDA']) if pd.notna(r['ÚLTIMA SALIDA']) else 'SIN SALIDAS', r['LOTE'], f(r['F. Caducidad']),
                f"{int(r['CANT. INGRESADA LOTE']):,}", f"{int(r['BOD FARM MEDICINAS Y PROC.MEDICOS']):,}", f"${r['Valor lote $']:,.2f}",
                f"{float(r[col_cons]):,.0f}" if col_cons else '—', f"{r['% DE PÉRDIDA']:.0f}%" if pd.notna(r['% DE PÉRDIDA']) else '—',
                r['PROVEEDOR'], r['TIPO INGRESO'], f(r['FECHA INGRESO A BODEGA']), txt_al]
        fila = []
        for (nombre, _, est_), v in zip(columnas, vals):
            est_use = rojo_c if (nombre == 'ALERTA' and alerta) else est_
            if alerta and nombre != 'ALERTA':
                est_use = ParagraphStyle('x', parent=est_, textColor=ROJO)
            fila.append(Paragraph(esc(v), est_use))
        data.append(fila)
        if alerta:
            estilo.append(('BACKGROUND', (0, i), (-1, i), ROJO_BG))
        elif i % 2 == 0:
            estilo.append(('BACKGROUND', (0, i), (-1, i), GRIS))
    # Fila de total
    data.append([Paragraph('', cel)] * 9 + [Paragraph('<b>TOTAL</b>', celr_), Paragraph(f"<b>${valor:,.2f}</b>", celr_)] + [Paragraph('', cel)] * 6)
    estilo += [('BACKGROUND', (0, len(data) - 1), (-1, len(data) - 1), colors.HexColor('#DCE6F0')),
               ('LINEABOVE', (0, len(data) - 1), (-1, len(data) - 1), 0.8, AZUL2)]
    pesos = [c[1] for c in columnas]
    t = Table(data, colWidths=[ancho_util * p / sum(pesos) for p in pesos], repeatRows=1)
    t.setStyle(TableStyle(estilo))
    el += [Paragraph("DETALLE POR LOTE", sec), t, Spacer(1, 8)]

    # Notas y base legal
    notas = [
        Paragraph("NOTAS Y BASE NORMATIVA", sec),
        Paragraph(f"1. <b>Criterio:</b> se reportan productos con existencias en bodega clasificados como <b>NUNCA SALIÓ</b> (sin ningún egreso de consumo "
                  f"desde {datos['desde']:%d/%m/%Y}) o <b>SIN SALIDAS ≥ 6 MESES</b> (tuvieron consumo, pero ninguno en los últimos seis meses; se indica la fecha "
                  f"de la última salida). Los productos con salidas en los últimos seis meses se reportan como Baja Rotación. Se consideran egresos tipo EGRESO y SERVICIO. "
                  f"No se consideran sin rotación ni sobrestock los lotes con <b>ingreso a bodega en los últimos {meses_ing} meses</b> "
                  f"({excluidos} lote(s) excluidos).", nor),
        Paragraph("2. <b>% de pérdida:</b> proporción de la cantidad ingresada del lote que no alcanzaría a consumirse antes de su fecha de caducidad, "
                  "según el consumo promedio mensual y el orden FEFO.", nor),
        Paragraph(f"3. <font color='#B00020'><b>* REDISTRIBUIR ({n_rojo} lotes · ${valor_rojo:,.2f}):</b></font> conforme al <b>Acuerdo Ministerial "
                  "00015-2019, Reglamento de Canje, Disposición General CUARTA</b>: “En las instituciones de la RPIS se realizarán análisis del consumo "
                  "promedio mensual de los medicamentos, seis (6) meses antes de su vencimiento, a fin de garantizar el efectivo uso dentro de su periodo "
                  "de vida útil en el establecimiento de salud. De establecerse que la cantidad no llegará a consumirse dentro de ese periodo, se "
                  "efectuarán las redistribuciones respectivas.”", nor),
    ]
    el += notas
    el.append(Spacer(1, 34))
    firma = ParagraphStyle('fi', fontName='Helvetica', fontSize=7.5, alignment=1, leading=10)
    tf = Table([[Paragraph("______________________________<br/><b>ELABORADO POR</b><br/>Responsable de Bodega", firma),
                 Paragraph("______________________________<br/><b>REVISADO POR</b><br/>Coordinación / Jefatura de Farmacia", firma),
                 Paragraph("______________________________<br/><b>APROBADO POR</b><br/>Dirección Administrativa", firma)]],
               colWidths=[ancho_util / 3] * 3)
    el.append(KeepTogether([tf]))
    doc.build(el, onFirstPage=encabezado_pie, onLaterPages=encabezado_pie)
    return out.getvalue()

# ==========================================
# BAJA ROTACIÓN: FORMATO OFICIAL (por lote)
# ==========================================
ALERTA_BR_ROJA = "🔴 REDISTRIBUIR: caduca en ≤ 6 meses y no se consumirá (AM 00015-2019, Disp. Gral. CUARTA)"
ALERTA_BR_NARANJA = "🟠 VIGILAR: se agotará después de su caducidad"

def pdf_sin_rotacion_producto(df, datos, excluidos, meses_ing):
    """Reporte institucional (formato apto para adjuntar en Quipux)."""
    from reportlab.lib.pagesizes import landscape
    from reportlab.platypus import KeepTogether
    AZUL = colors.HexColor('#163A5F')
    AZUL2 = colors.HexColor('#1F4E78')
    GRIS = colors.HexColor('#F3F6F9')
    ROJO = colors.HexColor('#B00020')
    ROJO_BG = colors.HexColor('#FDECEC')
    W, H = landscape(letter)
    ancho_util = W - 48

    def encabezado_pie(canv, doc_):
        canv.saveState()
        # Franja superior institucional
        canv.setFillColor(AZUL)
        canv.rect(0, H - 46, W, 46, stroke=0, fill=1)
        canv.setFillColor(colors.HexColor('#FFD100'))
        canv.rect(0, H - 50, W / 3, 4, stroke=0, fill=1)
        canv.setFillColor(colors.HexColor('#0033A0'))
        canv.rect(W / 3, H - 50, W / 3, 4, stroke=0, fill=1)
        canv.setFillColor(colors.HexColor('#EF3340'))
        canv.rect(2 * W / 3, H - 50, W / 3, 4, stroke=0, fill=1)
        canv.setFillColor(colors.white)
        canv.setFont('Helvetica-Bold', 11)
        canv.drawString(24, H - 22, "MINISTERIO DE SALUD PÚBLICA DEL ECUADOR")
        canv.setFont('Helvetica', 8.5)
        canv.drawString(24, H - 36, "Hospital Provincial General Docente Vicente Corral Moscoso · Bodega de Medicamentos y Dispositivos Médicos")
        canv.setFont('Helvetica-Bold', 8.5)
        canv.drawRightString(W - 24, H - 22, "GESTIÓN DE BODEGA · FARMACIA")
        canv.setFont('Helvetica', 8)
        canv.drawRightString(W - 24, H - 36, f"Emitido: {ahora():%d/%m/%Y %H:%M}")
        # Pie
        canv.setStrokeColor(AZUL2)
        canv.setLineWidth(0.6)
        canv.line(24, 30, W - 24, 30)
        canv.setFillColor(colors.HexColor('#555555'))
        canv.setFont('Helvetica', 7)
        canv.drawString(24, 19, "Documento generado por el Sistema FEFO · Base normativa: Acuerdo Ministerial 00015-2019 (Reglamento de Canje) · Uso institucional")
        canv.drawRightString(W - 24, 19, f"Página {doc_.page}")
        canv.restoreState()

    out = io.BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(letter), rightMargin=24, leftMargin=24, topMargin=64, bottomMargin=40,
                            title="Reporte de productos sin rotación (por producto)", author="Bodega HVCM")
    titulo = ParagraphStyle('ti', fontName='Helvetica-Bold', fontSize=13, alignment=1, textColor=AZUL, leading=16)
    subt = ParagraphStyle('st', fontName='Helvetica', fontSize=8.5, alignment=1, textColor=colors.HexColor('#444444'), leading=11)
    sec = ParagraphStyle('se', fontName='Helvetica-Bold', fontSize=9, textColor=AZUL, spaceBefore=6, spaceAfter=3)
    nor = ParagraphStyle('no', fontName='Helvetica', fontSize=7.6, leading=10, alignment=4)
    k_lbl = ParagraphStyle('kl', fontName='Helvetica', fontSize=7, alignment=1, textColor=colors.HexColor('#555555'))
    k_val = ParagraphStyle('kv', fontName='Helvetica-Bold', fontSize=13, alignment=1, textColor=AZUL, leading=15)
    k_valr = ParagraphStyle('kvr', parent=k_val, textColor=ROJO)
    hdr = ParagraphStyle('h', fontName='Helvetica-Bold', fontSize=6.6, leading=8, alignment=1, textColor=colors.white)
    cel = ParagraphStyle('c', fontName='Helvetica', fontSize=6.6, leading=8)
    celc = ParagraphStyle('cc', parent=cel, alignment=1)
    celr_ = ParagraphStyle('cr', parent=cel, alignment=2)
    rojo_c = ParagraphStyle('rc', parent=celc, textColor=ROJO, fontName='Helvetica-Bold')

    n_lotes = int(df['N° LOTES'].sum()) if len(df) else 0
    n_prod = len(df)
    n_rojo = int((df['Alerta normativa'] != '').sum()) if n_lotes else 0
    valor = float(df['Valor total $'].sum()) if n_lotes else 0.0
    valor_rojo = float(df.loc[df['Alerta normativa'] != '', 'Valor total $'].sum()) if n_lotes else 0.0
    col_cons = next((c for c in df.columns if c.startswith('CONSUMO')), None)

    el = [Paragraph(esc(titulo_corte(datos)), titulo),
          Paragraph(f"Bodega: BOD FARM MEDICINAS Y PROC. MÉDICOS · Período de consumo analizado: {datos['desde']:%d/%m/%Y} al {datos['hasta']:%d/%m/%Y}", subt),
          Spacer(1, 8)]

    # Tarjetas resumen
    def tarjeta(lbl, val, estilo=k_val):
        return [Paragraph(val, estilo), Paragraph(lbl, k_lbl)]
    n_nunca = df.loc[df['CLASIFICACIÓN'] == 'NUNCA SALIÓ', 'Código'].nunique() if n_lotes else 0
    kpis = [tarjeta(f"PRODUCTOS SIN ROTACIÓN ({n_nunca} NUNCA SALIERON)", f"{n_prod:,}"),
            tarjeta("LOTES CONSOLIDADOS", f"{n_lotes:,}"),
            tarjeta("VALOR INMOVILIZADO", f"${valor:,.2f}"),
            tarjeta("PRODUCTOS A REDISTRIBUIR (≤ 6 MESES)", f"{n_rojo:,}", k_valr),
            tarjeta("VALOR A REDISTRIBUIR", f"${valor_rojo:,.2f}", k_valr)]
    tk = Table([[Table([[k[0]], [k[1]]], colWidths=[ancho_util / 5 - 8]) for k in kpis]], colWidths=[ancho_util / 5] * 5)
    tk.setStyle(TableStyle([('BOX', (0, 0), (-1, -1), 0.6, AZUL2), ('INNERGRID', (0, 0), (-1, -1), 0.6, colors.HexColor('#C9D8E8')),
                            ('BACKGROUND', (0, 0), (-1, -1), GRIS), ('TOPPADDING', (0, 0), (-1, -1), 6), ('BOTTOMPADDING', (0, 0), (-1, -1), 6),
                            ('BACKGROUND', (3, 0), (4, 0), ROJO_BG)]))
    el += [tk, Spacer(1, 8)]

    # Tabla de detalle (encabezados cortos)
    columnas = [('N°', 0.4, celc), ('CÓDIGO', 1.0, celc), ('PRODUCTO', 2.9, cel), ('PRESENT.', 0.85, celc), ('CLASIFIC.', 1.05, celc),
                ('ÚLTIMA SALIDA', 1.1, celc), ('LOTES', 0.6, celc), ('PRÓX. CADUC.', 1.05, celc), ('CANT. ING.', 0.8, celr_),
                ('STOCK TOTAL', 0.8, celr_), ('VALOR $', 1.05, celr_), ('CONS.', 0.8, celr_), ('% PÉRD.', 0.7, celc),
                ('PROVEEDOR', 1.9, cel), ('TIPO INGRESO', 1.15, celc), ('ALERTA', 1.15, celc)]
    data = [[Paragraph(c[0], hdr) for c in columnas]]
    estilo = [('BACKGROUND', (0, 0), (-1, 0), AZUL2), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
              ('LINEBELOW', (0, 0), (-1, -1), 0.3, colors.HexColor('#C9D8E8')), ('BOX', (0, 0), (-1, -1), 0.6, AZUL2),
              ('TOPPADDING', (0, 0), (-1, -1), 3), ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
              ('LEFTPADDING', (0, 0), (-1, -1), 2.5), ('RIGHTPADDING', (0, 0), (-1, -1), 2.5)]
    def f(v):
        return v.strftime('%d/%m/%Y') if isinstance(v, pd.Timestamp) and pd.notna(v) else '—'
    for i, (_, r) in enumerate(df.iterrows(), start=1):
        alerta = r['Alerta normativa']
        txt_al = 'VENCIDO' if 'VENCIDO' in alerta else ('REDISTRIBUIR*' if alerta else '')
        txt_al = txt_al.replace('REDISTRIBUIR*', 'REDISTRIB.*')
        vals = [str(i), r['Código'], r['Producto'], r['Presentación'], r['CLASIFICACIÓN'],
                f(r['ÚLTIMA SALIDA']) if pd.notna(r['ÚLTIMA SALIDA']) else 'SIN SALIDAS', str(int(r['N° LOTES'])),
                f(r['PRÓXIMA CADUCIDAD']), f"{int(r['CANT. INGRESADA TOTAL']):,}", f"{int(r['STOCK TOTAL BODEGA']):,}",
                f"${r['Valor total $']:,.2f}", f"{float(r[col_cons]):,.0f}" if col_cons else '—',
                f"{r['% DE PÉRDIDA']:.0f}%" if pd.notna(r['% DE PÉRDIDA']) else '—', r['PROVEEDOR'], r['TIPO INGRESO'], txt_al]
        fila = []
        for (nombre, _, est_), v in zip(columnas, vals):
            est_use = rojo_c if (nombre == 'ALERTA' and alerta) else est_
            if alerta and nombre != 'ALERTA':
                est_use = ParagraphStyle('x', parent=est_, textColor=ROJO)
            fila.append(Paragraph(esc(v), est_use))
        data.append(fila)
        if alerta:
            estilo.append(('BACKGROUND', (0, i), (-1, i), ROJO_BG))
        elif i % 2 == 0:
            estilo.append(('BACKGROUND', (0, i), (-1, i), GRIS))
    # Fila de total
    data.append([Paragraph('', cel)] * 9 + [Paragraph('<b>TOTAL</b>', celr_), Paragraph(f"<b>${valor:,.2f}</b>", celr_)] + [Paragraph('', cel)] * 5)
    estilo += [('BACKGROUND', (0, len(data) - 1), (-1, len(data) - 1), colors.HexColor('#DCE6F0')),
               ('LINEABOVE', (0, len(data) - 1), (-1, len(data) - 1), 0.8, AZUL2)]
    pesos = [c[1] for c in columnas]
    t = Table(data, colWidths=[ancho_util * p / sum(pesos) for p in pesos], repeatRows=1)
    t.setStyle(TableStyle(estilo))
    el += [Paragraph("DETALLE POR PRODUCTO (lotes consolidados)", sec), t, Spacer(1, 8)]

    # Notas y base legal
    notas = [
        Paragraph("NOTAS Y BASE NORMATIVA", sec),
        Paragraph(f"1. <b>Reporte consolidado por producto:</b> se suman cantidades y valores de todos sus lotes; la caducidad indicada es la más próxima. <b>Criterio:</b> se reportan productos con existencias en bodega clasificados como <b>NUNCA SALIÓ</b> (sin ningún egreso de consumo "
                  f"desde {datos['desde']:%d/%m/%Y}) o <b>SIN SALIDAS ≥ 6 MESES</b> (tuvieron consumo, pero ninguno en los últimos seis meses; se indica la fecha "
                  f"de la última salida). Los productos con salidas en los últimos seis meses se reportan como Baja Rotación. Se consideran egresos tipo EGRESO y SERVICIO. "
                  f"No se consideran sin rotación ni sobrestock los lotes con <b>ingreso a bodega en los últimos {meses_ing} meses</b> "
                  f"({excluidos} lote(s) excluidos).", nor),
        Paragraph("2. <b>% de pérdida:</b> proporción de la cantidad ingresada de los lotes del producto que no alcanzaría a consumirse antes de su fecha de caducidad, "
                  "según el consumo promedio mensual y el orden FEFO.", nor),
        Paragraph(f"3. <font color='#B00020'><b>* REDISTRIBUIR ({n_rojo} productos · ${valor_rojo:,.2f}):</b></font> conforme al <b>Acuerdo Ministerial "
                  "00015-2019, Reglamento de Canje, Disposición General CUARTA</b>: “En las instituciones de la RPIS se realizarán análisis del consumo "
                  "promedio mensual de los medicamentos, seis (6) meses antes de su vencimiento, a fin de garantizar el efectivo uso dentro de su periodo "
                  "de vida útil en el establecimiento de salud. De establecerse que la cantidad no llegará a consumirse dentro de ese periodo, se "
                  "efectuarán las redistribuciones respectivas.”", nor),
    ]
    el += notas
    el.append(Spacer(1, 34))
    firma = ParagraphStyle('fi', fontName='Helvetica', fontSize=7.5, alignment=1, leading=10)
    tf = Table([[Paragraph("______________________________<br/><b>ELABORADO POR</b><br/>Responsable de Bodega", firma),
                 Paragraph("______________________________<br/><b>REVISADO POR</b><br/>Coordinación / Jefatura de Farmacia", firma),
                 Paragraph("______________________________<br/><b>APROBADO POR</b><br/>Dirección Administrativa", firma)]],
               colWidths=[ancho_util / 3] * 3)
    el.append(KeepTogether([tf]))
    doc.build(el, onFirstPage=encabezado_pie, onLaterPages=encabezado_pie)
    return out.getvalue()

# ==========================================
# BAJA ROTACIÓN: FORMATO OFICIAL (por lote)
# ==========================================
ALERTA_BR_ROJA = "🔴 REDISTRIBUIR: caduca en ≤ 6 meses y no se consumirá (AM 00015-2019, Disp. Gral. CUARTA)"
ALERTA_BR_NARANJA = "🟠 VIGILAR: se agotará después de su caducidad"


def agrupar_sin_rotacion_por_producto(df):
    """Consolida el reporte por lote en una fila por producto (cantidades y valores sumados)."""
    if df.empty:
        return df
    col_cons = next((c for c in df.columns if c.startswith('CONSUMO')), None)
    d = df.copy()
    d['_ing'] = d['CANT. INGRESADA LOTE'].astype(float)
    d['_perd_u'] = d['% DE PÉRDIDA'].fillna(0) / 100 * d['_ing'].where(d['_ing'] > 0, d['BOD FARM MEDICINAS Y PROC.MEDICOS'])
    d['_ref'] = d['_ing'].where(d['_ing'] > 0, d['BOD FARM MEDICINAS Y PROC.MEDICOS'])
    def unir(sr):
        vals = [v for v in dict.fromkeys(str(x).strip() for x in sr) if v and v.lower() != 'nan']
        return " / ".join(vals)
    def peor_alerta(sr):
        for clave in ('VENCIDO', 'REDISTRIBUIR'):
            for a in sr:
                if clave in str(a):
                    return a
        return ''
    agg = {
        'Producto': ('Producto', 'first'), 'Presentación': ('Presentación', 'first'),
        'CLASIFICACIÓN': ('CLASIFICACIÓN', 'first'), 'ÚLTIMA SALIDA': ('ÚLTIMA SALIDA', 'first'),
        'N° LOTES': ('LOTE', 'nunique'), 'LOTES': ('LOTE', unir), 'PRÓXIMA CADUCIDAD': ('F. Caducidad', 'min'),
        'CANT. INGRESADA TOTAL': ('CANT. INGRESADA LOTE', 'sum'), 'STOCK TOTAL BODEGA': ('BOD FARM MEDICINAS Y PROC.MEDICOS', 'sum'),
        'Valor total $': ('Valor lote $', 'sum'), '_perd_u': ('_perd_u', 'sum'), '_ref': ('_ref', 'sum'),
        'PROVEEDOR': ('PROVEEDOR', unir), 'TIPO INGRESO': ('TIPO INGRESO', unir),
        'Alerta normativa': ('Alerta normativa', peor_alerta),
    }
    if col_cons:
        agg[col_cons] = (col_cons, 'first')
    g = d.groupby('Código', as_index=False).agg(**agg)
    g['% DE PÉRDIDA'] = (g['_perd_u'] / g['_ref'].where(g['_ref'] > 0) * 100).clip(upper=100).round(1)
    g['Valor total $'] = g['Valor total $'].round(2)
    orden = ['Código', 'Producto', 'Presentación', 'CLASIFICACIÓN', 'ÚLTIMA SALIDA', 'N° LOTES', 'LOTES', 'PRÓXIMA CADUCIDAD',
             'CANT. INGRESADA TOTAL', 'STOCK TOTAL BODEGA', 'Valor total $'] + ([col_cons] if col_cons else []) + \
            ['% DE PÉRDIDA', 'PROVEEDOR', 'TIPO INGRESO', 'Alerta normativa']
    g = g[orden]
    prio = g['Alerta normativa'].map(lambda a: 0 if 'VENCIDO' in a else (1 if a else 2))
    return g.assign(_p=prio).sort_values(['_p', 'Valor total $'], ascending=[True, False]).drop(columns='_p').reset_index(drop=True)

def excel_sin_rotacion_producto(dfp, datos):
    xb = excel_sin_rotacion_oficial(dfp, datos)
    from openpyxl import load_workbook
    wb = load_workbook(io.BytesIO(xb))
    ws = wb.active
    ws.title = "Sin Rotación por producto"
    ws.cell(row=2, column=1).value = "BODEGA MEDICAMENTOS Y DISPO. MEDICOS · CONSOLIDADO POR PRODUCTO"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def tabla_baja_rotacion_oficial(res, lotes_enr, datos, meses_ingreso_reciente=5, meses_alerta=6):
    if lotes_enr.empty or res['baja'].empty:
        return pd.DataFrame(), 0
    hasta = datos['hasta']
    codigos = set(res['baja']['Codigo'])
    df = lotes_enr[lotes_enr['Código'].isin(codigos)].copy()

    ingr = datos['ingresos'].copy()
    ingr['LoteN'] = ingr['Lote'].map(normalizar_lote)
    ult = ingr.groupby(['Codigo', 'LoteN'])['Fecha'].max()
    df['LoteN'] = df['Lote'].map(normalizar_lote)
    df['Último ingreso lote'] = pd.to_datetime([ult.get((c, l), pd.NaT) for c, l in zip(df['Código'], df['LoteN'])])
    df['Último ingreso lote'] = df['Último ingreso lote'].fillna(df['Fecha de ingreso'])
    limite = hasta - pd.DateOffset(months=meses_ingreso_reciente)
    recientes = df['Último ingreso lote'].notna() & (df['Último ingreso lote'] > limite)
    excluidos = int(recientes.sum())
    df = df[~recientes]

    base = res['base'].set_index('Codigo')
    df['Presentación'] = df['Código'].map(base['Presentación']).fillna('') if 'Presentación' in base else ''
    df['Meses cobertura'] = df['Código'].map(base['Meses_Cobertura'])
    df['Agotamiento'] = df['Código'].map(base['Fecha_Agotamiento'])
    exis = datos['existencias'].copy()
    exis['LoteN'] = exis['Lote'].map(normalizar_lote)
    val = exis.groupby(['Codigo', 'LoteN'])['Valor_Total'].sum()
    df['Valor lote $'] = [round(float(val.get((c, l), 0)), 2) for c, l in zip(df['Código'], df['LoteN'])]

    def alerta(r):
        d = r['Días para caducar']
        if d is None or pd.isna(d):
            return ""
        if d < 0:
            return ALERTA_VENCIDO
        if r['Unidades en riesgo'] > 0 and d <= meses_alerta * 30.4:
            return ALERTA_BR_ROJA
        if r['Unidades en riesgo'] > 0:
            return ALERTA_BR_NARANJA
        return ""
    df['Alerta normativa'] = df.apply(alerta, axis=1)

    out = df[['Código', 'Producto', 'Presentación', 'Lote', 'Caducidad', 'Días para caducar', 'Cant. ingresada del lote',
              'Existen', 'Valor lote $', 'Consumo Mensual', 'Meses cobertura', 'Agotamiento', 'Unidades en riesgo',
              '% Pérdida/Canje', 'Proveedor', 'Tipo de ingreso', 'Fecha de ingreso', 'Alerta normativa']].copy()
    out = out.rename(columns={'Lote': 'LOTE', 'Caducidad': 'F. Caducidad', 'Cant. ingresada del lote': 'CANT. INGRESADA LOTE',
                              'Existen': 'BOD FARM MEDICINAS Y PROC.MEDICOS', 'Consumo Mensual': 'CONSUMO MENSUAL PROM.',
                              'Meses cobertura': 'MESES DE COBERTURA', 'Agotamiento': 'AGOTAMIENTO ESTIMADO',
                              'Unidades en riesgo': 'UNID. NO CONSUMIBLES', '% Pérdida/Canje': '% DE PÉRDIDA',
                              'Proveedor': 'PROVEEDOR', 'Tipo de ingreso': 'TIPO INGRESO', 'Fecha de ingreso': 'FECHA INGRESO A BODEGA'})
    out['CANT. INGRESADA LOTE'] = out['CANT. INGRESADA LOTE'].fillna(0).astype(int)
    prioridad = out['Alerta normativa'].map(lambda a: 0 if 'VENCIDO' in a else (1 if 'REDISTRIBUIR' in a else (2 if a else 3)))
    out = out.assign(_p=prioridad).sort_values(['_p', 'F. Caducidad', 'Producto'], na_position='last').drop(columns='_p').reset_index(drop=True)
    return out, excluidos

def titulo_corte_br(datos):
    h = datos['hasta']
    return f"REPORTE DE STOCK DE PRODUCTOS DE BAJA ROTACIÓN CON CORTE AL {h.day:02d} DE {MESES_ES[h.month - 1]} DE {h.year}"

def excel_baja_rotacion_oficial(df, datos):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Baja Rotación"
    cols = list(df.columns)
    n = len(cols)
    borde = Border(*(Side(style='thin', color='999999'),) * 4)
    for r_, (txt, sz) in enumerate([(titulo_corte_br(datos), 13), ("BODEGA MEDICAMENTOS Y DISPO. MEDICOS", 11)], start=1):
        ws.append([txt])
        ws.merge_cells(start_row=r_, start_column=1, end_row=r_, end_column=n)
        c = ws.cell(row=r_, column=1)
        c.font = Font(bold=True, size=sz, color="FFFFFF")
        c.fill = PatternFill(start_color="163A5F", end_color="163A5F", fill_type="solid")
        c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 24
    ws.append(cols)
    for i in range(1, n + 1):
        c = ws.cell(row=3, column=i)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = borde
    for _, r in df.iterrows():
        fila = []
        for c in cols:
            v = r[c]
            if isinstance(v, pd.Timestamp):
                v = v.strftime('%d/%m/%Y')
            elif v is None or (not isinstance(v, str) and pd.isna(v)):
                v = ''
            fila.append(v)
        ws.append(fila)
        a = r['Alerta normativa']
        for i in range(1, n + 1):
            c = ws.cell(row=ws.max_row, column=i)
            c.border = borde
            c.alignment = Alignment(wrap_text=True, vertical='center')
            if 'REDISTRIBUIR' in a or 'VENCIDO' in a:
                c.font = Font(color="B00020", bold=True)
                c.fill = PatternFill(start_color="FDECEC", end_color="FDECEC", fill_type="solid")
            elif a:
                c.font = Font(color="B45F06", bold=True)
                c.fill = PatternFill(start_color="FFF2E0", end_color="FFF2E0", fill_type="solid")
            elif ws.max_row % 2 == 0:
                c.fill = PatternFill(start_color="F3F6F9", end_color="F3F6F9", fill_type="solid")
    anchos = {'Producto': 45, 'PROVEEDOR': 30, 'Alerta normativa': 45}
    for i, c in enumerate(cols, start=1):
        ws.column_dimensions[ws.cell(row=3, column=i).column_letter].width = anchos.get(c, 14)
    ws.freeze_panes = "A4"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()

def pdf_baja_rotacion_oficial(df, datos, excluidos, meses_ing, meses_br):
    from reportlab.lib.pagesizes import landscape
    from reportlab.platypus import KeepTogether
    AZUL = colors.HexColor('#163A5F'); AZUL2 = colors.HexColor('#1F4E78'); GRIS = colors.HexColor('#F3F6F9')
    ROJO = colors.HexColor('#B00020'); ROJO_BG = colors.HexColor('#FDECEC')
    NAR = colors.HexColor('#B45F06'); NAR_BG = colors.HexColor('#FFF2E0')
    W, H = landscape(letter)
    ancho_util = W - 48

    def encabezado_pie(canv, doc_):
        canv.saveState()
        canv.setFillColor(AZUL); canv.rect(0, H - 46, W, 46, stroke=0, fill=1)
        for i_, col_ in enumerate(['#FFD100', '#0033A0', '#EF3340']):
            canv.setFillColor(colors.HexColor(col_)); canv.rect(i_ * W / 3, H - 50, W / 3, 4, stroke=0, fill=1)
        canv.setFillColor(colors.white)
        canv.setFont('Helvetica-Bold', 11); canv.drawString(24, H - 22, "MINISTERIO DE SALUD PÚBLICA DEL ECUADOR")
        canv.setFont('Helvetica', 8.5)
        canv.drawString(24, H - 36, "Hospital Provincial General Docente Vicente Corral Moscoso · Bodega de Medicamentos y Dispositivos Médicos")
        canv.setFont('Helvetica-Bold', 8.5); canv.drawRightString(W - 24, H - 22, "GESTIÓN DE BODEGA · FARMACIA")
        canv.setFont('Helvetica', 8); canv.drawRightString(W - 24, H - 36, f"Emitido: {ahora():%d/%m/%Y %H:%M}")
        canv.setStrokeColor(AZUL2); canv.setLineWidth(0.6); canv.line(24, 30, W - 24, 30)
        canv.setFillColor(colors.HexColor('#555555')); canv.setFont('Helvetica', 7)
        canv.drawString(24, 19, "Documento generado por el Sistema FEFO · Base normativa: Acuerdo Ministerial 00015-2019 (Reglamento de Canje) · Uso institucional")
        canv.drawRightString(W - 24, 19, f"Página {doc_.page}")
        canv.restoreState()

    out = io.BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(letter), rightMargin=24, leftMargin=24, topMargin=64, bottomMargin=40,
                            title="Reporte de productos de baja rotación", author="Bodega HVCM")
    titulo = ParagraphStyle('ti', fontName='Helvetica-Bold', fontSize=13, alignment=1, textColor=AZUL, leading=16)
    subt = ParagraphStyle('st', fontName='Helvetica', fontSize=8.5, alignment=1, textColor=colors.HexColor('#444444'), leading=11)
    sec = ParagraphStyle('se', fontName='Helvetica-Bold', fontSize=9, textColor=AZUL, spaceBefore=6, spaceAfter=3)
    nor = ParagraphStyle('no', fontName='Helvetica', fontSize=7.6, leading=10, alignment=4)
    k_lbl = ParagraphStyle('kl', fontName='Helvetica', fontSize=6.8, alignment=1, textColor=colors.HexColor('#555555'))
    k_val = ParagraphStyle('kv', fontName='Helvetica-Bold', fontSize=12.5, alignment=1, textColor=AZUL, leading=15)
    k_valr = ParagraphStyle('kvr', parent=k_val, textColor=ROJO)
    k_valn = ParagraphStyle('kvn', parent=k_val, textColor=NAR)
    hdr = ParagraphStyle('h', fontName='Helvetica-Bold', fontSize=6.2, leading=7.5, alignment=1, textColor=colors.white)
    cel = ParagraphStyle('c', fontName='Helvetica', fontSize=6.2, leading=7.5)
    celc = ParagraphStyle('cc', parent=cel, alignment=1)
    celr_ = ParagraphStyle('cr', parent=cel, alignment=2)

    n = len(df)
    roja = df['Alerta normativa'].str.contains('REDISTRIBUIR|VENCIDO', regex=True) if n else pd.Series(dtype=bool)
    naranja = df['Alerta normativa'].str.contains('VIGILAR') if n else pd.Series(dtype=bool)
    valor = float(df['Valor lote $'].sum()) if n else 0.0
    v_rojo = float(df.loc[roja, 'Valor lote $'].sum()) if n else 0.0
    v_nar = float(df.loc[naranja, 'Valor lote $'].sum()) if n else 0.0

    el = [Paragraph(esc(titulo_corte_br(datos)), titulo),
          Paragraph(f"Bodega: BOD FARM MEDICINAS Y PROC. MÉDICOS · Período de consumo analizado: {datos['desde']:%d/%m/%Y} al {datos['hasta']:%d/%m/%Y} · "
                    f"Criterio: cobertura de stock mayor a {meses_br} meses", subt), Spacer(1, 8)]
    kpis = [("PRODUCTOS BAJA ROTACIÓN", f"{df['Código'].nunique() if n else 0:,}", k_val),
            ("LOTES REPORTADOS", f"{n:,}", k_val),
            ("VALOR EN STOCK", f"${valor:,.2f}", k_val),
            ("LOTES A REDISTRIBUIR (≤ 6 MESES)", f"{int(roja.sum()) if n else 0:,} · ${v_rojo:,.2f}", k_valr),
            ("LOTES A VIGILAR", f"{int(naranja.sum()) if n else 0:,} · ${v_nar:,.2f}", k_valn)]
    tk = Table([[Table([[Paragraph(v, e)], [Paragraph(l, k_lbl)]], colWidths=[ancho_util / 5 - 8]) for l, v, e in kpis]], colWidths=[ancho_util / 5] * 5)
    tk.setStyle(TableStyle([('BOX', (0, 0), (-1, -1), 0.6, AZUL2), ('INNERGRID', (0, 0), (-1, -1), 0.6, colors.HexColor('#C9D8E8')),
                            ('BACKGROUND', (0, 0), (2, 0), GRIS), ('BACKGROUND', (3, 0), (3, 0), ROJO_BG), ('BACKGROUND', (4, 0), (4, 0), NAR_BG),
                            ('TOPPADDING', (0, 0), (-1, -1), 6), ('BOTTOMPADDING', (0, 0), (-1, -1), 6)]))
    el += [tk, Spacer(1, 8)]

    columnas = [('N°', 0.45, celc), ('CÓDIGO', 1.05, celc), ('PRODUCTO', 2.6, cel), ('PRESENT.', 0.9, celc), ('LOTE', 1.05, celc),
                ('F. CADUC.', 0.95, celc), ('CANT. ING.', 0.75, celr_), ('STOCK', 0.75, celr_), ('VALOR $', 1.0, celr_),
                ('CONS. MES', 0.7, celr_), ('MESES COBERT.', 0.75, celr_), ('AGOTA- MIENTO', 0.95, celc), ('% PÉRD.', 0.6, celc),
                ('PROVEEDOR', 1.65, cel), ('TIPO INGRESO', 1.2, celc), ('F. INGRESO', 0.95, celc), ('ALERTA', 1.05, celc)]
    data = [[Paragraph(c[0], hdr) for c in columnas]]
    estilo = [('BACKGROUND', (0, 0), (-1, 0), AZUL2), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
              ('LINEBELOW', (0, 0), (-1, -1), 0.3, colors.HexColor('#C9D8E8')), ('BOX', (0, 0), (-1, -1), 0.6, AZUL2),
              ('TOPPADDING', (0, 0), (-1, -1), 3), ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
              ('LEFTPADDING', (0, 0), (-1, -1), 2.5), ('RIGHTPADDING', (0, 0), (-1, -1), 2.5)]
    def f(v):
        return v.strftime('%d/%m/%Y') if isinstance(v, pd.Timestamp) and pd.notna(v) else '—'
    def num(v, dec=1, pct=False):
        if v is None or pd.isna(v):
            return '—'
        return f"{v:.0f}%" if pct else f"{v:,.{dec}f}"
    for i, (_, r) in enumerate(df.iterrows(), start=1):
        a = r['Alerta normativa']
        txt_al = 'VENCIDO' if 'VENCIDO' in a else ('REDISTRIB.*' if 'REDISTRIBUIR' in a else ('VIGILAR**' if a else ''))
        mc = r['MESES DE COBERTURA']
        vals = [str(i), r['Código'], r['Producto'], r['Presentación'], r['LOTE'], f(r['F. Caducidad']),
                f"{int(r['CANT. INGRESADA LOTE']):,}", f"{int(r['BOD FARM MEDICINAS Y PROC.MEDICOS']):,}", f"${r['Valor lote $']:,.2f}",
                num(r['CONSUMO MENSUAL PROM.']), ('> 100' if pd.notna(mc) and mc > 100 else num(mc)),
                f(r['AGOTAMIENTO ESTIMADO']) if pd.notna(mc) and mc <= 100 else '> 8 años',
                num(r['% DE PÉRDIDA'], pct=True), r['PROVEEDOR'], r['TIPO INGRESO'], f(r['FECHA INGRESO A BODEGA']), txt_al]
        color_txt = ROJO if txt_al in ('VENCIDO', 'REDISTRIB.*') else (NAR if txt_al else None)
        fila = []
        for (nombre, _, est_), v in zip(columnas, vals):
            e = est_ if color_txt is None else ParagraphStyle('x', parent=est_, textColor=color_txt,
                                                               fontName='Helvetica-Bold' if nombre == 'ALERTA' else 'Helvetica')
            fila.append(Paragraph(esc(v), e))
        data.append(fila)
        if color_txt is ROJO:
            estilo.append(('BACKGROUND', (0, i), (-1, i), ROJO_BG))
        elif color_txt is NAR:
            estilo.append(('BACKGROUND', (0, i), (-1, i), NAR_BG))
        elif i % 2 == 0:
            estilo.append(('BACKGROUND', (0, i), (-1, i), GRIS))
    data.append([Paragraph('', cel)] * 7 + [Paragraph('<b>TOTAL</b>', celr_), Paragraph(f"<b>${valor:,.2f}</b>", celr_)] + [Paragraph('', cel)] * 8)
    estilo += [('BACKGROUND', (0, len(data) - 1), (-1, len(data) - 1), colors.HexColor('#DCE6F0')),
               ('LINEABOVE', (0, len(data) - 1), (-1, len(data) - 1), 0.8, AZUL2)]
    pesos = [c[1] for c in columnas]
    t = Table(data, colWidths=[ancho_util * p / sum(pesos) for p in pesos], repeatRows=1)
    t.setStyle(TableStyle(estilo))
    el += [Paragraph("DETALLE POR LOTE", sec), t, Spacer(1, 8)]

    el += [Paragraph("NOTAS Y BASE NORMATIVA", sec),
           Paragraph(f"1. Se reportan productos <b>con consumo</b> (egresos tipo EGRESO y SERVICIO) cuyo stock en bodega alcanza para <b>más de {meses_br} meses</b> "
                     f"según el consumo promedio mensual del período. No se consideran los lotes con <b>ingreso a bodega en los últimos {meses_ing} meses</b> "
                     f"({excluidos} lote(s) excluidos).", nor),
           Paragraph("2. <b>Meses de cobertura</b> = stock del producto en bodega ÷ consumo promedio mensual. <b>Agotamiento</b> = fecha estimada en que se "
                     "terminaría el stock con el consumo actual. <b>% de pérdida</b> = proporción de la cantidad ingresada del lote que no alcanzaría a "
                     "consumirse antes de su caducidad (simulación en orden FEFO).", nor),
           Paragraph(f"3. <font color='#B00020'><b>* REDISTRIBUIR ({int(roja.sum()) if n else 0} lotes · ${v_rojo:,.2f}):</b></font> lotes que caducan en seis (6) meses o "
                     "menos y no llegarán a consumirse. Conforme al <b>Acuerdo Ministerial 00015-2019, Reglamento de Canje, Disposición General CUARTA</b>: "
                     "“En las instituciones de la RPIS se realizarán análisis del consumo promedio mensual de los medicamentos, seis (6) meses antes de su "
                     "vencimiento, a fin de garantizar el efectivo uso dentro de su periodo de vida útil en el establecimiento de salud. De establecerse que "
                     "la cantidad no llegará a consumirse dentro de ese periodo, se efectuarán las redistribuciones respectivas.”", nor),
           Paragraph(f"4. <font color='#B45F06'><b>** VIGILAR ({int(naranja.sum()) if n else 0} lotes · ${v_nar:,.2f}):</b></font> lotes que, con el consumo actual, se "
                     "agotarían después de su fecha de caducidad aunque aún falten más de seis meses. Se recomienda priorizar su uso en los servicios y "
                     "gestionar con anticipación la redistribución o el canje.", nor),
           Spacer(1, 34)]
    firma = ParagraphStyle('fi', fontName='Helvetica', fontSize=7.5, alignment=1, leading=10)
    tf = Table([[Paragraph("______________________________<br/><b>ELABORADO POR</b><br/>Responsable de Bodega", firma),
                 Paragraph("______________________________<br/><b>REVISADO POR</b><br/>Coordinación / Jefatura de Farmacia", firma),
                 Paragraph("______________________________<br/><b>APROBADO POR</b><br/>Dirección Administrativa", firma)]],
               colWidths=[ancho_util / 3] * 3)
    el.append(KeepTogether([tf]))
    doc.build(el, onFirstPage=encabezado_pie, onLaterPages=encabezado_pie)
    return out.getvalue()


# ==========================================
# MÓDULO CUADRE DE SISTEMAS: MEDISYS · SNI · eSbye
# ==========================================
import html as _html
import difflib as _difflib

def _cod_txt(x):
    s_ = str(x).strip()
    return s_[:-2] if s_.endswith('.0') and s_[:-2].isdigit() else s_

def _norm_nombre(t):
    t = unicodedata.normalize('NFD', str(t)).encode('ascii', 'ignore').decode().upper()
    t = re.sub(r'[^A-Z0-9 ]', ' ', t)
    return re.sub(r'\s+', ' ', t).strip()

def _unir_txt(sr):
    vals = [v for v in dict.fromkeys(str(x).strip() for x in sr) if v and v.lower() != 'nan']
    return " / ".join(vals)

def leer_esbye_html(file_bytes):
    """Lee el 'REPORTE EXCEL DE PRODUCTOS' de eSbye (es una tabla HTML con extensión .xls), por partes para no usar mucha memoria."""
    keep = {0: 'Tipo', 2: 'CodProd', 3: 'Descripcion', 4: 'CodAnterior', 9: 'UM', 26: 'Saldo', 27: 'CPP', 28: 'VTSaldo'}
    filas = []
    def procesar(seg):
        celdas = seg.split('<td>')[1:]
        if len(celdas) >= 29:
            filas.append({n: _html.unescape(celdas[k].split('</td>')[0]).strip() for k, n in keep.items()})
    buf = ''
    paso = 1 << 20
    for i in range(0, len(file_bytes), paso):
        buf += file_bytes[i:i + paso].decode('utf-8', errors='ignore')
        partes = buf.split('<tr>')
        buf = partes.pop()
        for p in partes:
            procesar(p)
    procesar(buf)
    df = pd.DataFrame(filas)
    if df.empty:
        return df
    for c in ['Saldo', 'CPP', 'VTSaldo']:
        df[c] = pd.to_numeric(df[c].str.replace(',', '', regex=False), errors='coerce').fillna(0)
    df['CodAnterior'] = df['CodAnterior'].str.replace(r'^="?|"$', '', regex=True).str.strip()
    df['CodProd'] = df['CodProd'].map(_cod_txt)
    return df.drop_duplicates('CodProd')

def leer_sni(file_bytes):
    df = pd.read_excel(io.BytesIO(file_bytes))
    df.columns = [str(c).strip().lower() for c in df.columns]
    req = ['sku', 'producto', 'numerolote', 'cantidad']
    if any(c not in df.columns for c in req):
        return pd.DataFrame()
    df['cantidad'] = pd.to_numeric(df['cantidad'], errors='coerce').fillna(0)
    df['valortotal'] = pd.to_numeric(df.get('valortotal', 0), errors='coerce').fillna(0)
    df['L'] = df['numerolote'].map(normalizar_lote)
    df['sku'] = df['sku'].astype(str).str.strip()
    return df

def calcular_cuadre_sistemas(b_exis, b_ingr, b_cons, b_sni, b_esbye, b_unif=None):
    errores = []
    exis = tabla_con_encabezado(leer_excel_crudo(b_exis), ['Codigo', 'Producto', 'Lote', 'F. Cad', 'Existen'])
    ingr = tabla_con_encabezado(leer_excel_crudo(b_ingr), ['Tipo de Ingreso', 'Producto', 'Cantidad'])
    cons = tabla_con_encabezado(leer_excel_crudo(b_cons), ['Tipo Egreso', 'Producto', 'Cantidad'])
    sni = leer_sni(b_sni)
    esb = leer_esbye_html(b_esbye)
    for nom, d_ in [("Existencias en stock (Medisys)", exis), ("Ingresos (Medisys)", ingr), ("Consumos (Medisys)", cons),
                    ("Stock SNI", sni), ("Reporte de productos eSbye", esb)]:
        if d_.empty:
            errores.append(f"No se reconoció el archivo **{nom}**. ¿Lo subió en la casilla correcta?")
    if errores:
        return None, errores

    # --- Medisys existencias por lote ---
    exis = exis[exis['Codigo'].astype(str).str.strip() != ''].copy()
    exis['Existen'] = pd.to_numeric(exis['Existen'], errors='coerce')
    exis = exis[exis['Existen'].notna()]
    exis['Total'] = pd.to_numeric(exis.get('Total'), errors='coerce').fillna(0) if 'Total' in exis else 0
    exis['Codigo'] = exis['Codigo'].astype(str).str.strip()
    exis['L'] = exis['Lote'].map(normalizar_lote)
    exis['ESB'] = exis['ESBAY'].map(_cod_txt) if 'ESBAY' in exis else ''
    exis['F. Cad'] = a_fecha(exis['F. Cad'])
    # Completar código eSbye faltante desde ingresos / consumos
    def _mapa(df_):
        cm = col_codigo(df_) or 'Código Medisys'
        ce = next((c for c in df_.columns if c.upper().startswith('ESB')), None)
        if cm not in df_ or ce is None:
            return pd.Series(dtype=str)
        x = pd.DataFrame({'c': df_[cm].astype(str).str.strip(), 'e': df_[ce].map(_cod_txt)})
        x = x[x['e'] != '']
        return x.drop_duplicates('c').set_index('c')['e']
    alt = pd.concat([_mapa(ingr), _mapa(cons)])
    alt = alt[~alt.index.duplicated()]
    falta = exis['ESB'] == ''
    exis.loc[falta, 'ESB'] = exis.loc[falta, 'Codigo'].map(alt).fillna('')

    # --- Movimientos 2026 por código eSbye ---
    for d_ in (ingr, cons):
        ce = next((c for c in d_.columns if c.upper().startswith('ESB')), None)
        d_['E'] = d_[ce].map(_cod_txt) if ce else ''
        d_['Cantidad'] = pd.to_numeric(d_['Cantidad'], errors='coerce').fillna(0)
    ingr['Tipo de Ingreso'] = ingr['Tipo de Ingreso'].astype(str).str.strip().str.upper()
    cons['Tipo Egreso'] = cons['Tipo Egreso'].astype(str).str.strip().str.upper()
    ing_np = ingr[(ingr['Tipo de Ingreso'] != 'PROVEEDOR') & (ingr['E'] != '')].pivot_table(index='E', columns='Tipo de Ingreso', values='Cantidad', aggfunc='sum').fillna(0)
    egr = cons[cons['E'] != ''].pivot_table(index='E', columns='Tipo Egreso', values='Cantidad', aggfunc='sum').fillna(0)
    ing_prov = ingr[(ingr['Tipo de Ingreso'] == 'PROVEEDOR') & (ingr['E'] != '')].groupby('E')['Cantidad'].sum().rename('ING. PROVEEDOR 2026 (ya en eSbye)')
    _nom_mov = pd.concat([ingr[ingr['E'] != ''][['E', 'Producto']], cons[cons['E'] != ''][['E', 'Producto']]]).drop_duplicates('E').set_index('E')['Producto'].rename('ProdMov')
    tot_ing = ing_np.sum(axis=1).rename('TOTAL ING. 2026 NO PROVEEDOR')
    tot_egr = egr.sum(axis=1).rename('TOTAL EGRESOS 2026')
    ing_np = ing_np.add_prefix('ING ')
    egr = egr.add_prefix('EGR ')

    # --- SNI ---
    ant2cod = esb.drop_duplicates('CodAnterior').set_index('CodAnterior')['CodProd']
    sni['ESB'] = sni['sku'].str.rsplit('-', n=1).str[0].map(ant2cod)
    sni_pos = sni[sni['cantidad'] > 0]

    # ===== 1. MEDISYS vs SNI por lote (función compartida) =====
    v1 = _cruzar_medisys_sni_por_lote(exis, sni_pos)

    # ===== 2 y 3. Por ficha eSbye =====
    ok = exis['ESB'] != ''
    mE = exis[ok].groupby('ESB').agg(CodMed=('Codigo', _unir_txt), NMed=('Codigo', 'nunique'), ProdMed=('Producto', _unir_txt),
                                      CantMed=('Existen', 'sum'), ValMed=('Total', 'sum'))
    sE = sni_pos.dropna(subset=['ESB']).groupby('ESB').agg(SKU=('sku', _unir_txt), CantSNI=('cantidad', 'sum'))
    eE = esb.set_index('CodProd')[['Tipo', 'Descripcion', 'UM', 'Saldo', 'CPP', 'VTSaldo']]
    stock_bod = mE['CantMed'].rename('STOCK BODEGA MEDISYS')
    if b_unif:
        un = tabla_con_encabezado(leer_excel_crudo(b_unif), ['Código', 'Producto'])
        c_bod = next((c for c in un.columns if c.upper().startswith('BOD FARM')), None)
        c_esb = next((c for c in un.columns if c.upper().startswith('ESBA') or c.upper().startswith('ESBY')), None)
        if c_bod and c_esb:
            un = un[~un['Código'].astype(str).str.upper().str.contains('TOTAL')]
            un['_E'] = un[c_esb].map(_cod_txt)
            _cod2esb = exis[exis['ESB'] != ''].drop_duplicates('Codigo').set_index('Codigo')['ESB']
            _vac = un['_E'] == ''
            un.loc[_vac, '_E'] = un.loc[_vac, 'Código'].astype(str).str.strip().map(_cod2esb).fillna('')
            un['_B'] = pd.to_numeric(un[c_bod], errors='coerce').fillna(0)
            stock_bod = un[un['_E'] != ''].groupby('_E')['_B'].sum().rename('STOCK BODEGA MEDISYS')
    keys = sorted(set(mE.index) | set(sE.index) | set(stock_bod[stock_bod > 0].index) | set(tot_ing[tot_ing > 0].index) | set(tot_egr[tot_egr > 0].index))
    F = (pd.DataFrame(index=pd.Index(keys, name='Cód. eSbye')).join(mE).join(sE).join(eE)
         .join(tot_ing).join(ing_np).join(tot_egr).join(egr).join(ing_prov).join(stock_bod).join(_nom_mov))
    num = ['CantMed', 'ValMed', 'CantSNI', 'Saldo', 'CPP', 'VTSaldo', 'TOTAL ING. 2026 NO PROVEEDOR', 'TOTAL EGRESOS 2026',
           'ING. PROVEEDOR 2026 (ya en eSbye)', 'STOCK BODEGA MEDISYS'] + list(ing_np.columns) + list(egr.columns)
    F[num] = F[num].fillna(0)
    F['NMed'] = F['NMed'].fillna(0)
    F['ProdMed'] = F['ProdMed'].fillna(F['ProdMov'])
    # Cuadre por movimientos (lo pedido): eSbye + ingresos a realizar − egresos a realizar vs stock de bodega Medisys
    F['INGRESOS A REALIZAR'] = F['TOTAL ING. 2026 NO PROVEEDOR']
    F['EGRESOS A REALIZAR'] = F['TOTAL EGRESOS 2026']
    F['eSbye DESPUÉS DE CARGAR'] = F['Saldo'] + F['INGRESOS A REALIZAR'] - F['EGRESOS A REALIZAR']
    F['DIFERENCIA FINAL vs MEDISYS'] = F['STOCK BODEGA MEDISYS'] - F['eSbye DESPUÉS DE CARGAR']
    def _sin_stock(r):
        o = []
        if r['STOCK BODEGA MEDISYS'] <= 0 and r['INGRESOS A REALIZAR'] > 0:
            o.append('INGRESADO EN EL PERÍODO · YA SIN STOCK EN BODEGA')
        if r['STOCK BODEGA MEDISYS'] <= 0 and r['EGRESOS A REALIZAR'] > 0:
            o.append('CONSUMIDO EN EL PERÍODO · YA SIN STOCK EN BODEGA')
        return ' | '.join(o)
    F['ALERTA SIN STOCK'] = F.apply(_sin_stock, axis=1)
    F['CUADRE POR MOVIMIENTOS'] = np.where(F['DIFERENCIA FINAL vs MEDISYS'].abs() < 1, 'CUADRA ✔',
                                  np.where(F['DIFERENCIA FINAL vs MEDISYS'] > 0, 'FALTA INGRESAR (Medisys tiene más)', 'FALTA EGRESAR (eSbye tiene más)'))
    F['Esperado eSbye'] = F['Saldo'] + F['TOTAL ING. 2026 NO PROVEEDOR'] - F['TOTAL EGRESOS 2026']
    F['Brecha movimientos'] = F['CantMed'] - F['Esperado eSbye']
    F['Dif. Medisys − SNI'] = F['CantMed'] - F['CantSNI']
    F['Diferencia (Medisys − eSbye)'] = F['CantMed'] - F['Saldo']
    F['Movimiento a cargar'] = np.where(F['Diferencia (Medisys − eSbye)'] > 0, 'INGRESO', np.where(F['Diferencia (Medisys − eSbye)'] < 0, 'EGRESO', 'CUADRADO'))
    F['Cant. a cargar'] = F['Diferencia (Medisys − eSbye)'].abs()
    cu_med = F['ValMed'] / F['CantMed'].where(F['CantMed'] > 0)
    F['Costo unit. carga'] = np.where(F['Movimiento a cargar'] == 'INGRESO', cu_med.fillna(F['CPP']), F['CPP']).round(4)
    F['Valor carga $'] = (F['Cant. a cargar'] * F['Costo unit. carga']).round(2)
    F['_sim'] = [(_difflib.SequenceMatcher(None, _norm_nombre(str(a).split(' / ')[0]), _norm_nombre(b)).ratio() if isinstance(b, str) and b else 0)
                 for a, b in zip(F['ProdMed'], F['Descripcion'])]
    def _obs(r):
        o = []
        if not isinstance(r['Descripcion'], str) or not r['Descripcion']:
            o.append('CÓDIGO NO EXISTE EN eSbye')
        elif r['_sim'] < 0.4 and isinstance(r['ProdMed'], str):
            o.append('NOMBRE MUY DISTINTO: VERIFICAR FICHA')
        if not isinstance(r['ProdMed'], str) or not r['ProdMed']:
            o.append('NO EXISTE EN MEDISYS (SOLO SNI): CONFIRMAR ANTES DE EGRESAR')
        if r['NMed'] > 1:
            o.append(f"{int(r['NMed'])} PRODUCTOS MEDISYS SUMADOS EN 1 FICHA")
        if r['CantMed'] > 0 and r['Saldo'] > 0:
            q = r['Saldo'] / r['CantMed']
            if q >= 2 and abs(q - round(q)) < 1e-9:
                o.append(f"eSbye = {int(round(q))}× MEDISYS: ¿UNIDAD DE MEDIDA?")
        if abs(r['Brecha movimientos']) < 1:
            o.append('MOVIMIENTOS 2026 EXPLICAN LA DIFERENCIA ✔')
        return ' | '.join(o)
    F['Observación'] = F.apply(_obs, axis=1)
    F['POR REVISAR'] = F['Observación'].str.contains('NO EXISTE|DISTINTO|¿UNIDAD', regex=True)
    F = F.drop(columns='_sim').reset_index()
    F['ESTADO 3 SISTEMAS'] = np.where((F['Dif. Medisys − SNI'].abs() < 1) & (F['Diferencia (Medisys − eSbye)'].abs() < 1), 'LOS 3 CUADRAN',
                             np.where(F['Dif. Medisys − SNI'].abs() < 1, 'MEDISYS = SNI · eSbye DIFIERE',
                             np.where(F['Diferencia (Medisys − eSbye)'].abs() < 1, 'MEDISYS = eSbye · SNI DIFIERE', 'LOS 3 DIFIEREN')))

    sin_cod = exis[~ok].groupby('Codigo').agg(Producto=('Producto', 'first'), Cantidad=('Existen', 'sum'), Valor=('Total', 'sum')).reset_index()
    sin_cod.columns = ['Código Medisys', 'Producto', 'Cantidad', 'Valor $']
    return {'v1': v1, 'F': F, 'sin_cod': sin_cod, 'cols_ing': list(ing_np.columns), 'cols_egr': list(egr.columns)}, []

def calcular_cuadre_medisys_sni(b_exis, b_sni):
    """Cruce por pares: solo Medisys (existencias por lote) vs SNI (stock por lote)."""
    errores = []
    exis = tabla_con_encabezado(leer_excel_crudo(b_exis), ['Codigo', 'Producto', 'Lote', 'F. Cad', 'Existen'])
    sni = leer_sni(b_sni)
    for nom, d_ in [("Existencias en stock (Medisys)", exis), ("Stock SNI", sni)]:
        if d_.empty:
            errores.append(f"No se reconoció el archivo **{nom}**. ¿Lo subió en la casilla correcta?")
    if errores:
        return None, errores
    exis = exis[exis['Codigo'].astype(str).str.strip() != ''].copy()
    exis['Existen'] = pd.to_numeric(exis['Existen'], errors='coerce')
    exis = exis[exis['Existen'].notna()]
    exis['Total'] = pd.to_numeric(exis.get('Total'), errors='coerce').fillna(0) if 'Total' in exis else 0
    exis['Codigo'] = exis['Codigo'].astype(str).str.strip()
    exis['L'] = exis['Lote'].map(normalizar_lote)
    exis['ESB'] = exis['ESBAY'].map(_cod_txt) if 'ESBAY' in exis else ''
    exis['F. Cad'] = a_fecha(exis['F. Cad'])
    sni_pos = sni[sni['cantidad'] > 0]
    v1 = _cruzar_medisys_sni_por_lote(exis, sni_pos)
    return {'v1': v1}, []

def calcular_cuadre_medisys_esbye(b_unif, b_esbye):
    """Cruce por pares: solo Medisys (stock unificado por producto) vs eSbye, primero por código eSbye y luego por CUM."""
    errores = []
    unif = tabla_con_encabezado(leer_excel_crudo(b_unif), ['Código', 'Producto', 'Total'])
    esb = leer_esbye_html(b_esbye)
    for nom, d_ in [("Stock unificado (Medisys)", unif), ("Reporte de productos eSbye", esb)]:
        if d_.empty:
            errores.append(f"No se reconoció el archivo **{nom}**. ¿Lo subió en la casilla correcta?")
    if errores:
        return None, errores
    unif = unif[unif['Código'].astype(str).str.strip() != ''].copy()
    unif = unif[~unif['Código'].astype(str).str.upper().str.contains('TOTAL')]
    unif['Código'] = unif['Código'].astype(str).str.strip()
    col_total = next((c for c in unif.columns if c.strip().upper() == 'TOTAL'), None)
    unif['Stock Total'] = pd.to_numeric(unif[col_total], errors='coerce').fillna(0) if col_total else 0
    unif['ESB'] = unif['ESBAY'].map(_cod_txt) if 'ESBAY' in unif else ''
    unif['CUMM'] = unif['CUM'].map(lambda x: str(x).strip().upper()) if 'CUM' in unif else ''

    esb_idx_cod = esb.set_index('CodProd')
    esb_cum = esb.copy()
    esb_cum['_cum_ant'] = esb_cum['CodAnterior'].astype(str).str.strip().str.upper()

    mE = unif[unif['ESB'] != ''].groupby('ESB').agg(CodMed=('Código', _unir_txt), NMed=('Código', 'nunique'),
                                                     ProdMed=('Producto', _unir_txt), CantMed=('Stock Total', 'sum'),
                                                     CUMM=('CUMM', 'first')).reset_index()
    filas = []
    usados_esb = set()
    for _, r in mE.iterrows():
        if r['ESB'] in esb_idx_cod.index:
            e = esb_idx_cod.loc[r['ESB']]
            if isinstance(e, pd.DataFrame):
                e = e.iloc[0]
            filas.append({'Cód. eSbye': r['ESB'], 'Cruce usado': 'CÓDIGO eSbye', 'CodMed': r['CodMed'], 'NMed': r['NMed'],
                         'ProdMed': r['ProdMed'], 'CantMed': r['CantMed'], 'Descripcion': e['Descripcion'], 'Tipo': e['Tipo'],
                         'UM': e['UM'], 'Saldo': e['Saldo'], 'CPP': e['CPP'], 'VTSaldo': e['VTSaldo']})
            usados_esb.add(r['ESB'])
        else:
            # Respaldo: buscar por CUM contra el código anterior de eSbye
            cum = str(r['CUMM']).strip().upper()
            match = esb_cum[esb_cum['_cum_ant'] == cum] if cum else pd.DataFrame()
            if not match.empty:
                e = match.iloc[0]
                filas.append({'Cód. eSbye': e['CodProd'], 'Cruce usado': 'CUM (respaldo)', 'CodMed': r['CodMed'], 'NMed': r['NMed'],
                             'ProdMed': r['ProdMed'], 'CantMed': r['CantMed'], 'Descripcion': e['Descripcion'], 'Tipo': e['Tipo'],
                             'UM': e['UM'], 'Saldo': e['Saldo'], 'CPP': e['CPP'], 'VTSaldo': e['VTSaldo']})
                usados_esb.add(e['CodProd'])
            else:
                filas.append({'Cód. eSbye': '', 'Cruce usado': 'SIN COINCIDENCIA', 'CodMed': r['CodMed'], 'NMed': r['NMed'],
                             'ProdMed': r['ProdMed'], 'CantMed': r['CantMed'], 'Descripcion': '', 'Tipo': '', 'UM': '',
                             'Saldo': 0.0, 'CPP': 0.0, 'VTSaldo': 0.0})
    # Medisys sin código eSbye en absoluto (no se pudo intentar el cruce por eSbye ni CUM)
    sin_esb = unif[unif['ESB'] == '']
    if not sin_esb.empty:
        g2 = sin_esb.groupby('CUMM' if 'CUMM' in sin_esb else sin_esb.index).agg(
            CodMed=('Código', _unir_txt), NMed=('Código', 'nunique'), ProdMed=('Producto', _unir_txt), CantMed=('Stock Total', 'sum'))
        for cum, r in g2.iterrows():
            cum = str(cum).strip().upper()
            match = esb_cum[esb_cum['_cum_ant'] == cum] if cum else pd.DataFrame()
            if not match.empty and match.iloc[0]['CodProd'] not in usados_esb:
                e = match.iloc[0]
                filas.append({'Cód. eSbye': e['CodProd'], 'Cruce usado': 'CUM (respaldo)', 'CodMed': r['CodMed'], 'NMed': r['NMed'],
                             'ProdMed': r['ProdMed'], 'CantMed': r['CantMed'], 'Descripcion': e['Descripcion'], 'Tipo': e['Tipo'],
                             'UM': e['UM'], 'Saldo': e['Saldo'], 'CPP': e['CPP'], 'VTSaldo': e['VTSaldo']})
            else:
                filas.append({'Cód. eSbye': '', 'Cruce usado': 'SIN COINCIDENCIA', 'CodMed': r['CodMed'], 'NMed': r['NMed'],
                             'ProdMed': r['ProdMed'], 'CantMed': r['CantMed'], 'Descripcion': '', 'Tipo': '', 'UM': '',
                             'Saldo': 0.0, 'CPP': 0.0, 'VTSaldo': 0.0})
    F = pd.DataFrame(filas)
    # eSbye con saldo que no se emparejó con ningún producto de Medisys
    esb_pos = esb[esb['Saldo'] > 0]
    solo_esb = esb_pos[~esb_pos['CodProd'].isin(usados_esb)][['CodProd', 'Descripcion', 'Tipo', 'UM', 'Saldo', 'CPP', 'VTSaldo']].copy()
    solo_esb['Cruce usado'] = 'SOLO EN eSbye'
    solo_esb = solo_esb.rename(columns={'CodProd': 'Cód. eSbye'})
    for c in ['CodMed', 'ProdMed']:
        solo_esb[c] = ''
    solo_esb['NMed'] = 0
    solo_esb['CantMed'] = 0.0
    F = pd.concat([F, solo_esb], ignore_index=True)
    F['Diferencia (Medisys − eSbye)'] = F['CantMed'] - F['Saldo']
    F['ESTADO'] = np.where(F['Cód. eSbye'] == '', 'SOLO EN MEDISYS (sin código eSbye)',
                   np.where(F['Cruce usado'] == 'SOLO EN eSbye', 'SOLO EN eSbye',
                   np.where(F['Diferencia (Medisys − eSbye)'].abs() < 0.5, 'CUADRA', 'DIFERENCIA')))
    F['ACCIÓN'] = np.where(F['ESTADO'] == 'CUADRA', 'OK',
                   np.where(F['Diferencia (Medisys − eSbye)'] > 0, 'INGRESAR EN eSbye',
                   np.where(F['Diferencia (Medisys − eSbye)'] < 0, 'EGRESAR DE eSbye', 'OK')))
    F = F.rename(columns={'CodMed': 'Código(s) Medisys', 'ProdMed': 'Producto(s) Medisys', 'NMed': 'N° prod. Medisys',
                          'CantMed': 'Stock Medisys', 'Descripcion': 'Producto eSbye (ficha MSP)', 'Tipo': 'Grupo eSbye',
                          'Saldo': 'Stock eSbye', 'CPP': 'Costo prom. eSbye', 'VTSaldo': 'Valor eSbye $'})
    orden_e2 = {'DIFERENCIA': 0, 'SOLO EN MEDISYS (sin código eSbye)': 1, 'SOLO EN eSbye': 2, 'CUADRA': 3}
    cols = ['ESTADO', 'ACCIÓN', 'Diferencia (Medisys − eSbye)', 'Código(s) Medisys', 'Producto(s) Medisys', 'N° prod. Medisys',
            'Stock Medisys', 'Cód. eSbye', 'Producto eSbye (ficha MSP)', 'Grupo eSbye', 'UM', 'Stock eSbye', 'Costo prom. eSbye',
            'Valor eSbye $', 'Cruce usado']
    v2 = F[cols].assign(_o=F['ESTADO'].map(orden_e2)).sort_values(['_o', 'Producto(s) Medisys']).drop(columns='_o').reset_index(drop=True)
    return {'v2': v2}, []

def _cruzar_medisys_sni_por_lote(exis, sni_pos):
    """Función compartida: cruce Medisys vs SNI por lote + producto (usada tanto en el cruce por pares como en el de los 3 sistemas)."""
    med_l = exis.groupby(['Codigo', 'L'], as_index=False).agg(Producto=('Producto', 'first'),
                                                              Pres=('Presentación', 'first') if 'Presentación' in exis else ('Producto', 'first'),
                                                              ESB=('ESB', 'first'), Cad=('F. Cad', 'min'), Cant=('Existen', 'sum'), Valor=('Total', 'sum'),
                                                              SKUM=('SKU', 'first') if 'SKU' in exis else ('Codigo', 'first'),
                                                              CUMM=('CUM', 'first') if 'CUM' in exis else ('Codigo', 'first'))
    if 'SKU' not in exis:
        med_l['SKUM'] = ''
    if 'CUM' not in exis:
        med_l['CUMM'] = ''
    sni_l = sni_pos.groupby(['sku', 'L'], as_index=False).agg(ProductoSNI=('producto', 'first'),
                                                               ESB=('ESB', 'first') if 'ESB' in sni_pos else ('sku', 'first'),
                                                               CadSNI=('fechacaducidad', 'min') if 'fechacaducidad' in sni_pos else ('producto', 'first'),
                                                               CantSNI=('cantidad', 'sum'), ValorSNI=('valortotal', 'sum'))
    if 'ESB' not in sni_pos:
        sni_l['ESB'] = np.nan
    med_l = med_l.reset_index(drop=True)
    sni_l = sni_l.reset_index(drop=True)
    med_l['_im'] = med_l.index
    sni_l['_is'] = sni_l.index
    cand = med_l[['_im', 'L', 'SKUM', 'CUMM', 'ESB', 'Producto', 'Cant']].merge(
        sni_l[['_is', 'L', 'sku', 'ESB', 'ProductoSNI', 'CantSNI']], on='L', suffixes=('', '_s'))
    def _u(x):
        x = '' if x is None or (isinstance(x, float) and np.isnan(x)) else str(x).strip().upper()
        return '' if x in ('NAN', 'NONE') else x
    if len(cand):
        sku_m = cand['SKUM'].map(_u); cum_m = cand['CUMM'].map(_u)
        sku_s = cand['sku'].map(_u); cum_s = sku_s.str.rsplit('-', n=1).str[0]
        esb_m = cand['ESB'].map(_u); esb_s = cand['ESB_s'].map(_u)
        sim = [_difflib.SequenceMatcher(None, _norm_nombre(a_), _norm_nombre(b_)).ratio() for a_, b_ in zip(cand['Producto'], cand['ProductoSNI'])]
        cand['_score'] = ((sku_m != '') & (sku_m == sku_s)) * 100 + ((cum_m != '') & (cum_m == cum_s)) * 50 + \
                         ((esb_m != '') & (esb_m == esb_s)) * 30 + np.array(sim) * 20 + (cand['Cant'] == cand['CantSNI']) * 10
        n_m = cand.groupby('L')['_im'].transform('nunique'); n_s = cand.groupby('L')['_is'].transform('nunique')
        unico = (n_m == 1) & (n_s == 1)
        cand['_ok'] = unico | (cand['_score'] >= 12)
        cand = cand[cand['_ok']].sort_values('_score', ascending=False)
        usados_m, usados_s, pares = set(), set(), []
        for im, is_ in zip(cand['_im'], cand['_is']):
            if im in usados_m or is_ in usados_s:
                continue
            usados_m.add(im); usados_s.add(is_); pares.append((im, is_))
    else:
        pares = []
    pares = pd.DataFrame(pares, columns=['_im', '_is'])
    cols_s = ['_is', 'sku', 'ProductoSNI', 'CadSNI', 'CantSNI', 'ValorSNI']
    both = pares.merge(med_l, on='_im').merge(sni_l[cols_s], on='_is')
    solo_med = med_l[~med_l['_im'].isin(pares['_im'])]
    solo_sni = sni_l[~sni_l['_is'].isin(pares['_is'])]
    v1 = pd.concat([both, solo_med, solo_sni], ignore_index=True).drop(columns=['_im', '_is'], errors='ignore')
    lotes_compartidos = set(med_l.groupby('L')['Codigo'].nunique().loc[lambda x: x > 1].index) | \
                        set(sni_l.groupby('L')['sku'].nunique().loc[lambda x: x > 1].index)
    v1['_lote_comp'] = v1['L'].isin(lotes_compartidos)
    v1['Cant'] = v1['Cant'].fillna(0)
    v1['CantSNI'] = v1['CantSNI'].fillna(0)
    v1['Diferencia'] = v1['Cant'] - v1['CantSNI']
    v1['ESTADO'] = np.where(v1['Codigo'].isna(), 'SOLO EN SNI', np.where(v1['sku'].isna(), 'SOLO EN MEDISYS',
                            np.where(v1['Diferencia'].abs() < 0.5, 'CUADRA', 'DIFERENCIA')))
    def _limpio(x):
        x = '' if x is None or (isinstance(x, float) and np.isnan(x)) else str(x).strip().upper()
        return '' if x in ('NAN', 'NONE') else x
    v1['SKUM'] = v1['SKUM'].map(_limpio)
    v1['CUMM'] = v1['CUMM'].map(_limpio)
    v1['_sku_s'] = v1['sku'].map(_limpio)
    v1['CUM SNI'] = v1['_sku_s'].map(lambda x: ' / '.join(dict.fromkeys(t.strip().rsplit('-', 1)[0] for t in x.split(' / ') if t.strip())) if x else '')
    def _coinc(r):
        if not r['_sku_s'] or (not r['SKUM'] and not r['CUMM']):
            return '—'
        skus = [t.strip() for t in r['_sku_s'].split(' / ')]
        cums = [t.strip() for t in r['CUM SNI'].split(' / ')]
        ok_sku = r['SKUM'] in skus if r['SKUM'] else False
        ok_cum = r['CUMM'] in cums if r['CUMM'] else False
        if ok_sku:
            return 'SÍ'
        if ok_cum:
            return 'SOLO CUM (SKU distinto)'
        return 'NO: REVISAR CÓDIGO EN SNI'
    v1['¿CÓDIGO COINCIDE?'] = v1.apply(_coinc, axis=1)
    def _accion(r):
        d = r['Diferencia']
        if abs(d) < 0.5:
            return 'OK'
        return 'INGRESAR EN SNI' if d > 0 else 'EGRESAR EN SNI'
    v1['ACCIÓN EN SNI'] = v1.apply(_accion, axis=1)
    v1['CANT. A AJUSTAR'] = v1['Diferencia'].abs()
    def _obs1_base(r):
        if r['ESTADO'] == 'SOLO EN MEDISYS':
            return 'Lote existe en Medisys y no en SNI: ingresar el lote en SNI'
        if r['ESTADO'] == 'SOLO EN SNI':
            return 'Lote existe en SNI y no en Medisys: verificar y egresar de SNI'
        o = []
        if r['ESTADO'] == 'DIFERENCIA':
            o.append(('Medisys tiene ' if r['Diferencia'] > 0 else 'SNI tiene ') + f"{abs(r['Diferencia']):,.0f} unid. más")
        if r['¿CÓDIGO COINCIDE?'].startswith('NO'):
            o.append(f"SNI lo tiene con SKU {r['_sku_s']} (CUM {r['CUM SNI']})")
        elif r['¿CÓDIGO COINCIDE?'].startswith('SOLO CUM'):
            o.append(f"SKU en SNI: {r['_sku_s']}")
        return ' · '.join(o)
    def _obs1(r):
        pref = 'LOTE COMPARTIDO CON OTRO PRODUCTO (emparejado por producto) · ' if r.get('_lote_comp') else ''
        return pref + _obs1_base(r)
    v1['OBSERVACIÓN'] = v1.apply(_obs1, axis=1)
    v1 = v1.rename(columns={'Codigo': 'Código Medisys', 'Producto': 'Producto Medisys', 'Pres': 'Presentación', 'L': 'LOTE', 'Cad': 'Caducidad Medisys',
                            'Cant': 'Cant. Medisys', 'Valor': 'Valor Medisys $', 'sku': 'SKU SNI', 'ProductoSNI': 'Producto SNI',
                            'CadSNI': 'Caducidad SNI', 'CantSNI': 'Cant. SNI', 'ValorSNI': 'Valor SNI $', 'ESB': 'Cód. eSbye',
                            'SKUM': 'SKU Medisys', 'CUMM': 'CUM Medisys'})
    v1['Caducidad SNI'] = pd.to_datetime(v1['Caducidad SNI'], errors='coerce')
    v1 = v1[['ESTADO', 'ACCIÓN EN SNI', 'CANT. A AJUSTAR', 'Código Medisys', 'Producto Medisys', 'Presentación', 'LOTE', 'Caducidad Medisys',
             'Cant. Medisys', 'Cant. SNI', 'Diferencia', 'CUM Medisys', 'SKU Medisys', 'CUM SNI', 'SKU SNI', '¿CÓDIGO COINCIDE?',
             'Producto SNI', 'Caducidad SNI', 'Valor Medisys $', 'Valor SNI $', 'Cód. eSbye', 'OBSERVACIÓN']]
    v1.insert(7, '¿LOTE COMPARTIDO?', np.where(v1['OBSERVACIÓN'].str.startswith('LOTE COMPARTIDO'), 'SÍ', ''))
    orden_e = {'DIFERENCIA': 0, 'SOLO EN MEDISYS': 1, 'SOLO EN SNI': 2, 'CUADRA': 3}
    return v1.assign(_o=v1['ESTADO'].map(orden_e)).sort_values(['_o', 'Producto Medisys']).drop(columns='_o').reset_index(drop=True)

def _tablas_cuadre(R_):
    F = R_['F']
    v2 = F[['Cód. eSbye', 'Descripcion', 'Tipo', 'UM', 'CodMed', 'ProdMed', 'NMed', 'STOCK BODEGA MEDISYS', 'Saldo',
            'ING. PROVEEDOR 2026 (ya en eSbye)', 'INGRESOS A REALIZAR', 'EGRESOS A REALIZAR', 'eSbye DESPUÉS DE CARGAR',
            'DIFERENCIA FINAL vs MEDISYS', 'CUADRE POR MOVIMIENTOS', 'ALERTA SIN STOCK', 'CPP', 'Observación']].rename(columns={
        'Descripcion': 'Producto eSbye (ficha MSP)', 'Tipo': 'Grupo eSbye', 'CodMed': 'Código(s) Medisys', 'ProdMed': 'Producto(s) Medisys',
        'NMed': 'N° prod. Medisys', 'Saldo': 'STOCK eSbye', 'CPP': 'Costo prom. eSbye'})
    _prio = np.where(v2['ALERTA SIN STOCK'] != '', 0, np.where(v2['CUADRE POR MOVIMIENTOS'].str.startswith('CUADRA'), 2, 1))
    v2 = v2.assign(_p=_prio).sort_values(['_p', 'Producto(s) Medisys'], na_position='last').drop(columns='_p').reset_index(drop=True)
    c3 = (['ESTADO 3 SISTEMAS', 'Cód. eSbye', 'Descripcion', 'CodMed', 'ProdMed', 'SKU', 'CantMed', 'CantSNI', 'Saldo', 'Dif. Medisys − SNI',
           'Diferencia (Medisys − eSbye)', 'TOTAL ING. 2026 NO PROVEEDOR'] + R_['cols_ing'] + ['TOTAL EGRESOS 2026'] + R_['cols_egr'] +
          ['Esperado eSbye', 'Brecha movimientos', 'Movimiento a cargar', 'Observación'])
    v3 = F[c3].rename(columns={'Descripcion': 'Producto eSbye (ficha MSP)', 'CodMed': 'Código(s) Medisys', 'ProdMed': 'Producto(s) Medisys',
                               'SKU': 'SKU(s) SNI', 'CantMed': 'MEDISYS', 'CantSNI': 'SNI', 'Saldo': 'eSbye',
                               'Esperado eSbye': 'Esperado eSbye (Saldo + Ing. no prov − Egresos)'})
    def carga(tipo):
        x = F[(F['Movimiento a cargar'] == tipo) & (~F['POR REVISAR'])]
        return x[['Cód. eSbye', 'Descripcion', 'UM', 'Cant. a cargar', 'Costo unit. carga', 'Valor carga $', 'CodMed', 'Observación']].rename(columns={
            'Descripcion': 'Descripción del producto', 'UM': 'Unidad', 'Cant. a cargar': 'Cantidad', 'Costo unit. carga': 'Costo unitario',
            'Valor carga $': 'Valor total', 'CodMed': 'Ref. Medisys'}).reset_index(drop=True)
    pr = F[F['POR REVISAR']][['Cód. eSbye', 'Descripcion', 'CodMed', 'ProdMed', 'CantMed', 'Saldo', 'Diferencia (Medisys − eSbye)',
                               'Movimiento a cargar', 'Observación']].rename(columns={
        'Descripcion': 'Producto eSbye', 'CodMed': 'Código(s) Medisys', 'ProdMed': 'Producto(s) Medisys', 'CantMed': 'Cant. Medisys', 'Saldo': 'Saldo eSbye'})
    pr['REVISIÓN (OK / corrección)'] = ''
    return {'v1': R_['v1'], 'v2': v2, 'v3': v3, 'ing': carga('INGRESO'), 'egr': carga('EGRESO'), 'pr': pr.reset_index(drop=True), 'sin': R_['sin_cod']}

def excel_cuadre(T_, hojas):
    """hojas: lista de claves de T_ a incluir (p. ej. ['v1'] o todas)."""
    import xlsxwriter
    from xlsxwriter.utility import xl_col_to_name
    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {'in_memory': True, 'nan_inf_to_errors': True})
    H = wb.add_format({'bold': 1, 'font_color': 'white', 'bg_color': '#1F4E78', 'border': 1, 'text_wrap': 1, 'valign': 'vcenter', 'align': 'center'})
    T1 = wb.add_format({'bold': 1, 'font_size': 13, 'font_color': 'white', 'bg_color': '#163A5F'})
    T2 = wb.add_format({'italic': 1, 'font_color': '#444444'})
    Nf = wb.add_format({'num_format': '#,##0', 'border': 1})
    Mf = wb.add_format({'num_format': '$#,##0.00', 'border': 1})
    Cf = wb.add_format({'border': 1})
    Df = wb.add_format({'num_format': 'dd/mm/yyyy', 'border': 1})
    rojo = wb.add_format({'bg_color': '#FDECEC', 'font_color': '#B00020'})
    verde = wb.add_format({'bg_color': '#E8F5E9', 'font_color': '#1B5E20'})
    nar = wb.add_format({'bg_color': '#FFF2E0', 'font_color': '#B45F06'})
    azul = wb.add_format({'bg_color': '#E3F2FD', 'font_color': '#0D47A1'})
    morado = wb.add_format({'bg_color': '#EDE7F6', 'font_color': '#5E35B1', 'bold': 1})
    corte = f"Corte: {ahora():%d/%m/%Y} · Bodega BOD FARM MEDICINAS Y PROC. MÉDICOS · Hospital Vicente Corral Moscoso"
    conf = {
        'v1': ("1 Medisys vs SNI", "CRUCE MEDISYS vs SNI (POR LOTE)",
               "Unión por número de lote · Medisys es el sistema principal: la acción indica lo que se debe hacer en SNI · Morado = código SKU/CUM distinto en SNI",
               ('ESTADO', [('DIFERENCIA', rojo), ('SOLO EN', nar), ('CUADRA', verde)])),
        'v2': ("2 Medisys vs eSbye", "CRUCE MEDISYS vs eSbye (POR FICHA MSP)",
               "Stock bodega Medisys (stock unificado BOD FARM) vs stock eSbye + ingresos 2026 no proveedor − egresos 2026 · Morado = movimiento en el período sin stock actual",
               ('ALERTA SIN STOCK', [('SIN STOCK', morado)])),
        'v3': ("3 Tres sistemas", "CRUCE DE LOS 3 SISTEMAS: MEDISYS · SNI · eSbye", "Esperado eSbye = saldo eSbye + ingresos 2026 no proveedor − egresos 2026",
               ('ESTADO 3 SISTEMAS', [('LOS 3 CUADRAN', verde), ('LOS 3 DIFIEREN', rojo), ('DIFIERE', nar)])),
        'ing': ("INGRESO MASIVO eSbye", "INGRESO MASIVO eSbye", "Costo = costo Medisys · Excluye fichas POR REVISAR", None),
        'egr': ("EGRESO MASIVO eSbye", "EGRESO MASIVO eSbye", "Costo = costo promedio ponderado eSbye · Excluye fichas POR REVISAR", None),
        'pr': ("POR REVISAR", "FICHAS POR REVISAR ANTES DE CARGAR", "Escriba OK o la corrección en la última columna", None),
        'sin': ("SIN CÓDIGO eSbye", "PRODUCTOS MEDISYS SIN CÓDIGO eSbye", "Asignar la ficha MSP manualmente", None),
    }
    anchos = {'Producto Medisys': 42, 'Producto SNI': 42, 'Producto eSbye (ficha MSP)': 45, 'Producto(s) Medisys': 42, 'Producto eSbye': 42,
              'Descripción del producto': 50, 'Producto': 50, 'Observación': 48, 'OBSERVACIÓN': 55, '¿CÓDIGO COINCIDE?': 26, 'ACCIÓN EN SNI': 18,
              'SKU Medisys': 22, 'SKU SNI': 22, 'CUM Medisys': 18, 'CUM SNI': 18, 'ALERTA SIN STOCK': 44, 'CUADRE POR MOVIMIENTOS': 30, 'Grupo eSbye': 26, 'ESTADO 3 SISTEMAS': 26, 'REVISIÓN (OK / corrección)': 30}
    for k in hojas:
        df = T_[k]
        nombre, titulo, sub, cond = conf[k]
        ws = wb.add_worksheet(nombre)
        ws.write(0, 0, titulo, T1); ws.set_row(0, 22)
        ws.write(1, 0, corte + " · " + sub, T2)
        for j, c in enumerate(df.columns):
            ws.write(3, j, c, H)
            ws.set_column(j, j, anchos.get(c, 14))
        ws.set_row(3, 32)
        for i, row in enumerate(df.itertuples(index=False), start=4):
            for j, (c, v) in enumerate(zip(df.columns, row)):
                if v is None or v is pd.NaT or (isinstance(v, float) and np.isnan(v)):
                    ws.write_blank(i, j, None, Cf)
                elif isinstance(v, pd.Timestamp):
                    ws.write_datetime(i, j, v.to_pydatetime(), Df)
                elif isinstance(v, (int, float, np.integer, np.floating)) and not isinstance(v, bool):
                    ws.write_number(i, j, float(v), Mf if ('$' in c or 'Costo' in c or c == 'Valor total') else Nf)
                else:
                    ws.write(i, j, str(v), Cf)
        ws.freeze_panes(4, 0)
        if len(df):
            ws.autofilter(3, 0, 3 + len(df), len(df.columns) - 1)
        if k == 'v1' and len(df):
            cc_ = df.columns.get_loc('¿CÓDIGO COINCIDE?'); L1 = xl_col_to_name(cc_)
            ws.conditional_format(4, cc_, 3 + len(df), cc_, {'type': 'formula', 'criteria': f'=ISNUMBER(SEARCH("NO:",${L1}5))', 'format': morado})
            ws.conditional_format(4, cc_, 3 + len(df), cc_, {'type': 'formula', 'criteria': f'=ISNUMBER(SEARCH("SOLO CUM",${L1}5))', 'format': morado})
            ca_ = df.columns.get_loc('ACCIÓN EN SNI'); LA = xl_col_to_name(ca_)
            ws.conditional_format(4, ca_, 3 + len(df), ca_, {'type': 'formula', 'criteria': f'=ISNUMBER(SEARCH("INGRESAR",${LA}5))', 'format': azul})
            ws.conditional_format(4, ca_, 3 + len(df), ca_, {'type': 'formula', 'criteria': f'=ISNUMBER(SEARCH("EGRESAR",${LA}5))', 'format': rojo})
        if k == 'v2' and len(df):
            L2 = xl_col_to_name(df.columns.get_loc('CUADRE POR MOVIMIENTOS'))
            ws.conditional_format(4, df.columns.get_loc('CUADRE POR MOVIMIENTOS'), 3 + len(df), df.columns.get_loc('CUADRE POR MOVIMIENTOS'),
                                  {'type': 'formula', 'criteria': f'=ISNUMBER(SEARCH("CUADRA",${L2}5))', 'format': verde})
            ws.conditional_format(4, df.columns.get_loc('CUADRE POR MOVIMIENTOS'), 3 + len(df), df.columns.get_loc('CUADRE POR MOVIMIENTOS'),
                                  {'type': 'formula', 'criteria': f'=ISNUMBER(SEARCH("FALTA",${L2}5))', 'format': nar})
        if cond and len(df):
            L_ = xl_col_to_name(df.columns.get_loc(cond[0]))
            for txt, fm in cond[1]:
                ws.conditional_format(4, 0, 3 + len(df), len(df.columns) - 1,
                                      {'type': 'formula', 'criteria': f'=ISNUMBER(SEARCH("{txt}",${L_}5))', 'format': fm})
    if len(hojas) > 1:
        ws = wb.add_worksheet("RESUMEN")
        ws.activate(); ws.set_first_sheet()
        ws.write(0, 0, "CUADRE DE SISTEMAS MEDISYS · SNI · eSbye", T1)
        ws.write(1, 0, corte, T2)
        ws.set_column(0, 0, 58); ws.set_column(1, 2, 20)
        c1 = T_['v1']['ESTADO'].value_counts()
        filas = [("1. MEDISYS vs SNI (por lote)", None, None),
                 ("Lotes que cuadran", c1.get('CUADRA', 0), None), ("Lotes con diferencia", c1.get('DIFERENCIA', 0), None),
                 ("Lotes solo en Medisys", c1.get('SOLO EN MEDISYS', 0), None), ("Lotes solo en SNI", c1.get('SOLO EN SNI', 0), None),
                 ("Stock Medisys / SNI (unid.)", T_['v1']['Cant. Medisys'].sum(), T_['v1']['Cant. SNI'].sum()),
                 ("INGRESAR en SNI: lotes / unidades", int((T_['v1']['ACCIÓN EN SNI'] == 'INGRESAR EN SNI').sum()),
                  T_['v1'].loc[T_['v1']['ACCIÓN EN SNI'] == 'INGRESAR EN SNI', 'CANT. A AJUSTAR'].sum()),
                 ("EGRESAR en SNI: lotes / unidades", int((T_['v1']['ACCIÓN EN SNI'] == 'EGRESAR EN SNI').sum()),
                  T_['v1'].loc[T_['v1']['ACCIÓN EN SNI'] == 'EGRESAR EN SNI', 'CANT. A AJUSTAR'].sum()),
                 ("Lotes con código SKU/CUM distinto en SNI", int(T_['v1']['¿CÓDIGO COINCIDE?'].str.startswith(('NO', 'SOLO CUM')).sum()), None),
                 ("2. MEDISYS vs eSbye (por ficha)", None, None),
                 ("Fichas comparadas", len(T_['v2']), None),
                 ("Cuadran con eSbye + ingresos − egresos", int(T_['v2']['CUADRE POR MOVIMIENTOS'].str.startswith('CUADRA').sum()), None),
                 ("Ingresos a realizar (unid.) / Egresos a realizar (unid.)", T_['v2']['INGRESOS A REALIZAR'].sum(), T_['v2']['EGRESOS A REALIZAR'].sum()),
                 ("Fichas con movimiento en el período y SIN stock (morado)", int((T_['v2']['ALERTA SIN STOCK'] != '').sum()), None),
                 ("INGRESO masivo: fichas / unidades", len(T_['ing']), T_['ing']['Cantidad'].sum()),
                 ("INGRESO masivo: valor $", T_['ing']['Valor total'].sum(), None),
                 ("EGRESO masivo: fichas / unidades", len(T_['egr']), T_['egr']['Cantidad'].sum()),
                 ("EGRESO masivo: valor $", T_['egr']['Valor total'].sum(), None),
                 ("Fichas POR REVISAR (fuera de la carga)", len(T_['pr']), None),
                 ("Productos Medisys sin código eSbye", len(T_['sin']), T_['sin']['Cantidad'].sum())]
        for i, (a, b_, c_) in enumerate(filas, start=3):
            ws.write(i, 0, a, H if b_ is None else Cf)
            if b_ is not None:
                ws.write_number(i, 1, float(b_), Mf if '$' in a else Nf)
            if c_ is not None:
                ws.write_number(i, 2, float(c_), Nf)
    wb.close()
    return out.getvalue()


# ==========================================
# TIEMPO DE CONSUMO: FORMATO OFICIAL (por producto y por lote)
# ==========================================
ALERTA_TC_VENCIDO = "⛔ VENCIDO"
ALERTA_TC_ROJO = "🔴 REDISTRIBUIR: caduca en ≤ 6 meses y no se consumirá (AM 00015-2019, Disp. Gral. CUARTA)"
ALERTA_TC_NARANJA = "🟠 VIGILAR: se agotará después de su caducidad"
ALERTA_TC_SOBRESTOCK = "🟣 SOBRESTOCK: cobertura excesiva para el consumo actual"

def _excluir_ingresos_recientes(lotes_df, datos, meses_ingreso_reciente):
    """Marca/filtra lotes cuyo último ingreso fue hace menos de meses_ingreso_reciente. Devuelve (df_sin_recientes, n_excluidos, df_con_bandera)."""
    hasta = datos['hasta']
    ingr = datos['ingresos'].copy()
    ingr['LoteN'] = ingr['Lote'].map(normalizar_lote)
    ult = ingr.groupby(['Codigo', 'LoteN'])['Fecha'].max()
    df = lotes_df.copy()
    df['LoteN'] = df['Lote'].map(normalizar_lote)
    df['Último ingreso lote'] = pd.to_datetime([ult.get((c, l), pd.NaT) for c, l in zip(df['Código'], df['LoteN'])])
    df['Último ingreso lote'] = df['Último ingreso lote'].fillna(df.get('Fecha de ingreso'))
    limite = hasta - pd.DateOffset(months=meses_ingreso_reciente)
    recientes = df['Último ingreso lote'].notna() & (df['Último ingreso lote'] > limite)
    return df[~recientes].copy(), int(recientes.sum())

def tabla_tiempo_consumo_producto(res, datos, meses_sobrestock=12):
    """Todos los productos con stock: cobertura, agotamiento y alertas (vencido / próximo a caducar sin consumirse / sobrestock)."""
    base = res['base'].copy()
    if base.empty:
        return base
    hasta = datos['hasta']
    base['Días para agotarse'] = (base['Fecha_Agotamiento'] - hasta).dt.days
    base['Agota antes de caducar'] = base['Fecha_Agotamiento'] <= base['Proxima_Caducidad']

    def alerta(r):
        o = []
        if pd.notna(r['Proxima_Caducidad']) and r['Proxima_Caducidad'] < hasta:
            o.append(ALERTA_TC_VENCIDO)
        elif pd.notna(r['Proxima_Caducidad']) and (r['Proxima_Caducidad'] - hasta).days <= 183 and not r['Agota antes de caducar']:
            o.append(ALERTA_TC_ROJO)
        elif pd.notna(r['Proxima_Caducidad']) and not r['Agota antes de caducar']:
            o.append(ALERTA_TC_NARANJA)
        if pd.notna(r['Meses_Cobertura']) and r['Meses_Cobertura'] > meses_sobrestock:
            o.append(ALERTA_TC_SOBRESTOCK)
        return ' | '.join(o)
    base['Alerta normativa'] = base.apply(alerta, axis=1)

    out = base[['Codigo', 'Producto', 'Presentación', 'Stock Total', 'Lotes', 'Valor_Stock', 'Consumo_Mensual', 'Meses_Cobertura',
                'Fecha_Agotamiento', 'Proxima_Caducidad', 'Dias_Sin_Movimiento', 'Alerta normativa']].copy()
    out = out.rename(columns={'Codigo': 'Código', 'Stock Total': 'STOCK BODEGA', 'Lotes': 'N° LOTES', 'Valor_Stock': 'VALOR STOCK $',
                              'Consumo_Mensual': 'CONSUMO MENSUAL PROM.', 'Meses_Cobertura': 'MESES DE COBERTURA',
                              'Fecha_Agotamiento': 'AGOTAMIENTO ESTIMADO', 'Proxima_Caducidad': 'PRÓXIMA CADUCIDAD',
                              'Dias_Sin_Movimiento': 'DÍAS SIN SALIDA'})
    prioridad = out['Alerta normativa'].map(lambda a: 0 if 'VENCIDO' in a else (1 if 'REDISTRIBUIR' in a else (2 if 'VIGILAR' in a else (3 if a else 4))))
    return out.assign(_p=prioridad).sort_values(['_p', 'MESES DE COBERTURA'], ascending=[True, False], na_position='last').drop(columns='_p').reset_index(drop=True)

def tabla_tiempo_consumo_lote(res, lotes_enr, datos, meses_ingreso_reciente=2, meses_sobrestock=12):
    """Todos los lotes con existencias: riesgo de no consumirse, sobrestock y exclusión de ingresos recientes."""
    if lotes_enr.empty:
        return lotes_enr, 0
    base = res['base'].set_index('Codigo')
    df, excluidos = _excluir_ingresos_recientes(lotes_enr, datos, meses_ingreso_reciente)
    df['MESES DE COBERTURA'] = df['Código'].map(base['Meses_Cobertura'])
    df['AGOTAMIENTO ESTIMADO'] = df['Código'].map(base['Fecha_Agotamiento'])

    def alerta_extra(r):
        if r['Estado'] == '⛔ VENCIDO':
            return ALERTA_TC_VENCIDO
        if r['Estado'] == '🔴 RIESGO ALTO':
            return ALERTA_TC_ROJO
        if r['Estado'] == '🟠 RIESGO':
            return ALERTA_TC_NARANJA
        if pd.notna(r['MESES DE COBERTURA']) and r['MESES DE COBERTURA'] > meses_sobrestock:
            return ALERTA_TC_SOBRESTOCK
        return ''
    df['Alerta normativa'] = df.apply(alerta_extra, axis=1)
    if 'Presentación' in base.columns:
        df['Presentación'] = df['Código'].map(base['Presentación']).fillna('')
    else:
        df['Presentación'] = ''
    out = df[['Código', 'Producto', 'Presentación', 'Lote', 'Caducidad', 'Días para caducar', 'Cant. ingresada del lote', 'Existen',
              'Valor en riesgo $', 'Consumo Mensual', 'MESES DE COBERTURA', 'AGOTAMIENTO ESTIMADO', 'Unidades en riesgo', '% Pérdida/Canje',
              'Proveedor', 'Tipo de ingreso', 'Fecha de ingreso', 'Alerta normativa']].copy()
    out = out.rename(columns={'Lote': 'LOTE', 'Caducidad': 'F. CADUCIDAD', 'Cant. ingresada del lote': 'CANT. INGRESADA LOTE',
                              'Existen': 'STOCK LOTE', 'Valor en riesgo $': 'Valor lote $', 'Consumo Mensual': 'CONSUMO MENSUAL PROM.',
                              'Unidades en riesgo': 'UNID. NO CONSUMIBLES', '% Pérdida/Canje': '% DE PÉRDIDA', 'Proveedor': 'PROVEEDOR',
                              'Tipo de ingreso': 'TIPO INGRESO', 'Fecha de ingreso': 'FECHA INGRESO A BODEGA'})
    out['CANT. INGRESADA LOTE'] = out['CANT. INGRESADA LOTE'].fillna(0).astype(int)
    prioridad = out['Alerta normativa'].map(lambda a: 0 if 'VENCIDO' in a else (1 if 'REDISTRIBUIR' in a else (2 if 'VIGILAR' in a else (3 if a else 4))))
    return out.assign(_p=prioridad).sort_values(['_p', 'F. CADUCIDAD'], na_position='last').drop(columns='_p').reset_index(drop=True), excluidos

def titulo_corte_tc(datos):
    h = datos['hasta']
    return f"REPORTE DE ANÁLISIS DE TIEMPO DE CONSUMO CON CORTE AL {h.day:02d} DE {MESES_ES[h.month - 1]} DE {h.year}"

def _excel_institucional(df, datos, titulo, hoja_nombre, col_alerta='Alerta normativa'):
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.title = hoja_nombre[:31]
    cols = list(df.columns)
    n = len(cols)
    borde = Border(*(Side(style='thin', color='999999'),) * 4)
    for r_, (txt, sz) in enumerate([(titulo, 13), ("BODEGA MEDICAMENTOS Y DISPO. MEDICOS", 11)], start=1):
        ws.append([txt])
        ws.merge_cells(start_row=r_, start_column=1, end_row=r_, end_column=n)
        c = ws.cell(row=r_, column=1)
        c.font = Font(bold=True, size=sz, color="FFFFFF")
        c.fill = PatternFill(start_color="163A5F", end_color="163A5F", fill_type="solid")
        c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 24
    ws.append(cols)
    for i in range(1, n + 1):
        c = ws.cell(row=3, column=i)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = borde
    for _, r in df.iterrows():
        fila = []
        for c in cols:
            v = r[c]
            if isinstance(v, pd.Timestamp):
                v = v.strftime('%d/%m/%Y')
            elif v is None or (not isinstance(v, str) and pd.isna(v)):
                v = ''
            fila.append(v)
        ws.append(fila)
        a = str(r.get(col_alerta, ''))
        for i in range(1, n + 1):
            c = ws.cell(row=ws.max_row, column=i)
            c.border = borde
            c.alignment = Alignment(wrap_text=True, vertical='center')
            if 'VENCIDO' in a or 'REDISTRIBUIR' in a:
                c.font = Font(color="B00020", bold=True)
                c.fill = PatternFill(start_color="FDECEC", end_color="FDECEC", fill_type="solid")
            elif 'VIGILAR' in a:
                c.font = Font(color="B45F06", bold=True)
                c.fill = PatternFill(start_color="FFF2E0", end_color="FFF2E0", fill_type="solid")
            elif 'SOBRESTOCK' in a:
                c.font = Font(color="5E35B1", bold=True)
                c.fill = PatternFill(start_color="EDE7F6", end_color="EDE7F6", fill_type="solid")
            elif ws.max_row % 2 == 0:
                c.fill = PatternFill(start_color="F3F6F9", end_color="F3F6F9", fill_type="solid")
    anchos = {'Producto': 45, 'PROVEEDOR': 30, 'Alerta normativa': 48}
    for i, c in enumerate(cols, start=1):
        ws.column_dimensions[ws.cell(row=3, column=i).column_letter].width = anchos.get(c, 14)
    ws.freeze_panes = "A4"
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()

def excel_tiempo_consumo_producto(df, datos):
    return _excel_institucional(df, datos, titulo_corte_tc(datos), "Tiempo de Consumo x Producto")

def excel_tiempo_consumo_lote(df, datos):
    return _excel_institucional(df, datos, titulo_corte_tc(datos) + " (POR LOTE)", "Tiempo de Consumo x Lote")

def _pdf_institucional(df, datos, titulo, subtitulo, columnas, excluidos=None, meses_ing=None, nota_extra="", top_n=400):
    """PDF horizontal con el mismo diseño institucional que Sin/Baja Rotación: encabezado, KPIs, tabla, notas y firmas."""
    from reportlab.lib.pagesizes import landscape
    from reportlab.platypus import KeepTogether
    AZUL = colors.HexColor('#163A5F'); AZUL2 = colors.HexColor('#1F4E78'); GRIS = colors.HexColor('#F3F6F9')
    ROJO = colors.HexColor('#B00020'); ROJO_BG = colors.HexColor('#FDECEC')
    NAR = colors.HexColor('#B45F06'); NAR_BG = colors.HexColor('#FFF2E0')
    MOR = colors.HexColor('#5E35B1'); MOR_BG = colors.HexColor('#EDE7F6')
    W, H = landscape(letter)
    ancho_util = W - 48

    def encabezado_pie(canv, doc_):
        canv.saveState()
        canv.setFillColor(AZUL); canv.rect(0, H - 46, W, 46, stroke=0, fill=1)
        for i_, col_ in enumerate(['#FFD100', '#0033A0', '#EF3340']):
            canv.setFillColor(colors.HexColor(col_)); canv.rect(i_ * W / 3, H - 50, W / 3, 4, stroke=0, fill=1)
        canv.setFillColor(colors.white)
        canv.setFont('Helvetica-Bold', 11); canv.drawString(24, H - 22, "MINISTERIO DE SALUD PÚBLICA DEL ECUADOR")
        canv.setFont('Helvetica', 8.5)
        canv.drawString(24, H - 36, "Hospital Provincial General Docente Vicente Corral Moscoso · Bodega de Medicamentos y Dispositivos Médicos")
        canv.setFont('Helvetica-Bold', 8.5); canv.drawRightString(W - 24, H - 22, "GESTIÓN DE BODEGA · FARMACIA")
        canv.setFont('Helvetica', 8); canv.drawRightString(W - 24, H - 36, f"Emitido: {ahora():%d/%m/%Y %H:%M}")
        canv.setStrokeColor(AZUL2); canv.setLineWidth(0.6); canv.line(24, 30, W - 24, 30)
        canv.setFillColor(colors.HexColor('#555555')); canv.setFont('Helvetica', 7)
        canv.drawString(24, 19, "Documento generado por el Sistema FEFO · Base normativa: Acuerdo Ministerial 00015-2019 (Reglamento de Canje) · Uso institucional")
        canv.drawRightString(W - 24, 19, f"Página {doc_.page}")
        canv.restoreState()

    out = io.BytesIO()
    doc = SimpleDocTemplate(out, pagesize=landscape(letter), rightMargin=24, leftMargin=24, topMargin=64, bottomMargin=40, title=titulo, author="Bodega HVCM")
    titstyle = ParagraphStyle('ti', fontName='Helvetica-Bold', fontSize=13, alignment=1, textColor=AZUL, leading=16)
    subt = ParagraphStyle('st', fontName='Helvetica', fontSize=8.5, alignment=1, textColor=colors.HexColor('#444444'), leading=11)
    sec = ParagraphStyle('se', fontName='Helvetica-Bold', fontSize=9, textColor=AZUL, spaceBefore=6, spaceAfter=3)
    nor = ParagraphStyle('no', fontName='Helvetica', fontSize=7.6, leading=10, alignment=4)
    k_lbl = ParagraphStyle('kl', fontName='Helvetica', fontSize=6.8, alignment=1, textColor=colors.HexColor('#555555'))
    k_val = ParagraphStyle('kv', fontName='Helvetica-Bold', fontSize=12.5, alignment=1, textColor=AZUL, leading=15)
    k_valr = ParagraphStyle('kvr', parent=k_val, textColor=ROJO)
    k_valn = ParagraphStyle('kvn', parent=k_val, textColor=NAR)
    k_valm = ParagraphStyle('kvm', parent=k_val, textColor=MOR)
    hdr = ParagraphStyle('h', fontName='Helvetica-Bold', fontSize=6.2, leading=7.5, alignment=1, textColor=colors.white)
    cel = ParagraphStyle('c', fontName='Helvetica', fontSize=6.2, leading=7.5)
    celc = ParagraphStyle('cc', parent=cel, alignment=1)
    celr_ = ParagraphStyle('cr', parent=cel, alignment=2)

    n = len(df)
    a_ = df['Alerta normativa'].astype(str) if n else pd.Series(dtype=str)
    n_venc = int(a_.str.contains('VENCIDO').sum()) if n else 0
    n_rojo = int(a_.str.contains('REDISTRIBUIR').sum()) if n else 0
    n_nar = int(a_.str.contains('VIGILAR').sum()) if n else 0
    n_mor = int(a_.str.contains('SOBRESTOCK').sum()) if n else 0
    val_col = next((c for c in ['VALOR STOCK $', 'Valor lote $'] if c in df.columns), None)
    valor = float(df[val_col].sum()) if (val_col and n) else 0.0

    el = [Paragraph(esc(titulo), titstyle), Paragraph(esc(subtitulo), subt), Spacer(1, 8)]
    kpis = [("PRODUCTOS / LOTES", f"{n:,}", k_val), ("VALOR EN STOCK", f"${valor:,.2f}", k_val),
            ("⛔ VENCIDOS", f"{n_venc:,}", k_valr), ("🔴 REDISTRIBUIR (≤ 6 MESES)", f"{n_rojo:,}", k_valr),
            ("🟠 VIGILAR", f"{n_nar:,}", k_valn), ("🟣 SOBRESTOCK", f"{n_mor:,}", k_valm)]
    tk = Table([[Table([[Paragraph(v, e)], [Paragraph(l, k_lbl)]], colWidths=[ancho_util / 6 - 6]) for l, v, e in kpis]], colWidths=[ancho_util / 6] * 6)
    tk.setStyle(TableStyle([('BOX', (0, 0), (-1, -1), 0.6, AZUL2), ('INNERGRID', (0, 0), (-1, -1), 0.6, colors.HexColor('#C9D8E8')),
                            ('BACKGROUND', (0, 0), (1, 0), GRIS), ('BACKGROUND', (2, 0), (3, 0), ROJO_BG),
                            ('BACKGROUND', (4, 0), (4, 0), NAR_BG), ('BACKGROUND', (5, 0), (5, 0), MOR_BG),
                            ('TOPPADDING', (0, 0), (-1, -1), 6), ('BOTTOMPADDING', (0, 0), (-1, -1), 6)]))
    el += [tk, Spacer(1, 8)]

    hdrs = [c[0] for c in columnas]
    pesos = [c[1] for c in columnas]
    data = [[Paragraph(h, hdr) for h in hdrs]]
    estilo = [('BACKGROUND', (0, 0), (-1, 0), AZUL2), ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
              ('LINEBELOW', (0, 0), (-1, -1), 0.3, colors.HexColor('#C9D8E8')), ('BOX', (0, 0), (-1, -1), 0.6, AZUL2),
              ('TOPPADDING', (0, 0), (-1, -1), 3), ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
              ('LEFTPADDING', (0, 0), (-1, -1), 2.5), ('RIGHTPADDING', (0, 0), (-1, -1), 2.5)]
    def fmt1(v):
        if isinstance(v, pd.Timestamp):
            return v.strftime('%d/%m/%Y') if pd.notna(v) else '—'
        if v is None or (not isinstance(v, str) and pd.notna(v) is False):
            return '—'
        if isinstance(v, float):
            return f"{v:,.1f}" if v == v else '—'
        return str(v)
    for i, (_, r) in enumerate(df.head(top_n).iterrows(), start=1):
        a_r = str(r.get('Alerta normativa', ''))
        fila = [Paragraph(str(i), celc)]
        for key, *_rest in columnas[1:]:
            v = r.get(key, '—')
            if key == 'Alerta normativa':
                v = ('VENCIDO' if 'VENCIDO' in a_r else 'REDISTRIBUIR' if 'REDISTRIBUIR' in a_r else 'VIGILAR' if 'VIGILAR' in a_r else 'SOBRESTOCK' if 'SOBRESTOCK' in a_r else '')
            elif isinstance(v, float) and '$' in key:
                v = f"${v:,.2f}"
            elif isinstance(v, float) and '%' in key:
                v = f"{v:.0f}%"
            elif key == 'MESES DE COBERTURA' and isinstance(v, float) and v == v and v > 100:
                v = '> 100'
            else:
                v = fmt1(v)
            fila.append(Paragraph(esc(v), celc if key not in ('Producto', 'PROVEEDOR') else cel))
        data.append(fila)
        if 'VENCIDO' in a_r or 'REDISTRIBUIR' in a_r:
            estilo.append(('BACKGROUND', (0, i), (-1, i), ROJO_BG))
        elif 'VIGILAR' in a_r:
            estilo.append(('BACKGROUND', (0, i), (-1, i), NAR_BG))
        elif 'SOBRESTOCK' in a_r:
            estilo.append(('BACKGROUND', (0, i), (-1, i), MOR_BG))
        elif i % 2 == 0:
            estilo.append(('BACKGROUND', (0, i), (-1, i), GRIS))
    t = Table(data, colWidths=[ancho_util * p / sum(pesos) for p in pesos], repeatRows=1)
    t.setStyle(TableStyle(estilo))
    el += [Paragraph("DETALLE", sec), t]
    if n > top_n:
        el.append(Paragraph(f"Se muestran los primeros {top_n} de {n:,} registros. El Excel contiene todos.", nor))
    el.append(Spacer(1, 8))

    notas = [Paragraph("NOTAS Y BASE NORMATIVA", sec)]
    if excluidos is not None:
        notas.append(Paragraph(f"1. No se consideran sin consumir los lotes con <b>ingreso a bodega en los últimos {meses_ing} meses</b> "
                               f"({excluidos} lote(s) excluidos de la columna de riesgo).", nor))
    notas.append(Paragraph(f"2. <font color='#B00020'><b>⛔ VENCIDO:</b></font> el lote ya superó su fecha de caducidad; debe darse de baja. "
                           f"<font color='#B00020'><b>🔴 REDISTRIBUIR:</b></font> caduca en seis (6) meses o menos y no se consumirá con el ritmo "
                           f"actual. Conforme al <b>Acuerdo Ministerial 00015-2019, Reglamento de Canje, Disposición General CUARTA</b>, corresponde "
                           f"efectuar la redistribución respectiva.", nor))
    notas.append(Paragraph("3. <font color='#B45F06'><b>🟠 VIGILAR:</b></font> el stock se agotará <i>después</i> de su fecha de caducidad aunque "
                           "falten más de seis meses; priorizar su uso o gestionar redistribución con anticipación.", nor))
    notas.append(Paragraph("4. <font color='#5E35B1'><b>🟣 SOBRESTOCK:</b></font> el stock cubre más meses de consumo de los razonables; revisar "
                           "si corresponde ajustar la próxima compra o redistribuir el excedente.", nor))
    if nota_extra:
        notas.append(Paragraph(nota_extra, nor))
    el += notas
    el.append(Spacer(1, 34))
    firma = ParagraphStyle('fi', fontName='Helvetica', fontSize=7.5, alignment=1, leading=10)
    tf = Table([[Paragraph("______________________________<br/><b>ELABORADO POR</b><br/>Responsable de Bodega", firma),
                 Paragraph("______________________________<br/><b>REVISADO POR</b><br/>Coordinación / Jefatura de Farmacia", firma),
                 Paragraph("______________________________<br/><b>APROBADO POR</b><br/>Dirección Administrativa", firma)]],
               colWidths=[ancho_util / 3] * 3)
    el.append(KeepTogether([tf]))
    doc.build(el, onFirstPage=encabezado_pie, onLaterPages=encabezado_pie)
    return out.getvalue()

def pdf_tiempo_consumo_producto(df, datos):
    cols = [('N°', 0.4), ('Código', 0.95), ('Producto', 2.6), ('Presentación', 0.85), ('STOCK BODEGA', 0.75),
            ('N° LOTES', 0.55), ('VALOR STOCK $', 0.95), ('CONSUMO MENSUAL PROM.', 0.8), ('MESES DE COBERTURA', 0.8),
            ('AGOTAMIENTO ESTIMADO', 0.9), ('PRÓXIMA CADUCIDAD', 0.9), ('Alerta normativa', 1.1)]
    return _pdf_institucional(df, datos, titulo_corte_tc(datos), "Vista por producto: cobertura de stock y fecha estimada de agotamiento.", cols)

def pdf_tiempo_consumo_lote(df, datos, excluidos, meses_ing):
    cols = [('N°', 0.4), ('Código', 0.95), ('Producto', 2.3), ('LOTE', 0.95), ('F. CADUCIDAD', 0.85), ('CANT. INGRESADA LOTE', 0.75),
            ('STOCK LOTE', 0.7), ('Valor lote $', 0.95), ('MESES DE COBERTURA', 0.75), ('UNID. NO CONSUMIBLES', 0.75),
            ('% DE PÉRDIDA', 0.6), ('PROVEEDOR', 1.6), ('TIPO INGRESO', 1.1), ('Alerta normativa', 1.05)]
    nota = f"5. Vista por lote (simulación FEFO): no se consideran para esta vista los lotes con ingreso en los últimos {meses_ing} meses."
    return _pdf_institucional(df, datos, titulo_corte_tc(datos) + " (POR LOTE)",
                              "Vista por lote: unidades que no se alcanzarán a consumir antes de caducar.", cols, excluidos, meses_ing, nota)


# ==========================================
# PRESSUP: CONSOLIDADO DE EXISTENCIAS POR ÁREA (STOCK TOTAL DEL HOSPITAL)
# ==========================================
def _nombre_area(df_raw, nombre_archivo):
    """Lee el nombre de la bodega/área desde la fila 'Bodega:' del archivo de existencias."""
    for idx in range(min(len(df_raw), 10)):
        vals = [str(v).strip() for v in df_raw.iloc[idx].values if pd.notna(v) and str(v).strip()]
        for i, v in enumerate(vals):
            if v.upper().startswith('BODEGA'):
                if i + 1 < len(vals):
                    return vals[i + 1]
                m = re.search(r'BODEGA\s*:?\s*(.+)', v, re.IGNORECASE)
                if m and m.group(1).strip():
                    return m.group(1).strip()
    return nombre_archivo

def leer_existencias_area(file_bytes, nombre_archivo):
    """Lee un archivo 'Existencias en stock' de una sola área/bodega."""
    raw = leer_excel_crudo(file_bytes)
    area = _nombre_area(raw, nombre_archivo)
    df = tabla_con_encabezado(raw, ['Codigo', 'Producto', 'Lote', 'F. Cad', 'Existen'])
    if df.empty:
        return df, area, ["No se reconoció la estructura de **Existencias en stock** en el archivo."]
    df = df[df['Codigo'].astype(str).str.strip() != ''].copy()
    df['Codigo'] = df['Codigo'].astype(str).str.strip()
    df['Lote'] = df['Lote'].astype(str).str.strip()
    df['Existen'] = pd.to_numeric(df['Existen'], errors='coerce').fillna(0)
    df['Total'] = pd.to_numeric(df.get('Total'), errors='coerce').fillna(df['Existen'] * pd.to_numeric(df.get('Costo'), errors='coerce').fillna(0)) if 'Total' in df else 0
    df['F. Cad'] = a_fecha(df['F. Cad'])
    df['LoteN'] = df['Lote'].map(normalizar_lote)
    df['Área'] = area
    return df, area, []

def consolidar_pressup(archivos):
    """archivos: lista de (nombre_archivo, bytes). Devuelve:
    - cons: consolidado limpio por producto+lote (Código, CUM, Producto, Presentación, Lote, Caducidad, Existencias, Valor)
    - por_area_lote: igual que cons pero con una columna por cada área (como el 'Stock Unificado'), por lote y caducidad
    - por_producto: una fila por producto con una columna por área y el total, sumando todos los lotes
    - resumen_areas: qué área se detectó en cada archivo cargado
    """
    errores = []
    partes = []
    areas_leidas = []
    orden_areas = []
    for nombre, b in archivos:
        df, area, errs = leer_existencias_area(b, nombre)
        if errs:
            errores.append(f"**{nombre}**: " + " / ".join(errs))
            continue
        partes.append(df)
        if area not in orden_areas:
            orden_areas.append(area)
        areas_leidas.append((nombre, area, len(df), float(df['Existen'].sum())))
    if not partes:
        return None, errores or ["No se pudo leer ningún archivo."]
    todo = pd.concat(partes, ignore_index=True)
    tiene_cum = 'CUM' in todo.columns

    # 1) Sumar dentro de cada área (por si el mismo producto+lote se repite en el mismo archivo)
    agg_area = dict(Producto=('Producto', 'first'), Presentacion=('Presentación', 'first') if 'Presentación' in todo else ('Producto', 'first'),
                     Lote=('Lote', 'first'), F_Cad=('F. Cad', 'first'), Existen=('Existen', 'sum'), Total=('Total', 'sum'))
    if tiene_cum:
        agg_area['CUM'] = ('CUM', 'first')
    por_area = todo.groupby(['Codigo', 'LoteN', 'Área'], as_index=False).agg(**agg_area)
    if not tiene_cum:
        por_area['CUM'] = ''

    # 2) Consolidado limpio por producto + lote (sumado entre todas las áreas) — hoja principal
    cons = por_area.groupby(['Codigo', 'LoteN'], as_index=False).agg(
        Producto=('Producto', 'first'), Presentacion=('Presentacion', 'first'), CUM=('CUM', 'first'), Lote=('Lote', 'first'),
        F_Cad=('F_Cad', 'first'), Existen=('Existen', 'sum'), Total=('Total', 'sum'))
    cons = cons[cons['Existen'] > 0].copy()
    cons = cons.rename(columns={'Codigo': 'Código', 'Lote': 'LOTE', 'F_Cad': 'F. CADUCIDAD', 'Existen': 'EXISTENCIAS', 'Total': 'VALOR TOTAL $',
                                'Presentacion': 'Presentación'})
    cons = cons.drop(columns=['LoteN'])
    cons = cons[['Código', 'CUM', 'Producto', 'Presentación', 'LOTE', 'F. CADUCIDAD', 'EXISTENCIAS', 'VALOR TOTAL $']]
    cons = cons.sort_values(['Producto', 'F. CADUCIDAD'], na_position='last').reset_index(drop=True)
    cons.insert(0, 'N°', range(1, len(cons) + 1))

    # 3) Por lote y caducidad, con una columna por área (como el Stock Unificado) — hoja 2
    piv = por_area.pivot_table(index=['Codigo', 'LoteN'], columns='Área', values='Existen', aggfunc='sum', fill_value=0)
    piv = piv.reindex(columns=orden_areas, fill_value=0)
    meta = por_area.groupby(['Codigo', 'LoteN'], as_index=False).agg(
        Producto=('Producto', 'first'), Presentacion=('Presentacion', 'first'), CUM=('CUM', 'first'), Lote=('Lote', 'first'), F_Cad=('F_Cad', 'first'))
    por_area_lote = meta.merge(piv.reset_index(), on=['Codigo', 'LoteN'], how='left')
    por_area_lote['Total'] = por_area_lote[orden_areas].sum(axis=1)
    por_area_lote = por_area_lote[por_area_lote['Total'] > 0].copy()
    por_area_lote = por_area_lote.rename(columns={'Codigo': 'Código', 'Lote': 'LOTE', 'F_Cad': 'F. CADUCIDAD', 'Presentacion': 'Presentación'})
    por_area_lote = por_area_lote.drop(columns=['LoteN'])
    por_area_lote = por_area_lote[['Código', 'CUM', 'Producto', 'Presentación', 'LOTE', 'F. CADUCIDAD'] + orden_areas + ['Total']]
    por_area_lote = por_area_lote.sort_values(['Producto', 'F. CADUCIDAD'], na_position='last').reset_index(drop=True)
    por_area_lote.insert(0, 'N°', range(1, len(por_area_lote) + 1))

    # 4) Por producto (todos los lotes sumados), con una columna por área y el total — hoja 3
    agg_prod = dict(Producto=('Producto', 'first'), Presentacion=('Presentacion', 'first'), CUM=('CUM', 'first'))
    piv2 = por_area.pivot_table(index='Codigo', columns='Área', values='Existen', aggfunc='sum', fill_value=0)
    piv2 = piv2.reindex(columns=orden_areas, fill_value=0)
    meta2 = por_area.groupby('Codigo', as_index=False).agg(**agg_prod)
    por_producto = meta2.merge(piv2.reset_index(), on='Codigo', how='left')
    por_producto['Total'] = por_producto[orden_areas].sum(axis=1)
    por_producto = por_producto[por_producto['Total'] > 0].copy()
    por_producto = por_producto.rename(columns={'Codigo': 'Código', 'Presentacion': 'Presentación'})
    por_producto = por_producto[['Código', 'CUM', 'Producto', 'Presentación'] + orden_areas + ['Total']]
    por_producto = por_producto.sort_values('Producto').reset_index(drop=True)
    por_producto.insert(0, 'N°', range(1, len(por_producto) + 1))

    resumen_areas = pd.DataFrame(areas_leidas, columns=['Archivo', 'Área detectada', 'Filas con lote', 'Existencias del archivo'])
    return {'cons': cons, 'por_area_lote': por_area_lote, 'por_producto': por_producto, 'resumen_areas': resumen_areas,
            'n_productos': cons['Código'].nunique(), 'n_areas': len(orden_areas), 'areas': orden_areas}, errores

def excel_pressup(T_):
    cons, por_lote, por_prod, resumen = T_['cons'], T_['por_area_lote'], T_['por_producto'], T_['resumen_areas']

    def _hoja_simple(ws, df, titulo, date_cols=()):
        d = df.copy()
        for c in date_cols:
            if c in d.columns and pd.api.types.is_datetime64_any_dtype(d[c]):
                d[c] = d[c].dt.strftime('%d/%m/%Y')
        ws.cell(row=1, column=1, value=titulo).font = Font(bold=True, color="1F4E78", size=12)
        for j, c in enumerate(d.columns, start=1):
            cell = ws.cell(row=3, column=j, value=c)
            cell.fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
            cell.font = Font(bold=True, color="FFFFFF")
            cell.alignment = Alignment(wrap_text=True, horizontal='center')
        for i, row in enumerate(d.itertuples(index=False), start=4):
            for j, v in enumerate(row, start=1):
                if v is None or (isinstance(v, float) and pd.isna(v)):
                    v = ''
                ws.cell(row=i, column=j, value=v)
        for j, c in enumerate(d.columns, start=1):
            ws.column_dimensions[ws.cell(row=3, column=j).column_letter].width = {'Producto': 42, 'CUM': 18}.get(c, 14)
        ws.freeze_panes = "A4"

    out = io.BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as w:
        cons.to_excel(w, sheet_name='Consolidado PRESSUP', index=False, startrow=2)
        por_lote.to_excel(w, sheet_name='Por Lote y Área', index=False, startrow=2)
        por_prod.to_excel(w, sheet_name='Por Producto (Total)', index=False, startrow=2)
        resumen.to_excel(w, sheet_name='Áreas cargadas', index=False, startrow=1)
        _hoja_simple(w.sheets['Consolidado PRESSUP'], cons, f"CONSOLIDADO DE EXISTENCIAS POR ÁREA (PRESSUP) · {T_['n_areas']} áreas · Generado {ahora():%d/%m/%Y %H:%M}", ('F. CADUCIDAD',))
        _hoja_simple(w.sheets['Por Lote y Área'], por_lote, "DETALLE POR LOTE Y ÁREA (como el Stock Unificado)", ('F. CADUCIDAD',))
        _hoja_simple(w.sheets['Por Producto (Total)'], por_prod, "TOTAL POR PRODUCTO Y ÁREA (todos los lotes sumados)")
        ws4 = w.sheets['Áreas cargadas']
        ws4.cell(row=1, column=1, value="ARCHIVOS Y ÁREAS CARGADAS").font = Font(bold=True, color="1F4E78", size=12)
        for i in range(1, 5):
            ws4.column_dimensions[ws4.cell(row=2, column=i).column_letter].width = 28
    out.seek(0)
    return out.getvalue()


# ==========================================
# RENDERIZADO DE CONTENIDO SEGÚN LA PESTAÑA ACTIVA
# ==========================================

# 1. INICIO
if selected_tab == "🏠 Inicio":
    st.write("")
    st.markdown("<br>", unsafe_allow_html=True)

    col_izq, col_der = st.columns([6, 4])

    with col_izq:
        st.markdown("""
        <div style="text-align: left; padding: 10px 0;">
            <h1 class="typewriter-title">Bienvenido</h1>
            <h1 class="typewriter-hospital">HOSPITAL PROVINCIAL GENERAL DOCENTE VICENTE CORRAL MOSCOSO</h1>
        </div>
        """, unsafe_allow_html=True)

# 2. CRUCE DE LOTE
elif selected_tab == "📚 Cruce de Lote":
    st.markdown("""
    <div class="hospital-header">
        <h1>🏥 Sistema de Gestión FEFO & Cruce de Pedidos</h1>
        <p>Hospital Provincial General Docente Vicente Corral Moscoso | Control Automatizado de Inventarios y Dispensación</p>
    </div>
    """, unsafe_allow_html=True)

    st.markdown("### 📂 Carga de Archivos Institucionales")
    
    col_card1, col_card2, col_card3 = st.columns(3)

    with col_card1:
        with st.container(border=True):
            st.markdown("📄 **1. Pedidos PDF o Excel (Hasta 30+)**")
            st.markdown("<span style='font-size:0.82rem; color:#555;'>Solicitudes de despacho con servicios y firmas electrónicas.</span>", unsafe_allow_html=True)
            uploaded_pdfs = st.file_uploader(
                "Cargar Pedidos (PDF / Excel)", 
                type=["pdf", "xlsx", "xls"], 
                accept_multiple_files=True, 
                key="unique_pdfs_key"
            )

    with col_card2:
        with st.container(border=True):
            st.markdown("📊 **2. Excel de Lotes (FEFO)**")
            st.markdown("<span style='font-size:0.82rem; color:#555;'>Columnas: Producto, Lote, F. Cad, Existen.</span>", unsafe_allow_html=True)
            uploaded_lotes = st.file_uploader(
                "Cargar Excel de Lotes", 
                type=["xlsx", "xls"], 
                key="unique_lotes_key"
            )

    with col_card3:
        with st.container(border=True):
            st.markdown("📈 **3. Excel Unificado / Stock**")
            st.markdown("<span style='font-size:0.82rem; color:#555;'>Columnas: Producto, Código, SKU, Stock Bodega.</span>", unsafe_allow_html=True)
            uploaded_unificado = st.file_uploader(
                "Cargar Excel Unificado", 
                type=["xlsx", "xls"], 
                key="unique_unificado_key"
            )

    st.markdown("<br>", unsafe_allow_html=True)

    with st.container(border=True):
        col_chk, col_btn = st.columns([2.2, 1.8])
        with col_chk:
            st.markdown("<br>", unsafe_allow_html=True)
            chk_descuento = st.checkbox("Descuento acumulativo secuencial de lotes entre pedidos", value=True, key="chk_desc_secuencial")
        with col_btn:
            btn_procesar = st.button("🔄 Ejecutar Cruce Hospitalario en Lote ➔", key="unique_process_btn_key")

    st.markdown("<br>", unsafe_allow_html=True)

    if 'show_firmantes_config' not in st.session_state:
        st.session_state['show_firmantes_config'] = False

    with st.container(border=True):
        col_f_title, col_f_btn = st.columns([8, 2])
        
        def_elab = st.session_state.get('unique_elab_key', "RESPONSABLE DE SERVICIO")
        def_entre = st.session_state.get('unique_entre_key', "GUARDALMACÉN / DESPACHADOR")
        def_vali = st.session_state.get('unique_vali_key', "XIMENA KARINA CABRERA ZENTENO")

        with col_f_title:
            st.markdown("🖋️ **Personalizar Firmantes Globales** &nbsp;&nbsp; <span style='background-color:#e2ebf4; color:#1f4e78; padding:3px 10px; border-radius:12px; font-size:0.75rem; font-weight:600;'>Plantilla base para nuevas cargas</span>", unsafe_allow_html=True)
            if not st.session_state['show_firmantes_config']:
                st.markdown(f"<span style='color:#555; font-size:0.85rem;'>Elaboró: <b>{def_elab}</b> &nbsp;·&nbsp; Entregó: <b>{def_entre}</b> &nbsp;·&nbsp; Validó: <b>{def_vali}</b></span>", unsafe_allow_html=True)

        with col_f_btn:
            st.markdown("<div style='text-align: right;'>", unsafe_allow_html=True)
            if st.session_state['show_firmantes_config']:
                if st.button("Ocultar ajustes ▴", key="btn_toggle_firmantes"):
                    st.session_state['show_firmantes_config'] = False
                    st.rerun()
            else:
                if st.button("Configurar ▾", key="btn_toggle_firmantes"):
                    st.session_state['show_firmantes_config'] = True
                    st.rerun()
            st.markdown("</div>", unsafe_allow_html=True)

        if st.session_state['show_firmantes_config']:
            st.markdown("<hr style='margin: 10px 0; border-color: #eaeaea;'>", unsafe_allow_html=True)
            
            col_desc, col_rest = st.columns([7, 3])
            with col_desc:
                st.markdown("<span style='color:#555; font-size:0.85rem;'>Define los firmantes predeterminados al procesar los PDFs.</span>", unsafe_allow_html=True)
            with col_rest:
                if st.button("🔄 Restaurar Predeterminados", key="btn_restaurar_firmas"):
                    st.session_state['unique_elab_key'] = "RESPONSABLE DE SERVICIO"
                    st.session_state['unique_entre_key'] = "GUARDALMACÉN / DESPACHADOR"
                    st.session_state['unique_vali_key'] = "XIMENA KARINA CABRERA ZENTENO"
                    st.rerun()

            st.markdown("<br>", unsafe_allow_html=True)

            c_f1, c_f2, c_f3 = st.columns(3)
            with c_f1:
                custom_elab = st.text_input("1. Elaboró / Recibido", def_elab, key="unique_elab_key")
            with c_f2:
                custom_entre = st.text_input("2. Entregado Bodega", def_entre, key="unique_entre_key")
            with c_f3:
                custom_vali = st.text_input("3. Validó / Autorizó", def_vali, key="unique_vali_key")

    custom_elab = st.session_state.get('unique_elab_key', def_elab)
    custom_entre = st.session_state.get('unique_entre_key', def_entre)
    custom_vali = st.session_state.get('unique_vali_key', def_vali)

    st.markdown("<br>", unsafe_allow_html=True)

    if btn_procesar:
        if uploaded_lotes and uploaded_unificado and uploaded_pdfs:
            with st.spinner("⏳ Procesando cruce de lotes, asignando algoritmos FEFO y generando actas..."):
                
                lotes_bytes = uploaded_lotes.getvalue()
                unificado_bytes = uploaded_unificado.getvalue()
                
                lista_pdfs = []
                for pdf in uploaded_pdfs:
                    pdf_bytes = pdf.getvalue() if hasattr(pdf, 'getvalue') else pdf.read()
                    lista_pdfs.append((pdf.name, pdf_bytes))

                # Solo se imponen los firmantes que el usuario cambió;
                # el resto se detecta automáticamente desde cada PDF
                firmantes_config = {}
                if custom_elab != "RESPONSABLE DE SERVICIO":
                    firmantes_config['elaborado_por'] = custom_elab
                if custom_entre != "GUARDALMACÉN / DESPACHADOR":
                    firmantes_config['entregado_por'] = custom_entre
                if custom_vali != "XIMENA KARINA CABRERA ZENTENO":
                    firmantes_config['validado_por'] = custom_vali

                excel_res, pdf_res, df_resultado = procesar_cruce_hospitalario_lote(
                    lista_pdfs, lotes_bytes, unificado_bytes, firmantes_custom=firmantes_config,
                    descuento_secuencial=chk_descuento
                )

                if excel_res and pdf_res and df_resultado is not None:
                    st.session_state['excel_res'] = excel_res
                    st.session_state['pdf_res'] = pdf_res
                    st.session_state['df_resultado'] = df_resultado
                    st.session_state['firmantes_individuales_store'] = {}
                    st.success("🎉 **¡Procesamiento finalizado con éxito!** Se han asignado los lotes óptimos FEFO y generado las actas.")
                    venc = st.session_state.get('df_lotes_vencidos')
                    if venc is not None and not venc.empty:
                        st.warning(f"⚠️ Se excluyeron **{len(venc)} lotes vencidos** con existencias. Revíselos en 'Lotes & Bodega'.")
                else:
                    st.error("🚨 No se pudieron generar los resultados. Asegúrese de que las estructuras internas sean correctas.")
        else:
            st.warning("⚠️ **Requisito incompleto:** Por favor, cargue los tres tipos de archivo en sus respectivas tarjetas antes de ejecutar el proceso.")

    if 'df_resultado' in st.session_state and st.session_state['df_resultado'] is not None:
        df_res = st.session_state['df_resultado']
        num_pdfs_val = df_res['PDF Origen'].nunique()
        num_servicios_val = df_res['Servicio'].nunique()
        num_items_val = len(df_res)
        
        sin_quiebres = df_res[~df_res['Lotes y Cantidades a Despachar'].str.contains('FALTAN|SIN LOTE', case=False, na=False)]
        lotes_asignados_val = len(sin_quiebres)
        porcentaje_asignados = int((lotes_asignados_val / num_items_val) * 100) if num_items_val > 0 else 0
        quiebres_val = num_items_val - lotes_asignados_val
    else:
        num_pdfs_val = len(uploaded_pdfs) if uploaded_pdfs else 0
        num_servicios_val = num_pdfs_val
        num_items_val = 0
        lotes_asignados_val = 0
        porcentaje_asignados = 0
        quiebres_val = 0

    col_kpi1, col_kpi2, col_kpi3, col_kpi4 = st.columns(4)

    with col_kpi1:
        with st.container(border=True):
            st.markdown("Pedidos en Lote &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; 📄", unsafe_allow_html=True)
            st.markdown(f"<h2 style='color:#163a5f; margin: 0; padding: 5px 0;'>{num_pdfs_val}</h2>", unsafe_allow_html=True)
            st.markdown(f"<span style='color:#666; font-size:0.82rem;'>en {num_servicios_val} servicios</span>", unsafe_allow_html=True)

    with col_kpi2:
        with st.container(border=True):
            st.markdown("Líneas de Pedido &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp; 📦", unsafe_allow_html=True)
            st.markdown(f"<h2 style='color:#163a5f; margin: 0; padding: 5px 0;'>{num_items_val}</h2>", unsafe_allow_html=True)
            st.markdown("<span style='color:#666; font-size:0.82rem;'>ítems cruzados</span>", unsafe_allow_html=True)

    with col_kpi3:
        with st.container(border=True):
            st.markdown("Lotes 100% Asignados &nbsp;&nbsp;&nbsp; ✅", unsafe_allow_html=True)
            st.markdown(f"<h2 style='color:#008000; margin: 0; padding: 5px 0;'>{lotes_asignados_val} <span style='font-size:1rem; color:#666;'>({porcentaje_asignados}%)</span></h2>", unsafe_allow_html=True)
            st.markdown("<span style='color:transparent; font-size:0.82rem;'>.</span>", unsafe_allow_html=True)

    with col_kpi4:
        with st.container(border=True):
            st.markdown("Quiebres / Sin Stock &nbsp;&nbsp;&nbsp;&nbsp;&nbsp; ⚠️", unsafe_allow_html=True)
            st.markdown(f"<h2 style='color:#C00000; margin: 0; padding: 5px 0;'>{quiebres_val}</h2>", unsafe_allow_html=True)
            st.markdown("<span style='color:#666; font-size:0.82rem;'>requieren gestión</span>", unsafe_allow_html=True)

    st.markdown("<br>", unsafe_allow_html=True)

    col_search, col_alert_btn, col_dl_excel, col_dl_pdf = st.columns([3.2, 1.8, 2.5, 2.5])

    with col_search:
        search_query = st.text_input("Búsqueda", placeholder="🔍 Buscar por dispositivo, código, lote o PDF...", label_visibility="collapsed")

    with col_alert_btn:
        solo_faltantes = st.toggle("⚠️ Solo Faltantes / Alertas", value=False)

    with col_dl_excel:
        if 'excel_res' in st.session_state:
            st.download_button(
                label="📊 Descargar Excel (.xlsx)",
                data=st.session_state['excel_res'],
                file_name="Consolidado_Pedidos_Matriz_FEFO.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                key="btn_dl_excel_top",
                use_container_width=True
            )
        else:
            st.button("📊 Descargar Excel (.xlsx)", disabled=True, use_container_width=True, key="btn_dl_excel_dis")

    with col_dl_pdf:
        if 'pdf_res' in st.session_state:
            st.download_button(
                label="📄 Descargar Actas Oficiales PDF",
                data=st.session_state['pdf_res'],
                file_name="Actas_Oficiales_Consolidas.pdf",
                mime="application/pdf",
                key="btn_dl_pdf_top",
                use_container_width=True
            )
        else:
            st.button("📄 Descargar Actas Oficiales PDF", disabled=True, use_container_width=True, key="btn_dl_pdf_dis")

    st.markdown("<br>", unsafe_allow_html=True)

    if 'df_resultado' in st.session_state and st.session_state['df_resultado'] is not None:
        df_display = st.session_state['df_resultado'].copy()

        if search_query:
            q = search_query.upper()
            df_display = df_display[
                df_display['Dispositivo Médico'].str.upper().str.contains(q, na=False, regex=False) |
                df_display['Código'].str.upper().str.contains(q, na=False, regex=False) |
                df_display['Lotes y Cantidades a Despachar'].str.upper().str.contains(q, na=False, regex=False) |
                df_display['PDF Origen'].str.upper().str.contains(q, na=False, regex=False)
            ]

        if solo_faltantes:
            df_display = df_display[df_display['Lotes y Cantidades a Despachar'].str.contains('FALTAN|SIN LOTE', case=False, na=False)]

        servicios_disponibles = ['TODOS'] + sorted(df_display['Servicio'].unique().tolist())
        conteo_serv = df_display['Servicio'].value_counts()
        
        selected_serv_tab = st.radio(
            "Servicios",
            options=servicios_disponibles,
            format_func=lambda x: f"TODOS ({len(df_display)})" if x == 'TODOS' else f"{x} ({conteo_serv.get(x, 0)})",
            horizontal=True,
            label_visibility="collapsed",
            key="service_tabs_selector"
        )

        if selected_serv_tab != 'TODOS':
            df_display = df_display[df_display['Servicio'] == selected_serv_tab]

        st.markdown("<br>", unsafe_allow_html=True)

        st.markdown(f"""
        <div style="background-color: #1f4e78; color: white; padding: 10px 14px; border-top-left-radius: 8px; border-top-right-radius: 8px; font-weight: 600; font-size: 0.85rem;">
            TABLA DE CRUCE FEFO Y ASIGNACIÓN DE LOTES POR SERVICIO
        </div>
        """, unsafe_allow_html=True)

        st.dataframe(
            df_display[['Nro.', 'PDF Origen', 'Servicio', 'Código', 'SKU', 'Dispositivo Médico', 'Cant. Solicitada', 'Cant. Aprobada', 'Lotes y Cantidades a Despachar', 'Fechas de Caducidad', 'Stock Bodega']],
            use_container_width=True,
            hide_index=True
        )

# 3. LOTES & BODEGA
elif selected_tab == "📊 Lotes & Bodega":
    st.markdown("""
    <div class="hospital-header">
        <h1>📊 Control General de Lotes & Bodega</h1>
        <p>Visualización Interactiva de Lotes FEFO y Stock Maestro del Hospital</p>
    </div>
    """, unsafe_allow_html=True)

    sub_tab_lotes = st.radio(
        "Subpestañas Lotes",
        ["📦 Lotes FEFO", "📈 Stock Maestro Bodega"],
        horizontal=True,
        label_visibility="collapsed",
        key="subtab_lotes_bodega_selector"
    )

    st.markdown("<br>", unsafe_allow_html=True)

    if sub_tab_lotes == "📦 Lotes FEFO":
        col_space, col_search_lotes = st.columns([6, 4])
        with col_search_lotes:
            search_lotes_query = st.text_input("Buscar lote o producto", placeholder="🔍 Buscar lote o producto...", label_visibility="collapsed", key="search_lotes_fefo_input")

        if 'df_lotes_fefo_view' in st.session_state and st.session_state['df_lotes_fefo_view'] is not None:
            df_lotes_view = st.session_state['df_lotes_fefo_view'].copy()
            
            if search_lotes_query:
                sq = search_lotes_query.upper()
                df_lotes_view = df_lotes_view[
                    df_lotes_view['PRODUCTO (NORMALIZADO)'].str.upper().str.contains(sq, na=False, regex=False) |
                    df_lotes_view['LOTE'].str.contains(sq, na=False, regex=False) |
                    df_lotes_view['FECHA DE CADUCIDAD'].str.contains(sq, na=False, regex=False) |
                    df_lotes_view['ESTADO DINÁMICO'].str.contains(sq, na=False, regex=False)
                ]

            st.dataframe(
                df_lotes_view[['#', 'PRODUCTO (NORMALIZADO)', 'LOTE', 'FECHA DE CADUCIDAD', 'EXISTENCIAS INICIALES', 'STOCK RESTANTE POST-LOTE', 'ESTADO DINÁMICO']],
                use_container_width=True,
                hide_index=True
            )
            venc = st.session_state.get('df_lotes_vencidos')
            if venc is not None and not venc.empty:
                st.markdown("#### ⛔ Lotes vencidos excluidos del despacho")
                st.dataframe(venc[['Producto', 'Lote', 'F. Cad', 'Existen']], use_container_width=True, hide_index=True)
        else:
            st.info("ℹ️ Para visualizar el detalle de **Lotes FEFO** de sus pedidos, cargue los archivos y ejecute el cruce en la pestaña **'Cruce de Lote'**.")

    elif sub_tab_lotes == "📈 Stock Maestro Bodega":
        col_space, col_search_unif = st.columns([6, 4])
        with col_search_unif:
            search_unif_query = st.text_input("Buscar producto maestro", placeholder="🔍 Buscar código, SKU o producto...", label_visibility="collapsed", key="search_unif_input")

        if 'df_unif_raw' in st.session_state and st.session_state['df_unif_raw'] is not None and 'productos_pedidos_set' in st.session_state:
            df_u_view = st.session_state['df_unif_raw'].copy()
            df_u_view['clean_name'] = df_u_view['Producto'].apply(clean_exact)
            df_u_view = df_u_view[df_u_view['clean_name'].isin(st.session_state['productos_pedidos_set'])]
            df_u_view = df_u_view.drop(columns=['clean_name'])

            if search_unif_query:
                uq = search_unif_query.upper()
                cols_str = [c for c in df_u_view.columns if df_u_view[c].dtype == object]
                mask = pd.Series(False, index=df_u_view.index)
                for c in cols_str:
                    mask = mask | df_u_view[c].astype(str).str.upper().str.contains(uq, na=False, regex=False)
                df_u_view = df_u_view[mask]

            st.dataframe(df_u_view, use_container_width=True, hide_index=True)
        else:
            st.info("ℹ️ Para visualizar el **Stock Maestro de Bodega** filtrado por sus pedidos, ejecute primero el cruce en la pestaña **'Cruce de Lote'**.")

# 4. ACTAS OFICIALES
elif selected_tab == "📄 Actas Oficiales":
    if 'vista_acta_activa' not in st.session_state:
        st.session_state['vista_acta_activa'] = None

    if st.session_state['vista_acta_activa'] is not None:
        meta_v = st.session_state['vista_acta_activa']
        pdf_key = meta_v['nombre_pdf']
        df_res_actas = st.session_state['df_resultado']
        df_acta_item = df_res_actas[df_res_actas['PDF Origen'] == pdf_key]

        edit_state_key = f"editing_firmantes_{pdf_key}"
        if edit_state_key not in st.session_state:
            st.session_state[edit_state_key] = False

        if st.button("⬅️ Volver a la lista de Actas Oficiales", key="btn_volver_lista"):
            st.session_state['vista_acta_activa'] = None
            st.rerun()

        st.markdown("<br>", unsafe_allow_html=True)

        with st.container(border=True):
            col_info_v, col_edit_v, col_dl_v, col_print_v, col_close_v = st.columns([3.5, 2.2, 2.2, 1.6, 1.5])
            
            firmantes_actuales = obtener_firmantes_acta(meta_v)
            pdf_bytes_acta = generar_pdf_individual_acta(meta_v, df_acta_item)

            with col_info_v:
                st.markdown(f"**Vista Previa:** <span style='font-size:0.82rem; font-family:monospace;'>{pdf_key}</span>", unsafe_allow_html=True)
            with col_edit_v:
                if st.button("✏️ Editar Firmantes", key=f"panel_edit_{pdf_key}", use_container_width=True):
                    st.session_state[edit_state_key] = not st.session_state[edit_state_key]
            with col_dl_v:
                st.download_button(
                    label="📥 Descargar PDF",
                    data=pdf_bytes_acta,
                    file_name=f"Acta_{pdf_key.replace('.pdf', '')}.pdf",
                    mime="application/pdf",
                    key=f"panel_dl_{pdf_key}",
                    use_container_width=True
                )
            with col_print_v:
                st.caption("🖨️ Para imprimir: descargue el PDF")
            with col_close_v:
                if st.button("❌ Cerrar", key=f"panel_close_{pdf_key}", use_container_width=True):
                    st.session_state['vista_acta_activa'] = None
                    st.rerun()

            if st.session_state[edit_state_key]:
                st.markdown("<br>", unsafe_allow_html=True)
                with st.container(border=True):
                    st.markdown(f"**Editando Firmantes para este documento:** <span style='font-family:monospace; color:#1f4e78;'>{pdf_key}</span>", unsafe_allow_html=True)
                    st.markdown("<span style='font-size:0.8rem; color:#555;'>Los cambios aplicarán <b>únicamente</b> a esta acta y se reflejarán tanto aquí como en la descarga consolidada.</span>", unsafe_allow_html=True)
                    st.markdown("<br>", unsafe_allow_html=True)

                    nuevo_elab = st.text_input("1. Elaboró / Recibido", firmantes_actuales['elaborado_por'], key=f"in_elab_{pdf_key}")
                    nuevo_entre = st.text_input("2. Entregado Bodega", firmantes_actuales['entregado_por'], key=f"in_entre_{pdf_key}")
                    nuevo_vali = st.text_input("3. Validó / Autorizó", firmantes_actuales['validado_por'], key=f"in_vali_{pdf_key}")

                    st.markdown("<br>", unsafe_allow_html=True)
                    col_save_btn, col_cancel_btn = st.columns(2)
                    with col_save_btn:
                        if st.button("💾 Guardar Cambios de esta Acta", key=f"save_ind_{pdf_key}", use_container_width=True):
                            if 'firmantes_individuales_store' not in st.session_state:
                                st.session_state['firmantes_individuales_store'] = {}
                            st.session_state['firmantes_individuales_store'][pdf_key] = {
                                'elaborado_por': nuevo_elab,
                                'entregado_por': nuevo_entre,
                                'validado_por': nuevo_vali
                            }
                            st.session_state[edit_state_key] = False
                            st.success("✅ ¡Firmantes actualizados con éxito para esta acta y para el consolidado general!")
                    with col_cancel_btn:
                        if st.button("Cancelar", key=f"cancel_ind_{pdf_key}", use_container_width=True):
                            st.session_state[edit_state_key] = False

            st.markdown("<hr style='margin: 20px 0; border-color: #ddd;'>", unsafe_allow_html=True)

            st.markdown("<div style='text-align: center; font-family: Helvetica, sans-serif;'>", unsafe_allow_html=True)
            st.markdown("<span style='font-size:0.8rem; color:#555; font-weight:600;'>MINISTERIO DE SALUD PÚBLICA DEL ECUADOR</span>", unsafe_allow_html=True)
            st.markdown("<h3 style='color:#163a5f; margin: 4px 0;'>HOSPITAL PROVINCIAL GENERAL DOCENTE VICENTE CORRAL MOSCOSO</h3>", unsafe_allow_html=True)
            st.markdown("<span style='font-size:0.85rem; font-weight:bold; color:#333;'>ACTA OFICIAL DE DISPENSACIÓN Y CRUCE DE STOCK (FEFO)</span>", unsafe_allow_html=True)
            st.markdown(f"<br><span style='font-size:0.75rem; color:#777;'>Archivo de Origen: {pdf_key}</span>", unsafe_allow_html=True)
            st.markdown("</div>", unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)

            col_m_serv, col_m_emi = st.columns([6, 4])
            with col_m_serv:
                st.markdown(f"**SERVICIO:** <span style='color:#1f4e78;'>{meta_v['servicio']}</span>", unsafe_allow_html=True)
            with col_m_emi:
                st.markdown(f"**EMISIÓN:** {ahora().strftime('%d/%m/%Y, %H:%M:%S')}", unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)

            df_tabla_modal = df_acta_item[['Nro.', 'Código', 'Dispositivo Médico', 'Cant. Aprobada', 'Lotes y Cantidades a Despachar', 'Fechas de Caducidad', 'Stock Bodega']].copy()
            df_tabla_modal.columns = ['Nro.', 'Código', 'Dispositivo Médico', 'Cant. Ap.', 'Lotes & Cantidades a Despachar', 'Fechas Caducidad', 'Stock']

            st.dataframe(df_tabla_modal, use_container_width=True, hide_index=True)

            st.markdown("<br>", unsafe_allow_html=True)

            firmantes_actuales = obtener_firmantes_acta(meta_v)
            col_s1, col_s2, col_s3 = st.columns(3)
            with col_s1:
                st.markdown(f"<div style='font-size:0.75rem; border-top:1px solid #333; padding-top:6px; text-align:center;'><b>ELABORÓ / RECIBIDO:</b><br>{firmantes_actuales['elaborado_por']}</div>", unsafe_allow_html=True)
            with col_s2:
                st.markdown(f"<div style='font-size:0.75rem; border-top:1px solid #333; padding-top:6px; text-align:center;'><b>ENTREGADO BODEGA:</b><br>{firmantes_actuales['entregado_por']}</div>", unsafe_allow_html=True)
            with col_s3:
                st.markdown(f"<div style='font-size:0.75rem; border-top:1px solid #333; padding-top:6px; text-align:center;'><b>VALIDÓ / AUTORIZÓ:</b><br>{firmantes_actuales['validado_por']}</div>", unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)
            st.markdown(f"<span style='font-size:0.8rem; color:#666;'>{len(df_acta_item)} ítems en este pedido</span>", unsafe_allow_html=True)

    else:
        col_t_left, col_t_right = st.columns([7, 3])
        with col_t_left:
            st.markdown("### Actas Oficiales de Dispensación y Cruce de Stock")
            st.markdown("<span style='color:#555; font-size:0.9rem;'>Cada pedido procesado cuenta con su acta institucional con firmas de responsabilidad listas para imprimir o archivar.</span>", unsafe_allow_html=True)
        with col_t_right:
            if 'pdf_res' in st.session_state:
                st.markdown("<div style='text-align: right;'>", unsafe_allow_html=True)
                
                if 'metadata_actas_store' in st.session_state and 'df_resultado' in st.session_state:
                    pdf_bytes_masivo = generar_pdf_consolidado_actualizado(
                        st.session_state['metadata_actas_store'], 
                        st.session_state['df_resultado']
                    )
                else:
                    pdf_bytes_masivo = st.session_state['pdf_res']

                st.download_button(
                    label="⬇️ Descargar Todas las Actas (.pdf)",
                    data=pdf_bytes_masivo,
                    file_name="Actas_Oficiales_Consolidas.pdf",
                    mime="application/pdf",
                    key="btn_dl_all_actas_top",
                    use_container_width=True
                )
                st.markdown("</div>", unsafe_allow_html=True)
            else:
                st.button("⬇️ Descargar Todas las Actas (.pdf)", disabled=True, use_container_width=True, key="btn_dl_all_dis")

        st.markdown("<br>", unsafe_allow_html=True)

        if 'df_resultado' in st.session_state and st.session_state['df_resultado'] is not None and 'metadata_actas_store' in st.session_state:
            df_res_actas = st.session_state['df_resultado']
            metadata_list = st.session_state['metadata_actas_store']

            for i in range(0, len(metadata_list), 3):
                cols = st.columns(3)
                for j in range(3):
                    if i + j < len(metadata_list):
                        meta = metadata_list[i + j]
                        pdf_orig = meta['nombre_pdf']
                        serv_name = meta['servicio']
                        df_acta_item = df_res_actas[df_res_actas['PDF Origen'] == pdf_orig]
                        
                        num_items_acta = len(df_acta_item)
                        has_quiebres = df_acta_item['Lotes y Cantidades a Despachar'].str.contains('FALTAN|SIN LOTE', case=False, na=False).any()
                        firmantes_card = obtener_firmantes_acta(meta)

                        with cols[j]:
                            with st.container(border=True):
                                col_badge, col_status = st.columns([7, 3])
                                with col_badge:
                                    st.markdown(f"<span style='background-color:#f1f3f5; color:#495057; padding:2px 8px; border-radius:6px; font-size:0.7rem; font-weight:600; border:1px solid #dee2e6;'>{num_items_acta} ítems</span>", unsafe_allow_html=True)
                                with col_status:
                                    if has_quiebres:
                                        st.markdown("<div style='text-align: right;'><span style='background-color:#f8d7da; color:#842029; padding:2px 8px; border-radius:6px; font-size:0.7rem; font-weight:600;'>Con Quiebres</span></div>", unsafe_allow_html=True)
                                    else:
                                        st.markdown("<div style='text-align: right;'><span style='background-color:#d1e7dd; color:#0f5132; padding:2px 8px; border-radius:6px; font-size:0.7rem; font-weight:600;'>Conforme</span></div>", unsafe_allow_html=True)

                                st.markdown(f"<h5 style='color:#163a5f; margin: 8px 0 2px 0; font-size:0.95rem;'>{serv_name}</h5>", unsafe_allow_html=True)
                                st.markdown(f"<span style='color:#6c757d; font-size:0.75rem; font-family:monospace; word-break:break-all;'>{pdf_orig}</span>", unsafe_allow_html=True)

                                st.markdown("<hr style='margin: 8px 0; border-color: #eaeaea;'>", unsafe_allow_html=True)

                                st.markdown(f"""
                                <div style='font-size:0.78rem; color:#333; line-height: 1.5;'>
                                    <b>Elaboró:</b> {firmantes_card['elaborado_por']}<br>
                                    <b>Entregó:</b> {firmantes_card['entregado_por']}<br>
                                    <b>Autorizó:</b> {firmantes_card['validado_por']}
                                </div>
                                """, unsafe_allow_html=True)

                                st.markdown("<br>", unsafe_allow_html=True)

                                col_btn_view, col_btn_dl = st.columns([7, 3])
                                with col_btn_view:
                                    if st.button("👁️ Ver Acta", key=f"btn_view_panel_{pdf_orig}_{i+j}", use_container_width=True):
                                        st.session_state['vista_acta_activa'] = meta
                                        st.session_state[f"editing_firmantes_{pdf_orig}"] = False
                                        st.rerun()
                                with col_btn_dl:
                                    pdf_bytes_individual = generar_pdf_individual_acta(meta, df_acta_item)
                                    st.download_button(
                                        label="📥",
                                        data=pdf_bytes_individual,
                                        file_name=f"Acta_{pdf_orig.replace('.pdf', '')}.pdf",
                                        mime="application/pdf",
                                        key=f"btn_dl_{pdf_orig}_{i+j}",
                                        use_container_width=True
                                    )
        else:
            st.info("📂 Cargue sus archivos y ejecute el cruce hospitalario en la pestaña **'Cruce de Lote'** para generar y visualizar las tarjetas de las Actas Oficiales.")

# 6. ROTACIÓN (una sola carga de 4 archivos alimenta los 3 botones)
elif selected_tab in ["🚫 Sin Rotación", "🐢 Baja Rotación", "⏱️ Análisis de Tiempo de Consumo"]:
    info_rot = {
        "🚫 Sin Rotación": ("🚫 Productos Sin Rotación", "Productos con stock que no han tenido egresos en el período definido."),
        "🐢 Baja Rotación": ("🐢 Productos de Baja Rotación", "Productos que se mueven, pero cuyo stock alcanza para demasiados meses."),
        "⏱️ Análisis de Tiempo de Consumo": ("⏱️ Análisis de Tiempo de Consumo", "Cuánto durará el stock y qué lotes caducarán antes de consumirse (FEFO)."),
    }
    titulo_r, desc_r = info_rot[selected_tab]
    st.markdown(f"""<div class="hospital-header"><h1>{titulo_r}</h1><p>{desc_r}</p></div>""", unsafe_allow_html=True)

    datos_rot = st.session_state.get('rot_datos')

    # ---------- CARGA ÚNICA ----------
    with st.expander("📂 Carga de archivos de Rotación (se usan en los 3 botones)", expanded=datos_rot is None):
        st.caption("Suba los 4 reportes una sola vez. Los resultados quedan disponibles en Sin Rotación, Baja Rotación y Tiempo de Consumo.")
        r1, r2, r3, r4 = st.columns(4)
        with r1:
            f_cons = st.file_uploader("1. Consumo detallado (egresos)", type=["xls", "xlsx"], key="rot_up_cons")
        with r2:
            f_exis = st.file_uploader("2. Existencias en stock (lotes)", type=["xls", "xlsx"], key="rot_up_exis")
        with r3:
            f_ingr = st.file_uploader("3. Ingreso mensual", type=["xls", "xlsx"], key="rot_up_ingr")
        with r4:
            f_unif = st.file_uploader("4. Reporte stock unificado", type=["xls", "xlsx"], key="rot_up_unif")
        cb1, cb2 = st.columns([3, 1])
        with cb2:
            if st.button("🔄 Procesar Rotación", key="rot_btn_proc", use_container_width=True):
                if f_cons and f_exis and f_ingr and f_unif:
                    with st.spinner("⏳ Leyendo reportes y calculando rotación..."):
                        d, errs = cargar_archivos_rotacion(f_cons.getvalue(), f_exis.getvalue(), f_ingr.getvalue(), f_unif.getvalue())
                    if errs:
                        for e_ in errs:
                            st.error(e_)
                    else:
                        st.session_state['rot_datos'] = d
                        st.rerun()
                else:
                    st.warning("⚠️ Cargue los 4 archivos antes de procesar.")
        with cb1:
            if datos_rot is not None:
                st.success(f"✅ Datos cargados · Período de consumo: {datos_rot['desde']:%d/%m/%Y} al {datos_rot['hasta']:%d/%m/%Y} · "
                           f"Stock solo de BOD FARM · {datos_rot.get('lotes_fusionados', 0)} filas de lotes repetidos sumadas")

    if datos_rot is None:
        st.info("ℹ️ Cargue los 4 archivos y presione **Procesar Rotación** para ver los resultados.")
    else:
        # ---------- CRITERIOS ----------
        tipos_disp = sorted(datos_rot['consumo']['Tipo'].unique().tolist())
        with st.expander("⚙️ Criterios de análisis", expanded=False):
            k1, k2, k3, k4 = st.columns(4)
            with k1:
                dias_sr = st.number_input("Sin rotación: días sin egresos ≥", 30, 720, 180, 15, key="rot_dias_sr")
            with k2:
                meses_br = st.number_input("Baja rotación: cobertura mayor a (meses)", 1, 60, 12, 1, key="rot_meses_br")
            with k3:
                meses_rg = st.number_input("Riesgo alto: caduca en ≤ (meses)", 1, 24, 6, 1, key="rot_meses_rg")
            with k4:
                tipos_sel = st.multiselect("Egresos que cuentan como consumo", tipos_disp,
                                           default=[t for t in ['EGRESO', 'SERVICIO'] if t in tipos_disp], key="rot_tipos")
            st.caption("Devoluciones, préstamos y donaciones normalmente no son consumo real; por eso no se incluyen por defecto.")

        res = calcular_rotacion(datos_rot, tipos_sel, dias_sr, meses_br, meses_rg)
        base = res['base']
        lotes_enr = enriquecer_lotes(res['lotes'], datos_rot, base)

        # ---------- KPIs GENERALES ----------
        lt = lotes_enr
        val_riesgo = lt['Valor en riesgo $'].sum() if not lt.empty else 0
        q1, q2, q3, q4 = st.columns(4)
        for col_, tit, val, sub, colr in [
            (q1, "Productos con stock", f"{len(base):,}", "en BOD FARM (bodega)", "#163a5f"),
            (q2, "🚫 Sin rotación", f"{len(res['sin_rot']):,}", f"${res['sin_rot']['Valor_Stock'].sum():,.2f} inmovilizados", "#C00000"),
            (q3, "🐢 Baja rotación", f"{len(res['baja']):,}", f"cobertura > {meses_br} meses", "#b8860b"),
            (q4, "⏱️ Valor en riesgo de caducar", f"${val_riesgo:,.2f}", "no se consumirá a tiempo", "#C00000")]:
            with col_:
                with st.container(border=True):
                    st.markdown(tit)
                    st.markdown(f"<h2 style='color:{colr}; margin:0; padding:5px 0;'>{val}</h2>", unsafe_allow_html=True)
                    st.markdown(f"<span style='color:#666; font-size:0.82rem;'>{sub}</span>", unsafe_allow_html=True)

        sb1, sb2, sb3 = st.columns([2.6, 1.2, 1.2])
        with sb1:
            q_rot = st.text_input("Buscar", placeholder="🔍 Buscar producto, código, lote o proveedor...", label_visibility="collapsed", key="rot_search")
        # Las descargas "TODO" se construyen después de preparar las tablas de las 3 pestañas
        zona_todo_excel = sb2.empty()
        zona_todo_pdf = sb3.empty()

        def filtrar(df):
            if q_rot and not df.empty:
                qq = q_rot.upper()
                mask = pd.Series(False, index=df.index)
                for c in ['Producto', 'Codigo', 'Código', 'Lote', 'Proveedor']:
                    if c in df.columns:
                        mask |= df[c].astype(str).str.upper().str.contains(qq, regex=False, na=False)
                return df[mask]
            return df

        # Proveedor / tipo de ingreso del lote más próximo a caducar, por producto
        if not lotes_enr.empty:
            info_prov = (lotes_enr.sort_values('Caducidad').drop_duplicates('Código')
                         .set_index('Código')[['Lote', 'Tipo de ingreso', 'Proveedor', 'Cant. ingresada del lote', '% Pérdida/Canje']])
            info_prov.columns = ['Lote próximo', 'Tipo de ingreso', 'Proveedor', 'Cant. ingresada', '% Pérdida/Canje']
        else:
            info_prov = pd.DataFrame()

        def con_prov(df):
            if info_prov.empty:
                return df
            return df.merge(info_prov, left_on='Código', right_index=True, how='left')

        def fmt_fechas(df):
            d = df.copy()
            for c in d.columns:
                if pd.api.types.is_datetime64_any_dtype(d[c]):
                    d[c] = d[c].dt.strftime('%d/%m/%Y').fillna('—')
            return d

        # ---------- TABLAS DE CADA PESTAÑA (se arman siempre, para la descarga completa) ----------
        meses_ing_rec = st.session_state.get('sr_meses_ingreso', 5)
        t_sin, sr_excluidos = tabla_sin_rotacion_oficial(res, lotes_enr, datos_rot, meses_ing_rec)

        meses_ing_br = st.session_state.get('br_meses_ingreso', 5)
        t_baja, br_excluidos = tabla_baja_rotacion_oficial(res, lotes_enr, datos_rot, meses_ing_br)

        t_prod = base[['Codigo', 'Producto', 'Stock Total', 'Consumo_Mensual', 'Meses_Cobertura', 'Fecha_Agotamiento', 'Proxima_Caducidad', 'Lotes', 'Valor_Stock']].sort_values('Meses_Cobertura', na_position='last').copy()
        t_prod.columns = ['Código', 'Producto', 'Stock bodega', 'Consumo mensual', 'Meses de cobertura', 'Agotamiento estimado', 'Próxima caducidad', 'N° lotes', 'Valor stock $']

        t_riesgo = lt[lt['Estado'] != "🟢 SE CONSUME A TIEMPO"] if not lt.empty else lt

        cols_pdf_sin = list(t_sin.columns)
        cols_pdf_baja = list(t_baja.columns)
        cols_pdf_prod = ['Código', 'Producto', 'Stock bodega', 'Consumo mensual', 'Meses de cobertura', 'Agotamiento estimado', 'Próxima caducidad', 'N° lotes', 'Valor stock $']
        cols_pdf_lote = ['Estado', 'Producto', 'Lote', 'Caducidad', 'Existen', 'Cant. ingresada del lote', 'Unidades en riesgo', '% Pérdida/Canje', 'Valor en riesgo $', 'Tipo de ingreso', 'Proveedor', 'Acción sugerida']
        def sel(df, cols):
            return df[[c for c in cols if c in df.columns]]

        sub_sin = f"Productos sin egresos de consumo en los últimos {dias_sr} días, ordenados por valor inmovilizado."
        sub_baja = f"Productos con movimiento cuyo stock de bodega alcanza para más de {meses_br} meses."
        sub_prod = "Meses de cobertura = stock de bodega ÷ consumo mensual promedio."
        sub_lote = "Lotes que no se alcanzarán a consumir antes de caducar (simulación FEFO), con proveedor, tipo de ingreso y % de pérdida/canje."

        # ---------- DESCARGAS DE TODO (arriba) ----------
        if st.session_state.get('rot_firma_todo') != (dias_sr, meses_br, meses_rg, tuple(tipos_sel)):
            st.session_state.pop('rot_pdf_todo', None)
        with zona_todo_excel.container():
            st.download_button("📊 Excel COMPLETO (todo)", data=excel_completo_rot(t_sin, t_baja, t_prod, lt, datos_rot),
                               file_name=f"Rotacion_COMPLETO_{ahora():%Y%m%d}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                               use_container_width=True, key="rot_dl_all_xlsx")
        with zona_todo_pdf.container():
            if st.button("📄 Generar Informe COMPLETO (PDF)", use_container_width=True, key="rot_gen_all_pdf"):
                with st.spinner("Generando informe completo..."):
                    st.session_state['rot_pdf_todo'] = pdf_unir([
                        pdf_informe_jefatura(lotes_enr, res, datos_rot, dias_sr, meses_br),
                        pdf_sin_rotacion_oficial(t_sin, datos_rot, sr_excluidos, meses_ing_rec),
                        pdf_baja_rotacion_oficial(t_baja, datos_rot, br_excluidos, meses_ing_br, meses_br),
                        pdf_seccion("Tiempo de Consumo por Producto", sub_prod, sel(t_prod, cols_pdf_prod), datos_rot),
                        pdf_seccion("Riesgo de Caducidad por Lote", sub_lote, sel(t_riesgo, cols_pdf_lote), datos_rot),
                    ])
                    st.session_state['rot_firma_todo'] = (dias_sr, meses_br, meses_rg, tuple(tipos_sel))
            if st.session_state.get('rot_pdf_todo'):
                st.download_button("⬇️ Descargar Informe COMPLETO", st.session_state['rot_pdf_todo'],
                                   file_name=f"Informe_Rotacion_COMPLETO_{ahora():%Y%m%d}.pdf", mime="application/pdf",
                                   use_container_width=True, key="rot_dl_all_pdf")

        def descargas_pestana(nombre, df_excel, df_pdf, subtitulo, clave):
            d1, d2, _ = st.columns([1.3, 1.3, 3])
            with d1:
                st.download_button(f"📊 Excel de {nombre}", excel_una_hoja(df_excel, nombre, datos_rot),
                                   file_name=f"{clave}_{ahora():%Y%m%d}.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key=f"rot_xl_{clave}")
            with d2:
                st.download_button(f"📄 PDF de {nombre}", pdf_seccion(nombre, subtitulo, df_pdf, datos_rot),
                                   file_name=f"{clave}_{ahora():%Y%m%d}.pdf", mime="application/pdf",
                                   use_container_width=True, key=f"rot_pdf_{clave}")

        money = {'Valor stock $': st.column_config.NumberColumn(format="$ %.2f"),
                 'Valor en riesgo $': st.column_config.NumberColumn(format="$ %.2f")}

        if selected_tab == "🚫 Sin Rotación":
            c_sr1, c_sr2 = st.columns([1.3, 4])
            with c_sr1:
                st.number_input("Excluir ingresos de los últimos (meses)", 0, 12, 5, 1, key="sr_meses_ingreso",
                                help="Un lote que ingresó a bodega recientemente no se considera sobrestock ni sin rotación.")
            df_v = filtrar(t_sin.rename(columns={'Código': 'Codigo', 'PROVEEDOR': 'Proveedor', 'LOTE': 'Lote'})).rename(
                columns={'Codigo': 'Código', 'Proveedor': 'PROVEEDOR', 'Lote': 'LOTE'}) if not t_sin.empty else t_sin
            n_rojo = int((df_v['Alerta normativa'] != '').sum()) if not df_v.empty else 0
            with c_sr2:
                st.markdown(f"**{df_v['Código'].nunique() if not df_v.empty else 0} productos · {len(df_v)} lotes** sin salidas en los últimos **{dias_sr} días** "
                            f"({(df_v.drop_duplicates('Código')['CLASIFICACIÓN'] == 'NUNCA SALIÓ').sum() if not df_v.empty else 0} nunca salieron). "
                            f"Se excluyeron **{sr_excluidos} lotes** con ingreso en los últimos {meses_ing_rec} meses.")
            if n_rojo:
                st.error(f"🔴 **{n_rojo} lotes caducan en 6 meses o menos y no tienen consumo.** Según el **Acuerdo Ministerial 00015-2019 "
                         f"(Reglamento de Canje), Disposición General CUARTA**, se debe analizar el consumo 6 meses antes del vencimiento "
                         f"y, si no llegará a consumirse, **efectuar la redistribución respectiva**.")
            df_prod_sr = agrupar_sin_rotacion_por_producto(df_v) if not df_v.empty else df_v
            st.markdown("**⬇️ Descargas**")
            d1, d2, d3, d4 = st.columns(4)
            with d1:
                st.download_button("📄 PDF por LOTE", pdf_sin_rotacion_oficial(df_v, datos_rot, sr_excluidos, meses_ing_rec) if not df_v.empty else b"",
                                   file_name=f"Sin_Rotacion_por_Lote_{ahora():%Y%m%d}.pdf", mime="application/pdf",
                                   use_container_width=True, key="rot_pdf_Sin_Rotacion", disabled=df_v.empty)
            with d2:
                st.download_button("📊 Excel por LOTE", excel_sin_rotacion_oficial(df_v, datos_rot) if not df_v.empty else b"",
                                   file_name=f"Sin_Rotacion_por_Lote_{ahora():%Y%m%d}.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="rot_xl_Sin_Rotacion", disabled=df_v.empty)
            with d3:
                st.download_button("📄 PDF por PRODUCTO", pdf_sin_rotacion_producto(df_prod_sr, datos_rot, sr_excluidos, meses_ing_rec) if not df_v.empty else b"",
                                   file_name=f"Sin_Rotacion_por_Producto_{ahora():%Y%m%d}.pdf", mime="application/pdf",
                                   use_container_width=True, key="rot_pdf_Sin_Rotacion_prod", disabled=df_v.empty)
            with d4:
                st.download_button("📊 Excel por PRODUCTO", excel_sin_rotacion_producto(df_prod_sr, datos_rot) if not df_v.empty else b"",
                                   file_name=f"Sin_Rotacion_por_Producto_{ahora():%Y%m%d}.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="rot_xl_Sin_Rotacion_prod", disabled=df_v.empty)
            vista_sr = st.radio("Ver en pantalla", ["📦 Por lote", "🧾 Por producto"], horizontal=True, key="sr_vista")
            if vista_sr == "🧾 Por producto" and not df_v.empty:
                df_v = df_prod_sr
            if not df_v.empty:
                vista = fmt_fechas(df_v)
                estilo_rojo = vista.style.apply(
                    lambda r: ['color: #C00000; font-weight: 700; background-color: #FDECEC' if r['Alerta normativa'] else '' for _ in r], axis=1)
                st.dataframe(estilo_rojo, use_container_width=True, hide_index=True,
                             column_config={'Valor lote $': st.column_config.NumberColumn(format="$ %.2f"),
                                            '% DE PÉRDIDA': st.column_config.NumberColumn(format="%.0f%%"),
                                            'Días para caducar': None})
            else:
                st.info("No hay productos sin rotación con los criterios actuales.")

        elif selected_tab == "🐢 Baja Rotación":
            c_br1, c_br2 = st.columns([1.3, 4])
            with c_br1:
                st.number_input("Excluir ingresos de los últimos (meses)", 0, 12, 5, 1, key="br_meses_ingreso",
                                help="Un lote que ingresó a bodega recientemente no se considera baja rotación.")
            df_v = filtrar(t_baja.rename(columns={'Código': 'Codigo', 'PROVEEDOR': 'Proveedor', 'LOTE': 'Lote'})).rename(
                columns={'Codigo': 'Código', 'Proveedor': 'PROVEEDOR', 'Lote': 'LOTE'}) if not t_baja.empty else t_baja
            n_rojo_br = int(df_v['Alerta normativa'].str.contains('REDISTRIBUIR|VENCIDO', regex=True).sum()) if not df_v.empty else 0
            n_nar_br = int(df_v['Alerta normativa'].str.contains('VIGILAR').sum()) if not df_v.empty else 0
            with c_br2:
                st.markdown(f"**{df_v['Código'].nunique() if not df_v.empty else 0} productos · {len(df_v)} lotes** con consumo, pero con stock para "
                            f"**más de {meses_br} meses**. Se excluyeron **{br_excluidos} lotes** con ingreso en los últimos {meses_ing_br} meses.")
            if n_rojo_br:
                st.error(f"🔴 **{n_rojo_br} lotes caducan en 6 meses o menos y no se alcanzarán a consumir.** Según el **Acuerdo Ministerial "
                         f"00015-2019 (Reglamento de Canje), Disposición General CUARTA**, corresponde **efectuar la redistribución respectiva**.")
            if n_nar_br:
                st.warning(f"🟠 **{n_nar_br} lotes a vigilar:** con el consumo actual se agotarán después de su caducidad. Priorice su uso o gestione redistribución/canje con anticipación.")
            d1, d2, _ = st.columns([1.3, 1.3, 3])
            with d1:
                st.download_button("📊 Excel de Baja Rotación", excel_baja_rotacion_oficial(df_v, datos_rot) if not df_v.empty else b"",
                                   file_name=f"Baja_Rotacion_{ahora():%Y%m%d}.xlsx",
                                   mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                   use_container_width=True, key="rot_xl_Baja_Rotacion", disabled=df_v.empty)
            with d2:
                st.download_button("📄 PDF de Baja Rotación", pdf_baja_rotacion_oficial(df_v, datos_rot, br_excluidos, meses_ing_br, meses_br) if not df_v.empty else b"",
                                   file_name=f"Baja_Rotacion_{ahora():%Y%m%d}.pdf", mime="application/pdf",
                                   use_container_width=True, key="rot_pdf_Baja_Rotacion", disabled=df_v.empty)
            if not df_v.empty:
                vista = fmt_fechas(df_v)
                def _color_br(r):
                    a = r['Alerta normativa']
                    if 'REDISTRIBUIR' in a or 'VENCIDO' in a:
                        return ['color: #B00020; font-weight: 700; background-color: #FDECEC'] * len(r)
                    if a:
                        return ['color: #B45F06; font-weight: 600; background-color: #FFF2E0'] * len(r)
                    return [''] * len(r)
                st.dataframe(vista.style.apply(_color_br, axis=1), use_container_width=True, hide_index=True,
                             column_config={'Valor lote $': st.column_config.NumberColumn(format="$ %.2f"),
                                            '% DE PÉRDIDA': st.column_config.NumberColumn(format="%.0f%%"),
                                            'Días para caducar': None})
            else:
                st.info("No hay productos de baja rotación con los criterios actuales.")

        else:
            meses_ing_tc = st.session_state.get('tc_meses_ingreso', 2)
            t_prod_tc = tabla_tiempo_consumo_producto(res, datos_rot)
            t_lote_tc, tc_excluidos = tabla_tiempo_consumo_lote(res, lotes_enr, datos_rot, meses_ing_tc)

            c_tc1, c_tc2 = st.columns([1.3, 4])
            with c_tc1:
                st.number_input("Excluir ingresos de los últimos (meses)", 0, 12, 2, 1, key="tc_meses_ingreso",
                                help="Aplica solo a la vista por lote: un lote recién ingresado aún no tuvo tiempo de consumirse.")
            a_prod = t_prod_tc['Alerta normativa'].astype(str)
            with c_tc2:
                st.markdown(f"**{len(t_prod_tc)} productos con stock.** "
                            f"⛔ {int(a_prod.str.contains('VENCIDO').sum())} vencidos · "
                            f"🔴 {int(a_prod.str.contains('REDISTRIBUIR').sum())} a redistribuir · "
                            f"🟠 {int(a_prod.str.contains('VIGILAR').sum())} a vigilar · "
                            f"🟣 {int(a_prod.str.contains('SOBRESTOCK').sum())} en sobrestock. "
                            f"Se excluyeron **{tc_excluidos} lotes** con ingreso en los últimos {meses_ing_tc} meses en la vista por lote.")
            if int(a_prod.str.contains('REDISTRIBUIR').sum()):
                st.error("🔴 Hay productos que caducan en 6 meses o menos y no se consumirán con el ritmo actual. Según el **AM 00015-2019, "
                         "Disposición General CUARTA**, corresponde evaluar su redistribución.")

            sub_t = st.radio("Vista", ["📦 Por producto", "⚠️ Riesgo por lote (FEFO)"], horizontal=True, label_visibility="collapsed", key="rot_sub_tc")

            if sub_t == "📦 Por producto":
                df_v = filtrar(t_prod_tc)
                st.caption("Meses de cobertura = stock de bodega ÷ consumo mensual promedio. Incluye TODOS los productos con stock, "
                           "con su fecha de agotamiento comparada contra su próxima caducidad.")
                d1, d2, _ = st.columns([1.3, 1.3, 3])
                with d1:
                    st.download_button("📊 Excel por PRODUCTO", excel_tiempo_consumo_producto(df_v, datos_rot) if not df_v.empty else b"",
                                       file_name=f"Tiempo_Consumo_Producto_{ahora():%Y%m%d}.xlsx",
                                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                       use_container_width=True, key="tc_xl_prod", disabled=df_v.empty)
                with d2:
                    st.download_button("📄 PDF por PRODUCTO", pdf_tiempo_consumo_producto(df_v, datos_rot) if not df_v.empty else b"",
                                       file_name=f"Tiempo_Consumo_Producto_{ahora():%Y%m%d}.pdf", mime="application/pdf",
                                       use_container_width=True, key="tc_pdf_prod", disabled=df_v.empty)
                if not df_v.empty:
                    vista = fmt_fechas(df_v)
                    def _color_tc(r):
                        a = r['Alerta normativa']
                        if 'VENCIDO' in a or 'REDISTRIBUIR' in a:
                            return ['background-color: #FDECEC; color: #B00020; font-weight: 700'] * len(r)
                        if 'VIGILAR' in a:
                            return ['background-color: #FFF2E0; color: #B45F06; font-weight: 600'] * len(r)
                        if 'SOBRESTOCK' in a:
                            return ['background-color: #EDE7F6; color: #5E35B1; font-weight: 600'] * len(r)
                        return [''] * len(r)
                    st.dataframe(vista.style.apply(_color_tc, axis=1), use_container_width=True, hide_index=True,
                                 column_config={'VALOR STOCK $': st.column_config.NumberColumn(format="$ %.2f")})
                else:
                    st.info("No hay productos con stock para mostrar.")

            else:
                df_v = filtrar(t_lote_tc)
                st.caption("Se simula el consumo en orden FEFO: los lotes que caducan antes se consumen primero. "
                           "'UNID. NO CONSUMIBLES' = lo que quedará sin consumir al llegar la fecha de caducidad.")
                d1, d2, _ = st.columns([1.3, 1.3, 3])
                with d1:
                    st.download_button("📊 Excel por LOTE", excel_tiempo_consumo_lote(df_v, datos_rot) if not df_v.empty else b"",
                                       file_name=f"Tiempo_Consumo_Lote_{ahora():%Y%m%d}.xlsx",
                                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                       use_container_width=True, key="tc_xl_lote", disabled=df_v.empty)
                with d2:
                    st.download_button("📄 PDF por LOTE", pdf_tiempo_consumo_lote(df_v, datos_rot, tc_excluidos, meses_ing_tc) if not df_v.empty else b"",
                                       file_name=f"Tiempo_Consumo_Lote_{ahora():%Y%m%d}.pdf", mime="application/pdf",
                                       use_container_width=True, key="tc_pdf_lote", disabled=df_v.empty)
                if df_v.empty:
                    st.info("No hay lotes con existencias.")
                else:
                    vista = fmt_fechas(df_v)
                    def _color_tc2(r):
                        a = r['Alerta normativa']
                        if 'VENCIDO' in a or 'REDISTRIBUIR' in a:
                            return ['background-color: #FDECEC; color: #B00020; font-weight: 700'] * len(r)
                        if 'VIGILAR' in a:
                            return ['background-color: #FFF2E0; color: #B45F06; font-weight: 600'] * len(r)
                        if 'SOBRESTOCK' in a:
                            return ['background-color: #EDE7F6; color: #5E35B1; font-weight: 600'] * len(r)
                        return [''] * len(r)
                    st.dataframe(vista.style.apply(_color_tc2, axis=1), use_container_width=True, hide_index=True,
                                 column_config={'Valor lote $': st.column_config.NumberColumn(format="$ %.2f"),
                                                '% DE PÉRDIDA': st.column_config.NumberColumn(format="%.0f%%"),
                                                'Días para caducar': None})
                    st.markdown("#### 🏢 Valor en riesgo por proveedor")
                    riesgo_prov = df_v[df_v['Alerta normativa'].str.contains('REDISTRIBUIR|VENCIDO|VIGILAR', regex=True)]
                    if not riesgo_prov.empty:
                        gp = (riesgo_prov.groupby(['PROVEEDOR', 'TIPO INGRESO'])
                              .agg(Lotes=('LOTE', 'size'), Unidades_en_riesgo=('UNID. NO CONSUMIBLES', 'sum'), Valor_en_riesgo=('Valor lote $', 'sum'))
                              .reset_index().sort_values('Valor_en_riesgo', ascending=False))
                        gp.columns = ['Proveedor', 'Tipo de ingreso', 'Lotes', 'Unidades en riesgo', 'Valor en riesgo $']
                        st.dataframe(gp, use_container_width=True, hide_index=True,
                                     column_config={'Valor en riesgo $': st.column_config.NumberColumn(format="$ %.2f")})
                    else:
                        st.info("Sin lotes en riesgo con los criterios actuales.")



# 7. CUADRE DE SISTEMAS: 4 sub-botones (Medisys vs SNI · Medisys vs eSbye · los 3 sistemas · PRESSUP)
elif selected_tab in PAGINAS_CUADRE:

    # ---------- 1️⃣ MEDISYS vs SNI ----------
    if selected_tab == "1️⃣ Medisys vs SNI":
        st.markdown("""<div class="hospital-header"><h1>1️⃣ Cuadre Medisys vs SNI</h1>
        <p>Cruce por lote entre las existencias de Medisys y el stock del SNI. Medisys es el sistema principal.</p></div>""",
                    unsafe_allow_html=True)
        Rs = st.session_state.get('cq_sni_res')
        with st.expander("📂 Carga de archivos", expanded=Rs is None):
            b1, b2 = st.columns(2)
            with b1:
                f_exis = st.file_uploader("1. Medisys · Existencias en stock (por lote)", type=["xls", "xlsx"], key="cqs_exis")
            with b2:
                f_sni = st.file_uploader("2. SNI · Stock de bodega", type=["xlsx", "xls"], key="cqs_sni")
            if st.button("⚖️ Cruzar Medisys vs SNI", key="cqs_btn", use_container_width=True):
                if f_exis and f_sni:
                    with st.spinner("⏳ Cruzando por lote..."):
                        rr, ee = calcular_cuadre_medisys_sni(f_exis.getvalue(), f_sni.getvalue())
                    if ee:
                        for e_ in ee:
                            st.error(e_)
                    else:
                        st.session_state['cq_sni_res'] = rr
                        st.rerun()
                else:
                    st.warning("⚠️ Cargue los 2 archivos antes de cruzar.")

        if Rs is None:
            st.info("ℹ️ Cargue los 2 archivos y presione **Cruzar Medisys vs SNI**.")
        else:
            v1 = Rs['v1']
            c1_ = v1['ESTADO'].value_counts()
            k1, k2, k3, k4 = st.columns(4)
            for col_, tit, val, sub, colr in [
                (k1, "✅ Lotes que cuadran", f"{c1_.get('CUADRA', 0):,} / {len(v1):,}", "", "#008000"),
                (k2, "🔴 Con diferencia", f"{c1_.get('DIFERENCIA', 0):,}", "cantidad distinta", "#C00000"),
                (k3, "🔵 INGRESAR en SNI", f"{int((v1['ACCIÓN EN SNI'] == 'INGRESAR EN SNI').sum()):,}",
                 f"{v1.loc[v1['ACCIÓN EN SNI'] == 'INGRESAR EN SNI', 'CANT. A AJUSTAR'].sum():,.0f} unid.", "#0D47A1"),
                (k4, "🟠 EGRESAR en SNI", f"{int((v1['ACCIÓN EN SNI'] == 'EGRESAR EN SNI').sum()):,}",
                 f"{v1.loc[v1['ACCIÓN EN SNI'] == 'EGRESAR EN SNI', 'CANT. A AJUSTAR'].sum():,.0f} unid.", "#B45F06")]:
                with col_:
                    with st.container(border=True):
                        st.markdown(tit)
                        st.markdown(f"<h2 style='color:{colr}; margin:0; padding:5px 0;'>{val}</h2>", unsafe_allow_html=True)
                        st.markdown(f"<span style='color:#666; font-size:0.82rem;'>{sub}</span>", unsafe_allow_html=True)

            xm = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            fch = ahora().strftime('%Y%m%d')
            st.download_button("📊 Descargar Excel: Medisys vs SNI", excel_cuadre({'v1': v1}, ['v1']),
                               file_name=f"Cuadre_Medisys_vs_SNI_{fch}.xlsx", mime=xm, key="cqs_dl")

            q_ = st.text_input("Buscar", placeholder="🔍 Buscar producto, código, lote o SKU...", label_visibility="collapsed", key="cqs_q")
            dfv = v1.copy()
            if q_:
                qq = q_.upper()
                mask = pd.Series(False, index=dfv.index)
                for c in dfv.columns:
                    if dfv[c].dtype == object:
                        mask |= dfv[c].astype(str).str.upper().str.contains(qq, regex=False, na=False)
                dfv = dfv[mask]
            st.caption(f"{len(dfv):,} filas")
            def _col_sni(r):
                v = str(r['ESTADO'])
                if str(r.get('¿CÓDIGO COINCIDE?', '')).startswith(('NO', 'SOLO CUM')):
                    return ['background-color: #EDE7F6; color: #5E35B1'] * len(r)
                if 'DIFERENCIA' in v:
                    return ['background-color: #FDECEC'] * len(r)
                if 'SOLO' in v:
                    return ['background-color: #FFF2E0'] * len(r)
                if 'CUADRA' in v:
                    return ['background-color: #E8F5E9'] * len(r)
                return [''] * len(r)
            vista_df = dfv.copy()
            for c in vista_df.columns:
                if pd.api.types.is_datetime64_any_dtype(vista_df[c]):
                    vista_df[c] = vista_df[c].dt.strftime('%d/%m/%Y')
            st.dataframe(vista_df.style.apply(_col_sni, axis=1) if len(vista_df) <= 3000 else vista_df, use_container_width=True, hide_index=True)
            if st.button("🗑️ Limpiar y cargar otros archivos", key="cqs_reset"):
                st.session_state.pop('cq_sni_res', None)
                st.rerun()

    # ---------- 2️⃣ MEDISYS vs eSbye ----------
    elif selected_tab == "2️⃣ Medisys vs eSbye":
        st.markdown("""<div class="hospital-header"><h1>2️⃣ Cuadre Medisys vs eSbye</h1>
        <p>Cruce por producto (stock unificado total de bodega) contra el saldo de eSbye. Se busca primero por código eSbye y,
        si no coincide, por CUM como respaldo. Los productos de Medisys de la misma ficha MSP se suman en un solo código eSbye.</p></div>""",
                    unsafe_allow_html=True)
        Re = st.session_state.get('cq_esb_res')
        with st.expander("📂 Carga de archivos", expanded=Re is None):
            b1, b2 = st.columns(2)
            with b1:
                f_unif = st.file_uploader("1. Medisys · Stock unificado (stock total por producto, BOD FARM)", type=["xls", "xlsx"], key="cqe_unif")
            with b2:
                f_esb = st.file_uploader("2. eSbye · Reporte Excel de productos", type=["xls", "xlsx", "html"], key="cqe_esb")
            if st.button("⚖️ Cruzar Medisys vs eSbye", key="cqe_btn", use_container_width=True):
                if f_unif and f_esb:
                    with st.spinner("⏳ Cruzando por código eSbye y CUM..."):
                        rr, ee = calcular_cuadre_medisys_esbye(f_unif.getvalue(), f_esb.getvalue())
                    if ee:
                        for e_ in ee:
                            st.error(e_)
                    else:
                        st.session_state['cq_esb_res'] = rr
                        st.rerun()
                else:
                    st.warning("⚠️ Cargue los 2 archivos antes de cruzar.")

        if Re is None:
            st.info("ℹ️ Cargue los 2 archivos y presione **Cruzar Medisys vs eSbye**.")
        else:
            v2 = Re['v2']
            c2_ = v2['ESTADO'].value_counts()
            k1, k2, k3, k4 = st.columns(4)
            for col_, tit, val, sub, colr in [
                (k1, "✅ Cuadran", f"{c2_.get('CUADRA', 0):,}", "", "#008000"),
                (k2, "🔴 Con diferencia", f"{c2_.get('DIFERENCIA', 0):,}", "", "#C00000"),
                (k3, "⚪ Solo en Medisys", f"{c2_.get('SOLO EN MEDISYS (sin código eSbye)', 0):,}", "sin código eSbye", "#555555"),
                (k4, "🟣 Solo en eSbye", f"{c2_.get('SOLO EN eSbye', 0):,}", "otros grupos de la entidad", "#5E35B1")]:
                with col_:
                    with st.container(border=True):
                        st.markdown(tit)
                        st.markdown(f"<h2 style='color:{colr}; margin:0; padding:5px 0;'>{val}</h2>", unsafe_allow_html=True)
                        st.markdown(f"<span style='color:#666; font-size:0.82rem;'>{sub}</span>", unsafe_allow_html=True)
            st.caption(f"Cruce usado: {int((v2['Cruce usado'] == 'CÓDIGO eSbye').sum())} por código eSbye · "
                      f"{int((v2['Cruce usado'] == 'CUM (respaldo)').sum())} por CUM como respaldo · "
                      f"{int((v2['Cruce usado'] == 'SIN COINCIDENCIA').sum())} sin ninguna coincidencia.")

            xm = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            fch = ahora().strftime('%Y%m%d')
            def _excel_v2(df):
                from openpyxl import Workbook
                wb = Workbook(); ws = wb.active; ws.title = "Medisys vs eSbye"
                ws.append(list(df.columns))
                for _, r in df.iterrows():
                    ws.append([v.strftime('%d/%m/%Y') if isinstance(v, pd.Timestamp) else ('' if pd.isna(v) else v) for v in r])
                out_ = io.BytesIO(); wb.save(out_); return out_.getvalue()
            st.download_button("📊 Descargar Excel: Medisys vs eSbye", _excel_v2(v2), file_name=f"Cuadre_Medisys_vs_eSbye_{fch}.xlsx", mime=xm, key="cqe_dl")

            q_ = st.text_input("Buscar", placeholder="🔍 Buscar producto o código...", label_visibility="collapsed", key="cqe_q")
            dfv = v2.copy()
            if q_:
                qq = q_.upper()
                mask = pd.Series(False, index=dfv.index)
                for c in dfv.columns:
                    if dfv[c].dtype == object:
                        mask |= dfv[c].astype(str).str.upper().str.contains(qq, regex=False, na=False)
                dfv = dfv[mask]
            st.caption(f"{len(dfv):,} filas")
            def _col_esb(r):
                v = str(r['ESTADO'])
                if 'DIFERENCIA' in v:
                    return ['background-color: #FDECEC'] * len(r)
                if 'SOLO EN eSbye' in v:
                    return ['background-color: #EDE7F6'] * len(r)
                if 'SOLO EN MEDISYS' in v:
                    return ['background-color: #FFF2E0'] * len(r)
                if 'CUADRA' in v:
                    return ['background-color: #E8F5E9'] * len(r)
                return [''] * len(r)
            st.dataframe(dfv.style.apply(_col_esb, axis=1) if len(dfv) <= 3000 else dfv, use_container_width=True, hide_index=True)
            if st.button("🗑️ Limpiar y cargar otros archivos", key="cqe_reset"):
                st.session_state.pop('cq_esb_res', None)
                st.rerun()

    # ---------- 3️⃣ MEDISYS, SNI y eSbye (código original de los 6 archivos) ----------
    elif selected_tab == "3️⃣ Medisys, SNI y eSbye":
        st.markdown("""<div class="hospital-header"><h1>⚖️ Cuadre de Sistemas: Medisys · SNI · eSbye</h1>
        <p>Medisys es el sistema principal. Se compara SNI por lote y eSbye por ficha MSP, y se genera la carga masiva para dejar eSbye igual a Medisys.</p></div>""",
                    unsafe_allow_html=True)
        R_c = st.session_state.get('cuadre_res')
        with st.expander("📂 Carga de archivos (misma fecha y hora de corte)", expanded=R_c is None):
            st.caption("Medisys: reportes de la bodega BOD FARM. SNI: stock de bodega. eSbye: 'REPORTE EXCEL DE PRODUCTOS' de la entidad.")
            a1, a2, a3 = st.columns(3)
            with a1:
                cf_exis = st.file_uploader("1. Medisys · Existencias en stock (por lote)", type=["xls", "xlsx"], key="cq_exis")
                cf_ingr = st.file_uploader("2. Medisys · Ingresos del año", type=["xls", "xlsx"], key="cq_ingr")
            with a2:
                cf_cons = st.file_uploader("3. Medisys · Consumos / egresos del año", type=["xls", "xlsx"], key="cq_cons")
                cf_sni = st.file_uploader("4. SNI · Stock de bodega", type=["xlsx", "xls"], key="cq_sni")
            with a3:
                cf_esb = st.file_uploader("5. eSbye · Reporte Excel de productos", type=["xls", "xlsx", "html"], key="cq_esb")
                cf_unif = st.file_uploader("6. Medisys · Stock unificado (stock BOD FARM)", type=["xls", "xlsx"], key="cq_unif")
                st.markdown("<br>", unsafe_allow_html=True)
                if st.button("⚖️ Ejecutar cuadre", key="cq_btn", use_container_width=True):
                    if all([cf_exis, cf_ingr, cf_cons, cf_sni, cf_esb]):
                        with st.spinner("⏳ Cruzando Medisys, SNI y eSbye..."):
                            res_c, errs_c = calcular_cuadre_sistemas(cf_exis.getvalue(), cf_ingr.getvalue(), cf_cons.getvalue(),
                                                                     cf_sni.getvalue(), cf_esb.getvalue(),
                                                                     cf_unif.getvalue() if cf_unif else None)
                        if errs_c:
                            for e_ in errs_c:
                                st.error(e_)
                        else:
                            st.session_state['cuadre_res'] = res_c
                            st.rerun()
                    else:
                        st.warning("⚠️ Cargue los 5 archivos antes de ejecutar el cuadre.")

        if R_c is None:
            st.info("ℹ️ Cargue los 5 archivos y presione **Ejecutar cuadre**.")
        else:
            T_c = _tablas_cuadre(R_c)
            c1_ = T_c['v1']['ESTADO'].value_counts()
            k1, k2, k3, k4 = st.columns(4)
            for col_, tit, val, sub, colr in [
                (k1, "Medisys = SNI (lotes)", f"{c1_.get('CUADRA', 0):,} / {len(T_c['v1']):,}", "lotes que cuadran", "#008000"),
                (k2, "🔵 INGRESO eSbye", f"${T_c['ing']['Valor total'].sum():,.2f}", f"{len(T_c['ing'])} fichas · {T_c['ing']['Cantidad'].sum():,.0f} unid.", "#0D47A1"),
                (k3, "🔴 EGRESO eSbye", f"${T_c['egr']['Valor total'].sum():,.2f}", f"{len(T_c['egr'])} fichas · {T_c['egr']['Cantidad'].sum():,.0f} unid.", "#C00000"),
                (k4, "🟠 POR REVISAR", f"{len(T_c['pr']):,}", f"+ {len(T_c['sin'])} productos sin código eSbye", "#B45F06")]:
                with col_:
                    with st.container(border=True):
                        st.markdown(tit)
                        st.markdown(f"<h2 style='color:{colr}; margin:0; padding:5px 0;'>{val}</h2>", unsafe_allow_html=True)
                        st.markdown(f"<span style='color:#666; font-size:0.82rem;'>{sub}</span>", unsafe_allow_html=True)

            st.markdown("**⬇️ Descargas**")
            xm = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            fch = ahora().strftime('%Y%m%d')
            d1, d2, d3, d4 = st.columns(4)
            with d1:
                st.download_button("📊 Medisys vs SNI", excel_cuadre(T_c, ['v1']), file_name=f"Cuadre_Medisys_vs_SNI_{fch}.xlsx", mime=xm, use_container_width=True, key="cq_dl1")
            with d2:
                st.download_button("📊 Medisys vs eSbye", excel_cuadre(T_c, ['v2']), file_name=f"Cuadre_Medisys_vs_eSbye_{fch}.xlsx", mime=xm, use_container_width=True, key="cq_dl2")
            with d3:
                st.download_button("📊 Los 3 sistemas", excel_cuadre(T_c, ['v3']), file_name=f"Cuadre_3_Sistemas_{fch}.xlsx", mime=xm, use_container_width=True, key="cq_dl3")
            with d4:
                st.download_button("📦 Carga masiva + POR REVISAR", excel_cuadre(T_c, ['ing', 'egr', 'pr', 'sin']), file_name=f"Carga_Masiva_eSbye_{fch}.xlsx", mime=xm, use_container_width=True, key="cq_dl4")
            st.download_button("📚 Excel COMPLETO (todas las hojas + resumen)", excel_cuadre(T_c, ['v1', 'v2', 'v3', 'ing', 'egr', 'pr', 'sin']),
                               file_name=f"Cuadre_Sistemas_COMPLETO_{fch}.xlsx", mime=xm, key="cq_dl_all")

            q_c = st.text_input("Buscar", placeholder="🔍 Buscar producto, código, lote o SKU...", label_visibility="collapsed", key="cq_q")
            vista_c = st.radio("Vista", ["1️⃣ Medisys vs SNI", "2️⃣ Medisys vs eSbye", "3️⃣ Los 3 sistemas", "🔵 Ingreso masivo", "🔴 Egreso masivo", "🟠 Por revisar", "⚪ Sin código eSbye"],
                               horizontal=True, label_visibility="collapsed", key="cq_vista")
            clave = {'1️⃣ Medisys vs SNI': 'v1', '2️⃣ Medisys vs eSbye': 'v2', '3️⃣ Los 3 sistemas': 'v3', '🔵 Ingreso masivo': 'ing',
                     '🔴 Egreso masivo': 'egr', '🟠 Por revisar': 'pr', '⚪ Sin código eSbye': 'sin'}[vista_c]
            dfc = T_c[clave].copy()
            if q_c:
                qq = q_c.upper()
                mask = pd.Series(False, index=dfc.index)
                for c in dfc.columns:
                    if dfc[c].dtype == object:
                        mask |= dfc[c].astype(str).str.upper().str.contains(qq, regex=False, na=False)
                dfc = dfc[mask]
            col_est = next((c for c in ['ALERTA SIN STOCK', 'ESTADO', 'Movimiento a cargar', 'ESTADO 3 SISTEMAS'] if c in dfc.columns), None)
            def _col_c(r):
                v = str(r[col_est]) if col_est else ''
                if 'SIN STOCK' in v:
                    return ['background-color: #EDE7F6; color: #5E35B1; font-weight: 700'] * len(r)
                if str(r.get('¿CÓDIGO COINCIDE?', '')).startswith(('NO', 'SOLO CUM')):
                    return ['background-color: #EDE7F6; color: #5E35B1'] * len(r)
                if col_est == 'ALERTA SIN STOCK':
                    cm_ = str(r.get('CUADRE POR MOVIMIENTOS', ''))
                    return ['background-color: #E8F5E9' if cm_.startswith('CUADRA') else ('background-color: #FFF2E0' if 'FALTA' in cm_ else '')] * len(r)
                if 'DIFERENCIA' in v or 'EGRESO' in v or 'LOS 3 DIFIEREN' in v:
                    return ['background-color: #FDECEC'] * len(r)
                if 'SOLO' in v or 'DIFIERE' in v:
                    return ['background-color: #FFF2E0'] * len(r)
                if 'CUADRA' in v:
                    return ['background-color: #E8F5E9'] * len(r)
                if 'INGRESO' in v:
                    return ['background-color: #E3F2FD'] * len(r)
                return [''] * len(r)
            st.caption(f"{len(dfc):,} filas")
            vista_df = fmt_fechas(dfc) if 'fmt_fechas' in dir() else dfc
            for c in vista_df.columns:
                if pd.api.types.is_datetime64_any_dtype(vista_df[c]):
                    vista_df[c] = vista_df[c].dt.strftime('%d/%m/%Y')
            st.dataframe(vista_df.style.apply(_col_c, axis=1) if col_est and len(vista_df) <= 3000 else vista_df,
                         use_container_width=True, hide_index=True)
            if st.button("🗑️ Limpiar cuadre y cargar otros archivos", key="cq_reset"):
                st.session_state.pop('cuadre_res', None)
                st.rerun()


    # ---------- 4️⃣ PRESSUP: consolidado de existencias por área ----------
    elif selected_tab == "4️⃣ PRESSUP":
        st.markdown("""<div class="hospital-header"><h1>4️⃣ PRESSUP: Consolidado de Existencias por Área</h1>
        <p>Suba el archivo "Existencias en stock" de cada área del hospital y se consolidan en un solo reporte,
        sumando cantidades cuando el mismo producto y lote se repite entre áreas o dentro de una misma área.</p></div>""",
                    unsafe_allow_html=True)
        if 'pressup_archivos' not in st.session_state:
            st.session_state['pressup_archivos'] = []

        with st.expander("📂 Carga de archivos por área", expanded=st.session_state.get('pressup_res') is None):
            st.caption("El área se detecta automáticamente desde la fila 'Bodega:' de cada archivo. Puede subir varios archivos a la vez.")
            nuevos = st.file_uploader("Existencias en stock de cada área", type=["xls", "xlsx"], accept_multiple_files=True, key="pressup_up")
            c_btn1, c_btn2 = st.columns([1.3, 1.3])
            with c_btn1:
                if st.button("➕ Agregar a la lista", key="pressup_add", use_container_width=True):
                    if nuevos:
                        for f_ in nuevos:
                            st.session_state['pressup_archivos'].append((f_.name, f_.getvalue()))
                        st.rerun()
                    else:
                        st.warning("⚠️ Seleccione al menos un archivo.")
            with c_btn2:
                if st.button("🗑️ Vaciar lista de archivos", key="pressup_clear", use_container_width=True):
                    st.session_state['pressup_archivos'] = []
                    st.session_state.pop('pressup_res', None)
                    st.rerun()

            if st.session_state['pressup_archivos']:
                st.markdown(f"**{len(st.session_state['pressup_archivos'])} archivo(s) listos para consolidar:**")
                for nom, _ in st.session_state['pressup_archivos']:
                    st.markdown(f"- {nom}")
                if st.button("🔄 Consolidar PRESSUP", key="pressup_btn", use_container_width=True):
                    with st.spinner("⏳ Leyendo y consolidando las áreas..."):
                        rr, ee = consolidar_pressup(st.session_state['pressup_archivos'])
                    if ee and rr is None:
                        for e_ in ee:
                            st.error(e_)
                    else:
                        for e_ in ee:
                            st.warning(e_)
                        st.session_state['pressup_res'] = rr
                        st.rerun()
            else:
                st.info("ℹ️ Agregue uno o más archivos de áreas y presione **Consolidar PRESSUP**.")

        Rp = st.session_state.get('pressup_res')
        if Rp is not None:
            cons = Rp['cons']
            k1, k2, k3, k4 = st.columns(4)
            for col_, tit, val, sub, colr in [
                (k1, "Áreas consolidadas", f"{Rp['n_areas']:,}", "", "#163a5f"),
                (k2, "Productos distintos", f"{Rp['n_productos']:,}", "", "#163a5f"),
                (k3, "Filas producto + lote", f"{len(cons):,}", "", "#163a5f"),
                (k4, "Valor total $", f"${cons['VALOR TOTAL $'].sum():,.2f}", f"{cons['EXISTENCIAS'].sum():,.0f} unidades", "#008000")]:
                with col_:
                    with st.container(border=True):
                        st.markdown(tit)
                        st.markdown(f"<h2 style='color:{colr}; margin:0; padding:5px 0;'>{val}</h2>", unsafe_allow_html=True)
                        st.markdown(f"<span style='color:#666; font-size:0.82rem;'>{sub}</span>", unsafe_allow_html=True)

            st.download_button("📊 Descargar Excel consolidado (PRESSUP)", excel_pressup(Rp),
                               file_name=f"PRESSUP_Consolidado_{ahora():%Y%m%d}.xlsx",
                               mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", key="pressup_dl")
            st.caption("El Excel incluye 4 hojas: Consolidado PRESSUP, Por Lote y Área, Por Producto (Total) y Áreas cargadas.")

            with st.expander("📋 Áreas detectadas en cada archivo cargado"):
                st.dataframe(Rp['resumen_areas'], use_container_width=True, hide_index=True)

            vista_pressup = st.radio("Vista", ["📄 Consolidado", "📦 Por Lote y Área", "🧾 Por Producto (Total)"],
                                     horizontal=True, label_visibility="collapsed", key="pressup_vista")
            q_ = st.text_input("Buscar", placeholder="🔍 Buscar producto, código, CUM o lote...", label_visibility="collapsed", key="pressup_q")

            def _filtrar_p(df):
                if not q_:
                    return df
                qq = q_.upper()
                mask = pd.Series(False, index=df.index)
                for c in df.columns:
                    if df[c].dtype == object:
                        mask |= df[c].astype(str).str.upper().str.contains(qq, regex=False, na=False)
                return df[mask]

            if vista_pressup == "📄 Consolidado":
                dfv = _filtrar_p(cons)
                st.caption(f"{len(dfv):,} filas · una fila por producto y lote, ya sumado entre todas las áreas.")
                vista_df = dfv.copy()
                if pd.api.types.is_datetime64_any_dtype(vista_df['F. CADUCIDAD']):
                    vista_df['F. CADUCIDAD'] = vista_df['F. CADUCIDAD'].dt.strftime('%d/%m/%Y')
                st.dataframe(vista_df, use_container_width=True, hide_index=True,
                             column_config={'VALOR TOTAL $': st.column_config.NumberColumn(format="$ %.2f")})
            elif vista_pressup == "📦 Por Lote y Área":
                dfv = _filtrar_p(Rp['por_area_lote'])
                st.caption(f"{len(dfv):,} filas · una columna por área, por producto y lote (igual al formato de Stock Unificado).")
                vista_df = dfv.copy()
                if pd.api.types.is_datetime64_any_dtype(vista_df['F. CADUCIDAD']):
                    vista_df['F. CADUCIDAD'] = vista_df['F. CADUCIDAD'].dt.strftime('%d/%m/%Y')
                st.dataframe(vista_df, use_container_width=True, hide_index=True)
            else:
                dfv = _filtrar_p(Rp['por_producto'])
                st.caption(f"{len(dfv):,} filas · todos los lotes sumados por producto, con una columna por área y el total.")
                st.dataframe(dfv, use_container_width=True, hide_index=True)

# 5. NORMATIVA FEFO
elif selected_tab == "🛡️ Normativa FEFO":
    st.markdown("""
    <div class="hospital-header">
        <h1>🛡️ Repositorio Normativo y Legal - Gestión FEFO & Bodega MSP</h1>
        <p>Acceso Directo a los Documentos Oficiales en PDF Publicados para Contratación, BPADT, Canjes y Red Pública RPIS</p>
    </div>
    """, unsafe_allow_html=True)

    # BLOQUE 1: CONTRATACIÓN PÚBLICA
    with st.container(border=True):
        st.markdown("### ⚖️ 1. Ley Orgánica del Sistema Nacional de Contratación Pública (LOSNCP)")
        st.markdown("""
        * **Reglamento General de la LOSNCP:** Documento oficial publicado por el SERCOP con las reglas de contratación pública, ejecución contractual y recepción de bienes.
        """, unsafe_allow_html=True)
        
        st.link_button(
            "📄 Abrir PDF Oficial: Reglamento General de la LOSNCP (SERCOP)", 
            "https://portal.compraspublicas.gob.ec/sercop/wp-content/uploads/2026/03/RGLOSNCP.pdf",
            use_container_width=True
        )

    st.markdown("<br>", unsafe_allow_html=True)

    # BLOQUE 2: ALMACENAMIENTO, DISTRIBUCIÓN Y TRANSPORTE (BPADT)
    with st.container(border=True):
        st.markdown("### 📦 2. Buenas Prácticas de Almacenamiento, Distribución y Transporte (BPADT)")
        st.markdown("""
        * **Reglamento de BPADT (Acuerdo 4872 - ARCSA):** Normativa oficial completa dictada por la ARCSA para la conservación, almacenamiento y rotación FEFO en establecimientos farmacéuticos.
        """, unsafe_allow_html=True)
        
        st.link_button(
            "📄 Abrir PDF Oficial: Reglamento de BPADT para Establecimientos Farmacéuticos (ARCSA)", 
            "https://www.controlsanitario.gob.ec/wp-content/uploads/downloads/2014/09/A-4872-Reglamento-de-BPADT-para-Establecimientos-Farmac%C3%A9uticos.pdf",
            use_container_width=True
        )

    st.markdown("<br>", unsafe_allow_html=True)

    # BLOQUE 3: REGLAMENTO DE CANJES DE MEDICAMENTOS
    with st.container(border=True):
        st.markdown("### 🔄 3. Reglamento de Canjes de Medicamentos (Acuerdo Ministerial No. 00015-2019)")
        st.markdown("""
        * **Acuerdo Ministerial No. 00015-2019:** Documento oficial emitido por el Ministerio de Salud Pública regulando los plazos y procedimientos formales para el canje de medicamentos próximos a caducar.
        """, unsafe_allow_html=True)
        
        st.link_button(
            "📄 Abrir PDF Oficial: Reglamento de Canjes (Acuerdo Ministerial 00015-2019 MSP)", 
            "https://www.salud.gob.ec/wp-content/uploads/2026/03/AC-00015-2019-AGOSTO-16_Reglamento-de-canje_compressed.pdf",
            use_container_width=True
        )

    st.markdown("<br>", unsafe_allow_html=True)

    # BLOQUE 4: DISTRIBUCIÓN Y RECEPCIÓN EN LA RED PÚBLICA (RPIS)
    with st.container(border=True):
        st.markdown("### 🏥 4. Manual de Recepción, Almacenamiento, Distribución y Transporte (Acuerdo 00050-2022)")
        st.markdown("""
        * **Manual Técnico Unificado (3er Suplemento R.O. 29):** Manual sustitutivo oficial del MSP para la recepción, almacenamiento, distribución y transporte en las entidades del Sistema Nacional de Salud.
        """, unsafe_allow_html=True)
        
        st.link_button(
            "📄 Abrir PDF Oficial: Manual de Recepción, Almacenamiento, Distribución y Transporte (MSP)", 
            "https://www.salud.gob.ec/wp-content/uploads/2022/03/Manual-recep-almacenam-distribuc-y-transp.3er.-supl.-R.O.-29-25-03-2022.-publicacion-web.pdf",
            use_container_width=True
        )
