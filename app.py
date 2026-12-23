import os
import re
import io
import smtplib
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import json
import base64
import unicodedata
import requests
import streamlit as st
import streamlit.components.v1 as components
import pandas as pd
import plotly.express as px
import gspread
from google.oauth2.service_account import Credentials
from google.auth.transport.requests import AuthorizedSession
from PIL import Image, ImageOps
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

st.set_page_config(page_title="Control AIF AMB", layout="wide")

# ==========================================
# IDs DE GOOGLE SHEETS / DRIVE
# ==========================================
ID_PACO = "1nzGuTC4c00bfwiCgTL3BCFM7O2MBTBGEOhgJ7VzzuYE"                        # <--- ID PACO AQUÍ
ID_EXTINTORES = "1dvGof6Q2ftsnqvJ3X04U8D4MZTbox8j4E2T6xJcPBTw"            # <--- ID EXTINTORES AQUÍ
ID_MULTAS = "1A3osOqlI6w05vYLeos4WiEL7hJkYqJW-EjIhzVuxzZg"                    # <--- ID MULTAS AQUÍ
ID_CORRESPONDENCIA = "17ql7AXNTGxXkzyv7GaFHPNDQiJ57SMBX"  # <--- ID CORRESPONDENCIA AQUÍ
ID_RESUMEN_AMB = "10vBXajbTph0M9IDJhbd32-0hRCE12gzWH1QSjFEA26M"          # <--- ID RESUMEN AMB AQUÍ
ID_CALIDAD_SERVICIO = "1e4hVAp2Jg3V2VVdKK7T9UtHYRepQ16gHmEQ5-RT-FOg"  # <--- ID CALIDAD DE SERVICIO AQUÍ

# ==========================================
# RUTAS, AUTENTICACIÓN CLOUD/LOCAL Y LOGOS
# ==========================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RUTA_CREDENCIALES = os.path.join(BASE_DIR, "credenciales.json")
RUTA_LOGO_DASHBOARD = os.path.join(BASE_DIR, "Logo Creaxxion.png")   # <--- Logo exclusivo del Dashboard
RUTA_LOGO_ENCABEZADO = os.path.join(BASE_DIR, "logo_encabezado.png")  # <--- Logo exclusivo de reportes Word
RUTA_PIE_PAGINA = os.path.join(BASE_DIR, "pie_pagina.png")
RUTA_UMBRALES_SIC = os.path.join(BASE_DIR, "umbrales_sic.json")
FUENTE_TIPO = "Arial Narrow"

def _obtener_cliente_gspread():
    if "gcp_service_account" in st.secrets:
        return gspread.service_account_from_dict(dict(st.secrets["gcp_service_account"]))
    return gspread.service_account(filename=RUTA_CREDENCIALES)

def _obtener_credenciales_drive():
    scopes = ["https://www.googleapis.com/auth/drive.readonly"]
    if "gcp_service_account" in st.secrets:
        return Credentials.from_service_account_info(dict(st.secrets["gcp_service_account"]), scopes=scopes)
    return Credentials.from_service_account_file(RUTA_CREDENCIALES, scopes=scopes)

def aplicar_estilos_y_logo(ruta_imagen, ancho_px=160):
    img_html = ""
    if os.path.exists(ruta_imagen):
        with open(ruta_imagen, "rb") as f:
            img_b64 = base64.b64encode(f.read()).decode()
        img_html = f'<img src="data:image/png;base64,{img_b64}" class="logo-fijo-amb">'

    st.markdown(
        f"""
        <style>
            .logo-fijo-amb {{
                position: absolute;
                top: 1.5cm;
                right: 1.5cm;
                width: {ancho_px}px;
                z-index: 9999;
            }}
            /* Ajuste responsivo para pantallas móviles */
            @media (max-width: 768px) {{
                .logo-fijo-amb {{
                    position: relative;
                    top: 0;
                    right: 0;
                    display: block;
                    margin-left: auto;
                    margin-bottom: 8px;
                    width: 115px;
                }}
                div[role="radiogroup"] {{
                    flex-wrap: wrap !important;
                    gap: 6px !important;
                }}
                [data-testid="stMetricValue"] {{
                    font-size: 1.45rem !important;
                }}
            }}
        </style>
        {img_html}
        """,
        unsafe_allow_html=True
    )

aplicar_estilos_y_logo(RUTA_LOGO_DASHBOARD, ancho_px=160)

st.title("✈️ Control AIF AMB")

if st.button("🔄 Actualizar Datos Ahora"):
    st.cache_data.clear()

# ==========================================
# MOTOR UNIFICADO DE REPORTES WORD (FORMATO TIPO AMB)
# ==========================================
def _aplicar_fuente(run, negrita=False, tamano=None, color=(0, 0, 0)):
    run.font.name = FUENTE_TIPO
    run.bold = negrita
    if tamano:
        run.font.size = Pt(tamano)
    run.font.color.rgb = RGBColor(*color)

def _sombrear_celda(celda, hex_color="D9D9D9"):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    celda._tc.get_or_add_tcPr().append(shading)

def _crear_documento_base(titulo_texto):
    doc = Document()

    for section in doc.sections:
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.17)
        section.right_margin = Cm(3.17)
        section.header_distance = Cm(1.27)
        section.footer_distance = Cm(1.27)

        if os.path.exists(RUTA_LOGO_ENCABEZADO):
            p_header = section.header.paragraphs[0]
            p_header.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p_header.add_run().add_picture(RUTA_LOGO_ENCABEZADO, width=Cm(2.5))

        if os.path.exists(RUTA_PIE_PAGINA):
            p_footer = section.footer.paragraphs[0]
            p_footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_footer.add_run().add_picture(RUTA_PIE_PAGINA, width=Cm(15.24))

    p_titulo = doc.add_paragraph(style='Title')
    p_titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_titulo = p_titulo.add_run(titulo_texto)
    _aplicar_fuente(r_titulo, negrita=True, tamano=26)
    return doc

def _agregar_titulo_seccion(doc, texto):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(6)
    r = p.add_run(texto)
    _aplicar_fuente(r, negrita=True, tamano=18)
    return p

def _agregar_tabla_antecedentes(doc, filas_datos):
    tabla = doc.add_table(rows=len(filas_datos), cols=2)
    tabla.style = 'Table Grid'
    tabla.autofit = False
    for i, (etiqueta, valor) in enumerate(filas_datos):
        c0 = tabla.cell(i, 0)
        c1 = tabla.cell(i, 1)
        c0.width = Cm(2.59)
        c1.width = Cm(7.62)
        _sombrear_celda(c0, "D9D9D9")
        _aplicar_fuente(c0.paragraphs[0].add_run(str(etiqueta)), negrita=False)
        _aplicar_fuente(c1.paragraphs[0].add_run(str(valor)), negrita=False)
    return tabla

def _normalizar_clave(txt):
    s = unicodedata.normalize("NFKD", str(txt)).encode("ascii", "ignore").decode("utf-8")
    return " ".join(s.lower().strip().split())

def _buscar_columna(columnas, patrones):
    """Busca la primera columna cuyo nombre normalizado contenga alguno de los patrones."""
    norm_map = [(_normalizar_clave(c), c) for c in columnas]
    for pat in patrones:
        pat_n = _normalizar_clave(pat)
        for c_norm, c_orig in norm_map:
            if pat_n in c_norm:
                return c_orig
    return None

def _obtener_valor_fila(fila, patrones, defecto=""):
    """Obtiene el valor de una fila (Series o dict) buscando por nombre tolerante a tildes/mayúsculas."""
    claves = list(fila.index) if hasattr(fila, "index") else list(fila.keys())
    col = _buscar_columna(claves, patrones)
    if col is not None:
        val = fila.get(col, defecto)
        if pd.notna(val) and str(val).strip() != "":
            return str(val).strip()
    return defecto

def _obtener_fotos_fila(fila, col_preferida=None):
    """Extrae los enlaces de evidencia fotográfica de una fila aunque varíe el nombre de la columna."""
    if col_preferida:
        val = fila.get(col_preferida, "")
        if pd.notna(val) and str(val).strip():
            return str(val).strip()

    claves = list(fila.index) if hasattr(fila, "index") else list(fila.keys())
    # 1. Buscar en columnas cuyo nombre sugiera fotografía / evidencia / respaldo
    for c in claves:
        c_n = _normalizar_clave(c)
        if any(k in c_n for k in ["foto", "evidencia", "respaldo", "imagen"]):
            val = fila.get(c, "")
            if pd.notna(val) and str(val).strip():
                return str(val).strip()

    # 2. Respaldo final: escanear cualquier celda de la fila que contenga enlaces de Google Drive
    for c in claves:
        val = fila.get(c, "")
        if pd.notna(val) and ("drive.google.com" in str(val) or "googleusercontent.com" in str(val)):
            return str(val).strip()

    return ""

def _extraer_primer_enlace(fotos_str):
    if pd.isna(fotos_str):
        return None
    s = str(fotos_str).strip()
    if not s:
        return None
    for parte in re.split(r"[,;\n]+", s):
        p = parte.strip()
        if p.startswith("http"):
            return p
    return None

def _insertar_evidencia_fotografica(celda_foto, fotos_raw):
    p_foto = celda_foto.paragraphs[0]
    _aplicar_fuente(p_foto.add_run("EVIDENCIA FOTOGRÁFICA\n"), negrita=True)

    fotos_str = str(fotos_raw).strip() if pd.notna(fotos_raw) else ""
    enlaces = [
        p.strip() for p in re.split(r"[,;\n]+", fotos_str)
        if p.strip() and ("drive.google.com" in p or "googleusercontent.com" in p or p.strip().startswith("http"))
    ]

    if enlaces:
        creds = _obtener_credenciales_drive()
        session = AuthorizedSession(creds)

        for i, link in enumerate(enlaces):
            if i > 0:
                p_foto = celda_foto.add_paragraph()
            try:
                match_id = re.search(r"(?:[?&]id=|/d/|/file/d/)([a-zA-Z0-9_-]{10,})", link)
                file_id = match_id.group(1) if match_id else None

                respuesta = None
                if file_id:
                    # 1. API Google Drive v3 con soporte para Unidades Compartidas
                    url_api = f"https://www.googleapis.com/drive/v3/files/{file_id}?alt=media&supportsAllDrives=True"
                    respuesta = session.get(url_api, timeout=20)

                    # 2. Respaldo: descarga directa pública
                    if respuesta.status_code != 200 or "text/html" in respuesta.headers.get("Content-Type", ""):
                        respuesta = requests.get(f"https://drive.google.com/uc?export=download&id={file_id}", timeout=20)

                    # 3. Respaldo: enlace directo de miniatura/imagen de Google
                    if respuesta.status_code != 200 or "text/html" in respuesta.headers.get("Content-Type", ""):
                        respuesta = requests.get(f"https://lh3.googleusercontent.com/d/{file_id}", timeout=20)
                else:
                    respuesta = requests.get(link, timeout=20)

                if respuesta is not None and respuesta.status_code == 200 and "text/html" not in respuesta.headers.get("Content-Type", ""):
                    img = Image.open(io.BytesIO(respuesta.content))
                    img = ImageOps.exif_transpose(img)
                    if img.mode in ("RGBA", "P", "LA"):
                        img = img.convert("RGB")
                    img_bytes = io.BytesIO()
                    img.save(img_bytes, format="JPEG", quality=85)
                    img_bytes.seek(0)

                    run_foto = p_foto.add_run()
                    run_foto.add_picture(img_bytes, width=Inches(2.8))
                else:
                    _aplicar_fuente(p_foto.add_run(f"\n(Sin permiso de acceso en Drive. Link: {link})"))
            except Exception as e:
                _aplicar_fuente(p_foto.add_run(f"\n(Error al procesar foto: {e})"))
    else:
        _aplicar_fuente(p_foto.add_run("\nSin registro fotográfico adjunto."))

def _agregar_bloque_campos(celda, bloques):
    p = celda.paragraphs[0]
    for idx_b, (titulo_b, campos) in enumerate(bloques):
        if idx_b > 0:
            p = celda.add_paragraph()
        _aplicar_fuente(p.add_run(f"{titulo_b}\n"), negrita=True)
        for etiqueta, valor in campos:
            _aplicar_fuente(p.add_run(f"{etiqueta}: "), negrita=True)
            _aplicar_fuente(p.add_run(f"{valor}\n"), negrita=False)

# ==========================================
# CARGA DE DATOS DESDE GOOGLE SHEETS / DRIVE
# ==========================================

# --- 1. FISCALIZACIÓN PACO ---
@st.cache_data(ttl=600)
def cargar_datos_amb():
    gc = _obtener_cliente_gspread()
    sh = gc.open_by_key(ID_PACO)
    worksheet = sh.worksheet("Respuestas de formulario 1")
    datos = worksheet.get_all_records()
    df = pd.DataFrame(datos)

    if df.empty:
        return df

    df.columns = df.columns.astype(str).str.strip()

    col_fecha = next((c for c in df.columns if c.lower() in ["fecha", "marca temporal"]), None)
    if col_fecha:
        fechas_limpias = df[col_fecha].astype(str).str.strip().str.split(" ").str[0]
        fechas_limpias = fechas_limpias.str.replace("/", "-")
        df["Fecha_Filtro"] = pd.to_datetime(fechas_limpias, dayfirst=True, errors="coerce")

    col_ot = next((c for c in df.columns if "numero de ot" in c.lower()), None)
    df["ID_Pantalla"] = [
        "FISC-" + str(i + 1).zfill(3) + " | OT: " + str(ot)
        for i, ot in enumerate(df[col_ot] if col_ot else [""] * len(df))
    ]

    col_cumple = next((c for c in df.columns if "cumple" in c.lower()), None)
    if col_cumple:
        df["Cumple_Limpio"] = df[col_cumple].astype(str).str.strip().str.upper()

    return df

# --- 2. EXTINTORES ---
@st.cache_data(ttl=600)
def cargar_datos_extintores():
    gc = _obtener_cliente_gspread()
    sh = gc.open_by_key(ID_EXTINTORES)
    worksheet = sh.worksheet("Respuestas de formulario 1")
    datos = worksheet.get_all_records()
    df = pd.DataFrame(datos)

    if df.empty:
        return df

    df.columns = df.columns.astype(str).str.strip()

    col_fecha = next((c for c in df.columns if c.lower() in ["fecha", "marca temporal"]), None)
    if col_fecha:
        fechas_limpias = df[col_fecha].astype(str).str.strip().str.split(" ").str[0]
        fechas_limpias = fechas_limpias.str.replace("/", "-")
        df["Fecha_Filtro"] = pd.to_datetime(fechas_limpias, dayfirst=True, errors="coerce")

    col_estado = next((c for c in df.columns if "estado del sistema" in c.lower()), None)
    if col_estado:
        df["Cumple_Limpio"] = df[col_estado].astype(str).str.strip().str.upper()

    df["ID_Pantalla"] = ["EXT-" + str(i + 1).zfill(3) for i in range(len(df))]

    return df

# --- 3. MULTAS AMB (LECTURA NUMÉRICA EXACTA) ---
@st.cache_data(ttl=600)
def cargar_datos_multas():
    gc = _obtener_cliente_gspread()
    sh = gc.open_by_key(ID_MULTAS)
    worksheet = sh.worksheet("Hoja 1")

    datos_crudos = worksheet.get_all_values()
    if not datos_crudos or len(datos_crudos) < 2:
        return pd.DataFrame()

    datos_puros = worksheet.get_all_values(value_render_option='UNFORMATTED_VALUE')

    encabezados_originales = datos_crudos[0]
    filas = datos_crudos[1:]
    filas_puras = datos_puros[1:]

    encabezados_limpios = []
    vistos = {}
    for enc in encabezados_originales:
        enc_str = str(enc).replace('\n', ' ').strip()
        enc_str = " ".join(enc_str.split())
        if enc_str in vistos:
            vistos[enc_str] += 1
            encabezados_limpios.append(f"{enc_str} {vistos[enc_str]}")
        else:
            vistos[enc_str] = 0
            encabezados_limpios.append(enc_str)

    df = pd.DataFrame(filas, columns=encabezados_limpios)

    col_fecha = next((c for c in df.columns if "FECHA" in c.upper()), None)
    if col_fecha:
        df["Fecha_Real"] = pd.to_datetime(df[col_fecha].replace('', pd.NaT), dayfirst=True, errors="coerce")
        df["Mes_Año"] = df["Fecha_Real"].dt.strftime("%Y-%m")

    col_estado = next((c for c in df.columns if c.upper().strip() == "ESTADO"), None)
    if col_estado:
        df["Estado_Limpio"] = df[col_estado].astype(str).str.strip().str.upper()
        df["Estado_Limpio"] = df["Estado_Limpio"].replace(["", "NAN", "NONE"], "SIN ESTADO")
    else:
        df["Estado_Limpio"] = "SIN ESTADO"

    col_rec_sn = next(
        (c for c in df.columns if "RECLAMACIÓN S/N" in c.upper() or "RECLAMACION S/N" in c.upper()),
        None
    )
    if col_rec_sn:
        df["Tiene_Reclamacion"] = df[col_rec_sn].astype(str).str.strip().str.upper().isin(["S", "SI", "SÍ"])
    else:
        df["Tiene_Reclamacion"] = False

    idx_monto = next((i for i, c in enumerate(encabezados_limpios) if "TOTAL UTM" in c.upper()), None)
    if idx_monto is not None:
        montos = []
        for fila_p in filas_puras:
            val = fila_p[idx_monto] if idx_monto < len(fila_p) else 0.0
            if isinstance(val, (int, float)):
                montos.append(float(val))
            else:
                v = str(val).strip().upper().replace('UTM', '').replace('$', '').replace(' ', '')
                if not v or v in ['NAN', 'NONE', '-', 'N/A']:
                    montos.append(0.0)
                else:
                    if '.' in v and ',' in v:
                        v = v.replace('.', '').replace(',', '.') if v.rfind(',') > v.rfind('.') else v.replace(',', '')
                    elif ',' in v:
                        partes = v.split(',')
                        v = v.replace(',', '') if (len(partes[-1]) == 3 and all(p.isdigit() for p in partes)) else v.replace(',', '.')
                    elif '.' in v:
                        partes = v.split('.')
                        if len(partes[-1]) == 3 and all(p.isdigit() for p in partes):
                            v = v.replace('.', '')
                    try:
                        montos.append(float(v))
                    except Exception:
                        montos.append(0.0)
        df["Monto_Numerico"] = montos
    else:
        df["Monto_Numerico"] = 0.0

    # --- COLUMNAS DE NOTIFICACIÓN DE MULTA (PARA ALERTAS DE 20 Y 30 DÍAS) ---
    idx_ord_notif = next(
        (
            i for i, c in enumerate(encabezados_limpios)
            if "NOTIFICA" in c.upper() and "MULTA" in c.upper()
        ),
        None
    )
    idx_fecha_notif = None
    if idx_ord_notif is not None:
        # Priorizar la columna FECHA ORD/LOD inmediatamente adyacente a ORD/LOD NOTIFICA MULTA
        for offset in (1, 2, -1):
            cand = idx_ord_notif + offset
            if 0 <= cand < len(encabezados_limpios):
                c_up = encabezados_limpios[cand].upper()
                if "FECHA" in c_up and ("ORD" in c_up or "LOD" in c_up):
                    idx_fecha_notif = cand
                    break
        if idx_fecha_notif is None and (idx_ord_notif + 1) < len(encabezados_limpios):
            if "FECHA" in encabezados_limpios[idx_ord_notif + 1].upper():
                idx_fecha_notif = idx_ord_notif + 1

    if idx_fecha_notif is None:
        idx_fecha_notif = next(
            (i for i, c in enumerate(encabezados_limpios) if "FECHA" in c.upper() and ("ORD" in c.upper() or "LOD" in c.upper())),
            None
        )

    if idx_ord_notif is not None:
        df["Ord_Notif_Multa"] = df[encabezados_limpios[idx_ord_notif]].astype(str).str.strip()
    else:
        df["Ord_Notif_Multa"] = ""

    if idx_fecha_notif is not None:
        fechas_notif = []
        col_fn_txt = encabezados_limpios[idx_fecha_notif]
        for idx_f, fila_p in enumerate(filas_puras):
            val_p = fila_p[idx_fecha_notif] if idx_fecha_notif < len(fila_p) else ""
            val_t = str(df.at[idx_f, col_fn_txt]).strip()
            dt_res = pd.NaT
            if isinstance(val_p, (int, float)) and 30000 <= float(val_p) <= 80000:
                dt_res = pd.to_datetime(float(val_p), unit="D", origin="1899-12-30", errors="coerce")
            elif val_t and val_t.upper() not in ["NAN", "NONE", "-", "N/A"]:
                dt_res = pd.to_datetime(val_t.split(" ")[0].replace("/", "-"), dayfirst=True, errors="coerce")
            fechas_notif.append(dt_res)
        df["Fecha_Notif_Real"] = pd.to_datetime(fechas_notif, errors="coerce")
    else:
        df["Fecha_Notif_Real"] = pd.NaT

    return df

def _construir_tabla_alertas_multas(df_multas, hoy_date=None):
    """
    Calcula las 3 alertas contractuales en función de la fecha de notificación (ORD/LOD NOTIFICA MULTA / FECHA ORD/LOD):
      - 1ª Alerta (Reitero 20 días): 3 días y 2 días antes del día 20 (días 17 y 18 desde notificación).
      - 2ª Alerta (Pre-Pago 30 días): 1 día antes del día 30 (día 29 desde notificación).
      - 3ª Alerta (Cumplimiento Pago 30 días): día 30 desde notificación.
    """
    if df_multas.empty or "Fecha_Notif_Real" not in df_multas.columns:
        return pd.DataFrame()

    if hoy_date is None:
        hoy_date = pd.Timestamp.now(tz="America/Santiago").date()

    # Excluir multas ya pagadas, suspendidas, desistidas o anuladas
    estados_excluir = "PAGAD|SUSPEND|DESIST|ANULAD|SIN EFECTO"
    mask_pendiente = ~df_multas["Estado_Limpio"].astype(str).str.contains(estados_excluir, na=False)
    mask_fecha_ok = df_multas["Fecha_Notif_Real"].notna()
    mask_ord_ok = ~df_multas["Ord_Notif_Multa"].astype(str).str.strip().str.upper().isin(["", "-", "N/A", "NAN", "NONE"])

    df_pend = df_multas[mask_pendiente & mask_fecha_ok & mask_ord_ok].copy()
    if df_pend.empty:
        return pd.DataFrame()

    col_res = next(
        (c for c in df_multas.columns if ("RESOL" in c.upper() or "RES." in c.upper()) and "FECHA" not in c.upper()),
        None
    )
    col_mat = next(
        (c for c in df_multas.columns if any(k in c.upper() for k in ["MATERIA", "CAUSAL", "INFRACC", "MOTIVO", "DESCRIP"])),
        None
    )

    filas_alerta = []
    for _, row in df_pend.iterrows():
        f_notif = row["Fecha_Notif_Real"].date()
        f_reitero_20 = f_notif + pd.Timedelta(days=20)
        f_pago_30 = f_notif + pd.Timedelta(days=30)

        dias_transc = (hoy_date - f_notif).days
        dias_para_20 = (f_reitero_20 - hoy_date).days
        dias_para_30 = (f_pago_30 - hoy_date).days

        if dias_para_20 == 3:
            cod_alerta = "ALERTA_1_3D"
            tipo_alerta = "🟡 1ª Alerta: Reitero 20 días (Faltan 3 días)"
            prioridad = 2
            disparar_hoy = True
        elif dias_para_20 == 2:
            cod_alerta = "ALERTA_1_2D"
            tipo_alerta = "🟠 1ª Alerta: Reitero 20 días (Faltan 2 días)"
            prioridad = 2
            disparar_hoy = True
        elif dias_para_30 == 1:
            cod_alerta = "ALERTA_2_1D"
            tipo_alerta = "🔴 2ª Alerta: 1 día antes Fecha de Pago (30 días)"
            prioridad = 1
            disparar_hoy = True
        elif dias_para_30 == 0:
            cod_alerta = "ALERTA_3_HOY"
            tipo_alerta = "🚨 3ª Alerta: Cumplimiento Fecha de Pago SC (Día 30)"
            prioridad = 0
            disparar_hoy = True
        elif dias_para_30 < 0:
            cod_alerta = "VENCIDA"
            tipo_alerta = f"⛔ Plazo Pago Vencido ({abs(dias_para_30)} días de atraso)"
            prioridad = 3
            disparar_hoy = False
        else:
            cod_alerta = "EN_PLAZO"
            tipo_alerta = f"⏳ En Plazo (Faltan {dias_para_30}d para pago)"
            prioridad = 4
            disparar_hoy = False

        filas_alerta.append({
            "_prioridad": prioridad,
            "_cod_alerta": cod_alerta,
            "_disparar_hoy": disparar_hoy,
            "Alerta": tipo_alerta,
            "ORD/LOD Notifica Multa": row.get("Ord_Notif_Multa", ""),
            "Fecha Notificación": f_notif.strftime("%d/%m/%Y"),
            "Venc. Reitero (20d)": f_reitero_20.strftime("%d/%m/%Y"),
            "Fecha Pago (30d)": f_pago_30.strftime("%d/%m/%Y"),
            "Días Transc.": dias_transc,
            "Días p/ Pago": dias_para_30,
            "Resolución": str(row.get(col_res, "")).strip() if col_res else "",
            "Materia / Causal": str(row.get(col_mat, "")).strip()[:120] if col_mat else "",
            "Total UTM": round(float(row.get("Monto_Numerico", 0.0)), 2),
            "Estado": row.get("Estado_Limpio", ""),
        })

    df_al = pd.DataFrame(filas_alerta)
    return df_al.sort_values(["_prioridad", "Días p/ Pago", "Fecha Notificación"]).reset_index(drop=True)

def _construir_html_correo_multas(df_alertas_envio, fecha_str):
    filas_html = ""
    for _, r in df_alertas_envio.iterrows():
        cod = r["_cod_alerta"]
        bg = "#FEE2E2" if cod in ("ALERTA_3_HOY", "VENCIDA") else ("#FFEDD5" if cod in ("ALERTA_2_1D", "ALERTA_1_2D") else "#FEF9C3")
        filas_html += f"""
        <tr style="background-color: {bg};">
            <td style="padding:8px; border:1px solid #CBD5E1; font-weight:bold;">{r['Alerta']}</td>
            <td style="padding:8px; border:1px solid #CBD5E1;">{r['ORD/LOD Notifica Multa']}</td>
            <td style="padding:8px; border:1px solid #CBD5E1; text-align:center;">{r['Fecha Notificación']}</td>
            <td style="padding:8px; border:1px solid #CBD5E1; text-align:center;">{r['Venc. Reitero (20d)']}</td>
            <td style="padding:8px; border:1px solid #CBD5E1; text-align:center;">{r['Fecha Pago (30d)']}</td>
            <td style="padding:8px; border:1px solid #CBD5E1; text-align:right;">{r['Total UTM']:,.2f} UTM</td>
            <td style="padding:8px; border:1px solid #CBD5E1;">{r['Resolución']}</td>
            <td style="padding:8px; border:1px solid #CBD5E1;">{r['Estado']}</td>
        </tr>
        """

    return f"""
    <html>
    <body style="font-family: Arial, sans-serif; color: #1E293B;">
        <h2 style="color: #0F172A;">🔔 Alertas de Control de Plazos de Multas — Aeropuerto AMB ({fecha_str})</h2>
        <p>Estimado equipo,</p>
        <p>Se informa el detalle de multas notificadas con vencimientos de plazo activos al día de hoy (<strong>{len(df_alertas_envio)} registros</strong>):</p>
        <table style="border-collapse: collapse; width: 100%; font-size: 13px;">
            <thead>
                <tr style="background-color: #1E293B; color: #FFFFFF;">
                    <th style="padding:8px; border:1px solid #CBD5E1;">Tipo de Alerta</th>
                    <th style="padding:8px; border:1px solid #CBD5E1;">ORD/LOD Notifica</th>
                    <th style="padding:8px; border:1px solid #CBD5E1;">Fecha Notif.</th>
                    <th style="padding:8px; border:1px solid #CBD5E1;">Reitero (20d)</th>
                    <th style="padding:8px; border:1px solid #CBD5E1;">Fecha Pago (30d)</th>
                    <th style="padding:8px; border:1px solid #CBD5E1;">Monto</th>
                    <th style="padding:8px; border:1px solid #CBD5E1;">Resolución</th>
                    <th style="padding:8px; border:1px solid #CBD5E1;">Estado</th>
                </tr>
            </thead>
            <tbody>
                {filas_html}
            </tbody>
        </table>
        <p style="margin-top: 14px; font-size: 12px; color: #64748B;">
            Reglas aplicadas desde <em>FECHA ORD/LOD (Notifica Multa)</em>:<br>
            • 1ª Alerta (Reitero 20 días): aviso 3 y 2 días antes (días 17 y 18).<br>
            • 2ª Alerta (Pre-Pago 30 días): aviso 1 día antes (día 29).<br>
            • 3ª Alerta (Fecha de Pago SC): aviso el día 30 de cumplimiento del plazo.<br>
            Generado desde Panel Control AIF AMB.
        </p>
    </body>
    </html>
    """

def enviar_correo_alertas_multas(destinatarios_lista, asunto, cuerpo_html):
    """Envía el correo de alertas usando credenciales SMTP configuradas en st.secrets['email_alerts']."""
    if "email_alerts" not in st.secrets:
        raise ValueError(
            "No se encontró la sección [email_alerts] en st.secrets. "
            "Configura smtp_server, smtp_port, remitente y password en Streamlit Cloud Secrets."
        )
    cfg = st.secrets["email_alerts"]
    smtp_server = str(cfg.get("smtp_server", "smtp.gmail.com")).strip()
    smtp_port = int(cfg.get("smtp_port", 587))
    remitente = str(cfg["remitente"]).strip()
    password = str(cfg["password"]).strip()

    msg = MIMEMultipart("alternative")
    msg["Subject"] = asunto
    msg["From"] = remitente
    msg["To"] = ", ".join(destinatarios_lista)
    msg.attach(MIMEText(cuerpo_html, "html", "utf-8"))

    with smtplib.SMTP(smtp_server, smtp_port, timeout=20) as server:
        server.starttls()
        server.login(remitente, password)
        server.sendmail(remitente, destinatarios_lista, msg.as_string())

# --- 4. CONTROL CORRESPONDENCIA (LECTURA DIRECTA DE .XLSX DESDE GOOGLE DRIVE) ---
@st.cache_data(ttl=600)
def cargar_datos_correspondencia():
    creds = _obtener_credenciales_drive()
    session = AuthorizedSession(creds)

    url = f"https://www.googleapis.com/drive/v3/files/{ID_CORRESPONDENCIA}?alt=media"
    resp = session.get(url, timeout=20)
    resp.raise_for_status()

    df = pd.read_excel(io.BytesIO(resp.content), sheet_name=0, dtype=str).fillna("")
    if df.empty:
        return df

    df.columns = [" ".join(str(c).replace('\n', ' ').strip().split()) for c in df.columns]

    df = df.loc[:, ~df.columns.str.upper().str.startswith("UNNAMED")].copy()
    df = df[df.apply(lambda row: any(str(v).strip() != "" for v in row), axis=1)].copy()

    if "FECHA" in df.columns:
        fechas_limpias = df["FECHA"].astype(str).str.strip().str.split(" ").str[0]
        df["Fecha_Real"] = pd.to_datetime(fechas_limpias.replace('', pd.NaT), dayfirst=True, errors="coerce")
        df["Mes_Año"] = df["Fecha_Real"].dt.strftime("%Y-%m")

        iso = df["Fecha_Real"].dt.isocalendar()
        inicio_sem = df["Fecha_Real"] - pd.to_timedelta(df["Fecha_Real"].dt.weekday, unit="D")
        fin_sem = inicio_sem + pd.Timedelta(days=6)
        df["Semana"] = (
            iso["year"].astype("Int64").astype(str) + "-S" + iso["week"].astype("Int64").astype(str).str.zfill(2)
            + " (" + inicio_sem.dt.strftime("%d/%m") + " al " + fin_sem.dt.strftime("%d/%m") + ")"
        )
        df.loc[df["Fecha_Real"].isna(), "Semana"] = pd.NA

    col_ord = next((c for c in df.columns if "ORDINARIO" in c.upper() and "FECHA" not in c.upper()), None)
    if col_ord:
        df["Estado_Corr"] = df[col_ord].apply(
            lambda x: "CON ORDINARIO" if str(x).strip() not in ["", "-", "N/A", "NAN", "NONE"] else "PENDIENTE"
        )
    else:
        df["Estado_Corr"] = "SIN ESTADO"

    return df

# --- 5. RESUMEN AMB (PASAJEROS, MANO DE OBRA Y NIVELES DE SERVICIO SIC-NS) ---
def _limpiar_numero_pax(val, corregir_miles_sheet=False):
    if isinstance(val, (int, float)):
        num = float(val)
        if corregir_miles_sheet and not num.is_integer():
            return float(round(num * 1000))
        return num
    v = str(val).strip().replace(' ', '')
    if not v or v.upper() in ['NAN', 'NONE', '-', 'N/A']:
        return 0.0
    if '.' in v and ',' in v:
        v = v.replace('.', '').replace(',', '.') if v.rfind(',') > v.rfind('.') else v.replace(',', '')
    elif '.' in v:
        partes = v.split('.')
        if len(partes[-1]) == 3 and all(p.lstrip('-').isdigit() for p in partes):
            v = v.replace('.', '')
    elif ',' in v:
        partes = v.split(',')
        v = v.replace(',', '') if (len(partes[-1]) == 3 and all(p.lstrip('-').isdigit() for p in partes)) else v.replace(',', '.')
    try:
        num = float(v)
        if corregir_miles_sheet and not num.is_integer():
            return float(round(num * 1000))
        return num
    except Exception:
        return 0.0

def _formatear_mes_anio_pax(val):
    meses_es = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
    if isinstance(val, pd.Timestamp):
        return f"{meses_es[val.month - 1]} {val.year}"
    s = str(val).strip()
    try:
        num = float(s)
        if 30000 <= num <= 80000:
            fecha = pd.to_datetime(num, unit="D", origin="1899-12-30")
            return f"{meses_es[fecha.month - 1]} {fecha.year}"
    except Exception:
        pass
    return s

def _mes_a_numero(mes_val):
    s = str(mes_val).strip().upper()
    if s.isdigit():
        return int(s)
    mapa_meses = {
        "ENE": 1, "ENERO": 1,
        "FEB": 2, "FEBRERO": 2,
        "MAR": 3, "MARZO": 3,
        "ABR": 4, "ABRIL": 4,
        "MAY": 5, "MAYO": 5,
        "JUN": 6, "JUNIO": 6,
        "JUL": 7, "JULIO": 7,
        "AGO": 8, "AGOSTO": 8,
        "SEP": 9, "SEPT": 9, "SEPTIEMBRE": 9,
        "OCT": 10, "OCTUBRE": 10,
        "NOV": 11, "NOVIEMBRE": 11,
        "DIC": 12, "DICIEMBRE": 12,
    }
    return mapa_meses.get(s, mapa_meses.get(s[:3], 0))

@st.cache_data(ttl=600)
def _leer_hoja_resumen_amb(nombre_hoja, usar_valores_formateados=False):
    try:
        gc = _obtener_cliente_gspread()
        sh = gc.open_by_key(ID_RESUMEN_AMB)
        worksheet = sh.worksheet(nombre_hoja)
        datos_crudos = worksheet.get_all_values()
        if not datos_crudos or len(datos_crudos) < 2:
            return pd.DataFrame()
        if usar_valores_formateados:
            return pd.DataFrame(datos_crudos[1:], columns=datos_crudos[0])
        datos_puros = worksheet.get_all_values(value_render_option='UNFORMATTED_VALUE')
        return pd.DataFrame(datos_puros[1:], columns=datos_crudos[0])
    except gspread.exceptions.APIError as e:
        if "400" in str(e):
            creds = _obtener_credenciales_drive()
            session = AuthorizedSession(creds)
            url = f"https://www.googleapis.com/drive/v3/files/{ID_RESUMEN_AMB}?alt=media"
            resp = session.get(url, timeout=20)
            resp.raise_for_status()
            return pd.read_excel(io.BytesIO(resp.content), sheet_name=nombre_hoja)
        raise e

@st.cache_data(ttl=600)
def cargar_datos_resumen_pax(nombre_hoja="PASAJEROS EMBARCADOS DGAC"):
    df = _leer_hoja_resumen_amb(nombre_hoja)
    if df.empty:
        return df

    encabezados_limpios = []
    reg_count = 0
    vistos = {}
    for enc in df.columns:
        enc_str = " ".join(str(enc).replace('\n', ' ').strip().split())
        if "REGULARIZACIONES" in enc_str.upper():
            reg_count += 1
            enc_final = "Regularizaciones Dom. (Pax)" if reg_count == 1 else "Regularizaciones Int. (Pax)"
        elif enc_str in vistos:
            vistos[enc_str] += 1
            enc_final = f"{enc_str} {vistos[enc_str]}"
        else:
            vistos[enc_str] = 0
            enc_final = enc_str
        encabezados_limpios.append(enc_final)

    df.columns = encabezados_limpios
    df = df.loc[:, ~df.columns.str.upper().str.startswith("UNNAMED")].copy()
    df = df[df.apply(lambda row: any(str(v).strip() not in ["", "nan", "None"] for v in row), axis=1)].reset_index(drop=True)

    col_mes = next((c for c in df.columns if "MES" in c.upper()), None)
    if col_mes:
        df[col_mes] = df[col_mes].apply(_formatear_mes_anio_pax)

    cols_texto = [
        c for c in df.columns
        if ("MES" in c.upper() or "CARTA" in c.upper() or "OFICIO" in c.upper())
        and "TOTAL" not in c.upper()
    ]
    for col in df.columns:
        if col in cols_texto:
            df[col] = df[col].fillna("").astype(str).str.strip()
        else:
            es_regularizacion = "REGULARIZACION" in col.upper()
            df[col] = df[col].apply(lambda x: _limpiar_numero_pax(x, corregir_miles_sheet=not es_regularizacion))

    if col_mes:
        df = df[~df[col_mes].str.upper().str.contains("TOTAL|ACUMULADO", na=False)].reset_index(drop=True)
        df["Año_Filtro"] = df[col_mes].astype(str).str.extract(r'(20\d{2})')[0].fillna("Sin Año")
        if (df["Año_Filtro"] != "Sin Año").any():
            df = df[df["Año_Filtro"] != "Sin Año"].reset_index(drop=True)
    else:
        df["Año_Filtro"] = "Sin Año"

    return df

@st.cache_data(ttl=600)
def cargar_datos_mano_obra(nombre_hoja="MANO DE OBRA"):
    df = _leer_hoja_resumen_amb(nombre_hoja)
    if df.empty:
        return df

    df.columns = [" ".join(str(c).replace('\n', ' ').strip().split()) for c in df.columns]
    df = df.loc[:, ~df.columns.str.upper().str.startswith("UNNAMED")].copy()
    df = df[df.apply(lambda row: any(str(v).strip() not in ["", "nan", "None"] for v in row), axis=1)].reset_index(drop=True)

    cols_mo = ["M.O CALIFICADA", "M.O SEMICALIFICADA", "M.O NO CALIFICADA"]
    for col_obj in cols_mo:
        col_real = next((c for c in df.columns if c.upper() == col_obj), None)
        df[col_obj] = df[col_real].apply(_limpiar_numero_pax) if col_real else 0.0

    df["TOTAL M.O"] = df["M.O CALIFICADA"] + df["M.O SEMICALIFICADA"] + df["M.O NO CALIFICADA"]

    col_ent = next((c for c in df.columns if c.upper() == "ENTIDAD"), None)
    df["ENTIDAD"] = df[col_ent].fillna("").astype(str).str.strip().replace("", "SIN ENTIDAD") if col_ent else "SIN ENTIDAD"

    col_anio = next((c for c in df.columns if c.upper() in ["AÑO", "ANO"]), None)
    df["AÑO"] = df[col_anio].fillna("").astype(str).str.replace(".0", "", regex=False).str.strip() if col_anio else "Sin Año"

    col_mes = next((c for c in df.columns if c.upper() == "MES"), None)
    df["MES"] = df[col_mes].fillna("").astype(str).str.strip() if col_mes else ""

    df["Mes_Num"] = df["MES"].apply(_mes_a_numero)
    df["Anio_Num"] = pd.to_numeric(df["AÑO"], errors="coerce").fillna(0).astype(int)
    df["Orden_Periodo"] = df["Anio_Num"] * 100 + df["Mes_Num"]
    df["Periodo"] = df["AÑO"] + "-" + df["Mes_Num"].astype(str).str.zfill(2) + " (" + df["MES"] + ")"

    return df.sort_values("Orden_Periodo").reset_index(drop=True)

ALIAS_RESPALDO_SIC = {
    "buses desembarque": ["desembarques remoto", "desembarque remoto", "desembarques", "desembarque"],
    "buses embarque": ["embarques remoto", "embarque remoto", "embarques", "embarque"],
    "transporte de equipaje": ["presencia de carros", "entrega de equipaje", "carros portaequipaje", "equipaje"],
    "equipos electromecanicos": [
        "sistemas electromecanicos", "electromecanicos", "disponibilidad servicios electromecanicos",
        "ascensores", "escaleras mecanicas", "monozonales",
        "puentes de embarque", "puertas automaticas", "veredas rodantes"
    ],
    "gids": ["gids"],
    "bids": ["bids"],
    "fids nacionales": ["fids nacionales", "fids nacional"],
    "fids internacionales": ["fids internacionales", "fids internacional"],
    "asistencia pmr": ["asistencia pmr", "pmr arr s/a", "pmr dep s/a", "pmr arr c/a", "pmr dep c/a", "pmr arr", "pmr dep", "pmr"],
    "condiciones ambientales humedad": ["humedad"],
    "condiciones ambientales luminosidad": ["luminosidad", "iluminacion"],
    "condiciones ambientales temperatura": ["temperatura"]
}

REGLA_NO_MULTABLE_DEFECTO = {
    "multable": False,
    "unidad": "%",
    "meta_verde": "u >= 95%",
    "tramos": [
        {"min": 95.0, "min_inc": True, "nivel": "VERDE", "utm": 0.0, "etiqueta": "u >= 95%"},
        {"max": 95.0, "max_inc": False, "nivel": "AMARILLO", "utm": 0.0, "etiqueta": "u < 95% (Alerta)"}
    ]
}

def _normalizar_texto_sic(txt):
    s = unicodedata.normalize("NFKD", str(txt)).encode("ascii", "ignore").decode("utf-8")
    s = s.replace("-", " ").replace("_", " ")
    return " ".join(s.lower().strip().split())

def _normalizar_encabezado_mes_sic(col):
    meses_full = [
        "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
        "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"
    ]
    if isinstance(col, pd.Timestamp):
        return f"{meses_full[col.month - 1]} {col.year}"
    s = " ".join(str(col).replace('\n', ' ').strip().split())
    try:
        dt = pd.to_datetime(s, format="%Y-%m-%d %H:%M:%S")
        return f"{meses_full[dt.month - 1]} {dt.year}"
    except Exception:
        return s

def _parsear_valor_numerico_sic(val):
    if pd.isna(val):
        return None
    s = str(val).strip().lower()
    if not s or s.upper() in ['NAN', 'NONE', '-', 'N/A', 'S/I', 'SIN INFORMACIÓN', 'SIN INFORMACION']:
        return None

    # Soporte para formato hora/minutos tipo HH:MM:SS o MM:SS (ej. 0:12:30 -> 12.5 min)
    if ":" in s and "%" not in s:
        partes_t = [p.strip() for p in s.split(":")]
        try:
            nums = [float(p.replace(",", ".")) for p in partes_t]
            if len(nums) == 3:
                return nums[0] * 60.0 + nums[1] + nums[2] / 60.0
            elif len(nums) == 2:
                return nums[0] + nums[1] / 60.0
        except Exception:
            pass

    for suf in ["%", "min", "mins", "minutos", "utm"]:
        s = s.replace(suf, "")
    s = s.strip().replace(' ', '')
    if not s:
        return None
    if '.' in s and ',' in s:
        s = s.replace('.', '').replace(',', '.') if s.rfind(',') > s.rfind('.') else s.replace(',', '')
    elif ',' in s:
        s = s.replace(',', '.')
    try:
        return float(s)
    except Exception:
        return None

def _cargar_umbrales_sic():
    ruta_real = RUTA_UMBRALES_SIC
    if not os.path.exists(ruta_real):
        for archivo in os.listdir(BASE_DIR):
            if archivo.lower() == "umbrales_sic.json":
                ruta_real = os.path.join(BASE_DIR, archivo)
                break
    if not os.path.exists(ruta_real):
        st.error(f"⚠️ No se encontró 'umbrales_sic.json' en el repositorio ({BASE_DIR}).")
        return {"DEFAULT": REGLA_NO_MULTABLE_DEFECTO}
    try:
        with open(ruta_real, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    except Exception as e:
        st.error(f"⚠️ Error de sintaxis en 'umbrales_sic.json': {e}")
        return {"DEFAULT": REGLA_NO_MULTABLE_DEFECTO}

def _evaluar_kpi_sic(grupo, indicador, valor_raw, umbrales_dict):
    val = _parsear_valor_numerico_sic(valor_raw)
    ind_norm = _normalizar_texto_sic(indicador)
    grp_norm = _normalizar_texto_sic(grupo)

    # Construir lista de patrones (más específicos/largos primero)
    patrones = []
    for k, regla_cfg in umbrales_dict.items():
        if k == "DEFAULT" or not isinstance(regla_cfg, dict):
            continue
        k_norm = _normalizar_texto_sic(k)
        patrones.append((k_norm, regla_cfg))
        for al in regla_cfg.get("alias", []):
            patrones.append((_normalizar_texto_sic(al), regla_cfg))
        for al_resp in ALIAS_RESPALDO_SIC.get(k_norm, []):
            patrones.append((_normalizar_texto_sic(al_resp), regla_cfg))

    patrones.sort(key=lambda x: len(x[0]), reverse=True)

    regla = None
    # 1. Priorizar coincidencia en INDICADOR
    for pat, regla_cfg in patrones:
        if pat and pat in ind_norm:
            regla = regla_cfg
            break

    # 2. Si no hubo match en INDICADOR, buscar en GRUPO
    if regla is None:
        for pat, regla_cfg in patrones:
            if pat and pat in grp_norm:
                regla = regla_cfg
                break

    # 3. Si no está en la lista multable, aplicar regla DEFAULT (No Multable, 95% Verde / <95% Alerta)
    if regla is None:
        regla = umbrales_dict.get("DEFAULT", REGLA_NO_MULTABLE_DEFECTO)

    es_multable = bool(regla.get("multable", False))
    tipo_txt = "⚖️ Multable" if es_multable else "ℹ️ No Multable"
    meta_verde = str(regla.get("meta_verde", "u >= 95%"))

    if val is None:
        return "⚪ Sin dato", "", meta_verde, 0.0, tipo_txt

    estilos = {
        "VERDE": ("🟢 Cumple", "background-color: rgba(16, 185, 129, 0.28); color: #34D399; font-weight: bold;"),
        "AMARILLO": ("🟡 Alerta", "background-color: rgba(245, 158, 11, 0.28); color: #FBBF24; font-weight: bold;"),
        "ROJO": ("🔴 Incumple", "background-color: rgba(239, 68, 68, 0.28); color: #F87171; font-weight: bold;")
    }

    for tramo in regla.get("tramos", []):
        cumple_min = True
        if "min" in tramo and tramo["min"] is not None:
            m_min = float(tramo["min"])
            cumple_min = (val >= m_min) if tramo.get("min_inc", True) else (val > m_min)

        cumple_max = True
        if "max" in tramo and tramo["max"] is not None:
            m_max = float(tramo["max"])
            cumple_max = (val <= m_max) if tramo.get("max_inc", True) else (val < m_max)

        if cumple_min and cumple_max:
            nivel = str(tramo.get("nivel", "VERDE")).upper()
            utm = float(tramo.get("utm", 0.0)) if es_multable else 0.0
            etq_tramo = str(tramo.get("etiqueta", meta_verde))
            estado_txt, css_txt = estilos.get(nivel, ("⚪ Sin dato", ""))
            return estado_txt, css_txt, etq_tramo, utm, tipo_txt

    return "⚪ Fuera de rango", "", meta_verde, 0.0, tipo_txt

@st.cache_data(ttl=600)
def cargar_datos_niveles_servicio(nombre_hoja="NIVELES DE SERVICIO"):
    try:
        gc = _obtener_cliente_gspread()
        sh = gc.open_by_key(ID_RESUMEN_AMB)
        worksheet = sh.worksheet(nombre_hoja)
        filas_raw = worksheet.get_all_values()
    except gspread.exceptions.APIError as e:
        if "400" in str(e):
            creds = _obtener_credenciales_drive()
            session = AuthorizedSession(creds)
            url = f"https://www.googleapis.com/drive/v3/files/{ID_RESUMEN_AMB}?alt=media"
            resp = session.get(url, timeout=20)
            resp.raise_for_status()
            df_xl = pd.read_excel(io.BytesIO(resp.content), sheet_name=nombre_hoja, header=None).fillna("")
            filas_raw = df_xl.values.tolist()
        else:
            raise e

    if not filas_raw or len(filas_raw) < 2:
        return pd.DataFrame(), []

    idx_header = None
    for i, fila in enumerate(filas_raw[:15]):
        fila_up = [str(c).strip().upper() for c in fila]
        if "GRUPO" in fila_up and "INDICADOR" in fila_up:
            idx_header = i
            break

    if idx_header is None:
        for i, fila in enumerate(filas_raw[:15]):
            fila_up = [str(c).strip().upper() for c in fila]
            if "INDICADOR" in fila_up:
                idx_header = i
                break

    if idx_header is None:
        return pd.DataFrame(), []

    fila_enc = [_normalizar_encabezado_mes_sic(c) for c in filas_raw[idx_header]]

    fila_anios = [""] * len(fila_enc)
    if idx_header > 0:
        anio_actual = ""
        for j, celda in enumerate(filas_raw[idx_header - 1]):
            val_a = str(celda).strip().replace(".0", "")
            if val_a.isdigit() and len(val_a) == 4:
                anio_actual = val_a
            fila_anios[j] = anio_actual

    encabezados_finales = []
    vistos = {}
    for j, col in enumerate(fila_enc):
        col_clean = col.strip()
        if not col_clean:
            col_clean = f"COL_{j}"
        if col_clean.upper() not in ["GRUPO", "INDICADOR"] and not any(y in col_clean for y in ["2023", "2024", "2025", "2026", "2027"]):
            if fila_anios[j]:
                col_clean = f"{col_clean.upper()} {fila_anios[j]}"

        if col_clean in vistos:
            vistos[col_clean] += 1
            col_clean = f"{col_clean}_{vistos[col_clean]}"
        else:
            vistos[col_clean] = 0
        encabezados_finales.append(col_clean)

    df = pd.DataFrame(filas_raw[idx_header + 1:], columns=encabezados_finales)
    df = df.loc[:, ~df.columns.str.upper().str.startswith("COL_")].copy()
    df = df.fillna("").astype(str).apply(lambda col: col.str.strip())
    df = df[df.apply(lambda row: any(v not in ["", "nan", "None"] for v in row), axis=1)].reset_index(drop=True)

    col_grupo = next((c for c in df.columns if c.upper() == "GRUPO"), None)
    col_ind = next((c for c in df.columns if c.upper() == "INDICADOR"), None)

    if col_grupo:
        df["GRUPO"] = df[col_grupo].replace("", pd.NA).ffill().fillna("SIN GRUPO")
    else:
        df["GRUPO"] = "SIN GRUPO"

    if col_ind and col_ind != "INDICADOR":
        df = df.rename(columns={col_ind: "INDICADOR"})

    if "INDICADOR" in df.columns:
        df = df[df["INDICADOR"] != ""].reset_index(drop=True)

    cols_fijas = {"GRUPO", "INDICADOR"}
    cols_meses = [c for c in df.columns if c not in cols_fijas]

    return df, cols_meses

# --- 6. FISCALIZACIÓN CALIDAD DE SERVICIO ---
TEMP_MIN_RSO = 19.0    # °C mínimo aceptable
TEMP_MAX_RSO = 24.0    # °C máximo aceptable
MAX_ESPERA_PMR = 15.0  # minutos máximos de espera PMR
MAX_DB_MUSICA = 65.0   # dB máximo música ambiental
MAX_DB_AVISOS = 80.0   # dB máximo avisos PAS

CATALOGO_SERVICIOS_CALIDAD = [
    "Aseo",
    "Señalización",
    "Conteo de Carros",
    "Transporte de equipajes",
    "Vigilancia",
    "CCTV",
    "Buses (frecuencia)",
    "Entretenimiento",
    "Medición WIFI",
    "Enchufes de Carga",
    "Asistencia PMR",
    "Estacionamiento",
    "Procesamiento Pasajeros / Equipaje",
    "Sala Cuna y Jardín Infantil",
    "Medición de Temperatura",
]

COL_CAL_MARCA = "Marca temporal"
COL_CAL_FECHA = "Fecha Fiscalización"
COL_CAL_FISCALIZADOR = "Fiscalizador"
COL_CAL_SECTOR = "Sector fiscalizado"
COL_CAL_ESPIGON = "Espigón"
COL_CAL_DETALLE = "Detalle recinto / equipamiento / servicio"
COL_CAL_TIPO = "Tipo de inspección/fiscalización"
COL_CAL_SERVICIO = "Seleccione el servicio a fiscalizar"
COL_CAL_FOTO = "Registro fotográfico de la observación"

COLS_EXCLUIR_EVAL_CALIDAD = {
    COL_CAL_MARCA, COL_CAL_FECHA, "Hora", COL_CAL_FISCALIZADOR, COL_CAL_SECTOR,
    COL_CAL_ESPIGON, COL_CAL_DETALLE, COL_CAL_TIPO, COL_CAL_SERVICIO,
    "CCTV - Tipo de Fiscalización",
    "Recorrido / Línea y Parada: Identificación del trayecto y paradero",
    "Hora paso Bus 1:", "Hora paso Bus 2:", "Subservicio:",
    "Datos de vuelo: Compañía, N° de vuelo, Puerta, Arribo/Salida.",
    "Hora programada", "Hora de solicitud",
    "Hora de llegada del pasajero al punto de encuentro",
    "Hora de inicio de atención", "Hora de término de atención",
    "Aerolínea: Nombre de la compañía.", "Tipo de puesto",
    "Equipo afectado y falla observada: Ej. balanza, cinta, lector, monitor.",
    "1era Medición", "2da Medición", "3era Medición", COL_CAL_FOTO,
}

def _to_num_calidad(val):
    if pd.isna(val):
        return None
    s = str(val).strip()
    if not s or s.upper() in ["NAN", "NONE", "-", "N/A"]:
        return None
    try:
        return float(s.replace(",", "."))
    except ValueError:
        return None

def _minutos_entre_calidad(hora_ini, hora_fin):
    if pd.isna(hora_ini) or pd.isna(hora_fin):
        return None
    s1, s2 = str(hora_ini).strip(), str(hora_fin).strip()
    if not s1 or not s2:
        return None
    try:
        t1 = pd.to_datetime(s1).time()
        t2 = pd.to_datetime(s2).time()
        m1 = t1.hour * 60 + t1.minute + t1.second / 60.0
        m2 = t2.hour * 60 + t2.minute + t2.second / 60.0
        diff = m2 - m1
        return diff + 1440.0 if diff < 0 else diff
    except Exception:
        return None

def _evaluar_fila_calidad(row, cols_chequeo):
    servicio = str(row.get(COL_CAL_SERVICIO, "")).strip()

    # 1. Evaluación cualitativa general (Cumple / No cumple)
    for col in cols_chequeo:
        val = row.get(col)
        if pd.notna(val):
            txt = str(val).strip().lower()
            if txt in {"no cumple", "incumple", "no", "deficiente"}:
                return True

    # 2. Conteo de Carros
    if servicio == "Conteo de Carros":
        disp = _to_num_calidad(row.get("Carros disponibles: Cantidad total observada en el punto."))
        defec = _to_num_calidad(row.get("Carros defectuosos: Cantidad con fallas (frenos, ruedas, estructura)."))
        if (disp is not None and disp == 0) or (defec is not None and defec > 0):
            return True

    # 3. Vigilancia (Dotación)
    if servicio == "Vigilancia":
        dot_ex = _to_num_calidad(row.get("Dotación exigida: N° de guardias según programa/RSO."))
        dot_ob = _to_num_calidad(row.get("Dotación observada: N° de guardias presentes en el puesto."))
        if dot_ex is not None and dot_ob is not None and dot_ob < dot_ex:
            return True

    # 4. Buses (frecuencia según rango horario RSO)
    if servicio == "Buses (frecuencia)":
        h1 = row.get("Hora paso Bus 1:")
        h2 = row.get("Hora paso Bus 2:")
        espera_bus = _minutos_entre_calidad(h1, h2)
        if espera_bus is not None:
            try:
                hora_h1 = pd.to_datetime(str(h1).strip()).hour
                limite = 10.0 if 5 <= hora_h1 < 23 else 45.0
                if espera_bus > limite:
                    return True
            except Exception:
                pass

    # 5. Entretenimiento (Decibeles RSO)
    if servicio == "Entretenimiento":
        db_mus = _to_num_calidad(row.get("(Música) Medición de música ambiental en dB (máx. 65 dB RSO)."))
        db_avi = _to_num_calidad(row.get("(Música) Medición de avisos en dB (máx. 80 dB RSO)."))
        if (db_mus is not None and db_mus > MAX_DB_MUSICA) or (db_avi is not None and db_avi > MAX_DB_AVISOS):
            return True

    # 6. Enchufes de Carga
    if servicio == "Enchufes de Carga":
        rev = _to_num_calidad(row.get("Cantidad de enchufes revisados: N° total testeado en el módulo/sector."))
        op = _to_num_calidad(row.get("Cantidad de enchufes operativos: N° que entrega carga efectiva."))
        if rev is not None and op is not None and op < rev:
            return True

    # 7. Asistencia PMR (Tiempo de espera)
    if servicio == "Asistencia PMR":
        espera_pmr = _minutos_entre_calidad(
            row.get("Hora de llegada del pasajero al punto de encuentro"),
            row.get("Hora de inicio de atención"),
        )
        if espera_pmr is not None and espera_pmr > MAX_ESPERA_PMR:
            return True

    # 8. Procesamiento Pasajeros / Equipaje
    if servicio.startswith("Procesamiento Pasajeros"):
        falla = _to_num_calidad(row.get("Puestos con falla técnica N°:"))
        if falla is not None and falla > 0:
            return True

    # 9. Medición de Temperatura (promedio de 3 mediciones)
    if servicio == "Medición de Temperatura":
        meds = [
            _to_num_calidad(row.get("1era Medición")),
            _to_num_calidad(row.get("2da Medición")),
            _to_num_calidad(row.get("3era Medición")),
        ]
        meds_ok = [m for m in meds if m is not None]
        if meds_ok:
            prom_temp = sum(meds_ok) / len(meds_ok)
            if prom_temp < TEMP_MIN_RSO or prom_temp > TEMP_MAX_RSO:
                return True

    return False

@st.cache_data(ttl=600)
def cargar_datos_calidad_servicio():
    if not ID_CALIDAD_SERVICIO or ID_CALIDAD_SERVICIO == "PEGAR_ID_GOOGLE_SHEET_CALIDAD_AQUI":
        return pd.DataFrame()

    gc = _obtener_cliente_gspread()
    sh = gc.open_by_key(ID_CALIDAD_SERVICIO)
    try:
        worksheet = sh.worksheet("Respuestas de formulario 1")
    except Exception:
        worksheet = sh.get_worksheet(0)

    datos_crudos = worksheet.get_all_values()
    if not datos_crudos or len(datos_crudos) < 2:
        return pd.DataFrame()

    encabezados_limpios = []
    vistos = {}
    for enc in datos_crudos[0]:
        enc_str = str(enc).strip()
        if enc_str in vistos:
            vistos[enc_str] += 1
            encabezados_limpios.append(f"{enc_str} ({vistos[enc_str]})")
        else:
            vistos[enc_str] = 0
            encabezados_limpios.append(enc_str)

    df = pd.DataFrame(datos_crudos[1:], columns=encabezados_limpios)
    df = df[df.apply(lambda row: any(str(v).strip() != "" for v in row), axis=1)].reset_index(drop=True)
    if df.empty:
        return df

    # Fecha: prioriza "Fecha Fiscalización" y respalda con "Marca temporal"
    f_manual = (
        pd.to_datetime(
            df[COL_CAL_FECHA].astype(str).str.strip().str.split(" ").str[0].str.replace("/", "-"),
            dayfirst=True,
            errors="coerce",
        )
        if COL_CAL_FECHA in df.columns
        else pd.Series(pd.NaT, index=df.index)
    )
    f_marca = (
        pd.to_datetime(
            df[COL_CAL_MARCA].astype(str).str.strip().str.split(" ").str[0].str.replace("/", "-"),
            dayfirst=True,
            errors="coerce",
        )
        if COL_CAL_MARCA in df.columns
        else pd.Series(pd.NaT, index=df.index)
    )
    df["Fecha_Filtro"] = f_manual.fillna(f_marca)
    df["_fecha_solo"] = df["Fecha_Filtro"].dt.date

    # Limpieza de columnas clave
    for col in [COL_CAL_SERVICIO, COL_CAL_SECTOR, COL_CAL_ESPIGON, COL_CAL_FISCALIZADOR]:
        if col in df.columns:
            df[col] = df[col].replace("", "Sin especificar").fillna("Sin especificar").astype(str).str.strip()
        else:
            df[col] = "Sin especificar"

    # Excluir sección de respaldo fotográfico si llegara seleccionada como servicio
    df = df[df[COL_CAL_SERVICIO].str.lower() != "registro fiscalización"].reset_index(drop=True)
    if df.empty:
        return df

    # Sector combinado para mayor precisión en hallazgos
    df["_sector_completo"] = df.apply(
        lambda r: f"{r[COL_CAL_SECTOR]} ({r[COL_CAL_ESPIGON]})"
        if r[COL_CAL_ESPIGON] not in {"Sin especificar", "N/A", "nan", ""}
        else r[COL_CAL_SECTOR],
        axis=1,
    )

    # Evaluación automática de cumplimiento por fila
    cols_chequeo = [
        c for c in df.columns
        if c not in COLS_EXCLUIR_EVAL_CALIDAD and not c.startswith("_") and c not in {"Fecha_Filtro", "ID_Pantalla"}
    ]
    df["_incumple"] = df.apply(lambda r: _evaluar_fila_calidad(r, cols_chequeo), axis=1)
    df["_cumple"] = ~df["_incumple"]
    df["Estado_Calidad"] = df["_incumple"].map({True: "NO CUMPLE", False: "CUMPLE"})
    df["ID_Pantalla"] = [
        f"CAL-{str(i + 1).zfill(3)} | {serv}"
        for i, serv in enumerate(df[COL_CAL_SERVICIO])
    ]

    return df

# ==========================================
# FUNCIONES GENERADORAS DE INFORMES WORD
# ==========================================

def generar_informe_word(fila):
    doc = _crear_documento_base('Informe de Fiscalización en Terreno - AIF Aeropuerto AMB.')

    _agregar_titulo_seccion(doc, '1. Antecedentes Generales')
    fecha_txt = _obtener_valor_fila(fila, ['fecha', 'marca temporal'], 'N/A').replace('0:00:00', '').strip()
    hora_txt = _obtener_valor_fila(fila, ['hora'], '').replace('0:00:00', '').strip()
    _agregar_tabla_antecedentes(doc, [
        ("ID de Registro", fila.get('ID_Pantalla', 'N/A')),
        ("Fecha y Hora", f"{fecha_txt} {hora_txt}".strip()),
        ("Inspector AIF", _obtener_valor_fila(fila, ['fiscalizador'], 'N/A')),
    ])

    _agregar_titulo_seccion(doc, '2. Detalle del Hallazgo y Evidencia')
    tabla2 = doc.add_table(rows=1, cols=2)
    tabla2.style = 'Table Grid'
    tabla2.autofit = False
    tabla2.cell(0, 0).width = Cm(7.62)
    tabla2.cell(0, 1).width = Cm(7.62)

    sector_val = _obtener_valor_fila(fila, ['sector fiscalizado', 'sector'], 'N/A')
    espigon_val = _obtener_valor_fila(fila, ['espigon'], '')
    _agregar_bloque_campos(tabla2.cell(0, 0), [
        ("UBICACIÓN Y ACTIVO", [
            ("Sector / Espigón", f"{sector_val} / {espigon_val}".strip(" /")),
            ("OT", _obtener_valor_fila(fila, ['numero de ot', 'ot'], 'N/A')),
            ("Activo", _obtener_valor_fila(fila, ['codigo del activo', 'activo'], '')),
            ("Grupo", _obtener_valor_fila(fila, ['grupo de trabajadores', 'grupo'], '')),
        ]),
        ("HALLAZGO CONTRACTUAL", [
            ("Estado (SLA)", fila.get('Cumple_Limpio', 'N/A')),
            ("Detalle", _obtener_valor_fila(fila, ['detalle observacion', 'observacion'], 'Sin observaciones')),
        ]),
    ])

    fotos_raw = _obtener_fotos_fila(fila, col_preferida='Registro Fotográfico (hasta 10 fotografias)')
    _insertar_evidencia_fotografica(tabla2.cell(0, 1), fotos_raw)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generar_informe_word_extintor(fila, col_foto):
    doc = _crear_documento_base('Informe de Fiscalización de Extintores - AIF Aeropuerto AMB.')

    _agregar_titulo_seccion(doc, '1. Antecedentes Generales')
    _agregar_tabla_antecedentes(doc, [
        ("ID de Registro", fila.get('ID_Pantalla', 'N/A')),
        ("Fecha y Hora", fila.get('Marca temporal', 'N/A')),
        ("Inspector AIF", fila.get('Profesional que realiza la fiscalización', 'N/A')),
    ])

    _agregar_titulo_seccion(doc, '2. Detalle del Hallazgo y Evidencia')
    tabla2 = doc.add_table(rows=1, cols=2)
    tabla2.style = 'Table Grid'
    tabla2.autofit = False
    tabla2.cell(0, 0).width = Cm(7.62)
    tabla2.cell(0, 1).width = Cm(7.62)

    _agregar_bloque_campos(tabla2.cell(0, 0), [
        ("UBICACIÓN", [
            ("Zona", fila.get('Ingresa zona de fiscalización', 'N/A')),
            ("Espigón", fila.get('Ingresa espigón', 'N/A')),
        ]),
        ("HALLAZGO EN EXTINTOR", [
            ("Estado (SLA)", fila.get('Estado del sistema fiscalizado', 'N/A')),
            ("Observación", fila.get('Observación', 'Sin observaciones')),
        ]),
    ])

    fotos_raw = _obtener_fotos_fila(fila, col_preferida=col_foto)
    _insertar_evidencia_fotografica(tabla2.cell(0, 1), fotos_raw)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generar_informe_word_multas(mes_sel, estado_sel, df_resumen, total_pagado, total_pagado_reclamo, cant_pagado_reclamo, total_en_proceso):
    hoy_str = pd.Timestamp.now(tz='America/Santiago').strftime('%d/%m/%Y %H:%M')
    doc = _crear_documento_base('Informe de Control de Multas - AIF Aeropuerto AMB.')

    _agregar_titulo_seccion(doc, '1. Antecedentes Generales')
    _agregar_tabla_antecedentes(doc, [
        ("Período Consultado", mes_sel),
        ("Filtro de Estado", estado_sel),
        ("Fecha de Emisión", hoy_str),
        ("Total Registros", str(len(df_resumen))),
    ])

    _agregar_titulo_seccion(doc, '2. Resumen Financiero (UTM)')
    _agregar_tabla_antecedentes(doc, [
        ("Total UTM Pagadas", f"{total_pagado:,.2f} UTM"),
        ("Pagadas con Reclamación", f"{total_pagado_reclamo:,.2f} UTM ({cant_pagado_reclamo} multas)"),
        ("UTM en Trámite", f"{total_en_proceso:,.2f} UTM"),
    ])

    _agregar_titulo_seccion(doc, '3. Distribución por Estado')
    resumen_estados = (
        df_resumen.groupby("Estado_Limpio", as_index=False)
        .agg(Cantidad=("Monto_Numerico", "count"), Total_UTM=("Monto_Numerico", "sum"))
        .sort_values("Cantidad", ascending=False)
    )
    tabla_est = doc.add_table(rows=len(resumen_estados) + 1, cols=3)
    tabla_est.style = 'Table Grid'
    tabla_est.autofit = False
    encabezados = [("Estado", 6.24), ("N° Multas", 3.5), ("Total UTM", 5.5)]
    for j, (titulo_col, ancho) in enumerate(encabezados):
        celda = tabla_est.cell(0, j)
        celda.width = Cm(ancho)
        _sombrear_celda(celda, "D9D9D9")
        _aplicar_fuente(celda.paragraphs[0].add_run(titulo_col), negrita=True)

    for i, row in enumerate(resumen_estados.itertuples(), start=1):
        valores = [str(row.Estado_Limpio), str(row.Cantidad), f"{row.Total_UTM:,.2f} UTM"]
        for j, (_, ancho) in enumerate(encabezados):
            celda = tabla_est.cell(i, j)
            celda.width = Cm(ancho)
            _aplicar_fuente(celda.paragraphs[0].add_run(valores[j]), negrita=False)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generar_informe_word_correspondencia(periodo_sel, estado_sel, area_sel, df_resumen):
    hoy_str = pd.Timestamp.now(tz='America/Santiago').strftime('%d/%m/%Y %H:%M')
    doc = _crear_documento_base('Informe de Control de Correspondencia - AIF Aeropuerto AMB.')

    con_ord = len(df_resumen[df_resumen["Estado_Corr"] == "CON ORDINARIO"])
    pendientes = len(df_resumen[df_resumen["Estado_Corr"] == "PENDIENTE"])

    _agregar_titulo_seccion(doc, '1. Antecedentes Generales')
    _agregar_tabla_antecedentes(doc, [
        ("Período Consultado", periodo_sel),
        ("Área Filtrada", area_sel),
        ("Estado Filtrado", estado_sel),
        ("Fecha de Emisión", hoy_str),
        ("Total Registros", f"{len(df_resumen)} ({con_ord} con Ordinario / {pendientes} pendientes)"),
    ])

    _agregar_titulo_seccion(doc, '2. Distribución por Área')
    if "AREA" in df_resumen.columns and len(df_resumen) > 0:
        resumen_area = df_resumen["AREA"].replace("", "SIN ÁREA").value_counts().reset_index()
        resumen_area.columns = ["Área", "Cantidad"]

        tabla_area = doc.add_table(rows=len(resumen_area) + 1, cols=2)
        tabla_area.style = 'Table Grid'
        tabla_area.autofit = False
        for j, (titulo_col, ancho) in enumerate([("Área", 10.24), ("N° Documentos", 5.0)]):
            celda = tabla_area.cell(0, j)
            celda.width = Cm(ancho)
            _sombrear_celda(celda, "D9D9D9")
            _aplicar_fuente(celda.paragraphs[0].add_run(titulo_col), negrita=True)

        for i, row in enumerate(resumen_area.itertuples(), start=1):
            for j, (val, ancho) in enumerate([(str(row.Área), 10.24), (str(row.Cantidad), 5.0)]):
                celda = tabla_area.cell(i, j)
                celda.width = Cm(ancho)
                _aplicar_fuente(celda.paragraphs[0].add_run(val), negrita=False)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generar_informe_word_resumen_pax(periodo_sel, df_resumen, tot_dom, tot_int, tot_emb, tot_ajus):
    hoy_str = pd.Timestamp.now(tz='America/Santiago').strftime('%d/%m/%Y %H:%M')
    doc = _crear_documento_base('Informe Resumen AMB - Pasajeros Embarcados (DGAC).')

    _agregar_titulo_seccion(doc, '1. Antecedentes Generales')
    _agregar_tabla_antecedentes(doc, [
        ("Período Consultado", periodo_sel),
        ("Meses Registrados", str(len(df_resumen))),
        ("Fecha de Emisión", hoy_str),
    ])

    _agregar_titulo_seccion(doc, '2. Totales Consolidados de Pasajeros')
    _agregar_tabla_antecedentes(doc, [
        ("Total Doméstico", f"{tot_dom:,.0f} pax".replace(",", ".")),
        ("Total Internacional", f"{tot_int:,.0f} pax".replace(",", ".")),
        ("Total Embarcados Mes", f"{tot_emb:,.0f} pax".replace(",", ".")),
        ("Total Pasajeros Ajustados", f"{tot_ajus:,.0f} pax".replace(",", ".")),
    ])

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

def generar_informe_word_calidad(fila):
    doc = _crear_documento_base('Informe de Fiscalización de Calidad de Servicio - AIF Aeropuerto AMB.')

    _agregar_titulo_seccion(doc, '1. Antecedentes Generales')
    fecha_txt = str(fila.get(COL_CAL_FECHA, '') or fila.get(COL_CAL_MARCA, 'N/A')).strip()
    hora_txt = str(fila.get('Hora', '')).strip()
    _agregar_tabla_antecedentes(doc, [
        ("ID de Registro", fila.get('ID_Pantalla', 'N/A')),
        ("Fecha y Hora", f"{fecha_txt} {hora_txt}".strip()),
        ("Inspector AIF", fila.get(COL_CAL_FISCALIZADOR, 'N/A')),
        ("Servicio", fila.get(COL_CAL_SERVICIO, 'N/A')),
    ])

    _agregar_titulo_seccion(doc, '2. Detalle del Hallazgo y Evidencia')
    tabla2 = doc.add_table(rows=1, cols=2)
    tabla2.style = 'Table Grid'
    tabla2.autofit = False
    tabla2.cell(0, 0).width = Cm(7.62)
    tabla2.cell(0, 1).width = Cm(7.62)

    _agregar_bloque_campos(tabla2.cell(0, 0), [
        ("UBICACIÓN Y CONTEXTO", [
            ("Sector / Espigón", f"{fila.get(COL_CAL_SECTOR, 'N/A')} / {fila.get(COL_CAL_ESPIGON, 'N/A')}"),
            ("Tipo Inspección", fila.get(COL_CAL_TIPO, 'N/A')),
            ("Recinto / Equipo", fila.get(COL_CAL_DETALLE, 'N/A')),
        ]),
        ("RESULTADO DE FISCALIZACIÓN", [
            ("Estado Global", fila.get('Estado_Calidad', 'N/A')),
        ]),
    ])

    fotos_raw = _obtener_fotos_fila(fila, col_preferida=COL_CAL_FOTO)
    _insertar_evidencia_fotografica(tabla2.cell(0, 1), fotos_raw)

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# ==========================================
# CREACIÓN DE MÓDULOS PRINCIPALES (RESUMEN AMB PRIMERO)
# ==========================================
tab_resumen_amb, tab_calidad, tab_paco, tab_extintores, tab_multas, tab_correspondencia = st.tabs([
    "📊 Resumen AMB",
    "⭐ Fiscalización Calidad de Servicio",
    "✈️ Fiscalización PACO",
    "🧯 Fiscalización de Extintores",
    "⚖️ Control Multas AMB",
    "✉️ Control Correspondencia"
])

# ==========================================
# MÓDULO 1: RESUMEN AMB
# ==========================================
with tab_resumen_amb:
    st.header("📊 Resumen AMB")

    subtab_pax, subtab_mo, subtab_sic = st.tabs([
        "🛫 Pasajeros Embarcados (DGAC)",
        "👷 Evolutivo Mano de Obra",
        "🎯 Niveles de Servicio (SIC-NS)"
    ])

    # --- SUB-PESTAÑA 1: PASAJEROS EMBARCADOS DGAC ---
    with subtab_pax:
        try:
            df_pax = cargar_datos_resumen_pax("PASAJEROS EMBARCADOS DGAC")

            if df_pax.empty:
                st.warning("La hoja 'PASAJEROS EMBARCADOS DGAC' se conectó correctamente, pero actualmente no tiene registros.")
            else:
                col_mes = next((c for c in df_pax.columns if "MES" in c.upper()), df_pax.columns[0])
                col_tot_dom = next((c for c in df_pax.columns if "TOTAL DOM" in c.upper()), None)
                col_tot_int = next((c for c in df_pax.columns if "TOTAL INT" in c.upper()), None)
                col_tot_emb = next((c for c in df_pax.columns if "EMBARCADOS" in c.upper()), None)
                col_tot_aju = next((c for c in df_pax.columns if "AJUSTADOS" in c.upper()), None)

                f_pax1, f_pax2 = st.columns(2)
                with f_pax1:
                    anios_disp = sorted(df_pax["Año_Filtro"].dropna().unique().tolist(), reverse=True)
                    anio_sel = st.selectbox(
                        "📅 Filtrar por Año:",
                        ["Todos los Años"] + anios_disp,
                        key="anio_resumen_pax"
                    )

                if anio_sel != "Todos los Años":
                    df_base_meses = df_pax[df_pax["Año_Filtro"] == anio_sel].copy()
                else:
                    df_base_meses = df_pax.copy()

                with f_pax2:
                    meses_disp = df_base_meses[col_mes].dropna().unique().tolist()[::-1]
                    mes_pax_sel = st.selectbox(
                        "📆 Filtrar por Mes / Período:",
                        ["Todos los Meses (Acumulado)"] + meses_disp,
                        key="mes_resumen_pax"
                    )

                if mes_pax_sel != "Todos los Meses (Acumulado)":
                    df_pax_filt = df_base_meses[df_base_meses[col_mes] == mes_pax_sel].copy()
                    etiqueta_periodo_pax = mes_pax_sel
                else:
                    df_pax_filt = df_base_meses.copy()
                    etiqueta_periodo_pax = "Acumulado Histórico" if anio_sel == "Todos los Años" else f"Año {anio_sel}"

                tot_dom = pd.to_numeric(df_pax_filt[col_tot_dom], errors="coerce").fillna(0).sum() if col_tot_dom else 0.0
                tot_int = pd.to_numeric(df_pax_filt[col_tot_int], errors="coerce").fillna(0).sum() if col_tot_int else 0.0
                tot_emb = pd.to_numeric(df_pax_filt[col_tot_emb], errors="coerce").fillna(0).sum() if col_tot_emb else 0.0
                tot_aju = pd.to_numeric(df_pax_filt[col_tot_aju], errors="coerce").fillna(0).sum() if col_tot_aju else 0.0

                st.subheader(f"📊 Total Acumulado ({etiqueta_periodo_pax})")
                k1, k2, k3, k4 = st.columns(4)
                k1.metric("🇨🇱 Total Doméstico", f"{tot_dom:,.0f}".replace(",", "."))
                k2.metric("🌎 Total Internacional", f"{tot_int:,.0f}".replace(",", "."))
                k3.metric("🛫 Total Embarcados", f"{tot_emb:,.0f}".replace(",", "."))
                k4.metric("✅ Pasajeros Ajustados", f"{tot_aju:,.0f}".replace(",", "."))

                st.divider()

                g1, g2 = st.columns([2, 1])

                with g1:
                    st.subheader("📈 Evolución Mensual: Doméstico vs. Internacional")
                    if col_tot_dom and col_tot_int:
                        df_graf = df_pax_filt[[col_mes, col_tot_dom, col_tot_int]].melt(
                            id_vars=col_mes,
                            var_name="Tipo Tráfico",
                            value_name="Pasajeros"
                        )
                        fig_pax = px.bar(
                            df_graf,
                            x=col_mes,
                            y="Pasajeros",
                            color="Tipo Tráfico",
                            barmode="group",
                            text_auto=".3s",
                            color_discrete_map={
                                col_tot_dom: "#3B82F6",
                                col_tot_int: "#10B981"
                            }
                        )
                        fig_pax.update_xaxes(type="category")
                        fig_pax.update_layout(
                            xaxis_title="",
                            yaxis_title="N° Pasajeros",
                            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, title_text=""),
                            margin=dict(l=10, r=10, t=40, b=10)
                        )
                        st.plotly_chart(fig_pax, use_container_width=True)

                with g2:
                    st.subheader("🥧 Participación de Tráfico")
                    if (tot_dom + tot_int) > 0:
                        df_pie = pd.DataFrame({
                            "Segmento": ["Doméstico", "Internacional"],
                            "Pasajeros": [tot_dom, tot_int]
                        })
                        fig_pie = px.pie(
                            df_pie,
                            values="Pasajeros",
                            names="Segmento",
                            hole=0.45,
                            color="Segmento",
                            color_discrete_map={"Doméstico": "#3B82F6", "Internacional": "#10B981"}
                        )
                        fig_pie.update_traces(textposition="inside", textinfo="percent+label")
                        fig_pie.update_layout(showlegend=False, margin=dict(l=10, r=10, t=20, b=10))
                        st.plotly_chart(fig_pie, use_container_width=True)

                st.divider()

                st.subheader("📋 Detalle Mensual Comunicado por DGAC")
                df_pax_mostrar = df_pax_filt.drop(columns=["Año_Filtro"], errors="ignore")
                df_pax_visual = df_pax_mostrar.copy()
                for c in df_pax_visual.select_dtypes(include="number").columns:
                    df_pax_visual[c] = df_pax_visual[c].apply(lambda x: f"{x:,.0f}".replace(",", "."))
                st.dataframe(df_pax_visual, use_container_width=True, hide_index=True)

                c_dl1, c_dl2 = st.columns(2)
                etiqueta_pax = etiqueta_periodo_pax.replace(" ", "_")

                with c_dl1:
                    buffer_excel_pax = io.BytesIO()
                    with pd.ExcelWriter(buffer_excel_pax, engine="openpyxl") as writer:
                        df_pax_mostrar.to_excel(writer, index=False, sheet_name="Pasajeros_DGAC")
                    buffer_excel_pax.seek(0)

                    st.download_button(
                        label=f"📥 Descargar Excel ({len(df_pax_mostrar)} meses)",
                        data=buffer_excel_pax,
                        file_name=f"Resumen_AMB_Pasajeros_{etiqueta_pax}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_excel_pax"
                    )

                with c_dl2:
                    buffer_word_pax = generar_informe_word_resumen_pax(
                        etiqueta_periodo_pax, df_pax_mostrar, tot_dom, tot_int, tot_emb, tot_aju
                    )
                    st.download_button(
                        label="📄 Descargar Informe Ejecutivo (Word .docx)",
                        data=buffer_word_pax,
                        file_name=f"Informe_Resumen_AMB_Pasajeros_{etiqueta_pax}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                        key="btn_word_pax"
                    )

        except Exception as e:
            st.error(f"Error en el módulo Resumen AMB (Pasajeros): {e}")

    # --- SUB-PESTAÑA 2: EVOLUTIVO MANO DE OBRA ---
    with subtab_mo:
        try:
            df_mo = cargar_datos_mano_obra("MANO DE OBRA")

            if df_mo.empty:
                st.warning("La hoja 'MANO DE OBRA' se conectó correctamente, pero actualmente no tiene registros.")
            else:
                f_mo1, f_mo2, f_mo3 = st.columns(3)
                with f_mo1:
                    entidades_mo = sorted(df_mo["ENTIDAD"].dropna().unique().tolist())
                    entidad_sel = st.selectbox(
                        "🏢 Filtrar por Entidad:",
                        ["TODAS (Consolidado)"] + entidades_mo,
                        key="entidad_resumen_mo"
                    )
                with f_mo2:
                    anios_mo = sorted(df_mo["AÑO"].dropna().unique().tolist(), reverse=True)
                    anio_mo_sel = st.selectbox(
                        "📅 Filtrar por Año:",
                        ["Todos los Años"] + anios_mo,
                        key="anio_resumen_mo"
                    )

                df_mo_base = df_mo.copy()
                if entidad_sel != "TODAS (Consolidado)":
                    df_mo_base = df_mo_base[df_mo_base["ENTIDAD"] == entidad_sel]
                if anio_mo_sel != "Todos los Años":
                    df_mo_base = df_mo_base[df_mo_base["AÑO"] == anio_mo_sel]

                with f_mo3:
                    meses_mo_df = (
                        df_mo_base[["MES", "Mes_Num"]]
                        .drop_duplicates()
                        .query("MES != ''")
                        .sort_values("Mes_Num")
                    )
                    meses_mo = meses_mo_df["MES"].tolist()
                    mes_mo_sel = st.selectbox(
                        "📆 Filtrar por Mes:",
                        ["Todos los Meses"] + meses_mo,
                        key="mes_resumen_mo"
                    )

                df_mo_filt = df_mo_base.copy()
                if mes_mo_sel != "Todos los Meses":
                    df_mo_filt = df_mo_filt[df_mo_filt["MES"] == mes_mo_sel]

                if df_mo_filt.empty:
                    st.info("No hay registros de mano de obra para los filtros seleccionados.")
                else:
                    df_mo_agg = (
                        df_mo_filt.groupby(["Orden_Periodo", "Periodo"], as_index=False)[
                            ["M.O CALIFICADA", "M.O SEMICALIFICADA", "M.O NO CALIFICADA", "TOTAL M.O"]
                        ]
                        .sum()
                        .sort_values("Orden_Periodo")
                    )

                    if mes_mo_sel != "Todos los Meses":
                        tot_mo_gen = df_mo_filt["TOTAL M.O"].sum()
                        tot_mo_cal = df_mo_filt["M.O CALIFICADA"].sum()
                        tot_mo_sem = df_mo_filt["M.O SEMICALIFICADA"].sum()
                        tot_mo_noc = df_mo_filt["M.O NO CALIFICADA"].sum()
                        etiqueta_kpi_mo = f"Total Mensual Consultado ({mes_mo_sel} - {anio_mo_sel} | {entidad_sel})"
                    else:
                        ultimo = df_mo_agg.iloc[-1]
                        tot_mo_gen = ultimo["TOTAL M.O"]
                        tot_mo_cal = ultimo["M.O CALIFICADA"]
                        tot_mo_sem = ultimo["M.O SEMICALIFICADA"]
                        tot_mo_noc = ultimo["M.O NO CALIFICADA"]
                        etiqueta_kpi_mo = f"Total Último Período Registrado ({ultimo['Periodo']} | {entidad_sel})"

                    st.subheader(f"📊 {etiqueta_kpi_mo}")
                    m1, m2, m3, m4 = st.columns(4)
                    m1.metric("👷 Total Mensual M.O", f"{tot_mo_gen:,.0f}".replace(",", "."))
                    m2.metric("🎓 M.O Calificada", f"{tot_mo_cal:,.0f}".replace(",", "."))
                    m3.metric("🛠️ M.O Semicalificada", f"{tot_mo_sem:,.0f}".replace(",", "."))
                    m4.metric("🧰 M.O No Calificada", f"{tot_mo_noc:,.0f}".replace(",", "."))
                    st.divider()

                    st.subheader("📈 Evolutivo de Mano de Obra")
                    cols_graf_mo = ["M.O CALIFICADA", "M.O SEMICALIFICADA", "M.O NO CALIFICADA", "TOTAL M.O"]
                    df_mo_long = df_mo_agg.melt(
                        id_vars=["Orden_Periodo", "Periodo"],
                        value_vars=cols_graf_mo,
                        var_name="Categoría",
                        value_name="Dotación"
                    )
                    fig_mo = px.line(
                        df_mo_long,
                        x="Periodo",
                        y="Dotación",
                        color="Categoría",
                        markers=True,
                        color_discrete_map={
                            "TOTAL M.O": "#F8FAFC",
                            "M.O CALIFICADA": "#3B82F6",
                            "M.O SEMICALIFICADA": "#10B981",
                            "M.O NO CALIFICADA": "#F59E0B"
                        }
                    )
                    fig_mo.update_xaxes(type="category")
                    fig_mo.update_layout(
                        xaxis_title="",
                        yaxis_title="N° Trabajadores",
                        legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, title_text=""),
                        margin=dict(l=10, r=10, t=45, b=10)
                    )
                    st.plotly_chart(fig_mo, use_container_width=True)

                    st.divider()

                    st.subheader("📋 Detalle de Mano de Obra")
                    cols_mostrar_mo = [
                        "ENTIDAD", "AÑO", "MES",
                        "M.O CALIFICADA", "M.O SEMICALIFICADA", "M.O NO CALIFICADA", "TOTAL M.O"
                    ]
                    df_mo_mostrar = df_mo_filt[cols_mostrar_mo].copy()
                    df_mo_visual = df_mo_mostrar.copy()
                    for c in ["M.O CALIFICADA", "M.O SEMICALIFICADA", "M.O NO CALIFICADA", "TOTAL M.O"]:
                        df_mo_visual[c] = df_mo_visual[c].apply(lambda x: f"{x:,.0f}".replace(",", "."))
                    st.dataframe(df_mo_visual, use_container_width=True, hide_index=True)

                    buffer_excel_mo = io.BytesIO()
                    with pd.ExcelWriter(buffer_excel_mo, engine="openpyxl") as writer:
                        df_mo_mostrar.to_excel(writer, index=False, sheet_name="Mano_de_Obra")
                    buffer_excel_mo.seek(0)

                    etiqueta_mo = f"{entidad_sel}_{anio_mo_sel}_{mes_mo_sel}".replace(" ", "_").replace("(", "").replace(")", "")
                    st.download_button(
                        label=f"📥 Descargar Excel Mano de Obra ({len(df_mo_mostrar)} registros)",
                        data=buffer_excel_mo,
                        file_name=f"Resumen_AMB_Mano_de_Obra_{etiqueta_mo}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_excel_mo"
                    )

        except Exception as e:
            st.error(f"Error en el módulo Resumen AMB (Mano de Obra): {e}")

    # --- SUB-PESTAÑA 3: NIVELES DE SERVICIO (SIC-NS) ---
    with subtab_sic:
        try:
            df_sic, meses_sic = cargar_datos_niveles_servicio("NIVELES DE SERVICIO")
            umbrales_sic = _cargar_umbrales_sic()

            if df_sic.empty or not meses_sic:
                st.warning("La hoja 'NIVELES DE SERVICIO' se conectó correctamente, pero no se encontraron columnas de meses o registros.")
            else:
                f_sic1, f_sic2, f_sic3, f_sic4 = st.columns(4)
                with f_sic1:
                    meses_sic_opciones = meses_sic[::-1]
                    mes_sic_sel = st.selectbox(
                        "📅 Mes en Consulta:",
                        meses_sic_opciones,
                        index=0,
                        key="mes_niveles_servicio"
                    )

                with f_sic2:
                    grupos_sic = sorted(df_sic["GRUPO"].dropna().unique().tolist())
                    grupo_sic_sel = st.selectbox(
                        "🗂️ Filtrar por Grupo:",
                        ["TODOS (Consolidado)"] + grupos_sic,
                        key="grupo_niveles_servicio"
                    )

                with f_sic3:
                    tipo_sic_sel = st.selectbox(
                        "⚖️ Tipo de Indicador:",
                        ["TODOS", "⚖️ Multable", "ℹ️ No Multable"],
                        key="tipo_niveles_servicio"
                    )

                with f_sic4:
                    estado_sic_sel = st.selectbox(
                        "🚦 Cumplimiento:",
                        ["TODOS", "🟢 Cumple", "🟡 Alerta", "🔴 Incumple", "⚪ Sin dato"],
                        key="estado_niveles_servicio"
                    )

                df_sic_filt = df_sic.copy()
                if grupo_sic_sel != "TODOS (Consolidado)":
                    df_sic_filt = df_sic_filt[df_sic_filt["GRUPO"] == grupo_sic_sel].copy()

                cols_vista_sic = [c for c in ["GRUPO", "INDICADOR", mes_sic_sel] if c in df_sic_filt.columns]
                df_sic_vista = df_sic_filt[cols_vista_sic].copy()

                evaluaciones = [
                    _evaluar_kpi_sic(grp, ind, val, umbrales_sic)
                    for grp, ind, val in zip(df_sic_vista["GRUPO"], df_sic_vista["INDICADOR"], df_sic_vista[mes_sic_sel])
                ]
                df_sic_vista["Tipo"] = [e[4] for e in evaluaciones]
                df_sic_vista["Tramo Evaluado"] = [e[2] for e in evaluaciones]
                df_sic_vista["Multa Tramo (UTM)"] = [e[3] for e in evaluaciones]
                df_sic_vista["Estado"] = [e[0] for e in evaluaciones]
                df_sic_vista["_estilo"] = [e[1] for e in evaluaciones]

                if tipo_sic_sel != "TODOS":
                    df_sic_vista = df_sic_vista[df_sic_vista["Tipo"] == tipo_sic_sel].copy()
                if estado_sic_sel != "TODOS":
                    df_sic_vista = df_sic_vista[df_sic_vista["Estado"] == estado_sic_sel].copy()

                cant_verde = len(df_sic_vista[df_sic_vista["Estado"] == "🟢 Cumple"])
                cant_amarillo = len(df_sic_vista[df_sic_vista["Estado"] == "🟡 Alerta"])
                cant_rojo = len(df_sic_vista[df_sic_vista["Estado"] == "🔴 Incumple"])
                utm_tramo_total = df_sic_vista["Multa Tramo (UTM)"].sum()

                st.subheader(f"📊 Semáforo Niveles de Servicio — {mes_sic_sel}")
                s1, s2, s3, s4 = st.columns(4)
                s1.metric("🟢 Cumplen (Verde)", cant_verde)
                s2.metric("🟡 Alerta (Amarillo)", cant_amarillo)
                s3.metric("🔴 Incumplen (Rojo)", cant_rojo)
                s4.metric("⚖️ Multa Tramo (UTM)", f"{utm_tramo_total:,.1f} UTM")

                st.divider()

                st.subheader(f"📋 Detalle de Indicadores SIC-NS ({mes_sic_sel})")
                estilos_lista = df_sic_vista["_estilo"].tolist()
                df_sic_tabla = df_sic_vista.drop(columns=["_estilo"], errors="ignore").reset_index(drop=True)
                df_sic_tabla["Multa Tramo (UTM)"] = [
                    f"{utm:g} UTM" if tipo == "⚖️ Multable" else "No aplica"
                    for utm, tipo in zip(df_sic_tabla["Multa Tramo (UTM)"], df_sic_tabla["Tipo"])
                ]

                def _pintar_celdas_sic(df_in):
                    df_styles = pd.DataFrame("", index=df_in.index, columns=df_in.columns)
                    for col_colorear in [mes_sic_sel, "Tramo Evaluado", "Multa Tramo (UTM)", "Estado"]:
                        if col_colorear in df_styles.columns:
                            df_styles[col_colorear] = estilos_lista
                    return df_styles

                st.dataframe(
                    df_sic_tabla.style.apply(_pintar_celdas_sic, axis=None),
                    use_container_width=True,
                    hide_index=True
                )

                with st.expander("📅 Ver matriz histórica completa (Enero 2024 - Octubre 2026)"):
                    st.dataframe(df_sic_filt, use_container_width=True, hide_index=True)

                c_sic1, c_sic2 = st.columns(2)
                etiqueta_sic = f"{mes_sic_sel}_{grupo_sic_sel}".replace(" ", "_").replace("(", "").replace(")", "")

                with c_sic1:
                    buffer_excel_sic_mes = io.BytesIO()
                    with pd.ExcelWriter(buffer_excel_sic_mes, engine="openpyxl") as writer:
                        df_sic_tabla.to_excel(writer, index=False, sheet_name="SIC_NS_Mes")
                    buffer_excel_sic_mes.seek(0)

                    st.download_button(
                        label=f"📥 Descargar Excel Mes ({mes_sic_sel})",
                        data=buffer_excel_sic_mes,
                        file_name=f"Niveles_Servicio_SIC_NS_{etiqueta_sic}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_excel_sic_mes"
                    )

                with c_sic2:
                    buffer_excel_sic_all = io.BytesIO()
                    with pd.ExcelWriter(buffer_excel_sic_all, engine="openpyxl") as writer:
                        df_sic_filt.to_excel(writer, index=False, sheet_name="SIC_NS_Historico")
                    buffer_excel_sic_all.seek(0)

                    st.download_button(
                        label="📥 Descargar Matriz Histórica Completa (Excel)",
                        data=buffer_excel_sic_all,
                        file_name="Niveles_Servicio_SIC_NS_Historico.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_excel_sic_all"
                    )

        except Exception as e:
            st.error(f"Error en el módulo Niveles de Servicio (SIC-NS): {e}")

# ==========================================
# MÓDULO 2: FISCALIZACIÓN CALIDAD DE SERVICIO
# ==========================================
with tab_calidad:
    st.header("⭐ Fiscalización de Calidad de Servicio")
    try:
        if not ID_CALIDAD_SERVICIO or ID_CALIDAD_SERVICIO == "PEGAR_ID_GOOGLE_SHEET_CALIDAD_AQUI":
            st.warning("⚠️ Falta configurar `ID_CALIDAD_SERVICIO` al inicio de `app.py` con el ID de tu Google Sheets de Calidad de Servicio.")
        else:
            df_cal = cargar_datos_calidad_servicio()

            if df_cal.empty:
                st.warning("La base de Calidad de Servicio se conectó correctamente, pero actualmente no tiene registros.")
            else:
                hoy_chile_cal = pd.Timestamp.now(tz='America/Santiago').date()
                hoy_str_cal = hoy_chile_cal.strftime('%Y-%m-%d')

                # --- FILTROS ---
                fc1, fc2, fc3 = st.columns(3)
                fechas_ok_cal = df_cal["_fecha_solo"].dropna()
                with fc1:
                    if not fechas_ok_cal.empty:
                        min_f_cal, max_f_cal = fechas_ok_cal.min(), fechas_ok_cal.max()
                        rango_cal = st.date_input(
                            "📅 Rango de fechas:",
                            value=(min_f_cal, max_f_cal),
                            min_value=min_f_cal,
                            max_value=max_f_cal,
                            key="rango_calidad"
                        )
                    else:
                        rango_cal = None
                with fc2:
                    serv_cal_sel = st.multiselect(
                        "🛠️ Filtrar por Servicio:",
                        sorted(df_cal[COL_CAL_SERVICIO].unique().tolist()),
                        key="serv_calidad"
                    )
                with fc3:
                    sec_cal_sel = st.multiselect(
                        "📍 Filtrar por Sector:",
                        sorted(df_cal[COL_CAL_SECTOR].unique().tolist()),
                        key="sec_calidad"
                    )

                df_cal_f = df_cal.copy()
                if isinstance(rango_cal, tuple) and len(rango_cal) == 2:
                    df_cal_f = df_cal_f[
                        (df_cal_f["_fecha_solo"] >= rango_cal[0]) & (df_cal_f["_fecha_solo"] <= rango_cal[1])
                    ]
                if serv_cal_sel:
                    df_cal_f = df_cal_f[df_cal_f[COL_CAL_SERVICIO].isin(serv_cal_sel)]
                if sec_cal_sel:
                    df_cal_f = df_cal_f[df_cal_f[COL_CAL_SECTOR].isin(sec_cal_sel)]

                # --- KPIs PRINCIPALES ---
                total_cal = len(df_cal_f)
                hoy_cal = int((df_cal["_fecha_solo"] == hoy_chile_cal).sum())
                cumplimiento_cal = (df_cal_f["_cumple"].mean() * 100.0) if total_cal > 0 else 0.0

                df_cal_inc = df_cal_f[df_cal_f["_incumple"]].copy()
                if not df_cal_inc.empty:
                    top_sec_cal = df_cal_inc["_sector_completo"].value_counts()
                    peor_sector_cal = top_sec_cal.index[0]
                    peor_sector_cal_n = int(top_sec_cal.iloc[0])
                else:
                    peor_sector_cal = "Sin incumplimientos"
                    peor_sector_cal_n = 0

                kc1, kc2, kc3, kc4 = st.columns(4)
                kc1.metric("📋 Total de Fiscalizaciones", f"{total_cal:,}".replace(",", "."))
                kc2.metric("📅 Fiscalizaciones Hoy", f"{hoy_cal:,}".replace(",", "."))
                kc3.metric("✅ Cumplimiento Global", f"{cumplimiento_cal:.1f}%")
                kc4.metric(
                    "⚠️ Sector con Mayores Incumplimientos",
                    peor_sector_cal,
                    delta=f"{peor_sector_cal_n} incumplimientos" if peor_sector_cal_n > 0 else "0 hallazgos",
                    delta_color="inverse" if peor_sector_cal_n > 0 else "off",
                )

                st.divider()

                if df_cal_f.empty:
                    st.info("No hay registros de Calidad de Servicio para los filtros seleccionados.")
                else:
                    # --- GRÁFICOS: KPI POR SERVICIO Y SECTORES CON INCUMPLIMIENTOS ---
                    g_cal1, g_cal2 = st.columns(2)

                    with g_cal1:
                        st.subheader("🎯 KPI por Servicio Fiscalizado")
                        kpi_serv_cal = (
                            df_cal_f.groupby(COL_CAL_SERVICIO, as_index=False)
                            .agg(
                                Total=("_cumple", "count"),
                                Cumple=("_cumple", "sum"),
                                Incumple=("_incumple", "sum"),
                            )
                        )
                        kpi_serv_cal["Cumplimiento (%)"] = (
                            kpi_serv_cal["Cumple"] / kpi_serv_cal["Total"] * 100.0
                        ).round(1)
                        kpi_serv_cal = kpi_serv_cal.sort_values("Cumplimiento (%)", ascending=True)

                        fig_serv_cal = px.bar(
                            kpi_serv_cal,
                            x="Cumplimiento (%)",
                            y=COL_CAL_SERVICIO,
                            orientation="h",
                            text="Cumplimiento (%)",
                            color="Cumplimiento (%)",
                            color_continuous_scale=["#EF4444", "#F59E0B", "#10B981"],
                            range_color=[0, 100],
                            hover_data=["Total", "Cumple", "Incumple"],
                        )
                        fig_serv_cal.update_traces(texttemplate="%{text:.1f}%", textposition="outside")
                        fig_serv_cal.update_layout(
                            xaxis_range=[0, 115],
                            coloraxis_showscale=False,
                            yaxis_title="",
                            margin=dict(l=10, r=20, t=10, b=10),
                        )
                        st.plotly_chart(fig_serv_cal, use_container_width=True)

                    with g_cal2:
                        st.subheader("🚨 Sectores con Mayores Incumplimientos")
                        if df_cal_inc.empty:
                            st.success("✅ No se registran incumplimientos en el período seleccionado.")
                        else:
                            kpi_sec_cal = (
                                df_cal_inc.groupby("_sector_completo", as_index=False)
                                .size()
                                .rename(columns={"_sector_completo": "Sector", "size": "Incumplimientos"})
                                .sort_values("Incumplimientos", ascending=True)
                                .tail(10)
                            )
                            fig_sec_cal = px.bar(
                                kpi_sec_cal,
                                x="Incumplimientos",
                                y="Sector",
                                orientation="h",
                                text="Incumplimientos",
                                color_discrete_sequence=["#EF4444"],
                            )
                            fig_sec_cal.update_traces(textposition="outside")
                            fig_sec_cal.update_layout(
                                yaxis_title="",
                                margin=dict(l=10, r=20, t=10, b=10),
                            )
                            st.plotly_chart(fig_sec_cal, use_container_width=True)

                    st.divider()

                    # --- TABLA DE COBERTURA DE LOS 15 SERVICIOS ---
                    with st.expander("📊 Ver tabla resumen y cobertura de los 15 servicios"):
                        base_cat_cal = pd.DataFrame({COL_CAL_SERVICIO: CATALOGO_SERVICIOS_CALIDAD})
                        resumen_cal_full = base_cat_cal.merge(kpi_serv_cal, on=COL_CAL_SERVICIO, how="outer")
                        for c_num in ["Total", "Cumple", "Incumple"]:
                            resumen_cal_full[c_num] = resumen_cal_full[c_num].fillna(0).astype(int)
                        st.dataframe(
                            resumen_cal_full.sort_values(["Total", "Cumplimiento (%)"], ascending=[False, True]),
                            use_container_width=True,
                            hide_index=True,
                        )

                    # --- DETALLE DE INCUMPLIMIENTOS Y ANEXO WORD ---
                    st.subheader(f"🚨 Detalle de Incumplimientos ({len(df_cal_inc)})")
                    if df_cal_inc.empty:
                        st.info("No hay hallazgos reprobados para los filtros actuales.")
                    else:
                        df_cal_inc_vista = df_cal_inc.copy()
                        if COL_CAL_FOTO in df_cal_inc_vista.columns:
                            df_cal_inc_vista["Evidencia"] = df_cal_inc_vista[COL_CAL_FOTO].apply(
                                lambda s: str(s).split(",")[0].strip() if pd.notna(s) and str(s).strip() else None
                            )
                        cols_ver_cal = [
                            c for c in [
                                "ID_Pantalla", COL_CAL_FECHA, COL_CAL_FISCALIZADOR,
                                COL_CAL_SECTOR, COL_CAL_ESPIGON, COL_CAL_SERVICIO,
                                COL_CAL_DETALLE, "Evidencia"
                            ] if c in df_cal_inc_vista.columns
                        ]
                        st.dataframe(
                            df_cal_inc_vista[cols_ver_cal],
                            use_container_width=True,
                            hide_index=True,
                            column_config={
                                "Evidencia": st.column_config.LinkColumn("Evidencia Fotográfica", display_text="Ver Fotografía 📷")
                            },
                        )

                        col_w_cal1, col_w_cal2 = st.columns([2, 1])
                        with col_w_cal1:
                            reg_cal_sel = st.selectbox(
                                "📄 Seleccione un incumplimiento para generar Anexo Word (Formato AMB):",
                                df_cal_inc["ID_Pantalla"].tolist(),
                                key="sel_word_calidad"
                            )
                        with col_w_cal2:
                            st.write("")
                            if reg_cal_sel:
                                fila_cal = df_cal_inc[df_cal_inc["ID_Pantalla"] == reg_cal_sel].iloc[0]
                                buf_word_cal = generar_informe_word_calidad(fila_cal)
                                st.download_button(
                                    label="Descargar Informe Word (.docx)",
                                    data=buf_word_cal,
                                    file_name=f"Informe_Calidad_{reg_cal_sel.split(' ')[0]}.docx",
                                    mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                    use_container_width=True,
                                    key="btn_word_calidad"
                                )

                    st.divider()

                    # --- EXPORTACIÓN A EXCEL ---
                    cols_ocultas_cal = ["Fecha_Filtro", "_fecha_solo", "_sector_completo", "_incumple", "_cumple"]
                    df_cal_export = df_cal_f.drop(
                        columns=[c for c in cols_ocultas_cal if c in df_cal_f.columns],
                        errors="ignore"
                    )
                    cols_ord_cal = ["ID_Pantalla", "Estado_Calidad"] + [
                        c for c in df_cal_export.columns if c not in {"ID_Pantalla", "Estado_Calidad"}
                    ]
                    df_cal_export = df_cal_export[cols_ord_cal]

                    buf_excel_cal = io.BytesIO()
                    with pd.ExcelWriter(buf_excel_cal, engine="openpyxl") as writer:
                        df_cal_export.to_excel(writer, index=False, sheet_name="Calidad_Servicio")
                    buf_excel_cal.seek(0)

                    st.download_button(
                        label=f"📥 Descargar Base Calidad de Servicio Filtrada (Excel — {len(df_cal_export)} registros)",
                        data=buf_excel_cal,
                        file_name=f"Fiscalizacion_Calidad_Servicio_{hoy_str_cal}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_excel_calidad"
                    )

    except Exception as e:
        st.error(f"Error en el módulo Fiscalización de Calidad de Servicio: {e}")

# ==========================================
# MÓDULO 3: FISCALIZACIÓN PACO
# ==========================================
META_SEMANAL_PACO = 4        # Meta establecida: 4 fiscalizaciones semanales por fiscalizador
SEMANAS_CICLO_PACO = 4       # 4 semanas estándar por ciclo mensual (05 a 05 = 16 fisc./mes)

def _generar_periodos_05_a_05(fechas_serie, hoy_ts):
    """Genera lista ordenada (más reciente primero) de ciclos mensuales de 05 a 05."""
    meses_es = ["Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic"]
    fechas_validas = fechas_serie.dropna()
    if fechas_validas.empty:
        return []

    fecha_min = fechas_validas.min().normalize()
    fecha_max = max(fechas_validas.max().normalize(), hoy_ts.tz_localize(None).normalize())

    # Inicio del primer ciclo que contiene a fecha_min
    if fecha_min.day < 5:
        inicio_cur = (fecha_min - pd.DateOffset(months=1)).replace(day=5)
    else:
        inicio_cur = fecha_min.replace(day=5)

    # Fin del último ciclo que contiene a fecha_max
    if fecha_max.day < 5:
        fin_limite = fecha_max.replace(day=5)
    else:
        fin_limite = (fecha_max + pd.DateOffset(months=1)).replace(day=5)

    periodos = []
    cur = inicio_cur
    while cur < fin_limite:
        sig = (cur + pd.DateOffset(months=1)).replace(day=5)
        etiqueta = (
            f"{meses_es[cur.month - 1]} {cur.year} - {meses_es[sig.month - 1]} {sig.year} "
            f"({cur.strftime('%d/%m/%Y')} al {sig.strftime('%d/%m/%Y')})"
        )
        periodos.append((etiqueta, cur, sig))
        cur = sig

    return periodos[::-1]

with tab_paco:
    st.header("✈️ Fiscalización PACO")
    try:
        df = cargar_datos_amb()

        if df.empty:
            st.warning("La base de datos de PACO se conectó correctamente, pero actualmente no tiene registros.")
        else:
            hoy_chile = pd.Timestamp.now(tz='America/Santiago')
            hoy_str = hoy_chile.strftime('%Y-%m-%d')

            if 'Fecha_Filtro' in df.columns:
                df['Fecha_Str'] = df['Fecha_Filtro'].dt.strftime('%Y-%m-%d')
                fiscalizaciones_hoy = len(df[df['Fecha_Str'] == hoy_str])
            else:
                fiscalizaciones_hoy = 0

            # Normalización de nombres de fiscalizadores para incluirlos siempre en el KPI
            if 'Fiscalizador' in df.columns:
                df['Fiscalizador'] = df['Fiscalizador'].fillna("").astype(str).str.strip()
                fiscalizadores_base = sorted([f for f in df['Fiscalizador'].unique().tolist() if f != ""])
            else:
                fiscalizadores_base = []

            # --- FILTRO MENSUAL (CICLO 05 A 05) ---
            periodos_paco = _generar_periodos_05_a_05(df['Fecha_Filtro'], hoy_chile) if 'Fecha_Filtro' in df.columns else []
            mapa_periodos = {etq: (f_ini, f_fin) for etq, f_ini, f_fin in periodos_paco}
            opciones_periodo = [etq for etq, _, _ in periodos_paco] + ["Acumulado Histórico (Todos)"]

            periodo_paco_sel = st.selectbox(
                "📅 Período Mensual PACO (Corte 05 a 05):",
                options=opciones_periodo,
                index=0,
                key="filtro_periodo_paco_05"
            )

            if periodo_paco_sel != "Acumulado Histórico (Todos)" and periodo_paco_sel in mapa_periodos:
                f_ini_paco, f_fin_paco = mapa_periodos[periodo_paco_sel]
                df_paco_f = df[
                    (df['Fecha_Filtro'] >= f_ini_paco) & (df['Fecha_Filtro'] <= f_fin_paco)
                ].copy()
                semanas_kpi = SEMANAS_CICLO_PACO
                etiqueta_total_paco = "📋 Total Período (05-05)"
                sufijo_archivo_paco = f"{f_ini_paco.strftime('%Y%m%d')}_{f_fin_paco.strftime('%Y%m%d')}"
            else:
                df_paco_f = df.copy()
                fechas_ok_paco = df['Fecha_Filtro'].dropna() if 'Fecha_Filtro' in df.columns else pd.Series(dtype='datetime64[ns]')
                if not fechas_ok_paco.empty:
                    dias_hist = max(1, (fechas_ok_paco.max() - fechas_ok_paco.min()).days + 1)
                    semanas_kpi = max(1, round(dias_hist / 7))
                else:
                    semanas_kpi = SEMANAS_CICLO_PACO
                etiqueta_total_paco = "📋 Total Histórico"
                sufijo_archivo_paco = f"HISTORICO_{hoy_str}"

            # --- CÁLCULO DE KPIs Y META (4 FISC. SEMANALES POR FISCALIZADOR) ---
            total_fiscalizaciones = len(df_paco_f)
            incumplimientos_total = (
                len(df_paco_f[~df_paco_f["Cumple_Limpio"].isin(["SÍ", "SI", "CUMPLE", "OPERATIVO", "BUENO", ""])])
                if "Cumple_Limpio" in df_paco_f.columns else 0
            )

            meta_por_fisc = META_SEMANAL_PACO * semanas_kpi
            n_fiscalizadores = max(len(fiscalizadores_base), 1)
            meta_equipo = meta_por_fisc * n_fiscalizadores
            cumplimiento_meta_pct = (total_fiscalizaciones / meta_equipo * 100.0) if meta_equipo > 0 else 0.0

            col_kpi1, col_kpi2, col_kpi3, col_kpi4 = st.columns(4)
            col_kpi1.metric(etiqueta_total_paco, total_fiscalizaciones)
            col_kpi2.metric("📅 Fiscalizaciones Hoy", fiscalizaciones_hoy)
            col_kpi3.metric("🚨 Total Incumplimientos", incumplimientos_total)
            col_kpi4.metric(
                "🎯 Cumplimiento Meta PACO",
                f"{cumplimiento_meta_pct:.1f}%",
                delta=f"Meta: {meta_por_fisc}/fisc. ({META_SEMANAL_PACO}/sem)",
                delta_color="normal" if cumplimiento_meta_pct >= 100 else "off"
            )
            st.divider()

            if df_paco_f.empty:
                st.info(f"No existen registros PACO en el período seleccionado ({periodo_paco_sel}).")
            else:
                col_graficos, col_gestion = st.columns([2, 1.5])

                with col_graficos:
                    st.subheader(f"🏆 KPI y Ranking de Fiscalizadores (Meta: {meta_por_fisc} fisc. / {META_SEMANAL_PACO} sem.)")
                    if 'Fiscalizador' in df_paco_f.columns and fiscalizadores_base:
                        conteo_fisc = df_paco_f[df_paco_f['Fiscalizador'] != '']['Fiscalizador'].value_counts()
                        ranking = pd.DataFrame({'Fiscalizador': fiscalizadores_base})
                        ranking['Fiscalizaciones'] = ranking['Fiscalizador'].map(conteo_fisc).fillna(0).astype(int)
                        ranking['Meta Período'] = meta_por_fisc
                        ranking['Prom. Semanal'] = (ranking['Fiscalizaciones'] / semanas_kpi).round(1)
                        ranking['Cumplimiento (%)'] = (ranking['Fiscalizaciones'] / meta_por_fisc * 100.0).round(1)
                        ranking['Estado'] = ranking['Cumplimiento (%)'].apply(
                            lambda pct: "🟢 Cumple Meta" if pct >= 100 else ("🟡 En Progreso" if pct >= 75 else "🔴 Bajo Meta")
                        )
                        ranking = ranking.sort_values('Fiscalizaciones', ascending=False).reset_index(drop=True)

                        fig = px.bar(
                            ranking,
                            x='Fiscalizador',
                            y='Fiscalizaciones',
                            text='Fiscalizaciones',
                            color='Estado',
                            color_discrete_map={
                                "🟢 Cumple Meta": "#10B981",
                                "🟡 En Progreso": "#F59E0B",
                                "🔴 Bajo Meta": "#EF4444",
                            },
                            hover_data=['Meta Período', 'Prom. Semanal', 'Cumplimiento (%)']
                        )
                        fig.add_hline(
                            y=meta_por_fisc,
                            line_dash="dash",
                            line_color="#10B981",
                            annotation_text=f"Meta: {meta_por_fisc} ({META_SEMANAL_PACO}/sem)",
                            annotation_position="top right"
                        )
                        max_y_paco = max(ranking['Fiscalizaciones'].max(), meta_por_fisc) * 1.18
                        fig.update_traces(textposition="outside")
                        fig.update_layout(
                            xaxis_title="",
                            yaxis_title="N° Fiscalizaciones",
                            yaxis_range=[0, max_y_paco],
                            legend=dict(orientation="h", yanchor="bottom", y=1.02, xanchor="right", x=1, title_text=""),
                            margin=dict(l=10, r=10, t=35, b=10)
                        )
                        st.plotly_chart(fig, use_container_width=True)

                        with st.expander("📊 Ver detalle de cumplimiento de meta por fiscalizador"):
                            st.dataframe(ranking, use_container_width=True, hide_index=True)

                    col_top_fisc, col_top_incumple = st.columns(2)
                    with col_top_fisc:
                        st.subheader("📍 Top 3: Mayor Fiscalización")
                        if 'Sector fiscalizado' in df_paco_f.columns:
                            top3_fisc = df_paco_f['Sector fiscalizado'].value_counts().head(3).reset_index()
                            top3_fisc.columns = ['Sector', 'N° Registros']
                            st.dataframe(top3_fisc, use_container_width=True, hide_index=True)

                    with col_top_incumple:
                        st.subheader("⚠️ Top 3: Más Incumplimientos")
                        if 'Sector fiscalizado' in df_paco_f.columns and 'Cumple_Limpio' in df_paco_f.columns:
                            df_no_cumple_graf = df_paco_f[~df_paco_f["Cumple_Limpio"].isin(["SÍ", "SI", "CUMPLE", "OPERATIVO", "BUENO", ""])]
                            if len(df_no_cumple_graf) > 0:
                                top3_inc = df_no_cumple_graf['Sector fiscalizado'].value_counts().head(3).reset_index()
                                top3_inc.columns = ['Sector', 'N° Incumplimientos']
                                st.dataframe(top3_inc, use_container_width=True, hide_index=True)
                            else:
                                st.success("✅ Sin incumplimientos.")

                    st.divider()
                    st.subheader("📥 Exportación Rápida de Base de Datos PACO")
                    df_export = df_paco_f.drop(columns=['Fecha_Filtro', 'Fecha_Str', 'Cumple_Limpio'], errors='ignore')
                    cols_paco = ['ID_Pantalla'] + [c for c in df_export.columns if c != 'ID_Pantalla']
                    df_export = df_export[cols_paco]
                    csv_completo = df_export.to_csv(index=False).encode('utf-8-sig')
                    st.download_button(
                        label=f"Descargar Base PACO Filtrada (CSV — {len(df_export)} registros)",
                        data=csv_completo,
                        file_name=f"Base_Datos_PACO_{sufijo_archivo_paco}.csv",
                        mime="text/csv",
                        use_container_width=True
                    )

                with col_gestion:
                    tab_ficha, tab_incumple = st.tabs(["🔍 Ficha de Fiscalización", "🚨 Solo Incumplimientos"])
                    with tab_ficha:
                        st.write("Auditoría de registro individual:")
                        registro_sel = st.selectbox("Seleccione el registro:", df_paco_f['ID_Pantalla'].tolist())
                        if registro_sel:
                            fila = df_paco_f[df_paco_f['ID_Pantalla'] == registro_sel].iloc[0]
                            st.markdown(f"**Fecha:** {fila.get('Fecha', 'N/A')} {fila.get('Hora', '')}")
                            st.markdown(f"**Fiscalizador:** {fila.get('Fiscalizador', 'N/A')}")
                            st.markdown(f"**Sector:** {fila.get('Sector fiscalizado', 'N/A')} / {fila.get('Espigón', 'N/A')}")
                            st.markdown(f"**OT / Activo:** {fila.get('Numero de OT', 'N/A')} | {fila.get('Código del activo', 'N/A')}")
                            st.markdown(f"**Grupo de Trabajo:** {fila.get('Grupo de Trabajadores', 'N/A')}")
                            cumple_txt = fila.get('Cumple_Limpio', 'N/A')
                            color_cumple = "green" if cumple_txt in ["SÍ", "SI", "CUMPLE", "OPERATIVO", "BUENO"] else "red"
                            st.markdown(f"**¿Cumple?:** :{color_cumple}[**{cumple_txt}**]")
                            st.markdown(f"**Detalle Observación:** {fila.get('Detalle Observación', 'Sin observaciones')}")

                            st.divider()
                            st.markdown("**📄 Generar Anexo para Oficio (Formato Tipo AMB):**")
                            buffer_word = generar_informe_word(fila)
                            st.download_button(
                                label="Descargar Informe de Fiscalización (Word .docx)",
                                data=buffer_word,
                                file_name=f"Informe_FISC_{fila.get('Numero de OT', 'N_A')}.docx",
                                mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                                use_container_width=True
                            )

                    with tab_incumple:
                        st.write("Vista rápida de hallazgos que no cumplen el SLA:")
                        if "Cumple_Limpio" in df_paco_f.columns:
                            df_no_cumple = df_paco_f[~df_paco_f["Cumple_Limpio"].isin(["SÍ", "SI", "CUMPLE", "OPERATIVO", "BUENO", ""])].copy()
                            if len(df_no_cumple) > 0:
                                if 'Sector fiscalizado' in df_no_cumple.columns and 'Espigón' in df_no_cumple.columns:
                                    df_no_cumple['Localización'] = (
                                        df_no_cumple['Sector fiscalizado'].astype(str) + " - " + df_no_cumple['Espigón'].astype(str)
                                    )
                                else:
                                    df_no_cumple['Localización'] = df_no_cumple.get('Sector fiscalizado', 'N/A')

                                col_foto_paco = _buscar_columna(
                                    df_no_cumple.columns,
                                    ['registro fotografico', 'respaldo fotografico', 'evidencia', 'foto', 'imagen']
                                )
                                if col_foto_paco:
                                    df_no_cumple['Evidencia'] = df_no_cumple[col_foto_paco].apply(_extraer_primer_enlace)
                                else:
                                    df_no_cumple['Evidencia'] = df_no_cumple.apply(
                                        lambda r: _extraer_primer_enlace(_obtener_fotos_fila(r)), axis=1
                                    )
                                cols_validas = [c for c in ['Fecha', 'Localización', 'Detalle Observación', 'Evidencia'] if c in df_no_cumple.columns]
                                st.dataframe(
                                    df_no_cumple[cols_validas],
                                    use_container_width=True,
                                    hide_index=True,
                                    column_config={"Evidencia": st.column_config.LinkColumn("Evidencia Fotográfica", display_text="Ver Fotografía 📷")}
                                )
                            else:
                                st.success("✅ No hay incumplimientos registrados.")

                st.divider()

                st.subheader("📋 Registro PACO por Estado")

                if "Cumple_Limpio" in df_paco_f.columns:
                    df_hist_paco = df_paco_f.copy()
                    df_hist_paco["Estado_PACO"] = df_hist_paco["Cumple_Limpio"].replace(["", "NAN", "NONE"], "SIN ESTADO")
                    estados_paco = sorted(df_hist_paco["Estado_PACO"].dropna().unique().tolist())

                    estado_paco_sel = st.radio(
                        "Filtrar registro y descarga por Estado:",
                        options=["TODOS"] + estados_paco,
                        horizontal=True,
                        key="filtro_estado_paco"
                    )

                    if estado_paco_sel != "TODOS":
                        df_paco_tabla = df_hist_paco[df_hist_paco["Estado_PACO"] == estado_paco_sel].copy()
                        nombre_excel_paco = f"Fiscalizacion_PACO_{estado_paco_sel}_{sufijo_archivo_paco}.xlsx".replace(" ", "_")
                        texto_btn_paco = f"📥 Descargar Excel: Estado {estado_paco_sel} ({len(df_paco_tabla)} registros)"
                    else:
                        df_paco_tabla = df_hist_paco.copy()
                        nombre_excel_paco = f"Fiscalizacion_PACO_TODOS_{sufijo_archivo_paco}.xlsx"
                        texto_btn_paco = f"📥 Descargar Excel: Período Seleccionado ({len(df_paco_tabla)} registros)"
                else:
                    df_paco_tabla = df_paco_f.copy()
                    nombre_excel_paco = f"Fiscalizacion_PACO_TODOS_{sufijo_archivo_paco}.xlsx"
                    texto_btn_paco = f"📥 Descargar Excel: Período Seleccionado ({len(df_paco_tabla)} registros)"

                cols_ocultas_paco = ["Fecha_Filtro", "Fecha_Str", "Cumple_Limpio", "Estado_PACO"]
                df_paco_mostrar = df_paco_tabla.drop(
                    columns=[c for c in cols_ocultas_paco if c in df_paco_tabla.columns],
                    errors="ignore"
                )
                if "ID_Pantalla" in df_paco_mostrar.columns:
                    cols_orden = ["ID_Pantalla"] + [c for c in df_paco_mostrar.columns if c != "ID_Pantalla"]
                    df_paco_mostrar = df_paco_mostrar[cols_orden]

                if len(df_paco_mostrar) > 0:
                    st.dataframe(df_paco_mostrar, use_container_width=True, hide_index=True)

                    buffer_excel_paco = io.BytesIO()
                    with pd.ExcelWriter(buffer_excel_paco, engine="openpyxl") as writer:
                        df_paco_mostrar.to_excel(writer, index=False, sheet_name="Historico_PACO")
                    buffer_excel_paco.seek(0)

                    st.download_button(
                        label=texto_btn_paco,
                        data=buffer_excel_paco,
                        file_name=nombre_excel_paco,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_excel_paco"
                    )
                else:
                    st.info("No hay registros de fiscalización para el estado seleccionado.")

    except Exception as e:
        st.error(f"Error al procesar datos PACO: {e}")

# ==========================================
# MÓDULO 3: FISCALIZACIÓN DE EXTINTORES
# ==========================================
with tab_extintores:
    st.header("🧯 Módulo de Fiscalización de Extintores")
    try:
        df_ext = cargar_datos_extintores()

        if df_ext.empty:
            st.warning("La base de datos de Extintores se conectó correctamente, pero actualmente no tiene registros.")
        else:
            hoy_chile = pd.Timestamp.now(tz='America/Santiago')
            hoy_str = hoy_chile.strftime('%Y-%m-%d')

            if 'Fecha_Filtro' in df_ext.columns:
                df_ext['Fecha_Str'] = df_ext['Fecha_Filtro'].dt.strftime('%Y-%m-%d')
                fiscalizaciones_hoy_ext = len(df_ext[df_ext['Fecha_Str'] == hoy_str])
            else:
                fiscalizaciones_hoy_ext = 0

            total_ext = len(df_ext)
            if "Cumple_Limpio" in df_ext.columns:
                df_no_cumple_ext = df_ext[~df_ext["Cumple_Limpio"].isin(["SÍ", "SI", "CUMPLE", "OPERATIVO", "BUENO", ""])].copy()
                inc_total_ext = len(df_no_cumple_ext)
            else:
                df_no_cumple_ext = pd.DataFrame()
                inc_total_ext = 0

            c1, c2, c3, c4 = st.columns(4)
            c1.metric("📋 Total Registros (Extintores)", total_ext)
            c2.metric("📅 Fiscalizaciones Hoy", fiscalizaciones_hoy_ext)
            c3.metric("🚨 Total Incumplimientos", inc_total_ext)
            st.divider()

            col_top_sec, col_top_inc = st.columns(2)
            with col_top_sec:
                st.subheader("📍 Top 5: Sectores Fiscalizados")
                if 'Ingresa zona de fiscalización' in df_ext.columns:
                    top5_sec = df_ext['Ingresa zona de fiscalización'].value_counts().head(5).reset_index()
                    top5_sec.columns = ['Sector', 'N° Registros']
                    st.dataframe(top5_sec, use_container_width=True, hide_index=True)

            with col_top_inc:
                st.subheader("⚠️ Top 5: Sectores con Incumplimiento")
                if 'Ingresa zona de fiscalización' in df_ext.columns and not df_no_cumple_ext.empty:
                    top5_inc = df_no_cumple_ext['Ingresa zona de fiscalización'].value_counts().head(5).reset_index()
                    top5_inc.columns = ['Sector', 'N° Incumplimientos']
                    st.dataframe(top5_inc, use_container_width=True, hide_index=True)
                elif inc_total_ext == 0:
                    st.success("✅ Sin incumplimientos en extintores.")

            st.divider()
            st.subheader("🚨 Tabla de Gestión: Incumplimientos de Extintores")

            if not df_no_cumple_ext.empty:
                if 'Ingresa zona de fiscalización' in df_no_cumple_ext.columns and 'Ingresa espigón' in df_no_cumple_ext.columns:
                    df_no_cumple_ext['Localización'] = (
                        df_no_cumple_ext['Ingresa zona de fiscalización'].astype(str) + " - " + df_no_cumple_ext['Ingresa espigón'].astype(str)
                    )
                elif 'Ingresa zona de fiscalización' in df_no_cumple_ext.columns:
                    df_no_cumple_ext['Localización'] = df_no_cumple_ext['Ingresa zona de fiscalización']
                else:
                    df_no_cumple_ext['Localización'] = "N/A"

                col_foto_ext = next((c for c in df_no_cumple_ext.columns if "Respaldo fotográfico" in c), None)

                def extraer_enlace_ext(fotos_str):
                    return str(fotos_str).split(',')[0].strip() if pd.notna(fotos_str) and str(fotos_str).strip() else None

                if col_foto_ext:
                    df_no_cumple_ext['Evidencia'] = df_no_cumple_ext[col_foto_ext].apply(extraer_enlace_ext)
                else:
                    df_no_cumple_ext['Evidencia'] = None

                df_no_cumple_ext['Observación'] = df_no_cumple_ext.get('Observación', 'Sin observaciones')
                df_no_cumple_ext['Fecha'] = df_no_cumple_ext.get('Marca temporal', 'N/A')

                cols_validas_ext = [c for c in ['Fecha', 'Localización', 'Observación', 'Evidencia'] if c in df_no_cumple_ext.columns]
                st.dataframe(
                    df_no_cumple_ext[cols_validas_ext],
                    use_container_width=True,
                    hide_index=True,
                    column_config={"Evidencia": st.column_config.LinkColumn("Evidencia Fotográfica", display_text="Ver Fotografía 📷")}
                )

                st.divider()
                st.subheader("📄 Generar Anexo para Oficio (Formato Tipo AMB)")
                st.write("Seleccione el ID de un registro con incumplimiento para descargar su informe:")

                opciones_ext = df_no_cumple_ext['ID_Pantalla'].tolist()
                registro_ext_sel = st.selectbox("Seleccione el ID del Extintor:", opciones_ext)

                if registro_ext_sel:
                    fila_ext = df_no_cumple_ext[df_no_cumple_ext['ID_Pantalla'] == registro_ext_sel].iloc[0]
                    st.markdown(f"**Ubicación:** {fila_ext.get('Ingresa zona de fiscalización', 'N/A')} - {fila_ext.get('Ingresa espigón', 'N/A')}")
                    st.markdown(f"**Falla:** {fila_ext.get('Estado del sistema fiscalizado', 'N/A')}")

                    buffer_word_ext = generar_informe_word_extintor(fila_ext, col_foto_ext)
                    st.download_button(
                        label="Descargar Informe de Extintor (Word .docx)",
                        data=buffer_word_ext,
                        file_name=f"Informe_EXTINTOR_{registro_ext_sel}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True
                    )
            else:
                st.info("No hay hallazgos reprobados que gestionar.")

            st.write("")
            df_ext_export = df_ext.drop(columns=['Fecha_Filtro', 'Fecha_Str', 'Cumple_Limpio'], errors='ignore')
            cols_ext = ['ID_Pantalla'] + [c for c in df_ext_export.columns if c != 'ID_Pantalla']
            df_ext_export = df_ext_export[cols_ext]
            csv_ext = df_ext_export.to_csv(index=False).encode('utf-8-sig')
            st.download_button(
                label="📥 Descargar Base de Extintores Completa (CSV)",
                data=csv_ext,
                file_name=f"Base_Extintores_AMB_{hoy_str}.csv",
                mime="text/csv"
            )

    except Exception as e:
        st.error(f"Error en módulo Extintores: {e}")

# ==========================================
# MÓDULO 4: CONTROL MULTAS AMB
# ==========================================
with tab_multas:
    st.header("⚖️ Panel de Control de Multas (AMB)")
    try:
        df_multas = cargar_datos_multas()

        if df_multas.empty:
            st.warning("No hay datos en la base de multas o hubo un error al cargar.")
        else:
            if "Mes_Año" in df_multas.columns:
                meses_disponibles = sorted(df_multas["Mes_Año"].dropna().unique().tolist(), reverse=True)
                mes_sel = st.selectbox(
                    "📅 Consultar por Período Mensual (Año-Mes):",
                    ["Acumulado Histórico (Todos)"] + meses_disponibles
                )
                if mes_sel != "Acumulado Histórico (Todos)":
                    df_filtro_multas = df_multas[df_multas["Mes_Año"] == mes_sel].copy()
                else:
                    df_filtro_multas = df_multas.copy()
            else:
                st.warning("No se encontró una columna de Fecha para crear el filtro mensual.")
                mes_sel = "Histórico"
                df_filtro_multas = df_multas.copy()

            st.subheader(f"Resumen del Estado Contractual: {mes_sel}")

            estados_serie = df_filtro_multas["Estado_Limpio"]
            propuestas = len(df_filtro_multas[estados_serie.str.contains("PROPUEST", na=False)])
            cursadas = len(df_filtro_multas[estados_serie.str.contains("CURSAD", na=False)])
            pagadas = len(df_filtro_multas[estados_serie.str.contains("PAGAD", na=False)])
            suspendidas = len(df_filtro_multas[estados_serie.str.contains("SUSPEND|RECLAM|DESIST", na=False)])

            es_pagada = estados_serie.str.contains("PAGAD", na=False)
            es_reclamada = df_filtro_multas["Tiene_Reclamacion"] | estados_serie.str.contains("RECLAM", na=False)
            es_en_proceso = estados_serie.str.contains("PROPUEST|CURSAD", na=False)

            total_pagado = df_filtro_multas[es_pagada]["Monto_Numerico"].sum()
            total_pagado_reclamo = df_filtro_multas[es_pagada & es_reclamada]["Monto_Numerico"].sum()
            cant_pagado_reclamo = len(df_filtro_multas[es_pagada & es_reclamada])
            total_en_proceso = df_filtro_multas[es_en_proceso]["Monto_Numerico"].sum()

            col1, col2, col3, col4 = st.columns(4)
            col1.metric("📝 Propuestas", propuestas)
            col2.metric("📩 Cursadas", cursadas)
            col3.metric("⛔ Suspendidas / Otros", suspendidas)
            col4.metric("✅ Pagadas", pagadas)

            st.divider()

            col_graf, col_finanzas = st.columns([2, 1.5])

            with col_graf:
                st.write("**Distribución de Multas por Estado (%)**")
                if len(df_filtro_multas) > 0:
                    estado_counts = df_filtro_multas["Estado_Limpio"].value_counts().reset_index()
                    estado_counts.columns = ["Estado", "Cantidad"]
                    color_map = {
                        "PAGADA": "#00CC96",
                        "PROPUESTA": "#636EFA",
                        "CURSADA": "#FFA15A",
                        "SUSPENDIDA": "#EF553B",
                        "DESISTIDA": "#AB63FA"
                    }

                    fig_multas = px.pie(
                        estado_counts,
                        values="Cantidad",
                        names="Estado",
                        hole=0.4,
                        color="Estado",
                        color_discrete_map=color_map
                    )
                    fig_multas.update_traces(textposition='inside', textinfo='percent+label')
                    fig_multas.update_layout(showlegend=False, margin=dict(l=10, r=10, t=20, b=10))
                    st.plotly_chart(fig_multas, use_container_width=True)
                else:
                    st.info("No hay datos suficientes para graficar.")

            with col_finanzas:
                st.write("**Resumen Financiero (En UTM)**")
                st.markdown(f"""
                <div style="padding: 15px; border-radius: 10px; background-color: #1E293B; margin-bottom: 12px; text-align: center; border-left: 5px solid #00CC96;">
                    <h4 style="margin: 0; color: #00CC96;">Total UTM Pagadas</h4>
                    <h2 style="margin: 5px 0 0 0; color: white;">{total_pagado:,.2f} UTM</h2>
                </div>

                <div style="padding: 15px; border-radius: 10px; background-color: #2D1E2F; margin-bottom: 12px; text-align: center; border-left: 5px solid #AB63FA;">
                    <h4 style="margin: 0; color: #D6A2E8;">Pagadas con Reclamación ({cant_pagado_reclamo})</h4>
                    <h2 style="margin: 5px 0 0 0; color: white;">{total_pagado_reclamo:,.2f} UTM</h2>
                </div>

                <div style="padding: 15px; border-radius: 10px; background-color: #334155; text-align: center; border-left: 5px solid #FFA15A;">
                    <h4 style="margin: 0; color: #FFA15A;">UTM en Trámite (Propuestas + Cursadas)</h4>
                    <h2 style="margin: 5px 0 0 0; color: white;">{total_en_proceso:,.2f} UTM</h2>
                </div>
                """, unsafe_allow_html=True)

            with st.expander("🔍 Auditar suma de UTM por Estado"):
                resumen_auditoria = (
                    df_filtro_multas.groupby("Estado_Limpio", as_index=False)
                    .agg(Cantidad=("Monto_Numerico", "count"), Total_UTM=("Monto_Numerico", "sum"))
                    .sort_values("Total_UTM", ascending=False)
                )
                st.dataframe(resumen_auditoria, use_container_width=True, hide_index=True)

            st.divider()

            st.subheader("📋 Detalle de Multas por Estado")

            estados_unicos = sorted(df_filtro_multas["Estado_Limpio"].dropna().unique().tolist())
            estado_seleccionado = st.radio(
                "Filtrar tabla y descargas por Estado:",
                options=["TODOS"] + estados_unicos,
                horizontal=True,
                key="filtro_estado_multas"
            )

            if estado_seleccionado != "TODOS":
                df_tabla = df_filtro_multas[df_filtro_multas["Estado_Limpio"] == estado_seleccionado].copy()
                nombre_archivo_excel = f"Multas_AMB_{estado_seleccionado}_{mes_sel}.xlsx".replace(" ", "_")
                nombre_archivo_word = f"Informe_Multas_AMB_{estado_seleccionado}_{mes_sel}.docx".replace(" ", "_")
                texto_boton_excel = f"📥 Descargar Excel: Estado {estado_seleccionado} ({len(df_tabla)} registros)"
            else:
                df_tabla = df_filtro_multas.copy()
                nombre_archivo_excel = f"Multas_AMB_TODOS_{mes_sel}.xlsx".replace(" ", "_")
                nombre_archivo_word = f"Informe_Multas_AMB_TODOS_{mes_sel}.docx".replace(" ", "_")
                texto_boton_excel = f"📥 Descargar Excel: Listado Completo ({len(df_tabla)} registros)"

            columnas_ocultas = ["Fecha_Real", "Mes_Año", "Estado_Limpio", "Monto_Numerico", "Tiene_Reclamacion", "Ord_Notif_Multa", "Fecha_Notif_Real"]
            df_mostrar = df_tabla.drop(columns=[col for col in columnas_ocultas if col in df_tabla.columns], errors='ignore')

            if len(df_mostrar) > 0:
                st.dataframe(df_mostrar, use_container_width=True, hide_index=True)

                col_dl1, col_dl2 = st.columns(2)
                with col_dl1:
                    buffer_excel = io.BytesIO()
                    with pd.ExcelWriter(buffer_excel, engine='openpyxl') as writer:
                        df_mostrar.to_excel(writer, index=False, sheet_name='Detalle_Multas')
                    buffer_excel.seek(0)

                    st.download_button(
                        label=texto_boton_excel,
                        data=buffer_excel,
                        file_name=nombre_archivo_excel,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_excel_multas"
                    )

                with col_dl2:
                    buffer_word_multas = generar_informe_word_multas(
                        mes_sel, estado_seleccionado, df_tabla,
                        total_pagado, total_pagado_reclamo, cant_pagado_reclamo, total_en_proceso
                    )
                    st.download_button(
                        label="📄 Descargar Informe Ejecutivo de Multas (Word .docx)",
                        data=buffer_word_multas,
                        file_name=nombre_archivo_word,
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                        key="btn_word_multas"
                    )
            else:
                st.info("No hay multas registradas para el filtro consultado.")

            st.divider()

            # --- MONITOR Y ENVÍO DE ALERTAS DE PLAZOS (20 Y 30 DÍAS DESDE NOTIFICACIÓN) ---
            st.subheader("🔔 Alertas de Plazos por Fecha de Notificación (20 y 30 días)")
            hoy_multas_dt = pd.Timestamp.now(tz="America/Santiago").date()
            hoy_multas_str = hoy_multas_dt.strftime("%d/%m/%Y")
            df_alertas_all = _construir_tabla_alertas_multas(df_multas, hoy_date=hoy_multas_dt)

            if df_alertas_all.empty:
                st.info("No se encontraron multas pendientes de pago con fecha válida en 'ORD/LOD NOTIFICA MULTA' / 'FECHA ORD/LOD'.")
            else:
                cnt_al1 = int(df_alertas_all["_cod_alerta"].isin(["ALERTA_1_3D", "ALERTA_1_2D"]).sum())
                cnt_al2 = int((df_alertas_all["_cod_alerta"] == "ALERTA_2_1D").sum())
                cnt_al3 = int((df_alertas_all["_cod_alerta"] == "ALERTA_3_HOY").sum())
                cnt_venc = int((df_alertas_all["_cod_alerta"] == "VENCIDA").sum())

                a1, a2, a3, a4 = st.columns(4)
                a1.metric("🟡 1ª Alerta: Reitero 20d (3 y 2d antes)", cnt_al1)
                a2.metric("🔴 2ª Alerta: Pre-Pago (1d antes)", cnt_al2)
                a3.metric("🚨 3ª Alerta: Cumplimiento Pago (Hoy)", cnt_al3)
                a4.metric("⛔ Plazo Pago Vencido (>30d)", cnt_venc)

                vista_alertas = st.radio(
                    "Mostrar registros de plazos:",
                    options=[
                        "Solo alertas activas hoy (1ª, 2ª y 3ª)",
                        "Alertas de hoy + Vencidas (>30 días)",
                        "Todas las multas notificadas pendientes de pago",
                    ],
                    horizontal=True,
                    key="vista_alertas_multas"
                )

                if vista_alertas == "Solo alertas activas hoy (1ª, 2ª y 3ª)":
                    df_al_mostrar = df_alertas_all[df_alertas_all["_disparar_hoy"]].copy()
                elif vista_alertas == "Alertas de hoy + Vencidas (>30 días)":
                    df_al_mostrar = df_alertas_all[
                        df_alertas_all["_disparar_hoy"] | (df_alertas_all["_cod_alerta"] == "VENCIDA")
                    ].copy()
                else:
                    df_al_mostrar = df_alertas_all.copy()

                cols_oc_al = ["_prioridad", "_cod_alerta", "_disparar_hoy"]
                if not df_al_mostrar.empty:
                    st.dataframe(
                        df_al_mostrar.drop(columns=cols_oc_al, errors="ignore"),
                        use_container_width=True,
                        hide_index=True
                    )
                else:
                    st.success(f"✅ Al {hoy_multas_str} no hay alertas programadas para envío en esta categoría.")

                with st.expander("📧 Configurar destinatarios y enviar alertas por correo", expanded=(cnt_al1 + cnt_al2 + cnt_al3 > 0)):
                    dest_default = ""
                    if "email_alerts" in st.secrets:
                        dest_default = str(st.secrets["email_alerts"].get("destinatarios", "")).strip()

                    dest_txt = st.text_area(
                        "Correos destinatarios (separados por coma o salto de línea):",
                        value=dest_default,
                        placeholder="ejemplo1@creaxxion.cl, ejemplo2@mop.gov.cl",
                        height=70,
                        key="dest_alertas_multas"
                    )
                    incluir_vencidas = st.checkbox(
                        "Incluir también multas con plazo de pago vencido (>30 días) en el correo",
                        value=False,
                        key="chk_incluir_venc_multas"
                    )

                    if incluir_vencidas:
                        df_para_correo = df_alertas_all[
                            df_alertas_all["_disparar_hoy"] | (df_alertas_all["_cod_alerta"] == "VENCIDA")
                        ].copy()
                    else:
                        df_para_correo = df_alertas_all[df_alertas_all["_disparar_hoy"]].copy()

                    asunto_correo = f"[AMB Multas] Alertas de Plazos 20/30 días — {hoy_multas_str} ({len(df_para_correo)} multas)"

                    if not df_para_correo.empty:
                        html_preview = _construir_html_correo_multas(df_para_correo, hoy_multas_str)
                        if st.checkbox("👁️ Ver vista previa del correo antes de enviar", value=False, key="chk_preview_mail_multas"):
                            st.markdown(f"**Asunto:** {asunto_correo}")
                            components.html(html_preview, height=340, scrolling=True)

                        if st.button(
                            f"📧 Enviar Correo de Alertas Ahora ({len(df_para_correo)} multas)",
                            type="primary",
                            use_container_width=True,
                            key="btn_enviar_alertas_multas"
                        ):
                            dest_lista = [
                                d.strip() for d in re.split(r"[,;\n]+", dest_txt) if "@" in d.strip()
                            ]
                            if not dest_lista:
                                st.warning("Ingresa al menos un correo destinatario válido.")
                            else:
                                try:
                                    enviar_correo_alertas_multas(dest_lista, asunto_correo, html_preview)
                                    st.success(f"✅ Alerta enviada correctamente a: {', '.join(dest_lista)}")
                                except Exception as err_mail:
                                    st.error(f"No se pudo enviar el correo: {err_mail}")
                    else:
                        st.info("No hay multas con alerta activa hoy para enviar por correo.")

    except Exception as e:
        st.error(f"Error en el módulo de Multas: {e}")

# ==========================================
# MÓDULO 5: CONTROL CORRESPONDENCIA
# ==========================================
with tab_correspondencia:
    st.header("✉️ Panel de Control de Correspondencia")
    try:
        df_corr = cargar_datos_correspondencia()

        if df_corr.empty:
            st.warning("La base de Correspondencia se conectó correctamente, pero actualmente no tiene registros.")
        else:
            col_f_mes, col_f_sem = st.columns(2)
            with col_f_mes:
                if "Mes_Año" in df_corr.columns:
                    meses_corr = sorted(df_corr["Mes_Año"].dropna().unique().tolist(), reverse=True)
                    mes_corr_sel = st.selectbox(
                        "📅 Consultar por Período Mensual (Año-Mes):",
                        ["Acumulado Histórico (Todos)"] + meses_corr,
                        key="mes_correspondencia"
                    )
                    if mes_corr_sel != "Acumulado Histórico (Todos)":
                        df_corr_filt = df_corr[df_corr["Mes_Año"] == mes_corr_sel].copy()
                    else:
                        df_corr_filt = df_corr.copy()
                else:
                    mes_corr_sel = "Histórico"
                    df_corr_filt = df_corr.copy()

            with col_f_sem:
                if "Semana" in df_corr_filt.columns:
                    semanas_corr = sorted(df_corr_filt["Semana"].dropna().unique().tolist(), reverse=True)
                    sem_corr_sel = st.selectbox(
                        "📆 Filtrar por Semana:",
                        ["Todas las semanas"] + semanas_corr,
                        key="sem_correspondencia"
                    )
                    if sem_corr_sel != "Todas las semanas":
                        df_corr_filt = df_corr_filt[df_corr_filt["Semana"] == sem_corr_sel].copy()
                else:
                    sem_corr_sel = "Todas las semanas"

            periodo_corr_txt = f"{mes_corr_sel} | {sem_corr_sel}" if sem_corr_sel != "Todas las semanas" else mes_corr_sel
            etiqueta_archivo = (
                sem_corr_sel.split(" ")[0] if sem_corr_sel != "Todas las semanas" else mes_corr_sel
            ).replace(" ", "_")

            total_corr = len(df_corr_filt)
            con_ordinario = len(df_corr_filt[df_corr_filt["Estado_Corr"] == "CON ORDINARIO"])
            pendientes_ord = len(df_corr_filt[df_corr_filt["Estado_Corr"] == "PENDIENTE"])
            total_areas = df_corr_filt["AREA"].replace("", pd.NA).dropna().nunique() if "AREA" in df_corr_filt.columns else 0

            k1, k2, k3, k4 = st.columns(4)
            k1.metric("📨 Total Correspondencia", total_corr)
            k2.metric("✅ Con N° Ordinario", con_ordinario)
            k3.metric("⏳ Pendientes de Ordinario", pendientes_ord)
            k4.metric("🏢 Áreas Involucradas", total_areas)
            st.divider()

            g1, g2 = st.columns(2)
            with g1:
                st.subheader("🏢 Documentos por Área")
                if "AREA" in df_corr_filt.columns and len(df_corr_filt) > 0:
                    conteo_area = df_corr_filt["AREA"].replace("", "SIN ÁREA").value_counts().reset_index()
                    conteo_area.columns = ["Área", "Cantidad"]
                    fig_area = px.bar(
                        conteo_area, x="Área", y="Cantidad", text_auto=True,
                        color="Cantidad", color_continuous_scale="Blues"
                    )
                    fig_area.update_layout(
                        xaxis_title="",
                        yaxis_title="N° Documentos",
                        coloraxis_showscale=False,
                        margin=dict(l=10, r=10, t=20, b=10)
                    )
                    st.plotly_chart(fig_area, use_container_width=True)

            with g2:
                st.subheader("👤 Carga por Profesional")
                if "PROFESIONAL" in df_corr_filt.columns and len(df_corr_filt) > 0:
                    conteo_prof = df_corr_filt["PROFESIONAL"].replace("", "SIN ASIGNAR").value_counts().reset_index()
                    conteo_prof.columns = ["Profesional", "Cantidad"]
                    fig_prof = px.bar(
                        conteo_prof, x="Cantidad", y="Profesional", orientation="h", text_auto=True,
                        color="Cantidad", color_continuous_scale="Teal"
                    )
                    fig_prof.update_layout(
                        xaxis_title="N° Documentos",
                        yaxis_title="",
                        coloraxis_showscale=False,
                        margin=dict(l=10, r=10, t=20, b=10)
                    )
                    st.plotly_chart(fig_prof, use_container_width=True)

            st.divider()

            st.subheader("📋 Registro Detallado de Correspondencia")

            f1, f2, f3 = st.columns(3)
            with f1:
                areas_disp = sorted(df_corr_filt["AREA"].replace("", "SIN ÁREA").unique().tolist()) if "AREA" in df_corr_filt.columns else []
                area_sel = st.selectbox("Filtrar por Área:", ["TODAS"] + areas_disp, key="filtro_area_corr")
            with f2:
                profs_disp = sorted(df_corr_filt["PROFESIONAL"].replace("", "SIN ASIGNAR").unique().tolist()) if "PROFESIONAL" in df_corr_filt.columns else []
                prof_sel = st.selectbox("Filtrar por Profesional:", ["TODOS"] + profs_disp, key="filtro_prof_corr")
            with f3:
                busqueda = st.text_input("Buscar por BO, Materia o N° Ordinario:", "", key="busqueda_corr")

            estado_corr_sel = st.radio(
                "Filtrar por Estado de Tramitación:",
                options=["TODOS", "CON ORDINARIO", "PENDIENTE"],
                horizontal=True,
                key="filtro_estado_corr"
            )

            df_corr_tabla = df_corr_filt.copy()
            if area_sel != "TODAS" and "AREA" in df_corr_tabla.columns:
                df_corr_tabla = df_corr_tabla[df_corr_tabla["AREA"].replace("", "SIN ÁREA") == area_sel]
            if prof_sel != "TODOS" and "PROFESIONAL" in df_corr_tabla.columns:
                df_corr_tabla = df_corr_tabla[df_corr_tabla["PROFESIONAL"].replace("", "SIN ASIGNAR") == prof_sel]
            if estado_corr_sel != "TODOS":
                df_corr_tabla = df_corr_tabla[df_corr_tabla["Estado_Corr"] == estado_corr_sel]
            if busqueda.strip():
                texto = busqueda.strip().lower()
                mask = df_corr_tabla.astype(str).apply(lambda col: col.str.lower().str.contains(texto, na=False)).any(axis=1)
                df_corr_tabla = df_corr_tabla[mask]

            cols_ocultas_corr = ["Fecha_Real", "Mes_Año", "Semana", "Estado_Corr"]
            df_corr_mostrar = df_corr_tabla.drop(columns=[c for c in cols_ocultas_corr if c in df_corr_tabla.columns], errors="ignore")

            if len(df_corr_mostrar) > 0:
                st.dataframe(df_corr_mostrar, use_container_width=True, hide_index=True)

                c_dl1, c_dl2 = st.columns(2)
                with c_dl1:
                    buffer_excel_corr = io.BytesIO()
                    with pd.ExcelWriter(buffer_excel_corr, engine="openpyxl") as writer:
                        df_corr_mostrar.to_excel(writer, index=False, sheet_name="Correspondencia")
                    buffer_excel_corr.seek(0)

                    st.download_button(
                        label=f"📥 Descargar Excel ({len(df_corr_mostrar)} registros)",
                        data=buffer_excel_corr,
                        file_name=f"Control_Correspondencia_{estado_corr_sel}_{etiqueta_archivo}.xlsx".replace(" ", "_"),
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                        key="btn_excel_corr"
                    )

                with c_dl2:
                    buffer_word_corr = generar_informe_word_correspondencia(
                        periodo_corr_txt, estado_corr_sel, area_sel, df_corr_tabla
                    )
                    st.download_button(
                        label="📄 Descargar Informe Ejecutivo (Word .docx)",
                        data=buffer_word_corr,
                        file_name=f"Informe_Correspondencia_{etiqueta_archivo}.docx".replace(" ", "_"),
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True,
                        key="btn_word_corr"
                    )
            else:
                st.info("No hay registros de correspondencia para los filtros seleccionados.")

    except Exception as e:
        st.error(f"Error en el módulo de Correspondencia: {e}")
