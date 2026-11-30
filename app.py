import os
import io
import base64
import requests
import streamlit as st
import pandas as pd
import plotly.express as px
import gspread
from google.oauth2.service_account import Credentials
from google.auth.transport.requests import AuthorizedSession
from PIL import Image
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

# ==========================================
# RUTAS, AUTENTICACIÓN CLOUD/LOCAL Y LOGOS
# ==========================================
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
RUTA_CREDENCIALES = os.path.join(BASE_DIR, "credenciales.json")
RUTA_LOGO_DASHBOARD = os.path.join(BASE_DIR, "Logo Creaxxion.png")   # <--- Logo exclusivo del Dashboard
RUTA_LOGO_ENCABEZADO = os.path.join(BASE_DIR, "logo_encabezado.png")  # <--- Logo exclusivo de reportes Word
RUTA_PIE_PAGINA = os.path.join(BASE_DIR, "pie_pagina.png")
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

def _insertar_evidencia_fotografica(celda_foto, fotos_raw):
    p_foto = celda_foto.paragraphs[0]
    _aplicar_fuente(p_foto.add_run("EVIDENCIA FOTOGRÁFICA\n"), negrita=True)

    if pd.notna(fotos_raw) and "drive.google.com" in str(fotos_raw):
        lista_fotos = str(fotos_raw).split(',')
        creds = _obtener_credenciales_drive()
        session = AuthorizedSession(creds)

        for i, link in enumerate(lista_fotos):
            link = link.strip()
            if i > 0:
                p_foto = celda_foto.add_paragraph()
            try:
                if "id=" in link:
                    file_id = link.split("id=")[-1].split("&")[0]
                elif "/d/" in link:
                    file_id = link.split("/d/")[1].split("/")[0]
                else:
                    file_id = None

                if file_id:
                    url_api = f"https://www.googleapis.com/drive/v3/files/{file_id}?alt=media"
                    respuesta = session.get(url_api, timeout=20)

                    if respuesta.status_code != 200 or "text/html" in respuesta.headers.get("Content-Type", ""):
                        respuesta = requests.get(f"https://drive.google.com/uc?export=download&id={file_id}", timeout=20)

                    if respuesta.status_code == 200 and "text/html" not in respuesta.headers.get("Content-Type", ""):
                        img = Image.open(io.BytesIO(respuesta.content))
                        if img.mode in ("RGBA", "P"):
                            img = img.convert("RGB")
                        img_bytes = io.BytesIO()
                        img.save(img_bytes, format="JPEG", quality=85)
                        img_bytes.seek(0)

                        run_foto = p_foto.add_run()
                        run_foto.add_picture(img_bytes, width=Inches(2.8))
                    else:
                        _aplicar_fuente(p_foto.add_run(f"\n(Sin permiso de acceso en Drive. Link: {link})"))
                else:
                    _aplicar_fuente(p_foto.add_run(f"\n(Link no reconocido: {link})"))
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

    return df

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

# --- 5. RESUMEN AMB (PASAJEROS Y MANO DE OBRA) ---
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
def _leer_hoja_resumen_amb(nombre_hoja):
    try:
        gc = _obtener_cliente_gspread()
        sh = gc.open_by_key(ID_RESUMEN_AMB)
        worksheet = sh.worksheet(nombre_hoja)
        datos_crudos = worksheet.get_all_values()
        if not datos_crudos or len(datos_crudos) < 2:
            return pd.DataFrame()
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

# ==========================================
# FUNCIONES GENERADORAS DE INFORMES WORD
# ==========================================

def generar_informe_word(fila):
    doc = _crear_documento_base('Informe de Fiscalización en Terreno - AIF Aeropuerto AMB.')

    _agregar_titulo_seccion(doc, '1. Antecedentes Generales')
    fecha_txt = str(fila.get('Fecha', 'N/A')).replace('0:00:00', '').strip()
    hora_txt = str(fila.get('Hora', '')).replace('0:00:00', '').strip()
    _agregar_tabla_antecedentes(doc, [
        ("ID de Registro", fila.get('ID_Pantalla', 'N/A')),
        ("Fecha y Hora", f"{fecha_txt} {hora_txt}".strip()),
        ("Inspector AIF", fila.get('Fiscalizador', 'N/A')),
    ])

    _agregar_titulo_seccion(doc, '2. Detalle del Hallazgo y Evidencia')
    tabla2 = doc.add_table(rows=1, cols=2)
    tabla2.style = 'Table Grid'
    tabla2.autofit = False
    tabla2.cell(0, 0).width = Cm(7.62)
    tabla2.cell(0, 1).width = Cm(7.62)

    _agregar_bloque_campos(tabla2.cell(0, 0), [
        ("UBICACIÓN Y ACTIVO", [
            ("Sector / Espigón", f"{fila.get('Sector fiscalizado', 'N/A')} / {fila.get('Espigón', '')}"),
            ("OT", fila.get('Numero de OT', 'N/A')),
            ("Activo", fila.get('Código del activo', '')),
            ("Grupo", fila.get('Grupo de Trabajadores', '')),
        ]),
        ("HALLAZGO CONTRACTUAL", [
            ("Estado (SLA)", fila.get('Cumple_Limpio', 'N/A')),
            ("Detalle", fila.get('Detalle Observación', 'Sin observaciones')),
        ]),
    ])

    fotos_raw = fila.get('Registro Fotográfico (hasta 10 fotografias)', '')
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

    fotos_raw = fila.get(col_foto, '') if col_foto else ''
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

# ==========================================
# CREACIÓN DE MÓDULOS PRINCIPALES (RESUMEN AMB PRIMERO)
# ==========================================
tab_resumen_amb, tab_paco, tab_extintores, tab_multas, tab_correspondencia = st.tabs([
    "📊 Resumen AMB",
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

    subtab_pax, subtab_mo = st.tabs([
        "🛫 Pasajeros Embarcados (DGAC)",
        "👷 Evolutivo Mano de Obra"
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

                # --- DOBLE FILTRO: AÑO Y MES ---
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

                # --- BLOQUE KPI: TOTAL HISTÓRICO / PERÍODO FILTRADO ---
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
                        tot_mo_sem = df_mo_filt["M.O SEMICAL
