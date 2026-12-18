import math
import unicodedata
from io import BytesIO
from datetime import datetime
from xml.sax.saxutils import escape

import altair as alt
import pandas as pd
import requests
import streamlit as st
from PIL import Image as PILImage, ImageOps

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import letter
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import cm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.platypus import (
    BaseDocTemplate,
    Flowable,
    Frame,
    Image as RLImage,
    KeepTogether,
    NextPageTemplate,
    PageTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
)


# =========================================================
# CONFIGURACIÓN
# =========================================================

st.set_page_config(
    page_title="Generador EOD OXXO",
    page_icon="🟥",
    layout="wide"
)

# =========================================================
# COLORES (inspirados en OXXO)
# =========================================================

HEX_ROJO = "#D71920"
HEX_ROJO_OSCURO = "#A9151B"
HEX_AMARILLO = "#FFC72C"
HEX_AZUL = "#26384A"
HEX_GRIS_CLARO = "#F2F4F7"
HEX_GRIS = "#8B929B"
HEX_TEXTO = "#252525"

ROJO = colors.HexColor(HEX_ROJO)
ROJO_OSCURO = colors.HexColor(HEX_ROJO_OSCURO)
AMARILLO = colors.HexColor(HEX_AMARILLO)
AZUL = colors.HexColor(HEX_AZUL)
BLANCO = colors.HexColor("#FFFFFF")
AMARILLO_SUAVE = colors.HexColor("#FFF6DB")
TEXTO = colors.HexColor(HEX_TEXTO)
GRIS = colors.HexColor(HEX_GRIS)
GRIS_SUAVE = colors.HexColor(HEX_GRIS_CLARO)
GRIS_LINEA = colors.HexColor("#E3E7EC")
NARANJA = AZUL  # segundo color de las listas


# ---------------------------------------------------------
# Tipografía Montserrat (títulos y cifras). Se descarga sola
# la primera vez; si no hay internet se usa Helvetica.
# ---------------------------------------------------------

def registrar_montserrat():
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    import os, tempfile
    base = "https://raw.githubusercontent.com/JulietaUla/Montserrat/master/fonts/ttf/"
    nombres = {}
    for peso in ("Bold", "ExtraBold", "SemiBold"):
        ruta = os.path.join(tempfile.gettempdir(), f"Montserrat-{peso}.ttf")
        try:
            if not os.path.exists(ruta) or os.path.getsize(ruta) < 100000:
                r = requests.get(base + f"Montserrat-{peso}.ttf", timeout=15)
                r.raise_for_status()
                with open(ruta, "wb") as f:
                    f.write(r.content)
            pdfmetrics.registerFont(TTFont(f"Montserrat-{peso}", ruta))
            nombres[peso] = f"Montserrat-{peso}"
        except Exception:
            nombres[peso] = "Helvetica-Bold"
    return nombres["Bold"], nombres["ExtraBold"], nombres["SemiBold"]


F_NEGRITA, F_EXTRA, F_SEMI = registrar_montserrat()


def leer_logo():
    """Logo de OXXO: cualquier imagen junto a app.py cuyo nombre tenga la palabra 'logo'."""
    import os
    carpeta = os.path.dirname(os.path.abspath(__file__))
    for nombre in sorted(os.listdir(carpeta)):
        if "logo" in nombre.lower() and nombre.lower().endswith((".png", ".jpg", ".jpeg")):
            with open(os.path.join(carpeta, nombre), "rb") as f:
                return f.read()
    return None

st.markdown(f"""
<style>
@import url('https://fonts.googleapis.com/css2?family=Montserrat:wght@600;700;800&family=Inter:wght@400;600&display=swap');
.stApp {{ background: #FFFFFF; }}
html, body, [class*="css"], .stMarkdown, p, label {{ font-family: 'Inter', Arial, sans-serif; color: {HEX_TEXTO}; }}
h1 {{ font-family: 'Montserrat', sans-serif !important; font-weight: 800 !important; color: {HEX_ROJO} !important; }}
h2, h3 {{ font-family: 'Montserrat', sans-serif !important; font-weight: 600 !important; color: {HEX_AZUL} !important; }}
h2 {{ margin-top: 1.6rem; padding-bottom: .35rem; border-bottom: 1px solid #E3E7EC; }}
h2::before {{ content: ""; display: inline-block; width: 5px; height: 22px; border-radius: 3px;
             background: {HEX_ROJO}; margin-right: 10px; vertical-align: -3px; }}
[data-testid="stMetric"] {{ background: #FFFFFF; border: 1px solid #E3E7EC; border-radius: 12px;
                            padding: 14px 18px; box-shadow: 0 2px 8px rgba(38,56,74,0.06); }}
[data-testid="stMetricValue"] {{ color: {HEX_ROJO}; font-family: 'Montserrat', sans-serif; font-weight: 700; }}
[data-testid="stMetricLabel"] p {{ color: {HEX_GRIS}; }}
.stButton button, .stDownloadButton button {{ background: {HEX_ROJO}; color: white; border: 0;
                                              border-radius: 8px; padding: .5rem 1.4rem; font-weight: 600; }}
.stButton button:hover, .stDownloadButton button:hover {{ background: {HEX_ROJO_OSCURO}; color: white; }}
[data-testid="stSidebar"] {{ background: {HEX_GRIS_CLARO}; }}
</style>
""", unsafe_allow_html=True)




# =========================================================
# FUNCIONES DE DATOS
# =========================================================

def normalizar_texto(texto):
    """Quita mayúsculas, espacios y signos para comparar nombres de columnas."""
    if texto is None:
        return ""
    texto = str(texto).strip().lower()
    for caracter in [" ", "_", "-", "?", "¿", "!", "¡", ".", ",",
                     ";", ":", "(", ")", "[", "]"]:
        texto = texto.replace(caracter, "")
    return texto


def buscar_columna(df, nombres):
    columnas = {normalizar_texto(c): c for c in df.columns}
    for nombre in nombres:
        clave = normalizar_texto(nombre)
        if clave in columnas:
            return columnas[clave]
    return None


def porcentaje(cantidad, total):
    if total == 0:
        return 0
    return round((cantidad / total) * 100)


def bonito(valor):
    """'TRANSPORTE PÚBLICO' -> 'Transporte público'."""
    valor = str(valor).strip()
    if valor.isupper():
        return valor.capitalize()
    return valor


def limpiar_serie(serie):
    datos = serie.dropna().astype(str).str.strip()
    return datos[(datos != "") & (datos.str.lower() != "nan")]


def tabla_desde_conteo(conteo):
    total = conteo.sum()
    tabla = conteo.reset_index()
    tabla.columns = ["Respuesta", "Cantidad"]
    tabla["Respuesta"] = tabla["Respuesta"].astype(str)
    tabla["%"] = tabla["Cantidad"].apply(lambda x: porcentaje(x, total))
    return tabla


def tabla_vacia():
    return pd.DataFrame(columns=["Respuesta", "Cantidad", "%"])


def tabla_frecuencia(df, columna, orden=None):
    """
    Cuenta las respuestas de una columna.
    Si se pasa 'orden', respeta ese orden (útil para escalas como 1..5).
    """
    if columna is None or columna not in df.columns:
        return tabla_vacia()

    datos = limpiar_serie(df[columna])
    if len(datos) == 0:
        return tabla_vacia()

    conteo = datos.value_counts()

    if orden is not None:
        conteo = conteo.reindex(
            [o for o in orden if o in conteo.index]
            + [i for i in conteo.index if i not in orden]
        )

    conteo.index = [bonito(i) for i in conteo.index]
    conteo = conteo.groupby(level=0, sort=False).sum()

    return tabla_desde_conteo(conteo)


# ---------------------------------------------------------
# Competidores: unifica nombres escritos de forma distinta
# (D1 / d1 / "D1 ", Carrulla / Carulla, Tostao / Tostado...)
# ---------------------------------------------------------

ALIAS_COMPETIDORES = {
    "carrulla": "carulla",
    "tostao": "tostado",
    "farmato": "farmatodo",
    "fsrmatodo": "farmatodo",
    "ambulante": "ambulantes",
    "tiendita de barrio": "tienda de barrio",
    "tienda barrio": "tienda de barrio",
    "olimpica": "olimpica",
}


def clave_competidor(texto):
    t = unicodedata.normalize("NFKD", str(texto))
    t = t.encode("ascii", "ignore").decode().lower()
    t = t.strip(" ´'`.\"-")
    t = " ".join(t.split())
    return ALIAS_COMPETIDORES.get(t, t)


def tabla_competidores(df, columna):
    if columna is None or columna not in df.columns:
        return tabla_vacia()

    datos = limpiar_serie(df[columna]).str.strip(" ´'`")
    if len(datos) == 0:
        return tabla_vacia()

    claves = datos.apply(clave_competidor)

    # Para cada grupo se muestra la forma de escribirlo más frecuente
    nombres = (
        pd.DataFrame({"clave": claves, "original": datos})
        .groupby("clave")["original"]
        .agg(lambda s: s.value_counts().index[0])
    )

    conteo = claves.value_counts()
    conteo.index = [bonito(nombres[c]) for c in conteo.index]

    return tabla_desde_conteo(conteo)


def tabla_rangos_edad(edades):
    edades = edades.dropna()
    if len(edades) == 0:
        return tabla_vacia()

    rangos = pd.cut(
        edades,
        bins=[0, 17, 24, 34, 44, 54, 200],
        labels=["<18", "18-24", "25-34", "35-44", "45-54", "55+"],
    )
    conteo = rangos.value_counts().sort_index()
    conteo = conteo[conteo > 0]
    conteo.index = conteo.index.astype(str)

    return tabla_desde_conteo(conteo)


def formato_fecha(fecha):
    if fecha is None or pd.isna(fecha):
        return ""
    return pd.to_datetime(fecha).strftime("%d/%m/%Y")


def formato_fecha_hora(fecha):
    if fecha is None or pd.isna(fecha):
        return ""
    return pd.to_datetime(fecha).strftime("%d/%m/%Y %H:%M")


def leer_fechas(serie, convertir_utc):
    try:
        fechas = pd.to_datetime(serie, format="%m/%d/%Y %I:%M:%S %p", errors="coerce")
        if fechas.notna().sum() == 0:
            raise ValueError
    except Exception:
        fechas = pd.to_datetime(serie, errors="coerce")

    if convertir_utc:
        fechas = (
            fechas.dt.tz_localize("UTC")
            .dt.tz_convert("America/Bogota")
            .dt.tz_localize(None)
        )
    return fechas


# =========================================================
# CONEXIÓN CON ARCGIS ONLINE (no gasta créditos: solo consulta)
# Usuario y clave van en Streamlit › Settings › Secrets:
#   [arcgis]
#   usuario = "..."
#   clave = "..."
# =========================================================

PORTAL = "https://oxxocol.maps.arcgis.com"
URL_EOD = "https://services.arcgis.com/mcvxP1ZaVXPjA6pf/arcgis/rest/services/Piloto1_OXXOChico_EOD/FeatureServer/0"
URL_TIENDAS = "https://services.arcgis.com/mcvxP1ZaVXPjA6pf/arcgis/rest/services/TIENDASEP26/FeatureServer/0"


def credenciales_arcgis():
    try:
        datos = st.secrets["arcgis"]
        return str(datos["usuario"]), str(datos["clave"])
    except Exception:
        return None


@st.cache_data(ttl=3000, show_spinner=False)
def token_arcgis(usuario, clave):
    r = requests.post(
        f"{PORTAL}/sharing/rest/generateToken",
        data={"username": usuario, "password": clave, "referer": PORTAL,
              "expiration": 60, "f": "json"},
        timeout=30,
    )
    datos = r.json()
    if "token" not in datos:
        raise RuntimeError("ArcGIS no aceptó el usuario o la clave guardados en Secrets.")
    return datos["token"]


def consultar_capa(url, token, where="1=1"):
    """Trae todos los registros de una capa (por páginas), en WGS84."""
    info = requests.get(url, params={"f": "json", "token": token}, timeout=30).json()
    if "error" in info:
        raise RuntimeError(f"No pude leer la capa: {info['error'].get('message', '')}")
    paso = int(info.get("maxRecordCount") or 1000)
    registros, inicio = [], 0
    while True:
        datos = requests.post(f"{url}/query", data={
            "where": where, "outFields": "*", "returnGeometry": "true", "outSR": 4326,
            "resultOffset": inicio, "resultRecordCount": paso, "f": "json", "token": token,
        }, timeout=60).json()
        if "error" in datos:
            raise RuntimeError(f"No pude consultar la capa: {datos['error'].get('message', '')}")
        lote = datos.get("features", [])
        registros += lote
        if not lote or not datos.get("exceededTransferLimit"):
            break
        inicio += len(lote)
    return info, registros


@st.cache_data(ttl=600, show_spinner=False)
def cargar_eod_arcgis(usuario, clave):
    """Arma la misma tabla que tenía el CSV de EOD_OXXO (mismos nombres de columnas)."""
    token = token_arcgis(usuario, clave)
    info, registros = consultar_capa(URL_EOD, token)
    campos = info.get("fields", [])
    alias = {f["name"]: (f.get("alias") or f["name"]) for f in campos}
    fechas = [f["name"] for f in campos if f.get("type") == "esriFieldTypeDate"]

    filas = []
    for reg in registros:
        fila = dict(reg.get("attributes", {}))
        geom = reg.get("geometry") or {}
        fila["x"] = geom.get("x")
        fila["y"] = geom.get("y")
        filas.append(fila)
    df = pd.DataFrame(filas)

    for campo in fechas:
        if campo in df.columns:
            df[campo] = pd.to_datetime(df[campo], unit="ms", errors="coerce").dt.strftime("%m/%d/%Y %I:%M:%S %p")

    # Nombres como en el CSV exportado (alias), sin tocar los campos nuevos
    df = df.rename(columns={c: alias.get(c, c) for c in df.columns
                            if c not in ("x", "y", "tipo_registro", "hora_inicio", "hora_fin",
                                         "conteo_personas", "observacion", "insight")})
    return df


FOTOS_APP = [("foto_fachada", "Fachada de frente"),
             ("foto_angulo", "Fachada desde otro ángulo"),
             ("foto_entorno", "La tienda vista de lejos")]


@st.cache_data(ttl=600, show_spinner=False)
def fotos_app_arcgis(usuario, clave, cr):
    """Fotos tomadas en Survey123 ("Inicio de tienda"): {nombre_pregunta: bytes}."""
    token = token_arcgis(usuario, clave)
    cr_limpio = str(cr).replace("'", "''").strip()
    datos = requests.post(f"{URL_EOD}/query", data={
        "where": f"tipo_registro = 'Inicio' AND Nombre_tienda = '{cr_limpio}'",
        "returnIdsOnly": "true", "f": "json", "token": token,
    }, timeout=30).json()
    fotos = {}
    for oid in sorted(datos.get("objectIds") or [], reverse=True):  # el inicio más reciente primero
        info = requests.get(f"{URL_EOD}/{oid}/attachments",
                            params={"f": "json", "token": token}, timeout=30).json()
        imagenes = [a for a in info.get("attachmentInfos", [])
                    if str(a.get("contentType", "")).startswith("image")]
        for pos, adj in enumerate(imagenes):
            texto = f"{adj.get('keywords') or ''} {adj.get('name') or ''}".lower()
            clave_foto = next((k for k, _ in FOTOS_APP if k in texto),
                              FOTOS_APP[pos][0] if pos < len(FOTOS_APP) else None)
            if not clave_foto or clave_foto in fotos:
                continue
            r = requests.get(f"{URL_EOD}/{oid}/attachments/{adj['id']}",
                             params={"token": token}, timeout=60)
            if r.ok and r.content:
                fotos[clave_foto] = r.content
        if fotos:
            break
    return fotos


@st.cache_data(ttl=600, show_spinner=False)
def nombres_tiendas(usuario, clave):
    """Diccionario CR -> nombre de la tienda, leído de TIENDASEP26 una sola vez."""
    token = token_arcgis(usuario, clave)
    _, registros = consultar_capa(URL_TIENDAS, token)
    nombres = {}
    for r in registros:
        at = r.get("attributes", {})
        cr = str(at.get("CR") or "").strip()
        nombre = str(at.get("NAME") or "").strip()
        if cr and nombre:
            nombres[cr] = nombre
    return nombres


@st.cache_data(ttl=600, show_spinner=False)
def coordenadas_tienda(usuario, clave, cr):
    """Latitud, longitud y nombre de la tienda en TIENDASEP26."""
    token = token_arcgis(usuario, clave)
    _, registros = consultar_capa(URL_TIENDAS, token, where=f"CR='{str(cr).replace(chr(39), '')}'")
    if not registros:
        return None
    at = registros[0]["attributes"]
    geom = registros[0].get("geometry") or {}
    lat = at.get("Y") if at.get("Y") is not None else geom.get("y")
    lon = at.get("X") if at.get("X") is not None else geom.get("x")
    if lat is None or lon is None:
        return None
    return float(lat), float(lon), str(at.get("NAME") or "").strip()


def distancia_m(lat1, lon1, lat2, lon2):
    """Distancia en metros entre dos coordenadas (fórmula de Haversine)."""
    r = 6371000
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp, dl = math.radians(lat2 - lat1), math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    return 2 * r * math.asin(math.sqrt(a))


def texto_radios(datos, col_x, col_y, lat_t, lon_t):
    """'100m: 47 | 200m: 48 | 300m: 74 | +300m: 67' a partir de los puntos de las encuestas."""
    if col_x is None or col_y is None:
        return ""
    puntos = datos[[col_y, col_x]].apply(pd.to_numeric, errors="coerce").dropna()
    if puntos.empty:
        return ""
    d = [distancia_m(lat_t, lon_t, la, lo) for la, lo in zip(puntos[col_y], puntos[col_x])]
    serie = pd.Series(d)
    a = int((serie <= 100).sum())
    b = int(((serie > 100) & (serie <= 200)).sum())
    c = int(((serie > 200) & (serie <= 300)).sum())
    e = int((serie > 300).sum())
    return f"100m: {a} | 200m: {b} | 300m: {c} | +300m: {e}"


def franja(hora):
    if hora is None:
        return "Sin hora"
    return "Mañana" if hora < 12 else ("Tarde" if hora < 18 else "Noche")


def leer_hora(valor):
    """'09:13:00.000-05:00' o '9:13' -> 9 (hora)."""
    texto = str(valor or "").strip()
    if not texto or texto.lower() == "nan":
        return None
    try:
        return int(texto.split(":")[0])
    except ValueError:
        return None


def agrupar_otros(tabla, max_filas=8):
    """Deja las respuestas principales y agrupa el resto en 'Otros'."""
    if len(tabla) <= max_filas:
        return tabla
    principales = tabla.head(max_filas - 1)
    resto = tabla.iloc[max_filas - 1:]
    otros = pd.DataFrame([{
        "Respuesta": f"Otros ({len(resto)})",
        "Cantidad": int(resto["Cantidad"].sum()),
        "%": int(resto["%"].sum()),
    }])
    return pd.concat([principales, otros], ignore_index=True)


# =========================================================
# GRÁFICOS PARA LA APP (Altair)
# =========================================================

def grafico_barras_app(tabla, horizontal=True, max_filas=8, altura=None):
    if tabla is None or tabla.empty:
        st.caption("Sin respuestas registradas.")
        return

    d = agrupar_otros(tabla, max_filas) if horizontal else tabla.copy()
    d = d.reset_index(drop=True)
    d["Destacado"] = d["Cantidad"] == d["Cantidad"].max()
    d["Etiqueta"] = d["%"].astype(int).astype(str) + "% (" + d["Cantidad"].astype(int).astype(str) + ")"
    orden = list(d["Respuesta"])

    color = alt.condition(
        "datum.Destacado",
        alt.value(HEX_ROJO),
        alt.value("#B9C1CB"),
    )
    tooltip = ["Respuesta", "Cantidad", alt.Tooltip("%", title="%")]

    if horizontal:
        base = alt.Chart(d).encode(
            y=alt.Y("Respuesta:N", sort=orden, title=None),
            x=alt.X("Cantidad:Q", title=None, axis=None),
        )
        barras = base.mark_bar(cornerRadiusEnd=4).encode(color=color, tooltip=tooltip)
        textos = base.mark_text(align="left", dx=4, fontSize=12).encode(text="Etiqueta:N")
        alto = altura or max(110, 30 * len(d))
    else:
        base = alt.Chart(d).encode(
            x=alt.X("Respuesta:N", sort=orden, title=None, axis=alt.Axis(labelAngle=0)),
            y=alt.Y("Cantidad:Q", title=None, axis=None),
        )
        barras = base.mark_bar(cornerRadiusEnd=4).encode(color=color, tooltip=tooltip)
        textos = base.mark_text(dy=-8, fontSize=11).encode(text="Cantidad:Q")
        alto = altura or 220

    st.altair_chart(
        (barras + textos).properties(height=alto),
        use_container_width=True,
    )


def grafico_dona_app(tabla):
    if tabla is None or tabla.empty:
        st.caption("Sin respuestas registradas.")
        return
    d = tabla.copy()
    paleta = [HEX_ROJO, HEX_AZUL, HEX_AMARILLO, HEX_GRIS]
    grafico = alt.Chart(d).mark_arc(innerRadius=55).encode(
        theta="Cantidad:Q",
        color=alt.Color(
            "Respuesta:N",
            scale=alt.Scale(range=paleta[:len(d)]),
            legend=alt.Legend(title=None, orient="right"),
        ),
        tooltip=["Respuesta", "Cantidad", "%"],
    ).properties(height=220)
    st.altair_chart(grafico, use_container_width=True)


# =========================================================
# ESTILOS DEL PDF
# =========================================================

ANCHO_PAGINA, ALTO_PAGINA = letter
MARGEN = 1.8 * cm
ANCHO_UTIL = ANCHO_PAGINA - 2 * MARGEN
SEPARACION_COL = 0.8 * cm
ANCHO_COL = (ANCHO_UTIL - SEPARACION_COL) / 2


def estilo(nombre, **kwargs):
    base = dict(fontName="Helvetica", fontSize=9, leading=12, textColor=TEXTO)
    base.update(kwargs)
    return ParagraphStyle(nombre, **base)


E_TEXTO = estilo("texto", fontSize=9.5, leading=14)
E_SUBTITULO = estilo("sub", fontName=F_NEGRITA, fontSize=9.5, leading=12)
E_CELDA = estilo("celda", fontSize=8.5, leading=10.5)
E_CELDA_C = estilo("celda_c", fontSize=8.5, leading=10.5, alignment=TA_CENTER)
E_ENCABEZADO = estilo("enc", fontName=F_NEGRITA, fontSize=8, leading=10, textColor=colors.white)
E_ENCABEZADO_C = estilo("enc_c", fontName=F_NEGRITA, fontSize=8, leading=10,
                        textColor=colors.white, alignment=TA_CENTER)
E_NOTA = estilo("nota", fontSize=7, leading=9, textColor=GRIS)
E_KPI_VALOR = estilo("kpi_v", fontName=F_NEGRITA, fontSize=20, leading=23, textColor=ROJO)
E_KPI_LABEL = estilo("kpi_l", fontSize=7.5, leading=9.5, textColor=GRIS)
E_DATO_LABEL = estilo("dato_l", fontSize=7, leading=9, textColor=GRIS)
E_DATO_VALOR = estilo("dato_v", fontName=F_NEGRITA, fontSize=9.5, leading=12)
E_PIE_FOTO = estilo("pie", fontSize=7.5, leading=9, textColor=GRIS, alignment=TA_CENTER)
E_VACIO = estilo("vacio", fontName="Helvetica-Oblique", fontSize=8.5, textColor=GRIS)
E_INSIGHT = estilo("insight", fontSize=9.5, leading=13.5)
E_NUMERO = estilo("num", fontName=F_NEGRITA, fontSize=12, leading=14,
                  textColor=colors.white, alignment=TA_CENTER)
E_CHIP_VALOR = estilo("chip_v", fontName=F_NEGRITA, fontSize=14, leading=16,
                      textColor=ROJO, alignment=TA_CENTER)
E_CHIP_LABEL = estilo("chip_l", fontSize=7.5, leading=9, textColor=GRIS, alignment=TA_CENTER)


def texto_seguro(valor):
    if valor is None:
        return ""
    return escape(str(valor)).replace("\n", "<br/>")


def recortar(texto, fuente, tamano, ancho_max):
    texto = str(texto)
    if stringWidth(texto, fuente, tamano) <= ancho_max:
        return texto
    while texto and stringWidth(texto + "…", fuente, tamano) > ancho_max:
        texto = texto[:-1]
    return texto + "…"


# =========================================================
# GRÁFICOS DEL PDF
# =========================================================

class TituloSeccion(Flowable):
    """Título en rojo con una pequeña franja amarilla."""

    def __init__(self, texto, ancho=ANCHO_UTIL):
        super().__init__()
        self.texto = texto.upper()
        self.texto_original = texto
        self.ancho = ancho
        self.alto = 1.05 * cm

    def wrap(self, *args):
        return self.ancho, self.alto

    def draw(self):
        c = self.canv
        c.setFillColor(AZUL)
        c.setFont(F_NEGRITA, 15)
        c.drawString(0, 0.36 * cm, self.texto_original)
        c.setFillColor(ROJO)
        c.rect(0, 0.08 * cm, 1.2 * cm, 0.09 * cm, stroke=0, fill=1)
        c.setFillColor(AMARILLO)
        c.rect(1.2 * cm, 0.08 * cm, 0.4 * cm, 0.09 * cm, stroke=0, fill=1)
        c.setStrokeColor(GRIS_LINEA)
        c.setLineWidth(0.5)
        c.line(1.75 * cm, 0.125 * cm, self.ancho, 0.125 * cm)


class BarrasVerticales(Flowable):
    """Columnas para escalas o tiempos (días, horas, edades, estratos...)."""

    def __init__(self, etiquetas, valores, ancho, alto=4.0 * cm,
                 titulo_eje="", mostrar_todos_valores=True):
        super().__init__()
        self.etiquetas = [str(e) for e in etiquetas]
        self.valores = [float(v) for v in valores]
        self.ancho = ancho
        self.alto = alto
        self.titulo_eje = titulo_eje
        self.mostrar_todos = mostrar_todos_valores

    def wrap(self, *args):
        return self.ancho, self.alto

    def draw(self):
        c = self.canv
        n = len(self.valores)
        if n == 0:
            return

        base_y = 14 if not self.titulo_eje else 22
        alto_util = self.alto - base_y - 12
        maximo = max(self.valores) or 1
        indice_max = self.valores.index(maximo)

        espacio = self.ancho / n
        ancho_barra = min(espacio * 0.64, 1.2 * cm)

        # Mostrar etiquetas intercaladas si hay muchas columnas
        cada = 1
        while n / cada > 16:
            cada += 1

        c.setStrokeColor(GRIS_LINEA)
        c.setLineWidth(0.6)
        c.line(0, base_y, self.ancho, base_y)

        for i, (etq, val) in enumerate(zip(self.etiquetas, self.valores)):
            x_centro = espacio * i + espacio / 2
            h = alto_util * val / maximo
            c.setFillColor(ROJO if i == indice_max else colors.HexColor("#B9C1CB"))
            c.rect(x_centro - ancho_barra / 2, base_y, ancho_barra, max(h, 1), stroke=0, fill=1)

            if self.mostrar_todos or i == indice_max:
                c.setFillColor(TEXTO)
                c.setFont(F_NEGRITA, 7 if n > 10 else 7.5)
                c.drawCentredString(x_centro, base_y + h + 3, f"{int(val)}")

            if i % cada == 0 or i == indice_max:
                c.setFillColor(GRIS)
                c.setFont("Helvetica", 6.5 if n > 10 else 7.5)
                c.drawCentredString(
                    x_centro, base_y - 9,
                    recortar(etq, "Helvetica", 7, espacio * cada - 2)
                )

        if self.titulo_eje:
            c.setFillColor(GRIS)
            c.setFont("Helvetica-Oblique", 6.5)
            c.drawCentredString(self.ancho / 2, 2, self.titulo_eje)


class Dona(Flowable):
    """Gráfico de dona con el dato principal en el centro y leyenda."""

    PALETA = [ROJO, AZUL, AMARILLO, GRIS]

    def __init__(self, tabla, ancho, alto=3.5 * cm, centro="", sub=""):
        super().__init__()
        self.partes = [
            (str(r["Respuesta"]), int(r["Cantidad"]), int(r["%"]))
            for _, r in tabla.head(4).iterrows()
        ]
        self.ancho = ancho
        self.alto = alto
        self.centro = centro
        self.sub = sub

    def wrap(self, *args):
        return self.ancho, self.alto

    def draw(self):
        c = self.canv
        total = sum(p[1] for p in self.partes)
        if total == 0:
            return

        r = self.alto / 2 - 2
        cx, cy = r + 2, self.alto / 2

        if len(self.partes) == 1:
            c.setFillColor(self.PALETA[0])
            c.circle(cx, cy, r, stroke=0, fill=1)
        else:
            inicio = 90
            for i, (_, cant, _) in enumerate(self.partes):
                extension = -360 * cant / total
                c.setFillColor(self.PALETA[i % len(self.PALETA)])
                c.wedge(cx - r, cy - r, cx + r, cy + r, inicio, extension, stroke=0, fill=1)
                inicio += extension

        c.setFillColor(colors.white)
        c.circle(cx, cy, r * 0.6, stroke=0, fill=1)

        c.setFillColor(ROJO)
        c.setFont(F_NEGRITA, 14)
        c.drawCentredString(cx, cy - 2, self.centro)
        if self.sub:
            c.setFillColor(GRIS)
            c.setFont("Helvetica", 6.5)
            c.drawCentredString(cx, cy - 11, self.sub)

        x_ley = cx + r + 0.6 * cm
        y_ley = cy + (len(self.partes) * 20) / 2 - 14
        for i, (resp, cant, pct) in enumerate(self.partes):
            y = y_ley - i * 20
            c.setFillColor(self.PALETA[i % len(self.PALETA)])
            c.roundRect(x_ley, y, 8, 8, 1.5, stroke=0, fill=1)
            c.setFillColor(TEXTO)
            c.setFont(F_NEGRITA, 9)
            c.drawString(x_ley + 13, y, f"{pct}%")
            c.setFont("Helvetica", 8)
            c.setFillColor(GRIS)
            c.drawString(
                x_ley + 13 + stringWidth(f"{pct}%", F_NEGRITA, 9) + 4, y,
                recortar(f"{resp} ({cant})", "Helvetica", 8,
                         self.ancho - x_ley - 45)
            )


# =========================================================
# BLOQUES DEL PDF
# =========================================================

def bloque(titulo, contenido, nota=None):
    """Subtítulo + gráfico (+ nota opcional)."""
    elementos = [Paragraph(texto_seguro(titulo), E_SUBTITULO), Spacer(1, 6)]
    if contenido is None:
        elementos.append(Paragraph("Sin respuestas registradas.", E_VACIO))
    else:
        elementos.append(contenido)
    if nota:
        elementos += [Spacer(1, 3), Paragraph(texto_seguro(nota), E_NOTA)]
    return elementos


def tabla_pdf(tabla, encabezado="RESPUESTA", ancho=ANCHO_COL, agrupar=True, max_filas=8):
    """
    Tabla de frecuencias: encabezado rojo, filas alternadas
    y una barrita amarilla con el porcentaje.
    """
    if tabla is None or tabla.empty:
        return None

    d = agrupar_otros(tabla, max_filas) if agrupar else tabla

    ancho_cant = 1.3 * cm
    ancho_pct = 1.1 * cm
    ancho_barra = min(3.0 * cm, ancho * 0.28)
    ancho_resp = ancho - ancho_cant - ancho_pct - ancho_barra

    filas = [[
        Paragraph(encabezado, E_ENCABEZADO),
        Paragraph("CANT.", E_ENCABEZADO_C),
        Paragraph("%", E_ENCABEZADO_C),
        "",
    ]]
    for _, f in d.iterrows():
        filas.append([
            Paragraph(texto_seguro(f["Respuesta"]), E_CELDA),
            Paragraph(str(int(f["Cantidad"])), E_CELDA_C),
            Paragraph(f"<b>{int(f['%'])}%</b>", E_CELDA_C),
            BarraPorcentaje(f["%"], ancho_barra - 0.4 * cm),
        ])

    t = Table(filas, colWidths=[ancho_resp, ancho_cant, ancho_pct, ancho_barra])
    estilos = [
        ("BACKGROUND", (0, 0), (-1, 0), ROJO),
        ("SPAN", (2, 0), (3, 0)),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("RIGHTPADDING", (0, 0), (-1, -1), 6),
        ("LINEBELOW", (0, 1), (-1, -1), 0.4, GRIS_LINEA),
    ]
    for i in range(2, len(filas), 2):
        estilos.append(("BACKGROUND", (0, i), (-1, i), GRIS_SUAVE))
    t.setStyle(TableStyle(estilos))
    return t


class BarraPorcentaje(Flowable):
    """Barrita amarilla del % dentro de las tablas."""

    def __init__(self, pct, ancho, alto=5, color=None):
        super().__init__()
        self.color = color or AMARILLO
        self.pct = max(0, min(100, float(pct or 0)))
        self.ancho = ancho
        self.alto = alto

    def wrap(self, *args):
        return self.ancho, self.alto

    def draw(self):
        c = self.canv
        r = self.alto / 2
        c.setFillColor(GRIS_LINEA)
        c.roundRect(0, 0, self.ancho, self.alto, r, stroke=0, fill=1)
        if self.pct > 0:
            c.setFillColor(self.color)
            c.roundRect(0, 0, max(self.alto, self.ancho * self.pct / 100), self.alto, r, stroke=0, fill=1)


def barras_v(tabla, ancho=ANCHO_COL, **kw):
    if tabla is None or tabla.empty:
        return None
    return BarrasVerticales(list(tabla["Respuesta"]), list(tabla["Cantidad"]), ancho, **kw)


def dona(tabla, ancho=ANCHO_COL, **kw):
    if tabla is None or tabla.empty:
        return None
    return Dona(tabla, ancho, **kw)


# ---------------------------------------------------------
# Texto claro en vez de gráficos
# ---------------------------------------------------------

E_LISTA = estilo("lista", fontSize=9.5, leading=12)
E_LISTA_PCT = estilo("lista_pct", fontName=F_NEGRITA, fontSize=9.5, leading=12,
                     textColor=ROJO, alignment=2)
E_FRASE = estilo("frase", fontSize=10, leading=14.5)
E_EYEBROW = estilo("eyebrow", fontName=F_NEGRITA, fontSize=8, leading=10,
                   textColor=ROJO)
E_GRANDE = estilo("grande", fontName=F_NEGRITA, fontSize=26, leading=28, textColor=ROJO)


def top(tabla, n=1):
    """Primeras n filas de una tabla de frecuencias (sin vacíos)."""
    if tabla is None or tabla.empty:
        return []
    t = tabla.sort_values("Cantidad", ascending=False).head(n)
    return [(str(r["Respuesta"]), int(r["%"]), int(r["Cantidad"])) for _, r in t.iterrows()]


def frase_top(tabla, inicio, final="", minusculas=True):
    """'El principal motivo es cercanía (46%), seguido de precio (30%).'"""
    t = top(tabla, 2)
    if not t:
        return ""
    f = (lambda x: x.lower()) if minusculas else (lambda x: x)
    r1, p1, _ = t[0]
    texto = f"{inicio} <b>{escape(f(r1))}</b> (<b>{p1}%</b>)"
    if len(t) > 1:
        r2, p2, _ = t[1]
        texto += f", seguido de {escape(f(r2))} ({p2}%)"
    return texto + (final or ".")


def lista_top(tabla, n=4, ancho=ANCHO_COL, color=None):
    """Lista ordenada: nombre, barrita y porcentaje. Fácil de leer."""
    filas = top(tabla, n)
    if not filas:
        return Paragraph("Sin respuestas registradas.", E_VACIO)
    ancho_pct = 1.2 * cm
    ancho_nombre = ancho * 0.48
    ancho_barra = ancho - ancho_nombre - ancho_pct
    datos = [[Paragraph(escape(r), E_LISTA), BarraPorcentaje(p, ancho_barra - 8, alto=6, color=color or ROJO),
              Paragraph(f"{p}%", E_LISTA_PCT)] for r, p, _ in filas]
    t = Table(datos, colWidths=[ancho_nombre, ancho_barra, ancho_pct])
    t.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 4),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
        ("LINEBELOW", (0, 0), (-1, -2), 0.5, GRIS_LINEA),
    ]))
    return t


def tarjeta(contenido, ancho=ANCHO_COL, fondo=None):
    """Tarjeta blanca redondeada, como en los videos."""
    if not isinstance(contenido, list):
        contenido = [contenido]
    t = Table([[contenido]], colWidths=[ancho])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), fondo or BLANCO),
        ("BOX", (0, 0), (-1, -1), 0.6, GRIS_LINEA),
        ("ROUNDEDCORNERS", [6, 6, 6, 6]),
        ("LEFTPADDING", (0, 0), (-1, -1), 14),
        ("RIGHTPADDING", (0, 0), (-1, -1), 14),
        ("TOPPADDING", (0, 0), (-1, -1), 12),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 13),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    return t


def bloque_tarjeta(etiqueta, frase, contenido=None, ancho=ANCHO_COL):
    """Etiqueta roja + frase clara + (lista opcional), dentro de una tarjeta."""
    partes = [Paragraph(escape(etiqueta.upper()), E_EYEBROW), Spacer(1, 5)]
    partes.append(Paragraph(frase or "Sin respuestas registradas.", E_FRASE if frase else E_VACIO))
    if contenido is not None:
        partes += [Spacer(1, 8), contenido]
    return tarjeta(partes, ancho=ancho)


def lista_resumen(frases):
    """Puntos clave numerados (círculo rojo + texto)."""
    frases = [f for f in frases if f]
    if not frases:
        return None
    filas = [[Paragraph(str(i + 1), E_NUMERO), Paragraph(f, E_FRASE)] for i, f in enumerate(frases)]
    t = Table(filas, colWidths=[0.75 * cm, ANCHO_UTIL - 28 - 0.75 * cm])
    estilos = [
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (1, 0), (1, -1), 10),
        ("LEFTPADDING", (0, 0), (0, -1), 0),
        ("RIGHTPADDING", (0, 0), (0, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 6),
    ]
    for i in range(len(filas)):
        estilos.append(("BACKGROUND", (0, i), (0, i), ROJO))
    t.setStyle(TableStyle(estilos))
    return tarjeta(t, ancho=ANCHO_UTIL)


def dos_columnas(izquierda, derecha):
    t = Table([[izquierda, "", derecha]], colWidths=[ANCHO_COL, SEPARACION_COL, ANCHO_COL])
    t.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))
    return t


def seccion(titulo, *filas):
    """Título de sección + filas de contenido, sin partirse entre páginas."""
    elementos = [TituloSeccion(titulo), Spacer(1, 8)]
    for i, fila in enumerate(filas):
        if i > 0:
            elementos.append(Spacer(1, 18))
        if isinstance(fila, list):
            elementos += fila
        else:
            elementos.append(fila)
    return [KeepTogether(elementos), Spacer(1, 24)]


def tarjetas_kpi(kpis):
    n = len(kpis)
    separacion = 0.35 * cm
    ancho = (ANCHO_UTIL - separacion * (n - 1)) / n
    celdas, anchos = [], []

    for i, (valor, etiqueta) in enumerate(kpis):
        tarjeta = Table(
            [[Paragraph(texto_seguro(valor), E_KPI_VALOR)],
             [Paragraph(texto_seguro(etiqueta), E_KPI_LABEL)]],
            colWidths=[ancho],
        )
        tarjeta.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), BLANCO),
            ("BOX", (0, 0), (-1, -1), 0.6, GRIS_LINEA),
            ("LINEBEFORE", (0, 0), (0, -1), 3, AMARILLO),
            ("ROUNDEDCORNERS", [6, 6, 6, 6]),
            ("LEFTPADDING", (0, 0), (-1, -1), 12),
            ("TOPPADDING", (0, 0), (-1, 0), 11),
            ("BOTTOMPADDING", (0, -1), (-1, -1), 11),
            ("TOPPADDING", (0, 1), (-1, 1), 0),
        ]))
        celdas.append(tarjeta)
        anchos.append(ancho)
        if i < n - 1:
            celdas.append("")
            anchos.append(separacion)

    fila = Table([celdas], colWidths=anchos)
    fila.setStyle(TableStyle([
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    return fila


def fila_datos(datos_fila):
    n = len(datos_fila)
    celdas = [[
        [Paragraph(texto_seguro(etq).upper(), E_DATO_LABEL),
         Paragraph(texto_seguro(val) or "—", E_DATO_VALOR)]
        for etq, val in datos_fila
    ]]
    t = Table(celdas, colWidths=[ANCHO_UTIL / n] * n)
    t.setStyle(TableStyle([
        ("LINEBELOW", (0, 0), (-1, -1), 0.6, GRIS_LINEA),
        ("LINEBEFORE", (1, 0), (-1, -1), 0.6, GRIS_LINEA),
        ("LEFTPADDING", (0, 0), (-1, -1), 10),
        ("TOPPADDING", (0, 0), (-1, -1), 6),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
    ]))
    return t


def caja_texto(texto, ancho=ANCHO_UTIL, fondo=AMARILLO_SUAVE, borde=AMARILLO):
    contenido = (
        Paragraph(texto_seguro(texto), E_TEXTO)
        if texto and str(texto).strip()
        else Paragraph("Sin información diligenciada.", E_VACIO)
    )
    t = Table([[contenido]], colWidths=[ancho])
    t.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, -1), fondo),
        ("ROUNDEDCORNERS", [6, 6, 6, 6]),
        ("LEFTPADDING", (0, 0), (-1, -1), 14),
        ("RIGHTPADDING", (0, 0), (-1, -1), 14),
        ("TOPPADDING", (0, 0), (-1, -1), 11),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 12),
    ]))
    return t


def chips_radio(texto_radio):
    """'100m: 47 | 200m: 48 | 300m: 74' -> fila de indicadores."""
    if not texto_radio or not str(texto_radio).strip():
        return None

    partes = [p.strip() for p in str(texto_radio).split("|") if p.strip()]
    pares = []
    for parte in partes:
        if ":" not in parte:
            return caja_texto(texto_radio)
        etq, val = parte.split(":", 1)
        pares.append((etq.strip(), val.strip()))

    if not pares or len(pares) > 8:
        return caja_texto(texto_radio)

    n = len(pares)
    separacion = 0.25 * cm
    ancho = (ANCHO_UTIL - separacion * (n - 1)) / n
    celdas, anchos = [], []

    for i, (etq, val) in enumerate(pares):
        chip = Table(
            [[Paragraph(texto_seguro(val), E_CHIP_VALOR)],
             [Paragraph(texto_seguro(etq), E_CHIP_LABEL)]],
            colWidths=[ancho],
        )
        chip.setStyle(TableStyle([
            ("BOX", (0, 0), (-1, -1), 0.8, GRIS_LINEA),
            ("LINEBELOW", (0, -1), (-1, -1), 2.5, AMARILLO),
            ("TOPPADDING", (0, 0), (-1, 0), 7),
            ("BOTTOMPADDING", (0, -1), (-1, -1), 7),
            ("TOPPADDING", (0, 1), (-1, 1), 0),
        ]))
        celdas.append(chip)
        anchos.append(ancho)
        if i < n - 1:
            celdas.append("")
            anchos.append(separacion)

    fila = Table([celdas], colWidths=anchos)
    fila.setStyle(TableStyle([
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
    ]))
    return fila


def preparar_imagen(archivo, max_ancho, max_alto):
    """Corrige la rotación de fotos de celular y ajusta el tamaño."""
    if archivo is None:
        return None
    try:
        archivo.seek(0)
        img = PILImage.open(archivo)
        img = ImageOps.exif_transpose(img).convert("RGB")
        img.thumbnail((1800, 1800))
        buffer = BytesIO()
        img.save(buffer, format="JPEG", quality=85)
        buffer.seek(0)
        w, h = img.size
        escala = min(max_ancho / w, max_alto / h)
        return RLImage(buffer, width=w * escala, height=h * escala)
    except Exception:
        return Paragraph("No se pudo cargar la imagen.", E_VACIO)


def imagen_con_pie(archivo, pie, max_ancho, max_alto):
    img = preparar_imagen(archivo, max_ancho, max_alto)
    if img is None:
        return None
    t = Table([[img], [Paragraph(texto_seguro(pie), E_PIE_FOTO)]], colWidths=[max_ancho])
    t.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 1), (-1, 1), 4),
    ]))
    return t


def bloque_insights(insights):
    filas = []
    for texto in insights:
        if texto and str(texto).strip():
            filas.append([
                Paragraph(str(len(filas) + 1), E_NUMERO),
                Paragraph(texto_seguro(texto), E_INSIGHT),
            ])
    if not filas:
        return None

    t = Table(filas, colWidths=[0.9 * cm, ANCHO_UTIL - 28 - 0.9 * cm])
    estilos = [
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (1, 0), (1, -1), 12),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 9),
        ("LINEBELOW", (0, 0), (-1, -2), 0.5, GRIS_LINEA),
    ]
    for i in range(len(filas)):
        estilos.append(("BACKGROUND", (0, i), (0, i), ROJO))
    t.setStyle(TableStyle(estilos))
    return t


def grilla_fotos(fotos):
    """fotos: lista de archivos o de (archivo, pie). Máximo 4, en 2 columnas, con su pie."""
    if not fotos:
        return None
    fotos = [f if isinstance(f, tuple) else (f, "") for f in fotos][:4]
    separacion = 0.5 * cm
    ancho = (ANCHO_UTIL - separacion) / 2
    alto = 6.6 * cm

    celdas = []
    for archivo, pie in fotos:
        img = preparar_imagen(archivo, ancho, alto)
        celdas.append(imagen_con_pie_lista(img, pie, ancho))
    if len(celdas) % 2:
        celdas.append("")

    filas = [[celdas[i], "", celdas[i + 1]] for i in range(0, len(celdas), 2)]
    t = Table(filas, colWidths=[ancho, separacion, ancho])
    t.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 10),
    ]))
    return t


def imagen_con_pie_lista(img, pie, ancho):
    if img is None:
        return ""
    filas = [[img]] + ([[Paragraph(texto_seguro(pie), E_PIE_FOTO)]] if pie else [])
    t = Table(filas, colWidths=[ancho])
    t.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 0),
        ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ("TOPPADDING", (0, 1), (-1, 1), 4),
    ]))
    return t


# =========================================================
# ENCABEZADOS Y PIE DE PÁGINA
# =========================================================

ALTO_BANDA_PORTADA = 5.6 * cm
ALTO_BANDA_INTERNA = 1.35 * cm


def dibujar_logo(c, doc, x, y_centro, alto):
    """Dibuja el logo conservando sus proporciones. Devuelve el ancho usado."""
    if not doc.info_logo:
        return 0
    try:
        img = ImageReader(BytesIO(doc.info_logo))
        w, h = img.getSize()
        ancho = alto * w / h
        c.drawImage(img, x, y_centro - alto / 2, ancho, alto, mask="auto")
        return ancho
    except Exception:
        return 0


def dibujar_pie(c, doc):
    c.setStrokeColor(GRIS_LINEA)
    c.setLineWidth(0.5)
    c.line(MARGEN, 1.35 * cm, ANCHO_PAGINA - MARGEN, 1.35 * cm)
    c.setFont("Helvetica", 7.5)
    c.setFillColor(GRIS)
    c.drawString(MARGEN, 0.9 * cm, f"Inteligencia de Expansión OXXO Colombia · {doc.info_titulo_corto}")
    c.drawRightString(
        ANCHO_PAGINA - MARGEN, 0.9 * cm,
        f"Generado el {doc.info_generado}   ·   Página {doc.page}"
    )
    c.setFillColor(ROJO)
    c.rect(0, 0, ANCHO_PAGINA, 0.12 * cm, stroke=0, fill=1)


def pagina_portada(c, doc):
    c.saveState()
    arriba = ALTO_PAGINA - 1.25 * cm

    # Logo a la izquierda, etiqueta a la derecha
    dibujar_logo(c, doc, MARGEN, arriba, 1.05 * cm)
    c.setFillColor(GRIS)
    c.setFont(F_SEMI, 7.5)
    c.drawRightString(ANCHO_PAGINA - MARGEN, arriba + 0.1 * cm, "INTELIGENCIA DE EXPANSIÓN")
    c.setFont("Helvetica", 7.5)
    c.drawRightString(ANCHO_PAGINA - MARGEN, arriba - 0.3 * cm, "OXXO Colombia")

    # Etiqueta del estudio
    y = ALTO_PAGINA - 2.45 * cm
    c.setFillColor(ROJO)
    c.setFont(F_NEGRITA, 8.5)
    c.drawString(MARGEN, y, "REPORTE EOD  ·  ESTUDIO ORIGEN-DESTINO")

    # Nombre de la tienda
    nombre = doc.info_nombre or "Tienda estudiada"
    tam = 26 if len(nombre) <= 30 else 20
    est = estilo("titulo", fontName=F_EXTRA, fontSize=tam, leading=tam + 3, textColor=TEXTO)
    p = Paragraph(texto_seguro(nombre), est)
    _, h = p.wrap(ANCHO_UTIL * 0.68, 3 * cm)
    p.drawOn(c, MARGEN, y - 0.25 * cm - h)
    y_base = y - 0.25 * cm - h

    # CR en píldora amarilla
    texto_cr = f"CR {doc.info_cr}"
    ancho_pill = stringWidth(texto_cr, F_NEGRITA, 9) + 0.6 * cm
    c.setFillColor(AMARILLO)
    c.roundRect(MARGEN, y_base - 0.8 * cm, ancho_pill, 0.55 * cm, 0.12 * cm, stroke=0, fill=1)
    c.setFillColor(TEXTO)
    c.setFont(F_NEGRITA, 9)
    c.drawString(MARGEN + 0.3 * cm, y_base - 0.62 * cm, texto_cr)

    # Periodo
    if doc.info_periodo:
        c.setFillColor(GRIS)
        c.setFont(F_SEMI, 7.5)
        c.drawRightString(ANCHO_PAGINA - MARGEN, y - 0.75 * cm, "PERIODO DE MEDICIÓN")
        c.setFillColor(AZUL)
        c.setFont(F_NEGRITA, 11)
        c.drawRightString(ANCHO_PAGINA - MARGEN, y - 1.3 * cm, doc.info_periodo)

    # Línea de cierre del encabezado
    y_linea = ALTO_PAGINA - ALTO_BANDA_PORTADA
    c.setFillColor(ROJO)
    c.rect(MARGEN, y_linea, 2.2 * cm, 0.1 * cm, stroke=0, fill=1)
    c.setStrokeColor(GRIS_LINEA)
    c.setLineWidth(0.5)
    c.line(MARGEN + 2.3 * cm, y_linea + 0.05 * cm, ANCHO_PAGINA - MARGEN, y_linea + 0.05 * cm)

    dibujar_pie(c, doc)
    c.restoreState()


def pagina_interna(c, doc):
    c.saveState()
    y = ALTO_PAGINA - 0.75 * cm
    ancho_logo = dibujar_logo(c, doc, MARGEN, y, 0.6 * cm)
    x_texto = MARGEN + (ancho_logo + 0.35 * cm if ancho_logo else 0)
    c.setFillColor(AZUL)
    c.setFont(F_NEGRITA, 9.5)
    c.drawString(x_texto, y - 0.15 * cm,
                 recortar(doc.info_titulo_corto, F_NEGRITA, 9.5, ANCHO_UTIL * 0.7))
    c.setFillColor(GRIS)
    c.setFont(F_SEMI, 7.5)
    c.drawRightString(ANCHO_PAGINA - MARGEN, y - 0.12 * cm, "REPORTE EOD")
    c.setFillColor(ROJO)
    c.rect(MARGEN, ALTO_PAGINA - ALTO_BANDA_INTERNA, 1.2 * cm, 0.07 * cm, stroke=0, fill=1)
    c.setStrokeColor(GRIS_LINEA)
    c.setLineWidth(0.5)
    c.line(MARGEN + 1.25 * cm, ALTO_PAGINA - ALTO_BANDA_INTERNA + 0.035 * cm,
           ANCHO_PAGINA - MARGEN, ALTO_PAGINA - ALTO_BANDA_INTERNA + 0.035 * cm)
    dibujar_pie(c, doc)
    c.restoreState()


# =========================================================
# CREAR PDF
# =========================================================

def crear_pdf(datos, manuales, tablas):

    buffer = BytesIO()

    cr = str(datos["cr"])
    nombre = str(datos["nombre"] or "").strip()

    doc = BaseDocTemplate(
        buffer,
        pagesize=letter,
        leftMargin=MARGEN, rightMargin=MARGEN,
        topMargin=MARGEN, bottomMargin=1.9 * cm,
        title=f"Reporte EOD - {cr} {nombre}".strip(),
        author="Generador EOD OXXO",
    )
    doc.info_cr = cr
    doc.info_nombre = nombre
    doc.info_titulo_corto = f"{nombre}  ·  CR {cr}" if nombre else f"CR {cr}"
    doc.info_periodo = str(datos["periodo"] or "")
    doc.info_generado = datetime.now().strftime("%d/%m/%Y")
    doc.info_logo = manuales.get("logo")

    pie = 1.9 * cm
    frame_portada = Frame(
        MARGEN, pie, ANCHO_UTIL,
        ALTO_PAGINA - ALTO_BANDA_PORTADA - 0.9 * cm - pie,
        leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
    )
    frame_interna = Frame(
        MARGEN, pie, ANCHO_UTIL,
        ALTO_PAGINA - ALTO_BANDA_INTERNA - 0.8 * cm - pie,
        leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0,
    )
    doc.addPageTemplates([
        PageTemplate(id="portada", frames=[frame_portada], onPage=pagina_portada),
        PageTemplate(id="interna", frames=[frame_interna], onPage=pagina_interna),
    ])

    h, m = datos["hombres"], datos["mujeres"]
    total_genero = h + m

    historia = [NextPageTemplate("interna")]

    # ---------------- Cifras clave ----------------
    historia.append(tarjetas_kpi([
        (datos["encuestas"], "Personas encuestadas"),
        (f"{datos['edad_promedio']} años" if datos["edad_promedio"] != "" else "N/D",
         "Edad promedio"),
        (f"{datos['servicio_promedio']} / 5" if datos["servicio_promedio"] != "" else "N/D",
         "Calificación del servicio"),
        (f"Estrato {datos['estrato']}" if datos["estrato"] not in ("", "N/D") else "N/D",
         f"El más común ({datos['estrato_porcentaje']}%)"),
    ]))
    historia.append(Spacer(1, 18))

    # ---------------- Lo más importante (texto) ----------------
    frases = []
    if total_genero:
        mayoria = "mujeres" if m > h else "hombres"
        pct_may = porcentaje(max(h, m), total_genero)
        frases.append(f"Se encuestaron <b>{datos['encuestas']} personas</b>. "
                      f"La mayoría son <b>{mayoria}</b> ({pct_may}%)"
                      + (f" y tienen en promedio <b>{datos['edad_promedio']} años</b>." if datos["edad_promedio"] != "" else "."))
    frases.append(frase_top(tablas["motivo"], "El principal motivo para venir a la tienda es"))
    frases.append(frase_top(tablas["transporte"], "La mayoría llega"))
    frases.append(frase_top(tablas["origen"], "Los clientes vienen principalmente de"))
    frases.append(frase_top(tablas["alternativa"], "Si no compraran en OXXO, irían a", minusculas=False))
    trafico = datos.get("trafico")
    if trafico:
        frases.append(f"Frente a la tienda pasan en promedio <b>{trafico['promedio']} personas cada 15 minutos</b> "
                      f"({trafico['conteos']} conteos).")
    resumen = lista_resumen(frases)
    if resumen is not None:
        historia += seccion("Lo más importante", resumen)

    # ---------------- Fachada ----------------
    fachada = imagen_con_pie(manuales["foto_fachada"], "Fachada de la tienda", ANCHO_UTIL, 7.2 * cm)
    if fachada is not None:
        historia += seccion("Fachada", fachada)

    # ---------------- Cuándo se hizo el estudio ----------------
    dia_pico = datos["dia_mas_encuestas"] or "N/D"
    if datos["cantidad_dia_mas"]:
        dia_pico = f"{dia_pico} ({datos['cantidad_dia_mas']} encuestas)"
    historia += seccion(
        "Cuándo se hizo el estudio",
        fila_datos([
            ("Inicio", datos["inicio"]),
            ("Finalización", datos["finalizacion"]),
            ("Día con más encuestas", dia_pico),
            ("Hora con más clientes", datos["hora_pico"]),
        ]),
    )

    # ---------------- Tráfico peatonal ----------------
    if trafico:
        filas_trafico = [tarjetas_kpi([
            (trafico["promedio"], "Personas en 15 min (promedio)"),
            (trafico["maximo"], "Lo más alto en 15 min"),
            (trafico["minimo"], "Lo más bajo en 15 min"),
            (trafico["conteos"], "Conteos realizados"),
        ])]
        if trafico.get("franjas"):
            filas_trafico.append(Spacer(1, 8))
            filas_trafico.append(bloque("Promedio por momento del día", chips_radio(trafico["franjas"])))
        historia += seccion("Tráfico peatonal", *filas_trafico)

    # ---------------- Resultados de la encuesta (en el orden del equipo) ----------------
    A = ANCHO_COL - 28  # ancho útil dentro de una tarjeta
    frase_genero = ""
    if total_genero:
        frase_genero = (f"De cada 10 clientes, <b>{round(m * 10 / total_genero)}</b> son mujeres "
                        f"y <b>{round(h * 10 / total_genero)}</b> son hombres.")

    p_edad = bloque_tarjeta("1 · Edad", frase_top(tablas["edades"], "El grupo de edad más común es"),
                            barras_v(tablas["edades"], ancho=A, alto=3.4 * cm))
    p_estrato = bloque_tarjeta("2 · Estrato", frase_top(tablas["estrato"], "El estrato que más se repite es el"),
                               lista_top(tablas["estrato"], ancho=A, color=AZUL))
    p_genero = bloque_tarjeta("3 · Género", frase_genero,
                              dona(tablas["genero"], ancho=A, centro=f"{total_genero}", sub="personas"))
    p_origen = bloque_tarjeta("4 · ¿De dónde viene?", frase_top(tablas["origen"], "La mayoría viene de"),
                              lista_top(tablas["origen"], ancho=A))
    p_destino = bloque_tarjeta("5 · ¿A dónde va?", frase_top(tablas["destino"], "La mayoría va hacia"),
                               lista_top(tablas["destino"], ancho=A, color=AZUL))
    p_ocupacion = bloque_tarjeta("6 · Ocupación", frase_top(tablas["ocupacion"], "La ocupación más frecuente es"),
                                 lista_top(tablas["ocupacion"], ancho=A))
    p_transporte = bloque_tarjeta("7 · Medio utilizado para llegar",
                                  frase_top(tablas["transporte"], "La mayoría llega"),
                                  lista_top(tablas["transporte"], ancho=A, color=AZUL))
    p_alternativa = bloque_tarjeta("8 · ¿Dónde compraría?",
                                   frase_top(tablas["alternativa"], "Si no fuera en OXXO, compraría en",
                                             minusculas=False),
                                   lista_top(tablas["alternativa"], ancho=A))
    p_motivo = bloque_tarjeta("9 · ¿Por qué compraría ahí?",
                              frase_top(tablas["motivo"], "El motivo principal es"),
                              lista_top(tablas["motivo"], ancho=ANCHO_UTIL - 28, n=5),
                              ancho=ANCHO_UTIL)

    filas_resultados = [
        dos_columnas(p_edad, p_estrato),
        dos_columnas(p_genero, p_origen),
        dos_columnas(p_destino, p_ocupacion),
        dos_columnas(p_transporte, p_alternativa),
        p_motivo,
    ]
    historia.append(KeepTogether([TituloSeccion("Resultados de la encuesta"), Spacer(1, 8), filas_resultados[0]]))
    for fila in filas_resultados[1:]:
        historia += [Spacer(1, 12), KeepTogether([fila])]
    historia.append(Spacer(1, 24))

    # ---------------- Servicio ----------------
    nota_servicio = (f"{datos['servicio_promedio']} / 5" if datos["servicio_promedio"] != "" else "N/D")
    historia += seccion(
        "Servicio",
        dos_columnas(
            tarjeta([Paragraph("10 · CALIFICACIÓN DEL SERVICIO", E_EYEBROW), Spacer(1, 6),
                     Paragraph(nota_servicio, E_GRANDE), Spacer(1, 6),
                     Paragraph(frase_top(tablas["servicio"], "La nota que más dieron fue") or "", E_FRASE)]),
            tarjeta([Paragraph("PERCEPCIÓN", E_EYEBROW), Spacer(1, 6),
                     Paragraph(texto_seguro(manuales["percepcion"]) or "Sin información diligenciada.",
                               E_FRASE if manuales["percepcion"] else E_VACIO)]),
        ),
    )

    # ---------------- Zona de influencia ----------------
    zona = []
    chips = chips_radio(manuales["radio"])
    if chips is not None:
        zona.append(bloque("Encuestados según la distancia a la tienda", chips))

    img_radio = imagen_con_pie(manuales["imagen_radio"], "Radio de influencia", ANCHO_COL, 7.5 * cm)
    img_iso = imagen_con_pie(manuales["imagen_isocrona"], "Isócrona", ANCHO_COL, 7.5 * cm)

    if img_radio is not None and img_iso is not None:
        zona.append(dos_columnas(img_radio, img_iso))
    elif img_radio is not None or img_iso is not None:
        zona.append(imagen_con_pie(
            manuales["imagen_radio"] or manuales["imagen_isocrona"],
            "Radio de influencia" if manuales["imagen_radio"] else "Isócrona",
            ANCHO_UTIL, 9 * cm,
        ))

    if zona:
        historia += seccion("Zona de influencia", *zona)

    # ---------------- Conclusiones ----------------
    insights = bloque_insights([manuales["insight1"], manuales["insight2"], manuales["insight3"]])
    if insights is not None:
        historia += seccion("Conclusiones del estudio", tarjeta(insights, ancho=ANCHO_UTIL))

    # ---------------- Registro fotográfico ----------------
    grilla = grilla_fotos(manuales["fotos"])
    if grilla is not None:
        historia += seccion("Registro fotográfico", grilla)

    doc.build(historia)
    buffer.seek(0)
    return buffer


# =========================================================
# INTERFAZ
# =========================================================

LOGO_REPO = leer_logo()
if LOGO_REPO:
    st.image(LOGO_REPO, width=110)
st.title("Generador de Reporte EOD OXXO")
st.write(
    "Las encuestas se leen solas de ArcGIS Online (o desde un CSV), buscas la **tienda por su nombre** y completas la información del análisis. "
    "El reporte se descarga en **PDF**."
)

with st.sidebar:
    st.header("Opciones")
    convertir_utc = st.checkbox(
        "Las horas del CSV vienen en UTC (Survey123): convertir a hora Colombia",
        value=True,
        help="Survey123 guarda la fecha de creación en hora UTC (5 horas más). "
             "Desmárcalo si tus horas ya están en hora local.",
    )
    logo_subido = None
    if not LOGO_REPO:
        st.subheader("Logo de OXXO")
        logo_subido = st.file_uploader(
            "Sube el logo (PNG) para que salga arriba en el reporte",
            type=["png", "jpg", "jpeg"],
            help="Para no subirlo cada vez: guárdalo en GitHub con el nombre logo_oxxo.png",
        )


# =========================================================
# 1. CARGAR CSV
# =========================================================

st.header("1. Cargar encuestas")

credenciales = credenciales_arcgis()
opciones_origen = ["Directo de ArcGIS Online (automático)", "Subir CSV"]
origen = st.radio(
    "¿De dónde tomo las encuestas?",
    opciones_origen,
    index=0 if credenciales else 1,
    horizontal=True,
)

if origen == opciones_origen[0]:
    if not credenciales:
        st.error("Falta el usuario y la clave de ArcGIS en Streamlit › Settings › Secrets. "
                 "Mientras tanto puedes usar la opción 'Subir CSV'.")
        st.stop()
    try:
        with st.spinner("Leyendo las encuestas de ArcGIS Online..."):
            df = cargar_eod_arcgis(*credenciales)
    except Exception as e:
        st.error(f"No pude leer ArcGIS Online: {e}. Puedes usar la opción 'Subir CSV'.")
        st.stop()
    if st.button("🔄 Traer datos nuevos"):
        cargar_eod_arcgis.clear()
        coordenadas_tienda.clear()
        nombres_tiendas.clear()
        fotos_app_arcgis.clear()
        st.rerun()
else:
    archivo = st.file_uploader("Selecciona el CSV de encuestas", type=["csv"])

    if archivo is None:
        st.info("Primero carga el archivo EOD_OXXO.")
        st.stop()

    try:
        df = pd.read_csv(archivo, encoding="utf-8")
    except Exception:
        archivo.seek(0)
        df = pd.read_csv(archivo, encoding="latin-1")

df.columns = [str(c).strip() for c in df.columns]

# Separar encuestas, conteos de tráfico y cierres (encuesta nueva de Survey123).
col_tipo = buscar_columna(df, ["tipo_registro"])
if col_tipo is not None:
    tipo = df[col_tipo].fillna("").astype(str).str.strip()
    registros_conteo = df[tipo == "Conteo"].copy()
    registros_cierre = df[tipo == "Cierre"].copy()
    df = df[tipo.isin(["", "Encuesta", "nan"])].copy()
else:
    registros_conteo = df.iloc[0:0].copy()
    registros_cierre = df.iloc[0:0].copy()


# =========================================================
# IDENTIFICAR COLUMNAS
# =========================================================

col_fecha = buscar_columna(df, ["CreationDate", "Creation Date"])
col_cr = buscar_columna(df, ["Nombre tienda estudiada", "CR", "Tienda"])
col_edad = buscar_columna(df, ["Edad"])
col_genero = buscar_columna(df, ["Género", "Genero"])
col_estrato = buscar_columna(df, ["Estrato"])
col_ocupacion = buscar_columna(df, ["Ocupación actual", "Ocupacion actual"])
col_motivo = buscar_columna(df, ["Por qué compraría ahí?", "Por que compraria ahi?"])
col_transporte = buscar_columna(df, ["Medio de transporte usado para llegar a OXXO"])
col_origen = buscar_columna(df, ["De dónde viene?", "De donde viene?"])
col_destino = buscar_columna(df, ["Hacia dónde se dirige?", "Hacia donde se dirige?"])
col_frecuencia = buscar_columna(df, ["Cada cuanto visita la tienda a la semana?"])
col_servicio = buscar_columna(df, ["Servicio"])
col_planeaba = buscar_columna(df, ["Planeaba venir al OXXO", "Tenía planeado venir al OXXO"])
col_no_visito = buscar_columna(df, ["Si existe una tienda OXXO más cerca, Por qué no la visitó?"])
col_x = buscar_columna(df, ["x", "lon", "longitud"])
col_y = buscar_columna(df, ["y", "lat", "latitud"])
col_alternativa = buscar_columna(df, [
    "Dónde compraría sino es en OXXO?",
    "Dónde compraría si no es en OXXO?",
    "Donde compraria sino es en OXXO?",
    "Donde compraria si no es en OXXO?",
    "Dónde compraría si no fuera en OXXO?",
    "Alternativa de compra",
    "Competidor",
])

if col_cr is None:
    st.error("No encontré la columna 'Nombre tienda estudiada' (CR).")
    st.write("Columnas encontradas:", list(df.columns))
    st.stop()

df[col_cr] = df[col_cr].astype(str).str.strip()

st.success(
    f"Archivo cargado: **{len(df):,} encuestas** de "
    f"**{df[col_cr].nunique()} tiendas**.".replace(",", ".")
)


# =========================================================
# 2. SELECCIONAR TIENDA
# =========================================================

st.header("2. Seleccionar tienda")

conteo_cr = df[col_cr].value_counts()

mapa_nombres = {}
if credenciales:
    try:
        mapa_nombres = nombres_tiendas(*credenciales)
    except Exception:
        mapa_nombres = {}


def nombre_de(cr):
    return mapa_nombres.get(str(cr).strip(), "")


# Se ordenan por nombre para buscarlas fácil
crs = sorted(conteo_cr.index, key=lambda cr: (nombre_de(cr) or str(cr)).upper())

cr_seleccionado = st.selectbox(
    "Busca la tienda por su nombre (puedes escribir para buscar)",
    crs,
    format_func=lambda cr: (f"{nombre_de(cr)}  ·  {conteo_cr[cr]} encuestas"
                            if nombre_de(cr) else f"CR {cr}  ·  {conteo_cr[cr]} encuestas"),
)
nombre_tienda = st.text_input(
    "Nombre que saldrá en el reporte (puedes ajustarlo)",
    value=nombre_de(cr_seleccionado),
    key=f"nombre_{cr_seleccionado}",
    placeholder="Ej: OXXO Cedritos Calle 140",
)
st.caption(f"Código interno (CR): {cr_seleccionado}")

datos_tienda = df[df[col_cr] == cr_seleccionado].copy()

col_cr_conteo = buscar_columna(registros_conteo, ["Nombre tienda estudiada", "Nombre_tienda", "CR", "Tienda"])
conteos_tienda = (registros_conteo[registros_conteo[col_cr_conteo].astype(str).str.strip() == cr_seleccionado].copy()
                  if col_cr_conteo is not None else registros_conteo.iloc[0:0].copy())
col_cr_cierre = buscar_columna(registros_cierre, ["Nombre tienda estudiada", "Nombre_tienda", "CR", "Tienda"])
cierres_tienda = (registros_cierre[registros_cierre[col_cr_cierre].astype(str).str.strip() == cr_seleccionado].copy()
                  if col_cr_cierre is not None else registros_cierre.iloc[0:0].copy())

# Coordenadas de la tienda (para los radios) desde TIENDASEP26
info_tienda = None
if credenciales:
    try:
        info_tienda = coordenadas_tienda(*credenciales, cr_seleccionado)
    except Exception:
        info_tienda = None


# ---------------------------------------------------------
# Rango de fechas: detecta encuestas sueltas de otras fechas
# (por ejemplo, 10 encuestas meses después del estudio) y las
# deja por fuera, pero se puede ajustar a mano.
# ---------------------------------------------------------

if col_fecha is not None:
    datos_tienda["_fecha"] = leer_fechas(datos_tienda[col_fecha], convertir_utc)
    dias_con_datos = sorted(datos_tienda["_fecha"].dropna().dt.date.unique())

    if dias_con_datos:
        grupos = [[dias_con_datos[0]]]
        for dia in dias_con_datos[1:]:
            if (dia - grupos[-1][-1]).days > 14:
                grupos.append([dia])
            else:
                grupos[-1].append(dia)

        conteo_por_dia = datos_tienda["_fecha"].dt.date.value_counts()
        principal = max(grupos, key=lambda g: sum(conteo_por_dia[d] for d in g))

        rango = st.date_input(
            "Rango de fechas del estudio",
            value=(principal[0], principal[-1]),
            min_value=dias_con_datos[0],
            max_value=dias_con_datos[-1],
            format="DD/MM/YYYY",
            key=f"rango_{cr_seleccionado}",
        )

        if isinstance(rango, (list, tuple)):
            inicio_rango = rango[0]
            fin_rango = rango[1] if len(rango) > 1 else rango[0]
        else:
            inicio_rango = fin_rango = rango

        solo_fecha = datos_tienda["_fecha"].dt.date
        dentro = datos_tienda["_fecha"].isna() | (
            (solo_fecha >= inicio_rango) & (solo_fecha <= fin_rango)
        )
        excluidas = int((~dentro).sum())

        if excluidas:
            fechas_fuera = sorted({d.strftime("%d/%m/%Y") for d in solo_fecha[~dentro].dropna()})
            st.warning(
                f"Se dejaron por fuera **{excluidas} encuestas** que están fuera del "
                f"periodo del estudio ({', '.join(fechas_fuera[:6])}"
                f"{'…' if len(fechas_fuera) > 6 else ''}). "
                "Si sí deben contar, amplía el rango de fechas."
            )

        datos_tienda = datos_tienda[dentro].copy()


# =========================================================
# CÁLCULOS
# =========================================================

fecha_inicio = fecha_final = None
dia_mas_encuestas, cantidad_dia_mas, hora_pico = "", 0, ""
dias_sin_encuestas = []
tabla_dias = tabla_vacia()
tabla_horas = tabla_vacia()

if col_fecha is not None and "_fecha" in datos_tienda.columns:
    fechas = datos_tienda["_fecha"].dropna()

    if len(fechas) > 0:
        fecha_inicio, fecha_final = fechas.min(), fechas.max()

        conteo_dias = fechas.dt.date.value_counts().sort_index()
        dia_max = conteo_dias.idxmax()
        dia_mas_encuestas = dia_max.strftime("%d/%m/%Y")
        cantidad_dia_mas = int(conteo_dias.max())

        todos = pd.date_range(fecha_inicio.date(), fecha_final.date(), freq="D").date
        dias_sin_encuestas = [d.strftime("%d/%m/%Y") for d in todos if d not in conteo_dias.index]

        conteo_dias.index = [d.strftime("%d/%m") for d in conteo_dias.index]
        tabla_dias = tabla_desde_conteo(conteo_dias)

        conteo_horas = fechas.dt.hour.value_counts().sort_index()
        conteo_horas = conteo_horas.reindex(
            range(conteo_horas.index.min(), conteo_horas.index.max() + 1), fill_value=0
        )
        hora_max = int(conteo_horas.idxmax())
        hora_pico = f"{hora_max}:00 - {hora_max + 1}:00"
        conteo_horas.index = [f"{h}h" for h in conteo_horas.index]
        tabla_horas = tabla_desde_conteo(conteo_horas)

if fecha_inicio is not None:
    periodo = (
        formato_fecha(fecha_inicio)
        if fecha_inicio.date() == fecha_final.date()
        else f"{formato_fecha(fecha_inicio)} - {formato_fecha(fecha_final)}"
    )
else:
    periodo = ""

total_encuestas = len(datos_tienda)

edad_promedio = ""
tabla_edades = tabla_vacia()
edades_invalidas = 0
if col_edad is not None:
    edades = pd.to_numeric(datos_tienda[col_edad], errors="coerce")
    validas = edades[(edades >= 12) & (edades <= 99)]
    edades_invalidas = int(edades.notna().sum() - len(validas))
    if len(validas):
        edad_promedio = round(validas.mean(), 1)
        tabla_edades = tabla_rangos_edad(validas)

hombres = mujeres = 0
tabla_genero = tabla_frecuencia(datos_tienda, col_genero)
if col_genero is not None:
    genero = datos_tienda[col_genero].astype(str).str.strip().str.lower()
    hombres = int(genero.str.contains("hombre", na=False).sum())
    mujeres = int(genero.str.contains("mujer", na=False).sum())

tabla_estrato = tabla_frecuencia(datos_tienda, col_estrato)
if not tabla_estrato.empty:
    estrato_principal = tabla_estrato.iloc[0]["Respuesta"]
    estrato_porcentaje = int(tabla_estrato.iloc[0]["%"])
    tabla_estrato_orden = tabla_estrato.sort_values(
        "Respuesta", key=lambda s: pd.to_numeric(s, errors="coerce")
    ).reset_index(drop=True)
else:
    estrato_principal, estrato_porcentaje = "N/D", 0
    tabla_estrato_orden = tabla_estrato

servicio_promedio = ""
tabla_servicio = tabla_vacia()
if col_servicio is not None:
    notas = pd.to_numeric(datos_tienda[col_servicio], errors="coerce").dropna()
    if len(notas):
        servicio_promedio = round(notas.mean(), 1)
        nombres_nota = {5: "5 · Excelente", 4: "4 · Bueno", 3: "3 · Regular", 2: "2 · Malo", 1: "1 · Muy malo"}
        conteo = notas.round().astype(int).value_counts().reindex([5, 4, 3, 2, 1], fill_value=0)
        conteo.index = [nombres_nota[i] for i in conteo.index]
        tabla_servicio = tabla_desde_conteo(conteo)

tablas = {
    "dias": tabla_dias,
    "horas": tabla_horas,
    "genero": tabla_genero,
    "edades": tabla_edades,
    "estrato": tabla_estrato_orden,
    "ocupacion": tabla_frecuencia(datos_tienda, col_ocupacion),
    "motivo": tabla_frecuencia(datos_tienda, col_motivo),
    "transporte": tabla_frecuencia(datos_tienda, col_transporte),
    "frecuencia": tabla_frecuencia(datos_tienda, col_frecuencia, orden=["1", "2", "3", "4", "5 o más"]),
    "planeaba": tabla_frecuencia(datos_tienda, col_planeaba, orden=["SI", "NO"]),
    "origen": tabla_frecuencia(datos_tienda, col_origen),
    "destino": tabla_frecuencia(datos_tienda, col_destino),
    "alternativa": tabla_competidores(datos_tienda, col_alternativa),
    "no_visito": tabla_frecuencia(datos_tienda, col_no_visito),
    "servicio": tabla_servicio,
}


# =========================================================
# SEGUIMIENTO DE CAMPO (solo en pantalla, no va al PDF)
# =========================================================

DIAS_SEMANA = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]


def hora12(ts):
    if pd.isna(ts):
        return "N/D"
    h = ts.hour % 12 or 12
    return f"{h}:{ts.minute:02d} {'a. m.' if ts.hour < 12 else 'p. m.'}"


def rango_hora(h):
    ini = pd.Timestamp(2000, 1, 1, int(h))
    fin = pd.Timestamp(2000, 1, 1, (int(h) + 1) % 24)
    return f"{hora12(ini)} – {hora12(fin)}"


def nombre_dia(d):
    return f"{DIAS_SEMANA[d.weekday()]} {d.day:02d}/{d.month:02d}/{d.year}"


st.header("Seguimiento de campo")
st.caption("Solo se ve aquí (no sale en el PDF). Sirve para responder cómo fue el trabajo de la persona en campo cada día.")

if col_fecha is None or "_fecha" not in datos_tienda.columns or datos_tienda["_fecha"].dropna().empty:
    st.info("No hay fechas en las encuestas de esta tienda para mostrar el seguimiento.")
else:
    fechas_enc = datos_tienda["_fecha"].dropna()
    if not conteos_tienda.empty and col_fecha in conteos_tienda.columns:
        fechas_cont = leer_fechas(conteos_tienda[col_fecha], convertir_utc)
    else:
        fechas_cont = pd.Series(dtype="datetime64[ns]")

    dias_campo = sorted(set(fechas_enc.dt.date) | set(fechas_cont.dropna().dt.date))
    filas_seg = []
    for d in dias_campo:
        sub = fechas_enc[fechas_enc.dt.date == d]
        n_cont = int((fechas_cont.dt.date == d).sum()) if not fechas_cont.empty else 0
        if sub.empty:
            filas_seg.append({"Día": nombre_dia(d), "Primera encuesta": "—", "Última encuesta": "—",
                              "Encuestas": 0, "Hora con más encuestas": "—", "Conteos": n_cont})
            continue
        hp = sub.dt.hour.value_counts().idxmax()
        filas_seg.append({"Día": nombre_dia(d), "Primera encuesta": hora12(sub.min()),
                          "Última encuesta": hora12(sub.max()), "Encuestas": int(len(sub)),
                          "Hora con más encuestas": rango_hora(hp), "Conteos": n_cont})
    resumen_seg = pd.DataFrame(filas_seg)

    elegido = st.selectbox(
        "Elige el día que quieres ver",
        ["todos"] + dias_campo,
        format_func=lambda d: f"Todos los días ({len(dias_campo)} días de trabajo)" if d == "todos"
        else f"{nombre_dia(d)} · {int((fechas_enc.dt.date == d).sum())} encuestas",
        key=f"dia_seguimiento_{cr_seleccionado}",
    )

    if elegido == "todos":
        st.dataframe(resumen_seg, use_container_width=True, hide_index=True)
    else:
        sub = fechas_enc[fechas_enc.dt.date == elegido]
        s1, s2, s3, s4 = st.columns(4)
        s1.metric("Encuestas del día", int(len(sub)))
        s2.metric("Empezó", hora12(sub.min()) if not sub.empty else "—")
        s3.metric("Terminó", hora12(sub.max()) if not sub.empty else "—")
        s4.metric("Hora con más encuestas",
                  rango_hora(sub.dt.hour.value_counts().idxmax()) if not sub.empty else "—")
        if not sub.empty:
            por_hora = sub.dt.hour.value_counts().sort_index()
            tabla_horas = pd.DataFrame({"Hora": [rango_hora(h) for h in por_hora.index],
                                        "Encuestas": por_hora.values})
            st.markdown("**Encuestas por hora**")
            st.dataframe(tabla_horas, use_container_width=True, hide_index=True)
        if not fechas_cont.empty and (fechas_cont.dt.date == elegido).any():
            c_dia = conteos_tienda[(fechas_cont.dt.date == elegido).values]
            st.markdown("**Conteos de tráfico del día**")
            st.dataframe(pd.DataFrame({
                "Inicio": c_dia.get("hora_inicio", pd.Series(dtype=str)).astype(str).str[:5],
                "Fin": c_dia.get("hora_fin", pd.Series(dtype=str)).astype(str).str[:5],
                "Personas": pd.to_numeric(c_dia.get("conteo_personas"), errors="coerce"),
                "Observación": c_dia.get("observacion", pd.Series(dtype=str)).fillna(""),
            }), use_container_width=True, hide_index=True)
        else:
            st.caption("Ese día no hay conteos de tráfico registrados.")


# =========================================================
# 3. RESUMEN
# =========================================================

st.header("3. Resumen de la tienda")

k1, k2, k3, k4 = st.columns(4)
k1.metric("Encuestas", total_encuestas)
k2.metric("Edad promedio", f"{edad_promedio} años" if edad_promedio != "" else "N/D")
k3.metric("Servicio", f"{servicio_promedio} / 5" if servicio_promedio != "" else "N/D")
k4.metric("Estrato principal", f"{estrato_principal} ({estrato_porcentaje}%)")

k5, k6, k7, k8 = st.columns(4)
k5.metric("Inicio", formato_fecha_hora(fecha_inicio))
k6.metric("Finalización", formato_fecha_hora(fecha_final))
k7.metric("Día con más encuestas", f"{dia_mas_encuestas} ({cantidad_dia_mas})")
k8.metric("Hora pico", hora_pico or "N/D")

if dias_sin_encuestas:
    if len(dias_sin_encuestas) > 10:
        st.warning(
            f"Hay {len(dias_sin_encuestas)} días sin encuestas entre la primera y la última. "
            "Revisa si hay encuestas sueltas de otras fechas."
        )
    else:
        st.warning("Días sin encuestas: " + ", ".join(dias_sin_encuestas))

if edades_invalidas:
    st.caption(f"Se ignoraron {edades_invalidas} edades fuera de rango (menores de 12 o mayores de 99).")

g1, g2 = st.columns(2)
with g1:
    st.subheader("Encuestas por día")
    grafico_barras_app(tablas["dias"], horizontal=False)
with g2:
    st.subheader("Franja horaria")
    grafico_barras_app(tablas["horas"], horizontal=False)

if col_x is not None and col_y is not None:
    puntos = pd.DataFrame({
        "lat": pd.to_numeric(datos_tienda[col_y], errors="coerce"),
        "lon": pd.to_numeric(datos_tienda[col_x], errors="coerce"),
    }).dropna()
    if len(puntos):
        with st.expander("🗺️ Ver en el mapa dónde se hicieron las encuestas"):
            st.map(puntos, color=HEX_ROJO, size=6)


# =========================================================
# 4. PERFIL DEL CLIENTE
# =========================================================

st.header("4. Resultados de la encuesta")

PREGUNTAS_APP = [
    ("1. Edad", "edades", dict(horizontal=False)),
    ("2. Estrato", "estrato", dict(horizontal=False)),
    ("3. Género", "genero", None),
    ("4. ¿De dónde viene?", "origen", {}),
    ("5. ¿A dónde va?", "destino", {}),
    ("6. Ocupación", "ocupacion", {}),
    ("7. Medio utilizado para llegar", "transporte", {}),
    ("8. ¿Dónde compraría?", "alternativa", {}),
    ("9. ¿Por qué compraría ahí?", "motivo", {}),
]
for k in range(0, len(PREGUNTAS_APP), 2):
    columnas_preg = st.columns(2)
    for col, (titulo_p, clave_p, opciones_p) in zip(columnas_preg, PREGUNTAS_APP[k:k + 2]):
        with col:
            st.subheader(titulo_p)
            if opciones_p is None:
                grafico_dona_app(tablas[clave_p])
            else:
                grafico_barras_app(tablas[clave_p], **opciones_p)
            if clave_p == "alternativa":
                st.caption("Los nombres escritos distinto (D1 / d1, Carrulla / Carulla…) se agrupan solos.")

st.header("5. Calificación del servicio")

st.subheader("Calificación del servicio")
grafico_barras_app(tablas["servicio"], max_filas=10)

with st.expander("📋 Ver todas las tablas en detalle"):
    for clave, titulo in [
        ("ocupacion", "Ocupación"), ("motivo", "Motivo de compra"),
        ("transporte", "Medio de llegada"), ("origen", "De dónde viene"),
        ("destino", "Hacia dónde se dirige"), ("alternativa", "Alternativa de compra"),
        ("no_visito", "Por qué no visitó el OXXO más cercano"),
    ]:
        st.write(f"**{titulo}**")
        st.dataframe(tablas[clave], use_container_width=True, hide_index=True)


# =========================================================
# 7. INFORMACIÓN MANUAL
# =========================================================

# =========================================================
# TRÁFICO PEATONAL (conteos de 15 minutos de la encuesta)
# =========================================================

def filtrar_por_rango(tabla):
    """Deja solo los registros dentro del rango de fechas elegido para la tienda."""
    if tabla.empty or col_fecha is None or col_fecha not in tabla.columns:
        return tabla
    try:
        fechas_t = leer_fechas(tabla[col_fecha], convertir_utc).dt.date
        return tabla[fechas_t.isna() | ((fechas_t >= inicio_rango) & (fechas_t <= fin_rango))]
    except NameError:
        return tabla
    except Exception:
        return tabla


conteos_tienda = filtrar_por_rango(conteos_tienda)
cierres_tienda = filtrar_por_rango(cierres_tienda)

trafico = None
st.header("Tráfico peatonal")
if conteos_tienda.empty:
    st.caption("No hay conteos de tráfico registrados en la app para esta tienda.")
else:
    tabla_conteos = pd.DataFrame({
        "Fecha": leer_fechas(conteos_tienda[col_fecha], convertir_utc).dt.strftime("%d/%m/%Y")
        if col_fecha in conteos_tienda.columns else "",
        "Inicio": conteos_tienda["hora_inicio"].astype(str).str[:5] if "hora_inicio" in conteos_tienda.columns else "",
        "Fin": conteos_tienda["hora_fin"].astype(str).str[:5] if "hora_fin" in conteos_tienda.columns else "",
        "Personas": pd.to_numeric(conteos_tienda.get("conteo_personas"), errors="coerce"),
        "Observación": conteos_tienda.get("observacion", pd.Series(dtype=str)).fillna(""),
    })
    tabla_conteos["Franja"] = [franja(leer_hora(h)) for h in conteos_tienda.get("hora_inicio", [None] * len(conteos_tienda))]
    validos = tabla_conteos["Personas"].dropna()
    validos = validos[validos > 0]
    if not validos.empty:
        trafico = {
            "conteos": int(len(validos)),
            "promedio": int(round(validos.mean())),
            "maximo": int(validos.max()),
            "minimo": int(validos.min()),
        }
        t1, t2, t3, t4 = st.columns(4)
        t1.metric("Personas promedio (15 min)", trafico["promedio"])
        t2.metric("Máximo", trafico["maximo"])
        t3.metric("Mínimo", trafico["minimo"])
        t4.metric("Conteos realizados", trafico["conteos"])
        por_franja = tabla_conteos.dropna(subset=["Personas"]).groupby("Franja")["Personas"].mean().round()
        trafico["franjas"] = " | ".join(f"{k}: {int(v)}" for k, v in por_franja.items() if k != "Sin hora")
        if trafico["franjas"]:
            st.caption("Promedio por franja: " + trafico["franjas"])
    with st.expander("Ver todos los conteos"):
        st.dataframe(tabla_conteos, hide_index=True, use_container_width=True)


st.header("6. Información manual")
st.info("Lo que dejes vacío no aparece en el PDF. Lo que viene de la app ya está escrito, y lo puedes corregir.")

# Percepción: el último cierre que escribió la encuestadora en la app
percepcion_app = ""
if "insight" in cierres_tienda.columns:
    textos = cierres_tienda["insight"].dropna().astype(str).str.strip()
    textos = textos[textos != ""]
    if not textos.empty:
        percepcion_app = textos.iloc[-1]

# Radio de influencia: se calcula con la distancia de cada encuestado a la tienda
radio_auto = ""
if info_tienda is not None:
    radio_auto = texto_radios(datos_tienda, col_x, col_y, info_tienda[0], info_tienda[1])

st.subheader("Fotos de la tienda")
fotos_app = {}
if credenciales:
    try:
        fotos_app = fotos_app_arcgis(*credenciales, cr_seleccionado)
    except Exception:
        fotos_app = {}
if fotos_app:
    st.success(f"📷 La persona en campo tomó **{len(fotos_app)} de 3 fotos** en la app (Inicio de tienda). Ya están en el reporte.")
    columnas_fotos = st.columns(3)
    for n, (clave_f, nombre_f) in enumerate(FOTOS_APP):
        with columnas_fotos[n]:
            if clave_f in fotos_app:
                st.image(fotos_app[clave_f], caption=f"{n + 1}. {nombre_f}", use_container_width=True)
            else:
                st.info(f"{n + 1}. {nombre_f}: no se tomó")
else:
    st.info("Esta tienda no tiene fotos de la app (Inicio de tienda). Súbelas aquí abajo si las tienes.")

foto_fachada = st.file_uploader(
    "Cambiar la foto de la fachada (opcional)" if "foto_fachada" in fotos_app else "Foto de la fachada",
    type=["jpg", "jpeg", "png"], key=f"foto_fachada_{cr_seleccionado}",
    help="Si subes una foto aquí, se usa en lugar de la tomada en la app.")
if foto_fachada is None and "foto_fachada" in fotos_app:
    foto_fachada = BytesIO(fotos_app["foto_fachada"])

percepcion = st.text_area(
    "Percepción del servicio" + (" (escrita en la app)" if percepcion_app else ""),
    value=percepcion_app,
    height=220 if percepcion_app else None,
    key=f"percepcion_{cr_seleccionado}",
    placeholder="Escribe aquí la percepción del servicio...",
)

radio = st.text_input(
    "Radio de influencia" + (" (calculado automáticamente)" if radio_auto else ""),
    value=radio_auto,
    key=f"radio_{cr_seleccionado}",
    placeholder="Ejemplo: 100m: 47 | 200m: 48 | 300m: 74 | +300m: 67",
)

i1, i2 = st.columns(2)
with i1:
    imagen_radio = st.file_uploader("Pantallazo del radio de influencia",
                                    type=["jpg", "jpeg", "png"], key=f"imagen_radio_{cr_seleccionado}")
with i2:
    imagen_isocrona = st.file_uploader("Pantallazo de la isócrona",
                                       type=["jpg", "jpeg", "png"], key=f"imagen_isocrona_{cr_seleccionado}")

st.subheader("Insights clave")
insight1 = st.text_area("Insight 1", placeholder="Escribe el primer insight...", key=f"insight1_{cr_seleccionado}")
insight2 = st.text_area("Insight 2", placeholder="Escribe el segundo insight...", key=f"insight2_{cr_seleccionado}")
insight3 = st.text_area("Insight 3", placeholder="Escribe el tercer insight...", key=f"insight3_{cr_seleccionado}")

st.subheader("Registro fotográfico")
fotos_registro = [(BytesIO(fotos_app[k]), nombre) for k, nombre in FOTOS_APP[1:] if k in fotos_app]
if fotos_registro:
    st.caption(f"Ya van {len(fotos_registro)} foto(s) de la app: " + ", ".join(n for _, n in fotos_registro) + ".")
cupo = 4 - len(fotos_registro)
fotos_extra = st.file_uploader(
    f"Fotos adicionales (opcional, máximo {cupo})",
    type=["jpg", "jpeg", "png"],
    accept_multiple_files=True,
    key=f"fotos_{cr_seleccionado}",
)
if len(fotos_extra) > cupo:
    st.warning(f"Solo se usarán las primeras {cupo} fotografías adicionales.")
    fotos_extra = fotos_extra[:cupo]
fotos = fotos_registro + [(f, "") for f in fotos_extra]


# =========================================================
# 8. GENERAR REPORTE
# =========================================================

datos = {
    "cr": cr_seleccionado,
    "nombre": nombre_tienda,
    "encuestas": total_encuestas,
    "periodo": periodo,
    "inicio": formato_fecha_hora(fecha_inicio),
    "finalizacion": formato_fecha_hora(fecha_final),
    "dia_mas_encuestas": dia_mas_encuestas,
    "cantidad_dia_mas": cantidad_dia_mas,
    "hora_pico": hora_pico,
    "hora_local": convertir_utc,
    "edad_promedio": edad_promedio,
    "hombres": hombres,
    "mujeres": mujeres,
    "estrato": estrato_principal,
    "estrato_porcentaje": estrato_porcentaje,
    "servicio_promedio": servicio_promedio,
    "trafico": trafico,
}

manuales = {
    "logo": LOGO_REPO or (logo_subido.getvalue() if logo_subido else None),
    "percepcion": percepcion,
    "radio": radio,
    "foto_fachada": foto_fachada,
    "imagen_radio": imagen_radio,
    "imagen_isocrona": imagen_isocrona,
    "insight1": insight1,
    "insight2": insight2,
    "insight3": insight3,
    "fotos": fotos,
}

st.header("7. Generar reporte")

if not nombre_tienda.strip():
    st.caption("Tip: escribe el nombre de la tienda para que aparezca junto al CR en el PDF.")

if st.button("GENERAR REPORTE PDF", type="primary"):
    try:
        documento = crear_pdf(datos, manuales, tablas)
        nombre_archivo = f"Reporte_EOD_{cr_seleccionado}"
        if nombre_tienda.strip():
            nombre_archivo += "_" + "_".join(nombre_tienda.split())
        st.success("¡Reporte generado correctamente! 🎉")
        st.download_button(
            label="📥 Descargar reporte PDF",
            data=documento,
            file_name=f"{nombre_archivo}.pdf",
            mime="application/pdf",
        )
    except Exception as e:
        st.error(f"No se pudo generar el reporte: {e}")
