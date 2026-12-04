"""Tablero del Índice de Competitividad Regional Agrario (ICRA), valores del script original.

Muestra en Streamlit la misma página que la maqueta (plantilla.html), con los datos de datos/ incrustados.
Las fichas y documentos descargables están en static/ (se crean con generar_documentos.py) y Streamlit los sirve
en app/static/ (enableStaticServing en .streamlit/config.toml).
Ejecutar con:  streamlit run app.py
"""
import base64
import json
import re
from pathlib import Path

import streamlit as st
import streamlit.components.v1 as components

import textos_fichas as TF

st.set_page_config(page_title="ICRA · Tablero", layout="wide", initial_sidebar_state="collapsed")
BASE = Path(__file__).parent
FUENTES = ["valores", "cambio", "indicadores", "mapa", "catalogo"]

# La página ocupa toda la ventana: sin barra de Streamlit ni márgenes.
st.markdown("""<style>
  header[data-testid="stHeader"], [data-testid="stToolbar"], [data-testid="stDecoration"], footer { display: none !important; }
  .block-container, [data-testid="stMainBlockContainer"] { padding: 0 !important; max-width: 100% !important; }
  [data-testid="stAppViewContainer"], [data-testid="stMain"] { overflow: hidden; }
  [data-testid="stVerticalBlock"] { gap: 0 !important; }
  iframe { height: 100vh !important; width: 100% !important; display: block; border: 0; }
</style>""", unsafe_allow_html=True)


@st.cache_data
def pagina(version):
    html = (BASE / "plantilla.html").read_text(encoding="utf-8")
    datos = {k: json.loads((BASE / "datos" / f"icpa_{k}.json").read_text(encoding="utf-8"))["rows"] for k in FUENTES}
    logo = base64.b64encode((BASE / "assets" / "logo_midagri.png").read_bytes()).decode()
    html = html.replace('<div class="ic-logo"></div>',
                        f'<div class="ic-logo"><img src="data:image/png;base64,{logo}" alt="Ministerio de Desarrollo Agrario y Riego"></div>', 1)
    html = html.replace('<p class="ic-pie" id="notas">Fuente: Encuesta Nacional Agropecuaria (ENA).</p>',
                        '<p class="ic-pie" id="notas" style="display:flex;flex-wrap:wrap;justify-content:space-between;gap:4px 16px">'
                        '<span>Fuente: Encuesta Nacional Agropecuaria (ENA).</span>'
                        '<span>Dirección General de Políticas Agrarias - Dirección de Estudios Económicos</span></p>', 1)
    # Tamaño de los descargables de static/ (fichas y documentación), para mostrarlo en los botones.
    archivos = {p.relative_to(BASE / "static").as_posix(): p.stat().st_size for p in (BASE / "static").rglob("*") if p.is_file()}
    scripts = re.findall(r"<script>(.*?)</script>", html, re.S)
    cuerpo = re.sub(r"<script>.*?</script>", "", html, flags=re.S)
    # Sustituto mínimo del entorno del tablero: entrega los datos y dibuja cada vista visible.
    entorno = """
window.__D = %s;
window.IC_ARCH = %s;
window.IC_NOMBRES = %s;
window.__draws = {};
window.dash = {
  colors: [],
  data: (id) => ({ status: 'ok', data: window.__D[id] || [] }),
  draw: (name, fn) => {
    if (fn) { window.__draws[name] = fn; return; }
    document.querySelectorAll(`[data-draw="${name}"]`).forEach((el) => { if (!el.closest('[hidden]')) window.__draws[name](el); });
  },
  calc: () => {}, setLink: () => {}, onData: () => {},
};
""" % (json.dumps(datos, ensure_ascii=False), json.dumps(archivos), json.dumps(TF.NOMBRE, ensure_ascii=False))
    final = """
const __todo = () => Object.keys(window.__draws).forEach((n) => dash.draw(n));
__todo();
let __t; window.addEventListener('resize', () => { clearTimeout(__t); __t = setTimeout(__todo, 150); });
"""
    return f"""<!doctype html><html lang="es"><head><meta charset="utf-8">
<script src="https://cdn.jsdelivr.net/npm/d3@7/dist/d3.min.js"></script>
<style>html, body {{ margin: 0; }}</style></head>
<body><div id="dash-root">{cuerpo}</div><script>{entorno}</script>
{''.join(f'<script>{s}</script>' for s in scripts)}
<script>{final}</script></body></html>"""


# La versión (fecha de los archivos) renueva la página guardada cuando cambian la plantilla, los datos o el logo.
version = max(p.stat().st_mtime for p in [BASE / "plantilla.html", BASE / "textos_fichas.py", BASE / "assets" / "logo_midagri.png", *(BASE / "datos").glob("*.json"),
                                           *(BASE / "static").rglob("*")])
components.html(pagina(version), height=900, scrolling=True)
