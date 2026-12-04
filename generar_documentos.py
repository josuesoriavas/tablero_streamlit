"""Genera los documentos descargables del tablero ICRA en static/:

  static/fichas/ficha_<departamento>.pdf   ficha de resultados de cada departamento (y su vista previa .png)
  static/fichas/fichas_departamentales_ICRA.zip
  static/docs/fichas_tecnicas_indicadores_ICRA.pdf
  static/docs/fichas_tecnicas_subindices_ICRA.pdf
  static/docs/ICRA_calculo_replica.ipynb y .py (réplica del cálculo, de ICPA_rehecho_por_etapas.ipynb)

Usa los mismos datos del tablero (datos/*.json). Ejecutar con:  py generar_documentos.py
"""
import io
import json
import re
import shutil
import unicodedata
import zipfile
from pathlib import Path

import fitz  # PyMuPDF, para la vista previa
import textos_fichas as TF
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Polygon as MPoly
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (Image, KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

BASE = Path(__file__).parent
DAT, OUT = BASE / 'datos', BASE / 'static'
SCRIPTS = BASE.parent / 'scripts_medicion_ICRA'
REPLICA = SCRIPTS / 'ICPA_rehecho_por_etapas.ipynb'   # réplica de la que salen los valores del tablero
# En la copia descargable, las rutas de esta computadora pasan a ser relativas.
_CASA = Path.home().as_posix()
RUTAS = {f'{_CASA}/Documents/02_Datos/Encuestas/ENA': 'datos/ENA', SCRIPTS.resolve().as_posix(): '.'}
LOGO = BASE / 'assets' / 'logo_midagri.png'
FUENTE = 'Fuente: Encuesta Nacional Agropecuaria (ENA).'
AUTOR = 'Dirección General de Políticas Agrarias - Dirección de Estudios Económicos'
TITULO = 'ÍNDICE DE COMPETITIVIDAD REGIONAL AGRARIO (ICRA)'

SUBS = ['Productividad', 'Mercado', 'Tecnología', 'Sostenibilidad', 'Financiamiento', 'Resiliencia', 'Calidad e inocuidad']
NIV_COL = ['#14633a', '#3f9a5e', '#a8d8b5', '#e4f3e8']
NIV_TXT = ['Alto', 'Medio', 'Bajo', 'Muy bajo']
NAVY, VERDE, GRIS, NARANJA, INK, INK2, LINEA = '#0d4a2f', '#1e8a4c', '#9aa5b4', '#e5603b', '#1a2233', '#5d6879', '#e3e6ea'
QUE_MIDE = {
    'Productividad': 'Cuánto y qué tan bien produce el productor con sus recursos: rendimiento y valor de lo vendido por hectárea, '
                     'uso de la tierra, de insumos modernos y de maquinaria, la relación entre ventas y costos, y la diversificación.',
    'Mercado': 'Qué tan articulado está el productor al mercado: si vende su producción agrícola y pecuaria, qué parte vende, '
               'dónde vende, a quién y a qué mercados llega.',
    'Tecnología': 'El acceso del productor a conocimiento y tecnología: capacitación, asistencia técnica, información '
                  'agropecuaria, riego tecnificado y semilla de calidad.',
    'Sostenibilidad': 'Las prácticas que cuidan el agua, el suelo, los pastos y el ambiente: riego, manejo de pastos y residuos, '
                      'control biológico de plagas, buenas prácticas agrícolas y certificación de calidad.',
    'Financiamiento': 'El acceso del productor a servicios financieros y a respaldo institucional: crédito, seguro y ahorro, '
                      'pertenencia a organizaciones, título de propiedad, registro como usuario de agua y experiencia.',
    'Resiliencia': 'La capacidad del productor para enfrentar riesgos climáticos y productivos: producción no afectada, motivos '
                   'para no sembrar, uso de información del clima y cuidado de sus animales.',
    'Calidad e inocuidad': 'Las prácticas que aseguran alimentos sanos: ausencia de minas cercanas, información sobre contaminación, '
                           'almacenamiento, manejo seguro de plaguicidas y sanidad y uso responsable de medicamentos en sus animales.',
}
METODO = ('Cada indicador se expresa en una escala de 0 a 100 para cada productor. El puntaje de un subíndice es el promedio '
          'simple de los indicadores que el productor tiene disponibles, y el ICRA del productor es el promedio de sus subíndices '
          'disponibles, todos con el mismo peso (1/7). El valor de cada departamento, y el nacional, es el promedio de sus '
          'productores ponderado por el factor de expansión de la ENA. Los niveles Alto, Medio, Bajo y Muy bajo agrupan a los '
          'departamentos por cuartiles del ranking (6 departamentos en cada nivel).')

# ---------- tipografía ----------
FONTS = Path('C:/Windows/Fonts')
pdfmetrics.registerFont(TTFont('Arial', str(FONTS / 'arial.ttf')))
pdfmetrics.registerFont(TTFont('Arial-Bold', str(FONTS / 'arialbd.ttf')))
pdfmetrics.registerFont(TTFont('Arial-Italic', str(FONTS / 'ariali.ttf')))
pdfmetrics.registerFontFamily('Arial', normal='Arial', bold='Arial-Bold', italic='Arial-Italic', boldItalic='Arial-Bold')
plt.rcParams['font.family'] = 'Arial'


def est(nombre, **kw):
    base = dict(fontName='Arial', fontSize=9, leading=12, textColor=colors.HexColor(INK))
    base.update(kw)
    return ParagraphStyle(nombre, **base)


S = {
    'h1': est('h1', fontName='Arial-Bold', fontSize=22, leading=26, textColor=colors.HexColor(NAVY)),
    'h2': est('h2', fontName='Arial-Bold', fontSize=13, leading=17, textColor=colors.HexColor(NAVY), spaceBefore=8, spaceAfter=5),
    'h3': est('h3', fontName='Arial-Bold', fontSize=10.5, leading=14, textColor=colors.HexColor(NAVY), spaceBefore=4, spaceAfter=3),
    'sub': est('sub', fontSize=10, leading=13, textColor=colors.HexColor(INK2)),
    'p': est('p', fontSize=9, leading=12.5),
    'pc': est('pc', fontSize=8.5, leading=11),
    'chico': est('chico', fontSize=7.5, leading=9.5, textColor=colors.HexColor(INK2)),
    'et': est('et', fontSize=7.5, leading=9, textColor=colors.HexColor(INK2), alignment=TA_CENTER),
    'kpi': est('kpi', fontName='Arial-Bold', fontSize=17, leading=20, textColor=colors.HexColor(NAVY), alignment=TA_CENTER),
    'kpi2': est('kpi2', fontSize=7.5, leading=9.5, textColor=colors.HexColor(INK2), alignment=TA_CENTER),
    'th': est('th', fontName='Arial-Bold', fontSize=7.5, leading=9, textColor=colors.HexColor(INK2)),
    'td': est('td', fontSize=8, leading=10),
    'tdb': est('tdb', fontName='Arial-Bold', fontSize=8, leading=10),
    'blanco': est('blanco', fontName='Arial-Bold', fontSize=10, leading=13, textColor=colors.white),
    'portada': est('portada', fontName='Arial-Bold', fontSize=26, leading=32, textColor=colors.HexColor(NAVY), alignment=TA_LEFT),
}


def f1(v, signo=False):
    if v is None:
        return '—'
    t = f'{abs(v):.1f}'.replace('.', ',')
    if v < 0 and round(v, 1) != 0:
        return '−' + t
    return ('+' if signo and round(v, 1) > 0 else '') + t


def slug(nombre):
    s = unicodedata.normalize('NFD', nombre).encode('ascii', 'ignore').decode()
    return re.sub(r'[^a-z0-9]+', '_', s.lower()).strip('_')


def esc(t):
    return (str(t or '')).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


def lista_json(v):
    if isinstance(v, str):
        try:
            v = json.loads(v)
        except ValueError:
            return []
    if isinstance(v, dict):
        v = [v[k] for k in sorted(v, key=lambda k: int(k) if str(k).isdigit() else 0)]
    return [json.loads(x) if isinstance(x, str) else x for x in (v or []) if x]


def formula(t):
    return re.sub(r'⟦([^|⟧]*)\|([^⟧]*)⟧', lambda m: f'({m.group(1).strip()}) ÷ ({m.group(2).strip()})', str(t or ''))


# ---------- datos ----------
def cargar(nombre):
    return json.loads((DAT / f'icpa_{nombre}.json').read_text(encoding='utf-8'))['rows']


VAL, CAMBIO, IND, MAPA, CAT = (cargar(k) for k in ['valores', 'cambio', 'indicadores', 'mapa', 'catalogo'])


def ranking(anio, dim):
    f = sorted((r for r in VAL if int(r['anio']) == anio and r['dimension'] == dim and r['ambito'] != 'Nacional'),
               key=lambda r: -r['valor'])
    return {r['ambito']: dict(valor=r['valor'], pos=i + 1, n=len(f)) for i, r in enumerate(f)}


def nac(anio, dim):
    return next((r['valor'] for r in VAL if int(r['anio']) == anio and r['dimension'] == dim and r['ambito'] == 'Nacional'), None)


def nivel(pos, n):
    return 0 if pos <= n / 4 else 1 if pos <= n / 2 else 2 if pos <= 3 * n / 4 else 3


def ind_val(anio, amb, sub, ind):
    return next((r['valor'] for r in IND if int(r['anio']) == anio and r['ambito'] == amb and r['subindice'] == sub
                 and r['indicador'] == ind), None)


DEPS = sorted(ranking(2025, 'ICPA'), key=lambda d: unicodedata.normalize('NFD', d))
GEOS = {r['ambito']: json.loads(r['geometry']) if isinstance(r['geometry'], str) else r['geometry'] for r in MAPA}
ORDEN_IND = {}
for r in CAT:
    ORDEN_IND.setdefault(r['subindice'], [])
    if r['indicador'] not in ORDEN_IND[r['subindice']]:
        ORDEN_IND[r['subindice']].append(r['indicador'])


# ---------- gráficos ----------
def png(fig, dpi=200):
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=dpi, bbox_inches='tight', pad_inches=0.02, transparent=False, facecolor='white')
    plt.close(fig)
    buf.seek(0)
    return buf


def anillos(geom):
    if geom['type'] == 'Polygon':
        return [geom['coordinates'][0]]
    if geom['type'] == 'MultiPolygon':
        return [p[0] for p in geom['coordinates']]
    return []


def fig_mapa(dim, anio, dep, ancho_in=2.4):
    act = ranking(anio, dim)
    fig, ax = plt.subplots(figsize=(ancho_in, ancho_in * 1.42))
    for nombre in sorted(GEOS, key=lambda n: n == dep):
        r = act.get(nombre)
        color = NIV_COL[nivel(r['pos'], r['n'])] if r else '#e8eaee'
        for anillo in anillos(GEOS[nombre]):
            ax.add_patch(MPoly(anillo, closed=True, facecolor=color, edgecolor=NARANJA if nombre == dep else 'white',
                               linewidth=1.6 if nombre == dep else 0.4, zorder=3 if nombre == dep else 2))
    ax.autoscale_view()
    ax.set_aspect('equal')
    ax.axis('off')
    return png(fig)


def fig_subindices(dep, anio=2025):
    filas = []
    for s in SUBS:
        r = ranking(anio, s).get(dep)
        filas.append((s, r['valor'] if r else None, nac(anio, s)))
    fig, ax = plt.subplots(figsize=(4.4, 2.7))
    y = list(range(len(filas)))[::-1]
    for yi, (s, v, n) in zip(y, filas):
        if v is not None:
            ax.barh(yi, v, height=0.56, color=VERDE if (n is None or v >= n) else NARANJA, zorder=2)
            ax.text(v + 0.8, yi, f1(v), va='center', fontsize=7.5, color=INK, fontweight='bold')
        if n is not None:
            ax.plot([n, n], [yi - 0.38, yi + 0.38], color=NAVY, linewidth=2, zorder=3)
    ax.set_yticks(y)
    ax.set_yticklabels([f'{i + 1}. {s}' for i, s in enumerate(SUBS)], fontsize=7.5, color=INK)
    mx = max([v for _, v, _ in filas if v is not None] + [n for _, _, n in filas if n is not None])
    ax.set_xlim(0, mx * 1.15)
    ax.tick_params(axis='x', labelsize=7, colors=INK2)
    ax.tick_params(axis='y', length=0)
    for lado in ['top', 'right', 'left']:
        ax.spines[lado].set_visible(False)
    ax.spines['bottom'].set_color('#c9d0da')
    ax.grid(axis='x', color='#eceff2', zorder=0)
    ax.plot([], [], color=VERDE, linewidth=6, label=f'{dep}: igual o mayor al promedio')
    ax.plot([], [], color=NARANJA, linewidth=6, label='menor al promedio')
    ax.plot([], [], color=NAVY, linewidth=2, label='promedio nacional')
    ax.legend(loc='upper center', bbox_to_anchor=(0.45, -0.1), ncol=3, fontsize=6.5, frameon=False, handlelength=1.2)
    return png(fig)


def fig_ranking_sub(sub, anio=2025):
    act = sorted(ranking(anio, sub).items(), key=lambda kv: kv[1]['pos'])
    n = nac(anio, sub)
    fig, ax = plt.subplots(figsize=(3.4, 4.2))
    y = list(range(len(act)))[::-1]
    for yi, (dep, r) in zip(y, act):
        ax.barh(yi, r['valor'], height=0.66, color=NIV_COL[nivel(r['pos'], r['n'])], zorder=2)
        ax.text(r['valor'] + 0.6, yi, f1(r['valor']), va='center', fontsize=6, color=INK, zorder=4,
                bbox=dict(boxstyle='square,pad=0.05', facecolor='white', edgecolor='none'))
    if n is not None:
        ax.axvline(n, color=NAVY, linestyle=(0, (3, 2)), linewidth=1, zorder=3)
        ax.text(n, len(act) + 0.3, f'Nacional {f1(n)}', ha='center', va='bottom', fontsize=6.5, color=NAVY, fontweight='bold')
    ax.set_ylim(-0.7, len(act) + 1.6)
    ax.set_yticks(y)
    ax.set_yticklabels([d for d, _ in act], fontsize=6.3, color=INK)
    ax.set_xlim(0, max(r['valor'] for _, r in act) * 1.12)
    ax.tick_params(axis='x', labelsize=6, colors=INK2)
    ax.tick_params(axis='y', length=0)
    for lado in ['top', 'right', 'left']:
        ax.spines[lado].set_visible(False)
    ax.spines['bottom'].set_color('#c9d0da')
    return png(fig)


def imagen(buf, ancho):
    from reportlab.lib.utils import ImageReader
    w, h = ImageReader(buf).getSize()
    buf.seek(0)
    return Image(buf, width=ancho, height=ancho * h / w)


# ---------- página ----------
def pagina(etiqueta):
    def dibujar(c, doc):
        W, H = A4
        c.saveState()
        c.drawImage(str(LOGO), 15 * mm, H - 21 * mm, width=48 * mm, height=48 * mm * 201 / 993, mask='auto')
        c.setFont('Arial-Bold', 8.5)
        c.setFillColor(colors.HexColor(NAVY))
        c.drawRightString(W - 15 * mm, H - 13 * mm, TITULO)
        c.setFont('Arial', 8)
        c.setFillColor(colors.HexColor(INK2))
        c.drawRightString(W - 15 * mm, H - 17.5 * mm, etiqueta)
        c.setStrokeColor(colors.HexColor(VERDE))
        c.setLineWidth(1.2)
        c.line(15 * mm, H - 24 * mm, W - 15 * mm, H - 24 * mm)
        c.setStrokeColor(colors.HexColor(LINEA))
        c.setLineWidth(0.6)
        c.line(15 * mm, 15 * mm, W - 15 * mm, 15 * mm)
        c.setFont('Arial', 7)
        c.drawString(15 * mm, 10.5 * mm, FUENTE)
        c.drawRightString(W - 15 * mm, 10.5 * mm, f'{AUTOR}  ·  {doc.page}')
        c.restoreState()
    return dibujar


def documento(ruta, etiqueta, historia):
    doc = SimpleDocTemplate(str(ruta), pagesize=A4, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=29 * mm,
                            bottomMargin=20 * mm, title=f'{etiqueta} · ICRA', author=AUTOR)
    doc.build(historia, onFirstPage=pagina(etiqueta), onLaterPages=pagina(etiqueta))


def tabla(datos, anchos, estilo=(), cab=1):
    t = Table(datos, colWidths=anchos, repeatRows=cab)
    t.setStyle(TableStyle([
        ('FONT', (0, 0), (-1, -1), 'Arial', 8),
        ('VALIGN', (0, 0), (-1, -1), 'MIDDLE'),
        ('LINEBELOW', (0, 0), (-1, cab - 1), 0.8, colors.HexColor('#c9d0da')),
        ('LINEBELOW', (0, cab), (-1, -1), 0.4, colors.HexColor('#eef1f5')),
        ('TOPPADDING', (0, 0), (-1, -1), 3), ('BOTTOMPADDING', (0, 0), (-1, -1), 3),
        ('LEFTPADDING', (0, 0), (-1, -1), 5), ('RIGHTPADDING', (0, 0), (-1, -1), 5),
        *estilo]))
    return t


def color_brecha(b, lim):
    k = 0.15 + 0.55 * min(1, abs(b) / (lim or 1))
    base = (0xe5, 0x60, 0x3b) if b < 0 else (0x1e, 0x8a, 0x4c)
    return colors.Color(*[(1 - k) + k * c / 255 for c in base])


# ---------- ficha departamental ----------
def ficha_departamento(dep, ruta):
    act, ant = ranking(2025, 'ICPA'), ranking(2024, 'ICPA')
    r, a = act[dep], ant.get(dep)
    rc = next((x for x in CAMBIO if x['ambito'] == dep), None)
    niv = nivel(r['pos'], r['n'])
    H = []
    H.append(Paragraph(esc(dep), S['h1']))
    H.append(Spacer(1, 3))
    H.append(Paragraph('Resultados del Índice de Competitividad Regional Agrario, 2024–2025', S['sub']))
    H.append(Spacer(1, 10))

    def caja(et, valor, nota):
        return [Paragraph(et, S['et']), Paragraph(valor, S['kpi']), Paragraph(nota, S['kpi2'])]
    dif = r['valor'] - a['valor'] if a else None
    dp = a['pos'] - r['pos'] if a else 0
    flecha = lambda v: '▲' if v > 0.05 else '▼' if v < -0.05 else '▬'
    cajas = [
        caja('ICRA 2025', f1(r['valor']), f'{flecha(dif)} {f1(dif, True)} frente a 2024' if dif is not None else ''),
        caja('Puesto 2025', f'{r["pos"]}° <font size="9">de {r["n"]}</font>',
             ('mismo puesto que en 2024' if dp == 0 else f'{flecha(dp)} {abs(dp)} {"puesto" if abs(dp) == 1 else "puestos"} frente a 2024')),
        caja('Nivel 2025', NIV_TXT[niv], 'por cuartiles del ranking'),
        caja('Promedio nacional 2025', f1(nac(2025, "ICPA")), f'{f1(r["valor"] - nac(2025, "ICPA"), True)} puntos de brecha'),
    ]
    if rc:
        lo, hi = rc['cambio'] - 1.96 * rc['error_estandar'], rc['cambio'] + 1.96 * rc['error_estandar']
        cajas[0][2] = Paragraph(f'{flecha(rc["cambio"])} {f1(rc["cambio"], True)} frente a 2024 · '
                                f'{"significativo" if rc["significativo"] == "Sí" else "no significativo"}', S['kpi2'])
    k = Table([[c for c in cajas]], colWidths=[45 * mm] * 4)
    k.setStyle(TableStyle([('BOX', (0, 0), (0, 0), 0.6, colors.HexColor(LINEA)), ('BOX', (1, 0), (1, 0), 0.6, colors.HexColor(LINEA)),
                           ('BOX', (2, 0), (2, 0), 0.6, colors.HexColor(LINEA)), ('BOX', (3, 0), (3, 0), 0.6, colors.HexColor(LINEA)),
                           ('VALIGN', (0, 0), (-1, -1), 'TOP'), ('TOPPADDING', (0, 0), (-1, -1), 7), ('BOTTOMPADDING', (0, 0), (-1, -1), 7),
                           ('BACKGROUND', (2, 0), (2, 0), colors.HexColor('#f7f9f8'))]))
    H.append(k)
    H.append(Spacer(1, 10))

    leyenda = Paragraph(' '.join(f'<font color="{c}">■</font> {t}' for c, t in zip(NIV_COL, NIV_TXT)), S['chico'])
    izq = [Paragraph('Nivel del ICRA por departamento, 2025', S['h3']), imagen(fig_mapa('ICPA', 2025, dep), 52 * mm), leyenda]
    der = [Paragraph('Subíndices frente al promedio nacional, 2025', S['h3']), imagen(fig_subindices(dep), 118 * mm)]
    fila = Table([[izq, der]], colWidths=[60 * mm, 120 * mm])
    fila.setStyle(TableStyle([('VALIGN', (0, 0), (-1, -1), 'TOP'), ('LEFTPADDING', (0, 0), (-1, -1), 0)]))
    H.append(fila)
    H.append(Spacer(1, 6))

    H.append(Paragraph('Resultados por subíndice', S['h2']))
    datos = [[Paragraph(t, S['th']) for t in ['Subíndice', '2024', '2025', 'Cambio', 'Nacional 2025', 'Brecha', 'Puesto 2025', 'Nivel']]]
    estilo, puestos = [], []
    for i, s in enumerate(SUBS):
        v, v0 = ranking(2025, s).get(dep), ranking(2024, s).get(dep)
        n = nac(2025, s)
        b = v['valor'] - n if v and n is not None else None
        datos.append([Paragraph(f'{i + 1}. {s}', S['td']), f1(v0['valor']) if v0 else '—', f1(v['valor']) if v else '—',
                      f1(v['valor'] - v0['valor'], True) if v and v0 else '—', f1(n), f1(b, True) if b is not None else '—',
                      f'{v["pos"]}°' if v else '—', NIV_TXT[nivel(v['pos'], v['n'])] if v else '—'])
        if v:
            puestos.append((s, v['pos']))
            nv = nivel(v['pos'], v['n'])
            estilo.append(('BACKGROUND', (7, i + 1), (7, i + 1), colors.HexColor(NIV_COL[nv])))
            if nv < 2:
                estilo.append(('TEXTCOLOR', (7, i + 1), (7, i + 1), colors.white))
        if b is not None:
            estilo.append(('TEXTCOLOR', (5, i + 1), (5, i + 1), colors.HexColor(VERDE if b >= 0 else '#c2410c')))
            estilo.append(('FONT', (5, i + 1), (5, i + 1), 'Arial-Bold', 8))
    datos.append([Paragraph('<b>ICRA</b>', S['td']), f1(a['valor']) if a else '—', f1(r['valor']), f1(dif, True) if dif is not None else '—',
                  f1(nac(2025, 'ICPA')), f1(r['valor'] - nac(2025, 'ICPA'), True), f'{r["pos"]}°', NIV_TXT[niv]])
    u = len(datos) - 1
    estilo += [('FONT', (0, u), (-1, u), 'Arial-Bold', 8), ('LINEABOVE', (0, u), (-1, u), 0.8, colors.HexColor('#c9d0da')),
               ('BACKGROUND', (7, u), (7, u), colors.HexColor(NIV_COL[niv])), ('ALIGN', (1, 0), (-1, -1), 'RIGHT')]
    if niv < 2:
        estilo.append(('TEXTCOLOR', (7, u), (7, u), colors.white))
    H.append(tabla(datos, [50 * mm, 15 * mm, 15 * mm, 16 * mm, 22 * mm, 17 * mm, 22 * mm, 23 * mm], estilo))
    H.append(Spacer(1, 8))

    puestos.sort(key=lambda x: x[1])
    fuertes = ', '.join(f'{s} ({p}°)' for s, p in puestos[:2])
    debiles = ', '.join(f'{s} ({p}°)' for s, p in puestos[-2:][::-1])
    H.append(KeepTogether([Paragraph('Fortalezas y desafíos', S['h2']),
                           Paragraph(f'<b>Mejor ubicado en:</b> {esc(fuertes)}.  <b>Más rezagado en:</b> {esc(debiles)}. '
                                     'Entre paréntesis, el puesto entre 24 departamentos en 2025.', S['p'])]))

    H.append(PageBreak())
    H.append(Paragraph(f'Indicadores de {esc(dep)}, 2024–2025', S['h2']))
    H.append(Paragraph('Puntaje de 0 a 100 de cada indicador. Brecha = departamento − promedio nacional en 2025; '
                       'verde por encima del promedio, naranja por debajo.', S['chico']))
    H.append(Spacer(1, 5))
    datos = [[Paragraph(t, S['th']) for t in ['Indicador', '2024', '2025', 'Nacional 2025', 'Brecha']]]
    estilo = [('ALIGN', (1, 0), (-1, -1), 'RIGHT')]
    for i, s in enumerate(SUBS):
        datos.append([Paragraph(f'<b>{i + 1}. {esc(s)}</b>', S['td']), '', '', '', ''])
        fi = len(datos) - 1
        estilo += [('SPAN', (0, fi), (-1, fi)), ('BACKGROUND', (0, fi), (-1, fi), colors.HexColor('#eef3f0'))]
        filas = []
        for ind in ORDEN_IND.get(s, []):
            v, v0, n = ind_val(2025, dep, s, ind), ind_val(2024, dep, s, ind), ind_val(2025, 'Nacional', s, ind)
            if v is None:
                continue
            filas.append((ind, v0, v, n, (v - n) if n is not None else None))
        lim = max([abs(x[4]) for x in filas if x[4] is not None] or [1])
        for ind, v0, v, n, b in filas:
            datos.append([Paragraph(esc(ind), S['td']), f1(v0), f1(v), f1(n), f1(b, True) if b is not None else '—'])
            fi = len(datos) - 1
            if b is not None:
                estilo += [('BACKGROUND', (4, fi), (4, fi), color_brecha(b, lim)), ('FONT', (4, fi), (4, fi), 'Arial-Bold', 8)]
    H.append(tabla(datos, [100 * mm, 18 * mm, 18 * mm, 24 * mm, 20 * mm], estilo))
    documento(ruta, f'Ficha departamental · {dep}', H)


# ---------- fichas técnicas ----------
def portada(titulo, subtitulo, texto):
    return [Spacer(1, 30 * mm), Paragraph(titulo, S['portada']), Spacer(1, 6), Paragraph(subtitulo, S['sub']), Spacer(1, 14),
            Paragraph('Encuesta Nacional Agropecuaria (ENA) 2024 y 2025', S['p']), Spacer(1, 18),
            Paragraph('Método de cálculo', S['h2']), Paragraph(METODO, S['p']), Spacer(1, 8), *texto, PageBreak()]


def ficha_indicador(num, f):
    filas = [[Paragraph(f'{num}  {esc(TF.nombre(f["indicador"]))}', S['blanco']), '']]
    estilo = [('SPAN', (0, 0), (-1, 0)), ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor(NAVY)),
              ('VALIGN', (0, 0), (-1, -1), 'TOP'), ('BOX', (0, 0), (-1, -1), 0.6, colors.HexColor('#c9d0da')),
              ('LINEBELOW', (0, 1), (-1, -1), 0.4, colors.HexColor('#e6e9ee')),
              ('BACKGROUND', (0, 1), (0, -1), colors.HexColor('#f4f6f5')),
              ('TOPPADDING', (0, 0), (-1, -1), 4), ('BOTTOMPADDING', (0, 0), (-1, -1), 4)]

    def fila(et, contenido):
        filas.append([Paragraph(f'<b>{et}</b>', S['pc']), contenido if isinstance(contenido, (list, Table)) else Paragraph(esc(contenido), S['pc'])])
    ind, bloques, pasos = f['indicador'], lista_json(f.get('bloques')), lista_json(f.get('pasos'))
    otros = re.search(r'también en (.+?)\.', f.get('nota') or '')
    fila('Subíndice', f['subindice'] + (f'. Compartido con: {otros.group(1)}' if otros else ''))
    fila('Definición', TF.DEFINICION[ind])
    fila('Tipo de indicador', TF.tipo_indicador(f.get('tipo')))
    fila('Unidad de medida', TF.unidad_medida(pasos))
    fila('Universo', TF.universo(bloques, ind))
    if bloques:
        st = est('v', fontSize=7.5, leading=9.5)
        sg = est('vg', fontSize=7, leading=9, textColor=colors.HexColor(INK2))
        datos = [[Paragraph(f'<b>{t}</b>', sg) for t in ['Pregunta', 'Tipo de respuesta', 'Registro', 'Tratamiento']]]
        est_v = [('VALIGN', (0, 0), (-1, -1), 'TOP'), ('LINEBELOW', (0, 0), (-1, 0), 0.5, colors.HexColor('#c9d0da')),
                 ('LEFTPADDING', (0, 0), (-1, -1), 2), ('RIGHTPADDING', (0, 0), (-1, -1), 4),
                 ('TOPPADDING', (0, 0), (-1, -1), 2), ('BOTTOMPADDING', (0, 0), (-1, -1), 2)]
        for b in bloques:
            datos.append([Paragraph(esc(b.get('t')), st), Paragraph(esc(TF.tipo_respuesta(b.get('tipo'))), st),
                          Paragraph(esc(TF.UNIDAD_REGISTRO.get(b.get('nivel'), b.get('nivel'))), st),
                          Paragraph(esc(TF.TRATAMIENTO[b['uso']]) if b.get('uso') else '—', st)])
            its = lista_json(b.get('items'))
            if its:
                con = any(x.get('puntaje') is not None for x in its)
                txt = '; '.join(esc(x.get('texto')) + (f' ({x["puntaje"]})' if x.get('puntaje') is not None else '') for x in its)
                datos.append([Paragraph(f'<b>{"Codificación" if con else "Ítems"}:</b> {txt}.', sg), '', '', ''])
                est_v.append(('SPAN', (0, len(datos) - 1), (-1, len(datos) - 1)))
            est_v.append(('LINEBELOW', (0, len(datos) - 1), (-1, len(datos) - 1), 0.3, colors.HexColor('#e6e9ee')))
        tv = Table(datos, colWidths=[54 * mm, 27 * mm, 22 * mm, 33 * mm])
        tv.setStyle(TableStyle(est_v))
        fila('Variables de la ENA', tv)
    norm, obs, partes = None, [], []
    for p in pasos:
        if p.get('t') == 'Escala de 0 a 100':
            norm = TF.normalizacion(p.get('n'))
        o = TF.observacion(p.get('n'))
        if o and o not in obs:
            obs.append(o)
    for i, p in enumerate((p for p in pasos if p.get('t') != 'Valor del departamento'), 1):
        et = TF.ETIQUETA_PASO.get(p.get('t'), p.get('t'))
        partes.append(Paragraph(f'<b>{i}. {esc(et)}:</b> {esc(formula(TF.formula_tecnica(p.get("f") or "")))}', S['pc']))
    if partes:
        fila('Fórmula de cálculo', partes)
    if norm:
        fila('Normalización', norm)
    fila('Agregación', 'Valor = Σ (factor de expansión × puntaje) ÷ Σ factor de expansión; productores con dato.')
    fila('Desagregación', 'Nacional y departamental (24 departamentos).')
    fila('Periodicidad', 'Anual.')
    fila('Fuente', 'INEI, Encuesta Nacional Agropecuaria (ENA) 2024 y 2025.')
    if obs:
        fila('Observaciones', [Paragraph(esc(o), S['pc']) for o in obs])
    t = Table(filas, colWidths=[38 * mm, 142 * mm])
    t.setStyle(TableStyle(estilo))
    return [t, Spacer(1, 9)]


def fichas_indicadores(ruta):
    H = portada('Fichas técnicas de los indicadores', TITULO,
                [Paragraph('Contenido de cada ficha: definición, tipo de indicador, unidad de medida, universo, variables de la ENA, '
                           'fórmula de cálculo, normalización, agregación, desagregación, periodicidad, fuente y observaciones. '
                           'Indicadores compartidos por dos subíndices: una ficha en cada uno.', S['p'])])
    for i, s in enumerate(SUBS, 1):
        H.append(Paragraph(f'{i}. {esc(s)}', S['h2']))
        fichas = sorted((r for r in CAT if r['subindice'] == s), key=lambda r: int(r.get('orden') or 0))
        for j, f in enumerate(fichas, 1):
            H.append(KeepTogether(ficha_indicador(f'{i}.{j}', f)))
        if i < len(SUBS):
            H.append(PageBreak())
    documento(ruta, 'Fichas técnicas de los indicadores', H)


def fichas_subindices(ruta):
    H = portada('Fichas técnicas de los subíndices', TITULO,
                [Paragraph('El ICRA reúne siete subíndices. Cada ficha explica qué mide el subíndice, qué indicadores lo '
                           'componen y cómo se ubicaron los departamentos en 2025.', S['p'])])
    for i, s in enumerate(SUBS, 1):
        H += pagina_subindice(i, s)
        if i < len(SUBS):
            H.append(PageBreak())
    documento(ruta, 'Fichas técnicas de los subíndices', H)


def pagina_subindice(i, s):
    H = []
    if True:
        n24, n25 = nac(2024, s), nac(2025, s)
        H.append(Paragraph(f'{i}. {esc(s)}', S['h1']))
        H.append(Spacer(1, 6))
        H.append(Paragraph('Qué mide', S['h3']))
        H.append(Paragraph(QUE_MIDE[s], S['p']))
        H.append(Paragraph('Cómo se calcula', S['h3']))
        inds = ORDEN_IND.get(s, [])
        H.append(Paragraph(f'Promedio simple de sus {len(inds)} indicadores para cada productor, en escala de 0 a 100. '
                           'Entra al ICRA con un peso de 1/7, igual que los demás subíndices. El valor de cada departamento es el '
                           'promedio de sus productores ponderado por el factor de expansión de la ENA.', S['p']))
        H.append(Spacer(1, 4))
        k = Table([[Paragraph('Promedio nacional 2024', S['et']), Paragraph('Promedio nacional 2025', S['et']), Paragraph('Cambio', S['et'])],
                   [Paragraph(f1(n24), S['kpi']), Paragraph(f1(n25), S['kpi']),
                    Paragraph(f1(n25 - n24, True) if n24 is not None and n25 is not None else '—', S['kpi'])]],
                  colWidths=[40 * mm] * 3)
        k.setStyle(TableStyle([('BOX', (0, 0), (-1, -1), 0.6, colors.HexColor(LINEA)), ('LINEBEFORE', (1, 0), (-1, -1), 0.6, colors.HexColor(LINEA)),
                               ('TOPPADDING', (0, 0), (-1, -1), 5), ('BOTTOMPADDING', (0, 0), (-1, -1), 5)]))
        H.append(k)
        H.append(Spacer(1, 6))
        datos = [[Paragraph(t, S['th']) for t in ['Indicador', 'Definición operacional', 'Nacional 2025']]]
        for ind in inds:
            f = next((r for r in CAT if r['subindice'] == s and r['indicador'] == ind), {})
            datos.append([Paragraph(f'<b>{esc(TF.nombre(ind))}</b>', S['td']), Paragraph(esc(f.get('definicion') or f.get('calculo')), S['td']),
                          f1(ind_val(2025, 'Nacional', s, ind))])
        izq = [Paragraph('Indicadores que lo componen', S['h3']),
               tabla(datos, [30 * mm, 70 * mm, 16 * mm], [('VALIGN', (0, 0), (-1, -1), 'TOP'), ('ALIGN', (2, 0), (2, -1), 'RIGHT')])]
        der = [Paragraph('Ranking departamental, 2025', S['h3']), imagen(fig_ranking_sub(s), 60 * mm),
               Paragraph(' '.join(f'<font color="{c}">■</font> {t}' for c, t in zip(NIV_COL, NIV_TXT)), S['chico'])]
        t = Table([[izq, der]], colWidths=[118 * mm, 62 * mm])
        t.setStyle(TableStyle([('VALIGN', (0, 0), (-1, -1), 'TOP'), ('LEFTPADDING', (0, 0), (-1, -1), 0)]))
        H.append(t)
    return H


def fichas_sueltas(carpeta):
    """Una ficha en PDF por indicador (de cada subíndice) y por subíndice, para enlazarlas desde el tablero."""
    (carpeta / 'indicadores').mkdir(parents=True, exist_ok=True)
    (carpeta / 'subindices').mkdir(parents=True, exist_ok=True)
    for i, s in enumerate(SUBS, 1):
        documento(carpeta / 'subindices' / f'ficha_{slug(s)}.pdf', f'Ficha técnica del subíndice {s}', pagina_subindice(i, s))
        fichas = sorted((r for r in CAT if r['subindice'] == s), key=lambda r: int(r.get('orden') or 0))
        for j, f in enumerate(fichas, 1):
            documento(carpeta / 'indicadores' / f'ficha_{slug(s)}__{slug(f["indicador"])}.pdf',
                      f'Ficha técnica del indicador · {s}', ficha_indicador(f'{i}.{j}', f))


def vista_previa(pdf, png_ruta, zoom=1.6):
    with fitz.open(str(pdf)) as d:
        d[0].get_pixmap(matrix=fitz.Matrix(zoom, zoom)).save(str(png_ruta))


def main():
    fichas, docs = OUT / 'fichas', OUT / 'docs'
    for c in (fichas, docs):
        c.mkdir(parents=True, exist_ok=True)
    for dep in DEPS:
        pdf = fichas / f'ficha_{slug(dep)}.pdf'
        ficha_departamento(dep, pdf)
        vista_previa(pdf, fichas / f'ficha_{slug(dep)}.png')
        print('ficha', dep)
    with zipfile.ZipFile(fichas / 'fichas_departamentales_ICRA.zip', 'w', zipfile.ZIP_DEFLATED) as z:
        for dep in DEPS:
            z.write(fichas / f'ficha_{slug(dep)}.pdf', f'ficha_{slug(dep)}.pdf')
    fichas_indicadores(docs / 'fichas_tecnicas_indicadores_ICRA.pdf')
    fichas_subindices(docs / 'fichas_tecnicas_subindices_ICRA.pdf')
    fichas_sueltas(docs)
    for nombre in ['fichas_tecnicas_indicadores_ICRA', 'fichas_tecnicas_subindices_ICRA']:
        with fitz.open(str(docs / f'{nombre}.pdf')) as d:
            d[1].get_pixmap(matrix=fitz.Matrix(1.2, 1.2)).save(str(docs / f'{nombre}.png'))
    for viejo in docs.glob('icpa_ena2025_2024_comparable.*'):
        viejo.unlink()
    texto = REPLICA.read_text(encoding='utf-8')
    for ruta, nueva in RUTAS.items():
        texto = texto.replace(ruta, nueva).replace(ruta.replace('/', '\\\\'), nueva)   # también con \ escapada en el JSON
    (docs / 'ICRA_calculo_replica.ipynb').write_text(texto, encoding='utf-8')
    celdas = json.loads(texto)['cells']
    py = ['# Cálculo del ICRA: réplica en Python (exportada del notebook ICRA_calculo_replica.ipynb)\n']
    for c in celdas:
        fuente = ''.join(c['source'])
        py.append(fuente if c['cell_type'] == 'code' else '\n'.join('# ' + l for l in fuente.splitlines()))
    (docs / 'ICRA_calculo_replica.py').write_text('\n\n'.join(py) + '\n', encoding='utf-8')
    print('listo')


if __name__ == '__main__':
    main()
