"""Genera los documentos descargables del tablero ICRA en static/:

  static/fichas/ficha_<departamento>_<año>.pdf      resultados de cada departamento en cada año (y su vista previa .png)
  static/fichas/fichas_departamentales_ICRA_<año>.zip
  static/docs/indicadores/ficha_<codigo>.pdf        ficha técnica de cada indicador, tomada del Word final de fichas
  static/docs/subindices/ficha_<subíndice>.pdf      ficha técnica de cada subíndice, tomada del mismo Word
  static/docs/fichas_tecnicas_{indicadores,subindices}_ICRA.pdf
  static/docs/ICRA_metodo_RMarkdown.Rmd y .qmd      script de cálculo en R, copiado de calculo_ICRA_final
  static/docs/ICRA_metodo.html                      el mismo script con sus resultados, para leerlo en la pestaña Método
  static/docs/ICRA_script_R.zip                     lo mismo, con los archivos que necesita para ejecutarse
  static/docs/Informe_ICRA_2023_2025.pdf            informe (y su vista previa .png), tomado del Word de ICRA_final
  static/docs/ICRA_resultados_2022_2025.xlsx        Excel de resultados, copiado de ICRA_final

Antes hay que actualizar datos/*.json con calculo_ICRA_final/4_actualizar_tablero.R.
Ejecutar con:  py generar_documentos.py            (todo; necesita Microsoft Word)
               py generar_documentos.py fichas     (solo las fichas departamentales)
               py generar_documentos.py tecnicas   (solo las fichas técnicas y el script)
               py generar_documentos.py informe    (solo el informe y el Excel de resultados)
               py generar_documentos.py script     (solo el script en R)
"""
import io
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
from pathlib import Path

import fitz  # PyMuPDF, para la vista previa
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import PIL.Image
from matplotlib.patches import Polygon as MPoly
from reportlab import rl_config
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT, TA_RIGHT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.units import mm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import (Image, KeepTogether, PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table,
                                TableStyle)

rl_config.useA85 = 0          # imágenes en binario: PDF más ligeros
BASE = Path(__file__).parent
DAT, OUT = BASE / 'datos', BASE / 'static'
CALCULO = BASE.parent / 'calculo_ICRA_final'
FINALES = BASE.parent / 'ICRA_final'
FICHAS_WORD = BASE.parent / 'Documentos a revisar - final' / 'Fichas_tecnicas_ICRA_final.docx'
# Lo que cambia en las copias descargables: rutas de esta computadora y nombres de personas
PUBLICO = {f'{Path.home().as_posix()}/Documents/02_Datos/Encuestas/ENA': 'ENA', 'la revisión de Richar': 'la revisión técnica'}
LOGO = BASE / 'assets' / 'logo_midagri.png'
FUENTE = 'Fuente: Encuesta Nacional Agropecuaria (ENA).'
AUTOR = 'Dirección General de Políticas Agrarias - Dirección de Estudios Económicos'
TITULO = 'ÍNDICE DE COMPETITIVIDAD REGIONAL AGRARIO (ICRA)'

SUBS = ['Productividad', 'Mercado', 'Tecnología', 'Sostenibilidad', 'Financiamiento', 'Resiliencia', 'Calidad']
NIV_COL = ['#14633a', '#3f9a5e', '#c3e6cc']
NIV_TXT = ['Alto', 'Medio', 'Bajo']
NAVY, VERDE, GRIS, NARANJA, INK, INK2, LINEA = '#0d4a2f', '#1e8a4c', '#9aa5b4', '#e5603b', '#1a2233', '#5d6879', '#e3e6ea'
METODO = ('<b>Cómo leer esta ficha.</b> Todos los puntajes van de 0 a 100: más es mejor. <b>Nivel Alto:</b> el departamento supera al promedio '
          'nacional más allá del margen de error. <b>Bajo:</b> queda por debajo más allá del margen. <b>Medio:</b> no se distingue del promedio. '
          'No se numeran puestos, porque la diferencia entre departamentos vecinos suele ser menor que el margen de error. '
          'El ICRA es el promedio simple de los siete subíndices.')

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
    'thd': est('thd', fontName='Arial-Bold', fontSize=7.5, leading=9, textColor=colors.HexColor(INK2), alignment=TA_RIGHT),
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


# ---------- datos ----------
def cargar(nombre):
    return json.loads((DAT / f'icpa_{nombre}.json').read_text(encoding='utf-8'))['rows']


VAL, CAMBIO, IND, MAPA, CAT = (cargar(k) for k in ['valores', 'cambio', 'indicadores', 'mapa', 'catalogo'])


def deptos(anio, dim):
    return {r['ambito']: dict(valor=r['valor'], margen=r['margen'], niv=NIV_TXT.index(r['nivel']))
            for r in VAL if int(r['anio']) == anio and r['dimension'] == dim and r['ambito'] != 'Nacional'}


def nac(anio, dim):
    return next((r['valor'] for r in VAL if int(r['anio']) == anio and r['dimension'] == dim and r['ambito'] == 'Nacional'), None)


def ind_val(anio, amb, ind):
    return next((r for r in IND if int(r['anio']) == anio and r['ambito'] == amb and r['indicador'] == ind), None)


ANIOS = sorted({int(r['anio']) for r in VAL})
DEPS = sorted(deptos(ANIOS[-1], 'ICPA'), key=lambda d: unicodedata.normalize('NFD', d))
GEOS = {r['ambito']: json.loads(r['geometry']) if isinstance(r['geometry'], str) else r['geometry'] for r in MAPA}

# ---------- gráficos ----------
def png(fig, dpi=200):
    buf = io.BytesIO()
    fig.savefig(buf, format='png', dpi=dpi, bbox_inches='tight', pad_inches=0.02, transparent=False, facecolor='white')
    plt.close(fig)
    ligera = io.BytesIO()                                                # 64 colores bastan para estos gráficos y pesan la mitad
    PIL.Image.open(buf).convert('RGB').quantize(64, dither=PIL.Image.Dither.NONE).save(ligera, 'PNG')
    ligera.seek(0)
    return ligera


def anillos(geom):
    if geom['type'] == 'Polygon':
        return [geom['coordinates'][0]]
    if geom['type'] == 'MultiPolygon':
        return [p[0] for p in geom['coordinates']]
    return []


def fig_mapa(dim, anio, dep, ancho_in=2.4):
    act = deptos(anio, dim)
    fig, ax = plt.subplots(figsize=(ancho_in, ancho_in * 1.42))
    for nombre in sorted(GEOS, key=lambda n: n == dep):
        r = act.get(nombre)
        color = NIV_COL[r['niv']] if r else '#e8eaee'
        for anillo in anillos(GEOS[nombre]):
            ax.add_patch(MPoly(anillo, closed=True, facecolor=color, edgecolor=NARANJA if nombre == dep else 'white',
                               linewidth=1.6 if nombre == dep else 0.4, zorder=3 if nombre == dep else 2))
    ax.autoscale_view()
    ax.set_aspect('equal')
    ax.axis('off')
    return png(fig)


def fig_subindices(dep, anio):
    filas = []
    for s in SUBS:
        r = deptos(anio, s)[dep]
        filas.append((s, r['valor'], r['margen'], r['niv'], nac(anio, s)))
    fig, ax = plt.subplots(figsize=(4.4, 2.7))
    y = list(range(len(filas)))[::-1]
    for yi, (s, v, m, niv, n) in zip(y, filas):
        ax.barh(yi, v, height=0.56, color=NIV_COL[niv], zorder=2)
        ax.plot([max(0, v - m), v + m], [yi, yi], color=INK2, linewidth=1.2, zorder=3)
        x = v + m + 0.8 if not -0.5 < n - (v + m) < 7 else n + 0.8        # el número no tapa la línea del promedio
        ax.text(x, yi, f1(v), va='center', fontsize=7.5, color=INK, fontweight='bold', zorder=5)
        ax.plot([n, n], [yi - 0.38, yi + 0.38], color=NARANJA, linewidth=2, zorder=4)
    ax.set_yticks(y)
    ax.set_yticklabels([f'{i + 1}. {s}' for i, s in enumerate(SUBS)], fontsize=7.5, color=INK)
    mx = max(max(v + m, n) for _, v, m, _, n in filas) + 3
    ax.set_xlim(0, mx * 1.15)
    ax.tick_params(axis='x', labelsize=7, colors=INK2)
    ax.tick_params(axis='y', length=0)
    for lado in ['top', 'right', 'left']:
        ax.spines[lado].set_visible(False)
    ax.spines['bottom'].set_color('#c9d0da')
    ax.grid(axis='x', color='#eceff2', zorder=0)
    ax.plot([], [], color=NARANJA, linewidth=2, label='promedio nacional')
    ax.plot([], [], color=INK2, linewidth=1.2, label='margen de error al 95 %')
    ax.legend(loc='upper center', bbox_to_anchor=(0.45, -0.1), ncol=2, fontsize=6.5, frameon=False, handlelength=1.2)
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
        for fuente in ('Arial', 'Arial-Bold'):                           # mismas letras y en el mismo orden: todas las fichas incrustan la misma tipografía
            pdfmetrics.getFont(fuente).splitString('áéíóúñÁÉÍÓÚÑ–−±·■«»—', c._doc)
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
def ficha_departamento(dep, anio, ruta):
    """Resultados del departamento en ese año; los puntajes de los años anteriores van al lado, como referencia."""
    anios = [x for x in ANIOS if x <= anio]
    periodo = f'{anios[0]}–{anio}' if len(anios) > 1 else str(anio)
    libre = 16 * mm * (len(ANIOS) - len(anios))                          # ancho de los años que no van en esta ficha
    r, n = deptos(anio, 'ICPA')[dep], nac(anio, 'ICPA')
    rc = next((x for x in CAMBIO if x['ambito'] == dep and int(x['anio']) == anio), None)       # el primer año no tiene con qué compararse
    H = [Paragraph(esc(dep), S['h1']), Spacer(1, 3),
         Paragraph(f'Resultados del Índice de Competitividad Regional Agrario, {periodo}', S['sub']), Spacer(1, 10)]

    def caja(et, valor, nota):
        return [Paragraph(et, S['et']), Paragraph(valor, S['kpi']), Paragraph(nota, S['kpi2'])]
    cajas = [
        caja(f'ICRA {anio}', f1(r['valor']), f'± {f1(r["margen"])} de margen de error'),
        caja(f'Nivel {anio}', NIV_TXT[r['niv']], 'frente al promedio nacional'),
        caja(f'Promedio nacional {anio}', f1(n), f'{f1(r["valor"] - n, True)} puntos de brecha'),
    ]
    if rc:
        cajas.append(caja(f'Cambio {anios[-2]}–{anio}', f1(rc['cambio'], True), 'supera el margen de error' if rc['significativo'] == 'Sí' else 'dentro del margen de error'))
    k = Table([cajas], colWidths=[180 * mm / len(cajas)] * len(cajas))
    k.setStyle(TableStyle([('BOX', (0, 0), (-1, -1), 0.6, colors.HexColor(LINEA)), ('INNERGRID', (0, 0), (-1, -1), 0.6, colors.HexColor(LINEA)),
                           ('VALIGN', (0, 0), (-1, -1), 'TOP'), ('TOPPADDING', (0, 0), (-1, -1), 7), ('BOTTOMPADDING', (0, 0), (-1, -1), 7)]))
    H += [k, Spacer(1, 10)]

    leyenda = Paragraph(' '.join(f'<font color="{c}">■</font> {t}' for c, t in zip(NIV_COL, NIV_TXT)), S['chico'])
    izq = [Paragraph(f'Nivel del ICRA por departamento, {anio}', S['h3']), imagen(fig_mapa('ICPA', anio, dep), 52 * mm), leyenda]
    der = [Paragraph(f'Subíndices frente al promedio nacional, {anio}', S['h3']), imagen(fig_subindices(dep, anio), 118 * mm)]
    fila = Table([[izq, der]], colWidths=[60 * mm, 120 * mm])
    fila.setStyle(TableStyle([('VALIGN', (0, 0), (-1, -1), 'TOP'), ('LEFTPADDING', (0, 0), (-1, -1), 0)]))
    H += [fila, Spacer(1, 6), Paragraph('Resultados por subíndice', S['h2'])]

    datos = [[Paragraph(t, S['th']) for t in ['Subíndice', *map(str, anios), '± margen', f'Nacional {anio}', 'Brecha', f'Nivel {anio}']]]
    estilo, brechas = [('ALIGN', (1, 0), (-1, -1), 'RIGHT')], []
    for i, s in enumerate(['ICPA', *SUBS]):
        v, ns = {x: deptos(x, s)[dep] for x in anios}, nac(anio, s)
        b = v[anio]['valor'] - ns
        if i:
            brechas.append((s, b, v[anio]['niv']))
        datos.append([Paragraph(f'{i}. {s}' if i else '<b>ICRA</b>', S['td']), *(f1(v[x]['valor']) for x in anios), f1(v[anio]['margen']), f1(ns), f1(b, True),
                      NIV_TXT[v[anio]['niv']]])
        estilo += [('BACKGROUND', (-1, i + 1), (-1, i + 1), colors.HexColor(NIV_COL[v[anio]['niv']])),
                   ('TEXTCOLOR', (-1, i + 1), (-1, i + 1), colors.white if v[anio]['niv'] < 2 else colors.HexColor(INK)),
                   ('TEXTCOLOR', (-2, i + 1), (-2, i + 1), colors.HexColor(VERDE if b >= 0 else '#c2410c')), ('FONT', (-2, i + 1), (-2, i + 1), 'Arial-Bold', 8)]
    for x in datos[0][1:]:
        x.style = S['thd']
    estilo += [('FONT', (0, 1), (-1, 1), 'Arial-Bold', 8), ('LINEBELOW', (0, 1), (-1, 1), 0.8, colors.HexColor('#c9d0da'))]
    H += [tabla(datos, [48 * mm + libre, *[16 * mm] * len(anios), 20 * mm, 24 * mm, 18 * mm, 22 * mm], estilo), Spacer(1, 8)]

    def lista(niv):
        x = sorted((b for b in brechas if b[2] == niv), key=lambda b: -abs(b[1]))
        return ', '.join(f'{esc(s)} ({f1(b, True)})' for s, b, _ in x) or 'ninguno'
    H.append(KeepTogether([Paragraph('Fortalezas y desafíos', S['h2']),
                           Paragraph(f'<b>Por encima del promedio nacional:</b> {lista(0)}.<br/><b>Por debajo:</b> {lista(2)}.<br/>'
                                     f'<b>No se distinguen del promedio:</b> {lista(1)}.<br/>Entre paréntesis, la brecha en puntos en {anio}.', S['p']),
                           Spacer(1, 6), Paragraph(METODO, S['chico'])]))

    H += [PageBreak(), Paragraph(f'Indicadores de {esc(dep)}, {periodo}', S['h2']),
          Paragraph(f'Puntaje de 0 a 100 de cada indicador: más es mejor. Brecha = departamento − promedio nacional en {anio}; verde por encima, naranja por debajo. '
                    '*&nbsp;Dato poco preciso: margen de error mayor de 10 puntos o menos de 30 productores en la muestra.', S['chico']), Spacer(1, 5)]
    datos = [[Paragraph(t, S['th']) for t in ['Indicador', *map(str, anios), f'Nacional {anio}', 'Brecha']]]
    estilo = [('ALIGN', (1, 0), (-1, -1), 'RIGHT')]
    for i, s in enumerate(SUBS, 1):
        datos.append([Paragraph(f'<b>{i}. {esc(s)}</b>', S['td'])] + [''] * (len(anios) + 2))
        fi = len(datos) - 1
        estilo += [('SPAN', (0, fi), (-1, fi)), ('BACKGROUND', (0, fi), (-1, fi), colors.HexColor('#eef3f0'))]
        filas = [(c, [ind_val(x, dep, c['indicador']) for x in anios], ind_val(anio, 'Nacional', c['indicador'])['valor']) for c in CAT if c['subindice'] == s]
        lim = max(abs(v[-1]['valor'] - ni) for _, v, ni in filas)
        for c, v, ni in filas:
            b = v[-1]['valor'] - ni
            datos.append([Paragraph(f'{c["codigo"]} {esc(c["rotulo"])}', S['td']), *(f1(x['valor']) + (' *' if x['poco_preciso'] else '') for x in v), f1(ni), f1(b, True)])
            fi = len(datos) - 1
            estilo += [('BACKGROUND', (-1, fi), (-1, fi), color_brecha(b, lim)), ('FONT', (-1, fi), (-1, fi), 'Arial-Bold', 8)]
    for x in datos[0][1:]:
        x.style = S['thd']
    H.append(tabla(datos, [92 * mm + libre * 17 / 16, *[17 * mm] * len(anios), 20 * mm, 17 * mm], estilo))
    documento(ruta, f'Ficha departamental · {dep}, {anio}', H)


# ---------- fichas técnicas: salen del Word final, una por página ----------
EXPORTAR = """param($o, $s)
$w = New-Object -ComObject Word.Application; $w.Visible = $false; $w.DisplayAlerts = 0
try { $d = $w.Documents.Open($o, $false, $false)
  [void]$d.Content.Find.Execute(' (revisar pertinencia)', $false, $false, $false, $false, $false, $true, 0, $false, '', 2)   # marca interna: no va en el tablero
  $d.SaveAs2($s, 17); $d.Close([ref]0) }
finally { $w.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($w) }"""


def word_a_pdf(word, t):
    (t / 'exportar.ps1').write_text(EXPORTAR, encoding='utf-8-sig')
    shutil.copy(word, t / 'copia.docx')                                  # copia: el Word original no se abre
    subprocess.run(['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', str(t / 'exportar.ps1'), str(t / 'copia.docx'), str(t / 'copia.pdf')], check=True)
    return t / 'copia.pdf'


def informe_y_resultados(docs):
    destino = docs / 'Informe_ICRA_2023_2025.pdf'
    with tempfile.TemporaryDirectory() as t:
        with fitz.open(str(word_a_pdf(FINALES / 'Informe_ICRA_2023_2025.docx', Path(t)))) as pdf:
            pdf.set_metadata({'title': 'Índice de Competitividad Regional Agrario (ICRA), 2023-2025', 'author': AUTOR})
            pdf.del_xml_metadata()
            pdf.save(str(destino), garbage=4, deflate=True)
    vista_previa(destino, destino.with_suffix('.png'), 1.4)
    # El Excel se copia parte por parte, para conservar sus fórmulas y sus valores; solo se quitan los nombres de personas y la ruta
    with zipfile.ZipFile(FINALES / 'ICRA_resultados_finales_2022_2025.xlsx') as de, \
            zipfile.ZipFile(docs / 'ICRA_resultados_2022_2025.xlsx', 'w', zipfile.ZIP_DEFLATED) as a:
        for parte in de.namelist():
            datos = de.read(parte)
            if parte.endswith('.xml'):
                texto = datos.decode('utf-8')
                for interno, publico in PUBLICO.items():
                    texto = texto.replace(interno, publico)
                if parte == 'docProps/core.xml':
                    texto = re.sub(r'(<(dc:creator|cp:lastModifiedBy)>)[^<]*', lambda m: m[1] + AUTOR, texto)
                texto = re.sub(r'<mc:AlternateContent(?:(?!</mc:AlternateContent>).)*absPath.*?</mc:AlternateContent>', '', texto, flags=re.S)   # ruta de esta computadora
                datos = texto.encode('utf-8')
            a.writestr(parte, datos)


def fichas_tecnicas(docs):
    with tempfile.TemporaryDirectory() as t:
        with fitz.open(str(word_a_pdf(FICHAS_WORD, Path(t)))) as pdf:
            plano = lambda x: re.sub(r'\s+', '', x)
            textos = [plano(p.get_text()) for p in pdf]
            nombres = [f'indicadores/ficha_{slug(c["codigo"])}' for c in CAT] + [f'subindices/ficha_{slug(s)}' for s in SUBS]
            claves = [plano('Nombre del indicador:' + c['indicador'] + 'Subíndice:' + c['subindice']) for c in CAT] + [plano('FICHA TÉCNICA DEL SUBÍNDICE' + 'Subíndice:' + s) for s in SUBS]
            pags = [[i for i, x in enumerate(textos) if k in x] for k in claves]
            assert len(pdf) == len(claves) and all(len(p) == 1 for p in pags), [(n, p) for n, p in zip(nombres, pags) if len(p) != 1]
            for grupo, desde, hasta in [('indicadores', 0, len(CAT)), ('subindices', len(CAT), len(claves))]:
                shutil.rmtree(docs / grupo, ignore_errors=True)
                (docs / grupo).mkdir(parents=True)
                junto = fitz.open()
                for n, (p,) in list(zip(nombres, pags))[desde:hasta]:
                    una = fitz.open()
                    for destino in (una, junto):
                        destino.insert_pdf(pdf, from_page=p, to_page=p)
                    una.save(str(docs / f'{n}.pdf'), garbage=4, deflate=True)
                junto[0].get_pixmap(matrix=fitz.Matrix(1.2, 1.2)).save(str(docs / f'fichas_tecnicas_{grupo}_ICRA.png'))
                junto.save(str(docs / f'fichas_tecnicas_{grupo}_ICRA.pdf'), garbage=4, deflate=True)


def script_en_r(docs):
    def publico(nombre):
        texto = (CALCULO / nombre).read_bytes().decode('utf-8')
        for interno, de_todos in PUBLICO.items():
            texto = texto.replace(interno, de_todos)
        return texto.encode('utf-8')
    with zipfile.ZipFile(docs / 'ICRA_script_R.zip', 'w', zipfile.ZIP_DEFLATED) as z:
        for nombre in ('ICRA_metodo_RMarkdown.Rmd', 'ICRA_metodo.qmd', 'estilo.scss', 'variables_ena.csv', '1_preparar_bases.R'):
            z.writestr(nombre, publico(nombre))
    for nombre in ('ICRA_metodo_RMarkdown.Rmd', 'ICRA_metodo.qmd', 'ICRA_metodo.html'):
        (docs / nombre).write_bytes(publico(nombre))


def vista_previa(pdf, png_ruta, zoom=1.6):
    with fitz.open(str(pdf)) as d:
        x = d[0].get_pixmap(matrix=fitz.Matrix(zoom, zoom))
    PIL.Image.frombytes('RGB', (x.width, x.height), x.samples).quantize(200, dither=PIL.Image.Dither.NONE).save(png_ruta, optimize=True)


def main():
    fichas, docs = OUT / 'fichas', OUT / 'docs'
    for c in (fichas, docs):
        c.mkdir(parents=True, exist_ok=True)
    parte = sys.argv[1] if len(sys.argv) > 1 else 'todo'
    if parte in ('todo', 'fichas'):
        for vieja in fichas.glob('ficha*_*.*'):
            vieja.unlink()
        for anio in ANIOS:
            for dep in DEPS:
                pdf = fichas / f'ficha_{slug(dep)}_{anio}.pdf'
                ficha_departamento(dep, anio, pdf)
                vista_previa(pdf, pdf.with_suffix('.png'))
            with zipfile.ZipFile(fichas / f'fichas_departamentales_ICRA_{anio}.zip', 'w', zipfile.ZIP_DEFLATED) as z:
                for dep in DEPS:
                    z.write(fichas / f'ficha_{slug(dep)}_{anio}.pdf', f'ficha_{slug(dep)}_{anio}.pdf')
        print(len(DEPS), 'fichas departamentales por año:', *ANIOS)
    if parte in ('todo', 'tecnicas'):
        fichas_tecnicas(docs)
        for viejo in docs.glob('ICRA_calculo_replica.*'):
            viejo.unlink()
        print(len(CAT), 'fichas de indicador,', len(SUBS), 'de subíndice')
    if parte in ('todo', 'tecnicas', 'script'):
        script_en_r(docs)
        print('Script en R')
    if parte in ('todo', 'informe'):
        informe_y_resultados(docs)
        print('Informe y Excel de resultados')


if __name__ == '__main__':
    main()
