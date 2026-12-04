# Cálculo del ICRA: réplica en Python (exportada del notebook ICRA_calculo_replica.ipynb)


# # ICPA ENA 2024–2025 rehecho por etapas
# 
# Este notebook rehace el cálculo del Índice de Competitividad del Productor Agropecuario (ICPA) siguiendo las 10 etapas del documento *ICPA ENA 2024–2025: etapas del análisis de datos*, y al final compara los resultados con los del script original (`icpa_ena2025_2024_comparable.py`).
# 
# **Qué se mantiene del original:** las 7 dimensiones (PROD, MERC, TEC, SOST, FIN, RES, CALI), los mismos indicadores y los mismos puntajes por opción de respuesta. No se reemplazó el marco conceptual porque esa decisión está pendiente (etapa 1).
# 
# **Qué se corrige:** el universo, la lectura de variables, la forma de llevar cada módulo al productor, la normalización, la composición (sin indicadores repetidos) y el mínimo de dimensiones por productor.
# 
# **Cómo se comprueba el cambio:** primero se reproduce el resultado del script (réplica) y luego se aplican las correcciones de a una, en orden. Así se ve cuánto mueve cada una el ICPA nacional (sección final, *Comparación con el script original*).
# 
# Fuentes: bases ENA 2024 y 2025 del INEI (archivos `.dta`) y las salidas del script original (`ICPA_ENA2024_2025_par_comparable.xlsx` y `base_icpa_homologada_*.csv`).

import re, warnings
from pathlib import Path
import numpy as np
import pandas as pd
import pyreadstat
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
try:
    from IPython.display import display
except ImportError:
    display = print

warnings.filterwarnings('ignore')
pd.set_option('display.width', 220)
pd.set_option('display.max_columns', 40)
pd.set_option('display.max_rows', 120)
pd.set_option('display.float_format', lambda v: f'{v:,.2f}')

# Rutas: ajustar si se mueve la carpeta
DIR_ENA = Path(r'datos/ENA')
DIR_ORIG = Path(r'.')
OUT = DIR_ORIG / 'salidas_icpa_rehecho'
OUT.mkdir(exist_ok=True)

ANIOS = (2024, 2025)
SUBS = ['PROD', 'MERC', 'TEC', 'SOST', 'FIN', 'RES', 'CALI']
PESOS_IGUALES = {s: 1 / 7 for s in SUBS}
PESOS_DIFERENCIADOS = {'PROD': .25, 'MERC': .15, 'TEC': .15, 'SOST': .12, 'FIN': .10, 'RES': .10, 'CALI': .13}
CALLAO = '07'
MIN_N_DEP = 30
LLAVE = ['NSEGM', 'ID_PROD', 'UA']

# Colores de los gráficos: script original (azul) y cálculo corregido (naranja)
C_ORIG, C_CORR, C_TXT, C_TXT2, C_GRID = '#257de0', '#f47230', '#191919', '#666666', '#e6e6e6'
plt.rcParams.update({'axes.edgecolor': C_GRID, 'axes.labelcolor': C_TXT2, 'xtick.color': C_TXT2,
                     'ytick.color': C_TXT2, 'axes.titlecolor': C_TXT, 'axes.grid': True,
                     'grid.color': C_GRID, 'grid.linewidth': .8, 'axes.spines.top': False,
                     'axes.spines.right': False, 'font.size': 9})

DEP_INEI = {'01': 'Amazonas', '02': 'Áncash', '03': 'Apurímac', '04': 'Arequipa', '05': 'Ayacucho',
            '06': 'Cajamarca', '07': 'Callao', '08': 'Cusco', '09': 'Huancavelica', '10': 'Huánuco',
            '11': 'Ica', '12': 'Junín', '13': 'La Libertad', '14': 'Lambayeque', '15': 'Lima',
            '16': 'Loreto', '17': 'Madre de Dios', '18': 'Moquegua', '19': 'Pasco', '20': 'Piura',
            '21': 'Puno', '22': 'San Martín', '23': 'Tacna', '24': 'Tumbes', '25': 'Ucayali'}

# ## Etapa 1. Objetivo y marco conceptual
# 
# El ICPA resume la competitividad del productor agropecuario en 7 dimensiones. Este notebook las conserva tal como están en el script original. Lo que sí cambia es que cada indicador queda en **una sola dimensión** (ver etapa 3).
# 
# | Dimensión | Qué intenta medir |
# | --- | --- |
# | PROD — Productividad | Cuánto produce y vende el productor por hectárea y por sol invertido, y si usa insumos modernos |
# | MERC — Mercado | Si vende, cuánto de lo que produce y por qué canales |
# | TEC — Tecnología | Capacitación, asistencia técnica, información, riego tecnificado, semilla y maquinaria |
# | SOST — Sostenibilidad | Prácticas de suelo, agua, pastos, residuos y buenas prácticas agrícolas |
# | FIN — Financiamiento | Crédito, seguro, ahorro, organización y título de la tierra |
# | RES — Resiliencia | Pérdidas, diversificación, riego, información climática y mortalidad animal |
# | CALI — Calidad e inocuidad | Contaminación, almacenamiento, certificación, plaguicidas y sanidad animal |
# 
# **Pendiente:** una ficha de una página por dimensión que justifique cada indicador. Hay indicadores dudosos que se mantienen para poder comparar con el original, por ejemplo *sin minas cercanas* (es del entorno, no del productor) o *experiencia* dentro de Financiamiento.

# ## Etapa 2. Fuentes y universo
# 
# **Fuente:** bases ENA 2024 y 2025 del INEI. Llave del productor: `NSEGM + ID_PROD + UA`, única en la carátula de ambos años.
# 
# **Universo corregido:**
# - Solo entrevistas completas o incompletas (`RESFIN` 1 o 2). El script incluía rechazos, ausentes y no ubicados, que terminaban con ICPA = 0.
# - Solo personas naturales (`CODIGO` = 1). Las empresas vienen de otro marco muestral (marco de lista), tienen factor 1 y no tienen departamento.
# - Factor de expansión válido (`FACTOR_PRODUCTOR` > 0).
# 
# Las cifras nacionales y departamentales excluyen Callao, igual que el script.

def archivo(anio, modulo):
    c = [p for p in (DIR_ENA / str(anio)).glob('*.dta') if re.fullmatch(r'(\d+_)?' + modulo, p.stem.upper())]
    if len(c) != 1:
        raise FileNotFoundError(f'{anio} {modulo}: {c}')
    return c[0]


def metadatos(anio, modulo):
    for enc in (None, 'latin1'):
        try:
            return pyreadstat.read_dta(str(archivo(anio, modulo)), metadataonly=True, encoding=enc)[1]
        except Exception:
            continue
    raise RuntimeError(modulo)


def leer(anio, modulo, cols):
    """Lee solo las columnas pedidas (más la llave). 'P709*' pide todas las que empiezan así."""
    meta = metadatos(anio, modulo)
    mapa = {c.upper(): c for c in meta.column_names}
    pedidas = []
    for c in cols:
        if c.endswith('*'):
            pedidas += [k for k in mapa if k.startswith(c[:-1])]
        else:
            pedidas.append(c.upper())
    faltan = [c for c in pedidas if c not in mapa]
    usar = [mapa[c] for c in dict.fromkeys(LLAVE + pedidas) if c in mapa]
    for enc in ('cp1252', 'latin1'):
        try:
            df, _ = pyreadstat.read_dta(str(archivo(anio, modulo)), usecols=usar, encoding=enc)
            break
        except Exception:
            continue
    df.columns = [c.upper() for c in df.columns]
    for c in LLAVE:
        df[c] = pd.to_numeric(df[c], errors='coerce').astype('Int64')
    return df, faltan


def leer_caratula(anio):
    c, _ = leer(anio, 'CARATULA', ['CCDD', 'CCPP', 'CCDI', 'REGION', 'ESTRATO', 'RESFIN', 'CODIGO', 'FACTOR_PRODUCTOR'])
    cc = c['CCDD'].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    c['ccdd'] = cc.where(cc.ne('') & cc.ne('nan')).str.zfill(2)
    for k in ('CCPP', 'CCDI'):
        v = c[k].astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
        c[k] = v.where(v.ne('') & v.ne('nan'), '').str.zfill(2)
    c['departamento'] = c['ccdd'].map(DEP_INEI)
    return c


CAR = {a: leer_caratula(a) for a in ANIOS}

filas = []
for a in ANIOS:
    c = CAR[a]
    ok = c.RESFIN.isin([1, 2]) & c.CODIGO.eq(1) & c.FACTOR_PRODUCTOR.gt(0)
    filas.append({'año': a, 'registros en carátula': len(c),
                  'entrevista completa o incompleta': int(c.RESFIN.isin([1, 2]).sum()),
                  'no entrevistados (rechazo, ausente, otros)': int((~c.RESFIN.isin([1, 2])).sum()),
                  'empresas entrevistadas (CODIGO 2)': int((c.RESFIN.isin([1, 2]) & c.CODIGO.eq(2)).sum()),
                  'sin factor de expansión': int(c.FACTOR_PRODUCTOR.isna().sum()),
                  'UNIVERSO (personas naturales entrevistadas)': int(ok.sum()),
                  'productores expandidos': c.loc[ok, 'FACTOR_PRODUCTOR'].sum(),
                  'universo sin Callao': int((ok & c.ccdd.ne(CALLAO)).sum())})
T_UNIVERSO = pd.DataFrame(filas).set_index('año').T
display(T_UNIVERSO)

# ## Etapa 3. Selección de variables
# 
# Se mantienen los indicadores del script, con tres cambios que siguen la regla *una pregunta alimenta un solo indicador y un indicador va en una sola dimensión*:
# 
# 1. **Se recuperan** los tres indicadores de suelo y agua (manejo de suelo, conservación en ladera y gestión del agua). El script los buscaba como `P301_*`, pero en la base se llaman `P301A_*`, y por eso quedaron fuera.
# 2. **Los 11 indicadores repetidos** quedan en una sola dimensión (tabla de abajo). La diversificación queda en PROD y no en RES: es el único indicador de PROD que tienen los productores que no cosecharon en el año (2.967 en 2024). Si se va a RES, esos productores se quedan sin PROD y, al exigir las 7 dimensiones, salen del cálculo; esa variante se muestra en la etapa 9.
# 3. **Se quitan las preguntas duplicadas dentro de indicadores:** *uso responsable veterinario* repetía dos preguntas de *sanidad animal* y se elimina; *uso de información agropecuaria* ya no incluye la información agroclimática (que es su propio indicador en RES); *insumos modernos* ya no incluye los tres indicadores de semilla (están en TEC); *buenas prácticas agrícolas* ya no incluye equipo de protección ni envases (son indicadores propios en CALI).
# 
# Resultado: 57 indicadores distintos, cada uno en una dimensión (el script tenía 67 entradas con 55 indicadores).

r = lambda p, a, b: [f'{p}{i}' for i in range(a, b + 1)]
BPA45 = [f'P{i}B' for i in range(303, 325)] + r('P325B_', 1, 7) + r('P326B_', 1, 7) + ['P327B', 'P328B'] + r('P329B_', 1, 6) + ['P330B']
BPA24 = [f'P{i}B' for i in range(303, 325) if i != 319] + ['P327B', 'P328B', 'P330B']
SUELO = ['P301A_1', 'P301A_2', 'P301A_3', 'P301A_4', 'P301A_4A', 'P301A_4B', 'P301A_4C']
LADERA = ['P301A_4', 'P301A_8', 'P301A_12B', 'P301A_12C']
AGUA = ['P301A_9', 'P301A_10', 'P301A_11', 'P301A_12', 'P301A_12A']
INFO = ['P707_1', 'P707_2', 'P707_3', 'P707_4', 'P707_5', 'P707_6_1', 'P707_6_2', 'P707_6_3', 'P707_7', 'P707_8', 'P707_9']

COLS = {
    'CAP100A_01': ['P101', 'P104_SUP_HA'],
    'CAP100A_03': ['P112', 'P140', 'P105_SUP_HA'],
    'CAP100A_04': ['P117_SUP_HA', 'P119', 'P121', 'P122'],
    'CAP200AB': ['P204_COD', 'P204_TIPO', 'P217_SUP_HA', 'P219_CANT_1', 'P219_CANT_2', 'P219_EQUIV_KG',
                 'P220_1_CANT_1', 'P220_1_CANT_2', 'P220_1_VAL', 'P223A', 'P214'] + r('P221_', 1, 2) + r('P222_', 1, 7) + r('P223_', 1, 6),
    'CAP200E': r('P235A_', 1, 10) + ['P236', 'P238', 'P240'],
    'CAP300AB': list(dict.fromkeys(SUELO + LADERA + AGUA + ['P301A_16', 'P301A_17'] + BPA45)),
    'CAP400A': ['P401'],
    'CAP400A_1': ['P403A_4_1_VAL', 'P403A_4_2_VAL', 'P403A_7_ENT'] + r('P403B_', 1, 7) + r('P403C_', 1, 9),
    'CAP500AB': r('P501A_', 1, 15) + ['P501A_15A', 'P501AA_15A', 'P501A_16F', 'P501A_16G'] + r('P501A_', 17, 23) + r('P502B_', 1, 6) + r('P503B_', 1, 5),
    'CAP600': r('P601_', 1, 7) + r('P602_', 1, 7) + ['P603', 'P604', 'P605A', 'P607', 'P608'] + r('P606_', 1, 6),
    'CAP700': ['P701', 'P704', 'P706B'] + INFO + ['P709*'],
    'CAP800': ['P801', 'P810'],
    'CAP900': ['P901', 'P902', 'P905', 'P906', 'P907'] + r('P908_', 1, 8),
    'CAP1000': ['P1000_TOTAL'],
    'CAP1200B_ME': ['P1207_TIPO', 'P1208'],
}

# Composición original: la selección congelada que dejó el script (hoja 05_seleccion_2024)
SEL = pd.read_excel(DIR_ORIG / 'ICPA_ENA2024_2025_par_comparable.xlsx', sheet_name='05_seleccion_2024')
COMP_SCRIPT = {s: SEL[(SEL.subindice == s) & (SEL.decision == 'MANTENER_REFERENCIAL')].variable_python.tolist() for s in SUBS}

# Composición corregida: cada indicador en una sola dimensión
COMP_FINAL = {
    'PROD': ['z_rendimiento_tn_ha_agregado', 'z_valor_agri_ha', 'z_intensidad_uso_tierra', 'ind_insumos_modernos', 'z_ratio_valor_costo',
             'z_diversificacion_total'],
    'MERC': ['prop_venta_agri_agregado', 'vendio_agri', 'vendio_pec', 'venta_fuera_chacra', 'score_comprador_agri', 'score_destino_agri', 'score_comprador_pec'],
    'TEC': ['recibio_capacitacion', 'recibio_asistencia', 'conoce_eca', 'uso_info_agropecuaria', 'acceso_info_medios_modernos',
            'riego_tecnif_actual', 'semilla_formal', 'semilla_cert_actual', 'semilla_cert_cosecha', 'modalidad_maquinaria_score'],
    'SOST': ['manejo_suelo_bpa', 'conservacion_ladera', 'gestion_agua_bpa', 'bpp_pastos', 'residuos_cultivos_score',
             'residuos_pecuarios_score', 'control_biologico_mip', 'bpa_condicionadas'],
    'FIN': ['solicito_credito', 'seguro_agropecuario', 'cuenta_ahorro', 'ahorro_formal', 'pertenece_organizacion',
            'score_titulo', 'usuario_agua_organizado', 'z_experiencia_agro'],
    'RES': ['prod_no_afectada_agri', 'score_no_siembra', 'riego_actual', 'uso_info_agroclimatica',
            'score_mortalidad_pec', 'bpp_alimentacion'],
    'CALI': ['sin_minas_cercanas', 'informado_contaminacion', 'conoce_lmp', 'almacenamiento_score', 'identificacion_alimentos',
             'certificacion_calidad', 'uso_epp_plaguicidas', 'manejo_envases_plaguicidas', 'bpp_sanidad', 'bpp_productos',
             'recomendacion_tecnica_vet', 'compra_formal_vet'],
}

# Variante para sensibilidad: diversificación en RES. Deja sin PROD a quien no cosechó en el año
COMP_DIV_RES = {s: [i for i in v if i != 'z_diversificacion_total'] for s, v in COMP_FINAL.items()}
COMP_DIV_RES['RES'] = COMP_DIV_RES['RES'] + ['z_diversificacion_total']

asig = []
for ind in sorted({i for v in COMP_SCRIPT.values() for i in v}):
    antes = [s for s in SUBS if ind in COMP_SCRIPT[s]]
    ahora = [s for s in SUBS if ind in COMP_FINAL[s]]
    if len(antes) > 1 or antes != ahora:
        asig.append({'indicador': ind, 'en el script': ', '.join(antes), 'en el cálculo corregido': ', '.join(ahora) or 'se elimina'})
print('Indicadores en el script:', len({i for v in COMP_SCRIPT.values() for i in v}),
      '| entradas:', sum(len(v) for v in COMP_SCRIPT.values()),
      '| en el cálculo corregido:', sum(len(v) for v in COMP_FINAL.values()))
display(pd.DataFrame(asig))

# ### Composición de los subíndices: script frente a cálculo corregido
# 
# Primero un resumen por subíndice y luego, para cada uno, todos sus indicadores: de qué preguntas de la ENA salen, si están en el script y en el cálculo corregido, y cómo se calcula cada uno antes y después. **"Igual"** significa que la fórmula no cambió.

try:
    from IPython.display import Markdown
except ImportError:
    Markdown = str

# indicador: (nombre, variables ENA (módulo), cómo se calcula en el script, cómo se calcula corregido)
DESCR = {
    'z_rendimiento_tn_ha_agregado': ('Rendimiento', 'P219_CANT_1/2, P219_EQUIV_KG, P217_SUP_HA, P204_COD (CAP200AB)',
        'Suma de P219_EQUIV_KG (factor de la unidad, no la producción) ÷ ha cosechadas, mezclando cultivos; MinMax',
        'kg/ha de cada cultivo ÷ mediana nacional 2024 de ese cultivo, promedio ponderado por superficie; log y MinMax con límites ponderados'),
    'z_valor_agri_ha': ('Valor vendido por hectárea', 'P220_1_VAL, P217_SUP_HA (CAP200AB)',
        'Valor vendido ÷ ha cosechadas; MinMax', 'Igual, con log y límites ponderados'),
    'z_intensidad_uso_tierra': ('Intensidad de uso de la tierra', 'P217_SUP_HA (CAP200AB), P104_SUP_HA (CAP100A_01)',
        'Ha cosechadas ÷ superficie total; MinMax', 'Igual, con límites ponderados'),
    'ind_insumos_modernos': ('Insumos modernos', 'P236, P238, P240 (CAP200E); en el script también P235A, P122, P214',
        'Promedio de abono, fertilizante, plaguicida y los 3 indicadores de semilla; promedio entre cultivos',
        'Promedio de abono, fertilizante y plaguicida (usó en al menos un cultivo); la semilla queda solo en TEC'),
    'modalidad_maquinaria_score': ('Modalidad de acceso a maquinaria', 'P1208 (CAP1200B_ME)',
        'Propio 100, de la organización 90, alquilado 60, alquilado a la DRA 70, cedido u otro 50; promedio entre máquinas', 'Igual'),
    'z_ratio_valor_costo': ('Valor vendido sobre costo', 'P220_1_VAL (CAP200AB), P403A_4_1/2_VAL (CAP400A_1), P1000_TOTAL (CAP1000)',
        'Venta agrícola + pecuaria (la pecuaria promediada entre especies) ÷ costo total; MinMax',
        'Venta pecuaria sumada entre especies; log y límites ponderados'),
    'z_diversificacion_total': ('Diversificación', 'P204_TIPO / P204_COD (CAP200AB), P401 (CAP400A)',
        'N.º de tipos de cultivo (1 a 3) + n.º de especies, contando "Ninguno" como especie; MinMax',
        'N.º de cultivos (por código) + n.º de especies sin "Ninguno"; límites ponderados'),
    'prop_venta_agri_agregado': ('Proporción vendida', 'P220_1_CANT_1/2, P219_CANT_1/2, P219_EQUIV_KG (CAP200AB)',
        'Cantidad vendida (entero + decimal sumados como dos números, sin convertir la unidad) ÷ suma de factores de unidad',
        'kg vendidos ÷ kg producidos, ambos convertidos con el factor de la unidad'),
    'vendio_agri': ('Vendió producción agrícola', 'P220_1_VAL, P220_1_CANT, P221, P222, P223 (CAP200AB)',
        '100 si hay alguna señal de venta; promedio entre cultivos', '100 si vendió al menos un cultivo'),
    'vendio_pec': ('Vendió producción pecuaria', 'P403A_4_1/2_VAL, P403B (CAP400A_1)',
        '100 si hay alguna señal de venta; promedio entre especies; 0 a quien no cría animales',
        '100 si vendió al menos una especie; sin dato si no cría animales pero tiene cultivos'),
    'venta_fuera_chacra': ('Lugar de venta', 'P221_1–2 (CAP200AB)', 'Dentro de la chacra 50, fuera 100; promedio entre cultivos', 'Igual'),
    'score_comprador_agri': ('Comprador agrícola', 'P222_1–7 (CAP200AB)',
        'Acopiador 50, mayorista 80, minorista 60, asociación 100, empresa 100, consumidor 70, otro 50; el más alto; promedio entre cultivos', 'Igual'),
    'score_destino_agri': ('Destino de la venta agrícola', 'P223_1–6 (CAP200AB)',
        'Local 50, regional 75, exterior 100, agroindustria 100, Lima 100, no sabe 25; el más alto; promedio entre cultivos', 'Igual'),
    'score_comprador_pec': ('Comprador pecuario', 'P403B_1–7 (CAP400A_1)', 'Mismos puntajes que el comprador agrícola; promedio entre especies', 'Igual'),
    'recibio_capacitacion': ('Recibió capacitación', 'P701 (CAP700)', 'Sí = 100', 'Igual'),
    'recibio_asistencia': ('Recibió asistencia técnica', 'P704 (CAP700)', 'Sí = 100', 'Igual'),
    'conoce_eca': ('Conoce las Escuelas de Campo', 'P706B (CAP700)', 'Sí = 100', 'Igual'),
    'uso_info_agropecuaria': ('Uso de información agropecuaria', 'P707_1–9 (CAP700)',
        'Promedio de 11 preguntas Sí/No, incluida la agroclimática (P707_5)', 'Promedio de 10 preguntas: P707_5 queda solo en RES'),
    'acceso_info_medios_modernos': ('Acceso a información por medios modernos', 'P709_<tipo>_3, _6, _7 (CAP700)',
        '100 si usó teléfono, internet o talleres', '100 si usó teléfono o internet (talleres no es un medio moderno)'),
    'riego_tecnif_actual': ('Riego tecnificado', 'P121, P119, P117_SUP_HA (CAP100A_04)',
        'Exudación a mangas (1–6) = 100; gravedad, otro y sin dato = 0; promedio entre filas de parcela',
        '% de la superficie con riego tecnificado'),
    'semilla_formal': ('Fuente de la semilla', 'P235A_1–10 (CAP200E)',
        'Semillero, vivero o comercio 100; compra a productor 60; donada 50; propia, intercambio u otra 40; regalada 20; el más alto; promedio entre cultivos', 'Igual'),
    'semilla_cert_actual': ('Semilla certificada (siembra actual)', 'P122, P117_SUP_HA (CAP100A_04)',
        'Certificada = 100; promedio entre filas de parcela', '% de la superficie sembrada con semilla certificada'),
    'semilla_cert_cosecha': ('Semilla certificada (cultivo cosechado)', 'P214, P217_SUP_HA (CAP200AB)',
        'Certificada = 100; promedio entre cultivos', '% de la superficie cosechada con semilla certificada'),
    'riego_actual': ('Riego', 'P119, P117_SUP_HA (CAP100A_04)', 'Riego = 100, secano = 0; promedio entre filas de parcela', '% de la superficie bajo riego'),
    'bpp_pastos': ('Manejo de pastos', 'P501A_17–23 (CAP500AB)', 'Promedio de 7 prácticas Sí/No', 'Igual'),
    'residuos_cultivos_score': ('Residuos de cultivos', 'P601_1–6 (CAP600)',
        'Quema 0, alimento animal 100, bota 0, abono 100, deja en campo 50, otro 50; el más alto', 'Igual'),
    'residuos_pecuarios_score': ('Residuos pecuarios', 'P602_1–7 (CAP600)',
        'Quema 0, entierra 50, bota 0, abono 100, combustible 100, deja en campo 0, otro 50; el más alto', 'Igual'),
    'certificacion_calidad': ('Certificación de calidad', 'P608 (CAP600)', 'Sí = 100', 'Igual'),
    'control_biologico_mip': ('Control biológico y manejo integrado de plagas', 'P301A_16–17 (CAP300AB)', 'Promedio de 2 preguntas Sí/No', 'Igual'),
    'bpa_condicionadas': ('Buenas prácticas agrícolas', 'P303B–P330B (CAP300AB)',
        'Promedio de 45 respuestas; cuenta como buena práctica usar plaguicida químico, no usar protección, quemar o arrojar envases, y el tipo de control',
        'Promedio de las 24 preguntas Sí/No de prácticas (sin P319B, P325B, P326B ni P329B)'),
    'manejo_suelo_bpa': ('Manejo de suelo', 'P301A_1–4, 4A–4C (CAP300AB)', 'No entra: el script buscaba P301_*, que no existen',
        'Promedio de P301A_1–3 y 4A–4C (P301A_4 queda en conservación en ladera)'),
    'conservacion_ladera': ('Conservación en ladera', 'P301A_4, 8, 12B, 12C (CAP300AB)', 'No entra: el script buscaba P301_*, que no existen', 'Promedio de 4 prácticas Sí/No'),
    'gestion_agua_bpa': ('Gestión del agua', 'P301A_9–12, 12A (CAP300AB)', 'No entra: el script buscaba P301_*, que no existen', 'Promedio de 5 prácticas Sí/No'),
    'solicito_credito': ('Solicitó crédito', 'P901 (CAP900)', 'Sí = 100', 'Igual'),
    'seguro_agropecuario': ('Seguro agropecuario', 'P905 (CAP900)', 'Sí = 100', 'Igual'),
    'cuenta_ahorro': ('Cuenta de ahorro', 'P907 (CAP900)', 'Sí = 100', 'Igual'),
    'ahorro_formal': ('Ahorro en institución formal', 'P908_1–8 (CAP900)', 'Instituciones 1–7 = 100, otra = 50; el más alto', 'Igual (vale 100 para todos los que responden)'),
    'pertenece_organizacion': ('Pertenece a una organización', 'P801 (CAP800)', 'Sí = 100', 'Igual'),
    'score_titulo': ('Título de propiedad', 'P112, P105_SUP_HA (CAP100A_03)',
        'Inscrito 100, no inscrito 75, en trámite 50, sin título 0; promedio entre parcelas', 'Igual, promedio ponderado por superficie de la parcela'),
    'usuario_agua_organizado': ('Usuario de agua organizado', 'P810 (CAP800)', 'Sí 100, no 0, no sabe 50', 'Igual'),
    'z_experiencia_agro': ('Experiencia como productor', 'P101 (CAP100A_01)', 'Años; MinMax', 'Igual, con límites ponderados'),
    'prod_no_afectada_agri': ('Producción no afectada', 'P223A, P217_SUP_HA (CAP200AB)',
        'No afectada = 100; promedio entre cultivos', '% de la superficie cosechada no afectada'),
    'score_no_siembra': ('Motivo de no siembra', 'P140 (CAP100A_03)',
        'Falta de agua, crédito, salinidad o desastre 0; semilla 40; mano de obra 30; otro trabajo 60; otro 50; promedio entre parcelas', 'Igual'),
    'uso_info_agroclimatica': ('Usa información agroclimática', 'P707_5 (CAP700)', 'Sí = 100', 'Igual'),
    'score_mortalidad_pec': ('Mortalidad animal evitable', 'P403A_7_ENT, P403C_1–9 (CAP400A_1)',
        '100 − (marcó una causa evitable); sin dato para quien no tuvo muertes; promedio entre especies',
        'Sin muertes 100; muertes por causa evitable 0; la peor especie; no aplica a quien no cría animales'),
    'bpp_alimentacion': ('Alimentación animal', 'P501A_11–15, P501A_15A (CAP500AB)',
        'Promedio de 6 respuestas, incluida P501AA_15A (años de uso leídos como Sí/No)', 'Promedio de 6 prácticas Sí/No con P501A_15A (¿usa alimento balanceado?)'),
    'sin_minas_cercanas': ('Sin minas cercanas', 'P603 (CAP600)', 'No hay minas = 100', 'Igual'),
    'informado_contaminacion': ('Informado sobre contaminación de alimentos', 'P604 (CAP600)', 'Sí = 100', 'Igual'),
    'conoce_lmp': ('Conoce los límites máximos de contaminantes', 'P605A (CAP600)', 'Sí = 100', 'Igual'),
    'almacenamiento_score': ('Almacenamiento de alimentos', 'P606_1–6 (CAP600)',
        'Refrigerado 100, intemperie 0, cuarto seguro 100, cuarto no adecuado 0, otro 40, venta inmediata 50; el más alto', 'Igual'),
    'identificacion_alimentos': ('Sabe que los alimentos deben identificarse', 'P607 (CAP600)', 'Sí = 100', 'Igual'),
    'uso_epp_plaguicidas': ('Equipo de protección al aplicar plaguicidas', 'P325B_1–7 (CAP300AB)', 'Guantes a lentes 100, otro 70, ninguno 0; el más alto', 'Igual'),
    'manejo_envases_plaguicidas': ('Manejo de envases de plaguicidas', 'P326B_1–7 (CAP300AB)',
        'Quema 0, entierra 20, arroja 0, deja 0, triple lavado 100, almacén 100, otro 50; el más alto', 'Igual'),
    'bpp_sanidad': ('Sanidad animal', 'P501A_1–10 (CAP500AB)', 'Promedio de 10 prácticas Sí/No', 'Igual'),
    'bpp_productos': ('Ordeño y esquila', 'P501A_16F–16G (CAP500AB)', 'Promedio de 2 prácticas Sí/No', 'Igual'),
    'uso_responsable_vet': ('Uso responsable de vacunas y medicamentos', 'P501A_6–7 (CAP500AB)',
        'Promedio de 2 preguntas que ya están en sanidad animal', 'Se elimina (duplicaba sanidad animal)'),
    'recomendacion_tecnica_vet': ('Quién recomienda vacunas y medicamentos', 'P502B_1–6 (CAP500AB)', 'Profesional o técnico 100, el propio productor 40; el más alto', 'Igual'),
    'compra_formal_vet': ('Dónde compra vacunas y medicamentos', 'P503B_1–5 (CAP500AB)',
        'Comercio autorizado 100, programa estatal 100, ambulante 0, ONG 70, feria informal 0; el más alto', 'Igual'),
}
assert set(i for v in COMP_SCRIPT.values() for i in v) | set(i for v in COMP_FINAL.values() for i in v) <= set(DESCR)

donde = lambda comp, ind: ', '.join(s for s in SUBS if ind in comp[s])
resumen, TABLAS_COMPOSICION = [], {}
for s in SUBS:
    filas = []
    for ind in COMP_SCRIPT[s] + [i for i in COMP_FINAL[s] if i not in COMP_SCRIPT[s]]:
        nombre, variables, antes, ahora = DESCR[ind]
        en_s, en_f = ind in COMP_SCRIPT[s], ind in COMP_FINAL[s]
        otros_s = [x for x in SUBS if x != s and ind in COMP_SCRIPT[x]]
        if en_s:
            txt_s = 'Sí' + (f' (también en {", ".join(otros_s)})' if otros_s else '')
        else:
            txt_s = 'No'
        if en_f:
            txt_f = 'Sí'
        else:
            txt_f = f'No: pasa a {donde(COMP_FINAL, ind)}' if donde(COMP_FINAL, ind) else 'No: se elimina'
        filas.append({'indicador': nombre, 'variables ENA (módulo)': variables, 'en el script': txt_s,
                      'en el corregido': txt_f, 'cómo se calcula en el script': antes, 'cómo se calcula corregido': ahora})
    TABLAS_COMPOSICION[s] = pd.DataFrame(filas)
    ns, nf = len(COMP_SCRIPT[s]), len(COMP_FINAL[s])
    resumen.append({'subíndice': s, 'indicadores en el script': ns, 'indicadores corregidos': nf,
                    'peso de cada indicador en el ICPA, script (%)': 100 / 7 / ns,
                    'peso de cada indicador en el ICPA, corregido (%)': 100 / 7 / nf,
                    'entran': ', '.join(DESCR[i][0] for i in COMP_FINAL[s] if i not in COMP_SCRIPT[s]) or '—',
                    'salen': ', '.join(DESCR[i][0] for i in COMP_SCRIPT[s] if i not in COMP_FINAL[s]) or '—'})
RESUMEN_COMPOSICION = pd.DataFrame(resumen)
display(RESUMEN_COMPOSICION)
print('Total de entradas: script', sum(len(v) for v in COMP_SCRIPT.values()), '| corregido', sum(len(v) for v in COMP_FINAL.values()))

with pd.option_context('display.max_colwidth', 120):
    for s in SUBS:
        display(Markdown(f'#### {s}: {len(COMP_SCRIPT[s])} indicadores en el script → {len(COMP_FINAL[s])} corregidos'))
        display(TABLAS_COMPOSICION[s].style.hide(axis='index').set_properties(**{'text-align': 'left', 'white-space': 'normal'}))

# ### Catálogo de variables
# 
# Para cada variable ENA que usa el cálculo: si existe en 2024 y 2025, su etiqueta oficial y cuántos productores del universo la responden.

def arreglar(t):
    if not isinstance(t, str):
        return t
    try:
        return t.encode('latin1').decode('utf-8')
    except Exception:
        return t


RAW, FALTAN = {}, []
for a in ANIOS:
    RAW[a] = {}
    for m, cols in COLS.items():
        RAW[a][m], f = leer(a, m, cols)
        FALTAN += [{'año': a, 'módulo': m, 'variable': v} for v in f]
print('Variables pedidas que no existen:', pd.DataFrame(FALTAN) if FALTAN else 'ninguna')

filas = []
for m, cols in COLS.items():
    lab = {k.upper(): x for k, x in metadatos(2024, m).column_names_to_labels.items()}
    enu = {a: RAW[a][m].merge(CAR[a][CAR[a].RESFIN.isin([1, 2]) & CAR[a].CODIGO.eq(1)][LLAVE], on=LLAVE) for a in ANIOS}
    for v in [c.upper() for c in cols if not c.endswith('*')]:
        fila = {'módulo': m, 'variable': v, 'etiqueta INEI': arreglar(lab.get(v, ''))}
        for a in ANIOS:
            e = enu[a]
            fila[f'existe {a}'] = v in e.columns
            fila[f'productores con dato {a}'] = int(e.loc[e[v].notna(), LLAVE].drop_duplicates().shape[0]) if v in e.columns else 0
        filas.append(fila)
CATALOGO_VARIABLES = pd.DataFrame(filas)
print('Variables en el catálogo:', len(CATALOGO_VARIABLES), '| faltan en algún año:',
      int((~CATALOGO_VARIABLES['existe 2024'] | ~CATALOGO_VARIABLES['existe 2025']).sum()))
display(CATALOGO_VARIABLES.head(25))
print('Las', sum(c.startswith('P709') for c in RAW[2024]['CAP700'].columns),
      'variables P709 (medio por el que accedió a cada tipo de información) siguen el patrón P709_<tipo>_<medio>.')

# ## Etapa 4. Organización de las bases
# 
# Cada módulo se une a la carátula con la llave `NSEGM + ID_PROD + UA`. La tabla muestra, para cada módulo, cuántos productores del universo tienen datos.
# 
# **Reglas para llevar cada módulo al productor** (el script promediaba casi todo):
# 
# | Tipo de dato | Regla | Ejemplos |
# | --- | --- | --- |
# | Montos y cantidades | Suma | producción, superficie, valor vendido agrícola y **pecuario** |
# | Sí/No por parcela o cultivo, con superficie | Proporción de superficie | riego, riego tecnificado, semilla certificada, producción no afectada |
# | Sí/No por cultivo o especie, sin superficie | Al menos uno (máximo) | usó abono, fertilizante o plaguicida; vendió algún cultivo o animal |
# | Evento negativo por especie | Peor caso (mínimo) | mortalidad evitable |
# | Puntaje ordinal por cultivo, especie o máquina | Promedio (título: ponderado por superficie de la parcela) | comprador, destino, fuente de semilla, modalidad de maquinaria |

filas = []
for a in ANIOS:
    uni = CAR[a][CAR[a].RESFIN.isin([1, 2]) & CAR[a].CODIGO.eq(1) & CAR[a].FACTOR_PRODUCTOR.gt(0)][LLAVE]
    for m, d in RAW[a].items():
        g = d.groupby(LLAVE).size()
        en = uni.merge(g.rename('n').reset_index(), on=LLAVE)
        filas.append({'año': a, 'módulo': m, 'filas': len(d), 'productores': len(g),
                      'filas por productor (máx.)': int(g.max()),
                      'productores del universo con datos': len(en),
                      '% del universo': 100 * len(en) / len(uni)})
EMPAREJAMIENTO = pd.DataFrame(filas)
display(EMPAREJAMIENTO.pivot(index='módulo', columns='año', values=['filas', 'productores del universo con datos', '% del universo']).round(1))

# ## Etapa 5. Limpieza
# 
# Primero se comprueba que las preguntas Sí/No vengan codificadas como dice el diccionario (1 = Sí, 2 = No, o 1/0 en las de opción múltiple). Después se aplican las correcciones de lectura encontradas al revisar el diccionario del INEI. Cada una queda en un registro con el número de casos afectados.

def num(s):
    return pd.to_numeric(s, errors='coerce')


def si100(s):
    """1 = Sí -> 100; 2 o 0 = No -> 0; otro valor -> sin dato (misma lectura que el script)."""
    x = num(s)
    return pd.Series(np.select([x.eq(1), x.isin([0, 2])], [100.0, 0.0], np.nan), index=s.index)


SI_NO = (['P119', 'P122', 'P214', 'P236', 'P238', 'P240', 'P603', 'P604', 'P605A', 'P607', 'P608', 'P701', 'P704',
          'P706B', 'P801', 'P901', 'P905', 'P907', 'P501A_15A'] + INFO + SUELO + LADERA + AGUA + ['P301A_16', 'P301A_17']
         + BPA24 + r('P501A_', 1, 15) + ['P501A_16F', 'P501A_16G'] + r('P501A_', 17, 23))
filas = []
for a in ANIOS:
    for m, d in RAW[a].items():
        for v in dict.fromkeys(SI_NO):
            if v in d.columns:
                vals = set(num(d[v]).dropna().unique())
                filas.append({'año': a, 'variable': v, 'valores': sorted(vals), 'fuera de {0,1,2}': sorted(vals - {0, 1, 2})})
CHEQUEO_SI_NO = pd.DataFrame(filas)
mal = CHEQUEO_SI_NO[CHEQUEO_SI_NO['fuera de {0,1,2}'].map(len) > 0]
print(f'Preguntas Sí/No revisadas: {CHEQUEO_SI_NO.variable.nunique()} | con códigos inesperados: {len(mal)}')
display(mal)

# ### Correcciones de lectura
# 
# | # | Problema en el script | Corrección |
# | --- | --- | --- |
# | L1 | `P219_EQUIV_KG` es **cuántos kilos tiene la unidad de medida** (1 para kilo, 11,5 para arroba, 1.000 para tonelada), no la producción. El script sumaba esos factores como si fueran kilos producidos. | Producción (kg) = (`P219_CANT_1` + `P219_CANT_2`/1000) × `P219_EQUIV_KG` |
# | L2 | La cantidad vendida sumaba la parte entera y la decimal como dos cantidades y no convertía la unidad. | Vendido (kg) = (`P220_1_CANT_1` + `P220_1_CANT_2`/1000) × `P219_EQUIV_KG` (la venta se declara en la misma unidad que la producción) |
# | L3 | Buenas prácticas agrícolas contaba como buena práctica usar plaguicida químico (`P319B`), no usar protección, quemar envases o arrojarlos al río, y el tipo de control (`P329B`). | Solo las 24 preguntas Sí/No de prácticas; protección y envases quedan en sus propios indicadores |
# | L4 | `P501AA_15A` es *hace cuántos años usa alimento balanceado*, y se leía como Sí/No. | Se usa `P501A_15A` (*¿usa alimento balanceado?*) |
# | L5 | Las especies criadas contaban la opción 13 *Ninguno* como una especie. | Se excluye el código 13 |
# | L6 | Los cultivos se contaban por tipo (`P204_TIPO`, de 1 a 3). | Se cuentan por código de cultivo (`P204_COD`) |
# | L7 | La pregunta de causas de muerte (`P403C`) solo se hace a quien tuvo animales muertos (`P403A_7`), así que quien no tuvo muertes quedaba sin dato. | Sin muertes = 100; con muertes por causa evitable (1–4, 6–8) = 0; con muertes solo por accidente u otra causa = 100. A quien no cría animales no se le calcula mortalidad, ni venta pecuaria si tiene cultivos (no le corresponde; el script le ponía 0 en venta). Quien no tuvo cultivos ni animales en el año mantiene "no vendió" = 0 |
# | L8 | *Medios modernos* incluía talleres (opción 7 de `P709`). | Solo teléfono (3) e internet (6) |

def decimal3(s):
    """Parte decimal guardada como texto ('000', '500') -> fracción."""
    t = s.astype(str).str.strip().str.replace(r'\.0$', '', regex=True)
    ok = t.str.fullmatch(r'\d+')
    v = pd.Series(0.0, index=s.index)
    v[ok] = t[ok].astype(float) / (10 ** t[ok].str.len())
    return v


def registro_cambios(a):
    U = CAR[a][CAR[a].RESFIN.isin([1, 2]) & CAR[a].CODIGO.eq(1) & CAR[a].FACTOR_PRODUCTOR.gt(0)][LLAVE]
    R = {m: d.merge(U, on=LLAVE) for m, d in RAW[a].items()}
    d = R['CAP200AB']
    prod_kg = (num(d.P219_CANT_1).fillna(0) + decimal3(d.P219_CANT_2)) * num(d.P219_EQUIV_KG)
    vend_kg = (num(d.P220_1_CANT_1).fillna(0) + decimal3(d.P220_1_CANT_2)) * num(d.P219_EQUIV_KG)
    n_prod = lambda mask, df: int(df.loc[mask, LLAVE].drop_duplicates().shape[0])
    b3 = R['CAP300AB']
    malas = (num(b3.P319B).eq(1) | num(b3.P325B_7).eq(1) | b3[['P326B_1', 'P326B_2', 'P326B_3', 'P326B_4']].apply(num).eq(1).any(axis=1))
    e = R['CAP400A']
    e1 = R['CAP400A_1']
    sin_muertes = num(e1.P403A_7_ENT).fillna(0).eq(0)
    c7 = R['CAP700']
    m36 = c7[[c for c in c7.columns if re.fullmatch(r'P709_.*_(3|6)', c)]].apply(num).eq(1).any(axis=1)
    m7 = c7[[c for c in c7.columns if re.fullmatch(r'P709_.*_7', c)]].apply(num).eq(1).any(axis=1)
    ncult_tipo = d.groupby(LLAVE).P204_TIPO.nunique()
    ncult_cod = d.groupby(LLAVE).P204_COD.nunique()
    especies_pec = e1.assign(v=num(e1.P403A_4_1_VAL).fillna(0) + num(e1.P403A_4_2_VAL).fillna(0)).query('v > 0').groupby(LLAVE).size()
    return [
        ('U', 'Universo: registros excluidos (no entrevistados, empresas o sin factor)', len(CAR[a]) - len(U), 'registros'),
        ('L1', 'Cultivos cuya producción en kg cambia al multiplicar por la unidad', int((prod_kg.round(3) != num(d.P219_EQUIV_KG).round(3)).sum()), 'filas de cultivo'),
        ('L2', 'Cultivos con venta declarada en unidad distinta de kilo', int((vend_kg.gt(0) & num(d.P219_EQUIV_KG).ne(1)).sum()), 'filas de cultivo'),
        ('L2', 'Cultivos donde lo vendido supera lo producido (se acota a 100 %)', int((vend_kg > prod_kg * 1.001).sum()), 'filas de cultivo'),
        ('L3', 'Productores que marcan una respuesta negativa que el script sumaba como buena práctica', n_prod(malas, b3), 'productores'),
        ('L4', 'Productores con años de uso de alimento balanceado leídos como Sí/No', n_prod(num(R['CAP500AB'].P501AA_15A).isin([0, 1, 2]), R['CAP500AB']), 'productores'),
        ('L5', 'Productores que respondieron "Ninguno" en especies criadas', n_prod(num(e.P401).eq(13), e), 'productores'),
        ('L6', 'Productores cuyo número de cultivos cambia al contar cultivos y no tipos', int((ncult_tipo != ncult_cod).sum()), 'productores'),
        ('L7', 'Especies sin animales muertos que el script dejaba sin dato', int(sin_muertes.sum()), 'filas de especie'),
        ('L8', 'Productores que solo accedían a información por talleres', n_prod(m7 & ~m36, c7), 'productores'),
        ('A', 'Productores con venta pecuaria en más de una especie (el script promediaba el valor)', int((especies_pec > 1).sum()), 'productores'),
        ('S', 'Productores con datos de suelo y agua (P301A) que el script no encontraba', n_prod(b3[SUELO].notna().any(axis=1), b3), 'productores'),
    ]


REGISTRO = pd.concat([pd.DataFrame(registro_cambios(a), columns=['código', 'cambio', f'casos {a}', 'unidad']) for a in ANIOS], axis=1)
REGISTRO = REGISTRO.loc[:, ~REGISTRO.columns.duplicated()][['código', 'cambio', 'casos 2024', 'casos 2025', 'unidad']]
display(REGISTRO)

# ## Etapa 6. Preparación de indicadores
# 
# Una sola función construye todos los indicadores del productor. Sus opciones permiten reproducir el script tal cual o aplicar cada corrección, y eso es lo que permite la comparación paso a paso del final.
# 
# **Normalización corregida** (para los 6 indicadores continuos):
# - Los límites (percentiles 1 y 99) se calculan con el factor de expansión y **solo con 2024**; 2025 usa los mismos límites, igual que el script.
# - El valor por hectárea y el valor sobre costo pasan por logaritmo antes de escalar, porque son muy asimétricos.
# - El **rendimiento** pasa a ser **relativo a cada cultivo**: kg/ha del productor dividido entre la mediana nacional 2024 de ese cultivo (cultivos con al menos 30 casos), promediado con la superficie cosechada. El script sumaba toneladas de cultivos distintos, lo que medía qué se siembra más que la productividad.

def multisel(df, cols, puntajes, excluir=()):
    """Opción múltiple: puntaje de la mejor opción marcada (misma regla que el script)."""
    partes = []
    for c in cols:
        if c not in df.columns:
            continue
        cod = c.split('_')[-1]
        if cod in {str(x) for x in excluir}:
            continue
        v = float(puntajes.get(cod, 100.0))
        partes.append(si100(df[c]).map({100.0: v, 0.0: 0.0}))
    return pd.concat(partes, axis=1).max(axis=1) if partes else pd.Series(np.nan, index=df.index)


def media_filas(df, cols):
    cols = [c for c in cols if c in df.columns]
    return pd.concat([si100(df[c]) for c in cols], axis=1).mean(axis=1) if cols else pd.Series(np.nan, index=df.index)


def al_productor(df, reglas):
    g = df.groupby(LLAVE)
    out = {}
    for c, how in reglas.items():
        out[c] = g[c].sum(min_count=1) if how == 'sum' else getattr(g[c], how)()
    return pd.DataFrame(out).reset_index()


def prop_superficie(df, cumple, base, area):
    """% de la superficie (de las filas con dato) donde se cumple la condición; sin superficie, % de filas."""
    a = num(df[area]).fillna(0).clip(lower=0)
    t = pd.DataFrame({'num': (a * cumple.astype(float)).where(base), 'den': a.where(base),
                      'cn': cumple.astype(float).where(base), 'cd': base.astype(float).where(base)})
    t[LLAVE] = df[LLAVE].values
    s = t.groupby(LLAVE)[['num', 'den', 'cn', 'cd']].sum(min_count=1)
    return pd.Series(np.where(s.den > 0, s.num / s.den, s.cn / s.cd) * 100, index=s.index)


def media_ponderada(df, valor, area):
    v = valor
    a = num(df[area]).fillna(0).clip(lower=0).where(v.notna())
    t = pd.DataFrame({'va': v * a, 'a': a, 'v': v, 'n': v.notna().astype(float).where(v.notna())})
    t[LLAVE] = df[LLAVE].values
    s = t.groupby(LLAVE)[['va', 'a', 'v', 'n']].sum(min_count=1)
    return pd.Series(np.where(s.a > 0, s.va / s.a, s.v / s.n), index=s.index)


PUNT_COMPRADOR = {'1': 50, '2': 80, '3': 60, '4': 100, '5': 100, '6': 70, '7': 50}


def universo(a, cfg):
    c = CAR[a].copy()
    if cfg['universo'] == 'script':
        c['factor'] = c.FACTOR_PRODUCTOR.fillna(1.0)       # el script daba factor 1 a quien no tenía
    else:
        c = c[c.RESFIN.isin([1, 2]) & c.CODIGO.eq(1) & c.FACTOR_PRODUCTOR.gt(0)].copy()
        c['factor'] = c.FACTOR_PRODUCTOR
    return c


def construir(a, cfg):
    """Base de un productor por fila con todos los indicadores (antes de normalizar)."""
    L = cfg['lectura'] == 'corregida'
    A = cfg['agregacion'] == 'reglas'
    SR = cfg['composicion'].startswith('sin_repetidos')
    R = RAW[a]
    U = universo(a, cfg)
    partes = []

    # CAP100A_01 (una fila por productor)
    d = R['CAP100A_01']
    partes.append(al_productor(d.assign(experiencia_agro=num(d.P101), sup_total_ha=num(d.P104_SUP_HA)),
                               {'experiencia_agro': 'mean', 'sup_total_ha': 'mean'}))

    # CAP100A_03 (parcela)
    d = R['CAP100A_03'].copy()
    d['score_titulo'] = num(d.P112).map({1: 100, 2: 75, 3: 50, 4: 0})
    d['score_no_siembra'] = num(d.P140).map({1: 0, 2: 40, 3: 0, 4: 30, 5: 0, 6: 60, 7: 0, 8: 50})
    p = al_productor(d, {'score_titulo': 'mean', 'score_no_siembra': 'mean'}).set_index(LLAVE)
    if A:
        p['score_titulo'] = media_ponderada(d, d.score_titulo, 'P105_SUP_HA')
    partes.append(p.reset_index())

    # CAP100A_04 (parcela y uso de la tierra)
    d = R['CAP100A_04'].copy()
    if A:
        p = pd.DataFrame({
            'riego_actual': prop_superficie(d, num(d.P119).eq(1), num(d.P119).notna(), 'P117_SUP_HA'),
            'riego_tecnif_actual': prop_superficie(d, num(d.P121).isin(range(1, 7)), num(d.P119).notna(), 'P117_SUP_HA'),
            'semilla_cert_actual': prop_superficie(d, num(d.P122).eq(1), num(d.P122).notna(), 'P117_SUP_HA')}).reset_index()
    else:
        d['riego_actual'] = si100(d.P119)
        d['riego_tecnif_actual'] = num(d.P121).isin(range(1, 7)).astype(float) * 100   # sin dato cuenta como 0
        d['semilla_cert_actual'] = si100(d.P122)
        p = al_productor(d, {k: 'mean' for k in ['riego_actual', 'riego_tecnif_actual', 'semilla_cert_actual']})
    partes.append(p)

    # CAP200AB (cultivo cosechado)
    d = R['CAP200AB'].copy()
    equiv = num(d.P219_EQUIV_KG)
    if L:
        d['prod_kg'] = (num(d.P219_CANT_1).fillna(0) + decimal3(d.P219_CANT_2)) * equiv
        d['vend'] = (num(d.P220_1_CANT_1).fillna(0) + decimal3(d.P220_1_CANT_2)) * equiv
        d['cultivo_aux'] = d.P204_COD.astype(str).where(d.P204_COD.notna())
    else:
        d['prod_kg'] = equiv                                                 # el script sumaba el factor de la unidad
        d['vend'] = pd.concat([num(d.P220_1_CANT_1), num(d.P220_1_CANT_2.astype(str).str.strip())], axis=1).sum(axis=1, min_count=1)
        d['cultivo_aux'] = d.P204_TIPO.astype(str).where(d.P204_TIPO.notna())
    d['sup'] = num(d.P217_SUP_HA)
    d['valor'] = num(d.P220_1_VAL)
    d['venta_fuera_chacra'] = multisel(d, ['P221_1', 'P221_2'], {'1': 50, '2': 100})
    d['score_comprador_agri'] = multisel(d, r('P222_', 1, 7), PUNT_COMPRADOR)
    d['score_destino_agri'] = multisel(d, r('P223_', 1, 6), {'1': 50, '2': 75, '3': 100, '4': 100, '5': 100, '6': 25})
    seniales = [(d.valor > 0) * 100.0, (d.vend > 0) * 100.0] + [d[c].map(lambda x: 100 if pd.notna(x) and x > 0 else np.nan)
                                                              for c in ['venta_fuera_chacra', 'score_comprador_agri', 'score_destino_agri']]
    d['vendio_agri'] = pd.concat(seniales, axis=1).max(axis=1)
    d['prod_no_afectada_agri'] = num(d.P223A).map({1: 0, 2: 100})
    d['semilla_cert_cosecha'] = si100(d.P214)
    reg = {'prod_kg': 'sum', 'sup': 'sum', 'valor': 'sum', 'vend': 'sum', 'venta_fuera_chacra': 'mean',
           'score_comprador_agri': 'mean', 'score_destino_agri': 'mean', 'vendio_agri': 'max' if A else 'mean',
           'prod_no_afectada_agri': 'mean', 'semilla_cert_cosecha': 'mean'}
    p = al_productor(d, reg).set_index(LLAVE)
    if A:
        p['prod_no_afectada_agri'] = prop_superficie(d, num(d.P223A).eq(2), num(d.P223A).notna(), 'P217_SUP_HA')
        p['semilla_cert_cosecha'] = prop_superficie(d, num(d.P214).eq(1), num(d.P214).notna(), 'P217_SUP_HA')
    p['n_cultivos'] = d.groupby(LLAVE).cultivo_aux.nunique()
    p = p.rename(columns={'sup': 'superficie_cosechada_ha', 'valor': 'valor_venta_agri'})
    p['rendimiento_tn_ha_agregado'] = p.prod_kg / 1000 / p.superficie_cosechada_ha.replace(0, np.nan)
    p['prop_venta_agri_agregado'] = (p.vend / p.prod_kg.replace(0, np.nan)).clip(0, 1) * 100   # en el script, con insumos errados
    partes.append(p.reset_index())
    cultivos = d[LLAVE + ['P204_COD', 'prod_kg', 'sup']].merge(U[LLAVE + ['factor']], on=LLAVE)

    # CAP200E (cultivo: semilla e insumos)
    d = R['CAP200E'].copy()
    d['semilla_formal'] = multisel(d, r('P235A_', 1, 10), {'1': 40, '2': 40, '3': 60, '4': 100, '5': 100, '6': 20, '7': 50, '8': 40, '9': 100, '10': 40})
    for v, n in [('P236', 'uso_abono'), ('P238', 'uso_fertilizantes'), ('P240', 'uso_plaguicidas')]:
        d[n] = si100(d[v])
    partes.append(al_productor(d, {'semilla_formal': 'mean', 'uso_abono': 'max' if A else 'mean',
                                   'uso_fertilizantes': 'max' if A else 'mean', 'uso_plaguicidas': 'max' if A else 'mean'}))

    # CAP300AB (una fila por productor)
    d = R['CAP300AB'].copy()
    d['control_biologico_mip'] = media_filas(d, ['P301A_16', 'P301A_17'])
    d['bpa_condicionadas'] = media_filas(d, BPA24 if L else BPA45)
    d['uso_epp_plaguicidas'] = multisel(d, r('P325B_', 1, 7), {'1': 100, '2': 100, '3': 100, '4': 100, '5': 100, '6': 70, '7': 0})
    d['manejo_envases_plaguicidas'] = multisel(d, r('P326B_', 1, 7), {'1': 0, '2': 20, '3': 0, '4': 0, '5': 100, '6': 100, '7': 50})
    cols = ['control_biologico_mip', 'bpa_condicionadas', 'uso_epp_plaguicidas', 'manejo_envases_plaguicidas']
    if cfg['suelo_agua']:
        d['manejo_suelo_bpa'] = media_filas(d, [v for v in SUELO if not (SR and v == 'P301A_4')])
        d['conservacion_ladera'] = media_filas(d, LADERA)
        d['gestion_agua_bpa'] = media_filas(d, AGUA)
        cols += ['manejo_suelo_bpa', 'conservacion_ladera', 'gestion_agua_bpa']
    partes.append(al_productor(d, {c: 'mean' for c in cols}))

    # CAP400A (especie criada)
    d = R['CAP400A'].copy()
    esp = num(d.P401)
    d['especie_aux'] = esp.where(esp.ne(13)) if L else esp
    partes.append(d.groupby(LLAVE).especie_aux.nunique().rename('n_especies').reset_index())

    # CAP400A_1 (especie: ventas y mortalidad)
    d = R['CAP400A_1'].copy()
    d['valor_venta_pec'] = pd.concat([num(d.P403A_4_1_VAL), num(d.P403A_4_2_VAL)], axis=1).sum(axis=1, min_count=1)
    d['score_comprador_pec'] = multisel(d, r('P403B_', 1, 7), PUNT_COMPRADOR)
    d['vendio_pec'] = pd.concat([(d.valor_venta_pec > 0) * 100.0,
                                 d.score_comprador_pec.map(lambda x: 100 if pd.notna(x) and x > 0 else np.nan)], axis=1).max(axis=1)
    malas = pd.concat([si100(d[f'P403C_{i}']) for i in [1, 2, 3, 4, 6, 7, 8]], axis=1).max(axis=1)
    if L:
        murieron = num(d.P403A_7_ENT).fillna(0).gt(0)
        d['score_mortalidad_pec'] = np.where(~murieron, 100.0, np.where(malas.eq(100), 0.0, 100.0))
    else:
        d['score_mortalidad_pec'] = (100 - malas).combine_first(si100(d.P403C_9))
    partes.append(al_productor(d, {'valor_venta_pec': 'sum' if A else 'mean', 'score_comprador_pec': 'mean',
                                   'vendio_pec': 'max' if A else 'mean', 'score_mortalidad_pec': 'min' if A else 'mean'}))

    # CAP500AB (productor con ganado)
    d = R['CAP500AB'].copy()
    d['bpp_sanidad'] = media_filas(d, r('P501A_', 1, 10))
    d['bpp_alimentacion'] = media_filas(d, r('P501A_', 11, 15) + (['P501A_15A'] if L else ['P501AA_15A']))
    d['bpp_productos'] = media_filas(d, ['P501A_16F', 'P501A_16G'])
    d['bpp_pastos'] = media_filas(d, r('P501A_', 17, 23))
    d['uso_responsable_vet'] = media_filas(d, ['P501A_6', 'P501A_7'])
    d['recomendacion_tecnica_vet'] = multisel(d, r('P502B_', 1, 6), {'1': 100, '2': 100, '3': 100, '4': 100, '5': 40, '6': 100})
    d['compra_formal_vet'] = multisel(d, r('P503B_', 1, 5), {'1': 100, '2': 100, '3': 0, '4': 70, '5': 0})
    partes.append(al_productor(d, {c: 'mean' for c in ['bpp_sanidad', 'bpp_alimentacion', 'bpp_productos', 'bpp_pastos',
                                                       'uso_responsable_vet', 'recomendacion_tecnica_vet', 'compra_formal_vet']}))

    # CAP600
    d = R['CAP600'].copy()
    d['residuos_cultivos_score'] = multisel(d, r('P601_', 1, 7), {'1': 0, '2': 100, '3': 0, '4': 100, '5': 50, '6': 50}, excluir=[7])
    d['residuos_pecuarios_score'] = multisel(d, r('P602_', 1, 7), {'1': 0, '2': 50, '3': 0, '4': 100, '5': 100, '6': 0, '7': 50})
    d['sin_minas_cercanas'] = num(d.P603).map({1: 0, 2: 100})
    d['informado_contaminacion'] = si100(d.P604)
    d['conoce_lmp'] = si100(d.P605A)
    d['almacenamiento_score'] = multisel(d, r('P606_', 1, 6), {'1': 100, '2': 0, '3': 100, '4': 0, '5': 40, '6': 50})
    d['identificacion_alimentos'] = si100(d.P607)
    d['certificacion_calidad'] = si100(d.P608)
    partes.append(al_productor(d, {c: 'mean' for c in ['residuos_cultivos_score', 'residuos_pecuarios_score', 'sin_minas_cercanas',
                                                       'informado_contaminacion', 'conoce_lmp', 'almacenamiento_score',
                                                       'identificacion_alimentos', 'certificacion_calidad']}))

    # CAP700
    d = R['CAP700'].copy()
    d['recibio_capacitacion'] = si100(d.P701)
    d['recibio_asistencia'] = si100(d.P704)
    d['conoce_eca'] = si100(d.P706B)
    d['uso_info_agropecuaria'] = media_filas(d, [v for v in INFO if not (SR and v == 'P707_5')])
    d['uso_info_agroclimatica'] = si100(d.P707_5)
    patron = r'P709_.*_(3|6)' if L else r'P709_.*_(3|6|7)'
    medios = [c for c in d.columns if re.fullmatch(patron, c)]
    d['acceso_info_medios_modernos'] = pd.concat([si100(d[c]) for c in medios], axis=1).max(axis=1)
    partes.append(al_productor(d, {c: 'mean' for c in ['recibio_capacitacion', 'recibio_asistencia', 'conoce_eca', 'uso_info_agropecuaria',
                                                       'uso_info_agroclimatica', 'acceso_info_medios_modernos']}))

    # CAP800, CAP900, CAP1000
    d = R['CAP800'].copy()
    d['pertenece_organizacion'] = si100(d.P801)
    d['usuario_agua_organizado'] = num(d.P810).map({1: 100, 2: 0, 3: 50})
    partes.append(al_productor(d, {'pertenece_organizacion': 'mean', 'usuario_agua_organizado': 'mean'}))
    d = R['CAP900'].copy()
    d['solicito_credito'] = si100(d.P901)
    d['seguro_agropecuario'] = si100(d.P905)
    d['cuenta_ahorro'] = si100(d.P907)
    d['ahorro_formal'] = multisel(d, r('P908_', 1, 8), {str(i): 100 for i in range(1, 8)} | {'8': 50})
    partes.append(al_productor(d, {c: 'mean' for c in ['solicito_credito', 'seguro_agropecuario', 'cuenta_ahorro', 'ahorro_formal']}))
    d = R['CAP1000'].copy()
    partes.append(al_productor(d.assign(costo_total_agropec=num(d.P1000_TOTAL)), {'costo_total_agropec': 'mean'}))

    # CAP1200B_ME (máquina o equipo)
    d = R['CAP1200B_ME'].copy()
    d['modalidad_maquinaria_score'] = num(d.P1208).map({1: 100, 2: 90, 3: 60, 4: 70, 5: 50, 6: 50})
    partes.append(al_productor(d, {'modalidad_maquinaria_score': 'mean'}))

    # Unión a la carátula
    b = U.copy()
    for p in partes:
        b = b.merge(p, on=LLAVE, how='left')

    if L:   # a quien no cría animales no le corresponde la mortalidad; la venta pecuaria tampoco, si tiene cultivos
        sin_animales = b.n_especies.fillna(0).eq(0)
        con_cultivos = b.n_cultivos.fillna(0).gt(0)
        b.loc[sin_animales, 'score_mortalidad_pec'] = np.nan
        b.loc[sin_animales & con_cultivos, 'vendio_pec'] = np.nan
        b.loc[sin_animales & ~con_cultivos, 'vendio_pec'] = 0.0      # sin ninguna actividad en el año: no vendió

    # Derivados
    vvt = b.valor_venta_agri.fillna(0) + b.valor_venta_pec.fillna(0)
    b['valor_venta_total'] = vvt.where(vvt != 0)
    b['ratio_valor_costo'] = b.valor_venta_total / b.costo_total_agropec.replace(0, np.nan)
    b['valor_agri_ha'] = b.valor_venta_agri / b.superficie_cosechada_ha.replace(0, np.nan)
    b['intensidad_uso_tierra'] = b.superficie_cosechada_ha / b.sup_total_ha.replace(0, np.nan)
    b['diversificacion_total'] = b.n_cultivos.fillna(0) + b.n_especies.fillna(0)
    insumos = ['uso_abono', 'uso_fertilizantes', 'uso_plaguicidas'] + ([] if SR else ['semilla_formal', 'semilla_cert_actual', 'semilla_cert_cosecha'])
    b['ind_insumos_modernos'] = b[insumos].mean(axis=1)
    return b, cultivos

def cuantil_pond(x, w, qs):
    m = x.notna() & w.notna() & (w > 0) & np.isfinite(x)
    xv, wv = x[m].to_numpy(float), w[m].to_numpy(float)
    o = np.argsort(xv)
    xv, wv = xv[o], wv[o]
    cw = (np.cumsum(wv) - 0.5 * wv) / wv.sum()
    return np.interp(qs, cw, xv)


CONTINUOS = ['rendimiento_tn_ha_agregado', 'valor_agri_ha', 'intensidad_uso_tierra', 'ratio_valor_costo',
             'diversificacion_total', 'experiencia_agro']
CON_LOG = {'rendimiento_tn_ha_agregado', 'valor_agri_ha', 'ratio_valor_costo'}


class Escala:
    """Límites fijos de 2024. modo: 'script' (percentiles sin ponderar, lineal), 'corregida' (ponderados,
    logaritmo en montos y rendimiento relativo) o 'percentil' (posición en la distribución ponderada 2024)."""

    def __init__(self, modo):
        self.modo, self.lim, self.ref = modo, {}, None

    def rendimiento_relativo(self, cult):
        c = cult[(cult.sup > 0) & (cult.prod_kg > 0)].copy()
        c['y'] = c.prod_kg / c.sup
        c['r'] = c.y / c.P204_COD.astype(str).map(self.ref)
        c = c[c.r.notna()]
        s = c.assign(rs=c.r * c.sup).groupby(LLAVE)[['rs', 'sup']].sum()
        return (s.rs / s.sup).rename('rend_rel')

    def preparar(self, b, cult, ajustar):
        b = b.copy()
        if self.modo != 'script':
            if ajustar:
                c = cult[(cult.sup > 0) & (cult.prod_kg > 0)].copy()
                c['y'] = c.prod_kg / c.sup
                c['P204_COD'] = c.P204_COD.astype(str)
                n = c.groupby('P204_COD').size()
                self.ref = {k: cuantil_pond(g.y, g.factor, [.5])[0] for k, g in c.groupby('P204_COD') if n[k] >= 30}
            rr = self.rendimiento_relativo(cult)
            b = b.drop(columns='rendimiento_tn_ha_agregado').merge(rr.rename('rendimiento_tn_ha_agregado').reset_index(), on=LLAVE, how='left')
        return b

    def transformar(self, b, cult, ajustar):
        b = self.preparar(b, cult, ajustar)
        for v in CONTINUOS:
            x = b[v].replace([np.inf, -np.inf], np.nan)
            if self.modo == 'corregida' and v in CON_LOG:
                x = np.log1p(x.clip(lower=0))
            if ajustar:
                if self.modo == 'script':
                    p01, p99 = x.quantile([.01, .99]) if x.notna().sum() >= 20 else (np.nan, np.nan)
                    xc = x.clip(p01, p99)
                    self.lim[v] = dict(p01=p01, p99=p99, lo=xc.min(), hi=xc.max())
                elif self.modo == 'corregida':
                    p01, p99 = cuantil_pond(x, b.factor, [.01, .99])
                    self.lim[v] = dict(p01=p01, p99=p99, lo=p01, hi=p99)
                else:
                    m = x.notna() & b.factor.gt(0)
                    o = np.argsort(x[m].to_numpy())
                    xs, ws = x[m].to_numpy()[o], b.factor[m].to_numpy()[o]
                    self.lim[v] = dict(xs=xs, cw=(np.cumsum(ws) - .5 * ws) / ws.sum())
            L = self.lim[v]
            if self.modo == 'percentil':
                z = pd.Series(np.interp(x.fillna(0), L['xs'], L['cw']) * 100, index=b.index).where(x.notna())
            else:
                xc = x.clip(L['p01'], L['p99'])
                z = (100 * (xc - L['lo']) / (L['hi'] - L['lo'])).clip(0, 100)
            b[f'z_{v}'] = z
        return b

# ## Etapas 7 a 10: funciones de agregación y resultados
# 
# - **Subíndice:** promedio simple de los indicadores que el productor tiene.
# - **ICPA:** promedio ponderado de los subíndices. El cálculo corregido exige los 7 subíndices (el script se conformaba con 1).
# - **Cifra nacional o departamental:** promedio del ICPA ponderado por el factor de expansión, sin Callao.

def composicion(cfg):
    if cfg['composicion'] == 'sin_repetidos':
        return COMP_FINAL
    if cfg['composicion'] == 'sin_repetidos_div_res':
        return COMP_DIV_RES
    comp = {s: list(v) for s, v in COMP_SCRIPT.items()}
    if cfg['suelo_agua']:
        comp['SOST'] += ['manejo_suelo_bpa', 'conservacion_ladera', 'gestion_agua_bpa']
    return comp


def indices(b, comp, pesos=PESOS_IGUALES, min_sub=1, media='aritmetica'):
    b = b.copy()
    for s, cols in comp.items():
        b[f'ICPA_{s}'] = b[cols].mean(axis=1)
    T = b[[f'ICPA_{s}' for s in SUBS]]
    T.columns = SUBS
    W = pd.Series(pesos)[SUBS]
    den = T.notna().mul(W, axis=1).sum(axis=1).replace(0, np.nan)
    if media == 'geometrica':
        icpa = np.exp(np.log(T.clip(lower=1)).mul(W, axis=1).sum(axis=1, min_count=1) / den)
    else:
        icpa = T.mul(W, axis=1).sum(axis=1, min_count=1) / den
    b['n_subindices'] = T.notna().sum(axis=1)
    b['ICPA'] = icpa.clip(0, 100).where(b.n_subindices >= min_sub)
    return b


def publicable(b):
    return b[b.ccdd.notna() & b.ccdd.ne(CALLAO)]


def media_pond(b, col):
    m = b[col].notna() & b.factor.gt(0)
    return np.average(b.loc[m, col], weights=b.loc[m, 'factor']) if m.any() else np.nan


def nacional(b):
    p = publicable(b)
    out = {'n': int(p.ICPA.notna().sum()), 'expandidos': p.loc[p.ICPA.notna(), 'factor'].sum(), 'ICPA': media_pond(p, 'ICPA')}
    out |= {s: media_pond(p, f'ICPA_{s}') for s in SUBS}
    return out


def departamental(b, col='ICPA'):
    p = publicable(b)
    g = p[p[col].notna()].groupby('departamento')
    t = pd.DataFrame({'n': g.size(), col: g.apply(lambda x: np.average(x[col], weights=x.factor))})
    return t[t.n >= MIN_N_DEP]


def correr(cfg, pesos=PESOS_IGUALES, media='aritmetica'):
    esc = Escala(cfg['normalizacion'])
    res = {}
    for a in ANIOS:
        b, cult = construir(a, cfg)
        b = esc.transformar(b, cult, ajustar=(a == 2024))
        res[a] = indices(b, composicion(cfg), pesos, cfg['min_sub'], media)
    return res, esc

# ## Réplica del script y correcciones paso a paso
# 
# El paso **R0** reproduce el script tal cual. Si coincide con su salida publicada (28,77 en 2024 y 29,64 en 2025), el resto de los pasos mide el efecto de cada corrección sobre la misma base. Cada paso conserva las correcciones de los anteriores; R7 es el cálculo corregido completo.

BASE_CFG = dict(universo='script', lectura='script', suelo_agua=False, agregacion='script',
                normalizacion='script', composicion='script', min_sub=1)
PASOS = [
    ('R0', 'Réplica del script', {}),
    ('R1', 'Universo: entrevistados, personas naturales', {'universo': 'corregido'}),
    ('R2', 'Lectura de variables corregida (L1–L8)', {'lectura': 'corregida'}),
    ('R3', 'Se recuperan suelo y agua (P301A)', {'suelo_agua': True}),
    ('R4', 'Reglas para llevar cada módulo al productor', {'agregacion': 'reglas'}),
    ('R5', 'Normalización ponderada, log y rendimiento relativo', {'normalizacion': 'corregida'}),
    ('R6', 'Cada indicador en una sola dimensión', {'composicion': 'sin_repetidos'}),
    ('R7', 'Exigir los 7 subíndices (cálculo final)', {'min_sub': 7}),
]
RES, CFG = {}, dict(BASE_CFG)
for cod, nombre, cambio in PASOS:
    CFG = CFG | cambio
    RES[cod], esc = correr(CFG)
    print(cod, nombre, '->', {a: round(nacional(RES[cod][a])['ICPA'], 2) for a in ANIOS})
FINAL, ESC_FINAL, CFG_FINAL = RES['R7'], esc, CFG

ORIG = pd.read_excel(DIR_ORIG / 'ICPA_ENA2024_2025_par_comparable.xlsx', sheet_name='01_nacional').set_index('anio')
rep = pd.DataFrame({a: nacional(RES['R0'][a]) for a in ANIOS}).T
chk = pd.DataFrame({'script (salida publicada)': ORIG.ICPA_igual_7D, 'réplica R0': rep.ICPA,
                    'diferencia': rep.ICPA - ORIG.ICPA_igual_7D, 'n script': ORIG.n_muestra, 'n réplica': rep.n})
for s in SUBS:
    chk[f'dif. {s}'] = rep[s] - ORIG[f'ICPA_{s}']
display(chk)
print('La réplica coincide con el script:', bool((chk.diferencia.abs() < 0.05).all()))

# ## Etapa 7. Consistencia (sobre el cálculo corregido)

def consistencia(a):
    b = FINAL[a]
    U = b[LLAVE]
    d = RAW[a]['CAP200AB'].merge(U, on=LLAVE)
    equiv = num(d.P219_EQUIV_KG)
    prod = (num(d.P219_CANT_1).fillna(0) + decimal3(d.P219_CANT_2)) * equiv
    vend = (num(d.P220_1_CANT_1).fillna(0) + decimal3(d.P220_1_CANT_2)) * equiv
    c9 = RAW[a]['CAP900'].merge(U, on=LLAVE)
    return {
        'Superficie cosechada mayor que la superficie total (puede ser por varias cosechas al año)': int((b.superficie_cosechada_ha > b.sup_total_ha * 1.001).sum()),
        'Cultivos con lo vendido mayor que lo producido': int((vend > prod * 1.001).sum()),
        'Responden "obtuvo crédito" sin haberlo solicitado': int((c9.P902.notna() & num(c9.P901).ne(1)).sum()),
        'Productores con ICPA (7 subíndices)': int(b.ICPA.notna().sum()),
        'Productores del universo sin ICPA (les falta algún subíndice)': int(b.ICPA.isna().sum()),
    }


CONSISTENCIA = pd.DataFrame({a: consistencia(a) for a in ANIOS})
display(CONSISTENCIA)

INDICADORES = [i for s in SUBS for i in COMP_FINAL[s]]
DIM = {i: s for s in SUBS for i in COMP_FINAL[s]}
filas = []
for i in INDICADORES:
    f = {'dimensión': DIM[i], 'indicador': i}
    for a in ANIOS:
        p = publicable(FINAL[a])
        f[f'media {a}'] = media_pond(p, i)
        f[f'cobertura {a} (%)'] = 100 * p[i].notna().mean()
    f['cambio'] = f['media 2025'] - f['media 2024']
    f['cambio de cobertura (pp)'] = f['cobertura 2025 (%)'] - f['cobertura 2024 (%)']
    filas.append(f)
ENTRE_ANIOS = pd.DataFrame(filas)
print('Indicadores con cambio de más de 5 puntos o de más de 10 pp de cobertura entre años:')
display(ENTRE_ANIOS[(ENTRE_ANIOS.cambio.abs() > 5) | (ENTRE_ANIOS['cambio de cobertura (pp)'].abs() > 10)])

# Cifras para contrastar con el informe del INEI "Productores agropecuarios: principales resultados de la ENA 2022–2025"
externo = []
for a in ANIOS:
    b = FINAL[a]
    w = b.factor
    externo.append({'año': a, 'productores expandidos (personas naturales)': w.sum(),
                    '% con alguna parcela bajo riego': 100 * np.average(b.riego_actual.fillna(0).gt(0), weights=w),
                    '% que solicitó crédito': 100 * np.average(b.solicito_credito.eq(100), weights=w),
                    '% que recibió asistencia técnica': 100 * np.average(b.recibio_asistencia.eq(100), weights=w),
                    '% que pertenece a una organización': 100 * np.average(b.pertenece_organizacion.eq(100), weights=w)})
EXTERNO = pd.DataFrame(externo).set_index('año').T
print('Para contrastar con el informe del INEI (ya descargado en la carpeta ENA 2025):')
display(EXTERNO)

# ## Etapa 8. Análisis exploratorio (2024, cálculo corregido)

def mediana_pond(x, w):
    return cuantil_pond(x, w, [.5])[0]


filas = []
p = publicable(FINAL[2024])
for i in INDICADORES:
    x = p[i]
    m = x.notna()
    filas.append({'dimensión': DIM[i], 'indicador': i, 'cobertura (%)': 100 * m.mean(),
                  'media': media_pond(p, i), 'mediana': mediana_pond(x, p.factor),
                  '% en 0': 100 * np.average(x[m].le(0.0001), weights=p.factor[m]),
                  '% en 100': 100 * np.average(x[m].ge(99.999), weights=p.factor[m])})
DESCRIPTIVOS = pd.DataFrame(filas)
display(DESCRIPTIVOS)

fig, ax = plt.subplots(2, 6, figsize=(15, 5))
crudo, cult24 = construir(2024, CFG_FINAL)
crudo = publicable(ESC_FINAL.preparar(crudo, cult24, ajustar=False))
nombres = {'rendimiento_tn_ha_agregado': 'Rendimiento relativo', 'valor_agri_ha': 'Valor por ha (S/)',
           'intensidad_uso_tierra': 'Intensidad de uso', 'ratio_valor_costo': 'Valor sobre costo',
           'diversificacion_total': 'Diversificación', 'experiencia_agro': 'Experiencia (años)'}
for k, v in enumerate(CONTINUOS):
    x = crudo[v].replace([np.inf, -np.inf], np.nan).dropna()
    x = x[x <= x.quantile(.995)]
    ax[0, k].hist(x, bins=40, color=C_ORIG, edgecolor='white', linewidth=.5)
    ax[0, k].set_title(nombres[v])
    ax[1, k].hist(p[f'z_{v}'].dropna(), bins=40, color=C_CORR, edgecolor='white', linewidth=.5)
    ax[1, k].set_xlim(0, 100)
ax[0, 0].set_ylabel('Valor original')
ax[1, 0].set_ylabel('Escala 0–100')
fig.suptitle('Indicadores continuos 2024: valor original (arriba) y escala 0–100 corregida (abajo)', color=C_TXT)
fig.tight_layout()
fig.savefig(OUT / 'continuos_2024.png', dpi=150)
plt.show()

C = p[INDICADORES].corr(method='spearman', min_periods=200)
mapa = LinearSegmentedColormap.from_list('div', [C_ORIG, '#efefef', C_CORR])
fig, ax = plt.subplots(figsize=(12, 10.5))
im = ax.imshow(C, cmap=mapa, vmin=-1, vmax=1)
ax.set_xticks(range(len(C)), C.columns, rotation=90, fontsize=6)
ax.set_yticks(range(len(C)), [f'{DIM[i]} · {i}' for i in C.index], fontsize=6)
ax.grid(False)
cortes = np.cumsum([len(COMP_FINAL[s]) for s in SUBS])[:-1] - .5
for c in cortes:
    ax.axhline(c, color=C_TXT2, lw=.6)
    ax.axvline(c, color=C_TXT2, lw=.6)
fig.colorbar(im, ax=ax, shrink=.6, label='Correlación de Spearman')
ax.set_title('Correlaciones entre indicadores, 2024 (las líneas separan las dimensiones)')
fig.tight_layout()
fig.savefig(OUT / 'correlaciones_2024.png', dpi=150)
plt.show()

pares = C.where(np.triu(np.ones(C.shape, bool), 1)).stack()
print('Pares de indicadores con correlación de 0,8 o más (posibles duplicados):')
display(pares[pares.abs() >= .8].rename('rho').reset_index())

filas = []
for s in SUBS:
    cs = COMP_FINAL[s]
    Cs = C.loc[cs, cs].to_numpy()
    k = len(cs)
    rbar = np.nanmean(Cs[~np.eye(k, dtype=bool)])
    alfa = k * rbar / (1 + (k - 1) * rbar)
    ev = np.linalg.eigvalsh(np.nan_to_num(Cs, nan=0))[::-1]
    filas.append({'dimensión': s, 'indicadores': k, 'correlación media entre indicadores': rbar,
                  'alfa estandarizado': alfa, '% de varianza del primer componente': 100 * ev[0] / k})
CONFIABILIDAD = pd.DataFrame(filas)
display(CONFIABILIDAD)
print('Referencia: un alfa menor a 0,6 indica que los indicadores de la dimensión no miden algo en común.')

# ## Etapa 9. Agregación y sensibilidad
# 
# El cálculo final usa pesos iguales y promedio aritmético. La tabla muestra cuánto cambian el ICPA nacional y el orden de los departamentos con otras decisiones razonables.

def rho_ranking(res_alt, a):
    d1, d2 = departamental(FINAL[a]), departamental(res_alt[a])
    j = d1.join(d2, rsuffix='_alt', how='inner')
    return j.ICPA.rank().corr(j.ICPA_alt.rank())


SENS = {
    'Final: pesos iguales, promedio aritmético': FINAL,
    'Pesos diferenciados (sin fuente documentada)': correr(CFG_FINAL, pesos=PESOS_DIFERENCIADOS)[0],
    'Promedio geométrico de los subíndices': correr(CFG_FINAL, media='geometrica')[0],
    'Mínimo de 5 subíndices en lugar de 7': correr(CFG_FINAL | {'min_sub': 5})[0],
    'Normalización por percentiles en lugar de MinMax': correr(CFG_FINAL | {'normalizacion': 'percentil'})[0],
    'Con indicadores repetidos (composición del script)': correr(CFG_FINAL | {'composicion': 'script'})[0],
    'Diversificación en RES (excluye a quien no cosechó)': correr(CFG_FINAL | {'composicion': 'sin_repetidos_div_res'})[0],
}
filas = []
for nombre, res in SENS.items():
    f = {'variante': nombre}
    for a in ANIOS:
        n = nacional(res[a])
        f[f'ICPA {a}'] = n['ICPA']
        f[f'productores con ICPA {a}'] = n['n']
    f['cambio 2025-2024'] = f['ICPA 2025'] - f['ICPA 2024']
    f['correlación de ranking departamental con el final (2025)'] = rho_ranking(res, 2025)
    filas.append(f)
SENSIBILIDAD = pd.DataFrame(filas)
display(SENSIBILIDAD)

# ## Etapa 10. Inferencia
# 
# Errores estándar por linealización (Taylor) para una media ponderada, con el segmento (`NSEGM`) como unidad primaria y el departamento como estrato. Es una aproximación: el diseño de la ENA tiene estratos más finos, así que estos errores son algo conservadores. Se marca como **publicable** el departamento con coeficiente de variación menor a 15 %, el criterio del INEI.
# 
# Los mismos 10.723 segmentos se visitan en ambos años, así que la prueba del cambio 2025−2024 calcula la varianza de la diferencia con los segmentos emparejados.

def z_lineal(b, col, dominio=None):
    m = b[col].notna() & b.factor.gt(0)
    if dominio is not None:
        m &= dominio
    W = b.loc[m, 'factor'].sum()
    ybar = (b.loc[m, 'factor'] * b.loc[m, col]).sum() / W
    z = pd.Series(0.0, index=b.index)
    z[m] = b.loc[m, 'factor'] * (b.loc[m, col] - ybar) / W
    return ybar, z.groupby([b.ccdd, b.NSEGM]).sum()


def var_ups(t):
    g = t.groupby(level=0)
    nh = g.transform('size')
    dev = t - g.transform('mean')
    return float(((nh / (nh - 1)) * dev ** 2)[nh > 1].sum())


def estimacion(b, col='ICPA', dominio=None):
    y, t = z_lineal(b, col, dominio)
    ee = np.sqrt(var_ups(t))
    return y, ee


filas = []
for a in ANIOS:
    p = publicable(FINAL[a])
    y, ee = estimacion(p)
    filas.append({'año': a, 'ámbito': 'Nacional', 'ICPA': y, 'error estándar': ee, 'IC 95% inf.': y - 1.96 * ee,
                  'IC 95% sup.': y + 1.96 * ee, 'CV (%)': 100 * ee / y, 'n': int(p.ICPA.notna().sum())})
    for dep in sorted(p.departamento.dropna().unique()):
        dm = p.departamento.eq(dep)
        n = int((dm & p.ICPA.notna()).sum())
        if n < MIN_N_DEP:
            continue
        y, ee = estimacion(p, dominio=dm)
        filas.append({'año': a, 'ámbito': dep, 'ICPA': y, 'error estándar': ee, 'IC 95% inf.': y - 1.96 * ee,
                      'IC 95% sup.': y + 1.96 * ee, 'CV (%)': 100 * ee / y, 'n': n})
INFERENCIA = pd.DataFrame(filas)
INFERENCIA['publicable (CV < 15 %)'] = INFERENCIA['CV (%)'] < 15
display(INFERENCIA[INFERENCIA.ámbito == 'Nacional'])
print('Departamentos con CV de 15 % o más:', int((~INFERENCIA['publicable (CV < 15 %)']).sum()))


def cambio(b24, b25, col='ICPA', dom24=None, dom25=None):
    y24, t24 = z_lineal(b24, col, dom24)
    y25, t25 = z_lineal(b25, col, dom25)
    d = t25.subtract(t24, fill_value=0)
    ee = np.sqrt(var_ups(d))
    return y25 - y24, ee


filas = []
p24, p25 = publicable(FINAL[2024]), publicable(FINAL[2025])
for ambito in ['Nacional'] + sorted(p24.departamento.dropna().unique()):
    d24 = None if ambito == 'Nacional' else p24.departamento.eq(ambito)
    d25 = None if ambito == 'Nacional' else p25.departamento.eq(ambito)
    dif, ee = cambio(p24, p25, dom24=d24, dom25=d25)
    filas.append({'ámbito': ambito, 'cambio 2025-2024': dif, 'error estándar': ee, 'z': dif / ee,
                  'significativo al 95 %': abs(dif / ee) > 1.96})
CAMBIO = pd.DataFrame(filas)
display(CAMBIO[CAMBIO.ámbito == 'Nacional'])
dif0, ee0 = cambio(publicable(RES['R0'][2024]), publicable(RES['R0'][2025]))
print(f'Con el cálculo del script (R0) el cambio nacional sería {dif0:.2f} puntos, con error estándar {ee0:.2f} (z = {dif0 / ee0:.2f}).')
print('Departamentos con cambio estadísticamente distinto de cero:', ', '.join(CAMBIO[(CAMBIO.ámbito != 'Nacional') & CAMBIO['significativo al 95 %']].ámbito) or 'ninguno')

# ## Comparación con el script original
# 
# ### Nacional: efecto de cada corrección

filas = []
for cod, nombre, _ in PASOS:
    for a in ANIOS:
        n = nacional(RES[cod][a])
        filas.append({'paso': cod, 'corrección': nombre, 'año': a, 'n': n['n'], 'ICPA': n['ICPA']} | {s: n[s] for s in SUBS})
PUENTE = pd.DataFrame(filas)
tabla = PUENTE.pivot_table(index=['paso', 'corrección'], columns='año', values='ICPA').reset_index()
tabla['cambio 2025-2024'] = tabla[2025] - tabla[2024]
tabla['efecto del paso en 2024'] = tabla[2024].diff()
tabla['efecto del paso en 2025'] = tabla[2025].diff()
display(tabla)

filas = []
for a in ANIOS:
    s0 = PUENTE[(PUENTE.paso == 'R0') & (PUENTE.año == a)].iloc[0]
    s7 = PUENTE[(PUENTE.paso == 'R7') & (PUENTE.año == a)].iloc[0]
    for k in ['ICPA'] + SUBS:
        filas.append({'año': a, 'índice': k, 'script': s0[k], 'corregido': s7[k], 'diferencia': s7[k] - s0[k]})
SCRIPT_VS_CORREGIDO = pd.DataFrame(filas)
display(SCRIPT_VS_CORREGIDO.pivot(index='índice', columns='año', values=['script', 'corregido', 'diferencia']).loc[['ICPA'] + SUBS])

import textwrap
fig, ax = plt.subplots(figsize=(12, 5))
x = np.arange(len(PASOS))
for a, col in zip(ANIOS, [C_ORIG, C_CORR]):
    y = tabla[a].to_numpy()
    ax.plot(x, y, marker='o', ms=6, lw=2, color=col, label=str(a))
    ax.annotate(f'{a}: {y[-1]:.1f}', (x[-1], y[-1]), xytext=(8, 0), textcoords='offset points', va='center', color=C_TXT, fontsize=9)
    ax.annotate(f'{y[0]:.1f}', (x[0], y[0]), xytext=(-8, 0), textcoords='offset points', va='center', ha='right', color=C_TXT, fontsize=9)
ax.set_xticks(x, [c + '\n' + textwrap.fill(n, 17) for c, n, _ in PASOS], fontsize=7.5)
ax.set_xlim(-.6, len(PASOS) - .2)
ax.set_ylabel('ICPA nacional (0–100)')
ax.set_title('ICPA nacional: del script (R0) al cálculo corregido (R7), una corrección a la vez')
ax.legend(frameon=False, loc='upper left')
fig.tight_layout()
fig.savefig(OUT / 'puente_nacional.png', dpi=150)
plt.show()

# ### Departamentos

DEP_ORIG = pd.read_excel(DIR_ORIG / 'ICPA_ENA2024_2025_par_comparable.xlsx', sheet_name='02_departamentos')
filas = []
for a in ANIOS:
    o = DEP_ORIG[DEP_ORIG.anio == a].set_index('departamento')[['ICPA_igual_7D']].rename(columns={'ICPA_igual_7D': 'script'})
    f = departamental(FINAL[a]).rename(columns={'ICPA': 'corregido'})
    j = o.join(f[['corregido']], how='outer')
    j['año'] = a
    j['puesto script'] = j.script.rank(ascending=False, method='min')
    j['puesto corregido'] = j.corregido.rank(ascending=False, method='min')
    j['cambio de puesto'] = j['puesto script'] - j['puesto corregido']
    filas.append(j.reset_index())
DEPARTAMENTOS = pd.concat(filas, ignore_index=True)
for a in ANIOS:
    d = DEPARTAMENTOS[DEPARTAMENTOS.año == a]
    print(a, '| correlación de rangos script vs corregido:', round(d['puesto script'].corr(d['puesto corregido'], method='spearman'), 3),
          '| departamentos que se mueven 3 puestos o más:', int((d['cambio de puesto'].abs() >= 3).sum()))
display(DEPARTAMENTOS[DEPARTAMENTOS.año == 2025].sort_values('puesto corregido'))

fig, axs = plt.subplots(1, 2, figsize=(12, 7), sharex=True)
for ax, a in zip(axs, ANIOS):
    d = DEPARTAMENTOS[DEPARTAMENTOS.año == a].sort_values('corregido')
    y = np.arange(len(d))
    ax.hlines(y, d.script, d.corregido, color=C_GRID, lw=2)
    ax.scatter(d.script, y, s=36, color=C_ORIG, label='Script original', zorder=3, edgecolor='white', linewidth=1)
    ax.scatter(d.corregido, y, s=36, color=C_CORR, label='Corregido', zorder=3, edgecolor='white', linewidth=1)
    ax.set_yticks(y, d.departamento, fontsize=8)
    ax.set_title(f'{a}')
    ax.set_xlabel('ICPA departamental (0–100)')
    ax.grid(axis='y', visible=False)
axs[0].legend(frameon=False, loc='lower right')
fig.suptitle('ICPA por departamento: script original y cálculo corregido (ordenados por el corregido)', color=C_TXT)
fig.tight_layout()
fig.savefig(OUT / 'departamentos.png', dpi=150)
plt.show()

# ### Productores: ¿quién sube y quién baja?

filas = []
for a in ANIOS:
    o = pd.read_csv(DIR_ORIG / f'base_icpa_homologada_{a}.csv', usecols=['id_ua', 'ICPA_igual_7D'], low_memory=False)
    b = FINAL[a].copy()
    b['id_ua'] = (str(a) + '_' + b.ccdd + '_' + b.CCPP + '_' + b.CCDI + '_' + b.NSEGM.astype(str).str.zfill(5)
                  + '_' + b.ID_PROD.astype(str).str.zfill(4) + '_' + b.UA.astype(str).str.zfill(4))
    j = b[['id_ua', 'ICPA', 'factor']].merge(o, on='id_ua', how='left')
    m = j.ICPA.notna() & j.ICPA_igual_7D.notna()
    qo = pd.qcut(j.loc[m, 'ICPA_igual_7D'], 5, labels=False)
    qc = pd.qcut(j.loc[m, 'ICPA'], 5, labels=False)
    filas.append({'año': a, 'productores emparejados': int(m.sum()), '% de los productores con ICPA corregido': 100 * m.sum() / j.ICPA.notna().sum(),
                  'correlación ICPA script vs corregido': j.loc[m, 'ICPA'].corr(j.loc[m, 'ICPA_igual_7D']),
                  'correlación de rangos': j.loc[m, 'ICPA'].corr(j.loc[m, 'ICPA_igual_7D'], method='spearman'),
                  '% que sigue en el mismo quintil': 100 * (qo == qc).mean(),
                  '% que se mueve 2 quintiles o más': 100 * ((qo - qc).abs() >= 2).mean()})
PRODUCTORES = pd.DataFrame(filas)
display(PRODUCTORES)

# ## Exportar resultados

with pd.ExcelWriter(OUT / 'ICPA_rehecho_por_etapas.xlsx', engine='openpyxl') as xl:
    T_UNIVERSO.to_excel(xl, sheet_name='E2_universo')
    pd.DataFrame(asig).to_excel(xl, sheet_name='E3_asignacion', index=False)
    RESUMEN_COMPOSICION.to_excel(xl, sheet_name='E3_composicion_resumen', index=False)
    pd.concat([t.assign(subíndice=k) for k, t in TABLAS_COMPOSICION.items()])[['subíndice'] + list(TABLAS_COMPOSICION['PROD'].columns)].to_excel(xl, sheet_name='E3_composicion_detalle', index=False)
    CATALOGO_VARIABLES.to_excel(xl, sheet_name='E3_catalogo_variables', index=False)
    EMPAREJAMIENTO.to_excel(xl, sheet_name='E4_emparejamiento', index=False)
    REGISTRO.to_excel(xl, sheet_name='E5_registro_cambios', index=False)
    CHEQUEO_SI_NO.astype(str).to_excel(xl, sheet_name='E5_chequeo_si_no', index=False)
    pd.DataFrame([{'variable': k} | {kk: vv for kk, vv in v.items() if kk in ('p01', 'p99', 'lo', 'hi')} for k, v in ESC_FINAL.lim.items()]).to_excel(xl, sheet_name='E6_limites_2024', index=False)
    pd.Series(ESC_FINAL.ref, name='mediana_kg_ha_2024').rename_axis('P204_COD').to_excel(xl, sheet_name='E6_rend_referencia')
    CONSISTENCIA.to_excel(xl, sheet_name='E7_consistencia')
    ENTRE_ANIOS.to_excel(xl, sheet_name='E7_entre_anios', index=False)
    EXTERNO.to_excel(xl, sheet_name='E7_contraste_INEI')
    DESCRIPTIVOS.to_excel(xl, sheet_name='E8_descriptivos', index=False)
    C.to_excel(xl, sheet_name='E8_correlaciones')
    CONFIABILIDAD.to_excel(xl, sheet_name='E8_confiabilidad', index=False)
    SENSIBILIDAD.to_excel(xl, sheet_name='E9_sensibilidad', index=False)
    INFERENCIA.to_excel(xl, sheet_name='E10_inferencia', index=False)
    CAMBIO.to_excel(xl, sheet_name='E10_cambio_2025_2024', index=False)
    tabla.to_excel(xl, sheet_name='C_puente_nacional', index=False)
    PUENTE.to_excel(xl, sheet_name='C_puente_subindices', index=False)
    SCRIPT_VS_CORREGIDO.to_excel(xl, sheet_name='C_script_vs_corregido', index=False)
    DEPARTAMENTOS.to_excel(xl, sheet_name='C_departamentos', index=False)
    PRODUCTORES.to_excel(xl, sheet_name='C_productores', index=False)
for a in ANIOS:
    cols = LLAVE + ['ccdd', 'departamento', 'factor', 'ICPA', 'n_subindices'] + [f'ICPA_{s}' for s in SUBS] + INDICADORES
    FINAL[a][cols].to_csv(OUT / f'base_icpa_corregida_{a}.csv', index=False, encoding='utf-8-sig')
print('Resultados en', OUT)
