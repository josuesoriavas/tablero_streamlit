"""Redacción técnica de las fichas de indicadores del ICRA (frases nominales, sin oraciones explicativas).

generar_documentos.py toma de aquí la definición, el tratamiento de cada pregunta de la ENA, las etiquetas
de las fórmulas y las observaciones; el resto sale de datos/icpa_catalogo.json.
"""
import re

# Definición de cada indicador
DEFINICION = {
    'Rendimiento': 'Producción agrícola en kilogramos por hectárea cosechada, normalizada en escala 0–100.',
    'Valor vendido por hectárea': 'Valor de la producción agrícola destinada a la venta (soles) por hectárea cosechada, normalizado en escala 0–100.',
    'Intensidad de uso de la tierra': 'Cociente entre la superficie cosechada y la superficie total trabajada por el productor, normalizado en escala 0–100.',
    'Insumos modernos': 'Promedio de seis componentes de uso de insumos: abono, fertilizantes, plaguicidas, fuente de la semilla y semilla certificada en la siembra actual y en el cultivo cosechado.',
    'Modalidad de acceso a maquinaria': 'Puntaje según la modalidad de tenencia de la maquinaria o equipo utilizado (propia, de la organización, alquilada o prestada), promediado entre máquinas.',
    'Valor vendido sobre costo': 'Cociente entre el valor de las ventas agropecuarias y el costo total de la actividad agropecuaria, normalizado en escala 0–100.',
    'Diversificación': 'Número de tipos de cultivo (máximo 3) y de especies pecuarias del productor, normalizado en escala 0–100.',
    'Proporción vendida': 'Proporción de la producción agrícola destinada a la venta.',
    'Vendió producción agrícola': 'Porcentaje de cultivos cosechados con venta de al menos parte de la producción.',
    'Vendió producción pecuaria': 'Porcentaje de especies criadas con venta de al menos un animal, en pie o beneficiado.',
    'Lugar de venta': 'Puntaje según el lugar de venta de la producción agrícola (dentro o fuera de la chacra), promediado entre cultivos.',
    'Comprador agrícola': 'Puntaje según el tipo de comprador de la producción agrícola, promediado entre cultivos.',
    'Destino de la venta agrícola': 'Puntaje según el mercado de destino de la producción agrícola vendida, promediado entre cultivos.',
    'Comprador pecuario': 'Puntaje según el tipo de comprador de los animales vendidos, promediado entre especies.',
    'Recibió capacitación': 'Porcentaje de productores con capacitación agropecuaria (mínimo 4 horas) en los últimos 3 años.',
    'Recibió asistencia técnica': 'Porcentaje de productores con asistencia técnica en los últimos 3 años.',
    'Conoce las Escuelas de Campo': 'Porcentaje de productores con conocimiento de las Escuelas de Campo de Agricultores (ECA).',
    'Uso de información agropecuaria': 'Proporción de 11 tipos de información agropecuaria (precios, demanda, clima, técnicas de cultivo, entre otros) utilizados en los últimos 12 meses.',
    'Acceso a información por medios modernos': 'Porcentaje de productores con acceso a información agropecuaria por teléfono, internet o talleres.',
    'Riego tecnificado': 'Porcentaje de parcelas con sistema de riego tecnificado (goteo, aspersión, microaspersión, exudación, multicompuertas o mangas).',
    'Fuente de la semilla': 'Puntaje según la procedencia de la semilla utilizada en la siembra, promediado entre cultivos.',
    'Semilla certificada (siembra actual)': 'Porcentaje de parcelas sembradas con semilla certificada.',
    'Semilla certificada (cultivo cosechado)': 'Porcentaje de cultivos cosechados provenientes de semilla certificada.',
    'Riego': 'Porcentaje de parcelas bajo riego.',
    'Manejo de pastos': 'Proporción de 7 prácticas de manejo de pastos (rotación de canchas, clausura de praderas, siembra de forraje, entre otras) aplicadas por el productor.',
    'Residuos de cultivos': 'Puntaje según el destino de los residuos de cultivos (alimento animal, abono, permanencia en el campo o quema).',
    'Residuos pecuarios': 'Puntaje según el destino del estiércol y los residuos pecuarios (abono, combustible, entierro o quema).',
    'Certificación de calidad': 'Porcentaje de productores con productos que cuentan con certificación de calidad otorgada por una institución.',
    'Control biológico y manejo integrado de plagas': 'Proporción de dos prácticas fitosanitarias aplicadas: control biológico y manejo integrado de plagas.',
    'Buenas prácticas agrícolas': 'Proporción de ítems marcados entre 45 sobre uso de abonos, fertilizantes y plaguicidas, equipo de protección, manejo de envases y control de plagas.',
    'Solicitó crédito': 'Porcentaje de productores con solicitud de crédito en los últimos 12 meses.',
    'Seguro agropecuario': 'Porcentaje de productores beneficiarios de un seguro agropecuario en los últimos 12 meses.',
    'Cuenta de ahorro': 'Porcentaje de productores con cuenta de ahorro en los últimos 12 meses.',
    'Ahorro en institución formal': 'Puntaje según la institución de la cuenta de ahorro (banco, caja, cooperativa u otra).',
    'Pertenece a una organización': 'Porcentaje de productores miembros de una asociación, cooperativa o comité de productores agropecuarios.',
    'Título de propiedad': 'Puntaje según la situación legal de la parcela (título inscrito, título no inscrito, en trámite o sin título), promediado entre parcelas.',
    'Usuario de agua organizado': 'Puntaje según la condición de usuario de agua o de miembro de una comisión o comité de usuarios.',
    'Experiencia como productor': 'Años de dedicación independiente a la actividad agropecuaria, normalizados en escala 0–100.',
    'Producción no afectada': 'Porcentaje de cultivos cosechados sin afectación de la producción.',
    'Motivo de no siembra': 'Puntaje según la razón principal de la superficie agrícola sin cultivo por más de un año, promediado entre parcelas.',
    'Usa información agroclimática': 'Porcentaje de productores usuarios de información agroclimática (temperatura, lluvias, velocidad del viento) en los últimos 12 meses.',
    'Mortalidad animal evitable': 'Porcentaje de especies criadas sin muerte de animales por causas evitables (falta de pastos, forraje o agua, enfermedades, heladas, sequía o falta de cobertizos).',
    'Alimentación animal': 'Proporción de 6 prácticas de alimentación animal aplicadas (alimento y agua según la edad, suplementos, conservación de forraje, alimento balanceado, entre otras).',
    'Sin minas cercanas': 'Porcentaje de productores sin minas en explotación cerca de sus cultivos o animales.',
    'Informado sobre contaminación de alimentos': 'Porcentaje de productores informados por una entidad del Estado sobre la contaminación de los alimentos.',
    'Conoce los límites máximos de contaminantes': 'Porcentaje de productores con conocimiento de los límites máximos permisibles de contaminantes en los alimentos.',
    'Almacenamiento de alimentos': 'Puntaje según el lugar de almacenamiento de los alimentos producidos.',
    'Sabe que los alimentos deben identificarse': 'Porcentaje de productores con conocimiento de la obligación de identificar los alimentos de consumo humano.',
    'Equipo de protección al aplicar plaguicidas': 'Puntaje según el equipo de protección utilizado en la aplicación de plaguicidas.',
    'Manejo de envases de plaguicidas': 'Puntaje según el destino de los envases vacíos de plaguicidas.',
    'Sanidad animal': 'Proporción de 10 prácticas de sanidad animal aplicadas (limpieza de instalaciones, aislamiento de animales enfermos, vacunación, entre otras).',
    'Ordeño y esquila': 'Proporción de dos prácticas pecuarias aplicadas: buenas prácticas de ordeño y de esquila.',
    'Uso responsable de vacunas y medicamentos': 'Proporción de dos prácticas aplicadas: vacunación y aplicación de medicamentos veterinarios.',
    'Quién recomienda vacunas y medicamentos': 'Puntaje según la persona o entidad que recomienda la vacuna o el medicamento veterinario.',
    'Dónde compra vacunas y medicamentos': 'Puntaje según el lugar de adquisición de vacunas y medicamentos veterinarios.',
}

# Tratamiento de cada pregunta de la ENA
TRATAMIENTO = {
    'El script suma este número en vez de la producción; se suman los cultivos': 'Suma entre cultivos, en lugar de la producción (script original)',
    'Se suman los cultivos; divide lo anterior': 'Suma entre cultivos; denominador',
    'Se suman los cultivos': 'Suma entre cultivos',
    'Se suman los cultivos; divide el valor': 'Suma entre cultivos; denominador',
    'Divide la superficie cosechada': 'Denominador',
    'Sí = 100 · No = 0; se promedian los cultivos': 'Sí = 100; No = 0. Promedio entre cultivos',
    'Vale el mayor puntaje marcado; se promedian los cultivos': 'Máximo puntaje marcado. Promedio entre cultivos',
    'Certificada = 100; se promedian las parcelas': 'Certificada = 100. Promedio entre parcelas',
    'Certificada = 100; se promedian los cultivos': 'Certificada = 100. Promedio entre cultivos',
    'Cada respuesta tiene su puntaje': 'Puntaje según respuesta',
    'Se promedian las especies (error del script)': 'Promedio entre especies (script original)',
    'Divide la venta total': 'Denominador',
    'Cada tipo distinto suma 1 (máximo 3)': 'Conteo de tipos distintos (máximo 3)',
    'Cada especie suma 1, incluida la respuesta «ninguno»': 'Conteo de especies, con «ninguno» incluido',
    'El script suma las dos partes como dos números y no las pasa a kilos': 'Suma de parte entera y parte decimal, sin conversión a kilos (script original)',
    'El script divide entre la suma de equivalencias': 'Denominador: suma de equivalencias (script original)',
    'Mayor que cero = vendió': 'Valor mayor que cero = venta',
    'Marcar alguna opción = vendió': 'Alguna opción marcada = venta',
    'Cada opción tiene su puntaje; vale el mayor que marcó': 'Máximo puntaje marcado',
    'Sí = 100 · No = 0': 'Sí = 100; No = 0',
    'Sí = 100 · No = 0 en cada una': 'Sí = 100; No = 0, por ítem',
    'Vale 100 si marcó teléfono, internet o talleres en algún tipo de información': 'Teléfono, internet o talleres en algún tipo de información = 100',
    'Tecnificado = 100; gravedad, otro o sin dato = 0; se promedian las parcelas': 'Tecnificado = 100; gravedad, otro o sin dato = 0. Promedio entre parcelas',
    'Certificada = 100 · No certificada = 0; se promedian las parcelas': 'Certificada = 100; no certificada = 0. Promedio entre parcelas',
    'Certificada = 100 · No certificada = 0; se promedian los cultivos': 'Certificada = 100; no certificada = 0. Promedio entre cultivos',
    'Bajo riego = 100 · En secano = 0; se promedian las parcelas': 'Bajo riego = 100; secano = 0. Promedio entre parcelas',
    'Sí = 100: el script lo cuenta como buena práctica': 'Sí = 100 (buena práctica, según script original)',
    'Cada opción cuenta como una respuesta aparte: marcada = 100, también «ninguno»': 'Cada opción como ítem: marcada = 100, con «ninguno» incluido',
    'Cada opción cuenta como una respuesta aparte: marcada = 100, también quemarlos o arrojarlos': 'Cada opción como ítem: marcada = 100, con quema y arrojo incluidos',
    'Cada opción cuenta como una respuesta aparte: marcada = 100': 'Cada opción como ítem: marcada = 100',
    'Se usa el número de años': 'Número de años',
    'No = 100 · Sí = 0; se promedian los cultivos': 'No = 100; Sí = 0. Promedio entre cultivos',
    'Si marcó alguna causa evitable (0 pts), la especie vale 0; si no, 100. Se promedian las especies': 'Alguna causa evitable = 0; otro caso = 100. Promedio entre especies',
    'El script lo lee como Sí/No: 1 año = 100; 0 o 2 años = 0; 3 años o más = sin dato': 'Lectura como Sí/No (script original): 1 año = 100; 0 o 2 años = 0; 3 años o más = sin dato',
    'No = 100 · Sí = 0': 'No = 100; Sí = 0',
}

TIPO_RESPUESTA = {
    'Opción múltiple: puede marcar varias': 'Opción múltiple',
    'Sí / No': 'Dicotómica (Sí/No)',
    'Una sola respuesta': 'Opción única',
    'Una sola respuesta: certificada / no certificada': 'Opción única (certificada / no certificada)',
    'Una sola respuesta: bajo riego / en secano': 'Opción única (bajo riego / secano)',
    'Una especie por fila (vacunos, ovinos, cuyes, aves, etc.)': 'Registro por especie',
    'Número (parte entera y parte decimal, en la unidad declarada)': 'Numérica (parte entera y decimal, unidad declarada)',
    'Número (soles y cantidad)': 'Numérica (soles y cantidad)',
}

UNIDAD_REGISTRO = {
    'Una vez por productor': 'Productor',
    'Por cada cultivo cosechado': 'Cultivo cosechado',
    'Por cada parcela': 'Parcela',
    'Una vez por productor que cría animales': 'Productor con crianza',
    'Por cada especie que cría': 'Especie criada',
    'Por cada cultivo': 'Cultivo',
    'Por cada máquina o equipo': 'Máquina o equipo',
    'Por cada tipo de información que usó': 'Tipo de información utilizada',
}

ETIQUETA_PASO = {
    'Valor del departamento': 'Agregación departamental',
    'Escala de 0 a 100': 'Normalización',
    'Si tiene varios cultivos': 'Agregación por cultivo',
    'Si tiene varias máquinas': 'Agregación por máquina',
    'Si tiene varias parcelas': 'Agregación por parcela',
    'Si tiene varios especies': 'Agregación por especie',
    'Rendimiento según el script': 'Rendimiento (script original)',
    'Puntaje de cada insumo': 'Puntaje por insumo',
    'Puntaje de cada especie': 'Puntaje por especie',
    'Años como productor': 'Años de experiencia',
}

# Reescritura de fórmulas en notación técnica
FORMULAS = [
    ('Puntaje = 100 si responde Sí; 0 si responde No', 'Puntaje = 100 si Sí; 0 si No'),
    ('Puntaje = 0 si responde Sí; 100 si responde No', 'Puntaje = 0 si Sí; 100 si No'),
    ('Puntaje = el mayor puntaje entre las opciones que marcó', 'Puntaje = máx (puntajes de las opciones marcadas)'),
    ('Puntaje = el puntaje de la respuesta que dio', 'Puntaje = puntaje asignado a la respuesta'),
    ('Puntaje = 100 si accedió por teléfono, internet o talleres; 0 si no', 'Puntaje = 100 si acceso por teléfono, internet o talleres; 0 en otro caso'),
    ('Puntaje = 0 si marcó alguna causa evitable; 100 si no', 'Puntaje = 0 si alguna causa evitable; 100 en otro caso'),
    ('preguntas en que responde Sí', 'ítems con respuesta Sí'),
    ('preguntas que respondió', 'ítems con respuesta'),
    ('prácticas que realiza', 'prácticas realizadas'),
    ('parcelas que respondieron', 'parcelas con respuesta'),
    ('cultivos que respondieron', 'cultivos con respuesta'),
    ('cultivos en que lo usó', 'cultivos con uso del insumo'),
    ('superficie total que trabaja', 'superficie total trabajada'),
    ('A = años que se dedica a la actividad agropecuaria', 'A = años de dedicación a la actividad agropecuaria'),
]


def formula_tecnica(f):
    for a, b in FORMULAS:
        f = f.replace(a, b)
    return re.sub(r'promedio de los puntajes de sus (\w+?)s\b', r'promedio de los puntajes por \1', f)


# Observaciones: nota de cada paso del cálculo → frase técnica (None = no va en la ficha)
def observacion(nota):
    n = nota or ''
    reglas = [
        ('Error del script: suma la equivalencia de la unidad', 'Suma de la equivalencia en kilos de la unidad de medida en lugar de la cantidad producida, con agregación de todos los cultivos (script original); valor poco sensible al volumen producido.'),
        ('Puede pasar de 1', 'Cociente mayor que 1 ante más de una campaña en la misma superficie.'),
        ('Fuente de la semilla y semilla certificada se calculan', 'Componentes de semilla calculados según los indicadores homónimos de Tecnología.'),
        ('Si falta alguno, se promedian', 'Promedio de los componentes disponibles ante datos faltantes. Doble contabilización de los tres componentes de semilla, incluidos también en Tecnología.'),
        ('Error del script: la venta pecuaria', 'Venta pecuaria calculada como promedio entre especies y no como suma (script original).'),
        ('Error del script: cuenta tipos de cultivo', 'Conteo de tipos de cultivo y no de cultivos; respuesta «ninguno» contabilizada como especie (script original).'),
        ('Error del script: suma la parte decimal', 'Suma de la parte entera y la parte decimal como dos números, sin conversión a kilos, y división entre la equivalencia de la unidad de medida (script original). Valor acotado a 100.'),
        ('Cuenta como venta tener valor', 'Criterio de venta: valor o cantidad vendida mayor que cero, o registro del lugar, comprador o destino de la venta. Puntaje proporcional al número de cultivos con venta.'),
        ('Cuenta como venta un valor', 'Criterio de venta: valor vendido mayor que cero o registro del comprador.'),
        ('Solo responde quien tiene cuenta', 'Pregunta aplicada solo a productores con cuenta de ahorro; puntaje cercano a 100 en la mayoría de casos.'),
        ('Son 11 preguntas', 'Información agroclimática incluida, también indicador propio de Resiliencia.'),
        ('Se mira el medio', 'Suficiencia de un solo tipo de información con acceso por medio moderno; talleres considerados medio moderno (script original).'),
        ('Tecnificado: exudación', 'Parcelas en secano o sin dato con puntaje 0. Conteo de parcelas, no de hectáreas.'),
        ('Cuenta parcelas, no hectáreas', 'Conteo de parcelas, no de hectáreas.'),
        ('Cuenta cultivos, no hectáreas', 'Conteo de cultivos, no de hectáreas.'),
        ('Son dos preguntas que ya están dentro de Sanidad animal', 'Preguntas incluidas también en Sanidad animal.'),
        ('Son hasta 45 respuestas', 'Tratamiento uniforme de ítems Sí/No y de opciones múltiples (script original): uso de plaguicida químico, «ninguno» en equipo de protección y quema de envases contabilizados como buena práctica.'),
        ('Si no respondió las causas', 'Sin respuesta sobre causas: 100 con «otra causa» marcada; 0 en otro caso.'),
        ('Son 6 preguntas. Error del script', 'Sexta pregunta (años de uso de alimento balanceado) leída como Sí/No (script original).'),
    ]
    for clave, texto in reglas:
        if clave in n:
            return texto
    return None


def normalizacion(nota):
    m = re.search(r'mín = ([^ ]+) y máx = ([^:]+):', nota or '')
    if not m:
        return None
    return (f'Mínimo–máximo: mín = {m.group(1)}; máx = {m.group(2).strip()} (percentiles 1 y 99 de 2024, sin ponderar). '
            'Valores fuera del rango acotados a 0 y 100.')


def tipo_indicador(t):
    t = t or ''
    if t.startswith('Promedio de'):
        n = re.search(r'\d+', t).group()
        return f'Compuesto (promedio de {n} {"componentes" if "indicadores" in t else "ítems"})'
    if t.startswith('Cálculo con'):
        return f'Compuesto ({re.search(r"[0-9]+", t).group()} variables)'
    if t.startswith('Opción múltiple'):
        return f'Simple, con escala de puntajes ({re.search(r"[0-9]+", t).group()} opciones)'
    if 'puntaje por respuesta' in t:
        return 'Simple, con escala de puntajes'
    return 'Simple'


def unidad_medida(pasos):
    fs = ' '.join(p.get('f') or '' for p in pasos)
    ts = [p.get('t') for p in pasos]
    if 'Escala de 0 a 100' in ts:
        return 'Puntaje normalizado (0–100)'
    if re.search(r'(100 si (responde|accedió))|(0 si responde Sí)', fs):
        return 'Porcentaje de productores (%)'
    if 'mayor puntaje' in fs or 'puntaje de la respuesta' in fs:
        return 'Puntaje (0–100)'
    return 'Porcentaje (0–100)'


def universo(bloques, indicador):
    if indicador == 'Motivo de no siembra':
        return 'Productores con superficie agrícola sin cultivo por más de un año'
    if indicador == 'Ahorro en institución formal':
        return 'Productores con cuenta de ahorro'
    niveles = {b.get('nivel') for b in bloques}
    if niveles <= {'Una vez por productor que cría animales', 'Por cada especie que cría'}:
        return 'Productores con crianza de animales'
    if niveles <= {'Por cada cultivo cosechado', 'Por cada cultivo'}:
        return 'Productores con cultivos'
    if niveles <= {'Por cada parcela'}:
        return 'Productores con parcelas'
    return 'Productores agropecuarios'


def tipo_respuesta(t):
    t = t or ''
    if t in TIPO_RESPUESTA:
        return TIPO_RESPUESTA[t]
    m = re.match(r'(\d+) preguntas de Sí / No', t)
    if m:
        return f'{m.group(1)} ítems dicotómicos (Sí/No)'
    if t.startswith('Número'):
        return 'Numérica' + t[len('Número'):]
    return t


# Nombre corto y entendible de cada indicador, para el tablero y los títulos de las fichas.
NOMBRE = {
    'Rendimiento': 'Rendimiento por hectárea',
    'Valor vendido por hectárea': 'Ventas agrícolas por hectárea',
    'Intensidad de uso de la tierra': 'Tierra cosechada sobre tierra total',
    'Insumos modernos': 'Uso de insumos modernos',
    'Modalidad de acceso a maquinaria': 'Acceso a maquinaria',
    'Valor vendido sobre costo': 'Ventas por cada sol de costo',
    'Diversificación': 'Variedad de cultivos y crianzas',
    'Proporción vendida': 'Parte de la cosecha que se vende',
    'Vendió producción agrícola': 'Cultivos con venta',
    'Vendió producción pecuaria': 'Crianzas con venta',
    'Lugar de venta': 'Venta fuera de la chacra',
    'Comprador agrícola': 'Tipo de comprador agrícola',
    'Destino de la venta agrícola': 'Mercado de destino agrícola',
    'Comprador pecuario': 'Tipo de comprador pecuario',
    'Recibió capacitación': 'Productores capacitados',
    'Recibió asistencia técnica': 'Productores con asistencia técnica',
    'Conoce las Escuelas de Campo': 'Conoce las Escuelas de Campo',
    'Uso de información agropecuaria': 'Uso de información agropecuaria',
    'Acceso a información por medios modernos': 'Información por teléfono, internet o talleres',
    'Riego tecnificado': 'Parcelas con riego tecnificado',
    'Fuente de la semilla': 'Origen de la semilla',
    'Semilla certificada (siembra actual)': 'Siembras con semilla certificada',
    'Semilla certificada (cultivo cosechado)': 'Cosechas con semilla certificada',
    'Riego': 'Parcelas con riego',
    'Manejo de pastos': 'Buenas prácticas en pastos',
    'Residuos de cultivos': 'Aprovechamiento de restos de cultivos',
    'Residuos pecuarios': 'Aprovechamiento del estiércol',
    'Certificación de calidad': 'Productos con certificación de calidad',
    'Control biológico y manejo integrado de plagas': 'Control biológico de plagas',
    'Buenas prácticas agrícolas': 'Buenas prácticas agrícolas',
    'Solicitó crédito': 'Solicitó crédito',
    'Seguro agropecuario': 'Tiene seguro agropecuario',
    'Cuenta de ahorro': 'Tiene cuenta de ahorro',
    'Ahorro en institución formal': 'Ahorro en banco, caja o cooperativa',
    'Pertenece a una organización': 'Asociado a una organización',
    'Título de propiedad': 'Parcelas con título de propiedad',
    'Usuario de agua organizado': 'Registrado como usuario de agua',
    'Experiencia como productor': 'Años de experiencia',
    'Producción no afectada': 'Cosechas sin daños',
    'Motivo de no siembra': 'Motivo de tierras sin cultivar',
    'Usa información agroclimática': 'Usa información del clima',
    'Mortalidad animal evitable': 'Crianzas sin muertes evitables',
    'Alimentación animal': 'Buena alimentación animal',
    'Sin minas cercanas': 'Sin minas cerca de la chacra',
    'Informado sobre contaminación de alimentos': 'Informado sobre contaminación de alimentos',
    'Conoce los límites máximos de contaminantes': 'Conoce los límites de contaminantes',
    'Almacenamiento de alimentos': 'Buen almacenamiento de la cosecha',
    'Sabe que los alimentos deben identificarse': 'Sabe que los alimentos se rotulan',
    'Equipo de protección al aplicar plaguicidas': 'Protección al aplicar plaguicidas',
    'Manejo de envases de plaguicidas': 'Manejo de envases de plaguicidas',
    'Sanidad animal': 'Prácticas de sanidad animal',
    'Ordeño y esquila': 'Buen ordeño y esquila',
    'Uso responsable de vacunas y medicamentos': 'Aplica vacunas y medicamentos',
    'Quién recomienda vacunas y medicamentos': 'Vacunas indicadas por un profesional',
    'Dónde compra vacunas y medicamentos': 'Compra vacunas en lugar autorizado',
}


def nombre(ind):
    return NOMBRE.get(ind, ind)
