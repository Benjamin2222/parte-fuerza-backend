# -*- coding: utf-8 -*-
"""Genera la Orden del Día a partir del Excel ROL GUARDIAS SLC, copiando el
formato EXACTO de la plantilla ORDEN N.° 112 (ORDEN DEL DÍA ... PELDEHUE).

Reglas (confirmadas por el usuario):
  - CENTINELAS = los 6 guardias (marcados con 1) del DIA de la orden (D)
  - EMERGENCIA = los 6 guardias (marcados con 1) del dia siguiente (D+1)
  - La orden se genera para el dia siguiente (hoy = 12 -> orden 13)
  - Lunes a Miercoles  -> orden de 1 dia, SOLO Peldehue (centinelas + emergencia)
  - Jueves             -> orden multi-dia: Viernes + Sabado + Domingo + Lunes,
                          e incluye Batuco (los 16 marcados BATUCO en el Excel)
  - Viernes/Sabado/Domingo -> no se genera

Uso:
  python generar_orden.py [DD-MM-YYYY]   # fecha de HOY (default: fecha actual)
"""
import os
import sys
import shutil
import random
import datetime
import copy
import json
import rol_store as store
from doc_utils import nombre_versionado
from docx import Document
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

DIR_BASE = os.path.dirname(os.path.abspath(__file__))
EXCEL = store.ruta_excel()


def resolver_ruta(*nombres):
    """Busca un archivo en la estructura del Mac (DOCUMENTOS/) o en la raíz
    (pendrive/WinPortable). Devuelve la primera ruta que existe."""
    candidatas = [
        os.path.join(DIR_BASE, 'DOCUMENTOS', *nombres),
        os.path.join(DIR_BASE, *nombres),
    ]
    for r in candidatas:
        if os.path.exists(r):
            return r
    return candidatas[0]


PLANTILLA = resolver_ruta('plantilla_orig.docx')
PLANTILLA_DIA = resolver_ruta('plantilla_dia.docx')
PLANTILLA_DIA_SANCION = resolver_ruta('plantilla_dia_sancion.docx')
CAPITULO3 = resolver_ruta('Capítulo III.docx')


FERIADOS_2026 = {
    datetime.date(2026, 1, 1),    # Año Nuevo (jueves)
    datetime.date(2026, 5, 21),   # Glorias Navales (jueves)
    datetime.date(2026, 6, 29),   # San Pedro y San Pablo (lunes)
    datetime.date(2026, 7, 16),   # Virgen del Carmen (jueves)
    datetime.date(2026, 10, 12),  # Encuentro de Dos Mundos (lunes)
    datetime.date(2026, 12, 8),   # Inmaculada Concepción (martes)
    datetime.date(2026, 12, 31),  # Feriado bancario (jueves)
}


def sobre_numero_orden(fecha):
    """Número correlativo nuevo: cuenta lunes a jueves desde el 1 de enero.

    Si el 1 de enero cae en fin de semana, el conteo arranca el primer lunes
    del mes; se excluyen los feriados nacionales de Chile 2026 (y solo
    cuentan lunes a jueves).
    """
    if fecha.year != 2026:
        return fecha.timetuple().tm_yday   # fallback otros años
    inicio = datetime.date(fecha.year, 1, 1)
    if inicio.weekday() >= 5:    # enero empezó en fin de semana → arranca el primer lunes
        f = inicio
        while f.weekday() != 0:
            f += datetime.timedelta(days=1)
        inicio = f
    contador = 0
    f = inicio
    while f <= fecha:
        if f.weekday() <= 3 and f not in FERIADOS_2026:
            contador += 1
        f += datetime.timedelta(days=1)
    return contador


def siguiente_numero(fecha):
    """Número de la próxima orden = último número CREADO + 1.

    El correlativo avanza cada vez que se genera una orden, aunque se elija
    una fecha ya generada. Se toma el N.° del archivo más reciente (por
    fecha de modificación) de todas las carpetas de ORDENES_DEL_DIA, de modo
    que no retroceda por documentos históricos con numeración distinta.
    """
    import re
    por_fecha = sobre_numero_orden(fecha)
    ultimo = 0
    ultima_fecha = 0
    base = os.path.join(DIR_BASE, 'ORDENES_DEL_DIA')
    if os.path.isdir(base):
        for carpeta, _, archivos in os.walk(base):
            for nombre in archivos:
                m = re.search(r'N°(\d+)', nombre)
                if not m:
                    continue
                try:
                    ts = os.path.getmtime(os.path.join(carpeta, nombre))
                except OSError:
                    continue
                if ts > ultima_fecha:
                    ultima_fecha = ts
                    ultimo = int(m.group(1))
    return max(por_fecha, ultimo + 1)


def carpeta_ordenes(mes, año):
    carpeta = os.path.join(DIR_BASE, 'ORDENES_DEL_DIA', f'ORDENES DEL DIA {mes} {año}')
    os.makedirs(carpeta, exist_ok=True)
    return carpeta
NUM_ORDEN = 112  # correlativo configurable

DIAS = ['LUNES', 'MARTES', 'MIÉRCOLES', 'JUEVES', 'VIERNES', 'SÁBADO', 'DOMINGO']
MESES_NOMBRE = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO',
                'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE']
MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO',
         'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE']
MESES_ABREV = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN',
               'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC']


def oficial_de_semana():
    """Devuelve (grado, nombre) del OF. DE SEMANA de la Orden del Día."""
    ruta = os.path.join(DIR_BASE, 'DATOS', 'oficial_semana.json')
    try:
        with open(ruta, encoding='utf-8') as f:
            d = json.load(f)
        return (str(d.get('grado') or 'TTE.').strip(),
                str(d.get('nombre') or '').strip())
    except Exception:
        return ('TTE.', '')


def set_oficial_semana(tabla):
    """Pone el grado y nombre del OF. DE SEMANA en la tabla de servicio."""
    grado, nombre = oficial_de_semana()
    if not nombre:
        return False
    for fila in tabla.rows:
        celdas = fila.cells
        if len(celdas) < 4 or 'OF. DE SEMANA' not in celdas[1].text.upper():
            continue
        for idx, valor in ((2, grado), (3, nombre)):
            celda = celdas[idx]
            if celda.paragraphs and celda.paragraphs[0].runs:
                celda.paragraphs[0].runs[0].text = valor
                for r in celda.paragraphs[0].runs[1:]:
                    r.text = ''
            else:
                celda.text = valor
        return True
    return False


MESES_FEL = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio',
             'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre']


def _fecha_felicitacion(iso):
    """Devuelve la fecha en español, o 'la fecha indicada' si viene vacía."""
    txt = str(iso or '').strip()
    if not txt:
        return 'la fecha indicada'
    for fmt in ('%Y-%m-%d', '%d-%m-%Y', '%d/%m/%Y'):
        try:
            d = datetime.datetime.strptime(txt, fmt).date()
            return f'{d.day} de {MESES_FEL[d.month - 1]} del {d.year}'
        except ValueError:
            continue
    return txt


def felicitacion_config():
    """Lee DATOS/felicitacion.json y devuelve los items a felicitar."""
    ruta = os.path.join(DIR_BASE, 'DATOS', 'felicitacion.json')
    try:
        with open(ruta, encoding='utf-8') as f:
            d = json.load(f)
    except Exception:
        return None
    items = []
    for it in (d.get('items') or []):
        if isinstance(it, dict) and str(it.get('nombre') or '').strip():
            items.append({
                'nombre': str(it.get('nombre') or '').strip(),
                'fecha': _fecha_felicitacion(it.get('fecha')),
                'motivo': str(it.get('motivo') or '').strip().rstrip('.'),
            })
    # Compatibilidad con el formato anterior de un solo soldado.
    if not items and str(d.get('nombre') or '').strip():
        items.append({'nombre': str(d['nombre']).strip(),
                      'fecha': 'la fecha indicada', 'motivo': 'su destacada labor'})
    if not items:
        return None
    return {
        'grado': str(d.get('grado') or 'SLC').strip(),
        'items': items,
        'plantilla': str(d.get('plantilla') or '').strip(),
        'comun': str(d.get('comun') or '').strip(),
    }


def insertar_felicitacion(doc, numero=19):
    """Inserta la sección FELICITACION entre REVISTA Y REGLAMENTO.

    Devuelve True si se insertó. El texto se toma de DATOS/felicitacion.json.
    """
    cfg = felicitacion_config()
    if not cfg:
        return False

    rev = None
    reg = None
    for p in doc.paragraphs:
        t = p.text.upper()
        if rev is None and 'REVISTA DE ESPECIE FISCAL' in t:
            rev = p
        elif rev is not None and 'REGLAMENTO DE DISCIPLINA' in t:
            reg = p
            break
    if rev is None or reg is None:
        print('AVISO: no se encontró el lugar para insertar FELICITACIÓN.')
        return False

    NS = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

    def clonar(texto_nuevo, base):
        p = copy.deepcopy(base._p)
        for r in p.findall(f'{NS}r'):
            p.remove(r)
        r = OxmlElement('w:r')
        t = OxmlElement('w:t')
        t.text = texto_nuevo
        t.set(qn('xml:space'), 'preserve')
        r.append(t)
        p.append(r)
        return p

    # Base de estilo: el propio encabezado REVISTA (List) y un párrafo Normal.
    normal = next((p for p in doc.paragraphs
                   if p.text.strip() in ('ALMOHADA', '') and p is not rev), rev)
    parent = reg._p.getparent()
    idx = parent.index(reg._p)

    titular = clonar(f'{numero:02d}.\tFELICITACION', rev)
    parent.insert(idx, titular)
    idx += 1
    base_plantilla = cfg['plantilla']
    for item in cfg['items']:
        if base_plantilla:
            texto = (base_plantilla.replace('{GRADO}', cfg['grado'])
                                   .replace('{NOMBRE}', item['nombre'])
                                   .replace('{FECHA}', item['fecha'])
                                   .replace('{MOTIVO}', item['motivo'] or 'su destacada labor'))
        else:
            texto = f'Felicitase al {cfg["grado"]} {item["nombre"]}, por el destacado desempeño demostrado con motivo de {item["motivo"] or "su destacada labor"}, el día {item["fecha"]}.'
        parent.insert(idx, clonar(texto.replace('de el ', 'del '), normal))
        idx += 1
    if cfg['comun']:
        parent.insert(idx, clonar(cfg['comun'], normal))
        idx += 1
    return True


def columna_fecha(ws, fecha):
    for r in (3, 4):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(r, c).value
            if isinstance(v, datetime.datetime) and v.date() == fecha:
                return c
    return None


def leer_dia(ws, fecha):
    """Devuelve (peldehue, batuco) con los nombres marcados 1 y BATUCO."""
    col = columna_fecha(ws, fecha)
    if col is None:
        return None, None
    peldehue, batuco = [], []
    for r in range(5, ws.max_row + 1):
        v = ws.cell(r, col).value
        nombre = (ws.cell(r, 4).value or '').strip()
        if not nombre:
            continue
        if v in (1, '1'):
            peldehue.append(nombre)
        elif isinstance(v, str) and v.strip().upper() == 'BATUCO':
            batuco.append(nombre)
    return peldehue, batuco


def leer_emergia(ws, fecha):
    """Nombres marcados EMERGENCIA en esa fecha (misma fuente que el rol)."""
    col = columna_fecha(ws, fecha)
    if col is None:
        return []
    salida = []
    for r in range(5, ws.max_row + 1):
        v = ws.cell(r, col).value
        nombre = (ws.cell(r, 4).value or '').strip()
        if not nombre:
            continue
        if isinstance(v, str) and v.strip().upper() in ('EMERGENCIA', 'EMG', 'E'):
            salida.append(nombre)
    return salida


def texto_fecha(fecha):
    return f'{DIAS[fecha.weekday()]} {fecha.day} DE {MESES[fecha.month - 1]} DEL {fecha.year}'


def proximo_numero(carpeta, minimo=NUM_ORDEN):
    """Devuelve el número correlativo siguiente = máximo número de orden en la carpeta + 1."""
    import re
    mayor = minimo - 1
    if os.path.isdir(carpeta):
        for nombre in os.listdir(carpeta):
            m = re.search(r'N°(\d+)', nombre)
            if m:
                mayor = max(mayor, int(m.group(1)))
    return mayor + 1


def actualizar_membrete(doc, fecha):
    """Reemplaza la fecha 'Peldehue, 10AGO2026' del membrete (header de primera
    página) por la fecha de creación de la orden, p. ej. '12AGO2026'."""
    import re
    abrev = f'{fecha.day:02d}{MESES_ABREV[fecha.month - 1]}'
    for section in doc.sections:
        header = section.first_page_header
        if header.is_linked_to_previous:
            continue
        for tabla in header.tables:
            for fila in tabla.rows:
                for celda in fila.cells:
                    for p in celda.paragraphs:
                        if 'Peldehue' not in p.text:
                            continue
                        for r in p.runs:
                            t = r.text or ''
                            if re.match(r'^\d{1,2}[A-Z]{3}$', t.strip()):
                                r.text = abrev
                            elif re.match(r'^\d{4}$', t.strip()):
                                r.text = str(fecha.year)
                        return True
    return False


def leer_numerales():
    """Devuelve la lista de numerales (1)-(40) del Art. 76 del Capítulo III."""
    d = Document(CAPITULO3)
    numerales = []
    for p in d.paragraphs:
        t = p.text.strip()
        if not t:
            continue
        cabeza = t.split(')', 1)[0]
        if cabeza.isdigit() and 1 <= int(cabeza) <= 40 and ')' in t:
            numerales.append(t)
    return numerales


def set_run_text(p, idx, texto):
    if idx < len(p.runs):
        p.runs[idx].text = texto


def reemplazar_en_parrafo(p, texto_actual, texto_nuevo):
    """Reemplaza una cadena que puede estar partida entre varios runs de un párrafo.
    El texto nuevo se inserta una sola vez (en el primer run afectado)."""
    runs = p.runs
    full = ''.join(r.text for r in runs)
    if texto_actual not in full:
        return False
    n_ini = full.index(texto_actual)
    n_fin = n_ini + len(texto_actual)
    pos = 0
    insertado = False
    for r in runs:
        rl = len(r.text)
        if pos + rl <= n_ini or pos >= n_fin:
            pos += rl
            continue
        ini = max(0, n_ini - pos)
        fin = min(rl, n_fin - pos)
        if not insertado:
            r.text = r.text[:ini] + texto_nuevo + r.text[fin:]
            insertado = True
        else:
            r.text = r.text[:ini] + r.text[fin:]
        pos += rl
    return True


def renumerar_secciones(doc):
    """Renumera correlativamente (01., 02., ... ) los títulos de sección
    que empiezan por 'NN.' + tab. El resto (.-, )) se deja igual."""
    import re
    n = 1
    for p in doc.paragraphs:
        if re.match(r'^\s*\d+\.\t', p.text):
            set_numero_seccion(p, n)
            n += 1


def set_numero_seccion(p, n):
    """Reescribe el número inicial de un título de sección ('02.\t...')
    sin alterar runs ni estilos (el '.' y el '\t' se conservan)."""
    import re
    if not p.runs:
        return
    runs = p.runs
    full = ''.join(r.text for r in runs)
    m = re.match(r'^\s*(\d+)', full)
    if not m:
        return
    d_ini = m.start(1)
    d_fin = m.end(1)
    pos = 0
    insertado = False
    for r in runs:
        rl = len(r.text)
        if pos + rl <= d_ini or pos >= d_fin:
            pos += rl
            continue
        ini = max(0, d_ini - pos)
        fin = min(rl, d_fin - pos)
        if not insertado:
            r.text = r.text[:ini] + f'{n:02d}' + r.text[fin:]
            insertado = True
        else:
            r.text = r.text[:ini] + r.text[fin:]
        pos += rl


def buscar_parrafo(doc, texto):
    for p in doc.paragraphs:
        if texto in p.text:
            return p
    return None


def llenar_columna(tabla, inicio, fin, nombres, col=3):
    """Escribe los nombres en la columna 3 (APELLIDO Y NOMBRE) filas [inicio, fin)."""
    for i, nombre in enumerate(nombres):
        if inicio + i >= fin:
            break
        cell = tabla.rows[inicio + i].cells[col]
        for p in cell.paragraphs:
            for r in p.runs:
                r.text = ''
        if cell.paragraphs[0].runs:
            cell.paragraphs[0].runs[0].text = nombre
        else:
            cell.paragraphs[0].add_run(nombre)


def truncar_despues_de(doc, texto):
    """Elimina todos los elementos del body posteriores al primer párrafo con texto dado.
    Conserva el sectPr (configuración de página) al final."""
    body = doc.element.body
    NS = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    encontrado = False
    sect = body.find(NS + 'sectPr')
    for p in list(body.iterchildren()):
        tag = p.tag.split('}')[-1]
        if tag == 'p' and not encontrado:
            t = ''.join(n.text or '' for n in p.iter(NS + 't'))
            if texto in t:
                encontrado = True
                continue
        if encontrado and p is not sect:
            body.remove(p)
    if sect is not None and sect.getparent() is None:
        body.append(sect)
    return encontrado


def eliminar_hasta(doc, texto_marca):
    """Conserva el primer párrafo (título) y elimina todo lo anterior al párrafo
    que contiene texto_marca (incluidas tablas). Devuelve True si encontró la marca."""
    body = doc.element.body
    NS = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
    children = list(body.iterchildren())
    idx_marca = None
    for i, c in enumerate(children):
        if i == 0:
            continue
        if c.tag.split('}')[-1] == 'p':
            t = ''.join(n.text or '' for n in c.iter(NS + 't'))
            if texto_marca in t:
                idx_marca = i
                break
    if idx_marca is None:
        return False
    for c in children[1:idx_marca]:
        body.remove(c)
    return True


def insertar_sancion(doc, sancionados):
    """Sustituye el marcador '{{SANCION_BLOQUE}}' por un bloque de sancionados.

    Cada sancionado produce un párrafo:
      SANCIÓNESE con 02 (dos) días de arresto y servicio en el cuartel, al
      {GRADO}. {APELLIDO Y NOMBRE}, por infringir lo establecido en el Art, 74 y
      Art. 76, numeral {NNUMERO}, del DNL-911 Reglamento de Disciplina para las
      Fuerzas Armadas, {MOTIVO}.
    """
    import re
    NS = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

    def texto(p):
        return ''.join(n.text or '' for n in p.iter(NS + 't'))

    placeholder = None
    for p in doc.paragraphs:
        if '{{SANCION_BLOQUE}}' in texto(p._p):
            placeholder = p
            break
    if placeholder is None:
        print('AVISO: no se encontró el marcador de sanción en la plantilla.')
        return False

    def nuevo_parrafo(texto_nuevo):
        p = copy.deepcopy(placeholder._p)
        runs = p.findall(f'{NS}r')
        for r in runs:
            p.remove(r)
        r = OxmlElement('w:r')
        t = OxmlElement('w:t')
        t.text = texto_nuevo
        t.set(qn('xml:space'), 'preserve')
        r.append(t)
        p.append(r)
        return p

    def texto_sancion(s):
        partes = [f'SANCIÓNESE con 02 (dos) días de arresto y servicio en el cuartel, al {s["grado"]}.',
                  '{0},'.format(s["nombre"]),
                  'por infringir lo establecido en el Art, 74 y Art. 76, numeral {0},'.format(s.get('numeral', '12')),
                  'del DNL-911 Reglamento de Disciplina para las Fuerzas Armadas,',
                  (s.get('motivo') or 'al desobedecer una orden directa.').strip().rstrip('.') + '.']
        return ' '.join(partes)

    parent = placeholder._p.getparent()
    idx = parent.index(placeholder._p)
    for s in sancionados:
        np = nuevo_parrafo(texto_sancion(s))
        parent.insert(idx + 1, np)
        idx += 1
    parent.remove(placeholder._p)
    return True


def construir_orden_dia(hoy, numero=None, hoja=None, sancionados=None):
    """Construye la orden del día de 1 día en memoria.

    Devuelve (doc, meta). Si faltan datos, (None, meta_error).
    """
    orden_fecha = hoy + datetime.timedelta(days=1)
    wb = store.cargar_wb(data_only=True)
    if not hoja:
        hoja = store.detectar_hoja_base(wb)
    ws = wb[hoja]
    centinelas, batuco = leer_dia(ws, orden_fecha)
    emergencia = leer_emergia(ws, orden_fecha)
    if not emergencia:
        # Compatibilidad con roles que aun no marcan emergencia: se usa la
        # guardia del dia siguiente como antes.
        emergencia, _ = leer_dia(ws, orden_fecha + datetime.timedelta(days=1))
    if not centinelas or not emergencia:
        return None, {'error': f'faltan datos de guardia para {orden_fecha} o el día siguiente.'}
    if len(centinelas) > 6:
        centinelas = centinelas[:6]
    if len(emergencia) > 6:
        emergencia = emergencia[:6]
    if not batuco or len(batuco) < 16:
        return None, {'error': f'faltan los 16 BATUCO para {orden_fecha}.'}
    batuco = batuco[:16]
    # Divisiones 8-8; cambian día por medio (día par = grupo A hace guardia)
    bloque_a, bloque_b = batuco[:8], batuco[8:]
    if orden_fecha.day % 2 == 0:
        grupo_guardia, grupo_emergencia = bloque_a, bloque_b
    else:
        grupo_guardia, grupo_emergencia = bloque_b, bloque_a

    numerales = leer_numerales()
    numeral = random.choice(numerales) if numerales else None
    if numero is None:
        numero = siguiente_numero(orden_fecha)

    plantilla = PLANTILLA_DIA_SANCION if sancionados else PLANTILLA_DIA
    doc = Document(plantilla)

    # 1) Título: reemplazar número de la orden (runs "11"+"6" -> numero)
    t = doc.paragraphs[0]
    t.runs[6].text = str(numero)
    t.runs[7].text = ''

    # 2) Membrete (header primera página): fecha de creación de la orden
    actualizar_membrete(doc, hoy)

    # 2) Sección 01: fecha del servicio
    p01 = doc.paragraphs[2]
    set_run_text(p01, 8, f'{DIAS[orden_fecha.weekday()]} {orden_fecha.day}')
    set_run_text(p01, 10, MESES[orden_fecha.month - 1])

    # 3) Tabla 0: centinelas (R6-R11) y emergencia (R12-R17)
    t0 = doc.tables[0]
    set_oficial_semana(t0)
    llenar_columna(t0, 6, 12, centinelas)
    llenar_columna(t0, 12, 18, emergencia)

    # 3.5) Fecha de las secciones nuevas (IMAGINARIA, GUARDIA, EMERGENCIA)
    fecha_txt = texto_fecha(orden_fecha)
    for marcador in ('IMAGINARIA PARA EL', 'GUARDIA PARA EL', 'EMERGENCIA PARA EL'):
        p = buscar_parrafo(doc, marcador)
        if p is None:
            print(f'AVISO: no se encontró la sección: {marcador}')
            continue
        for viejo in ('VIERNES 24 DE JULIO DEL 2026', 'VIERNES 24 DE JULIO DEL 2026',
                      'SABADO 25 DE JULIO DEL 2026', 'DOMINGO 26 DE JULIO DEL 2026'):
            if reemplazar_en_parrafo(p, viejo, fecha_txt):
                break

    # 3.6) Tabla de guardia PELDEHUE? No; llenar tablas 2 (Batuco guardia) y 3
    batuco_guardia = doc.tables[2]
    batuco_emergencia = doc.tables[3]
    llenar_columna(batuco_guardia, 1, 9, grupo_guardia)
    llenar_columna(batuco_emergencia, 1, 9, grupo_emergencia)

    # 3.7) REGLAMENTO + RENUMBER correlativo
    # 4) Numeral aleatorio en la sección REGLAMENTO
    if numeral:
        p = buscar_parrafo(doc, '17.- Impedir el trámite')
        if p is None:
            print('AVISO: no se encontró el numeral fijo para reemplazar.')
        else:
            if not reemplazar_en_parrafo(p, '17.- Impedir el trámite', numeral):
                print('AVISO: no se encontró el numeral fijo para reemplazar.')

    # 4.1) Sanciones (si las hay)
    if sancionados:
        insertar_sancion(doc, sancionados)

    # 4.2) Felicitación (si hay un soldado elegido)
    insertar_felicitacion(doc)

    # 4.5) Números de sección correlativos (01 -> 06)
    renumerar_secciones(doc)

    # 5) Quitar las secciones multi-día que siguen a la DISTRIBUCIÓN/RLE
    truncar_despues_de(doc, 'RLE N.º 2')

    # 6) Números de sección correlativos (01., 02., 03., ...)
    renumerar_secciones(doc)

    negritar_titulos(doc)
    return doc, {'orden_fecha': orden_fecha, 'numero': numero,
                  'centinelas': centinelas, 'emergencia': emergencia,
                  'numeral': numeral, 'hoja': hoja}


def negritar_titulos(doc):
    """Pone en negrita el número y el título de cada sección (02.\tTÍTULO).

    La plantilla trae algunos títulos sin negrita (p. ej. el 02 y el de
    FELICITACION). Se fuerza el negrita en todos los encabezados numerados,
    sin tocar los numerales del Art. 76 (que usan '17.-' y no tabulador).
    """
    import re
    for p in doc.paragraphs:
        if not re.match(r'^\d{1,2}\.\s*\t', p.text.strip()):
            continue
        for r in p.runs:
            if r.text.strip():
                r.bold = True
    return doc


def generar_orden_dia(hoy, numero=None, hoja=None):
    """Orden de 1 día (lunes-miércoles -> día siguiente)."""
    doc, meta = construir_orden_dia(hoy, numero, hoja)
    if doc is None:
        print('ERROR:', meta['error'])
        return
    orden_fecha = meta['orden_fecha']
    numero = meta['numero']
    carpeta = carpeta_ordenes(MESES_NOMBRE[orden_fecha.month - 1], orden_fecha.year)
    os.makedirs(carpeta, exist_ok=True)
    nombre = f'ORDEN DEL DIA N°{numero} - {orden_fecha.day:02d}{orden_fecha.strftime("%m")}{orden_fecha.year}.docx'
    out, revision = nombre_versionado(carpeta, nombre)
    temporal = out + '.tmp.docx'
    doc.save(temporal)
    os.replace(temporal, out)
    print('Generado:', out, f'(revision {revision})')
    print('Fecha orden:', texto_fecha(orden_fecha))
    print('CENTINELAS:', meta['centinelas'])
    print('EMERGENCIA:', meta['emergencia'])
    print('NUMERAL ART.76:', meta['numeral'])


def construir_orden_semana(hoy, numero=None, hoja=None):
    """Construye la orden multi-día (jueves) en memoria.

    Devuelve (doc, meta). Si faltan los 16 de Batuco, (None, meta_error).
    """
    vie = hoy + datetime.timedelta(days=1)
    sab = hoy + datetime.timedelta(days=2)
    dom = hoy + datetime.timedelta(days=3)
    lun = hoy + datetime.timedelta(days=4)
    mar = hoy + datetime.timedelta(days=5)

    wb = store.cargar_wb(data_only=True)
    if not hoja:
        hoja = store.detectar_hoja_base(wb)
    ws = wb[hoja]
    _, batuco = leer_dia(ws, vie)
    if not batuco or len(batuco) < 16:
        return None, {'error': f'faltan los 16 BATUCO para {vie}.'}
    batuco = batuco[:16]
    bloque_a, bloque_b = batuco[:8], batuco[8:16]

    datos_peldehue = {}
    for fecha in (vie, sab, dom, lun, mar):
        peldehue, _ = leer_dia(ws, fecha)
        datos_peldehue[fecha] = (peldehue or [])[:6]

    numerales = leer_numerales()
    numeral = random.choice(numerales) if numerales else None
    if numero is None:
        numero = siguiente_numero(vie)

    doc = Document(PLANTILLA)

    # 1) Título: número de la orden
    t = doc.paragraphs[0]
    t.runs[6].text = str(numero)
    t.runs[7].text = ''

    # 2) Membrete (header primera página): fecha de creación de la orden
    actualizar_membrete(doc, hoy)

    # 3) Quitar la parte de 1 día y conservar solo el bloque multi-día
    if not eliminar_hasta(doc, 'NOMBRAMIENTO DEL PERSONAL DE SERVICIO PARA EL VIERNES'):
        return None, {'error': 'no se encontró el inicio del bloque multi-día.'}

    # 4) Renumerar secciones y actualizar fechas de los encabezados
    secciones = [
        ('SERVICIO PARA EL VIERNES', 1, vie),
        ('IMAGINARIA PARA EL VIERNES', 2, vie),
        ('GUARDIA PARA EL VIERNES', 3, vie),
        ('EMERGENCIA PARA EL VIERNES', 4, vie),
        ('SERVICIO PARA EL SABADO', 5, sab),
        ('IMAGINARIA PARA EL SABADO', 6, sab),
        ('GUARDIA PARA EL SABADO', 7, sab),
        ('EMERGENCIA PARA EL SABADO', 8, sab),
        ('SERVICIO PARA EL DOMINGO', 9, dom),
        ('IMAGINARIA PARA EL DOMINGO', 10, dom),
        ('GUARDIA PARA EL DOMINGO', 11, dom),
        ('EMERGENCIA PARA EL DOMINGO', 12, dom),
        ('SERVICIO PARA EL LUNES', 13, lun),
        ('IMAGINARIA PARA EL LUNES', 14, lun),
        ('GUARDIA PARA EL LUNES', 15, lun),
        ('EMERGENCIA PARA EL LUNES', 16, lun),
        ('REVISTA DE ESPECIE FISCAL', 17, None),
        ('REGLAMENTO DE DISCIPLINA PARA LAS FAs', 18, None),
    ]
    for texto, n, fecha in secciones:
        p = buscar_parrafo(doc, texto)
        if p is None:
            print(f'AVISO: no se encontró la sección: {texto}')
            continue
        set_numero_seccion(p, n)
        if fecha is not None:
            dia = DIAS[fecha.weekday()]
            mes = MESES[fecha.month - 1]
            nuevo = f'{dia} {fecha.day} DE {mes} DEL {fecha.year}'
            viejos = {
                vie: ['VIERNES 24 DE JULIO DEL 2026'],
                sab: ['SABADO 25 DE JULIO DEL 2026'],
                dom: ['DOMINGO 26 DE JULIO DEL 2026'],
                lun: ['LUNES27 DE JULIO DEL 2026', 'LUNES 27 DE JULIO DEL 2026'],
            }
            for viejo in viejos[fecha]:
                if reemplazar_en_parrafo(p, viejo, nuevo):
                    break

    # 4) Llenar tablas (índices ya re-ordenados tras eliminar la parte de 1 día)
    tablas = doc.tables
    # (índice tabla, 'guardia'/'emergencia'/'servicio', fecha)
    # TABLAS 9x4 GUARDIA/EMERGENCIA
    for ti, bloque, fecha in [(2, bloque_a, vie), (3, bloque_b, vie),
                              (6, bloque_b, sab), (7, bloque_a, sab),
                              (10, bloque_a, dom), (11, bloque_b, dom),
                              (14, bloque_b, lun), (15, bloque_a, lun)]:
        llenar_columna(tablas[ti], 1, 9, bloque, col=3)
    # TABLAS 18x4 SERVICIO (centinelas + emergencia)
    for ti, fecha in [(0, vie), (4, sab), (8, dom), (12, lun)]:
        set_oficial_semana(tablas[ti])
        centinela = datos_peldehue[fecha]
        emergencia = leer_emergia(ws, fecha)
        if not emergencia:
            emergencia = datos_peldehue[fecha + datetime.timedelta(days=1)]
        llenar_columna(tablas[ti], 6, 12, centinela, col=3)
        llenar_columna(tablas[ti], 12, 18, emergencia, col=3)

    # 5) Numeral aleatorio en REGLAMENTO
    if numeral:
        p = buscar_parrafo(doc, '17.- Impedir el trámite')
        if p is not None:
            reemplazar_en_parrafo(p, '17.- Impedir el trámite', numeral)
        else:
            print('AVISO: no se encontró el numeral fijo en la parte multi-día.')

    # 4.6) Felicitación: se inserta antes de REGLAMENTO y se corre el número.
    if insertar_felicitacion(doc, 18):
        reg = buscar_parrafo(doc, 'REGLAMENTO DE DISCIPLINA')
        if reg is not None:
            set_numero_seccion(reg, 19)

    negritar_titulos(doc)
    return doc, {'vie': vie, 'sab': sab, 'dom': dom, 'lun': lun, 'mar': mar,
                 'numero': numero, 'bloque_a': bloque_a, 'bloque_b': bloque_b,
                 'numeral': numeral, 'hoja': hoja}


def generar_orden_semana(hoy, numero=None, hoja=None):
    """Orden multi-día (jueves): VIERNES + SÁBADO + DOMINGO + LUNES con Batuco.
    - Viernes: IMAGINARIA, GUARDIA (bloque A) y EMERGENCIA (bloque B) de Batuco.
    - Rotación diaria 8+8: viernes G=A/E=B, sábado G=B/E=A, domingo G=A/E=B, lunes G=B/E=A.
    - SERVICIO (Peldehue): centinelas = 6 del día, emergencia = 6 del día siguiente.
    - IMAGINARIA queda con PERSONAL DISPONIBLE (igual que la plantilla)."""
    doc, meta = construir_orden_semana(hoy, numero, hoja)
    if doc is None:
        print('ERROR:', meta['error'])
        return
    vie = meta['vie']
    sab, dom, lun = meta['sab'], meta['dom'], meta['lun']
    numero = meta['numero']
    carpeta = carpeta_ordenes(MESES_NOMBRE[vie.month - 1], vie.year)
    os.makedirs(carpeta, exist_ok=True)
    nombre = f'ORDEN DEL DIA N°{numero} - {vie.day:02d}{vie.strftime("%m")}{vie.year}.docx'
    out, revision = nombre_versionado(carpeta, nombre)
    temporal = out + '.tmp.docx'
    doc.save(temporal)
    os.replace(temporal, out)
    print('Generado:', out, f'(revision {revision})')
    print('Fechas:', texto_fecha(vie), '/', texto_fecha(sab), '/', texto_fecha(dom), '/', texto_fecha(lun))
    print('BATUCO A (GUARDIA VIE):', meta['bloque_a'])
    print('BATUCO B (EMERGENCIA VIE):', meta['bloque_b'])
    print('NUMERAL ART.76:', meta['numeral'])


def parsear_fecha(s):
    """Acepta DD-MM-YYYY, DD/MM/YYYY, YYYY-MM-DD o YYYY/MM/DD. Devuelve date o None."""
    for fmt in ('%d-%m-%Y', '%d/%m/%Y', '%Y-%m-%d', '%Y/%m/%d'):
        try:
            return datetime.datetime.strptime(s.strip(), fmt).date()
        except ValueError:
            continue
    return None


def main():
    hoy = datetime.date.today()
    numero = None
    hoja = None  # se detecta más abajo
    args = sys.argv[1:]
    i = 0
    while i < len(args):
        a = args[i]
        fecha = parsear_fecha(a)
        if fecha is not None:
            hoy = fecha
        elif a.lower() in ('hoja1', 'rol sugerido', 'rol_sugerido', 'rol'):
            hoja = 'ROL SUGERIDO' if a.lower() != 'hoja1' else 'Hoja1'
        else:
            try:
                numero = int(a)
            except ValueError:
                print('Argumento no válido:', a)
                return
        i += 1

    wb = store.cargar_wb(read_only=True)
    # hoja: se detecta con rol_store (GUARDIA CUARTEL o Hoja1)
    if hoja is None:
        hoja = store.detectar_hoja_base(wb)
    if hoja not in wb.sheetnames:
        print(f'ERROR: la hoja "{hoja}" no existe en {EXCEL}. Hojas: {wb.sheetnames}')
        return

    wd = hoy.weekday()
    if wd >= 4 and not any(parsear_fecha(a) for a in args):
        print('Hoy es', DIAS[wd], '- no se genera orden (solo lunes a jueves).')
        return

    print(f'Fuente de datos: hoja "{hoja}".')
    if wd >= 4:
        # Fecha retroactiva a un día no hábil (viernes/sábado/domingo): se genera
        # la orden multi-día correspondiente al JUEVES anterior (viernes a lunes).
        jueves = hoy
        while jueves.weekday() != 3:
            jueves -= datetime.timedelta(days=1)
        print(f'Fecha indicada es {DIAS[wd]}: se genera la orden multi-día del jueves {jueves}.')
        generar_orden_semana(jueves, numero, hoja)
    elif wd < 3:  # lunes, martes, miércoles -> orden del día siguiente
        generar_orden_dia(hoy, numero, hoja)
    else:  # jueves -> orden multi-día (viernes a lunes) con Batuco
        generar_orden_semana(hoy, numero, hoja)


if __name__ == '__main__':
    main()
