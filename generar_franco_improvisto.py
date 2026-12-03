# -*- coding: utf-8 -*-
"""Relación de Franco Improvisto — documento oficial.

Input (JSON vía argv[1]):
  {
    "motivo": "texto libre (ignorado, utilidad futura)",
    "items": [
      {"id": "<run>", "fecha_desde": "YYYY-MM-DD", "fecha_hasta": "YYYY-MM-DD"},
      ...
    ]
  }

Produce el MISMO formato que el oficial «RELACION FRANCO» (RELACIÓN FRANCO ES.xlsx):
hojas SLC ANTIGUOS y SLC NUEVOS, membrete idéntico, cabecera oficial, firma
Ricardo Carrillo Rocha / Capitán / Comandante de la Compañía de Protección,
DISTRIBUCIÓN y una sola página horizontal por hoja.

Genera xlsx en:
  DOCUMENTOS/FRANCO IMPROVISTO/<MES> <AÑO>/RELACION FRANCO <DESDE> AL <HASTA>.xlsx
"""
import os
import sys
import json
import datetime

DIR_BASE = os.path.dirname(os.path.abspath(__file__))
EXCEL = os.environ.get("ROL_GUARDIAS_EXCEL") or os.path.join(DIR_BASE, "ROL GUARDIAS SLC.xlsx")

DIAS = ['LUNES', 'MARTES', 'MIÉRCOLES', 'JUEVES', 'VIERNES', 'SÁBADO', 'DOMINGO']
MESES = ['ENERO', 'FEBRERO', 'MARZO', 'ABRIL', 'MAYO', 'JUNIO',
         'JULIO', 'AGOSTO', 'SEPTIEMBRE', 'OCTUBRE', 'NOVIEMBRE', 'DICIEMBRE']
MESES_ABREV = ['ENE', 'FEB', 'MAR', 'ABR', 'MAY', 'JUN',
               'JUL', 'AGO', 'SEP', 'OCT', 'NOV', 'DIC']

from doc_utils import nombre_versionado

import openpyxl
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.worksheet.page import PageMargins
from openpyxl.styles import Font


def resolver_ruta(*partes):
    cand = os.path.join(DIR_BASE, *partes)
    if os.path.exists(cand):
        return cand
    cand2 = os.path.join(DIR_BASE, 'DOCUMENTOS', *partes)
    if os.path.exists(cand2):
        return cand2
    cand3 = os.path.join(DIR_BASE, 'DATOS', *partes)
    if os.path.exists(cand3):
        return cand3
    return cand


def _es_fino_antiguos(anios, promo):
    return promo == anios[0]


def _es_fino_nuevos(anios, promo):
    return promo == anios[-1]


def _escribir_relacion(p_plant, carpeta, nombre_base, lista_ant, lista_nue):
    import datetime as _dt
    os.makedirs(carpeta, exist_ok=True)
    nombre_archivo = f'{nombre_base}.xlsx'
    salida, revision = nombre_versionado(carpeta, nombre_archivo)
    temporal = salida + '.tmp.xlsx'
    wb = openpyxl.load_workbook(p_plant)

    # Una SOLA relación para todas las promociones, con el formato de los
    # soldados antiguos (hoja SLC ANTIGUOS). Se elimina SLC NUEVOS.
    lista = list(lista_ant) + list(lista_nue)
    if not lista:
        print('ERROR: no hay soldados para la relación.', file=sys.stderr)
        return None
    for h in list(wb.sheetnames):
        if h != 'SLC ANTIGUOS':
            del wb[h]
    ws = wb['SLC ANTIGUOS']
    hdr = 8
    capacidad = max(27, len(lista))
    max_filas = min(ws.max_row, hdr + 70)
    if hdr + capacidad > max_filas:
        capacidad = max_filas - hdr

    formato_fecha = 'dd/mm/yyyy hh:mm" hrs"'
    for r in range(hdr + 1, hdr + 1 + capacidad):
        for c in range(1, 9):
            ws.cell(r, c).value = None
        ws.row_dimensions[r].hidden = True if r > hdr + len(lista) else False

    for i, sel in enumerate(lista):
        r = hdr + 1 + i
        ws.cell(r, 1).value = i + 1
        ws.cell(r, 2).value = sel['grado'] or 'SLC'
        ws.cell(r, 3).value = sel['nombre']
        ws.cell(r, 4).value = sel.get('celular') or ''
        ws.cell(r, 5).value = _dt.datetime.combine(sel['desde'], _dt.time(15, 0))
        ws.cell(r, 5).number_format = formato_fecha
        ws.cell(r, 6).value = ''
        ws.cell(r, 7).value = _dt.datetime.combine(sel['hasta'], _dt.time(20, 0))
        ws.cell(r, 7).number_format = formato_fecha
        ws.cell(r, 8).value = ''
        ws.row_dimensions[r].hidden = False
        for c in range(1, 9):
            ws.cell(r, c).font = Font(name='Times New Roman', size=12)

    ultima_fila = max((r for r in range(1, ws.max_row + 1)
                       if any(ws.cell(r, c).value not in (None, '') for c in range(1, 10))),
                      default=hdr + capacidad)
    ws.print_area = f'A1:I{ultima_fila}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize = 8  # A3
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_margins = PageMargins(left=0.4, right=0.4, top=0.4, bottom=0.4,
                                  header=0.2, footer=0.2)

    wb.save(temporal)
    os.replace(temporal, salida)
    print(f'Generada: {salida} (revision {revision})')
    print(f'Soldados: {len(lista)} (una sola relación, formato SLC ANTIGUOS)')
    return salida


def _promos_por_run():
    """RUN-normalizado → promoción (lee hoja PROMOCIONES si existe)."""
    import openpyxl as _opx
    ruta = EXCEL
    if not os.path.exists(ruta):
        return {}
    try:
        w = _opx.load_workbook(ruta, data_only=True, read_only=True)
    except Exception:
        return {}
    if 'PROMOCIONES' not in w.sheetnames:
        w.close()
        return {}
    ws = w['PROMOCIONES']
    out = {}
    for r in range(2, ws.max_row + 1):
        run = str(ws.cell(r, 1).value or '').strip()
        promo = ws.cell(r, 3).value
        if run and promo not in (None, ''):
            try:
                out[run.upper().replace('.', '').replace('-', '').replace(' ', '')] = int(float(promo))
            except (ValueError, TypeError):
                pass
    w.close()
    return out


def parse_items(datos):
    items_raw = datos.get('items') or []
    if isinstance(items_raw, list) and items_raw:
        out = []
        for it in items_raw:
            pid = str((it or {}).get('id') or '').strip()
            try:
                f1 = datetime.date.fromisoformat(str((it or {}).get('fecha_desde') or ''))
                f2 = datetime.date.fromisoformat(str((it or {}).get('fecha_hasta') or (it or {}).get('fecha_desde') or ''))
            except Exception as e:
                print(f'Fecha inválida para {pid}: {e}', file=sys.stderr)
                sys.exit(2)
            if f2 < f1:
                f2 = f1
            out.append({'id': pid, 'desde': f1, 'hasta': f2})
        return out
    # fallback payload antiguo
    try:
        f1 = datetime.date.fromisoformat(str(datos['fecha_desde']))
        f2 = datetime.date.fromisoformat(str(datos.get('fecha_hasta') or datos['fecha_desde']))
    except Exception as e:
        print(f'Fecha inválida: {e}', file=sys.stderr)
        sys.exit(2)
    if f2 < f1:
        f2 = f1
    return [{'id': str(i).strip(), 'desde': f1, 'hasta': f2} for i in (datos.get('ids') or [])]


def generar():
    if len(sys.argv) < 2:
        print('Uso: generar_franco_improvisto.py <datos.json>', file=sys.stderr)
        sys.exit(1)
    with open(sys.argv[1], 'r', encoding='utf-8') as fh:
        datos = json.load(fh)

    items = parse_items(datos)
    if not items:
        print('ERROR: ningún soldado seleccionado.', file=sys.stderr)
        sys.exit(2)
    motivo = (datos.get('motivo') or '').strip() or 'motivos personales o de salud'

    if not os.path.exists(EXCEL):
        print('ERROR: no se encontró', EXCEL, file=sys.stderr)
        sys.exit(2)
    import openpyxl
    wb = openpyxl.load_workbook(EXCEL, data_only=True, read_only=True)
    hoja_name = 'GUARDIA CUARTEL' if 'GUARDIA CUARTEL' in wb.sheetnames else 'Hoja1'
    ws = wb[hoja_name]

    # Localizar encabezados
    fila_hdr = None
    for r in range(1, min(8, ws.max_row + 1)):
        vals = [str(ws.cell(r, c).value or '').strip().upper() for c in range(1, ws.max_column + 1)]
        if 'GRADO' in vals and any(v in ('RUN', 'RUT') for v in vals):
            fila_hdr = r
            break
    if fila_hdr is None:
        print('ERROR: no se detectó la fila de encabezados del rol.', file=sys.stderr)
        sys.exit(2)
    col_grado = col_nombre = col_run = None
    for c in range(1, ws.max_column + 1):
        v = str(ws.cell(fila_hdr, c).value or '').strip().upper()
        if v == 'GRADO':
            if col_grado is None:
                col_grado = c
        elif v in ('RUN', 'RUT'):
            if col_run is None:
                col_run = c
        elif v in ('APELLIDOS Y NOMBRES', 'APELLIDO Y NOMBRES', 'NOMBRES', 'NOMBRE Y APELLIDO'):
            if col_nombre is None:
                col_nombre = c
    col_nombre = col_nombre or 4
    col_run = col_run or (col_nombre + 1)
    col_grado = col_grado or 3

    by_run = {}
    for r in range(fila_hdr + 1, ws.max_row + 1):
        nombre = str(ws.cell(r, col_nombre).value or '').strip()
        if not nombre:
            continue
        run = str(ws.cell(r, col_run).value or '').strip()
        grado = str(ws.cell(r, col_grado).value or '').strip() or 'SLC'
        by_run[run.upper().replace('.', '').replace('-', '').replace(' ', '')] = {
            'nombre': nombre, 'run': run, 'grado': grado}
    wb.close()

    seleccionados = []
    for it in items:
        norm = it['id'].upper().replace('.', '').replace('-', '').replace(' ', '')
        info = by_run.get(norm)
        if info:
            sel = dict(info)
            sel['desde'] = it['desde']
            sel['hasta'] = it['hasta']
            seleccionados.append(sel)
    if not seleccionados:
        print('ERROR: ningún soldado seleccionado corresponde al rol.', file=sys.stderr)
        sys.exit(2)

    # Distribución por promoción
    promo_por_run = _promos_por_run()
    anios = sorted(set(promo_por_run.values()))
    if not anios:
        anios = [2006, 2007]
    seleccionados.sort(key=lambda s: (_promos_prom(s['run'], anios)[0], s['desde'], s['nombre']))
    lista_ant = [s for s in seleccionados if _promos_prom(s['run'], anios)[1] == 'ant']
    lista_nue = [s for s in seleccionados if _promos_prom(s['run'], anios)[1] == 'nue']
    if not lista_ant:
        lista_nue = seleccionados[:]  # si nadie es antiguo, todos van aquí
    elif not lista_nue and anios[-1] != anios[0]:
        lista_ant = seleccionados[:]

    # Celular desde la sábana de datos (mismos teléfonos que la Relación Franco oficial)
    sabana = _leer_sabana()
    for s in seleccionados:
        norm = s['run'].upper().replace('.', '').replace('-', '').replace(' ', '')
        s['celular'] = (sabana.get(norm) or {}).get('celular') or '' 

    desde_min = min(s['desde'] for s in seleccionados)
    hasta_max = max(s['hasta'] for s in seleccionados)

    nombre_base = f'RELACION FRANCO IMPROVISTO {desde_min.strftime("%d%b%Y").upper()} AL {hasta_max.strftime("%d%b%Y").upper()}'
    plantilla = resolver_ruta('RELACIÓN FRANCO ES.xlsx')
    if not os.path.exists(plantilla):
        plantilla = os.path.join(DIR_BASE, 'DOCUMENTOS', 'RELACIÓN FRANCO ES.xlsx')
    if not os.path.exists(plantilla):
        print('ERROR: no se encontró la plantilla oficial RELACIÓN FRANCO ES.xlsx', file=sys.stderr)
        sys.exit(2)
    carpeta = os.path.join(DIR_BASE, 'DOCUMENTOS', 'FRANCO IMPROVISTO',
                           f'{MESES[hasta_max.month - 1]} {hasta_max.year}')
    _escribir_relacion(plantilla, carpeta, nombre_base, lista_ant, lista_nue)
    return 0


def _promos_prom(run_norm_key, anios):
    key = (run_norm_key or '').upper().replace('.', '').replace('-', '').replace(' ', '')
    anios = anios or []
    if not anios:
        return (0, 'ant')
    pmap = _promos_por_run()
    promo = pmap.get(key)
    if promo == anios[0]:
        return (promo, 'ant')
    if promo == anios[-1]:
        return (promo, 'nue')
    return (promo or anios[0], 'ant')


def _leer_sabana():
    """Devuelve {run_normalizado: (celular, dDirección, comuna)}."""
    ruta = resolver_ruta('SABANA DE DATOS SLC 2006 Y 2007.xlsx')
    if not os.path.exists(ruta):
        ruta = resolver_ruta('SABANA DE DATOS')
    if not os.path.exists(ruta):
        ruta = os.path.join(DIR_BASE, 'DATOS', 'SABANA DE DATOS SLC 2006 Y 2007.xlsx')
    if not os.path.exists(ruta):
        return {}
    import openpyxl as _opx
    try:
        wb = _opx.load_workbook(ruta, data_only=True, read_only=True)
    except Exception:
        return {}
    # Recorrer TODAS las hojas SABANA y acumular (la 2007 tiene celulares frescos; la antigua cubre 2005/2006)
    datos = {}
    for h in wb.sheetnames:
        if 'SABANA' not in h.upper():
            continue
        ws_h = wb[h]
        # Buscar cabecera con RUT/RUN
        header_row = None
        col_run = col_cel = col_dir = col_com = None
        for r in range(1, min(15, ws_h.max_row + 1)):
            vals = [str(ws_h.cell(r, c).value or '').strip().upper() for c in range(1, ws_h.max_column + 1)]
            if 'RUT' in vals or 'RUN' in vals:
                for c in range(1, ws_h.max_column + 1):
                    v = str(ws_h.cell(r, c).value or '').strip().upper()
                    if v in ('RUT', 'RUN'):
                        if col_run is None: col_run = c
                    elif 'CELULAR' in v or v == 'CEL' or v == 'TELÉFONO' or v == 'TELEFONO':
                        if col_cel is None: col_cel = c
                    elif 'DIRECC' in v:
                        if col_dir is None: col_dir = c
                    elif 'COMUNA' in v:
                        if col_com is None: col_com = c
                if col_run is not None:
                    header_row = r
                    break
            if header_row is not None:
                break
        if header_row is None:
            continue
        for r in range(header_row + 1, ws_h.max_row + 1):
            run = str(ws_h.cell(r, col_run).value or '').strip()
            if not run:
                continue
            clave = run.upper().replace('.', '').replace('-', '').replace(' ', '')
            cel = ws_h.cell(r, col_cel).value if col_cel else None
            # Solo sobrescribir si la hoja nueva trae un celular mejor o si aún no hay uno registrado
            actual = datos.get(clave)
            if actual and actual.get('celular'):
                continue
            datos[clave] = {
                'celular': cel,
                'direccion': ws_h.cell(r, col_dir).value if col_dir else None,
                'comuna': ws_h.cell(r, col_com).value if col_com else None,
                'nombre': ws_h.cell(r, 1).value,
                'hoja': h,
            }
    wb.close()
    return datos


if __name__ == '__main__':
    generar()
