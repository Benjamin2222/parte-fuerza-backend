#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Centro de Novedades SLC
=======================

Servidor local para gestionar peticiones, permisos, francos y dificultades
sobre ROL GUARDIAS SLC.xlsx.

- La interfaz es novedades.html y se abre en el navegador.
- El servidor escucha solo en 127.0.0.1 (no se publica en internet).
- Cada escritura crea un respaldo en _respaldo/novedades/.
- Las novedades aprobadas que bloquean guardia se escriben en Hoja1 como
  PERMISO o LICENCIA, que es lo que ya entienden rol_sugerido.py,
  generar_orden.py y estadisticas_cansancio.py.
- La hoja MARCAS_APP guarda que celdas toco la app para poder restaurarlas.

Uso:
  python novedades_app.py
  python novedades_app.py --excel "ruta/al/ROL GUARDIAS SLC.xlsx"
  python novedades_app.py --port 8765 --no-browser
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import os
import re
import shutil
import stat
import subprocess
import sys
import threading
import traceback
import unicodedata
import webbrowser
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from collections import defaultdict
from pathlib import Path
from urllib.parse import parse_qs, unquote, urlparse

try:
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.cell.cell import MergedCell
except ImportError:
    print("ERROR: falta openpyxl. Instala con:  pip install openpyxl")
    sys.exit(1)

DIR_BASE = Path(__file__).resolve().parent
EXCEL_DEFAULT = DIR_BASE / "ROL GUARDIAS SLC.xlsx"
HTML_FILE = DIR_BASE / "novedades.html"

HOJA_SUGERIDO = "ROL SUGERIDO"
HOJA_NOVEDADES = "NOVEDADES"
HOJA_AUDITORIA = "MARCAS_APP"
HOJA_ESTUDIANTES = "GUARDIA ESTUDIANTES"
HOJA_UFEC = "GUARDIA UFEC"

TIPOS = ("PERMISO", "FRANCO", "LICENCIA", "LICENCIA P", "DIFICULTAD", "OTRO",
         "EMERGENCIA", "ARRESTO", "PAES")
ESTADOS = ("PENDIENTE", "APROBADA", "RECHAZADA", "ANULADA", "CUMPLIDA")
ESTADOS_ACTIVOS = ("APROBADA", "CUMPLIDA")
PRIORIDADES = ("BAJA", "MEDIA", "ALTA")
BLOQUEA_DEFAULT = {
    "PERMISO": True,
    "FRANCO": True,
    "LICENCIA": True,
    "LICENCIA P": True,
    "DIFICULTAD": False,
    "OTRO": False,
    "EMERGENCIA": False,  # no bloquea guardia, es disponibilidad para imprevistos
    "PAES": True,         # prueba afuera del regimiento: fuera de la unidad
}

NOV_HEADERS = [
    "ID", "RUN", "NOMBRE", "TIPO", "DESDE", "HASTA", "MOTIVO",
    "ESTADO", "BLOQUEA", "PRIORIDAD", "REGISTRADO", "OBSERVACIONES", "APLICADO",
    "COMER_DESAYUNO", "COMER_ALMUERZO", "COMER_CENA", "DIAS_TOTALES",
]
AUD_HEADERS = [
    "ID_NOVEDAD", "RUN", "NOMBRE", "FECHA", "VALOR_PREVIO", "VALOR_NUEVO",
    "MARCA_TIEMPO", "COLOR_PREVIO",
]

AZUL = "1F4E78"
VERDE = "2E7D32"
ROJO = "C62828"
GRIS = "6B7280"
FILL_HDR = PatternFill("solid", fgColor=AZUL)
FONT_HDR = Font(color="FFFFFF", bold=True, size=10)
BORDER = Border(
    left=Side(style="thin", color="D1D5DB"),
    right=Side(style="thin", color="D1D5DB"),
    top=Side(style="thin", color="D1D5DB"),
    bottom=Side(style="thin", color="D1D5DB"),
)
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)

CONFIG = {
    "excel": EXCEL_DEFAULT,
    "host": "127.0.0.1",
    "port": 8765,
}

_LOCK = threading.RLock()

from rol_store import *  # noqa: F401,F403  (capa de acceso al rol)

import generar_orden
from preview_docx import render_docx_html


def _tipo_orden_preview(hoy):
    """Devuelve ('dia'|'semana', fecha_ancla) según el día de la semana."""
    wd = hoy.weekday()
    if wd >= 4:
        jueves = hoy
        while jueves.weekday() != 3:
            jueves -= dt.timedelta(days=1)
        return "semana", jueves
    if wd < 3:
        return "dia", hoy
    return "semana", hoy



def api_documento_vista_previa(data):
    """Vista previa HTML de la orden construida en memoria (sin Word ni permisos)."""
    hoy_txt = str((data or {}).get("fecha") or "").strip()
    hoy = parse_fecha(hoy_txt) or dt.date.today()
    wb = cargar_wb()
    hoja = detectar_hoja_base(wb)
    tipo, ancla = _tipo_orden_preview(hoy)
    if tipo == "dia":
        doc, meta = generar_orden.construir_orden_dia(ancla, hoja=hoja)
    else:
        doc, meta = generar_orden.construir_orden_semana(ancla, hoja=hoja)
    if doc is None:
        return {"ok": False, "error": meta.get("error", "No se pudo construir el documento.")}

    import tempfile
    ruta_tmp = None
    try:
        with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as f:
            ruta_tmp = f.name
        doc.save(ruta_tmp)
        html_text = render_docx_html(ruta_tmp)
    finally:
        if ruta_tmp and os.path.exists(ruta_tmp):
            try:
                os.unlink(ruta_tmp)
            except OSError:
                pass

    if tipo == "dia":
        fecha_txt = meta["orden_fecha"].isoformat()
        titulo = f"Orden del Día — {meta['orden_fecha'].strftime('%d-%m-%Y')}"
    else:
        fecha_txt = meta["vie"].isoformat() + " → " + meta["lun"].isoformat()
        titulo = f"Orden multi-día (viernes a lunes) — {meta['vie'].strftime('%d-%m-%Y')}"

    return {
        "ok": True,
        "html": html_text,
        "titulo": titulo,
        "tipo": tipo,
        "fecha": fecha_txt,
        "numero": meta.get("numero"),
        "hoja": hoja,
        "numeral": meta.get("numeral"),
    }


def _base_ro(wb):
    """Hoja del rol real, detectada del workbook (GUARDIA CUARTEL o Hoja1)."""
    return detectar_hoja_base(wb)


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def buscar_persona(personas, clave):
    clave = str(clave or "").strip()
    if not clave:
        return None
    for p in personas:
        if p["id"] == clave:
            return p
    for p in personas:
        if normalizar_run(p["run"]) == normalizar_run(clave):
            return p
    for p in personas:
        if normalizar(p["nombre"]) == normalizar(clave):
            return p
    return None


# ---------------------------------------------------------------------------
# Hojas NOVEDADES y MARCAS_APP
# ---------------------------------------------------------------------------

def _estilo_cabecera(ws, headers, anchos=None):
    for i, titulo in enumerate(headers, start=1):
        cell = ws.cell(1, i, titulo)
        cell.fill = FILL_HDR
        cell.font = FONT_HDR
        cell.alignment = CENTER
        cell.border = BORDER
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"
    ws.row_dimensions[1].height = 24
    if anchos:
        for i, ancho in enumerate(anchos, start=1):
            ws.column_dimensions[get_column_letter(i)].width = ancho


def asegurar_hojas(wb):
    if HOJA_NOVEDADES not in wb.sheetnames:
        ws = wb.create_sheet(HOJA_NOVEDADES)
        _estilo_cabecera(
            ws, NOV_HEADERS,
            [20, 15, 34, 12, 12, 12, 40, 12, 10, 10, 20, 40, 10, 12, 12, 12, 12],
        )
    else:
        ws = wb[HOJA_NOVEDADES]
        if str(ws.cell(1, 1).value or "").strip().upper() != "ID":
            _estilo_cabecera(
                ws, NOV_HEADERS,
                [20, 15, 34, 12, 12, 12, 40, 12, 10, 10, 20, 40, 10, 12, 12, 12, 12],
            )
        else:
            # Migración suave: si faltan las 3 columnas nuevas, añadirlas sin pisar datos
            for col_id, header in enumerate(NOV_HEADERS, start=1):
                actual = str(ws.cell(1, col_id).value or "").strip().upper()
                if actual != header:
                    ws.cell(1, col_id, header)
                    ws.cell(1, col_id).fill = FILL_HDR
                    ws.cell(1, col_id).font = Font(color="FFFFFF", bold=True, size=10)
                    ws.cell(1, col_id).alignment = CENTER

    if HOJA_AUDITORIA not in wb.sheetnames:
        ws = wb.create_sheet(HOJA_AUDITORIA)
        _estilo_cabecera(
            ws, AUD_HEADERS,
            [20, 15, 34, 12, 16, 16, 20, 18],
        )
    else:
        ws = wb[HOJA_AUDITORIA]
        if str(ws.cell(1, 1).value or "").strip().upper() != "ID_NOVEDAD":
            _estilo_cabecera(
                ws, AUD_HEADERS,
                [20, 15, 34, 12, 16, 16, 20, 18],
            )
        elif str(ws.cell(1, 8).value or "").strip().upper() != "COLOR_PREVIO":
            ws.cell(1, 8, "COLOR_PREVIO")
            ws.cell(1, 8).fill = FILL_HDR
            ws.cell(1, 8).font = FONT_HDR
            ws.cell(1, 8).alignment = CENTER
            ws.cell(1, 8).border = BORDER
            ws.column_dimensions["H"].width = 18
    return wb


def leer_novedades(ws):
    res = []
    if ws is None:
        return res
    for r in range(2, ws.max_row + 1):
        id_ = str(ws.cell(r, 1).value or "").strip()
        if not id_:
            continue
        run = str(ws.cell(r, 2).value or "").strip()
        nombre = str(ws.cell(r, 3).value or "").strip()
        desde = fecha_desde_celda(ws.cell(r, 5).value)
        hasta = fecha_desde_celda(ws.cell(r, 6).value)
        bloquea_txt = str(ws.cell(r, 9).value or "").strip().upper()
        bloquea = bloquea_txt in ("SI", "SÍ", "TRUE", "1", "X")
        res.append({
            "id": id_,
            "persona_id": persona_id(run, nombre),
            "run": run,
            "nombre": nombre,
            "tipo": str(ws.cell(r, 4).value or "").strip().upper(),
            "desde": desde.isoformat() if desde else "",
            "hasta": hasta.isoformat() if hasta else "",
            "motivo": str(ws.cell(r, 7).value or "").strip(),
            "estado": str(ws.cell(r, 8).value or "").strip().upper(),
            "bloquea": bloquea,
            "prioridad": str(ws.cell(r, 10).value or "MEDIA").strip().upper(),
            "registrado": str(ws.cell(r, 11).value or "").strip(),
            "observaciones": str(ws.cell(r, 12).value or "").strip(),
            "aplicado": str(ws.cell(r, 13).value or "").strip().upper(),
            "comer_desayuno": str(ws.cell(r, 14).value or "").strip().upper() in ("SI", "SÍ", "TRUE", "1", "X", "Y"),
            "comer_almuerzo": str(ws.cell(r, 15).value or "").strip().upper() in ("SI", "SÍ", "TRUE", "1", "X", "Y"),
            "comer_cena": str(ws.cell(r, 16).value or "").strip().upper() in ("SI", "SÍ", "TRUE", "1", "X", "Y"),
            "dias_arresto": (int(float(str(ws.cell(r, 17).value).strip()))
                            if str(ws.cell(r, 17).value or "").strip() not in ("", "None")
                            else 0),
            "_fila": r,
        })
    return res


def leer_auditoria(ws):
    res = []
    if ws is None:
        return res
    for r in range(2, ws.max_row + 1):
        id_ = str(ws.cell(r, 1).value or "").strip()
        if not id_:
            continue
        run = str(ws.cell(r, 2).value or "").strip()
        nombre = str(ws.cell(r, 3).value or "").strip()
        fecha = fecha_desde_celda(ws.cell(r, 4).value)
        res.append({
            "id_novedad": id_,
            "persona_id": persona_id(run, nombre),
            "run": run,
            "nombre": nombre,
            "fecha": fecha.isoformat() if fecha else "",
            "previo": str(ws.cell(r, 5).value or ""),
            "nuevo": str(ws.cell(r, 6).value or ""),
            "marca_tiempo": str(ws.cell(r, 7).value or ""),
            "previo_color": str(ws.cell(r, 8).value or ""),
            "_fila": r,
        })
    return res


def escribir_auditoria(ws, filas):
    # Reescribir SOLO el set gestionado por novedades. Las filas sin id
    # (auditoría de otros flujos, p.ej. «Completar Batuco») se preservan;
    # leer_auditoria no las conoce y no deben borrarse en silencio.
    conservadas = []
    if ws.max_row > 1:
        for r in range(2, ws.max_row + 1):
            if not str(ws.cell(r, 1).value or "").strip():
                conservadas.append([ws.cell(r, c).value for c in range(1, 9)])
        ws.delete_rows(2, ws.max_row - 1)
    for a in conservadas:
        ws.append(a)
        r = ws.max_row
        ws.cell(r, 4).number_format = "DD-MM-YYYY"
        ws.cell(r, 4).alignment = CENTER
        for c in range(1, 9):
            ws.cell(r, c).border = BORDER
    for a in filas:
        ws.append([
            a["id_novedad"], a["run"], a["nombre"], a["fecha"],
            a["previo"], a["nuevo"], a["marca_tiempo"],
            a.get("previo_color", ""),
        ])
        r = ws.max_row
        ws.cell(r, 4).number_format = "DD-MM-YYYY"
        ws.cell(r, 4).alignment = CENTER
        for c in range(1, 9):
            ws.cell(r, c).border = BORDER


def nuevo_id(ws):
    prefijo = "NOV-" + dt.date.today().strftime("%Y%m%d") + "-"
    mayor = 0
    for r in range(2, ws.max_row + 1):
        valor = str(ws.cell(r, 1).value or "")
        if valor.startswith(prefijo):
            try:
                mayor = max(mayor, int(valor.rsplit("-", 1)[-1]))
            except ValueError:
                pass
    return f"{prefijo}{mayor + 1:03d}"


def _set_cell(ws, fila, col, valor, formato=None):
    cell = ws.cell(fila, col)
    if cell.value != valor:
        cell.value = valor
        if formato:
            cell.number_format = formato
        return True
    return False


def _fila_novedad(ws, id_novedad):
    for r in range(2, ws.max_row + 1):
        if str(ws.cell(r, 1).value or "").strip() == id_novedad:
            return r
    return None


# ---------------------------------------------------------------------------
# Reconciliacion: NOVEDADES -> Hoja1
# ---------------------------------------------------------------------------

def _restaurar_previo(cell, previo, previo_color=""):
    if previo in ("", "None", None):
        cell.value = None
    elif str(previo).strip() == "1":
        cell.value = 1
    else:
        cell.value = previo
    _aplicar_color_sig(cell, previo_color)


def reconciliar(wb, previos=None):
    """Hace que Hoja1 refleje las novedades activas que bloquean guardia.

    La hoja MARCAS_APP recuerda que celda escribio la app y cual era su valor
    original. Una celda se restaura solo cuando la novedad que la justifica
    deja de estar activa; si otra novedad activa la necesita, se transfiere.

    ``previos`` permite conservar el valor original de una celda que se quito
    a mano para resolver un conflicto (por ejemplo, una guardia ``1``).
    Devuelve (conflictos, dirty).
    """
    ws_base = wb[_base_ro(wb)]
    ws_nov = wb[HOJA_NOVEDADES]
    ws_aud = wb[HOJA_AUDITORIA]
    personas = leer_personas(ws_base)
    fechas = leer_fechas(ws_base)
    mapa = {f: c for c, f in fechas}
    dirty = False

    novedades = leer_novedades(ws_nov)

    # 1. Celdas que quieren las novedades activas (la primera novedad manda).
    activas = []
    deseadas = {}
    conflictos = []
    for nov in novedades:
        if nov["estado"] not in ESTADOS_ACTIVOS or not nov["bloquea"]:
            continue
        persona = buscar_persona(personas, nov["persona_id"])
        if not persona:
            conflictos.append({
                "novedad_id": nov["id"],
                "persona_id": nov["persona_id"],
                "nombre": nov["nombre"],
                "fecha": nov["desde"],
                "actual": "",
                "motivo": "La persona ya no esta en Hoja1",
            })
            continue
        marca = {"LICENCIA": "LICENCIA", "LICENCIA P": "LICENCIA P",
                 "PAES": "PAES"}.get(nov["tipo"], "PERMISO")
        for f in rango_fechas(parse_fecha(nov["desde"]), parse_fecha(nov["hasta"])):
            clave = (persona["id"], f.isoformat())
            deseadas.setdefault(clave, (nov["id"], marca))
        activas.append((nov, persona, marca))

    # 2. Revisar la auditoria existente.
    auditoria_antes = leer_auditoria(ws_aud)
    auditoria = []
    for a in auditoria_antes:
        persona = buscar_persona(personas, a["persona_id"])
        col = mapa.get(parse_fecha(a["fecha"]))
        if not persona or not col:
            continue
        cell = ws_base.cell(persona["fila"], col)
        clave = (persona["id"], a["fecha"])
        if marca_celda(cell) != normalizar_marca_visual(a["nuevo"]):
            # El usuario cambio la celda a mano: no se pisa.
            continue
        dueno = deseadas.get(clave)
        if dueno and dueno[0] == a["id_novedad"]:
            if normalizar_marca_visual(a["nuevo"]) != dueno[1]:
                # Cambio el tipo de la novedad (PERMISO <-> LICENCIA).
                aplicar_marca(cell, dueno[1])
                a2 = dict(a)
                a2["nuevo"] = dueno[1]
                auditoria.append(a2)
                dirty = True
            else:
                auditoria.append(a)
            continue
        if dueno:
            # Otra novedad activa necesita la misma celda: se transfiere.
            a2 = dict(a)
            a2["id_novedad"] = dueno[0]
            if normalizar_marca_visual(a2["nuevo"]) != dueno[1]:
                aplicar_marca(cell, dueno[1])
                a2["nuevo"] = dueno[1]
                dirty = True
            auditoria.append(a2)
            continue
        # Ya no hay novedad activa que la necesite: se restaura.
        _restaurar_previo(cell, a["previo"], a.get("previo_color", ""))
        dirty = True

    # 3. Aplicar las novedades activas a las celdas vacias.
    for nov, persona, marca in activas:
        aplicada = False
        hubo_conflicto = False
        for f in rango_fechas(parse_fecha(nov["desde"]), parse_fecha(nov["hasta"])):
            col = mapa.get(f)
            if not col:
                conflictos.append({
                    "novedad_id": nov["id"],
                    "persona_id": nov["persona_id"],
                    "nombre": nov["nombre"],
                    "fecha": f.isoformat(),
                    "actual": "FUERA",
                    "motivo": "Esa fecha no existe en el rol",
                })
                hubo_conflicto = True
                continue
            cell = ws_base.cell(persona["fila"], col)
            actual = marca_celda(cell)
            if actual == marca or actual in (
                "PERMISO", "LICENCIA", "LICENCIA P", "F.U.", "ARRESTO",
                "P. ESPECIAL", "FRANCO", "UFEC", "ESTUDIANTES",
                "UFEK", "DESPLIEGUE", "PRE DESPLIEGUE",
            ):
                aplicada = True
                continue
            if actual == "":
                color_previo = _color_sig_str(cell)
                aplicar_marca(cell, marca)
                auditoria.append({
                    "id_novedad": nov["id"],
                    "run": persona["run"],
                    "nombre": persona["nombre"],
                    "fecha": f.isoformat(),
                    "previo": (previos or {}).get((persona["id"], f.isoformat()), ""),
                    "nuevo": marca,
                    "marca_tiempo": dt.datetime.now().strftime("%d-%m-%Y %H:%M:%S"),
                    "previo_color": color_previo,
                })
                aplicada = True
                dirty = True
                continue
            motivo = "Ya tiene guardia o Batuco ese dia" if actual in ("1", "BATUCO") else "Tiene otra marca en ese dia"
            conflictos.append({
                "novedad_id": nov["id"],
                "persona_id": nov["persona_id"],
                "nombre": nov["nombre"],
                "fecha": f.isoformat(),
                "actual": actual,
                "motivo": motivo,
            })
            hubo_conflicto = True
        valor = "SI" if aplicada and not hubo_conflicto else "NO"
        if _set_cell(ws_nov, nov["_fila"], 13, valor):
            dirty = True

    # 4. Novedades no activas: APLICADO = NO.
    for nov in novedades:
        if nov["estado"] not in ESTADOS_ACTIVOS or not nov["bloquea"]:
            if _set_cell(ws_nov, nov["_fila"], 13, "NO"):
                dirty = True

    # 5. Guardar la auditoria solo si cambio.
    vistos = set()
    limpia = []
    for a in auditoria:
        clave = (a.get("run"), a["fecha"])
        if clave in vistos:
            continue
        vistos.add(clave)
        limpia.append(a)
    firma_antes = [
        (a["id_novedad"], a["run"], a["fecha"], a["previo"], a["nuevo"])
        for a in auditoria_antes
    ]
    firma_despues = [
        (a["id_novedad"], a["run"], a["fecha"], a["previo"], a["nuevo"])
        for a in limpia
    ]
    if firma_antes != firma_despues:
        escribir_auditoria(ws_aud, limpia)
        dirty = True
    conflictos = conflictos + _conflictos_pendientes(wb)
    return conflictos, dirty


# ---------------------------------------------------------------------------
# CRUD de novedades
# ---------------------------------------------------------------------------

def _normalizar_payload(data, personas, ws_base=None):
    persona = buscar_persona(
        personas,
        data.get("persona_id") or data.get("run") or data.get("nombre"),
    )
    if not persona:
        raise AppError("Selecciona una persona valida.", "PERSONA")

    tipo = str(data.get("tipo") or "PERMISO").strip().upper()
    if tipo not in TIPOS:
        raise AppError("Tipo de novedad no valido.", "TIPO")

    estado = str(data.get("estado") or "PENDIENTE").strip().upper()
    if estado not in ESTADOS:
        raise AppError("Estado no valido.", "ESTADO")

    desde = parse_fecha(data.get("desde"))
    hasta = parse_fecha(data.get("hasta") or data.get("desde"))
    if not desde:
        raise AppError("Falta la fecha de inicio.", "FECHA")
    if not hasta:
        hasta = desde
    if hasta < desde:
        desde, hasta = hasta, desde
    if (hasta - desde).days > 370:
        raise AppError("El rango de fechas es demasiado largo.", "FECHA")

    dias_arresto = data.get("dias_arresto")
    try:
        dias_arresto = str(dias_arresto).strip() if dias_arresto is not None else ""
        dias_arresto = int(float(dias_arresto)) if dias_arresto else 0
    except (ValueError, TypeError):
        dias_arresto = 0
    if dias_arresto < 0:
        dias_arresto = 0
    if tipo == "ARRESTO" and dias_arresto > 0 and desde:
        # El Hasta se calcula: domingo en que se agotan los sábados/domingos franco
        if ws_base is not None:
            fechas = leer_fechas(ws_base)
            mapa = {f: c for c, f in fechas}
            fila_sol = persona["fila"]
        else:
            mapa = None
            fila_sol = None
        hasta_calculado = _hasta_arresto(desde, dias_arresto, ws_base, fila_sol, mapa)
        if hasta_calculado:
            hasta = hasta_calculado

    bloquea = data.get("bloquea")
    if bloquea is None:
        bloquea = BLOQUEA_DEFAULT[tipo]
    if isinstance(bloquea, str):
        bloquea = bloquea.strip().upper() in ("SI", "SÍ", "TRUE", "1", "X")
    else:
        bloquea = bool(bloquea)

    prioridad = str(data.get("prioridad") or "MEDIA").strip().upper()
    if prioridad not in PRIORIDADES:
        prioridad = "MEDIA"

    motivo = str(data.get("motivo") or "").strip()[:500]
    observaciones = str(data.get("observaciones") or "").strip()[:1000]

    comer = lambda k: bool(data.get(k))
    return {
        "persona_id": persona["id"],
        "run": persona["run"],
        "nombre": persona["nombre"],
        "tipo": tipo,
        "dias_arresto": dias_arresto,
        "desde": desde,
        "hasta": hasta,
        "motivo": motivo,
        "estado": estado,
        "bloquea": bloquea,
        "prioridad": prioridad,
        "observaciones": observaciones,
        "comer_desayuno": comer("comer_desayuno"),
        "comer_almuerzo": comer("comer_almuerzo"),
        "comer_cena": comer("comer_cena"),
    }


def _escribir_novedad(ws, fila, nov, id_, registrado):
    valores = [
        id_, nov["run"], nov["nombre"], nov["tipo"], nov["desde"], nov["hasta"],
        nov["motivo"], nov["estado"], "SI" if nov["bloquea"] else "NO",
        nov["prioridad"], registrado, nov["observaciones"], "",
        "SI" if nov.get("comer_desayuno") else "NO",
        "SI" if nov.get("comer_almuerzo") else "NO",
        "SI" if nov.get("comer_cena") else "NO",
        int(nov.get("dias_arresto") or 0) or "",
    ]
    for c, valor in enumerate(valores, start=1):
        cell = ws.cell(fila, c, valor)
        cell.border = BORDER
        if c in (5, 6):
            cell.number_format = "DD-MM-YYYY"
            cell.alignment = CENTER
        elif c in (1, 4, 8, 9, 10, 13, 14, 15, 16, 17):
            cell.alignment = CENTER
        else:
            cell.alignment = LEFT


def crear_novedad(data):
    with _LOCK:
        verificar_excel_cerrado()
        wb = cargar_wb()
        asegurar_hojas(wb)
        personas = leer_personas(wb[_base_ro(wb)])
        ws_base = wb[_base_ro(wb)]
        nov = _normalizar_payload(data, personas, ws_base)
        ws = wb[HOJA_NOVEDADES]
        fila = max(2, ws.max_row + 1)
        id_ = nuevo_id(ws)
        registrado = dt.datetime.now().strftime("%d-%m-%Y %H:%M")
        _escribir_novedad(ws, fila, nov, id_, registrado)
        conflictos, _ = reconciliar(wb)
        _auto_cumplida_arrestos(wb)
        guardar_wb(wb, "crear-novedad")
        # Sincronizar el sheet de aporcionamiento y pintar las comidas del último día
        try:
            apsoc_, _ = _asegurar_aporcionamiento(wb)
            _escribir_comidas_novedad(wb, nov["persona_id"], nov["desde"], nov["hasta"],
                                      bool(nov.get("comer_desayuno")), bool(nov.get("comer_almuerzo")),
                                      bool(nov.get("comer_cena")))
            guardar_wb(wb, "crear-novedad-aporcionamiento")
        except Exception as e:
            print(f"AVISO aporcionamiento: {e}")
        creada = next((n for n in leer_novedades(ws) if n["id"] == id_), None)
        return creada, conflictos


def actualizar_novedad(id_, data):
    with _LOCK:
        verificar_excel_cerrado()
        wb = cargar_wb()
        asegurar_hojas(wb)
        personas = leer_personas(wb[_base_ro(wb)])
        ws = wb[HOJA_NOVEDADES]
        fila = _fila_novedad(ws, id_)
        if not fila:
            raise AppError("No existe la novedad indicada.", "NO_ENCONTRADA", 404)
        registrado = str(ws.cell(fila, 11).value or "")
        nov = _normalizar_payload(data, personas)
        _escribir_novedad(ws, fila, nov, id_, registrado)
        conflictos, _ = reconciliar(wb)
        _auto_cumplida_arrestos(wb)
        guardar_wb(wb, "editar-novedad")
        # Sincronizar aporcionamiento: limpiar días anteriores y pintar el último con las comidas seleccionadas
        try:
            apsoc_, _ = _asegurar_aporcionamiento(wb)
            _escribir_comidas_novedad(wb, nov["persona_id"], nov["desde"], nov["hasta"],
                                      bool(nov.get("comer_desayuno")), bool(nov.get("comer_almuerzo")),
                                      bool(nov.get("comer_cena")))
            guardar_wb(wb, "editar-novedad-aporcionamiento")
        except Exception as e:
            print(f"AVISO aporcionamiento: {e}")
        actualizada = next((n for n in leer_novedades(ws) if n["id"] == id_), None)
        return actualizada, conflictos


def cambiar_estado(id_, estado):
    with _LOCK:
        verificar_excel_cerrado()
        estado = str(estado or "").strip().upper()
        if estado not in ESTADOS:
            raise AppError("Estado no valido.", "ESTADO")
        wb = cargar_wb()
        asegurar_hojas(wb)
        ws = wb[HOJA_NOVEDADES]
        fila = _fila_novedad(ws, id_)
        if not fila:
            raise AppError("No existe la novedad indicada.", "NO_ENCONTRADA", 404)
        ws.cell(fila, 8, estado).alignment = CENTER
        conflictos, _ = reconciliar(wb)
        _auto_cumplida_arrestos(wb)
        guardar_wb(wb, "estado-novedad")
        actualizada = next((n for n in leer_novedades(ws) if n["id"] == id_), None)
        return actualizada, conflictos


def calcular_candidatos_batuco(wb, persona_id_original, f, fechas, mapa, personas, estudiantes, excluir_ids=None):
    """Candidatos para reemplazar a UNA semana completa de Batuco (viernes a jueves).

    Un candidato sirve si:
      - no tiene marca en ninguno de los 7 dias de la semana;
      - no va la semana anterior ni la siguiente (serian mas de 7 dias corridos);
      - no esta en fuga;
      - toma menos puntos (menos carga = actua antes).
    """
    excluir_ids = excluir_ids or set()
    ws = wb[_base_ro(wb)]
    dow = f.weekday()
    v = f - dt.timedelta(days=(dow - 4) % 7) if dow >= 4 else f - dt.timedelta(days=dow + 3)
    semana_dias = [d for d in (v + dt.timedelta(days=k) for k in range(7)) if d in mapa]
    fuga = {i for i, p in enumerate(personas)
            for _, ff in fechas if marca_celda(ws.cell(p["fila"], mapa[ff])) == "FUGA"}

    def libre_en_semana(i):
        """El candidato puede tomar la semana de Batuco:

        sus servicios de esos dias se reubican (replaneo ligero), pero nadie
        con LICENCIA ni en fuga puede tomarla completa.
        """
        for d in semana_dias:
            col = mapa.get(d)
            if col is None:
                return False
            m = marca_celda(ws.cell(personas[i]["fila"], col))
            if m in MARCAS_BLOQUEAN or m == "MZS":
                return False
        return True

    def estuvo_semana(i, v_ref):
        dias = [d for d in (v_ref + dt.timedelta(days=k) for k in range(7)) if d in mapa]
        return any(marca_celda(ws.cell(personas[i]["fila"], mapa[d])) == "BATUCO"
                   for d in dias)

    cargas = calcular_carga(ws, fechas, personas)
    candidatos = []
    excluidos = []
    for i, p in enumerate(personas):
        pid = p["id"]
        if pid == persona_id_original:
            continue
        if pid in excluir_ids:
            excluidos.append({"nombre": p["nombre"], "run": p["run"],
                              "motivo": "Tiene una solicitud pendiente de aprobar esa semana"})
            continue
        if i in fuga:
            excluidos.append({"nombre": p["nombre"], "run": p["run"],
                              "motivo": "Esta en fuga: no esta disponible"})
            continue
        if not libre_en_semana(i):
            excluidos.append({"nombre": p["nombre"], "run": p["run"],
                              "motivo": "Tiene marca en alguno de los 7 dias de la semana"})
            continue
        if estuvo_semana(i, v - dt.timedelta(days=7)) or estuvo_semana(i, v + dt.timedelta(days=7)):
            excluidos.append({"nombre": p["nombre"], "run": p["run"],
                              "motivo": "Va la semana anterior o la siguiente (mas de 7 dias corridos)"})
            continue
        carga = cargas.get(pid, {})
        puntos = carga.get("puntos", 0)
        candidatos.append({
            "id": pid,
            "nombre": p["nombre"],
            "run": p["run"],
            "grado": p["grado"],
            "puntos": puntos,
            "puntos_orden": puntos,
            "hizo_guardia_ayer": False,
        })

    candidatos.sort(key=lambda c: (c["puntos_orden"], normalizar(c["nombre"])))
    v_iso = v.isoformat()
    semana = {
        "viernes": v_iso,
        "desde": semana_dias[0].isoformat() if semana_dias else v_iso,
        "hasta": semana_dias[-1].isoformat() if semana_dias else v_iso,
        "dias": len(semana_dias),
    }
    return {"candidatos": candidatos, "excluidos": excluidos, "semana": semana}


def api_conflictos_reemplazo_candidatos(novedad_id, fecha_iso):
    """Calcula candidatos para reemplazar la guardia de una novedad en una fecha."""
    with _LOCK:
        verificar_excel_cerrado()
        f = parse_fecha(fecha_iso)
        if not f:
            raise AppError("Fecha no valida.", "FECHA")
        wb = cargar_wb()
        asegurar_hojas(wb)
        ws_nov = wb[HOJA_NOVEDADES]
        fila = _fila_novedad(ws_nov, novedad_id)
        if not fila:
            raise AppError("No existe la novedad indicada.", "NO_ENCONTRADA", 404)

        run = str(ws_nov.cell(fila, 2).value or "").strip()
        nombre = str(ws_nov.cell(fila, 3).value or "").strip()
        personas = leer_personas(wb[_base_ro(wb)])
        fechas = leer_fechas(wb[_base_ro(wb)])
        mapa = {ff: c for c, ff in fechas}
        estudiantes = condicionales(wb)

        pid = persona_id(run, nombre)
        persona_orig = buscar_persona(personas, pid)
        actual = None
        if persona_orig:
            col_o = mapa.get(f)
            if col_o:
                c_o = wb[_base_ro(wb)].cell(persona_orig["fila"], col_o)
                if not isinstance(c_o, MergedCell):
                    actual = marca_celda(c_o)

        if actual == "BATUCO":
            dow = f.weekday()
            v = f - dt.timedelta(days=(dow - 4) % 7) if dow >= 4 else f - dt.timedelta(days=dow + 3)
            dias_semana = [v + dt.timedelta(days=k) for k in range(7)]
            excluir = _ids_pendientes_bloqueantes(wb, dias_semana)
            res = calcular_candidatos_batuco(
                wb, pid, f, fechas, mapa, personas, estudiantes, excluir_ids=excluir
            )
        else:
            excluir = _ids_pendientes_bloqueantes(wb, [f])
            res = calcular_candidatos_reemplazo(
                wb, pid, fecha_iso, fechas, mapa, personas, estudiantes, excluir_ids=excluir
            )
        res["novedad_id"] = novedad_id
        res["fecha"] = fecha_iso
        res["actual"] = actual
        res["persona_original"] = {"id": pid, "run": run, "nombre": nombre}
        return res


def aplicar_reemplazo(novedad_id, fecha_iso, reemplazo_id):
    """Aplica un reemplazo de guardia:
    - Quita el '1' del soldado original en esa fecha
    - Pone '1' al soldado reemplazante en esa fecha
    - Registra ambos cambios en MARCAS_APP
    """
    with _LOCK:
        verificar_excel_cerrado()
        f = parse_fecha(fecha_iso)
        if not f:
            raise AppError("Fecha no valida.", "FECHA")
        wb = cargar_wb()
        asegurar_hojas(wb)
        ws_base = wb[_base_ro(wb)]
        ws_nov = wb[HOJA_NOVEDADES]
        ws_aud = wb[HOJA_AUDITORIA]
        personas = leer_personas(ws_base)
        fechas = leer_fechas(ws_base)
        mapa = {ff: c for c, ff in fechas}
        estudiantes = condicionales(wb)

        # Validar novedad
        fila_nov = _fila_novedad(ws_nov, novedad_id)
        if not fila_nov:
            raise AppError("No existe la novedad indicada.", "NO_ENCONTRADA", 404)
        run_orig = str(ws_nov.cell(fila_nov, 2).value or "").strip()
        nombre_orig = str(ws_nov.cell(fila_nov, 3).value or "").strip()
        persona_orig = buscar_persona(personas, persona_id(run_orig, nombre_orig))
        if not persona_orig:
            raise AppError("La persona original no esta en Hoja1.", "PERSONA")

        # Validar reemplazante
        persona_reemp = buscar_persona(personas, reemplazo_id)
        if not persona_reemp:
            raise AppError("El soldado reemplazante no existe.", "PERSONA")

        col = mapa.get(f)
        if not col:
            raise AppError("Esa fecha no existe en el rol.", "FECHA")

        # Detectar la marca actual del original ese dia
        cell_orig = ws_base.cell(persona_orig["fila"], col)
        if isinstance(cell_orig, MergedCell):
            raise AppError(
                "La celda del soldado original esta combinada y no se puede modificar.",
                "CELDA_COMBINADA",
                409,
            )
        actual_orig = normalizar_marca(cell_orig.value)
        ahora = dt.datetime.now().strftime("%d-%m-%Y %H:%M:%S")
        fecha_iso_f = f.isoformat()

        # ------------------------------------------------------------------
        # Rama BATUCO: reemplazo de TODA la semana (viernes a jueves).
        # Delega al motor de sugerencias: saca al original y su semana queda
        # con el reemplazo elegido, con replan de guardias/emergencias.
        # ------------------------------------------------------------------
        if actual_orig == "BATUCO":
            dow = f.weekday()
            v = f - dt.timedelta(days=(dow - 4) % 7) if dow >= 4 else f - dt.timedelta(days=dow + 3)
            semana_dias = [d for d in (v + dt.timedelta(days=k) for k in range(7)) if d in mapa]
            if not semana_dias:
                raise AppError("La semana de Batuco no existe en el rol.", "FECHA", 422)

            fila_nov_tipo = str(ws_nov.cell(fila_nov, 4).value or "LICENCIA").strip().upper()
            marca_nov = {"LICENCIA": "LICENCIA", "LICENCIA P": "LICENCIA P"}.get(fila_nov_tipo, "PERMISO")
            if marca_nov not in ("LICENCIA", "LICENCIA P", "PERMISO"):
                marca_nov = "LICENCIA"

            respaldo = str(backup("antes-reemplazo-batuco"))

            # Pre-paso: marcar la novedad en las celdas de la semana del original
            # (guardandia, emergencia o BATUCO) para que el motor respete el relevo.
            auditoria_nueva = []
            for d in semana_dias:
                col_d = mapa.get(d)
                if col_d is None:
                    continue
                c_o = ws_base.cell(persona_orig["fila"], col_d)
                if isinstance(c_o, MergedCell):
                    continue
                m_o = marca_celda(c_o)
                if m_o == marca_nov:
                    continue
                c_o.value = None
                c_o.fill = PatternFill(fill_type=None)
                c_o.font = Font(color="000000")
                aplicar_marca(c_o, marca_nov)
                auditoria_nueva.append({
                    "id_novedad": novedad_id,
                    "run": persona_orig["run"],
                    "nombre": persona_orig["nombre"],
                    "fecha": d.isoformat(),
                    "previo": m_o,
                    "nuevo": marca_nov,
                    "marca_tiempo": ahora,
                })
            guardar_wb(wb, "reemplazo-batuco-novedad")

            total_antes = len(_leer_semana_batuco(v))
            import tempfile
            fd, ruta = tempfile.mkstemp(suffix=".json", prefix="reemplazo_batuco_")
            try:
                with os.fdopen(fd, "w", encoding="utf-8") as fh:
                    json.dump({
                        "tipo": "batuco",
                        "persona": persona_orig["nombre"],
                        "viernes": v.isoformat(),
                        "reemplazo": persona_reemp["nombre"],
                        "marca": marca_nov,
                    }, fh, ensure_ascii=False)
                args = ["--json", "--modo", "sugerencia", "--cambios-json", ruta, "--aplicar"]
                resultado = _script_json("rol_plan.py", args)
            finally:
                try:
                    os.unlink(ruta)
                except OSError:
                    pass
            if not resultado.get("ok"):
                raise AppError(resultado.get("error") or "No se pudo aplicar el reemplazo de Batuco.",
                               "BATUCO", 422)
            total_despues = len(_leer_semana_batuco(v))

            # El motor ya escribio el Excel: recargarlo para no pisar nada
            # y solo marcar la novedad como aplicada.
            wb = cargar_wb()
            ws_nov = wb[HOJA_NOVEDADES]
            fila_nov = _fila_novedad(ws_nov, novedad_id)
            if fila_nov and ws_nov.cell(fila_nov, 13).value not in ("SI",):
                ws_nov.cell(fila_nov, 13, "SI")
            ws_aud = wb[HOJA_AUDITORIA]
            auditoria_existente = leer_auditoria(ws_aud)
            todas_aud = auditoria_existente + auditoria_nueva
            escribir_auditoria(ws_aud, todas_aud)
            guardar_wb(wb, "reemplazo-batuco")
            return {
                "ok": True,
                "tipo": "BATUCO",
                "novedad_id": novedad_id,
                "fecha": f.isoformat(),
                "semana": {
                    "viernes": v.isoformat(),
                    "desde": semana_dias[0].isoformat(),
                    "hasta": semana_dias[-1].isoformat(),
                    "total_antes": total_antes,
                    "total_despues": total_despues,
                },
                "original": {"id": persona_orig["id"], "run": persona_orig["run"],
                             "nombre": persona_orig["nombre"]},
                "reemplazo": {"id": persona_reemp["id"], "run": persona_reemp["run"],
                              "nombre": persona_reemp["nombre"]},
                "respaldo": respaldo,
                "respaldo_motor": resultado.get("respaldo"),
                "movido": resultado.get("resumen", {}),
            }

        if actual_orig not in ("1", "EMERGENCIA"):
            raise AppError(
                "El conflicto de esa fecha no corresponde a un servicio (guardia o emergencia) ni a Batuco.",
                "NO_REEMPLAZABLE",
                409,
            )
        marca = actual_orig

        # Verificar que el reemplazante este disponible
        cell_reemp = ws_base.cell(persona_reemp["fila"], col)
        if isinstance(cell_reemp, MergedCell):
            raise AppError(
                "La celda del reemplazante esta combinada y no se puede modificar. Elija otro soldado.",
                "CELDA_COMBINADA",
                409,
            )
        actual_reemp = marca_celda(cell_reemp)
        if actual_reemp in (MARCAS_OCUPAN | {"EMERGENCIA"}):
            raise AppError(
                "El reemplazante no esta disponible ese dia.",
                "NO_DISPONIBLE",
                409,
            )

        auditoria_nueva = [
            {
                "id_novedad": novedad_id,
                "run": persona_orig["run"],
                "nombre": persona_orig["nombre"],
                "fecha": fecha_iso_f,
                "previo": marca,
                "nuevo": "",
                "marca_tiempo": ahora,
            },
            {
                "id_novedad": novedad_id,
                "run": persona_reemp["run"],
                "nombre": persona_reemp["nombre"],
                "fecha": fecha_iso_f,
                "previo": "",
                "nuevo": marca,
                "marca_tiempo": ahora,
            },
        ]

        # Aplicar cambios en Hoja1
        cell_orig.value = None
        cell_orig.fill = PatternFill(fill_type=None)
        cell_orig.font = Font(color="000000")
        aplicar_marca(cell_reemp, marca)

        # Leer auditoria existente y agregar las nuevas entradas
        auditoria_existente = leer_auditoria(ws_aud)
        # Filtrar entradas que ya no sean relevantes para esta celda (por si acaso)
        # Agregar las nuevas
        todas_aud = auditoria_existente + auditoria_nueva

        # Escribir auditoria completa
        escribir_auditoria(ws_aud, todas_aud)

        # Marcar la novedad como aplicada si estaba pendiente
        if ws_nov.cell(fila_nov, 13).value not in ("SI",):
            ws_nov.cell(fila_nov, 13, "SI")
        _auto_cumplida_arrestos(wb)
        guardar_wb(wb, "reemplazo-servicio")

        return {
            "ok": True,
            "tipo": marca,
            "novedad_id": novedad_id,
            "fecha": fecha_iso_f,
            "original": {
                "id": persona_orig["id"],
                "run": persona_orig["run"],
                "nombre": persona_orig["nombre"],
            },
            "reemplazo": {
                "id": persona_reemp["id"],
                "run": persona_reemp["run"],
                "nombre": persona_reemp["nombre"],
                "grado": persona_reemp["grado"],
            },
            "auditoria": auditoria_nueva,
        }


def eliminar_novedad(id_):
    with _LOCK:
        verificar_excel_cerrado()
        wb = cargar_wb()
        asegurar_hojas(wb)
        ws = wb[HOJA_NOVEDADES]
        fila = _fila_novedad(ws, id_)
        if not fila:
            raise AppError("No existe la novedad indicada.", "NO_ENCONTRADA", 404)
        ws.delete_rows(fila, 1)
        conflictos, _ = reconciliar(wb)
        _auto_cumplida_arrestos(wb)
        guardar_wb(wb, "eliminar-novedad")
        return conflictos


def resolver_conflicto(id_, fecha):
    with _LOCK:
        verificar_excel_cerrado()
        f = parse_fecha(fecha)
        if not f:
            raise AppError("Fecha no valida.", "FECHA")
        wb = cargar_wb()
        asegurar_hojas(wb)
        ws_base = wb[_base_ro(wb)]
        personas = leer_personas(ws_base)
        fechas = leer_fechas(ws_base)
        mapa = {ff: c for c, ff in fechas}
        ws_nov = wb[HOJA_NOVEDADES]
        fila = _fila_novedad(ws_nov, id_)
        if not fila:
            raise AppError("No existe la novedad indicada.", "NO_ENCONTRADA", 404)
        run = str(ws_nov.cell(fila, 2).value or "").strip()
        nombre = str(ws_nov.cell(fila, 3).value or "").strip()
        persona = buscar_persona(personas, persona_id(run, nombre))
        if not persona:
            raise AppError("La persona no esta en Hoja1.", "PERSONA")
        col = mapa.get(f)
        if not col:
            raise AppError("Esa fecha no existe en el rol.", "FECHA")
        cell = ws_base.cell(persona["fila"], col)
        actual = normalizar_marca(cell.value)
        if actual == "BATUCO":
            raise AppError(
                "Esa persona esta en Batuco esa semana. Usa 'Poner reemplazo en Batuco' "
                "para cambiar a alguien por la semana completa.",
                "BATUCO",
                409,
            )
        if actual not in ("1", "EMERGENCIA"):
            raise AppError("Esa celda ya no tiene guardia (1) ni emergencia.", "SIN_CONFLICTO", 409)
        cell.value = None
        cell.fill = PatternFill(fill_type=None)
        cell.font = Font(color="000000")
        conflictos, _ = reconciliar(
            wb,
            previos={(persona_id(run, nombre), f.isoformat()): actual},
        )
        guardar_wb(wb, "quitar-svc")
        return conflictos


# ---------------------------------------------------------------------------
# Consultas para la interfaz
# ---------------------------------------------------------------------------

DIAS_SEMANA = ["LUN", "MAR", "MIE", "JUE", "VIE", "SAB", "DOM"]
MESES_NOMBRE = [
    "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
    "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE",
]


def _calcular_conflictos(wb):
    ws_base = wb[_base_ro(wb)]
    personas = leer_personas(ws_base)
    fechas = leer_fechas(ws_base)
    mapa = {f: c for c, f in fechas}
    # Para una novedad que bloquea (permiso / licencia), solo es conflicto una
    # celda con servicio real: guardia, emergencia, Batuco, MZS o Fuga.
    # LICENCIA y PERMISO son compatibles con la novedad: no son conflictos.
    INCOMPATIBLES = ("1", "EMERGENCIA", "BATUCO", "MZS", "FUGA")
    conflictos = []
    for nov in leer_novedades(wb[HOJA_NOVEDADES] if HOJA_NOVEDADES in wb.sheetnames else None):
        if nov["estado"] not in ESTADOS_ACTIVOS or not nov["bloquea"]:
            continue
        persona = buscar_persona(personas, nov["persona_id"])
        if not persona:
            continue
        for f in rango_fechas(parse_fecha(nov["desde"]), parse_fecha(nov["hasta"])):
            col = mapa.get(f)
            if not col:
                conflictos.append({
                    "novedad_id": nov["id"],
                    "persona_id": nov["persona_id"],
                    "nombre": nov["nombre"],
                    "fecha": f.isoformat(),
                    "actual": "FUERA",
                    "motivo": "Esa fecha no existe en el rol",
                })
                continue
            actual = marca_celda(ws_base.cell(persona["fila"], col))
            if actual in INCOMPATIBLES:
                conflictos.append({
                    "novedad_id": nov["id"],
                    "persona_id": nov["persona_id"],
                    "nombre": nov["nombre"],
                    "fecha": f.isoformat(),
                    "actual": actual,
                    "motivo": "Ya tiene guardia, Batuco u otro servicio ese dia",
                })
    return conflictos


def _ids_pendientes_bloqueantes(wb, dias):
    """IDs de soldados con una novedad PENDIENTE que bloquea y cubre alguno de `dias`."""
    ws_nov = wb[HOJA_NOVEDADES] if HOJA_NOVEDADES in wb.sheetnames else None
    if ws_nov is None:
        return set()
    dias = set(dias)
    ids = set()
    for nov in leer_novedades(ws_nov):
        if nov["estado"] != "PENDIENTE" or not nov["bloquea"]:
            continue
        desde = parse_fecha(nov["desde"])
        hasta = parse_fecha(nov["hasta"]) or desde
        if not desde:
            continue
        for f in rango_fechas(desde, hasta):
            if f in dias:
                ids.add(nov["persona_id"])
                break
    return ids


def _conflictos_pendientes(wb):
    """Conflictos de novedades PENDIENTES de aprobar (solo deteccion; NO pinta marcas).

    Una novedad pendiente que bloquea cruza servicio (guardia/emergencia/Batuco/MZS/Fuga)
    debe aparecer como conflicto para que se pueda reemplazar aunque no este aprobada.
    """
    INCOMPATIBLES = ("1", "EMERGENCIA", "BATUCO", "MZS", "FUGA")
    ws_base = wb[_base_ro(wb)]
    personas = leer_personas(ws_base)
    fechas = leer_fechas(ws_base)
    mapa = {f: c for c, f in fechas}
    conflictos = []
    ws_nov = wb[HOJA_NOVEDADES] if HOJA_NOVEDADES in wb.sheetnames else None
    if ws_nov is None:
        return conflictos
    for nov in leer_novedades(ws_nov):
        if nov["estado"] != "PENDIENTE" or not nov["bloquea"]:
            continue
        persona = buscar_persona(personas, nov["persona_id"])
        if not persona:
            continue
        for f in rango_fechas(parse_fecha(nov["desde"]), parse_fecha(nov["hasta"])):
            col = mapa.get(f)
            if not col:
                continue
            actual = marca_celda(ws_base.cell(persona["fila"], col))
            if actual in INCOMPATIBLES:
                conflictos.append({
                    "novedad_id": nov["id"],
                    "persona_id": nov["persona_id"],
                    "nombre": nov["nombre"],
                    "fecha": f.isoformat(),
                    "actual": actual,
                    "motivo": "Pendiente de aprobar y toca servicio ese dia",
                    "pendiente": True,
                })
    return conflictos


def api_estado():
    p = ruta_excel()
    if not p.exists():
        return {
            "ok": False,
            "codigo": "SIN_ROL",
            "error": (
                "No encontre ROL GUARDIAS SLC.xlsx en esta carpeta. "
                "Copia el archivo y vuelve a cargar la pagina."
            ),
            "excel": str(p),
            "hoy": dt.date.today().isoformat(),
        }
    wb = cargar_wb()
    if _base_ro(wb) not in wb.sheetnames:
        raise AppError("El Excel no tiene la hoja Hoja1.", "SIN_HOJA1", 409)
    ws = wb[_base_ro(wb)]
    personas = leer_personas(ws)
    fechas = leer_fechas(ws)
    estudiantes = condicionales(wb)
    novedades = leer_novedades(wb[HOJA_NOVEDADES] if HOJA_NOVEDADES in wb.sheetnames else None)
    return {
        "ok": True,
        "excel": str(p),
        "excel_nombre": p.name,
        "sheets": wb.sheetnames,
        "personas": len(personas),
        "estudiantes": len(estudiantes),
        "novedades": len(novedades),
        "fechas": {
            "desde": fechas[0][1].isoformat() if fechas else "",
            "hasta": fechas[-1][1].isoformat() if fechas else "",
            "total": len(fechas),
        },
        "hoja_base": _base_ro(wb),
        "hoy": dt.date.today().isoformat(),
        "version": "1.0",
        "excel_modificado_afuera": _excel_modificado_afuera(),
    }


_PANEL_CACHE = {}


def api_panel_estadisticas():
    """Estadísticas globales del rol para el panel principal (una sola llamada)."""
    with _LOCK:
        try:
            ruta = ruta_excel()
            clave = (str(ruta), os.path.getmtime(str(ruta)))
        except Exception:
            clave = None
        if clave and clave in _PANEL_CACHE:
            return copy.deepcopy(_PANEL_CACHE[clave])

        wb = cargar_wb(data_only=True)
        ws = wb[detectar_hoja_base(wb)]
        personas = leer_personas(ws)
        fechas = leer_fechas(ws)
        mapa = {f: c for c, f in fechas}
        celdas = ws._cells

        def marca(p, f):
            c = mapa.get(f)
            if c is None:
                return ""
            cel = celdas.get((p["fila"], c))
            return marca_celda(cel) if cel is not None else ""

        promo_por_run, anios = _promos_clan(ws)
        hoy = dt.date.today()
        fechas_ord = [f for c, f in fechas]

        carga = {p["id"]: {"guardias": 0, "emergencias": 0, "batuco": 0,
                           "franco": 0, "ultima_guardia": None} for p in personas}
        calor = []
        for f in fechas_ord:
            g = e = b = fr = 0
            for p in personas:
                m = marca(p, f)
                if m == "1":
                    g += 1
                    carga[p["id"]]["guardias"] += 1
                    carga[p["id"]]["ultima_guardia"] = f
                elif m == "EMERGENCIA":
                    e += 1
                    carga[p["id"]]["emergencias"] += 1
                elif m == "BATUCO":
                    b += 1
                    carga[p["id"]]["batuco"] += 1
                elif m == "FRANCO":
                    fr += 1
                    carga[p["id"]]["franco"] += 1
            calor.append({"fecha": f.isoformat(), "guardias": g, "emergencias": e,
                          "batuco": b, "franco": fr})

        dias_completos = sum(1 for x in calor
                             if x["guardias"] == 6 and x["emergencias"] == 6)
        desde_hoy = [x for x in calor if x["fecha"] >= hoy.isoformat()]
        completos_desde_hoy = sum(1 for x in desde_hoy
                                  if x["guardias"] == 6 and x["emergencias"] == 6)

        # Rachas de FRANCO por persona → ventanas de descanso y posibles conflictos
        ventanas = {}
        violaciones = []
        for p in personas:
            dias_f = [f for f in fechas_ord if marca(p, f) == "FRANCO"]
            rachas = []
            for f in dias_f:
                if rachas and (f - rachas[-1][-1]).days == 1:
                    rachas[-1].append(f)
                else:
                    rachas.append([f])
            for racha in rachas:
                if len(racha) < 2:
                    continue
                ini, fin = racha[0], racha[-1]
                sv = sum(1 for f in racha
                         if marca(p, f) in ("1", "EMERGENCIA"))
                if sv:
                    violaciones.append({
                        "nombre": p["nombre"], "desde": ini.isoformat(),
                        "hasta": fin.isoformat(), "servicios": sv,
                    })
                if len(racha) >= 4:
                    v = ventanas.setdefault(ini.isoformat(), {
                        "desde": ini.isoformat(), "hasta": fin.isoformat(),
                        "personas": 0, "dias": len(racha), "servicios": 0,
                    })
                    v["personas"] += 1
                    v["servicios"] += sv

        # Semanas de Batuco (viernes de referencia)
        vistos = set()
        semanas_batuco = []
        for f in fechas_ord:
            if not any(marca(p, f) == "BATUCO" for p in personas):
                continue
            v = viernes_semana(f)
            if v in vistos:
                continue
            vistos.add(v)
            cant = sum(1 for p in personas
                       if any(marca(p, v + dt.timedelta(days=k)) == "BATUCO"
                              for k in range(7)))
            semanas_batuco.append({"viernes": v.isoformat(), "cantidad": cant})

        # Control de permisos post-Batuco de los SOLDADOS NUEVOS a la fecha
        # de hoy. Quien hoy está de permiso YA cumplió su Batuco: no debe
        # volver hasta que todos los nuevos hayan ido una vez.
        promo_nueva = anios[-1] if anios else None
        con_permiso_hoy = []
        pendientes_permiso = []
        repetidos_permiso = []
        for p in personas:
            promo = promo_por_run.get(normalizar_run(p.get("run")))
            if promo_nueva is not None and promo != promo_nueva:
                continue
            item = {"nombre": p["nombre"], "run": p.get("run", "")}
            if marca(p, hoy) in ("FRANCO", "PERMISO", "PAES"):
                futuras = sorted(v.isoformat() for v in vistos
                                 if v > hoy and any(
                                     marca(p, v + dt.timedelta(days=k)) == "BATUCO"
                                     for k in range(7)))
                con_permiso_hoy.append(item)
                if futuras:
                    repetidos_permiso.append(dict(item, batuco_futuro=futuras))
            else:
                item["estado"] = marca(p, hoy) or "DISPONIBLE"
                pendientes_permiso.append(item)

        # Emergencia de un dia que fue guardia el anterior (soldado "saliente").
        # Aplica TODOS los dias, incluido el fin de semana (vie/sab/dom).
        salientes = []
        for f in fechas_ord:
            if f < hoy:
                continue
            ant = f - dt.timedelta(days=1)
            g_ayer = {p["nombre"] for p in personas
                      if marca(p, ant) == "1"}
            for p in personas:
                if marca(p, f) == "EMERGENCIA" and p["nombre"] in g_ayer:
                    salientes.append({"nombre": p["nombre"],
                                      "fecha": f.isoformat()})

        # Novedades vigentes hoy
        novedades_vigentes = {}
        if HOJA_NOVEDADES in wb.sheetnames:
            wsn = wb[HOJA_NOVEDADES]
            for r in range(2, wsn.max_row + 1):
                tipo = str(wsn.cell(r, 4).value or "").strip().upper()
                estado = str(wsn.cell(r, 8).value or "").strip().upper()
                if not tipo or estado in ("ANULADA", "RECHAZADA"):
                    continue
                d = wsn.cell(r, 5).value
                h = wsn.cell(r, 6).value
                d = d.date() if isinstance(d, dt.datetime) else d
                h = (h.date() if isinstance(h, dt.datetime) else h) or dt.date.max
                if d and d <= hoy <= h:
                    novedades_vigentes[tipo] = novedades_vigentes.get(tipo, 0) + 1

        # Desglose por promoción
        promociones = []
        for anio in anios:
            ids = {p["id"] for p in personas
                   if promo_por_run.get(normalizar_run(p["run"])) == anio}
            promociones.append({
                "anio": anio,
                "grupo": ("antiguos" if anio == anios[0] else "nuevos"),
                "cantidad": len(ids),
                "franco_hoy": sum(1 for p in personas
                                  if p["id"] in ids and marca(p, hoy) == "FRANCO"),
                "batuco_hoy": sum(1 for p in personas
                                  if p["id"] in ids and marca(p, hoy) == "BATUCO"),
            })

        # Carga por soldado
        carga_lista = []
        for p in personas:
            c = carga[p["id"]]
            ult = c["ultima_guardia"]
            descanso = (hoy - ult).days if ult else None
            carga_lista.append({
                "nombre": p["nombre"],
                "guardias": c["guardias"], "emergencias": c["emergencias"],
                "batuco": c["batuco"], "franco": c["franco"],
                "descanso": descanso,
                "total": c["guardias"] + c["emergencias"],
            })
        carga_lista.sort(key=lambda x: -x["total"])

        ap = api_aporcionamiento(hoy.isoformat())
        hoy_stats = {
            "fecha": hoy.isoformat(),
            "guardias": next((x["guardias"] for x in calor if x["fecha"] == hoy.isoformat()), 0),
            "emergencias": next((x["emergencias"] for x in calor if x["fecha"] == hoy.isoformat()), 0),
            "franco": next((x["franco"] for x in calor if x["fecha"] == hoy.isoformat()), 0),
            "batuco": next((x["batuco"] for x in calor if x["fecha"] == hoy.isoformat()), 0),
            "desayuno": ap.get("desayuno", {}).get("total", 0),
            "almuerzo": ap.get("almuerzo", {}).get("total", 0),
            "cena": ap.get("cena", {}).get("total", 0),
            "raciones_por_cuartel": ap.get("desglose", {}),
        }

        try:
            candados = len(cargar_ajustes_manuales())
        except Exception:
            candados = 0

        resp = {
            "ok": True,
            "hoy": hoy_stats,
            "resumen": {
                "personas": len(personas),
                "dias": len(fechas_ord),
                "desde": fechas_ord[0].isoformat() if fechas_ord else "",
                "hasta": fechas_ord[-1].isoformat() if fechas_ord else "",
                "dias_completos": completos_desde_hoy,
                "dias_desde_hoy": len(desde_hoy),
                "cobertura_pct": round(100 * completos_desde_hoy / len(desde_hoy), 1) if desde_hoy else 0,
                "dias_completos_totales": dias_completos,
            },
            "cobertura": {
                "dias_completos": completos_desde_hoy,
                "dias_totales": len(desde_hoy),
                "dias_incompletos": len(desde_hoy) - completos_desde_hoy,
                "dias_completos_historicos": dias_completos,
                "dias_totales_historicos": len(fechas_ord),
                "franco_con_servicio": len(violaciones),
                "detalle_violaciones": violaciones[:12],
                "emergencia_tras_guardia": len(salientes),
                "detalle_salientes": salientes[:12],
            },
            "calor": calor,
            "batuco": {"semanas": semanas_batuco, "total_semanas": len(semanas_batuco)},
            "permisos_nuevos": {
                "fecha": hoy.isoformat(),
                "promocion": promo_nueva,
                "con_permiso": len(con_permiso_hoy),
                "pendientes": len(pendientes_permiso),
                "repetidos": len(repetidos_permiso),
                "lista_con_permiso": sorted(con_permiso_hoy, key=lambda x: x["nombre"]),
                "lista_pendientes": sorted(pendientes_permiso, key=lambda x: x["nombre"]),
                "lista_repetidos": sorted(repetidos_permiso, key=lambda x: x["nombre"]),
            },
            "franco_post": {
                "ventanas": sorted(ventanas.values(), key=lambda v: v["desde"]),
                "total_ventanas": len(ventanas),
                "total_asignaciones": sum(v["personas"] for v in ventanas.values()),
                "total_celdas": sum(x["franco"] for x in calor),
            },
            "promociones": promociones,
            "carga": {"top": carga_lista[:10],
                      "promedio_guardias": round(sum(c["guardias"] for c in carga.values()) / len(personas), 1) if personas else 0},
            "novedades_vigentes": novedades_vigentes,
            "candados": candados,
        }
        wb.close()
        if clave:
            _PANEL_CACHE[clave] = copy.deepcopy(resp)
        return resp


def api_panel_mejoras():
    """Datos para las mejoras visuales del panel. SOLO LECTURA."""
    with _LOCK:
        wb = cargar_wb(data_only=True)
        if _base_ro(wb) not in wb.sheetnames:
            raise AppError("El Excel no tiene la hoja del rol.", "SIN_HOJA", 409)
        ws = wb[_base_ro(wb)]
        personas = leer_personas(ws)
        fechas = leer_fechas(ws)
        hoy = dt.date.today()
        desde = min((f.date() if isinstance(f, dt.datetime) else f)
                    for _, f in fechas)
        hasta = max((f.date() if isinstance(f, dt.datetime) else f)
                    for _, f in fechas)

        def mm(r, f):
            c = {ff: cc for cc, ff in fechas}.get(f)
            return marca_celda(ws.cell(r["fila"], c)) if c else ""

        # --- 1) Salud del rol (8 chequeos) ---
        def vies(d):
            wd = d.weekday()
            return d - dt.timedelta(days=wd - 4) if wd >= 4 else d - dt.timedelta(days=wd + 3)

        desde_check = hoy
        dias = sorted({f.date() if isinstance(f, dt.datetime) else f for _, f in fechas
                       if (f.date() if isinstance(f, dt.datetime) else f) >= desde_check})
        chequeos = []

        malos = [d for d in dias
                 if sum(1 for p in personas if mm(p, d) == "1") != 6
                 or sum(1 for p in personas if mm(p, d) == "EMERGENCIA") != 6]
        chequeos.append({"nombre": "Cobertura 6+6 diaria", "ok": not malos,
                         "detalle": f"{len(malos)} días incompletos"})

        viol48 = []
        for p in personas:
            gs = [d for d in dias if mm(p, d) == "1"]
            for a, b in zip(gs, gs[1:]):
                if (b - a).days < 3 and not ((b - a).days == 2 and a.weekday() in (4, 5)):
                    viol48.append((p["nombre"], a.isoformat(), b.isoformat()))
        chequeos.append({"nombre": "Descanso 48 h entre guardias", "ok": not viol48,
                         "detalle": f"{len(viol48)} violaciones"})

        sal = []
        for d in dias:
            ayer = d - dt.timedelta(days=1)
            ayer_guard = {p["id"] for p in personas if mm(p, ayer) == "1"}
            for p in personas:
                if p["id"] in ayer_guard and mm(p, d) == "EMERGENCIA":
                    sal.append((p["nombre"], d.isoformat()))
        chequeos.append({"nombre": "Sin salientes (guardia→emergencia)", "ok": not sal,
                         "detalle": f"{len(sal)} salientes"})

        semanas = defaultdict(set)
        for p in personas:
            for d in dias:
                if mm(p, d) == "BATUCO":
                    semanas[vies(d)].add(p["id"])
        malas = [v.isoformat() for v, ids in semanas.items() if len(ids) != 16]
        chequeos.append({"nombre": "Batuco 16 por semana", "ok": not malas,
                         "detalle": f"{len(malas)} semanas fuera de 16"})

        bserv = []
        for p in personas:
            for d in dias:
                if mm(p, d) in ("1", "EMERGENCIA"):
                    v = vies(d)
                    if any(mm(p, v + dt.timedelta(days=k)) == "BATUCO" for k in range(7)):
                        bserv.append(p["nombre"]); break
        chequeos.append({"nombre": "Batuco sin servicios", "ok": not bserv,
                         "detalle": f"{len(set(bserv))} soldados"})

        fserv = [(p["nombre"], d.isoformat()) for p in personas for d in dias
                 if mm(p, d) == "FRANCO" and mm(p, d) in ("1", "EMERGENCIA")]
        chequeos.append({"nombre": "Franco sin servicios", "ok": not fserv,
                         "detalle": f"{len(fserv)} celdas"})

        conflictos = _calcular_conflictos(wb)
        chequeos.append({"nombre": "Novedades sin conflictos", "ok": not conflictos,
                         "detalle": f"{len(conflictos)} conflictos"})

        inc = api_validar_parcial().get("total", 0)
        chequeos.append({"nombre": "Sin días incompletos", "ok": inc == 0,
                         "detalle": f"{inc} días"})

        # --- 2) Cronograma tipo Gantt ---
        gantt = []
        # semanas de Batuco (inicio viernes, fin jueves)
        for v in sorted(semanas):
            gantt.append({"ini": v.isoformat(), "fin": (v + dt.timedelta(days=6)).isoformat(),
                          "tipo": "batuco", "titulo": "Batuco",
                          "detalle": f"{len(semanas[v])} soldados"})
        # ventanas de permiso (rachas de FRANCO/PAES de 6 días, por promoción nueva)
        promo = cargar_promo_por_run() if 'cargar_promo_por_run' in globals() else {}
        vistos = set()
        for p in personas:
            for d in dias:
                if mm(p, d) in ("FRANCO", "PAES") and d not in vistos:
                    racha = [d]
                    x = d + dt.timedelta(days=1)
                    while x in dias and mm(p, x) in ("FRANCO", "PAES"):
                        racha.append(x); x += dt.timedelta(days=1)
                    vistos.update(racha)
                    if len(racha) >= 3:
                        gantt.append({"ini": d.isoformat(), "fin": racha[-1].isoformat(),
                                      "tipo": "permiso", "titulo": "Permiso / franco",
                                      "detalle": f"{len(racha)} días"})
        # vacaciones
        vac = defaultdict(list)
        for p in personas:
            for d in dias:
                if mm(p, d) == "VACACIONES":
                    vac[d].append(p["nombre"])
        for d in sorted(vac):
            gantt.append({"ini": d.isoformat(), "fin": d.isoformat(), "tipo": "vacaciones",
                          "titulo": "Vacaciones", "detalle": f"{len(vac[d])} soldados"})
        gantt.sort(key=lambda x: x["ini"])

        # --- 3) Gráfico de cansancio ---
        carga = []
        for p in personas:
            g = sum(1 for d in dias if mm(p, d) == "1")
            e = sum(1 for d in dias if mm(p, d) == "EMERGENCIA")
            b = sum(1 for d in dias if mm(p, d) == "BATUCO")
            carga.append({"nombre": p["nombre"], "guardias": g,
                          "emergencias": e, "batuco": b, "total": g + e + b})
        carga.sort(key=lambda x: -x["total"])

        # --- 4) Panel Hoy ---
        reg14 = regresos_14(ws, personas, hoy)
        hoy_map = {"fecha": hoy.isoformat(),
                   "hora": dt.datetime.now().strftime("%H:%M"),
                   "regresados_14": [p["nombre"] for p in personas if p["id"] in reg14],
                   "guardias": [p["nombre"] for p in personas if mm(p, hoy) == "1"],
                   "emergencias": [p["nombre"] for p in personas if mm(p, hoy) == "EMERGENCIA"],
                   "batuco": [p["nombre"] for p in personas if mm(p, hoy) == "BATUCO"],
                   "franco": [p["nombre"] for p in personas
                              if mm(p, hoy) in ("FRANCO", "PAES") and p["id"] not in reg14],
                   "vacaciones": [p["nombre"] for p in personas if mm(p, hoy) == "VACACIONES"],
                   "licencia": [p["nombre"] for p in personas
                                if mm(p, hoy) in ("LICENCIA", "LIC. P", "LICENCIA P",
                                                  "F.U.", "FUGA")],
                   "disponibles": [p["nombre"] for p in personas
                                   if not mm(p, hoy) or p["id"] in reg14],
                   "total_personas": len(personas)}
        wb.close()
        return {"ok": True, "desde": desde.isoformat(), "hasta": hasta.isoformat(),
                "salud": chequeos,
                "salud_ok": sum(1 for c in chequeos if c["ok"]),
                "salud_total": len(chequeos),
                "gantt": gantt, "carga": carga, "hoy": hoy_map}



def api_personas():
    wb = cargar_wb()
    if _base_ro(wb) not in wb.sheetnames:
        raise AppError("El Excel no tiene la hoja Hoja1.", "SIN_HOJA1", 409)
    ws = wb[_base_ro(wb)]
    personas = leer_personas(ws)
    fechas = leer_fechas(ws)
    estudiantes = condicionales(wb)
    ufec = leer_ufec(wb)
    est_set = leer_estudiantes(wb)
    cargas = calcular_carga(ws, fechas, personas)
    mapa = {f: c for c, f in fechas}
    hoy = dt.date.today()
    col_hoy = mapa.get(hoy)
    res = []
    for p in personas:
        nombre_norm = normalizar(p["nombre"])
        es_ufec = nombre_norm in ufec
        es_est = nombre_norm in est_set
        es_cond = nombre_norm in estudiantes
        if es_ufec and es_est:
            condicion = "UFEC + EST"
        elif es_ufec:
            condicion = "UFEC"
        elif es_est:
            condicion = "ESTUDIANTE"
        else:
            condicion = ""
        marca_hoy = marca_celda(ws.cell(p["fila"], col_hoy)) if col_hoy else ""
        disponible = bool(col_hoy) and marca_hoy not in MARCAS_OCUPAN
        res.append({
            **p,
            "estudiante": es_est,
            "solo_cuartel": es_cond,
            "condicion": condicion,
            "carga": cargas[p["id"]],
            "marca_hoy": marca_hoy,
            "disponible_hoy": disponible,
        })
    return {"ok": True, "personas": res, "hoy": hoy.isoformat()}


def api_fines_semana_guardia():
    """Calcula cuántos fines de semana ha hecho guardia cada soldado.

    Un fin de semana de guardia = viernes O domingo con marca '1'.
    Retorna lista ordenada de mayor a menor cantidad de fines de semana.
    """
    with _LOCK:
        wb = cargar_wb()
        ws_base = wb[_base_ro(wb)]
        personas = leer_personas(ws_base)
        fechas = leer_fechas(ws_base)
        mapa = {f: c for c, f in fechas}

        # Identificar todos los viernes y domingos del rol
        viernes_fines = [f for c, f in fechas if f.weekday() == 4]  # viernes
        domingos_fines = [f for c, f in fechas if f.weekday() == 6]  # domingo

        res = []
        for p in personas:
            fines_con_guardia = set()
            for f in viernes_fines:
                col = mapa.get(f)
                if col:
                    marca = marca_celda(ws_base.cell(p["fila"], col))
                    if marca == "1":
                        fines_con_guardia.add(f)
            for f in domingos_fines:
                col = mapa.get(f)
                if col:
                    marca = marca_celda(ws_base.cell(p["fila"], col))
                    if marca == "1":
                        fines_con_guardia.add(f)

            res.append({
                "id": p["id"],
                "run": p["run"],
                "nombre": p["nombre"],
                "grado": p["grado"],
                "fines_semana_guardia": len(fines_con_guardia),
                "fechas": sorted([f.isoformat() for f in fines_con_guardia]),
            })

        # Ordenar de mayor a menor cantidad de fines de semana
        res.sort(key=lambda x: -x["fines_semana_guardia"])

        return {"ok": True, "personas": res, "total": len(res)}

def _viernes_semana_batuco(fecha):
    wd = fecha.weekday()
    if wd >= 4:
        return fecha - dt.timedelta(days=wd - 4)
    return fecha - dt.timedelta(days=wd + 3)


def tiene_batuco_en_fin_de_semana(ws, persona, fechas, vie, sab, dom):
    """True si el soldado tiene BATUCO en una semana que cubre vie/sab/dom."""
    for c, f in fechas:
        if marca_celda(ws.cell(persona["fila"], c)) != "BATUCO":
            continue
        v = _viernes_semana_batuco(f)
        semana = {v + dt.timedelta(days=k) for k in range(7)}
        if vie in semana or sab in semana or dom in semana:
            return True
    return False


def api_franco_disponibles(fecha_txt):
    """Devuelve quiénes pueden salir franco para el fin de semana de una fecha.

    Verifica los 3 días (viernes, sábado, domingo) de forma consistente.
    Un soldado no está disponible si en cualquiera de esos 3 días tiene:
      guardia (1), Batuco, permiso o licencia.
    Esto asegura que quien está en BATUCO no aparezca como franco.
    """
    with _LOCK:
        f = parse_fecha(fecha_txt)
        if not f:
            raise AppError("Fecha no valida.", "FECHA")
        wb = cargar_wb()
        ws_base = wb[_base_ro(wb)]
        personas = leer_personas(ws_base)
        fechas = leer_fechas(ws_base)
        mapa = {ff: c for c, ff in fechas}

        # Encontrar el viernes de esta semana (lun-dom, viernes abre el finde)
        # Si f es viernes, es el viernes. Si es sábado o domingo, el viernes es f-2 o f-3.
        # Si es lunes a jueves, el viernes de esta semana es f + (4 - weekday).
        wd = f.weekday()
        if wd == 4:  # viernes
            viernes = f
        elif wd in (5, 6):  # sábado, domingo -> viernes de esta semana
            viernes = f - dt.timedelta(days=wd - 4)
        else:  # lunes a jueves -> viernes de esta semana (próximo viernes)
            viernes = f + dt.timedelta(days=4 - wd)

        sabado = viernes + dt.timedelta(days=1)
        domingo = viernes + dt.timedelta(days=2)
        dias_fin_de_semana = [viernes, sabado, domingo]

        cols = {fd: mapa.get(fd) for fd in dias_fin_de_semana}

        # Cargar promo (prioridad: columna PROMOCION de Hoja1)
        promo_por_run = promos_por_run_rol(ws_base)
        sabana_datos = cargar_datos_sabana_por_run()
        anios = promos_rol(ws_base)

        antiguos = []   # promoción más antigua - franco vie-sáb-dom
        nuevos = []     # promoción más nueva - franco sáb-dom 12:00-18:00
        sin_promo = []  # no se sabe la promo
        servicio = []   # de servicio o con novedad ese fin de semana

        for p in personas:
            pid = p["id"]
            run_norm = normalizar_run(p["run"])

            # Verificar los 3 días: si en cualquiera hay guardia, Batuco,
            # permiso, licencia o emergencia, no puede salir franco.
            marcas_dias = {}
            ocupado = False
            for fd in dias_fin_de_semana:
                col = cols.get(fd)
                marca = marca_celda(ws_base.cell(p["fila"], col)) if col else ""
                marcas_dias[fd.isoformat()] = marca
                if marca in MARCAS_NO_FRANCO:
                    ocupado = True
            if not ocupado and tiene_batuco_en_fin_de_semana(ws_base, p, fechas, viernes, sabado, domingo):
                ocupado = True

            promo = promo_por_run.get(run_norm)
            sabana_info = sabana_datos.get(run_norm, (None, None, None))
            direccion = sabana_info[1] if sabana_info else ""
            celular = sabana_info[0] if sabana_info else ""

            entrada = {
                "id": pid,
                "run": p["run"],
                "nombre": p["nombre"],
                "grado": p["grado"],
                "promo": promo,
                "direccion": direccion or "",
                "celular": celular or "",
                "viernes": viernes.isoformat(),
            }

            if ocupado:
                entrada["dias"] = marcas_dias
                servicio.append(entrada)
                continue

            grupo = clasificar_promo(promo, anios)
            if grupo == "antiguos":
                antiguos.append(entrada)
            elif grupo == "nuevos":
                nuevos.append(entrada)
            else:
                sin_promo.append(entrada)

        # Solicitudes de franco que tocan ese fin de semana
        solicitudes = []
        if HOJA_NOVEDADES in wb.sheetnames:
            for n in leer_novedades(wb[HOJA_NOVEDADES]):
                if n["tipo"] != "FRANCO":
                    continue
                f_ini = parse_fecha(n["desde"])
                f_fin = parse_fecha(n["hasta"])
                if not f_ini or not f_fin:
                    continue
                if f_ini <= domingo and f_fin >= viernes:
                    solicitudes.append(n)

        return {
            "ok": True,
            "fecha": f.isoformat(),
            "viernes": viernes.isoformat(),
            "sabado": sabado.isoformat(),
            "domingo": domingo.isoformat(),
            "dia_semana": DIAS_SEMANA[f.weekday()],
            "es_fin_de_semana": f.weekday() in (4, 5, 6),
            "antiguos": antiguos,   # fin de semana completo
            "nuevos": nuevos,       # sabado/domingo 12:00-18:00
            "sin_promo": sin_promo,
            "servicio": servicio,
            "solicitudes": solicitudes,
            "dias": [
                {"fecha": d.isoformat(), "dia": DIAS_SEMANA[d.weekday()], "en_rol": d in mapa}
                for d in dias_fin_de_semana
            ],
            "promos": anios,
            "promo_antiguos": anios[0] if anios else None,
            "promo_nuevos": anios[-1] if anios else None,
            "total": len(personas),
        }


def api_franco_mes(mes_txt):
    """Devuelve disponibles para franco agrupados por viernes de un mes."""
    with _LOCK:
        if not re.match(r"^\d{4}-\d{2}$", mes_txt or ""):
            mes_txt = dt.date.today().strftime("%Y-%m")
        anio, num_mes = map(int, mes_txt.split("-"))
        import calendar
        primer_dia = dt.date(anio, num_mes, 1)
        ultimo_dia = dt.date(anio, num_mes, calendar.monthrange(anio, num_mes)[1])

        wb = cargar_wb()
        ws_base = wb[_base_ro(wb)]
        personas = leer_personas(ws_base)
        fechas = leer_fechas(ws_base)
        mapa = {ff: c for c, ff in fechas}
        promo_por_run = promos_por_run_rol(ws_base)
        sabana_datos = cargar_datos_sabana_por_run()
        anios = promos_rol(ws_base)

        # Encontrar todos los viernes del mes
        viernes_mes = []
        d = primer_dia
        while d <= ultimo_dia:
            if d.weekday() == 4:  # viernes
                viernes_mes.append(d)
            d += dt.timedelta(days=1)

        resultado = []
        for vie in viernes_mes:
            sab = vie + dt.timedelta(days=1)
            dom = vie + dt.timedelta(days=2)
            dias_fin_de_semana = [vie, sab, dom]

            antiguos = []
            nuevos = []
            sin_promo = []

            for p in personas:
                pid = p["id"]
                run_norm = normalizar_run(p["run"])

                # Verificar que no tenga marca en ninguno de los 3 dias
                ocupado = False
                for fd in dias_fin_de_semana:
                    col = mapa.get(fd)
                    if not col:
                        continue
                    marca = marca_celda(ws_base.cell(p["fila"], col))
                    if marca in MARCAS_NO_FRANCO:
                        ocupado = True
                        break
                if ocupado:
                    continue

                promo = promo_por_run.get(run_norm)
                sabana_info = sabana_datos.get(run_norm, (None, None, None))
                direccion = sabana_info[1] if sabana_info else ""
                celular = sabana_info[0] if sabana_info else ""

                entrada = {
                    "id": pid,
                    "run": p["run"],
                    "nombre": p["nombre"],
                    "grado": p["grado"],
                    "promo": promo,
                    "direccion": direccion or "",
                    "celular": celular or "",
                    "viernes": vie.isoformat(),
                }

                grupo = clasificar_promo(promo, anios)
                if grupo == "antiguos":
                    antiguos.append(entrada)
                elif grupo == "nuevos":
                    nuevos.append(entrada)
                else:
                    sin_promo.append(entrada)

            resultado.append({
                "viernes": vie.isoformat(),
                "sabado": sab.isoformat(),
                "domingo": dom.isoformat(),
                "antiguos": antiguos,
                "nuevos": nuevos,
                "sin_promo": sin_promo,
                "total": len(antiguos) + len(nuevos) + len(sin_promo),
            })

        return {
            "ok": True,
            "mes": mes_txt,
            "anio": anio,
            "mes_num": num_mes,
            "promos": anios,
            "promo_antiguos": anios[0] if anios else None,
            "promo_nuevos": anios[-1] if anios else None,
            "fines_de_semana": resultado,
        }


def api_franco_generar_separado(viernes_txt, tipo_promo=None):
    """Genera la relacion de franco separando antiguos y nuevos.
    tipo_promo: None=ambos, 2005=solo antiguos, 2006=solo nuevos"""
    with _LOCK:
        verificar_excel_cerrado()
        fecha = parse_fecha(viernes_txt)
        if not fecha:
            raise AppError("Fecha no valida.", "FECHA")
        viernes = _viernes_de(fecha)
        sabado = viernes + dt.timedelta(days=1)
        domingo = viernes + dt.timedelta(days=2)

        # Traducir el tipo pedido a 'antiguos'/'nuevos'/año real del rol
        anios = promos_rol()
        pedido = None
        if tipo_promo is not None:
            txt = str(tipo_promo).strip().lower()
            if txt in ("antiguos", "antiguo"):
                pedido = "antiguos"
            elif txt in ("nuevos", "nuevo"):
                pedido = "nuevos"
            else:
                try:
                    numero = int(txt)
                except (TypeError, ValueError):
                    numero = None
                if numero in anios:
                    pedido = str(numero)
                elif numero == 2005:
                    pedido = "antiguos"   # compatibilidad con botones antiguos
                elif numero == 2006 and 2006 not in anios:
                    pedido = "nuevos"
                else:
                    pedido = str(tipo_promo)

        # Sin filtro de promoción se genera UNA sola relación con todos
        # juntos (formato SLC ANTIGUOS). Con filtro, solo ese grupo.
        tipos_a_generar = [pedido] if pedido else [None]
        jueves = viernes - dt.timedelta(days=1)

        resultados = []
        for promo in tipos_a_generar:
            args = [jueves.isoformat()] + (["--promo", promo] if promo else [])
            try:
                proc = _ejecutar_script("relacion_franco.py", args, timeout=180)
            except subprocess.TimeoutExpired:
                raise AppError("relacion_franco.py tardo demasiado.", "TIMEOUT", 504)
            if proc.returncode != 0:
                return {
                    "ok": False,
                    "error": f"Error al generar relacion franco ({promo or 'unica'}): "
                             f"{(proc.stderr or proc.stdout or '').strip()}",
                    "salida": proc.stdout,
                }
            resultados.append({
                "promo": promo or "unica",
                "salida": proc.stdout,
                "error": proc.stderr,
            })

        return {
            "ok": True,
            "resultados": resultados,
            "viernes": viernes.isoformat(),
            "promos": anios,
        }


def _copiar_sugerido_a_base(wb):
    """Copia las marcas de ROL SUGERIDO a la hoja base del rol real.

    Solo rellena celdas vacias y nunca pisa un ajuste manual del usuario.
    Devuelve (cambios, saltadas, respetadas).
    """
    if HOJA_SUGERIDO not in wb.sheetnames:
        raise AppError("No existe la hoja ROL SUGERIDO. Generala primero.", "SIN_HOJA", 404)
    if _base_ro(wb) not in wb.sheetnames:
        raise AppError(f"No existe la hoja {_base_ro(wb)}.", "SIN_HOJA1", 404)

    ws_sug = wb[HOJA_SUGERIDO]
    ws_base = wb[_base_ro(wb)]
    fechas_sug = leer_fechas(ws_sug)
    fechas_base = leer_fechas(ws_base)
    mapa_sug = {f: c for c, f in fechas_sug}
    mapa_base = {f: c for c, f in fechas_base}

    personas = leer_personas(ws_base)
    col_run_sug = columnas_rol(ws_sug)["run"]
    ajustes = cargar_ajustes_manuales()
    cambios = 0
    saltadas = 0
    respetadas = 0

    for p in personas:
        # Buscar la fila correspondiente en ROL SUGERIDO por RUN
        fila_sug = None
        for r in range(5, ws_sug.max_row + 1):
            cel_run = ws_sug.cell(r, col_run_sug)
            if isinstance(cel_run, MergedCell):
                continue
            if str(cel_run.value or "").strip() == p["run"]:
                fila_sug = r
                break
        if not fila_sug:
            continue

        for f, c_sug in mapa_sug.items():
            cel_sug = ws_sug.cell(fila_sug, c_sug)
            if isinstance(cel_sug, MergedCell):
                continue
            marca = normalizar_marca(cel_sug.value)
            if not marca:
                continue
            col_base = mapa_base.get(f)
            if not col_base:
                continue
            cel_base = ws_base.cell(p["fila"], col_base)
            if isinstance(cel_base, MergedCell):
                saltadas += 1
                continue
            # Los ajustes manuales del usuario mandan: si dejo la celda
            # vacia a proposito, no se rellena.
            if f"{p['id']}|{f.isoformat()}" in ajustes:
                respetadas += 1
                continue
            # Solo se rellenan las celdas vacias: lo que ya estaba
            # en el rol real (guardias, Batuco, permisos, licencias...)
            # NO se pisa.
            if marca_celda(cel_base) == "":
                aplicar_marca(cel_base, marca)
                cambios += 1
            else:
                saltadas += 1
    return cambios, saltadas, respetadas


def api_copiar_sugerido_a_hoja1():
    """Copia las marcas de ROL SUGERIDO al rol real."""
    with _LOCK:
        verificar_excel_cerrado()
        wb = cargar_wb()
        cambios, saltadas, respetadas = _copiar_sugerido_a_base(wb)

        if cambios > 0:
            guardar_wb(wb, "copiar-sugerido")

        msg = f"{cambios} celdas copiadas de ROL SUGERIDO a {_base_ro(wb)}."
        if saltadas:
            msg += f" ({saltadas} celdas ya ocupadas)."
        if respetadas:
            msg += f" ({respetadas} ajustes manuales respetados)."

        return {
            "ok": True,
            "cambios": cambios,
            "saltadas": saltadas,
            "respetadas": respetadas,
            "mensaje": msg,
        }


def api_rol(mes, hoja, desde="", hasta=""):
    if not re.match(r"^\d{4}-\d{2}$", mes or ""):
        mes = dt.date.today().strftime("%Y-%m")
    wb = cargar_wb()   # la hoja del rol real se detecta del workbook
    if hoja not in (_base_ro(wb), HOJA_SUGERIDO) or hoja not in wb.sheetnames:
        hoja = _base_ro(wb)
    if hoja not in wb.sheetnames:
        raise AppError(
            f"No se encontro una hoja con el rol real (ni {_base_ro(wb)}).",
            "SIN_HOJA", 404,
        )
    if hoja not in wb.sheetnames:
        raise AppError(f"La hoja {hoja} no existe en el Excel.", "SIN_HOJA", 404)
    ws = wb[hoja]
    personas = leer_personas(ws)
    fechas = leer_fechas(ws)
    estudiantes = condicionales(wb)
    marcas = leer_marcas(ws, fechas, personas)
    estadisticas = calcular_estadisticas(ws, fechas, personas)
    mapa = {f: c for c, f in fechas}

    desde_d = parse_fecha(desde)
    hasta_d = parse_fecha(hasta)
    periodo = None
    if desde_d and hasta_d and hasta_d >= desde_d:
        # Vista consolidada del periodo (ej. 18-NOV-2026 -> 03-ENE-2027).
        periodo = {"desde": desde_d.isoformat(), "hasta": hasta_d.isoformat()}

        def dentro(k):
            return periodo["desde"] <= k <= periodo["hasta"]

        dias = []
        f = desde_d
        while f <= hasta_d:
            dias.append({
                "fecha": f.isoformat(),
                "numero": f.day,
                "dia": DIAS_SEMANA[f.weekday()],
                "en_rol": f in mapa,
            })
            f += dt.timedelta(days=1)
        mes_nombre = f"{desde_d.strftime('%d/%m')} → {hasta_d.strftime('%d/%m')}"
    else:
        def dentro(k):
            return k.startswith(mes + "-")

        anio, num_mes = map(int, mes.split("-"))
        total_dias = __import__("calendar").monthrange(anio, num_mes)[1]
        dias = []
        for dia in range(1, total_dias + 1):
            f = dt.date(anio, num_mes, dia)
            dias.append({
                "fecha": f.isoformat(),
                "numero": dia,
                "dia": DIAS_SEMANA[f.weekday()],
                "en_rol": f in mapa,
            })
        mes_nombre = f"{MESES_NOMBRE[num_mes - 1]} {anio}"

    promo_mapa = promos_por_run_rol(ws)
    ufec = leer_ufec(wb)
    est_set = leer_estudiantes(wb)
    ajustes = cargar_ajustes_manuales()
    personas_mes = []
    for p in personas:
        propias = {
            k: v for k, v in marcas.get(p["id"], {}).items()
            if dentro(k)
        }
        nombre_norm = normalizar(p["nombre"])
        es_ufec = nombre_norm in ufec
        es_est = nombre_norm in est_set
        if es_ufec and es_est:
            condicion = "UFEC + EST"
        elif es_ufec:
            condicion = "UFEC"
        elif es_est:
            condicion = "ESTUDIANTE"
        else:
            condicion = ""
        manuales = sorted(
            clave.split("|", 1)[1]
            for clave in ajustes
            if clave.startswith(f"{p['id']}|") and dentro(clave.split("|", 1)[1])
        )
        personas_mes.append({
            **p,
            "promo": p.get("promo") or promo_mapa.get(normalizar_run(p["run"])),
            "estudiante": es_est,
            "ufec": es_ufec,
            "condicion": condicion,
            "manual": manuales,
            "marcas": propias,
            "stats": estadisticas.get(p["id"], {}),
        })

    hoy_ = dt.date.today()
    regresos = _regresos_hoy(wb)

    resumen = {}
    for d in dias:
        iso = d["fecha"]
        conteo = {
            "guardias": 0, "emergencias": 0, "batuco": 0, "permisos": 0,
            "licencias": 0, "mzs": 0, "fuga": 0, "ufec": 0,
            "estudiantes": 0, "otros": 0,
        }
        ocupados = set()
        for p in personas_mes:
            marca = p["marcas"].get(iso, "")
            if not marca:
                continue
            if marca in MARCAS_OCUPAN:
                ocupados.add(p["id"])
            if marca == "1":
                conteo["guardias"] += 1
            elif marca == "EMERGENCIA":
                conteo["emergencias"] += 1
            elif marca == "BATUCO":
                conteo["batuco"] += 1
            elif marca == "PERMISO":
                conteo["permisos"] += 1
            elif marca == "LICENCIA":
                conteo["licencias"] += 1
            elif marca == "MZS":
                conteo["mzs"] += 1
            elif marca == "FUGA":
                conteo["fuga"] += 1
            elif marca == "UFEC":
                conteo["ufec"] += 1
            elif marca == "ESTUDIANTES":
                conteo["estudiantes"] += 1
            else:
                conteo["otros"] += 1
        disponibles = len(personas_mes) - len(ocupados)
        conteo["disponibles"] = max(0, disponibles)
        total_marcas = (
            conteo["guardias"] + conteo["batuco"] + conteo["permisos"]
            + conteo["licencias"] + conteo["mzs"] + conteo["fuga"]
            + conteo["ufec"] + conteo["estudiantes"] + conteo["otros"]
        )
        conteo["faltan"] = (
            max(0, 6 - conteo["guardias"])
            if d["en_rol"] and total_marcas
            else 0
        )
        resumen[iso] = conteo

    return {
        "ok": True,
        "mes": mes,
        "mes_nombre": mes_nombre,
        "periodo": periodo,
        "hoja": hoja,
        "hoja_base": _base_ro(wb),
        "dias": dias,
        "personas": personas_mes,
        "resumen": resumen,
        "estadisticas": estadisticas,
        "total_personas": len(personas_mes),
        "hoy": dt.date.today().isoformat(),
        "regresos": sorted(regresos),
    }


# ---------------------------------------------------------------------------
# Edicion directa del rol + recomendacion de guardias
# ---------------------------------------------------------------------------

MARCAS_ROL = (
    "", "1", "BATUCO", "MZS", "UFEC", "ESTUDIANTES", "PERMISO", "LICENCIA",
    "LICENCIA P", "EMERGENCIA", "FUGA", "UFEK", "DESPLIEGUE",
    "PRE DESPLIEGUE", "ARRESTO", "F.U.",
)


def _marca_rol(valor):
    """Normaliza una marca que llega desde la interfaz."""
    s = str(valor if valor is not None else "").strip().upper()
    if s in ("", "0", "-", "NINGUNA", "SIN", "SIN MARCA", "LIMPIAR", "BORRAR"):
        return ""
    if s in ("1", "GUARDIA", "G"):
        return "1"
    if s in ("BATUCO", "BAT", "GDI BATU", "GDI  BATU"):
        return "BATUCO"
    if s in ("MZS", "MACRO ZONA SUR"):
        return "MZS"
    if s in ("UFEC",):
        return "UFEC"
    if s in ("FUGA",):
        return "FUGA"
    if s in ("ESTUDIANTE", "ESTUDIANTES"):
        return "ESTUDIANTES"
    if s in ("UFEK",):
        return "UFEK"
    if s in ("DESPLIEGUE", "PRE DESPLIEGUE"):
        return s
    if s in ("ARRESTO",):
        return "ARRESTO"
    if s in ("F.U.", "F.U", "FU", "FUERA"):
        return "F.U."
    if s in ("PERMISO", "PER", "PERM", "P"):
        return "PERMISO"
    if s in ("LICENCIA", "LIC", "L"):
        return "LICENCIA"
    if s in ("LICENCIA P", "LIC. P", "LIC P", "LP", "LICENCIA PSICOLOGICA",
             "LICENCIA PSICOLÓGICA"):
        return "LICENCIA P"
    if s in ("EMERGENCIA", "EMG", "E"):
        return "EMERGENCIA"
    raise AppError(
        "Marca no valida: %s. Usa 1, BATUCO, MZS, UFEC, FUGA, ESTUDIANTES, "
        "PERMISO, LICENCIA, LICENCIA P, EMERGENCIA, ARRESTO, F.U. o vacio." % valor,
        "MARCA_INVALIDA",
    )


def _quitar_auditoria_celda(ws_aud, persona_id, fecha_iso):
    """Quita el registro de la app para una celda editada a mano.

    Asi la reconciliacion no restaura ni pisa lo que el usuario escribio
    directamente en el rol.
    """
    if ws_aud is None:
        return False
    filas = leer_auditoria(ws_aud)
    filtradas = [
        a for a in filas
        if not (a["persona_id"] == persona_id and a["fecha"] == fecha_iso)
    ]
    if len(filtradas) == len(filas):
        return False
    escribir_auditoria(ws_aud, filtradas)
    return True


def _advertencias_celda(ws, personas, estudiantes, persona, fecha, marca, mapa):
    """Avisos utiles antes/despues de escribir una celda. No bloquean."""
    avisos = []
    col = mapa.get(fecha)
    if not col:
        return avisos
    actual = marca_celda(ws.cell(persona["fila"], col))
    es_estudiante = normalizar(persona["nombre"]) in estudiantes

    if marca == "1":
        if actual == "1":
            avisos.append("Ese dia ya tiene guardia.")
        elif actual in MARCAS_BLOQUEAN:
            avisos.append(f"Ese dia tenia {actual}; la guardia lo reemplaza.")
        if es_estudiante:
            avisos.append("Condición (estudiante/UFEC): no puede ir a Batuco ni a MZS.")
        for etiqueta, delta in (("anterior", -1), ("siguiente", 1)):
            c2 = mapa.get(fecha + dt.timedelta(days=delta))
            if c2 and marca_celda(ws.cell(persona["fila"], c2)) == "1":
                avisos.append(f"Ya tiene guardia el dia {etiqueta}: serian 48 h seguidas.")
        total = sum(
            1 for p in personas
            if p["id"] != persona["id"]
            and marca_celda(ws.cell(p["fila"], col)) == "1"
        )
        if total >= 6:
            avisos.append(f"Ese dia ya tiene {total} guardias asignadas.")
    elif marca in ("BATUCO", "MZS"):
        if es_estudiante:
            avisos.append(f"Condición (estudiante/UFEC): no puede ir a {marca}.")
        if actual == "LICENCIA":
            avisos.append(f"Ese dia tiene LICENCIA; {marca} y licencia no deberian coincidir.")
        if actual == "1":
            avisos.append(f"Ese dia tenia guardia; {marca} la reemplaza.")
    elif marca == "UFEC":
        avisos.append("UFEC no exime de guardia: solo restringe salir de Santiago.")
    elif marca == "FUGA":
        avisos.append("FUGA: el soldado no esta ni volvera; no se le pueden asignar servicios.")
    elif marca == "ESTUDIANTES":
        avisos.append("Estudiante: puede hacer guardia en el cuartel, pero no Batuco ni MZS.")
    elif marca == "LICENCIA":
        if actual == "1":
            avisos.append("Ese dia tenia guardia; la licencia la reemplaza.")
        if actual in ("BATUCO", "MZS"):
            avisos.append(f"Ese dia tenia {actual}; la licencia lo reemplaza.")
    elif marca == "PERMISO" and actual == "1":
        avisos.append("Ese dia tenia guardia; el permiso la reemplaza.")
    elif marca == "" and actual == "1":
        avisos.append("Se quito una guardia.")
    return avisos

def editar_celda_rol(data):
    """Escribe directamente una o varias celdas de Hoja1 (rol real)."""
    with _LOCK:
        verificar_excel_cerrado()
        persona_id_ = str(data.get("persona_id") or "").strip()
        marca = _marca_rol(data.get("marca"))
        fechas_txt = data.get("fechas")
        if isinstance(fechas_txt, str):
            fechas_txt = [fechas_txt]
        if not fechas_txt:
            fecha_unica = str(data.get("fecha") or "").strip()
            fechas_txt = [fecha_unica] if fecha_unica else []
        if not persona_id_ or not fechas_txt:
            raise AppError("Faltan la persona o la fecha.", "DATOS")

        # Batuco ocupa la semana completa (viernes a viernes). Se expande
        # automaticamente y se avisa si alguna celda ya tenia otra marca.
        if marca == "BATUCO":
            expandidas = set()
            for ftxt in fechas_txt:
                f0 = parse_fecha(ftxt)
                if f0:
                    for d in semana_batuco(f0):
                        expandidas.add(d.isoformat())
            fechas_txt = sorted(expandidas)

        wb = cargar_wb()
        asegurar_hojas(wb)
        ws = wb[_base_ro(wb)]
        personas = leer_personas(ws)
        persona = buscar_persona(personas, persona_id_)
        if not persona:
            raise AppError("Esa persona no esta en Hoja1.", "SIN_PERSONA", 404)

        fechas = leer_fechas(ws)
        mapa = {f: c for c, f in fechas}
        estudiantes = condicionales(wb)
        ws_aud = wb[HOJA_AUDITORIA]

        avisos = []
        cambios = 0
        tocadas = []
        for ftxt in fechas_txt:
            f = parse_fecha(ftxt)
            if not f:
                raise AppError(f"Fecha invalida: {ftxt}", "FECHA")
            col = mapa.get(f)
            if not col:
                raise AppError(
                    f"La fecha {f.isoformat()} no existe en el rol.", "FUERA_ROL", 409
                )
            cell = ws.cell(persona["fila"], col)
            if isinstance(cell, MergedCell):
                raise AppError(
                    f"La celda {f.isoformat()} esta combinada y no se puede editar.",
                    "CELDA_COMBINADA",
                    409,
                )
            avisos.extend(
                _advertencias_celda(ws, personas, estudiantes, persona, f, marca, mapa)
            )
            actual = marca_celda(cell)
            if actual == marca:
                avisos.append(f"{f.isoformat()}: ya tenia {actual}, sin cambios.")
                continue
            # Las condiciones UFEC / ESTUDIANTES no son un servicio del dia:
            # se pueden reemplazar (o borrar) sin bloquear la edicion.
            if actual in ("UFEC", "ESTUDIANTES"):
                aplicar_marca(cell, marca)
                cambios += 1
                tocadas.append(f.isoformat())
                continue
            # Si la celda ya tiene otra marca (guardia, permiso, licencia,
            # MZS, etc.) no se pisa: se avisa y se salta.
            if actual not in ("",) and actual != marca:
                if marca == "":
                    # "Sin marca" (borrar) limpia cualquier celda, siempre de forma explícita.
                    avisos.append(f"{f.isoformat()}: se borro {actual}.")
                    aplicar_marca(cell, "")
                    cambios += 1
                    tocadas.append(f.isoformat())
                    continue
                avisos.append(
                    f"{f.isoformat()}: ya tenia {actual}, no se sobrescribio."
                )
                continue
            aplicar_marca(cell, marca)
            cambios += 1
            tocadas.append(f.isoformat())

        if cambios:
            for fecha_iso in tocadas:
                _quitar_auditoria_celda(ws_aud, persona["id"], fecha_iso)
            guardar_wb(wb, "editar-celda")
            registrar_ajuste_manual(persona["id"], tocadas, marca)

        return {
            "ok": True,
            "cambios": cambios,
            "advertencias": avisos,
            "persona": {
                "id": persona["id"],
                "nombre": persona["nombre"],
                "run": persona["run"],
                "promo": persona.get("promo"),
            },
            "fechas": tocadas,
            "marca": marca,
        }


def _es_franco(ws_base, fila, mapa, d):
    """True si el soldado no tiene servicio ese día (franco o libre).

    Nota: para CONTAR días consumidos de un arresto, el soldado consume
    con cualquier fin de semana (§ tenga o no servicio). El concepto de
    «franco» sólo se usa para PAINTAR la celda en el rol.
    """
    return True


def _hasta_arresto(desde, dias, ws_base=None, fila=None, mapa=None):
    """Hasta del arresto: domingo donde se consume el último sábado/domingo franco."""
    if not desde or dias <= 0:
        return None
    consumidos = 0
    f = desde
    guard = 0
    limite = desde + dt.timedelta(days=2500)
    while consumidos < dias and f < limite and guard < 25000:
        guard += 1
        if f.weekday() in (5, 6):
            if _es_franco(ws_base, fila, mapa, f):
                consumidos += 1
        f += dt.timedelta(days=1)
    if consumidos < dias:
        return None
    # Extender siempre hasta el domingo del fin de semana donde termina el arresto
    while f.weekday() != 6:
        f += dt.timedelta(days=1)
    return f


def _arresto_consumidos(desde, hasta, ws_base=None, fila=None, mapa=None):
    """Sábados y domingos en que el soldado estaría franco, entre desde y hoy."""
    if not desde:
        return 0
    hasta = hasta or dt.date.today()
    hoy = dt.date.today()
    lim = min(hasta, hoy)
    consumidos = 0
    f = desde
    guard = 0
    while f <= lim and guard < 25000:
        if f.weekday() in (5, 6):
            if _es_franco(ws_base, fila, mapa, f):
                consumidos += 1
        f += dt.timedelta(days=1)
        guard += 1
    return consumidos


def _arresto_restante(nov, hoy=None, ws_base=None, fila=None, mapa=None):
    hoy = hoy or dt.date.today()
    desde = parse_fecha(nov.get("desde"))
    dias = int(nov.get("dias_arresto") or 0)
    consumidos = _arresto_consumidos(desde, hoy, ws_base, fila, mapa)
    restante = dias - consumidos
    return {"dias_totales": dias, "dias_consumidos": consumidos,
            "dias_restantes": max(0, restante), "vigente": bool(dias and restante > 0)}


def _auto_cumplida_arrestos(wb):
    """Marca CUMPLIDA las novedades ARRESTO que agotaron sus días sá/Dom."""
    if HOJA_NOVEDADES not in wb.sheetnames:
        return False
    ws = wb[HOJA_NOVEDADES]
    ws_base = wb[_base_ro(wb)]
    personas = leer_personas(ws_base)
    fechas = leer_fechas(ws_base)
    mapa = {f: c for c, f in fechas}
    hoy = dt.date.today()
    changed = False
    for r in range(2, ws.max_row + 1):
        tipo = str(ws.cell(r, 4).value or "").strip().upper()
        if tipo != "ARRESTO":
            continue
        estado = str(ws.cell(r, 8).value or "").strip().upper()
        if estado in ("CUMPLIDA", "RECHAZADA", "ANULADA"):
            continue
        desde = parse_fecha(ws.cell(r, 5).value)
        try:
            dias = int(float(str(ws.cell(r, 17).value).strip()))
        except (ValueError, TypeError):
            dias = 0
        if dias <= 0 or not desde:
            continue
        run_nov = str(ws.cell(r, 2).value or "").strip()
        persona = buscar_persona(personas, run_nov)
        fila_sol = persona["fila"] if persona else None
        consumidos = _arresto_consumidos(desde, hoy, ws_base, fila_sol, mapa)
        if consumidos >= dias:
            ws.cell(r, 8).value = "CUMPLIDA"
            ws.cell(r, 13).value = "SI"
            changed = True
    return changed


def api_arrestos():
    """Lista los arrestados con días totales y restantes (sábados y domingos)."""
    with _LOCK:
        wb = cargar_wb(read_only=True, data_only=True)
        if HOJA_NOVEDADES not in wb.sheetnames:
            return {"ok": True, "total": 0, "items": []}
        ws = wb[HOJA_NOVEDADES]
        ws_base = wb[_base_ro(wb)]
        personas = leer_personas(ws_base)
        fechas = leer_fechas(ws_base)
        mapa = {f: c for c, f in fechas}
        hoy = dt.date.today()
        items = []
        for nov in leer_novedades(ws):
            if nov["tipo"] != "ARRESTO":
                continue
            if nov["estado"] in ("RECHAZADA", "ANULADA"):
                continue
            persona = buscar_persona(personas, nov.get("persona_id"))
            fila_sol = persona["fila"] if persona else None
            rest = _arresto_restante(nov, hoy, ws_base, fila_sol, mapa)
            badge = ("CUMPLIDA" if (nov["estado"] == "CUMPLIDA" or rest["dias_restantes"] <= 0)
                     else "EN ARRESTO")
            items.append({
                "id": nov["id"],
                "persona_id": nov["persona_id"],
                "nombre": nov["nombre"],
                "run": nov["run"],
                "desde": nov["desde"],
                "hasta": nov["hasta"],
                "motivo": nov["motivo"],
                "estado": nov["estado"],
                "bloquea": nov["bloquea"],
                "dias_totales": rest["dias_totales"],
                "dias_consumidos": rest["dias_consumidos"],
                "dias_restantes": rest["dias_restantes"],
                "badge": badge,
            })
        items.sort(key=lambda x: (0 if x["badge"] == "EN ARRESTO" else 1,
                                  -x["dias_restantes"], x["nombre"]))
        return {"ok": True, "total": sum(1 for i in items if i["badge"] == "EN ARRESTO"), "items": items}


def api_candidatos(fecha_txt, tipo=""):
    """Quien deberia hacer guardia/emergencia en una fecha, segun el rol real.

    `tipo` es "1" (guardia) o "EMERGENCIA". La sugerencia para llenar una
    plaza de emergencia excluye a quienes ya tienen EMERGENCIA ese día
    (no pueden hacer doble servicio); para sugerir guardia se mantiene la
    regla de que EMERGENCIA no bloquea (pueden hacer guardia en el cuartel).
    """
    f = parse_fecha(fecha_txt)
    if not f:
        raise AppError("Indica una fecha valida (AAAA-MM-DD).", "FECHA")
    wb = cargar_wb()
    if _base_ro(wb) not in wb.sheetnames:
        raise AppError("El Excel no tiene la hoja Hoja1.", "SIN_HOJA1", 409)
    ws = wb[_base_ro(wb)]
    personas = leer_personas(ws)
    fechas = leer_fechas(ws)
    mapa = {x: c for c, x in fechas}
    col = mapa.get(f)
    if not col:
        raise AppError(f"La fecha {f.isoformat()} no esta en el rol.", "FUERA_ROL", 409)

    estudiantes = condicionales(wb)
    est = calcular_estadisticas(ws, fechas, personas)
    promo_mapa = promos_por_run_rol(ws)
    prev = mapa.get(f - dt.timedelta(days=1))
    nxt = mapa.get(f + dt.timedelta(days=1))

    guardias = 0
    nombres_guardia = []
    for p in personas:
        if marca_celda(ws.cell(p["fila"], col)) == "1":
            guardias += 1
            nombres_guardia.append(p["nombre"])

    tipo_norm = (tipo or "").strip().upper()
    es_emergencia = tipo_norm == "EMERGENCIA"
    post_batuco = set(_francos_post_batuco(
        ws, personas, f, _arrestos_bloqueantes(wb, [f])))

    candidatos = []
    for p in personas:
        actual = marca_celda(ws.cell(p["fila"], col))
        motivos = []
        disponible = True
        es_estudiante = normalizar(p["nombre"]) in estudiantes
        if p["id"] in post_batuco:
            disponible = False
            motivos.append("Franco post-Batuco: se presenta el miércoles")
        if es_emergencia and actual == "EMERGENCIA":
            disponible = False
            motivos.append("Ya tiene emergencia ese dia")
        elif actual in MARCAS_OCUPAN:
            disponible = False
            motivos.append(f"Ya tiene {actual} ese dia")
        elif actual in MARCAS_CONDICION:
            # UFEC, ESTUDIANTES y EMERGENCIA no impiden la guardia en el cuartel.
            if actual == "ESTUDIANTES":
                motivos.append("Condición solo cuartel: no Batuco ni MZS")
            elif actual == "UFEC":
                motivos.append("UFEC: no sale de Santiago, pero si puede guardia")
        # Excepción de fin de semana: viernes -> domingo misma guardia 48h permitida
        es_domingo = f.weekday() == 6
        ayer = f - dt.timedelta(days=1)
        anteayer = f - dt.timedelta(days=2)
        for d_ant, etiqueta in ((ayer, "ayer"), (anteayer, "anteayer")):
            c_ant = mapa.get(d_ant)
            if c_ant and marca_celda(ws.cell(p["fila"], c_ant)) == "1":
                # Excepción: quienes hacen viernes pueden repetir domingo
                if es_domingo and d_ant.weekday() == 4:
                    motivos.append("Excepción fin de semana: viernes repite domingo")
                    continue
                disponible = False
                motivos.append(f"Guardia {etiqueta} (descanso 48 h)")
                break
        posterior = f + dt.timedelta(days=1)
        posterior2 = f + dt.timedelta(days=2)
        for d_pos, etiqueta in ((posterior, "manana"), (posterior2, "pasado manana")):
            c_pos = mapa.get(d_pos)
            if c_pos and marca_celda(ws.cell(p["fila"], c_pos)) == "1":
                disponible = False
                motivos.append(f"Guardia {etiqueta} (descanso 48 h)")
                break

        e = est.get(p["id"], {})
        dias = e.get("dias_desde_ultima")
        fuga_desde = parse_fecha(e.get("fuga_desde"))
        if fuga_desde and f >= fuga_desde:
            disponible = False
            motivos.append(f"En fuga desde {fuga_desde.isoformat()}: no volvera al regimiento")
        candidatos.append({
            "id": p["id"],
            "nombre": p["nombre"],
            "grado": p["grado"],
            "run": p["run"],
            "promo": p.get("promo") or promo_mapa.get(normalizar_run(p["run"])),
            "marca": actual,
            "disponible": disponible,
            "motivos": motivos,
            "estudiante": es_estudiante,
            "puntos": e.get("puntos", 0),
            "guardias": e.get("guardias", 0),
            "fines_semana": e.get("fines_semana", 0),
            "batuco_semanas": e.get("batuco_semanas", 0),
            "mzs_semanas": e.get("mzs_semanas", 0),
            "emergencias": e.get("emergencias", 0),
            "ultima_guardia": e.get("ultima_guardia", ""),
            "dias_desde_ultima": dias,
        })

    disponibles = [c for c in candidatos if c["disponible"]]
    disponibles.sort(key=lambda c: (
        c["puntos"],
        -(c["dias_desde_ultima"] if c["dias_desde_ultima"] is not None else 9999),
        c["fines_semana"],
        c["guardias"],
    ))
    faltan = max(0, 6 - guardias)
    for i, c in enumerate(disponibles, start=1):
        c["orden"] = i
        c["recomendado"] = i <= faltan

    no_disponibles = [c for c in candidatos if not c["disponible"]]
    return {
        "ok": True,
        "fecha": f.isoformat(),
        "dia": DIAS_SEMANA[f.weekday()],
        "guardias": guardias,
        "faltan": faltan,
        "nombres_guardia": nombres_guardia,
        "disponibles": len(disponibles),
        "candidatos": disponibles + no_disponibles,
    }


def api_novedades(filtros):
    wb = cargar_wb()
    if HOJA_NOVEDADES not in wb.sheetnames:
        return {"ok": True, "novedades": []}
    novedades = leer_novedades(wb[HOJA_NOVEDADES])
    estado = (filtros.get("estado") or "").strip().upper()
    tipo = (filtros.get("tipo") or "").strip().upper()
    q = normalizar(filtros.get("q") or "")
    desde = parse_fecha(filtros.get("desde"))
    hasta = parse_fecha(filtros.get("hasta"))
    res = []
    for n in novedades:
        if estado and n["estado"] != estado:
            continue
        if tipo and n["tipo"] != tipo:
            continue
        if q:
            texto = normalizar(" ".join([n["id"], n["nombre"], n["run"], n["motivo"], n["observaciones"]]))
            if q not in texto:
                continue
        f_ini = parse_fecha(n["desde"])
        f_fin = parse_fecha(n["hasta"])
        if desde and f_fin and f_fin < desde:
            continue
        if hasta and f_ini and f_ini > hasta:
            continue
        res.append(n)
    res.sort(key=lambda n: (n["desde"], n["id"]))
    return {"ok": True, "novedades": res}


def api_conflictos():
    wb = cargar_wb()
    conflictos = _calcular_conflictos(wb) + _conflictos_pendientes(wb)
    return {"ok": True, "conflictos": conflictos, "total": len(conflictos)}


def _viernes_de(fecha):
    if fecha.weekday() >= 4:
        return fecha - dt.timedelta(days=fecha.weekday() - 4)
    return fecha + dt.timedelta(days=4 - fecha.weekday())


def api_franco(viernes_txt):
    fecha = parse_fecha(viernes_txt) if viernes_txt else dt.date.today()
    if not fecha:
        fecha = dt.date.today()
    viernes = _viernes_de(fecha)
    dias = [viernes, viernes + dt.timedelta(days=1), viernes + dt.timedelta(days=2)]
    wb = cargar_wb()
    if _base_ro(wb) not in wb.sheetnames:
        raise AppError("El Excel no tiene la hoja Hoja1.", "SIN_HOJA1", 409)
    ws = wb[_base_ro(wb)]
    personas = leer_personas(ws)
    fechas = leer_fechas(ws)
    estudiantes = condicionales(wb)
    mapa = {f: c for c, f in fechas}
    servicio = []
    franco = []
    for p in personas:
        marcas_dias = {}
        ocupado = False
        for d in dias:
            col = mapa.get(d)
            marca = marca_celda(ws.cell(p["fila"], col)) if col else ""
            marcas_dias[d.isoformat()] = marca
            if marca in MARCAS_NO_FRANCO:
                ocupado = True
        if not ocupado and tiene_batuco_en_fin_de_semana(ws, p, fechas, dias[0], dias[1], dias[2]):
            ocupado = True
        item = {
            "id": p["id"],
            "nombre": p["nombre"],
            "grado": p["grado"],
            "run": p["run"],
            "estudiante": normalizar(p["nombre"]) in estudiantes,
            "dias": marcas_dias,
        }
        if ocupado:
            servicio.append(item)
        else:
            franco.append(item)
    solicitudes = []
    if HOJA_NOVEDADES in wb.sheetnames:
        for n in leer_novedades(wb[HOJA_NOVEDADES]):
            if n["tipo"] != "FRANCO":
                continue
            f_ini = parse_fecha(n["desde"])
            f_fin = parse_fecha(n["hasta"])
            if not f_ini or not f_fin:
                continue
            if f_ini <= dias[2] and f_fin >= dias[0]:
                solicitudes.append(n)

    return {
        "ok": True,
        "viernes": viernes.isoformat(),
        "sabado": dias[1].isoformat(),
        "domingo": dias[2].isoformat(),
        "jueves": (viernes - dt.timedelta(days=1)).isoformat(),
        "dias": [
            {"fecha": d.isoformat(), "dia": DIAS_SEMANA[d.weekday()], "en_rol": d in mapa}
            for d in dias
        ],
        "servicio": servicio,
        "franco": franco,
        "solicitudes": solicitudes,
        "total": len(personas),
    }


# ---------------------------------------------------------------------------
# Parte Aporcionamiento: quién come desayuno/almuerzo/cena y en qué cuartel
# ---------------------------------------------------------------------------

HOJA_APOC = "APORCIONAMIENTO"
MEAL_LETRAS = ("D", "A", "C")   # Desayuno · Almuerzo · Cena

def _tipo_aporc(m):
    m = (m or "").strip().upper()
    if not m: return "peld"
    if m == "BATUCO": return "batuco"
    if m in ("1", "EMERGENCIA", "UFEC", "ESTUDIANTES", "MZS", "LICENCIA", "LICENCIA P"): return "peld"
    if m in ("FUGA", "P. ESPECIAL", "F.U.", "ARRESTO", "PERMISO", "FRANCO",
             "UFEK", "DESPLIEGUE", "PRE DESPLIEGUE", "PAES"): return "off"
    return "peld"



def _asegurar_aporcionamiento(wb):
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    HOJA = "APORCIONAMIENTO"
    ws_orig = wb[_base_ro(wb)]
    personas = leer_personas(ws_orig)
    fechas = leer_fechas(ws_orig)

    apsoc = wb[HOJA] if HOJA in wb.sheetnames else None
    nuevo = (apsoc is None)

    default_font = Font(name='Calibri', size=10)
    fill_header = PatternFill('solid', fgColor='1F4E78')
    font_bold = Font(bold=True, color='FFFFFF', name='Calibri')
    thin = Side(style='thin', color='9DB8D2')

    if nuevo:
        apsoc = wb.create_sheet(HOJA)
        # Encabezado
        apsoc.merge_cells(start_row=1, start_column=4, end_row=1, end_column=10)
        apsoc.cell(1, 4).value = 'APORCIONAMIENTO — comida del día (D · A · C)'
        apsoc.cell(1, 4).font = Font(bold=True, size=14)
        apsoc.cell(2, 1).value = 'Marca cada celda con las letras de las comidas que el soldado toma ese día (ej.: "D A C", "D C", "A").'
        apsoc.cell(2, 1).font = Font(italic=True, color='595959')
        apsoc.cell(3, 1).value = 'N.°'
        apsoc.cell(3, 2).value = 'GRADO'
        apsoc.cell(3, 3).value = 'APELLIDOS Y NOMBRES'
        apsoc.cell(3, 4).value = 'RUN'
        apsoc.cell(3, 5).value = 'PROMO'
        for c in range(1, 6):
            cell = apsoc.cell(4, c)
            cell.fill = fill_header
            cell.font = font_bold
            cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
            cell.border = Border(*[thin]*4)
        # copiar el mapeo de fechas (col 6+)
        for col, f in fechas:
            apsoc.cell(3, col).value = f.strftime('%d/%m')
            apsoc.cell(3, col).font = Font(bold=True, color='FFFFFF', size=8)
            apsoc.cell(3, col).alignment = Alignment(horizontal='center', vertical='center')
            apsoc.cell(4, col).value = f
            cell = apsoc.cell(4, col)
            cell.fill = fill_header
            cell.font = font_bold
            cell.alignment = Alignment(horizontal='center', vertical='center')
            cell.border = Border(*[thin]*4)
        apsoc.column_dimensions['B'].width = 10
        apsoc.column_dimensions['C'].width = 36
        apsoc.column_dimensions['D'].width = 16
        apsoc.column_dimensions['E'].width = 10
        for c, _ in fechas:
            apsoc.column_dimensions[get_column_letter(c)].width = 9
        apsoc.freeze_panes = 'F5'
        apsoc.row_dimensions[3].height = 18
        apsoc.row_dimensions[4].height = 32

    # Asegurar que existe encabezado por cada fecha (las más nuevas se insertan si no existen)
    if not nuevo:
        # si faltan columnas de fechas nuevas, agregarlas al finaliz
        max_col = apsoc.max_column or 0
        # no hay una forma sencilla de extender headers en un sheet ya estructurado:
        # mejor considerar la hoja "como está" y llenar el mapeo de nuevo
        # sin tocar nada de lo existente.
        pass

    # Sincronizar filas de soldados por RUN (o por NOMBRE cuando falta el RUN)
    por_clave = {}
    for r in range(5, apsoc.max_row + 1):
        run_n = normalizar_run(apsoc.cell(r, 4).value)
        nom_n = normalizar(apsoc.cell(r, 3).value)
        clave = ('RUN:' + run_n) if run_n else (('NOM:' + nom_n) if nom_n else None)
        if clave:
            por_clave.setdefault(clave, r)
    for i, p in enumerate(personas, start=1):
        run_n = normalizar_run(p['run'])
        nom_n = normalizar(p['nombre'])
        clave = ('RUN:' + run_n) if run_n else ('NOM:' + nom_n)
        if clave in por_clave:
            fila = por_clave[clave]
        else:
            fila = apsoc.max_row + 1
            por_clave[clave] = fila
            apsoc.cell(fila, 1).value = i
            apsoc.cell(fila, 2).value = p.get('grado') or ''
            apsoc.cell(fila, 3).value = p['nombre']
            apsoc.cell(fila, 4).value = p['run']
            apsoc.cell(fila, 5).value = ''
        # ordenar el grado/run/promo siempre (no toca las comidas)
        apsoc.cell(fila, 1).value = i
        apsoc.cell(fila, 1).alignment = Alignment(horizontal='center')
        apsoc.cell(fila, 2).value = p.get('grado') or ''
        apsoc.cell(fila, 2).alignment = Alignment(horizontal='center')
        apsoc.cell(fila, 3).value = p['nombre']
        apsoc.cell(fila, 3).alignment = Alignment(horizontal='left', vertical='center')
        apsoc.cell(fila, 4).value = p['run']
        apsoc.cell(fila, 4).alignment = Alignment(horizontal='center')
    # Estirar altura
    for r in range(5, apsoc.max_row + 1):
        apsoc.row_dimensions[r].height = 22
    return apsoc, nuevo


def _fila_run_aporcionamiento(apsoc, ws_base, run_norm, nombre=""):
    """Fila del soldado en APORCIONAMIENTO — por RUN; si no hay, por nombre normalizado."""
    run_norm = normalizar_run(run_norm)
    nom_n = normalizar(nombre)
    for r in range(5, apsoc.max_row + 1):
        v = apsoc.cell(r, 4).value
        if normalizar_run(v) == run_norm and run_norm:
            return r
    if nom_n:
        for r in range(5, apsoc.max_row + 1):
            if normalizar(apsoc.cell(r, 3).value) == nom_n:
                return r
    return None


def _escribir_comidas_novedad(wb, persona_id, desde, hasta, desayuno, almuerzo, cena):
    """Limpia las comidas en el rango de la novedad y escribe las elegidas en el último día."""
    apsoc = wb[HOJA_APOC] if HOJA_APOC in wb.sheetnames else None
    if apsoc is None:
        apsoc, _ = _asegurar_aporcionamiento(wb)
    ws_base = wb[_base_ro(wb)]
    fechas = leer_fechas(ws_base)
    cols = {f: c for c, f in fechas}
    personas = leer_personas(ws_base)
    persona = buscar_persona(personas, persona_id)
    if not persona:
        return 0
    target = _fila_run_aporcionamiento(apsoc, ws_base, persona.get("run"), persona.get("nombre"))
    if target is None:
        return 0
    letras = []
    if desayuno: letras.append("D")
    if almuerzo: letras.append("A")
    if cena: letras.append("C")
    valor_final = " ".join(letras)
    tocadas = 0
    for f in sorted(cols):
        if f < desde or f > hasta:
            continue
        col = cols[f]
        if f < hasta:
            actual = apsoc.cell(target, col).value
            if (actual or "").strip():
                apsoc.cell(target, col).value = ""
                tocadas += 1
        else:
            if (apsoc.cell(target, col).value or "").strip() != valor_final:
                apsoc.cell(target, col).value = valor_final
                tocadas += 1
    return tocadas


# Respuesta completa del parte de aporcionamiento (lectura, sin efectos).
# Se invalida solo con el mtime del Excel: cualquier edición (toggle, novedad,
# marca, batuco) pasa por guardar_wb() y por tanto refresca el mtime.
import copy
_APOC_RESP_CACHE = {}


def api_aporcionamiento(fecha_txt=""):
    with _LOCK:
        fecha = parse_fecha(fecha_txt) or dt.date.today()
        try:
            _key = (str(ruta_excel()), os.path.getmtime(str(ruta_excel())),
                    fecha.isoformat(), dt.datetime.now().hour >= 14)
        except Exception:
            _key = None
        if _key:
            _cached = _APOC_RESP_CACHE.get(_key)
            if _cached is not None:
                return copy.deepcopy(_cached)
        wb = cargar_wb(read_only=True, data_only=True)
        ws_base = wb[_base_ro(wb)]
        # leer celdas de D/L/C desde APORCIONAMIENTO si existe; si no, dar valores por defecto
        apsoc = wb[HOJA_APOC] if HOJA_APOC in wb.sheetnames else None
        personas = _personas_clan(ws_base)
        fechas = _fechas_clan(ws_base)
        estudiantes = condicionales(wb)
        mapa = {f: c for c, f in fechas}
        col = mapa.get(fecha)
        if col is None:
            raise AppError("La fecha no existe en el rol.", "FUERA_ROL", 409)
        # Los que salen franco (calculado, misma regla que el rol/parte) están
        # FUERA de la unidad: no se aporcionan, salvo comida explícita escrita
        # en APORCIONAMIENTO (override manual por persona).
        arrestos = _arrestos_bloqueantes(wb, [fecha])
        franco_mapa = _francos_mapa(ws_base, personas, fecha, arrestos)
        regresos = _regresos_hoy(wb) if fecha == dt.date.today() else frozenset()
        reg14 = regresos_14(ws_base, personas, fecha)
        regresos_batuco = _regresos_batuco(ws_base, personas, fecha)
        items = []
        for p in personas:
            marca = marca_celda(ws_base.cell(p["fila"], col))
            grupo_franco = franco_mapa.get(p["id"])
            es_franco = (grupo_franco is not None) and (marca in ("", "LICENCIA P", "FRANCO"))
            tipo = _tipo_aporc(marca)
            if es_franco:
                tipo = "off"
                marca = "FRANCO"
            if p["id"] in reg14:
                es_franco = False
                tipo = "peld"
                marca = ""
            # leer letras de comidas desde APORCIONAMIENTO (RUN o nombre si falta)
            letras = ""
            if apsoc is not None:
                apro_person = _fila_run_aporcionamiento(apsoc, ws_base, p.get("run"), p.get("nombre"))
                if apro_person is not None:
                    v = apsoc.cell(apro_person, col).value
                    letras = (str(v).upper().strip() if v is not None else "")
            es_regreso_hoy = p["id"] in regresos or p["id"] in reg14
            es_regreso_batuco = p["id"] in regresos_batuco
            if p["id"] in reg14 and not letras:
                letras = "A C"  # llegó antes de las 14:00: almuerzo y cena
            elif es_regreso_hoy and not letras:
                letras = "C"   # regresa hoy → llega tarde, solo cena
            elif es_regreso_batuco and not letras and not marca:
                letras = "C"   # se presenta el miércoles de noche: solo cena
            elif tipo != "off" and not letras:
                letras = "D A C"
            elif (tipo == "off" and not letras and grupo_franco == "antiguos"
                  and fecha.weekday() == 4):
                letras = "D A"  # viernes: desayuno y almuerzo, sin cena
            elif (tipo == "off" and not letras and grupo_franco == "nuevos"
                  and fecha.weekday() in (5, 6)):
                letras = "D C"  # sáb–dom: desayuno y cena, sin almuerzo
            elif (tipo == "off" and not letras and grupo_franco == "postbatuco"):
                if fecha.weekday() == 4:
                    letras = "D A"  # sale el viernes después del almuerzo
                # sábado a martes: fuera de la unidad, sin comidas
            items.append({
                "id": p["id"],
                "nombre": p["nombre"],
                "run": p["run"],
                "grado": p["grado"],
                "marca": marca,
                "grupo": tipo,
                "franco": es_franco,
                "franco_grupo": grupo_franco or "",
                "comidas": letras,
                "condicion": ("UFEK + ESTUDIANTES" if normalizar(p["nombre"]) in leer_ufec(wb)
                              else "UFEC" if normalizar(p["nombre"]) in estudiantes else ""),
            })

        def cuenta(letra):
            n = 0
            for it in items:
                if letra in it["comidas"]:
                    n += 1
            return n

        def cuenta_por_cuartel(letra):
            pel = batuco = 0
            for it in items:
                if letra in it["comidas"]:
                    if it["grupo"] == "peld" or it["grupo"] == "off":
                        pel += 1
                    elif it["grupo"] == "batuco":
                        batuco += 1
            return {"peledue": pel, "batuco": batuco, "total": pel + batuco}

        resp = {
            "ok": True,
            "fecha": fecha.isoformat(),
            "fecha_texto": _fecha_parte(fecha),
            "fuerza": len(items),
            "peledue": sum(1 for x in items if x["grupo"] in ("peld", "disp")),
            "batuco": sum(1 for x in items if x["grupo"] == "batuco"),
            "off": sum(1 for x in items if x["grupo"] == "off"),
            "francos": sum(1 for x in items if x.get("franco")),
            "desayuno": cuenta_por_cuartel("D"),
            "almuerzo": cuenta_por_cuartel("A"),
            "cena": cuenta_por_cuartel("C"),
            "total_comidas": sum(cuenta_por_cuartel(l)["total"] for l in MEAL_LETRAS),
            "items": items,
        }
        if _key:
            _APOC_RESP_CACHE.clear()
            _APOC_RESP_CACHE[_key] = copy.deepcopy(resp)
        return resp


def api_aporcionamiento_imprimir(fecha_txt=""):
    """Genera el PARTE DE RANCHO oficial (plantilla del usuario) para la fecha."""
    import generar_rancho
    return generar_rancho.generar_parte_rancho(fecha_txt or "")


def api_aporcionamiento_guardar(data):
    with _LOCK:
        verificar_excel_cerrado()
        fecha = parse_fecha(str(data.get("fecha") or ""))
        persona_id = str(data.get("persona_id") or "").strip()
        comidas = str(data.get("comidas") or "").upper().strip()
        if not fecha:
            raise AppError("Indica una fecha valida (AAAA-MM-DD).", "FECHA")
        if not persona_id:
            raise AppError("Indica el soldado.", "DATOS")
        # Validacion simple: solo letras D, A, C y espacios
        for ch in comidas:
            if ch not in ("D", "A", "C", " "):
                raise AppError("Solo se permiten D, A y C en las comidas.", "DATOS")
        comidas = " ".join(comidas.split()) or " "

        wb = cargar_wb()
        apsoc, _ = _asegurar_aporcionamiento(wb)
        ws_base = wb[_base_ro(wb)]
        fechas = leer_fechas(ws_base)
        mapa = {f: c for c, f in fechas}
        col = mapa.get(fecha)
        if not col:
            raise AppError("La fecha no existe en el rol.", "FUERA_ROL", 409)

        # localizar fila de APORCIONAMIENTO usando el RUN del rol
        personas = leer_personas(ws_base)
        persona = buscar_persona(personas, persona_id)
        if not persona:
            raise AppError("El soldado indicado no existe.", "SIN_PERSONA", 404)
        run_p = normalizar_run(persona["run"])
        fila_target = None
        for r in range(5, apsoc.max_row + 1):
            v = apsoc.cell(r, 4).value
            if v and normalizar_run(v) == run_p:
                fila_target = r
                break
        if fila_target is None:
            # Soldado no estaba en la hoja: añadirlo al final
            r = apsoc.max_row + 1
            apsoc.cell(r, 1).value = r - 4
            apsoc.cell(r, 2).value = persona.get("grado") or ""
            apsoc.cell(r, 3).value = persona["nombre"]
            apsoc.cell(r, 4).value = persona["run"]
            apsoc.cell(r, 5).value = ""
            fila_target = r

        apsoc.cell(fila_target, col).value = comidas if comidas else ""
        guardar_wb(wb, "aporcionamiento")
        return {"ok": True, "cobertura": fila_target, "comidas": comidas, "fecha": fecha.isoformat()}


# ---------------------------------------------------------------------------
# Parte de Fuerza: fuerza, forman, faltan, batuco/guardia/emergencia/disponibles
# ---------------------------------------------------------------------------

# Caché de promos/años y de fechas: leer el workbook de a-uno-a-uno en modo
# read_only cuesta varios segundos por llamada (la UI refresca el parte
# varias veces por segundo). Se invalida con el mtime del Excel del rol.
_PROMOS_CACHE = {"key": None, "promo": None, "anios": None}
_FECHAS_CACHE = {"key": None, "fechas": None}
_PERSONAS_CACHE = {"key": None, "personas": None}


def _personas_clan(ws_base):
    try:
        key = os.path.getmtime(str(ruta_excel()))
    except Exception:
        key = None
    if key and _PERSONAS_CACHE["key"] == key:
        return _PERSONAS_CACHE["personas"]
    personas = leer_personas(ws_base)
    if key:
        _PERSONAS_CACHE.update(key=key, personas=personas)
    return personas


def _fechas_clan(ws_base):
    try:
        key = os.path.getmtime(str(ruta_excel()))
    except Exception:
        key = None
    if key and _FECHAS_CACHE["key"] == key:
        return _FECHAS_CACHE["fechas"]
    fechas = leer_fechas(ws_base)
    if key:
        _FECHAS_CACHE.update(key=key, fechas=fechas)
    return fechas


def _promos_clan(ws_base):
    try:
        key = os.path.getmtime(str(ruta_excel()))
    except Exception:
        key = None
    if key and _PROMOS_CACHE["key"] == key:
        return _PROMOS_CACHE["promo"], _PROMOS_CACHE["anios"]
    promo = promos_por_run_rol(ws_base)
    anios = promos_rol(ws_base)
    if key:
        _PROMOS_CACHE.update(key=key, promo=promo, anios=anios)
    return promo, anios


def regresos_14(ws_base, personas, fecha=None):
    """Ids con FRANCO/PAES cuyo permiso termina hoy y ya pasaron las 14:00.

    Antes de las 14:00 siguen fuera de la unidad; desde las 14:00 se los
    considera presentes para el panel, el parte de fuerza y el aporcionamiento.
    """
    ahora = dt.datetime.now()
    fecha = fecha or ahora.date()
    if ahora.date() != fecha or ahora.hour < 14:
        return frozenset()
    mapa = {f: c for c, f in _fechas_clan(ws_base)}
    c_hoy = mapa.get(fecha)
    if c_hoy is None:
        return frozenset()
    c_man = mapa.get(fecha + dt.timedelta(days=1))
    ids = set()
    for per in personas:
        m = marca_celda(ws_base.cell(per["fila"], c_hoy))
        if m not in ("FRANCO", "PAES"):
            continue
        m2 = marca_celda(ws_base.cell(per["fila"], c_man)) if c_man else ""
        if m2 not in ("FRANCO", "PAES"):
            ids.add(per["id"])
    return frozenset(ids)


def _regresos_hoy(wb):
    """IDs de soldados cuya novedad de PERMISO/LICENCIA/... termina hoy.

    Significa que regresan hoy del cuartel y deben ser aporcionados sólo
    con CENA (llegarán durante el día, no participarán de desayuno/almuerzo).
    """
    hoy_ = dt.date.today()
    ids = set()
    if HOJA_NOVEDADES not in wb.sheetnames:
        return frozenset()
    for nov in leer_novedades(wb[HOJA_NOVEDADES]):
        if nov["estado"] not in ("APROBADA", "CUMPLIDA", "PENDIENTE"):
            continue
        if str(nov.get("tipo")) not in ("PERMISO", "LICENCIA", "LICENCIA P", "P. ESPECIAL"):
            continue
        until = parse_fecha(nov.get("hasta") or "")
        if until and until == hoy_:
            if pid := nov.get("persona_id"):
                ids.add(pid)
    return frozenset(ids)


def _arrestos_bloqueantes(wb, dias):
    """IDs de soldados con una novedad ARRESTO activa que cubre alguno de `dias`."""
    if HOJA_NOVEDADES not in wb.sheetnames:
        return set()
    ws = wb[HOJA_NOVEDADES]
    d_set = set(dias)
    res = set()
    for nov in leer_novedades(ws):
        if nov["tipo"] != "ARRESTO":
            continue
        if nov["estado"] in ("RECHAZADA", "ANULADA", "CUMPLIDA"):
            continue
        desde = parse_fecha(nov["desde"])
        hasta = parse_fecha(nov["hasta"]) or dt.date.max
        if not desde:
            continue
        f = desde
        while f <= hasta:
            if f in d_set:
                res.add(nov["persona_id"])
                romper = True
                break
            f += dt.timedelta(days=1)
            if f > hasta:
                break
    return res


def _franco_postbatuco_excluido(viernes):
    """True si el franco post-Batuco está cancelado o la ventana se excluyó a mano."""
    try:
        ruta = DIR_BASE / "DATOS" / "franco_postbatuco_excluir.json"
        datos = json.loads(ruta.read_text(encoding="utf-8"))
        if isinstance(datos, dict):
            if datos.get("activo") is False:
                return True
            semanas = datos.get("semanas", [])
        else:
            semanas = datos
        return viernes.isoformat() in {str(x) for x in (semanas or [])}
    except Exception:
        return False


def _francos_post_batuco(ws_base, personas, fecha, arrestos=(), promo_por_run=None,
                         anios=None):
    """Franco extendido de la promo nueva tras una semana de Batuco.

    Regla: quien fue a Batuco la semana anterior (viernes → jueves) sale franco
    desde el viernes de regreso hasta el martes, y se presenta el miércoles.
    Solo aplica a la promo más nueva (los "nuevos", hoy 2007) y no a los
    arrestados. Durante esos días tampoco pueden cubrir guardia ni emergencia.
    """
    wd = fecha.weekday()
    if wd not in (4, 5, 6, 0, 1):   # viernes, sábado, domingo, lunes, martes
        return {}
    if promo_por_run is None or anios is None:
        promo_por_run, anios = _promos_clan(ws_base)
    if not anios:
        return {}
    nuevo = anios[-1]
    fechas = _fechas_clan(ws_base)
    mapa = {f: c for c, f in fechas}
    vie_act = viernes_semana(fecha)
    if _franco_postbatuco_excluido(vie_act):
        return {}
    vie_prev = vie_act - dt.timedelta(days=7)
    cols_prev = [mapa.get(vie_prev + dt.timedelta(days=k)) for k in range(7)]
    cols_act = [mapa.get(vie_act + dt.timedelta(days=k)) for k in range(7)]
    cols_win = [mapa.get(vie_act + dt.timedelta(days=k)) for k in range(5)]
    col_hoy = mapa.get(fecha)
    arrestos = set(arrestos or ())
    candidatos = []
    for p in personas:
        if p["id"] in arrestos:
            continue
        if promo_por_run.get(normalizar_run(p["run"])) != nuevo:
            continue
        # Si está en Batuco esta semana, no está de franco.
        if any(c and marca_celda(ws_base.cell(p["fila"], c)) == "BATUCO" for c in cols_act):
            continue
        if any(c and marca_celda(ws_base.cell(p["fila"], c)) == "BATUCO" for c in cols_prev):
            candidatos.append(p)

    # Si la semana ya tiene etiquetas FRANCO escritas en el rol, mandan ellas:
    # así el usuario puede borrar la celda de quien no pueda salir por motivos
    # personales. Si la semana todavía no está rotulada, se calcula la regla.
    rotulada = any(
        c and marca_celda(ws_base.cell(p["fila"], c)) == "FRANCO"
        for p in candidatos for c in cols_win
    )
    res = {}
    for p in candidatos:
        marca_hoy = marca_celda(ws_base.cell(p["fila"], col_hoy)) if col_hoy else ""
        if marca_hoy and marca_hoy != "FRANCO":
            continue        # permiso/licencia/servicio/etc.: no está de franco
        if rotulada and marca_hoy != "FRANCO":
            continue        # el usuario borró su etiqueta: no sale franco
        res[p["id"]] = "postbatuco"
    return res


def _regresos_batuco(ws_base, personas, fecha, promo_por_run=None, anios=None):
    """IDs de la promo nueva que se presentan hoy tras una semana de Batuco.

    La regla del franco post-Batuco es viernes → martes: el miércoles llegan
    de noche, así que ese día solo se les aporciona la cena.
    """
    if fecha.weekday() != 2:      # solo miércoles
        return set()
    if promo_por_run is None or anios is None:
        promo_por_run, anios = _promos_clan(ws_base)
    if not anios:
        return set()
    nuevo = anios[-1]
    fechas = _fechas_clan(ws_base)
    mapa = {f: c for c, f in fechas}
    vie_prev = viernes_semana(fecha) - dt.timedelta(days=7)
    cols_prev = [mapa.get(vie_prev + dt.timedelta(days=k)) for k in range(7)]
    ventana = [mapa.get(vie_prev + dt.timedelta(days=7 + k)) for k in range(5)]
    res = set()
    for p in personas:
        if promo_por_run.get(normalizar_run(p["run"])) != nuevo:
            continue
        if not any(c and marca_celda(ws_base.cell(p["fila"], c)) == "BATUCO"
                   for c in cols_prev):
            continue
        # Solo quien efectivamente tomó el franco post-Batuco se presenta el
        # miércoles de noche; los arrestados o excluidos no.
        if any(c and marca_celda(ws_base.cell(p["fila"], c)) == "FRANCO"
               for c in ventana):
            res.add(p["id"])
    return res


def _francos_mapa(ws_base, personas, fecha, arrestos=()):
    """IDs → grupo ("antiguos" / "nuevos" / "postbatuco") de quienes salen franco.

    Antiguos (promo más antigua, hoy 2005/2006): franco vie–sab–dom.
    Nuevos y sin promo: sáb–dom.
    Nuevos que vuelven de Batuco: franco vie–mar y se presentan el miércoles.
    Solo si no tienen marca que bloquea en vie/sáb/dom del fin de semana.
    Un soldado en arresto (APROBADA/PENDIENTE) no puede salir franco.
    """
    wd = fecha.weekday()
    arrestos = set(arrestos or ())
    promo_por_run, anios = _promos_clan(ws_base)
    franco = _francos_post_batuco(ws_base, personas, fecha, arrestos,
                                  promo_por_run, anios)
    if wd not in (4, 5, 6):
        return franco
    vie = fecha - dt.timedelta(days=wd - 4)
    sab = vie + dt.timedelta(days=1)
    dom = vie + dt.timedelta(days=2)
    fechas = _fechas_clan(ws_base)
    mapa = {f: c for c, f in fechas}
    cols = [mapa.get(d) for d in (vie, sab, dom)]
    for p in personas:
        if p["id"] in arrestos:
            continue  # en arresto: no sale franco
        if p["id"] in franco:
            continue  # ya salió franco (p. ej. post-Batuco)
        marcas_finde = [marca_celda(ws_base.cell(p["fila"], c))
                        for c in cols if c]
        if "FRANCO" in marcas_finde:
            franco[p["id"]] = "postbatuco"   # etiqueta escrita a mano
            continue
        if any(m in MARCAS_NO_FRANCO for m in marcas_finde):
            continue
        promo = promo_por_run.get(normalizar_run(p["run"]))
        grupo = clasificar_promo(promo, anios)
        if grupo == "antiguos":
            franco.setdefault(p["id"], "antiguos")
        elif wd in (5, 6):
            franco.setdefault(p["id"], "nuevos")
    return franco


def _francos_fecha(ws_base, personas, fecha, arrestos=()):
    """IDs de soldados que están franco en `fecha` (misma regla que la grilla)."""
    return set(_francos_mapa(ws_base, personas, fecha, arrestos))


def _tipo_parte_fuerza(m):
    m = (m or "").strip().upper()
    if not m:
        return "disp"
    if m == "BATUCO":
        return "batuco"
    if m == "1":
        return "guardia"
    if m in ("EMERGENCIA", "EMG", "E"):
        return "emergencia"
    # LICENCIA y LICENCIA P se cumplen EN el regimiento: cuentan como FORMAN,
    # pero se muestran en un grupo aparte («Con licencia»).
    if m in ("LICENCIA", "LICENCIA P"):
        return "licencia"
    # FALTAN = FUGA, FRANCO, PERMISO, P. ESPECIAL, F.U. y PAES (fuera de la unidad).
    if m in ("FUGA", "FRANCO", "PERMISO", "P. ESPECIAL", "F.U.", "PAES"):
        return "off"
    return "disp"


def _candidatos_batuco_rapido(ws, f, personas, fechas, mapa, excluir_ids=None):
    """Candidatos a Batuco leyendo celdas directas (sin hoja read-only)."""
    excluir_ids = excluir_ids or set()
    celdas = ws._cells

    def marca(p, d):
        c = celdas.get((p["fila"], mapa[d]))
        return marca_celda(c) if c is not None else ""

    base = _semana_batuco_desde(f)[0]
    dias = [d for d in _semana_batuco_desde(f) if d in mapa]
    puntos = {}
    for p in personas:
        n = 0
        for c, ff in fechas:
            cel = celdas.get((p["fila"], c))
            m = marca_celda(cel) if cel is not None else ""
            if m in ("1", "EMERGENCIA"):
                n += 3
            elif m == "BATUCO":
                n += 2
        puntos[p["id"]] = n

    candidatos, excluidos = [], []
    for p in personas:
        if p["id"] in excluir_ids:
            excluidos.append({"nombre": p["nombre"], "motivo": "Solicitud pendiente esa semana"})
            continue
        if any(marca(p, d) in MARCAS_BLOQUEAN or marca(p, d) == "MZS" for d in dias):
            excluidos.append({"nombre": p["nombre"], "motivo": "Tiene marca en la semana"})
            continue
        if any(marca(p, base + dt.timedelta(days=off + k)) == "BATUCO"
               for off in (-7, 7) for k in range(7)
               if base + dt.timedelta(days=off + k) in mapa):
            excluidos.append({"nombre": p["nombre"],
                              "motivo": "Va Batuco la semana anterior o siguiente"})
            continue
        candidatos.append({
            "id": p["id"], "nombre": p["nombre"], "grado": p.get("grado", ""),
            "run": p["run"], "puntos": puntos[p["id"]], "actual": "",
            "pendiente": False,
        })
    candidatos.sort(key=lambda x: (x["puntos"], normalizar(x["nombre"])))
    return {
        "candidatos": candidatos,
        "excluidos": excluidos,
        "puntos_por_id": puntos,
        "semana": {"viernes": base.isoformat(),
                   "desde": dias[0].isoformat() if dias else base.isoformat(),
                   "hasta": dias[-1].isoformat() if dias else base.isoformat(),
                   "dias": len(dias)},
    }


def api_rol_intercambiar_opciones(fecha_txt="", marca=""):
    """Quien tiene el servicio (sale) y quien puede tomarlo (entra) en `fecha`."""
    with _LOCK:
        f = parse_fecha(fecha_txt)
        if not f:
            raise AppError("Indica una fecha valida (AAAA-MM-DD).", "FECHA")
        marca = _marca_rol(marca)
        if marca not in ("1", "EMERGENCIA", "BATUCO"):
            marca = "1"
        wb = cargar_wb(data_only=True)
        ws = wb[_base_ro(wb)]
        personas = leer_personas(ws)
        fechas = leer_fechas(ws)
        mapa = {ff: c for c, ff in fechas}
        col = mapa.get(f)
        if col is None:
            raise AppError(f"La fecha {f.isoformat()} no existe en el rol.", "FUERA_ROL", 409)
        if marca == "BATUCO":
            dias = [d for d in _semana_batuco_desde(f) if d in mapa]
            asignados = []
            for p in personas:
                if any(marca_celda(ws.cell(p["fila"], mapa[d])) == "BATUCO" for d in dias):
                    asignados.append({"id": p["id"], "nombre": p["nombre"],
                                      "grado": p["grado"], "run": p["run"],
                                      "pendiente": False})
            excluir = _ids_pendientes_bloqueantes(wb, dias)
            res = _candidatos_batuco_rapido(ws, f, personas, fechas, mapa, excluir)
            ids_batuco = {p["id"] for p in asignados}
            puntos = res["puntos_por_id"]
            disponibles = []
            for p in personas:
                if p["id"] in ids_batuco:
                    continue
                marcas = [marca_celda(ws.cell(p["fila"], mapa[d])) for d in dias]
                conflictos = []
                servicios = [m for m in marcas if m in ("1", "EMERGENCIA")]
                if servicios:
                    conflictos.append(f"{len(servicios)} servicio(s) se reubican")
                if "FRANCO" in marcas:
                    conflictos.append("franco se quita")
                if any(m in ("LICENCIA", "PERMISO", "F.U.", "FUGA") for m in marcas):
                    conflictos.append("marca de ausencia se sobrescribe")
                base = dias[0]
                if any(marca_celda(ws.cell(p["fila"], mapa[d])) == "BATUCO"
                       for off in (-7, 7) for k in range(7)
                       for d in [base + dt.timedelta(days=off + k)]
                       if d in mapa):
                    conflictos.append("Batuco semana vecina")
                disponibles.append({
                    "id": p["id"], "nombre": p["nombre"], "grado": p.get("grado", ""),
                    "run": p["run"], "puntos": puntos.get(p["id"], 0),
                    "actual": next((m for m in marcas if m), ""),
                    "pendiente": p["id"] in excluir,
                    "conflictos": conflictos,
                })
            disponibles.sort(key=lambda x: (x["puntos"], normalizar(x["nombre"])))
            return {"ok": True, "fecha": f.isoformat(), "marca": "BATUCO",
                    "asignados": sorted(asignados, key=lambda x: x["nombre"]),
                    "disponibles": disponibles,
                    "semana": res["semana"],
                    "avisos": ["Puedes elegir cualquier soldado del rol; los conflictos se gestionan solos."] + [f"{x['nombre']}: {x['motivo']}" for x in res["excluidos"][:5]]}
        pendientes = _ids_pendientes_bloqueantes(wb, [f])
        asignados, disponibles = [], []
        for p in personas:
            actual = marca_celda(ws.cell(p["fila"], col))
            pend = p["id"] in pendientes
            if actual == marca:
                asignados.append({"id": p["id"], "nombre": p["nombre"],
                                  "grado": p["grado"], "run": p["run"],
                                  "pendiente": pend})
            elif actual in ("", "UFEC", "ESTUDIANTES", "MZS"):
                disponibles.append({"id": p["id"], "nombre": p["nombre"],
                                    "grado": p["grado"], "run": p["run"],
                                    "actual": actual, "pendiente": pend})
        asignados.sort(key=lambda x: x["nombre"])
        disponibles.sort(key=lambda x: x["nombre"])
        return {"ok": True, "fecha": f.isoformat(), "marca": marca,
                "asignados": asignados, "disponibles": disponibles}


def api_rol_intercambiar(data):
    """Intercambio de servicio (guardia/emergencia) entre dos soldados en `fecha`.

    Limpia la celda de quien sale y escribe la marca a quien entra. Auditoria
    con id vacio (flujos manuales): ambos quedan como ajuste manual.
    """
    with _LOCK:
        verificar_excel_cerrado()
        data = data or {}
        f = parse_fecha(str(data.get("fecha") or ""))
        if not f:
            raise AppError("Indica una fecha valida (AAAA-MM-DD).", "FECHA")
        marca = _marca_rol(str(data.get("marca") or "1"))
        if marca not in ("1", "EMERGENCIA", "BATUCO"):
            raise AppError("Solo guardia (1), emergencia o BATUCO.", "MARCA")
        sale_id = str(data.get("sale_id") or "").strip()
        entra_id = str(data.get("entra_id") or "").strip()
        if not sale_id or not entra_id:
            raise AppError("Indica quien sale y quien entra.", "DATOS")
        if sale_id == entra_id:
            raise AppError("Quien sale y quien entra no pueden ser la misma persona.", "DATOS")
        servicio = "guardia" if marca == "1" else "emergencia"
        wb = cargar_wb()
        asegurar_hojas(wb)
        ws = wb[_base_ro(wb)]
        ws_aud = wb[HOJA_AUDITORIA]
        personas = leer_personas(ws)
        sale = buscar_persona(personas, sale_id)
        entra = buscar_persona(personas, entra_id)
        if not sale or not entra:
            raise AppError("No se encontro a uno de los soldados.", "PERSONA", 404)
        fechas = leer_fechas(ws)
        mapa = {ff: c for c, ff in fechas}
        col = mapa.get(f)
        if col is None:
            raise AppError(f"La fecha {f.isoformat()} no existe en el rol.", "FUERA_ROL", 409)
        if marca == "BATUCO":
            return _intercambiar_batuco(wb, ws, ws_aud, personas, fechas, mapa,
                                        f, sale, entra)
        cell_sale = ws.cell(sale["fila"], col)
        cell_entra = ws.cell(entra["fila"], col)
        if isinstance(cell_sale, MergedCell) or isinstance(cell_entra, MergedCell):
            raise AppError("Una celda combinada impide el cambio.", "CELDA_COMBINADA", 409)
        actual_sale = marca_celda(cell_sale)
        if actual_sale != marca:
            raise AppError(
                f"{sale['nombre']} no tiene {servicio} el {f.strftime('%d-%m-%Y')} (tiene: {actual_sale or 'nada'}).",
                "SIN_SERVICIO", 409)
        actual_entra = marca_celda(cell_entra)
        if actual_entra not in ("", "UFEC", "ESTUDIANTES", "MZS"):
            raise AppError(
                f"{entra['nombre']} no esta disponible ese dia (tiene: {actual_entra or 'una marca'}).",
                "NO_DISPONIBLE", 409)
        pendientes = _ids_pendientes_bloqueantes(wb, [f])
        avisos = []
        if entra["id"] in pendientes:
            avisos.append(f"{entra['nombre']} tiene una solicitud PENDIENTE que cubre ese dia.")
        if sale["id"] in pendientes:
            avisos.append(f"{sale['nombre']} tenia una solicitud PENDIENTE; manda el cambio manual.")
        ahora = dt.datetime.now().strftime("%d-%m-%Y %H:%M:%S")
        prev_color_sale = _color_sig_str(cell_sale)
        prev_color_entra = _color_sig_str(cell_entra)
        aplicar_marca(cell_sale, "")
        aplicar_marca(cell_entra, marca)
        for run, nombre, previo, nuevo, prevc in (
            (sale["run"], sale["nombre"], marca, "", prev_color_sale),
            (entra["run"], entra["nombre"], actual_entra, marca, prev_color_entra),
        ):
            ws_aud.append(["", run, nombre, f.isoformat(), previo, nuevo, ahora, prevc])
            r = ws_aud.max_row
            ws_aud.cell(r, 4).number_format = "DD-MM-YYYY"
            ws_aud.cell(r, 4).alignment = CENTER
            for c in range(1, 9):
                ws_aud.cell(r, c).border = BORDER
        guardar_wb(wb, "rol-intercambiar")
        registrar_ajuste_manual(sale["id"], [f.isoformat()], "")
        registrar_ajuste_manual(entra["id"], [f.isoformat()], marca)
        return {"ok": True,
                "avisos": avisos,
                "fecha": f.isoformat(),
                "marca": marca,
                "servicio": servicio,
                "sale": {"id": sale["id"], "nombre": sale["nombre"]},
                "entra": {"id": entra["id"], "nombre": entra["nombre"]}}


def _elegir_reemplazo_servicio(ws, personas, mapa, f, tipo, excluir_ids):
    """Soldado libre para tomar una guardia/emergencia liberada por un cambio."""
    col = mapa.get(f)
    if col is None:
        return None
    for q in personas:
        if q["id"] in excluir_ids:
            continue
        if marca_celda(ws.cell(q["fila"], col)):
            continue
        if tipo == "1":
            libre = True
            for k in (-2, -1, 1, 2):
                cc = mapa.get(f + dt.timedelta(days=k))
                if cc and marca_celda(ws.cell(q["fila"], cc)) == "1":
                    libre = False
                    break
            if not libre:
                continue
        return q
    return None


def _intercambiar_batuco(wb, ws, ws_aud, personas, fechas, mapa, f, sale, entra):
    """Cambia un soldado de Batuco por otro en toda la semana (vie→jue).

    También traslada la ventana de franco post-Batuco (vie→mié de la semana
    siguiente) y reubica cualquier servicio que el entrante tuviera en ella.
    """
    dias = [d for d in _semana_batuco_desde(f) if d in mapa]
    if not dias:
        raise AppError("Esa semana no está completa en el rol.", "FUERA_ROL", 409)
    v = dias[0]
    if not any(marca_celda(ws.cell(sale["fila"], mapa[d])) == "BATUCO" for d in dias):
        raise AppError(f"{sale['nombre']} no está en Batuco esa semana.", "SIN_BATUCO", 409)
    # El entrante puede ser CUALQUIER soldado del rol: si tiene servicio en la
    # semana se reubica, y si tiene franco u otra marca se avisa y se sobrescribe.
    avisos = []
    servicios_reubicados = []
    for d in dias:
        cell = ws.cell(entra["fila"], mapa[d])
        if isinstance(cell, MergedCell):
            raise AppError("Una celda combinada impide el cambio.", "CELDA_COMBINADA", 409)
        m = marca_celda(cell)
        if not m:
            continue
        if m in ("1", "EMERGENCIA"):
            ocupados = {q["id"] for q in personas
                        if marca_celda(ws.cell(q["fila"], mapa[d]))}
            reemplazo = _elegir_reemplazo_servicio(
                ws, personas, mapa, d, m, {entra["id"]} | ocupados)
            if reemplazo:
                aplicar_marca(ws.cell(reemplazo["fila"], mapa[d]),
                              1 if m == "1" else "EMERGENCIA")
                servicios_reubicados.append({
                    "de": entra["nombre"], "fecha": d.isoformat(),
                    "servicio": m, "a": reemplazo["nombre"],
                })
                avisos.append(f"{entra['nombre']} tenía {m} el {d.strftime('%d-%m')}; lo toma {reemplazo['nombre']}.")
            else:
                avisos.append(f"{entra['nombre']} tenía {m} el {d.strftime('%d-%m')} y no se pudo reubicar.")
        elif m == "FRANCO":
            avisos.append(f"{entra['nombre']} tenía FRANCO el {d.strftime('%d-%m')}; se quita porque va a Batuco.")
        elif m in ("LICENCIA", "LICENCIA P", "PERMISO", "F.U.", "FUGA"):
            avisos.append(f"{entra['nombre']} tenía {m} el {d.strftime('%d-%m')}; se sobrescribe. Revisa la novedad.")
    for off in (-7, 7):
        ady = [v + dt.timedelta(days=off + k) for k in range(7)]
        if any(d in mapa and marca_celda(ws.cell(entra["fila"], mapa[d])) == "BATUCO"
               for d in ady):
            lado = "anterior" if off < 0 else "siguiente"
            avisos.append(f"{entra['nombre']} también va a Batuco la semana {lado} (revisa el descanso).")

    pend = _ids_pendientes_bloqueantes(wb, dias)
    if entra["id"] in pend:
        avisos.append(f"{entra['nombre']} tiene una solicitud PENDIENTE en esa semana.")
    ahora = dt.datetime.now().strftime("%d-%m-%Y %H:%M:%S")

    for d in dias:
        col = mapa[d]
        c1 = ws.cell(sale["fila"], col)
        c2 = ws.cell(entra["fila"], col)
        p1 = normalizar_marca(c1.value) if c1.value is not None else "BATUCO"
        p2 = normalizar_marca(c2.value) if c2.value is not None else ""
        c1_color, c2_color = _color_sig_str(c1), _color_sig_str(c2)
        aplicar_marca(c1, "")
        aplicar_marca(c2, "BATUCO")
        for run, nombre, previo, nuevo, prevc in (
            (sale["run"], sale["nombre"], p1, "", c1_color),
            (entra["run"], entra["nombre"], p2, "BATUCO", c2_color),
        ):
            ws_aud.append(["", run, nombre, d.isoformat(), previo, nuevo, ahora, prevc])
            r = ws_aud.max_row
            ws_aud.cell(r, 4).number_format = "DD-MM-YYYY"
            ws_aud.cell(r, 4).alignment = CENTER
            for c in range(1, 9):
                ws_aud.cell(r, c).border = BORDER

    # Franco post-Batuco: se mueve con el soldado que efectivamente fue.
    ventana = [v + dt.timedelta(days=k) for k in range(7, 13)
               if v + dt.timedelta(days=k) in mapa]
    franco_movido = 0
    servicios_movidos = []
    excluir = {sale["id"], entra["id"]}
    for d in ventana:
        col = mapa[d]
        c1 = ws.cell(sale["fila"], col)
        if marca_celda(c1) == "FRANCO":
            aplicar_marca(c1, "")
        c2 = ws.cell(entra["fila"], col)
        m2 = marca_celda(c2)
        if m2 in ("1", "EMERGENCIA"):
            reemplazo = _elegir_reemplazo_servicio(
                ws, personas, mapa, d, m2, excluir | {q["id"] for q in personas
                if marca_celda(ws.cell(q["fila"], col)) == "FRANCO"})
            if reemplazo:
                aplicar_marca(ws.cell(reemplazo["fila"], col),
                              1 if m2 == "1" else "EMERGENCIA")
                servicios_movidos.append({
                    "de": entra["nombre"], "fecha": d.isoformat(),
                    "servicio": m2, "a": reemplazo["nombre"],
                })
                excluir.add(reemplazo["id"])
        if m2 in ("", "LICENCIA P", "1", "EMERGENCIA"):
            aplicar_marca(c2, "FRANCO")
            franco_movido += 1

    guardar_wb(wb, "rol-cambiar-batuco")
    registrar_ajuste_manual(sale["id"], [d.isoformat() for d in dias], "")
    registrar_ajuste_manual(entra["id"], [d.isoformat() for d in dias], "BATUCO")
    return {
        "ok": True,
        "avisos": avisos,
        "fecha": f.isoformat(),
        "marca": "BATUCO",
        "servicio": "batuco",
        "semana": {"desde": dias[0].isoformat(), "hasta": dias[-1].isoformat()},
        "sale": {"id": sale["id"], "nombre": sale["nombre"]},
        "entra": {"id": entra["id"], "nombre": entra["nombre"]},
        "franco_movido": franco_movido,
        "servicios_movidos": servicios_reubicados + servicios_movidos,
    }


def _semana_batuco_desde(f):
    """Semana Batuco (viernes a jueves) que contiene a f."""
    dow = f.weekday()
    v = f - dt.timedelta(days=(dow - 4) % 7) if dow >= 4 else f - dt.timedelta(days=dow + 3)
    return [v + dt.timedelta(days=k) for k in range(7)]


def api_batuco_sugerir(fecha_txt=""):
    """Candidatos para completar la semana de Batuco (para llegar a 16)."""
    with _LOCK:
        f = parse_fecha(fecha_txt) if fecha_txt else dt.date.today()
        if not f:
            raise AppError("Fecha no valida.", "FECHA")
        wb = cargar_wb()
        ws = wb[_base_ro(wb)]
        personas = leer_personas(ws)
        fechas = leer_fechas(ws)
        mapa = {ff: c for c, ff in fechas}
        estudiantes = condicionales(wb)
        dias = _semana_batuco_desde(f)
        excluir = _ids_pendientes_bloqueantes(wb, dias)
        res = calcular_candidatos_batuco(wb, "", f, fechas, mapa, personas, estudiantes,
                                           excluir_ids=excluir)
        return {
            "ok": True,
            "semana": res["semana"],
            "candidatos": res["candidatos"][:8],
        }


def api_batuco_completar(data):
    """Asigna a un soldado la semana completa de Batuco (Vie→Jue) para llegar a 16."""
    with _LOCK:
        verificar_excel_cerrado()
        f = parse_fecha(str((data or {}).get("fecha") or ""))
        persona_id_txt = str((data or {}).get("persona_id") or "").strip()
        if not f:
            raise AppError("Fecha no valida.", "FECHA")
        if not persona_id_txt:
            raise AppError("Indica la persona a asignar.", "PERSONA")
        wb = cargar_wb()
        asegurar_hojas(wb)
        ws = wb[_base_ro(wb)]
        ws_aud = wb[HOJA_AUDITORIA]
        personas = leer_personas(ws)
        p = buscar_persona(personas, persona_id_txt)
        if not p:
            raise AppError("El soldado no existe.", "PERSONA", 404)
        fechas = leer_fechas(ws)
        mapa = {ff: c for c, ff in fechas}
        dias = _semana_batuco_desde(f)
        # validar elegibilidad
        for d in dias:
            col = mapa.get(d)
            if not col:
                raise AppError(f"La fecha {d} no existe en el rol.", "FUERA_ROL", 409)
            cell = ws.cell(p["fila"], col)
            if isinstance(cell, MergedCell):
                raise AppError("La celda esta combinada y no se puede modificar.", "CELDA_COMBINADA", 409)
            m = marca_celda(cell)
            if m in MARCAS_BLOQUEAN or m == "MZS":
                raise AppError(
                    f"{p['nombre']} tiene marca {m or '—'} el {d.strftime('%d-%m')} y no puede tomar Batuco.",
                    "NO_ELEGIBLE", 409)
        pendientes = _ids_pendientes_bloqueantes(wb, dias)
        if persona_id_txt in pendientes:
            raise AppError(
                f"{p['nombre']} tiene una solicitud pendiente de aprobar esa semana.",
                "PENDIENTE", 409)
        ahora = dt.datetime.now().strftime("%d-%m-%Y %H:%M:%S")
        asignadas = 0
        for d in dias:
            col = mapa.get(d)
            cell = ws.cell(p["fila"], col)
            previo = normalizar_marca(cell.value) if cell.value is not None else ""
            prev_color = _color_sig_str(cell)
            aplicar_marca(cell, "BATUCO")
            ws_aud.append([
                "", p["run"], p["nombre"], d.isoformat(),
                previo, "BATUCO", ahora, prev_color,
            ])
            r = ws_aud.max_row
            ws_aud.cell(r, 4).number_format = "DD-MM-YYYY"
            ws_aud.cell(r, 4).alignment = CENTER
            asignadas += 1
        guardar_wb(wb, "batuco-completar")
        return {
            "ok": True,
            "asignadas": asignadas,
            "persona": p["nombre"],
            "semana": {"desde": dias[0].isoformat(), "hasta": dias[-1].isoformat()},
        }


def api_validar_parcial():
    """Detecta dias incompletos (menos de 6 guardias o menos de 6 emergencias)."""
    with _LOCK:
        wb = cargar_wb()
        if _base_ro(wb) not in wb.sheetnames:
            raise AppError("El Excel no tiene la hoja del rol real.", "SIN_HOJA1", 409)
        ws = wb[_base_ro(wb)]
        personas = leer_personas(ws)
        fechas = leer_fechas(ws)
        hoy = dt.date.today()
        incompletos = []
        novedades = leer_novedades(wb[HOJA_NOVEDADES]) if HOJA_NOVEDADES in wb.sheetnames else []

        # Después de la última semana de Batuco empiezan las vacaciones:
        # no se exigen 16 Batuco en esas fechas (PPT del Comandante).
        fechas_batuco = []
        for col, f in fechas:
            ff = f.date() if isinstance(f, dt.datetime) else f
            if any(str(ws.cell(p["fila"], col).value or "").strip().upper() == "BATUCO"
                   for p in personas):
                fechas_batuco.append(ff)
        ultima_batuco = max(fechas_batuco) if fechas_batuco else None

        def _pendientes_en(f):
            ids = set()
            for nov in novedades:
                if nov["estado"] != "PENDIENTE" or not nov["bloquea"]:
                    continue
                desde = parse_fecha(nov["desde"]) or dt.date.max
                hasta = parse_fecha(nov["hasta"]) or desde
                if desde <= f <= hasta:
                    ids.add(nov["persona_id"])
            return ids

        for col, f in fechas:
            if isinstance(f, dt.datetime):
                f = f.date()
            if f < hoy:
                continue
            pendientes = _pendientes_en(f)
            g = e = b = 0
            for p in personas:
                m = marca_celda(ws.cell(p["fila"], col))
                if m == "1":
                    if p["id"] not in pendientes:
                        g += 1
                elif m == "EMERGENCIA":
                    if p["id"] not in pendientes:
                        e += 1
                elif m == "BATUCO":
                    b += 1
            faltan_g = max(0, 6 - g)
            faltan_e = max(0, 6 - e)
            # Solo se exige Batuco hasta la última semana real; después
            # vienen los turnos de vacaciones (PPT del Comandante).
            if ultima_batuco is not None and f > ultima_batuco:
                faltan_b = 0
            else:
                faltan_b = max(0, 16 - b)
            if faltan_g or faltan_e or faltan_b:
                incompletos.append({
                    "fecha": f.isoformat(),
                    "guardia": g,
                    "emergencia": e,
                    "batuco": b,
                    "falta_guardia": faltan_g,
                    "falta_emergencia": faltan_e,
                    "falta_batuco": faltan_b,
                })
        return {"ok": True, "incompletos": incompletos, "total": len(incompletos)}


def api_parte_fuerza(fecha_txt=""):
    """Parte de Fuerza: disponible, guardia, emergencia, Batuco, fuera."""
    with _LOCK:
        fecha = parse_fecha(fecha_txt) if fecha_txt else dt.date.today()
        if not fecha:
            raise AppError("Indica una fecha valida (AAAA-MM-DD).", "FECHA")
        wb = cargar_wb()
        if _base_ro(wb) not in wb.sheetnames:
            raise AppError("El Excel no tiene la hoja principal del rol.", "SIN_HOJA", 409)
        ws = wb[_base_ro(wb)]
        personas = leer_personas(ws)
        fechas = leer_fechas(ws)
        estudiantes = condicionales(wb)
        mapa = {f: c for c, f in fechas}
        col = mapa.get(fecha)
        if col is None:
            raise AppError("La fecha no existe en el rol.", "FUERA_ROL", 409)

        arrestos_pf = _arrestos_bloqueantes(wb, [fecha])
        franco_ids = _francos_fecha(ws, personas, fecha, arrestos_pf)
        reg14 = regresos_14(ws, personas, fecha)
        items = []
        for p in personas:
            marca = marca_celda(ws.cell(p["fila"], col))
            if marca in ("", "LICENCIA P") and p["id"] in franco_ids:
                marca = "FRANCO"
            if p["id"] in reg14 and marca in ("FRANCO", "PAES"):
                marca = ""   # llegó antes de las 14:00 -> presente
            items.append({
                "id": p["id"],
                "nombre": p["nombre"],
                "run": p["run"],
                "grado": p["grado"],
                "promo": p.get("promo"),
                "marca": marca,
                "grupo": _tipo_parte_fuerza(marca),
                "condicion": (
                    ("UFEC + ESTUDIANTE" if (normalizar(p["nombre"]) in estudiantes and normalizar(p["nombre"]) in leer_ufec(wb))
                     else "UFEC" if normalizar(p["nombre"]) in leer_ufec(wb)
                     else "ESTUDIANTE" if normalizar(p["nombre"]) in estudiantes
                     else "")
                ),
            })

        grupos = {"batuco": [], "guardia": [], "emergencia": [], "disponibles": [],
                  "licencia": [], "off": []}
        for it in items:
            if it["grupo"] == "batuco":
                grupos["batuco"].append(it)
            elif it["grupo"] == "guardia":
                grupos["guardia"].append(it)
            elif it["grupo"] == "emergencia":
                grupos["emergencia"].append(it)
            elif it["grupo"] == "licencia":
                grupos["licencia"].append(it)
            elif it["grupo"] == "disp" or it["grupo"] == "off":
                if it["grupo"] == "disp":
                    grupos["disponibles"].append(it)
                else:
                    grupos["off"].append(it)

        for v in grupos.values():
            v.sort(key=lambda x: (x["nombre"] or ""))

        # FUERZA = todos; FORMAN = sin novedad que los hay bloqueado; FALTAN = con novedad que los hay bloqueado
        faltan = sum(1 for it in items if it["grupo"] == "off")
        return {
            "ok": True,
            "fecha": fecha.isoformat(),
            "fecha_texto": _fecha_parte(fecha),
            "fuerza": len(items),
            "forman": len(items) - faltan,
            "faltan": faltan,
            "disponibles": len(grupos["disponibles"]),
            "batuco": grupos["batuco"],
            "guardia": grupos["guardia"],
            "emergencia": grupos["emergencia"],
            "disponibles_lista": grupos["disponibles"],
            "licencia": grupos["licencia"],
            "off": grupos["off"],
        }


def _fecha_parte(f):
    dias = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
    meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
             "agosto", "septiembre", "octubre", "noviembre", "diciembre"]
    return f"{dias[f.weekday()].capitalize()} {f.day} de {meses[f.month - 1]} de {f.year}"


PARTE_FUERZA_LLEGADAS = DIR_BASE / "DATOS" / "llegadas_parte_fuerza.json"
PARTE_FUERZA_ADMIN_KEY = os.environ.get("PARTE_FUERZA_ADMIN_KEY", "slc-admin-2026")


def _leer_llegadas_parte_fuerza(fecha_iso):
    if not PARTE_FUERZA_LLEGADAS.exists():
        return set()
    try:
        data = json.loads(PARTE_FUERZA_LLEGADAS.read_text(encoding="utf-8"))
    except Exception:
        return set()
    return set(data.get(fecha_iso) or [])


def _guardar_llegadas_parte_fuerza(fecha_iso, ids):
    PARTE_FUERZA_LLEGADAS.parent.mkdir(parents=True, exist_ok=True)
    data = {}
    if PARTE_FUERZA_LLEGADAS.exists():
        try:
            data = json.loads(PARTE_FUERZA_LLEGADAS.read_text(encoding="utf-8"))
        except Exception:
            data = {}
    data[fecha_iso] = sorted(ids)
    PARTE_FUERZA_LLEGADAS.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def api_parte_fuerza_mobile(fecha_txt=""):
    """Parte de fuerza formato móvil (JSON para app)."""
    with _LOCK:
        fecha = parse_fecha(fecha_txt) if fecha_txt else dt.date.today()
        if not fecha:
            raise AppError("Indica una fecha valida (AAAA-MM-DD).", "FECHA")
        wb = cargar_wb()
        base = _base_ro(wb)
        if base not in wb.sheetnames:
            raise AppError("El Excel no tiene la hoja principal del rol.", "SIN_HOJA", 409)
        ws = wb[base]
        personas = leer_personas(ws)
        fechas = leer_fechas(ws)
        mapa = {f: c for c, f in fechas}
        col = mapa.get(fecha)
        if col is None:
            raise AppError("La fecha no existe en el rol.", "FUERA_ROL", 409)
        arrestos_pf = _arrestos_bloqueantes(wb, [fecha])
        franco_ids = _francos_fecha(ws, personas, fecha, arrestos_pf)
        reg14 = regresos_14(ws, personas, fecha)
        llegadas = _leer_llegadas_parte_fuerza(fecha.isoformat())
        items = []
        for p in personas:
            marca = marca_celda(ws.cell(p["fila"], col))
            if marca in ("", "LICENCIA P") and p["id"] in franco_ids:
                marca = "FRANCO"
            # Para PAES no aplicar regreso automático a las 14:00 (el usuario decide)
            if marca != "PAES" and p["id"] in reg14 and marca == "FRANCO":
                marca = ""
            pid = str(p.get("id") or p.get("run") or p.get("nombre"))
            nombre_upper = str(p.get("nombre") or "").upper()
            en_transito = False
            llego_manual = pid in llegadas
            # Casos especiales
            if marca in ("LIC. P", "LICENCIA P"):
                ubicacion, seccion, motivo = "Cuartel", "Guardia", "Licencia psicológica (no disponible)"
            elif marca == "F.U.":
                ubicacion, seccion, motivo = "Fuera (reposo domiciliario)", "Faltan", "Reposo domiciliario"
            elif marca == "BATUCO":
                ubicacion, seccion, motivo = "Batuco", "Batuco", "Batuco"
            elif marca == "1":
                ubicacion, seccion, motivo = "Cuartel", "Guardia", "Guardia"
            elif marca in ("EMERGENCIA", "E", "2"):
                ubicacion, seccion, motivo = "Cuartel", "Emergencia", "Emergencia"
            elif marca == "ARRESTO":
                ubicacion, seccion, motivo = "Cuartel", "Guardia", "Arresto"
            elif marca in ("PERMISO", "LICENCIA", "FRANCO", "PAES", "FUGA"):
                if marca == "LICENCIA":
                    ubicacion, seccion, motivo = "Fuera (licencia médica)", "Faltan", "Licencia médica"
                else:
                    ubicacion, seccion, motivo = f"Fuera ({marca.lower()})", "Faltan", marca.capitalize()
            elif marca == "":
                ubicacion, seccion, motivo = "Cuartel", "Guardia", "Disponible"
            else:
                ubicacion, seccion, motivo = f"Fuera ({str(marca).lower()})", "Faltan", str(marca).capitalize()
            if llego_manual:
                ubicacion, seccion, motivo = "Cuartel", "Guardia", "Llegada confirmada"
            items.append({
                "id": pid,
                "grado": p.get("grado", "SLC"),
                "nombre": p.get("nombre", ""),
                "estado_rol": marca or "SIN MARCA",
                "ubicacion": ubicacion,
                "seccion": seccion,
                "en_transito": en_transito,
                "llego_manual": llego_manual,
                "motivo": motivo,
                "observacion": ""
            })
        forman = sum(1 for it in items if it["seccion"] in ("Guardia", "Emergencia", "Batuco"))
        faltan = sum(1 for it in items if it["seccion"] == "Faltan")
        en_transito_n = sum(1 for it in items if it["en_transito"])
        batuco_n = sum(1 for it in items if it["seccion"] == "Batuco")
        cuartel_n = sum(1 for it in items if it["seccion"] in ("Guardia", "Emergencia"))
        return {
            "fecha": fecha.isoformat(),
            "hora": dt.datetime.now().strftime("%H:%M"),
            "resumen": {
                "fuerza": len(items),
                "forman": forman,
                "faltan": faltan,
                "en_transito": en_transito_n,
                "batuco": batuco_n,
                "cuartel": cuartel_n
            },
            "personas": items,
            "secciones": {
                "cuartel_guardia": [x["id"] for x in items if x["seccion"] == "Guardia"],
                "cuartel_emergencia": [x["id"] for x in items if x["seccion"] == "Emergencia"],
                "batuco": [x["id"] for x in items if x["seccion"] == "Batuco"],
                "faltan": [x["id"] for x in items if x["seccion"] == "Faltan"]
            }
        }


# ---------------------------------------------------------------------------
# Acciones que ejecutan los scripts existentes
# ---------------------------------------------------------------------------

def _ejecutar_script(nombre, args=None, timeout=180):
    script = DIR_BASE / nombre
    if not script.exists():
        raise AppError(f"No encontre {nombre} en la carpeta.", "SIN_SCRIPT", 409)
    entorno = os.environ.copy()
    entorno["ROL_GUARDIAS_EXCEL"] = str(ruta_excel())
    proc = subprocess.run(
        [sys.executable, str(script)] + list(args or []),
        cwd=str(DIR_BASE),
        capture_output=True,
        text=True,
        timeout=timeout,
        env=entorno,
    )
    return proc


def api_rol_generar(mes=""):
    with _LOCK:
        verificar_excel_cerrado()
        backup("antes-rol")
        args = [mes] if re.match(r"^\d{4}-\d{2}$", mes or "") else []
        try:
            proc = _ejecutar_script("rol_sugerido.py", args)
        except subprocess.TimeoutExpired:
            raise AppError("rol_sugerido.py tardo demasiado. Revisa el Excel.", "TIMEOUT", 504)
        if proc.returncode != 0:
            return {
                "ok": False,
                "error": (proc.stderr or proc.stdout or "Error al generar el rol").strip(),
                "salida": proc.stdout,
            }
        return {"ok": True, "salida": proc.stdout, "error": proc.stderr}


def _script_json(nombre, args=None, timeout=240):
    """Ejecuta un script que imprime JSON y devuelve el objeto parseado."""
    try:
        proc = _ejecutar_script(nombre, args or [], timeout=timeout)
    except subprocess.TimeoutExpired:
        raise AppError(f"{nombre} tardo demasiado. Revisa el Excel.", "TIMEOUT", 504)
    texto = (proc.stdout or "").strip()
    datos = {}
    if texto:
        try:
            datos = json.loads(texto.splitlines()[-1])
        except Exception:
            datos = {}
    if not datos:
        detalle = (proc.stderr or proc.stdout or "Sin respuesta del planificador").strip()
        raise AppError(detalle, "PLAN", 500)
    return datos


def api_plan_fatiga():
    """Libro de cansancio: puntos por persona segun el rol real."""
    with _LOCK:
        return _script_json("rol_plan.py", ["--json", "--modo", "fatiga"])


def api_plan_preview(desde="", hasta="", limpiar=False):
    """Vista previa del plan (no escribe nada en el Excel)."""
    with _LOCK:
        verificar_excel_cerrado()
        args = ["--json", "--modo", "plan"]
        if desde:
            args += ["--desde", desde]
        if hasta:
            args += ["--hasta", hasta]
        if limpiar:
            args += ["--limpiar"]
        return _script_json("rol_plan.py", args)


def api_plan_aplicar(desde="", hasta="", limpiar=False):
    """Aplica el plan al rol real (con respaldo automatico del script)."""
    with _LOCK:
        verificar_excel_cerrado()
        args = ["--json", "--modo", "plan"]
        if desde:
            args += ["--desde", desde]
        if hasta:
            args += ["--hasta", hasta]
        if limpiar:
            args += ["--limpiar"]
        args += ["--aplicar"]
        resultado = _script_json("rol_plan.py", args)
        mtime_escritura()
        _trazar("plan-aplicar", f"{desde or ''}..{hasta or ''} limpiar={bool(limpiar)}")
        return resultado


def _args_base(desde, hasta, batuco, rebalancear, proteger):
    args = ["--json", "--modo", "base"]
    if desde:
        args += ["--desde", desde]
    if hasta:
        args += ["--hasta", hasta]
    if batuco:
        args += ["--batuco"]
        if rebalancear:
            args += ["--rebalancear"]
            proteger = ",".join(p.strip() for p in str(proteger or "").split(",") if p.strip())
            if proteger:
                args += ["--proteger", proteger]
    return args


def api_plan_base_preview(desde="", hasta="", batuco=True, rebalancear=False,
                          proteger="2026-11-20"):
    """Rol desde cero: propuesta completa (no escribe nada en el Excel)."""
    with _LOCK:
        verificar_excel_cerrado()
        return _script_json("rol_plan.py", _args_base(desde, hasta, batuco,
                                                    rebalancear, proteger))


def api_plan_base_aplicar(desde="", hasta="", batuco=True, rebalancear=False,
                          proteger="2026-11-20"):
    """Aplica el rol base al Excel (respaldo automatico del script)."""
    with _LOCK:
        verificar_excel_cerrado()
        args = _args_base(desde, hasta, batuco, rebalancear, proteger)
        args += ["--aplicar"]
        resultado = _script_json("rol_plan.py", args)
        mtime_escritura()
        _trazar("plan-base", f"{desde or ''}..{hasta or ''} batuco={bool(batuco)} rebalancear={bool(rebalancear)}")
        return resultado


def _ruta_batuco():
    return DIR_BASE / "DATOS" / "batuco_semanas.json"


def _leer_semana_batuco(v):
    """Miembros de la semana de Batuco que comienza el viernes v (puede estar vacia)."""
    ruta = _ruta_batuco()
    if not ruta.exists():
        return []
    try:
        datos = json.loads(ruta.read_text(encoding="utf-8"))
        semanas = dict(datos.get("semanas", datos) or {})
    except Exception:
        return []
    return list(semanas.get(v.isoformat(), []) or [])


def _ejecutar_sugerencia(spec, aplicar=False):
    """Ejecuta una sugerencia de modificación (preview o aplicar)."""
    if not isinstance(spec, dict):
        raise AppError("El cambio no es válido.", "DATOS")
    tipo = str(spec.get("tipo") or "").strip().lower()
    if tipo not in ("permiso", "swap", "batuco", "sacar_batuco"):
        raise AppError("Tipo de cambio desconocido.", "DATOS")
    spec = dict(spec, tipo=tipo)
    with _LOCK:
        verificar_excel_cerrado()
        import tempfile
        fd, ruta = tempfile.mkstemp(suffix=".json", prefix="sugerencia_")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(spec, fh, ensure_ascii=False)
            args = ["--json", "--modo", "sugerencia", "--cambios-json", ruta]
            if aplicar:
                args += ["--aplicar"]
            resultado = _script_json("rol_plan.py", args)
        finally:
            try:
                os.unlink(ruta)
            except OSError:
                pass
        if aplicar:
            mtime_escritura()
            _trazar("plan-sugerencia", f"{tipo} aplicado")
        return resultado


def api_plan_sugerencia_preview(spec):
    return _ejecutar_sugerencia(spec, aplicar=False)


def api_plan_sugerencia_aplicar(spec):
    return _ejecutar_sugerencia(spec, aplicar=True)


def api_plan_batuco():
    """Semanas de Batuco marcadas por el usuario."""
    ruta = _ruta_batuco()
    semanas = {}
    if ruta.exists():
        try:
            datos = json.loads(ruta.read_text(encoding="utf-8"))
            semanas = datos.get("semanas", datos) or {}
        except Exception:
            semanas = {}
    return {"ok": True, "semanas": semanas, "ruta": str(ruta)}


def api_plan_batuco_guardar(data):
    """Guarda la lista de una semana de Batuco (viernes -> nombres)."""
    with _LOCK:
        viernes = parse_fecha(str(data.get("viernes") or ""))
        nombres = data.get("nombres")
        if not viernes:
            raise AppError("Indica el viernes de la semana de Batuco.", "FECHA")
        if not isinstance(nombres, list):
            raise AppError("La lista de nombres no es valida.", "DATOS")
        limpios = sorted({str(n).strip() for n in nombres if str(n).strip()})
        # Reglas vigentes: LICENCIA en la semana o FUGA en cualquier momento
        # bloquean Batuco. Los UFEC / estudiantes SI pueden ir (2005 y 2006).
        wb = cargar_wb(read_only=True, data_only=True)
        ws = wb[detectar_hoja_base(wb)]
        personas = leer_personas(ws)
        fechas = leer_fechas(ws)
        por_norm = {normalizar(p["nombre"]): p for p in personas}
        marcas = leer_marcas(ws, fechas, personas)
        semana_iso = [(viernes + dt.timedelta(days=k)).isoformat() for k in range(7)]
        rechazados = []
        filtrados = []
        for n in limpios:
            p = por_norm.get(normalizar(n))
            m = marcas.get(p["id"], {}) if p else {}
            if any(m.get(iso) in ("LICENCIA", "FUGA") for iso in semana_iso):
                rechazados.append(n)
            else:
                filtrados.append(n)
        limpios = filtrados
        ruta = _ruta_batuco()
        ruta.parent.mkdir(parents=True, exist_ok=True)
        semanas = {}
        if ruta.exists():
            try:
                datos = json.loads(ruta.read_text(encoding="utf-8"))
                semanas = dict(datos.get("semanas", datos) or {})
            except Exception:
                semanas = {}
        if limpios:
            semanas[viernes.isoformat()] = limpios
        else:
            semanas.pop(viernes.isoformat(), None)
        tmp = ruta.with_suffix(".tmp")
        tmp.write_text(
            json.dumps({"semanas": dict(sorted(semanas.items()))},
                       ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        os.replace(tmp, ruta)
        return {"ok": True, "viernes": viernes.isoformat(),
                "total": len(limpios), "rechazadas": rechazados,
                "semanas": semanas}


def api_rol_generar_todo():
    """Regenera todo el ROL SUGERIDO desde cero.
    
    Borra marcas de guardia (1) y Batuco de Hoja1 (mantiene PERMISO/LICENCIA)
    y ejecuta rol_sugerido.py --all para regenerar completamente.
    """
    with _LOCK:
        verificar_excel_cerrado()
        backup("antes-regenerar-todo")
        try:
            proc = _ejecutar_script("rol_sugerido.py", ["--all"])
        except subprocess.TimeoutExpired:
            raise AppError("rol_sugerido.py tardo demasiado. Revisa el Excel.", "TIMEOUT", 504)
        if proc.returncode != 0:
            return {
                "ok": False,
                "error": (proc.stderr or proc.stdout or "Error al regenerar el rol").strip(),
                "salida": proc.stdout,
            }
        # La regeneracion borra guardias y Batuco del rol real: se vuelven a
        # escribir los ajustes manuales del usuario para que nunca se pierdan.
        restaurados = 0
        try:
            wb = cargar_wb()
            ws = wb[_base_ro(wb)]
            restaurados = reaplicar_ajustes_manuales(wb, ws)
            if restaurados:
                guardar_wb(wb, "reaplicar-ajustes")
        except Exception:
            restaurados = 0
        mtime_escritura()
        _trazar("regenerar-todo", f"ajustes_restaurados={restaurados}")
        return {"ok": True, "salida": proc.stdout, "error": proc.stderr,
                "ajustes_restaurados": restaurados}


def api_rol_liberar(data):
    """Quita el candado de ajuste manual de una o varias celdas."""
    with _LOCK:
        persona_id_ = str(data.get("persona_id") or "").strip()
        fechas = data.get("fechas")
        if isinstance(fechas, str):
            fechas = [fechas]
        if not persona_id_ or not fechas:
            raise AppError("Faltan la persona o la fecha.", "DATOS")
        quitados = liberar_ajustes_manuales(persona_id_, fechas)
        return {"ok": True, "liberados": quitados}


def api_rol_ajustes():
    """Lista los ajustes manuales guardados (celdas que no se regeneran)."""
    datos = cargar_ajustes_manuales()
    items = []
    for clave in sorted(datos):
        pid, _, fecha = clave.partition("|")
        valor = datos[clave] or {}
        items.append({
            "persona_id": pid,
            "fecha": fecha,
            "marca": valor.get("marca", "") if isinstance(valor, dict) else str(valor),
            "ts": valor.get("ts", "") if isinstance(valor, dict) else "",
        })
    return {"ok": True, "total": len(items), "ajustes": items}


def api_rol_ajustes_limpiar(data):
    """Quita todos los candados manuales (o los de una persona)."""
    with _LOCK:
        pid = str(data.get("persona_id") or "").strip()
        datos = cargar_ajustes_manuales()
        if pid:
            datos = {k: v for k, v in datos.items() if not k.startswith(pid + "|")}
        else:
            datos = {}
        guardar_ajustes_manuales(datos)
        return {"ok": True, "restantes": len(datos)}


def _script_documento(nombre, args=None, timeout=180):
    """Ejecuta un script de generacion de documentos. Devuelve dict con ok/salida."""
    try:
        proc = _ejecutar_script(nombre, args or [], timeout=timeout)
    except subprocess.TimeoutExpired:
        raise AppError(f"{nombre} tardo demasiado. Revisa el Excel.", "TIMEOUT", 504)
    if proc.returncode != 0:
        return {
            "ok": False,
            "error": (proc.stderr or proc.stdout or f"Error al generar el documento ({nombre})").strip(),
            "salida": proc.stdout,
        }
    return {"ok": True, "salida": proc.stdout, "error": proc.stderr}


def api_felicitacion_guardar(data):
    """Guarda las felicitaciones (soldado, fecha y motivo) de la Orden del Día."""
    with _LOCK:
        items = []
        for it in ((data or {}).get("items") or []):
            if not isinstance(it, dict):
                continue
            nombre = str(it.get("nombre") or "").strip()
            if not nombre:
                continue
            items.append({
                "nombre": nombre,
                "fecha": str(it.get("fecha") or "").strip(),
                "motivo": str(it.get("motivo") or "").strip(),
            })
        ruta = DIR_BASE / "DATOS" / "felicitacion.json"
        cfg = json.loads(ruta.read_text(encoding="utf-8"))
        cfg["items"] = items
        ruta.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n",
                        encoding="utf-8")
        _PANEL_CACHE.clear()
        return {"ok": True, "items": items, "total": len(items)}


def api_felicitacion_actual():
    ruta = DIR_BASE / "DATOS" / "felicitacion.json"
    try:
        cfg = json.loads(ruta.read_text(encoding="utf-8"))
    except Exception:
        cfg = {}
    items = cfg.get("items") or []
    if not items and str(cfg.get("nombre") or "").strip():
        items = [{"nombre": cfg["nombre"], "fecha": "", "motivo": ""}]
    return {"ok": True, "items": items, "grado": str(cfg.get("grado") or "SLC"),
            "plantilla": str(cfg.get("plantilla") or ""),
            "comun": str(cfg.get("comun") or ""),
            "total": len(items)}


def api_documento_generar_orden(fecha_txt=""):
    with _LOCK:
        verificar_excel_cerrado()
        backup("antes-orden")
        args = []
        f = parse_fecha(fecha_txt)
        if f:
            args.append(f.isoformat())
        return _script_documento("generar_orden.py", args, timeout=240)


def api_documento_generar_orden_sancion(data):
    """Genera la Orden del Día con SANCIÓN y marca ARRESTO en el rol."""
    import tempfile
    with _LOCK:
        verificar_excel_cerrado()
        fecha_txt = str(data.get("fecha") or "").strip()
        hoy = parse_fecha(fecha_txt) or dt.date.today()
        dia_orden = hoy + dt.timedelta(days=1)
        sancionados_in = data.get("sancionados") or []
        if not isinstance(sancionados_in, list) or not sancionados_in:
            raise AppError("Indica al menos un soldado sancionado.", "DATOS", 400)

        # Cargar el rol real
        wb = cargar_wb()
        asegurar_hojas(wb)
        ws = wb[_base_ro(wb)]
        personas = leer_personas(ws)
        por_pid = {p["id"]: p for p in personas}

        sancionados_payload = []
        for s in sancionados_in:
            pid = str(s.get("persona_id") or "").strip()
            numeral = str(s.get("numeral") or "12").strip() or "12"
            motivo = str(s.get("motivo") or "al desobedecer una orden directa.").strip()
            if not pid:
                raise AppError("Hay un sancionado sin identificar.", "DATOS", 400)
            p = por_pid.get(pid)
            if p is None:
                p = buscar_persona(personas, pid)
            if p is None:
                raise AppError("El soldado indicado no esta en el rol.", "SIN_PERSONA", 404)
            sancionados_payload.append({
                "persona_id": p["id"],
                "grado": p.get("grado") or "SLC",
                "nombre": p["nombre"],
                "numeral": numeral,
                "motivo": motivo,
            })

        backup("antes-orden-sancion")

        fd, ruta_json = tempfile.mkstemp(suffix=".json", prefix="orden_sancion_")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump({"fecha": hoy.isoformat(),
                           "sancionados": sancionados_payload}, fh, ensure_ascii=False)
            resultado = _script_json("generar_orden_sancion.py", ["--cambios-json", ruta_json])
        finally:
            try:
                os.unlink(ruta_json)
            except OSError:
                pass

        if not resultado.get("ok"):
            raise AppError(resultado.get("error") or "No se pudo generar la orden con sanción.",
                           "DOCUMENTO", 422)

        # Aplicar el arresto de 2 días a cada sancionado en el rol
        fechas = leer_fechas(ws)
        mapa = {f: c for c, f in fechas}
        fechas_arresto = [dia_orden, dia_orden + dt.timedelta(days=1)]
        marcas = leer_marcas(ws, fechas, personas)
        ws_aud = wb[HOJA_AUDITORIA]

        arrestos = []
        avisos = []
        for s in sancionados_payload:
            pid = s["persona_id"]
            marcado = marcas.get(pid, {}) or {}
            p = por_pid[pid]
            for f in fechas_arresto:
                if f not in mapa:
                    avisos.append(f"{f.isoformat()}: la fecha no existe en el rol.")
                    continue
                col = mapa[f]
                cell = ws.cell(p["fila"], col)
                if isinstance(cell, MergedCell):
                    avisos.append(f"{f.isoformat()}: celda combinada, no editable.")
                    continue
                previo = marca_celda(cell)
                if previo in ("ARRESTO",):
                    continue
                if previo in MARCAS_BLOQUEAN:
                    avisos.append(f"{f.isoformat()}: {p['nombre']} ya tiene {previo}, no se sobrescribio.")
                    continue
                aplicar_marca(cell, "ARRESTO")
                arrestos.append(f"{f.isoformat()}: {p['nombre']}")

        if arrestos:
            guardar_wb(wb, "aplicar-arresto")
            pide = [a.split(": ", 1)[0] for a in arrestos]
            # Registrar ajuste manual para que las regeneraciones no las pisen.
            for s in sancionados_payload:
                pid = s["persona_id"]
                por_p = por_pid[pid]
                iso_dates = [f.isoformat() for f in fechas_arresto if f in mapa]
                registrar_ajuste_manual(pid, iso_dates, "ARRESTO")

        mtime_escritura()
        _trazar("orden-sancion", f"{len(sancionados_payload)} sancionados")
        return {
            "ok": True,
            "sancionados": [s["nombre"] for s in sancionados_payload],
            "arrestos": arrestos,
            "avisos": avisos,
            "respaldo": "",  # guardar_wb respaldo ya fue hecho anteriormente
            "salida": resultado.get("salida") or "",
            "generado": resultado.get("generado"),
            "revision": resultado.get("revision"),
        }


def api_resolucion_permiso_extras_guardar(data):
    with _LOCK:
        soldados = (data or {}).get("soldados") or []
        if not isinstance(soldados, list):
            raise AppError("Lista de soldados inválida.", "DATOS")
        limpios = sorted({str(x).strip() for x in soldados if str(x).strip()})
        ruta = DIR_BASE / "DATOS" / "resolucion_permiso_extras.json"
        cfg = json.loads(ruta.read_text(encoding="utf-8"))
        cfg["soldados"] = limpios
        ruta.write_text(json.dumps(cfg, ensure_ascii=False, indent=2) + "\n",
                        encoding="utf-8")
        return {"ok": True, "soldados": limpios, "total": len(limpios)}


def api_resolucion_permiso_extras():
    ruta = DIR_BASE / "DATOS" / "resolucion_permiso_extras.json"
    try:
        cfg = json.loads(ruta.read_text(encoding="utf-8"))
    except Exception:
        cfg = {}
    return {"ok": True, "soldados": cfg.get("soldados") or []}


def api_documento_generar_resolucion_permiso(fecha_txt=""):
    with _LOCK:
        verificar_excel_cerrado()
        backup("antes-resolucion-permiso")
        args = []
        f = parse_fecha(fecha_txt)
        if f:
            args.append(f.isoformat())
        return _script_documento("generar_resolucion_permiso.py", args, timeout=240)


def api_documento_generar_resolucion(fecha_txt=""):
    with _LOCK:
        verificar_excel_cerrado()
        backup("antes-resolucion-batuco")
        args = []
        f = parse_fecha(fecha_txt)
        if f:
            args.append(f.isoformat())
        return _script_documento("generar_resolucion_batuco.py", args, timeout=240)


def api_documento_generar_aporcionamiento(fecha_txt="", sin_comer_franco=False):
    with _LOCK:
        verificar_excel_cerrado()
        args = []
        f = parse_fecha(fecha_txt)
        if f:
            args.append(f.isoformat())
        if sin_comer_franco in (True, "true", "1", "sí", "si", 1):
            args.append("--sin-comer-franco")
        return _script_documento("generar_aporcionamiento.py", args, timeout=240)


def api_documento_generar_franco_improviso(data):
    """Genera Relación FRANCO IMPROVISTO con los soldados elegidos por el usuario."""
    import tempfile
    with _LOCK:
        verificar_excel_cerrado()
        fecha_desde = parse_fecha(str((data or {}).get("fecha_desde") or ""))
        if not fecha_desde:
            fecha_desde = dt.date.today()
        fecha_hasta = parse_fecha(str((data or {}).get("fecha_hasta") or "")) or fecha_desde
        if fecha_hasta < fecha_desde:
            fecha_hasta = fecha_desde
        motivo = str((data or {}).get("motivo") or "").strip()
        items = (data or {}).get("items") or []
        if not isinstance(items, list) or not items:
            # Fallback compatible: ids globales con fecha compartida
            ids = [str(x).strip() for x in ((data or {}).get("ids") or [])]
            if not ids:
                raise AppError("Selecciona al menos un soldado.", "DATOS", 400)
            fecha_desde = parse_fecha(str((data or {}).get("fecha_desde") or "")) or dt.date.today()
            fecha_hasta = parse_fecha(str((data or {}).get("fecha_hasta") or "")) or fecha_desde
            if fecha_hasta < fecha_desde:
                fecha_hasta = fecha_desde
            items = [{"id": pid, "fecha_desde": fecha_desde.isoformat(), "fecha_hasta": fecha_hasta.isoformat()} for pid in ids]
        # Validar IDs y obtener información
        wb = cargar_wb(read_only=True, data_only=True)
        ws = wb[_base_ro(wb)]
        personas = leer_personas(ws)
        por_pid = {p["id"]: p for p in personas}
        validos = []
        for it in items:
            pid = str((it or {}).get("id") or "").strip()
            desde_txt = str((it or {}).get("fecha_desde") or (it or {}).get("desde") or "").strip()
            hasta_txt = str((it or {}).get("fecha_hasta") or (it or {}).get("hasta") or "").strip()
            p = por_pid.get(pid) or buscar_persona(personas, pid)
            f1 = parse_fecha(desde_txt) if desde_txt else None
            f2 = parse_fecha(hasta_txt) if hasta_txt else None
            if p and f1 and f2:
                validos.append({"id": p["id"], "fecha_desde": f1.isoformat(), "fecha_hasta": f2.isoformat()})
        if not validos:
            raise AppError("Ningún soldado seleccionado pertenece al rol.", "DATOS", 400)
        payload = {
            "motivo": motivo,
            "items": validos,
        }

        # Guardar como json temporal y pasar al worker script
        fd, ruta = tempfile.mkstemp(suffix=".json", prefix="franco_improvisto_")
        try:
            with os.fdopen(fd, "w", encoding="utf-8") as fh:
                json.dump(payload, fh, ensure_ascii=False)
            env = dict(os.environ)
            env["ROL_GUARDIAS_EXCEL"] = str(ruta_excel())
            cmd = [sys.executable, "generar_franco_improvisto.py", ruta]
            proc = subprocess.run(cmd, cwd=DIR_BASE, env=env, capture_output=True, text=True, timeout=120)
            if proc.returncode != 0:
                raise AppError(f"No se pudo generar la Relación Franco Improvisto: {proc.stderr.strip() or proc.stdout.strip()}", "FALLA", 500)
            ruta_salida = (proc.stdout or "").strip().splitlines()[0].replace("Generado: ", "").split(" (revision")[0].strip()
            return {"ok": True, "ruta": ruta_salida,
                    "archivo": os.path.basename(ruta_salida),
                    "salida": (proc.stdout or "").strip()}
        finally:
            try:
                os.close(fd)
                os.unlink(ruta)
            except OSError:
                pass


def api_documento_generar_rel_franco(fecha_txt=""):
    with _LOCK:
        verificar_excel_cerrado()
        backup("antes-franco-doc")
        f = parse_fecha(fecha_txt) or dt.date.today()
        viernes = _viernes_de(f)
        jueves = viernes - dt.timedelta(days=1)
        args = [jueves.isoformat()]
        return _script_documento("relacion_franco.py", args, timeout=240)


def api_documento_generar_rel_franco_dia(fecha_txt=""):
    """Relación de franco de UN día (franco por el día: sale 10:00, vuelve 17:00)."""
    with _LOCK:
        verificar_excel_cerrado()
        backup("antes-franco-dia")
        f = parse_fecha(fecha_txt) or dt.date.today()
        return _script_documento("relacion_franco.py", ["--dia", f.isoformat()],
                                 timeout=240)


def api_documento_generar_rel_franco_paes(fecha_txt=""):
    """Relación de franco con PAES y permiso post-Batuco.

    PAES: llegan el jueves de esa semana a las 20:00 (no el domingo).
    Post-Batuco: salen viernes 15:00 y llegan jueves 20:00.
    Las listas se leen de las marcas del rol; no hay que editar nada a mano.
    """
    with _LOCK:
        verificar_excel_cerrado()
        backup("antes-franco-paes")
        f = parse_fecha(fecha_txt) or dt.date.today()
        viernes = _viernes_de(f)
        return _script_documento("generar_relacion_franco_paes.py",
                                 [viernes.isoformat()], timeout=240)


def api_franco_generar(viernes_txt):
    with _LOCK:
        verificar_excel_cerrado()
        fecha = parse_fecha(viernes_txt)
        if not fecha:
            raise AppError("Fecha no valida.", "FECHA")
        viernes = _viernes_de(fecha)
        jueves = viernes - dt.timedelta(days=1)
        backup("antes-franco")
        try:
            proc = _ejecutar_script("relacion_franco.py", [jueves.isoformat()])
        except subprocess.TimeoutExpired:
            raise AppError("relacion_franco.py tardo demasiado.", "TIMEOUT", 504)
        if proc.returncode != 0:
            return {
                "ok": False,
                "error": (proc.stderr or proc.stdout or "Error al generar la relacion").strip(),
                "salida": proc.stdout,
            }
        return {"ok": True, "salida": proc.stdout, "error": proc.stderr}


def api_backup():
    destino = backup("manual")
    try:
        rel = destino.relative_to(DIR_BASE)
    except ValueError:
        rel = destino
    return {"ok": True, "archivo": str(rel), "ruta": str(destino)}


def api_abrir_excel():
    p = ruta_excel()
    if not p.exists():
        raise SinRol()
    if sys.platform == "darwin":
        subprocess.Popen(["open", str(p)])
    elif os.name == "nt":
        os.startfile(str(p))  # type: ignore[attr-defined]
    else:
        subprocess.Popen(["xdg-open", str(p)])
    return {"ok": True, "archivo": str(p)}


def api_reconciliar():
    with _LOCK:
        verificar_excel_cerrado()
        wb = cargar_wb()
        asegurar_hojas(wb)
        conflictos, dirty = reconciliar(wb)
        if dirty:
            guardar_wb(wb, "reconciliar")
        return {"ok": True, "conflictos": conflictos, "total": len(conflictos)}


# ---------------------------------------------------------------------------
# Servidor HTTP
# ---------------------------------------------------------------------------

class Handler(BaseHTTPRequestHandler):
    server_version = "NovedadesSLC/1.0"

    def _cors(self):
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, PUT, DELETE, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")

    def _send_json(self, obj, status=200):
        data = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self._cors()
        self.end_headers()
        try:
            self.wfile.write(data)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def _send_file(self, ruta):
        if not ruta.exists():
            self._send_json({"ok": False, "error": "Archivo no encontrado", "codigo": "404"}, 404)
            return
        data = ruta.read_bytes()
        tipos = {
            ".html": "text/html; charset=utf-8",
            ".css": "text/css; charset=utf-8",
            ".js": "application/javascript; charset=utf-8",
            ".png": "image/png",
            ".svg": "image/svg+xml",
            ".ico": "image/x-icon",
        }
        ctype = tipos.get(ruta.suffix.lower(), "application/octet-stream")
        self.send_response(200)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(data)))
        self.send_header("Cache-Control", "no-store")
        self._cors()
        self.end_headers()
        try:
            self.wfile.write(data)
        except (BrokenPipeError, ConnectionResetError):
            pass

    def _leer_json(self):
        largo = int(self.headers.get("Content-Length") or 0)
        if not largo:
            return {}
        raw = self.rfile.read(largo)
        try:
            return json.loads(raw.decode("utf-8"))
        except Exception:
            raise AppError("El cuerpo de la solicitud no es JSON valido.", "JSON")

    def _query(self):
        return parse_qs(urlparse(self.path).query)

    def _q(self, query, clave, default=""):
        vals = query.get(clave)
        return vals[0] if vals else default

    def _manejar(self, fn):
        try:
            fn()
        except AppError as e:
            self._send_json({"ok": False, "error": e.message, "codigo": e.code}, e.status)
        except Exception as e:
            traceback.print_exc()
            self._send_json(
                {"ok": False, "error": f"Error interno: {e}", "codigo": "INTERNO"},
                500,
            )

    def do_OPTIONS(self):
        self.send_response(204)
        self._cors()
        self.send_header("Content-Length", "0")
        self.end_headers()

    def do_GET(self):
        self._manejar(self._get)

    def _get(self):
        parsed = urlparse(self.path)
        path = parsed.path
        query = parse_qs(parsed.query)
        if path in ("/", "/index.html", "/novedades.html"):
            self._send_file(HTML_FILE)
            return
        if path == "/favicon.ico":
            self.send_response(204)
            self.send_header("Content-Length", "0")
            self.end_headers()
            return
        if path == "/api/health":
            self._send_json({"ok": True, "version": "1.0", "excel": str(ruta_excel())})
            return
        if path == "/api/estado":
            self._send_json(api_estado())
            return
        if path == "/api/panel/estadisticas":
            self._send_json(api_panel_estadisticas())
            return
        if path == "/api/panel/mejoras":
            self._send_json(api_panel_mejoras())
            return
        if path == "/api/felicitacion":
            self._send_json(api_felicitacion_actual())
            return
        if path == "/api/resolucion-permiso/extras":
            self._send_json(api_resolucion_permiso_extras())
            return
        if path == "/api/personas":
            self._send_json(api_personas())
            return
        if path == "/api/fines-semana-guardia":
            self._send_json(api_fines_semana_guardia())
            return
        if path == "/api/rol":
            mes = self._q(query, "mes", dt.date.today().strftime("%Y-%m"))
            hoja = self._q(query, "hoja", "")
            desde = self._q(query, "desde", "")
            hasta = self._q(query, "hasta", "")
            self._send_json(api_rol(mes, hoja, desde, hasta))
            return
        if path == "/api/rol/candidatos":
            self._send_json(api_candidatos(self._q(query, "fecha", ""), self._q(query, "tipo", "")))
            return
        if path == "/api/rol/ajustes":
            self._send_json(api_rol_ajustes())
            return
        if path == "/api/respaldos":
            self._send_json(api_respaldos())
            return
        if path == "/api/novedades":
            filtros = {k: v[0] for k, v in query.items()}
            self._send_json(api_novedades(filtros))
            return
        if path == "/api/conflictos":
            self._send_json(api_conflictos())
            return
        if path == "/api/conflictos/reemplazo":
            nid = self._q(query, "novedad_id", "")
            fecha = self._q(query, "fecha", "")
            self._send_json(api_conflictos_reemplazo_candidatos(nid, fecha))
            return
        if path == "/api/franco":
            self._send_json(api_franco(self._q(query, "viernes", "")))
            return
        if path == "/api/franco/disponibles":
            self._send_json(api_franco_disponibles(self._q(query, "fecha", "")))
            return
        if path == "/api/franco/mes":
            self._send_json(api_franco_mes(self._q(query, "mes", dt.date.today().strftime("%Y-%m"))))
            return
        if path == "/api/parte-fuerza":
            """Parte de Fuerza: fuerza/forman/faltan + Batuco/guardia/emergencia/disponibles."""
            self._send_json(api_parte_fuerza(self._q(query, "fecha", "")))
            return
        if path == "/api/parte-fuerza-mobile":
            self._send_json(api_parte_fuerza_mobile(self._q(query, "fecha", "")))
            return
        if path == "/api/aporcionamiento":
            """Detalle por fecha: quimica D/A/C por soldado, totales por cuartel."""
            self._send_json(api_aporcionamiento(self._q(query, "fecha", "")))
            return
        if path == "/api/aporcionamiento/imprimir":
            """Genera el PARTE DE RANCHO oficial para imprimir."""
            with _LOCK:
                self._send_json(api_aporcionamiento_imprimir(self._q(query, "fecha", "")))
            return
        if path == "/api/arrestos":
            self._send_json(api_arrestos())
            return
        if path == "/api/rol/intercambiar":
            self._send_json(api_rol_intercambiar_opciones(self._q(query, "fecha", ""), self._q(query, "marca", "1")))
            return
        if path == "/api/batuco/sugerir":
            """Candidatos para completar la semana de Batuco (para llegar a 16)."""
            with _LOCK:
                self._send_json(api_batuco_sugerir(self._q(query, "fecha", "")))
            return
        if path == "/api/validar-parcial":
            """Detecta días incompletos de guardia/emergencia desde hoy."""
            self._send_json(api_validar_parcial())
            return
        if path == "/api/franco/promos":
            anios = promos_rol()
            self._send_json({
                "ok": True,
                "promos": anios,
                "antiguos": anios[0] if anios else None,
                "nuevos": anios[-1] if anios else None,
            })
            return
        if path == "/api/franco/copiar-sugerido-a-hoja1":
            self._send_json(api_copiar_sugerido_a_hoja1())
            return
        if path == "/api/plan/fatiga":
            self._send_json(api_plan_fatiga())
            return
        if path == "/api/plan/batuco":
            self._send_json(api_plan_batuco())
            return
        if path == "/api/franco/generar-separado":
            promo = self._q(query, "promo", None)
            viernes = self._q(query, "viernes", "")
            self._send_json(api_franco_generar_separado(viernes, promo))
            return
        self._send_json({"ok": False, "error": "Ruta no encontrada", "codigo": "404"}, 404)

    def do_POST(self):
        self._manejar(self._post)

    def _post(self):
        path = urlparse(self.path).path
        query = parse_qs(urlparse(self.path).query)
        data = self._leer_json()
        if path == "/api/parte-fuerza/llegada":
            if self.headers.get("X-Admin-Key", "") != PARTE_FUERZA_ADMIN_KEY:
                self._send_json({"ok": False, "error": "No autorizado."}, 401)
                return
            persona_id = str(data.get("persona_id") or "").strip()
            fecha_txt = str(data.get("fecha") or dt.date.today().isoformat())
            llego = bool(data.get("llego", True))
            if not persona_id:
                self._send_json({"ok": False, "error": "Falta persona_id."}, 400)
                return
            try:
                fecha = dt.date.fromisoformat(fecha_txt)
            except ValueError:
                self._send_json({"ok": False, "error": "Fecha inválida."}, 400)
                return
            llegadas = _leer_llegadas_parte_fuerza(fecha.isoformat())
            if llego:
                llegadas.add(persona_id)
            else:
                llegadas.discard(persona_id)
            _guardar_llegadas_parte_fuerza(fecha.isoformat(), llegadas)
            self._send_json({"ok": True, "fecha": fecha.isoformat(), "persona_id": persona_id, "llego": llego})
            return
        if path == "/api/novedades":
            novedad, conflictos = crear_novedad(data)
            self._send_json({"ok": True, "novedad": novedad, "conflictos": conflictos})
            return
        if path == "/api/reconciliar":
            self._send_json(api_reconciliar())
            return
        if path == "/api/rol/celda":
            self._send_json(editar_celda_rol(data))
            return
        if path == "/api/rol/liberar":
            self._send_json(api_rol_liberar(data))
            return
        if path == "/api/rol/ajustes/limpiar":
            self._send_json(api_rol_ajustes_limpiar(data))
            return
        if path == "/api/respaldos/restaurar":
            self._send_json(api_respaldo_restaurar(data))
            return
        if path == "/api/documentos/vista-previa":
            self._send_json(api_documento_vista_previa(data))
            return
        if path == "/api/documentos/generar-orden":
            self._send_json(api_documento_generar_orden(str(data.get("fecha") or self._q(query, "fecha", ""))))
            return
        if path == "/api/felicitacion/guardar":
            self._send_json(api_felicitacion_guardar(data))
            return
        if path == "/api/documentos/generar-orden-sancion":
            self._send_json(api_documento_generar_orden_sancion(data))
            return
        if path == "/api/rol/intercambiar":
            self._send_json(api_rol_intercambiar(data))
            return
        if path == "/api/batuco/completar":
            """Asigna la semana completa de Batuco (Vie-Jue) a un soldado."""
            with _LOCK:
                self._send_json(api_batuco_completar(data))
            return
        if path == "/api/aporcionamiento/guardar":
            self._send_json(api_aporcionamiento_guardar(data))
            return
        if path == "/api/documentos/generar-resolucion":
            self._send_json(api_documento_generar_resolucion(str(data.get("fecha") or self._q(query, "fecha", ""))))
            return
        if path == "/api/documentos/generar-resolucion-permiso":
            self._send_json(api_documento_generar_resolucion_permiso(str(data.get("fecha") or self._q(query, "fecha", ""))))
            return
        if path == "/api/resolucion-permiso/extras":
            self._send_json(api_resolucion_permiso_extras())
            return
        if path == "/api/resolucion-permiso/extras/guardar":
            self._send_json(api_resolucion_permiso_extras_guardar(data))
            return
        if path == "/api/documentos/generar-aporcionamiento":
            sin_comer = data.get("sin_comer_franco")
            if sin_comer is None:
                sin_comer = self._q(query, "sin_comer_franco", False)
            self._send_json(api_documento_generar_aporcionamiento(
                str(data.get("fecha") or self._q(query, "fecha", "")), sin_comer))
            return
        if path == "/api/documentos/generar-franco-improviso":
            self._send_json(api_documento_generar_franco_improviso(data))
            return
        if path == "/api/documentos/generar-rel-franco":
            self._send_json(api_documento_generar_rel_franco(str(data.get("fecha") or self._q(query, "fecha", ""))))
            return
        if path == "/api/documentos/generar-rel-franco-dia":
            self._send_json(api_documento_generar_rel_franco_dia(str(data.get("fecha") or self._q(query, "fecha", ""))))
            return
        if path == "/api/documentos/generar-rel-franco-paes":
            self._send_json(api_documento_generar_rel_franco_paes(str(data.get("fecha") or self._q(query, "fecha", ""))))
            return
        if path == "/api/rol/generar":
            self._send_json(api_rol_generar(str(data.get("mes") or "")))
            return
        if path == "/api/rol/generar-todo":
            self._send_json(api_rol_generar_todo())
            return
        if path == "/api/plan/preview":
            self._send_json(api_plan_preview(
                str(data.get("desde") or ""),
                str(data.get("hasta") or ""),
                bool(data.get("limpiar")),
            ))
            return
        if path == "/api/plan/aplicar":
            self._send_json(api_plan_aplicar(
                str(data.get("desde") or ""),
                str(data.get("hasta") or ""),
                bool(data.get("limpiar")),
            ))
            return
        if path == "/api/plan/base-preview":
            self._send_json(api_plan_base_preview(
                str(data.get("desde") or ""),
                str(data.get("hasta") or ""),
                bool(data.get("batuco", True)),
                bool(data.get("rebalancear")),
                str(data.get("proteger") or ""),
            ))
            return
        if path == "/api/plan/base-aplicar":
            self._send_json(api_plan_base_aplicar(
                str(data.get("desde") or ""),
                str(data.get("hasta") or ""),
                bool(data.get("batuco", True)),
                bool(data.get("rebalancear")),
                str(data.get("proteger") or ""),
            ))
            return
        if path == "/api/plan/sugerencia-preview":
            self._send_json(api_plan_sugerencia_preview(data))
            return
        if path == "/api/plan/sugerencia-aplicar":
            self._send_json(api_plan_sugerencia_aplicar(data))
            return
        if path == "/api/plan/batuco":
            self._send_json(api_plan_batuco_guardar(data))
            return
        if path == "/api/franco/generar":
            self._send_json(api_franco_generar(data.get("viernes")))
            return
        if path == "/api/franco/generar-separado":
            promo = data.get("promo")
            if promo is None:
                promo = self._q(query, "promo", None)
            viernes = data.get("viernes") or self._q(query, "viernes", "")
            self._send_json(api_franco_generar_separado(viernes, promo))
            return
        if path == "/api/backup":
            self._send_json(api_backup())
            return
        if path == "/api/abrir-excel":
            self._send_json(api_abrir_excel())
            return
        if path == "/api/conflictos/resolver":
            id_ = str(data.get("novedad_id") or "").strip()
            fecha = str(data.get("fecha") or "").strip()
            if not id_ or not fecha:
                raise AppError("Faltan datos para resolver el conflicto.", "DATOS")
            conflictos = resolver_conflicto(id_, fecha)
            self._send_json({"ok": True, "conflictos": conflictos, "total": len(conflictos)})
            return
        if path == "/api/conflictos/aplicar-reemplazo":
            nid = str(data.get("novedad_id") or "").strip()
            fecha = str(data.get("fecha") or "").strip()
            reemplazo_id = str(data.get("reemplazo_id") or "").strip()
            if not nid or not fecha or not reemplazo_id:
                raise AppError("Faltan datos para aplicar el reemplazo.", "DATOS")
            res = aplicar_reemplazo(nid, fecha, reemplazo_id)
            self._send_json(res)
            return
        self._send_json({"ok": False, "error": "Ruta no encontrada", "codigo": "404"}, 404)

    def do_PUT(self):
        self._manejar(self._put)

    def _put(self):
        path = urlparse(self.path).path
        query = parse_qs(urlparse(self.path).query)
        data = self._leer_json()
        m = re.match(r"^/api/novedades/([^/]+)/estado$", path)
        if m:
            id_ = unquote(m.group(1))
            novedad, conflictos = cambiar_estado(id_, data.get("estado"))
            self._send_json({"ok": True, "novedad": novedad, "conflictos": conflictos})
            return
        m = re.match(r"^/api/novedades/([^/]+)$", path)
        if m:
            id_ = unquote(m.group(1))
            novedad, conflictos = actualizar_novedad(id_, data)
            self._send_json({"ok": True, "novedad": novedad, "conflictos": conflictos})
            return
        self._send_json({"ok": False, "error": "Ruta no encontrada", "codigo": "404"}, 404)

    def do_DELETE(self):
        self._manejar(self._delete)

    def _delete(self):
        path = urlparse(self.path).path
        m = re.match(r"^/api/novedades/([^/]+)$", path)
        if m:
            id_ = unquote(m.group(1))
            conflictos = eliminar_novedad(id_)
            self._send_json({"ok": True, "conflictos": conflictos, "total": len(conflictos)})
            return
        self._send_json({"ok": False, "error": "Ruta no encontrada", "codigo": "404"}, 404)

    def log_message(self, fmt, *args):
        sys.stderr.write(
            "[%s] %s\n" % (dt.datetime.now().strftime("%H:%M:%S"), fmt % args)
        )


def main():
    parser = argparse.ArgumentParser(description="Centro de Novedades SLC")
    parser.add_argument("--excel", default=str(EXCEL_DEFAULT), help="Ruta al ROL GUARDIAS SLC.xlsx")
    parser.add_argument("--host", default=os.environ.get("HOST", "127.0.0.1"), help="Host (solo local por defecto)")
    parser.add_argument("--port", type=int, default=int(os.environ.get("PORT", "8765")), help="Puerto")
    parser.add_argument("--no-browser", action="store_true", help="No abrir el navegador")
    args = parser.parse_args()

    CONFIG["excel"] = Path(args.excel).expanduser().resolve()
    CONFIG["host"] = args.host
    set_excel_path(CONFIG["excel"])

    servidor = None
    puerto = None
    if os.environ.get("PORT"):
        # En despliegue usar puerto exacto
        try:
            servidor = ThreadingHTTPServer((args.host, int(os.environ.get("PORT", args.port))), Handler)
            puerto = int(os.environ.get("PORT", args.port))
        except OSError as e:
            print(f"ERROR: no se pudo usar puerto {os.environ.get('PORT')}: {e}")
            return 1
    else:
        for p in range(args.port, args.port + 12):
            try:
                servidor = ThreadingHTTPServer((args.host, p), Handler)
                puerto = p
                break
            except OSError:
                continue

    if servidor is None:
        print(f"ERROR: no encontre un puerto libre entre {args.port} y {args.port + 11}.")
        return 1

    url = f"http://{args.host}:{puerto}/"
    print("=" * 60)
    print("  CENTRO DE NOVEDADES SLC")
    print("=" * 60)
    print(f"  Excel   : {CONFIG['excel']}")
    print(f"  Interfaz: {url}")
    print("  Cierra esta ventana o presiona Ctrl+C para detener.")
    print("=" * 60)

    if not args.no_browser and args.host in ("127.0.0.1", "localhost"):
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()

    try:
        servidor.serve_forever()
    except KeyboardInterrupt:
        print("\nCerrando...")
    finally:
        servidor.server_close()
    return 0


if __name__ == "__main__":
    sys.exit(main())
