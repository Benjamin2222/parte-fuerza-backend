#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
rol_store.py — capa de almacenamiento del rol (ROL GUARDIAS SLC.xlsx)
=====================================================================

Fase 1 de la migracion a base de datos interna: todo el acceso directo
a la hoja del rol pasa por este modulo. Hoy lee/escribe el Excel con
openpyxl; manana podra respaldarse en SQLite sin cambiar a la app.

Exporta las primitivas que usa la interfaz y los escenarios:
  - detectar la hoja del rol real (GUARDIA CUARTEL o Hoja1)
  - leer personas, fechas, marcas, estudiantes, UFEC, promos, estadisticas
  - escribir una celda con su marca visual
  - respaldos, restauracion y bitacora de operaciones
"""
from __future__ import annotations

import datetime as dt
import json
import os
import re
import shutil
import stat
import unicodedata
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, PatternFill, Font
from openpyxl.cell.cell import MergedCell

DIR_BASE = Path(__file__).resolve().parent
EXCEL_DEFAULT = DIR_BASE / "ROL GUARDIAS SLC.xlsx"
_CONFIG = {"excel": EXCEL_DEFAULT}

HOJA_ESTUDIANTES = "GUARDIA ESTUDIANTES"
HOJA_UFEC = "GUARDIA UFEC"
HOJA_SUGERIDO = "ROL SUGERIDO"

AlignmentCENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
CENTER = AlignmentCENTER


def set_excel_path(ruta):
    """Define que Excel es la fuente del rol (lo llama la app al arrancar)."""
    _CONFIG["excel"] = Path(ruta).expanduser().resolve()


class AppError(Exception):
    def __init__(self, message, code="ERROR", status=400):
        super().__init__(message)
        self.message = message
        self.code = code
        self.status = status


class SinRol(AppError):
    def __init__(self, message=None):
        super().__init__(
            message
            or "No se encontro ROL GUARDIAS SLC.xlsx en esta carpeta. "
               "Copia el archivo y vuelve a intentar.",
            "SIN_ROL",
            409,
        )


class ExcelAbierto(AppError):
    def __init__(self, message=None):
        super().__init__(
            message
            or "El Excel parece estar abierto. Cierralo y vuelve a intentar.",
            "EXCEL_ABIERTO",
            409,
        )




def normalizar(texto):
    s = unicodedata.normalize("NFD", str(texto or ""))
    s = "".join(c for c in s if not unicodedata.combining(c))
    return re.sub(r"\s+", " ", s).strip().upper()


def normalizar_run(run):
    return re.sub(r"[\s.]", "", str(run or "")).strip().upper()


def persona_id(run, nombre):
    run = str(run or "").strip()
    return run if run else "NOMBRE:" + normalizar(nombre)


def fecha_desde_celda(valor):
    if isinstance(valor, dt.datetime):
        return valor.date()
    if isinstance(valor, dt.date):
        return valor
    if isinstance(valor, (int, float)):
        try:
            return dt.date(1899, 12, 30) + dt.timedelta(days=int(valor))
        except Exception:
            return None
    if isinstance(valor, str):
        texto = valor.strip()
        for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d/%m/%Y", "%Y/%m/%d"):
            try:
                return dt.datetime.strptime(texto[:10], fmt).date()
            except ValueError:
                continue
    return None


def parse_fecha(valor):
    if isinstance(valor, dt.datetime):
        return valor.date()
    if isinstance(valor, dt.date):
        return valor
    return fecha_desde_celda(valor)


def fecha_iso(valor):
    f = parse_fecha(valor)
    return f.isoformat() if f else ""




def normalizar_marca(valor):
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return "1" if valor else ""
    if isinstance(valor, (int, float)):
        try:
            return "1" if int(valor) == 1 else str(valor).strip()
        except Exception:
            return str(valor).strip()
    return str(valor).strip().upper()


# --- Marcas del rol actualizado (texto + color) -----------------------------

ALIAS_MARCAS = {
    # En el rol real: 1 = guardia, 2 = emergencia, BATUCO = semana de Batuco.
    "2": "EMERGENCIA",
    "E": "EMERGENCIA",
    "EMG": "EMERGENCIA",
    "BAT": "BATUCO",
    "GDI BATU": "BATUCO",
    "GDI  BATU": "BATUCO",
    "PER": "PERMISO",
    "PERM": "PERMISO",
    "P": "PERMISO",
    "LIC": "LICENCIA",
    "F.U": "F.U.",
    "FUERA": "F.U.",
    "FU": "F.U.",
    # Permiso especial: falta ese dia y al dia siguiente vuelve disponible.
    "P/E": "P. ESPECIAL",
    "P.E.": "P. ESPECIAL",
    "PE": "P. ESPECIAL",
    # Licencia psicologica: bloquea servicio, pero habilita franco de finde.
    "LP": "LICENCIA P",
    "LIC P": "LICENCIA P",
    "LIC. P": "LICENCIA P",
    "LICENCIA P": "LICENCIA P",
    # Prueba afuera del regimiento: bloquea guardia y cuenta como FALTAN.
    "PAES": "PAES",
}

# Marcas que impiden asignar una guardia ese dia.
# UFEC, ESTUDIANTES y EMERGENCIA NO bloquean: pueden hacer guardia en el cuartel.
# ARRESTO bloquea: el soldado está arrestado y no puede servir ese día.
# F.U. bloquea: el soldado está fuera de la unidad (BOE o domicilio particular).
# MZS (Macro Zona Sur) NO bloquea guardia por el momento: no sabemos
# cuando volveran a ir a la Araucania, asi que se trata como informativa.
MARCAS_BLOQUEAN = {
    "BATUCO", "LICENCIA", "LICENCIA P", "PERMISO", "FUGA", "PAES",
    "UFEK", "DESPLIEGUE", "PRE DESPLIEGUE", "P. ESPECIAL",
    "S", "C", "+",
    "ARRESTO",
    "F.U.",
    # Franco rotulado a mano (p. ej. franco post-Batuco): no puede servir
    # ni recibir otro franco ese dia.
    "FRANCO",
    # Turno de vacaciones (enero): bloquea guardia y servicios.
    "VACACIONES",
}

# Marcas que ocupan la celda (incluye guardia ya asignada).
MARCAS_OCUPAN = MARCAS_BLOQUEAN | {"1"}

# Marcas que son solo una condicion de la persona y no la ocupan.
MARCAS_CONDICION = {"UFEC", "ESTUDIANTES", "EMERGENCIA", "MZS"}

# Para franco: UFEC no puede salir de Santiago y EMERGENCIA queda de servicio.
# ESTUDIANTES si puede salir franco (solo tiene restriccion Batuco/MZS).
# La licencia psicologica NO bloquea franco: pueden salir el fin de semana.
MARCAS_NO_FRANCO = (MARCAS_OCUPAN - {"LICENCIA P"}) | {"EMERGENCIA", "UFEC"}

# Color de la leyenda -> marca. Se usa cuando la celda no tiene texto.
COLOR_MARCA = {
    ("rgb", "FF0000", 0.0): "BATUCO",
    ("theme", 5, 0.0): "MZS",
    ("theme", 5, 0.6): "MZS",
    ("theme", 4, -0.25): "UFEC",
    ("theme", 9, 0.6): "ESTUDIANTES",
    ("rgb", "FFC000", 0.0): "LICENCIA",
    ("theme", 7, 0.0): "LICENCIA",
    ("theme", 7, 0.4): "LICENCIA",
    ("rgb", "E1BEE7", 0.0): "LICENCIA P",
    ("rgb", "FFE699", 0.0): "PAES",
    ("theme", 1, 0.0): "FUGA",
    ("rgb", "7030A0", 0.0): "PERMISO",
    ("rgb", "00B0F0", 0.0): "UFEK",
}

# Estilo que escribe la app cuando edita una celda.
ESTILO_MARCA = {
    "BATUCO": ("BATUCO", "FF0000", "FFFFFF"),
    "MZS": ("MZS", "ED7D31", "FFFFFF"),
    "UFEC": ("UFEC", "2F5597", "FFFFFF"),
    "ESTUDIANTES": ("ESTUDIANTES", "C6E0B4", "000000"),
    "LICENCIA": ("LICENCIA", "FFC000", "000000"),
    "LICENCIA P": ("LIC. P", "E1BEE7", "000000"),
    "FUGA": ("FUGA", "000000", "FFFFFF"),
    "PERMISO": ("PERMISO", "7030A0", "FFFFFF"),
    "UFEK": ("UFEK", "00B0F0", "000000"),
    "EMERGENCIA": ("EMERGENCIA", "FCE4D6", "000000"),
    "DESPLIEGUE": ("DESPLIEGUE", "ED7D31", "FFFFFF"),
    "PRE DESPLIEGUE": ("PRE DESPLIEGUE", "ED7D31", "FFFFFF"),
    "ARRESTO": ("ARRESTO", "7F0000", "FFFFFF"),
    "F.U.": ("F.U.", "1F4E78", "FFFFFF"),
    "FRANCO": ("FRANCO", "B4C6E7", "000000"),
    "PAES": ("PAES", "FFE699", "000000"),
}

# Aproximacion RGB de los colores de tema para poder restaurarlos.
THEME_RGB = {
    (0, 0.0): "FFFFFF", (1, 0.0): "000000",
    (4, 0.0): "5B9BD5", (4, 0.6): "DDEBF7", (4, -0.25): "2F5597",
    (5, 0.0): "ED7D31", (5, 0.6): "F8CBAD",
    (7, 0.0): "FFC000", (7, 0.4): "FFD966",
    (8, 0.0): "4472C4", (9, 0.0): "70AD47", (9, 0.6): "C6E0B4",
}


def _rgb6(valor):
    s = str(valor or "").upper().replace("#", "")
    if len(s) == 8:
        s = s[-6:]
    return s


def _color_sig(cell):
    """Devuelve (tipo, valor, tint) del relleno de una celda."""
    f = getattr(cell, "fill", None)
    if not f or f.patternType is None:
        return None
    fg = f.fgColor
    if fg.type == "rgb" and fg.rgb:
        return ("rgb", _rgb6(fg.rgb), 0.0)
    if fg.type == "theme" and fg.theme is not None:
        return ("theme", int(fg.theme), round(float(fg.tint or 0), 3))
    return None


def _color_sig_str(cell):
    sig = _color_sig(cell)
    if not sig:
        return ""
    return f"{sig[0]}:{sig[1]}:{sig[2]}"


def _aplicar_color_sig(cell, sig_txt):
    """Restaura un relleno guardado como texto (rgb:... / theme:...)."""
    if not sig_txt:
        cell.fill = PatternFill(fill_type=None)
        return
    partes = str(sig_txt).split(":")
    tipo = partes[0]
    color = None
    if tipo == "rgb" and len(partes) >= 2:
        color = partes[1]
    elif tipo == "theme" and len(partes) >= 3:
        try:
            tema = int(partes[1])
            tint = round(float(partes[2]), 3)
        except (ValueError, TypeError):
            tema, tint = 0, 0.0
        color = THEME_RGB.get((tema, tint))
        if color is None:
            for (t, _), rgb in THEME_RGB.items():
                if t == tema:
                    color = rgb
                    break
    if color:
        cell.fill = PatternFill("solid", fgColor=color)
    else:
        cell.fill = PatternFill(fill_type=None)


def normalizar_marca_visual(valor):
    s = normalizar_marca(valor)
    return ALIAS_MARCAS.get(s, s)


def color_marca(cell):
    """Marca inferida solo por el color de la celda (leyenda del rol).

    Solo cuenta la leyenda real de la hoja (BATUCO, MZS, UFEC, ESTUDIANTES,
    LICENCIA, FUGA, PERMISO). Otros rellenos (fines de semana, etc.) no son
    marca y no deben interpretarse como novedad.
    """
    sig = _color_sig(cell)
    if not sig:
        return ""
    tipo, valor, tint = sig
    for (t, v, tt), marca in COLOR_MARCA.items():
        if tipo == t and str(valor) == str(v) and abs(tint - tt) <= 0.08:
            return marca
    return ""


def marca_celda(cell):
    """Marca real de una celda: primero el texto, luego el color."""
    texto = normalizar_marca_visual(cell.value)
    if texto:
        return texto
    return color_marca(cell)


def aplicar_marca(cell, marca):
    """Escribe valor y color coherentes con la leyenda del rol."""
    marca = normalizar_marca_visual(marca)
    if marca == "":
        cell.value = None
        cell.fill = PatternFill(fill_type=None)
        return
    if marca == "1":
        cell.value = 1
        cell.fill = PatternFill(fill_type=None)
        return
    if marca in ESTILO_MARCA:
        valor, color, fuente = ESTILO_MARCA[marca]
        cell.value = valor
        cell.fill = PatternFill("solid", fgColor=color)
        cell.font = Font(color=fuente)
        cell.alignment = CENTER
        return
    cell.value = marca




def rango_fechas(desde, hasta, limite=370):
    if not desde or not hasta:
        return []
    if hasta < desde:
        desde, hasta = hasta, desde
    dias = []
    f = desde
    while f <= hasta and len(dias) < limite:
        dias.append(f)
        f += dt.timedelta(days=1)
    return dias


def semanas_batuco(fechas):
    semanas = 0
    prev = None
    for f in sorted(fechas):
        if prev is not None and (f - prev).days < 7:
            continue
        prev = f
        semanas += 1
    return semanas




def leer_json(ruta):
    try:
        with open(ruta, "r", encoding="utf-8") as fh:
            return json.load(fh)
    except Exception:
        return None


def escribir_json(ruta, datos):
    tmp = str(ruta) + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(datos, fh, ensure_ascii=False, indent=2)
    os.replace(tmp, ruta)




def ruta_excel():
    env = os.environ.get("ROL_GUARDIAS_EXCEL")
    if env:
        return Path(env).expanduser().resolve()
    return Path(_CONFIG["excel"]).expanduser().resolve()


def verificar_excel_cerrado():
    p = ruta_excel()
    if not p.exists():
        raise SinRol()
    for f in p.parent.glob("~$*"):
        if f.name.startswith("~$"):
            raise ExcelAbierto(
                f"El Excel parece estar abierto (archivo de bloqueo {f.name}). "
                "Cierralo y vuelve a intentar."
            )


def backup(etiqueta="auto"):
    src = ruta_excel()
    if not src.exists():
        raise SinRol()
    destino_dir = DIR_BASE / "_respaldo" / "novedades"
    destino_dir.mkdir(parents=True, exist_ok=True)
    sello = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    etiqueta = re.sub(r"[^A-Za-z0-9_-]+", "-", str(etiqueta or "auto")).strip("-") or "auto"
    destino = destino_dir / f"ROL GUARDIAS SLC - {sello} - {etiqueta}.xlsx"
    shutil.copy2(src, destino)
    respaldos = sorted(
        destino_dir.glob("ROL GUARDIAS SLC - [0-9]*.xlsx"),
        key=lambda p: p.name,
        reverse=True,
    )
    for viejo in respaldos[25:]:
        try:
            viejo.unlink()
        except OSError:
            pass
    return destino


def _respaldos_disponibles():
    destino_dir = DIR_BASE / "_respaldo" / "novedades"
    if not destino_dir.exists():
        return []
    res = []
    for p in sorted(destino_dir.glob("ROL GUARDIAS SLC - [0-9]*.xlsx"),
                    key=lambda x: x.name, reverse=True):
        try:
            rest = p.name[len("ROL GUARDIAS SLC - "):]
            sello, _, etiqueta = rest.partition(" - ")
            fecha = dt.datetime.strptime(sello, "%Y%m%d-%H%M%S")
        except ValueError:
            fecha = None
        etiqueta = etiqueta[:-5] if etiqueta.endswith(".xlsx") else etiqueta
        res.append({
            "nombre": p.name,
            "fecha": fecha.strftime("%d-%m-%Y %H:%M:%S") if fecha else sello,
            "etiqueta": etiqueta or "respaldo",
            "tamano": p.stat().st_size,
        })
    return res


def api_respaldos():
    return {"ok": True, "respaldos": _respaldos_disponibles()}


def api_respaldo_restaurar(data):
    """Restaura un respaldo anterior como rol actual (con respaldo previo)."""
    with _LOCK:
        nombre = str((data or {}).get("nombre") or "").strip()
        if not re.match(r"^ROL GUARDIAS SLC - [0-9]{8}-[0-9]{6} - [A-Za-z0-9_-]+\.xlsx$", nombre):
            raise AppError("Respaldo no valido.", "NOMBRE", 400)
        destino_dir = (DIR_BASE / "_respaldo" / "novedades").resolve()
        p = (destino_dir / nombre).resolve()
        if p.parent != destino_dir or not p.exists():
            raise AppError("Respaldo no encontrado.", "SIN_RESPALDO", 404)
        copia_previa = backup("antes-restaurar")
        shutil.copy2(p, ruta_excel())
        global _MTIME_CONOCIDO
        _MTIME_CONOCIDO = _mtime_actual()
        _trazar(f"respaldo-restaurado:{p.name}",
                f"estado previo guardado en {copia_previa.name}")
        return {"ok": True, "restaurado": p.name,
                "respaldo_previo": copia_previa.name}


def _parece_rol(ws):
    return _fila_encabezado_rol(ws) is not None




# ---------------------------------------------------------------------------
# Ajustes manuales: celdas que el usuario edito a mano y que NINGUNA
# regeneracion automatica debe borrar (se vuelven a aplicar al final).
# ---------------------------------------------------------------------------

RUTA_AJUSTES = DIR_BASE / "DATOS" / "ajustes_manuales.json"
RUTA_TRAZA = DIR_BASE / "DATOS" / "historial.jsonl"


def _trazar(evento, detalle=""):
    """Historial interno de las operaciones de la app (append-only JSONL)."""
    try:
        RUTA_TRAZA.parent.mkdir(parents=True, exist_ok=True)
        with RUTA_TRAZA.open("a", encoding="utf-8") as f:
            f.write(json.dumps(
                {"ts": dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                 "evento": str(evento), "detalle": str(detalle)},
                ensure_ascii=False) + "\n")
    except OSError:
        pass


# Deteccion de cambios hechos afuera de la app (por ejemplo con Excel):
# cualquier escritura de la app recuerda la fecha de modificacion del Excel;
# si cambia por fuera, se avisa en el estado de la app.
_MTIME_CONOCIDO = None


def _mtime_actual():
    try:
        return ruta_excel().stat().st_mtime
    except OSError:
        return None


_MTIME_CONOCIDO = _mtime_actual()


def _excel_modificado_afuera():
    actual = _mtime_actual()
    return bool(_MTIME_CONOCIDO is not None and actual is not None
                and abs(actual - _MTIME_CONOCIDO) > 1e-3)




def cargar_ajustes_manuales():
    try:
        datos = json.loads(RUTA_AJUSTES.read_text(encoding="utf-8"))
        return datos if isinstance(datos, dict) else {}
    except Exception:
        return {}


def guardar_ajustes_manuales(datos):
    RUTA_AJUSTES.parent.mkdir(parents=True, exist_ok=True)
    tmp = RUTA_AJUSTES.with_suffix(".tmp")
    tmp.write_text(json.dumps(datos, ensure_ascii=False, indent=2, sort_keys=True),
                   encoding="utf-8")
    os.replace(tmp, RUTA_AJUSTES)


def registrar_ajuste_manual(persona_id, fechas, marca):
    """Guarda que estas celdas son un ajuste manual del usuario."""
    if not persona_id or not fechas:
        return
    datos = cargar_ajustes_manuales()
    sello = dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    for fecha in fechas:
        datos[f"{persona_id}|{fecha}"] = {"marca": marca or "", "ts": sello}
    guardar_ajustes_manuales(datos)


def liberar_ajustes_manuales(persona_id, fechas):
    datos = cargar_ajustes_manuales()
    quitados = 0
    for fecha in fechas or []:
        clave = f"{persona_id}|{fecha}"
        if clave in datos:
            del datos[clave]
            quitados += 1
    if quitados:
        guardar_ajustes_manuales(datos)
    return quitados


def reaplicar_ajustes_manuales(wb, ws):
    """Vuelve a escribir los ajustes manuales sobre el rol (tras regenerar)."""
    personas = leer_personas(ws)
    por_id = {p["id"]: p for p in personas}
    fechas = leer_fechas(ws)
    mapa = {f: c for c, f in fechas}
    datos = cargar_ajustes_manuales()
    aplicados = 0
    for clave, valor in datos.items():
        if "|" not in clave:
            continue
        pid, fecha_txt = clave.split("|", 1)
        f = parse_fecha(fecha_txt)
        persona = por_id.get(pid)
        if not f or not persona or f not in mapa:
            continue
        cell = ws.cell(persona["fila"], mapa[f])
        if isinstance(cell, MergedCell):
            continue
        marca = (valor or {}).get("marca", "")
        if marca_celda(cell) == marca:
            continue
        aplicar_marca(cell, marca)
        aplicados += 1
    return aplicados




def detectar_hoja_base(wb):
    """Elige la hoja del rol real.

    Prioriza GUARDIA CUARTEL (rol actualizado) y luego Hoja1 (layout viejo).
    Si ninguna calza, busca cualquier hoja que parezca rol.
    """
    for nombre in ("GUARDIA CUARTEL", "Hoja1"):
        if nombre in wb.sheetnames and _parece_rol(wb[nombre]):
            return nombre
    for nombre in wb.sheetnames:
        if _parece_rol(wb[nombre]):
            return nombre
    return "Hoja1"


def cargar_wb(read_only=False, data_only=False):
    """Abre el rol. Por defecto lo carga completo (data_only=False).

    read_only=True abre solo lectura (mas rapido); data_only=True devuelve
    los valores calculados en vez de las formulas (para documentos).
    """
    p = ruta_excel()
    if not p.exists():
        raise SinRol()
    wb = openpyxl.load_workbook(p, read_only=read_only, data_only=data_only)
    return wb


def guardar_wb(wb, etiqueta="auto"):
    verificar_excel_cerrado()
    p = ruta_excel()
    backup(etiqueta)
    tmp = p.with_name(p.stem + ".tmp.xlsx")
    try:
        wb.save(tmp)
        try:
            modo = stat.S_IMODE(p.stat().st_mode)
            os.chmod(tmp, modo)
        except OSError:
            pass
        os.replace(tmp, p)
        global _MTIME_CONOCIDO
        _MTIME_CONOCIDO = _mtime_actual()
        _trazar(f"guardar:{etiqueta}", p.name)
    finally:
        if tmp.exists():
            try:
                tmp.unlink()
            except OSError:
                pass


# ---------------------------------------------------------------------------
# Lectura del rol
# ---------------------------------------------------------------------------



def _fila_encabezado_rol(ws):
    """Encuentra la fila que tiene GRADO / APELLIDOS / RUN y varias fechas."""
    for r in range(1, min(8, ws.max_row) + 1):
        valores = [
            normalizar(str(ws.cell(r, c).value or ""))
            for c in range(1, min(ws.max_column, 50) + 1)
        ]
        tiene_grado = any(v == "GRADO" for v in valores)
        tiene_nombre = any("APELLIDO" in v or v == "NOMBRE" for v in valores)
        tiene_run = any(v == "RUN" for v in valores)
        if not (tiene_grado and tiene_nombre and tiene_run):
            continue
        return r
    return None


def columnas_rol(ws):
    """Detecta las columnas de la hoja de rol.

    Soporta el layout viejo (Hoja1, encabezado fila 3) y el nuevo
    (GUARDIA CUARTEL, encabezado fila 4).
    Devuelve: grado, nombre, run, promo, primera_fecha y fila_encabezado.
    """
    fila = _fila_encabezado_rol(ws) or 3
    cols = {"grado": None, "nombre": None, "run": None, "promo": None}
    for c in range(1, min(ws.max_column, 50) + 1):
        v = normalizar(str(ws.cell(fila, c).value or ""))
        if not v:
            continue
        if v == "GRADO" and cols["grado"] is None:
            cols["grado"] = c
        elif ("APELLIDO" in v or v == "NOMBRE") and cols["nombre"] is None:
            cols["nombre"] = c
        elif v == "RUN" and cols["run"] is None:
            cols["run"] = c
        elif "PROMOCION" in v and cols["promo"] is None:
            cols["promo"] = c
    # Valores por defecto segun el layout historico.
    if cols["grado"] is None:
        cols["grado"] = 3
    if cols["nombre"] is None:
        cols["nombre"] = 4 if cols["grado"] == 3 and fila >= 4 else 5
    if cols["run"] is None:
        cols["run"] = cols["nombre"] + 1
    # Fila donde estan las fechas (puede ser distinta del encabezado,
    # p. ej. ROL SUGERIDO tiene fechas en la fila 3 y encabezado en la 4).
    fila_fechas = None
    for r in range(1, 9):
        cnt = 0
        for c in range(1, ws.max_column + 1):
            f = fecha_desde_celda(ws.cell(r, c).value)
            if f and f.year >= 2001:
                cnt += 1
        if cnt >= 5:
            fila_fechas = r
            break
    if fila_fechas is None:
        fila_fechas = fila
    primera = None
    for c in range(1, ws.max_column + 1):
        f = fecha_desde_celda(ws.cell(fila_fechas, c).value)
        if f and f.year >= 2001:
            primera = c
            break
    cols["primera_fecha"] = primera or (cols["run"] + 1)
    cols["fila_encabezado"] = fila
    cols["fila_fechas"] = fila_fechas
    return cols


def leer_personas(ws):
    cols = columnas_rol(ws)
    personas = []
    for r in range(cols["fila_encabezado"] + 1, ws.max_row + 1):
        nombre = str(ws.cell(r, cols["nombre"]).value or "").strip()
        if not nombre:
            continue
        grado = str(ws.cell(r, cols["grado"]).value or "").strip()
        run = str(ws.cell(r, cols["run"]).value or "").strip()
        promo = None
        if cols["promo"]:
            v = ws.cell(r, cols["promo"]).value
            try:
                promo = int(float(v)) if v not in (None, "") else None
            except (ValueError, TypeError):
                promo = None
        personas.append({
            "fila": r,
            "grado": grado,
            "nombre": nombre,
            "run": run,
            "promo": promo,
            "id": persona_id(run, nombre),
        })
    return personas


def leer_fechas(ws):
    cols = columnas_rol(ws)
    fila = cols.get("fila_fechas", cols["fila_encabezado"])
    fechas = []
    for c in range(cols["primera_fecha"], ws.max_column + 1):
        f = fecha_desde_celda(ws.cell(fila, c).value)
        if f and f.year >= 2001:
            fechas.append((c, f))
    return fechas




def leer_estudiantes(wb):
    if HOJA_ESTUDIANTES not in wb.sheetnames:
        return set()
    ws = wb[HOJA_ESTUDIANTES]
    res = set()
    for r in range(9, ws.max_row + 1):
        nombre = str(ws.cell(r, 5).value or "").strip()
        if nombre:
            res.add(normalizar(nombre))
    return res


def leer_ufec(wb):
    """Soldados UFEC (hoja GUARDIA UFEC): condicion, no son guardia ni servicio.
    Pueden hacer guardia en el cuartel; no pueden ir a BATUCO ni a MZS."""
    if HOJA_UFEC not in wb.sheetnames:
        return set()
    ws = wb[HOJA_UFEC]
    res = set()
    for r in range(9, ws.max_row + 1):
        nombre = str(ws.cell(r, 5).value or "").strip()
        if nombre:
            res.add(normalizar(nombre))
    return res


def condicionales(wb):
    """Estudiantes + UFEC: pueden hacer guardia en el cuartel, no Batuco ni MZS."""
    return leer_estudiantes(wb) | leer_ufec(wb)




def _promos_desde_promociones():
    """Lee la hoja PROMOCIONES del rol actual (si existe)."""
    p = ruta_excel()
    if not p.exists():
        return {}
    try:
        wb = openpyxl.load_workbook(str(p), data_only=True, read_only=True)
    except Exception:
        return {}
    try:
        if "PROMOCIONES" not in wb.sheetnames:
            return {}
        ws = wb["PROMOCIONES"]
        res = {}
        for r in range(2, ws.max_row + 1):
            run = ws.cell(r, 1).value
            promo = ws.cell(r, 3).value
            if run and promo not in (None, ""):
                try:
                    res[normalizar_run(run)] = int(float(promo))
                except (ValueError, TypeError):
                    pass
        return res
    finally:
        try:
            wb.close()
        except Exception:
            pass


def cargar_promo_por_run():
    """Carga el mapa RUN -> PROMO.

    Prioriza la hoja PROMOCIONES del rol actual. Si no existe, usa la
    sábana de datos (solo hojas con 'SABANA').
    Devuelve {run_normalizado: promo_int}."""
    promo_por_run = _promos_desde_promociones()
    sabana_path = DIR_BASE / "DATOS" / "SABANA DE DATOS SLC 2006 Y 2007.xlsx"
    if not sabana_path.exists():
        return promo_por_run
    try:
        wb_sab = openpyxl.load_workbook(str(sabana_path), data_only=True)
    except Exception:
        return promo_por_run
    hojas = [h for h in wb_sab.sheetnames if "SABANA" in h.upper()]
    for hoja in (hojas or wb_sab.sheetnames):
        ws = wb_sab[hoja]
        # Buscar fila de encabezado con PROMO y RUT
        header_row = None
        for r in range(1, min(15, ws.max_row + 1)):
            vals = [str(ws.cell(r, c).value or "").strip().upper() for c in range(1, ws.max_column + 1)]
            if "PROMO" in vals and "RUT" in vals:
                header_row = r
                break
        if header_row is None:
            continue
        # Encontrar columnas
        col_promo = None
        col_rut = None
        for c in range(1, ws.max_column + 1):
            v = str(ws.cell(header_row, c).value or "").strip().upper()
            if v == "PROMO":
                col_promo = c
            elif v == "RUT":
                col_rut = c
        if col_promo is None or col_rut is None:
            continue
        # Leer datos
        for r in range(header_row + 1, ws.max_row + 1):
            rut = str(ws.cell(r, col_rut).value or "").strip()
            promo = ws.cell(r, col_promo).value
            if rut and promo:
                try:
                    clave = normalizar_run(rut)
                    if clave not in promo_por_run:  # la primera hoja manda
                        promo_por_run[clave] = int(promo)
                except (ValueError, TypeError):
                    continue
    return promo_por_run


def promos_por_run_rol(ws_base):
    """RUN -> promoción. Prioriza la columna PROMOCION de Hoja1.

    Si la hoja no tiene esa columna (o la celda está vacía), usa la sábana
    de datos como respaldo.
    """
    mapa = dict(cargar_promo_por_run())
    cols = columnas_rol(ws_base)
    if not cols.get("promo"):
        return mapa
    for p in leer_personas(ws_base):
        if p.get("promo"):
            mapa[normalizar_run(p["run"])] = int(p["promo"])
    return mapa


def promos_rol(ws_base=None):
    """Años de promoción presentes en el rol, ordenados de menor a mayor.

    Usa la hoja PROMOCIONES (o la sábana como respaldo) y se limita a las
    personas que realmente están en el rol.
    """
    if ws_base is None:
        wb = cargar_wb()
        ws_base = wb[detectar_hoja_base(wb)]
    mapa = promos_por_run_rol(ws_base)
    anios = set()
    for p in leer_personas(ws_base):
        promo = p.get("promo")
        if not promo:
            promo = mapa.get(normalizar_run(p["run"]))
        if promo:
            anios.add(int(promo))
    return sorted(anios)


def clasificar_promo(promo, anios):
    """Devuelve 'antiguos', 'nuevos' o 'sin_promo' según las promos del rol."""
    if not anios or promo is None:
        return "sin_promo"
    return "antiguos" if int(promo) == anios[0] else "nuevos"


def cargar_datos_sabana_por_run():
    """Devuelve {run_normalizado: (celular, direccion, comuna)} desde la sabana."""
    sabana_path = DIR_BASE / "DATOS" / "SABANA DE DATOS SLC 2006 Y 2007.xlsx"
    if not sabana_path.exists():
        return {}
    try:
        wb_sab = openpyxl.load_workbook(str(sabana_path), data_only=True)
    except Exception:
        return {}
    datos = {}
    for hoja in wb_sab.sheetnames:
        ws = wb_sab[hoja]
        header_row = None
        for r in range(1, min(15, ws.max_row + 1)):
            vals = [str(ws.cell(r, c).value or "").strip().upper() for c in range(1, ws.max_column + 1)]
            if "PROMO" in vals and "RUT" in vals:
                header_row = r
                break
        if header_row is None:
            continue
        col_rut = col_cel = col_dir = col_com = None
        for c in range(1, ws.max_column + 1):
            v = str(ws.cell(header_row, c).value or "").strip().upper()
            if v == "RUT":
                col_rut = c
            elif v in ("CELULAR", "TELEFONO", "N.° CELULAR", "CEL"):
                col_cel = c
            elif v in ("DIRECCION", "DIRECCIÓN", "DOMICILIO"):
                col_dir = c
            elif v in ("COMUNA",):
                col_com = c
        if col_rut is None:
            continue
        for r in range(header_row + 1, ws.max_row + 1):
            rut = str(ws.cell(r, col_rut).value or "").strip()
            if not rut:
                continue
            cel = ws.cell(r, col_cel).value if col_cel else None
            direc = ws.cell(r, col_dir).value if col_dir else None
            com = ws.cell(r, col_com).value if col_com else None
            datos[normalizar_run(rut)] = (cel, direc, com)
    return datos




def leer_marcas(ws, fechas, personas):
    res = {p["id"]: {} for p in personas}
    for c, f in fechas:
        iso = f.isoformat()
        for p in personas:
            marca = marca_celda(ws.cell(p["fila"], c))
            if marca:
                res[p["id"]][iso] = marca
    return res


def calcular_carga(ws, fechas, personas):
    res = {}
    for p in personas:
        g = b = perm = lic = emer = mzs = fuga = ufec = est = otros = 0
        batucos = []
        mzs_dias = []
        fuga_fechas = []
        for c, f in fechas:
            marca = marca_celda(ws.cell(p["fila"], c))
            if marca == "1":
                g += 1
            elif marca == "BATUCO":
                b += 1
                batucos.append(f)
            elif marca == "PERMISO":
                perm += 1
            elif marca == "LICENCIA":
                lic += 1
            elif marca == "EMERGENCIA":
                emer += 1
            elif marca == "MZS":
                mzs += 1
                mzs_dias.append(f)
            elif marca == "FUGA":
                fuga += 1
                fuga_fechas.append(f)
            elif marca == "UFEC":
                ufec += 1
            elif marca == "ESTUDIANTES":
                est += 1
            elif marca:
                otros += 1
        semanas = semanas_batuco(batucos)
        mzs_semanas = semanas_batuco(mzs_dias)
        res[p["id"]] = {
            "g": g,
            "b": b,
            "b_semanas": semanas,
            "p": perm,
            "l": lic,
            "e": emer,
            "mzs": mzs,
            "mzs_semanas": mzs_semanas,
            "fuga": fuga,
            "fuga_desde": min(fuga_fechas).isoformat() if fuga_fechas else "",
            "ufec": ufec,
            "est": est,
            "otros": otros,
            "puntos": g + 14 * semanas + 14 * mzs_semanas + emer // 2,
        }
    return res




def calcular_candidatos_reemplazo(wb, persona_id_original, fecha_iso, fechas, mapa, personas, estudiantes, excluir_ids=None):
    """Calcula quien puede reemplazar la guardia de persona_id_original en fecha_iso.

    Reglas:
      - No tener guardia (1), Batuco, PERMISO o LICENCIA ese dia
      - No ir a BATUCO ni MZS (condiciones: estudiantes, UFEC)
      - No ser el soldado original
      - Ordenar por puntos (menos primero), penalizar si hizo guardia ayer
    Devuelve lista de candidatos con nombre, run, puntos, motivo_exclusion (si aplica).
    """
    f = parse_fecha(fecha_iso)
    if not f:
        return []
    col = mapa.get(f)
    if not col:
        return []
    excluir_ids = excluir_ids or set()

    cargas = calcular_carga(wb[detectar_hoja_base(wb)], fechas, personas)
    candidatos = []
    excluidos = []

    for p in personas:
        pid = p["id"]
        if pid == persona_id_original:
            continue
        if pid in excluir_ids:
            excluidos.append({
                "nombre": p["nombre"],
                "run": p["run"],
                "motivo": "Tiene una solicitud pendiente de aprobar ese dia",
            })
            continue

        es_est = normalizar(p["nombre"]) in estudiantes

        cell = wb[detectar_hoja_base(wb)].cell(p["fila"], col)
        if isinstance(cell, MergedCell):
            excluidos.append({
                "nombre": p["nombre"],
                "run": p["run"],
                "motivo": "Celda combinada (no se puede modificar)",
            })
            continue
        actual = marca_celda(cell)
        if actual in MARCAS_OCUPAN:
            motivo_map = {
                "1": "Ya tiene guardia (1) ese dia",
                "BATUCO": "Esta en Batuco esa semana",
                "MZS": "Esta en Macro Zona Sur (Araucania)",
                "PERMISO": "Ya tiene permiso ese dia",
                "LICENCIA": "Ya tiene licencia ese dia",
                "FUGA": "Esta en fuga: no esta disponible",
                "UFEK": "Esta en UFEK ese dia",
                "DESPLIEGUE": "Esta en despliegue ese dia",
            }
            excluidos.append({
                "nombre": p["nombre"],
                "run": p["run"],
                "motivo": motivo_map.get(actual, "Tiene otra marca ese dia"),
            })
            continue

        carga = cargas.get(pid, {})
        puntos = carga.get("puntos", 0)
        ayer = f - dt.timedelta(days=1)
        col_ayer = mapa.get(ayer)
        hizo_guardia_ayer = False
        if col_ayer:
            cell_ayer = wb[detectar_hoja_base(wb)].cell(p["fila"], col_ayer)
            if not isinstance(cell_ayer, MergedCell):
                marca_ayer = normalizar_marca(cell_ayer.value)
                if marca_ayer == "1":
                    hizo_guardia_ayer = True
        puntos_orden = puntos + (50 if hizo_guardia_ayer else 0)

        candidatos.append({
            "id": pid,
            "nombre": p["nombre"],
            "run": p["run"],
            "grado": p["grado"],
            "puntos": puntos,
            "puntos_orden": puntos_orden,
            "hizo_guardia_ayer": hizo_guardia_ayer,
        })

    candidatos.sort(key=lambda c: (c["puntos_orden"], normalizar(c["nombre"])))
    return {"candidatos": candidatos, "excluidos": excluidos}




def calcular_estadisticas(ws, fechas, personas):
    """Estadisticas reales por persona, calculadas desde el rol actual."""
    hoy = dt.date.today()
    res = {}
    for p in personas:
        guardias = []
        batucos = []
        mzs_dias = []
        perm = lic = emer = fuga = ufec = est = otros = 0
        fuga_fechas = []
        for c, f in fechas:
            marca = marca_celda(ws.cell(p["fila"], c))
            if marca == "1":
                guardias.append(f)
            elif marca == "BATUCO":
                batucos.append(f)
            elif marca == "PERMISO":
                perm += 1
            elif marca == "LICENCIA":
                lic += 1
            elif marca == "EMERGENCIA":
                emer += 1
            elif marca == "MZS":
                mzs_dias.append(f)
            elif marca == "FUGA":
                fuga += 1
                fuga_fechas.append(f)
            elif marca == "UFEC":
                ufec += 1
            elif marca == "ESTUDIANTES":
                est += 1
            elif marca:
                otros += 1
        fines = set()
        for f in guardias:
            if f.weekday() == 4:      # viernes
                fines.add(f)
            elif f.weekday() == 6:    # domingo -> mismo fin de semana
                fines.add(f - dt.timedelta(days=2))
        semanas = semanas_batuco(batucos)
        mzs_semanas = semanas_batuco(mzs_dias)
        ultima = max((f for f in guardias if f <= hoy), default=None)
        proxima = min((f for f in guardias if f >= hoy), default=None)
        res[p["id"]] = {
            "guardias": len(guardias),
            "fines_semana": len(fines),
            "batucos": len(batucos),
            "batuco_semanas": semanas,
            "mzs": len(mzs_dias),
            "mzs_semanas": mzs_semanas,
            "permisos": perm,
            "licencias": lic,
            "emergencias": emer,
            "fuga": fuga,
            "fuga_desde": min(fuga_fechas).isoformat() if fuga_fechas else "",
            "ufec": ufec,
            "estudiantes": est,
            "otros": otros,
            "puntos": len(guardias) + 14 * semanas + 14 * mzs_semanas + emer // 2,
            "ultima_guardia": ultima.isoformat() if ultima else "",
            "proxima_guardia": proxima.isoformat() if proxima else "",
            "dias_desde_ultima": (hoy - ultima).days if ultima else None,
            "fechas_guardia": [f.isoformat() for f in guardias],
        }
    return res




def viernes_semana(fecha):
    """Viernes que abre la semana de Batuco (viernes a viernes)."""
    wd = fecha.weekday()
    if wd >= 4:
        return fecha - dt.timedelta(days=wd - 4)
    return fecha - dt.timedelta(days=wd + 3)




def semana_batuco(fecha):
    v = viernes_semana(fecha)
    return [v + dt.timedelta(days=k) for k in range(7)]



def mtime_escritura():
    """Marca que la app acaba de escribir el Excel (limpia el aviso externo)."""
    global _MTIME_CONOCIDO
    _MTIME_CONOCIDO = _mtime_actual()

__all__ = ['ALIAS_MARCAS', 'AppError', 'CENTER', 'COLOR_MARCA', 'DIR_BASE', 'ESTILO_MARCA', 'EXCEL_DEFAULT', 'ExcelAbierto', 'HOJA_ESTUDIANTES', 'HOJA_SUGERIDO', 'HOJA_UFEC', 'MARCAS_BLOQUEAN', 'MARCAS_CONDICION', 'MARCAS_NO_FRANCO', 'MARCAS_OCUPAN', 'RUTA_AJUSTES', 'RUTA_TRAZA', 'SinRol', 'THEME_RGB', '_CONFIG', '_MTIME_CONOCIDO', '_aplicar_color_sig', '_color_sig', '_color_sig_str', '_excel_modificado_afuera', '_fila_encabezado_rol', '_mtime_actual', '_parece_rol', '_promos_desde_promociones', '_respaldos_disponibles', '_rgb6', '_trazar', 'api_respaldo_restaurar', 'api_respaldos', 'aplicar_marca', 'backup', 'calcular_candidatos_reemplazo', 'calcular_carga', 'calcular_estadisticas', 'cargar_ajustes_manuales', 'cargar_datos_sabana_por_run', 'cargar_promo_por_run', 'cargar_wb', 'clasificar_promo', 'color_marca', 'columnas_rol', 'condicionales', 'detectar_hoja_base', 'escribir_json', 'fecha_desde_celda', 'fecha_iso', 'guardar_ajustes_manuales', 'guardar_wb', 'leer_estudiantes', 'leer_fechas', 'leer_json', 'leer_marcas', 'leer_personas', 'leer_ufec', 'liberar_ajustes_manuales', 'marca_celda', 'mtime_escritura', 'normalizar', 'normalizar_marca', 'normalizar_marca_visual', 'normalizar_run', 'parse_fecha', 'persona_id', 'promos_por_run_rol', 'promos_rol', 'rango_fechas', 'reaplicar_ajustes_manuales', 'registrar_ajuste_manual', 'ruta_excel', 'semana_batuco', 'semanas_batuco', 'set_excel_path', 'verificar_excel_cerrado', 'viernes_semana']
