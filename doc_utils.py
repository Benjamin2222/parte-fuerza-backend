# -*- coding: utf-8 -*-
"""Utilidades para los generadores de documentos.

Regla: si ya existe un documento del mismo día/reporte, se conserva
como revisión (- REV n) y el nuevo contenido se escribe sobre el
nombre actual. Nada se borra: el antiguo queda archivado como REV 2,
REV 3, etc.
"""
import os
import shutil


def nombre_versionado(carpeta, nombre_base):
    """Archiva la versión existente y devuelve el nombre destino.

    - Si no existe, devuelve el nombre base sin cambios.
    - Si existe, lo renombra a '<base> - REV n<ext>' (n = 2, 3, ...),
      y devuelve el nombre base para que se escriba la versión nueva.
    """
    os.makedirs(carpeta, exist_ok=True)
    base, ext = os.path.splitext(nombre_base)
    destino = os.path.join(carpeta, nombre_base)
    if not os.path.exists(destino):
        return destino, 1
    n = 2
    while True:
        respaldo = os.path.join(carpeta, f'{base} - REV {n}{ext}')
        if not os.path.exists(respaldo):
            shutil.move(destino, respaldo)
            return destino, n
        n += 1

