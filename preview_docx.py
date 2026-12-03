#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
preview_docx.py — Vista previa fiel de un .docx en el navegador
================================================================

Convierte el .docx generado por la app (Orden del Día) en una página HTML
que reproduce el formato oficial: membrete, tablas con bordes y anchos
exactos, sangría colgante, tipografía Times New Roman y márgenes reales.

No requiere Word ni ningún permiso: todo se lee directamente del .docx.
"""
from __future__ import annotations

import html
import re

import docx
from docx.table import _Cell
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.shared import Twips

# Atajo: pasar twips a px (1 px = 15 twips a 96 dpi)
PX_PER_TWIP = 1 / 15
TW_XSL = 1 / 1440


def _px(twips) -> float:
    return round(float(twips) / 15, 2)


_ALINEACION = {
    WD_ALIGN_PARAGRAPH.LEFT: "left",
    WD_ALIGN_PARAGRAPH.CENTER: "center",
    WD_ALIGN_PARAGRAPH.RIGHT: "right",
    WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
}


def _tbl_widths(tbl) -> list:
    grid = tbl._tbl.tblGrid
    cols = []
    for gc in grid.findall(f"{{{docx.oxml.ns.nsmap['w']}}}gridCol"):
        w = gc.get(f"{{{docx.oxml.ns.nsmap['w']}}}w")
        cols.append(int(w) if w else 0)
    return cols


def _tbl_props(tabla) -> dict:
    tbl_pr = tabla._tbl.tblPr
    out = {"total": None, "indent": None, "borders": []}
    if tbl_pr is None:
        return out
    ns = docx.oxml.ns.nsmap["w"]
    w = f"{{{ns}}}"
    tew = tbl_pr.find(f"{w}tblW")
    if tew is not None:
        out["total"] = int(tew.get(f"{w}w"))
    tind = tbl_pr.find(f"{w}tblInd")
    if tind is not None:
        out["indent"] = int(tind.get(f"{w}w"))
    borders = tbl_pr.find(f"{w}tblBorders")
    if borders is not None:
        for nb in borders.iterchildren():
            val = nb.get(f"{w}val")
            sz = nb.get(f"{w}sz") or "4"
            if val in ("single", "thick"):
                out["borders"].append((nb.tag.split("}")[-1], float(sz) / 8))
    return out


def _texto_run(run) -> str:
    if run.text is None:
        return ""
    t = html.escape(run.text)
    t = t.replace("\t", "&nbsp;" * 4)
    t = t.replace("\n", "<br/>")
    if run.bold:
        t = f"<strong>{t}</strong>"
    if run.italic:
        t = f"<em>{t}</em>"
    if run.underline:
        t = f"<u>{t}</u>"
    # Tipografía por run
    rpr = run._r.rPr
    fam = None
    size = None
    if rpr is not None:
        rfonts = rpr.rFonts
        if rfonts is not None:
            fam = rfonts.get(f"{{{docx.oxml.ns.nsmap['w']}}}ascii") or \
                  rfonts.get(f"{{{docx.oxml.ns.nsmap['w']}}}hAnsi")
        sz = rpr.sz
        if sz is not None:
            size = int(sz.get(f"{{{docx.oxml.ns.nsmap['w']}}}val")) / 2
    estilos = []
    if fam:
        estilos.append(f"font-family:'{fam}',Times,serif")
    if size:
        estilos.append(f"font-size:{size}pt")
    if estilos:
        return f'<span style="{";".join(estilos)}">{t}</span>'
    return t


def _parrafo_html(p, indent_twips=426) -> str:
    alineacion = _ALINEACION.get(p.alignment, "left")
    tam = None
    if p.style is not None and getattr(p.style, "font", None) is not None:
        if p.style.font.size:
            tam = int(p.style.font.size.pt)
    tam_css = f"font-size:{tam}pt;" if tam else ""
    texto = "".join(_texto_run(r) for r in p.runs)
    if not texto.strip():
        return f'<p style="text-align:{alineacion};{tam_css}margin:0 0 6px;min-height:1em">&nbsp;</p>'
    hang = _px(indent_twips)
    extra = "" if alineacion != "left" else \
        f"padding-left:{hang}px;text-indent:{-hang}px;"
    return (
        f'<p style="text-align:{alineacion};{tam_css}margin:0 0 6px;{extra}">'
        f"{texto}</p>"
    )


def _tc_html(tc, tabla) -> str:
    c = _Cell(tc, tabla)
    texto = "".join(_parrafo_html(p) for p in c.paragraphs) or "&nbsp;"
    tc_pr = tc.tcPr
    estilo = ""
    if tc_pr is not None:
        ns = docx.oxml.ns.nsmap["w"]
        shd = tc_pr.find(f"{{{ns}}}shd")
        if shd is not None:
            fill = shd.get(f"{{{ns}}}fill")
            if fill and fill.lower() not in ("auto", "ffffff", "000000"):
                estilo = f"background:#{fill};"
    return estilo, texto


def _tabla_html(tabla) -> str:
    cols = _tbl_widths(tabla)
    props = _tbl_props(tabla)
    ns = docx.oxml.ns.nsmap["w"]
    w = f"{{{ns}}}"
    total = props["total"] or sum(cols) or 8930
    ind = props["indent"] or 0
    pct_ind = round(100 * ind / max(total, 1), 2)
    margenes = f"margin-left:{pct_ind}%;"

    filas = list(tabla._tbl.findall(f"{w}tr"))

    # Pasada 1: mapa de celdas y combinaciones verticales (vMerge)
    cell_info = {}   # (row_i, col_i) -> (colspan, vm_state)
    for i, tr in enumerate(filas):
        col = 0
        for tc in tr.findall(f"{w}tc"):
            tc_pr = tc.tcPr
            span = 1
            vm = None
            if tc_pr is not None:
                g = tc_pr.find(f"{w}gridSpan")
                if g is not None:
                    span = int(g.get(f"{w}val"))
                v = tc_pr.find(f"{w}vMerge")
                if v is not None:
                    val = v.get(f"{w}val")
                    if val in (None, "continue"):
                        vm = "continue"
                    else:
                        vm = "restart"
            cell_info[(i, col)] = (span, vm)
            col += span

    groups = {}  # celda restart -> rowspan
    for (i, col), (span, vm) in cell_info.items():
        if vm != "restart":
            continue
        rowspan = 1
        j = i + 1
        while (j, col) in cell_info and cell_info[(j, col)][1] == "continue":
            rowspan += 1
            j += 1
        groups[(i, col)] = rowspan
    omitir = {(i, col) for (i, col), (span, vm) in cell_info.items() if vm == "continue"}

    # Pasada 2: emitir filas y celdas con atributos rowspan/colspan
    filas_html = []
    for i, tr in enumerate(filas):
        col = 0
        tds = []
        for tc in tr.findall(f"{w}tc"):
            span, vm = cell_info.get((i, col), (1, None))
            if (i, col) in omitir:
                col += span
                continue
            estilo, texto = _tc_html(tc, tabla)
            rowspan = groups.get((i, col), 1)
            attrs = []
            if rowspan and rowspan > 1:
                attrs.append(f' rowspan="{rowspan}"')
            if span and span > 1:
                attrs.append(f' colspan="{span}"')
            if estilo:
                attrs.append(f' style="{estilo}"')
            tds.append(f"<td{''.join(attrs)}>{texto}</td>")
            col += span
        filas_html.append("<tr>" + "".join(tds) + "</tr>")

    cols_html = ""
    for c in cols:
        if c > 0:
            cols_html += f'<col style="width:{round(100 * c / max(sum(cols), 1), 2)}%">'

    return (
        f'<table class="doc-tabla" style="width:calc(100% - {pct_ind}%);{margenes}border-collapse:collapse;">'
        f"<colgroup>{cols_html}</colgroup>"
        + "".join(filas_html)
        + "</table>"
    )


def _letterhead_html(spage) -> str:
    """Membrete de la primera página (EJÉRCITO DE CHILE …)."""
    partes = []
    for t in spage.tables:
        filas = []
        for fila in t.rows:
            celdas = []
            for celda in fila.cells:
                texto = "".join(_parrafo_html(p) for p in celda.paragraphs)
                celdas.append(f"<td>{texto}</td>")
            filas.append("<tr>" + "".join(celdas) + "</tr>")
        colgroup = "".join(
            f'<col style="width:{_px(c)}px">'
            for c in _tbl_widths(t)
        )
        partes.append(
            '<table class="doc-membrete">'
            f"<colgroup>{colgroup}</colgroup>"
            + "".join(filas)
            + "</table>"
        )
    return "\n".join(partes)


def render_docx_html(path: str) -> str:
    doc = docx.Document(path)

    # Membretes
    lw_header = None
    even_header = None
    for section in doc.sections:
        if section.first_page_header and not section.first_page_header.is_linked_to_previous:
            lw_header = section.first_page_header
        if section.even_page_header and not section.even_page_header.is_linked_to_previous:
            even_header = section.even_page_header
        break

    partes = []
    if lw_header:
        partes.append(_letterhead_html(lw_header))

    body = doc.element.body
    from docx.text.paragraph import Paragraph
    for child in body.iterchildren():
        tag = child.tag.split("}")[-1]
        if tag == "p":
            partes.append(_parrafo_html(Paragraph(child, doc)))
        elif tag == "tbl":
            from docx.table import Table
            partes.append(_tabla_html(Table(child, doc)))

    cuerpo = "\n".join(partes)
    return f"""<!DOCTYPE html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<style>
  * {{ box-sizing: border-box; }}
  html {{ overflow-x: auto; }}
  body {{
    margin: 0; padding: 10px; background: #9aa5b1;
    font-family: "Times New Roman", Times, serif; color: #111;
  }}
  .doc-hoja {{
    background: #fff; width: 100%; margin: 0 auto;
    padding: 20px 20px 16px;
    box-shadow: 0 2px 14px rgba(0,0,0,.35);
    font-size: 12pt; line-height: 1.15; position: relative;
  }}
  p {{ margin: 0 0 6px; }}
  .doc-membrete {{
    border: none; border-collapse: collapse; width: 100%;
    margin: 0 0 14px 0; font-size: 12pt;
  }}
  .doc-membrete td {{ vertical-align: middle; }}
  table.doc-tabla {{
    border-collapse: collapse; font-size: 10pt; margin: 4px 0 10px;
  }}
  table.doc-tabla td {{
    border: 0.75pt solid #000; padding: 2px 4px; vertical-align: middle;
  }}
  table.doc-tabla td p {{ margin: 0; font-size: inherit; }}
  .doc-hoja strong {{ font-weight: bold; }}
  .doc-hoja u {{ text-underline-position: under; }}
  .nota-vista {{
    background:#fff4cc; color:#664d03; border:1px solid #e6c15a; border-radius:8px;
    padding:10px 14px; font-size:12px; font-family: -apple-system, Segoe UI, Roboto, sans-serif;
    max-width: 850px; margin: 0 auto 16px;
  }}
</style>
</head>
<body>
  <div class="nota-vista">Vista previa — la generación real usa la misma plantilla oficial. <b>Esta vista NO escribe nada en el disco.</b></div>
  <main class="doc-hoja">
{cuerpo}
  </main>
</body>
</html>"""
