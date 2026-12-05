#!/usr/bin/env python3
"""qdq_deck — genera presentaciones .pptx con el formato corporativo de qdq.

Uso (CLI):
    python3 qdq_deck.py spec.json salida.pptx

Uso (Python):
    from qdq_deck import Deck
    d = Deck(meta={"agenda": ["Overview", "Financials"]})
    d.add({"layout": "cover", "title": "Business Review", "date": "21.10.2026"})
    d.save("salida.pptx")

Todo el contenido (texto, tablas, gráficos) es nativo y editable en PowerPoint.
La especificación completa de cada layout está en references/layouts.md.
"""
from __future__ import annotations

import datetime
import json
import math
import re
import sys
from pathlib import Path

from PIL import Image, ImageFont
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION, XL_MARKER_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn
from pptx.util import Inches, Pt

# --------------------------------------------------------------------------- #
#  Marca                                                                       #
# --------------------------------------------------------------------------- #
ROOT = Path(__file__).resolve().parent.parent
ASSETS = ROOT / "assets"
FONT = "DM Sans"

DARK = "03181E"          # fondo oscuro / títulos
LIME = "C1FC6E"          # color de marca
OFFWHITE = "F8FAF5"      # fondo claro
PURPLE = "CEA3FF"        # subtítulos (mensaje clave)
PURPLE_ACTIVE = "B879FF" # sección activa en el índice
PURPLE_TABLE = "CC99FF"
LAVENDER = "CCCCFF"
NAVY = "1B2A6B"
MAGENTA = "D6007B"
BROWN = "9A5A00"
TEAL = "00796B"
BODY = "0B2528"
GREY = "9AA3A5"          # pie de página
GREY_TEXT = "546266"
LIME_TINT = "E9F5D6"
LIME_TINT_LIGHT = "F4FDE5"
LIME_DARK = "7BC043"
LINE_LIGHT = "E3E8E6"
GREEN = "3E7907"
RED = "B23F1B"
RESULT_LIME = "CCFF66"
RED_TINT = "E6B8B7"
GREEN_TINT = "D8E4BC"
BRIDGE_TOTAL, BRIDGE_DOWN, BRIDGE_UP = "CC99FF", "FF7C80", "99FF66"
COLUMN_COLORS = [NAVY, MAGENTA, BROWN, TEAL]
CHART_COLORS = [NAVY, LIME_DARK, PURPLE_ACTIVE, MAGENTA, BROWN, DARK]

SLIDE_W, SLIDE_H = 13.333, 7.5
MX = 0.5                      # margen izquierdo
CONTENT_R = 12.83             # borde derecho del contenido
DEFAULT_FOOTER_LEFT = f"© qdq, {datetime.date.today().year}. Todos los derechos reservados."  # año en curso
DEFAULT_FOOTER_CENTER = "Tus clientes, cada vez más cerca."

LAYOUTS = ["cover", "index", "section", "columns", "media_text",
           "media_callouts", "kpi_cards", "pills_columns"]


def rgb(h: str) -> RGBColor:
    return RGBColor.from_string(h.lstrip("#").upper())


# --------------------------------------------------------------------------- #
#  Medición de texto con la fuente real (para auto-ajustar tamaños)            #
# --------------------------------------------------------------------------- #
_FONT_CACHE: dict = {}
LINE_H = 1.302  # alto de línea natural de DM Sans (ascent+descent)


def _ft(bold: bool, italic: bool = False):
    name = {(0, 0): "Regular", (1, 0): "Bold", (0, 1): "Italic", (1, 1): "BoldItalic"}[(int(bold), int(italic))]
    if name not in _FONT_CACHE:
        _FONT_CACHE[name] = ImageFont.truetype(str(ASSETS / "fonts" / f"DMSans-{name}.ttf"), 200)
    return _FONT_CACHE[name]


def text_w_pt(text: str, size: float, bold=False, italic=False) -> float:
    return _ft(bold, italic).getlength(text) * size / 200.0


_TOKEN = re.compile(r"(\*\*.+?\*\*|(?<![*\w])\*(?!\*)[^*]+?\*(?![*\w]))")


def parse_rich(s: str):
    """'**negrita** y *cursiva*' -> [(texto, {'bold':True}), ...]. \\* escapa."""
    s = str(s).replace("\\*", "\x01")
    out = []
    for chunk in _TOKEN.split(s):
        if not chunk:
            continue
        if chunk.startswith("**") and chunk.endswith("**") and len(chunk) > 4:
            out.append((chunk[2:-2], {"bold": True}))
        elif chunk.startswith("*") and chunk.endswith("*") and len(chunk) > 2:
            out.append((chunk[1:-1], {"italic": True}))
        else:
            out.append((chunk, {}))
    return [(t.replace("\x01", "*"), f) for t, f in out]


def norm_paras(items, bullet=False):
    """Normaliza str | dict | list -> lista de dicts de párrafo."""
    if items is None:
        return []
    if isinstance(items, (str, dict)):
        items = [items]
    out = []
    for it in items:
        d = {"text": it} if isinstance(it, str) else dict(it)
        d.setdefault("bullet", bullet)
        d.setdefault("level", 0)
        out.append(d)
    return out


def _indent_in(p, size):
    if not p.get("bullet"):
        return 0.0
    return (0.26 if p["level"] == 0 else 0.55) * max(size, 10) / 14.0


def measure(paras, width_in, size, line_spacing=1.0, gap_pt=None):
    """Alto (pulgadas) que ocupa la lista de párrafos con ese ancho y tamaño."""
    total_pt = 0.0
    for p in paras:
        sz = p.get("size", size)
        gap = p.get("space_after", gap_pt if gap_pt is not None else sz * 0.45)
        avail = max(1.0, (width_in - _indent_in(p, sz)) * 72)
        lines = 0
        for piece in str(p["text"]).split("\n"):
            toks = []
            for txt, f in parse_rich(piece):
                bold = p.get("bold", False) or f.get("bold", False)
                for m in re.finditer(r"\S+\s*", txt):
                    toks.append((m.group(0), bold, f.get("italic", False)))
            n, cur = 1, 0.0
            for tok, bold, ital in toks:
                w_full = text_w_pt(tok, sz, bold, ital)
                w_word = text_w_pt(tok.rstrip(), sz, bold, ital)
                if cur > 0 and cur + w_word > avail:
                    n += 1
                    cur = w_full
                else:
                    cur += w_full
            lines += n
        total_pt += lines * sz * LINE_H * line_spacing + gap
    return total_pt / 72.0


# --------------------------------------------------------------------------- #
#  Primitivas de dibujo                                                        #
# --------------------------------------------------------------------------- #
def _strip_style(shape):
    st = shape._element.find(qn("p:style"))
    if st is not None:
        shape._element.remove(st)


def _fill_line(shape, fill=None, line=None, line_w=1.0):
    if fill:
        shape.fill.solid()
        shape.fill.fore_color.rgb = rgb(fill)
    else:
        shape.fill.background()
    if line:
        shape.line.color.rgb = rgb(line)
        shape.line.width = Pt(line_w)
    else:
        shape.line.fill.background()


def add_rect(slide, x, y, w, h, fill=None, line=None, line_w=1.0, radius=0.0):
    kind = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    if radius:
        sh.adjustments[0] = min(0.5, radius / max(0.01, min(w, h)))
    _strip_style(sh)
    _fill_line(sh, fill, line, line_w)
    return sh


def add_oval(slide, x, y, w, h, fill=None, line=None, line_w=1.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    _strip_style(sh)
    _fill_line(sh, fill, line, line_w)
    return sh


def add_poly(slide, pts, radii, fill=None, line=None, line_w=1.0):
    """Polígono cerrado con esquinas redondeadas (convexas o cóncavas)."""
    xs, ys = [p[0] for p in pts], [p[1] for p in pts]
    x0, y0, x1, y1 = min(xs), min(ys), max(xs), max(ys)
    sh = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x0), Inches(y0),
                                Inches(x1 - x0), Inches(y1 - y0))
    _strip_style(sh)
    E = lambda v: int(round(v * 914400))
    n = len(pts)
    rel = lambda P: (E(P[0] - x0), E(P[1] - y0))
    verts = []
    for i in range(n):
        p0, p1, p2 = pts[i - 1], pts[i], pts[(i + 1) % n]
        r = radii[i] if isinstance(radii, (list, tuple)) else radii
        d1 = (p1[0] - p0[0], p1[1] - p0[1]); l1 = math.hypot(*d1); d1 = (d1[0] / l1, d1[1] / l1)
        d2 = (p2[0] - p1[0], p2[1] - p1[1]); l2 = math.hypot(*d2); d2 = (d2[0] / l2, d2[1] / l2)
        A = (p1[0] - d1[0] * r, p1[1] - d1[1] * r)   # inicio del arco
        B = (p1[0] + d2[0] * r, p1[1] + d2[1] * r)   # fin del arco
        cw = (d1[0] * d2[1] - d1[1] * d2[0]) > 0     # giro horario (pantalla, y hacia abajo)
        nrm = (-d1[1], d1[0]) if cw else (d1[1], -d1[0])
        C = (A[0] + nrm[0] * r, A[1] + nrm[1] * r)
        st = math.degrees(math.atan2(A[1] - C[1], A[0] - C[0])) % 360
        verts.append((rel(A), rel(B), r, int(st * 60000), int((90 if cw else -90) * 60000)))
    body = f'<a:moveTo><a:pt x="{verts[0][1][0]}" y="{verts[0][1][1]}"/></a:moveTo>'
    for A_, B_, r, st, sw in verts[1:] + verts[:1]:
        body += f'<a:lnTo><a:pt x="{A_[0]}" y="{A_[1]}"/></a:lnTo>'
        body += f'<a:arcTo wR="{E(r)}" hR="{E(r)}" stAng="{st}" swAng="{sw}"/>'
    W, H = E(x1 - x0), E(y1 - y0)
    xml = (f'<a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
           f'<a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
           f'<a:pathLst><a:path w="{W}" h="{H}">{body}<a:close/></a:path></a:pathLst></a:custGeom>')
    spPr = sh._element.spPr
    prst = spPr.find(qn("a:prstGeom"))
    idx = list(spPr).index(prst)
    spPr.remove(prst)
    spPr.insert(idx, parse_xml(xml))
    _fill_line(sh, fill, line, line_w)
    return sh


def add_picture_fit(slide, path, x, y, w, h, halign="center", valign="top"):
    with Image.open(path) as im:
        iw, ih = im.size
    sc = min(w / iw, h / ih)
    pw, ph = iw * sc, ih * sc
    px = x + {"left": 0, "center": (w - pw) / 2, "right": w - pw}[halign]
    py = y + {"top": 0, "middle": (h - ph) / 2, "bottom": h - ph}[valign]
    return slide.shapes.add_picture(str(path), Inches(px), Inches(py), Inches(pw), Inches(ph))


def add_logo(slide, variant="dark", x=12.41, y=0.27, w=0.55):
    f = ASSETS / f"logo-{variant}.png"
    with Image.open(f) as im:
        ratio = im.height / im.width
    slide.shapes.add_picture(str(f), Inches(x), Inches(y), Inches(w), Inches(w * ratio))


# --------------------------------------------------------------------------- #
#  Texto                                                                       #
# --------------------------------------------------------------------------- #
def _fill_paragraph(p, spec, size, color, bold, align, line_spacing, gap_pt, font=FONT):
    sz = spec.get("size", size)
    p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[
        spec.get("align", align)]
    p.line_spacing = spec.get("line_spacing", line_spacing)
    p.space_after = Pt(spec.get("space_after", gap_pt if gap_pt is not None else sz * 0.45))
    p.space_before = Pt(0)
    pPr = p._p.get_or_add_pPr()
    if spec.get("bullet"):
        ind = _indent_in(spec, sz)
        step = 0.26 * max(sz, 10) / 14.0
        pPr.set("marL", str(int(ind * 914400)))
        pPr.set("indent", str(-int(step * 914400)))
        ch = "•" if spec["level"] == 0 else "–"
        pPr.append(parse_xml('<a:buFont xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="Arial"/>'))
        pPr.append(parse_xml(f'<a:buChar xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" char="{ch}"/>'))
    else:
        pPr.append(parse_xml('<a:buNone xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'))
    for k, piece in enumerate(str(spec["text"]).split("\n")):
        if k:
            p.add_line_break()
        for txt, f in parse_rich(piece):
            r = p.add_run()
            r.text = txt
            r.font.name = font
            r.font.size = Pt(sz)
            r.font.bold = bool(spec.get("bold", bold) or f.get("bold"))
            r.font.italic = bool(spec.get("italic", False) or f.get("italic"))
            r.font.color.rgb = rgb(spec.get("color", color))


def add_text(slide, x, y, w, h, paras, size=14, color=BODY, bold=False, align="left",
             anchor="top", line_spacing=1.0, gap_pt=None, min_size=None, deck=None,
             where="", bullet=False, fit=True, inset=0.0):
    """Caja de texto con auto-ajuste (reduce el cuerpo hasta caber; avisa si no cabe)."""
    paras = norm_paras(paras, bullet=bullet)
    if not paras:
        return None
    sz = size
    floor = min_size if min_size is not None else max(10, size * 0.6)
    if fit:
        while sz > floor and measure(paras, w - 2 * inset, sz, line_spacing, gap_pt) > h - 2 * inset:
            sz -= 0.5
        if measure(paras, w - 2 * inset, sz, line_spacing, gap_pt) > h - 2 * inset + 0.02 and deck:
            deck.warn(f"{where}: el texto no cabe ni a {sz:g} pt — acorta o divide la diapositiva")
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(inset)
    tf.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE, "bottom": MSO_ANCHOR.BOTTOM}[anchor]
    for i, spec in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        _fill_paragraph(p, spec, sz, color, bold, align, line_spacing, gap_pt)
    tb._qdq_size = sz
    return tb


def fit_size(paras, w, h, size, floor, line_spacing=1.0, gap_pt=None):
    paras = norm_paras(paras)
    sz = size
    while sz > floor and measure(paras, w, sz, line_spacing, gap_pt) > h:
        sz -= 0.5
    return sz


# --------------------------------------------------------------------------- #
#  Tablas nativas                                                              #
# --------------------------------------------------------------------------- #
_NUM = re.compile(r"^[\(\-−–+]?\s*[€$]?\s*\d[\d.,\s]*[%kKmM€]?\)?$")


def _is_numeric(s: str) -> bool:
    s = str(s).strip()
    return s in ("-", "–", "—", "") or bool(_NUM.match(s))


def _sign(s: str) -> int:
    s = str(s).strip()
    if not s or s in ("-", "–", "—") or re.fullmatch(r"[\(\-−–+]?0([.,]0+)?%?\)?", s):
        return 0
    return -1 if s[0] in "-−–(" else 1


TABLE_STYLES = {
    "finance": dict(header_fill=PURPLE_TABLE, header_color="000000", header_bold=True,
                    first_col_fill=None, line=None, size=12, pad=0.035,
                    total_line="000000", max_row=0.32),
    "report": dict(header_fill="DCE6F2", header_color="1F3864", header_bold=True,
                   first_col_fill=None, line="D9D9D9", size=12, pad=0.05,
                   title_fill="1A1A1A", title_color="FFFFFF", section_fill="DCE6F2",
                   total_line="1A1A1A", max_row=0.36),
    "lime": dict(header_fill=LIME, header_color=DARK, header_bold=True,
                 first_col_fill="E8F5D7", line="000000", size=14, pad=0.08,
                 total_line="000000", max_row=0.62),
    "plain": dict(header_fill=None, header_color=DARK, header_bold=True,
                  first_col_fill=None, line="BFC5C3", size=13, pad=0.05, total_line=DARK, max_row=0.42),
}


def _cell_border(cell, sides):
    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        for e in tcPr.findall(qn(tag)):
            tcPr.remove(e)
    ns = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
    for i, tag in enumerate(("lnL", "lnR", "lnT", "lnB")):
        spec = sides.get(tag)
        if spec:
            col, wpt = spec
            xml = (f'<a:{tag} {ns} w="{int(wpt * 12700)}" cap="flat" cmpd="sng" algn="ctr">'
                   f'<a:solidFill><a:srgbClr val="{col}"/></a:solidFill><a:prstDash val="solid"/></a:{tag}>')
        else:
            xml = f'<a:{tag} {ns} w="0"><a:noFill/></a:{tag}>'
        tcPr.insert(i, parse_xml(xml))


def _set_cell(cell, text, size, color, bold=False, italic=False, align="left", fill=None,
              pad=0.04, anchor="middle"):
    cell.margin_left = cell.margin_right = Inches(0.06)
    cell.margin_top = cell.margin_bottom = Inches(pad)
    cell.vertical_anchor = {"top": MSO_ANCHOR.TOP, "middle": MSO_ANCHOR.MIDDLE}[anchor]
    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[align]
    r = p.add_run()
    r.text = str(text)
    r.font.name, r.font.size = FONT, Pt(size)
    r.font.bold, r.font.italic = bold, italic
    r.font.color.rgb = rgb(color)
    if fill:
        cell.fill.solid()
        cell.fill.fore_color.rgb = rgb(fill)
    else:
        cell.fill.background()


def draw_table(slide, spec, x, y, w, h, deck, where):
    st = dict(TABLE_STYLES[spec.get("style", "finance")])
    cols = spec["columns"]
    rows = spec["rows"]
    ncols = len(cols)
    cols = [c if isinstance(c, dict) else {"header": c} for c in cols]
    has_title = bool(spec.get("title"))
    groups = spec.get("groups")
    n_head = 1 + (1 if groups else 0) + (1 if has_title else 0)
    nrows = n_head + len(rows)
    size = float(spec.get("font_size", st["size"]))
    pad = st["pad"]
    max_row = float(spec.get("row_height", st.get("max_row", 0.4)))

    # alineación por columna: numérica (derecha) si la mayoría de celdas lo son
    for j, c in enumerate(cols):
        if "align" not in c:
            vals = [str((r[j] if j < len(r) else "")["text"] if isinstance(r[j] if j < len(r) else "", dict)
                        else (r[j] if j < len(r) else "")) for r in rows]
            vals = [v for v in vals if v.strip()]
            c["align"] = "right" if (j > 0 and vals and sum(_is_numeric(v) for v in vals) / len(vals) > 0.6) else "left"

    weights = [float(c.get("width", 2.4 if i == 0 else 1.0)) for i, c in enumerate(cols)]
    col_w = [w * wt / sum(weights) for wt in weights]
    skip_rows = set(spec.get("section_rows", []))

    def fits_width(sz):
        for j, c in enumerate(cols):
            texts = [(str(c.get("header", "")), True)]
            for i, r in enumerate(rows):
                if i in skip_rows or j >= len(r):
                    continue
                cell = r[j]
                texts.append((str(cell["text"] if isinstance(cell, dict) else cell), i in set(spec.get("bold_rows", []))))
            if any(text_w_pt(t, sz, b) / 72 + 0.14 > col_w[j] for t, b in texts if t):
                return False
        return True

    def natural_h(sz):
        return max(sz * LINE_H / 72 + 2 * pad, 0.2) * nrows

    while size > 8 and (natural_h(size) > h or not fits_width(size)):
        size -= 0.5
    if natural_h(size) > h + 0.02:
        deck.warn(f"{where}: la tabla no cabe en el espacio ({nrows} filas) — divídela en dos diapositivas")
    rh = max(size * LINE_H / 72 + 2 * pad, min(h / nrows, max_row))
    th = rh * nrows

    gf = slide.shapes.add_table(nrows, ncols, Inches(x), Inches(y), Inches(w), Inches(th))
    tbl = gf.table
    tblPr = tbl._tbl.tblPr
    for a in ("firstRow", "bandRow", "firstCol", "lastRow", "lastCol", "bandCol"):
        tblPr.set(a, "0")
    sid = tblPr.find(qn("a:tableStyleId"))
    if sid is None:
        sid = parse_xml('<a:tableStyleId xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>')
        tblPr.append(sid)
    sid.text = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"  # sin estilo, sin rejilla

    for i, cw_ in enumerate(col_w):
        tbl.columns[i].width = Inches(cw_)
    for r in tbl.rows:
        r.height = Inches(rh)

    hl = set(spec.get("highlight_cols", []))
    var_cols = set(spec.get("variance_cols", []))
    invert = spec.get("variance_invert", False)
    bold_rows = set(spec.get("bold_rows", []))
    section_rows = set(spec.get("section_rows", []))
    line = st["line"]
    r0 = 0

    if has_title:
        c = tbl.cell(0, 0)
        if ncols > 1:
            c.merge(tbl.cell(0, ncols - 1))
        _set_cell(c, spec["title"], size + 1, st.get("title_color", st["header_color"]), bold=True,
                  fill=st.get("title_fill", st["header_fill"]), pad=pad)
        r0 = 1
    if groups:
        ci = 0
        for g in groups:
            span = int(g.get("span", 1))
            c = tbl.cell(r0, ci)
            if span > 1:
                c.merge(tbl.cell(r0, ci + span - 1))
            _set_cell(c, g.get("text", ""), size, st["header_color"], bold=True, align="center",
                      fill=g.get("fill", st["header_fill"] or None), pad=pad)
            ci += span
        r0 += 1
    for j, col in enumerate(cols):
        fill = RESULT_LIME if (j in hl and spec.get("style", "finance") == "finance") else st["header_fill"]
        _set_cell(tbl.cell(r0, j), col.get("header", ""), size, st["header_color"], bold=st["header_bold"],
                  align=col["align"], fill=fill, pad=pad)
    head_end = r0

    for i, row in enumerate(rows):
        ri = n_head + i
        is_section = i in section_rows
        is_bold = i in bold_rows
        if is_section and ncols > 1:
            tbl.cell(ri, 0).merge(tbl.cell(ri, ncols - 1))
        for j in range(ncols):
            raw = row[j] if j < len(row) else ""
            cell_spec = raw if isinstance(raw, dict) else {"text": raw}
            txt = str(cell_spec.get("text", ""))
            col = cols[j]
            al = cell_spec.get("align", col["align"])
            fill = cell_spec.get("fill")
            if fill is None and is_section:
                fill = st.get("section_fill", st["first_col_fill"])
            if fill is None and j == 0:
                fill = st["first_col_fill"]
            if fill is None and j in hl and spec.get("style", "finance") == "finance":
                fill = LIME_TINT_LIGHT
            if fill is None and j in var_cols and txt.strip():
                sg = _sign(txt) * (-1 if invert else 1)
                fill = {1: GREEN_TINT, -1: RED_TINT, 0: None}[sg]
            _set_cell(tbl.cell(ri, j), txt, size, cell_spec.get("color", st["header_color"] if is_section else DARK),
                      bold=cell_spec.get("bold", is_bold or is_section or (j == 0 and spec.get("bold_first_col", False))),
                      italic=cell_spec.get("italic", False), align=al, fill=fill, pad=pad)

    # bordes
    for ri in range(nrows):
        is_body = ri >= n_head
        i = ri - n_head
        for j in range(ncols):
            sides = {}
            if line:
                sides["lnB"] = (line, 0.5)
                if spec.get("style") in ("lime", "plain"):
                    sides["lnT"] = (line, 0.5)
                    sides["lnL"] = (line, 0.5)
                    sides["lnR"] = (line, 0.5)
            if is_body and i in bold_rows and st.get("total_line"):
                sides["lnT"] = (st["total_line"], 1.0)
            if ri == head_end and spec.get("style", "finance") == "finance":
                sides["lnB"] = ("FFFFFF", 0.5)
            _cell_border(tbl.cell(ri, j), sides)
    return gf


# --------------------------------------------------------------------------- #
#  Gráficos nativos                                                            #
# --------------------------------------------------------------------------- #
_KIND = {
    "line": XL_CHART_TYPE.LINE_MARKERS,
    "column": XL_CHART_TYPE.COLUMN_CLUSTERED,
    "bar": XL_CHART_TYPE.BAR_CLUSTERED,
    "stacked": XL_CHART_TYPE.COLUMN_STACKED,
    "doughnut": XL_CHART_TYPE.DOUGHNUT,
}


def draw_chart(slide, spec, x, y, w, h, deck, where):
    kind = spec.get("kind", "column")
    if kind == "bridge":
        return _draw_bridge(slide, spec, x, y, w, h)
    if kind not in _KIND:
        raise ValueError(f"{where}: kind de gráfico desconocido '{kind}' (usa {list(_KIND)+['bridge']})")
    cd = CategoryChartData()
    cd.categories = spec["categories"]
    for s in spec["series"]:
        cd.add_series(s["name"], s["values"])
    gf = slide.shapes.add_chart(_KIND[kind], Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    colors = spec.get("colors", CHART_COLORS)
    ch.font.name, ch.font.size = FONT, Pt(spec.get("font_size", 10))
    ch.font.color.rgb = rgb(GREY_TEXT)
    ch.has_title = bool(spec.get("title"))
    if spec.get("title"):
        ch.chart_title.text_frame.text = spec["title"]
        r = ch.chart_title.text_frame.paragraphs[0].runs[0]
        r.font.name, r.font.size, r.font.bold = FONT, Pt(12), True
        r.font.color.rgb = rgb(DARK)
    multi = len(spec["series"]) > 1 or kind == "doughnut"
    ch.has_legend = spec.get("legend", multi)
    if ch.has_legend:
        ch.legend.position = XL_LEGEND_POSITION.RIGHT if kind == "doughnut" else XL_LEGEND_POSITION.BOTTOM
        ch.legend.include_in_layout = False
        ch.legend.font.size = Pt(10)
    plot = ch.plots[0]
    nf = spec.get("number_format", "#,##0")
    if kind != "doughnut":
        va, ca = ch.value_axis, ch.category_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = rgb(LINE_LIGHT)
        va.format.line.fill.background()
        va.tick_labels.number_format, va.tick_labels.number_format_is_linked = nf, False
        ca.format.line.color.rgb = rgb("BFC5C3")
        if "y_min" in spec:
            va.minimum_scale = spec["y_min"]
        if "y_max" in spec:
            va.maximum_scale = spec["y_max"]
    if kind in ("column", "bar", "stacked"):
        plot.gap_width = spec.get("gap_width", 60)
        if kind == "stacked":
            plot.overlap = 100
    for i, s in enumerate(plot.series):
        col = rgb(colors[i % len(colors)])
        if kind == "line":
            s.smooth = spec.get("smooth", False)
            s.format.line.color.rgb, s.format.line.width = col, Pt(2.25)
            s.marker.style, s.marker.size = XL_MARKER_STYLE.CIRCLE, 6
            s.marker.format.fill.solid(); s.marker.format.fill.fore_color.rgb = col
            s.marker.format.line.color.rgb = col
        elif kind == "doughnut":
            for k in range(len(spec["categories"])):
                pt = s.points[k]
                pt.format.fill.solid(); pt.format.fill.fore_color.rgb = rgb(colors[k % len(colors)])
        else:
            s.format.fill.solid(); s.format.fill.fore_color.rgb = col
    if spec.get("labels", kind == "doughnut"):
        plot.has_data_labels = True
        dl = plot.data_labels
        dl.number_format, dl.number_format_is_linked = nf, False
        dl.font.size = Pt(9)
        dl.font.color.rgb = rgb(DARK)
        if kind == "line":
            dl.position = XL_LABEL_POSITION.ABOVE
        elif kind in ("column", "bar"):
            dl.position = XL_LABEL_POSITION.OUTSIDE_END
    if kind == "doughnut":
        hs = plot._element.find(qn("c:holeSize"))
        if hs is not None:
            hs.set("val", str(spec.get("hole", 60)))
    return gf


def _draw_bridge(slide, spec, x, y, w, h):
    steps = spec["steps"]
    cats, base, total, up, down = [], [], [], [], []
    run = 0.0
    for s in steps:
        cats.append(s["label"])
        v = float(s["value"])
        if s.get("total"):
            base.append(None); total.append(v); up.append(None); down.append(None); run = v
        elif v >= 0:
            base.append(run); total.append(None); up.append(v); down.append(None); run += v
        else:
            run += v
            base.append(run); total.append(None); up.append(None); down.append(-v)
    cd = CategoryChartData()
    cd.categories = cats
    for name, vals in (("base", base), ("total", total), ("up", up), ("down", down)):
        cd.add_series(name, vals)
    gf = slide.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(x), Inches(y), Inches(w), Inches(h), cd)
    ch = gf.chart
    ch.font.name, ch.font.size = FONT, Pt(10)
    ch.font.color.rgb = rgb(GREY_TEXT)
    ch.has_legend = False
    ch.has_title = bool(spec.get("title"))
    if spec.get("title"):
        ch.chart_title.text_frame.text = spec["title"]
        r = ch.chart_title.text_frame.paragraphs[0].runs[0]
        r.font.name, r.font.size, r.font.bold = FONT, Pt(12), True
        r.font.color.rgb = rgb(DARK)
    plot = ch.plots[0]
    plot.gap_width, plot.overlap = 40, 100
    va = ch.value_axis
    va.visible = False
    va.has_major_gridlines = False
    ch.category_axis.format.line.color.rgb = rgb("BFC5C3")
    nf = spec.get("number_format", "#,##0.#")
    for s, (colr, fmt) in zip(plot.series, ((None, nf), (BRIDGE_TOTAL, nf), (BRIDGE_UP, "+" + nf), (BRIDGE_DOWN, "−" + nf))):
        if colr is None:
            s.format.fill.background(); s.format.line.fill.background()
            continue
        s.format.fill.solid(); s.format.fill.fore_color.rgb = rgb(colr)
        s.data_labels.show_value = True
        s.data_labels.number_format, s.data_labels.number_format_is_linked = fmt, False
        s.data_labels.font.size = Pt(10)
        s.data_labels.font.bold = True
        s.data_labels.font.color.rgb = rgb(DARK)
        s.data_labels.position = XL_LABEL_POSITION.CENTER
    return gf


# --------------------------------------------------------------------------- #
#  Deck                                                                        #
# --------------------------------------------------------------------------- #
class Deck:
    def __init__(self, meta=None):
        self.meta = meta or {}
        self.prs = Presentation()
        self.prs.slide_width, self.prs.slide_height = Inches(SLIDE_W), Inches(SLIDE_H)
        self.warnings: list[str] = []
        self._n = 0
        self._patch_theme()
        self._prune_layouts()
        if self.meta.get("title"):
            self.prs.core_properties.title = self.meta["title"]
        self.prs.core_properties.author = self.meta.get("author", "qdq")

    # -- infraestructura ---------------------------------------------------- #
    def warn(self, msg):
        self.warnings.append(msg)

    def _patch_theme(self):
        """Fuente DM Sans y paleta qdq como tema, para que lo que se añada a mano herede marca."""
        for rel in self.prs.slide_master.part.rels.values():
            if rel.reltype.endswith("/theme"):
                part = rel.target_part
                xml = part.blob.decode("utf8")
                xml = re.sub(r'(<a:(?:major|minor)Font>\s*<a:latin typeface=")[^"]*(")', r"\g<1>DM Sans\2", xml)
                pal = dict(dk1=DARK, lt1="FFFFFF", dk2=NAVY, lt2=OFFWHITE, accent1=LIME, accent2=PURPLE_ACTIVE,
                           accent3=NAVY, accent4=MAGENTA, accent5=BROWN, accent6=LIME_DARK, hlink=NAVY, folHlink=PURPLE_ACTIVE)
                for k, v in pal.items():
                    xml = re.sub(rf"(<a:{k}>)(.*?)(</a:{k}>)", rf'\g<1><a:srgbClr val="{v}"/>\g<3>', xml, flags=re.S)
                part._blob = xml.encode("utf8")

    def _prune_layouts(self):
        """Deja solo el layout 'En blanco' (los de la plantilla por defecto son 4:3 y no aplican)."""
        layouts = self.prs.slide_layouts
        for lay in list(layouts):
            if lay.name != "Blank":
                layouts.remove(lay)
        layouts[0].name = "qdq – En blanco"
        bg = self.prs.slide_master.background.fill
        bg.solid()
        bg.fore_color.rgb = rgb(OFFWHITE)

    def _slide(self, bg, notes=None):
        s = self.prs.slides.add_slide(self.prs.slide_layouts[0])
        self._n += 1
        s.background.fill.solid()
        s.background.fill.fore_color.rgb = rgb(bg)
        if notes:
            s.notes_slide.notes_text_frame.text = notes
        return s

    def _chrome(self, s, title, subtitle=None, where=""):
        """Título + subtítulo + logo + pie de página (diapositivas claras)."""
        add_text(s, MX, 0.28, 11.6, 0.8, title, size=40, color=DARK, bold=True, anchor="middle",
                 min_size=26, deck=self, where=where + " título", line_spacing=0.9, gap_pt=0)
        top = 1.3
        if subtitle:
            add_text(s, MX, 1.08, 12.2, 0.5, subtitle, size=20, color=PURPLE, bold=True, anchor="middle",
                     min_size=14, deck=self, where=where + " subtítulo", gap_pt=0)
            top = 1.8
        add_logo(s, "dark")
        fl = self.meta.get("footer_left", DEFAULT_FOOTER_LEFT)
        fc = self.meta.get("footer_center", DEFAULT_FOOTER_CENTER)
        add_text(s, MX, 7.08, 4.6, 0.25, fl, size=10, color=GREY, anchor="middle", fit=False, gap_pt=0)
        add_text(s, 4.4, 7.08, 4.53, 0.25, fc, size=10, color=GREY, anchor="middle", align="center", fit=False, gap_pt=0)
        if self.meta.get("page_numbers", True):
            add_text(s, 11.9, 7.08, 0.93, 0.25, str(self._n), size=10, color=GREY, anchor="middle",
                     align="right", fit=False, gap_pt=0)
        return top

    # -- API ----------------------------------------------------------------- #
    def add(self, spec: dict):
        lay = spec.get("layout")
        if lay not in LAYOUTS:
            raise ValueError(f"layout desconocido '{lay}'. Disponibles: {LAYOUTS}")
        where = f"Diapositiva {self._n + 1} ({lay})"
        getattr(self, "_" + lay)(spec, where)

    def save(self, path):
        self.prs.save(str(path))
        return path

    # -- layouts oscuros ------------------------------------------------------ #
    def _cover(self, sp, where):
        s = self._slide(OFFWHITE, sp.get("notes"))
        add_poly(s, [(0.36, 0.34), (5.21, 0.34), (5.21, 4.20), (9.21, 4.20), (9.21, 7.18), (0.36, 7.18)],
                 [0.15, 0.15, 0.28, 0.2, 0.2, 0.2], fill=DARK)
        add_rect(s, 5.95, 0.40, 6.81, 3.44, fill=LIME, radius=0.70)
        add_rect(s, 9.69, 4.21, 3.28, 2.96, fill=LIME, radius=0.30)
        title = sp["title"]
        add_text(s, 0.88, 1.35, 4.15, 2.9, title, size=48, color=LIME, bold=True, line_spacing=0.9,
                 gap_pt=0, min_size=28, deck=self, where=where + " título")
        if sp.get("subtitle"):
            add_text(s, 0.88, 4.55, 4.15, 1.2, sp["subtitle"], size=18, color=LIME, min_size=12,
                     deck=self, where=where + " subtítulo", gap_pt=0)
        add_logo(s, "lime", x=0.91, y=6.37, w=1.52)
        if sp.get("date"):
            add_text(s, 6.3, 6.55, 2.5, 0.4, sp["date"], size=14, color=LIME, align="right",
                     anchor="middle", fit=False, gap_pt=0)

    def _index(self, sp, where):
        s = self._slide(DARK, sp.get("notes"))
        add_logo(s, "lime", x=12.43, y=0.28, w=0.52)
        add_text(s, 1.1, 1.35, 2.7, 0.8, sp.get("title", "Index"), size=40, color=LIME, bold=True,
                 align="center", anchor="middle", fit=False, gap_pt=0)
        arrows = ASSETS / "arrows-lime.png"
        add_picture_fit(s, arrows, 1.25, 3.32, 2.51, 2.74, "center", "top")
        items = sp.get("items") or self.meta.get("agenda")
        if not items:
            raise ValueError(f"{where}: falta 'items' (o meta.agenda)")
        items = [{"text": i} if isinstance(i, str) else i for i in items]
        active = sp.get("active")
        # líneas: (tipo, texto, índice_principal)
        lines = []
        for n, it in enumerate(items):
            lines.append(("main", it["text"], n))
            for ch in it.get("children", []):
                lines.append(("sub", ch, n))
        H_MAIN, H_SUB = 0.42, 0.355
        total = sum(H_MAIN if k == "main" else H_SUB for k, _, _ in lines)
        avail = 6.75 - 1.85
        sc = min(1.0, avail / total)
        fsz = max(13, 19 * sc)
        y = 1.85
        for kind, text, n in lines:
            h = (H_MAIN if kind == "main" else H_SUB) * sc
            col = PURPLE_ACTIVE if (kind == "main" and n == active) else LIME
            if kind == "main":
                add_text(s, 6.08, y, 0.5, h, f"{n + 1}.", size=fsz, color=col, bold=True, anchor="middle",
                         fit=False, gap_pt=0)
                add_text(s, 6.43, y, 6.3, h, text, size=fsz, color=col, bold=True, anchor="middle",
                         fit=False, gap_pt=0)
            else:
                add_text(s, 6.28, y, 0.3, h, "•", size=fsz, color=LIME, anchor="middle", fit=False, gap_pt=0)
                add_text(s, 6.65, y, 6.1, h, text, size=fsz, color=LIME, anchor="middle", fit=False, gap_pt=0)
            y += h

    def _section(self, sp, where):
        s = self._slide(DARK, sp.get("notes"))
        add_logo(s, "lime", x=12.43, y=0.28, w=0.52)
        add_poly(s, [(0.37, 0.62), (12.96, 0.62), (12.96, 4.69), (9.36, 4.69), (9.36, 7.13), (0.37, 7.13)],
                 [0.22] * 6, fill=None, line=LIME, line_w=1.5)
        add_text(s, 0.78, 5.0, 8.3, 1.85, sp["title"], size=40, color=LIME, bold=True, anchor="bottom",
                 min_size=26, deck=self, where=where + " título", line_spacing=0.95, gap_pt=0)

    # -- layouts claros -------------------------------------------------------- #
    def _columns(self, sp, where):
        s = self._slide(OFFWHITE, sp.get("notes"))
        top = self._chrome(s, sp["title"], sp.get("subtitle"), where)
        cols = sp["columns"]
        n = len(cols)
        if not 2 <= n <= 4:
            raise ValueError(f"{where}: 'columns' admite de 2 a 4 columnas")
        gap = 0.35
        cw = (12.2 - (n - 1) * gap) / n
        head_h = 0.55
        body_top = top + head_h + 0.15
        body_h = 6.95 - body_top
        size = sp.get("size", 18)
        # tamaño común a todas las columnas
        for c in cols:
            size = min(size, fit_size(norm_paras(c.get("bullets"), True), cw, body_h, size, 11))
        for i, c in enumerate(cols):
            x = 0.55 + i * (cw + gap)
            col = c.get("color", COLUMN_COLORS[i % len(COLUMN_COLORS)])
            add_text(s, x, top, cw, head_h, c["heading"], size=26, color=col, bold=True, anchor="middle",
                     min_size=18, deck=self, where=where + " encabezado", gap_pt=0)
            add_text(s, x, body_top, cw, body_h, c.get("bullets", []), size=size, bullet=True, min_size=size,
                     deck=self, where=f"{where} columna {i + 1}")

    def _media(self, s, m, x, y, w, h, where, halign="left"):
        t = m.get("type")
        if t == "image":
            p = Path(m["path"])
            if not p.exists():
                raise FileNotFoundError(f"{where}: no existe la imagen {p}")
            return add_picture_fit(s, p, x, y, w, h, m.get("align", halign), m.get("valign", "top"))
        if t == "table":
            return draw_table(s, m, x, y, w, h, self, where + " tabla")
        if t == "chart":
            return draw_chart(s, m, x, y, w, h, self, where + " gráfico")
        raise ValueError(f"{where}: tipo de media desconocido '{t}' (image | table | chart)")

    def _text_region(self, s, sp, x, y, w, h, where):
        """Viñetas / bloques con encabezado / pastilla destacada, apilados en una región."""
        size = sp.get("size", 14)
        bullets = norm_paras(sp.get("bullets"), True)
        blocks = sp.get("blocks") or []
        hl = sp.get("highlight")
        hl_h = 0.62
        remaining = h - ((hl_h + 0.35) if hl else 0)
        cursor = y
        if blocks:
            paras = []
            for b in blocks:
                if b.get("heading"):
                    paras.append({"text": b["heading"], "bold": True, "size": size, "space_after": 4})
                if b.get("text"):
                    paras.append({"text": b["text"], "size": size, "space_after": size * 1.1})
            tb = add_text(s, x, cursor, w, remaining, paras, size=size, min_size=11, deck=self,
                          where=where + " bloques")
            used = min(measure(paras, w, tb._qdq_size), remaining) + 0.1
            cursor += used
            remaining -= used
        if bullets:
            gap = size * 0.9 if len(bullets) > 1 else 0
            tb = add_text(s, x, cursor, w, remaining, bullets, size=size, min_size=11, gap_pt=gap, deck=self,
                          where=where + " viñetas")
            cursor += min(measure(bullets, w, tb._qdq_size, gap_pt=gap), remaining) + 0.1
        if hl:
            txt = hl if isinstance(hl, str) else hl["text"]
            pw = min(w, text_w_pt(txt, 26, True) / 72 + 0.5)
            hy = cursor + 0.25
            add_rect(s, x, hy, pw, hl_h, fill=LIME_TINT, radius=0.2)
            add_text(s, x + 0.15, hy, pw - 0.3, hl_h, txt, size=26, color=DARK, bold=True,
                     anchor="middle", fit=False, gap_pt=0)

    def _media_text(self, sp, where):
        s = self._slide(OFFWHITE, sp.get("notes"))
        top = self._chrome(s, sp["title"], sp.get("subtitle"), where)
        bottom = 6.95
        pos = sp.get("media_position", "left")
        media = sp.get("media")
        medias = media if isinstance(media, list) else ([media] if media else [])
        has_text = bool(sp.get("bullets") or sp.get("blocks") or sp.get("highlight"))
        note = sp.get("note")
        if note:
            bottom -= 0.4
            add_text(s, MX, 6.62, 12.3, 0.35, note, size=11, color=GREY_TEXT, anchor="middle",
                     bold=False, deck=self, where=where + " nota", gap_pt=0)
        W = CONTENT_R - MX
        gap = 0.3

        def put(ms, x, y, w, h, weights=None):
            if not ms:
                return
            weights = weights or [1] * len(ms)
            tot = sum(weights)
            avail = w - gap * (len(ms) - 1)
            cx = x
            for m, wt in zip(ms, weights):
                mw = avail * wt / tot
                self._media(s, m, cx, y, mw, h, where)
                cx += mw + gap

        weights = sp.get("media_weights")
        if not has_text:
            put(medias, MX, top, W, bottom - top, weights)
        elif pos == "top":
            mh = (bottom - top) * sp.get("media_height", 0.64)
            put(medias, MX, top, W, mh, weights)
            self._text_region(s, sp, MX, top + mh + 0.2, W, bottom - top - mh - 0.2, where)
        else:
            ratio = sp.get("media_ratio", 0.58)
            mw = W * ratio
            tw = W - mw - 0.4
            if pos == "left":
                put(medias, MX, top, mw, bottom - top, weights)
                self._text_region(s, sp, MX + mw + 0.4, top + 0.05, tw, bottom - top - 0.05, where)
            else:
                self._text_region(s, sp, MX, top + 0.05, tw, bottom - top - 0.05, where)
                put(medias, MX + tw + 0.4, top, mw, bottom - top, weights)

    def _media_callouts(self, sp, where):
        s = self._slide(OFFWHITE, sp.get("notes"))
        top = self._chrome(s, sp["title"], sp.get("subtitle"), where)
        callouts = sp["callouts"]
        box_h = sp.get("callout_height", 2.2)
        box_y = 6.95 - box_h
        medias = sp.get("media")
        medias = medias if isinstance(medias, list) else ([medias] if medias else [])
        W, gap = CONTENT_R - MX, 0.3
        weights = sp.get("media_weights") or [1] * len(medias)
        avail = W - gap * (len(medias) - 1)
        cx = MX
        for m, wt in zip(medias, weights):
            mw = avail * wt / sum(weights)
            self._media(s, m, cx, top, mw, box_y - top - 0.15, where)
            cx += mw + gap
        n = len(callouts)
        ws = [float(c.get("weight", 1)) for c in callouts]
        bgap = 0.4
        tot_w = 12.6 - bgap * (n - 1)
        x = 0.35
        size = sp.get("size", 14)
        for c, wt in zip(callouts, ws):
            bw = tot_w * wt / sum(ws)
            add_rect(s, x, box_y, bw, box_h, fill="F2F2F2", line=LIME_DARK, line_w=1.5, radius=0.35)
            add_text(s, x + 0.25, box_y + 0.15, bw - 0.5, 0.45, c["title"], size=20, bold=True, color=DARK,
                     anchor="middle", min_size=14, deck=self, where=where + " título caja", gap_pt=0)
            add_text(s, x + 0.25, box_y + 0.68, bw - 0.5, box_h - 0.8, c.get("bullets", []), size=size, bullet=True,
                     min_size=10, deck=self, where=where + " caja", gap_pt=size * 0.25)
            x += bw + bgap

    def _kpi_cards(self, sp, where):
        s = self._slide(OFFWHITE, sp.get("notes"))
        top = self._chrome(s, sp["title"], sp.get("subtitle"), where)
        cards = sp["cards"]
        summary = sp.get("summary") or []
        foot = sp.get("footnotes") or []
        bullets = sp.get("bullets")
        X0, X1 = 0.0, SLIDE_W
        cy = top - 0.1 if sp.get("subtitle") else top - 0.2
        cards_h = 2.66
        sum_h = 0.85 if summary else 0
        foot_h = 0.36 if foot else 0
        box_h = 0.15 + (0.5 if sp.get("pill") else 0.1) + cards_h + (0.24 + sum_h if summary else 0) + foot_h + 0.08
        add_rect(s, X0, cy, X1 - X0, box_h, fill="FFFFFF", line=LINE_LIGHT, line_w=1.0, radius=0.15)
        y = cy + 0.2
        if sp.get("pill"):
            pw = text_w_pt(sp["pill"], 11, True) / 72 + 0.45
            add_rect(s, 0.25, y, pw, 0.36, fill=DARK, radius=0.18)
            add_text(s, 0.25, y, pw, 0.36, sp["pill"], size=11, color=LIME, bold=True, align="center",
                     anchor="middle", fit=False, gap_pt=0)
            y += 0.5
        else:
            y += 0.15
        n = len(cards)
        inner_x, inner_w = 0.25, SLIDE_W - 0.5
        cw = inner_w / n
        for i, c in enumerate(cards):
            x = inner_x + i * cw
            hlt = c.get("highlight", False)
            if hlt:
                add_rect(s, x + 0.04, y, cw - 0.08, cards_h, fill=LIME_TINT_LIGHT, line=LIME, line_w=1.25, radius=0.15)
            elif i > 0:
                add_rect(s, x, y + 0.1, 0.01, cards_h - 0.2, fill=LINE_LIGHT)
            tx, tw = x + 0.22, cw - 0.4
            add_text(s, tx, y + 0.12, tw, 0.28, str(c["label"]).upper(), size=10, bold=True, color=DARK,
                     anchor="middle", fit=False, gap_pt=0)
            if hlt and c.get("tag"):
                tgw = text_w_pt(c["tag"], 8, True) / 72 + 0.22
                add_rect(s, x + cw - 0.2 - tgw, y + 0.16, tgw, 0.2, fill=DARK, radius=0.1)
                add_text(s, x + cw - 0.2 - tgw, y + 0.16, tgw, 0.2, c["tag"], size=8, bold=True, color=LIME,
                         align="center", anchor="middle", fit=False, gap_pt=0)
            add_rect(s, tx, y + 0.44, 0.35, 0.05, fill=LIME, radius=0.025)
            vsz = fit_size(str(c["value"]), tw, 0.5, 24, 14)
            add_text(s, tx, y + 0.56, tw, 0.5, str(c["value"]), size=vsz, bold=True, color=DARK,
                     anchor="middle", fit=False, gap_pt=0)
            dl = str(c.get("delta", ""))
            if dl in ("", "—", "-"):
                add_text(s, tx, y + 1.08, tw, 0.4, "—", size=18, bold=True, color=GREY, anchor="middle", fit=False, gap_pt=0)
            else:
                colr = GREEN if dl.startswith("+") else RED if dl[0] in "-−" else GREY_TEXT
                add_text(s, tx, y + 1.08, tw, 0.4, dl, size=18, bold=True, color=colr, anchor="middle", fit=False, gap_pt=0)
            if c.get("delta_label"):
                add_text(s, tx, y + 1.46, tw, 0.4, c["delta_label"], size=10, color=GREY_TEXT, deck=self,
                         where=where, gap_pt=0)
            add_rect(s, tx, y + 1.9, tw, 0.01, fill=LINE_LIGHT)
            ry = y + 2.0
            for r in c.get("rows", [])[:2]:
                kind = r.get("kind", "info") if isinstance(r, dict) else "info"
                txt = r["text"] if isinstance(r, dict) else r
                colr = {"up": GREEN, "down": RED}.get(kind, GREY_TEXT)
                sym = {"up": "+", "down": "−"}.get(kind, "•")
                add_oval(s, tx, ry + 0.03, 0.2, 0.2, fill=None, line=colr, line_w=1.0)
                add_text(s, tx, ry + 0.03, 0.2, 0.2, sym, size=9, bold=True, color=colr, align="center",
                         anchor="middle", fit=False, gap_pt=0)
                add_text(s, tx + 0.28, ry, tw - 0.28, 0.26, txt, size=10.5, color=DARK, anchor="middle",
                         min_size=8, deck=self, where=where, gap_pt=0)
                ry += 0.3
        y += cards_h
        if summary:
            y += 0.1
            add_rect(s, 0.25, y, SLIDE_W - 0.5, 0.01, fill=LINE_LIGHT)
            y += 0.1
            m = len(summary)
            sw = (SLIDE_W - 0.5) / m
            for i, k in enumerate(summary):
                x = 0.25 + i * sw
                if i:
                    add_rect(s, x, y + 0.05, 0.01, sum_h - 0.2, fill=LINE_LIGHT)
                add_oval(s, x + 0.2, y + 0.1, 0.6, 0.6, fill=LIME)
                add_text(s, x + 0.2, y + 0.1, 0.6, 0.6, k.get("icon", ""), size=18, bold=True, color=DARK,
                         align="center", anchor="middle", fit=False, gap_pt=0)
                add_text(s, x + 0.95, y + 0.02, sw - 1.1, 0.5, str(k["value"]), size=26, bold=True, color=DARK,
                         anchor="middle", fit=False, gap_pt=0)
                add_text(s, x + 0.95, y + 0.48, sw - 1.1, 0.3, k["label"], size=12, color=GREY_TEXT,
                         anchor="middle", fit=False, gap_pt=0)
            y += sum_h
        if foot:
            fw = (SLIDE_W - 0.5) / len(foot)
            for i, f in enumerate(foot):
                add_text(s, 0.25 + i * fw + 0.05, y + 0.08, fw - 0.1, 0.3, "ⓘ  " + f, size=9, color=GREY_TEXT,
                         anchor="middle", min_size=7, deck=self, where=where + " nota", gap_pt=0)
        if bullets:
            by = cy + box_h + 0.15
            add_text(s, MX, by, 12.3, 6.98 - by, bullets, size=12, bullet=True, min_size=10, deck=self,
                     where=where + " viñetas", gap_pt=3)

    def _pills_columns(self, sp, where):
        s = self._slide(OFFWHITE, sp.get("notes"))
        top = self._chrome(s, sp["title"], sp.get("subtitle"), where)
        cols = sp["columns"]
        n = len(cols)
        weights = [float(c.get("weight", 1)) for c in cols]
        gap = 0.3
        tot = 12.3 - gap * (n - 1)
        x = MX
        size = sp.get("size", 13)
        for c, wt in zip(cols, weights):
            cw = tot * wt / sum(weights)
            if c.get("image"):
                add_picture_fit(s, Path(c["image"]), x, top, cw, 6.95 - top, "left", "top")
                x += cw + gap
                continue
            add_rect(s, x, top, cw, 0.65, fill=LIME_TINT, radius=0.14)
            add_text(s, x + 0.15, top, cw - 0.3, 0.65, str(c["heading"]).upper(), size=14, bold=True, color=DARK,
                     anchor="middle", min_size=11, deck=self, where=where + " píldora", gap_pt=0)
            paras = norm_paras(c.get("paragraphs"))
            fs = fit_size(paras, cw - 0.3, 6.95 - top - 0.65 - 0.25, size, 10, gap_pt=size * 0.9)
            y = top + 0.65 + 0.25
            for p in paras:
                p = dict(p)
                box = p.pop("box", False)
                p.setdefault("space_after", 0)
                inset = 0.12 if box else 0
                h = measure([p], cw - 2 * inset, fs, gap_pt=0) + 2 * inset
                if box:
                    add_rect(s, x, y, cw, h, fill=None, line=LIME_DARK, line_w=1.5, radius=0.18)
                add_text(s, x + inset, y + inset, cw - 2 * inset, h - 2 * inset + 0.02, [p], size=fs, min_size=fs,
                         fit=False, gap_pt=0)
                y += h + fs * 0.9 / 72 + (0.05 if box else 0)
            x += cw + gap


# --------------------------------------------------------------------------- #
#  CLI                                                                         #
# --------------------------------------------------------------------------- #
def build(spec: dict, out: str, base_dir: Path | None = None) -> Deck:
    deck = Deck(spec.get("meta", {}))
    base = base_dir or Path.cwd()

    def fix_paths(o):
        if isinstance(o, dict):
            for k, v in list(o.items()):
                if k in ("path", "image") and isinstance(v, str) and not Path(v).is_absolute():
                    o[k] = str((base / v).resolve())
                else:
                    fix_paths(v)
        elif isinstance(o, list):
            for v in o:
                fix_paths(v)

    fix_paths(spec)
    for sl in spec["slides"]:
        deck.add(sl)
    deck.save(out)
    return deck


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    strict = "--strict" in argv
    args = [a for a in argv if not a.startswith("--")]
    if len(args) != 2 or "-h" in argv or "--help" in argv:
        print(__doc__)
        print("Opciones: --strict  -> código de salida 1 si hay avisos de desborde")
        return 2
    spec_path, out = Path(args[0]), args[1]
    spec = json.loads(spec_path.read_text(encoding="utf8"))
    deck = build(spec, out, spec_path.parent)
    print(f"✔ {out}  ({len(spec['slides'])} diapositivas)")
    for w in deck.warnings:
        print("⚠", w, file=sys.stderr)
    return 1 if (deck.warnings and strict) else 0


if __name__ == "__main__":
    sys.exit(main())
