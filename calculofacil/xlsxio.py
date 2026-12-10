"""Abrir y guardar libros de Excel (.xlsx) con openpyxl."""
import colorsys
import datetime as _dt
import io
import re
import warnings
from dataclasses import replace

from . import formula as F
from .functions import ERR_ES, FUNCS, XLFN, Err, to_serial
from .workbook import DEFAULT_STYLE, Cell, Sheet, Style, Workbook

# tema de Office por defecto (si el archivo no trae el suyo): lt1 dk1 lt2 dk2 acentos 1-6
DEFAULT_THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5",
                 "70AD47"]
DEFAULT_FONT = ("Calibri", 11.0)
BORDER_STYLES = {"thin": "thin", "hair": "thin", "dotted": "dotted", "dashed": "dashed", "mediumDashed": "dashed",
                 "dashDot": "dashed", "mediumDashDot": "dashed", "dashDotDot": "dotted", "slantDashDot": "dashed",
                 "medium": "medium", "thick": "thick", "double": "double", "mediumDashDotDot": "dashed"}
LOCAL_BUILTIN_FMT = {"mm-dd-yy": "dd/mm/yyyy", "m/d/yy h:mm": "dd/mm/yyyy hh:mm", "d-mmm-yy": "dd-mmm-yy",
                     "d-mmm": "d-mmm", "mmm-yy": "mmm-yy", "General": "General"}


def px_from_width(w):
    return int(round(w * 7 + 5))


def width_from_px(px):
    return max(0.5, round((px - 5) / 7, 2))


# ================================================================ colores
def _theme_colors(wb):
    raw = getattr(wb, "loaded_theme", None)
    if not raw:
        return DEFAULT_THEME
    try:
        txt = raw.decode("utf-8") if isinstance(raw, bytes) else raw
        m = re.search(r"<a:clrScheme.*?</a:clrScheme>", txt, re.S)
        if not m:
            return DEFAULT_THEME
        out = {}
        for tag in ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"):
            mm = re.search(rf"<a:{tag}>.*?(?:srgbClr val=\"([0-9A-Fa-f]{{6}})\"|lastClr=\"([0-9A-Fa-f]{{6}})\").*?</a:{tag}>",
                           m.group(0), re.S)
            if mm:
                out[tag] = (mm.group(1) or mm.group(2)).upper()
        order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6"]
        return [out.get(k, DEFAULT_THEME[i]) for i, k in enumerate(order)]
    except Exception:
        return DEFAULT_THEME


def _tint(hexrgb, tint):
    if not tint:
        return hexrgb
    r, g, b = (int(hexrgb[i:i + 2], 16) / 255 for i in (0, 2, 4))
    h, lum, s = colorsys.rgb_to_hls(r, g, b)
    lum = lum * (1 + tint) if tint < 0 else lum * (1 - tint) + tint
    r, g, b = colorsys.hls_to_rgb(h, max(0, min(1, lum)), s)
    return "%02X%02X%02X" % (round(r * 255), round(g * 255), round(b * 255))


def _color(c, theme, default=None):
    """Color de openpyxl → «#rrggbb» o None."""
    if c is None:
        return default
    try:
        t = c.type
        if t == "rgb":
            v = c.rgb
            if not isinstance(v, str) or len(v) < 6:
                return default
            if len(v) == 8 and v[:2] == "00" and v[2:] == "000000":
                return default
            return "#" + v[-6:].lower()
        if t == "theme":
            idx = c.theme
            if idx is None or idx >= len(theme):
                return default
            return "#" + _tint(theme[idx], c.tint).lower()
        if t == "indexed":
            from openpyxl.styles.colors import COLOR_INDEX
            idx = c.indexed
            if idx in (64, 65) or idx is None or idx >= len(COLOR_INDEX):
                return default
            return "#" + COLOR_INDEX[idx][-6:].lower()
    except Exception:
        return default
    return default


# ================================================================ abrir
def read_xlsx(data):
    """bytes → (Workbook, avisos)."""
    import openpyxl
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        xl = openpyxl.load_workbook(io.BytesIO(data), data_only=False, rich_text=False)
    theme = _theme_colors(xl)
    sheets = []
    notes = set()
    unknown = set()
    style_cache = {}
    for ws in xl.worksheets:
        s = Sheet(ws.title)
        cells = {}
        for row in ws.iter_rows():
            for cell in row:
                v = cell.value
                st = _style(cell, theme, style_cache) if cell.has_style else DEFAULT_STYLE
                if v is None:
                    if st != DEFAULT_STYLE:
                        cells[(cell.row - 1, cell.column - 1)] = Cell(None, None, st)
                    continue
                formula = None
                value = None
                if cell.data_type == "f":
                    text = v.text if hasattr(v, "text") else v     # fórmulas de matriz: su texto
                    if not isinstance(text, str):
                        notes.add("tablas de datos")
                        continue
                    if not text.startswith("="):
                        text = "=" + text
                    formula = _clean_formula(text)
                    for name in re.findall(r"([A-Za-z_][A-Za-z0-9_.]*)\(", formula):
                        if name.upper() not in FUNCS:
                            unknown.add(name.upper())
                    if hasattr(v, "text"):
                        notes.add("fórmulas de matriz (se calculan como normales)")
                elif cell.data_type == "e":
                    value = Err(v if v in ERR_ES else "#VALUE!")
                elif isinstance(v, bool):
                    value = v
                elif isinstance(v, (int, float)):
                    value = float(v)
                elif isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
                    value = float(to_serial(v))
                    if st.fmt == "General":
                        st = replace(st, fmt="dd/mm/yyyy" if not isinstance(v, _dt.time) else "hh:mm")
                elif isinstance(v, _dt.timedelta):
                    value = v.total_seconds() / 86400
                else:
                    value = str(v)
                cells[(cell.row - 1, cell.column - 1)] = Cell(value, formula, st)
                if cell.comment is not None:
                    notes.add("comentarios")
                if cell.hyperlink is not None:
                    notes.add("vínculos")
        s.cells = cells
        # anchos y altos
        widths, hidden_cols = {}, set()
        for key, dim in ws.column_dimensions.items():
            lo, hi = dim.min or 0, dim.max or 0
            if not lo:
                try:
                    lo = hi = F.col_index(key) + 1
                except Exception:
                    continue
            for c in range(lo, min(hi, lo + 16384) + 1):
                if dim.width and dim.customWidth is not False:
                    widths[c - 1] = px_from_width(dim.width)
                if dim.hidden:
                    hidden_cols.add(c - 1)
        heights, hidden_rows = {}, set()
        for r, dim in ws.row_dimensions.items():
            if dim.ht:
                heights[r - 1] = int(round(dim.ht * 96 / 72))
            if dim.hidden:
                hidden_rows.add(r - 1)
        s.col_widths, s.row_heights = widths, heights
        s.hidden_cols, s.hidden_rows = frozenset(hidden_cols), frozenset(hidden_rows)
        s.merges = [(m.min_row - 1, m.min_col - 1, m.max_row - 1, m.max_col - 1) for m in ws.merged_cells.ranges]
        if ws.freeze_panes:
            ref = F.parse_ref(ws.freeze_panes)
            if ref and (ref.r1 or ref.c1):
                s.freeze = (ref.r1, ref.c1)
        try:
            tc = ws.sheet_properties.tabColor
            s.tab_color = _color(tc, theme) if tc is not None else None
        except Exception:
            pass
        sheets.append(s)
        # avisos de lo que no se conserva
        if getattr(ws, "_charts", None):
            notes.add("gráficos")
        if getattr(ws, "_images", None):
            notes.add("imágenes")
        try:
            if len(ws.conditional_formatting):
                notes.add("formato condicional")
        except TypeError:
            pass
        if ws.data_validations and ws.data_validations.dataValidation:
            notes.add("listas desplegables y validación de datos")
        if getattr(ws, "_pivots", None):
            notes.add("tablas dinámicas")
        if ws.auto_filter and ws.auto_filter.ref:
            notes.add("filtros")
        if getattr(ws, "tables", None) and len(ws.tables):
            notes.add("tablas con formato")
        if ws.protection and ws.protection.sheet:
            notes.add("protección de hojas")
    if xl.chartsheets:
        notes.add("hojas de gráfico")
    try:
        names = list(xl.defined_names.keys()) if hasattr(xl.defined_names, "keys") else \
            [d.name for d in xl.defined_names.definedName]
        names = [n for n in names if not n.startswith("_xlnm.")]
        if names:
            notes.add("nombres definidos (las fórmulas que los usan darán #¿NOMBRE?)")
    except Exception:
        pass
    if getattr(xl, "vba_archive", None):
        notes.add("macros")
    wb = Workbook(sheets)
    try:
        wb.active = max(0, min(xl.index(xl.active), len(sheets) - 1)) if xl.active in xl.worksheets else 0
    except Exception:
        wb.active = 0
    warns = sorted(notes)
    if unknown:
        es = sorted(unknown)[:8]
        warns.append("funciones que CálculoFácil todavía no conoce: " + ", ".join(es))
    return wb, warns


def _clean_formula(text):
    return re.sub(r"_xlfn\.|_xlws\.|_xlpm\.", "", text, flags=re.I)


def _style(cell, theme, cache):
    key = cell._style if hasattr(cell, "_style") else None
    if key is not None:
        k = (key.fontId, key.fillId, key.borderId, key.alignmentId, key.numFmtId, key.protectionId)
        hit = cache.get(k)
        if hit is not None:
            return hit
    f, fill, al, b = cell.font, cell.fill, cell.alignment, cell.border
    font = f.name if f and f.name and f.name != DEFAULT_FONT[0] else None
    size = float(f.sz) if f and f.sz and float(f.sz) != DEFAULT_FONT[1] else None
    color = _color(f.color, theme) if f else None
    if color in ("#000000",):
        color = None
    bg = None
    if fill is not None and getattr(fill, "fill_type", None) == "solid":
        bg = _color(fill.fgColor, theme)
    elif fill is not None and getattr(fill, "fill_type", None) not in (None, "none"):
        bg = _color(getattr(fill, "fgColor", None), theme) or _color(getattr(fill, "bgColor", None), theme)
    halign = None
    if al and al.horizontal in ("left", "center", "right", "centerContinuous", "justify", "fill", "distributed"):
        halign = {"centerContinuous": "center", "justify": "left", "fill": "left", "distributed": "center"}.get(
            al.horizontal, al.horizontal)
    valign = {"top": "top", "center": "center", "bottom": "bottom", "justify": "center", "distributed": "center"}.get(
        al.vertical if al else None, "bottom")

    def side(sd):
        if sd is None or not sd.style:
            return None
        return (BORDER_STYLES.get(sd.style, "thin"), _color(sd.color, theme, "#000000") or "#000000")
    borders = (side(b.top), side(b.right), side(b.bottom), side(b.left)) if b else (None, None, None, None)
    fmt = cell.number_format or "General"
    fmt = LOCAL_BUILTIN_FMT.get(fmt, fmt)
    st = Style(font=font, size=size, bold=bool(f and f.b), italic=bool(f and f.i),
               underline=bool(f and f.u and f.u != "none"), strike=bool(f and f.strike), color=color, fill=bg,
               halign=halign, valign=valign, wrap=bool(al and al.wrap_text), fmt=fmt, borders=borders,
               indent=int(al.indent or 0) if al else 0)
    if key is not None:
        cache[k] = st
    return st


# ================================================================ guardar
def _xlfn(formula):
    """Las funciones nuevas de Excel van con el prefijo _xlfn. en el archivo."""
    try:
        toks = F.tokenize(formula[1:], "en")
    except F.FormulaError:
        return formula
    out = []
    for t in toks:
        if t.type == "func" and t.value in XLFN:
            out.append("_xlfn." + t.value)
        elif t.type == "ref":
            out.append(t.value.text())
        else:
            out.append(t.text)
    return "=" + "".join(out)


def write_xlsx(wb):
    """Workbook → bytes del .xlsx."""
    import openpyxl
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter
    xl = openpyxl.Workbook()
    xl.remove(xl.active)
    cache = {}

    def objs(st):
        hit = cache.get(st)
        if hit:
            return hit
        font = Font(name=st.font or DEFAULT_FONT[0], sz=st.size or DEFAULT_FONT[1], b=st.bold, i=st.italic,
                    u="single" if st.underline else None, strike=st.strike,
                    color=("FF" + st.color[1:].upper()) if st.color else None)
        fill = PatternFill("solid", fgColor="FF" + st.fill[1:].upper()) if st.fill else None
        al = Alignment(horizontal=st.halign, vertical=None if st.valign == "bottom" else st.valign,
                       wrap_text=st.wrap or None, indent=st.indent or 0)

        def side(b):
            if not b:
                return Side()
            return Side(style=b[0], color="FF" + (b[1] or "#000000")[1:].upper())
        border = Border(top=side(st.borders[0]), right=side(st.borders[1]), bottom=side(st.borders[2]),
                        left=side(st.borders[3])) if any(st.borders) else None
        hit = (font, fill, al, border)
        cache[st] = hit
        return hit
    for s in wb.sheets:
        ws = xl.create_sheet(s.name[:31])
        for (r, c), cell in sorted(s.cells.items()):
            xc = ws.cell(row=r + 1, column=c + 1)
            if cell.formula is not None:
                xc.value = _xlfn(cell.formula)
            elif isinstance(cell.value, Err):
                xc.value = cell.value.code
            elif isinstance(cell.value, str):
                xc.value = cell.value
                xc.data_type = "s"      # que «=algo» escrito como texto no se tome por fórmula
            else:
                xc.value = cell.value
            st = cell.style
            if st != DEFAULT_STYLE:
                font, fill, al, border = objs(st)
                if st.font or st.size or st.bold or st.italic or st.underline or st.strike or st.color:
                    xc.font = font
                if fill:
                    xc.fill = fill
                if st.halign or st.valign != "bottom" or st.wrap or st.indent:
                    xc.alignment = al
                if border:
                    xc.border = border
                if st.fmt and st.fmt != "General":
                    xc.number_format = st.fmt
        for c, px in s.col_widths.items():
            d = ws.column_dimensions[get_column_letter(c + 1)]
            d.width = width_from_px(px)
        for c in s.hidden_cols:
            ws.column_dimensions[get_column_letter(c + 1)].hidden = True
        for r, px in s.row_heights.items():
            ws.row_dimensions[r + 1].height = round(px * 72 / 96, 2)
        for r in s.hidden_rows:
            ws.row_dimensions[r + 1].hidden = True
        for (r1, c1, r2, c2) in s.merges:
            ws.merge_cells(start_row=r1 + 1, start_column=c1 + 1, end_row=r2 + 1, end_column=c2 + 1)
        if s.freeze:
            ws.freeze_panes = F.cell_name(*s.freeze)
        if s.tab_color:
            ws.sheet_properties.tabColor = s.tab_color[1:].upper()
    if not xl.worksheets:
        xl.create_sheet("Hoja1")
    xl.active = max(0, min(wb.active, len(xl.worksheets) - 1))
    try:
        xl.calculation.fullCalcOnLoad = True      # Excel recalcula al abrir (el archivo no lleva resultados)
    except Exception:
        pass
    buf = io.BytesIO()
    xl.save(buf)
    return buf.getvalue()
