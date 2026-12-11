"""Lo de la 1.1 en el .xlsx: gráficos, formato condicional, listas desplegables, notas, autofiltro y zoom."""
import re

from . import extras as X
from . import formula as F
from .workbook import DEFAULT_COL_W, DEFAULT_ROW_H

CM_PER_PX = 2.54 / 96
NOTE_AUTHOR = "CálculoFácil"
OPS = {"gt": "greaterThan", "lt": "lessThan", "between": "between", "eq": "equal"}
OPS_BACK = {v: k for k, v in OPS.items()}


def _rect_text(rect):
    r1, c1, r2, c2 = rect
    return F.cell_name(r1, c1) + ("" if (r1, c1) == (r2, c2) else ":" + F.cell_name(r2, c2))


def _abs(rect, sheet_name=None):
    r1, c1, r2, c2 = rect
    a = f"${F.col_name(c1)}${r1 + 1}"
    b = f"${F.col_name(c2)}${r2 + 1}"
    body = a if (r1, c1) == (r2, c2) else f"{a}:{b}"
    return (F.quote_sheet(sheet_name) + "!" if sheet_name else "") + body


def _parse(text):
    """«'Hoja 1'!$B$2:$B$5» → (nombre de hoja o None, rect) o None."""
    if not text:
        return None
    text = text.strip().lstrip("=")
    name = None
    if "!" in text:
        name, text = text.rsplit("!", 1)
        if name.startswith("'") and name.endswith("'"):
            name = name[1:-1].replace("''", "'")
    ref = F.parse_ref(text.replace("$", ""))
    if ref is None:
        return None
    return name, ref.bounds()


def _rgb(color):
    """Color de openpyxl → «#rrggbb» o None."""
    try:
        v = color.rgb if color is not None else None
    except Exception:
        return None
    if isinstance(v, str) and re.fullmatch(r"[0-9A-Fa-f]{6,8}", v):
        return "#" + v[-6:].lower()
    return None


def _hex(c):
    return "FF" + c.lstrip("#").upper()


def _num_text(v):
    n = X._to_num(v)
    if n is None:
        return None
    return str(int(n)) if n == int(n) else repr(n)


# ================================================================ leer
def read_extras(ws, s, notes):
    _read_charts(ws, s, notes)
    _read_cond(ws, s, notes)
    _read_lists(ws, s, notes)
    _read_filter(ws, s, notes)
    try:
        z = ws.sheet_view.zoomScale
        if z:
            s.zoom = max(25, min(400, int(z)))
    except Exception:
        pass


def read_note(cell):
    c = cell.comment
    if c is None:
        return None
    text = c.text or ""
    author = (c.author or "").strip()
    if author and text.startswith(author + ":"):     # Excel pone «Autor:» delante en las notas antiguas
        text = text[len(author) + 1:].lstrip("\n")
    return text.strip() or None


def _title_text(t):
    if t is None:
        return ""
    try:
        parts = []
        for p in t.tx.rich.p:
            parts.append("".join(r.t or "" for r in (p.r or [])))
        return " ".join(x for x in parts if x).strip()
    except Exception:
        return ""


def _px_span(sizes, start, end, default):
    return sum(sizes.get(i, default) for i in range(start, end))


def _read_charts(ws, s, notes):
    for ch in getattr(ws, "_charts", None) or []:
        tag = getattr(ch, "tagname", "")
        if tag == "barChart":
            kind = "bar" if getattr(ch, "type", "col") == "bar" else "col"
        elif tag in ("lineChart", "line3DChart"):
            kind = "line"
        elif tag in ("pieChart", "doughnutChart", "pie3DChart"):
            kind = "pie"
        elif tag in ("areaChart", "area3DChart"):
            kind = "area"
        elif tag == "bar3DChart":
            kind = "bar" if getattr(ch, "barDir", "col") == "bar" else "col"
        else:
            notes.add("gráficos de tipos que CálculoFácil no dibuja")
            continue
        rects = []
        other = False
        for se in ch.series:
            for ref in (getattr(getattr(se, "val", None), "numRef", None),
                        getattr(getattr(se, "cat", None), "numRef", None),
                        getattr(getattr(se, "cat", None), "strRef", None),
                        getattr(getattr(se, "tx", None), "strRef", None)):
                p = _parse(getattr(ref, "f", None))
                if p is None:
                    continue
                name, rect = p
                if name and name != ws.title:
                    other = True
                rects.append(rect)
        if not rects or other:
            notes.add("gráficos con datos de otra hoja")
            continue
        ref = (min(r[0] for r in rects), min(r[1] for r in rects), max(r[2] for r in rects),
               max(r[3] for r in rects))
        a = ch.anchor
        r, c = 0, 0
        w, h = 480, 288
        try:
            fr = a._from
            r, c = fr.row, fr.col
            to = getattr(a, "to", None)
            if to is not None:
                w = _px_span(s.col_widths, c, to.col, DEFAULT_COL_W) + int(to.colOff / 9525) - int(fr.colOff / 9525)
                h = _px_span(s.row_heights, r, to.row, DEFAULT_ROW_H) + int(to.rowOff / 9525) - int(fr.rowOff / 9525)
            elif getattr(a, "ext", None) is not None:
                w, h = int(a.ext.width / 9525), int(a.ext.height / 9525)
        except Exception:
            pass
        s.charts.append({"kind": kind, "title": _title_text(ch.title), "ref": ref, "anchor": (r, c),
                         "w": max(120, w), "h": max(90, h)})


def _dxf_colors(rule):
    fill = color = None
    dxf = getattr(rule, "dxf", None)
    if dxf is not None:
        if dxf.fill is not None:
            fill = _rgb(getattr(dxf.fill, "bgColor", None)) or _rgb(getattr(dxf.fill, "fgColor", None))
        if dxf.font is not None:
            color = _rgb(dxf.font.color)
    return fill, color


def _read_cond(ws, s, notes):
    try:
        cfs = list(ws.conditional_formatting)
    except TypeError:
        return
    found = []
    for cf in cfs:
        rects = []
        for part in str(cf.sqref).split():
            p = _parse(part)
            if p:
                rects.append(p[1])
        for rule in cf.rules:
            base = None
            t = rule.type
            if t == "cellIs" and rule.operator in OPS_BACK:
                base = {"kind": OPS_BACK[rule.operator], "v1": (rule.formula or [""])[0].strip('"')}
                if base["kind"] == "between":
                    base["v2"] = (rule.formula + ["", ""])[1].strip('"')
            elif t == "containsText":
                base = {"kind": "contains", "v1": rule.text or ""}
            elif t == "duplicateValues":
                base = {"kind": "dup"}
            elif t == "top10" and not rule.bottom and not rule.percent:
                base = {"kind": "top", "v1": str(rule.rank or 10)}
            elif t == "colorScale" and rule.colorScale is not None:
                cols = [_rgb(c) for c in rule.colorScale.color]
                if all(cols) and len(cols) in (2, 3):
                    base = {"kind": "scale", "colors": cols}
            elif t == "dataBar" and rule.dataBar is not None:
                base = {"kind": "bar", "color": _rgb(rule.dataBar.color) or "#638ec6"}
            if base is None:
                notes.add("reglas de formato condicional que CálculoFácil no conoce")
                continue
            if base["kind"] not in ("scale", "bar"):
                fill, color = _dxf_colors(rule)
                if fill:
                    base["fill"] = fill
                if color:
                    base["color"] = color
                if not fill and not color:
                    base["fill"] = "#ffc7ce"
            for rect in rects:
                found.append((rule.priority or 0, len(found), dict(base, rect=rect)))
    s.cond.extend(x[2] for x in sorted(found, key=lambda x: (x[0], x[1])))


def _read_lists(ws, s, notes):
    dvs = ws.data_validations.dataValidation if ws.data_validations else []
    for dv in dvs:
        rects = [p[1] for p in (_parse(x) for x in str(dv.sqref).split()) if p]
        if dv.type != "list" or not dv.formula1:
            notes.add("validación de datos (que no sea de lista)")
            continue
        f1 = dv.formula1.strip()
        if f1.startswith('"'):
            items = [x.strip() for x in f1.strip('"').split(",") if x.strip()]
            source = None
        else:
            items, source = [], f1.lstrip("=").replace("$", "")
            if _parse(source) is None:
                notes.add("listas desplegables con nombres definidos")
                continue
        for rect in rects:
            s.lists.append({"rect": rect, "items": items, "source": source})


def _read_filter(ws, s, notes):
    af = ws.auto_filter
    if not af or not af.ref:
        return
    p = _parse(af.ref)
    if p is None:
        return
    rect = p[1]
    crit = {}
    for fc in af.filterColumn or []:
        flt = fc.filters
        if flt is None:
            notes.add("filtros personalizados (se ven como filas ocultas)")
            continue
        vals = set(flt.filter or [])
        if flt.blank:
            vals.add("")
        crit[rect[1] + fc.colId] = frozenset(vals)
    s.filter = {"rect": rect, "crit": crit}


# ================================================================ escribir
def write_extras(ws, s, wb, xl):
    _write_charts(ws, s, wb)
    _write_cond(ws, s)
    _write_lists(ws, s)
    _write_notes(ws, s)
    _write_filter(ws, s)
    if s.zoom and s.zoom != 100:
        ws.sheet_view.zoomScale = int(s.zoom)


def _write_charts(ws, s, wb):
    from openpyxl.chart import AreaChart, BarChart, LineChart, PieChart, Reference, Series
    from openpyxl.chart.series import SeriesLabel, StrRef

    for ch in s.charts:
        kind = ch.get("kind", "col")
        if kind in ("col", "bar"):
            c = BarChart()
            c.type = kind
            c.grouping = "clustered"
        elif kind == "line":
            c = LineChart()
        elif kind == "pie":
            c = PieChart()
        else:
            c = AreaChart()
        cat, series = X.chart_refs(wb, s, tuple(ch["ref"]))
        for name, vals in series:
            r1, c1, r2, c2 = vals
            ref = Reference(ws, min_col=c1 + 1, min_row=r1 + 1, max_col=c2 + 1, max_row=r2 + 1)
            se = Series(ref)
            if name is not None:
                se.tx = SeriesLabel(strRef=StrRef(_abs((name[0], name[1], name[0], name[1]), ws.title)))
            c.series.append(se)
            if kind == "pie":
                break
        if cat is not None:
            r1, c1, r2, c2 = cat
            c.set_categories(Reference(ws, min_col=c1 + 1, min_row=r1 + 1, max_col=c2 + 1, max_row=r2 + 1))
        if ch.get("title"):
            from openpyxl.chart.title import title_maker
            c.title = title_maker(ch["title"])
            c.title.overlay = False
        if kind != "pie":
            c.x_axis.delete = False          # openpyxl los marca como borrados: Excel no los pintaría
            c.y_axis.delete = False
        if kind != "pie" and len(series) < 2:
            c.legend = None
        elif c.legend is not None:
            c.legend.position = "b"
            c.legend.overlay = False
        c.width = round(ch.get("w", 480) * CM_PER_PX, 2)
        c.height = round(ch.get("h", 288) * CM_PER_PX, 2)
        ws.add_chart(c, F.cell_name(*ch["anchor"]))


def _dxf(rule):
    from openpyxl.styles import Font, PatternFill
    from openpyxl.styles.differential import DifferentialStyle
    fill = PatternFill(bgColor=_hex(rule["fill"]), fill_type="solid") if rule.get("fill") else None
    font = Font(color=_hex(rule["color"])) if rule.get("color") else None
    return DifferentialStyle(fill=fill, font=font)


def _write_cond(ws, s):
    from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, Rule
    for rule in s.cond:
        k = rule["kind"]
        rng = _rect_text(rule["rect"])
        first = F.cell_name(rule["rect"][0], rule["rect"][1])
        if k in OPS:
            v1 = _num_text(rule.get("v1"))
            if v1 is None:
                v1 = '"' + str(rule.get("v1", "")).replace('"', '""') + '"'
            f = [v1]
            if k == "between":
                f.append(_num_text(rule.get("v2")) or "0")
            x = Rule(type="cellIs", operator=OPS[k], formula=f, dxf=_dxf(rule))
        elif k == "contains":
            t = str(rule.get("v1", ""))
            x = Rule(type="containsText", operator="containsText", text=t, dxf=_dxf(rule),
                     formula=[f'NOT(ISERROR(SEARCH("{t.replace(chr(34), chr(34) * 2)}",{first})))'])
        elif k == "dup":
            x = Rule(type="duplicateValues", dxf=_dxf(rule))
        elif k == "top":
            x = Rule(type="top10", rank=int(X._to_num(rule.get("v1")) or 10), dxf=_dxf(rule))
        elif k == "scale":
            cols = rule.get("colors") or X.SCALES[0][1]
            if len(cols) == 3:
                x = ColorScaleRule(start_type="min", start_color=_hex(cols[0])[2:], mid_type="percentile",
                                   mid_value=50, mid_color=_hex(cols[1])[2:], end_type="max",
                                   end_color=_hex(cols[2])[2:])
            else:
                x = ColorScaleRule(start_type="min", start_color=_hex(cols[0])[2:], end_type="max",
                                   end_color=_hex(cols[-1])[2:])
        elif k == "bar":
            x = DataBarRule(start_type="min", end_type="max", color=_hex(rule.get("color") or "#638ec6")[2:])
        else:
            continue
        ws.conditional_formatting.add(rng, x)


def _write_lists(ws, s):
    from openpyxl.worksheet.datavalidation import DataValidation
    for lst in s.lists:
        if lst.get("source"):
            src = lst["source"].lstrip("=")
            p = _parse(src)
            if p is None:
                continue
            f1 = _abs(p[1], p[0])
        else:
            items = [i.replace('"', "'").replace(",", ";") for i in lst.get("items") or []]
            if not items:
                continue
            f1 = '"' + ",".join(items) + '"'
            if len(f1) > 257:          # Excel no admite listas escritas de más de 255 letras
                continue
        dv = DataValidation(type="list", formula1=f1, allow_blank=True, showErrorMessage=True,
                            errorTitle="CálculoFácil", error="Elige un valor de la lista.")
        dv.add(_rect_text(lst["rect"]))
        ws.add_data_validation(dv)


def _write_notes(ws, s):
    from openpyxl.comments import Comment
    for (r, c), text in s.notes.items():
        cm = Comment(text, NOTE_AUTHOR)
        cm.width, cm.height = 220, max(60, 20 * (text.count("\n") + 2))
        ws.cell(row=r + 1, column=c + 1).comment = cm


def _write_filter(ws, s):
    f = s.filter
    if not f:
        return
    r1, c1, r2, c2 = f["rect"]
    ws.auto_filter.ref = _rect_text((r1, c1, r2, c2))
    for col, allowed in sorted(f["crit"].items()):
        vals = sorted(v for v in allowed if v != "")
        ws.auto_filter.add_filter_column(col - c1, vals, blank="" in allowed)
