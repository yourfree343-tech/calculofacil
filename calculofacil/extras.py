"""Funciones de datos sin interfaz: gráficos (sus datos), formato condicional, filtros, listas desplegables,
quitar duplicados, texto en columnas y buscar objetivo.

Todas las modificaciones van dentro de una transacción del libro (`wb.begin` / `wb.commit`).
"""
import re
from dataclasses import replace

from . import formula as F
from .functions import Err
from .numfmt import format_value
from .workbook import Cell

# ================================================================ gráficos
CHART_KINDS = [("col", "Columnas"), ("bar", "Barras"), ("line", "Líneas"), ("pie", "Circular"), ("area", "Áreas")]
PALETTE = ["#4472c4", "#ed7d31", "#a5a5a5", "#ffc000", "#5b9bd5", "#70ad47", "#264478", "#9e480e", "#636363",
           "#997300"]


def _num(v):
    if isinstance(v, bool) or v is None or isinstance(v, Err):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    return None


def display(wb, sheet, r, c):
    cell = sheet.cells.get((r, c))
    if cell is None:
        return ""
    v = wb.value(sheet, r, c)
    return format_value(v, cell.style.fmt)[0]


def chart_layout(wb, sheet, ref):
    """¿Primera fila con nombres? ¿primera columna con categorías? ¿series en columnas?"""
    r1, c1, r2, c2 = ref
    head = any(isinstance(wb.value(sheet, r1, c), str) for c in range(c1, c2 + 1)) and r2 > r1
    cats = any(isinstance(wb.value(sheet, r, c1), str) for r in range(r1 + (1 if head else 0), r2 + 1)) and c2 > c1
    if not cats and c2 > c1 and head:
        # «Año | Ventas» con años numéricos: la primera columna también son categorías si su cabecera es texto
        # y el resto de columnas son números
        first = wb.value(sheet, r1, c1)
        cats = isinstance(first, str) and c2 > c1 and all(
            _num(wb.value(sheet, r, c1)) is not None for r in range(r1 + 1, r2 + 1)) and c2 - c1 >= 1 and \
            _looks_like_labels([wb.value(sheet, r, c1) for r in range(r1 + 1, r2 + 1)])
    n_rows = r2 - r1 + 1 - (1 if head else 0)
    n_cols = c2 - c1 + 1 - (1 if cats else 0)
    by_cols = n_rows >= n_cols
    return head, cats, by_cols


def _looks_like_labels(vals):
    """Números que parecen etiquetas (años seguidos: 2020, 2021…)."""
    nums = [_num(v) for v in vals]
    if not nums or any(n is None for n in nums):
        return False
    return all(1900 <= n <= 2100 and n == int(n) for n in nums) and len(set(nums)) == len(nums)


def chart_data(wb, sheet, ref):
    """→ (categorías [texto], series [(nombre, [valor o None])])."""
    r1, c1, r2, c2 = ref
    head, cats, by_cols = chart_layout(wb, sheet, ref)
    dr1 = r1 + (1 if head else 0)
    dc1 = c1 + (1 if cats else 0)
    if by_cols:
        categories = [display(wb, sheet, r, c1) if cats else str(r - dr1 + 1) for r in range(dr1, r2 + 1)]
        series = []
        for c in range(dc1, c2 + 1):
            name = display(wb, sheet, r1, c) if head else f"Serie {c - dc1 + 1}"
            series.append((name, [_num(wb.value(sheet, r, c)) for r in range(dr1, r2 + 1)]))
    else:
        categories = [display(wb, sheet, r1, c) if head else str(c - dc1 + 1) for c in range(dc1, c2 + 1)]
        series = []
        for r in range(dr1, r2 + 1):
            name = display(wb, sheet, r, c1) if cats else f"Serie {r - dr1 + 1}"
            series.append((name, [_num(wb.value(sheet, r, c)) for c in range(dc1, c2 + 1)]))
    # como Excel: lo oculto (por ejemplo, por el filtro) no sale en el gráfico
    if by_cols:
        series = [x for x, c in zip(series, range(dc1, c2 + 1)) if c not in sheet.hidden_cols]
        keep = [i for i, r in enumerate(range(dr1, r2 + 1)) if r not in sheet.hidden_rows]
    else:
        series = [x for x, r in zip(series, range(dr1, r2 + 1)) if r not in sheet.hidden_rows]
        keep = [i for i, c in enumerate(range(dc1, c2 + 1)) if c not in sheet.hidden_cols]
    categories = [categories[i] for i in keep]
    series = [(n, [vals[i] for i in keep]) for n, vals in series]
    return categories, series


def chart_refs(wb, sheet, ref):
    """Referencias para Excel: (rango de categorías o None, [(celda del nombre o None, rango de valores)])."""
    r1, c1, r2, c2 = ref
    head, cats, by_cols = chart_layout(wb, sheet, ref)
    dr1 = r1 + (1 if head else 0)
    dc1 = c1 + (1 if cats else 0)
    if by_cols:
        cat = (dr1, c1, r2, c1) if cats else None
        ser = [((r1, c) if head else None, (dr1, c, r2, c)) for c in range(dc1, c2 + 1)]
    else:
        cat = (r1, dc1, r1, c2) if head else None
        ser = [((r, c1) if cats else None, (r, dc1, r, c2)) for r in range(dr1, r2 + 1)]
    return cat, ser


# ================================================================ formato condicional
COND_KINDS = [("gt", "Mayor que"), ("lt", "Menor que"), ("between", "Entre"), ("eq", "Igual a"),
              ("contains", "Texto que contiene"), ("dup", "Valores duplicados"), ("top", "Los N mayores"),
              ("scale", "Escala de colores"), ("bar", "Barras de datos")]
COND_STYLES = [("Relleno rojo claro con texto rojo oscuro", "#ffc7ce", "#9c0006"),
               ("Relleno amarillo con texto amarillo oscuro", "#ffeb9c", "#9c5700"),
               ("Relleno verde con texto verde oscuro", "#c6efce", "#006100"),
               ("Relleno rojo claro", "#ffc7ce", None),
               ("Texto rojo", None, "#c00000"),
               ("Relleno azul claro", "#ddebf7", None)]
SCALES = [("Rojo → amarillo → verde", ["#f8696b", "#ffeb84", "#63be7b"]),
          ("Verde → amarillo → rojo", ["#63be7b", "#ffeb84", "#f8696b"]),
          ("Blanco → verde", ["#ffffff", "#63be7b"]),
          ("Blanco → rojo", ["#ffffff", "#f8696b"])]


def _in(rect, r, c):
    return rect[0] <= r <= rect[2] and rect[1] <= c <= rect[3]


def _to_num(x):
    if isinstance(x, (int, float)) and not isinstance(x, bool):
        return float(x)
    try:
        return float(str(x).replace(",", "."))
    except (TypeError, ValueError):
        return None


def _mix(a, b, t):
    a = [int(a[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(b[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02x%02x%02x" % tuple(round(x + (y - x) * t) for x, y in zip(a, b))


class CondCache:
    """Estadísticas por regla (mínimo y máximo, repetidos, N mayores) que se borran al cambiar el libro."""

    def __init__(self):
        self.stats = {}

    def clear(self):
        self.stats.clear()

    def get(self, wb, sheet, k, rule):
        st = self.stats.get(k)
        if st is None:
            r1, c1, r2, c2 = rule["rect"]
            r2 = min(r2, r1 + 20000)
            nums, texts = [], {}
            for (r, c) in sheet.cells:
                if r1 <= r <= r2 and c1 <= c <= c2:
                    v = wb.value(sheet, r, c)
                    n = _num(v)
                    if n is not None:
                        nums.append(n)
                    if v is not None and v != "":
                        key = str(v).casefold() if isinstance(v, str) else v
                        texts[key] = texts.get(key, 0) + 1
            top = sorted(nums, reverse=True)
            n_top = int(_to_num(rule.get("v1")) or 10)
            st = {"min": min(nums) if nums else 0, "max": max(nums) if nums else 0, "counts": texts,
                  "top": top[n_top - 1] if len(top) >= n_top else (top[-1] if top else None)}
            self.stats[k] = st
        return st


def cond_eval(wb, sheet, r, c, value, cache):
    """→ dict con fill, color y/o bar (fracción 0-1 y color) de las reglas que se cumplen, o None."""
    out = None
    for k, rule in enumerate(sheet.cond):
        if not _in(rule["rect"], r, c):
            continue
        kind = rule["kind"]
        n = _num(value)
        hit = False
        if kind in ("scale", "bar"):
            if n is None:
                continue
            st = cache.get(wb, sheet, k, rule)
            lo, hi = st["min"], st["max"]
            t = 0.0 if hi == lo else (n - lo) / (hi - lo)
            out = dict(out or {})
            if kind == "scale":
                cols = rule.get("colors") or SCALES[0][1]
                if len(cols) == 3:
                    out["fill"] = _mix(cols[0], cols[1], t * 2) if t < 0.5 else _mix(cols[1], cols[2], (t - 0.5) * 2)
                else:
                    out["fill"] = _mix(cols[0], cols[-1], t)
            else:
                base = 0.0 if lo >= 0 else lo
                span = (hi - base) or 1
                out["bar"] = (max(0.0, min(1.0, (n - base) / span)), rule.get("color") or "#638ec6")
            continue
        if kind == "gt":
            v1 = _to_num(rule.get("v1"))
            hit = n is not None and v1 is not None and n > v1
        elif kind == "lt":
            v1 = _to_num(rule.get("v1"))
            hit = n is not None and v1 is not None and n < v1
        elif kind == "between":
            v1, v2 = _to_num(rule.get("v1")), _to_num(rule.get("v2"))
            hit = n is not None and v1 is not None and v2 is not None and min(v1, v2) <= n <= max(v1, v2)
        elif kind == "eq":
            v1 = rule.get("v1")
            hit = (n is not None and _to_num(v1) is not None and n == _to_num(v1)) or \
                  (isinstance(value, str) and str(v1).casefold() == value.casefold())
        elif kind == "contains":
            hit = value is not None and str(rule.get("v1") or "").casefold() in str(value).casefold() \
                and str(rule.get("v1") or "") != ""
        elif kind == "dup":
            if value is not None and value != "":
                key = value.casefold() if isinstance(value, str) else value
                hit = cache.get(wb, sheet, k, rule)["counts"].get(key, 0) > 1
        elif kind == "top":
            st = cache.get(wb, sheet, k, rule)
            hit = n is not None and st["top"] is not None and n >= st["top"]
        if hit:
            out = dict(out or {})
            if rule.get("fill"):
                out["fill"] = rule["fill"]
            if rule.get("color"):
                out["color"] = rule["color"]
            if rule.get("stop"):
                break
    return out


def add_rule(wb, sheet, rule):
    wb.begin("Formato condicional")
    wb.set_attr(sheet, "cond", list(sheet.cond) + [rule])
    wb.commit(sheet, None)


def clear_rules(wb, sheet, rect=None):
    keep = [x for x in sheet.cond if rect is not None and not _overlap(x["rect"], rect)]
    if len(keep) == len(sheet.cond):
        return 0
    n = len(sheet.cond) - len(keep)
    wb.begin("Borrar reglas")
    wb.set_attr(sheet, "cond", keep)
    wb.commit(sheet, None)
    return n


def _overlap(a, b):
    return not (a[2] < b[0] or b[2] < a[0] or a[3] < b[1] or b[3] < a[1])


# ================================================================ listas desplegables
def list_at(sheet, r, c):
    for lst in reversed(sheet.lists):
        if _in(lst["rect"], r, c):
            return lst
    return None


def list_items(wb, sheet, lst):
    if lst.get("source"):
        text = lst["source"].lstrip("=").replace("$", "")
        src = sheet
        if "!" in text:
            name, text = text.rsplit("!", 1)
            src = wb.sheet(name.strip("'"))
        ref = F.parse_ref(text)
        if ref is None:
            return []
        if src is None:
            return []
        out = []
        for r in range(ref.r1, ref.r2 + 1):
            for c in range(ref.c1, ref.c2 + 1):
                t = display(wb, src, r, c)
                if t != "":
                    out.append(t)
        return out
    return list(lst.get("items") or [])


def set_list(wb, sheet, rect, items=None, source=None):
    keep = [x for x in sheet.lists if not _overlap(x["rect"], rect)]
    if items or source:
        keep.append({"rect": tuple(rect), "items": list(items or []), "source": source})
    wb.begin("Lista desplegable")
    wb.set_attr(sheet, "lists", keep)
    wb.commit(sheet, None)


def list_accepts(wb, sheet, r, c, text):
    lst = list_at(sheet, r, c)
    if lst is None or text == "":
        return True, None
    items = list_items(wb, sheet, lst)
    return any(text.strip().casefold() == i.casefold() for i in items), items


# ================================================================ notas
def set_note(wb, sheet, r, c, text):
    notes = dict(sheet.notes)
    if text and text.strip():
        notes[(r, c)] = text.strip()
    else:
        notes.pop((r, c), None)
    wb.begin("Nota")
    wb.set_attr(sheet, "notes", notes)
    wb.commit(sheet, (r, c, r, c))


# ================================================================ filtros
def data_region(sheet, r, c):
    """Bloque de datos contiguo alrededor de (r, c) (como Ctrl+A en Excel)."""
    cells = sheet.cells

    def filled(rr, cc):
        x = cells.get((rr, cc))
        return x is not None and (x.value not in (None, "") or x.formula is not None)
    r1 = r2 = r
    c1 = c2 = c
    changed = True
    while changed:
        changed = False
        if r1 > 0 and any(filled(r1 - 1, k) for k in range(max(0, c1 - 1), c2 + 2)):
            r1 -= 1
            changed = True
        if any(filled(r2 + 1, k) for k in range(max(0, c1 - 1), c2 + 2)):
            r2 += 1
            changed = True
        if c1 > 0 and any(filled(k, c1 - 1) for k in range(max(0, r1 - 1), r2 + 2)):
            c1 -= 1
            changed = True
        if any(filled(k, c2 + 1) for k in range(max(0, r1 - 1), r2 + 2)):
            c2 += 1
            changed = True
    return r1, c1, r2, c2


def filter_values(wb, sheet, col):
    """Textos distintos de una columna del filtro (con «(vacías)»), ordenados."""
    r1, c1, r2, c2 = sheet.filter["rect"]
    seen = {}
    for r in range(r1 + 1, r2 + 1):
        t = display(wb, sheet, r, col)
        seen[t] = True
    vals = sorted(seen, key=lambda t: (t == "", _sort_key(t)))
    return vals


def _sort_key(t):
    n = _to_num(t.replace(".", "").replace(" €", "").replace("%", "")) if re.fullmatch(r"[-\d.,\s€%]+", t or "") else None
    return (0, n, "") if n is not None else (1, 0, t.casefold())


def set_filter(wb, sheet, rect):
    """Activa (rect) o quita (None) el autofiltro; al quitarlo se vuelven a ver las filas."""
    wb.begin("Filtro")
    if rect is None and sheet.filter:
        r1, _c1, r2, _c2 = sheet.filter["rect"]
        wb.set_attr(sheet, "hidden_rows", frozenset(r for r in sheet.hidden_rows if not r1 < r <= r2))
        wb.set_attr(sheet, "filter", None)
    elif rect is not None:
        wb.set_attr(sheet, "filter", {"rect": tuple(rect), "crit": {}})
    wb.commit(sheet, None)


def apply_filter(wb, sheet, col=None, allowed=None):
    """Cambia el criterio de una columna (allowed = textos que se ven, None = todos) y oculta las filas."""
    f = sheet.filter
    if not f:
        return 0
    crit = dict(f["crit"])
    if col is not None:
        if allowed is None:
            crit.pop(col, None)
        else:
            crit[col] = frozenset(allowed)
    r1, c1, r2, c2 = f["rect"]
    # el filtro crece si hay datos nuevos justo debajo
    while any((r2 + 1, k) in sheet.cells for k in range(c1, c2 + 1)):
        r2 += 1
    hidden = set(r for r in sheet.hidden_rows if not r1 < r <= r2)
    shown = 0
    for r in range(r1 + 1, r2 + 1):
        ok = all(display(wb, sheet, r, k) in allowed_ for k, allowed_ in crit.items())
        if ok:
            shown += 1
        else:
            hidden.add(r)
    wb.begin("Filtro")
    wb.set_attr(sheet, "filter", {"rect": (r1, c1, r2, c2), "crit": crit})
    wb.set_attr(sheet, "hidden_rows", frozenset(hidden))
    wb.commit(sheet, None)
    return shown


# ================================================================ quitar duplicados
def remove_duplicates(wb, sheet, rect, cols, header=True):
    """Quita las filas repetidas (según las columnas `cols`) dentro de `rect`; sube las de debajo.
    → número de filas quitadas."""
    r1, c1, r2, c2 = rect
    start = r1 + (1 if header else 0)
    seen = set()
    keep = []
    for r in range(start, r2 + 1):
        key = tuple((display(wb, sheet, r, c).strip().casefold()) for c in cols)
        if key in seen:
            continue
        seen.add(key)
        keep.append(r)
    removed = (r2 - start + 1) - len(keep)
    if not removed:
        return 0
    rows = [{c: sheet.cells.get((r, c)) for c in range(c1, c2 + 1)} for r in keep]
    wb.begin("Quitar duplicados")
    for i, r in enumerate(range(start, r2 + 1)):
        for c in range(c1, c2 + 1):
            cell = rows[i][c] if i < len(rows) else None
            if cell is not None and cell.formula is not None and i < len(rows) and keep[i] != r:
                cell = replace(cell, formula=F.offset_formula(cell.formula, r - keep[i], 0))
            wb.put(sheet, r, c, cell)
    wb.commit(sheet, (start, c1, r2, c2))
    return removed


# ================================================================ texto en columnas
SEPARATORS = [("Punto y coma ( ; )", ";"), ("Coma ( , )", ","), ("Tabulación", "\t"), ("Espacio", " "),
              ("Barra ( | )", "|"), ("Guion ( - )", "-")]


def split_preview(wb, sheet, rect, sep, limit=5):
    r1, c1, r2, _ = rect
    out = []
    for r in range(r1, min(r2, r1 + limit - 1) + 1):
        out.append(_split(display(wb, sheet, r, c1), sep))
    return out


def _split(text, sep):
    parts = text.split(sep)
    if sep == " ":
        parts = [p for p in parts if p != ""]
    return [p.strip() for p in parts]


def text_to_columns(wb, sheet, rect, sep):
    """Separa el texto de la primera columna de `rect` en columnas hacia la derecha. → nº de columnas."""
    r1, c1, r2, _ = rect
    wb.begin("Texto en columnas")
    width = 0
    for r in range(r1, r2 + 1):
        cell = sheet.cells.get((r, c1))
        if cell is None or cell.formula is not None or not isinstance(cell.value, str):
            continue
        parts = _split(cell.value, sep)
        width = max(width, len(parts))
        for k, part in enumerate(parts):
            old = sheet.cells.get((r, c1 + k))
            wb.set_input(sheet, r, c1 + k, part)
            new = sheet.cells.get((r, c1 + k))
            if new is not None and old is not None and k == 0:
                wb.put(sheet, r, c1 + k, replace(new, style=old.style))
    wb.commit(sheet, None)
    return width


def columns_in_use(sheet, rect, n):
    """¿Hay datos en las columnas de la derecha que se van a pisar?"""
    r1, c1, r2, _ = rect
    return any((r, c) in sheet.cells for r in range(r1, r2 + 1) for c in range(c1 + 1, c1 + n))


# ================================================================ buscar objetivo
class GoalError(Exception):
    pass


def goal_seek(wb, sheet, target, goal, changing, iterations=200):
    """Busca el valor de la celda `changing` para que `target` dé `goal`. Deja el resultado (se puede deshacer).
    → (valor encontrado, resultado de la fórmula)."""
    tr, tc = target
    cr, cc = changing
    tcell = sheet.cells.get((tr, tc))
    if tcell is None or tcell.formula is None:
        raise GoalError("La celda del objetivo tiene que tener una fórmula.")
    ccell = sheet.cells.get((cr, cc))
    if ccell is not None and ccell.formula is not None:
        raise GoalError("La celda que cambia tiene que tener un número, no una fórmula.")
    orig = ccell
    style = ccell.style if ccell is not None else Cell().style
    x0 = _num(ccell.value) if ccell is not None else 0.0
    x0 = 0.0 if x0 is None else x0

    def f(x):
        sheet.cells[(cr, cc)] = Cell(float(x), None, style)
        wb.invalidate()
        v = _num(wb.value(sheet, tr, tc))
        return None if v is None else v - goal

    best = None
    try:
        # secante desde el valor actual; si falla, se buscan dos puntos con signos distintos y bisección
        a, b = x0, (x0 * 1.1 + 1) if x0 != -10 / 11 else 1.0
        fa, fb = f(a), f(b)
        for _ in range(iterations):
            if fa is None or fb is None:
                break
            if abs(fb) < 1e-9:
                best = b
                break
            if fb == fa:
                break
            a, b, fa = b, b - fb * (b - a) / (fb - fa), fb
            if abs(b) > 1e15:
                break
            fb = f(b)
        if best is None:
            lo, hi = None, None
            for span in (1, 10, 100, 1e3, 1e4, 1e5, 1e6, 1e8):
                for p, q in ((x0 - span, x0), (x0, x0 + span), (x0 - span, x0 + span)):
                    fp, fq = f(p), f(q)
                    if fp is not None and fq is not None and fp * fq <= 0:
                        lo, hi = p, q
                        break
                if lo is not None:
                    break
            if lo is not None:
                flo = f(lo)
                for _ in range(200):
                    mid = (lo + hi) / 2
                    fm = f(mid)
                    if fm is None:
                        break
                    if abs(fm) < 1e-9 or hi - lo < 1e-12:
                        best = mid
                        break
                    if (fm < 0) == (flo < 0):
                        lo, flo = mid, fm
                    else:
                        hi = mid
                if best is None:
                    best = (lo + hi) / 2
    finally:
        if orig is None:
            sheet.cells.pop((cr, cc), None)
        else:
            sheet.cells[(cr, cc)] = orig
        wb.invalidate()
    if best is None:
        raise GoalError("No se ha encontrado ningún valor que dé ese resultado.")
    if abs(best - round(best)) < 1e-9:
        best = float(round(best))
    else:
        best = float(f"{best:.12g}")
    wb.begin("Buscar objetivo")
    wb.put(sheet, cr, cc, Cell(best, None, style))
    wb.commit(sheet, (cr, cc, cr, cc))
    return best, wb.value(sheet, tr, tc)
