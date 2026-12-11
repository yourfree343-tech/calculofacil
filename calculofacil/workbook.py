"""El libro: hojas, celdas, estilos, cálculo de fórmulas e historial (deshacer y rehacer).

- Las celdas son inmutables (Cell) y se guardan en un dict {(fila, columna): Cell} por hoja (desde 0).
- Las fórmulas se guardan «canónicas» (como en el .xlsx) y se calculan al pedir su valor; los resultados se
  guardan en una caché que se vacía con cada cambio. Así solo se calcula lo que se ve (y lo que necesita).
- Todo cambio pasa por begin()/commit(): se apunta el valor anterior de lo que cambia para poder deshacer.
"""
import math
import re
import sys
from dataclasses import dataclass, field, replace

from PySide6.QtCore import QObject, Signal

from . import formula as F
from . import functions as FN
from .functions import CIRC, NAME, NUM, REF, VALUE, Err, FuncError, Range
from .numfmt import parse_input

sys.setrecursionlimit(max(sys.getrecursionlimit(), 8000))
DEFAULT_COL_W = 72
DEFAULT_ROW_H = 22
MAX_UNDO = 200
DEPTH_LIMIT = 300        # más hondo que esto: se calculan antes las dependencias sin recursión


@dataclass(frozen=True)
class Style:
    font: object = None          # familia o None (la de por defecto)
    size: object = None          # puntos o None
    bold: bool = False
    italic: bool = False
    underline: bool = False
    strike: bool = False
    color: object = None         # "#rrggbb" o None
    fill: object = None
    halign: object = None        # None (según el tipo), left, center, right
    valign: str = "bottom"       # top, center, bottom
    wrap: bool = False
    fmt: str = "General"
    borders: tuple = (None, None, None, None)    # arriba, derecha, abajo, izquierda: (estilo, color) o None
    indent: int = 0


DEFAULT_STYLE = Style()


@dataclass(frozen=True)
class Cell:
    value: object = None         # constante (si no es fórmula)
    formula: object = None       # «=SUM(A1:A3)» o None
    style: Style = DEFAULT_STYLE

    def is_empty(self):
        return self.value is None and self.formula is None and self.style == DEFAULT_STYLE


class Sheet:
    def __init__(self, name):
        self.name = name
        self.cells = {}
        self.col_widths = {}
        self.row_heights = {}
        self.merges = []             # (r1, c1, r2, c2)
        self.hidden_rows = frozenset()
        self.hidden_cols = frozenset()
        self.freeze = None           # (fila, columna) de la primera celda que se mueve, o None
        self.tab_color = None
        self.charts = []             # dicts: kind, ref (r1, c1, r2, c2), title, anchor (fila, col), w, h (px)
        self.cond = []               # reglas de formato condicional (dicts, ver extras.py)
        self.lists = []              # listas desplegables: dicts con rect e items (o source = «A1:A5»)
        self.notes = {}              # (fila, col) → texto de la nota
        self.filter = None           # autofiltro: {"rect": (r1, c1, r2, c2), "crit": {col: frozenset(textos)}}
        self.zoom = 100
        self._extent = None

    def extent(self):
        """(filas, columnas) usadas."""
        if self._extent is None:
            mr = mc = 0
            for (r, c) in self.cells:
                if r >= mr:
                    mr = r + 1
                if c >= mc:
                    mc = c + 1
            for (r1, c1, r2, c2) in self.merges:
                mr, mc = max(mr, r2 + 1), max(mc, c2 + 1)
            self._extent = (mr, mc)
        return self._extent

    def col_width(self, c):
        return self.col_widths.get(c, DEFAULT_COL_W)

    def row_height(self, r):
        return self.row_heights.get(r, DEFAULT_ROW_H)

    def merge_at(self, r, c):
        for m in self.merges:
            if m[0] <= r <= m[2] and m[1] <= c <= m[3]:
                return m
        return None


class _Ctx:
    __slots__ = ("wb", "sheet", "row", "col", "depth")

    def __init__(self, wb, sheet, row, col, depth):
        self.wb, self.sheet, self.row, self.col, self.depth = wb, sheet, row, col, depth

    def ev(self, node):
        return self.wb._eval(node, self)


class _TooDeep(Exception):
    pass


class Workbook(QObject):
    changed = Signal(object, object)      # hoja (o None = todas), rect (r1, c1, r2, c2) o None = todo
    structure = Signal()                  # hojas añadidas, quitadas o renombradas
    history = Signal()

    def __init__(self, sheets=None):
        super().__init__()
        self.sheets = sheets or [Sheet("Hoja1")]
        self.active = 0
        self.cache = {}
        self._computing = set()
        self.undo_stack = []
        self.redo_stack = []
        self._tx = None
        self.saved_pos = 0       # nº de pasos en el historial cuando se guardó
        self.modified_extra = False

    # ================================================================ hojas
    def sheet(self, name):
        for s in self.sheets:
            if s.name == name:
                return s
        if name is not None:
            low = name.lower()
            for s in self.sheets:
                if s.name.lower() == low:
                    return s
        return None

    def names(self):
        return [s.name for s in self.sheets]

    def unique_name(self, base="Hoja"):
        n = len(self.sheets) + 1
        names = {s.lower() for s in self.names()}
        while f"{base}{n}".lower() in names:
            n += 1
        return f"{base}{n}"

    # ================================================================ estado
    @property
    def dirty(self):
        return self.modified_extra or len(self.undo_stack) != self.saved_pos

    def mark_saved(self):
        self.saved_pos = len(self.undo_stack)
        self.modified_extra = False
        self.history.emit()

    # ================================================================ valores
    def value(self, sheet, r, c):
        """Valor (calculado) de una celda."""
        s = sheet if isinstance(sheet, Sheet) else self.sheet(sheet)
        if s is None:
            return REF
        cell = s.cells.get((r, c))
        if cell is None:
            return None
        if cell.formula is None:
            return cell.value
        key = (s.name, r, c)
        v = self.cache.get(key, _MISSING)
        if v is not _MISSING:
            return v
        try:
            return self._compute(s, r, c, cell, 0)
        except _TooDeep:
            self._prepare(s, r, c)
            return self._compute(s, r, c, cell, 0)

    def _get(self, sheet_name, r, c, depth=0):
        s = self.sheet(sheet_name)
        if s is None:
            return REF
        cell = s.cells.get((r, c))
        if cell is None:
            return None
        if cell.formula is None:
            return cell.value
        v = self.cache.get((s.name, r, c), _MISSING)
        if v is not _MISSING:
            return v
        return self._compute(s, r, c, cell, depth)

    def _compute(self, s, r, c, cell, depth):
        key = (s.name, r, c)
        if depth > DEPTH_LIMIT:
            raise _TooDeep()
        if key in self._computing:
            return CIRC
        self._computing.add(key)
        try:
            ctx = _Ctx(self, s.name, r, c, depth)
            v = self._eval(F.compile_formula(cell.formula), ctx)
            v = FN.scalar(v, ctx)
            v = _normalize(v)
            if v is None:
                v = 0.0
        except _TooDeep:
            raise
        except FuncError as e:
            v = e.err
        except RecursionError:
            raise _TooDeep()
        finally:
            self._computing.discard(key)
        self.cache[key] = v
        return v

    def _prepare(self, s, r, c):
        """Calcula las dependencias sin recursión (de abajo arriba) para cadenas de fórmulas muy largas."""
        order, seen = [], set()
        stack = [(s.name, r, c, False)]
        while stack:
            sn, rr, cc, done = stack.pop()
            key = (sn, rr, cc)
            if done:
                order.append(key)
                continue
            if key in seen or key in self.cache:
                continue
            seen.add(key)
            sh = self.sheet(sn)
            cell = sh.cells.get((rr, cc)) if sh else None
            if not cell or cell.formula is None:
                continue
            stack.append((sn, rr, cc, True))
            for ref in F.refs_in(cell.formula):
                tsn = ref.sheet or sn
                ts = self.sheet(tsn)
                if ts is None:
                    continue
                r1, c1, r2, c2 = ref.bounds()
                mr, mc = ts.extent()
                r2, c2 = min(r2, mr - 1), min(c2, mc - 1)
                if (r2 - r1 + 1) * (c2 - c1 + 1) <= 64:
                    for x in range(r1, r2 + 1):
                        for y in range(c1, c2 + 1):
                            dc = ts.cells.get((x, y))
                            if dc and dc.formula is not None:
                                stack.append((ts.name, x, y, False))
                else:
                    for (x, y), dc in ts.cells.items():
                        if dc.formula is not None and r1 <= x <= r2 and c1 <= y <= c2:
                            stack.append((ts.name, x, y, False))
        for sn, rr, cc in order:
            if (sn, rr, cc) not in self.cache:
                sh = self.sheet(sn)
                try:
                    self._compute(sh, rr, cc, sh.cells[(rr, cc)], 0)
                except _TooDeep:
                    self.cache[(sn, rr, cc)] = NUM

    def invalidate(self):
        self.cache.clear()

    # ---------------------------------------------------------------- evaluación
    def _range(self, ref, ctx):
        name = ref.sheet or ctx.sheet
        s = self.sheet(name)
        if s is None:
            raise FuncError(REF)
        r1, c1, r2, c2 = ref.bounds()
        if ref.kind in ("cols", "rows"):
            mr, mc = s.extent()
            r2, c2 = min(r2, max(mr - 1, r1)), min(c2, max(mc - 1, c1))
        depth = ctx.depth + 1
        return Range(lambda sn, r, c: self._get(sn, r, c, depth), s.name, r1, c1, r2, c2)

    def _eval(self, node, ctx):
        t = node[0]
        if t == "num":
            return node[1]
        if t == "str":
            return node[1]
        if t == "bool":
            return node[1]
        if t == "err":
            return Err(node[1])
        if t == "ref":
            return self._range(node[1], ctx)
        if t == "empty":
            return None
        if t == "name":
            return NAME
        if t == "neg":
            v = FN.scalar(self._eval(node[1], ctx), ctx)
            if isinstance(v, Err):
                return v
            return -FN.num(v, ctx)
        if t == "pct":
            v = FN.scalar(self._eval(node[1], ctx), ctx)
            if isinstance(v, Err):
                return v
            return FN.num(v, ctx) / 100
        if t == "bin":
            return self._binop(node[1], node[2], node[3], ctx)
        if t == "func":
            return self._call(node[1], node[2], ctx)
        return VALUE

    def _binop(self, op, a, b, ctx):
        x = FN.scalar(self._eval(a, ctx), ctx)
        if isinstance(x, Err):
            return x
        y = FN.scalar(self._eval(b, ctx), ctx)
        if isinstance(y, Err):
            return y
        if op == "&":
            return FN.text(x) + FN.text(y)
        if op in ("=", "<>", "<", ">", "<=", ">="):
            cmp = FN.compare(x, y)
            return {"=": cmp == 0, "<>": cmp != 0, "<": cmp < 0, ">": cmp > 0, "<=": cmp <= 0, ">=": cmp >= 0}[op]
        p, q = FN.num(x, ctx), FN.num(y, ctx)
        if op == "+":
            return p + q
        if op == "-":
            return p - q
        if op == "*":
            return p * q
        if op == "/":
            if q == 0:
                return FN.DIV0
            return p / q
        if op == "^":
            return FN.power(p, q)
        return VALUE

    def _call(self, name, args, ctx):
        entry = FN.FUNCS.get(name)
        if entry is None:
            return NAME
        f, mn, mx = entry
        if len(args) < mn or (mx is not None and len(args) > mx):
            return VALUE
        try:
            if name in FN.LAZY:
                return f(ctx, args)
            vals = []
            for a in args:
                v = self._eval(a, ctx)
                vals.append(v)
            return f(ctx, vals)
        except FuncError as e:
            return e.err
        except (_TooDeep, RecursionError):
            raise _TooDeep()
        except ZeroDivisionError:
            return FN.DIV0
        except (OverflowError, ValueError):
            return NUM
        except (TypeError, IndexError, AttributeError, KeyError):
            return VALUE

    # ================================================================ historial
    def begin(self, label):
        if self._tx is None:
            self._tx = {"label": label, "log": [], "depth": 0}
        self._tx["depth"] += 1

    def commit(self, sheet=None, rect=None):
        tx = self._tx
        tx["depth"] -= 1
        if tx["depth"] > 0:
            return
        self._tx = None
        if tx["log"]:
            self.undo_stack.append((tx["label"], tx["log"]))
            if len(self.undo_stack) > MAX_UNDO:
                del self.undo_stack[0]
                self.saved_pos -= 1
            self.redo_stack.clear()
        self.invalidate()
        self.changed.emit(sheet, rect)
        self.history.emit()

    def _log(self, entry):
        if self._tx is not None:
            self._tx["log"].append(entry)

    def put(self, sheet, r, c, cell):
        """Pone una celda (None o vacía = borrarla)."""
        old = sheet.cells.get((r, c))
        if cell is not None and cell.is_empty():
            cell = None
        if old == cell:
            return
        self._log(("cell", sheet, (r, c), old))
        if cell is None:
            sheet.cells.pop((r, c), None)
            sheet._extent = None
        else:
            sheet.cells[(r, c)] = cell
            if sheet._extent is not None:
                mr, mc = sheet._extent
                if r >= mr or c >= mc:
                    sheet._extent = (max(mr, r + 1), max(mc, c + 1))

    def set_attr(self, sheet, attr, value):
        self._log(("attr", sheet, attr, getattr(sheet, attr)))
        setattr(sheet, attr, value)
        sheet._extent = None

    def set_sheets(self, sheets, active=None):
        self._log(("sheets", None, None, (list(self.sheets), self.active)))
        self.sheets = sheets
        if active is not None:
            self.active = active
        self.active = max(0, min(self.active, len(self.sheets) - 1))

    def _apply_log(self, log):
        redo = []
        for kind, target, key, old in reversed(log):
            if kind == "cell":
                cur = target.cells.get(key)
                redo.append((kind, target, key, cur))
                if old is None:
                    target.cells.pop(key, None)
                else:
                    target.cells[key] = old
                target._extent = None
            elif kind == "attr":
                redo.append((kind, target, key, getattr(target, key)))
                setattr(target, key, old)
                target._extent = None
            elif kind == "sheets":
                redo.append((kind, None, None, (list(self.sheets), self.active)))
                self.sheets, self.active = list(old[0]), old[1]
            elif kind == "name":
                redo.append((kind, target, key, target.name))
                target.name = old
        redo.reverse()
        return redo

    def undo(self):
        if not self.undo_stack:
            return None
        label, log = self.undo_stack.pop()
        self.redo_stack.append((label, self._apply_log(log)))
        self.invalidate()
        self.structure.emit()
        self.changed.emit(None, None)
        self.history.emit()
        return label

    def redo(self):
        if not self.redo_stack:
            return None
        label, log = self.redo_stack.pop()
        self.undo_stack.append((label, self._apply_log(log)))
        self.invalidate()
        self.structure.emit()
        self.changed.emit(None, None)
        self.history.emit()
        return label

    # ================================================================ escribir en celdas
    def set_input(self, sheet, r, c, text):
        """Lo que el usuario escribe en una celda. Lanza F.FormulaError si la fórmula está mal."""
        cell = sheet.cells.get((r, c)) or Cell()
        if text is not None and text.startswith("=") and len(text) > 1:
            try:
                canon = F.to_canonical(text)
            except F.FormulaError:
                # como Excel: se cierran solos los paréntesis que faltan al final
                missing = _open_parens(text)
                if missing <= 0:
                    raise
                canon = F.to_canonical(text + ")" * missing)
            new = replace(cell, value=None, formula=canon)
            # formato automático: una fecha o un porcentaje si la fórmula lo da (como Excel)
            if cell.style.fmt == "General":
                fmt = self._guess_formula_format(canon, sheet)
                if fmt:
                    new = replace(new, style=replace(new.style, fmt=fmt))
        else:
            if cell.style.fmt == "@":
                v, fmt = (text or None), None
            else:
                v, fmt = parse_input(text)
            new = replace(cell, value=v, formula=None)
            if fmt and (cell.style.fmt == "General" or (fmt.startswith("dd") and "y" not in cell.style.fmt)):
                new = replace(new, style=replace(new.style, fmt=fmt))
        self.begin("Escribir")
        self.put(sheet, r, c, new)
        self.commit(sheet, (r, c, r, c))

    def _guess_formula_format(self, canon, sheet):
        m = re.match(r"=(TODAY|DATE|EDATE|EOMONTH|WORKDAY|DATEVALUE)\(", canon)
        if m:
            return "dd/mm/yyyy"
        if canon.startswith("=NOW("):
            return "dd/mm/yyyy hh:mm"
        if canon.startswith("=TIME("):
            return "hh:mm"
        # =A1+1 con A1 fecha: el resultado también es fecha
        refs = F.refs_in(canon)
        if refs and re.fullmatch(r"=[A-Z$0-9!']+\s*[+-]\s*[\d.]+", canon):
            ref = refs[0]
            s = self.sheet(ref.sheet) if ref.sheet else sheet
            src = s.cells.get((ref.r1, ref.c1)) if s else None
            if src and src.style.fmt != "General":
                return src.style.fmt
        return None

    def input_text(self, sheet, r, c):
        """Texto para editar la celda (fórmula en español o valor)."""
        from .numfmt import edit_text
        cell = sheet.cells.get((r, c))
        if cell is None:
            return ""
        if cell.formula is not None:
            return F.to_local(cell.formula)
        return edit_text(cell.value, cell.style.fmt)

    def clear(self, sheet, rect, what="contents"):
        """what: contents (valores y fórmulas), formats o all."""
        r1, c1, r2, c2 = rect
        self.begin({"contents": "Borrar", "formats": "Borrar formatos", "all": "Borrar todo"}[what])
        for (r, c), cell in list(sheet.cells.items()):
            if r1 <= r <= r2 and c1 <= c <= c2:
                if what == "all":
                    self.put(sheet, r, c, None)
                elif what == "contents":
                    self.put(sheet, r, c, replace(cell, value=None, formula=None))
                else:
                    self.put(sheet, r, c, replace(cell, style=DEFAULT_STYLE))
        if what in ("all", "formats"):
            keep = [m for m in sheet.merges if not (r1 <= m[0] and m[2] <= r2 and c1 <= m[1] and m[3] <= c2)]
            if keep != sheet.merges:
                self.set_attr(sheet, "merges", keep)
        self.commit(sheet, rect)

    def style_range(self, sheet, rect, fn, label="Formato"):
        """Aplica fn(Style) → Style a cada celda del rango (también a las vacías)."""
        r1, c1, r2, c2 = rect
        mr, mc = sheet.extent()
        # filas o columnas enteras: solo hasta lo usado
        if r2 - r1 > 5000:
            r2 = max(r1, mr - 1)
        if c2 - c1 > 500:
            c2 = max(c1, mc - 1)
        self.begin(label)
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = sheet.cells.get((r, c)) or Cell()
                st = fn(cell.style)
                if st != cell.style:
                    self.put(sheet, r, c, replace(cell, style=st))
        self.commit(sheet, rect)

    def set_borders(self, sheet, rect, kind, color="#000000", style="thin"):
        """kind: all, outline, none, top, bottom, left, right, thick_bottom."""
        r1, c1, r2, c2 = rect
        b = (style, color)

        def fn_for(r, c):
            def f(st):
                t, ri, bo, le = st.borders
                if kind == "none":
                    return replace(st, borders=(None, None, None, None))
                if kind == "all":
                    return replace(st, borders=(b, b, b, b))
                if kind == "outline":
                    return replace(st, borders=(b if r == r1 else t, b if c == c2 else ri, b if r == r2 else bo,
                                                b if c == c1 else le))
                if kind == "top" and r == r1:
                    t = b
                if kind == "bottom" and r == r2:
                    bo = b
                if kind == "thick_bottom" and r == r2:
                    bo = ("medium", color)
                if kind == "left" and c == c1:
                    le = b
                if kind == "right" and c == c2:
                    ri = b
                return replace(st, borders=(t, ri, bo, le))
            return f
        self.begin("Bordes")
        for r in range(r1, r2 + 1):
            for c in range(c1, c2 + 1):
                cell = sheet.cells.get((r, c)) or Cell()
                st = fn_for(r, c)(cell.style)
                if st != cell.style:
                    self.put(sheet, r, c, replace(cell, style=st))
        self.commit(sheet, rect)

    # ================================================================ copiar, pegar y rellenar
    def copy_block(self, sheet, rect):
        r1, c1, r2, c2 = rect
        cells = {}
        for (r, c), cell in sheet.cells.items():
            if r1 <= r <= r2 and c1 <= c <= c2:
                cells[(r - r1, c - c1)] = cell
        merges = [(m[0] - r1, m[1] - c1, m[2] - r1, m[3] - c1) for m in sheet.merges
                  if r1 <= m[0] and m[2] <= r2 and c1 <= m[1] and m[3] <= c2]
        widths = {c - c1: sheet.col_widths[c] for c in range(c1, c2 + 1) if c in sheet.col_widths}
        return {"sheet": sheet.name, "origin": (r1, c1), "size": (r2 - r1 + 1, c2 - c1 + 1), "cells": cells,
                "merges": merges, "widths": widths}

    def paste_block(self, sheet, r, c, block, mode="all", cut_from=None, tile=None):
        """Pega un bloque copiado en (r, c). mode: all, values, formats, formulas.
        tile: (filas, columnas) del destino para repetir el bloque (pegar en una selección mayor)."""
        nr, nc = block["size"]
        reps_r = max(1, (tile[0] // nr) if tile else 1)
        reps_c = max(1, (tile[1] // nc) if tile else 1)
        self.begin("Pegar")
        if cut_from is not None:
            src = self.sheet(block["sheet"])
            if src is not None:
                orr, occ = block["origin"]
                for (dr, dc) in block["cells"]:
                    self.put(src, orr + dr, occ + dc, None)
                keep = [m for m in src.merges if not (orr <= m[0] and m[2] < orr + nr and occ <= m[1] and m[3] < occ + nc)]
                if keep != src.merges:
                    self.set_attr(src, "merges", keep)
        for i in range(reps_r):
            for j in range(reps_c):
                br, bc = r + i * nr, c + j * nc
                # lo que había en el destino
                for (x, y), old in list(sheet.cells.items()):
                    if br <= x < br + nr and bc <= y < bc + nc and (x - br, y - bc) not in block["cells"]:
                        if mode == "all":
                            self.put(sheet, x, y, None)
                        elif mode in ("values", "formulas"):
                            self.put(sheet, x, y, replace(old, value=None, formula=None))
                dr, dc = br - block["origin"][0], bc - block["origin"][1]
                for (x, y), cell in block["cells"].items():
                    tr, tc = br + x, bc + y
                    cur = sheet.cells.get((tr, tc)) or Cell()
                    f = cell.formula
                    if f is not None and cut_from is None:
                        f = F.offset_formula(f, dr, dc)
                    if mode == "values":
                        v = self.value(block["sheet"], block["origin"][0] + x, block["origin"][1] + y) \
                            if cell.formula is not None else cell.value
                        if isinstance(v, Err):
                            v = None
                        new = replace(cur, value=v, formula=None)
                        if cell.style.fmt != "General" and cur.style.fmt == "General":
                            new = replace(new, style=replace(new.style, fmt=cell.style.fmt))
                    elif mode == "formats":
                        new = replace(cur, style=cell.style)
                    elif mode == "formulas":
                        new = replace(cur, value=cell.value, formula=f)
                    else:
                        new = replace(cell, formula=f)
                    self.put(sheet, tr, tc, new)
                if mode in ("all", "formats") and block["merges"]:
                    ms = [m for m in sheet.merges if not (m[0] <= br + nr - 1 and m[2] >= br and m[1] <= bc + nc - 1
                                                          and m[3] >= bc)]
                    ms += [(br + a, bc + b, br + cc, bc + d) for a, b, cc, d in block["merges"]]
                    self.set_attr(sheet, "merges", ms)
        self.commit(sheet, None)

    def _shift_extras(self, sheet, axis, at, count, mv):
        """Mueve gráficos, reglas, listas, notas y filtro al insertar o borrar filas o columnas."""
        def rect(rc):
            r1, c1, r2, c2 = rc
            lo, hi = (r1, r2) if axis == 0 else (c1, c2)
            if count > 0:
                nlo = lo + count if lo >= at else lo
                nhi = hi + count if hi >= at else hi
            else:
                keep = [mv(i) for i in range(lo, hi + 1) if mv(i) is not None]
                if not keep:
                    return None
                nlo, nhi = min(keep), max(keep)
            return (nlo, c1, nhi, c2) if axis == 0 else (r1, nlo, r2, nhi)

        def pos(rc):
            r, c = rc
            k = mv(r if axis == 0 else c)
            if k is None:
                k = at
            return (k, c) if axis == 0 else (r, k)
        if sheet.charts:
            out = []
            for ch in sheet.charts:
                nr = rect(ch["ref"])
                if nr is not None:
                    out.append(dict(ch, ref=nr, anchor=pos(ch["anchor"])))
            self.set_attr(sheet, "charts", out)
        for attr in ("cond", "lists"):
            items = getattr(sheet, attr)
            if items:
                out = []
                for it in items:
                    nr = rect(it["rect"])
                    if nr is not None:
                        out.append(dict(it, rect=nr))
                self.set_attr(sheet, attr, out)
        if sheet.notes:
            out = {}
            for (r, c), t in sheet.notes.items():
                k = mv(r if axis == 0 else c)
                if k is not None:
                    out[(k, c) if axis == 0 else (r, k)] = t
            self.set_attr(sheet, "notes", out)
        if sheet.filter:
            nr = rect(sheet.filter["rect"])
            if nr is None:
                self.set_attr(sheet, "filter", None)
            else:
                crit = sheet.filter["crit"]
                if axis == 1:
                    crit = {mv(k): v for k, v in crit.items() if mv(k) is not None}
                self.set_attr(sheet, "filter", {"rect": nr, "crit": crit})

    def paste_values_grid(self, sheet, r, c, rows):
        """Pega texto de otro programa (filas de celdas en texto)."""
        self.begin("Pegar")
        for i, row in enumerate(rows):
            for j, t in enumerate(row):
                cell = sheet.cells.get((r + i, c + j)) or Cell()
                if t.startswith("=") and len(t) > 1:
                    try:
                        canon = F.to_canonical(t)
                    except F.FormulaError:
                        try:     # fórmula de un Excel en inglés
                            canon = "=" + F._join(F.tokenize(t[1:], "en"), "en")
                            F.parse(F.tokenize(canon[1:], "en"))
                        except F.FormulaError:
                            canon = None
                    if canon:
                        self.put(sheet, r + i, c + j, replace(cell, value=None, formula=canon))
                        continue
                v, fmt = parse_input(t)
                new = replace(cell, value=v, formula=None)
                if fmt and cell.style.fmt == "General":
                    new = replace(new, style=replace(new.style, fmt=fmt))
                self.put(sheet, r + i, c + j, new)
        self.commit(sheet, None)

    def fill(self, sheet, src, dst):
        """Rellena dst (que contiene a src y se extiende en una dirección) a partir de src, como el controlador
        de relleno de Excel: series de números, fechas, textos con número, meses y días; fórmulas ajustadas."""
        r1, c1, r2, c2 = src
        d1, e1, d2, e2 = dst
        self.begin("Rellenar")
        if d2 > r2 or d1 < r1:          # hacia abajo o arriba
            down = d2 > r2
            for c in range(c1, c2 + 1):
                seq = [(r, sheet.cells.get((r, c))) for r in range(r1, r2 + 1)]
                targets = range(r2 + 1, d2 + 1) if down else range(r1 - 1, d1 - 1, -1)
                self._fill_line(sheet, seq, targets, lambda t, c=c: (t, c), axis=0, forward=down)
        else:
            right = e2 > c2
            for r in range(r1, r2 + 1):
                seq = [(c, sheet.cells.get((r, c))) for c in range(c1, c2 + 1)]
                targets = range(c2 + 1, e2 + 1) if right else range(c1 - 1, e1 - 1, -1)
                self._fill_line(sheet, seq, targets, lambda t, r=r: (r, t), axis=1, forward=right)
        self.commit(sheet, None)

    def _fill_line(self, sheet, seq, targets, pos, axis, forward):
        n = len(seq)
        cells = [cl for _, cl in seq]
        series = _series(cells, forward)
        for k, t in enumerate(targets):
            i = k % n if forward else (n - 1 - (k % n))
            src_idx, cell = seq[i]
            tr, tc = pos(t)
            if cell is None:
                self.put(sheet, tr, tc, None)
                continue
            if cell.formula is not None:
                d = t - src_idx
                f = F.offset_formula(cell.formula, d if axis == 0 else 0, d if axis == 1 else 0)
                self.put(sheet, tr, tc, replace(cell, formula=f))
            elif series is not None:
                self.put(sheet, tr, tc, replace(cell, value=series(k + 1)))
            else:
                self.put(sheet, tr, tc, cell)

    # ================================================================ filas y columnas
    def insert(self, sheet, axis, at, count=1):
        """Inserta (count > 0) o borra (count < 0) filas (axis=0) o columnas (axis=1) desde `at`."""
        label = ("Insertar " if count > 0 else "Eliminar ") + ("filas" if axis == 0 else "columnas")
        self.begin(label)
        lo_del = at - count if count < 0 else None

        def mv(i):
            if count > 0:
                return i + count if i >= at else i
            if i >= lo_del:
                return i + count
            if i >= at:
                return None
            return i
        new = {}
        for (r, c), cell in sheet.cells.items():
            k = r if axis == 0 else c
            nk = mv(k)
            if nk is None:
                continue
            new[(nk, c) if axis == 0 else (r, nk)] = cell
        # fórmulas de todas las hojas
        for s in self.sheets:
            src = new if s is sheet else s.cells
            changed = {}
            for key, cell in src.items():
                if cell.formula is not None:
                    f = F.shift_formula(cell.formula, s.name, sheet.name, axis, at, count)
                    if f != cell.formula:
                        changed[key] = replace(cell, formula=f)
            if s is sheet:
                new.update(changed)
            else:
                for (r, c), cell in changed.items():
                    self.put(s, r, c, cell)
        self.set_attr(sheet, "cells", new)
        sizes = "row_heights" if axis == 0 else "col_widths"
        self.set_attr(sheet, sizes, {mv(k): v for k, v in getattr(sheet, sizes).items() if mv(k) is not None})
        hidden = "hidden_rows" if axis == 0 else "hidden_cols"
        self.set_attr(sheet, hidden, frozenset(mv(k) for k in getattr(sheet, hidden) if mv(k) is not None))
        ms = []
        for (a, b, c_, d) in sheet.merges:
            lo, hi = (a, c_) if axis == 0 else (b, d)
            nlo, nhi = mv(lo), mv(hi)
            if count < 0:
                if nlo is None and nhi is None:
                    continue
                nlo = at if nlo is None else nlo
                nhi = at - 1 if nhi is None else nhi
            elif lo < at <= hi:          # insertar dentro de una combinación: se agranda
                nlo, nhi = lo, hi + count
            if nhi < nlo:
                continue
            m = (nlo, b, nhi, d) if axis == 0 else (a, nlo, c_, nhi)
            if m[0] != m[2] or m[1] != m[3]:
                ms.append(m)
        self.set_attr(sheet, "merges", ms)
        self._shift_extras(sheet, axis, at, count, mv)
        self.commit(sheet, None)

    def set_sizes(self, sheet, axis, indexes, px):
        attr = "row_heights" if axis == 0 else "col_widths"
        d = dict(getattr(sheet, attr))
        for i in indexes:
            if px is None:
                d.pop(i, None)
            else:
                d[i] = int(px)
        self.begin("Tamaño")
        self.set_attr(sheet, attr, d)
        self.commit(sheet, None)

    def set_hidden(self, sheet, axis, indexes, hidden):
        attr = "hidden_rows" if axis == 0 else "hidden_cols"
        cur = set(getattr(sheet, attr))
        if hidden:
            cur |= set(indexes)
        else:
            cur -= set(indexes)
        self.begin("Ocultar" if hidden else "Mostrar")
        self.set_attr(sheet, attr, frozenset(cur))
        self.commit(sheet, None)

    def merge(self, sheet, rect, on=True):
        r1, c1, r2, c2 = rect
        ms = [m for m in sheet.merges if not (m[0] <= r2 and m[2] >= r1 and m[1] <= c2 and m[3] >= c1)]
        self.begin("Combinar" if on else "Separar")
        if on and (r1 != r2 or c1 != c2):
            ms.append(rect)
            # como Excel: se queda el valor de arriba a la izquierda y se centra
            for (r, c), cell in list(sheet.cells.items()):
                if r1 <= r <= r2 and c1 <= c <= c2 and (r, c) != (r1, c1):
                    self.put(sheet, r, c, replace(cell, value=None, formula=None))
            first = sheet.cells.get((r1, c1)) or Cell()
            if first.style.halign is None:
                self.put(sheet, r1, c1, replace(first, style=replace(first.style, halign="center")))
        self.set_attr(sheet, "merges", ms)
        self.commit(sheet, None)

    def set_freeze(self, sheet, pos):
        self.begin("Inmovilizar")
        self.set_attr(sheet, "freeze", pos)
        self.commit(sheet, None)

    # ================================================================ ordenar
    def sort(self, sheet, rect, keys, header=False):
        """keys: [(columna, ascendente)] por orden de prioridad."""
        r1, c1, r2, c2 = rect
        if header:
            r1 += 1
        if r2 <= r1:
            return
        rows = list(range(r1, r2 + 1))

        def keyfn(r):
            out = []
            for col, asc in keys:
                v = self.value(sheet, r, col)
                out.append(_SortKey(v, asc))
            return out
        order = sorted(rows, key=keyfn)
        if order == rows:
            return
        self.begin("Ordenar")
        old = {(r, c): sheet.cells.get((r, c)) for r in rows for c in range(c1, c2 + 1)}
        for new_r, src_r in zip(rows, order):
            for c in range(c1, c2 + 1):
                cell = old[(src_r, c)]
                if cell is not None and cell.formula is not None:
                    cell = replace(cell, formula=F.offset_formula(cell.formula, new_r - src_r, 0))
                self.put(sheet, new_r, c, cell)
        self.commit(sheet, rect)

    # ================================================================ hojas
    def add_sheet(self, name=None, index=None):
        s = Sheet(name or self.unique_name())
        sheets = list(self.sheets)
        idx = len(sheets) if index is None else index
        sheets.insert(idx, s)
        self.begin("Nueva hoja")
        self.set_sheets(sheets, idx)
        self.commit()
        self.structure.emit()
        return s

    def remove_sheet(self, idx):
        if len(self.sheets) <= 1:
            return
        sheets = list(self.sheets)
        del sheets[idx]
        self.begin("Eliminar hoja")
        self.set_sheets(sheets, min(idx, len(sheets) - 1))
        self.commit()
        self.structure.emit()

    def rename_sheet(self, idx, new):
        s = self.sheets[idx]
        old = s.name
        if new == old:
            return
        self.begin("Cambiar nombre")
        self._log(("name", s, None, old))
        s.name = new
        for sh in self.sheets:
            for (r, c), cell in list(sh.cells.items()):
                if cell.formula is not None and old.lower() in cell.formula.lower():
                    f = F.rename_sheet_in(cell.formula, old, new)
                    if f != cell.formula:
                        self.put(sh, r, c, replace(cell, formula=f))
        self.commit()
        self.structure.emit()

    def move_sheet(self, frm, to):
        sheets = list(self.sheets)
        s = sheets.pop(frm)
        sheets.insert(to, s)
        self.begin("Mover hoja")
        self.set_sheets(sheets, to)
        self.commit()
        self.structure.emit()

    def duplicate_sheet(self, idx):
        src = self.sheets[idx]
        base = re.sub(r" \(\d+\)$", "", src.name)
        n = 2
        names = {x.lower() for x in self.names()}
        while f"{base} ({n})".lower() in names:
            n += 1
        s = Sheet(f"{base} ({n})")
        s.cells = dict(src.cells)
        s.col_widths, s.row_heights = dict(src.col_widths), dict(src.row_heights)
        s.merges = list(src.merges)
        s.hidden_rows, s.hidden_cols, s.freeze = src.hidden_rows, src.hidden_cols, src.freeze
        s.charts = [dict(ch) for ch in src.charts]
        s.cond = [dict(x) for x in src.cond]
        s.lists = [dict(x) for x in src.lists]
        s.notes = dict(src.notes)
        s.filter = dict(src.filter) if src.filter else None
        s.zoom = src.zoom
        sheets = list(self.sheets)
        sheets.insert(idx + 1, s)
        self.begin("Duplicar hoja")
        self.set_sheets(sheets, idx + 1)
        self.commit()
        self.structure.emit()
        return s

    # ================================================================ buscar
    def find_all(self, sheet, text, match_case=False, whole=False, in_formulas=True):
        out = []
        t = text if match_case else text.lower()
        for (r, c) in sorted(sheet.cells, key=lambda k: (k[0], k[1])):
            cell = sheet.cells[(r, c)]
            if in_formulas and cell.formula is not None:
                s = F.to_local(cell.formula)
            else:
                from .numfmt import format_value
                s = format_value(self.value(sheet, r, c), cell.style.fmt)[0]
            s2 = s if match_case else s.lower()
            if (s2 == t) if whole else (t in s2):
                out.append((r, c))
        return out

    def replace_in(self, sheet, cells, old, new, match_case=False):
        flags = 0 if match_case else re.I
        pat = re.compile(re.escape(old), flags)
        self.begin("Reemplazar")
        n = 0
        for (r, c) in cells:
            cell = sheet.cells.get((r, c))
            if cell is None:
                continue
            if cell.formula is not None:
                src = F.to_local(cell.formula)
                rep = pat.sub(lambda m: new, src)
                if rep != src:
                    try:
                        self.put(sheet, r, c, replace(cell, formula=F.to_canonical(rep)))
                        n += 1
                    except F.FormulaError:
                        pass
            elif isinstance(cell.value, str):
                rep = pat.sub(lambda m: new, cell.value)
                if rep != cell.value:
                    v, _ = parse_input(rep)
                    self.put(sheet, r, c, replace(cell, value=v))
                    n += 1
        self.commit(sheet, None)
        return n


_MISSING = object()


def _open_parens(text):
    """Paréntesis abiertos sin cerrar (sin contar los que van dentro de un texto entre comillas)."""
    depth, in_str = 0, False
    for ch in text:
        if ch == '"':
            in_str = not in_str
        elif not in_str:
            depth += (ch == "(") - (ch == ")")
    return depth if not in_str else 0


def _normalize(v):
    if isinstance(v, bool) or v is None or isinstance(v, (str, Err, Range)):
        return v
    if isinstance(v, int):
        return float(v)
    if isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            return NUM
        return v
    return VALUE


class _SortKey:
    """Orden como Excel: números < textos < booleanos < errores; vacías siempre al final."""
    __slots__ = ("k", "asc", "empty")

    def __init__(self, v, asc):
        self.asc = asc
        self.empty = v is None or v == ""
        if isinstance(v, bool):
            self.k = (2, int(v))
        elif isinstance(v, float):
            self.k = (0, v)
        elif isinstance(v, Err):
            self.k = (3, v.code)
        elif v is None:
            self.k = (4, 0)
        else:
            self.k = (1, str(v).lower())

    def __lt__(self, other):
        if self.empty != other.empty:
            return other.empty
        if self.empty:
            return False
        return self.k < other.k if self.asc else self.k > other.k

    def __eq__(self, other):
        return self.k == other.k


# ================================================================ series para rellenar
_MONTHS = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
           "noviembre", "diciembre"]
_MONTHS3 = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sep", "oct", "nov", "dic"]
_DAYS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
_DAYS3 = ["lun", "mar", "mié", "jue", "vie", "sáb", "dom"]
_LISTS = [_MONTHS, _MONTHS3, _DAYS, _DAYS3]


def _case_like(word, model):
    if model.isupper():
        return word.upper()
    if model[:1].isupper():
        return word.capitalize()
    return word


def _series(cells, forward=True):
    """Función k → valor k-ésimo después (o antes) del bloque, o None (copiar sin más)."""
    vals = [c.value if c is not None and c.formula is None else None for c in cells]
    if any(c is not None and c.formula is not None for c in cells) or all(v is None for v in vals):
        return None
    n = len(vals)
    # números (y fechas): progresión lineal; un solo número se copia, salvo fechas (+1 día)
    if all(isinstance(v, float) and not isinstance(v, bool) for v in vals):
        is_date = cells[0].style.fmt not in ("General",) and _looks_date(cells[0].style.fmt)
        if n == 1:
            if not is_date:
                return None
            step = 1.0
        else:
            xs = list(range(n))
            mx, my = sum(xs) / n, sum(vals) / n
            den = sum((x - mx) ** 2 for x in xs)
            step = sum((x - mx) * (y - my) for x, y in zip(xs, vals)) / den
        last, first = vals[-1], vals[0]
        return (lambda k: last + step * k) if forward else (lambda k: first - step * k)
    # listas conocidas (meses, días)
    if all(isinstance(v, str) for v in vals):
        for lst in _LISTS:
            idx = [lst.index(v.lower()) if v.lower() in lst else None for v in vals]
            if None not in idx:
                step = (idx[-1] - idx[-2]) if n > 1 else 1
                step = step or 1
                base, model = (idx[-1], vals[-1]) if forward else (idx[0], vals[0])
                return lambda k: _case_like(lst[(base + (step if forward else -step) * k) % len(lst)], model)
        # texto con número al final: «Tema 1» → «Tema 2»
        ms = [re.match(r"^(.*?)(\d+)$", v) for v in vals]
        if all(ms) and len({m.group(1) for m in ms}) == 1:
            nums = [int(m.group(2)) for m in ms]
            step = (nums[-1] - nums[-2]) if n > 1 else 1
            pre = ms[0].group(1)
            width = len(ms[-1].group(2)) if ms[-1].group(2).startswith("0") else 0
            base = nums[-1] if forward else nums[0]
            sgn = 1 if forward else -1
            return lambda k: f"{pre}{max(0, base + sgn * step * k):0{width}d}"
    return None


def _looks_date(fmt):
    from .numfmt import is_date_format
    return is_date_format(fmt)


__all__ = ["Workbook", "Sheet", "Cell", "Style", "DEFAULT_STYLE", "field"]
