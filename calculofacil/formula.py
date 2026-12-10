"""Fórmulas: lectura (tokens y árbol), traducción español ↔ formato de Excel y desplazamiento de referencias.

Dentro del programa las fórmulas se guardan como en el archivo .xlsx («canónicas»: nombres en inglés, «,» entre
argumentos y «.» decimal: =SUM(A1:A3,2.5)). Al usuario se le muestran como en el Excel en español:
=SUMA(A1:A3;2,5). Se aceptan los nombres en inglés también al escribir.
"""
import re
from dataclasses import dataclass, replace

from .functions import EN_TO_ES, ERR_ES, ES_TO_EN

MAX_ROWS = 1048576
MAX_COLS = 16384

ERRORS_EN = list(ERR_ES)
ERRORS_ES = list(ERR_ES.values())
ERR_TO_ES = dict(ERR_ES)
ERR_TO_EN = {v: k for k, v in ERR_ES.items()}
BOOL_ES = {"TRUE": "VERDADERO", "FALSE": "FALSO"}
BOOL_EN = {"VERDADERO": "TRUE", "FALSO": "FALSE", "TRUE": "TRUE", "FALSE": "FALSE"}


class FormulaError(Exception):
    pass


# ================================================================ referencias
def col_name(c):
    """0 → A, 25 → Z, 26 → AA."""
    s = ""
    c += 1
    while c:
        c, r = divmod(c - 1, 26)
        s = chr(65 + r) + s
    return s


def col_index(name):
    n = 0
    for ch in name.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1


def cell_name(r, c):
    return f"{col_name(c)}{r + 1}"


@dataclass(frozen=True)
class Ref:
    """Referencia a una celda o rango (filas y columnas desde 0). kind: cell, range, cols, rows."""
    sheet: object        # nombre de la hoja o None (la misma)
    r1: int
    c1: int
    r2: int
    c2: int
    ar1: bool = False    # $ en fila/columna
    ac1: bool = False
    ar2: bool = False
    ac2: bool = False
    kind: str = "cell"

    def text(self):
        def cell(r, c, ar, ac):
            return f"{'$' if ac else ''}{col_name(c)}{'$' if ar else ''}{r + 1}"
        if self.kind == "cell":
            body = cell(self.r1, self.c1, self.ar1, self.ac1)
        elif self.kind == "range":
            body = cell(self.r1, self.c1, self.ar1, self.ac1) + ":" + cell(self.r2, self.c2, self.ar2, self.ac2)
        elif self.kind == "cols":
            body = f"{'$' if self.ac1 else ''}{col_name(self.c1)}:{'$' if self.ac2 else ''}{col_name(self.c2)}"
        else:
            body = f"{'$' if self.ar1 else ''}{self.r1 + 1}:{'$' if self.ar2 else ''}{self.r2 + 1}"
        return (quote_sheet(self.sheet) + "!" if self.sheet else "") + body

    def bounds(self):
        if self.kind == "cols":
            return 0, min(self.c1, self.c2), MAX_ROWS - 1, max(self.c1, self.c2)
        if self.kind == "rows":
            return min(self.r1, self.r2), 0, max(self.r1, self.r2), MAX_COLS - 1
        return min(self.r1, self.r2), min(self.c1, self.c2), max(self.r1, self.r2), max(self.c1, self.c2)


def quote_sheet(name):
    if re.fullmatch(r"[A-Za-z_À-ÿ][A-Za-z0-9_À-ÿ.]*", name) and not re.fullmatch(r"[A-Za-z]{1,3}\d+", name):
        return name
    return "'" + name.replace("'", "''") + "'"


_CELL = r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)"
_RE_CELL = re.compile(_CELL + r"$")
_RE_RANGE = re.compile(_CELL + ":" + _CELL + r"$")
_RE_COLS = re.compile(r"(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})$")
_RE_ROWS = re.compile(r"(\$?)(\d+):(\$?)(\d+)$")


def parse_ref(text, sheet=None):
    """Texto (sin hoja) → Ref, o None si no es una referencia válida."""
    m = _RE_CELL.match(text)
    if m:
        c, r = col_index(m.group(2)), int(m.group(4)) - 1
        if c < MAX_COLS and 0 <= r < MAX_ROWS:
            return Ref(sheet, r, c, r, c, bool(m.group(3)), bool(m.group(1)), bool(m.group(3)), bool(m.group(1)))
        return None
    m = _RE_RANGE.match(text)
    if m:
        c1, r1 = col_index(m.group(2)), int(m.group(4)) - 1
        c2, r2 = col_index(m.group(6)), int(m.group(8)) - 1
        if max(c1, c2) < MAX_COLS and 0 <= min(r1, r2) and max(r1, r2) < MAX_ROWS:
            return Ref(sheet, r1, c1, r2, c2, bool(m.group(3)), bool(m.group(1)), bool(m.group(7)), bool(m.group(5)),
                       "range")
        return None
    m = _RE_COLS.match(text)
    if m:
        c1, c2 = col_index(m.group(2)), col_index(m.group(4))
        if max(c1, c2) < MAX_COLS:
            return Ref(sheet, 0, c1, MAX_ROWS - 1, c2, False, bool(m.group(1)), False, bool(m.group(3)), "cols")
        return None
    m = _RE_ROWS.match(text)
    if m:
        r1, r2 = int(m.group(2)) - 1, int(m.group(4)) - 1
        if 0 <= min(r1, r2) and max(r1, r2) < MAX_ROWS:
            return Ref(sheet, r1, 0, r2, MAX_COLS - 1, bool(m.group(1)), False, bool(m.group(3)), False, "rows")
    return None


def parse_address(text):
    """«B3», «A1:C4» o «Hoja 2!A1» (lo que se escribe en el cuadro de nombre) → Ref o None."""
    text = text.strip()
    sheet = None
    if "!" in text:
        s, text = text.rsplit("!", 1)
        sheet = s[1:-1].replace("''", "'") if s.startswith("'") and s.endswith("'") else s
    return parse_ref(text.replace(" ", ""), sheet)


# ================================================================ tokens
@dataclass
class Tok:
    type: str     # num str bool err ref func name op lp rp sep ws
    text: str     # texto tal cual en la fórmula
    value: object = None


_RE_WS = re.compile(r"\s+")
_RE_NUM = {"en": re.compile(r"\d+(\.\d*)?([eE][+-]?\d+)?|\.\d+([eE][+-]?\d+)?"),
           "es": re.compile(r"\d+(,\d*)?([eE][+-]?\d+)?|,\d+([eE][+-]?\d+)?")}
_RE_IDENT = re.compile(r"[A-Za-z_À-ÿ\\][A-Za-z0-9_.À-ÿ]*")
_RE_REFBODY = re.compile(r"\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|"
                         r"\$?\d+:\$?\d+")
_ERRS = sorted(ERRORS_EN + ERRORS_ES, key=len, reverse=True)
_OPS = ["<=", ">=", "<>", "+", "-", "*", "/", "^", "&", "=", "<", ">", "%"]


def tokenize(text, loc="en"):
    """Tokens de una fórmula (sin el «=» inicial). loc: «en» (canónica) o «es» (como la escribe el usuario)."""
    sep = "," if loc == "en" else ";"
    toks = []
    i, n = 0, len(text)
    while i < n:
        ch = text[i]
        m = _RE_WS.match(text, i)
        if m:
            toks.append(Tok("ws", m.group()))
            i = m.end()
            continue
        if ch == '"':
            j = i + 1
            buf = []
            while True:
                if j >= n:
                    raise FormulaError("Falta cerrar unas comillas.")
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        buf.append('"')
                        j += 2
                        continue
                    break
                buf.append(text[j])
                j += 1
            toks.append(Tok("str", text[i:j + 1], "".join(buf)))
            i = j + 1
            continue
        if ch == "#":
            e = next((e for e in _ERRS if text.startswith(e, i) or text[i:i + len(e)].upper() == e), None)
            if not e:
                raise FormulaError("Error desconocido.")
            toks.append(Tok("err", text[i:i + len(e)], ERR_TO_EN.get(e.upper(), e.upper())))
            i += len(e)
            continue
        if ch == "'":       # 'Hoja con espacios'!A1
            j = i + 1
            buf = []
            while True:
                if j >= n:
                    raise FormulaError("Falta cerrar el nombre de la hoja.")
                if text[j] == "'":
                    if j + 1 < n and text[j + 1] == "'":
                        buf.append("'")
                        j += 2
                        continue
                    break
                buf.append(text[j])
                j += 1
            if j + 1 >= n or text[j + 1] != "!":
                raise FormulaError("Después del nombre de la hoja va «!».")
            m = _RE_REFBODY.match(text, j + 2)
            ref = parse_ref(m.group(), "".join(buf)) if m else None
            if not ref:
                toks.append(Tok("err", text[i:(m.end() if m else j + 2)], "#REF!"))
                i = m.end() if m else j + 2
                continue
            toks.append(Tok("ref", text[i:m.end()], ref))
            i = m.end()
            continue
        if ch in "()":
            toks.append(Tok("lp" if ch == "(" else "rp", ch))
            i += 1
            continue
        if ch == sep:
            toks.append(Tok("sep", ch))
            i += 1
            continue
        if ch.isdigit() or (ch == ("." if loc == "en" else ",") and i + 1 < n and text[i + 1].isdigit()):
            # 1:3 (filas) antes que el número
            mr = re.compile(r"\$?\d+:\$?\d+").match(text, i)
            if mr and parse_ref(mr.group()):
                toks.append(Tok("ref", mr.group(), parse_ref(mr.group())))
                i = mr.end()
                continue
            m = _RE_NUM[loc].match(text, i)
            t = m.group()
            toks.append(Tok("num", t, float(t.replace(",", "."))))
            i = m.end()
            continue
        if ch == "$" or ch.isalpha() or ch in "_\\":
            # referencia (con o sin hoja), función, booleano o nombre
            m = _RE_REFBODY.match(text, i)
            mi = _RE_IDENT.match(text, i) if ch != "$" else None
            if mi and mi.end() < n and text[mi.end()] == "!":       # Hoja!A1
                m2 = _RE_REFBODY.match(text, mi.end() + 1)
                ref = parse_ref(m2.group(), mi.group()) if m2 else None
                if not ref:
                    toks.append(Tok("err", text[i:(m2.end() if m2 else mi.end() + 1)], "#REF!"))
                    i = m2.end() if m2 else mi.end() + 1
                    continue
                toks.append(Tok("ref", text[i:m2.end()], ref))
                i = m2.end()
                continue
            if mi and mi.end() < n and text[mi.end()] == "(":       # función
                toks.append(Tok("func", mi.group(), mi.group().upper()))
                i = mi.end()
                continue
            if m and (not mi or m.end() >= mi.end()):
                ref = parse_ref(m.group())
                if ref:
                    toks.append(Tok("ref", m.group(), ref))
                    i = m.end()
                    continue
            if mi:
                up = mi.group().upper()
                if up in BOOL_EN:
                    toks.append(Tok("bool", mi.group(), BOOL_EN[up] == "TRUE"))
                else:
                    toks.append(Tok("name", mi.group(), up))
                i = mi.end()
                continue
            raise FormulaError(f"No se entiende «{text[i:i + 10]}».")
        op = next((o for o in _OPS if text.startswith(o, i)), None)
        if op:
            toks.append(Tok("op", op))
            i += len(op)
            continue
        if ch == "{":
            raise FormulaError("Las matrices entre llaves todavía no se admiten.")
        raise FormulaError(f"Carácter no válido: «{ch}».")
    return toks


# ================================================================ traducción
def _join(toks, loc):
    out = []
    for t in toks:
        if t.type == "num":
            v = t.text
            out.append(v.replace(",", ".") if loc == "en" else v.replace(".", ","))
        elif t.type == "sep":
            out.append("," if loc == "en" else ";")
        elif t.type == "func":
            name = t.value
            if loc == "en":
                out.append(ES_TO_EN.get(name, name))
            else:
                out.append(EN_TO_ES.get(name, name))
        elif t.type == "bool":
            out.append(("TRUE" if t.value else "FALSE") if loc == "en" else ("VERDADERO" if t.value else "FALSO"))
        elif t.type == "err":
            out.append(t.value if loc == "en" else ERR_TO_ES.get(t.value, t.value))
        elif t.type == "ref":
            out.append(t.value.text())
        else:
            out.append(t.text)
    return "".join(out)


def to_canonical(user_formula):
    """«=SUMA(A1;2,5)» → «=SUM(A1,2.5)». Lanza FormulaError si no se entiende."""
    body = user_formula[1:] if user_formula.startswith("=") else user_formula
    toks = tokenize(body, "es")
    parse(toks)         # comprueba que está bien escrita
    return "=" + _join(toks, "en")


def to_local(canonical):
    """«=SUM(A1,2.5)» → «=SUMA(A1;2,5)»."""
    try:
        return "=" + _join(tokenize(canonical[1:], "en"), "es")
    except FormulaError:
        return canonical


# ================================================================ árbol
_BIN_PREC = {"=": 1, "<>": 1, "<": 1, ">": 1, "<=": 1, ">=": 1, "&": 2, "+": 3, "-": 3, "*": 4, "/": 4, "^": 5}


class _Parser:
    def __init__(self, toks):
        self.t = [t for t in toks if t.type != "ws"]
        self.i = 0

    def peek(self):
        return self.t[self.i] if self.i < len(self.t) else None

    def next(self):
        t = self.peek()
        self.i += 1
        return t

    def parse(self):
        if not self.t:
            raise FormulaError("La fórmula está vacía.")
        node = self.expr(0)
        if self.peek() is not None:
            raise FormulaError(f"Sobra «{self.peek().text}».")
        return node

    def expr(self, min_prec):
        left = self.unary()
        while True:
            t = self.peek()
            if t is None or t.type != "op" or t.text not in _BIN_PREC:
                break
            prec = _BIN_PREC[t.text]
            if prec < min_prec:
                break
            self.next()
            # ^ es asociativo por la izquierda en Excel
            right = self.expr(prec + 1)
            left = ("bin", t.text, left, right)
        return left

    def unary(self):
        t = self.peek()
        if t is not None and t.type == "op" and t.text in "+-":
            self.next()
            x = self.unary()
            return ("neg", x) if t.text == "-" else x
        return self.postfix()

    def postfix(self):
        node = self.primary()
        while self.peek() is not None and self.peek().type == "op" and self.peek().text == "%":
            self.next()
            node = ("pct", node)
        return node

    def primary(self):
        t = self.next()
        if t is None:
            raise FormulaError("La fórmula está incompleta.")
        if t.type == "num":
            return ("num", t.value)
        if t.type == "str":
            return ("str", t.value)
        if t.type == "bool":
            return ("bool", t.value)
        if t.type == "err":
            return ("err", t.value)
        if t.type == "ref":
            return ("ref", t.value)
        if t.type == "name":
            return ("name", t.value)
        if t.type == "lp":
            node = self.expr(0)
            if not self.peek() or self.next().type != "rp":
                raise FormulaError("Falta cerrar un paréntesis.")
            return node
        if t.type == "func":
            self.next()     # (
            name = ES_TO_EN.get(t.value, t.value)
            args = []
            if self.peek() is not None and self.peek().type == "rp":
                self.next()
                return ("func", name, args)
            while True:
                p = self.peek()
                if p is None:
                    raise FormulaError("Falta cerrar un paréntesis.")
                if p.type in ("sep", "rp"):
                    args.append(("empty",))
                else:
                    args.append(self.expr(0))
                p = self.next()
                if p is None:
                    raise FormulaError("Falta cerrar un paréntesis.")
                if p.type == "rp":
                    break
                if p.type != "sep":
                    raise FormulaError(f"Se esperaba «;» o «)» y hay «{p.text}».")
            return ("func", name, args)
        raise FormulaError(f"No se esperaba «{t.text}».")


def parse(toks):
    return _Parser(toks).parse()


_cache = {}


def compile_formula(canonical):
    """Árbol de una fórmula canónica (con caché). Si está mal, devuelve un nodo de error."""
    node = _cache.get(canonical)
    if node is None:
        try:
            node = parse(tokenize(canonical[1:], "en"))
        except FormulaError:
            node = ("err", "#NAME?")
        if len(_cache) > 50000:
            _cache.clear()
        _cache[canonical] = node
    return node


def refs_in(canonical):
    """Referencias de una fórmula canónica."""
    try:
        return [t.value for t in tokenize(canonical[1:], "en") if t.type == "ref"]
    except FormulaError:
        return []


# ================================================================ mover referencias
def map_refs(canonical, fn):
    """Aplica fn(Ref) → Ref | None a cada referencia; None la convierte en #REF!."""
    try:
        toks = tokenize(canonical[1:], "en")
    except FormulaError:
        return canonical
    for t in toks:
        if t.type == "ref":
            new = fn(t.value)
            if new is None:
                t.type, t.value = "err", "#REF!"
            else:
                t.value = new
    return "=" + _join(toks, "en")


def offset_formula(canonical, dr, dc):
    """Al copiar una fórmula dr filas y dc columnas más allá: mueve las referencias relativas."""
    def fn(ref):
        r1 = ref.r1 if ref.ar1 or ref.kind == "cols" else ref.r1 + dr
        r2 = ref.r2 if ref.ar2 or ref.kind == "cols" else ref.r2 + dr
        c1 = ref.c1 if ref.ac1 or ref.kind == "rows" else ref.c1 + dc
        c2 = ref.c2 if ref.ac2 or ref.kind == "rows" else ref.c2 + dc
        if min(r1, r2, c1, c2) < 0 or max(r1, r2) >= MAX_ROWS or max(c1, c2) >= MAX_COLS:
            return None
        return replace(ref, r1=r1, r2=r2, c1=c1, c2=c2)
    return map_refs(canonical, fn)


def shift_formula(canonical, formula_sheet, target_sheet, axis, at, count):
    """Al insertar (count > 0) o borrar (count < 0) filas (axis=0) o columnas (axis=1) en target_sheet desde
    `at`: ajusta las referencias de una fórmula que está en formula_sheet."""
    def move(i):
        if count > 0:
            return i + count if i >= at else i
        if i >= at - count:
            return i + count
        if i >= at:
            return None
        return i

    def fn(ref):
        if (ref.sheet or formula_sheet) != target_sheet:
            return ref
        if axis == 0:
            if ref.kind == "cols":
                return ref
            a, b = ref.r1, ref.r2
        else:
            if ref.kind == "rows":
                return ref
            a, b = ref.c1, ref.c2
        lo, hi = min(a, b), max(a, b)
        if ref.kind == "cell":
            n = move(lo)
            if n is None:
                return None
            na = nb = n
        else:
            nlo, nhi = move(lo), move(hi)
            if count < 0:
                # un rango que pierde filas se encoge; si las pierde todas, #REF!
                if nlo is None and nhi is None:
                    return None
                if nlo is None:
                    nlo = at
                if nhi is None:
                    nhi = at - 1
                if nhi < nlo:
                    return None
            na, nb = (nlo, nhi) if a <= b else (nhi, nlo)
        if axis == 0:
            return replace(ref, r1=na, r2=nb)
        return replace(ref, c1=na, c2=nb)
    return map_refs(canonical, fn)


def rename_sheet_in(canonical, old, new):
    def fn(ref):
        return replace(ref, sheet=new) if ref.sheet == old else ref
    return map_refs(canonical, fn)
