"""Funciones de las fórmulas (con su nombre en español y en inglés) y los tipos de valores.

Valores: float, str, bool, None (celda vacía), Err (error) y Range (un rango de celdas sin leer todavía).
Las funciones de LAZY reciben los argumentos sin calcular (nodos) y los calculan con ctx.ev(nodo).
"""
import datetime as _dt
import math
import random
import re
import statistics

# ---------------------------------------------------------------- nombres (inglés, español)
NAMES = [
    ("SUM", "SUMA"), ("AVERAGE", "PROMEDIO"), ("MIN", "MIN"), ("MAX", "MAX"), ("COUNT", "CONTAR"),
    ("COUNTA", "CONTARA"), ("COUNTBLANK", "CONTAR.BLANCO"), ("COUNTIF", "CONTAR.SI"),
    ("COUNTIFS", "CONTAR.SI.CONJUNTO"), ("SUMIF", "SUMAR.SI"), ("SUMIFS", "SUMAR.SI.CONJUNTO"),
    ("AVERAGEIF", "PROMEDIO.SI"), ("AVERAGEIFS", "PROMEDIO.SI.CONJUNTO"), ("MAXIFS", "MAX.SI.CONJUNTO"),
    ("MINIFS", "MIN.SI.CONJUNTO"), ("PRODUCT", "PRODUCTO"), ("SUMPRODUCT", "SUMAPRODUCTO"),
    ("IF", "SI"), ("IFERROR", "SI.ERROR"), ("IFNA", "SI.ND"), ("IFS", "SI.CONJUNTO"), ("AND", "Y"), ("OR", "O"),
    ("NOT", "NO"), ("XOR", "XO"), ("TRUE", "VERDADERO"), ("FALSE", "FALSO"), ("CHOOSE", "ELEGIR"),
    ("SWITCH", "CAMBIAR"),
    ("ROUND", "REDONDEAR"), ("ROUNDUP", "REDONDEAR.MAS"), ("ROUNDDOWN", "REDONDEAR.MENOS"), ("INT", "ENTERO"),
    ("TRUNC", "TRUNCAR"), ("ABS", "ABS"), ("SQRT", "RAIZ"), ("POWER", "POTENCIA"), ("MOD", "RESIDUO"),
    ("EXP", "EXP"), ("LN", "LN"), ("LOG", "LOG"), ("LOG10", "LOG10"), ("PI", "PI"), ("SIGN", "SIGNO"),
    ("RAND", "ALEATORIO"), ("RANDBETWEEN", "ALEATORIO.ENTRE"), ("CEILING", "MULTIPLO.SUPERIOR"),
    ("FLOOR", "MULTIPLO.INFERIOR"), ("MROUND", "REDOND.MULT"), ("EVEN", "REDONDEA.PAR"), ("ODD", "REDONDEA.IMPAR"),
    ("QUOTIENT", "COCIENTE"), ("GCD", "M.C.D"), ("LCM", "M.C.M"), ("FACT", "FACT"),
    ("SIN", "SENO"), ("COS", "COS"), ("TAN", "TAN"), ("RADIANS", "RADIANES"), ("DEGREES", "GRADOS"),
    ("MEDIAN", "MEDIANA"), ("MODE", "MODA"), ("STDEV", "DESVEST"), ("STDEVP", "DESVESTP"), ("VAR", "VAR"),
    ("VARP", "VARP"), ("LARGE", "K.ESIMO.MAYOR"), ("SMALL", "K.ESIMO.MENOR"), ("RANK", "JERARQUIA"),
    ("PERCENTILE", "PERCENTIL"), ("QUARTILE", "CUARTIL"),
    ("CONCATENATE", "CONCATENAR"), ("CONCAT", "CONCAT"), ("TEXTJOIN", "UNIRCADENAS"), ("LEFT", "IZQUIERDA"),
    ("RIGHT", "DERECHA"), ("MID", "EXTRAE"), ("LEN", "LARGO"), ("UPPER", "MAYUSC"), ("LOWER", "MINUSC"),
    ("PROPER", "NOMPROPIO"), ("TRIM", "ESPACIOS"), ("TEXT", "TEXTO"), ("VALUE", "VALOR"),
    ("SUBSTITUTE", "SUSTITUIR"), ("REPLACE", "REEMPLAZAR"), ("FIND", "ENCONTRAR"), ("SEARCH", "HALLAR"),
    ("REPT", "REPETIR"), ("EXACT", "IGUAL"), ("CHAR", "CARACTER"), ("CODE", "CODIGO"), ("CLEAN", "LIMPIAR"),
    ("T", "T"), ("N", "N"), ("FIXED", "DECIMAL"),
    ("TODAY", "HOY"), ("NOW", "AHORA"), ("DATE", "FECHA"), ("TIME", "NSHORA"), ("YEAR", "AÑO"), ("MONTH", "MES"),
    ("DAY", "DIA"), ("HOUR", "HORA"), ("MINUTE", "MINUTO"), ("SECOND", "SEGUNDO"), ("WEEKDAY", "DIASEM"),
    ("WEEKNUM", "NUM.DE.SEMANA"), ("EDATE", "FECHA.MES"), ("EOMONTH", "FIN.MES"), ("DATEDIF", "SIFECHA"),
    ("DAYS", "DIAS"), ("NETWORKDAYS", "DIAS.LAB"), ("WORKDAY", "DIA.LAB"), ("DATEVALUE", "FECHANUMERO"),
    ("VLOOKUP", "BUSCARV"), ("HLOOKUP", "BUSCARH"), ("XLOOKUP", "BUSCARX"), ("LOOKUP", "BUSCAR"),
    ("INDEX", "INDICE"), ("MATCH", "COINCIDIR"), ("ROW", "FILA"), ("COLUMN", "COLUMNA"), ("ROWS", "FILAS"),
    ("COLUMNS", "COLUMNAS"),
    ("ISBLANK", "ESBLANCO"), ("ISNUMBER", "ESNUMERO"), ("ISTEXT", "ESTEXTO"), ("ISERROR", "ESERROR"),
    ("ISNA", "ESNOD"), ("ISLOGICAL", "ESLOGICO"), ("ISEVEN", "ES.PAR"), ("ISODD", "ES.IMPAR"), ("NA", "NOD"),
    ("PMT", "PAGO"), ("FV", "VF"), ("PV", "VA"), ("NPER", "NPER"), ("RATE", "TASA"), ("NPV", "VNA"),
    ("IPMT", "PAGOINT"), ("PPMT", "PAGOPRIN"),
]
EN_TO_ES = {en: es for en, es in NAMES}
ES_TO_EN = {es: en for en, es in NAMES}
# nombres de Excel antiguos o alternativos que también se entienden
ES_TO_EN.update({"DESVEST.M": "STDEV", "DESVEST.P": "STDEVP", "VAR.S": "VAR", "VAR.P": "VARP", "MODA.UNO": "MODE",
                 "JERARQUIA.EQV": "RANK", "PERCENTIL.INC": "PERCENTILE", "CUARTIL.INC": "QUARTILE",
                 "DIA.LAB.INTL": "WORKDAY", "ANO": "YEAR", "MULTIPLO.SUPERIOR.MAT": "CEILING",
                 "MULTIPLO.INFERIOR.MAT": "FLOOR"})
for _en in list(EN_TO_ES):
    ES_TO_EN.setdefault(_en, _en)
for _alias, _en in (("STDEV.S", "STDEV"), ("STDEV.P", "STDEVP"), ("VAR.S", "VAR"), ("VAR.P", "VARP"),
                    ("MODE.SNGL", "MODE"), ("RANK.EQ", "RANK"), ("PERCENTILE.INC", "PERCENTILE"),
                    ("QUARTILE.INC", "QUARTILE"), ("CEILING.MATH", "CEILING"), ("FLOOR.MATH", "FLOOR"),
                    ("_XLFN.CONCAT", "CONCAT"), ("_XLFN.TEXTJOIN", "TEXTJOIN"), ("_XLFN.IFS", "IFS"),
                    ("_XLFN.XLOOKUP", "XLOOKUP"), ("_XLFN.MAXIFS", "MAXIFS"), ("_XLFN.MINIFS", "MINIFS"),
                    ("_XLFN.SWITCH", "SWITCH"), ("_XLFN.IFNA", "IFNA"), ("_XLFN.DAYS", "DAYS"),
                    ("_XLFN.XOR", "XOR"), ("_XLFN.STDEV.S", "STDEV"), ("_XLFN.STDEV.P", "STDEVP"),
                    ("_XLFN.VAR.S", "VAR"), ("_XLFN.VAR.P", "VARP"), ("_XLFN.RANK.EQ", "RANK")):
    ES_TO_EN[_alias] = _en

# funciones nuevas de Excel que en el archivo llevan el prefijo _xlfn.
XLFN = {"CONCAT", "TEXTJOIN", "IFS", "XLOOKUP", "MAXIFS", "MINIFS", "SWITCH", "IFNA", "DAYS", "XOR"}

# sintaxis que se enseña al escribir (en español)
HELP = {
    "SUM": "SUMA(número1; [número2]; …)", "AVERAGE": "PROMEDIO(número1; [número2]; …)",
    "IF": "SI(prueba_lógica; [valor_si_verdadero]; [valor_si_falso])", "COUNTIF": "CONTAR.SI(rango; criterio)",
    "SUMIF": "SUMAR.SI(rango; criterio; [rango_suma])", "VLOOKUP": "BUSCARV(valor; matriz; columna; [ordenado])",
    "XLOOKUP": "BUSCARX(valor; matriz_buscar; matriz_devolver; [si_no_se_encuentra])",
    "ROUND": "REDONDEAR(número; decimales)", "IFERROR": "SI.ERROR(valor; valor_si_error)",
    "TEXT": "TEXTO(valor; formato)", "DATE": "FECHA(año; mes; día)", "PMT": "PAGO(tasa; nper; va; [vf]; [tipo])",
    "COUNTIFS": "CONTAR.SI.CONJUNTO(rango1; criterio1; …)", "SUMIFS": "SUMAR.SI.CONJUNTO(rango_suma; rango1; criterio1; …)",
    "INDEX": "INDICE(matriz; fila; [columna])", "MATCH": "COINCIDIR(valor; matriz; [tipo])",
    "CONCATENATE": "CONCATENAR(texto1; [texto2]; …)", "LEFT": "IZQUIERDA(texto; [núm_caracteres])",
    "MID": "EXTRAE(texto; posición; núm_caracteres)",
}


# ---------------------------------------------------------------- tipos
ERR_ES = {"#DIV/0!": "#¡DIV/0!", "#N/A": "#N/D", "#NAME?": "#¿NOMBRE?", "#NULL!": "#¡NULO!", "#NUM!": "#¡NUM!",
          "#REF!": "#¡REF!", "#VALUE!": "#¡VALOR!", "#CIRC!": "#¡CIRC!"}


class Err:
    __slots__ = ("code",)

    def __init__(self, code):
        self.code = code

    def __eq__(self, other):
        return isinstance(other, Err) and other.code == self.code

    def __hash__(self):
        return hash(self.code)

    def __repr__(self):
        return f"Err({self.code})"


DIV0, NA, NAME, NUM, REF, VALUE, CIRC = (Err(c) for c in ("#DIV/0!", "#N/A", "#NAME?", "#NUM!", "#REF!", "#VALUE!",
                                                          "#CIRC!"))


class Range:
    """Rango de celdas: los valores se leen al pedirlos."""

    def __init__(self, getter, sheet, r1, c1, r2, c2):
        self.get, self.sheet = getter, sheet
        self.r1, self.c1, self.r2, self.c2 = r1, c1, r2, c2

    @property
    def nrows(self):
        return self.r2 - self.r1 + 1

    @property
    def ncols(self):
        return self.c2 - self.c1 + 1

    def at(self, i, j):
        return self.get(self.sheet, self.r1 + i, self.c1 + j)

    def values(self):
        for r in range(self.r1, self.r2 + 1):
            for c in range(self.c1, self.c2 + 1):
                yield self.get(self.sheet, r, c)

    def rows(self):
        return [[self.get(self.sheet, r, c) for c in range(self.c1, self.c2 + 1)] for r in range(self.r1, self.r2 + 1)]


class FuncError(Exception):
    """Para cortar una función con un error de Excel."""

    def __init__(self, err):
        super().__init__(err.code)
        self.err = err


# ---------------------------------------------------------------- conversiones
EPOCH = _dt.datetime(1899, 12, 30)


def to_serial(d):
    if isinstance(d, _dt.datetime):
        delta = d - EPOCH
    elif isinstance(d, _dt.date):
        delta = _dt.datetime(d.year, d.month, d.day) - EPOCH
    elif isinstance(d, _dt.time):
        return (d.hour * 3600 + d.minute * 60 + d.second + d.microsecond / 1e6) / 86400
    else:
        raise TypeError(d)
    return delta.days + delta.seconds / 86400 + delta.microseconds / 86400e6


def from_serial(v):
    return EPOCH + _dt.timedelta(days=float(v))


def parse_number_text(s):
    """Texto → número (para «"3" + 1» y VALOR): acepta coma decimal, puntos de miles, %, € y fechas."""
    from .numfmt import parse_input
    v, _fmt = parse_input(s)
    if isinstance(v, float):
        return v
    raise FuncError(VALUE)


def scalar(v, ctx=None):
    """Un rango usado donde va un solo valor: su celda (si es de 1×1) o la de la misma fila o columna."""
    if isinstance(v, Range):
        if v.nrows == 1 and v.ncols == 1:
            return v.at(0, 0)
        if ctx is not None and ctx.sheet == (v.sheet or ctx.sheet):
            if v.ncols == 1 and v.r1 <= ctx.row <= v.r2:
                return v.at(ctx.row - v.r1, 0)
            if v.nrows == 1 and v.c1 <= ctx.col <= v.c2:
                return v.at(0, ctx.col - v.c1)
        return VALUE
    return v


def num(v, ctx=None):
    v = scalar(v, ctx)
    if isinstance(v, Err):
        raise FuncError(v)
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if v is None or v == "":
        return 0.0
    if isinstance(v, str):
        return parse_number_text(v.strip())
    raise FuncError(VALUE)


def text(v, ctx=None):
    v = scalar(v, ctx)
    if isinstance(v, Err):
        raise FuncError(v)
    if v is None:
        return ""
    if isinstance(v, bool):
        return "VERDADERO" if v else "FALSO"
    if isinstance(v, float):
        from .numfmt import general
        return general(v)
    return str(v)


def boolean(v, ctx=None):
    v = scalar(v, ctx)
    if isinstance(v, Err):
        raise FuncError(v)
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    if v is None:
        return False
    if isinstance(v, str):
        u = v.strip().upper()
        if u in ("VERDADERO", "TRUE"):
            return True
        if u in ("FALSO", "FALSE"):
            return False
    raise FuncError(VALUE)


def integer(v, ctx=None):
    return int(math.floor(num(v, ctx)))


def numbers(args, ctx=None):
    """Números para SUMA, PROMEDIO…: de los rangos solo los números; los valores sueltos se convierten."""
    out = []
    for a in args:
        if isinstance(a, Range):
            for v in a.values():
                if isinstance(v, Err):
                    raise FuncError(v)
                if isinstance(v, float) and not isinstance(v, bool):
                    out.append(v)
        elif isinstance(a, Err):
            raise FuncError(a)
        elif a is None:
            continue
        else:
            out.append(num(a, ctx))
    return out


def values(args):
    for a in args:
        if isinstance(a, Range):
            yield from a.values()
        else:
            yield a


# ---------------------------------------------------------------- criterios (CONTAR.SI…)
def criterion(c):
    """Criterio de CONTAR.SI → función valor → bool."""
    if isinstance(c, Err):
        raise FuncError(c)
    if isinstance(c, (int, float)) and not isinstance(c, bool):
        target = float(c)
        return lambda v: isinstance(v, float) and not isinstance(v, bool) and v == target or \
            (isinstance(v, str) and _try_num(v) == target)
    if isinstance(c, bool):
        return lambda v: v is c
    s = "" if c is None else str(c)
    m = re.match(r"(<=|>=|<>|<|>|=)?(.*)$", s, re.S)
    op, rest = m.group(1) or "=", m.group(2)
    n = _try_num(rest)
    if op in ("<", ">", "<=", ">="):
        if n is None:
            low = rest.lower()
            cmp = {"<": lambda a: a < low, ">": lambda a: a > low, "<=": lambda a: a <= low,
                   ">=": lambda a: a >= low}[op]
            return lambda v: isinstance(v, str) and cmp(v.lower())
        cmp = {"<": lambda a: a < n, ">": lambda a: a > n, "<=": lambda a: a <= n, ">=": lambda a: a >= n}[op]
        return lambda v: isinstance(v, float) and not isinstance(v, bool) and cmp(v)
    if rest == "":
        eq = lambda v: v is None or v == ""      # noqa: E731
    elif n is not None:
        eq = lambda v: (isinstance(v, float) and not isinstance(v, bool) and v == n) or \
            (isinstance(v, str) and _try_num(v) == n)       # noqa: E731
    elif rest.upper() in ("VERDADERO", "TRUE", "FALSO", "FALSE"):
        b = rest.upper() in ("VERDADERO", "TRUE")
        eq = lambda v: v is b       # noqa: E731
    else:
        pat = _wild(rest)
        eq = lambda v: isinstance(v, str) and pat.fullmatch(v) is not None      # noqa: E731
    if op == "<>":
        return lambda v: not eq(v)
    return eq


def _wild(s):
    out = ""
    i = 0
    while i < len(s):
        ch = s[i]
        if ch == "~" and i + 1 < len(s):
            out += re.escape(s[i + 1])
            i += 2
            continue
        out += ".*" if ch == "*" else "." if ch == "?" else re.escape(ch)
        i += 1
    return re.compile(out, re.I | re.S)


def _try_num(s):
    if not isinstance(s, str):
        return None
    try:
        return parse_number_text(s.strip()) if s.strip() else None
    except FuncError:
        return None


def _pairs(args, start):
    """Pares (rango, criterio) desde args[start]."""
    rest = args[start:]
    if len(rest) % 2 or not rest:
        raise FuncError(VALUE)
    out = []
    for i in range(0, len(rest), 2):
        r = rest[i]
        if not isinstance(r, Range):
            raise FuncError(VALUE)
        out.append((r, criterion(scalar(rest[i + 1]))))
    return out


def _match_mask(pairs):
    base = pairs[0][0]
    for r, _ in pairs:
        if r.nrows != base.nrows or r.ncols != base.ncols:
            raise FuncError(VALUE)
    mask = []
    for i in range(base.nrows):
        for j in range(base.ncols):
            mask.append(all(f(r.at(i, j)) for r, f in pairs))
    return mask


def _cells(r):
    return [r.at(i, j) for i in range(r.nrows) for j in range(r.ncols)]


# ---------------------------------------------------------------- funciones
FUNCS = {}
LAZY = {"IF", "IFERROR", "IFNA", "IFS", "CHOOSE", "SWITCH", "ROW", "COLUMN", "ROWS", "COLUMNS", "ISBLANK",
        "ISERROR", "ISNA", "ISNUMBER", "ISTEXT", "ISLOGICAL"}


def fn(*names, mn=0, mx=None):
    def deco(f):
        for n in names:
            FUNCS[n] = (f, mn, mx)
        return f
    return deco


def _agg_num(f):
    def g(ctx, args):
        return f(numbers(args, ctx))
    return g


@fn("SUM", mn=1)
def _sum(ctx, a):
    return math.fsum(numbers(a, ctx))


@fn("AVERAGE", mn=1)
def _avg(ctx, a):
    v = numbers(a, ctx)
    if not v:
        raise FuncError(DIV0)
    return math.fsum(v) / len(v)


@fn("MIN", mn=1)
def _min(ctx, a):
    v = numbers(a, ctx)
    return min(v) if v else 0.0


@fn("MAX", mn=1)
def _max(ctx, a):
    v = numbers(a, ctx)
    return max(v) if v else 0.0


@fn("COUNT", mn=1)
def _count(ctx, a):
    n = 0
    for x in a:
        if isinstance(x, Range):
            n += sum(1 for v in x.values() if isinstance(v, float) and not isinstance(v, bool))
        elif isinstance(x, (float, bool)) or (isinstance(x, str) and _try_num(x) is not None):
            n += 1
    return float(n)


@fn("COUNTA", mn=1)
def _counta(ctx, a):
    n = 0
    for x in a:
        if isinstance(x, Range):
            n += sum(1 for v in x.values() if v is not None and v != "")
        elif x is not None:
            n += 1
    return float(n)


@fn("COUNTBLANK", mn=1, mx=1)
def _countblank(ctx, a):
    if not isinstance(a[0], Range):
        raise FuncError(VALUE)
    return float(sum(1 for v in a[0].values() if v is None or v == ""))


@fn("COUNTIF", mn=2, mx=2)
def _countif(ctx, a):
    if not isinstance(a[0], Range):
        raise FuncError(VALUE)
    f = criterion(scalar(a[1], ctx))
    return float(sum(1 for v in a[0].values() if f(v)))


@fn("COUNTIFS", mn=2)
def _countifs(ctx, a):
    return float(sum(_match_mask(_pairs(a, 0))))


def _sum_range(a, crit_range):
    if len(a) > 2 and a[2] is not None:
        if not isinstance(a[2], Range):
            raise FuncError(VALUE)
        s = a[2]
        return Range(s.get, s.sheet, s.r1, s.c1, s.r1 + crit_range.nrows - 1, s.c1 + crit_range.ncols - 1)
    return crit_range


@fn("SUMIF", mn=2, mx=3)
def _sumif(ctx, a):
    if not isinstance(a[0], Range):
        raise FuncError(VALUE)
    f = criterion(scalar(a[1], ctx))
    s = _sum_range(a, a[0])
    tot = 0.0
    for i in range(a[0].nrows):
        for j in range(a[0].ncols):
            if f(a[0].at(i, j)):
                v = s.at(i, j)
                if isinstance(v, Err):
                    raise FuncError(v)
                if isinstance(v, float) and not isinstance(v, bool):
                    tot += v
    return tot


@fn("AVERAGEIF", mn=2, mx=3)
def _averageif(ctx, a):
    if not isinstance(a[0], Range):
        raise FuncError(VALUE)
    f = criterion(scalar(a[1], ctx))
    s = _sum_range(a, a[0])
    vals = []
    for i in range(a[0].nrows):
        for j in range(a[0].ncols):
            if f(a[0].at(i, j)):
                v = s.at(i, j)
                if isinstance(v, float) and not isinstance(v, bool):
                    vals.append(v)
    if not vals:
        raise FuncError(DIV0)
    return math.fsum(vals) / len(vals)


def _ifs_values(a):
    if not isinstance(a[0], Range):
        raise FuncError(VALUE)
    pairs = _pairs(a, 1)
    if pairs[0][0].nrows != a[0].nrows or pairs[0][0].ncols != a[0].ncols:
        raise FuncError(VALUE)
    mask = _match_mask(pairs)
    return [v for v, m in zip(_cells(a[0]), mask) if m and isinstance(v, float) and not isinstance(v, bool)]


@fn("SUMIFS", mn=3)
def _sumifs(ctx, a):
    return math.fsum(_ifs_values(a))


@fn("AVERAGEIFS", mn=3)
def _averageifs(ctx, a):
    v = _ifs_values(a)
    if not v:
        raise FuncError(DIV0)
    return math.fsum(v) / len(v)


@fn("MAXIFS", mn=3)
def _maxifs(ctx, a):
    v = _ifs_values(a)
    return max(v) if v else 0.0


@fn("MINIFS", mn=3)
def _minifs(ctx, a):
    v = _ifs_values(a)
    return min(v) if v else 0.0


@fn("PRODUCT", mn=1)
def _product(ctx, a):
    v = numbers(a, ctx)
    return float(math.prod(v)) if v else 0.0


@fn("SUMPRODUCT", mn=1)
def _sumproduct(ctx, a):
    rs = [x for x in a]
    if not all(isinstance(r, Range) for r in rs):
        return float(math.prod(num(x, ctx) for x in rs))
    n = rs[0].nrows * rs[0].ncols
    if any(r.nrows != rs[0].nrows or r.ncols != rs[0].ncols for r in rs):
        raise FuncError(VALUE)
    cols = [_cells(r) for r in rs]
    tot = 0.0
    for k in range(n):
        p = 1.0
        for c in cols:
            v = c[k]
            if isinstance(v, Err):
                raise FuncError(v)
            p *= v if isinstance(v, float) and not isinstance(v, bool) else 0.0
        tot += p
    return tot


# lógicas (las perezosas reciben nodos)
@fn("IF", mn=1, mx=3)
def _if(ctx, a):
    c = ctx.ev(a[0])
    if isinstance(c, Err):
        return c
    ok = boolean(c, ctx)
    if ok:
        return ctx.ev(a[1]) if len(a) > 1 and a[1][0] != "empty" else (True if len(a) < 2 else 0.0)
    if len(a) > 2:
        return ctx.ev(a[2]) if a[2][0] != "empty" else 0.0
    return False


@fn("IFERROR", mn=2, mx=2)
def _iferror(ctx, a):
    v = scalar(ctx.ev(a[0]), ctx)
    return ctx.ev(a[1]) if isinstance(v, Err) else v


@fn("IFNA", mn=2, mx=2)
def _ifna(ctx, a):
    v = scalar(ctx.ev(a[0]), ctx)
    return ctx.ev(a[1]) if v == NA else v


@fn("IFS", mn=2)
def _ifs(ctx, a):
    if len(a) % 2:
        raise FuncError(VALUE)
    for i in range(0, len(a), 2):
        c = ctx.ev(a[i])
        if isinstance(c, Err):
            return c
        if boolean(c, ctx):
            return ctx.ev(a[i + 1])
    return NA


@fn("SWITCH", mn=3)
def _switch(ctx, a):
    v = scalar(ctx.ev(a[0]), ctx)
    if isinstance(v, Err):
        return v
    rest = a[1:]
    for i in range(0, len(rest) - 1, 2):
        if compare(v, scalar(ctx.ev(rest[i]), ctx)) == 0:
            return ctx.ev(rest[i + 1])
    return ctx.ev(rest[-1]) if len(rest) % 2 else NA


@fn("CHOOSE", mn=2)
def _choose(ctx, a):
    i = integer(ctx.ev(a[0]), ctx)
    if not 1 <= i < len(a):
        raise FuncError(VALUE)
    return ctx.ev(a[i])


def _bools(a, ctx):
    out = []
    for x in a:
        if isinstance(x, Range):
            for v in x.values():
                if isinstance(v, Err):
                    raise FuncError(v)
                if isinstance(v, bool):
                    out.append(v)
                elif isinstance(v, float):
                    out.append(v != 0)
        else:
            out.append(boolean(x, ctx))
    if not out:
        raise FuncError(VALUE)
    return out


@fn("AND", mn=1)
def _and(ctx, a):
    return all(_bools(a, ctx))


@fn("OR", mn=1)
def _or(ctx, a):
    return any(_bools(a, ctx))


@fn("XOR", mn=1)
def _xor(ctx, a):
    return sum(_bools(a, ctx)) % 2 == 1


@fn("NOT", mn=1, mx=1)
def _not(ctx, a):
    return not boolean(a[0], ctx)


@fn("TRUE", mx=0)
def _true(ctx, a):
    return True


@fn("FALSE", mx=0)
def _false(ctx, a):
    return False


# matemáticas
def _round_half_up(x, d):
    m = 10 ** d
    y = abs(x) * m
    r = math.floor(y + 0.5 + 1e-9)
    return math.copysign(r / m, x)


@fn("ROUND", mn=1, mx=2)
def _round(ctx, a):
    return _round_half_up(num(a[0], ctx), integer(a[1], ctx) if len(a) > 1 else 0)


@fn("ROUNDUP", mn=1, mx=2)
def _roundup(ctx, a):
    x, d = num(a[0], ctx), integer(a[1], ctx) if len(a) > 1 else 0
    m = 10 ** d
    return math.copysign(math.ceil(abs(x) * m - 1e-9) / m, x)


@fn("ROUNDDOWN", "TRUNC", mn=1, mx=2)
def _rounddown(ctx, a):
    x, d = num(a[0], ctx), integer(a[1], ctx) if len(a) > 1 else 0
    m = 10 ** d
    return math.copysign(math.floor(abs(x) * m + 1e-9) / m, x)


@fn("INT", mn=1, mx=1)
def _int(ctx, a):
    return float(math.floor(num(a[0], ctx)))


@fn("ABS", mn=1, mx=1)
def _abs(ctx, a):
    return abs(num(a[0], ctx))


@fn("SQRT", mn=1, mx=1)
def _sqrt(ctx, a):
    x = num(a[0], ctx)
    if x < 0:
        raise FuncError(NUM)
    return math.sqrt(x)


@fn("POWER", mn=2, mx=2)
def _power(ctx, a):
    return power(num(a[0], ctx), num(a[1], ctx))


def power(x, y):
    try:
        r = x ** y
    except ZeroDivisionError:
        raise FuncError(DIV0)
    except OverflowError:
        raise FuncError(NUM)
    if isinstance(r, complex):
        raise FuncError(NUM)
    return float(r)


@fn("MOD", mn=2, mx=2)
def _mod(ctx, a):
    x, y = num(a[0], ctx), num(a[1], ctx)
    if y == 0:
        raise FuncError(DIV0)
    return x - y * math.floor(x / y)


@fn("QUOTIENT", mn=2, mx=2)
def _quotient(ctx, a):
    x, y = num(a[0], ctx), num(a[1], ctx)
    if y == 0:
        raise FuncError(DIV0)
    return float(int(x / y))


@fn("EXP", mn=1, mx=1)
def _exp(ctx, a):
    try:
        return math.exp(num(a[0], ctx))
    except OverflowError:
        raise FuncError(NUM)


@fn("LN", mn=1, mx=1)
def _ln(ctx, a):
    x = num(a[0], ctx)
    if x <= 0:
        raise FuncError(NUM)
    return math.log(x)


@fn("LOG", mn=1, mx=2)
def _log(ctx, a):
    x, b = num(a[0], ctx), num(a[1], ctx) if len(a) > 1 else 10.0
    if x <= 0 or b <= 0 or b == 1:
        raise FuncError(NUM)
    return math.log(x, b)


@fn("LOG10", mn=1, mx=1)
def _log10(ctx, a):
    x = num(a[0], ctx)
    if x <= 0:
        raise FuncError(NUM)
    return math.log10(x)


@fn("PI", mx=0)
def _pi(ctx, a):
    return math.pi


@fn("SIGN", mn=1, mx=1)
def _sign(ctx, a):
    x = num(a[0], ctx)
    return float((x > 0) - (x < 0))


@fn("RAND", mx=0)
def _rand(ctx, a):
    return random.random()


@fn("RANDBETWEEN", mn=2, mx=2)
def _randbetween(ctx, a):
    lo, hi = math.ceil(num(a[0], ctx)), math.floor(num(a[1], ctx))
    if hi < lo:
        raise FuncError(NUM)
    return float(random.randint(lo, hi))


@fn("CEILING", mn=1, mx=2)
def _ceiling(ctx, a):
    x, s = num(a[0], ctx), num(a[1], ctx) if len(a) > 1 else 1.0
    if s == 0:
        return 0.0
    return math.ceil(x / s - 1e-12) * s


@fn("FLOOR", mn=1, mx=2)
def _floor(ctx, a):
    x, s = num(a[0], ctx), num(a[1], ctx) if len(a) > 1 else 1.0
    if s == 0:
        raise FuncError(DIV0)
    return math.floor(x / s + 1e-12) * s


@fn("MROUND", mn=2, mx=2)
def _mround(ctx, a):
    x, s = num(a[0], ctx), num(a[1], ctx)
    if s == 0:
        return 0.0
    if x * s < 0:
        raise FuncError(NUM)
    return _round_half_up(x / s, 0) * s


@fn("EVEN", mn=1, mx=1)
def _even(ctx, a):
    x = num(a[0], ctx)
    n = math.ceil(abs(x) / 2) * 2
    return math.copysign(n, x)


@fn("ODD", mn=1, mx=1)
def _odd(ctx, a):
    x = num(a[0], ctx)
    n = math.ceil(abs(x))
    if n % 2 == 0:
        n += 1
    return math.copysign(n, x)


@fn("GCD", mn=1)
def _gcd(ctx, a):
    return float(math.gcd(*[int(v) for v in numbers(a, ctx)]))


@fn("LCM", mn=1)
def _lcm(ctx, a):
    return float(math.lcm(*[int(v) for v in numbers(a, ctx)]))


@fn("FACT", mn=1, mx=1)
def _fact(ctx, a):
    x = num(a[0], ctx)
    if x < 0:
        raise FuncError(NUM)
    return float(math.factorial(int(x)))


@fn("SIN", mn=1, mx=1)
def _sin(ctx, a):
    return math.sin(num(a[0], ctx))


@fn("COS", mn=1, mx=1)
def _cos(ctx, a):
    return math.cos(num(a[0], ctx))


@fn("TAN", mn=1, mx=1)
def _tan(ctx, a):
    return math.tan(num(a[0], ctx))


@fn("RADIANS", mn=1, mx=1)
def _radians(ctx, a):
    return math.radians(num(a[0], ctx))


@fn("DEGREES", mn=1, mx=1)
def _degrees(ctx, a):
    return math.degrees(num(a[0], ctx))


# estadística
@fn("MEDIAN", mn=1)
def _median(ctx, a):
    v = numbers(a, ctx)
    if not v:
        raise FuncError(NUM)
    return float(statistics.median(v))


@fn("MODE", mn=1)
def _mode(ctx, a):
    v = numbers(a, ctx)
    counts = {}
    for x in v:
        counts[x] = counts.get(x, 0) + 1
    best = max(counts.values(), default=0)
    if best < 2:
        raise FuncError(NA)
    return next(x for x in v if counts[x] == best)


@fn("STDEV", mn=1)
def _stdev(ctx, a):
    v = numbers(a, ctx)
    if len(v) < 2:
        raise FuncError(DIV0)
    return statistics.stdev(v)


@fn("STDEVP", mn=1)
def _stdevp(ctx, a):
    v = numbers(a, ctx)
    if not v:
        raise FuncError(DIV0)
    return statistics.pstdev(v)


@fn("VAR", mn=1)
def _var(ctx, a):
    v = numbers(a, ctx)
    if len(v) < 2:
        raise FuncError(DIV0)
    return statistics.variance(v)


@fn("VARP", mn=1)
def _varp(ctx, a):
    v = numbers(a, ctx)
    if not v:
        raise FuncError(DIV0)
    return statistics.pvariance(v)


@fn("LARGE", mn=2, mx=2)
def _large(ctx, a):
    v = sorted(numbers(a[:1], ctx), reverse=True)
    k = integer(a[1], ctx)
    if not 1 <= k <= len(v):
        raise FuncError(NUM)
    return v[k - 1]


@fn("SMALL", mn=2, mx=2)
def _small(ctx, a):
    v = sorted(numbers(a[:1], ctx))
    k = integer(a[1], ctx)
    if not 1 <= k <= len(v):
        raise FuncError(NUM)
    return v[k - 1]


@fn("RANK", mn=2, mx=3)
def _rank(ctx, a):
    x = num(a[0], ctx)
    v = numbers(a[1:2], ctx)
    asc = len(a) > 2 and num(a[2], ctx) != 0
    if x not in v:
        raise FuncError(NA)
    return float(sum(1 for y in v if (y < x if asc else y > x)) + 1)


def _percentile(v, p):
    v = sorted(v)
    if not v or not 0 <= p <= 1:
        raise FuncError(NUM)
    k = (len(v) - 1) * p
    f = math.floor(k)
    c = min(f + 1, len(v) - 1)
    return v[f] + (v[c] - v[f]) * (k - f)


@fn("PERCENTILE", mn=2, mx=2)
def _perc(ctx, a):
    return _percentile(numbers(a[:1], ctx), num(a[1], ctx))


@fn("QUARTILE", mn=2, mx=2)
def _quart(ctx, a):
    q = integer(a[1], ctx)
    if not 0 <= q <= 4:
        raise FuncError(NUM)
    return _percentile(numbers(a[:1], ctx), q / 4)


# texto
@fn("CONCATENATE", "CONCAT", mn=1)
def _concat(ctx, a):
    out = []
    for x in a:
        if isinstance(x, Range):
            out.extend(text(v) for v in x.values())
        else:
            out.append(text(x, ctx))
    return "".join(out)


@fn("TEXTJOIN", mn=3)
def _textjoin(ctx, a):
    sep, skip = text(a[0], ctx), boolean(a[1], ctx)
    parts = [text(v) for v in values(a[2:])]
    if skip:
        parts = [p for p in parts if p != ""]
    return sep.join(parts)


@fn("LEFT", mn=1, mx=2)
def _left(ctx, a):
    n = integer(a[1], ctx) if len(a) > 1 else 1
    if n < 0:
        raise FuncError(VALUE)
    return text(a[0], ctx)[:n]


@fn("RIGHT", mn=1, mx=2)
def _right(ctx, a):
    n = integer(a[1], ctx) if len(a) > 1 else 1
    if n < 0:
        raise FuncError(VALUE)
    s = text(a[0], ctx)
    return s[len(s) - n:] if n else ""


@fn("MID", mn=3, mx=3)
def _mid(ctx, a):
    s, p, n = text(a[0], ctx), integer(a[1], ctx), integer(a[2], ctx)
    if p < 1 or n < 0:
        raise FuncError(VALUE)
    return s[p - 1:p - 1 + n]


@fn("LEN", mn=1, mx=1)
def _len(ctx, a):
    return float(len(text(a[0], ctx)))


@fn("UPPER", mn=1, mx=1)
def _upper(ctx, a):
    return text(a[0], ctx).upper()


@fn("LOWER", mn=1, mx=1)
def _lower(ctx, a):
    return text(a[0], ctx).lower()


@fn("PROPER", mn=1, mx=1)
def _proper(ctx, a):
    return re.sub(r"[^\W\d_]+", lambda m: m.group(0)[:1].upper() + m.group(0)[1:].lower(), text(a[0], ctx))


@fn("TRIM", mn=1, mx=1)
def _trim(ctx, a):
    return re.sub(" +", " ", text(a[0], ctx)).strip()


@fn("CLEAN", mn=1, mx=1)
def _clean(ctx, a):
    return "".join(ch for ch in text(a[0], ctx) if ord(ch) >= 32)


@fn("TEXT", mn=2, mx=2)
def _text(ctx, a):
    from .numfmt import format_value, local_to_canonical
    v = scalar(a[0], ctx)
    if isinstance(v, Err):
        raise FuncError(v)
    if isinstance(v, str):
        n = _try_num(v)
        v = n if n is not None else v
    return format_value(v, local_to_canonical(text(a[1], ctx)))[0]


@fn("FIXED", mn=1, mx=3)
def _fixed(ctx, a):
    from .numfmt import format_value
    d = integer(a[1], ctx) if len(a) > 1 else 2
    no_sep = len(a) > 2 and boolean(a[2], ctx)
    fmt = ("0" if no_sep else "#,##0") + ("." + "0" * d if d > 0 else "")
    return format_value(_round_half_up(num(a[0], ctx), d), fmt)[0]


@fn("VALUE", mn=1, mx=1)
def _value(ctx, a):
    v = scalar(a[0], ctx)
    if isinstance(v, float):
        return v
    return parse_number_text(text(v, ctx).strip())


@fn("DATEVALUE", mn=1, mx=1)
def _datevalue(ctx, a):
    return float(math.floor(parse_number_text(text(a[0], ctx).strip())))


@fn("SUBSTITUTE", mn=3, mx=4)
def _substitute(ctx, a):
    s, old, new = text(a[0], ctx), text(a[1], ctx), text(a[2], ctx)
    if not old:
        return s
    if len(a) > 3:
        k = integer(a[3], ctx)
        if k < 1:
            raise FuncError(VALUE)
        idx = -1
        for _ in range(k):
            idx = s.find(old, idx + 1)
            if idx < 0:
                return s
        return s[:idx] + new + s[idx + len(old):]
    return s.replace(old, new)


@fn("REPLACE", mn=4, mx=4)
def _replace(ctx, a):
    s, p, n, new = text(a[0], ctx), integer(a[1], ctx), integer(a[2], ctx), text(a[3], ctx)
    if p < 1 or n < 0:
        raise FuncError(VALUE)
    return s[:p - 1] + new + s[p - 1 + n:]


@fn("FIND", mn=2, mx=3)
def _find(ctx, a):
    sub, s = text(a[0], ctx), text(a[1], ctx)
    start = integer(a[2], ctx) if len(a) > 2 else 1
    i = s.find(sub, start - 1)
    if i < 0 or start < 1:
        raise FuncError(VALUE)
    return float(i + 1)


@fn("SEARCH", mn=2, mx=3)
def _search(ctx, a):
    sub, s = text(a[0], ctx), text(a[1], ctx)
    start = integer(a[2], ctx) if len(a) > 2 else 1
    m = _wild(sub).pattern
    found = re.compile(m, re.I | re.S).search(s, start - 1)
    if not found or start < 1:
        raise FuncError(VALUE)
    return float(found.start() + 1)


@fn("REPT", mn=2, mx=2)
def _rept(ctx, a):
    n = integer(a[1], ctx)
    if n < 0:
        raise FuncError(VALUE)
    return text(a[0], ctx) * n


@fn("EXACT", mn=2, mx=2)
def _exact(ctx, a):
    return text(a[0], ctx) == text(a[1], ctx)


@fn("CHAR", mn=1, mx=1)
def _char(ctx, a):
    n = integer(a[0], ctx)
    if not 1 <= n <= 255:
        raise FuncError(VALUE)
    return bytes([n]).decode("cp1252", errors="replace")


@fn("CODE", mn=1, mx=1)
def _code(ctx, a):
    s = text(a[0], ctx)
    if not s:
        raise FuncError(VALUE)
    try:
        return float(s[0].encode("cp1252")[0])
    except UnicodeEncodeError:
        return float(ord(s[0]))


@fn("T", mn=1, mx=1)
def _t(ctx, a):
    v = scalar(a[0], ctx)
    return v if isinstance(v, str) else ""


@fn("N", mn=1, mx=1)
def _n(ctx, a):
    v = scalar(a[0], ctx)
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    return v if isinstance(v, float) else 0.0


# fechas
def _date(serial):
    return from_serial(math.floor(serial)).date()


@fn("TODAY", mx=0)
def _today(ctx, a):
    return float(to_serial(_dt.date.today()))


@fn("NOW", mx=0)
def _now(ctx, a):
    return to_serial(_dt.datetime.now())


@fn("DATE", mn=3, mx=3)
def _datefn(ctx, a):
    y, m, d = integer(a[0], ctx), integer(a[1], ctx), integer(a[2], ctx)
    if 0 <= y < 1900:
        y += 1900
    y += (m - 1) // 12
    m = (m - 1) % 12 + 1
    try:
        base = _dt.date(y, m, 1)
    except ValueError:
        raise FuncError(NUM)
    return float(to_serial(base) + d - 1)


@fn("TIME", mn=3, mx=3)
def _time(ctx, a):
    h, m, s = num(a[0], ctx), num(a[1], ctx), num(a[2], ctx)
    return ((h * 3600 + m * 60 + s) / 86400) % 1


@fn("YEAR", mn=1, mx=1)
def _year(ctx, a):
    return float(_date(num(a[0], ctx)).year)


@fn("MONTH", mn=1, mx=1)
def _month(ctx, a):
    return float(_date(num(a[0], ctx)).month)


@fn("DAY", mn=1, mx=1)
def _day(ctx, a):
    return float(_date(num(a[0], ctx)).day)


def _hms(v):
    secs = round((v % 1) * 86400)
    return secs // 3600, secs % 3600 // 60, secs % 60


@fn("HOUR", mn=1, mx=1)
def _hour(ctx, a):
    return float(_hms(num(a[0], ctx))[0])


@fn("MINUTE", mn=1, mx=1)
def _minute(ctx, a):
    return float(_hms(num(a[0], ctx))[1])


@fn("SECOND", mn=1, mx=1)
def _second(ctx, a):
    return float(_hms(num(a[0], ctx))[2])


@fn("WEEKDAY", mn=1, mx=2)
def _weekday(ctx, a):
    d = _date(num(a[0], ctx))
    t = integer(a[1], ctx) if len(a) > 1 else 1
    wd = d.weekday()     # lunes 0
    if t == 1:
        return float((wd + 1) % 7 + 1)
    if t == 2:
        return float(wd + 1)
    if t == 3:
        return float(wd)
    raise FuncError(NUM)


@fn("WEEKNUM", mn=1, mx=2)
def _weeknum(ctx, a):
    d = _date(num(a[0], ctx))
    t = integer(a[1], ctx) if len(a) > 1 else 1
    if t == 21:
        return float(d.isocalendar()[1])
    jan1 = _dt.date(d.year, 1, 1)
    start = 6 if t == 1 else 0       # domingo o lunes
    off = (jan1.weekday() - start) % 7
    return float((d - jan1).days + off) // 7 + 1


def _add_months(d, n):
    m = d.month - 1 + n
    y, m = d.year + m // 12, m % 12 + 1
    import calendar
    return _dt.date(y, m, min(d.day, calendar.monthrange(y, m)[1]))


@fn("EDATE", mn=2, mx=2)
def _edate(ctx, a):
    return float(to_serial(_add_months(_date(num(a[0], ctx)), integer(a[1], ctx))))


@fn("EOMONTH", mn=2, mx=2)
def _eomonth(ctx, a):
    import calendar
    d = _add_months(_date(num(a[0], ctx)), integer(a[1], ctx))
    return float(to_serial(_dt.date(d.year, d.month, calendar.monthrange(d.year, d.month)[1])))


@fn("DAYS", mn=2, mx=2)
def _days(ctx, a):
    return float(math.floor(num(a[0], ctx)) - math.floor(num(a[1], ctx)))


@fn("DATEDIF", mn=3, mx=3)
def _datedif(ctx, a):
    d1, d2, u = _date(num(a[0], ctx)), _date(num(a[1], ctx)), text(a[2], ctx).upper()
    if d2 < d1:
        raise FuncError(NUM)
    months = (d2.year - d1.year) * 12 + d2.month - d1.month - (1 if d2.day < d1.day else 0)
    if u == "D":
        return float((d2 - d1).days)
    if u == "M":
        return float(months)
    if u == "Y":
        return float(months // 12)
    if u == "YM":
        return float(months % 12)
    if u == "MD":
        return float((d2 - _add_months(d1, months)).days)
    if u == "YD":
        y = d2.year if (d2.month, d2.day) >= (d1.month, d1.day) else d2.year - 1
        try:
            start = d1.replace(year=y)
        except ValueError:
            start = _dt.date(y, 3, 1)
        return float((d2 - start).days)
    raise FuncError(NUM)


def _holidays(a, idx, ctx):
    if len(a) <= idx:
        return set()
    return {math.floor(v) for v in numbers(a[idx:idx + 1], ctx)}


@fn("NETWORKDAYS", mn=2, mx=3)
def _networkdays(ctx, a):
    s, e = math.floor(num(a[0], ctx)), math.floor(num(a[1], ctx))
    hol = _holidays(a, 2, ctx)
    sign = 1
    if e < s:
        s, e, sign = e, s, -1
    n = sum(1 for k in range(s, e + 1) if _date(k).weekday() < 5 and k not in hol)
    return float(n * sign)


@fn("WORKDAY", mn=2, mx=3)
def _workday(ctx, a):
    d, n = math.floor(num(a[0], ctx)), integer(a[1], ctx)
    hol = _holidays(a, 2, ctx)
    step = 1 if n >= 0 else -1
    while n:
        d += step
        if _date(d).weekday() < 5 and d not in hol:
            n -= step
    return float(d)


# búsqueda
def compare(a, b):
    """Comparación como Excel: números < textos < booleanos; textos sin distinguir mayúsculas."""
    def rank(v):
        if v is None:
            return 0, 0.0
        if isinstance(v, bool):
            return 3, float(v)
        if isinstance(v, (int, float)):
            return 1, float(v)
        return 2, str(v).lower()
    if a is None and isinstance(b, str):
        a = ""
    if b is None and isinstance(a, str):
        b = ""
    if a is None and isinstance(b, (int, float)) and not isinstance(b, bool):
        a = 0.0
    if b is None and isinstance(a, (int, float)) and not isinstance(a, bool):
        b = 0.0
    if a is None and isinstance(b, bool):
        a = False
    if b is None and isinstance(a, bool):
        b = False
    ra, rb = rank(a), rank(b)
    if ra < rb:
        return -1
    if ra > rb:
        return 1
    return 0


def _equal_lookup(v, x):
    if isinstance(v, str) and isinstance(x, str) and any(ch in v for ch in "*?~"):
        return _wild(v).fullmatch(x) is not None
    return compare(v, x) == 0


def _find_in(seq, v, mode):
    """mode 0: exacta; 1: el mayor ≤ v (lista ordenada); -1: el menor ≥ v (ordenada al revés)."""
    if mode == 0:
        for i, x in enumerate(seq):
            if x is not None and _equal_lookup(v, x):
                return i
        return None
    best = None
    for i, x in enumerate(seq):
        if x is None or isinstance(x, Err):
            continue
        if (isinstance(x, str)) != (isinstance(v, str)):
            continue
        c = compare(x, v)
        if c == 0:
            return i
        if (mode == 1 and c < 0) or (mode == -1 and c > 0):
            best = i
        else:
            break
    return best


@fn("VLOOKUP", mn=3, mx=4)
def _vlookup(ctx, a):
    v, t = scalar(a[0], ctx), a[1]
    if isinstance(v, Err):
        raise FuncError(v)
    if not isinstance(t, Range):
        raise FuncError(VALUE)
    col = integer(a[2], ctx)
    if col < 1:
        raise FuncError(VALUE)
    if col > t.ncols:
        raise FuncError(REF)
    approx = boolean(a[3], ctx) if len(a) > 3 and a[3] is not None else True
    i = _find_in([t.at(r, 0) for r in range(t.nrows)], v, 1 if approx else 0)
    if i is None:
        raise FuncError(NA)
    return t.at(i, col - 1)


@fn("HLOOKUP", mn=3, mx=4)
def _hlookup(ctx, a):
    v, t = scalar(a[0], ctx), a[1]
    if isinstance(v, Err):
        raise FuncError(v)
    if not isinstance(t, Range):
        raise FuncError(VALUE)
    row = integer(a[2], ctx)
    if row < 1:
        raise FuncError(VALUE)
    if row > t.nrows:
        raise FuncError(REF)
    approx = boolean(a[3], ctx) if len(a) > 3 and a[3] is not None else True
    i = _find_in([t.at(0, c) for c in range(t.ncols)], v, 1 if approx else 0)
    if i is None:
        raise FuncError(NA)
    return t.at(row - 1, i)


@fn("XLOOKUP", mn=3, mx=5)
def _xlookup(ctx, a):
    v, look, ret = scalar(a[0], ctx), a[1], a[2]
    if not isinstance(look, Range) or not isinstance(ret, Range):
        raise FuncError(VALUE)
    seq = _cells(look)
    mode = integer(a[4], ctx) if len(a) > 4 and a[4] is not None else 0
    i = _find_in(seq, v, 0)
    if i is None and mode in (-1, 1):
        cands = [(k, x) for k, x in enumerate(seq)
                 if x is not None and not isinstance(x, Err) and isinstance(x, str) == isinstance(v, str)]
        if mode == -1:      # el siguiente más pequeño
            le = [(k, x) for k, x in cands if compare(x, v) < 0]
            i = max(le, key=lambda kx: kx[1])[0] if le else None
        else:               # el siguiente más grande
            ge = [(k, x) for k, x in cands if compare(x, v) > 0]
            i = min(ge, key=lambda kx: kx[1])[0] if ge else None
    if i is None:
        if len(a) > 3 and a[3] is not None:
            return scalar(a[3], ctx)
        raise FuncError(NA)
    if look.ncols == 1 and ret.nrows == look.nrows:
        return ret.at(i, 0) if ret.ncols == 1 else Range(ret.get, ret.sheet, ret.r1 + i, ret.c1, ret.r1 + i, ret.c2)
    if look.nrows == 1 and ret.ncols == look.ncols:
        return ret.at(0, i) if ret.nrows == 1 else Range(ret.get, ret.sheet, ret.r1, ret.c1 + i, ret.r2, ret.c1 + i)
    raise FuncError(VALUE)


@fn("LOOKUP", mn=2, mx=3)
def _lookup(ctx, a):
    v, look = scalar(a[0], ctx), a[1]
    if not isinstance(look, Range):
        raise FuncError(VALUE)
    vertical = look.nrows >= look.ncols
    seq = [look.at(r, 0) for r in range(look.nrows)] if vertical else [look.at(0, c) for c in range(look.ncols)]
    i = _find_in(seq, v, 1)
    if i is None:
        raise FuncError(NA)
    if len(a) > 2:
        r = a[2]
        if not isinstance(r, Range):
            raise FuncError(VALUE)
        return r.at(i, 0) if r.ncols == 1 else r.at(0, i)
    return look.at(i, look.ncols - 1) if vertical else look.at(look.nrows - 1, i)


@fn("MATCH", mn=2, mx=3)
def _match(ctx, a):
    v, look = scalar(a[0], ctx), a[1]
    if not isinstance(look, Range):
        raise FuncError(NA)
    mode = integer(a[2], ctx) if len(a) > 2 and a[2] is not None else 1
    i = _find_in(_cells(look), v, 0 if mode == 0 else (1 if mode > 0 else -1))
    if i is None:
        raise FuncError(NA)
    return float(i + 1)


@fn("INDEX", mn=2, mx=3)
def _index(ctx, a):
    t = a[0]
    if not isinstance(t, Range):
        raise FuncError(VALUE)
    r = integer(a[1], ctx) if a[1] is not None else 0
    c = integer(a[2], ctx) if len(a) > 2 and a[2] is not None else 0
    if t.nrows == 1 and len(a) == 2:
        r, c = 1, r
    if r < 0 or c < 0 or r > t.nrows or c > t.ncols:
        raise FuncError(REF)
    if r == 0 and c == 0:
        return t
    if r == 0:
        return Range(t.get, t.sheet, t.r1, t.c1 + c - 1, t.r2, t.c1 + c - 1)
    if c == 0:
        if t.ncols == 1:
            return t.at(r - 1, 0)
        return Range(t.get, t.sheet, t.r1 + r - 1, t.c1, t.r1 + r - 1, t.c2)
    return t.at(r - 1, c - 1)


def _ref_arg(ctx, node):
    if node[0] != "ref":
        v = ctx.ev(node)
        if isinstance(v, Range):
            return v
        raise FuncError(VALUE)
    return ctx.ev(node)


@fn("ROW", mx=1)
def _row(ctx, a):
    if not a:
        return float(ctx.row + 1)
    return float(_ref_arg(ctx, a[0]).r1 + 1)


@fn("COLUMN", mx=1)
def _column(ctx, a):
    if not a:
        return float(ctx.col + 1)
    return float(_ref_arg(ctx, a[0]).c1 + 1)


@fn("ROWS", mn=1, mx=1)
def _rows(ctx, a):
    return float(_ref_arg(ctx, a[0]).nrows)


@fn("COLUMNS", mn=1, mx=1)
def _columns(ctx, a):
    return float(_ref_arg(ctx, a[0]).ncols)


# información
def _info_value(ctx, node):
    v = ctx.ev(node)
    return scalar(v, ctx)


@fn("ISBLANK", mn=1, mx=1)
def _isblank(ctx, a):
    return _info_value(ctx, a[0]) is None


@fn("ISNUMBER", mn=1, mx=1)
def _isnumber(ctx, a):
    v = _info_value(ctx, a[0])
    return isinstance(v, float) and not isinstance(v, bool)


@fn("ISTEXT", mn=1, mx=1)
def _istext(ctx, a):
    return isinstance(_info_value(ctx, a[0]), str)


@fn("ISLOGICAL", mn=1, mx=1)
def _islogical(ctx, a):
    return isinstance(_info_value(ctx, a[0]), bool)


@fn("ISERROR", mn=1, mx=1)
def _iserror(ctx, a):
    return isinstance(_info_value(ctx, a[0]), Err)


@fn("ISNA", mn=1, mx=1)
def _isna(ctx, a):
    return _info_value(ctx, a[0]) == NA


@fn("ISEVEN", mn=1, mx=1)
def _iseven(ctx, a):
    return int(num(a[0], ctx)) % 2 == 0


@fn("ISODD", mn=1, mx=1)
def _isodd(ctx, a):
    return int(num(a[0], ctx)) % 2 == 1


@fn("NA", mx=0)
def _na(ctx, a):
    return NA


# finanzas
def _fin(a, ctx, idx, default=0.0):
    return num(a[idx], ctx) if len(a) > idx and a[idx] is not None else default


@fn("PMT", mn=3, mx=5)
def _pmt(ctx, a):
    rate, nper, pv = num(a[0], ctx), num(a[1], ctx), num(a[2], ctx)
    fv, typ = _fin(a, ctx, 3), _fin(a, ctx, 4)
    if nper == 0:
        raise FuncError(NUM)
    if rate == 0:
        return -(pv + fv) / nper
    f = (1 + rate) ** nper
    return -(rate * (pv * f + fv)) / ((1 + rate * typ) * (f - 1))


@fn("FV", mn=3, mx=5)
def _fv(ctx, a):
    rate, nper, pmt = num(a[0], ctx), num(a[1], ctx), num(a[2], ctx)
    pv, typ = _fin(a, ctx, 3), _fin(a, ctx, 4)
    if rate == 0:
        return -(pv + pmt * nper)
    f = (1 + rate) ** nper
    return -(pv * f + pmt * (1 + rate * typ) * (f - 1) / rate)


@fn("PV", mn=3, mx=5)
def _pv(ctx, a):
    rate, nper, pmt = num(a[0], ctx), num(a[1], ctx), num(a[2], ctx)
    fv, typ = _fin(a, ctx, 3), _fin(a, ctx, 4)
    if rate == 0:
        return -(fv + pmt * nper)
    f = (1 + rate) ** nper
    return -(fv + pmt * (1 + rate * typ) * (f - 1) / rate) / f


@fn("NPER", mn=3, mx=5)
def _nper(ctx, a):
    rate, pmt, pv = num(a[0], ctx), num(a[1], ctx), num(a[2], ctx)
    fv, typ = _fin(a, ctx, 3), _fin(a, ctx, 4)
    if rate == 0:
        if pmt == 0:
            raise FuncError(NUM)
        return -(pv + fv) / pmt
    z = pmt * (1 + rate * typ) / rate
    try:
        return math.log((z - fv) / (pv + z)) / math.log(1 + rate)
    except (ValueError, ZeroDivisionError):
        raise FuncError(NUM)


@fn("RATE", mn=3, mx=6)
def _rate(ctx, a):
    nper, pmt, pv = num(a[0], ctx), num(a[1], ctx), num(a[2], ctx)
    fv, typ = _fin(a, ctx, 3), _fin(a, ctx, 4)
    r = _fin(a, ctx, 5, 0.1)
    for _ in range(100):
        if abs(r) < 1e-12:
            f = pv + pmt * nper + fv
            df = pmt * nper * (nper - 1) / 2 + pv * nper
        else:
            q = (1 + r) ** nper
            f = pv * q + pmt * (1 + r * typ) * (q - 1) / r + fv
            df = pv * nper * (1 + r) ** (nper - 1) + pmt * typ * (q - 1) / r + \
                pmt * (1 + r * typ) * (nper * (1 + r) ** (nper - 1) * r - (q - 1)) / (r * r)
        if df == 0:
            break
        nr = r - f / df
        if abs(nr - r) < 1e-10:
            return nr
        r = nr
    raise FuncError(NUM)


@fn("NPV", mn=2)
def _npv(ctx, a):
    rate = num(a[0], ctx)
    return math.fsum(v / (1 + rate) ** (i + 1) for i, v in enumerate(numbers(a[1:], ctx)))


def _ipmt(rate, per, nper, pv, fv, typ):
    if per < 1 or per > nper:
        raise FuncError(NUM)
    pmt = _pmt(None, [rate, nper, pv, fv, typ])
    ip = _fv(None, [rate, per - 1, pmt, pv, typ]) * rate
    if typ == 1:
        ip = 0.0 if per == 1 else ip / (1 + rate)
    return ip


@fn("IPMT", mn=4, mx=6)
def _ipmt_f(ctx, a):
    rate, per, nper, pv = (num(a[i], ctx) for i in range(4))
    return _ipmt(rate, per, nper, pv, _fin(a, ctx, 4), _fin(a, ctx, 5))


@fn("PPMT", mn=4, mx=6)
def _ppmt(ctx, a):
    rate, per, nper, pv = (num(a[i], ctx) for i in range(4))
    fv, typ = _fin(a, ctx, 4), _fin(a, ctx, 5)
    return _pmt(None, [rate, nper, pv, fv, typ]) - _ipmt(rate, per, nper, pv, fv, typ)
