"""Formatos de número (como los de Excel) en español: coma decimal y punto de miles.

parse_input: lo que escribe el usuario → (valor, formato sugerido).
format_value: valor + código de formato de Excel → (texto, color o None).
"""
import datetime as _dt
import math
import re

from .functions import ERR_ES, Err, from_serial, to_serial

MONTHS = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre",
          "noviembre", "diciembre"]
MONTHS_SHORT = ["ene", "feb", "mar", "abr", "may", "jun", "jul", "ago", "sept", "oct", "nov", "dic"]
DAYS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
DAYS_SHORT = ["lun", "mar", "mié", "jue", "vie", "sáb", "dom"]

FMT_GENERAL = "General"
FMT_NUMBER = "#,##0.00"
FMT_INTEGER = "#,##0"
FMT_EURO = '#,##0.00 "€"'
FMT_PERCENT = "0%"
FMT_PERCENT2 = "0.00%"
FMT_DATE = "dd/mm/yyyy"
FMT_DATETIME = "dd/mm/yyyy hh:mm"
FMT_TIME = "hh:mm"
FMT_TEXT = "@"
COLORS = {"red": "#d00000", "rojo": "#d00000", "blue": "#0040d0", "azul": "#0040d0", "green": "#00a000",
          "verde": "#00a000", "black": None, "negro": None, "magenta": "#c000c0", "yellow": "#c0a000",
          "amarillo": "#c0a000", "cyan": "#00a0a0", "white": "#ffffff", "blanco": "#ffffff"}


# ================================================================ entrada
_RE_NUM = re.compile(r"^([+-]?)(\d{1,3}(?:\.\d{3})+|\d+)?(?:,(\d+))?(?:[eE]([+-]?\d+))?$")
_RE_NUM_DOT = re.compile(r"^([+-]?)(\d*)\.(\d+)(?:[eE]([+-]?\d+))?$")
_RE_DATE = re.compile(r"^(\d{1,2})[/-](\d{1,2})(?:[/-](\d{2,4}))?(?:\s+(\d{1,2}):(\d{2})(?::(\d{2}))?)?$")
_RE_ISO = re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$")
_RE_TIME = re.compile(r"^(\d{1,2}):(\d{2})(?::(\d{2}))?$")


def _number(s):
    """«1.234,5» → 1234.5 (o None)."""
    s = s.replace(" ", "").replace(" ", "")
    m = _RE_NUM.match(s)
    if m and (m.group(2) or m.group(3)):
        ip = (m.group(2) or "0").replace(".", "")
        v = float(f"{ip}.{m.group(3) or '0'}")
        if m.group(4):
            v *= 10 ** int(m.group(4))
        return -v if m.group(1) == "-" else v
    m = _RE_NUM_DOT.match(s)      # 3.5 (punto decimal) si no puede ser de miles
    if m and (m.group(2) or m.group(3)):
        v = float(f"{m.group(2) or '0'}.{m.group(3)}")
        if m.group(4):
            v *= 10 ** int(m.group(4))
        return -v if m.group(1) == "-" else v
    return None


def parse_input(s):
    """Texto escrito en una celda → (valor, formato que conviene ponerle o None)."""
    if s is None:
        return None, None
    raw = s
    s = s.strip()
    if s == "":
        return None, None
    if raw.startswith("'"):
        return raw[1:], None
    up = s.upper()
    if up in ("VERDADERO", "TRUE"):
        return True, None
    if up in ("FALSO", "FALSE"):
        return False, None
    # porcentaje
    if s.endswith("%"):
        v = _number(s[:-1])
        if v is not None:
            dec = s[:-1].split(",")[1] if "," in s else ""
            return v / 100, (FMT_PERCENT2 if len(dec.strip()) else FMT_PERCENT)
    # moneda
    if "€" in s:
        t = s.replace("€", "").strip()
        v = _number(t)
        if v is not None:
            return v, FMT_EURO
    v = _number(s)
    if v is not None:
        return v, None
    # fechas y horas
    m = _RE_DATE.match(s)
    if m:
        d, mo = int(m.group(1)), int(m.group(2))
        y = m.group(3)
        if y is None:
            y = _dt.date.today().year
        else:
            y = int(y)
            if y < 100:
                y += 2000 if y < 30 else 1900
        try:
            dt = _dt.datetime(y, mo, d, int(m.group(4) or 0), int(m.group(5) or 0), int(m.group(6) or 0))
        except ValueError:
            return raw, None
        return to_serial(dt), (FMT_DATETIME if m.group(4) else FMT_DATE)
    m = _RE_ISO.match(s)
    if m:
        try:
            dt = _dt.datetime(int(m.group(1)), int(m.group(2)), int(m.group(3)), int(m.group(4) or 0),
                              int(m.group(5) or 0), int(m.group(6) or 0))
        except ValueError:
            return raw, None
        return to_serial(dt), (FMT_DATETIME if m.group(4) else FMT_DATE)
    m = _RE_TIME.match(s)
    if m:
        h, mi, se = int(m.group(1)), int(m.group(2)), int(m.group(3) or 0)
        if mi < 60 and se < 60:
            return (h * 3600 + mi * 60 + se) / 86400, ("hh:mm:ss" if m.group(3) else FMT_TIME)
    return raw, None


# ================================================================ salida
def general(v):
    """Número en formato General (hasta 11 cifras, como Excel)."""
    if v == 0:
        return "0"
    a = abs(v)
    if a >= 1e11 or a < 1e-9:
        s = f"{v:.5E}"
        mant, exp = s.split("E")
        mant = mant.rstrip("0").rstrip(".")
        e = int(exp)
        return f"{mant.replace('.', ',')}E{'+' if e >= 0 else '-'}{abs(e):02d}"
    if v == int(v) and a < 1e15:
        return str(int(v))
    intdigits = int(math.floor(math.log10(a))) + 1 if a >= 1 else 1
    digits = max(0, 10 - intdigits)
    if a < 1:       # 0,000123 → que se vean cifras significativas
        digits = min(15, max(digits, 8 - int(math.floor(math.log10(a)))))
    s = f"{v:.{digits}f}".rstrip("0").rstrip(".")
    return s.replace(".", ",")


def _split_sections(fmt):
    out, cur, q = [], "", False
    i = 0
    while i < len(fmt):
        ch = fmt[i]
        if ch == '"':
            q = not q
        elif ch == "\\" and i + 1 < len(fmt):
            cur += fmt[i:i + 2]
            i += 2
            continue
        elif ch == ";" and not q:
            out.append(cur)
            cur = ""
            i += 1
            continue
        cur += ch
        i += 1
    out.append(cur)
    return out


_RE_BRACKET = re.compile(r"\[([^\]]*)\]")


def _clean_section(sec):
    """Quita [Rojo], [$€-C0A]… → (sección, color)."""
    color = None

    def repl(m):
        nonlocal color
        b = m.group(1)
        if b.lower() in COLORS:
            color = COLORS[b.lower()]
            return ""
        if b.startswith("$"):
            sym = b[1:].split("-")[0]
            return f'"{sym}"' if sym else ""
        if b.lower() in ("h", "hh", "m", "mm", "s", "ss"):
            return b
        return ""
    return _RE_BRACKET.sub(repl, sec), color


def _is_date_format(sec):
    stripped = re.sub(r'"[^"]*"|\\.', "", sec)
    return re.search(r"[dDyYhHsS]|(?<![0#?.,])[mM]", stripped) is not None and not re.search(r"[0#?]", stripped)


def format_value(v, fmt):
    """→ (texto, color)."""
    if v is None:
        return "", None
    if isinstance(v, bool):
        return ("VERDADERO" if v else "FALSO"), None
    if isinstance(v, Err):
        return ERR_ES.get(v.code, v.code), None
    if isinstance(v, str):
        if fmt and "@" in fmt:
            secs = _split_sections(fmt)
            sec = secs[3] if len(secs) > 3 else secs[0]
            if "@" in sec:
                return _literal(sec).replace("@", v), None
        return v, None
    if not fmt or fmt == "General" or fmt == "@":
        return general(v), None
    secs = _split_sections(fmt)
    if v < 0 and len(secs) > 1 and secs[1].strip():
        sec, val = secs[1], -v
    elif v == 0 and len(secs) > 2 and secs[2].strip():
        sec, val = secs[2], v
    else:
        sec, val = secs[0], v
    sec, color = _clean_section(sec)
    if sec.strip().lower() == "general":
        return general(val), color
    try:
        if _is_date_format(sec):
            return _format_date(val, sec), color
        return _format_number(val, sec), color
    except (ValueError, OverflowError):
        return "#" * 6, color


def _literal(sec):
    out = []
    i = 0
    while i < len(sec):
        ch = sec[i]
        if ch == '"':
            j = sec.index('"', i + 1) if '"' in sec[i + 1:] else len(sec)
            out.append(sec[i + 1:j])
            i = j + 1
            continue
        if ch == "\\" and i + 1 < len(sec):
            out.append(sec[i + 1])
            i += 2
            continue
        if ch == "_" and i + 1 < len(sec):
            out.append(" ")
            i += 2
            continue
        if ch == "*" and i + 1 < len(sec):
            i += 2
            continue
        out.append(ch)
        i += 1
    return "".join(out)


def _format_number(v, sec):
    # partes: literales y el código numérico (el primer tramo de 0 # ? . , y E)
    tokens = []      # ("lit", texto) o ("num", código)
    i = 0
    buf = ""
    numcode = None
    while i < len(sec):
        ch = sec[i]
        if ch == '"':
            j = sec.find('"', i + 1)
            j = len(sec) if j < 0 else j
            buf += sec[i + 1:j]
            i = j + 1
            continue
        if ch == "\\" and i + 1 < len(sec):
            buf += sec[i + 1]
            i += 2
            continue
        if ch == "_" and i + 1 < len(sec):
            buf += " "
            i += 2
            continue
        if ch == "*" and i + 1 < len(sec):
            i += 2
            continue
        if ch in "0#?.," and numcode is None:
            j = i
            while j < len(sec) and (sec[j] in "0#?.,"
                                    or (sec[j] in "eE" and j + 1 < len(sec) and sec[j + 1] in "+-")
                                    or (sec[j] in "+-" and j > 0 and sec[j - 1] in "eE")):
                j += 1
            tokens.append(("lit", buf))
            buf = ""
            numcode = sec[i:j]
            tokens.append(("num", numcode))
            i = j
            continue
        buf += ch
        i += 1
    tokens.append(("lit", buf))
    pct = sec.count("%") - sum(t[1].count("%") for t in tokens if t[0] == "lit" and '"' in t[1])
    if "%" in "".join(t[1] for t in tokens if t[0] == "lit"):
        v = v * 100 ** max(1, pct)
    if numcode is None:
        return "".join(t[1] for t in tokens)
    return "".join(t[1] if t[0] == "lit" else _num_code(v, t[1]) for t in tokens)


def _num_code(v, code):
    exp = None
    m = re.search(r"[eE][+-]", code)
    if m:
        exp = code[m.start():]
        code = code[:m.start()]
    # comas al final: dividir entre 1000
    while code.endswith(","):
        v /= 1000
        code = code[:-1]
    if "." in code:
        ip, dp = code.split(".", 1)
    else:
        ip, dp = code, ""
    thousands = "," in ip
    ip = ip.replace(",", "")
    ndec = sum(1 for ch in dp if ch in "0#?")
    min_dec = sum(1 for ch in dp if ch == "0")
    min_int = ip.count("0")
    neg = v < 0
    a = abs(v)
    if exp is not None:
        if a == 0:
            e = 0
        else:
            e = int(math.floor(math.log10(a)))
        mant = a / (10 ** e) if a else 0.0
        mant = round(mant, ndec)
        if mant >= 10:
            mant /= 10
            e += 1
        s = _fixed(mant, ndec, min_dec, max(min_int, 1), False)
        ed = len(exp) - 2
        s += "E" + ("-" if e < 0 else "+") + str(abs(e)).zfill(max(ed, 1))
        return ("-" if neg else "") + s
    s = _fixed(a, ndec, min_dec, min_int, thousands)
    if neg and any(ch.isdigit() and ch != "0" for ch in s):
        s = "-" + s
    return s


def _fixed(a, ndec, min_dec, min_int, thousands):
    r = _round_half_up(a, ndec)
    s = f"{r:.{ndec}f}"
    ip, _, dp = s.partition(".")
    if ndec > min_dec:
        dp = dp.rstrip("0")
        if len(dp) < min_dec:
            dp = dp.ljust(min_dec, "0")
    if ip == "0" and min_int == 0:
        ip = ""
    ip = ip.zfill(min_int)
    if thousands and ip:
        ip = f"{int(ip):,}".replace(",", ".") if ip.isdigit() else ip
    out = ip
    if dp:
        out += "," + dp
    elif ndec > 0 and min_dec == 0:
        pass
    return out if out else "0"


def _round_half_up(x, d):
    m = 10 ** d
    return math.floor(x * m + 0.5 + 1e-9) / m


def _format_date(v, sec):
    if v < 0:
        return "#" * 8
    d = from_serial(v)
    # redondeo a segundos
    d = d + _dt.timedelta(microseconds=500000)
    d = d.replace(microsecond=0)
    elapsed_h = "[h]" in sec.lower()
    ampm = "AM/PM" in sec.upper() or "A/P" in sec.upper()
    out = []
    i = 0
    s = sec
    low = s.lower()
    last_was_hour = False
    while i < len(s):
        ch = s[i]
        lc = ch.lower()
        if ch == '"':
            j = s.find('"', i + 1)
            j = len(s) if j < 0 else j
            out.append(s[i + 1:j])
            i = j + 1
            continue
        if ch == "\\" and i + 1 < len(s):
            out.append(s[i + 1])
            i += 2
            continue
        if low.startswith("am/pm", i):
            out.append("a. m." if d.hour < 12 else "p. m.")
            i += 5
            continue
        if low.startswith("a/p", i):
            out.append("a" if d.hour < 12 else "p")
            i += 3
            continue
        if lc in "ymdhs":
            j = i
            while j < len(s) and s[j].lower() == lc:
                j += 1
            n = j - i
            if lc == "y":
                out.append(str(d.year)[-2:] if n <= 2 else str(d.year))
            elif lc == "m":
                rest = low[j:].lstrip(' "')
                minutes = last_was_hour or rest.startswith("s") or low[j:j + 2] in (":s",) or \
                    re.match(r"[^dmy]*s", low[j:]) and not re.match(r"[^s]*[dy]", low[j:])
                if n <= 2 and minutes:
                    out.append(f"{d.minute:0{n}d}")
                elif n == 1:
                    out.append(str(d.month))
                elif n == 2:
                    out.append(f"{d.month:02d}")
                elif n == 3:
                    out.append(MONTHS_SHORT[d.month - 1])
                elif n == 5:
                    out.append(MONTHS[d.month - 1][0])
                else:
                    out.append(MONTHS[d.month - 1])
            elif lc == "d":
                if n == 1:
                    out.append(str(d.day))
                elif n == 2:
                    out.append(f"{d.day:02d}")
                elif n == 3:
                    out.append(DAYS_SHORT[d.weekday()])
                else:
                    out.append(DAYS[d.weekday()])
            elif lc == "h":
                h = d.hour
                if elapsed_h:
                    h = int(v * 24)
                elif ampm:
                    h = h % 12 or 12
                out.append(f"{h:0{min(n, 2)}d}")
            elif lc == "s":
                out.append(f"{d.second:0{min(n, 2)}d}")
            last_was_hour = lc == "h"
            i = j
            continue
        if ch in "[]":
            i += 1
            continue
        if ch == "." and i + 1 < len(s) and s[i + 1] == "0":     # décimas de segundo: no
            i += 1
            while i < len(s) and s[i] == "0":
                i += 1
            continue
        out.append(ch)
        if ch not in " :":
            last_was_hour = False if ch not in ":" else last_was_hour
        i += 1
    return "".join(out)


def local_to_canonical(fmt):
    """Código de formato del Excel en español («#.##0,00», «dd/mm/aaaa») → el de los archivos («#,##0.00»,
    «dd/mm/yyyy»). Lo usa TEXTO()."""
    out = []
    i = 0
    while i < len(fmt):
        ch = fmt[i]
        if ch == '"':
            j = fmt.find('"', i + 1)
            j = len(fmt) - 1 if j < 0 else j
            out.append(fmt[i:j + 1])
            i = j + 1
            continue
        if ch == "\\" and i + 1 < len(fmt):
            out.append(fmt[i:i + 2])
            i += 2
            continue
        if ch == ".":
            out.append(",")
        elif ch == ",":
            out.append(".")
        elif fmt[i:i + 2].lower() == "aa":
            j = i
            while j < len(fmt) and fmt[j] in "aA":
                j += 1
            out.append("y" * (j - i))
            i = j
            continue
        else:
            out.append(ch)
        i += 1
    return "".join(out)


def is_date_format(fmt):
    if not fmt or fmt in ("General", "@"):
        return False
    sec, _ = _clean_section(_split_sections(fmt)[0])
    return _is_date_format(sec)


def edit_text(v, fmt):
    """Texto para editar una celda con valor (no fórmula): como lo escribiría el usuario."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "VERDADERO" if v else "FALSO"
    if isinstance(v, str):
        p, _ = parse_input(v)
        return ("'" + v) if not isinstance(p, str) or v.startswith(("=", "'")) else v
    if isinstance(v, float):
        if fmt and is_date_format(fmt):
            d = from_serial(v)
            if v < 1:
                return f"{d.hour:02d}:{d.minute:02d}:{d.second:02d}" if d.second else f"{d.hour}:{d.minute:02d}"
            base = f"{d.day:02d}/{d.month:02d}/{d.year}"
            if abs(v - math.floor(v)) > 1e-9:
                base += f" {d.hour:02d}:{d.minute:02d}"
            return base
        if fmt and "%" in fmt:
            return general(v * 100) + " %"
        return general(v)
    return str(v)


__all__ = ["parse_input", "format_value", "general", "edit_text", "is_date_format", "to_serial"]
