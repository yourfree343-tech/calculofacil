"""Abrir y guardar hojas OpenDocument (.ods), el formato de LibreOffice (Excel también las abre).

Se conservan: valores, fórmulas (traducidas a OpenFormula: «of:=SUM([.A1:.A3])»), formatos de número (número,
moneda, porcentaje, fecha, hora, científico, texto), fuente, tamaño, negrita, cursiva, subrayado, tachado, colores,
relleno, bordes, alineación, ajuste de texto, sangría, celdas combinadas, anchos de columna, altos de fila, filas y
columnas ocultas, notas, inmovilizar paneles, zoom y la hoja activa.
Se avisa al abrir de lo que no se lee (gráficos, formato condicional, validaciones, filtros, imágenes…); al guardar,
la ventana avisa de que eso solo se guarda en .xlsx.
"""
import datetime as _dt
import io
import re
import zipfile
from dataclasses import replace
from xml.sax.saxutils import escape

import xml.etree.ElementTree as etree

from . import __version__
from . import formula as F
from .functions import ERR_ES, FUNCS, Err, from_serial, to_serial
from .numfmt import is_date_format
from .workbook import DEFAULT_COL_W, DEFAULT_ROW_H, DEFAULT_STYLE, Cell, Sheet, Style, Workbook

MIME = "application/vnd.oasis.opendocument.spreadsheet"
DEFAULT_FONT = ("Calibri", 11.0)
NS = {
    "office": "urn:oasis:names:tc:opendocument:xmlns:office:1.0",
    "style": "urn:oasis:names:tc:opendocument:xmlns:style:1.0",
    "text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0",
    "table": "urn:oasis:names:tc:opendocument:xmlns:table:1.0",
    "draw": "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0",
    "fo": "urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0",
    "xlink": "http://www.w3.org/1999/xlink",
    "dc": "http://purl.org/dc/elements/1.1/",
    "meta": "urn:oasis:names:tc:opendocument:xmlns:meta:1.0",
    "number": "urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0",
    "svg": "urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0",
    "of": "urn:oasis:names:tc:opendocument:xmlns:of:1.2",
    "config": "urn:oasis:names:tc:opendocument:xmlns:config:1.0",
    "chart": "urn:oasis:names:tc:opendocument:xmlns:chart:1.0",
    "tableooo": "http://openoffice.org/2009/table",
    "manifest": "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0",
}
NS_DECL = " ".join(f'xmlns:{k}="{v}"' for k, v in NS.items() if k != "manifest")
PX_PER_PT = 96 / 72
MAX_REPEAT_STYLED = 2000      # celdas vacías con formato repetidas: más que esto es «toda la fila» y se ignora


def q(name):
    pre, local = name.split(":")
    return "{%s}%s" % (NS[pre], local)


def _local(el):
    return el.tag.rsplit("}", 1)[-1] if isinstance(el.tag, str) else ""


def to_pt(v):
    if not v:
        return None
    m = re.match(r"\s*(-?[\d.]+)\s*(cm|mm|in|inch|pt|pc|px)?\s*$", v)
    if not m:
        return None
    n, u = float(m.group(1)), m.group(2) or "pt"
    return n * {"cm": 72 / 2.54, "mm": 72 / 25.4, "in": 72, "inch": 72, "pt": 1, "pc": 12, "px": 0.75}[u]


def _attr(v):
    return escape(str(v), {'"': "&quot;"})


# ================================================================ fórmulas
def formula_to_ods(canonical):
    """«=SUM(A1:A3)» → «of:=SUM([.A1:.A3])»."""
    try:
        toks = F.tokenize(canonical[1:], "en")
    except F.FormulaError:
        return "of:" + canonical
    out = []
    for t in toks:
        if t.type == "ref":
            out.append(_ref_to_ods(t.value))
        elif t.type == "sep":
            out.append(";")
        elif t.type == "bool":
            out.append("TRUE()" if t.value else "FALSE()")
        elif t.type == "func":
            out.append(t.value)
        else:
            out.append(t.text)
    return "of:=" + "".join(out)


def _ref_to_ods(ref):
    def cell(r, c, ar, ac):
        return f"{'$' if ac else ''}{F.col_name(c)}{'$' if ar else ''}{r + 1}"
    sh = _quote_sheet(ref.sheet) if ref.sheet else ""
    if ref.kind == "cell":
        return f"[{sh}.{cell(ref.r1, ref.c1, ref.ar1, ref.ac1)}]"
    if ref.kind == "range":
        return f"[{sh}.{cell(ref.r1, ref.c1, ref.ar1, ref.ac1)}:.{cell(ref.r2, ref.c2, ref.ar2, ref.ac2)}]"
    if ref.kind == "cols":
        return (f"[{sh}.{'$' if ref.ac1 else ''}{F.col_name(ref.c1)}$1:"
                f".{'$' if ref.ac2 else ''}{F.col_name(ref.c2)}${F.MAX_ROWS}]")
    return f"[{sh}.$A{'$' if ref.ar1 else ''}{ref.r1 + 1}:.${F.col_name(F.MAX_COLS - 1)}{'$' if ref.ar2 else ''}{ref.r2 + 1}]"


def _quote_sheet(name):
    if re.fullmatch(r"[A-Za-z_À-ÿ][A-Za-z0-9_À-ÿ]*", name):
        return name
    return "'" + name.replace("'", "''") + "'"


_RE_ODS_PART = re.compile(r"^(\$?(?:'(?:[^']|'')*'|[^.'\[\]]+))?\.(\$?[A-Za-z]{0,3}\$?\d*)$")


def _part(text):
    m = _RE_ODS_PART.match(text.strip())
    if not m:
        return None
    sheet = m.group(1)
    if sheet:
        sheet = sheet.lstrip("$")
        if sheet.startswith("'"):
            sheet = sheet[1:-1].replace("''", "'")
    return sheet, m.group(2)


def _ref_from_ods(body):
    """«.A1:.B2», «$Hoja2.A1», «'Mi hoja'.A$1:.B$5» → texto de referencia de Excel («Hoja2!A1»)."""
    parts, cur, quote = [], "", False
    for ch in body:
        if ch == "'":
            quote = not quote
        if ch == ":" and not quote:
            parts.append(cur)
            cur = ""
        else:
            cur += ch
    parts.append(cur)
    got = [_part(p) for p in parts]
    if not got or any(g is None for g in got):
        return None
    sheet = got[0][0]
    cells = [g[1] for g in got]
    if len(cells) == 2:
        a, b = cells
        # columnas o filas enteras escritas como A$1:A$1048576
        ma, mb = re.match(r"(\$?)([A-Za-z]+)\$?(\d+)$", a), re.match(r"(\$?)([A-Za-z]+)\$?(\d+)$", b)
        if ma and mb and ma.group(3) == "1" and mb.group(3) == str(F.MAX_ROWS):
            body = f"{ma.group(1)}{ma.group(2)}:{mb.group(1)}{mb.group(2)}"
        elif ma and mb and ma.group(2).upper() == "A" and F.col_index(mb.group(2).upper()) == F.MAX_COLS - 1:
            body = f"{a[a.index(ma.group(2)) + 1:]}:{b[b.index(mb.group(2)) + 1:]}"
        else:
            body = f"{a}:{b}"
    else:
        body = cells[0]
    return (F.quote_sheet(sheet) + "!" if sheet else "") + body


def formula_from_ods(text):
    """«of:=SUM([.A1:.A3];2)» → «=SUM(A1:A3,2)» (o None si no se entiende)."""
    if not text:
        return None
    m = re.match(r"^([a-z]+):(=.*)$", text, re.S)
    if m:
        if m.group(1) not in ("of", "msoxl", "ooow"):
            return None
        text = m.group(2)
    if not text.startswith("="):
        text = "=" + text
    out, i, n = [], 1, len(text)
    while i < n:
        ch = text[i]
        if ch == '"':
            j = i + 1
            while j < n:
                if text[j] == '"':
                    if j + 1 < n and text[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            out.append(text[i:j + 1])
            i = j + 1
        elif ch == "[":
            j = text.find("]", i)
            if j < 0:
                return None
            ref = _ref_from_ods(text[i + 1:j])
            if ref is None:
                return None
            out.append(ref)
            i = j + 1
        elif ch == ";":
            out.append(",")
            i += 1
        else:
            out.append(ch)
            i += 1
    f = "".join(out)
    f = re.sub(r"\b(TRUE|FALSE)\(\)", r"\1", f, flags=re.I)
    f = re.sub(r"\b(?:COM\.MICROSOFT\.|_xlfn\.|ORG\.OPENOFFICE\.)", "", f, flags=re.I)
    return "=" + f


# ================================================================ formatos de número
_DATE_TOKENS = re.compile(r"(?i)\[h+\]|\[m+\]|\[s+\]|yyyy|yy|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|am/pm|a/p")


def _sections(fmt):
    out, cur, quote, i = [], "", False, 0
    while i < len(fmt):
        ch = fmt[i]
        if ch == '"':
            quote = not quote
        elif ch == "\\" and i + 1 < len(fmt):
            cur += fmt[i:i + 2]
            i += 2
            continue
        if ch == ";" and not quote:
            out.append(cur)
            cur = ""
        else:
            cur += ch
        i += 1
    out.append(cur)
    return out


def _scan(sec):
    """Sección de un formato de Excel → lista de (tipo, texto): lit, num, date, color, cur."""
    out, i, n = [], 0, len(sec)
    date = is_date_format(sec)
    while i < n:
        ch = sec[i]
        if ch == '"':
            j = sec.find('"', i + 1)
            j = n if j < 0 else j
            out.append(("lit", sec[i + 1:j]))
            i = j + 1
        elif ch == "\\" and i + 1 < n:
            out.append(("lit", sec[i + 1]))
            i += 2
        elif ch == "_" and i + 1 < n:            # espacio del ancho de un carácter
            out.append(("lit", " "))
            i += 2
        elif ch == "*" and i + 1 < n:            # relleno: se ignora
            i += 2
        elif ch == "[":
            j = sec.find("]", i)
            j = n if j < 0 else j
            inner = sec[i + 1:j]
            if inner.startswith("$"):
                sym = inner[1:].split("-")[0]
                if sym:
                    out.append(("cur", sym))
            elif re.fullmatch(r"(?i)h+|m+|s+", inner):
                out.append(("date", "[" + inner.lower() + "]"))
            elif not inner.startswith(("<", ">", "=")):
                out.append(("color", inner.lower()))
            i = j + 1
        elif date:
            m = _DATE_TOKENS.match(sec, i)
            if m:
                out.append(("date", m.group(0).lower()))
                i = m.end()
            elif ch == "." and i + 1 < n and sec[i + 1] == "0":    # décimas de segundo
                j = i + 1
                while j < n and sec[j] == "0":
                    j += 1
                out.append(("date", sec[i:j]))
                i = j
            else:
                out.append(("lit", ch))
                i += 1
        else:
            m = re.match(r"[#0?,]*\.?[#0?]*(?:[eE][+-][0#]+)?%?", sec[i:])
            if m and m.group(0) and re.search(r"[#0?]", m.group(0)):
                out.append(("num", m.group(0)))
                i += len(m.group(0))
            elif ch == "%":
                out.append(("num", "%"))
                i += 1
            elif ch in "€$£¥":
                out.append(("cur", ch))
                i += 1
            elif ch == "@":
                out.append(("text", "@"))
                i += 1
            else:
                out.append(("lit", ch))
                i += 1
    return out


def _merge_lit(items):
    res = []
    for k, v in items:
        if k == "lit" and res and res[-1][0] == "lit":
            res[-1] = ("lit", res[-1][1] + v)
        else:
            res.append((k, v))
    return res


def _number_xml(code):
    """«#,##0.00» → <number:number …/> (o científico)."""
    pct = code.endswith("%")
    code = code.rstrip("%")
    m = re.match(r"([#0?,]*)(?:\.([#0?]*))?(?:[eE][+-]([0#]+))?$", code)
    if not m:
        return '<number:number number:min-integer-digits="1"/>', pct
    ip, dp, exp = m.group(1) or "", m.group(2) or "", m.group(3)
    grouping = "," in ip.strip(",")
    min_int = ip.count("0")
    dec = len(dp)
    min_dec = dp.count("0")
    attrs = f' number:decimal-places="{dec}" number:min-decimal-places="{min_dec}" number:min-integer-digits="{min_int}"'
    if grouping:
        attrs += ' number:grouping="true"'
    if exp:
        return f'<number:scientific-number{attrs} number:min-exponent-digits="{len(exp)}"/>', pct
    return f"<number:number{attrs}/>", pct


_DATE_XML = {
    "yyyy": '<number:year number:style="long"/>', "yy": "<number:year/>",
    "mmmmm": '<number:month number:textual="true"/>', "mmmm": '<number:month number:style="long" number:textual="true"/>',
    "mmm": '<number:month number:textual="true"/>', "mm": '<number:month number:style="long"/>', "m": "<number:month/>",
    "dddd": '<number:day-of-week number:style="long"/>', "ddd": "<number:day-of-week/>",
    "dd": '<number:day number:style="long"/>', "d": "<number:day/>",
    "hh": '<number:hours number:style="long"/>', "h": "<number:hours/>",
    "ss": '<number:seconds number:style="long"/>', "s": "<number:seconds/>",
    "am/pm": "<number:am-pm/>", "a/p": "<number:am-pm/>",
}


def _section_style(name, sec, extra=""):
    """→ (etiqueta, xml del estilo de número) de una sección; o None para «General»."""
    items = _merge_lit(_scan(sec))
    kinds = {k for k, _v in items}
    color = next((v for k, v in items if k == "color"), None)
    props = ""
    if color:
        hexc = {"red": "#ff0000", "rojo": "#ff0000", "blue": "#0000ff", "azul": "#0000ff", "green": "#00ff00",
                "verde": "#00ff00", "magenta": "#ff00ff", "yellow": "#ffff00", "amarillo": "#ffff00",
                "cyan": "#00ffff", "white": "#ffffff", "blanco": "#ffffff", "black": "#000000",
                "negro": "#000000"}.get(color)
        if hexc:
            props = f'<style:text-properties fo:color="{hexc}"/>'
    body = []
    if "text" in kinds:
        for k, v in items:
            body.append("<number:text-content/>" if k == "text" else
                        f"<number:text>{escape(v)}</number:text>" if k in ("lit", "cur") else "")
        return "number:text-style", (f'<number:text-style style:name="{name}">{props}{"".join(body)}'
                                     f"{extra}</number:text-style>")
    if "date" in kinds:
        dates = [v for k, v in items if k == "date"]
        is_time = all(d.startswith(("h", "s", "[", "am", "a/", ".")) or
                      d in ("m", "mm") for d in dates) and not any(d.startswith(("d", "y")) for d in dates)
        tag = "number:time-style" if is_time else "number:date-style"
        out = []
        for idx, (k, v) in enumerate(items):
            if k == "date":
                if v in ("m", "mm") and _minute_at(items, idx):
                    out.append('<number:minutes number:style="long"/>' if v == "mm" else "<number:minutes/>")
                elif v.startswith("["):
                    letter = v[1]
                    out.append({"h": '<number:hours number:style="long"/>', "m": '<number:minutes number:style="long"/>',
                                "s": '<number:seconds number:style="long"/>'}[letter])
                elif v.startswith("."):
                    if out and "seconds" in out[-1]:
                        out[-1] = out[-1].replace("/>", f' number:decimal-places="{len(v) - 1}"/>')
                else:
                    out.append(_DATE_XML.get(v, ""))
            elif k in ("lit", "cur"):
                out.append(f"<number:text>{escape(v)}</number:text>")
        attrs = ' number:truncate-on-overflow="false"' if any(d.startswith("[") for d in dates) else ""
        return tag, f'<{tag} style:name="{name}"{attrs}>{props}{"".join(out)}{extra}</{tag}>'
    nums = [v for k, v in items if k == "num"]
    if not nums:
        if not sec.strip() or sec.strip().lower() == "general":
            return None
        return "number:number-style", (f'<number:number-style style:name="{name}">{props}'
                                       f'<number:text>{escape(sec)}</number:text>{extra}</number:number-style>')
    pct = any(v.endswith("%") for v in nums)
    cur = any(k == "cur" or (k == "lit" and re.search(r"[€$£¥]", v)) for k, v in items)
    tag = "number:percentage-style" if pct else "number:currency-style" if cur else "number:number-style"
    out = []
    for k, v in items:
        if k == "num":
            if v == "%":
                out.append("<number:text>%</number:text>")
                continue
            xml, has_pct = _number_xml(v)
            out.append(xml)
            if has_pct:
                out.append("<number:text>%</number:text>")
        elif k == "cur":
            out.append(f"<number:currency-symbol>{escape(v)}</number:currency-symbol>")
        elif k == "lit":
            if cur and re.search(r"[€$£¥]", v):
                for piece in re.split(r"([€$£¥])", v):
                    if piece in ("€", "$", "£", "¥"):
                        out.append(f"<number:currency-symbol>{piece}</number:currency-symbol>")
                    elif piece:
                        out.append(f"<number:text>{escape(piece)}</number:text>")
            else:
                out.append(f"<number:text>{escape(v)}</number:text>")
    return tag, f'<{tag} style:name="{name}">{props}{"".join(out)}{extra}</{tag}>'


def _minute_at(items, idx):
    """¿La «m» de la posición idx son minutos? (detrás de horas o delante de segundos)."""
    for k, v in reversed(items[:idx]):
        if k == "date":
            if v.startswith("h") or v.startswith("[h"):
                return True
            break
    for k, v in items[idx + 1:]:
        if k == "date":
            return v.startswith("s") or v.startswith("[s")
    return False


def format_to_ods(fmt, base):
    """Formato de Excel → (etiqueta, [xml de estilos]) con nombre `base`; None si es «General»."""
    secs = _sections(fmt)
    if len(secs) == 1:
        res = _section_style(base, secs[0])
        return None if res is None else (res[0], [res[1]])
    styles = []
    pos = _section_style(base + "P0", secs[0])
    neg = _section_style(base + "P1", secs[1]) if secs[1].strip() else None
    if pos is None:
        pos = ("number:number-style", f'<number:number-style style:name="{base}P0"><number:number '
                                      f'number:min-integer-digits="1"/></number:number-style>')
    if neg is None:
        return pos[0], [pos[1].replace(f'"{base}P0"', f'"{base}"')]
    # el negativo de Excel lleva el signo escrito; en OpenDocument también
    styles.append(neg[1])
    maps = f'<style:map style:condition="value()&lt;0" style:apply-style-name="{base}P1"/>'
    main = pos[1].replace(f'"{base}P0"', f'"{base}"')
    close = f"</{pos[0]}>"
    main = main[: main.rfind(close)] + maps + close
    styles.append(main)
    return pos[0], styles


def _style_to_format(el, styles):
    """Estilo de número de OpenDocument → formato de Excel."""
    tag = _local(el)
    color = ""
    tp = el.find(q("style:text-properties"))
    if tp is not None and tp.get(q("fo:color")):
        c = tp.get(q("fo:color")).lower()
        color = {"#ff0000": "[Red]", "#0000ff": "[Blue]", "#00ff00": "[Green]"}.get(c, "[Red]" if c.startswith("#c")
                                                                                  or c.startswith("#f") else "")
    out = []
    dates = tag in ("date-style", "time-style")
    for ch in el:
        t = _local(ch)
        if t == "number":
            dec = int(ch.get(q("number:decimal-places")) or 0)
            min_dec = int(ch.get(q("number:min-decimal-places")) or dec)
            mi = int(ch.get(q("number:min-integer-digits")) or 1)
            ip = ("#,##0" if mi <= 1 else "#," + "#" * max(0, 3 - mi) + "0" * mi) \
                if ch.get(q("number:grouping")) == "true" else "0" * max(1, mi)
            dp = "0" * min_dec + "#" * max(0, dec - min_dec)
            out.append(ip + ("." + dp if dp else ""))
        elif t == "scientific-number":
            dec = int(ch.get(q("number:decimal-places")) or 0)
            exp = int(ch.get(q("number:min-exponent-digits")) or 2)
            out.append("0" + ("." + "0" * dec if dec else "") + "E+" + "0" * exp)
        elif t == "text":
            txt = ch.text or ""
            if tag == "percentage-style" and "%" in txt:
                out.append(txt.replace("%", "") and _lit(txt.replace("%", "")))
                out.append("%")
            elif txt:
                out.append(_lit(txt, dates))
        elif t == "currency-symbol":
            out.append('"' + (ch.text or "€") + '"')
        elif t == "text-content":
            out.append("@")
        elif t == "year":
            out.append("yyyy" if ch.get(q("number:style")) == "long" else "yy")
        elif t == "month":
            long_ = ch.get(q("number:style")) == "long"
            if ch.get(q("number:textual")) == "true":
                out.append("mmmm" if long_ else "mmm")
            else:
                out.append("mm" if long_ else "m")
        elif t == "day":
            out.append("dd" if ch.get(q("number:style")) == "long" else "d")
        elif t == "day-of-week":
            out.append("dddd" if ch.get(q("number:style")) == "long" else "ddd")
        elif t == "hours":
            h = "hh" if ch.get(q("number:style")) == "long" else "h"
            out.append(f"[{h}]" if el.get(q("number:truncate-on-overflow")) == "false" else h)
        elif t == "minutes":
            out.append("mm" if ch.get(q("number:style")) == "long" else "m")
        elif t == "seconds":
            s = "ss" if ch.get(q("number:style")) == "long" else "s"
            dec = int(ch.get(q("number:decimal-places")) or 0)
            out.append(s + ("." + "0" * dec if dec else ""))
        elif t == "am-pm":
            out.append("AM/PM")
        elif t == "fraction":
            out.append("# ?/?")
        elif t == "boolean":
            out.append("General")
    fmt = color + "".join(out)
    if tag == "percentage-style" and "%" not in fmt:
        fmt += "%"
    # secciones de Excel a partir de style:map (negativos)
    for mp in el.findall(q("style:map")):
        cond = mp.get(q("style:condition")) or ""
        other = styles.get(mp.get(q("style:apply-style-name")))
        if other is None:
            continue
        sub = _style_to_format(other, styles)
        if cond.replace(" ", "") in ("value()<0",):
            return fmt + ";" + sub
        if cond.replace(" ", "") in ("value()>=0", "value()>0"):
            return sub + ";" + fmt
    return fmt or "General"


def _lit(txt, dates=False):
    if dates and re.fullmatch(r"[ \-/:.,]+", txt):
        return txt
    if re.fullmatch(r"[ \-()]+", txt):
        return txt
    return '"' + txt.replace('"', "") + '"'


# ================================================================ abrir
class _Reader:
    def __init__(self, data):
        self.z = zipfile.ZipFile(io.BytesIO(data))
        names = set(self.z.namelist())
        if "content.xml" not in names:
            raise ValueError("falta content.xml")
        self.content = etree.fromstring(self.z.read("content.xml"))
        self.styles_xml = etree.fromstring(self.z.read("styles.xml")) if "styles.xml" in names else None
        self.settings = etree.fromstring(self.z.read("settings.xml")) if "settings.xml" in names else None
        self.notes = set()
        self.unknown = set()
        self.styles = {}          # (familia, nombre) → elemento
        self.defaults = {}
        self.numstyles = {}       # nombre → elemento number:*-style
        self.fonts = {}
        self.cell_cache = {}
        for root in (self.styles_xml, self.content):
            if root is None:
                continue
            for ff in root.iter(q("style:font-face")):
                fam = (ff.get(q("svg:font-family")) or "").strip("'\"")
                if fam:
                    self.fonts[ff.get(q("style:name"))] = fam
            for box in list(root.iter(q("office:styles"))) + list(root.iter(q("office:automatic-styles"))):
                for el in box:
                    tag = _local(el)
                    if el.tag == q("style:style"):
                        self.styles[(el.get(q("style:family")), el.get(q("style:name")))] = el
                        if el.get(q("style:family")) == "table-cell" and el.find(q("style:map")) is not None:
                            self.notes.add("formato condicional")
                    elif el.tag == q("style:default-style"):
                        self.defaults[el.get(q("style:family"))] = el
                    elif el.tag.startswith("{%s}" % NS["number"]) and tag.endswith("-style"):
                        self.numstyles[el.get(q("style:name"))] = el

    # ------------------------------------------------------------ estilos de celda
    def _cell_props(self, name):
        chain, seen = [], set()
        while name and ("table-cell", name) in self.styles and name not in seen:
            seen.add(name)
            el = self.styles[("table-cell", name)]
            chain.append(el)
            name = el.get(q("style:parent-style-name")) or ("Default" if name != "Default" else None)
        props = {"text": {}, "cell": {}, "para": {}, "num": None}
        layers = ([self.defaults["table-cell"]] if "table-cell" in self.defaults else []) + list(reversed(chain))
        for el in layers:
            for key, tag in (("text", "style:text-properties"), ("cell", "style:table-cell-properties"),
                             ("para", "style:paragraph-properties")):
                p = el.find(q(tag))
                if p is not None:
                    props[key].update(p.attrib)
            if el.get(q("style:data-style-name")):
                props["num"] = el.get(q("style:data-style-name"))
        return props

    def _style(self, name):
        if name in self.cell_cache:
            return self.cell_cache[name]
        p = self._cell_props(name)
        t, c, pa = p["text"], p["cell"], p["para"]
        fam = None
        if t.get(q("style:font-name")):
            fam = self.fonts.get(t[q("style:font-name")], t[q("style:font-name")])
        elif t.get(q("fo:font-family")):
            fam = t[q("fo:font-family")].strip("'\"")
        size = to_pt(t.get(q("fo:font-size")))
        color = t.get(q("fo:color"))
        if color and (not color.startswith("#") or color.lower() == "#000000"):
            color = None
        fill = c.get(q("fo:background-color"))
        if fill and (not fill.startswith("#") or fill.lower() == "#ffffff"):
            fill = None
        halign = {"center": "center", "end": "right", "right": "right", "start": "left",
                  "left": "left"}.get(pa.get(q("fo:text-align")) or "")
        if c.get(q("style:text-align-source")) == "value-type":
            halign = None
        valign = {"top": "top", "middle": "center", "bottom": "bottom"}.get(c.get(q("style:vertical-align")) or "",
                                                                             "bottom")
        borders = []
        for side in ("top", "right", "bottom", "left"):
            v = c.get(q("fo:border-" + side)) or c.get(q("fo:border"))
            borders.append(_border_in(v))
        indent = to_pt(pa.get(q("fo:margin-left")))
        fmt = "General"
        if p["num"] and p["num"] in self.numstyles:
            try:
                fmt = _style_to_format(self.numstyles[p["num"]], self.numstyles) or "General"
            except Exception:
                fmt = "General"
        if fmt.endswith(";") or fmt == "":
            fmt = "General"
        st = Style(font=fam if fam and fam != DEFAULT_FONT[0] else None,
                   size=size if size and abs(size - DEFAULT_FONT[1]) > 0.01 else None,
                   bold=(t.get(q("fo:font-weight")) or "normal") not in ("normal", "400"),
                   italic=t.get(q("fo:font-style")) in ("italic", "oblique"),
                   underline=(t.get(q("style:text-underline-style")) or "none") != "none",
                   strike=(t.get(q("style:text-line-through-style")) or "none") != "none",
                   color=color, fill=fill, halign=halign, valign=valign,
                   wrap=c.get(q("fo:wrap-option")) == "wrap", fmt=fmt, borders=tuple(borders),
                   indent=int(round(indent / 9)) if indent else 0)
        self.cell_cache[name] = st
        return st

    def _col_width(self, name):
        el = self.styles.get(("table-column", name))
        if el is not None:
            p = el.find(q("style:table-column-properties"))
            if p is not None and to_pt(p.get(q("style:column-width"))):
                return int(round(to_pt(p.get(q("style:column-width"))) * PX_PER_PT))
        return None

    def _row_height(self, name):
        el = self.styles.get(("table-row", name))
        if el is not None:
            p = el.find(q("style:table-row-properties"))
            if p is not None and p.get(q("style:use-optimal-row-height")) != "true" and \
                    to_pt(p.get(q("style:row-height"))):
                return int(round(to_pt(p.get(q("style:row-height"))) * PX_PER_PT))
        return None

    # ------------------------------------------------------------ hojas
    def read(self):
        body = self.content.find(q("office:body"))
        ss = body.find(q("office:spreadsheet")) if body is not None else None
        if ss is None:
            raise ValueError("no es una hoja de cálculo")
        sheets = []
        for t in ss.findall(q("table:table")):
            sheets.append(self._sheet(t))
        if not sheets:
            sheets = [Sheet("Hoja1")]
        if ss.find(q("table:content-validations")) is not None:
            self.notes.add("listas desplegables y validaciones")
        if ss.find(q("table:database-ranges")) is not None and \
                ss.find(".//" + q("table:filter")) is not None:
            self.notes.add("filtros")
        if ss.find(q("table:named-expressions")) is not None and \
                len(ss.find(q("table:named-expressions"))):
            self.notes.add("nombres definidos (las fórmulas que los usan darán #¿NOMBRE?)")
        if ss.find(".//" + q("table:data-pilot-table")) is not None:
            self.notes.add("tablas dinámicas")
        wb = Workbook(sheets)
        self._settings(wb)
        warns = sorted(self.notes)
        if self.unknown:
            warns.append("funciones que CálculoFácil todavía no conoce: " + ", ".join(sorted(self.unknown)[:8]))
        return wb, warns

    def _sheet(self, t):
        s = Sheet(t.get(q("table:name")) or "Hoja")
        cells, widths, hidden_cols = {}, {}, set()
        heights, hidden_rows, merges, notes = {}, set(), [], {}
        c = 0
        self.col_default = {}
        for col in t.iter(q("table:table-column")):
            rep = int(col.get(q("table:number-columns-repeated")) or 1)
            dflt = col.get(q("table:default-cell-style-name"))
            if dflt and dflt != "Default" and c < 16384:
                for k in range(min(rep, 16384 - c, 1024)):
                    self.col_default[c + k] = dflt
            w = self._col_width(col.get(q("table:style-name")))
            hide = col.get(q("table:visibility")) in ("collapse", "filter")
            if rep <= 256:          # un tramo más largo es el ancho por defecto del resto de la hoja
                for k in range(min(rep, 16384 - c)):
                    if w is not None and abs(w - DEFAULT_COL_W) > 1:
                        widths[c + k] = w
                    if hide:
                        hidden_cols.add(c + k)
            c += rep
            if c >= 16384:
                break
        r = 0
        for row in _rows(t):
            rep = int(row.get(q("table:number-rows-repeated")) or 1)
            if r >= F.MAX_ROWS:
                break
            has_data = any(_cell_has_data(x) for x in row)
            if not has_data and rep > 1:
                h = self._row_height(row.get(q("table:style-name")))
                if rep <= 1000:
                    for k in range(rep):
                        if h is not None and abs(h - DEFAULT_ROW_H) > 1:
                            heights[r + k] = h
                        if row.get(q("table:visibility")) in ("collapse", "filter"):
                            hidden_rows.add(r + k)
                r += rep
                continue
            for k in range(min(rep, 1000)):
                rr = r + k
                h = self._row_height(row.get(q("table:style-name")))
                if h is not None and abs(h - DEFAULT_ROW_H) > 1:
                    heights[rr] = h
                if row.get(q("table:visibility")) in ("collapse", "filter"):
                    hidden_rows.add(rr)
                self._row(row, rr, cells, merges, notes, t)
            r += rep
        s.cells = cells
        s.col_widths, s.row_heights = widths, heights
        s.hidden_cols, s.hidden_rows = frozenset(hidden_cols), frozenset(hidden_rows)
        s.merges = merges
        s.notes = notes
        if t.find(".//" + q("draw:frame")) is not None:
            if t.find(".//" + q("draw:object")) is not None:
                self.notes.add("gráficos")
            if t.find(".//" + q("draw:image")) is not None:
                self.notes.add("imágenes")
        if t.find(q("table:table-source")) is not None:
            self.notes.add("vínculos a otros archivos")
        if t.get(q("table:protected")) == "true":
            self.notes.add("protección de hojas")
        for el in t.iter():
            if isinstance(el.tag, str) and el.tag.endswith("}conditional-formats"):
                self.notes.add("formato condicional")
                break
        return s

    def _row(self, row, r, cells, merges, notes, table):
        c = 0
        for cell in row:
            tag = cell.tag
            if tag not in (q("table:table-cell"), q("table:covered-table-cell")):
                continue
            rep = int(cell.get(q("table:number-columns-repeated")) or 1)
            if c >= F.MAX_COLS:
                break
            has = _cell_has_data(cell)
            if tag == q("table:covered-table-cell") or (not has and rep > MAX_REPEAT_STYLED):
                c += rep
                continue
            for k in range(min(rep, F.MAX_COLS - c)):
                cc = c + k
                stname = cell.get(q("table:style-name")) or self._default_cell_style(table, cc)
                st = self._style(stname) if stname else DEFAULT_STYLE
                v, formula = self._value(cell, st)
                if v is not None and formula is None and isinstance(v, float) and \
                        cell.get(q("office:value-type")) in ("date", "time") and st.fmt == "General":
                    st = replace(st, fmt="dd/mm/yyyy" if cell.get(q("office:value-type")) == "date" else "hh:mm")
                if v is None and formula is None:
                    if st != DEFAULT_STYLE:
                        cells[(r, cc)] = Cell(None, None, st)
                else:
                    cells[(r, cc)] = Cell(v if formula is None else None, formula, st)
                cs = int(cell.get(q("table:number-columns-spanned")) or 1)
                rs = int(cell.get(q("table:number-rows-spanned")) or 1)
                if cs > 1 or rs > 1:
                    merges.append((r, cc, r + rs - 1, cc + cs - 1))
                ann = cell.find(q("office:annotation"))
                if ann is not None:
                    txt = "\n".join(_ptext(p) for p in ann.findall(q("text:p"))).strip()
                    if txt:
                        notes[(r, cc)] = txt
            c += rep

    def _default_cell_style(self, table, c):
        return self.col_default.get(c)

    def _value(self, cell, st):
        f = cell.get(q("table:formula"))
        if f:
            canon = formula_from_ods(f)
            if canon is not None:
                for name in re.findall(r"([A-Za-z_][A-Za-z0-9_.]*)\(", re.sub(r'"[^"]*"', "", canon)):
                    if name.upper() not in FUNCS:
                        self.unknown.add(name.upper())
                return None, canon
            self.notes.add("fórmulas que no se han podido leer (queda su último resultado)")
        vt = cell.get(q("office:value-type"))
        if vt in ("float", "percentage", "currency"):
            try:
                return float(cell.get(q("office:value"))), None
            except (TypeError, ValueError):
                return None, None
        if vt == "date":
            try:
                return float(to_serial(_parse_date(cell.get(q("office:date-value"))))), None
            except (TypeError, ValueError):
                return None, None
        if vt == "time":
            return _parse_duration(cell.get(q("office:time-value"))), None
        if vt == "boolean":
            return (cell.get(q("office:boolean-value")) or "").lower() == "true", None
        paras = cell.findall(q("text:p"))
        if vt == "string" or paras:
            if cell.get(q("office:string-value")) is not None:
                return cell.get(q("office:string-value")), None
            text = "\n".join(_ptext(p) for p in paras)
            if text in ERR_ES or text in ("#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!"):
                return Err(text) if text in ERR_ES else text, None
            return (text if text != "" else None), None
        return None, None

    def _settings(self, wb):
        if self.settings is None:
            return
        tables = {}
        active = None
        for item in self.settings.iter(q("config:config-item-map-named")):
            if item.get(q("config:name")) == "Tables":
                for entry in item.findall(q("config:config-item-map-entry")):
                    vals = {ci.get(q("config:name")): ci.text for ci in entry.findall(q("config:config-item"))}
                    tables[entry.get(q("config:name"))] = vals
        for ci in self.settings.iter(q("config:config-item")):
            if ci.get(q("config:name")) == "ActiveTable":
                active = ci.text
        zoom_global = None
        for view in self.settings.iter(q("config:config-item-map-indexed")):
            for entry in view.findall(q("config:config-item-map-entry")):
                for ci in entry.findall(q("config:config-item")):
                    if ci.get(q("config:name")) == "ZoomValue":
                        zoom_global = ci.text
        for i, s in enumerate(wb.sheets):
            vals = tables.get(s.name) or {}
            try:
                hs = int(vals.get("HorizontalSplitMode") or 0)
                vs = int(vals.get("VerticalSplitMode") or 0)
                col = int(vals.get("HorizontalSplitPosition") or 0) if hs == 2 else 0
                row = int(vals.get("VerticalSplitPosition") or 0) if vs == 2 else 0
                if row or col:
                    s.freeze = (row, col)
            except ValueError:
                pass
            try:
                z = int(vals.get("ZoomValue") or zoom_global or 100)
                if 10 <= z <= 400:
                    s.zoom = z
            except ValueError:
                pass
            if s.name == active:
                wb.active = i


def _border_in(v):
    if not v or v == "none":
        return None
    parts = v.split()
    width = to_pt(parts[0]) if parts else None
    style = next((p for p in parts if p in ("solid", "dotted", "dashed", "double", "fine-dashed", "dash-dot",
                                            "dash-dot-dot")), "solid")
    color = next((p for p in parts if p.startswith("#")), "#000000")
    if width == 0:
        return None
    if style == "double":
        kind = "double"
    elif style in ("dotted", "dash-dot-dot"):
        kind = "dotted"
    elif style in ("dashed", "fine-dashed", "dash-dot"):
        kind = "dashed"
    elif width and width >= 2.0:
        kind = "thick"
    elif width and width >= 1.2:
        kind = "medium"
    else:
        kind = "thin"
    return (kind, color)


def _rows(table):
    for el in table:
        if el.tag == q("table:table-row"):
            yield el
        elif el.tag in (q("table:table-header-rows"), q("table:table-rows"), q("table:table-row-group")):
            yield from _rows(el)


def _cell_has_data(cell):
    return (cell.get(q("office:value-type")) is not None or cell.get(q("table:formula")) is not None
            or cell.find(q("text:p")) is not None or cell.find(q("office:annotation")) is not None
            or cell.get(q("table:number-columns-spanned")) is not None)


def _ptext(p):
    out = []

    def walk(el):
        if el.text:
            out.append(el.text)
        for ch in el:
            if ch.tag == q("text:s"):
                out.append(" " * int(ch.get(q("text:c")) or 1))
            elif ch.tag == q("text:tab"):
                out.append("\t")
            elif ch.tag == q("text:line-break"):
                out.append("\n")
            elif ch.tag == q("office:annotation"):
                pass
            else:
                walk(ch)
            if ch.tail:
                out.append(ch.tail)
    walk(p)
    return "".join(out)


def _parse_date(s):
    s = (s or "").strip()
    if "T" in s:
        return _dt.datetime.fromisoformat(s[:26])
    return _dt.date.fromisoformat(s[:10])


def _parse_duration(s):
    m = re.match(r"-?P(?:(\d+)D)?T?(?:(\d+)H)?(?:(\d+)M)?(?:([\d.]+)S)?", s or "")
    if not m:
        return None
    d, h, mi, se = (float(x) if x else 0.0 for x in m.groups())
    v = d + (h * 3600 + mi * 60 + se) / 86400
    return -v if (s or "").startswith("-") else v


def read_ods(data):
    """bytes del .ods → (Workbook, avisos)."""
    return _Reader(data).read()


# ================================================================ guardar
def _border_out(b):
    if not b:
        return "none"
    kind, color = b
    w, st = {"thin": ("0.74pt", "solid"), "medium": ("1.76pt", "solid"), "thick": ("2.49pt", "solid"),
             "dotted": ("0.74pt", "dotted"), "dashed": ("0.74pt", "dashed"),
             "double": ("2.01pt", "double")}.get(kind, ("0.74pt", "solid"))
    return f"{w} {st} {color or '#000000'}"


class _Writer:
    def __init__(self, wb):
        self.wb = wb
        self.cell_styles = {}       # Style → nombre
        self.num_styles = {}        # formato → (nombre, etiqueta, [xml])
        self.col_styles = {}
        self.row_styles = {}
        self.fonts = {DEFAULT_FONT[0]}

    def _num(self, fmt):
        if not fmt or fmt == "General":
            return None
        if fmt not in self.num_styles:
            name = f"N{len(self.num_styles) + 1}"
            try:
                res = format_to_ods(fmt, name)
            except Exception:
                res = None
            self.num_styles[fmt] = (name, res[0], res[1]) if res else None
        hit = self.num_styles[fmt]
        return hit[0] if hit else None

    def _cell_style(self, st):
        if st == DEFAULT_STYLE:
            return None
        if st not in self.cell_styles:
            self.cell_styles[st] = f"ce{len(self.cell_styles) + 1}"
            self._num(st.fmt)
            if st.font:
                self.fonts.add(st.font)
        return self.cell_styles[st]

    def _cell_style_xml(self, st, name):
        tp = []
        if st.font:
            tp.append(f'style:font-name="{_attr(st.font)}"')
        if st.size:
            tp.append(f'fo:font-size="{st.size:g}pt"')
        if st.bold:
            tp.append('fo:font-weight="bold"')
        if st.italic:
            tp.append('fo:font-style="italic"')
        if st.underline:
            tp.append('style:text-underline-style="solid" style:text-underline-width="auto" '
                      'style:text-underline-color="font-color"')
        if st.strike:
            tp.append('style:text-line-through-style="solid"')
        if st.color:
            tp.append(f'fo:color="{st.color}"')
        cp = []
        if st.fill:
            cp.append(f'fo:background-color="{st.fill}"')
        if any(st.borders):
            for side, b in zip(("top", "right", "bottom", "left"), st.borders):
                cp.append(f'fo:border-{side}="{_border_out(b)}"')
        if st.valign != "bottom":
            cp.append(f'style:vertical-align="{"middle" if st.valign == "center" else st.valign}"')
        if st.wrap:
            cp.append('fo:wrap-option="wrap"')
        if st.halign:
            cp.append('style:text-align-source="fix" style:repeat-content="false"')
        pp = []
        if st.halign:
            pp.append(f'fo:text-align="{ {"left": "start", "center": "center", "right": "end"}[st.halign] }"')
        if st.indent:
            pp.append(f'fo:margin-left="{st.indent * 9}pt"')
        num = self._num(st.fmt)
        attrs = f' style:data-style-name="{num}"' if num else ""
        return (f'<style:style style:name="{name}" style:family="table-cell" style:parent-style-name="Default"{attrs}>'
                + (f'<style:table-cell-properties {" ".join(cp)}/>' if cp else "")
                + (f'<style:paragraph-properties {" ".join(pp)}/>' if pp else "")
                + (f'<style:text-properties {" ".join(tp)}/>' if tp else "")
                + "</style:style>")

    def _col_style(self, px):
        key = int(round(px))
        if key not in self.col_styles:
            self.col_styles[key] = f"co{len(self.col_styles) + 1}"
        return self.col_styles[key]

    def _row_style(self, px):
        key = int(round(px))
        if key not in self.row_styles:
            self.row_styles[key] = f"ro{len(self.row_styles) + 1}"
        return self.row_styles[key]

    # ------------------------------------------------------------ celdas
    def _cell_xml(self, s, r, c, cell, merge, covered):
        if covered:
            return "<table:covered-table-cell/>"
        attrs = []
        st = cell.style if cell is not None else DEFAULT_STYLE
        sn = self._cell_style(st)
        if sn:
            attrs.append(f'table:style-name="{sn}"')
        if merge:
            r1, c1, r2, c2 = merge
            if c2 > c1:
                attrs.append(f'table:number-columns-spanned="{c2 - c1 + 1}"')
            if r2 > r1:
                attrs.append(f'table:number-rows-spanned="{r2 - r1 + 1}"')
        inner = ""
        if cell is not None and (cell.formula is not None or cell.value is not None):
            if cell.formula is not None:
                attrs.append(f'table:formula="{_attr(formula_to_ods(cell.formula))}"')
                try:
                    v = self.wb.value(s, r, c)
                except Exception:
                    v = None
            else:
                v = cell.value
            text = None
            if isinstance(v, bool):
                attrs.append(f'office:value-type="boolean" office:boolean-value="{"true" if v else "false"}"')
                text = "VERDADERO" if v else "FALSO"
            elif isinstance(v, (int, float)):
                attrs.append(self._number_attrs(float(v), st.fmt))
                text = None
            elif isinstance(v, Err):
                attrs.append('office:value-type="string" office:string-value=""' if cell.formula is not None
                             else 'office:value-type="string"')
                text = v.code
            elif v is not None:
                attrs.append('office:value-type="string"')
                text = str(v)
            if text is not None and not (isinstance(v, Err) and cell.formula is not None):
                inner = "".join(f"<text:p>{_text_xml(line)}</text:p>" for line in text.split("\n"))
        note = s.notes.get((r, c))
        if note:
            inner = ('<office:annotation office:display="false"><dc:creator>CálculoFácil</dc:creator>'
                     + "".join(f"<text:p>{_text_xml(line)}</text:p>" for line in note.split("\n"))
                     + "</office:annotation>") + inner
        return f"<table:table-cell {' '.join(attrs)}>{inner}</table:table-cell>" if attrs or inner \
            else "<table:table-cell/>"

    @staticmethod
    def _number_attrs(v, fmt):
        f = fmt or "General"
        first = _sections(f)[0]
        if is_date_format(first):
            dates = [x for k, x in _scan(first) if k == "date"]
            only_time = dates and all(d.startswith(("h", "s", "[", "am", "a/", ".")) or d in ("m", "mm")
                                      for d in dates) and not any(d in ("d", "dd", "y", "yy", "yyyy") for d in dates)
            if only_time and 0 <= v < 1 and not any(d.startswith("[") for d in dates):
                secs = round(v * 86400)
                return (f'office:value-type="time" office:time-value="PT{secs // 3600:02d}H{secs % 3600 // 60:02d}M'
                        f'{secs % 60:02d}S"')
            if not only_time and v >= 1:
                try:
                    d = from_serial(v)
                    iso = d.strftime("%Y-%m-%d") if abs(v - round(v)) < 1e-9 else d.strftime("%Y-%m-%dT%H:%M:%S")
                    return f'office:value-type="date" office:date-value="{iso}"'
                except (OverflowError, ValueError):
                    pass
        val = repr(v) if v != int(v) or abs(v) >= 1e15 else str(int(v))
        if "%" in first.replace('"%"', ""):
            return f'office:value-type="percentage" office:value="{val}"'
        if re.search(r"[€$£¥]", first):
            sym = re.search(r"[€$£¥]", first).group(0)
            code = {"€": "EUR", "$": "USD", "£": "GBP", "¥": "JPY"}[sym]
            return f'office:value-type="currency" office:currency="{code}" office:value="{val}"'
        return f'office:value-type="float" office:value="{val}"'

    def _table(self, s):
        rows, cols = s.extent()
        rows = max(rows, max(s.row_heights, default=-1) + 1, max(s.hidden_rows, default=-1) + 1)
        cols = max(cols, max(s.col_widths, default=-1) + 1, max(s.hidden_cols, default=-1) + 1, 1)
        merge_at = {}
        covered = set()
        for m in s.merges:
            r1, c1, r2, c2 = m
            merge_at[(r1, c1)] = m
            for rr in range(r1, r2 + 1):
                for cc in range(c1, c2 + 1):
                    if (rr, cc) != (r1, c1):
                        covered.add((rr, cc))
        out = [f'<table:table table:name="{_attr(s.name)}" table:style-name="ta1">']
        # columnas (seguidas iguales se juntan)
        prev, count = None, 0
        for c in range(cols + 1):
            if c < cols:
                w = s.col_widths.get(c, DEFAULT_COL_W)
                key = (self._col_style(w), c in s.hidden_cols)
            else:
                key = (self._col_style(DEFAULT_COL_W), False)
            if key == prev and c < cols:
                count += 1
                continue
            if prev is not None:
                out.append(_col_xml(prev, count))
            prev, count = key, 1
            if c == cols:
                out.append(_col_xml(prev, 1024 - cols if cols < 1024 else 1))
        for r in range(rows):
            h = s.row_heights.get(r, DEFAULT_ROW_H)
            attrs = f' table:style-name="{self._row_style(h)}"'
            if r in s.hidden_rows:
                attrs += ' table:visibility="collapse"'
            cells = []
            empty = 0
            for c in range(cols):
                cell = s.cells.get((r, c))
                xml = self._cell_xml(s, r, c, cell, merge_at.get((r, c)), (r, c) in covered)
                if xml == "<table:table-cell/>":
                    empty += 1
                    continue
                if empty:
                    cells.append(_empty(empty))
                    empty = 0
                cells.append(xml)
            if empty:
                cells.append(_empty(empty))
            if not cells:
                cells.append("<table:table-cell/>")
            out.append(f"<table:table-row{attrs}>{''.join(cells)}</table:table-row>")
        out.append(f'<table:table-row table:style-name="{self._row_style(DEFAULT_ROW_H)}">'
                   f'<table:table-cell table:number-columns-repeated="{max(1, cols)}"/></table:table-row>')
        out.append("</table:table>")
        return "".join(out)

    # ------------------------------------------------------------ partes del archivo
    def write(self):
        tables = [self._table(s) for s in self.wb.sheets]
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr(zipfile.ZipInfo("mimetype"), MIME, compress_type=zipfile.ZIP_STORED)
            z.writestr("content.xml", self._content(tables))
            z.writestr("styles.xml", self._styles())
            z.writestr("meta.xml", self._meta())
            z.writestr("settings.xml", self._settings())
            z.writestr("META-INF/manifest.xml", self._manifest())
        return out.getvalue()

    def _font_decls(self):
        return "<office:font-face-decls>" + "".join(
            f'<style:font-face style:name="{_attr(f)}" svg:font-family="{_attr(_quote_font(f))}"/>'
            for f in sorted(self.fonts)) + "</office:font-face-decls>"

    def _content(self, tables):
        auto = []
        for px, name in self.col_styles.items():
            auto.append(f'<style:style style:name="{name}" style:family="table-column"><style:table-column-properties '
                        f'fo:break-before="auto" style:column-width="{px / PX_PER_PT:.2f}pt"/></style:style>')
        for px, name in self.row_styles.items():
            optimal = "false" if px != DEFAULT_ROW_H else "true"
            auto.append(f'<style:style style:name="{name}" style:family="table-row"><style:table-row-properties '
                        f'style:row-height="{px / PX_PER_PT:.2f}pt" fo:break-before="auto" '
                        f'style:use-optimal-row-height="{optimal}"/></style:style>')
        auto.append('<style:style style:name="ta1" style:family="table" style:master-page-name="Default">'
                    '<style:table-properties table:display="true" style:writing-mode="lr-tb"/></style:style>')
        for hit in self.num_styles.values():
            if hit:
                auto.extend(hit[2])
        for st, name in self.cell_styles.items():
            auto.append(self._cell_style_xml(st, name))
        return ('<?xml version="1.0" encoding="UTF-8"?>\n'
                f'<office:document-content {NS_DECL} office:version="1.3">{self._font_decls()}'
                f'<office:automatic-styles>{"".join(auto)}</office:automatic-styles>'
                f'<office:body><office:spreadsheet>{"".join(tables)}</office:spreadsheet></office:body>'
                '</office:document-content>').encode("utf-8")

    def _styles(self):
        f, size = DEFAULT_FONT
        return ('<?xml version="1.0" encoding="UTF-8"?>\n'
                f'<office:document-styles {NS_DECL} office:version="1.3">{self._font_decls()}<office:styles>'
                f'<style:default-style style:family="table-cell"><style:paragraph-properties '
                f'style:tab-stop-distance="1.25cm"/><style:text-properties style:font-name="{f}" fo:font-size="{size:g}pt" '
                f'fo:language="es" fo:country="ES"/></style:default-style>'
                '<style:style style:name="Default" style:family="table-cell"/>'
                '</office:styles><office:automatic-styles><style:page-layout style:name="pm1">'
                '<style:page-layout-properties style:writing-mode="lr-tb"/></style:page-layout></office:automatic-styles>'
                '<office:master-styles><style:master-page style:name="Default" style:page-layout-name="pm1"/>'
                '</office:master-styles></office:document-styles>').encode("utf-8")

    def _meta(self):
        return ('<?xml version="1.0" encoding="UTF-8"?>\n'
                f'<office:document-meta {NS_DECL} office:version="1.3"><office:meta>'
                f"<meta:generator>CálculoFácil/{__version__}</meta:generator></office:meta>"
                "</office:document-meta>").encode("utf-8")

    def _settings(self):
        entries = []
        for s in self.wb.sheets:
            items = [("ZoomValue", "int", s.zoom), ("ZoomType", "short", 0)]
            if s.freeze:
                r, c = s.freeze
                items += [("HorizontalSplitMode", "short", 2 if c else 0), ("VerticalSplitMode", "short", 2 if r else 0),
                          ("HorizontalSplitPosition", "int", c), ("VerticalSplitPosition", "int", r),
                          ("ActiveSplitRange", "short", 2 if r else 3), ("PositionLeft", "int", 0),
                          ("PositionRight", "int", c), ("PositionTop", "int", 0), ("PositionBottom", "int", r)]
            entries.append(f'<config:config-item-map-entry config:name="{_attr(s.name)}">' + "".join(
                f'<config:config-item config:name="{n}" config:type="{t}">{v}</config:config-item>' for n, t, v in items)
                + "</config:config-item-map-entry>")
        active = self.wb.sheets[max(0, min(self.wb.active, len(self.wb.sheets) - 1))].name
        z = self.wb.sheets[max(0, min(self.wb.active, len(self.wb.sheets) - 1))].zoom
        return ('<?xml version="1.0" encoding="UTF-8"?>\n'
                f'<office:document-settings {NS_DECL} office:version="1.3"><office:settings>'
                '<config:config-item-set config:name="ooo:view-settings">'
                '<config:config-item-map-indexed config:name="Views"><config:config-item-map-entry>'
                '<config:config-item config:name="ViewId" config:type="string">view1</config:config-item>'
                f'<config:config-item-map-named config:name="Tables">{"".join(entries)}</config:config-item-map-named>'
                f'<config:config-item config:name="ActiveTable" config:type="string">{_attr(active)}</config:config-item>'
                f'<config:config-item config:name="ZoomValue" config:type="int">{z}</config:config-item>'
                '</config:config-item-map-entry></config:config-item-map-indexed></config:config-item-set>'
                '</office:settings></office:document-settings>').encode("utf-8")

    @staticmethod
    def _manifest():
        ent = ['<manifest:file-entry manifest:full-path="/" manifest:version="1.3" '
               f'manifest:media-type="{MIME}"/>']
        for f in ("content.xml", "styles.xml", "meta.xml", "settings.xml"):
            ent.append(f'<manifest:file-entry manifest:full-path="{f}" manifest:media-type="text/xml"/>')
        return ('<?xml version="1.0" encoding="UTF-8"?>\n'
                f'<manifest:manifest xmlns:manifest="{NS["manifest"]}" manifest:version="1.3">{"".join(ent)}'
                '</manifest:manifest>').encode("utf-8")


def _col_xml(key, count):
    name, hidden = key
    rep = f' table:number-columns-repeated="{count}"' if count > 1 else ""
    vis = ' table:visibility="collapse"' if hidden else ""
    return f'<table:table-column table:style-name="{name}"{rep}{vis} table:default-cell-style-name="Default"/>'


def _empty(n):
    return f'<table:table-cell table:number-columns-repeated="{n}"/>' if n > 1 else "<table:table-cell/>"


def _quote_font(f):
    return f"'{f}'" if " " in f else f


def _text_xml(text):
    out = []
    for piece in re.split(r"(\t| {2,})", text):
        if piece == "\t":
            out.append("<text:tab/>")
        elif piece.startswith("  "):
            out.append(f' <text:s text:c="{len(piece) - 1}"/>')
        elif piece:
            out.append(escape(piece))
    return "".join(out)


def write_ods(wb):
    """Workbook → bytes del .ods."""
    return _Writer(wb).write()


# lo que el .ods de CálculoFácil no guarda (la ventana avisa antes de guardar)
def lost_on_save(wb):
    lost = set()
    for s in wb.sheets:
        if s.charts:
            lost.add("gráficos")
        if s.cond:
            lost.add("formato condicional")
        if s.lists:
            lost.add("listas desplegables")
        if s.filter:
            lost.add("filtros")
        if s.tab_color:
            lost.add("colores de las pestañas")
    return sorted(lost)
