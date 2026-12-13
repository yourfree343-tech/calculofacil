"""Abrir y guardar (XLSX, ODS y CSV), exportar a PDF e imprimir."""
import csv
import html
import io
import os

from PySide6.QtCore import QMarginsF, QRectF, QSizeF, Qt, QUrl
from PySide6.QtGui import (QAbstractTextDocumentLayout, QColor, QFont, QImage, QPageLayout, QPageSize, QPainter,
                           QPdfWriter, QTextDocument)

from . import extras as X
from . import odsio, xlsxio
from .numfmt import format_value, parse_input
from .workbook import Cell, Sheet, Workbook

OPEN_FILTER = ("Hojas de cálculo (*.xlsx *.xlsm *.ods *.csv *.txt);;Excel (*.xlsx *.xlsm);;OpenDocument (*.ods);;"
               "CSV (*.csv *.txt);;Todos los archivos (*.*)")
SAVE_FILTERS = ["Libro de Excel (*.xlsx)", "Hoja de OpenDocument (*.ods)", "CSV separado por punto y coma (*.csv)"]
SAVE_EXT = (".xlsx", ".ods", ".csv")


class OpenError(Exception):
    pass


def new_workbook():
    return Workbook([Sheet("Hoja1")])


def open_file(path):
    """→ (Workbook, avisos)."""
    ext = os.path.splitext(path)[1].lower()
    with open(path, "rb") as f:
        data = f.read()
    if ext == ".xls" or data[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        raise OpenError("Es un libro del Excel antiguo (.xls). Ábrelo en Excel y guárdalo como .xlsx.")
    if ext == ".ods" or (data[:2] == b"PK" and odsio.MIME.encode() in data[:100]):
        try:
            return odsio.read_ods(data)
        except Exception as e:
            raise OpenError(f"La hoja OpenDocument está dañada o no se reconoce ({e}).")
    if data[:2] == b"PK" and b"application/vnd.oasis.opendocument" in data[:100]:
        raise OpenError("Es un archivo OpenDocument que no es una hoja de cálculo (texto, presentación…).")
    if ext in (".xlsx", ".xlsm") or data[:2] == b"PK":
        try:
            wb, warns = xlsxio.read_xlsx(data)
        except Exception as e:
            raise OpenError(f"El libro de Excel está dañado o no se reconoce ({e}).")
        if ext == ".xlsm" and "macros" not in warns:
            warns.append("macros")
        return wb, warns
    text = _decode(data)
    wb = new_workbook()
    wb.sheets[0].name = os.path.splitext(os.path.basename(path))[0][:31] or "Hoja1"
    read_csv_into(wb.sheets[0], text)
    return wb, []


def _decode(data):
    for enc in ("utf-8-sig", "cp1252"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            pass
    return data.decode("latin-1")


def detect_delimiter(text):
    sample = "\n".join(text.splitlines()[:20])
    counts = {d: sample.count(d) for d in (";", "\t", ",", "|")}
    best = max(counts, key=counts.get)
    return best if counts[best] else ";"


def read_csv_into(sheet, text, delimiter=None):
    d = delimiter or detect_delimiter(text)
    rows = list(csv.reader(io.StringIO(text), delimiter=d))
    from dataclasses import replace
    from .workbook import DEFAULT_STYLE
    cells = {}
    for r, row in enumerate(rows):
        for c, t in enumerate(row):
            if t == "":
                continue
            v, fmt = parse_input(t)
            st = replace(DEFAULT_STYLE, fmt=fmt) if fmt else DEFAULT_STYLE
            cells[(r, c)] = Cell(v, None, st)
    sheet.cells = cells
    sheet._extent = None


def save_file(wb, path, sheet_index=None):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        data = xlsxio.write_xlsx(wb)
    elif ext == ".ods":
        data = odsio.write_ods(wb)
    elif ext in (".csv", ".txt"):
        data = csv_text(wb, wb.sheets[wb.active if sheet_index is None else sheet_index]).encode("utf-8-sig")
    else:
        raise ValueError(f"Formato no admitido: {ext}")
    tmp = path + ".guardando"
    with open(tmp, "wb") as f:
        f.write(data)
    os.replace(tmp, path)


def csv_text(wb, sheet, delimiter=";"):
    mr, mc = sheet.extent()
    buf = io.StringIO()
    w = csv.writer(buf, delimiter=delimiter, lineterminator="\r\n")
    for r in range(mr):
        row = []
        for c in range(mc):
            cell = sheet.cells.get((r, c))
            if cell is None:
                row.append("")
                continue
            row.append(format_value(wb.value(sheet, r, c), cell.style.fmt)[0])
        w.writerow(row)
    return buf.getvalue()


# ================================================================ PDF e impresión
def used_rect(sheet):
    mr, mc = sheet.extent()
    return (0, 0, max(0, mr - 1), max(0, mc - 1))


def sheet_html(wb, sheet, rect=None, gridlines=True):
    """Tabla HTML del rango (con estilos), para imprimir."""
    r1, c1, r2, c2 = rect or used_rect(sheet)
    covered = set()
    spans = {}
    for (a, b, c, d) in sheet.merges:
        if a > r2 or c < r1 or b > c2 or d < c1:
            continue
        spans[(a, b)] = (c - a + 1, d - b + 1)
        for x in range(a, c + 1):
            for y in range(b, d + 1):
                if (x, y) != (a, b):
                    covered.add((x, y))
    cols = [c for c in range(c1, c2 + 1) if c not in sheet.hidden_cols]
    grid = "#d0d0d0" if gridlines else "transparent"
    cache = X.CondCache()
    out = ['<table cellspacing="0" cellpadding="2" style="border-collapse:collapse; '
           'font-family:Calibri; font-size:11pt;">']
    out.append("<tr>" + "".join(f'<td width="{sheet.col_width(c)}" style="padding:0; border:none"></td>'
                                for c in cols) + "</tr>")
    for r in range(r1, r2 + 1):
        if r in sheet.hidden_rows:
            continue
        out.append(f'<tr height="{sheet.row_height(r)}">')
        for c in cols:
            if (r, c) in covered:
                continue
            cell = sheet.cells.get((r, c))
            v = wb.value(sheet, r, c) if cell else None
            st = cell.style if cell else None
            txt, color = format_value(v, st.fmt if st else "General") if cell else ("", None)
            css = [f"border:1px solid {grid}"]
            al = None
            cf = X.cond_eval(wb, sheet, r, c, v, cache) if cell and sheet.cond else None
            if st:
                if st.bold:
                    css.append("font-weight:bold")
                if st.italic:
                    css.append("font-style:italic")
                deco = []
                if st.underline:
                    deco.append("underline")
                if st.strike:
                    deco.append("line-through")
                if deco:
                    css.append("text-decoration:" + " ".join(deco))
                if st.font:
                    css.append(f"font-family:'{st.font}'")
                if st.size:
                    css.append(f"font-size:{st.size}pt")
                if color or st.color:
                    css.append(f"color:{color or st.color}")
                if cf and cf.get("color"):
                    css.append(f"color:{cf['color']}")
                if cf and (cf.get("fill") or cf.get("bar")):
                    css.append(f"background-color:{cf.get('fill') or X._mix('#ffffff', cf['bar'][1], 0.45)}")
                elif st.fill:
                    css.append(f"background-color:{st.fill}")
                for side, b in zip(("top", "right", "bottom", "left"), st.borders):
                    if b:
                        w = {"medium": 2, "thick": 3, "double": 3}.get(b[0], 1)
                        css.append(f"border-{side}:{w}px solid {b[1]}")
                al = st.halign
                css.append("vertical-align:" + {"top": "top", "center": "middle"}.get(st.valign, "bottom"))
            if al is None:
                al = "right" if isinstance(v, float) and not isinstance(v, bool) else \
                    "center" if isinstance(v, bool) else "left"
            sp = spans.get((r, c))
            attrs = f' align="{al}"'
            if sp:
                attrs += f' rowspan="{sp[0]}" colspan="{sp[1]}"'
            body = html.escape(txt).replace("\n", "<br>")
            if not (st and st.wrap):
                body = body.replace(" ", "&nbsp;") if len(body) < 200 else body
            out.append(f'<td{attrs} style="{"; ".join(css)}">{body}</td>')
        out.append("</tr>")
    out.append("</table>")
    return "".join(out)


def charts_in(sheet, rect=None):
    """Gráficos de la hoja cuya esquina cae en el rango que se imprime."""
    if rect is None:
        return list(sheet.charts)
    r1, c1, r2, c2 = rect
    return [ch for ch in sheet.charts if r1 <= ch["anchor"][0] <= r2 and c1 <= ch["anchor"][1] <= c2
            or (ch["ref"][0] >= r1 and ch["ref"][2] <= r2 and ch["ref"][1] >= c1 and ch["ref"][3] <= c2)]


def chart_image(wb, sheet, ch, k=3):
    from .charts import draw_chart
    w, h = int(ch.get("w", 480)), int(ch.get("h", 288))
    img = QImage(w * k, h * k, QImage.Format_RGB32)
    img.fill(QColor("white"))
    p = QPainter(img)
    p.scale(k, k)
    cats, series = X.chart_data(wb, sheet, ch["ref"])
    draw_chart(p, QRectF(0, 0, w, h), ch["kind"], ch.get("title", ""), cats, series, 1.0)
    p.end()
    return img


def page_layout(landscape=False, paper="A4"):
    size = QPageSize(QPageSize.A4 if paper == "A4" else QPageSize.Letter)
    return QPageLayout(size, QPageLayout.Landscape if landscape else QPageLayout.Portrait,
                       QMarginsF(0, 0, 0, 0), QPageLayout.Millimeter)


def _prepare(wb, sheet, full, res, rect, fit_width, gridlines, margins_mm, title):
    """Maqueta la hoja para un papel de `full` píxeles a `res` ppp. Devuelve lo necesario para dibujar."""
    doc = QTextDocument()
    doc.setDocumentMargin(0)
    doc.setDefaultFont(QFont("Calibri", 11))
    body = sheet_html(wb, sheet, rect, gridlines)
    for i, ch in enumerate(charts_in(sheet, rect)):    # los gráficos van debajo de la tabla
        doc.addResource(QTextDocument.ImageResource, QUrl(f"chart://{i}"), chart_image(wb, sheet, ch))
        body += (f'<p style="margin-top:12px"><img src="chart://{i}" width="{int(ch.get("w", 480))}" '
                 f'height="{int(ch.get("h", 288))}"></p>')
    doc.setHtml(body)
    mm = res / 25.4
    avail_w = full.width() - 2 * margins_mm * mm
    avail_h = full.height() - 2 * margins_mm * mm - (8 * mm if title else 0)
    # tamaño natural de la tabla (en px a 96 ppp)
    doc.setTextWidth(-1)
    natural_w = doc.idealWidth()
    k96 = res / 96
    scale = k96
    if fit_width and natural_w * k96 > avail_w:
        scale = avail_w / natural_w
    page_h = avail_h / scale
    doc.setTextWidth(max(natural_w, avail_w / scale) if not fit_width else natural_w)
    doc.setPageSize(QSizeF(doc.textWidth(), page_h))
    return dict(doc=doc, mm=mm, avail_w=avail_w, scale=scale, page_h=page_h, n=doc.pageCount(),
                margins_mm=margins_mm, title=title)


def _paint_page(p, L, i):
    doc, mm, scale, page_h, title, margins_mm = L["doc"], L["mm"], L["scale"], L["page_h"], L["title"], L["margins_mm"]
    p.save()
    top = margins_mm * mm + (8 * mm if title else 0)
    if title:
        f = QFont("Calibri")
        f.setPointSizeF(9)
        p.setFont(f)
        p.setPen(Qt.gray)
        p.drawText(QRectF(margins_mm * mm, margins_mm * mm - 2 * mm, L["avail_w"], 8 * mm),
                   Qt.AlignLeft | Qt.AlignTop, title)
        p.drawText(QRectF(margins_mm * mm, margins_mm * mm - 2 * mm, L["avail_w"], 8 * mm),
                   Qt.AlignRight | Qt.AlignTop, f"{i + 1} / {L['n']}")
    p.translate(margins_mm * mm, top)
    p.scale(scale, scale)
    p.translate(0, -i * page_h)
    clip = QRectF(0, i * page_h, doc.textWidth(), page_h)
    p.setClipRect(clip)
    ctx = QAbstractTextDocumentLayout.PaintContext()
    ctx.clip = clip
    doc.documentLayout().draw(p, ctx)
    p.restore()


def render(wb, sheet, device, rect=None, landscape=False, fit_width=True, gridlines=True, margins_mm=15,
           title=None):
    """Dibuja el rango en un QPdfWriter o QPrinter, en páginas. Devuelve el número de páginas."""
    full = device.pageLayout().fullRectPixels(device.resolution())
    L = _prepare(wb, sheet, full, device.resolution(), rect, fit_width, gridlines, margins_mm, title)
    p = QPainter(device)
    if not p.isActive():
        raise OSError("No se pudo empezar a dibujar las páginas.")
    for i in range(L["n"]):
        if i:
            device.newPage()
        _paint_page(p, L, i)
    p.end()
    return L["n"]


class PageImages:
    """Las páginas de la hoja como imágenes (para el cuadro de impresión de Windows)."""

    def __init__(self, wb, sheet, rect=None, landscape=False, fit_width=True, gridlines=True, margins_mm=15,
                 title=None):
        self.args = (wb, sheet, rect, fit_width, gridlines, margins_mm, title)
        self.layout = page_layout(landscape)
        self._cache = {}

    def _layout_at(self, dpi):
        dpi = int(round(dpi))
        if dpi not in self._cache:
            wb, sheet, rect, fit_width, gridlines, margins_mm, title = self.args
            full = self.layout.fullRectPixels(dpi)
            self._cache = {dpi: (full, _prepare(wb, sheet, full, dpi, rect, fit_width, gridlines, margins_mm, title))}
        return self._cache[dpi]

    def count(self):
        return self._layout_at(96)[1]["n"]

    def page(self, i, dpi):
        full, L = self._layout_at(dpi)
        img = QImage(full.width(), full.height(), QImage.Format_ARGB32_Premultiplied)
        img.fill(Qt.white)
        p = QPainter(img)
        _paint_page(p, L, i)
        p.end()
        size = self.layout.fullRect(QPageLayout.Inch)
        return img, (size.width(), size.height())


def export_pdf(wb, sheet, path, rect=None, landscape=False, fit_width=True, gridlines=True, title=None):
    w = QPdfWriter(path)
    w.setResolution(300)
    w.setPageLayout(page_layout(landscape))
    w.setCreator("CálculoFácil")
    w.setTitle(title or sheet.name)
    return render(wb, sheet, w, rect, landscape, fit_width, gridlines, title=title)
