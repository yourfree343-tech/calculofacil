"""Gráficos: dibujo (columnas, barras, líneas, áreas y circular) y el gráfico flotante encima de la hoja.

Un gráfico es un dict de la hoja (`sheet.charts`): kind, ref (r1, c1, r2, c2), title, anchor (fila, columna),
w y h (píxeles a zoom 100 %). Los datos se leen de la hoja cada vez (siguen a las fórmulas).
"""
import math

from PySide6.QtCore import QPointF, QRect, QRectF, Qt
from PySide6.QtGui import QColor, QFont, QFontMetricsF, QPainter, QPainterPath, QPen, QPolygonF
from PySide6.QtWidgets import QMenu, QWidget

from . import extras as X
from .numfmt import format_value

MIN_W, MIN_H = 160, 110


def _font(px, bold=False):
    f = QFont("Segoe UI")
    f.setPixelSize(max(6, int(px)))
    f.setBold(bold)
    return f


def _nice(lo, hi, n=5):
    """Escala «bonita» para el eje: (mínimo, máximo, paso)."""
    if hi == lo:
        hi = lo + 1
    span = hi - lo
    raw = span / n
    mag = 10 ** math.floor(math.log10(raw))
    step = next(m * mag for m in (1, 2, 2.5, 5, 10) if m * mag >= raw)
    return math.floor(lo / step) * step, math.ceil(hi / step) * step, step


def _label(v):
    if abs(v) >= 1e6:
        return format_value(v / 1e6, "#,##0.#")[0] + " M"
    if abs(v - round(v)) < 1e-9:
        return format_value(v, "#,##0")[0]
    return format_value(v, "#,##0.##")[0]


def draw_chart(p, rect, kind, title, categories, series, scale=1.0):
    """Dibuja el gráfico en `rect` (QRectF). `scale` agranda letras y trazos (zoom o impresión)."""
    p.save()
    p.setRenderHint(QPainter.Antialiasing)
    p.fillRect(rect, QColor("white"))
    p.setPen(QPen(QColor("#d0d4d9"), 1))
    p.drawRect(rect.adjusted(0.5, 0.5, -0.5, -0.5))
    pad = 10 * scale
    r = rect.adjusted(pad, pad, -pad, -pad)
    if title:
        f = _font(14 * scale, True)
        p.setFont(f)
        p.setPen(QColor("#333"))
        th = QFontMetricsF(f).height()
        p.drawText(QRectF(r.left(), r.top(), r.width(), th), Qt.AlignCenter, title)
        r.setTop(r.top() + th + 6 * scale)
    # leyenda abajo
    names = categories if kind == "pie" else [s[0] for s in series]
    lf = _font(11 * scale)
    fm = QFontMetricsF(lf)
    if names and (kind == "pie" or len(series) > 1 or (series and series[0][0])):
        lh = fm.height()
        items = [(n or "", X.PALETTE[i % len(X.PALETTE)]) for i, n in enumerate(names[:30])]
        widths = [fm.horizontalAdvance(n) + 22 * scale for n, _ in items]
        rows, cur, w = [], [], 0
        for it, wd in zip(items, widths):
            if cur and w + wd > r.width():
                rows.append((cur, w))
                cur, w = [], 0
            cur.append((it, wd))
            w += wd
        if cur:
            rows.append((cur, w))
        rows = rows[:3]
        y = r.bottom() - lh * len(rows)
        p.setFont(lf)
        for row, total in rows:
            x = r.left() + (r.width() - total) / 2
            for (name, col), wd in row:
                p.fillRect(QRectF(x, y + lh / 2 - 4 * scale, 9 * scale, 9 * scale), QColor(col))
                p.setPen(QColor("#444"))
                p.drawText(QRectF(x + 13 * scale, y, wd, lh), Qt.AlignLeft | Qt.AlignVCenter, name)
                x += wd
            y += lh
        r.setBottom(r.bottom() - lh * len(rows) - 6 * scale)
    vals = [v for _, vs in series for v in vs if v is not None]
    if not vals or r.width() < 30 or r.height() < 30:
        p.setPen(QColor("#888"))
        p.setFont(_font(12 * scale))
        p.drawText(r, Qt.AlignCenter, "Sin datos numéricos")
        p.restore()
        return
    if kind == "pie":
        _pie(p, r, categories, series[0][1], scale)
    elif kind == "bar":
        _bars_h(p, r, categories, series, vals, scale)
    else:
        _xy(p, r, kind, categories, series, vals, scale)
    p.restore()


def _pie(p, r, categories, values, scale):
    vals = [max(0.0, v or 0.0) for v in values]
    total = sum(vals)
    if total <= 0:
        return
    d = min(r.width(), r.height())
    box = QRectF(r.center().x() - d / 2, r.center().y() - d / 2, d, d)
    start = 90.0
    f = _font(11 * scale, True)
    p.setFont(f)
    for i, v in enumerate(vals):
        if v <= 0:
            continue
        span = v / total * 360
        p.setPen(QPen(QColor("white"), 1.5 * scale))
        p.setBrush(QColor(X.PALETTE[i % len(X.PALETTE)]))
        p.drawPie(box, int(start * 16), int(-span * 16))
        if span > 12:
            mid = math.radians(start - span / 2)
            cx = box.center().x() + math.cos(mid) * d * 0.33
            cy = box.center().y() - math.sin(mid) * d * 0.33
            p.setPen(QColor("white"))
            p.drawText(QRectF(cx - 30 * scale, cy - 10 * scale, 60 * scale, 20 * scale), Qt.AlignCenter,
                       f"{v / total * 100:.0f} %")
        start -= span


def _axis_range(vals):
    lo, hi = min(vals), max(vals)
    lo = min(0.0, lo)
    hi = max(0.0, hi)
    return _nice(lo, hi)


def _xy(p, r, kind, categories, series, vals, scale):
    lo, hi, step = _axis_range(vals)
    f = _font(10 * scale)
    fm = QFontMetricsF(f)
    p.setFont(f)
    ticks = []
    t = lo
    while t <= hi + step / 2:
        ticks.append(t)
        t += step
    lw = max(fm.horizontalAdvance(_label(t)) for t in ticks) + 6 * scale
    plot = QRectF(r.left() + lw, r.top() + 4 * scale, r.width() - lw, r.height() - fm.height() - 8 * scale)

    def y_of(v):
        return plot.bottom() - (v - lo) / (hi - lo) * plot.height()
    for t in ticks:
        y = y_of(t)
        p.setPen(QPen(QColor("#e6e8eb"), 1))
        p.drawLine(QPointF(plot.left(), y), QPointF(plot.right(), y))
        p.setPen(QColor("#666"))
        p.drawText(QRectF(r.left(), y - fm.height() / 2, lw - 4 * scale, fm.height()), Qt.AlignRight | Qt.AlignVCenter,
                   _label(t))
    n = max(1, len(categories))
    slot = plot.width() / n
    # etiquetas del eje X (saltando si no caben)
    every = max(1, math.ceil(max((fm.horizontalAdvance(c) for c in categories), default=0) / max(1.0, slot - 4)))
    p.setPen(QColor("#666"))
    for i, c in enumerate(categories):
        if i % every:
            continue
        p.drawText(QRectF(plot.left() + i * slot - slot * (every - 1) / 2, plot.bottom() + 3 * scale, slot * every,
                          fm.height()), Qt.AlignHCenter | Qt.AlignTop, fm.elidedText(c, Qt.ElideRight, slot * every))
    zero = y_of(0.0)
    if kind == "col":
        k = max(1, len(series))
        group = slot * 0.75
        bw = group / k
        for si, (_name, vs) in enumerate(series):
            col = QColor(X.PALETTE[si % len(X.PALETTE)])
            for i, v in enumerate(vs[:n]):
                if v is None:
                    continue
                x = plot.left() + i * slot + (slot - group) / 2 + si * bw
                y = y_of(v)
                p.fillRect(QRectF(x, min(y, zero), max(1.0, bw - 1 * scale), abs(zero - y)), col)
    else:
        for si, (_name, vs) in enumerate(series):
            col = QColor(X.PALETTE[si % len(X.PALETTE)])
            pts = [QPointF(plot.left() + (i + 0.5) * slot, y_of(v)) for i, v in enumerate(vs[:n]) if v is not None]
            if not pts:
                continue
            if kind == "area":
                path = QPainterPath(QPointF(pts[0].x(), zero))
                for pt in pts:
                    path.lineTo(pt)
                path.lineTo(QPointF(pts[-1].x(), zero))
                fill = QColor(col)
                fill.setAlpha(110)
                p.fillPath(path, fill)
            p.setPen(QPen(col, 2.2 * scale))
            p.setBrush(Qt.NoBrush)
            p.drawPolyline(QPolygonF(pts))
            if kind == "line" and len(pts) <= 40:
                p.setBrush(col)
                for pt in pts:
                    p.drawEllipse(pt, 3 * scale, 3 * scale)
    p.setPen(QPen(QColor("#999"), 1))
    p.drawLine(QPointF(plot.left(), zero), QPointF(plot.right(), zero))


def _bars_h(p, r, categories, series, vals, scale):
    lo, hi, step = _axis_range(vals)
    f = _font(10 * scale)
    fm = QFontMetricsF(f)
    p.setFont(f)
    lw = min(r.width() * 0.35, max((fm.horizontalAdvance(c) for c in categories), default=0) + 8 * scale)
    plot = QRectF(r.left() + lw, r.top(), r.width() - lw, r.height() - fm.height() - 6 * scale)

    def x_of(v):
        return plot.left() + (v - lo) / (hi - lo) * plot.width()
    t = lo
    while t <= hi + step / 2:
        x = x_of(t)
        p.setPen(QPen(QColor("#e6e8eb"), 1))
        p.drawLine(QPointF(x, plot.top()), QPointF(x, plot.bottom()))
        p.setPen(QColor("#666"))
        p.drawText(QRectF(x - 40 * scale, plot.bottom() + 3 * scale, 80 * scale, fm.height()), Qt.AlignCenter, _label(t))
        t += step
    n = max(1, len(categories))
    slot = plot.height() / n
    zero = x_of(0.0)
    k = max(1, len(series))
    group = slot * 0.75
    bh = group / k
    for i, c in enumerate(categories):
        p.setPen(QColor("#666"))
        p.drawText(QRectF(r.left(), plot.top() + i * slot, lw - 6 * scale, slot), Qt.AlignRight | Qt.AlignVCenter,
                   fm.elidedText(c, Qt.ElideRight, lw - 6 * scale))
    for si, (_name, vs) in enumerate(series):
        col = QColor(X.PALETTE[si % len(X.PALETTE)])
        for i, v in enumerate(vs[:n]):
            if v is None:
                continue
            y = plot.top() + i * slot + (slot - group) / 2 + si * bh
            x = x_of(v)
            p.fillRect(QRectF(min(x, zero), y, abs(x - zero), max(1.0, bh - 1 * scale)), col)


# ================================================================ el gráfico encima de la hoja
class ChartWidget(QWidget):
    """Gráfico flotante: se mueve arrastrándolo, se cambia de tamaño por la esquina de abajo a la derecha,
    doble clic para cambiarlo y Supr para borrarlo."""

    def __init__(self, view, index):
        super().__init__(view.viewport())
        self.view, self.index = view, index
        self.setFocusPolicy(Qt.ClickFocus)
        self.setMouseTracking(True)
        self.setCursor(Qt.SizeAllCursor)
        self._data = None
        self._drag = None          # ("move" | "size", punto de inicio, geometría de inicio)

    @property
    def chart(self):
        charts = self.view.sheet.charts
        return charts[self.index] if self.index < len(charts) else None

    def refresh(self):
        self._data = None
        self.update()

    def place(self):
        ch = self.chart
        if ch is None:
            return
        v = self.view
        r, c = ch["anchor"]
        v.model().ensure_size(r + 1, c + 1)
        z = v.zoom
        g = QRect(v.colx(c), v.rowy(r), int(ch.get("w", 480) * z), int(ch.get("h", 288) * z))
        if self._drag is None and self.geometry() != g:
            self.setGeometry(g)

    def paintEvent(self, _e):
        ch = self.chart
        if ch is None:
            return
        if self._data is None:
            try:
                self._data = X.chart_data(self.view.wb, self.view.sheet, ch["ref"])
            except Exception:
                self._data = ([], [])
        p = QPainter(self)
        draw_chart(p, QRectF(self.rect()), ch["kind"], ch.get("title", ""), *self._data, scale=self.view.zoom)
        if self.hasFocus():
            p.setPen(QPen(QColor("#217346"), 2))
            p.setBrush(Qt.NoBrush)
            p.drawRect(self.rect().adjusted(1, 1, -1, -1))
            p.fillRect(QRect(self.width() - 9, self.height() - 9, 8, 8), QColor("#217346"))
        p.end()

    def focusInEvent(self, e):
        self.update()
        super().focusInEvent(e)

    def focusOutEvent(self, e):
        self.update()
        super().focusOutEvent(e)

    def _in_corner(self, pos):
        return pos.x() > self.width() - 14 and pos.y() > self.height() - 14

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton:
            self.setFocus()
            self.raise_()
            kind = "size" if self._in_corner(e.position().toPoint()) else "move"
            self._drag = (kind, e.globalPosition().toPoint(), self.geometry())
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        pos = e.position().toPoint()
        if self._drag is None:
            self.setCursor(Qt.SizeFDiagCursor if self._in_corner(pos) else Qt.SizeAllCursor)
            return
        kind, start, g = self._drag
        d = e.globalPosition().toPoint() - start
        if kind == "move":
            self.move(g.topLeft() + d)
        else:
            self.resize(max(MIN_W, g.width() + d.x()), max(MIN_H, g.height() + d.y()))

    def mouseReleaseEvent(self, e):
        if self._drag is None:
            return
        kind, _start, g0 = self._drag
        self._drag = None
        if self.geometry() == g0:
            return
        v = self.view
        ch = dict(self.chart)
        if kind == "move":
            # se engancha a la celda de arriba a la izquierda
            pos = self.geometry().topLeft()
            idx = v.indexAt(pos)
            r = max(0, idx.row()) if idx.isValid() else ch["anchor"][0]
            c = max(0, idx.column()) if idx.isValid() else ch["anchor"][1]
            ch["anchor"] = (r, c)
        else:
            ch["w"], ch["h"] = round(self.width() / v.zoom), round(self.height() / v.zoom)
        self._commit(ch, "Mover gráfico" if kind == "move" else "Tamaño del gráfico")

    def _commit(self, ch, label):
        v = self.view
        charts = list(v.sheet.charts)
        charts[self.index] = ch
        v.wb.begin(label)
        v.wb.set_attr(v.sheet, "charts", charts)
        v.wb.commit(v.sheet, None)

    def mouseDoubleClickEvent(self, e):
        self.view.chartEditRequested.emit(self.index)

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key_Delete, Qt.Key_Backspace):
            self.delete()
            return
        if e.key() == Qt.Key_Escape:
            self.view.setFocus()
            return
        super().keyPressEvent(e)

    def delete(self):
        v = self.view
        charts = [c for i, c in enumerate(v.sheet.charts) if i != self.index]
        v.wb.begin("Eliminar gráfico")
        v.wb.set_attr(v.sheet, "charts", charts)
        v.wb.commit(v.sheet, None)
        v.setFocus()

    def contextMenuEvent(self, e):
        m = QMenu(self)
        m.addAction("Cambiar el gráfico…").triggered.connect(lambda: self.view.chartEditRequested.emit(self.index))
        m.addAction("Eliminar el gráfico").triggered.connect(self.delete)
        m.exec(e.globalPos())
