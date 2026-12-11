"""Diálogos de la 1.1: gráfico, formato condicional, lista desplegable, filtro, quitar duplicados, texto en
columnas y buscar objetivo."""
from PySide6.QtCore import QRectF, QSize, Qt
from PySide6.QtGui import QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox, QFormLayout, QFrame, QHBoxLayout,
                               QLabel, QLineEdit, QListWidget, QListWidgetItem, QPlainTextEdit, QPushButton,
                               QRadioButton, QTableWidget, QTableWidgetItem, QVBoxLayout, QWidget)

from . import extras as X
from . import formula as F


def _buttons(dlg, ok_text="Aceptar"):
    bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    bb.button(QDialogButtonBox.Ok).setText(ok_text)
    bb.button(QDialogButtonBox.Cancel).setText("Cancelar")
    bb.accepted.connect(dlg.accept)
    bb.rejected.connect(dlg.reject)
    return bb


def rect_text(rect):
    r1, c1, r2, c2 = rect
    a, b = F.cell_name(r1, c1), F.cell_name(r2, c2)
    return a if a == b else f"{a}:{b}"


def parse_rect(text):
    t = (text or "").replace("$", "").strip().lstrip("=")
    if "!" in t:
        t = t.rsplit("!", 1)[1]
    ref = F.parse_ref(t)
    if ref is None:
        return None
    return (min(ref.r1, ref.r2), min(ref.c1, ref.c2), max(ref.r1, ref.r2), max(ref.c1, ref.c2))


def parse_cell(text):
    r = parse_rect(text)
    return (r[0], r[1]) if r and r[0] == r[2] and r[1] == r[3] else None


def _swatch(fill, color):
    pm = QPixmap(28, 16)
    pm.fill(QColor(fill or "#ffffff"))
    p = QPainter(pm)
    p.setPen(QColor(color or "#000000"))
    p.drawText(pm.rect(), Qt.AlignCenter, "Aa")
    p.setPen(QColor("#999"))
    p.drawRect(0, 0, 27, 15)
    p.end()
    return QIcon(pm)


# ================================================================ gráfico
class ChartDialog(QDialog):
    def __init__(self, parent, wb, sheet, chart):
        super().__init__(parent)
        self.setWindowTitle("Gráfico")
        self.wb, self.sheet = wb, sheet
        lay = QHBoxLayout(self)
        left = QVBoxLayout()
        f = QFormLayout()
        self.kind = QComboBox()
        for k, name in X.CHART_KINDS:
            self.kind.addItem(name, k)
        self.kind.setCurrentIndex(max(0, self.kind.findData(chart.get("kind", "col"))))
        self.title = QLineEdit(chart.get("title", ""))
        self.title.setPlaceholderText("(sin título)")
        self.range = QLineEdit(rect_text(chart["ref"]))
        f.addRow("Tipo", self.kind)
        f.addRow("Título", self.title)
        f.addRow("Datos", self.range)
        left.addLayout(f)
        n = QLabel("Los datos pueden llevar en la primera fila los nombres de las series y en la primera columna "
                   "las categorías. El gráfico cambia solo cuando cambian los datos.")
        n.setObjectName("muted")
        n.setWordWrap(True)
        n.setMaximumWidth(300)
        left.addWidget(n)
        left.addStretch()
        left.addWidget(_buttons(self))
        lay.addLayout(left)
        self.preview = _Preview(self)
        lay.addWidget(self.preview, 1)
        for w in (self.kind,):
            w.currentIndexChanged.connect(self.preview.update)
        self.title.textChanged.connect(self.preview.update)
        self.range.textChanged.connect(self.preview.update)

    def values(self):
        return {"kind": self.kind.currentData(), "title": self.title.text().strip(), "ref": parse_rect(self.range.text())}

    def accept(self):
        if parse_rect(self.range.text()) is None:
            self.range.setFocus()
            self.range.selectAll()
            return
        super().accept()


class _Preview(QWidget):
    def __init__(self, dlg):
        super().__init__()
        self.dlg = dlg
        self.setMinimumSize(QSize(420, 270))

    def paintEvent(self, _e):
        from .charts import draw_chart
        v = self.dlg.values()
        p = QPainter(self)
        if v["ref"] is None:
            p.drawText(self.rect(), Qt.AlignCenter, "Escribe un rango válido, por ejemplo A1:C8")
            return
        try:
            cats, series = X.chart_data(self.dlg.wb, self.dlg.sheet, v["ref"])
        except Exception:
            cats, series = [], []
        draw_chart(p, QRectF(self.rect()), v["kind"], v["title"], cats, series)
        p.end()


# ================================================================ formato condicional
class CondDialog(QDialog):
    def __init__(self, parent, rect):
        super().__init__(parent)
        self.setWindowTitle("Formato condicional")
        self.setMinimumWidth(460)
        f = QFormLayout(self)
        self.range = QLineEdit(rect_text(rect))
        self.kind = QComboBox()
        for k, name in X.COND_KINDS:
            self.kind.addItem(name, k)
        self.v1 = QLineEdit()
        self.v2 = QLineEdit()
        self.lab2 = QLabel("y")
        vrow = QHBoxLayout()
        vrow.addWidget(self.v1)
        vrow.addWidget(self.lab2)
        vrow.addWidget(self.v2)
        self.style = QComboBox()
        self.style.setIconSize(QSize(28, 16))
        for name, fill, color in X.COND_STYLES:
            self.style.addItem(_swatch(fill, color), name, (fill, color))
        self.scale = QComboBox()
        for name, cols in X.SCALES:
            pm = QPixmap(60, 14)
            p = QPainter(pm)
            for x in range(60):
                t = x / 59
                if len(cols) == 3:
                    col = X._mix(cols[0], cols[1], t * 2) if t < 0.5 else X._mix(cols[1], cols[2], (t - 0.5) * 2)
                else:
                    col = X._mix(cols[0], cols[-1], t)
                p.setPen(QColor(col))
                p.drawLine(x, 0, x, 13)
            p.end()
            self.scale.addItem(QIcon(pm), name, cols)
        self.scale.setIconSize(QSize(60, 14))
        self.bar = QComboBox()
        for name, col in (("Azul", "#638ec6"), ("Verde", "#63c384"), ("Rojo", "#ff555a"), ("Naranja", "#ffb628"),
                          ("Morado", "#d6007b")):
            pm = QPixmap(28, 14)
            pm.fill(QColor(col))
            self.bar.addItem(QIcon(pm), name, col)
        f.addRow("Celdas", self.range)
        f.addRow("Regla", self.kind)
        self.vrow_label = QLabel("Valor")
        f.addRow(self.vrow_label, vrow)
        self.style_label = QLabel("Formato")
        f.addRow(self.style_label, self.style)
        self.scale_label = QLabel("Colores")
        f.addRow(self.scale_label, self.scale)
        self.bar_label = QLabel("Color")
        f.addRow(self.bar_label, self.bar)
        f.addRow(_buttons(self))
        self.kind.currentIndexChanged.connect(self._kind)
        self._kind()

    def _kind(self):
        k = self.kind.currentData()
        needs_v = k in ("gt", "lt", "between", "eq", "contains", "top")
        for w in (self.vrow_label, self.v1):
            w.setVisible(needs_v)
        self.v2.setVisible(k == "between")
        self.lab2.setVisible(k == "between")
        self.vrow_label.setText("Cuántos" if k == "top" else "Texto" if k == "contains" else "Valor")
        if k == "top" and not self.v1.text():
            self.v1.setText("10")
        plain = k not in ("scale", "bar")
        for w in (self.style_label, self.style):
            w.setVisible(plain)
        for w in (self.scale_label, self.scale):
            w.setVisible(k == "scale")
        for w in (self.bar_label, self.bar):
            w.setVisible(k == "bar")
        self.adjustSize()

    def rule(self):
        rect = parse_rect(self.range.text())
        if rect is None:
            return None
        k = self.kind.currentData()
        rule = {"rect": rect, "kind": k}
        if k in ("gt", "lt", "between", "eq", "contains", "top"):
            rule["v1"] = self.v1.text().strip()
        if k == "between":
            rule["v2"] = self.v2.text().strip()
        if k == "scale":
            rule["colors"] = list(self.scale.currentData())
        elif k == "bar":
            rule["color"] = self.bar.currentData()
        else:
            fill, color = self.style.currentData()
            if fill:
                rule["fill"] = fill
            if color:
                rule["color"] = color
        return rule

    def accept(self):
        r = self.rule()
        if r is None:
            self.range.setFocus()
            return
        if r["kind"] in ("gt", "lt", "between", "top") and X._to_num(r.get("v1")) is None:
            self.v1.setFocus()
            return
        if r["kind"] == "between" and X._to_num(r.get("v2")) is None:
            self.v2.setFocus()
            return
        super().accept()


# ================================================================ lista desplegable
class ListDialog(QDialog):
    def __init__(self, parent, rect, current=None):
        super().__init__(parent)
        self.setWindowTitle("Lista desplegable")
        self.setMinimumWidth(420)
        lay = QVBoxLayout(self)
        f = QFormLayout()
        self.range = QLineEdit(rect_text(current["rect"] if current else rect))
        f.addRow("Celdas", self.range)
        lay.addLayout(f)
        self.r_items = QRadioButton("Escribir los valores (uno por línea):")
        self.items = QPlainTextEdit()
        self.items.setPlaceholderText("Sí\nNo\nPendiente")
        self.items.setMinimumHeight(120)
        self.r_src = QRadioButton("Tomarlos de unas celdas de la hoja:")
        self.src = QLineEdit()
        self.src.setPlaceholderText("Por ejemplo  F1:F6  u  Hoja2!A1:A20")
        lay.addWidget(self.r_items)
        lay.addWidget(self.items)
        lay.addWidget(self.r_src)
        lay.addWidget(self.src)
        if current and current.get("source"):
            self.r_src.setChecked(True)
            self.src.setText(current["source"])
        else:
            self.r_items.setChecked(True)
            if current:
                self.items.setPlainText("\n".join(current.get("items") or []))
        n = QLabel("En esas celdas aparece una flecha para elegir el valor (también con Alt+↓), y no se puede "
                   "escribir nada que no esté en la lista. Deja la lista vacía para quitarla.")
        n.setObjectName("muted")
        n.setWordWrap(True)
        lay.addWidget(n)
        lay.addWidget(_buttons(self))
        self.items.textChanged.connect(lambda: self.r_items.setChecked(True))
        self.src.textEdited.connect(lambda _t: self.r_src.setChecked(True))

    def values(self):
        rect = parse_rect(self.range.text())
        if self.r_src.isChecked():
            return rect, None, (self.src.text().strip() or None)
        items = [x.strip() for x in self.items.toPlainText().replace(";", "\n").splitlines() if x.strip()]
        return rect, list(dict.fromkeys(items)), None


# ================================================================ filtro
class FilterPopup(QDialog):
    """Ventanita del botón de filtro: ordenar y elegir qué valores se ven."""
    SORT_ASC, SORT_DESC = 10, 11

    def __init__(self, parent, title, values, allowed):
        super().__init__(parent, Qt.Popup)
        self.setObjectName("filterpopup")
        self.result_sort = None
        lay = QVBoxLayout(self)
        lay.setContentsMargins(8, 8, 8, 8)
        t = QLabel(f"<b>{title}</b>")
        lay.addWidget(t)
        b1 = QPushButton("Ordenar de menor a mayor (A → Z)")
        b2 = QPushButton("Ordenar de mayor a menor (Z → A)")
        for b, code in ((b1, self.SORT_ASC), (b2, self.SORT_DESC)):
            b.setFlat(True)
            b.setStyleSheet("text-align: left; padding: 4px 6px;")
            b.clicked.connect(lambda _=False, code=code: self._sort(code))
            lay.addWidget(b)
        line = QFrame()
        line.setFrameShape(QFrame.HLine)
        lay.addWidget(line)
        self.search = QLineEdit()
        self.search.setPlaceholderText("Buscar…")
        self.search.textChanged.connect(self._search)
        lay.addWidget(self.search)
        self.list = QListWidget()
        self.list.setMinimumSize(260, 220)
        self.all = QListWidgetItem("(Seleccionar todo)")
        self.all.setFlags(self.all.flags() | Qt.ItemIsUserCheckable)
        self.list.addItem(self.all)
        for v in values:
            it = QListWidgetItem(v if v != "" else "(vacías)")
            it.setData(Qt.UserRole, v)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked if allowed is None or v in allowed else Qt.Unchecked)
            self.list.addItem(it)
        self._sync_all()
        self.list.itemChanged.connect(self._changed)
        lay.addWidget(self.list, 1)
        row = QHBoxLayout()
        self.clear_btn = QPushButton("Quitar el filtro")
        self.clear_btn.clicked.connect(self._clear)
        row.addWidget(self.clear_btn)
        row.addStretch()
        ok = QPushButton("Aceptar")
        ok.setDefault(True)
        ok.clicked.connect(self.accept)
        cancel = QPushButton("Cancelar")
        cancel.clicked.connect(self.reject)
        row.addWidget(ok)
        row.addWidget(cancel)
        lay.addLayout(row)
        self._busy = False

    def _items(self):
        return [self.list.item(i) for i in range(1, self.list.count())]

    def _sync_all(self):
        its = [i for i in self._items() if not i.isHidden()]
        n = sum(1 for i in its if i.checkState() == Qt.Checked)
        self.all.setCheckState(Qt.Checked if n == len(its) else Qt.Unchecked if n == 0 else Qt.PartiallyChecked)

    def _changed(self, item):
        if getattr(self, "_busy", False):
            return
        self._busy = True
        if item is self.all:
            st = Qt.Unchecked if self.all.checkState() == Qt.Unchecked else Qt.Checked
            for i in self._items():
                if not i.isHidden():
                    i.setCheckState(st)
        self._sync_all()
        self._busy = False

    def _search(self, t):
        t = t.strip().casefold()
        for i in self._items():
            i.setHidden(bool(t) and t not in i.text().casefold())

    def _sort(self, code):
        self.result_sort = code
        self.done(code)

    def _clear(self):
        self._busy = True
        for i in self._items():
            i.setCheckState(Qt.Checked)
        self._busy = False
        self.accept()

    def allowed(self):
        """Valores que se ven, o None si se ven todos."""
        vals = [i.data(Qt.UserRole) for i in self._items() if i.checkState() == Qt.Checked
                and (not i.isHidden() or not self.search.text())]
        if self.search.text().strip():
            vals = [i.data(Qt.UserRole) for i in self._items() if not i.isHidden() and i.checkState() == Qt.Checked]
        if len(vals) == len(self._items()):
            return None
        return set(vals)


# ================================================================ quitar duplicados
class DuplicatesDialog(QDialog):
    def __init__(self, parent, headers, has_header):
        super().__init__(parent)
        self.setWindowTitle("Quitar duplicados")
        self.setMinimumWidth(380)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Se quitan las filas que repiten los valores de las columnas marcadas\n"
                             "(se queda la primera de cada grupo)."))
        self.header = QCheckBox("La primera fila tiene los títulos")
        self.header.setChecked(has_header)
        lay.addWidget(self.header)
        self.list = QListWidget()
        for col, name in headers:
            it = QListWidgetItem(name)
            it.setData(Qt.UserRole, col)
            it.setFlags(it.flags() | Qt.ItemIsUserCheckable)
            it.setCheckState(Qt.Checked)
            self.list.addItem(it)
        lay.addWidget(self.list)
        lay.addWidget(_buttons(self, "Quitar duplicados"))

    def columns(self):
        return [self.list.item(i).data(Qt.UserRole) for i in range(self.list.count())
                if self.list.item(i).checkState() == Qt.Checked]


# ================================================================ texto en columnas
class TextColumnsDialog(QDialog):
    def __init__(self, parent, wb, sheet, rect):
        super().__init__(parent)
        self.setWindowTitle("Texto en columnas")
        self.wb, self.sheet, self.rect = wb, sheet, rect
        lay = QVBoxLayout(self)
        f = QFormLayout()
        self.sep = QComboBox()
        for name, sep in X.SEPARATORS:
            self.sep.addItem(name, sep)
        self.sep.addItem("Otro…", None)
        self.other = QLineEdit()
        self.other.setMaxLength(3)
        self.other.setMaximumWidth(60)
        row = QHBoxLayout()
        row.addWidget(self.sep, 1)
        row.addWidget(self.other)
        f.addRow("Separar por", row)
        lay.addLayout(f)
        lay.addWidget(QLabel("Vista previa:"))
        self.table = QTableWidget()
        self.table.setMinimumSize(480, 160)
        self.table.verticalHeader().hide()
        lay.addWidget(self.table)
        lay.addWidget(_buttons(self, "Separar"))
        # se elige solo el separador que más aparece
        sample = " ".join(X.display(wb, sheet, r, rect[1]) for r in range(rect[0], min(rect[2], rect[0] + 20) + 1))
        best = max(range(len(X.SEPARATORS)), key=lambda i: sample.count(X.SEPARATORS[i][1]) * (0.3 if i == 3 else 1))
        self.sep.setCurrentIndex(best)
        self.sep.currentIndexChanged.connect(self._preview)
        self.other.textChanged.connect(self._preview)
        self._preview()

    def separator(self):
        s = self.sep.currentData()
        return s if s is not None else (self.other.text() or None)

    def _preview(self):
        self.other.setEnabled(self.sep.currentData() is None)
        sep = self.separator()
        rows = X.split_preview(self.wb, self.sheet, self.rect, sep) if sep else []
        n = max((len(r) for r in rows), default=1)
        self.table.setColumnCount(n)
        self.table.setRowCount(len(rows))
        self.table.setHorizontalHeaderLabels([F.col_name(self.rect[1] + k) for k in range(n)])
        for i, r in enumerate(rows):
            for k, t in enumerate(r):
                self.table.setItem(i, k, QTableWidgetItem(t))


# ================================================================ buscar objetivo
class GoalSeekDialog(QDialog):
    def __init__(self, parent, target=""):
        super().__init__(parent)
        self.setWindowTitle("Buscar objetivo")
        f = QFormLayout(self)
        self.target = QLineEdit(target)
        self.target.setPlaceholderText("celda con la fórmula, p. ej. B10")
        self.goal = QLineEdit()
        self.goal.setPlaceholderText("el resultado que quieres")
        self.change = QLineEdit()
        self.change.setPlaceholderText("celda que se puede cambiar, p. ej. B2")
        f.addRow("Que la celda", self.target)
        f.addRow("dé el valor", self.goal)
        f.addRow("cambiando la celda", self.change)
        n = QLabel("Ejemplo: qué precio (B2) hace falta para que el beneficio (B10) sea 1.000.")
        n.setObjectName("muted")
        n.setWordWrap(True)
        f.addRow(n)
        f.addRow(_buttons(self, "Buscar"))

    def values(self):
        return parse_cell(self.target.text()), X._to_num(self.goal.text().replace(".", "").replace(",", ".")
                                                          if "," in self.goal.text() else self.goal.text()), \
            parse_cell(self.change.text())

    def accept(self):
        t, g, c = self.values()
        for ok, w in ((t, self.target), (g is not None, self.goal), (c, self.change)):
            if not ok:
                w.setFocus()
                w.selectAll()
                return
        super().accept()
