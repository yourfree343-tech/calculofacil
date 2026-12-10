"""La cuadrícula: modelo de Qt sobre una hoja, vista con aspecto de Excel y editor de celdas.

- El texto largo «se sale» a las celdas vacías de al lado (cada celda pinta su trozo, así no se borra al
  repintar solo una).
- La selección se marca con un velo y un borde; abajo a la derecha está el controlador de relleno.
- Al escribir una fórmula, un clic en otra celda (o arrastrar) mete su referencia.
"""
from PySide6.QtCore import QAbstractTableModel, QEvent, QModelIndex, QPoint, QRect, QSize, Qt, QTimer, Signal
from PySide6.QtGui import QBrush, QColor, QFont, QFontMetrics, QKeySequence, QPainter, QPen
from PySide6.QtWidgets import (QAbstractItemView, QHeaderView, QLineEdit, QStyle, QStyledItemDelegate,
                               QTableView)

from . import formula as F
from .functions import Err
from .numfmt import format_value
from .workbook import DEFAULT_COL_W, DEFAULT_ROW_H

GRID = QColor("#e1e3e6")
SEL_FILL = QColor(33, 115, 70, 38)
SEL_BORDER = QColor("#217346")
REF_COLORS = ["#2f6fdd", "#d9480f", "#7b2cbf", "#2b8a3e", "#c2255c", "#0b7285"]
OVERFLOW_SCAN = 40
BASE_FONT = ("Calibri", 11)


class CellView:
    __slots__ = ("text", "color", "style", "value", "is_num")

    def __init__(self, text, color, style, value):
        self.text, self.color, self.style, self.value = text, color, style, value
        self.is_num = isinstance(value, float) and not isinstance(value, bool)


class SheetModel(QAbstractTableModel):
    error = Signal(str)
    layoutRefresh = Signal()

    def __init__(self, wb, sheet):
        super().__init__()
        self.wb, self.sheet = wb, sheet
        self.cache = {}
        self.failed = None         # (fila, columna, texto) de la última fórmula que no se entendió
        self.rows, self.cols = self._wanted()
        wb.changed.connect(self._changed)

    def _wanted(self, extra_r=0, extra_c=0):
        mr, mc = self.sheet.extent()
        return max(mr + 60, 200, extra_r), max(mc + 8, 26, extra_c)

    # ---------------------------------------------------------------- Qt
    def rowCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self.rows

    def columnCount(self, parent=QModelIndex()):
        return 0 if parent.isValid() else self.cols

    def flags(self, index):
        return Qt.ItemIsSelectable | Qt.ItemIsEnabled | Qt.ItemIsEditable

    def headerData(self, section, orientation, role=Qt.DisplayRole):
        if role == Qt.DisplayRole:
            return F.col_name(section) if orientation == Qt.Horizontal else str(section + 1)
        if role == Qt.TextAlignmentRole:
            return Qt.AlignCenter
        return None

    def data(self, index, role=Qt.DisplayRole):
        if not index.isValid():
            return None
        r, c = index.row(), index.column()
        if role == Qt.DisplayRole:
            return self.view(r, c).text
        if role == Qt.EditRole:
            return self.wb.input_text(self.sheet, r, c)
        if role == Qt.ToolTipRole:
            v = self.view(r, c).value
            if isinstance(v, Err):
                return _ERROR_HELP.get(v.code)
        return None

    def setData(self, index, value, role=Qt.EditRole):
        if role != Qt.EditRole or not index.isValid():
            return False
        try:
            self.wb.set_input(self.sheet, index.row(), index.column(), value)
        except F.FormulaError as e:
            self.failed = (index.row(), index.column(), value)
            self.error.emit(str(e))
            return False
        return True

    # ---------------------------------------------------------------- lo que se pinta
    def view(self, r, c):
        key = (r, c)
        v = self.cache.get(key)
        if v is None:
            cell = self.sheet.cells.get(key)
            if cell is None:
                v = _EMPTY
            else:
                val = self.wb.value(self.sheet, r, c)
                text, color = format_value(val, cell.style.fmt)
                v = CellView(text, color, cell.style, val)
            self.cache[key] = v
        return v

    def _changed(self, sheet, rect):
        if sheet is not None and sheet is not self.sheet:
            # las fórmulas de esta hoja pueden depender de la otra
            self.cache.clear()
            self.dataChanged.emit(self.index(0, 0), self.index(self.rows - 1, self.cols - 1))
            return
        self.cache.clear()
        self.ensure_size()
        self.dataChanged.emit(self.index(0, 0), self.index(self.rows - 1, self.cols - 1))
        if rect is None:
            self.layoutRefresh.emit()

    def ensure_size(self, min_rows=0, min_cols=0):
        wr, wc = self._wanted(min_rows, min_cols)
        if wr > self.rows:
            self.beginInsertRows(QModelIndex(), self.rows, wr - 1)
            self.rows = wr
            self.endInsertRows()
        if wc > self.cols:
            self.beginInsertColumns(QModelIndex(), self.cols, wc - 1)
            self.cols = wc
            self.endInsertColumns()


_EMPTY = CellView("", None, None, None)
_ERROR_HELP = {
    "#DIV/0!": "División entre cero (o entre una celda vacía).",
    "#VALUE!": "Algún valor no es del tipo que espera la fórmula (por ejemplo, texto donde va un número).",
    "#NAME?": "La fórmula usa un nombre o una función que no existe. Revisa cómo está escrito.",
    "#REF!": "La fórmula se refiere a celdas que ya no existen (se borraron filas o columnas).",
    "#N/A": "No se encuentra el valor buscado.",
    "#NUM!": "El número no es válido para esta operación (o es demasiado grande).",
    "#CIRC!": "Referencia circular: la fórmula depende de su propio resultado.",
}


# ================================================================ pintar celdas
def cell_font(style, base=None):
    f = QFont(base) if base else QFont(*BASE_FONT)
    if style is None:
        return f
    if style.font:
        f.setFamily(style.font)
    if style.size:
        f.setPointSizeF(style.size)
    f.setBold(style.bold)
    f.setItalic(style.italic)
    f.setUnderline(style.underline)
    f.setStrikeOut(style.strike)
    return f


class CellDelegate(QStyledItemDelegate):
    def __init__(self, view):
        super().__init__(view)
        self.view = view

    # ---------------------------------------------------------------- pintar
    def paint(self, p, opt, index):
        view = self.view
        model = index.model()
        r, c = index.row(), index.column()
        rect = opt.rect
        cv = model.view(r, c)
        st = cv.style
        p.save()
        # fondo
        if st is not None and st.fill:
            p.fillRect(rect, QColor(st.fill))
        # cuadrícula (abajo y a la derecha), salvo donde pasa texto desbordado
        over = self._overflow_for(model, r, c)
        if view.gridlines:
            p.setPen(GRID)
            if not (over and over[2] > c):
                p.drawLine(rect.topRight(), rect.bottomRight())
            p.drawLine(rect.bottomLeft(), rect.bottomRight())
        # texto
        if over:
            orow, ocol, last_c, first_c = over
            ocv = model.view(orow, ocol)
            self._draw_text(p, ocv, view.span_rect(orow, ocol), clip=rect,
                            extended=(view.columnViewportPosition(first_c),
                                      view.columnViewportPosition(last_c) + view.columnWidth(last_c)))
        elif cv.text:
            self._draw_text(p, cv, rect, clip=rect)
        # bordes de la celda
        if st is not None and any(st.borders):
            self._borders(p, rect, st.borders)
        # selección
        if opt.state & QStyle.State_Selected and not view.is_current(r, c):
            p.fillRect(rect, SEL_FILL)
        p.restore()

    def _draw_text(self, p, cv, rect, clip, extended=None):
        st = cv.style
        font = cell_font(st, self.view.font_base)
        p.setFont(font)
        color = cv.color or (st.color if st is not None else None) or "#000000"
        if isinstance(cv.value, Err):
            color = "#c0392b"
        p.setPen(QColor(color))
        al = st.halign if st is not None else None
        if al is None:
            al = "right" if cv.is_num else "center" if isinstance(cv.value, (bool, Err)) else "left"
        va = st.valign if st is not None else "bottom"
        flags = {"left": Qt.AlignLeft, "center": Qt.AlignHCenter, "right": Qt.AlignRight}[al]
        flags |= {"top": Qt.AlignTop, "center": Qt.AlignVCenter, "bottom": Qt.AlignBottom}.get(va, Qt.AlignBottom)
        pad = 3 + (st.indent * 9 if st is not None and st.indent else 0)
        r = QRect(rect.x() + pad, rect.y() + 1, rect.width() - 2 * pad, rect.height() - 3)
        text = cv.text
        fm = QFontMetrics(font)
        if st is not None and st.wrap:
            flags |= Qt.TextWordWrap
            p.setClipRect(clip.adjusted(0, 0, -1, -1))
            p.drawText(r, flags, text)
            return
        w = fm.horizontalAdvance(text)
        if cv.is_num and w > r.width() and extended is None:
            # los números que no caben: ### como Excel
            n = max(1, r.width() // max(1, fm.horizontalAdvance("#")))
            text = "#" * n
            flags = (flags & ~(Qt.AlignLeft | Qt.AlignHCenter)) | Qt.AlignRight
        if extended is not None:
            x0, x1 = extended
            r = QRect(x0 + pad, r.y(), x1 - x0 - 2 * pad, r.height())
            p.setClipRect(clip)      # el texto sigue en la celda de al lado: sin hueco en el borde
            p.drawText(r, flags | Qt.TextSingleLine, text)
            return
        if w > r.width():
            r = QRect(r.x(), r.y(), w + 4, r.height()) if al == "left" else r
        p.setClipRect(clip.adjusted(0, 0, -1, -1))
        p.drawText(r, flags | Qt.TextSingleLine, text)

    def _overflow_for(self, model, r, c):
        """Si en (r, c) hay que pintar texto desbordado de otra celda (o el propio texto se sale):
        (fila, columna de origen, última columna, primera columna) o None."""
        view = self.view
        if view.has_span(r, c):
            return None
        cv = model.view(r, c)
        if cv.text:
            ext = self._extent_of(model, r, c, cv)
            return (r, c, ext[1], ext[0]) if ext and ext != (c, c) else None
        sheet = model.sheet
        # buscar a la izquierda una celda con texto que llegue hasta aquí
        for k in range(c - 1, max(-1, c - OVERFLOW_SCAN), -1):
            if (r, k) in sheet.cells:
                ocv = model.view(r, k)
                if ocv.text:
                    ext = self._extent_of(model, r, k, ocv)
                    if ext and ext[0] <= c <= ext[1]:
                        return (r, k, ext[1], ext[0])
                    break
        for k in range(c + 1, min(model.cols, c + OVERFLOW_SCAN)):
            if (r, k) in sheet.cells:
                ocv = model.view(r, k)
                if ocv.text:
                    ext = self._extent_of(model, r, k, ocv)
                    if ext and ext[0] <= c <= ext[1]:
                        return (r, k, ext[1], ext[0])
                    break
        return None

    def _extent_of(self, model, r, c, cv):
        """Columnas que ocupa el texto de (r, c): (primera, última)."""
        st = cv.style
        if cv.is_num or (st is not None and st.wrap) or isinstance(cv.value, (bool, Err)) or self.view.has_span(r, c):
            return (c, c)
        key = (r, c, cv.text)
        hit = self.view.extent_cache.get(key)
        if hit is not None:
            return hit
        fm = QFontMetrics(cell_font(st, self.view.font_base))
        need = fm.horizontalAdvance(cv.text) + 6
        view = self.view
        width = view.columnWidth(c)
        al = (st.halign if st is not None else None) or "left"
        first = last = c
        if need > width:
            if al == "left":
                k = c + 1
                while width < need and k < model.cols and not model.view(r, k).text and not view.has_span(r, k):
                    width += view.columnWidth(k)
                    last = k
                    k += 1
            elif al == "right":
                k = c - 1
                while width < need and k >= 0 and not model.view(r, k).text:
                    width += view.columnWidth(k)
                    first = k
                    k -= 1
            else:
                lk, rk = c - 1, c + 1
                while width < need:
                    grew = False
                    if rk < model.cols and not model.view(r, rk).text:
                        width += view.columnWidth(rk)
                        last = rk
                        rk += 1
                        grew = True
                    if width < need and lk >= 0 and not model.view(r, lk).text:
                        width += view.columnWidth(lk)
                        first = lk
                        lk -= 1
                        grew = True
                    if not grew:
                        break
        res = (first, last)
        view.extent_cache[key] = res
        return res

    @staticmethod
    def _borders(p, rect, borders):
        t, ri, bo, le = borders
        for b, a, z in ((t, rect.topLeft(), rect.topRight()), (bo, rect.bottomLeft(), rect.bottomRight()),
                        (le, rect.topLeft(), rect.bottomLeft()), (ri, rect.topRight(), rect.bottomRight())):
            if not b:
                continue
            style, color = b
            w = {"medium": 2, "thick": 3, "double": 1}.get(style, 1)
            pen = QPen(QColor(color or "#000000"), w)
            pen.setStyle({"dashed": Qt.DashLine, "dotted": Qt.DotLine}.get(style, Qt.SolidLine))
            p.setPen(pen)
            p.drawLine(a, z)

    # ---------------------------------------------------------------- editar
    def createEditor(self, parent, opt, index):
        ed = CellEditor(parent, self.view)
        ed.preset = self.view.edit_preset()
        ed.enter_mode = getattr(self.view, "_enter_mode", False)
        self.view._enter_mode = False
        self.view.point_target = ed
        return ed

    def setEditorData(self, editor, index):
        if editor.preset is not None:
            editor.setText(editor.preset)
            editor.preset = None
        elif not editor.text():
            editor.setText(index.data(Qt.EditRole) or "")
        st = index.model().view(index.row(), index.column()).style
        editor.setFont(cell_font(st, self.view.font_base))
        QTimer.singleShot(0, lambda: _cursor_end(editor))

    def setModelData(self, editor, model, index):
        model.setData(index, editor.text(), Qt.EditRole)

    def updateEditorGeometry(self, editor, opt, index):
        r = self.view.span_rect(index.row(), index.column())
        fm = QFontMetrics(editor.font())
        w = max(r.width(), min(fm.horizontalAdvance(editor.text()) + 24, self.view.viewport().width() - r.x()))
        editor.setGeometry(QRect(r.x(), r.y(), w, max(r.height(), fm.height() + 6)))

    def eventFilter(self, editor, e):
        if e.type() == QEvent.FocusOut and isinstance(editor, CellEditor) and editor.can_point():
            from PySide6.QtWidgets import QApplication
            if e.reason() == Qt.MouseFocusReason and QApplication.focusWidget() is self.view:
                return True     # se está señalando una celda: el editor sigue abierto
        if e.type() == QEvent.KeyPress and isinstance(editor, CellEditor):
            k = e.key()
            if k in (Qt.Key_Return, Qt.Key_Enter):
                if e.modifiers() & Qt.AltModifier:
                    editor.insert("\n")
                    return True
                self.commitData.emit(editor)
                self.closeEditor.emit(editor, QStyledItemDelegate.NoHint)
                self.view.move_after_edit(-1 if e.modifiers() & Qt.ShiftModifier else 1, 0)
                return True
            if k in (Qt.Key_Tab, Qt.Key_Backtab):
                self.commitData.emit(editor)
                self.closeEditor.emit(editor, QStyledItemDelegate.NoHint)
                self.view.move_after_edit(0, -1 if k == Qt.Key_Backtab or e.modifiers() & Qt.ShiftModifier else 1)
                return True
            if k == Qt.Key_Escape:
                self.closeEditor.emit(editor, QStyledItemDelegate.RevertModelCache)
                self.view.editing_done()
                return True
            # en modo «escribir» (no F2) las flechas terminan la edición y mueven, como en Excel
            if k in (Qt.Key_Up, Qt.Key_Down, Qt.Key_Left, Qt.Key_Right) and editor.enter_mode \
                    and not editor.text().startswith("="):
                self.commitData.emit(editor)
                self.closeEditor.emit(editor, QStyledItemDelegate.NoHint)
                d = {Qt.Key_Up: (-1, 0), Qt.Key_Down: (1, 0), Qt.Key_Left: (0, -1), Qt.Key_Right: (0, 1)}[k]
                self.view.move_after_edit(*d)
                return True
        return super().eventFilter(editor, e)


def _cursor_end(editor):
    try:
        editor.deselect()
        editor.end(False)
    except RuntimeError:
        pass


class PointMixin:
    """Meter referencias con el ratón mientras se escribe una fórmula (en la celda o en la barra)."""
    OPS = "=(;+-*/^&<>:"

    def init_point(self):
        self._ref_span = None      # (inicio, fin) de la última referencia metida con el ratón
        self.textEdited.connect(lambda _t: setattr(self, "_ref_span", None))

    def can_point(self):
        t = self.text()
        if not t.startswith("="):
            return False
        pos = self.cursorPosition()
        if self._ref_span and self._ref_span[1] == pos:
            return True
        before = t[:pos].rstrip(" ")
        return bool(before) and before[-1] in self.OPS

    def insert_ref(self, r1, c1, r2, c2, sheet_name, replace_last=False, own_sheet=None):
        own = own_sheet or self.own_sheet()
        ref = F.cell_name(r1, c1) if (r1, c1) == (r2, c2) else f"{F.cell_name(r1, c1)}:{F.cell_name(r2, c2)}"
        if own is not None and sheet_name.lower() != own.lower():
            ref = F.quote_sheet(sheet_name) + "!" + ref
        t = self.text()
        if self._ref_span and self._ref_span[1] == self.cursorPosition():
            a, b = self._ref_span
        else:
            a = b = self.cursorPosition()
        self.setText(t[:a] + ref + t[b:])
        self.setCursorPosition(a + len(ref))
        self._ref_span = (a, a + len(ref))
        self.textChanged.emit(self.text())

    def own_sheet(self):
        return None

    def refocus(self):
        self.setFocus()


class CellEditor(PointMixin, QLineEdit):
    def __init__(self, parent, view):
        super().__init__(parent)
        self.view = view
        self.preset = None
        self.enter_mode = True     # empezó escribiendo (no con F2 o doble clic)
        self.setFrame(False)
        self.setStyleSheet("QLineEdit { border: 2px solid #217346; padding: 0 2px; background: white; color: black; "
                           "selection-background-color: #b7dfc7; selection-color: black; }")
        self.textChanged.connect(view.editorTextChanged)
        self.init_point()

    def own_sheet(self):
        return self.view.sheet.name


# ================================================================ la vista
class GridView(QTableView):
    currentCellChanged = Signal(int, int)
    selectionStats = Signal()
    message = Signal(str)
    editorTextChanged = Signal(str)
    fillRequested = Signal(tuple, tuple)        # origen, destino
    contextRequested = Signal(QPoint)
    headerContext = Signal(int, int, QPoint)     # eje, índice, posición

    def __init__(self, model):
        super().__init__()
        self.setObjectName("grid")
        self.font_base = QFont(*BASE_FONT)
        self.gridlines = True
        self.extent_cache = {}
        self._spans = {}
        self._custom_rows = set()
        self._custom_cols = set()
        self.copy_rect = None
        self.ref_marks = []        # referencias de la fórmula que se escribe (para colorearlas)
        self.point_target = None   # editor (celda o barra) al que se añaden referencias con clic
        self._point_anchor = None
        self._fill_drag = None
        self.setModel(model)
        self.delegate = CellDelegate(self)
        self.setItemDelegate(self.delegate)
        self.setShowGrid(False)
        # las celdas son siempre «papel» blanco (también con el tema oscuro) y la selección la pinta la vista
        self.setStyleSheet("QTableView#grid { background: white; color: black; border: none; "
                           "selection-background-color: transparent; selection-color: black; } "
                           "QTableView#grid::item, QTableView#grid::item:selected, QTableView#grid::item:focus "
                           "{ background: transparent; border: none; }")
        self.setSelectionMode(QAbstractItemView.ExtendedSelection)
        self.setSelectionBehavior(QAbstractItemView.SelectItems)
        self.setEditTriggers(QAbstractItemView.DoubleClicked)
        self.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.setVerticalScrollMode(QAbstractItemView.ScrollPerPixel)
        self.setCornerButtonEnabled(True)
        self.setWordWrap(False)
        self.setTabKeyNavigation(False)
        self.setMouseTracking(True)
        hh, vh = self.horizontalHeader(), self.verticalHeader()
        hh.setDefaultSectionSize(DEFAULT_COL_W)
        vh.setDefaultSectionSize(DEFAULT_ROW_H)
        hh.setMinimumSectionSize(6)
        vh.setMinimumSectionSize(6)
        vh.setDefaultAlignment(Qt.AlignCenter)
        hh.setSectionResizeMode(QHeaderView.Interactive)
        vh.setSectionResizeMode(QHeaderView.Interactive)
        hh.setHighlightSections(True)
        vh.setHighlightSections(True)
        hh.setContextMenuPolicy(Qt.CustomContextMenu)
        vh.setContextMenuPolicy(Qt.CustomContextMenu)
        hh.customContextMenuRequested.connect(lambda p: self.headerContext.emit(1, hh.logicalIndexAt(p),
                                                                                hh.mapToGlobal(p)))
        vh.customContextMenuRequested.connect(lambda p: self.headerContext.emit(0, vh.logicalIndexAt(p),
                                                                                vh.mapToGlobal(p)))
        hh.sectionResized.connect(lambda i, o, n: self._resized(1, i, n))
        vh.sectionResized.connect(lambda i, o, n: self._resized(0, i, n))
        hh.sectionHandleDoubleClicked.connect(self.autofit_column)
        self._pending_sizes = {0: {}, 1: {}}
        self._size_timer = QTimer(self, singleShot=True, interval=350, timeout=self._commit_sizes)
        self._applying = False
        self.verticalScrollBar().valueChanged.connect(self._grow_rows)
        self.horizontalScrollBar().valueChanged.connect(self._grow_cols)
        self.selectionModel().currentChanged.connect(self._current_changed)
        self.selectionModel().selectionChanged.connect(lambda *_: (self.selectionStats.emit(),
                                                                   self.viewport().update()))
        model.layoutRefresh.connect(self.apply_layout)
        model.error.connect(self.message)
        self.apply_layout()
        self.setCurrentIndex(model.index(0, 0))

    @property
    def sheet(self):
        return self.model().sheet

    @property
    def wb(self):
        return self.model().wb

    # ---------------------------------------------------------------- tamaños, combinaciones y ocultas
    def apply_layout(self):
        self._applying = True
        try:
            s = self.sheet
            self.extent_cache.clear()
            hh, vh = self.horizontalHeader(), self.verticalHeader()
            for c in self._custom_cols - set(s.col_widths):
                if c < self.model().cols:
                    hh.resizeSection(c, DEFAULT_COL_W)
            for r in self._custom_rows - set(s.row_heights):
                if r < self.model().rows:
                    vh.resizeSection(r, DEFAULT_ROW_H)
            self.model().ensure_size(max(s.row_heights, default=0) + 1, max(s.col_widths, default=0) + 1)
            for c, w in s.col_widths.items():
                if hh.sectionSize(c) != w:
                    hh.resizeSection(c, w)
            for r, h in s.row_heights.items():
                if vh.sectionSize(r) != h:
                    vh.resizeSection(r, h)
            self._custom_cols, self._custom_rows = set(s.col_widths), set(s.row_heights)
            for c in range(self.model().cols):
                hidden = c in s.hidden_cols
                if self.isColumnHidden(c) != hidden:
                    self.setColumnHidden(c, hidden)
            for r in range(self.model().rows):
                hidden = r in s.hidden_rows
                if self.isRowHidden(r) != hidden:
                    self.setRowHidden(r, hidden)
            new = {(m[0], m[1]): m for m in s.merges}
            if new != self._spans:
                self.clearSpans()
                for (r1, c1, r2, c2) in s.merges:
                    self.setSpan(r1, c1, r2 - r1 + 1, c2 - c1 + 1)
                self._spans = new
        finally:
            self._applying = False
        self.viewport().update()

    def has_span(self, r, c):
        return self.rowSpan(r, c) > 1 or self.columnSpan(r, c) > 1

    def span_rect(self, r, c):
        rs, cs = self.rowSpan(r, c), self.columnSpan(r, c)
        x = self.columnViewportPosition(c)
        y = self.rowViewportPosition(r)
        w = sum(self.columnWidth(k) for k in range(c, c + cs))
        h = sum(self.rowHeight(k) for k in range(r, r + rs))
        return QRect(x, y, w, h)

    def _resized(self, axis, i, n):
        if self._applying:
            return
        self.extent_cache.clear()
        self._pending_sizes[axis][i] = n
        self._size_timer.start()

    def _commit_sizes(self):
        for axis in (0, 1):
            d = self._pending_sizes[axis]
            if d:
                attr = "row_heights" if axis == 0 else "col_widths"
                cur = dict(getattr(self.sheet, attr))
                cur.update(d)
                self.wb.begin("Tamaño")
                self.wb.set_attr(self.sheet, attr, cur)
                self.wb.commit(self.sheet, (0, 0, 0, 0))
                if axis == 0:
                    self._custom_rows |= set(d)
                else:
                    self._custom_cols |= set(d)
                self._pending_sizes[axis] = {}

    def autofit_column(self, c):
        cols = self.selected_columns()
        if c not in cols:
            cols = [c]
        self.wb.set_sizes(self.sheet, 1, cols, None)
        for col in cols:
            w = self.best_width(col)
            if w:
                self.wb.set_sizes(self.sheet, 1, [col], w)

    def best_width(self, c):
        m = self.model()
        best = 0
        for (r, cc) in self.sheet.cells:
            if cc != c or self.has_span(r, c):
                continue
            cv = m.view(r, c)
            if cv.text:
                fm = QFontMetrics(cell_font(cv.style, self.font_base))
                best = max(best, fm.horizontalAdvance(cv.text) + 10)
        return min(best, 600) if best else 0

    def _grow_rows(self, v):
        sb = self.verticalScrollBar()
        if v >= sb.maximum() - 50:
            self.model().ensure_size(self.model().rows + 300, 0)

    def _grow_cols(self, v):
        sb = self.horizontalScrollBar()
        if v >= sb.maximum() - 50:
            self.model().ensure_size(0, self.model().cols + 10)

    # ---------------------------------------------------------------- selección
    def is_current(self, r, c):
        cur = self.currentIndex()
        return cur.isValid() and cur.row() == r and cur.column() == c

    def current(self):
        i = self.currentIndex()
        return (i.row(), i.column()) if i.isValid() else (0, 0)

    def selection_rects(self):
        out = []
        for rng in self.selectionModel().selection():
            out.append((rng.top(), rng.left(), rng.bottom(), rng.right()))
        if not out:
            r, c = self.current()
            out = [(r, c, r, c)]
        return out

    def selected_rect(self):
        """Rectángulo que abarca la selección (el de la selección principal)."""
        rects = self.selection_rects()
        r1 = min(x[0] for x in rects)
        c1 = min(x[1] for x in rects)
        r2 = max(x[2] for x in rects)
        c2 = max(x[3] for x in rects)
        # filas o columnas enteras: hasta donde hay datos
        return r1, c1, r2, c2

    def selected_columns(self):
        return sorted({i.column() for i in self.selectionModel().selectedColumns()})

    def selected_rows(self):
        return sorted({i.row() for i in self.selectionModel().selectedRows()})

    def select_rect(self, r1, c1, r2, c2, current=None):
        from PySide6.QtCore import QItemSelection, QItemSelectionModel
        m = self.model()
        m.ensure_size(r2 + 1, c2 + 1)
        sel = QItemSelection(m.index(r1, c1), m.index(r2, c2))
        cr, cc = current or (r1, c1)
        self.selectionModel().setCurrentIndex(m.index(cr, cc), QItemSelectionModel.NoUpdate)
        self.selectionModel().select(sel, QItemSelectionModel.ClearAndSelect)
        self.scrollTo(m.index(cr, cc))

    def go_to(self, r, c):
        self.model().ensure_size(r + 1, c + 1)
        idx = self.model().index(r, c)
        self.setCurrentIndex(idx)
        self.scrollTo(idx)

    def _current_changed(self, cur, prev):
        if cur.isValid():
            self.currentCellChanged.emit(cur.row(), cur.column())
        self.viewport().update()

    # ---------------------------------------------------------------- teclado
    def keyPressEvent(self, e):
        k, mod = e.key(), e.modifiers()
        if self.state() == QAbstractItemView.EditingState:
            return super().keyPressEvent(e)
        if k in (Qt.Key_Return, Qt.Key_Enter):
            self.move_after_edit(-1 if mod & Qt.ShiftModifier else 1, 0, within_selection=True)
            return
        if k in (Qt.Key_Tab, Qt.Key_Backtab):
            self.move_after_edit(0, -1 if (k == Qt.Key_Backtab or mod & Qt.ShiftModifier) else 1,
                                 within_selection=True)
            return
        if k == Qt.Key_Escape:
            if self.copy_rect is not None:
                self.copy_rect = None
                self.viewport().update()
            return
        if k == Qt.Key_F2:
            self.start_edit(None, enter_mode=False)
            return
        if k in (Qt.Key_Up, Qt.Key_Down, Qt.Key_Left, Qt.Key_Right) and mod & Qt.ControlModifier:
            self._jump(k, bool(mod & Qt.ShiftModifier))
            return
        if k == Qt.Key_Home and mod & Qt.ControlModifier:
            if mod & Qt.ShiftModifier:
                r, c = self.current()
                self.select_rect(0, 0, r, c, current=(r, c))
            else:
                self.go_to(0, 0)
            return
        if k == Qt.Key_End and mod & Qt.ControlModifier:
            mr, mc = self.sheet.extent()
            self.go_to(max(0, mr - 1), max(0, mc - 1))
            return
        if k == Qt.Key_Space and mod & Qt.ControlModifier:
            r1, c1, r2, c2 = self.selected_rect()
            self.select_rect(0, c1, self.model().rows - 1, c2, current=self.current())
            return
        if k == Qt.Key_Space and mod & Qt.ShiftModifier:
            r1, c1, r2, c2 = self.selected_rect()
            self.select_rect(r1, 0, r2, self.model().cols - 1, current=self.current())
            return
        text = e.text()
        if text and text.isprintable() and not (mod & (Qt.ControlModifier | Qt.AltModifier)) or \
                (text and text.isprintable() and (mod & Qt.ControlModifier) and (mod & Qt.AltModifier)):
            self.start_edit(text, enter_mode=True)
            return
        if e.matches(QKeySequence.Delete) or k == Qt.Key_Backspace:
            if k == Qt.Key_Backspace:
                self.start_edit("", enter_mode=True)
                return
            for rect in self.selection_rects():
                self.wb.clear(self.sheet, rect, "contents")
            return
        super().keyPressEvent(e)

    def start_edit(self, preset, enter_mode=True):
        idx = self.currentIndex()
        if not idx.isValid():
            return
        # en una combinada se edita la celda de arriba a la izquierda
        m = self.sheet.merge_at(idx.row(), idx.column())
        if m and (idx.row(), idx.column()) != (m[0], m[1]):
            idx = self.model().index(m[0], m[1])
            self.setCurrentIndex(idx)
        self._preset, self._enter_mode = preset, enter_mode
        self.edit(idx)

    def edit_preset(self):
        p = getattr(self, "_preset", None)
        self._preset = None
        return p

    def move_after_edit(self, dr, dc, within_selection=False):
        r, c = self.current()
        m = self.sheet.merge_at(r, c)
        if m:
            if dr > 0:
                r = m[2]
            if dc > 0:
                c = m[3]
        if within_selection:
            r1, c1, r2, c2 = self.selected_rect()
            if (r1, c1) != (r2, c2):
                # moverse dentro de la selección sin perderla
                nr, nc = r + dr, c + dc
                if dc:
                    if nc > c2:
                        nc, nr = c1, r + 1 if r < r2 else r1
                    elif nc < c1:
                        nc, nr = c2, r - 1 if r > r1 else r2
                if dr:
                    if nr > r2:
                        nr, nc = r1, c + 1 if c < c2 else c1
                    elif nr < r1:
                        nr, nc = r2, c - 1 if c > c1 else c2
                from PySide6.QtCore import QItemSelectionModel
                self.selectionModel().setCurrentIndex(self.model().index(nr, nc), QItemSelectionModel.NoUpdate)
                self.viewport().update()
                return
        nr, nc = max(0, r + dr), max(0, c + dc)
        self.go_to(nr, nc)
        self.editing_done()

    def editing_done(self):
        self.ref_marks = []
        self.point_target = None
        self.viewport().update()
        self.setFocus()

    def _jump(self, key, extend):
        """Ctrl + flecha: hasta el borde de los datos (como Excel)."""
        r, c = self.current()
        dr, dc = {Qt.Key_Up: (-1, 0), Qt.Key_Down: (1, 0), Qt.Key_Left: (0, -1), Qt.Key_Right: (0, 1)}[key]
        cells = self.sheet.cells
        mr, mc = self.sheet.extent()

        def filled(x, y):
            cl = cells.get((x, y))
            return cl is not None and (cl.value is not None or cl.formula is not None)
        nr, nc = r + dr, c + dc
        limit_r, limit_c = max(mr, r + 1), max(mc, c + 1)
        if not (0 <= nr and 0 <= nc):
            return
        if filled(r, c) and filled(nr, nc):
            while 0 <= nr + dr < limit_r + 1 and 0 <= nc + dc < limit_c + 1 and filled(nr + dr, nc + dc):
                nr, nc = nr + dr, nc + dc
        else:
            while 0 <= nr < limit_r and 0 <= nc < limit_c and not filled(nr, nc):
                nr, nc = nr + dr, nc + dc
            if not (0 <= nr < limit_r and 0 <= nc < limit_c):
                nr = 0 if dr < 0 else (limit_r - 1 if dr > 0 else r)
                nc = 0 if dc < 0 else (limit_c - 1 if dc > 0 else c)
        nr, nc = max(0, nr), max(0, nc)
        if extend:
            r1, c1, r2, c2 = self.selected_rect()
            ar, ac = self.current()
            self.select_rect(min(ar, nr), min(ac, nc), max(ar, nr), max(ac, nc), current=(ar, ac))
            self.scrollTo(self.model().index(nr, nc))
        else:
            self.go_to(nr, nc)

    # ---------------------------------------------------------------- ratón: relleno y señalar celdas
    def _alive_target(self):
        t = self.point_target
        if t is None:
            return False
        try:
            return t.isVisible()
        except RuntimeError:
            self.point_target = None
            return False

    def _can_point(self):
        return self._alive_target() and self.point_target.can_point()

    def _handle_rect(self):
        r1, c1, r2, c2 = self.selected_rect()
        x = self.columnViewportPosition(c2) + self.columnWidth(c2)
        y = self.rowViewportPosition(r2) + self.rowHeight(r2)
        return QRect(x - 4, y - 4, 8, 8)

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton and self._can_point():
            idx = self.indexAt(e.position().toPoint())
            if idx.isValid():
                self._point_anchor = (idx.row(), idx.column())
                self.point_target.insert_ref(idx.row(), idx.column(), idx.row(), idx.column(), self.sheet.name)
                return
        if e.button() == Qt.LeftButton and self._handle_rect().adjusted(-2, -2, 2, 2).contains(e.position().toPoint()) \
                and self.state() != QAbstractItemView.EditingState:
            self._fill_drag = (self.selected_rect(), None)
            return
        super().mousePressEvent(e)

    def mouseMoveEvent(self, e):
        pos = e.position().toPoint()
        if self._point_anchor is not None and e.buttons() & Qt.LeftButton and self._alive_target():
            idx = self.indexAt(pos)
            if idx.isValid():
                ar, ac = self._point_anchor
                self.point_target.insert_ref(min(ar, idx.row()), min(ac, idx.column()), max(ar, idx.row()),
                                             max(ac, idx.column()), self.sheet.name, replace_last=True)
            return
        if self._fill_drag is not None:
            src = self._fill_drag[0]
            idx = self.indexAt(pos)
            if idx.isValid():
                r1, c1, r2, c2 = src
                r, c = idx.row(), idx.column()
                down, up = r - r2, r1 - r
                right, left = c - c2, c1 - c
                best = max(down, up, right, left)
                if best <= 0:
                    dst = None
                elif best in (down, up) and best >= max(right, left):
                    dst = (r1, c1, r, c2) if down >= up else (r, c1, r2, c2)
                else:
                    dst = (r1, c1, r2, c) if right >= left else (r1, c, r2, c2)
                self._fill_drag = (src, dst)
                self.viewport().update()
            return
        if self._handle_rect().adjusted(-2, -2, 2, 2).contains(pos) and self.state() != QAbstractItemView.EditingState:
            self.viewport().setCursor(Qt.CrossCursor)
        else:
            self.viewport().unsetCursor()
        super().mouseMoveEvent(e)

    def mouseReleaseEvent(self, e):
        if self._point_anchor is not None:
            self._point_anchor = None
            if self._alive_target():
                self.point_target.refocus()
            return
        if self._fill_drag is not None:
            src, dst = self._fill_drag
            self._fill_drag = None
            self.viewport().update()
            if dst:
                self.fillRequested.emit(src, dst)
                self.select_rect(*dst, current=(src[0], src[1]))
            return
        super().mouseReleaseEvent(e)

    def mouseDoubleClickEvent(self, e):
        if self._handle_rect().adjusted(-2, -2, 2, 2).contains(e.position().toPoint()):
            # doble clic en el controlador: rellenar hacia abajo hasta donde haya datos al lado
            r1, c1, r2, c2 = self.selected_rect()
            cells = self.sheet.cells
            side = c1 - 1 if c1 > 0 and (r2 + 1, c1 - 1) in cells else c2 + 1
            end = r2
            while (end + 1, side) in cells:
                end += 1
            if end > r2:
                self.fillRequested.emit((r1, c1, r2, c2), (r1, c1, end, c2))
            return
        self._preset, self._enter_mode = None, False
        super().mouseDoubleClickEvent(e)

    def contextMenuEvent(self, e):
        idx = self.indexAt(e.pos())
        if idx.isValid():
            inside = any(r1 <= idx.row() <= r2 and c1 <= idx.column() <= c2 for r1, c1, r2, c2 in self.selection_rects())
            if not inside:
                self.setCurrentIndex(idx)
        self.contextRequested.emit(e.globalPos())

    # ---------------------------------------------------------------- pintar encima: selección, copia, referencias
    def rect_px(self, r1, c1, r2, c2):
        x1 = self.columnViewportPosition(c1)
        y1 = self.rowViewportPosition(r1)
        x2 = self.columnViewportPosition(c2) + self.columnWidth(c2)
        y2 = self.rowViewportPosition(r2) + self.rowHeight(r2)
        return QRect(x1, y1, x2 - x1, y2 - y1)

    def paintEvent(self, e):
        super().paintEvent(e)
        p = QPainter(self.viewport())
        # celda actual y selección
        r1, c1, r2, c2 = self.selected_rect()
        sel = self.rect_px(r1, c1, r2, c2)
        p.setPen(QPen(SEL_BORDER, 2))
        p.setBrush(Qt.NoBrush)
        p.drawRect(sel.adjusted(0, 0, -1, -1))
        if self.state() != QAbstractItemView.EditingState:
            p.fillRect(self._handle_rect().adjusted(1, 1, -1, -1), SEL_BORDER)
            p.fillRect(QRect(self._handle_rect().x(), self._handle_rect().y(), 1, 1), Qt.white)
        if self._fill_drag and self._fill_drag[1]:
            pen = QPen(QColor("#555"), 1, Qt.DashLine)
            p.setPen(pen)
            p.drawRect(self.rect_px(*self._fill_drag[1]).adjusted(0, 0, -1, -1))
        if self.copy_rect is not None and self.copy_rect[0] is self.sheet:
            pen = QPen(SEL_BORDER, 2, Qt.DashLine)
            p.setPen(pen)
            p.drawRect(self.rect_px(*self.copy_rect[1]).adjusted(1, 1, -2, -2))
        for k, (sheet_name, rect) in enumerate(self.ref_marks):
            if sheet_name.lower() != self.sheet.name.lower():
                continue
            col = QColor(REF_COLORS[k % len(REF_COLORS)])
            p.setPen(QPen(col, 2))
            fill = QColor(col)
            fill.setAlpha(24)
            p.setBrush(QBrush(fill))
            p.drawRect(self.rect_px(*rect).adjusted(1, 1, -2, -2))
        p.end()

    def sizeHint(self):
        return QSize(900, 600)
