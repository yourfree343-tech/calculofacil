"""La cuadrícula: modelo de Qt sobre una hoja, vista con aspecto de Excel y editor de celdas.

- El texto largo «se sale» a las celdas vacías de al lado (cada celda pinta su trozo, así no se borra al
  repintar solo una).
- La selección se marca con un velo y un borde; abajo a la derecha está el controlador de relleno.
- Al escribir una fórmula, un clic en otra celda (o arrastrar) mete su referencia.
"""
from PySide6.QtCore import (QAbstractTableModel, QEvent, QModelIndex, QPoint, QPointF, QRect, QSize, Qt, QTimer,
                            Signal)
from PySide6.QtGui import (QBrush, QColor, QContextMenuEvent, QFont, QFontMetrics, QKeySequence, QMouseEvent,
                           QPainter, QPen, QPolygon)
from PySide6.QtWidgets import (QAbstractItemView, QHeaderView, QLineEdit, QStyle, QStyledItemDelegate,
                               QTableView)

from . import extras as X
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
    __slots__ = ("text", "color", "style", "value", "is_num", "cf")

    def __init__(self, text, color, style, value, cf=None):
        self.text, self.color, self.style, self.value = text, color, style, value
        self.is_num = isinstance(value, float) and not isinstance(value, bool)
        self.cf = cf          # formato condicional que se cumple: fill, color, bar


class SheetModel(QAbstractTableModel):
    error = Signal(str)
    layoutRefresh = Signal()

    def __init__(self, wb, sheet):
        super().__init__()
        self.wb, self.sheet = wb, sheet
        self.cache = {}
        self.cond_cache = X.CondCache()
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
            note = self.sheet.notes.get((r, c))
            v = self.view(r, c).value
            err = _ERROR_HELP.get(v.code) if isinstance(v, Err) else None
            return "\n\n".join(x for x in (note, err) if x) or None
        return None

    def setData(self, index, value, role=Qt.EditRole):
        if role != Qt.EditRole or not index.isValid():
            return False
        ok, items = X.list_accepts(self.wb, self.sheet, index.row(), index.column(), value or "")
        if not ok:
            self.failed = (index.row(), index.column(), value)
            shown = ", ".join(items[:12]) + ("…" if len(items) > 12 else "")
            self.error.emit(f"Esta celda tiene una lista desplegable y «{value}» no está en ella.\n\n"
                            f"Valores permitidos: {shown}")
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
                cf = X.cond_eval(self.wb, self.sheet, r, c, val, self.cond_cache) if self.sheet.cond else None
                v = CellView(text, color, cell.style, val, cf)
            self.cache[key] = v
        return v

    def _changed(self, sheet, rect):
        if sheet is not None and sheet is not self.sheet:
            # las fórmulas de esta hoja pueden depender de la otra
            self.cache.clear()
            self.cond_cache.clear()
            self.dataChanged.emit(self.index(0, 0), self.index(self.rows - 1, self.cols - 1))
            return
        self.cache.clear()
        self.cond_cache.clear()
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
def cell_font(style, base=None, zoom=1.0):
    f = QFont(base) if base else QFont(*BASE_FONT)
    if style is None:
        return f
    if style.font:
        f.setFamily(style.font)
    if style.size:
        f.setPointSizeF(max(1.0, style.size * zoom))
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
        cf = cv.cf
        if cf and cf.get("fill"):
            p.fillRect(rect, QColor(cf["fill"]))
        elif st is not None and st.fill:
            p.fillRect(rect, QColor(st.fill))
        if cf and cf.get("bar"):
            frac, col = cf["bar"]
            bar = QRect(rect.x() + 2, rect.y() + 3, int((rect.width() - 4) * frac), rect.height() - 6)
            c1 = QColor(col)
            c1.setAlpha(150)
            p.fillRect(bar, c1)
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
        sheet = model.sheet
        # nota: triángulo rojo arriba a la derecha
        if sheet.notes and (r, c) in sheet.notes:
            p.setPen(Qt.NoPen)
            p.setBrush(QColor("#d32f2f"))
            tr = rect.topRight()
            p.drawPolygon(QPolygon([QPoint(tr.x() - 6, tr.y() + 1), QPoint(tr.x(), tr.y() + 1),
                                    QPoint(tr.x(), tr.y() + 7)]))
        # botón del filtro en la fila de títulos
        f = sheet.filter
        if f and r == f["rect"][0] and f["rect"][1] <= c <= f["rect"][3]:
            _drop_button(p, view.button_rect(rect), active=c in f["crit"])
        # flecha de la lista desplegable en la celda actual
        if sheet.lists and view.is_current(r, c) and X.list_at(sheet, r, c) is not None:
            _drop_button(p, view.button_rect(rect), active=False)
        # selección
        if opt.state & QStyle.State_Selected and not view.is_current(r, c):
            p.fillRect(rect, SEL_FILL)
        p.restore()

    def _draw_text(self, p, cv, rect, clip, extended=None):
        st = cv.style
        font = cell_font(st, self.view.font_base, self.view.zoom)
        p.setFont(font)
        color = (cv.cf or {}).get("color") or cv.color or (st.color if st is not None else None) or "#000000"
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
        fm = QFontMetrics(cell_font(st, self.view.font_base, self.view.zoom))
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
        ov = self.view.overlay_for(index.row(), index.column())
        if ov is not None:            # celda inmovilizada: el editor va encima de la parte fija
            parent = ov.viewport()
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
        editor.setFont(cell_font(st, self.view.font_base, self.view.zoom))
        QTimer.singleShot(0, lambda: _cursor_end(editor))

    def setModelData(self, editor, model, index):
        model.setData(index, editor.text(), Qt.EditRole)

    def updateEditorGeometry(self, editor, opt, index):
        r = self.view.span_rect(index.row(), index.column())
        if editor.parentWidget() is not self.view.viewport():
            r = r.translated(editor.parentWidget().mapFrom(self.view.viewport(), QPoint(0, 0)))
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


def _drop_button(p, r, active):
    p.save()
    p.setPen(QPen(QColor("#9aa0a6"), 1))
    p.setBrush(QColor("#e8f3ec") if active else QColor("#f6f7f8"))
    p.drawRect(r.adjusted(0, 0, -1, -1))
    p.setPen(Qt.NoPen)
    p.setBrush(QColor("#217346") if active else QColor("#444"))
    cx, cy = r.center().x(), r.center().y()
    p.drawPolygon(QPolygon([QPoint(cx - 3, cy - 1), QPoint(cx + 4, cy - 1), QPoint(cx, cy + 3)]))
    p.restore()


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
    filterRequested = Signal(int, QPoint)        # columna, posición del menú
    listRequested = Signal(int, int, QPoint)     # fila, columna, posición del menú
    chartEditRequested = Signal(int)             # índice del gráfico en la hoja
    zoomChanged = Signal(int)
    is_part = False                              # True en las partes inmovilizadas (FrozenPart)

    def __init__(self, model):
        super().__init__()
        self.setObjectName("grid")
        self.font_base = QFont(*BASE_FONT)
        self.zoom = 1.0
        self.overlays = {}         # partes inmovilizadas: «top», «left», «corner»
        self._frozen = None        # (filas, columnas) inmovilizadas
        self.chart_widgets = []
        self._charts_src = None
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
            z = max(0.25, min(4.0, (getattr(s, "zoom", 100) or 100) / 100))
            if z != self.zoom or hh.defaultSectionSize() != round(DEFAULT_COL_W * z):
                self.zoom = z
                self.font_base = QFont(BASE_FONT[0])
                self.font_base.setPointSizeF(BASE_FONT[1] * z)
                hh.setDefaultSectionSize(round(DEFAULT_COL_W * z))
                vh.setDefaultSectionSize(round(DEFAULT_ROW_H * z))
                self._custom_cols |= set(range(min(self.model().cols, 400)))   # que se repongan todas
                self._custom_rows |= set(range(min(self.model().rows, 2000)))
            for c in self._custom_cols - set(s.col_widths):
                if c < self.model().cols:
                    hh.resizeSection(c, round(DEFAULT_COL_W * z))
            for r in self._custom_rows - set(s.row_heights):
                if r < self.model().rows:
                    vh.resizeSection(r, round(DEFAULT_ROW_H * z))
            self.model().ensure_size(max(s.row_heights, default=0) + 1, max(s.col_widths, default=0) + 1)
            for c, w in s.col_widths.items():
                if hh.sectionSize(c) != round(w * z):
                    hh.resizeSection(c, round(w * z))
            for r, h in s.row_heights.items():
                if vh.sectionSize(r) != round(h * z):
                    vh.resizeSection(r, round(h * z))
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
        if not self.is_part:
            self._update_frozen()
            self.place_charts()
        self.viewport().update()

    def has_span(self, r, c):
        return self.rowSpan(r, c) > 1 or self.columnSpan(r, c) > 1

    # ---------------------------------------------------------------- posiciones (con paneles inmovilizados)
    def colx(self, c):
        if self._frozen and c < self._frozen[1]:
            return self.horizontalHeader().sectionPosition(c)
        return self.columnViewportPosition(c)

    def rowy(self, r):
        if self._frozen and r < self._frozen[0]:
            return self.verticalHeader().sectionPosition(r)
        return self.rowViewportPosition(r)

    def frozen_size(self):
        """(ancho, alto) en píxeles de la parte inmovilizada."""
        if not self._frozen:
            return 0, 0
        fr, fc = self._frozen
        hh, vh = self.horizontalHeader(), self.verticalHeader()
        fx = hh.sectionPosition(fc) if 0 < fc < hh.count() else 0
        fy = vh.sectionPosition(fr) if 0 < fr < vh.count() else 0
        return fx, fy

    def overlay_for(self, r, c):
        if not self._frozen or self.is_part:
            return None
        fr, fc = self._frozen
        key = ("corner" if c < fc else "top") if r < fr else ("left" if c < fc else None)
        return self.overlays.get(key) if key else None

    @staticmethod
    def _section_at(h, x, n):
        for i in range(min(n, h.count())):
            if h.isSectionHidden(i):
                continue
            pos = h.sectionPosition(i)
            if pos <= x < pos + h.sectionSize(i):
                return i
        return -1

    def indexAt(self, pos):
        if self._frozen and not self.is_part:
            fr, fc = self._frozen
            fx, fy = self.frozen_size()
            if pos.x() < fx or pos.y() < fy:
                hh, vh = self.horizontalHeader(), self.verticalHeader()
                c = self._section_at(hh, pos.x(), fc) if pos.x() < fx else hh.logicalIndexAt(pos.x())
                r = self._section_at(vh, pos.y(), fr) if pos.y() < fy else vh.logicalIndexAt(pos.y())
                if r < 0 or c < 0:
                    return QModelIndex()
                return self.model().index(r, c)
        return super().indexAt(pos)

    def visualRect(self, index):
        if self._frozen and not self.is_part and index.isValid() and \
                (index.row() < self._frozen[0] or index.column() < self._frozen[1]):
            r, c = index.row(), index.column()
            return QRect(self.colx(c), self.rowy(r), self.columnWidth(c), self.rowHeight(r))
        return super().visualRect(index)

    def scrollTo(self, index, hint=QAbstractItemView.EnsureVisible):
        if not (self._frozen and not self.is_part and index.isValid()):
            return super().scrollTo(index, hint)
        fr, fc = self._frozen
        r, c = index.row(), index.column()
        hs, vs = self.horizontalScrollBar(), self.verticalScrollBar()
        if r < fr and c < fc:
            return
        keep_h, keep_v = hs.value(), vs.value()
        super().scrollTo(index, hint)
        if r < fr:
            vs.setValue(keep_v)
        if c < fc:
            hs.setValue(keep_h)
        fx, fy = self.frozen_size()
        if r >= fr:
            y = self.rowViewportPosition(r)
            if y < fy:
                vs.setValue(vs.value() - (fy - y))
        if c >= fc:
            x = self.columnViewportPosition(c)
            if x < fx:
                hs.setValue(hs.value() - (fx - x))

    def _update_frozen(self):
        fz = self.sheet.freeze
        fz = (int(fz[0]), int(fz[1])) if fz and (fz[0] or fz[1]) else None
        self._frozen = fz
        want = set()
        if fz:
            want = {"top", "left", "corner"} if fz[0] and fz[1] else ({"top"} if fz[0] else {"left"})
        for k in list(self.overlays):
            if k not in want:
                ov = self.overlays.pop(k)
                ov.hide()
                ov.deleteLater()
        for k in want:
            if k not in self.overlays:
                ov = FrozenPart(self, k)
                self.overlays[k] = ov
                if k == "top":
                    self.horizontalScrollBar().valueChanged.connect(ov.horizontalScrollBar().setValue)
                elif k == "left":
                    self.verticalScrollBar().valueChanged.connect(ov.verticalScrollBar().setValue)
                ov.show()
            else:
                self.overlays[k].apply_layout()
        self._place_overlays()

    def _place_overlays(self):
        if not self.overlays:
            return
        hh, vh = self.horizontalHeader(), self.verticalHeader()
        vp = self.viewport().geometry()
        vw = vh.width() if vh.isVisible() else 0
        hhh = hh.height() if hh.isVisible() else 0
        fx, fy = self.frozen_size()
        fx, fy = min(fx, vp.width()), min(fy, vp.height())
        for k, ov in self.overlays.items():
            ov.verticalHeader().setFixedWidth(vh.width())
            ov.horizontalHeader().setFixedHeight(hh.height())
            if k == "top":
                g = QRect(vp.x() - vw, vp.y(), vp.width() + vw, fy)
            elif k == "left":
                g = QRect(vp.x(), vp.y() - hhh, fx, vp.height() + hhh)
            else:
                g = QRect(vp.x() - vw, vp.y() - hhh, fx + vw, fy + hhh)
            if ov.geometry() != g:
                ov.setGeometry(g)
            ov.raise_()
            ov.horizontalScrollBar().setValue(self.horizontalScrollBar().value() if k == "top" else 0)
            ov.verticalScrollBar().setValue(self.verticalScrollBar().value() if k == "left" else 0)

    def updateGeometries(self):
        super().updateGeometries()
        if not self.is_part:
            self._place_overlays()

    def resizeEvent(self, e):
        super().resizeEvent(e)
        if not self.is_part:
            self._place_overlays()

    def scrollContentsBy(self, dx, dy):
        super().scrollContentsBy(dx, dy)
        if not self.is_part:
            for w in self.chart_widgets:
                w.place()

    def set_zoom(self, pct):
        pct = int(max(25, min(400, pct)))
        if pct == self.sheet.zoom:
            return
        self.sheet.zoom = pct
        self.apply_layout()
        for ov in self.overlays.values():
            ov.apply_layout()
        self.zoomChanged.emit(pct)

    def button_rect(self, rect):
        size = max(10, min(16, rect.height() - 2))
        return QRect(rect.right() - size, rect.y() + (rect.height() - size) // 2, size, size)

    # ---------------------------------------------------------------- gráficos
    def place_charts(self):
        if self.is_part:
            return
        charts = self.sheet.charts
        if charts is not self._charts_src or len(self.chart_widgets) != len(charts):
            from .charts import ChartWidget
            for w in self.chart_widgets:
                w.hide()
                w.deleteLater()
            self.chart_widgets = [ChartWidget(self, i) for i in range(len(charts))]
            self._charts_src = charts
            for w in self.chart_widgets:
                w.show()
        for w in self.chart_widgets:
            w.place()

    def book_changed(self, *_a):
        self.place_charts()
        self.charts_dirty()

    def charts_dirty(self):
        for w in self.chart_widgets:
            w.refresh()

    def span_rect(self, r, c):
        rs, cs = self.rowSpan(r, c), self.columnSpan(r, c)
        x = self.colx(c)
        y = self.rowy(r)
        w = sum(self.columnWidth(k) for k in range(c, c + cs))
        h = sum(self.rowHeight(k) for k in range(r, r + rs))
        return QRect(x, y, w, h)

    def _resized(self, axis, i, n):
        if self._applying:
            return
        self.extent_cache.clear()
        self._pending_sizes[axis][i] = max(1, round(n / self.zoom))
        self._size_timer.start()
        for ov in self.overlays.values():          # que las partes inmovilizadas sigan igual
            ov._applying = True
            (ov.horizontalHeader() if axis == 1 else ov.verticalHeader()).resizeSection(i, n)
            ov._applying = False
        if not self.is_part:
            self._place_overlays()
            for w in self.chart_widgets:
                w.place()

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
                self.wb.set_sizes(self.sheet, 1, [col], round(w / self.zoom))

    def best_width(self, c):
        m = self.model()
        best = 0
        for (r, cc) in self.sheet.cells:
            if cc != c or self.has_span(r, c):
                continue
            cv = m.view(r, c)
            if cv.text:
                fm = QFontMetrics(cell_font(cv.style, self.font_base, self.zoom))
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
        if k == Qt.Key_Down and mod & Qt.AltModifier:
            r, c = self.current()
            f = self.sheet.filter
            br = self.button_rect(self.span_rect(r, c))
            gp = self.viewport().mapToGlobal(br.bottomLeft())
            if X.list_at(self.sheet, r, c) is not None:
                self.listRequested.emit(r, c, gp)
                return
            if f and r == f["rect"][0] and f["rect"][1] <= c <= f["rect"][3]:
                self.filterRequested.emit(c, gp)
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
        x = self.colx(c2) + self.columnWidth(c2)
        y = self.rowy(r2) + self.rowHeight(r2)
        return QRect(x - 4, y - 4, 8, 8)

    def mousePressEvent(self, e):
        if e.button() == Qt.LeftButton and not self._can_point() and self.state() != QAbstractItemView.EditingState:
            pos = e.position().toPoint()
            idx = self.indexAt(pos)
            if idx.isValid():
                r, c = idx.row(), idx.column()
                br = self.button_rect(self.span_rect(r, c))
                if br.contains(pos):
                    f = self.sheet.filter
                    gp = self.viewport().mapToGlobal(br.bottomLeft())
                    if f and r == f["rect"][0] and f["rect"][1] <= c <= f["rect"][3]:
                        self.filterRequested.emit(c, gp)
                        return
                    if self.is_current(r, c) and X.list_at(self.sheet, r, c) is not None:
                        self.listRequested.emit(r, c, gp)
                        return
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
        x1 = self.colx(c1)
        y1 = self.rowy(r1)
        x2 = self.colx(c2) + self.columnWidth(c2)
        y2 = self.rowy(r2) + self.rowHeight(r2)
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

    def wheelEvent(self, e):
        if e.modifiers() & Qt.ControlModifier and not self.is_part:
            step = 10 if e.angleDelta().y() > 0 else -10
            self.set_zoom(self.sheet.zoom + step)
            return
        super().wheelEvent(e)

    def sizeHint(self):
        return QSize(900, 600)


class FrozenPart(GridView):
    """Parte inmovilizada (filas de arriba, columnas de la izquierda o la esquina): otra vista del mismo modelo,
    encima de la principal, que no se desplaza en su dirección. El ratón y el teclado los maneja la principal."""
    is_part = True

    def __init__(self, main, part):
        super().__init__(main.model())
        self.main, self.part = main, part
        self.setParent(main)
        self.setSelectionModel(main.selectionModel())
        main.selectionModel().selectionChanged.connect(lambda *_: self.viewport().update())
        main.selectionModel().currentChanged.connect(lambda *_: self.viewport().update())
        self.setFocusPolicy(Qt.NoFocus)
        self.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.setFrameShape(self.Shape.NoFrame)
        if part == "top":
            self.horizontalHeader().hide()
        elif part == "left":
            self.verticalHeader().hide()
        self.headerContext.connect(main.headerContext)
        self.apply_layout()

    def scrollTo(self, index, hint=QAbstractItemView.EnsureVisible):
        """La parte inmovilizada no se desplaza sola (la vista principal decide qué se ve)."""

    def scrollContentsBy(self, dx, dy):
        # solo se mueve en la dirección que sigue a la principal; en la otra se queda al principio
        if self.part != "top":
            dx = 0
        if self.part != "left":
            dy = 0
        hs, vs = self.horizontalScrollBar(), self.verticalScrollBar()
        if self.part != "top" and hs.value() != 0:
            hs.setValue(0)
        if self.part != "left" and vs.value() != 0:
            vs.setValue(0)
        if dx or dy:
            super().scrollContentsBy(dx, dy)
        else:
            self.viewport().update()

    def _fwd(self, e):
        pos = self.main.viewport().mapFrom(self.viewport(), e.position().toPoint())
        return QMouseEvent(e.type(), QPointF(pos), e.globalPosition(), e.button(), e.buttons(), e.modifiers())

    def mousePressEvent(self, e):
        self.main.setFocus()
        self.main.mousePressEvent(self._fwd(e))

    def mouseMoveEvent(self, e):
        self.main.mouseMoveEvent(self._fwd(e))

    def mouseReleaseEvent(self, e):
        self.main.mouseReleaseEvent(self._fwd(e))

    def mouseDoubleClickEvent(self, e):
        self.main.mouseDoubleClickEvent(self._fwd(e))

    def wheelEvent(self, e):
        self.main.wheelEvent(e)

    def contextMenuEvent(self, e):
        pos = self.main.viewport().mapFrom(self.viewport(), e.pos())
        self.main.contextMenuEvent(QContextMenuEvent(e.reason(), pos, e.globalPos()))

    def paintEvent(self, e):
        m = self.main
        self.ref_marks, self.copy_rect, self._fill_drag = m.ref_marks, m.copy_rect, m._fill_drag
        super().paintEvent(e)
        p = QPainter(self.viewport())
        p.setPen(QPen(QColor("#9aa0a6"), 1))
        vp = self.viewport().rect()
        if self.part in ("top", "corner"):
            p.drawLine(vp.left(), vp.bottom(), vp.right(), vp.bottom())
        if self.part in ("left", "corner"):
            p.drawLine(vp.right(), vp.top(), vp.right(), vp.bottom())
        p.end()
