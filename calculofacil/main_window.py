"""Ventana principal de CálculoFácil: libros en pestañas, barra de fórmulas, formato, hojas, portapapeles,
guardado, recuperación, impresión y actualizaciones."""
import csv
import datetime
import io
import json
import os
import uuid
from dataclasses import replace

from PySide6.QtCore import QSettings, QSize, Qt, QTimer, Signal
from PySide6.QtGui import QAction, QActionGroup, QColor, QIcon, QKeySequence, QPainter, QPixmap
from PySide6.QtWidgets import (QApplication, QColorDialog, QComboBox, QFileDialog, QFontComboBox, QFrame,
                               QHBoxLayout, QInputDialog, QLabel, QLineEdit, QMainWindow, QMenu, QMessageBox,
                               QProgressDialog, QPushButton, QSizePolicy, QSlider, QStackedWidget, QTabBar, QTabWidget,
                               QToolBar, QToolButton, QVBoxLayout, QWidget)

from . import APP_NAME, SETTINGS, __publisher__, __version__, fileio, icons, theme, xlsxio
from . import extras as X
from . import formula as F
from .datatools import DataToolsMixin
from .dialogs import (FindDialog, FunctionDialog, NumberFormatDialog, PrintOptionsDialog, SizeDialog, SortDialog,
                      headers_for)
from .grid import GridView, PointMixin, SheetModel
from .icon import make_icon, make_pixmap
from .numfmt import (FMT_DATE, FMT_EURO, FMT_GENERAL, FMT_NUMBER, FMT_PERCENT, FMT_TEXT, FMT_TIME, general,
                     is_date_format)

APP = APP_NAME
MAX_RECENT = 10
SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72]
TEXT_COLORS = ["#000000", "#404040", "#7f7f7f", "#c00000", "#ff0000", "#ffc000", "#00b050", "#0070c0", "#002060",
               "#7030a0", "#ffffff"]
FILL_COLORS = ["#ffff00", "#fff2cc", "#fce4d6", "#e2efda", "#ddebf7", "#ededed", "#d9d9d9", "#c6efce", "#ffc7ce",
               "#ffeb9c", "#9bc2e6", "#a9d08e"]
NUM_FORMATS = [("General", FMT_GENERAL), ("Número", FMT_NUMBER), ("Moneda (€)", FMT_EURO),
               ("Porcentaje", FMT_PERCENT), ("Fecha corta", FMT_DATE),
               ("Fecha larga", 'dddd, d "de" mmmm "de" yyyy'), ("Hora", FMT_TIME), ("Texto", FMT_TEXT)]
BAD_SHEET_CHARS = set('[]:*?/\\')


def recovery_dir():
    base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
    return os.path.join(base, "CalculoFacil", "recuperacion")


def _spacer():
    w = QWidget()
    w.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Preferred)
    return w


# ================================================================ barra de fórmulas
class FormulaBar(PointMixin, QLineEdit):
    committed = Signal()
    cancelled = Signal()
    started = Signal()

    def __init__(self):
        super().__init__()
        self.setObjectName("formulabar")
        self.setPlaceholderText("Escribe un valor o una fórmula (empieza por =)")
        self.editing = False
        self.edit_sheet = None
        self.edit_cell = None
        self.init_point()
        self.textEdited.connect(self._edited)

    def _edited(self, _t):
        if not self.editing:
            self.editing = True
            self.started.emit()

    def own_sheet(self):
        return self.edit_sheet.name if self.edit_sheet is not None else None

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key_Return, Qt.Key_Enter):
            if e.modifiers() & Qt.AltModifier:
                self.insert("\n")
                return
            self.committed.emit()
            return
        if e.key() == Qt.Key_Escape:
            self.cancelled.emit()
            return
        super().keyPressEvent(e)

    def event(self, e):
        if e.type() == e.Type.KeyPress and e.key() in (Qt.Key_Tab, Qt.Key_Backtab) and self.editing:
            self.committed.emit()
            return True
        return super().event(e)


# ================================================================ un libro (una pestaña)
class BookView(QWidget):
    sheetChanged = Signal()

    def __init__(self, wb, path, name, pal):
        super().__init__()
        self.wb, self.path, self.name = wb, path, name
        self.rid = uuid.uuid4().hex
        self.grids = {}          # Sheet → GridView
        self._rebuilding = False
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.info = QFrame()
        self.info.setObjectName("infobar")
        il = QHBoxLayout(self.info)
        il.setContentsMargins(14, 8, 8, 8)
        self.info_text = QLabel()
        self.info_text.setWordWrap(True)
        il.addWidget(self.info_text, 1)
        close = QToolButton()
        close.setText("✕")
        close.setAutoRaise(True)
        close.clicked.connect(self.info.hide)
        il.addWidget(close)
        self.info.hide()
        lay.addWidget(self.info)
        self.stack = QStackedWidget()
        lay.addWidget(self.stack, 1)
        bottom = QHBoxLayout()
        bottom.setContentsMargins(4, 0, 4, 0)
        bottom.setSpacing(2)
        self.add_btn = QToolButton()
        self.add_btn.setAutoRaise(True)
        self.add_btn.setToolTip("Nueva hoja (Mayús+F11)")
        self.add_btn.setIcon(icons.icon("plus", pal, 18))
        self.tabbar = QTabBar()
        self.tabbar.setObjectName("sheettabs")
        self.tabbar.setShape(QTabBar.RoundedSouth)
        self.tabbar.setMovable(True)
        self.tabbar.setExpanding(False)
        self.tabbar.setDrawBase(False)
        self.tabbar.setUsesScrollButtons(True)
        self.tabbar.setContextMenuPolicy(Qt.CustomContextMenu)
        bottom.addWidget(self.tabbar, 1)
        bottom.insertWidget(0, self.add_btn)
        lay.addLayout(bottom)
        self.add_btn.clicked.connect(lambda: self.wb.add_sheet(index=self.wb.active + 1))
        self.tabbar.currentChanged.connect(self._tab_changed)
        self.tabbar.tabMoved.connect(self._tab_moved)
        wb.structure.connect(lambda: QTimer.singleShot(0, self.rebuild))
        self.rebuild()

    @property
    def sheet(self):
        return self.wb.sheets[self.wb.active]

    @property
    def grid(self):
        return self.grid_for(self.sheet)

    def grid_for(self, sheet):
        g = self.grids.get(sheet)
        if g is None:
            g = GridView(SheetModel(self.wb, sheet))
            self.grids[sheet] = g
            self.stack.addWidget(g)
            win = self.window()
            if hasattr(win, "wire_grid"):
                win.wire_grid(self, g)
        return g

    def rebuild(self):
        before = self.stack.currentWidget()
        self._rebuilding = True
        try:
            while self.tabbar.count() > len(self.wb.sheets):
                self.tabbar.removeTab(self.tabbar.count() - 1)
            for i, s in enumerate(self.wb.sheets):
                if i >= self.tabbar.count():
                    self.tabbar.addTab(s.name)
                else:
                    self.tabbar.setTabText(i, s.name)
                self.tabbar.setTabTextColor(i, QColor(s.tab_color) if s.tab_color else QColor())
                self.grid_for(s)
            for s in list(self.grids):
                if s not in self.wb.sheets:
                    g = self.grids.pop(s)
                    self.stack.removeWidget(g)
                    g.deleteLater()
            self.tabbar.setCurrentIndex(self.wb.active)
            self.stack.setCurrentWidget(self.grid)
        finally:
            self._rebuilding = False
        if self.stack.currentWidget() is not before:
            self.sheetChanged.emit()

    def _tab_changed(self, i):
        if self._rebuilding or i < 0:
            return
        self.wb.active = i
        self.stack.setCurrentWidget(self.grid)
        self.sheetChanged.emit()

    def _tab_moved(self, frm, to):
        if self._rebuilding:
            return
        self.wb.move_sheet(frm, to)

    def show_info(self, text, pal):
        self.info_text.setText(text)
        self.info.setStyleSheet(f"QFrame#infobar {{ background: {pal['accent_soft']}; "
                                f"border-bottom: 1px solid {pal['border']}; }}")
        self.info.show()


# ================================================================ ventana
class MainWindow(DataToolsMixin, QMainWindow):
    def __init__(self):
        super().__init__()
        ini = os.environ.get("CALCULOFACIL_INI")     # las pruebas usan un archivo aparte
        self.settings = QSettings(ini, QSettings.IniFormat) if ini else QSettings(*SETTINGS)
        self._iconed = []
        self.theme_mode = self.settings.value("theme", "system")
        self.pal = theme.palette_for(self.theme_mode)
        self.setWindowIcon(make_icon())
        self.resize(1360, 880)
        self.setAcceptDrops(True)
        self.text_color = QColor(self.settings.value("color/text", "#c00000"))
        self.fill_color = QColor(self.settings.value("color/fill", "#ffff00"))
        self.clip = None
        self.find_dlg = None
        self._syncing = False

        self.stack = QStackedWidget()
        self.welcome_host = QWidget()
        self.welcome_host.setObjectName("welcome")
        QVBoxLayout(self.welcome_host).setContentsMargins(0, 0, 0, 0)
        self.book_host = QWidget()
        bl = QVBoxLayout(self.book_host)
        bl.setContentsMargins(0, 0, 0, 0)
        bl.setSpacing(0)
        self.tabs = QTabWidget()
        self.tabs.setTabsClosable(True)
        self.tabs.setMovable(True)
        self.tabs.setDocumentMode(True)
        self.tabs.tabCloseRequested.connect(self.close_tab)
        self.tabs.currentChanged.connect(self._tab_changed)
        self.stack.addWidget(self.welcome_host)
        self.stack.addWidget(self.tabs)
        self.setCentralWidget(self.stack)

        self.book_actions = []
        self._build_actions()
        self.status_stats = QLabel("")
        self.statusBar().addPermanentWidget(self.status_stats)
        self.zoom_slider = QSlider(Qt.Horizontal)
        self.zoom_slider.setRange(25, 400)
        self.zoom_slider.setValue(100)
        self.zoom_slider.setFixedWidth(120)
        self.zoom_slider.setToolTip("Zoom (también Ctrl + rueda del ratón)")
        self.zoom_slider.valueChanged.connect(self.set_zoom)
        self.zoom_label = QPushButton("100 %")
        self.zoom_label.setFlat(True)
        self.zoom_label.setFixedWidth(56)
        self.zoom_label.setToolTip("Elegir el zoom")
        self.zoom_label.clicked.connect(self._zoom_menu)
        self.statusBar().addPermanentWidget(self.zoom_slider)
        self.statusBar().addPermanentWidget(self.zoom_label)
        self.statusBar().setSizeGripEnabled(False)
        self._stats_timer = QTimer(self, singleShot=True, interval=120, timeout=self._update_stats)
        self.apply_theme(self.theme_mode)
        self._update_ui()
        state = self.settings.value("window/state")
        if state is not None:
            self.restoreState(state)
        self._autosave = QTimer(self, interval=60000, timeout=self.autosave)
        self._autosave.start()
        QTimer.singleShot(400, self.offer_recovery)
        if self.settings.value("update/auto", True) in (True, "true"):
            QTimer.singleShot(3000, lambda: self.check_updates(manual=False))

    # ================================================================ libro, hoja y cuadrícula actuales
    @property
    def view(self):
        w = self.tabs.currentWidget()
        return w if isinstance(w, BookView) else None

    @property
    def wb(self):
        v = self.view
        return v.wb if v else None

    @property
    def grid(self):
        v = self.view
        return v.grid if v else None

    @property
    def sheet(self):
        v = self.view
        return v.sheet if v else None

    def views(self):
        return [self.tabs.widget(i) for i in range(self.tabs.count())]

    def _is_current(self, g):
        return self.grid is g

    # ================================================================ tema e iconos
    def _ic(self, obj, name, size=20):
        obj.setIcon(icons.icon(name, self.pal, size))
        self._iconed.append((obj, name, size))
        return obj

    def apply_theme(self, mode):
        self.theme_mode = mode
        self.settings.setValue("theme", mode)
        self.pal = theme.apply(QApplication.instance(), mode)
        alive = []
        for obj, name, size in self._iconed:
            try:
                obj.setIcon(icons.icon(name, self.pal, size))
                alive.append((obj, name, size))
            except RuntimeError:
                pass
        self._iconed = alive
        self.theme_btn.setIcon(icons.icon("sun" if self.pal["dark"] else "moon", self.pal))
        self._color_icons()
        for v in self.views():
            v.add_btn.setIcon(icons.icon("plus", self.pal, 18))
            if v.info.isVisible():
                v.show_info(v.info_text.text(), self.pal)
        for k, a in self.theme_actions.items():
            a.setChecked(k == mode)
        self.formula_bar.setStyleSheet("")
        self._build_welcome()

    def toggle_theme(self):
        self.apply_theme("light" if self.pal["dark"] else "dark")

    def _color_icons(self):
        for btn, name, col in ((self.color_btn, "color", self.text_color), (self.fill_btn, "fill", self.fill_color)):
            pm = icons.pixmap(name, self.pal["text"], 20)
            out = QPixmap(pm.size())
            out.setDevicePixelRatio(pm.devicePixelRatio())
            out.fill(Qt.transparent)
            p = QPainter(out)
            p.drawPixmap(0, -2, pm)
            p.fillRect(2, 17, 16, 3, col)
            p.end()
            btn.setIcon(QIcon(out))

    # ================================================================ bienvenida
    def recent_files(self):
        v = self.settings.value("recent", [])
        if isinstance(v, str):
            v = [v]
        return [p for p in (v or []) if os.path.exists(p)]

    def add_recent(self, path):
        path = os.path.abspath(path)
        r = [p for p in self.recent_files() if os.path.abspath(p) != path]
        self.settings.setValue("recent", ([path] + r)[:MAX_RECENT])

    def _build_welcome(self):
        lay = self.welcome_host.layout()
        while lay.count():
            w = lay.takeAt(0).widget()
            if w:
                w.deleteLater()
        outer = QWidget()
        ol = QHBoxLayout(outer)
        ol.addStretch(1)
        col = QWidget()
        col.setMaximumWidth(780)
        col.setMinimumWidth(560)
        cl = QVBoxLayout(col)
        cl.setSpacing(18)
        cl.addStretch(1)
        head = QHBoxLayout()
        logo = QLabel()
        logo.setPixmap(make_pixmap(128).scaled(64, 64, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        head.addWidget(logo)
        tl = QVBoxLayout()
        t = QLabel(APP)
        t.setObjectName("title")
        s = QLabel("Haz cuentas, listas y presupuestos, y ábrelos o guárdalos en formato Excel.")
        s.setObjectName("subtitle")
        tl.addWidget(t)
        tl.addWidget(s)
        head.addLayout(tl)
        head.addStretch()
        cl.addLayout(head)
        row = QHBoxLayout()
        row.setSpacing(12)
        for text, ic, slot, primary in (("Libro en blanco", "file_plus", self.new_book, True),
                                        ("Abrir libro", "open", self.open_dialog, False)):
            b = QPushButton("  " + text)
            b.setObjectName("bigaction")
            b.setIconSize(QSize(22, 22))
            if primary:
                b.setProperty("primary", True)
                b.setIcon(icons.icon(ic, dict(self.pal, text=self.pal["accent_text"]), 22))
            else:
                self._ic(b, ic, 22)
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(slot)
            row.addWidget(b, 1)
        cl.addLayout(row)
        drop = QFrame()
        drop.setObjectName("dropzone")
        dl = QVBoxLayout(drop)
        dl.setContentsMargins(20, 26, 20, 26)
        di = QLabel()
        di.setPixmap(icons.pixmap("drop", self.pal["muted"], 34))
        di.setAlignment(Qt.AlignCenter)
        dt = QLabel("Arrastra aquí tus hojas de cálculo (Excel .xlsx, .ods o CSV)")
        dt.setObjectName("subtitle")
        dt.setAlignment(Qt.AlignCenter)
        dl.addWidget(di)
        dl.addWidget(dt)
        cl.addWidget(drop)
        rec = self.recent_files()[:8]
        if rec:
            sec = QLabel("RECIENTES")
            sec.setObjectName("section")
            cl.addWidget(sec)
            card = QFrame()
            card.setObjectName("card")
            rl = QVBoxLayout(card)
            rl.setContentsMargins(6, 6, 6, 6)
            rl.setSpacing(0)
            for p in rec:
                b = QPushButton(f"  {os.path.basename(p)}")
                b.setFlat(True)
                b.setProperty("flat", True)
                b.setToolTip(p)
                b.setIconSize(QSize(18, 18))
                self._ic(b, "sheet", 18)
                b.setCursor(Qt.PointingHandCursor)
                b.clicked.connect(lambda _=False, p=p: self.open_path(p))
                h = QHBoxLayout()
                h.setContentsMargins(0, 0, 0, 0)
                h.addWidget(b, 1)
                folder = QLabel()
                folder.setObjectName("muted")
                folder.setMaximumWidth(330)
                folder.setText(folder.fontMetrics().elidedText(os.path.dirname(p), Qt.ElideMiddle, 320))
                h.addWidget(folder)
                h.addSpacing(10)
                rl.addLayout(h)
            cl.addWidget(card)
        cl.addStretch(2)
        foot = QLabel(f"Versión {__version__} · {__publisher__}")
        foot.setObjectName("muted")
        foot.setAlignment(Qt.AlignCenter)
        cl.addWidget(foot)
        ol.addWidget(col, 4)
        ol.addStretch(1)
        lay.addWidget(outer)

    # ================================================================ acciones, menús y barras
    def _act(self, text, slot, shortcut=None, needs_book=True, tip=None, icon=None, checkable=False):
        a = QAction(text, self)
        if shortcut:
            a.setShortcut(QKeySequence(shortcut))
        if tip or shortcut:
            sc = QKeySequence(shortcut).toString(QKeySequence.NativeText) if shortcut else ""
            a.setToolTip(f"{tip or text.rstrip('…')}" + (f"  ({sc})" if sc else ""))
        if icon:
            self._ic(a, icon)
        a.setCheckable(checkable)
        if checkable:
            a.triggered.connect(lambda on: slot(on))
        else:
            a.triggered.connect(lambda _=False: slot())
        if needs_book:
            self.book_actions.append(a)
        return a

    def _submenu(self, parent, title):
        m = parent.addMenu(title)
        self.book_actions.append(m.menuAction())
        return m

    def _build_actions(self):
        A = self._act
        mb = self.menuBar()
        # ----- Archivo
        m = mb.addMenu("&Archivo")
        self.a_new = A("Nuevo", self.new_book, "Ctrl+N", False, icon="file_plus")
        self.a_open = A("Abrir…", self.open_dialog, "Ctrl+O", False, icon="open")
        m.addAction(self.a_new)
        m.addAction(self.a_open)
        self.recent_menu = m.addMenu("Abrir recientes")
        self.recent_menu.aboutToShow.connect(self._fill_recent)
        m.addSeparator()
        self.a_save = A("Guardar", self.save, "Ctrl+S", icon="save")
        self.a_save_as = A("Guardar como…", self.save_as, "Ctrl+Shift+S")
        self.a_pdf = A("Exportar a PDF…", self.export_pdf, "Ctrl+Shift+E", icon="pdf")
        for a in (self.a_save, self.a_save_as, self.a_pdf):
            m.addAction(a)
        m.addSeparator()
        self.a_print = A("Imprimir…", self.print_book, "Ctrl+P", icon="print")
        m.addAction(self.a_print)
        m.addSeparator()
        m.addAction(A("Cerrar libro", lambda: self.close_tab(self.tabs.currentIndex()), "Ctrl+W"))
        m.addAction(A("Salir", self.close, "Alt+F4", False))
        # ----- Editar
        m = mb.addMenu("&Editar")
        self.a_undo = A("Deshacer", self.undo, "Ctrl+Z", icon="undo")
        self.a_redo = A("Rehacer", self.redo, "Ctrl+Y", icon="redo")
        m.addAction(self.a_undo)
        m.addAction(self.a_redo)
        m.addSeparator()
        self.a_cut = A("Cortar", lambda: self.copy(cut=True), "Ctrl+X", icon="cut")
        self.a_copy = A("Copiar", self.copy, "Ctrl+C", icon="copy")
        self.a_paste = A("Pegar", self.paste, "Ctrl+V", icon="paste")
        for a in (self.a_cut, self.a_copy, self.a_paste):
            m.addAction(a)
        pm = self._submenu(m, "Pegado especial")
        self.a_paste_values = A("Pegar solo valores", lambda: self.paste("values"), "Ctrl+Shift+V")
        pm.addAction(self.a_paste_values)
        pm.addAction(A("Pegar solo fórmulas", lambda: self.paste("formulas")))
        pm.addAction(A("Pegar solo formato", lambda: self.paste("formats")))
        m.addSeparator()
        m.addAction(A("Rellenar hacia abajo", lambda: self.fill_copy(0), "Ctrl+D"))
        m.addAction(A("Rellenar hacia la derecha", lambda: self.fill_copy(1), "Ctrl+R"))
        cm = self._submenu(m, "Borrar")
        cm.addAction(A("Contenido", lambda: self.clear("contents")))
        cm.addAction(A("Formato", lambda: self.clear("formats")))
        cm.addAction(A("Todo", lambda: self.clear("all")))
        m.addAction(A("Seleccionar todo", self.select_all, "Ctrl+A"))
        m.addSeparator()
        self.a_find = A("Buscar…", lambda: self.show_find(False), "Ctrl+F", icon="find")
        m.addAction(self.a_find)
        m.addAction(A("Reemplazar…", lambda: self.show_find(True), "Ctrl+H"))
        m.addAction(A("Ir a la celda…", self.go_to_dialog, "Ctrl+G"))
        # ----- Insertar
        m = mb.addMenu("&Insertar")
        self.a_row_add = A("Filas", lambda: self.insert_cells(0, 1), "Ctrl++", icon="row_add",
                           tip="Insertar filas encima")
        self.a_col_add = A("Columnas", lambda: self.insert_cells(1, 1), icon="col_add",
                           tip="Insertar columnas a la izquierda")
        self.a_row_del = A("Eliminar filas", lambda: self.insert_cells(0, -1), "Ctrl+-", icon="row_del")
        self.a_col_del = A("Eliminar columnas", lambda: self.insert_cells(1, -1), icon="col_del")
        for a in (self.a_row_add, self.a_col_add, self.a_row_del, self.a_col_del):
            m.addAction(a)
        m.addSeparator()
        self.a_sheet_add = A("Hoja nueva", lambda: self.wb.add_sheet(index=self.wb.active + 1), "Shift+F11")
        m.addAction(self.a_sheet_add)
        m.addSeparator()
        self.a_fx = A("Función…", self.insert_function, "Shift+F3", icon="fx")
        self.a_sum = A("Autosuma", self.autosum, "Alt+=", icon="sum", tip="Autosuma: suma lo de arriba o la selección")
        m.addAction(self.a_fx)
        m.addAction(self.a_sum)
        m.addAction(A("Fecha de hoy", lambda: self.insert_now(False), "Ctrl+;"))
        m.addAction(A("Hora actual", lambda: self.insert_now(True), "Ctrl+Shift+;"))
        m.addSeparator()
        self.a_chart = A("Gráfico…", self.insert_chart, "Alt+F1", icon="chart",
                         tip="Insertar un gráfico con los datos seleccionados")
        m.addAction(self.a_chart)
        self.a_note = A("Nota…", self.edit_note, "Shift+F2", icon="note", tip="Nota en la celda")
        m.addAction(self.a_note)
        # ----- Formato
        m = mb.addMenu("&Formato")
        m.addAction(A("Formato de celdas…", self.format_cells, "Ctrl+1"))
        m.addSeparator()
        self.a_bold = A("Negrita", lambda on: self.set_style(bold=on), "Ctrl+B", icon="bold", checkable=True)
        self.a_italic = A("Cursiva", lambda on: self.set_style(italic=on), "Ctrl+I", icon="italic", checkable=True)
        self.a_under = A("Subrayado", lambda on: self.set_style(underline=on), "Ctrl+U", icon="underline",
                         checkable=True)
        self.a_strike = A("Tachado", lambda on: self.set_style(strike=on), "Ctrl+5", icon="strike", checkable=True)
        for a in (self.a_bold, self.a_italic, self.a_under, self.a_strike):
            m.addAction(a)
        m.addSeparator()
        self.align_group = QActionGroup(self)
        self.align_group.setExclusionPolicy(QActionGroup.ExclusionPolicy.ExclusiveOptional)
        self.a_align = {}
        for key, text in (("left", "Alinear a la izquierda"), ("center", "Centrar"), ("right", "Alinear a la derecha")):
            a = A(text, lambda on, k=key: self.set_style(halign=k if on else None), icon="align_" + key,
                  checkable=True)
            self.align_group.addAction(a)
            self.a_align[key] = a
            m.addAction(a)
        vm = self._submenu(m, "Alineación vertical")
        self.a_valign = {}
        for key, text in (("top", "Arriba"), ("center", "En el medio"), ("bottom", "Abajo")):
            a = A(text, lambda k=key: self.set_style(valign=k),
                  icon={"top": "valign_top", "center": "valign_middle", "bottom": "valign_bottom"}[key])
            vm.addAction(a)
            self.a_valign[key] = a
        self.a_wrap = A("Ajustar texto", lambda on: self.set_style(wrap=on), icon="wrap", checkable=True,
                        tip="Ajustar texto (varias líneas en la celda)")
        self.a_merge = A("Combinar y centrar", self.toggle_merge, icon="merge_cells", checkable=True)
        m.addAction(self.a_wrap)
        m.addAction(self.a_merge)
        m.addSeparator()
        self.a_euro = A("Formato de moneda (€)", lambda: self.set_style(fmt=FMT_EURO), icon="euro")
        self.a_pct = A("Formato de porcentaje", lambda: self.set_style(fmt=FMT_PERCENT), "Ctrl+Shift+5",
                       icon="percent")
        self.a_thou = A("Separador de miles", lambda: self.set_style(fmt=FMT_NUMBER), icon="thousands")
        self.a_dec_more = A("Aumentar decimales", lambda: self.step_decimals(1), icon="dec_more")
        self.a_dec_less = A("Disminuir decimales", lambda: self.step_decimals(-1), icon="dec_less")
        for a in (self.a_euro, self.a_pct, self.a_thou, self.a_dec_more, self.a_dec_less):
            m.addAction(a)
        m.addSeparator()
        sm = self._submenu(m, "Filas y columnas")
        sm.addAction(A("Ancho de columna…", lambda: self.size_dialog(1)))
        sm.addAction(A("Autoajustar el ancho", self.autofit))
        sm.addAction(A("Alto de fila…", lambda: self.size_dialog(0)))
        sm.addSeparator()
        sm.addAction(A("Ocultar filas", lambda: self.hide(0, True)))
        sm.addAction(A("Mostrar filas", lambda: self.hide(0, False)))
        sm.addAction(A("Ocultar columnas", lambda: self.hide(1, True)))
        sm.addAction(A("Mostrar columnas", lambda: self.hide(1, False)))
        self.a_clear_fmt = A("Borrar formato", lambda: self.clear("formats"), icon="clear")
        m.addAction(self.a_clear_fmt)
        m.addSeparator()
        cfm = self._submenu(m, "Formato condicional")
        self.a_cond = A("Nueva regla…", self.cond_format, icon="cond", tip="Formato condicional")
        cfm.addAction(self.a_cond)
        cfm.addSeparator()
        for kind, text in (("gt", "Resaltar mayores que…"), ("lt", "Resaltar menores que…"),
                           ("dup", "Resaltar duplicados…"), ("top", "Los N mayores…"),
                           ("scale", "Escala de colores…"), ("bar", "Barras de datos…")):
            cfm.addAction(A(text, lambda k=kind: self.cond_format(k)))
        cfm.addSeparator()
        cfm.addAction(A("Quitar reglas de la selección", lambda: self.clear_cond(False)))
        cfm.addAction(A("Quitar reglas de toda la hoja", lambda: self.clear_cond(True)))
        # ----- Datos
        m = mb.addMenu("&Datos")
        self.a_sort_az = A("Ordenar de menor a mayor", lambda: self.quick_sort(True), icon="sort_az",
                           tip="Ordenar de menor a mayor (A → Z) por la columna actual")
        self.a_sort_za = A("Ordenar de mayor a menor", lambda: self.quick_sort(False), icon="sort_za",
                           tip="Ordenar de mayor a menor (Z → A) por la columna actual")
        m.addAction(self.a_sort_az)
        m.addAction(self.a_sort_za)
        m.addAction(A("Ordenar…", self.sort_dialog))
        m.addSeparator()
        self.a_filter = A("Filtro", self.toggle_filter, "Ctrl+Shift+L", icon="filter",
                          tip="Poner o quitar el filtro (flechas en la fila de títulos)")
        m.addAction(self.a_filter)
        m.addAction(A("Ver todas las filas del filtro", self.clear_filter_crit))
        m.addSeparator()
        m.addAction(A("Quitar duplicados…", self.remove_duplicates))
        m.addAction(A("Texto en columnas…", self.text_to_columns))
        m.addAction(A("Lista desplegable…", self.data_list))
        m.addAction(A("Buscar objetivo…", self.goal_seek))
        m.addSeparator()
        m.addAction(A("Volver a calcular", self.recalc, "F9"))
        # ----- Hoja
        m = mb.addMenu("&Hoja")
        m.addAction(self.a_sheet_add)
        m.addAction(A("Cambiar nombre…", lambda: self.rename_sheet(self.wb.active)))
        m.addAction(A("Duplicar", lambda: self.wb.duplicate_sheet(self.wb.active)))
        m.addAction(A("Eliminar…", lambda: self.delete_sheet(self.wb.active)))
        m.addAction(A("Color de la pestaña…", lambda: self.tab_color(self.wb.active)))
        m.addSeparator()
        m.addAction(A("Hoja siguiente", lambda: self.step_sheet(1), "Ctrl+PgDown"))
        m.addAction(A("Hoja anterior", lambda: self.step_sheet(-1), "Ctrl+PgUp"))
        # ----- Ver
        m = mb.addMenu("&Ver")
        self.a_grid = A("Líneas de la cuadrícula", self.toggle_gridlines, checkable=True, needs_book=False)
        self.a_grid.setChecked(True)
        m.addAction(self.a_grid)
        fm = self._submenu(m, "Inmovilizar")
        fm.addAction(A("Inmovilizar la fila superior", lambda: self.freeze("row")))
        fm.addAction(A("Inmovilizar la primera columna", lambda: self.freeze("col")))
        fm.addAction(A("Inmovilizar arriba y a la izquierda de la celda actual", lambda: self.freeze("cell")))
        fm.addSeparator()
        fm.addAction(A("Movilizar", lambda: self.freeze(None)))
        zm = self._submenu(m, "Zoom")
        zm.addAction(A("Acercar", lambda: self.step_zoom(1), "Ctrl+Alt+="))
        zm.addAction(A("Alejar", lambda: self.step_zoom(-1), "Ctrl+Alt+-"))
        zm.addAction(A("100 %", lambda: self.set_zoom(100), "Ctrl+Alt+0"))
        m.addSeparator()
        tm = m.addMenu("Tema")
        self.theme_actions = {}
        g = QActionGroup(self)
        for key, text in (("system", "Como Windows"), ("light", "Claro"), ("dark", "Oscuro")):
            a = QAction(text, self, checkable=True)
            a.triggered.connect(lambda _=False, k=key: self.apply_theme(k))
            g.addAction(a)
            tm.addAction(a)
            self.theme_actions[key] = a
        # ----- Ayuda
        m = mb.addMenu("A&yuda")
        m.addAction(A("Atajos de teclado", self.show_shortcuts, needs_book=False))
        m.addAction(A("Buscar actualizaciones…", lambda: self.check_updates(manual=True), needs_book=False))
        a_auto = QAction("Buscar actualizaciones al abrir", self, checkable=True)
        a_auto.setChecked(self.settings.value("update/auto", True) in (True, "true"))
        a_auto.toggled.connect(lambda on: self.settings.setValue("update/auto", on))
        m.addAction(a_auto)
        m.addSeparator()
        m.addAction(A(f"Acerca de {APP}", self.about, needs_book=False))

        # ----- barra principal
        tb = QToolBar("Principal")
        tb.setObjectName("header")
        tb.setMovable(False)
        tb.setIconSize(QSize(20, 20))
        tb.setToolButtonStyle(Qt.ToolButtonIconOnly)
        logo = QLabel()
        logo.setPixmap(make_pixmap(64).scaled(26, 26, Qt.KeepAspectRatio, Qt.SmoothTransformation))
        tb.addWidget(logo)
        name = QLabel(f"  {APP}   ")
        name.setObjectName("toolname")
        tb.addWidget(name)
        for a in (self.a_new, self.a_open, self.a_save):
            tb.addAction(a)
        tb.addSeparator()
        for a in (self.a_undo, self.a_redo):
            tb.addAction(a)
        tb.addSeparator()
        for a in (self.a_print, self.a_pdf):
            tb.addAction(a)
        tb.addSeparator()
        for a in (self.a_row_add, self.a_row_del, self.a_col_add, self.a_col_del):
            tb.addAction(a)
        tb.addSeparator()
        for a in (self.a_sort_az, self.a_sort_za, self.a_filter, self.a_find):
            tb.addAction(a)
        tb.addSeparator()
        for a in (self.a_chart, self.a_cond):
            tb.addAction(a)
        tb.addWidget(_spacer())
        self.theme_btn = QToolButton()
        self.theme_btn.setToolTip("Cambiar entre tema claro y oscuro")
        self.theme_btn.clicked.connect(self.toggle_theme)
        tb.addWidget(self.theme_btn)
        self.addToolBar(Qt.TopToolBarArea, tb)
        self.addToolBarBreak()

        # ----- barra de formato
        fb = QToolBar("Formato")
        fb.setObjectName("props")
        fb.setMovable(False)
        fb.setIconSize(QSize(18, 18))
        self.font_box = QFontComboBox()
        self.font_box.setMaximumWidth(180)
        self.font_box.setToolTip("Fuente")
        self.font_box.activated.connect(lambda _i: self.set_style(font=self.font_box.currentFont().family()))
        fb.addWidget(self.font_box)
        self.size_box = QComboBox()
        self.size_box.setEditable(True)
        self.size_box.setMaximumWidth(64)
        self.size_box.setToolTip("Tamaño de la letra")
        for s in SIZES:
            self.size_box.addItem(str(s))
        self.size_box.activated.connect(lambda _i: self._size_chosen())
        self.size_box.lineEdit().returnPressed.connect(self._size_chosen)
        fb.addWidget(self.size_box)
        fb.addSeparator()
        for a in (self.a_bold, self.a_italic, self.a_under):
            fb.addAction(a)
        self.color_btn = self._color_button("Color del texto", TEXT_COLORS, self.apply_text_color, "Automático (negro)")
        self.fill_btn = self._color_button("Color de relleno", FILL_COLORS, self.apply_fill, "Sin relleno")
        fb.addWidget(self.color_btn)
        fb.addWidget(self.fill_btn)
        self.border_btn = QToolButton()
        self.border_btn.setToolTip("Bordes")
        self.border_btn.setPopupMode(QToolButton.MenuButtonPopup)
        self._ic(self.border_btn, "borders", 18)
        bm = QMenu(self.border_btn)
        for kind, text in (("all", "Todos los bordes"), ("outline", "Borde exterior"), ("bottom", "Borde inferior"),
                           ("top", "Borde superior"), ("left", "Borde izquierdo"), ("right", "Borde derecho"),
                           ("thick_bottom", "Borde inferior grueso"), ("none", "Sin bordes")):
            bm.addAction(text).triggered.connect(lambda _=False, k=kind: self.borders(k))
        self.border_btn.setMenu(bm)
        self.border_btn.clicked.connect(lambda: self.borders("all"))
        fb.addWidget(self.border_btn)
        fb.addSeparator()
        for a in self.a_align.values():
            fb.addAction(a)
        fb.addAction(self.a_wrap)
        fb.addAction(self.a_merge)
        fb.addSeparator()
        self.fmt_box = QComboBox()
        self.fmt_box.setToolTip("Formato de número")
        self.fmt_box.setMinimumWidth(130)
        for label, fmt in NUM_FORMATS:
            self.fmt_box.addItem(label, fmt)
        self.fmt_box.addItem("Otro", None)
        self.fmt_box.addItem("Más formatos…", "dialog")
        self.fmt_box.activated.connect(self._fmt_chosen)
        fb.addWidget(self.fmt_box)
        for a in (self.a_euro, self.a_pct, self.a_thou, self.a_dec_more, self.a_dec_less):
            fb.addAction(a)
        fb.addSeparator()
        fb.addAction(self.a_sum)
        fb.addAction(self.a_clear_fmt)
        fb.setStyleSheet("QToolButton::menu-button { border: none; background: transparent; width: 12px; }")
        self.format_bar = fb
        self.addToolBar(Qt.TopToolBarArea, fb)
        self.addToolBarBreak()

        # ----- barra de fórmulas
        xb = QToolBar("Fórmulas")
        xb.setObjectName("formulas")
        xb.setMovable(False)
        self.name_box = QLineEdit()
        self.name_box.setObjectName("namebox")
        self.name_box.setFixedWidth(110)
        self.name_box.setToolTip("Celda actual. Escribe una dirección (B7, A1:C5, Hoja2!A1) y pulsa Intro para ir.")
        self.name_box.returnPressed.connect(self._name_box_go)
        xb.addWidget(self.name_box)
        fx = QToolButton()
        fx.setDefaultAction(self.a_fx)
        fx.setAutoRaise(True)
        xb.addWidget(fx)
        self.formula_bar = FormulaBar()
        self.formula_bar.started.connect(self._bar_started)
        self.formula_bar.committed.connect(self._bar_commit)
        self.formula_bar.cancelled.connect(self._bar_cancel)
        self.formula_bar.textChanged.connect(self._bar_text)
        xb.addWidget(self.formula_bar)
        self.formula_toolbar = xb
        self.addToolBar(Qt.TopToolBarArea, xb)

    def _color_button(self, tip, colors, slot, none_text):
        b = QToolButton()
        b.setToolTip(tip)
        b.setPopupMode(QToolButton.MenuButtonPopup)
        b.setIconSize(QSize(20, 20))
        m = QMenu(b)
        m.addAction(none_text).triggered.connect(lambda: slot(None))
        m.addSeparator()
        for c in colors:
            pm = QPixmap(16, 16)
            pm.fill(QColor(c))
            m.addAction(QIcon(pm), c).triggered.connect(lambda _=False, c=c: slot(QColor(c)))
        m.addSeparator()
        m.addAction("Más colores…").triggered.connect(lambda: self._more_colors(slot))
        b.setMenu(m)
        b.clicked.connect(lambda: slot(self.text_color if slot == self.apply_text_color else self.fill_color))
        return b

    def _more_colors(self, slot):
        cur = self.text_color if slot == self.apply_text_color else self.fill_color
        c = QColorDialog.getColor(cur, self, "Elegir color")
        if c.isValid():
            slot(c)

    def _fill_recent(self):
        self.recent_menu.clear()
        rec = self.recent_files()
        if not rec:
            a = self.recent_menu.addAction("(ninguno)")
            a.setEnabled(False)
            return
        for p in rec:
            a = self.recent_menu.addAction(os.path.basename(p))
            a.setToolTip(p)
            a.triggered.connect(lambda _=False, p=p: self.open_path(p))
        self.recent_menu.addSeparator()
        self.recent_menu.addAction("Vaciar la lista").triggered.connect(lambda: self.settings.setValue("recent", []))

    # ================================================================ pestañas de libros
    def add_view(self, wb, path=None, name=None, warnings=None):
        if name is None:
            n = sum(1 for v in self.views() if v.path is None) + 1
            name = f"Libro {n}"
        v = BookView(wb, path, name, self.pal)
        for g in v.grids.values():
            self.wire_grid(v, g)
        v.sheetChanged.connect(lambda v=v: v is self.view and self._sheet_changed())
        v.tabbar.customContextMenuRequested.connect(lambda p, v=v: self._sheet_menu(v, p))
        v.tabbar.tabBarDoubleClicked.connect(lambda i: i >= 0 and self.rename_sheet(i))
        wb.history.connect(lambda v=v: self._book_state(v))
        i = self.tabs.addTab(v, name)
        self.tabs.setTabToolTip(i, path or name)
        self.tabs.setCurrentIndex(i)
        self.stack.setCurrentWidget(self.tabs)
        if warnings:
            v.show_info("Este libro tiene partes que CálculoFácil todavía no muestra: " + "; ".join(warnings)
                        + ". Si lo guardas aquí, esas partes se perderán. Para no perderlas, guárdalo con otro "
                          "nombre.", self.pal)
        v.grid.setFocus()
        return v

    def wire_grid(self, v, g):
        if getattr(g, "_wired", False):
            return
        g._wired = True
        g.gridlines = self.a_grid.isChecked()
        g.currentCellChanged.connect(lambda r, c, g=g: self._is_current(g) and self._cell_changed())
        g.selectionStats.connect(lambda g=g: self._is_current(g) and self._stats_timer.start())
        g.message.connect(lambda msg, g=g: self._formula_error(g, msg))
        g.editorTextChanged.connect(lambda t, g=g: self._is_current(g) and self._cell_editor_text(t))
        g.fillRequested.connect(lambda src, dst, g=g: g.wb.fill(g.sheet, src, dst))
        g.contextRequested.connect(lambda pos, g=g: self._cell_menu(g, pos))
        g.headerContext.connect(lambda axis, i, pos, g=g: self._header_menu(g, axis, i, pos))
        g.wb.changed.connect(lambda *_a, g=g: self._is_current(g) and self._after_change())
        self.wire_tools(v, g)

    def _tab_changed(self, _i):
        if self.view is None:
            self.stack.setCurrentWidget(self.welcome_host)
            self._build_welcome()
        else:
            self.grid.setFocus()
        self._update_ui()

    def _sheet_changed(self):
        g = self.grid
        bar = self.formula_bar
        if bar.editing and g is not None:
            g.point_target = bar      # se sigue escribiendo la fórmula: se pueden señalar celdas de esta hoja
            self._update_marks(bar.text())
        elif not isinstance(QApplication.focusWidget(), QLineEdit):
            g.setFocus()
        self._cell_changed()

    def _book_state(self, v):
        i = self.tabs.indexOf(v)
        if i >= 0:
            self.tabs.setTabText(i, ("● " if v.wb.dirty else "") + v.name)
        if v is self.view:
            self._update_title()
            self._update_undo()

    def _update_title(self):
        v = self.view
        if v:
            self.setWindowTitle(f"{'● ' if v.wb.dirty else ''}{v.name} — {APP}")
        else:
            self.setWindowTitle(APP)

    def _update_undo(self):
        wb = self.wb
        self.a_undo.setEnabled(bool(wb and wb.undo_stack))
        self.a_redo.setEnabled(bool(wb and wb.redo_stack))
        if wb and wb.undo_stack:
            self.a_undo.setToolTip(f"Deshacer: {wb.undo_stack[-1][0]}  (Ctrl+Z)")
        if wb and wb.redo_stack:
            self.a_redo.setToolTip(f"Rehacer: {wb.redo_stack[-1][0]}  (Ctrl+Y)")

    def _update_ui(self):
        on = self.view is not None
        for a in self.book_actions:
            a.setEnabled(on)
        for w in (self.font_box, self.size_box, self.color_btn, self.fill_btn, self.border_btn, self.fmt_box,
                  self.name_box, self.formula_bar):
            w.setEnabled(on)
        self._update_title()
        if on:
            self._update_undo()
            self._cell_changed()
        else:
            self.status_stats.setText("")
            self.name_box.clear()
            self.formula_bar.clear()
            self.font_box.setEditText("")
            self.size_box.setEditText("")

    # ================================================================ celda actual: barra de fórmulas y formato
    def _cell_changed(self):
        g = self.grid
        if g is None:
            return
        bar = self.formula_bar
        if bar.editing and not g._can_point():
            # se eligió otra celda mientras se escribía en la barra: se guarda lo escrito
            if bar.edit_sheet is g.sheet and (g.current() != bar.edit_cell):
                self._bar_commit(move=False)
        r, c = g.current()
        if not bar.editing:
            self.name_box.setText(F.cell_name(r, c))
            self._syncing = True
            bar.setText(g.wb.input_text(g.sheet, r, c))
            bar.setCursorPosition(0)
            self._syncing = False
        self._sync_format()
        self._sync_zoom()
        self._stats_timer.start()

    def _after_change(self):
        if not self.formula_bar.editing:
            self._cell_changed()

    def current_style(self):
        g = self.grid
        r, c = g.current()
        cell = g.sheet.cells.get((r, c))
        from .workbook import DEFAULT_STYLE
        return cell.style if cell else DEFAULT_STYLE

    def _sync_format(self):
        if self.grid is None:
            return
        st = self.current_style()
        self._syncing = True
        try:
            self.a_bold.setChecked(st.bold)
            self.a_italic.setChecked(st.italic)
            self.a_under.setChecked(st.underline)
            self.a_strike.setChecked(st.strike)
            for k, a in self.a_align.items():
                a.setChecked(st.halign == k)
            self.a_wrap.setChecked(st.wrap)
            r, c = self.grid.current()
            self.a_merge.setChecked(self.grid.sheet.merge_at(r, c) is not None)
            self.font_box.setCurrentText(st.font or "Calibri")
            self.size_box.setEditText(f"{st.size or 11:g}")
            idx = next((i for i, (_l, f) in enumerate(NUM_FORMATS) if f == st.fmt), len(NUM_FORMATS))
            self.fmt_box.setCurrentIndex(idx)
        finally:
            self._syncing = False

    def _update_stats(self):
        g = self.grid
        if g is None:
            self.status_stats.setText("")
            return
        rects = g.selection_rects()
        if len(rects) == 1 and rects[0][0] == rects[0][2] and rects[0][1] == rects[0][3]:
            self.status_stats.setText("")
            return
        total, count, nums = 0.0, 0, 0
        for (r, c) in list(g.sheet.cells):
            if any(r1 <= r <= r2 and c1 <= c <= c2 for r1, c1, r2, c2 in rects):
                v = g.wb.value(g.sheet, r, c)
                if v is None or v == "":
                    continue
                count += 1
                if isinstance(v, float) and not isinstance(v, bool):
                    total += v
                    nums += 1
        if not count:
            self.status_stats.setText("")
            return
        parts = []
        if nums:
            parts.append(f"Promedio: {general(total / nums)}")
        parts.append(f"Recuento: {count}")
        if nums:
            parts.append(f"Suma: {general(total)}")
        self.status_stats.setText("    ".join(parts) + "  ")

    # ================================================================ escribir: celda y barra de fórmulas
    def _cell_editor_text(self, t):
        if not self.formula_bar.editing:
            self._syncing = True
            self.formula_bar.setText(t)
            self._syncing = False
        self._update_marks(t)

    def _bar_started(self):
        g = self.grid
        if g is None:
            return
        bar = self.formula_bar
        bar.edit_sheet = g.sheet
        bar.edit_cell = g.current()
        m = g.sheet.merge_at(*bar.edit_cell)
        if m:
            bar.edit_cell = (m[0], m[1])
        g.point_target = bar

    def _bar_text(self, t):
        if self.formula_bar.editing and not self._syncing:
            self._update_marks(t)

    def _bar_commit(self, move=True):
        bar = self.formula_bar
        v = self.view
        if not bar.editing or v is None:
            return
        sheet, (r, c) = bar.edit_sheet, bar.edit_cell
        ok, items = X.list_accepts(v.wb, sheet, r, c, bar.text())
        if not ok:
            QMessageBox.warning(self, APP, "Ese valor no está en la lista de la celda. Elige uno de estos:\n"
                                + ", ".join(items[:20]))
            bar.setFocus()
            return
        try:
            v.wb.set_input(sheet, r, c, bar.text())
        except F.FormulaError as e:
            self._formula_box(str(e))
            bar.setFocus()
            return
        bar.editing = False
        if sheet in v.wb.sheets and v.wb.sheets.index(sheet) != v.wb.active:
            v.tabbar.setCurrentIndex(v.wb.sheets.index(sheet))
        g = v.grid_for(sheet)
        if move:
            g.go_to(r + 1, c)
        g.editing_done()
        self._cell_changed()

    def _bar_cancel(self):
        bar = self.formula_bar
        bar.editing = False
        g = self.grid
        if g is not None:
            if bar.edit_sheet is not None and bar.edit_sheet in self.wb.sheets:
                self.view.tabbar.setCurrentIndex(self.wb.sheets.index(bar.edit_sheet))
                g = self.grid
            g.editing_done()
        self._cell_changed()

    def _update_marks(self, text):
        g = self.grid
        if g is None:
            return
        marks = []
        if text.startswith("="):
            own = self.formula_bar.own_sheet() if self.formula_bar.editing else g.sheet.name
            try:
                toks = F.tokenize(text[1:], "es")
            except F.FormulaError:
                toks = []
            for t in toks:
                if t.type == "ref":
                    ref = t.value
                    r1, c1, r2, c2 = ref.bounds()
                    r2 = min(r2, g.model().rows - 1)
                    c2 = min(c2, g.model().cols - 1)
                    marks.append((ref.sheet or own or "", (r1, c1, r2, c2)))
        g.ref_marks = marks
        g.viewport().update()

    def _formula_error(self, g, msg):
        # se avisa cuando el editor de la celda ya se ha cerrado del todo
        QTimer.singleShot(0, lambda: self._formula_error_later(g, msg))

    def _formula_error_later(self, g, msg):
        failed = g.model().failed
        g.model().failed = None
        self._formula_box(msg)
        if failed:
            r, c, text = failed
            g.go_to(r, c)
            g.start_edit(text, enter_mode=False)

    def _formula_box(self, msg):
        box = QMessageBox(self)
        box.setWindowTitle(APP)
        box.setIcon(QMessageBox.Warning)
        if "lista desplegable" in msg:
            box.setText("<b>Ese valor no está en la lista</b>")
            box.setInformativeText(msg + "\n\nCorrígelo, o pulsa Esc para dejar la celda como estaba.")
        else:
            box.setText("<b>Hay un problema con esta fórmula</b>")
            box.setInformativeText(msg + "\n\nCorrígela, o pulsa Esc para dejar la celda como estaba. "
                                         "Si no querías escribir una fórmula, empieza por un apóstrofo: '=")
        box.exec()

    def _name_box_go(self):
        g = self.grid
        if g is None:
            return
        ref = F.parse_address(self.name_box.text())
        if ref is None:
            self.statusBar().showMessage("Esa dirección no es válida. Ejemplos: B7, A1:C5, Hoja2!A1", 5000)
            return
        if ref.sheet:
            s = self.wb.sheet(ref.sheet)
            if s is None:
                self.statusBar().showMessage(f"No hay ninguna hoja llamada «{ref.sheet}».", 5000)
                return
            self.view.tabbar.setCurrentIndex(self.wb.sheets.index(s))
            g = self.grid
        r1, c1, r2, c2 = ref.bounds()
        r2, c2 = min(r2, 1048575), min(c2, 16383)
        if (r1, c1) == (r2, c2):
            g.go_to(r1, c1)
        else:
            g.select_rect(r1, c1, min(r2, g.model().rows - 1) if ref.kind == "cols" else r2,
                          min(c2, g.model().cols - 1) if ref.kind == "rows" else c2)
        g.setFocus()

    def go_to_dialog(self):
        self.name_box.setFocus()
        self.name_box.selectAll()

    # ================================================================ deshacer y portapapeles
    def _focused_edit(self):
        w = QApplication.focusWidget()
        return w if isinstance(w, QLineEdit) else None

    def undo(self):
        ed = self._focused_edit()
        if ed is not None and ed.isUndoAvailable():
            ed.undo()
            return
        label = self.wb.undo()
        if label:
            self.statusBar().showMessage(f"Deshecho: {label}", 3000)

    def redo(self):
        ed = self._focused_edit()
        if ed is not None and ed.isRedoAvailable():
            ed.redo()
            return
        label = self.wb.redo()
        if label:
            self.statusBar().showMessage(f"Rehecho: {label}", 3000)

    def _clip_rect(self, rect):
        """Recorta una selección de filas o columnas enteras a la zona con datos."""
        g = self.grid
        r1, c1, r2, c2 = rect
        mr, mc = g.sheet.extent()
        return r1, c1, max(r1, min(r2, mr - 1)), max(c1, min(c2, mc - 1))

    def copy(self, cut=False):
        ed = self._focused_edit()
        if ed is not None:
            ed.cut() if cut else ed.copy()
            return
        g = self.grid
        rects = g.selection_rects()
        if len(rects) > 1:
            QMessageBox.information(self, APP, "No se puede copiar una selección hecha de varias zonas separadas.")
            return
        rect = self._clip_rect(rects[0])
        r1, c1, r2, c2 = rect
        m = g.model()
        lines = []
        for r in range(r1, r2 + 1):
            lines.append("\t".join(_tsv_cell(m.view(r, c).text) for c in range(c1, c2 + 1)))
        text = "\r\n".join(lines) + "\r\n"
        block = g.wb.copy_block(g.sheet, rect)
        self.clip = {"block": block, "text": text, "cut": cut, "wb": g.wb}
        QApplication.clipboard().setText(text)
        g.copy_rect = (g.sheet, rect)
        g.viewport().update()
        self.statusBar().showMessage("Elige dónde pegar y pulsa Ctrl+V (Esc para cancelar).", 4000)

    def paste(self, mode="all"):
        ed = self._focused_edit()
        if ed is not None:
            ed.paste()
            return
        g = self.grid
        text = QApplication.clipboard().text()
        r1, c1, r2, c2 = g.selected_rect()
        clip = self.clip
        if clip and text == clip["text"]:
            block = clip["block"]
            nr, nc = block["size"]
            tile = None
            sel_r, sel_c = r2 - r1 + 1, c2 - c1 + 1
            if (sel_r > nr or sel_c > nc) and sel_r % nr == 0 and sel_c % nc == 0:
                tile = (sel_r, sel_c)
            same_wb = clip["wb"] is g.wb
            if clip["cut"] and same_wb:
                g.wb.paste_block(g.sheet, r1, c1, block, mode, cut_from=True)
                self.clip = None
                for gg in self.view.grids.values():
                    gg.copy_rect = None
            else:
                if not same_wb:
                    block = dict(block, sheet=g.sheet.name if clip["wb"].sheet(block["sheet"]) is None else
                                 block["sheet"])
                g.wb.paste_block(g.sheet, r1, c1, block, mode, tile=tile)
            g.select_rect(r1, c1, r1 + max(nr, tile[0] if tile else 0) - 1,
                          c1 + max(nc, tile[1] if tile else 0) - 1, current=(r1, c1))
        elif text:
            rows = list(csv.reader(io.StringIO(text.rstrip("\r\n")), delimiter="\t"))
            if not rows:
                return
            if mode == "formats":
                return
            g.wb.paste_values_grid(g.sheet, r1, c1, rows)
            w = max(len(x) for x in rows)
            g.select_rect(r1, c1, r1 + len(rows) - 1, c1 + max(1, w) - 1, current=(r1, c1))
        self._cell_changed()

    def fill_copy(self, axis):
        g = self.grid
        r1, c1, r2, c2 = g.selected_rect()
        if axis == 0:
            if r1 == r2:
                if r1 == 0:
                    return
                r1 -= 1
            block = g.wb.copy_block(g.sheet, (r1, c1, r1, c2))
            g.wb.paste_block(g.sheet, r1 + 1, c1, block, tile=(r2 - r1, c2 - c1 + 1))
        else:
            if c1 == c2:
                if c1 == 0:
                    return
                c1 -= 1
            block = g.wb.copy_block(g.sheet, (r1, c1, r2, c1))
            g.wb.paste_block(g.sheet, r1, c1 + 1, block, tile=(r2 - r1 + 1, c2 - c1))

    def clear(self, what):
        g = self.grid
        g.wb.begin("Borrar")
        for rect in g.selection_rects():
            g.wb.clear(g.sheet, self._clip_rect(rect), what)
        g.wb.commit(g.sheet, None)

    def select_all(self):
        ed = self._focused_edit()
        if ed is not None:
            ed.selectAll()
            return
        self.grid.selectAll()

    # ================================================================ formato
    def _style_all(self, fn, label="Formato"):
        g = self.grid
        if g is None:
            return
        g.wb.begin(label)
        for rect in g.selection_rects():
            g.wb.style_range(g.sheet, self._style_rect(rect), fn, label)
        g.wb.commit(g.sheet, None)
        g.extent_cache.clear()
        self._sync_format()

    def _style_rect(self, rect):
        """Filas o columnas enteras: hasta donde llega la cuadrícula (no el millón de filas)."""
        g = self.grid
        r1, c1, r2, c2 = rect
        return r1, c1, min(r2, g.model().rows - 1), min(c2, g.model().cols - 1)

    def set_style(self, **kw):
        if self._syncing:
            return
        self._style_all(lambda st: replace(st, **kw))

    def _size_chosen(self):
        try:
            s = float(self.size_box.currentText().replace(",", "."))
        except ValueError:
            return
        if 1 <= s <= 409:
            self.set_style(size=s)
            self.grid.setFocus()

    def apply_text_color(self, color):
        if color is not None:
            self.text_color = QColor(color)
            self.settings.setValue("color/text", self.text_color.name())
            self._color_icons()
        self.set_style(color=color.name() if color is not None else None)

    def apply_fill(self, color):
        if color is not None:
            self.fill_color = QColor(color)
            self.settings.setValue("color/fill", self.fill_color.name())
            self._color_icons()
        self.set_style(fill=color.name() if color is not None else None)

    def borders(self, kind):
        g = self.grid
        g.wb.begin("Bordes")
        for rect in g.selection_rects():
            g.wb.set_borders(g.sheet, self._style_rect(rect), kind)
        g.wb.commit(g.sheet, None)

    def toggle_merge(self, on):
        if self._syncing:
            return
        g = self.grid
        r, c = g.current()
        m = g.sheet.merge_at(r, c)
        if m and not on:
            g.wb.merge(g.sheet, m, False)
            return
        rect = g.selected_rect()
        r1, c1, r2, c2 = rect
        if (r1, c1) == (r2, c2):
            self.a_merge.setChecked(False)
            self.statusBar().showMessage("Selecciona varias celdas para combinarlas.", 4000)
            return
        filled = [k for k, cell in g.sheet.cells.items() if r1 <= k[0] <= r2 and c1 <= k[1] <= c2
                  and (cell.value is not None or cell.formula is not None) and k != (r1, c1)]
        if filled:
            box = QMessageBox(self)
            box.setWindowTitle(APP)
            box.setIcon(QMessageBox.Question)
            box.setText("Al combinar las celdas solo se queda el valor de la de arriba a la izquierda.")
            b_ok = box.addButton("Combinar", QMessageBox.AcceptRole)
            box.addButton("Cancelar", QMessageBox.RejectRole)
            theme.fit_buttons(box)
            box.exec()
            if box.clickedButton() != b_ok:
                self._sync_format()
                return
        g.wb.merge(g.sheet, rect, True)
        g.select_rect(r1, c1, r2, c2)

    def _fmt_chosen(self, i):
        data = self.fmt_box.itemData(i)
        if data == "dialog":
            self.format_cells()
            return
        if data is None:
            self._sync_format()
            return
        self.set_style(fmt=data)
        self.grid.setFocus()

    def format_cells(self):
        g = self.grid
        r, c = g.current()
        st = self.current_style()
        v = g.wb.value(g.sheet, r, c)
        dlg = NumberFormatDialog(self, st.fmt, v if isinstance(v, float) else None)
        if dlg.exec():
            self.set_style(fmt=dlg.result())
        self._sync_format()

    def step_decimals(self, d):
        g = self.grid
        r, c = g.current()
        st = self.current_style()
        fmt = st.fmt
        if fmt in ("General", "@") or is_date_format(fmt):
            v = g.wb.value(g.sheet, r, c)
            shown = general(v) if isinstance(v, float) else "0"
            n = len(shown.split(",")[1]) if "," in shown else 0
            fmt = "0" + ("." + "0" * n if n else "")
        self.set_style(fmt=_change_decimals(fmt, d))

    def size_dialog(self, axis):
        g = self.grid
        r1, c1, r2, c2 = g.selected_rect()
        if axis == 1:
            cur = g.columnWidth(c1)
            dlg = SizeDialog(self, "Ancho de columna", "Ancho (caracteres)", xlsxio.width_from_px(cur), 0.5, 255)
            if dlg.exec():
                px = xlsxio.px_from_width(dlg.value.value())
                g.wb.set_sizes(g.sheet, 1, range(c1, min(c2, g.model().cols - 1) + 1), px)
        else:
            cur = g.rowHeight(r1)
            dlg = SizeDialog(self, "Alto de fila", "Alto (puntos)", round(cur * 72 / 96, 2), 1, 409)
            if dlg.exec():
                px = round(dlg.value.value() * 96 / 72)
                g.wb.set_sizes(g.sheet, 0, range(r1, min(r2, g.model().rows - 1) + 1), px)

    def autofit(self):
        g = self.grid
        r1, c1, r2, c2 = g.selected_rect()
        g.wb.begin("Autoajustar")
        for c in range(c1, min(c2, g.model().cols - 1) + 1):
            w = g.best_width(c)
            g.wb.set_sizes(g.sheet, 1, [c], w if w else None)
        g.wb.commit(g.sheet, None)

    def hide(self, axis, hidden):
        g = self.grid
        r1, c1, r2, c2 = g.selected_rect()
        if axis == 0:
            idx = range(r1, min(r2, g.model().rows - 1) + 1)
            if not hidden and r1 == r2:
                idx = range(max(0, r1 - 1), r1 + 2)
        else:
            idx = range(c1, min(c2, g.model().cols - 1) + 1)
            if not hidden and c1 == c2:
                idx = range(max(0, c1 - 1), c1 + 2)
        g.wb.set_hidden(g.sheet, axis, list(idx), hidden)

    def toggle_gridlines(self, on):
        for v in self.views():
            for g in v.grids.values():
                g.gridlines = on
                g.viewport().update()

    # ================================================================ filas, columnas y datos
    def insert_cells(self, axis, sign):
        g = self.grid
        r1, c1, r2, c2 = g.selected_rect()
        if axis == 0:
            at, n = r1, min(r2, max(g.model().rows - 1, r1)) - r1 + 1
        else:
            at, n = c1, min(c2, max(g.model().cols - 1, c1)) - c1 + 1
        g.wb.insert(g.sheet, axis, at, n * sign)
        g.apply_layout()

    def insert_function(self):
        dlg = FunctionDialog(self)
        if not dlg.exec() or not dlg.chosen():
            return
        name = dlg.chosen() + "("
        bar = self.formula_bar
        if bar.editing:
            bar.insert(name if bar.text().startswith("=") else "")
            bar.setFocus()
            return
        g = self.grid
        g.start_edit("=" + name, enter_mode=False)

    def autosum(self):
        g = self.grid
        rects = g.selection_rects()
        r1, c1, r2, c2 = rects[0]
        cells = g.sheet.cells

        def is_num(r, c):
            return isinstance(g.wb.value(g.sheet, r, c), float) and (r, c) in cells
        if (r1, c1) == (r2, c2):
            r, c = r1, c1
            top = r - 1
            while top >= 0 and is_num(top, c):
                top -= 1
            if top < r - 1:
                g.start_edit(f"=SUMA({F.cell_name(top + 1, c)}:{F.cell_name(r - 1, c)})", enter_mode=False)
                return
            left = c - 1
            while left >= 0 and is_num(r, left):
                left -= 1
            if left < c - 1:
                g.start_edit(f"=SUMA({F.cell_name(r, left + 1)}:{F.cell_name(r, c - 1)})", enter_mode=False)
                return
            g.start_edit("=SUMA(", enter_mode=True)
            return
        # una zona: el total de cada columna, debajo
        r2 = min(r2, g.sheet.extent()[0] - 1)
        c2 = min(c2, g.model().cols - 1)
        g.wb.begin("Autosuma")
        for c in range(c1, c2 + 1):
            if any((r, c) in cells for r in range(r1, r2 + 1)):
                g.wb.set_input(g.sheet, r2 + 1, c, f"=SUMA({F.cell_name(r1, c)}:{F.cell_name(r2, c)})")
        g.wb.commit(g.sheet, None)
        g.select_rect(r1, c1, r2 + 1, c2)

    def insert_now(self, time):
        g = self.grid
        r, c = g.current()
        now = datetime.datetime.now()
        g.wb.set_input(g.sheet, r, c, now.strftime("%H:%M") if time else now.strftime("%d/%m/%Y"))

    def _region(self, r, c):
        """Zona de datos alrededor de la celda (como Ctrl+* en Excel)."""
        cells = self.grid.sheet.cells
        r1 = r2 = r
        c1 = c2 = c
        changed = True
        while changed:
            changed = False
            if r1 > 0 and any((r1 - 1, k) in cells for k in range(max(0, c1 - 1), c2 + 2)):
                r1 -= 1
                changed = True
            if any((r2 + 1, k) in cells for k in range(max(0, c1 - 1), c2 + 2)):
                r2 += 1
                changed = True
            if c1 > 0 and any((k, c1 - 1) in cells for k in range(max(0, r1 - 1), r2 + 2)):
                c1 -= 1
                changed = True
            if any((k, c2 + 1) in cells for k in range(max(0, r1 - 1), r2 + 2)):
                c2 += 1
                changed = True
        return r1, c1, r2, c2

    def _sort_target(self):
        g = self.grid
        r1, c1, r2, c2 = g.selected_rect()
        if (r1, c1) == (r2, c2) or r1 == r2:
            r1, c1, r2, c2 = self._region(*g.current())
        else:
            r1, c1, r2, c2 = self._clip_rect((r1, c1, r2, c2))
        return r1, c1, r2, c2

    def _has_header(self, rect):
        g = self.grid
        r1, c1, r2, c2 = rect
        first = [g.wb.value(g.sheet, r1, c) for c in range(c1, c2 + 1)]
        second = [g.wb.value(g.sheet, r1 + 1, c) for c in range(c1, c2 + 1)] if r2 > r1 else []
        if not all(isinstance(v, str) and v for v in first):
            return False
        return any(not isinstance(v, str) for v in second if v is not None)

    def quick_sort(self, asc):
        g = self.grid
        rect = self._sort_target()
        if rect[2] <= rect[0]:
            return
        if any(m for m in g.sheet.merges if not (m[2] < rect[0] or m[0] > rect[2] or m[3] < rect[1]
                                                     or m[1] > rect[3])):
            QMessageBox.information(self, APP, "No se puede ordenar una zona con celdas combinadas.")
            return
        col = g.current()[1]
        header = self._has_header(rect)
        g.wb.sort(g.sheet, rect, [(col, asc)], header)
        g.select_rect(*rect, current=g.current())

    def sort_dialog(self):
        g = self.grid
        rect = self._sort_target()
        if rect[2] <= rect[0]:
            QMessageBox.information(self, APP, "Selecciona la zona que quieres ordenar (con al menos dos filas).")
            return
        r1, c1, r2, c2 = rect
        header = self._has_header(rect)
        names = headers_for(g.wb, g.sheet, rect) if header else [f"Columna {F.col_name(c)}" for c in range(c1, c2 + 1)]
        dlg = SortDialog(self, list(range(c1, c2 + 1)), names, header)
        cur = g.current()[1]
        if c1 <= cur <= c2:
            dlg.keys[0][0].setCurrentIndex(cur - c1)
        if not dlg.exec():
            return
        keys = dlg.result()
        if keys:
            g.wb.sort(g.sheet, rect, keys, dlg.header.isChecked())
            g.select_rect(*rect, current=g.current())

    def recalc(self):
        self.wb.invalidate()
        self.wb.changed.emit(None, None)
        self.statusBar().showMessage("Fórmulas calculadas de nuevo.", 3000)

    # ================================================================ hojas
    def step_sheet(self, d):
        v = self.view
        n = len(v.wb.sheets)
        v.tabbar.setCurrentIndex((v.wb.active + d) % n)

    def _valid_sheet_name(self, name, idx):
        name = name.strip()
        if not name:
            return "El nombre no puede estar vacío."
        if len(name) > 31:
            return "El nombre puede tener 31 caracteres como mucho."
        if BAD_SHEET_CHARS & set(name) or name.startswith("'") or name.endswith("'"):
            return "El nombre no puede llevar estos caracteres: [ ] : * ? / \\ ni empezar o acabar con '."
        for i, s in enumerate(self.wb.sheets):
            if i != idx and s.name.lower() == name.lower():
                return "Ya hay una hoja con ese nombre."
        return None

    def rename_sheet(self, idx):
        wb = self.wb
        old = wb.sheets[idx].name
        while True:
            name, ok = QInputDialog.getText(self, "Cambiar nombre", "Nombre de la hoja:", text=old)
            if not ok:
                return
            err = self._valid_sheet_name(name, idx)
            if err is None:
                break
            QMessageBox.warning(self, APP, err)
            old = name
        wb.rename_sheet(idx, name.strip())

    def delete_sheet(self, idx):
        wb = self.wb
        if len(wb.sheets) == 1:
            QMessageBox.information(self, APP, "Un libro tiene que tener al menos una hoja.")
            return
        s = wb.sheets[idx]
        if s.cells:
            box = QMessageBox(self)
            box.setWindowTitle(APP)
            box.setIcon(QMessageBox.Question)
            box.setText(f"¿Eliminar la hoja «{s.name}» con todo lo que tiene?")
            box.setInformativeText("Se puede recuperar con Deshacer (Ctrl+Z).")
            b_ok = box.addButton("Eliminar", QMessageBox.DestructiveRole)
            box.addButton("Cancelar", QMessageBox.RejectRole)
            theme.fit_buttons(box)
            box.exec()
            if box.clickedButton() != b_ok:
                return
        wb.remove_sheet(idx)

    def tab_color(self, idx):
        wb = self.wb
        s = wb.sheets[idx]
        c = QColorDialog.getColor(QColor(s.tab_color or "#217346"), self, "Color de la pestaña")
        if not c.isValid():
            return
        wb.begin("Color de la pestaña")
        wb.set_attr(s, "tab_color", c.name())
        wb.commit()
        self.view.rebuild()

    def _sheet_menu(self, v, pos):
        i = v.tabbar.tabAt(pos)
        if i >= 0:
            v.tabbar.setCurrentIndex(i)
        else:
            i = v.wb.active
        m = QMenu(self)
        m.addAction("Hoja nueva").triggered.connect(lambda: v.wb.add_sheet(index=i + 1))
        m.addAction("Cambiar nombre…").triggered.connect(lambda: self.rename_sheet(i))
        m.addAction("Duplicar").triggered.connect(lambda: v.wb.duplicate_sheet(i))
        m.addAction("Color de la pestaña…").triggered.connect(lambda: self.tab_color(i))
        m.addSeparator()
        a = m.addAction("Eliminar…")
        a.setEnabled(len(v.wb.sheets) > 1)
        a.triggered.connect(lambda: self.delete_sheet(i))
        m.exec(v.tabbar.mapToGlobal(pos))

    # ================================================================ menús contextuales
    def _cell_menu(self, g, pos):
        m = QMenu(self)
        for a in (self.a_cut, self.a_copy, self.a_paste):
            m.addAction(a)
        pm = m.addMenu("Pegado especial")
        pm.addAction(self.a_paste_values)
        pm.addAction("Pegar solo fórmulas").triggered.connect(lambda: self.paste("formulas"))
        pm.addAction("Pegar solo formato").triggered.connect(lambda: self.paste("formats"))
        m.addSeparator()
        m.addAction("Insertar filas encima").triggered.connect(lambda: self.insert_cells(0, 1))
        m.addAction("Insertar columnas a la izquierda").triggered.connect(lambda: self.insert_cells(1, 1))
        m.addAction("Eliminar filas").triggered.connect(lambda: self.insert_cells(0, -1))
        m.addAction("Eliminar columnas").triggered.connect(lambda: self.insert_cells(1, -1))
        m.addSeparator()
        m.addAction("Borrar contenido").triggered.connect(lambda: self.clear("contents"))
        m.addAction(self.a_sort_az)
        m.addAction(self.a_sort_za)
        m.addSeparator()
        m.addAction(self.a_merge)
        m.addAction("Formato de celdas…").triggered.connect(self.format_cells)
        self.tools_menu_entries(m, g)
        m.exec(pos)

    def _header_menu(self, g, axis, i, pos):
        if i < 0:
            return
        r1, c1, r2, c2 = g.selected_rect()
        whole = (axis == 0 and c1 == 0 and c2 >= g.model().cols - 1 and r1 <= i <= r2) or \
                (axis == 1 and r1 == 0 and r2 >= g.model().rows - 1 and c1 <= i <= c2)
        if not whole:
            if axis == 0:
                g.select_rect(i, 0, i, g.model().cols - 1, current=(i, g.current()[1]))
            else:
                g.select_rect(0, i, g.model().rows - 1, i, current=(g.current()[0], i))
        m = QMenu(self)
        for a in (self.a_cut, self.a_copy, self.a_paste):
            m.addAction(a)
        m.addSeparator()
        what = "filas" if axis == 0 else "columnas"
        m.addAction(f"Insertar {what}").triggered.connect(lambda: self.insert_cells(axis, 1))
        m.addAction(f"Eliminar {what}").triggered.connect(lambda: self.insert_cells(axis, -1))
        m.addAction("Borrar contenido").triggered.connect(lambda: self.clear("contents"))
        m.addSeparator()
        if axis == 1:
            m.addAction("Ancho de columna…").triggered.connect(lambda: self.size_dialog(1))
            m.addAction("Autoajustar el ancho").triggered.connect(self.autofit)
        else:
            m.addAction("Alto de fila…").triggered.connect(lambda: self.size_dialog(0))
        m.addAction("Ocultar").triggered.connect(lambda: self.hide(axis, True))
        m.addAction("Mostrar").triggered.connect(lambda: self.hide(axis, False))
        m.exec(pos)

    # ================================================================ buscar y reemplazar
    def show_find(self, replace_mode):
        if self.find_dlg is None:
            d = FindDialog(self)
            d.findNext.connect(self.find_next)
            d.replaceOne.connect(self.replace_one)
            d.replaceAll.connect(self.replace_all)
            self.find_dlg = d
        d = self.find_dlg
        d.repl.setEnabled(True)
        d.setWindowTitle("Buscar y reemplazar" if replace_mode else "Buscar")
        d.show()
        d.raise_()
        d.activateWindow()
        (d.repl if replace_mode and d.find.text() else d.find).setFocus()
        d.find.selectAll()

    def find_next(self):
        d = self.find_dlg
        text = d.find.text()
        if not text or self.view is None:
            return False
        v = self.view
        wb = v.wb
        order = list(range(wb.active, len(wb.sheets))) + list(range(0, wb.active)) if d.all_sheets.isChecked() \
            else [wb.active]
        cur = self.grid.current()
        for k, si in enumerate(order + ([order[0]] if len(order) > 1 else [])):
            s = wb.sheets[si]
            hits = wb.find_all(s, text, d.case.isChecked(), d.whole.isChecked())
            if k == 0:
                after = [h for h in hits if h > cur]
                hits = after or (hits if len(order) == 1 else [])
            if hits:
                if si != wb.active:
                    v.tabbar.setCurrentIndex(si)
                self.grid.go_to(*hits[0])
                d.info.setText(f"Encontrado en {wb.sheets[si].name}!{F.cell_name(*hits[0])}")
                return True
        d.info.setText("No se ha encontrado.")
        return False

    def replace_one(self):
        d = self.find_dlg
        text = d.find.text()
        if not text or self.view is None:
            return
        g = self.grid
        cur = g.current()
        if cur in g.wb.find_all(g.sheet, text, d.case.isChecked(), d.whole.isChecked()):
            g.wb.replace_in(g.sheet, [cur], text, d.repl.text(), d.case.isChecked())
        self.find_next()

    def replace_all(self):
        d = self.find_dlg
        text = d.find.text()
        if not text or self.view is None:
            return
        wb = self.wb
        sheets = wb.sheets if d.all_sheets.isChecked() else [wb.sheets[wb.active]]
        n = 0
        wb.begin("Reemplazar todo")
        for s in sheets:
            hits = wb.find_all(s, text, d.case.isChecked(), d.whole.isChecked())
            if hits:
                n += wb.replace_in(s, hits, text, d.repl.text(), d.case.isChecked())
        wb.commit(None, None)
        d.info.setText(f"{n} {'cambio' if n == 1 else 'cambios'}.")

    # ================================================================ imprimir y PDF
    def _print_options(self, title, ok):
        g = self.grid
        rects = g.selection_rects()
        r1, c1, r2, c2 = rects[0]
        has_sel = len(rects) == 1 and (r1, c1) != (r2, c2)
        dlg = PrintOptionsDialog(self, has_sel, title, ok)
        dlg.landscape.setChecked(self.settings.value("print/landscape", False) in (True, "true"))
        if not dlg.exec():
            return None
        self.settings.setValue("print/landscape", dlg.landscape.isChecked())
        rect = self._clip_rect(rects[0]) if dlg.what_sel.isChecked() else None
        if rect is None and not g.sheet.cells:
            QMessageBox.information(self, APP, "La hoja está vacía: no hay nada que imprimir.")
            return None
        return dict(rect=rect, landscape=dlg.landscape.isChecked(), fit_width=dlg.fit.isChecked(),
                    gridlines=dlg.grid.isChecked())

    def export_pdf(self):
        v = self.view
        opts = self._print_options("Exportar a PDF", "Exportar")
        if opts is None:
            return
        base = os.path.splitext(v.path)[0] if v.path else os.path.join(self._last_dir(), os.path.splitext(v.name)[0])
        path, _ = QFileDialog.getSaveFileName(self, "Exportar a PDF", base + ".pdf", "PDF (*.pdf)")
        if not path:
            return
        if not path.lower().endswith(".pdf"):
            path += ".pdf"
        title = f"{os.path.splitext(v.name)[0]} — {v.sheet.name}"
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            n = fileio.export_pdf(v.wb, v.sheet, path, title=title, **opts)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP, f"No se pudo exportar a PDF:\n{e}")
            return
        QApplication.restoreOverrideCursor()
        box = QMessageBox(self)
        box.setWindowTitle(APP)
        box.setIcon(QMessageBox.Information)
        box.setText(f"PDF guardado ({n} {'página' if n == 1 else 'páginas'}).")
        b_open = box.addButton("Abrir el PDF", QMessageBox.AcceptRole)
        box.addButton("Cerrar", QMessageBox.RejectRole)
        theme.fit_buttons(box)
        box.exec()
        if box.clickedButton() == b_open:
            os.startfile(path)

    def print_book(self):
        """Cuadro de impresión de Windows con la vista previa de las páginas (winprint)."""
        from . import winprint
        v = self.view
        opts = self._print_options("Imprimir", "Siguiente…")
        if opts is None:
            return
        title = f"{os.path.splitext(v.name)[0]} — {v.sheet.name}"
        try:
            sent = winprint.print_pages(self, v.name, fileio.PageImages(v.wb, v.sheet, title=title, **opts),
                                        landscape=opts["landscape"])
        except winprint.Unsupported:
            return self._print_qt(v, opts)
        except Exception as e:
            QMessageBox.warning(self, APP, f"No se pudo imprimir:\n{e}")
            return
        if sent:
            self.statusBar().showMessage("Enviado a la impresora.", 5000)

    def _print_qt(self, v, opts):
        """Impresión de Qt (Windows sin el cuadro moderno)."""
        from PySide6.QtPrintSupport import QPrinter, QPrintPreviewDialog
        pr = QPrinter(QPrinter.HighResolution)
        pr.setFullPage(True)
        pr.setPageLayout(fileio.page_layout(opts["landscape"]))
        pr.setDocName(v.name)
        dlg = QPrintPreviewDialog(pr, self)
        dlg.setWindowTitle(f"{APP} - Vista previa de impresión")
        dlg.resize(max(900, self.width() * 3 // 4), max(700, self.height() * 9 // 10))
        dlg.paintRequested.connect(lambda p: self._paint_book(v, opts, p))
        if dlg.exec():                   # la vista previa se cierra aceptada al imprimir
            self.statusBar().showMessage("Enviado a la impresora.", 5000)

    def _paint_book(self, v, opts, pr):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            fileio.render(v.wb, v.sheet, pr, title=f"{os.path.splitext(v.name)[0]} — {v.sheet.name}", **opts)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP, f"No se pudo imprimir:\n{e}")
            return
        QApplication.restoreOverrideCursor()

    # ================================================================ abrir, nuevo y guardar
    def _last_dir(self, key="last_dir"):
        d = self.settings.value(key, "") or self.settings.value("last_dir", "")
        if d and os.path.isdir(d):
            return d
        docs = os.path.join(os.path.expanduser("~"), "Documents")
        return docs if os.path.isdir(docs) else os.path.expanduser("~")

    def new_book(self):
        return self.add_view(fileio.new_workbook())

    def open_dialog(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "Abrir libro", self._last_dir(), fileio.OPEN_FILTER)
        for p in paths:
            self.open_path(p)

    def open_path(self, path):
        path = os.path.abspath(path)
        for v in self.views():
            if v.path and os.path.abspath(v.path) == path:
                self.tabs.setCurrentWidget(v)
                return v
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            wb, warnings = fileio.open_file(path)
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP, f"No se pudo abrir «{os.path.basename(path)}»:\n{e}")
            return None
        QApplication.restoreOverrideCursor()
        cur = self.view
        if cur and self.tabs.count() == 1 and cur.path is None and not cur.wb.dirty \
                and not any(s.cells for s in cur.wb.sheets):
            self._remove_view(cur)
        self.settings.setValue("last_dir", os.path.dirname(path))
        self.add_recent(path)
        return self.add_view(wb, path, os.path.basename(path), warnings)

    def save(self):
        v = self.view
        if not v:
            return False
        self._finish_editing()
        if not v.path:
            return self.save_as()
        ext = os.path.splitext(v.path)[1].lower()
        if ext == ".xlsm":
            return self.save_as(os.path.splitext(v.path)[0] + ".xlsx")
        if ext not in (".xlsx", ".ods", ".csv", ".txt"):
            return self.save_as()
        if ext == ".ods" and not self._ods_ok(v):
            return False
        if ext in (".csv", ".txt") and (len(v.wb.sheets) > 1 or self._has_rich(v.wb)):
            box = QMessageBox(self)
            box.setWindowTitle(APP)
            box.setIcon(QMessageBox.Question)
            box.setText("<b>El formato CSV solo guarda los valores de la hoja actual</b> (sin fórmulas, formato ni "
                        "otras hojas).")
            box.setInformativeText("Puedes guardarlo como libro de Excel para no perder nada.")
            b_x = box.addButton("Guardar como Excel…", QMessageBox.AcceptRole)
            b_keep = box.addButton("Guardar en CSV", QMessageBox.DestructiveRole)
            box.addButton("Cancelar", QMessageBox.RejectRole)
            box.setDefaultButton(b_x)
            theme.fit_buttons(box)
            box.exec()
            if box.clickedButton() == b_x:
                return self.save_as(os.path.splitext(v.path)[0] + ".xlsx")
            if box.clickedButton() != b_keep:
                return False
        return self._save_to(v, v.path)

    def _ods_ok(self, v):
        """Avisa de lo que el formato .ods de CálculoFácil no guarda; False si se cancela."""
        from . import odsio
        lost = odsio.lost_on_save(v.wb)
        if not lost:
            return True
        box = QMessageBox(self)
        box.setWindowTitle(APP)
        box.setIcon(QMessageBox.Question)
        names = ", ".join(lost[:-1]) + " y " + lost[-1] if len(lost) > 1 else lost[0]
        box.setText(f"<b>En formato .ods no se guardan {names}.</b>")
        box.setInformativeText("Si lo guardas como libro de Excel (.xlsx) se conserva todo, y también se abre en "
                               "LibreOffice.")
        b_x = box.addButton("Guardar como Excel…", QMessageBox.AcceptRole)
        b_keep = box.addButton("Guardar en .ods", QMessageBox.DestructiveRole)
        box.addButton("Cancelar", QMessageBox.RejectRole)
        box.setDefaultButton(b_x)
        theme.fit_buttons(box)
        box.exec()
        if box.clickedButton() == b_x:
            self.save_as(os.path.splitext(v.path or v.name)[0] + ".xlsx")
            return False
        return box.clickedButton() == b_keep

    @staticmethod
    def _has_rich(wb):
        from .workbook import DEFAULT_STYLE
        for s in wb.sheets:
            if s.charts or s.cond or s.lists or s.notes or s.filter:
                return True
            for cell in s.cells.values():
                if cell.formula is not None or cell.style != DEFAULT_STYLE:
                    return True
        return False

    def save_as(self, suggested=None):
        v = self.view
        if not v:
            return False
        self._finish_editing()
        if suggested is None:
            base = os.path.splitext(v.path)[0] if v.path else os.path.join(self._last_dir(),
                                                                          os.path.splitext(v.name)[0])
            ext = os.path.splitext(v.path)[1].lower() if v.path else ".xlsx"
            suggested = base + (".csv" if ext in (".csv", ".txt") else ".ods" if ext == ".ods" else ".xlsx")
        filters = fileio.SAVE_FILTERS
        sel_ext = os.path.splitext(suggested)[1].lower()
        sel = next((f for f in filters if f"*{sel_ext}" in f), filters[0])
        path, chosen = QFileDialog.getSaveFileName(self, "Guardar como", suggested, ";;".join(filters), sel)
        if not path:
            return False
        ext = os.path.splitext(path)[1].lower()
        if ext not in fileio.SAVE_EXT:
            path += ".csv" if "csv" in chosen.lower() else ".ods" if ".ods" in chosen else ".xlsx"
        if path.lower().endswith(".ods") and not self._ods_ok(v):
            return False
        if not self._save_to(v, path):
            return False
        v.path = path
        v.name = os.path.basename(path)
        v.info.hide()
        self.settings.setValue("last_dir", os.path.dirname(path))
        self.add_recent(path)
        self.tabs.setTabToolTip(self.tabs.indexOf(v), path)
        self._book_state(v)
        return True

    def _save_to(self, v, path):
        QApplication.setOverrideCursor(Qt.WaitCursor)
        try:
            fileio.save_file(v.wb, path, v.wb.active)
        except PermissionError:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP, "No se pudo guardar: el archivo está abierto en otro programa (¿Excel?) "
                                           "o no tienes permiso para escribir ahí.\nCiérralo o guárdalo con otro "
                                           "nombre.")
            return False
        except Exception as e:
            QApplication.restoreOverrideCursor()
            QMessageBox.warning(self, APP, f"No se pudo guardar:\n{e}")
            return False
        QApplication.restoreOverrideCursor()
        v.wb.mark_saved()
        self._drop_recovery(v)
        self.statusBar().showMessage(f"Guardado: {path}", 5000)
        return True

    def _finish_editing(self):
        """Guarda lo que se esté escribiendo en una celda o en la barra antes de guardar o cerrar."""
        if self.formula_bar.editing:
            self._bar_commit(move=False)
        g = self.grid
        if g is not None and g.state() == g.State.EditingState:
            from PySide6.QtWidgets import QAbstractItemDelegate
            from .grid import CellEditor
            ed = next((e for e in g.findChildren(CellEditor) if e.isVisible()), None)
            if ed is not None:
                g.commitData(ed)
                g.closeEditor(ed, QAbstractItemDelegate.EndEditHint.NoHint)
                g.editing_done()

    def maybe_save(self, v):
        if not v.wb.dirty:
            return True
        self.tabs.setCurrentWidget(v)
        box = QMessageBox(self)
        box.setWindowTitle(APP)
        box.setIcon(QMessageBox.Question)
        box.setText(f"¿Guardar los cambios de «{v.name}»?")
        b_save = box.addButton("Guardar", QMessageBox.AcceptRole)
        b_no = box.addButton("No guardar", QMessageBox.DestructiveRole)
        box.addButton("Cancelar", QMessageBox.RejectRole)
        box.setDefaultButton(b_save)
        theme.fit_buttons(box)
        box.exec()
        if box.clickedButton() == b_save:
            return self.save()
        return box.clickedButton() == b_no

    def _remove_view(self, v):
        self._drop_recovery(v)
        self.tabs.removeTab(self.tabs.indexOf(v))
        v.deleteLater()

    def close_tab(self, i):
        if i < 0:
            return
        v = self.tabs.widget(i)
        if v is self.view:
            self._finish_editing()
        if not self.maybe_save(v):
            return
        self._remove_view(v)

    def closeEvent(self, e):
        self._finish_editing()
        for v in self.views():
            if not self.maybe_save(v):
                e.ignore()
                return
        for v in self.views():
            self._drop_recovery(v)
        self.settings.setValue("window/state", self.saveState())
        if self.find_dlg:
            self.find_dlg.close()
        e.accept()

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            if u.isLocalFile() and os.path.isfile(u.toLocalFile()):
                self.open_path(u.toLocalFile())

    # ================================================================ recuperación
    def autosave(self):
        folder = recovery_dir()
        for v in self.views():
            if not v.wb.dirty:
                continue
            try:
                os.makedirs(folder, exist_ok=True)
                data = xlsxio.write_xlsx(v.wb)
                tmp = os.path.join(folder, v.rid + ".xlsx.tmp")
                with open(tmp, "wb") as f:
                    f.write(data)
                os.replace(tmp, os.path.join(folder, v.rid + ".xlsx"))
                with open(os.path.join(folder, v.rid + ".json"), "w", encoding="utf-8") as f:
                    json.dump({"path": v.path, "name": v.name}, f)
            except Exception:
                pass

    def _drop_recovery(self, v):
        for ext in (".xlsx", ".json"):
            try:
                os.remove(os.path.join(recovery_dir(), v.rid + ext))
            except OSError:
                pass

    def offer_recovery(self):
        folder = recovery_dir()
        if not os.path.isdir(folder):
            return
        mine = {v.rid for v in self.views()}
        items = []
        for fn in sorted(os.listdir(folder)):
            if fn.endswith(".xlsx") and fn[:-5] not in mine:
                rid = fn[:-5]
                meta = {}
                try:
                    with open(os.path.join(folder, rid + ".json"), encoding="utf-8") as f:
                        meta = json.load(f)
                except Exception:
                    pass
                items.append((rid, meta))
        if not items:
            return
        names = "\n".join("• " + (m.get("name") or "Libro sin guardar") for _, m in items)
        box = QMessageBox(self)
        box.setWindowTitle(APP)
        box.setIcon(QMessageBox.Question)
        box.setText(f"<b>{APP} se cerró sin guardar algunos libros.</b>")
        box.setInformativeText(f"Se puede recuperar la última copia automática (de hace un minuto como mucho):\n\n"
                               f"{names}")
        b_yes = box.addButton("Recuperar", QMessageBox.AcceptRole)
        b_no = box.addButton("Descartar", QMessageBox.DestructiveRole)
        box.addButton("Ahora no", QMessageBox.RejectRole)
        box.setDefaultButton(b_yes)
        theme.fit_buttons(box)
        box.exec()
        if box.clickedButton() == b_no:
            for rid, _ in items:
                for ext in (".xlsx", ".json"):
                    try:
                        os.remove(os.path.join(folder, rid + ext))
                    except OSError:
                        pass
            return
        if box.clickedButton() != b_yes:
            return
        for rid, meta in items:
            try:
                with open(os.path.join(folder, rid + ".xlsx"), "rb") as f:
                    wb, _w = xlsxio.read_xlsx(f.read())
            except Exception:
                continue
            name = os.path.splitext(meta.get("name") or "Libro")[0] + " (recuperado)"
            v = self.add_view(wb, None, name)
            v.rid = rid
            wb.modified_extra = True
            self._book_state(v)
            v.show_info("Libro recuperado de la copia automática. Revisa que esté todo y guárdalo.", self.pal)

    # ================================================================ ayuda
    def show_shortcuts(self):
        rows = [("Moverse y seleccionar", ""), ("Ir al borde de los datos", "Ctrl + flechas"),
                ("Seleccionar hasta el borde", "Ctrl + Mayús + flechas"), ("Ir a A1 / al final", "Ctrl+Inicio / Ctrl+Fin"),
                ("Seleccionar columna / fila", "Ctrl+Espacio / Mayús+Espacio"), ("Hoja siguiente / anterior",
                                                                                  "Ctrl+AvPág / Ctrl+RePág"),
                ("Ir a una celda", "Ctrl+G"),
                ("", ""), ("Escribir", ""), ("Editar la celda", "F2 o doble clic"),
                ("Nueva línea dentro de la celda", "Alt+Intro"), ("Autosuma", "Alt+="),
                ("Fecha de hoy / hora", "Ctrl+; / Ctrl+Mayús+;"), ("Insertar función", "Mayús+F3"),
                ("Rellenar hacia abajo / derecha", "Ctrl+D / Ctrl+R"), ("Volver a calcular", "F9"),
                ("", ""), ("Formato", ""), ("Formato de celdas", "Ctrl+1"),
                ("Negrita / cursiva / subrayado", "Ctrl+B / Ctrl+I / Ctrl+U"), ("Porcentaje", "Ctrl+Mayús+5"),
                ("", ""), ("Datos", ""), ("Poner o quitar el filtro", "Ctrl+Mayús+L"),
                ("Abrir la lista o el filtro de la celda", "Alt+↓"), ("Gráfico", "Alt+F1"), ("Nota", "Mayús+F2"),
                ("Zoom", "Ctrl + rueda, Ctrl+Alt+= / Ctrl+Alt+-"),
                ("", ""), ("Libro", ""), ("Pegar solo valores", "Ctrl+Mayús+V"), ("Buscar / reemplazar", "Ctrl+F / Ctrl+H"),
                ("Hoja nueva", "Mayús+F11"), ("Exportar a PDF", "Ctrl+Mayús+E"), ("Imprimir", "Ctrl+P")]
        html = "<table cellspacing='0' cellpadding='3'>"
        for a, b in rows:
            if a and not b:
                html += f"<tr><td colspan='2'><b>{a}</b></td></tr>"
            elif a:
                html += f"<tr><td>{a}</td><td style='padding-left:24px'>{b}</td></tr>"
            else:
                html += "<tr><td>&nbsp;</td></tr>"
        html += "</table>"
        QMessageBox.information(self, "Atajos de teclado", html)

    def about(self):
        QMessageBox.about(self, f"Acerca de {APP}",
                          f"<h3>{APP}</h3><p>Versión {__version__}<br>© 2026 {__publisher__}</p>"
                          "<p>Hojas de cálculo.<br>Abre y guarda libros de Excel (.xlsx), OpenDocument (.ods) y CSV, con más de 150 "
                          "funciones en español, y exporta a PDF.</p>")

    # ================================================================ actualizaciones
    def check_updates(self, manual=False):
        from . import updater

        def done(info, err):
            if err:
                if manual:
                    QMessageBox.warning(self, APP, f"No se pudo comprobar si hay actualizaciones:\n{err}")
                return
            if not info or not updater.is_newer(info["version"]):
                if manual:
                    QMessageBox.information(self, APP, f"Tienes la última versión ({__version__}).")
                return
            if not manual and self.settings.value("update/skipped", "") == info["version"]:
                return
            self._offer_update(info)
        if manual:
            self.statusBar().showMessage("Buscando actualizaciones…", 4000)
        self._upd_thread = updater.check_async(self, done)

    def _offer_update(self, info):
        from . import updater
        box = QMessageBox(self)
        box.setWindowTitle("Actualización disponible")
        box.setIcon(QMessageBox.Information)
        box.setText(f"<b>Hay una versión nueva de {APP}: {info['version']}</b><br>Tienes la {__version__}.")
        if info["notes"]:
            box.setInformativeText("Novedades:\n" + info["notes"][:1200])
        can = updater.can_self_update() and info["url"]
        b_now = box.addButton("Actualizar ahora" if can else "Abrir la página de descarga", QMessageBox.AcceptRole)
        b_skip = box.addButton("Saltar esta versión", QMessageBox.DestructiveRole)
        box.addButton("Más tarde", QMessageBox.RejectRole)
        box.setDefaultButton(b_now)
        theme.fit_buttons(box)
        if self.isMinimized():
            self.showNormal()
        self.raise_()
        self.activateWindow()
        box.exec()
        if box.clickedButton() == b_skip:
            self.settings.setValue("update/skipped", info["version"])
            return
        if box.clickedButton() != b_now:
            return
        if not can:
            import webbrowser
            webbrowser.open(info["page"])
            return
        for v in self.views():
            if not self.maybe_save(v):
                return
        prog = QProgressDialog("Descargando la actualización…", "Cancelar", 0, 100, self)
        prog.setWindowTitle(APP)
        prog.setWindowModality(Qt.WindowModal)
        prog.setMinimumDuration(0)

        def progress(done, total):
            if total:
                prog.setValue(int(done * 100 / total))
                prog.setLabelText(f"Descargando la actualización… {done / 1048576:.0f} de {total / 1048576:.0f} MB")
            QApplication.processEvents()
        try:
            path = updater.download(info["url"], info["name"], progress, prog.wasCanceled)
        except Exception as e:
            prog.close()
            if "cancel" not in str(e).lower():
                QMessageBox.warning(self, APP, f"No se pudo descargar la actualización:\n{e}")
            return
        prog.close()
        updater.run_installer(path)
        for v in self.views():
            v.wb.mark_saved()
            self._drop_recovery(v)
        QApplication.quit()


# ================================================================ utilidades
def _tsv_cell(text):
    if any(ch in text for ch in '\t\n\r"'):
        return '"' + text.replace('"', '""') + '"'
    return text


def _change_decimals(fmt, d):
    """Añade o quita un decimal a cada sección del formato (como los botones de Excel)."""
    import re
    out = []
    for sec in fmt.split(";"):
        m = re.search(r"([0#,]*)(\.([0#]*))?(?=[^0#,.]*$)", sec)
        if not m or not m.group(1) and not m.group(2):
            out.append(sec)
            continue
        ints = m.group(1) or "0"
        decs = m.group(3) or ""
        n = max(0, len(decs) + d)
        new = ints + ("." + "0" * n if n else "")
        out.append(sec[:m.start()] + new + sec[m.end():])
    return ";".join(out)

