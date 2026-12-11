"""Órdenes de la 1.1 para la ventana principal: gráficos, formato condicional, listas desplegables, notas, filtro,
quitar duplicados, texto en columnas, buscar objetivo, inmovilizar paneles y zoom."""
from PySide6.QtCore import QPoint
from PySide6.QtWidgets import QDialog, QInputDialog, QMenu, QMessageBox

from . import APP_NAME as APP
from . import extras as X
from . import formula as F
from .dialogs import headers_for
from .tool_dialogs import (ChartDialog, CondDialog, DuplicatesDialog, FilterPopup, GoalSeekDialog, ListDialog,
                           TextColumnsDialog)

ZOOMS = [50, 75, 90, 100, 110, 125, 150, 200]


class DataToolsMixin:
    # ---------------------------------------------------------------- zona de trabajo
    def _work_rect(self):
        """La selección si es de varias celdas; si no, el bloque de datos alrededor de la celda actual."""
        g = self.grid
        r1, c1, r2, c2 = g.selected_rect()
        if (r1, c1) == (r2, c2):
            return X.data_region(g.sheet, r1, c1)
        return self._clip_rect((r1, c1, r2, c2))

    def _sel_rect(self):
        """La selección; si son filas o columnas enteras, recortada a la zona con datos."""
        g = self.grid
        r1, c1, r2, c2 = g.selected_rect()
        if r2 - r1 >= g.model().rows - 1 or c2 - c1 >= g.model().cols - 1:
            return self._clip_rect((r1, c1, r2, c2))
        return r1, c1, r2, c2

    # ---------------------------------------------------------------- gráficos
    def insert_chart(self):
        g = self.grid
        rect = self._work_rect()
        if rect[0] == rect[2] and rect[1] == rect[3] and (rect[0], rect[1]) not in g.sheet.cells:
            QMessageBox.information(self, APP, "Selecciona primero los datos del gráfico (con sus títulos).")
            return
        dlg = ChartDialog(self, g.wb, g.sheet, {"kind": "col", "title": "", "ref": rect})
        if not dlg.exec():
            return
        ch = dlg.values()
        ch.update(anchor=(ch["ref"][0], ch["ref"][3] + 2), w=480, h=288)
        g.wb.begin("Insertar gráfico")
        g.wb.set_attr(g.sheet, "charts", list(g.sheet.charts) + [ch])
        g.wb.commit(g.sheet, None)
        g.place_charts()

    def edit_chart(self, g, i):
        if not 0 <= i < len(g.sheet.charts):
            return
        old = g.sheet.charts[i]
        dlg = ChartDialog(self, g.wb, g.sheet, old)
        if not dlg.exec():
            return
        ch = dict(old)
        ch.update(dlg.values())
        charts = list(g.sheet.charts)
        charts[i] = ch
        g.wb.begin("Cambiar gráfico")
        g.wb.set_attr(g.sheet, "charts", charts)
        g.wb.commit(g.sheet, None)
        g.place_charts()

    # ---------------------------------------------------------------- formato condicional
    def cond_format(self, kind=None):
        g = self.grid
        rect = self._sel_rect()
        dlg = CondDialog(self, rect)
        if kind:
            i = dlg.kind.findData(kind)
            if i >= 0:
                dlg.kind.setCurrentIndex(i)
        if dlg.exec():
            X.add_rule(g.wb, g.sheet, dlg.rule())

    def clear_cond(self, whole_sheet):
        g = self.grid
        n = X.clear_rules(g.wb, g.sheet, None if whole_sheet else g.selected_rect())
        self.statusBar().showMessage(f"Reglas quitadas: {n}." if n else "No había reglas que quitar.", 3000)

    # ---------------------------------------------------------------- listas desplegables
    def data_list(self):
        g = self.grid
        r, c = g.current()
        rect = self._sel_rect()
        dlg = ListDialog(self, rect, X.list_at(g.sheet, r, c))
        if not dlg.exec():
            return
        rect, items, source = dlg.values()
        if rect is None:
            return
        X.set_list(g.wb, g.sheet, rect, items, source)

    def list_popup(self, g, r, c, pos):
        lst = X.list_at(g.sheet, r, c)
        if lst is None:
            return
        items = X.list_items(g.wb, g.sheet, lst)
        m = QMenu(self)
        cur = X.display(g.wb, g.sheet, r, c)
        for t in items:
            a = m.addAction(t)
            a.setCheckable(True)
            a.setChecked(t == cur)
            a.triggered.connect(lambda _=False, t=t: self._set_cell(g, r, c, t))
        if not items:
            m.addAction("(la lista está vacía)").setEnabled(False)
        m.exec(pos)

    def _set_cell(self, g, r, c, text):
        g.wb.set_input(g.sheet, r, c, text)
        g.setFocus()

    # ---------------------------------------------------------------- notas
    def edit_note(self):
        g = self.grid
        r, c = g.current()
        old = g.sheet.notes.get((r, c), "")
        text, ok = QInputDialog.getMultiLineText(self, "Nota", f"Nota de la celda {F.cell_name(r, c)} "
                                                 "(se ve al pasar el ratón; vacía para quitarla):", old)
        if ok and text.strip() != old:
            X.set_note(g.wb, g.sheet, r, c, text)

    def delete_note(self):
        g = self.grid
        r, c = g.current()
        if (r, c) in g.sheet.notes:
            X.set_note(g.wb, g.sheet, r, c, "")

    # ---------------------------------------------------------------- filtro
    def toggle_filter(self):
        g = self.grid
        if g.sheet.filter:
            X.set_filter(g.wb, g.sheet, None)
            self.statusBar().showMessage("Filtro quitado: se ven todas las filas.", 3000)
            return
        rect = self._work_rect()
        if rect[2] <= rect[0]:
            QMessageBox.information(self, APP, "Selecciona una tabla con títulos en la primera fila y al menos "
                                               "una fila de datos.")
            return
        X.set_filter(g.wb, g.sheet, rect)
        self.statusBar().showMessage("Filtro puesto: usa las flechas de la fila de títulos (o Alt+↓).", 4000)

    def clear_filter_crit(self):
        g = self.grid
        if g.sheet.filter and g.sheet.filter["crit"]:
            g.wb.begin("Filtro")
            X.apply_filter(g.wb, g.sheet)          # se crece la zona si hace falta
            f = dict(g.sheet.filter)
            f["crit"] = {}
            g.wb.set_attr(g.sheet, "filter", f)
            g.wb.commit(g.sheet, None)
            X.apply_filter(g.wb, g.sheet)

    def filter_popup(self, g, col, pos):
        f = g.sheet.filter
        if not f:
            return
        r1, c1, r2, c2 = f["rect"]
        title = X.display(g.wb, g.sheet, r1, col) or f"Columna {F.col_name(col)}"
        crit = f["crit"].get(col)
        pop = FilterPopup(self, title, X.filter_values(g.wb, g.sheet, col), crit)
        pop.move(pos)
        res = pop.exec()
        if res in (FilterPopup.SORT_ASC, FilterPopup.SORT_DESC):
            g.wb.begin("Ordenar")
            g.wb.sort(g.sheet, (r1, c1, r2, c2), [(col, res == FilterPopup.SORT_ASC)], True)
            X.apply_filter(g.wb, g.sheet)
            g.wb.commit(g.sheet, None)
        elif res == QDialog.Accepted:
            shown = X.apply_filter(g.wb, g.sheet, col, pop.allowed())
            total = g.sheet.filter["rect"][2] - g.sheet.filter["rect"][0]
            self.statusBar().showMessage(f"Se ven {shown} de {total} filas.", 4000)
        g.setFocus()

    # ---------------------------------------------------------------- quitar duplicados
    def remove_duplicates(self):
        g = self.grid
        rect = self._work_rect()
        if rect[2] <= rect[0]:
            QMessageBox.information(self, APP, "Selecciona la tabla donde quieres quitar las filas repetidas.")
            return
        r1, c1, r2, c2 = rect
        header = self._has_header(rect)
        names = headers_for(g.wb, g.sheet, rect) if header else [f"Columna {F.col_name(c)}" for c in range(c1, c2 + 1)]
        dlg = DuplicatesDialog(self, list(zip(range(c1, c2 + 1), names)), header)
        g.select_rect(*rect, current=g.current())
        if not dlg.exec():
            return
        cols = dlg.columns()
        if not cols:
            return
        n = X.remove_duplicates(g.wb, g.sheet, rect, cols, dlg.header.isChecked())
        QMessageBox.information(self, APP, f"Se han quitado {n} filas repetidas." if n
                                else "No había filas repetidas.")

    # ---------------------------------------------------------------- texto en columnas
    def text_to_columns(self):
        g = self.grid
        r1, c1, r2, c2 = g.selected_rect()
        if (r1, c1) == (r2, c2):
            x1, _y1, x2, _y2 = X.data_region(g.sheet, r1, c1)
            r1, r2 = x1, x2
        r1, c1, r2, _c2 = self._clip_rect((r1, c1, r2, c1))
        rect = (r1, c1, r2, c1)
        dlg = TextColumnsDialog(self, g.wb, g.sheet, rect)
        if not dlg.exec():
            return
        sep = dlg.separator()
        if not sep:
            return
        n = max((len(p) for p in X.split_preview(g.wb, g.sheet, rect, sep, limit=10 ** 6)), default=1)
        if n > 1 and X.columns_in_use(g.sheet, rect, n):
            if QMessageBox.question(self, APP, "Las columnas de la derecha tienen datos y se van a sustituir. "
                                               "¿Seguir?") != QMessageBox.Yes:
                return
        X.text_to_columns(g.wb, g.sheet, rect, sep)

    # ---------------------------------------------------------------- buscar objetivo
    def goal_seek(self):
        g = self.grid
        r, c = g.current()
        cell = g.sheet.cells.get((r, c))
        dlg = GoalSeekDialog(self, F.cell_name(r, c) if cell is not None and cell.formula else "")
        if not dlg.exec():
            return
        target, goal, change = dlg.values()
        try:
            X.goal_seek(g.wb, g.sheet, target, goal, change)
        except X.GoalError as e:
            QMessageBox.warning(self, APP, str(e))
            return
        g.go_to(*change)
        QMessageBox.information(self, APP, f"Encontrado: {F.cell_name(*change)} = "
                                           f"{X.display(g.wb, g.sheet, *change)}\n"
                                           f"{F.cell_name(*target)} da ahora {X.display(g.wb, g.sheet, *target)}."
                                           "\n\nSi no te sirve, pulsa Deshacer (Ctrl+Z).")

    # ---------------------------------------------------------------- inmovilizar y zoom
    def freeze(self, kind):
        g = self.grid
        if kind == "row":
            pos = (1, 0)
        elif kind == "col":
            pos = (0, 1)
        elif kind == "cell":
            r, c = g.current()
            pos = (r, c) if r or c else None
        else:
            pos = None
        g.wb.set_freeze(g.sheet, pos)

    def set_zoom(self, pct):
        g = self.grid
        if g is not None:
            g.set_zoom(pct)
            self._sync_zoom()

    def step_zoom(self, d):
        g = self.grid
        if g is None:
            return
        z = g.sheet.zoom
        steps = sorted(set(ZOOMS + [z]))
        i = steps.index(z) + d
        if 0 <= i < len(steps):
            self.set_zoom(steps[i])

    def _sync_zoom(self):
        g = self.grid
        z = g.sheet.zoom if g is not None else 100
        self.zoom_label.setText(f"{z} %")
        self.zoom_slider.blockSignals(True)
        self.zoom_slider.setValue(z)
        self.zoom_slider.blockSignals(False)

    def _zoom_menu(self):
        m = QMenu(self)
        for z in ZOOMS:
            m.addAction(f"{z} %").triggered.connect(lambda _=False, z=z: self.set_zoom(z))
        m.exec(self.zoom_label.mapToGlobal(QPoint(0, -m.sizeHint().height())))

    def wire_tools(self, v, g):
        g.filterRequested.connect(lambda col, pos, g=g: self.filter_popup(g, col, pos))
        g.listRequested.connect(lambda r, c, pos, g=g: self.list_popup(g, r, c, pos))
        g.chartEditRequested.connect(lambda i, g=g: self.edit_chart(g, i))
        g.zoomChanged.connect(lambda _z, g=g: self._is_current(g) and self._sync_zoom())
        g.wb.changed.connect(g.book_changed)      # método de la vista: Qt lo desconecta si se borra la hoja

    def tools_menu_entries(self, m, g):
        """Entradas del menú contextual de la celda."""
        r, c = g.current()
        m.addSeparator()
        has = (r, c) in g.sheet.notes
        m.addAction("Modificar la nota…" if has else "Nueva nota…").triggered.connect(self.edit_note)
        if has:
            m.addAction("Eliminar la nota").triggered.connect(self.delete_note)
        if X.list_at(g.sheet, r, c):
            m.addAction("Elegir de la lista…").triggered.connect(
                lambda: g.listRequested.emit(r, c, g.viewport().mapToGlobal(g.visualRect(g.model().index(r, c))
                                                                            .bottomLeft())))

