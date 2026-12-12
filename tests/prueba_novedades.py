"""Prueba de lo nuevo de la 1.1 (gráficos, formato condicional, listas, notas, filtro, quitar duplicados, texto en
columnas, buscar objetivo, inmovilizar y zoom), sin pantalla.

Uso:  set PYTHONIOENCODING=utf-8 & .venv\\Scripts\\python tests\\prueba_novedades.py <carpeta_temporal>
Termina con «TODO OK» si todo va bien.
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

OUT = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "tests", "_salida"))
os.makedirs(OUT, exist_ok=True)
os.environ["CALCULOFACIL_INI"] = os.path.join(OUT, "ajustes_nov.ini")
os.environ["LOCALAPPDATA"] = OUT

from PySide6.QtCore import QPoint, Qt  # noqa: E402
from PySide6.QtWidgets import QApplication, QDialog, QInputDialog, QMessageBox  # noqa: E402

app = QApplication(sys.argv)
from calculofacil import extras as X  # noqa: E402
from calculofacil import theme, tool_dialogs as TD  # noqa: E402
from calculofacil.main_window import MainWindow  # noqa: E402

theme.install_spanish(app)
theme.apply(app, "light")
fails = []
boxes = []
QMessageBox.exec = lambda self: boxes.append(self.text()) or 0
QMessageBox.information = staticmethod(lambda *a, **k: boxes.append(a[2] if len(a) > 2 else "") or 0)
QMessageBox.warning = staticmethod(lambda *a, **k: boxes.append(a[2] if len(a) > 2 else "") or 0)
QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)


def check(name, ok, extra=""):
    print(("  ok  " if ok else "FALLO ") + name + (f"  ({extra})" if extra else ""))
    if not ok:
        fails.append(name)


def answer(cls, fn=None, result=1):
    """El próximo cuadro de esa clase no se abre: se rellena con fn y devuelve result."""
    def fake(self):
        if fn:
            fn(self)
        return result
    cls.exec = fake


w = MainWindow()
w.settings.setValue("update/auto", False)
w.resize(1300, 900)
w.show()
app.processEvents()
v = w.new_book()
wb, s, g = v.wb, v.sheet, v.grid
rows = [("Mes", "Ventas", "Gastos"), ("Ene", "10", "4"), ("Feb", "20", "8"), ("Mar", "15", "9"), ("Abr", "30", "12")]
for r, row in enumerate(rows):
    for c, t in enumerate(row):
        wb.set_input(s, r, c, t)
app.processEvents()

# ------------------------------------------------------------------ gráficos
g.go_to(1, 1)
answer(TD.ChartDialog)
w.insert_chart()
app.processEvents()
check("gráfico insertado con la tabla entera", len(s.charts) == 1 and s.charts[0]["ref"] == (0, 0, 4, 2),
      s.charts)
check("el gráfico se ve en la hoja", len(g.chart_widgets) == 1 and g.chart_widgets[0].isVisible())
cats, ser = X.chart_data(wb, s, s.charts[0]["ref"])
check("datos del gráfico", cats == ["Ene", "Feb", "Mar", "Abr"] and [n for n, _ in ser] == ["Ventas", "Gastos"]
      and ser[0][1] == [10, 20, 15, 30], (cats, ser))
check("el gráfico se pone a la derecha de los datos", s.charts[0]["anchor"] == (0, 4), s.charts[0]["anchor"])
answer(TD.ChartDialog, lambda d: d.kind.setCurrentIndex(d.kind.findData("line")))
w.edit_chart(g, 0)
check("cambiar el tipo de gráfico", s.charts[0]["kind"] == "line")
w.undo()
check("deshacer el cambio del gráfico", s.charts[0]["kind"] == "col")
g.go_to(0, 0)
w.insert_cells(0, 1)
check("al insertar una fila los datos del gráfico bajan", s.charts[0]["ref"] == (1, 0, 5, 2)
      and s.charts[0]["anchor"] == (1, 4), s.charts[0])
w.undo()
check("deshacer la fila", s.charts[0]["ref"] == (0, 0, 4, 2))
wb.set_input(s, 4, 1, "40")
app.processEvents()
check("el gráfico cambia con los datos", X.chart_data(wb, s, s.charts[0]["ref"])[1][0][1][-1] == 40)
wb.set_input(s, 4, 1, "30")
g.chart_widgets[0].delete()
app.processEvents()
check("borrar el gráfico", not s.charts and not g.chart_widgets)
w.undo()
app.processEvents()
check("deshacer el borrado del gráfico", len(s.charts) == 1 and len(g.chart_widgets) == 1)

# ------------------------------------------------------------------ formato condicional
g.select_rect(1, 1, 4, 1)


def gt(d):
    d.kind.setCurrentIndex(d.kind.findData("gt"))
    d.v1.setText("15")


answer(TD.CondDialog, gt)
w.cond_format()
m = g.model()
check("regla «mayor que»", len(s.cond) == 1 and s.cond[0]["rect"] == (1, 1, 4, 1), s.cond)
check("se pinta la celda que cumple", m.view(2, 1).cf and m.view(2, 1).cf.get("fill") == "#ffc7ce",
      m.view(2, 1).cf)
check("no se pinta la que no cumple", not m.view(1, 1).cf)
wb.set_input(s, 1, 1, "18")
check("la regla sigue a los datos", bool(m.view(1, 1).cf))
wb.set_input(s, 1, 1, "10")
g.select_rect(1, 2, 4, 2)
answer(TD.CondDialog, lambda d: d.kind.setCurrentIndex(d.kind.findData("bar")))
w.cond_format()
check("barras de datos", m.view(4, 2).cf and abs(m.view(4, 2).cf["bar"][0] - 1) < 1e-9, m.view(4, 2).cf)
g.select_rect(1, 0, 4, 0)
answer(TD.CondDialog, lambda d: d.kind.setCurrentIndex(d.kind.findData("scale")))
w.cond_format()
check("escala de colores (en texto no pinta)", not m.view(1, 0).cf)
w.clear_cond(True)
check("quitar todas las reglas", not s.cond)
w.undo()
check("deshacer quitar reglas", len(s.cond) == 3)

# ------------------------------------------------------------------ listas desplegables
g.select_rect(7, 0, 9, 0)
g.go_to(7, 0)
answer(TD.ListDialog, lambda d: d.items.setPlainText("Si\nNo\nPendiente"))
g.select_rect(7, 0, 9, 0, current=(7, 0))
w.data_list()
check("lista desplegable", len(s.lists) == 1 and s.lists[0]["rect"] == (7, 0, 9, 0) and s.lists[0]["items"] == ["Si", "No", "Pendiente"], s.lists)
ok = m.setData(m.index(7, 0), "Quizas")
check("la lista no deja escribir otra cosa", not ok and (7, 0) not in s.cells)
check("y avisa", m.failed is not None)
m.failed = None
ok = m.setData(m.index(7, 0), "no")
check("lo de la lista sí se puede (sin importar mayúsculas)", ok and wb.value(s, 7, 0) == "no")
w._set_cell(g, 8, 0, "Pendiente")
check("elegir de la lista", wb.value(s, 8, 0) == "Pendiente")
answer(TD.ListDialog, lambda d: (d.r_src.setChecked(True), d.src.setText("A2:A5")))
g.select_rect(7, 1, 8, 1, current=(7, 1))
w.data_list()
check("lista tomada de celdas", X.list_items(wb, s, X.list_at(s, 7, 1)) == ["Ene", "Feb", "Mar", "Abr"])

# ------------------------------------------------------------------ notas
g.go_to(0, 1)
QInputDialog.getMultiLineText = staticmethod(lambda *a, **k: ("Importe sin IVA", True))
w.edit_note()
check("nota", s.notes.get((0, 1)) == "Importe sin IVA")
check("la nota sale al pasar el ratón", "Importe sin IVA" in (m.data(m.index(0, 1), Qt.ToolTipRole) or ""))
w.delete_note()
check("borrar la nota", (0, 1) not in s.notes)
w.undo()
check("deshacer el borrado de la nota", (0, 1) in s.notes)

# ------------------------------------------------------------------ filtro
g.go_to(1, 0)
w.toggle_filter()
check("filtro puesto en la tabla", s.filter and s.filter["rect"] == (0, 0, 4, 2), s.filter)
check("botón de filtro en los títulos", g.model().index(0, 0).isValid())
TD.FilterPopup.allowed = lambda self: {"Ene", "Mar"}
answer(TD.FilterPopup, result=QDialog.Accepted)
w.filter_popup(g, 0, QPoint(10, 10))
check("filtrar oculta las filas", s.hidden_rows == frozenset({2, 4}), sorted(s.hidden_rows))
check("y se ven las demás", g.isRowHidden(2) and not g.isRowHidden(1))
cats, _ser = X.chart_data(wb, s, s.charts[0]["ref"])
check("el gráfico no enseña lo filtrado (como Excel)", cats == ["Ene", "Mar"], cats)
answer(TD.FilterPopup, result=TD.FilterPopup.SORT_DESC)
w.filter_popup(g, 1, QPoint(10, 10))
check("ordenar desde el filtro", [wb.value(s, r, 1) for r in range(1, 5)] == [30, 20, 15, 10],
      [wb.value(s, r, 1) for r in range(1, 5)])
check("el filtro se mantiene al ordenar", {wb.value(s, r, 0) for r in range(1, 5) if r not in s.hidden_rows}
      == {"Ene", "Mar"})
w.undo()
w.clear_filter_crit()
check("ver todas las filas", not s.hidden_rows and s.filter and not s.filter["crit"])
w.toggle_filter()
check("quitar el filtro", s.filter is None and not s.hidden_rows)

# ------------------------------------------------------------------ quitar duplicados
for r, row in enumerate([("Nombre", "Ciudad"), ("Ana", "Madrid"), ("Luis", "Sevilla"), ("ana", "Madrid"),
                         ("Eva", "Sevilla")]):
    for c, t in enumerate(row):
        wb.set_input(s, 20 + r, c, t)
g.go_to(21, 0)
answer(TD.DuplicatesDialog)
w.remove_duplicates()
check("quitar duplicados", [wb.value(s, r, 0) for r in range(21, 25)] == ["Ana", "Luis", "Eva", None],
      [wb.value(s, r, 0) for r in range(21, 25)])
w.undo()
answer(TD.DuplicatesDialog, lambda d: d.list.item(0).setCheckState(Qt.Unchecked))
w.remove_duplicates()
check("duplicados por una sola columna", [wb.value(s, r, 1) for r in range(21, 24)] == ["Madrid", "Sevilla", None])
w.undo()

# ------------------------------------------------------------------ texto en columnas
for r, t in enumerate(["Pan;1,20;Panadería", "Leche;0,95;Lácteos"]):
    wb.set_input(s, 30 + r, 0, t)
g.select_rect(30, 0, 31, 0, current=(30, 0))
answer(TD.TextColumnsDialog)
w.text_to_columns()
check("texto en columnas", [wb.value(s, 30, c) for c in range(3)] == ["Pan", 1.2, "Panadería"],
      [wb.value(s, 30, c) for c in range(3)])
w.undo()
check("deshacer texto en columnas", wb.value(s, 30, 0) == "Pan;1,20;Panadería")

# ------------------------------------------------------------------ buscar objetivo
wb.set_input(s, 40, 0, "4")
wb.set_input(s, 40, 1, "=A41*3+2")


def goal(d):
    d.target.setText("B41")
    d.goal.setText("50")
    d.change.setText("A41")


answer(TD.GoalSeekDialog, goal)
w.goal_seek()
check("buscar objetivo", wb.value(s, 40, 0) == 16 and wb.value(s, 40, 1) == 50, (wb.value(s, 40, 0),))
w.undo()
check("deshacer buscar objetivo", wb.value(s, 40, 0) == 4)

# ------------------------------------------------------------------ inmovilizar y zoom
g.go_to(0, 0)
w.freeze("row")
app.processEvents()
check("inmovilizar la fila superior", s.freeze == (1, 0) and "top" in g.overlays and g.overlays["top"].isVisible())
g.verticalScrollBar().setValue(400)
app.processEvents()
top = g.overlays["top"]
pt = QPoint(g.colx(1) + 5, 3)
g.go_to(30, 1)
app.processEvents()
check("la parte inmovilizada no se mueve al ir a otra celda", top.verticalScrollBar().value() == 0
      and top.rowViewportPosition(0) == 0, top.verticalScrollBar().value())
check("la fila de arriba sigue a la vista al bajar", g.indexAt(pt).row() == 0, g.indexAt(pt).row())
g.go_to(3, 2)
w.freeze("cell")
app.processEvents()
check("inmovilizar en la celda actual", s.freeze == (3, 2) and set(g.overlays) == {"top", "left", "corner"})
w.freeze(None)
app.processEvents()
check("movilizar", s.freeze is None and not g.overlays)
cw = g.columnWidth(0)
w.set_zoom(150)
app.processEvents()
check("zoom al 150 %", s.zoom == 150 and abs(g.columnWidth(0) - cw * 1.5) <= 2, (cw, g.columnWidth(0)))
check("la barra de estado enseña el zoom", w.zoom_label.text() == "150 %" and w.zoom_slider.value() == 150)
w.step_zoom(1)
check("acercar", s.zoom == 200)
w.set_zoom(100)
check("volver al 100 %", abs(g.columnWidth(0) - cw) <= 1)

# ------------------------------------------------------------------ guardar y volver a abrir
g.select_rect(1, 1, 4, 1)
w.set_zoom(120)
w.freeze("row")
g.go_to(1, 0)
w.toggle_filter()
TD.FilterPopup.allowed = lambda self: {"Feb", "Abr"}
answer(TD.FilterPopup, result=QDialog.Accepted)
w.filter_popup(g, 0, QPoint(10, 10))
path = os.path.join(OUT, "novedades.xlsx")
w._save_to(v, path)
from calculofacil import xlsxio  # noqa: E402
with open(path, "rb") as f:
    wb2, warns = xlsxio.read_xlsx(f.read())
t = wb2.sheets[0]
check("se guarda sin avisos", not warns, warns)
check("se guarda el gráfico", len(t.charts) == 1 and t.charts[0]["ref"] == (0, 0, 4, 2))
check("se guardan las reglas", len(t.cond) == 3, t.cond)
check("se guardan las listas", len(t.lists) == 2)
check("se guarda la nota", t.notes.get((0, 1)) == "Importe sin IVA")
check("se guarda el filtro", t.filter and t.filter["crit"] == {0: frozenset({"Feb", "Abr"})} and
      t.hidden_rows == frozenset({1, 3}), (t.filter, t.hidden_rows))
check("se guarda el zoom y lo inmovilizado", t.zoom == 120 and t.freeze == (1, 0))

# ------------------------------------------------------------------ OpenDocument (.ods)
print("OpenDocument")
from calculofacil import fileio, odsio  # noqa: E402
from calculofacil.numfmt import format_value  # noqa: E402
from dataclasses import replace  # noqa: E402
for canon, ods in (("=SUM(A1:A3)", "of:=SUM([.A1:.A3])"),
                   ("=IF($B$2>0,'Mi hoja'!C3,\"a;b\")", "of:=IF([.$B$2]>0;['Mi hoja'.C3];\"a;b\")"),
                   ("=SUM(Hoja2!A:A)", "of:=SUM([Hoja2.A$1:.A$1048576])"),
                   ("=AND(TRUE,FALSE)", "of:=AND(TRUE();FALSE())")):
    check(f"fórmula {canon} en .ods", odsio.formula_to_ods(canon) == ods, odsio.formula_to_ods(canon))
    check(f"fórmula {canon} desde .ods", odsio.formula_from_ods(ods) == canon, odsio.formula_from_ods(ods))
check("fórmula de LibreOffice con hoja absoluta", odsio.formula_from_ods("of:=[$Datos.B2]*2") == "=Datos!B2*2")
check("fórmula con prefijo de Excel", odsio.formula_from_ods("of:=COM.MICROSOFT.CONCAT([.A1];[.B1])")
      == "=CONCAT(A1,B1)")
w2 = MainWindow()
v2 = w2.new_book()
b2, s2 = v2.wb, v2.sheet
fmts = ["#,##0.00", '#,##0.00 "€"', "0%", "0.00%", "dd/mm/yyyy", "hh:mm", "dd/mm/yyyy hh:mm",
        "0.00E+00", "@", "#,##0;[Red]-#,##0", 'd "de" mmmm "de" yyyy', "[h]:mm"]
for i, f in enumerate(fmts):
    b2.set_input(s2, i, 0, "46096,5" if "h" in f or "d" in f else "1234,5")
    b2.style_range(s2, (i, 0, i, 0), lambda st, f=f: replace(st, fmt=f))
b2.set_input(s2, 0, 1, "=A1*2")
b2.set_input(s2, 1, 1, "Texto  con dos espacios")
b2.set_input(s2, 2, 1, "=SUMA(A1:A2)")
s2.merges = [(14, 0, 14, 2)]
s2.col_widths = {0: 140}
s2.hidden_rows = frozenset({13})
s2.notes = {(0, 1): "Una nota"}
s2.freeze = (1, 0)
s2.zoom = 130
b2.set_input(s2, 14, 0, "Combinada")
data = odsio.write_ods(b2)
b3, warns3 = odsio.read_ods(data)
s3 = b3.sheets[0]
same = all(format_value(b2.value(s2, i, 0), fmts[i])[0] == format_value(b3.value(s3, i, 0), s3.cells[(i, 0)].style.fmt)[0]
           for i in range(len(fmts)))
check("formatos de número en .ods", same, [(fmts[i], s3.cells[(i, 0)].style.fmt) for i in range(len(fmts))])
check("fórmulas en .ods", s3.cells[(0, 1)].formula == "=A1*2" and b3.value(s3, 2, 1) == b2.value(s2, 2, 1))
check("texto con espacios en .ods", b3.value(s3, 1, 1) == "Texto  con dos espacios")
check("combinada, ancho, oculta, nota", s3.merges == [(14, 0, 14, 2)] and s3.col_widths.get(0) == 140
      and s3.hidden_rows == frozenset({13}) and s3.notes == {(0, 1): "Una nota"},
      (s3.merges, s3.col_widths, s3.hidden_rows, s3.notes))
check("inmovilizar y zoom en .ods", s3.freeze == (1, 0) and s3.zoom == 130 and not warns3, (s3.freeze, s3.zoom, warns3))
import zipfile, io  # noqa: E401,E402
with zipfile.ZipFile(io.BytesIO(data)) as z:
    check("mimetype el primero y sin comprimir", z.namelist()[0] == "mimetype"
          and z.infolist()[0].compress_type == zipfile.ZIP_STORED)
pods = os.path.join(OUT, "libro.ods")
check("guardar .ods sin gráficos no pregunta", w2._save_to(v2, pods) and os.path.exists(pods))
check("abrir .ods desde la ventana", w2.open_path(pods) is not None)
b2.mark_saved()
for vv in w2.views():
    vv.wb.mark_saved()
w2.close()
# el libro con gráficos y filtros avisa antes de guardar en .ods
boxes.clear()
v.path = os.path.join(OUT, "novedades.ods")
QMessageBox.exec = lambda self: boxes.append(self.text()) or 0
check("aviso al guardar en .ods lo que no cabe", w.save() is False and boxes
      and "gráficos" in boxes[-1] and not os.path.exists(v.path), boxes[-1:] if boxes else boxes)
check("lo que pierde el .ods", odsio.lost_on_save(wb) == ["filtros", "formato condicional", "gráficos",
                                                         "listas desplegables"], odsio.lost_on_save(wb))
check("filtro de abrir con .ods", "*.ods" in fileio.OPEN_FILTER and any("*.ods" in f for f in fileio.SAVE_FILTERS))

g.grab().save(os.path.join(OUT, "novedades.png"))
wb.mark_saved()
w.close()
print()
print("TODO OK" if not fails else f"FALLOS: {len(fails)}: " + "; ".join(fails))
sys.exit(1 if fails else 0)
