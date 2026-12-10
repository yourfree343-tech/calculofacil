"""Prueba automática de CálculoFácil, sin pantalla.

Uso:  set PYTHONIOENCODING=utf-8 & .venv\\Scripts\\python tests\\prueba_auto.py <carpeta_temporal>
Termina con «TODO OK» si todo va bien.
"""
import os
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

OUT = os.path.abspath(sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, "tests", "_salida"))
os.makedirs(OUT, exist_ok=True)
os.environ["CALCULOFACIL_INI"] = os.path.join(OUT, "ajustes.ini")
os.environ["LOCALAPPDATA"] = OUT          # la recuperación va a la carpeta de pruebas

from PySide6.QtCore import Qt  # noqa: E402
from PySide6.QtGui import QColor  # noqa: E402
from PySide6.QtTest import QTest  # noqa: E402
from PySide6.QtWidgets import QApplication, QMessageBox  # noqa: E402

app = QApplication(sys.argv)
from calculofacil import fileio, theme, xlsxio  # noqa: E402
from calculofacil.functions import Err  # noqa: E402
from calculofacil.main_window import MainWindow, recovery_dir  # noqa: E402

theme.install_spanish(app)
theme.apply(app, "light")
fails = []
boxes = []
# los avisos no se abren (no hay nadie para pulsar): se apuntan
QMessageBox.exec = lambda self: boxes.append(self.text()) or 0
QMessageBox.information = staticmethod(lambda *a, **k: boxes.append(a[2] if len(a) > 2 else "") or 0)
QMessageBox.warning = staticmethod(lambda *a, **k: boxes.append(a[2] if len(a) > 2 else "") or 0)


def check(name, ok, extra=""):
    print(("  ok  " if ok else "FALLO ") + name + (f"  ({extra})" if extra else ""))
    if not ok:
        fails.append(name)


w = MainWindow()
w.settings.setValue("update/auto", False)
w.resize(1300, 900)
w.show()
app.processEvents()

# ------------------------------------------------------------------ libro nuevo y escribir con el teclado
v = w.new_book()
wb, s, g = v.wb, v.sheet, v.grid
check("libro nuevo sin cambios", not wb.dirty)
g.setFocus()
g.go_to(0, 0)


def type_cell(text):
    if app.activeWindow() is not w:      # sin pantalla, cerrar un cuadro no devuelve la ventana activa
        app.setActiveWindow(w) if hasattr(app, "setActiveWindow") else w.activateWindow()
        app.processEvents()
    w.grid.setFocus()
    QTest.keyClicks(w.grid, text[0])
    app.processEvents()
    ed = w.grid.point_target
    if len(text) > 1:
        QTest.keyClicks(ed, text[1:])
    QTest.keyClick(ed, Qt.Key_Return)
    app.processEvents()


for t in ("Producto", "Pan", "Leche", "Huevos"):
    type_cell(t)
g.go_to(0, 1)
for t in ("Precio", "1,20", "0,95", "2,5"):
    type_cell(t)
check("Intro baja a la fila siguiente", g.current() == (4, 1), g.current())
check("número con coma decimal", wb.value(s, 2, 1) == 0.95, wb.value(s, 2, 1))
check("texto", wb.value(s, 3, 0) == "Huevos")
check("libro modificado", wb.dirty)
check("● en la pestaña", w.tabs.tabText(0).startswith("●"))

# autosuma debajo de los precios
g.go_to(4, 1)
w.autosum()
app.processEvents()
ed = app.focusWidget()
check("autosuma propone el rango de arriba", getattr(ed, "text", lambda: "")() == "=SUMA(B2:B4)",
      getattr(ed, "text", lambda: "")())
QTest.keyClick(ed, Qt.Key_Return)
app.processEvents()
check("autosuma calcula", abs(wb.value(s, 4, 1) - 4.65) < 1e-9, wb.value(s, 4, 1))
check("barra de fórmulas muestra la fórmula en español",
      (g.go_to(4, 1), app.processEvents(), w.formula_bar.text())[2] == "=SUMA(B2:B4)", w.formula_bar.text())
check("cuadro de nombre", w.name_box.text() == "B5", w.name_box.text())

# paréntesis sin cerrar: se cierran solos
g.go_to(5, 1)
type_cell("=MAX(B2:B4")
check("paréntesis que faltan se cierran", wb.input_text(s, 5, 1) == "=MAX(B2:B4)", wb.input_text(s, 5, 1))

# fórmula mal escrita: aviso y la celda se reabre con lo escrito
boxes.clear()
g.go_to(6, 1)
type_cell("=SUMA(B2;;)+")
app.processEvents()
check("aviso de fórmula incorrecta", any("problema" in b for b in boxes), boxes)
ed = app.focusWidget()
check("la celda se reabre con la fórmula", getattr(ed, "text", lambda: "")() == "=SUMA(B2;;)+",
      getattr(ed, "text", lambda: "")())
QTest.keyClick(ed, Qt.Key_Escape)
app.processEvents()
check("Esc deja la celda vacía", (6, 1) not in s.cells)

# ------------------------------------------------------------------ barra de fórmulas
g.go_to(7, 1)
app.processEvents()
bar = w.formula_bar
bar.setFocus()
QTest.keyClicks(bar, "=B2*2")
QTest.keyClick(bar, Qt.Key_Return)
app.processEvents()
check("escribir en la barra de fórmulas", wb.value(s, 7, 1) == 2.4, wb.value(s, 7, 1))
check("tras Intro en la barra se baja", g.current() == (8, 1), g.current())

# ------------------------------------------------------------------ formato
g.select_rect(0, 0, 0, 1)
w.set_style(bold=True)
check("negrita en la cabecera", s.cells[(0, 0)].style.bold and s.cells[(0, 1)].style.bold)
g.go_to(0, 0)
app.processEvents()
check("el botón negrita se marca", w.a_bold.isChecked())
g.select_rect(1, 1, 4, 1)
w.set_style(fmt='#,##0.00 "€"')
check("formato moneda", g.model().view(1, 1).text == "1,20 €", g.model().view(1, 1).text)
w.step_decimals(1)
check("aumentar decimales", g.model().view(1, 1).text == "1,200 €", g.model().view(1, 1).text)
w.step_decimals(-1)
w.apply_fill(QColor("#ffff00"))
check("relleno", s.cells[(1, 1)].style.fill == "#ffff00")
w.borders("outline")
check("borde exterior", s.cells[(1, 1)].style.borders[0] is not None and s.cells[(2, 1)].style.borders[0] is None)
n_undo = len(wb.undo_stack)
w.undo()
check("deshacer el borde", s.cells[(1, 1)].style.borders[0] is None and len(wb.undo_stack) == n_undo - 1)
w.redo()
check("rehacer el borde", s.cells[(1, 1)].style.borders[0] is not None)

# ------------------------------------------------------------------ copiar y pegar
g.select_rect(1, 0, 3, 1)
w.copy()
check("texto copiado al portapapeles en columnas", app.clipboard().text().split("\r\n")[0] == "Pan\t1,20 €",
      repr(app.clipboard().text()[:30]))
g.go_to(10, 0)
w.paste()
check("pegar bloque", wb.value(s, 10, 0) == "Pan" and wb.value(s, 12, 1) == 2.5)
check("pegar conserva formato", s.cells[(10, 1)].style.fill == "#ffff00")
g.go_to(4, 1)
w.copy()
g.go_to(4, 2)
w.paste()
check("pegar fórmula ajusta la referencia", wb.input_text(s, 4, 2) == "=SUMA(C2:C4)", wb.input_text(s, 4, 2))
w.undo()
# pegar solo valores
g.go_to(4, 1)
w.copy()
g.go_to(14, 3)
w.paste("values")
check("pegar solo valores", s.cells[(14, 3)].formula is None and abs(wb.value(s, 14, 3) - 4.65) < 1e-9)
# texto de otro programa
app.clipboard().setText("Uno\t1,5\r\nDos\t=B1&\"x\"\r\n")
w.clip = None
g.go_to(20, 0)
w.paste()
check("pegar texto de otro programa", wb.value(s, 20, 0) == "Uno" and wb.value(s, 20, 1) == 1.5)
check("pegar fórmula de otro programa", wb.value(s, 21, 1) == "Preciox", wb.value(s, 21, 1))
# cortar y pegar mueve
g.select_rect(20, 0, 21, 1)
w.copy(cut=True)
g.go_to(25, 0)
w.paste()
check("cortar y pegar mueve", (20, 0) not in s.cells and wb.value(s, 25, 0) == "Uno")
w.clear("all")
g.select_rect(25, 0, 26, 1)
w.clear("all")
g.select_rect(10, 0, 14, 3)
w.clear("all")
check("borrar todo", not any(10 <= r <= 14 for (r, c) in s.cells))

# ------------------------------------------------------------------ rellenar
g.go_to(30, 0)
type_cell("enero")
w.grid.fillRequested.emit((30, 0, 30, 0), (30, 0, 33, 0))
check("serie de meses", [wb.value(s, r, 0) for r in range(30, 34)] == ["enero", "febrero", "marzo", "abril"])
g.select_rect(30, 0, 33, 0)
w.clear("all")

# ------------------------------------------------------------------ filas y columnas
g.select_rect(2, 0, 2, 0)
w.insert_cells(0, 1)
check("insertar fila", wb.value(s, 3, 0) == "Leche" and wb.input_text(s, 5, 1) == "=SUMA(B2:B5)",
      wb.input_text(s, 5, 1))
w.insert_cells(0, -1)
check("eliminar fila", wb.value(s, 2, 0) == "Leche" and wb.input_text(s, 4, 1) == "=SUMA(B2:B4)")
g.go_to(0, 0)
w.insert_cells(1, 1)
check("insertar columna", wb.value(s, 0, 1) == "Producto" and wb.input_text(s, 4, 2) == "=SUMA(C2:C4)")
w.undo()
check("deshacer insertar columna", wb.value(s, 0, 0) == "Producto")

# ------------------------------------------------------------------ ordenar
g.select_rect(0, 0, 3, 1, current=(2, 1))
w.quick_sort(False)
check("ordenar de mayor a menor (con títulos)", [wb.value(s, r, 0) for r in range(0, 4)] ==
      ["Producto", "Huevos", "Pan", "Leche"], [wb.value(s, r, 0) for r in range(0, 4)])
check("la autosuma no entra en la ordenación", wb.input_text(s, 4, 1) == "=SUMA(B2:B4)")
w.undo()

# ------------------------------------------------------------------ combinar
g.select_rect(8, 3, 8, 5)
w.toggle_merge(True)
check("combinar celdas", (8, 3, 8, 5) in s.merges and g.columnSpan(8, 3) == 3)
g.go_to(8, 3)
w.toggle_merge(False)
check("separar celdas", not s.merges and g.columnSpan(8, 3) == 1)

# ------------------------------------------------------------------ hojas
w.wb.add_sheet(index=1)
app.processEvents()
check("hoja nueva", wb.names() == ["Hoja1", "Hoja2"] and v.tabbar.count() == 2 and wb.active == 1)
g2 = w.grid
g2.go_to(0, 0)
g2.setFocus()
QTest.keyClicks(g2, "=")
app.processEvents()
QTest.keyClicks(app.focusWidget(), "Hoja1!B5*2")
QTest.keyClick(app.focusWidget(), Qt.Key_Return)
app.processEvents()
check("fórmula con otra hoja", abs(wb.value(wb.sheets[1], 0, 0) - 9.3) < 1e-9, wb.value(wb.sheets[1], 0, 0))
wb.rename_sheet(0, "Compra semana")
app.processEvents()
check("cambiar nombre actualiza fórmulas", wb.input_text(wb.sheets[1], 0, 0) == "='Compra semana'!B5*2",
      wb.input_text(wb.sheets[1], 0, 0))
check("pestaña renombrada", v.tabbar.tabText(0) == "Compra semana")
check("nombre de hoja no válido", w._valid_sheet_name("a:b", 1) is not None and
      w._valid_sheet_name("compra SEMANA", 1) is not None and w._valid_sheet_name("Otra", 1) is None)
wb.duplicate_sheet(1)
app.processEvents()
check("duplicar hoja", wb.names()[2] == "Hoja2 (2)" and v.tabbar.count() == 3)
wb.remove_sheet(2)
app.processEvents()
check("eliminar hoja", v.tabbar.count() == 2)
v.tabbar.setCurrentIndex(0)
app.processEvents()
check("cambiar de hoja", w.sheet is s and w.grid is g)

# ------------------------------------------------------------------ buscar y reemplazar
w.show_find(True)
d = w.find_dlg
d.find.setText("leche")
g.go_to(0, 0)
check("buscar", w.find_next() and g.current() == (2, 0), g.current())
d.repl.setText("Leche entera")
w.replace_one()
check("reemplazar", wb.value(s, 2, 0) == "Leche entera")
d.find.setText("e")
d.repl.setText("E")
d.case.setChecked(True)
w.replace_all()
check("reemplazar todo", wb.value(s, 1, 0) == "Pan" and wb.value(s, 3, 0) == "HuEvos", wb.value(s, 3, 0))
w.undo()
check("deshacer reemplazar todo de una vez", wb.value(s, 3, 0) == "Huevos")
d.close()
w.activateWindow()
app.processEvents()

# ------------------------------------------------------------------ estadísticas de la selección
g.select_rect(1, 1, 3, 1)
w._update_stats()
check("suma en la barra de estado", "Suma: 4,65" in w.status_stats.text(), w.status_stats.text())

# ------------------------------------------------------------------ guardar, abrir y comprobar
p_xlsx = os.path.join(OUT, "prueba.xlsx")
check("guardar .xlsx", w._save_to(v, p_xlsx) and not wb.dirty)
v.path, v.name = p_xlsx, "prueba.xlsx"
wb2, warns = fileio.open_file(p_xlsx)
s2 = wb2.sheet("Compra semana")
check("abrir lo guardado", s2 is not None and not warns, warns)
check("valores y fórmulas tras abrir", wb2.value(s2, 1, 0) == "Pan" and abs(wb2.value(s2, 4, 1) - 4.65) < 1e-9
      and wb2.input_text(wb2.sheets[1], 0, 0) == "='Compra semana'!B5*2")
check("formato tras abrir", s2.cells[(1, 1)].style.fill == "#ffff00" and s2.cells[(0, 0)].style.bold)
p_csv = os.path.join(OUT, "prueba.csv")
fileio.save_file(wb, p_csv, 0)
txt = open(p_csv, encoding="utf-8-sig").read()
check("CSV con punto y coma y comas decimales", txt.splitlines()[1].startswith("Pan;1,20 €"), txt.splitlines()[1])
v2 = w.open_path(p_csv)
check("abrir CSV", v2 is not None and v2.wb.value(v2.sheet, 2, 0) == "Leche entera")
w.close_tab(w.tabs.indexOf(v2))
check("abrir el mismo libro dos veces no lo duplica", w.open_path(p_xlsx) is v)

# PDF
p_pdf = os.path.join(OUT, "prueba.pdf")
n = fileio.export_pdf(wb, s, p_pdf, title="prueba")
check("PDF", n == 1 and os.path.getsize(p_pdf) > 1000, n)

# archivo antiguo .xls
with open(os.path.join(OUT, "viejo.xls"), "wb") as f:
    f.write(b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + b"\0" * 100)
try:
    fileio.open_file(os.path.join(OUT, "viejo.xls"))
    check("aviso con .xls antiguo", False)
except fileio.OpenError as e:
    check("aviso con .xls antiguo", ".xlsx" in str(e))

# ------------------------------------------------------------------ errores en celdas
g.go_to(40, 0)
type_cell("=1/0")
check("error #¡DIV/0!", isinstance(wb.value(s, 40, 0), Err) and g.model().view(40, 0).text == "#¡DIV/0!",
      g.model().view(40, 0).text)
g.go_to(41, 0)
type_cell("=A42")
check("referencia circular", isinstance(wb.value(s, 41, 0), Err))

# ------------------------------------------------------------------ recuperación
w.autosave()
rec = os.path.join(recovery_dir(), v.rid + ".xlsx")
check("copia de recuperación", os.path.exists(rec))
wb3, _w = xlsxio.read_xlsx(open(rec, "rb").read())
check("la copia tiene el cambio", wb3.sheet("Compra semana").cells.get((41, 0)) is not None)
w._save_to(v, p_xlsx)
check("al guardar se borra la copia", not os.path.exists(rec))

# ------------------------------------------------------------------ tema oscuro y cerrar
w.apply_theme("dark")
w.apply_theme("light")
for vv in w.views():
    vv.wb.mark_saved()
w.close()
check("ventana cerrada", not w.isVisible())
check("sin copias de recuperación al cerrar", not any(f.endswith(".xlsx") for f in os.listdir(recovery_dir()))
      if os.path.isdir(recovery_dir()) else True)

print()
if fails:
    print(f"FALLOS: {len(fails)}")
    for f in fails:
        print("  - " + f)
    sys.exit(1)
print("TODO OK")
sys.exit(0)
