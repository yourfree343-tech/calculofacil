import os
import sys

from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication


def diagnostico(out):
    """Comprueba el programa empaquetado (XLSX, CSV, fórmulas, PDF) y escribe el resultado en un archivo."""
    import tempfile
    import traceback
    lines = []
    try:
        from PySide6.QtGui import QGuiApplication
        _app = QGuiApplication.instance() or QGuiApplication([])
        from calculofacil import __version__, fileio
        lines.append(f"Versión {__version__} ({_app.platformName()})")
        wb = fileio.new_workbook()
        s = wb.sheets[0]
        for r, (t, v) in enumerate([("Canción", "10"), ("Pingüino", "2,5"), ("Fecha", "10/12/2026")]):
            wb.set_input(s, r, 0, t)
            wb.set_input(s, r, 1, v)
        wb.set_input(s, 3, 1, "=SUMA(B1:B2)*2")
        wb.set_input(s, 4, 1, '=TEXTO(B3;"dd/mm/aaaa")')
        wb.set_input(s, 5, 1, '=BUSCARV("Pingüino";A1:B3;2;FALSO)')
        res = [wb.value(s, r, 1) for r in (3, 4, 5)]
        lines.append(f"Fórmulas: {res} (esperado [25.0, '10/12/2026', 2.5])")
        folder = tempfile.mkdtemp()
        for ext in (".xlsx", ".ods", ".csv"):
            pth = os.path.join(folder, "diag" + ext)
            fileio.save_file(wb, pth)
            wb2, w = fileio.open_file(pth)
            s2 = wb2.sheets[0]
            lines.append(f"{ext}: {os.path.getsize(pth)} bytes, A2={wb2.value(s2, 1, 0)!r}, "
                         f"B4={wb2.value(s2, 3, 1)!r}, avisos={w}")
            os.remove(pth)
        from calculofacil import extras as X
        s.charts = [{"kind": "col", "title": "Prueba", "ref": (0, 0, 2, 1), "anchor": (0, 3), "w": 400, "h": 240}]
        X.add_rule(wb, s, {"rect": (0, 1, 2, 1), "kind": "gt", "v1": "5", "fill": "#ffc7ce"})
        X.set_list(wb, s, (8, 0, 8, 0), ["Sí", "No"])
        X.set_note(wb, s, 0, 0, "Nota")
        X.set_filter(wb, s, (0, 0, 2, 1))
        pth = os.path.join(folder, "extras.xlsx")
        fileio.save_file(wb, pth)
        wb3, w3 = fileio.open_file(pth)
        s3 = wb3.sheets[0]
        lines.append(f"Gráficos, reglas, listas, notas y filtro: {len(s3.charts)} {len(s3.cond)} {len(s3.lists)} "
                     f"{len(s3.notes)} {bool(s3.filter)} (esperado 1 1 1 1 True), avisos={w3}")
        os.remove(pth)
        pdf = os.path.join(folder, "diag.pdf")
        n = fileio.export_pdf(wb, s, pdf)
        lines.append(f"PDF: {n} página(s), {os.path.getsize(pdf)} bytes")
        os.remove(pdf)
        os.rmdir(folder)
    except Exception:
        lines.append("ERROR " + traceback.format_exc())
    with open(out, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


def main():
    if len(sys.argv) == 3 and sys.argv[1] == "--diagnostico":   # app sin consola: escribe en un archivo
        diagnostico(sys.argv[2])
        return
    try:  # icono propio en la barra de tareas
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("CalculoFacil.App")
    except Exception:
        pass
    app = QApplication(sys.argv)
    from calculofacil import APP_NAME, SETTINGS, __publisher__, __version__, theme
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(__version__)
    app.setOrganizationName(__publisher__)
    theme.install_spanish(app)
    theme.apply(app, QSettings(*SETTINGS).value("theme", "system"))
    from calculofacil.main_window import MainWindow
    w = MainWindow()
    w.show()
    for a in sys.argv[1:]:
        if os.path.isfile(a):
            w.open_path(a)
    sys.exit(app.exec())


def _log_errors():
    """El .exe no tiene consola: los fallos se guardan en %TEMP%\\CalculoFacil-error.txt."""
    import faulthandler
    import tempfile
    path = os.path.join(tempfile.gettempdir(), "CalculoFacil-error.txt")
    f = open(path, "w", encoding="utf-8")
    faulthandler.enable(f)

    def hook(t, v, tb):
        import traceback
        traceback.print_exception(t, v, tb, file=f)
        f.flush()
        sys.__excepthook__(t, v, tb)
    sys.excepthook = hook


if __name__ == "__main__":
    if getattr(sys, "frozen", False):
        _log_errors()
    main()
