# CálculoFácil

Hojas de cálculo para Windows, al estilo de Excel. Editor: Agencia Daga (no poner nombres de personas en la app).
Hermano de PDFácil (`..\editor-pdf`), FotoFácil (`..\fotofacil`) y TextoFácil (`..\textofacil`): misma base (tema,
iconos, actualizador, instalador). Toda la interfaz va en español. Python 3.11 + PySide6 + openpyxl.

## Comandos
- Ejecutar: `.venv\Scripts\python main.py [libro]`
- Compilar: `.venv\Scripts\python build.py` → `dist\CalculoFacil\CalculoFacil.exe` y `dist\CalculoFacil-<versión>-instalador.exe`.
- Pruebas: `tests\prueba_auto.py <carpeta>` (sin pantalla; `PYTHONIOENCODING=utf-8`). Debe terminar con `TODO OK`.
  Usa `CALCULOFACIL_INI` (ajustes) y cambia `LOCALAPPDATA` (recuperación) para no tocar lo real.
- Las capturas en modo offscreen salen sin letras: para ver la interfaz real abre la ventana y usa `grab()`.
- Diagnóstico del .exe: `dist\CalculoFacil\CalculoFacil.exe --diagnostico salida.txt` (fórmulas, XLSX, CSV, PDF).
- El .exe guarda los fallos en `%TEMP%\CalculoFacil-error.txt`.
- Excel está instalado en este PC: para comprobar un .xlsx de verdad se puede abrir por COM (`Excel.Application`).

## Estructura (`calculofacil/`)
- `formula.py`: referencias (`Ref`), tokenizador y analizador (AST), traducción español ↔ inglés, mover referencias
  al copiar o insertar filas/columnas, renombrar hojas.
- `functions.py`: las funciones (`FUNCS`, nombres en `NAMES`, ayuda en `HELP`), errores (`Err`, `ERR_ES`), criterios.
- `numfmt.py`: interpretar lo que se escribe (`parse_input`) y formatos de número de Excel (`format_value`).
- `workbook.py`: `Style`, `Cell` (inmutables), `Sheet`, `Workbook` (cálculo perezoso con caché, deshacer por
  transacciones `begin/put/set_attr/commit`, editar, rellenar, insertar, ordenar, hojas, buscar).
- `xlsxio.py` (leer y escribir .xlsx con openpyxl), `fileio.py` (abrir/guardar, CSV, PDF e impresión).
- `grid.py`: `SheetModel`, `CellDelegate` (pinta celdas, texto desbordado, bordes), `GridView`, `CellEditor`,
  `PointMixin` (señalar celdas con el ratón al escribir una fórmula).
- `main_window.py` (ventana, barra de fórmulas, hojas, portapapeles, recuperación en
  `%LOCALAPPDATA%\CalculoFacil\recuperacion`), `dialogs.py`.
- `theme.py` (acento verde), `icons.py`, `updater.py`: de la base común.

## Reglas del núcleo (no las rompas)
- Las fórmulas se guardan **canónicas** (nombres en inglés, «,» separador, «.» decimal, como en el xlsx) y se
  muestran en español (`F.to_local`). Lo que escribe el usuario pasa por `F.to_canonical`.
- Toda modificación del libro va dentro de `wb.begin(...)` / `wb.commit(...)` (si no, no se puede deshacer y la
  caché no se borra). Las transacciones se pueden anidar.
- Fechas: número de serie de Excel (base 1899-12-30).
- Al guardar se escribe `fullCalcOnLoad` y sin valores en caché: Excel recalcula al abrir.
- PySide6 6.12: compara enumeraciones con su enumeración (nunca con 0).
- La reconstrucción de las pestañas de hojas (`BookView.rebuild`) no debe quitar el foco a un editor abierto.
- Actualizaciones: la comprobación va en un hilo de Python daemon (con QThread, cerrar mientras buscaba
  hacía que Windows matara el proceso con 0xC0000409).

## Publicación
- Repositorio previsto: https://github.com/yourfree343-tech/calculofacil (`GITHUB_REPO` en `__init__.py`).
- No cambiar: el AppId del instalador, `QSettings("CalculoFacil", "CalculoFacil")` y el ProgId `CalculoFacil.Hoja`.
- Commits firmados como «Agencia Daga» con el correo noreply de GitHub (como en PDFácil). Sin datos personales.
