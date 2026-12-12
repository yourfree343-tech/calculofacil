![CálculoFácil](docs/banner.png)

# CálculoFácil

Hojas de cálculo para Windows 10 y 11, de **Agencia Daga**. Abre y guarda libros de Excel (.xlsx) y de LibreOffice (.ods).

![CálculoFácil en tema claro](docs/captura.png)

## Instalar
1. Descarga `CalculoFacil-<versión>-instalador.exe` de la página de [versiones](../../releases/latest).
2. Ábrelo. Si Windows muestra «Windows protegió su PC», pulsa **Más información > Ejecutar de todas formas**
   (el instalador no lleva firma de código).
3. Se instala para tu usuario, sin permisos de administrador.

El programa busca actualizaciones al iniciarse (se puede desactivar en el menú Ayuda).

## Qué hace
- **Cuadrícula como la de Excel:** Intro y Tab, F2, Ctrl + flechas, filas y columnas enteras, controlador de relleno
  (series de números, fechas, meses y días de la semana), anchos y altos con el ratón, celdas combinadas.
- **Fórmulas en español** (`=SUMA(A1:A10)`, `=SI(B2>100;"Sí";"No")`, `=BUSCARV(...)`), con más de 150 funciones:
  matemáticas, estadística, texto, fechas, búsqueda, lógicas y finanzas. Para meter una referencia basta con hacer
  clic en la celda mientras escribes la fórmula. También entiende los nombres en inglés.
- **Formato:** fuente, tamaño, negrita, cursiva, subrayado, color, relleno, bordes, alineación, ajustar texto,
  moneda, porcentaje, fechas y decimales.
- **Hojas:** añadir, renombrar, duplicar, mover, eliminar y color de la pestaña.
- Insertar y eliminar filas y columnas, ocultarlas, ordenar, buscar y reemplazar, pegado especial (solo valores,
  fórmulas o formato), autosuma, y suma, promedio y recuento de lo que seleccionas.
- **Gráficos** (columnas, barras, líneas, áreas y circulares) que cambian solos con los datos.
- **Formato condicional** (resaltar valores, duplicados, los N mayores, escalas de colores y barras de datos),
  **filtros**, **listas desplegables** y **notas** en las celdas.
- **Inmovilizar** filas y columnas, **zoom**, quitar duplicados, texto en columnas y buscar objetivo.
- **Archivos:** abre y guarda Excel (.xlsx), OpenDocument (.ods, el de LibreOffice) y CSV; exporta a PDF e imprime.
  Lo que se guarda se abre en Excel, LibreOffice y Google Sheets.
- Copia automática cada minuto: si el programa o el equipo se cierran de golpe, ofrece recuperar el libro.
- Varios libros en pestañas, tema claro y oscuro:

![CálculoFácil en tema oscuro](docs/captura_oscuro.png)

### Lo que todavía no hace
Imágenes, tablas dinámicas, tablas con formato, macros, gráficos con datos de otra hoja y hojas .xls. En .ods no lee
ni guarda gráficos, formato condicional, listas ni filtros (en .xlsx sí). Si un libro tiene algo que no lee,
CálculoFácil lo avisa al abrirlo.

## Desarrollo
Python 3.11 + PySide6 + openpyxl.

```
py -3.11 -m venv .venv
.venv\Scripts\pip install pyside6 openpyxl truststore pyinstaller pillow
.venv\Scripts\python main.py
```

- Compilar el programa y el instalador: `.venv\Scripts\python build.py` (necesita Inno Setup 6:
  `winget install JRSoftware.InnoSetup`).
- Pruebas: `.venv\Scripts\python tests\prueba_auto.py <carpeta>` y `tests\prueba_novedades.py <carpeta>` (las dos
  deben terminar con `TODO OK`).

### Publicar una versión nueva
1. Sube `__version__` en `calculofacil/__init__.py` y añade sus novedades en `NOVEDADES.md`.
2. `.venv\Scripts\python build.py`
3. Haz commit y push.
4. `.venv\Scripts\python publicar.py`: crea la versión en GitHub con el instalador.

© 2026 Agencia Daga
