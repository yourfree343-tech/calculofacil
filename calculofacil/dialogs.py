"""Cuadros de diálogo: formato de número, ordenar, buscar y reemplazar, insertar función, tamaño y PDF."""
from PySide6.QtCore import Qt, Signal
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QDialogButtonBox, QDoubleSpinBox, QFormLayout,
                               QHBoxLayout, QLabel, QLineEdit, QListWidget, QPushButton, QRadioButton, QSpinBox,
                               QVBoxLayout)

from . import formula as F
from .functions import EN_TO_ES, HELP, NAMES
from .numfmt import format_value


def _buttons(dlg, ok_text="Aceptar"):
    bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
    bb.button(QDialogButtonBox.Ok).setText(ok_text)
    bb.button(QDialogButtonBox.Cancel).setText("Cancelar")
    bb.accepted.connect(dlg.accept)
    bb.rejected.connect(dlg.reject)
    return bb


# ================================================================ formato de número
CATEGORIES = ["General", "Número", "Moneda", "Porcentaje", "Fecha", "Hora", "Fecha y hora", "Fracción decimal (científica)",
              "Texto", "Personalizado"]
DATE_FORMATS = ["dd/mm/yyyy", "d/m/yyyy", "dd/mm/yy", "d \"de\" mmmm \"de\" yyyy", "dddd, d \"de\" mmmm \"de\" yyyy",
                "d-mmm", "mmm-yy", "mmmm yyyy", "yyyy-mm-dd"]
TIME_FORMATS = ["hh:mm", "hh:mm:ss", "h:mm AM/PM", "[h]:mm"]
CURRENCIES = [("€ (euro)", ' "€"', True), ("$ (dólar)", '"$"', False), ("£ (libra)", '"£"', False)]


def build_format(cat, decimals=2, thousands=True, negative_red=False, currency=0, date_i=0, time_i=0):
    dec = ("." + "0" * decimals) if decimals > 0 else ""
    if cat == "General":
        return "General"
    if cat == "Número":
        base = ("#,##0" if thousands else "0") + dec
        return base + (";[Red]-" + base if negative_red else "")
    if cat == "Moneda":
        sym, after = CURRENCIES[currency][1], CURRENCIES[currency][2]
        base = ("#,##0" + dec + sym) if after else (sym + "#,##0" + dec)
        return base + (";[Red]-" + base if negative_red else "")
    if cat == "Porcentaje":
        return "0" + dec + "%"
    if cat == "Fecha":
        return DATE_FORMATS[date_i]
    if cat == "Hora":
        return TIME_FORMATS[time_i]
    if cat == "Fecha y hora":
        return "dd/mm/yyyy hh:mm"
    if cat.startswith("Fracción"):
        return "0" + dec + "E+00"
    if cat == "Texto":
        return "@"
    return "General"


def category_of(fmt):
    from .numfmt import is_date_format
    if not fmt or fmt == "General":
        return "General"
    if fmt == "@":
        return "Texto"
    if is_date_format(fmt):
        has_d = any(ch in fmt.lower() for ch in "dy")
        has_t = "h" in fmt.lower() or "s" in fmt.lower()
        return "Fecha y hora" if has_d and has_t else "Hora" if has_t else "Fecha"
    if "%" in fmt:
        return "Porcentaje"
    if "€" in fmt or "$" in fmt or "£" in fmt:
        return "Moneda"
    if "E+" in fmt.upper():
        return "Fracción decimal (científica)"
    return "Número"


def decimals_of(fmt):
    sec = fmt.split(";")[0]
    if "." not in sec:
        return 0
    return sum(1 for ch in sec.split(".", 1)[1] if ch in "0#")


class NumberFormatDialog(QDialog):
    def __init__(self, parent, fmt, sample):
        super().__init__(parent)
        self.setWindowTitle("Formato de número")
        self.setMinimumWidth(560)
        self.sample = sample if isinstance(sample, float) else 1234.5678
        lay = QHBoxLayout(self)
        self.cats = QListWidget()
        self.cats.addItems(CATEGORIES)
        self.cats.setMaximumWidth(210)
        lay.addWidget(self.cats)
        right = QVBoxLayout()
        f = QFormLayout()
        self.preview = QLabel()
        self.preview.setObjectName("toolname")
        self.decimals = QSpinBox()
        self.decimals.setRange(0, 10)
        self.thousands = QCheckBox("Separador de miles (.)")
        self.red = QCheckBox("Negativos en rojo")
        self.currency = QComboBox()
        self.currency.addItems([c[0] for c in CURRENCIES])
        self.date = QComboBox()
        self.time = QComboBox()
        self.custom = QLineEdit()
        f.addRow("Ejemplo", self.preview)
        f.addRow("Decimales", self.decimals)
        f.addRow("", self.thousands)
        f.addRow("", self.red)
        f.addRow("Símbolo", self.currency)
        f.addRow("Tipo", self.date)
        f.addRow("Tipo ", self.time)
        f.addRow("Código", self.custom)
        right.addLayout(f)
        hint = QLabel("El código es el de Excel en inglés: «#,##0.00» (punto decimal y coma de miles). "
                      "Aquí se muestra a la española.")
        hint.setWordWrap(True)
        hint.setObjectName("muted")
        right.addWidget(hint)
        right.addStretch()
        right.addWidget(_buttons(self))
        lay.addLayout(right, 1)
        self.rows = {w: f.labelForField(w) for w in (self.decimals, self.thousands, self.red, self.currency,
                                                       self.date, self.time, self.custom)}
        self._lock = True
        cat = category_of(fmt)
        self.cats.setCurrentRow(CATEGORIES.index(cat))
        self.decimals.setValue(decimals_of(fmt) if cat not in ("General", "Texto") else 2)
        self.thousands.setChecked("," in fmt.split(".")[0] or cat == "Moneda")
        self.red.setChecked("[Red]" in fmt)
        self.currency.setCurrentIndex(1 if "$" in fmt else 2 if "£" in fmt else 0)
        self._fill_examples()
        if cat == "Fecha" and fmt in DATE_FORMATS:
            self.date.setCurrentIndex(DATE_FORMATS.index(fmt))
        if cat == "Hora" and fmt in TIME_FORMATS:
            self.time.setCurrentIndex(TIME_FORMATS.index(fmt))
        self.custom.setText(fmt)
        self._lock = False
        for w in (self.decimals, self.thousands, self.red, self.currency, self.date, self.time):
            sig = getattr(w, "valueChanged", None) or getattr(w, "toggled", None) or w.currentIndexChanged
            sig.connect(self._update)
        self.cats.currentRowChanged.connect(self._update)
        self.custom.textEdited.connect(self._custom_edited)
        self._update()

    def _fill_examples(self):
        d = 46366.6      # 10/12/2026 14:24
        for f in DATE_FORMATS:
            self.date.addItem(format_value(d, f)[0])
        for f in TIME_FORMATS:
            self.time.addItem(format_value(d, f)[0])

    def _show(self, *widgets):
        for w, lab in self.rows.items():
            vis = w in widgets
            w.setVisible(vis)
            if lab:
                lab.setVisible(vis)

    def _update(self, *_):
        if self._lock:
            return
        cat = CATEGORIES[self.cats.currentRow()]
        vis = {"Número": (self.decimals, self.thousands, self.red), "Moneda": (self.decimals, self.currency, self.red),
               "Porcentaje": (self.decimals,), "Fecha": (self.date,), "Hora": (self.time,),
               "Fracción decimal (científica)": (self.decimals,), "Personalizado": (self.custom,)}.get(cat, ())
        self._show(*vis)
        if cat != "Personalizado":
            self.custom.setText(self.result())
        self._preview()

    def _custom_edited(self, _t):
        self._preview()

    def _preview(self):
        fmt = self.result()
        cat = CATEGORIES[self.cats.currentRow()]
        v = 46366.6 if cat in ("Fecha", "Hora", "Fecha y hora") else self.sample
        if cat == "Texto":
            self.preview.setText("Lo que escribas se guarda como texto")
            return
        text, color = format_value(v, fmt)
        self.preview.setText(text)
        self.preview.setStyleSheet(f"color: {color};" if color else "")

    def result(self):
        cat = CATEGORIES[self.cats.currentRow()]
        if cat == "Personalizado":
            return self.custom.text().strip() or "General"
        return build_format(cat, self.decimals.value(), self.thousands.isChecked(), self.red.isChecked(),
                            self.currency.currentIndex(), self.date.currentIndex(), self.time.currentIndex())


# ================================================================ ordenar
class SortDialog(QDialog):
    def __init__(self, parent, cols, headers, has_header):
        """cols: índices de columna; headers: nombre de cada una (texto de la primera fila o «Columna X»)."""
        super().__init__(parent)
        self.setWindowTitle("Ordenar")
        f = QFormLayout(self)
        self.cols = cols
        self.header = QCheckBox("La primera fila son los títulos (no se ordena)")
        self.header.setChecked(has_header)
        self.keys = []
        for i, lab in enumerate(("Ordenar por", "Luego por", "Luego por")):
            row = QHBoxLayout()
            box = QComboBox()
            if i:
                box.addItem("(nada)", None)
            for c, h in zip(cols, headers):
                box.addItem(h, c)
            order = QComboBox()
            order.addItems(["De menor a mayor (A → Z)", "De mayor a menor (Z → A)"])
            row.addWidget(box, 1)
            row.addWidget(order)
            f.addRow(lab, row)
            self.keys.append((box, order))
        self.headers_all = headers
        f.addRow("", self.header)
        f.addRow(_buttons(self, "Ordenar"))

    def result(self):
        out = []
        for box, order in self.keys:
            c = box.currentData()
            if c is not None:
                out.append((c, order.currentIndex() == 0))
        return out


# ================================================================ buscar y reemplazar
class FindDialog(QDialog):
    """No modal: se puede seguir trabajando con él abierto."""
    findNext = Signal()
    replaceOne = Signal()
    replaceAll = Signal()

    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("Buscar y reemplazar")
        self.setMinimumWidth(460)
        lay = QVBoxLayout(self)
        f = QFormLayout()
        self.find = QLineEdit()
        self.repl = QLineEdit()
        f.addRow("Buscar", self.find)
        f.addRow("Reemplazar por", self.repl)
        lay.addLayout(f)
        opts = QHBoxLayout()
        self.case = QCheckBox("Mayúsculas y minúsculas")
        self.whole = QCheckBox("Celda completa")
        self.all_sheets = QCheckBox("En todas las hojas")
        for w in (self.case, self.whole, self.all_sheets):
            opts.addWidget(w)
        opts.addStretch()
        lay.addLayout(opts)
        self.info = QLabel("")
        self.info.setObjectName("muted")
        lay.addWidget(self.info)
        row = QHBoxLayout()
        b_next = QPushButton("Buscar siguiente")
        b_next.setDefault(True)
        b_rep = QPushButton("Reemplazar")
        b_all = QPushButton("Reemplazar todo")
        for b in (b_next, b_rep, b_all):
            row.addWidget(b)
        lay.addLayout(row)
        b_next.clicked.connect(self.findNext)
        b_rep.clicked.connect(self.replaceOne)
        b_all.clicked.connect(self.replaceAll)
        self.find.returnPressed.connect(self.findNext)


# ================================================================ insertar función
GROUPS = [
    ("Más usadas", ["SUM", "AVERAGE", "COUNT", "MAX", "MIN", "IF", "SUMIF", "COUNTIF", "VLOOKUP", "XLOOKUP", "ROUND",
                    "IFERROR", "TODAY", "CONCATENATE", "TEXT"]),
    ("Matemáticas", ["SUM", "PRODUCT", "SUMPRODUCT", "SUMIF", "SUMIFS", "ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "TRUNC",
                     "ABS", "SQRT", "POWER", "MOD", "QUOTIENT", "CEILING", "FLOOR", "MROUND", "EVEN", "ODD", "SIGN",
                     "EXP", "LN", "LOG", "LOG10", "PI", "RAND", "RANDBETWEEN", "GCD", "LCM", "FACT", "SIN", "COS",
                     "TAN", "RADIANS", "DEGREES"]),
    ("Estadística", ["AVERAGE", "AVERAGEIF", "AVERAGEIFS", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "MAX",
                     "MAXIFS", "MIN", "MINIFS", "MEDIAN", "MODE", "STDEV", "STDEVP", "VAR", "VARP", "LARGE", "SMALL",
                     "RANK", "PERCENTILE", "QUARTILE"]),
    ("Lógicas", ["IF", "IFS", "IFERROR", "IFNA", "AND", "OR", "NOT", "XOR", "SWITCH", "CHOOSE", "TRUE", "FALSE"]),
    ("Texto", ["CONCATENATE", "CONCAT", "TEXTJOIN", "LEFT", "RIGHT", "MID", "LEN", "UPPER", "LOWER", "PROPER", "TRIM",
               "CLEAN", "SUBSTITUTE", "REPLACE", "FIND", "SEARCH", "REPT", "EXACT", "TEXT", "VALUE", "FIXED", "CHAR",
               "CODE", "T", "N"]),
    ("Fecha y hora", ["TODAY", "NOW", "DATE", "TIME", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "WEEKDAY",
                      "WEEKNUM", "EDATE", "EOMONTH", "DATEDIF", "DAYS", "NETWORKDAYS", "WORKDAY", "DATEVALUE"]),
    ("Búsqueda", ["VLOOKUP", "HLOOKUP", "XLOOKUP", "LOOKUP", "INDEX", "MATCH", "ROW", "COLUMN", "ROWS", "COLUMNS"]),
    ("Información", ["ISBLANK", "ISNUMBER", "ISTEXT", "ISERROR", "ISNA", "ISLOGICAL", "ISEVEN", "ISODD", "NA"]),
    ("Finanzas", ["PMT", "IPMT", "PPMT", "FV", "PV", "NPER", "RATE", "NPV"]),
]
DESCR = {
    "SUM": "Suma los números.", "AVERAGE": "Media de los números.", "COUNT": "Cuenta las celdas con números.",
    "COUNTA": "Cuenta las celdas que no están vacías.", "MAX": "El número más alto.", "MIN": "El número más bajo.",
    "IF": "Devuelve un valor si se cumple la condición y otro si no.", "SUMIF": "Suma las celdas que cumplen un criterio.",
    "COUNTIF": "Cuenta las celdas que cumplen un criterio.", "VLOOKUP": "Busca un valor en la primera columna de una tabla.",
    "XLOOKUP": "Busca un valor en un rango y devuelve el de otro.", "ROUND": "Redondea a los decimales indicados.",
    "IFERROR": "Si la fórmula da error, devuelve otro valor.", "TODAY": "La fecha de hoy.",
    "CONCATENATE": "Une textos.", "TEXT": "Da formato a un número como texto.", "DATE": "Crea una fecha.",
    "PMT": "Cuota de un préstamo.", "INDEX": "Valor de una celda de un rango por su posición.",
    "MATCH": "Posición de un valor en un rango.", "AND": "VERDADERO si se cumplen todas las condiciones.",
    "OR": "VERDADERO si se cumple alguna.", "LEFT": "Primeros caracteres de un texto.",
    "RIGHT": "Últimos caracteres de un texto.", "MID": "Caracteres del medio de un texto.",
    "LEN": "Número de caracteres.", "UPPER": "Pasa a mayúsculas.", "LOWER": "Pasa a minúsculas.",
    "TRIM": "Quita espacios de sobra.", "NOW": "Fecha y hora de ahora.", "DATEDIF": "Diferencia entre fechas (\"d\", \"m\", \"y\").",
    "NETWORKDAYS": "Días laborables entre dos fechas.", "SUMIFS": "Suma con varios criterios.",
    "COUNTIFS": "Cuenta con varios criterios.", "MEDIAN": "El valor del medio.", "RANK": "Puesto de un número en una lista.",
}


class FunctionDialog(QDialog):
    def __init__(self, parent):
        super().__init__(parent)
        self.setWindowTitle("Insertar función")
        self.resize(560, 460)
        lay = QVBoxLayout(self)
        top = QHBoxLayout()
        self.search = QLineEdit()
        self.search.setPlaceholderText("Buscar una función…")
        self.group = QComboBox()
        self.group.addItems([g for g, _ in GROUPS] + ["Todas"])
        top.addWidget(self.search, 1)
        top.addWidget(self.group)
        lay.addLayout(top)
        self.list = QListWidget()
        lay.addWidget(self.list, 1)
        self.help = QLabel("")
        self.help.setWordWrap(True)
        self.help.setMinimumHeight(48)
        lay.addWidget(self.help)
        lay.addWidget(_buttons(self, "Insertar"))
        self.group.currentIndexChanged.connect(self._fill)
        self.search.textChanged.connect(self._fill)
        self.list.currentRowChanged.connect(self._show_help)
        self.list.itemDoubleClicked.connect(lambda *_: self.accept())
        self._fill()

    def _fill(self, *_):
        q = self.search.text().strip().upper()
        if q:
            names = [en for en, es in NAMES if q in es or q in en]
        elif self.group.currentIndex() < len(GROUPS):
            names = GROUPS[self.group.currentIndex()][1]
        else:
            names = sorted({en for en, _ in NAMES}, key=lambda n: EN_TO_ES.get(n, n))
        self.list.clear()
        for en in names:
            self.list.addItem(EN_TO_ES.get(en, en))
            self.list.item(self.list.count() - 1).setData(Qt.UserRole, en)
        if self.list.count():
            self.list.setCurrentRow(0)

    def _show_help(self, row):
        it = self.list.item(row)
        if not it:
            self.help.setText("")
            return
        en = it.data(Qt.UserRole)
        syntax = HELP.get(en, EN_TO_ES.get(en, en) + "(…)")
        self.help.setText(f"<b>{syntax}</b><br>{DESCR.get(en, '')}")

    def chosen(self):
        it = self.list.currentItem()
        return it.text() if it else None


# ================================================================ tamaño de filas y columnas
class SizeDialog(QDialog):
    def __init__(self, parent, title, label, value, lo=0.5, hi=255):
        super().__init__(parent)
        self.setWindowTitle(title)
        f = QFormLayout(self)
        self.value = QDoubleSpinBox()
        self.value.setRange(lo, hi)
        self.value.setDecimals(2)
        self.value.setValue(value)
        f.addRow(label, self.value)
        f.addRow(_buttons(self))


# ================================================================ PDF e impresión
class PrintOptionsDialog(QDialog):
    def __init__(self, parent, has_selection, title="Exportar a PDF", ok="Exportar"):
        super().__init__(parent)
        self.setWindowTitle(title)
        f = QFormLayout(self)
        self.what_sheet = QRadioButton("La hoja entera (lo que tiene datos)")
        self.what_sel = QRadioButton("Solo la selección")
        self.what_sheet.setChecked(True)
        self.what_sel.setEnabled(has_selection)
        w = QVBoxLayout()
        for b in (self.what_sheet, self.what_sel):
            w.addWidget(b)
        self.landscape = QCheckBox("Horizontal")
        self.fit = QCheckBox("Ajustar todas las columnas al ancho de la página")
        self.fit.setChecked(True)
        self.grid = QCheckBox("Imprimir las líneas de la cuadrícula")
        self.grid.setChecked(True)
        f.addRow("Qué", w)
        f.addRow("Página", self.landscape)
        f.addRow("", self.fit)
        f.addRow("", self.grid)
        f.addRow(_buttons(self, ok))


def headers_for(wb, sheet, rect):
    r1, c1, r2, c2 = rect
    out = []
    for c in range(c1, c2 + 1):
        v = wb.value(sheet, r1, c)
        name = f"Columna {F.col_name(c)}"
        if isinstance(v, str) and v.strip():
            name = f"{v.strip()} ({F.col_name(c)})"
        out.append(name)
    return out
