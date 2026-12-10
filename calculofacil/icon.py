"""Icono de CálculoFácil (SVG dibujado con Qt, sin archivos externos).

Fondo redondeado con degradado verde claro → verde → verde oscuro, una hoja blanca con cuadrícula (la fila de
cabecera en verde) y un destello, a juego con los de PDFácil, FotoFácil y TextoFácil.
"""
from PySide6.QtCore import QByteArray, QRectF, Qt
from PySide6.QtGui import QIcon, QImage, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer

GRADIENT = ("#4ADE80", "#16A34A", "#0F6B3A")

_DEFS = f"""
<defs>
  <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">
    <stop offset="0" stop-color="{GRADIENT[0]}"/><stop offset="0.55" stop-color="{GRADIENT[1]}"/><stop offset="1" stop-color="{GRADIENT[2]}"/>
  </linearGradient>
  <linearGradient id="shine" x1="0" y1="0" x2="0" y2="1">
    <stop offset="0" stop-color="#FFFFFF" stop-opacity="0.28"/><stop offset="0.5" stop-color="#FFFFFF" stop-opacity="0"/>
  </linearGradient>
  <linearGradient id="ink" x1="0" y1="0" x2="1" y2="1">
    <stop offset="0" stop-color="#22C55E"/><stop offset="1" stop-color="#0F6B3A"/>
  </linearGradient>
  <linearGradient id="paper" x1="0" y1="0" x2="0" y2="1">
    <stop offset="0" stop-color="#FFFFFF"/><stop offset="1" stop-color="#ECFDF3"/>
  </linearGradient>
</defs>"""

SVG_FULL = f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256">{_DEFS}
  <rect x="12" y="12" width="232" height="232" rx="58" fill="url(#bg)"/>
  <rect x="12" y="12" width="232" height="232" rx="58" fill="url(#shine)"/>
  <rect x="60" y="58" width="136" height="150" rx="16" fill="#06381E" opacity="0.28" transform="translate(5 7)"/>
  <rect x="60" y="58" width="136" height="150" rx="16" fill="url(#paper)"/>
  <path d="M60 74a16 16 0 0 1 16-16h104a16 16 0 0 1 16 16v20H60z" fill="url(#ink)"/>
  <path d="M60 130h136M60 168h136M106 94v114M152 94v114" fill="none" stroke="#9BD9B2" stroke-width="6"/>
  <rect x="112" y="136" width="34" height="26" rx="3" fill="none" stroke="#16A34A" stroke-width="7"/>
  <path d="M206 40c2.5 13 6 16.5 19 19-13 2.5-16.5 6-19 19-2.5-13-6-16.5-19-19 13-2.5 16.5-6 19-19z" fill="#FFFFFF"/>
  <circle cx="222" cy="92" r="5" fill="#FFFFFF" opacity="0.85"/>
</svg>"""

SVG_SMALL = f"""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 256 256">{_DEFS}
  <rect x="8" y="8" width="240" height="240" rx="56" fill="url(#bg)"/>
  <rect x="48" y="50" width="160" height="160" rx="18" fill="#FFFFFF"/>
  <path d="M48 68a18 18 0 0 1 18-18h124a18 18 0 0 1 18 18v26H48z" fill="#0F6B3A"/>
  <path d="M48 146h160M102 94v116M156 94v116" fill="none" stroke="#16A34A" stroke-width="12"/>
</svg>"""


def render(size, small=None):
    """QImage del icono a `size` píxeles (usa el diseño simplificado por debajo de 48 px)."""
    svg = SVG_SMALL if (small if small is not None else size < 48) else SVG_FULL
    img = QImage(size, size, QImage.Format_ARGB32_Premultiplied)
    img.fill(Qt.transparent)
    p = QPainter(img)
    p.setRenderHint(QPainter.Antialiasing)
    QSvgRenderer(QByteArray(svg.encode())).render(p, QRectF(0, 0, size, size))
    p.end()
    return img


def make_pixmap(size=256):
    return QPixmap.fromImage(render(size))


def make_icon():
    icon = QIcon()
    for sz in (16, 20, 24, 32, 40, 48, 64, 128, 256):
        icon.addPixmap(QPixmap.fromImage(render(sz)))
    return icon
