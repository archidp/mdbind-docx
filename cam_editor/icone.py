"""Icone vettoriali dell'interfaccia (stile a tratto, colore preso dal tema)."""

from PySide6.QtCore import QByteArray, QRectF, Qt
from PySide6.QtGui import QIcon, QPainter, QPixmap
from PySide6.QtSvg import QSvgRenderer

_HEAD = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="{color}" '
         'stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round">')
SHAPES = {
    # disposizione
    "editor": '<path d="M4 20h4l10.5-10.5a2.1 2.1 0 0 0-3-3L5 17v3z"/><path d="M13.5 6.5l3 3"/>',
    "pdf": '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>'
           '<path d="M8 15s1.5-2.5 4-2.5 4 2.5 4 2.5-1.5 2.5-4 2.5S8 15 8 15z"/><circle cx="12" cy="15" r=".8"/>',
    "both": '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M12 4v16"/><path d="M6 9h3M6 12h3M6 15h2"/>'
            '<path d="M15 9h3M15 12h3"/>',
    # modalità dell'editor
    "visual": '<path d="M2 12s3.5-7 10-7 10 7 10 7-3.5 7-10 7S2 12 2 12z"/><circle cx="12" cy="12" r="3"/>',
    "source": '<path d="M8 7l-5 5 5 5"/><path d="M16 7l5 5-5 5"/><path d="M14 4l-4 16"/>',
    "side": '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M12 4v16"/><path d="M6 9l-1.5 1.5L6 12"/>'
            '<path d="M8 9l1.5 1.5L8 12"/><path d="M15 9h3M15 12h3M15 15h2"/>',
    # anteprima
    "refresh": '<path d="M20 11a8 8 0 1 0-2.3 5.7"/><path d="M20 4v7h-7"/>',
    "prev": '<path d="M19 12H5"/><path d="M11 6l-6 6 6 6"/>',
    "next": '<path d="M5 12h14"/><path d="M13 6l6 6-6 6"/>',
    "zoom_out": '<circle cx="10.5" cy="10.5" r="6.5"/><path d="M20 20l-4.8-4.8"/><path d="M7.5 10.5h6"/>',
    "zoom_in": '<circle cx="10.5" cy="10.5" r="6.5"/><path d="M20 20l-4.8-4.8"/><path d="M7.5 10.5h6M10.5 7.5v6"/>',
    "fit": '<path d="M4 9V4h5M20 9V4h-5M4 15v5h5M20 15v5h-5"/><rect x="8" y="8" width="8" height="8" rx="1"/>',
    "warning": '<path d="M12 3l10 18H2z"/><path d="M12 10v5M12 18h.01"/>',
    # esportazione
    "export_word": '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>'
                   '<path d="M8 12l1.3 5 1.7-4 1.7 4 1.3-5"/>',
    "export_pdf": '<path d="M14 3H7a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2V8z"/><path d="M14 3v5h5"/>'
                  '<path d="M9 18v-5h1.5a1.5 1.5 0 0 1 0 3H9"/><path d="M14 13v5M14 13h2.5M14 15.5h2"/>',
    "export_both": '<path d="M12 3H6a2 2 0 0 0-2 2v11"/><path d="M15 6H10a2 2 0 0 0-2 2v11a2 2 0 0 0 2 2h8a2 2 0 0 0 2-2V11z"/>'
                   '<path d="M15 6v5h5"/><path d="M14 18v-5M11.5 15.5L14 18l2.5-2.5"/>',
    "index": '<path d="M4 6h1M4 12h1M4 18h1M9 6h11M9 12h11M9 18h7"/>',
    # aggiornamenti
    "template_refresh": '<path d="M13 3H6a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h4"/><path d="M13 3v5h5V11"/>'
                        '<path d="M7 9h3M7 13h2"/><path d="M21 15a5 5 0 1 0-1.5 3.6"/><path d="M21 12v3h-3"/>',
    "markdown_refresh": '<rect x="2" y="5" width="13" height="10" rx="1.5"/><path d="M4.5 12.5v-5l2 2.5 2-2.5v5"/>'
                        '<path d="M11.5 7.5v5M10 11l1.5 1.5L13 11"/><path d="M22 17a4.5 4.5 0 1 1-1.3-3.2"/>'
                        '<path d="M21 11v3h-3"/>',
    "auto": '<path d="M20 11a8 8 0 0 0-14.5-4.5"/><path d="M4 3v4h4"/><path d="M4 13a8 8 0 0 0 14.5 4.5"/>'
            '<path d="M20 21v-4h-4"/><path d="M10 9.5v5l4-2.5z"/>',
    "highlight": '<path d="M9 11l-5 5v3h3l5-5"/><path d="M9 11l5-7 6 6-7 5z"/><path d="M14 21h7"/>',
    "mark_text": '<path d="M4 20h16" stroke-width="3.5" stroke="#e0b100"/><path d="M8 16l-1 2h4l1-1"/>'
                 '<path d="M8 16l8.5-8.5a2 2 0 0 1 3 3L11 19"/><path d="M14 10l3 3"/>',
    # varie
    "styles": '<path d="M9.5 14.5L4 20"/><path d="M14 4l6 6-7.5 7.5-6-6z"/><path d="M17 7l1.5-1.5"/>',
    "bold": '<path d="M7 4h6a4 4 0 0 1 0 8H7zM7 12h7a4 4 0 0 1 0 8H7z"/>',
    "italic": '<path d="M10 4h8M6 20h8M14 4l-4 16"/>',
    "table": '<rect x="3" y="4" width="18" height="16" rx="2"/><path d="M3 10h18M3 15h18M10 4v16"/>',
    "save": '<path d="M5 3h11l5 5v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/><path d="M7 3v5h8V3"/>'
            '<rect x="7" y="13" width="10" height="8"/>',
    "copy": '<rect x="8" y="8" width="13" height="13" rx="2"/><path d="M16 8V5a2 2 0 0 0-2-2H5a2 2 0 0 0-2 2v9a2 2 0 0 0 2 2h3"/>',
    "link": '<path d="M10 14a5 5 0 0 0 7 0l3-3a5 5 0 0 0-7-7l-1 1"/><path d="M14 10a5 5 0 0 0-7 0l-3 3a5 5 0 0 0 7 7l1-1"/>',
    "expand": '<path d="M12 5v14M5 12h14"/>',
    "collapse": '<path d="M5 12h14"/>',
}


def svg_icon(name, color="#353d53"):
    """Icona dal disegno SVG interno, in due risoluzioni per gli schermi ad alta densità."""
    data = QByteArray((_HEAD.format(color=color) + SHAPES[name] + "</svg>").encode("utf-8"))
    renderer = QSvgRenderer(data)
    icon = QIcon()
    for size in (20, 40):
        pixmap = QPixmap(size, size)
        pixmap.fill(Qt.GlobalColor.transparent)
        painter = QPainter(pixmap)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        renderer.render(painter, QRectF(0, 0, size, size))
        painter.end()
        icon.addPixmap(pixmap)
    return icon


def mark_icon(color_name):
    """Evidenziatore con la barra del colore scelto."""
    from .markdown import MARK_COLORS
    shape = SHAPES["mark_text"].replace("#e0b100", MARK_COLORS[color_name][0])
    data = QByteArray((_HEAD.format(color="#353d53") + shape + "</svg>").encode("utf-8"))
    renderer = QSvgRenderer(data)
    icon = QIcon()
    for size in (20, 40):
        pixmap = QPixmap(size, size)
        pixmap.fill(Qt.GlobalColor.transparent)
        painter = QPainter(pixmap)
        renderer.render(painter, QRectF(0, 0, size, size))
        painter.end()
        icon.addPixmap(pixmap)
    return icon
