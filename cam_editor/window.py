"""Interfaccia desktop e coordinamento delle operazioni in background."""

import copy
import difflib
import html
import json
import os
import re
import sys
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import urlencode, quote

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.opc.exceptions import PackageNotFoundError
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph
from markdown_it.token import Token
from PySide6.QtCore import QBuffer, QIODevice, QSize, QModelIndex, QPointF, QRegularExpression, Qt, QTimer, QUrl, Signal
from PySide6.QtGui import (QColor, QDesktopServices, QFont, QIcon, QKeySequence, QPainter, QPalette, QPen,
                          QPixmap, QSyntaxHighlighter, QTextCharFormat)
from PySide6.QtPdf import QPdfBookmarkModel, QPdfDocument
from PySide6.QtPdfWidgets import QPdfView
from PySide6.QtWidgets import (QApplication, QCheckBox, QComboBox, QDialog, QFileDialog,
                               QButtonGroup, QFormLayout, QFrame, QHBoxLayout, QInputDialog, QLabel, QLineEdit,
                               QMainWindow, QMenu, QMessageBox, QPlainTextEdit, QPushButton,
                               QSplitter, QStyle, QTableWidget, QTableWidgetItem, QTextBrowser, QToolButton, QTreeWidget, QTreeWidgetItem,
                               QVBoxLayout, QWidget)

from .drawings import DRAWING_EXTENSIONS, drawing_version
from .icone import mark_icon, svg_icon
from .markdown import MARK_COLORS, MARK_HTML, Markdown, content_options, mark_color
from .project import (FIELD, STATES, Project, atomic_write, check_integrity, preview_bookmark, protected_digest,
                      protected_parts, save_markdown, template_outline)
from .word import STYLE_LABELS, STYLE_NAMES, compose, export, mapped_style, render_pdf, render_preview, update_word_index

PREVIEW_ROLE = Qt.ItemDataRole.UserRole + 1
# Stessi colori dell'evidenziazione in anteprima: rosso da associare, giallo da compilare, verde compilato.
PREVIEW_COLORS = {"associare": "#d64545", "compilare": "#e0b100", "compilato": "#2e9e5b"}
STATUS_COLORS = {"Da compilare": PREVIEW_COLORS["compilare"], "In lavorazione": PREVIEW_COLORS["compilare"],
                 "Da verificare": PREVIEW_COLORS["compilare"], "Completato": PREVIEW_COLORS["compilato"],
                 "Compilato": PREVIEW_COLORS["compilato"], "File da associare": PREVIEW_COLORS["associare"],
                 "Non applicabile": None}
ICONS = {
    # voce: (icona del tema di sistema, icona Qt di riserva)
    "Nuovo…": ("DocumentNew", "SP_FileIcon"), "Apri…": ("DocumentOpen", "SP_DialogOpenButton"),
    "Salva": ("DocumentSave", "SP_DialogSaveButton"), "Duplica…": ("EditCopy", "SP_FileLinkIcon"),
    "Cambia template…": ("DocumentRevert", "SP_FileDialogDetailedView"), "Cartella vault…": ("FolderOpen", "SP_DirOpenIcon"),
    "Salvataggio automatico": ("SyncSynchronizing", "SP_BrowserReload"),
    "Configura output Word…": ("DocumentProperties", "SP_FileDialogInfoView"),
    "Stili grafici…": ("FormatTextBold", "SP_FileDialogInfoView"),
    "Stili Word…": ("FormatTextBold", None), "Tabelle…": ("FormatJustifyFill", None),
    "Immagini…": ("InsertImage", None), "Intestazioni e piè di pagina…": ("DocumentPageSetup", None),
    "Note di lavoro, link e controlli…": ("ToolsCheckSpelling", "SP_MessageBoxInformation"),
    "Livello dei titoli del segnaposto…": ("FormatIndentMore", "SP_ToolBarHorizontalExtensionButton"),
    "Importa Markdown aggiornato…": ("GoDown", "SP_ArrowDown"), "Esporta criterio Markdown…": ("DocumentSaveAs", "SP_ArrowUp"),
    "Esporta criteri selezionati…": ("MailAttachment", "SP_DriveFDIcon"), "Apri in Obsidian": ("FolderVisiting", "SP_DirLinkIcon"),
    "Protezione normativa…": ("SecurityHigh", "SP_VistaShield"), "Risolvi modifica esterna…": ("SyncError", "SP_MessageBoxWarning"),
    "Annulla modifica": ("EditUndo", "SP_ArrowBack"), "Ripristina modifica": ("EditRedo", "SP_ArrowForward"),
    "Mostra o nascondi anteprima Word": ("DocumentPrintPreview", "SP_TitleBarNormalButton"),
    "Cerca nella struttura": ("EditFind", "SP_FileDialogContentsView"), "Tema chiaro/scuro": ("WeatherClearNight", None),
    "Primi passi": ("HelpFaq", "SP_DialogHelpButton"),
    "Associa o ricollega Markdown": ("InsertLink", "SP_FileLinkIcon"), "Grassetto": ("FormatTextBold", None),
    "Corsivo": ("FormatTextItalic", None), "Tabella": ("FormatJustifyFill", None),
    "Copia Markdown per ChatGPT": ("EditCopy", None), "Salva campo": ("DocumentSave", "SP_DialogSaveButton"),
    "Segnalazioni": ("DialogWarning", "SP_MessageBoxWarning"), "Aggiorna anteprima": ("ViewRefresh", "SP_BrowserReload"),
    "Pagina precedente": ("GoPrevious", "SP_ArrowBack"), "Pagina successiva": ("GoNext", "SP_ArrowForward"),
    "Riduci": ("ZoomOut", None), "Ingrandisci": ("ZoomIn", None), "Adatta": ("ZoomFitBest", None),
    "Esporta Word": ("DocumentSaveAs", "SP_DialogSaveButton"), "Esporta PDF": ("DocumentPrint", "SP_DialogSaveButton"),
    "Esporta Word + PDF": ("DocumentSend", "SP_DialogSaveButton"), "Aggiorna indice di un DOCX…": ("ViewRefresh", None),
    "Configura output Word": ("DocumentProperties", "SP_FileDialogInfoView"),
    "Espandi tutti i rami": ("ListAdd", None), "Comprimi tutti i rami": ("ListRemove", None),
    "Editor Markdown": ("InsertText", None), "Anteprima PDF": ("DocumentPrintPreview", None),
    "Editor + PDF": ("ViewRestore", None),
}


def theme_icon(label):
    """Icona di sistema (Fluent su Windows 11) con riserva tra le icone standard di Qt."""
    theme, fallback = ICONS.get(label, (None, None))
    icon = QIcon()
    if theme and hasattr(QIcon, "ThemeIcon") and hasattr(QIcon.ThemeIcon, theme):
        icon = QIcon.fromTheme(getattr(QIcon.ThemeIcon, theme))
    if icon.isNull() and fallback and QApplication.instance():
        pixmap = getattr(QStyle.StandardPixmap, fallback, None)
        if pixmap is not None:
            icon = QApplication.style().standardIcon(pixmap)
    return icon


def status_icon(status):
    """Pallino colorato per lo stato del segnaposto nell'albero."""
    pixmap = QPixmap(12, 12)
    pixmap.fill(Qt.GlobalColor.transparent)
    painter = QPainter(pixmap)
    painter.setRenderHint(QPainter.RenderHint.Antialiasing)
    color = STATUS_COLORS.get(status)
    if color:
        painter.setBrush(QColor(color))
        painter.setPen(Qt.PenStyle.NoPen)
    else:
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.setPen(QPen(QColor("#9aa0ad"), 1.4))
    painter.drawEllipse(1, 1, 10, 10)
    painter.end()
    return QIcon(pixmap)


def normalized(text):
    return text.replace("\r\n", "\n").replace("\r", "\n")


def apply_theme(app, dark):
    scheme = Qt.ColorScheme.Dark if dark else Qt.ColorScheme.Light
    app.styleHints().setColorScheme(scheme)
    palette = QPalette()
    colors = {
        "Window": ("#e5e8ef", "#303030"),
        "WindowText": ("#353d53", "#f2f2f2"),
        "Base": ("#f2f3f7", "#292929"),
        "AlternateBase": ("#e9ebf2", "#353535"),
        "Text": ("#353d53", "#f2f2f2"),
        "Button": ("#e0e3ec", "#484848"),
        "ButtonText": ("#353d53", "#f2f2f2"),
        "Highlight": ("#ddd4f3", "#296d7b"),
        "Accent": ("#7144b8", "#71c4ce"),
        "HighlightedText": ("#342055", "#ffffff"),
        "Link": ("#6737b1", "#71c4ce"),
        "LinkVisited": ("#744386", "#cbb9f5"),
        "PlaceholderText": ("#5e6679", "#b5b5b5"),
        "ToolTipBase": ("#f2f3f7", "#353535"),
        "ToolTipText": ("#353d53", "#f2f2f2"),
        "Light": ("#ffffff", "#606060"),
        "Midlight": ("#f5f6fa", "#4d4d4d"),
        "Mid": ("#b8bed0", "#414141"),
        "Dark": ("#8e95a8", "#232323"),
        "Shadow": ("#636c84", "#1c1c1c"),
        "BrightText": ("#ffffff", "#ffffff"),
    }
    for role, variants in colors.items():
        palette.setColor(getattr(QPalette.ColorRole, role), QColor(variants[dark]))
    muted = QColor("#627182" if not dark else "#a4b0bb")
    for role in (QPalette.ColorRole.WindowText, QPalette.ColorRole.Text, QPalette.ColorRole.ButtonText):
        palette.setColor(QPalette.ColorGroup.Disabled, role, muted)
    app.setPalette(palette)
    app.setStyleSheet("""
        QLabel#heading {font-size: 17px; font-weight: 650; padding: 6px 0;}
        QTreeWidget::item {padding: 5px 0;}
        QPushButton, QComboBox, QLineEdit {padding: 5px;}
        QSplitter::handle {width: 4px; height: 4px;}
    """ + ("""
        QMenuBar {background: #222222;}
    """ if dark else """
        QTreeWidget {background: #e5e8ef; border: 1px solid #c5c9d6; border-radius: 5px;}
        QHeaderView::section {background: #e0e3ec; border: 0; border-bottom: 1px solid #c5c9d6; padding: 5px;}
        QPushButton, QLineEdit, QComboBox {border: 1px solid #bfc4d3; border-radius: 5px;}
        QPushButton:hover {background: #ddd4f3;}
        QLineEdit:focus, QComboBox:focus {border-color: #7144b8;}
    """))


def obsidian_vault_id(folder):
    if sys.platform == "win32":
        config = Path(os.environ.get("APPDATA", Path.home() / "AppData" / "Roaming"))
    elif sys.platform == "darwin":
        config = Path.home() / "Library" / "Application Support"
    else:
        config = Path(os.environ.get("XDG_CONFIG_HOME", Path.home() / ".config"))
    try:
        registry = json.loads((config / "obsidian" / "obsidian.json").read_text(encoding="utf-8-sig"))
        return next((key for key, details in registry["vaults"].items()
                     if Path(details["path"]).resolve() == folder), None)
    except (OSError, ValueError, KeyError, TypeError, AttributeError):
        return None


class Highlight(QSyntaxHighlighter):
    def highlightBlock(self, text):
        fmt = QTextCharFormat()
        dark = QApplication.instance().palette().color(QPalette.ColorRole.Base).lightness() < 128
        fmt.setForeground(QColor("#71c4ce" if dark else "#6737b1"))
        fmt.setFontWeight(QFont.Weight.DemiBold)
        matches = QRegularExpression(r"^\s*#{1,6}\s.*|\[\[.+?\]\]|\*\*.+?\*\*|`[^`]+`").globalMatch(text)
        while matches.hasNext():
            match = matches.next()
            self.setFormat(match.capturedStart(), match.capturedLength(), fmt)
        for pattern, color in ((r"==(?=\S).+?(?<=\S)==", None),
                               (r'<mark\s+style="background(?:-color)?:\s*(#[0-9A-Fa-f]{6})[^"]*">.*?</mark>', "html")):
            matches = QRegularExpression(pattern).globalMatch(text)
            while matches.hasNext():
                match = matches.next()
                name = mark_color(match.captured(1)) if color else "giallo"
                mark = QTextCharFormat()
                mark.setBackground(QColor(MARK_COLORS[name][0]))
                if dark:
                    mark.setForeground(QColor("#202020"))
                self.setFormat(match.capturedStart(), match.capturedLength(), mark)


def new_project_path(path):
    name = path.name
    if name.lower().endswith(".mdbind"):
        return path
    if name.lower().endswith(".cam.json"):
        name = name[:-9]
    return path.with_name(name + ".mdbind")


class Window(QMainWindow):
    result = Signal(object)

    def __init__(self):
        super().__init__()
        self.project = self.binding = self.source = None
        self.bindings_by_id = {}
        self.expansion_before_filter = None
        self.field_tables = {}
        self.field_entries = {}
        self.field_items = {}
        self.baseline = None
        self.working = TemporaryDirectory(prefix="cam-preview-")
        self.jobs = ThreadPoolExecutor(max_workers=1)
        self.result.connect(self.job_finished)
        self.preview_busy = self.preview_pending = False
        self.preview_locations = {}
        self.drawing_versions = {}
        self.export_busy = False
        self.context_version = 0
        self.dark_theme = False
        self.render_id = 0
        self.icon_widgets = []
        self.file_versions = {}
        self.mark_choice = "giallo"
        self.mark_buttons = []
        self.loading = False
        self.conflict_seen = None
        self.setWindowTitle("MDBind")
        self.resize(1510, 850)

        self.search = QLineEdit(placeholderText="Cerca nei criteri e nei Markdown")
        self.search.setClearButtonEnabled(True)
        self.search.setAccessibleName("Cerca nella struttura")
        self.search.setToolTip("Filtra l’albero per titolo, nome del file o testo del contenuto associato.")
        self.tree_filter = QComboBox(accessibleName="Filtro segnaposti")
        self.tree_filter.addItems(["Tutti i segnaposti", *STATES, "Compilato", "File da associare"])
        self.tree_filter.setToolTip("Filtra per stato del criterio, compilazione del campo Word o file da associare.")
        self.search.setPlaceholderText("Cerca…")
        self.search.setMinimumWidth(90)
        self.tree_filter.setSizeAdjustPolicy(QComboBox.SizeAdjustPolicy.AdjustToContents)
        self.match_count = QLabel()
        self.tree = QTreeWidget()
        self.tree.setHeaderLabels(["Capitolo o criterio", "Stato", "File"])
        self.tree.setColumnWidth(0, 205)
        self.tree.setSelectionMode(QTreeWidget.SelectionMode.ExtendedSelection)
        self.tree.currentItemChanged.connect(self.select)
        self.tree.itemClicked.connect(self.revisit_preview_item)
        self.search_timer = self.timer(150, self.filter_tree)
        self.search.textChanged.connect(lambda: self.search_timer.start())
        self.tree_filter.currentIndexChanged.connect(self.filter_tree)
        self.state = QComboBox()
        self.state.addItems(STATES)
        self.state.currentTextChanged.connect(self.change_state)
        self.context = QPlainTextEdit(readOnly=True)
        self.context.setAccessibleName("Testo rilevato nel template Word")
        self.context.setPlaceholderText("Seleziona un criterio per leggere il testo circostante.")
        self.context.document().setDocumentMargin(9)
        self.context.setMinimumHeight(85)
        structure = QSplitter(Qt.Orientation.Vertical)
        structure.addWidget(self.tree)
        structure.addWidget(self.panel(QLabel("Testo rilevato nel template"), self.context))
        structure.setChildrenCollapsible(False)
        structure.setSizes([460, 180])
        self.bind_button = self.button("Associa o ricollega Markdown", self.bind,
                                       "Collega un file .md al criterio selezionato nell’albero.")
        expand = QToolButton(text="+", toolTip="Espandi tutti i rami", accessibleName="Espandi tutti i rami")
        collapse = QToolButton(text="−", toolTip="Comprimi tutti i rami", accessibleName="Comprimi tutti i rami")
        for tool, name in ((expand, "expand"), (collapse, "collapse")):
            tool.setText("")
            self.register_icon(tool, name)
        expand.clicked.connect(self.tree.expandAll)
        collapse.clicked.connect(self.tree.collapseAll)
        navigation = self.panel(
            self.row(self.heading("Struttura della relazione"), expand, collapse),
            self.row(self.search, self.tree_filter), self.match_count, structure, self.state,
            self.bind_button
        )

        self.title = self.heading("MDBind")
        self.title.setWordWrap(True)
        self.title.setTextFormat(Qt.TextFormat.PlainText)
        self.mode = QComboBox()
        self.mode.setToolTip("Visuale per leggere e modificare i blocchi supportati, Sorgente per il testo Markdown, Affiancata per entrambe.")
        self.mode.addItems(["Visuale", "Sorgente", "Affiancata"])
        self.mode.setCurrentIndex(2)
        self.mode.currentIndexChanged.connect(self.change_mode)
        self.editor = QPlainTextEdit()
        self.editor.setFont(QFont("Cascadia Mono", 10))
        self.highlight = Highlight(self.editor.document())
        self.editor.textChanged.connect(self.editor_changed)
        self.preview = QTextBrowser()
        self.preview.setOpenLinks(False)
        self.preview.anchorClicked.connect(self.follow)
        self.editor_area = QSplitter()
        self.editor_area.addWidget(self.editor)
        self.editor_area.addWidget(self.preview)
        self.editor_area.setSizes([400, 400])
        self.field_table = QTableWidget()
        self.field_table.setAccessibleName("Tabella dei campi Word")
        self.field_table.setWordWrap(True)
        self.field_table.horizontalHeader().setDefaultSectionSize(185)
        self.field_table.horizontalHeader().setStretchLastSection(True)
        self.field_table.hide()
        self.editor_status = QLabel()
        self.warnings = QLabel()
        self.warnings.setWordWrap(True)
        self.warnings.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        self.visual_tip = QLabel("Seleziona «Modifica testo» nel blocco formattato.")
        self.visual_tip.hide()
        self.editor_tools = self.row(
            self.icon_button("bold", "Grassetto (**testo**)", lambda: self.wrap("**")),
            self.icon_button("italic", "Corsivo (*testo*)", lambda: self.wrap("*")),
            self.mark_button("Evidenzia il testo selezionato con il colore scelto (freccia: giallo, verde, rosso, "
                             "celeste o togli). In Word e PDF esce con lo stesso colore."),
            self.icon_button("table", "Inserisci una tabella Markdown",
                             lambda: self.insert_source("\n| Campo | Valore |\n| --- | --- |\n| | |\n")),
            self.icon_button("save", "Salva il Markdown (Ctrl+S)", self.manual_save),
            self.icon_button("copy", "Copia negli appunti il titolo e il Markdown del criterio corrente, per ChatGPT.",
                             self.copy_markdown),
        )
        self.field_save = self.button("Salva campo", self.manual_save,
                                      "Salva nel progetto i valori mostrati. Puoi usare anche Ctrl+S.")
        self.field_save.hide()
        self.mode_buttons = []
        mode_group = QButtonGroup(self)
        for index, (name, tip) in enumerate((
                ("visual", "Visuale: leggi e modifica i blocchi formattati"),
                ("source", "Sorgente: testo Markdown"),
                ("side", "Affiancata: sorgente e visuale insieme"))):
            tool = self.icon_button(name, tip, lambda checked=False, i=index: self.mode.setCurrentIndex(i), checkable=True)
            mode_group.addButton(tool)
            self.mode_buttons.append(tool)
        self.mode_buttons[self.mode.currentIndex()].setChecked(True)
        self.mode.currentIndexChanged.connect(lambda i: self.mode_buttons[i].setChecked(True))
        self.mode_bar = self.row(*self.mode_buttons)
        self.mode_bar.layout().setContentsMargins(0, 0, 0, 0)
        self.editor_tools.layout().addStretch(1)
        self.editor_tools.layout().setContentsMargins(0, 0, 0, 0)
        separator = QFrame(frameShape=QFrame.Shape.VLine)
        separator.setFrameShadow(QFrame.Shadow.Sunken)
        self.mode_bar.layout().insertWidget(len(self.mode_buttons), separator)
        tools_row = self.stretched_row(self.mode_bar, self.editor_tools)
        tools_row.layout().setContentsMargins(0, 0, 0, 0)
        tools_row.layout().setStretch(1, 1)
        self.center = self.panel(
            self.title, tools_row, self.visual_tip,
            self.field_save, self.editor_area, self.field_table, self.editor_status, self.warnings
        )
        self.center.layout().setStretchFactor(self.editor_area, 1)
        self.center.layout().setStretchFactor(self.field_table, 1)

        self.pdf = QPdfDocument(self)
        self.pdf_buffer = QBuffer(self)
        self.pdf_view = QPdfView()
        self.pdf_view.setDocument(self.pdf)
        self.pdf_view.setPageMode(QPdfView.PageMode.MultiPage)
        self.pdf_view.setZoomMode(QPdfView.ZoomMode.FitToWidth)
        self.render_status = QLabel("Apri o crea un progetto")
        self.render_status.setWordWrap(True)
        self.preview_issues = []
        self.issues_button = self.button("Segnalazioni", self.show_preview_issues,
                                         "Leggi e copia le segnalazioni dell’ultima anteprima.")
        self.issues_button.hide()
        self.auto_preview = self.icon_button(
            "auto", "Aggiornamento automatico (attivo se premuto): ricalcola l’anteprima Word dopo ogni modifica. "
            "Richiede Microsoft Word desktop.", None, checkable=True)
        self.auto_preview.setChecked(True)
        self.auto_preview.toggled.connect(self.schedule_pdf)
        self.highlight_box = self.icon_button(
            "highlight", "Evidenzia segnaposti (attivo se premuto): sfondo rosso da associare, giallo da compilare, "
            "verde compilato.\nVale anche per l’esportazione in Word e PDF: disattivalo prima della consegna.",
            None, checkable=True)
        self.highlight_box.setChecked(True)
        self.highlight_box.setEnabled(False)
        self.highlight_box.toggled.connect(self.toggle_highlight)
        self.word_settings_button = QToolButton(text="Stili grafici")
        self.word_settings_button.setToolTip("Stili grafici: associa i titoli, il testo, gli elenchi e le tabelle Markdown agli stili del template Word.")
        self.word_settings_button.setAccessibleName("Stili grafici")
        self.word_settings_button.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.register_icon(self.word_settings_button, "styles")
        self.word_settings_button.setEnabled(False)
        self.legend = QLabel(" ".join(
            f'<span style="color:{color}">●</span> {label}' for label, color in
            (("da associare", PREVIEW_COLORS["associare"]), ("da compilare", PREVIEW_COLORS["compilare"]),
             ("compilato", PREVIEW_COLORS["compilato"]))))
        self.legend.setTextFormat(Qt.TextFormat.RichText)
        self.legend.setToolTip("Colori dei segnaposti nell’anteprima e nell’albero della struttura.")
        self.highlight_box.toggled.connect(self.legend.setVisible)
        self.issues_button.setText("")
        self.issues_button.setAccessibleName("Segnalazioni")
        self.register_icon(self.issues_button, "warning")
        refresh = self.icon_button("refresh", "Aggiorna anteprima: rigenera la relazione impaginata dal progetto corrente.",
                                   self.render)
        def separator():
            line = QFrame(frameShape=QFrame.Shape.VLine)
            line.setFrameShadow(QFrame.Shadow.Sunken)
            return line
        self.word_settings_button.clicked.connect(self.word_output_settings)
        self.right = self.panel(
            self.stretched_row(self.heading("Relazione impaginata"), None, self.word_settings_button),
            self.stretched_row(self.render_status, None, self.legend, self.issues_button),
            self.stretched_row(
                self.icon_button("prev", "Pagina precedente", lambda: self.page(-1)),
                self.icon_button("next", "Pagina successiva", lambda: self.page(1)),
                self.icon_button("zoom_out", "Riduci", lambda: self.zoom(0.85)),
                self.icon_button("zoom_in", "Ingrandisci", lambda: self.zoom(1.18)),
                self.icon_button("fit", "Adatta alla larghezza",
                                 lambda: self.pdf_view.setZoomMode(QPdfView.ZoomMode.FitToWidth)),
                separator(), self.auto_preview, refresh, separator(), self.highlight_box,
                self.mark_button("Evidenzia manualmente: seleziona il testo nell’editor o nell’anteprima del capitolo "
                                 "e premi qui; con la freccia scegli giallo, verde, rosso o celeste. Il colore va anche "
                                 "nell’esportazione Word e PDF. Ripremi sul testo evidenziato per toglierlo."),
                None),
            self.pdf_view,
            self.stretched_row(*(self.icon_button(name, tip, lambda checked=False, arg=kind: self.export_files(arg))
                                 for name, kind, tip in [
                                     ("export_word", "word", "Esporta Word: crea un DOCX modificabile dal progetto corrente."),
                                     ("export_pdf", "pdf", "Esporta PDF: crea il PDF e aggiorna il sommario automatico."),
                                     ("export_both", "both", "Esporta Word + PDF: crea i due file e aggiorna il sommario in entrambi."),
                                 ]),
                               self.icon_button("index", "Aggiorna indice di un DOCX esistente, ad esempio l’ultima esportazione. "
                                                "L’indice viene aggiornato e salvato nello stesso file.", self.refresh_index),
                               None)
        )
        splitter = QSplitter()
        for widget in (navigation, self.center, self.right):
            splitter.addWidget(widget)
        splitter.setChildrenCollapsible(False)
        splitter.setSizes([300, 680, 510])
        splitter.setStretchFactor(1, 2)
        splitter.setStretchFactor(2, 1)
        self.setCentralWidget(splitter)
        self.setup_menus()
        toolbar = self.addToolBar("Disposizione")
        toolbar.setMovable(False)
        group = QButtonGroup(toolbar)
        self.layout_buttons = {}
        for name, mode, tip in (
            ("editor", "editor", "Editor Markdown: mostra la barra laterale e l’editor."),
            ("pdf", "pdf", "Anteprima PDF: mostra la barra laterale e l’anteprima."),
            ("both", "both", "Editor + PDF: mostra la barra laterale, l’editor e l’anteprima."),
        ):
            button = self.icon_button(name, tip, None, checkable=True)
            button.clicked.connect(lambda checked=False, view=mode: self.set_workspace_layout(view))
            group.addButton(button)
            toolbar.addWidget(button)
            self.layout_buttons[mode] = button
        self.layout_buttons["both"].setChecked(True)
        toolbar.addSeparator()
        self.template_button = self.icon_button(
            "template_refresh", "Aggiorna il template: rilegge il template Word modificato fuori dal programma "
            "(stesso file) e conserva le associazioni.", self.reload_template)
        self.markdown_button = self.icon_button(
            "markdown_refresh", "Aggiorna tutti i Markdown: rilegge dal disco i file modificati fuori dal programma "
            "e rigenera l’anteprima.", self.reload_markdowns)
        for tool in (self.template_button, self.markdown_button):
            tool.setEnabled(False)
            toolbar.addWidget(tool)

        self.markdown_timer = self.timer(125, self.update_markdown)
        self.pdf_timer = self.timer(800, self.render)
        self.save_timer = self.timer(950, self.autosave)
        self.watch = QTimer(self, interval=1100)
        self.watch.timeout.connect(self.external_change)
        self.watch.start()
        self.change_mode()
        self.load_editor()

    @staticmethod
    def heading(text):
        label = QLabel(text)
        label.setTextFormat(Qt.TextFormat.PlainText)
        label.setObjectName("heading")
        return label

    @staticmethod
    def button(text, callback, tooltip="", icon=None):
        button = QPushButton(text)
        image = theme_icon(icon or text)
        if not image.isNull():
            button.setIcon(image)
        if tooltip:
            button.setToolTip(tooltip)
        button.clicked.connect(callback)
        return button

    def register_icon(self, widget, name):
        """Assegna un'icona vettoriale e la ricolora al cambio di tema."""
        self.icon_widgets.append((widget, name))
        widget.setIcon(svg_icon(name, "#f2f2f2" if self.dark_theme else "#353d53"))
        widget.setIconSize(QSize(20, 20))

    def icon_button(self, name, tooltip, callback, checkable=False):
        """Pulsante con sola icona; il testo resta nel suggerimento e nel nome accessibile."""
        button = QToolButton(toolTip=tooltip, checkable=checkable)
        button.setAccessibleName(tooltip.split(":")[0].split(" (")[0])
        button.setAutoRaise(False)
        button.setMinimumSize(34, 30)
        self.register_icon(button, name)
        if callback:
            button.clicked.connect(callback)
        return button

    def stretched_row(self, *widgets):
        """Riga in cui None indica uno spazio elastico."""
        widget = QWidget()
        layout = QHBoxLayout(widget)
        layout.setContentsMargins(8, 4, 8, 4)
        for entry in widgets:
            if entry is None:
                layout.addStretch(1)
            else:
                layout.addWidget(entry)
        return widget

    @staticmethod
    def box(layout, widgets):
        widget = QWidget()
        layout.setContentsMargins(8, 8, 8, 8)
        for entry in widgets:
            layout.addWidget(entry)
        widget.setLayout(layout)
        return widget

    def row(self, *widgets):
        return self.box(QHBoxLayout(), widgets)

    def panel(self, *widgets):
        return self.box(QVBoxLayout(), widgets)

    def timer(self, interval, callback):
        timer = QTimer(self, singleShot=True, interval=interval)
        timer.timeout.connect(callback)
        return timer

    def setup_menus(self):
        menus = {
            "Progetto": [("Nuovo…", self.new_project, "Ctrl+N"), ("Apri…", self.open_project, "Ctrl+O"),
                         ("Salva", self.manual_save, "Ctrl+S"), ("Duplica…", self.duplicate, ""),
                         ("Cambia template…", self.change_template, ""), ("Cartella vault…", self.choose_vault, ""),
                         ("Salvataggio automatico", self.toggle_autosave, "")],
            "Impaginazione": [("Stili grafici…", self.word_output_settings, ""),
                              ("Stili Word…", self.styles, ""), ("Tabelle…", self.table_settings, ""),
                              ("Immagini…", self.image_settings, ""),
                              ("Intestazioni e piè di pagina…", self.header_settings, ""),
                              ("Note di lavoro, link e controlli…", self.content_settings, "")],
            "Markdown": [("Livello dei titoli del segnaposto…", self.heading_settings, ""),
                         ("Importa Markdown aggiornato…", self.import_markdown, ""),
                         ("Esporta criterio Markdown…", self.export_markdown, ""),
                         ("Esporta criteri selezionati…", self.export_package, ""),
                         ("Apri in Obsidian", self.obsidian, ""),
                         ("Protezione normativa…", self.protect, ""),
                         ("Risolvi modifica esterna…", self.resolve_conflict, ""),
                         ("Annulla", self.editor.undo, "Ctrl+Z"), ("Ripristina", self.editor.redo, "Ctrl+Y")],
            "Vista": [("Mostra o nascondi anteprima Word", self.toggle_preview, "Ctrl+Shift+P"),
                      ("Cerca nella struttura", self.focus_search, "Ctrl+F"),
                      ("Tema chiaro/scuro", self.toggle_theme, "")],
            "Aiuto": [("Primi passi", self.show_help, "F1"),
                      ("Skill per Codex e Claude…", self.show_authoring_skill, "")]
        }
        tips = {
            "Cambia template…": "Le associazioni vengono ritrovate dal codice CAM o, nei template nuovi, dal testo prima e dopo il segnaposto. Alla fine compare un riepilogo.",
            "Cartella vault…": "Imposta la cartella principale dei Markdown e delle risorse collegate.",
            "Apri in Obsidian": "Apre la cartella dei contenuti come vault. Alla prima apertura può essere necessario registrarla in Obsidian.",
            "Protezione normativa…": "Protegge un file intero o le sezioni delimitate nei Markdown.",
            "Risolvi modifica esterna…": "Confronta le modifiche locali con il Markdown cambiato su disco.",
            "Note di lavoro, link e controlli…": "Esclude callout e commenti Obsidian, rende testo i link ai file del vault e blocca i testi da completare.",
            "Livello dei titoli del segnaposto…": "Sceglie a quale titolo Word corrisponde il # del Markdown e se omettere il primo titolo del file."
        }
        for title, entries in menus.items():
            menu = self.menuBar().addMenu(title)
            menu.setToolTipsVisible(True)
            for label, callback, shortcut in entries:
                action = menu.addAction(label)
                image = theme_icon({"Annulla": "Annulla modifica", "Ripristina": "Ripristina modifica"}.get(label, label))
                if not image.isNull():
                    action.setIcon(image)
                action.triggered.connect(callback)
                if label in tips:
                    action.setToolTip(tips[label])
                if shortcut:
                    action.setShortcut(QKeySequence(shortcut))

    def show_authoring_skill(self):
        skill = Path(__file__).with_name("skills") / "mdbind-authoring" / "SKILL.md"
        try:
            instructions = skill.read_text(encoding="utf-8")
        except OSError as exc:
            self.error(exc)
            return

        dialog = QDialog(self, windowTitle="Skill MDBind per Codex e Claude")
        dialog.resize(830, 680)
        layout = QVBoxLayout(dialog)
        intro = QLabel(
            "Copia il testo in una chat oppure esporta la skill. Per installarla nel progetto, "
            "metti la cartella mdbind-authoring in .agents/skills per Codex "
            "oppure a .claude/skills per Claude Code."
        )
        intro.setWordWrap(True)
        layout.addWidget(intro)
        preview = QPlainTextEdit(instructions, readOnly=True)
        layout.addWidget(preview)

        def export_skill():
            folder = QFileDialog.getExistingDirectory(dialog, "Scegli dove esportare la cartella della skill")
            if not folder:
                return
            target = Path(folder) / skill.parent.name / skill.name
            try:
                target.parent.mkdir(exist_ok=True)
                with target.open("x", encoding="utf-8") as file:
                    file.write(instructions)
            except FileExistsError:
                QMessageBox.information(dialog, "Skill già presente", f"Il file esiste già.\n{target}")
            except OSError as exc:
                self.error(exc)
            else:
                QMessageBox.information(dialog, "Skill esportata", str(target))

        actions = QHBoxLayout()
        actions.addWidget(self.button("Copia testo", lambda: QApplication.clipboard().setText(instructions)))
        actions.addWidget(self.button("Esporta skill…", export_skill))
        actions.addStretch()
        actions.addWidget(self.button("Chiudi", dialog.accept))
        layout.addLayout(actions)
        dialog.exec()

    def show_help(self):
        path = Path(__file__).with_name("primi_passi.html")
        try:
            guide = path.read_text(encoding="utf-8")
        except OSError as exc:
            self.error(exc)
            return
        dialog = QDialog(self, windowTitle="Guida a MDBind")
        dialog.resize(830, 700)
        browser = QTextBrowser()
        browser.setHtml(guide)
        layout = QVBoxLayout(dialog)
        layout.addWidget(browser)
        layout.addWidget(self.button("Chiudi", dialog.accept))
        dialog.exec()

    def error(self, exc):
        QMessageBox.warning(self, "MDBind", str(exc))

    def path_dialog(self, label, filter_, save=False, suggestion=""):
        picker = QFileDialog.getSaveFileName if save else QFileDialog.getOpenFileName
        path, _ = picker(self, label, suggestion, filter_)
        return Path(path) if path else None

    def confirm_switch(self):
        if not self.dirty():
            return True
        subject = "il valore del campo" if self.editing_field() else "il Markdown"
        choice = QMessageBox.question(
            self, "Modifiche non salvate", f"Salvare {subject} prima di proseguire?",
            QMessageBox.StandardButton.Save | QMessageBox.StandardButton.Discard | QMessageBox.StandardButton.Cancel
        )
        if choice == QMessageBox.StandardButton.Save:
            return self.manual_save()
        return choice == QMessageBox.StandardButton.Discard

    def set_project(self, project):
        self.project, self.binding = project, None
        self.sync_highlight()
        self.context_version += 1
        self.source = self.baseline = None
        self.preview_locations.clear()
        self.preview_issues.clear()
        self.issues_button.hide()
        self.render_status.setToolTip("")
        self.render_status.setText("Anteprima da aggiornare")
        self.drawing_versions.clear()
        self.pdf.close()
        for timer in (self.save_timer, self.markdown_timer, self.pdf_timer):
            timer.stop()
        self.setWindowTitle(f"{project.data['name']} — MDBind")
        self.word_settings_button.setEnabled(True)
        self.rebuild()
        self.schedule_pdf()

    def new_project(self):
        template = self.path_dialog("Seleziona il template", "Documento Word (*.docx)")
        if template:
            path = self.path_dialog("Crea relazione", "Progetto MDBind (*.mdbind);;Progetti compatibili (*.mdbind *.cam.json)", True)
            if path and self.confirm_switch():
                try:
                    self.set_project(Project.create(new_project_path(path), template))
                except Exception as exc:
                    self.error(exc)

    def open_project(self):
        path = self.path_dialog("Apri relazione", "Progetti MDBind (*.mdbind *.cam.json);;JSON (*.json)")
        if path and self.confirm_switch():
            self.open_from_path(path)

    def open_from_path(self, path):
        try:
            self.set_project(Project.open(path))
        except Exception as exc:
            self.error(exc)

    def duplicate(self):
        if self.project and self.manual_save():
            path = self.path_dialog("Duplica relazione", "Progetto MDBind (*.mdbind);;Progetti compatibili (*.mdbind *.cam.json)", True)
            if path:
                try:
                    target = new_project_path(path)
                    self.set_project(self.project.duplicate(target))
                except Exception as exc:
                    self.error(exc)

    def change_template(self):
        if not self.project:
            return
        path = self.path_dialog("Cambia template", "Documento Word (*.docx)")
        if path and self.confirm_switch():
            try:
                report = self.project.change_template(path)
                self.set_project(self.project)
                self.template_report(report)
            except Exception as exc:
                self.error(exc)

    def template_report(self, report):
        """Riepilogo di come sono state ritrovate le associazioni dopo il cambio di template."""
        lines = [f"Ritrovati dal codice CAM: {report['codice']}",
                 f"Ritrovati dal testo prima/dopo: {len(report['testo'])}",
                 f"Nuovi da associare: {len(report['nuovi'])}"]
        details = []
        if report["testo"]:
            details.append("Riconosciuti dal testo (verificare):")
            details += [f"  • {label[:90]}  ({round(score * 100)}%)" for label, score in report["testo"]]
        if report["nuovi"]:
            details.append("Da associare:")
            details += [f"  • {label[:90]}" for label in report["nuovi"]]
        if report["persi"]:
            lines.append(f"Associazioni non ritrovate: {len(report['persi'])} (conservate nel progetto alla voce \"unmatched\")")
            details.append("Non ritrovate nel nuovo template:")
            details += [f"  • {label[:90]}" for label in report["persi"]]
        box = QMessageBox(QMessageBox.Icon.Information if not report["persi"] else QMessageBox.Icon.Warning,
                          "Template cambiato", "\n".join(lines), parent=self)
        if details:
            box.setDetailedText("\n".join(details))
        box.exec()

    def choose_vault(self):
        if self.project:
            directory = QFileDialog.getExistingDirectory(self, "Cartella principale del vault")
            if directory:
                self.project.data["vault"] = self.project.relative(directory)
                self.save_settings()
                self.update_markdown()

    def vault(self):
        value = self.project.data["vault"]
        return self.project.resolve(value) if value else self.project.path.parent

    def toggle_autosave(self):
        if self.project:
            self.project.data["autosave"] = not self.project.data["autosave"]
            self.save_settings()
            self.statusBar().showMessage("Salvataggio automatico " + ("attivo" if self.project.data["autosave"] else "disattivato"), 4000)
            self.editor_changed()

    def rebuild(self, selected=None):
        self.loading = True
        self.expansion_before_filter = None
        self.tree.clear()
        self.field_tables.clear()
        self.field_items.clear()
        active = None
        self.bindings_by_id = {b["id"]: b for b in self.project.data["bindings"]}
        positions = {key: index for index, key in enumerate(self.bindings_by_id, 1)}
        try:
            document = Document(self.project.resolve(self.project.data["template"]))
            outline = list(template_outline(document))
            for node in document.element.body.iter(qn("w:tbl")):
                table = Table(node, document._body)
                for p in node.iter(qn("w:p")):
                    if next(p.iterancestors(qn("w:tbl")), None) is node:
                        field = FIELD.search(Paragraph(p, document._body).text)
                        if field:
                            self.field_tables[field[1]] = table
        except (OSError, PackageNotFoundError):
            outline = [(None, "", key, None) for key in self.bindings_by_id]
        sections = []
        for index_in_outline, (level, title, key, _) in enumerate(outline):
            bookmark = preview_bookmark(index_in_outline)
            if level is not None:
                while sections and sections[-1][0] >= level:
                    sections.pop()
                parent = sections[-1][1] if sections else self.tree
                item = QTreeWidgetItem(parent, [title])
                item.setToolTip(0, title)
                item.setData(0, PREVIEW_ROLE, bookmark)
                sections.append((level, item))
                continue
            if key not in self.bindings_by_id:
                continue
            index, binding = positions[key], self.bindings_by_id[key]
            title = binding["before"].strip() or f"Segnaposto {index}"
            parent = sections[-1][1] if sections else self.tree
            file = self.project.resolve(binding["file"]) if binding["file"] else None
            file_label = (file.name if file.is_file() else "File mancante") if file else "○"
            file_tip = str(file) if file else "Da associare"
            if binding.get("kind") == "field":
                file_label = "✎"
                file_tip = "Campo Word"
            elif binding.get("kind") == "drawing" and not file:
                file_tip = "Schema Excalidraw da associare"
            status = binding["status"]
            if binding.get("kind") == "field":
                status = "Compilato" if binding.get("value", "").strip() else "Da compilare"
            if sections and parent.text(0) == title and parent.data(0, Qt.ItemDataRole.UserRole) is None:
                item = parent
                item.setText(1, status)
                item.setText(2, file_label)
            else:
                item = QTreeWidgetItem(parent, [title, status, file_label])
                item.setData(0, PREVIEW_ROLE, bookmark)
            if binding.get("kind") == "field":
                self.field_items[binding["id"]] = item
            missing = binding.get("kind") != "field" and not binding.get("file")
            item.setIcon(1, status_icon("File da associare" if missing else status))
            item.setToolTip(0, title)
            item.setToolTip(1, f"Segnaposto {index} nel documento Word")
            item.setToolTip(2, file_tip)
            item.setData(0, Qt.ItemDataRole.UserRole, binding["id"])
            if active is None or selected == binding["id"]:
                active = item
        self.tree.expandAll()
        self.loading = False
        if active:
            self.tree.setCurrentItem(active)
        self.filter_tree()

    def current_binding(self, item):
        key = item.data(0, Qt.ItemDataRole.UserRole) if item else None
        return self.bindings_by_id.get(key)

    def select(self, item, previous):
        if self.loading or item is None:
            return
        binding = self.current_binding(item)
        table = self.field_tables.get(binding["id"]) if binding else None
        same_table = table is not None and self.binding and table is self.field_tables.get(self.binding["id"])
        if not same_table and not self.confirm_switch():
            if previous:
                self.loading = True
                self.tree.setCurrentItem(previous)
                self.loading = False
            return
        self.binding = binding
        self.title.setText(item.text(0))
        if binding:
            self.context.setPlainText(f"Prima del segnaposto\n{binding['before'] or '—'}\n\nDopo il segnaposto\n{binding['after'] or '—'}")
            self.state.blockSignals(True)
            self.state.setCurrentText(binding["status"])
            self.state.blockSignals(False)
        else:
            self.context.setPlainText(item.text(0))
        if same_table:
            entry, row, column = self.field_entries[binding["id"]]
            self.field_table.setCurrentCell(row, column)
            entry.setFocus()
        else:
            self.load_editor()
        self.follow_preview_selection()

    def focus_search(self):
        self.search.setFocus()
        self.search.selectAll()

    def matches_content(self, item, binding, query, contents):
        if query in " ".join([item.text(1), item.text(2), item.toolTip(2)]).casefold():
            return True
        if not binding:
            return False
        if binding.get("kind") == "field":
            value = binding.get("value", "")
            if binding["id"] in self.field_entries:
                value = self.field_entries[binding["id"]][0].toPlainText()
            elif binding is self.binding:
                value = self.editor.toPlainText()
            return query in value.casefold()
        if not binding["file"] or binding.get("kind") == "drawing":
            return False
        path = self.project.resolve(binding["file"])
        if path not in contents:
            try:
                value = self.editor.toPlainText() if path == self.source else path.read_text(encoding="utf-8-sig")
                contents[path] = value.casefold()
            except (OSError, UnicodeError):
                contents[path] = ""
        return query in contents[path]

    def filter_tree(self):
        self.search_timer.stop()
        query = self.search.text().casefold().strip()
        choice = self.tree_filter.currentText()
        by_status = self.tree_filter.currentIndex() > 0
        filtering = bool(query or by_status)
        capture = filtering and self.expansion_before_filter is None
        if capture:
            self.expansion_before_filter = set()
        count = 0
        contents = {}

        def walk(item, heading_matches=False):
            nonlocal count
            bookmark = item.data(0, PREVIEW_ROLE)
            if capture and item.isExpanded():
                self.expansion_before_filter.add(bookmark)
            binding = self.current_binding(item)
            heading_matches = heading_matches or bool(query and query in item.text(0).casefold())
            matches = not by_status or item.text(1) == choice
            if choice == "File da associare":
                matches = binding and binding.get("kind") != "field" and not binding["file"]
            matches = matches and (not query or heading_matches or self.matches_content(item, binding, query, contents))
            if matches and binding:
                count += 1
            children = [walk(item.child(i), heading_matches) for i in range(item.childCount())]
            visible = bool(matches or any(children))
            item.setHidden(not visible)
            if filtering and any(children):
                item.setExpanded(True)
            elif not filtering and self.expansion_before_filter is not None:
                item.setExpanded(bookmark in self.expansion_before_filter)
            return visible

        for index in range(self.tree.topLevelItemCount()):
            walk(self.tree.topLevelItem(index))
        if not filtering:
            self.expansion_before_filter = None
        total = len(self.bindings_by_id)
        self.match_count.setText(f"{count} di {total}" if filtering else f"{total} segnaposti")
        self.match_count.setToolTip("Segnaposti corrispondenti ai filtri sul totale del progetto.")

    def change_state(self, state):
        if self.binding:
            self.binding["status"] = state
            self.tree.currentItem().setText(1, state)
            missing = self.binding.get("kind") != "field" and not self.binding.get("file")
            self.tree.currentItem().setIcon(1, status_icon("File da associare" if missing else state))
            # il colore del segnaposto in anteprima dipende dallo stato
            self.save_settings(refresh=self.highlight_box.isChecked())
            self.filter_tree()

    def bind(self):
        if not self.binding or self.editing_field() or not self.confirm_switch():
            return
        drawing = self.editing_drawing()
        path = self.path_dialog("Seleziona schema Excalidraw", "Schema Excalidraw (*.excalidraw)") if drawing else (
            self.path_dialog("Seleziona Markdown", "Markdown (*.md *.markdown)"))
        if path:
            try:
                text = path.read_text(encoding="utf-8-sig")
                if drawing:
                    scene = json.loads(text)
                    if path.suffix.lower() not in DRAWING_EXTENSIONS or not isinstance(scene, dict) or not isinstance(scene.get("elements"), list):
                        raise ValueError("Seleziona un file .excalidraw valido.")
                self.project.bind(self.binding, path)
                item = self.tree.currentItem()
                item.setText(2, path.name)
                item.setToolTip(2, str(path))
                self.load_editor()
                self.filter_tree()
                self.schedule_pdf()
            except Exception as exc:
                self.error(exc)

    def editing_field(self):
        return bool(self.binding and self.binding.get("kind") == "field")

    def editing_drawing(self):
        return bool(self.binding and self.binding.get("kind") == "drawing")

    def load_field_table(self, table):
        widget = self.field_table
        widget.clearContents()
        widget.clearSpans()
        self.field_entries.clear()
        if table is None:
            return
        widget.setRowCount(len(table.rows))
        widget.setColumnCount(len(table.columns))
        locations = {}
        for row_index, row in enumerate(table.rows):
            for column, cell in enumerate(row.cells, row.grid_cols_before):
                locations.setdefault(cell._tc, []).append((row_index, column, cell))
        bindings = self.bindings_by_id
        for group in locations.values():
            row, column, cell = group[0]
            last_row, last_column, _ = group[-1]
            if len(group) > 1:
                widget.setSpan(row, column, last_row - row + 1, last_column - column + 1)
            if not FIELD.search(cell.text):
                item = QTableWidgetItem(cell.text)
                item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                widget.setItem(row, column, item)
                continue
            content = QWidget()
            layout = QVBoxLayout(content)
            layout.setContentsMargins(5, 5, 5, 5)
            for paragraph in cell.paragraphs:
                text = paragraph.text
                field = FIELD.search(text)
                if not field or field[1] not in bindings:
                    if text:
                        label = QLabel(text)
                        label.setTextFormat(Qt.TextFormat.PlainText)
                        label.setWordWrap(True)
                        layout.addWidget(label)
                    continue
                binding = bindings[field[1]]
                label_text = FIELD.sub("…", text).strip()
                if label_text != "…":
                    label = QLabel(label_text)
                    label.setTextFormat(Qt.TextFormat.PlainText)
                    label.setWordWrap(True)
                    layout.addWidget(label)
                editor = QPlainTextEdit(binding.get("value", ""))
                editor.setAccessibleName(binding["before"] or "Campo Word")
                editor.setPlaceholderText("Da compilare")
                editor.setTabChangesFocus(True)
                editor.setFixedHeight(56)
                editor.textChanged.connect(self.editor_changed)
                layout.addWidget(editor)
                self.field_entries[field[1]] = (editor, row, column)
            widget.setCellWidget(row, column, content)
        widget.resizeRowsToContents()
        if self.binding["id"] in self.field_entries:
            _, row, column = self.field_entries[self.binding["id"]]
            widget.setCurrentCell(row, column)

    def field_values(self):
        if self.field_entries:
            return {key: entry[0].toPlainText() for key, entry in self.field_entries.items()}
        return {self.binding["id"]: self.editor.toPlainText()}

    def load_editor(self):
        field = self.editing_field()
        self.source = (self.project.resolve(self.binding["file"])
                       if self.binding and self.binding["file"] and not self.editing_drawing() else None)
        self.baseline = None
        self.conflict_seen = None
        text = ""
        problem = ""
        if field:
            text = self.binding.get("value", "")
            self.baseline = text.encode("utf-8")
        elif self.source:
            try:
                self.baseline = self.source.read_bytes()
                text = normalized(self.baseline.decode("utf-8-sig"))
                check_integrity(self.project, self.source, text)
            except (OSError, ValueError) as exc:
                problem = str(exc)
        self.loading = True
        self.load_field_table(self.field_tables.get(self.binding["id"]) if field else None)
        self.highlight.setDocument(None if field else self.editor.document())
        self.editor.setFont(QFont("Segoe UI" if field else "Cascadia Mono", 10))
        self.editor.setPlaceholderText("Inserisci il valore da riportare nel documento Word." if field else "")
        self.editor.setPlainText(text)
        self.editor.setReadOnly(bool(problem) or self.baseline is None or self.read_only())
        self.loading = False
        self.change_mode()
        if problem:
            self.warnings.setText(problem)
        self.show_editor_status()

    def read_only(self):
        return bool(self.source and self.project.data["protection"].get(self.project.relative(self.source), {}).get("whole"))

    def dirty(self):
        if self.editing_field():
            values = self.field_values()
            return any(values[b["id"]] != b.get("value", "") for b in self.project.data["bindings"]
                       if b["id"] in values)
        if self.baseline is None:
            return False
        try:
            return self.editor.toPlainText() != normalized(self.baseline.decode("utf-8-sig"))
        except UnicodeError:
            return False

    def show_editor_status(self):
        message = "Associa un file Markdown al criterio" if self.binding else "Sezione del template Word"
        if self.editing_field():
            message = "Campo Word  ·  " + ("Modifiche non salvate" if self.dirty() else
                                             "Salvato" if self.binding.get("value") else "Da compilare")
        elif self.editing_drawing():
            message = "Schema Excalidraw"
        elif self.source:
            state = "Modifiche non salvate" if self.dirty() else ("Sola lettura" if self.editor.isReadOnly() else "Salvato")
            message = f"{self.source.name}  ·  {state}"
        self.editor_status.setText(message)

    def editor_changed(self):
        if not self.loading:
            self.show_editor_status()
            self.markdown_timer.start()
            self.schedule_pdf()
            if self.project and self.project.data["autosave"] and self.dirty():
                self.save_timer.start()

    def change_mode(self):
        field = self.editing_field()
        drawing = self.editing_drawing()
        table = field and bool(self.field_entries)
        choice = self.mode.currentIndex()
        self.mode_bar.setVisible(not field and not drawing)
        self.state.setVisible(bool(self.binding) and not field)
        self.bind_button.setEnabled(bool(self.binding) and not field)
        self.bind_button.setText("Associa o ricollega schema" if drawing else "Associa o ricollega Markdown")
        self.bind_button.setToolTip("Collega un file .excalidraw al segnaposto selezionato." if drawing else
                                    "Collega un file .md al criterio selezionato nell’albero.")
        self.field_save.setVisible(field)
        self.field_save.setText("Salva campi tabella" if table else "Salva campo")
        self.field_table.setVisible(table)
        self.editor_area.setVisible(not table)
        self.editor.setVisible(not drawing and (field or choice != 0))
        self.preview.setVisible(drawing or (not field and choice != 1))
        self.visual_tip.setVisible(not field and not drawing and choice == 0)
        self.editor_tools.setVisible(not field and not drawing and choice != 0)
        if hasattr(self, "markdown_timer"):
            self.update_markdown()

    def update_markdown(self):
        if self.editing_drawing():
            file = self.binding["file"]
            if file:
                path = self.project.resolve(file)
                href = html.escape(path.as_uri(), quote=True)
                self.preview.setHtml(f'<p><a href="{href}">Apri {html.escape(path.name)}</a></p>')
            else:
                self.preview.setPlainText("Associa un file .excalidraw per visualizzarlo nella relazione impaginata.")
            self.warnings.clear()
            return
        if not self.source or self.baseline is None:
            self.preview.clear()
            self.warnings.clear()
            return
        try:
            text = self.editor.toPlainText()
            lines = text.split("\n")
            renderer = Markdown(self.vault())
            tokens = renderer.parse(text, self.source)
            pieces = []
            self.visual_ranges = {}
            visual = self.mode.currentIndex() == 0 and not self.editor.isReadOnly()
            protected = set()
            within = False
            for index, line in enumerate(lines):
                if "<!-- cam:protetto -->" in line:
                    within = True
                if within:
                    protected.add(index)
                if "<!-- /cam:protetto -->" in line:
                    within = False
            for token in tokens:
                if visual and token.type in ("paragraph_open", "heading_open", "table_open") and token.level == 0 and token.map and not token.meta.get("embedded"):
                    start, end = token.map
                    raw = "\n".join(lines[start:end])
                    body = re.sub(r"^#{1,6} +", "", raw)
                    table = token.type == "table_open"
                    safe = all(re.fullmatch(r" *\|[^\\`]+\| *", line) for line in lines[start:end]) if table else bool(
                        "\n" not in body and re.fullmatch(r"[^\[\]`*!<>_~\\#|&]+", body))
                    if safe and protected.isdisjoint(range(start, end)):
                        edit = Token("cam_edit", "", 0)
                        edit.meta.update(line=start, label="Modifica tabella" if table else "Modifica testo")
                        self.visual_ranges[start] = (end, raw, table)
                        pieces.append(edit)
                pieces.append(token)
            rendered = renderer.engine.renderer.render(pieces, renderer.engine.options, {})
            self.preview.setHtml("<style>body{font-family:Segoe UI;font-size:11pt} th,td{padding:6px;border:1px solid #8394a2} pre{white-space:pre-wrap}</style>" + rendered)
            self.warnings.setText("\n".join(dict.fromkeys(renderer.issues)))
        except Exception as exc:
            self.warnings.setText(str(exc))

    def follow(self, url):
        if url.scheme() != "cam-edit":
            if url.scheme() in ("http", "https", "file"):
                QDesktopServices.openUrl(url)
            return
        if self.editor.isReadOnly():
            return
        index = int(url.path())
        if index not in self.visual_ranges:
            return
        end, original, table = self.visual_ranges[index]
        if "\n".join(self.editor.toPlainText().split("\n")[index:end]) != original:
            self.update_markdown()
            return
        if table:
            self.edit_table(index, original)
            return
        block = self.editor.document().findBlockByNumber(index)
        line = block.text()
        match = re.match(r"^(#{1,6} +)?(.*)$", line)
        text, accepted = QInputDialog.getText(self, "Modifica testo", "Testo del blocco", text=match[2])
        if accepted:
            if not re.fullmatch(r"[^\[\]`*!<>_~\\#|&]+", text):
                self.error("Per inserire sintassi Markdown usa la modalità Sorgente.")
                return
            cursor = self.editor.textCursor()
            cursor.setPosition(block.position() + len(match[1] or ""))
            cursor.movePosition(cursor.MoveOperation.EndOfBlock, cursor.MoveMode.KeepAnchor)
            cursor.insertText(text)

    def edit_table(self, start, original):
        lines = original.split("\n")
        rows = [line.strip().split("|")[1:-1] for line in [lines[0], *lines[2:]]]
        columns = len(rows[0])
        if any(len(row) != columns for row in rows):
            self.error("Per modificare una tabella con righe irregolari usa la modalità Sorgente.")
            return
        dialog = QDialog(self, windowTitle="Modifica tabella Markdown")
        dialog.resize(620, 350)
        grid = QTableWidget(len(rows), columns)
        layout = QVBoxLayout(dialog)
        layout.addWidget(grid)
        for row, cells in enumerate(rows):
            for col, value in enumerate(cells):
                grid.setItem(row, col, QTableWidgetItem(value.strip()))
        layout.addWidget(self.row(self.button("Annulla", dialog.reject), self.button("Applica", dialog.accept)))
        while dialog.exec():
            values = [[grid.item(row, col).text() for col in range(columns)] for row in range(len(rows))]
            if any(any(symbol in value for symbol in ("|", "\n", "\r", "\\")) for row in values for value in row):
                self.error("Per inserire barre verticali, escape o interruzioni di riga usa la modalità Sorgente.")
                continue
            for row, cells in enumerate(rows):
                line_index = row + (row > 0)
                segments = lines[line_index].split("|")
                for col, old in enumerate(cells):
                    if values[row][col] != old.strip():
                        segments[col + 1] = f" {values[row][col]} "
                lines[line_index] = "|".join(segments)
            doc = self.editor.document()
            cursor = self.editor.textCursor()
            cursor.setPosition(doc.findBlockByNumber(start).position())
            last = doc.findBlockByNumber(start + len(lines) - 1)
            cursor.setPosition(last.position() + last.length() - 1, cursor.MoveMode.KeepAnchor)
            cursor.insertText("\n".join(lines))
            return

    def insert_source(self, text):
        if not self.editor.isReadOnly():
            self.editor.textCursor().insertText(text)
            self.editor.setFocus()

    @staticmethod
    def marked(text, color):
        if color == "giallo":
            return f"=={text}=="
        return f'<mark style="background: {MARK_COLORS[color][0]};">{text}</mark>'

    def mark_text(self, color=None, remove=False):
        """Evidenzia, cambia colore o toglie l’evidenziazione al testo scelto nell’editor o nell’anteprima."""
        color = color or self.mark_choice
        if self.editor.isReadOnly() or self.editing_field() or not self.source:
            self.error("Apri un capitolo Markdown modificabile per evidenziare il testo.")
            return
        cursor = self.editor.textCursor()
        text = self.editor.toPlainText()
        if cursor.hasSelection():
            start, end = cursor.selectionStart(), cursor.selectionEnd()
        else:
            chosen = self.preview.textCursor().selectedText().replace("\u2029", " ").strip()
            if not chosen:
                self.error("Seleziona il testo da evidenziare nell’editor o nell’anteprima del capitolo.")
                return
            gap = r"(?:[\s*_`~=\[\]]|<[^>]*>)*"
            words = [re.escape(word) for word in chosen.split()]
            match = re.search(gap.join(words), text)
            if not match:
                self.error("Non trovo il testo selezionato nel Markdown: selezionalo direttamente nell’editor.")
                return
            start, end = match.span()
        while start < end and text[start].isspace():
            start += 1
        while end > start and text[end - 1].isspace():
            end -= 1
        selected = text[start:end]
        inner = current = None
        html_open = MARK_HTML.match(selected)
        if selected.startswith("==") and selected.endswith("==") and len(selected) > 4:
            inner, current = selected[2:-2], "giallo"
        elif html_open and selected.endswith("</mark>"):
            inner, current = selected[html_open.end():-len("</mark>")], mark_color(html_open[1])
        elif text[max(0, start - 2):start] == "==" and text[end:end + 2] == "==":
            start, end, inner, current = start - 2, end + 2, selected, "giallo"
        else:
            before = list(MARK_HTML.finditer(text, 0, start))
            if before and before[-1].end() == start and text.startswith("</mark>", end):
                inner, current = selected, mark_color(before[-1][1])
                start, end = before[-1].start(), end + len("</mark>")
        if inner is not None:
            replacement = inner if remove or current == color else self.marked(inner, color)
        elif remove:
            return
        else:
            replacement = self.marked(selected, color)
        cursor.setPosition(start)
        cursor.setPosition(end, cursor.MoveMode.KeepAnchor)
        cursor.insertText(replacement)
        # lascia selezionato il testo, così un secondo clic toglie l’evidenziazione
        cursor.setPosition(start)
        cursor.setPosition(start + len(replacement), cursor.MoveMode.KeepAnchor)
        self.editor.setTextCursor(cursor)

    def choose_mark(self, color):
        """Sceglie il colore dell’evidenziatore e lo applica al testo selezionato."""
        self.mark_choice = color
        for button in self.mark_buttons:
            button.setIcon(mark_icon(color))
        self.mark_text(color)

    def mark_button(self, tooltip):
        """Evidenziatore con menu dei colori: clic applica l’ultimo colore scelto."""
        button = QToolButton(toolTip=tooltip)
        button.setAccessibleName("Evidenzia testo")
        button.setMinimumSize(44, 30)
        button.setIcon(mark_icon(self.mark_choice))
        button.setIconSize(QSize(20, 20))
        button.setPopupMode(QToolButton.ToolButtonPopupMode.MenuButtonPopup)
        menu = QMenu(button)
        for name in MARK_COLORS:
            action = menu.addAction(mark_icon(name), name.capitalize())
            action.triggered.connect(lambda checked=False, c=name: self.choose_mark(c))
        menu.addSeparator()
        menu.addAction("Togli evidenziazione").triggered.connect(lambda: self.mark_text(remove=True))
        button.setMenu(menu)
        button.clicked.connect(lambda: self.mark_text())
        self.mark_buttons.append(button)
        return button

    def wrap(self, marker):
        cursor = self.editor.textCursor()
        self.insert_source(marker + (cursor.selectedText() or "testo") + marker)

    def manual_save(self, checked=False, quiet=False):
        if not self.project:
            return True
        try:
            if self.editing_field() and self.dirty():
                values = self.field_values()
                changed = [(b, b.get("value", "")) for b in self.project.data["bindings"] if b["id"] in values]
                for binding, _ in changed:
                    binding["value"] = values[binding["id"]]
                try:
                    self.project.save()
                except Exception:
                    for binding, previous in changed:
                        binding["value"] = previous
                    raise
                for key, value in values.items():
                    self.field_items[key].setText(1, "Compilato" if value.strip() else "Da compilare")
                    self.field_items[key].setIcon(1, status_icon("Compilato" if value.strip() else "Da compilare"))
            else:
                if self.dirty():
                    if self.editor.isReadOnly():
                        raise ValueError("Il Markdown è in sola lettura.")
                    text = self.editor.toPlainText()
                    check_integrity(self.project, self.source, text)
                    self.baseline = save_markdown(self.source, self.baseline, text)
                    self.conflict_seen = None
                self.project.save()
            self.show_editor_status()
            if self.tree_filter.currentIndex() or self.search.text():
                self.filter_tree()
            return True
        except Exception as exc:
            if quiet:
                self.editor_status.setText(str(exc))
            else:
                self.error(exc)
            return False

    def autosave(self):
        if self.project and self.project.data["autosave"]:
            self.manual_save(quiet=True)

    @staticmethod
    def file_version(path):
        try:
            info = path.stat()
            return info.st_mtime_ns, info.st_size
        except OSError:
            return None

    def bound_files_changed(self):
        """Markdown associati modificati da fuori (Obsidian, altri editor) dall'ultimo controllo."""
        if not self.project:
            self.file_versions.clear()
            return []
        current = {}
        for binding in self.project.data["bindings"]:
            if binding.get("file") and binding.get("kind") != "field":
                path = self.project.resolve(binding["file"])
                current[path] = self.file_version(path)
        changed = [path for path, version in current.items()
                   if path in self.file_versions and self.file_versions[path] != version and path != self.source]
        self.file_versions = current
        return changed

    def ask_conflict(self, changed):
        """Il file aperto è cambiato su disco mentre ci sono modifiche non salvate nell'editor."""
        box = QMessageBox(QMessageBox.Icon.Warning, "Modifica esterna",
                          f"«{self.source.name}» è stato modificato fuori da MDBind, "
                          "ma nell'editor ci sono modifiche non salvate.\nQuale versione vuoi tenere?", parent=self)
        disk = box.addButton("Carica la versione su disco", QMessageBox.ButtonRole.AcceptRole)
        mine = box.addButton("Tieni la mia", QMessageBox.ButtonRole.RejectRole)
        compare = box.addButton("Confronta…", QMessageBox.ButtonRole.ActionRole)
        box.setInformativeText("Caricando la versione su disco, il tuo testo viene salvato accanto al file come "
                               "copia .conflitto.bak. Tenendo la tua, al prossimo salvataggio sostituirà quella su disco.")
        box.exec()
        if box.clickedButton() is disk:
            backup = self.source.with_suffix(self.source.suffix + ".conflitto.bak")
            atomic_write(backup, self.editor.toPlainText().encode("utf-8"))
            self.load_editor()
            self.statusBar().showMessage(f"Caricata la versione su disco. Il tuo testo è in {backup.name}", 8000)
        elif box.clickedButton() is mine:
            self.baseline = changed
            self.editor_status.setText("Tenuta la tua versione: salva per sostituire quella su disco.")
        elif box.clickedButton() is compare:
            self.resolve_conflict()

    def external_change(self):
        changed_files = self.bound_files_changed()
        if changed_files:
            names = ", ".join(path.name for path in changed_files[:3]) + ("…" if len(changed_files) > 3 else "")
            self.statusBar().showMessage(f"Aggiornato da fuori: {names}", 6000)
            if self.search.text():
                self.filter_tree()
            self.schedule_pdf()
        changed_drawing = False
        for path, version in self.drawing_versions.items():
            current = drawing_version(path)
            if current != version:
                self.drawing_versions[path] = current
                changed_drawing = True
        if changed_drawing:
            self.schedule_pdf()
        if self.source and self.baseline is None and self.source.is_file():
            self.load_editor()
            self.schedule_pdf()
        elif self.source and self.baseline is not None:
            try:
                changed = self.source.read_bytes()
            except OSError as exc:
                self.editor_status.setText(str(exc))
                return
            if changed != self.baseline:
                if changed != self.conflict_seen:
                    self.conflict_seen = changed
                    if self.dirty():
                        self.editor_status.setText("Conflitto su disco. Usa «Risolvi modifica esterna» nel menu Markdown.")
                        self.ask_conflict(changed)
                    else:
                        self.load_editor()
                        self.statusBar().showMessage(f"Ricaricato da fuori: {self.source.name}", 6000)
                    self.schedule_pdf()
                elif not self.dirty():
                    self.load_editor()

    def comparison(self, title, original, proposed):
        delta = difflib.HtmlDiff(wrapcolumn=78).make_table(original.splitlines(), proposed.splitlines(), "Versione corrente", "Versione proposta", context=True)
        dialog = QDialog(self, windowTitle=title)
        dialog.resize(1050, 610)
        diff = QTextBrowser()
        diff.setHtml("<style>.diff_add{background:#bfeec9;color:#142c1b}.diff_sub{background:#ffd4d7;color:#351c20}.diff_chg{background:#ffe7a4;color:#35270a}</style>" + delta)
        layout = QVBoxLayout(dialog)
        layout.addWidget(diff)
        layout.addWidget(self.row(self.button("Annulla", dialog.reject), self.button("Conferma", dialog.accept)))
        return bool(dialog.exec())

    def resolve_conflict(self):
        if not self.source or self.baseline is None:
            return
        try:
            changed = self.source.read_bytes()
            if changed == self.baseline:
                self.statusBar().showMessage("Nessuna modifica esterna", 3000)
                return
            disk = normalized(changed.decode("utf-8-sig"))
            check_integrity(self.project, self.source, disk)
            if self.comparison("Carica versione su disco", self.editor.toPlainText(), disk):
                if self.dirty():
                    backup = self.source.with_suffix(self.source.suffix + ".conflitto.bak")
                    atomic_write(backup, self.editor.toPlainText().encode("utf-8"))
                self.load_editor()
        except Exception as exc:
            self.error(exc)

    def protect(self):
        if not self.source or self.baseline is None:
            return
        options = ["Blocca il file intero", "Registra le sezioni delimitate", "Rimuovi il controllo registrato"]
        mode, accepted = QInputDialog.getItem(self, "Protezione normativa",
                                               "Sezioni: racchiudi il testo con <!-- cam:protetto --> e <!-- /cam:protetto -->.",
                                               options, editable=False)
        if not accepted or not self.confirm_switch():
            return
        rules = self.project.data["protection"]
        key = self.project.relative(self.source)
        try:
            text = normalized(self.source.read_text(encoding="utf-8-sig"))
            if mode == options[2]:
                rules.pop(key, None)
            else:
                whole = mode == options[0]
                if key in rules:
                    check_integrity(self.project, self.source, text)
                if not whole and not protected_parts(text):
                    raise ValueError("Il file non contiene sezioni delimitate.")
                rules[key] = dict(whole=whole, digest=protected_digest(text, whole))
            self.save_settings()
            self.load_editor()
        except Exception as exc:
            self.error(exc)

    def import_markdown(self):
        if not self.source or self.editor.isReadOnly():
            return
        option, accepted = QInputDialog.getItem(self, "Importa Markdown aggiornato", "Origine", ["Incolla testo", "Apri file"], editable=False)
        if not accepted:
            return
        try:
            if option == "Apri file":
                path = self.path_dialog("Apri Markdown aggiornato", "Markdown (*.md *.markdown)")
                if not path:
                    return
                proposed = path.read_text(encoding="utf-8-sig")
            else:
                proposed, accepted = QInputDialog.getMultiLineText(self, "Importa Markdown aggiornato", "Markdown proposto")
                if not accepted:
                    return
            proposed = normalized(proposed)
            original = self.editor.toPlainText()
            check_integrity(self.project, self.source, proposed)
            original_parts = protected_parts(original)
            proposed_parts = protected_parts(proposed)
            if original_parts and original_parts != proposed_parts:
                raise ValueError("La proposta modifica una sezione normativa protetta.")
            if self.comparison("Confronta Markdown aggiornato", original, proposed):
                # Conserva anche l’eventuale versione locale ancora in lavorazione.
                backup = self.source.with_suffix(self.source.suffix + ".prima-importazione.bak")
                atomic_write(backup, original.encode("utf-8"))
                cursor = self.editor.textCursor()
                cursor.select(cursor.SelectionType.Document)
                cursor.insertText(proposed)
                self.manual_save()
        except Exception as exc:
            self.error(exc)

    def current_markdown(self):
        if self.source is None or self.baseline is None:
            return None
        text = self.editor.toPlainText()
        title = self.title.text()
        return text if title in text.splitlines()[:5] or any(
            line.lstrip("# ").strip() == title for line in text.splitlines()[:5]
        ) else f"# {title}\n\n{text}"

    def copy_markdown(self):
        text = self.current_markdown()
        if text is not None:
            QApplication.clipboard().setText(text)
            self.statusBar().showMessage("Markdown copiato", 3000)

    def export_markdown(self):
        text = self.current_markdown()
        if text is not None:
            path = self.path_dialog("Esporta criterio", "Markdown (*.md)", True, self.source.name)
            if path:
                try:
                    sources = {self.project.resolve(b["file"]) for b in self.project.data["bindings"] if b["file"]}
                    if path.resolve() in sources:
                        raise ValueError("Scegli un file di destinazione distinto dal Markdown associato.")
                    atomic_write(path, text.encode("utf-8"))
                except Exception as exc:
                    self.error(exc)

    def export_package(self):
        if not self.project:
            return
        bindings = [b for item in self.tree.selectedItems() if (b := self.current_binding(item)) and b["file"]]
        if not bindings:
            self.error("Seleziona uno o più criteri associati.")
            return
        path = self.path_dialog("Esporta criteri selezionati", "Archivio ZIP (*.zip)", True)
        if not path:
            return
        try:
            from os.path import commonpath

            overrides = self.overrides()
            vault = self.vault()
            renderer = Markdown(vault, overrides)
            contents = {}
            sources = []
            for binding in bindings:
                source = self.project.resolve(binding["file"])
                text = overrides[source] if source in overrides else source.read_text(encoding="utf-8-sig")
                check_integrity(self.project, source, text)
                renderer.parse(text, source)
                contents[source] = text.encode("utf-8")
                sources.append((binding, source))
            if renderer.issues:
                raise ValueError("\n".join(dict.fromkeys(renderer.issues)))
            for resource in renderer.resources - contents.keys():
                contents[resource] = resource.read_bytes()
            root = Path(commonpath([vault, *(file.parent for file in contents)]))
            with TemporaryDirectory() as temporary:
                archive = Path(temporary) / "criteri.zip"
                with zipfile.ZipFile(archive, "w", zipfile.ZIP_DEFLATED) as bundle:
                    metadata = {"progetto": self.project.data["name"], "criteri": []}
                    for file, data in contents.items():
                        bundle.writestr("vault/" + file.relative_to(root).as_posix(), data)
                    index = ["# " + self.project.data["name"]]
                    for binding, source in sources:
                        name = "vault/" + source.relative_to(root).as_posix()
                        title = binding["before"] or source.stem
                        index.append(f"- [{title}](<{name}>) — {binding['status']}")
                        metadata["criteri"].append(dict(titolo=title, file=name, stato=binding["status"]))
                    bundle.writestr("Indice.md", "\n".join(index))
                    bundle.writestr("Progetto.json", json.dumps(metadata, ensure_ascii=False, indent=2))
                atomic_write(path, archive.read_bytes())
        except Exception as exc:
            self.error(exc)

    def obsidian(self):
        if not self.project:
            return
        folder = self.vault()
        if not self.project.data["vault"] and self.source:
            folder = next((parent for parent in self.source.parents if (parent / ".obsidian").is_dir()),
                          self.source.parent)
        folder = folder.resolve()
        if not folder.is_dir():
            self.error(f"Cartella dei contenuti non trovata.\n{folder}")
            return
        vault_id = obsidian_vault_id(folder)
        if vault_id:
            query = urlencode({"vault": vault_id}, quote_via=quote)
            url = QUrl.fromEncoded(f"obsidian://open?{query}".encode("ascii"))
        else:
            url = QUrl("obsidian://choose-vault")
        if not QDesktopServices.openUrl(url):
            self.error("Impossibile avviare Obsidian. Verifica che sia installato.")
        elif not vault_id:
            QApplication.clipboard().setText(str(folder))
            self.statusBar().showMessage("Percorso copiato. In Obsidian scegli «Apri cartella come vault».", 15000)

    def toggle_highlight(self, checked):
        if self.project:
            self.project.data.setdefault("content", {})["preview_colors"] = bool(checked)
            self.save_settings()

    def reload_template(self):
        """Riapplica il template originale (lo stesso file, modificato a mano) conservando le associazioni."""
        if not self.project or not self.confirm_switch():
            return
        original = self.project.data.get("original")
        path = self.project.resolve(original) if original else None
        if not path or not path.is_file():
            self.error("Il template originale non è più nel percorso salvato. Usa «Cambia template…» nel menu Progetto.")
            return
        try:
            report = self.project.change_template(path)
            self.set_project(self.project)
            self.template_report(report)
        except Exception as exc:
            self.error(exc)

    def reload_markdowns(self):
        """Rilegge tutti i Markdown associati e rigenera l’anteprima."""
        if not self.project:
            return
        self.file_versions.clear()
        if self.source and self.baseline is not None:
            try:
                changed = self.source.read_bytes()
            except OSError as exc:
                self.error(exc)
                return
            if changed != self.baseline:
                if self.dirty():
                    self.conflict_seen = changed
                    self.ask_conflict(changed)
                else:
                    self.load_editor()
        self.bound_files_changed()
        self.filter_tree()
        self.render()
        self.statusBar().showMessage("Markdown riletti dal disco", 4000)

    def sync_highlight(self):
        self.highlight_box.blockSignals(True)
        self.highlight_box.setEnabled(bool(self.project))
        for tool in (self.template_button, self.markdown_button):
            tool.setEnabled(bool(self.project))
        self.highlight_box.setChecked(bool(content_options((self.project.data if self.project else {}).get("content"))["preview_colors"]))
        self.highlight_box.blockSignals(False)
        self.legend.setVisible(self.highlight_box.isChecked())

    def save_settings(self, refresh=True):
        try:
            self.project.save()
            if refresh:
                self.schedule_pdf()
        except Exception as exc:
            self.error(exc)

    def fields(self, title, spec, values, defaults=None):
        dialog = QDialog(self, windowTitle=title)
        form = QFormLayout(dialog)
        fields = {}
        for key, label, kind in spec:
            value = values.get(key)
            if isinstance(kind, tuple):
                widget = QComboBox()
                widget.addItems(((defaults or {}).get(key, ""), *kind))
                if value in kind:
                    widget.setCurrentIndex(kind.index(value) + 1)
            else:
                widget = QLineEdit()
                if value is not None:
                    widget.setText((",".join(map(str, value)) if isinstance(value, list) else
                                    ("Sì" if value else "No") if isinstance(value, bool) else str(value)))
            form.addRow(label, widget)
            fields[key] = (widget, kind)
        form.addRow(self.row(self.button("Annulla", dialog.reject), self.button("Salva", dialog.accept)))
        while dialog.exec():
            try:
                result = {}
                for key, (widget, kind) in fields.items():
                    if isinstance(kind, tuple):
                        text = widget.currentText() if widget.currentIndex() else ""
                    else:
                        text = widget.text().strip()
                    if not text:
                        continue
                    if kind is bool:
                        result[key] = {"sì": True, "si": True, "no": False}[text.casefold()]
                    elif kind is float:
                        result[key] = float(text.replace(",", "."))
                        if not -1000 <= result[key] <= 10000:
                            raise ValueError
                    elif kind is list:
                        result[key] = [float(entry) for entry in text.split(",")]
                        if not all(0 < value <= 10000 for value in result[key]):
                            raise ValueError
                    elif key == "color":
                        if not re.fullmatch(r"#?[a-fA-F0-9]{6}", text):
                            raise ValueError
                        result[key] = text
                    else:
                        result[key] = text
                if any(result.get(key, 1) <= 0 for key in ("size", "line_spacing", "width")):
                    raise ValueError
                return result
            except (KeyError, ValueError):
                self.error("Verifica i valori numerici, il colore RGB esadecimale e i campi Sì/No.")
        return None

    def word_output_settings(self):
        if not self.project:
            return
        try:
            document = Document(self.project.resolve(self.project.data["template"]))
        except (OSError, PackageNotFoundError) as exc:
            self.error(exc)
            return
        paragraph_styles = tuple(style.name for style in document.styles if style.type == WD_STYLE_TYPE.PARAGRAPH)
        table_styles = tuple(style.name for style in document.styles if style.type == WD_STYLE_TYPE.TABLE)
        labels = dict(zip(STYLE_NAMES, STYLE_LABELS))
        roles = [name for name in STYLE_NAMES if name != "Title"]
        spec = [(name, labels[name], paragraph_styles) for name in roles]
        spec.append(("table_style", "Stile tabella", table_styles))
        defaults = {name: f"Predefinito · {name}" for name in roles}
        defaults["table_style"] = "Predefinito · Table Grid" if "Table Grid" in table_styles else "Predefinito del template"
        tables = self.project.data.get("tables", {}).copy()
        values = dict(self.project.data.get("style_map", {}), table_style=tables.get("style"))
        options = self.fields("Output Word · Stili predefiniti", spec, values, defaults)
        if options is None:
            return
        tables.pop("style", None)
        if table_style := options.pop("table_style", None):
            tables["style"] = table_style
        self.project.data.update(style_map=options, tables=tables)
        self.save_settings()

    def styles(self):
        if not self.project:
            return
        names = STYLE_LABELS
        selected, accepted = QInputDialog.getItem(self, "Stili Word", "Stile", names, editable=False)
        if accepted:
            name = STYLE_NAMES[names.index(selected)]
            document = Document(self.project.resolve(self.project.data["template"]))
            name = mapped_style(document, self.project.data.get("style_map", {}).get(name), name,
                                WD_STYLE_TYPE.PARAGRAPH)
            spec = [("name", "Famiglia carattere", str), ("size", "Dimensione in pt", float), ("color", "Colore RGB esadecimale", str),
                    ("bold", "Grassetto (Sì/No)", bool), ("italic", "Corsivo (Sì/No)", bool),
                    ("alignment", "Allineamento", ("sinistra", "centro", "destra", "giustificato")),
                    ("line_spacing", "Interlinea multipla", float), ("space_before", "Spazio prima in pt", float),
                    ("space_after", "Spazio dopo in pt", float), ("left_indent", "Rientro sinistro in pt", float),
                    ("right_indent", "Rientro destro in pt", float), ("first_line_indent", "Prima riga in pt", float),
                    ("tabs", "Tabulazioni in pt separate da virgole", list),
                    ("keep_with_next", "Mantieni con successivo (Sì/No)", bool),
                    ("page_break_before", "Interruzione prima (Sì/No)", bool)]
            options = self.fields(selected, spec, self.project.data["styles"].get(name, {}))
            if options is not None:
                self.project.data["styles"][name] = options
                self.save_settings()

    def table_settings(self):
        if self.project:
            document = Document(self.project.resolve(self.project.data["template"]))
            styles = tuple(style.name for style in document.styles if style.type == WD_STYLE_TYPE.TABLE)
            options = self.fields("Tabelle Word", [("style", "Stile dal template", styles),
                                  ("alignment", "Allineamento", ("sinistra", "centro", "destra")),
                                  ("widths", "Pesi colonne separati da virgole", list),
                                  ("repeat_header", "Ripeti intestazione (Sì/No)", bool),
                                  ("split_rows", "Consenti interruzione righe (Sì/No)", bool)],
                                  self.project.data.get("tables", {}))
            if options is not None:
                self.project.data["tables"] = options
                self.save_settings()

    def image_settings(self):
        if self.project:
            options = self.fields("Immagini Word", [("width", "Larghezza massima in pixel", float),
                                  ("alignment", "Allineamento", ("sinistra", "centro", "destra")),
                                  ("captions", "Didascalie numerate dal testo alternativo (Sì/No)", bool)],
                                  self.project.data.get("images", {}))
            if options is not None:
                self.project.data["images"] = options
                self.save_settings()

    def header_settings(self):
        if not self.project:
            return
        document = Document(self.project.resolve(self.project.data["template"]))
        number, accepted = QInputDialog.getInt(self, "Intestazioni e piè di pagina", "Sezione Word", 1, 1, len(document.sections))
        if not accepted:
            return
        kind, accepted = QInputDialog.getItem(self, "Intestazioni e piè di pagina", "Posizione",
                                               ["Intestazione", "Piè di pagina"], editable=False)
        if not accepted:
            return
        variants = {"Predefinita / dispari": "", "Prima pagina": "first_page_", "Pagine pari": "even_page_"}
        variant, accepted = QInputDialog.getItem(self, "Intestazioni e piè di pagina", "Pagine", list(variants), editable=False)
        if not accepted:
            return
        identity = dict(section=number - 1, type="header" if kind == "Intestazione" else "footer", variant=variants[variant])
        entries = self.project.data["headers"]
        previous = next((item for item in entries if all(item[key] == value for key, value in identity.items())), {})
        text, accepted = QInputDialog.getMultiLineText(self, kind, "Testo aggiuntivo. Campi: {PAGE}, {NUMPAGES}", previous.get("text", ""))
        if not accepted:
            return
        logo, accepted = QInputDialog.getText(self, kind, "Percorso logo (facoltativo)", text=previous.get("logo", ""))
        if not accepted:
            return
        if previous:
            entries.remove(previous)
        if text or logo:
            entries.append(dict(identity, text=text, logo=logo))
        self.save_settings()

    def content_settings(self):
        if not self.project:
            return
        spec = [("hide_callouts", "Escludi i callout Obsidian > [!tipo] (Sì/No)", bool),
                ("keep_callouts", "Callout da stampare come citazione (tipi separati da virgole)", str),
                ("hide_comments", "Escludi i commenti Obsidian %% … %% (Sì/No)", bool),
                ("local_links", "Link ai file del vault", ("testo", "collegamento")),
                ("strip_heading_numbers", "Togli i numeri scritti a mano nei titoli (Sì/No)", bool),
                ("forbidden", "Testi vietati in esportazione (separati da ;)", str)]
        values = content_options(self.project.data.get("content"))
        options = self.fields("Note di lavoro, link e controlli", spec, values,
                              {"local_links": "Predefinito · testo"})
        if options is not None:
            options.setdefault("keep_callouts", "")
            options.setdefault("forbidden", "")
            options["preview_colors"] = bool(values["preview_colors"])  # gestita dalla spunta "Evidenzia segnaposti"
            self.project.data["content"] = options
            self.save_settings()

    def heading_settings(self):
        binding = self.binding
        if not self.project or not binding or binding.get("kind") in ("field", "drawing"):
            self.error("Seleziona nell’albero un segnaposto Markdown.")
            return
        spec = [("heading_base", "Stile Word del titolo # (1-6)", float),
                ("skip_title", "Ometti il primo titolo del file (Sì/No)", bool)]
        values = dict(heading_base=binding.get("heading_base", 1), skip_title=binding.get("skip_title", False))
        while (options := self.fields("Titoli del segnaposto", spec, values)) is not None:
            base = options.get("heading_base", 1)
            if base != int(base) or not 1 <= base <= 6:
                self.error("Indica un livello intero da 1 a 6.")
                continue
            binding["heading_base"] = int(base)
            binding["skip_title"] = options.get("skip_title", False)
            self.save_settings()
            return

    def overrides(self):
        if self.editing_field() or not self.dirty():
            return {}
        original = normalized(self.baseline.decode("utf-8-sig"))
        revised = self.editor.toPlainText()
        try:
            protected = protected_parts(original)
            if protected and protected != protected_parts(revised):
                raise ValueError("La modifica interessa una sezione protetta.")
        except ValueError as exc:
            raise ValueError(f"{self.source.name}: {exc}") from exc
        return {self.source: revised}

    def project_snapshot(self):
        project = copy.deepcopy(self.project)
        if self.editing_field():
            values = self.field_values()
            for binding in project.data["bindings"]:
                if binding["id"] in values:
                    binding["value"] = values[binding["id"]]
        return project

    def schedule_pdf(self):
        if self.project and self.auto_preview.isChecked():
            self.pdf_timer.start()

    def submit(self, operation, kind):
        context = self.context_version
        future = self.jobs.submit(operation)
        future.add_done_callback(lambda done: self.result.emit((kind, context, done)))

    def render(self):
        if not self.project:
            return
        if self.preview_busy or self.export_busy:
            self.preview_pending = True
            return
        self.preview_pending = False
        try:
            overrides = self.overrides()
        except ValueError as exc:
            self.render_status.setText(f"Errore di rendering: {exc}")
            return
        self.preview_busy = True
        self.render_id += 1
        source = Path(self.working.name) / "Anteprima.docx"
        pdf = Path(self.working.name) / f"Anteprima-{self.render_id}.pdf"
        project = self.project_snapshot()
        self.render_status.setText("Aggiornamento in corso…")

        def operation():
            drawings = {}
            issues = compose(project, source, overrides, preview=True, drawing_versions=drawings)
            render_preview(source, pdf)
            return pdf, issues, drawings

        self.submit(operation, "preview")

    def job_finished(self, payload):
        kind, context, future = payload
        if kind == "preview":
            self.preview_busy = False
            try:
                path, issues, drawings = future.result()
                if context == self.context_version:
                    self.drawing_versions = drawings
                    page = self.pdf_view.pageNavigator().currentPage()
                    self.preview_locations.clear()
                    self.pdf.close()
                    self.pdf_buffer.close()
                    self.pdf_buffer.setData(path.read_bytes())
                    path.unlink(missing_ok=True)
                    self.pdf_buffer.open(QIODevice.OpenModeFlag.ReadOnly)
                    self.pdf.load(self.pdf_buffer)
                    if self.pdf.status() != QPdfDocument.Status.Ready:
                        raise ValueError("Il PDF generato non può essere visualizzato.")
                    self.read_preview_locations()
                    if not self.follow_preview_selection():
                        self.page(0, page)
                    self.preview_issues = list(issues)
                    self.issues_button.setVisible(bool(issues))
                    self.issues_button.setText(f"Segnalazioni ({len(issues)})")
                    self.render_status.setText("Aggiornato" if not issues else "Aggiornato con segnalazioni")
                    self.render_status.setToolTip("\n".join(issues))
                else:
                    path.unlink(missing_ok=True)
            except Exception as exc:
                if context == self.context_version:
                    self.render_status.setText(f"Errore di rendering: {exc}")
        else:
            self.export_busy = False
            try:
                result = future.result()
                if kind == "index":
                    path, updated = result
                    message = f"Indice aggiornato in {path.name}." if updated else f"Nessun indice automatico in {path.name}."
                else:
                    message = "Esportazione completata: " + ", ".join(str(path) for path in result)
                self.statusBar().showMessage(message, 8000)
            except Exception as exc:
                self.error(exc)
        if self.preview_pending:
            self.render()

    def show_preview_issues(self):
        dialog = QDialog(self, windowTitle="Segnalazioni dell’anteprima")
        dialog.resize(660, 400)
        report = "\n\n".join(self.preview_issues)
        details = QPlainTextEdit(readOnly=True, accessibleName="Segnalazioni dell’anteprima")
        details.setPlainText(report)
        layout = QVBoxLayout(dialog)
        layout.addWidget(details)
        layout.addWidget(self.row(
            self.button("Copia elenco", lambda: QApplication.clipboard().setText(report)),
            self.button("Chiudi", dialog.accept)))
        dialog.exec()

    def read_preview_locations(self):
        self.preview_locations.clear()
        model = QPdfBookmarkModel()
        model.setDocument(self.pdf)

        def visit(parent):
            for row in range(model.rowCount(parent)):
                index = model.index(row, 0, parent)
                role = QPdfBookmarkModel.Role
                title = model.data(index, role.Title)
                if isinstance(title, str) and title.startswith("CAMEditorNav_"):
                    page = model.data(index, role.Page)
                    location = model.data(index, role.Location)
                    if isinstance(page, int) and 0 <= page < self.pdf.pageCount():
                        self.preview_locations[title] = (page, location)
                visit(index)

        visit(QModelIndex())

    def follow_preview_selection(self):
        item = self.tree.currentItem()
        destination = self.preview_locations.get(item.data(0, PREVIEW_ROLE)) if item else None
        if destination is None:
            return False
        page, location = destination
        offset = max(0, location.y() - 14) if isinstance(location, QPointF) else 0
        self.pdf_view.pageNavigator().jump(page, QPointF(0, offset))
        return True

    def revisit_preview_item(self, item, _column):
        if item == self.tree.currentItem():
            self.follow_preview_selection()

    def page(self, step, base=None):
        nav = self.pdf_view.pageNavigator()
        if self.pdf.pageCount():
            page = (nav.currentPage() if base is None else base) + step
            nav.jump(max(0, min(self.pdf.pageCount() - 1, page)), QPointF())

    def zoom(self, factor):
        self.pdf_view.setZoomMode(QPdfView.ZoomMode.Custom)
        self.pdf_view.setZoomFactor(min(4, max(0.2, self.pdf_view.zoomFactor() * factor)))

    def toggle_preview(self):
        self.set_workspace_layout("both" if self.right.isHidden() else "editor")

    def set_workspace_layout(self, mode):
        self.center.setVisible(mode != "pdf")
        self.right.setVisible(mode != "editor")
        self.layout_buttons[mode].setChecked(True)

    def toggle_theme(self):
        self.dark_theme = not self.dark_theme
        apply_theme(QApplication.instance(), self.dark_theme)
        for widget, name in self.icon_widgets:
            widget.setIcon(svg_icon(name, "#f2f2f2" if self.dark_theme else "#353d53"))
        self.highlight.rehighlight()

    def refresh_index(self):
        if self.export_busy:
            return
        suggestion = ""
        if self.project:
            suggestion = self.project.data["output"].get("docx") or str(self.project.path.parent)
        path = self.path_dialog("Scegli il DOCX in cui aggiornare e salvare l’indice", "Documento Word (*.docx)",
                                suggestion=suggestion)
        if not path:
            return
        if path.suffix.lower() != ".docx":
            self.error("Seleziona un documento Word in formato DOCX.")
            return
        self.export_busy = True
        self.statusBar().showMessage(f"Ricerca e aggiornamento dell’indice in {path.name}…")
        self.submit(lambda: (path, update_word_index(path)), "index")

    def export_files(self, kind):
        if not self.project or self.export_busy:
            return
        try:
            overrides = self.overrides()
        except ValueError as exc:
            self.error(exc)
            return
        paths = self.project.data["output"]
        key, label, extension = ("pdf", "Documento PDF", ".pdf") if kind == "pdf" else ("docx", "Documento Word", ".docx")
        suggestion = paths.get(key) or str(self.project.path.parent / (self.project.data["name"] + extension))
        path = self.path_dialog("Esporta relazione", f"{label} (*{extension})", True, suggestion)
        if not path:
            return
        if path.suffix.lower() != extension:
            path = path.with_suffix(extension)
        docx = path if kind != "pdf" else None
        pdf = path if kind == "pdf" else path.with_suffix(".pdf") if kind == "both" else None
        if kind == "both" and pdf.exists() and QMessageBox.question(
            self, "Sostituisci PDF", f"Sostituire {pdf.name}?"
        ) != QMessageBox.StandardButton.Yes:
            return
        paths[key] = str(path)
        if pdf:
            paths["pdf"] = str(pdf)
        self.save_settings(refresh=False)
        project = self.project_snapshot()
        self.export_busy = True

        def operation():
            export(project, docx, pdf, overrides)
            return [file for file in (docx, pdf) if file]

        self.submit(operation, "export")
        self.statusBar().showMessage("Esportazione in corso…")

    def closeEvent(self, event):
        if self.preview_busy or self.export_busy:
            self.statusBar().showMessage("Attendi il completamento dell’operazione Word", 4000)
            event.ignore()
            return
        if not self.confirm_switch():
            event.ignore()
            return
        self.jobs.shutdown(wait=False)
        self.pdf.close()
        self.pdf_buffer.close()
        self.working.cleanup()
        event.accept()


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "--word-server":
        from .wordserver import server_main

        sys.exit(server_main(sys.argv[2:]))
    if len(sys.argv) > 1 and sys.argv[1] in ("--render-word", "--update-word-index"):
        from .word import word_worker

        sys.exit(word_worker(sys.argv[2:], update_index=sys.argv[1] == "--update-word-index"))
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    apply_theme(app, dark=False)
    app.setFont(QFont("Segoe UI", 10))
    window = Window()
    if len(sys.argv) > 1:
        window.open_from_path(sys.argv[1])
    window.show()
    sys.exit(app.exec())
