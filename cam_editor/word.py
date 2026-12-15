"""Composizione OOXML ed esportazione PDF tramite Microsoft Word."""

import re
import subprocess
import sys
from contextlib import contextmanager
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_COLOR_INDEX
from docx.opc.constants import RELATIONSHIP_TYPE
from docx.opc.packuri import PackURI
from docx.oxml import OxmlElement, parse_xml, register_element_cls
from docx.oxml.ns import qn
from docx.oxml.xmlchemy import BaseOxmlElement, ZeroOrMore
from docx.parts.story import StoryPart
from docx.shared import Twips, Inches, Pt, RGBColor
from docx.blkcntnr import BlockItemContainer
from markdown_it.token import Token

from .drawings import DRAWING_EXTENSIONS, drawing_png, drawing_version
from lxml import etree

from .formule import M as OMML, latex_to_omml
from .markdown import MARK_COLORS, Markdown, content_options
from .project import (FIELD, MARKER, atomic_write, check_integrity, markers, paragraphs,
                      preview_bookmark, replace_field, template_outline)

ALIGN = dict(sinistra=0, centro=1, destra=2, giustificato=3)
STYLE_NAMES = ["Title", *(f"Heading {i}" for i in range(1, 7)), "Normal",
               "List Bullet", "List Number", "Caption", "Quote", "Tabella", "Codice"]
HEADING_NUMBER = re.compile(r"^\s*\d+(?:\.\d+)*\.?\s+")
STYLE_LABELS = ["Titolo documento", *(f"Titolo {i}" for i in range(1, 7)), "Testo normale",
                "Elenco puntato", "Elenco numerato", "Didascalia", "Citazione", "Testo nelle tabelle", "Codice"]


def mapped_style(document, name, default, style_type):
    if name and name in document.styles and document.styles[name].type == style_type:
        return name
    return default


class FootnoteElement(BaseOxmlElement):
    p = ZeroOrMore("w:p")
    tbl = ZeroOrMore("w:tbl")


register_element_cls("w:footnote", FootnoteElement)


def element(tag, **attributes):
    node = OxmlElement("w:" + tag)
    for key, value in attributes.items():
        node.set(qn("w:" + key), str(value))
    return node


def apply_style(target, options):
    font = target.font
    for attr in ("name", "bold", "italic"):
        if attr in options:
            setattr(font, attr, options[attr])
    if "size" in options:
        font.size = Pt(options["size"])
    if options.get("color"):
        font.color.rgb = RGBColor.from_string(options["color"].lstrip("#").upper())
    fmt = target.paragraph_format
    if "alignment" in options:
        fmt.alignment = ALIGN[options["alignment"]]
    for attr in ("space_before", "space_after", "left_indent", "right_indent", "first_line_indent"):
        if attr in options:
            setattr(fmt, attr, Pt(options[attr]))
    for attr in ("line_spacing", "keep_with_next", "page_break_before"):
        if attr in options:
            setattr(fmt, attr, options[attr])
    for stop in options.get("tabs", []):
        fmt.tab_stops.add_tab_stop(Pt(stop))


def add_link(paragraph, run, url):
    node = element("hyperlink")
    if url.startswith("#"):
        node.set(qn("w:anchor"), url[1:])
    else:
        node.set(qn("r:id"), paragraph.part.relate_to(url, RELATIONSHIP_TYPE.HYPERLINK, is_external=True))
    run.font.color.rgb = RGBColor.from_string("0563C1")
    run.underline = True
    run._element.addprevious(node)
    node.append(run._element)


class Composer:
    def __init__(self, document, data, markdown, drawing_versions=None):
        self.drawing_versions = drawing_versions if drawing_versions is not None else {}
        self.document, self.data, self.markdown = document, data, markdown
        self.figure = 0
        self.width = Inches(5)
        self.note_ids = {}
        self.note_part = None
        self.heading_base = 1
        self.plain_local_links = content_options(data.get("content")).get("local_links") != "collegamento"

    def footnote_id(self, token):
        if self.note_part is None:
            relationship = RELATIONSHIP_TYPE.FOOTNOTES
            try:
                existing = self.document.part.part_related_by(relationship)
            except KeyError:
                root = element("footnotes")
                for number, kind in [(-1, "separator"), (0, "continuationSeparator")]:
                    note = element("footnote", id=number, type=kind)
                    paragraph, run = element("p"), element("r")
                    run.append(element(kind))
                    paragraph.append(run)
                    note.append(paragraph)
                    root.append(note)
                uri = PackURI("/word/footnotes.xml")
            else:
                root = parse_xml(existing.blob)
                uri = existing.partname
                for rel_id, rel in list(self.document.part.rels.items()):
                    if rel.reltype == relationship:
                        del self.document.part.rels[rel_id]
                        break
            self.note_part = StoryPart(uri, "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml",
                                       root, self.document.part.package)
            if "existing" in locals():
                for rel_id, rel in existing.rels.items():
                    target = rel.target_ref if rel.is_external else rel.target_part
                    self.note_part.rels.add_relationship(rel.reltype, target, rel_id, rel.is_external)
            self.document.part.relate_to(self.note_part, relationship)
            self.next_note_id = 1 + max([int(note.get(qn("w:id"))) for note in root] + [0])
        key = token.meta["group"], token.meta["id"]
        if key not in self.note_ids:
            self.note_ids[key] = self.next_note_id
            self.next_note_id += 1
        return self.note_ids[key]

    def prepare_styles(self):
        for name in STYLE_NAMES:
            if name not in self.document.styles:
                # Gli stili mancanti ereditano da Normale: senza base Word userebbe i caratteri
                # predefiniti del documento (spesso Calibri 12 o il carattere asiatico del tema).
                style = self.document.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
                if name != "Normal" and "Normal" in self.document.styles:
                    style.base_style = self.document.styles["Normal"]
                if name == "Tabella":
                    # Nelle celle servono righe compatte: con l'interlinea e la giustificazione del testo
                    # corrente le intestazioni lunghe riempiono la pagina (DNSH: 28 pagine invece di 9).
                    fmt = style.paragraph_format
                    fmt.line_spacing = 1.0
                    fmt.space_before = fmt.space_after = Pt(1)
                    fmt.alignment = WD_ALIGN_PARAGRAPH.LEFT
        self.document.styles["Codice"].font.name = "Consolas"
        mapping = self.data.get("style_map", {})
        self.paragraph_styles = {
            name: mapped_style(self.document, mapping.get(name), name, WD_STYLE_TYPE.PARAGRAPH)
            for name in STYLE_NAMES
        }
        self.table_style = mapped_style(self.document, self.data.get("tables", {}).get("style"),
                                        "Table Grid" if "Table Grid" in self.document.styles else None,
                                        WD_STYLE_TYPE.TABLE)
        for name, options in self.data["styles"].items():
            if name in self.document.styles:
                apply_style(self.document.styles[name], options)

    def inline(self, paragraph, children):
        formats = []
        marks = []
        link = None
        captions = []
        for token in children:
            kind = token.type
            if kind in ("strong_open", "em_open", "s_open", "mark_open"):
                formats.append(kind)
                if kind == "mark_open":
                    marks.append(MARK_COLORS.get(token.meta.get("color"), MARK_COLORS["giallo"])[1])
            elif kind in ("strong_close", "em_close", "s_close", "mark_close"):
                if formats.pop() == "mark_open" and marks:
                    marks.pop()
            elif kind == "link_open":
                link = token.attrGet("href")
            elif kind == "link_close":
                link = None
            elif kind in ("math_inline", "math_inline_double"):
                try:
                    paragraph._p.append(latex_to_omml(token.content))
                except Exception as exc:
                    self.markdown.issues.append(f"Formula non convertita: {token.content} ({exc})")
                    paragraph.add_run(token.content)
            elif kind in ("softbreak", "hardbreak"):
                paragraph.add_run(" " if kind == "softbreak" else "\n")
            elif kind == "image":
                path = token.meta.get("file")
                alt = token.attrGet("alt") or token.content
                if path:
                    try:
                        options = self.data.get("images", {})
                        run = paragraph.add_run()
                        if path.suffix.lower() in DRAWING_EXTENSIONS:
                            self.drawing_versions[path] = drawing_version(path)
                            image = BytesIO(drawing_png(path.read_bytes()))
                        else:
                            image = str(path)
                        shape = run.add_picture(image)
                        width = min(self.width, Inches((token.meta.get("width") or options.get("width") or 10000) / 96), shape.width)
                        shape.height = int(shape.height * width / shape.width)
                        shape.width = int(width)
                        shape._inline.docPr.set("descr", alt or path.stem)
                        if options.get("alignment"):
                            paragraph.alignment = ALIGN[options["alignment"]]
                        if options.get("captions") and alt:
                            captions.append(alt)
                    except Exception as exc:
                        self.markdown.issues.append(f"{path.name}: immagine non incorporata ({exc})")
                        paragraph.add_run(f"[Immagine: {alt}]")
                else:
                    paragraph.add_run(f"[Immagine: {alt}]")
            elif kind in ("text", "code_inline", "wiki", "footnote_ref"):
                text = token.content
                if kind == "footnote_ref":
                    run = paragraph.add_run()
                    run.font.superscript = True
                    run._r.append(element("footnoteReference", id=self.footnote_id(token)))
                    continue
                run = paragraph.add_run(text)
                if "strong_open" in formats:
                    run.bold = True
                if "em_open" in formats:
                    run.italic = True
                if "s_open" in formats:
                    run.font.strike = True
                if marks:
                    run.font.highlight_color = getattr(WD_COLOR_INDEX, marks[-1])
                if kind == "code_inline":
                    run.font.name = "Consolas"
                href = token.meta.get("href") if kind == "wiki" else link
                if href and self.plain_local_links and href.startswith("file:"):
                    href = None
                if href:
                    add_link(paragraph, run, href)
        return captions

    def number(self, ordered, start):
        numbering = self.document.part.numbering_part.element
        abstract_id = max([int(n.get(qn("w:abstractNumId"))) for n in numbering.findall(qn("w:abstractNum"))] + [-1]) + 1
        abstract = element("abstractNum", abstractNumId=abstract_id)
        level = element("lvl", ilvl=0)
        level.extend([element("start", val=start), element("numFmt", val="decimal" if ordered else "bullet"),
                      element("lvlText", val="%1." if ordered else "•"), element("lvlJc", val="left")])
        abstract.append(level)
        numbering.insert_element_before(abstract, "w:num")
        return numbering.add_num(abstract_id).numId

    def populate(self, anchor, tokens, owner=None):
        container = anchor._p
        owner = owner if owner is not None else self.document._body
        section = self.document.sections[-1]
        if anchor.part is self.document.part:
            top = anchor._p
            while top.getparent() is not self.document.element.body:
                top = top.getparent()
            section_by_element = {sec._sectPr: sec for sec in self.document.sections}
            for block in (top, *top.itersiblings()):
                props = block if block.tag == qn("w:sectPr") else block.find("./" + qn("w:pPr") + "/" + qn("w:sectPr"))
                if props in section_by_element:
                    section = section_by_element[props]
                    break
        self.width = section.page_width - section.left_margin - section.right_margin
        cell = next(anchor._p.iterancestors(qn("w:tc")), None)
        if cell is not None and cell.width:
            # margini interni della cella (predefiniti Word 0,19 cm per lato)
            self.width = min(self.width, cell.width - Twips(216))
        current = None
        table = None
        row = None
        cell_index = 0
        lists = []
        quote = 0
        header_row = False
        footnote_start = None
        table_options = self.data.get("tables", {})
        for index, token in enumerate(tokens):
            kind = token.type
            if kind == "footnote_close":
                start = tokens[footnote_start]
                note = element("footnote", id=self.footnote_id(start))
                self.note_part.element.append(note)
                story = BlockItemContainer(note, self.note_part)
                reference = story.add_paragraph()
                run = reference.add_run()
                run.font.superscript = True
                run._r.append(element("footnoteRef"))
                run.add_text(" ")
                end = story.add_paragraph()
                self.populate(end, tokens[footnote_start + 1:index], story)
                if len(story.paragraphs) > 1:
                    first_text = story.paragraphs[1]
                    position = 1 if first_text._p.pPr is not None else 0
                    for offset, child in enumerate(reference._p):
                        first_text._p.insert(position + offset, child)
                    reference._p.getparent().remove(reference._p)
                footnote_start = None
                continue
            if footnote_start is not None:
                continue
            if kind == "table_open":
                columns = 0
                for cell_token in tokens[index + 1:]:
                    if cell_token.type == "tr_close":
                        break
                    columns += cell_token.type == "th_open"
                table = owner.add_table(rows=0, cols=columns, width=self.width)
                table.style = self.table_style
                if "alignment" in table_options:
                    table.alignment = ALIGN[table_options["alignment"]]
                widths = table_options.get("widths", [])
                if len(widths) == columns and sum(widths) > 0:
                    table.autofit = False
                    for col, weight in zip(table.columns, widths):
                        col.width = int(self.width * weight / sum(widths))
                previous = container.getprevious()
                if previous is not None and previous.tag == qn("w:tbl"):
                    # Word fonde due tabelle adiacenti: serve un paragrafo vuoto fra le due.
                    container.addprevious(owner.add_paragraph(style=self.paragraph_styles["Normal"])._p)
                container.addprevious(table._tbl)
            elif kind == "table_close":
                table = None
            elif kind in ("thead_open", "thead_close"):
                header_row = kind == "thead_open"
            elif kind == "tr_open":
                row = table.add_row()
                cell_index = 0
                if header_row and table_options.get("repeat_header", True):
                    row._tr.get_or_add_trPr().append(element("tblHeader"))
                if not table_options.get("split_rows", True):
                    row._tr.get_or_add_trPr().append(element("cantSplit"))
            elif kind in ("th_open", "td_open"):
                current = row.cells[cell_index].paragraphs[0]
                current.style = self.paragraph_styles["Tabella"]
                cell_index += 1
                if token.attrGet("style"):
                    match = re.search(r"text-align:(left|right|center)", token.attrGet("style"))
                    if match:
                        current.alignment = {"left": 0, "center": 1, "right": 2}[match[1]]
            elif kind in ("bullet_list_open", "ordered_list_open"):
                ordered = kind == "ordered_list_open"
                lists.append([ordered, self.number(ordered, token.attrGet("start") or 1), False])
            elif kind in ("bullet_list_close", "ordered_list_close"):
                lists.pop()
            elif kind == "list_item_open":
                lists[-1][2] = True
            elif kind in ("blockquote_open", "blockquote_close"):
                quote += 1 if kind == "blockquote_open" else -1
            elif kind == "footnote_open":
                footnote_start = index
            elif kind in ("math_block", "math_block_label"):
                current = owner.add_paragraph(style=self.paragraph_styles["Normal"])
                container.addprevious(current._p)
                current.alignment = WD_ALIGN_PARAGRAPH.CENTER
                try:
                    current._p.append(latex_to_omml(token.content, display=True))
                except Exception as exc:
                    self.markdown.issues.append(f"Formula non convertita: {token.content.strip()} ({exc})")
                    current.add_run(token.content.strip())
                if kind == "math_block_label" and token.info:
                    current.add_run(f"\t({token.info})")
                current = None
            elif kind in ("paragraph_open", "heading_open", "fence", "code_block", "hr"):
                style = "Normal"
                if kind == "heading_open":
                    style = f"Heading {min(6, int(token.tag[1:]) + self.heading_base - 1)}"
                elif kind in ("fence", "code_block"):
                    style = "Codice"
                elif lists:
                    style = "List Number" if lists[-1][0] else "List Bullet"
                elif quote:
                    style = "Quote"
                output_style = self.paragraph_styles[style]
                current = owner.add_paragraph(style=output_style)
                container.addprevious(current._p)
                if style == output_style == "Normal" and "alignment" not in self.data["styles"].get("Normal", {}):
                    current.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                if lists and kind == "paragraph_open":
                    current.paragraph_format.left_indent = Pt(18 * len(lists))
                    if lists[-1][2]:
                        numbers = current._p.get_or_add_pPr().get_or_add_numPr()
                        numbers.get_or_add_ilvl().val = 0
                        numbers.get_or_add_numId().val = lists[-1][1]
                        current.paragraph_format.first_line_indent = Pt(-12)
                        lists[-1][2] = False
                    else:
                        current._p.get_or_add_pPr().get_or_add_numPr().get_or_add_numId().val = 0
                if kind in ("fence", "code_block"):
                    current.add_run(token.content.rstrip("\n"))
                if kind == "hr":
                    border = element("pBdr")
                    border.append(element("bottom", val="single", sz=6, color="auto"))
                    current._p.get_or_add_pPr().append(border)
            elif kind == "inline" and current is not None:
                captions = self.inline(current, token.children or [])
                if table is not None:
                    inline_formula_alignment(current)
                if header_row:
                    for run in current.runs:
                        run.bold = True
                for caption in captions:
                    self.figure += 1
                    if table:
                        current.add_run(f"\nFigura {self.figure} — {caption}")
                    else:
                        p = owner.add_paragraph(f"Figura {self.figure} — {caption}", style=self.paragraph_styles["Caption"])
                        container.addprevious(p._p)
        if cell is not None and container.getprevious() is not None and container.getprevious().tag == qn("w:tbl") and container.getnext() is None:
            anchor.text = ""
        elif cell is not None and container.getprevious() is None and container.getnext() is None:
            anchor.text = ""
        elif anchor._p.xpath("./w:pPr/w:sectPr"):
            anchor.text = ""
        else:
            container.getparent().remove(container)


def inline_formula_alignment(paragraph):
    """Una formula in linea da sola nel paragrafo Word la mostra centrata come formula a sé.

    Nelle celle va invece allineata come il testo della colonna (a sinistra se non indicato).
    """
    content = [child for child in paragraph._p if child.tag != qn("w:pPr")]
    if len(content) != 1 or content[0].tag != f"{{{OMML}}}oMath":
        return
    side = {WD_ALIGN_PARAGRAPH.CENTER: "center", WD_ALIGN_PARAGRAPH.RIGHT: "right"}.get(paragraph.alignment, "left")
    formula = content[0]
    block = etree.Element(f"{{{OMML}}}oMathPara")
    etree.SubElement(etree.SubElement(block, f"{{{OMML}}}oMathParaPr"), f"{{{OMML}}}jc").set(f"{{{OMML}}}val", side)
    formula.addprevious(block)
    block.append(formula)


def prepare_tokens(tokens, binding, options):
    """Applica al singolo segnaposto le regole sui titoli."""
    if binding.get("skip_title"):
        start = next((i for i, token in enumerate(tokens) if token.type != "front_matter"), None)
        if start is not None and tokens[start].type == "heading_open" and tokens[start].level == 0:
            end = next(i for i in range(start, len(tokens)) if tokens[i].type == "heading_close")
            tokens = tokens[:start] + tokens[end + 1:]
    if options.get("strip_heading_numbers"):
        for index, token in enumerate(tokens[:-1]):
            inline = tokens[index + 1]
            if token.type == "heading_open" and inline.type == "inline" and inline.children:
                first = inline.children[0]
                if first.type == "text":
                    first.content = HEADING_NUMBER.sub("", first.content, count=1)
    return tokens


def forbidden_texts(document, options):
    """Segnala i testi da completare rimasti nel documento composto."""
    patterns = [item.strip() for item in options.get("forbidden", "").split(";") if item.strip()]
    issues = []
    if not patterns:
        return issues
    for paragraph in paragraphs(document):
        text = paragraph.text
        folded = text.casefold()
        for pattern in patterns:
            if pattern.casefold() in folded:
                excerpt = text.strip()
                excerpt = excerpt if len(excerpt) <= 90 else excerpt[:87] + "…"
                issues.append(f"Testo da completare «{pattern}»: {excerpt}")
    return issues


def headers(document, project):
    for item in project.data["headers"]:
        section = document.sections[item["section"]]
        variant = item["variant"]
        if variant == "first_page_":
            section.different_first_page_header_footer = True
        if variant == "even_page_":
            document.settings.odd_and_even_pages_header_footer = True
        part = getattr(section, variant + item["type"])
        part.is_linked_to_previous = False
        paragraph = part.add_paragraph()
        if item.get("logo"):
            paragraph.add_run().add_picture(str(project.resolve(item["logo"])), width=Inches(0.65))
            paragraph.add_run(" ")
        for text in re.split(r"(\{PAGE\}|\{NUMPAGES\})", item.get("text", "")):
            if text in ("{PAGE}", "{NUMPAGES}"):
                paragraph._p.append(element("fldSimple", instr=text[1:-1]))
            elif text:
                paragraph.add_run(text)


def add_preview_bookmark(paragraph, name, bookmark_id):
    start = element("bookmarkStart", id=bookmark_id, name=name)
    paragraph.insert(1 if paragraph.pPr is not None else 0, start)
    paragraph.append(element("bookmarkEnd", id=bookmark_id))


PREVIEW_SHADES = {"associare": "F4B6B6", "compilare": "FFF2A8", "compilato": "C9E8C3"}


def preview_state(binding, field=False):
    """Stato del segnaposto per i colori dell'anteprima."""
    if not binding:
        return "associare"
    if field:
        return "compilato" if binding.get("value", "").strip() else "compilare"
    if not binding.get("file"):
        return "associare"
    if binding.get("status") == "Completato":
        return "compilato"
    if binding.get("status") == "Non applicabile":
        return None
    return "compilare"


def shade(paragraph_element, color):
    """Sfondo del paragrafo (solo anteprima), senza toccare il testo."""
    properties = paragraph_element.get_or_add_pPr()
    for old in properties.findall(qn("w:shd")):
        properties.remove(old)
    node = OxmlElement("w:shd")
    node.set(qn("w:val"), "clear")
    node.set(qn("w:color"), "auto")
    node.set(qn("w:fill"), color)
    properties.append(node)
    # w:shd va prima di alcuni elementi del pPr: lo riposiziono nell'ordine dello schema
    order = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr",
             "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap",
             "overflowPunct", "topLinePunct", "autoSpaceDE", "autoSpaceDN", "bidi", "adjustRightInd",
             "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc",
             "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
             "sectPr", "pPrChange"]
    rank = {qn(f"w:{name}"): i for i, name in enumerate(order)}
    children = sorted(properties, key=lambda child: rank.get(child.tag, len(order)))
    for child in children:
        properties.append(child)


def compose(project, destination, overrides=None, preview=False, drawing_versions=None):
    overrides = overrides or {}
    document = Document(project.resolve(project.data["template"]))
    vault = project.resolve(project.data["vault"]) if project.data["vault"] else project.path.parent
    options = content_options(project.data.get("content"))
    markdown = Markdown(vault, overrides, options)
    composer = Composer(document, project.data, markdown, drawing_versions)
    composer.prepare_styles()
    links = {item["id"]: item for item in project.data["bindings"]}
    navigation = {}
    if preview:
        first_id = 1 + max((int(node.get(qn("w:id"))) for node in document.element.iter(qn("w:bookmarkStart"))), default=0)
        for index, (level, _, _, paragraph) in enumerate(template_outline(document)):
            bookmark = (preview_bookmark(index), first_id + index)
            if level is None:
                navigation[paragraph._p] = bookmark
            else:
                add_preview_bookmark(paragraph._p, *bookmark)
    fields = []
    # La spunta "Evidenzia segnaposti" vale per anteprima ed esportazione.
    colors = bool(options.get("preview_colors", True))
    for index, (anchor, key, before, _) in enumerate(list(markers(document)), 1):
        binding = links.get(key)
        bookmark = navigation.get(anchor._p)
        drawing = anchor.text.strip().startswith("{{SCHEMA")
        if FIELD.search(anchor.text):
            value = binding.get("value", "") if binding else ""
            if not binding:
                markdown.issues.append(f"Campo senza associazione ({before or index})")
            fields.append((anchor, value or (f"[{before or 'Campo'} da compilare]" if preview else "")))
            if colors:
                state = preview_state(binding, field=True)
                if state:
                    shade(anchor._p, PREVIEW_SHADES[state])
            if bookmark:
                add_preview_bookmark(anchor._p, *bookmark)
            continue
        if not binding or not binding["file"]:
            kind = "schema Excalidraw" if drawing else "Markdown"
            markdown.issues.append(f"Segnaposto {index} senza {kind} ({before})")
            anchor.clear()
            if preview:
                run = anchor.add_run(f"[Segnaposto {index} da associare]")
                if colors:
                    shade(anchor._p, PREVIEW_SHADES["associare"])
                else:
                    run.font.highlight_color = WD_COLOR_INDEX.YELLOW
            if bookmark:
                add_preview_bookmark(anchor._p, *bookmark)
            continue
        parent = anchor._p.getparent()
        previous = anchor._p.getprevious()
        following_anchor = anchor._p.getnext()
        source = project.resolve(binding["file"])
        composer.heading_base = max(1, min(6, int(binding.get("heading_base") or 1)))
        try:
            if drawing:
                if source.suffix.lower() not in DRAWING_EXTENSIONS:
                    raise ValueError("Seleziona un file .excalidraw.")
                image = Token("image", "img", 0, attrs={"alt": before or source.stem}, meta={"file": source})
                tokens = [Token("paragraph_open", "p", 1), Token("inline", "", 0, children=[image]),
                          Token("paragraph_close", "p", -1)]
                composer.populate(anchor, tokens)
            else:
                text = overrides[source] if source in overrides else source.read_text(encoding="utf-8-sig")
                check_integrity(project, source, text)
                composer.populate(anchor, prepare_tokens(markdown.parse(text, source), binding, options))
        except (OSError, UnicodeError, ValueError) as exc:
            markdown.issues.append(f"{source.name}: {exc}")
            anchor.text = f"[Segnaposto {index}: {source.name}]" if preview else ""
        if colors and preview_state(binding):
            color = PREVIEW_SHADES[preview_state(binding)]
            block = previous.getnext() if previous is not None else next(iter(parent), None)
            while block is not None and block is not following_anchor:
                for node in ([block] if block.tag == qn("w:p") else block.iter(qn("w:p"))):
                    shade(node, color)
                block = block.getnext()
        if bookmark:
            first_block = previous.getnext() if previous is not None else next(iter(parent), None)
            if first_block is not None:
                first_paragraph = next(first_block.iter(qn("w:p")), None)
                if first_paragraph is not None:
                    add_preview_bookmark(first_paragraph, *bookmark)
    for resource in markdown.resources:
        if resource.suffix.lower() == ".md" and project.relative(resource) in project.data["protection"]:
            try:
                check_integrity(project, resource, overrides[resource] if resource in overrides else resource.read_text(encoding="utf-8-sig"))
            except (OSError, ValueError) as exc:
                markdown.issues.append(str(exc))
    if any(MARKER.search(paragraph.text) for paragraph in paragraphs(document)):
        markdown.issues.append("È rimasto un codice {{MD}} o {{SCHEMA}}. Verifica i segnaposto e il testo sorgente.")
    for anchor, value in fields:
        replace_field(anchor, value)
    markdown.issues.extend(forbidden_texts(document, options))
    headers(document, project)
    if markdown.issues and not preview:
        raise ValueError("\n".join(dict.fromkeys(markdown.issues)))
    document.save(destination)
    return list(dict.fromkeys(markdown.issues))


@contextmanager
def word_document(source):
    import pythoncom
    from win32com.client import DispatchEx

    pythoncom.CoInitialize()
    app = None
    document = None
    try:
        app = DispatchEx("Word.Application")
        app.DisplayAlerts = 0
        app.AutomationSecurity = 3
        options = app.Options
        update_links = options.UpdateLinksAtOpen
        try:
            options.UpdateLinksAtOpen = False
            document = app.Documents.Open(str(Path(source).resolve()), AddToRecentFiles=False)
        finally:
            options.UpdateLinksAtOpen = update_links
        yield document
    finally:
        # Con il sommario dentro un controllo contenuto, dopo ExportAsFixedFormat il riferimento
        # al documento si scollega (RPC_E_DISCONNECTED) anche se Word resta attivo: in quel caso
        # i documenti si chiudono riprendendoli da Word. Un errore di chiusura non deve far fallire
        # un'esportazione riuscita; l'assenza del PDF è controllata da render_pdf.
        try:
            if document is not None:
                try:
                    document.Close(False)
                except pythoncom.com_error:
                    try:
                        while app.Documents.Count:
                            app.Documents(1).Close(False)
                    except pythoncom.com_error:
                        pass
        finally:
            try:
                if app is not None:
                    try:
                        app.Quit(0)
                    except pythoncom.com_error:
                        pass
            finally:
                pythoncom.CoUninitialize()


NO_WORD_INDEX = 2


def run_word_worker(command, args, error_file, accepted=(0,)):
    prefix = [sys.executable] if getattr(sys, "frozen", False) else [sys.executable, "-m", "cam_editor"]
    try:
        result = subprocess.run(
            [*prefix, command, *map(str, args)],
            capture_output=True, timeout=90, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)
        )
    except subprocess.TimeoutExpired as exc:
        raise RuntimeError("Microsoft Word non ha risposto entro 90 secondi.") from exc
    if result.returncode not in accepted:
        message = error_file.read_text(encoding="utf-8") if error_file.is_file() else result.stderr.decode("utf-8", errors="replace").strip()
        raise RuntimeError(message or "Operazione Word non completata. Verifica l’installazione di Word desktop.")
    return result.returncode


def render_preview(source, target):
    """PDF dell'anteprima con Word già aperto in un processo di servizio (molto più rapido)."""
    from .wordserver import PREVIEW
    target = Path(target)
    if PREVIEW is not None and PREVIEW.render(source, target, navigation=True) and target.is_file():
        return
    render_pdf(source, target, navigation=True)


def render_pdf(source, target, update_docx=False, navigation=False):
    target = Path(target)
    run_word_worker("--render-word", (source, target, int(update_docx), int(navigation)), target.with_suffix(".errore.txt"))
    if not target.is_file():
        raise RuntimeError("Microsoft Word non ha generato il PDF.")


def update_word_index(path):
    path = Path(path).resolve()
    original = path.read_bytes()
    with TemporaryDirectory(prefix="cam-index-") as directory:
        copy = Path(directory) / path.name
        error_file = copy.with_suffix(".errore.txt")
        copy.write_bytes(original)
        status = run_word_worker("--update-word-index", (copy, error_file), error_file, (0, NO_WORD_INDEX))
        if status == NO_WORD_INDEX:
            return False
        atomic_write(path, copy.read_bytes(), expected=original)
    return True


def word_worker(args, update_index=False):
    source, target, *options = args
    error_file = Path(target) if update_index else Path(target).with_suffix(".errore.txt")
    try:
        if update_index:
            with word_document(source) as document:
                if not (document.TablesOfContents.Count or document.Indexes.Count):
                    return NO_WORD_INDEX
                refresh_word_index(document)
                document.Save()
        else:
            render_with_word(source, target, options[0] == "1", options[1:] == ["1"])
    except Exception as exc:
        error_file.write_text("Microsoft Word: " + str(exc), encoding="utf-8")
        return 1
    return 0


def refresh_word_index(document):
    document.Repaginate()
    for index in document.Indexes:
        index.Update()
    for toc in document.TablesOfContents:
        toc.Update()
    document.Repaginate()
    for toc in document.TablesOfContents:
        toc.UpdatePageNumbers()


def render_with_word(source, target, update_docx, navigation=False):
    with word_document(source) as document:
        refresh_word_index(document)
        for section in document.Sections:
            for collection in (section.Headers, section.Footers):
                for story in collection:
                    if story.Exists:
                        for field in story.Range.Fields:
                            if field.Type in (26, 33):
                                field.Update()
        if update_docx:
            document.Save()
        document.ExportAsFixedFormat(str(Path(target).resolve()), 17, CreateBookmarks=2 if navigation else 0)


def export(project, docx_path=None, pdf_path=None, overrides=None):
    paths = [Path(p).resolve() for p in (docx_path, pdf_path) if p]
    forbidden = {project.path, *(project.resolve(project.data[key]) for key in ("original", "template"))}
    forbidden.update(project.resolve(b["file"]) for b in project.data["bindings"] if b["file"])
    if forbidden.intersection(paths) or len(paths) != len(set(paths)):
        raise ValueError("Scegli percorsi di esportazione distinti dalle sorgenti.")
    with TemporaryDirectory(prefix="cam-export-") as directory:
        source = Path(directory) / "Relazione.docx"
        pdf = Path(directory) / "Relazione.pdf"
        compose(project, source, overrides)
        if pdf_path:
            render_pdf(source, pdf, update_docx=bool(docx_path))
        if docx_path:
            atomic_write(Path(docx_path), source.read_bytes())
        if pdf_path:
            atomic_write(Path(pdf_path), pdf.read_bytes())
