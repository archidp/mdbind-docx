"""Manifest, segnaposto Word e salvataggio conservativo delle sorgenti."""

import hashlib
import json
import os
import re
import shutil
from difflib import SequenceMatcher
from pathlib import Path
from tempfile import NamedTemporaryFile
from time import sleep
from uuid import uuid4

from docx import Document
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

MARKER = re.compile(r"\{\{(?:MD|SCHEMA)(?::([a-f0-9]{8,32}))?\}\}")
FIELD = re.compile(r"\{\{CAMPO(?::([a-f0-9]{8,32}))?\}\}")
STATES = ["Da compilare", "In lavorazione", "Completato", "Da verificare", "Non applicabile"]
PROTECTED = re.compile(r"<!-- cam:protetto -->(.*?)<!-- /cam:protetto -->", re.S)


def atomic_write(path, data, expected=None):
    with NamedTemporaryFile(dir=path.parent, delete=False) as temporary:
        candidate = Path(temporary.name)
        temporary.write(data)
    try:
        for attempt in range(6):
            if expected is not None and path.read_bytes() != expected:
                raise ValueError("Il file è cambiato durante il salvataggio.")
            try:
                candidate.replace(path)
                break
            except PermissionError:
                if attempt == 5:
                    raise
                sleep(0.03 * (attempt + 1))
    finally:
        candidate.unlink(missing_ok=True)


def paragraphs(document):
    for node in document.element.body.iter(qn("w:p")):
        yield Paragraph(node, document._body)


def replace_field(paragraph, value):
    match = FIELD.search(paragraph.text)
    start, end = match.span()
    offset = 0
    for item in paragraph.iter_inner_content():
        for run in (item.runs if hasattr(item, "runs") else (item,)):
            text = run.text
            limit = offset + len(text)
            if text and offset < end and limit > start:
                prefix = text[:max(0, start - offset)]
                suffix = text[max(0, end - offset):]
                run.text = prefix + (value if offset <= start else "") + suffix
            offset = limit
            if offset >= end:
                return


def field_label(paragraph, match, previous):
    cell = next(paragraph._p.iterancestors(qn("w:tc")), None)
    if cell is not None:
        left = cell.getprevious()
        if left is not None and left.tag == qn("w:tc"):
            lines = [Paragraph(node, paragraph._parent).text.strip() for node in left.findall(qn("w:p"))]
            label = " ".join(text for text in lines if text and not MARKER.fullmatch(text) and not FIELD.search(text))
            if label:
                return label
        previous = ""
        for node in cell.findall(qn("w:p")):
            if node is paragraph._p:
                break
            text = Paragraph(node, paragraph._parent).text.strip()
            if text and not MARKER.fullmatch(text) and not FIELD.search(text):
                previous = text
    return paragraph.text[:match.start()].strip() or previous


MATCH_THRESHOLD = 0.72


def normalized_context(text):
    return re.sub(r"\s+", " ", (text or "").replace("’", "'")).strip().casefold()


def context_score(before, after, old_before, old_after):
    """Somiglianza (0-1) tra il testo intorno a un segnaposto nuovo e quello salvato."""
    parts = []
    for new, previous, weight in ((before, old_before, 0.6), (after, old_after, 0.4)):
        new, previous = normalized_context(new), normalized_context(previous)
        if new or previous:
            parts.append((SequenceMatcher(None, new, previous).ratio() if new and previous else 0.0, weight))
    if not parts:
        return 0.0
    combined = sum(score * weight for score, weight in parts) / sum(weight for _, weight in parts)
    # Se nel nuovo template è cambiato solo il testo da un lato, basta un lato quasi uguale.
    strong = max(score for score, _ in parts)
    return max(combined, strong * 0.9) if strong >= 0.85 else combined


def binding_kind(binding):
    return binding.get("kind") if binding.get("kind") in ("field", "drawing") else "md"


def markers(document):
    """Attach the surrounding text to consecutive placeholders in document order."""
    pending = []
    before = ""
    for paragraph in paragraphs(document):
        text = paragraph.text
        field = FIELD.search(text)
        match = field or MARKER.fullmatch(text.strip())
        if match:
            label = field_label(paragraph, field, before) if field else before
            pending.append((paragraph, match[1], label))
        elif text.strip():
            for anchor, key, label in pending:
                yield anchor, key, label, text
            pending.clear()
            before = text
    for anchor, key, label in pending:
        yield anchor, key, label, ""


def template_outline(document):
    """Yield Word headings and Markdown anchors in document order."""
    for paragraph in paragraphs(document):
        title = paragraph.text.strip()
        if not title:
            continue
        match = FIELD.search(title) or MARKER.fullmatch(title)
        if match:
            yield None, "", match[1], paragraph
            continue
        if next(paragraph._p.iterancestors(qn("w:tc")), None) is not None:
            continue
        level = None
        properties = paragraph._p.pPr
        style = paragraph.style
        if re.fullmatch(r"toc\s*[1-9]", style.name, re.IGNORECASE):
            continue
        seen_styles = set()
        while True:
            outline = properties.find(qn("w:outlineLvl")) if properties is not None else None
            if outline is not None:
                level = int(outline.get(qn("w:val")))
                break
            if style is None or style.style_id in seen_styles:
                break
            seen_styles.add(style.style_id)
            heading = re.fullmatch(r"Heading([1-9])", style.style_id)
            if heading:
                level = int(heading[1]) - 1
                break
            properties = style.element.pPr
            style = style.base_style
        if level is not None and 0 <= level < 9:
            yield level, title, None, paragraph
        elif level is None:
            criterion = re.match(r"^(?:p\.t[oi]\s+)?(\d+(?:\.\d+)+)(?=\s|$)", title, re.IGNORECASE)
            if criterion:
                yield min(8, criterion[1].count(".")), title, None, paragraph


def preview_bookmark(index):
    return f"CAMEditorNav_{index}"


class Project:
    def __init__(self, path, data):
        self.path = Path(path).resolve()
        self.data = data

    @classmethod
    def open(cls, path):
        return cls(path, json.loads(Path(path).read_text(encoding="utf-8-sig")))

    @classmethod
    def create(cls, path, template):
        path = Path(path).resolve()
        if path.exists():
            raise ValueError("Scegli un nuovo nome per il progetto.")
        project = cls(path, dict(name=path.stem, bindings=[], styles={}, headers=[],
                                 autosave=False, vault="", output={}, protection={}))
        project.change_template(template)
        return project

    def relative(self, path):
        try:
            return os.path.relpath(Path(path).resolve(), self.path.parent)
        except ValueError:
            return str(Path(path).resolve())

    def resolve(self, path):
        return (self.path.parent / path).resolve()

    def save(self):
        atomic_write(self.path, json.dumps(self.data, ensure_ascii=False, indent=2).encode("utf-8"))

    def change_template(self, path):
        """Applica un nuovo template conservando le associazioni.

        I segnaposto vengono riconosciuti prima dal codice CAM (copie di lavoro), poi dal testo
        che li precede e li segue nel nuovo template. Restituisce un riepilogo dell'operazione.
        """
        document = Document(path)
        found = list(markers(document))
        if not found:
            raise ValueError("Inserisci almeno un segnaposto {{MD}}, {{CAMPO}} o {{SCHEMA}} nel template.")
        old = {b["id"]: b for b in self.data["bindings"]}
        kinds = []
        for paragraph, key, before, after in found:
            field = FIELD.search(paragraph.text)
            if field and FIELD.search(paragraph.text, field.end()):
                raise ValueError("Usa un solo {{CAMPO}} per paragrafo o riga di testo.")
            kinds.append("field" if field else "drawing" if paragraph.text.strip().startswith("{{SCHEMA") else "md")
        matches = {}
        used_keys = set()
        for index, (_, key, _, _) in enumerate(found):
            if key in old and key not in used_keys:
                matches[index] = (key, "codice", 1.0)
                used_keys.add(key)
        candidates = []
        for index, (_, _, before, after) in enumerate(found):
            if index in matches:
                continue
            for key, binding in old.items():
                if key in used_keys or binding_kind(binding) != kinds[index]:
                    continue
                score = context_score(before, after, binding.get("before", ""), binding.get("after", ""))
                if score >= MATCH_THRESHOLD:
                    candidates.append((score, index, key))
        for score, index, key in sorted(candidates, key=lambda item: -item[0]):
            if index not in matches and key not in used_keys:
                matches[index] = (key, "testo", score)
                used_keys.add(key)
        used = set()
        bindings = []
        report = {"codice": 0, "testo": [], "nuovi": [], "persi": []}
        for index, (paragraph, key, before, after) in enumerate(found):
            field = kinds[index] == "field"
            match = matches.get(index)
            binding = dict(old[match[0]]) if match else {}
            if match and match[1] == "codice":
                report["codice"] += 1
            elif match:
                report["testo"].append((before or after, round(match[2], 2)))
            else:
                report["nuovi"].append(before or after or f"Segnaposto {index + 1}")
            if key is None or key in used or (match and match[0] != key):
                key = match[0] if match and match[0] not in used else uuid4().hex[:12]
            if key in used:
                key = uuid4().hex[:12]
            used.add(key)
            binding.update(id=key, before=before, after=after)
            binding.setdefault("file", "")
            binding.setdefault("status", STATES[0])
            if field:
                replace_field(paragraph, "{{CAMPO:" + key + "}}")
                binding.update(kind="field", file="")
                binding.setdefault("value", "")
            elif kinds[index] == "drawing":
                paragraph.text = "{{SCHEMA:" + key + "}}"
                if binding.get("kind") != "drawing":
                    binding["file"] = ""
                binding["kind"] = "drawing"
                binding.pop("value", None)
            else:
                if binding.get("kind") == "drawing":
                    binding["file"] = ""
                paragraph.text = "{{MD:" + key + "}}"
                binding.pop("kind", None)
                binding.pop("value", None)
            bindings.append(binding)
        lost = [b for k, b in old.items() if k not in used_keys and (b.get("file") or b.get("value", "").strip())]
        report["persi"] = [b.get("before") or b.get("file") or b["id"] for b in lost]
        working = self.path.with_name(f"{self.path.stem}.template-{uuid4().hex[:8]}.docx")
        document.save(working)
        self.data.update(template=self.relative(working), original=self.relative(path), bindings=bindings)
        if lost:
            # Le associazioni non ritrovate restano nel progetto per poterle recuperare a mano.
            self.data.setdefault("unmatched", []).extend(lost)
        self.save()
        return report

    def bind(self, binding, path):
        binding["file"] = self.relative(path)
        self.save()

    def duplicate(self, target):
        target = Path(target).resolve()
        if target.exists():
            raise ValueError("Scegli un nuovo nome per la copia.")
        data = json.loads(json.dumps(self.data))
        copy = Project(target, data)
        assets = target.with_name(f"{target.stem}_file")
        assets.mkdir()
        template = assets / "template.docx"
        shutil.copy2(self.resolve(data["template"]), template)
        data["template"] = copy.relative(template)
        data["original"] = copy.relative(self.resolve(data["original"]))
        vault = self.resolve(data["vault"]) if data["vault"] else self.path.parent
        sources = [self.resolve(b["file"]) for b in data["bindings"] if b["file"]]
        snapshots = assets / "markdown"
        if sources:
            from .markdown import Markdown

            renderer = Markdown(vault)
            dependencies = set(sources)
            for source in sources:
                if source.suffix.lower() != ".excalidraw":
                    renderer.parse(source.read_text(encoding="utf-8-sig"), source)
            dependencies.update(renderer.resources)
            from os.path import commonpath

            root = Path(commonpath([vault, *(p.parent for p in dependencies)]))
            for source in dependencies:
                destination = snapshots / source.relative_to(root)
                destination.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(source, destination)
            data["vault"] = copy.relative(snapshots / vault.relative_to(root))
            data["protection"] = {
                copy.relative(snapshots / self.resolve(key).relative_to(root)): value
                for key, value in data["protection"].items() if self.resolve(key) in dependencies
            }
            for binding in data["bindings"]:
                if binding["file"]:
                    binding["file"] = copy.relative(snapshots / self.resolve(binding["file"]).relative_to(root))
        for header in data["headers"]:
            if header.get("logo"):
                header["logo"] = copy.relative(self.resolve(header["logo"]))
        data.update(name=target.stem, output={})
        copy.save()
        return copy


def protected_parts(text):
    parts = PROTECTED.findall(text)
    if len(parts) != text.count("<!-- cam:protetto -->") or len(parts) != text.count("<!-- /cam:protetto -->"):
        raise ValueError("Verifica la coppia di marcatori delle sezioni protette.")
    return parts


def protected_digest(text, whole_file=False):
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    parts = [text] if whole_file else protected_parts(text)
    return hashlib.sha256(json.dumps(parts, ensure_ascii=False).encode()).hexdigest()


def check_integrity(project, path, text):
    rule = project.data["protection"].get(project.relative(path))
    if rule and rule["digest"] != protected_digest(text, rule["whole"]):
        raise ValueError(f"Integrità del testo normativo da verificare in {path.name}.")


def save_markdown(path, baseline, updated):
    if path.read_bytes() != baseline:
        raise ValueError("Il file è cambiato su disco. Risolvi il conflitto prima di salvare.")
    original = baseline.decode("utf-8-sig").replace("\r\n", "\n").replace("\r", "\n")
    previous_parts = protected_parts(original)
    updated_parts = protected_parts(updated)
    if previous_parts and previous_parts != updated_parts:
        raise ValueError("La modifica interessa una sezione protetta.")
    bom = b"\xef\xbb\xbf" if baseline.startswith(b"\xef\xbb\xbf") else b""
    newline = "\r\n" if b"\r\n" in baseline else "\n"
    payload = bom + updated.replace("\r\n", "\n").replace("\n", newline).encode("utf-8")
    if payload != baseline:
        atomic_write(path.with_suffix(path.suffix + ".bak"), baseline)
        atomic_write(path, payload, expected=baseline)
    return payload
