import re
from pathlib import Path
from zipfile import ZipFile

import pytest
from docx import Document

from cam_editor.demo import build_demo
from cam_editor.markdown import Markdown
from cam_editor.project import Project, check_integrity, markers, protected_digest, save_markdown
from cam_editor.word import compose, export


@pytest.fixture
def demo(tmp_path):
    return build_demo(tmp_path / "demo")


def test_markers_and_persistence(demo):
    original = Document(demo.resolve(demo.data["original"]))
    assert len(list(markers(original))) == 4
    assert all(key is None and before for _, key, before, _ in markers(original))
    loaded = Project.open(demo.path)
    ids = [item["id"] for item in loaded.data["bindings"]]
    assert len(set(ids)) == 4
    loaded.bind(loaded.data["bindings"][1], loaded.resolve(loaded.data["bindings"][0]["file"]))
    reopened = Project.open(loaded.path)
    assert [item["id"] for item in reopened.data["bindings"]] == ids
    assert reopened.data["bindings"][0]["file"] == reopened.data["bindings"][1]["file"]


def test_consecutive_marker_context():
    document = Document()
    for line in ("{{MD}}", "Capitolo", "   ", "{{MD}}", "Tecnico {{CAMPO}}", "{{SCHEMA}}", "Fine", "{{MD}}"):
        document.add_paragraph(line)
    assert [(before, after) for _, _, before, after in markers(document)] == [
        ("", "Capitolo"), ("Capitolo", "Fine"), ("Tecnico", "Fine"), ("Capitolo", "Fine"), ("Fine", "")
    ]


def test_compose_preserves_sources_and_native_content(demo, tmp_path):
    inputs = [demo.resolve(b["file"]) for b in demo.data["bindings"]]
    inputs += [demo.resolve(demo.data[key]) for key in ("template", "original")]
    snapshots = {path: path.read_bytes() for path in inputs}
    target = tmp_path / "relazione.docx"
    assert compose(demo, target) == []
    assert snapshots == {path: path.read_bytes() for path in inputs}
    document = Document(target)
    assert document.tables[0].cell(0, 0).tables[0].cell(1, 0).text == "Relazione"
    assert len(document.inline_shapes) == 1
    assert document.styles["Normal"].font.size.pt == 11
    assert "Esempio" in document.sections[0].header.paragraphs[0].text
    with ZipFile(target) as archive:
        xml = archive.read("word/document.xml").decode()
        assert "{{MD" not in xml
        assert "Contenuto incorporato" in xml
        assert "Testo dimostrativo protetto" in xml
        assert b"NUMPAGES" in archive.read("word/footer1.xml")
        assert b"Nota dimostrativa" in archive.read("word/footnotes.xml")
        assert any(name.startswith("word/media/") for name in archive.namelist())


def test_preflight_and_output_guard(demo, tmp_path):
    original = demo.resolve(demo.data["original"])
    with pytest.raises(ValueError, match="distinti"):
        export(demo, original)
    demo.data["bindings"][0]["file"] = ""
    target = tmp_path / "relazione.docx"
    with pytest.raises(ValueError, match="senza Markdown"):
        export(demo, target)
    assert not target.exists()
    assert "senza Markdown" in compose(demo, target, preview=True)[0]


def test_saving_conflicts_backup_and_integrity(demo):
    path = demo.resolve(demo.data["bindings"][0]["file"])
    before = path.read_bytes().replace(b"\n", b"\r\n")
    path.write_bytes(before)
    normalized = before.decode().replace("\r\n", "\n")
    demo.data["protection"][demo.relative(path)] = dict(whole=False, digest=protected_digest(normalized))
    check_integrity(demo, path, before.decode())
    with pytest.raises(ValueError, match="protetta"):
        save_markdown(path, before, normalized.replace("privo", "dotato"))
    updated = save_markdown(path, before, normalized + "\nRiga aggiunta.\n")
    assert b"Riga aggiunta.\r\n" in updated
    assert path.with_suffix(".md.bak").read_bytes() == before
    with pytest.raises(ValueError, match="cambiato"):
        save_markdown(path, before, normalized)


def test_ambiguous_and_circular_obsidian(tmp_path):
    for folder in ("a", "b"):
        (tmp_path / folder).mkdir()
        (tmp_path / folder / "nota.md").write_text("testo", encoding="utf-8")
    source = tmp_path / "origine.md"
    source.write_text("![[origine.md]]", encoding="utf-8")
    markdown = Markdown(tmp_path)
    markdown.parse("[[nota]]\n\n![[origine.md]]", source)
    assert any("ambiguo" in issue for issue in markdown.issues)
    assert any("circolare" in issue for issue in markdown.issues)


def test_duplicate_copies_linked_assets(demo, tmp_path):
    duplicate = demo.duplicate(tmp_path / "indipendente.cam.json")
    source = duplicate.resolve(duplicate.data["bindings"][0]["file"])
    assert source != demo.resolve(demo.data["bindings"][0]["file"])
    source.write_text(source.read_text(encoding="utf-8") + "\nModifica nella copia.\n", encoding="utf-8")
    assert compose(duplicate, tmp_path / "indipendente.docx") == []


def test_word_and_pdf(demo, tmp_path):
    import os

    if os.environ.get("CAM_TEST_WORD") != "1":
        pytest.skip("Impostare CAM_TEST_WORD=1 con Microsoft Word disponibile")
    docx, pdf = tmp_path / "uscita.docx", tmp_path / "uscita.pdf"
    export(demo, docx, pdf)
    assert pdf.read_bytes().startswith(b"%PDF-")
    assert docx.is_file()


def test_editor_and_live_preview(demo, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtCore import Qt
    from PySide6.QtWidgets import QApplication
    from cam_editor.window import Window

    app = QApplication.instance() or QApplication([])
    window = Window()
    window.auto_preview.setChecked(False)
    window.open_from_path(demo.path)
    assert "Finalità" in window.preview.toPlainText()
    window.mode.setCurrentIndex(0)
    assert "Modifica testo" in window.preview.toPlainText()
    window.editor.insertPlainText("Verifica interfaccia.\n\n")
    window.update_markdown()
    assert "Verifica interfaccia." in window.preview.toPlainText()
    assert window.manual_save()
    assert window.source.read_text(encoding="utf-8").startswith("Verifica interfaccia.")
    table = window.tree.findItems("2.3.1", Qt.MatchFlag.MatchStartsWith | Qt.MatchFlag.MatchRecursive)[0]
    window.tree.setCurrentItem(table)
    assert "Modifica tabella" in window.preview.toPlainText()
    window.close()
    app.processEvents()


def test_filter_tree_and_restore_branches(tmp_path, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from cam_editor.window import Window

    document = Document()
    document.add_heading("Copertura", 1)
    document.add_paragraph("Tecnico {{CAMPO}}")
    document.add_heading("Tavole", 2)
    document.add_paragraph("{{SCHEMA}}")
    template = tmp_path / "modello.docx"
    document.save(template)
    project = Project.create(tmp_path / "lavoro.cam.json", template)
    app = QApplication.instance() or QApplication([])
    window = Window()
    window.auto_preview.setChecked(False)
    window.set_project(project)
    root = window.tree.topLevelItem(0)
    root.setExpanded(False)
    window.tree_filter.setCurrentText("File da associare")
    assert root.isExpanded()
    assert root.child(0).isHidden()
    assert not root.child(1).isHidden()
    assert window.match_count.text() == "1 di 2"
    window.search.setText("Copertura")
    window.filter_tree()
    assert window.match_count.text() == "1 di 2"
    window.search.clear()
    window.tree_filter.setCurrentIndex(0)
    assert not root.isExpanded()
    window.tree.setCurrentItem(root.child(0))
    window.editor.setPlainText("Mario Rossi")
    window.search.setText("rossi")
    window.filter_tree()
    assert window.match_count.text() == "1 di 2"
    assert window.manual_save()
    window.tree_filter.setCurrentText("Compilato")
    assert window.match_count.text() == "1 di 2"
    window.tree_filter.setCurrentText("Da compilare")
    assert window.match_count.text() == "0 di 2"
    window.close()
    app.processEvents()


def compose_single(tmp_path, body, binding_options=None, content=None):
    document = Document()
    document.add_heading("Capitolo del modello", 1)
    document.add_paragraph("{{MD}}")
    template = tmp_path / "modello.docx"
    document.save(template)
    source = tmp_path / "RSA01-capitolo.md"
    source.write_text(body, encoding="utf-8")
    (tmp_path / "fonte.md").write_text("Fonte", encoding="utf-8")
    project = Project.create(tmp_path / "prova.cam.json", template)
    project.data["bindings"][0].update(binding_options or {})
    project.bind(project.data["bindings"][0], source)
    if content is not None:
        project.data["content"] = content
    target = tmp_path / "uscita.docx"
    issues = compose(project, target, preview=True)
    return Document(target), issues, target


def test_work_notes_are_excluded(tmp_path):
    body = ("---\nid: RSA01\n---\n\nTesto di consegna.\n\n> [!todo] Da fare\n> Verificare il layout.\n\n"
            "%% commento\nsu due righe %%\n\n> [!quote]\n> Citazione conservata.\n\nFine %%nota%%del testo.\n")
    document, issues, _ = compose_single(tmp_path, body)
    text = "\n".join(p.text for p in document.paragraphs)
    assert issues == []
    assert "Testo di consegna." in text and "Citazione conservata." in text
    assert "Verificare" not in text and "commento" not in text and "[!" not in text and "nota" not in text
    assert "Fine del testo." in text
    assert "id: RSA01" not in text
    (tmp_path / "b").mkdir()
    document, _, _ = compose_single(tmp_path / "b", body, content={"hide_callouts": False, "hide_comments": False})
    assert "Verificare il layout." in "\n".join(p.text for p in document.paragraphs)


def test_local_links_become_text(tmp_path):
    body = "Vedi [la fonte](fonte.md) e [il sito](https://example.org).\n"
    _, _, target = compose_single(tmp_path, body)
    with ZipFile(target) as archive:
        xml = archive.read("word/document.xml").decode()
        rels = archive.read("word/_rels/document.xml.rels").decode()
    assert "la fonte" in xml and "file:" not in rels and "example.org" in rels
    (tmp_path / "b").mkdir()
    _, _, target = compose_single(tmp_path / "b", body, content={"local_links": "collegamento"})
    with ZipFile(target) as archive:
        assert "file:" in archive.read("word/_rels/document.xml.rels").decode()


def test_heading_base_skip_title_and_numbers(tmp_path):
    body = "# Titolo del file\n\n## 1. Sottotitolo\n\nTesto.\n"
    options = dict(heading_base=2, skip_title=True)
    document, _, _ = compose_single(tmp_path, body, options, {"strip_heading_numbers": True})
    headings = [(p.style.name, p.text) for p in document.paragraphs if p.style.name.startswith("Heading")]
    assert headings == [("Heading 1", "Capitolo del modello"), ("Heading 3", "Sottotitolo")]


def test_forbidden_texts_block_export(tmp_path):
    body = "Importo ⟦DA COMPLETARE: quadro economico⟧.\n"
    _, issues, _ = compose_single(tmp_path, body, content={"forbidden": "⟦da completare; da verificare"})
    assert len(issues) == 1 and "da completare" in issues[0]


def test_latex_formulas_become_word_equations(tmp_path):
    body = ("Valore $A_b$ e $R_e=W_p-B_e$ in testo; costo 5$ e 10$ non è formula.\n\n"
            "| Voce | Formula |\n|---|---|\n| Relativa | $B_e$ |\n\n$$\n\\frac{CO_2}{kWh}\n$$\n")
    document, issues, _ = compose_single(tmp_path, body)
    xml = document.element.xml
    assert issues == []
    assert xml.count("<m:oMath>") + xml.count("<m:oMath ") >= 4
    assert "<m:oMathPara" in xml and "<m:f>" in xml and "<m:sSub>" in xml
    text = "\n".join(p.text for p in document.paragraphs)
    assert "costo 5$ e 10$" in text and "$A_b$" not in text


def test_formula_preview_html():
    from cam_editor.markdown import Markdown
    html = Markdown(".").preview("Indice $R_e=W_p-B_e$", Path("x.md"))
    assert "R<sub>e</sub>" in html and "$" not in html


def test_missing_list_style_inherits_normal(tmp_path):
    document = Document()
    document.styles["Normal"].font.name = "Montserrat Light"
    for name in ("List Bullet", "List Number"):
        element = document.styles[name].element
        element.getparent().remove(element)
    document.add_paragraph("{{MD}}")
    template = tmp_path / "modello.docx"
    document.save(template)
    source = tmp_path / "VC03-dati.md"
    source.write_text("- primo\n- secondo\n", encoding="utf-8")
    project = Project.create(tmp_path / "prova.cam.json", template)
    project.bind(project.data["bindings"][0], source)
    target = tmp_path / "uscita.docx"
    compose(project, target, preview=True)
    output = Document(target)
    assert output.styles["List Bullet"].base_style.name == "Normal"


def test_change_template_matches_by_context(tmp_path):
    document = Document()
    document.add_paragraph("Introduzione al capitolo uno.")
    document.add_paragraph("{{MD}}")
    document.add_paragraph("Descrizione dei dati utilizzati per la stima.")
    document.add_paragraph("{{MD}}")
    document.add_paragraph("Fine del modello.")
    template = tmp_path / "modello.docx"
    document.save(template)
    one, two = tmp_path / "uno.md", tmp_path / "due.md"
    one.write_text("Uno", encoding="utf-8")
    two.write_text("Due", encoding="utf-8")
    project = Project.create(tmp_path / "prova.cam.json", template)
    project.bind(project.data["bindings"][0], one)
    project.bind(project.data["bindings"][1], two)
    project.data["bindings"][1]["status"] = "Completato"
    project.save()
    # master modificato a mano: nuovi codici assenti, testo ritoccato, un segnaposto in più
    revised = Document()
    revised.add_paragraph("Introduzione al capitolo 1.")
    revised.add_paragraph("{{MD}}")
    revised.add_paragraph("Nuova sezione aggiunta.")
    revised.add_paragraph("{{MD}}")
    revised.add_paragraph("Descrizione dei dati utilizzati per la stima delle emissioni.")
    revised.add_paragraph("{{MD}}")
    revised.add_paragraph("Fine del modello.")
    master = tmp_path / "master.docx"
    revised.save(master)
    report = project.change_template(master)
    files = [Path(b["file"]).name if b["file"] else "" for b in project.data["bindings"]]
    assert files == ["uno.md", "", "due.md"]
    assert project.data["bindings"][2]["status"] == "Completato"
    assert len(report["testo"]) == 2 and len(report["nuovi"]) == 1 and report["persi"] == []


def test_preview_colors(tmp_path):
    from cam_editor.word import preview_state
    assert preview_state(None) == "associare"
    assert preview_state({"file": ""}) == "associare"
    assert preview_state({"file": "a.md", "status": "In lavorazione"}) == "compilare"
    assert preview_state({"file": "a.md", "status": "Completato"}) == "compilato"
    assert preview_state({"value": ""}, field=True) == "compilare"
    document, _, _ = compose_single(tmp_path, "Testo\\n\\n| a | b |\\n|---|---|\\n| 1 | 2 |\\n")
    xml = document.element.xml
    assert 'w:fill="FFF2A8"' in xml


def test_highlight_follows_export(tmp_path):
    body = "Testo\n"
    document, _, _ = compose_single(tmp_path, body, content={"preview_colors": False})
    assert "w:fill=\"FFF2A8\"" not in document.element.xml
    (tmp_path / "b").mkdir()
    document = Document()
    document.add_paragraph("{{MD}}")
    document.save(tmp_path / "b" / "modello.docx")
    (tmp_path / "b" / "c.md").write_text("Testo", encoding="utf-8")
    project = Project.create(tmp_path / "b" / "p.cam.json", tmp_path / "b" / "modello.docx")
    project.bind(project.data["bindings"][0], tmp_path / "b" / "c.md")
    project.data["bindings"][0]["status"] = "Completato"
    compose(project, tmp_path / "b" / "out.docx")
    assert 'w:fill="C9E8C3"' in Document(tmp_path / "b" / "out.docx").element.xml


def test_external_markdown_changes(demo, monkeypatch):
    import os
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication, QMessageBox
    from cam_editor.window import Window

    app = QApplication.instance() or QApplication([])
    window = Window()
    window.auto_preview.setChecked(False)
    window.open_from_path(demo.path)
    scheduled = []
    monkeypatch.setattr(window, "schedule_pdf", lambda: scheduled.append(1))
    window.external_change()
    # un capitolo non aperto modificato da Obsidian aggiorna l'anteprima
    other = next(demo.resolve(b["file"]) for b in demo.data["bindings"]
                 if b.get("file") and demo.resolve(b["file"]) != window.source and b["file"].endswith(".md"))
    other.write_text(other.read_text(encoding="utf-8") + "\nAggiunta esterna.\n", encoding="utf-8")
    os.utime(other, ns=(1, 2_000_000_000_000_000_000))
    window.external_change()
    assert scheduled
    # il capitolo aperto senza modifiche si ricarica da solo
    source = window.source
    source.write_text(source.read_text(encoding="utf-8") + "\nRiga esterna.\n", encoding="utf-8")
    window.external_change()
    assert "Riga esterna." in window.editor.toPlainText()
    # con modifiche non salvate chiede quale versione tenere
    window.editor.appendPlainText("Testo mio.")
    asked = []
    monkeypatch.setattr(window, "ask_conflict", lambda changed: asked.append(changed))
    source.write_text(source.read_text(encoding="utf-8") + "\nAltra riga.\n", encoding="utf-8")
    window.external_change()
    window.external_change()
    assert len(asked) == 1 and "Testo mio." in window.editor.toPlainText()


def test_manual_highlight(tmp_path):
    from docx.enum.text import WD_COLOR_INDEX
    document, issues, _ = compose_single(tmp_path, "Testo ==da evidenziare== e normale.\n",
                                         content={"preview_colors": False})
    runs = [run for p in document.paragraphs for run in p.runs]
    marked = [run.text for run in runs if run.font.highlight_color == WD_COLOR_INDEX.YELLOW]
    assert marked == ["da evidenziare"] and issues == []
    assert "==" not in "".join(run.text for run in runs)


def test_mark_text_button(demo, monkeypatch):
    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from cam_editor.window import Window

    app = QApplication.instance() or QApplication([])
    window = Window()
    window.auto_preview.setChecked(False)
    window.open_from_path(demo.path)
    text = window.editor.toPlainText()
    target = "Relazione dimostrativa"
    cursor = window.editor.textCursor()
    cursor.setPosition(text.index(target))
    cursor.setPosition(text.index(target) + len(target), cursor.MoveMode.KeepAnchor)
    window.editor.setTextCursor(cursor)
    window.mark_text()
    assert "==Relazione dimostrativa==" in window.editor.toPlainText()
    window.mark_text()
    assert "==" not in window.editor.toPlainText()
    window.editor.document().setModified(False)
    window.baseline = window.editor.toPlainText().encode("utf-8")


def test_manual_highlight_colors(tmp_path, demo, monkeypatch):
    from docx.enum.text import WD_COLOR_INDEX
    body = ('Uno ==giallo== due <mark style="background: #BBFABB;">verde</mark> '
            'tre <mark style="background: #FF5582A6;">rosso</mark> quattro <mark style="background: #ADDEFF;">celeste</mark>.\n')
    document, issues, _ = compose_single(tmp_path, body, content={"preview_colors": False})
    colors = {run.text: run.font.highlight_color for p in document.paragraphs for run in p.runs if run.font.highlight_color}
    assert colors == {"giallo": WD_COLOR_INDEX.YELLOW, "verde": WD_COLOR_INDEX.BRIGHT_GREEN,
                      "rosso": WD_COLOR_INDEX.RED, "celeste": WD_COLOR_INDEX.TURQUOISE}
    assert "<mark" not in "\n".join(p.text for p in document.paragraphs)

    monkeypatch.setenv("QT_QPA_PLATFORM", "offscreen")
    from PySide6.QtWidgets import QApplication
    from cam_editor.window import Window
    app = QApplication.instance() or QApplication([])
    window = Window()
    window.auto_preview.setChecked(False)
    window.open_from_path(demo.path)
    text = window.editor.toPlainText()
    target = "Relazione dimostrativa"
    cursor = window.editor.textCursor()
    cursor.setPosition(text.index(target))
    cursor.setPosition(text.index(target) + len(target), cursor.MoveMode.KeepAnchor)
    window.editor.setTextCursor(cursor)
    window.choose_mark("verde")
    assert '<mark style="background: #BBFABB;">Relazione dimostrativa</mark>' in window.editor.toPlainText()
    window.mark_text("celeste")
    assert '<mark style="background: #ADDEFF;">Relazione dimostrativa</mark>' in window.editor.toPlainText()
    window.mark_text("giallo")
    assert "==Relazione dimostrativa==" in window.editor.toPlainText()
    window.mark_text(remove=True)
    assert window.editor.toPlainText() == text
    window.baseline = text.encode("utf-8")


def test_word_server_loop():
    import threading
    from multiprocessing import Pipe
    from cam_editor.wordserver import serve

    class FakeSession:
        def __init__(self):
            self.calls, self.closed = [], False

        def render(self, source, target, navigation):
            if source == "errore":
                raise ValueError("documento danneggiato")
            self.calls.append((source, target, navigation))

        def close(self):
            self.closed = True

    parent, child = Pipe()
    session = FakeSession()
    thread = threading.Thread(target=serve, args=(child, session))
    thread.start()
    parent.send(("a.docx", "a.pdf", True))
    assert parent.recv() == (True, "")
    parent.send(("errore", "b.pdf", True))
    ok, message = parent.recv()
    assert not ok and "danneggiato" in message
    parent.send(("c.docx", "c.pdf", False))
    assert parent.recv() == (True, "")
    parent.send(None)
    thread.join(5)
    assert session.calls == [("a.docx", "a.pdf", True), ("c.docx", "c.pdf", False)] and session.closed


def test_missing_table_style_is_compact(tmp_path):
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    document = Document()
    document.styles["Normal"].paragraph_format.line_spacing = 1.5
    document.add_paragraph("{{MD}}")
    template = tmp_path / "modello.docx"
    document.save(template)
    source = tmp_path / "DNSH01.md"
    source.write_text("| A | B |\n|---|---|\n| 1 | 2 |\n", encoding="utf-8")
    project = Project.create(tmp_path / "prova.cam.json", template)
    project.bind(project.data["bindings"][0], source)
    compose(project, tmp_path / "uscita.docx", preview=True)
    style = Document(tmp_path / "uscita.docx").styles["Tabella"]
    assert style.paragraph_format.line_spacing == 1.0
    assert style.paragraph_format.alignment == WD_ALIGN_PARAGRAPH.LEFT


def test_latex_symbols_in_tables(tmp_path):
    from cam_editor.formule import latex_to_html
    body = ("| Voce | Formula |\n|---|---|\n| Modulo | $\\lvert x \\rvert$ |\n| Temperatura | $25^\\circ C$ |\n"
            "| Radice | $\\sqrt[3]{V}$ |\n| Media | $\\bar{x}$ e $\\left. y \\right|$ |\n")
    document, issues, _ = compose_single(tmp_path, body)
    xml = document.element.xml
    assert issues == [] and "\\lvert" not in xml and "\\rvert" not in xml and "<m:bar>" in xml
    assert "°" in xml and "<m:degHide" not in xml
    assert "." not in latex_to_html("\\left. y \\right|")


def test_table_formulas_pipes_alignment_and_adjacent_tables(tmp_path):
    body = ("| Sx | Centro | Dx |\n|:--|:--:|--:|\n| $|x|$ | $b_1$ | testo $c^2$ |\n\n"
            "| Costo | Nota |\n|---|---|\n| $5 e $10 | $\\alpha$ |\n")
    html = Markdown(".").preview(body, Path("x.md"))
    assert "<i>|x|</i>" in html and "$5 e $10" in html
    document, issues, _ = compose_single(tmp_path, body)
    xml = document.element.xml
    assert issues == [] and "\\vert" not in xml
    assert len(document.tables) == 2
    # formula sola nella cella: allineata come la colonna, non centrata come formula a sé
    assert re.findall(r'm:jc m:val="(\w+)"', xml) == ["left", "center", "left"]


def test_legacy_and_new_paths(demo, tmp_path):
    from cam_editor.window import new_project_path

    assert demo.path.suffix == ".mdbind"
    legacy = demo.path.rename(demo.path.with_suffix(".cam.json"))
    project = Project.open(legacy)
    project.save()
    assert legacy.exists() and not demo.path.exists()
    target = new_project_path(tmp_path / "copia.v2.cam.json")
    assert target.name == "copia.v2.mdbind"
    assert new_project_path(target) == target
    assert new_project_path(tmp_path / "copia.v2") == target
    project.duplicate(target)
    for path in (legacy, target):
        reopened = Project.open(path)
        assert reopened.resolve(reopened.data["original"]).is_file()
        assert reopened.data["bindings"]


def test_browser_fallback(tmp_path, monkeypatch):
    from cam_editor.drawings import browser_path

    for key in ("ProgramFiles", "ProgramFiles(x86)", "LOCALAPPDATA"):
        monkeypatch.setenv(key, str(tmp_path))
    for relative in ("Microsoft/Edge/Application/msedge.exe", "Google/Chrome/Application/chrome.exe"):
        browser = tmp_path / relative
        browser.parent.mkdir(parents=True)
        browser.touch()
        assert browser_path() == browser
