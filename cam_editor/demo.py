"""Genera i file di esempio senza prescrizioni normative."""

import sys
from pathlib import Path

from docx import Document
from PySide6.QtGui import QColor, QImage, QPainter

from .project import Project, protected_digest
from .word import element


def build_demo(root):
    root = Path(root).resolve()
    root.mkdir(parents=True, exist_ok=True)
    vault = root / "vault"
    attachments = vault / "allegati"
    attachments.mkdir(parents=True)
    notes = vault / "note"
    notes.mkdir()
    image = QImage(640, 270, QImage.Format.Format_RGB32)
    image.fill(QColor("#e5ecf0"))
    with QPainter(image) as painter:
        painter.fillRect(65, 55, 180, 150, QColor("#2c6372"))
        painter.fillRect(395, 55, 180, 150, QColor("#728f60"))
        painter.fillRect(245, 126, 150, 8, QColor("#253944"))
    image.save(str(attachments / "schema.png"))

    titles = ["Premessa", "2.3.1 — Riepilogo elaborati", "2.3.2 — Schema di esempio", "2.4.1 — Riferimenti interni"]
    texts = [
        "## Finalità\n\nRelazione dimostrativa per provare la composizione.\n\n"
        "<!-- cam:protetto -->\nTesto dimostrativo protetto, privo di valore normativo.\n<!-- /cam:protetto -->\n\n"
        "La verifica progettuale sarà allegata alla versione di lavoro.[^demo]\n\n[^demo]: Nota dimostrativa.\n",
        "| Elaborato | Stato |\n| --- | --- |\n| Relazione | In lavorazione |\n| Tavola grafica | Da verificare |\n",
        "Schema illustrativo con due aree collegate.\n\n![[schema.png|460]]\n",
        "Consulta [[Promemoria|la nota di lavoro]].\n\n![[Dettaglio.md]]\n",
    ]
    (notes / "Promemoria.md").write_text("# Promemoria\n\nMateriale di lavoro dimostrativo.\n", encoding="utf-8")
    (notes / "Dettaglio.md").write_text("### Contenuto incorporato\n\n- Scheda di esempio\n- Verifica di esempio\n", encoding="utf-8")
    document = Document()
    document.add_heading("Relazione dimostrativa", 0)
    document.sections[0].header.paragraphs[0].text = "MDBind — Esempio"
    footer = document.sections[0].footer.paragraphs[0]
    footer.add_run("Pagina ")
    footer._p.append(element("fldSimple", instr="PAGE"))
    footer.add_run(" di ")
    footer._p.append(element("fldSimple", instr="NUMPAGES"))
    for i, title in enumerate(titles):
        document.add_heading(title, 1)
        p = document.add_table(1, 1).cell(0, 0).paragraphs[0] if i == 1 else document.add_paragraph()
        p.add_run("{{")
        p.add_run("MD").bold = True
        p.add_run("}}")
    template = root / "Template.docx"
    document.save(template)
    project = Project.create(root / "Relazione dimostrativa.mdbind", template)
    for i, (binding, text) in enumerate(zip(project.data["bindings"], texts), 1):
        file = vault / f"Criterio {i}.md"
        with file.open("w", encoding="utf-8", newline="\n") as stream:
            stream.write(text)
        project.bind(binding, file)
        if i == 1:
            project.data["protection"][project.relative(file)] = {
                "whole": False, "digest": protected_digest(text)
            }
    project.data["vault"] = project.relative(vault)
    project.data["styles"]["Normal"] = {"size": 11, "alignment": "giustificato"}
    project.data["images"] = {"alignment": "centro", "captions": True}
    project.save()
    return project


if __name__ == "__main__":
    print(build_demo(sys.argv[1] if len(sys.argv) > 1 else "esempio").path)
