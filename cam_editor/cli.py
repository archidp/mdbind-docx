"""Esportazione da terminale con il motore di MDBind."""

import argparse
import sys
from datetime import datetime
from pathlib import Path
from tempfile import mkdtemp

from .project import Project
from .word import export


def export_command(arguments):
    parser = argparse.ArgumentParser(
        prog="python -m cam_editor export",
        description="Esporta un progetto MDBind in Word e PDF.",
    )
    parser.add_argument("project", type=Path, help="File .mdbind o .cam.json")
    parser.add_argument("-f", "--format", choices=("word", "pdf", "both"), default="both",
                        help="Formato di uscita (predefinito: both)")
    parser.add_argument("-o", "--out", type=Path, help="Cartella di destinazione (predefinita: Export accanto al progetto)")
    args = parser.parse_args(arguments)
    path = args.project.resolve()
    if not path.is_file() or not path.name.lower().endswith((".mdbind", ".cam.json")):
        parser.error(f"Progetto .mdbind o .cam.json non trovato: {path}")

    directory = None
    try:
        project = Project.open(path)
        name = path.stem if path.suffix.lower() == ".mdbind" else Path(path.stem).stem
        root = (args.out or path.parent / "Export").resolve()
        root.mkdir(parents=True, exist_ok=True)
        prefix = f"{name}-{datetime.now():%Y%m%d-%H%M%S}-"
        directory = Path(mkdtemp(prefix=prefix, dir=root))
        docx = directory / f"{name}.docx" if args.format != "pdf" else None
        pdf = directory / f"{name}.pdf" if args.format != "word" else None
        export(project, docx, pdf)
    except Exception as error:
        print(f"Esportazione fallita: {error}", file=sys.stderr)
        if directory:
            try:
                directory.rmdir()
            except OSError:
                print(f"Controlla la cartella di esportazione: {directory}", file=sys.stderr)
        return 1
    for output in (docx, pdf):
        if output:
            print(output)
    return 0
