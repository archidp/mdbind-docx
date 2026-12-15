"""Render local Excalidraw drawings using the bundled SDK."""

import base64
import html
import json
import os
import re
import subprocess
from functools import lru_cache
from pathlib import Path
from tempfile import TemporaryDirectory

ASSETS = Path(__file__).with_name("excalidraw_assets")
DRAWING_EXTENSIONS = {".excalidraw"}


def browser_path():
    for browser in ("Google/Chrome/Application/chrome.exe", "Microsoft/Edge/Application/msedge.exe"):
        for key in ("ProgramFiles(x86)", "ProgramFiles", "LOCALAPPDATA"):
            folder = os.environ.get(key)
            if folder and (candidate := Path(folder) / browser).is_file():
                return candidate
    raise ValueError("Per gli schemi Excalidraw installa Google Chrome.")


def drawing_version(path):
    try:
        info = path.stat()
        return info.st_mtime_ns, info.st_size
    except OSError:
        return None


@lru_cache(maxsize=12)
def drawing_png(content):
    bundle = ASSETS / "renderer.js"
    if not bundle.is_file():
        raise ValueError("Il renderer Excalidraw non è installato. Ricompila MDBind con build.ps1.")
    encoded = base64.b64encode(content).decode("ascii")
    assets_url = ASSETS.resolve().as_uri() + "/"
    bundle_url = html.escape(bundle.resolve().as_uri(), quote=True)
    with TemporaryDirectory(prefix="cam-drawing-", ignore_cleanup_errors=True) as directory:
        folder = Path(directory)
        page = folder / "render.html"
        page.write_text(f"""<!doctype html><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; script-src 'unsafe-inline' file:; img-src data: blob:; font-src file: data:; style-src 'unsafe-inline'; connect-src file:; worker-src blob:">
<script>window.EXCALIDRAW_ASSET_PATH = {json.dumps(assets_url)};</script>
<script id="drawing" type="application/json">{encoded}</script>
<pre id="result"></pre>
<script src="{bundle_url}"></script>""", encoding="utf-8")
        try:
            process = subprocess.run(
                [str(browser_path()), "--headless", "--disable-gpu", "--no-first-run",
                 "--disable-background-networking", "--allow-file-access-from-files",
                 f"--user-data-dir={folder / 'profile'}", "--virtual-time-budget=8000",
                 "--dump-dom", page.as_uri()],
                capture_output=True, timeout=30, creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
            )
        except subprocess.TimeoutExpired as exc:
            raise ValueError("Il renderer Excalidraw non ha risposto entro 30 secondi.") from exc
    output = process.stdout.decode("utf-8", errors="replace")
    match = re.search(r'<pre id="result">(.*?)</pre>', output, re.S)
    result = html.unescape(match[1]) if match else ""
    prefix = "data:image/png;base64,"
    if not result.startswith(prefix):
        raise ValueError(result or "Il browser non ha restituito un’immagine Excalidraw. Prova con Google Chrome.")
    return base64.b64decode(result[len(prefix):], validate=True)
