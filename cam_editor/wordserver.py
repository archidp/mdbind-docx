"""Word sempre aperto per l'anteprima.

Prima ogni anteprima avviava un nuovo processo del programma e una nuova istanza di Word
(diversi secondi). Ora un processo di servizio resta attivo con Word aperto e nascosto:
riceve i documenti da convertire su una connessione locale protetta da chiave. Se qualcosa
va storto si torna al metodo precedente, un processo per volta.
"""

import atexit
import os
import secrets
import subprocess
import sys
import threading
from multiprocessing.connection import Client, Listener
from pathlib import Path

TIMEOUT = 90


def refresh_preview(document):
    """Aggiornamento leggero per l'anteprima: solo i sommari, senza ripaginazioni ripetute."""
    for toc in document.TablesOfContents:
        toc.Update()


class WordSession:
    """Lato servizio: tiene Word aperto e converte un documento alla volta."""

    def __init__(self):
        import pythoncom
        pythoncom.CoInitialize()
        self.app = None

    def application(self):
        import pythoncom
        from win32com.client import DispatchEx
        if self.app is not None:
            try:
                self.app.Documents.Count
                return self.app
            except pythoncom.com_error:
                self.app = None
        self.app = DispatchEx("Word.Application")
        self.app.Visible = False
        self.app.DisplayAlerts = 0
        self.app.AutomationSecurity = 3
        self.app.Options.UpdateLinksAtOpen = False
        return self.app

    def render(self, source, target, navigation):
        import pythoncom
        app = self.application()
        document = app.Documents.Open(str(Path(source).resolve()), AddToRecentFiles=False, Visible=False)
        try:
            refresh_preview(document)
            document.ExportAsFixedFormat(str(Path(target).resolve()), 17, CreateBookmarks=2 if navigation else 0)
        finally:
            try:
                document.Close(False)
            except pythoncom.com_error:
                try:
                    while app.Documents.Count:
                        app.Documents(1).Close(False)
                except pythoncom.com_error:
                    pass

    def close(self):
        import pythoncom
        try:
            if self.app is not None:
                self.app.Quit(0)
        except pythoncom.com_error:
            pass
        finally:
            self.app = None
            pythoncom.CoUninitialize()


def serve(connection, session):
    """Ciclo del servizio: una richiesta (source, target, navigation) → risposta (ok, messaggio)."""
    try:
        while True:
            try:
                request = connection.recv()
            except (EOFError, OSError):
                return
            if request is None:
                return
            source, target, navigation = request
            try:
                session.render(source, target, navigation)
                connection.send((True, ""))
            except Exception as exc:
                connection.send((False, f"Microsoft Word: {exc}"))
    finally:
        session.close()


def server_main(args):
    """Avvio del processo di servizio: cam_editor --word-server porta chiave."""
    port, key = int(args[0]), bytes.fromhex(args[1])
    connection = Client(("127.0.0.1", port), authkey=key)
    serve(connection, WordSession())
    return 0


class PreviewRenderer:
    """Lato programma: avvia il servizio alla prima anteprima e lo riusa."""

    def __init__(self):
        self.process = self.connection = None
        self.lock = threading.Lock()
        atexit.register(self.stop)

    def start(self):
        key = secrets.token_bytes(16)
        listener = Listener(("127.0.0.1", 0), authkey=key)
        prefix = [sys.executable] if getattr(sys, "frozen", False) else [sys.executable, "-m", "cam_editor"]
        self.process = subprocess.Popen(
            [*prefix, "--word-server", str(listener.address[1]), key.hex()],
            stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
        accepted = {}

        def accept():
            try:
                accepted["connection"] = listener.accept()
            except Exception as exc:
                accepted["error"] = exc

        thread = threading.Thread(target=accept, daemon=True)
        thread.start()
        thread.join(30)
        listener.close()
        if "connection" not in accepted:
            self.stop()
            raise RuntimeError("Il servizio di anteprima Word non è partito.")
        self.connection = accepted["connection"]

    def render(self, source, target, navigation=True):
        """Converte in PDF; restituisce False se il servizio non è disponibile (si usa il metodo classico)."""
        with self.lock:
            for attempt in range(2):
                try:
                    if self.process is None or self.process.poll() is not None or self.connection is None:
                        self.stop()
                        self.start()
                    self.connection.send((str(source), str(target), bool(navigation)))
                    if not self.connection.poll(TIMEOUT):
                        self.stop()
                        raise RuntimeError("Microsoft Word non ha risposto entro 90 secondi.")
                    ok, message = self.connection.recv()
                    if not ok:
                        raise RuntimeError(message)
                    return True
                except (EOFError, OSError, ConnectionError):
                    self.stop()
                    if attempt:
                        return False
        return False

    def stop(self):
        if self.connection is not None:
            try:
                self.connection.send(None)
                self.connection.close()
            except (OSError, ValueError):
                pass
            self.connection = None
        if self.process is not None:
            try:
                self.process.wait(10)
            except subprocess.TimeoutExpired:
                self.process.kill()
            self.process = None


PREVIEW = PreviewRenderer() if os.name == "nt" else None
