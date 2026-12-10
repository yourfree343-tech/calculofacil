"""Actualizaciones desde las versiones (releases) públicas de GitHub.

Cada versión publicada lleva el instalador «CalculoFacil-<versión>-instalador.exe» como archivo adjunto.
El programa compara su versión con la última publicada y, si hay una nueva, descarga el instalador
y lo ejecuta; el instalador cierra el programa, lo actualiza y lo vuelve a abrir.
"""
import json
import os
import re
import subprocess
import sys
import tempfile
import urllib.request

from PySide6.QtCore import QObject, Qt, Signal, Slot

from . import GITHUB_REPO, __version__

API = f"https://api.github.com/repos/{GITHUB_REPO}/releases/latest"


def _ssl_context():
    """Verifica HTTPS con Windows (completa la cadena de certificados como el navegador)."""
    import ssl
    try:
        import truststore
        return truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
    except Exception:
        try:
            import certifi
            return ssl.create_default_context(cafile=certifi.where())
        except Exception:
            return ssl.create_default_context()


def _open(req, timeout):
    return urllib.request.urlopen(req, timeout=timeout, context=_ssl_context())


UA = {"User-Agent": "CalculoFacil-updater", "Accept": "application/vnd.github+json"}


def parse_version(v):
    nums = re.findall(r"\d+", v or "")
    return tuple(int(n) for n in nums[:4]) + (0,) * (4 - len(nums[:4]))


def latest_release(timeout=8):
    """Devuelve dict(version, notes, url, size, page) de la última versión, o None si no hay ninguna."""
    req = urllib.request.Request(API, headers=UA)
    try:
        with _open(req, timeout) as r:
            data = json.load(r)
    except urllib.error.HTTPError as e:
        if e.code == 404:  # todavía no hay versiones publicadas
            return None
        raise
    asset = next((a for a in data.get("assets", []) if a["name"].lower().endswith("instalador.exe")), None)
    return dict(version=data.get("tag_name", "").lstrip("vV"), notes=data.get("body") or "",
                url=asset["browser_download_url"] if asset else None, size=asset["size"] if asset else 0,
                name=asset["name"] if asset else "", page=data.get("html_url", ""))


def is_newer(remote, local=__version__):
    return parse_version(remote) > parse_version(local)


def download(url, name, progress=None, cancelled=lambda: False):
    folder = os.path.join(tempfile.gettempdir(), "CalculoFacil-actualizacion")
    os.makedirs(folder, exist_ok=True)
    path = os.path.join(folder, os.path.basename(name) or "CalculoFacil-instalador.exe")
    req = urllib.request.Request(url, headers={"User-Agent": UA["User-Agent"]})
    with _open(req, 30) as r, open(path + ".part", "wb") as f:
        total = int(r.headers.get("Content-Length") or 0)
        done = 0
        while True:
            if cancelled():
                raise RuntimeError("Descarga cancelada.")
            chunk = r.read(256 * 1024)
            if not chunk:
                break
            f.write(chunk)
            done += len(chunk)
            if progress:
                progress(done, total)
    os.replace(path + ".part", path)
    return path


def run_installer(path):
    """Lanza el instalador en modo silencioso; cierra y vuelve a abrir el programa él solo."""
    subprocess.Popen([path, "/SILENT", "/SP-", "/CLOSEAPPLICATIONS", "/RESTARTAPPLICATIONS"],
                     close_fds=True, creationflags=getattr(subprocess, "DETACHED_PROCESS", 0))


def can_self_update():
    """Solo se actualiza solo el programa instalado (el .exe), no al ejecutarlo desde el código."""
    return getattr(sys, "frozen", False)


class _Receiver(QObject):
    """Vive en el hilo de la ventana: así el resultado se procesa (y se muestran avisos) en el hilo principal.

    La comprobación va en un hilo de Python «daemon»: si se cierra el programa mientras busca, el hilo muere con
    él. (Con un QThread, cerrar en esos segundos hacía que Windows cortara el proceso con un error.)
    """
    done = Signal(object, str)

    def __init__(self, parent, callback):
        super().__init__(parent)
        self.callback = callback
        self.done.connect(self.on_done, Qt.QueuedConnection)

    @Slot(object, str)
    def on_done(self, info, err):
        _pending.discard(self)
        self.callback(info, err)
        self.deleteLater()


_pending = set()    # receptores sin ventana: se guardan aquí para que Python no los borre antes de tiempo


def check_async(parent, callback):
    import threading
    rec = _Receiver(parent, callback)
    _pending.add(rec)

    def work():
        try:
            info, err = latest_release(), ""
        except Exception as e:
            info, err = None, str(e)
        try:
            rec.done.emit(info, err)
        except RuntimeError:      # la ventana ya se cerró
            pass
    t = threading.Thread(target=work, daemon=True)
    t.start()
    return t
