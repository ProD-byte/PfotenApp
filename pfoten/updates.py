"""Automatische Updates über GitHub-Releases (Repository PfotenApp-Download).

Ablauf: Beim Start wird im Hintergrund die neueste Version abgefragt. Ist sie
neuer, erscheint ein Hinweis. „Jetzt aktualisieren“ lädt den Installer, schließt
die App, installiert still und startet die neue Version wieder.
Ohne Internet passiert nichts."""
from __future__ import annotations

import json
import re
import subprocess
import sys
import urllib.request
from dataclasses import dataclass
from pathlib import Path

from PySide6.QtCore import QObject, QSettings, Qt, QThread, QTimer, Signal
from PySide6.QtWidgets import (QApplication, QDialog, QHBoxLayout, QLabel,
                               QMessageBox, QProgressDialog, QPushButton,
                               QTextBrowser, QVBoxLayout)

from . import __version__
from .gemeinsam import APP_NAME, ORG_NAME, TEMP

REPO = "ProD-byte/PfotenApp-Download"
API = f"https://api.github.com/repos/{REPO}/releases/latest"
ERLAUBTE_DOWNLOADS = (f"https://github.com/{REPO}/releases/download/",)
USER_AGENT = "PfotenApp-Updater"


def version_tupel(text: str) -> tuple[int, ...]:
    zahlen = re.findall(r"\d+", text or "")
    return tuple(int(z) for z in zahlen[:4]) or (0,)


@dataclass
class UpdateInfo:
    version: str
    notizen: str
    url: str
    groesse: int
    seite: str


def neueste_version(timeout=6) -> UpdateInfo | None:
    """Fragt GitHub nach dem neuesten Release. Gibt None bei Fehler/ohne Installer."""
    req = urllib.request.Request(API, headers={"User-Agent": USER_AGENT, "Accept": "application/vnd.github+json"})
    with urllib.request.urlopen(req, timeout=timeout) as antwort:
        daten = json.loads(antwort.read().decode("utf-8"))
    for asset in daten.get("assets", []):
        name = asset.get("name", "")
        url = asset.get("browser_download_url", "")
        if re.fullmatch(r"PfotenApp-Setup.*\.exe", name) and url.startswith(ERLAUBTE_DOWNLOADS):
            return UpdateInfo(version=daten.get("tag_name", "").lstrip("vV"), notizen=daten.get("body") or "",
                              url=url, groesse=int(asset.get("size") or 0), seite=daten.get("html_url", ""))
    return None


def ist_neuer(info: UpdateInfo | None, aktuell: str = __version__) -> bool:
    return info is not None and version_tupel(info.version) > version_tupel(aktuell)


# --------------------------------------------------------------------------- #
# Hintergrund-Abfrage und Download
# --------------------------------------------------------------------------- #
class _Pruefer(QObject):
    fertig = Signal(object, str)     # UpdateInfo|None, Fehlertext

    def los(self):
        try:
            self.fertig.emit(neueste_version(), "")
        except Exception as ex:
            self.fertig.emit(None, str(ex))


class _Lader(QObject):
    fortschritt = Signal(int, int)
    fertig = Signal(str, str)        # pfad, fehler

    def __init__(self, info: UpdateInfo, ziel: Path):
        super().__init__()
        self.info, self.ziel, self.abbruch = info, ziel, False

    def los(self):
        try:
            self.ziel.parent.mkdir(parents=True, exist_ok=True)
            tmp = self.ziel.with_suffix(".teil")
            req = urllib.request.Request(self.info.url, headers={"User-Agent": USER_AGENT})
            with urllib.request.urlopen(req, timeout=30) as antwort, open(tmp, "wb") as f:
                gesamt = int(antwort.headers.get("Content-Length") or self.info.groesse or 0)
                geladen = 0
                while True:
                    if self.abbruch:
                        raise InterruptedError("abgebrochen")
                    block = antwort.read(256 * 1024)
                    if not block:
                        break
                    f.write(block)
                    geladen += len(block)
                    self.fortschritt.emit(geladen, gesamt)
            if self.info.groesse and tmp.stat().st_size != self.info.groesse:
                raise IOError("Die Datei ist unvollständig angekommen.")
            with open(tmp, "rb") as f:
                if f.read(2) != b"MZ":
                    raise IOError("Die heruntergeladene Datei ist kein Windows-Programm.")
            tmp.replace(self.ziel)
            self.fertig.emit(str(self.ziel), "")
        except Exception as ex:
            self.fertig.emit("", str(ex))


class UpdateDialog(QDialog):
    def __init__(self, info: UpdateInfo, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Update verfügbar")
        self.resize(520, 420)
        self.wahl = "spaeter"
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(f"<h3>🐾 Neue Version {info.version} ist da</h3>"
                             f"Installiert ist Version {__version__}. Ihre Daten bleiben beim Aktualisieren erhalten."))
        notizen = QTextBrowser()
        notizen.setOpenExternalLinks(True)
        notizen.setMarkdown(info.notizen or "Keine Beschreibung.")
        lay.addWidget(notizen, 1)
        zeile = QHBoxLayout()
        for text, wahl, primaer in (("Diese Version überspringen", "ueberspringen", False),
                                    ("Später", "spaeter", False), ("Jetzt aktualisieren", "jetzt", True)):
            b = QPushButton(text)
            if primaer:
                b.setObjectName("primaer")
                b.setDefault(True)
            b.clicked.connect(lambda _=False, w=wahl: self._ende(w))
            zeile.addWidget(b)
        lay.addLayout(zeile)

    def _ende(self, wahl):
        self.wahl = wahl
        self.accept()


class Updater(QObject):
    """Hängt am Hauptfenster; kümmert sich um Abfrage, Dialog, Download, Installation."""

    def __init__(self, fenster):
        super().__init__(fenster)
        self.fenster = fenster
        self._thread = None

    def einstellungen(self):
        return QSettings(ORG_NAME, APP_NAME)

    def automatisch_beim_start(self):
        """Nur in der installierten App (nicht beim Entwickeln) und wenn nicht abgeschaltet."""
        if not getattr(sys, "frozen", False):
            return
        if self.einstellungen().value("updates/automatisch", True, type=bool):
            QTimer.singleShot(4000, lambda: self.pruefen(still=True))

    def pruefen(self, still=False):
        if self._thread is not None:
            return
        self._still = still
        self._thread = QThread(self)
        self._pruefer = _Pruefer()
        self._pruefer.moveToThread(self._thread)
        self._thread.started.connect(self._pruefer.los)
        self._pruefer.fertig.connect(self._ergebnis)
        self._thread.start()

    def _thread_ende(self):
        if self._thread:
            self._thread.quit()
            self._thread.wait()
            self._thread = None

    def _ergebnis(self, info, fehler):
        self._thread_ende()
        if fehler or info is None:
            if not self._still:
                QMessageBox.information(self.fenster, "Updates", "Die Update-Prüfung hat nicht geklappt "
                                        "(keine Internetverbindung?).\n\n" + (fehler or "Kein Installer gefunden."))
            return
        if not ist_neuer(info):
            if not self._still:
                QMessageBox.information(self.fenster, "Updates", f"Sie haben die neueste Version ({__version__}).")
            return
        if self._still and self.einstellungen().value("updates/uebersprungen", "") == info.version:
            return
        dlg = UpdateDialog(info, self.fenster)
        dlg.exec()
        if dlg.wahl == "ueberspringen":
            self.einstellungen().setValue("updates/uebersprungen", info.version)
        elif dlg.wahl == "jetzt":
            self._herunterladen(info)

    def _herunterladen(self, info: UpdateInfo):
        if not getattr(sys, "frozen", False):
            QMessageBox.information(self.fenster, "Updates", "Automatisches Installieren geht nur in der installierten "
                                    f"App.\nDownload-Seite: {info.seite}")
            return
        ziel = TEMP / f"PfotenApp-Setup-{info.version}.exe"
        self._fortschritt = QProgressDialog(f"Version {info.version} wird heruntergeladen …", "Abbrechen", 0, 100,
                                            self.fenster)
        self._fortschritt.setWindowTitle("Update")
        self._fortschritt.setWindowModality(Qt.WindowModal)
        self._fortschritt.setMinimumDuration(0)
        self._thread = QThread(self)
        self._lader = _Lader(info, ziel)
        self._lader.moveToThread(self._thread)
        self._thread.started.connect(self._lader.los)
        self._lader.fortschritt.connect(self._fortschritt_zeigen)
        self._lader.fertig.connect(self._geladen)
        self._fortschritt.canceled.connect(lambda: setattr(self._lader, "abbruch", True))
        self._thread.start()

    def _fortschritt_zeigen(self, geladen, gesamt):
        if gesamt:
            self._fortschritt.setValue(int(geladen * 100 / gesamt))
            self._fortschritt.setLabelText(f"Update wird heruntergeladen … {geladen / 1048576:.0f} von "
                                           f"{gesamt / 1048576:.0f} MB")

    def _geladen(self, pfad, fehler):
        self._thread_ende()
        self._fortschritt.close()
        if fehler:
            if fehler != "abgebrochen":
                QMessageBox.warning(self.fenster, "Update", f"Download fehlgeschlagen:\n{fehler}")
            return
        QMessageBox.information(self.fenster, "Update", "Das Update ist bereit. Die App schließt sich jetzt, "
                                "installiert die neue Version und startet danach von selbst neu.")
        # schließen (fragt bei ungespeicherten Änderungen nach)
        if not self.fenster.close():
            QMessageBox.information(self.fenster, "Update", "Das Update wurde verschoben, weil die App offen bleibt.")
            return
        subprocess.Popen([pfad, "/SILENT", "/SUPPRESSMSGBOXES", "/NORESTART", "/CLOSEAPPLICATIONS"],
                         close_fds=True, creationflags=getattr(subprocess, "DETACHED_PROCESS", 0))
        QApplication.quit()
