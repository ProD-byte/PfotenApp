"""Gemeinsame Hilfen: Pfade, Rückgängig-Verlauf, Icon, Druck, Word/Excel per COM."""
from __future__ import annotations

import copy
import os
import sys
from pathlib import Path

from PySide6.QtCore import QMarginsF, QPointF, QRectF, Qt
from PySide6.QtGui import (QBrush, QColor, QIcon, QPageLayout, QPageSize,
                           QPainter, QPixmap, QTextDocument)
from PySide6.QtPrintSupport import QPrintDialog, QPrinter, QPrintPreviewDialog

APP_NAME = "Pfoten App"
ORG_NAME = "PfotenApp"

if getattr(sys, "frozen", False):
    BASIS = Path(sys.executable).resolve().parent
    # Installierte App: Daten in „Dokumente\Pfoten App“, damit sie Updates und
    # Deinstallation überstehen und der Programmordner schreibgeschützt sein darf.
    # Liegt neben der exe eine Datei „portable.txt“, bleiben die Daten im Programmordner.
    if (BASIS / "portable.txt").exists():
        DATEN = BASIS / "daten"
    else:
        try:
            from ctypes import create_unicode_buffer, windll
            puffer = create_unicode_buffer(260)
            windll.shell32.SHGetFolderPathW(None, 5, None, 0, puffer)   # 5 = Eigene Dokumente
            DATEN = Path(puffer.value) / "Pfoten App"
        except Exception:
            DATEN = Path.home() / "Documents" / "Pfoten App"
    import tempfile
    TEMP = Path(tempfile.gettempdir()) / "PfotenApp"
else:
    BASIS = Path(__file__).resolve().parent.parent
    DATEN = BASIS / "daten"
    TEMP = BASIS / "_temp"
for _p in (DATEN, TEMP):
    _p.mkdir(parents=True, exist_ok=True)

FARBE = "#B8642A"        # warmes Braun-Orange
FARBE_HELL = "#F6E7D8"
HINTERGRUND = "#FBF7F2"

ARIAL = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts" / "arial.ttf"


# --------------------------------------------------------------------------- #
# Rückgängig / Wiederherstellen über Zustands-Schnappschüsse
# --------------------------------------------------------------------------- #
class Verlauf:
    """Einfacher Rückgängig-Verlauf: speichert vollständige Zustände."""

    def __init__(self, limit: int = 60):
        self.limit = limit
        self._undo: list = []
        self._redo: list = []
        self.letzter_schluessel = None

    def merken(self, zustand, schluessel=None):
        """Zustand VOR einer Änderung merken. Gleicher Schlüssel direkt
        hintereinander (z. B. Tippen im selben Feld) wird zusammengefasst."""
        if schluessel is not None and schluessel == self.letzter_schluessel and self._undo:
            self._redo.clear()
            return
        self._undo.append(copy.deepcopy(zustand))
        if len(self._undo) > self.limit:
            self._undo.pop(0)
        self._redo.clear()
        self.letzter_schluessel = schluessel

    def trennen(self):
        self.letzter_schluessel = None

    def rueckgaengig(self, aktuell):
        if not self._undo:
            return None
        self._redo.append(copy.deepcopy(aktuell))
        self.letzter_schluessel = None
        return self._undo.pop()

    def wiederholen(self, aktuell):
        if not self._redo:
            return None
        self._undo.append(copy.deepcopy(aktuell))
        self.letzter_schluessel = None
        return self._redo.pop()

    def leeren(self):
        self._undo.clear()
        self._redo.clear()
        self.letzter_schluessel = None

    @property
    def kann_rueckgaengig(self):
        return bool(self._undo)

    @property
    def kann_wiederholen(self):
        return bool(self._redo)


# --------------------------------------------------------------------------- #
# Pfoten-Icon (gezeichnet, damit keine Bilddatei nötig ist)
# --------------------------------------------------------------------------- #
def pfoten_pixmap(groesse: int = 256, farbe: str = FARBE) -> QPixmap:
    pm = QPixmap(groesse, groesse)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    p.setRenderHint(QPainter.Antialiasing)
    p.setPen(Qt.NoPen)
    p.setBrush(QBrush(QColor(farbe)))
    s = groesse / 100.0
    # Ballen
    p.drawEllipse(QRectF(27 * s, 48 * s, 46 * s, 40 * s))
    # Zehen
    for x, y, w, h in ((10, 30, 18, 24), (29, 12, 19, 26), (52, 12, 19, 26), (72, 30, 18, 24)):
        p.drawEllipse(QRectF(x * s, y * s, w * s, h * s))
    p.end()
    return pm


def pfoten_icon() -> QIcon:
    icon = QIcon()
    for g in (16, 24, 32, 48, 64, 128, 256):
        icon.addPixmap(pfoten_pixmap(g))
    return icon


# --------------------------------------------------------------------------- #
# Drucken
# --------------------------------------------------------------------------- #
def neuer_drucker(hochformat: bool = True) -> QPrinter:
    pr = QPrinter(QPrinter.HighResolution)
    pr.setPageSize(QPageSize(QPageSize.A4))
    pr.setPageOrientation(QPageLayout.Portrait if hochformat else QPageLayout.Landscape)
    pr.setPageMargins(QMarginsF(18, 18, 18, 18), QPageLayout.Millimeter)
    return pr


def drucke_dokument(parent, dokument: QTextDocument, vorschau: bool, titel="Druck"):
    """Druckt ein QTextDocument mit Druckvorschau oder Druckdialog."""
    from .docx_io import drucke_qdoc
    pr = neuer_drucker()
    pr.setDocName(titel)
    if vorschau:
        dlg = QPrintPreviewDialog(pr, parent)
        dlg.setWindowTitle(f"Druckvorschau – {titel}")
        dlg.paintRequested.connect(lambda g: drucke_qdoc(dokument, g))
        dlg.resize(1000, 800)
        dlg.exec()
    else:
        dlg = QPrintDialog(pr, parent)
        if dlg.exec() == QPrintDialog.Accepted:
            drucke_qdoc(dokument, pr)


def drucke_html(parent, html: str, vorschau: bool, titel="Druck"):
    doc = QTextDocument()
    doc.setHtml(html)
    drucke_dokument(parent, doc, vorschau, titel)


def html_als_pdf(html: str, ziel: str | Path):
    from .docx_io import pdf_schreiben
    doc = QTextDocument()
    doc.setHtml(html)
    pdf_schreiben(doc, ziel)


def esc(text) -> str:
    import html
    return html.escape("" if text is None else str(text)).replace("\n", "<br>")


# --------------------------------------------------------------------------- #
# Microsoft Office per COM (für originalgetreue Konvertierung)
# --------------------------------------------------------------------------- #
def _com_registriert(progid: str) -> bool:
    try:
        import winreg
        winreg.CloseKey(winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, progid + r"\CLSID"))
        return True
    except OSError:
        return False


def word_verfuegbar() -> bool:
    return _com_registriert("Word.Application")


def excel_verfuegbar() -> bool:
    return _com_registriert("Excel.Application")


def word_speichern_als(quelle, ziel, format_nr: int):
    """Öffnet eine Datei mit Word und speichert sie in format_nr.
    17 = PDF, 16 = DOCX. Läuft auch in Hintergrund-Threads."""
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    word = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        doc = word.Documents.Open(str(Path(quelle).resolve()), ConfirmConversions=False,
                                  ReadOnly=True, AddToRecentFiles=False, Visible=False)
        try:
            doc.SaveAs2(str(Path(ziel).resolve()), FileFormat=format_nr)
        finally:
            doc.Close(0)
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def excel_zu_pdf(quelle, ziel):
    import pythoncom
    import win32com.client
    pythoncom.CoInitialize()
    xl = None
    try:
        xl = win32com.client.DispatchEx("Excel.Application")
        xl.Visible = False
        xl.DisplayAlerts = False
        wb = xl.Workbooks.Open(str(Path(quelle).resolve()), ReadOnly=True)
        try:
            wb.ExportAsFixedFormat(0, str(Path(ziel).resolve()))
        finally:
            wb.Close(False)
    finally:
        if xl is not None:
            try:
                xl.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def im_explorer_zeigen(pfad):
    import subprocess
    subprocess.Popen(["explorer", "/select,", str(Path(pfad).resolve())])


BILD_FILTER = "Bilder (*.jpg *.jpeg *.png *.bmp *.gif *.webp *.tif *.tiff)"
BILD_ENDUNGEN = {".jpg", ".jpeg", ".png", ".bmp", ".gif", ".webp", ".tif", ".tiff"}
WORD_ENDUNGEN = {".docx", ".doc", ".odt", ".rtf", ".html", ".htm", ".txt"}
EXCEL_ENDUNGEN = {".xlsx", ".xlsm", ".csv"}
