"""Konvertieren: Word↔PDF, Excel→PDF, Bilder→PDF, PDF→Bilder – ohne Office."""
from __future__ import annotations

import traceback
from pathlib import Path

import pymupdf as fitz
from PySide6.QtCore import QObject, Qt, QThread, Signal
from PySide6.QtWidgets import (QCheckBox, QFileDialog, QGroupBox, QHBoxLayout,
                               QLabel, QLineEdit, QListWidget, QListWidgetItem,
                               QMessageBox, QProgressBar, QPushButton,
                               QVBoxLayout, QWidget)

from .gemeinsam import (BILD_ENDUNGEN, BILD_FILTER, excel_verfuegbar,
                        excel_zu_pdf, im_explorer_zeigen, word_speichern_als,
                        word_verfuegbar)


# --------------------------------------------------------------------------- #
# Reine Konvertierfunktionen
# --------------------------------------------------------------------------- #
def pdf_zu_docx(quelle, ziel):
    from pdf2docx import Converter
    import logging
    logging.getLogger("pdf2docx").setLevel(logging.ERROR)
    cv = Converter(str(quelle))
    try:
        cv.convert(str(ziel), multi_processing=False)
    finally:
        cv.close()


def word_zu_pdf(quelle, ziel, office_nutzen=False):
    if office_nutzen and word_verfuegbar():
        word_speichern_als(quelle, ziel, 17)
        return "Microsoft Word"
    if Path(quelle).suffix.lower() != ".docx":
        raise ValueError("Ohne Microsoft Word können nur .docx-Dateien konvertiert werden.")
    from .docx_io import docx_zu_pdf
    docx_zu_pdf(quelle, ziel)
    return "Pfoten App"


def tabelle_zu_html(pfad) -> str:
    """Excel/CSV als HTML-Tabellen (eine Tabelle je Blatt)."""
    from .tabellen import lade_mappe
    import html
    teile = []
    for name, gitter in lade_mappe(pfad, werte=True).items():
        while gitter and not any(str(x).strip() for x in gitter[-1]):
            gitter.pop()
        if not gitter:
            continue
        breite = max(len(z) for z in gitter)
        teile.append(f"<h3>{html.escape(name)}</h3>")
        teile.append('<table border="1" cellspacing="0" cellpadding="3" style="border-collapse:collapse; font-size:9pt">')
        for i, z in enumerate(gitter):
            zellen = "".join(f"<td>{html.escape(str(v))}</td>" for v in list(z) + [""] * (breite - len(z)))
            teile.append(f"<tr style='{'font-weight:bold; background:#F6E7D8' if i == 0 else ''}'>{zellen}</tr>")
        teile.append("</table>")
    return "<html><body>" + "".join(teile) + "</body></html>"


def excel_zu_pdf_eigen(quelle, ziel, office_nutzen=False):
    if office_nutzen and excel_verfuegbar() and Path(quelle).suffix.lower() != ".csv":
        excel_zu_pdf(quelle, ziel)
        return "Microsoft Excel"
    from .gemeinsam import html_als_pdf
    html_als_pdf(tabelle_zu_html(quelle), ziel)
    return "Pfoten App"


def bilder_zu_pdf(pfade, ziel):
    from .pdf_bereich import bilder_in_pdf
    doc = fitz.open()
    bilder_in_pdf(doc, pfade)
    doc.save(str(ziel), garbage=3, deflate=True)
    doc.close()


def pdf_zu_bildern(quelle, zielordner, dpi=150):
    ergebnisse = []
    with fitz.open(str(quelle)) as doc:
        for i, page in enumerate(doc):
            z = Path(zielordner) / f"{Path(quelle).stem}_Seite{i + 1}.png"
            page.get_pixmap(dpi=dpi).save(str(z))
            ergebnisse.append(z)
    return ergebnisse


# --------------------------------------------------------------------------- #
# Hintergrund-Arbeiter
# --------------------------------------------------------------------------- #
class Arbeiter(QObject):
    fortschritt = Signal(int, int)
    meldung = Signal(str, str)        # text, ergebnis-pfad
    fertig = Signal()

    def __init__(self, auftraege):
        super().__init__()
        self.auftraege = auftraege    # Liste von (beschreibung, funktion, zielpfad)

    def los(self):
        n = len(self.auftraege)
        for i, (beschr, fn, ziel) in enumerate(self.auftraege):
            try:
                info = fn()
                extra = f" (mit {info})" if isinstance(info, str) else ""
                self.meldung.emit(f"✔ {beschr}{extra}", str(ziel))
            except Exception as ex:
                traceback.print_exc()
                self.meldung.emit(f"✘ {beschr}: {ex}", "")
            self.fortschritt.emit(i + 1, n)
        self.fertig.emit()


class KonverterBereich(QWidget):
    titel_geaendert = Signal()
    status = Signal(str)
    oeffne_datei = Signal(str)
    TITEL = "Konvertieren"

    def __init__(self, parent=None):
        super().__init__(parent)
        self._thread = None
        self.setAcceptDrops(True)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(20, 14, 20, 14)
        lay.setSpacing(9)

        kopf = QLabel("<h2>Dateien umwandeln</h2>Dateien hinzufügen (oder hierher ziehen) und dann die gewünschte "
                      "Umwandlung wählen. Alles läuft lokal auf diesem PC – ohne Microsoft Office und ohne Internet.")
        kopf.setWordWrap(True)
        lay.addWidget(kopf)

        zeile = QHBoxLayout()
        self.dateien = QListWidget()
        self.dateien.setSelectionMode(QListWidget.ExtendedSelection)
        zeile.addWidget(self.dateien, 1)
        knoepfe = QVBoxLayout()
        for text, slot in (("Dateien hinzufügen…", self._hinzufuegen), ("Auswahl entfernen", self._entfernen),
                           ("Liste leeren", self.dateien.clear)):
            b = QPushButton(text)
            b.clicked.connect(slot)
            knoepfe.addWidget(b)
        knoepfe.addStretch()
        zeile.addLayout(knoepfe)
        lay.addLayout(zeile, 1)

        ziel = QHBoxLayout()
        ziel.addWidget(QLabel("Zielordner:"))
        self.zielordner = QLineEdit()
        self.zielordner.setPlaceholderText("leer = gleicher Ordner wie die Ausgangsdatei")
        ziel.addWidget(self.zielordner, 1)
        b = QPushButton("Wählen…")
        b.clicked.connect(self._ziel_waehlen)
        ziel.addWidget(b)
        lay.addLayout(ziel)

        self.office = QCheckBox("Microsoft Office verwenden, falls installiert (Layout noch genauer, optional)")
        self.office.setEnabled(word_verfuegbar() or excel_verfuegbar())
        if not self.office.isEnabled():
            self.office.setText("Microsoft Office ist nicht installiert – die App konvertiert selbst.")
        lay.addWidget(self.office)

        gruppe = QGroupBox("Umwandeln")
        g = QHBoxLayout(gruppe)
        for text, art in (("Word → PDF", "word_pdf"), ("PDF → Word", "pdf_word"), ("Excel → PDF", "excel_pdf"),
                          ("Bilder → eine PDF", "bilder_pdf"), ("PDF → Bilder", "pdf_bilder")):
            b = QPushButton(text)
            b.setObjectName("wahl")
            b.clicked.connect(lambda _=False, a=art: self.starten(a))
            g.addWidget(b)
        lay.addWidget(gruppe)

        self.balken = QProgressBar()
        self.balken.setVisible(False)
        lay.addWidget(self.balken)
        lay.addWidget(QLabel("Ergebnisse (Doppelklick öffnet die Datei in der App, Rechtsklick zeigt sie im Ordner):"))
        self.log = QListWidget()
        self.log.itemDoubleClicked.connect(self._ergebnis_oeffnen)
        self.log.setContextMenuPolicy(Qt.CustomContextMenu)
        self.log.customContextMenuRequested.connect(self._im_ordner)
        lay.addWidget(self.log, 1)

    # ------------------------------------------------------------------ #
    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            self.datei_hinzu(u.toLocalFile())

    def datei_hinzu(self, pfad):
        if pfad and Path(pfad).is_file():
            vorhanden = {self.dateien.item(i).text() for i in range(self.dateien.count())}
            if pfad not in vorhanden:
                self.dateien.addItem(pfad)

    def _hinzufuegen(self):
        pfade, _ = QFileDialog.getOpenFileNames(
            self, "Dateien hinzufügen", "",
            "Alle unterstützten (*.docx *.doc *.pdf *.xlsx *.xlsm *.csv *.jpg *.jpeg *.png *.bmp *.gif *.webp *.tif *.tiff);;"
            "Word (*.docx *.doc);;PDF (*.pdf);;Excel (*.xlsx *.xlsm *.csv);;" + BILD_FILTER)
        for p in pfade:
            self.datei_hinzu(p)

    def _entfernen(self):
        for it in self.dateien.selectedItems():
            self.dateien.takeItem(self.dateien.row(it))

    def _ziel_waehlen(self):
        d = QFileDialog.getExistingDirectory(self, "Zielordner wählen")
        if d:
            self.zielordner.setText(d)

    def _ziel(self, quelle: Path, endung: str) -> Path:
        ordner = Path(self.zielordner.text()) if self.zielordner.text().strip() else quelle.parent
        ordner.mkdir(parents=True, exist_ok=True)
        z = ordner / (quelle.stem + endung)
        n = 2
        while z.exists():
            z = ordner / f"{quelle.stem} ({n}){endung}"
            n += 1
        return z

    def starten(self, art):
        if self._thread is not None:
            QMessageBox.information(self, "Konvertieren", "Es läuft gerade schon eine Umwandlung.")
            return
        alle = [Path(self.dateien.item(i).text()) for i in range(self.dateien.count())]
        office = self.office.isChecked() and self.office.isEnabled()
        auftraege = []
        if art == "word_pdf":
            for q in [p for p in alle if p.suffix.lower() in (".docx", ".doc")]:
                z = self._ziel(q, ".pdf")
                auftraege.append((f"{q.name} → {z.name}", lambda q=q, z=z: word_zu_pdf(q, z, office), z))
        elif art == "pdf_word":
            for q in [p for p in alle if p.suffix.lower() == ".pdf"]:
                z = self._ziel(q, ".docx")
                auftraege.append((f"{q.name} → {z.name}", lambda q=q, z=z: pdf_zu_docx(q, z), z))
        elif art == "excel_pdf":
            for q in [p for p in alle if p.suffix.lower() in (".xlsx", ".xlsm", ".csv")]:
                z = self._ziel(q, ".pdf")
                auftraege.append((f"{q.name} → {z.name}", lambda q=q, z=z: excel_zu_pdf_eigen(q, z, office), z))
        elif art == "bilder_pdf":
            bilder = [p for p in alle if p.suffix.lower() in BILD_ENDUNGEN]
            if bilder:
                z = self._ziel(bilder[0], "_Bilder.pdf")
                auftraege.append((f"{len(bilder)} Bild(er) → {z.name}", lambda b=bilder, z=z: bilder_zu_pdf(b, z), z))
        elif art == "pdf_bilder":
            for q in [p for p in alle if p.suffix.lower() == ".pdf"]:
                ordner = Path(self.zielordner.text()) if self.zielordner.text().strip() else q.parent
                auftraege.append((f"{q.name} → PNG-Bilder", lambda q=q, o=ordner: pdf_zu_bildern(q, o), ordner))
        if not auftraege:
            QMessageBox.information(self, "Konvertieren", "In der Liste sind keine passenden Dateien für diese "
                                    "Umwandlung.\nBitte zuerst Dateien hinzufügen.")
            return
        self.balken.setVisible(True)
        self.balken.setRange(0, len(auftraege))
        self.balken.setValue(0)
        self._thread = QThread(self)
        self._arbeiter = Arbeiter(auftraege)
        self._arbeiter.moveToThread(self._thread)
        self._thread.started.connect(self._arbeiter.los)
        self._arbeiter.fortschritt.connect(lambda i, n: self.balken.setValue(i))
        self._arbeiter.meldung.connect(self._meldung)
        self._arbeiter.fertig.connect(self._fertig)
        self._thread.start()
        self.status.emit("Umwandlung läuft …")

    def _meldung(self, text, pfad):
        it = QListWidgetItem(text)
        it.setData(Qt.UserRole, pfad)
        self.log.insertItem(0, it)

    def _fertig(self):
        self._thread.quit()
        self._thread.wait()
        self._thread = None
        self.status.emit("Umwandlung fertig.")

    def _ergebnis_oeffnen(self, it):
        p = it.data(Qt.UserRole)
        if p and Path(p).is_file():
            self.oeffne_datei.emit(p)
        elif p and Path(p).is_dir():
            import os
            os.startfile(p)

    def _im_ordner(self, pos):
        it = self.log.itemAt(pos)
        if it and it.data(Qt.UserRole):
            im_explorer_zeigen(it.data(Qt.UserRole))

    # Schnittstelle
    def ist_geaendert(self):
        return False

    def titel(self):
        return self.TITEL
