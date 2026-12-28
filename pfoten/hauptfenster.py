"""Hauptfenster der Pfoten App."""
from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import QSettings, Qt
from PySide6.QtGui import QAction, QKeySequence
from PySide6.QtWidgets import (QFileDialog, QHBoxLayout, QLabel, QMainWindow,
                               QMessageBox, QTabWidget, QToolBar, QWidget)

from . import design
from .editor import DokumentBereich
from .gemeinsam import (APP_NAME, BILD_ENDUNGEN, EXCEL_ENDUNGEN, ORG_NAME,
                        WORD_ENDUNGEN, pfoten_icon)
from .hunde import HundeBereich, VereinDialog
from .konverter import KonverterBereich
from .pdf_bereich import PdfBereich
from .tabellen import TabellenBereich
from .updates import Updater
from . import __version__

OEFFNEN_FILTER = ("Alle unterstützten Dateien (*.pfoten *.docx *.doc *.odt *.rtf *.html *.htm *.txt *.pdf *.xlsx *.xlsm *.csv);;"
                  "Hunde-Datei (*.pfoten);;Word (*.docx *.doc *.odt *.rtf);;PDF (*.pdf);;Excel (*.xlsx *.xlsm *.csv);;"
                  "Text/HTML (*.txt *.html *.htm)")


class Hauptfenster(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowIcon(pfoten_icon())
        self.setAcceptDrops(True)

        self.tabs = QTabWidget()
        self.tabs.setDocumentMode(True)
        self.hunde = HundeBereich()
        self.dokumente = DokumentBereich()
        self.pdf = PdfBereich()
        self.tabellen = TabellenBereich()
        self.konverter = KonverterBereich()
        self.bereiche = [self.hunde, self.dokumente, self.pdf, self.tabellen, self.konverter]
        for b in self.bereiche:
            self.tabs.addTab(b, b.TITEL)
            b.titel_geaendert.connect(self._titel)
            b.status.connect(lambda t: self.statusBar().showMessage(t, 8000))
        self.tabs.tabBar().hide()                 # gewechselt wird über die Seitenleiste
        self.navigation = design.Seitenleiste(
            list(zip((b.TITEL for b in self.bereiche), ("pfote", "stift", "pdf", "tabelle", "tauschen"))),
            [("Vereinsdaten", "einstellung", lambda: VereinDialog(self).exec()), ("Hilfe", "hilfe", self._hilfe)])
        self.navigation.gewaehlt.connect(self.tabs.setCurrentIndex)
        self.tabs.currentChanged.connect(self.navigation.setze)
        self.tabs.currentChanged.connect(lambda _: self._titel())
        mitte = QWidget()
        ml = QHBoxLayout(mitte)
        ml.setContentsMargins(0, 0, 0, 0)
        ml.setSpacing(0)
        ml.addWidget(self.navigation)
        ml.addWidget(self.tabs, 1)
        self.setCentralWidget(mitte)
        for b in self.bereiche[1:]:
            for leiste in b.findChildren(QToolBar):
                design.leiste_verschoenern(leiste)

        self.hunde.dokument_erstellen.connect(self._dokument_aus_vorlage)
        self.hunde.docx_bearbeiten.connect(self._docx_bearbeiten)
        self.hunde.datei_anzeigen.connect(self.oeffnen)
        self.konverter.oeffne_datei.connect(self.oeffnen)

        self._menue()
        self.statusBar().addPermanentWidget(QLabel("Alles wird lokal auf diesem PC gespeichert  "))
        s = QSettings(ORG_NAME, APP_NAME)
        if s.value("fenster/geometrie"):
            self.restoreGeometry(s.value("fenster/geometrie"))
        else:
            self.resize(1400, 900)
        self._titel()
        self.updater = Updater(self)
        self.updater.automatisch_beim_start()

    # ------------------------------------------------------------------ Menü
    def _menue(self):
        mb = self.menuBar()
        m = mb.addMenu("&Datei")

        def akt(menue, text, slot, kurz=None):
            a = QAction(text, self)
            a.triggered.connect(slot)
            if kurz:
                a.setShortcut(kurz)
            menue.addAction(a)
            return a

        akt(m, "Neu", self._neu, QKeySequence.New)
        akt(m, "Öffnen …", self._oeffnen_dialog, QKeySequence.Open)
        m.addSeparator()
        akt(m, "Speichern", lambda: self._aktuell("speichern"), QKeySequence.Save)
        akt(m, "Speichern unter …", lambda: self._aktuell("speichern_unter"), QKeySequence("Ctrl+Shift+S"))
        m.addSeparator()
        akt(m, "Druckvorschau …", lambda: self._drucken(True), QKeySequence("Ctrl+Shift+P"))
        akt(m, "Drucken …", lambda: self._drucken(False), QKeySequence.Print)
        m.addSeparator()
        akt(m, "Beenden", self.close, QKeySequence("Alt+F4"))

        b = mb.addMenu("&Bearbeiten")
        self.a_undo = akt(b, "Rückgängig", lambda: self._aktuell("rueckgaengig"), QKeySequence.Undo)
        self.a_redo = akt(b, "Wiederherstellen", lambda: self._aktuell("wiederholen"), QKeySequence("Ctrl+Y"))
        # Strg+Umschalt+Z zusätzlich
        self.a_redo.setShortcuts([QKeySequence("Ctrl+Y"), QKeySequence("Ctrl+Shift+Z")])

        e = mb.addMenu("&Einstellungen")
        akt(e, "Vereinsdaten …", lambda: VereinDialog(self).exec())

        h = mb.addMenu("&Hilfe")
        akt(h, "Kurzanleitung", self._hilfe, QKeySequence.HelpContents)
        h.addSeparator()
        akt(h, "Nach Updates suchen …", lambda: self.updater.pruefen(still=False))
        self.a_auto_update = QAction("Beim Start automatisch nach Updates suchen", self)
        self.a_auto_update.setCheckable(True)
        self.a_auto_update.setChecked(QSettings(ORG_NAME, APP_NAME).value("updates/automatisch", True, type=bool))
        self.a_auto_update.toggled.connect(lambda an: QSettings(ORG_NAME, APP_NAME).setValue("updates/automatisch", an))
        h.addAction(self.a_auto_update)
        h.addSeparator()
        akt(h, "Über die Pfoten App", self._ueber)

    def _aktuell(self, methode):
        b = self.tabs.currentWidget()
        fn = getattr(b, methode, None)
        if fn:
            fn()

    def _drucken(self, vorschau):
        b = self.tabs.currentWidget()
        if b is self.hunde:
            from .gemeinsam import drucke_html
            drucke_html(self, self.hunde._listen_html(), vorschau, "Hundeliste")
        elif hasattr(b, "drucken"):
            b.drucken(vorschau)

    def _neu(self):
        b = self.tabs.currentWidget()
        if b is self.konverter:
            self.tabs.setCurrentWidget(self.dokumente)
            b = self.dokumente
        if b is self.hunde:
            self.hunde.hund_neu()
        else:
            b.neu()

    # ------------------------------------------------------------------ Öffnen
    def _oeffnen_dialog(self):
        pfad, _ = QFileDialog.getOpenFileName(self, "Datei öffnen", "", OEFFNEN_FILTER)
        if pfad:
            self.oeffnen(pfad)

    def oeffnen(self, pfad):
        e = Path(pfad).suffix.lower()
        if e == ".pfoten":
            ziel = self.hunde
        elif e == ".pdf":
            ziel = self.pdf
        elif e in EXCEL_ENDUNGEN:
            ziel = self.tabellen
        elif e in WORD_ENDUNGEN:
            ziel = self.dokumente
        elif e in BILD_ENDUNGEN:
            self.tabs.setCurrentWidget(self.dokumente)
            from PySide6.QtGui import QImage
            img = QImage(pfad)
            if not img.isNull():
                self.dokumente.feld.bild_einfuegen(img, self.dokumente.seite.textbreite_px)
            return
        else:
            QMessageBox.information(self, "Öffnen", f"Dieses Dateiformat wird nicht unterstützt:\n{pfad}")
            return
        self.tabs.setCurrentWidget(ziel)
        ziel.oeffnen(pfad)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        for u in e.mimeData().urls():
            if u.toLocalFile():
                self.oeffnen(u.toLocalFile())

    def _dokument_aus_vorlage(self, html, titel, bilder):
        self.tabs.setCurrentWidget(self.dokumente)
        if self.dokumente.neu(frage=True, html=html, titel=titel, bilder=bilder):
            self.statusBar().showMessage(f"„{titel}“ erstellt – jetzt anpassen, speichern (Word/PDF) oder drucken.", 10000)

    def _docx_bearbeiten(self, pfad, titel):
        self.tabs.setCurrentWidget(self.dokumente)
        if self.dokumente.oeffnen_als_neu(pfad, titel):
            self.statusBar().showMessage(f"„{titel}“ ausgefüllt – jetzt anpassen, speichern oder drucken.", 10000)

    # ------------------------------------------------------------------ Sonstiges
    def _titel(self):
        for i, b in enumerate(self.bereiche):
            stern = " *" if b.ist_geaendert() else ""
            self.navigation.beschrifte(i, f"{b.TITEL}{stern}")
        b = self.tabs.currentWidget()
        self.setWindowTitle(f"{b.titel()} – {APP_NAME}")

    def closeEvent(self, e):
        for b in self.bereiche:
            if b.ist_geaendert():
                self.tabs.setCurrentWidget(b)
                if not b.darf_verwerfen():
                    e.ignore()
                    return
        QSettings(ORG_NAME, APP_NAME).setValue("fenster/geometrie", self.saveGeometry())
        e.accept()

    def _hilfe(self):
        QMessageBox.information(self, "Kurzanleitung", """
<h3>🐾 Pfoten App – Kurzanleitung</h3>
<p><b>Hunde:</b> Hunde anlegen, Fotos importieren (auch per Drag &amp; Drop), Daten eintragen.
Oben zeigt der Ablauf, wo die Vermittlung steht – mit „Nächster Schritt“ geht es weiter. Jeder Schritt
wird im Verlauf festgehalten. Steckbrief, Schutzvertrag, Selbstauskunft und Transportliste werden
automatisch mit den Daten gefüllt und im Bereich <i>Dokumente</i> geöffnet. Der <b>Abgabevertrag</b> des
Vereins ist fest eingebaut und wird als PDF oder Word gespeichert.</p>
<p><b>Dokumente:</b> Word-Dateien (.docx) öffnen, bearbeiten, Bilder einfügen, als Word oder PDF speichern.</p>
<p><b>PDF:</b> PDFs öffnen, Text ändern oder hinzufügen, Bilder/Unterschriften einsetzen, markieren,
schwärzen, Seiten drehen/löschen/sortieren, PDFs zusammenfügen.</p>
<p><b>Tabellen:</b> Excel-Dateien öffnen, bearbeiten und speichern.</p>
<p><b>Konvertieren:</b> Word→PDF, PDF→Word, Excel→PDF, Bilder→PDF, PDF→Bilder.</p>
<p><b>Tastenkürzel:</b> Strg+Z Rückgängig · Strg+Y Wiederherstellen · Strg+S Speichern ·
Strg+O Öffnen · Strg+P Drucken · Strg+Umschalt+P Druckvorschau</p>
<p>Dateien können auch einfach auf das Fenster gezogen werden.</p>""")

    def _ueber(self):
        QMessageBox.about(self, "Über", f"<h3>🐾 {APP_NAME}</h3><p>Version {__version__}</p>"
                          "<p>Verwaltung und Vermittlung von Tierschutzhunden aus Rumänien – "
                          "mit Word-, PDF- und Excel-Bearbeitung.</p>"
                          "<p>Funktioniert komplett ohne Microsoft Office und ohne Internet.</p>")
