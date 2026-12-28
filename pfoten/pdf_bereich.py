"""PDF-Bereich: Anzeigen, Bearbeiten (Text, Bilder, Markieren, Schwärzen),
Seiten verwalten, Drucken – mit PyMuPDF, ohne Adobe/Office."""
from __future__ import annotations

from pathlib import Path

import pymupdf as fitz
from PySide6.QtCore import QPoint, QRect, QSize, Qt, Signal
from PySide6.QtGui import (QAction, QActionGroup, QColor, QImage,
                           QPainter, QPixmap)
from PySide6.QtPrintSupport import QPrintDialog, QPrinter, QPrintPreviewDialog
from PySide6.QtWidgets import (QColorDialog, QComboBox, QDialog,
                               QDialogButtonBox, QDoubleSpinBox, QFileDialog,
                               QFormLayout, QHBoxLayout, QLabel, QListWidget,
                               QListWidgetItem, QMessageBox, QPlainTextEdit,
                               QPushButton, QRubberBand, QScrollArea,
                               QSplitter, QToolBar, QVBoxLayout, QWidget)

from .design import ruhiges_icon
from .gemeinsam import ARIAL, BILD_FILTER, Verlauf, neuer_drucker

WERKZEUGE = [
    ("auswahl", "✋ Ansehen"),
    ("text", "T+ Text hinzufügen"),
    ("bearbeiten", "✎ Text ändern"),
    ("bild", "🖼 Bild/Unterschrift"),
    ("markieren", "▮ Markieren"),
    ("weissen", "▭ Weißen"),
    ("schwaerzen", "■ Schwärzen"),
]


def _rgb(c: QColor):
    return (c.redF(), c.greenF(), c.blueF())


class TextDialog(QDialog):
    def __init__(self, titel, text="", groesse=11.0, farbe=QColor("black"), parent=None):
        super().__init__(parent)
        self.setWindowTitle(titel)
        self.farbe = farbe
        lay = QFormLayout(self)
        self.text = QPlainTextEdit(text)
        self.text.setMinimumSize(420, 160)
        lay.addRow("Text", self.text)
        self.groesse = QDoubleSpinBox()
        self.groesse.setRange(4, 120)
        self.groesse.setValue(groesse)
        self.groesse.setSuffix(" pt")
        lay.addRow("Schriftgröße", self.groesse)
        self.fb = QPushButton()
        self._farbe_zeigen()
        self.fb.clicked.connect(self._farbe_waehlen)
        lay.addRow("Farbe", self.fb)
        self.ausr = QComboBox()
        self.ausr.addItems(["Links", "Mitte", "Rechts"])
        lay.addRow("Ausrichtung", self.ausr)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addRow(bb)

    def _farbe_zeigen(self):
        self.fb.setText(self.farbe.name())
        self.fb.setStyleSheet(f"background:{self.farbe.name()}; color:{'white' if self.farbe.lightness() < 128 else 'black'}")

    def _farbe_waehlen(self):
        c = QColorDialog.getColor(self.farbe, self)
        if c.isValid():
            self.farbe = c
            self._farbe_zeigen()


class Seitenansicht(QLabel):
    """Zeigt eine gerenderte Seite und liefert gezogene Rechtecke/Klicks."""
    rechteck = Signal(QRect)

    def __init__(self):
        super().__init__()
        self.setAlignment(Qt.AlignLeft | Qt.AlignTop)
        self.band = QRubberBand(QRubberBand.Rectangle, self)
        self.start = None
        self.aktiv = False

    def mousePressEvent(self, e):
        if self.aktiv and e.button() == Qt.LeftButton:
            self.start = e.position().toPoint()
            self.band.setGeometry(QRect(self.start, QSize()))
            self.band.show()

    def mouseMoveEvent(self, e):
        if self.start is not None:
            self.band.setGeometry(QRect(self.start, e.position().toPoint()).normalized())

    def mouseReleaseEvent(self, e):
        if self.start is not None:
            r = QRect(self.start, e.position().toPoint()).normalized()
            self.band.hide()
            self.start = None
            self.rechteck.emit(r)


class PdfBereich(QWidget):
    titel_geaendert = Signal()
    status = Signal(str)
    TITEL = "PDF"

    def __init__(self, parent=None):
        super().__init__(parent)
        self.doc: fitz.Document | None = None
        self.pfad: Path | None = None
        self.seite = 0
        self.zoom = 1.25
        self.geaendert = False
        self.verlauf = Verlauf(limit=30)
        self.werkzeug = "auswahl"
        self._baue_ui()
        self._aktualisieren()

    # ------------------------------------------------------------------ UI
    def _baue_ui(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        tb = QToolBar()
        lay.addWidget(tb)
        tb2 = QToolBar()
        lay.addWidget(tb2)

        def akt(bar, text, slot, tipp=None):
            a = QAction(text, self)
            a.triggered.connect(slot)
            a.setToolTip(tipp or text)
            bar.addAction(a)
            return a

        akt(tb, "Öffnen", self.oeffnen_dialog)
        akt(tb, "Speichern", self.speichern)
        akt(tb, "Speichern unter", self.speichern_unter)
        tb.addSeparator()
        self.a_undo = akt(tb, "↶ Rückgängig", self.rueckgaengig, "Rückgängig (Strg+Z)")
        self.a_redo = akt(tb, "↷ Wiederholen", self.wiederholen, "Wiederherstellen (Strg+Y)")
        tb.addSeparator()
        akt(tb, "◀", lambda: self.gehe_zu(self.seite - 1), "Vorherige Seite")
        self.seitenlabel = QLabel(" – ")
        tb.addWidget(self.seitenlabel)
        akt(tb, "▶", lambda: self.gehe_zu(self.seite + 1), "Nächste Seite")
        self.zoombox = QComboBox()
        self.zoombox.addItems(["50 %", "75 %", "100 %", "125 %", "150 %", "200 %", "300 %"])
        self.zoombox.setCurrentText("125 %")
        self.zoombox.currentTextChanged.connect(self._zoom)
        tb.addWidget(self.zoombox)
        tb.addSeparator()
        akt(tb, "🔍 Druckvorschau", lambda: self.drucken(True))
        akt(tb, "🖨 Drucken", lambda: self.drucken(False))
        akt(tb, "→ Word", self.als_word, "Als Word-Datei (.docx) exportieren")

        tb2.addWidget(QLabel(" Werkzeug: "))
        gruppe = QActionGroup(self)
        for schl, text in WERKZEUGE:
            a = QAction(text, self)
            a.setCheckable(True)
            a.setChecked(schl == "auswahl")
            a.triggered.connect(lambda _=False, s=schl: self._werkzeug(s))
            gruppe.addAction(a)
            tb2.addAction(a)
        tb2.addSeparator()
        akt(tb2, "⟳ Drehen", lambda: self._seite_drehen(90), "Seite im Uhrzeigersinn drehen")
        akt(tb2, "🗑 Seite löschen", self._seite_loeschen)
        akt(tb2, "▲", lambda: self._seite_verschieben(-1), "Seite nach vorne")
        akt(tb2, "▼", lambda: self._seite_verschieben(1), "Seite nach hinten")
        akt(tb2, "+ Leere Seite", self._leere_seite)
        akt(tb2, "+ PDF anhängen", self._pdf_anhaengen)
        akt(tb2, "+ Bilder als Seiten", self._bilder_als_seiten)

        split = QSplitter()
        self.liste = QListWidget()
        self.liste.setViewMode(QListWidget.IconMode)
        self.liste.setFlow(QListWidget.TopToBottom)
        self.liste.setWrapping(False)
        self.liste.setIconSize(QSize(110, 150))
        self.liste.setFixedWidth(160)
        self.liste.setSpacing(6)
        self.liste.currentRowChanged.connect(lambda r: self.gehe_zu(r) if r >= 0 and r != self.seite else None)
        split.addWidget(self.liste)

        self.ansicht = Seitenansicht()
        self.ansicht.rechteck.connect(self._rechteck_gezogen)
        self.scroll = QScrollArea()
        self.scroll.setAlignment(Qt.AlignHCenter)
        self.scroll.setWidget(self.ansicht)
        self.scroll.setObjectName("seitenhintergrund")
        split.addWidget(self.scroll)
        split.setStretchFactor(1, 1)
        split.setSizes([160, 1000])
        lay.addWidget(split, 1)

        self.hinweis = QLabel()
        self.hinweis.setObjectName("hinweis")
        lay.addWidget(self.hinweis)
        self._werkzeug("auswahl")

    def _werkzeug(self, s):
        self.werkzeug = s
        self.ansicht.aktiv = s != "auswahl"
        self.ansicht.setCursor(Qt.ArrowCursor if s == "auswahl" else Qt.CrossCursor)
        texte = {
            "auswahl": "Ansehen. Wählen Sie oben ein Werkzeug, um die PDF zu bearbeiten.",
            "text": "Klicken oder einen Rahmen ziehen, wo neuer Text stehen soll.",
            "bearbeiten": "Rahmen um vorhandenen Text ziehen – der Text wird ersetzt (z. B. Name, Datum, Adresse).",
            "bild": "Rahmen ziehen, in den das Bild (z. B. Foto oder eingescannte Unterschrift) gesetzt wird.",
            "markieren": "Rahmen über Text ziehen, um ihn gelb zu markieren.",
            "weissen": "Rahmen ziehen – der Bereich wird dauerhaft weiß überdeckt und entfernt.",
            "schwaerzen": "Rahmen ziehen – der Bereich wird dauerhaft geschwärzt (Datenschutz).",
        }
        self.hinweis.setText("  " + texte[s])

    # ------------------------------------------------------------ Anzeige
    def _zoom(self, text):
        self.zoom = int(text.split()[0]) / 100
        self._seite_rendern()

    def _pixmap(self, nr, zoom) -> QPixmap:
        page = self.doc[nr]
        pix = page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
        img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888).copy()
        return QPixmap.fromImage(img)

    def _aktualisieren(self, seite=None):
        """Seitenliste und aktuelle Seite neu aufbauen."""
        self.liste.blockSignals(True)
        self.liste.clear()
        if self.doc is not None:
            for i in range(len(self.doc)):
                it = QListWidgetItem(ruhiges_icon(self._pixmap(i, 0.22)), f"Seite {i + 1}")
                self.liste.addItem(it)
        self.liste.blockSignals(False)
        if seite is not None:
            self.seite = seite
        n = len(self.doc) if self.doc is not None else 0
        self.seite = max(0, min(self.seite, n - 1)) if n else 0
        if n:
            self.liste.setCurrentRow(self.seite)
        self._seite_rendern()
        self.a_undo.setEnabled(self.verlauf.kann_rueckgaengig)
        self.a_redo.setEnabled(self.verlauf.kann_wiederholen)
        self.titel_geaendert.emit()

    def _seite_rendern(self):
        if self.doc is None or len(self.doc) == 0:
            self.ansicht.setPixmap(QPixmap())
            self.ansicht.setText("\n\n   Keine PDF geöffnet.\n   „Öffnen“ wählen oder eine PDF-Datei auf das Fenster ziehen.")
            self.ansicht.adjustSize()
            self.seitenlabel.setText("  –  ")
            return
        pm = self._pixmap(self.seite, self.zoom)
        self.ansicht.setPixmap(pm)
        self.ansicht.resize(pm.size())
        self.seitenlabel.setText(f"  Seite {self.seite + 1} / {len(self.doc)}  ")

    def gehe_zu(self, nr):
        if self.doc is None or not (0 <= nr < len(self.doc)):
            return
        self.seite = nr
        self.liste.blockSignals(True)
        self.liste.setCurrentRow(nr)
        self.liste.blockSignals(False)
        self._seite_rendern()

    def _miniatur_neu(self, nr):
        if 0 <= nr < self.liste.count():
            self.liste.item(nr).setIcon(ruhiges_icon(self._pixmap(nr, 0.22)))

    # ------------------------------------------------------------ Verlauf
    def _vorher(self):
        """Vor jeder Änderung aufrufen."""
        self.verlauf.merken((self.doc.tobytes(), self.seite))
        self.geaendert = True

    def _laden_aus_bytes(self, daten):
        self.doc = fitz.open("pdf", daten)

    def rueckgaengig(self):
        if self.doc is None:
            return
        z = self.verlauf.rueckgaengig((self.doc.tobytes(), self.seite))
        if z:
            self._laden_aus_bytes(z[0])
            self.geaendert = True
            self._aktualisieren(z[1])

    def wiederholen(self):
        if self.doc is None:
            return
        z = self.verlauf.wiederholen((self.doc.tobytes(), self.seite))
        if z:
            self._laden_aus_bytes(z[0])
            self.geaendert = True
            self._aktualisieren(z[1])

    # ------------------------------------------------------------ Bearbeiten
    def _pdf_rechteck(self, r: QRect) -> fitz.Rect:
        page = self.doc[self.seite]
        z = self.zoom
        rr = fitz.Rect(r.left() / z, r.top() / z, (r.right() + 1) / z, (r.bottom() + 1) / z)
        return rr * page.derotation_matrix

    def _rechteck_gezogen(self, r: QRect):
        if self.doc is None or len(self.doc) == 0:
            return
        page = self.doc[self.seite]
        klick = r.width() < 6 and r.height() < 6
        rect = self._pdf_rechteck(r)
        w = self.werkzeug
        try:
            if w == "text":
                self._text_neu(page, rect, klick)
            elif klick:
                return
            elif w == "bearbeiten":
                self._text_aendern(page, rect)
            elif w == "bild":
                self._bild(page, rect)
            elif w == "markieren":
                self._vorher()
                quads = [fitz.Rect(wd[:4]) for wd in page.get_text("words") if fitz.Rect(wd[:4]).intersects(rect)]
                if quads:
                    page.add_highlight_annot(quads)
                else:
                    a = page.add_rect_annot(rect)
                    a.set_colors(stroke=(1, 0.85, 0), fill=(1, 0.95, 0.4))
                    a.set_opacity(0.4)
                    a.update()
            elif w in ("weissen", "schwaerzen"):
                self._vorher()
                farbe = (1, 1, 1) if w == "weissen" else (0, 0, 0)
                page.add_redact_annot(rect, fill=farbe)
                page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_PIXELS)
            else:
                return
        except Exception as ex:
            QMessageBox.critical(self, "PDF bearbeiten", f"Die Änderung konnte nicht ausgeführt werden:\n{ex}")
            return
        self._nach_aenderung()

    def _nach_aenderung(self):
        self._seite_rendern()
        self._miniatur_neu(self.seite)
        self.a_undo.setEnabled(self.verlauf.kann_rueckgaengig)
        self.a_redo.setEnabled(self.verlauf.kann_wiederholen)
        self.titel_geaendert.emit()

    def _textbox(self, page, rect, text, groesse, farbe: QColor, ausr: int):
        """Text in ein Rechteck setzen; passt er nicht, wird er automatisch kleiner."""
        import html
        inhalt = html.escape(text).replace("\n", "<br>")
        css = (f"* {{font-family: sans-serif; font-size: {groesse}pt; color: {farbe.name()}; "
               f"text-align: {['left', 'center', 'right'][ausr]}; margin: 0; line-height: 1.15;}}")
        page.insert_htmlbox(rect, inhalt, css=css, scale_low=0, rotate=page.rotation)

    def _text_neu(self, page, rect, klick):
        dlg = TextDialog("Text hinzufügen", parent=self)
        if not dlg.exec() or not dlg.text.toPlainText().strip():
            return
        text = dlg.text.toPlainText()
        g = dlg.groesse.value()
        if klick:
            pr = page.rect * page.derotation_matrix
            zeilen = text.count("\n") + 1
            breite = max(len(z) for z in text.split("\n")) * g * 0.6 + 10
            rect = fitz.Rect(rect.x0, rect.y0 - g, min(pr.x1 - 5, rect.x0 + max(breite, 60)),
                             rect.y0 - g + zeilen * g * 1.35 + 6)
            if page.rotation:
                rect = fitz.Rect(rect)
        self._vorher()
        self._textbox(page, rect, text, g, dlg.farbe, dlg.ausr.currentIndex())

    def _text_aendern(self, page, rect):
        alt = page.get_text("text", clip=rect).strip()
        groesse, farbe = 11.0, QColor("black")
        for b in page.get_text("dict", clip=rect).get("blocks", []):
            for zeile in b.get("lines", []):
                for sp in zeile.get("spans", []):
                    if sp.get("text", "").strip():
                        groesse = round(sp["size"], 1)
                        c = sp.get("color", 0)
                        farbe = QColor((c >> 16) & 255, (c >> 8) & 255, c & 255)
                        break
        dlg = TextDialog("Text ändern", alt, groesse, farbe, self)
        if not dlg.exec():
            return
        self._vorher()
        page.add_redact_annot(rect, fill=(1, 1, 1))
        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)
        neu = dlg.text.toPlainText()
        if neu.strip():
            self._textbox(page, rect, neu, dlg.groesse.value(), dlg.farbe, dlg.ausr.currentIndex())

    def _bild(self, page, rect):
        pfad, _ = QFileDialog.getOpenFileName(self, "Bild einfügen", "", BILD_FILTER)
        if not pfad:
            return
        self._vorher()
        page.insert_image(rect, filename=pfad, keep_proportion=True, rotate=page.rotation)

    # ------------------------------------------------------------ Seiten
    def _hat_doc(self):
        if self.doc is None:
            QMessageBox.information(self, "PDF", "Bitte zuerst eine PDF öffnen.")
            return False
        return True

    def _seite_drehen(self, grad):
        if not self._hat_doc() or not len(self.doc):
            return
        self._vorher()
        p = self.doc[self.seite]
        p.set_rotation((p.rotation + grad) % 360)
        self._nach_aenderung()

    def _seite_loeschen(self):
        if not self._hat_doc() or not len(self.doc):
            return
        if len(self.doc) == 1:
            QMessageBox.information(self, "PDF", "Die letzte Seite kann nicht gelöscht werden.")
            return
        self._vorher()
        self.doc.delete_page(self.seite)
        self._aktualisieren()

    def _seite_verschieben(self, richtung):
        if not self._hat_doc():
            return
        ziel = self.seite + richtung
        if not (0 <= ziel < len(self.doc)):
            return
        self._vorher()
        self.doc.move_page(self.seite, ziel if richtung < 0 else ziel + 1)
        self._aktualisieren(ziel)

    def _leere_seite(self):
        if self.doc is None:
            self.doc = fitz.open()
            self.pfad = None
            self.verlauf.leeren()
        else:
            self._vorher()
        breite, hoehe = fitz.paper_size("a4")
        if len(self.doc):
            r = self.doc[self.seite].rect
            breite, hoehe = r.width, r.height
        self.doc.new_page(self.seite + 1 if len(self.doc) else 0, width=breite, height=hoehe)
        self.geaendert = True
        self._aktualisieren(self.seite + 1 if len(self.doc) > 1 else 0)

    def _pdf_anhaengen(self):
        pfade, _ = QFileDialog.getOpenFileNames(self, "PDF anhängen", "", "PDF (*.pdf)")
        if not pfade:
            return
        if self.doc is None:
            self.doc = fitz.open()
            self.verlauf.leeren()
        else:
            self._vorher()
        for p in pfade:
            with fitz.open(p) as anderes:
                self.doc.insert_pdf(anderes)
        self.geaendert = True
        self._aktualisieren()

    def _bilder_als_seiten(self):
        pfade, _ = QFileDialog.getOpenFileNames(self, "Bilder als Seiten importieren", "", BILD_FILTER)
        if not pfade:
            return
        if self.doc is None:
            self.doc = fitz.open()
            self.verlauf.leeren()
        else:
            self._vorher()
        bilder_in_pdf(self.doc, pfade)
        self.geaendert = True
        self._aktualisieren(len(self.doc) - 1)

    # ------------------------------------------------------------ Datei
    def ist_geaendert(self):
        return self.doc is not None and self.geaendert

    def titel(self):
        name = self.pfad.name if self.pfad else ("Neue PDF" if self.doc is not None else "keine Datei")
        return f"{self.TITEL} – {name}{' *' if self.ist_geaendert() else ''}"

    def darf_verwerfen(self):
        if not self.ist_geaendert():
            return True
        r = QMessageBox.question(self, "Ungespeicherte Änderungen", "Die PDF wurde geändert. Jetzt speichern?",
                                 QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
        if r == QMessageBox.Save:
            return self.speichern()
        return r == QMessageBox.Discard

    def neu(self):
        if not self.darf_verwerfen():
            return
        self.doc = None
        self.pfad = None
        self.geaendert = False
        self.verlauf.leeren()
        self._leere_seite()

    def oeffnen_dialog(self):
        if not self.darf_verwerfen():
            return
        pfad, _ = QFileDialog.getOpenFileName(self, "PDF öffnen", "", "PDF (*.pdf)")
        if pfad:
            self.oeffnen(pfad, frage=False)

    def oeffnen(self, pfad, frage=True):
        if frage and not self.darf_verwerfen():
            return False
        try:
            daten = Path(pfad).read_bytes()      # Datei nicht sperren -> Überschreiben möglich
            doc = fitz.open("pdf", daten)
            if doc.needs_pass:
                QMessageBox.warning(self, "PDF", "Diese PDF ist mit einem Passwort geschützt und kann nicht "
                                    "bearbeitet werden.")
                return False
        except Exception as ex:
            QMessageBox.critical(self, "PDF", f"PDF konnte nicht geöffnet werden:\n{ex}")
            return False
        self.doc = doc
        self.pfad = Path(pfad)
        self.geaendert = False
        self.verlauf.leeren()
        self._aktualisieren(0)
        self.status.emit(f"Geöffnet: {pfad}")
        return True

    def speichern(self):
        if self.doc is None:
            return True
        if self.pfad is None:
            return self.speichern_unter()
        return self._schreibe(self.pfad)

    def speichern_unter(self):
        if self.doc is None:
            return False
        pfad, _ = QFileDialog.getSaveFileName(self, "PDF speichern", str(self.pfad or "Dokument.pdf"), "PDF (*.pdf)")
        if not pfad:
            return False
        if self._schreibe(Path(pfad)):
            self.pfad = Path(pfad)
            self.titel_geaendert.emit()
            return True
        return False

    def _schreibe(self, pfad: Path):
        try:
            daten = self.doc.tobytes(garbage=3, deflate=True)
            pfad.write_bytes(daten)
        except PermissionError:
            QMessageBox.critical(self, "Speichern", f"Datei ist schreibgeschützt oder in einem anderen Programm "
                                 f"geöffnet:\n{pfad}")
            return False
        except Exception as ex:
            QMessageBox.critical(self, "Speichern", f"Fehler beim Speichern:\n{ex}")
            return False
        self.geaendert = False
        self.titel_geaendert.emit()
        self.status.emit(f"Gespeichert: {pfad}")
        return True

    def als_word(self):
        if not self._hat_doc():
            return
        vorschlag = str((self.pfad or Path("Dokument.pdf")).with_suffix(".docx"))
        ziel, _ = QFileDialog.getSaveFileName(self, "Als Word exportieren", vorschlag, "Word (*.docx)")
        if not ziel:
            return
        from .konverter import pdf_zu_docx
        tmp = None
        try:
            from .gemeinsam import TEMP
            tmp = TEMP / "export_aktuell.pdf"
            tmp.write_bytes(self.doc.tobytes())
            self.setCursor(Qt.WaitCursor)
            pdf_zu_docx(tmp, ziel)
        except Exception as ex:
            QMessageBox.critical(self, "Word-Export", f"Konvertierung fehlgeschlagen:\n{ex}")
            return
        finally:
            self.unsetCursor()
        self.status.emit(f"Word-Datei erstellt: {ziel}")
        QMessageBox.information(self, "Word-Export", f"Fertig:\n{ziel}")

    # ------------------------------------------------------------ Drucken
    def _male(self, printer: QPrinter):
        if self.doc is None:
            return
        p = QPainter(printer)
        dpi = min(printer.resolution(), 200)
        for i in range(len(self.doc)):
            if i:
                printer.newPage()
            page = self.doc[i]
            pix = page.get_pixmap(dpi=dpi, alpha=False)
            img = QImage(pix.samples, pix.width, pix.height, pix.stride, QImage.Format_RGB888)
            ziel = p.viewport()
            groesse = img.size().scaled(ziel.size(), Qt.KeepAspectRatio)
            x = ziel.x() + (ziel.width() - groesse.width()) // 2
            p.drawImage(QRect(x, ziel.y(), groesse.width(), groesse.height()), img)
        p.end()

    def drucken(self, vorschau=False):
        if not self._hat_doc():
            return
        pr = neuer_drucker()
        pr.setDocName(self.pfad.name if self.pfad else "PDF")
        from PySide6.QtCore import QMarginsF
        from PySide6.QtGui import QPageLayout
        pr.setPageMargins(QMarginsF(5, 5, 5, 5), QPageLayout.Millimeter)
        if vorschau:
            dlg = QPrintPreviewDialog(pr, self)
            dlg.setWindowTitle("Druckvorschau")
            dlg.paintRequested.connect(self._male)
            dlg.resize(1000, 800)
            dlg.exec()
        else:
            dlg = QPrintDialog(pr, self)
            dlg.setMinMax(1, len(self.doc))
            if dlg.exec() == QPrintDialog.Accepted:
                self._male(pr)


def bilder_in_pdf(doc: fitz.Document, pfade, rand=28):
    """Hängt Bilder als A4-Seiten an (Hoch- oder Querformat je nach Bild)."""
    for p in pfade:
        with fitz.open(p) as bild:
            r = bild[0].rect
        breite, hoehe = fitz.paper_size("a4")
        if r.width > r.height:
            breite, hoehe = hoehe, breite
        page = doc.new_page(width=breite, height=hoehe)
        page.insert_image(page.rect + (rand, rand, -rand, -rand), filename=str(p), keep_proportion=True)
