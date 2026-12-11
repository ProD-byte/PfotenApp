"""Dokumente-Bereich: Word-ähnlicher Editor (docx, odt, html, txt)."""
from __future__ import annotations

import uuid
from pathlib import Path

from PySide6.QtCore import QMarginsF, QSizeF, Qt, QUrl, Signal
from PySide6.QtGui import (QAction, QColor, QFont, QImage, QKeySequence,
                           QPageLayout, QPageSize, QTextBlockFormat,
                           QTextCharFormat, QTextCursor, QTextDocument,
                           QTextDocumentWriter, QTextFormat, QTextImageFormat,
                           QTextListFormat, QTextTableFormat)
from PySide6.QtPrintSupport import QPrintDialog, QPrinter, QPrintPreviewDialog
from PySide6.QtWidgets import (QColorDialog, QComboBox, QDialog,
                               QDialogButtonBox, QFileDialog, QFontComboBox,
                               QFormLayout, QHBoxLayout, QLabel, QMessageBox,
                               QSpinBox, QTextEdit, QToolBar, QVBoxLayout,
                               QWidget)

from . import docx_io
from .gemeinsam import BILD_FILTER, TEMP, word_speichern_als, word_verfuegbar

WORD_FILTER = ("Alle Dokumente (*.docx *.odt *.html *.htm *.txt *.doc *.rtf);;"
               "Word (*.docx);;OpenDocument (*.odt);;HTML (*.html *.htm);;Text (*.txt);;"
               "Altes Word / RTF – nur mit installiertem Word (*.doc *.rtf)")


class Textfeld(QTextEdit):
    """QTextEdit, das eingefügte Bilder selbst verwaltet."""
    bilder_eingefuegt = Signal()

    def __init__(self):
        super().__init__()
        self.bilder: dict[str, QImage] = {}
        self.setAcceptRichText(True)

    def loadResource(self, typ, name):
        if typ == QTextDocument.ImageResource:
            key = name.toString() if isinstance(name, QUrl) else str(name)
            if key in self.bilder:
                return self.bilder[key]
            if Path(key).exists():
                img = QImage(key)
                if not img.isNull():
                    self.bilder[key] = img
                    return img
        return super().loadResource(typ, name)

    def bild(self, name: str):
        if name in self.bilder:
            return self.bilder[name]
        res = self.document().resource(QTextDocument.ImageResource, QUrl(name))
        if isinstance(res, QImage):
            return res
        if res is not None and hasattr(res, "toImage"):
            return res.toImage()
        if Path(name).exists():
            return QImage(name)
        return None

    def bild_einfuegen(self, img: QImage, max_breite: int = 600):
        name = f"bild_{uuid.uuid4().hex[:8]}.png"
        self.bilder[name] = img
        self.document().addResource(QTextDocument.ImageResource, QUrl(name), img)
        fmt = QTextImageFormat()
        fmt.setName(name)
        b = min(img.width(), max_breite)
        fmt.setWidth(b)
        fmt.setHeight(img.height() * b / max(img.width(), 1))
        self.textCursor().insertImage(fmt)

    # Bilder per Zwischenablage / Drag & Drop
    def canInsertFromMimeData(self, source):
        return source.hasImage() or source.hasUrls() or super().canInsertFromMimeData(source)

    def insertFromMimeData(self, source):
        if source.hasImage():
            img = QImage(source.imageData())
            if not img.isNull():
                self.bild_einfuegen(img)
                return
        if source.hasUrls():
            eingefuegt = False
            for url in source.urls():
                pfad = url.toLocalFile()
                img = QImage(pfad)
                if not img.isNull():
                    self.bild_einfuegen(img)
                    eingefuegt = True
            if eingefuegt:
                return
        super().insertFromMimeData(source)


class BildGroesseDialog(QDialog):
    def __init__(self, breite, hoehe, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Bildgröße")
        self.verh = hoehe / max(breite, 1)
        lay = QFormLayout(self)
        self.b = QSpinBox(); self.b.setRange(10, 3000); self.b.setValue(int(breite)); self.b.setSuffix(" px")
        self.h = QSpinBox(); self.h.setRange(10, 3000); self.h.setValue(int(hoehe)); self.h.setSuffix(" px")
        self.b.valueChanged.connect(lambda v: self.h.setValue(int(v * self.verh)) if not self.h.hasFocus() else None)
        lay.addRow("Breite", self.b)
        lay.addRow("Höhe", self.h)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept); bb.rejected.connect(self.reject)
        lay.addRow(bb)


class TabellenDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Tabelle einfügen")
        lay = QFormLayout(self)
        self.z = QSpinBox(); self.z.setRange(1, 200); self.z.setValue(3)
        self.s = QSpinBox(); self.s.setRange(1, 30); self.s.setValue(3)
        lay.addRow("Zeilen", self.z); lay.addRow("Spalten", self.s)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.accepted.connect(self.accept); bb.rejected.connect(self.reject)
        lay.addRow(bb)


class DokumentBereich(QWidget):
    titel_geaendert = Signal()
    status = Signal(str)

    TITEL = "Dokumente"

    def __init__(self, parent=None):
        super().__init__(parent)
        self.pfad: Path | None = None
        self.vorlage: Path | None = None       # Original-docx als Vorlage fürs Speichern
        self.seite = docx_io.Seite()
        self._baue_ui()
        self.neu(frage=False)

    # ------------------------------------------------------------------ UI
    def _baue_ui(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        self.tb = QToolBar()
        self.tb.setIconSize(self.tb.iconSize())
        lay.addWidget(self.tb)
        self.tb2 = QToolBar()
        lay.addWidget(self.tb2)

        self.feld = Textfeld()
        self.feld.setObjectName("seite")
        hinter = QWidget()
        hinter.setObjectName("seitenhintergrund")
        h = QHBoxLayout(hinter)
        h.setContentsMargins(20, 16, 20, 16)
        h.addStretch()
        h.addWidget(self.feld, 100)
        h.addStretch()
        lay.addWidget(hinter, 1)
        self._seitenbreite_setzen()

        d = self.feld.document()
        d.modificationChanged.connect(lambda _: self.titel_geaendert.emit())
        self.feld.currentCharFormatChanged.connect(self._format_anzeigen)
        self.feld.cursorPositionChanged.connect(self._ausrichtung_anzeigen)

        def akt(text, slot, kurz=None, tipp=None, check=False, bar=None):
            a = QAction(text, self)
            a.triggered.connect(slot)
            if kurz:
                a.setShortcut(kurz)
                a.setShortcutContext(Qt.WidgetWithChildrenShortcut)
            a.setToolTip(tipp or text)
            a.setCheckable(check)
            (bar or self.tb).addAction(a)
            self.addAction(a)
            return a

        akt("Neu", lambda: self.neu())
        akt("Öffnen", lambda: self.oeffnen_dialog())
        akt("Speichern", lambda: self.speichern())
        self.tb.addSeparator()
        self.a_undo = akt("↶ Rückgängig", self.feld.undo, tipp="Rückgängig (Strg+Z)")
        self.a_redo = akt("↷ Wiederholen", self.feld.redo, tipp="Wiederherstellen (Strg+Y)")
        d.undoAvailable.connect(self.a_undo.setEnabled)
        d.redoAvailable.connect(self.a_redo.setEnabled)
        self.tb.addSeparator()
        akt("🖼 Bild", self.bild_einfuegen_dialog, tipp="Bild importieren und einfügen")
        akt("Bildgröße", self.bildgroesse, tipp="Größe des Bildes am Cursor ändern")
        akt("▦ Tabelle", self.tabelle_einfuegen)
        akt("+ Zeile", lambda: self._tabelle_aendern("zeile"), tipp="Tabellenzeile einfügen")
        akt("+ Spalte", lambda: self._tabelle_aendern("spalte"), tipp="Tabellenspalte einfügen")
        akt("Seitenumbruch", self.seitenumbruch)
        self.tb.addSeparator()
        akt("🔍 Druckvorschau", lambda: self.drucken(True))
        akt("🖨 Drucken", lambda: self.drucken(False))
        akt("Als PDF", self.als_pdf, tipp="Als PDF exportieren")

        # Formatleiste
        self.schrift = QFontComboBox()
        self.schrift.currentFontChanged.connect(lambda f: self._zeichen(lambda c: c.setFontFamilies([f.family()])))
        self.tb2.addWidget(self.schrift)
        self.groesse = QComboBox()
        self.groesse.setEditable(True)
        for g in (8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72):
            self.groesse.addItem(str(g))
        self.groesse.setFixedWidth(60)
        self.groesse.textActivated.connect(self._groesse_setzen)
        self.tb2.addWidget(self.groesse)
        self.stil = QComboBox()
        self.stil.addItems(["Standard", "Überschrift 1", "Überschrift 2", "Überschrift 3",
                            "• Aufzählung", "1. Nummerierung"])
        self.stil.textActivated.connect(self._absatzstil)
        self.tb2.addWidget(self.stil)
        self.tb2.addSeparator()
        self.a_fett = akt("F", lambda: self._zeichen(lambda c: c.setFontWeight(
            QFont.Bold if self.a_fett.isChecked() else QFont.Normal)), QKeySequence.Bold, "Fett", True, self.tb2)
        self.a_kursiv = akt("K", lambda: self._zeichen(lambda c: c.setFontItalic(self.a_kursiv.isChecked())),
                            QKeySequence.Italic, "Kursiv", True, self.tb2)
        self.a_unter = akt("U", lambda: self._zeichen(lambda c: c.setFontUnderline(self.a_unter.isChecked())),
                           QKeySequence.Underline, "Unterstrichen", True, self.tb2)
        f = self.a_fett.font(); f.setBold(True); self.a_fett.setFont(f)
        f = self.a_kursiv.font(); f.setItalic(True); self.a_kursiv.setFont(f)
        f = self.a_unter.font(); f.setUnderline(True); self.a_unter.setFont(f)
        akt("A Farbe", self._textfarbe, tipp="Schriftfarbe", bar=self.tb2)
        akt("▮ Markieren", self._hintergrund, tipp="Text hervorheben", bar=self.tb2)
        self.tb2.addSeparator()
        self.a_links = akt("⯇ Links", lambda: self._ausrichten(Qt.AlignLeft | Qt.AlignAbsolute), check=True, bar=self.tb2)
        self.a_mitte = akt("≡ Mitte", lambda: self._ausrichten(Qt.AlignHCenter), check=True, bar=self.tb2)
        self.a_rechts = akt("Rechts ⯈", lambda: self._ausrichten(Qt.AlignRight | Qt.AlignAbsolute), check=True, bar=self.tb2)
        self.a_block = akt("Blocksatz", lambda: self._ausrichten(Qt.AlignJustify), check=True, bar=self.tb2)

    def _seitenbreite_setzen(self):
        self.feld.setMaximumWidth(self.seite.textbreite_px + 120)
        self.feld.setMinimumWidth(min(self.seite.textbreite_px + 120, 500))
        self.feld.document().setDocumentMargin(48)

    # ------------------------------------------------------------ Format
    def _zeichen(self, aendern):
        fmt = QTextCharFormat()
        aendern(fmt)
        cur = self.feld.textCursor()
        if not cur.hasSelection():
            cur.select(QTextCursor.WordUnderCursor)
        cur.mergeCharFormat(fmt)
        self.feld.mergeCurrentCharFormat(fmt)
        self.feld.setFocus()

    def _groesse_setzen(self, text):
        try:
            g = float(text.replace(",", "."))
        except ValueError:
            return
        if g > 0:
            self._zeichen(lambda c: c.setFontPointSize(g))

    def _textfarbe(self):
        c = QColorDialog.getColor(self.feld.textColor(), self, "Schriftfarbe")
        if c.isValid():
            self._zeichen(lambda f: f.setForeground(c))

    def _hintergrund(self):
        c = QColorDialog.getColor(QColor("#FFF176"), self, "Hervorhebung")
        if c.isValid():
            self._zeichen(lambda f: f.setBackground(c))

    def _ausrichten(self, a):
        self.feld.setAlignment(a)
        self._ausrichtung_anzeigen()

    def _absatzstil(self, name):
        cur = self.feld.textCursor()
        cur.beginEditBlock()
        bf = cur.blockFormat()
        if name.startswith("•") or name.startswith("1."):
            stil = QTextListFormat.ListDisc if name.startswith("•") else QTextListFormat.ListDecimal
            lf = QTextListFormat()
            lf.setStyle(stil)
            lf.setIndent(1)
            cur.createList(lf)
        else:
            if cur.currentList():
                liste = cur.currentList()
                liste.remove(cur.block())
                bf = cur.blockFormat()
                bf.setIndent(0)
            ebene = {"Überschrift 1": 1, "Überschrift 2": 2, "Überschrift 3": 3}.get(name, 0)
            bf.setHeadingLevel(ebene)
            cur.setBlockFormat(bf)
            cf = QTextCharFormat()
            groessen = {1: 20, 2: 16, 3: 13}
            cf.setFontWeight(QFont.Bold if ebene else QFont.Normal)
            if ebene:
                cf.setFontPointSize(groessen[ebene])
            c2 = QTextCursor(cur)
            c2.select(QTextCursor.BlockUnderCursor)
            c2.mergeCharFormat(cf)
            self.feld.mergeCurrentCharFormat(cf)
        cur.endEditBlock()
        self.feld.setFocus()

    def _format_anzeigen(self, fmt: QTextCharFormat):
        fams = fmt.fontFamilies()
        if fams:
            self.schrift.blockSignals(True)
            self.schrift.setCurrentFont(QFont(fams[0]))
            self.schrift.blockSignals(False)
        g = fmt.fontPointSize() or self.feld.document().defaultFont().pointSizeF()
        self.groesse.setCurrentText(f"{g:g}")
        self.a_fett.setChecked(fmt.fontWeight() >= QFont.DemiBold)
        self.a_kursiv.setChecked(fmt.fontItalic())
        self.a_unter.setChecked(fmt.fontUnderline())

    def _ausrichtung_anzeigen(self):
        a = self.feld.alignment()
        self.a_links.setChecked(bool(a & Qt.AlignLeft))
        self.a_mitte.setChecked(bool(a & Qt.AlignHCenter))
        self.a_rechts.setChecked(bool(a & Qt.AlignRight))
        self.a_block.setChecked(bool(a & Qt.AlignJustify))

    # ------------------------------------------------------------ Einfügen
    def bild_einfuegen_dialog(self):
        pfade, _ = QFileDialog.getOpenFileNames(self, "Bilder importieren", "", BILD_FILTER)
        for p in pfade:
            img = QImage(p)
            if img.isNull():
                QMessageBox.warning(self, "Bild", f"Bild konnte nicht gelesen werden:\n{p}")
                continue
            self.feld.bild_einfuegen(img, self.seite.textbreite_px)

    def _bild_am_cursor(self):
        cur = self.feld.textCursor()
        for c in (cur, ):
            fmt = c.charFormat()
            if fmt.isImageFormat():
                return c, fmt.toImageFormat()
            c2 = QTextCursor(c)
            c2.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
            fmt = c2.charFormat()
            if fmt.isImageFormat():
                return c2, fmt.toImageFormat()
        return None, None

    def bildgroesse(self):
        cur, fmt = self._bild_am_cursor()
        if fmt is None:
            QMessageBox.information(self, "Bildgröße", "Bitte den Cursor direkt vor oder hinter ein Bild setzen "
                                    "(oder das Bild markieren).")
            return
        img = self.feld.bild(fmt.name())
        b = fmt.width() or (img.width() if img else 300)
        h = fmt.height() or (img.height() * b / max(img.width(), 1) if img else 200)
        dlg = BildGroesseDialog(b, h, self)
        if dlg.exec():
            if not cur.hasSelection():
                cur.movePosition(QTextCursor.NextCharacter, QTextCursor.KeepAnchor)
            fmt.setWidth(dlg.b.value())
            fmt.setHeight(dlg.h.value())
            cur.setCharFormat(fmt)

    def tabelle_einfuegen(self):
        dlg = TabellenDialog(self)
        if dlg.exec():
            tf = QTextTableFormat()
            tf.setBorder(1)
            tf.setCellPadding(4)
            tf.setCellSpacing(0)
            tf.setBorderCollapse(True)
            from PySide6.QtGui import QTextLength
            tf.setWidth(QTextLength(QTextLength.PercentageLength, 100))
            self.feld.textCursor().insertTable(dlg.z.value(), dlg.s.value(), tf)

    def _tabelle_aendern(self, was):
        cur = self.feld.textCursor()
        t = cur.currentTable()
        if t is None:
            QMessageBox.information(self, "Tabelle", "Bitte den Cursor in eine Tabelle setzen.")
            return
        zelle = t.cellAt(cur)
        if was == "zeile":
            t.insertRows(zelle.row() + 1, 1)
        else:
            t.insertColumns(zelle.column() + 1, 1)

    def seitenumbruch(self):
        cur = self.feld.textCursor()
        cur.insertBlock()
        bf = cur.blockFormat()
        bf.setPageBreakPolicy(QTextFormat.PageBreak_AlwaysBefore)
        cur.setBlockFormat(bf)

    # ------------------------------------------------------------ Datei
    def ist_geaendert(self) -> bool:
        return self.feld.document().isModified()

    def titel(self) -> str:
        name = self.pfad.name if self.pfad else "Unbenannt"
        return f"{self.TITEL} – {name}{' *' if self.ist_geaendert() else ''}"

    def darf_verwerfen(self) -> bool:
        if not self.ist_geaendert():
            return True
        r = QMessageBox.question(self, "Ungespeicherte Änderungen",
                                 "Das Dokument wurde geändert. Jetzt speichern?",
                                 QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
        if r == QMessageBox.Save:
            return self.speichern()
        return r == QMessageBox.Discard

    def neu(self, frage=True, html: str | None = None, titel: str | None = None, bilder: dict | None = None):
        if frage and not self.darf_verwerfen():
            return False
        self.feld.bilder.clear()
        self.feld.document().clear()
        self.seite = docx_io.Seite()
        self._seitenbreite_setzen()
        self.feld.document().setDefaultFont(QFont("Calibri", 11))
        if bilder:
            self.feld.bilder.update(bilder)
        if html:
            self.feld.setHtml(html)
            for name, img in (bilder or {}).items():
                self.feld.document().addResource(QTextDocument.ImageResource, QUrl(name), img)
        self.pfad = None
        self.vorlage = None
        self._vorschlag = titel
        self.feld.document().clearUndoRedoStacks()
        self.feld.document().setModified(bool(html))
        self.titel_geaendert.emit()
        return True

    def oeffnen_als_neu(self, pfad, titel) -> bool:
        """Ausgefüllte Vorlage öffnen; Speichern fragt nach einem neuen Namen."""
        if not self.darf_verwerfen():
            return False
        if not self.oeffnen(pfad, frage=False):
            return False
        self.pfad = None
        self._vorschlag = titel
        self.titel_geaendert.emit()
        return True

    def oeffnen_dialog(self):
        if not self.darf_verwerfen():
            return
        pfad, _ = QFileDialog.getOpenFileName(self, "Dokument öffnen", "", WORD_FILTER)
        if pfad:
            self.oeffnen(pfad, frage=False)

    def oeffnen(self, pfad, frage=True) -> bool:
        if frage and not self.darf_verwerfen():
            return False
        pfad = Path(pfad)
        endung = pfad.suffix.lower()
        try:
            if endung in (".doc", ".rtf"):
                if not word_verfuegbar():
                    QMessageBox.warning(self, "Format", f"{endung}-Dateien (altes Word-Format) können ohne "
                                        "Microsoft Word nicht gelesen werden.\nBitte als .docx speichern lassen.")
                    return False
                tmp = TEMP / (pfad.stem + "_konvertiert.docx")
                word_speichern_als(pfad, tmp, 16)
                self._lade_docx(tmp)
                self.pfad = pfad.with_suffix(".docx")
                self.vorlage = tmp
            elif endung == ".docx":
                self._lade_docx(pfad)
                self.pfad = pfad
                self.vorlage = pfad
            elif endung == ".odt":
                self._lade_odt(pfad)
                self.pfad = pfad
                self.vorlage = None
            elif endung in (".html", ".htm"):
                self.neu(frage=False)
                self.feld.document().setBaseUrl(QUrl.fromLocalFile(str(pfad.parent) + "/"))
                self.feld.setHtml(pfad.read_text(encoding="utf-8", errors="replace"))
                self.pfad = pfad
            else:
                self.neu(frage=False)
                try:
                    text = pfad.read_text(encoding="utf-8")
                except UnicodeDecodeError:
                    text = pfad.read_text(encoding="cp1252", errors="replace")
                self.feld.setPlainText(text)
                self.pfad = pfad
        except Exception as e:
            QMessageBox.critical(self, "Fehler beim Öffnen", f"{pfad.name} konnte nicht geöffnet werden:\n{e}")
            return False
        doc = self.feld.document()
        doc.clearUndoRedoStacks()
        doc.setModified(False)
        self.titel_geaendert.emit()
        self.status.emit(f"Geöffnet: {pfad}")
        return True

    def _lade_docx(self, pfad):
        inhalt = docx_io.docx_lesen(pfad)
        self.neu(frage=False)
        self.seite = inhalt.seite
        self._seitenbreite_setzen()
        self.feld.bilder.update(inhalt.bilder)
        doc = self.feld.document()
        doc.setDefaultFont(QFont(inhalt.schrift, int(round(inhalt.groesse))))
        self.feld.setHtml(inhalt.html)
        for name, img in inhalt.bilder.items():
            doc.addResource(QTextDocument.ImageResource, QUrl(name), img)
        doc.markContentsDirty(0, doc.characterCount())
        if inhalt.kopfzeile or inhalt.fusszeile:
            self.status.emit("Hinweis: Kopf-/Fußzeilen bleiben beim Speichern erhalten, "
                             "werden im Editor aber nicht angezeigt.")

    def _lade_odt(self, pfad):
        """ODT: Text über das ODF-XML lesen (einfach, ohne Formatierung im Detail)."""
        import zipfile
        import xml.etree.ElementTree as ET
        ns = {"text": "urn:oasis:names:tc:opendocument:xmlns:text:1.0"}
        with zipfile.ZipFile(pfad) as z:
            root = ET.fromstring(z.read("content.xml"))
        teile = []
        for el in root.iter():
            tag = el.tag.split("}")[-1]
            if tag in ("p", "h"):
                text = "".join(el.itertext())
                t = "h2" if tag == "h" else "p"
                import html as h
                teile.append(f"<{t}>{h.escape(text)}</{t}>")
        self.neu(frage=False)
        self.feld.setHtml("".join(teile))

    def speichern(self) -> bool:
        if self.pfad is None or self.pfad.suffix.lower() in (".doc", ".rtf"):
            return self.speichern_unter()
        return self._schreibe(self.pfad)

    def speichern_unter(self) -> bool:
        vorschlag = str(self.pfad.with_suffix(".docx")) if self.pfad else (getattr(self, "_vorschlag", None) or "Dokument") + ".docx"
        pfad, filt = QFileDialog.getSaveFileName(
            self, "Dokument speichern", vorschlag,
            "Word (*.docx);;PDF (*.pdf);;OpenDocument (*.odt);;HTML (*.html);;Text (*.txt)")
        if not pfad:
            return False
        pfad = Path(pfad)
        if pfad.suffix.lower() == ".pdf":
            return self._pdf_schreiben(pfad)
        if not pfad.suffix:
            pfad = pfad.with_suffix(".docx")
        if self._schreibe(pfad):
            self.pfad = pfad
            self.titel_geaendert.emit()
            return True
        return False

    def _schreibe(self, pfad: Path) -> bool:
        doc = self.feld.document()
        try:
            e = pfad.suffix.lower()
            if e == ".docx":
                docx_io.docx_schreiben(doc, pfad, self.feld.bild, self.vorlage)
                self.vorlage = pfad
            elif e == ".odt":
                w = QTextDocumentWriter(str(pfad), b"odf")
                if not w.write(doc):
                    raise IOError("ODT konnte nicht geschrieben werden.")
            elif e in (".html", ".htm"):
                pfad.write_text(doc.toHtml(), encoding="utf-8")
            else:
                pfad.write_text(doc.toPlainText(), encoding="utf-8")
        except PermissionError:
            QMessageBox.critical(self, "Speichern", f"Keine Schreibrechte oder Datei ist in einem anderen "
                                 f"Programm geöffnet:\n{pfad}")
            return False
        except Exception as ex:
            QMessageBox.critical(self, "Speichern", f"Fehler beim Speichern:\n{ex}")
            return False
        doc.setModified(False)
        self.titel_geaendert.emit()
        self.status.emit(f"Gespeichert: {pfad}")
        return True

    # ------------------------------------------------------------ Druck/PDF
    def _drucker(self, pr: QPrinter):
        s = self.seite
        if s.breite > s.hoehe:
            pr.setPageSize(QPageSize(QSizeF(s.hoehe, s.breite), QPageSize.Millimeter))
            pr.setPageOrientation(QPageLayout.Landscape)
        else:
            pr.setPageSize(QPageSize(QSizeF(s.breite, s.hoehe), QPageSize.Millimeter))
            pr.setPageOrientation(QPageLayout.Portrait)
        pr.setPageMargins(QMarginsF(s.links, s.oben, s.rechts, s.unten), QPageLayout.Millimeter)
        pr.setDocName(self.pfad.stem if self.pfad else "Dokument")
        return pr

    def _ausgeben(self, geraet):
        docx_io.drucke_qdoc(self.feld.document(), geraet, self.feld.bilder)

    def drucken(self, vorschau=False):
        pr = self._drucker(QPrinter(QPrinter.HighResolution))
        if vorschau:
            dlg = QPrintPreviewDialog(pr, self)
            dlg.setWindowTitle("Druckvorschau")
            dlg.paintRequested.connect(self._ausgeben)
            dlg.resize(1000, 800)
            dlg.exec()
        else:
            dlg = QPrintDialog(pr, self)
            if dlg.exec() == QPrintDialog.Accepted:
                self._ausgeben(pr)

    def als_pdf(self):
        vorschlag = str(self.pfad.with_suffix(".pdf")) if self.pfad else (getattr(self, "_vorschlag", None) or "Dokument") + ".pdf"
        pfad, _ = QFileDialog.getSaveFileName(self, "Als PDF exportieren", vorschlag, "PDF (*.pdf)")
        if pfad:
            self._pdf_schreiben(Path(pfad))

    def _pdf_schreiben(self, pfad: Path) -> bool:
        try:
            docx_io.pdf_schreiben(self.feld.document(), pfad, self.seite, self.feld.bilder)
        except Exception as ex:
            QMessageBox.critical(self, "PDF", f"PDF konnte nicht erstellt werden:\n{ex}")
            return False
        self.status.emit(f"PDF erstellt: {pfad}")
        return True

    # ------------------------------------------------------------ Schnittstelle
    def rueckgaengig(self):
        self.feld.undo()

    def wiederholen(self):
        self.feld.redo()
