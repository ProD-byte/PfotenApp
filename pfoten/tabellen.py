"""Tabellen-Bereich: Excel-Dateien (.xlsx, .xlsm, .csv) öffnen, bearbeiten, speichern, drucken."""
from __future__ import annotations

import csv
import datetime as dt
import html
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter
from PySide6.QtCore import Qt, Signal
from PySide6.QtGui import QAction, QKeySequence
from PySide6.QtWidgets import (QApplication, QComboBox, QFileDialog,
                               QInputDialog, QLabel, QMessageBox, QTableWidget,
                               QTableWidgetItem, QToolBar, QVBoxLayout,
                               QWidget)

from .gemeinsam import Verlauf, drucke_html


def _text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, dt.datetime):
        return v.strftime("%d.%m.%Y %H:%M") if (v.hour or v.minute) else v.strftime("%d.%m.%Y")
    if isinstance(v, dt.date):
        return v.strftime("%d.%m.%Y")
    if isinstance(v, float):
        return f"{v:g}".replace(".", ",") if abs(v) < 1e15 else str(v)
    if isinstance(v, bool):
        return "WAHR" if v else "FALSCH"
    return str(v)


def _wert(text: str):
    """Eingabetext zurück in einen sinnvollen Excel-Wert."""
    t = text.strip()
    if t == "":
        return None
    if t.startswith("="):
        return t
    ziffern = t.lstrip("+-").replace(" ", "")
    if (ziffern.startswith("0") and len(ziffern) > 1 and ziffern[1:2].isdigit()) or len(ziffern) >= 12 or " " in t:
        return text          # Telefon-, Chip-, Passnummern bleiben Text
    try:
        if t.lstrip("-").isdigit():
            return int(t)
        return float(t.replace(".", "").replace(",", ".")) if "," in t else float(t)
    except ValueError:
        pass
    for f in ("%d.%m.%Y", "%d.%m.%Y %H:%M"):
        try:
            return dt.datetime.strptime(t, f)
        except ValueError:
            pass
    return text


def _csv_lesen(pfad):
    roh = Path(pfad).read_bytes()
    for kod in ("utf-8-sig", "cp1252"):
        try:
            text = roh.decode(kod)
            break
        except UnicodeDecodeError:
            continue
    try:
        dialekt = csv.Sniffer().sniff(text[:4000], delimiters=";,\t")
    except csv.Error:
        dialekt = csv.excel
        dialekt.delimiter = ";"
    return [list(z) for z in csv.reader(text.splitlines(), dialekt)]


def lade_mappe(pfad, werte=False) -> dict[str, list[list[str]]]:
    """Alle Blätter als Textgitter. werte=True: berechnete Werte statt Formeln."""
    pfad = Path(pfad)
    if pfad.suffix.lower() == ".csv":
        return {pfad.stem: _csv_lesen(pfad)}
    wb = openpyxl.load_workbook(pfad, data_only=werte)
    erg = {}
    for ws in wb.worksheets:
        gitter = [[_text(c) for c in zeile] for zeile in ws.iter_rows(values_only=True)]
        erg[ws.title] = gitter
    wb.close()
    return erg


class TabellenBereich(QWidget):
    titel_geaendert = Signal()
    status = Signal(str)
    TITEL = "Tabellen"

    def __init__(self, parent=None):
        super().__init__(parent)
        self.pfad: Path | None = None
        self.blaetter: dict[str, list[list[str]]] = {}
        self.blatt = ""
        self.geaendert = False
        self.verlauf = Verlauf()
        self._laedt = False
        self._baue_ui()
        self.neu(frage=False)

    def _baue_ui(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        tb = QToolBar()
        lay.addWidget(tb)

        def akt(text, slot, tipp=None, kurz=None):
            a = QAction(text, self)
            a.triggered.connect(slot)
            a.setToolTip(tipp or text)
            if kurz:
                a.setShortcut(kurz)
                a.setShortcutContext(Qt.WidgetWithChildrenShortcut)
                self.addAction(a)
            tb.addAction(a)
            return a

        akt("Neu", lambda: self.neu())
        akt("Öffnen", self.oeffnen_dialog)
        akt("Speichern", self.speichern)
        tb.addSeparator()
        self.a_undo = akt("↶ Rückgängig", self.rueckgaengig, "Rückgängig (Strg+Z)")
        self.a_redo = akt("↷ Wiederholen", self.wiederholen, "Wiederherstellen (Strg+Y)")
        tb.addSeparator()
        tb.addWidget(QLabel(" Blatt: "))
        self.blattwahl = QComboBox()
        self.blattwahl.setMinimumWidth(140)
        self.blattwahl.currentTextChanged.connect(self._blatt_wechseln)
        tb.addWidget(self.blattwahl)
        akt("+ Blatt", self._blatt_neu)
        tb.addSeparator()
        akt("+ Zeile", lambda: self._struktur("zeile+"))
        akt("− Zeile", lambda: self._struktur("zeile-"))
        akt("+ Spalte", lambda: self._struktur("spalte+"))
        akt("− Spalte", lambda: self._struktur("spalte-"))
        akt("Kopieren", self._kopieren, kurz=QKeySequence.Copy)
        akt("Einfügen", self._einfuegen, kurz=QKeySequence.Paste)
        akt("Leeren", self._leeren, "Markierte Zellen leeren (Entf)", kurz=QKeySequence.Delete)
        tb.addSeparator()
        akt("🔍 Druckvorschau", lambda: self.drucken(True))
        akt("🖨 Drucken", lambda: self.drucken(False))
        akt("Als PDF", self.als_pdf)

        self.tabelle = QTableWidget()
        self.tabelle.setAlternatingRowColors(True)
        self.tabelle.itemChanged.connect(self._zelle_geaendert)
        lay.addWidget(self.tabelle, 1)
        self.hinweis = QLabel("  Formeln (beginnend mit =) bleiben beim Speichern als Formel erhalten; Excel rechnet "
                              "sie beim nächsten Öffnen aus.")
        self.hinweis.setObjectName("hinweis")
        lay.addWidget(self.hinweis)

    # ------------------------------------------------------------ Anzeige
    def _gitter(self):
        return self.blaetter.setdefault(self.blatt, [])

    def _zeigen(self):
        self._laedt = True
        g = self._gitter()
        zeilen = max(len(g) + 20, 50)
        spalten = max(max((len(z) for z in g), default=0) + 5, 12)
        self.tabelle.clear()
        self.tabelle.setRowCount(zeilen)
        self.tabelle.setColumnCount(spalten)
        self.tabelle.setHorizontalHeaderLabels([get_column_letter(i + 1) for i in range(spalten)])
        for r, zeile in enumerate(g):
            for c, v in enumerate(zeile):
                if v != "":
                    self.tabelle.setItem(r, c, QTableWidgetItem(v))
        self.tabelle.resizeColumnsToContents()
        for c in range(spalten):
            self.tabelle.setColumnWidth(c, min(max(self.tabelle.columnWidth(c), 70), 320))
        self._laedt = False
        self.a_undo.setEnabled(self.verlauf.kann_rueckgaengig)
        self.a_redo.setEnabled(self.verlauf.kann_wiederholen)

    def _blattliste(self):
        self._laedt = True
        self.blattwahl.blockSignals(True)
        self.blattwahl.clear()
        self.blattwahl.addItems(list(self.blaetter))
        self.blattwahl.setCurrentText(self.blatt)
        self.blattwahl.blockSignals(False)
        self._laedt = False

    def _blatt_wechseln(self, name):
        if name and name in self.blaetter:
            self.blatt = name
            self._zeigen()

    def _zustand(self):
        return (self.blaetter, self.blatt)

    def _vorher(self, schluessel=None):
        self.verlauf.merken(self._zustand(), schluessel)
        self.geaendert = True
        self.titel_geaendert.emit()

    def _setze(self, r, c, text):
        g = self._gitter()
        while len(g) <= r:
            g.append([])
        z = g[r]
        while len(z) <= c:
            z.append("")
        z[c] = text

    def _zelle_geaendert(self, item):
        if self._laedt:
            return
        r, c = item.row(), item.column()
        g = self._gitter()
        alt = g[r][c] if r < len(g) and c < len(g[r]) else ""
        if alt == item.text():
            return
        self._vorher()
        self._setze(r, c, item.text())
        self.a_undo.setEnabled(True)
        self.a_redo.setEnabled(False)

    def _struktur(self, was):
        r, c = max(self.tabelle.currentRow(), 0), max(self.tabelle.currentColumn(), 0)
        self._vorher()
        g = self._gitter()
        if was == "zeile+":
            while len(g) < r:
                g.append([])
            g.insert(r, [])
        elif was == "zeile-" and r < len(g):
            g.pop(r)
        elif was == "spalte+":
            for z in g:
                if len(z) >= c:
                    z.insert(c, "")
        elif was == "spalte-":
            for z in g:
                if c < len(z):
                    z.pop(c)
        self._zeigen()

    def _blatt_neu(self):
        name, ok = QInputDialog.getText(self, "Neues Blatt", "Name des Blattes:", text=f"Tabelle{len(self.blaetter) + 1}")
        if ok and name and name not in self.blaetter:
            self._vorher()
            self.blaetter[name] = []
            self.blatt = name
            self._blattliste()
            self._zeigen()

    def _auswahl_bereich(self):
        rs = self.tabelle.selectedRanges()
        return rs[0] if rs else None

    def _kopieren(self):
        b = self._auswahl_bereich()
        if not b:
            return
        zeilen = []
        for r in range(b.topRow(), b.bottomRow() + 1):
            zeilen.append("\t".join((self.tabelle.item(r, c).text() if self.tabelle.item(r, c) else "")
                                    for c in range(b.leftColumn(), b.rightColumn() + 1)))
        QApplication.clipboard().setText("\n".join(zeilen))

    def _einfuegen(self):
        text = QApplication.clipboard().text()
        if not text:
            return
        r0, c0 = max(self.tabelle.currentRow(), 0), max(self.tabelle.currentColumn(), 0)
        self._vorher()
        for i, zeile in enumerate(text.rstrip("\n").split("\n")):
            for j, v in enumerate(zeile.rstrip("\r").split("\t")):
                self._setze(r0 + i, c0 + j, v)
        self._zeigen()

    def _leeren(self):
        b = self._auswahl_bereich()
        if not b:
            return
        self._vorher()
        for r in range(b.topRow(), b.bottomRow() + 1):
            for c in range(b.leftColumn(), b.rightColumn() + 1):
                g = self._gitter()
                if r < len(g) and c < len(g[r]):
                    g[r][c] = ""
        self._zeigen()

    # ------------------------------------------------------------ Verlauf
    def rueckgaengig(self):
        z = self.verlauf.rueckgaengig(self._zustand())
        if z:
            self.blaetter, self.blatt = z
            self.geaendert = True
            self._blattliste()
            self._zeigen()
            self.titel_geaendert.emit()

    def wiederholen(self):
        z = self.verlauf.wiederholen(self._zustand())
        if z:
            self.blaetter, self.blatt = z
            self.geaendert = True
            self._blattliste()
            self._zeigen()
            self.titel_geaendert.emit()

    # ------------------------------------------------------------ Datei
    def ist_geaendert(self):
        return self.geaendert

    def titel(self):
        name = self.pfad.name if self.pfad else "Unbenannt"
        return f"{self.TITEL} – {name}{' *' if self.geaendert else ''}"

    def darf_verwerfen(self):
        if not self.geaendert:
            return True
        r = QMessageBox.question(self, "Ungespeicherte Änderungen", "Die Tabelle wurde geändert. Jetzt speichern?",
                                 QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
        if r == QMessageBox.Save:
            return self.speichern()
        return r == QMessageBox.Discard

    def neu(self, frage=True):
        if frage and not self.darf_verwerfen():
            return
        self.pfad = None
        self.blaetter = {"Tabelle1": []}
        self.blatt = "Tabelle1"
        self.geaendert = False
        self.verlauf.leeren()
        self._blattliste()
        self._zeigen()
        self.titel_geaendert.emit()

    def oeffnen_dialog(self):
        if not self.darf_verwerfen():
            return
        pfad, _ = QFileDialog.getOpenFileName(self, "Tabelle öffnen", "", "Excel (*.xlsx *.xlsm *.csv)")
        if pfad:
            self.oeffnen(pfad, frage=False)

    def oeffnen(self, pfad, frage=True):
        if frage and not self.darf_verwerfen():
            return False
        try:
            self.blaetter = lade_mappe(pfad)
        except Exception as ex:
            QMessageBox.critical(self, "Tabelle", f"Datei konnte nicht geöffnet werden:\n{ex}\n\n"
                                 "Hinweis: Das alte Format .xls wird nicht unterstützt – bitte als .xlsx speichern.")
            return False
        self.pfad = Path(pfad)
        self.blatt = next(iter(self.blaetter), "Tabelle1")
        self.blaetter.setdefault(self.blatt, [])
        self.geaendert = False
        self.verlauf.leeren()
        self._blattliste()
        self._zeigen()
        self.titel_geaendert.emit()
        self.status.emit(f"Geöffnet: {pfad}")
        return True

    def speichern(self):
        if self.pfad is None:
            return self.speichern_unter()
        return self._schreibe(self.pfad)

    def speichern_unter(self):
        pfad, _ = QFileDialog.getSaveFileName(self, "Tabelle speichern", str(self.pfad or "Tabelle.xlsx"),
                                              "Excel (*.xlsx);;CSV mit Semikolon (*.csv);;PDF (*.pdf)")
        if not pfad:
            return False
        pfad = Path(pfad)
        if pfad.suffix.lower() == ".pdf":
            return self._pdf(pfad)
        if not pfad.suffix:
            pfad = pfad.with_suffix(".xlsx")
        if self._schreibe(pfad):
            self.pfad = pfad
            self.titel_geaendert.emit()
            return True
        return False

    def _schreibe(self, pfad: Path):
        try:
            if pfad.suffix.lower() == ".csv":
                with open(pfad, "w", newline="", encoding="utf-8-sig") as f:
                    csv.writer(f, delimiter=";").writerows(self._gitter())
            else:
                # vorhandene Datei als Grundlage -> Formatierungen bleiben erhalten
                if pfad.exists() and pfad.suffix.lower() in (".xlsx", ".xlsm"):
                    wb = openpyxl.load_workbook(pfad, keep_vba=pfad.suffix.lower() == ".xlsm")
                else:
                    wb = openpyxl.Workbook()
                    wb.remove(wb.active)
                for name in [n for n in wb.sheetnames if n not in self.blaetter]:
                    wb.remove(wb[name])
                for name, gitter in self.blaetter.items():
                    ws = wb[name] if name in wb.sheetnames else wb.create_sheet(name)
                    max_z = max(ws.max_row, len(gitter))
                    max_s = max(ws.max_column, max((len(z) for z in gitter), default=0))
                    for r in range(max_z):
                        zeile = gitter[r] if r < len(gitter) else []
                        for c in range(max_s):
                            neu = _wert(zeile[c]) if c < len(zeile) else None
                            zelle = ws.cell(row=r + 1, column=c + 1)
                            if _text(zelle.value) != _text(neu) or (zelle.value is None) != (neu is None):
                                zelle.value = neu
                wb.save(pfad)
        except PermissionError:
            QMessageBox.critical(self, "Speichern", f"Datei ist schreibgeschützt oder in Excel geöffnet:\n{pfad}")
            return False
        except Exception as ex:
            QMessageBox.critical(self, "Speichern", f"Fehler beim Speichern:\n{ex}")
            return False
        self.geaendert = False
        self.titel_geaendert.emit()
        self.status.emit(f"Gespeichert: {pfad}")
        return True

    # ------------------------------------------------------------ Druck
    def _html(self):
        g = [z for z in self._gitter()]
        while g and not any(v.strip() for v in g[-1]):
            g.pop()
        breite = max((len(z) for z in g), default=0)
        zeilen = []
        for i, z in enumerate(g):
            zellen = "".join(f"<td>{html.escape(v)}</td>" for v in z + [""] * (breite - len(z)))
            zeilen.append(f"<tr{' style=\"font-weight:bold; background:#F6E7D8\"' if i == 0 else ''}>{zellen}</tr>")
        titel = html.escape(f"{self.pfad.name if self.pfad else 'Tabelle'} – {self.blatt}")
        return (f"<h3>{titel}</h3><table border='1' cellspacing='0' cellpadding='3' "
                f"style='border-collapse:collapse; font-size:9pt'>{''.join(zeilen)}</table>")

    def drucken(self, vorschau=False):
        drucke_html(self, self._html(), vorschau, self.blatt)

    def als_pdf(self):
        pfad, _ = QFileDialog.getSaveFileName(self, "Als PDF", str((self.pfad or Path("Tabelle")).with_suffix(".pdf")),
                                              "PDF (*.pdf)")
        if pfad:
            self._pdf(Path(pfad))

    def _pdf(self, pfad):
        from .gemeinsam import html_als_pdf
        try:
            html_als_pdf(self._html(), pfad)
        except Exception as ex:
            QMessageBox.critical(self, "PDF", str(ex))
            return False
        self.status.emit(f"PDF erstellt: {pfad}")
        return True
