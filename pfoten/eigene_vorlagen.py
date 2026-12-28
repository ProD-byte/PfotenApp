"""Eigene Word-Vorlagen mit Platzhaltern wie {Name} oder {Chipnummer}
und Sammel-PDFs (ein Dokument für viele Hunde in einer PDF-Datei)."""
from __future__ import annotations

import datetime as dt
import re
import shutil
from pathlib import Path

import docx
import pymupdf as fitz
from docx.shared import Cm
from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QFont, QTextDocument
from PySide6.QtWidgets import (QApplication, QButtonGroup, QComboBox, QDialog,
                               QDialogButtonBox, QFileDialog, QHBoxLayout,
                               QLabel, QListWidget, QListWidgetItem,
                               QMessageBox, QPlainTextEdit, QProgressDialog,
                               QPushButton, QRadioButton, QVBoxLayout)

from .gemeinsam import TEMP, im_explorer_zeigen

MUSTER = re.compile(r"\{([^{}\n]{1,60})\}")

# Zusätzliche Platzhalter, die nicht direkt Hunde-Felder sind
EXTRA = [
    ("Datum", "Heutiges Datum"),
    ("Status", "Aktueller Schritt im Vermittlungsablauf"),
    ("Foto", "Hauptfoto des Hundes (als Bild)"),
    ("Verein", "Vereinsname"),
    ("Verein Anschrift", "Anschrift des Vereins"),
    ("Verein Telefon", "Telefon des Vereins"),
    ("Verein E-Mail", "E-Mail des Vereins"),
    ("Verein Website", "Website des Vereins"),
    ("Verein Bank", "Bankverbindung"),
    ("Verein Vertreter", "Vertreten durch"),
]


def _norm(s: str) -> str:
    return re.sub(r"[^0-9a-zäöüß]", "", s.lower())


def _kurzlabel(label: str) -> str:
    """'Schulterhöhe (cm)' -> 'Schulterhöhe', '✔ Chip gesetzt' -> 'Chip gesetzt'."""
    return re.sub(r"\s*\(.*?\)", "", label.replace("✔ ", "")).strip()


def platzhalter_liste() -> list[tuple[str, str]]:
    """(Platzhalter, Erklärung) für die Anzeige."""
    from .hunde import ALLE_FELDER
    liste = [(_kurzlabel(l), l.replace("✔ ", "")) for _, l, _, _ in ALLE_FELDER]
    return liste + EXTRA


def werte_fuer(h: dict, verein: dict) -> dict[str, str]:
    """Normalisierter Platzhaltername -> Text."""
    from .hunde import ALLE_FELDER
    w: dict[str, str] = {}
    for k, label, typ, _ in ALLE_FELDER:
        v = h.get(k, "")
        text = ("ja" if v else "nein") if typ == "bool" else str(v or "")
        for name in (k, label, _kurzlabel(label)):
            w[_norm(name)] = text
    w[_norm("Chipnummer")] = str(h.get("chip", ""))
    w[_norm("Chip")] = str(h.get("chip", ""))
    w[_norm("Datum")] = w[_norm("Heute")] = dt.date.today().strftime("%d.%m.%Y")
    w[_norm("Status")] = str(h.get("status", ""))
    w[_norm("Verein")] = verein.get("name", "")
    for k, name in (("anschrift", "Anschrift"), ("telefon", "Telefon"), ("email", "E-Mail"),
                    ("web", "Website"), ("bank", "Bank"), ("vertreter", "Vertreter")):
        w[_norm("Verein " + name)] = verein.get(k, "")
    w[_norm("Verein Name")] = verein.get("name", "")
    return w


# --------------------------------------------------------------------------- #
# Ausfüllen
# --------------------------------------------------------------------------- #
def _alle_absaetze(d):
    def aus_bloecken(container):
        for p in container.paragraphs:
            yield p
        for t in container.tables:
            for zeile in t.rows:
                for zelle in zeile.cells:
                    yield from aus_bloecken(zelle)
    yield from aus_bloecken(d)
    for s in d.sections:
        for teil in (s.header, s.footer, s.first_page_header, s.first_page_footer):
            try:
                if not teil.is_linked_to_previous:
                    yield from aus_bloecken(teil)
            except Exception:
                pass


def _absatz_ersetzen(p, werte, foto: Path | None, unbekannt: set):
    """Ersetzt Platzhalter, auch wenn Word sie auf mehrere Läufe verteilt hat.
    Die Formatierung des ersten Zeichens des Platzhalters bleibt erhalten."""
    runs = p.runs
    if not runs or "{" not in p.text:
        return
    voll = "".join(r.text for r in runs)
    treffer = list(MUSTER.finditer(voll))
    for m in reversed(treffer):
        schl = _norm(m.group(1))
        ist_foto = schl == "foto"
        if not ist_foto and schl not in werte:
            unbekannt.add(m.group(1))
            continue
        neu = "" if ist_foto else werte[schl]
        # Lauf-Grenzen bestimmen
        pos, start_i, ende_i, start_off, ende_off = 0, None, None, 0, 0
        for i, r in enumerate(runs):
            l = len(r.text)
            if start_i is None and m.start() < pos + l:
                start_i, start_off = i, m.start() - pos
            if m.end() <= pos + l:
                ende_i, ende_off = i, m.end() - pos
                break
            pos += l
        if start_i is None or ende_i is None:
            continue
        erster, letzter = runs[start_i], runs[ende_i]
        rest = letzter.text[ende_off:]
        if start_i == ende_i:
            erster.text = erster.text[:start_off] + neu + rest
        else:
            erster.text = erster.text[:start_off] + neu
            for r in runs[start_i + 1:ende_i]:
                r.text = ""
            letzter.text = rest
        if ist_foto and foto and foto.exists():
            try:
                erster.add_picture(str(foto), width=Cm(8))
            except Exception:
                erster.text += "[Foto nicht lesbar]"
        # Zeilenumbrüche im Wert (z. B. Anschrift) sauber als Umbruch
        if "\n" in neu:
            teile = erster.text.split("\n")
            erster.text = teile[0]
            for t in teile[1:]:
                erster.add_break()
                erster.add_text(t)


def docx_ausfuellen(vorlage, ziel, werte: dict, foto: Path | None = None) -> set:
    """Füllt eine Word-Vorlage aus. Gibt unbekannte Platzhalter zurück."""
    d = docx.Document(vorlage if hasattr(vorlage, "read") else str(vorlage))
    unbekannt: set = set()
    for p in _alle_absaetze(d):
        _absatz_ersetzen(p, werte, foto, unbekannt)
    d.save(str(ziel))
    return unbekannt


def beispielvorlage(ziel: Path):
    """Legt eine Beispiel-Vorlage mit den wichtigsten Platzhaltern an."""
    d = docx.Document()
    d.add_paragraph("{Verein} · {Verein Anschrift} · {Verein Telefon}").runs[0].font.size = docx.shared.Pt(8)
    d.add_heading("Steckbrief: {Name}", 0)
    d.add_paragraph("{Foto}")
    t = d.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    for a, b in (("Geschlecht", "{Geschlecht}"), ("Geboren", "{Geboren}"), ("Rasse", "{Rasse}"),
                 ("Größe / Gewicht", "{Schulterhöhe} cm / {Gewicht} kg"), ("Kastriert", "{Kastriert}"),
                 ("Chipnummer", "{Chipnummer}"), ("Verträglich mit Hunden", "{Verträglich mit Hunden}"),
                 ("Verträglich mit Katzen", "{Verträglich mit Katzen}"), ("Schutzgebühr", "{Schutzgebühr} €")):
        z = t.add_row().cells
        z[0].text, z[1].text = a, b
    d.add_heading("Über mich", 2)
    d.add_paragraph("{Wesen / Beschreibung}")
    d.add_paragraph("Stand: {Datum}")
    d.add_paragraph()
    d.add_paragraph("Diese Vorlage dürft ihr frei in Word ändern. Alles in geschweiften Klammern wird "
                    "beim Ausfüllen durch die Daten des Hundes ersetzt. Welche Platzhalter es gibt, "
                    "zeigt die Pfoten App unter „Eigene Vorlage“ → „Platzhalter anzeigen“.").runs[0].italic = True
    d.save(str(ziel))


# --------------------------------------------------------------------------- #
# PDF-Erzeugung für einen Hund
# --------------------------------------------------------------------------- #
def html_zu_pdf(html: str, bilder: dict, ziel):
    from .docx_io import pdf_schreiben
    qdoc = QTextDocument()
    qdoc.setDefaultFont(QFont("Calibri", 11))
    qdoc.setHtml(html)
    for name, img in bilder.items():
        qdoc.addResource(QTextDocument.ImageResource, QUrl(name), img)
    qdoc.markContentsDirty(0, qdoc.characterCount())
    pdf_schreiben(qdoc, ziel, bilder=bilder)


def vorlage_zu_pdf(vorlage, ziel, werte, foto) -> set:
    from .docx_io import docx_zu_pdf
    tmp = TEMP / f"ausgefuellt_{abs(hash(str(ziel)))}.docx"
    unbekannt = docx_ausfuellen(vorlage, tmp, werte, foto)
    docx_zu_pdf(tmp, ziel)
    try:
        tmp.unlink()
    except OSError:
        pass
    return unbekannt


# --------------------------------------------------------------------------- #
# Dialoge
# --------------------------------------------------------------------------- #
class PlatzhalterDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Platzhalter für eigene Vorlagen")
        self.resize(560, 620)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Diese Platzhalter in eine Word-Datei schreiben – mit geschweiften Klammern.\n"
                             "Groß-/Kleinschreibung und Leerzeichen sind egal. Doppelklick kopiert den Platzhalter."))
        self.liste = QListWidget()
        for name, erkl in platzhalter_liste():
            it = QListWidgetItem(f"{{{name}}}    –  {erkl}")
            it.setData(Qt.UserRole, f"{{{name}}}")
            self.liste.addItem(it)
        self.liste.itemDoubleClicked.connect(self._kopieren)
        lay.addWidget(self.liste, 1)
        self.info = QLabel()
        lay.addWidget(self.info)
        bb = QDialogButtonBox(QDialogButtonBox.Close)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _kopieren(self, it):
        QApplication.clipboard().setText(it.data(Qt.UserRole))
        self.info.setText(f"Kopiert: {it.data(Qt.UserRole)} – jetzt in Word mit Strg+V einfügen.")


def vorlagen_ordner(hundebereich) -> Path:
    o = hundebereich._ordner() / "vorlagen"
    o.mkdir(parents=True, exist_ok=True)
    if not any(o.glob("*.docx")):
        beispielvorlage(o / "Beispiel-Steckbrief.docx")
    return o


class VorlagenDialog(QDialog):
    """Eigene Word-Vorlage für den gewählten Hund ausfüllen."""

    def __init__(self, hundebereich, parent=None):
        super().__init__(parent)
        self.hb = hundebereich
        self.ergebnis = None     # ("editor"|"datei", pfad)
        self.ordner = vorlagen_ordner(hundebereich)
        h = hundebereich._hund()
        self.setWindowTitle(f"Eigene Vorlage ausfüllen – {h.get('name') if h else ''}")
        self.resize(620, 440)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel(f"<b>Vorlagen</b> (Word-Dateien im Ordner <i>{self.ordner}</i>):"))
        zeile = QHBoxLayout()
        self.liste = QListWidget()
        self.liste.itemDoubleClicked.connect(lambda _: self._los("editor"))
        zeile.addWidget(self.liste, 1)
        kn = QVBoxLayout()
        for text, slot in (("Vorlage hinzufügen…", self._hinzu), ("In Word/Explorer zeigen", self._zeigen),
                           ("Entfernen", self._entfernen), ("Platzhalter anzeigen", lambda: PlatzhalterDialog(self).exec()),
                           ("Neue Beispielvorlage", self._beispiel)):
            b = QPushButton(text)
            b.clicked.connect(slot)
            kn.addWidget(b)
        kn.addStretch()
        zeile.addLayout(kn)
        lay.addLayout(zeile, 1)
        lay.addWidget(QLabel("Tipp: Eine Vorlage ist eine ganz normale Word-Datei mit Platzhaltern wie {Name}, "
                             "{Chipnummer} oder {Foto}."))
        unten = QHBoxLayout()
        unten.addStretch()
        for text, art in (("Im Editor öffnen", "editor"), ("Als PDF speichern…", "pdf"), ("Als Word speichern…", "docx")):
            b = QPushButton(text)
            b.setObjectName("primaer" if art == "pdf" else "")
            b.clicked.connect(lambda _=False, a=art: self._los(a))
            unten.addWidget(b)
        b = QPushButton("Schließen")
        b.clicked.connect(self.reject)
        unten.addWidget(b)
        lay.addLayout(unten)
        self._liste_neu()

    def _liste_neu(self, auswahl=None):
        self.liste.clear()
        for p in sorted(self.ordner.glob("*.docx")):
            if p.name.startswith("~$"):
                continue
            it = QListWidgetItem(p.stem)
            it.setData(Qt.UserRole, str(p))
            self.liste.addItem(it)
            if auswahl and p.name == auswahl:
                self.liste.setCurrentItem(it)
        if self.liste.currentRow() < 0 and self.liste.count():
            self.liste.setCurrentRow(0)

    def _gewaehlt(self):
        it = self.liste.currentItem()
        return Path(it.data(Qt.UserRole)) if it else None

    def _hinzu(self):
        pfade, _ = QFileDialog.getOpenFileNames(self, "Word-Vorlage hinzufügen", "", "Word (*.docx)")
        for p in pfade:
            shutil.copy2(p, self.ordner / Path(p).name)
        if pfade:
            self._liste_neu(Path(pfade[-1]).name)

    def _zeigen(self):
        p = self._gewaehlt()
        im_explorer_zeigen(p if p else self.ordner)

    def _entfernen(self):
        p = self._gewaehlt()
        if p and QMessageBox.question(self, "Entfernen", f"Vorlage „{p.stem}“ löschen?") == QMessageBox.Yes:
            p.unlink(missing_ok=True)
            self._liste_neu()

    def _beispiel(self):
        z = self.ordner / "Beispiel-Steckbrief.docx"
        n = 2
        while z.exists():
            z = self.ordner / f"Beispiel-Steckbrief {n}.docx"
            n += 1
        beispielvorlage(z)
        self._liste_neu(z.name)

    def _los(self, art):
        vorlage = self._gewaehlt()
        h = self.hb._hund()
        if not vorlage or not h:
            return
        from .hunde import vereinsdaten
        werte = werte_fuer(h, vereinsdaten())
        foto = self.hb.foto_pfad(h["fotos"][0]) if h.get("fotos") else None
        name = f"{vorlage.stem} – {h.get('name') or 'Hund'}"
        try:
            if art == "editor":
                ziel = TEMP / f"{name}.docx"
                unbekannt = docx_ausfuellen(vorlage, ziel, werte, foto)
            else:
                endung = ".pdf" if art == "pdf" else ".docx"
                pfad, _ = QFileDialog.getSaveFileName(self, "Speichern", str(self.hb._ordner() / (name + endung)),
                                                      "PDF (*.pdf)" if art == "pdf" else "Word (*.docx)")
                if not pfad:
                    return
                ziel = Path(pfad)
                if art == "pdf":
                    unbekannt = vorlage_zu_pdf(vorlage, ziel, werte, foto)
                else:
                    unbekannt = docx_ausfuellen(vorlage, ziel, werte, foto)
        except PermissionError:
            QMessageBox.critical(self, "Vorlage", "Datei ist schreibgeschützt oder in einem anderen Programm geöffnet.")
            return
        except Exception as ex:
            QMessageBox.critical(self, "Vorlage", f"Die Vorlage konnte nicht ausgefüllt werden:\n{ex}")
            return
        if unbekannt:
            QMessageBox.information(self, "Hinweis", "Diese Platzhalter wurden nicht erkannt und stehen noch "
                                    "im Dokument:\n\n" + "\n".join(f"{{{u}}}" for u in sorted(unbekannt)) +
                                    "\n\nUnter „Platzhalter anzeigen“ stehen alle gültigen Namen.")
        self.ergebnis = (art, ziel, name)
        self.accept()


class SammelDialog(QDialog):
    """Ein Dokument für viele Hunde – alles in einer PDF."""

    EINGEBAUT = [("Steckbrief (eingebaut)", "steckbrief"), ("Abgabevertrag (eingebaut)", "abgabevertrag"),
                 ("Schutzvertrag (eingebaut)", "vertrag"),
                 ("Selbstauskunft (eingebaut)", "selbstauskunft")]

    def __init__(self, hundebereich, parent=None):
        super().__init__(parent)
        self.hb = hundebereich
        self.setWindowTitle("Sammel-PDF erstellen")
        self.resize(520, 360)
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("<b>Welches Dokument?</b>"))
        self.art = QComboBox()
        for text, schl in self.EINGEBAUT:
            self.art.addItem(text, schl)
        for p in sorted(vorlagen_ordner(hundebereich).glob("*.docx")):
            if not p.name.startswith("~$"):
                self.art.addItem(f"Eigene Vorlage: {p.stem}", str(p))
        lay.addWidget(self.art)
        lay.addWidget(QLabel("<b>Für welche Hunde?</b>"))
        self.gruppe = QButtonGroup(self)
        angezeigt = [h for h in hundebereich.hunde if hundebereich._sichtbar(h)]
        offen = [h for h in hundebereich.hunde if h.get("status") not in ("Vermittelt", "Verstorben")]
        self.auswahlen = [
            (f"Alle links angezeigten Hunde ({len(angezeigt)}) – Suche/Filter wirken", angezeigt),
            (f"Alle offenen, noch nicht vermittelten Hunde ({len(offen)})", offen),
            (f"Alle Hunde ({len(hundebereich.hunde)})", list(hundebereich.hunde)),
        ]
        for i, (text, _) in enumerate(self.auswahlen):
            rb = QRadioButton(text)
            rb.setChecked(i == 0)
            self.gruppe.addButton(rb, i)
            lay.addWidget(rb)
        lay.addWidget(QLabel("Jeder Hund beginnt auf einer neuen Seite."))
        lay.addStretch()
        bb = QDialogButtonBox()
        b = bb.addButton("PDF erstellen…", QDialogButtonBox.AcceptRole)
        b.setObjectName("primaer")
        bb.addButton("Abbrechen", QDialogButtonBox.RejectRole)
        bb.accepted.connect(self._los)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)
        self.ziel = None

    def _los(self):
        hunde = self.auswahlen[self.gruppe.checkedId()][1]
        if not hunde:
            QMessageBox.information(self, "Sammel-PDF", "In dieser Auswahl sind keine Hunde.")
            return
        art = self.art.currentData()
        titel = self.art.currentText().replace(" (eingebaut)", "").replace("Eigene Vorlage: ", "")
        pfad, _ = QFileDialog.getSaveFileName(self, "Sammel-PDF speichern",
                                              str(self.hb._ordner() / f"{titel} – {len(hunde)} Hunde.pdf"), "PDF (*.pdf)")
        if not pfad:
            return
        fehler = erstelle_sammel_pdf(self.hb, hunde, art, Path(pfad), self)
        if fehler is None:
            return
        self.ziel = Path(pfad)
        text = f"Fertig: {len(hunde) - len(fehler)} Hunde in\n{pfad}"
        if fehler:
            text += "\n\nNicht geklappt bei:\n" + "\n".join(fehler)
        QMessageBox.information(self, "Sammel-PDF", text)
        self.accept()


def erstelle_sammel_pdf(hb, hunde, art, ziel: Path, parent=None):
    """Gibt Liste der fehlgeschlagenen Hunde zurück, None bei Abbruch."""
    from . import vorlagen
    from .hunde import vereinsdaten
    verein = vereinsdaten()
    gesamt = fitz.open()
    fehler = []
    fortschritt = QProgressDialog("PDF wird erstellt …", "Abbrechen", 0, len(hunde), parent)
    fortschritt.setWindowModality(Qt.WindowModal)
    fortschritt.setMinimumDuration(300)
    for i, h in enumerate(hunde):
        fortschritt.setValue(i)
        fortschritt.setLabelText(f"{h.get('name') or 'Hund'} ({i + 1} von {len(hunde)}) …")
        QApplication.processEvents()
        if fortschritt.wasCanceled():
            return None
        tmp = TEMP / f"sammel_{i}.pdf"
        try:
            if art in ("steckbrief", "vertrag", "selbstauskunft"):
                bilder, foto = hb._bild_fuer_dokument(h)
                html = {"steckbrief": lambda: vorlagen.steckbrief(h, verein, foto),
                        "vertrag": lambda: vorlagen.schutzvertrag(h, verein),
                        "selbstauskunft": lambda: vorlagen.selbstauskunft(h, verein)}[art]()
                html_zu_pdf(html, bilder if art == "steckbrief" else {}, tmp)
            elif art == "abgabevertrag":
                from . import abgabevertrag
                abgabevertrag.als_pdf(abgabevertrag.standardwerte(h), verein, tmp, formular=False)
            else:
                foto = hb.foto_pfad(h["fotos"][0]) if h.get("fotos") else None
                vorlage_zu_pdf(art, tmp, werte_fuer(h, verein), foto)
            with fitz.open(tmp) as einzel:
                gesamt.insert_pdf(einzel)
        except Exception as ex:
            fehler.append(f"{h.get('name')}: {ex}")
        finally:
            tmp.unlink(missing_ok=True)
    fortschritt.setValue(len(hunde))
    if len(gesamt) == 0:
        QMessageBox.critical(parent, "Sammel-PDF", "Es konnte keine Seite erstellt werden.\n" + "\n".join(fehler))
        return None
    gesamt.set_metadata({"title": ziel.stem, "creator": "Pfoten App"})
    try:
        gesamt.save(str(ziel), garbage=3, deflate=True)
    except Exception as ex:
        QMessageBox.critical(parent, "Sammel-PDF", f"Speichern fehlgeschlagen (Datei geöffnet?):\n{ex}")
        return None
    return fehler
