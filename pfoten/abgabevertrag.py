"""Fest eingebauter Abgabevertrag des Vereins: ausfüllen als PDF (Original-Layout) oder Word.

Unterschrift, unterzeichnende Person und Steuernummer sind bewusst NICHT eingebaut, weil App und
Quellcode öffentlich sind. Sie werden einmalig auf dem PC hinterlegt (Vereinsdaten) und dann eingesetzt.
Die Vorlagen in pfoten/vertraege erzeugt werkzeuge/abgabevertrag_bauen.py aus der Word-Datei des Vereins.
"""
from __future__ import annotations

import io
import json
import os
import re
from pathlib import Path

import docx
import pymupdf as fitz
from docx.oxml.ns import qn
from PIL import Image
from PySide6.QtCore import QSettings
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog, QFileDialog,
                               QFormLayout, QHBoxLayout, QLabel, QLineEdit,
                               QMessageBox, QPlainTextEdit, QPushButton,
                               QScrollArea, QVBoxLayout, QWidget)

from . import gemeinsam

ORDNER = Path(__file__).resolve().parent / "vertraege"
UNTERSCHRIFT = gemeinsam.DATEN / "verein" / "unterschrift.png"
LUECKE = " " * 31
IM_TEXT = ("gebuehrbasis", "gebuehrerweitert", "probebis")
EIGEN_BREITE = 488          # etwas schmaler als die Linie, damit auch Word gleich umbricht
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"

GEBUEHR_ARTEN = [("", "(noch offen)"), ("basis", "Basisschutzgebühr"),
                 ("erweitert", "Erweitertes Sicherheits- und Vorbereitungskonzept")]
# Angaben, die nur der Vertrag braucht; sie werden beim Hund mitgespeichert
NUR_VERTRAG = ("geburt", "tierart", "eigen", "gebuehr_art", "pass", "sonstiges", "probebis",
               "ortdatum", "ortdatumverein")


class ZuLang(ValueError):
    """Ein Text passt nicht in das Feld des Vertrags."""


# --------------------------------------------------------------------------- #
# Daten
# --------------------------------------------------------------------------- #
def anschrift_teilen(text: str) -> tuple[str, str]:
    """'Musterweg 1, 12345 Ort' (oder mehrzeilig) -> ('Musterweg 1', '12345 Ort')."""
    teile = [t.strip() for t in re.split(r"[\n,;]+", text or "") if t.strip()]
    if not teile:
        return "", ""
    for i, t in enumerate(teile):
        if re.match(r"(?:[A-Z]{1,2}-)?\d{4,5}\s+\D", t):
            return ", ".join(teile[:i]), ", ".join(teile[i:])
    m = re.match(r"(.+?)\s+((?:[A-Z]{1,2}-)?\d{5}\s+\D.*)$", " ".join(teile))
    if m:
        return m.group(1), m.group(2)
    return (teile[0], ", ".join(teile[1:]))


def standardwerte(h: dict) -> dict:
    """Vertragsdaten aus den Hundedaten; bereits gespeicherte Vertragsangaben haben Vorrang."""
    strasse, ort = anschrift_teilen(h.get("int_adresse", ""))
    w = {
        "name": h.get("int_name", ""), "strasse": strasse, "ort": ort, "geburt": "", "email": h.get("int_email", ""),
        "tierart": "Hund", "tiername": h.get("name", ""), "geschlecht": h.get("geschlecht", ""),
        "tiergeburt": h.get("geburt", ""), "rasse": h.get("rasse", ""),
        "kastriert": "ja" if h.get("kastriert") else "nein", "chip": h.get("chip", ""),
        "eigen": h.get("gesundheit", ""), "gebuehr_art": "", "gebuehr": h.get("schutzgebuehr", ""),
        "pass": True, "sonstiges": "", "probebis": "", "ortdatum": "", "ortdatumverein": "",
        "unterschreiben": True,
    }
    w.update({k: v for k, v in (h.get("abgabevertrag") or {}).items() if k in NUR_VERTRAG})
    return w


def _schriftdatei(fett=False) -> str:
    ordner = Path(os.environ.get("WINDIR", r"C:\Windows")) / "Fonts"
    for n in ("calibrib.ttf", "arialbd.ttf") if fett else ("calibri.ttf", "arial.ttf"):
        if (ordner / n).exists():
            return str(ordner / n)
    raise FileNotFoundError("Weder Calibri noch Arial gefunden.")


def _umbrechen(text, schrift, groesse, breite) -> list[str]:
    zeilen, akt = [], ""
    for absatz in text.splitlines():
        for wort in absatz.split():
            neu = f"{akt} {wort}".strip()
            if akt and schrift.text_length(neu, groesse) > breite:
                zeilen.append(akt)
                akt = wort
            else:
                akt = neu
        if akt:
            zeilen.append(akt)
        akt = ""
    return zeilen


def _eigenschaften(text, schrift) -> tuple[list[str], float]:
    """Text auf die drei Zeilen des Vertrags verteilen, bei Bedarf kleiner."""
    groesse = 10.0
    while groesse >= 7:
        z = _umbrechen(text, schrift, groesse, EIGEN_BREITE)
        if len(z) <= 3 and all(schrift.text_length(t, groesse) <= EIGEN_BREITE for t in z):
            return z + [""] * (3 - len(z)), groesse
        groesse -= 0.5
    raise ZuLang("„Gesundheit / besondere Eigenschaften“ ist zu lang für die drei Zeilen im Vertrag. "
                 "Bitte den Text kürzen.")


def _felder(w: dict, verein: dict, schrift) -> tuple[dict, dict, float]:
    """-> (Feldtexte, Haken, Schriftgröße der Eigenschaften)"""
    zeilen, groesse = _eigenschaften(w.get("eigen", ""), schrift)
    gebuehr = re.sub(r"\s*(€|euro)\s*$", "", str(w.get("gebuehr", "")).strip(), flags=re.I)
    art = w.get("gebuehr_art", "")
    f = {k: str(w.get(k, "") or "").strip() for k in (
        "name", "strasse", "ort", "geburt", "email", "tierart", "tiername", "geschlecht", "tiergeburt", "rasse",
        "kastriert", "chip", "sonstiges", "probebis", "ortdatum", "ortdatumverein")}
    f.update(eigen1=zeilen[0], eigen2=zeilen[1], eigen3=zeilen[2],
             gebuehrbasis=gebuehr if art == "basis" else "",
             gebuehrerweitert=gebuehr if art == "erweitert" else "",
             unterschriftname=f["name"], steuernummer=verein.get("steuernummer", "") or "",
             unterzeichner=verein.get("unterzeichner", "") or "")
    haken = {"basis": art == "basis", "erweitert": art == "erweitert", "pass": bool(w.get("pass")),
             "sonstiges": bool(f["sonstiges"])}
    return f, haken, groesse


def _unterschrift(w) -> Path | None:
    return UNTERSCHRIFT if w.get("unterschreiben", True) and UNTERSCHRIFT.exists() else None


# --------------------------------------------------------------------------- #
# Ausfüllen
# --------------------------------------------------------------------------- #
def als_pdf(w: dict, verein: dict, ziel, formular=True):
    """Vertrag im Original-Layout. Leere Felder bleiben am PC ausfüllbar (formular=True)."""
    datei = _schriftdatei()
    schrift = normal = fitz.Font(fontfile=datei)
    datei_fett = _schriftdatei(fett=True)
    fett = fitz.Font(fontfile=datei_fett)
    felder, haken, eigen_groesse = _felder(w, verein, schrift)
    pos = json.loads((ORDNER / "abgabevertrag.json").read_text(encoding="utf-8"))
    with fitz.open(ORDNER / "abgabevertrag.pdf") as d:
        leer = []
        for schl, p in pos["felder"].items():
            text, seite = felder[schl], d[p["seite"]]
            if not text:
                if schl != "unterzeichner":
                    leer.append((schl, p))
                continue
            ist_fett = schl in ("name", "tiername")                # wie im Original
            schrift = fett if ist_fett else normal
            g = eigen_groesse if schl.startswith("eigen") else p["groesse"]
            while g > 5.5 and schrift.text_length(text, g) > p["breite"]:
                g -= 0.25
            if schrift.text_length(text, g) > p["breite"]:
                raise ZuLang(f"„{text[:60]}…“ ist zu lang für das Feld im Vertrag.")
            x = p["x"]
            if schl == "unterzeichner":                       # steht mittig unter der Unterschrift
                r = pos["unterschrift"]["rect"]
                x = (r[0] + r[2] - schrift.text_length(text, g)) / 2
            seite.insert_text((x, p["y"]), text, fontsize=g, fontname="fett" if ist_fett else "normal",
                              fontfile=datei_fett if ist_fett else datei)
        for schl, an in haken.items():
            if an:
                p = pos["haken"][schl]
                r = fitz.Rect(p["rect"])
                r = fitz.Rect(r.x0 + 2.2, r.y0 + 2.2, r.x1 - 2.2, r.y1 - 2.2)
                for a, b in ((r.tl, r.br), (r.bl, r.tr)):
                    d[p["seite"]].draw_line(a, b, width=0.9)
        bild = _unterschrift(w)
        if bild:
            p = pos["unterschrift"]
            d[p["seite"]].insert_image(fitz.Rect(p["rect"]), filename=str(bild), keep_proportion=True)
        d.subset_fonts()
        if formular:
            for schl, p in leer:
                wd = fitz.Widget()
                wd.field_type = fitz.PDF_WIDGET_TYPE_TEXT
                wd.field_name = schl
                wd.rect = fitz.Rect(p["x"], p["y"] - 10, p["x"] + p["breite"], p["y"] + 3)
                wd.text_fontsize = 9
                d[p["seite"]].add_widget(wd)
        d.set_metadata({"title": f"Abgabevertrag {felder['tiername']}".strip(), "creator": "Pfoten App"})
        d.save(str(ziel), garbage=3, deflate=True)


def als_word(w: dict, verein: dict, ziel):
    from .eigene_vorlagen import docx_ausfuellen
    felder, haken, _ = _felder(w, verein, fitz.Font(fontfile=_schriftdatei()))
    for k in IM_TEXT:
        felder[k] = f" {felder[k]} " if felder[k] else LUECKE
    puffer = io.BytesIO()
    d = docx.Document(str(ORDNER / "abgabevertrag.docx"))
    for sdt, schl in zip(d.element.body.iter(qn("w:sdt")), ("basis", "erweitert", "pass", "sonstiges")):
        if haken[schl]:
            sdt.find(".//" + W14 + "checked").set(W14 + "val", "1")
            for t in sdt.iter(qn("w:t")):
                t.text = "☒"
    bild = _unterschrift(w)
    if bild:
        blip = d.element.body.xpath(".//a:blip")[0]
        teil = d.part.related_parts[blip.get(qn("r:embed"))]
        with Image.open(io.BytesIO(teil.blob)) as platz, Image.open(bild) as u:
            # auf das Seitenverhältnis des Platzhalters bringen, damit nichts verzerrt
            u = u.convert("RGBA")
            v = platz.width / platz.height
            b, h = max(u.width, round(u.height * v)), max(u.height, round(u.width / v))
            flaeche = Image.new("RGBA", (b, h), (255, 255, 255, 0))
            flaeche.paste(u, ((b - u.width) // 2, (h - u.height) // 2))
            aus = io.BytesIO()
            flaeche.save(aus, "PNG")
        teil._blob = aus.getvalue()
    d.save(puffer)
    puffer.seek(0)
    docx_ausfuellen(puffer, ziel, felder)


# --------------------------------------------------------------------------- #
# Unterschrift hinterlegen
# --------------------------------------------------------------------------- #
def unterschrift_uebernehmen(quelle) -> dict:
    """Unterschrift aus einem Bild oder aus dem Original-Vertrag (Word) lokal speichern.
    Beim Word-Vertrag kommen Steuernummer und unterzeichnende Person als Rückgabe mit."""
    quelle, daten = Path(quelle), {}
    if quelle.suffix.lower() == ".docx":
        d = docx.Document(str(quelle))
        blips = d.element.body.xpath(".//a:blip")
        if not blips:
            raise ValueError("In dieser Word-Datei ist keine Unterschrift (Bild) enthalten.")
        inhalt = d.part.related_parts[blips[-1].get(qn("r:embed"))].blob
        texte = ["".join(t.text or "" for t in p.iter(qn("w:t"))).strip() for p in d.element.body.iter(qn("w:p"))]
        for i, t in enumerate(texte):
            if t == "Steuernummer":
                daten["steuernummer"] = next((x for x in texte[i + 1:i + 6] if re.fullmatch(r"[\d/ ]{8,}", x)), "")
            elif t.endswith("(Vorstand)"):
                daten["unterzeichner"] = t
    else:
        inhalt = quelle.read_bytes()
    with Image.open(io.BytesIO(inhalt)) as im:
        im = im.convert("RGBA")
        im.thumbnail((1600, 1600))
        if im.getextrema()[3][1] == 0:
            raise ValueError("Das Bild ist leer (ganz durchsichtig).")
        UNTERSCHRIFT.parent.mkdir(parents=True, exist_ok=True)
        im.save(UNTERSCHRIFT, "PNG")
    return {k: v for k, v in daten.items() if v}


def unterschrift_waehlen(parent) -> dict | None:
    """Dateiauswahl; gibt gefundene Vereinsdaten zurück, None bei Abbruch oder Fehler."""
    pfad, _ = QFileDialog.getOpenFileName(parent, "Unterschrift übernehmen – Bild oder Original-Vertrag (Word)", "",
                                          "Vertrag oder Bild (*.docx *.png *.jpg *.jpeg)")
    if not pfad:
        return None
    try:
        daten = unterschrift_uebernehmen(pfad)
    except Exception as ex:
        QMessageBox.critical(parent, "Unterschrift", f"Die Unterschrift konnte nicht übernommen werden:\n{ex}")
        return None
    s = QSettings(gemeinsam.ORG_NAME, gemeinsam.APP_NAME)
    for k, v in daten.items():
        s.setValue(f"verein/{k}", v)
    return daten


# --------------------------------------------------------------------------- #
# Dialog
# --------------------------------------------------------------------------- #
class AbgabevertragDialog(QDialog):
    ZEILEN = [
        ("Adoptant", [("name", "Vor- und Nachname"), ("strasse", "Straße und Hausnummer"),
                      ("ort", "Postleitzahl und Ort"), ("geburt", "Geburtsdatum"), ("email", "E-Mail")]),
        ("Tier", [("tierart", "Art des Tieres"), ("tiername", "Name"), ("geschlecht", "Geschlecht"),
                  ("tiergeburt", "Geburtsdatum/Alter"), ("rasse", "Rasse"), ("kastriert", "Kastriert (ja/nein)"),
                  ("chip", "Chip-Nummer"), ("eigen", "Gesundheit / besondere Eigenschaften")]),
        ("Vereinbarung", [("gebuehr_art", "Art der Schutzgebühr"), ("gebuehr", "Schutzgebühr (€)"),
                          ("pass", ""), ("sonstiges", "Sonstige Dokumente"), ("probebis", "Probewohnen bis"),
                          ("ortdatum", "Ort, Datum (Adoptant)"), ("ortdatumverein", "Ort, Datum (Verein)")]),
    ]

    def __init__(self, hundebereich, parent=None):
        super().__init__(parent)
        self.hb, self.h, self.ergebnis = hundebereich, hundebereich._hund(), None
        self.setWindowTitle(f"Abgabevertrag – {self.h.get('name') or 'Hund'}")
        self.resize(640, 760)
        lay = QVBoxLayout(self)
        hinweis = QLabel("Die Angaben kommen aus den Hundedaten. Änderungen an Name, Anschrift usw. gelten hier nur "
                         "für den Vertrag. Leere Felder bleiben im Vertrag frei und lassen sich in der PDF ausfüllen.")
        hinweis.setWordWrap(True)
        lay.addWidget(hinweis)
        innen = QWidget()
        form = QFormLayout(innen)
        werte = standardwerte(self.h)
        self.felder = {}
        for titel, zeilen in self.ZEILEN:
            form.addRow(QLabel(f"<b>{titel}</b>"))
            for schl, label in zeilen:
                if schl == "gebuehr_art":
                    e = QComboBox()
                    for k, t in GEBUEHR_ARTEN:
                        e.addItem(t, k)
                    e.setCurrentIndex(max(e.findData(werte[schl]), 0))
                elif schl == "pass":
                    e = QCheckBox("EU-Heimtierausweis wird ausgehändigt")
                    e.setChecked(bool(werte[schl]))
                elif schl == "eigen":
                    e = QPlainTextEdit(werte[schl])
                    e.setFixedHeight(70)
                else:
                    e = QLineEdit(str(werte[schl]))
                self.felder[schl] = e
                form.addRow(label, e)
        rolle = QScrollArea()
        rolle.setWidgetResizable(True)
        rolle.setWidget(innen)
        lay.addWidget(rolle, 1)

        zeile = QHBoxLayout()
        self.unterschreiben = QCheckBox("Unterschrift des Vereins einsetzen")
        zeile.addWidget(self.unterschreiben, 1)
        b = QPushButton("Unterschrift hinterlegen…")
        b.setToolTip("Bild der Unterschrift oder den Original-Vertrag (Word) auswählen.\n"
                     "Sie bleibt nur auf diesem PC.")
        b.clicked.connect(self._hinterlegen)
        zeile.addWidget(b)
        lay.addLayout(zeile)
        self.u_hinweis = QLabel()
        self.u_hinweis.setWordWrap(True)
        lay.addWidget(self.u_hinweis)
        self._unterschrift_zeigen()

        unten = QHBoxLayout()
        unten.addStretch()
        for text, art in (("Als PDF speichern…", "pdf"), ("Als Word speichern…", "docx")):
            b = QPushButton(text)
            b.setObjectName("primaer" if art == "pdf" else "")
            b.clicked.connect(lambda _=False, a=art: self._los(a))
            unten.addWidget(b)
        b = QPushButton("Abbrechen")
        b.clicked.connect(self.reject)
        unten.addWidget(b)
        lay.addLayout(unten)

    def _unterschrift_zeigen(self):
        da = UNTERSCHRIFT.exists()
        self.unterschreiben.setEnabled(da)
        self.unterschreiben.setChecked(da)
        self.u_hinweis.setVisible(not da)
        self.u_hinweis.setText("Noch keine Unterschrift hinterlegt. Einmalig den Original-Vertrag (Word) auswählen, "
                               "dann kommen Unterschrift, Name und Steuernummer automatisch mit.")

    def _hinterlegen(self):
        if unterschrift_waehlen(self) is not None:
            self._unterschrift_zeigen()

    def werte(self) -> dict:
        w = {}
        for k, e in self.felder.items():
            if isinstance(e, QComboBox):
                w[k] = e.currentData()
            elif isinstance(e, QCheckBox):
                w[k] = e.isChecked()
            elif isinstance(e, QPlainTextEdit):
                w[k] = e.toPlainText().strip()
            else:
                w[k] = e.text().strip()
        w["unterschreiben"] = self.unterschreiben.isChecked()
        return w

    def _los(self, art):
        from .hunde import vereinsdaten
        w = self.werte()
        if w["gebuehr"] and not w["gebuehr_art"]:
            QMessageBox.information(self, "Abgabevertrag", "Bitte noch die Art der Schutzgebühr wählen, damit der "
                                    "Betrag an der richtigen Stelle steht.")
            self.felder["gebuehr_art"].setFocus()
            return
        name = re.sub(r'[\\/:*?"<>|]', "_", w["tiername"] or "Hund")
        pfad, _ = QFileDialog.getSaveFileName(self, "Abgabevertrag speichern",
                                              str(self.hb._ordner() / f"Abgabevertrag {name}.{art}"),
                                              "PDF (*.pdf)" if art == "pdf" else "Word (*.docx)")
        if not pfad:
            return
        try:
            (als_pdf if art == "pdf" else als_word)(w, vereinsdaten(), pfad)
        except ZuLang as ex:
            QMessageBox.warning(self, "Abgabevertrag", str(ex))
            return
        except Exception as ex:
            QMessageBox.critical(self, "Abgabevertrag", "Der Vertrag konnte nicht gespeichert werden "
                                 f"(Datei noch geöffnet?):\n{ex}")
            return
        merken = {k: w[k] for k in NUR_VERTRAG}
        if merken != self.h.get("abgabevertrag"):
            self.hb._vorher()
            self.h["abgabevertrag"] = merken
        self.ergebnis = Path(pfad)
        self.accept()
