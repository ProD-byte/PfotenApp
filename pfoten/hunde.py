"""Hunde-Verwaltung mit Vermittlungsablauf (Rumänien → Deutschland)."""
from __future__ import annotations

import copy
import datetime as dt
import json
import shutil
import uuid
from pathlib import Path

from PySide6.QtCore import QPointF, QRectF, QSettings, QSize, Qt, Signal
from PySide6.QtGui import (QAction, QBrush, QColor, QFont, QIcon, QImage,
                           QPainter, QPen, QPixmap)
from PySide6.QtWidgets import (QCheckBox, QComboBox, QDialog,
                               QDialogButtonBox, QFileDialog, QFormLayout,
                               QFrame, QGridLayout, QGroupBox, QHBoxLayout,
                               QInputDialog, QLabel, QLineEdit, QListWidget,
                               QListWidgetItem, QMenu, QMessageBox, QPlainTextEdit,
                               QPushButton, QScrollArea, QSplitter, QTabWidget,
                               QVBoxLayout, QWidget)

from . import design, vorlagen
from .gemeinsam import (BILD_ENDUNGEN, BILD_FILTER, DATEN, FARBE, ORG_NAME,
                        APP_NAME, Verlauf, drucke_html, pfoten_pixmap)

# --------------------------------------------------------------------------- #
# Ablauf und Felder
# --------------------------------------------------------------------------- #
ABLAUF = [
    ("Aufgenommen", "Hund im Shelter/bei der Partnerin in Rumänien aufgenommen. Stammdaten, Fotos und Herkunft eintragen."),
    ("Online", "Steckbrief erstellen und veröffentlichen (Website, Social Media, Tierportale)."),
    ("Anfrage", "Interessent hat sich gemeldet. Kontaktdaten unter „Vermittlung“ eintragen, Selbstauskunft schicken."),
    ("Selbstauskunft", "Ausgefüllte Selbstauskunft liegt vor. Prüfen und Vorkontrolle organisieren."),
    ("Vorkontrolle", "Vorkontrolle beim Interessenten durchführen und Ergebnis eintragen."),
    ("Reserviert", "Hund ist für den Interessenten reserviert. Schutzvertrag vorbereiten."),
    ("Schutzvertrag", "Schutzvertrag unterschrieben, Schutzgebühr bezahlt? Häkchen setzen."),
    ("Ausreise", "Ausreise vorbereiten: Chip, Tollwutimpfung (mind. 21 Tage vorher), EU-Heimtierausweis, "
                 "Mittelmeercheck, Entwurmung, TRACES-Meldung, Transport buchen."),
    ("Transport", "Hund ist unterwegs. Transportdatum, Transporteur und Übergabeort eintragen."),
    ("Übergabe", "Hund ist angekommen und an Adoptanten bzw. Pflegestelle übergeben."),
    ("Nachkontrolle", "Nachkontrolle nach einigen Wochen durchführen und dokumentieren."),
    ("Vermittelt", "Vermittlung abgeschlossen. 🐾"),
]
SCHRITTE = [a[0] for a in ABLAUF]
SONDERSTATUS = ["Auf Pflegestelle (DE)", "Pausiert", "Zurückgegeben", "Verstorben"]
ALLE_STATUS = SCHRITTE + SONDERSTATUS

JA_NEIN = ["", "ja", "nein", "teilweise", "unbekannt"]

# (schlüssel, beschriftung, typ, optionen)
FELDER = {
    "Stammdaten": [
        ("name", "Name", "text", None),
        ("name_ro", "Name in Rumänien", "text", None),
        ("geschlecht", "Geschlecht", "auswahl", ["", "Rüde", "Hündin"]),
        ("geburt", "Geboren (ca.)", "datum", None),
        ("rasse", "Rasse / Mix", "text", None),
        ("farbe", "Farbe", "text", None),
        ("groesse", "Schulterhöhe (cm)", "text", None),
        ("gewicht", "Gewicht (kg)", "text", None),
        ("kastriert", "Kastriert", "bool", None),
        ("herkunft", "Herkunft (Ort/Shelter in RO)", "text", None),
        ("kontakt_ro", "Ansprechpartner vor Ort", "text", None),
        ("aufnahme", "Aufgenommen am", "datum", None),
        ("vt_hunde", "Verträglich mit Hunden", "auswahl", JA_NEIN),
        ("vt_katzen", "Verträglich mit Katzen", "auswahl", JA_NEIN),
        ("vt_kinder", "Verträglich mit Kindern", "auswahl", JA_NEIN),
        ("schutzgebuehr", "Schutzgebühr (€)", "text", None),
        ("beschreibung", "Wesen / Beschreibung", "lang", None),
    ],
    "Gesundheit & Ausreise": [
        ("chip", "Chipnummer", "text", None),
        ("pass", "EU-Heimtierausweis Nr.", "text", None),
        ("tollwut", "Tollwutimpfung am", "datum", None),
        ("impfung", "Grundimmunisierung am", "datum", None),
        ("entwurmung", "Entwurmung/Parasiten am", "datum", None),
        ("mmk_datum", "Mittelmeercheck am", "datum", None),
        ("mmk_ergebnis", "Mittelmeercheck Ergebnis", "auswahl", ["", "negativ", "positiv", "ausstehend"]),
        ("traces", "TRACES-Nummer", "text", None),
        ("ck_chip", "✔ Chip gesetzt", "bool", None),
        ("ck_tollwut", "✔ Tollwut (≥ 21 Tage vor Ausreise)", "bool", None),
        ("ck_pass", "✔ EU-Heimtierausweis vorhanden", "bool", None),
        ("ck_mmk", "✔ Mittelmeercheck gemacht", "bool", None),
        ("ck_entwurmt", "✔ Entwurmt / Parasitenschutz", "bool", None),
        ("ck_traces", "✔ TRACES gemeldet", "bool", None),
        ("ck_transport", "✔ Transport gebucht", "bool", None),
        ("gesundheit", "Gesundheit / Besonderheiten", "lang", None),
    ],
    "Vermittlung": [
        ("int_name", "Interessent/Adoptant", "text", None),
        ("int_adresse", "Anschrift", "lang_kurz", None),
        ("int_telefon", "Telefon", "text", None),
        ("int_email", "E-Mail", "text", None),
        ("sa_datum", "Selbstauskunft erhalten am", "datum", None),
        ("vk_datum", "Vorkontrolle am", "datum", None),
        ("vk_person", "Vorkontrolle durch", "text", None),
        ("vk_ergebnis", "Ergebnis Vorkontrolle", "auswahl", ["", "positiv", "negativ", "offen"]),
        ("vertrag_datum", "Schutzvertrag vom", "datum", None),
        ("bezahlt", "Schutzgebühr bezahlt", "bool", None),
        ("pflegestelle", "Pflegestelle (falls)", "text", None),
        ("transport_datum", "Transport am", "datum", None),
        ("transporteur", "Transporteur", "text", None),
        ("uebergabe_ort", "Übergabeort", "text", None),
        ("nk_datum", "Nachkontrolle am", "datum", None),
        ("nk_ergebnis", "Ergebnis Nachkontrolle", "text", None),
    ],
    "Notizen": [
        ("notizen", "Notizen", "lang", None),
    ],
}
ALLE_FELDER = [f for gruppe in FELDER.values() for f in gruppe]


def heute() -> str:
    return dt.date.today().strftime("%d.%m.%Y")


def neuer_hund(name="Neuer Hund") -> dict:
    h = {k: (False if t == "bool" else "") for k, _, t, _ in ALLE_FELDER}
    h.update(id=uuid.uuid4().hex[:12], name=name, status=SCHRITTE[0], fotos=[],
             verlauf=[{"datum": heute(), "text": "Angelegt"}], aufnahme=heute())
    return h


# --------------------------------------------------------------------------- #
# Ablauf-Anzeige
# --------------------------------------------------------------------------- #
class AblaufLeiste(QWidget):
    schritt_geklickt = Signal(int)

    def __init__(self):
        super().__init__()
        self.aktuell = -1
        self.setFixedHeight(94)
        self.setMouseTracking(True)
        self.setCursor(Qt.PointingHandCursor)

    def setze(self, status):
        self.aktuell = SCHRITTE.index(status) if status in SCHRITTE else -1
        self.update()

    def _punkte(self):
        n = len(SCHRITTE)
        rand = 42
        breite = max(self.width() - 2 * rand, 10)
        return [rand + breite * i / (n - 1) for i in range(n)]

    def paintEvent(self, _):
        """Der Vermittlungsweg als Pfotenspur: grün = geschafft, orange = hier sind wir."""
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        xs = self._punkte()
        abstand = xs[1] - xs[0]
        f = QFont(self.font())
        for i, (x, name) in enumerate(zip(xs, SCHRITTE)):
            hier = i == self.aktuell
            y = 26 + (-7 if i % 2 else 7)
            if hier:
                p.setPen(Qt.NoPen)
                p.setBrush(QColor(design.PFIRSICH))
                p.drawEllipse(QRectF(x - 24, y - 24, 48, 48))
            farbe = design.WIESE if i < self.aktuell else FARBE if hier else "#DCD1C0"
            design.pfote(p, QPointF(x, y), 36 if hier else 28, 84 if i % 2 else 96, farbe)
            f.setPointSizeF(8.5 if hier else 8)
            f.setBold(hier)
            p.setFont(f)
            p.setPen(QColor(design.TEXT if hier else design.GEDAEMPFT))
            p.drawText(QRectF(x - 55, 75 if abstand < 84 and not i % 2 else 58, 110, 18), Qt.AlignHCenter | Qt.AlignTop, name)
        p.end()

    def mousePressEvent(self, e):
        xs = self._punkte()
        x = e.position().x()
        i = min(range(len(xs)), key=lambda k: abs(xs[k] - x))
        if abs(xs[i] - x) < 30:
            self.schritt_geklickt.emit(i)

    def mouseMoveEvent(self, e):
        xs = self._punkte()
        x = e.position().x()
        i = min(range(len(xs)), key=lambda k: abs(xs[k] - x))
        self.setToolTip(f"{i + 1}. {ABLAUF[i][0]}: {ABLAUF[i][1]}" if abs(xs[i] - x) < 30 else "")


# --------------------------------------------------------------------------- #
# Vereinsdaten
# --------------------------------------------------------------------------- #
VEREIN_FELDER = [("name", "Vereinsname"), ("anschrift", "Anschrift"), ("telefon", "Telefon"),
                 ("email", "E-Mail"), ("web", "Website"), ("bank", "Bankverbindung (IBAN)"),
                 ("vertreter", "Vertreten durch"), ("steuernummer", "Steuernummer"),
                 ("unterzeichner", "Vertrag unterzeichnet von")]


def vereinsdaten() -> dict:
    s = QSettings(ORG_NAME, APP_NAME)
    return {k: s.value(f"verein/{k}", "") for k, _ in VEREIN_FELDER}


class VereinDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Vereinsdaten (für Verträge und Steckbriefe)")
        lay = QFormLayout(self)
        self.felder = {}
        werte = vereinsdaten()
        for k, label in VEREIN_FELDER:
            e = QLineEdit(werte.get(k, ""))
            e.setMinimumWidth(380)
            self.felder[k] = e
            lay.addRow(label, e)
        b = QPushButton("Aus Bild oder Original-Vertrag (Word) übernehmen…")
        b.setToolTip("Die Unterschrift bleibt nur auf diesem PC.")
        b.clicked.connect(self._unterschrift)
        lay.addRow("Unterschrift", b)
        bb = QDialogButtonBox(QDialogButtonBox.Save | QDialogButtonBox.Cancel)
        bb.accepted.connect(self._speichern)
        bb.rejected.connect(self.reject)
        lay.addRow(bb)

    def _unterschrift(self):
        from .abgabevertrag import unterschrift_waehlen
        daten = unterschrift_waehlen(self)
        if daten is not None:
            for k, v in daten.items():
                self.felder[k].setText(v)
            QMessageBox.information(self, "Unterschrift", "Die Unterschrift ist hinterlegt.")

    def _speichern(self):
        s = QSettings(ORG_NAME, APP_NAME)
        for k, e in self.felder.items():
            s.setValue(f"verein/{k}", e.text().strip())
        self.accept()


# --------------------------------------------------------------------------- #
# Fotos
# --------------------------------------------------------------------------- #
FOTO_BREITE, FOTO_HOEHE = 1200, 900          # einheitliches Format 4:3 (Querformat)
FOTO_VERHAELTNIS = FOTO_BREITE / FOTO_HOEHE


def _bild_laden(quelle):
    """Bild öffnen, nach EXIF drehen (Handyfotos), Transparenz auf Weiß."""
    from PIL import Image, ImageOps
    with Image.open(quelle) as roh:
        im = ImageOps.exif_transpose(roh)
        if im.mode not in ("RGB", "L"):
            hg = Image.new("RGB", im.size, "white")
            hg.paste(im, mask=im.convert("RGBA").split()[-1])
            im = hg
        return im.convert("RGB")


def automatischer_zuschnitt(breite: int, hoehe: int) -> tuple[int, int, int, int]:
    """Größtmöglicher 4:3-Ausschnitt. Bei Hochformat etwas oberhalb der Mitte,
    weil Kopf und Gesicht des Hundes meist dort sind."""
    if breite / hoehe > FOTO_VERHAELTNIS:          # zu breit -> links/rechts abschneiden
        b = round(hoehe * FOTO_VERHAELTNIS)
        x = (breite - b) // 2
        return x, 0, x + b, hoehe
    h = round(breite / FOTO_VERHAELTNIS)             # zu hoch -> oben/unten abschneiden
    y = round((hoehe - h) * 0.35)
    return 0, y, breite, y + h


def _zuschnitt_speichern(im, box, ziel: Path):
    from PIL import Image
    teil = im.crop(box)
    if teil.width > FOTO_BREITE:
        teil = teil.resize((FOTO_BREITE, FOTO_HOEHE), Image.LANCZOS)
    teil.save(ziel, "JPEG", quality=88)


def foto_uebernehmen(quelle: Path, zielordner: Path, hund_id: str) -> str:
    """Übernimmt ein Foto: das Original wird (verkleinert) unter fotos/original
    aufbewahrt, in der App wird ein einheitlicher 4:3-Zuschnitt verwendet.
    Gibt den relativen Pfad zurück."""
    (zielordner / "original").mkdir(parents=True, exist_ok=True)
    name = f"{hund_id}_{uuid.uuid4().hex[:8]}.jpg"
    ziel = zielordner / name
    try:
        im = _bild_laden(quelle)
        orig = im.copy()
        orig.thumbnail((2400, 2400))
        orig.save(zielordner / "original" / name, "JPEG", quality=90)
        _zuschnitt_speichern(orig, automatischer_zuschnitt(*orig.size), ziel)
    except Exception:
        ziel = zielordner / (name[:-4] + quelle.suffix.lower())
        shutil.copy2(quelle, ziel)
    return f"fotos/{ziel.name}"


def neu_zuschneiden(original: Path, box, zielordner: Path, hund_id: str) -> str:
    """Neuen Zuschnitt aus dem Original erstellen (neuer Dateiname -> Rückgängig bleibt möglich)."""
    name = f"{hund_id}_{uuid.uuid4().hex[:8]}.jpg"
    im = _bild_laden(original)
    _zuschnitt_speichern(im, box, zielordner / name)
    orig_kopie = zielordner / "original" / name
    if not orig_kopie.exists():
        shutil.copy2(original, orig_kopie)
    return f"fotos/{name}"


class ZuschnittAnsicht(QLabel):
    """Zeigt das Original mit einem verschiebbaren 4:3-Rahmen."""
    geaendert = Signal()
    rad = Signal(int)

    def __init__(self, pfad: Path):
        super().__init__()
        self.bild = QImage(str(pfad))
        self.massstab = min(820 / self.bild.width(), 560 / self.bild.height(), 1.0)
        self.anzeige = QPixmap.fromImage(self.bild.scaled(int(self.bild.width() * self.massstab),
                                                          int(self.bild.height() * self.massstab),
                                                          Qt.KeepAspectRatio, Qt.SmoothTransformation))
        self.setFixedSize(self.anzeige.size())
        x0, y0, x1, y1 = automatischer_zuschnitt(self.bild.width(), self.bild.height())
        self.rahmen = QRectF(x0, y0, x1 - x0, y1 - y0)    # in Originalpixeln
        self.groesse_max = self.rahmen.width()
        self._zieh = None
        self.setCursor(Qt.OpenHandCursor)

    def groesse(self, anteil: float):
        mitte = self.rahmen.center()
        b = self.groesse_max * anteil
        self.rahmen = QRectF(0, 0, b, b / FOTO_VERHAELTNIS)
        self.rahmen.moveCenter(mitte)
        self._begrenzen()

    def _begrenzen(self):
        r = self.rahmen
        r.moveLeft(max(0, min(r.left(), self.bild.width() - r.width())))
        r.moveTop(max(0, min(r.top(), self.bild.height() - r.height())))
        self.update()
        self.geaendert.emit()

    def box(self):
        r = self.rahmen
        return int(r.left()), int(r.top()), int(r.right()), int(r.bottom())

    def paintEvent(self, _):
        p = QPainter(self)
        p.drawPixmap(0, 0, self.anzeige)
        s = self.massstab
        r = QRectF(self.rahmen.left() * s, self.rahmen.top() * s, self.rahmen.width() * s, self.rahmen.height() * s)
        abdunkeln = QColor(0, 0, 0, 140)
        w, h = self.width(), self.height()
        p.fillRect(QRectF(0, 0, w, r.top()), abdunkeln)
        p.fillRect(QRectF(0, r.bottom(), w, h - r.bottom()), abdunkeln)
        p.fillRect(QRectF(0, r.top(), r.left(), r.height()), abdunkeln)
        p.fillRect(QRectF(r.right(), r.top(), w - r.right(), r.height()), abdunkeln)
        p.setPen(QPen(QColor("white"), 2))
        p.drawRect(r)
        p.setPen(QPen(QColor(255, 255, 255, 110), 1))
        for i in (1, 2):                                   # Drittel-Linien als Hilfe
            p.drawLine(int(r.left() + r.width() * i / 3), int(r.top()), int(r.left() + r.width() * i / 3), int(r.bottom()))
            p.drawLine(int(r.left()), int(r.top() + r.height() * i / 3), int(r.right()), int(r.top() + r.height() * i / 3))
        p.end()

    def mousePressEvent(self, e):
        self._zieh = e.position()
        self.setCursor(Qt.ClosedHandCursor)

    def mouseMoveEvent(self, e):
        if self._zieh is not None:
            d = (e.position() - self._zieh) / self.massstab
            self._zieh = e.position()
            self.rahmen.translate(d.x(), d.y())
            self._begrenzen()

    def mouseReleaseEvent(self, _):
        self._zieh = None
        self.setCursor(Qt.OpenHandCursor)

    def wheelEvent(self, e):
        self.rad.emit(e.angleDelta().y())


class ZuschnittDialog(QDialog):
    def __init__(self, original: Path, parent=None):
        super().__init__(parent)
        from PySide6.QtWidgets import QSlider
        self.setWindowTitle("Zuschnitt anpassen")
        lay = QVBoxLayout(self)
        lay.addWidget(QLabel("Rahmen mit der Maus verschieben, mit dem Regler (oder Mausrad) vergrößern/verkleinern. "
                             "Das Foto wird im Format 4:3 gespeichert."))
        self.ansicht = ZuschnittAnsicht(original)
        lay.addWidget(self.ansicht, 0, Qt.AlignCenter)
        zeile = QHBoxLayout()
        zeile.addWidget(QLabel("Ausschnitt:"))
        self.regler = QSlider(Qt.Horizontal)
        self.regler.setRange(25, 100)
        self.regler.setValue(100)
        self.regler.valueChanged.connect(lambda v: self.ansicht.groesse(v / 100))
        zeile.addWidget(self.regler, 1)
        b = QPushButton("Automatisch")
        b.clicked.connect(self._auto)
        zeile.addWidget(b)
        lay.addLayout(zeile)
        self.ansicht.rad.connect(self._rad)
        bb = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        bb.button(QDialogButtonBox.Ok).setText("Zuschneiden")
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        lay.addWidget(bb)

    def _rad(self, delta):
        self.regler.setValue(self.regler.value() + (5 if delta < 0 else -5))

    def _auto(self):
        a = self.ansicht
        x0, y0, x1, y1 = automatischer_zuschnitt(a.bild.width(), a.bild.height())
        a.rahmen = QRectF(x0, y0, x1 - x0, y1 - y0)
        self.regler.blockSignals(True)
        self.regler.setValue(100)
        self.regler.blockSignals(False)
        a.update()


class FotoListe(QListWidget):
    dateien_abgelegt = Signal(list)

    def __init__(self):
        super().__init__()
        self.setViewMode(QListWidget.IconMode)
        self.setIconSize(QSize(180, 140))
        self.setResizeMode(QListWidget.Adjust)
        self.setSpacing(8)
        self.setMovement(QListWidget.Static)
        self.setAcceptDrops(True)

    def dragEnterEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dragMoveEvent(self, e):
        if e.mimeData().hasUrls():
            e.acceptProposedAction()

    def dropEvent(self, e):
        pfade = [u.toLocalFile() for u in e.mimeData().urls()
                 if Path(u.toLocalFile()).suffix.lower() in BILD_ENDUNGEN]
        if pfade:
            self.dateien_abgelegt.emit(pfade)


# --------------------------------------------------------------------------- #
# Hauptbereich
# --------------------------------------------------------------------------- #
class HundeBereich(QWidget):
    titel_geaendert = Signal()
    status = Signal(str)
    dokument_erstellen = Signal(str, str, dict)    # html, titel, bilder
    docx_bearbeiten = Signal(str, str)             # ausgefüllte docx, titel
    datei_anzeigen = Signal(str)                   # fertige Datei in der App öffnen
    TITEL = "Hunde"
    STANDARD = DATEN / "hunde.pfoten"

    def __init__(self, parent=None):
        super().__init__(parent)
        self.hunde: list[dict] = []
        self.pfad: Path = self.STANDARD
        self.geaendert = False
        self.verlauf = Verlauf()
        self.aktuell_id: str | None = None
        self._laedt = False
        self._icons: dict[str, QIcon] = {}
        self.widgets: dict[str, QWidget] = {}
        self._baue_ui()
        letzte = QSettings(ORG_NAME, APP_NAME).value("hunde/datei", "")
        if letzte and Path(letzte).exists():
            self._laden(Path(letzte))
        elif self.STANDARD.exists():
            self._laden(self.STANDARD)
        else:
            self._liste_neu()
            self._details_zeigen()

    # ------------------------------------------------------------ UI
    def _baue_ui(self):
        lay = QVBoxLayout(self)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(0)
        kopfzeile = QHBoxLayout()
        kopfzeile.setContentsMargins(18, 12, 18, 4)
        titel = QLabel("Unsere Hunde")
        titel.setObjectName("leertitel")
        kopfzeile.addWidget(titel)
        kopfzeile.addStretch()

        def knopf(text, glyphe, slot=None, tipp="", name="leise"):
            b = QPushButton(text)
            b.setObjectName(name)
            b.setIcon(design.symbol(glyphe, "#FFFFFF" if name == "primaer" else design.TEXT))
            b.setToolTip(tipp or text)
            if slot:
                b.clicked.connect(lambda _=False: slot())
            kopfzeile.addWidget(b)
            return b

        self.a_undo = knopf("", "zurueck", self.rueckgaengig, "Rückgängig (Strg+Z)")
        self.a_redo = knopf("", "vor", self.wiederholen, "Wiederherstellen (Strg+Y)")
        for b in (self.a_undo, self.a_redo):
            b.setAccessibleName(b.toolTip())

        def menue(text, glyphe, eintraege):
            m = QMenu(self)
            for e in eintraege:
                if e is None:
                    m.addSeparator()
                    continue
                a = QAction(design.symbol(e[1]), e[0], self)
                a.triggered.connect(lambda _=False, s=e[2]: s())
                m.addAction(a)
            knopf(text, glyphe).setMenu(m)

        menue("Listen und Sammel-PDF", "liste", [
            ("Transportliste", "auto", lambda: self._dokument("transport")),
            ("Sammel-PDF für viele Hunde …", "bibliothek", self.sammel_pdf),
            ("Hundeliste drucken …", "drucken", lambda: drucke_html(self, self._listen_html(), True, "Hundeliste"))])
        menue("Datei", "mehr", [
            ("Hunde-Datei öffnen …", "oeffnen", self.oeffnen_dialog),
            ("Speichern unter …", "speichern", self.speichern_unter), None,
            ("Nach Excel exportieren …", "raus", self.excel_export),
            ("Aus Excel importieren …", "rein", self.excel_import)])
        knopf("Speichern", "speichern", self.speichern, "Hunde-Datei speichern (Strg+S)", "primaer")
        lay.addLayout(kopfzeile)

        split = QSplitter()
        lay.addWidget(split, 1)

        # links: Liste
        links = QWidget()
        links.setMinimumWidth(238)
        ll = QVBoxLayout(links)
        ll.setContentsMargins(18, 8, 6, 12)
        self.suche = QLineEdit()
        self.suche.setPlaceholderText("Suchen: Name, Chip, Interessent …")
        self.suche.textChanged.connect(self._liste_neu)
        ll.addWidget(self.suche)
        self.filter = QComboBox()
        self.filter.addItems(["Alle Hunde", "Nur offene (nicht vermittelt)"] + ALLE_STATUS)
        self.filter.currentTextChanged.connect(self._liste_neu)
        ll.addWidget(self.filter)
        self.liste = QListWidget()
        self.liste.setObjectName("hundeliste")
        self.liste.setItemDelegate(design.HundeKarte(self.liste))
        self.liste.setMouseTracking(True)
        self.liste.setVerticalScrollMode(QListWidget.ScrollPerPixel)
        self.liste.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self.liste.currentItemChanged.connect(self._auswahl)
        ll.addWidget(self.liste, 1)
        kn = QHBoxLayout()
        b = QPushButton("Neuer Hund")
        b.setIcon(design.symbol("neu", "#FFFFFF"))
        b.setObjectName("primaer")
        b.clicked.connect(self.hund_neu)
        kn.addWidget(b, 1)
        b = QPushButton("Löschen")
        b.setObjectName("leise")
        b.setToolTip("Gewählten Hund löschen")
        b.clicked.connect(self.hund_loeschen)
        kn.addWidget(b)
        ll.addLayout(kn)
        self.zaehler = QLabel()
        self.zaehler.setObjectName("zaehler")
        ll.addWidget(self.zaehler)
        split.addWidget(links)

        # rechts: Details
        rechts = QWidget()
        rl = QVBoxLayout(rechts)
        rl.setContentsMargins(8, 8, 18, 12)
        rl.setSpacing(8)
        self.held = design.HeldKarte()
        kopf = QHBoxLayout(self.held)
        kopf.setContentsMargins(16, 14, 16, 14)
        kopf.setSpacing(18)
        self.kopf_foto = QLabel()
        self.kopf_foto.setFixedSize(132, 132)
        self.kopf_foto.setScaledContents(False)
        self.kopf_foto.setAlignment(Qt.AlignCenter)
        kopf.addWidget(self.kopf_foto)
        kv = QVBoxLayout()
        kv.setSpacing(5)
        self.kopf_name = QLabel()
        self.kopf_name.setObjectName("hundename")
        kv.addWidget(self.kopf_name)
        self.kopf_zeile = QLabel()
        self.kopf_zeile.setObjectName("hundezeile")
        kv.addWidget(self.kopf_zeile)
        sz = QHBoxLayout()
        self.statuswahl = QComboBox()
        self.statuswahl.addItems(ALLE_STATUS)
        self.statuswahl.currentTextChanged.connect(self._status_gewaehlt)
        sz.addWidget(self.statuswahl)
        self.b_zurueck = QPushButton("Schritt zurück")
        self.b_zurueck.clicked.connect(lambda: self._schritt(-1))
        sz.addWidget(self.b_zurueck)
        self.b_weiter = QPushButton("Nächster Schritt")
        self.b_weiter.setObjectName("primaer")
        self.b_weiter.clicked.connect(lambda: self._schritt(1))
        sz.addWidget(self.b_weiter)
        sz.addStretch()
        kv.addLayout(sz)
        dz = QHBoxLayout()
        dz.setSpacing(6)
        for text, slot, tipp in (
                ("Steckbrief", lambda: self._dokument("steckbrief"), "Steckbrief des Hundes erstellen"),
                ("Abgabevertrag", self.abgabevertrag, "Abgabevertrag des Vereins ausfüllen – als PDF oder Word"),
                ("Selbstauskunft", lambda: self._dokument("selbstauskunft"), "Formular für Interessenten"),
                ("Weitere …", None, "Schutzvertrag (Mustertext) und eigene Vorlagen")):
            b = QPushButton(text)
            b.setObjectName("dokument")
            b.setToolTip(tipp)
            b.setCursor(Qt.PointingHandCursor)
            if slot:
                b.clicked.connect(lambda _=False, s=slot: s())
            else:
                m = QMenu(self)
                m.addAction("Schutzvertrag (Mustertext)", lambda: self._dokument("vertrag"))
                m.addAction("Eigene Word-Vorlage …", self.eigene_vorlage)
                b.setMenu(m)
            dz.addWidget(b)
        dz.addStretch()
        kv.addLayout(dz)
        kopf.addLayout(kv, 1)
        rl.addWidget(self.held)
        self.ablauf = AblaufLeiste()
        self.ablauf.schritt_geklickt.connect(lambda i: self._status_setzen(SCHRITTE[i]))
        rl.addWidget(self.ablauf)
        self.schritt_hinweis = QLabel()
        self.schritt_hinweis.setObjectName("schritthinweis")
        self.schritt_hinweis.setWordWrap(True)
        rl.addWidget(self.schritt_hinweis)

        self.reiter = QTabWidget()
        for gruppe, felder in FELDER.items():
            self.reiter.addTab(self._formular(felder), gruppe.replace("&", "&&"))
        self.reiter.addTab(self._foto_seite(), "Fotos")
        self.reiter.addTab(self._verlauf_seite(), "Verlauf")
        rl.addWidget(self.reiter, 1)
        self.leer_hinweis = QWidget()
        leer = QVBoxLayout(self.leer_hinweis)
        leer.addStretch()
        for inhalt, name in ((design.abgerundet(design.hundekopf_pixmap(400, 2), 180, 60), ""),
                             ("Hier wartet noch niemand", "leertitel"),
                             ("Lege den ersten Hund an und begleite ihn bis ins neue Zuhause.", "hundezeile")):
            l = QLabel()
            l.setPixmap(inhalt) if not name else l.setText(inhalt)
            l.setObjectName(name)
            l.setAlignment(Qt.AlignCenter)
            leer.addWidget(l)
        b = QPushButton("Ersten Hund anlegen")
        b.setObjectName("gross")
        b.clicked.connect(self.hund_neu)
        leer.addSpacing(10)
        leer.addWidget(b, 0, Qt.AlignCenter)
        leer.addStretch()
        rl.addWidget(self.leer_hinweis)
        self.details = rechts
        split.addWidget(rechts)
        split.setSizes([310, 890])
        split.setStretchFactor(1, 1)

    def _formular(self, felder):
        inhalt = QFrame()
        inhalt.setObjectName("karte")
        grid = QGridLayout(inhalt)
        grid.setContentsMargins(20, 18, 20, 18)
        grid.setHorizontalSpacing(14)
        grid.setVerticalSpacing(9)
        grid.setColumnStretch(1, 1)
        grid.setColumnStretch(3, 1)
        zeile, spalte = 0, 0
        checks = [f for f in felder if f[2] == "bool" and f[0].startswith("ck_")]
        for schl, label, typ, opt in felder:
            if schl.startswith("ck_"):
                continue
            if typ == "text" or typ == "datum":
                w = QLineEdit()
                if typ == "datum":
                    w.setPlaceholderText("TT.MM.JJJJ")
                w.editingFinished.connect(lambda s=schl: self._feld_geaendert(s))
            elif typ == "auswahl":
                w = QComboBox()
                w.setEditable(True)
                w.addItems(opt)
                w.currentTextChanged.connect(lambda _=None, s=schl: self._feld_geaendert(s))
            elif typ == "bool":
                w = QCheckBox()
                w.toggled.connect(lambda _=None, s=schl: self._feld_geaendert(s))
            else:
                w = QPlainTextEdit()
                w.setMinimumHeight(60 if typ == "lang_kurz" else 120)
                w.textChanged.connect(lambda s=schl: self._feld_geaendert(s))
            self.widgets[schl] = w
            if typ in ("lang",):
                if spalte:
                    zeile, spalte = zeile + 1, 0
                grid.addWidget(QLabel(label), zeile, 0, Qt.AlignTop)
                grid.addWidget(w, zeile, 1, 1, 3)
                zeile += 1
                continue
            grid.addWidget(QLabel(label), zeile, spalte * 2, Qt.AlignTop if typ == "lang_kurz" else Qt.AlignVCenter)
            grid.addWidget(w, zeile, spalte * 2 + 1)
            spalte += 1
            if spalte == 2:
                zeile, spalte = zeile + 1, 0
        if checks:
            if spalte:
                zeile += 1
            box = QGroupBox("Ausreise-Checkliste (EU-Vorgaben für die Einreise)")
            bl = QGridLayout(box)
            for i, (schl, label, _, _) in enumerate(checks):
                w = QCheckBox(label.replace("✔ ", ""))
                w.toggled.connect(lambda _=None, s=schl: self._feld_geaendert(s))
                self.widgets[schl] = w
                bl.addWidget(w, i // 2, i % 2)
            grid.addWidget(box, zeile, 0, 1, 4)
            zeile += 1
        grid.setRowStretch(zeile, 1)
        sc = QScrollArea()
        sc.setWidgetResizable(True)
        sc.setWidget(inhalt)
        return sc

    def _foto_seite(self):
        w = QWidget()
        l = QVBoxLayout(w)
        kn = QHBoxLayout()
        for text, slot in (("Fotos hinzufügen …", self.fotos_importieren),
                           ("Als Hauptfoto", self._hauptfoto),
                           ("Zuschnitt anpassen", self._foto_zuschneiden),
                           ("Entfernen", self._foto_entfernen),
                           ("Groß ansehen", self._foto_oeffnen)):
            b = QPushButton(text)
            b.clicked.connect(slot)
            kn.addWidget(b)
        kn.addStretch()
        l.addLayout(kn)
        tipp = QLabel("Tipp: Fotos einfach aus dem Explorer hierher ziehen. Sie werden automatisch einheitlich "
                      "auf 4:3 zugeschnitten (mit „Zuschnitt anpassen“ korrigierbar, das Original bleibt erhalten). "
                      "Das erste Foto ist das Hauptfoto.")
        tipp.setObjectName("zaehler")
        tipp.setWordWrap(True)
        l.addWidget(tipp)
        self.fotos = FotoListe()
        self.fotos.dateien_abgelegt.connect(self._fotos_hinzu)
        self.fotos.itemDoubleClicked.connect(lambda _: self._foto_oeffnen())
        l.addWidget(self.fotos, 1)
        return w

    def _verlauf_seite(self):
        w = QWidget()
        l = QVBoxLayout(w)
        self.verlaufliste = QListWidget()
        l.addWidget(self.verlaufliste, 1)
        kn = QHBoxLayout()
        self.verlauf_text = QLineEdit()
        self.verlauf_text.setPlaceholderText("Neuer Eintrag, z. B. „Telefonat mit Familie Müller“")
        self.verlauf_text.returnPressed.connect(self._verlauf_eintrag)
        kn.addWidget(self.verlauf_text, 1)
        b = QPushButton("Eintragen")
        b.clicked.connect(self._verlauf_eintrag)
        kn.addWidget(b)
        l.addLayout(kn)
        return w

    # ------------------------------------------------------------ Daten
    def _hund(self) -> dict | None:
        for h in self.hunde:
            if h["id"] == self.aktuell_id:
                return h
        return None

    def _ordner(self) -> Path:
        return self.pfad.parent

    def foto_pfad(self, rel: str) -> Path:
        p = Path(rel)
        return p if p.is_absolute() else self._ordner() / p

    def _icon(self, h) -> QIcon:
        if h.get("fotos"):
            p = str(self.foto_pfad(h["fotos"][0]))
            if p not in self._icons:
                img = QImage(p)
                if not img.isNull():
                    img = img.scaled(264, 264, Qt.KeepAspectRatioByExpanding, Qt.SmoothTransformation)
                    x, y = (img.width() - 264) // 2, (img.height() - 264) // 2
                    self._icons[p] = QIcon(QPixmap.fromImage(img.copy(x, y, 264, 264)))
                else:
                    self._icons[p] = QIcon(design.hundekopf_pixmap(264, design.hunde_nummer(h["id"])))
            return self._icons[p]
        return QIcon(design.hundekopf_pixmap(264, design.hunde_nummer(h["id"])))

    def _zustand(self):
        return (self.hunde, self.aktuell_id)

    def _vorher(self, schluessel=None):
        self.verlauf.merken(self._zustand(), schluessel)
        self.geaendert = True
        self.a_undo.setEnabled(True)
        self.a_redo.setEnabled(False)
        self.titel_geaendert.emit()

    def _sichtbar(self, h) -> bool:
        f = self.filter.currentText()
        if f == "Nur offene (nicht vermittelt)" and h.get("status") in ("Vermittelt", "Verstorben"):
            return False
        if f in ALLE_STATUS and h.get("status") != f:
            return False
        s = self.suche.text().strip().lower()
        if s:
            text = " ".join(str(h.get(k, "")) for k in ("name", "name_ro", "chip", "int_name", "rasse",
                                                          "herkunft", "pflegestelle", "status")).lower()
            return s in text
        return True

    def _liste_neu(self):
        self._laedt = True
        self.liste.clear()
        auswahl = None
        sichtbar = [h for h in self.hunde if self._sichtbar(h)]
        for h in sichtbar:
            it = QListWidgetItem()
            self._karte_fuellen(it, h)
            it.setData(Qt.UserRole, h["id"])
            self.liste.addItem(it)
            if h["id"] == self.aktuell_id:
                auswahl = it
        offen = sum(1 for h in self.hunde if h.get("status") not in ("Vermittelt", "Verstorben"))
        self.zaehler.setText(f"{len(sichtbar)} von {len(self.hunde)} Hunden angezeigt · {offen} offen")
        self._laedt = False
        if auswahl:
            self.liste.setCurrentItem(auswahl)
        elif self.liste.count() and self._hund() is None:
            self.liste.setCurrentRow(0)

    def _auswahl(self, it, _alt=None):
        if self._laedt or it is None:
            return
        self.aktuell_id = it.data(Qt.UserRole)
        self.verlauf.trennen()
        self._details_zeigen()

    def _details_zeigen(self):
        h = self._hund()
        self.details.setEnabled(True)
        da = h is not None
        for w in (self.reiter, self.ablauf, self.schritt_hinweis, self.held):
            w.setVisible(da)
        for w in (self.statuswahl, self.b_weiter, self.b_zurueck):
            w.setVisible(da)
        self.leer_hinweis.setVisible(not da)
        if not da:
            return
        self._laedt = True
        for schl, label, typ, _ in ALLE_FELDER:
            w = self.widgets[schl]
            v = h.get(schl, False if typ == "bool" else "")
            if isinstance(w, QLineEdit):
                w.setText(str(v))
            elif isinstance(w, QComboBox):
                w.setCurrentText(str(v))
            elif isinstance(w, QCheckBox):
                w.setChecked(bool(v))
            elif isinstance(w, QPlainTextEdit):
                if w.toPlainText() != str(v):
                    w.setPlainText(str(v))
        self.statuswahl.setCurrentText(h.get("status", SCHRITTE[0]))
        self._laedt = False
        self._kopf()
        self._fotos_zeigen()
        self._verlauf_zeigen()

    def _kopf(self):
        h = self._hund()
        if not h:
            return
        self.kopf_name.setText(h.get("name") or "(ohne Name)")
        self.kopf_foto.setPixmap(design.abgerundet(self._icon(h).pixmap(264, 264), 132, 22))
        self.kopf_zeile.setText(design.kurzzeile(h) or "Trag unten die ersten Angaben ein.")
        st = h.get("status", "")
        self.ablauf.setze(st)
        if st in SCHRITTE:
            i = SCHRITTE.index(st)
            self.schritt_hinweis.setText(f"<b>Schritt {i + 1} von {len(SCHRITTE)} – {st}:</b> {ABLAUF[i][1]}")
        else:
            self.schritt_hinweis.setText(f"<b>Sonderstatus: {st}</b>")
        self.b_weiter.setEnabled(st != SCHRITTE[-1])
        self.b_zurueck.setEnabled(st in SCHRITTE and st != SCHRITTE[0])
        self.statuswahl.blockSignals(True)
        self.statuswahl.setCurrentText(st)
        self.statuswahl.blockSignals(False)

    def _wert(self, schl):
        w = self.widgets[schl]
        if isinstance(w, QLineEdit):
            return w.text().strip()
        if isinstance(w, QComboBox):
            return w.currentText().strip()
        if isinstance(w, QCheckBox):
            return w.isChecked()
        return w.toPlainText()

    def _feld_geaendert(self, schl):
        if self._laedt:
            return
        h = self._hund()
        if not h:
            return
        neu = self._wert(schl)
        if h.get(schl) == neu:
            return
        self._vorher((h["id"], schl))
        h[schl] = neu
        if schl in ("name", "geschlecht", "geburt", "rasse"):
            self._liste_eintrag_neu(h)
            self._kopf()

    def _karte_fuellen(self, it, h):
        it.setText(f"{h.get('name') or '(ohne Name)'}\n{h.get('status', '')}")      # für Bildschirmleser
        it.setData(Qt.UserRole + 1, {k: h.get(k, "") for k in ("name", "status", "geschlecht", "geburt", "rasse")})
        it.setData(Qt.UserRole + 2, design.abgerundet(self._icon(h).pixmap(264, 264), 60, 14))

    def _liste_eintrag_neu(self, h):
        for i in range(self.liste.count()):
            it = self.liste.item(i)
            if it.data(Qt.UserRole) == h["id"]:
                self._karte_fuellen(it, h)

    # ------------------------------------------------------------ Status
    def _status_gewaehlt(self, st):
        if not self._laedt:
            self._status_setzen(st)

    def _schritt(self, richtung):
        h = self._hund()
        if not h:
            return
        st = h.get("status")
        i = SCHRITTE.index(st) if st in SCHRITTE else -1
        ziel = max(0, min(len(SCHRITTE) - 1, i + richtung))
        self._status_setzen(SCHRITTE[ziel])

    def _status_setzen(self, st):
        h = self._hund()
        if not h or h.get("status") == st:
            self._kopf()
            return
        # kleine Prüfung vor Transport
        vorwaerts = (h.get("status") in SCHRITTE and st in SCHRITTE
                     and SCHRITTE.index(st) > SCHRITTE.index(h["status"]))
        if st in ("Transport", "Übergabe") and vorwaerts:
            fehlt = [label.replace("✔ ", "") for schl, label, _, _ in FELDER["Gesundheit & Ausreise"]
                     if schl.startswith("ck_") and not h.get(schl)]
            if fehlt:
                r = QMessageBox.question(self, "Ausreise-Checkliste",
                                         "Folgende Punkte sind noch nicht abgehakt:\n\n• " + "\n• ".join(fehlt) +
                                         "\n\nTrotzdem weiter?")
                if r != QMessageBox.Yes:
                    self._kopf()
                    return
        self.verlauf.trennen()
        self._vorher()
        alt = h.get("status", "")
        h["status"] = st
        h.setdefault("verlauf", []).append({"datum": heute(), "text": f"Status: {alt} → {st}"})
        datumsfelder = {"Selbstauskunft": "sa_datum", "Vorkontrolle": "vk_datum", "Schutzvertrag": "vertrag_datum",
                        "Transport": "transport_datum", "Nachkontrolle": "nk_datum"}
        if st in datumsfelder and not h.get(datumsfelder[st]):
            h[datumsfelder[st]] = heute()
        self.verlauf.trennen()
        self._details_zeigen()
        self._liste_eintrag_neu(h)
        self.status.emit(f"{h.get('name')}: {st}")

    # ------------------------------------------------------------ Fotos
    def _fotos_zeigen(self):
        self.fotos.clear()
        h = self._hund()
        if not h:
            return
        for i, rel in enumerate(h.get("fotos", [])):
            img = QImage(str(self.foto_pfad(rel)))
            pm = QPixmap.fromImage(img.scaled(180, 140, Qt.KeepAspectRatio, Qt.SmoothTransformation)) \
                if not img.isNull() else pfoten_pixmap(140, "#D8C7B5")
            it = QListWidgetItem(design.ruhiges_icon(pm), "★ Hauptfoto" if i == 0 else f"Foto {i + 1}")
            it.setData(Qt.UserRole, rel)
            self.fotos.addItem(it)

    def fotos_importieren(self):
        if not self._hund():
            return
        pfade, _ = QFileDialog.getOpenFileNames(self, "Fotos importieren", "", BILD_FILTER)
        if pfade:
            self._fotos_hinzu(pfade)

    def _fotos_hinzu(self, pfade):
        h = self._hund()
        if not h:
            return
        self._vorher()
        for p in pfade:
            try:
                h.setdefault("fotos", []).append(foto_uebernehmen(Path(p), self._ordner() / "fotos", h["id"]))
            except Exception as ex:
                QMessageBox.warning(self, "Foto", f"{p} konnte nicht übernommen werden:\n{ex}")
        self._fotos_zeigen()
        self._kopf()
        self._liste_eintrag_neu(h)
        self.status.emit(f"{len(pfade)} Foto(s) importiert")

    def _foto_auswahl(self):
        it = self.fotos.currentItem()
        return it.data(Qt.UserRole) if it else None

    def _foto_zuschneiden(self):
        h, rel = self._hund(), self._foto_auswahl()
        if not (h and rel):
            QMessageBox.information(self, "Zuschnitt", "Bitte zuerst ein Foto anklicken.")
            return
        bild = self.foto_pfad(rel)
        original = bild.parent / "original" / bild.name
        if not original.exists():
            original = bild           # ältere Fotos ohne gespeichertes Original
        dlg = ZuschnittDialog(original, self)
        if not dlg.exec():
            return
        try:
            neu = neu_zuschneiden(original, dlg.ansicht.box(), self._ordner() / "fotos", h["id"])
        except Exception as ex:
            QMessageBox.critical(self, "Zuschnitt", f"Zuschneiden fehlgeschlagen:\n{ex}")
            return
        self._vorher()
        h["fotos"][h["fotos"].index(rel)] = neu
        self._fotos_zeigen()
        self._kopf()
        self._liste_eintrag_neu(h)

    def _hauptfoto(self):
        h, rel = self._hund(), self._foto_auswahl()
        if h and rel and h["fotos"].index(rel) > 0:
            self._vorher()
            h["fotos"].remove(rel)
            h["fotos"].insert(0, rel)
            self._fotos_zeigen()
            self._kopf()
            self._liste_eintrag_neu(h)

    def _foto_entfernen(self):
        h, rel = self._hund(), self._foto_auswahl()
        if h and rel:
            self._vorher()
            h["fotos"].remove(rel)     # Datei bleibt liegen -> Rückgängig möglich
            self._fotos_zeigen()
            self._kopf()
            self._liste_eintrag_neu(h)

    def _foto_oeffnen(self):
        rel = self._foto_auswahl()
        if rel:
            import os
            os.startfile(str(self.foto_pfad(rel)))

    # ------------------------------------------------------------ Verlauf-Einträge
    def _verlauf_zeigen(self):
        self.verlaufliste.clear()
        h = self._hund()
        for e in reversed(h.get("verlauf", []) if h else []):
            self.verlaufliste.addItem(f"{e.get('datum', '')}   {e.get('text', '')}")

    def _verlauf_eintrag(self):
        h = self._hund()
        t = self.verlauf_text.text().strip()
        if h and t:
            self._vorher()
            h.setdefault("verlauf", []).append({"datum": heute(), "text": t})
            self.verlauf_text.clear()
            self._verlauf_zeigen()

    # ------------------------------------------------------------ Hunde
    def hund_neu(self):
        name, ok = QInputDialog.getText(self, "Neuer Hund", "Name des Hundes:")
        if not ok:
            return
        self.verlauf.trennen()
        self._vorher()
        h = neuer_hund(name.strip() or "Neuer Hund")
        self.hunde.append(h)
        self.aktuell_id = h["id"]
        self.filter.setCurrentIndex(0)
        self.suche.clear()
        self._liste_neu()
        self._details_zeigen()
        self.reiter.setCurrentIndex(0)

    def hund_loeschen(self):
        h = self._hund()
        if not h:
            return
        if QMessageBox.question(self, "Löschen", f"„{h.get('name')}“ wirklich aus der Liste löschen?\n"
                                "(Mit Rückgängig wiederherstellbar, solange die App offen ist.)") != QMessageBox.Yes:
            return
        self._vorher()
        self.hunde = [x for x in self.hunde if x["id"] != h["id"]]
        self.aktuell_id = None
        self._liste_neu()
        self._details_zeigen()

    # ------------------------------------------------------------ Rückgängig
    def _zustand_setzen(self, z):
        self.hunde, self.aktuell_id = z
        self.geaendert = True
        self._liste_neu()
        self._details_zeigen()
        self.a_undo.setEnabled(self.verlauf.kann_rueckgaengig)
        self.a_redo.setEnabled(self.verlauf.kann_wiederholen)
        self.titel_geaendert.emit()

    def rueckgaengig(self):
        z = self.verlauf.rueckgaengig(self._zustand())
        if z:
            self._zustand_setzen(z)

    def wiederholen(self):
        z = self.verlauf.wiederholen(self._zustand())
        if z:
            self._zustand_setzen(z)

    # ------------------------------------------------------------ Datei
    def ist_geaendert(self):
        return self.geaendert

    def titel(self):
        return f"{self.TITEL} – {self.pfad.name}{' *' if self.geaendert else ''}"

    def darf_verwerfen(self):
        if not self.geaendert:
            return True
        r = QMessageBox.question(self, "Ungespeicherte Änderungen", "Die Hunde-Daten wurden geändert. Jetzt speichern?",
                                 QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel)
        if r == QMessageBox.Save:
            return self.speichern()
        return r == QMessageBox.Discard

    def _laden(self, pfad: Path):
        try:
            daten = json.loads(pfad.read_text(encoding="utf-8"))
        except Exception as ex:
            QMessageBox.critical(self, "Laden", f"Datei konnte nicht gelesen werden:\n{ex}")
            return False
        self.hunde = []
        for h in daten.get("hunde", []):
            basis = neuer_hund()
            basis.update(h)
            self.hunde.append(basis)
        self.pfad = pfad
        self.geaendert = False
        self.verlauf.leeren()
        self.aktuell_id = self.hunde[0]["id"] if self.hunde else None
        self._icons.clear()
        QSettings(ORG_NAME, APP_NAME).setValue("hunde/datei", str(pfad))
        self._liste_neu()
        self._details_zeigen()
        self.a_undo.setEnabled(False)
        self.a_redo.setEnabled(False)
        self.titel_geaendert.emit()
        self.status.emit(f"Geladen: {pfad} ({len(self.hunde)} Hunde)")
        return True

    def oeffnen_dialog(self):
        if not self.darf_verwerfen():
            return
        pfad, _ = QFileDialog.getOpenFileName(self, "Hunde-Datei öffnen", str(self._ordner()), "Pfoten-Datei (*.pfoten)")
        if pfad:
            self._laden(Path(pfad))

    def oeffnen(self, pfad, frage=True):
        if frage and not self.darf_verwerfen():
            return False
        return self._laden(Path(pfad))

    def neu(self):
        if not self.darf_verwerfen():
            return
        pfad, _ = QFileDialog.getSaveFileName(self, "Neue Hunde-Datei anlegen", str(self._ordner() / "Neue Liste.pfoten"),
                                              "Pfoten-Datei (*.pfoten)")
        if not pfad:
            return
        self.hunde, self.aktuell_id, self.pfad = [], None, Path(pfad)
        self.verlauf.leeren()
        self.geaendert = True
        self.speichern()
        self._liste_neu()
        self._details_zeigen()

    def speichern(self):
        return self._schreibe(self.pfad)

    def speichern_unter(self):
        pfad, _ = QFileDialog.getSaveFileName(self, "Hunde-Datei speichern unter", str(self.pfad),
                                              "Pfoten-Datei (*.pfoten)")
        if not pfad:
            return False
        neu = Path(pfad)
        if neu.parent.resolve() != self._ordner().resolve():
            # Fotos mitnehmen
            (neu.parent / "fotos").mkdir(parents=True, exist_ok=True)
            for h in self.hunde:
                for rel in h.get("fotos", []):
                    q = self.foto_pfad(rel)
                    z = neu.parent / rel
                    if q.exists() and not z.exists():
                        shutil.copy2(q, z)
        if self._schreibe(neu):
            self.pfad = neu
            self._icons.clear()
            QSettings(ORG_NAME, APP_NAME).setValue("hunde/datei", str(neu))
            self.titel_geaendert.emit()
            return True
        return False

    def _schreibe(self, pfad: Path):
        try:
            pfad.parent.mkdir(parents=True, exist_ok=True)
            tmp = pfad.with_suffix(".tmp")
            tmp.write_text(json.dumps({"format": "Pfoten App", "version": 1, "gespeichert": dt.datetime.now().isoformat(
                timespec="seconds"), "hunde": self.hunde}, ensure_ascii=False, indent=1), encoding="utf-8")
            if pfad.exists():
                shutil.copy2(pfad, pfad.with_suffix(".pfoten.bak"))
            tmp.replace(pfad)
        except Exception as ex:
            QMessageBox.critical(self, "Speichern", f"Fehler beim Speichern:\n{ex}")
            return False
        self.geaendert = False
        QSettings(ORG_NAME, APP_NAME).setValue("hunde/datei", str(pfad))
        self.titel_geaendert.emit()
        self.status.emit(f"Gespeichert: {pfad}")
        return True

    # ------------------------------------------------------------ Excel
    def excel_export(self):
        pfad, _ = QFileDialog.getSaveFileName(self, "Excel-Export", str(self._ordner() / f"Hunde_{dt.date.today()}.xlsx"),
                                              "Excel (*.xlsx)")
        if not pfad:
            return
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Hunde"
        spalten = [("status", "Status")] + [(k, l.replace("✔ ", "")) for k, l, _, _ in ALLE_FELDER]
        ws.append([l for _, l in spalten] + ["ID"])
        for h in self.hunde:
            zeile = []
            for k, _ in spalten:
                v = h.get(k, "")
                zeile.append("ja" if v is True else ("nein" if v is False else v))
            ws.append(zeile + [h["id"]])
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF")
            c.fill = PatternFill("solid", fgColor=FARBE[1:])
            c.alignment = Alignment(wrap_text=True, vertical="center")
        for i, (k, l) in enumerate(spalten + [("id", "ID")], start=1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = 40 if k in (
                "beschreibung", "gesundheit", "notizen", "int_adresse") else max(12, min(len(l) + 2, 28))
        ws.freeze_panes = "C2"
        ws.auto_filter.ref = ws.dimensions
        try:
            wb.save(pfad)
        except PermissionError:
            QMessageBox.critical(self, "Excel", "Die Datei ist vermutlich in Excel geöffnet.")
            return
        self.status.emit(f"Excel-Datei gespeichert: {pfad}")
        QMessageBox.information(self, "Excel-Export", f"{len(self.hunde)} Hunde exportiert:\n{pfad}")

    def excel_import(self):
        pfad, _ = QFileDialog.getOpenFileName(self, "Excel-Import", str(self._ordner()), "Excel (*.xlsx *.xlsm *.csv)")
        if not pfad:
            return
        from .tabellen import lade_mappe
        try:
            gitter = next(iter(lade_mappe(pfad, werte=True).values()))
        except Exception as ex:
            QMessageBox.critical(self, "Excel-Import", f"Datei konnte nicht gelesen werden:\n{ex}")
            return
        if len(gitter) < 2:
            QMessageBox.information(self, "Excel-Import", "Die Tabelle enthält keine Daten.")
            return
        nach_label = {l.replace("✔ ", "").lower(): k for k, l, _, _ in ALLE_FELDER}
        nach_label.update({k.lower(): k for k, _, _, _ in ALLE_FELDER})
        nach_label.update({"status": "status", "id": "id", "hund": "name", "chip": "chip", "chipnummer": "chip"})
        typen = {k: t for k, _, t, _ in ALLE_FELDER}
        kopf = [nach_label.get(str(x).strip().lower()) for x in gitter[0]]
        if "name" not in kopf:
            QMessageBox.warning(self, "Excel-Import", "Es wurde keine Spalte „Name“ gefunden.\n"
                                "Tipp: Zuerst „Excel-Export“ machen und diese Tabelle als Vorlage nutzen.")
            return
        self._vorher()
        neu = aktualisiert = 0
        nach_id = {h["id"]: h for h in self.hunde}
        nach_chip = {h["chip"]: h for h in self.hunde if h.get("chip")}
        for zeile in gitter[1:]:
            werte = {k: (zeile[i] if i < len(zeile) else "") for i, k in enumerate(kopf) if k}
            if not str(werte.get("name", "")).strip():
                continue
            h = nach_id.get(werte.get("id")) or nach_chip.get(werte.get("chip") or "-")
            if h is None:
                h = neuer_hund(werte["name"])
                self.hunde.append(h)
                neu += 1
            else:
                aktualisiert += 1
            for k, v in werte.items():
                if k == "id":
                    continue
                if typen.get(k) == "bool":
                    v = str(v).strip().lower() in ("ja", "x", "1", "true", "wahr", "yes")
                if k == "status" and v not in ALLE_STATUS:
                    continue
                h[k] = v
        self._liste_neu()
        self._details_zeigen()
        QMessageBox.information(self, "Excel-Import", f"{neu} Hunde neu angelegt, {aktualisiert} aktualisiert.")

    # ------------------------------------------------------------ Dokumente
    def _listen_html(self):
        hunde = [h for h in self.hunde if self._sichtbar(h)]
        return vorlagen.hundeliste(hunde, self.filter.currentText())

    def _bild_fuer_dokument(self, h, max_px=700):
        if not h.get("fotos"):
            return {}, None
        img = QImage(str(self.foto_pfad(h["fotos"][0])))
        if img.isNull():
            return {}, None
        if img.width() > max_px:
            img = img.scaledToWidth(max_px, Qt.SmoothTransformation)
        name = f"foto_{h['id']}.png"
        return {name: img}, (name, img.width(), img.height())

    def eigene_vorlage(self):
        from .eigene_vorlagen import VorlagenDialog
        if not self._hund():
            QMessageBox.information(self, "Eigene Vorlage", "Bitte zuerst links einen Hund auswählen.")
            return
        dlg = VorlagenDialog(self, self)
        if not dlg.exec() or not dlg.ergebnis:
            return
        art, ziel, titel = dlg.ergebnis
        if art == "editor":
            self.docx_bearbeiten.emit(str(ziel), titel)
        else:
            self.status.emit(f"Gespeichert: {ziel}")
            if QMessageBox.question(self, "Fertig", f"Gespeichert:\n{ziel}\n\nJetzt in der App anzeigen?") == QMessageBox.Yes:
                self.datei_anzeigen.emit(str(ziel))

    def abgabevertrag(self):
        from .abgabevertrag import AbgabevertragDialog
        if not self._hund():
            QMessageBox.information(self, "Abgabevertrag", "Bitte zuerst links einen Hund auswählen.")
            return
        dlg = AbgabevertragDialog(self, self)
        if not dlg.exec() or not dlg.ergebnis:
            return
        ziel = dlg.ergebnis
        self.status.emit(f"Gespeichert: {ziel}")
        if QMessageBox.question(self, "Fertig", f"Gespeichert:\n{ziel}\n\nJetzt in der App anzeigen?") == QMessageBox.Yes:
            self.datei_anzeigen.emit(str(ziel))

    def sammel_pdf(self):
        from .eigene_vorlagen import SammelDialog
        if not self.hunde:
            QMessageBox.information(self, "Sammel-PDF", "Es sind noch keine Hunde angelegt.")
            return
        dlg = SammelDialog(self, self)
        if dlg.exec() and dlg.ziel:
            self.status.emit(f"Sammel-PDF erstellt: {dlg.ziel}")
            self.datei_anzeigen.emit(str(dlg.ziel))

    def _dokument(self, art):
        verein = vereinsdaten()
        if art == "transport":
            hunde = [h for h in self.hunde if h.get("status") in ("Ausreise", "Transport")]
            if not hunde:
                QMessageBox.information(self, "Transportliste", "Kein Hund hat den Status „Ausreise“ oder „Transport“.")
                return
            self.dokument_erstellen.emit(vorlagen.transportliste(hunde, verein), "Transportliste", {})
            return
        h = self._hund()
        if not h:
            QMessageBox.information(self, "Dokument", "Bitte zuerst links einen Hund auswählen.")
            return
        if art != "selbstauskunft" and not verein.get("name"):
            if QMessageBox.question(self, "Vereinsdaten", "Es sind noch keine Vereinsdaten hinterlegt. "
                                    "Jetzt eintragen?") == QMessageBox.Yes:
                VereinDialog(self).exec()
                verein = vereinsdaten()
        bilder, foto = self._bild_fuer_dokument(h)
        name = h.get("name") or "Hund"
        if art == "steckbrief":
            self.dokument_erstellen.emit(vorlagen.steckbrief(h, verein, foto), f"Steckbrief {name}", bilder)
        elif art == "vertrag":
            self.dokument_erstellen.emit(vorlagen.schutzvertrag(h, verein), f"Schutzvertrag {name}", {})
        elif art == "selbstauskunft":
            self.dokument_erstellen.emit(vorlagen.selbstauskunft(h, verein), f"Selbstauskunft {name}", {})
