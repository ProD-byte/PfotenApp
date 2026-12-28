"""Aussehen der Pfoten App: Farben, Stil, Symbole, gezeichnete Hundeköpfe, Seitenleiste und Hundekarten."""
from __future__ import annotations

import datetime as dt
import re
import zlib
from pathlib import Path

from PySide6.QtCore import QPointF, QRectF, QSize, Qt, Signal
from PySide6.QtGui import (QBrush, QColor, QFont, QIcon, QLinearGradient,
                           QPainter, QPainterPath, QPalette, QPen, QPixmap)
from PySide6.QtWidgets import (QButtonGroup, QFrame, QLabel, QPushButton,
                               QStyle, QStyledItemDelegate, QToolBar,
                               QVBoxLayout, QWidget)

from .gemeinsam import FARBE, HINTERGRUND, pfoten_pixmap

WALD = "#2E4638"            # Seitenleiste
WALD_TIEF = "#243A2E"
WIESE = "#5E9470"           # erledigt / vermittelt
TEXT = "#2B2A26"
GEDAEMPFT = "#6F675B"
LINIE = "#E4DCCE"
SAND = "#F1E9DC"
PFIRSICH = "#FBE9D8"
BILDER = (Path(__file__).resolve().parent / "bilder").as_posix()

STIL = f"""
QMainWindow, QDialog, QMessageBox {{ background: {HINTERGRUND}; }}
QMenuBar {{ background: {HINTERGRUND}; padding: 2px 6px; }}
QMenuBar::item {{ padding: 5px 10px; border-radius: 6px; background: transparent; }}
QMenuBar::item:selected {{ background: {SAND}; }}
QMenu {{ background: white; border: 1px solid {LINIE}; padding: 6px; }}
QMenu::item {{ padding: 7px 26px 7px 12px; border-radius: 6px; }}
QMenu::item:selected {{ background: {PFIRSICH}; color: {TEXT}; }}
QMenu::item:disabled {{ color: #A69D8F; }}
QMenu::separator {{ height: 1px; background: {LINIE}; margin: 5px 8px; }}
QStatusBar {{ background: {HINTERGRUND}; color: {GEDAEMPFT}; }}
QStatusBar QLabel {{ color: {GEDAEMPFT}; }}
QToolTip {{ background: {WALD}; color: white; border: none; padding: 5px 8px; }}

QTabWidget::pane {{ border: none; }}
QTabBar {{ background: transparent; }}
QTabBar::tab {{ padding: 7px 15px; margin: 0 4px 8px 0; background: transparent; border: none; border-radius: 15px;
               color: {GEDAEMPFT}; }}
QTabBar::tab:hover {{ background: {SAND}; }}
QTabBar::tab:selected {{ background: {WALD}; color: white; }}

QToolBar {{ background: white; border: none; border-bottom: 1px solid {LINIE}; padding: 6px 8px; spacing: 0; }}
QToolBar::separator {{ background: {LINIE}; width: 1px; margin: 5px 6px; }}
QToolBar QToolButton {{ padding: 5px 6px; border-radius: 8px; border: none; background: transparent; }}
QToolBar QToolButton:hover {{ background: {PFIRSICH}; }}
QToolBar QToolButton:checked {{ background: {FARBE}; color: white; }}
QToolBar QToolButton:disabled {{ color: #B4AB9D; }}
QToolBar QLabel {{ background: transparent; }}
QToolBarExtension {{ background: {PFIRSICH}; border-radius: 8px; }}

QPushButton {{ padding: 7px 14px; border-radius: 9px; background: white; border: 1px solid #D9CFBE; }}
QPushButton:hover {{ background: {PFIRSICH}; border-color: #E5B893; }}
QPushButton:pressed {{ background: #F5D6B8; }}
QPushButton:focus {{ border: 1px solid {FARBE}; }}
QPushButton:disabled {{ background: #F3EFE8; color: #ABA294; border-color: #E9E2D6; }}
QPushButton#primaer, QPushButton#gross {{ background: {FARBE}; color: white; border: 1px solid {FARBE}; font-weight: 600; }}
QPushButton#primaer:hover, QPushButton#gross:hover {{ background: #A64F12; border-color: #A64F12; }}
QPushButton#primaer:disabled {{ background: #E3D3C3; border-color: #E3D3C3; color: white; }}
QPushButton#gross {{ padding: 13px 18px; font-size: 11pt; }}
QPushButton#wahl {{ padding: 14px 16px; font-size: 11pt; font-weight: 600; background: white; border: 1px solid #E5CDB6; }}
QPushButton#wahl:hover {{ background: {FARBE}; color: white; border-color: {FARBE}; }}
QPushButton#leise {{ background: transparent; border: 1px solid transparent; color: {GEDAEMPFT}; }}
QPushButton#leise:hover {{ background: {SAND}; color: {TEXT}; }}
QPushButton#dokument {{ padding: 6px 13px; min-height: 18px; border-radius: 15px; background: white;
    border: 1px solid #E5CDB6; }}
QPushButton#dokument:hover {{ background: {FARBE}; color: white; border-color: {FARBE}; }}
QPushButton::menu-indicator {{ image: none; width: 0; }}

QLineEdit, QPlainTextEdit, QSpinBox, QDoubleSpinBox, QComboBox {{ background: white; border: 1px solid #DDD3C3;
    border-radius: 8px; padding: 5px 8px; selection-background-color: {FARBE}; selection-color: white; }}
QLineEdit:hover, QPlainTextEdit:hover, QComboBox:hover {{ border-color: #C9BBA5; }}
QLineEdit:focus, QPlainTextEdit:focus, QSpinBox:focus, QComboBox:focus {{ border: 1px solid {FARBE}; }}
QComboBox QLineEdit {{ border: none; padding: 0; background: transparent; }}
QComboBox::drop-down {{ border: none; width: 26px; }}
QComboBox::down-arrow {{ image: url("{BILDER}/pfeil.png"); width: 12px; height: 12px; }}
QComboBox QAbstractItemView {{ background: white; border: 1px solid {LINIE}; padding: 4px;
    selection-background-color: {PFIRSICH}; selection-color: {TEXT}; }}
QCheckBox {{ spacing: 8px; background: transparent; }}
QCheckBox::indicator {{ width: 18px; height: 18px; border-radius: 6px; border: 1px solid #C9BBA5; background: white; }}
QCheckBox::indicator:hover {{ border-color: {FARBE}; }}
QCheckBox::indicator:checked {{ background: {WIESE}; border-color: {WIESE}; image: url("{BILDER}/haken.png"); }}

QScrollArea {{ border: none; background: transparent; }}
QScrollBar:vertical {{ background: transparent; width: 11px; margin: 2px; }}
QScrollBar:horizontal {{ background: transparent; height: 11px; margin: 2px; }}
QScrollBar::handle {{ background: #D5C9B7; border-radius: 3px; min-height: 34px; min-width: 34px; }}
QScrollBar::handle:hover {{ background: #BBAC96; }}
QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
QSplitter::handle {{ background: transparent; }}

QListWidget {{ background: white; border: 1px solid {LINIE}; border-radius: 12px; padding: 4px; outline: 0; }}
QListWidget::item {{ border-radius: 8px; padding: 4px; }}
QListWidget::item:hover {{ background: {SAND}; }}
QListWidget::item:selected {{ background: {PFIRSICH}; color: {TEXT}; }}
QListWidget#hundeliste {{ background: transparent; border: none; padding: 0; }}
QTableWidget {{ background: white; border: none; gridline-color: {LINIE}; selection-background-color: {PFIRSICH};
    selection-color: {TEXT}; }}
QHeaderView::section {{ background: {SAND}; color: {GEDAEMPFT}; border: none; border-right: 1px solid {LINIE};
    border-bottom: 1px solid {LINIE}; padding: 5px; }}
QGroupBox {{ font-weight: 600; background: {HINTERGRUND}; border: 1px solid {LINIE}; border-radius: 12px;
    margin-top: 12px; padding: 14px 10px 8px 10px; }}
QGroupBox::title {{ subcontrol-origin: margin; left: 14px; padding: 0 6px; }}
QProgressBar {{ background: {SAND}; border: none; border-radius: 6px; text-align: center; }}
QProgressBar::chunk {{ background: {WIESE}; border-radius: 6px; }}

#karte {{ background: white; border: 1px solid {LINIE}; border-radius: 14px; }}
#formular {{ background: transparent; }}
#feldname {{ color: {GEDAEMPFT}; }}
#seitenhintergrund {{ background: #E6DFD3; }}
QScrollArea#seitenhintergrund > QWidget {{ background: #E6DFD3; }}
QTextEdit#seite {{ background: white; border: 1px solid #D5CBBB; }}
QLabel#hundename {{ font-size: 23pt; font-weight: 700; }}
QLabel#hundezeile {{ font-size: 10.5pt; color: {GEDAEMPFT}; }}
QLabel#schritthinweis {{ color: {TEXT}; padding: 0 6px 4px 6px; }}
QLabel#hinweis {{ background: {PFIRSICH}; padding: 7px 12px; }}
QLabel#zaehler {{ color: {GEDAEMPFT}; }}
QLabel#leertitel {{ font-size: 18pt; font-weight: 700; }}
"""


def anwenden(app):
    """Stil und helle Farbpalette setzen (auch wenn Windows auf dunkel steht)."""
    app.setStyle("Fusion")
    try:
        app.styleHints().setColorScheme(Qt.ColorScheme.Light)
    except AttributeError:
        pass
    p = QPalette()
    for rolle, farbe in ((QPalette.Window, HINTERGRUND), (QPalette.Base, "#FFFFFF"), (QPalette.AlternateBase, "#FCF9F3"),
                         (QPalette.Button, "#FFFFFF"), (QPalette.WindowText, TEXT), (QPalette.Text, TEXT),
                         (QPalette.ButtonText, TEXT), (QPalette.Highlight, FARBE), (QPalette.HighlightedText, "#FFFFFF"),
                         (QPalette.PlaceholderText, "#978D7E")):
        p.setColor(rolle, QColor(farbe))
    app.setPalette(p)
    # Schrift nicht über den Stil setzen: das würde auch die Schrift neuer Dokumente im Editor ändern
    app.setFont(QFont("Segoe UI", 10))
    app.setStyleSheet(STIL)


# --------------------------------------------------------------------------- #
# Symbole (Symbolschrift von Windows, einfarbig und scharf in jeder Größe)
# --------------------------------------------------------------------------- #
GLYPHEN = {
    "speichern": 0xE74E, "oeffnen": 0xE8E5, "neu": 0xE710, "zurueck": 0xE7A7, "vor": 0xE7A6, "drucken": 0xE749,
    "vorschau": 0xE721, "pdf": 0xEA90, "dokument": 0xE8A5, "vertrag": 0xE8FB, "stift": 0xE70F, "bild": 0xE91B,
    "tabelle": 0xE80A, "drehen": 0xE7AD, "loeschen": 0xE74D, "tauschen": 0xE8AB, "einstellung": 0xE713, "hilfe": 0xE897,
    "liste": 0xE8FD, "personen": 0xE716, "vorlage": 0xEA86, "stern": 0xE734, "schere": 0xE8C6, "auto": 0xE804,
    "bibliothek": 0xE8F1, "raus": 0xE898, "rein": 0xE896, "mehr": 0xE712, "herz": 0xEB51, "kopieren": 0xE8C8,
    "einfuegen": 0xE77F, "links": 0xE76B, "rechts": 0xE76C, "farbe": 0xE790, "marker": 0xE7E6,
    "auge": 0xE890, "schrift": 0xE8D2, "radierer": 0xE75C, "schloss": 0xE72E, "alinks": 0xE8E4, "amitte": 0xE8E3,
    "arechts": 0xE8E2,
}


def symbol(name: str, farbe: str = TEXT, groesse: int = 20) -> QIcon:
    icon = QIcon()
    for modus, zustand, f in ((QIcon.Normal, QIcon.Off, farbe), (QIcon.Normal, QIcon.On, "#FFFFFF"),
                              (QIcon.Disabled, QIcon.Off, "#BDB4A6")):
        for faktor in (1, 2):
            pm = QPixmap(groesse * faktor, groesse * faktor)
            pm.setDevicePixelRatio(faktor)
            pm.fill(Qt.transparent)
            p = QPainter(pm)
            p.setRenderHint(QPainter.TextAntialiasing)
            schrift = QFont("Segoe MDL2 Assets")
            schrift.setPixelSize(round(groesse * 0.8))
            p.setFont(schrift)
            p.setPen(QColor(f))
            p.drawText(QRectF(0, 0, groesse, groesse), Qt.AlignCenter, chr(GLYPHEN[name]))
            p.end()
            icon.addPixmap(pm, modus, zustand)
    return icon


_LEISTE = {
    "öffnen": "oeffnen", "speichern": "speichern", "speichern unter": "speichern", "neu": "neu",
    "rückgängig": "zurueck", "wiederholen": "vor", "bild": "bild", "tabelle": "tabelle", "druckvorschau": "vorschau",
    "drucken": "drucken", "als pdf": "pdf", "word": "dokument", "drehen": "drehen", "seite löschen": "loeschen",
    "kopieren": "kopieren", "einfügen": "einfuegen", "farbe": "farbe", "markieren": "marker",
    "ansehen": "auge", "text hinzufügen": "schrift", "text ändern": "stift", "bild/unterschrift": "bild",
    "weißen": "radierer", "schwärzen": "schloss", "links": "alinks", "mitte": "amitte", "rechts": "arechts",
}
_NUR_SYMBOL = {"rückgängig", "wiederholen", "links", "mitte", "rechts"}


def leiste_verschoenern(tb: QToolBar):
    """Ersetzt die bunten Emoji-Symbole einer Werkzeugleiste durch ruhige, einheitliche Symbole."""
    tb.setMovable(False)
    tb.setIconSize(QSize(18, 18))
    tb.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
    for a in tb.actions():
        rein = re.sub(r"^(?:T\+ |A |[^\w+−]+)|[^\w)]+$", "", a.text()).strip()
        name = _LEISTE.get(rein.lower())
        if name:
            tipp = a.toolTip()
            a.setIcon(symbol(name))
            a.setText(rein)
            a.setToolTip(tipp if tipp and tipp != a.text() else rein)
            if rein.lower() in _NUR_SYMBOL:
                tb.widgetForAction(a).setToolButtonStyle(Qt.ToolButtonIconOnly)


# --------------------------------------------------------------------------- #
# Zeichnungen
# --------------------------------------------------------------------------- #
FELLE = [("#C98B52", "#8A5530", "#F6E3CC"), ("#5B4A40", "#3B2E27", "#E9D3BA"), ("#E3C08E", "#BC8E55", "#FFF4E2"),
         ("#9A9A98", "#666A6B", "#F0EFEB"), ("#F1E6D6", "#B98352", "#FFFFFF"), ("#A8643A", "#6F3D22", "#F8E6D2")]
GRUENDE = ["#DCE8DD", "#FBE3CD", "#E3E7EC", "#F6E6C5", "#E9DFEA", "#D9E8EA"]


def hundekopf(p: QPainter, r: QRectF, nummer: int = 0, grund: bool = True):
    """Freundlicher Hundekopf für Hunde ohne Foto; Fellfarbe je nach Nummer."""
    fell, ohr, hell = (QColor(f) for f in FELLE[nummer % len(FELLE)])
    p.save()
    p.setRenderHint(QPainter.Antialiasing)
    p.translate(r.topLeft())
    p.scale(r.width() / 100, r.height() / 100)
    p.setPen(Qt.NoPen)
    if grund:
        p.fillRect(QRectF(0, 0, 100, 100), QColor(GRUENDE[(nummer // len(FELLE)) % len(GRUENDE)]))
    p.setBrush(fell)                                              # Brust
    p.drawEllipse(QRectF(24, 80, 52, 50))
    p.drawEllipse(QRectF(24, 20, 52, 58))                         # Kopf
    blesse = QPainterPath(QPointF(50, 20))
    blesse.cubicTo(45, 32, 45, 44, 40, 54)
    blesse.lineTo(60, 54)
    blesse.cubicTo(55, 44, 55, 32, 50, 20)
    p.setBrush(hell)
    p.drawPath(blesse)
    p.drawEllipse(QRectF(33, 48, 34, 31))                         # Schnauze
    p.setBrush(ohr)                                               # Schlappohren
    for spiegel in (1, -1):
        p.save()
        p.translate(50, 0)
        p.scale(spiegel, 1)
        o = QPainterPath(QPointF(-15, 22))
        o.cubicTo(-31, 17, -40, 34, -37, 53)
        o.cubicTo(-35, 65, -24, 63, -23, 50)
        o.cubicTo(-23, 40, -22, 32, -15, 22)
        p.drawPath(o)
        p.restore()
    p.setBrush(QColor("#E8837A"))                                 # Zunge
    p.drawRoundedRect(QRectF(45.5, 67, 9, 13), 4.5, 4.5)
    p.setBrush(QColor("#2A2320"))
    p.drawEllipse(QRectF(36.5, 41, 7, 8))
    p.drawEllipse(QRectF(56.5, 41, 7, 8))
    p.drawRoundedRect(QRectF(43.5, 52, 13, 8.5), 4.2, 4.2)        # Nase
    p.setBrush(QColor("white"))
    p.drawEllipse(QRectF(39.6, 42.3, 2.3, 2.3))
    p.drawEllipse(QRectF(59.6, 42.3, 2.3, 2.3))
    p.setBrush(Qt.NoBrush)
    p.setPen(QPen(QColor("#2A2320"), 1.6, Qt.SolidLine, Qt.RoundCap))
    m = QPainterPath(QPointF(50, 60))
    m.lineTo(50, 65)
    m.cubicTo(48, 69, 43, 69, 41, 65.5)
    m.moveTo(50, 65)
    m.cubicTo(52, 69, 57, 69, 59, 65.5)
    p.drawPath(m)
    p.restore()


def ruhiges_icon(pm: QPixmap) -> QIcon:
    """Icon, das beim Auswählen nicht eingefärbt wird."""
    icon = QIcon(pm)
    icon.addPixmap(pm, QIcon.Selected)
    return icon


def hunde_nummer(kennung: str) -> int:
    return zlib.crc32(str(kennung).encode())


def hundekopf_pixmap(groesse: int, nummer: int = 0, grund=True) -> QPixmap:
    pm = QPixmap(groesse, groesse)
    pm.fill(Qt.transparent)
    p = QPainter(pm)
    hundekopf(p, QRectF(0, 0, groesse, groesse), nummer, grund)
    p.end()
    return pm


def abgerundet(pm: QPixmap, groesse: int, radius: float) -> QPixmap:
    """Bild mittig auf ein Quadrat mit runden Ecken bringen (scharf auf HiDPI)."""
    n = groesse * 2
    q = pm.scaled(n, n, Qt.KeepAspectRatioByExpanding, Qt.SmoothTransformation)
    aus = QPixmap(n, n)
    aus.fill(Qt.transparent)
    p = QPainter(aus)
    p.setRenderHint(QPainter.Antialiasing)
    w = QPainterPath()
    w.addRoundedRect(QRectF(0, 0, n, n), radius * 2, radius * 2)
    p.setClipPath(w)
    p.drawPixmap(-(q.width() - n) // 2, -(q.height() - n) // 2, q)
    p.end()
    aus.setDevicePixelRatio(2)
    return aus


def pfote(p: QPainter, mitte: QPointF, groesse: float, winkel: float, farbe, deckung=1.0):
    p.save()
    p.setRenderHint(QPainter.Antialiasing)
    p.setOpacity(deckung)
    p.translate(mitte)
    p.rotate(winkel)
    s = groesse / 100
    p.scale(s, s)
    p.translate(-50, -50)
    p.setPen(Qt.NoPen)
    p.setBrush(QBrush(QColor(farbe)))
    ballen = QPainterPath(QPointF(50, 46))
    ballen.cubicTo(66, 46, 80, 66, 76, 79)
    ballen.cubicTo(73, 90, 60, 84, 50, 84)
    ballen.cubicTo(40, 84, 27, 90, 24, 79)
    ballen.cubicTo(20, 66, 34, 46, 50, 46)
    p.drawPath(ballen)
    for x, y, w, h, g in ((7, 32, 17, 25, -22), (28, 10, 18, 28, -7), (54, 10, 18, 28, 7), (76, 32, 17, 25, 22)):
        p.save()
        p.translate(x + w / 2, y + h / 2)
        p.rotate(g)
        p.drawEllipse(QRectF(-w / 2, -h / 2, w, h))
        p.restore()
    p.restore()


def status_farben(status: str) -> tuple[str, str]:
    """(Hintergrund, Schrift) des Statusschilds."""
    if status == "Vermittelt":
        return "#DCEBDF", "#2F6343"
    if status in ("Pausiert", "Verstorben"):
        return "#E8E4DD", "#5F594F"
    if status == "Zurückgegeben":
        return "#F8DCD6", "#8E3524"
    return "#FBE3CD", "#8A430E"


def alter_text(geburt: str) -> str:
    """'03.2022' oder '01.03.2022' -> '4 Jahre' (grob, für die Anzeige)."""
    m = re.fullmatch(r"\s*(?:ca\.?\s*)?(?:(?:\d{1,2}\.)?(\d{1,2})[./])?((?:19|20)\d{2})\s*", geburt or "")
    if not m:
        return ""
    heute = dt.date.today()
    monate = (heute.year - int(m.group(2))) * 12 + (heute.month - int(m.group(1)) if m.group(1) else 0)
    if monate < 0:
        return ""
    if monate < 24 and m.group(1):
        return "1 Monat" if monate == 1 else f"{monate} Monate"
    j = monate // 12
    return "" if j == 0 else ("1 Jahr" if j == 1 else f"{j} Jahre")


def kurzzeile(h: dict) -> str:
    return " · ".join(t for t in (h.get("geschlecht", ""), alter_text(h.get("geburt", "")), h.get("rasse", "")) if t)


# --------------------------------------------------------------------------- #
# Bausteine
# --------------------------------------------------------------------------- #
class HundeKarte(QStyledItemDelegate):
    """Zeichnet einen Hund in der Liste als Karte mit Foto, Namen und Status."""
    HOEHE = 84

    def sizeHint(self, option, index):
        return QSize(200, self.HOEHE)

    def paint(self, p, option, index):
        h = index.data(Qt.UserRole + 1) or {}
        an, drueber = option.state & QStyle.State_Selected, option.state & QStyle.State_MouseOver
        p.save()
        p.setRenderHint(QPainter.Antialiasing)
        r = QRectF(option.rect).adjusted(1, 3, -5, -3)
        p.setPen(QPen(QColor(FARBE if an else LINIE), 1.6 if an else 1))
        p.setBrush(QColor("#FFF6EC" if an else "#FFFDF9" if drueber else "white"))
        p.drawRoundedRect(r, 13, 13)
        pm = index.data(Qt.UserRole + 2)
        if pm is not None:
            p.drawPixmap(QRectF(r.x() + 9, r.y() + 9, 60, 60), pm, QRectF(pm.rect()))
        x, b = r.x() + 80, r.width() - 90
        f = QFont(option.font)
        f.setPointSizeF(11.5)
        f.setBold(True)
        p.setFont(f)
        p.setPen(QColor(TEXT))
        p.drawText(QRectF(x, r.y() + 7, b, 22), Qt.AlignVCenter | Qt.TextSingleLine,
                   p.fontMetrics().elidedText(h.get("name") or "(ohne Name)", Qt.ElideRight, int(b)))
        f.setPointSizeF(9)
        f.setBold(False)
        p.setFont(f)
        p.setPen(QColor(GEDAEMPFT))
        p.drawText(QRectF(x, r.y() + 28, b, 18), Qt.AlignVCenter | Qt.TextSingleLine,
                   p.fontMetrics().elidedText(kurzzeile(h) or "Noch keine Angaben", Qt.ElideRight, int(b)))
        grund, schrift = status_farben(h.get("status", ""))
        f.setPointSizeF(8.5)
        f.setWeight(QFont.DemiBold)
        p.setFont(f)
        text = p.fontMetrics().elidedText(h.get("status", ""), Qt.ElideRight, int(b) - 18)
        schild = QRectF(x, r.y() + 50, p.fontMetrics().horizontalAdvance(text) + 18, 20)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(grund))
        p.drawRoundedRect(schild, 10, 10)
        p.setPen(QColor(schrift))
        p.drawText(schild, Qt.AlignCenter, text)
        p.restore()


class HeldKarte(QFrame):
    """Kopfkarte des gewählten Hundes, mit zarter Pfotenspur im Hintergrund."""

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        r = QRectF(self.rect()).adjusted(0.5, 0.5, -0.5, -0.5)
        w = QPainterPath()
        w.addRoundedRect(r, 18, 18)
        v = QLinearGradient(r.topLeft(), r.topRight())
        v.setColorAt(0, QColor("#FFFFFF"))
        v.setColorAt(1, QColor(PFIRSICH))
        p.fillPath(w, v)
        p.setClipPath(w)
        for i, (dx, dy) in enumerate(() if r.width() < 760 else ((250, 62), (196, 26), (142, 60), (88, 24), (34, 56))):
            pfote(p, QPointF(r.right() - dx, r.top() + dy), 34, 82 if i % 2 else 98, FARBE, 0.10)
        p.setClipping(False)
        p.setPen(QPen(QColor("#EFDCC7"), 1))
        p.setBrush(Qt.NoBrush)
        p.drawPath(w)


class Seitenleiste(QWidget):
    """Navigation links mit den Bereichen der App."""
    gewaehlt = Signal(int)

    STIL = f"""
    QPushButton {{ text-align: left; padding: 11px 14px; border: none; border-radius: 11px; background: transparent;
                  color: #DDE6DF; font-size: 11pt; }}
    QPushButton:hover {{ background: rgba(255,255,255,28); color: white; }}
    QPushButton:focus {{ border: 1px solid rgba(255,255,255,110); }}
    QPushButton:checked {{ background: {FARBE}; color: white; font-weight: 600; }}
    QPushButton#klein {{ font-size: 10pt; padding: 8px 14px; }}
    QLabel {{ color: white; font-size: 15pt; font-weight: 700; background: transparent; }}
    """

    def __init__(self, bereiche, extras):
        super().__init__()
        self.setFixedWidth(184)
        self.setStyleSheet(self.STIL)
        lay = QVBoxLayout(self)
        lay.setContentsMargins(14, 18, 14, 16)
        lay.setSpacing(5)
        kopf = QLabel()
        kopf.setPixmap(abgerundet(hundekopf_pixmap(256, 0), 72, 24))
        kopf.setAlignment(Qt.AlignCenter)
        lay.addWidget(kopf)
        name = QLabel("Pfoten App")
        name.setAlignment(Qt.AlignCenter)
        lay.addWidget(name)
        lay.addSpacing(18)
        self.gruppe = QButtonGroup(self)
        self.knoepfe = []
        for i, (text, glyphe) in enumerate(bereiche):
            b = QPushButton(text)
            b.setCheckable(True)
            b.setIcon(QIcon(pfoten_pixmap(40, "#FFFFFF")) if glyphe == "pfote" else symbol(glyphe, "#FFFFFF"))
            b.setIconSize(QSize(20, 20))
            b.setCursor(Qt.PointingHandCursor)
            self.gruppe.addButton(b, i)
            self.knoepfe.append(b)
            lay.addWidget(b)
        self.knoepfe[0].setChecked(True)
        self.gruppe.idClicked.connect(self.gewaehlt)
        lay.addStretch()
        for text, glyphe, slot in extras:
            b = QPushButton(text)
            b.setObjectName("klein")
            b.setIcon(symbol(glyphe, "#DDE6DF"))
            b.setIconSize(QSize(17, 17))
            b.setCursor(Qt.PointingHandCursor)
            b.clicked.connect(lambda _=False, s=slot: s())
            lay.addWidget(b)

    def setze(self, i: int):
        self.knoepfe[i].setChecked(True)

    def beschrifte(self, i: int, text: str):
        self.knoepfe[i].setText(text)

    def paintEvent(self, _):
        p = QPainter(self)
        v = QLinearGradient(0, 0, 0, self.height())
        v.setColorAt(0, QColor(WALD))
        v.setColorAt(1, QColor(WALD_TIEF))
        p.fillRect(self.rect(), v)
        for i in range(5):                                 # Pfotenspur im freien Bereich
            y = 455 + i * 46
            if y < self.height() - 130:
                pfote(p, QPointF(64 if i % 2 else 112, y), 30, 6 if i % 2 else -6, "#FFFFFF", 0.07)
