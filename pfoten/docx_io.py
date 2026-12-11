"""Word-Dateien (.docx) ohne Microsoft Office lesen und schreiben.

docx  -> HTML (für QTextDocument / den Editor)
QTextDocument -> docx (Speichern; das Original dient als Vorlage, damit
Seitenränder, Formatvorlagen, Kopf- und Fußzeilen erhalten bleiben)
"""
from __future__ import annotations

import html
import io
from dataclasses import dataclass, field
from pathlib import Path

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.oxml.ns import qn
from docx.shared import Emu, Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

from PySide6.QtCore import QBuffer, QByteArray, QIODevice, QUrl, Qt
from PySide6.QtGui import (QFont, QImage, QTextBlockFormat, QTextCharFormat,
                           QTextCursor, QTextDocument, QTextFormat, QTextListFormat)

EMU_PRO_PX = 9525          # 96 dpi
EMU_PRO_MM = 36000


@dataclass
class Seite:
    """Seitenformat in Millimetern."""
    breite: float = 210.0
    hoehe: float = 297.0
    links: float = 25.0
    rechts: float = 20.0
    oben: float = 20.0
    unten: float = 20.0

    @property
    def textbreite_px(self) -> int:
        return int((self.breite - self.links - self.rechts) / 25.4 * 96)


@dataclass
class WordInhalt:
    html: str
    bilder: dict = field(default_factory=dict)     # name -> QImage
    seite: Seite = field(default_factory=Seite)
    schrift: str = "Calibri"
    groesse: float = 11.0
    kopfzeile: str = ""
    fusszeile: str = ""


# =========================================================================== #
# docx -> HTML
# =========================================================================== #
_AUSRICHTUNG = {
    WD_ALIGN_PARAGRAPH.CENTER: "center",
    WD_ALIGN_PARAGRAPH.RIGHT: "right",
    WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
    WD_ALIGN_PARAGRAPH.DISTRIBUTE: "justify",
}

_HIGHLIGHT = {
    "yellow": "#FFFF00", "green": "#00FF00", "cyan": "#00FFFF", "magenta": "#FF00FF",
    "blue": "#0000FF", "red": "#FF0000", "darkBlue": "#000080", "darkCyan": "#008080",
    "darkGreen": "#008000", "darkMagenta": "#800080", "darkRed": "#800000",
    "darkYellow": "#808000", "darkGray": "#808080", "lightGray": "#C0C0C0", "black": "#000000",
}


class _Leser:
    def __init__(self, pfad):
        self.d = docx.Document(str(pfad))
        self.bilder: dict[str, QImage] = {}
        self._bildnr = 0
        self._seitenumbruch = False

    # ------------------------------------------------------------------ #
    def lesen(self) -> WordInhalt:
        inhalt = WordInhalt(html="")
        try:
            normal = self.d.styles["Normal"].font
            if normal.name:
                inhalt.schrift = normal.name
            if normal.size:
                inhalt.groesse = normal.size.pt
        except KeyError:
            pass
        try:
            rpr = self.d.styles.element.find(qn("w:docDefaults"))
            if rpr is not None and not self.d.styles["Normal"].font.name:
                fonts = rpr.find(".//" + qn("w:rFonts"))
                if fonts is not None and fonts.get(qn("w:ascii")):
                    inhalt.schrift = fonts.get(qn("w:ascii"))
                sz = rpr.find(".//" + qn("w:sz"))
                if sz is not None and not self.d.styles["Normal"].font.size:
                    inhalt.groesse = int(sz.get(qn("w:val"))) / 2
        except Exception:
            pass

        if self.d.sections:
            s = self.d.sections[0]
            mm = lambda v, std: (v / EMU_PRO_MM) if v else std
            inhalt.seite = Seite(mm(s.page_width, 210), mm(s.page_height, 297),
                                 mm(s.left_margin, 25), mm(s.right_margin, 20),
                                 mm(s.top_margin, 20), mm(s.bottom_margin, 20))
            try:
                inhalt.kopfzeile = "\n".join(p.text for p in s.header.paragraphs if p.text.strip())
                inhalt.fusszeile = "\n".join(p.text for p in s.footer.paragraphs if p.text.strip())
            except Exception:
                pass

        teile = self._bloecke(self.d.element.body, self.d)
        inhalt.html = (f'<html><body style="font-family:\'{inhalt.schrift}\'; '
                       f'font-size:{inhalt.groesse}pt;">' + "".join(teile) + "</body></html>")
        inhalt.bilder = self.bilder
        return inhalt

    # ------------------------------------------------------------------ #
    def _bloecke(self, container_el, parent) -> list[str]:
        teile: list[str] = []
        liste_offen = None
        for kind in container_el.iterchildren():
            if kind.tag == qn("w:p"):
                p = Paragraph(kind, parent)
                lt = self._listentyp(p)
                if lt != liste_offen:
                    if liste_offen:
                        teile.append(f"</{liste_offen}>")
                    if lt:
                        teile.append(f'<{lt} style="margin-top:0; margin-bottom:0">')
                    liste_offen = lt
                teile.append(self._absatz(p, in_liste=bool(lt)))
            elif kind.tag == qn("w:tbl"):
                if liste_offen:
                    teile.append(f"</{liste_offen}>")
                    liste_offen = None
                teile.append(self._tabelle(Table(kind, parent)))
            elif kind.tag == qn("w:sdt"):
                inhalt = kind.find(qn("w:sdtContent"))
                if inhalt is not None:
                    teile.extend(self._bloecke(inhalt, parent))
        if liste_offen:
            teile.append(f"</{liste_offen}>")
        return teile

    def _listentyp(self, p: Paragraph):
        ppr = p._p.pPr
        numpr = ppr.numPr if ppr is not None else None
        if numpr is None or numpr.numId is None:
            name = (p.style.name or "").lower() if p.style is not None else ""
            if "list bullet" in name or "aufzählung" in name:
                return "ul"
            if "list number" in name or "listennummer" in name:
                return "ol"
            return None
        num_id = numpr.numId.val
        if not num_id:
            return None
        ilvl = numpr.ilvl.val if numpr.ilvl is not None else 0
        try:
            nummerierung = self.d.part.numbering_part.element
            num = nummerierung.num_having_numId(num_id)
            abs_id = num.abstractNumId.val
            fmt = nummerierung.xpath(
                f'./w:abstractNum[@w:abstractNumId="{abs_id}"]/w:lvl[@w:ilvl="{ilvl}"]/w:numFmt/@w:val')
            return "ul" if (not fmt or fmt[0] in ("bullet", "none")) else "ol"
        except Exception:
            return "ul"

    def _absatz(self, p: Paragraph, in_liste=False) -> str:
        stil = p.style.name if p.style is not None else ""
        tag = "p"
        stil_l = stil.lower()
        for n in range(1, 7):
            if stil_l in (f"heading {n}", f"überschrift {n}"):
                tag = f"h{n}"
        if stil_l in ("title", "titel"):
            tag = "h1"
        css = []
        ausr = p.alignment
        if ausr is None and p.style is not None:
            try:
                ausr = p.style.paragraph_format.alignment
            except Exception:
                ausr = None
        if ausr in _AUSRICHTUNG:
            css.append(f"text-align:{_AUSRICHTUNG[ausr]}")
        pf = p.paragraph_format
        abst_nach = pf.space_after
        if abst_nach is None and p.style is not None:
            try:
                abst_nach = p.style.paragraph_format.space_after
            except Exception:
                pass
        css.append(f"margin-bottom:{(abst_nach.pt if abst_nach is not None else 6):.0f}pt")
        if pf.space_before is not None:
            css.append(f"margin-top:{pf.space_before.pt:.0f}pt")
        else:
            css.append("margin-top:0")
        if pf.left_indent and not in_liste:
            css.append(f"margin-left:{pf.left_indent.pt:.0f}pt")
        if pf.first_line_indent:
            css.append(f"text-indent:{pf.first_line_indent.pt:.0f}pt")
        if isinstance(pf.line_spacing, float) and pf.line_spacing > 0:
            css.append(f"line-height:{int(pf.line_spacing * 100)}%")
        if self._seitenumbruch or pf.page_break_before:
            css.append("page-break-before:always")
            self._seitenumbruch = False

        inhalt = self._laeufe(p)
        if not inhalt:
            inhalt = "&nbsp;" if not in_liste else ""
        if in_liste:
            return f'<li style="{";".join(css)}">{inhalt}</li>'
        return f'<{tag} style="{";".join(css)}">{inhalt}</{tag}>'

    def _laeufe(self, p: Paragraph) -> str:
        teile = []
        for el in p._p.iterchildren():
            if el.tag == qn("w:r"):
                teile.append(self._lauf(Run(el, p)))
            elif el.tag == qn("w:hyperlink"):
                ziel = ""
                rid = el.get(qn("r:id"))
                if rid and rid in p.part.rels:
                    ziel = p.part.rels[rid].target_ref
                innen = "".join(self._lauf(Run(r, p)) for r in el.findall(qn("w:r")))
                teile.append(f'<a href="{html.escape(ziel)}">{innen}</a>' if ziel else innen)
            elif el.tag in (qn("w:ins"), qn("w:smartTag"), qn("w:fldSimple")):
                teile.append("".join(self._lauf(Run(r, p)) for r in el.findall(qn("w:r"))))
        return "".join(teile)

    def _lauf(self, r: Run) -> str:
        teile = []
        # Bilder im Lauf
        for blip in r._r.xpath(".//a:blip"):
            rid = blip.get(qn("r:embed"))
            if not rid or rid not in r.part.related_parts:
                continue
            img = QImage.fromData(r.part.related_parts[rid].blob)
            if img.isNull():
                continue
            self._bildnr += 1
            name = f"docx_bild_{self._bildnr}.png"
            self.bilder[name] = img
            breite, hoehe = img.width(), img.height()
            ext = r._r.xpath(".//wp:extent")
            if ext:
                breite = int(int(ext[0].get("cx")) / EMU_PRO_PX)
                hoehe = int(int(ext[0].get("cy")) / EMU_PRO_PX)
            teile.append(f'<img src="{name}" width="{breite}" height="{hoehe}">')
        if r._r.xpath('./w:br[@w:type="page"]'):
            self._seitenumbruch = True
        text = r.text
        if not text:
            return "".join(teile)
        t = html.escape(text).replace("\n", "<br>").replace("\t", "&nbsp;&nbsp;&nbsp;&nbsp;")
        css = []
        f = r.font
        if r.bold:
            css.append("font-weight:bold")
        elif r.bold is False:
            css.append("font-weight:normal")
        if r.italic:
            css.append("font-style:italic")
        deko = []
        if r.underline:
            deko.append("underline")
        if f.strike:
            deko.append("line-through")
        if deko:
            css.append("text-decoration:" + " ".join(deko))
        if f.size:
            css.append(f"font-size:{f.size.pt:g}pt")
        if f.name:
            css.append(f"font-family:'{f.name}'")
        try:
            if f.color is not None and f.color.type is not None and f.color.rgb is not None:
                css.append(f"color:#{f.color.rgb}")
        except Exception:
            pass
        hl = r._r.find(qn("w:rPr") + "/" + qn("w:highlight")) if r._r.rPr is not None else None
        if hl is not None and hl.get(qn("w:val")) in _HIGHLIGHT:
            css.append(f"background-color:{_HIGHLIGHT[hl.get(qn('w:val'))]}")
        if f.superscript:
            css.append("vertical-align:super")
        elif f.subscript:
            css.append("vertical-align:sub")
        if css:
            t = f'<span style="{";".join(css)}">{t}</span>'
        teile.append(t)
        return "".join(teile)

    def _tabelle(self, t: Table) -> str:
        zeilen = []
        for tr in t._tbl.tr_lst:
            zellen = []
            for tc in tr.tc_lst:
                spanne = tc.grid_span
                if tc.vMerge == "continue":
                    zellen.append(f'<td colspan="{spanne}"></td>')
                    continue
                innen = "".join(self._bloecke(tc, t))
                breite = ""
                try:
                    if tc.width:
                        breite = f' width="{int(tc.width / EMU_PRO_PX)}"'
                except Exception:
                    pass
                zellen.append(f'<td colspan="{spanne}"{breite} valign="top">{innen}</td>')
            zeilen.append("<tr>" + "".join(zellen) + "</tr>")
        return ('<table border="1" cellspacing="0" cellpadding="4" '
                'style="border-collapse:collapse; border-color:#888; margin-bottom:6pt" width="100%">'
                + "".join(zeilen) + "</table>")


def docx_lesen(pfad) -> WordInhalt:
    return _Leser(pfad).lesen()


# =========================================================================== #
# QTextDocument -> docx
# =========================================================================== #
def _bild_bytes(img) -> bytes:
    if not isinstance(img, QImage):
        try:
            img = img.toImage()
        except AttributeError:
            img = QImage.fromData(img)
    ba = QByteArray()
    buf = QBuffer(ba)
    buf.open(QIODevice.WriteOnly)
    img.save(buf, "PNG")
    buf.close()
    return bytes(ba.data())


def _leere_vorlage(vorlage):
    if vorlage and Path(vorlage).suffix.lower() == ".docx" and Path(vorlage).exists():
        d = docx.Document(str(vorlage))
        body = d.element.body
        for kind in list(body.iterchildren()):
            if kind.tag != qn("w:sectPr"):
                body.remove(kind)
    else:
        d = docx.Document()
        s = d.sections[0]
        s.page_width, s.page_height = Emu(210 * EMU_PRO_MM), Emu(297 * EMU_PRO_MM)
        s.left_margin = Emu(25 * EMU_PRO_MM)
        s.right_margin = s.top_margin = s.bottom_margin = Emu(20 * EMU_PRO_MM)
        d.styles["Normal"].font.name = "Calibri"
        d.styles["Normal"].font.size = Pt(11)
    return d


def _stil_setzen(absatz, *namen):
    for n in namen:
        try:
            absatz.style = n
            return True
        except (KeyError, ValueError):
            continue
    return False


class _Schreiber:
    def __init__(self, qdoc: QTextDocument, bildquelle, vorlage=None):
        self.q = qdoc
        self.bildquelle = bildquelle   # callable(name) -> QImage | None
        self.d = _leere_vorlage(vorlage)
        sec = self.d.sections[-1]
        try:
            self.max_breite = int(sec.page_width - sec.left_margin - sec.right_margin)
        except TypeError:
            self.max_breite = int(160 * EMU_PRO_MM)

    def schreiben(self, ziel):
        erledigte_tabellen = set()
        block = self.q.begin()
        while block.isValid():
            cur = QTextCursor(block)
            tab = cur.currentTable()
            if tab is not None:
                schl = tab.firstPosition()
                if schl not in erledigte_tabellen:
                    erledigte_tabellen.add(schl)
                    self._tabelle(tab)
                block = block.next()
                continue
            # leere Blöcke direkt nach Tabellen fügt Qt selbst ein – nicht übernehmen
            self._absatz(block, self.d.add_paragraph())
            block = block.next()
        self.d.save(str(ziel))

    def _tabelle(self, tab):
        zeilen, spalten = tab.rows(), tab.columns()
        t = self.d.add_table(rows=zeilen, cols=spalten)
        _stil_setzen(t, "Table Grid", "Tabellenraster")
        if t.style is None or t.style.name not in ("Table Grid", "Tabellenraster"):
            self._rahmen(t)
        erledigt = set()
        for r in range(zeilen):
            for c in range(spalten):
                zelle = tab.cellAt(r, c)
                anker = (zelle.row(), zelle.column())
                if anker in erledigt:
                    continue
                erledigt.add(anker)
                dz = t.cell(zelle.row(), zelle.column())
                rs, cs = zelle.rowSpan(), zelle.columnSpan()
                if rs > 1 or cs > 1:
                    dz = dz.merge(t.cell(zelle.row() + rs - 1, zelle.column() + cs - 1))
                b = zelle.firstCursorPosition().block()
                erster = True
                while b.isValid() and b.position() <= zelle.lastPosition():
                    absatz = dz.paragraphs[0] if erster else dz.add_paragraph()
                    self._absatz(b, absatz)
                    erster = False
                    b = b.next()

    @staticmethod
    def _rahmen(t):
        tblpr = t._tbl.tblPr
        from docx.oxml import OxmlElement
        borders = OxmlElement("w:tblBorders")
        for kante in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{kante}")
            e.set(qn("w:val"), "single")
            e.set(qn("w:sz"), "4")
            e.set(qn("w:color"), "888888")
            borders.append(e)
        tblpr.append(borders)

    def _absatz(self, block, absatz):
        bf = block.blockFormat()
        ebene = bf.headingLevel()
        liste = block.textList()
        if ebene:
            _stil_setzen(absatz, f"Heading {ebene}", f"Überschrift {ebene}")
        elif liste is not None:
            nummeriert = liste.format().style() in (
                QTextListFormat.ListDecimal, QTextListFormat.ListLowerAlpha,
                QTextListFormat.ListUpperAlpha, QTextListFormat.ListLowerRoman,
                QTextListFormat.ListUpperRoman)
            if not (_stil_setzen(absatz, "List Number", "Listennummer") if nummeriert
                    else _stil_setzen(absatz, "List Bullet", "Aufzählungszeichen")):
                absatz.add_run(f"{liste.itemNumber(block) + 1}. " if nummeriert else "• ")
        a = bf.alignment()
        if a & Qt.AlignHCenter:
            absatz.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif a & Qt.AlignRight:
            absatz.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif a & Qt.AlignJustify:
            absatz.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pf = absatz.paragraph_format
        if bf.pageBreakPolicy() & QTextFormat.PageBreak_AlwaysBefore:
            pf.page_break_before = True
        if bf.bottomMargin() > 0:
            pf.space_after = Pt(bf.bottomMargin() * 0.75)
        if bf.topMargin() > 0:
            pf.space_before = Pt(bf.topMargin() * 0.75)
        if bf.leftMargin() > 0 and liste is None:
            pf.left_indent = Pt(bf.leftMargin() * 0.75)
        if bf.textIndent():
            pf.first_line_indent = Pt(bf.textIndent() * 0.75)

        it = block.begin()
        while not it.atEnd():
            frag = it.fragment()
            if frag.isValid():
                self._fragment(frag, absatz, ueberschrift=bool(ebene))
            it += 1

    def _fragment(self, frag, absatz, ueberschrift=False):
        cf = frag.charFormat()
        if cf.isImageFormat():
            ifmt = cf.toImageFormat()
            img = self.bildquelle(ifmt.name())
            if img is None or img.isNull():
                return
            breite = ifmt.width() or img.width()
            hoehe = ifmt.height() or (img.height() * breite / max(img.width(), 1))
            b_emu, h_emu = int(breite * EMU_PRO_PX), int(hoehe * EMU_PRO_PX)
            if b_emu > self.max_breite:
                h_emu = int(h_emu * self.max_breite / b_emu)
                b_emu = self.max_breite
            for _ in range(len(frag.text())):
                absatz.add_run().add_picture(io.BytesIO(_bild_bytes(img)), width=Emu(b_emu), height=Emu(h_emu))
            return
        text = frag.text().replace(" ", "\n")
        stuecke = text.split(" ")
        for i, stueck in enumerate(stuecke):
            if i:
                absatz.add_run().add_break()
            if not stueck:
                continue
            run = absatz.add_run(stueck)
            f = run.font
            if cf.fontWeight() >= QFont.DemiBold and not ueberschrift:
                run.bold = True
            if cf.fontItalic():
                run.italic = True
            if cf.fontUnderline():
                run.underline = True
            if cf.fontStrikeOut():
                f.strike = True
            if cf.fontPointSize() > 0 and not ueberschrift:
                f.size = Pt(cf.fontPointSize())
            fams = cf.fontFamilies()
            if fams:
                f.name = fams[0] if isinstance(fams, (list, tuple)) else str(fams)
            if cf.foreground().style() != Qt.NoBrush:
                c = cf.foreground().color()
                if (c.red(), c.green(), c.blue()) != (0, 0, 0):
                    f.color.rgb = RGBColor(c.red(), c.green(), c.blue())
            if cf.background().style() != Qt.NoBrush:
                self._hinterlegen(run, cf.background().color())
            va = cf.verticalAlignment()
            if va == QTextCharFormat.AlignSuperScript:
                f.superscript = True
            elif va == QTextCharFormat.AlignSubScript:
                f.subscript = True
            if cf.isAnchor() and cf.anchorHref():
                pass  # Link-Text bleibt erhalten

    @staticmethod
    def _hinterlegen(run, farbe):
        from docx.oxml import OxmlElement
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), farbe.name()[1:].upper())
        run._r.get_or_add_rPr().append(shd)


def docx_schreiben(qdoc: QTextDocument, ziel, bildquelle, vorlage=None):
    _Schreiber(qdoc, bildquelle, vorlage).schreiben(ziel)


# =========================================================================== #
# Hilfen für Konvertierung ohne Editor
# =========================================================================== #
def dokument_aus_docx(pfad) -> tuple[QTextDocument, WordInhalt]:
    inhalt = docx_lesen(pfad)
    qdoc = QTextDocument()
    qdoc.setDefaultFont(QFont(inhalt.schrift, int(round(inhalt.groesse))))
    qdoc.setHtml(inhalt.html)
    for name, img in inhalt.bilder.items():
        qdoc.addResource(QTextDocument.ImageResource, QUrl(name), img)
    qdoc.markContentsDirty(0, qdoc.characterCount())
    return qdoc, inhalt


def docx_zu_pdf(quelle, ziel):
    """Word -> PDF komplett ohne Office (eigener Satz über Qt)."""
    qdoc, inhalt = dokument_aus_docx(quelle)
    pdf_schreiben(qdoc, ziel, inhalt.seite, inhalt.bilder)


def pdf_schreiben(qdoc: QTextDocument, ziel, s: Seite | None = None, bilder: dict | None = None):
    """QTextDocument als PDF (QPdfWriter: funktioniert auch im Hintergrund-Thread)."""
    from PySide6.QtCore import QMarginsF, QSizeF
    from PySide6.QtGui import QPageLayout, QPageSize, QPdfWriter
    s = s or Seite(links=18, rechts=18, oben=18, unten=18)
    quer = s.breite > s.hoehe
    groesse = QSizeF(s.hoehe, s.breite) if quer else QSizeF(s.breite, s.hoehe)
    w = QPdfWriter(str(ziel))
    w.setResolution(300)
    w.setPageLayout(QPageLayout(QPageSize(groesse, QPageSize.Millimeter),
                                QPageLayout.Landscape if quer else QPageLayout.Portrait,
                                QMarginsF(s.links, s.oben, s.rechts, s.unten), QPageLayout.Millimeter))
    w.setCreator("Pfoten App")
    drucke_qdoc(qdoc, w, bilder)
    del w


def drucke_qdoc(qdoc: QTextDocument, geraet, bilder: dict | None = None):
    """Druckt/exportiert ein QTextDocument auf Drucker oder PDF:
    ohne Ligaturen (sonst ist kopierter PDF-Text fehlerhaft) und ohne
    automatisch angehängte Seitenzahlen."""
    from PySide6.QtCore import QSizeF
    from PySide6.QtGui import QPageLayout
    kopie = qdoc.clone()
    for name, wert in (bilder or {}).items():
        kopie.addResource(QTextDocument.ImageResource, QUrl(name), wert)
    f = QFont(kopie.defaultFont())
    f.setFeature(QFont.Tag("liga"), 0)
    f.setFeature(QFont.Tag("clig"), 0)
    kopie.setDefaultFont(f)
    kopie.setDocumentMargin(0)
    r = geraet.pageLayout().paintRect(QPageLayout.Point)
    kopie.setPageSize(QSizeF(r.width() * 96 / 72, r.height() * 96 / 72))
    kopie.print_(geraet)
