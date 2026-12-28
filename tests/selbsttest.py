"""Selbsttest: prüft Konvertierungen und alle Bereiche ohne Benutzereingaben.
Aufruf:  .venv\\Scripts\\python.exe tests\\selbsttest.py"""
import os
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

import docx
import openpyxl
import pymupdf as fitz
from docx.shared import Cm, Pt, RGBColor
from PIL import Image
from PySide6.QtWidgets import QApplication, QMessageBox

app = QApplication(sys.argv)
from pfoten import design
design.anwenden(app)
import pfoten.gemeinsam as _g
_g.ORG_NAME = "PfotenAppSelbsttest"      # echte Einstellungen der App nicht anfassen
# Dialoge im Test nicht blockieren lassen
for name in ("information", "warning", "critical"):
    setattr(QMessageBox, name, staticmethod(lambda *a, **k: print("  [Dialog]", a[1] if len(a) > 1 else "", "|",
                                                                    str(a[2])[:120] if len(a) > 2 else "")))
QMessageBox.question = staticmethod(lambda *a, **k: QMessageBox.Yes)

T = Path(__file__).resolve().parent / "ausgabe"
import shutil
shutil.rmtree(T, ignore_errors=True)
T.mkdir(exist_ok=True)
fehler = []


def pruefe(name, bedingung, info=""):
    print(("OK   " if bedingung else "FEHL ") + name + (f"  ({info})" if info else ""))
    if not bedingung:
        fehler.append(name)


# ---------- Testdateien erzeugen
bild = T / "hund.jpg"
Image.new("RGB", (640, 480), (184, 100, 42)).save(bild)
d = docx.Document()
d.add_heading("Schutzvertrag Testhund", 1)
p = d.add_paragraph("Normaler Text, ")
r = p.add_run("fett und rot")
r.bold = True
r.font.color.rgb = RGBColor(200, 0, 0)
p.add_run(" und kursiv mit Umlauten äöüß und rumänisch șțăî.").italic = True
d.add_paragraph("Erster Punkt", style="List Bullet")
d.add_paragraph("Zweiter Punkt", style="List Bullet")
d.add_paragraph("Nummer eins", style="List Number")
t = d.add_table(rows=2, cols=3)
t.style = "Table Grid"
for i in range(2):
    for j in range(3):
        t.cell(i, j).text = f"Zelle {i}/{j}"
d.add_picture(str(bild), width=Cm(6))
d.sections[0].header.paragraphs[0].text = "Kopfzeile Verein"
quelle_docx = T / "test.docx"
d.save(quelle_docx)

# ---------- docx lesen / schreiben
from pfoten import docx_io
inhalt = docx_io.docx_lesen(quelle_docx)
pruefe("docx lesen: Text", "fett und rot" in inhalt.html and "șțăî" in inhalt.html)
pruefe("docx lesen: Bild", len(inhalt.bilder) == 1)
pruefe("docx lesen: Tabelle", "Zelle 1/2" in inhalt.html)
pruefe("docx lesen: Liste", "<ul" in inhalt.html and "<ol" in inhalt.html)
pruefe("docx lesen: Kopfzeile erkannt", inhalt.kopfzeile == "Kopfzeile Verein")

qdoc, _ = docx_io.dokument_aus_docx(quelle_docx)
ziel_docx = T / "test_gespeichert.docx"
bilder = inhalt.bilder
docx_io.docx_schreiben(qdoc, ziel_docx, lambda n: bilder.get(n), vorlage=quelle_docx)
d2 = docx.Document(ziel_docx)
text2 = "\n".join(p.text for p in d2.paragraphs)
pruefe("docx schreiben: Text erhalten", "fett und rot" in text2 and "șțăî" in text2)
pruefe("docx schreiben: Tabelle erhalten", len(d2.tables) == 1 and d2.tables[0].cell(1, 2).text == "Zelle 1/2")
pruefe("docx schreiben: Bild erhalten", len(d2.inline_shapes) == 1)
pruefe("docx schreiben: Kopfzeile erhalten", d2.sections[0].header.paragraphs[0].text == "Kopfzeile Verein")
fett = [r for p in d2.paragraphs for r in p.runs if r.text == "fett und rot"]
pruefe("docx schreiben: Fett + Farbe", bool(fett) and fett[0].bold and str(fett[0].font.color.rgb) == "C80000")
pruefe("docx schreiben: Überschrift", d2.paragraphs[0].style.name == "Heading 1", d2.paragraphs[0].style.name)

# ---------- Konvertierungen
from pfoten import konverter
pdf = T / "test.pdf"
info = konverter.word_zu_pdf(quelle_docx, pdf)
with fitz.open(pdf) as p:
    txt = p[0].get_text()
    pruefe("Word→PDF ohne Office", "fett und rot" in txt and "șțăî" in txt, info)
    pruefe("Word→PDF: Bild im PDF", len(p[0].get_images()) >= 1)
docx_aus_pdf = T / "test_aus_pdf.docx"
konverter.pdf_zu_docx(pdf, docx_aus_pdf)
pruefe("PDF→Word", "fett und rot" in "\n".join(p.text for p in docx.Document(docx_aus_pdf).paragraphs))

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "Hunde"
ws.append(["Name", "Chipnummer", "Telefon", "Gewicht (kg)"])
ws.append(["Bella", "642093100123456", "0176 1234567", 12.5])
ws.append(["Max", "642093100654321", "0151 7654321", 20])
ws["E1"] = "=SUM(D2:D3)"
xlsx = T / "test.xlsx"
wb.save(xlsx)
konverter.excel_zu_pdf_eigen(xlsx, T / "test_excel.pdf")
with fitz.open(T / "test_excel.pdf") as p:
    pruefe("Excel→PDF ohne Office", "Bella" in p[0].get_text())
konverter.bilder_zu_pdf([bild, bild], T / "bilder.pdf")
with fitz.open(T / "bilder.pdf") as p:
    pruefe("Bilder→PDF", len(p) == 2)
pruefe("PDF→Bilder", len(konverter.pdf_zu_bildern(T / "bilder.pdf", T)) == 2)

# ---------- Hauptfenster und Bereiche
from PySide6.QtCore import QRect, QSettings
from pfoten.gemeinsam import APP_NAME, ORG_NAME
QSettings(ORG_NAME, APP_NAME).setValue("hunde/datei", "")
from pfoten import hunde as hunde_mod
hunde_mod.HundeBereich.STANDARD = T / "testdaten" / "hunde.pfoten"
from pfoten.hauptfenster import Hauptfenster
fenster = Hauptfenster()
fenster.show()
app.processEvents()

# Hunde
hb = fenster.hunde
from PySide6.QtWidgets import QInputDialog
QInputDialog.getText = staticmethod(lambda *a, **k: ("Bella", True))
hb.hund_neu()
pruefe("Hund anlegen", len(hb.hunde) == 1 and hb.hunde[0]["name"] == "Bella")
hb.widgets["chip"].setText("642093100123456")
hb._feld_geaendert("chip")
hb.widgets["beschreibung"].setPlainText("Liebe Hündin")
hb._fotos_hinzu([str(bild)])
pruefe("Foto importiert", len(hb.hunde[0]["fotos"]) == 1 and hb.foto_pfad(hb.hunde[0]["fotos"][0]).exists())
hb._schritt(1)
hb._schritt(1)
pruefe("Ablauf: nächster Schritt", hb.hunde[0]["status"] == "Anfrage", hb.hunde[0]["status"])
hb.rueckgaengig()
pruefe("Hunde: Rückgängig", hb.hunde[0]["status"] == "Online", hb.hunde[0]["status"])
hb.wiederholen()
pruefe("Hunde: Wiederherstellen", hb.hunde[0]["status"] == "Anfrage")
hb.rueckgaengig(); hb.rueckgaengig(); hb.rueckgaengig()
pruefe("Hunde: mehrfach Rückgängig (Foto weg)", len(hb.hunde[0]["fotos"]) == 0)
hb.wiederholen(); hb.wiederholen(); hb.wiederholen()
pruefe("Hunde: mehrfach Wiederherstellen", len(hb.hunde[0]["fotos"]) == 1 and hb.hunde[0]["status"] == "Anfrage")
pruefe("Hunde speichern", hb.speichern() and hb.pfad.exists())
hb._laden(hb.pfad)
pruefe("Hunde laden", len(hb.hunde) == 1 and hb.hunde[0]["chip"] == "642093100123456")

QSettings(ORG_NAME, APP_NAME).setValue("verein/name", "Pfotenhilfe Rumänien e.V.")
hb._dokument("steckbrief")
app.processEvents()
ed = fenster.dokumente
pruefe("Steckbrief im Editor", "Bella" in ed.feld.toPlainText() and len(ed.feld.bilder) == 1)
ed._schreibe(T / "steckbrief.docx")
pruefe("Steckbrief als Word", len(docx.Document(T / "steckbrief.docx").inline_shapes) == 1)
ed._pdf_schreiben(T / "steckbrief.pdf")
with fitz.open(T / "steckbrief.pdf") as p:
    pruefe("Steckbrief als PDF mit Foto", "Bella" in p[0].get_text() and len(p[0].get_images()) == 1)
ed.feld.document().setModified(False)
hb._dokument("vertrag")
pruefe("Schutzvertrag erzeugt", "Schutzvertrag" in ed.feld.toPlainText() and "642093100123456" in ed.feld.toPlainText())
ed.feld.document().setModified(False)

ed.neu(frage=False)
pruefe("Neues Dokument in Calibri 11 (nicht Schrift der Oberfläche)", ed.feld.document().defaultFont().family() == "Calibri"
       and ed.feld.document().defaultFont().pointSize() == 11)
# Editor: docx öffnen, ändern, Rückgängig
ed.oeffnen(quelle_docx, frage=False)
vorher = ed.feld.toPlainText()
ed.feld.textCursor().insertText("NEUER TEXT ")
pruefe("Editor: ändern", "NEUER TEXT" in ed.feld.toPlainText())
ed.rueckgaengig()
pruefe("Editor: Rückgängig", ed.feld.toPlainText() == vorher)
ed.wiederholen()
pruefe("Editor: Wiederherstellen", "NEUER TEXT" in ed.feld.toPlainText())
from PySide6.QtGui import QImage
ed.feld.bild_einfuegen(QImage(str(bild)))
ziel = T / "editor_gespeichert.docx"
ed._schreibe(ziel)
d3 = docx.Document(ziel)
pruefe("Editor: als docx gespeichert", "NEUER TEXT" in "\n".join(p.text for p in d3.paragraphs) and len(d3.inline_shapes) == 2)

# PDF bearbeiten
pb = fenster.pdf
pb.oeffnen(pdf, frage=False)
seite = pb.doc[0]
fund = seite.search_for("Normaler Text")[0]
from pfoten.pdf_bereich import TextDialog
TextDialog.exec = lambda self: True
alt_init = TextDialog.__init__


def test_init(self, titel, text="", *a, **k):
    alt_init(self, titel, text, *a, **k)
    self.text.setPlainText("Geänderter Text Ștefan")


TextDialog.__init__ = test_init
pb._text_aendern(seite, fund + (0, 0, 200, 0))
pb._nach_aenderung()
pruefe("PDF: Text ändern", "Geänderter Text Ștefan" in pb.doc[0].get_text() and "Normaler Text" not in pb.doc[0].get_text())
pb.rueckgaengig()
pruefe("PDF: Rückgängig", "Normaler Text" in pb.doc[0].get_text())
pb.wiederholen()
pruefe("PDF: Wiederherstellen", "Geänderter Text" in pb.doc[0].get_text())
pb._seite_drehen(90)
pb._text_neu(pb.doc[0], pb._pdf_rechteck(QRect(100, 100, 300, 120)), False)
pruefe("PDF: Text auf gedrehter Seite", pb.doc[0].get_text().count("Ștefan") == 2)
pb._schreibe(T / "pdf_bearbeitet.pdf")
with fitz.open(T / "pdf_bearbeitet.pdf") as p:
    pruefe("PDF: gespeichert", p[0].rotation == 90)
pb.zoom = 1.0
pb._seite_rendern()
pb.ansicht.pixmap().save(str(T / "pdf_ansicht.png"))

# Tabellen
tb = fenster.tabellen
tb.oeffnen(xlsx, frage=False)
pruefe("Excel öffnen", tb.tabelle.item(1, 0).text() == "Bella" and tb.tabelle.item(0, 4).text() == "=SUM(D2:D3)")
tb.tabelle.item(1, 0).setText("Bella-Maus")
pruefe("Excel ändern", tb.blaetter["Hunde"][1][0] == "Bella-Maus")
tb.rueckgaengig()
pruefe("Excel Rückgängig", tb.tabelle.item(1, 0).text() == "Bella")
tb.wiederholen()
tb._schreibe(T / "test_gespeichert.xlsx")
ws2 = openpyxl.load_workbook(T / "test_gespeichert.xlsx")["Hunde"]
pruefe("Excel speichern", ws2["A2"].value == "Bella-Maus" and ws2["E1"].value == "=SUM(D2:D3)"
       and ws2["C2"].value == "0176 1234567" and ws2["D2"].value == 12.5,
       f"{ws2['A2'].value}, {ws2['C2'].value!r}, {ws2['D2'].value!r}")

# Excel-Export/Import der Hunde
from PySide6.QtWidgets import QFileDialog
QFileDialog.getSaveFileName = staticmethod(lambda *a, **k: (str(T / "hunde_export.xlsx"), ""))
hb.excel_export()
QFileDialog.getOpenFileName = staticmethod(lambda *a, **k: (str(T / "hunde_export.xlsx"), ""))
hb.excel_import()
pruefe("Hunde Excel Export+Import (kein Duplikat)", len(hb.hunde) == 1)

# Foto-Zuschnitt
from PIL import Image as _I
hoch = T / "hochformat.jpg"
_I.new("RGB", (900, 1600), (90, 140, 200)).save(hoch)
quer = T / "panorama.png"
_I.new("RGBA", (3000, 1000), (0, 0, 0, 0)).save(quer)
hb._fotos_hinzu([str(hoch), str(quer)])
f_hoch, f_quer = hb.hunde[0]["fotos"][-2:]
for rel in (f_hoch, f_quer):
    with _I.open(hb.foto_pfad(rel)) as im:
        pruefe(f"Zuschnitt 4:3 ({rel[-12:]})", abs(im.width / im.height - 4 / 3) < 0.01, f"{im.size}")
    pruefe("Original aufbewahrt", (hb.foto_pfad(rel).parent / "original" / Path(rel).name).exists())
from pfoten.hunde import ZuschnittDialog
hb.fotos.setCurrentRow(len(hb.hunde[0]["fotos"]) - 2)
ZuschnittDialog.exec = lambda self: (self.regler.setValue(50), self.ansicht.rahmen.moveTop(0), True)[-1]
hb._foto_zuschneiden()
neu_rel = hb.hunde[0]["fotos"][-2]
with _I.open(hb.foto_pfad(neu_rel)) as im:
    pruefe("Zuschnitt anpassen", neu_rel != f_hoch and abs(im.width / im.height - 4 / 3) < 0.01 and im.width == 450,
           f"{im.size}")
hb.rueckgaengig()
pruefe("Zuschnitt rückgängig", hb.hunde[0]["fotos"][-2] == f_hoch)
hb.hunde[0]["fotos"] = hb.hunde[0]["fotos"][:-2]
hb._fotos_zeigen()

# Eigene Vorlagen mit Platzhaltern
from pfoten import eigene_vorlagen as ev
vd = docx.Document()
p = vd.add_paragraph("Hund: ")
p.add_run("{Na").bold = True          # Platzhalter absichtlich auf Läufe verteilt (wie Word das oft macht)
p.add_run("me}, Chip {chipnummer}, Kastriert: {Kastriert}, Verein: {Verein}, {Unbekannt}")
vd.add_paragraph("{Foto}")
vd.sections[0].footer.paragraphs[0].text = "Fußzeile {Name}"
vpfad = T / "vorlage.docx"
vd.save(vpfad)
h0 = hb.hunde[0]
werte = ev.werte_fuer(h0, {"name": "Pfotenhilfe Rumänien e.V."})
unb = ev.docx_ausfuellen(vpfad, T / "vorlage_aus.docx", werte, hb.foto_pfad(h0["fotos"][0]))
da = docx.Document(T / "vorlage_aus.docx")
txt = da.paragraphs[0].text
pruefe("Vorlage: Platzhalter über Läufe", txt.startswith("Hund: Bella, Chip 642093100123456, Kastriert: nein, "
                                                          "Verein: Pfotenhilfe Rumänien e.V."), txt)
pruefe("Vorlage: Formatierung bleibt", da.paragraphs[0].runs[1].bold and da.paragraphs[0].runs[1].text == "Bella")
pruefe("Vorlage: unbekannte gemeldet", unb == {"Unbekannt"} and "{Unbekannt}" in txt)
pruefe("Vorlage: Foto eingesetzt", len(da.inline_shapes) == 1)
pruefe("Vorlage: Fußzeile", da.sections[0].footer.paragraphs[0].text == "Fußzeile Bella")
ev.vorlage_zu_pdf(vpfad, T / "vorlage_aus.pdf", werte, hb.foto_pfad(h0["fotos"][0]))
with fitz.open(T / "vorlage_aus.pdf") as p:
    pruefe("Vorlage → PDF", "Bella" in p[0].get_text() and len(p[0].get_images()) == 1)
ordner = ev.vorlagen_ordner(hb)
pruefe("Beispielvorlage angelegt", (ordner / "Beispiel-Steckbrief.docx").exists())
ev.docx_ausfuellen(ordner / "Beispiel-Steckbrief.docx", T / "beispiel_aus.docx", werte, None)
pruefe("Beispielvorlage ohne Restplatzhalter",
       "{" not in "\n".join(p.text for p in ev._alle_absaetze(docx.Document(T / "beispiel_aus.docx"))))
ed.feld.document().setModified(False)
ed.oeffnen_als_neu(T / "vorlage_aus.docx", "Vorlage – Bella")
pruefe("Vorlage im Editor", "Bella" in ed.feld.toPlainText() and ed.pfad is None)
ed.feld.document().setModified(False)

# Sammel-PDF
QInputDialog.getText = staticmethod(lambda *a, **k: ("Max", True))
hb.hund_neu()
for art, erwartet in (("steckbrief", "Max"), ("vertrag", "Schutzvertrag"), (str(ordner / "Beispiel-Steckbrief.docx"), "Max")):
    ziel = T / f"sammel_{len(art)}.pdf"
    fehler_s = ev.erstelle_sammel_pdf(hb, hb.hunde, art, ziel)
    with fitz.open(ziel) as p:
        alle = "".join(s.get_text() for s in p)
        pruefe(f"Sammel-PDF {Path(art).stem}", fehler_s == [] and "Bella" in alle and erwartet in alle,
               f"{len(p)} Seiten")

# Abgabevertrag (fest eingebaut); Unterschrift nur lokal, hier mit Testbild
from pfoten import abgabevertrag as av
av.UNTERSCHRIFT = T / "testdaten" / "unterschrift.png"
u_bild = T / "unterschrift_test.png"
_I.new("RGBA", (400, 100), (0, 0, 255, 255)).save(u_bild)
pruefe("Anschrift teilen", av.anschrift_teilen("Musterweg 1\n12345 Musterstadt") == ("Musterweg 1", "12345 Musterstadt")
       and av.anschrift_teilen("Am Hang 2, 80331 München") == ("Am Hang 2", "80331 München")
       and av.anschrift_teilen("Musterweg 1 12345 Bad Ort") == ("Musterweg 1", "12345 Bad Ort")
       and av.anschrift_teilen("") == ("", ""))
hv = dict(hb.hunde[0], int_name="Erika Mustermann Ștefan", int_adresse="Musterweg 1\n12345 Musterstadt",
          schutzgebuehr="450 €", gesundheit="Herzgeräusch Grad 1, " * 12,
          abgabevertrag={"gebuehr_art": "erweitert", "probebis": "31.12.2030", "sonstiges": "Impfbuch"})
verein_t = {"steuernummer": "000/111/22222", "unterzeichner": "Test Person (Vorstand)"}
av.als_pdf(av.standardwerte(hv), verein_t, T / "abgabe_ohne.pdf")
av.unterschrift_uebernehmen(u_bild)
av.als_pdf(av.standardwerte(hv), verein_t, T / "abgabe.pdf")
av.als_word(av.standardwerte(hv), verein_t, T / "abgabe.docx")
with fitz.open(T / "abgabe.pdf") as p, fitz.open(T / "abgabe_ohne.pdf") as o:
    alle = "".join(s.get_text() for s in p).replace("\xa0", " ")
    pruefe("Abgabevertrag PDF: Daten", len(p) == 5 and all(x in alle for x in (
        "Erika Mustermann Ștefan", "12345 Musterstadt", "642093100123456", "450", "31.12.2030", "000/111/22222",
        "Test Person (Vorstand)")))
    offen_f = {w.field_name for s in p for w in (s.widgets() or [])}
    pruefe("Abgabevertrag PDF: leere Felder ausfüllbar", {"geburt", "gebuehrbasis"} <= offen_f and "chip" not in offen_f,
           str(sorted(offen_f)))
    pruefe("Abgabevertrag PDF: Unterschrift nur wenn hinterlegt",
           len(p[4].get_image_info()) == len(o[4].get_image_info()) + 1)
aw = docx.Document(T / "abgabe.docx")
wt = "\n".join(p.text for p in ev._alle_absaetze(aw))
pruefe("Abgabevertrag Word: Daten", "{" not in wt and "Erika Mustermann" in wt and "450" in wt)
hk = [e.get(av.W14 + "val") for e in aw.element.body.iter(av.W14 + "checked")]
pruefe("Abgabevertrag Word: Haken", hk == ["0", "1", "1", "1"], str(hk))
try:
    av.als_pdf(av.standardwerte(dict(hv, gesundheit="sehr lang " * 300)), verein_t, T / "zu_lang.pdf")
    pruefe("Abgabevertrag: zu langer Text gemeldet", False)
except av.ZuLang:
    pruefe("Abgabevertrag: zu langer Text gemeldet", True)
vd_ein = docx.Document(av.ORDNER / "abgabevertrag.docx")
leer_u = vd_ein.part.related_parts[vd_ein.element.body.xpath(".//a:blip/@r:embed")[0]].blob
import io as _io
pruefe("Eingebauter Vertrag ohne echte Unterschrift", _I.open(_io.BytesIO(leer_u)).getextrema()[3] == (0, 0))
hb.aktuell_id = hb.hunde[0]["id"]
dlg = av.AbgabevertragDialog(hb)
dlg.felder["gebuehr_art"].setCurrentIndex(1)
dlg.felder["geburt"].setText("01.02.1980")
dlg.show(); app.processEvents(); dlg.grab().save(str(T / "bild_abgabedialog.png"))
QFileDialog.getSaveFileName = staticmethod(lambda *a, **k: (str(T / "abgabe_dialog.pdf"), ""))
dlg._los("pdf")
pruefe("Abgabevertrag: Dialog", (T / "abgabe_dialog.pdf").exists()
       and hb.hunde[0]["abgabevertrag"]["geburt"] == "01.02.1980")
fehler_s = ev.erstelle_sammel_pdf(hb, hb.hunde, "abgabevertrag", T / "sammel_abgabe.pdf")
with fitz.open(T / "sammel_abgabe.pdf") as p:
    pruefe("Sammel-PDF Abgabevertrag", fehler_s == [] and len(p) == 5 * len(hb.hunde), f"{len(p)} Seiten")

# Screenshots
for i, name in enumerate(["hunde", "dokumente", "pdf", "tabellen", "konverter"]):
    fenster.tabs.setCurrentIndex(i)
    fenster.resize(1400, 900)
    app.processEvents()
    fenster.grab().save(str(T / f"bild_{name}.png"))

for b in fenster.bereiche:
    if hasattr(b, "geaendert"):
        b.geaendert = False
    if hasattr(b, "feld"):
        b.feld.document().setModified(False)
print()
print("ALLES OK" if not fehler else f"{len(fehler)} FEHLER: {fehler}")
sys.exit(1 if fehler else 0)
