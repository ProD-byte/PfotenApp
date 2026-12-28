"""Baut aus dem Original-Abgabevertrag (Word) die fest eingebauten Vorlagen der App.

Aufruf (nur auf einem Entwickler-PC mit Microsoft Word nötig, wenn sich der Vertrag ändert):
    .venv\\Scripts\\python werkzeuge\\abgabevertrag_bauen.py "Pfad\\Abgabevertrag_blanko.docx"

Ergebnis in pfoten/vertraege:
    abgabevertrag.docx   Word-Vorlage mit Platzhaltern
    abgabevertrag.pdf    leerer Vertrag im Original-Layout
    abgabevertrag.json   Positionen der Felder in der PDF

WICHTIG: Das Repository ist öffentlich. Unterschrift, Name der unterzeichnenden Person, Steuernummer und
Autorenangaben werden hier entfernt; die App setzt sie aus den lokalen Vereinsdaten ein.
"""
import io
import json
import sys
import tempfile
from pathlib import Path

import docx
import pymupdf as fitz
from docx.oxml.ns import qn
from PIL import Image

ZIEL = Path(__file__).resolve().parent.parent / "pfoten" / "vertraege"
# Reihenfolge der Formularfelder im Original: (Schlüssel, Breite in Punkt)
FELDER = [("name", 224), ("strasse", 224), ("ort", 224), ("geburt", 224), ("email", 224),
          ("tierart", 224), ("tiername", 224), ("geschlecht", 224), ("tiergeburt", 224), ("rasse", 224),
          ("kastriert", 224), ("chip", 224), ("eigen1", 505), ("eigen2", 505), ("eigen3", 505),
          ("gebuehrbasis", 68), ("gebuehrerweitert", 68), ("sonstiges", 420), ("probebis", 68),
          ("ortdatum", 168), ("ortdatumverein", 168), ("unterschriftname", 224)]
IM_TEXT = {"gebuehrbasis", "gebuehrerweitert", "probebis"}     # Lücken mitten im Satz
LUECKE = " " * 31
HAKEN = {"2069307775": "basis", "1282382110": "erweitert", "-517014715": "pass", "1298110429": "sonstiges"}
W14 = "{http://schemas.microsoft.com/office/word/2010/wordml}"


def _feld_ersetzen(begin_lauf, text):
    """Ein Word-Formularfeld (begin … end) durch einen einzelnen Lauf mit Text ersetzen."""
    laeufe, el = [], begin_lauf
    while True:
        if el.tag == qn("w:r"):
            laeufe.append(el)
            fc = el.find(qn("w:fldChar"))
            if fc is not None and fc.get(qn("w:fldCharType")) == "end":
                break
        el = el.getnext()
    for r in laeufe[1:]:
        r.getparent().remove(r)
    erster = laeufe[0]
    for k in list(erster):
        if k.tag != qn("w:rPr"):
            erster.remove(k)
    t = erster.makeelement(qn("w:t"), {"{http://www.w3.org/XML/1998/namespace}space": "preserve"})
    t.text = text
    erster.append(t)


def bauen(quelle, ziel, text_fuer):
    d = docx.Document(str(quelle))
    beginne = [r for r in d.element.body.iter(qn("w:r"))
               if r.find(qn("w:fldChar")) is not None and r.find(qn("w:fldChar")).get(qn("w:fldCharType")) == "begin"]
    assert len(beginne) == len(FELDER), f"{len(beginne)} Formularfelder statt {len(FELDER)} – Vertrag hat sich geändert"
    for r, (schl, _) in zip(beginne, FELDER):
        _feld_ersetzen(r, text_fuer(schl))
    # Steuernummer und unterzeichnende Person
    absaetze = [docx.text.paragraph.Paragraph(p, d) for p in d.element.body.iter(qn("w:p"))]
    treffer = 0
    for i, p in enumerate(absaetze):
        if p.text.strip() == "Steuernummer":
            wert = next(q for q in absaetze[i + 1:] if any(z.isdigit() for z in q.text) and "/" in q.text)
            schl = "steuernummer"
        elif p.text.strip().endswith("(Vorstand)"):
            wert, schl = p, "unterzeichner"
        else:
            continue
        for r in wert.runs[1:]:
            r._r.getparent().remove(r._r)
        wert.runs[0].text = text_fuer(schl)
        treffer += 1
    assert treffer == 2, "Steuernummer oder Unterzeichner nicht gefunden"
    # Unterschrift durch ein leeres Bild gleicher Größe ersetzen
    blips = d.element.body.xpath(".//a:blip")
    assert len(blips) == 1, "Genau ein Bild (Unterschrift) erwartet"
    teil = d.part.related_parts[blips[0].get(qn("r:embed"))]
    with Image.open(io.BytesIO(teil.blob)) as im:
        puffer = io.BytesIO()
        Image.new("RGBA", im.size, (255, 255, 255, 0)).save(puffer, "PNG")
    teil._blob = puffer.getvalue()
    for e in d.element.body.iter():
        if e.tag.endswith("}docPr") or e.tag.endswith("}cNvPr"):
            e.set("descr", "Unterschrift Verein")
    for sdt in d.element.body.iter(qn("w:sdt")):       # alle Kästchen leer; die App setzt die Haken
        haken = sdt.find(".//" + W14 + "checked")
        haken.set(W14 + "val", "0")
        for t in sdt.iter(qn("w:t")):
            t.text = "☐"
    c = d.core_properties
    c.author = c.last_modified_by = "Pfoten App"
    c.title = "Abgabevertrag"
    d.save(str(ziel))


def word_pdf(quelle, ziel):
    import win32com.client
    w = win32com.client.DispatchEx("Word.Application")
    w.Visible, w.DisplayAlerts = False, 0
    try:
        dok = w.Documents.Open(str(quelle), False, True)
        dok.ExportAsFixedFormat(str(ziel), 17)
        dok.Close(False)
    finally:
        w.Quit()


def main(quelle):
    ZIEL.mkdir(exist_ok=True)
    tmp = Path(tempfile.mkdtemp())
    alle = [s for s, _ in FELDER] + ["steuernummer", "unterzeichner"]
    marke = {s: f"@{i:02d}" for i, s in enumerate(alle)}
    bauen(quelle, ZIEL / "abgabevertrag.docx", lambda s: "{" + s + "}")
    leer = lambda s: LUECKE if s in IM_TEXT else " "
    bauen(quelle, tmp / "leer.docx", leer)
    # bei Lücken im Text bleibt die Breite gleich, damit nichts anders umbricht
    bauen(quelle, tmp / "marken.docx", lambda s: marke[s] + (" " * 22 if s in IM_TEXT else ""))
    word_pdf(tmp / "leer.docx", tmp / "leer.pdf")
    word_pdf(tmp / "marken.docx", tmp / "marken.pdf")
    word_pdf(Path(quelle).resolve(), tmp / "original.pdf")

    pos = {"felder": {}, "haken": {}}
    breite = dict(FELDER, steuernummer=224, unterzeichner=224)
    with fitz.open(tmp / "marken.pdf") as m, fitz.open(tmp / "leer.pdf") as l, fitz.open(tmp / "original.pdf") as o:
        assert len(m) == len(l) == len(o), "Seitenumbruch hat sich verändert"
        kaestchen = []
        for nr, seite in enumerate(m):
            for b in seite.get_text("dict")["blocks"]:
                for z in b.get("lines", []):
                    for s in z["spans"]:
                        for schl, mk in marke.items():
                            if mk in s["text"]:
                                r = seite.search_for(mk)
                                r = next(x for x in r if abs(x.y1 - s["bbox"][3]) < 4)
                                pos["felder"][schl] = {"seite": nr, "x": round(r.x0, 1), "y": round(s["origin"][1], 1),
                                                       "breite": breite[schl], "groesse": round(s["size"], 1)}
                        if "☐" in s["text"]:
                            kaestchen.append((nr, seite.search_for("☐")))
        for nr in sorted({n for n, _ in kaestchen}):
            for r in sorted(m[nr].search_for("☐"), key=lambda r: r.y0):
                pos["haken"][list(HAKEN.values())[len(pos["haken"])]] = {"seite": nr, "rect": [round(v, 1) for v in r]}
        u = o[-1].get_image_info()
        u = min(u, key=lambda i: -i["bbox"][1])             # das unterste Bild ist die Unterschrift
        pos["unterschrift"] = {"seite": len(o) - 1, "rect": [round(v, 1) for v in u["bbox"]]}
        assert set(pos["felder"]) == set(alle) and len(pos["haken"]) == 4, pos
        l.set_metadata({"title": "Abgabevertrag", "creator": "Pfoten App"})
        l.del_xml_metadata()
        l.save(ZIEL / "abgabevertrag.pdf", garbage=4, deflate=True)
    (ZIEL / "abgabevertrag.json").write_text(json.dumps(pos, indent=1), encoding="utf-8")
    print("Fertig:", ZIEL)


if __name__ == "__main__":
    main(sys.argv[1])
