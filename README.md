# 🐾 Pfoten App

Windows-App für Tierschutzvereine: Verwaltung und Vermittlung von Hunden aus Rumänien, dazu Bearbeitung von
Word-, PDF- und Excel-Dateien. **Läuft komplett ohne Microsoft Office und ohne Internet.**

## Starten

- **Installer:** `PfotenApp-Setup.exe` von https://github.com/ProD-byte/PfotenApp-Download – installiert ohne Administratorrechte,
  mit Startmenü-Eintrag, optionaler Desktop-Verknüpfung und Deinstallation. Daten liegen in `Dokumente\Pfoten App`.
- Entwicklungsstand: `Start-PfotenApp.bat` doppelklicken (Daten im Projektordner unter `daten\`)

## Bereiche

| Bereich | Was er kann |
|---|---|
| 🐾 **Hunde** | Hunde anlegen, Fotos importieren (auch per Drag & Drop), Stammdaten, Gesundheit, Ausreise-Checkliste, Interessent, Vor-/Nachkontrolle. Vermittlungsablauf in 12 Schritten (Aufgenommen → Online → Anfrage → Selbstauskunft → Vorkontrolle → Reserviert → Schutzvertrag → Ausreise → Transport → Übergabe → Nachkontrolle → Vermittelt), mit Verlauf. Steckbrief, Schutzvertrag, Selbstauskunft und Transportliste werden automatisch ausgefüllt. Excel-Export und -Import. |
| 📝 **Dokumente** | Word-Dateien (.docx) öffnen, bearbeiten, speichern. Bilder importieren, Tabellen, Formatierung. Speichern als Word, PDF, ODT, HTML, TXT. |
| 📄 **PDF** | Vorhandene PDFs bearbeiten: Text ändern oder hinzufügen, Bilder und Unterschriften einsetzen, markieren, weißen, schwärzen. Seiten drehen, löschen, verschieben, leere Seiten, PDFs zusammenfügen, Bilder als Seiten. Export nach Word. |
| 📊 **Tabellen** | Excel-Dateien (.xlsx, .xlsm, .csv) öffnen, bearbeiten, speichern (Formatierung und Formeln bleiben erhalten). |
| 🔄 **Konvertieren** | Word → PDF, PDF → Word, Excel → PDF, Bilder → PDF, PDF → Bilder (Stapelverarbeitung). |

### Abgabevertrag (Bereich Hunde)

- **Abgabevertrag** (Knopf beim Hund): Der Vertrag des Vereins ist fest eingebaut. Die App füllt Adoptant, Tier und Schutzgebühr aus
  den Hundedaten aus, zeigt alles vorher zum Prüfen an und speichert als PDF (Original-Layout, leere Felder bleiben
  ausfüllbar) oder als Word. Auch als Sammel-PDF.
- **Einmalig einrichten:** Unterschrift, unterzeichnende Person und Steuernummer sind nicht in der App enthalten, weil
  sie öffentlich ist. Unter *Unterschrift hinterlegen…* den Original-Vertrag (Word) auswählen, dann werden alle drei
  übernommen. Sie bleiben auf dem eigenen PC.
- Ändert sich der Vertrag: `.venv\Scripts\python werkzeuge\abgabevertrag_bauen.py "Vertrag.docx"` (braucht Word).

### Eigene Vorlagen und Sammel-PDF (Bereich Hunde)

- **Eigene Vorlage** (beim Hund unter *Weitere …*): Eine normale Word-Datei mit Platzhaltern in geschweiften Klammern, z. B. `{Name}`,
  `{Chipnummer}`, `{Geschlecht}`, `{Verein}`, `{Datum}` oder `{Foto}` (setzt das Hauptfoto ein). Die App füllt
  sie für den gewählten Hund aus: im Editor öffnen, als PDF oder als Word speichern. Formatierung, Kopf- und
  Fußzeilen der Vorlage bleiben erhalten. Vorlagen liegen im Ordner `daten\vorlagen\`; eine Beispielvorlage wird
  automatisch angelegt. „Platzhalter anzeigen“ listet alle Namen (Doppelklick kopiert).
- **Sammel-PDF** (oben unter *Listen und Sammel-PDF*): Steckbrief, Abgabevertrag, Schutzvertrag, Selbstauskunft oder eine eigene Vorlage für viele Hunde auf
  einmal – angezeigte, alle offenen oder alle Hunde – als eine PDF, jeder Hund auf neuer Seite.

In allen Bereichen funktionieren **Rückgängig (Strg+Z)**, **Wiederherstellen (Strg+Y)**, **Drucken (Strg+P)**,
**Druckvorschau (Strg+Umschalt+P)** sowie **Speichern (Strg+S)** und **Laden (Strg+O)**.

## Updates

Die installierte App fragt beim Start bei GitHub (Repository `PfotenApp-Download`) nach einer neueren Version.
Gibt es eine, zeigt sie die Neuerungen und aktualisiert sich auf Knopfdruck selbst (Download, stille
Installation, Neustart). Ohne Internet passiert nichts. Abschaltbar unter *Hilfe → Beim Start automatisch nach
Updates suchen*; manuell über *Hilfe → Nach Updates suchen*.

**Neue Version veröffentlichen** (testet, baut App und Installer, Git-Tag, Release, Sicherung nach H:):

```
.\veroeffentlichen.ps1 -Version 1.2.0 -Neuerungen "- Was neu ist`n- Was behoben ist"
.\veroeffentlichen.ps1 -Version 1.2.0 -NurBauen        # nur bauen, nichts veröffentlichen
```

## Daten

- Hunde-Daten (installierte App: in `Dokumente\Pfoten App`): `hunde.pfoten` (JSON) plus Ordner `daten\fotos\`.
- Fotos werden beim Import automatisch einheitlich auf 4:3 (max. 1200 × 900 px) zugeschnitten; bei Hochformat etwas
  oberhalb der Mitte, wo meist der Kopf ist. Das Original liegt in `daten\fotos\original\`, mit
  „✂ Zuschnitt anpassen“ lässt sich der Ausschnitt jederzeit neu wählen (auch rückgängig). Beim Speichern wird eine `.bak`-Kopie angelegt.
- Mit „Speichern unter“ lässt sich die Hunde-Datei samt Fotos an einen anderen Ort legen (z. B. Vereins-Laufwerk).

## Grenzen

- Altes Word-Format `.doc` und `.rtf` lassen sich nur öffnen, wenn Microsoft Word installiert ist; `.docx` geht immer.
- Kopf- und Fußzeilen von Word-Dateien bleiben beim Speichern erhalten, werden im Editor aber nicht angezeigt.
- Sehr aufwendige Word-Layouts (Textfelder, mehrspaltiger Satz) werden vereinfacht dargestellt.
- PDF → Word hängt von der PDF ab; eingescannte PDFs (nur Bilder) enthalten keinen Text.
- Ist Microsoft Office doch installiert, kann man im Bereich *Konvertieren* per Häkchen Word/Excel für ein
  originalgetreueres Layout nutzen. Nötig ist das nicht.

## Entwicklung

```
python -m venv .venv
.venv\Scripts\pip install -r requirements.txt
.venv\Scripts\python pfoten_app.py
.venv\Scripts\python tests\selbsttest.py      # Selbsttest (73 Prüfungen)
.venv\Scripts\python -m PyInstaller PfotenApp.spec --noconfirm     # App nach dist\PfotenApp bauen
"%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" installer\PfotenApp.iss   # Installer nach installer\Ausgabe
```
