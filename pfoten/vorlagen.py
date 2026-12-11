"""HTML-Vorlagen für Steckbrief, Schutzvertrag, Selbstauskunft, Listen.
Sie werden im Dokumente-Editor geöffnet und können dort frei angepasst,
als Word/PDF gespeichert und gedruckt werden."""
from __future__ import annotations

import datetime as dt

from .gemeinsam import FARBE, esc

LINIE = "_" * 38


def _v(h, k, leer="—"):
    v = h.get(k, "")
    if v is True:
        return "ja"
    if v is False:
        return "nein"
    return esc(v) if str(v).strip() else leer


def _verein_kopf(verein):
    if not verein.get("name"):
        return ""
    teile = [f"<b>{esc(verein['name'])}</b>"]
    for k in ("anschrift", "telefon", "email", "web"):
        if verein.get(k):
            teile.append(esc(verein[k]))
    return f'<p style="font-size:9pt; color:#666; text-align:right">{" · ".join(teile)}</p>'


def _zeilen(paare):
    z = "".join(f'<tr><td width="38%" style="background:#F6E7D8"><b>{esc(a)}</b></td><td>{b}</td></tr>'
                for a, b in paare)
    return f'<table border="1" cellspacing="0" cellpadding="5" width="100%" style="border-collapse:collapse">{z}</table>'


def steckbrief(h, verein, foto):
    bild = ""
    if foto:
        name, b, hoehe = foto
        breite = min(b, 300)
        bild = (f'<p style="text-align:center"><img src="{name}" width="{breite}" '
                f'height="{int(hoehe * breite / max(b, 1))}"></p>')
    geschl = h.get("geschlecht", "")
    eckdaten = _zeilen([
        ("Geschlecht", _v(h, "geschlecht")),
        ("Geboren (ca.)", _v(h, "geburt")),
        ("Rasse", _v(h, "rasse")),
        ("Schulterhöhe", (_v(h, "groesse") + " cm") if h.get("groesse") else "—"),
        ("Gewicht", (_v(h, "gewicht") + " kg") if h.get("gewicht") else "—"),
        ("Kastriert", _v(h, "kastriert")),
        ("Verträglich mit Hunden", _v(h, "vt_hunde")),
        ("Verträglich mit Katzen", _v(h, "vt_katzen")),
        ("Verträglich mit Kindern", _v(h, "vt_kinder")),
        ("Aufenthaltsort", _v(h, "pflegestelle") if h.get("pflegestelle") else f"Rumänien ({_v(h, 'herkunft')})"),
        ("Schutzgebühr", (_v(h, "schutzgebuehr") + " €") if h.get("schutzgebuehr") else "auf Anfrage"),
    ])
    kontakt = ""
    if verein.get("name"):
        satz = (f"Bitte melden Sie sich bei {verein['name']}"
                + (f", Telefon {verein['telefon']}" if verein.get("telefon") else "")
                + (f", E-Mail {verein['email']}" if verein.get("email") else ""))
        if not satz.endswith("."):
            satz += "."
        kontakt = f"<p style='margin-top:8px'><b>Interesse?</b> {esc(satz)}</p>"
    return f"""
{_verein_kopf(verein)}
<h1 style="text-align:center; color:{FARBE}">{esc(h.get('name', ''))} {'♂' if geschl == 'Rüde' else '♀' if geschl == 'Hündin' else ''}</h1>
<p style="text-align:center; font-size:13pt"><i>sucht ein liebevolles Zuhause</i></p>
{bild}
<h3 style="margin-top:6px; margin-bottom:4px">Steckbrief</h3>
{eckdaten}
<h3 style="margin-top:10px; margin-bottom:2px">Über mich</h3>
<p style="margin:0">{_v(h, 'beschreibung', 'Hier eine Beschreibung des Wesens eintragen …')}</p>
<h3 style="margin-top:10px; margin-bottom:2px">Gesundheit</h3>
<p style="margin:0">{_v(h, 'gesundheit', 'Der Hund reist geimpft, gechippt, entwurmt und mit EU-Heimtierausweis aus.')}
Mittelmeercheck: {_v(h, 'mmk_ergebnis', 'wird vor Ausreise gemacht')}.
Die Vermittlung erfolgt nur mit Vorkontrolle und Schutzvertrag.</p>
{kontakt}
"""


def schutzvertrag(h, verein):
    heute = dt.date.today().strftime("%d.%m.%Y")
    vn = esc(verein.get("name") or "[Name des Vereins]")
    va = esc(verein.get("anschrift") or "[Anschrift des Vereins]")
    vv = esc(verein.get("vertreter") or "[Vertreten durch]")
    geb = (_v(h, "schutzgebuehr") + " €") if h.get("schutzgebuehr") else "______ €"
    hund = _zeilen([
        ("Name", _v(h, "name")), ("Name in Rumänien", _v(h, "name_ro")), ("Geschlecht", _v(h, "geschlecht")),
        ("Geboren (ca.)", _v(h, "geburt")), ("Rasse / Farbe", f"{_v(h, 'rasse')} / {_v(h, 'farbe')}"),
        ("Kastriert", _v(h, "kastriert")), ("Chipnummer", _v(h, "chip")),
        ("EU-Heimtierausweis Nr.", _v(h, "pass")), ("Herkunft", _v(h, "herkunft")),
    ])
    uebernehmer = _zeilen([
        ("Name, Vorname", _v(h, "int_name", "")), ("Anschrift", _v(h, "int_adresse", "")),
        ("Telefon", _v(h, "int_telefon", "")), ("E-Mail", _v(h, "int_email", "")),
        ("Ausweis-Nr.", ""),
    ])
    abschnitte = [
        ("Gegenstand", f"Der Verein übergibt dem Übernehmer den oben beschriebenen Hund gegen eine Schutzgebühr von "
                       f"<b>{geb}</b>. Die Schutzgebühr ist kein Kaufpreis; sie dient der Deckung der Kosten für "
                       f"Versorgung, Impfungen, Chip, Ausweis, Untersuchungen und Transport."),
        ("Haltung", "Der Übernehmer verpflichtet sich, den Hund artgerecht zu halten, ausreichend zu ernähren, "
                    "regelmäßig tierärztlich versorgen zu lassen und ihm täglich genügend Auslauf und Kontakt zu "
                    "bieten. Ketten- oder reine Zwingerhaltung ist ausgeschlossen."),
        ("Tierarzt und Gesundheit", "Der Hund wurde nach bestem Wissen gesund übergeben. Für Krankheiten, die bei "
                                    "Übergabe nicht erkennbar waren, übernimmt der Verein keine Haftung."),
        ("Weitergabe", "Der Hund darf ohne schriftliche Zustimmung des Vereins weder verkauft, verschenkt noch "
                       "anderweitig abgegeben werden. Kann der Übernehmer den Hund nicht mehr halten, ist zuerst "
                       "der Verein zu informieren; dieser hilft bei der Suche nach einem neuen Zuhause."),
        ("Kontrollen", "Der Übernehmer ist mit einer Vor- und mindestens einer Nachkontrolle durch den Verein oder "
                       "eine beauftragte Person einverstanden."),
        ("Registrierung", "Der Übernehmer meldet den Hund bei der Gemeinde (Hundesteuer) an, schließt eine "
                          "Haftpflichtversicherung ab und registriert den Chip auf seinen Namen (z. B. TASSO, FINDEFIX)."),
        ("Eingewöhnung", "Der Übernehmer sichert den Hund in den ersten Wochen besonders (Sicherheitsgeschirr, "
                         "doppelte Sicherung, kein Freilauf), da Hunde aus dem Auslandstierschutz oft schreckhaft sind."),
        ("Datenschutz", "Die Daten des Übernehmers werden ausschließlich zur Durchführung dieses Vertrags gespeichert."),
    ]
    text = "".join(f"<h3>§ {i} {esc(t)}</h3><p style='text-align:justify'>{b}</p>"
                   for i, (t, b) in enumerate(abschnitte, start=1))
    return f"""
{_verein_kopf(verein)}
<h1 style="text-align:center">Schutzvertrag</h1>
<p style="text-align:center">für die Vermittlung eines Hundes aus dem Tierschutz in Rumänien</p>
<p>zwischen <b>{vn}</b>, {va}, vertreten durch {vv} – nachfolgend „Verein“ –</p>
<p>und dem Übernehmer – nachfolgend „Übernehmer“:</p>
{uebernehmer}
<h3>Der Hund</h3>
{hund}
{text}
<p style="font-size:9pt; color:#888"><i>Mustertext – bitte vor der Verwendung durch den Verein prüfen und an die
eigenen Vertragsbedingungen anpassen.</i></p>
<p>&nbsp;</p>
<table width="100%" cellpadding="6">
<tr><td width="50%">Ort, Datum: {LINIE[:24]}</td><td>Ort, Datum: {LINIE[:24]}</td></tr>
<tr><td><br><br>{LINIE}<br>Unterschrift Verein</td><td><br><br>{LINIE}<br>Unterschrift Übernehmer</td></tr>
</table>
<p style="font-size:8pt; color:#999">Erstellt am {heute} mit der Pfoten App.</p>
"""


def selbstauskunft(h, verein):
    fragen = [
        ("Angaben zur Person", ["Name, Vorname", "Anschrift", "Telefon", "E-Mail", "Geburtsdatum", "Beruf / Arbeitszeiten"]),
        ("Wohnsituation", ["Haus oder Wohnung? Etage?", "Eigentum oder Miete? Ist der Vermieter mit Hundehaltung "
                           "einverstanden?", "Garten vorhanden? Wie hoch ist der Zaun?", "Wohnlage (Stadt, Land, Straße)"]),
        ("Haushalt", ["Wie viele Personen leben im Haushalt? Alter der Kinder?", "Sind alle mit dem Hund einverstanden?",
                      "Gibt es Allergien?", "Weitere Tiere im Haushalt (Art, Alter, Geschlecht, kastriert?)"]),
        ("Erfahrung und Alltag", ["Hatten Sie schon Hunde? Was ist aus ihnen geworden?",
                                  "Wie viele Stunden wäre der Hund täglich allein?",
                                  "Wer betreut den Hund im Urlaub oder bei Krankheit?",
                                  "Wie stellen Sie sich die Eingewöhnung vor?",
                                  "Sind Sie bereit, eine Hundeschule zu besuchen?"]),
        ("Kosten", ["Können Sie Tierarztkosten, Versicherung und Hundesteuer tragen?",
                    "Sind Sie mit Vor- und Nachkontrolle einverstanden?"]),
    ]
    teile = []
    for titel, liste in fragen:
        teile.append(f"<h3>{esc(titel)}</h3>")
        teile.append('<table border="1" cellspacing="0" cellpadding="6" width="100%" style="border-collapse:collapse">')
        for f in liste:
            teile.append(f'<tr><td width="45%">{esc(f)}</td><td>&nbsp;<br>&nbsp;</td></tr>')
        teile.append("</table>")
    return f"""
{_verein_kopf(verein)}
<h1 style="text-align:center">Selbstauskunft</h1>
<p style="text-align:center">für die Übernahme von <b>{esc(h.get('name', ''))}</b>
{('(Chip ' + esc(h['chip']) + ')') if h.get('chip') else ''}</p>
<p>Vielen Dank für Ihr Interesse! Bitte beantworten Sie die folgenden Fragen ehrlich und ausführlich.
Ihre Angaben helfen uns, das passende Zuhause für unsere Hunde zu finden, und werden vertraulich behandelt.</p>
{''.join(teile)}
<p>&nbsp;</p>
<p>Ich versichere, dass meine Angaben der Wahrheit entsprechen.</p>
<p><br>Ort, Datum: {LINIE[:24]} &nbsp;&nbsp;&nbsp; Unterschrift: {LINIE}</p>
"""


def hundeliste(hunde, filtertext):
    zeilen = "".join(
        f"<tr><td>{_v(h, 'name')}</td><td>{_v(h, 'geschlecht')}</td><td>{_v(h, 'geburt')}</td>"
        f"<td>{_v(h, 'chip')}</td><td>{_v(h, 'status')}</td><td>{_v(h, 'int_name')}</td>"
        f"<td>{_v(h, 'transport_datum')}</td></tr>" for h in hunde)
    return f"""
<h2>Hundeliste – {esc(filtertext)}</h2>
<p>Stand: {dt.date.today().strftime('%d.%m.%Y')} · {len(hunde)} Hunde</p>
<table border="1" cellspacing="0" cellpadding="4" width="100%" style="border-collapse:collapse; font-size:9pt">
<tr style="background:#F6E7D8; font-weight:bold"><td>Name</td><td>Geschl.</td><td>Geboren</td><td>Chip</td>
<td>Status</td><td>Adoptant</td><td>Transport</td></tr>
{zeilen}</table>"""


def transportliste(hunde, verein):
    zeilen = "".join(
        f"<tr><td>{i}</td><td>{_v(h, 'name')}<br><small>{_v(h, 'name_ro', '')}</small></td><td>{_v(h, 'geschlecht')}</td>"
        f"<td>{_v(h, 'chip')}</td><td>{_v(h, 'pass')}</td><td>{_v(h, 'tollwut')}</td><td>{_v(h, 'traces')}</td>"
        f"<td>{_v(h, 'int_name')}<br><small>{_v(h, 'int_telefon', '')}</small></td><td>{_v(h, 'uebergabe_ort')}</td></tr>"
        for i, h in enumerate(hunde, start=1))
    return f"""
{_verein_kopf(verein)}
<h2>Transportliste</h2>
<p>Transport am: {esc(hunde[0].get('transport_datum') or LINIE[:16])} &nbsp;&nbsp; Transporteur:
{esc(hunde[0].get('transporteur') or LINIE[:20])}</p>
<table border="1" cellspacing="0" cellpadding="4" width="100%" style="border-collapse:collapse; font-size:9pt">
<tr style="background:#F6E7D8; font-weight:bold"><td>#</td><td>Hund</td><td>Geschl.</td><td>Chip</td><td>Heimtierausweis</td>
<td>Tollwut</td><td>TRACES</td><td>Adoptant / Pflegestelle</td><td>Übergabe</td></tr>
{zeilen}</table>
<p>&nbsp;</p><p>Übergeben: {LINIE} &nbsp;&nbsp; Empfangen: {LINIE}</p>
"""
