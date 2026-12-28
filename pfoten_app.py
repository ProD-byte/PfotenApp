"""Startdatei der Pfoten App."""
import sys
import traceback

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QMessageBox

from pfoten import design
from pfoten.gemeinsam import APP_NAME, ORG_NAME, pfoten_icon

def pruefen(ordner):
    """Testet alle Konvertierungen mit test.docx / test.xlsx im Ordner, schreibt pruefen.txt."""
    from pathlib import Path
    from pfoten import konverter
    o = Path(ordner)
    log = []
    for name, fn in (("Word->PDF", lambda: konverter.word_zu_pdf(o / "test.docx", o / "p_word.pdf")),
                     ("PDF->Word", lambda: konverter.pdf_zu_docx(o / "p_word.pdf", o / "p_pdf.docx")),
                     ("Excel->PDF", lambda: konverter.excel_zu_pdf_eigen(o / "test.xlsx", o / "p_excel.pdf")),
                     ("Bilder->PDF", lambda: konverter.bilder_zu_pdf([o / "hund.jpg"], o / "p_bild.pdf"))):
        try:
            fn()
            log.append(f"OK   {name}")
        except Exception as ex:
            log.append(f"FEHL {name}: {ex!r}")
    (o / "pruefen.txt").write_text("\n".join(log), encoding="utf-8")
    return 0 if all(z.startswith("OK") for z in log) else 1


def main():
    try:
        import ctypes
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("PfotenApp.Tierschutz.1")
    except Exception:
        pass
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setOrganizationName(ORG_NAME)
    # Standard-Knöpfe und Druckdialoge auf Deutsch
    from PySide6.QtCore import QLibraryInfo, QLocale, QTranslator
    QLocale.setDefault(QLocale(QLocale.German, QLocale.Germany))
    app._uebersetzer = []
    for name in ("qtbase_de", "qt_de"):
        t = QTranslator(app)
        if t.load(name, QLibraryInfo.path(QLibraryInfo.TranslationsPath)):
            app.installTranslator(t)
            app._uebersetzer.append(t)
    app.setWindowIcon(pfoten_icon())
    design.anwenden(app)

    def fehler(typ, wert, tb):
        text = "".join(traceback.format_exception(typ, wert, tb))
        print(text, file=sys.stderr)
        QMessageBox.critical(None, "Unerwarteter Fehler", f"Es ist ein Fehler aufgetreten:\n\n{wert}\n\n"
                             "Die App läuft weiter. Bitte ggf. speichern und neu starten.")
    sys.excepthook = fehler

    if "--pruefen" in sys.argv:          # Diagnose: Konvertierungen ohne Fenster testen
        sys.exit(pruefen(sys.argv[sys.argv.index("--pruefen") + 1]))

    from pfoten.hauptfenster import Hauptfenster
    fenster = Hauptfenster()
    fenster.show()
    for arg in sys.argv[1:]:
        fenster.oeffnen(arg)
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
