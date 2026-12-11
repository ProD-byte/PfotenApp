"""Startdatei der Pfoten App."""
import sys
import traceback

from PySide6.QtCore import Qt
from PySide6.QtWidgets import QApplication, QMessageBox

from pfoten.gemeinsam import APP_NAME, FARBE, FARBE_HELL, HINTERGRUND, ORG_NAME, pfoten_icon

STIL = f"""
QMainWindow, QWidget {{ font-size: 10pt; }}
QMainWindow {{ background: {HINTERGRUND}; }}
QTabWidget::pane {{ border: none; }}
QTabBar::tab {{ padding: 8px 18px; font-size: 11pt; background: #EFE4D8; border: none; margin-right: 2px;
               border-top-left-radius: 6px; border-top-right-radius: 6px; }}
QTabBar::tab:selected {{ background: {FARBE}; color: white; }}
QToolBar {{ background: {FARBE_HELL}; border: none; padding: 3px; spacing: 3px; }}
QToolBar QToolButton {{ padding: 4px 7px; border-radius: 4px; }}
QToolBar QToolButton:hover {{ background: #EBD3BC; }}
QToolBar QToolButton:checked {{ background: {FARBE}; color: white; }}
QPushButton {{ padding: 5px 12px; border-radius: 5px; background: #EFE4D8; border: 1px solid #DCC8B4; }}
QPushButton:hover {{ background: #EBD3BC; }}
QPushButton#primaer, QPushButton#gross {{ background: {FARBE}; color: white; border: none; font-weight: bold; }}
QPushButton#primaer:hover, QPushButton#gross:hover {{ background: #9C5220; }}
QPushButton#gross {{ padding: 12px 16px; font-size: 11pt; }}
QPushButton:disabled {{ background: #EEE; color: #AAA; }}
#seitenhintergrund {{ background: #D9D4CE; }}
QTextEdit#seite {{ background: white; border: 1px solid #BBB; }}
QLabel#hundename {{ font-size: 20pt; font-weight: bold; color: #3A2E25; }}
QLabel#schritthinweis {{ background: #FFF6E5; border: 1px solid #F0D9A8; border-radius: 6px; padding: 6px 10px; }}
QLabel#hinweis {{ background: {FARBE_HELL}; padding: 4px; color: #5A4A3A; }}
QListWidget {{ background: white; border: 1px solid #DCC8B4; border-radius: 4px; }}
QListWidget::item:selected {{ background: {FARBE}; color: white; }}
QGroupBox {{ font-weight: bold; border: 1px solid #DCC8B4; border-radius: 6px; margin-top: 10px; padding-top: 8px; }}
QGroupBox::title {{ subcontrol-origin: margin; left: 10px; padding: 0 4px; }}
"""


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
    app.setStyle("Fusion")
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
    app.setStyleSheet(STIL)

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
