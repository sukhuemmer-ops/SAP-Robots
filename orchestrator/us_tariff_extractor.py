#!/usr/bin/env python3
"""
CBP Form 7501 (Entry Summary) Extractor
========================================
Liest PDF-Dateien einer Spedition (z. B. Dachser), findet darin die Seite(n)
des "Department of Homeland Security / U.S. Customs and Border Protection
- Entry Summary" (CBP Form 7501) inkl. Continuation Sheets, extrahiert alle
Formularfelder (Kopf- und Positionsdaten) und speichert sie strukturiert in
einer SQLite-Datenbank.

Nutzung:
    python3 cbp7501_extractor.py /pfad/zu/pdfs_oder_einzeldatei.pdf [--db cbp7501.db]

Es werden alle .pdf-Dateien im angegebenen Ordner (rekursiv) bzw. die einzelne
angegebene Datei verarbeitet. Bereits importierte Entry-Nummern + Quelle
werden nicht doppelt gespeichert (Re-Run ist sicher).

G-20 (2026-10-08): Uebernommen aus der eigenstaendigen Desktop-App unter
C:\DEV\Tariff-Database (cbp7501_extractor.py) als Bibliothek fuer das neue
YCONN-Modul "U.S. Tariff" (orchestrator/main.py, Endpunkte unter /us-tariff/...).
Die komplette PDF-Lese-/Parse-Logik (find_cbp_pages, group_cbp_documents,
parse_header, parse_line_items, OCR-Fallback) ist unveraendert aus der
Originaldatei uebernommen. Neu hinzugefuegt (siehe Ende der Datei): eine
"processed_files"-Tabelle zur Nachverfolgung bereits importierter PDFs (fuer
die Web-Oberflaeche) sowie DEFAULT_DB_PATH fuer eine eigene, vom
orchestrator.db getrennte SQLite-Datenbank (us_tariff.db) im selben Ordner,
analog zum Design der Originalapp (eigene Datenbank je Modul).
"""

import argparse
import json
import os
import re
import sqlite3
import sys
from datetime import datetime

import pdfplumber

# OCR-Fallback (optional)
# Installation Windows:
#   pip install pytesseract pdf2image  (oder: pip install pytesseract pymupdf)
#   Tesseract OCR: https://github.com/UB-Mannheim/tesseract/wiki
#   Poppler (nur fuer pdf2image noetig):
#     https://github.com/oschwartz10612/poppler-windows -> Release -> bin/ zu PATH
import subprocess as _subprocess

# --- Tesseract-Pfad automatisch finden (Windows) ---
_tesseract    = None
_TESS_OK      = False
_POPPLER_PATH = None
_OCR_ERR      = ""   # Fehlermeldung fuer Diagnose

try:
    import pytesseract as _tesseract
    import shutil as _shutil
    import glob as _glob

    # Alle bekannten Windows-Installationspfade + dynamische Suche
    _tess_candidates = [
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        r"C:\Users\Public\Tesseract-OCR\tesseract.exe",
        r"C:\Tesseract-OCR\tesseract.exe",
        r"C:\tools\Tesseract-OCR\tesseract.exe",
    ]
    # Dynamisch in AppData und Benutzerordnern suchen
    import os as _os
    for _base in [_os.environ.get("LOCALAPPDATA",""),
                  _os.environ.get("APPDATA",""),
                  _os.environ.get("USERPROFILE",""),
                  _os.environ.get("PROGRAMFILES",""),
                  _os.environ.get("PROGRAMFILES(X86)","")]:
        if _base:
            _tess_candidates.append(_os.path.join(_base, "Tesseract-OCR", "tesseract.exe"))

    _tess_found = _shutil.which("tesseract")
    if not _tess_found:
        for _c in _tess_candidates:
            if _c and _os.path.isfile(_c):
                _tess_found = _c
                break

    if _tess_found:
        _tesseract.pytesseract.tesseract_cmd = _tess_found
    else:
        _OCR_ERR = "Tesseract Binary nicht gefunden (https://github.com/UB-Mannheim/tesseract/wiki)"

    # Tatsaechlich testen ob Tesseract aufrufbar ist
    _tesseract.get_tesseract_version()
    _TESS_OK  = True
    _OCR_ERR  = ""
except Exception as _ex:
    _TESS_OK = False
    if not _OCR_ERR:
        _OCR_ERR = str(_ex)

# --- Poppler-Pfad automatisch finden (Windows, fuer pdf2image) ---
_pdf2img    = None
_PDF2IMG_OK = False
try:
    from pdf2image import convert_from_path as _pdf2img
    import shutil as _shutil, os as _os
    _poppler_candidates = [
        r"C:\Program Files\poppler\Library\bin",
        r"C:\Program Files\poppler\bin",
        r"C:\poppler\bin",
        r"C:\poppler\Library\bin",
        r"C:\tools\poppler\bin",
        r"C:\tools\poppler\Library\bin",
    ]
    # Versionierte Unterordner in C:\poppler\ automatisch finden
    import glob as _glob2
    for _vdir in _glob2.glob(r"C:\poppler\poppler-*\bin") +                  _glob2.glob(r"C:\poppler\poppler-*\Library\bin") +                  _glob2.glob(r"C:\Program Files\poppler\poppler-*\bin"):
        _poppler_candidates.insert(0, _vdir)
    # Dynamisch in PATH-Verzeichnissen und Benutzerordnern suchen
    for _base in [_os.environ.get("LOCALAPPDATA",""),
                  _os.environ.get("APPDATA",""),
                  _os.environ.get("USERPROFILE",""),
                  "C:\\",
                  "C:\\Program Files"]:
        if _base:
            for _sub in ["poppler\\bin", "poppler\\Library\\bin",
                         "poppler-*\\bin", "poppler-*\\Library\\bin"]:
                import glob as _glob
                for _g in _glob.glob(_os.path.join(_base, _sub)):
                    _poppler_candidates.append(_g)

    if _shutil.which("pdftoppm"):
        _POPPLER_PATH = None   # bereits in PATH
        _PDF2IMG_OK   = True
    else:
        for _c in _poppler_candidates:
            if _c and _os.path.isfile(_os.path.join(_c, "pdftoppm.exe")):
                _POPPLER_PATH = _c
                _PDF2IMG_OK   = True
                break
        if not _PDF2IMG_OK:
            _OCR_ERR = (_OCR_ERR + " | " if _OCR_ERR else "") + ("Poppler fehlt. Bitte: pip install pymupdf  ODER Poppler: https://github.com/oschwartz10612/poppler-windows")
except ImportError:
    pass

# --- PyMuPDF (kein Poppler noetig) ---
_fitz   = None
_FITZ_OK = False
try:
    import fitz as _fitz
    _FITZ_OK = True
except ImportError:
    pass

_OCR_AVAILABLE = _TESS_OK and (_PDF2IMG_OK or _FITZ_OK)


def _preprocess_ocr_image(img):
    """Verbessert Bildqualität vor OCR: Graustufen, Kontrast, Schärfe.
    Rückgabe: (original_img, preprocessed_img) – beide werden probiert."""
    try:
        from PIL import ImageEnhance as _IE, ImageFilter as _IF, ImageOps as _IO
        # Graustufen
        gray = img.convert("L")
        # Kontrast erhöhen
        gray = _IE.Contrast(gray).enhance(2.0)
        # Schärfe erhöhen
        gray = _IE.Sharpness(gray).enhance(2.0)
        # Leichter Unschärfe-Erweiterungsfilter (Noise reduction)
        gray = gray.filter(_IF.MedianFilter(size=3))
        return gray
    except Exception:
        return img


def _ocr_page(pdf_path, page_index, dpi=300):
    """Extrahiert Text einer Bildseite via Tesseract OCR.
    Bevorzugt PyMuPDF/fitz (kein Poppler noetig), Fallback auf pdf2image+Poppler.

    Versucht mehrere Strategien bei schlechter Bildqualität:
    - Erst 300 DPI + Bildvorverarbeitung + PSM 6
    - Dann PSM 3 (automatisch)
    - Dann PSM 12 (sparse text) bei sehr wenig Text
    - Dann 400 DPI als letzter Versuch
    """
    if not _TESS_OK or not (_FITZ_OK or _PDF2IMG_OK):
        return ""

    def _render_page(render_dpi):
        """Rendert eine PDF-Seite als PIL-Image."""
        if _FITZ_OK:
            doc = _fitz.open(pdf_path)
            page = doc[page_index]
            mat = _fitz.Matrix(render_dpi / 72, render_dpi / 72)
            pix = page.get_pixmap(matrix=mat)
            import io
            from PIL import Image as _PILImage
            img = _PILImage.open(io.BytesIO(pix.tobytes("png")))
            doc.close()
            return img
        elif _PDF2IMG_OK:
            kw = {"first_page": page_index + 1, "last_page": page_index + 1,
                  "dpi": render_dpi}
            if _POPPLER_PATH:
                kw["poppler_path"] = _POPPLER_PATH
            imgs = _pdf2img(pdf_path, **kw)
            return imgs[0] if imgs else None
        return None

    def _run_ocr(img, config):
        """Führt Tesseract aus und normiert das Ergebnis."""
        raw = _tesseract.image_to_string(img, lang="eng", config=config)
        raw = re.sub(r"(\d),(\d{2})(?!\d)", r"\1.\2", raw)
        return raw

    def _staged_ocr(img):
        """Stufen 1-5: DPI-/PSM-Eskalation wie bisher, MIT den fruehen
        Returns (reine Laengen-Heuristik) fuer die Normalfall-Performance.
        G-47: ausgelagert in eine innere Funktion, damit die (immer
        ausgefuehrte) Rotations-Pruefung unten das Ergebnis UNABHAENGIG
        davon bekommt, bei welcher Stufe fruehzeitig zurueckgegeben wurde -
        vorher lag der Rotations-Code NACH Stufe 5 und wurde daher nie
        erreicht, wenn (wie im Garbled-Rotations-Fall) schon Stufe 1 die
        Laengen-Schwelle erfuellte."""
        # Stufe 1: Vorverarbeitetes Bild + PSM 6
        img_pre = _preprocess_ocr_image(img)
        raw = _run_ocr(img_pre, "--psm 6")
        if len(raw.strip()) >= 80:
            return raw, img

        # Stufe 2: PSM 3 (auto-detect layout)
        raw3 = _run_ocr(img_pre, "--psm 3")
        if len(raw3.strip()) > len(raw.strip()):
            raw = raw3
        if len(raw.strip()) >= 80:
            return raw, img

        # Stufe 3: Originalbild (ohne Preprocessing) + PSM 3
        raw_orig = _run_ocr(img, "--psm 3")
        if len(raw_orig.strip()) > len(raw.strip()):
            raw = raw_orig
        if len(raw.strip()) >= 80:
            return raw, img

        # Stufe 4: PSM 12 (sparse text, gut bei Form-Seiten mit wenig Fließtext)
        raw12 = _run_ocr(img_pre, "--psm 12")
        if len(raw12.strip()) > len(raw.strip()):
            raw = raw12
        if len(raw.strip()) >= 30:
            return raw, img

        # Stufe 5: Höhere Auflösung (400 DPI) als letzter Versuch
        img_hq = _render_page(400)
        if img_hq:
            img_hq_pre = _preprocess_ocr_image(img_hq)
            raw_hq = _run_ocr(img_hq_pre, "--psm 6")
            if not raw_hq.strip():
                raw_hq = _run_ocr(img_hq_pre, "--psm 3")
            if len(raw_hq.strip()) > len(raw.strip()):
                raw = raw_hq
                img = img_hq
        return raw, img

    try:
        img = _render_page(dpi)
        if img is None:
            return ""

        raw, img_hq = _staged_ocr(img)

        # Stufe 6 (G-47, 2026-10-15): Nutzer-Meldung "noch eine PDF-Datei
        # konnte nicht gelesen werden" - Ursache: ein eingescanntes CBP-Bill-
        # Formular (DUTY/INTEREST-Nachzahlung), dessen Seiteninhalt um 90 Grad
        # GEDREHT ist (die PDF selbst traegt keine Rotations-Metadaten - das
        # Papier wurde offenbar quer eingescannt). Tesseract liest das
        # Formular dadurch zeichenweise falsch herum und liefert reichlich
        # (>=80 Zeichen, also schon in Stufe 1 "erfolgreich" zurueckgegeben),
        # aber komplett UNLESBAREN Buchstabensalat ("= / 3 ! ~N / tae BY 5 /
        # ...") statt des echten Inhalts - weder "DEPARTMENT OF HOMELAND
        # SECURITY" noch sonst ein CBP-Kennwort kommt vor, die Seite wird
        # daher als "kein CBP-Kennzeichen" komplett uebersprungen und der
        # Beleg geht verloren. Bestaetigt an echtem Beleg
        # 60397828_U52-16525969.pdf (CBP-Bill-Form, Entry U52-1652569-6):
        # Tesseracts eigene Ausrichtungserkennung (image_to_osd) meldet hier
        # zuverlaessig "Rotate: 90" noetig; nach Korrektur-Rotation liefert
        # OCR sauberen, englischen Fließtext ("U.S. Customs and Border
        # Protection", "For Bill inquiries, ...").
        # Fix: NACH dem regulaeren 5-Stufen-Ergebnis wird einmalig (schnell,
        # kein vollstaendiger Re-OCR-Durchlauf) per OSD geprueft, ob eine
        # Rotation noetig erscheint - nur wenn das bisherige Ergebnis NICHT
        # als CBP-Seite erkennbar ist (die ueberwiegende Mehrheit der Seiten,
        # die schon beim regulaeren Durchlauf erfolgreich erkannt wurden,
        # bleibt dadurch unangetastet und zahlt keine Mehrkosten). Nur dann
        # wird EIN zusaetzlicher OCR-Durchlauf auf dem rotierten Bild
        # versucht; das Ergebnis wird nur uebernommen, wenn es (anders als
        # das bisherige) tatsaechlich als CBP-Seite erkennbar ist.
        try:
            _already_cbp = False
            if raw.strip():
                _nraw = _norm(raw)
                _already_cbp = (
                    ("DEPARTMENTOFHOMELANDSECURITY" in _nraw and "ENTRYSUMMARY" in _nraw)
                    or "CBPFORM7501" in _nraw
                    or "CBPBILLFORM" in _nraw
                    or _cbp_fuzzy_match(_nraw)[0]
                )
            if not _already_cbp:
                _osd_img = img_hq if img_hq else img
                _osd = _tesseract.image_to_osd(_osd_img)
                _m_rot = re.search(r"Rotate:\s*(\d+)", _osd)
                _rot_deg = int(_m_rot.group(1)) if _m_rot else 0
                if _rot_deg:
                    # Tesseracts "Rotate: N" ist die noetige Drehung im
                    # Uhrzeigersinn, um das Bild aufzurichten - PIL.rotate()
                    # dreht positiv gegen den Uhrzeigersinn, daher negiert.
                    _rimg = (img_hq or img).rotate(-_rot_deg, expand=True)
                    _rimg_pre = _preprocess_ocr_image(_rimg)
                    raw_rot = _run_ocr(_rimg_pre, "--psm 6")
                    if not raw_rot.strip():
                        raw_rot = _run_ocr(_rimg_pre, "--psm 3")
                    if raw_rot.strip():
                        _nraw_rot = _norm(raw_rot)
                        _rot_is_cbp = (
                            ("DEPARTMENTOFHOMELANDSECURITY" in _nraw_rot and "ENTRYSUMMARY" in _nraw_rot)
                            or "CBPFORM7501" in _nraw_rot
                            or "CBPBILLFORM" in _nraw_rot
                            or _cbp_fuzzy_match(_nraw_rot)[0]
                        )
                        if _rot_is_cbp:
                            raw = raw_rot
        except Exception:
            pass

        return raw
    except Exception:
        return ""


# --------------------------------------------------------------------------
# 1. CBP-Seiten in der PDF finden
# --------------------------------------------------------------------------


def _norm(s):
    """Entfernt Leerzeichen und macht Großbuchstaben - hilft, da pdfplumber
    manchmal Leerzeichen aus Überschriften entfernt (DEPARTMENTOFHOMELAND...)."""
    return re.sub(r"\s+", "", s or "").upper()


def _is_meaningful_text(text, min_chars=50):
    """Prüft ob pdfplumber tatsächlich sinnvollen Text extrahiert hat.
    Bilder-PDFs liefern manchmal leere Strings, manchmal Metadaten-Fragmente
    (z.B. 'Form1' oder 'Background') die kein echtes Dokument beschreiben.
    Wir fordern mindestens min_chars Zeichen mit Buchstaben/Ziffern.

    G-20 (2026-10-08): Bugfix nach Nutzer-Meldung - manche Spediteur-PDFs
    haben eine Schriftart ohne gueltige ToUnicode-Zuordnung (Zeichen-Codes
    lassen sich nicht in lesbare Buchstaben uebersetzen). pdfplumber liefert
    dann trotzdem lange "Text"-Strings zurueck, nur bestehen sie aus
    Platzhaltern wie '(cid:12)(cid:7)...' statt echtem Text. Die reine
    Laengen-Pruefung oben haelt das faelschlich fuer "genug Text gefunden"
    und loest den OCR-Fallback NIE aus, obwohl die Seite de facto genauso
    unlesbar ist wie ein eingescanntes Bild. Fix: Seiten mit auffaellig
    vielen '(cid:'-Platzhaltern gelten explizit als NICHT aussagekraeftig,
    damit OCR (sofern verfuegbar) greift."""
    stripped = re.sub(r'\s+', '', text or '')
    if len(stripped) < min_chars:
        return False
    if stripped.count('(cid:') > len(stripped) * 0.02:
        return False
    return True


def _cbp_fuzzy_match(norm_text):
    """Prüft ob der OCR-Text wahrscheinlich eine CBP-Seite beschreibt,
    auch wenn Tesseract einzelne Zeichen falsch erkannt hat.

    Strategie:
    1. Exakter Match (wie bisher)
    2. Partial Match: Teile der Schlüsselphrase erkannt
    3. Fuzzy: Typische CBP-Schlüsselwörter die immer erscheinen
    """
    # Exakter Match
    if (("DEPARTMENTOFHOMELANDSECURITY" in norm_text and "ENTRYSUMMARY" in norm_text)
            or "CBPFORM7501" in norm_text):
        return True, "exact"

    # Partial Match: OCR verwechselt häufig O/0, I/1, S/5, B/8 etc.
    # "DEPARTMENTOFHOMELAND" ohne "SECURITY", kombiniert mit anderen Kennzeichen
    cbp_keywords = [
        "DEPARTMENTOFHOMELAND",   # oft reicht das
        "ENTRYSUMMARY",
        "FORM7501",
        "CBPFORM",
        "U.S.CUSTOMSANDBORDER",
        "USCUSTOMSANDBORDER",
        "BORDERPROTECTION",
        "ENTRY SUMMARY",         # mit Leerzeichen (aus raw text)
    ]
    norm_raw = norm_text  # normiert (keine Leerzeichen)

    # Mindestens 2 der CBP-Keywords → wahrscheinlich CBP-Seite
    hits = sum(1 for kw in cbp_keywords if re.sub(r'\s+', '', kw) in norm_raw)
    if hits >= 2:
        return True, f"fuzzy({hits} keywords)"

    # Typische Formularfelder die immer auf CBP 7501 erscheinen
    field_keywords = [
        "FILINGCODE", "FILERCODE", "ENTRYTYPE", "FILERCODEENTRYNO",
        "SURETY", "BONDTYPE", "PORTCODE", "IMPORTINGCARRIER",
        "MODEOFTRANSPORT", "COUNTRYOFORIGIN", "HTSNUMBER",
        "DUTIESANDTAXES", "ENTEREDVALUE", "MERCHANDISEPROCESSING",
    ]
    field_hits = sum(1 for kw in field_keywords if kw in norm_raw)
    if field_hits >= 3:
        return True, f"fields({field_hits} field keywords)"

    return False, ""


def _is_cbp_bill_page(norm_text):
    """G-29 (2026-10-13): Erkennt eine CBP-Nachzahlungs-/Zinsrechnung ("CBP
    Bill Form" - Benachrichtigung ueber eine Schuld gemaess 19 CFR 24.3a(d),
    z.B. nachtraeglich festgesetzte Zoelle/Gebuehren samt Zinsen zu einem
    bereits abgefertigten Entry). Dieses Formular hat eine voellig andere
    Struktur als die Entry-Summary-Hauptseite (keine Warenpositionen, kein
    Block 44 "Total") - ohne diese Erkennung wuerde find_cbp_pages() es
    faelschlich als Entry-Summary-Hauptseite einstufen (trifft genug
    generische CBP-Stichworte wie "U.S. Customs and Border Protection") und
    die Plausibilitaetspruefung wuerde sinnlos auf "kein Total" laufen,
    obwohl die PDF korrekt gelesen wurde - nur eben kein Entry Summary ist.
    Bestaetigt an echtem Beleg U5216578570_DUTY_INTEREST_CBP_Invoice."""
    return (
        "CBPBILLFORM" in norm_text
        or "THISBILLISANOTICEOFDEBT" in norm_text
        or ("REVENUEDIVISION" in norm_text and "WORKTICKETNO" in norm_text)
    )


def _is_cbp_bond_page(norm_text):
    """G-39 (2026-10-14): Nutzer-Meldung "PDF zeigt 'kein Total'" bei Entry
    U52-1654622-1 - trotz einwandfrei lesbarer Entry-Summary-Hauptseite
    (Block 44 Total 5,763.28 wurde korrekt erkannt, duty_check_status="ok").
    Ursache: dasselbe PDF enthielt zusaetzlich einen eBond-Papierbeleg
    ("**** This bond was electronically filed with CBP via eBond. This
    document serves as a paper receipt. ****" / "CUSTOMS BOND" / "19 CFR
    Part 113"), der denselben Entry-Namen referenziert ("Identification of
    transaction secured by this bond: U5216546221"), aber eine voellig
    andere Formularstruktur hat (keine Warenpositionen, kein Block-44-
    Total). find_cbp_pages() stufte ihn - mangels "CONTINUATION SHEET"-
    Kennzeichen UND mangels Erkennung als CBP-Bill-Form (_is_cbp_bill_page
    passt nicht, voellig andere Stichworte) - faelschlich als EIGENE,
    zusaetzliche Entry-Summary-Hauptseite ein. Die dadurch entstandene
    zweite (leere) Dokumentgruppe hatte denselben filer_code_entry_no,
    wodurch save_document() (G-33-Dedup-Pfad) den korrekten Header der
    echten Hauptseite mit dem leeren Bond-Ergebnis (duty_check_status=
    "no_total") UEBERSCHRIEB. Fix: analog zur Privacy-Act-Statement-
    Ausschlussregel wird die Bond-Seite komplett aus cbp_pages
    ausgeschlossen (sie traegt ohnehin keine Entry-Summary-Daten, die wir
    brauchen - anders als die CBP-Bill-Form, die als eigener Beleg-Typ
    sinnvoll separat gespeichert wird)."""
    return (
        "ELECTRONICALLYFILEDWITHCBPVIAEBOND" in norm_text
        or ("CUSTOMSBOND" in norm_text and "19CFRPART113" in norm_text)
    )


def _is_cbp_3461_page(norm_text):
    """G-46 (2026-10-15): Nutzer-Meldung "immer noch Abweichung bei PDF
    Import" bei den neuen "336-"/DHL-Broker-Format-PDFs (Broker "RadixGrpInt
    DBA DHL GLBL FWDG", Formularrevision "(5/22)"). Diese PDF-Pakete enthalten
    zusaetzlich eine CBP Form 3461 "ENTRY/IMMEDIATE DELIVERY"-Seite (Vorab-
    Abfertigungsantrag vor der eigentlichen Entry Summary) - formal eine
    CBP-Seite (enthaelt "DEPARTMENT OF HOMELAND SECURITY", "U.S. Customs and
    Border Protection" etc., trifft also >=2 generische Fuzzy-Keywords), aber
    KEINE Entry-Summary-Hauptseite: keine Warenpositionen, kein Block-44-
    Total. Druckt die Entry-Nummer aber VOLLSTAENDIG mit Bindestrich
    ("4. ENTRY NUMBER 336-3060480-4"), waehrend die echte Entry-Summary-
    Hauptseite im selben PDF (wegen des Leerzeichen-statt-Bindestrich-Formats,
    siehe ROW_1_7) die Entry-Nummer nur mit Mehrfach-Fallback findet. Ohne
    diese Ausschlussregel wuerde find_cbp_pages() die Form-3461-Seite
    faelschlich als ZWEITE, eigene Entry-Summary-Hauptseite einstufen -
    dadurch entsteht eine leere Phantom-Dokumentgruppe UNTER DER KORREKTEN
    Entry-Nummer, die via save_document()-Dedup-Pfad (G-33) die echten,
    korrekt berechneten Zoll-/Gebuehrendaten ueberschreibt oder dupliziert.
    Analog zur Bond-/Privacy-Act-Statement-Ausschlussregel wird die Form-
    3461-Seite komplett aus cbp_pages ausgeschlossen (sie traegt ohnehin
    keine Entry-Summary-Warenpositionen oder -Summen)."""
    return (
        "ENTRY/IMMEDIATEDELIVERY" in norm_text
        or "CBPFORM3461" in norm_text
    )


def find_cbp_pages(pdf, verbose=False, pdf_path=None, force_ocr_all=False):
    """Liefert eine Liste von Dicts {index, layout_text, plain_text, is_continuation}
    fuer alle Seiten, die zum CBP Form 7501 gehoeren.

    layout_text (Spalten erhalten) wird fuer die Kopf-Tabellen-Felder genutzt,
    plain_text (natuerlicher Lesefluss) fuer Summen-/Deklarationsblock und
    Warenpositionen, da dort die Spaltenausrichtung stark variiert.

    Parameter:
        force_ocr_all: True = OCR auf JEDER Seite erzwingen (Fallback bei
                       image-only PDFs wo pdfplumber Bild-Metadaten als
                       'Text' zurückgibt und OCR daher nicht ausgelöst wird).
    """
    pages = []
    # OCR-Steuerung: Wann wird OCR ausgelöst?
    #   Normalfall (force_ocr_all=False):
    #     (a) pdfplumber findet keinen bedeutungsvollen Text (< 50 Zeichen), UND
    #     (b) OCR wurde noch nicht verwendet ODER letzte Seite war CBP
    #   Fallback (force_ocr_all=True):
    #     Jede Seite wird per OCR geprüft, unabhängig vom pdfplumber-Ergebnis.
    #     Wird aktiviert wenn erster Durchlauf 0 CBP-Seiten fand.
    _cbp_ever_found = False
    _last_page_was_cbp = False

    for i, page in enumerate(pdf.pages):
        plain_text = page.extract_text() or ""
        # G-51 (2026-10-15): merkt sich, ob plain_text am Ende aus OCR stammt
        # (statt aus pdfplumber) - wird im page-Dict mitgegeben, damit
        # process_pdf() bei einer spaeteren Plausibilitaets-Abweichung weiss,
        # ob ein hochaufgeloester Re-OCR-Versuch ueberhaupt sinnvoll ist
        # (bei echtem PDF-Text waere ein Re-OCR nutzlos).
        _used_ocr = False

        # Entscheide ob OCR nötig/sinnvoll ist
        _text_ok = _is_meaningful_text(plain_text)  # pdfplumber hat echten Text

        if pdf_path and _OCR_AVAILABLE:
            if force_ocr_all:
                # Immer OCR – auch wenn pdfplumber etwas liefert (könnten
                # Metadaten/Formularrahmen sein, kein echter Seitentext)
                ocr_text = _ocr_page(pdf_path, i)
                if ocr_text.strip():
                    # Nimm das längere Ergebnis: pdfplumber ODER OCR
                    if len(ocr_text.strip()) > len(plain_text.strip()):
                        plain_text = ocr_text
                        _used_ocr = True
                        if verbose:
                            print(f"  [Seite {i+1:>3}] [force-OCR] "
                                  f"OCR ersetzt pdfplumber ({len(ocr_text)} Zeichen)")
                    elif not _text_ok:
                        plain_text = ocr_text
                        _used_ocr = True
                        if verbose:
                            print(f"  [Seite {i+1:>3}] [force-OCR] "
                                  f"OCR ergänzt ({len(ocr_text)} Zeichen)")
            elif not _text_ok:
                # Standard: OCR nur wenn pdfplumber nichts Sinnvolles liefert
                _should_ocr = (not _cbp_ever_found) or _last_page_was_cbp
                if _should_ocr:
                    ocr_text = _ocr_page(pdf_path, i)
                    if ocr_text.strip():
                        plain_text = ocr_text
                        _used_ocr = True
                        if verbose:
                            print(f"  [Seite {i+1:>3}] OCR angewendet "
                                  f"({len(ocr_text)} Zeichen)")
                elif verbose:
                    print(f"  [Seite {i+1:>3}] OCR übersprungen "
                          f"(CBP bereits gefunden, Seite nicht direkt nach CBP-Block)")

        norm_p = _norm(plain_text)

        # CBP-Erkennung: erst exakt, dann fuzzy (für rauschartige OCR-Ausgabe)
        _cbp_exact = (
            ("DEPARTMENTOFHOMELANDSECURITY" in norm_p and "ENTRYSUMMARY" in norm_p)
            or "CBPFORM7501" in norm_p
        )
        _cbp_candidate = _cbp_exact
        _match_method = "exact" if _cbp_exact else ""

        if not _cbp_candidate:
            _fuzzy_match, _match_method = _cbp_fuzzy_match(norm_p)
            _cbp_candidate = _fuzzy_match

        # Layout-Extraktion nur für CBP-Kandidaten (teuer, Stufe 2)
        if _cbp_candidate:
            layout_text = page.extract_text(layout=True) or ""
            # Bei OCR-Text ist layout_text = plain_text (kein Layout-Modus möglich)
            if not _is_meaningful_text(layout_text):
                layout_text = plain_text
        else:
            layout_text = plain_text

        norm_l = _norm(layout_text)

        # Finale CBP-Prüfung: layout_text ODER plain_text
        is_cbp_l, mm_l = _cbp_fuzzy_match(norm_l)
        is_cbp_p, mm_p = _cbp_fuzzy_match(norm_p)
        is_cbp = is_cbp_l or is_cbp_p
        match_info = mm_l or mm_p or _match_method

        # G-25 (2026-10-12): Die ganzseitige "PRIVACY ACT STATEMENT"-Rechts-
        # belehrung (haeufig am Ende eines CBP-Form-7501-Pakets beigefuegt)
        # enthaelt CBP-Stichworte ("CBP Form 7501", "DHS") und wird daher
        # faelschlich als CBP-Seite erkannt - obwohl sie weder Kopf- noch
        # Positionsdaten enthaelt. Ohne "CONTINUATION SHEET"-Kennzeichen
        # wuerde group_cbp_documents() sie als neue (leere) Hauptseite
        # einstufen und eine sinnlose Phantom-Dokumentgruppe erzeugen.
        # Hier daher explizit ausschliessen, wenn sie den Seitenanfang
        # dominiert und kein echtes Formular-Kennzeichen vorhanden ist.
        if is_cbp and "CONTINUATIONSHEET" not in norm_l and "CONTINUATIONSHEET" not in norm_p:
            # G-37 (2026-10-13): startswith() verfehlte die Seite, wenn OCR
            # vor "PRIVACY ACT STATEMENT" zusaetzliches Stoerzeichen-Rauschen
            # einfuegt (echtes Beispiel: "Boas PRIVACY ACT STATEMENT:..." statt
            # "PRIVACY ACT STATEMENT"). Da dieser Text auf der reinen Rechts-
            # belehrungsseite ohnehin als Ganzes den Seitenanfang dominiert,
            # genuegt ein Vorkommen innerhalb der ersten ~60 Zeichen statt
            # eines exakten Zeilenanfangs.
            if "PRIVACYACTSTATEMENT" in norm_p[:60] or "PRIVACYACTSTATEMENT" in norm_l[:60]:
                is_cbp = False
            # G-39 (2026-10-14): analog ausgeschlossen - eBond-Papierbeleg
            # (siehe _is_cbp_bond_page()-Docstring). Im Gegensatz zur
            # Privacy-Act-Statement-Seite dominiert der Erkennungstext hier
            # nicht zwingend den Seitenanfang (Bond-Formular-Kopfzeilen
            # koennen davor stehen), daher wird die GESAMTE Seite durchsucht.
            elif _is_cbp_bond_page(norm_p) or _is_cbp_bond_page(norm_l):
                is_cbp = False
            # G-46 (2026-10-15): analog ausgeschlossen - CBP Form 3461
            # "ENTRY/IMMEDIATE DELIVERY"-Seite (siehe _is_cbp_3461_page()-
            # Docstring).
            elif _is_cbp_3461_page(norm_p) or _is_cbp_3461_page(norm_l):
                is_cbp = False

        if not is_cbp:
            _last_page_was_cbp = False
            if verbose:
                preview = (plain_text[:120] or layout_text[:120]).replace("\n", " / ")
                print(f"  [Seite {i+1:>3}] UEBERSPRUNGEN (kein CBP-Kennzeichen). "
                      f"Textanfang: {preview!r}")
            continue

        # CBP-Seite gefunden → Flags setzen
        _cbp_ever_found = True
        _last_page_was_cbp = True
        is_cont = "CONTINUATIONSHEET" in norm_l or "CONTINUATIONSHEET" in norm_p
        # G-29 (2026-10-13): CBP-Nachzahlungs-/Zinsrechnung ("CBP Bill Form")
        # ist formal eine CBP-Seite, aber KEIN Entry Summary - eigene
        # Erkennung, damit process_pdf() sie separat behandeln kann statt
        # sinnlos auf Warenpositionen/Block-44-Total zu pruefen.
        is_bill = _is_cbp_bill_page(norm_l) or _is_cbp_bill_page(norm_p)
        pages.append({
            "index": i,
            "layout_text": layout_text,
            "plain_text": plain_text,
            "is_continuation": is_cont and not is_bill,
            "is_bill": is_bill,
            "used_ocr": _used_ocr,
        })
        if verbose:
            marker = ("CBP-Rechnung (Bill Form)" if is_bill else
                       "Continuation Sheet" if is_cont else "Entry Summary (Hauptseite)")
            print(f"  [Seite {i+1:>3}] CBP-Seite erkannt: {marker} [{match_info}]")
            preview = plain_text[:200].replace("\n", " / ")
            print(f"           Textanfang: {preview!r}")
    return pages


def group_cbp_documents(cbp_pages, verbose=False):
    """Gruppiert aufeinanderfolgende CBP-Seiten zu einem logischen Dokument:
    eine Hauptseite (Entry Summary) gefolgt von 0..n Continuation Sheets.

    Erkennung einer Continuation Sheet ist zweistufig: primaer ueber den Text
    "CONTINUATION SHEET" in der Seite, sekundaer (Fallback) ueber die Position
    im Dokument - eine Seite OHNE erkennbares Formular-Kopf-Raster (Felder 1-26)
    aber MIT CBP-Kennzeichen wird als Continuation Sheet behandelt, damit
    Positionen auf solchen Seiten nicht als eigenes Dokument (ohne Entry-Nr.)
    gespeichert werden.

    G-40 (2026-10-14): Nutzer-Meldung "PDF nicht vollstaendig gelesen" bei
    Entry U52-1655280-7 - wieder dasselbe Symptom wie G-25/G-37/G-39
    ("kein Total" trotz korrekt lesbarer Hauptseite). Ursache diesmal: der
    Spediteur/Verzollungssoftware-Export druckt zusaetzliche Positionen
    NICHT auf einer "ENTRY SUMMARY CONTINUATION SHEET"-Vorlage, sondern
    wiederholt stattdessen die komplette "ENTRY SUMMARY"-Hauptseiten-
    Vorlage (gleicher Kopf, gleiche Entry-Nr., aber TOTALS-Block leer) -
    bestaetigt an 3 aufeinanderfolgenden Seiten mit identischem
    "U52-1655280-7" im Feld 1, von denen nur die ERSTE das ausgefuellte
    Block-40-Total (68.00) trug. Ohne Erkennung wurden alle 3 als
    SEPARATE Dokumente gezaehlt (is_continuation=False, da kein
    "CONTINUATION SHEET"-Text vorhanden) - die beiden totallosen
    "Phantom-Hauptseiten" ueberschrieben danach ueber den Dedup-Update-Pfad
    (G-33, gleiche Entry-Nr. + Quelldatei) das korrekte Ergebnis der
    echten Hauptseite. Fix: eine Seite ohne "CONTINUATION SHEET"-Kennzeichen
    wird TROTZDEM als Folgeseite des aktuellen Dokuments behandelt, wenn
    ihre eigene Filer-Code/Entry-Nr. (Feld 1) mit der des bereits
    gefundenen Hauptseite uebereinstimmt - eine andere/neue Entry-Nr. (oder
    keine erkennbare) startet weiterhin zuverlaessig ein neues Dokument."""
    docs = []
    current = None
    current_entry_no = None
    for p in cbp_pages:
        treat_as_continuation = p["is_continuation"]
        if not treat_as_continuation and current is not None and current.get("main") is not None:
            _page_header = parse_header(p["layout_text"], p["plain_text"])
            _page_entry_no = _page_header.get("filer_code_entry_no")
            # G-46 (2026-10-15): Nutzer-Meldung "immer noch Abweichung" bei
            # Entry 336-3060476-2 - diese "336"/DHL-Broker-Format-PDF enthaelt
            # VIER GENUINE, vollstaendige Entry-Summary-Teil-Pakete (je eigene
            # Hauptseite MIT ausgefuelltem Block-40-Total UND eigenem
            # Continuation Sheet), die zufaellig/absichtlich ALLE dieselbe
            # Entry-Nr. tragen (z.B. mehrere Teil-Sendungen/Rechnungsgruppen
            # desselben Entries). Die urspruengliche G-40-Regel (siehe
            # Docstring oben) wurde fuer den GEGENTEILIGEN Fall entworfen -
            # LEERE Phantom-Hauptseiten OHNE eigenes Total, die faelschlich
            # als Folgeseite der vorigen (echten) Hauptseite erkannt werden
            # sollen. Ohne Unterscheidung wurden hier alle 4 echten Teil-
            # Pakete zu EINEM Dokument verschmolzen - nur das Total der
            # ERSTEN Hauptseite (132.57) wurde verwendet, waehrend die
            # Positionssumme ALLER 4 Pakete (45 Positionen, zusammen >57.000
            # USD) addiert wurde, was eine riesige Phantom-Abweichung erzeugte
            # (bestaetigt: duty_check_diff 57.411,00 USD). Fix: nur dann als
            # Folgeseite behandeln, wenn die Kandidaten-Seite KEIN eigenes
            # Block-40-Total hat (genau das urspruengliche G-40-Szenario) -
            # hat sie ein eigenes Total, ist es ein eigenstaendiges,
            # vollstaendiges Teil-Paket und beginnt ein neues Dokument.
            if (_page_entry_no and _page_entry_no == current_entry_no
                    and not _page_header.get("grand_total")):
                treat_as_continuation = True
                if verbose:
                    print(f"  [Gruppierung] Seite {p['index']+1}: keine "
                          f"'CONTINUATION SHEET'-Kennzeichnung, aber gleiche "
                          f"Entry-Nr. ({_page_entry_no}) wie aktuelle "
                          f"Hauptseite und KEIN eigenes Total -> als "
                          f"Folgeseite behandelt (G-40)")
            elif verbose and _page_entry_no and _page_entry_no == current_entry_no:
                print(f"  [Gruppierung] Seite {p['index']+1}: gleiche "
                      f"Entry-Nr. ({_page_entry_no}) wie aktuelle Hauptseite, "
                      f"aber eigenes Total ({_page_header.get('grand_total')}) "
                      f"vorhanden -> eigenstaendiges neues Dokument (G-46)")

        if not treat_as_continuation:
            if current:
                docs.append(current)
            current = {"main": p, "continuations": []}
            _main_header = parse_header(p["layout_text"], p["plain_text"])
            current_entry_no = _main_header.get("filer_code_entry_no")
        else:
            if current is None:
                current = {"main": None, "continuations": []}
            current["continuations"].append(p)
        if verbose:
            kind = "Continuation" if treat_as_continuation else "Hauptseite"
            print(f"  [Gruppierung] Seite {p['index']+1} -> {kind}, "
                  f"aktuelles Dokument hat jetzt "
                  f"{1 if current and current['main'] else 0} Hauptseite(n) + "
                  f"{len(current['continuations']) if current else 0} Folgeseite(n)")
    if current:
        docs.append(current)
    return docs


# --------------------------------------------------------------------------
# 1b. Spediteur-Rechnung (G-27, 2026-10-12): Nutzer-Wunsch - zusaetzlich zu
# den CBP-Form-7501-Feldern sollen aus demselben PDF auch die Angaben der
# Spediteur-eigenen Frachtrechnung (z.B. DACHSER USA Air & Sea Logistics)
# gelesen werden: Firmenname, Rechnungsnummer, Rechnungsdatum. Diese Seite
# ist KEINE CBP-Seite (wird von find_cbp_pages() nicht erfasst) und liegt
# typischerweise VOR dem CBP-Form-Paket (Seite 1-2 des PDFs) - daher wird
# hier das komplette PDF (alle Seiten, nicht nur die CBP-Seiten) durchsucht.
#
# Erkanntes Format (reale Beispiele aus dem PDF-Archiv bestaetigt):
#   "INVOICE
#    Page 1
#    Invoice No. Customer No. Date
#    3163955775 46805913 2025-03-25"
# Der Firmenname steht als allererste Textzeile der Seite
# ("DACHSER USA Air & Sea Logistics, Inc."). Mehrseitige Rechnungen
# (Seite 1 UND Seite 2 tragen denselben Kopf) werden korrekt gehandhabt,
# da nur die ERSTE Seite mit Treffer verwendet wird (Felder sind identisch).
SPEDITEUR_INVOICE_RE = re.compile(
    r"Invoice\s*No\.?\s*Customer\s*No\.?\s*Date\s*\n\s*"
    r"(?P<invoice_no>[A-Z0-9]{6,15})\s+(?P<customer_no>\S+)\s+"
    r"(?P<invoice_date>\d{4}-\d{2}-\d{2}|\d{1,2}[./]\d{1,2}[./]\d{2,4})",
    re.IGNORECASE,
)

# OCR-toleranter Fallback (Bild-PDFs): Spaltenkopf und Wertzeile evtl. durch
# OCR-Rauschen getrennt oder mit abweichenden Leerzeichen - sucht nur
# "Invoice No." gefolgt von einer laengeren Ziffernfolge in der Naehe.
SPEDITEUR_INVOICE_FALLBACK_RE = re.compile(
    r"Invoice\s*No\.?[^\n\d]{0,40}\n\s*(?P<invoice_no>\d{8,12})",
    re.IGNORECASE,
)
SPEDITEUR_DATE_FALLBACK_RE = re.compile(r"\b(\d{4}-\d{2}-\d{2})\b")

# Bekannter Standard-Firmenname als letzter Fallback, falls die erste
# Textzeile der erkannten Rechnungsseite leer/unbrauchbar ist (z.B. bei
# schlechter OCR-Qualitaet einer Bild-Seite).
_SPEDITEUR_DEFAULT_NAME = "DACHSER USA Air & Sea Logistics, Inc."

# Bevorzugte Erkennung des Firmennamens ueber ein bekanntes Namensmuster
# statt blind der ersten Textzeile zu vertrauen - bei OCR-Text (Bild-PDFs)
# haengen an der ersten Zeile manchmal zusaetzliche Logo-/Wasserzeichen-
# Zeichenfragmente ("... Inc. D f CHSER"), die ein reiner Zeilen-Fallback
# mit uebernehmen wuerde.
_SPEDITEUR_NAME_RE = re.compile(
    r"DACHSER\s*USA\s*Air\s*&?\s*Sea\s*Logistics,?\s*Inc\.?", re.IGNORECASE)


def _normalize_spediteur_date(s):
    """Normalisiert das Rechnungsdatum der Spediteur-Rechnung nach ISO
    (YYYY-MM-DD). Reale Beispiele liegen bereits im ISO-Format vor; die
    Konvertierung von TT.MM.JJJJ/TT/MM/JJJJ ist ein Fallback fuer evtl.
    abweichende Rechnungslayouts."""
    if not s:
        return s
    if re.match(r"^\d{4}-\d{2}-\d{2}$", s):
        return s
    m = re.match(r"^(\d{1,2})[./](\d{1,2})[./](\d{2,4})$", s)
    if m:
        d, mo, y = m.groups()
        if len(y) == 2:
            y = "20" + y
        return f"{y}-{int(mo):02d}-{int(d):02d}"
    return s


def extract_spediteur_info(pdf, pdf_path=None, max_pages=10):
    """Durchsucht die ersten max_pages Seiten des PDFs (nicht nur die
    CBP-Seiten) nach der Spediteur-eigenen Frachtrechnung und gibt
    {spediteur_name, spediteur_invoice_no, spediteur_invoice_date} zurueck
    (Werte None wenn nicht gefunden). Bricht bei der ersten passenden Seite
    ab. In allen bisher gesichteten Beispielen steht die Rechnung auf
    Seite 1-2 - max_pages begrenzt daher die (ggf. teure) OCR-Nutzung auf
    einen kleinen, sinnvollen Bereich statt das ganze PDF zu scannen.

    Nutzt denselben OCR-Fallback wie find_cbp_pages(): manche Spediteur-PDFs
    haben eine Schriftart ohne gueltige ToUnicode-Zuordnung (siehe
    _is_meaningful_text-Doku) - ohne OCR wuerde extract_text() hier nur
    '(cid:..)'-Platzhalter liefern und die Rechnung bliebe unerkannt."""
    for i, page in enumerate(pdf.pages[:max_pages]):
        text = page.extract_text() or ""
        if not _is_meaningful_text(text) and pdf_path and _OCR_AVAILABLE:
            ocr_text = _ocr_page(pdf_path, i)
            if ocr_text.strip():
                text = ocr_text
        m = SPEDITEUR_INVOICE_RE.search(text)
        invoice_no = date_raw = None
        if m:
            invoice_no = m.group("invoice_no")
            date_raw = m.group("invoice_date")
        else:
            mf = SPEDITEUR_INVOICE_FALLBACK_RE.search(text)
            if mf and "INVOICE" in _norm(text)[:2000]:
                invoice_no = mf.group("invoice_no")
                md = SPEDITEUR_DATE_FALLBACK_RE.search(text)
                if md:
                    date_raw = md.group(1)
        if not invoice_no:
            continue
        name_m = _SPEDITEUR_NAME_RE.search(text)
        if name_m:
            name = _SPEDITEUR_DEFAULT_NAME  # kanonische Schreibweise statt OCR-Rohtext
        else:
            first_line = (text.split("\n", 1)[0] or "").strip()
            name = first_line if (first_line and len(first_line) < 80) else _SPEDITEUR_DEFAULT_NAME
        return {
            "spediteur_name": name,
            "spediteur_invoice_no": invoice_no,
            "spediteur_invoice_date": _normalize_spediteur_date(date_raw),
        }
    return {"spediteur_name": None, "spediteur_invoice_no": None,
            "spediteur_invoice_date": None}


# --------------------------------------------------------------------------
# 2. Kopf-Daten (Felder 1-26, 35-43) extrahieren
# --------------------------------------------------------------------------

# Reihenfolge & Zielnamen der Formularfelder (Block-Nr. -> Spaltenname)
HEADER_FIELDS = {
    "1": "filer_code_entry_no",
    "2": "entry_type",
    "3": "summary_date",
    "4": "surety_no",
    "5": "bond_type",
    "6": "port_code",
    "7": "entry_date",
    "8": "importing_carrier",
    "9": "mode_of_transport",
    "10": "country_of_origin",
    "11": "import_date",
    "12": "bl_or_awb_no",
    "13": "manufacturer_id",
    "14": "exporting_country",
    "15": "export_date",
    "16": "it_no",
    "17": "it_date",
    "18": "missing_docs",
    "19": "foreign_port_of_lading",
    "20": "us_port_of_unlading",
    "21": "location_of_goods_go_no",
    "22": "consignee_no",
    "23": "importer_no",
    "24": "reference_no",
    "25": "ultimate_consignee_name_address",
    "26": "importer_of_record_name_address",
}

# Zeilenweise Erkennung der Werte-Zeilen 1-26 anhand bekannter Formate
# (CBP Form 7501 hat ein festes Layout - Werte werden über erwartete Muster
# erkannt statt über Spaltenposition, da Wert- und Label-Spalten in der
# Textextraktion nicht exakt deckungsgleich sind).
def _normalize_entry_no(s):
    """Normalisiert OCR-Artefakte in Entry-No-Strings – ADDITIV:
    Jede neue OCR-Variante wird als zusätzlicher Fall ergänzt.
      'U52-1651945~9'   →  'U52-1651945-9'   (Tilde statt Bindestrich)
      'U52_1651945-9'   →  'U52-1651945-9'   (Unterstrich statt Bindestrich)
      'U52 1651945-9'   →  'U52-1651945-9'   (Leerzeichen statt Bindestrich,
                                               nur innerhalb von Entry-No-Gruppen)
    """
    if not s:
        return s
    # Tilde, Gedankenstrich (–/—), Mittelpunkt (·) → Bindestrich
    s = re.sub(r'[~–—\xb7]', '-', s)
    # Unterstrich als Trennzeichen → Bindestrich (OCR verwechselt _ mit -)
    s = re.sub(r'_', '-', s)
    # Leerzeichen zwischen Buchstaben/Ziffern-Gruppe und Ziffern-Gruppe → Bindestrich
    # "U52 1651945-9" → "U52-1651945-9"  (nur wenn Gesamt-Format erhalten bleibt)
    s = re.sub(r'([A-Z0-9]{3})\s+(\d)', r'\1-\2', s)
    # G-53 (2026-10-16): Tesseract verwechselt im Filer-Code "U52" gelegentlich
    # die Ziffer "5" mit dem Buchstaben "S" ("US2-..." statt "U52-...") -
    # bestaetigt an 7 von 393 "U52/US2"-Eintraegen in der Live-DB. "U52" ist
    # der einzige fuer diesen Nutzer beobachtete 3-stellige Filer-Code dieser
    # Form (daneben nur das unabhaengige, echte "336"-DHL-Broker-Format,
    # siehe G-46) - "US2-" am Anfang wird daher sicher auf "U52-" korrigiert.
    s = re.sub(r'^US2-', 'U52-', s)
    return s


ROW_1_7 = re.compile(
    # Erlaubt Tilde und Unterstrich statt Bindestrich (OCR-Verwechslungen)
    # "U52-1651945~9" / "U52_1651945-9" werden akzeptiert und danach normalisiert.
    # G-46 (2026-10-15): "336"/DHL-Broker-Format ("CBP Form 7501 (5/22)") trennt
    # den Filer-Code vom Entry-No-Ziffernblock durch MEHRERE Leerzeichen statt
    # eines Bindestrichs ("336  3060480-4" statt "336-3060480-4", aus
    # extract_text(layout=True)-Spaltenausrichtung) - "(?:[-~_]|\s+)" toleriert
    # beides. Die Zeile fuehrt zudem das Datum mit 4-stelligem Jahr
    # ("06/26/2025" statt "08/06/25") - daher \d{2,4} statt \d{2} bei allen
    # Datumsfeldern dieser und der folgenden ROW_*-Regexe.
    # G-53 (2026-10-16): das Zeilenende trug bei vielen OCR-Seiten ein
    # Tabellenrahmen-Artefakt ("|", seltener andere Satzzeichen) hinter dem
    # Entry-Datum (z.B. "... 0901 02/28/25 |") - das bisherige "\s*$" (nur
    # Leerraum bis Zeilenende) liess die GESAMTE Zeile (und damit Felder 2-7)
    # dadurch durchfallen, obwohl alle Werte selbst korrekt gelesen wurden.
    # "[|\s]*$" toleriert dieses Artefakt zusaetzlich.
    r"^\s*(?P<filer_code_entry_no>[A-Z0-9]{3}(?:[-~_]|\s+)\d{4,8}[-~_]\d)\s+"
    r"(?P<entry_type>\d{2})\s+"
    r"(?:\S+\s+)??(?P<summary_date>\d{2}/\d{2}/\d{2,4})\s+"
    r"(?P<surety_no>\S+)\s+(?P<bond_type>\S+)\s+(?P<port_code>\S+)\s+"
    r"(?P<entry_date>\d{2}/\d{2}/\d{2,4})[|\s]*$"
)
ROW_8_11 = re.compile(
    # G-46: carrier-Gruppe von "\s{2,}"-Grenze auf einfaches ".+" (greedy)
    # umgestellt - im "336"-Format ist der Carrier-Code ("UA") nur durch EIN
    # Leerzeichen vom Mode-of-Transport-Code ("40") getrennt, waehrend die
    # grosse Luecke erst vor dem Country-of-Origin-Code (layout=True-Spalten-
    # ausrichtung) auftritt. Greedy ".+" + einfaches "\s+" matcht in beiden
    # Formaten identisch zum bisherigen Verhalten (verifiziert gegen Alt- und
    # Neu-Format-PDFs), da country_of_origin/import_date eindeutig verankert
    # bleiben.
    r"^\s*(?P<importing_carrier>.+)\s+(?P<mode_of_transport>\S+)\s+"
    r"(?P<country_of_origin>[A-Z]{2})\s+(?P<import_date>\d{2}/\d{2}/\d{2,4})\s*$"
)
ROW_12_15 = re.compile(
    r"^\s*(?P<bl_or_awb_no>\S+)\s+(?P<manufacturer_id>\S+)\s+"
    r"(?P<exporting_country>[A-Z]{2})\s+(?P<export_date>\d{2}/\d{2}/\d{2,4})\s*$"
)
ROW_21_24 = re.compile(
    r"^\s*(?P<location_of_goods_go_no>.+?)\s+(?P<consignee_no>\S+)\s{2,}"
    r"(?P<importer_no>\S+)(?:\s{2,}(?P<reference_no>\S+))?\s*$"
)


def parse_header(main_layout_text, main_plain_text):
    """Extrahiert die Kopf-Felder (1-26 und 35-43) aus der Haupt-CBP-Seite.
    main_layout_text: extract_text(layout=True) -> für Felder 1-26 (Tabellenraster)
    main_plain_text:  extract_text() -> für Summen-/Deklarationsblock (35-43),
                      da dort die Spalten im Layout-Modus stark verzerrt sind."""
    if not main_layout_text:
        return {}
    lines = main_layout_text.split("\n")
    data = {}

    for i, line in enumerate(lines):
        nline = _norm(line)

        # G-46 (2026-10-15): CBP Form 7501 (5/22) (neues "336"/DHL-Broker-
        # Format) schreibt das Feld-1-Label als "Entry Number" statt des
        # bisherigen "Entry No." - "ENTRYNO" ist dadurch KEIN Substring mehr
        # von "ENTRYNUMBER" (...N-U-M-B-E-R vs. ...N-O), wodurch diese
        # Kopfzeilen-Erkennung bei diesem Format NIE ausloeste und
        # filer_code_entry_no auf der Hauptseite immer leer blieb (die
        # Entry-Nummer kam danach nur noch ueber den - deutlich unsichereren -
        # Barcode-Fallback in process_pdf(), siehe _find_entry_no_in_text()).
        # Fix: zusaetzlich "ENTRYNUMBER" als gueltige Schreibweise akzeptieren.
        #
        # G-53 (2026-10-16): Nutzer-Meldung - bei 107 von 422 Eintraegen
        # (ca. 25%) fehlte das Entry-Datum (Feld 7) komplett, obwohl auf dem
        # Formular vorhanden und lesbar. Ursache 1: Das Feld-1-Label selbst
        # wird von Tesseract gelegentlich verstuemmelt ("Filer" -> "Fiter"
        # bei U52-1651945-9, oder die fuehrende "1." -> "4." bei
        # US2-1651637-2) - die bisherige Erkennung verlangte "1.FILERCODE..."
        # woertlich, schlug dadurch fehl, und die GESAMTE Zeile (Felder 2-7:
        # Entry Type, Summary Date, Surety No., Bond Type, Port Code, Entry
        # Date) ging verloren (nur Feld 1 selbst hat einen eigenen, robusteren
        # Fallback weiter unten - "filer_code_entry_no not in data"). Die
        # Nachbarfelder "2. Entry Type" und "3. Summary Date" sind in allen
        # bisher gesehenen Faellen zuverlaessig lesbar - sie dienen daher als
        # zusaetzlicher, von Feld 1's Label unabhaengiger Anker.
        if (("1.FILERCODE/ENTRYNO" in nline or "1.FILERCODE/ENTRYNUMBER" in nline
                 or ("2.ENTRYTYPE" in nline and "3.SUMMARYDATE" in nline))
                and "2.ENTRYTYPE" in nline):
            for vline in lines[i + 1:i + 3]:
                m = ROW_1_7.match(vline)
                if m:
                    data.update({k: v for k, v in m.groupdict().items() if v})
                    # OCR-Tilde o.ä. im Entry-No normalisieren
                    if data.get("filer_code_entry_no"):
                        data["filer_code_entry_no"] = _normalize_entry_no(
                            data["filer_code_entry_no"])
                    break
                # G-53: Ursache 2 - die Werte-Zeile traegt haeufig ein
                # OCR-Tabellenrahmen-Artefakt ("|") am Zeilenende (z.B.
                # "... 0901 02/28/25 |"), wodurch ROW_1_7s strenges
                # "nur Leerraum bis Zeilenende"-Ankerende (\s*$) NICHT matcht
                # - obwohl alle sieben Felder selbst vollstaendig und korrekt
                # lesbar sind. Eigenstaendiger, toleranterer Minimal-Fallback
                # NUR fuer das Entry-Datum (Feld 7): letztes Datum auf einer
                # Zeile, die mit der Entry No. beginnt.
                if "entry_date" not in data:
                    m2 = re.match(
                        r"^\s*[A-Z0-9]{3}(?:[-~_]|\s+)\d{4,8}[-~_]\d\s+.*?"
                        r"(\d{2}/\d{2}/\d{2,4})\s*[|\s]*$", vline)
                    if m2:
                        data["entry_date"] = m2.group(1)

        if "8.IMPORTINGCARRIER" in nline and "9.MODEOFTRANSPORT" in nline:
            for vline in lines[i + 1:i + 3]:
                m = ROW_8_11.match(vline)
                if m:
                    data.update({k: v for k, v in m.groupdict().items() if v})
                    break

        if "12.B/LORAWBNO" in nline and "13.MANUFACTURERID" in nline:
            for vline in lines[i + 1:i + 3]:
                m = ROW_12_15.match(vline)
                if m:
                    data.update({k: v for k, v in m.groupdict().items() if v})
                    break

        if "16.I.T.NO" in nline and "17.I.T.DATE" in nline:
            for vline in lines[i + 1:i + 3]:
                tokens = vline.split()
                if tokens:
                    # Einzelner Wert in dieser Zeile -> meist U.S. Port of Unlading
                    data.setdefault("us_port_of_unlading", tokens[-1])
                    break

        # G-90b: altes Formular ("21.Location of Goods/G.O. No. 22.Consignee No.")
        # ODER neues Formular ab (02/26) ("25.Location of Goods/G.O. Number
        # 26.Consignee Number", durch die 4 neuen Melt/Smelt/Cast-Felder
        # 21-24 verschoben) - Werte-Zeile (ROW_21_24) ist in beiden Faellen gleich.
        _loc_consignee_old = "21.LOCATIONOFGOODS/G.O.NO" in nline and "22.CONSIGNEENO" in nline
        _loc_consignee_new = "LOCATIONOFGOODS/G.O.NUMBER" in nline and "CONSIGNEENUMBER" in nline
        if _loc_consignee_old or _loc_consignee_new:
            for vline in lines[i + 1:i + 3]:
                m = ROW_21_24.match(vline)
                if m:
                    data.update({k: v for k, v in m.groupdict().items() if v})
                    break

        # G-90b: Feldnummern-Praefix ("25."/"26.") nicht mehr verlangen - auf
        # dem neuen Formular stehen dieselben Labels bei 29./30. (siehe oben),
        # der Label-Text selbst ("Ultimate Consignee Name"/"Importer of Record
        # Name") ist in beiden Revisionen identisch und eindeutig genug.
        if "ULTIMATECONSIGNEENAME" in nline and "IMPORTEROFRECORDNAME" in nline:
            ult_lines, imp_lines = [], []
            split_col = 38
            for vline in lines[i + 1:i + 6]:
                vnline = _norm(vline)
                if "DESCRIPTIONOFMERCHANDISE" in vnline:
                    break
                left, right = vline[:split_col].strip(), vline[split_col:].strip()
                if left:
                    ult_lines.append(left)
                if right:
                    imp_lines.append(right)
            if ult_lines:
                data.setdefault("ultimate_consignee_name_address", " | ".join(ult_lines))
            if imp_lines:
                data.setdefault("importer_of_record_name_address", " | ".join(imp_lines))

        # G-90b: Feldnummer ("27." alt / "31." neu) nicht mehr verlangen -
        # "Description of Merchandise" allein ist als Blockende eindeutig.
        if "DESCRIPTIONOFMERCHANDISE" in nline:
            break

    # --- Fallback: suche Entry No. direkt im Text (OCR liefert ggf. kein ROW_1_7-Match) ---
    if "filer_code_entry_no" not in data:
        _all_text = (main_layout_text or "") + "\n" + (main_plain_text or "")
        # Variante 1: Bindestrich oder Tilde als Trennzeichen (OCR-Verwechslung)
        # z.B. "U52-1651637-2" oder "U52-1651945~9"
        _m = re.search(r"(?<![\w])([A-Z0-9]{3}[-~_]\d{4,8}[-~_]\d)(?![\w])", _all_text)
        if _m:
            data["filer_code_entry_no"] = _normalize_entry_no(_m.group(1))
        else:
            # Variante 2: ohne Bindestriche (OCR), z.B. "U5216516372" (Letter + 10 Ziffern)
            _m = re.search(r"(?<![A-Z0-9])([A-Z]\d{10})(?!\d)", _all_text)
            if _m:
                _r = _m.group(1)
                data["filer_code_entry_no"] = _normalize_entry_no(
                    f"{_r[0:3]}-{_r[3:10]}-{_r[10]}")

    # --- G-54 (2026-10-16): Letzter Fallback fuer Feld 7 (Entry Date) -----
    # Nutzer-Meldung: nach G-53 blieben 2 von 107 Entry-Datum-Luecken noch
    # offen. Ursache: bei diesen 2 PDFs ist die KOMPLETTE Label-Zeile
    # ("1. Filer Code/Entry No. 2. Entry Type 3. Summary Date ...") durch
    # OCR so zerstoert, dass weder "1.FILERCODE..." noch die G-53-Anker
    # "2.ENTRYTYPE"+"3.SUMMARYDATE" als Substring ueberleben (z.B. komplett
    # falsch gelesen als "wet ee CST: CCE" statt der echten Labels) -
    # die Werte-Zeile selbst ist aber unveraendert korrekt lesbar und
    # steht an der erwarteten Position. Zusaetzlich kommt bei einem Fall
    # eine OCR-Buchstaben/Ziffer-Verwechslung im Entry-Type-Feld vor
    # ("O01" statt "01"). Da hier kein verlaessliches Label mehr existiert,
    # wird die Datenzeile direkt anhand ihrer Form im GESAMTEN Haupttext
    # gesucht (Entry-Nr.-aehnliches Token, Summary Date, 3 Felder, Entry
    # Date) - deutlich toleranter als ROW_1_7, da hier NUR das Entry-Datum
    # (nicht Feld 1, das ueber die obigen Fallbacks bereits gesichert ist)
    # gewonnen werden soll.
    if "entry_date" not in data:
        _all2 = (main_layout_text or "") + "\n" + (main_plain_text or "")
        for _cl in _all2.split("\n"):
            _m3 = re.search(
                r"[A-Z0-9]{3,5}[-~_\s]\d{4,8}[-~_]\d\s+[A-Z0-9]{2,3}\s+"
                r"(?:\S+\s+)??\d{2}/\d{2}/\d{2,4}\s+\S+\s+\S+\s+\S+\s+"
                r"(\d{2}/\d{2}/\d{2,4})", _cl)
            if _m3:
                data["entry_date"] = _m3.group(1)
                break

    # --- Summen-/Deklarationsblock (Felder 35-43), aus Klartext-Extraktion -
    pt = main_plain_text or ""

    # Hilfsfunktion: sucht zuerst kompaktes Format (Text-PDF, pdfplumber ohne Leerzeichen)
    # dann OCR-Format (mit Leerzeichen). Gibt den ersten Fund zurueck.
    def _search_both(compact_pat, ocr_pat, text, flags=0):
        m = re.search(compact_pat, text, flags)
        if m:
            return m
        return re.search(ocr_pat, text, flags)

    # 35./39. Total Entered Value – steht rechts neben der HMF-Zeile (Format
    # "501 HMF <betrag> $ <entered_value> A.LIQCODE..."). Dieser Anker ist
    # robuster als der Block-Label-Abstand allein: je nach Formular-Revision
    # (z.B. 02/26-Neuauflage) liegen zwischen Label und Wert zusaetzliche
    # Zeilen (z.B. die MPF-Zeile), wodurch die alte "naechste Zeile nach dem
    # Label"-Logik faelschlich den MPF-Code (z.B. "499") statt des echten
    # Werts erfasst haette.
    #
    # G-34 (2026-10-13): Nutzer-Meldung "zwei weitere PDFs nicht vollstaendig
    # gelesen" - Ursache in diesem Kopfbereich (Block 39/43 "Other Fee
    # Summary") gefunden: Bei schlecht gescannten Seiten liest Tesseract das
    # Kuerzel "HMF" manchmal als "HME" (F->E vertauscht, letzter Buchstabe
    # sieht im Scan wie ein E statt F aus - bestaetigt an echtem Entry
    # U52-1657095-7/-1657509-7: "501 HME 331.22" / "501 HME 741.88" statt
    # "501 HMF ..."). "HM[FE]" toleriert beide Varianten.
    m = re.search(r"HM[FE]\s+[\d,.]+\s*\$\s*([\d,]+)", pt)
    if not m:
        m = _search_both(
            r"(?:35|39)\.TotalEnteredValue.*?\n\$?\s*([\d,]+)",
            r"35\.\s*Total\s*Entered\s*Value.*?\n[\s\n]*\$?\s*([\d,\s]+\.?\d*)",
            pt, re.S)
    if m:
        data["total_entered_value"] = m.group(1).replace(" ", "").replace(",","")

    # MPF-Summe
    # G-34 (2026-10-13): analog zur HMF->HME-Vertauschung oben liest Tesseract
    # bei schlecht gescannten Seiten auch "MPF" manchmal als "MPE" (bestaetigt
    # an echtem Entry U52-1657095-7: "409 MPE 151.50" statt "499 MPF 151.50")
    # - ohne diesen Fix bleibt header['mpf_total'] leer und
    # check_duty_plausibility() faellt auf den ungenaueren
    # other_total-Fallback zurueck (siehe Docstring dort). "MP[FE]" toleriert
    # beide Varianten.
    # G-46 (2026-10-15): CBP Form 7501 (5/22) ("336"/DHL-Broker-Format)
    # schreibt das Kuerzel mit Punkten zwischen den Buchstaben ("499 M.P.F.
    # 32.71" statt "499 MPF 48.05") - "MP[FE]" verlangt die Buchstaben
    # direkt hintereinander und verfehlt diese Schreibweise komplett, wodurch
    # header['mpf_total'] leer bleibt und check_duty_plausibility() auf die
    # (hier zu niedrige) Positionssumme der MPF-Zeile zurueckfaellt statt des
    # korrekten, gedeckelten Formular-Werts (siehe G-28-Docstring oben).
    # "M\.?P\.?[FE]\.?" toleriert optionale Punkte nach jedem Buchstaben.
    m = _search_both(
        r"OtherFeeSummary\(forBlock(?:39|43)\).*?\n\S*\s*M\.?P\.?[FE]\.?\s+([\d,.]+)",
        r"\d+\s+M\.?P\.?[FE]\.?\s+([\d,.]+)",
        pt, re.S)
    if m:
        data["mpf_total"] = m.group(1).replace(",", ".")

    # 37. Duty – Wert steht auf naechster nicht-leerer Zeile nach "37.Duty" / "37. Duty"
    # OCR kann Dezimalkomma statt Punkt liefern: "173,16" statt "173.16"
    _num = r"[\d]{1,3}(?:[,. ]\d{3})*[,. ]\d{2}"   # Zahlenformat flexibel (. oder ,)
    m = _search_both(
        r"B\.AscertainedDuty\s*(?:37|41)\.Duty\s*\n\s*([\d,.\-]+)",
        r"(?:37|41)[.,]\s*Duty[^\n]*\n(?:[\s\n]*(?!Total\s+Entered|REASON|36\.|40\.|C\.)(" + _num + r"))",
        pt)
    # G-34 (2026-10-13): "Total" wird bei schlecht gescannten Seiten manchmal
    # als "Tota!" gelesen (OCR vertauscht das "l" mit einem Ausrufezeichen -
    # bestaetigt an echtem Entry U52-1657095-7: "Tota! Other Fees 74,372.22"
    # statt "Total Other Fees ..."). "Tota.?" toleriert ein beliebiges
    # Stoerzeichen (oder gar keins) an dieser Stelle, ohne die Erkennung
    # anderer Woerter zu verwassern (direkt gefolgt von "Other Fees").
    if not m:
        # Fallback OCR: "Total Other Fees | 173.16" (| = OCR-Artefakt vom Formularrand)
        m = re.search(r"Tota.?\s+Other\s+Fees[^\d\n]*(" + _num + r")", pt)
    if not m:
        # Fallback: Wert auf naechster Zeile nach "Total Other Fees"
        m = re.search(r"Tota.?\s+Other\s+Fees\s*[\n\r]+\s*\$?\s*(" + _num + r")", pt)
    if not m:
        # Fallback normalisierter Text: "TOTALOTHERFEES|173.16"
        pt_norm = _norm(pt)
        mn = re.search(r"TOTA.?OTHERFEES[^\d]*([\d]+(?:[,.]\d{3})*[,.]\d{2})(?!\d)", pt_norm)
        if mn:
            m = mn
    if m:
        raw = m.group(1).strip().replace(" ", "")
        # Komma als letztes Trennzeichen → Dezimalpunkt normalisieren
        if re.match(r"^\d+,\d{2}$", raw):
            raw = raw.replace(",", ".")
        data["duty_total"] = raw

    # 38. Tax
    m = _search_both(
        r"C\.AscertainedTax\s*(?:38|42)\.Tax\s*\n\s*([\d,.\-]+)",
        r"(?:38|42)[.,]\s*Tax[^\n]*\n\s*([\d,.\-]+)",
        pt)
    if m:
        data["tax_total"] = m.group(1).strip()

    # 39. Other
    # G-49 (2026-10-15): gleiches Problem wie bei "40. Total" (siehe dortiger
    # Kommentar) - OCR trennt "39, Other" und die folgende "... Agent
    # <Betrag>"-Zeile manchmal durch eine Leerzeile; [\s\S]*? ueberbrueckt
    # das unabhaengig von der Zeilenzahl.
    m = _search_both(
        r"D\.AscertainedOther\s*(?:39|43)\.Other\s*\n(?:\(OwnerorPurchaser\)or)?AuthorizedAgent\s+([\d,.\-]+)",
        r"(?:39|43)[.,]\s*Other[\s\S]*?Agent\s+([\d,.\-]+)",
        pt)
    if m:
        data["other_total"] = m.group(1).strip()

    # 40. Grand Total
    # G-49 (2026-10-15): Truck_3163956182_.pdf (Entry U52-1652033-3) hatte eine
    # Leerzeile zwischen "40. Total" und der folgenden "... owner <Betrag>"-Zeile
    # (OCR trennt den Deklarations-Fliesstext in zwei Absaetze mit Leerzeile).
    # Das alte OCR-Muster erlaubte nur GENAU einen Zeilenumbruch
    # ("[^\n]*\n[^\n]*owner") und scheiterte deshalb an der zusaetzlichen
    # Leerzeile. [\s\S]*? (non-greedy, schliesst Zeilenumbrueche mit ein)
    # findet das naechste "owner" unabhaengig davon, wie viele Zeilen/Leerzeilen
    # dazwischen liegen.
    m = _search_both(
        r"E\.AscertainedTotal\s*(?:40|44)\.Total.*?\n.*?owner\s+([\d,.\-]+)",
        r"(?:40|44)[.,]\s*Total[\s\S]*?owner\s+([\d,.\-]+)",
        pt, re.S)
    if m:
        data["grand_total"] = m.group(1).strip()

    m = re.search(r"41\.DeclarantName\(Last,First,M\.I\.\)\s*Title\s*Signature\s*Date\s*\n\s*(.+)", pt)
    if m:
        data["declarant_name_title_signature_date"] = m.group(1).strip()

    m = re.search(r"42\.Broker/FilerInformation\(Last,First,M\.I\.\)andPhoneNumber\s*43\.Broker/ImporterFileNumber\s*\n((?:.+\n){1,4}?)CBPForm7501", pt)
    if m:
        broker_block = [l.strip() for l in m.group(1).strip().split("\n") if l.strip()]
        if broker_block:
            # Letzte Zeile ist meist Telefonnummer, davor Adresse, erste Zeile Name + Dateinummer
            first = broker_block[0]
            # Datei-Nummer hat typischerweise das Format "Q123.../123..." (mit Schrägstrich)
            fm = re.match(r"(.+?)\s+([A-Z0-9]+/[A-Z0-9]+)\s*$", first) or re.match(r"(.+?)\s{2,}(\S+)\s*$", first)
            if fm:
                data["broker_filer_information"] = fm.group(1).strip()
                data["broker_importer_file_number"] = fm.group(2).strip()
            else:
                data["broker_filer_information"] = first
            if len(broker_block) > 1:
                data["broker_filer_information"] = (data.get("broker_filer_information", "") + " | " + " | ".join(broker_block[1:])).strip(" |")

    return data


# --------------------------------------------------------------------------
# 2b. CBP-Nachzahlungs-/Zinsrechnung ("CBP Bill Form", G-29, 2026-10-13):
# Nutzer-Wunsch nach Analyse eines echten Belegs (U5216578570_DUTY_INTEREST_
# CBP_Invoice_60673627.pdf) - diese Rechnung ist KEIN Entry Summary (Form
# 7501), sondern eine Benachrichtigung ueber eine Schuld aus nachtraeglich
# festgesetzten Zoellen/Gebuehren + Zinsen zu einem BEREITS abgefertigten
# Entry (19 CFR 24.3a(d)). Es gibt keine Warenpositionen und kein Block-44-
# Total - daher ein eigener, einfacher Beleg-Typ (document_type="bill")
# statt der Entry-Summary-Logik. Bestaetigtes Textformat (OCR, da Bild-PDF):
#   "Date No./Work Ticket No. Reference Name Charge
#    07-23-26 U5216578570 Entry Summary DUTY 1,165.18
#    HMF 11.38
#    INTEREST 5.20
#    ...
#    Amount Due After 09-26-26 1,188.58
#    ...
#    Interest Rate Effective: 07-01-26 7.00%"
# --------------------------------------------------------------------------
BILL_FIELDS = [
    "document_type", "bill_no", "debtor_no", "bill_date",
    "bill_reference_name", "bill_charge_duty", "bill_charge_hmf",
    "bill_charge_mpf", "bill_charge_tax", "bill_charge_interest",
    "bill_charge_other", "bill_amount_due", "bill_due_date",
    "bill_interest_rate",
]

_BILL_FIRST_CHARGE_RE = re.compile(
    r"^\s*(?P<date>\d{2}-\d{2}-\d{2})\s+(?P<work_ticket>[A-Z][A-Z0-9]{6,12})\s+"
    r"(?P<reference>.+?)\s+(?P<charge_type>[A-Z]{3,10})\s+"
    r"(?P<amount>[\d,]+\.\d{2})\s*$"
)
_BILL_PLAIN_CHARGE_RE = re.compile(
    r"^\s*(?P<charge_type>[A-Z]{3,10})\s+(?P<amount>[\d,]+\.\d{2})\s*$"
)


def _format_entry_ref(token):
    """Formatiert eine Entry-/Work-Ticket-Nummer wie 'U5216578570' (ohne
    Trennzeichen, so wie sie auf dem Bill Form steht) in das uebliche
    'U52-1657857-0'-Format - gleiche Logik wie der Fallback in process_pdf()
    fuer Entry-Nummern ohne Bindestriche."""
    if not token:
        return token
    token = _normalize_entry_no(token)
    if re.match(r"^[A-Z0-9]{3}-\d{4,8}-\d$", token):
        return token
    m = re.match(r"^([A-Z]\d{10})$", token)
    if m:
        r = m.group(1)
        return f"{r[0:3]}-{r[3:10]}-{r[10]}"
    return token


def parse_bill_header(layout_text, plain_text, filename=None):
    """Extrahiert die Felder einer CBP-Nachzahlungs-/Zinsrechnung (siehe
    Docstring oben). Gibt ein Dict mit allen BILL_FIELDS-Schluesseln zurueck
    (fehlende Werte = None), zusaetzlich 'filer_code_entry_no' (Bezug zum
    urspruenglichen Entry) analog zu parse_header()."""
    text = plain_text or layout_text or ""
    header = {f: None for f in BILL_FIELDS}
    header["document_type"] = "bill"
    header["filer_code_entry_no"] = None

    m = re.search(r"Debtor\s*Number:\s*([\d-]+)", text, re.IGNORECASE)
    if m:
        header["debtor_no"] = m.group(1)

    charges = {}
    in_block = False
    for line in text.splitlines():
        if not in_block:
            if re.search(r"No\.?\s*/\s*Work\s*Ticket\s*No\.?", line, re.IGNORECASE):
                in_block = True
            continue
        m1 = _BILL_FIRST_CHARGE_RE.match(line)
        if m1:
            header["bill_date"] = m1.group("date")
            header["filer_code_entry_no"] = _format_entry_ref(m1.group("work_ticket"))
            header["bill_reference_name"] = m1.group("reference").strip()
            charges[m1.group("charge_type").upper()] = m1.group("amount")
            continue
        m2 = _BILL_PLAIN_CHARGE_RE.match(line)
        if m2:
            charges[m2.group("charge_type").upper()] = m2.group("amount")
            continue
        if charges:
            break  # Gebuehren-Block zu Ende

    header["bill_charge_duty"] = charges.pop("DUTY", None)
    header["bill_charge_hmf"] = charges.pop("HMF", None)
    header["bill_charge_mpf"] = charges.pop("MPF", None)
    header["bill_charge_tax"] = charges.pop("TAX", None)
    header["bill_charge_interest"] = charges.pop("INTEREST", None)
    if charges:
        header["bill_charge_other"] = "; ".join(f"{k} {v}" for k, v in charges.items())

    m = re.search(r"Amount\s*Due\s*After\s*(\d{2}-\d{2}-\d{2})\s*([\d,]+\.\d{2})",
                  text, re.IGNORECASE)
    if m:
        header["bill_due_date"] = m.group(1)
        header["bill_amount_due"] = m.group(2)

    m = re.search(r"Interest\s*Rate\s*Effective:?\s*\d{2}-\d{2}-\d{2}\s*([\d.]+)\s*%",
                  text, re.IGNORECASE)
    if m:
        header["bill_interest_rate"] = m.group(1) + "%"

    # Rechnungs-/Belegnummer ("Bill Number:"-Feld im Formularkopf).
    # G-52 (2026-10-16): Nutzer-Meldung - Entry U52-1652569-6
    # (60397828_U52-16525969.pdf) hatte bill_no='16525969' statt der
    # tatsaechlich aufgedruckten "Bill Number: 60397828". Ursache: bisher
    # wurde IMMER zuerst die letzte 6-10-stellige Ziffernfolge im
    # Dateinamen als Belegnummer uebernommen (Annahme: Kopfbereich sei per
    # OCR meist unleserlich, Dateiname wie "..._Invoice_60673627.pdf" aber
    # zuverlaessig) - diese Datei ist aber "<BillNo>_<EntryNo>.pdf" benannt,
    # die echte Bill Number steht VORN, die Ziffern am Dateinamen-Ende
    # gehoeren zur Entry No. Das OCR-Ergebnis war hier tatsaechlich klar
    # lesbar ("Bill Number: 60397828"), wurde aber nie geprueft, weil der
    # Dateiname-Fallback immer zuerst griff. Fix: zuerst das Label "Bill
    # Number:" direkt im Text suchen (zuverlaessigste Quelle, wenn lesbar);
    # Dateiname und die freistehende Ziffernfolge vor "Dear Sir" bleiben als
    # Fallback fuer Faelle mit wirklich unleserlichem Kopfbereich erhalten.
    m = re.search(r"Bill\s*Number:?\s*(\d{6,10})", text, re.IGNORECASE)
    if m:
        header["bill_no"] = m.group(1)
    if not header["bill_no"] and filename:
        fm = re.search(r"(\d{6,10})(?:\.pdf)?$", filename, re.IGNORECASE)
        if fm:
            header["bill_no"] = fm.group(1)
    if not header["bill_no"]:
        # Debtor-Number-Zeile ausschliessen, damit deren Ziffernfolge (z.B.
        # "87-338228200") nicht faelschlich als Belegnummer gefunden wird.
        head_part = text.split("Dear Sir", 1)[0]
        head_part = re.sub(r"Debtor\s*Number:.*", "", head_part, flags=re.IGNORECASE)
        fm = re.search(r"\b(\d{7,9})\b", head_part)
        if fm:
            header["bill_no"] = fm.group(1)

    return header


# --------------------------------------------------------------------------
# 3. Warenpositionen (Blöcke 27-34) extrahieren - aus Haupt- + Folgeseiten
# --------------------------------------------------------------------------

# Eine Position beginnt mit einer 3-stelligen Zeilennummer.
# Zeilennummern auf CBP Form 7501 sind 001-099 (starten mit "0"), was sie
# sicher von AD/CVD-Mengenzeilen (440, 893 …) unterscheidet.
# Zwei Textformate nach der Zeilennummer:
#   Format A: "<Nr.> CA EO 35% DUTY"    – Land direkt hinter der Nr.
#   Format B: "<Nr.> IEEPA-RECIPROCAL…" – Beschreibungstext direkt hinter Nr.
#
# G-34 (2026-10-13): Nutzer-Meldung "zwei weitere PDFs nicht vollstaendig
# gelesen" - Ursache: Format B verlangte bisher zwingend einen Grossbuch-
# staben als ERSTES Zeichen des Beschreibungstexts. Bei schlecht gescannten
# Seiten liest Tesseract das fuehrende "S" eines Produktcodes (z.B. "S122
# EXCL, IRN/STL/ALUM, DERIV") aber manchmal als Symbol/Ziffer statt als
# Buchstabe - UND INKONSISTENT: dieselbe Zeichenfolge erscheint im selben
# PDF sowohl als "$122" als auch (auf einer anderen Seite) als "6122".
# Bestaetigt an echtem Entry U52-1657095-7: Positionen 008/009 ("$122"),
# 010 ("6122"), 011/012 ("$122") wurden dadurch NICHT als eigene Position
# erkannt - LINE_START_RE matchte ueberhaupt nicht (weder Format A noch B),
# die betroffenen Zeilen (samt HTSUS-Code, MPF, HMF) wurden daher komplett
# der vorherigen Position (007) zugeschlagen, was deren Summe stark
# verfaelschte und mehrere tausend USD Zollbetrag verschluckte. Fix: Der
# primaere, zuverlaessige Anker ist ohnehin die "0\d{2}\s+"-Zeilennummer
# (siehe Kommentar oben) - das erste Zeichen des folgenden Texts muss daher
# nicht zwingend ein sauberer Grossbuchstabe sein; ein Symbol/eine Ziffer
# direkt davor (OCR-Stoerzeichen) wird zusaetzlich toleriert.
#
# G-36 (2026-10-13): die G-34c-Erweiterung auf [A-Z0-9$\[] reichte immer
# noch nicht - an echtem Entry U52-1657509-7 wurde "S122" bei den
# Positionen 011/012/013 als "{§122"/"\j§122" OCR'd (Positionsnummern
# 011-013+ wurden dadurch wieder komplett der vorherigen Position 010
# zugeschlagen, Differenz -10,368.50 USD). Da das OCR-Stoerzeichen vor
# dem eigentlichen Produktcode offenbar praktisch jedes Symbol sein kann
# und die Zeilennummer "0\d{2}\s+" bereits der alleinige verlaessliche
# Anker ist (siehe Kommentar oben), wird Format B auf ein beliebiges
# Nicht-Leerzeichen als erstes Zeichen verallgemeinert, statt weiter
# einzelne beobachtete Stoerzeichen nachzutragen.
LINE_START_RE = re.compile(
    r"^\s*(?P<line_no>0\d{2})\s+"
    r"(?:"
    r"(?P<country_of_origin_line>[A-Z]{2})\s+(?P<program_code>.+?)"   # Format A
    r"|"
    r"(?P<alt_first_text>\S.+?)"                                      # Format B
    r")[\s:]*$",   # [\s:]* statt \s*: OCR hängt " :" an Zeilenende an
    re.M,
)

# G-34 (2026-10-13): Muster 9 - OCR verwechselt bei schlecht gescannten
# Seiten gelegentlich einzelne Ziffern am Anfang eines HTSUS-Codes mit
# aehnlich aussehenden Grossbuchstaben, z.B. "B409.91.5085" statt
# "8409.91.5085" (B/8) oder "P903.03.01" statt "9903.03.01" (P/9) -
# bestaetigt an echtem Entry U52-1657095-7, Positionen 003/004 (B409.91.5085,
# zusammen 1.014,76 USD) und 004 (P903.03.01, 769.70 USD). Ohne Fix matcht
# HTSUS_RE/EXTRA_TARIFF_RE nicht (erwarten vier Ziffern am Anfang), der
# komplette Dollarbetrag geht verloren. _OCR_DIGIT_MAP wird NUR auf den
# unmittelbar auf ein "(O)XX "-Praefix folgenden Code-Kandidaten angewandt
# (siehe Muster 9 unten in parse_line_items) UND nur uebernommen, wenn das
# Ergebnis exakt dem HTSUS-Zahlenformat entspricht - verhindert, dass
# unbeteiligter Text versehentlich veraendert wird.
_OCR_DIGIT_MAP = str.maketrans({
    "O": "0", "o": "0",
    "I": "1", "l": "1",
    "Z": "2",
    "S": "5", "s": "5",
    "G": "6",
    "B": "8",
    "P": "9", "g": "9",
})


def _fix_ocr_htsus_token(m):
    """Callback fuer Muster 9: versucht den direkt nach einem "(O)XX
    "-Praefix stehenden Code-Kandidaten (m.group(2)) ueber _OCR_DIGIT_MAP in
    ein gueltiges HTSUS-Zahlenformat (XXXX.XX.XXXX bzw. XXXX.XX.XX) zu
    uebersetzen. Nur bei eindeutigem Erfolg wird ersetzt, sonst bleibt der
    Originaltext unveraendert stehen (keine Verschlimmbesserung)."""
    prefix, candidate = m.group(1), m.group(2)
    fixed = candidate.translate(_OCR_DIGIT_MAP)
    if re.match(r"^\d{4}[.,]\d{2}[.,]\d{2,4}$", fixed):
        return prefix + fixed
    return m.group(0)


INVOICE_RE = re.compile(
    r"Inv\s*#\s*(?P<inv_no>\d+)"          # "Inv #001"
    r"(?:\s*[-|)]+\s*|\s+)"               # Trennzeichen: " - " | " -| " | " ") | " "
    # G-180 (2026-11-16, Nutzer-PDF "3163989142 U52-16591599.pdf"): manche
    # Lieferanten-/Spediteur-Rechnungsreferenzen tragen ein Buchstaben-
    # Praefix (z.B. "LGD5270001639" bei L.G. Balakrishnan & Bros. Ltd.,
    # Indien - bestaetigt gegen purchasing_data.referenzbeleg desselben
    # Lieferanten/derselben Bestellung 5500001386, dort identisches Format
    # "LGD5250002106" etc.). Die bisherige rein numerische Vorgabe
    # ("\d{6,12}") liess die GESAMTE Zeile "Inv #001 - LGD5270001639 QTY:13
    # PX" durchfallen (kein Match -> current blieb None -> Zeile komplett
    # verworfen, OHNE jede Rechnungsreferenz fuer diese Warenposition).
    # [A-Z]{0,5} ist rein additiv (0 Buchstaben = identisches Verhalten wie
    # zuvor fuer die bisher bekannten, rein numerischen Referenzen).
    r"(?P<inv_ref>[A-Z]{0,5}\d{6,12})"    # Rechnungsreferenz (optional 0-5 Grossbuchstaben + 6-12 Ziffern)
    r"(?:\s+\S+)?"                        # optionale Zwischenfelder (OCR-Artefakte)
    r"\s+(?:[QqGgfF](?:TY|ty|ry)|TY|ty)[:.]?\s*"  # "QTY:" / "TY:" / "Qty:" / "Qry:" / "fry:" (OCR-Fehler Q→f)
    r"(?P<inv_qty>\S+)"                   # Menge
)

# HTSUS-Hauptzeile mit Gewicht/Menge: "[S ]XXXX.XX.XXXX weight netqty [cols] rate [amount]"
# Optionaler Buchstabe (z.B. "S" = Special) vor der HTSUS-Nummer; Zollsatz
# kann "FREE" (kein Betrag) oder z.B. "2.5%" (mit Betrag) sein.
HTSUS_RE = re.compile(
    # Optionales "(O)XX "-Präfix (Origin-Kennzeichen, z.B. "(O)FR ", "(O)DE ")
    # OCR schreibt manchmal "8708.99,8180" (Komma statt zweitem Punkt) -> [.,] erlauben
    #
    # G-31 (2026-10-13): Nutzer-Meldung "Positionen nicht vollstaendig
    # gelesen" bei zwei echten Entries - Ursache gefunden: gross_weight UND
    # net_qty sind beide PFLICHTFELDER (zwei aufeinanderfolgende Zahlen
    # erforderlich). Bei manchen Warenpositionen druckt das Formular aber
    # NUR EINE Zahl zwischen HTSUS-Code und Zollsatz (z.B.
    # "8409.91.5085 41826 2.5% 1,045.65" statt "8409.91.5085 207 3335 2.5%
    # 83.38"). Ohne die hier ergaenzten "(?!\.\d)"-Lookaheads matchte
    # net_qty in diesem Fall faelschlich nur die fuehrende Ziffer der Rate
    # ("2" aus "2.5%") - der Treffer "gelang" dadurch scheinbar, lieferte
    # aber rate=None/duty_amount=None (beide danach folgenden optionalen
    # Gruppen brauchen \s+, das nach ".5%..." fehlt) und der echte
    # Dollarbetrag wurde STILLSCHWEIGEND VERWORFEN, statt ueber den
    # EXTRA_TARIFF_RE-Fallback korrekt erfasst zu werden (der bei einem
    # echten Nicht-Treffer von HTSUS_RE gegriffen haette). Bestaetigt an
    # echtem Entry U52-1657857-0: 5 Positionen mit insgesamt 2.873,77 USD
    # fehlendem Zollbetrag genau durch dieses Muster. Fix: gross_weight und
    # net_qty duerfen nicht in eine Dezimalzahl hineinmatchen (".Ziffer"
    # direkt danach) - dann schlaegt HTSUS_RE korrekt fehl und
    # EXTRA_TARIFF_RE uebernimmt die Zeile stattdessen korrekt.
    #
    # G-32 (2026-10-13): Nutzer-Meldung "Positionen nicht vollstaendig
    # gelesen" bei Entry U52-1657799-4 - zweite Ursache gefunden (zusaetzlich
    # zum Stoerzeichen-Fix "Muster 7"): Bei OCR'ten PDFs schreibt Tesseract
    # das Origin-Praefix manchmal MIT Leerzeichen zwischen "(O)" und dem
    # Laendercode, z.B. "(O) FR 9903.82.02 50% 6.562,00" statt
    # "(O)FR 9903.82.02 ...". Die alte Regex "\(O\)[A-Z]{2}\s+" erwartet
    # das Laenderkuerzel UNMITTELBAR nach ")" (kein Leerzeichen) und matcht
    # in diesem Fall ueberhaupt nicht - weder "(O)" noch "FR" werden vom
    # optionalen "[A-Z]?"-Fallback aufgefangen (das "(" ist kein A-Z), also
    # schlaegt die GESAMTE Zeile fehl (auch EXTRA_TARIFF_RE und
    # HTSUS_LABEL_RE haben dasselbe Problem). Fix: "\s*" zwischen "(O)" und
    # Laendercode toleriert beide Schreibweisen. Bestaetigt an echtem Entry
    # U52-1657799-4: 3 weitere Positionen ("(O) FR 9903.82.02 50%
    # 6.562,00", "(O) FR 7315.12.0020 415 13124 FREE", "(O) FR 9903.03.06")
    # betroffen.
    r"^\s*(?P<origin_pfx>\(O\)\s*[A-Z]{2}\s+)?[A-Z]?\s*(?P<htsus>\d{4}[.,]\d{2}[.,]\d{4})\s+(?P<gross_weight>[\d,]+)(?!\.\d)\s+(?P<net_qty>[\d,]+)(?!\.\d)"
    # Extra-Zahlenfelder ueberspringen, aber NICHT Anfang einer Rate "2.5%" oder "FREE"
    r"(?:\s+(?![\d.]+%|FREE)[\d,]+)*"
    r"(?:\s+(?P<rate>(?:[\d.,]+%|FREE)))?"   # Rate optional: OCR kann Rate auf naechste Zeile setzen
    r"(?:\s+(?P<duty_amount>[\d,]+[.,]\d{2}))?",  # Betrag fehlt bei FREE; OCR: Komma als Dezimaltrenner
    re.M,
)

# Standalone-Rate-Zeile: OCR trennt manchmal "2.5%  14.00" auf eigene Zeile
# (wenn HTSUS-Zeile zu lang ist). Wird der letzten _hts_row ohne Rate zugeordnet.
RATE_LINE_RE = re.compile(
    # [\s|:.]*$ statt \s*$: OCR hängt Spaltenrahmen-Zeichen " |", " :", " ." an
    r"^\s*(?P<rate_s>[\d.,]+%|FREE)(?:\s+(?P<duty_s>[\d,]+[.,]\d{2}))?[\s|:.]*$"
)

# Zusaetzliche Zoll-/Tarif-Unterzeile derselben Position - Format
# "<HTSUS-/Programmcode> [<Entered-Value>] <Zollsatz> [<Betrag>]"
# Beispiele:
#   "9903.01.10   25%   2,512.50"         (kein Entered Value)
#   "9903.81.90   1   25%   7,174.25"     (Entered Value "1" bei Section-232)
#   "9903.01.14   FREE"                   (kein Betrag bei 0%-/FREE-Positionen)
# Betrag ist optional (fehlt bei FREE-Positionen wie USMCA-Ausnahmen).
EXTRA_TARIFF_RE = re.compile(
    # Optionales "(O)XX "-Präfix (Origin-Kennzeichen) wie in HTSUS_RE
    # G-32: "\s*" toleriert OCR-Variante "(O) XX " (mit Leerzeichen).
    r"^\s*(?:\(O\)\s*[A-Z]{2}\s+)?(?P<htsus2>\d{4}[.,]\d{2}[.,]\d{2,4})\s+"
    # G-46 (2026-10-15): "336"/DHL-Broker-Format-PDFs schieben bei manchen
    # Section-232-Zusatzzoll-Zeilen ein Gewicht+Einheit-Token zwischen HTSUS-
    # Code und Entered-Value/Zollsatz ein, z.B.
    # "9903.81.90 1845 KG 0 50.00% 15280.00" statt "9903.81.90 0 50.00% ...".
    # Optional, da das Normalformat (ohne KG-Token) weiterhin matchen muss.
    r"(?:(?P<weight_kg2>[\d,]+(?:[.,]\d+)?)\s*KG\s+)?"
    # Optionale Zwischen-Spalten: Entered Value (z.B. "1" bei Section-232-Zeilen)
    r"(?:(?P<entered2>[\d,]+)\s+)?"
    r"(?P<rate2>(?:[\d.,]+%|FREE))"
    r"(?:\s+(?P<amount2>[\d,]+[.,]\d{2}))?[\s|:.]*$",  # [\s|:.]*: trailing Spaltenrahmen-Zeichen
    re.M,
)

# HTSUS-Code ohne Rate/Betrag (Kennzeichnungszeile, z.B. "9903.01.26" allein):
# Wird als Unterzeile mit leerem Zollsatz/Betrag erfasst.
# G-32 (2026-10-13): Optionales "(O)XX "-Präfix ergänzt - Origin-Kennzeichen
# kann auch vor einer reinen Label-Zeile stehen (z.B. "(O) FR 9903.03.06"),
# analog zu HTSUS_RE/EXTRA_TARIFF_RE; "\s*" toleriert OCR-Variante "(O) XX ".
HTSUS_LABEL_RE = re.compile(
    r"^\s*(?:\(O\)\s*[A-Z]{2}\s+)?(?P<htsus_label>\d{4}[.,]\d{2}[.,]\d{2,4})[\s|:.]*$",
    re.M,
)
# Merchandise / Harbor Maintenance Fee:
# - \s* erlaubt Leerzeichen zwischen Wörtern (pdfplumber-Variante)
# - [Mm]? / [Hh]? fängt OCR-Ausfall des ersten Buchstabens ab:
#   "lerchandise Processing Fee" (M→l oder fehlt) bzw. "arbor Maintenance Fee"
# - [\d.,]+%? macht % optional: OCR liest "0.3464%" manchmal als "0.34648"
#   (% → 8) oder "0.34648" (% fehlt ganz); _norm_rate korrigiert danach.
MPF_RE = re.compile(r"[Mm]?erchandise\s*Processing\s*Fee\s*([\d.,]+%?)\s*([\d,]+[.,]\d{2})?")
HMF_RE = re.compile(r"[Hh]?arbor\s*Maintenance\s*Fee\s*([\d.,]+%?)\s*([\d,]+[.,]\d{2})?")
INVOICE_VALUE_RE = re.compile(r"INVOICEVALUE:\s*([\d,]+)\s*=\s*([\d,]+)\s*@\s*([\d.]+)\s*([A-Z]{3})")
AD_CVD_RE = re.compile(r"^\s*(\d+)\s+(NO|YES)\s+([A-Za-z0-9]+)\s*$", re.M | re.I)


def _norm_amount(s):
    """Normalisiert OCR-Betragsstrings – entfernt Tausender-Trennzeichen,
    wandelt Dezimalkomma in Punkt um.

    Beispiele:
      '251,25'    -> '251.25'   (europäisches Dezimalkomma)
      '2,058.03'  -> '2058.03'  (US-Tausender-Komma + Punkt-Dezimale)
      '26,011.74' -> '26011.74'
      '1,234'     -> '1234'     (kein Dezimalanteil)
      '0.50'      -> '0.50'     (unveränderter Punkt-Dezimalwert)
      None        -> None
    """
    if not s:
        return s
    import re as _re
    # Fall 1a: Europäisches Dezimalkomma OHNE Tausenderpunkt: "251,25" → "251.25"
    # Erkennung: endet auf Komma + genau 2 Ziffern, kein Punkt vorhanden
    if _re.match(r'^\d[\d.,]*,\d{2}$', s) and '.' not in s:
        idx = s.rfind(',')
        return s[:idx].replace('.', '').replace(',', '') + '.' + s[idx+1:]
    # Fall 1b: Europäisches Format MIT Tausenderpunkt: "1.234,56" / "26.011,74"
    # Erkennung: Gruppen à 3 Ziffern getrennt durch Punkte, Komma als Dezimaltrenner
    if _re.match(r'^\d{1,3}(\.\d{3})+,\d{2}$', s):
        return s.replace('.', '').replace(',', '.')
    # Fall 2: US-Format mit Tausender-Komma und Punkt-Dezimale: "2,058.03"
    if _re.match(r'^\d[\d,]*\.\d+$', s):
        return s.replace(',', '')
    # Fall 3: Nur Tausender-Komma, kein Dezimalanteil: "1,234"
    if _re.match(r'^\d[\d,]+$', s) and ',' in s:
        return s.replace(',', '')
    return s


def _norm_rate(s):
    """Normalisiert OCR-Artefakte in Zollsatz-Strings – ADDITIV.

    Beispiele:
      '0,.3464%'  → '0.3464%'   (OCR-Komma vor Dezimalstelle)
      '0.34648'   → '0.34648%'  (% fehlt / als Ziffer gelesen → % ergänzen)
      '2,5%'      → '2.5%'      (Komma als Dezimaltrenner)
      '25'        → '25%'       (% komplett vergessen)
      None        → None
    """
    if not s:
        return s
    # OCR-Komma direkt vor Punkt entfernen: "0,.3464" → "0.3464"
    # WICHTIG: Nur vor Punkt, NICHT vor Ziffer – sonst wird "0,3464%" zu "03464%"
    # Das Dezimalkomma ("0,3464" → "0.3464") behandelt der Replace-Block unten.
    s = re.sub(r',(?=\.)', '', s)
    # Komma als Dezimaltrenner → Punkt: "2,5" → "2.5"
    if ',' in s:
        s = s.replace(',', '.')
    # % fehlt am Ende → ergänzen (Kontext ist immer Zollsatz/Fee)
    if not s.endswith('%'):
        s = s + '%'
    return s


# Standalone-Betrag auf eigener Zeile (OCR trennt Betrag von Rate ab):
# Beispiel: HTSUS_RE erfasst "2.5%" aber nicht "76.08" (auf nächster Zeile).
# [\s:]* am Ende: OCR hängt oft " :" an Zeilenenden an (Spaltenrahmen).
AMOUNT_ONLY_RE = re.compile(r"^\s*(?P<amt>[\d,]+[.,]\d{2})[\s|:.]*$")


def _new_item(source_block, carry_invoice=None):
    item = {
        "source_block": source_block,
        # Sammelt mehrere Zoll-/HTSUS-Unterzeilen derselben Warenposition
        # (z.B. IEEPA-Ausnahme + Section-232-Zoll + regulärer HTSUS-Zoll mit
        # je eigenem Zollsatz/Betrag) - wird beim Abschluss der Position in
        # mehrere Datenbankzeilen aufgeteilt (siehe _expand_item). Wird vor
        # dem Speichern wieder entfernt (kein DB-Feld).
        "_hts_rows": [],
        "line_no": None,
        "country_of_origin_line": None,
        "program_code": None,
        "description": "",
        "htsus_no": None,
        "gross_weight": None,
        "net_quantity": None,
        "htsus_rate": None,
        "duty_amount": None,
        "entered_value": None,
        "manifest_qty": None,
        "relationship": None,
        "visa_no": None,
        "mpf_rate": None,
        "mpf_amount": None,
        "hmf_rate": None,
        "hmf_amount": None,
        "invoice_no": None,
        "invoice_reference": None,
        "invoice_qty": None,
        "invoice_value_qty": None,
        "invoice_value_amount": None,
        "invoice_value_rate": None,
        "invoice_value_currency": None,
    }
    if carry_invoice:
        for k in ("invoice_no", "invoice_reference", "invoice_qty"):
            item[k] = carry_invoice.get(k)
    return item


def _expand_item(item):
    """Wandelt ein Sammel-Item in eine oder mehrere fertige Datenbankzeilen
    um: Eine Warenposition (Block 27 Zeilennummer) kann mehrere Zoll-/HTSUS-
    Unterzeilen mit jeweils eigenem Zollsatz und Zollbetrag enthalten (z.B.
    IEEPA-Ausnahmecode 9903.xx.xx + zusaetzlicher Section-232-/Reziprozitaets-
    zoll + der eigentliche HTSUS-Code des Produkts). Jede dieser erkannten
    Unterzeilen wird als eigener Datensatz in 'entry_lines' gespeichert -
    mit denselben Stammdaten (Zeilen-Nr., Ursprungsland, Programmcode,
    Beschreibung, Rechnungsdaten, MPF, AD/CVD usw.), aber eigenem
    HTSUS-Code/Zollsatz/Betrag/Menge. Gibt es keine erkannten Unterzeilen,
    wird das Item unveraendert (mit leeren HTSUS-Feldern) zurueckgegeben -
    wie bisher bei einfachen Positionen mit nur einem Zollsatz."""
    hts_rows = item.get("_hts_rows") or []
    base = {k: v for k, v in item.items() if k != "_hts_rows"}
    # Fallback: line_no aus invoice_no ableiten wenn OCR die Zeilennummern-Zeile
    # nicht erkannt hat (z.B. "O01" statt "001" durch OCR-Zeichenfehler)
    if not base.get("line_no") and base.get("invoice_no"):
        base["line_no"] = base["invoice_no"]
    if not hts_rows:
        return [base]
    expanded = []
    for hts in hts_rows:
        # Plausibilitaetspruefung: Zollbetrag = net_quantity x rate?
        # Korrigiert typischen OCR-Lesefehler "7" -> "1" (z.B. 72.78 -> 12.78)
        _duty_ocr_correction(hts)
        row = dict(base)
        row.update(hts)
        expanded.append(row)
    return expanded


def _duty_ocr_correction(hts):
    """Korrigiert OCR-Fehler im Zollbetrag durch Plausibilitaetspruefung.
    Wenn net_quantity * rate dem erwarteten Zollbetrag entspricht, aber der
    OCR-Wert stark abweicht, wird der erste Ziffer durch alle moeglichen
    Ziffern (2-9) getestet und die passende verwendet.
    Nur aktiv wenn Verhaeltnis erwartet/ist zwischen 2 und 12 liegt
    (d.h. genau 1 Stelle im ersten Digit falsch gelesen)."""
    if hts.get("htsus_no") in ("MPF", "HMF"):
        return
    duty_str  = hts.get("duty_amount")
    rate_str  = hts.get("htsus_rate")
    qty_str   = hts.get("net_quantity")
    if not (duty_str and rate_str and qty_str and rate_str.upper() != "FREE"):
        return
    try:
        duty     = float(duty_str.replace(",", ""))
        rate_pct = float(rate_str.rstrip("%").replace(",", "."))
        qty      = float(qty_str.replace(",", ""))
    except (ValueError, AttributeError):
        return
    if rate_pct <= 0 or qty <= 0 or duty <= 0:
        return
    expected = qty * rate_pct / 100
    # Wenn erwartet und gelesen innerhalb 2% -> kein Korrekturbedarf
    if abs(expected - duty) / expected <= 0.02:
        return
    # Nur korrigieren wenn Verhaeltnis 2-12 (= erster Digit falsch gelesen)
    ratio = expected / duty
    if not (2.0 <= ratio <= 12.0):
        return
    # Ersten Digit durch 2-9 ersetzen und passendsten Wert suchen
    clean = duty_str.replace(",", "")
    if not clean or not clean[0].isdigit():
        return
    best_candidate = None
    best_diff = abs(expected - duty)
    for d in "23456789":
        candidate_str = d + clean[1:]
        try:
            candidate = float(candidate_str)
        except ValueError:
            continue
        diff = abs(expected - candidate)
        if diff / expected <= 0.02 and diff < best_diff:
            best_diff = diff
            best_candidate = candidate_str
    if best_candidate:
        hts["duty_amount"] = best_candidate


def parse_line_items(text, source_block="main"):
    """Extrahiert Wareneinträge (eine pro Block 27 Zeilennummer) aus dem
    übergebenen CBP-Seitentext (Haupt- oder Continuation-Sheet).

    Auf Continuation Sheets fehlt mitunter die exakte Tabellenkopf-Markierung
    ("Line / A. HTSUS No." bzw. "No. / B. AD/CVD Case No."), die auf der
    Hauptseite zur Erkennung des Tabellenstarts dient (Textextraktion kann
    den Kopf anders umbrechen). Daher wird auf Folgeseiten direkt ab der
    ersten Zeile nach Positionen gesucht.

    Außerdem werden AD/CVD-Zeilen (Format "<Nummer> NO/YES <Code>", z. B.
    "600 NO C259") von echten Positionszeilen (Format "<3-stellige Nr.>
    <Länderkürzel> <Programmcode...>") unterschieden: eine AD/CVD-Zeile
    sieht oberflächlich wie eine 3-stellige Zeilennummer + 2 Großbuchstaben
    aus, ist aber keine neue Warenposition - daher Ausschluss von "NO"/"YES"
    als Länderkürzel."""
    if not text:
        return []

    items = []
    current = None

    lines = text.split("\n")
    started = (source_block != "main")
    for raw in lines:
        line = raw.rstrip()
        # ── OCR-Normalisierung: Zeile vor Regex-Matching bereinigen ──────────
        # Alle Korrekturen sind ADDITIV (neue Fälle hinzufügen, nichts entfernen).
        #
        # Muster 1: "8708 .99,8180" oder "8708 ,99,8180" → "8708.99.8180"
        #   (Leerzeichen vor Gruppe 2; Punkt ODER Komma als erstes Trennzeichen)
        line = re.sub(r'(\d{4})\s+[,.](\d{2})[.,]\.?(\d{4})', r'\1.\2.\3', line)
        # Muster 2: "8708.99 8180" → "8708.99.8180"
        #   (fehlendes Trennzeichen vor letzter 4-Ziffern-Gruppe)
        line = re.sub(r'(\d{4}[.,]\d{2})\s+(\d{4})(?=\s|$)', r'\1.\2', line)
        # Muster 3: "18708.99.8180" → "8708.99.8180"
        #   (führende "1" = OCR-Artefakt aus Spaltenrahmen "|" → "1")
        line = re.sub(r'(?<!\d)1(\d{4}[.,]\d{2}[.,]\d{2,4})(?=\s|$)', r'\1', line)
        # Muster 4: "160.18-" → "160.18"  (CBP-Korrektur-Minus nach Betrag)
        line = re.sub(r'(\d{2})-(?=[\s:]*$|[\s:])', r'\1', line)
        # Muster 10 (ADDITIV, G-38, 2026-10-13): OCR fuegt manchmal ein
        # Leerzeichen NACH dem Tausender-Komma eines Dollarbetrags ein, z.B.
        # "10, 368.50" statt "10,368.50" (die Rate-/Betrags-Regexes
        # [\d,]+[.,]\d{2} erlauben kein eingebettetes Leerzeichen und
        # verwerfen die GESAMTE Zeile, weil das Zeilenende dadurch nicht mehr
        # auf "[\s|:.]*$" passt). Bestaetigt an echtem Entry U52-1657509-7,
        # Position 016 ("9903.82.02 50% 10, 368.50") - der komplette
        # Zollbetrag von 10,368.50 USD ging dadurch verloren (exakt die
        # gemeldete Abweichung). Fix: Leerzeichen zwischen Tausender-Komma
        # und der folgenden 3-stelligen Gruppe + Dezimalteil entfernen.
        line = re.sub(r'(?<=\d),\s+(\d{3}[.,]\d{2}(?:\s|$))', r',\1', line)
        # Muster 6 (ADDITIV): Führendes "|" nach Zeilennummer entfernen.
        # OCR liest senkrechten Spaltenrahmen als "|" direkt vor dem Ländercode.
        # Beispiel: "001 |CA EO 25% DUTY" → "001 CA EO 25% DUTY"
        line = re.sub(r'^(\s*0\d{2}\s+)\|', r'\1', line)
        # Muster 5 (ADDITIV): Trailing OCR-Spaltenrahmen-Zeichen entfernen.
        # CBP-Formulare haben senkrechte Linien die als " |", " :", " ." gelesen werden.
        # Beispiele: "9903.01.10 25% 5,024.75 |" → "9903.01.10 25% 5,024.75"
        #            "8708.99.8180 81 4849 2.5% 361.08 ." → "...361.08"
        # Bereits-tolerante Regex-Enden ([\s|:.]*$) bleiben als zweite Absicherung.
        line = re.sub(r'(?<=\d)[\s]+[|:.]+\s*$', '', line)
        # Muster 11 (ADDITIV, G-41, 2026-10-14): Trailing OCR-Spaltenrahmen-
        # Zeichen, das NICHT direkt nach einer Ziffer steht (Muster 5 deckt
        # nur den Fall "(?<=\d)...$" ab) und zu einem EINZELNEN Buchstaben
        # statt zu |/:/. verlesen wird. Bestaetigt an echtem Entry
        # U52-1654113-1: "9903.81.90 50% 1,161.50 i" (Zollbetrag-Zeile) UND
        # "283 KG i" (Gewicht-Zeile) - beide mit trailing " i" statt des
        # senkrechten Spaltenrahmens. EXTRA_TARIFF_RE/RATE_LINE_RE/
        # HTSUS_LABEL_RE verlangen "[\s|:.]*$" am Zeilenende - ein
        # zusaetzliches "i" (oder aehnliche schmale Glyphen wie l/I/j/y/!,
        # die OCR fuer eine duenne senkrechte Linie einsetzt) lassen die
        # GESAMTE Zeile (inkl. Zollbetrag) durchfallen. Nur EIN einzelnes
        # Zeichen aus dieser engen Menge wird entfernt (nicht mehrbuch-
        # stabige echte Woerter wie "KG"/"PX"/"NO"), und nur wenn davor ein
        # abgeschlossenes Token (kein Leerzeichen) steht.
        line = re.sub(r'(?<=\S)\s+[ilIjy!]\s*$', '', line)
        # Muster 8 (ADDITIV, G-34, 2026-10-13): Das Herkunfts-Praefix "(O)"
        # (Block 33, "Country of Origin"-Kennzeichnung) wird bei schlecht
        # gescannten Seiten manchmal verstuemmelt: entweder haengt Tesseract
        # ein Stoerzeichen MITTEN hinein ("(O})SK" statt "(O)SK"), oder die
        # oeffnende Klammer selbst wird durch ein aehnliches Symbol ersetzt
        # ("{O)SK" statt "(O)SK"). Beides bringt HTSUS_RE/EXTRA_TARIFF_RE aus
        # dem Takt (die ein sauberes "(O)XX "-Praefix erwarten) und kostet
        # die komplette Zollbetrag-Zeile. Bestaetigt an echtem Entry
        # U52-1657095-7: Positionen 018 ("(O})SK", 311.30 USD) und 019
        # ("{O)SK", 161.60 USD). Toleranz: oeffnende/schliessende Klammer
        # darf "(", "[" oder "{" bzw. ")", "]" oder "}" sein, zusaetzlich ist
        # HOECHSTENS ein Stoerzeichen zwischen "O" und der schliessenden
        # Klammer erlaubt - wird immer auf das saubere "(O)" normalisiert.
        # Zusaetzlich toleriert: "O" (Buchstabe) wird manchmal als "0"
        # (Ziffer Null) gelesen, z.B. "(0)HU" statt "(O)HU" - bestaetigt an
        # echtem Entry U52-1657095-7, Positionen 002-005.
        line = re.sub(r'[(\[{]\s*[O0]\s*[^A-Za-z\s]{0,1}\s*[)\]}]', '(O)', line)
        # Muster 9 (ADDITIV, G-34, 2026-10-13): einzelne mit Grossbuchstaben
        # verwechselte Ziffern am Anfang eines HTSUS-Codes direkt nach einem
        # (bereits per Muster 8 normalisierten) "(O)XX "-Praefix korrigieren,
        # z.B. "(O)SK B409.91.5085" -> "(O)SK 8409.91.5085". Siehe
        # _fix_ocr_htsus_token()-Docstring fuer Details/Belegstellen.
        # "\s*" (statt zwingend direkt anliegend) zwischen "(O)" und dem
        # Laendercode analog zur G-32-Toleranz - bestaetigt an echtem Entry
        # U52-1657095-7, Position 018 ("(O) SK B409.91.9990", MIT
        # Leerzeichen -> ohne diese Toleranz blieb die Zeile unkorrigiert
        # und die komplette Zolllinie (77.83 USD) ging verloren.
        line = re.sub(
            r'(\(O\)\s*[A-Z]{2}\s+)([A-Za-z0-9]{4}[.,]\d{2}[.,]\d{2,4})',
            _fix_ocr_htsus_token, line)
        # Muster 7 (ADDITIV, G-31, 2026-10-13, erweitert G-34 2026-10-13):
        # Stoerzeichen DIREKT (ohne Leerzeichen) vor einem HTSUS-Code
        # entfernen. Bei Bild-/OCR-PDFs haengt Tesseract manchmal ein
        # einzelnes Rahmen-/Sonderzeichen ohne Leerraum an die Ziffernfolge
        # an, z.B. "}9903.82.02" statt "9903.82.02", "/7315.12.0020" oder
        # "[7315.12.0020". Ohne Fix matcht fuer diese Zeile WEDER HTSUS_RE
        # NOCH EXTRA_TARIFF_RE NOCH HTSUS_LABEL_RE (alle erwarten die
        # Ziffernfolge direkt nach dem optionalen "(O)XX "-Praefix) - der
        # komplette Dollarbetrag dieser Zeile geht verloren. Bestaetigt an
        # echtem Entry U52-1657799-4: 4 Positionen mit zusammen 39.529,00
        # USD betroffen.
        # G-34: Zeichenklasse um "{" und "(" erweitert - an echten Entries
        # U52-1657095-7 ("(O) RU {9903.03.01 10% 912.50" - fehlendes
        # Stoerzeichen "{" kostete 912.50 USD einer Position mit NUR dieser
        # einen Zolllinie) und U52-1657095-7/U52-1657509-7 ("(O)FR
        # (9903.03.06", zusaetzliches "(" NACH dem regulaeren "(O)"-Praefix)
        # bestaetigt. Nur das jeweils EINE Stoerzeichen direkt vor der
        # Ziffernfolge wird entfernt (Lookbehind verlangt Leerzeichen davor),
        # das legitime "(O)"-Praefix selbst (gefolgt von Buchstaben, nicht
        # Ziffern) ist davon nicht betroffen.
        line = re.sub(r'(?<=\s)[{}()\[\]/\\|](?=\d{4}[.,]\d{2}[.,]\d{2,4}(?:\s|$))', '', line)
        # Muster 12 (ADDITIV, G-42, 2026-10-14): OCR verwechselt das
        # Prozentzeichen "%" am Ende eines Zollsatzes mit der Ziffer "8"
        # (die zwei Kreise/Bogen von "%" werden bei schlecht gescannten
        # PDFs leicht als "8" gelesen). Dadurch wird aus "25%" -> "258"
        # bzw. aus "2.5%" -> "2.58". RATE_LINE_RE/EXTRA_TARIFF_RE/die
        # Hauptmuster-Regex verlangen alle ein woertliches "%" (oder
        # "FREE") im Rate-Feld - ohne dieses schlaegt die GESAMTE Zeile
        # (inkl. Zollbetrag) fehl. Bestaetigt an echtem Entry
        # U52-1653810-3, Position 002: "9903.01.10 258 169.75" (sollte
        # "25% 169.75" sein) und "8708.99.8180 38 679 2.58 16.98" (sollte
        # "... 2.5% 16.98" sein) - beide Zeilen zusammen exakt die
        # gemeldete Abweichung von 186,73 USD. Fix: ein Rate-Token (1-2
        # Ziffern, optional EIN Dezimalteil) wird nur dann als "%"-Variante
        # umgeschrieben, wenn direkt danach (durch Leerzeichen getrennt)
        # NUR NOCH ein Dollarbetrag und das Zeilenende folgen - das grenzt
        # die Korrektur eng auf die Rate-Position direkt vor dem Zollbetrag
        # ein, sodass echte Gross-Weight-/Net-Quantity-Zahlen (die NICHT
        # unmittelbar vor dem Betrag am Zeilenende stehen) nicht
        # faelschlich veraendert werden.
        line = re.sub(
            r'(?<![\d.])(\d{1,2}(?:\.\d)?)8(?=\s+[\d,]+[.,]\d{2}\s*$)',
            r'\1%', line)
        # Muster 13 (ADDITIV, G-43, 2026-10-14): OCR verwechselt die
        # fuehrende Ziffer "8" eines HTSUS-Codes mit dem Grossbuchstaben
        # "B" (aehnliche Glyphenform, besonders bei komprimierten/
        # niedrig aufgeloesten Scans). Dadurch wird aus "8708.99.8180"
        # -> "B708.99.8180". HTSUS_RE/EXTRA_TARIFF_RE verlangen 4 Ziffern
        # am Anfang des Codes - ein Buchstabe an dieser Stelle laesst die
        # GESAMTE Zeile (inkl. Zollbetrag) durchfallen. Bestaetigt an
        # echtem Entry U52-1653810-3, Position 002: "B708.99.8180 38 679
        # 2.58 16.98" (siehe auch Muster 12 oben fuer den "2.58"-Teil
        # derselben Zeile). Eng begrenzt: nur ein einzelnes "B" direkt vor
        # einem sonst vollstaendigen HTSUS-Zahlenmuster (3 Ziffern + 2
        # Trenner-Gruppen) wird zu "8" korrigiert, nicht mehrbuchstabige
        # Praefixe oder Woerter.
        line = re.sub(r'(?<!\w)B(\d{3}[.,]\d{2}[.,]\d{2,4})\b', r'8\1', line)
        # ─────────────────────────────────────────────────────────────────────
        nline = _norm(line)
        # G-46 (2026-10-15): "336"/DHL-Broker-Format ("CBP Form 7501 (5/22)")
        # bricht die Tabellenkopf-Zeile anders um als die bisher bekannten
        # Formate - "Line" und "A. HTSUS No." stehen NICHT mehr auf derselben
        # Textzeile (stattdessen "Line  29. 30. 31. ..." gefolgt erst zwei
        # Zeilen spaeter von "No.  A. HTSUS No. A. Gross Weight Net Quantity
        # ..."), und das AD/CVD-Feld wurde zu "ADA/CVD" umbenannt
        # ("B. ADA/CVD No." statt "B. AD/CVD Case No."). Beide bisherigen
        # Marker ("LINEA.HTSUSNO" / "NO.B.AD/CVDCASENO") verfehlen dieses
        # Format komplett - dadurch bleibt "started" fuer die GESAMTE
        # Hauptseite False und JEDE Warenposition auf der Hauptseite wird
        # verworfen (bestaetigt an echtem Entry 336-3060480-4: Position 001
        # mit 2 Zolllinien + MPF, zusammen >15.000 USD, komplett verloren -
        # nur die Folgeseite mit Position 002 wurde noch erkannt). Fix:
        # zusaetzlicher, formatunabhaengiger Marker - "A. HTSUS No." direkt
        # gefolgt von "A. Gross Weight" (ohne Zwischenzeichen) kommt in
        # ALLEN bisher gesehenen Formaten ausschliesslich in dieser
        # Tabellenkopfzeile vor.
        if ("LINEA.HTSUSNO" in nline or "NO.B.AD/CVDCASENO" in nline
                or ("A.HTSUSNO" in nline and "GROSSWEIGHT" in nline)):
            started = True
            continue
        if not started:
            continue
        if "CBPFORM7501" in nline:
            break

        # LINE_START_RE vor INVOICE_RE prüfen: In layout=True-Extraktion können
        # Zeilennummer und Rechnungsverweis auf derselben Textzeile stehen
        # ("001 IEEPA-... Inv #001-182200893 QTY:1 PX"). Würde INVOICE_RE
        # zuerst feuern, würde die Zeilennummer auf dieser Zeile verloren gehen.
        m_start = LINE_START_RE.match(line)
        if m_start:
            # Filtere AD/CVD-Zeilen: Format A mit Land = NO/YES
            if m_start.group("country_of_origin_line") in ("NO", "YES"):
                pass  # Fällt durch zu nachfolgenden Checks (AD_CVD_RE etc.)
            else:
                if current and (current.get("line_no") or current.get("invoice_no") or current.get("_hts_rows")):
                    items.extend(_expand_item(current))
                    current = _new_item(source_block, carry_invoice=current)
                elif current is None:
                    current = _new_item(source_block)
                current["line_no"] = m_start.group("line_no")
                current["country_of_origin_line"] = m_start.group("country_of_origin_line")
                # Format A: program_code; Format B: alt_first_text als Beschreibungsstart
                prog = m_start.group("program_code") or m_start.group("alt_first_text") or ""
                current["program_code"] = prog.strip()
                # Auch Rechnungsverweis auf derselben Zeile erfassen (layout-Modus)
                m_inv_same = INVOICE_RE.search(line)
                if m_inv_same:
                    current["invoice_no"] = m_inv_same.group("inv_no")
                    current["invoice_reference"] = m_inv_same.group("inv_ref")
                    current["invoice_qty"] = m_inv_same.group("inv_qty")
                continue

        m_inv = INVOICE_RE.search(line)
        if m_inv:
            if current:
                items.extend(_expand_item(current))
            current = _new_item(source_block)
            current["invoice_no"] = m_inv.group("inv_no")
            current["invoice_reference"] = m_inv.group("inv_ref")
            current["invoice_qty"] = m_inv.group("inv_qty")
            continue

        # Continuation-Sheet-Carry-Forward: Gebühren (HMF/MPF) am Seitenanfang
        # gehören zur letzten Position der Vorgängerseite (nach SEE NEXT PAGE).
        # Damit sie nicht verloren gehen, erstellen wir einen Platzhalter-Item.
        # process_pdf weist diesen Gebühren danach die letzte bekannte line_no zu.
        if current is None and source_block != "main":
            if HMF_RE.search(line) or MPF_RE.search(line):
                current = _new_item(source_block)

        # Fix Air-PDFs: 9903.xx.xx-Zeile erscheint vor der HTSUS-Hauptzeile
        # (ohne vorangehende LINE_START / INVOICE_RE → current ist noch None).
        # Wir starten einen Platzhalter-Item damit die Zeile nicht verloren geht.
        #
        # G-28 (2026-10-12): Nutzer-Meldung "Abweichung" bei mehreren echten
        # Imports - Ursache gefunden: wenn eine Warenposition GENAU an einer
        # "... SEE NEXT PAGE(S) ..."-Seitengrenze endet, NACHDEM nur ihre
        # Beschreibung + ein Label-only-HTSUS-Code (z.B. "(O)HU 9903.94.44",
        # ohne Zollsatz/Betrag - IEEPA-/Kapitel-99-Kennzeichnung) auf der
        # Seite standen, beginnt die Folgeseite OHNE erneute Zeilennummer
        # (Format: "<Beschreibung>\n(O)XX 9903.xx.xx\n<Herkunfts-Code>\n
        # (O)XX <echter HTSUS-Code> <Gewicht> <Menge> <Zollsatz> <Betrag>").
        # current blieb bislang None (weder EXTRA_TARIFF_RE noch HTSUS_RE
        # wurden als Trigger fuer ein Platzhalter-Item geprueft), wodurch
        # die eigentliche Zoll-Hauptzeile (HTSUS_RE-Treffer, mit echtem
        # Dollarbetrag!) komplett verworfen wurde - bestaetigt an 2 echten
        # Imports mit je exakt einem fehlenden Positionsbetrag (317.60 USD
        # bzw. 118.65 USD). Fix: HTSUS_RE (die eigentliche Zoll-Hauptzeile)
        # und HTSUS_LABEL_RE (die vorausgehende Label-only-Zeile) loesen
        # jetzt ebenfalls ein Platzhalter-Item aus - analog zu EXTRA_TARIFF_RE.
        if current is None and (EXTRA_TARIFF_RE.match(line) or HTSUS_RE.match(line)
                                 or HTSUS_LABEL_RE.match(line)):
            current = _new_item(source_block)

        if current is None:
            continue

        m_hts = HTSUS_RE.match(line)
        if m_hts:
            # HTSUS-Code normalisieren: OCR schreibt manchmal "8708.99,8180" -> "8708.99.8180"
            htsus_code = m_hts.group("htsus").replace(",", ".")
            # Im (O)XX-Format (Dachser-Spedition) ist die 2. Zahl der Warenwert
            # (Feld 32.A Entered Value), keine Nettomenge.
            # Im klassischen Format (ohne Prefix) ist es die Nettomenge.
            _has_origin_pfx = bool(m_hts.group("origin_pfx"))
            current["_hts_rows"].append({
                "htsus_no": htsus_code,
                "gross_weight": m_hts.group("gross_weight"),
                "net_quantity": None if _has_origin_pfx else m_hts.group("net_qty"),
                "htsus_rate": m_hts.group("rate"),
                "duty_amount": _norm_amount(m_hts.group("duty_amount")),
                "entered_value": m_hts.group("net_qty") if _has_origin_pfx else None,
            })
            continue

        # Standalone-Rate-Zeile: "2.5%  14.00" auf eigener Zeile (OCR-Zeilenumbruch)
        # -> der letzten _hts_row ohne Rate zuordnen
        m_rate = RATE_LINE_RE.match(line)
        if m_rate and current["_hts_rows"] and current["_hts_rows"][-1]["htsus_rate"] is None:
            current["_hts_rows"][-1]["htsus_rate"] = m_rate.group("rate_s")
            current["_hts_rows"][-1]["duty_amount"] = _norm_amount(m_rate.group("duty_s"))
            continue

        # Standalone-Betrag-Zeile: "76.08 :" auf eigener Zeile wenn Rate schon
        # erfasst (OCR trennt Rate und Betrag auf separate Zeilen).
        # Nur anwenden wenn letzte _hts_row Rate hat aber keinen Betrag
        # und Rate != FREE (FREE-Positionen haben legitimerweise keinen Betrag).
        m_amt_only = AMOUNT_ONLY_RE.match(line)
        if m_amt_only and current["_hts_rows"]:
            _last = current["_hts_rows"][-1]
            if (_last["duty_amount"] is None
                    and _last["htsus_rate"] is not None
                    and _last["htsus_rate"] != "FREE"):
                _last["duty_amount"] = _norm_amount(m_amt_only.group("amt"))
                continue

        m_extra = EXTRA_TARIFF_RE.match(line)
        if m_extra:
            # Eigenstaendige zusaetzliche Zoll-/Tarifzeile derselben Position
            # (z. B. IEEPA-/Section-232-/301-Zusatzzoll mit Code 9903.xx.xx) -
            # wird als eigene Unterzeile mit eigenem HTSUS-Code, Zollsatz und
            # Betrag erfasst, NICHT als "Entered Value" einer anderen Zeile.
            # entered2 = optionaler Entered-Value vor dem Zollsatz (z.B. "1"
            # bei Section-232-Zeilen wie "9903.81.90  1  25%  7,174.25").
            # weight_kg2 = optionales Gewicht+"KG"-Token (G-46, "336"-Format,
            # z.B. "9903.81.90 1845 KG 0 50.00% 15280.00").
            current["_hts_rows"].append({
                "htsus_no":    m_extra.group("htsus2").replace(",", "."),
                "gross_weight": m_extra.group("weight_kg2"),
                "net_quantity": None,
                "htsus_rate":  m_extra.group("rate2"),
                "duty_amount": _norm_amount(m_extra.group("amount2")),
                "entered_value": m_extra.group("entered2"),
            })
            continue

        # HTSUS-Code allein (ohne Rate/Betrag) - Kennzeichnungszeile,
        # z.B. "9903.01.26" oder "9903.01.33" bei IEEPA-Ausnahme-Markierungen.
        # Wird als eigene Unterzeile ohne Zollsatz/Betrag gespeichert.
        m_label = HTSUS_LABEL_RE.match(line)
        if m_label:
            current["_hts_rows"].append({
                "htsus_no": m_label.group("htsus_label").replace(",", "."),
                "gross_weight": None,
                "net_quantity": None,
                "htsus_rate": None,
                "duty_amount": None,
                "entered_value": None,
            })
            continue

        m_adcvd = AD_CVD_RE.match(line)
        if m_adcvd:
            current["manifest_qty"] = m_adcvd.group(1)
            current["relationship"] = m_adcvd.group(2)
            current["visa_no"] = m_adcvd.group(3)
            continue

        m_mpf = MPF_RE.search(line)
        if m_mpf:
            _mpf_rate = _norm_rate(m_mpf.group(1))   # z.B. "0.34648" → "0.34648%"
            _mpf_amt  = _norm_amount(m_mpf.group(2))
            current["mpf_rate"]   = _mpf_rate
            current["mpf_amount"] = _mpf_amt          # kann None sein (OCR-Zeilenumbruch)
            # MPF auch als eigene Unterzeile in _hts_rows, damit sie als
            # dedizierter Datensatz in entry_lines erscheint (htsus_no="MPF")
            current["_hts_rows"].append({
                "htsus_no":     "MPF",
                "gross_weight": None,
                "net_quantity": None,
                "htsus_rate":   _mpf_rate,
                "duty_amount":  _mpf_amt,
                "entered_value": None,
            })
            continue

        # Standalone-Betrag nach MPF ohne Betrag (OCR-Zeilenumbruch: "1.94" auf eigener Zeile)
        if (current["_hts_rows"] and current["_hts_rows"][-1]["htsus_no"] == "MPF"
                and current["_hts_rows"][-1]["duty_amount"] is None):
            m_amt = re.match(r"^\s*([\d,]+[.,]\d{2})\s*$", line)
            if m_amt:
                _amt_val = _norm_amount(m_amt.group(1))
                current["_hts_rows"][-1]["duty_amount"] = _amt_val
                current["mpf_amount"] = _amt_val
                continue

        m_hmf = HMF_RE.search(line)
        if m_hmf:
            _hmf_rate = _norm_rate(m_hmf.group(1))
            _hmf_amt  = _norm_amount(m_hmf.group(2))
            # G-34 (2026-10-13): Wenn die Zeile mit dem "... SEE NEXT
            # PAGE(S) ..."-Seitenumbruch-Marker VERSCHMILZT (Tesseract
            # quetscht beides in eine Zeile), landet zwischen Zollsatz und
            # Betrag voellig unleserlicher Text ("arbor Maintenance Fee ...
            # Sel AHH PAGE(S) .. 28.08" statt "Harbor Maintenance Fee 0.125%
            # 28.08") - HMF_RE verlangt Betrag UNMITTELBAR nach dem
            # (ggf. ebenfalls verstuemmelten) Zollsatz und liefert dann
            # amount=None, der Betrag geht verloren. Bestaetigt an echtem
            # Entry U52-1657095-7, Position 017 (28.08 USD). Fallback: wenn
            # kein Betrag direkt gefunden wurde, den LETZTEN Zahlenwert der
            # Zeile (vor Zeilenende) als Betrag nehmen - bei einer einzelnen
            # "Harbor Maintenance Fee ..."-Zeile kommt dort nie etwas anderes
            # vor.
            if _hmf_amt is None:
                m_hmf_tail = re.search(r"([\d,]+[.,]\d{2})\s*$", line)
                if m_hmf_tail:
                    _hmf_amt = _norm_amount(m_hmf_tail.group(1))
            current["hmf_rate"]   = _hmf_rate
            current["hmf_amount"] = _hmf_amt
            current["_hts_rows"].append({
                "htsus_no":     "HMF",
                "gross_weight": None,
                "net_quantity": None,
                "htsus_rate":   _hmf_rate,
                "duty_amount":  _hmf_amt,
                "entered_value": None,
            })
            continue

        # Standalone-Betrag nach HMF ohne Betrag (OCR-Zeilenumbruch)
        if (current["_hts_rows"] and current["_hts_rows"][-1]["htsus_no"] == "HMF"
                and current["_hts_rows"][-1]["duty_amount"] is None):
            m_amt = re.match(r"^\s*([\d,]+[.,]\d{2})\s*$", line)
            if m_amt:
                _amt_val = _norm_amount(m_amt.group(1))
                current["_hts_rows"][-1]["duty_amount"] = _amt_val
                current["hmf_amount"] = _amt_val
                continue

        m_invval = INVOICE_VALUE_RE.search(line)
        if m_invval:
            current["invoice_value_qty"] = m_invval.group(1)
            current["invoice_value_amount"] = m_invval.group(2)
            current["invoice_value_rate"] = m_invval.group(3)
            current["invoice_value_currency"] = m_invval.group(4)
            continue

        # Warenbeschreibung (Block 28): Zeilen ohne erkanntes Muster, die
        # Großbuchstaben/Text enthalten und nicht nur Trennzeichen sind
        stripped = line.strip()
        if stripped and not re.match(r"^[_*=\s]+$", stripped) and "ASCERTAINEDTOTAL" not in nline:
            if re.match(r"^[A-Z0-9 ,.&/'\-()]+$", stripped) and len(stripped) > 3:
                current["description"] = (current.get("description", "") + " " + stripped).strip()

    if current and (current.get("line_no") or current.get("invoice_no") or current.get("_hts_rows")):
        items.extend(_expand_item(current))

    return items


# --------------------------------------------------------------------------
# 4. SQLite Schema & Speicherung
# --------------------------------------------------------------------------

SCHEMA = """
CREATE TABLE IF NOT EXISTS entries (
    id                              INTEGER PRIMARY KEY AUTOINCREMENT,
    source_file                     TEXT NOT NULL,
    source_page                     INTEGER,
    imported_at                     TEXT NOT NULL,

    filer_code_entry_no             TEXT,
    entry_type                      TEXT,
    summary_date                    TEXT,
    surety_no                       TEXT,
    bond_type                       TEXT,
    port_code                       TEXT,
    entry_date                      TEXT,
    importing_carrier               TEXT,
    mode_of_transport               TEXT,
    country_of_origin               TEXT,
    import_date                     TEXT,
    bl_or_awb_no                    TEXT,
    manufacturer_id                 TEXT,
    exporting_country               TEXT,
    export_date                     TEXT,
    it_no                           TEXT,
    it_date                         TEXT,
    missing_docs                    TEXT,
    foreign_port_of_lading          TEXT,
    us_port_of_unlading             TEXT,
    location_of_goods_go_no         TEXT,
    consignee_no                    TEXT,
    importer_no                     TEXT,
    reference_no                    TEXT,
    ultimate_consignee_name_address TEXT,
    importer_of_record_name_address TEXT,

    total_entered_value             TEXT,
    mpf_total                       TEXT,
    duty_total                      TEXT,
    tax_total                       TEXT,
    other_total                     TEXT,
    grand_total                     TEXT,
    declarant_name_title_signature_date TEXT,
    broker_filer_information        TEXT,
    broker_importer_file_number     TEXT,

    -- G-27 (2026-10-12): Spediteur-Rechnung (z.B. DACHSER) aus demselben PDF
    spediteur_name                  TEXT,
    spediteur_invoice_no            TEXT,
    spediteur_invoice_date          TEXT,

    -- G-27 (2026-10-12): Plausibilitaetspruefung Positionssumme vs. 44.Total
    duty_lines_sum                  REAL,
    duty_check_status               TEXT,
    duty_check_diff                 REAL,

    UNIQUE(filer_code_entry_no, source_file)
);

CREATE TABLE IF NOT EXISTS entry_lines (
    id                      INTEGER PRIMARY KEY AUTOINCREMENT,
    entry_id                INTEGER NOT NULL REFERENCES entries(id) ON DELETE CASCADE,
    source_block            TEXT,
    line_no                 TEXT,
    country_of_origin_line  TEXT,
    program_code            TEXT,
    description             TEXT,
    htsus_no                TEXT,
    gross_weight            TEXT,
    net_quantity            TEXT,
    htsus_rate              TEXT,
    duty_amount             TEXT,
    entered_value           TEXT,
    manifest_qty            TEXT,
    relationship            TEXT,
    visa_no                 TEXT,
    mpf_rate                TEXT,
    mpf_amount              TEXT,
    hmf_rate                TEXT,
    hmf_amount              TEXT,
    invoice_no              TEXT,
    invoice_reference       TEXT,
    invoice_qty             TEXT,
    invoice_value_qty       TEXT,
    invoice_value_amount    TEXT,
    invoice_value_rate      TEXT,
    invoice_value_currency  TEXT,

    UNIQUE(entry_id, source_block, line_no, htsus_no)
);

-- G-20 (2026-10-08): neu fuer die Web-Oberflaeche des YCONN-Moduls
-- "U.S. Tariff" - in der urspruenglichen CLI/Extractor-Datei gab es diese
-- Tabelle nicht, nur die Desktop-App (cbp7501_app.py) fuehrte eine
-- vergleichbare Liste im GUI-Prozess. Hier dauerhaft in der DB, damit die
-- Web-Oberflaeche nach einem Neustart des Orchestrators denselben Stand
-- (bereits verarbeitete Dateien) wieder sieht.
CREATE TABLE IF NOT EXISTS processed_files (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    file_name       TEXT NOT NULL,
    file_size       INTEGER,
    processed_at    TEXT NOT NULL,
    status          TEXT NOT NULL,   -- imported | no_cbp_page | error
    detail          TEXT,            -- z.B. "Entry U52-1651945-9, 3 Positionen"
    entry_count     INTEGER DEFAULT 0,
    line_count      INTEGER DEFAULT 0,
    uploaded_by     TEXT DEFAULT ''
);

-- G-20 (2026-10-08): Stammdaten/Konfiguration aus der alten Desktop-App
-- (C:\DEV\Tariff-Database\cbp7501.db) uebernommen - auf Nutzerwunsch, als
-- reine Nachschlage-Tabellen (noch ohne Verknuepfung zu den importierten
-- Entries/Positionen). Gleiche Tabellennamen/Spalten wie im Original, damit
-- ein spaeterer Abgleich mit der alten DB einfach bleibt. Befuellt wird die
-- Tabelle per einmaligem Datenimport (nicht bei jedem App-Start), die
-- CREATE-Statements hier sorgen nur dafuer, dass die Struktur auch bei einer
-- frisch angelegten Datenbank existiert.

CREATE TABLE IF NOT EXISTS htsus_claim_config (
    id                INTEGER PRIMARY KEY AUTOINCREMENT,
    htsus_no          TEXT NOT NULL UNIQUE,
    htsus_rate        TEXT,
    erstattungsfaehig TEXT CHECK(erstattungsfaehig IN ('ja','nein')) DEFAULT 'nein',
    comment_1         TEXT,
    comment_2         TEXT,
    comment_3         TEXT
);

CREATE TABLE IF NOT EXISTS stammdaten_zuord_mat_kd (
    id                 INTEGER PRIMARY KEY AUTOINCREMENT,
    mat_no_sap         TEXT,
    material_cat_sap   TEXT,
    kunden_nr          TEXT,
    sap_customer_name  TEXT
);

-- G-73 (2026-10-22, Nutzer-Wunsch): Lieferantenstamm (Material-Lieferant-
-- Zuordnung) - analog zu stammdaten_zuord_mat_kd (Kundenstamm) oben, aber
-- fuer die Gegenseite "woher kommt das Material" statt "wohin geht es".
-- Wird NICHT aus der alten Desktop-App migriert (dort nicht vorhanden),
-- sondern ausschliesslich per Excel-Import befuellt (siehe
-- import_mat_lieferant_from_excel() unten).
CREATE TABLE IF NOT EXISTS stammdaten_zuord_mat_lief (
    id                        INTEGER PRIMARY KEY AUTOINCREMENT,
    mat_no_sap                TEXT,
    material_bezeichnung_sap  TEXT,
    lieferant_nr              TEXT,
    sap_lieferant_name        TEXT
);

CREATE TABLE IF NOT EXISTS claim_kunde_settings (
    key   TEXT PRIMARY KEY,
    value TEXT
);

-- G-149 (2026-11-06, Nutzer-Wunsch): "Konfiguration"-Reiter - pro Zoll-Tarif
-- (siehe TARIFF_DUTY_CODE_LABELS, 39 bekannte Codes, gleiche Reihenfolge wie
-- duty_code_01..39 in tariff_db_import) hinterlegen, ob CBP, ein bestimmter
-- Kunde, oder beide die Kosten uebernehmen. duty_code_idx ist 1-basiert und
-- referenziert den Index in TARIFF_DUTY_CODE_LABELS/die duty_code_NN-Spalte -
-- diese Reihenfolge ist an die feste Excel-Vorlage (DB_Tariff.xlsx) gebunden
-- und aendert sich nicht.
-- G-150 (2026-11-06, Nutzer-Korrektur): die urspruengliche G-149-Annahme
-- "global pro Tarif" war falsch - pro Kunde werden unterschiedliche
-- Materialien importiert, und ein Kunde uebernimmt die Kosten nur fuer
-- BESTIMMTE Tarife (abhaengig von seinen Materialien). Derselbe Tarif-Code
-- kann also fuer Kunde A vom Kunden und fuer Kunde B von CBP uebernommen
-- werden. Primaerschluessel ist deshalb (duty_code_idx, kunden_nr) statt
-- duty_code_idx allein. 'cbp' ist kein gespeicherter Zustand mehr, sondern
-- der implizite Standard, wenn fuer (Tarif, Kunde) keine Zeile existiert -
-- das haelt die Tabelle schlank (nur "Ausnahmen", bei denen ein Kunde ganz
-- oder teilweise mitzahlt, werden gespeichert). Siehe
-- _migrate_tariff_cbp_kunde_config_schema() unten fuer die verlustfreie
-- Migration einer bereits auf dem Geraet existierenden G-149-Tabelle.
CREATE TABLE IF NOT EXISTS tariff_cbp_kunde_config (
    id            INTEGER PRIMARY KEY AUTOINCREMENT,
    duty_code_idx INTEGER NOT NULL,
    kunden_nr     TEXT NOT NULL,
    kundenname    TEXT,
    owner_type    TEXT NOT NULL DEFAULT 'kunde' CHECK(owner_type IN ('kunde','beide')),
    comment       TEXT,
    updated_at    TEXT,
    UNIQUE(duty_code_idx, kunden_nr)
);

-- G-151 (2026-11-06, Nutzer-Wunsch): "Für einen Kunden (Ford Motor) läuft
-- die Erstattung unter dem Kunden Ford Motor und unter einer Kundennummer
-- 88425 - bitte zusammenfassen." Ein realer Kunde kann unter mehreren SAP-
-- Kundennummern auftauchen (z.B. je Werk/Division in den Zoll-Tariff-
-- Stammdaten, plus ggf. einer eigenen Nummer aus einem anderen Modul wie
-- dem Sales-Datenbestand). tariff_kunden_gruppe fasst solche Nummern unter
-- EINEM Gruppennamen zusammen; tariff_kunden_gruppe_mitglied haelt die
-- Mitgliedschaft (kunden_nr ist PRIMARY KEY, damit eine Nummer immer nur
-- in genau einer Gruppe steckt). Ueberall, wo nach Kunde gruppiert/
-- gefiltert wird (Konfiguration-Tab, Details-Kunde), wird eine Gruppe wie
-- EIN Kunde behandelt - Schluessel dafuer ist "GRP<id>" (siehe
-- _load_kundengruppen()/resolve_kunden_selector() unten), eindeutig von
-- echten, rein numerischen SAP-Kundennummern unterscheidbar.
CREATE TABLE IF NOT EXISTS tariff_kunden_gruppe (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    gruppenname TEXT NOT NULL,
    updated_at  TEXT
);

CREATE TABLE IF NOT EXISTS tariff_kunden_gruppe_mitglied (
    kunden_nr  TEXT PRIMARY KEY,
    gruppe_id  INTEGER NOT NULL REFERENCES tariff_kunden_gruppe(id)
);

-- G-152 (2026-11-06, Nutzer-Wunsch): Verrechnungs-/Vollstaendigkeits-Report
-- - Ziel: jeder seit 01.01.2025 bezahlte Zoll-Tarif-Betrag muss monatlich
-- entweder an CBP beantragt ODER an den Kunden weiterverrechnet werden,
-- nichts darf "durchrutschen". Die CBP-Seite wird NICHT neu gespeichert,
-- sondern aus dem bereits vorhandenen claim_status/claim_value/payment_*
-- in tariff_db_import abgeleitet (siehe get_monatsabgleich_report() unten).
-- Die Kunden-Verrechnung existierte bisher nirgends - dafuer UND fuer die
-- IFRS-Erloesabgrenzung (Vertrag mit Kunde unterschrieben + CBP-Portal-
-- Zusage fuer die Auszahlung) legt diese Tabelle je (Monat, Tarif-Code,
-- Kunde) EINE Zeile an - dieselbe Granularitaet wie tariff_cbp_kunde_config
-- (G-149-151), kunden_nr darf also auch ein Gruppen-Key "GRP<id>" sein.
-- Ohne gespeicherte Zeile gilt kunde_status='offen' und keine IFRS-Zusage
-- (Standardfall) - nur Abweichungen vom Standard werden hier gespeichert.
CREATE TABLE IF NOT EXISTS tariff_monatsabgleich (
    id                      INTEGER PRIMARY KEY AUTOINCREMENT,
    year_month              TEXT NOT NULL,
    duty_code_idx           INTEGER NOT NULL,
    kunden_nr               TEXT NOT NULL,
    kunde_status            TEXT NOT NULL DEFAULT 'offen' CHECK(kunde_status IN ('offen','beantragt','verrechnet')),
    kunde_betrag            REAL,
    kunde_datum             TEXT,
    vertrag_unterschrieben  INTEGER NOT NULL DEFAULT 0,
    vertrag_datum           TEXT,
    cbp_portal_zusage       INTEGER NOT NULL DEFAULT 0,
    cbp_zusage_betrag       REAL,
    cbp_zusage_datum        TEXT,
    comment                 TEXT,
    updated_at              TEXT,
    UNIQUE(year_month, duty_code_idx, kunden_nr)
);

CREATE TABLE IF NOT EXISTS stammdaten_db_tariff (
    id                          INTEGER PRIMARY KEY AUTOINCREMENT,
    year_month                  TEXT,
    dachser_duty_doc_no         TEXT,
    entry_no_new                TEXT,
    line_item                   TEXT,
    tax_vol_total_doc           TEXT,
    tax_vol_total_doc_curr      TEXT,
    invoice_value                TEXT,
    invoice_value_curr          TEXT,
    merchandise_processing_fee  TEXT,
    harbour_fee                 TEXT,
    hts_3926_90_9989            TEXT,
    hts_3926_90_9905            TEXT,
    hts_8409_91_9990            TEXT,
    hts_8483_90_1050            TEXT,
    hts_8483_90_8080            TEXT,
    hts_8483_90_9990            TEXT,
    hts_8708_99_6805            TEXT,
    hts_8708_99_8180            TEXT,
    hts_9903_01_10_25           TEXT,
    hts_9903_01_10_35           TEXT,
    hts_9903_01_24a             TEXT,
    hts_9903_01_24b             TEXT,
    hts_9903_01_25              TEXT,
    hts_9903_01_33               TEXT,
    hts_9903_01_63               TEXT,
    hts_9903_01_77               TEXT,
    hts_9903_01_84               TEXT,
    hts_9903_02_09               TEXT,
    hts_9903_02_20               TEXT,
    hts_9903_02_58               TEXT,
    hts_9903_03_01               TEXT,
    hts_9903_81_90_25            TEXT,
    hts_9903_81_90_50            TEXT,
    hts_9903_81_91                TEXT,
    hts_9903_82_02                TEXT,
    hts_9903_82_09                TEXT,
    hts_9903_88_01                TEXT,
    hts_9903_88_03                TEXT,
    hts_9903_88_15                TEXT,
    hts_9903_94_05                TEXT,
    ascertained_other             TEXT,
    summe_tax                     TEXT,
    dachser_dokument              TEXT,
    entry_document                TEXT,
    vendor                        TEXT,
    vendor_name                   TEXT,
    vendor_origin_o               TEXT,
    vendor_origin_e               TEXT,
    invoice_no_delivery_note      TEXT,
    po_order_no                   TEXT,
    mat_no_sap                    TEXT,
    material_cat_sap              TEXT,
    quantity                      TEXT,
    rate                          TEXT,
    invoice_doc_value             TEXT,
    doc_currency                  TEXT,
    local_value_sap               TEXT,
    local_currency                TEXT,
    sap_customer_no                TEXT,
    sap_customer_name              TEXT,
    customer_part_no               TEXT,
    claim_status                   TEXT,
    claim_value_1                  TEXT,
    claim_value_2                  TEXT
);

-- G-44 (2026-10-14): Nutzer-Wunsch - Modul "U.S. Tariff" erweitern um den
-- Import des offiziellen CBP-Reports ("PBC U.S. Customs and Border
-- Protection Report (Main)", als Excel-Export aus dem CBP-eigenen
-- Portal/ACE geliefert) als zweite, unabhaengige Datenquelle neben den
-- selbst aus den Spediteur-PDFs ausgelesenen Werten. Ziel laut Nutzer-
-- Flowchart ("Solutions_Tariff_US.xlsx"): die PDF-Daten (bereits vorhanden)
-- und den CBP-Report zu einer gemeinsamen "Report for Finance"-Uebersicht
-- verknuepfen (siehe get_finance_overview()). Eine Zeile je Entry-Summary-
-- Position (Entry-Nr. + Entry-Summary-Line-Nr. + Tariff-Ordinal-Nr.) -
-- dieselbe Granularitaet wie im Excel-Export. Spaltennamen 1:1 aus den
-- Excel-Spaltenueberschriften abgeleitet (snake_case), damit ein spaeterer
-- Abgleich mit dem Original einfach bleibt.
CREATE TABLE IF NOT EXISTS cbp_report_lines (
    id                                  INTEGER PRIMARY KEY AUTOINCREMENT,
    source_file                         TEXT,
    imported_at                         TEXT NOT NULL,

    entry_summary_number                TEXT NOT NULL,
    entry_summary_status                TEXT,
    entry_type_code                     TEXT,
    importer_number                     TEXT,
    entry_date                          TEXT,
    entry_summary_date                  TEXT,
    initial_entry_summary_create_date   TEXT,
    country_of_origin_code              TEXT,
    country_of_export_code              TEXT,
    entry_summary_line_number           INTEGER,
    tariff_ordinal_number               INTEGER,
    hts_number_full                     TEXT,
    hts_number_first8                   TEXT,
    hts_number_first6                   TEXT,
    ieepa_tariff_indicator               TEXT,
    claim_number                        TEXT,
    claim_status                        TEXT,
    line_tariff_goods_value_amount      REAL,
    line_tariff_duty_amount             REAL,
    line_hmf_amount                     REAL,
    line_mpf_amount                     REAL,
    psc_filer_code                      TEXT,
    psc_filer_name                      TEXT,
    psc_indicator                       TEXT,
    psc_filing_explanation              TEXT,
    psc_reason                          TEXT,
    psc_reason_code                     TEXT,
    protest_number                      TEXT,
    protest_status                      TEXT,
    continuous_bond_number              TEXT,
    port_of_entry_code                  TEXT,
    port_of_entry_name                  TEXT,
    master_bol_number                   TEXT,
    house_bol_number                    TEXT,
    manufacturer_id                     TEXT,
    manufacturer_name                   TEXT,

    -- G-44 Nachtrag: der Report liefert pro Tarif-Position (Entry-Nr. +
    -- Line-Nr. + Ordinal-Nr.) eine EIGENE Zeile FUER JEDE darunter
    -- zusammengefasste House-BOL-Nr. (mehrere Teilsendungen/Container unter
    -- derselben Entry-Summary-Position) - Zollbetrag/MPF/HMF sind dabei je
    -- Zeile IDENTISCH (sie sind Positions-, nicht BOL-Betraege). Bestaetigt
    -- an echtem Report "ES-003_Entry_Summary_Holger.xlsx": Entry
    -- U5216575097, Position 10/1 erscheint 5x mit identischem Zollbetrag
    -- 1.228,50 USD, nur die House BOL Number unterscheidet sich. Ohne
    -- house_bol_number im UNIQUE-Schluessel wuerden 4 der 5 Zeilen beim
    -- Import ueberschrieben (Datenverlust); mit house_bol_number im
    -- Schluessel bleiben alle 5 erhalten - get_finance_overview()
    -- dedupliziert beim Summieren stattdessen explizit auf Positionsebene,
    -- damit derselbe Zollbetrag nicht mehrfach gezaehlt wird.
    UNIQUE(entry_summary_number, entry_summary_line_number, tariff_ordinal_number, house_bol_number)
);

-- G-44 (2026-10-14): Import-Historie fuer den CBP-Report-Excel-Import,
-- analog zu "processed_files" beim PDF-Import - macht in der Web-
-- Oberflaeche sichtbar, wann zuletzt welche Report-Datei eingelesen wurde.
CREATE TABLE IF NOT EXISTS cbp_report_imports (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    file_name       TEXT NOT NULL,
    file_size       INTEGER,
    imported_at     TEXT NOT NULL,
    status          TEXT NOT NULL,
    detail          TEXT,
    rows_total      INTEGER DEFAULT 0,
    rows_new        INTEGER DEFAULT 0,
    rows_updated    INTEGER DEFAULT 0,
    entries_total   INTEGER DEFAULT 0,
    uploaded_by     TEXT DEFAULT ''
);

-- G-210 (2026-11-20, Nutzer-Wunsch "Excel-Datei in Details-CBP inkl.
-- Status importieren - beantragte CBP-Vorgaenge, die vom CBP-Portal
-- erstattet werden"): separater Import fuer den "ES-003 Entry Summary
-- Line Tariff Details with Liquidation"-Export aus dem CBP-Portal. Diese
-- Datei enthaelt NUR eine Teilmenge der cbp_report_lines-Spalten (Entry-
-- Nr./Line-Nr./Ordinal-Nr. als Schluessel) plus zwei NEUE Felder
-- (Liquidation Status/Date, siehe _migrate_cbp_report_lines_table()) - ein
-- Import darf daher NICHT wie beim Haupt-CBP-Report per INSERT OR REPLACE
-- laufen (wuerde claim_status/manufacturer_name/etc. der betroffenen
-- Zeilen auf NULL zuruecksetzen), sondern aktualisiert gezielt nur die
-- beiden Liquidation-Spalten bestehender Zeilen (siehe
-- import_cbp_liquidation_from_excel()). Eigene Audit-Tabelle analog zu
-- cbp_report_imports/tariff_db_imports.
CREATE TABLE IF NOT EXISTS cbp_liquidation_imports (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    file_name       TEXT NOT NULL,
    file_size       INTEGER,
    imported_at     TEXT NOT NULL,
    status          TEXT NOT NULL,
    detail          TEXT,
    rows_total      INTEGER DEFAULT 0,
    rows_matched    INTEGER DEFAULT 0,
    rows_not_found  INTEGER DEFAULT 0,
    uploaded_by     TEXT DEFAULT ''
);

-- G-85 (2026-10-27, Nutzer-Wunsch): Sales-Data - Rechnungen (SD-Fakturen),
-- die an Kunden erstellt wurden, automatisiert per SAP-RFC (VBRK/VBRP,
-- derselbe Bridge-Endpunkt /sales/copa-import wie das bestehende
-- Sales-Report-Modul) in die US-Tariff-Datenbank importiert. Reiter
-- "Sales-Data" im Cockpit (siehe main.py /us-tariff/sales-data/*).
-- UNIQUE(vbeln, posnr): ein erneuter Import desselben Zeitraums
-- ueberschreibt bestehende Positionen (INSERT OR REPLACE), statt
-- Duplikate anzulegen - Re-Import ist damit gefahrlos moeglich.
CREATE TABLE IF NOT EXISTS sales_data (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    vbeln           TEXT NOT NULL,
    posnr           TEXT NOT NULL,
    bukrs           TEXT,
    kunnr           TEXT,
    kunde_name      TEXT,
    land1           TEXT,
    ort01           TEXT,
    matnr           TEXT,
    material_text   TEXT,
    fakturadatum    TEXT,
    menge           REAL,
    einheit         TEXT,
    betrag          REAL,
    waehrung        TEXT,
    fakturaart      TEXT,
    lieferschein    TEXT,
    referenzbeleg   TEXT,
    imported_at     TEXT NOT NULL,
    UNIQUE(vbeln, posnr)
);

-- G-86 (2026-10-27, Nutzer-Wunsch): Purchasing-Data - Gegenstueck zu
-- sales_data oben: Eingangsrechnungen von Lieferanten (MM-Rechnungspruefung,
-- RBKP/RSEG), automatisiert per SAP-RFC ueber /purchasing/mm-import in die
-- US-Tariff-Datenbank importiert. Reiter "Purchasing-Data" im Cockpit.
-- UNIQUE(belnr, gjahr, buzei): RBKP/RSEG-Belegnummern sind NICHT
-- jahresuebergreifend eindeutig (Nummernkreis wird jaehrlich neu vergeben),
-- anders als bei sales_data/VBELN - gjahr ist deshalb Teil des Schluessels.
CREATE TABLE IF NOT EXISTS purchasing_data (
    id                INTEGER PRIMARY KEY AUTOINCREMENT,
    belnr             TEXT NOT NULL,
    gjahr             TEXT NOT NULL,
    buzei             TEXT NOT NULL,
    bukrs             TEXT,
    lifnr             TEXT,
    lieferant_name    TEXT,
    land1             TEXT,
    ort01             TEXT,
    matnr             TEXT,
    material_text     TEXT,
    rechnungsdatum    TEXT,
    menge             REAL,
    einheit           TEXT,
    betrag            REAL,
    waehrung          TEXT,
    bestellung        TEXT,
    bestellposition   TEXT,
    referenzbeleg     TEXT,
    imported_at       TEXT NOT NULL,
    UNIQUE(belnr, gjahr, buzei)
);

-- G-89 (2026-10-27, Nutzer-Wunsch): Wareneingang - "wie die SAP-
-- Transaktion MB51" (Materialbelege aus MKPF+MSEG). Reiter "Wareneingang"
-- im Cockpit, automatisiert per Sybase-ASE-Direktzugriff (worker/
-- handlers.py::goods_receipt_report(), sap_db-Verbindung statt RFC) in
-- die US-Tariff-Datenbank importiert. UNIQUE(mblnr, mjahr, zeile):
-- Materialbeleg-Nummern (MBLNR) sind - wie bei RBKP/VBRK auch ueblich -
-- NICHT jahresuebergreifend eindeutig, daher gjahr Teil des Schluessels.
CREATE TABLE IF NOT EXISTS goods_receipts (
    id                INTEGER PRIMARY KEY AUTOINCREMENT,
    mblnr             TEXT NOT NULL,
    mjahr             TEXT NOT NULL,
    zeile             TEXT NOT NULL,
    budat             TEXT,
    bldat             TEXT,
    bewegungsart      TEXT,
    matnr             TEXT,
    material_text     TEXT,
    werks             TEXT,
    lgort             TEXT,
    charge            TEXT,
    menge             REAL,
    einheit           TEXT,
    betrag            REAL,
    waehrung          TEXT,
    bestellung        TEXT,
    bestellposition   TEXT,
    lifnr             TEXT,
    lieferant_name    TEXT,
    land1             TEXT,
    ort01             TEXT,
    kunnr             TEXT,
    kunde_name        TEXT,
    referenzbeleg     TEXT,
    belegkopftext     TEXT,
    positionstext     TEXT,
    imported_at       TEXT NOT NULL,
    UNIQUE(mblnr, mjahr, zeile)
);

-- G-91 (2026-10-29, Nutzer-Wunsch): "Details-Zusammenfassung wie in
-- Excel-Datei (DB_Tariff.xlsx) mit saemtlichen Feldern je Entry-Nr./
-- Material-Nr." - 1:1-Abbildung der vom Nutzer gepflegten Excel-Datei
-- (Blatt "Data", 78 Spalten), einmalig importiert. Enthaelt u.a. die
-- bislang in YCONN NICHT vorhandene Verknuepfung CBP-Entry <-> SAP-
-- Materialnummer (matno_sap) sowie manuell gepflegte Claim-/Payment-
-- Felder, die es in keiner anderen YCONN-Tabelle gibt. duty_code_01..39
-- entsprechen den 39 einzelnen HTS-/Zollnachlass-Spalten der Excel
-- (Reihenfolge siehe TARIFF_DUTY_CODE_LABELS im Code) - je Zeile ist
-- i.d.R. nur EINE davon gefuellt (die auf diese Tarif-Position zutreffende
-- Praeferenz-/Zusatzzoll-Nummer). year_month_sortable (YYYYMM, aus
-- "Year/month" abgeleitet) dient als Filterspalte, da "Entry Date" in der
-- Quelldatei nur bei ca. 5% der Zeilen gefuellt ist.
CREATE TABLE IF NOT EXISTS tariff_db_import (
    id                              INTEGER PRIMARY KEY AUTOINCREMENT,
    imported_at                     TEXT NOT NULL,
    source_file                     TEXT,
    source_row                      INTEGER,

    year_month                      TEXT,
    year_month_sortable             TEXT,
    dachser_duty_doc_no             TEXT,
    entry_no                        TEXT,
    line_item                       INTEGER,
    entry_date                      TEXT,
    tax_volume_total_doc            REAL,
    tax_volume_total_doc_ccy        TEXT,
    invoice_value                   REAL,
    invoice_value_ccy               TEXT,
    mpf_rate                        REAL,
    harbour_fee_rate                REAL,

    duty_code_01 REAL, duty_code_02 REAL, duty_code_03 REAL, duty_code_04 REAL,
    duty_code_05 REAL, duty_code_06 REAL, duty_code_07 REAL, duty_code_08 REAL,
    duty_code_09 REAL, duty_code_10 REAL, duty_code_11 REAL, duty_code_12 REAL,
    duty_code_13 REAL, duty_code_14 REAL, duty_code_15 REAL, duty_code_16 REAL,
    duty_code_17 REAL, duty_code_18 REAL, duty_code_19 REAL, duty_code_20 REAL,
    duty_code_21 REAL, duty_code_22 REAL, duty_code_23 REAL, duty_code_24 REAL,
    duty_code_25 REAL, duty_code_26 REAL, duty_code_27 REAL, duty_code_28 REAL,
    duty_code_29 REAL, duty_code_30 REAL, duty_code_31 REAL, duty_code_32 REAL,
    duty_code_33 REAL, duty_code_34 REAL, duty_code_35 REAL, duty_code_36 REAL,
    duty_code_37 REAL, duty_code_38 REAL, duty_code_39 REAL,

    ascertained_other                REAL,
    summe_tax                        REAL,
    dachser_dokument                 TEXT,
    entry_document                   TEXT,
    vendor                           TEXT,
    vendor_name                      TEXT,
    vendor_origin_o                  TEXT,
    vendor_origin_e                  TEXT,
    invoiceno_delivery_note_origin   TEXT,
    po_orderno                       TEXT,
    matno_sap                        TEXT,
    material_catsap                  TEXT,
    quantity                         REAL,
    rate                             REAL,
    invoicedoc_value                 REAL,
    doc_currency                     TEXT,
    local_value_sap                  REAL,
    local_currency                   TEXT,
    sap_customer_no                  TEXT,
    sap_customer_name                TEXT,
    customer_partno                  TEXT,
    claim_status                     TEXT,
    claim_value_1                    REAL,
    claim_value_2                    REAL,
    comment                          TEXT,
    payment_date                     TEXT,
    payment_amount                   REAL,
    payment_currency                 TEXT,

    UNIQUE(entry_no, line_item, dachser_duty_doc_no, source_file)
);

-- G-178 (2026-11-16, Nutzer-Wunsch "monatlich eine aktualisierte DB_Tariff.xlsx
-- selbst hochladen koennen"): der urspruengliche G-91/G-94-Import war als
-- EINMALIGE Migration gebaut (kein Upload-Endpunkt, keine Import-Historie).
-- Diese Tabelle macht - analog zu cbp_report_imports - in der Web-Oberflaeche
-- sichtbar, wann zuletzt welche DB_Tariff.xlsx-Datei eingelesen wurde und
-- welche Monate (year_month_sortable) dabei ersetzt wurden (siehe
-- import_tariff_db_from_excel(): ein erneuter Import ersetzt ALLE
-- bestehenden tariff_db_import-Zeilen der in der Datei enthaltenen Monate,
-- unabhaengig vom Dateinamen - DB_Tariff.xlsx-Exporte sind typischerweise
-- kumulativ mit wechselndem, datumsgestempeltem Dateinamen, siehe dasselbe
-- Muster bei cbp_report_imports).
CREATE TABLE IF NOT EXISTS tariff_db_imports (
    id               INTEGER PRIMARY KEY AUTOINCREMENT,
    file_name        TEXT NOT NULL,
    file_size        INTEGER,
    imported_at      TEXT NOT NULL,
    status           TEXT NOT NULL,
    detail           TEXT,
    rows_total       INTEGER DEFAULT 0,
    rows_imported    INTEGER DEFAULT 0,
    rows_skipped     INTEGER DEFAULT 0,
    months_replaced  TEXT DEFAULT '',
    uploaded_by      TEXT DEFAULT ''
);

-- G-164 (2026-11-09, Nutzer-Wunsch "PDF-Import + CBP als Ergaenzen, nur
-- Luecke schliessen"): der Verrechnungs-Report (get_monatsabgleich_report)
-- kennt bisher nur die 39 festen Tarif-Codes aus TARIFF_DUTY_CODE_LABELS
-- (gebunden an die duty_code_01..39-Spalten der DB_Tariff.xlsx-Quelle).
-- Fuer Monate, die in tariff_db_import fehlen (aktuell ab 2026/10), werden
-- die Betraege stattdessen aus den eigenen CBP-PDF-Importen (entries/
-- entry_lines) und ergaenzend aus dem offiziellen CBP-Report
-- (cbp_report_lines) gespeist (siehe _scan_pdf_cbp_zellen() unten) - dort
-- tauchen etliche HTS-Codes auf, die NICHT in den festen 39 vorkommen
-- (neuere IEEPA-/Section-232/301-Tarife). Damit kein bezahlter Betrag
-- beim Mapping stillschweigend verloren geht (G-160: der Nutzer vertraut
-- den Summen nicht, wenn sie nicht stimmen), bekommt jeder neu
-- auftauchende HTS-Code hier PERMANENT eine eigene laufende Nummer
-- (duty_code_idx = 39 + id), analog zu tariff_kunden_gruppe. Die Zuordnung
-- muss dauerhaft stabil sein, weil duty_code_idx auch Primaerschluessel-
-- Bestandteil in tariff_cbp_kunde_config/tariff_monatsabgleich ist - waere
-- sie bei jedem Report-Aufruf neu berechnet, wuerden gespeicherte
-- Zuordnungen/Status nach einem spaeteren PDF-Import ploetzlich am
-- falschen Tarif-Code haengen.
CREATE TABLE IF NOT EXISTS tariff_duty_code_extra (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    hts_digits  TEXT NOT NULL UNIQUE,
    label       TEXT NOT NULL,
    created_at  TEXT
);

-- G-193 (2026-11-18, Nutzer-Wunsch: "Sales-Daten bei Start des App immer
-- aktualisieren" - automatischer Sales-Data-Import bei jedem App-Start):
-- protokolliert jeden Lauf dauerhaft, EIN Eintrag je Buchungskreis je Lauf.
-- Grund: der Orchestrator-Prozess laeuft als Konsolenfenster/Service ohne
-- Log-Datei (nur stdout/stderr, siehe logging.basicConfig in main.py ohne
-- FileHandler) - ohne diese Tabelle gaebe es KEINE Moeglichkeit, im
-- Nachhinein zu pruefen, ob/wann/mit welchem Ergebnis der automatische
-- Import gelaufen ist (Nutzer-Meldung 2026-11-18: "leider hat der Import
-- von Sales-Data aus SAP nicht [funktioniert]").
CREATE TABLE IF NOT EXISTS sales_data_auto_import_log (
    id          INTEGER PRIMARY KEY AUTOINCREMENT,
    run_started_at TEXT NOT NULL,
    bukrs       TEXT NOT NULL,
    status      TEXT NOT NULL,   -- 'ok' | 'error'
    fetched     INTEGER,
    imported    INTEGER,
    message     TEXT,
    finished_at TEXT
);
"""

# Eigene SQLite-Datenbank fuer dieses Modul, getrennt von orchestrator.db -
# analog zum Design der Originalapp (eigene DB je Modul/Zweck).
DEFAULT_DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "us_tariff.db")

# G-55 (2026-10-16): Pfad der alten Desktop-App-Datenbank (cbp7501.db), aus
# der migrate_legacy_stammdaten() die Stammdaten (Kundenstamm/HTSUS-Konfig/
# Kunden-Einstellungen/Tariff-Datenbank) uebernimmt. Nutzer-Meldung: Die
# Stammdaten-Seite im Cockpit zeigte den (statischen, im HTML fest
# eingetragenen) Hinweis "Nachschlage-Daten ... 1x uebernommen" - diese
# Migration wurde aber nie tatsaechlich ausgefuehrt, da migrate_legacy_
# stammdaten() im gesamten Code nirgends aufgerufen wurde (kein Endpunkt,
# kein Button, kein Start-Hook). Der Pfad wird hier zentral definiert, damit
# der neue Endpunkt (siehe main.py, POST /us-tariff/stammdaten/migrate-
# legacy) ihn nicht erneut hart codieren muss.
LEGACY_STAMMDATEN_DB_PATH = r"C:\DEV\Tariff-Database\cbp7501.db"



# G-27 (2026-10-12): Spalten, die nach dem urspruenglichen CREATE TABLE
# hinzugekommen sind - fuer eine bereits bestehende, laufende us_tariff.db
# (auf dem Geraet) greift "CREATE TABLE IF NOT EXISTS" aus SCHEMA nicht mehr,
# da die Tabelle schon existiert. ALTER TABLE ADD COLUMN ergaenzt sie beim
# naechsten Start idempotent (Fehler bei bereits vorhandener Spalte wird
# abgefangen - kann bei einer frisch angelegten DB vorkommen, wenn SCHEMA sie
# bereits per CREATE TABLE angelegt hat).
_ENTRIES_MIGRATION_COLUMNS = [
    ("spediteur_name", "TEXT"),
    ("spediteur_invoice_no", "TEXT"),
    ("spediteur_invoice_date", "TEXT"),
    ("duty_lines_sum", "REAL"),
    ("duty_check_status", "TEXT"),
    ("duty_check_diff", "REAL"),
    # G-29 (2026-10-13): CBP-Nachzahlungs-/Zinsrechnung ("CBP Bill Form") -
    # eigener Beleg-Typ, siehe parse_bill_header()/BILL_FIELDS.
    ("document_type", "TEXT"),
    ("bill_no", "TEXT"),
    ("debtor_no", "TEXT"),
    ("bill_date", "TEXT"),
    ("bill_reference_name", "TEXT"),
    ("bill_charge_duty", "TEXT"),
    ("bill_charge_hmf", "TEXT"),
    ("bill_charge_mpf", "TEXT"),
    ("bill_charge_tax", "TEXT"),
    ("bill_charge_interest", "TEXT"),
    ("bill_charge_other", "TEXT"),
    ("bill_amount_due", "TEXT"),
    ("bill_due_date", "TEXT"),
    ("bill_interest_rate", "TEXT"),
    # G-30 (2026-10-13): fehlende letzte Continuation Sheet in der Quell-PDF
    # erkannt (siehe detect_incomplete_cbp_document()) - duty_check_status
    # wird dann "incomplete_pdf" statt "mismatch".
    ("pdf_pages_found", "INTEGER"),
    ("pdf_pages_expected", "INTEGER"),
]


def _migrate_entries_table(conn):
    for col_name, col_type in _ENTRIES_MIGRATION_COLUMNS:
        try:
            conn.execute(f"ALTER TABLE entries ADD COLUMN {col_name} {col_type}")
        except sqlite3.OperationalError:
            pass  # Spalte existiert bereits
    conn.commit()


# G-89 Nachtrag (2026-10-27, Nutzer-Wunsch): "und beim Verkauf an dem
# Kunden 601 und 602" - kunde_name kam erst nach dem urspruenglichen
# CREATE TABLE goods_receipts hinzu; fuer eine auf dem Geraet schon
# angelegte us_tariff.db greift "CREATE TABLE IF NOT EXISTS" aus SCHEMA
# nicht mehr. ALTER TABLE ADD COLUMN ergaenzt sie idempotent (analog zu
# _migrate_entries_table oben).
_GOODS_RECEIPTS_MIGRATION_COLUMNS = [
    ("kunde_name", "TEXT"),
]


def _migrate_goods_receipts_table(conn):
    for col_name, col_type in _GOODS_RECEIPTS_MIGRATION_COLUMNS:
        try:
            conn.execute(f"ALTER TABLE goods_receipts ADD COLUMN {col_name} {col_type}")
        except sqlite3.OperationalError:
            pass  # Spalte existiert bereits
    conn.commit()


# G-150 (2026-11-06, Nutzer-Korrektur): die G-149-Tabelle tariff_cbp_kunde_
# config hatte duty_code_idx als alleinigen PRIMARY KEY (eine Zuordnung
# GLOBAL pro Tarif). Das war falsch - siehe Schema-Kommentar oben. Falls auf
# dem Geraet schon eine us_tariff.db mit der ALTEN Tabellenform existiert
# (z.B. durch einen zwischenzeitlichen Neustart zwischen G-149- und
# G-150-Deploy), greift "CREATE TABLE IF NOT EXISTS" aus SCHEMA nicht mehr -
# diese Funktion erkennt die alte Form und migriert verlustfrei auf die neue
# (duty_code_idx, kunden_nr)-Form (analog zu _migrate_goods_receipts_table).
# G-200 (2026-11-19, Nutzer-Wunsch "neue Spalte fuer erstattungsfaehige HTS
# Code...mit der Funktion, ob die Erstattung von CBP oder Kunden [ist] und
# ermoegliche direkt entsprechenden Kunde [auszuwaehlen]"): htsus_claim_
# config ist die statische HTS-Stammdaten-Tabelle (ein Eintrag je HTS-Code,
# Reiter "Stammdaten > HTSUS-Konfiguration"). Bewusst EIGENSTAENDIG von der
# bereits bestehenden "Erstattung Kunden/CBP"-Konfiguration (tariff_cbp_
# kunde_config/Verrechnung-Seite, siehe G-149/G-150 oben) gehalten, die auf
# einer anderen Granularitaet arbeitet (pro Monat+Kunde+internem duty_code_
# idx, nicht eindeutig aus dem HTS-Code allein ableitbar - manche duty_code_
# idx-Praefixe sind mehrfach vergeben und nur ueber den Prozentsatz im Label
# unterscheidbar, siehe _build_fixed_hts_idx_map()). Diese neue Zuordnung
# ist ein einfacher statischer Standard direkt je HTS-Code: 'cbp' (Default,
# wie bisher implizit) oder 'kunde' mit genau einem hinterlegten Kunden.
# ALTER TABLE ADD COLUMN ergaenzt sie idempotent (analog zu
# _migrate_goods_receipts_table oben).
_HTSUS_CLAIM_CONFIG_MIGRATION_COLUMNS = [
    ("erstattung_partei", "TEXT NOT NULL DEFAULT 'cbp'"),
    ("erstattung_kunden_nr", "TEXT"),
    ("erstattung_kundenname", "TEXT"),
]


def _migrate_htsus_claim_config_table(conn):
    for col_name, col_type in _HTSUS_CLAIM_CONFIG_MIGRATION_COLUMNS:
        try:
            conn.execute(f"ALTER TABLE htsus_claim_config ADD COLUMN {col_name} {col_type}")
        except sqlite3.OperationalError:
            pass  # Spalte existiert bereits
    conn.commit()


def _migrate_tariff_cbp_kunde_config_schema(conn):
    cols = conn.execute("PRAGMA table_info(tariff_cbp_kunde_config)").fetchall()
    if not cols:
        return  # Tabelle existiert noch nicht - SCHEMA legt sie direkt in der neuen Form an.
    pk_cols = [c[1] for c in cols if c[5]]  # c[5] = Position in PRIMARY KEY (0 = kein PK)
    if pk_cols != ["duty_code_idx"]:
        return  # Schon die neue Form (oder etwas anderes) - nichts zu tun.

    conn.execute("ALTER TABLE tariff_cbp_kunde_config RENAME TO tariff_cbp_kunde_config_old_g149")
    conn.execute("""
        CREATE TABLE tariff_cbp_kunde_config (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            duty_code_idx INTEGER NOT NULL,
            kunden_nr     TEXT NOT NULL,
            kundenname    TEXT,
            owner_type    TEXT NOT NULL DEFAULT 'kunde' CHECK(owner_type IN ('kunde','beide')),
            comment       TEXT,
            updated_at    TEXT,
            UNIQUE(duty_code_idx, kunden_nr)
        )
    """)
    # Nur Zeilen mit einer echten Kunden-Zuordnung sind migrationswuerdig -
    # alte 'cbp'-Zeilen hatten sowieso keinen Kunden und entsprechen genau
    # dem neuen impliziten Standard (keine Zeile = CBP), gehen also ohne
    # Informationsverlust nicht mit ueber.
    conn.execute("""
        INSERT INTO tariff_cbp_kunde_config
            (duty_code_idx, kunden_nr, kundenname, owner_type, comment, updated_at)
        SELECT duty_code_idx, kunden_nr, kundenname, owner_type, comment, updated_at
        FROM tariff_cbp_kunde_config_old_g149
        WHERE kunden_nr IS NOT NULL AND kunden_nr != '' AND owner_type IN ('kunde', 'beide')
    """)
    # Alte Tabelle bleibt als Archiv liegen (tariff_cbp_kunde_config_old_g149)
    # statt geloescht zu werden - reine Vorsichtsmassnahme, falls doch mal
    # etwas aus der alten Form nachtraeglich gebraucht wird.
    conn.commit()


# G-210 (2026-11-20): cbp_report_lines existiert auf dem laufenden Geraet
# schon lange vor den beiden neuen Liquidation-Spalten (G-44) - "CREATE
# TABLE IF NOT EXISTS" greift fuer eine bereits bestehende Tabelle nicht
# mehr. ALTER TABLE ADD COLUMN ergaenzt sie idempotent (analog zu
# _migrate_entries_table()).
_CBP_REPORT_LINES_MIGRATION_COLUMNS = [
    ("liquidation_status", "TEXT"),
    ("liquidation_date", "TEXT"),
]


def _migrate_cbp_report_lines_table(conn):
    for col_name, col_type in _CBP_REPORT_LINES_MIGRATION_COLUMNS:
        try:
            conn.execute(f"ALTER TABLE cbp_report_lines ADD COLUMN {col_name} {col_type}")
        except sqlite3.OperationalError:
            pass  # Spalte existiert bereits
    conn.commit()


def get_connection(db_path=None):
    conn = sqlite3.connect(db_path or DEFAULT_DB_PATH)
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.executescript(SCHEMA)
    _migrate_entries_table(conn)
    _migrate_goods_receipts_table(conn)
    _migrate_tariff_cbp_kunde_config_schema(conn)
    _migrate_htsus_claim_config_table(conn)
    _migrate_cbp_report_lines_table(conn)
    return conn


def record_processed_file(conn, file_name, file_size, status, detail,
                           entry_count=0, line_count=0, uploaded_by=""):
    """G-20 (2026-10-08): Traegt einen Verarbeitungs-Datensatz fuer die
    Web-Oberflaeche ein (Datei-Name, Status, Kurzbeschreibung, Anzahl
    gefundener Entries/Positionen). Wird von der orchestrator-Route
    /us-tariff/import-pdf nach jedem process_pdf()-Aufruf aufgerufen."""
    conn.execute(
        "INSERT INTO processed_files "
        "(file_name, file_size, processed_at, status, detail, entry_count, line_count, uploaded_by) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
        (file_name, file_size, datetime.utcnow().isoformat(), status, detail,
         entry_count, line_count, uploaded_by),
    )
    conn.commit()


def list_processed_files(conn, limit=50):
    cur = conn.execute(
        "SELECT id, file_name, file_size, processed_at, status, detail, "
        "entry_count, line_count, uploaded_by FROM processed_files "
        "ORDER BY id DESC LIMIT ?", (limit,))
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


def save_document(conn, source_file, source_page, header, line_items):
    cols = list(header.keys())
    placeholders = ", ".join(["?"] * (len(cols) + 3))
    col_names = ", ".join(["source_file", "source_page", "imported_at"] + cols)
    values = [source_file, source_page, datetime.utcnow().isoformat()] + [header[c] for c in cols]

    cur = conn.cursor()

    # G-116 (2026-11-02, Nutzer-Wunsch): "pruefen, dass der Import der PDF-
    # Dateien nur einmal beruecksichtigt wird und nicht doppelt importiert
    # werden kann" - die bisherige Duplikat-Erkennung griff NUR, wenn
    # Entry-Nr. UND Dateiname exakt identisch waren (UNIQUE(filer_code_
    # entry_no, source_file), siehe IntegrityError-Zweig unten). Wird
    # dieselbe CBP-Form-7501-Entry-Summary unter einem ANDEREN Dateinamen
    # erneut hochgeladen (z.B. erneuter Download aus einer E-Mail mit
    # automatischem "(1)"-Suffix, oder der Spediteur schickt dieselbe PDF
    # unter neuem Namen), erkannte das bisher NICHT als Re-Import, sondern
    # legte einen ECHTEN zweiten Datensatz an - mit doppelt gezaehlten
    # Betraegen in allen Auswertungen (KPI-Kopfzeile, Monats-Summary,
    # Material-Uebersicht). In der Live-DB wurde bereits ein Fall mit
    # gleicher Entry-Nr./unterschiedlichem Dateinamen gefunden (zum Glueck
    # ohne Betragsverdopplung, da es sich dabei um einen "bill"-Beleg ohne
    # eigene Summen handelte - siehe Pruefung unten).
    #
    # Fix: VOR dem INSERT zusaetzlich nach einer bereits vorhandenen
    # Entry-Summary (document_type ist NICHT 'bill') mit identischer
    # Entry-Nr. suchen - unabhaengig vom Dateinamen. CBP vergibt pro Entry
    # genau eine Nummer, zwei Entry-Summary-PDFs mit derselben Nummer
    # koennen also nur ein- und dasselbe Entry sein (z.B. ein erneuter
    # Download oder eine korrigierte Fassung) und werden wie ein normaler
    # Re-Import behandelt (Kopfdaten aktualisiert, Positionen neu gesetzt),
    # NICHT als zweiter Datensatz angelegt.
    #
    # "bill"-Belege (CBP-Nachzahlungs-/Zinsrechnungen) sind davon bewusst
    # AUSGENOMMEN: zu ein- und demselben Entry koennen legitim mehrere,
    # inhaltlich unterschiedliche Nachzahlungsrechnungen nacheinander
    # eintreffen (verschiedene bill_no/bill_date/Betrag) - diese duerfen
    # nicht ueber die Entry-Nr. zu einem einzigen Datensatz zusammengefuehrt
    # werden. Fuer Bills gilt daher weiterhin nur die alte, dateiname-
    # abhaengige Pruefung (IntegrityError-Zweig).
    is_bill = header.get("document_type") == "bill"
    entry_id = None
    duplicate_of_file = None
    if not is_bill and header.get("filer_code_entry_no"):
        cur.execute(
            "SELECT id, source_file FROM entries WHERE filer_code_entry_no = ? "
            "AND (document_type IS NULL OR document_type != 'bill')",
            (header.get("filer_code_entry_no"),),
        )
        row = cur.fetchone()
        if row is not None:
            entry_id = row[0]
            if row[1] != source_file:
                duplicate_of_file = row[1]

    if entry_id is None:
        try:
            cur.execute(
                f"INSERT INTO entries ({col_names}) VALUES ({placeholders})",
                values,
            )
            entry_id = cur.lastrowid
        except sqlite3.IntegrityError:
            # Schon vorhanden (exakt gleicher Dateiname, z.B. bei Bills, fuer
            # die der G-116-Vorab-Check oben bewusst nicht greift) -> Entry-ID
            # nachschlagen, alte Zeilen loeschen und neu setzen
            cur.execute(
                "SELECT id FROM entries WHERE filer_code_entry_no = ? AND source_file = ?",
                (header.get("filer_code_entry_no"), source_file),
            )
            row = cur.fetchone()
            entry_id = row[0] if row else None
            if entry_id is not None:
                # G-33 (2026-10-13): Nutzer-Meldung "nach Neustart + Re-Import
                # immer noch 'PDF unvollstaendig'" bei genau den zwei Entries,
                # deren G-31/G-32-Parsing-Fix laengst auf 'ok' korrigiert war -
                # Ursache gefunden: Der IntegrityError-Zweig hat bisher NUR die
                # entry_lines neu geschrieben, die Kopfdaten-Zeile in "entries"
                # (u.a. duty_check_status, duty_lines_sum, duty_check_diff,
                # pdf_pages_found/expected) aber unangetastet gelassen - der
                # fruehere INSERT schlug ja gerade wegen dieser Zeile fehl, ihr
                # Inhalt wurde aber nie durch den neu berechneten Header ersetzt.
                # Ergebnis: Ein per Bugfix korrigierter Status blieb nach einem
                # erneuten Import der GLEICHEN Datei fuer immer auf dem ALTEN
                # (ggf. laengst falschen) Stand stehen, egal wie oft man neu
                # importiert - nur ein Loeschen des DB-Eintrags half bisher.
                # Fix: Kopfdaten-Zeile bei jedem Re-Import per UPDATE auf den
                # aktuell berechneten Header-Stand bringen (wie es ein frischer
                # INSERT sowieso getan haette).
                set_clause = ", ".join(f"{c} = ?" for c in cols)
                cur.execute(
                    f"UPDATE entries SET {set_clause}, source_page = ?, imported_at = ? "
                    f"WHERE id = ?",
                    [header[c] for c in cols]
                    + [source_page, datetime.utcnow().isoformat(), entry_id],
                )
                # Alte entry_lines loeschen, damit Re-Import immer aktuellen Stand liefert
                cur.execute("DELETE FROM entry_lines WHERE entry_id = ?", (entry_id,))
    else:
        # G-116: bereits vorhandener Entry (ggf. unter anderem Dateinamen,
        # siehe duplicate_of_file) - Kopfdaten + source_file/source_page auf
        # den aktuellen Upload aktualisieren, alte Positionen neu setzen.
        # Gleiche Update-Logik wie im G-33-Zweig oben, zusaetzlich inkl.
        # source_file (koennte sich ja geaendert haben).
        set_clause = ", ".join(f"{c} = ?" for c in cols)
        cur.execute(
            f"UPDATE entries SET {set_clause}, source_file = ?, source_page = ?, "
            f"imported_at = ? WHERE id = ?",
            [header[c] for c in cols]
            + [source_file, source_page, datetime.utcnow().isoformat(), entry_id],
        )
        cur.execute("DELETE FROM entry_lines WHERE entry_id = ?", (entry_id,))

    if entry_id is None:
        return None, 0, None

    inserted = 0
    for item in line_items:
        item_cols = list(item.keys())
        item_vals = [item[c] for c in item_cols]
        try:
            cur.execute(
                f"INSERT INTO entry_lines (entry_id, {', '.join(item_cols)}) "
                f"VALUES (?, {', '.join(['?'] * len(item_cols))})",
                [entry_id] + item_vals,
            )
            inserted += 1
        except sqlite3.IntegrityError:
            pass

    conn.commit()
    return entry_id, inserted, duplicate_of_file


# --------------------------------------------------------------------------
# 5. Verarbeitung einer PDF-Datei
# --------------------------------------------------------------------------

def _save_extra_lines(conn, entry_id, line_items):
    """Fuegt zusaetzliche Warenpositionen zu einem bereits gespeicherten Entry
    hinzu - wird verwendet, wenn eine faelschlich als 'Hauptseite' erkannte
    Continuation Sheet nachtraeglich dem korrekten Entry zugeordnet wird."""
    cur = conn.cursor()
    inserted = 0
    for item in line_items:
        item_cols = list(item.keys())
        item_vals = [item[c] for c in item_cols]
        try:
            cur.execute(
                f"INSERT INTO entry_lines (entry_id, {', '.join(item_cols)}) "
                f"VALUES (?, {', '.join(['?'] * len(item_cols))})",
                [entry_id] + item_vals,
            )
            inserted += 1
        except sqlite3.IntegrityError:
            pass
    conn.commit()
    return inserted


def _recompute_duty_check(conn, entry_id):
    """G-27 (2026-10-12): Berechnet die Plausibilitaetspruefung (Summe
    Positions-Zollbetraege vs. 44.Total) fuer einen BEREITS gespeicherten
    Entry anhand ALLER aktuell in entry_lines gespeicherten Positionen neu
    und schreibt das Ergebnis in die entries-Zeile zurueck. Wird gebraucht,
    wenn nachtraeglich weitere Positionen hinzukommen (siehe
    _save_extra_lines-Aufrufer in process_pdf)."""
    cur = conn.execute(
        "SELECT grand_total, mpf_total, other_total, duty_check_status "
        "FROM entries WHERE id = ?",
        (entry_id,))
    row = cur.fetchone()
    if not row:
        return
    header = {"grand_total": row[0], "mpf_total": row[1], "other_total": row[2]}
    prior_status = row[3]
    cur2 = conn.execute(
        "SELECT duty_amount, htsus_no FROM entry_lines WHERE entry_id = ?",
        (entry_id,))
    line_items = [{"duty_amount": r[0], "htsus_no": r[1]} for r in cur2.fetchall()]
    check = check_duty_plausibility(header, line_items)
    # G-30 (2026-10-13): Ein bereits erkanntes "incomplete_pdf" (fehlende
    # letzte Continuation Sheet in der Quell-PDF, siehe
    # detect_incomplete_cbp_document()) darf hier nicht stillschweigend auf
    # "mismatch" zurueckfallen - dieser Recompute kennt den urspruenglichen
    # PDF-Text nicht mehr (nur die bereits gespeicherten Positionen) und
    # wuerde sonst faelschlich wieder wie ein Parsing-Fehler aussehen. Nur
    # ein neues "ok" (z.B. weil zwischenzeitlich doch noch fehlende
    # Positionen nachgetragen wurden) darf den Status verbessern.
    if prior_status == "incomplete_pdf" and check["duty_check_status"] != "ok":
        check["duty_check_status"] = "incomplete_pdf"
    conn.execute(
        "UPDATE entries SET duty_lines_sum = ?, duty_check_status = ?, "
        "duty_check_diff = ? WHERE id = ?",
        (check["duty_lines_sum"], check["duty_check_status"],
         check["duty_check_diff"], entry_id),
    )
    conn.commit()


def _parse_best(layout_text, plain_text, source_block, verbose=False):
    """Fuehrt parse_line_items mit beiden Extraktionsmodi durch und gibt das
    Ergebnis mit mehr eindeutigen Positionsnummern zurueck.

    Hintergrund: pdfplumber's plain_text-Extraktion liest Zeilen in natuerlicher
    Lesereihenfolge und liefert fuer viele CBP Form 7501-Seiten HTSUS-Code + Rate +
    Betrag auf einer Zeile. Bei manchen Seiten trennt die Extraktion die Spalten
    aber auf, sodass Rate und Betrag auf anderen Zeilen landen und nicht mehr
    per Regex matched werden. layout_text (layout=True) erhaelt die horizontale
    Position der Zeichen und haelt zusammengehoerige Felder auf derselben Textzeile.
    Da nicht vorhergesagt werden kann, welcher Modus besser passt, werden beide
    versucht und das ergiebigere Ergebnis verwendet."""
    items_l = parse_line_items(layout_text or "", source_block=source_block)
    items_p = parse_line_items(plain_text or "", source_block=source_block)
    # Anzahl eindeutig erkannter Positionsnummern als Qualitaetsmass
    nos_l = {i.get("line_no") for i in items_l if i.get("line_no")}
    nos_p = {i.get("line_no") for i in items_p if i.get("line_no")}
    if len(nos_l) >= len(nos_p):
        chosen, mode = items_l, "layout"
    else:
        chosen, mode = items_p, "plain"
    if verbose:
        print(f"    layout_text -> {len(items_l)} Eintraege, {len(nos_l)} Pos-Nr. | "
              f"plain_text -> {len(items_p)} Eintraege, {len(nos_p)} Pos-Nr. "
              f"| verwendet: {mode}")
    return chosen


def _assign_orphan_fees(items):
    """Weist Gebuehren-Zeilen (htsus_no='HMF'/'MPF') ohne line_no der zuletzt
    bekannten line_no zu. Tritt auf wenn eine Position mit 'SEE NEXT PAGE(S)'
    endet und die Gebuehren am Anfang der Folgeseite stehen."""
    last_line_no = None
    for item in items:
        ln = item.get("line_no")
        if ln:
            last_line_no = ln
        elif not ln and item.get("htsus_no") in ("HMF", "MPF") and last_line_no:
            item["line_no"] = last_line_no


def _parse_amount_float(s):
    """Wandelt einen Betrags-String (bereits per _norm_amount normalisiert,
    also Punkt als Dezimaltrenner) in float um. None bei leerem/ungueltigem
    Wert (z.B. bei FREE-Positionen ohne Betrag)."""
    if not s:
        return None
    try:
        return float(str(s).replace(",", ""))
    except (ValueError, TypeError):
        return None


def check_duty_plausibility(header, line_items):
    """G-27 (2026-10-12): Nutzer-Wunsch - Plausibilitaetspruefung beim
    Import: die Summe ALLER gelb markierten Zoll-/Gebuehren-Betraege je
    Warenposition (ueber Hauptseite UND alle Continuation Sheets, inkl.
    MPF/HMF) muss der gedruckten Gesamtsumme in Block 44 ("44. Total" /
    "E. Ascertained Total") entsprechen - das ist die vom Nutzer
    beschriebene Kontrolle ("wenn man alle Werte der Positionen zusammen
    addiert, kommt man auf die gesamte Summe").

    G-28 (2026-10-12) WICHTIGER FIX nach Analyse echter Abweichungen: die
    Merchandise Processing Fee (MPF) unterliegt gesetzlich einer Mindest-
    UND Hoechstgrenze PRO ENTRY (19 CFR 24.23), nicht pro Warenposition.
    Die auf dem Formular je Position gedruckten "X.XXXX% -> Betrag"-Zeilen
    sind nur die UNGEDECKELTE rechnerische Aufteilung - ihre Summe weicht
    bei groesseren Sendungen (viele/hochwertige Positionen) systematisch
    vom tatsaechlich gedeckelten/geflohrten Gesamtbetrag ab (bestaetigt an
    einem echten 18-Positionen-Entry: Positionssumme 1,318.88 USD vs.
    gedecktem Formular-Total 651.50 USD; bei einer kleinen Einzelposition
    lag der Formular-Mindestbetrag 33.58 USD ueber dem errechneten
    Positions-Anteil 24.40 USD). Harbor Maintenance Fee (HMF) hat KEINE
    solche Deckelung - deren Positionssumme stimmte in allen gepruefen
    Beispielen exakt mit dem Formular ueberein und wird daher weiterhin
    aus den Positionen summiert.
    Loesung: die MPF wird NICHT aus den Positionen summiert, sondern
    EINMALIG aus dem auf der Hauptseite gedruckten Summenfeld ("499 MPF
    ..." / OtherFeeSummary fuer Block 39/43, bereits als header['mpf_total']
    verfuegbar) uebernommen. Nur wenn dieses Summenfeld nicht gelesen
    werden konnte (OCR-Luecke), wird ersatzweise header['other_total']
    verwendet MINUS die (unproblematische, ungedeckelte) HMF-Positionssumme,
    da "Other" auf manchen Formularen MPF+HMF zusammen ausweist; ist keine
    HMF-Position vorhanden, entspricht other_total direkt der MPF. Nur wenn
    auch other_total fehlt, wird zuletzt auf die (ggf. ungenaue)
    MPF-Positionssumme zurueckgefallen.

    Toleranz: Rundungsabweichungen durch Centbetraege je Position sind
    normal (bestaetigt an echten Importdateien: 0.00-0.03 USD Differenz bei
    10+ Positionen) - daher 0.02 USD Toleranz je beitragender Zeile
    (mindestens 0.05 USD gesamt), statt eines starren Centbetrags.

    Rueckgabe (wird direkt in die entries-Tabelle gespeichert):
        duty_lines_sum:    Summe aller erkannten Positions-Betraege (float)
        duty_check_status: "ok" | "mismatch" | "no_total" (kein 44.Total
                            gefunden, z.B. bei unvollstaendig gelesener Seite)
        duty_check_diff:   duty_lines_sum - grand_total (None bei no_total)
    """
    expected = _parse_amount_float(header.get("grand_total"))
    contributing = []
    mpf_line_amounts = []
    hmf_line_amounts = []
    for item in line_items:
        htsus = item.get("htsus_no")
        v = _parse_amount_float(item.get("duty_amount"))
        if htsus == "MPF":
            if v is not None:
                mpf_line_amounts.append(v)
            continue  # nicht in 'contributing' - siehe Docstring (MPF-Deckelung)
        if htsus == "HMF":
            if v is not None:
                hmf_line_amounts.append(v)
        if v is not None:
            contributing.append(v)

    mpf_header = _parse_amount_float(header.get("mpf_total"))
    other_header = _parse_amount_float(header.get("other_total"))
    if mpf_header is not None and other_header is not None:
        # G-35 (2026-10-13): echter Fall U52-1657095-7 - "499 MPF 651.50"
        # wurde von der OCR als "151.50" gelesen (Ziffer 6->1 vertauscht;
        # das separat gedruckte "Other Fee Summary"-Feld "Total Other Fees"
        # (other_header) ist dagegen unabhaengig OCR'd und stimmt mit der
        # gedruckten Gesamtsumme (44. Total = 41.Duty + 43.Other + 42.Tax)
        # exakt ueberein, war also die verlaesslichere Quelle. Statt
        # mpf_header blind zu uebernehmen, wird es gegen den aus
        # other_header rekonstruierten Wert (other_header - HMF-Positions-
        # summe) geprueft; weichen beide um mehr als Rundungstoleranz ab,
        # wird der rekonstruierte (mit dem Formular-Gesamtbetrag
        # abgeglichene) Wert bevorzugt - das deckt sowohl einzelne OCR-
        # Ziffernfehler in mpf_total ab als auch echte, in keiner
        # Positionszeile einzeln ausgewiesene Zusatzgebuehren in "Other".
        hmf_sum = round(sum(hmf_line_amounts), 2)
        reconciled_mpf = round(other_header - hmf_sum, 2)
        if abs(reconciled_mpf - mpf_header) > 0.02 and reconciled_mpf > 0:
            contributing.append(reconciled_mpf)
        else:
            contributing.append(mpf_header)
    elif mpf_header is not None:
        contributing.append(mpf_header)
    elif other_header is not None:
        # G-28c (2026-10-13): other_header (Block 39/43 "Other"/"Total Other
        # Fees") wird IMMER bevorzugt, auch wenn ueberhaupt KEINE MPF-
        # Positionszeile erkannt wurde (manche Formulare drucken die MPF nur
        # im "Other Fee Summary"-Kopfbereich der Hauptseite, z.B. "311
        # INF.MPF 2.69", nie als eigene "Merchandise Processing Fee X%"-Zeile
        # je Position - bestaetigt an echtem Entry U52-1658350-5: 0 MPF-
        # Positionen erkannt, aber other_total=2.69 exakt richtig). Die
        # HMF-Positionssumme ist unproblematisch (keine Deckelung - siehe
        # Docstring) und wird abgezogen, falls das Formular "Other" als
        # MPF+HMF zusammen ausweist (bestaetigt an U52-1653543-0:
        # other_total=34.62, HMF-Position=1.91 -> wahre MPF=32.71). Ist keine
        # HMF-Position vorhanden, ist die Subtraktion 0 und other_total
        # entspricht direkt der MPF.
        hmf_sum = round(sum(hmf_line_amounts), 2)
        contributing.append(round(other_header - hmf_sum, 2))
    elif mpf_line_amounts:
        # Letzter Fallback: Positionssumme (durch die MPF-Deckelung
        # potenziell ungenau, aber besser als MPF komplett zu ignorieren).
        contributing.append(round(sum(mpf_line_amounts), 2))

    computed = round(sum(contributing), 2) if contributing else 0.0

    if expected is None:
        return {
            "duty_lines_sum": computed,
            "duty_check_status": "no_total",
            "duty_check_diff": None,
        }

    tolerance = round(max(0.05, 0.02 * max(1, len(contributing))), 2)
    diff = round(computed - expected, 2)
    status = "ok" if abs(diff) <= tolerance else "mismatch"
    return {
        "duty_lines_sum": computed,
        "duty_check_status": status,
        "duty_check_diff": diff,
    }


_PAGE_OF_RE = re.compile(r"PAGE\s*(\d+)\s*OF\s*(\d+)")


def detect_incomplete_cbp_document(main, continuations):
    """G-30/G-31 (2026-10-13): Urspruenglich fuer zwei echte Abweichungen
    (U52-1657857-0, U52-1657799-4) als "letzte Seite fehlt in der PDF"
    gebaut (CBP Form 7501 druckt auf jeder Seite unten "PAGE X OF Y"). Nach
    genauerer Pruefung (Nutzer-Screenshot der tatsaechlichen Seite "Y von
    Y") stellte sich heraus: die wahre Ursache war stattdessen ein
    HTSUS_RE-Parsing-Fehler (siehe G-31-Kommentar dort) - die jeweils
    letzte "Seite Y von Y" war in beiden Faellen schlicht die normale,
    inhaltslose "Privacy Act Statement"-Seite, die laut G-25 ABSICHTLICH
    nicht als CBP-Seite gezaehlt wird. Ein vollstaendiges Entry hat also
    IMMER found_pages == expected_pages - 1 (die Privacy-Act-Seite zaehlt
    im Formular mit, wird hier aber nicht mitgezaehlt) - das ist der
    NORMALFALL, kein Hinweis auf fehlende Positionen.

    Diese Funktion bleibt als Sicherheitsnetz fuer den selteneren Fall
    bestehen, dass WIRKLICH mehr als nur diese eine Schluss-Seite fehlt
    (z.B. eine PDF, die mitten in den Warenpositionen abbricht) - dafuer
    muessten mindestens 2 Seiten Differenz vorliegen.

    Rueckgabe: None wenn nichts Auffaelliges gefunden wurde (kein "PAGE X OF
    Y"-Hinweis vorhanden, oder nur die ueblicherweise fehlende
    Privacy-Act-Seite), sonst ein Dict {"found_pages": int,
    "expected_pages": int} zur weiteren Verwendung (Status
    "incomplete_pdf" statt "mismatch")."""
    last_text = (continuations[-1].get("plain_text") if continuations
                 else (main.get("plain_text") if main else None))
    if not last_text:
        return None
    m = _PAGE_OF_RE.search(_norm(last_text))
    if not m:
        return None
    found = (1 if main else 0) + len(continuations)
    expected = int(m.group(2))
    # Toleranz 1 Seite: die (absichtlich nicht gezaehlte) Privacy-Act-
    # Statement-Seite ist der Normalfall am Ende eines vollstaendigen Entrys.
    if expected > found + 1:
        return {"found_pages": found, "expected_pages": expected}
    return None


def process_pdf(path, conn, verbose=False):
    """Verarbeitet eine PDF-Datei und speichert alle gefundenen Entry Summaries
    und Warenpositionen in der Datenbank.

    verbose=True gibt ausfuehrliche Diagnoseausgaben aus (erkannte Seiten,
    Gruppierung, gefundene Positionen) - nuetzlich zur Fehlersuche, wenn Seiten
    oder Positionen fehlen."""
    summary = []
    basename = os.path.basename(path)
    last_real_entry_id = None
    last_real_entry_no = None

    def _find_entry_no_in_text(text):
        """Sucht Entry No. im Format 'U52-1651637-2' oder 'U5216516372'."""
        m = re.search(r"(?<![\w])([A-Z0-9]{3}-\d{4,8}-\d)(?![\w-])", text)
        if m:
            return m.group(1)
        m = re.search(r"(?<![A-Z0-9])([A-Z]\d{10})(?!\d)", text)
        if m:
            r = m.group(1)
            return f"{r[0:3]}-{r[3:10]}-{r[10]}"
        return None

    with pdfplumber.open(path) as pdf:
        if verbose:
            print(f"\n=== {basename}: {len(pdf.pages)} Seite(n) gesamt ===")
        cbp_pages = find_cbp_pages(pdf, verbose=verbose, pdf_path=path)

        # ── Fallback: Image-only PDF ──────────────────────────────────────
        # Wenn kein CBP gefunden: zweiter Durchlauf mit force_ocr_all=True.
        # Ursache: pdfplumber liefert bei manchen Scan-PDFs Bild-Metadaten
        # (z.B. "Form1", "Background") als vermeintlich gültigen Text zurück,
        # sodass der OCR-Trigger (leerer Text) nicht ausgelöst wird.
        # force_ocr_all prüft JEDE Seite per OCR und nimmt das bessere Ergebnis.
        if not cbp_pages and _OCR_AVAILABLE and path:
            if verbose:
                print("  [INFO] Erster Durchlauf: keine CBP-Seiten. "
                      "Starte Bild-Fallback (force_ocr_all=True) ...")
            cbp_pages = find_cbp_pages(
                pdf, verbose=verbose, pdf_path=path, force_ocr_all=True
            )
            if verbose:
                if cbp_pages:
                    print(f"  [INFO] Bild-Fallback erfolgreich: "
                          f"{len(cbp_pages)} Seite(n) erkannt.")
                else:
                    print("  [WARN] Bild-Fallback: keine CBP-Seiten erkannt. "
                          "Prüfe ob Tesseract/PyMuPDF installiert und PDF lesbar ist.")

        if not cbp_pages:
            if verbose:
                print("  [WARN] Keine CBP Form 7501-Seiten gefunden.")
            return summary
        if verbose:
            print(f"  -> {len(cbp_pages)} CBP-Seite(n) erkannt, "
                  f"{sum(1 for p in cbp_pages if not p['is_continuation'])} Hauptseite(n), "
                  f"{sum(1 for p in cbp_pages if p['is_continuation'])} Continuation Sheet(s)")

        # G-27 (2026-10-12): Spediteur-Rechnung (z.B. DACHSER) steht auf
        # einer eigenen, NICHT-CBP-Seite desselben PDFs (typischerweise vor
        # dem CBP-Paket) - daher einmal ueber ALLE Seiten des PDFs gesucht,
        # nicht nur ueber die CBP-Seiten. Wird allen Dokumenten dieses PDFs
        # zugeordnet (ein Upload = eine Sendung/ein Spediteur-Beleg).
        spediteur_info = extract_spediteur_info(pdf, pdf_path=path)
        if verbose:
            print(f"  -> Spediteur-Rechnung: {spediteur_info}")

        _invoice_entry_no = None
        for _pg in pdf.pages:
            _pt = _pg.extract_text() or ""
            _found = _find_entry_no_in_text(_pt)
            if _found:
                _invoice_entry_no = _found
                break

        docs = group_cbp_documents(cbp_pages, verbose=verbose)
        if verbose:
            print(f"  -> {len(docs)} Dokument-Gruppe(n) gebildet")

        for doc_idx, doc in enumerate(docs, start=1):
            main = doc["main"]

            # G-29 (2026-10-13): CBP-Nachzahlungs-/Zinsrechnung ("CBP Bill
            # Form") - komplett eigener, einfacher Beleg-Typ statt der
            # Entry-Summary-Logik (siehe parse_bill_header()). Hat nie
            # Continuation Sheets oder Warenpositionen, daher hier separat
            # und ohne Plausibilitaetspruefung (kein Block-44-Total).
            if main and main.get("is_bill"):
                bill_header = parse_bill_header(
                    main["layout_text"], main["plain_text"], basename)
                for f in HEADER_FIELDS.values():
                    bill_header.setdefault(f, None)
                for f in ("total_entered_value", "mpf_total", "duty_total",
                          "tax_total", "other_total", "grand_total",
                          "declarant_name_title_signature_date",
                          "broker_filer_information", "broker_importer_file_number",
                          "spediteur_name", "spediteur_invoice_no",
                          "spediteur_invoice_date"):
                    bill_header.setdefault(f, None)
                bill_header["duty_lines_sum"] = None
                bill_header["duty_check_status"] = "bill"
                bill_header["duty_check_diff"] = None
                bill_header.update(spediteur_info)

                entry_no = (bill_header.get("filer_code_entry_no")
                            or bill_header.get("bill_no")
                            or f"BILL_{basename}")
                bill_header["filer_code_entry_no"] = entry_no

                entry_id, n_lines, _dup_of = save_document(
                    conn, basename, main["index"] + 1, bill_header, [])
                if verbose:
                    print(f"  [Dok {doc_idx}] CBP-Rechnung (Bill) {entry_no}: "
                          f"Faellig {bill_header.get('bill_due_date')} - "
                          f"{bill_header.get('bill_amount_due')} USD "
                          f"(DB-ID {entry_id})")
                summary.append((f"{entry_no} (Bill)", entry_id, 0, n_lines))
                continue

            header = parse_header(main["layout_text"], main["plain_text"]) if main else {}
            if not header.get("filer_code_entry_no"):
                for _cont in doc.get("continuations", []):
                    _cont_text = (_cont.get("layout_text") or "") + "\n" + \
                                 (_cont.get("plain_text") or "")
                    _cm = re.search(
                        r"(?<![\w])([A-Z0-9]{3}[-~_]\d{4,8}[-~_]\d)(?![\w])",
                        _cont_text)
                    if _cm:
                        header["filer_code_entry_no"] = _normalize_entry_no(_cm.group(1))
                        if verbose:
                            print(f"    [Fallback] Entry-No. aus Continuation Sheet: "
                                  f"{header['filer_code_entry_no']}")
                        break
            for f in HEADER_FIELDS.values():
                header.setdefault(f, None)
            for f in ("total_entered_value", "mpf_total", "duty_total", "tax_total",
                      "other_total", "grand_total", "declarant_name_title_signature_date",
                      "broker_filer_information", "broker_importer_file_number",
                      "spediteur_name", "spediteur_invoice_no", "spediteur_invoice_date",
                      "duty_lines_sum", "duty_check_status", "duty_check_diff"):
                header.setdefault(f, None)
            # G-27: Spediteur-Rechnungsdaten (einmal pro PDF ermittelt) jedem
            # in diesem PDF gefundenen Dokument zuordnen.
            header.update(spediteur_info)

            line_items = []
            if main:
                if verbose:
                    print(f"  [Dok {doc_idx}] Hauptseite (Seite {main['index']+1}):")
                block_items = _parse_best(
                    main["layout_text"], main["plain_text"],
                    source_block="main", verbose=verbose)
                line_items += block_items
                if verbose:
                    print(f"    -> {len(block_items)} Position(en) erkannt")
            for n, cont in enumerate(doc["continuations"], start=1):
                if verbose:
                    print(f"  [Dok {doc_idx}] Continuation Sheet {n} "
                          f"(Seite {cont['index']+1}):")
                block_items = _parse_best(
                    cont["layout_text"], cont["plain_text"],
                    source_block=f"continuation_{n}", verbose=verbose)
                line_items += block_items
                if verbose:
                    print(f"    -> {len(block_items)} Position(en) erkannt")

            _assign_orphan_fees(line_items)

            # G-27 (2026-10-12): Plausibilitaetspruefung - Summe der
            # Positions-Zollbetraege (ueber Hauptseite + Folgeseiten) gegen
            # die gedruckte Gesamtsumme (44.Total). Nur sinnvoll wenn diese
            # Positionen wirklich zu diesem Entry gehoeren (nicht bei einer
            # faelschlich als Hauptseite erkannten Folgeseite - siehe unten).
            header.update(check_duty_plausibility(header, line_items))
            header.setdefault("pdf_pages_found", None)
            header.setdefault("pdf_pages_expected", None)

            # G-51 (2026-10-15): Nutzer-Meldung - Entry U52-1651945-9
            # (Truck_3163955006_Falsch-gebucht.pdf) zeigte "Abweichung -863,56",
            # obwohl das Formular bei visueller Pruefung einwandfrei lesbar und
            # rechnerisch in sich konsistent ist (37.Duty 14.356,39 + 39.Other
            # 180,84 + 38.Tax 0,00 = 40.Total 14.537,23, exakt wie gedruckt).
            # Ursache bestaetigt: Tesseract liest bei der Standard-Aufloesung
            # (300 DPI) vereinzelt einzelne Ziffern falsch (z.B. "180.84" als
            # "190.84") - an EXAKT DERSELBEN Datei (gleiche MD5-Pruefsumme)
            # ergaben drei verschiedene OCR-Durchlaeufe (Cloud-Sandbox,
            # device_bash-Linux-VM, Windows-Produktivumgebung) DREI
            # unterschiedliche Ergebnisse (einmal korrekt "ok", zweimal mit
            # unterschiedlichen Abweichungen) - ein reines Bildaufloesungs-/
            # OCR-Genauigkeitsproblem, kein Parsing-/Regex-Fehler.
            # Mitigation: bei "mismatch" UND tatsaechlich OCR-basierten Seiten
            # (used_ocr) wird einmalig ein hochaufgeloester Re-OCR-Durchlauf
            # (450 statt 300 DPI) versucht. Fuehrt das erneute Parsing dann zu
            # einem exakten Treffer ("ok"), wird NUR der finanzielle Teil
            # (Summenfelder + Positionen) durch das Re-OCR-Ergebnis ersetzt -
            # ein zweiter, bei hoeherer Aufloesung unabhaengig ermittelter
            # exakter Treffer ist ein starkes Korrektheitssignal, waehrend ein
            # einzelner "mismatch" durch einen einzelnen Ziffernfehler
            # verursacht sein kann. Bestaetigt NICHT erneut "ok", bleibt das
            # urspruengliche Ergebnis stehen (koennte ein echter Buchungsfehler
            # in der Quelldatei sein, kein OCR-Problem) - so wird nie eine
            # echte Abweichung stillschweigend uebertuencht.
            if (header.get("duty_check_status") == "mismatch" and _OCR_AVAILABLE
                    and path and ((main and main.get("used_ocr"))
                                  or any(c.get("used_ocr") for c in doc["continuations"]))):
                if verbose:
                    print(f"  [Dok {doc_idx}] Abweichung {header.get('duty_check_diff')} "
                          f"bei OCR-Seite(n) - versuche hochaufgeloesten "
                          f"Re-OCR-Durchlauf (450 DPI)...")
                _hq_main = None
                if main:
                    _hq_raw_m = _ocr_page(path, main["index"], dpi=450)
                    if _hq_raw_m.strip():
                        _hq_main = dict(main)
                        _hq_main["plain_text"] = _hq_raw_m
                        _hq_main["layout_text"] = _hq_raw_m
                _hq_conts = []
                for c in doc["continuations"]:
                    _hq_raw_c = _ocr_page(path, c["index"], dpi=450)
                    _hq_c = dict(c)
                    if _hq_raw_c.strip():
                        _hq_c["plain_text"] = _hq_raw_c
                        _hq_c["layout_text"] = _hq_raw_c
                    _hq_conts.append(_hq_c)

                _hq_header_src = _hq_main if _hq_main else main
                _hq_header = (parse_header(_hq_header_src["layout_text"],
                                            _hq_header_src["plain_text"])
                              if _hq_header_src else {})
                _hq_items = []
                if _hq_main:
                    _hq_items += _parse_best(_hq_main["layout_text"],
                                              _hq_main["plain_text"],
                                              source_block="main")
                for n, c in enumerate(_hq_conts, start=1):
                    _hq_items += _parse_best(c["layout_text"], c["plain_text"],
                                              source_block=f"continuation_{n}")
                _assign_orphan_fees(_hq_items)
                _hq_check = check_duty_plausibility(_hq_header, _hq_items)

                if _hq_check.get("duty_check_status") == "ok":
                    if verbose:
                        print(f"  [Dok {doc_idx}] Re-OCR (450 DPI) ergab 'ok' "
                              f"(vorher: Abweichung {header.get('duty_check_diff')}) "
                              f"- uebernehme korrigiertes Ergebnis.")
                    for _f in ("total_entered_value", "mpf_total", "duty_total",
                               "tax_total", "other_total", "grand_total"):
                        if _hq_header.get(_f) is not None:
                            header[_f] = _hq_header[_f]
                    header.update(_hq_check)
                    line_items = _hq_items
                elif verbose:
                    print(f"  [Dok {doc_idx}] Re-OCR (450 DPI) bestaetigt "
                          f"weiterhin eine Abweichung "
                          f"({_hq_check.get('duty_check_diff')}) - behalte "
                          f"urspruengliches Ergebnis.")

            # G-30 (2026-10-13): Nur bei "mismatch" relevant - prueft ob die
            # Ursache eine in der Quell-PDF fehlende, letzte Continuation
            # Sheet ist (siehe detect_incomplete_cbp_document()). Dann ist es
            # KEIN Parsing-Fehler, sondern eine unvollstaendige Quelldatei -
            # eigener Status statt "mismatch", damit das nicht wie ein
            # Software-Fehler aussieht.
            if header.get("duty_check_status") == "mismatch":
                _incomplete = detect_incomplete_cbp_document(main, doc["continuations"])
                if _incomplete:
                    header["duty_check_status"] = "incomplete_pdf"
                    header["pdf_pages_found"] = _incomplete["found_pages"]
                    header["pdf_pages_expected"] = _incomplete["expected_pages"]
                    if verbose:
                        print(f"  [Dok {doc_idx}] UNVOLLSTAENDIGE QUELL-PDF erkannt: "
                              f"nur {_incomplete['found_pages']} von "
                              f"{_incomplete['expected_pages']} Formular-Seiten "
                              f"in der Datei vorhanden (letzte Continuation Sheet "
                              f"fehlt) - Abweichung ist kein Parsing-Fehler.")

            entry_no = header.get("filer_code_entry_no")

            if not entry_no and last_real_entry_id is not None:
                if verbose:
                    print(f"  [Dok {doc_idx}] KEIN Filer Code / Entry No gefunden - "
                          f"wahrscheinlich Continuation Sheet als Hauptseite "
                          f"fehlidentifiziert. Weise {len(line_items)} Position(en) "
                          f"dem letzten Entry ({last_real_entry_no}) zu.")
                n_extra = _save_extra_lines(conn, last_real_entry_id, line_items)
                # G-27: die Positionen dieser (fehlidentifizierten) Folgeseite
                # kommen NACH der urspruenglichen Plausibilitaetspruefung des
                # Haupt-Entrys hinzu - Pruefung daher mit ALLEN inzwischen
                # gespeicherten Positionen des Entrys neu berechnen.
                _recompute_duty_check(conn, last_real_entry_id)
                summary.append((
                    f"(+Folgeseite -> {last_real_entry_no})",
                    last_real_entry_id,
                    len(line_items),
                    n_extra,
                ))
                continue

            entry_no = entry_no or _invoice_entry_no or f"UNKNOWN_{basename}"
            header["filer_code_entry_no"] = entry_no

            first_page_index = (main["index"] if main
                                else doc["continuations"][0]["index"])
            entry_id, n_lines, dup_of_file = save_document(
                conn, basename, first_page_index + 1, header, line_items)
            if entry_id and not entry_no.startswith("UNKNOWN_"):
                last_real_entry_id = entry_id
                last_real_entry_no = entry_no
            if verbose:
                print(f"  [Dok {doc_idx}] Entry {entry_no}: "
                      f"{len(line_items)} Position(en) erkannt, "
                      f"{n_lines} neu gespeichert (DB-ID {entry_id})")
            # G-116: wurde dieser Entry bereits unter einem ANDEREN Dateinamen
            # importiert (siehe save_document()), ist das fuer den Nutzer in
            # der Import-Historie/-Ergebnis-Tabelle sichtbar zu machen, statt
            # stillschweigend zu aktualisieren - sonst bleibt unklar, dass
            # hier kein neuer Datensatz entstanden ist.
            _entry_label = entry_no
            if dup_of_file:
                _entry_label = f"{entry_no} (Duplikat von '{dup_of_file}' - aktualisiert, nicht doppelt gezaehlt)"
            summary.append((_entry_label, entry_id, len(line_items), n_lines))
    return summary


# --------------------------------------------------------------------------
# 5b. Web-Backend-Integration (G-20, 2026-10-08)
# --------------------------------------------------------------------------
import tempfile


def fetch_entry_with_lines(conn, entry_id):
    """Laedt einen Entry inkl. aller Warenpositionen als verschachteltes Dict
    (fuer JSON-Antworten der neuen /us-tariff/...-Endpunkte)."""
    cur = conn.execute("SELECT * FROM entries WHERE id = ?", (entry_id,))
    row = cur.fetchone()
    if not row:
        return None
    cols = [d[0] for d in cur.description]
    entry = dict(zip(cols, row))
    cur2 = conn.execute(
        "SELECT * FROM entry_lines WHERE entry_id = ? ORDER BY line_no, id", (entry_id,))
    lcols = [d[0] for d in cur2.description]
    entry["lines"] = [dict(zip(lcols, r)) for r in cur2.fetchall()]
    return entry


def list_entries(conn, limit=100, offset=0, search="", month=""):
    """Listet Entries (neueste zuerst) fuer die Uebersichts-Tabelle, optional
    gefiltert nach Entry-Nr./Port/Spediteur (einfache LIKE-Suche).

    G-48 (2026-10-15): Nutzer-Meldung "Die Entry Anzahl von 200 hat sich
    nicht geaendert" nach mehreren erfolgreichen Reimports/Fixes - Ursache:
    das Frontend ruft diesen Endpunkt fest mit limit=200 auf und zeigt
    bisher schlicht die Laenge des zurueckgegebenen Arrays als "Entries
    (angezeigt)" an. Da die Datenbank inzwischen auf > 200 Eintraege
    gewachsen ist (neueste zuerst sortiert, LIMIT 200), zeigte die KPI-Kachel
    IMMER "200" an, egal wie viele Entries tatsaechlich importiert wurden -
    und schlimmer: alle Entries AUSSERHALB der juengsten 200 (nach ID) waren
    in der Uebersicht komplett unsichtbar, auch wenn sie laengst korrekt
    importiert waren. Fix: zusaetzlich die ECHTE Gesamtzahl (ohne LIMIT)
    mitliefern, damit das Frontend "<gezeigt> von <gesamt>" anzeigen kann
    statt der irrefuehrenden reinen Array-Laenge."""
    # G-103 (2026-11-02, Nutzer-Wunsch): Monats-Filter fuer die Entry-Summary-
    # Uebersicht, abgeleitet aus entry_date ("MM/DD/YY" auf dem Formular -
    # siehe _entry_month_bucket()). month="none" filtert auf Entries OHNE
    # (gueltiges) Entry-Datum, damit auch diese sichtbar bleiben statt in
    # der normalen Monats-Ansicht stillschweigend zu fehlen.
    where = []
    params = []
    if search:
        like = f"%{search}%"
        where.append("(filer_code_entry_no LIKE ? OR source_file LIKE ? OR port_code LIKE ?)")
        params.extend([like, like, like])
    if month == "none":
        where.append("(entry_date IS NULL OR TRIM(entry_date) = '' "
                      "OR entry_date NOT GLOB '[0-1][0-9]/[0-3][0-9]/[0-9][0-9]')")
    elif month and len(month) == 4 and month.isdigit():
        # G-103: reiner Jahres-Filter ("YYYY", z.B. aus der Jahres-Ansicht der
        # Verzollungsbetrag-Uebersicht) - nur YY (letzte 2 Ziffern) vergleichen,
        # Jahrhundert-Annahme 2000+YY wie in _entry_month_bucket().
        _yy = month[2:4]
        where.append("(substr(entry_date,7,2) = ? "
                      "AND entry_date GLOB '[0-1][0-9]/[0-3][0-9]/[0-9][0-9]')")
        params.append(_yy)
    elif month:
        _mm = month[5:7]
        _yy = month[2:4]
        where.append("(substr(entry_date,1,2) = ? AND substr(entry_date,7,2) = ? "
                      "AND entry_date GLOB '[0-1][0-9]/[0-3][0-9]/[0-9][0-9]')")
        params.extend([_mm, _yy])
    where_sql = ("WHERE " + " AND ".join(where)) if where else ""
    cur = conn.execute(
        f"SELECT * FROM entries {where_sql} ORDER BY id DESC LIMIT ? OFFSET ?",
        params + [limit, offset])
    total = conn.execute(
        f"SELECT COUNT(*) FROM entries {where_sql}", params).fetchone()[0]
    cols = [d[0] for d in cur.description]
    items = [dict(zip(cols, row)) for row in cur.fetchall()]
    return {"items": items, "total": total}


def _entry_month_bucket(entry_date):
    """G-103 (2026-11-02, Nutzer-Wunsch): "Verzollungsbetrag jeder Monat und
    gesamt ... monatliche Werte filtern anhand Entry Datum" - entries.entry_date
    steht im US-Formular-Format "MM/DD/YY" (siehe CBP Form 7501 Block 7,
    Beispiel "12/08/25"). Gibt den Monats-Schluessel "YYYY-MM" zurueck, oder
    None bei fehlendem/nicht erkennbarem Datum. Jahrhundert-Annahme 2000+YY
    (alle bisher importierten Entries liegen im Zeitraum 2024-2026) - wie an
    anderer Stelle im Modul (_entry_date_sort_key) bereits ohne Jahrhundert-
    Fallunterscheidung gehandhabt."""
    import re as _re
    m = _re.match(r"^(\d{2})/(\d{2})/(\d{2})$", str(entry_date or "").strip())
    if not m:
        return None
    mm, _dd, yy = m.groups()
    if not (1 <= int(mm) <= 12):
        return None
    return f"20{yy}-{mm}"


def get_entries_monthly_summary(conn):
    """G-103 (2026-11-02, Nutzer-Wunsch, siehe hochgeladene CBP-Form-7501-
    Beispiele): "gesamte verzollte Duty (Block 37/41 'B. Ascertained Duty')
    und Total Betrag (Block 40/44 'E. Ascertained Total') monatlich/jaehrlich/
    gesamt darstellen, anhand Entry-Nr./Entry-Datum filterbar" - Verzollungs-
    betrag (duty_total/grand_total, zusaetzlich auch mpf_total/tax_total/
    other_total) je MONAT, je JAHR und GESAMT, gruppiert nach entry_date
    (_entry_month_bucket()). duty_total/grand_total sind bereits exakt die
    vom Nutzer bezeichneten Formularfelder - siehe deren Extraktions-Regex
    weiter oben ("B.AscertainedDuty...37.Duty" bzw. "E.AscertainedTotal...
    40.Total"), keine andere Berechnung (z.B. Positionssumme duty_lines_sum).
    Entries ohne auswertbares Entry-Datum werden NICHT stillschweigend
    ignoriert, sondern separat unter "ohne_datum" ausgewiesen - zusammen mit
    "gesamt" ergibt das wieder die vollstaendige Summe ueber ALLE importierten
    Entries. CBP-Nachzahlungsrechnungen (document_type='bill', kein Entry
    Summary) haben kein duty_total/grand_total (siehe list_entries()-
    Frontend, isBill-Fallunterscheidung) und tragen hier rechnerisch mit 0
    bei (Betragsfelder sind bei ihnen leer) - werden aber in "bill_count"
    separat mitgezaehlt, damit sie nicht spurlos verschwinden."""
    rows = conn.execute(
        "SELECT entry_date, duty_total, mpf_total, tax_total, other_total, "
        "grand_total, document_type FROM entries"
    ).fetchall()

    def _empty_bucket():
        return {"count": 0, "bill_count": 0, "duty_total": 0.0, "mpf_total": 0.0,
                "tax_total": 0.0, "other_total": 0.0, "grand_total": 0.0}

    month_buckets = {}
    year_buckets = {}
    ohne_datum = _empty_bucket()
    gesamt = _empty_bucket()

    for entry_date, duty_total, mpf_total, tax_total, other_total, grand_total, doc_type in rows:
        mkey = _entry_month_bucket(entry_date)
        ykey = mkey[:4] if mkey else None
        targets = [gesamt]
        if mkey:
            targets.append(month_buckets.setdefault(mkey, _empty_bucket()))
            targets.append(year_buckets.setdefault(ykey, _empty_bucket()))
        else:
            targets.append(ohne_datum)
        is_bill = (doc_type == "bill")
        for bucket in targets:
            bucket["count"] += 1
            if is_bill:
                bucket["bill_count"] += 1
            bucket["duty_total"]  += _parse_amount_float(duty_total)  or 0.0
            bucket["mpf_total"]   += _parse_amount_float(mpf_total)   or 0.0
            bucket["tax_total"]   += _parse_amount_float(tax_total)   or 0.0
            bucket["other_total"] += _parse_amount_float(other_total) or 0.0
            bucket["grand_total"] += _parse_amount_float(grand_total) or 0.0

    months = [dict(month=k, **v) for k, v in sorted(month_buckets.items())]
    years = [dict(year=k, **v) for k, v in sorted(year_buckets.items())]
    return {"months": months, "years": years, "ohne_datum": ohne_datum, "gesamt": gesamt}


# G-20 (2026-10-08): Nutzer-Wunsch - importierte Daten sollen sich wieder
# loeschen lassen (Pendant zur "DB-leeren"-Funktion der alten Desktop-App).
# entry_lines.entry_id ist mit ON DELETE CASCADE angelegt, PRAGMA
# foreign_keys=ON wird in get_connection() gesetzt - ein DELETE auf
# entries raeumt die zugehoerigen Positionen also automatisch mit auf.
# Die Import-Historie (processed_files) bleibt bewusst erhalten, auch wenn
# der zugehoerige Entry geloescht wurde - sie ist ein reines Protokoll
# ("diese Datei wurde am X importiert"), kein Datenbestand.
def delete_entry(conn, entry_id):
    """Loescht einen Entry Summary samt aller Warenpositionen (Cascade).
    Gibt True zurueck, wenn ein Eintrag geloescht wurde, sonst False."""
    cur = conn.execute("DELETE FROM entries WHERE id = ?", (entry_id,))
    conn.commit()
    return cur.rowcount > 0


def clear_all_entries(conn):
    """Loescht ALLE importierten Entry Summaries + Warenpositionen (kompletter
    Reset der Datenbestaende, Import-Historie bleibt erhalten). Gibt ein
    Dict mit der Anzahl geloeschter Entries/Positionen zurueck."""
    cur_lines = conn.execute("SELECT COUNT(*) FROM entry_lines")
    line_count = cur_lines.fetchone()[0]
    cur_entries = conn.execute("SELECT COUNT(*) FROM entries")
    entry_count = cur_entries.fetchone()[0]
    conn.execute("DELETE FROM entries")
    conn.commit()
    return {"entries_deleted": entry_count, "lines_deleted": line_count}


# G-85 (2026-10-27, Nutzer-Wunsch): Sales-Data - siehe Schema-Kommentar oben
# (sales_data-Tabelle). rows kommen vom Bridge-Endpunkt /sales/copa-import
# (source="vbrk"), siehe worker/handlers.py copa_sales_report() fuer die
# Feldnamen (vbeln, posnr, kunnr, kname, matnr, mtext, budat, netwr, fkimg, ...).
def _sd_float(val):
    """Robuste Zahlkonvertierung fuer Sales-Data-Import: handhabt sowohl
    bereits-float-Werte (Normalfall - copa_sales_report() liefert ueber
    _safe_float() bereits echte Python-floats) als auch SAP-Betragsstrings
    mit Komma-Dezimaltrennzeichen/Minus-Suffix (Verteidigung gegen
    abweichend formatierte Eingaben)."""
    if val is None or val == "":
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return 0.0
    neg = s.endswith("-")
    s = s.replace("-", "").replace(".", "").replace(",", ".") if "," in s else s.replace("-", "")
    try:
        result = float(s)
        return -result if neg else result
    except ValueError:
        return 0.0


def upsert_sales_data(conn, rows):
    """Speichert/aktualisiert SD-Faktura-Positionen (Schluessel vbeln+posnr).
    Ein erneuter Import ueberschreibt bestehende Zeilen, legt keine
    Duplikate an (INSERT OR REPLACE, siehe UNIQUE-Constraint im Schema).
    Gibt die Anzahl gespeicherter Positionen zurueck."""
    imported_at = datetime.utcnow().isoformat()
    cur = conn.cursor()
    n = 0
    for r in rows:
        vbeln = str(r.get("vbeln") or "").strip()
        posnr = str(r.get("posnr") or "").strip()
        if not vbeln or not posnr:
            continue
        cur.execute(
            "INSERT OR REPLACE INTO sales_data "
            "(vbeln, posnr, bukrs, kunnr, kunde_name, land1, ort01, matnr, "
            "material_text, fakturadatum, menge, einheit, betrag, waehrung, "
            "fakturaart, lieferschein, referenzbeleg, imported_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (vbeln, posnr,
             str(r.get("bukrs") or ""), str(r.get("kunnr") or ""),
             str(r.get("kname") or ""), str(r.get("land1") or ""),
             str(r.get("ort01") or ""), str(r.get("matnr") or ""),
             str(r.get("mtext") or ""), str(r.get("budat") or ""),
             _sd_float(r.get("fkimg")), str(r.get("vrkme") or ""),
             _sd_float(r.get("netwr")), str(r.get("waers") or ""),
             str(r.get("fkart") or ""), str(r.get("vgbel") or ""),
             str(r.get("xblnr") or ""), imported_at),
        )
        n += 1
    conn.commit()
    return n


def list_sales_data(conn, limit=200, offset=0, search="", date_from="", date_to=""):
    """Listet importierte Sales-Data-Positionen (juengstes Fakturadatum
    zuerst), optional gefiltert nach Rechnung/Kunde/Material (LIKE-Suche)
    und Fakturadatum-Zeitraum (YYYYMMDD, wie in VBRK-FKDAT)."""
    where  = []
    params = []
    if search:
        like = f"%{search}%"
        where.append("(vbeln LIKE ? OR kunnr LIKE ? OR kunde_name LIKE ? "
                      "OR matnr LIKE ? OR material_text LIKE ?)")
        params += [like, like, like, like, like]
    if date_from:
        where.append("fakturadatum >= ?")
        params.append(date_from)
    if date_to:
        where.append("fakturadatum <= ?")
        params.append(date_to)
    where_sql = ("WHERE " + " AND ".join(where)) if where else ""
    cur = conn.execute(
        f"SELECT * FROM sales_data {where_sql} "
        f"ORDER BY fakturadatum DESC, vbeln DESC, posnr LIMIT ? OFFSET ?",
        params + [limit, offset])
    cols  = [d[0] for d in cur.description]
    items = [dict(zip(cols, row)) for row in cur.fetchall()]
    total = conn.execute(f"SELECT COUNT(*) FROM sales_data {where_sql}", params).fetchone()[0]
    return {"items": items, "total": total}


def sales_data_summary(conn):
    """KPI-Kennzahlen fuer den Sales-Data-Reiter: Anzahl Positionen,
    eindeutiger Rechnungen/Kunden, Gesamtbetrag je Waehrung, juengstes
    Fakturadatum."""
    row_count      = conn.execute("SELECT COUNT(*) FROM sales_data").fetchone()[0]
    invoice_count  = conn.execute("SELECT COUNT(DISTINCT vbeln) FROM sales_data").fetchone()[0]
    customer_count = conn.execute("SELECT COUNT(DISTINCT kunnr) FROM sales_data").fetchone()[0]
    last_date      = conn.execute("SELECT MAX(fakturadatum) FROM sales_data").fetchone()[0]
    by_currency    = conn.execute(
        "SELECT COALESCE(NULLIF(waehrung,''),'EUR'), SUM(betrag) "
        "FROM sales_data GROUP BY COALESCE(NULLIF(waehrung,''),'EUR')"
    ).fetchall()
    return {
        "row_count":      row_count,
        "invoice_count":  invoice_count,
        "customer_count": customer_count,
        "last_date":      last_date or "",
        "by_currency":    [{"waehrung": w, "total": t or 0} for w, t in by_currency],
    }


def delete_sales_data_entry(conn, entry_id):
    """Loescht eine einzelne Sales-Data-Position. Gibt True zurueck, wenn
    ein Eintrag geloescht wurde, sonst False."""
    cur = conn.execute("DELETE FROM sales_data WHERE id = ?", (entry_id,))
    conn.commit()
    return cur.rowcount > 0


def clear_sales_data(conn):
    """Loescht ALLE importierten Sales-Data-Positionen. Gibt die Anzahl
    geloeschter Zeilen zurueck."""
    count = conn.execute("SELECT COUNT(*) FROM sales_data").fetchone()[0]
    conn.execute("DELETE FROM sales_data")
    conn.commit()
    return {"deleted": count}


# G-86 (2026-10-27, Nutzer-Wunsch): Purchasing-Data - Gegenstueck zu
# Sales-Data oben, aber fuer Eingangsrechnungen von Lieferanten
# (MM-Rechnungspruefung, RBKP/RSEG). rows kommen vom Bridge-Endpunkt
# /purchasing/mm-import, siehe worker/handlers.py mm_invoice_report() fuer
# die Feldnamen (belnr, gjahr, buzei, lifnr, lname, matnr, mtext, budat,
# wrbtr, menge, meins, ebeln, ebelp, xblnr, ...).
def _pd_float(val):
    """Robuste Zahlkonvertierung fuer Purchasing-Data-Import - identische
    Logik wie _sd_float() oben (siehe dort fuer Details)."""
    return _sd_float(val)


def upsert_purchasing_data(conn, rows):
    """Speichert/aktualisiert MM-Rechnungspositionen (Schluessel
    belnr+gjahr+buzei - RBKP/RSEG-Belegnummern sind NICHT
    jahresuebergreifend eindeutig, siehe Schema-Kommentar). Ein erneuter
    Import ueberschreibt bestehende Zeilen, legt keine Duplikate an
    (INSERT OR REPLACE, siehe UNIQUE-Constraint im Schema). Gibt die
    Anzahl gespeicherter Positionen zurueck."""
    imported_at = datetime.utcnow().isoformat()
    cur = conn.cursor()
    n = 0
    for r in rows:
        belnr = str(r.get("belnr") or "").strip()
        gjahr = str(r.get("gjahr") or "").strip()
        buzei = str(r.get("buzei") or "").strip()
        if not belnr or not gjahr or not buzei:
            continue
        cur.execute(
            "INSERT OR REPLACE INTO purchasing_data "
            "(belnr, gjahr, buzei, bukrs, lifnr, lieferant_name, land1, ort01, "
            "matnr, material_text, rechnungsdatum, menge, einheit, betrag, "
            "waehrung, bestellung, bestellposition, referenzbeleg, imported_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (belnr, gjahr, buzei,
             str(r.get("bukrs") or ""), str(r.get("lifnr") or ""),
             str(r.get("lname") or ""), str(r.get("land1") or ""),
             str(r.get("ort01") or ""), str(r.get("matnr") or ""),
             str(r.get("mtext") or ""), str(r.get("budat") or ""),
             _pd_float(r.get("menge")), str(r.get("meins") or ""),
             _pd_float(r.get("wrbtr")), str(r.get("waers") or ""),
             str(r.get("ebeln") or ""), str(r.get("ebelp") or ""),
             str(r.get("xblnr") or ""), imported_at),
        )
        n += 1
    conn.commit()
    return n


def list_purchasing_data(conn, limit=200, offset=0, search="", date_from="", date_to=""):
    """Listet importierte Purchasing-Data-Positionen (juengstes
    Rechnungsdatum zuerst), optional gefiltert nach Beleg/Lieferant/Material
    (LIKE-Suche) und Rechnungsdatum-Zeitraum (YYYYMMDD, wie in RBKP-BUDAT)."""
    where  = []
    params = []
    if search:
        like = f"%{search}%"
        where.append("(belnr LIKE ? OR lifnr LIKE ? OR lieferant_name LIKE ? "
                      "OR matnr LIKE ? OR material_text LIKE ?)")
        params += [like, like, like, like, like]
    if date_from:
        where.append("rechnungsdatum >= ?")
        params.append(date_from)
    if date_to:
        where.append("rechnungsdatum <= ?")
        params.append(date_to)
    where_sql = ("WHERE " + " AND ".join(where)) if where else ""
    cur = conn.execute(
        f"SELECT * FROM purchasing_data {where_sql} "
        f"ORDER BY rechnungsdatum DESC, belnr DESC, buzei LIMIT ? OFFSET ?",
        params + [limit, offset])
    cols  = [d[0] for d in cur.description]
    items = [dict(zip(cols, row)) for row in cur.fetchall()]
    total = conn.execute(f"SELECT COUNT(*) FROM purchasing_data {where_sql}", params).fetchone()[0]
    return {"items": items, "total": total}


def purchasing_data_summary(conn):
    """KPI-Kennzahlen fuer den Purchasing-Data-Reiter: Anzahl Positionen,
    eindeutiger Rechnungen/Lieferanten, Gesamtbetrag je Waehrung, juengstes
    Rechnungsdatum."""
    row_count     = conn.execute("SELECT COUNT(*) FROM purchasing_data").fetchone()[0]
    invoice_count = conn.execute(
        "SELECT COUNT(DISTINCT belnr || '-' || gjahr) FROM purchasing_data").fetchone()[0]
    vendor_count  = conn.execute("SELECT COUNT(DISTINCT lifnr) FROM purchasing_data").fetchone()[0]
    last_date     = conn.execute("SELECT MAX(rechnungsdatum) FROM purchasing_data").fetchone()[0]
    by_currency   = conn.execute(
        "SELECT COALESCE(NULLIF(waehrung,''),'EUR'), SUM(betrag) "
        "FROM purchasing_data GROUP BY COALESCE(NULLIF(waehrung,''),'EUR')"
    ).fetchall()
    return {
        "row_count":     row_count,
        "invoice_count": invoice_count,
        "vendor_count":  vendor_count,
        "last_date":     last_date or "",
        "by_currency":   [{"waehrung": w, "total": t or 0} for w, t in by_currency],
    }


def purchasing_data_bestellungen_by_bukrs(conn, bukrs):
    """G-102: Distinkte Bestellnummern (EBELN, Spalte 'bestellung') +
    Rechnungsdatum-Zeitraum aus purchasing_data fuer einen Buchungskreis.
    Grundlage fuer den gezielten Wareneingang-Import (MB51) ueber
    EBELN-Filter statt eines unsicheren WERKS-Filters (MKPF/MSEG haben
    kein eigenes BUKRS-Feld)."""
    rows = conn.execute(
        "SELECT DISTINCT bestellung FROM purchasing_data "
        "WHERE bukrs = ? AND bestellung IS NOT NULL AND bestellung != ''",
        (bukrs,)
    ).fetchall()
    bestellungen = sorted({r[0] for r in rows})
    date_row = conn.execute(
        "SELECT MIN(rechnungsdatum), MAX(rechnungsdatum) FROM purchasing_data WHERE bukrs = ?",
        (bukrs,)
    ).fetchone()
    return {
        "bestellungen": bestellungen,
        "date_from": date_row[0] if date_row else "",
        "date_to":   date_row[1] if date_row else "",
    }


def delete_purchasing_data_entry(conn, entry_id):
    """Loescht eine einzelne Purchasing-Data-Position. Gibt True zurueck,
    wenn ein Eintrag geloescht wurde, sonst False."""
    cur = conn.execute("DELETE FROM purchasing_data WHERE id = ?", (entry_id,))
    conn.commit()
    return cur.rowcount > 0


def clear_purchasing_data(conn):
    """Loescht ALLE importierten Purchasing-Data-Positionen. Gibt die
    Anzahl geloeschter Zeilen zurueck."""
    count = conn.execute("SELECT COUNT(*) FROM purchasing_data").fetchone()[0]
    conn.execute("DELETE FROM purchasing_data")
    conn.commit()
    return {"deleted": count}


# G-89 (2026-10-27, Nutzer-Wunsch): Wareneingang - Gegenstueck zu
# Sales-Data/Purchasing-Data oben, aber fuer Materialbelege (Warenbewegungen
# wie SAP-Transaktion MB51, aus MKPF+MSEG). rows kommen vom Bridge-
# Endpunkt /goods-receipt/mb51-import, siehe worker/handlers.py
# goods_receipt_report() fuer die Feldnamen (mblnr, mjahr, zeile, budat,
# bwart, matnr, mtext, werks, menge, meins, dmbtr, waers, ebeln, ebelp,
# lifnr, lname, ...).
def upsert_goods_receipts(conn, rows):
    """Speichert/aktualisiert Materialbeleg-Positionen (Schluessel
    mblnr+mjahr+zeile - wie bei RBKP/RSEG sind Materialbeleg-Nummern NICHT
    jahresuebergreifend eindeutig). Ein erneuter Import ueberschreibt
    bestehende Zeilen, legt keine Duplikate an (INSERT OR REPLACE, siehe
    UNIQUE-Constraint im Schema). Gibt die Anzahl gespeicherter Positionen
    zurueck."""
    imported_at = datetime.utcnow().isoformat()
    cur = conn.cursor()
    n = 0
    for r in rows:
        mblnr = str(r.get("mblnr") or "").strip()
        mjahr = str(r.get("mjahr") or "").strip()
        zeile = str(r.get("zeile") or "").strip()
        if not mblnr or not mjahr or not zeile:
            continue
        cur.execute(
            "INSERT OR REPLACE INTO goods_receipts "
            "(mblnr, mjahr, zeile, budat, bldat, bewegungsart, matnr, "
            "material_text, werks, lgort, charge, menge, einheit, betrag, "
            "waehrung, bestellung, bestellposition, lifnr, lieferant_name, "
            "land1, ort01, kunnr, kunde_name, referenzbeleg, belegkopftext, "
            "positionstext, imported_at) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (mblnr, mjahr, zeile,
             str(r.get("budat") or ""), str(r.get("bldat") or ""),
             str(r.get("bwart") or ""), str(r.get("matnr") or ""),
             str(r.get("mtext") or ""), str(r.get("werks") or ""),
             str(r.get("lgort") or ""), str(r.get("charg") or ""),
             _sd_float(r.get("menge")), str(r.get("meins") or ""),
             _sd_float(r.get("dmbtr")), str(r.get("waers") or ""),
             str(r.get("ebeln") or ""), str(r.get("ebelp") or ""),
             str(r.get("lifnr") or ""), str(r.get("lname") or ""),
             str(r.get("land1") or ""), str(r.get("ort01") or ""),
             str(r.get("kunnr") or ""), str(r.get("kname") or ""),
             str(r.get("xblnr") or ""),
             str(r.get("bktxt") or ""), str(r.get("sgtxt") or ""),
             imported_at),
        )
        n += 1
    conn.commit()
    return n


def list_goods_receipts(conn, limit=200, offset=0, search="", date_from="", date_to=""):
    """Listet importierte Wareneingangs-Positionen (juengstes Buchungsdatum
    zuerst), optional gefiltert nach Beleg/Material/Lieferant (LIKE-Suche)
    und Buchungsdatum-Zeitraum (YYYYMMDD, wie in MKPF-BUDAT)."""
    where  = []
    params = []
    if search:
        like = f"%{search}%"
        where.append("(mblnr LIKE ? OR matnr LIKE ? OR material_text LIKE ? "
                      "OR lifnr LIKE ? OR lieferant_name LIKE ? OR bestellung LIKE ? "
                      "OR kunnr LIKE ? OR kunde_name LIKE ?)")
        params += [like, like, like, like, like, like, like, like]
    if date_from:
        where.append("budat >= ?")
        params.append(date_from)
    if date_to:
        where.append("budat <= ?")
        params.append(date_to)
    where_sql = ("WHERE " + " AND ".join(where)) if where else ""
    cur = conn.execute(
        f"SELECT * FROM goods_receipts {where_sql} "
        f"ORDER BY budat DESC, mblnr DESC, zeile LIMIT ? OFFSET ?",
        params + [limit, offset])
    cols  = [d[0] for d in cur.description]
    items = [dict(zip(cols, row)) for row in cur.fetchall()]
    total = conn.execute(f"SELECT COUNT(*) FROM goods_receipts {where_sql}", params).fetchone()[0]
    return {"items": items, "total": total}


def goods_receipts_summary(conn):
    """KPI-Kennzahlen fuer den Wareneingang-Reiter: Anzahl Positionen,
    eindeutiger Materialbelege/Materialien, juengstes Buchungsdatum."""
    row_count      = conn.execute("SELECT COUNT(*) FROM goods_receipts").fetchone()[0]
    beleg_count    = conn.execute(
        "SELECT COUNT(DISTINCT mblnr || '-' || mjahr) FROM goods_receipts").fetchone()[0]
    material_count = conn.execute("SELECT COUNT(DISTINCT matnr) FROM goods_receipts").fetchone()[0]
    last_date      = conn.execute("SELECT MAX(budat) FROM goods_receipts").fetchone()[0]
    return {
        "row_count":      row_count,
        "beleg_count":    beleg_count,
        "material_count": material_count,
        "last_date":      last_date or "",
    }


def delete_goods_receipts_entry(conn, entry_id):
    """Loescht eine einzelne Wareneingangs-Position. Gibt True zurueck,
    wenn ein Eintrag geloescht wurde, sonst False."""
    cur = conn.execute("DELETE FROM goods_receipts WHERE id = ?", (entry_id,))
    conn.commit()
    return cur.rowcount > 0


def clear_goods_receipts(conn):
    """Loescht ALLE importierten Wareneingangs-Positionen. Gibt die Anzahl
    geloeschter Zeilen zurueck."""
    count = conn.execute("SELECT COUNT(*) FROM goods_receipts").fetchone()[0]
    conn.execute("DELETE FROM goods_receipts")
    conn.commit()
    return {"deleted": count}


# G-91 (2026-10-29): Spaltenreihenfolge entspricht EXAKT duty_code_01..39 in
# tariff_db_import/der Excel-Quelle (Spalten 12-50 im Originalblatt "Data").
# Zwei Label-Paare sind im Original textgleich ("9903.01.24 CH/HK EO
# Duties" zweimal, "9903.05.39 PRDT OF MEMBER STATE OF THE EU" zweimal) -
# dort mit dem jeweiligen Prozentsatz aus Zeile 1 der Excel disambiguiert.
TARIFF_DUTY_CODE_LABELS = [
    "3926.90.9989 Other Plastic other mat.,oth,oth",
    "3926.90.9905 Other Plastic mat.., Elastic",
    "8409.91.5085 ENG PTS OTHER, NSPF, FOR AUTOS",
    "8409.91.9290 ENG PTS OTHER, FOR MARINE",
    "8409.91.9990 ENG PTS OTHER, NSPF, FOR SPARK",
    "8483.90.1050 Chain sprockets and Parts, oth",
    "8483.90.8080 Other Transm. Parts",
    "8483.90.9990 ENG PTS OTHER, NSPF, FOR SPARK",
    "8708.99.6805 Drive shafts",
    "8708.99.8180 oth. Prts., acces, motor, vehicles",
    "9903.01.10 CA EO (25%)",
    "9903.01.10 CA EO (35%)",
    "9903.01.24 CH/HK EO Duties (10%)",
    "9903.01.24 CH/HK EO Duties (20%)",
    "9903.01.25 IEEPARECIPROCAL",
    "9903.01.33 IEEPAReciprocal Exclusion",
    "9903.01.63 IEEPARECIP. CN, HK, MO",
    "9903.01.77 BR EO 40% DUTY",
    "9903.01.84 RUIN EO 25% DUTY",
    "9903.02.09 RECIP BR 10% DUTY",
    "9903.02.20 RECIP EU 15% DUTY",
    "9903.02.58 RECIP CH 39% DUTY",
    "9903.03.01 Sectopm 122 10% DUTY",
    "9903.05.01 PRDTS OF BRAZIL,NT50",
    "9903.05.27 PRDTS OF BRAZIL, NOTE 52",
    "9903.05.29 PRDTS OF CANADA, NOTE 52",
    "9903.05.31 PRDTS OF CHINA, NOTE 52",
    "9903.05.39 PRDT OF MEMBER STATE OF THE EU (10%)",
    "9903.05.39 PRDT OF MEMBER STATE OF THE EU (7.5%)",
    "9903.05.74 PRDT OF SWITZERLAND",
    "9903.81.90 DERIV STL, NT16(M) ALL CTRIES (25%)",
    "9903.81.90 DERIV STL, NT16(M) ALL CTRIES (50%)",
    "9903.81.91 DERIV STL, NT16(N) ALL CTRIES",
    "9903.82.02 ALU, STL, COP,DER ALU, DER STL",
    "9903.82.09 COP, DER ALU & STL, NT16(C)(VI",
    "9903.88.01 ARTICLE OF CHINA,US NTE 20",
    "9903.88.03 Article of CHN, US NTE 20 (F)",
    "9903.88.15 Article of CHN,US NTE 20 (R)",
    "9903.94.05 AUTO PRT, LT TKS, NT33(G)",
]

# G-178 (2026-11-16, Nutzer-Wunsch "monatlich eine aktualisierte DB_Tariff.xlsx
# selbst hochladen koennen"): vormals NUR lokal innerhalb von
# get_process_overview() definiert - jetzt auf Modul-Ebene gehoben, damit
# import_tariff_db_from_excel() (siehe unten) exakt dieselben Feldlisten/
# dieselbe Spaltenreihenfolge verwendet wie die Anzeige, statt sie ein
# zweites Mal (mit Drift-Risiko) zu pflegen. TDB_ALL_COLS[0:11] + die 39
# duty_code_NN-Spalten + TDB_ALL_COLS[50:] entspricht 1:1 der Spalten-
# reihenfolge 1-78 der festen Excel-Vorlage (Blatt "Data") - siehe
# import_tariff_db_from_excel() fuer die genaue Zuordnung.
TDB_NUM_FIELDS = (
    ["tax_volume_total_doc", "invoice_value", "mpf_rate", "harbour_fee_rate"]
    + [f"duty_code_{i:02d}" for i in range(1, 40)]
    + ["ascertained_other", "summe_tax", "quantity", "rate", "invoicedoc_value",
       "local_value_sap", "claim_value_1", "claim_value_2", "payment_amount"]
)
TDB_TXT_FIELDS = [
    "year_month", "entry_date", "tax_volume_total_doc_ccy", "invoice_value_ccy",
    "dachser_dokument", "entry_document", "vendor", "vendor_origin_o", "vendor_origin_e",
    "invoiceno_delivery_note_origin", "matno_sap", "material_catsap", "doc_currency",
    "local_currency", "sap_customer_no", "sap_customer_name", "customer_partno",
    "claim_status", "comment", "payment_date", "payment_currency",
]
# bereits seit G-93 als eigene (gleich benannte) Spalten gepflegt:
TDB_SPECIAL_TXT_FIELDS = ["vendor_name", "po_orderno", "entry_no", "dachser_duty_doc_no"]
TDB_ALL_COLS = TDB_SPECIAL_TXT_FIELDS + TDB_NUM_FIELDS + TDB_TXT_FIELDS


def list_tariff_db(conn, search="", date_from="", date_to="", limit=500, offset=0):
    """G-91: liest die einmalig importierten DB_Tariff.xlsx-Zeilen
    (tariff_db_import) fuer die Details-Zusammenfassung-Seite. KEIN
    Buchungskreis-Filter moeglich (Feld existiert in der Quelldatei nicht).
    date_from/date_to (YYYYMMDD) werden auf Monatsebene gegen
    year_month_sortable (YYYYMM) geprueft."""
    where = []
    params = []
    if date_from:
        where.append("year_month_sortable >= ?")
        params.append(date_from[:6])
    if date_to:
        where.append("year_month_sortable <= ?")
        params.append(date_to[:6])
    if search:
        like = f"%{search}%"
        where.append(
            "(entry_no LIKE ? OR vendor_name LIKE ? OR matno_sap LIKE ? OR "
            "material_catsap LIKE ? OR sap_customer_name LIKE ? OR po_orderno LIKE ? "
            "OR customer_partno LIKE ?)"
        )
        params.extend([like] * 7)
    where_sql = ("WHERE " + " AND ".join(where)) if where else ""

    total = conn.execute(
        f"SELECT COUNT(*) FROM tariff_db_import {where_sql}", params
    ).fetchone()[0]
    cur = conn.execute(
        f"SELECT * FROM tariff_db_import {where_sql} "
        f"ORDER BY entry_no, line_item LIMIT ? OFFSET ?",
        params + [limit, offset],
    )
    cols = [d[0] for d in cur.description]
    items = [dict(zip(cols, row)) for row in cur.fetchall()]
    return {"items": items, "total": total, "duty_code_labels": TARIFF_DUTY_CODE_LABELS}


def tariff_db_summary(conn):
    """KPI-Kennzahlen fuer den Details-Zusammenfassung-Abschnitt (Anzahl
    Zeilen/Entries/Materialien, Summe TAX, Zeitraum)."""
    row = conn.execute(
        "SELECT COUNT(*), COUNT(DISTINCT entry_no), COUNT(DISTINCT matno_sap), "
        "SUM(summe_tax), MIN(year_month), MAX(year_month) FROM tariff_db_import"
    ).fetchone()
    return {
        "rows_count":    row[0] or 0,
        "entries_count": row[1] or 0,
        "materials_count": row[2] or 0,
        "summe_tax_total": row[3] or 0,
        "year_month_von": row[4] or "",
        "year_month_bis": row[5] or "",
    }


# G-20 (2026-10-08): Stammdaten/Konfiguration aus der alten Desktop-App -
# reine Nachschlage-Funktionen (Liste/Suche), vorerst ohne Verknuepfung zu
# importierten Entries (siehe Schema-Kommentar oben).
def _parse_erstattung_kunden(row_dict):
    """G-200-Nachtrag (2026-11-19, Nutzer-Korrektur "mehrere Kunden statt
    einem"): erstattung_kunden_nr/erstattung_kundenname werden als JSON-
    Arrays gespeichert (parallele Listen, siehe save_htsus_claim_config_
    erstattung()) - diese Funktion baut daraus eine bequemere Liste von
    {kunden_nr, kundenname}-Objekten fuers Frontend."""
    try:
        nrs = json.loads(row_dict.get("erstattung_kunden_nr") or "[]")
    except (ValueError, TypeError):
        nrs = []
    try:
        namen = json.loads(row_dict.get("erstattung_kundenname") or "[]")
    except (ValueError, TypeError):
        namen = []
    out = []
    for i, nr in enumerate(nrs):
        out.append({"kunden_nr": nr, "kundenname": namen[i] if i < len(namen) else ""})
    return out


def list_htsus_claim_config(conn, search=""):
    """HTSUS-Code -> Zollsatz / erstattungsfaehig ja-nein / Kommentare."""
    if search:
        like = f"%{search}%"
        cur = conn.execute(
            "SELECT * FROM htsus_claim_config WHERE htsus_no LIKE ? OR comment_1 LIKE ? "
            "OR comment_2 LIKE ? OR comment_3 LIKE ? ORDER BY htsus_no",
            (like, like, like, like))
    else:
        cur = conn.execute("SELECT * FROM htsus_claim_config ORDER BY htsus_no")
    cols = [d[0] for d in cur.description]
    items = [dict(zip(cols, row)) for row in cur.fetchall()]
    for item in items:
        item["erstattung_kunden"] = _parse_erstattung_kunden(item)
    return items


def save_htsus_claim_config_erstattung(conn, htsus_no, erstattung_partei, kunden=None):
    """G-200 (2026-11-19, erweitert auf Nutzer-Wunsch "mehrere Kunden statt
    einem" am selben Tag): Speichert, ob die Erstattung fuer EINEN HTS-Code
    (htsus_claim_config, Stammdaten-Tabelle) an CBP oder an einen oder
    mehrere Kunden geht - eigenstaendig von der "Erstattung Kunden/CBP"-
    Konfiguration (tariff_cbp_kunde_config/Verrechnung-Seite), siehe Schema-
    Kommentar bei _migrate_htsus_claim_config_table() oben.

    kunden: Liste von {"kunden_nr": ..., "kundenname": ...} - wird bei
    erstattung_partei='kunde' als JSON in erstattung_kunden_nr/
    erstattung_kundenname (parallele Arrays) gespeichert.

    Nutzer-Wunsch (2026-11-19): ist der HTS-Code NICHT erstattungsfaehig
    (erstattungsfaehig != 'ja'), darf ihm kein Kunde zugeordnet werden - das
    Cockpit deaktiviert die Felder dafuer bereits, diese Pruefung ist die
    serverseitige Absicherung desselben Regel."""
    erstattung_partei = (erstattung_partei or "cbp").strip().lower()
    if erstattung_partei not in ("cbp", "kunde"):
        raise ValueError(f"Ungueltige erstattung_partei: {erstattung_partei!r}")
    kunden = kunden or []
    cleaned = []
    seen_nrs = set()
    for k in kunden:
        nr = str((k or {}).get("kunden_nr") or "").strip()
        name = str((k or {}).get("kundenname") or "").strip()
        if not nr or nr in seen_nrs:
            continue
        seen_nrs.add(nr)
        cleaned.append({"kunden_nr": nr, "kundenname": name})

    row = conn.execute(
        "SELECT id, erstattungsfaehig FROM htsus_claim_config WHERE htsus_no = ?",
        (htsus_no,)).fetchone()
    if not row:
        raise ValueError(f"Unbekannter HTSUS-Code: {htsus_no!r}")
    erstattungsfaehig = (row[1] or "").strip().lower()

    if erstattung_partei == "kunde":
        if not cleaned:
            raise ValueError("Bei Erstattungspartei 'kunde' ist mindestens ein Kunde erforderlich.")
        if erstattungsfaehig != "ja":
            raise ValueError(
                f"HTS-Code {htsus_no!r} ist nicht erstattungsfaehig - "
                "keine Kunden-Zuordnung moeglich.")
    else:
        cleaned = []  # 'cbp' speichert nie Kunden, auch falls welche mitgeschickt wurden

    kunden_nr_json = json.dumps([k["kunden_nr"] for k in cleaned])
    kundenname_json = json.dumps([k["kundenname"] for k in cleaned])
    conn.execute(
        "UPDATE htsus_claim_config SET erstattung_partei = ?, erstattung_kunden_nr = ?, "
        "erstattung_kundenname = ? WHERE htsus_no = ?",
        (erstattung_partei, kunden_nr_json, kundenname_json, htsus_no))
    conn.commit()
    return {"ok": True, "htsus_no": htsus_no, "erstattung_partei": erstattung_partei,
            "erstattung_kunden": cleaned}


def list_mat_kunde_zuordnung(conn, search=""):
    """SAP-Material-Nr. -> Kunden-Nr./Kundenname (Material-Kunde-Zuordnung)."""
    if search:
        like = f"%{search}%"
        cur = conn.execute(
            "SELECT * FROM stammdaten_zuord_mat_kd WHERE mat_no_sap LIKE ? "
            "OR material_cat_sap LIKE ? OR kunden_nr LIKE ? OR sap_customer_name LIKE ? "
            "ORDER BY sap_customer_name, mat_no_sap",
            (like, like, like, like))
    else:
        cur = conn.execute(
            "SELECT * FROM stammdaten_zuord_mat_kd ORDER BY sap_customer_name, mat_no_sap")
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


# G-73 (2026-10-22, Nutzer-Wunsch): Lieferantenstamm (Material-Lieferant-
# Zuordnung) - Gegenstueck zu list_mat_kunde_zuordnung() oben, gleiche
# Logik, andere Tabelle/Spalten.
def list_mat_lieferant_zuordnung(conn, search=""):
    """SAP-Material-Nr. -> Lieferant-Nr./Lieferantenname (Material-Lieferant-Zuordnung)."""
    if search:
        like = f"%{search}%"
        cur = conn.execute(
            "SELECT * FROM stammdaten_zuord_mat_lief WHERE mat_no_sap LIKE ? "
            "OR material_bezeichnung_sap LIKE ? OR lieferant_nr LIKE ? OR sap_lieferant_name LIKE ? "
            "ORDER BY sap_lieferant_name, mat_no_sap",
            (like, like, like, like))
    else:
        cur = conn.execute(
            "SELECT * FROM stammdaten_zuord_mat_lief ORDER BY sap_lieferant_name, mat_no_sap")
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


def list_kunde_settings(conn):
    """Kunden-Claim-Einstellungen (Key/Value)."""
    cur = conn.execute("SELECT key, value FROM claim_kunde_settings ORDER BY key")
    return [{"key": k, "value": v} for k, v in cur.fetchall()]


# G-151 (2026-11-06, Nutzer-Wunsch): Kundengruppen - mehrere SAP-Kunden-
# nummern, die zum selben realen Kunden gehoeren (Nutzer-Beispiel: "Ford
# Motor" lief unter dem Kundennamen UND unter der Kundennummer 88425), zu
# EINEM Eintrag zusammenfassen. Siehe Schema-Kommentar bei
# tariff_kunden_gruppe oben. Wird von list_distinct_kunden_fuer_tariff(),
# list_cbp_kunde_config()/save_cbp_kunde_config() und get_kunde_overview()/
# list_kunde_rows() (Details-Kunde) genutzt, damit eine Gruppe ueberall wie
# ein einzelner Kunde behandelt wird.
def _list_all_raw_kunden(conn):
    """Rohdaten OHNE Gruppierung - alle bekannten (Kundennummer, Name)-
    Paare aus Kundenstamm, den beiden Zoll-Tariff-Datenquellen UND dem
    Sales-Datenbestand (andere Kundennummer-Herkunft, z.B. 88425 fuer Ford
    Motor - taucht in keiner Zoll-Tariff-Tabelle auf, ist aber trotzdem ein
    gueltiges Gruppenmitglied), dedupliziert nach Kundennummer."""
    out = {}
    for kunden_nr, name in conn.execute(
            "SELECT DISTINCT kunden_nr, sap_customer_name FROM stammdaten_zuord_mat_kd "
            "WHERE kunden_nr IS NOT NULL AND kunden_nr != ''"):
        if kunden_nr and (kunden_nr not in out or not out[kunden_nr]):
            out[kunden_nr] = name or out.get(kunden_nr, "")
    for table, cust_col, name_col in (
            ("stammdaten_db_tariff", "sap_customer_no", "sap_customer_name"),
            ("tariff_db_import", "sap_customer_no", "sap_customer_name")):
        for kunden_nr, name in conn.execute(
                f"SELECT DISTINCT {cust_col}, {name_col} FROM {table} "
                f"WHERE {cust_col} IS NOT NULL AND {cust_col} != ''"):
            if kunden_nr and (kunden_nr not in out or not out[kunden_nr]):
                out[kunden_nr] = name or out.get(kunden_nr, "")
    try:
        for kunnr, name in conn.execute(
                "SELECT DISTINCT kunnr, kunde_name FROM sales_data "
                "WHERE kunnr IS NOT NULL AND kunnr != ''"):
            k = (kunnr or "").strip().lstrip("0") or (kunnr or "").strip()
            if k and (k not in out or not out[k]):
                out[k] = name or out.get(k, "")
    except sqlite3.OperationalError:
        pass  # sales_data evtl. nicht vorhanden/leer - kein Hartstopp
    return [{"kunden_nr": k, "kundenname": v} for k, v in out.items()]


def list_kunden_roh(conn):
    """Oeffentlicher Name fuer _list_all_raw_kunden() - Basis fuer die
    Mitglieder-Auswahl beim Anlegen/Bearbeiten einer Kundengruppe
    (main.py-Endpunkt /us-tariff/stammdaten/kunden-liste-roh)."""
    return _list_all_raw_kunden(conn)


def _load_kundengruppen(conn):
    """Liefert (member_to_group_key, group_key_to_info). group_key ist
    "GRP<id>" - eindeutig von echten, rein numerischen SAP-Kundennummern
    unterscheidbar."""
    groups = {}
    for gid, name in conn.execute("SELECT id, gruppenname FROM tariff_kunden_gruppe"):
        groups[gid] = {"group_key": f"GRP{gid}", "gruppenname": name, "members": []}
    member_to_key = {}
    for kunden_nr, gid in conn.execute("SELECT kunden_nr, gruppe_id FROM tariff_kunden_gruppe_mitglied"):
        if gid in groups:
            groups[gid]["members"].append(kunden_nr)
            member_to_key[kunden_nr] = groups[gid]["group_key"]
    by_key = {g["group_key"]: g for g in groups.values()}
    return member_to_key, by_key


def resolve_kunden_selector(conn, kunden_nr):
    """Loest einen vom Frontend kommenden 'kunden_nr'-Wert auf: entweder
    eine echte SAP-Kundennummer (Liste mit nur diesem einen Element) oder
    einen Gruppen-Key "GRP<id>" (Liste aller Mitgliedsnummern dieser
    Gruppe). Zweiter Rueckgabewert ist der Gruppenname, falls es eine
    Gruppe war, sonst None."""
    member_to_key, by_key = _load_kundengruppen(conn)
    if kunden_nr in by_key:
        g = by_key[kunden_nr]
        return (list(g["members"]) or [kunden_nr]), g["gruppenname"]
    return [kunden_nr], None


def list_kunden_gruppen(conn):
    """Alle Kundengruppen mit ihren Mitgliedern (inkl. Anzeigename je
    Mitglied, best effort aus _list_all_raw_kunden()) - Basis fuer die
    "Kundengruppen verwalten"-Ansicht im Konfiguration-Tab."""
    namen = {k["kunden_nr"]: k["kundenname"] for k in _list_all_raw_kunden(conn)}
    groups = {}
    for gid, name, updated in conn.execute(
            "SELECT id, gruppenname, updated_at FROM tariff_kunden_gruppe ORDER BY gruppenname"):
        groups[gid] = {"id": gid, "group_key": f"GRP{gid}", "gruppenname": name,
                        "updated_at": updated, "mitglieder": []}
    for kunden_nr, gid in conn.execute(
            "SELECT kunden_nr, gruppe_id FROM tariff_kunden_gruppe_mitglied ORDER BY kunden_nr"):
        if gid in groups:
            groups[gid]["mitglieder"].append({
                "kunden_nr": kunden_nr, "kundenname": namen.get(kunden_nr, "")})
    return sorted(groups.values(), key=lambda g: g["gruppenname"].upper())


def save_kunden_gruppe(conn, gruppenname, mitglieder, gruppe_id=None):
    """Legt eine neue Kundengruppe an oder aktualisiert eine bestehende
    (Name + komplette Mitgliederliste wird ersetzt). Eine Kundennummer kann
    nur in genau einer Gruppe Mitglied sein (PRIMARY KEY auf kunden_nr in
    tariff_kunden_gruppe_mitglied) - nimmt man sie hier auf, verlaesst sie
    automatisch eine evtl. vorherige Gruppe."""
    gruppenname = (gruppenname or "").strip()
    if not gruppenname:
        raise ValueError("Bitte einen Gruppennamen angeben.")
    mitglieder = sorted({(m or "").strip() for m in (mitglieder or []) if (m or "").strip()})
    if len(mitglieder) < 2:
        raise ValueError("Eine Kundengruppe braucht mindestens zwei Kundennummern.")
    now = datetime.utcnow().isoformat()
    if gruppe_id:
        if not conn.execute("SELECT 1 FROM tariff_kunden_gruppe WHERE id = ?", (gruppe_id,)).fetchone():
            raise ValueError(f"Gruppe {gruppe_id} existiert nicht.")
        conn.execute("UPDATE tariff_kunden_gruppe SET gruppenname = ?, updated_at = ? WHERE id = ?",
                     (gruppenname, now, gruppe_id))
        conn.execute("DELETE FROM tariff_kunden_gruppe_mitglied WHERE gruppe_id = ?", (gruppe_id,))
    else:
        cur = conn.execute("INSERT INTO tariff_kunden_gruppe (gruppenname, updated_at) VALUES (?, ?)",
                            (gruppenname, now))
        gruppe_id = cur.lastrowid
    for m in mitglieder:
        conn.execute("INSERT OR REPLACE INTO tariff_kunden_gruppe_mitglied (kunden_nr, gruppe_id) VALUES (?, ?)",
                     (m, gruppe_id))
    conn.commit()
    return {"ok": True, "id": gruppe_id, "group_key": f"GRP{gruppe_id}"}


def delete_kunden_gruppe(conn, gruppe_id):
    """Loescht eine Kundengruppe wieder - ihre Mitglieder erscheinen danach
    wieder als einzelne Kunden. Unter dem Gruppen-Key gespeicherte CBP-/
    Kunde-Zuordnungen (tariff_cbp_kunde_config) bleiben als Zeilen stehen
    (kein Datenverlust), lassen sich aber keinem Kunden mehr zuordnen,
    sobald die Gruppe weg ist."""
    conn.execute("DELETE FROM tariff_kunden_gruppe_mitglied WHERE gruppe_id = ?", (gruppe_id,))
    conn.execute("DELETE FROM tariff_kunden_gruppe WHERE id = ?", (gruppe_id,))
    conn.commit()
    return {"ok": True}


# G-149/G-150 (2026-11-06, Nutzer-Wunsch + Korrektur): "Konfiguration"-Reiter
# im U.S.-Tariff-Modul - pro Kunde festlegen, fuer welche seiner bezahlten
# Zoll-Tarife CBP oder der Kunde (oder beide) die Kosten uebernehmen. G-150
# hat die urspruengliche G-149-Annahme "global pro Tarif" korrigiert: die
# Zuordnung ist pro (Tarif, Kunde), siehe Schema-Kommentar bei
# tariff_cbp_kunde_config oben.
def _kunden_nr_set_for_bukrs(conn, bukrs):
    """G-204 (2026-11-19, Nutzer-Wunsch "nur Kunden im Catensys US (0440)"
    fuer das "Erstattung von"-Dropdown der HTSUS-Konfiguration): liefert
    die Menge normalisierter Kundennummern (fuehrende Nullen entfernt, wie
    in _list_all_raw_kunden()), die laut sales_data zum angegebenen
    SAP-Buchungskreis gehoeren (z. B. '0440' = CATENSYS US)."""
    out = set()
    if not bukrs:
        return out
    try:
        for (kunnr,) in conn.execute(
                "SELECT DISTINCT kunnr FROM sales_data WHERE bukrs = ? "
                "AND kunnr IS NOT NULL AND kunnr != ''", (bukrs,)):
            k = (kunnr or "").strip().lstrip("0") or (kunnr or "").strip()
            if k:
                out.add(k)
    except sqlite3.OperationalError:
        pass  # sales_data evtl. nicht vorhanden/leer - kein Hartstopp
    return out


def list_distinct_kunden_fuer_tariff(conn, bukrs=None):
    """Alle bekannten Kunden fuers Konfigurations-Dropdown - _list_all_raw_
    kunden() mit zusammengefassten Kundengruppen (G-151) obendrauf: eine
    gruppierte Kundennummer erscheint nicht mehr einzeln, sondern nur noch
    als EIN Eintrag unter dem Gruppennamen.

    bukrs: optional (G-204, 2026-11-19) - wenn gesetzt (z. B. '0440' fuer
    CATENSYS US), werden nur Kunden zurueckgegeben, die laut Sales-Data-
    Bestand zu diesem SAP-Buchungskreis gehoeren. Eine Kundengruppe (G-151)
    bleibt erhalten, sobald MINDESTENS EIN Mitglied zum Buchungskreis
    gehoert. Ohne bukrs unveraendertes Verhalten (volle konzernweite
    Liste) - andere Aufrufer (z. B. Verrechnung-Seite) sind davon nicht
    betroffen."""
    raw = _list_all_raw_kunden(conn)
    member_to_key, by_key = _load_kundengruppen(conn)
    grouped = {}
    for k in raw:
        key = member_to_key.get(k["kunden_nr"])
        if key:
            grouped[key] = by_key[key]["gruppenname"]
        else:
            grouped[k["kunden_nr"]] = k["kundenname"]
    for key, g in by_key.items():
        grouped.setdefault(key, g["gruppenname"])

    if bukrs:
        allowed = _kunden_nr_set_for_bukrs(conn, bukrs)

        def _allowed(key):
            if key in by_key:
                return any(m in allowed for m in by_key[key]["members"])
            return key in allowed

        grouped = {k: v for k, v in grouped.items() if _allowed(k)}

    return sorted(
        ({"kunden_nr": k, "kundenname": v} for k, v in grouped.items()),
        key=lambda r: (r["kundenname"] or r["kunden_nr"]).upper())


def list_cbp_kunde_config(conn, kunden_nr):
    """Konfigurationstabelle fuer GENAU EINEN Kunden (G-150-Korrektur: die
    Zuordnung ist pro Kunde, nicht mehr global pro Tarif - derselbe
    Tarif-Code kann fuer Kunde A vom Kunden und fuer Kunde B von CBP
    uebernommen werden, weil jeder Kunde eigene Materialien importiert).
    Zeigt nur Tarife, die fuer DIESEN Kunden tatsaechlich bezahlt wurden
    (Summe > 0 in tariff_db_import, derselben Quelle wie Details-
    Zusammenfassung) oder fuer die bereits eine Zuordnung gespeichert ist -
    keine Liste aller 39 Codes mehr unabhaengig vom Kunden (direkte Antwort
    auf die "Material?"-Rueckfrage: welche Tarife ueberhaupt relevant sind,
    ergibt sich aus den Materialien/Zahlungen dieses Kunden). kunden_nr darf
    auch ein Gruppen-Key "GRP<id>" sein (G-151) - dann wird ueber ALLE
    Mitgliedsnummern der Gruppe summiert (siehe resolve_kunden_selector())."""
    kunden_nr = (kunden_nr or "").strip()
    if not kunden_nr:
        raise ValueError("Bitte einen Kunden auswählen.")
    members, _ = resolve_kunden_selector(conn, kunden_nr)
    if not members:
        members = [kunden_nr]

    saved = {}
    for row in conn.execute(
            "SELECT duty_code_idx, owner_type, comment, updated_at "
            "FROM tariff_cbp_kunde_config WHERE kunden_nr = ?", (kunden_nr,)):
        saved[row[0]] = {"owner_type": row[1], "comment": row[2], "updated_at": row[3]}

    placeholders = ", ".join("?" for _ in members)
    sums = conn.execute(
        "SELECT " + ", ".join(f"SUM(duty_code_{i:02d})" for i in range(1, len(TARIFF_DUTY_CODE_LABELS) + 1))
        + f" FROM tariff_db_import WHERE sap_customer_no IN ({placeholders})", members
    ).fetchone()

    out = []
    for i, label in enumerate(TARIFF_DUTY_CODE_LABELS, start=1):
        bezahlt = sums[i - 1] or 0
        cfg = saved.get(i)
        if not bezahlt and not cfg:
            continue  # fuer diesen Kunden irrelevanter Tarif - nicht anzeigen
        out.append({
            "duty_code_idx": i,
            "label": label,
            "bezahlt_gesamt": bezahlt,
            "owner_type": (cfg or {}).get("owner_type") or "cbp",
            "comment": (cfg or {}).get("comment") or "",
            "updated_at": (cfg or {}).get("updated_at") or "",
        })
    return out


def save_cbp_kunde_config(conn, duty_code_idx, kunden_nr, owner_type, kundenname="", comment=""):
    """Speichert/aktualisiert die CBP/Kunde-Zuordnung fuer EINEN Tarif UND
    EINEN Kunden (G-150: Schluessel ist jetzt (duty_code_idx, kunden_nr),
    nicht mehr duty_code_idx allein - siehe Schema-Kommentar oben).
    owner_type 'cbp' bedeutet "kein Kunde uebernimmt hier etwas" - das ist
    der Standardfall ohne gespeicherte Zeile, daher wird die Zeile dann
    geloescht statt gespeichert (keine toten 'cbp'-Zeilen je Kunde)."""
    if not (1 <= duty_code_idx <= len(TARIFF_DUTY_CODE_LABELS)):
        raise ValueError(f"Ungültiger duty_code_idx: {duty_code_idx}")
    kunden_nr = (kunden_nr or "").strip()
    if not kunden_nr:
        raise ValueError("Bitte einen Kunden auswählen.")
    if owner_type not in ("cbp", "kunde", "beide"):
        raise ValueError(f"Ungültige Übernahme-Art: {owner_type}")

    if owner_type == "cbp":
        conn.execute(
            "DELETE FROM tariff_cbp_kunde_config WHERE duty_code_idx = ? AND kunden_nr = ?",
            (duty_code_idx, kunden_nr))
    else:
        kundenname = (kundenname or "").strip()
        if not kundenname and kunden_nr.startswith("GRP"):
            row = conn.execute(
                "SELECT gruppenname FROM tariff_kunden_gruppe WHERE id = ?",
                (kunden_nr[3:],)).fetchone()
            kundenname = row[0] if row else ""
        if not kundenname:
            row = conn.execute(
                "SELECT sap_customer_name FROM tariff_db_import WHERE sap_customer_no = ? "
                "AND sap_customer_name IS NOT NULL AND sap_customer_name != '' LIMIT 1",
                (kunden_nr,)).fetchone()
            if not row:
                row = conn.execute(
                    "SELECT sap_customer_name FROM stammdaten_zuord_mat_kd WHERE kunden_nr = ? "
                    "AND sap_customer_name IS NOT NULL AND sap_customer_name != '' LIMIT 1",
                    (kunden_nr,)).fetchone()
            kundenname = row[0] if row else ""
        conn.execute(
            "INSERT OR REPLACE INTO tariff_cbp_kunde_config "
            "(duty_code_idx, kunden_nr, kundenname, owner_type, comment, updated_at) "
            "VALUES (?, ?, ?, ?, ?, ?)",
            (duty_code_idx, kunden_nr, kundenname, owner_type,
             (comment or "").strip(), datetime.utcnow().isoformat()))
    conn.commit()
    return {"ok": True, "duty_code_idx": duty_code_idx, "kunden_nr": kunden_nr}


# G-152 (2026-11-06, Nutzer-Wunsch): Verrechnungs-/Vollstaendigkeits-Report
# - zeigt je (Monat, Tarif-Code, Kunde) seit 01.01.2025, ob der bezahlte
# Zoll-Betrag bereits an CBP beantragt (abgeleitet aus claim_status in
# tariff_db_import) und/oder an den Kunden weiterverrechnet wurde (neu,
# siehe tariff_monatsabgleich), plus eine IFRS-Erloesabgrenzung fuer Faelle
# mit unterschriebenem Vertrag UND CBP-Portal-Zusage. Siehe Schema-
# Kommentar bei tariff_monatsabgleich oben.
TARIFF_MONATSABGLEICH_START = "2025/01"

# G-164: Sammel-"Kunde" fuer Betraege aus den Luecken-Quellen (entries/
# entry_lines, cbp_report_lines), denen sich (noch) kein SAP-Kunde zuordnen
# laesst - vom Nutzer bestaetigt ("trotzdem anzeigen, als Kunde unbekannt").
# Kein numerischer String und kein "GRP..."-Praefix, daher nicht mit einer
# echten Kundennummer oder einem Kundengruppen-Key verwechselbar.
UNBEKANNT_KUNDE_KEY = "UNBEKANNT"

# G-176 (2026-11-13, Nutzer-Wunsch "Transparenz verbessern"): der Sammel-
# Kunde UNBEKANNT_KUNDE_KEY wird nicht mehr undifferenziert fuer alle drei
# folgenden Faelle vergeben, sondern je nach GRUND, warum keine SAP-
# Kundenzuordnung moeglich war - siehe _scan_pdf_cbp_zellen(). Das macht in
# "Erstattung Kunden/CBP" auf einen Blick sichtbar, ob (a) der eigene
# CBP-Entry-PDF-Import schlicht keine Rechnungsreferenz enthielt, (b) eine
# Referenz vorhanden ist, die zugehoerige SAP-Rechnung aber (noch) nicht
# gebucht ist, oder (c) der Betrag aus dem offiziellen CBP-Report stammt,
# der strukturell gar kein Kundenfeld hat. UNBEKANNT_KUNDE_KEY selbst bleibt
# als Konstante erhalten (Abwaerts-Kompatibilitaet fuer bereits gespeicherte
# tariff_monatsabgleich-Zeilen, die sich noch auf den alten, undifferenzierten
# Schluessel beziehen - siehe _UNBEKANNT_LABELS unten) und wird fuer neu
# gescannte Zellen nicht mehr vergeben.
UNBEKANNT_KEY_NO_REF = "UNBEKANNT_NO_REF"
UNBEKANNT_KEY_NOT_IN_SAP = "UNBEKANNT_NOT_IN_SAP"
UNBEKANNT_KEY_CBP_REPORT = "UNBEKANNT_CBP_REPORT"

# G-205 (2026-11-19, Nutzer-Wunsch "Report ist falsch"): in tariff_db_import
# selbst (Monate bis 09/2026) steht bei manchen Zeilen trotz vorhandenem
# Material KEINE sap_customer_no - diese Zeilen wurden bisher in
# _scan_tariff_db_import_zellen() STILLSCHWEIGEND UEBERSPRUNGEN (weder als
# "Kunde unbekannt" noch sonst irgendwo gezaehlt - Bugfix, siehe dort).
# Eigener Schluessel, damit diese Luecke von den PDF-Entry-Luecken (oben)
# unterscheidbar bleibt.
UNBEKANNT_KEY_NO_SAP_KUNDE = "UNBEKANNT_NO_SAP_KUNDE"

_UNBEKANNT_LABELS = {
    UNBEKANNT_KUNDE_KEY: "Kunde unbekannt (Rechnung noch nicht in SAP)",
    UNBEKANNT_KEY_NO_REF: "Kunde unbekannt (keine Rechnungsreferenz im CBP-Entry)",
    UNBEKANNT_KEY_NOT_IN_SAP: "Kunde unbekannt (Rechnung noch nicht in SAP)",
    UNBEKANNT_KEY_CBP_REPORT: "Kunde unbekannt (offizieller CBP-Report, ohne Kundenbezug)",
    UNBEKANNT_KEY_NO_SAP_KUNDE: "Kunde unbekannt (keine Kundennummer im SAP-Datensatz)",
}


# G-205 (2026-11-19, Nutzer-Wunsch "anhand der verzollten Material kann man
# [...] an wem Kunde das gehoert zuordnen"): Material -> Kunde ueber die
# bereits bestehende Stammdaten-Zuordnung (stammdaten_zuord_mat_kd, siehe
# list_mat_kunde_zuordnung()) - genutzt als FALLBACK, wenn eine Zoll-Zeile
# selbst keine (oder keine eindeutige) SAP-Kundennummer traegt. Liefert nur
# dann einen Treffer, wenn ALLE Stammdaten-Eintraege fuer diese Material-Nr.
# auf DENSELBEN Kunden zeigen - bei mehrdeutigen Materialien (an mehrere
# Kunden geliefert) wird bewusst NICHT geraten."""
def _mat_to_kunde_fallback_map(conn):
    raw = {}
    for mat_no, kunden_nr, kundenname in conn.execute(
            "SELECT mat_no_sap, kunden_nr, sap_customer_name FROM stammdaten_zuord_mat_kd "
            "WHERE mat_no_sap IS NOT NULL AND mat_no_sap != '' "
            "AND kunden_nr IS NOT NULL AND kunden_nr != ''"):
        raw.setdefault(mat_no, set()).add((kunden_nr, kundenname or ""))
    out = {}
    for mat_no, pairs in raw.items():
        distinct_kunden = {p[0] for p in pairs}
        if len(distinct_kunden) == 1:
            kunden_nr, kundenname = next(iter(pairs))
            out[mat_no] = {"kunden_nr": kunden_nr, "kundenname": kundenname}
    return out


def _hts_digits(raw):
    """Normalisiert einen HTS-Code auf reine Ziffern, damit entry_lines.
    htsus_no ("9903.82.02", mit Punkten) und cbp_report_lines.
    hts_number_full ("99038202", ohne Punkte) sowie die in
    TARIFF_DUTY_CODE_LABELS codierten Praefixe vergleichbar sind."""
    return re.sub(r"\D", "", str(raw or ""))


def _parse_rate_fraction(rate_raw):
    """"25%" -> 0.25, "7.5%" -> 0.075, "FREE"/"..."/leer -> None."""
    m = re.match(r"^\s*([\d.]+)\s*%", str(rate_raw or ""))
    if not m:
        return None
    try:
        return float(m.group(1)) / 100.0
    except ValueError:
        return None


_HTS_LABEL_RATE_RE = re.compile(r"\(([\d.]+)%\)")


def _build_fixed_hts_idx_map():
    """Baut aus TARIFF_DUTY_CODE_LABELS eine Nachschlagetabelle
    hts_digits -> [(duty_code_idx, rate_fraction_oder_None), ...]. Die
    meisten der 39 Codes sind eindeutig; vier Praefixe kommen laut
    Kommentar bei TARIFF_DUTY_CODE_LABELS zweimal vor (9903.01.10,
    9903.01.24, 9903.05.39, 9903.81.90) und werden ueber den in Klammern
    angegebenen Prozentsatz unterschieden (siehe _parse_rate_fraction()).

    BUGFIX (2026-11-10, bei der Verifikation gegen echte Produktionsdaten
    gefunden): die 9903.xx.xx-Codes sind 6-stellige HTS-Nummern (Format
    xxxx.xx.xx), aber etliche andere Codes in der Liste (3926.90.9989,
    8409.91.5085, 8483.90.1050, 8708.99.6805 usw.) sind volle 10-stellige
    HTS-Nummern (Format xxxx.xx.xxxx) - eine Regex, die die letzte Gruppe
    auf genau 2 Ziffern begrenzt, schneidet dort die letzten beiden Ziffern
    ab und erzeugt einen falschen (zu kurzen) Schluessel, der dann nie zu
    den echten 10-stelligen Codes aus entry_lines/cbp_report_lines passt -
    die Betraege wuerden faelschlich als "neuer, unbekannter Code" einsortiert
    statt dem bereits vorhandenen festen Index zugeordnet. Die letzte Gruppe
    darf daher 2 ODER 4 Ziffern haben."""
    out = {}
    for idx, label in enumerate(TARIFF_DUTY_CODE_LABELS, start=1):
        m = re.match(r"^(\d{4}\.\d{2}\.\d{2,4})", label)
        if not m:
            continue
        digits = _hts_digits(m.group(1))
        rate_m = _HTS_LABEL_RATE_RE.search(label)
        rate = float(rate_m.group(1)) / 100.0 if rate_m else None
        out.setdefault(digits, []).append((idx, rate))
    return out


def _get_or_create_extra_duty_idx(conn, hts_digits, label_hint=""):
    """Liefert den (dauerhaften) duty_code_idx fuer einen HTS-Code, der
    nicht in den festen 39 TARIFF_DUTY_CODE_LABELS vorkommt - legt bei
    Bedarf einen neuen Eintrag in tariff_duty_code_extra an. idx = 39 + id,
    damit es nie mit einem der festen 1..39-Indizes kollidiert."""
    row = conn.execute(
        "SELECT id FROM tariff_duty_code_extra WHERE hts_digits = ?",
        (hts_digits,)).fetchone()
    if row:
        return len(TARIFF_DUTY_CODE_LABELS) + row[0]
    label = (label_hint or "").strip() or hts_digits
    cur = conn.execute(
        "INSERT INTO tariff_duty_code_extra (hts_digits, label, created_at) VALUES (?, ?, ?)",
        (hts_digits, label[:120], datetime.utcnow().isoformat()))
    conn.commit()
    return len(TARIFF_DUTY_CODE_LABELS) + cur.lastrowid


def get_duty_code_label(conn, idx):
    """Tarif-Bezeichnung zu einem duty_code_idx - entweder einer der 39
    festen Codes (TARIFF_DUTY_CODE_LABELS) oder ein per
    _get_or_create_extra_duty_idx() dynamisch vergebener (siehe
    tariff_duty_code_extra, G-164)."""
    if 1 <= idx <= len(TARIFF_DUTY_CODE_LABELS):
        return TARIFF_DUTY_CODE_LABELS[idx - 1]
    row = conn.execute(
        "SELECT label FROM tariff_duty_code_extra WHERE id = ?",
        (idx - len(TARIFF_DUTY_CODE_LABELS),)).fetchone()
    return row[0] if row else str(idx)


def _scan_pdf_cbp_zellen(conn, year_month_von=None, year_month_bis=None):
    """G-164 (2026-11-09, Nutzer-Wunsch "PDF-Import + CBP als Ergaenzen,
    nur Luecke schliessen"): liefert Zellen im selben Format wie
    _scan_tariff_db_import_zellen() ({(year_month, duty_code_idx,
    sap_customer_no): {"bezahlt","cbp_beantragt","cbp_bezahlt"}}), aber
    NUR fuer year_months, die in tariff_db_import fehlen (die eigentliche
    Luecke, aktuell ab 2026/10) - Monate, die tariff_db_import bereits
    abdeckt, bleiben davon komplett unberuehrt.

    Primaerquelle: eigene CBP-Entry-PDF-Importe (entries/entry_lines).
    HTS-Code -> duty_code_idx ueber _build_fixed_hts_idx_map() (bei
    Mehrfachtreffern per Rate aus entry_lines.htsus_rate disambiguiert)
    bzw. _get_or_create_extra_duty_idx() fuer neue, noch nicht bekannte
    Codes. Kunde ueber dieselbe bereits bestehende Verknuepfung wie im
    Prozess-Baum (G-90d/G-95): entry_lines.invoice_reference ==
    sales_data.vbeln (_norm_join_key()) -> sales_data.kunnr. Kein Treffer
    (haeufigster Fall fuer die juengsten Wochen, weil die SAP-Rechnung fuer
    eine ganz aktuelle Lieferung oft erst zeitversetzt angelegt wird - vom
    Nutzer bestaetigter Normalfall) -> Sammel-Kunde, G-176 aufgeschluesselt
    nach Grund: UNBEKANNT_KEY_NO_REF, wenn entry_lines.invoice_reference
    schon selbst leer ist (keine Referenz zum Verknuepfen vorhanden), sonst
    UNBEKANNT_KEY_NOT_IN_SAP, wenn eine Referenz vorhanden ist, aber
    (noch) keine passende sales_data.vbeln existiert.

    Ergaenzend (vom Nutzer bestaetigt, "CBP als Ergaenzen"): der offizielle
    CBP-Report (cbp_report_lines) - hat ein komplett anderes Entry-
    Nummernformat als die eigenen PDF-Entries (keine Ueberlappung) und
    kein gefuelltes claim_status-Feld, kann also nur zusaetzliche
    "bezahlt"-Betraege OHNE Kunden-/Claim-Zuordnung beisteuern - geht
    komplett in UNBEKANNT_KEY_CBP_REPORT (G-176; strukturell bedingt, nicht
    von der Rechnungslage abhaengig).

    cbp_beantragt/cbp_bezahlt sind fuer BEIDE Quellen immer 0.0 - weder
    entries/entry_lines noch cbp_report_lines haben derzeit ein befuelltes
    Claim-Status-Feld (cbp_report_lines.claim_status ist aktuell in jeder
    Zeile NULL; Stand 2026-11-09)."""
    von = year_month_von or TARIFF_MONATSABGLEICH_START
    existing_months = {r[0] for r in conn.execute(
        "SELECT DISTINCT year_month FROM tariff_db_import WHERE year_month IS NOT NULL")}

    def _in_range(ym):
        if not ym or len(ym) != 7:
            return False
        if ym < von:
            return False
        if year_month_bis and ym > year_month_bis:
            return False
        return ym not in existing_months

    cells = {}

    # G-205 (2026-11-19, Nutzer-Wunsch "anhand Entry-Nummer Material/
    # Lieferant feststellen"): jede Zelle sammelt zusaetzlich zu den
    # Betraegen die beteiligten Entry-Nummern/Lieferanten (als Mengen, fuer
    # die Anzeige im Report). Material ist aus entries/entry_lines und
    # cbp_report_lines strukturell NICHT verfuegbar (keine SAP-Material-
    # nummer in diesen Quellen) - nur Entry-Nummer (beide Quellen) und
    # Lieferant/Hersteller (nur cbp_report_lines.manufacturer_name) lassen
    # sich hier beisteuern.
    def _add(ym, idx, kunde, amount, entry_no=None, lieferant=None):
        if not amount:
            return
        key = (ym, idx, kunde)
        cell = cells.setdefault(key, {"bezahlt": 0.0, "cbp_beantragt": 0.0, "cbp_bezahlt": 0.0,
                                       "entries": set(), "materialien": set(), "lieferanten": set()})
        cell["bezahlt"] += amount
        if entry_no:
            cell["entries"].add(str(entry_no).strip())
        if lieferant:
            cell["lieferanten"].add(str(lieferant).strip())

    fixed_map = _build_fixed_hts_idx_map()

    # ─── sales_data: Rechnungsnummer -> Kunde, fuer die Entry-Lines-Verknuepfung ──
    vbeln_to_kunnr = {}
    for vbeln, kunnr in conn.execute("SELECT vbeln, kunnr FROM sales_data"):
        vkey = _norm_join_key(vbeln)
        if vkey and vkey not in vbeln_to_kunnr:
            vbeln_to_kunnr[vkey] = (kunnr or "").strip().lstrip("0") or (kunnr or "").strip()

    # ─── Primaerquelle: entries/entry_lines (eigene CBP-PDF-Importe) ───────
    rows = conn.execute(
        "SELECT el.htsus_no, el.duty_amount, el.htsus_rate, el.invoice_reference, e.entry_date, "
        "e.filer_code_entry_no "
        "FROM entry_lines el JOIN entries e ON e.id = el.entry_id "
        "WHERE el.htsus_no IS NOT NULL AND el.htsus_no NOT IN ('MPF', 'HMF') "
        "AND el.duty_amount IS NOT NULL AND el.duty_amount != '' "
        "AND (e.document_type IS NULL OR e.document_type != 'bill')").fetchall()
    for htsus_no, duty_amount, htsus_rate, invoice_reference, entry_date, filer_code_entry_no in rows:
        bucket = _entry_month_bucket(entry_date)
        ym = bucket.replace("-", "/") if bucket else None
        if not _in_range(ym):
            continue
        try:
            amount = float(duty_amount)
        except (TypeError, ValueError):
            continue
        digits = _hts_digits(htsus_no)
        if not digits:
            continue
        candidates = fixed_map.get(digits)
        if candidates:
            if len(candidates) == 1:
                idx = candidates[0][0]
            else:
                rate = _parse_rate_fraction(htsus_rate)
                match = next((c for c in candidates if rate is not None and c[1] is not None
                              and abs(c[1] - rate) < 0.001), None)
                idx = (match or candidates[0])[0]
        else:
            idx = _get_or_create_extra_duty_idx(conn, digits, htsus_no)
        vkey = _norm_join_key(invoice_reference)
        if not vkey:
            kunde = UNBEKANNT_KEY_NO_REF
        else:
            kunde = vbeln_to_kunnr.get(vkey) or UNBEKANNT_KEY_NOT_IN_SAP
        _add(ym, idx, kunde, amount, entry_no=filer_code_entry_no)

    # ─── Ergaenzung: offizieller CBP-Report (cbp_report_lines) ─────────────
    rows = conn.execute(
        "SELECT hts_number_full, line_tariff_duty_amount, entry_date, entry_summary_number, "
        "manufacturer_name FROM cbp_report_lines "
        "WHERE hts_number_full IS NOT NULL AND line_tariff_duty_amount IS NOT NULL "
        "AND line_tariff_duty_amount != 0").fetchall()
    for hts_number_full, amount, entry_date, entry_summary_number, manufacturer_name in rows:
        ym = str(entry_date or "")[:7].replace("-", "/")
        if not _in_range(ym):
            continue
        digits = _hts_digits(hts_number_full)
        if not digits:
            continue
        candidates = fixed_map.get(digits)
        if candidates:
            idx = candidates[0][0]  # cbp_report_lines hat kein Rate-Feld - erster Treffer
        else:
            idx = _get_or_create_extra_duty_idx(conn, digits, hts_number_full)
        _add(ym, idx, UNBEKANNT_KEY_CBP_REPORT, float(amount),
             entry_no=entry_summary_number, lieferant=manufacturer_name)

    return cells


def _scan_tariff_db_import_zellen(conn, year_month_von=None, year_month_bis=None):
    """Rohdaten je (year_month, duty_code_idx, sap_customer_no): Summe des
    bezahlten Betrags, Summe des Anteils mit gesetztem claim_status
    ("beantragt") und Summe des Anteils mit claim_status='Claim Payed'
    ("von CBP tatsaechlich erhalten"). Arbeitet auf Betrags-Basis je Tarif-
    Code - nicht auf claim_value/payment_amount, die pro ZEILE nur einmal
    gelten und sich bei mehreren Tarif-Codes in derselben Zeile nicht
    verlustfrei aufteilen lassen.

    G-205 (2026-11-19, Nutzer-Wunsch "Report ist falsch"): zwei Aenderungen
    gegenueber vorher:
    1. BUGFIX - Zeilen OHNE sap_customer_no wurden bisher komplett
       uebersprungen (continue), ihr bezahlter Betrag verschwand damit
       spurlos aus dem Report (auch aus "Bezahlt gesamt"!). Jetzt: zuerst
       Versuch ueber die Material-Kunde-Stammdaten-Zuordnung
       (_mat_to_kunde_fallback_map(), nur bei eindeutigem Material-Kunde-
       Bezug), sonst Sammel-Kunde UNBEKANNT_KEY_NO_SAP_KUNDE - der Betrag
       bleibt damit in jedem Fall sichtbar.
    2. Jede Zelle sammelt zusaetzlich die beteiligten Entry-Nummern,
       Material-Nummern und Lieferanten (als Mengen, fuer die Anzeige im
       Report - Nutzer-Wunsch "anhand Entry-Nummer Material/Lieferant
       feststellen")."""
    von = year_month_von or TARIFF_MONATSABGLEICH_START
    duty_cols = [f"duty_code_{i:02d}" for i in range(1, len(TARIFF_DUTY_CODE_LABELS) + 1)]
    sql = ("SELECT year_month, sap_customer_no, claim_status, entry_no, matno_sap, vendor_name, "
           + ", ".join(duty_cols) + " FROM tariff_db_import WHERE year_month >= ?")
    params = [von]
    if year_month_bis:
        sql += " AND year_month <= ?"
        params.append(year_month_bis)
    mat_fallback = _mat_to_kunde_fallback_map(conn)
    cells = {}
    for row in conn.execute(sql, params):
        year_month, cust_no, claim_status, entry_no, mat_no, vendor_name = row[0:6]
        if not year_month:
            continue
        cust_no = (cust_no or "").strip()
        if not cust_no:
            fallback = mat_fallback.get(mat_no) if mat_no else None
            cust_no = fallback["kunden_nr"] if fallback else UNBEKANNT_KEY_NO_SAP_KUNDE
        beantragt = bool(claim_status)
        bezahlt_claim = (claim_status == "Claim Payed")
        for i, amount in enumerate(row[6:], start=1):
            if not amount:
                continue
            key = (year_month, i, cust_no)
            cell = cells.setdefault(key, {"bezahlt": 0.0, "cbp_beantragt": 0.0, "cbp_bezahlt": 0.0,
                                           "entries": set(), "materialien": set(), "lieferanten": set()})
            cell["bezahlt"] += amount
            if beantragt:
                cell["cbp_beantragt"] += amount
            if bezahlt_claim:
                cell["cbp_bezahlt"] += amount
            if entry_no:
                cell["entries"].add(str(entry_no).strip())
            if mat_no:
                cell["materialien"].add(str(mat_no).strip())
            if vendor_name:
                cell["lieferanten"].add(str(vendor_name).strip())
    return cells


# G-206 (2026-11-19, Nutzer-Wunsch "6 konkrete Fragen beantworten": wer
# DARF/KANN wieviel von CBP bzw. von welchem Kunden erstattet bekommen):
# duty_code_idx -> Erstattungs-Konfiguration aus htsus_claim_config (HTS-
# Code-Ebene, Stammdaten/HTSUS-Konfiguration-Tab), ueber dieselbe HTS-
# Digits-Normalisierung verknuepft wie _build_fixed_hts_idx_map()/
# _get_or_create_extra_duty_idx(). Ersetzt die alte tariff_cbp_kunde_config
# (nur 7 Zeilen, ein einziger Kunde, nicht gepflegt - vom Nutzer bestaetigt)
# als Quelle fuer "CBP oder Kunde, und welche(r) Kunde(n)".
def _build_idx_to_erstattung_map(conn):
    idx_to_digits = {}
    for digits, candidates in _build_fixed_hts_idx_map().items():
        for idx, _rate in candidates:
            idx_to_digits[idx] = digits
    for extra_id, hts_digits in conn.execute("SELECT id, hts_digits FROM tariff_duty_code_extra"):
        idx_to_digits[len(TARIFF_DUTY_CODE_LABELS) + extra_id] = hts_digits

    by_digits = {}
    for htsus_no, erstattungsfaehig, erstattung_partei, kn_json, kname_json in conn.execute(
            "SELECT htsus_no, erstattungsfaehig, erstattung_partei, erstattung_kunden_nr, "
            "erstattung_kundenname FROM htsus_claim_config"):
        digits = _hts_digits(htsus_no)
        if not digits:
            continue
        by_digits[digits] = {
            "erstattungsfaehig": (erstattungsfaehig or "").strip().lower() == "ja",
            "erstattung_partei": (erstattung_partei or "cbp").strip().lower(),
            "erstattung_kunden": _parse_erstattung_kunden(
                {"erstattung_kunden_nr": kn_json, "erstattung_kundenname": kname_json}),
        }

    out = {}
    for idx, digits in idx_to_digits.items():
        if digits in by_digits:
            out[idx] = by_digits[digits]
    return out


# G-208 (2026-11-20, Nutzer-Entscheidung auf Rueckfrage "die zwei Reports
# sollen uebereinstimmen"): der Verrechnungs-Report wird auf dieselbe
# Datenquelle wie Report-Gesamt/Details-CBP umgestellt - cbp_report_lines
# (offizielle CBP-Entry-Summary-PDFs), NICHT mehr tariff_db_import (DB_
# Tariff.xlsx, einmaliger Excel-Import vom 2026-10-29). Live-Abgleich
# (2026-11-20) ergab: von 394 CBP-Entries, die in beiden Quellen vorkommen,
# stimmten nur 197 exakt ueberein - bei den uebrigen 192 wich
# tariff_db_import vom offiziellen CBP-Betrag um netto rund 1,6 Mio. EUR
# ab (Einzelfall gegengeprueft: Entry U5216563267, duty_code_39 = 21.112,00
# EUR war exakt das 10-fache eines danebenstehenden Werts - mutmasslicher
# Kommafehler beim Excel-Import). Zusaetzlich fehlten 759 CBP-Entries
# (1,89 Mio. EUR) komplett in tariff_db_import. _scan_tariff_db_import_
# zellen()/_scan_pdf_cbp_zellen() bleiben unten als Code stehen (nicht
# geloescht, G-205/G-164), werden aber ab jetzt nicht mehr aufgerufen.
#
# Dedup/Gruppierung IDENTISCH zu _report_gesamt_filtered_rows()/
# get_report_gesamt_monthly_summary() (MAX() je Betragsfeld ueber
# (entry_summary_number, entry_summary_line_number, tariff_ordinal_number)
# - je House-BOL-Dublette), damit die Zollbetrag-Summen hier und in
# Report-Gesamt fuer dieselben Zeilen GARANTIERT uebereinstimmen.
#
# Kunde-Zuordnung verwendet DIESELBE Material->Kunde-Kette wie Report-
# Gesamt (_report_gesamt_kunde_material_index() primaer, G-195 - vermeidet
# die Intercompany-Falle "Catensys selbst als Kunde"), mit Fallback auf den
# SD-Faktura-Treffer aus _report_gesamt_build_index() und zuletzt die
# eindeutige Material-Kunde-Zuordnung aus _mat_to_kunde_fallback_map()
# (G-205) - deutlich praeziser als die bisherige Pauschal-Zuordnung
# "Kunde unbekannt (nur CBP-Report)" fuer alle cbp_report_lines-Zeilen.
#
# CBP-Claim-Status (Nutzer-Entscheidung auf Rueckfrage, 2026-11-20):
# cbp_report_lines.claim_status "CAPE Accepted" = von CBP beantragt UND
# erhalten (analog zum bisherigen "Claim Payed" in tariff_db_import),
# "CAPE Rejected" = beantragt, aber abgelehnt (bleibt in "offen", da CBP
# nichts gezahlt hat), NULL/leer = nicht beantragt.
def _scan_cbp_report_lines_zellen(conn, year_month_von=None, year_month_bis=None):
    """Rohdaten je (year_month, duty_code_idx, kunden_nr): Summe des
    bezahlten (CBP-)Zollbetrags, Summe des bei CBP beantragten Anteils und
    Summe des von CBP tatsaechlich erhaltenen Anteils - direkt aus
    cbp_report_lines, siehe Modul-Kommentar oben."""
    von = year_month_von or TARIFF_MONATSABGLEICH_START
    fixed_map = _build_fixed_hts_idx_map()

    index = _report_gesamt_build_index(conn)
    sales_material_index = _report_gesamt_sales_material_index(conn)
    kunde_material_index = _report_gesamt_kunde_material_index(conn)
    mat_fallback = _mat_to_kunde_fallback_map(conn)
    # G-219: validierte PDF-Zollbetraege (pro Entry+HTS, siehe Kommentar bei
    # _build_pdf_duty_hts_index()) korrigieren/ergaenzen cbp_report_lines,
    # wo verfuegbar.
    pdf_hts_index, pdf_hts_display = _build_pdf_duty_hts_index(conn)

    cbp_cols = ["entry_summary_number", "entry_summary_line_number", "tariff_ordinal_number",
                "entry_date", "hts_number_full", "line_tariff_duty_amount", "claim_status",
                "manufacturer_name", "liquidation_status", "liquidation_date"]
    raw_rows = conn.execute(f"SELECT {', '.join(cbp_cols)} FROM cbp_report_lines").fetchall()
    rows = [dict(zip(cbp_cols, r)) for r in raw_rows]
    _apply_pdf_duty_rebuild(rows, pdf_hts_index, pdf_hts_display)

    # Dedup identisch zu _report_gesamt_filtered_rows() - mehrere
    # identische Haus-BOL-Dubletten je (Entry-Nr., Zeile, Ordinal) ->
    # MAX() je Betragsfeld, fruehestes Datum. Claim-Status/HTS/Hersteller
    # werden von derselben (jeweils fuehrenden) Dublette uebernommen wie
    # der Betrag, damit sie zueinander passen.
    dedup = {}
    for row in rows:
        entry_no = row["entry_summary_number"]
        line_no = row["entry_summary_line_number"]
        ordinal = row["tariff_ordinal_number"]
        entry_date = row["entry_date"]
        hts = row["hts_number_full"]
        duty = row["line_tariff_duty_amount"]
        claim_status = row["claim_status"]
        mfr_name = row["manufacturer_name"]
        liq_status = row["liquidation_status"]
        liq_date = row["liquidation_date"]
        key = (entry_no, line_no, ordinal)
        d = dedup.get(key)
        if d is None:
            dedup[key] = {"entry_date": entry_date or "", "hts": hts, "duty": duty or 0.0,
                          "claim_status": claim_status, "manufacturer_name": mfr_name,
                          "liquidation_status": liq_status, "liquidation_date": liq_date}
        else:
            if entry_date and (not d["entry_date"] or entry_date < d["entry_date"]):
                d["entry_date"] = entry_date
            if (duty or 0.0) > d["duty"]:
                d["duty"] = duty or 0.0
                d["claim_status"] = claim_status
                d["hts"] = hts
                d["manufacturer_name"] = mfr_name
                d["liquidation_status"] = liq_status
                d["liquidation_date"] = liq_date

    cells = {}
    for (entry_no, line_no, ordinal), d in dedup.items():
        amount = d["duty"]
        if not amount:
            continue
        ym = str(d["entry_date"] or "")[:7].replace("-", "/")
        if not ym or len(ym) != 7:
            continue
        if ym < von:
            continue
        if year_month_bis and ym > year_month_bis:
            continue
        digits = _hts_digits(d["hts"])
        if not digits:
            continue
        candidates = fixed_map.get(digits)
        idx = candidates[0][0] if candidates else _get_or_create_extra_duty_idx(conn, digits, d["hts"])

        bare = _entry_no_bare(entry_no)
        hit = index.get(bare) if bare else None
        sd_hit = sales_material_index.get((bare, digits)) if bare and digits else None
        effective_mats = (hit["materialien"] if hit and hit.get("materialien") else None)             or (sd_hit["materialien"] if sd_hit else None) or {}

        # G-225 (2026-11-24, Schritt 1/2 des Nutzer-Funds "kleiner Kunde
        # zeigt grosse Zollbetraege"): eine Entry-Zeile kann Material
        # MEHRERER echter Kunden auflisten (konsolidierte Dachser-Sendung,
        # mehrere Kunden auf einem Master-BOL/Entry). Bisher gewann hier
        # einfach der bei der Dict-/Set-Iteration "erste" Treffer - dessen
        # Reihenfolge von Python's pro-Prozess-Hash abhing und damit bei
        # jedem Orchestrator-Neustart einen ANDEREN Kunden den GESAMTEN
        # Zollbetrag der Zeile zuordnen konnte (bestaetigtes Beispiel: Entry
        # U5216570957/U5216572516, Anderson Pack. und Mercury Marine
        # tauschten 126.613,00/55.640,50 zwischen Prozess-Laeufen). Sammelt
        # jetzt ALLE Kandidaten je Stufe und waehlt deterministisch per
        # sortierter Kundennummer - macht das Ergebnis reproduzierbar, LOEST
        # ABER NOCH NICHT die fachliche Frage, wie der Betrag bei mehreren
        # beteiligten Kunden korrekt aufzuteilen waere (Schritt 2, mit dem
        # Nutzer noch zu klaeren - aktuell bekommt weiterhin nur EIN Kunde
        # den vollen Betrag, nur eben immer konsistent derselbe).
        kunden_nr = kundenname = None
        mat_candidates = {}
        for mat_code in effective_mats:
            k = kunde_material_index.get(mat_code)
            if k and k[0]:
                mat_candidates[k[0]] = k[1]
        if mat_candidates:
            kunden_nr = sorted(mat_candidates)[0]
            kundenname = mat_candidates[kunden_nr]
        if not kunden_nr and hit and hit.get("kunden"):
            hit_candidates = {knr: kname for knr, kname in hit["kunden"].items()
                               if knr and "catensys" not in (kname or "").lower()}
            if hit_candidates:
                kunden_nr = sorted(hit_candidates)[0]
                kundenname = hit_candidates[kunden_nr]
        if not kunden_nr:
            fb_candidates = {}
            for mat_code in effective_mats:
                fb = mat_fallback.get(mat_code)
                if fb and fb.get("kunden_nr"):
                    fb_candidates[fb["kunden_nr"]] = fb["kundenname"]
            if fb_candidates:
                kunden_nr = sorted(fb_candidates)[0]
                kundenname = fb_candidates[kunden_nr]
        if not kunden_nr:
            kunden_nr = UNBEKANNT_KEY_CBP_REPORT

        beantragt = bool(d["claim_status"])
        bezahlt_claim = (d["claim_status"] == "CAPE Accepted")

        key2 = (ym, idx, kunden_nr)
        cell = cells.setdefault(key2, {"bezahlt": 0.0, "cbp_beantragt": 0.0, "cbp_bezahlt": 0.0,
                                        "entries": set(), "materialien": set(), "lieferanten": set(),
                                        "liquidation_status": set(), "liquidation_date": set()})
        cell["bezahlt"] += amount
        if beantragt:
            cell["cbp_beantragt"] += amount
        if bezahlt_claim:
            cell["cbp_bezahlt"] += amount
        if entry_no:
            cell["entries"].add(str(entry_no).strip())
        for mat_code in effective_mats:
            if mat_code:
                cell["materialien"].add(str(mat_code).strip())
        lieferant = next(iter(hit["lieferanten"].values()), None) if hit and hit.get("lieferanten") else None
        if not lieferant and d["manufacturer_name"]:
            lieferant = d["manufacturer_name"]
        if lieferant:
            cell["lieferanten"].add(str(lieferant).strip())
        # G-211 (2026-11-20, Nutzer-Wunsch "Liquidation Status/Date auch im
        # Verrechnungs-Report"): eine Report-Zeile fasst i.d.R. mehrere
        # CBP-Positionen zusammen (siehe key2 oben) - Liquidation Status/
        # Date sind Positions-, nicht Zellen-Attribute, koennen also je
        # zusammengefasster Zeile mehrere unterschiedliche Werte haben.
        # Gleiche Loesung wie bei materialien/lieferanten/entries: als Set
        # sammeln, im Frontend wie die anderen Listen-Spalten kompakt
        # dargestellt (joinListShort()).
        if d["liquidation_status"]:
            cell["liquidation_status"].add(str(d["liquidation_status"]).strip())
        if d["liquidation_date"]:
            cell["liquidation_date"].add(str(d["liquidation_date"]).strip())

    return cells


def get_monatsabgleich_report(conn, kunden_nr=None, year_month_von=None, year_month_bis=None, nur_offen=False):
    """Verrechnungs-/Vollstaendigkeits-Report: eine Zeile je (Monat, Tarif-
    Code, Kunde) mit bezahltem Betrag, abgeleitetem CBP-Antragsstatus,
    gespeicherter Kunden-Verrechnung, IFRS-Erloesabgrenzung und einem
    Gesamtstatus (offen/teilweise/vollstaendig). kunden_nr darf ein echter
    Kunde oder ein Gruppen-Key "GRP<id>" sein (G-151) - Kundengruppen
    werden automatisch zusammengefasst. Liefert {"rows": [...], "summary": {...}}.

    G-208 (2026-11-20): Datenquelle ist cbp_report_lines (siehe
    _scan_cbp_report_lines_zellen()) - ersetzt die fruehere Kombination aus
    tariff_db_import (G-164/G-205) und der PDF-Luecken-Fuellung."""
    # G-208: cbp_report_lines ist jetzt die alleinige Quelle (siehe
    # Modul-Kommentar bei _scan_cbp_report_lines_zellen()) - ersetzt die
    # bisherige Kombination aus _scan_tariff_db_import_zellen() (DB_
    # Tariff.xlsx) und _scan_pdf_cbp_zellen() (Luecken-Fuellung).
    cells_raw = _scan_cbp_report_lines_zellen(conn, year_month_von, year_month_bis)

    member_to_key, by_key = _load_kundengruppen(conn)

    # G-206: ersetzt den alten owner_lookup (tariff_cbp_kunde_config) -
    # siehe _build_idx_to_erstattung_map().
    erstattung_map = _build_idx_to_erstattung_map(conn)

    abgleich_lookup = {}
    for row in conn.execute(
            "SELECT year_month, duty_code_idx, kunden_nr, kunde_status, kunde_betrag, kunde_datum, "
            "vertrag_unterschrieben, vertrag_datum, cbp_portal_zusage, cbp_zusage_betrag, "
            "cbp_zusage_datum, comment, updated_at FROM tariff_monatsabgleich"):
        abgleich_lookup[(row[0], row[1], row[2])] = {
            "kunde_status": row[3], "kunde_betrag": row[4], "kunde_datum": row[5],
            "vertrag_unterschrieben": bool(row[6]), "vertrag_datum": row[7],
            "cbp_portal_zusage": bool(row[8]), "cbp_zusage_betrag": row[9],
            "cbp_zusage_datum": row[10], "comment": row[11], "updated_at": row[12],
        }

    namen = {k["kunden_nr"]: k["kundenname"] for k in _list_all_raw_kunden(conn)}

    # Rohzellen auf Kundengruppen zusammenfassen (kunden_nr -> group_key,
    # falls Mitglied einer Gruppe - G-151).
    merged = {}
    for (ym, idx, cust_no), vals in cells_raw.items():
        key = member_to_key.get(cust_no, cust_no)
        mk = (ym, idx, key)
        bucket = merged.setdefault(mk, {"bezahlt": 0.0, "cbp_beantragt": 0.0, "cbp_bezahlt": 0.0,
                                         "entries": set(), "materialien": set(), "lieferanten": set(),
                                         "liquidation_status": set(), "liquidation_date": set()})
        bucket["bezahlt"] += vals["bezahlt"]
        bucket["cbp_beantragt"] += vals["cbp_beantragt"]
        bucket["cbp_bezahlt"] += vals["cbp_bezahlt"]
        bucket["entries"] |= vals.get("entries") or set()
        bucket["materialien"] |= vals.get("materialien") or set()
        bucket["lieferanten"] |= vals.get("lieferanten") or set()
        bucket["liquidation_status"] |= vals.get("liquidation_status") or set()
        bucket["liquidation_date"] |= vals.get("liquidation_date") or set()

    out = []
    sum_bezahlt = sum_offen = sum_ifrs = 0.0
    counts = {"offen": 0, "teilweise": 0, "vollstaendig": 0,
              "nicht_erstattungsfaehig": 0, "nicht_konfiguriert": 0}
    for (ym, idx, k_nr), vals in merged.items():
        if kunden_nr and k_nr != kunden_nr:
            continue
        bezahlt = round(vals["bezahlt"], 2)
        if not bezahlt:
            continue
        ab = abgleich_lookup.get((ym, idx, k_nr), {})
        kunde_status = ab.get("kunde_status") or "offen"
        kunde_betrag = ab.get("kunde_betrag") or 0.0

        # G-206 (2026-11-19, Nutzer-Wunsch "6 konkrete Fragen beantworten"):
        # wer DARF erstatten (CBP oder Kunde, und welche(r) Kunde(n)) kommt
        # jetzt aus der HTSUS-Konfiguration (erstattung_map), nicht mehr
        # aus der alten tariff_cbp_kunde_config. cfg is None bedeutet: der
        # HTS-Code ist (noch) gar nicht in der HTSUS-Konfiguration erfasst
        # (z. B. ein ganz neuer, dynamisch vergebener Code) - eigener
        # Status "nicht_konfiguriert", damit das als Luecke auffaellt statt
        # stillschweigend als "cbp" angenommen zu werden.
        cfg = erstattung_map.get(idx)
        erstattungsfaehig = cfg["erstattungsfaehig"] if cfg else None
        erstattung_partei = cfg["erstattung_partei"] if cfg else "cbp"
        erstattung_kunden = cfg["erstattung_kunden"] if cfg else []
        kunde_in_konfiguration = any(k["kunden_nr"] == k_nr for k in erstattung_kunden)

        cbp_recovered = vals["cbp_beantragt"] if erstattung_partei == "cbp" else 0.0
        # Kunden-Erstattung zaehlt nur, wenn DIESER Kunde auch tatsaechlich
        # in der konfigurierten Kundenliste fuer diesen HTS-Code steht -
        # sonst waere "bereits erstattet" irrefuehrend (Kunde/HTS-Code
        # passen dann nicht zusammen, siehe "kunde_in_konfiguration" unten).
        kunde_recovered = kunde_betrag if (
            erstattung_partei == "kunde" and kunde_in_konfiguration
            and kunde_status in ("beantragt", "verrechnet")) else 0.0
        recovered = min(bezahlt, round(cbp_recovered + kunde_recovered, 2))

        if cfg is None:
            status_gesamt = "nicht_konfiguriert"
            offen_betrag = round(max(0.0, bezahlt - recovered), 2)
        elif erstattungsfaehig is False:
            # Laut HTSUS-Konfiguration generell nicht erstattungsfaehig -
            # das ist keine "Luecke", sondern endgueltig nicht erstattbarer
            # Zoll (Frage 4/5 betreffen das bewusst NICHT).
            status_gesamt = "nicht_erstattungsfaehig"
            offen_betrag = 0.0
        else:
            offen_betrag = round(max(0.0, bezahlt - recovered), 2)
            if offen_betrag <= 0.01:
                status_gesamt = "vollstaendig"
            elif recovered > 0:
                status_gesamt = "teilweise"
            else:
                status_gesamt = "offen"
        counts[status_gesamt] += 1

        vertrag = ab.get("vertrag_unterschrieben", False)
        zusage = ab.get("cbp_portal_zusage", False)
        ifrs_basis = ab.get("cbp_zusage_betrag") or bezahlt
        ifrs_accrual = 0.0
        if vertrag and zusage:
            # Erloesabgrenzung = zugesagter/bezahlter Betrag minus das, was
            # von CBP bereits TATSAECHLICH eingegangen ist (claim_status =
            # 'Claim Payed') - der noch nicht realisierte, aber durch
            # Vertrag + CBP-Zusage abgesicherte Teil.
            ifrs_accrual = round(max(0.0, min(ifrs_basis, bezahlt) - vals["cbp_bezahlt"]), 2)

        sum_bezahlt += bezahlt
        sum_offen += offen_betrag
        sum_ifrs += ifrs_accrual

        # G-206: "nur offene/teilweise Posten" filtert jetzt konsequent auf
        # genau diese zwei Status - vollstaendig ERLEDIGT ebenso raus wie
        # nicht_erstattungsfaehig (nie erstattbar) und nicht_konfiguriert
        # (kein Status zum Thema "offen"/"teilweise").
        if nur_offen and status_gesamt not in ("offen", "teilweise"):
            continue

        out.append({
            "year_month": ym,
            "duty_code_idx": idx,
            "label": get_duty_code_label(conn, idx),
            "kunden_nr": k_nr,
            "kundenname": (by_key.get(k_nr) or {}).get("gruppenname") or namen.get(k_nr)
            or _UNBEKANNT_LABELS.get(k_nr, ""),
            # G-206: ersetzt "owner_type" (alte tariff_cbp_kunde_config) -
            # erstattung_partei/erstattungsfaehig/erstattung_kunden kommen
            # jetzt aus der HTSUS-Konfiguration (Frage 2+3+5).
            "erstattung_partei": erstattung_partei,
            "erstattungsfaehig": erstattungsfaehig,
            "erstattung_kunden": erstattung_kunden,
            "kunde_in_konfiguration": kunde_in_konfiguration,
            "bezahlt": bezahlt,
            # G-205 (2026-11-19, Nutzer-Wunsch "anhand Entry-Nummer Material
            # und Lieferant feststellen"): je Report-Zeile (Monat+Tarif+
            # Kunde) alle beteiligten Entry-Nummern/Materialien/Lieferanten,
            # sortiert, auf 12 Eintraege gedeckelt (Anzeige im Frontend).
            "entry_nummern": sorted(vals["entries"])[:12],
            "materialien": sorted(vals["materialien"])[:12],
            "lieferanten": sorted(vals["lieferanten"])[:12],
            # G-211 (2026-11-20, Nutzer-Wunsch "Liquidation Status/Date auch
            # im Verrechnungs-Report"): wie materialien/lieferanten oben -
            # ggf. mehrere unterschiedliche Werte je zusammengefasster Zeile.
            "liquidation_status": sorted(vals["liquidation_status"])[:12],
            "liquidation_date": sorted(vals["liquidation_date"])[:12],
            "cbp_beantragt_betrag": round(vals["cbp_beantragt"], 2),
            "cbp_bezahlt_betrag": round(vals["cbp_bezahlt"], 2),
            "kunde_status": kunde_status,
            "kunde_betrag": kunde_betrag,
            "kunde_datum": ab.get("kunde_datum") or "",
            "vertrag_unterschrieben": vertrag,
            "vertrag_datum": ab.get("vertrag_datum") or "",
            "cbp_portal_zusage": zusage,
            "cbp_zusage_betrag": ab.get("cbp_zusage_betrag") or 0.0,
            "cbp_zusage_datum": ab.get("cbp_zusage_datum") or "",
            "ifrs_accrual_betrag": ifrs_accrual,
            "offen_betrag": offen_betrag,
            "status_gesamt": status_gesamt,
            "comment": ab.get("comment") or "",
            "updated_at": ab.get("updated_at") or "",
        })

    # Innerhalb eines Monats alphabetisch nach Kunde + Tarif sortieren,
    # dann (stabil) die Monate selbst absteigend (neuester zuerst).
    out.sort(key=lambda r: ((r["kundenname"] or r["kunden_nr"]).upper(), r["duty_code_idx"]))
    out.sort(key=lambda r: r["year_month"], reverse=True)

    summary = {
        "bezahlt_gesamt": round(sum_bezahlt, 2),
        "offen_gesamt": round(sum_offen, 2),
        "ifrs_accrual_gesamt": round(sum_ifrs, 2),
        "anzahl_offen": counts["offen"],
        "anzahl_teilweise": counts["teilweise"],
        "anzahl_vollstaendig": counts["vollstaendig"],
        "anzahl_nicht_erstattungsfaehig": counts["nicht_erstattungsfaehig"],
        "anzahl_nicht_konfiguriert": counts["nicht_konfiguriert"],
    }
    return {"rows": out, "summary": summary}


def save_monatsabgleich(conn, year_month, duty_code_idx, kunden_nr, kunde_status="offen",
                         kunde_betrag=None, kunde_datum="", vertrag_unterschrieben=False,
                         vertrag_datum="", cbp_portal_zusage=False, cbp_zusage_betrag=None,
                         cbp_zusage_datum="", comment=""):
    """Speichert/aktualisiert EINE Zeile des Verrechnungs-/IFRS-Abgleichs
    fuer (Monat, Tarif-Code, Kunde) - siehe Schema-Kommentar bei
    tariff_monatsabgleich oben (INSERT OR REPLACE ueber den UNIQUE-
    Constraint (year_month, duty_code_idx, kunden_nr))."""
    year_month = (year_month or "").strip()
    if not year_month:
        raise ValueError("Bitte einen Monat angeben.")
    if not (1 <= duty_code_idx <= len(TARIFF_DUTY_CODE_LABELS)):
        raise ValueError(f"Ungültiger duty_code_idx: {duty_code_idx}")
    kunden_nr = (kunden_nr or "").strip()
    if not kunden_nr:
        raise ValueError("Bitte einen Kunden auswählen.")
    if kunde_status not in ("offen", "beantragt", "verrechnet"):
        raise ValueError(f"Ungültiger Kunden-Status: {kunde_status}")
    conn.execute(
        "INSERT OR REPLACE INTO tariff_monatsabgleich "
        "(year_month, duty_code_idx, kunden_nr, kunde_status, kunde_betrag, kunde_datum, "
        "vertrag_unterschrieben, vertrag_datum, cbp_portal_zusage, cbp_zusage_betrag, "
        "cbp_zusage_datum, comment, updated_at) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?)",
        (year_month, duty_code_idx, kunden_nr, kunde_status,
         kunde_betrag if kunde_betrag is not None else None,
         (kunde_datum or "").strip() or None,
         1 if vertrag_unterschrieben else 0,
         (vertrag_datum or "").strip() or None,
         1 if cbp_portal_zusage else 0,
         cbp_zusage_betrag if cbp_zusage_betrag is not None else None,
         (cbp_zusage_datum or "").strip() or None,
         (comment or "").strip(), datetime.utcnow().isoformat()))
    conn.commit()
    return {"ok": True, "year_month": year_month, "duty_code_idx": duty_code_idx, "kunden_nr": kunden_nr}


def list_tariff_report(conn, limit=100, offset=0, search=""):
    """Monatliche Tariff-Report-Historie (Zoll-/Steuer-Aufschluesselung je
    Entry+HTS-Code+Kunde) - grosse Tabelle, daher mit Paginierung."""
    if search:
        like = f"%{search}%"
        cur = conn.execute(
            "SELECT * FROM stammdaten_db_tariff WHERE entry_no_new LIKE ? "
            "OR sap_customer_name LIKE ? OR sap_customer_no LIKE ? OR vendor_name LIKE ? "
            "OR mat_no_sap LIKE ? ORDER BY id DESC LIMIT ? OFFSET ?",
            (like, like, like, like, like, limit, offset))
    else:
        cur = conn.execute(
            "SELECT * FROM stammdaten_db_tariff ORDER BY id DESC LIMIT ? OFFSET ?",
            (limit, offset))
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


def count_tariff_report(conn, search=""):
    if search:
        like = f"%{search}%"
        cur = conn.execute(
            "SELECT COUNT(*) FROM stammdaten_db_tariff WHERE entry_no_new LIKE ? "
            "OR sap_customer_name LIKE ? OR sap_customer_no LIKE ? OR vendor_name LIKE ? "
            "OR mat_no_sap LIKE ?", (like, like, like, like, like))
    else:
        cur = conn.execute("SELECT COUNT(*) FROM stammdaten_db_tariff")
    return cur.fetchone()[0]


# G-24 (2026-10-09): Diagnose-Hilfsfunktion - gibt den aktuellen OCR-
# Verfuegbarkeitsstatus zurueck (Tesseract-Binary gefunden/aufrufbar,
# PyMuPDF/pdf2image fuer die PDF->Bild-Rasterisierung). Wird vom Endpoint
# GET /us-tariff/ocr-status verwendet, damit sich ohne Server-Neustart und
# ohne Zugriff auf den Windows-Rechner pruefen laesst, ob Bild-PDFs ueber-
# haupt per OCR gelesen werden koennen.
def get_ocr_status():
    return {
        "ocr_available": _OCR_AVAILABLE,
        "tesseract_ok": _TESS_OK,
        "pdf2image_ok": _PDF2IMG_OK,
        "pymupdf_ok": _FITZ_OK,
        "error": _OCR_ERR or None,
    }


def migrate_legacy_stammdaten(conn, legacy_db_path):
    """Einmaliger Datenimport der Stammdaten/Konfiguration aus der alten
    Desktop-App-Datenbank (cbp7501.db unter C:\DEV\Tariff-Database) in die
    Datenbank dieses Moduls. Ersetzt bestehende Zeilen (idempotent, kann
    gefahrlos erneut ausgefuehrt werden). Gibt ein Dict mit der Anzahl
    uebernommener Zeilen je Tabelle zurueck.

    G-55 (2026-10-16): wirft jetzt FileNotFoundError mit klarer Meldung,
    wenn legacy_db_path nicht existiert (z.B. C:\DEV\Tariff-Database nicht
    verbunden) - vorher waere ATTACH DATABASE mit einer kryptischen SQLite-
    Fehlermeldung gescheitert bzw. haette (im schlimmsten Fall) stillschweigend
    eine NEUE leere Datei unter diesem Pfad angelegt."""
    if not os.path.isfile(legacy_db_path):
        raise FileNotFoundError(
            f"Alte Desktop-App-Datenbank nicht gefunden: {legacy_db_path}")
    conn.execute("ATTACH DATABASE ? AS legacy", (legacy_db_path,))
    try:
        result = {}

        conn.execute("DELETE FROM htsus_claim_config")
        conn.execute(
            "INSERT INTO htsus_claim_config "
            "(htsus_no, htsus_rate, erstattungsfaehig, comment_1, comment_2, comment_3) "
            "SELECT htsus_no, htsus_rate, erstattungsfaehig, comment_1, comment_2, comment_3 "
            "FROM legacy.htsus_claim_config")
        result["htsus_claim_config"] = conn.execute(
            "SELECT COUNT(*) FROM htsus_claim_config").fetchone()[0]

        conn.execute("DELETE FROM stammdaten_zuord_mat_kd")
        conn.execute(
            "INSERT INTO stammdaten_zuord_mat_kd "
            "(mat_no_sap, material_cat_sap, kunden_nr, sap_customer_name) "
            "SELECT mat_no_sap, material_cat_sap, kunden_nr, sap_customer_name "
            "FROM legacy.stammdaten_zuord_mat_kd")
        result["stammdaten_zuord_mat_kd"] = conn.execute(
            "SELECT COUNT(*) FROM stammdaten_zuord_mat_kd").fetchone()[0]

        conn.execute("DELETE FROM claim_kunde_settings")
        conn.execute(
            "INSERT INTO claim_kunde_settings (key, value) "
            "SELECT key, value FROM legacy.claim_kunde_settings")
        result["claim_kunde_settings"] = conn.execute(
            "SELECT COUNT(*) FROM claim_kunde_settings").fetchone()[0]

        legacy_cols = [r[1] for r in conn.execute("PRAGMA legacy.table_info(stammdaten_db_tariff)")]
        local_cols = [r[1] for r in conn.execute("PRAGMA table_info(stammdaten_db_tariff)")
                      if r[1] != "id"]
        common_cols = [c for c in local_cols if c in legacy_cols]
        col_list = ", ".join(common_cols)
        conn.execute("DELETE FROM stammdaten_db_tariff")
        conn.execute(
            f"INSERT INTO stammdaten_db_tariff ({col_list}) "
            f"SELECT {col_list} FROM legacy.stammdaten_db_tariff")
        result["stammdaten_db_tariff"] = conn.execute(
            "SELECT COUNT(*) FROM stammdaten_db_tariff").fetchone()[0]

        conn.commit()
        result["migrated_at"] = datetime.utcnow().isoformat()
        return result
    finally:
        conn.execute("DETACH DATABASE legacy")


# G-22 (2026-10-09): Nutzer-Wunsch - der Kundenstamm (Material-Kunde-
# Zuordnung) wird in der Praxis manuell in einer laufend gepflegten Excel-
# Arbeitstabelle eingetragen (z.B. "DB-Data.xlsx", Tabellenblatt mit Jahres-
# /Entry-/HTS-Zeilen UND den Spalten "MatNo.Sap"/"SAP Customer No" je Zeile -
# dieselbe Struktur wie stammdaten_db_tariff, nur aktueller/umfangreicher als
# die beim Erstimport uebernommene alte SQLite-DB). Diese Funktion ist der
# erste Baustein einer allgemeinen "Stammdaten aus Excel importieren"-Logik:
# Spalten werden anhand ihres NAMENS erkannt (nicht der Position), damit ein
# spaeterer Re-Upload auch bei verschobenen/ergaenzten Spalten funktioniert.
# Gefundene (Material, Material-Kategorie, Kunden-Nr., Kundenname)-
# Kombinationen werden zu stammdaten_zuord_mat_kd HINZUGEFUEGT, nicht
# ersetzt - ein wiederholter Upload (auch derselben Datei) legt daher keine
# Duplikate an und loescht auch nichts, was aus einer anderen Quelle
# (z.B. der alten Desktop-App) bereits vorhanden war.
def import_mat_kunde_from_excel(conn, xlsx_bytes, sheet_name=None, max_header_scan_rows=5):
    """Leitet die Material-Kunde-Zuordnung (Kundenstamm) aus einer
    hochgeladenen Excel-Datei ab und ergaenzt stammdaten_zuord_mat_kd um
    neue, bisher nicht vorhandene Kombinationen.

    Sucht die Kopfzeile in den ersten `max_header_scan_rows` Zeilen (muss
    mindestens eine Spalte fuer Material-Nr. und eine fuer Kunden-Nr.
    enthalten, Spaltennamen z.B. "MatNo.Sap"/"SAP Customer No" - erkannt
    anhand des (alphanumerisch normalisierten) Spaltennamens, nicht der
    Position). Zeilen ohne Material-Nr. ODER ohne Kunden-Nr. werden
    uebersprungen (das sind reine Bewegungsdaten-Zeilen ohne Kundenzuordnung).

    Gibt ein Diagnose-Dict zurueck (rows_total, rows_with_mat_and_customer,
    distinct_pairs_found, distinct_pairs_already_present, distinct_pairs_new)."""
    import io as _io
    import openpyxl as _openpyxl

    def _norm(s):
        return re.sub(r"[^a-z0-9]", "", str(s or "").lower())

    FIELD_ALIASES = {
        "mat_no_sap":        ["matnosap", "materialno", "sapmaterialno", "matno"],
        "material_cat_sap":  ["materialcatsap", "materialcategory", "materialkategorie"],
        "kunden_nr":         ["sapcustomerno", "customerno", "kundennr", "kundenno"],
        "sap_customer_name": ["sapcustomername", "customername", "kundenname"],
    }

    wb = _openpyxl.load_workbook(_io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]

    header_row_idx = None
    col_map = {}
    for row_idx, row in enumerate(
        ws.iter_rows(min_row=1, max_row=max_header_scan_rows, values_only=True), start=1
    ):
        candidate_map = {}
        for col_idx, val in enumerate(row or ()):
            if not val:
                continue
            norm_val = _norm(val)
            for field, aliases in FIELD_ALIASES.items():
                if field in candidate_map:
                    continue
                if norm_val in aliases:
                    candidate_map[field] = col_idx
        if "mat_no_sap" in candidate_map and "kunden_nr" in candidate_map:
            header_row_idx = row_idx
            col_map = candidate_map
            break

    if header_row_idx is None:
        raise ValueError(
            "Konnte die benoetigten Spalten (Material-Nr., Kunden-Nr.) in den "
            f"ersten {max_header_scan_rows} Zeilen des Tabellenblatts nicht "
            "finden. Erwartete Spaltennamen z.B. 'MatNo.Sap' und "
            "'SAP Customer No'."
        )

    idx_mat       = col_map["mat_no_sap"]
    idx_matcat    = col_map.get("material_cat_sap")
    idx_cust_no   = col_map["kunden_nr"]
    idx_cust_name = col_map.get("sap_customer_name")

    rows_total = 0
    rows_with_both = 0
    pairs_found = set()
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        if row is None or all(v is None for v in row):
            continue
        rows_total += 1
        mat = row[idx_mat] if idx_mat < len(row) else None
        cust_no = row[idx_cust_no] if idx_cust_no < len(row) else None
        if mat is None or cust_no is None:
            continue
        mat_s = str(mat).strip()
        cust_no_s = str(cust_no).strip()
        if not mat_s or not cust_no_s:
            continue
        rows_with_both += 1
        matcat_s = (
            str(row[idx_matcat]).strip()
            if idx_matcat is not None and idx_matcat < len(row) and row[idx_matcat] is not None
            else ""
        )
        cust_name_s = (
            str(row[idx_cust_name]).strip()
            if idx_cust_name is not None and idx_cust_name < len(row) and row[idx_cust_name] is not None
            else ""
        )
        pairs_found.add((mat_s, matcat_s, cust_no_s, cust_name_s))

    existing = set(
        (r[0] or "", r[1] or "", r[2] or "", r[3] or "")
        for r in conn.execute(
            "SELECT mat_no_sap, material_cat_sap, kunden_nr, sap_customer_name "
            "FROM stammdaten_zuord_mat_kd"
        ).fetchall()
    )

    new_pairs = pairs_found - existing
    for mat_s, matcat_s, cust_no_s, cust_name_s in new_pairs:
        conn.execute(
            "INSERT INTO stammdaten_zuord_mat_kd "
            "(mat_no_sap, material_cat_sap, kunden_nr, sap_customer_name) "
            "VALUES (?, ?, ?, ?)",
            (mat_s, matcat_s, cust_no_s, cust_name_s),
        )
    conn.commit()

    return {
        "sheet": ws.title,
        "header_row": header_row_idx,
        "rows_total": rows_total,
        "rows_with_mat_and_customer": rows_with_both,
        "distinct_pairs_found": len(pairs_found),
        "distinct_pairs_already_present": len(pairs_found) - len(new_pairs),
        "distinct_pairs_new": len(new_pairs),
    }


# ──────────────────────────────────────────────────────────────────────────
# G-73 (2026-10-22, Nutzer-Wunsch): Lieferantenstamm (Material-Lieferant-
# Zuordnung) aus Excel importieren - Gegenstueck zu
# import_mat_kunde_from_excel() oben ("woher kommt das Material" statt
# "wohin geht es"), gleiche Logik (Spaltenerkennung anhand des Namens,
# additiv/duplikatfrei), andere Zieltabelle/Spalten und Spalten-Aliase
# (Beispiel-Exceldatei des Nutzers: "Lieferant-Nr", "Lieferantenname",
# "Material-Bezeichnung", "Material-Nr.").
def import_mat_lieferant_from_excel(conn, xlsx_bytes, sheet_name=None, max_header_scan_rows=5):
    """Leitet die Material-Lieferant-Zuordnung (Lieferantenstamm) aus einer
    hochgeladenen Excel-Datei ab und ergaenzt stammdaten_zuord_mat_lief um
    neue, bisher nicht vorhandene Kombinationen.

    Sucht die Kopfzeile in den ersten `max_header_scan_rows` Zeilen (muss
    mindestens eine Spalte fuer Material-Nr. und eine fuer Lieferant-Nr.
    enthalten, Spaltennamen z.B. "Material-Nr."/"Lieferant-Nr" - erkannt
    anhand des (alphanumerisch normalisierten) Spaltennamens, nicht der
    Position). Zeilen ohne Material-Nr. ODER ohne Lieferant-Nr. werden
    uebersprungen.

    Gibt ein Diagnose-Dict zurueck (rows_total, rows_with_mat_and_lieferant,
    distinct_pairs_found, distinct_pairs_already_present, distinct_pairs_new)."""
    import io as _io
    import openpyxl as _openpyxl

    def _norm(s):
        return re.sub(r"[^a-z0-9]", "", str(s or "").lower())

    FIELD_ALIASES = {
        "mat_no_sap":               ["materialnr", "matnosap", "materialno", "sapmaterialno", "matno"],
        "material_bezeichnung_sap": ["materialbezeichnung", "materialdescription", "materialtext", "materialbez"],
        "lieferant_nr":             ["lieferantnr", "lieferantennr", "supplierno", "vendorno", "lieferantno"],
        "sap_lieferant_name":       ["lieferantenname", "suppliername", "vendorname"],
    }

    wb = _openpyxl.load_workbook(_io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]

    header_row_idx = None
    col_map = {}
    for row_idx, row in enumerate(
        ws.iter_rows(min_row=1, max_row=max_header_scan_rows, values_only=True), start=1
    ):
        candidate_map = {}
        for col_idx, val in enumerate(row or ()):
            if not val:
                continue
            norm_val = _norm(val)
            for field, aliases in FIELD_ALIASES.items():
                if field in candidate_map:
                    continue
                if norm_val in aliases:
                    candidate_map[field] = col_idx
        if "mat_no_sap" in candidate_map and "lieferant_nr" in candidate_map:
            header_row_idx = row_idx
            col_map = candidate_map
            break

    if header_row_idx is None:
        raise ValueError(
            "Konnte die benoetigten Spalten (Material-Nr., Lieferant-Nr.) in den "
            f"ersten {max_header_scan_rows} Zeilen des Tabellenblatts nicht "
            "finden. Erwartete Spaltennamen z.B. 'Material-Nr.' und "
            "'Lieferant-Nr'."
        )

    idx_mat        = col_map["mat_no_sap"]
    idx_matbez     = col_map.get("material_bezeichnung_sap")
    idx_lief_no    = col_map["lieferant_nr"]
    idx_lief_name  = col_map.get("sap_lieferant_name")

    rows_total = 0
    rows_with_both = 0
    pairs_found = set()
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        if row is None or all(v is None for v in row):
            continue
        rows_total += 1
        mat = row[idx_mat] if idx_mat < len(row) else None
        lief_no = row[idx_lief_no] if idx_lief_no < len(row) else None
        if mat is None or lief_no is None:
            continue
        mat_s = str(mat).strip()
        lief_no_s = str(lief_no).strip()
        if not mat_s or not lief_no_s:
            continue
        rows_with_both += 1
        matbez_s = (
            str(row[idx_matbez]).strip()
            if idx_matbez is not None and idx_matbez < len(row) and row[idx_matbez] is not None
            else ""
        )
        lief_name_s = (
            str(row[idx_lief_name]).strip()
            if idx_lief_name is not None and idx_lief_name < len(row) and row[idx_lief_name] is not None
            else ""
        )
        pairs_found.add((mat_s, matbez_s, lief_no_s, lief_name_s))

    existing = set(
        (r[0] or "", r[1] or "", r[2] or "", r[3] or "")
        for r in conn.execute(
            "SELECT mat_no_sap, material_bezeichnung_sap, lieferant_nr, sap_lieferant_name "
            "FROM stammdaten_zuord_mat_lief"
        ).fetchall()
    )

    new_pairs = pairs_found - existing
    for mat_s, matbez_s, lief_no_s, lief_name_s in new_pairs:
        conn.execute(
            "INSERT INTO stammdaten_zuord_mat_lief "
            "(mat_no_sap, material_bezeichnung_sap, lieferant_nr, sap_lieferant_name) "
            "VALUES (?, ?, ?, ?)",
            (mat_s, matbez_s, lief_no_s, lief_name_s),
        )
    conn.commit()

    return {
        "sheet": ws.title,
        "header_row": header_row_idx,
        "rows_total": rows_total,
        "rows_with_mat_and_lieferant": rows_with_both,
        "distinct_pairs_found": len(pairs_found),
        "distinct_pairs_already_present": len(pairs_found) - len(new_pairs),
        "distinct_pairs_new": len(new_pairs),
    }


# ──────────────────────────────────────────────────────────────────────────
# G-44 (2026-10-14): CBP-Report-Excel-Import + "Report for Finance"-
# Gesamtuebersicht (Nutzer-Flowchart "Solutions_Tariff_US.xlsx").
#
# Verknuepft die beiden aktuell vorhandenen Datenquellen:
#   1. "Provider (Dachser/DHL) PDF import" - bereits vorhanden (entries/
#      entry_lines, selbst aus den Spediteur-PDFs ausgelesen).
#   2. "PBC U.S. Customs and Border Protection Report (Main)" - NEU, als
#      Excel-Export aus dem offiziellen CBP/ACE-Portal importiert.
#
# Die weiteren im Flowchart skizzierten SAP-Quellen (Kundenstamm/KNA1,
# OPOS Kunden-All/BSID, OPOS Lieferant-All/BSIK) folgen in einem spaeteren
# Ausbauschritt (siehe SAP-Verbindung-Tab) - bis dahin liefert die
# Gesamtuebersicht den direkten Abgleich "eigene PDF-Auswertung vs.
# offizieller CBP-Report" je Entry-Nr.
# ──────────────────────────────────────────────────────────────────────────

# Reihenfolge/Namen 1:1 aus der Kopfzeile des Excel-Exports (PBC CBP Report
# (Main)) - Schluessel ist der ALPHANUMERISCH NORMALISIERTE Spaltenname
# (Leerzeichen/Satzzeichen entfernt, kleingeschrieben), Wert die DB-Spalte.
_CBP_REPORT_COLUMN_MAP = {
    "entrysummarynumber":              "entry_summary_number",
    "entrysummarystatus":              "entry_summary_status",
    "entrytypecode":                   "entry_type_code",
    "importernumber":                  "importer_number",
    "entrydate":                       "entry_date",
    "entrysummarydate":                "entry_summary_date",
    "initialentrysummarycreatedate":   "initial_entry_summary_create_date",
    "countryoforigincode":             "country_of_origin_code",
    "countryofexportcode":             "country_of_export_code",
    "entrysummarylinenumber":          "entry_summary_line_number",
    "tariffordinalnumber":             "tariff_ordinal_number",
    "htsnumberfull":                   "hts_number_full",
    "htsnumberfirst8":                 "hts_number_first8",
    "htsnumberfirst6":                 "hts_number_first6",
    "ieepatariffindicator":            "ieepa_tariff_indicator",
    "claimnumber":                     "claim_number",
    "claimstatus":                     "claim_status",
    "linetariffgoodsvalueamount":      "line_tariff_goods_value_amount",
    "linetariffdutyamount":            "line_tariff_duty_amount",
    "linehmfamount":                   "line_hmf_amount",
    "linempfamount":                   "line_mpf_amount",
    "postsummarycorrectionfilercode":  "psc_filer_code",
    "postsummarycorrectionfilername":  "psc_filer_name",
    "postsummarycorrectionindicator":  "psc_indicator",
    "pscfilingexplanation":            "psc_filing_explanation",
    "pscreason":                       "psc_reason",
    "pscreasoncode":                   "psc_reason_code",
    "protestnumber":                   "protest_number",
    "proteststatus":                   "protest_status",
    "continuousbondnumber":            "continuous_bond_number",
    "portofentrycode":                 "port_of_entry_code",
    "portofentryname":                 "port_of_entry_name",
    "masterbolnumber":                 "master_bol_number",
    "housebolnumber":                  "house_bol_number",
    "manufacturerid":                  "manufacturer_id",
    "manufacturername":                "manufacturer_name",
}

# Spalten, die als Zahl (REAL) statt als Text gespeichert werden.
_CBP_REPORT_NUMERIC_COLUMNS = {
    "entry_summary_line_number", "tariff_ordinal_number",
    "line_tariff_goods_value_amount", "line_tariff_duty_amount",
    "line_hmf_amount", "line_mpf_amount",
}


def _entry_no_bare(s):
    """Normalisiert eine Entry-Nr. auf die Basisform OHNE Trennzeichen fuer
    den Abgleich zwischen den beiden Quellen - die PDF-Seite speichert
    'U52-1657095-7' (mit Bindestrichen, siehe _normalize_entry_no()), der
    CBP-Report-Excel-Export liefert dieselbe Nr. durchgehend ohne Trennzeichen
    ('U5216570957'). Gross/klein wird ebenfalls vereinheitlicht."""
    if not s:
        return None
    bare = re.sub(r"[^A-Za-z0-9]", "", str(s)).upper()
    return bare or None


# G-219 (2026-11-23, Nutzer-Fund anhand des offiziellen CBP Form 7501 fuer
# Entry U52-1657223-5): cbp_report_lines (ES-003-Excel-Import) zeigte fuer
# diesen Entry nur 17.633,32 USD Zollbetrag, das vom Nutzer vorgelegte PDF
# (CBP Form 7501, identisch mit der eigenen PDF-Auswertung in entries/
# entry_lines) weist 141.752,26 USD aus - Faktor 8,04x zu niedrig, auf allen
# Tarifzeilen des Entries konsistent. Stichprobenvergleich gegen eine vom
# Nutzer unabhaengig gepflegte Dachser-Liste (435 Entries) ergab: der eigene
# PDF-Import (entries/entry_lines, direkt aus den CBP-Form-7501-PDFs
# geparst, mit eingebautem Summen-Check) stimmt bei 296 von 400 vergleichbaren
# Entries exakt, beim Rest nur um Cent-Rundung - waehrend cbp_report_lines
# bei rund 60% der Entries deutlich abweicht (aehnliches Muster wie das in
# G-208 fuer tariff_db_import dokumentierte Excel-Komma-/Rundungsproblem).
#
# G-219-Erweiterung (2026-11-23, nach genauerer Pruefung grosser
# Mehrpositions-Entries): eine reine Zeilen-fuer-Zeilen-Korrektur (Entry +
# Zeilen-Nr. + HTS-Code) reicht NICHT aus. Beispiel Entry U52-1653808-7:
# wahrer Zollbetrag (PDF, Box 41) = 64.993,26 USD, cbp_report_lines (Excel)
# nur 28.789,66 USD - die GESAMTE Tarifkategorie '9903.01.25' (10%
# Zusatzzoll) fehlt im Excel-Import komplett (keine einzelne falsche Zeile,
# sondern eine fehlende). Grund: die PDF-Zeilen-Nummern (entry_lines.
# line_no) fehlen bei Mehrseiten-Entries haeufig (Seitenumbruch-Artefakt im
# PDF-Parser) und lassen sich daher nicht zuverlaessig 1:1 auf die Excel-
# Zeilennummern abbilden. Hochgerechnet auf alle 405 per PDF geprueften
# Entries: 7.316.466,76 USD wahrer Zollbetrag vs. 5.668.695,36 USD in
# cbp_report_lines, Luecke 1.647.771,40 USD - eine reine Zeilen-Korrektur
# schliesst davon nur rund 186.000 USD. Nutzer-Entscheidung auf Rueckfrage
# (2026-11-23): vollstaendiger Rebuild pro Entry statt nur Zeilen-Patch.
#
# Neuer Ansatz: _build_pdf_duty_hts_index() aggregiert PRO (Entry, HTS-
# Ziffern) die PDF-Zollsumme UEBER ALLE Zeilen des Entries (die urspruengliche
# PDF-Zeilen-Nr. spielt keine Rolle mehr). _apply_pdf_duty_rebuild() wendet
# das dann auf die bereits aus cbp_report_lines geladenen Zeilen an: fuer
# jede (Entry, HTS)-Kombination mit vorhandenen Zeilen werden deren Betraege
# PROPORTIONAL auf die PDF-Summe skaliert (behaelt die Aufteilung zwischen
# einzelnen Positionen/Haus-BOLs bei); fehlt die Kombination in
# cbp_report_lines komplett, wird eine synthetische Zeile ergaenzt.
#
# Analog zu G-208 ("die zwei Reports sollen uebereinstimmen") - diesmal
# umgekehrt: die PDF-Daten sind die verlaesslichere Quelle, cbp_report_lines
# wird dort korrigiert/ergaenzt, wo ein Entry einen bestaetigten PDF-Summen-
# Check hat (entries.duty_check_status='ok' - Summe aller Einzelzeilen
# stimmt mit dem auf dem PDF ausgewiesenen Gesamtbetrag, Box 41/44, exakt
# ueberein); ein einzelner 'mismatch'-Entry bleibt unveraendert bei
# cbp_report_lines. Gemeinsam genutzt von _scan_cbp_report_lines_zellen()
# (Verrechnungs-Report), _report_gesamt_filtered_rows() (Report-Gesamt) und
# den Details-CBP-Funktionen (list_cbp_report_lines/sum_cbp_report_lines_duty/
# get_cbp_report_lines_monthly_summary), damit alle drei Reports konsistent
# denselben korrigierten/ergaenzten Betrag zeigen. get_finance_overview()
# ("Report for Finance") bleibt bewusst UNVERAENDERT - der zeigt PDF- und
# CBP-Report-Wert absichtlich nebeneinander zum Abgleich, keine Korrektur
# noetig.
def _build_pdf_duty_hts_index(conn):
    """Liefert (index, hts_display):
    index = {Entry-Nr. (bare): {HTS-Ziffern: Zollbetrag-Summe}} - aggregiert
    UEBER ALLE Zeilen des Entries (nicht je PDF-Zeilen-Nr., siehe Modul-
    Kommentar oben), NUR aus entry_lines-Zeilen eines Entries mit
    bestaetigtem PDF-Summen-Check (duty_check_status='ok').
    hts_display = {HTS-Ziffern: Original-HTS-String (mit Punkten)} - fuer
    die Anzeige-Spalte einer synthetischen Zeile."""
    rows = conn.execute(
        "SELECT e.filer_code_entry_no, el.htsus_no, el.duty_amount "
        "FROM entry_lines el JOIN entries e ON e.id = el.entry_id "
        "WHERE e.duty_check_status = 'ok' "
        "AND (e.document_type IS NULL OR e.document_type != 'bill') "
        "AND el.htsus_no IS NOT NULL AND el.htsus_no NOT IN ('MPF', 'HMF') "
        "AND el.duty_amount IS NOT NULL AND el.duty_amount != ''"
    ).fetchall()
    index = {}
    hts_display = {}
    for filer_no, htsus_no, duty_amount in rows:
        bare = _entry_no_bare(filer_no)
        digits = _hts_digits(htsus_no)
        if not bare or not digits:
            continue
        try:
            amount = float(str(duty_amount).replace(",", "").strip())
        except (TypeError, ValueError):
            continue
        bucket = index.setdefault(bare, {})
        bucket[digits] = bucket.get(digits, 0.0) + amount
        hts_display.setdefault(digits, htsus_no)
    return index, hts_display


def _apply_pdf_duty_rebuild(rows, pdf_hts_index, hts_display, hts_code_filter=None):
    """Wendet den in _build_pdf_duty_hts_index() gebauten PDF-Index auf eine
    bereits aus cbp_report_lines geladene Zeilenliste (Liste von dicts mit
    mind. den Schluesseln 'entry_summary_number', 'hts_number_full',
    'line_tariff_duty_amount') an - siehe Modul-Kommentar oben bei
    _build_pdf_duty_hts_index().

    Pro (Entry, HTS-Ziffern) mit PDF-Ueberdeckung:
    - Gibt es bereits Zeilen dafuer, werden deren Zollbetraege PROPORTIONAL
      auf die PDF-Summe skaliert (Aufteilung zwischen Positionen/Haus-BOLs
      bleibt erhalten).
    - Fehlt die Kombination in cbp_report_lines komplett (haeufigster
      Befund bei grossen Entries, siehe oben), wird eine synthetische Zeile
      angehaengt (Klon der uebrigen Metadaten einer vorhandenen Zeile
      desselben Entries; Waren-Wert/HMF/MPF werden auf 0 gesetzt, da diese
      Werte fuer die fehlende Zeile nicht vorliegen und sonst vom
      Klon-Vorbild falsch doppelt gezaehlt wuerden).

    `rows` wird IN PLACE erweitert (und zurueckgegeben). `hts_code_filter`:
    filtert die aufrufende Funktion selbst nach HTS-Code (LIKE '%...%'),
    wird hier dieselbe Teilstring-Pruefung angewendet, damit eine gefilterte
    Ansicht keine synthetische Zeile fuer eine eigentlich ausgefilterte
    Tarifkategorie zeigt."""
    by_entry = {}
    for row in rows:
        bare = _entry_no_bare(row.get("entry_summary_number"))
        if bare:
            by_entry.setdefault(bare, []).append(row)

    needle = (hts_code_filter or "").strip().upper()
    extra_rows = []
    for bare, entry_rows in by_entry.items():
        hts_totals = pdf_hts_index.get(bare)
        if not hts_totals:
            continue
        # WICHTIG: cbp_report_lines enthaelt je echter Position (Entry +
        # Zeile + Ordinal) eine Dublette PRO Haus-BOL (siehe G-44-Kommentar
        # am UNIQUE-Constraint von cbp_report_lines oben im Modul) - fuer
        # die Skalierung darf NICHT die rohe Summe ALLER Zeilen je HTS-Code
        # verwendet werden (das wuerde den Nenner um den Dubletten-Faktor zu
        # hoch ansetzen und jede Zeile faelschlich um denselben Faktor zu
        # stark herunterskalieren - 2026-11-23 live beobachtet: Faktor 5
        # Haus-BOL-Dubletten fuehrten zu einer Herunterskalierung auf 1/5
        # des korrekten Betrags). Stattdessen wird je (Zeile, Ordinal) -
        # also je echter Position - zuerst MAX() gebildet (identisch zum
        # Dedup-Muster in _scan_cbp_report_lines_zellen() u.a.), erst DANACH
        # ueber die Positionen je HTS-Code summiert.
        dedup_by_pos = {}
        for row in entry_rows:
            pos_key = (row.get("entry_summary_line_number"), row.get("tariff_ordinal_number"))
            try:
                d = float(row.get("line_tariff_duty_amount") or 0.0)
            except (TypeError, ValueError):
                d = 0.0
            if pos_key not in dedup_by_pos or d > dedup_by_pos[pos_key]:
                dedup_by_pos[pos_key] = d
        by_hts = {}
        for row in entry_rows:
            digits = _hts_digits(row.get("hts_number_full"))
            if digits:
                by_hts.setdefault(digits, []).append(row)

        synthetic_ordinal = 9000  # je Entry eindeutig, damit mehrere
        # fehlende Tarifkategorien desselben Entries nicht im (entry,line,
        # ordinal)-Dedup-Schluessel der aufrufenden Funktionen kollidieren.
        for digits, target in hts_totals.items():
            group = by_hts.get(digits)
            if group:
                pos_keys_in_group = {
                    (row.get("entry_summary_line_number"), row.get("tariff_ordinal_number"))
                    for row in group
                }
                existing_total = sum(dedup_by_pos.get(k, 0.0) for k in pos_keys_in_group)
                if existing_total:
                    scale = target / existing_total
                    for row in group:
                        try:
                            cur = float(row.get("line_tariff_duty_amount") or 0.0)
                        except (TypeError, ValueError):
                            cur = 0.0
                        row["line_tariff_duty_amount"] = cur * scale
                elif target:
                    group[0]["line_tariff_duty_amount"] = target
            elif target:
                raw_hts = hts_display.get(digits, digits)
                if needle and needle not in raw_hts.upper():
                    continue
                template = entry_rows[0]
                synth = dict(template)
                synth["hts_number_full"] = raw_hts
                synth["line_tariff_duty_amount"] = target
                for zero_field in ("line_tariff_goods_value_amount", "line_hmf_amount", "line_mpf_amount"):
                    if zero_field in synth:
                        synth[zero_field] = 0.0
                if "entry_summary_line_number" in synth:
                    synth["entry_summary_line_number"] = "PDF"
                if "tariff_ordinal_number" in synth:
                    synth["tariff_ordinal_number"] = synthetic_ordinal
                    synthetic_ordinal += 1
                extra_rows.append(synth)
    rows.extend(extra_rows)
    return rows


def _cbp_report_cell_to_str(v):
    if v is None:
        return None
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d")
    s = str(v).strip()
    return s or None


def _cbp_report_cell_to_num(v):
    if v is None or v == "":
        return None
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", "").strip())
    except (ValueError, TypeError):
        return None


def import_cbp_report_from_excel(conn, xlsx_bytes, file_name, sheet_name=None,
                                  max_header_scan_rows=3, uploaded_by=""):
    """Importiert den offiziellen CBP-Report ("PBC U.S. Customs and Border
    Protection Report (Main)") aus einer hochgeladenen Excel-Datei in
    cbp_report_lines - eine Zeile je Entry-Summary-Position (Entry-Nr. +
    Entry-Summary-Line-Nr. + Tariff-Ordinal-Nr., siehe UNIQUE-Constraint).

    Spaltenerkennung anhand des (alphanumerisch normalisierten) Spalten-
    namens in der Kopfzeile (nicht der Position) - toleriert daher eine
    andere Spaltenreihenfolge in kuenftigen Report-Exporten. Mindestens
    'Entry Summary Number' muss gefunden werden.

    Ein erneuter Import (z.B. aktualisierter Report mit denselben
    Positionen, etwa nach einer Post Summary Correction) ersetzt bereits
    vorhandene Zeilen mit demselben Schluessel (Entry-Nr./Line-Nr./
    Ordinal-Nr.) statt sie zu duplizieren - der Report gilt je Position als
    Momentaufnahme des aktuellen CBP-Standes.

    Gibt ein Diagnose-Dict zurueck (rows_total, rows_imported,
    distinct_entries, sheet, header_row)."""
    import io as _io
    import openpyxl as _openpyxl

    def _norm(s):
        return re.sub(r"[^a-z0-9]", "", str(s or "").lower())

    wb = _openpyxl.load_workbook(_io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]

    header_row_idx = None
    col_map = {}
    for row_idx, row in enumerate(
        ws.iter_rows(min_row=1, max_row=max_header_scan_rows, values_only=True), start=1
    ):
        candidate_map = {}
        for col_idx, val in enumerate(row or ()):
            if not val:
                continue
            norm_val = _norm(val)
            field = _CBP_REPORT_COLUMN_MAP.get(norm_val)
            if field and field not in candidate_map:
                candidate_map[field] = col_idx
        if "entry_summary_number" in candidate_map:
            header_row_idx = row_idx
            col_map = candidate_map
            break

    if header_row_idx is None:
        raise ValueError(
            "Konnte die Spalte 'Entry Summary Number' in den ersten "
            f"{max_header_scan_rows} Zeile(n) des Tabellenblatts nicht "
            "finden. Bitte den unveraenderten CBP-Report-Export (Blatt "
            "'Main Report' o.ae.) hochladen."
        )

    rows_total = 0
    rows_imported = 0
    entries_seen = set()
    imported_at = datetime.utcnow().isoformat()
    cur = conn.cursor()
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        if row is None or all(v is None for v in row):
            continue
        rows_total += 1
        rec = {}
        for field, col_idx in col_map.items():
            v = row[col_idx] if col_idx < len(row) else None
            rec[field] = _cbp_report_cell_to_num(v) if field in _CBP_REPORT_NUMERIC_COLUMNS \
                else _cbp_report_cell_to_str(v)
        entry_no = rec.get("entry_summary_number")
        if not entry_no:
            continue
        entries_seen.add(entry_no)
        rec["source_file"] = file_name
        rec["imported_at"] = imported_at
        cols = list(rec.keys())
        placeholders = ", ".join(["?"] * len(cols))
        col_names = ", ".join(cols)
        cur.execute(
            f"INSERT OR REPLACE INTO cbp_report_lines ({col_names}) VALUES ({placeholders})",
            [rec[c] for c in cols],
        )
        rows_imported += 1
    conn.commit()

    result = {
        "sheet": ws.title,
        "header_row": header_row_idx,
        "rows_total": rows_total,
        "rows_imported": rows_imported,
        "distinct_entries": len(entries_seen),
    }
    conn.execute(
        "INSERT INTO cbp_report_imports "
        "(file_name, file_size, imported_at, status, detail, rows_total, rows_new, entries_total, uploaded_by) "
        "VALUES (?, ?, ?, 'imported', ?, ?, ?, ?, ?)",
        (file_name, len(xlsx_bytes), imported_at,
         f"{rows_imported} von {rows_total} Zeile(n) importiert, {len(entries_seen)} Entry Summaries",
         rows_total, rows_imported, len(entries_seen), uploaded_by),
    )
    conn.commit()
    return result


def list_cbp_report_imports(conn, limit=50):
    cur = conn.execute(
        "SELECT id, file_name, file_size, imported_at, status, detail, "
        "rows_total, rows_new, entries_total, uploaded_by FROM cbp_report_imports "
        "ORDER BY id DESC LIMIT ?", (limit,))
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


# G-210 (2026-11-20, Nutzer-Wunsch "Excel-Datei in Details-CBP inkl. Status
# importieren - beantragte CBP-Vorgaenge, die vom CBP-Portal erstattet
# werden"): Import des CBP-Portal-Exports "ES-003 Entry Summary Line Tariff
# Details with Liquidation" (Blatt "Main Report", 30 Spalten - eine STRIKTE
# TEILMENGE der cbp_report_lines-Spalten, siehe Pruefung waehrend der
# Umsetzung: fehlt u.a. claim_status/manufacturer_name/etc., bringt aber
# zwei NEUE Felder "Liquidation Status"/"Liquidation Date" mit, die der
# Haupt-CBP-Report nicht enthaelt).
#
# Anders als import_cbp_report_from_excel() (INSERT OR REPLACE mit allen
# Spalten der Zeile) darf dieser Import NUR die beiden Liquidation-Spalten
# per UPDATE setzen - ein INSERT OR REPLACE mit dieser Datei als alleiniger
# Quelle wuerde auf jeder betroffenen Zeile alle nicht in dieser Datei
# enthaltenen Felder (claim_status, manufacturer_name, Betraege, ...) auf
# NULL zuruecksetzen und damit bereits importierte CBP-Report-Daten
# zerstoeren.
#
# Schluessel zum Abgleich: (entry_summary_number, entry_summary_line_number,
# tariff_ordinal_number) - bewusst OHNE house_bol_number (im UNIQUE-
# Constraint von cbp_report_lines enthalten, aber in dieser Datei nicht
# vorhanden): Liquidation Status/Date sind wie der Zollbetrag Positions-,
# nicht BOL-Werte (siehe Kommentar am UNIQUE-Constraint oben) - ein UPDATE
# ohne house_bol_number in der WHERE-Klausel setzt daher konsistent ALLE
# ggf. mehrfachen House-BOL-Zeilen derselben Position auf denselben Wert,
# was fachlich korrekt ist.
_CBP_LIQUIDATION_COLUMN_MAP = {
    "entrysummarynumber":        "entry_summary_number",
    "entrysummarylinenumber":    "entry_summary_line_number",
    "tariffordinalnumber":       "tariff_ordinal_number",
    "liquidationstatus":         "liquidation_status",
    "liquidationdate":           "liquidation_date",
}


def import_cbp_liquidation_from_excel(conn, xlsx_bytes, file_name, sheet_name=None,
                                       max_header_scan_rows=3, uploaded_by=""):
    """Importiert Liquidation Status/Date aus dem CBP-Portal-Export
    ("ES-003 Entry Summary Line Tariff Details with Liquidation") und
    aktualisiert NUR diese beiden Spalten auf den passenden, bereits
    vorhandenen cbp_report_lines-Zeilen (Schluessel: Entry-Nr./Line-Nr./
    Ordinal-Nr.) - siehe Modul-Kommentar oben, warum kein INSERT OR
    REPLACE verwendet wird.

    Zeilen, zu denen (noch) keine passende cbp_report_lines-Zeile
    existiert (z.B. weil der Haupt-CBP-Report diese Position noch nicht
    enthaelt), werden gezaehlt (rows_not_found) statt verworfen zu werden,
    damit der Nutzer das Ergebnis diagnostisch einsehen kann - es wird
    dafuer absichtlich KEINE neue Zeile angelegt (cbp_report_lines haette
    dann nur die 5 Schluessel-/Liquidation-Felder und wuerde wie eine
    vollstaendig importierte Position aussehen).

    Gibt ein Diagnose-Dict zurueck (rows_total, rows_matched,
    rows_not_found, distinct_entries, sheet, header_row)."""
    import io as _io
    import openpyxl as _openpyxl

    def _norm(s):
        return re.sub(r"[^a-z0-9]", "", str(s or "").lower())

    wb = _openpyxl.load_workbook(_io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb[wb.sheetnames[0]]

    header_row_idx = None
    col_map = {}
    for row_idx, row in enumerate(
        ws.iter_rows(min_row=1, max_row=max_header_scan_rows, values_only=True), start=1
    ):
        candidate_map = {}
        for col_idx, val in enumerate(row or ()):
            if not val:
                continue
            norm_val = _norm(val)
            field = _CBP_LIQUIDATION_COLUMN_MAP.get(norm_val)
            if field and field not in candidate_map:
                candidate_map[field] = col_idx
        if {"entry_summary_number", "entry_summary_line_number",
            "tariff_ordinal_number", "liquidation_status"} <= set(candidate_map):
            header_row_idx = row_idx
            col_map = candidate_map
            break

    if header_row_idx is None:
        raise ValueError(
            "Konnte die Spalten 'Entry Summary Number', 'Entry Summary Line "
            "Number', 'Tariff Ordinal Number' und 'Liquidation Status' in "
            f"den ersten {max_header_scan_rows} Zeile(n) des Tabellenblatts "
            "nicht finden. Bitte den unveraenderten Export (Blatt 'Main "
            "Report' o.ae. mit Liquidation-Spalten) hochladen."
        )

    rows_total = 0
    rows_matched = 0
    rows_not_found = 0
    entries_seen = set()
    imported_at = datetime.utcnow().isoformat()
    cur = conn.cursor()
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        if row is None or all(v is None for v in row):
            continue
        rows_total += 1

        def _cell(field):
            col_idx = col_map.get(field)
            if col_idx is None or col_idx >= len(row):
                return None
            return row[col_idx]

        entry_no = _cbp_report_cell_to_str(_cell("entry_summary_number"))
        line_no = _cbp_report_cell_to_num(_cell("entry_summary_line_number"))
        ordinal_no = _cbp_report_cell_to_num(_cell("tariff_ordinal_number"))
        if not entry_no or line_no is None or ordinal_no is None:
            continue
        entries_seen.add(entry_no)
        liq_status = _cbp_report_cell_to_str(_cell("liquidation_status"))
        liq_date = _cbp_report_cell_to_str(_cell("liquidation_date"))

        cur.execute(
            "UPDATE cbp_report_lines SET liquidation_status = ?, liquidation_date = ? "
            "WHERE entry_summary_number = ? AND entry_summary_line_number = ? "
            "AND tariff_ordinal_number = ?",
            (liq_status, liq_date, entry_no, line_no, ordinal_no),
        )
        if cur.rowcount > 0:
            rows_matched += 1
        else:
            rows_not_found += 1
    conn.commit()

    result = {
        "sheet": ws.title,
        "header_row": header_row_idx,
        "rows_total": rows_total,
        "rows_matched": rows_matched,
        "rows_not_found": rows_not_found,
        "distinct_entries": len(entries_seen),
    }
    conn.execute(
        "INSERT INTO cbp_liquidation_imports "
        "(file_name, file_size, imported_at, status, detail, rows_total, rows_matched, rows_not_found, uploaded_by) "
        "VALUES (?, ?, ?, 'imported', ?, ?, ?, ?, ?)",
        (file_name, len(xlsx_bytes), imported_at,
         f"{rows_matched} von {rows_total} Zeile(n) zugeordnet, {rows_not_found} ohne passende CBP-Report-Position, "
         f"{len(entries_seen)} Entry Summaries",
         rows_total, rows_matched, rows_not_found, uploaded_by),
    )
    conn.commit()
    return result


def list_cbp_liquidation_imports(conn, limit=50):
    cur = conn.execute(
        "SELECT id, file_name, file_size, imported_at, status, detail, "
        "rows_total, rows_matched, rows_not_found, uploaded_by FROM cbp_liquidation_imports "
        "ORDER BY id DESC LIMIT ?", (limit,))
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


# G-178 (2026-11-16, Nutzer-Wunsch "monatlich eine aktualisierte DB_Tariff.xlsx
# selbst hochladen koennen"): der urspruengliche Tariff-DB-Import (G-91/G-94)
# war eine EINMALIGE, nicht im Code nachvollziehbare Migration - kein Upload-
# Endpunkt existierte. Diese Funktion macht den Import wiederholbar, nach
# demselben Muster wie import_cbp_report_from_excel() oben.
#
# Spaltenerkennung: ANDERS als beim CBP-Report (dort Namenserkennung, da der
# Report umsortiert werden kann) ist DB_Tariff.xlsx laut Tabellen-Kommentar
# "an die feste Excel-Vorlage gebunden" - die 78 Spalten des Blatts "Data"
# stehen daher in FESTER Position (siehe TDB_IMPORT_COLUMN_ORDER unten,
# 1:1 aus der tariff_db_import-Tabellendefinition abgeleitet: Spalte 1
# "Year/month", Spalten 2-11 Kopfdaten, Spalten 12-50 die 39 Zollsatz-Codes
# aus TARIFF_DUTY_CODE_LABELS, Spalten 51-78 die restlichen Felder). Die
# Kopfzeile wird trotzdem gesucht (Spalte 1 muss sich zu "yearmonth"
# normalisieren) - rein als Plausibilitaetspruefung gegen ein falsches/
# verändertes Dateiformat, NICHT zur Spalten-Zuordnung selbst.
#
# "Ersetzen statt duplizieren": DB_Tariff.xlsx-Exporte sind laut Nutzer
# kumulative Monatsexporte mit wechselndem Dateinamen (dasselbe Muster wie
# bei cbp_report_imports, siehe dortige zwei Importe mit unterschiedlichem
# Dateinamen) - der UNIQUE-Schluessel von tariff_db_import enthaelt
# source_file, wuerde also bei wechselndem Dateinamen NICHT vor Duplikaten
# schuetzen. Stattdessen: alle in der hochgeladenen Datei vorkommenden
# Monate (year_month_sortable) werden VOR dem Insert komplett aus
# tariff_db_import geloescht und dann aus der Datei neu befuellt - so bleibt
# jeder Monat unabhaengig vom Dateinamen genau einmal (konsistent) vertreten.
TDB_IMPORT_COLUMN_ORDER = (
    ["__year_month__",  # Spalte 1 "Year/month" - Sonderbehandlung, siehe unten
     "dachser_duty_doc_no", "entry_no", "line_item", "entry_date",
     "tax_volume_total_doc", "tax_volume_total_doc_ccy",
     "invoice_value", "invoice_value_ccy", "mpf_rate", "harbour_fee_rate"]
    + [f"duty_code_{i:02d}" for i in range(1, 40)]
    + ["ascertained_other", "summe_tax", "dachser_dokument", "entry_document",
       "vendor", "vendor_name", "vendor_origin_o", "vendor_origin_e",
       "invoiceno_delivery_note_origin", "po_orderno", "matno_sap", "material_catsap",
       "quantity", "rate", "invoicedoc_value", "doc_currency", "local_value_sap",
       "local_currency", "sap_customer_no", "sap_customer_name", "customer_partno",
       "claim_status", "claim_value_1", "claim_value_2", "comment",
       "payment_date", "payment_amount", "payment_currency"]
)
assert len(TDB_IMPORT_COLUMN_ORDER) == 78, \
    "TDB_IMPORT_COLUMN_ORDER muss exakt den 78 Spalten der DB_Tariff.xlsx-Vorlage entsprechen"

TDB_IMPORT_NUMERIC_FIELDS = (
    {"line_item", "tax_volume_total_doc", "invoice_value", "mpf_rate", "harbour_fee_rate"}
    | {f"duty_code_{i:02d}" for i in range(1, 40)}
    | {"ascertained_other", "summe_tax", "quantity", "rate", "invoicedoc_value",
       "local_value_sap", "claim_value_1", "claim_value_2", "payment_amount"}
)

_TDB_YEAR_MONTH_STR_FORMATS = ("%b-%y", "%B-%y", "%b %Y", "%B %Y", "%b-%Y", "%B-%Y")


def _tdb_parse_year_month(v):
    """Wandelt den Rohwert der Excel-Spalte 'Year/month' in (year_month,
    year_month_sortable) um, z.B. (2026/10, 202610) - akzeptiert ein
    Datum/Datetime-Objekt (Excel-Datumszelle), YYYY-MM/YYYY/MM, MM-YYYY/
    MM/YYYY, YYYYMM (als Zahl oder Text) sowie 'Mon-YY'/'Monatsname YYYY'.
    Gibt (None, None) zurueck, wenn der Wert nicht eindeutig interpretiert
    werden kann - solche Zeilen werden vom Import uebersprungen (siehe
    rows_skipped_no_month), statt mit falschem Zeitraum gespeichert zu
    werden."""
    year = month = None
    if v is None or v == "":
        return (None, None)
    if isinstance(v, datetime):
        year, month = v.year, v.month
    elif isinstance(v, (int, float)) and not isinstance(v, bool):
        iv = int(v)
        if 190001 <= iv <= 299912:
            year, month = iv // 100, iv % 100
    elif isinstance(v, str):
        s = v.strip()
        m = re.match(r"^(\d{4})[/\-.](\d{1,2})$", s)
        if m:
            year, month = int(m.group(1)), int(m.group(2))
        else:
            m = re.match(r"^(\d{1,2})[/\-.](\d{4})$", s)
            if m:
                month, year = int(m.group(1)), int(m.group(2))
            else:
                m = re.match(r"^(\d{4})(\d{2})$", s)
                if m:
                    year, month = int(m.group(1)), int(m.group(2))
                else:
                    for fmt in _TDB_YEAR_MONTH_STR_FORMATS:
                        try:
                            dt = datetime.strptime(s, fmt)
                            year, month = dt.year, dt.month
                            break
                        except ValueError:
                            continue
    if year is None or month is None or not (1 <= month <= 12) or not (2000 <= year <= 2100):
        return (None, None)
    return (f"{year:04d}/{month:02d}", f"{year:04d}{month:02d}")


def import_tariff_db_from_excel(conn, xlsx_bytes, file_name, sheet_name=None,
                                 max_header_scan_rows=5, uploaded_by=""):
    """Importiert eine DB_Tariff.xlsx (Blatt 'Data', feste 78-Spalten-Vorlage,
    siehe TDB_IMPORT_COLUMN_ORDER oben) in tariff_db_import. Ein erneuter
    Import ersetzt ALLE bestehenden Zeilen der in der Datei enthaltenen
    Monate (year_month_sortable), unabhaengig vom Dateinamen - siehe
    Kommentar oben, warum NICHT ueber den UNIQUE-Schluessel dedupliziert
    werden kann.

    Gibt ein Diagnose-Dict zurueck (rows_total, rows_imported,
    rows_skipped_no_entry, rows_skipped_no_month, months_replaced,
    distinct_entries, sheet, header_row)."""
    import io as _io
    import openpyxl as _openpyxl

    def _norm(s):
        return re.sub(r"[^a-z0-9]", "", str(s or "").lower())

    wb = _openpyxl.load_workbook(_io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    if sheet_name:
        ws = wb[sheet_name]
    else:
        data_sheet = next((n for n in wb.sheetnames if n.strip().lower() == "data"), None)
        ws = wb[data_sheet] if data_sheet else wb[wb.sheetnames[0]]

    header_row_idx = None
    for row_idx, row in enumerate(
        ws.iter_rows(min_row=1, max_row=max_header_scan_rows, values_only=True), start=1
    ):
        if row and _norm(row[0]) == "yearmonth":
            header_row_idx = row_idx
            break

    if header_row_idx is None:
        raise ValueError(
            "Konnte die Kopfzeile (Spalte 1 = 'Year/month') in den ersten "
            f"{max_header_scan_rows} Zeile(n) des Tabellenblatts nicht finden. "
            "Bitte den unveraenderten DB_Tariff.xlsx-Export (Blatt 'Data', "
            "Spalte A = 'Year/month') hochladen."
        )

    rows_total = 0
    rows_skipped_no_entry = 0
    rows_skipped_no_month = 0
    entries_seen = set()
    months_seen = set()
    valid_recs = []
    imported_at = datetime.utcnow().isoformat()
    entry_no_idx = TDB_IMPORT_COLUMN_ORDER.index("entry_no")

    for row_idx, row in enumerate(
        ws.iter_rows(min_row=header_row_idx + 1, values_only=True), start=header_row_idx + 1
    ):
        if row is None or all(v is None for v in row):
            continue
        rows_total += 1

        entry_no = _cbp_report_cell_to_str(row[entry_no_idx] if entry_no_idx < len(row) else None)
        if not entry_no:
            rows_skipped_no_entry += 1
            continue

        year_month, year_month_sortable = _tdb_parse_year_month(row[0] if row else None)
        if not year_month_sortable:
            rows_skipped_no_month += 1
            continue

        rec = {
            "year_month":           year_month,
            "year_month_sortable":  year_month_sortable,
            "source_file":          file_name,
            "source_row":           row_idx,
            "imported_at":          imported_at,
        }
        for idx in range(1, len(TDB_IMPORT_COLUMN_ORDER)):
            field = TDB_IMPORT_COLUMN_ORDER[idx]
            v = row[idx] if idx < len(row) else None
            rec[field] = _cbp_report_cell_to_num(v) if field in TDB_IMPORT_NUMERIC_FIELDS \
                else _cbp_report_cell_to_str(v)
        rec["entry_no"] = entry_no  # bereits oben ermittelt/normalisiert

        entries_seen.add(entry_no)
        months_seen.add(year_month_sortable)
        valid_recs.append(rec)

    cur = conn.cursor()
    if months_seen:
        qm = ",".join("?" for _ in months_seen)
        cur.execute(f"DELETE FROM tariff_db_import WHERE year_month_sortable IN ({qm})",
                    list(months_seen))
    for rec in valid_recs:
        cols = list(rec.keys())
        placeholders = ", ".join(["?"] * len(cols))
        col_names = ", ".join(cols)
        cur.execute(
            f"INSERT INTO tariff_db_import ({col_names}) VALUES ({placeholders})",
            [rec[c] for c in cols],
        )
    conn.commit()

    result = {
        "sheet":                  ws.title,
        "header_row":             header_row_idx,
        "rows_total":             rows_total,
        "rows_imported":          len(valid_recs),
        "rows_skipped_no_entry":  rows_skipped_no_entry,
        "rows_skipped_no_month":  rows_skipped_no_month,
        "months_replaced":        sorted(months_seen),
        "distinct_entries":       len(entries_seen),
    }
    conn.execute(
        "INSERT INTO tariff_db_imports "
        "(file_name, file_size, imported_at, status, detail, rows_total, rows_imported, "
        "rows_skipped, months_replaced, uploaded_by) VALUES (?, ?, ?, 'imported', ?, ?, ?, ?, ?, ?)",
        (file_name, len(xlsx_bytes), imported_at,
         f"{len(valid_recs)} von {rows_total} Zeile(n) importiert "
         f"({rows_skipped_no_entry} ohne Entry-Nr., {rows_skipped_no_month} ohne "
         f"erkennbaren Zeitraum uebersprungen), {len(months_seen)} Monat(e) ersetzt",
         rows_total, len(valid_recs), rows_skipped_no_entry + rows_skipped_no_month,
         ", ".join(sorted(months_seen)), uploaded_by),
    )
    conn.commit()
    return result


def list_tariff_db_imports(conn, limit=50):
    cur = conn.execute(
        "SELECT id, file_name, file_size, imported_at, status, detail, rows_total, "
        "rows_imported, rows_skipped, months_replaced, uploaded_by FROM tariff_db_imports "
        "ORDER BY id DESC LIMIT ?", (limit,))
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


# G-158 (2026-11-09, Nutzer-Skizze "DropDown Filter mit Such-Funktion +
# Summe"): Spalten-Filter fuer Entry-Nr./Entry-Datum/HTS-Code/Status im
# "Details-CBP"-Tab. Da die Liste server-seitig paginiert ist (teils 1000+
# Zeilen), kann - anders als bei "Details-Zusammenfassung" - nicht einfach
# clientseitig gefiltert werden: die Spalten-Filter werden als zusaetzliche
# SQL-WHERE-Bedingungen formuliert (siehe _cbp_report_lines_where()) und vom
# Frontend bei jeder Eingabe mitgeschickt. entry_datum filtert auf das
# bereits zu DD.MM.YYYY formatierte Datum (wie in der Tabelle angezeigt),
# nicht auf das intern gespeicherte ISO-Format.
def _cbp_report_lines_where(entry_summary_number=None, search="", entry_nr="",
                             entry_datum="", hts_code="", status="",
                             entry_jahr="", entry_monat=""):
    where = []
    params = []
    if entry_summary_number:
        where.append("entry_summary_number = ?")
        params.append(_entry_no_bare(entry_summary_number))
    if search:
        where.append(
            "(entry_summary_number LIKE ? OR hts_number_full LIKE ? OR "
            "port_of_entry_name LIKE ? OR manufacturer_name LIKE ?)"
        )
        params += [f"%{search}%"] * 4
    if entry_nr:
        where.append("entry_summary_number LIKE ?")
        params.append(f"%{entry_nr}%")
    if entry_datum:
        where.append(
            "(substr(entry_date,9,2) || '.' || substr(entry_date,6,2) || '.' || "
            "substr(entry_date,1,4)) LIKE ?"
        )
        params.append(f"%{entry_datum}%")
    # G-186 (2026-11-17, Nutzer-Wunsch: "Filter für Entry Date (nach monate
    # oder/und Jahr)"): zusaetzlich zur bestehenden Freitext-Datumssuche
    # (entry_datum, s.o.) zwei eigene Jahr-/Monat-Dropdown-Filter, die
    # unabhaengig voneinander UND kombiniert nutzbar sind - entry_date liegt
    # in cbp_report_lines als ISO "YYYY-MM-DD" vor (siehe entry_datum-Filter
    # oben und get_cbp_report_lines_monthly_summary()).
    if entry_jahr:
        where.append("substr(entry_date,1,4) = ?")
        params.append(str(entry_jahr).strip())
    if entry_monat:
        where.append("substr(entry_date,6,2) = ?")
        params.append(str(entry_monat).strip().zfill(2))
    if hts_code:
        where.append("hts_number_full LIKE ?")
        params.append(f"%{hts_code}%")
    if status:
        where.append("entry_summary_status LIKE ?")
        params.append(f"%{status}%")
    where_sql = ("WHERE " + " AND ".join(where)) if where else ""
    return where_sql, params


def list_cbp_report_lines(conn, entry_summary_number=None, search="", limit=500, offset=0,
                           entry_nr="", entry_datum="", hts_code="", status=""):
    """Positions-Detailliste des CBP-Reports - fuer eine einzelne Entry-Nr.
    (Drill-down aus der Finance-Uebersicht) oder, mit `search`/den Spalten-
    Filtern, als durchsuchbare Gesamtliste (analog zu den anderen
    Stammdaten-Listen).

    G-219: line_tariff_duty_amount wird je Zeile durch den validierten
    PDF-Zollbetrag ersetzt/ergaenzt, wo vorhanden - inkl. zusaetzlicher
    synthetischer Zeilen fuer im Excel-Import komplett fehlende
    Tarifkategorien (siehe Kommentar bei _build_pdf_duty_hts_index() und
    _apply_pdf_duty_rebuild())."""
    where_sql, params = _cbp_report_lines_where(
        entry_summary_number, search, entry_nr, entry_datum, hts_code, status)
    cur = conn.execute(
        f"SELECT * FROM cbp_report_lines {where_sql} "
        "ORDER BY entry_summary_number, entry_summary_line_number, tariff_ordinal_number "
        "LIMIT ? OFFSET ?",
        params + [limit, offset],
    )
    cols = [d[0] for d in cur.description]
    rows = [dict(zip(cols, row)) for row in cur.fetchall()]
    pdf_hts_index, pdf_hts_display = _build_pdf_duty_hts_index(conn)
    _apply_pdf_duty_rebuild(rows, pdf_hts_index, pdf_hts_display, hts_code_filter=hts_code)
    return rows


def count_cbp_report_lines(conn, entry_summary_number=None, search="",
                            entry_nr="", entry_datum="", hts_code="", status=""):
    """Gesamtanzahl fuer list_cbp_report_lines() (gleiche Filter) - fuer die
    Seitenzahl-Anzeige im neuen 'Details-PBC'-Tab (G-56, 2026-10-16)."""
    where_sql, params = _cbp_report_lines_where(
        entry_summary_number, search, entry_nr, entry_datum, hts_code, status)
    cur = conn.execute(f"SELECT COUNT(*) FROM cbp_report_lines {where_sql}", params)
    return cur.fetchone()[0]


def sum_cbp_report_lines_duty(conn, entry_summary_number=None, search="",
                               entry_nr="", entry_datum="", hts_code="", status=""):
    """Summe von line_tariff_duty_amount (Zollbetrag) ueber ALLE Zeilen, die
    den aktuellen Filtern entsprechen (nicht nur die aktuelle Seite) - fuer
    die Summenanzeige in der Filterzeile (G-158).

    G-219: je Zeile wird, wo vorhanden, der validierte PDF-Zollbetrag statt
    des cbp_report_lines-Werts summiert, inkl. synthetischer Zeilen fuer im
    Excel-Import komplett fehlende Tarifkategorien (siehe Kommentar bei
    _build_pdf_duty_hts_index() und _apply_pdf_duty_rebuild()) - daher
    Python-Summe statt SQL SUM()."""
    where_sql, params = _cbp_report_lines_where(
        entry_summary_number, search, entry_nr, entry_datum, hts_code, status)
    cols = ["entry_summary_number", "entry_summary_line_number", "tariff_ordinal_number",
            "hts_number_full", "line_tariff_duty_amount"]
    raw_rows = conn.execute(
        f"SELECT {', '.join(cols)} FROM cbp_report_lines {where_sql}", params).fetchall()
    rows = [dict(zip(cols, r)) for r in raw_rows]
    pdf_hts_index, pdf_hts_display = _build_pdf_duty_hts_index(conn)
    _apply_pdf_duty_rebuild(rows, pdf_hts_index, pdf_hts_display, hts_code_filter=hts_code)
    return sum(row["line_tariff_duty_amount"] or 0.0 for row in rows)


def sum_cbp_report_lines_goods_value(conn, entry_summary_number=None, search="",
                                      entry_nr="", entry_datum="", hts_code="", status=""):
    """G-182 (Nutzer-Wunsch 'alle Spalten wie in Excel Datei zur Verfuegung'):
    Summe von line_tariff_goods_value_amount (Verzollter Wert) - analog zu
    sum_cbp_report_lines_duty() (bewusst NICHT auf Positionsebene dedupliziert,
    siehe G-44-Kommentar oben, damit beide Summenzellen in der Filterzeile
    dieselbe Zaehllogik verwenden und zusammenpassen; die monatliche
    Zusammenfassung (G-181) dedupliziert dagegen bewusst, siehe dort)."""
    where_sql, params = _cbp_report_lines_where(
        entry_summary_number, search, entry_nr, entry_datum, hts_code, status)
    cur = conn.execute(f"SELECT SUM(line_tariff_goods_value_amount) FROM cbp_report_lines {where_sql}", params)
    return cur.fetchone()[0] or 0.0


def get_cbp_report_lines_filter_options(conn):
    """Vorschlagslisten fuer die durchsuchbaren Spalten-Filter-Dropdowns
    (Entry-Nr./Entry-Datum/HTS-Code/Status) im 'Details-CBP'-Tab (G-158).
    entry_datum wird bereits zu DD.MM.YYYY formatiert zurueckgegeben, damit
    es zur Tabellen-Anzeige passt."""
    def _distinct(col):
        cur = conn.execute(
            f"SELECT DISTINCT {col} FROM cbp_report_lines "
            f"WHERE {col} IS NOT NULL AND {col} <> '' ORDER BY {col}")
        return [r[0] for r in cur.fetchall()]

    entry_dates_raw = _distinct("entry_date")

    def _fmt_date(d):
        m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", d or "")
        return (m.group(3) + "." + m.group(2) + "." + m.group(1)) if m else d

    # G-186: Jahr-/Monat-Vorschlagslisten aus denselben entry_date-Werten,
    # fuer die neuen Jahr-/Monat-Dropdown-Filter (s. _cbp_report_lines_where).
    entry_jahre = sorted({d[:4] for d in entry_dates_raw if d and len(d) >= 4}, reverse=True)
    entry_monate = sorted({d[5:7] for d in entry_dates_raw if d and len(d) >= 7})

    return {
        "entry_nr": _distinct("entry_summary_number"),
        "entry_datum": sorted({_fmt_date(d) for d in entry_dates_raw}, reverse=True),
        "entry_jahr": entry_jahre,
        "entry_monat": entry_monate,
        "hts_code": _distinct("hts_number_full"),
        "status": _distinct("entry_summary_status"),
    }


# G-181 (2026-11-17, Nutzer-Skizze "Gruppieren" auf Details-CBP, Wunsch:
# "die summe der verzollte Wert und Zollbetrag je Monat gruppieren"):
# monatliche Summen (verzollter Wert = line_tariff_goods_value_amount,
# Zollbetrag = line_tariff_duty_amount, zusaetzlich HMF/MPF) ueber
# cbp_report_lines, respektiert dieselben Spalten-Filter wie die
# Einzelpositionen-Liste (list_cbp_report_lines/_cbp_report_lines_where).
# WICHTIG (siehe G-44-Kommentar am UNIQUE-Constraint von cbp_report_lines
# oben): derselbe Tarif-Position (Entry-Nr.+Line-Nr.+Ordinal-Nr.) erscheint
# einmal JE House-BOL-Nr. mit IDENTISCHEM Betrag - ohne Dedup wuerde ein
# Monat mit vielen Teilsendungen/Containern denselben Zollbetrag mehrfach
# zaehlen. Dedup-Methode identisch zu get_finance_overview() weiter unten
# (innere Subquery gruppiert auf echte Positionen, MAX() je Betragsfeld,
# bevor je Monat summiert wird) - fuer Konsistenz zwischen beiden Reports.
def get_cbp_report_lines_monthly_summary(conn, entry_summary_number=None, search="",
                                           entry_nr="", entry_datum="", hts_code="", status=""):
    """Liefert [{"year_month": "2026-10", "lines_count": N, "goods_value_total": ...,
    "duty_total": ..., "hmf_total": ..., "mpf_total": ...}, ...] - ein Eintrag je
    Monat (nach entry_date), neueste zuerst, ueber alle Zeilen, die den
    aktuellen Filtern entsprechen (nicht nur die aktuelle Seite - analog zu
    sum_cbp_report_lines_duty()).

    G-219 (2026-11-23): vormals eine reine SQL-Abfrage (SUM() je Monat ueber
    eine dedupliziere Subquery) - jetzt wie get_report_gesamt_monthly_
    summary() in Python, damit der validierte PDF-Zollbetrag pro Entry+HTS
    (siehe _build_pdf_duty_hts_index()/_apply_pdf_duty_rebuild(), inkl.
    synthetischer Zeilen fuer komplett fehlende Tarifkategorien) VOR der
    Dedup/Summierung je Zeile greifen kann (in SQL nicht ohne weiteres
    abbildbar)."""
    where_sql, params = _cbp_report_lines_where(
        entry_summary_number, search, entry_nr, entry_datum, hts_code, status)
    cbp_cols = ["entry_summary_number", "entry_summary_line_number", "tariff_ordinal_number",
                "entry_date", "hts_number_full", "line_tariff_goods_value_amount",
                "line_tariff_duty_amount", "line_hmf_amount", "line_mpf_amount"]
    raw_rows = conn.execute(
        f"SELECT {', '.join(cbp_cols)} FROM cbp_report_lines {where_sql}", params).fetchall()
    rows = [dict(zip(cbp_cols, r)) for r in raw_rows]
    pdf_hts_index, pdf_hts_display = _build_pdf_duty_hts_index(conn)
    _apply_pdf_duty_rebuild(rows, pdf_hts_index, pdf_hts_display, hts_code_filter=hts_code)

    dedup = {}
    for row in rows:
        entry_no = row["entry_summary_number"]
        line_no = row["entry_summary_line_number"]
        ordinal = row["tariff_ordinal_number"]
        entry_date = row["entry_date"]
        goods_value = row["line_tariff_goods_value_amount"]
        duty = row["line_tariff_duty_amount"]
        hmf = row["line_hmf_amount"]
        mpf = row["line_mpf_amount"]
        key = (entry_no, line_no, ordinal)
        d = dedup.get(key)
        if d is None:
            dedup[key] = {
                "entry_date": entry_date or "",
                "goods_value": goods_value or 0.0,
                "duty": duty or 0.0,
                "hmf": hmf or 0.0,
                "mpf": mpf or 0.0,
            }
        else:
            if entry_date and (not d["entry_date"] or entry_date < d["entry_date"]):
                d["entry_date"] = entry_date
            d["goods_value"] = max(d["goods_value"], goods_value or 0.0)
            d["duty"] = max(d["duty"], duty or 0.0)
            d["hmf"] = max(d["hmf"], hmf or 0.0)
            d["mpf"] = max(d["mpf"], mpf or 0.0)

    by_month = {}
    for d in dedup.values():
        ym = (d["entry_date"] or "")[:7] or "–"
        m = by_month.setdefault(ym, {
            "year_month": ym, "goods_value_total": 0.0, "duty_total": 0.0,
            "hmf_total": 0.0, "mpf_total": 0.0, "lines_count": 0,
        })
        m["goods_value_total"] += d["goods_value"]
        m["duty_total"] += d["duty"]
        m["hmf_total"] += d["hmf"]
        m["mpf_total"] += d["mpf"]
        m["lines_count"] += 1

    return sorted(by_month.values(), key=lambda m: m["year_month"], reverse=True)


# G-184 (2026-11-17, Nutzer-Wunsch: "Auf Basis CBP-Input Data Details erstelle
# mir bitte eine Report 'Report-Gesamt' im Hauptmenue mit Erweiterung der
# Information auf Material und Lieferanten und Kundenbeziehungen"): neuer
# Report, der dieselben cbp_report_lines-Positionen wie "Details-CBP" zeigt,
# je Zeile aber zusaetzlich um die verknuepfte(n) Material-Nr./Lieferant(en)/
# Kunde(n) angereichert. cbp_report_lines hat selbst KEINE Material-Nr.
# (steht nicht im CBP-Report-Excel-Export) - die Verknuepfung laeuft daher,
# wie schon bei get_process_overview()/get_process_tree() (G-90d/G-180),
# ausschliesslich ueber die eigene(n) PDF-Entry-Summary(s):
#   cbp_report_lines.entry_summary_number
#     == (trennzeichen-normalisiert, _entry_no_bare, wie in get_finance_overview())
#   entries.filer_code_entry_no
#     -> entry_lines.invoice_reference
#       == (_norm_join_key) ==
#     sales_data.vbeln             -> Material + Kunde
#     purchasing_data.referenzbeleg -> Material + Lieferant (+ PO/Menge/Wert/Datum)
#     goods_receipts.referenzbeleg  -> Material + Lieferant (+ PO/Menge/Wert/Datum)
# Ein CBP-Entry kann mehrere Materialien/Kunden/Lieferanten haben (mehrere
# entry_lines-Positionen mit unterschiedlichen Rechnungsreferenzen) - alle
# gefundenen werden dedupliziert und alphabetisch kommagetrennt ausgegeben,
# da cbp_report_lines (Entry-Nr. + Line-Nr. + Ordinal-Nr.) keine feinere
# gemeinsame Granularitaet mit den PDF-Daten hat (dieselbe Einschraenkung wie
# in get_finance_overview() dokumentiert: Entry-Ebene ist das Maximum).
# Ohne jeden Treffer bleibt die Zelle "–" (kein erfundener Wert).
#
# G-185 (2026-11-17, Nutzer-Hinweis: "die Lieferant [sind] in SAP als
# Wareneingang in SAP Migo und die Material Rechnung in Company Code 0440
# erfasst in SAP Miro und dort koennten die Mapping von Material zu
# Lieferanten, Menge Wert und Datum"): purchasing_data (SAP MIRO,
# Rechnungspruefung) wird live nur noch sporadisch aktualisiert (im
# Bestand zuletzt 2025-05-22) - goods_receipts (SAP MIGO, siehe G-89)
# ist dagegen laufend aktuell. Pro Rechnungsreferenz-Schluessel wird daher
# bevorzugt goods_receipts verwendet, purchasing_data nur als Fallback,
# wenn fuer denselben Schluessel KEIN goods_receipts-Treffer existiert -
# beide Quellen werden nie fuer denselben Schluessel summiert (sonst
# Doppelzaehlung von Menge/Wert, da Wareneingang und Rechnungspruefung
# i.d.R. denselben wirtschaftlichen Vorgang an zwei SAP-Prozessschritten
# abbilden). Zusaetzlich zu Material/Lieferant liefert diese Quelle auch
# Bestellnummer (PO), Menge, Wert (je Waehrung) und Wareneingangs-/
# Rechnungsdatum je CBP-Entry.
def _report_gesamt_build_index(conn):
    """Baut einmalig die Verknuepfung {Entry-Nr. (bare): {materialien,
    lieferanten, kunden}} auf - wiederverwendet von get_report_gesamt() und
    get_report_gesamt_filter_options(), damit die (mehrere Tabellen
    umfassende) Zuordnung nicht pro Zeile neu berechnet wird."""
    entry_rows = conn.execute(
        "SELECT id, filer_code_entry_no FROM entries "
        "WHERE filer_code_entry_no IS NOT NULL AND filer_code_entry_no != '' "
        "AND (document_type IS NULL OR document_type != 'bill')"
    ).fetchall()
    bare_by_entry_id = {}
    for _eid, _no in entry_rows:
        bare = _entry_no_bare(_no)
        if bare:
            bare_by_entry_id[_eid] = bare

    line_rows = conn.execute(
        "SELECT entry_id, invoice_reference FROM entry_lines "
        "WHERE invoice_reference IS NOT NULL AND invoice_reference != ''"
    ).fetchall()
    invkeys_by_bare = {}
    for _entry_id, _inv_ref in line_rows:
        bare = bare_by_entry_id.get(_entry_id)
        key = _norm_join_key(_inv_ref)
        if bare and key:
            invkeys_by_bare.setdefault(bare, set()).add(key)

    sd_rows = conn.execute(
        "SELECT vbeln, matnr, material_text, kunnr, kunde_name FROM sales_data"
    ).fetchall()
    sales_by_vkey = {}
    for _vbeln, _matnr, _mtext, _kunnr, _kname in sd_rows:
        vkey = _norm_join_key(_vbeln)
        if not vkey:
            continue
        sales_by_vkey.setdefault(vkey, []).append({
            "matnr": _matnr or "", "material_text": _mtext or "",
            "kunnr": _kunnr or "", "kunde_name": _kname or "",
        })

    pd_rows = conn.execute(
        "SELECT referenzbeleg, matnr, material_text, lifnr, lieferant_name, "
        "bestellung, menge, einheit, betrag, waehrung, rechnungsdatum "
        "FROM purchasing_data WHERE referenzbeleg IS NOT NULL AND referenzbeleg != ''"
    ).fetchall()
    pd_by_rkey = {}
    for _refbeleg, _matnr, _mtext, _lifnr, _lname, _best, _menge, _einh, _betrag, _waehr, _datum in pd_rows:
        rkey = _norm_join_key(_refbeleg)
        if not rkey:
            continue
        pd_by_rkey.setdefault(rkey, []).append({
            "matnr": _matnr or "", "material_text": _mtext or "",
            "lifnr": _lifnr or "", "lieferant_name": _lname or "",
            "bestellung": _best or "", "menge": _menge, "einheit": _einh or "",
            "betrag": _betrag, "waehrung": _waehr or "", "datum": _datum or "",
        })

    # G-185: goods_receipts (SAP MIGO) - bevorzugte, weil aktuelle Quelle;
    # dieselben Felder wie purchasing_data, Datum heisst dort "budat" statt
    # "rechnungsdatum".
    gr_rows = conn.execute(
        "SELECT referenzbeleg, matnr, material_text, lifnr, lieferant_name, "
        "bestellung, menge, einheit, betrag, waehrung, budat "
        "FROM goods_receipts WHERE referenzbeleg IS NOT NULL AND referenzbeleg != ''"
    ).fetchall()
    gr_by_rkey = {}
    for _refbeleg, _matnr, _mtext, _lifnr, _lname, _best, _menge, _einh, _betrag, _waehr, _datum in gr_rows:
        rkey = _norm_join_key(_refbeleg)
        if not rkey:
            continue
        gr_by_rkey.setdefault(rkey, []).append({
            "matnr": _matnr or "", "material_text": _mtext or "",
            "lifnr": _lifnr or "", "lieferant_name": _lname or "",
            "bestellung": _best or "", "menge": _menge, "einheit": _einh or "",
            "betrag": _betrag, "waehrung": _waehr or "", "datum": _datum or "",
        })

    index = {}
    for bare, invkeys in invkeys_by_bare.items():
        materialien = {}   # matnr -> material_text
        kunden = {}        # kunnr -> kunde_name
        lieferanten = {}   # lifnr -> lieferant_name
        bestellungen = set()
        menge_by_einheit = {}
        wert_by_waehrung = {}
        daten = set()
        # G-225 (2026-11-24, Nutzer-Fund "kleiner Kunde zeigt grosse
        # Zollbetraege"): invkeys ist ein set() - unsortiert iteriert haette
        # die EINFUEGE-Reihenfolge von materialien/kunden unten von Python's
        # (pro Prozess zufaelligem) String-Hash abgehangen. Bei einem Entry
        # mit Material MEHRERER Kunden (konsolidierte Sendung) entschied das
        # zufaellig, welcher Kunde in _scan_cbp_report_lines_zellen() als
        # "erster Treffer" den GESAMTEN Zollbetrag der Zeile bekommt - bei
        # jedem Orchestrator-Neustart potenziell ein anderer (bestaetigt an
        # Entry U5216570957/U5216572516: Anderson Pack. und Mercury Marine
        # tauschten die Betraege 126.613,00 / 55.640,50 zwischen Prozess-
        # Laeufen). sorted() macht die Reihenfolge reproduzierbar - behebt
        # NUR die Zufaelligkeit (Schritt 1/2), nicht die eigentliche Frage,
        # wie der Betrag korrekt auf mehrere Kunden aufzuteilen waere
        # (Schritt 2, noch zu klaeren).
        for key in sorted(invkeys):
            for row in sales_by_vkey.get(key, []):
                if row["matnr"]:
                    materialien.setdefault(row["matnr"], row["material_text"])
                if row["kunnr"] or row["kunde_name"]:
                    kunden.setdefault(row["kunnr"] or row["kunde_name"], row["kunde_name"] or row["kunnr"])
            # G-185: pro Schluessel goods_receipts bevorzugen, purchasing_data
            # nur als Fallback - NIE beide summieren (Doppelzaehlung).
            source_rows = gr_by_rkey.get(key) or pd_by_rkey.get(key) or []
            for row in source_rows:
                if row["matnr"]:
                    materialien.setdefault(row["matnr"], row["material_text"])
                if row["lifnr"] or row["lieferant_name"]:
                    lieferanten.setdefault(row["lifnr"] or row["lieferant_name"], row["lieferant_name"] or row["lifnr"])
                if row["bestellung"]:
                    bestellungen.add(row["bestellung"])
                if row["menge"] is not None:
                    menge_by_einheit[row["einheit"]] = menge_by_einheit.get(row["einheit"], 0.0) + row["menge"]
                if row["betrag"] is not None:
                    wert_by_waehrung[row["waehrung"]] = wert_by_waehrung.get(row["waehrung"], 0.0) + row["betrag"]
                if row["datum"]:
                    daten.add(_report_gesamt_fmt_datum(row["datum"]))
        if materialien or kunden or lieferanten:
            index[bare] = {
                "materialien": materialien, "kunden": kunden, "lieferanten": lieferanten,
                "bestellungen": bestellungen, "menge_by_einheit": menge_by_einheit,
                "wert_by_waehrung": wert_by_waehrung, "daten": daten,
            }
    return index


def _report_gesamt_join_labels(d):
    """{'089...': 'Material-Text', ...} -> 'Material-Text (089...), ...'
    (alphabetisch nach Code), oder '–' wenn leer."""
    if not d:
        return "–"
    parts = []
    for code in sorted(d.keys()):
        name = (d[code] or "").strip()
        parts.append(f"{name} ({code})" if name else code)
    return ", ".join(parts)


def _report_gesamt_fmt_datum(s):
    """'20260918' -> '18.09.2026' (SAP-Datumsformat YYYYMMDD -> deutsch);
    unveraendert zurueck, wenn das Format nicht passt."""
    s = (s or "").strip()
    if len(s) == 8 and s.isdigit():
        return f"{s[6:8]}.{s[4:6]}.{s[0:4]}"
    return s


def _report_gesamt_fmt_amount_de(value):
    """1234.5 -> '1.234,50' (deutsches Zahlenformat: Punkt als Tausender-,
    Komma als Dezimaltrennzeichen)."""
    try:
        v = float(value)
    except (TypeError, ValueError):
        return str(value) if value is not None else ""
    s = f"{v:,.2f}"
    return s.replace(",", "§").replace(".", ",").replace("§", ".")


def _report_gesamt_join_plain(items):
    """{'5500001386', ...} -> '5500001386, ...' (alphabetisch), oder '–'
    wenn leer."""
    parts = sorted(x for x in items if x)
    return ", ".join(parts) if parts else "–"


def _report_gesamt_join_menge(menge_by_einheit):
    """{'EA': 63360.0, ...} -> '63.360,00 EA, ...' (alphabetisch nach
    Einheit), oder '–' wenn leer."""
    if not menge_by_einheit:
        return "–"
    parts = []
    for einheit in sorted(menge_by_einheit.keys()):
        label = f"{_report_gesamt_fmt_amount_de(menge_by_einheit[einheit])} {einheit}".strip()
        parts.append(label)
    return ", ".join(parts)


def _report_gesamt_join_wert(wert_by_waehrung):
    """{'USD': 91872.0, ...} -> '91.872,00 USD, ...' (alphabetisch nach
    Waehrung), oder '–' wenn leer."""
    if not wert_by_waehrung:
        return "–"
    parts = []
    for waehrung in sorted(wert_by_waehrung.keys()):
        label = f"{_report_gesamt_fmt_amount_de(wert_by_waehrung[waehrung])} {waehrung}".strip()
        parts.append(label)
    return ", ".join(parts)


# G-188 (2026-11-17, Nutzer-Hinweis: "fuer die Entry Number U5216588892
# gibt es keine Zuordnung fuer Material und Lieferanten und so weiter. Alle
# Produkte aus Catensys Slovakia, ist der Lieferant Catensys Germany GmbH"
# - per Rueckfrage erweitert zur vollstaendigen Konzern-Mapping-Tabelle):
# bei mehreren Catensys-Konzern-Herstellern (siehe manufacturer_name in
# cbp_report_lines) wird die Rechnung konzernintern ueber eine ANDERE
# Catensys-Gesellschaft gestellt als diejenige, die laut CBP/ACE-Report das
# Material tatsaechlich hergestellt/versendet hat. Diese Rechnungs-/
# Lieferant-Gesellschaft ist in SAP (purchasing_data/goods_receipts) meist
# noch nicht synchronisiert (Pruefung 2026-11-17: 854 von 873 betroffenen
# Entries ohne jeden SAP-Treffer) und bliebe daher ohne diese Regel
# dauerhaft "-". Fallback NUR fuer die Lieferant-Spalte (Material/Kunde/
# Bestellung/Menge/Wert/Datum bleiben unbekannt, da aus der Manufacturer-
# Zuordnung allein nicht ableitbar) und NUR, wenn kein echter SAP-Treffer
# existiert (siehe Einsatzstelle unten in _report_gesamt_filtered_rows()).
# Buchungskreise (BuKr) laut Nutzer-Angabe (nur zur Dokumentation hier, in
# der Anzeige NICHT verwendet - ein BuKr ist kein Lieferantenkonto):
#   0437 CATENSYS SLOVAKIA, SPOL S.R.O.      -> 0435 CATENSYS GERMANY GMBH
#   0435 CATENSYS GERMANY GMBH               -> 0435 CATENSYS GERMANY GMBH (selbst)
#   0334 CATENSYS FRANCE SAS                 -> 0334 CATENSYS FRANCE SAS (selbst)
#   0436 CATENSYS CHAIN DRIVE NANJING CO LTD -> 0436 CATENSYS CHAIN DRIVE NANJING CO LTD (selbst)
#   0436 CATENSYS CHINA                      -> 0436 CATENSYS CHAIN DRIVE NANJING CO LTD
#   0436 CATENSYS CHAIN DRIVE SYSTEMS        -> 0436 CATENSYS CHAIN DRIVE NANJING CO LTD
def _report_gesamt_norm_mfr_name(name):
    """Normalisiert manufacturer_name fuer den Vergleich mit der Konzern-
    Mapping-Tabelle (Gross-/Kleinschreibung, mehrfache Leerzeichen)."""
    return re.sub(r"\s+", " ", (name or "").strip().upper())


_REPORT_GESAMT_IC_LIEFERANT_FALLBACK = {
    _report_gesamt_norm_mfr_name("CATENSYS SLOVAKIA, SPOL S.R.O."): "Catensys Germany GmbH",
    _report_gesamt_norm_mfr_name("CATENSYS GERMANY GMBH"): "Catensys Germany GmbH",
    _report_gesamt_norm_mfr_name("CATENSYS FRANCE SAS"): "Catensys France SAS",
    _report_gesamt_norm_mfr_name("CATENSYS CHAIN DRIVE NANJING CO LTD"): "Catensys Chain Drive Nanjing Co Ltd",
    _report_gesamt_norm_mfr_name("CATENSYS CHINA"): "Catensys Chain Drive Nanjing Co Ltd",
    _report_gesamt_norm_mfr_name("CATENSYS CHAIN DRIVE SYSTEMS"): "Catensys Chain Drive Nanjing Co Ltd",
}


def _report_gesamt_filtered_rows(conn, entry_summary_number=None, search="",
                                  entry_nr="", entry_datum="", hts_code="", status="",
                                  matnr="", lieferant="", kunde="", entry_jahr="", entry_monat=""):
    """Gemeinsame Kernlogik von get_report_gesamt() und (G-187)
    get_report_gesamt_monthly_summary(): SQL-Filter + Material/Lieferant/
    Kunde-Anreicherung + Teilstring-Filter auf der Anreicherung - OHNE
    Pagination/Summierung, damit beide Funktionen exakt dieselbe gefilterte
    Zeilenbasis verwenden (sonst koennten Einzelpositionen-Liste und
    Monats-Zusammenfassung bei denselben Filtern unterschiedliche Zeilen
    zugrunde legen)."""
    where_sql, params = _cbp_report_lines_where(
        entry_summary_number, search, entry_nr, entry_datum, hts_code, status,
        entry_jahr, entry_monat)
    cur = conn.execute(
        f"SELECT * FROM cbp_report_lines {where_sql} "
        "ORDER BY entry_summary_number, entry_summary_line_number, tariff_ordinal_number",
        params,
    )
    cols = [d[0] for d in cur.description]
    rows = [dict(zip(cols, row)) for row in cur.fetchall()]

    index = _report_gesamt_build_index(conn)
    # G-190: Entry-Nr. (bare) -> Quelldatei(en) des eigenen PDF-Imports
    # (Dachser) - fuer die neue "PDF-Import"-Abgleich-Spalte.
    pdf_index = _report_gesamt_pdf_import_index(conn)
    # G-219: validierte PDF-Zollbetraege pro Entry+HTS ueberschreiben/
    # ergaenzen cbp_report_lines, wo verfuegbar (siehe Kommentar bei
    # _build_pdf_duty_hts_index()/_apply_pdf_duty_rebuild(), inkl.
    # synthetischer Zeilen fuer komplett fehlende Tarifkategorien) - wirkt
    # hier automatisch auch fuer get_report_gesamt() und
    # get_report_gesamt_monthly_summary() (beide nutzen diese Zeilenbasis).
    # Muss VOR der Schleife unten laufen, damit auch eine neu ergaenzte
    # synthetische Zeile durch dieselbe Material/Lieferant/Kunde-
    # Anreicherung laeuft wie alle anderen Zeilen.
    pdf_hts_index, pdf_hts_display = _build_pdf_duty_hts_index(conn)
    _apply_pdf_duty_rebuild(rows, pdf_hts_index, pdf_hts_display, hts_code_filter=hts_code)
    # G-192: drei weitere, nur einmal pro Aufruf aufgebaute Indizes fuer die
    # neuen Extra-Spalten (siehe Modul-Kommentar oben bei
    # _report_gesamt_join_codes()).
    invoice_ref_index = _report_gesamt_invoice_ref_index(conn)
    hts_rate_index = _report_gesamt_hts_rate_index(conn)
    # G-195-Nachtrag: Fallback-Quelle fuer MatNo.Sap/Material CATSAP ueber
    # sales_data (siehe Modul-Kommentar bei _report_gesamt_sales_material_index()).
    sales_material_index = _report_gesamt_sales_material_index(conn)
    # G-195-Nachtrag: Material->Kunde-Zuordnung (Kundenstamm), jetzt primaere
    # Quelle fuer die Kunde-Spalte (siehe _report_gesamt_kunde_material_index()).
    kunde_material_index = _report_gesamt_kunde_material_index(conn)
    for row in rows:
        bare = _entry_no_bare(row.get("entry_summary_number"))
        # G-219: Zollbetrag-Korrektur/-Ergaenzung ist bereits oben (vor
        # dieser Schleife) ueber _apply_pdf_duty_rebuild() erfolgt.
        hit = index.get(bare) if bare else None
        row["materialien"] = _report_gesamt_join_labels(hit["materialien"]) if hit else "–"
        row["lieferanten"] = _report_gesamt_join_labels(hit["lieferanten"]) if hit else "–"
        row["kunden"] = _report_gesamt_join_labels(hit["kunden"]) if hit else "–"
        row["bestellungen"] = _report_gesamt_join_plain(hit["bestellungen"]) if hit else "–"
        row["wareneingang_menge"] = _report_gesamt_join_menge(hit["menge_by_einheit"]) if hit else "–"
        row["wareneingang_wert"] = _report_gesamt_join_wert(hit["wert_by_waehrung"]) if hit else "–"
        row["wareneingang_datum"] = _report_gesamt_join_plain(hit["daten"]) if hit else "–"
        # G-192: Vendor/Vendor Name und MatNo.Sap/Material CATSAP - dieselben
        # Code->Name-Dicts wie Lieferant/Material oben, nur in Code und Name
        # aufgeteilt (Excel-Spaltenvorlage "Extra-Spalten01.xlsx").
        row["vendor_code"] = _report_gesamt_join_codes(hit["lieferanten"]) if hit else "–"
        row["vendor_name"] = _report_gesamt_join_names(hit["lieferanten"]) if hit else "–"
        row["matno_sap"] = _report_gesamt_join_codes(hit["materialien"]) if hit else "–"
        row["material_catsap"] = _report_gesamt_join_names(hit["materialien"]) if hit else "–"
        # G-195-Nachtrag (Nutzer-Wunsch: "Material Nummer und Bezeichnung
        # anhand die Rechnungsnummer 9xxxxxxx ergaenzen", spaeter erweitert
        # um "PO, Menge, Wert und Datum ueberall ergaenzen" - PO
        # ausgenommen, siehe _report_gesamt_sales_material_index()):
        # FALLBACK ueber sales_data (SD-Faktura), wenn kein echter
        # SAP-Wareneingang vorliegt. Typischer Fall: Intercompany-
        # Lieferungen (G-188-Lieferant-Fallback-Zeilen), fuer die es keinen
        # eigenen Einkaufsbeleg gibt.
        hts_digits = _report_gesamt_hts_digits(row.get("hts_number_full"))
        sd_hit = sales_material_index.get((bare, hts_digits)) if bare and hts_digits else None
        sd_mats = sd_hit["materialien"] if sd_hit else None
        if row["matno_sap"] == "–" and sd_mats:
            row["matno_sap"] = _report_gesamt_join_codes(sd_mats)
            row["material_catsap"] = _report_gesamt_join_names(sd_mats)
        if row["wareneingang_menge"] == "–" and sd_hit and sd_hit["menge_by_einheit"]:
            row["wareneingang_menge"] = _report_gesamt_join_menge(sd_hit["menge_by_einheit"])
        if row["wareneingang_wert"] == "–" and sd_hit and sd_hit["wert_by_waehrung"]:
            row["wareneingang_wert"] = _report_gesamt_join_wert(sd_hit["wert_by_waehrung"])
        if row["wareneingang_datum"] == "–" and sd_hit and sd_hit["daten"]:
            row["wareneingang_datum"] = _report_gesamt_join_plain(sd_hit["daten"])
        # G-195-Nachtrag (Nutzer-Wunsch: "0440 verkauft an externe Kunden
        # (Ford Motor, GM, etc.) und nicht sich selbst - Kundenzuordnung
        # findet man anhand Material Nummer ... Mapping"): Kunde wird JETZT
        # primaer ueber die gepflegte Material->Kunde-Zuordnung bestimmt
        # (Stammdaten "Kundenstamm (Material-Zuordnung)"), nicht mehr nur
        # ueber den SD-Faktura-Treffer (sales_data) - der liefert bei
        # Intercompany-Lieferungen faelschlich die eigene Gesellschaft
        # (Catensys US) als "Kunde", siehe Kommentar bei
        # _report_gesamt_kunde_material_index(). Fallback auf die bisherige
        # Logik (sales_data-Treffer bzw. weiter unten G-191-Importer-of-
        # Record), wenn fuer KEINES der Materialien dieser Zeile eine
        # Kundenstamm-Zuordnung existiert.
        effective_mats = (hit["materialien"] if hit and hit.get("materialien") else None) or sd_mats or {}
        mat_kunden = {}
        for _mcode in effective_mats:
            _k = kunde_material_index.get(_mcode)
            if _k and _k[0]:
                mat_kunden[_k[0]] = _k[1] or _k[0]
        if mat_kunden:
            row["kunden"] = _report_gesamt_join_labels(mat_kunden)
        elif row["kunden"] != "–" and "catensys" in row["kunden"].lower():
            # G-195-Nachtrag (Nutzer-Hinweis: "Es kann nicht als Kunde die
            # Gesellschaft selbe sein (Catensys US)"): fuer dieses Material
            # gibt es (noch) KEINE Kundenstamm-Zuordnung (mat_kunden leer) -
            # die alte sales_data-Logik wuerde hier auf die Konzern-eigene
            # Intercompany-Gegenseite zurueckfallen (z.B. Catensys US selbst,
            # aber auch jede andere Konzerngesellschaft - Catensys Germany,
            # Slovakia, India, Korea, France, Chain Drive Nanjing, siehe
            # sales_data.kunde_name-Stichprobe 2026-11-18). Das ist in JEDEM
            # Fall falsch (keine Konzerngesellschaft ist der tatsaechliche
            # externe Endkunde) - daher lieber "-" (unbekannt) als ein
            # garantiert falscher Wert. Die eigentliche Loesung ist, das
            # fehlende Material in "Stammdaten -> Kundenstamm
            # (Material-Zuordnung)" zu ergaenzen (siehe mat_kunden oben).
            row["kunden"] = "–"
        # G-192: InvoiceDoc Value / Doc. Currency - derselbe wert_by_waehrung
        # wie die kombinierte Wert-Spalte oben, nur in Betrag und Waehrung
        # aufgeteilt (Nutzer-Entscheidung auf Rueckfrage: "Vorhandenen
        # SAP-Wert aufteilen"). Ergaenzend zur bestehenden "Wert"-Spalte, die
        # unveraendert bleibt (andere Teile der Oberflaeche nutzen weiterhin
        # die kombinierte Darstellung).
        row["invoicedoc_value"] = _report_gesamt_join_wert_betrag(hit["wert_by_waehrung"]) if hit else "–"
        row["doc_currency"] = _report_gesamt_join_wert_waehrung(hit["wert_by_waehrung"]) if hit else "–"
        # G-195-Nachtrag: dieselbe sales_data-Fallback-Quelle wie oben
        # (Menge/Wert/Datum) auch fuer die gesplitteten InvoiceDoc-Value/
        # Doc.-Currency-Spalten (G-192), da beide denselben wert_by_waehrung
        # verwenden.
        if row["invoicedoc_value"] == "–" and sd_hit and sd_hit["wert_by_waehrung"]:
            row["invoicedoc_value"] = _report_gesamt_join_wert_betrag(sd_hit["wert_by_waehrung"])
            row["doc_currency"] = _report_gesamt_join_wert_waehrung(sd_hit["wert_by_waehrung"])
        # G-188: Konzern-Lieferant-Fallback, siehe Modul-Kommentar oben bei
        # _REPORT_GESAMT_IC_LIEFERANT_FALLBACK - nur wenn kein echter
        # SAP-Treffer vorliegt.
        if row["lieferanten"] == "–":
            fallback = _REPORT_GESAMT_IC_LIEFERANT_FALLBACK.get(
                _report_gesamt_norm_mfr_name(row.get("manufacturer_name")))
            if fallback:
                row["lieferanten"] = fallback
                # G-192: Vendor Name soll denselben Konzern-Fallback zeigen
                # wie die kombinierte Lieferant-Spalte; Vendor (Code) bleibt
                # "–", da dafuer kein echter SAP-Lieferantencode bekannt ist.
                row["vendor_name"] = fallback
        pdf_hit = pdf_index.get(bare) if bare else None
        # G-192: Dachser Dokument (Spediteur-Rechnungsnummer) - aus demselben
        # PDF-Import-Treffer wie die PDF-Import-Spalte unten.
        row["dachser_dokument"] = (
            _report_gesamt_join_plain(pdf_hit["dachser_dokumente"]) if pdf_hit else "–"
        )
        # G-192: Invoiceno /Delivery note Origin - unabhaengig vom
        # SAP-Match-Erfolg, siehe Kommentar bei _report_gesamt_invoice_ref_index().
        inv_hit = invoice_ref_index.get(bare) if bare else None
        row["invoiceno_delivery_note"] = _report_gesamt_join_plain(inv_hit) if inv_hit else "–"
        # G-192: Rate (HTS-Zollsatz) - direkter Treffer je Zeile ueber
        # (Entry-Nr., HTS-Nr. dieser Zeile), siehe
        # _report_gesamt_hts_rate_index(). hts_digits wurde bereits oben
        # (G-195-Nachtrag, MatNo.Sap-Fallback) fuer dieselbe Zeile berechnet.
        rate_hit = hts_rate_index.get((bare, hts_digits)) if bare and hts_digits else None
        row["rate_hts_zollsatz"] = ", ".join(sorted(rate_hit)) if rate_hit else "–"
        # G-190: Abgleich-Status zum eigenen PDF-Import - unabhaengig von der
        # Material/Lieferant-Anreicherung oben (die haengt zusaetzlich an
        # einer gefundenen Rechnungsreferenz; hier geht es nur darum, ob zur
        # Entry-Nummer ueberhaupt ein eigener PDF-Import existiert).
        if pdf_hit and pdf_hit["source_files"]:
            files = sorted(f for f in pdf_hit["source_files"] if f)
            row["pdf_abgleich"] = "✓ " + (", ".join(files) if files else "vorhanden")
        else:
            row["pdf_abgleich"] = "⚠ kein PDF-Import"
        # G-191 (2026-11-18, Nutzer-Wunsch: Entry U5216586276 - Material/
        # Lieferant/Bestellung/Menge/Wert/Datum bereits ueber den echten
        # SAP-Wareneingang (MIGO) korrekt befuellt, NUR Kunde fehlt mangels
        # sales_data-Treffer; Nutzer-Entscheidung auf Rueckfrage: "Importer
        # of Record" aus dem PDF-Import als Kunde-Ersatzwert anzeigen, wenn
        # kein echter SAP-Kunde gefunden wird - deutlich als solcher
        # gekennzeichnet (kein echter SAP-Kunde, nur die Importeur-Angabe
        # vom CBP Form 7501)."
        if row["kunden"] == "–" and pdf_hit and pdf_hit["importer_names"]:
            row["kunden"] = ", ".join(
                sorted(n + " (Importer of Record)" for n in pdf_hit["importer_names"]))

    def _match(val, needle):
        return not needle or needle.strip().upper() in (val or "").upper()

    if matnr or lieferant or kunde:
        rows = [r for r in rows
                if _match(r["materialien"], matnr)
                and _match(r["lieferanten"], lieferant)
                and _match(r["kunden"], kunde)]
    return rows


def get_report_gesamt(conn, limit=100, offset=0, entry_summary_number=None, search="",
                       entry_nr="", entry_datum="", hts_code="", status="",
                       matnr="", lieferant="", kunde="", entry_jahr="", entry_monat=""):
    """Report-Gesamt (G-184): wie list_cbp_report_lines(), je Zeile
    zusaetzlich um Material/Lieferant/Kunde angereichert (siehe Modul-
    Kommentar oben). matnr/lieferant/kunde filtern NACH der Anreicherung
    (Teilstring, nicht case-sensitiv) - anders als die uebrigen Filter
    (SQL, siehe _cbp_report_lines_where), da die Zuordnung selbst nicht in
    SQL abgebildet ist. Summen/Pagination werden deshalb erst NACH
    Anwendung ALLER Filter berechnet, auf derselben nicht-deduplizierten
    Zeilenbasis wie sum_cbp_report_lines_duty/_goods_value (Konsistenz mit
    der bestehenden Spalten-Summe in Details-CBP).

    entry_jahr/entry_monat (G-186, Nutzer-Wunsch: "Filter für Entry Date
    (nach monate oder/und Jahr)"): SQL-Filter (wie entry_nr/hts_code/status),
    laufen also VOR der Anreicherung und VOR duty_sum/goods_value_sum - die
    Summenzeile zeigt damit automatisch die Summe NUR fuer den gewaehlten
    Jahr/Monat, genau wie bei den anderen Spalten-Filtern.

    Gibt {"total":, "duty_sum":, "goods_value_sum":, "rows":} zurueck -
    Summen ueber ALLE gefilterten Zeilen, nicht nur die aktuelle Seite."""
    rows = _report_gesamt_filtered_rows(
        conn, entry_summary_number, search, entry_nr, entry_datum, hts_code, status,
        matnr, lieferant, kunde, entry_jahr, entry_monat)
    total = len(rows)
    duty_sum = sum((r.get("line_tariff_duty_amount") or 0.0) for r in rows)
    goods_value_sum = sum((r.get("line_tariff_goods_value_amount") or 0.0) for r in rows)
    page = rows[offset:offset + limit]
    return {"total": total, "duty_sum": duty_sum, "goods_value_sum": goods_value_sum, "rows": page}


# G-187 (2026-11-17, Nutzer-Wunsch: "ich moechte aus dem Report welche
# Betraege haben wir im Jahr oder Monat bezahlt haben und soll uebersichtlich
# dargestellt werden"): monatliche Summen (Warenwert/Zollbetrag/HMF/MPF) auf
# Report-Gesamt's gefilterter+angereicherter Zeilenbasis (inkl. Material/
# Lieferant/Kunde-Filter) - analog zu get_cbp_report_lines_monthly_summary()
# in Details-CBP (G-181), inkl. DERSELBEN Dedup-Logik (siehe dortiger
# Kommentar: eine Tarif-Position erscheint einmal JE House-BOL-Nr. mit
# identischem Betrag - ohne Dedup wuerde derselbe gezahlte Zoll mehrfach
# gezaehlt). Da Report-Gesamt's Material/Lieferant/Kunde-Filter NICHT in SQL
# abgebildet ist (siehe _report_gesamt_filtered_rows()), kann hier nicht wie
# bei get_cbp_report_lines_monthly_summary() per SQL GROUP BY dedupliziert
# werden - die Dedup laeuft stattdessen in Python, auf derselben gefilterten
# Zeilenbasis wie get_report_gesamt().
def get_report_gesamt_monthly_summary(conn, entry_summary_number=None, search="",
                                       entry_nr="", entry_datum="", hts_code="", status="",
                                       matnr="", lieferant="", kunde="", entry_jahr="", entry_monat=""):
    """Liefert [{"year_month": "2026-10", "lines_count": N, "goods_value_total": ...,
    "duty_total": ..., "hmf_total": ..., "mpf_total": ...}, ...] - ein Eintrag
    je Monat (nach entry_date), neueste zuerst, ueber alle Zeilen, die den
    aktuellen Report-Gesamt-Filtern entsprechen (SQL- UND Material/Lieferant/
    Kunde-Filter)."""
    rows = _report_gesamt_filtered_rows(
        conn, entry_summary_number, search, entry_nr, entry_datum, hts_code, status,
        matnr, lieferant, kunde, entry_jahr, entry_monat)

    # Dedup auf echte Positionen (Entry-Nr.+Line-Nr.+Ordinal-Nr.) - MAX() je
    # Betragsfeld (identischer Betrag je House-BOL-Dublette), MIN() fuers
    # Datum, siehe Modul-Kommentar oben (identisch zur SQL-Variante in
    # get_cbp_report_lines_monthly_summary()).
    dedup = {}
    for r in rows:
        key = (r.get("entry_summary_number"), r.get("entry_summary_line_number"),
               r.get("tariff_ordinal_number"))
        entry_date = r.get("entry_date") or ""
        d = dedup.get(key)
        if d is None:
            dedup[key] = {
                "entry_date": entry_date,
                "goods_value": r.get("line_tariff_goods_value_amount") or 0.0,
                "duty": r.get("line_tariff_duty_amount") or 0.0,
                "hmf": r.get("line_hmf_amount") or 0.0,
                "mpf": r.get("line_mpf_amount") or 0.0,
            }
        else:
            if entry_date and (not d["entry_date"] or entry_date < d["entry_date"]):
                d["entry_date"] = entry_date
            d["goods_value"] = max(d["goods_value"], r.get("line_tariff_goods_value_amount") or 0.0)
            d["duty"] = max(d["duty"], r.get("line_tariff_duty_amount") or 0.0)
            d["hmf"] = max(d["hmf"], r.get("line_hmf_amount") or 0.0)
            d["mpf"] = max(d["mpf"], r.get("line_mpf_amount") or 0.0)

    by_month = {}
    for d in dedup.values():
        ym = (d["entry_date"] or "")[:7] or "–"
        m = by_month.setdefault(ym, {
            "year_month": ym, "goods_value_total": 0.0, "duty_total": 0.0,
            "hmf_total": 0.0, "mpf_total": 0.0, "lines_count": 0,
        })
        m["goods_value_total"] += d["goods_value"]
        m["duty_total"] += d["duty"]
        m["hmf_total"] += d["hmf"]
        m["mpf_total"] += d["mpf"]
        m["lines_count"] += 1

    return sorted(by_month.values(), key=lambda m: m["year_month"], reverse=True)


def get_report_gesamt_filter_options(conn):
    """Vorschlagslisten fuer die Spalten-Filter im 'Report-Gesamt'-Tab -
    dieselben wie get_cbp_report_lines_filter_options() (Entry-Nr./-Datum/
    HTS-Code/Status), zusaetzlich Material/Lieferant/Kunde aus dem
    Verknuepfungs-Index (G-184), als dieselben 'Name (Code)'-Label-Strings,
    nach denen get_report_gesamt() auch filtert."""
    base = get_cbp_report_lines_filter_options(conn)
    index = _report_gesamt_build_index(conn)
    materialien = set()
    lieferanten = set()
    kunden = set()
    for hit in index.values():
        for code, name in hit["materialien"].items():
            materialien.add(_report_gesamt_join_labels({code: name}))
        for code, name in hit["lieferanten"].items():
            lieferanten.add(_report_gesamt_join_labels({code: name}))
        for code, name in hit["kunden"].items():
            kunden.add(_report_gesamt_join_labels({code: name}))
    base["matnr"] = sorted(materialien)
    # G-188: Konzern-Lieferant-Fallback-Namen zusaetzlich in die
    # Vorschlagsliste aufnehmen, auch wenn sie (noch) in keinem echten
    # SAP-Treffer vorkommen - sonst waeren sie im Lieferant-Filter-Dropdown
    # nicht auswaehlbar, obwohl sie in der Spalte erscheinen koennen.
    base["lieferant"] = sorted(lieferanten | set(_REPORT_GESAMT_IC_LIEFERANT_FALLBACK.values()))
    # G-191: ebenso die "Importer of Record"-Kunde-Fallback-Namen aus dem
    # PDF-Import - dieselbe Begruendung wie beim Lieferant-Fallback oben.
    pdf_index = _report_gesamt_pdf_import_index(conn)
    importer_fallback_labels = {
        n + " (Importer of Record)"
        for hit in pdf_index.values()
        for n in hit["importer_names"]
    }
    base["kunde"] = sorted(kunden | importer_fallback_labels)
    return base


# G-190 (2026-11-18, Nutzer-Wunsch: "der neue Report 'PDF-CBP-Abgleich' ist
# nicht notwendig. bitte das Report loeschen. Bitte in Report
# 'Report-Gesamt' einen neuen Spalte einfuegen und den Abgleich Status zu
# PDF Import ergaenzen"): der eigenstaendige G-189-Tab "PDF-CBP-Abgleich"
# wurde wieder entfernt (siehe main.py und cockpit/us-tariff-abgleich.html -
# geloescht); stattdessen traegt Report-Gesamt selbst jetzt eine zusaetzliche
# Spalte "PDF-Import", die je Zeile zeigt, ob zur Entry-Nummer ein eigener
# PDF-Import (Dachser, entries-Tabelle) existiert - dieselbe Bindestrich-
# Normalisierung (_entry_no_bare) wie beim (entfernten) G-189-Report.
def _report_gesamt_importer_of_record_name(raw):
    """Extrahiert nur den Firmennamen aus dem mehrzeiligen PDF-Feld
    'importer_of_record_name_address' (Zeilen durch '|' getrennt, erste
    Zeile ist der Name, Rest ist die - teils unvollstaendig OCR-gelesene -
    Adresse) - fuer den G-191-Kunde-Fallback."""
    if not raw:
        return ""
    return (raw.split("|")[0] or "").strip()


def _report_gesamt_pdf_import_index(conn):
    """Baut {Entry-Nr. (bare): {"source_files": {...}, "importer_names": {...},
    "dachser_dokumente": {...}}} aus den PDF-Importen (entries, OHNE
    document_type='bill' - das sind eigene Spediteur-Rechnungen und keine
    Entry Summaries) - fuer die PDF-Import-Spalte (G-190), den Kunde-Fallback
    ueber 'Importer of Record' (G-191, siehe dortiger Kommentar bei
    _report_gesamt_filtered_rows) und die Spalte 'Dachser Dokument' (G-192,
    Nutzer-Wunsch: Excel-Spaltenvorlage 'Extra-Spalten01.xlsx' - die
    Spediteur-Rechnungsnummer von Dachser) in Report-Gesamt."""
    rows = conn.execute(
        "SELECT filer_code_entry_no, source_file, importer_of_record_name_address, "
        "spediteur_invoice_no "
        "FROM entries "
        "WHERE filer_code_entry_no IS NOT NULL AND filer_code_entry_no != '' "
        "AND (document_type IS NULL OR document_type != 'bill')"
    ).fetchall()
    index = {}
    for filer_no, source_file, importer_raw, spediteur_invoice_no in rows:
        bare = _entry_no_bare(filer_no)
        if not bare:
            continue
        entry = index.setdefault(bare, {
            "source_files": set(), "importer_names": set(), "dachser_dokumente": set(),
        })
        entry["source_files"].add(source_file or "")
        importer_name = _report_gesamt_importer_of_record_name(importer_raw)
        if importer_name:
            entry["importer_names"].add(importer_name)
        if spediteur_invoice_no:
            entry["dachser_dokumente"].add(spediteur_invoice_no.strip())
    return index


# G-192 (2026-11-18, Nutzer-Wunsch: "bitte ergaenze mir diese Spalten im
# Report 'Report-Gesamt'", Excel-Spaltenvorlage "Extra-Spalten01.xlsx"):
# neun zusaetzliche Spalten. Drei der 16 Vorlagen-Spalten ("Entry Document",
# "PO/ OrderNo.", "Quantity 06.2025 DACHSER") entsprechen 1:1 bereits
# vorhandenen Spalten (Entry Summary Number, Bestellung (PO), Menge) und
# wurden auf Nutzer-Prinzip ("falls eine bestehende Spalte... dann keine
# Duplikat machen", zur Rueckfrage zu "Vendor oigin" geaeussert, hier
# konsequent auf alle drei offensichtlichen Dubletten angewendet) NICHT
# zusaetzlich angelegt. "Vendor oigin (O)"/"(E)" entfallen explizit auf
# Nutzer-Wunsch (Dubletten zu Country of Origin/Export Code). "Local Value
# SAP"/"Local Currency" sind NOCH NICHT umgesetzt - Nutzer hat eine
# Datenquelle dafuer angekuendigt, aber noch nicht benannt (Stand
# 2026-11-18).
def _report_gesamt_join_codes(d):
    """{'100234': 'L.G. Balakrishnan...', ...} -> '100234, ...' (nur Codes,
    alphabetisch), oder '–' wenn leer. Fuer die Spalten 'Vendor' und
    'MatNo.Sap' (G-192) - dieselben Code->Name-Dicts wie
    _report_gesamt_join_labels(), aber nur die Codes."""
    if not d:
        return "–"
    return ", ".join(sorted(d.keys()))


def _report_gesamt_join_names(d):
    """{'100234': 'L.G. Balakrishnan...', ...} -> 'L.G. Balakrishnan..., ...'
    (nur Namen, alphabetisch nach Code sortiert - dieselbe Reihenfolge wie
    _report_gesamt_join_codes(), damit Code und Name an derselben Position
    zusammengehoeren). Fuer die Spalten 'Vendor Name' und 'Material CATSAP'
    (G-192), oder '–' wenn leer."""
    if not d:
        return "–"
    parts = [(d[code] or "").strip() or code for code in sorted(d.keys())]
    return ", ".join(parts)


def _report_gesamt_join_wert_betrag(wert_by_waehrung):
    """Wie _report_gesamt_join_wert(), aber NUR die Betraege ohne
    Waehrungs-Kuerzel - fuer die Spalte 'InvoiceDoc Value' (G-192,
    Nutzer-Entscheidung auf Rueckfrage: 'Vorhandenen SAP-Wert aufteilen').
    Dieselbe Reihenfolge (alphabetisch nach Waehrung) wie
    _report_gesamt_join_wert_waehrung(), damit Betrag und Waehrung an
    derselben Position zusammengehoeren."""
    if not wert_by_waehrung:
        return "–"
    return ", ".join(
        _report_gesamt_fmt_amount_de(wert_by_waehrung[w]) for w in sorted(wert_by_waehrung.keys())
    )


def _report_gesamt_join_wert_waehrung(wert_by_waehrung):
    """Wie _report_gesamt_join_wert(), aber NUR die Waehrungs-Kuerzel - fuer
    die Spalte 'Doc. Currency' (G-192). Siehe Kommentar bei
    _report_gesamt_join_wert_betrag()."""
    if not wert_by_waehrung:
        return "–"
    parts = sorted(w for w in wert_by_waehrung.keys() if w)
    return ", ".join(parts) if parts else "–"


def _report_gesamt_invoice_ref_index(conn):
    """Baut {Entry-Nr. (bare): {Rechnungs-/Lieferschein-Nr., ...}} direkt aus
    entry_lines.invoice_reference (PDF-Import) - fuer die Spalte 'Invoiceno
    /Delivery note Origin' (G-192). Bewusst UNABHAENGIG vom SAP-Match-Erfolg
    in _report_gesamt_build_index() (dort dient dieselbe Rechnungsreferenz
    nur als Verknuepfungs-Schluessel zu sales_data/purchasing_data/
    goods_receipts, nicht als eigene Anzeigespalte) - die Rechnungsnummer
    selbst steht schon direkt im PDF, auch ohne SAP-Treffer."""
    rows = conn.execute(
        "SELECT e.filer_code_entry_no, el.invoice_reference "
        "FROM entry_lines el JOIN entries e ON el.entry_id = e.id "
        "WHERE el.invoice_reference IS NOT NULL AND el.invoice_reference != ''"
    ).fetchall()
    index = {}
    for entry_no, inv_ref in rows:
        bare = _entry_no_bare(entry_no)
        if not bare or not (inv_ref or "").strip():
            continue
        index.setdefault(bare, set()).add(inv_ref.strip())
    return index


def _report_gesamt_hts_digits(s):
    """HTS-Nr. auf reine Ziffern reduziert, fuer den Vergleich zwischen
    cbp_report_lines.hts_number_full ('8409919990', bereits ohne Punkte) und
    entry_lines.htsus_no ('8409.91.9990', mit Punkten) - G-192."""
    return re.sub(r"[^0-9]", "", s or "")


def _report_gesamt_hts_rate_index(conn):
    """Baut {(Entry-Nr. bare, HTS-Nr. nur Ziffern): {Zollsatz-Text, ...}} aus
    entry_lines.htsus_rate (PDF-Import) - fuer die Spalte 'Rate' (G-192,
    Nutzer-Entscheidung auf Rueckfrage: 'HTS-Zollsatz verwenden').
    cbp_report_lines (die Grundlage von Report-Gesamt) hat selbst KEINEN
    Zollsatz-Prozentwert, nur Dollar-Betraege (line_tariff_duty_amount) - der
    Prozentsatz (z.B. '25%', 'FREE', '0,3464%' bei MPF) existiert nur auf der
    PDF-Seite. Stichprobe 2026-11-18: ca. 54% der cbp_report_lines-Zeilen
    finden so einen Treffer (Rest: kein PDF-Import zu dem Entry, oder
    HTS-Code im PDF ohne erkannten Zollsatz); bei davon ca. 3% mehreren
    unterschiedlichen Werten fuer denselben Schluessel werden alle
    kommagetrennt angezeigt, analog zum Muster bei Material/Lieferant/
    Kunde."""
    rows = conn.execute(
        "SELECT e.filer_code_entry_no, el.htsus_no, el.htsus_rate "
        "FROM entry_lines el JOIN entries e ON el.entry_id = e.id "
        "WHERE el.htsus_no IS NOT NULL AND el.htsus_no != '' "
        "AND el.htsus_rate IS NOT NULL AND el.htsus_rate != ''"
    ).fetchall()
    index = {}
    for entry_no, hts, rate in rows:
        bare = _entry_no_bare(entry_no)
        digits = _report_gesamt_hts_digits(hts)
        if not bare or not digits:
            continue
        index.setdefault((bare, digits), set()).add(rate)
    return index


def _report_gesamt_sales_material_index(conn):
    """G-195-Nachtrag (Nutzer-Wunsch: 'bitte die Material Nummer und
    Bezeichnung anhand die Rechnungsnummer 9xxxxxxx ergaenzen', spaeter
    erweitert um 'mit die Felder PO, Menge wert und Datum ueberall
    ergaenzen' - PO ausgenommen, siehe Rueckfrage/Nutzer-Entscheidung
    unten): baut {(Entry-Nr. bare, HTS-Nr. nur Ziffern): {
        "materialien": {matnr: material_text, ...},
        "menge_by_einheit": {einheit: summe, ...},
        "wert_by_waehrung": {waehrung: summe, ...},
        "daten": {date_str, ...},
    }} als FALLBACK-Quelle fuer MatNo.Sap/Material CATSAP (G-192) sowie
    Menge/Wert/Datum (die bestehende "Wareneingang"-Spalten-Trias, bisher
    ausschliesslich aus purchasing_data/goods_receipts gespeist), wenn kein
    echter SAP-Wareneingang vorliegt.

    Betrifft vor allem Intercompany-Lieferungen (z.B. Catensys Germany ->
    Catensys US, Rechnungen beginnend mit '90') - dafuer existiert kein
    eigener Einkaufsbeleg (daher auch der G-188-Lieferant-Fallback), wohl
    aber eine SD-Faktura in sales_data mit Material-/Mengen-/Wert-/
    Datumsangabe.

    BESTELLUNG (PO) bleibt bewusst AUSSEN VOR: sales_data hat kein Feld,
    das einer echten Einkaufs-Bestellnummer entspricht (nur
    referenzbeleg/lieferschein = Lieferschein-Nr., die bereits in der
    Spalte 'Invoiceno/Delivery note Origin' auftaucht) - Nutzer-Entscheidung
    auf Rueckfrage: 'PO leer lassen'.

    Verknuepfung ueber denselben bereits etablierten Weg wie G-90d/G-95
    (siehe Kommentar bei _norm_join_key()): entry_lines.invoice_reference
    == sales_data.vbeln, PRO ZEILE (ueber die HTS-Nr. derselben entry_lines-
    Zeile, analog zu _report_gesamt_hts_rate_index() oben) - nicht ueber den
    entry-weiten Satz aus _report_gesamt_invoice_ref_index(), damit bei
    mehreren Rechnungsnummern je Entry nicht versehentlich Material/Menge/
    Wert/Datum aus einer anderen Zeile/Rechnung zugeordnet wird."""
    vbeln_to_rows = {}
    for vbeln, matnr, material_text, menge, einheit, betrag, waehrung, fakturadatum in conn.execute(
        "SELECT vbeln, matnr, material_text, menge, einheit, betrag, waehrung, fakturadatum "
        "FROM sales_data"
    ):
        vkey = _norm_join_key(vbeln)
        if not vkey:
            continue
        vbeln_to_rows.setdefault(vkey, []).append({
            "matnr": (matnr or "").strip(), "material_text": (material_text or "").strip(),
            "menge": menge, "einheit": (einheit or "").strip(),
            "betrag": betrag, "waehrung": (waehrung or "").strip(),
            "fakturadatum": (fakturadatum or "").strip(),
        })

    index = {}
    rows = conn.execute(
        "SELECT e.filer_code_entry_no, el.htsus_no, el.invoice_reference "
        "FROM entry_lines el JOIN entries e ON el.entry_id = e.id "
        "WHERE el.htsus_no IS NOT NULL AND el.htsus_no != '' "
        "AND el.invoice_reference IS NOT NULL AND el.invoice_reference != ''"
    ).fetchall()
    for entry_no, hts, inv_ref in rows:
        bare = _entry_no_bare(entry_no)
        digits = _report_gesamt_hts_digits(hts)
        if not bare or not digits:
            continue
        vkey = _norm_join_key(inv_ref)
        sd_rows = vbeln_to_rows.get(vkey) if vkey else None
        if not sd_rows:
            continue
        bucket = index.setdefault((bare, digits), {
            "materialien": {}, "menge_by_einheit": {}, "wert_by_waehrung": {}, "daten": set(),
        })
        for r in sd_rows:
            if r["matnr"]:
                bucket["materialien"][r["matnr"]] = r["material_text"]
            if r["menge"] is not None:
                bucket["menge_by_einheit"][r["einheit"]] = bucket["menge_by_einheit"].get(r["einheit"], 0.0) + r["menge"]
            if r["betrag"] is not None:
                bucket["wert_by_waehrung"][r["waehrung"]] = bucket["wert_by_waehrung"].get(r["waehrung"], 0.0) + r["betrag"]
            if r["fakturadatum"]:
                bucket["daten"].add(_report_gesamt_fmt_datum(r["fakturadatum"]))
    return index


def _report_gesamt_kunde_material_index(conn):
    """G-195-Nachtrag (Nutzer-Wunsch: 'Die Gesellschaft 0440 verkauft an
    externen Kunden (z.B Ford Motor, GM, etc) und nicht sich selbst. die
    Kundenzuordnung findet man anhand Material Nummer die nach 0440
    importiert worden sind. Anhand eine Mapping findet fuer jeder Material
    Nr. nur bestimmten Kunden.'): {mat_no_sap: (kunden_nr, sap_customer_name)}
    aus der bereits gepflegten Stammdaten-Zuordnung 'Kundenstamm
    (Material-Zuordnung)' (Tabelle stammdaten_zuord_mat_kd) - DIESELBE
    Tabelle/DASSELBE Prinzip wie bei get_kunde_overview() (G-56) oben.

    Hintergrund des Fehlers, den dies behebt: die bisherige Kunde-Spalte in
    Report-Gesamt kam ausschliesslich aus dem SD-Faktura-Treffer in
    sales_data (ueber entry_lines.invoice_reference). Bei Intercompany-
    Lieferungen referenziert das PDF aber die INTERCOMPANY-Rechnung
    (Catensys Germany (0435) -> Catensys US (0440)) - deren SAP-Kunde ist
    Catensys US SELBST (kunnr 0000103055), nicht der tatsaechliche externe
    Endkunde, an den 0440 das Material danach weiterverkauft. Die
    Material->Kunde-Zuordnung aus dem Kundenstamm ist dagegen genau fuer
    diesen Zweck gepflegt und liefert den richtigen externen Kunden."""
    zuord = {}
    for mat_no, kunden_nr, sap_name in conn.execute(
            "SELECT mat_no_sap, kunden_nr, sap_customer_name FROM stammdaten_zuord_mat_kd"):
        if mat_no and (mat_no or "").strip():
            zuord[mat_no.strip()] = ((kunden_nr or "").strip(), (sap_name or "").strip())
    return zuord


# G-56 (2026-10-16): Nutzer-Wunsch - drei neue Detail-Tabs ("Details-PBC",
# "Details-Kunde", "Details-Zusammenfassung") in der U.S.-Tariff-Seite.
# "Details-Kunde" gruppiert die (per G-55 aus der alten App uebernommene)
# Tariff-Datenbank (stammdaten_db_tariff) nach Kunde - diese Tabelle traegt
# je Zeile bereits sap_customer_no/sap_customer_name (direkt aus SAP), nur
# wo das fehlt (Kopf-/Leerzeilen ohne Materialbezug - gut 20% der Zeilen)
# wird ueber die Material-Nr. im Kundenstamm (stammdaten_zuord_mat_kd)
# nachgeschlagen, derselbe Gedanke wie beim bestehenden Material-Kunde-
# Abgleich. Die eigenen PDF-Importe (entries/entry_lines) tragen dagegen
# KEINE Material-Nr. (steht nicht auf dem CBP Form 7501) und koennen daher
# nicht direkt einem Kunden zugeordnet werden - Kundenbezug kommt in diesem
# Modul ausschliesslich ueber die Tariff-Datenbank.
def get_kunde_overview(conn, search=""):
    """Details-Kunde: stammdaten_db_tariff gruppiert nach Kunde, mit
    Material-Kunde-Fallback fuer Zeilen ohne direkten sap_customer_no.
    G-151: Kundennummern, die zu einer Kundengruppe gehoeren, werden zu
    EINER Zeile unter dem Gruppennamen zusammengefasst (siehe
    _load_kundengruppen())."""
    zuord = {}
    for mat_no, kunden_nr, sap_name in conn.execute(
            "SELECT mat_no_sap, kunden_nr, sap_customer_name FROM stammdaten_zuord_mat_kd"):
        if mat_no:
            zuord[mat_no] = (kunden_nr, sap_name)

    member_to_key, by_key = _load_kundengruppen(conn)

    rows = conn.execute(
        "SELECT entry_no_new, mat_no_sap, sap_customer_no, sap_customer_name, "
        "invoice_doc_value, claim_status, claim_value_1, claim_value_2 "
        "FROM stammdaten_db_tariff").fetchall()

    by_customer = {}
    for (entry_no, mat_no, cust_no, cust_name, inv_val, claim_status,
         cv1, cv2) in rows:
        if cust_no:
            kunden_nr, kundenname = cust_no, (cust_name or "")
        elif mat_no and mat_no in zuord:
            kunden_nr, kundenname = zuord[mat_no]
        else:
            continue  # keine Kundenzuordnung fuer diese Zeile moeglich
        if not kunden_nr:
            continue
        group_key = member_to_key.get(kunden_nr)
        if group_key:
            bucket_key, kundenname = group_key, by_key[group_key]["gruppenname"]
        else:
            bucket_key = kunden_nr
        bucket = by_customer.setdefault(bucket_key, {
            "kunden_nr": bucket_key, "kundenname": kundenname or "",
            "entries": set(), "zeilen": 0,
            "invoice_value_sum": 0.0, "claim_value_sum": 0.0,
            "claim_offen": 0, "claim_erledigt": 0,
        })
        if not bucket["kundenname"] and kundenname:
            bucket["kundenname"] = kundenname
        if entry_no:
            bucket["entries"].add(entry_no)
        bucket["zeilen"] += 1
        iv = _parse_amount_float(inv_val)
        if iv is not None:
            bucket["invoice_value_sum"] += iv
        for cv in (cv1, cv2):
            v = _parse_amount_float(cv)
            if v is not None:
                bucket["claim_value_sum"] += v
        if claim_status and claim_status.strip():
            cs = claim_status.strip().lower()
            if cs in ("erledigt", "done", "closed", "abgeschlossen", "bezahlt"):
                bucket["claim_erledigt"] += 1
            else:
                bucket["claim_offen"] += 1

    search_u = (search or "").strip().upper()
    out = []
    for b in by_customer.values():
        if search_u and search_u not in b["kunden_nr"].upper() and search_u not in b["kundenname"].upper():
            continue
        out.append({
            "kunden_nr": b["kunden_nr"],
            "kundenname": b["kundenname"],
            "entries_count": len(b["entries"]),
            "zeilen_count": b["zeilen"],
            "invoice_value_sum": round(b["invoice_value_sum"], 2),
            "claim_value_sum": round(b["claim_value_sum"], 2),
            "claim_offen": b["claim_offen"],
            "claim_erledigt": b["claim_erledigt"],
        })
    out.sort(key=lambda r: r["entries_count"], reverse=True)
    return out


def list_kunde_rows(conn, kunden_nr, search=""):
    """Drill-down fuer Details-Kunde: alle stammdaten_db_tariff-Zeilen fuer
    einen Kunden (direkt per sap_customer_no ODER ueber den Material-Kunde-
    Fallback aufgeloest - siehe get_kunde_overview()). kunden_nr darf auch
    ein Gruppen-Key "GRP<id>" sein (G-151) - dann werden die Zeilen ALLER
    Mitgliedsnummern der Gruppe zusammen angezeigt."""
    members, _ = resolve_kunden_selector(conn, kunden_nr)
    members_set = set(members) if members else {kunden_nr}

    zuord_mats = set()
    if members:
        placeholders = ", ".join("?" for _ in members)
        for (mat_no,) in conn.execute(
                f"SELECT mat_no_sap FROM stammdaten_zuord_mat_kd WHERE kunden_nr IN ({placeholders})",
                members):
            if mat_no:
                zuord_mats.add(mat_no)

    cols = ["entry_no_new", "mat_no_sap", "sap_customer_no", "sap_customer_name",
            "invoice_doc_value", "doc_currency", "claim_status", "claim_value_1",
            "claim_value_2", "year_month", "line_item", "vendor_name", "quantity"]
    rows = conn.execute(f"SELECT {', '.join(cols)} FROM stammdaten_db_tariff").fetchall()

    search_u = (search or "").strip().upper()
    out = []
    for row in rows:
        d = dict(zip(cols, row))
        matches = (d["sap_customer_no"] in members_set) or (d["mat_no_sap"] in zuord_mats)
        if not matches:
            continue
        if search_u and search_u not in (d["entry_no_new"] or "").upper():
            continue
        out.append(d)
    return out


def get_details_zusammenfassung(conn):
    """Details-Zusammenfassung: Gesamt-Kennzahlen ueber alle Quellen dieses
    Moduls auf einen Blick (eigener PDF-Import, PBC/CBP-Report, Kundenstamm,
    Abweichungsanalyse) - fasst Zahlen zusammen, die einzeln bereits in
    Uebersicht/Finance-Report/Stammdaten stecken, ohne dort extra
    nachsehen zu muessen."""
    pdf_entries_total = conn.execute(
        "SELECT COUNT(*) FROM entries WHERE document_type IS NULL OR document_type != 'bill'"
    ).fetchone()[0]
    pdf_bill_total = conn.execute(
        "SELECT COUNT(*) FROM entries WHERE document_type = 'bill'").fetchone()[0]
    pdf_missing_entry_date = conn.execute(
        "SELECT COUNT(*) FROM entries WHERE (entry_date IS NULL OR entry_date = '') "
        "AND (document_type IS NULL OR document_type != 'bill')").fetchone()[0]

    cbp_imports_total = conn.execute("SELECT COUNT(*) FROM cbp_report_imports").fetchone()[0]
    cbp_lines_total = conn.execute("SELECT COUNT(*) FROM cbp_report_lines").fetchone()[0]
    cbp_entries_distinct = conn.execute(
        "SELECT COUNT(DISTINCT entry_summary_number) FROM cbp_report_lines").fetchone()[0]

    stammdaten = {}
    for t in ("stammdaten_zuord_mat_kd", "htsus_claim_config",
              "claim_kunde_settings", "stammdaten_db_tariff"):
        stammdaten[t] = conn.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]

    kunden = get_kunde_overview(conn)
    kunden_count = len(kunden)
    kunden_entries_total = sum(k["entries_count"] for k in kunden)
    kunden_claim_offen_total = sum(k["claim_offen"] for k in kunden)

    finance = get_finance_overview(conn, limit=0, offset=0)
    totals = finance["totals"]

    return {
        "pdf_import": {
            "entries_total": pdf_entries_total,
            "bill_total": pdf_bill_total,
            "missing_entry_date": pdf_missing_entry_date,
        },
        "pbc_report": {
            "imports_total": cbp_imports_total,
            "lines_total": cbp_lines_total,
            "entries_distinct": cbp_entries_distinct,
        },
        "kundenstamm": stammdaten,
        "kunden_uebersicht": {
            "kunden_count": kunden_count,
            "entries_total": kunden_entries_total,
            "claim_offen_total": kunden_claim_offen_total,
        },
        "abgleich": totals,
    }


# G-87 (2026-10-27, Nutzer-Wunsch): Details-Zusammenfassung - "kompletter
# Prozess" von Einkauf (purchasing_data, G-86) ueber Goods-in-Transit/
# US-Verzollung (cbp_report_lines) bis Verkauf (sales_data, G-85), pro
# Material in einer Tabelle zusammengefasst. Nutzer-Wunsch explizit:
#   Lieferanten -> Einkauf-Material -> Goods-in-Transit (~4 Wochen) ->
#   US-Verzollung -> Wareneingang-Warehouse -> Verkauf an Kunde
#
# WICHTIG (per Rueckfrage mit dem Nutzer geklaert): Es gibt KEINEN
# Schluessel, der eine Materialnummer mit einem konkreten CBP-Zoll-Entry
# verknuepft (cbp_report_lines hat HTS-Nummer/Hersteller/Entry-Nr., aber
# keine SAP-Materialnummer - stammdaten_zuord_mat_kd/mat_lief sind reine
# Material->Kunde/Lieferant-Stammdaten ohne HTS-Bezug). Der Nutzer hat sich
# fuer die Variante "getrennt, nur Zeitraum" entschieden: Einkauf und
# Verkauf werden echt pro Material (matnr) verknuepft (beide Tabellen haben
# matnr), die Verzollung wird NICHT pro Material zugeordnet, sondern als
# separate Gesamt-Kennzahl fuer denselben Zeitraum daneben ausgewiesen.
def _norm_join_key(s):
    """G-90d: normalisiert eine Belegnummer fuer den Vergleich zwischen
    entry_lines.invoice_reference (aus dem CBP-PDF, ohne fuehrende Nullen,
    z.B. "90012520") und sales_data.vbeln (SAP, i.d.R. zehnstellig mit
    fuehrenden Nullen, z.B. "0090012520") - beide werden, falls rein
    numerisch, auf dieselbe Ziffernfolge OHNE fuehrende Nullen normalisiert.
    None bei leerem Wert."""
    if not s:
        return None
    s = str(s).strip()
    return str(int(s)) if s.isdigit() else (s or None)


def get_process_overview(conn, bukrs="", date_from="", date_to=""):
    """Kompletter Prozess (Einkauf -> Verzollung -> Verkauf), gefiltert nach
    Buchungskreis (nur Einkauf/Verkauf - cbp_report_lines hat kein BUKRS-Feld)
    und Zeitraum (Einkauf: rechnungsdatum, Verkauf: fakturadatum, Verzollung:
    entry_date - je YYYYMMDD bzw. YYYY-MM-DD, siehe Kommentar am Aufrufer).

    G-90 (2026-10-28, Nutzer-Wunsch): "stelle mir die Details-Zusammenfassung
    nach Lieferanten-RechnungNr. und je Material-Nr. pro Zeile" - eine Zeile
    je (Material, Lieferanten-Rechnungsnummer)-Kombination auf der Einkaufs-
    seite, statt wie zuvor (G-87) alle Einkaufs-Rechnungen eines Materials in
    einer Zeile zusammenzufassen. Der Verkauf (sales_data) hat keine direkte
    1:1-Beziehung zu einer einzelnen Einkaufs-Rechnung (keine Verknuepfung
    ueber Belegnummern moeglich) und bleibt daher weiterhin pro Material
    aggregiert - diese Werte (Verkauf-Menge/-Wert/-Kunden, Menge-Differenz)
    erscheinen deshalb identisch auf jeder Zeile desselben Materials. Ein
    Material ganz ohne Einkaufs-Rechnung (nur Verkauf) bekommt weiterhin genau
    eine Zeile (Lieferanten-Rechnung leer).

    Gibt {"materials": [...], "zoll_summary": {...}, "pd_ohne_material": {...}}
    zurueck - "materials" enthaelt eine Zeile je Material+Lieferanten-
    Rechnung (Feld "einkauf_belnr"), zusaetzlich mit den Feldern
    "cbp_entry_no"/"cbp_entry_date"/"cbp_importer_no" (G-90d, 2026-10-28,
    Nutzer-Wunsch "alle Daten in einer Tabelle, Mapping richtig zu Material/
    Lieferant/Kunde"): die eigene(n), aus PDF geparste(n) CBP-Entry-Summary(s)
    (Tabelle "entries"/"entry_lines"), die ueber entry_lines.invoice_reference
    == sales_data.vbeln (vom Nutzer bestaetigt: SAP-Verkaufsbeleg-Nr. der
    Intercompany-Lieferung) zu diesem Material gehoeren. NUR ueber die
    Verkaufsseite moeglich - fuer den Einkauf existiert keine entsprechende
    Spur zur Einkaufsrechnung, daher bleiben diese Felder bei reinen
    Einkaufs-Materialien leer. "zoll_summary" bleibt davon unberuehrt und
    stammt weiterhin ausschliesslich aus dem separat zu importierenden
    offiziellen CBP-Report/cbp_report_lines (siehe G-87-Kommentar oben) -
    die beiden Quellen werden bewusst NICHT vermischt, nur die
    PDF-Entry-Daten werden jetzt zusaetzlich pro Material angezeigt."""

    # ─── Einkauf, aggregiert je Material + Lieferanten-Rechnung (belnr) ────
    where_pd = ["matnr != ''"]
    params_pd = []
    if bukrs:
        where_pd.append("bukrs = ?")
        params_pd.append(bukrs)
    if date_from:
        where_pd.append("rechnungsdatum >= ?")
        params_pd.append(date_from)
    if date_to:
        where_pd.append("rechnungsdatum <= ?")
        params_pd.append(date_to)
    where_pd_sql = "WHERE " + " AND ".join(where_pd)
    pd_rows = conn.execute(
        f"SELECT matnr, belnr, MAX(material_text), SUM(menge), SUM(betrag), "
        f"MIN(waehrung), MAX(waehrung), COUNT(DISTINCT lifnr), "
        f"GROUP_CONCAT(DISTINCT lieferant_name), MIN(rechnungsdatum), MAX(rechnungsdatum) "
        f"FROM purchasing_data {where_pd_sql} GROUP BY matnr, belnr",
        params_pd,
    ).fetchall()

    # Einkauf-Gesamtmenge je Material (ueber ALLE Lieferanten-Rechnungen) -
    # wird fuer die (weiterhin material-bezogene) Menge-Differenz gebraucht,
    # da die Einzelzeile jetzt nur noch die Menge EINER Rechnung zeigt.
    pd_total_rows = conn.execute(
        f"SELECT matnr, SUM(menge) FROM purchasing_data {where_pd_sql} GROUP BY matnr",
        params_pd,
    ).fetchall()
    pd_total_menge_by_mat = {r[0]: (r[1] or 0) for r in pd_total_rows}

    # --- G-102 (2026-11-02): echter Wareneingang (MB51, Tabelle goods_receipts
    # aus MKPF/MSEG via Sybase-ASE) je Material. MKPF/MSEG haben kein BUKRS-Feld
    # - Scoping je Buchungskreis ueber die bereits per RFC/BUKRS zugeordneten
    # Bestellnummern (EBELN) aus purchasing_data.
    we_by_mat = {}
    we_total_menge_by_mat = {}
    try:
        where_we = ["matnr != ''"]
        params_we = []
        if bukrs:
            _we_basis = purchasing_data_bestellungen_by_bukrs(conn, bukrs)
            _we_ebeln = _we_basis.get("bestellungen") or []
            if _we_ebeln:
                _qm = ",".join("?" for _ in _we_ebeln)
                where_we.append(f"bestellung IN ({_qm})")
                params_we.extend(_we_ebeln)
            else:
                where_we.append("1 = 0")
        if date_from:
            where_we.append("budat >= ?")
            params_we.append(date_from)
        if date_to:
            where_we.append("budat <= ?")
            params_we.append(date_to)
        where_we_sql = "WHERE " + " AND ".join(where_we)
        we_rows = conn.execute(
            f"SELECT matnr, SUM(menge), SUM(betrag), MIN(waehrung), MAX(waehrung), "
            f"MIN(budat), MAX(budat), COUNT(DISTINCT mblnr || '-' || mjahr), "
            f"GROUP_CONCAT(DISTINCT bestellung) "
            f"FROM goods_receipts {where_we_sql} GROUP BY matnr",
            params_we,
        ).fetchall()
        for r in we_rows:
            we_by_mat[r[0]] = {
                "we_menge":        r[1] or 0,
                "we_betrag":       r[2] or 0,
                "we_waehrung":     (r[3] or "") if r[3] == r[4] else "gemischt",
                "we_von":          r[5] or "",
                "we_bis":          r[6] or "",
                "we_belege_count": r[7] or 0,
                "we_bestellungen": r[8] or "",
            }
            we_total_menge_by_mat[r[0]] = r[1] or 0
    except Exception:
        log.exception("get_process_overview: Wareneingang (MB51)-Aggregation fehlgeschlagen - "
                       "zeige Prozess-Uebersicht trotzdem ohne we_*-Felder weiter an.")

    # Einkaufspositionen OHNE Materialnummer (Fracht/Zoll/Dienstleistungen
    # in der Rechnungspruefung) - nicht Teil der Material-Tabelle, aber
    # transparent als Summe ausgewiesen, damit nichts stillschweigend
    # unter den Tisch faellt.
    where_pd_om = []
    params_pd_om = []
    if bukrs:
        where_pd_om.append("bukrs = ?")
        params_pd_om.append(bukrs)
    if date_from:
        where_pd_om.append("rechnungsdatum >= ?")
        params_pd_om.append(date_from)
    if date_to:
        where_pd_om.append("rechnungsdatum <= ?")
        params_pd_om.append(date_to)
    where_pd_om_sql = ("WHERE (matnr = '' OR matnr IS NULL)"
                        + ("".join(" AND " + c for c in where_pd_om)))
    pd_om_row = conn.execute(
        f"SELECT COUNT(*), SUM(betrag) FROM purchasing_data {where_pd_om_sql}",
        params_pd_om,
    ).fetchone()

    # ─── Verkauf, aggregiert je Material (unveraendert - siehe Docstring) ──
    where_sd = []
    params_sd = []
    if bukrs:
        where_sd.append("bukrs = ?")
        params_sd.append(bukrs)
    if date_from:
        where_sd.append("fakturadatum >= ?")
        params_sd.append(date_from)
    if date_to:
        where_sd.append("fakturadatum <= ?")
        params_sd.append(date_to)
    where_sd_sql = ("WHERE " + " AND ".join(where_sd)) if where_sd else ""
    sd_rows = conn.execute(
        f"SELECT matnr, MAX(material_text), SUM(menge), SUM(betrag), "
        f"MIN(waehrung), MAX(waehrung), COUNT(DISTINCT kunnr), "
        f"GROUP_CONCAT(DISTINCT kunde_name), MIN(fakturadatum), MAX(fakturadatum) "
        f"FROM sales_data {where_sd_sql} GROUP BY matnr",
        params_sd,
    ).fetchall()

    # Kunden-Rechnung(en) je Material bleiben eine Liste (siehe Docstring -
    # keine 1:1-Verknuepfung zu einer Lieferanten-Rechnung moeglich).
    sd_inv_rows = conn.execute(
        f"SELECT matnr, vbeln, fakturadatum, SUM(betrag) "
        f"FROM sales_data {where_sd_sql} "
        f"GROUP BY matnr, vbeln, fakturadatum "
        f"ORDER BY fakturadatum",
        params_sd,
    ).fetchall()
    sd_invoices_by_mat = {}
    for matnr, vbeln, datum, betrag in sd_inv_rows:
        sd_invoices_by_mat.setdefault(matnr, []).append((vbeln, datum, betrag or 0))

    _MAX_INV_LISTED = 8

    def _fmt_sd_invoices(invs):
        """Kunden-Rechnung(en) je Material mit Betrag, z. B.
        '9000012345 (20250310): 1200.00, 9000012400 (20250315): 800.00'."""
        shown = invs[:_MAX_INV_LISTED]
        s = ", ".join(f"{v} ({d}): {bt:.2f}" for v, d, bt in shown if v)
        if len(invs) > _MAX_INV_LISTED:
            s += f" (+{len(invs) - _MAX_INV_LISTED} weitere)"
        return s

    pd_by_invoice = {}
    for r in pd_rows:
        key = (r[0], r[1] or "")
        pd_by_invoice[key] = {
            "material_text":    r[2] or "",
            "einkauf_belnr":    r[1] or "",
            "einkauf_menge":    r[3] or 0,
            "einkauf_betrag":   r[4] or 0,
            "einkauf_waehrung": (r[5] or "") if r[5] == r[6] else "gemischt",
            "lieferanten_count": r[7] or 0,
            "lieferanten":      r[8] or "",
            "einkauf_von":      r[9] or "",
            "einkauf_bis":      r[10] or "",
        }

    sd_by_mat = {}
    for r in sd_rows:
        sd_by_mat[r[0]] = {
            "material_text":    r[1] or "",
            "verkauf_menge":    r[2] or 0,
            "verkauf_betrag":   r[3] or 0,
            "verkauf_waehrung": (r[4] or "") if r[4] == r[5] else "gemischt",
            "kunden_count":     r[6] or 0,
            "kunden":           r[7] or "",
            "verkauf_von":      r[8] or "",
            "verkauf_bis":      r[9] or "",
        }

    # Materialien NUR mit Verkauf (keine Einkaufs-Rechnung im Zeitraum) -
    # bekommen weiterhin genau eine Zeile mit leerer Lieferanten-Rechnung.
    pd_matnrs = set(k[0] for k in pd_by_invoice)
    sales_only_matnrs = set(sd_by_mat) - pd_matnrs
    row_keys = sorted(
        set(pd_by_invoice.keys()) | set((m, "") for m in sales_only_matnrs),
        key=lambda k: (k[0], k[1]),
    )

    # ─── G-90d: CBP-Entry <-> Material ueber entry_lines.invoice_reference ==
    # sales_data.vbeln (vom Nutzer bestaetigt, siehe Docstring). Je
    # invoice_reference koennen mehrere entry_lines-Zeilen (eine je
    # Tarif-Position) auf dieselbe Entry-Nr. zeigen - daher Dedupe je
    # Entry-Nr. VOR der Zuordnung zum Material.
    # G-179 (2026-11-16, Nutzer-Wunsch nach G-178: "Details-Zusammenfassung
    # auf PDF-/CBP-Daten umstellen", da fuer Oktober bereits korrekte Werte
    # aus dem PDF-Import in der "Uebersicht"-Seite sichtbar sind, waehrend
    # die Tariff-DB (DB_Tariff.xlsx) noch nicht nachimportiert wurde): el.id
    # statt nur entry_no als Schluessel, PLUS die Zeilen-eigenen Betraege
    # (duty_amount/entered_value/mpf_amount/hmf_amount/country_of_origin_line)
    # mitgelesen - fuer die reinen Entry-Metadaten (cbp_entry_no/-date/
    # -importer_no, s. cbp_by_matnr unten) aendert sich dadurch NICHTS
    # (weiterhin ein Eintrag je distinktem Entry); die Betraege werden
    # zusaetzlich in cbp_amounts_by_matnr je Material aufsummiert (siehe
    # unten) - als Fallback-Quelle fuer "Zoll gezahlt"/"Warenwert"/"Herkunft",
    # wenn fuer das Material keine tariff_db_import-Zeile vorliegt. Dedupe
    # ueber el.id (nicht entry_no), damit eine mehrfach ueber verschiedene
    # Verkaufsrechnungen desselben Materials getroffene Tarif-Zeile nicht
    # mehrfach gezaehlt wird.
    cbp_line_rows = conn.execute(
        "SELECT el.id, el.invoice_reference, e.filer_code_entry_no, e.entry_date, e.importer_no, "
        "el.duty_amount, el.entered_value, el.mpf_amount, el.hmf_amount, "
        "el.country_of_origin_line, e.country_of_origin "
        "FROM entry_lines el JOIN entries e ON e.id = el.entry_id "
        "WHERE el.invoice_reference IS NOT NULL AND el.invoice_reference != '' "
        "AND e.filer_code_entry_no IS NOT NULL AND e.filer_code_entry_no != ''"
    ).fetchall()
    cbp_by_key = {}
    for (_line_id, _inv_ref, _f_entry_no, _f_entry_date, _f_importer_no,
         _f_duty, _f_entval, _f_mpf, _f_hmf, _f_origin_line, _f_origin_entry) in cbp_line_rows:
        _key = _norm_join_key(_inv_ref)
        if not _key:
            continue
        cbp_by_key.setdefault(_key, {})[_line_id] = {
            "entry_no":      _f_entry_no,
            "entry_date":    _f_entry_date,
            "importer_no":   _f_importer_no,
            "duty":          _parse_amount_float(_f_duty),
            "entered_value": _parse_amount_float(_f_entval),
            "mpf":           _parse_amount_float(_f_mpf),
            "hmf":           _parse_amount_float(_f_hmf),
            "origin":        _f_origin_line or _f_origin_entry or "",
        }

    # G-180 (2026-11-16, Nutzer-Klarstellung: "bei der L.G. Lieferant handelt
    # sich um nur einen Material, die an Kunde Ford geht" - Material
    # 089567536000011 ist ein REINES Einkaufs-Material (Lieferant L.G.
    # Balakrishnan & Bros. Ltd., Indien, Bestellung 5500001386), das nach
    # Import in die USA an Ford weiterverkauft wird). Der zugehoerige
    # CBP-Entry traegt die LIEFERANTEN-Rechnungsnummer (z.B.
    # "LGD5270001639") als invoice_reference - diese taucht nie in
    # sales_data.vbeln auf, sondern in purchasing_data.referenzbeleg
    # (bestaetigt an 5 historischen Zeilen fuer genau dieses Material/
    # denselben Lieferanten/dieselbe Bestellung: identisches "LGD..."-
    # Format). Bisher (siehe G-90d-Docstring oben: "fuer den Einkauf
    # existiert keine entsprechende Spur") wurde ausschliesslich ueber die
    # Verkaufsseite verknuepft - das gilt fuer sales_data.vbeln, nicht aber
    # fuer purchasing_data.referenzbeleg. Analog zu sd_invoices_by_mat:
    # Einkaufsrechnungen je Material (Referenz/Datum/Betrag), gefiltert
    # nach denselben where_pd-Bedingungen (bukrs/rechnungsdatum) wie
    # pd_rows oben.
    pd_inv_rows = conn.execute(
        f"SELECT matnr, referenzbeleg, rechnungsdatum, SUM(betrag) "
        f"FROM purchasing_data {where_pd_sql} "
        f"AND referenzbeleg IS NOT NULL AND referenzbeleg != '' "
        f"GROUP BY matnr, referenzbeleg, rechnungsdatum "
        f"ORDER BY rechnungsdatum",
        params_pd,
    ).fetchall()
    pd_invoices_by_mat = {}
    for _matnr_pd, _refbeleg, _datum_pd, _betrag_pd in pd_inv_rows:
        pd_invoices_by_mat.setdefault(_matnr_pd, []).append((_refbeleg, _datum_pd, _betrag_pd or 0))

    cbp_by_matnr = {}
    cbp_amounts_by_matnr = {}
    for _matnr in set(sd_invoices_by_mat.keys()) | set(pd_invoices_by_mat.keys()):
        _seen_entries = {}
        _seen_lines = {}
        for _vbeln, _datum, _betrag in sd_invoices_by_mat.get(_matnr, []):
            _vkey = _norm_join_key(_vbeln)
            for _line_id, _info in cbp_by_key.get(_vkey, {}).items():
                _seen_entries[_info["entry_no"]] = (_info["entry_no"], _info["entry_date"], _info["importer_no"])
                _seen_lines[_line_id] = _info
        # G-180: zusaetzlich ueber die Einkaufs-Lieferantenrechnung (siehe
        # oben) - _seen_lines ist ueber el.id dedupliziert, daher keine
        # Doppelzaehlung, falls dieselbe Position (theoretisch) ueber beide
        # Wege gefunden wuerde.
        for _refbeleg, _datum, _betrag in pd_invoices_by_mat.get(_matnr, []):
            _rkey = _norm_join_key(_refbeleg)
            for _line_id, _info in cbp_by_key.get(_rkey, {}).items():
                _seen_entries[_info["entry_no"]] = (_info["entry_no"], _info["entry_date"], _info["importer_no"])
                _seen_lines[_line_id] = _info
        if _seen_entries:
            cbp_by_matnr[_matnr] = sorted(_seen_entries.values(), key=lambda x: x[1] or "")
        if _seen_lines:
            _has_duty = any(li["duty"] is not None for li in _seen_lines.values())
            _has_entval = any(li["entered_value"] is not None for li in _seen_lines.values())
            cbp_amounts_by_matnr[_matnr] = {
                "duty_total":          sum(li["duty"] for li in _seen_lines.values() if li["duty"] is not None) if _has_duty else None,
                "entered_value_total": sum(li["entered_value"] for li in _seen_lines.values() if li["entered_value"] is not None) if _has_entval else None,
                "mpf_total":           sum(li["mpf"] for li in _seen_lines.values() if li["mpf"] is not None),
                "hmf_total":           sum(li["hmf"] for li in _seen_lines.values() if li["hmf"] is not None),
                "lines_count":         len(_seen_lines),
                "origin":              " / ".join(sorted(set(li["origin"] for li in _seen_lines.values() if li["origin"]))),
            }

    # ─── G-94: Tariff-Datenbank (DB_Tariff.xlsx, einmaliger Import, siehe
    # tariff_db_import) VOLLSTAENDIG (alle 78 Originalfelder) als
    # zusaetzliche Datenquelle je Material - verknuepft ueber MatNo.Sap ==
    # matnr (exakter String-Vergleich; Formate stimmen bereits ueberein).
    # TEXT-/Code-Felder werden je Material als distinct, kommaseparierte
    # Liste dargestellt (wie bisher bei Vendor/PO/Entry-Nr.); NUMERISCHE
    # Felder (inkl. aller 39 Zollsatz-Spalten) werden je Material
    # AUFSUMMIERT. Das Feld "Line Item" selbst wird als Zeilen-Anzahl
    # (tdb_lines_count) abgebildet - der ehemals separate Tariff-DB-
    # Abschnitt auf der Seite entfaellt dafuer (Nutzer-Wunsch), die
    # Material-Aggregation/Zeilen-Struktur der Prozess-Tabelle selbst
    # bleibt unveraendert.
    # G-178: TDB_NUM_FIELDS/TDB_TXT_FIELDS/TDB_SPECIAL_TXT_FIELDS/TDB_ALL_COLS
    # sind jetzt Modul-Konstanten (siehe oben, vor list_tariff_db()) - werden
    # auch von import_tariff_db_from_excel() verwendet.

    # G-177 (2026-11-13, Nutzer-Meldung "Details-Zusammenfassung zeigt fuer
    # Oktober 2026 Kunden/Zoll-Betraege an, die in 'Erstattung Kunden/CBP'
    # fuer denselben Monat als 'Kunde unbekannt' erscheinen"): die
    # Kunde(Zoll)/Zoll-gezahlt/Entry-Nr.-Werte kamen bisher je Material aus
    # ALLEN tariff_db_import-Zeilen ueber alle Monate hinweg, unabhaengig
    # vom auf der Seite gewaehlten Zeitraum - der Datum-von/bis-Filter wirkte
    # nur darauf, WELCHE Materialien ueberhaupt in der Tabelle erscheinen
    # (ueber Einkauf/Verkauf), nicht auf die daran angehaengten Zoll-Werte.
    # Das erzeugte den falschen Eindruck, ein Monat ohne eigenen
    # tariff_db_import (aktuell ab 2026/10, siehe G-176/Analyse) sei bereits
    # vollstaendig Kunden-zugeordnet, obwohl die gezeigten Betraege tatsaechlich
    # aus fruaeheren Monaten stammten. Filterung jetzt analog zu
    # list_tariff_db() ueber year_month_sortable (YYYYMM, siehe Tabellen-
    # Kommentar oben) gegen dieselben date_from/date_to (YYYYMMDD) wie
    # Einkauf/Verkauf - dieselbe Zeile zaehlt dann nur noch fuer Materialien/
    # Monate, in denen tatsaechlich eine tariff_db_import-Zeile vorliegt.
    _tdb_where = ["matno_sap IS NOT NULL", "matno_sap != ''"]
    _tdb_params = []
    if date_from:
        _tdb_where.append("year_month_sortable >= ?")
        _tdb_params.append(date_from[:6])
    if date_to:
        _tdb_where.append("year_month_sortable <= ?")
        _tdb_params.append(date_to[:6])
    tdb_rows = conn.execute(
        f"SELECT matno_sap, {', '.join(TDB_ALL_COLS)} FROM tariff_db_import "
        f"WHERE {' AND '.join(_tdb_where)}",
        _tdb_params,
    ).fetchall()
    tdb_by_matnr = {}
    for _row in tdb_rows:
        _matno = _row[0]
        _agg = tdb_by_matnr.setdefault(_matno, {"_lines": 0, "num": {}, "txt": {}})
        _agg["_lines"] += 1
        for _i, _col in enumerate(TDB_ALL_COLS, start=1):
            _val = _row[_i]
            if _col in TDB_NUM_FIELDS:
                if _val is not None:
                    _agg["num"][_col] = _agg["num"].get(_col, 0) + _val
            else:
                if _val:
                    _agg["txt"].setdefault(_col, set()).add(_val)

    materials = []
    for matnr, belnr in row_keys:
        pdv = pd_by_invoice.get((matnr, belnr), {})
        sdv = sd_by_mat.get(matnr, {})
        einkauf_menge = pdv.get("einkauf_menge", 0) or 0
        verkauf_menge = sdv.get("verkauf_menge", 0) or 0
        einkauf_menge_gesamt = pd_total_menge_by_mat.get(matnr, 0) or 0
        materials.append({
            "matnr":             matnr,
            "einkauf_belnr":     belnr,
            "material_text":     pdv.get("material_text") or sdv.get("material_text") or "",
            "einkauf_menge":     einkauf_menge,
            "einkauf_betrag":    pdv.get("einkauf_betrag", 0) or 0,
            "einkauf_waehrung":  pdv.get("einkauf_waehrung", ""),
            "lieferanten_count": pdv.get("lieferanten_count", 0),
            "lieferanten":       pdv.get("lieferanten", ""),
            "einkauf_von":       pdv.get("einkauf_von", ""),
            "einkauf_bis":       pdv.get("einkauf_bis", ""),
            "verkauf_menge":     verkauf_menge,
            "verkauf_betrag":    sdv.get("verkauf_betrag", 0) or 0,
            "verkauf_waehrung":  sdv.get("verkauf_waehrung", ""),
            "kunden_count":      sdv.get("kunden_count", 0),
            "kunden":            sdv.get("kunden", ""),
            "verkauf_von":       sdv.get("verkauf_von", ""),
            "verkauf_bis":       sdv.get("verkauf_bis", ""),
            # Menge-Differenz bleibt material-bezogen (Einkauf-GESAMTmenge
            # ueber alle Rechnungen minus Verkauf-Menge) - erscheint daher
            # identisch auf jeder Zeile desselben Materials.
            "menge_differenz":   einkauf_menge_gesamt - verkauf_menge,
            "we_menge":          (we_by_mat.get(matnr) or {}).get("we_menge", 0),
            "we_betrag":         (we_by_mat.get(matnr) or {}).get("we_betrag", 0),
            "we_waehrung":       (we_by_mat.get(matnr) or {}).get("we_waehrung", ""),
            "we_von":            (we_by_mat.get(matnr) or {}).get("we_von", ""),
            "we_bis":            (we_by_mat.get(matnr) or {}).get("we_bis", ""),
            "we_belege_count":   (we_by_mat.get(matnr) or {}).get("we_belege_count", 0),
            "we_bestellungen":   (we_by_mat.get(matnr) or {}).get("we_bestellungen", ""),
            "menge_goods_in_transit": einkauf_menge_gesamt - (we_total_menge_by_mat.get(matnr, 0) or 0),
            "wareneingang_einkaufsrechnungen": (f"{belnr} ({pdv.get('einkauf_von', '')})" if belnr else ""),
            "einkauf_rechnungen_count":        1 if belnr else 0,
            "kunden_rechnungen":               _fmt_sd_invoices(sd_invoices_by_mat.get(matnr, [])),
            "verkauf_rechnungen_count":        len(sd_invoices_by_mat.get(matnr, [])),
            # G-90d: CBP-Entry-Daten, verknuepft ueber die Verkaufsseite (siehe
            # Docstring/Precompute oben) - bei mehreren Entries kommasepariert.
            "cbp_entry_no":    ", ".join(c[0] for c in cbp_by_matnr.get(matnr, [])),
            "cbp_entry_date":  ", ".join((c[1] or "–") for c in cbp_by_matnr.get(matnr, [])),
            "cbp_importer_no": ", ".join(sorted(set(c[2] for c in cbp_by_matnr.get(matnr, []) if c[2]))),
            "cbp_entries_count": len(cbp_by_matnr.get(matnr, [])),
            # G-94: saemtliche Felder aus der Tariff-Datenbank (DB_Tariff.xlsx),
            # verknuepft ueber MatNo.Sap - siehe Precompute oben. TEXT-Felder:
            # distinct/kommasepariert; NUMERISCHE Felder (inkl. Zollsatz-
            # Spalten): Summe je Material; tdb_lines_count: Anzahl der
            # zugeordneten tariff_db_import-Zeilen (ersetzt sinnvoll das
            # Rohfeld "Line Item").
        })
        _tdb_agg = tdb_by_matnr.get(matnr, {"_lines": 0, "num": {}, "txt": {}})
        materials[-1]["tdb_entry_no"] = ", ".join(sorted(_tdb_agg["txt"].get("entry_no", [])))
        materials[-1]["tdb_entries_count"] = len(_tdb_agg["txt"].get("entry_no", []))
        materials[-1]["tdb_lines_count"] = _tdb_agg["_lines"]
        for _f in TDB_SPECIAL_TXT_FIELDS + TDB_TXT_FIELDS:
            if _f == "entry_no":
                continue
            materials[-1]["tdb_" + _f] = ", ".join(sorted(_tdb_agg["txt"].get(_f, [])))
        for _f in TDB_NUM_FIELDS:
            materials[-1]["tdb_" + _f] = _tdb_agg["num"].get(_f)

        # G-179: Fallback-Zollwerte aus dem PDF-/CBP-Entry-Import (siehe
        # cbp_amounts_by_matnr oben) - NUR zur Anzeige, wenn fuer dieses
        # Material KEINE tariff_db_import-Zeile vorliegt (tdb_lines_count ==
        # 0). Enthaelt bewusst KEINE Claim-/Zahlungs-/Kunde(Zoll)-Werte -
        # diese drei Felder gibt es nur in der manuell gepflegten Tariff-DB,
        # nicht im PDF-Entry-Import; pdf_quelle_aktiv zeigt dem Frontend an,
        # ob fuer dieses Material tatsaechlich auf die PDF-Quelle
        # zurueckgegriffen wird (statt es bei jeder Zelle einzeln ermitteln
        # zu muessen).
        _pdf_agg = cbp_amounts_by_matnr.get(matnr) or {}
        materials[-1]["pdf_duty_total"]          = _pdf_agg.get("duty_total")
        materials[-1]["pdf_entered_value_total"] = _pdf_agg.get("entered_value_total")
        materials[-1]["pdf_mpf_total"]            = _pdf_agg.get("mpf_total")
        materials[-1]["pdf_hmf_total"]            = _pdf_agg.get("hmf_total")
        materials[-1]["pdf_lines_count"]          = _pdf_agg.get("lines_count", 0)
        materials[-1]["pdf_origin"]               = _pdf_agg.get("origin", "")
        materials[-1]["zoll_quelle"] = (
            "tariff_db" if materials[-1]["tdb_lines_count"] else
            ("pdf" if materials[-1]["pdf_lines_count"] else "")
        )

    # ─── G-104 (2026-11-02, Nutzer-Meldung): "ich sehe die gesamte verzollte
    # Ware leider nicht" - die bisherige KPI-Kachel "Verzollung (CBP) -
    # Gesamt" (zoll_summary, siehe unten) stammt AUSSCHLIESSLICH aus dem
    # offiziellen CBP/ACE-Report (Tabelle cbp_report_lines) - die ist fuer
    # die meisten Buchungskreise (u.a. 0440) noch leer, daher zeigte die
    # Kachel durchgehend 0, obwohl die eigentlich vorhandenen Verzollungs-
    # Daten (Tariff-Datenbank/Zoll-Provider-Report, Tabelle tariff_db_import,
    # aus der alten App unter C:\DEV\Tariff-Database uebernommen bzw. per
    # DB_Tariff.xlsx importiert) laengst da sind - siehe tdb_*-Felder je
    # Material oben, dort aber nur ZEILENWEISE (und je Material dupliziert
    # ueber mehrere Lieferanten-Rechnungen) sichtbar, nicht als Gesamtsumme.
    # Eigene Gesamt-Summe DIREKT aus tariff_db_import (NICHT durch Aufsummieren
    # der materials[]-Liste, da dort dieselbe Material-Summe auf jeder
    # Lieferanten-Rechnungs-Zeile wiederholt wird und so mehrfach gezaehlt
    # wuerde) - Scoping ueber dieselbe Material-Menge, die auch in der
    # Material-Tabelle oben verwendet wird (pd_matnrs | sales_only_matnrs),
    # damit beide Ansichten exakt zusammenpassen.
    _scope_matnrs = sorted(m for m in (pd_matnrs | sales_only_matnrs) if m)
    tdb_summary = {
        "materials_in_scope": len(_scope_matnrs),
        "materials_matched": 0,
        "lines_count": 0,
        "invoice_value_total": 0.0,
        "local_value_sap_total": 0.0,
        "summe_tax_total": 0.0,
        "claim_value_1_total": 0.0,
        "claim_value_2_total": 0.0,
        "payment_amount_total": 0.0,
        "claim_accepted_count": 0,
        "claim_payed_count": 0,
        # G-179: Materialien, fuer die (mangels Tariff-DB-Zeile) stattdessen
        # auf den PDF-/CBP-Entry-Import zurueckgegriffen wurde - siehe unten.
        # Flossen in dieselben *_total-Summen ein wie die Tariff-DB-Treffer
        # (beide stellen denselben wirtschaftlichen Sachverhalt dar, nur aus
        # unterschiedlicher Quelle), NICHT in claim_value_*/payment_amount -
        # Claim-/Zahlungs-Status gibt es im PDF-Import nicht.
        "materials_matched_pdf": 0,
        "materials_matched_total": 0,
    }
    if _scope_matnrs:
        _qm = ",".join("?" for _ in _scope_matnrs)
        # G-177: dieselbe Zeitraum-Einschraenkung (year_month_sortable) wie
        # oben bei tdb_rows/tdb_by_matnr, damit die KPI-Kacheln ("Verzollter
        # Warenwert", "Zoll/Duty gezahlt", "Claim-Wert") zum selben Zeitraum
        # passen, den auch Einkauf/Verkauf in der Material-Tabelle verwenden.
        _tdb_where2 = [f"matno_sap IN ({_qm})"]
        _tdb_params2 = list(_scope_matnrs)
        if date_from:
            _tdb_where2.append("year_month_sortable >= ?")
            _tdb_params2.append(date_from[:6])
        if date_to:
            _tdb_where2.append("year_month_sortable <= ?")
            _tdb_params2.append(date_to[:6])
        _tdb_rows = conn.execute(
            f"SELECT matno_sap, invoice_value, local_value_sap, summe_tax, "
            f"claim_value_1, claim_value_2, payment_amount, claim_status "
            f"FROM tariff_db_import WHERE {' AND '.join(_tdb_where2)}",
            _tdb_params2,
        ).fetchall()
        _matched_matnrs = set()
        for _matno, _inv, _loc, _tax, _cv1, _cv2, _pay, _claim in _tdb_rows:
            _matched_matnrs.add(_matno)
            tdb_summary["lines_count"]           += 1
            tdb_summary["invoice_value_total"]   += _inv or 0.0
            tdb_summary["local_value_sap_total"] += _loc or 0.0
            tdb_summary["summe_tax_total"]       += _tax or 0.0
            tdb_summary["claim_value_1_total"]   += _cv1 or 0.0
            tdb_summary["claim_value_2_total"]   += _cv2 or 0.0
            tdb_summary["payment_amount_total"]  += _pay or 0.0
            if _claim == "Claim Accepted":
                tdb_summary["claim_accepted_count"] += 1
            elif _claim == "Claim Payed":
                tdb_summary["claim_payed_count"] += 1
        tdb_summary["materials_matched"] = len(_matched_matnrs)

        # G-179: fuer Materialien OHNE Tariff-DB-Zeile im Zeitraum, aber MIT
        # Daten aus dem PDF-/CBP-Entry-Import (cbp_amounts_by_matnr, siehe
        # oben) - Zollbetrag/Warenwert zusaetzlich in dieselben Summen ein-
        # rechnen, damit die Kopf-Kacheln nicht laenger 0 zeigen, nur weil
        # fuer den gewaehlten Zeitraum noch keine DB_Tariff.xlsx importiert
        # wurde, obwohl die eigenen PDF-Daten laengst vollstaendig da sind
        # (Nutzer-Meldung vom 2026-11-16, Screenshot "Uebersicht"-Tab zeigt
        # fuer Oktober bereits korrekte Werte aus genau dieser Quelle).
        for _matno in _scope_matnrs:
            if _matno in _matched_matnrs:
                continue
            _pdf = cbp_amounts_by_matnr.get(_matno)
            if not _pdf or not _pdf.get("lines_count"):
                continue
            tdb_summary["materials_matched_pdf"] += 1
            tdb_summary["invoice_value_total"] += _pdf.get("entered_value_total") or 0.0
            tdb_summary["summe_tax_total"] += (
                (_pdf.get("duty_total") or 0.0) + (_pdf.get("mpf_total") or 0.0) + (_pdf.get("hmf_total") or 0.0)
            )
    tdb_summary["materials_matched_total"] = tdb_summary["materials_matched"] + tdb_summary["materials_matched_pdf"]

    # ─── Verzollung (Zoll), NUR Zeitraum - siehe Kommentar oben, warum
    # hier keine Material-/BUKRS-Zuordnung moeglich ist. Dedupliziert auf
    # echte Tarif-Positionen (entry_summary_number+line+ordinal), da der
    # Report denselben Zollbetrag einmal JE House-BOL-Nr. wiederholt (siehe
    # UNIQUE-Constraint-Kommentar bei cbp_report_lines oben).
    where_cbp = []
    params_cbp = []
    if date_from:
        where_cbp.append("entry_date >= ?")
        params_cbp.append(date_from)
    if date_to:
        where_cbp.append("entry_date <= ?")
        params_cbp.append(date_to)
    where_cbp_sql = ("WHERE " + " AND ".join(where_cbp)) if where_cbp else ""
    cbp_row = conn.execute(
        f"SELECT COUNT(DISTINCT entry_summary_number), SUM(line_tariff_duty_amount), "
        f"SUM(line_hmf_amount), SUM(line_mpf_amount), SUM(line_tariff_goods_value_amount), "
        f"COUNT(*) FROM ("
        f"  SELECT entry_summary_number, entry_summary_line_number, tariff_ordinal_number,"
        f"         MAX(line_tariff_duty_amount) AS line_tariff_duty_amount,"
        f"         MAX(line_hmf_amount) AS line_hmf_amount,"
        f"         MAX(line_mpf_amount) AS line_mpf_amount,"
        f"         MAX(line_tariff_goods_value_amount) AS line_tariff_goods_value_amount,"
        f"         MIN(entry_date) AS entry_date"
        f"  FROM cbp_report_lines {where_cbp_sql}"
        f"  GROUP BY entry_summary_number, entry_summary_line_number, tariff_ordinal_number"
        f") dedup",
        params_cbp,
    ).fetchone()

    zoll_summary = {
        "entries_count":      cbp_row[0] or 0,
        "duty_total":         cbp_row[1] or 0,
        "hmf_total":          cbp_row[2] or 0,
        "mpf_total":          cbp_row[3] or 0,
        "goods_value_total":  cbp_row[4] or 0,
        "positions_count":    cbp_row[5] or 0,
    }

    return {
        "materials": materials,
        "zoll_summary": zoll_summary,
        # G-104: Gesamt-Summe aus der Tariff-Datenbank (Zoll-Provider-Report),
        # siehe Precompute-Kommentar oben - ANDERE Quelle als zoll_summary
        # (die ausschliesslich aus dem offiziellen CBP/ACE-Report stammt).
        "tdb_summary": tdb_summary,
        "pd_ohne_material": {
            "count":  pd_om_row[0] or 0,
            "betrag": pd_om_row[1] or 0,
        },
        # G-94: Labels fuer die 39 Zollsatz-Spalten (tdb_duty_code_01..39),
        # damit das Frontend die korrekten Spaltenueberschriften anzeigen
        # kann, ohne sie zu duplizieren.
        "tdb_duty_code_labels": TARIFF_DUTY_CODE_LABELS,
    }


def get_tdb_entry_detail(conn, entry_no=""):
    """G-110 (2026-11-02, Nutzer-Wunsch, mit CBP-Entry-Summary-PDF-Screenshot
    "leider koennte pro Entry-Nr. nicht den verzollten Betrag nicht sehen.
    bitte ermoegliche mir pro Entry-Nr. genauer Betrag/Datum/Material etc.
    die im Tag verzollt wurde"): zeilen-genaue Aufschluesselung EINER
    Entry-Nr. direkt aus der Tariff-Datenbank (tariff_db_import) - je Zeile
    das verzollte Material, der gezahlte Zoll (summe_tax) und Warenwert
    (invoice_value), analog zu Block 34./41. "Duty" und Block 37./40.
    "Total" auf der CBP Entry Summary. entry_no wird dash-/leerzeichen-
    unempfindlich UND gegen beide Spalten entry_no (meist ohne Bindestriche,
    z. B. "U5216579776") UND entry_document (Original-Schreibweise mit
    Bindestrichen, z. B. "U52-1657977-6") verglichen - siehe G-107-Fund, wo
    genau dieser Formatunterschied das Finden per Suche verhindert hat.

    Gibt {"entry_no": <eingegebene Nr.>, "found": bool, "lines": [...],
    "summary": {...}} zurueck. "lines" enthaelt die Zeilen OHNE die reine
    Kopf-/Summenzeile (line_item 0, hat kein matno_sap); "summary" aggregiert
    ueber ALLE Zeilen (inkl. evtl. vorhandener Kopfzeile, siehe
    summe_tax/invoice_value dort typischerweise 0/NULL)."""
    entry_no = (entry_no or "").strip()
    if not entry_no:
        return {"entry_no": "", "found": False, "lines": [], "summary": {}}

    norm = re.sub(r"[-\s]", "", entry_no).lower()
    rows = conn.execute(
        """
        SELECT entry_no, entry_document, dachser_duty_doc_no, line_item,
               entry_date, year_month, matno_sap, material_catsap,
               invoice_value, invoice_value_ccy, summe_tax, local_value_sap,
               quantity, rate, vendor_name, vendor_origin_o, vendor_origin_e,
               sap_customer_name, claim_status, claim_value_1, claim_value_2,
               payment_date, payment_amount, payment_currency, comment
        FROM tariff_db_import
        WHERE REPLACE(REPLACE(LOWER(COALESCE(entry_no, '')), '-', ''), ' ', '') = ?
           OR REPLACE(REPLACE(LOWER(COALESCE(entry_document, '')), '-', ''), ' ', '') = ?
        ORDER BY line_item
        """,
        (norm, norm),
    ).fetchall()

    if not rows:
        return {"entry_no": entry_no, "found": False, "lines": [], "summary": {}}

    # Material-Beschreibungstexte ergaenzen (tariff_db_import selbst hat
    # keine Materialbezeichnung, nur matno_sap/material_catsap) - kleiner
    # Lookup gegen purchasing_data/sales_data, gleiche Quelle wie in
    # get_process_overview() fuer "material_text".
    matnrs = sorted({r[6] for r in rows if r[6]})
    text_by_matnr = {}
    if matnrs:
        qmarks = ",".join("?" for _ in matnrs)
        for tbl in ("purchasing_data", "sales_data"):
            for matnr, text in conn.execute(
                f"SELECT matnr, MAX(material_text) FROM {tbl} WHERE matnr IN ({qmarks}) GROUP BY matnr",
                matnrs,
            ).fetchall():
                if text and not text_by_matnr.get(matnr):
                    text_by_matnr[matnr] = text

    lines = []
    duty_total = 0.0
    invoice_value_total = 0.0
    local_value_total = 0.0
    entry_dates = set()
    entry_documents = set()
    dachser_docs = set()
    year_months = set()
    customers = set()
    vendors = set()
    for r in rows:
        (entry_no_v, entry_document, dachser_duty_doc_no, line_item, entry_date,
         year_month, matno_sap, material_catsap, invoice_value, invoice_value_ccy,
         summe_tax, local_value_sap, quantity, rate, vendor_name, vendor_origin_o,
         vendor_origin_e, sap_customer_name, claim_status, claim_value_1,
         claim_value_2, payment_date, payment_amount, payment_currency, comment) = r

        if entry_document:
            entry_documents.add(entry_document)
        if dachser_duty_doc_no:
            dachser_docs.add(dachser_duty_doc_no)
        if year_month:
            year_months.add(year_month)
        if entry_date:
            entry_dates.add(entry_date)
        if sap_customer_name and sap_customer_name != "0":
            customers.add(sap_customer_name)
        if vendor_name:
            vendors.add(vendor_name)

        duty_total += summe_tax or 0
        invoice_value_total += invoice_value or 0
        local_value_total += local_value_sap or 0

        if not matno_sap:
            # Reine Kopf-/Summenzeile (line_item 0 o. ae.) ohne Material -
            # nicht als "verzolltes Material" auflisten, geht aber oben in
            # die Summe ein (meist 0, aber zur Sicherheit mitgerechnet).
            continue
        lines.append({
            "line_item":          line_item,
            "entry_date":         entry_date or "",
            "year_month":         year_month or "",
            "matnr":              matno_sap,
            "material_text":      text_by_matnr.get(matno_sap, ""),
            "material_catsap":    material_catsap or "",
            "invoice_value":      invoice_value,
            "invoice_value_ccy":  invoice_value_ccy or "",
            "duty_gezahlt":       summe_tax,
            "local_value_sap":    local_value_sap,
            "quantity":           quantity,
            "rate":               rate,
            "vendor_name":        vendor_name or "",
            "vendor_origin":      vendor_origin_o or vendor_origin_e or "",
            "kunde":              sap_customer_name if sap_customer_name != "0" else "",
            "claim_status":       claim_status or "",
            "claim_value":        (claim_value_1 or 0) + (claim_value_2 or 0),
            "payment_date":       payment_date or "",
            "payment_amount":     payment_amount,
            "payment_currency":   payment_currency or "",
            "comment":            comment or "",
        })

    return {
        "entry_no": entry_no,
        "found": True,
        "lines": lines,
        "summary": {
            "lines_count":           len(lines),
            "materials_count":       len({l["matnr"] for l in lines}),
            "duty_total":            round(duty_total, 2),
            "invoice_value_total":   round(invoice_value_total, 2),
            "local_value_total":     round(local_value_total, 2),
            "entry_dates":           sorted(entry_dates),
            "entry_documents":       sorted(entry_documents),
            "dachser_duty_doc_nos":  sorted(dachser_docs),
            "year_months":           sorted(year_months),
            "kunden":                sorted(customers),
            "vendors":               sorted(vendors),
        },
    }


def _entry_date_sort_key(s):
    """Sortierschluessel fuer CBP-Entry-Datum im US-Format MM/DD/YY (lexiko-
    grafischer String-Vergleich waere bei Jahreswechseln falsch, z. B.
    '12/01/24' < '01/01/25' lexikografisch, aber chronologisch umgekehrt)."""
    m = re.match(r"^(\d{2})/(\d{2})/(\d{2})$", str(s or "").strip())
    if not m:
        return str(s or "")
    mm, dd, yy = m.groups()
    return yy + mm + dd


def get_process_tree(conn, bukrs="", date_from="", date_to=""):
    """G-95 (2026-10-29, Nutzer-Wunsch, Skizze): Baumstruktur fuer die
    Prozess-Ansicht - CBP Entry-Nr./-Datum (eigene PDF-Entry-Summary, Tabellen
    'entries'/'entry_lines') -> Lieferant(en) -> Material -> Kunde(n). Ersetzt
    die vorherige flache "Prozess je Material"-Tabelle KOMPLETT (Nutzer-
    Entscheidung "Komplett ersetzen"; oberste Ebene = eigene CBP-Entry-Nr.,
    NICHT die Tariff-DB-Entry-Nr. - ebenfalls Nutzer-Entscheidung).

    Verknuepfung Entry -> Material ist AUSSCHLIESSLICH ueber die Verkaufsseite
    moeglich (entry_lines.invoice_reference == sales_data.vbeln, vom Nutzer
    bestaetigt: SAP-Verkaufsbeleg-Nr. der Intercompany-Lieferung) - es gibt
    keine Spur von einer Entry-Nr. zu einer einzelnen Einkaufsrechnung. Daher:
      - Kunde/Verkauf-Menge/-Wert je Material-Zweig sind HIER entry-
        spezifisch (genau die sales_data-Zeile(n), die ueber diese
        Rechnungsnummer zu diesem Entry gehoeren) - praeziser als die
        material-weite Aggregation in get_process_overview().
      - Lieferant/Einkauf-Menge/-Wert/Wareneingang je Material bleiben
        dagegen MATERIAL-aggregiert (wie bisher in get_process_overview()),
        da es keine Spur von der Entry-Nr. zu einer einzelnen Einkaufs-
        rechnung gibt - keine erfundene Praezision.
      - Mehrere Materialien mit demselben (aggregierten) Lieferanten-String
        werden unter einem gemeinsamen Lieferant-Knoten gebuendelt; ein
        Material ohne Einkaufstreffer bekommt den Knoten
        "– (kein Einkauf gefunden)".
      - Nur Entries mit mindestens einem zugeordneten Material werden
        zurueckgegeben (Entries ganz ohne Material-Treffer stehen weiterhin
        in den KPI-Kacheln/zoll_summary von get_process_overview()).

    bukrs/date_from/date_to filtern wie gewohnt NUR die verknuepften
    Einkaufs-/Verkaufsdaten (rechnungsdatum/fakturadatum) - KEIN Datums-
    Filter auf Entry-Ebene, da entry_date im US-Format MM/DD/YY vorliegt und
    der CBP-Material-Join in get_process_overview() aus demselben Grund
    ebenfalls ungefiltert bleibt (siehe dortiger Kommentar)."""

    entry_rows = conn.execute(
        "SELECT id, filer_code_entry_no, entry_date, importer_no FROM entries "
        "WHERE filer_code_entry_no IS NOT NULL AND filer_code_entry_no != '' "
        "AND (document_type IS NULL OR document_type != 'bill')"
    ).fetchall()
    entry_meta = {r[0]: {"entry_no": r[1], "entry_date": r[2], "importer_no": r[3]} for r in entry_rows}

    line_rows = conn.execute(
        "SELECT entry_id, invoice_reference FROM entry_lines "
        "WHERE invoice_reference IS NOT NULL AND invoice_reference != ''"
    ).fetchall()
    keys_by_entry = {}
    for _entry_id, _inv_ref in line_rows:
        _key = _norm_join_key(_inv_ref)
        if _key and _entry_id in entry_meta:
            keys_by_entry.setdefault(_entry_id, set()).add(_key)

    # ─── Verkauf, mit BUKRS-/Zeitraum-Filter ────────────────────────────
    where_sd = []
    params_sd = []
    if bukrs:
        where_sd.append("bukrs = ?")
        params_sd.append(bukrs)
    if date_from:
        where_sd.append("fakturadatum >= ?")
        params_sd.append(date_from)
    if date_to:
        where_sd.append("fakturadatum <= ?")
        params_sd.append(date_to)
    where_sd_sql = ("WHERE " + " AND ".join(where_sd)) if where_sd else ""
    sd_rows = conn.execute(
        f"SELECT vbeln, kunde_name, matnr, material_text, fakturadatum, menge, betrag, waehrung "
        f"FROM sales_data {where_sd_sql}",
        params_sd,
    ).fetchall()
    sales_by_vkey = {}
    for _vbeln, _kunde, _matnr, _mtext, _datum, _menge, _betrag, _waehrung in sd_rows:
        _vkey = _norm_join_key(_vbeln)
        if not _vkey:
            continue
        sales_by_vkey.setdefault(_vkey, []).append({
            "vbeln": _vbeln, "kunde": _kunde or "", "matnr": _matnr or "",
            "material_text": _mtext or "", "datum": _datum or "",
            "menge": _menge or 0, "betrag": _betrag or 0, "waehrung": _waehrung or "",
        })

    # ─── Einkauf, aggregiert je Material (fuer Lieferant/Wareneingang) ──
    where_pd = ["matnr != ''"]
    params_pd = []
    if bukrs:
        where_pd.append("bukrs = ?")
        params_pd.append(bukrs)
    if date_from:
        where_pd.append("rechnungsdatum >= ?")
        params_pd.append(date_from)
    if date_to:
        where_pd.append("rechnungsdatum <= ?")
        params_pd.append(date_to)
    where_pd_sql = "WHERE " + " AND ".join(where_pd)
    pd_rows = conn.execute(
        f"SELECT matnr, SUM(menge), SUM(betrag), MIN(waehrung), MAX(waehrung), "
        f"GROUP_CONCAT(DISTINCT lieferant_name) "
        f"FROM purchasing_data {where_pd_sql} GROUP BY matnr",
        params_pd,
    ).fetchall()
    pd_by_mat = {}
    for r in pd_rows:
        pd_by_mat[r[0]] = {
            "einkauf_menge": r[1] or 0, "einkauf_betrag": r[2] or 0,
            "einkauf_waehrung": (r[3] or "") if r[3] == r[4] else "gemischt",
            "lieferanten": r[5] or "",
        }
    pd_inv_rows = conn.execute(
        f"SELECT matnr, belnr, rechnungsdatum FROM purchasing_data {where_pd_sql} "
        f"AND belnr IS NOT NULL AND belnr != '' GROUP BY matnr, belnr, rechnungsdatum "
        f"ORDER BY rechnungsdatum",
        params_pd,
    ).fetchall()
    wareneingang_by_mat = {}
    for _matnr, _belnr, _datum in pd_inv_rows:
        wareneingang_by_mat.setdefault(_matnr, []).append(f"{_belnr} ({_datum})")

    # ─── Baum zusammensetzen ─────────────────────────────────────────────
    tree = []
    for entry_id, keys in keys_by_entry.items():
        matched = []
        for key in keys:
            matched.extend(sales_by_vkey.get(key, []))
        if not matched:
            continue

        by_matnr = {}
        for row in matched:
            by_matnr.setdefault(row["matnr"], []).append(row)

        lief_groups = {}
        for matnr, sd_list in by_matnr.items():
            pdv = pd_by_mat.get(matnr, {})
            lieferant_label = pdv.get("lieferanten") or "– (kein Einkauf gefunden)"
            materialien = lief_groups.setdefault(lieferant_label, [])
            materialien.append({
                "matnr": matnr,
                "material_text": sd_list[0]["material_text"] if sd_list else "",
                "einkauf_menge": pdv.get("einkauf_menge", 0),
                "einkauf_betrag": pdv.get("einkauf_betrag", 0),
                "einkauf_waehrung": pdv.get("einkauf_waehrung", ""),
                "wareneingang": ", ".join(wareneingang_by_mat.get(matnr, [])),
                "kunden": [
                    {
                        "kunde": s["kunde"], "vbeln": s["vbeln"], "datum": s["datum"],
                        "menge": s["menge"], "betrag": s["betrag"], "waehrung": s["waehrung"],
                    }
                    for s in sd_list
                ],
            })

        meta = entry_meta[entry_id]
        tree.append({
            "entry_no": meta["entry_no"],
            "entry_date": meta["entry_date"],
            "importer_no": meta["importer_no"],
            "lieferanten": [
                {"lieferant": lief, "materialien": mats}
                for lief, mats in sorted(lief_groups.items())
            ],
        })

    tree.sort(key=lambda e: _entry_date_sort_key(e["entry_date"]))
    return {"entries": tree}


def get_finance_overview(conn, search="", limit=200, offset=0):
    """"Report for Finance" - verknuepfte Gesamtuebersicht: eigene PDF-
    Auswertung (entries) vs. offizieller CBP-Report (cbp_report_lines),
    zusammengefuehrt ueber die (trennzeichen-normalisierte) Entry-Nr.

    Je Entry-Nr. wird verglichen:
      - pdf_duty_total   : header['duty_total'] aus dem eigenen PDF-Import
      - cbp_duty_total    : SUM(line_tariff_duty_amount) aus dem CBP-Report
      - diff              : pdf_duty_total - cbp_duty_total (nur wenn beide da)
      - match_status      : 'both_ok' | 'both_mismatch' | 'pdf_only' | 'cbp_only'

    Liefert zusaetzlich Summenzeilen (fuer KPI-Kacheln im Frontend)."""
    pdf_rows = conn.execute(
        "SELECT filer_code_entry_no, entry_date, port_code, country_of_origin, "
        "duty_total, mpf_total, grand_total, duty_check_status, source_file "
        "FROM entries WHERE filer_code_entry_no IS NOT NULL AND "
        "(document_type IS NULL OR document_type != 'bill') ORDER BY id"
    ).fetchall()

    # G-44 Nachtrag: der Report enthaelt pro Tarif-Position (Entry-Nr. +
    # Line-Nr. + Ordinal-Nr.) eine Zeile JE House-BOL-Nr. mit identischem
    # Zollbetrag (siehe Kommentar am UNIQUE-Constraint oben) - daher zuerst
    # auf echte Tarif-Positionen deduplizieren (innere Abfrage), bevor je
    # Entry-Nr. summiert wird, sonst wuerde derselbe Betrag so oft gezaehlt
    # wie es House-BOLs unter der Position gibt.
    cbp_rows = conn.execute(
        "SELECT entry_summary_number, "
        "SUM(line_tariff_duty_amount), SUM(line_hmf_amount), SUM(line_mpf_amount), "
        "SUM(line_tariff_goods_value_amount), MIN(entry_date), MAX(entry_summary_status), "
        "COUNT(*), GROUP_CONCAT(DISTINCT port_of_entry_name) "
        "FROM ("
        "  SELECT entry_summary_number, entry_summary_line_number, tariff_ordinal_number,"
        "         MAX(line_tariff_duty_amount) AS line_tariff_duty_amount,"
        "         MAX(line_hmf_amount) AS line_hmf_amount,"
        "         MAX(line_mpf_amount) AS line_mpf_amount,"
        "         MAX(line_tariff_goods_value_amount) AS line_tariff_goods_value_amount,"
        "         MIN(entry_date) AS entry_date,"
        "         MAX(entry_summary_status) AS entry_summary_status,"
        "         port_of_entry_name"
        "  FROM cbp_report_lines"
        "  GROUP BY entry_summary_number, entry_summary_line_number, tariff_ordinal_number"
        ") dedup GROUP BY entry_summary_number"
    ).fetchall()
    cbp_by_key = {}
    for row in cbp_rows:
        key = _entry_no_bare(row[0])
        if not key:
            continue
        cbp_by_key[key] = {
            "cbp_entry_summary_number": row[0],
            "cbp_duty_total": row[1],
            "cbp_hmf_total": row[2],
            "cbp_mpf_total": row[3],
            "cbp_goods_value_total": row[4],
            "cbp_entry_date": row[5],
            "cbp_status": row[6],
            "cbp_line_count": row[7],
            "cbp_port_names": row[8],
        }

    # G-44 Nachtrag: dieselbe Entry-Nr. kann in "entries" mehrfach vorkommen
    # (z.B. Original- und spaeter korrigierte Rechnung aus zwei getrennten
    # Quelldateien hochgeladen - die UNIQUE-Regel dort ist Entry-Nr. +
    # Quelldatei, nicht Entry-Nr. allein). Bestaetigt an echtem Entry
    # U52-1657471-0: zwei PDF-Importe ("3163981552.pdf" -> 675,38 USD,
    # "3163981817.pdf" -> 135,08 USD), beide mit duty_check_status='ok'.
    # Ohne Tie-Break wuerde der zufaellig zuletzt gelesene Datensatz
    # verwendet und ggf. eine echte Uebereinstimmung mit dem CBP-Report als
    # Abweichung angezeigt. Fix: liegt fuer diese Entry-Nr. bereits ein
    # CBP-Report-Betrag vor, wird von mehreren PDF-Datensaetzen der
    # ausgewaehlt, dessen duty_total ihm am naechsten liegt (dient direkt
    # dem Zweck dieser Funktion: Abgleich gegen die offizielle Quelle) -
    # ansonsten bleibt es beim zuletzt importierten Datensatz (hoechste id).
    pdf_by_key = {}
    for row in pdf_rows:
        key = _entry_no_bare(row[0])
        if not key:
            continue
        candidate = {
            "filer_code_entry_no": row[0],
            "entry_date": row[1],
            "port_code": row[2],
            "country_of_origin": row[3],
            "pdf_duty_total": _parse_amount_float(row[4]),
            "pdf_mpf_total": _parse_amount_float(row[5]),
            "pdf_grand_total": _parse_amount_float(row[6]),
            "pdf_duty_check_status": row[7],
            "pdf_source_file": row[8],
        }
        existing = pdf_by_key.get(key)
        if existing is None:
            pdf_by_key[key] = candidate
            continue
        cbp_duty_ref = cbp_by_key.get(key, {}).get("cbp_duty_total")
        if cbp_duty_ref is not None and candidate["pdf_duty_total"] is not None:
            cand_diff = abs(candidate["pdf_duty_total"] - cbp_duty_ref)
            exist_diff = (abs(existing["pdf_duty_total"] - cbp_duty_ref)
                          if existing["pdf_duty_total"] is not None else float("inf"))
            if cand_diff < exist_diff:
                pdf_by_key[key] = candidate
            # sonst: bestehenden (naeher am CBP-Report liegenden) Datensatz behalten
        else:
            # Kein CBP-Report-Wert zum Vergleich vorhanden -> zuletzt
            # importierter Datensatz gewinnt (rows sind nach id sortiert).
            pdf_by_key[key] = candidate

    all_keys = set(pdf_by_key) | set(cbp_by_key)
    search_u = (search or "").strip().upper()
    overview = []
    for key in all_keys:
        p = pdf_by_key.get(key)
        c = cbp_by_key.get(key)
        display_entry_no = (p and p["filer_code_entry_no"]) or (c and c["cbp_entry_summary_number"]) or key
        if search_u and search_u not in display_entry_no.upper() and search_u not in key:
            continue
        pdf_duty = p["pdf_duty_total"] if p else None
        cbp_duty = c["cbp_duty_total"] if c else None
        diff = (pdf_duty - cbp_duty) if (pdf_duty is not None and cbp_duty is not None) else None
        if p and c:
            match_status = "both_ok" if (diff is not None and abs(diff) <= 0.05) else "both_mismatch"
        elif p:
            match_status = "pdf_only"
        elif c:
            match_status = "cbp_only"
        else:
            match_status = "unknown"
        overview.append({
            "entry_no": display_entry_no,
            "entry_date": (p and p["entry_date"]) or (c and c["cbp_entry_date"]),
            "port": (p and p["port_code"]) or (c and c["cbp_port_names"]),
            "pdf_duty_total": pdf_duty,
            "pdf_grand_total": p["pdf_grand_total"] if p else None,
            "pdf_duty_check_status": p["pdf_duty_check_status"] if p else None,
            "pdf_source_file": p["pdf_source_file"] if p else None,
            "cbp_duty_total": cbp_duty,
            "cbp_hmf_total": c["cbp_hmf_total"] if c else None,
            "cbp_mpf_total": c["cbp_mpf_total"] if c else None,
            "cbp_goods_value_total": c["cbp_goods_value_total"] if c else None,
            "cbp_line_count": c["cbp_line_count"] if c else None,
            "diff": diff,
            "match_status": match_status,
        })

    overview.sort(key=lambda r: (r["entry_date"] or "", r["entry_no"]), reverse=True)
    total = len(overview)
    page = overview[offset:offset + limit]

    totals = {
        "count_total": total,
        "count_both_ok": sum(1 for r in overview if r["match_status"] == "both_ok"),
        "count_both_mismatch": sum(1 for r in overview if r["match_status"] == "both_mismatch"),
        "count_pdf_only": sum(1 for r in overview if r["match_status"] == "pdf_only"),
        "count_cbp_only": sum(1 for r in overview if r["match_status"] == "cbp_only"),
        "sum_pdf_duty_total": sum(r["pdf_duty_total"] for r in overview if r["pdf_duty_total"] is not None),
        "sum_cbp_duty_total": sum(r["cbp_duty_total"] for r in overview if r["cbp_duty_total"] is not None),
    }
    return {"total": total, "rows": page, "totals": totals}


def import_pdf_bytes(pdf_bytes, filename, conn=None, uploaded_by=""):
    """Verarbeitet eine einzelne hochgeladene PDF-Datei (als bytes) komplett:
    schreibt sie in eine temporaere Datei (process_pdf() braucht einen
    Dateipfad, u.a. fuer den PyMuPDF/OCR-Fallback), ruft process_pdf() auf,
    traegt einen processed_files-Datensatz ein und gibt ein JSON-faehiges
    Ergebnis-Dict zurueck. Wird von der orchestrator-Route
    POST /us-tariff/import-pdf fuer jede hochgeladene Datei aufgerufen."""
    own_conn = conn is None
    if own_conn:
        conn = get_connection()

    # WICHTIG: process_pdf() nutzt os.path.basename(path) als "source_file" fuer
    # die Duplikaterkennung (UNIQUE(filer_code_entry_no, source_file) - siehe
    # save_document()). Ein zufaellig benannter tempfile.NamedTemporaryFile wuerde
    # diese Erkennung lahmlegen, da jeder Upload derselben PDF einen anderen
    # "source_file"-Namen erhielte (Re-Import-Sicherheit waere nicht gegeben).
    # Daher: eigenes Temp-Verzeichnis anlegen und die Datei dort unter ihrem
    # ORIGINALEN Namen ablegen, damit Re-Importe wie in der Originalapp erkannt
    # und als Aktualisierung (nicht als Duplikat) gespeichert werden.
    safe_name = os.path.basename(filename) or "upload.pdf"
    tmp_dir = None
    try:
        tmp_dir = tempfile.mkdtemp(prefix="us_tariff_")
        tmp_path = os.path.join(tmp_dir, safe_name)
        with open(tmp_path, "wb") as tmp:
            tmp.write(pdf_bytes)

        try:
            summary = process_pdf(tmp_path, conn, verbose=False)
        except Exception as exc:
            record_processed_file(conn, filename, len(pdf_bytes), "error",
                                   str(exc)[:500], uploaded_by=uploaded_by)
            return {"file_name": filename, "status": "error",
                    "message": str(exc), "entries": []}

        if not summary:
            record_processed_file(conn, filename, len(pdf_bytes), "no_cbp_page",
                                   "Keine CBP-Form-7501-Seite gefunden",
                                   uploaded_by=uploaded_by)
            return {"file_name": filename, "status": "no_cbp_page",
                    "message": "Keine CBP Form 7501 Seite gefunden.", "entries": []}

        entries_out = []
        total_lines = 0
        for entry_no, entry_id, found_lines, inserted_lines in summary:
            total_lines += inserted_lines
            if entry_id:
                full = fetch_entry_with_lines(conn, entry_id)
                if full:
                    entries_out.append(full)

        detail = ", ".join(
            f"Entry {e[0]} ({e[2]} Pos.)" for e in summary
        )[:500]
        record_processed_file(conn, filename, len(pdf_bytes), "imported", detail,
                               entry_count=len(summary), line_count=total_lines,
                               uploaded_by=uploaded_by)
        return {"file_name": filename, "status": "imported",
                "message": detail, "entries": entries_out}
    finally:
        if tmp_dir and os.path.isdir(tmp_dir):
            try:
                import shutil as _shutil_cleanup
                _shutil_cleanup.rmtree(tmp_dir, ignore_errors=True)
            except OSError:
                pass
        if own_conn:
            conn.close()


# --------------------------------------------------------------------------
# 6. CLI
# --------------------------------------------------------------------------

def collect_pdfs(input_path):
    if os.path.isfile(input_path):
        return [input_path]
    pdfs = []
    for root, _, files in os.walk(input_path):
        for fn in files:
            if fn.lower().endswith(".pdf"):
                pdfs.append(os.path.join(root, fn))
    return sorted(pdfs)


def main():
    ap = argparse.ArgumentParser(description="CBP Form 7501 -> SQLite Datenbank Extractor")
    ap.add_argument("input", help="PDF-Datei oder Ordner mit PDF-Dateien")
    ap.add_argument("--db", default="cbp7501.db",
                    help="Pfad zur SQLite-Datenbank (Standard: cbp7501.db)")
    ap.add_argument("--verbose", "-v", action="store_true",
                    help="Ausfuehrliche Diagnoseausgabe: zeigt erkannte Seiten, "
                         "Gruppierung und Anzahl erkannter Positionen je Block. "
                         "Hilfreich zur Fehlersuche, wenn Positionen fehlen.")
    args = ap.parse_args()

    pdfs = collect_pdfs(args.input)
    if not pdfs:
        print(f"Keine PDF-Dateien gefunden unter: {args.input}")
        import sys
        sys.exit(1)

    conn = get_connection(args.db)
    total_entries = 0
    total_lines = 0

    for path in pdfs:
        try:
            summary = process_pdf(path, conn, verbose=args.verbose)
        except Exception as e:
            print(f"  FEHLER bei {os.path.basename(path)}: {e}")
            continue

        if not summary:
            print("- " + os.path.basename(path) + ": keine CBP-Seite gefunden")
            continue

        for entry_no, entry_id, found_lines, inserted_lines in summary:
            print("- " + os.path.basename(path) + ": Entry " + str(entry_no) +
                  " -> " + str(found_lines) + " Position(en) erkannt, " +
                  str(inserted_lines) + " neu gespeichert")
            total_entries += 1
            total_lines += inserted_lines

    conn.commit()
    conn.close()
    print(f"\nGesamt: {total_entries} Eintraege, {total_lines} Warenpositionen neu gespeichert")


if __name__ == "__main__":
    main()
