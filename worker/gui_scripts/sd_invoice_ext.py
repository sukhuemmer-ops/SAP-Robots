"""
SAP GUI Scripting -- SD-Rechnungserstellung Extern (VA01) -- Company Code 0440
===============================================================================
Portierung des VBA-Moduls create_AR_Invoice aus create_Invoice_Ford-Motor.xlsx.
Verwendet für externe Kunden (Ford Motor, Mercury Marine, etc.) über VKORG C051.

Unterschiede zu sd_invoice.py (Management-Service / VKORG C060):
    SALES_ORG  : C051            (statt C060)
    VKBUR      : 6000            (Sales Office, neu – wird auf VA01-Initialmaske gesetzt)
    VKGRP      : 600             (Sales Group, neu)
    PLANT      : C082            (statt C060)
    INCO1      : EXW             (statt FCA)
    INCO2      : US              (statt Germany)
    KTGRM      : Z4              (immer Z4, nicht dynamisch)
    BSTKD      : dynamisch aus header_text[:30]   (statt "Service Level Agreement")
    KDMAT      : Customer Material Nr pro Position (statt statischem Wert)
    TAXM1      : nicht gesetzt
    KTGRD      : nicht gesetzt (kein IC)

Pro-Position Payload (items[]):
    buchungstext        → ARKTX (Positionstext, max 40 Zeichen)
    customer_material   → KDMAT (Kunden-Material-Nr, max 40 Zeichen)
    betrag              → PR00 Konditionswert
    currency            → Währung pro Position (Standard: aus Kopf)

Einstiegspunkte:
    record_invoice_ext_multi(session, payload, tracer=None)
        Erstellt einen VA01-Auftrag (beliebig viele Positionen).
        Gibt dict zurück: {sales_order, invoice_nr, pdf_path, message, steps}.

    parse_ford_excel(filepath)
        Liest Ford-Motor-Template, gibt Gruppen-Liste zurück.
        Gruppenkey = customer_nr + "|" + header_text.
"""
from __future__ import annotations

import contextlib
import logging
import os
import re
import threading
import time
import zipfile
import xml.etree.ElementTree as ET
from datetime import datetime
from typing import Any

log = logging.getLogger("gui.sd_invoice_ext")

# ---------------------------------------------------------------------------
# Import Hilfsfunktionen aus sd_invoice.py (DRY)
# ---------------------------------------------------------------------------
from gui_scripts.sd_invoice import (
    _close_windows_print_dialog,
    _last_day_of_month,
    _snap_to_business_day,
    _sap_error_message,
    _fmt_de_date,
    _bar_text,
    _sfind,
    _dismiss_popups,
    _create_billing_and_export_pdf,
    _safe_navigate_to,
    _StepTracer,
)

# ---------------------------------------------------------------------------
# Konstanten (0440 / C051 spezifisch)
# ---------------------------------------------------------------------------
EXT_SALES_ORG   = "C051"
EXT_VKBUR       = "6000"    # Sales Office
EXT_VKGRP       = "600"     # Sales Group
EXT_PLANT       = "C082"    # Werk
EXT_MATERIAL    = "000000000000000013"
EXT_DOC_TYPE    = "ZTA"
EXT_DISTR_CHN   = "10"
EXT_DIVISION    = "10"
EXT_INCO1       = "EXW"
EXT_INCO2       = "US"
EXT_AUGRU       = "Z06"
EXT_ZTERM       = "0001"   # Zahlungsbedingung Standard 0440/C051
EXT_UNIT        = "PC"
EXT_KTGRM       = "Z4"

# Bereits gebuchte Status → überspringen
SKIP_STATUS = {"done", "ready created", "re. geschrieben", "re.geschrieben"}


# ---------------------------------------------------------------------------
# Billing-Helfer (C051 / 0440 spezifisch)
# ---------------------------------------------------------------------------
def _create_billing_ext(session, sales_order: str) -> str:
    """
    Erstellt Faktura für einen C051/ZTA-Auftrag via VA02 → Billing.

    Ablauf (analog zu _create_billing_and_export_pdf in sd_invoice.py,
    aber für C051 statt C060):
        VA02 → VBELN setzen → Enter → Sales document → Billing (menu[0]/menu[9]) → F11 → F12

    Gibt die Faktura-Nummer zurück (leer wenn nicht gefunden).
    """
    invoice_nr = ""

    # Schritt 1: VA02 navigieren und Auftragsnummer in VBELN-Feld eintragen
    log.info("BILL_EXT: Navigiere zu /nVA02")
    session.findById("wnd[0]/tbar[0]/okcd").text = "/nVA02"
    session.findById("wnd[0]").sendVKey(0)
    time.sleep(0.8)
    _dismiss_popups(session)
    # VBELN-Feld auf Initial Screen explizit setzen
    try:
        session.findById("wnd[0]/usr/ctxtVBAK-VBELN").text = sales_order
        log.info("BILL_EXT: VBELN=%s gesetzt (ctxtVBAK-VBELN)", sales_order)
    except Exception as e:
        log.warning("BILL_EXT: ctxtVBAK-VBELN nicht gefunden: %s – versuche txtVBAK-VBELN", e)
        try:
            session.findById("wnd[0]/usr/txtVBAK-VBELN").text = sales_order
            log.info("BILL_EXT: VBELN=%s gesetzt (txtVBAK-VBELN)", sales_order)
        except Exception as e2:
            log.error("BILL_EXT: VBELN-Feld nicht setzbar: %s", e2)
    # Enter → Auftrag öffnen
    session.findById("wnd[0]").sendVKey(0)
    time.sleep(1.2)
    _dismiss_popups(session)
    try:
        log.info("BILL_EXT: VA02 Screen: '%s' | Bar='%s'",
                 session.findById("wnd[0]/titl").text or "",
                 _bar_text(session))
    except Exception:
        pass

    # Schritt 2: Sales document → Billing (menu[0]/menu[9])
    # ACHTUNG: Gemäß VBA-Recording ist das Billing-Menü bei menu[9], nicht menu[8]!
    log.info("BILL_EXT: menu[0]/menu[9] (Billing)")
    session.findById("wnd[0]/mbar/menu[0]/menu[9]").select()
    time.sleep(1.2)
    _dismiss_popups(session)
    try:
        log.info("BILL_EXT: nach menu[9]: '%s' | Bar='%s'",
                 session.findById("wnd[0]/titl").text or "",
                 _bar_text(session))
    except Exception:
        pass

    # Schritt 3: F11 = Faktura sichern
    # Vor dem Klick Thread starten, der Windows-Druckdialog automatisch schließt
    threading.Thread(target=_close_windows_print_dialog, args=(10.0,), daemon=True).start()
    log.info("BILL_EXT: btn[11] (Faktura sichern + Druckdialog-Thread gestartet)")
    session.findById("wnd[0]/tbar[0]/btn[11]").press()
    time.sleep(2.0)
    _dismiss_popups(session)

    # Faktura-Nr aus Statusleiste (Polling wie in C060)
    for _p in range(12):
        time.sleep(0.2)
        msg = _bar_text(session)
        if msg:
            log.info("BILL_EXT: Poll %02d Bar='%s'", _p, msg)
        m = re.search(r"(\d{8,10})", msg)
        if m:
            invoice_nr = m.group(1)
            break
    log.info("BILL_EXT: Faktura nach btn[11]: %s", invoice_nr or "(leer)")

    # Fallback: Faktura-Nr aus Beleg-Tabelle (tbar[1]/btn[35] → Tabelle)
    if not invoice_nr:
        try:
            session.findById("wnd[0]/tbar[1]/btn[35]").press()
            time.sleep(0.6)
            session.findById("wnd[0]").sendVKey(0)
            time.sleep(0.8)
            for col_idx in range(5):
                try:
                    tbl  = "wnd[0]/usr/tblSAPMV60ATCTRL_UEB_FAKT"
                    cell = session.findById(f"{tbl}/txtVBFA-VBELN[{col_idx},0]").text or ""
                    m2 = re.search(r"(\d{8,10})", cell)
                    if m2:
                        invoice_nr = m2.group(1)
                        log.info("BILL_EXT: Faktura aus Tabelle col %d: %s", col_idx, invoice_nr)
                        break
                except Exception:
                    pass
        except Exception as e:
            log.warning("BILL_EXT: tbar[1]/btn[35] fehlgeschlagen: %s", e)

    if invoice_nr:
        log.info("BILL_EXT: Faktura angelegt: %s", invoice_nr)
    else:
        log.warning("BILL_EXT: Faktura-Nr. nicht gefunden für Auftrag %s", sales_order)

    # Schritt 4: F12 = Zurück (wie im VBA-Recording btn[12])
    try:
        session.findById("wnd[0]/tbar[0]/btn[12]").press()
        time.sleep(0.5)
    except Exception:
        pass

    return invoice_nr


# ---------------------------------------------------------------------------
# PDF-Export für bereits vorhandene Faktura (VF03 → GOS / VF02 Ausgabe-Fallback)
# ---------------------------------------------------------------------------

def _export_pdf_existing_invoice(session, invoice_nr: str,
                                  pdf_dir: str = r"C:\WF\sap-robots\invoices") -> str:
    """
    Exportiert PDF für eine bereits vorhandene Faktura:
      1. VF03 <invoice_nr> → GOS_TOOLBOX → Export (schnellster Weg falls Anhang vorhanden)
      2. Falls kein GOS-Anhang: VF02 <invoice_nr> → Ausgabe erteilen (menu-Suche nach
         'Aus', 'Out', 'Druck') → VF03 → GOS erneut versuchen.
    Gibt den lokalen Dateipfad zurück (leer bei Fehler).
    """
    import threading
    os.makedirs(pdf_dir, exist_ok=True)
    pdf_filename = f"Invoice_{invoice_nr}.pdf"
    pdf_path     = os.path.join(pdf_dir, pdf_filename)
    pdf_dir_sap  = pdf_dir.rstrip("\\") + "\\"

    def _close_dialogs():
        for _ in range(4):
            try:
                session.findById("wnd[1]").sendVKey(12)
                time.sleep(0.1)
            except Exception:
                break

    def _try_gos_export() -> bool:
        """GOS_TOOLBOX → ersten Anhang exportieren. True = Erfolg."""
        try:
            session.findById("wnd[0]/titl/shellcont/shell").pressContextButton("%GOS_TOOLBOX")
            time.sleep(0.5)
            session.findById("wnd[0]/titl/shellcont/shell").selectContextMenuItem("%GOS_VIEW_ATTA")
            time.sleep(0.8)
            atta = "wnd[1]/usr/cntlCONTAINER_0100/shellcont/shell"
            session.findById(atta).setCurrentCell(0, "BITM_DESCR")
            session.findById(atta).selectedRows = "0"
            session.findById(atta).pressToolbarButton("%ATTA_EXPORT")
            time.sleep(0.6)
            try:
                session.findById("wnd[2]/usr/ctxtDY_PATH").text = pdf_dir_sap
            except Exception:
                pass
            session.findById("wnd[2]/usr/ctxtDY_FILENAME").text = pdf_filename
            session.findById("wnd[2]/usr/ctxtDY_FILENAME").caretPosition = len(pdf_filename)
            session.findById("wnd[2]/tbar[0]/btn[11]").press()
            time.sleep(1.0)
            try:
                session.findById("wnd[1]").close()
            except Exception:
                pass
            return os.path.exists(pdf_path)
        except Exception as e:
            log.warning("PDF_EXT: GOS-Export fehlgeschlagen: %s", e)
            _close_dialogs()
            return False

    def _navigate_to(tcode_with_nr: str):
        """Navigiert zu Transaktion mit Nummer im Command Field."""
        session.findById("wnd[0]/tbar[0]/okcd").text = f"/n{tcode_with_nr}"
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(1.0)
        _dismiss_popups(session)
        try:
            log.info("PDF_EXT: Screen='%s' | Bar='%s'",
                     session.findById("wnd[0]/titl").text or "",
                     _bar_text(session))
        except Exception:
            pass

    # ── Versuch 1: VF03 (Display Billing) → GOS direkt ───────────────────────
    log.info("PDF_EXT: /nVF03 %s öffnen", invoice_nr)
    _navigate_to(f"VF03 {invoice_nr}")

    if _try_gos_export():
        log.info("PDF_EXT: PDF via VF03/GOS: %s", pdf_path)
        return pdf_path

    # ── Versuch 2: VF02 (Change Billing) → Ausgabe erteilen → GOS ────────────
    # VF03 hat keinen Anhang → Ausgabe via VF02 erzeugen, dann VF03 erneut.
    log.info("PDF_EXT: /nVF02 %s – suche Ausgabe-Menü (menu[0]/menu[0..7])", invoice_nr)
    _navigate_to(f"VF02 {invoice_nr}")

    ausgabe_done = False
    for menu_idx in range(0, 8):
        try:
            item  = session.findById(f"wnd[0]/mbar/menu[0]/menu[{menu_idx}]")
            label = getattr(item, "text", "") or ""
            log.info("PDF_EXT: VF02 menu[0]/menu[%d] = '%s'", menu_idx, label)
            if any(k in label.lower() for k in ("aus", "outp", "print", "druck")):
                item.select()
                time.sleep(1.0)
                _dismiss_popups(session)
                # Windows-Druckdialog automatisch schließen falls er erscheint
                threading.Thread(target=_close_windows_print_dialog, args=(8.0,), daemon=True).start()
                # SAP-internen Druck-/Ausgabe-Dialog bestätigen
                for btn_id in ("wnd[1]/tbar[0]/btn[11]", "wnd[1]/tbar[0]/btn[0]"):
                    try:
                        session.findById(btn_id).press()
                        time.sleep(0.8)
                        break
                    except Exception:
                        pass
                ausgabe_done = True
                log.info("PDF_EXT: Ausgabe erteilt via VF02 menu[%d]", menu_idx)
                break
        except Exception:
            pass

    if not ausgabe_done:
        log.warning("PDF_EXT: Kein Ausgabe-Menüpunkt in VF02 gefunden")

    # ── Versuch 3: VF03 erneut → GOS (jetzt mit Anhang nach Ausgabe) ─────────
    time.sleep(0.8)
    log.info("PDF_EXT: /nVF03 %s erneut nach Ausgabe", invoice_nr)
    _navigate_to(f"VF03 {invoice_nr}")
    if _try_gos_export():
        log.info("PDF_EXT: PDF via VF03/GOS (nach Ausgabe): %s", pdf_path)
        return pdf_path

    log.warning("PDF_EXT: PDF-Export für Faktura %s fehlgeschlagen – kein GOS-Anhang", invoice_nr)
    try:
        session.findById("wnd[0]/tbar[0]/btn[3]").press()
    except Exception:
        pass
    return ""


# ---------------------------------------------------------------------------
# PDF als GOS-Anhang in FI-Beleg hochladen (FB02)
# ---------------------------------------------------------------------------

def _attach_pdf_to_fi_doc(session, fi_doc_nr: str, pdf_path: str,
                           bukrs: str = "0440", gjahr: str = None) -> bool:
    """
    Öffnet FB02 mit dem FI-Belegnummer (fi_doc_nr), lädt PDF als GOS-Anhang hoch.
    Ablauf: /nFB02 → Belegfelder → Enter → GOS_TOOLBOX → %GOS_STORE_NEW → Datei-Upload.
    Gibt True zurück wenn Upload erfolgreich.
    """
    if not os.path.exists(pdf_path):
        log.error("FB02-Attach: PDF nicht vorhanden: %s", pdf_path)
        return False

    year = gjahr or str(datetime.now().year)
    pdf_dir  = os.path.dirname(pdf_path).rstrip("\\") + "\\"
    pdf_name = os.path.basename(pdf_path)

    log.info("FB02-Attach: /nFB02 Beleg=%s BuKrs=%s Jahr=%s", fi_doc_nr, bukrs, year)
    session.findById("wnd[0]/tbar[0]/okcd").text = "/nFB02"
    session.findById("wnd[0]").sendVKey(0)
    time.sleep(0.8)
    _dismiss_popups(session)

    # Initial-Screen: Belegfelder befüllen
    for field_id, value in [
        ("wnd[0]/usr/txtRF05L-BELNR", fi_doc_nr),
        ("wnd[0]/usr/txtRF05L-BUKRS", bukrs),
        ("wnd[0]/usr/txtRF05L-GJAHR", year),
    ]:
        try:
            session.findById(field_id).text = value
        except Exception as e:
            log.warning("FB02-Attach: Feld %s nicht setzbar: %s", field_id, e)

    session.findById("wnd[0]").sendVKey(0)  # Enter → Beleg öffnen
    time.sleep(1.0)
    _dismiss_popups(session)
    try:
        log.info("FB02-Attach: Screen='%s' | Bar='%s'",
                 session.findById("wnd[0]/titl").text or "",
                 _bar_text(session))
    except Exception:
        pass

    # GOS_TOOLBOX öffnen und "Anhang anlegen" wählen
    gos_ok = False
    for context_item in ("%GOS_STORE_NEW", "%GOS_CREATE_ATT", "%GOS_STORE_ADD"):
        try:
            session.findById("wnd[0]/titl/shellcont/shell").pressContextButton("%GOS_TOOLBOX")
            time.sleep(0.4)
            session.findById("wnd[0]/titl/shellcont/shell").selectContextMenuItem(context_item)
            time.sleep(0.8)
            log.info("FB02-Attach: GOS-Menü '%s' selektiert", context_item)
            gos_ok = True
            break
        except Exception as e:
            log.warning("FB02-Attach: GOS '%s' fehlgeschlagen: %s", context_item, e)
            # Dialog schließen falls offen
            for _ in range(2):
                try: session.findById("wnd[1]").sendVKey(12)
                except Exception: break

    if not gos_ok:
        # Alternativer Weg: Shift+F7 (GOS-Shortcut) → dann Menü
        try:
            session.findById("wnd[0]").sendVKey(96)   # Shift+F7 = VKey 96 in manchen Systemen
            time.sleep(0.6)
            log.info("FB02-Attach: Shift+F7 für GOS gesendet")
        except Exception as e:
            log.error("FB02-Attach: GOS konnte nicht geöffnet werden: %s", e)
            return False

    # Datei-Upload-Dialog: Pfad + Dateiname setzen
    time.sleep(0.4)
    upload_ok = False
    for path_field, name_field in [
        ("wnd[1]/usr/ctxtDY_PATH",    "wnd[1]/usr/ctxtDY_FILENAME"),
        ("wnd[2]/usr/ctxtDY_PATH",    "wnd[2]/usr/ctxtDY_FILENAME"),
    ]:
        try:
            try:
                session.findById(path_field).text = pdf_dir
            except Exception:
                pass
            session.findById(name_field).text = pdf_name
            session.findById(name_field).caretPosition = len(pdf_name)
            # Bestätigen mit btn[11] (Enter oder OK)
            wnd_idx = path_field.split("/")[0]
            for btn in (f"{wnd_idx}/tbar[0]/btn[11]", f"{wnd_idx}/tbar[0]/btn[0]"):
                try:
                    session.findById(btn).press()
                    time.sleep(1.0)
                    upload_ok = True
                    log.info("FB02-Attach: Upload via %s/%s bestätigt", name_field, btn)
                    break
                except Exception:
                    pass
            if upload_ok:
                break
        except Exception as e:
            log.warning("FB02-Attach: Upload-Dialog %s fehlgeschlagen: %s", path_field, e)

    if not upload_ok:
        log.error("FB02-Attach: Kein Upload-Dialog gefunden")
        return False

    _dismiss_popups(session)

    # Beleg speichern (F11) um Anhang zu persistieren
    try:
        session.findById("wnd[0]/tbar[0]/btn[11]").press()
        time.sleep(1.0)
        _dismiss_popups(session)
        msg = _bar_text(session)
        log.info("FB02-Attach: Gespeichert | Bar='%s'", msg)
    except Exception as e:
        log.warning("FB02-Attach: Speichern fehlgeschlagen: %s", e)

    return True


# ---------------------------------------------------------------------------
# Excel-Parser (Ford-Motor-Template)
# ---------------------------------------------------------------------------

def parse_ford_excel(filepath: str) -> list[dict]:
    """
    Liest Ford-Motor-Template (xlsx/xlsm).

    Erwartete Struktur:
        Zeile 1: "Catensys US"
        Zeile 2: "Create Invoice" | | | | | | | "0440"
        Zeile 3: leer
        Zeile 4: Headers (Customer-Nr. | Month | Header-Text | Position |
                          Customer Material Nr | Currency | Amount | Invoice Nr. | Status)
        Zeile 5+: Daten

    Gibt Liste von Gruppen zurück (jede Gruppe = ein VA01-Auftrag):
        {
            group_key     : str   (customer_nr + "|" + header_text)
            customer_nr   : str
            header_text   : str   (BSTKD, max 30 Zeichen im SAP)
            month         : str   (Rohdatum aus Spalte B)
            currency      : str   (erste nicht-leere Währung der Gruppe)
            invoice_nr    : str   (leer = neu, sonst bereits gebucht)
            status        : str
            items         : list[{position, customer_material, betrag, currency}]
        }
    """
    ns = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

    with zipfile.ZipFile(filepath) as z:
        ss_xml    = z.read("xl/sharedStrings.xml").decode("utf-8")
        sheet_xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")

    ss_tree = ET.fromstring(ss_xml)
    shared: list[str] = [
        "".join(p.text or "" for p in si.findall(".//a:t", ns))
        for si in ss_tree.findall(".//a:si", ns)
    ]

    def _cell_val(c) -> str:
        t = c.get("t", "")
        v_el = c.find("a:v", ns)
        if v_el is None:
            return ""
        v = v_el.text or ""
        if t == "s":
            idx = int(v)
            return shared[idx] if idx < len(shared) else v
        return v

    def _col_letter(ref: str) -> str:
        m = re.match(r"([A-Z]+)", ref)
        return m.group(1) if m else ""

    # Spalten-Mapping: A=Customer-Nr, B=Month, C=Header-Text, D=Position,
    #                  E=Customer Material Nr, F=Currency, G=Amount,
    #                  H=Invoice Nr, I=Status
    col_map = {
        "A": "customer_nr", "B": "month",    "C": "header_text",
        "D": "position",    "E": "customer_material",
        "F": "currency",    "G": "betrag",
        "H": "invoice_nr",  "I": "status",
    }

    tree      = ET.fromstring(sheet_xml)
    groups: dict[str, dict] = {}
    order: list[str] = []

    for row_el in tree.findall(".//a:row", ns):
        rn = int(row_el.get("r", 0))
        if rn <= 4:
            continue

        row: dict[str, Any] = {v: "" for v in col_map.values()}
        for c in row_el.findall("a:c", ns):
            ref = c.get("r", "")
            col = _col_letter(ref)
            key = col_map.get(col)
            if key:
                row[key] = _cell_val(c)

        if not row["customer_nr"]:
            continue

        try:
            row["betrag"] = float(row["betrag"]) if row["betrag"] else 0.0
        except (ValueError, TypeError):
            row["betrag"] = 0.0

        if not row["currency"]:
            row["currency"] = "USD"

        gk = f"{row['customer_nr']}|{row['header_text']}"
        if gk not in groups:
            groups[gk] = {
                "group_key":    gk,
                "customer_nr":  row["customer_nr"],
                "header_text":  row["header_text"],
                "month":        row["month"],
                "currency":     row["currency"],
                "invoice_nr":   row["invoice_nr"],
                "status":       (row["status"] or "").strip().lower(),
                "items":        [],
            }
            order.append(gk)
        else:
            # Invoice-Nr aus erster belegter Zeile übernehmen
            if not groups[gk]["invoice_nr"] and row["invoice_nr"]:
                groups[gk]["invoice_nr"] = row["invoice_nr"]
                groups[gk]["status"]     = (row["status"] or "").strip().lower()

        groups[gk]["items"].append({
            "position":          row["position"],
            "customer_material": row["customer_material"].strip(),
            "betrag":            row["betrag"],
            "currency":          row["currency"],
        })

    result = [groups[k] for k in order]
    new_count  = sum(1 for g in result if g["status"] not in SKIP_STATUS)
    done_count = len(result) - new_count
    log.info(
        "Ford-Excel gelesen: %d Gruppen (%d neu / %d erledigt), %d Positionen",
        len(result), new_count, done_count,
        sum(len(g["items"]) for g in result),
    )
    return result


# ---------------------------------------------------------------------------
# Kernfunktion: record_invoice_ext_multi
# ---------------------------------------------------------------------------

def record_invoice_ext_multi(
    session,
    payload: dict,
    tracer: "_StepTracer | None" = None,
) -> dict:
    """
    Erstellt einen VA01-Auftrag für externe Kunden (0440 / C051).

    Pflicht-Keys im payload:
        customer    : SAP-Kundennummer (Sold-To = Ship-To)
        items       : list[{buchungstext, customer_material, betrag}]

    Optional:
        header_text : BSTKD (max 30 Zeichen)
        posting_date: DD.MM.YYYY – wenn leer → letzter Tag des Monats
        datum       : MM/YYYY (Alternative zu posting_date)
        currency    : Währung (Standard: USD)
        sales_org   : VKORG (Standard: C051)
        vkbur       : Sales Office (Standard: 6000)
        vkgrp       : Sales Group (Standard: 600)
        plant       : Werk (Standard: C082)
        zterm       : Zahlungsbedingung (Standard: 0001)
    """
    items = payload.get("items", [])
    if not items:
        raise RuntimeError("Keine Positionen (items) im Payload.")

    customer = str(payload.get("customer", "")).strip()
    if not customer:
        raise RuntimeError("Pflichtfeld 'customer' fehlt.")

    # Buchungsdatum
    posting_date = payload.get("posting_date", "")
    if not posting_date:
        datum = payload.get("datum", "")
        posting_date = _last_day_of_month(datum) if datum else datetime.now().strftime("%d.%m.%Y")
    # G-96: Lieferdatum faellt auf Wochenende (z. B. Monatsletzter) -> SAP
    # lehnt an vielen Kunden/Werken Wareneingaenge am Wochenende ab
    # ("No goods accepted on the specified delivery date"). Greift sowohl
    # bei automatisch berechnetem als auch bei explizit uebergebenem Datum.
    _posting_date_requested = posting_date
    posting_date = _snap_to_business_day(posting_date)
    if posting_date != _posting_date_requested:
        log.info(
            "Lieferdatum %s faellt auf Wochenende -> auf Werktag korrigiert: %s",
            _posting_date_requested, posting_date,
        )

    # BSTKD = Kopf-Bestelltext (aus Header-Text, max 30 Zeichen)
    header_text = str(payload.get("header_text", "") or "")[:30]

    currency    = payload.get("currency",  "USD")
    sales_org   = payload.get("sales_org", EXT_SALES_ORG)
    vkbur       = payload.get("vkbur",     EXT_VKBUR)
    vkgrp       = payload.get("vkgrp",     EXT_VKGRP)
    plant       = payload.get("plant",     EXT_PLANT)
    zterm       = payload.get("zterm",     EXT_ZTERM)
    material    = payload.get("material",  EXT_MATERIAL)
    doc_type    = EXT_DOC_TYPE

    total    = sum(float(p.get("betrag", 0) or 0) for p in items)
    if total < 0:
        doc_type = "ZG2"

    log.info(
        "VA01 EXT Start: Kd=%s Pos=%d DocType=%s Datum=%s BSTKD='%s' "
        "Währung=%s ZTERM=%s Werk=%s",
        customer, len(items), doc_type, posting_date,
        header_text, currency, zterm, plant,
    )

    T = tracer or _StepTracer(session)

    HDR_SUB   = "wnd[0]/usr/subSUBSCREEN_HEADER:SAPMV45A:4021"
    TAB_OV    = "wnd[0]/usr/tabsTAXI_TABSTRIP_OVERVIEW/tabpT\\01"
    HDR_FRAME = (f"{TAB_OV}/ssubSUBSCREEN_BODY:SAPMV45A:4400"
                 "/ssubHEADER_FRAME:SAPMV45A:4440")
    TBL       = (f"{TAB_OV}/ssubSUBSCREEN_BODY:SAPMV45A:4400"
                 "/subSUBSCREEN_TC:SAPMV45A:4900"
                 "/tblSAPMV45ATCTRL_U_ERF_AUFTRAG")
    KOND_TBL  = ("wnd[0]/usr/tabsTAXI_TABSTRIP_ITEM/tabpT\\05"
                 "/ssubSUBSCREEN_BODY:SAPLV69A:6201"
                 "/tblSAPLV69ATCTRL_KONDITIONEN")
    POAN_PATH = (f"{TAB_OV}/ssubSUBSCREEN_BODY:SAPMV45A:4400"
                 "/subSUBSCREEN_TC:SAPMV45A:4900"
                 "/subSUBSCREEN_BUTTONS:SAPMV45A:4050/btnBT_POAN")

    # ------------------------------------------------------------------
    # S1: VA01 öffnen + Initialmaske
    # ------------------------------------------------------------------
    with T.step(f"S1: VA01 öffnen (DocType={doc_type} VKORG={sales_org})"):
        session.findById("wnd[0]").maximize()
        _safe_navigate_to(session, "VA01", wait=1.0)
        try:
            session.findById("wnd[0]/usr/ctxtVBAK-AUART")
        except Exception:
            log.warning("VA01-Maske nicht sofort geladen - 2. Versuch.")
            _safe_navigate_to(session, "VA01", wait=1.5)
        _sfind(session, "wnd[0]/usr/ctxtVBAK-AUART").text = doc_type
        _sfind(session, "wnd[0]/usr/ctxtVBAK-VKORG").text = sales_org
        _sfind(session, "wnd[0]/usr/ctxtVBAK-VTWEG").text = EXT_DISTR_CHN
        _sfind(session, "wnd[0]/usr/ctxtVBAK-SPART").text = EXT_DIVISION
        # Sales Office + Sales Group (nur C051-spezifisch)
        try:
            session.findById("wnd[0]/usr/ctxtVBAK-VKBUR").text = vkbur
        except Exception as e:
            log.warning("S1: VKBUR nicht setzbar: %s", e)
        try:
            session.findById("wnd[0]/usr/ctxtVBAK-VKGRP").text = vkgrp
        except Exception as e:
            log.warning("S1: VKGRP nicht setzbar: %s", e)
        session.findById("wnd[0]").sendVKey(0)
        time.sleep(1.0)
        _dismiss_popups(session)

    # ------------------------------------------------------------------
    # S2: Auftraggeber, Warenempfänger, BSTKD
    # ------------------------------------------------------------------
    with T.step(f"S2: Auftraggeber={customer} BSTKD='{header_text}'"):
        _sfind(session,
               f"{HDR_SUB}/subPART-SUB:SAPMV45A:4701/ctxtKUAGV-KUNNR").text = customer
        _sfind(session,
               f"{HDR_SUB}/subPART-SUB:SAPMV45A:4701/ctxtKUWEV-KUNNR").text = customer
        if header_text:
            try:
                _sfind(session, f"{HDR_SUB}/txtVBKD-BSTKD").text = header_text
            except Exception as e:
                log.warning("S2: BSTKD nicht setzbar: %s", e)

    # ------------------------------------------------------------------
    # S3: Kopfdaten (Lieferdatum, Preisdatum, INCO, AUGRU, ZTERM)
    # ------------------------------------------------------------------
    with T.step(f"S3: Kopfdaten Datum={posting_date} INCO={EXT_INCO1}/{EXT_INCO2}"):
        session.findById("wnd[0]/usr/tabsTAXI_TABSTRIP_OVERVIEW/tabpT\\01").select()
        time.sleep(0.3)
        _sfind(session, f"{HDR_FRAME}/ctxtRV45A-KETDAT").text = posting_date
        _sfind(session, f"{HDR_FRAME}/ctxtVBKD-PRSDT").text  = posting_date
        _sfind(session, f"{HDR_FRAME}/ctxtVBKD-INCO1").text  = EXT_INCO1
        _sfind(session, f"{HDR_FRAME}/txtVBKD-INCO2").text   = EXT_INCO2
        _sfind(session, f"{HDR_FRAME}/cmbVBAK-AUGRU").key    = EXT_AUGRU
        try:
            _sfind(session, f"{HDR_FRAME}/ctxtVBKD-ZTERM").text = zterm
        except Exception as e:
            log.warning("S3: ZTERM nicht setzbar: %s", e)

    # ------------------------------------------------------------------
    # S4..S(3+N): Pro Position
    # ------------------------------------------------------------------
    for idx, pos in enumerate(items):
        D   = min(idx, 1)   # Sichtbare Tabellenzeile (0 oder 1)
        txt = str(pos.get("buchungstext",  pos.get("position", "")) or "")[:40]
        kdmat   = str(pos.get("customer_material", "") or "")[:40]
        betrag  = round(abs(float(pos.get("betrag", 0) or 0)), 2)
        pos_cur = pos.get("currency", currency)
        betrag_str = f"{betrag:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        lbl = f"Pos {idx + 1}/{len(items)}"

        with T.step(f"S{4 + idx}: {lbl} '{txt[:20]}' {betrag_str} {pos_cur}"):
            log.info("VA01 EXT %s D=%d betrag=%s KDMAT=%s", lbl, D, betrag_str, kdmat)

            # --- Übersichts-Tab aktivieren ---
            try:
                session.findById("wnd[0]/usr/tabsTAXI_TABSTRIP_OVERVIEW/tabpT\\01").select()
                time.sleep(0.2)
            except Exception:
                pass

            # Ab Pos 3 (idx≥2): POAN drücken
            if idx >= 2:
                try:
                    prev = f"{TBL}/ctxtRV45A-MABNR[1,1]"
                    session.findById(prev).setFocus()
                    session.findById(prev).caretPosition = 6
                except Exception:
                    pass
                try:
                    session.findById(POAN_PATH).press()
                    time.sleep(0.4)
                except Exception as e:
                    log.warning("%s: POAN fehlgeschlagen: %s", lbl, e)

            # --- Übersichtszeile befüllen ---
            _sfind(session, f"{TBL}/ctxtRV45A-MABNR[1,{D}]").text = material
            try:
                session.findById(f"{TBL}/txtRV45A-KWMENG[2,{D}]").text = "1"
            except Exception:
                pass
            try:
                session.findById(f"{TBL}/ctxtVBAP-VRKME[3,{D}]").text = EXT_UNIT
            except Exception:
                pass
            # ARKTX (Positionstext)
            try:
                session.findById(f"{TBL}/txtVBAP-ARKTX[5,{D}]").text = txt
            except Exception:
                pass
            # KDMAT (Kunden-Material-Nr)
            if kdmat:
                try:
                    session.findById(f"{TBL}/ctxtVBAP-KDMAT[6,{D}]").text = kdmat
                except Exception as e:
                    log.warning("%s: KDMAT nicht setzbar in Übersicht: %s", lbl, e)
            # Lieferdatum
            try:
                session.findById(f"{TBL}/ctxtRV45A-ETDAT[11,{D}]").text = posting_date
            except Exception:
                pass
            # Werk in Übersicht
            try:
                session.findById(f"{TBL}/ctxtVBAP-WERKS[12,{D}]").text = plant
            except Exception:
                pass

            # --- Goto Header: menu[2]/menu[1]/menu[0] ---
            # Focus auf KDMAT setzen vor Goto (laut VBA-Recording)
            if kdmat:
                try:
                    el = session.findById(f"{TBL}/ctxtVBAP-KDMAT[6,{D}]")
                    el.setFocus()
                    el.caretPosition = 0
                except Exception:
                    pass
            session.findById("wnd[0]/mbar/menu[2]/menu[1]/menu[0]").select()
            for _ in range(5):
                session.findById("wnd[0]").sendVKey(0)
                time.sleep(0.15)
            _dismiss_popups(session)

            # G-96: SAP-Fachfehler (z. B. "No goods accepted on the
            # specified delivery date") VOR dem Zugriff auf den Header-Tab
            # erkennen - sonst schlaegt die Navigation wegen der offenen
            # Fehlermeldung fehl und der folgende findById() crasht mit
            # einem schwer lesbaren COM-Fehler, der den eigentlichen Grund
            # verschleiert.
            _err = _sap_error_message(session)
            if _err:
                raise RuntimeError(
                    f"{lbl}: SAP meldet einen Fehler bei dieser Position "
                    f"(Lieferdatum/Werk/Kunde pruefen) - {_err}"
                )

            # Header-Tab T\01: AUDAT + WAERK + ZTERM (erste Position)
            session.findById("wnd[0]/usr/tabsTAXI_TABSTRIP_HEAD/tabpT\\01").select()
            H1 = ("wnd[0]/usr/tabsTAXI_TABSTRIP_HEAD/tabpT\\01"
                  "/ssubSUBSCREEN_BODY:SAPMV45A:4301")
            try:
                session.findById(f"{H1}/ctxtVBAK-AUDAT").text = posting_date
            except Exception:
                pass
            try:
                session.findById(f"{H1}/ctxtVBAK-WAERK").text = pos_cur
            except Exception:
                pass
            # ZTERM im Header-Detail-Tab setzen (erster Durchlauf reicht)
            if idx == 0:
                try:
                    session.findById(f"{H1}/ctxtVBKD-ZTERM").text = zterm
                    log.info("ZTERM %r im Header-Detail-Tab gesetzt.", zterm)
                except Exception as e:
                    log.warning("ZTERM im Header-Detail-Tab nicht setzbar: %s", e)

            # T\04 → Enter (Datumswarnung abfangen)
            session.findById("wnd[0]/usr/tabsTAXI_TABSTRIP_HEAD/tabpT\\04").select()
            session.findById("wnd[0]").sendVKey(0)
            sbar = _bar_text(session)
            if "vergangenheit" in sbar.lower() or "in the past" in sbar.lower():
                session.findById("wnd[0]").sendVKey(0)

            # T\03 + T\02 (nur Select, kein Dateneintrag)
            try:
                session.findById("wnd[0]/usr/tabsTAXI_TABSTRIP_HEAD/tabpT\\03").select()
            except Exception:
                pass
            try:
                session.findById("wnd[0]/usr/tabsTAXI_TABSTRIP_HEAD/tabpT\\02").select()
            except Exception:
                pass

            # F3 (Back) zurück zur Übersicht
            session.findById("wnd[0]/tbar[0]/btn[3]").press()
            time.sleep(0.4)
            _dismiss_popups(session)

            # --- F2 von MABNR → Positionsdetail ---
            try:
                session.findById("wnd[0]/usr/tabsTAXI_TABSTRIP_OVERVIEW/tabpT\\01").select()
            except Exception:
                pass
            mat_cell = f"{TBL}/ctxtRV45A-MABNR[1,{D}]"
            _sfind(session, mat_cell).setFocus()
            try:
                session.findById(mat_cell).caretPosition = 6
            except Exception:
                pass
            session.findById("wnd[0]").sendVKey(2)   # F2 = Positionsdetail
            time.sleep(0.8)
            _dismiss_popups(session)

            # Tab T\03: WERKS
            session.findById("wnd[0]/usr/tabsTAXI_TABSTRIP_ITEM/tabpT\\03").select()
            T03 = ("wnd[0]/usr/tabsTAXI_TABSTRIP_ITEM/tabpT\\03"
                   "/ssubSUBSCREEN_BODY:SAPMV45A:4452")
            _sfind(session, f"{T03}/ctxtVBAP-WERKS").text = plant

            # Tab T\04: KTGRM = Z4
            session.findById("wnd[0]/usr/tabsTAXI_TABSTRIP_ITEM/tabpT\\04").select()
            T04 = ("wnd[0]/usr/tabsTAXI_TABSTRIP_ITEM/tabpT\\04"
                   "/ssubSUBSCREEN_BODY:SAPMV45A:4453")
            try:
                session.findById(f"{T04}/cmbVBAP-KTGRM").key = EXT_KTGRM
            except Exception as e:
                log.warning("%s: KTGRM=%s nicht setzbar: %s", lbl, EXT_KTGRM, e)

            # Tab T\05: PR00-Kondition
            session.findById("wnd[0]/usr/tabsTAXI_TABSTRIP_ITEM/tabpT\\05").select()
            time.sleep(0.6)
            _dismiss_popups(session)

            T05_BASE = ("wnd[0]/usr/tabsTAXI_TABSTRIP_ITEM/tabpT\\05"
                        "/ssubSUBSCREEN_BODY:SAPLV69A:6201")
            KOAN_BTN = f"{T05_BASE}/subSUBSCREEN_PUSHBUTTONS:SAPLV69A:1000/btnBT_KOAN"

            # Primär: VBA-Zeilennummer 19 (0-basiert = VBA-Zeile 20)
            # Fallback: KOAN + Zeile 1
            PR00_ROW = 19
            try:
                el = session.findById(f"{KOND_TBL}/ctxtKOMV-KSCHL[1,{PR00_ROW}]")
                existing = (el.text or "").strip()
                if existing and existing != "PR00":
                    # Schema hat dort bereits eine andere Kondition → KOAN
                    raise Exception(f"Zeile 19 belegt mit {existing!r}, nutze KOAN")
                # PR00 an Zeile 19 setzen (ggf. leer oder bereits PR00)
                el.text = "PR00"
                log.info("%s: PR00 in Zeile 19 gesetzt", lbl)
            except Exception as e:
                log.warning("%s: Zeile 19 nicht nutzbar (%s) → KOAN + Zeile 1", lbl, e)
                try:
                    session.findById(KOAN_BTN).press()
                    time.sleep(0.4)
                except Exception as e2:
                    log.warning("%s: KOAN-Button fehlgeschlagen: %s", lbl, e2)
                PR00_ROW = 1
                _sfind(session, f"{KOND_TBL}/ctxtKOMV-KSCHL[1,{PR00_ROW}]").text = "PR00"
                log.info("%s: PR00 in KOAN-Zeile 1 gesetzt", lbl)

            T.steps[-1]["pr00_row"] = PR00_ROW

            # Betrag, Währung, Einheit
            _sfind(session, f"{KOND_TBL}/txtKOMV-KBETR[3,{PR00_ROW}]").text = betrag_str
            try:
                session.findById(f"{KOND_TBL}/ctxtRV61A-KOEIN[4,{PR00_ROW}]").text = pos_cur
            except Exception:
                pass
            try:
                session.findById(f"{KOND_TBL}/txtKOMV-KPEIN[5,{PR00_ROW}]").text = "1"
            except Exception:
                pass
            kmein = f"{KOND_TBL}/ctxtKOMV-KMEIN[6,{PR00_ROW}]"
            try:
                session.findById(kmein).text = EXT_UNIT
                session.findById(kmein).setFocus()
                session.findById(kmein).caretPosition = 2
            except Exception:
                pass
            session.findById("wnd[0]").sendVKey(0)
            time.sleep(0.4)
            _dismiss_popups(session)

            # F3 zurück zur Übersicht
            session.findById("wnd[0]/tbar[0]/btn[3]").press()
            time.sleep(0.4)
            _dismiss_popups(session)

    # ------------------------------------------------------------------
    # Sichern (F11) + Belegnummer lesen
    # ------------------------------------------------------------------
    s_save = 4 + len(items)
    sales_order = ""
    with T.step(f"S{s_save}: Sichern (F11) + Belegnummer"):
        session.findById("wnd[0]/tbar[0]/btn[11]").press()
        time.sleep(1.5)
        msg   = _bar_text(session)
        match = re.search(r"(\d{5,10})", msg)
        sales_order = match.group(1) if match else ""
        if not sales_order:
            raise RuntimeError(
                f"Belegnummer nicht in SAP-Statusleiste. Meldung: {msg!r}"
            )
        log.info("VA01 EXT erfolgreich: Auftrag %s angelegt.", sales_order)
        T.steps[-1]["sales_order"] = sales_order

    # ------------------------------------------------------------------
    # Faktura anlegen: VA02 → Sales document → Billing (menu[8]) → F11
    # ------------------------------------------------------------------
    # Korrekte Methode für C051/ZTA laut SAP-Screenshot:
    # Sales document → Billing (menu[0]/menu[8]).
    # _create_billing_ext() navigiert über VA02 wie _create_billing_and_export_pdf()
    # für C060, aber verwendet menu[8] statt menu[9].
    # ------------------------------------------------------------------
    invoice_nr = ""
    pdf_path   = ""
    s_bill = s_save + 1
    with T.step(f"S{s_bill}: Faktura anlegen via VA02→Billing (Auftrag {sales_order})"):
        try:
            invoice_nr = _create_billing_ext(session, sales_order)
            T.steps[-1]["invoice_nr"] = invoice_nr
            T.steps[-1]["sap_msg"]    = _bar_text(session)
            if not invoice_nr:
                log.warning("Faktura-Nr. nicht ermittelt für Auftrag %s", sales_order)
        except Exception as e:
            log.error("Faktura-Anlage fehlgeschlagen: %s", e)
            T.steps[-1]["error"] = str(e)

    return {
        "sales_order": sales_order,
        "invoice_nr":  invoice_nr,
        "pdf_path":    pdf_path,
        "message":     _bar_text(session),
        "steps":       T.steps,
    }
