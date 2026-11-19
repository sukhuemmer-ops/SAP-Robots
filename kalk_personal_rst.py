#!/usr/bin/env python3
"""
kalk_personal_rst.py  –  Personal-Rückstellungskalkulation BuKrs 0435
======================================================================
Berechnet monatliche Personal-Rückstellungen und erzeugt den Buchungs-
Report im Format Buchung_FI.xlsx (8 Kategorien × alle KSTs).

Kategorien:
  a. offene Urlaubstage          → Resturlaub × Tagessatz
  b. Gleitzeit-RST [390005]      → Überstunden × Stundensatz
  c. Erfolgsbeteiligung [390004] → Stammdaten Feld / 12 (monatlich)
  d. Tantieme Management [390004]→ Stammdaten Feld / 12 (monatlich)
  e. Urlaubgeld-RST [390011]     → Stammdaten U-Geld / 12
  f. Weihnachtsgeld [390012]     → Stammdaten W-Geld / 12
  g. T-ZUG [399012]              → Stammdaten T-Zug A+B / 12
  h. Transformationsgeld         → Stammdaten Feld / 12

Ausführen:
  python kalk_personal_rst.py \\
      --stamm       Personal-Stamm-Daten.xlsx \\
      --ueberstunden Ueberstunden_2026_08.xlsx \\
      --resturlaub   Resturlaub_2026_08.xlsx \\
      --periode     2026-08-31 \\
      [--vormonat   Buchung_FI_2026_07.xlsx] \\
      [--ausgabe    Buchung_FI_2026_08.xlsx]

Hilfsprogramm zum Erstellen leerer Input-Templates:
  python kalk_personal_rst.py --stamm Personal-Stamm-Daten.xlsx --create-templates
"""

import argparse
import sys
import os
import json
from datetime import datetime, date
from collections import defaultdict

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    sys.exit("Fehler: openpyxl nicht installiert. Bitte: pip install openpyxl --break-system-packages")


# ─────────────────────────────────────────────────────────────────
# Konstanten
# ─────────────────────────────────────────────────────────────────

BUKRS = "0435"

# ─────────────────────────────────────────────────────────────────
# SV-Konfiguration — Defaults 2026
# (überschreibbar via --sv-config JSON oder CLI-Parameter)
# ─────────────────────────────────────────────────────────────────

SV_DEFAULTS_2026: dict = {
    "jahr":        2026,
    "arbeitstage": 252,
    # AG-Beitragssätze in Prozent
    "kv_ag":     7.30,   # KV Basissatz AG
    "kv_zusatz": 1.25,   # Zusatzbeitrag KV (kassenindividuell, AG-Anteil)
    "rv_ag":     9.30,   # Rentenversicherung AG
    "av_ag":     1.30,   # Arbeitslosenversicherung AG
    "pv_ag":     1.80,   # Pflegeversicherung AG (ohne Sonderfälle Kinderlose)
    # Beitragsbemessungsgrenzen jährlich in €
    "bbg_kv":  69_750,   # KV + PV
    "bbg_pv":  69_750,
    "bbg_rv": 101_400,   # RV + AV
    "bbg_av": 101_400,
}


def load_sv_config(config_path: str | None, args) -> dict:
    """
    Lädt SV-Konfiguration.
    Priorität: JSON-Datei > CLI-Parameter > Defaults 2026.
    """
    cfg = dict(SV_DEFAULTS_2026)

    # 1. JSON-Datei
    if config_path:
        if not os.path.exists(config_path):
            print(f"WARNUNG: --sv-config Datei nicht gefunden: {config_path} → Defaults verwenden")
        else:
            try:
                with open(config_path, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                cfg.update({k: v for k, v in loaded.items() if k in SV_DEFAULTS_2026})
                print(f"SV-Konfiguration geladen aus: {config_path} (Jahr {cfg.get('jahr', '?')})")
            except Exception as e:
                print(f"WARNUNG: Fehler beim Lesen von {config_path}: {e} → Defaults verwenden")

    # 2. CLI-Parameter überschreiben JSON/Defaults (nur wenn explizit angegeben)
    cli_map = {
        "kv_ag":     "kv_ag",
        "kv_zusatz": "kv_zusatz",
        "rv_ag":     "rv_ag",
        "av_ag":     "av_ag",
        "pv_ag":     "pv_ag",
        "bbg_kv":    "bbg_kv",
        "bbg_pv":    "bbg_pv",
        "bbg_rv":    "bbg_rv",
        "bbg_av":    "bbg_av",
    }
    for arg_name, cfg_key in cli_map.items():
        val = getattr(args, arg_name, None)
        if val is not None:
            cfg[cfg_key] = float(val)

    print(
        f"SV-Parameter: KV {cfg['kv_ag']}% + ZB {cfg['kv_zusatz']}% | "
        f"RV {cfg['rv_ag']}% | AV {cfg['av_ag']}% | PV {cfg['pv_ag']}% | "
        f"BBG KV/PV {cfg['bbg_kv']:,.0f} € | BBG RV/AV {cfg['bbg_rv']:,.0f} €"
    )
    return cfg


def calc_sv_faktor_bbg(bruttogehalt_monat: float, cfg: dict) -> float:
    """
    Berechnet den SV-Multiplikator für Rückstellungen unter Berücksichtigung
    der Beitragsbemessungsgrenzen (BBG).

    Rückgabe: Faktor ≥ 1.0  (z.B. 1.2095 bei 20,95% AG-SV-Satz)
    Verwendung: RST_incl_SV = RST_excl_SV × faktor

    Für Personen unterhalb der BBG entspricht der Faktor dem vollen AG-SV-Satz.
    Für Personen oberhalb der BBG wird der SV-Beitrag gekappt → kleinerer Faktor.
    """
    if bruttogehalt_monat <= 0:
        return 1.0

    bbg_kv_m = cfg["bbg_kv"] / 12
    bbg_pv_m = cfg["bbg_pv"] / 12
    bbg_rv_m = cfg["bbg_rv"] / 12
    bbg_av_m = cfg["bbg_av"] / 12

    basis_kv = min(bruttogehalt_monat, bbg_kv_m)
    basis_pv = min(bruttogehalt_monat, bbg_pv_m)
    basis_rv = min(bruttogehalt_monat, bbg_rv_m)
    basis_av = min(bruttogehalt_monat, bbg_av_m)

    ag_sv_monat = (
        basis_kv * (cfg["kv_ag"] + cfg["kv_zusatz"]) / 100
        + basis_pv * cfg["pv_ag"] / 100
        + basis_rv * cfg["rv_ag"] / 100
        + basis_av * cfg["av_ag"] / 100
    )

    return 1.0 + ag_sv_monat / bruttogehalt_monat


# SAP-Kontonummern je Kategorie (für Dokumentation)
KATEGORIE_INFO = {
    "a": {"label": "a. offene Urlaubstage",           "konto": None},
    "b": {"label": "b. Gleitzeit-RST [390005]",       "konto": "390005"},
    "c": {"label": "c. Erfolgsbeteiligung [390004]",  "konto": "390004"},
    "d": {"label": "d. Tantieme Management [390004]", "konto": "390004"},
    "e": {"label": "e. Urlaubgeld-RST [390011]",      "konto": "390011"},
    "f": {"label": "f. Weihnachtsgeld [390012]",      "konto": "390012"},
    "g": {"label": "g. T-ZUG [399012]",               "konto": "399012"},
    "h": {"label": "h. Transformationsgeld",           "konto": None},
}

KATEGORIEN_ORDER = ["a", "b", "c", "d", "e", "f", "g", "h"]

# Output-Spalten-Header (Row 1)
OUTPUT_HEADER = [
    None, None, "CCtr",
    "Lohn/Gehalt Monat", "SV Monat",
    "Lohn/Gehalt YTD", "SV YTD",
    "Verbrauch Lohn/Gehalt", "Verbrauch SV",
    None, None, "incl SV", None, None, "excl. SV", "SV"
]


# ─────────────────────────────────────────────────────────────────
# 1. Personal-Stammdaten laden
# ─────────────────────────────────────────────────────────────────

def load_stammdaten(path: str) -> list[dict]:
    """
    Liest Personal-Stamm-Daten aus Excel.
    Erwartet Header in Zeile 1:
      Art | Start | Ende | Pers Nr | KST | Bruttogehalt lt. Loga |
      Wochenstunden | Stundensatz LOGA | Erfolgsbeteiligung |
      Tantieme/Bonus AT | U-Geld | W-Geld | T-Zug A und B |
      Transformationsgeld | Urlaubstage | Zusatz SV
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    # Header-Mapping (case-insensitiv, Leerzeichen/Zeilenumbrüche normieren)
    header_row = [
        str(ws.cell(1, c).value or "").strip().replace("\n", " ").lower()
        for c in range(1, ws.max_column + 1)
    ]

    COL_MAP = {
        "art":                 "art",
        "start":               "start",
        "ende":                "ende",
        "pers nr":             "pers_nr",
        "pers nr ":            "pers_nr",
        "kst":                 "kst",
        "bruttogehalt lt. loga": "bruttogehalt",
        "wochenstunden":       "wochenstunden",
        "stundensatz loga":    "stundensatz",
        "erfolgsbeteiligung":  "erfolgsbeteiligung",
        "tantieme/bonus at (betr.jahresverr.)": "tantieme",
        "u-geld":              "u_geld",
        "w-geld":              "w_geld",
        "t-zug a und b":       "t_zug",
        "transformationsgeld": "transformationsgeld",
        "urlaubstage":         "urlaubstage",
        "zusatz sv":           "zusatz_sv",
    }

    col_idx = {}
    for i, h in enumerate(header_row):
        for key, field in COL_MAP.items():
            if key in h:
                col_idx[field] = i + 1
                break

    required = ["kst", "stundensatz", "wochenstunden"]
    for req in required:
        if req not in col_idx:
            print(f"WARNUNG: Stammdaten-Spalte '{req}' nicht gefunden. "
                  f"Gefundene Header: {header_row}")

    records = []
    for r in range(2, ws.max_row + 1):
        row_vals = {field: ws.cell(r, c).value for field, c in col_idx.items()}
        # Leere Zeilen überspringen
        if not row_vals.get("kst") and not row_vals.get("pers_nr"):
            continue
        # Numerische Felder bereinigen
        for numfeld in ["bruttogehalt", "wochenstunden", "stundensatz",
                        "erfolgsbeteiligung", "tantieme", "u_geld", "w_geld",
                        "t_zug", "transformationsgeld", "urlaubstage", "zusatz_sv"]:
            val = row_vals.get(numfeld)
            try:
                row_vals[numfeld] = float(val) if val is not None else 0.0
            except (TypeError, ValueError):
                row_vals[numfeld] = 0.0

        row_vals["kst"] = str(row_vals.get("kst") or "").strip()
        row_vals["pers_nr"] = str(row_vals.get("pers_nr") or "").strip()
        records.append(row_vals)

    print(f"Stammdaten: {len(records)} Personen geladen aus {os.path.basename(path)}")
    return records


# ─────────────────────────────────────────────────────────────────
# 2. Überstunden-Import
# ─────────────────────────────────────────────────────────────────

def load_ueberstunden(path: str) -> dict[str, float]:
    """
    Liest monatliche Überstunden-Datei.
    Format: Pers Nr | KST | Name | Überstunden (Stunden)
    Gibt dict zurück: pers_nr → überstunden_stunden
    (Aggregation nach KST erfolgt in calc_provisions via Stammdaten)
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    result = {}  # pers_nr → stunden
    header = [str(ws.cell(1, c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]

    # Spalten suchen
    col_pers, col_kst, col_ust = None, None, None
    for i, h in enumerate(header):
        if "pers" in h: col_pers = i + 1
        if "kst"  in h: col_kst  = i + 1
        if "über" in h or "ust" in h or "stunden" in h: col_ust = i + 1

    if col_ust is None:
        print("WARNUNG: Überstunden-Spalte nicht gefunden – 0 Stunden für alle.")
        return {}

    for r in range(2, ws.max_row + 1):
        pers = str(ws.cell(r, col_pers).value or "").strip() if col_pers else ""
        kst  = str(ws.cell(r, col_kst).value  or "").strip() if col_kst  else ""
        val  = ws.cell(r, col_ust).value
        try:
            stunden = float(val) if val is not None else 0.0
        except (TypeError, ValueError):
            stunden = 0.0
        key = pers or kst
        if key:
            result[key] = result.get(key, 0.0) + stunden

    print(f"Überstunden: {len(result)} Einträge geladen aus {os.path.basename(path)}")
    return result


# ─────────────────────────────────────────────────────────────────
# 3. Resturlaub-Import
# ─────────────────────────────────────────────────────────────────

def load_resturlaub(path: str) -> dict[str, float]:
    """
    Liest monatliche Resturlaub-Datei.
    Format: Pers Nr | KST | Name | Resturlaub_Tage
    Gibt dict zurück: pers_nr → resturlaub_tage
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    result = {}
    header = [str(ws.cell(1, c).value or "").strip().lower() for c in range(1, ws.max_column + 1)]

    col_pers, col_kst, col_rest = None, None, None
    for i, h in enumerate(header):
        if "pers" in h: col_pers = i + 1
        if "kst"  in h: col_kst  = i + 1
        if "rest" in h or "urlaub" in h or "tag" in h: col_rest = i + 1

    if col_rest is None:
        print("WARNUNG: Resturlaub-Spalte nicht gefunden – 0 Tage für alle.")
        return {}

    for r in range(2, ws.max_row + 1):
        pers = str(ws.cell(r, col_pers).value or "").strip() if col_pers else ""
        kst  = str(ws.cell(r, col_kst).value  or "").strip() if col_kst  else ""
        val  = ws.cell(r, col_rest).value
        try:
            tage = float(val) if val is not None else 0.0
        except (TypeError, ValueError):
            tage = 0.0
        key = pers or kst
        if key:
            result[key] = tage  # Aktueller Stand (nicht kumulativ)

    print(f"Resturlaub: {len(result)} Einträge geladen aus {os.path.basename(path)}")
    return result


# ─────────────────────────────────────────────────────────────────
# 4. YTD-Vormonat laden
# ─────────────────────────────────────────────────────────────────

def load_ytd_vormonat(path: str) -> dict[tuple, tuple]:
    """
    Liest YTD-Werte aus Vormonats-Buchung_FI.xlsx.
    Gibt dict zurück: (kategorie_label, kst) → (ytd_lg, ytd_sv)
    """
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active

    ytd = {}
    for r in range(2, ws.max_row + 1):
        kat   = ws.cell(r, 2).value
        kst   = ws.cell(r, 3).value
        ytd_lg = ws.cell(r, 6).value or 0.0
        ytd_sv = ws.cell(r, 7).value or 0.0
        if kat and kst:
            ytd[(str(kat).strip(), str(kst).strip())] = (float(ytd_lg), float(ytd_sv))

    print(f"Vormonat YTD: {len(ytd)} Zeilen geladen aus {os.path.basename(path)}")
    return ytd


# ─────────────────────────────────────────────────────────────────
# 5. Berechnung der Rückstellungen
# ─────────────────────────────────────────────────────────────────

def calc_sv_rate(person: dict, sv_cfg: dict | None = None) -> float:
    """
    SV-Satz (Dezimalrate, z.B. 0.2095) für Rückstellungsberechnung.

    Bevorzugt BBG-aware Berechnung (bruttogehalt + sv_cfg mit BBG-Kappen).
    Fallback: altes Verhalten (zusatz_sv / bruttogehalt aus Stammdaten).
    """
    if sv_cfg is None:
        sv_cfg = dict(SV_DEFAULTS_2026)
    brutto = person.get("bruttogehalt", 0.0)
    if brutto and brutto > 0:
        # BBG-aware: Faktor - 1 = Satz
        return calc_sv_faktor_bbg(brutto, sv_cfg) - 1.0
    # Fallback: Stammdaten-Methode
    zusatz = person.get("zusatz_sv", 0.0)
    if zusatz and zusatz > 1.0:
        # zusatz_sv wird als Multiplikator gespeichert (z.B. 1.2095) → Rate = faktor - 1
        return min(zusatz - 1.0, 0.25)
    return 0.0


def calc_provisions(
    stamm: list[dict],
    ueberstunden: dict[str, float],
    resturlaub: dict[str, float],
    ytd_prev: dict[tuple, tuple],
    kategorie_labels: dict[str, str],
    sv_cfg: dict | None = None,
) -> dict[str, dict[str, dict]]:
    """
    Berechnet Rückstellungen je Kategorie und KST.

    Rückgabe: {kategorie_key: {kst: {lg_monat, sv_monat, verbrauch_lg, verbrauch_sv}}}
    """
    if sv_cfg is None:
        sv_cfg = dict(SV_DEFAULTS_2026)

    # Gruppiere Stammdaten nach KST
    stamm_by_kst: dict[str, list[dict]] = defaultdict(list)
    stamm_by_pers: dict[str, dict] = {}
    for p in stamm:
        kst = p.get("kst", "")
        if kst:
            stamm_by_kst[kst].append(p)
        pnr = p.get("pers_nr", "")
        if pnr:
            stamm_by_pers[pnr] = p

    # Alle KSTs aus Stammdaten
    all_kst = sorted(stamm_by_kst.keys())

    result: dict[str, dict[str, dict]] = {k: {} for k in KATEGORIEN_ORDER}

    for kst, persons in stamm_by_kst.items():
        for kat in KATEGORIEN_ORDER:
            lg_monat = 0.0
            sv_monat = 0.0
            verbrauch_lg = 0.0
            verbrauch_sv = 0.0

            if kat == "a":
                # offene Urlaubstage: Resturlaub × Tagessatz pro Person
                # Tagessatz = Stundensatz × (Wochenstunden / 5)
                ytd_label = kategorie_labels[kat]
                prev_ytd_lg, prev_ytd_sv = ytd_prev.get((ytd_label, kst), (0.0, 0.0))

                ytd_lg_neu = 0.0
                ytd_sv_neu = 0.0
                for p in persons:
                    pnr = p.get("pers_nr", "")
                    wh  = p.get("wochenstunden", 40.0) or 40.0
                    std = p.get("stundensatz", 0.0) or 0.0
                    tagessatz = std * (wh / 5.0)
                    # Resturlaub per Pers-Nr oder KST
                    rest = resturlaub.get(pnr, resturlaub.get(kst, 0.0))
                    person_ytd = rest * tagessatz
                    sv_rate = calc_sv_rate(p, sv_cfg)
                    ytd_lg_neu += person_ytd
                    ytd_sv_neu += person_ytd * sv_rate

                lg_monat = ytd_lg_neu - prev_ytd_lg
                sv_monat = ytd_sv_neu - prev_ytd_sv

            elif kat == "b":
                # Gleitzeit: Überstunden × Stundensatz pro Person
                ytd_label = kategorie_labels[kat]
                prev_ytd_lg, prev_ytd_sv = ytd_prev.get((ytd_label, kst), (0.0, 0.0))

                monat_lg = 0.0
                monat_sv = 0.0
                for p in persons:
                    pnr = p.get("pers_nr", "")
                    std = p.get("stundensatz", 0.0) or 0.0
                    ust = ueberstunden.get(pnr, ueberstunden.get(kst, 0.0))
                    val = ust * std
                    sv_rate = calc_sv_rate(p, sv_cfg)
                    monat_lg += val
                    monat_sv += val * sv_rate

                lg_monat = monat_lg
                sv_monat = monat_sv

            elif kat == "c":
                # Erfolgsbeteiligung: jährlicher Betrag / 12
                for p in persons:
                    annual = p.get("erfolgsbeteiligung", 0.0) or 0.0
                    monat  = annual / 12.0
                    sv_rate = calc_sv_rate(p, sv_cfg)
                    lg_monat += monat
                    sv_monat += monat * sv_rate

            elif kat == "d":
                # Tantieme/Bonus: jährlicher Betrag / 12
                for p in persons:
                    annual = p.get("tantieme", 0.0) or 0.0
                    monat  = annual / 12.0
                    sv_rate = calc_sv_rate(p, sv_cfg)
                    lg_monat += monat
                    sv_monat += monat * sv_rate

            elif kat == "e":
                # Urlaubgeld: jährlicher Betrag / 12
                for p in persons:
                    annual = p.get("u_geld", 0.0) or 0.0
                    monat  = annual / 12.0
                    sv_rate = calc_sv_rate(p, sv_cfg)
                    lg_monat += monat
                    sv_monat += monat * sv_rate

            elif kat == "f":
                # Weihnachtsgeld: jährlicher Betrag / 12
                for p in persons:
                    annual = p.get("w_geld", 0.0) or 0.0
                    monat  = annual / 12.0
                    sv_rate = calc_sv_rate(p, sv_cfg)
                    lg_monat += monat
                    sv_monat += monat * sv_rate

            elif kat == "g":
                # T-ZUG: jährlicher Betrag / 12 (Monat als Rückstellung)
                # Wenn bereits verbraucht (T-ZUG ausbezahlt): im Verbrauch-Feld ausweisen
                ytd_label = kategorie_labels[kat]
                prev_ytd_lg, prev_ytd_sv = ytd_prev.get((ytd_label, kst), (0.0, 0.0))

                for p in persons:
                    annual = p.get("t_zug", 0.0) or 0.0
                    monat  = annual / 12.0
                    sv_rate = calc_sv_rate(p, sv_cfg)
                    lg_monat += monat
                    sv_monat += monat * sv_rate

            elif kat == "h":
                # Transformationsgeld: jährlicher Betrag / 12
                for p in persons:
                    annual = p.get("transformationsgeld", 0.0) or 0.0
                    monat  = annual / 12.0
                    sv_rate = calc_sv_rate(p, sv_cfg)
                    lg_monat += monat
                    sv_monat += monat * sv_rate

            result[kat][kst] = {
                "lg_monat":    lg_monat,
                "sv_monat":    sv_monat,
                "verbrauch_lg": verbrauch_lg,
                "verbrauch_sv": verbrauch_sv,
            }

    return result, all_kst


# ─────────────────────────────────────────────────────────────────
# 6. YTD berechnen (Vormonat + aktueller Monat)
# ─────────────────────────────────────────────────────────────────

def calc_ytd(
    provisions: dict,
    ytd_prev: dict[tuple, tuple],
    kategorie_labels: dict[str, str],
    all_kst: list[str],
) -> dict[tuple, tuple]:
    """Berechnet neue YTD-Werte = Vormonat YTD + aktueller Monat."""
    ytd = {}
    for kat in KATEGORIEN_ORDER:
        label = kategorie_labels[kat]
        for kst in all_kst:
            vals = provisions[kat].get(kst, {})
            lg_m = vals.get("lg_monat", 0.0)
            sv_m = vals.get("sv_monat", 0.0)
            prev_lg, prev_sv = ytd_prev.get((label, kst), (0.0, 0.0))

            # Für a (Urlaubstage): YTD = absolute Provision (nicht kumulativ)
            if kat == "a":
                ytd_lg = prev_lg + lg_m  # Delta-Buchung → YTD akkumuliert
            else:
                ytd_lg = prev_lg + lg_m
            ytd_sv = prev_sv + sv_m
            ytd[(label, kst)] = (ytd_lg, ytd_sv)
    return ytd


# ─────────────────────────────────────────────────────────────────
# 7. Buchung_FI Output schreiben
# ─────────────────────────────────────────────────────────────────

def write_buchung_fi(
    provisions: dict,
    ytd: dict[tuple, tuple],
    all_kst: list[str],
    kategorie_labels: dict[str, str],
    periode_date: date,
    output_path: str,
) -> None:
    """Schreibt den Report im Buchung_FI-Format."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Buchung_FI"

    # ── Styles ──────────────────────────────────────────────────
    hdr_font   = Font(bold=True, size=9)
    hdr_fill   = PatternFill("solid", fgColor="D9E1F2")
    data_font  = Font(size=9)
    gray_fill  = PatternFill("solid", fgColor="F2F2F2")
    num_fmt    = '#,##0.00'
    thin       = Side(style="thin", color="CCCCCC")
    border     = Border(left=thin, right=thin, bottom=thin, top=thin)

    # ── Zeile 1: Header ─────────────────────────────────────────
    ws.row_dimensions[1].height = 28
    for c, val in enumerate(OUTPUT_HEADER, 1):
        cell = ws.cell(1, c, val)
        if val:
            cell.font = hdr_font
            cell.fill = hdr_fill
            cell.alignment = Alignment(horizontal="center", vertical="center",
                                       wrap_text=True)
            cell.border = border

    # Spaltenbreiten
    col_widths = [12, 36, 13, 16, 12, 16, 12, 18, 12, 14, 13, 12, 36, 6, 14, 12]
    for c, w in enumerate(col_widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w

    # ── Datenzeilen ──────────────────────────────────────────────
    row_num = 2
    for kat in KATEGORIEN_ORDER:
        label = kategorie_labels[kat]
        first_in_group = True

        for kst in all_kst:
            vals = provisions[kat].get(kst, {
                "lg_monat": 0.0, "sv_monat": 0.0,
                "verbrauch_lg": 0.0, "verbrauch_sv": 0.0,
            })
            ytd_lg, ytd_sv = ytd.get((label, kst), (0.0, 0.0))
            lg_m  = vals["lg_monat"]
            sv_m  = vals["sv_monat"]
            vbr_lg = vals["verbrauch_lg"] or None
            vbr_sv = vals["verbrauch_sv"] or 0.0
            incl_sv = (lg_m + sv_m) if (lg_m or sv_m) else 0.0

            fill = gray_fill if row_num % 2 == 0 else None

            def cell_set(col, val, num=False):
                c = ws.cell(row_num, col, val)
                c.font = data_font
                c.border = border
                if fill:
                    c.fill = fill
                if num and val is not None:
                    c.number_format = num_fmt
                    c.alignment = Alignment(horizontal="right")
                return c

            # Linke Seite (Cols 1–9)
            cell_set(1, periode_date)
            ws.cell(row_num, 1).number_format = "DD.MM.YYYY"
            cell_set(2, label)
            cell_set(3, kst)
            cell_set(4, round(lg_m, 6),  num=True)
            cell_set(5, round(sv_m, 6),  num=True)
            cell_set(6, round(ytd_lg, 6), num=True)
            cell_set(7, round(ytd_sv, 6), num=True)
            cell_set(8, round(vbr_lg, 4) if vbr_lg else None, num=True)
            cell_set(9, round(vbr_sv, 4), num=True)

            # Rechte Seite (Cols 10–16)
            summe_label = f"Summe von {kat}.7" if first_in_group else None
            cell_set(10, summe_label)
            cell_set(11, kst)
            incl_val = round(incl_sv, 6) if (lg_m or sv_m) else None
            cell_set(12, incl_val, num=True)
            cell_set(13, label)
            cell_set(14, None)
            cell_set(15, round(lg_m, 6) if lg_m else None, num=True)
            cell_set(16, round(sv_m, 6) if sv_m else 0.0, num=True)

            first_in_group = False
            row_num += 1

    # Freeze header row
    ws.freeze_panes = "A2"

    wb.save(output_path)
    print(f"Ausgabe gespeichert: {output_path}  ({row_num - 2} Zeilen)")


# ─────────────────────────────────────────────────────────────────
# 8. Input-Templates erstellen
# ─────────────────────────────────────────────────────────────────

def create_input_templates(stamm: list[dict], periode_str: str) -> None:
    """Erstellt leere Überstunden- und Resturlaub-Templates."""
    periode = periode_str.replace("-", "_")[:7]  # z.B. "2026_08"

    for template_type in ["Ueberstunden", "Resturlaub"]:
        fname = f"{template_type}_{periode}.xlsx"
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = template_type

        hdr_font = Font(bold=True)
        hdr_fill = PatternFill("solid", fgColor="FFC000")  # Orange

        if template_type == "Ueberstunden":
            headers = ["Pers Nr", "KST", "Name", "Überstunden (Stunden)", "Bemerkung"]
            hint    = "Monatlich zu füllende Überstunden je Mitarbeiter"
        else:
            headers = ["Pers Nr", "KST", "Name", "Resturlaub Tage (aktueller Stand)", "Bemerkung"]
            hint    = "Aktueller Resturlaub-Stand je Mitarbeiter (Ende des Monats)"

        # Hinweis in Zeile 1
        ws.cell(1, 1, hint).font = Font(italic=True, color="666666")
        ws.merge_cells(f"A1:{get_column_letter(len(headers))}1")

        # Header Zeile 2
        for c, h in enumerate(headers, 1):
            cell = ws.cell(2, c, h)
            cell.font = hdr_font
            cell.fill = hdr_fill

        # Stammdaten als Vorlage vorausfüllen
        for i, p in enumerate(sorted(stamm, key=lambda x: x.get("kst", "")), 3):
            ws.cell(i, 1, p.get("pers_nr", ""))
            ws.cell(i, 2, p.get("kst", ""))
            ws.cell(i, 3, p.get("art", ""))  # oder Name wenn vorhanden

        col_widths = [12, 14, 20, 28, 30]
        for c, w in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(c)].width = w

        wb.save(fname)
        print(f"Template erstellt: {fname}")


# ─────────────────────────────────────────────────────────────────
# 9. Hauptprogramm
# ─────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Kalk-Personal-Rückstellung BuKrs 0435 → Buchung_FI.xlsx"
    )
    parser.add_argument("--stamm",         required=True,
                        help="Personal-Stamm-Daten Excel (z.B. Personal-Stamm-Daten.xlsx)")
    parser.add_argument("--ueberstunden",  default=None,
                        help="Überstunden Import Excel (monatlich)")
    parser.add_argument("--resturlaub",    default=None,
                        help="Resturlaub Import Excel (monatlich)")
    parser.add_argument("--periode",       default=None,
                        help="Berichtsdatum ISO z.B. 2026-08-31 (Standard: letzter Tag des aktuellen Monats)")
    parser.add_argument("--vormonat",      default=None,
                        help="Buchung_FI des Vormonats für YTD-Übernahme")
    parser.add_argument("--ausgabe",       default=None,
                        help="Output-Dateiname (Standard: Buchung_FI_YYYY_MM.xlsx)")
    parser.add_argument("--create-templates", action="store_true",
                        help="Leere Input-Templates für Überstunden und Resturlaub erzeugen")
    parser.add_argument("--erfolgsbeteiligung-jahr", default=None,
                        help="Jahreszahl für Erfolgsbeteiligung-Label (z.B. 2025)")
    parser.add_argument("--tantieme-jahr", default=None,
                        help="Jahreszahl für Tantieme-Label (z.B. 2025)")

    # ── SV-Konfiguration ──────────────────────────────────────────
    sv_grp = parser.add_argument_group(
        "SV-Konfiguration",
        "Sozialversicherungsparameter. --sv-config (JSON) hat Vorrang, "
        "CLI-Einzelparameter überschreiben JSON. Defaults: 2026-Werte."
    )
    sv_grp.add_argument("--sv-config", default=None, metavar="CONFIG.JSON",
                        help="JSON-Konfigurationsdatei (Export aus personal-kalkulation.html ⚙ Konfiguration)")
    sv_grp.add_argument("--kv-ag",     type=float, default=None, metavar="PCT",
                        help="KV Basissatz AG in %% (Default: 7.30)")
    sv_grp.add_argument("--kv-zusatz", type=float, default=None, metavar="PCT",
                        help="Zusatzbeitrag KV AG-Anteil in %% (Default: 1.25)")
    sv_grp.add_argument("--rv-ag",     type=float, default=None, metavar="PCT",
                        help="RV AG-Anteil in %% (Default: 9.30)")
    sv_grp.add_argument("--av-ag",     type=float, default=None, metavar="PCT",
                        help="AV AG-Anteil in %% (Default: 1.30)")
    sv_grp.add_argument("--pv-ag",     type=float, default=None, metavar="PCT",
                        help="PV AG-Anteil in %% (Default: 1.80)")
    sv_grp.add_argument("--bbg-kv",    type=float, default=None, metavar="EUR",
                        help="BBG KV/PV jährlich in € (Default: 69750)")
    sv_grp.add_argument("--bbg-pv",    type=float, default=None, metavar="EUR",
                        help="BBG PV jährlich in € (Default: wie --bbg-kv)")
    sv_grp.add_argument("--bbg-rv",    type=float, default=None, metavar="EUR",
                        help="BBG RV/AV jährlich in € (Default: 101400)")
    sv_grp.add_argument("--bbg-av",    type=float, default=None, metavar="EUR",
                        help="BBG AV jährlich in € (Default: wie --bbg-rv)")

    args = parser.parse_args()

    # BBG-Symmetrie: PV = KV und AV = RV wenn nicht explizit angegeben
    if args.bbg_pv is None and args.bbg_kv is not None:
        args.bbg_pv = args.bbg_kv
    if args.bbg_av is None and args.bbg_rv is not None:
        args.bbg_av = args.bbg_rv

    # ── Periode ────────────────────────────────────────────────
    if args.periode:
        try:
            periode_date = datetime.strptime(args.periode, "%Y-%m-%d").date()
        except ValueError:
            sys.exit(f"Fehler: --periode muss im Format YYYY-MM-DD sein, z.B. 2026-08-31")
    else:
        from calendar import monthrange
        today = date.today()
        last_day = monthrange(today.year, today.month)[1]
        periode_date = date(today.year, today.month, last_day)

    periode_str = periode_date.strftime("%Y_%m")
    eb_jahr  = args.erfolgsbeteiligung_jahr or str(periode_date.year - 1)
    tan_jahr = args.tantieme_jahr           or str(periode_date.year - 1)

    # Kategorie-Labels (mit Jahr aus Argument oder Vorjahr)
    kategorie_labels = {
        "a": "a. offene Urlaubstage",
        "b": "b. Gleitzeit-RST [390005]",
        "c": f"c. Erfolgsbeteiligung {eb_jahr} [390004]",
        "d": f"d. Tantieme Management {tan_jahr} [390004]",
        "e": "e. Urlaubgeld-RST [390011]",
        "f": "f. Weihnachtsgeld [390012]",
        "g": "g. T-ZUG [399012]",
        "h": f"h. Transformationsgeld per 31.03.{eb_jahr}",
    }

    # ── Ausgabe-Dateiname ──────────────────────────────────────
    output_path = args.ausgabe or f"Buchung_FI_{periode_str}.xlsx"

    print(f"\n{'='*60}")
    print(f"  Kalk-Personal-Rückstellung  |  Periode: {periode_date}  |  BuKrs: {BUKRS}")
    print(f"{'='*60}\n")

    # ── SV-Konfiguration laden ────────────────────────────────
    sv_cfg = load_sv_config(args.sv_config, args)

    # ── Stammdaten ────────────────────────────────────────────
    stamm = load_stammdaten(args.stamm)

    # ── Templates erstellen (auch bei leeren Stammdaten möglich) ──
    if args.create_templates:
        create_input_templates(stamm, args.periode or periode_date.isoformat())
        print("\nTemplates erstellt. Bitte ausfüllen und erneut ausführen.")
        return

    if not stamm:
        sys.exit("Fehler: Keine Stammdaten geladen. Personal-Stamm-Daten.xlsx mit Daten füllen.")

    # ── Überstunden ──────────────────────────────────────────
    ueberstunden = {}
    if args.ueberstunden:
        if os.path.exists(args.ueberstunden):
            ueberstunden = load_ueberstunden(args.ueberstunden)
        else:
            print(f"WARNUNG: Überstunden-Datei nicht gefunden: {args.ueberstunden}")
    else:
        print("INFO: Keine Überstunden-Datei angegeben → Gleitzeit-RST = 0")

    # ── Resturlaub ───────────────────────────────────────────
    resturlaub = {}
    if args.resturlaub:
        if os.path.exists(args.resturlaub):
            resturlaub = load_resturlaub(args.resturlaub)
        else:
            print(f"WARNUNG: Resturlaub-Datei nicht gefunden: {args.resturlaub}")
    else:
        print("INFO: Keine Resturlaub-Datei angegeben → offene Urlaubstage = 0")

    # ── Vormonat YTD ─────────────────────────────────────────
    ytd_prev = {}
    if args.vormonat:
        if os.path.exists(args.vormonat):
            ytd_prev = load_ytd_vormonat(args.vormonat)
        else:
            print(f"WARNUNG: Vormonat-Datei nicht gefunden: {args.vormonat}")

    # ── Berechnung ───────────────────────────────────────────
    print("\nBerechne Rückstellungen...")
    provisions, all_kst = calc_provisions(
        stamm, ueberstunden, resturlaub, ytd_prev, kategorie_labels, sv_cfg
    )

    # ── YTD berechnen ────────────────────────────────────────
    ytd = calc_ytd(provisions, ytd_prev, kategorie_labels, all_kst)

    # ── Ausgabe ──────────────────────────────────────────────
    print(f"\nSchreibe Output: {output_path}")
    write_buchung_fi(provisions, ytd, all_kst, kategorie_labels, periode_date, output_path)

    print(f"\n✓ Fertig. Öffnen: {output_path}")


if __name__ == "__main__":
    main()
