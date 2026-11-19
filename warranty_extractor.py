"""warranty_extractor.py

G-59 (2026-10-20): Nutzer-Wunsch - neues Cockpit-Modul "Gewaehrleistung"
(Warranty). Datenquelle: von Hyundai/KIA an den Zulieferer (Catensys,
vormals Schaeffler) zurueckgemeldete Gewaehrleistungsfaelle ("R/O" =
Repair Order) fuer Motor-Kettensystem-Teile (Steuerkette/Timing Chain,
Kettenspanner/Tensioner, Kettenrad/Sprocket, Fuehrungsschiene/Guide,
Spannhebel/Lever) - Excel-Anhang "DB-Warranty.xlsx", Blatt "DB".

Drei vom Nutzer gewuenschte Auswertungen auf Basis dieser Rohdaten:
  a) R+D-Feedback: welche Bauteile/Fehlerbilder haeufen sich, um Ursache
     und Loesung zu finden (get_rd_feedback()).
  b) Verhandlungsargument fuer Sales: Evidenz, ob ein Fehler tatsaechlich
     durch unser Produkt (Motor-Systemkette/Zubehoer) verursacht wurde,
     u.a. anhand der Hersteller-Aera (Schaeffler- vs. CATENSYS-Fertigung)
     und DTC-Korrelation (get_sales_argument()).
  c) IFRS-Gewaehrleistungsrueckstellung (get_ifrs_provision()).
     G-62 (2026-10-20): Nutzer-Wunsch - primaere Methode ist seit diesem
     Datum ein Weibull-Kurven-Fit auf die gepoolte Melde-Verlaufskurve der
     Schadendaten (siehe _fit_weibull()/_calc_weibull()); die zuvor als
     primaer verwendete Chain-Ladder-/Schadenentwicklungs-Rechnung bleibt
     als unabhaengige Vergleichsrechnung ("chain_ladder_comparison")
     erhalten. Der Nutzer hat angekuendigt, in Kuerze Stueckzahl-/
     Exposure-Daten der verkauften Fahrzeuge nachzuliefern - sobald diese
     vorliegen, ist die Weibull-Rechnung auf eine echte, zensierte
     Survival-Analyse (Kaplan-Meier/MLE statt reinem Kurven-Fit auf
     Schadendaten) umzustellen (siehe TODO bei _fit_weibull()).

WICHTIGER DATENBEFUND (2026-10-20): Die Quellspalte "Vehicle Production
Date Classification" (Spalte V) enthaelt KEINE Datums-Klassifikation,
sondern die Werte "Schaeffler" bzw. "CATENSYS" - vermutlich die
Fertigungs-/Rechtstraeger-Aera des Teils (Schaeffler hat das
Kettensystem-Geschaeft offenbar an Catensys uebertragen). Dies ist
zentral fuer Teil (b) und (c): ob eine Rueckstellung/Haftung ueberhaupt
unser Unternehmen (CATENSYS-Aera) betrifft oder eine Altlast aus der
Schaeffler-Aera ist, haengt von der vertraglichen Haftungsuebernahme bei
der Geschaeftsuebertragung ab - das kann dieses Modul NICHT automatisch
entscheiden, es weist die beiden Aeren daher ueberall getrennt aus.

Administrative Platzhalter-Zeilen ("Deliverly cost", R/O No
WUNSONGBI-P/SUJUNPYO-P, F part numner "WUNSONGB") sind keine echten
Gewaehrleistungsfaelle (keine VIN, kein Bauteil) - sie werden beim Import
erkannt (is_admin_row=1) und aus allen drei Auswertungen ausgeschlossen,
bleiben aber zur Nachvollziehbarkeit in der Rohdaten-Tabelle erhalten.

Eindeutigkeits-Schluessel (empirisch ermittelt, 2026-10-20): weder
(notification, SEQ) noch R/O No allein noch (VIN, R/O No) sind
eindeutig; "notification" ist eine periodische Sammelmeldung (z.B. ein
Monats-Report je Region/Sparte), SEQ eine KEIN einfacher Zeilenzaehler
innerhalb dieser Meldung. (notification, R/O No, SEQ) ist dagegen
ueber alle 9081 Zeilen mit R/O No eindeutig (0 Duplikate) und wird daher
als UNIQUE-Schluessel fuer warranty_claims verwendet.
"""
import math
import os
import re
import sqlite3
from datetime import datetime, date, timedelta


SCHEMA = """
CREATE TABLE IF NOT EXISTS warranty_imports (
    id              INTEGER PRIMARY KEY AUTOINCREMENT,
    file_name       TEXT NOT NULL,
    file_size       INTEGER,
    imported_at     TEXT NOT NULL,
    status          TEXT NOT NULL,
    detail          TEXT,
    rows_total      INTEGER DEFAULT 0,
    rows_imported   INTEGER DEFAULT 0,
    rows_skipped    INTEGER DEFAULT 0,
    rows_admin      INTEGER DEFAULT 0,
    uploaded_by     TEXT DEFAULT ''
);

-- Eine Zeile je Gewaehrleistungs-Schadenfall/Bauteil-Position. Schluessel
-- siehe Modul-Docstring oben.
CREATE TABLE IF NOT EXISTS warranty_claims (
    id                              INTEGER PRIMARY KEY AUTOINCREMENT,
    import_id                       INTEGER,
    source_file                     TEXT,
    imported_at                     TEXT NOT NULL,

    -- G-63 (2026-10-20): Nutzer-Wunsch - die Berechnung gilt nicht nur fuer
    -- einen Kunden/eine Gesellschaft in Korea, sondern grundsaetzlich fuer
    -- alle Kunden/Laender/Buchungskreise. "buchungskreis" identifiziert die
    -- rechtliche Einheit (SAP-Buchungskreis), die die Rueckstellung bucht -
    -- siehe warranty_buchungskreis fuer deren Stammdaten (Land, funktionale
    -- Waehrung, FX-Kurs). "corporation" bleibt die Kunden-/OEM-Dimension
    -- (z.B. Hyundai/KIA) - unveraendert aus G-59.
    buchungskreis                    TEXT,
    land                             TEXT,

    corporation                     TEXT,
    occurrence_classification       TEXT,
    notification                    TEXT NOT NULL,
    hk                               TEXT,
    supplier                         TEXT,
    seq                              INTEGER NOT NULL,
    ro_year_month                    TEXT,
    ro_no                            TEXT NOT NULL,
    vin                              TEXT,
    engine_type                      TEXT,
    ctype                            TEXT,
    vehicle_name                     TEXT,
    cause_part                       TEXT,
    sum_cause_part                   TEXT,
    f_part_number                    TEXT,
    cause_part_name                  TEXT,
    part_category                    TEXT,
    campaign_issue                   TEXT,
    campaign_name                    TEXT,
    main_work_code                   TEXT,
    cause                            TEXT,
    phenomenon                       TEXT,
    manufacturer_era                 TEXT,
    production_date                  TEXT,
    repair_date                      TEXT,
    date_of_sale                     TEXT,
    months_of_use                    REAL,
    mileage                          REAL,
    pwa                              TEXT,
    payment_rate                     REAL,
    share_rate                       REAL,
    application_rate                 REAL,
    parts_cost                       REAL,
    labor_costs                      REAL,
    outsourcing_costs                REAL,
    total_cost                       REAL,
    dtc_code1                        TEXT,
    dtc_code2                        TEXT,
    dtc_code3                        TEXT,

    is_admin_row                     INTEGER DEFAULT 0,

    UNIQUE(notification, ro_no, seq)
);

CREATE TABLE IF NOT EXISTS warranty_settings (
    key          TEXT PRIMARY KEY,
    value        TEXT,
    updated_at   TEXT,
    updated_by   TEXT
);

-- G-63 (2026-10-20): Stammdaten je Buchungskreis (rechtliche Einheit, die
-- die Gewaehrleistungsrueckstellung bucht) - Land, funktionale Waehrung
-- und FX-Kurs sind JE Buchungskreis zu pflegen (ersetzt den vormals
-- einzigen, globalen FX-Kurs aus warranty_settings - eine IFRS-
-- Rueckstellung wird je rechtlicher Einheit im jeweiligen Einzelabschluss
-- in deren funktionaler Waehrung gebucht, nicht konzernweit einheitlich).
CREATE TABLE IF NOT EXISTS warranty_buchungskreis (
    buchungskreis    TEXT PRIMARY KEY,
    land             TEXT,
    kunde_label      TEXT,
    native_currency  TEXT,
    fx_rate_to_eur   TEXT,
    fx_rate_note     TEXT,
    fx_rate_asof     TEXT,
    updated_at       TEXT,
    updated_by       TEXT,

    -- G-65 (2026-10-20): Kunden-/Buchungskreis-individuelle Gewaehr-
    -- leistungsvereinbarung - z.B. Hyundai: 7 Jahre ODER 150.000 km, je
    -- nachdem was frueher eintritt. warranty_months/warranty_km sind
    -- LEER = kein Override (globaler Default aus warranty_settings bzw.
    -- kein Kilometerlimit gilt). Siehe _entity_warranty_terms() und
    -- get_ifrs_provision() fuer die Anwendung in der Rueckstellungs-
    -- rechnung, Reiter "Kunden-Konfiguration" fuer die Pflege.
    warranty_months      TEXT,
    warranty_km          TEXT,
    warranty_terms_note  TEXT,

    -- G-66 (2026-10-21): Manuell gewaehlte Berechnungsmethode der IFRS-
    -- Rueckstellung FUER DIESEN BUCHUNGSKREIS - '' / 'auto' (Standard) =
    -- automatische Wahl wie bisher (Survival-Analyse, sobald Stueckzahl-/
    -- Exposure-Daten vorliegen, sonst Weibull-Naeherung); 'weibull' =
    -- immer Weibull-Naeherung; 'survival' = immer Survival-Analyse (faellt
    -- automatisch auf Weibull zurueck, solange fuer diesen Buchungskreis
    -- keine Exposure-Daten vorliegen - siehe _ifrs_calc_for_scope()).
    reserve_method       TEXT,

    -- G-70 (2026-10-21): "Technischer Faktor" - Pauschalabzug (in %), den
    -- der Kunde (z.B. Hyundai) bei laufenden Zahlungen wegen Gewaehr-
    -- leistung/Reklamationen einbehaelt. LEER = kein Wert hinterlegt
    -- (Reiter "Kunde-Argument" nutzt dann einen Hinweis statt einer Zahl).
    technical_deduction_pct   TEXT,
    technical_deduction_note  TEXT
);

-- G-64 (2026-10-20): Verkaufte Stueckzahl (Exposure-Daten), aus dem
-- SAP-SD-Rechnungsexport ("Sales"-Blatt: Company Code/Sold-To Party/
-- Material/Billing Date/Billed Quantity/...). Eine Zeile je Rechnungs-
-- Position. Dies ist die Grundlage fuer eine ECHTE (zensierte)
-- Survival-/Life-Table-Analyse der Gewaehrleistungsrueckstellung
-- (Hazard(t) = neue Schadenfaelle im Reifegradmonat t / zu diesem
-- Zeitpunkt "at risk" befindliche verkaufte Einheiten je Kohorte) -
-- siehe _fit_survival_curve()/_calc_survival() in get_ifrs_provision().
-- Buchungskreis ist generisch (G-63) - nicht auf einen Kunden/ein Land
-- beschraenkt.
CREATE TABLE IF NOT EXISTS warranty_sales_units (
    id                      INTEGER PRIMARY KEY AUTOINCREMENT,
    source_file             TEXT,
    imported_at             TEXT NOT NULL,
    buchungskreis           TEXT,
    sales_organization      TEXT,
    plant                   TEXT,
    sold_to_party            TEXT,
    customer_name           TEXT,
    material                TEXT,
    material_description    TEXT,
    billing_date             TEXT,
    billed_quantity          REAL,
    currency                 TEXT,
    billing_document          TEXT,
    sales_document            TEXT,

    -- G-68 (2026-10-21): Preis/Wert je Rechnungsposition, falls die SD-
    -- Rechnungsexport-Datei eine entsprechende Spalte enthaelt (siehe
    -- _SALES_UNITS_COLUMN_MAP) - Grundlage fuer den Umsatz-/Zahlungs-
    -- Vergleich auf der Seite "Kunde-Argument".
    net_value                 REAL,
    unit_price                REAL,

    uploaded_by               TEXT DEFAULT ''
);
"""

# Platzhalter-Buchungskreis fuer die bislang einzige vorliegende Datenquelle
# (Hyundai/KIA-Rueckmeldung, Korea) - bewusst klar als unbestaetigter
# Platzhalter benannt (siehe FX-Kurs-Pattern aus G-59), bis der tatsaechliche
# SAP-Buchungskreis vom Fachbereich bestaetigt wird. Neue Importe anderer
# Kunden/Laender/Buchungskreise erhalten ihren eigenen, echten Code (siehe
# import_warranty_claims_from_excel(..., buchungskreis=...)).
DEFAULT_BUCHUNGSKREIS = "BK-KR-PLATZHALTER"

# Eigene SQLite-Datenbank fuer dieses Modul (analog zu us_tariff_extractor.py).
DEFAULT_DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "warranty.db")

# G-59: Default-Einstellungen. fx_rate = Kurs "1 Einheit Landeswaehrung ->
# EUR" (z.B. 1 KRW = 0,00067 EUR). Die Landeswaehrung ist aus dem
# Zahlenformat der Spalte "Total" (ganzzahlige Betraege im vierstelligen
# bis siebenstelligen Bereich, typisch fuer KRW) abgeleitet, NICHT vom
# Nutzer bestaetigt - deshalb hier als deutlich erkennbarer Platzhalter-
# Kurs hinterlegt und ueber die Einstellungen-Seite verpflichtend vom
# Nutzer zu pruefen/zu setzen, bevor die EUR-Zahlen fuer die IFRS-
# Rueckstellung verwendet werden.
DEFAULT_SETTINGS = {
    "native_currency": "KRW",
    "fx_rate_to_eur": "0.00067",
    "fx_rate_note": "Platzhalter-Kurs - bitte konzerneinheitlichen Stichtagskurs eintragen",
    "fx_rate_asof": "",
    "warranty_period_months": "60",
    "tail_method": "chain_ladder",
}


def _migrate_schema(conn):
    """G-63: fuer DBs, die vor Einfuehrung von Buchungskreis/Land angelegt
    wurden (CREATE TABLE IF NOT EXISTS legt die neuen Spalten auf einer
    bestehenden Tabelle nicht nachtraeglich an) - idempotente ALTER-TABLE-
    Nachruestung, Fehler bei bereits vorhandener Spalte wird ignoriert."""
    for ddl in (
        "ALTER TABLE warranty_claims ADD COLUMN buchungskreis TEXT",
        "ALTER TABLE warranty_claims ADD COLUMN land TEXT",
        # G-64: 'kind' unterscheidet Schadendaten- von Stueckzahl-Importen
        # in der gemeinsamen warranty_imports-Historie.
        "ALTER TABLE warranty_imports ADD COLUMN kind TEXT DEFAULT 'claims'",
        # G-65: Kunden-/Buchungskreis-individuelle Gewaehrleistungsdauer/
        # -Kilometerlimit (fuer DBs, die vor Einfuehrung dieser Spalten
        # angelegt wurden).
        "ALTER TABLE warranty_buchungskreis ADD COLUMN warranty_months TEXT",
        "ALTER TABLE warranty_buchungskreis ADD COLUMN warranty_km TEXT",
        "ALTER TABLE warranty_buchungskreis ADD COLUMN warranty_terms_note TEXT",
        # G-66: manuell wählbare Berechnungsmethode je Buchungskreis (fuer
        # DBs, die vor Einfuehrung dieser Spalte angelegt wurden).
        "ALTER TABLE warranty_buchungskreis ADD COLUMN reserve_method TEXT",
        # G-68 (2026-10-21): Nutzer-Wunsch - aus dem Stueckzahl-/SD-
        # Rechnungsexport zusaetzlich den Preis je Rechnungsposition
        # auslesen (fuer DBs, die vor Einfuehrung dieser Spalten angelegt
        # wurden), siehe import_sales_units_from_excel()/
        # _SALES_UNITS_COLUMN_MAP. net_value = Zeilenwert (Stueckzahl x
        # Preis, bzw. direkt aus einer Wert-Spalte der Datei), unit_price =
        # Preis je Stueck - wird importseitig wechselseitig ergaenzt, falls
        # die Datei nur eines von beidem liefert.
        "ALTER TABLE warranty_sales_units ADD COLUMN net_value REAL",
        "ALTER TABLE warranty_sales_units ADD COLUMN unit_price REAL",
        # G-70 (2026-10-21): Nutzer-Wunsch - Kunde (Hyundai) zieht bei
        # laufenden Zahlungen einen "technischen Faktor" (Pauschalabzug)
        # wegen Gewaehrleistung/Reklamationen ab. Je Buchungskreis
        # editierbar (Reiter "Kunde-Argument") - Grundlage fuer den
        # Soll-/Ist-Vergleich in get_kunde_argument().
        "ALTER TABLE warranty_buchungskreis ADD COLUMN technical_deduction_pct TEXT",
        "ALTER TABLE warranty_buchungskreis ADD COLUMN technical_deduction_note TEXT",
    ):
        try:
            conn.execute(ddl)
        except sqlite3.OperationalError as exc:
            if "duplicate column" not in str(exc).lower():
                raise


def get_connection(db_path=None):
    conn = sqlite3.connect(db_path or DEFAULT_DB_PATH)
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.executescript(SCHEMA)
    _migrate_schema(conn)
    cur = conn.cursor()
    for k, v in DEFAULT_SETTINGS.items():
        cur.execute("INSERT OR IGNORE INTO warranty_settings (key, value, updated_at, updated_by) "
                    "VALUES (?, ?, ?, ?)", (k, v, datetime.utcnow().isoformat(), "system-default"))
    # G-63: Platzhalter-Buchungskreis fuer die bisherige Hyundai/KIA-Korea-
    # Datenquelle anlegen (falls noch nicht vorhanden) und bestehende,
    # vor dieser Aenderung importierte Zeilen diesem zuordnen - sonst
    # waeren diese Zeilen in allen Buchungskreis-Auswertungen unsichtbar.
    cur.execute(
        "INSERT OR IGNORE INTO warranty_buchungskreis "
        "(buchungskreis, land, kunde_label, native_currency, fx_rate_to_eur, fx_rate_note, fx_rate_asof, updated_at, updated_by) "
        "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
        (DEFAULT_BUCHUNGSKREIS, "KR", "Hyundai/KIA (Korea)",
         DEFAULT_SETTINGS["native_currency"], DEFAULT_SETTINGS["fx_rate_to_eur"],
         DEFAULT_SETTINGS["fx_rate_note"] + " - Buchungskreis-Code ist ebenfalls ein Platzhalter, "
         "bitte echten SAP-Buchungskreis bestaetigen.",
         "", datetime.utcnow().isoformat(), "system-default"),
    )
    cur.execute(
        "UPDATE warranty_claims SET buchungskreis = ? WHERE buchungskreis IS NULL OR buchungskreis = ''",
        (DEFAULT_BUCHUNGSKREIS,),
    )
    cur.execute(
        "UPDATE warranty_claims SET land = ? WHERE land IS NULL OR land = ''",
        ("KR",),
    )
    conn.commit()
    return conn


# ---------------------------------------------------------------------------
# G-63: Buchungskreis-Stammdaten (Land, Kunde-Label, funktionale Waehrung,
# FX-Kurs) - ersetzt den vormals einzigen globalen FX-Kurs. Jede rechtliche
# Einheit (Buchungskreis) bucht ihre eigene Rueckstellung in ihrer eigenen
# funktionalen Waehrung; die Konsolidierung nach EUR erfolgt erst auf
# Konzernebene (siehe get_ifrs_provision()).
# ---------------------------------------------------------------------------

def get_buchungskreise(conn):
    cur = conn.execute(
        "SELECT buchungskreis, land, kunde_label, native_currency, fx_rate_to_eur, "
        "fx_rate_note, fx_rate_asof, updated_at, updated_by, "
        "warranty_months, warranty_km, warranty_terms_note, reserve_method, "
        "technical_deduction_pct, technical_deduction_note FROM warranty_buchungskreis "
        "ORDER BY buchungskreis"
    )
    cols = ["buchungskreis", "land", "kunde_label", "native_currency", "fx_rate_to_eur",
            "fx_rate_note", "fx_rate_asof", "updated_at", "updated_by",
            "warranty_months", "warranty_km", "warranty_terms_note", "reserve_method",
            "technical_deduction_pct", "technical_deduction_note"]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


def upsert_buchungskreis_technical_deduction(conn, code, technical_deduction_pct=None,
                                              technical_deduction_note=None, updated_by=""):
    """G-70 (2026-10-21, Nutzer-Wunsch): Setzt/aendert NUR den "technischen
    Faktor" (Pauschalabzug in % bei laufenden Zahlungen wegen Gewaehr-
    leistung/Reklamation) EINES bereits existierenden Buchungskreises -
    eigene, enge Funktion aus demselben Grund wie
    upsert_buchungskreis_warranty_terms() (Reiter 'Kunde-Argument' soll
    NICHT versehentlich andere Stammdaten dieses Buchungskreises
    ueberschreiben). Leerer Wert = kein Faktor hinterlegt."""
    code = (code or "").strip()
    if not code:
        raise ValueError("Buchungskreis-Code darf nicht leer sein.")
    pct_raw = (technical_deduction_pct or "").strip()
    if pct_raw:
        try:
            pct_val = float(pct_raw.replace(",", "."))
        except ValueError:
            raise ValueError(f"Technischer Faktor '{technical_deduction_pct}' ist keine gueltige Zahl.")
        if not (0 <= pct_val <= 100):
            raise ValueError("Technischer Faktor muss zwischen 0 und 100 (%) liegen.")
    cur = conn.execute("SELECT 1 FROM warranty_buchungskreis WHERE buchungskreis = ?", (code,))
    if cur.fetchone() is None:
        raise ValueError(f"Buchungskreis '{code}' existiert nicht (zuerst in den Einstellungen anlegen).")
    now = datetime.utcnow().isoformat()
    conn.execute(
        "UPDATE warranty_buchungskreis SET technical_deduction_pct=?, technical_deduction_note=?, "
        "updated_at=?, updated_by=? WHERE buchungskreis=?",
        (pct_raw or None, technical_deduction_note or "", now, updated_by, code),
    )
    conn.commit()
    return get_buchungskreise(conn)


# G-66/G-67 (2026-10-21): erlaubte Werte fuer die manuell gewaehlte
# Berechnungsmethode je Buchungskreis - '' ist gleichbedeutend mit 'auto'.
# G-67 (2026-10-21, Nutzer-Wunsch): 'chain_ladder' erlaubt zusaetzlich, die
# Chain-Ladder-/Schadenentwicklungsrechnung selbst als primaere (massgeb-
# liche) Methode zu waehlen - zuvor war Chain-Ladder immer nur unabhaengige
# Vergleichsrechnung, nie waehlbare Hauptmethode (siehe
# _calc_chain_ladder_as_primary() in _ifrs_calc_for_scope()).
_VALID_RESERVE_METHODS = {"", "auto", "weibull", "survival", "chain_ladder"}


def upsert_buchungskreis_warranty_terms(conn, code, warranty_months=None, warranty_km=None,
                                         warranty_terms_note=None, reserve_method=None, updated_by=""):
    """G-65 (2026-10-20): Setzt/aendert NUR die Gewaehrleistungs-
    Vereinbarung (Dauer in Monaten/Kilometerlimit/Freitext-Notiz) EINES
    bereits existierenden Buchungskreises - bewusst eine eigene, enge
    Funktion statt die bestehenden Felder ueber upsert_buchungskreis()
    mitzuschreiben, damit ein Speichern im Reiter 'Kunden-Konfiguration'
    NICHT versehentlich Land/Kunde-Label/Waehrung/FX-Kurs dieses
    Buchungskreises ueberschreibt (gleiche Lehre wie beim Import-Zeit-
    Buchungskreis-Anlegen, siehe import_warranty_claims_from_excel()).
    Leere Werte ('' oder None) bedeuten 'kein Override' (globaler Default
    bzw. kein Kilometerlimit) - siehe _entity_warranty_terms().

    G-66 (2026-10-21, Nutzer-Wunsch): reserve_method erlaubt zusaetzlich,
    die Berechnungsmethode der IFRS-Rueckstellung fuer DIESEN Buchungskreis
    manuell festzulegen statt sie automatisch waehlen zu lassen - ''/None/
    'auto' (Standard) = automatische Wahl wie bisher, 'weibull' = immer
    Weibull-Naeherung, 'survival' = immer Survival-Analyse (faellt
    automatisch auf Weibull zurueck, solange keine Exposure-Daten fuer
    diesen Buchungskreis vorliegen - siehe _ifrs_calc_for_scope()).
    G-67 (2026-10-21, Nutzer-Wunsch): 'chain_ladder' = immer die Chain-
    Ladder-/Schadenentwicklungsrechnung als primaere (massgebliche)
    Methode (zuvor nur als unabhaengige Vergleichsrechnung verfuegbar)."""
    code = (code or "").strip()
    if not code:
        raise ValueError("Buchungskreis-Code darf nicht leer sein.")
    reserve_method_norm = (reserve_method or "").strip().lower()
    if reserve_method_norm not in _VALID_RESERVE_METHODS:
        raise ValueError(
            f"Ungueltige Berechnungsmethode '{reserve_method}' - erlaubt: "
            "'' / 'auto' (automatisch), 'weibull', 'survival', 'chain_ladder'."
        )
    cur = conn.execute("SELECT 1 FROM warranty_buchungskreis WHERE buchungskreis = ?", (code,))
    if cur.fetchone() is None:
        raise ValueError(f"Buchungskreis '{code}' existiert nicht (zuerst in den Einstellungen anlegen).")
    now = datetime.utcnow().isoformat()
    conn.execute(
        "UPDATE warranty_buchungskreis SET warranty_months=?, warranty_km=?, warranty_terms_note=?, "
        "reserve_method=?, updated_at=?, updated_by=? WHERE buchungskreis=?",
        ((warranty_months or "").strip() or None, (warranty_km or "").strip() or None,
         warranty_terms_note or "", reserve_method_norm or None, now, updated_by, code),
    )
    conn.commit()
    return get_buchungskreise(conn)


def _entity_warranty_terms(conn, buchungskreis, global_default_months):
    """Liefert die fuer EINEN Buchungskreis tatsaechlich geltende
    Gewaehrleistungsdauer (Monate) und ein optionales Kilometerlimit -
    G-65 (2026-10-20, Nutzer-Wunsch): je Kunde/Gesellschaft/Buchungskreis
    individuell vereinbar (z.B. Hyundai: 7 Jahre ODER 150.000 km, je
    nachdem was frueher eintritt). Fehlt ein Override, gilt die globale
    Standard-Gewaehrleistungsdauer (warranty_settings.warranty_period_
    months) bzw. kein Kilometerlimit. Rueckgabe: (warranty_months:int,
    warranty_km:float|None, terms_note:str)."""
    cur = conn.execute(
        "SELECT warranty_months, warranty_km, warranty_terms_note FROM warranty_buchungskreis "
        "WHERE buchungskreis = ?", (buchungskreis,)
    )
    row = cur.fetchone()
    months = global_default_months
    km = None
    note = ""
    if row:
        wm_raw, wkm_raw, note_raw = row
        try:
            if wm_raw not in (None, ""):
                months = int(float(wm_raw))
        except (TypeError, ValueError):
            pass
        try:
            if wkm_raw not in (None, ""):
                km = float(wkm_raw)
        except (TypeError, ValueError):
            km = None
        note = note_raw or ""
    return months, km, note


def _entity_method_preference(conn, buchungskreis):
    """G-66/G-67 (2026-10-21, Nutzer-Wunsch): Liefert die fuer EINEN
    Buchungskreis manuell gewaehlte Berechnungsmethode der IFRS-
    Rueckstellung - 'weibull' (immer Weibull-Naeherung), 'survival' (immer
    Survival-Analyse), 'chain_ladder' (immer Chain-Ladder als primaere
    Methode) oder 'auto' (Standard: automatische Wahl wie bisher -
    Survival-Analyse, sobald Stueckzahl-/Exposure-Daten fuer diesen
    Buchungskreis vorliegen, sonst Weibull-Naeherung). Siehe
    _ifrs_calc_for_scope() fuer die Anwendung, Reiter 'Kunden-
    Konfiguration' fuer die Pflege."""
    cur = conn.execute(
        "SELECT reserve_method FROM warranty_buchungskreis WHERE buchungskreis = ?", (buchungskreis,)
    )
    row = cur.fetchone()
    val = ((row[0] if row else "") or "").strip().lower()
    return val if val in ("weibull", "survival", "chain_ladder") else "auto"


def upsert_buchungskreis(conn, code, values, updated_by=""):
    """Legt einen Buchungskreis an oder aktualisiert dessen Stammdaten
    (land/kunde_label/native_currency/fx_rate_to_eur/fx_rate_note/
    fx_rate_asof). code = eindeutiger Buchungskreis-Schluessel."""
    code = (code or "").strip()
    if not code:
        raise ValueError("Buchungskreis-Code darf nicht leer sein.")
    now = datetime.utcnow().isoformat()
    cur = conn.execute("SELECT 1 FROM warranty_buchungskreis WHERE buchungskreis = ?", (code,))
    exists = cur.fetchone() is not None
    fields = {
        "land": values.get("land"),
        "kunde_label": values.get("kunde_label"),
        "native_currency": values.get("native_currency") or "EUR",
        "fx_rate_to_eur": values.get("fx_rate_to_eur") or "1.0",
        "fx_rate_note": values.get("fx_rate_note") or "",
        "fx_rate_asof": values.get("fx_rate_asof") or "",
    }
    if exists:
        conn.execute(
            "UPDATE warranty_buchungskreis SET land=?, kunde_label=?, native_currency=?, "
            "fx_rate_to_eur=?, fx_rate_note=?, fx_rate_asof=?, updated_at=?, updated_by=? "
            "WHERE buchungskreis=?",
            (fields["land"], fields["kunde_label"], fields["native_currency"],
             fields["fx_rate_to_eur"], fields["fx_rate_note"], fields["fx_rate_asof"],
             now, updated_by, code),
        )
    else:
        conn.execute(
            "INSERT INTO warranty_buchungskreis "
            "(buchungskreis, land, kunde_label, native_currency, fx_rate_to_eur, fx_rate_note, fx_rate_asof, updated_at, updated_by) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
            (code, fields["land"], fields["kunde_label"], fields["native_currency"],
             fields["fx_rate_to_eur"], fields["fx_rate_note"], fields["fx_rate_asof"], now, updated_by),
        )
    conn.commit()
    return get_buchungskreise(conn)


def _entity_fx(conn, buchungskreis):
    """FX-Kurs/Waehrung EINES Buchungskreises; faellt auf 1.0/EUR zurueck,
    falls (sollte nicht vorkommen) kein Stammdatensatz existiert."""
    cur = conn.execute(
        "SELECT native_currency, fx_rate_to_eur, fx_rate_note FROM warranty_buchungskreis WHERE buchungskreis = ?",
        (buchungskreis,),
    )
    row = cur.fetchone()
    if not row:
        return 1.0, "EUR", "Kein Stammdatensatz fuer diesen Buchungskreis - Platzhalter 1:1 EUR verwendet."
    currency, fx_raw, note = row
    try:
        fx = float(fx_raw or 0) or 1.0
    except ValueError:
        fx = 1.0
    return fx, currency or "EUR", note


# ---------------------------------------------------------------------------
# Hilfsfunktionen: Parsing
# ---------------------------------------------------------------------------

def _s(v):
    if v is None:
        return None
    v = str(v).strip()
    return v if v else None


def _f(v):
    if v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    v = str(v).strip()
    if not v or v == "-":
        return None
    v = v.replace(",", "")
    try:
        return float(v)
    except ValueError:
        return None


def _i(v):
    f = _f(v)
    return int(f) if f is not None else None


def _norm_date(v):
    """'YYYY/MM/DD' (oder datetime/date-Objekt, oder rohes Excel-Seriendatum
    als Zahl) -> ISO 'YYYY-MM-DD'.

    G-68-Fix (2026-10-21): manche SAP-SD-Exporte (z.B. 'DB-Sales-Stueckzahl-
    kia-Hyundai.xlsx') liefern 'Billing Date' NICHT als formatiertes Datum,
    sondern als rohe Excel-Seriennummer (Tage seit 1899-12-30), weil die
    Spalte beim Export nicht als Datum formatiert wurde - openpyxl gibt in
    diesem Fall einen int/float statt eines datetime-Objekts zurueck. Ohne
    diesen Zweig wurde _norm_date() still None, wodurch JEDE Zeile der
    Datei als 'ohne Billing Date' verworfen wurde (0 von 161917 Zeilen
    importiert), obwohl die Spalte korrekt erkannt wurde."""
    if v is None:
        return None
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        # Plausibler Bereich fuer SAP-Exportdaten (~ Jahr 2004 bis 2060).
        if 38000 <= v <= 58000:
            try:
                return (datetime(1899, 12, 30) + timedelta(days=v)).strftime("%Y-%m-%d")
            except (OverflowError, ValueError):
                return None
        return None
    v = str(v).strip()
    if not v:
        return None
    m = re.match(r"^(\d{4})[/.-](\d{1,2})[/.-](\d{1,2})$", v)
    if m:
        y, mo, d = m.groups()
        try:
            return f"{int(y):04d}-{int(mo):02d}-{int(d):02d}"
        except ValueError:
            return None
    return None


# ---------------------------------------------------------------------------
# Bauteil-Klassifikation (aus "cause part name", mit Tippfehler-Varianten
# in den Rohdaten - z.B. "TMING" statt "TIMING", "TENSIONVER" statt
# "TENSIONER" - toleriert durch Keyword-Suche statt exakten Abgleich)
# ---------------------------------------------------------------------------

def classify_part_category(cause_part_name):
    n = (cause_part_name or "").upper()
    if not n:
        return "Unbekannt"
    if "SPROCKET" in n:
        return "Kettenrad (Sprocket)"
    if "GUIDE" in n:
        return "Fuehrungsschiene (Guide)"
    if "LEVER" in n:
        return "Spannhebel (Lever)"
    if "TENSION" in n:  # faengt TENSIONER + Tippfehler TENSIONVER
        return "Kettenspanner (Tensioner)"
    if "CHAIN" in n or "CHIAN" in n:  # CHIAN = Tippfehler in Rohdaten
        return "Kette (Chain)"
    return "Sonstige"


def classify_chain_system(cause_part_name):
    """Grobe Zuordnung zu welchem Ketten-Teilsystem (fuer R+D-Drilldown)."""
    n = (cause_part_name or "").upper()
    if "OIL PUMP" in n:
        return "Oelpumpenkette"
    if "INJECTION PUMP" in n:
        return "Einspritzpumpenkette"
    if "CAM TO CAM" in n:
        return "Nockenwellen-Steuerkette"
    if n:
        return "Steuerkette (Timing)"
    return "Unbekannt"


# ---------------------------------------------------------------------------
# Import
# ---------------------------------------------------------------------------

# Normalisierter Spaltenname (lower, Leerzeichen/Sonderzeichen entfernt) ->
# internes Feld. Toleriert damit auch leicht abweichende Kopfzeilen in
# kuenftigen Exporten (analog zum CBP-Report-Import).
_COLUMN_MAP = {
    "corporation": "corporation",
    "kunde": "corporation",
    "customer": "corporation",
    "buchungskreis": "buchungskreis",
    "bukrs": "buchungskreis",
    "companycode": "buchungskreis",
    "land": "land",
    "country": "land",
    "occurrenceclassification": "occurrence_classification",
    "notification": "notification",
    "hk": "hk",
    "supplier": "supplier",
    "seq": "seq",
    "royearmonth": "ro_year_month",
    "rono": "ro_no",
    "vin": "vin",
    "enginetype": "engine_type",
    "ctype": "ctype",
    "vehoclename": "vehicle_name",
    "vehiclename": "vehicle_name",
    "causepart": "cause_part",
    "sumcausepart": "sum_cause_part",
    "fpartnumner": "f_part_number",
    "fpartnumber": "f_part_number",
    "causepartname": "cause_part_name",
    "campaignissue": "campaign_issue",
    "campaignname": "campaign_name",
    "mainworkcode": "main_work_code",
    "cause": "cause",
    "phenomenon": "phenomenon",
    "vehicleproductiondateclassification": "manufacturer_era",
    "productiondate": "production_date",
    "repairdate": "repair_date",
    "dateofsale": "date_of_sale",
    "monthsofuse": "months_of_use",
    "mileage": "mileage",
    "pwa": "pwa",
    "paymentrate": "payment_rate",
    "sharerate": "share_rate",
    "applicationrate": "application_rate",
    "partscost": "parts_cost",
    "laborcosts": "labor_costs",
    "outsourcingcosts": "outsourcing_costs",
    "total": "total_cost",
    "dtccode1": "dtc_code1",
    "dtccode2": "dtc_code2",
    "dtccode3": "dtc_code3",
}

_NUMERIC_FIELDS = {
    "seq": _i, "months_of_use": _f, "mileage": _f, "payment_rate": _f,
    "share_rate": _f, "application_rate": _f, "parts_cost": _f,
    "labor_costs": _f, "outsourcing_costs": _f, "total_cost": _f,
}
_DATE_FIELDS = {"production_date", "repair_date", "date_of_sale"}


def _norm_header(s):
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def import_warranty_claims_from_excel(conn, xlsx_bytes, file_name, sheet_name=None,
                                       max_header_scan_rows=5, uploaded_by="",
                                       buchungskreis=None, land=None):
    """Importiert Gewaehrleistungs-Rohdaten aus einer hochgeladenen Excel-
    Datei in warranty_claims. Spaltenerkennung anhand der (normalisierten)
    Kopfzeile - mindestens 'notification' und 'R/O No' muessen gefunden
    werden.

    G-63 (2026-10-20): Dieses Modul ist NICHT mehr auf einen Kunden/eine
    Gesellschaft (Hyundai/KIA, Korea) beschraenkt - jeder Import ordnet
    seine Zeilen einem Buchungskreis zu (buchungskreis-Parameter, oder -
    falls die Datei selbst eine Buchungskreis-/Land-Spalte enthaelt -
    deren Werte je Zeile). Fehlt beides, wird aus Kompatibilitaetsgruenden
    der bisherige Platzhalter-Buchungskreis (Hyundai/KIA-Korea-Datenquelle,
    siehe DEFAULT_BUCHUNGSKREIS) verwendet und im Ergebnis klar
    gekennzeichnet (used_default_buchungskreis), damit das UI/der Aufrufer
    dies dem Nutzer anzeigen kann.

    Zeilen ohne R/O No (Tabellen-Zwischensummen, leere Restzeilen am
    Blattende) werden verworfen (rows_skipped). Administrative
    Platzhalter-Zeilen (Engine type = 'Deliverly cost') werden importiert,
    aber als is_admin_row=1 markiert und von allen drei Auswertungen
    ausgeschlossen (rows_admin).

    Ein erneuter Import ersetzt Zeilen mit demselben Schluessel
    (notification/R-O-No/SEQ) statt sie zu duplizieren."""
    import io as _io
    import openpyxl as _openpyxl

    wb = _openpyxl.load_workbook(_io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else (wb["DB"] if "DB" in wb.sheetnames else wb[wb.sheetnames[0]])

    header_row_idx = None
    col_map = {}
    for row_idx, row in enumerate(
        ws.iter_rows(min_row=1, max_row=max_header_scan_rows, values_only=True), start=1
    ):
        candidate = {}
        for col_idx, val in enumerate(row or ()):
            if not val:
                continue
            field = _COLUMN_MAP.get(_norm_header(val))
            if field and field not in candidate:
                candidate[field] = col_idx
        if "notification" in candidate and "ro_no" in candidate:
            header_row_idx = row_idx
            col_map = candidate
            break

    if header_row_idx is None:
        raise ValueError(
            "Konnte die Spalten 'notification' und 'R/O No' in den ersten "
            f"{max_header_scan_rows} Zeile(n) des Tabellenblatts nicht finden. "
            "Bitte den unveraenderten Export (Blatt 'DB') hochladen."
        )

    rows_total = 0
    rows_imported = 0
    rows_skipped = 0
    rows_admin = 0
    imported_at = datetime.utcnow().isoformat()
    cur = conn.cursor()

    buchungskreis_has_col = "buchungskreis" in col_map
    land_has_col = "land" in col_map
    used_default_buchungskreis = not buchungskreis_has_col and not (buchungskreis or "").strip()
    fallback_bk = (buchungskreis or "").strip() or DEFAULT_BUCHUNGSKREIS
    fallback_land = (land or "").strip() or "KR"

    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        if row is None or all(v is None for v in row):
            continue
        rows_total += 1
        rec = {}
        for field, col_idx in col_map.items():
            v = row[col_idx] if col_idx < len(row) else None
            if field in _NUMERIC_FIELDS:
                rec[field] = _NUMERIC_FIELDS[field](v)
            elif field in _DATE_FIELDS:
                rec[field] = _norm_date(v)
            else:
                rec[field] = _s(v)

        if not rec.get("ro_no") or rec.get("seq") is None or not rec.get("notification"):
            rows_skipped += 1
            continue

        is_admin = 1 if (rec.get("engine_type") or "").strip().lower() == "deliverly cost" else 0
        if is_admin:
            rows_admin += 1
        rec["part_category"] = classify_part_category(rec.get("cause_part_name"))
        rec["is_admin_row"] = is_admin
        rec["source_file"] = file_name
        rec["imported_at"] = imported_at
        # G-63: Buchungskreis/Land je Zeile - aus der Datei (falls vorhanden),
        # sonst aus dem Aufruf-Parameter, sonst der bisherige Platzhalter.
        if not buchungskreis_has_col or not rec.get("buchungskreis"):
            rec["buchungskreis"] = fallback_bk
        if not land_has_col or not rec.get("land"):
            rec["land"] = fallback_land

        cols = list(rec.keys())
        placeholders = ", ".join(["?"] * len(cols))
        col_names = ", ".join(cols)
        cur.execute(
            f"INSERT OR REPLACE INTO warranty_claims ({col_names}) VALUES ({placeholders})",
            [rec[c] for c in cols],
        )
        rows_imported += 1

    # G-63: sicherstellen, dass fuer jeden in dieser Datei tatsaechlich
    # verwendeten Buchungskreis ein Stammdatensatz existiert (sonst waere
    # er in get_ifrs_provision() ohne FX-Kurs/Waehrung) - NUR fuer wirklich
    # NEUE Buchungskreise anlegen (INSERT OR IGNORE auf Stammdaten-Ebene),
    # damit ein bereits gepflegter Kurs/Waehrung bei einem erneuten Import
    # nicht auf den Platzhalter zurueckgesetzt wird.
    now = datetime.utcnow().isoformat()
    if buchungskreis_has_col:
        cur.execute(
            "SELECT DISTINCT buchungskreis, land FROM warranty_claims "
            "WHERE source_file = ? AND buchungskreis IS NOT NULL", (file_name,)
        )
        new_entities = cur.fetchall()
    else:
        new_entities = [(fallback_bk, fallback_land)]
    for bk_code, bk_land in new_entities:
        cur.execute(
            "INSERT OR IGNORE INTO warranty_buchungskreis "
            "(buchungskreis, land, kunde_label, native_currency, fx_rate_to_eur, fx_rate_note, fx_rate_asof, updated_at, updated_by) "
            "VALUES (?, ?, ?, 'EUR', '1.0', 'Automatisch beim Import angelegt - bitte Waehrung/FX-Kurs pruefen und setzen.', '', ?, ?)",
            (bk_code, bk_land, bk_code, now, uploaded_by),
        )

    conn.commit()
    result = {
        "sheet": ws.title,
        "buchungskreis": fallback_bk if not buchungskreis_has_col else None,
        "used_default_buchungskreis": used_default_buchungskreis,
        "header_row": header_row_idx,
        "rows_total": rows_total,
        "rows_imported": rows_imported,
        "rows_skipped": rows_skipped,
        "rows_admin": rows_admin,
    }
    conn.execute(
        "INSERT INTO warranty_imports "
        "(file_name, file_size, imported_at, status, detail, rows_total, rows_imported, rows_skipped, rows_admin, uploaded_by) "
        "VALUES (?, ?, ?, 'imported', ?, ?, ?, ?, ?, ?)",
        (file_name, len(xlsx_bytes), imported_at,
         f"{rows_imported} von {rows_total} Zeile(n) importiert "
         f"({rows_admin} administrativ, {rows_skipped} verworfen)",
         rows_total, rows_imported, rows_skipped, rows_admin, uploaded_by),
    )
    conn.commit()
    return result


def list_warranty_imports(conn, limit=50, kind=None):
    query = (
        "SELECT id, file_name, file_size, imported_at, status, detail, "
        "rows_total, rows_imported, rows_skipped, rows_admin, uploaded_by, "
        "COALESCE(kind, 'claims') AS kind FROM warranty_imports"
    )
    params = []
    if kind:
        query += " WHERE COALESCE(kind, 'claims') = ?"
        params.append(kind)
    query += " ORDER BY id DESC LIMIT ?"
    params.append(limit)
    cur = conn.execute(query, params)
    cols = [d[0] for d in cur.description]
    return [dict(zip(cols, row)) for row in cur.fetchall()]


# ---------------------------------------------------------------------------
# G-64: Verkaufte Stueckzahl (Exposure-Daten) - Import aus dem SAP-SD-
# Rechnungsexport ("Sales"-Blatt). Grundlage fuer eine echte, zensierte
# Survival-Analyse der Gewaehrleistungsrueckstellung statt der bisherigen
# Naeherung per Weibull-Kurven-Fit auf die Schadendaten allein (siehe
# _calc_survival() weiter unten und TODO bei _fit_weibull()).
# ---------------------------------------------------------------------------

# Normalisierter Spaltenname -> internes Feld, analog zu _COLUMN_MAP oben.
# Deckt die Kopfzeile des vorliegenden SAP-SD-Rechnungsexport-Templates ab
# ("DB_Sales_<Kunde>_template.xlsx") sowie plausible Varianten.
_SALES_UNITS_COLUMN_MAP = {
    "companycode": "buchungskreis",
    "buchungskreis": "buchungskreis",
    "bukrs": "buchungskreis",
    "salesorganization": "sales_organization",
    "vkorg": "sales_organization",
    "plant": "plant",
    "werk": "plant",
    "soldtoparty": "sold_to_party",
    "soldto": "sold_to_party",
    "kunde": "sold_to_party",
    "name": "customer_name",
    "customername": "customer_name",
    "billingdocument": "billing_document",
    "billingdate": "billing_date",
    "fakturadatum": "billing_date",
    "salesdocument": "sales_document",
    "material": "material",
    "description": "material_description",
    "billedquantity": "billed_quantity",
    "invoicedquantity": "billed_quantity_alt",
    "currency": "currency",

    # G-68 (2026-10-21): Preis/Wert-Spalten - deckt die ueblichen SAP-SD-
    # Spaltennamen (englisch/deutsch) ab. net_value = Gesamtwert der
    # Rechnungsposition (Stueckzahl x Preis), unit_price = Preis je
    # Stueck; welche der beiden Varianten eine konkrete Datei liefert, ist
    # vorab nicht bekannt - werden importseitig wechselseitig ergaenzt.
    "netvalue": "net_value",
    "netvaluedc": "net_value",
    "netvaluelc": "net_value",
    "netwr": "net_value",
    "nettowert": "net_value",
    "amount": "net_value",
    "amountindoccurrency": "net_value",
    "betrag": "net_value",
    "value": "net_value",
    "price": "unit_price",
    "netprice": "unit_price",
    "unitprice": "unit_price",
    "preis": "unit_price",
    "einzelpreis": "unit_price",
    "stckpreis": "unit_price",
    "stueckpreis": "unit_price",
}

_SALES_UNITS_NUMERIC_FIELDS = {
    "billed_quantity": _f, "billed_quantity_alt": _f,
    "net_value": _f, "unit_price": _f,
}
_SALES_UNITS_DATE_FIELDS = {"billing_date"}


def import_sales_units_from_excel(conn, xlsx_bytes, file_name, sheet_name=None,
                                   max_header_scan_rows=5, uploaded_by="", buchungskreis=None):
    """Importiert verkaufte Stueckzahl (Exposure-Daten) aus dem SAP-SD-
    Rechnungsexport ("Sales"-Blatt: Company Code/Sold-To Party/Material/
    Billing Date/Billed Quantity/...) in warranty_sales_units.

    G-64 (2026-10-20, Folge von G-63): Wie beim Schadendaten-Import gilt
    dies generisch fuer alle Kunden/Laender/Buchungskreise - 'Company
    Code' in der Datei wird je Zeile direkt als Buchungskreis uebernommen;
    der optionale Parameter buchungskreis dient nur als Rueckfallwert,
    falls eine Datei (noch) keine eigene Company-Code-Spalte enthaelt.

    Spaltenerkennung mindestens anhand 'Billing Date' und 'Billed
    Quantity' (bzw. 'Invoiced Quantity' als Rueckfall, falls 'Billed
    Quantity' in einer Variante fehlt). Jede erfolgreich erkannte Zeile
    liefert EINE Rechnungsposition (Material x Monat) - die Aggregation
    zu Kohorten (Verkaufsmonat) je Buchungskreis erfolgt erst in
    get_sales_exposure_by_cohort() zur Abfragezeit, nicht beim Import.

    Ein erneuter Import derselben Datei erzeugt KEINE Duplikate automatisch
    (anders als bei warranty_claims gibt es in den SD-Rechnungsdaten keinen
    robusten fachlichen Schluessel ueber alle Spaltenvarianten hinweg) -
    stattdessen werden vor dem Import alle vorhandenen Zeilen mit
    source_file = file_name geloescht (Replace-on-Reimport), damit ein
    wiederholter Upload derselben Datei nicht zu einer doppelten Zaehlung
    der Stueckzahl fuehrt."""
    import io as _io
    import openpyxl as _openpyxl

    wb = _openpyxl.load_workbook(_io.BytesIO(xlsx_bytes), read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else (wb["Sales"] if "Sales" in wb.sheetnames else wb[wb.sheetnames[0]])

    header_row_idx = None
    col_map = {}
    for row_idx, row in enumerate(
        ws.iter_rows(min_row=1, max_row=max_header_scan_rows, values_only=True), start=1
    ):
        candidate = {}
        for col_idx, val in enumerate(row or ()):
            if not val:
                continue
            field = _SALES_UNITS_COLUMN_MAP.get(_norm_header(val))
            if field and field not in candidate:
                candidate[field] = col_idx
        if "billing_date" in candidate and ("billed_quantity" in candidate or "billed_quantity_alt" in candidate):
            header_row_idx = row_idx
            col_map = candidate
            break

    if header_row_idx is None:
        raise ValueError(
            "Konnte die Spalten 'Billing Date' und 'Billed Quantity' (oder 'Invoiced Quantity') "
            f"in den ersten {max_header_scan_rows} Zeile(n) des Tabellenblatts nicht finden. "
            "Bitte den unveraenderten SD-Rechnungsexport (Blatt 'Sales') hochladen."
        )

    buchungskreis_has_col = "buchungskreis" in col_map
    fallback_bk = (buchungskreis or "").strip() or DEFAULT_BUCHUNGSKREIS

    rows_total = 0
    rows_imported = 0
    rows_skipped = 0
    rows_with_price = 0  # G-68: wie viele importierte Zeilen einen Preis/Wert hatten.
    imported_at = datetime.utcnow().isoformat()
    cur = conn.cursor()

    # Replace-on-Reimport (siehe Docstring): alte Zeilen dieser Datei zuerst entfernen.
    cur.execute("DELETE FROM warranty_sales_units WHERE source_file = ?", (file_name,))

    bk_seen = set()
    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        if row is None or all(v is None for v in row):
            continue
        rows_total += 1
        rec = {}
        for field, col_idx in col_map.items():
            v = row[col_idx] if col_idx < len(row) else None
            if field in _SALES_UNITS_NUMERIC_FIELDS:
                rec[field] = _SALES_UNITS_NUMERIC_FIELDS[field](v)
            elif field in _SALES_UNITS_DATE_FIELDS:
                rec[field] = _norm_date(v)
            else:
                rec[field] = _s(v)

        qty = rec.pop("billed_quantity", None)
        qty_alt = rec.pop("billed_quantity_alt", None)
        rec["billed_quantity"] = qty if qty is not None else qty_alt

        if not rec.get("billing_date") or rec.get("billed_quantity") is None:
            rows_skipped += 1
            continue

        # G-68: net_value (Zeilenwert) und unit_price (Preis je Stueck)
        # wechselseitig ergaenzen, falls die Datei nur eines von beidem
        # liefert - Grundlage fuer den Umsatz-Vergleich auf "Kunde-
        # Argument". Beide bleiben NULL, wenn die Datei keine Preis-/
        # Wertspalte enthaelt (abwaertskompatibel zum reinen Stueckzahl-
        # Import).
        bq = rec["billed_quantity"]
        if rec.get("net_value") is None and rec.get("unit_price") is not None and bq:
            rec["net_value"] = rec["unit_price"] * bq
        elif rec.get("unit_price") is None and rec.get("net_value") is not None and bq:
            rec["unit_price"] = rec["net_value"] / bq
        if rec.get("net_value") is not None:
            rows_with_price += 1

        if not buchungskreis_has_col or not rec.get("buchungskreis"):
            rec["buchungskreis"] = fallback_bk
        bk_seen.add(rec["buchungskreis"])

        rec["source_file"] = file_name
        rec["imported_at"] = imported_at
        rec["uploaded_by"] = uploaded_by

        cols = list(rec.keys())
        placeholders = ", ".join(["?"] * len(cols))
        col_names = ", ".join(cols)
        cur.execute(
            f"INSERT INTO warranty_sales_units ({col_names}) VALUES ({placeholders})",
            [rec[c] for c in cols],
        )
        rows_imported += 1

    # Wie beim Schadendaten-Import: fuer neu auftretende Buchungskreise einen
    # Stammdatensatz anlegen (nur falls noch nicht vorhanden, siehe dort).
    now = datetime.utcnow().isoformat()
    for bk_code in bk_seen:
        cur.execute(
            "INSERT OR IGNORE INTO warranty_buchungskreis "
            "(buchungskreis, land, kunde_label, native_currency, fx_rate_to_eur, fx_rate_note, fx_rate_asof, updated_at, updated_by) "
            "VALUES (?, '', ?, 'EUR', '1.0', 'Automatisch beim Stueckzahl-Import angelegt - bitte Waehrung/FX-Kurs pruefen und setzen.', '', ?, ?)",
            (bk_code, bk_code, now, uploaded_by),
        )

    price_cols_found = sorted({f for f in col_map if f in ("net_value", "unit_price")})
    result = {
        "sheet": ws.title,
        "header_row": header_row_idx,
        "rows_total": rows_total,
        "rows_imported": rows_imported,
        "rows_skipped": rows_skipped,
        "rows_with_price": rows_with_price,
        "price_columns_found": price_cols_found,
        "buchungskreise": sorted(bk_seen),
    }
    price_note = (f"{rows_with_price} Zeile(n) mit Preis/Wert ({', '.join(price_cols_found)})"
                  if price_cols_found else "keine Preis-/Wertspalte in der Datei erkannt")
    conn.execute(
        "INSERT INTO warranty_imports "
        "(file_name, file_size, imported_at, status, detail, rows_total, rows_imported, rows_skipped, rows_admin, uploaded_by, kind) "
        "VALUES (?, ?, ?, 'imported', ?, ?, ?, ?, 0, ?, 'sales_units')",
        (file_name, len(xlsx_bytes), imported_at,
         f"{rows_imported} von {rows_total} Zeile(n) Stueckzahl importiert ({rows_skipped} verworfen) "
         f"fuer Buchungskreis(e): {', '.join(sorted(bk_seen)) or '-'} - {price_note}",
         rows_total, rows_imported, rows_skipped, uploaded_by),
    )
    conn.commit()
    return result


def get_sales_exposure_by_cohort(conn, buchungskreis=None):
    """Verkaufte Stueckzahl je Kohorte (Verkaufsmonat 'YYYY-MM'), optional
    gefiltert auf einen Buchungskreis - Grundlage der Survival-Analyse
    (siehe _calc_survival()). Negative Mengen (Gutschriften/Stornos)
    werden je Kohorte verrechnet, das Kohorten-Ergebnis aber nicht unter
    0 Einheiten verrechnet (keine negative Exposure)."""
    query = "SELECT billing_date, buchungskreis, billed_quantity FROM warranty_sales_units WHERE billing_date IS NOT NULL"
    params = []
    if buchungskreis:
        query += " AND buchungskreis = ?"
        params.append(buchungskreis)
    cur = conn.execute(query, params)
    by_cohort = {}
    for billing_date, _bk, qty in cur.fetchall():
        cohort = billing_date[:7]
        by_cohort[cohort] = by_cohort.get(cohort, 0.0) + (qty or 0.0)
    return {c: max(0.0, v) for c, v in by_cohort.items()}


def get_sales_units_overview(conn):
    """Zusammenfassung der importierten Stueckzahl je Buchungskreis - fuer
    die Anzeige im Import-Tab (Übersicht, wie viele Einheiten/Zeitraum
    bereits vorliegen, bevor sie in die IFRS-Rechnung einfliessen)."""
    cur = conn.execute(
        "SELECT buchungskreis, COUNT(*), SUM(billed_quantity), MIN(billing_date), MAX(billing_date), "
        "COUNT(DISTINCT material), SUM(net_value), COUNT(net_value), MAX(currency) "
        "FROM warranty_sales_units WHERE billing_date IS NOT NULL "
        "GROUP BY buchungskreis ORDER BY buchungskreis"
    )
    rows = []
    for bk, n_rows, total_qty, min_date, max_date, n_materials, total_value, n_with_value, currency in cur.fetchall():
        rows.append({
            "buchungskreis": bk,
            "rows": n_rows,
            "total_billed_quantity": round(total_qty or 0.0, 0),
            "period_from": min_date,
            "period_to": max_date,
            "distinct_materials": n_materials,
            # G-68: Umsatzwert nur vorhanden, wenn die importierte Datei
            # eine Preis-/Wertspalte enthielt (sonst None/0 - Stueckzahl-
            # Import bleibt abwaertskompatibel ohne Preis nutzbar).
            "total_net_value": round(total_value, 2) if total_value else None,
            "rows_with_price": n_with_value,
            "currency": currency,
        })
    return rows


# G-69 (2026-10-21): Loescht einen abgeschlossenen Import vollstaendig
# (Rohdaten-Zeilen UND die zugehoerigen Eintraege in der Import-Historie) -
# noetig, wenn dieselbe fachliche Datei unter einem NEUEN Dateinamen
# erneut importiert wurde: das automatische Replace-on-Reimport in
# import_warranty_claims_from_excel()/import_sales_units_from_excel()
# erkennt nur DENSELBEN Dateinamen als Duplikat, nicht denselben Inhalt -
# die alte Version bliebe sonst stehen und wuerde doppelt in alle
# Stueckzahl-/Umsatz-Summen einfliessen (konkreter Anlass: Reimport von
# "DB_Sales_Hyundai.xlsx" unter dem Namen "DB-Stueckzahl-Hyundai.xlsx").
_IMPORT_KIND_TABLE = {"claims": "warranty_claims", "sales_units": "warranty_sales_units"}


def delete_import(conn, file_name, kind):
    table = _IMPORT_KIND_TABLE.get(kind)
    if not table:
        raise ValueError(f"Unbekannte Import-Art: {kind!r} (erlaubt: {', '.join(_IMPORT_KIND_TABLE)}).")
    cur = conn.cursor()
    cur.execute(f"SELECT COUNT(*) FROM {table} WHERE source_file = ?", (file_name,))
    n_rows = cur.fetchone()[0]
    cur.execute(
        "SELECT COUNT(*) FROM warranty_imports WHERE file_name = ? AND kind = ?",
        (file_name, kind),
    )
    n_history = cur.fetchone()[0]
    # G-69-Fix (2026-10-21): ein Import kann 0 Datenzeilen haben, wenn ALLE
    # Zeilen beim Import verworfen wurden (z.B. fehlende Billing-Date/Quantity-
    # Spalte) - trotzdem soll der verwaiste Historie-Eintrag loeschbar sein.
    # Nur wenn WEDER Datenzeilen NOCH ein Historie-Eintrag existieren, gibt es
    # nichts zu loeschen.
    if n_rows == 0 and n_history == 0:
        raise ValueError(f"Kein Import mit Dateiname '{file_name}' gefunden.")
    if n_rows:
        cur.execute(f"DELETE FROM {table} WHERE source_file = ?", (file_name,))
    cur.execute("DELETE FROM warranty_imports WHERE file_name = ? AND kind = ?", (file_name, kind))
    conn.commit()
    return {"file_name": file_name, "kind": kind, "rows_deleted": n_rows}


# ---------------------------------------------------------------------------
# Einstellungen
# ---------------------------------------------------------------------------

def get_settings(conn):
    cur = conn.execute("SELECT key, value FROM warranty_settings")
    return {k: v for k, v in cur.fetchall()}


def update_settings(conn, values, updated_by=""):
    now = datetime.utcnow().isoformat()
    for k, v in values.items():
        conn.execute(
            "INSERT INTO warranty_settings (key, value, updated_at, updated_by) VALUES (?, ?, ?, ?) "
            "ON CONFLICT(key) DO UPDATE SET value = ?, updated_at = ?, updated_by = ?",
            (k, str(v), now, updated_by, str(v), now, updated_by),
        )
    conn.commit()
    return get_settings(conn)


def _fx(conn):
    s = get_settings(conn)
    try:
        return float(s.get("fx_rate_to_eur") or 0) or 1.0, s.get("native_currency") or "KRW"
    except ValueError:
        return 1.0, s.get("native_currency") or "KRW"


# ---------------------------------------------------------------------------
# a) Uebersicht / Gesamt-KPIs
# ---------------------------------------------------------------------------

def _with_share_pct(rows, claims_key="claims", *cost_keys):
    """Ergaenzt jede Zeile einer Gruppierung (z.B. nach Hersteller-Aera) um
    ihren prozentualen Anteil an der Fallzahl und an jedem angegebenen
    Kosten-Feld, bezogen auf die Summe ALLER Zeilen in dieser Liste (z.B.
    Catensys- vs. Schaeffler-Anteil)."""
    rows = list(rows)
    total_claims = sum(r.get(claims_key) or 0 for r in rows)
    totals_cost = {ck: sum(r.get(ck) or 0 for r in rows) for ck in cost_keys}
    for r in rows:
        r["share_of_claims_pct"] = round(100.0 * (r.get(claims_key) or 0) / total_claims, 1) if total_claims else None
        for ck in cost_keys:
            pct_key = "share_of_" + ck + "_pct"
            r[pct_key] = round(100.0 * (r.get(ck) or 0) / totals_cost[ck], 1) if totals_cost[ck] else None
    return rows


def get_overview(conn):
    """G-63 (2026-10-20): Nicht mehr auf einen Buchungskreis/eine Waehrung
    beschraenkt - EUR-Betraege werden je Zeile mit dem FX-Kurs IHRES
    EIGENEN Buchungskreises umgerechnet (JOIN auf warranty_buchungskreis),
    bevor summiert wird. "cost_native" (Landeswaehrung) wird nur noch dort
    ausgewiesen, wo die Gruppe einem einzelnen Buchungskreis entspricht
    (by_buchungskreis) - eine Summe ueber mehrere Waehrungen hinweg waere
    sonst nicht aussagekraeftig/falsch. by_manufacturer_era/by_part_category/
    by_corporation koennen Buchungskreis-/Waehrungsgrenzen ueberschreiten
    und weisen deshalb nur noch cost_eur aus."""
    join = "FROM warranty_claims c LEFT JOIN warranty_buchungskreis b ON b.buchungskreis = c.buchungskreis"
    eur_expr = "c.total_cost * CAST(COALESCE(NULLIF(b.fx_rate_to_eur, ''), '1') AS REAL)"

    cur = conn.execute(
        f"SELECT COUNT(*), COALESCE(SUM({eur_expr}),0), MIN(c.repair_date), MAX(c.repair_date) "
        f"{join} WHERE c.is_admin_row = 0"
    )
    n, total_eur, dmin, dmax = cur.fetchone()

    def _group(col):
        cur = conn.execute(
            f"SELECT c.{col}, COUNT(*), COALESCE(SUM({eur_expr}),0) {join} "
            f"WHERE c.is_admin_row = 0 GROUP BY c.{col} ORDER BY 3 DESC"
        )
        return [{"key": r[0], "claims": r[1], "cost_eur": round(r[2], 2)} for r in cur.fetchall()]

    cur2 = conn.execute("SELECT COUNT(*) FROM warranty_claims WHERE is_admin_row = 1")
    admin_rows = cur2.fetchone()[0]

    # G-60 (2026-10-20): Nutzer-Wunsch - immer den prozentualen Anteil
    # zwischen Schaeffler- und CATENSYS-Aera mit ausweisen (Fallzahl UND
    # Kosten), nicht nur die absoluten Werte.
    by_era = _with_share_pct(_group("manufacturer_era"), "claims", "cost_eur")

    # G-63: Aufteilung nach Buchungskreis (eigene Landeswaehrung UND EUR)
    # sowie nach Land - die zentralen neuen Auswertungsachsen, damit diese
    # Uebersicht nicht mehr implizit auf einen Kunden/eine Gesellschaft
    # beschraenkt ist.
    cur.execute(
        f"SELECT c.buchungskreis, COALESCE(b.kunde_label, c.buchungskreis), COALESCE(b.land, c.land), "
        f"COALESCE(b.native_currency, 'EUR'), COUNT(*), COALESCE(SUM(c.total_cost),0), "
        f"COALESCE(SUM({eur_expr}),0) {join} WHERE c.is_admin_row = 0 "
        f"GROUP BY c.buchungskreis ORDER BY 7 DESC"
    )
    by_buchungskreis = _with_share_pct([
        {"buchungskreis": r[0], "kunde_label": r[1], "land": r[2], "native_currency": r[3],
         "claims": r[4], "cost_native": r[5], "cost_eur": round(r[6], 2)}
        for r in cur.fetchall()
    ], "claims", "cost_eur")

    by_land = _group("land")

    return {
        "claims_total": n,
        "admin_rows_excluded": admin_rows,
        "total_cost_eur": round(total_eur, 2),
        "period_from": dmin,
        "period_to": dmax,
        "by_manufacturer_era": by_era,
        "by_part_category": _group("part_category"),
        "by_corporation": _group("corporation"),
        "by_buchungskreis": by_buchungskreis,
        "by_land": by_land,
        "data_scope_note": (
            "EUR-Betraege sind ueber alle Kunden/Laender/Buchungskreise konsolidiert - je "
            "Buchungskreis wird dessen EIGENER FX-Kurs angewendet (siehe by_buchungskreis). "
            "Landeswaehrungsbetraege sind nur je einzelnem Buchungskreis ausgewiesen (by_buchungskreis."
            "cost_native), da eine Summe ueber mehrere Waehrungen hinweg nicht aussagekraeftig waere."
        ),
    }


# ---------------------------------------------------------------------------
# b) R+D-Feedback (Teil a des Nutzer-Wunsches)
# ---------------------------------------------------------------------------

def get_rd_feedback(conn, limit_top=20):
    """Haeufigkeits-/Musteranalyse je Bauteil, Fehlerbild (phenomenon) und
    Motor-/Fahrzeugtyp - fuer R+D zur Ursachen- und Loesungsfindung.
    Ergaenzt um durchschnittliche Nutzungsdauer/Laufleistung bis zum
    Ausfall (Hinweis auf Verschleisscharakteristik vs. Fruehausfall)."""
    base = "FROM warranty_claims WHERE is_admin_row = 0"

    def _top(col, n=limit_top):
        cur = conn.execute(
            f"SELECT {col}, COUNT(*) AS c, COALESCE(SUM(total_cost),0), "
            f"ROUND(AVG(months_of_use),1), ROUND(AVG(mileage),0) "
            f"{base} AND {col} IS NOT NULL GROUP BY {col} ORDER BY c DESC LIMIT ?", (n,))
        return [{"key": r[0], "claims": r[1], "cost_native": r[2],
                 "avg_months_of_use": r[3], "avg_mileage": r[4]} for r in cur.fetchall()]

    # DTC-Korrelation je Bauteilkategorie (Fehlercode-Haeufung als
    # technischer Hinweis auf die Ausfallart, z.B. P0016/P0017 = Nocken-/
    # Kurbelwellen-Korrelationsfehler, typisch bei Kettenlaengung)
    cur = conn.execute(
        f"SELECT part_category, dtc_code1, COUNT(*) AS c {base} "
        f"AND dtc_code1 IS NOT NULL AND TRIM(dtc_code1) != '' "
        f"GROUP BY part_category, dtc_code1 ORDER BY c DESC LIMIT 25"
    )
    dtc_by_category = [{"part_category": r[0], "dtc": r[1], "claims": r[2]} for r in cur.fetchall()]

    cur = conn.execute(
        f"SELECT ro_year_month, COUNT(*) {base} AND ro_year_month IS NOT NULL "
        f"GROUP BY ro_year_month ORDER BY ro_year_month"
    )
    trend = [{"period": r[0], "claims": r[1]} for r in cur.fetchall()]

    return {
        "top_part_categories": _top("part_category"),
        "top_cause_part_names": _top("cause_part_name"),
        "top_phenomenon_codes": _top("phenomenon"),
        "top_main_work_codes": _top("main_work_code"),
        "top_engine_types": _top("engine_type"),
        "top_vehicle_names": _top("vehicle_name"),
        "dtc_by_part_category": dtc_by_category,
        "claims_trend_by_period": trend,
    }


# ---------------------------------------------------------------------------
# c) Verhandlungsargument fuer Sales (Teil b des Nutzer-Wunsches)
# ---------------------------------------------------------------------------

# Bekannte OBD-II-Fehlercodes fuer Nocken-/Kurbelwellen-Korrelation bzw.
# Nockenwellen-Positionsfehler - ein klassisches Symptom einer
# Kettenlaengung/-verschleiss (nicht abschliessend, rein informativ als
# unterstuetzende technische Evidenz, ersetzt keine Gutachten-Bewertung).
_TIMING_RELATED_DTC_PREFIXES = ("P0016", "P0017", "P0341", "P0011", "P000A", "P0075", "P0340", "P0343")


def get_sales_argument(conn):
    """Evidenz-Zusammenstellung fuer die Verhandlung mit dem Kunden
    (Hyundai/KIA), OB ein gemeldeter Fehler ueberhaupt dem eigenen Produkt
    (Motor-Systemkette/Zubehoer) zuzurechnen ist:

      1) Hersteller-Aera (Schaeffler- vs. CATENSYS-Fertigung) - WICHTIG:
         ob eine Schaeffler-Aera-Position unser Unternehmen ueberhaupt
         betrifft, haengt von der vertraglichen Haftungsuebernahme bei
         der Geschaeftsuebertragung ab; dieses Modul trifft dazu keine
         Annahme und weist beide Aeren getrennt aus.
      2) DTC-Korrelation je Bauteilkategorie - Anteil der Faelle mit einem
         fuer Kettenlaengung/-verschleiss typischen Fehlercode als
         unterstuetzende technische Evidenz.
      3) Nutzungsdauer/Laufleistung bis Ausfall - fruehe Ausfaelle (kurze
         Nutzungsdauer) sprechen eher fuer einen Fertigungs-/Konstruktions-
         mangel, spaete Ausfaelle eher fuer regulaeren Verschleiss."""
    base = "FROM warranty_claims WHERE is_admin_row = 0"

    cur = conn.execute(
        f"SELECT manufacturer_era, COUNT(*), COALESCE(SUM(total_cost),0), "
        f"ROUND(AVG(months_of_use),1), ROUND(AVG(mileage),0) {base} GROUP BY manufacturer_era"
    )
    by_era = [{"manufacturer_era": r[0], "claims": r[1], "cost_native": r[2],
               "avg_months_of_use": r[3], "avg_mileage": r[4]} for r in cur.fetchall()]
    # G-60 (2026-10-20): Nutzer-Wunsch - Prozent-Anteil Schaeffler vs.
    # CATENSYS immer mit ausweisen (Fallzahl UND Kosten).
    by_era = _with_share_pct(by_era, "claims", "cost_native")

    dtc_cond = " OR ".join([f"dtc_code1 LIKE '{p}%' OR dtc_code2 LIKE '{p}%' OR dtc_code3 LIKE '{p}%'"
                             for p in _TIMING_RELATED_DTC_PREFIXES])
    cur = conn.execute(
        f"SELECT part_category, "
        f"COUNT(*) AS total, "
        f"SUM(CASE WHEN {dtc_cond} THEN 1 ELSE 0 END) AS with_dtc "
        f"{base} GROUP BY part_category ORDER BY total DESC"
    )
    dtc_corroboration = [
        {"part_category": r[0], "claims": r[1], "claims_with_timing_dtc": r[2],
         "share_with_timing_dtc_pct": round(100.0 * r[2] / r[1], 1) if r[1] else None}
        for r in cur.fetchall()
    ]

    cur = conn.execute(
        f"SELECT CASE WHEN months_of_use IS NULL THEN 'unbekannt' "
        f"WHEN months_of_use < 12 THEN '< 12 Monate' "
        f"WHEN months_of_use < 24 THEN '12-24 Monate' "
        f"WHEN months_of_use < 36 THEN '24-36 Monate' "
        f"WHEN months_of_use < 60 THEN '36-60 Monate' ELSE '> 60 Monate' END AS bucket, "
        f"COUNT(*) {base} GROUP BY bucket"
    )
    failure_timing = [{"bucket": r[0], "claims": r[1]} for r in cur.fetchall()]

    return {
        "by_manufacturer_era": by_era,
        "dtc_corroboration_by_part_category": dtc_corroboration,
        "failure_timing_distribution": failure_timing,
        "note": "Hersteller-Aera (Schaeffler/CATENSYS) zeigt nur die Fertigungszuordnung laut "
                "Rohdaten - ob eine Schaeffler-Aera-Position unser Unternehmen rechtlich betrifft, "
                "ist separat mit Legal/M&A-Vertrag zu klaeren.",
    }


# ---------------------------------------------------------------------------
# c.2) "Kunde-Argument" - technischer Faktor (Pauschalabzug des Kunden bei
#      laufenden Zahlungen wegen Gewaehrleistung/Reklamation) vs. die
#      tatsaechlichen Gewaehrleistungskosten (G-70, 2026-10-21, Nutzer-Wunsch)
# ---------------------------------------------------------------------------

_DEFAULT_TECHNICAL_DEDUCTION_PCT = 26.0  # Nutzer-Angabe (Hyundai, Stand 2026-10-21).


def get_kunde_argument(conn, buchungskreis=None, sales_buchungskreis=None):
    """Vergleicht den vom Kunden (z.B. Hyundai) bei laufenden Zahlungen
    einbehaltenen "technischen Faktor" (Pauschalabzug in % wegen
    Gewaehrleistung/Reklamation aus Werkstaetten von Endverbrauchern) mit
    den TATSAECHLICHEN Gewaehrleistungskosten - monatlich, als Jahres-
    Rollup und als Gesamt-Kennzahl.

    WICHTIGE EINSCHRAENKUNG: Dies ist eine laufende Kassenbetrachtung -
    die Ist-Kosten eines Monats (Reparaturdatum) stammen ueberwiegend von
    Fahrzeugen, die in FRUEHEREN Monaten/Jahren verkauft wurden (siehe
    Reifegrad-/Chain-Ladder-Logik in get_ifrs_provision()), waehrend der
    Umsatz desselben Monats aus AKTUELLEN Lieferungen stammt - kein
    exakter Kohorten-Vergleich. Strukturell entspricht das aber genau der
    Funktionsweise des Abzugs selbst (ebenfalls laufend auf jede Zahlung
    angewendet, nicht kohortenscharf). Als strengere, kohortenscharfe
    Gegenprobe wird zusaetzlich die Lebenszeit-Kostenquote aus der
    bestehenden IFRS-Hochrechnung ausgewiesen (lifetime_view).

    G-64/G-68 Datenbefund: Schadenfaelle liegen unter dem Platzhalter-
    Buchungskreis (DEFAULT_BUCHUNGSKREIS), die Stueckzahl-/Umsatzdaten
    koennen unter einem ANDEREN Buchungskreis-Code importiert sein (siehe
    /warranty/sales-units/overview) - sales_buchungskreis filtert die
    Umsatzseite optional auf genau einen Code; leer = alle importierten
    Stueckzahl-Zeilen mit erkanntem Preis (ueber alle Buchungskreise)."""
    bk = (buchungskreis or DEFAULT_BUCHUNGSKREIS).strip()

    cur = conn.execute(
        "SELECT technical_deduction_pct, technical_deduction_note FROM warranty_buchungskreis "
        "WHERE buchungskreis = ?", (bk,)
    )
    row = cur.fetchone()
    pct_raw = ((row[0] if row else "") or "").strip()
    note_raw = (row[1] if row else "") or ""
    deduction_pct_is_default = not pct_raw
    deduction_pct = float(pct_raw.replace(",", ".")) if pct_raw else _DEFAULT_TECHNICAL_DEDUCTION_PCT
    _fx, native_currency, _fx_note = _entity_fx(conn, bk)

    cur = conn.execute(
        "SELECT substr(repair_date,1,7) AS m, COALESCE(SUM(total_cost),0), COUNT(*) "
        "FROM warranty_claims WHERE is_admin_row = 0 AND buchungskreis = ? AND repair_date IS NOT NULL "
        "GROUP BY m", (bk,)
    )
    cost_by_month = {r[0]: {"cost": r[1], "claims": r[2]} for r in cur.fetchall()}

    sales_bk = (sales_buchungskreis or "").strip()
    sales_query = ("SELECT substr(billing_date,1,7) AS m, COALESCE(SUM(net_value),0) "
                   "FROM warranty_sales_units WHERE billing_date IS NOT NULL AND net_value IS NOT NULL")
    sales_params = []
    if sales_bk:
        sales_query += " AND buchungskreis = ?"
        sales_params.append(sales_bk)
    sales_query += " GROUP BY m"
    cur = conn.execute(sales_query, sales_params)
    revenue_by_month = {r[0]: r[1] for r in cur.fetchall()}

    all_months = sorted(set(cost_by_month) | set(revenue_by_month))
    monthly = []
    for m in all_months:
        cost = cost_by_month.get(m, {}).get("cost", 0.0)
        n_claims = cost_by_month.get(m, {}).get("claims", 0)
        revenue = revenue_by_month.get(m, 0.0)
        has_revenue = revenue > 0
        deduction_amount = revenue * deduction_pct / 100.0 if has_revenue else None
        monthly.append({
            "month": m,
            "revenue_native": round(revenue, 2),
            "claims": n_claims,
            "actual_cost_native": round(cost, 2),
            "actual_cost_ratio_pct": round(100.0 * cost / revenue, 2) if has_revenue else None,
            "deducted_amount_native": round(deduction_amount, 2) if has_revenue else None,
            "diff_native": round(deduction_amount - cost, 2) if has_revenue else None,
            "has_revenue": has_revenue,
        })

    by_year = {}
    for r in monthly:
        acc = by_year.setdefault(r["month"][:4], {"revenue_native": 0.0, "actual_cost_native": 0.0, "claims": 0})
        acc["revenue_native"] += r["revenue_native"]
        acc["actual_cost_native"] += r["actual_cost_native"]
        acc["claims"] += r["claims"]
    yearly = []
    for y in sorted(by_year):
        acc = by_year[y]
        revenue, cost = acc["revenue_native"], acc["actual_cost_native"]
        has_revenue = revenue > 0
        deduction_amount = revenue * deduction_pct / 100.0 if has_revenue else None
        yearly.append({
            "year": y,
            "revenue_native": round(revenue, 2),
            "claims": acc["claims"],
            "actual_cost_native": round(cost, 2),
            "actual_cost_ratio_pct": round(100.0 * cost / revenue, 2) if has_revenue else None,
            "deducted_amount_native": round(deduction_amount, 2) if has_revenue else None,
            "diff_native": round(deduction_amount - cost, 2) if has_revenue else None,
            "has_revenue": has_revenue,
        })

    # Gesamtzeitraum NUR ueber Monate mit Umsatzdaten (sonst verzerrt ein
    # Nenner von 0 die Gesamtquote - vor dem Start der Stueckzahl-/Umsatz-
    # Importe gibt es naturgemaess keinen Umsatz-Bezugswert).
    overlap = [r for r in monthly if r["has_revenue"]]
    total_revenue = sum(r["revenue_native"] for r in overlap)
    total_cost_overlap = sum(r["actual_cost_native"] for r in overlap)
    total_deduction = total_revenue * deduction_pct / 100.0 if total_revenue else None
    summary = {
        "period_from": overlap[0]["month"] if overlap else None,
        "period_to": overlap[-1]["month"] if overlap else None,
        "months_with_revenue": len(overlap),
        "total_revenue_native": round(total_revenue, 2),
        "total_actual_cost_native": round(total_cost_overlap, 2),
        "actual_cost_ratio_pct": round(100.0 * total_cost_overlap / total_revenue, 2) if total_revenue else None,
        "total_deducted_native": round(total_deduction, 2) if total_revenue else None,
        "total_diff_native": round(total_deduction - total_cost_overlap, 2) if total_revenue else None,
    }

    # Strengere, kohortenscharfe Gegenprobe: Lebenszeit-Kostenquote aus der
    # bestehenden IFRS-Hochrechnung (nutzt die bereits vorhandene Chain-
    # Ladder-/Weibull-/Survival-Logik, statt eine zweite Methode zu
    # erfinden) - Ultimate-Schaden ueber ALLE Kohorten / Umsatz desselben
    # Buchungskreis-Zeitraums.
    lifetime_view = None
    try:
        ifrs = get_ifrs_provision(conn, buchungskreis=bk)
        bk_calc = (ifrs.get("by_buchungskreis") or {}).get(bk)
        if bk_calc and total_revenue:
            ultimate = (bk_calc.get("total") or {}).get("total_estimated_ultimate_native")
            if ultimate is not None:
                lifetime_view = {
                    "estimated_ultimate_native": ultimate,
                    "revenue_basis_native": round(total_revenue, 2),
                    "lifetime_cost_ratio_pct": round(100.0 * ultimate / total_revenue, 2),
                    "method": (bk_calc.get("total") or {}).get("method"),
                }
    except Exception:
        lifetime_view = None

    return {
        "buchungskreis": bk,
        "native_currency": native_currency,
        "sales_buchungskreis_filter": sales_bk or None,
        "deduction_pct": deduction_pct,
        "deduction_pct_is_default": deduction_pct_is_default,
        "deduction_note": note_raw,
        "monthly": monthly,
        "yearly": yearly,
        "summary": summary,
        "lifetime_view": lifetime_view,
        "note": "Laufende Kassenbetrachtung: Ist-Kosten eines Monats stammen ueberwiegend von "
                "FRUEHER verkauften Fahrzeugen, der Umsatz desselben Monats aus AKTUELLEN "
                "Lieferungen - kein exakter Kohorten-Vergleich (siehe lifetime_view fuer die "
                "kohortenscharfe Gegenprobe aus der IFRS-Hochrechnung). Stueckzahl-/Umsatzdaten "
                "koennen aktuell unter einem anderen Buchungskreis-Code importiert sein als die "
                "Schadenfaelle - siehe sales_buchungskreis_filter / /warranty/sales-units/overview.",
    }


# ---------------------------------------------------------------------------
# d) IFRS-Gewaehrleistungsrueckstellung - Chain-Ladder / Schadenentwicklung
#    (Teil c des Nutzer-Wunsches)
# ---------------------------------------------------------------------------

def _month_diff(d1_iso, d2_iso):
    """Ganze Monate zwischen zwei ISO-Daten (d2 - d1), kalendarisch."""
    if not d1_iso or not d2_iso:
        return None
    try:
        y1, m1, _ = (int(x) for x in d1_iso.split("-"))
        y2, m2, _ = (int(x) for x in d2_iso.split("-"))
    except ValueError:
        return None
    return (y2 - y1) * 12 + (m2 - m1)


def _build_cohorts(claim_rows, warranty_months):
    """claim_rows: Iterable von (date_of_sale_iso, months_of_use, total_cost).
    Gruppiert zu Kohorten (Verkaufsjahr-Monat) x Entwicklungsbucket (0..warranty_months-1,
    alles darueber faellt in den letzten Bucket - Tail)."""
    cohorts = {}
    for sale_date, mou, cost in claim_rows:
        cohort = sale_date[:7]
        dev = max(0, min(int(mou), warranty_months - 1))
        cohorts.setdefault(cohort, {})
        cohorts[cohort][dev] = cohorts[cohort].get(dev, 0.0) + (cost or 0.0)
    return cohorts


def _cumulative(cohorts, warranty_months):
    cum = {}
    for cohort, buckets in cohorts.items():
        running = 0.0
        row = {}
        for dev in range(warranty_months):
            running += buckets.get(dev, 0.0)
            row[dev] = running
        cum[cohort] = row
    return cum


def _max_dev_observed(cohorts, as_of, warranty_months):
    """Reifegrad jeder Kohorte: wie viele volle Entwicklungsmonate liegen
    zwischen ihrem Verkaufsmonat und dem Stichtag."""
    return {c: max(0, min(_month_diff(c + "-01", as_of[:7] + "-01") or 0, warranty_months - 1))
            for c in cohorts}


def _dev_factors(cohorts, cum, max_dev_observed, warranty_months, fallback=None):
    """Age-to-Age-Entwicklungsfaktoren (volume-weighted), nur aus Kohorten, die
    fuer beide Entwicklungsstufen schon reif genug sind. Wenn fuer eine Stufe
    keine eigenen reifen Kohorten vorliegen (typisch bei einer jungen
    Teilpopulation wie der CATENSYS-Aera, die im Datensatz noch nicht lange
    genug existiert, um bis zum Ende der Gewaehrleistungsdauer auszureifen),
    wird - falls uebergeben - der Faktor der groesseren Referenzpopulation
    (fallback) fuer diese Stufe uebernommen, statt ihn faelschlich auf 1.0
    (= 'kein weiteres Wachstum') zu setzen."""
    factors = {}
    for dev in range(warranty_months - 1):
        num = 0.0
        den = 0.0
        for c in cohorts:
            if max_dev_observed[c] >= dev + 1 and cum[c].get(dev, 0.0) > 0:
                den += cum[c][dev]
                num += cum[c][dev + 1]
        if den > 0:
            factors[dev] = num / den
        elif fallback is not None:
            factors[dev] = fallback.get(dev, 1.0)
        else:
            factors[dev] = 1.0
    return factors


def _cdf_to_ultimate(dev_factors, warranty_months):
    cdf = {}
    factor = 1.0
    for dev in range(warranty_months - 2, -1, -1):
        factor *= dev_factors[dev]
        cdf[dev] = factor
    cdf[warranty_months - 1] = 1.0
    return cdf


def _cohort_results(cohorts, cum, max_dev_observed, cdf):
    results = []
    total_reported = 0.0
    total_ultimate = 0.0
    for c in sorted(cohorts.keys()):
        d = max_dev_observed[c]
        reported = cum[c].get(d, 0.0)
        factor = cdf.get(d, 1.0)
        ultimate = reported * factor
        reserve = max(0.0, ultimate - reported)
        total_reported += reported
        total_ultimate += ultimate
        results.append({
            "cohort_sale_month": c,
            "development_month": d,
            "reported_to_date_native": round(reported, 2),
            "development_factor_to_ultimate": round(factor, 4),
            "estimated_ultimate_native": round(ultimate, 2),
            "reserve_native": round(reserve, 2),
        })
    return results, total_reported, total_ultimate


# ---------------------------------------------------------------------------
# d.2) Weibull-Kurven-Fit (G-62, 2026-10-20: Nutzer-Wunsch - primaere
#      Methode der IFRS-Rueckstellung ab sofort)
#
# TODO (sobald Stueckzahl-/Exposure-Daten der verkauften Fahrzeuge je
# Verkaufskohorte vorliegen - vom Nutzer fuer in Kuerze angekuendigt):
# Diesen Kurven-Fit durch eine echte zensierte Survival-Analyse ersetzen
# (z.B. Kaplan-Meier-Schaetzer der Ausfallfunktion + MLE-Weibull-Fit auf
# die vollstaendigen (Ausfallzeit, zensiert/nicht-zensiert)-Beobachtungen
# je Fahrzeug, statt - wie hier mangels Grundgesamtheit - nur auf das
# Melde-Verhaeltnis der bereits eingetretenen Schadenfaelle zu fitten).
# Bis dahin ist dieser Fit eine Annaeherung auf Basis der Schadendaten
# allein (siehe disclaimer in get_ifrs_provision()).
# ---------------------------------------------------------------------------

_WEIBULL_MIN_REPORTED_FRACTION = 0.05  # Floor fuer F(t) - verhindert Division
                                        # durch (nahe) 0 bei sehr unreifen
                                        # Kohorten (z.B. Entwicklungsmonat 0).


def _pooled_reporting_curve(cohorts, cum, max_dev_observed, warranty_months):
    """Volumengewichtete, gepoolte Melde-Verlaufskurve F_empirisch(t) ueber
    ALLE voll ausgereiften Kohorten (max_dev_observed == warranty_months-1,
    dieselbe Reife-Anforderung wie bei den Chain-Ladder-Entwicklungs-
    faktoren) - Summe der kumulierten Schadensumme bei Entwicklungsmonat t,
    normiert auf den Wert am Ende der Gewaehrleistungsdauer. Liefert fuer
    jedes t in [0, warranty_months-1] einen Wert in [0, 1]; dient als
    Eingabe fuer den Weibull-Kurven-Fit (_fit_weibull())."""
    mature = [c for c in cohorts if max_dev_observed[c] >= warranty_months - 1]
    if not mature:
        return {}
    total_at_end = sum(cum[c].get(warranty_months - 1, 0.0) for c in mature)
    if total_at_end <= 0:
        return {}
    return {t: sum(cum[c].get(t, 0.0) for c in mature) / total_at_end
            for t in range(warranty_months)}


def _fit_weibull(curve):
    """Schaetzt die Weibull-Formparameter (Beta = Form, Eta = Skala) der
    kumulierten Verteilungsfunktion F(t) = 1 - exp(-(t/Eta)^Beta) mittels
    des klassischen Weibull-Wahrscheinlichkeitsplots: die Transformation
        ln(-ln(1 - F(t))) = Beta * ln(t) - Beta * ln(Eta)
    linearisiert F(t) in t, sodass Beta (Steigung) und Eta (aus dem
    Achsenabschnitt) per einfacher linearer Kleinste-Quadrate-Regression
    (ohne externe Bibliotheken) geschaetzt werden koennen. Verwendet nur
    Stuetzpunkte mit t > 0 und 0 < F(t) < 1 (ln(0) bzw. ln(-ln(0)) sind
    undefiniert). Liefert zusaetzlich das Bestimmtheitsmass R^2 der
    Regression als Guete-/Plausibilitaetskennzahl fuer die Dokumentation.
    None, wenn weniger als 3 verwertbare Stuetzpunkte vorliegen oder die
    Regression keine gueltige (positive) Steigung ergibt."""
    xs, ys = [], []
    for t, f in sorted(curve.items()):
        if t <= 0 or f <= 0.0 or f >= 1.0:
            continue
        xs.append(math.log(t))
        ys.append(math.log(-math.log(1.0 - f)))
    n = len(xs)
    if n < 3:
        return None
    mean_x = sum(xs) / n
    mean_y = sum(ys) / n
    sxx = sum((x - mean_x) ** 2 for x in xs)
    if sxx == 0:
        return None
    sxy = sum((x - mean_x) * (y - mean_y) for x, y in zip(xs, ys))
    beta = sxy / sxx
    if beta <= 0:
        return None
    intercept = mean_y - beta * mean_x
    eta = math.exp(-intercept / beta)

    y_pred = [beta * x + intercept for x in xs]
    ss_res = sum((y - yp) ** 2 for y, yp in zip(ys, y_pred))
    ss_tot = sum((y - mean_y) ** 2 for y in ys)
    r_squared = (1.0 - ss_res / ss_tot) if ss_tot > 0 else None

    return {"beta": beta, "eta": eta, "r_squared": r_squared, "n_fit_points": n}


def _weibull_cdf(t, beta, eta):
    if t <= 0 or eta <= 0:
        return 0.0
    try:
        return 1.0 - math.exp(-((t / eta) ** beta))
    except OverflowError:
        return 1.0


def _cohort_results_weibull(cohorts, cum, max_dev_observed, params):
    """Analog zu _cohort_results() (Chain-Ladder), aber Ultimate(Kohorte)
    = Gemeldet(Kohorte) / F_Weibull(Reifegrad der Kohorte) statt ueber
    kumulierte Entwicklungsfaktoren - die "Percent-Reported"-Methode."""
    beta, eta = params["beta"], params["eta"]
    results = []
    total_reported = 0.0
    total_ultimate = 0.0
    for c in sorted(cohorts.keys()):
        d = max_dev_observed[c]
        reported = cum[c].get(d, 0.0)
        f = min(max(_weibull_cdf(d, beta, eta), _WEIBULL_MIN_REPORTED_FRACTION), 1.0)
        ultimate = reported / f
        reserve = max(0.0, ultimate - reported)
        total_reported += reported
        total_ultimate += ultimate
        results.append({
            "cohort_sale_month": c,
            "development_month": d,
            "reported_to_date_native": round(reported, 2),
            "reporting_fraction_at_maturity": round(f, 4),
            "estimated_ultimate_native": round(ultimate, 2),
            "reserve_native": round(reserve, 2),
        })
    return results, total_reported, total_ultimate


def _add_reserve_shares(by_scope):
    """Ergaenzt share_of_<metric>_pct je Era/Teilmenge in einem by_era-Dict
    (gemeinsame Hilfsfunktion fuer Chain-Ladder/Weibull/Survival - alle drei
    Methoden berechnen den Anteil einer Aera an der Summe der Aera-Werte
    nach demselben Muster)."""
    for metric in ("total_reported_native", "total_estimated_ultimate_native",
                   "total_reserve_native", "total_reserve_eur"):
        scope_sum = sum(c.get(metric) or 0 for c in by_scope.values())
        pct_key = metric.replace("total_", "share_of_") + "_pct"
        for c in by_scope.values():
            c[pct_key] = round(100.0 * (c.get(metric) or 0) / scope_sum, 1) if scope_sum else None


# ---------------------------------------------------------------------------
# G-64 (2026-10-20): Echte, exposure-basierte Survival-/Life-Table-Analyse -
# das in G-62 angekuendigte Upgrade, sobald Stueckzahl-/Exposure-Daten
# (verkaufte Einheiten je Buchungskreis/Monat, siehe
# import_sales_units_from_excel()/get_sales_exposure_by_cohort()) vorliegen.
# Ersetzt fuer einen Buchungskreis, fuer den solche Daten importiert wurden,
# den bisherigen Weibull-Kurven-Fit (der nur auf das Melde-VERHAELTNIS der
# Schadendaten allein angewiesen war, siehe _fit_weibull()) als primaere
# Methode. Chain-Ladder bleibt in jedem Fall als unabhaengige
# Vergleichsrechnung erhalten.
# ---------------------------------------------------------------------------

def _build_cohort_counts(claim_rows, warranty_months):
    """Wie _build_cohorts(), aber zaehlt Schadenfaelle (Anzahl) statt
    Kosten zu summieren - die Hazard-/Survival-Berechnung basiert auf der
    Melderate je VERKAUFTER EINHEIT (Stueckzahl), nicht je Euro."""
    cohorts = {}
    for sale_date, mou, _cost in claim_rows:
        cohort = sale_date[:7]
        dev = max(0, min(int(mou), warranty_months - 1))
        cohorts.setdefault(cohort, {})
        cohorts[cohort][dev] = cohorts[cohort].get(dev, 0) + 1
    return cohorts


def _cohort_age(cohort, as_of, warranty_months):
    """Reifegrad (volle Entwicklungsmonate) EINES Kohorten-Schluessels
    ('YYYY-MM') zum Stichtag - wie _max_dev_observed(), aber direkt fuer
    einen einzelnen Schluessel nutzbar, auch wenn dieser (noch) keine
    Schadenfaelle hat, sondern nur Exposure-/Stueckzahldaten."""
    return max(0, min(_month_diff(cohort + "-01", as_of[:7] + "-01") or 0, warranty_months - 1))


def _fit_survival_curve(cum_count, exposure_by_cohort, as_of, warranty_months):
    """Empirische (nicht-parametrische) Melde-/Ausfallkurve F(t) auf Basis
    ECHTER Stueckzahl-Exposure-Daten - aktuarischer Life-Table-/Kaplan-
    Meier-Ansatz:
        Hazard(t) = (neue Schadenfaelle im Entwicklungsmonat t, ueber alle
                     Kohorten mit bekannter Exposure, die diesen Reifegrad
                     bereits erreicht haben)
                    / (Summe der Exposure dieser Kohorten = "at risk")
        F(t)      = 1 - Produkt_{s=0..t} (1 - Hazard(s))
    F(t) ist damit die kumulierte Wahrscheinlichkeit, dass eine verkaufte
    Einheit bis Reifegrad t mindestens einen gemeldeten Schadenfall hatte -
    im Gegensatz zu _pooled_reporting_curve()/_fit_weibull() braucht dies
    KEINE Annahme einer Verteilungsform (Weibull), sondern nur die echte
    Grundgesamtheit (Nenner). Kohorten ohne importierte Stueckzahl tragen
    nicht zur Kurve bei (sie werden schlicht noch nicht mitgezaehlt, bis
    auch fuer sie Stueckzahl vorliegt)."""
    at_risk = [0.0] * warranty_months
    new_failures = [0.0] * warranty_months
    n_cohorts_with_exposure = 0
    total_exposure_units = 0.0
    for c, exposure in (exposure_by_cohort or {}).items():
        if not exposure or exposure <= 0:
            continue
        n_cohorts_with_exposure += 1
        total_exposure_units += exposure
        d_max = _cohort_age(c, as_of, warranty_months)
        buckets = cum_count.get(c, {})
        prev = 0.0
        for t in range(d_max + 1):
            cum_t = buckets.get(t, 0.0)
            new_failures[t] += max(0.0, cum_t - prev)
            at_risk[t] += exposure
            prev = cum_t

    curve = {}
    survival = 1.0
    for t in range(warranty_months):
        hazard = (new_failures[t] / at_risk[t]) if at_risk[t] > 0 else 0.0
        hazard = min(max(hazard, 0.0), 1.0)
        survival *= (1.0 - hazard)
        curve[t] = max(0.0, min(1.0, 1.0 - survival))
    return {
        "curve": curve,
        "n_cohorts_with_exposure": n_cohorts_with_exposure,
        "total_exposure_units": round(total_exposure_units, 0),
    }


def _cohort_results_survival(cohorts, cum, max_dev_observed, curve):
    """Analog zu _cohort_results_weibull(), aber F(t) kommt aus der
    empirischen, exposure-basierten Survival-Kurve (_fit_survival_curve())
    statt aus einem parametrischen Weibull-Fit."""
    results = []
    total_reported = 0.0
    total_ultimate = 0.0
    for c in sorted(cohorts.keys()):
        d = max_dev_observed[c]
        reported = cum[c].get(d, 0.0)
        f = min(max(curve.get(d, 0.0), _WEIBULL_MIN_REPORTED_FRACTION), 1.0)
        ultimate = reported / f
        reserve = max(0.0, ultimate - reported)
        total_reported += reported
        total_ultimate += ultimate
        results.append({
            "cohort_sale_month": c,
            "development_month": d,
            "reported_to_date_native": round(reported, 2),
            "reporting_fraction_at_maturity": round(f, 4),
            "estimated_ultimate_native": round(ultimate, 2),
            "reserve_native": round(reserve, 2),
        })
    return results, total_reported, total_ultimate


def _ifrs_calc_for_scope(rows, warranty_months, as_of, fx, exposure_by_cohort=None, method_preference="auto"):
    """Fuehrt die Rueckstellungs-Rechnung fuer einen Satz Schadenzeilen
    EINES Buchungskreises aus (bereits in dessen eigener funktionaler
    Waehrung, fx = Kurs dieser Waehrung -> EUR). rows = Liste von
    (date_of_sale, months_of_use, total_cost, manufacturer_era).

    G-64 (2026-10-20): Ist fuer diesen Buchungskreis Stueckzahl-/Exposure-
    Daten importiert (exposure_by_cohort nicht leer, siehe
    get_sales_exposure_by_cohort()), ist die PRIMAERE Methode eine echte
    empirische Survival-/Life-Table-Analyse (_calc_survival()) statt der
    bisherigen Weibull-Naeherung (_calc_weibull(), G-62) - das in G-62/
    TODO bei _fit_weibull() angekuendigte Upgrade. Fehlen (noch) Exposure-
    Daten, bleibt die Weibull-Naeherung primaer, bis Stueckzahl-Daten fuer
    diesen Buchungskreis vorliegen. Chain-Ladder bleibt in jedem Fall als
    unabhaengige Vergleichsrechnung erhalten.

    G-66 (2026-10-21, Nutzer-Wunsch): Die automatische Wahl (siehe oben)
    ist der Standard ('auto'), kann aber je Buchungskreis manuell
    uebersteuert werden (method_preference = 'weibull' | 'survival', siehe
    _entity_method_preference()). 'survival' erzwingt die Survival-Analyse
    NUR, wenn fuer diesen Buchungskreis ueberhaupt Exposure-Daten vorliegen
    (sonst waere die Melde-/Ausfallkurve durchgaengig 0 und das Ergebnis
    bedeutungslos) - fehlen sie, wird automatisch auf die Weibull-Naeherung
    zurueckgefallen und dies ueber "method_selection.fallback_note"
    transparent gemacht.

    Liefert {"total", "by_era", "chain_ladder_comparison": {"total",
    "by_era"}, "exposure_data_available", "method_selection"} - die
    Kernrechnung, unabhaengig vom Buchungskreis selbst (siehe
    get_ifrs_provision())."""

    def _calc_chain_ladder(cl_rows, fallback_factors=None):
        cohorts = _build_cohorts([(r[0], r[1], r[2]) for r in cl_rows], warranty_months)
        cum = _cumulative(cohorts, warranty_months)
        max_dev = _max_dev_observed(cohorts, as_of, warranty_months)
        factors = _dev_factors(cohorts, cum, max_dev, warranty_months, fallback=fallback_factors)
        cdf = _cdf_to_ultimate(factors, warranty_months)
        results, reported, ultimate = _cohort_results(cohorts, cum, max_dev, cdf)
        reserve = max(0.0, ultimate - reported)
        return {
            "cohorts": results,
            "development_factors": {str(k): round(v, 4) for k, v in factors.items()},
            "total_reported_native": round(reported, 2),
            "total_estimated_ultimate_native": round(ultimate, 2),
            "total_reserve_native": round(reserve, 2),
            "total_reserve_eur": round(reserve * fx, 2),
        }, factors

    def _calc_chain_ladder_as_primary(cl_rows, fallback_factors=None):
        """G-67 (2026-10-21, Nutzer-Wunsch): Chain-Ladder als PRIMAERE
        (massgebliche) Methode statt nur unabhaengige Vergleichsrechnung -
        bringt das Chain-Ladder-Ergebnis in denselben Feld-Vertrag wie
        _calc_weibull()/_calc_survival() (method/method_label/method_params,
        Kohorten-Feld 'reporting_fraction_at_maturity'), damit UI/Export
        unveraendert funktionieren. 'reporting_fraction_at_maturity' wird
        hier als reported/ultimate definiert (= 1/Entwicklungsfaktor) -
        dieselbe Definition wie bei Weibull/Survival ('Anteil von Ultimate,
        der bereits gemeldet ist'), sodass reported/fraction = ultimate
        unabhaengig von der Methode gilt."""
        cl_calc, factors = _calc_chain_ladder(cl_rows, fallback_factors=fallback_factors)
        cohorts = []
        for c in cl_calc["cohorts"]:
            reported = c["reported_to_date_native"]
            ultimate = c["estimated_ultimate_native"]
            frac = round(reported / ultimate, 4) if ultimate else None
            cohorts.append({
                "cohort_sale_month": c["cohort_sale_month"],
                "development_month": c["development_month"],
                "reported_to_date_native": reported,
                "reporting_fraction_at_maturity": frac,
                "estimated_ultimate_native": ultimate,
                "reserve_native": c["reserve_native"],
            })
        return {
            "cohorts": cohorts,
            "method": "chain_ladder",
            "method_label": "Chain-Ladder-/Schadenentwicklungsrechnung (manuell als primäre Methode gewählt)",
            "method_params": {"development_factors": cl_calc["development_factors"]},
            "total_reported_native": cl_calc["total_reported_native"],
            "total_estimated_ultimate_native": cl_calc["total_estimated_ultimate_native"],
            "total_reserve_native": cl_calc["total_reserve_native"],
            "total_reserve_eur": cl_calc["total_reserve_eur"],
        }, factors

    def _calc_weibull(wb_rows, fallback_params=None):
        cohorts = _build_cohorts([(r[0], r[1], r[2]) for r in wb_rows], warranty_months)
        cum = _cumulative(cohorts, warranty_months)
        max_dev = _max_dev_observed(cohorts, as_of, warranty_months)
        curve = _pooled_reporting_curve(cohorts, cum, max_dev, warranty_months)
        params = _fit_weibull(curve) if curve else None
        used_fallback = False
        if params is None:
            if fallback_params is not None:
                params = fallback_params
                used_fallback = True
            else:
                return {
                    "cohorts": [],
                    "method": "weibull_approx",
                    "method_label": "Weibull-Kurven-Fit (Annaeherung auf Schadendaten, keine Exposure-Daten verfuegbar)",
                    "method_params": None,
                    "total_reported_native": 0.0,
                    "total_estimated_ultimate_native": 0.0,
                    "total_reserve_native": 0.0,
                    "total_reserve_eur": 0.0,
                    "fit_warning": "Zu wenig ausgereifte Kohorten fuer einen eigenstaendigen Weibull-Fit "
                                   "und kein Rueckfallwert verfuegbar.",
                }, None
        results, reported, ultimate = _cohort_results_weibull(cohorts, cum, max_dev, params)
        reserve = max(0.0, ultimate - reported)
        return {
            "cohorts": results,
            "method": "weibull_approx",
            "method_label": "Weibull-Kurven-Fit (Annaeherung auf Schadendaten, keine Exposure-Daten verfuegbar)",
            "method_params": {
                "beta": round(params["beta"], 4),
                "eta": round(params["eta"], 2),
                "r_squared": round(params["r_squared"], 4) if params.get("r_squared") is not None else None,
                "n_fit_points": params.get("n_fit_points"),
                "used_fallback_params": used_fallback,
            },
            "total_reported_native": round(reported, 2),
            "total_estimated_ultimate_native": round(ultimate, 2),
            "total_reserve_native": round(reserve, 2),
            "total_reserve_eur": round(reserve * fx, 2),
        }, params

    def _calc_survival(sv_rows, fallback_curve=None):
        cohorts_cost = _build_cohorts([(r[0], r[1], r[2]) for r in sv_rows], warranty_months)
        cohorts_count = _build_cohort_counts([(r[0], r[1], r[2]) for r in sv_rows], warranty_months)
        cum_cost = _cumulative(cohorts_cost, warranty_months)
        cum_count = _cumulative(cohorts_count, warranty_months)
        max_dev = _max_dev_observed(cohorts_cost, as_of, warranty_months)
        fit = _fit_survival_curve(cum_count, exposure_by_cohort, as_of, warranty_months)
        curve = fit["curve"]
        used_fallback = False
        if fit["n_cohorts_with_exposure"] < 3 and fallback_curve is not None:
            curve = fallback_curve
            used_fallback = True
        results, reported, ultimate = _cohort_results_survival(cohorts_cost, cum_cost, max_dev, curve)
        reserve = max(0.0, ultimate - reported)
        return {
            "cohorts": results,
            "method": "survival",
            "method_label": "Empirische Survival-/Life-Table-Analyse auf Basis importierter Stueckzahl (Exposure-Daten)",
            "method_params": {
                "n_cohorts_with_exposure": fit["n_cohorts_with_exposure"],
                "total_exposure_units": fit["total_exposure_units"],
                "used_fallback_curve": used_fallback,
            },
            "total_reported_native": round(reported, 2),
            "total_estimated_ultimate_native": round(ultimate, 2),
            "total_reserve_native": round(reserve, 2),
            "total_reserve_eur": round(reserve * fx, 2),
        }, curve

    eras = sorted(set(r[3] for r in rows if r[3]))
    exposure_total_units = sum((exposure_by_cohort or {}).values())
    exposure_available = exposure_total_units > 0

    # G-66/G-67: manuelle Methodenwahl uebersteuert die automatische Wahl -
    # mit einer Ausnahme: 'survival' kann nur gelten, wenn ueberhaupt
    # Exposure-Daten fuer diesen Buchungskreis vorliegen; sonst Rueckfall
    # auf Weibull (und transparente Begruendung in fallback_note).
    # 'chain_ladder' (G-67) macht die Chain-Ladder-Rechnung selbst zur
    # primaeren Methode (statt nur unabhaengige Vergleichsrechnung).
    pref = (method_preference or "auto").strip().lower()
    fallback_note = None
    primary_kind = None  # "weibull" | "survival" | "chain_ladder"
    if pref == "weibull":
        primary_kind = "weibull"
    elif pref == "survival":
        if exposure_available:
            primary_kind = "survival"
        else:
            primary_kind = "weibull"
            fallback_note = (
                "Survival-Analyse wurde fuer diesen Buchungskreis manuell ausgewaehlt, aber es liegen "
                "noch KEINE Stueckzahl-/Exposure-Daten vor - es wurde automatisch auf die Weibull-"
                "Naeherung zurueckgefallen, bis Stueckzahl importiert wird (siehe Tab 'Import')."
            )
    elif pref == "chain_ladder":
        primary_kind = "chain_ladder"
    else:
        pref = "auto"
        primary_kind = "survival" if exposure_available else "weibull"

    # Chain-Ladder wird IMMER gerechnet - entweder als primaere Methode
    # (primary_kind == "chain_ladder") oder (wie bisher) als unabhaengige
    # Vergleichsrechnung ("chain_ladder_comparison") neben Weibull/Survival.
    total_calc_cl, total_factors_cl = _calc_chain_ladder(rows)
    by_era_cl = {}
    for era in eras:
        era_rows = [r for r in rows if r[3] == era]
        era_calc_cl, _ = _calc_chain_ladder(era_rows, fallback_factors=total_factors_cl)
        by_era_cl[era] = era_calc_cl
    _add_reserve_shares(by_era_cl)

    if primary_kind == "chain_ladder":
        total_calc_primary, total_fallback_primary = _calc_chain_ladder_as_primary(rows)
    elif primary_kind == "survival":
        total_calc_primary, total_fallback_primary = _calc_survival(rows)
    else:
        total_calc_primary, total_fallback_primary = _calc_weibull(rows)

    by_era_primary = {}
    for era in eras:
        era_rows = [r for r in rows if r[3] == era]
        if primary_kind == "chain_ladder":
            era_calc, _ = _calc_chain_ladder_as_primary(era_rows, fallback_factors=total_fallback_primary)
        elif primary_kind == "survival":
            era_calc, _ = _calc_survival(era_rows, fallback_curve=total_fallback_primary)
        else:
            era_calc, _ = _calc_weibull(era_rows, fallback_params=total_fallback_primary)
        by_era_primary[era] = era_calc
    _add_reserve_shares(by_era_primary)

    return {
        "total": total_calc_primary,
        "by_era": by_era_primary,
        "chain_ladder_comparison": {"total": total_calc_cl, "by_era": by_era_cl},
        "exposure_data_available": exposure_available,
        "method_selection": {
            "preference": pref,
            "forced": pref != "auto",
            "fallback_note": fallback_note,
        },
    }


def get_ifrs_provision(conn, as_of=None, buchungskreis=None):
    """IFRS-Gewaehrleistungsrueckstellung - Kohorten = Verkaufsmonat
    (date_of_sale), Entwicklungsachse = Monate seit Verkauf bis zur
    Reparatur (months_of_use), begrenzt auf die eingestellte Gewaehr-
    leistungsdauer (warranty_period_months).

    G-63 (2026-10-20, Nutzer-Entscheidung): Die Rueckstellung gilt NICHT
    nur fuer einen Kunden/eine Gesellschaft in Korea, sondern grundsaetzlich
    fuer alle Kunden/Laender/Buchungskreise. Jeder Buchungskreis (rechtliche
    Einheit) erhaelt daher seine EIGENE Rueckstellungsrechnung in seiner
    EIGENEN funktionalen Waehrung ("by_buchungskreis") - so wie es auch in
    den jeweiligen Einzelabschluessen gebucht wird. Zusaetzlich liefert
    "group_total_eur" die nach EUR konsolidierte Konzern-Summe ueber alle
    Buchungskreise hinweg (jeder mit seinem EIGENEN FX-Kurs umgerechnet,
    siehe warranty_buchungskreis/get_buchungskreise()). Der optionale
    Parameter buchungskreis filtert auf genau eine rechtliche Einheit.

    G-62 (2026-10-20, Nutzer-Entscheidung): PRIMAERE Methode je
    Buchungskreis ist ein Weibull-Kurven-Fit (_calc_weibull() in
    _ifrs_calc_for_scope()) auf die gepoolte Melde-Verlaufskurve der
    Schadendaten. Die zuvor primaer verwendete Chain-Ladder-/Schaden-
    entwicklungs-Rechnung bleibt je Buchungskreis als unabhaengige
    Vergleichsrechnung unter "chain_ladder_comparison" erhalten.

    G-64 (2026-10-20, Upgrade des TODO bei _fit_weibull()): Sobald fuer
    einen Buchungskreis Stueckzahl-/Exposure-Daten importiert wurden
    (siehe import_sales_units_from_excel()/get_sales_exposure_by_cohort()),
    wird die primaere Methode fuer GENAU DIESEN Buchungskreis automatisch
    auf eine echte empirische Survival-/Life-Table-Analyse umgestellt
    (_calc_survival() in _ifrs_calc_for_scope(); jeder by_buchungskreis.
    <code>.total/by_era-Eintrag zeigt das tatsaechlich verwendete Verfahren
    unter "method"/"method_label"). Fuer Buchungskreise OHNE Exposure-Daten
    bleibt die Weibull-Naeherung primaer. Chain-Ladder bleibt in jedem Fall
    als unabhaengige Vergleichsrechnung erhalten.

    G-65 (2026-10-20, Nutzer-Wunsch): Gewaehrleistungsvereinbarungen sind
    je Kunde/Gesellschaft/Buchungskreis UNTERSCHIEDLICH (z.B. Hyundai:
    7 Jahre ODER 150.000 km, je nachdem was frueher eintritt). Jeder
    Buchungskreis kann daher ueber den Reiter "Kunden-Konfiguration"
    seine EIGENE Gewaehrleistungsdauer (Monate) und/oder ein Kilometer-
    limit hinterlegen (siehe _entity_warranty_terms()); fehlt ein
    Override, gilt die globale Standard-Gewaehrleistungsdauer. Das
    Kilometerlimit wird als Schadenfall-Filter umgesetzt: Faelle mit
    gemeldetem Kilometerstand ueber dem Limit sind nicht mehr von der
    Gewaehrleistung gedeckt und werden von der Rueckstellungsrechnung
    dieses Buchungskreises ausgeschlossen (rows_excluded_km_limit je
    Buchungskreis). Dies ist eine Naeherung - ohne Kilometerstand-Verlauf
    je Fahrzeug kann nicht exakt bestimmt werden, WANN eine Kohorte das
    Kilometerlimit erreicht (nur, ob ein GEMELDETER Schadenfall selbst
    darueber liegt); eine echte "frueher von beidem"-Expositionsrechnung
    braucht Kilometerstand-Zeitreihen je Fahrzeug (nicht vorhanden).

    G-66 (2026-10-21, Nutzer-Wunsch): Die automatische Wahl der primaeren
    Methode (G-64 oben) kann je Buchungskreis manuell uebersteuert werden -
    im Reiter "Kunden-Konfiguration" als "Berechnungsmethode" waehlbar:
    "Automatisch" (Standard, wie oben beschrieben), "Weibull-Naeherung"
    (immer) oder "Survival-Analyse" (immer - faellt automatisch auf die
    Weibull-Naeherung zurueck, solange fuer diesen Buchungskreis keine
    Stueckzahl-/Exposure-Daten vorliegen; siehe method_selection je
    by_buchungskreis.<code>.total/by_era.<era>).

    HINWEIS (Finanz-/Rechnungslegungsthema): Dies ist eine statistische
    Modellrechnung auf Basis der vorliegenden Schadendaten, KEINE
    abschliessende, geprueft-testierte Rueckstellungsbuchung - die
    Kernannahmen (Gewaehrleistungsdauer/-Kilometerlimit je Buchungskreis,
    FX-Kurse je Buchungskreis, Methode, Abgrenzung Schaeffler-/CATENSYS-
    Aera) sind auf der Einstellungen-/Kunden-Konfiguration-Seite editierbar
    und sollten vor bilanzieller Verwendung mit Rechnungslegung/
    Wirtschaftspruefer je Buchungskreis abgestimmt werden.
    """
    settings = get_settings(conn)
    global_default_months = int(float(settings.get("warranty_period_months") or 60))
    as_of = as_of or date.today().isoformat()

    # G-59 Datenbefund: "date_of_sale" = '9999-12-31' ist in den Rohdaten
    # ein Sentinel-Wert fuer "Verkaufsdatum unbekannt" - ohne Ausschluss
    # wuerde daraus eine Kohorte mit absurdem Reifegrad entstehen.
    query = (
        "SELECT date_of_sale, months_of_use, total_cost, manufacturer_era, buchungskreis, mileage "
        "FROM warranty_claims WHERE is_admin_row = 0 AND date_of_sale IS NOT NULL "
        "AND date_of_sale != '9999-12-31' AND months_of_use IS NOT NULL AND total_cost IS NOT NULL"
    )
    params = []
    if buchungskreis:
        query += " AND buchungskreis = ?"
        params.append(buchungskreis)
    cur = conn.execute(query, params)
    all_rows = cur.fetchall()
    if not all_rows:
        return {"error": "Keine auswertbaren Schadenfaelle (Verkaufsdatum/Nutzungsdauer/Betrag fehlen) "
                          "fuer die gewaehlte Auswahl."}

    entities = {e["buchungskreis"]: e for e in get_buchungskreise(conn)}
    bk_codes = sorted(set(r[4] for r in all_rows if r[4]))

    by_buchungskreis = {}
    group_reported_eur = 0.0
    group_ultimate_eur = 0.0
    group_reserve_eur = 0.0
    group_reserve_eur_cl = 0.0
    method_by_bk = {}
    for bk in bk_codes:
        fx, currency, fx_note = _entity_fx(conn, bk)
        ent = entities.get(bk, {})
        # G-65: je Buchungskreis individuelle Gewaehrleistungsdauer/-Kilometerlimit.
        warranty_months_bk, warranty_km_bk, warranty_terms_note_bk = _entity_warranty_terms(
            conn, bk, global_default_months)
        # G-66: je Buchungskreis manuell gewaehlte Berechnungsmethode (oder 'auto').
        method_preference_bk = _entity_method_preference(conn, bk)

        bk_rows_all = [(r[0], r[1], r[2], r[3], r[5]) for r in all_rows if r[4] == bk]
        if warranty_km_bk is not None:
            bk_rows = [(r[0], r[1], r[2], r[3]) for r in bk_rows_all
                       if r[4] is None or r[4] <= warranty_km_bk]
            rows_excluded_km = sum(1 for r in bk_rows_all if r[4] is not None and r[4] > warranty_km_bk)
        else:
            bk_rows = [(r[0], r[1], r[2], r[3]) for r in bk_rows_all]
            rows_excluded_km = 0

        # G-64: verkaufte Stueckzahl (Exposure) DIESES Buchungskreises, falls
        # bereits importiert - entscheidet in _ifrs_calc_for_scope(), ob die
        # echte Survival-Analyse oder (noch) die Weibull-Naeherung primaer ist.
        exposure_by_cohort = get_sales_exposure_by_cohort(conn, bk)
        calc = _ifrs_calc_for_scope(bk_rows, warranty_months_bk, as_of, fx, exposure_by_cohort=exposure_by_cohort,
                                     method_preference=method_preference_bk)
        by_buchungskreis[bk] = {
            "land": ent.get("land"),
            "kunde_label": ent.get("kunde_label") or bk,
            "native_currency": currency,
            "fx_rate_to_eur": fx,
            "fx_rate_note": fx_note,
            "warranty_period_months": warranty_months_bk,
            "warranty_km_limit": warranty_km_bk,
            "warranty_terms_note": warranty_terms_note_bk,
            "rows_excluded_km_limit": rows_excluded_km,
            "reserve_method_setting": method_preference_bk,
            **calc,
        }
        method_by_bk[bk] = calc["total"].get("method") or "weibull_approx"
        group_reported_eur += (calc["total"].get("total_reported_native") or 0) * fx
        group_ultimate_eur += (calc["total"].get("total_estimated_ultimate_native") or 0) * fx
        group_reserve_eur += calc["total"].get("total_reserve_eur") or 0
        group_reserve_eur_cl += calc["chain_ladder_comparison"]["total"].get("total_reserve_eur") or 0

    # G-67: 'chain_ladder' ist jetzt ein drittes moegliches Ergebnis von
    # calc["total"]["method"] (neben 'survival'/'weibull_approx') - bei der
    # Klassifikation NICHT faelschlich als Weibull mitzaehlen (sonst zeigt
    # der Disclaimer/die Methoden-Zusammenfassung unten faelschlich
    # "Weibull" fuer einen Buchungskreis an, der tatsaechlich manuell auf
    # Chain-Ladder als primaere Methode gestellt wurde).
    n_survival = sum(1 for m in method_by_bk.values() if m == "survival")
    n_chain_ladder = sum(1 for m in method_by_bk.values() if m == "chain_ladder")
    n_weibull = len(method_by_bk) - n_survival - n_chain_ladder
    any_exposure = n_survival > 0
    method_summary = "; ".join(f"{bk}: {m}" for bk, m in sorted(method_by_bk.items()))

    return {
        "method": "Primaere Methode je Buchungskreis: automatisch empirische Survival-/Life-Table-Analyse, "
                   "sobald Stueckzahl-/Exposure-Daten importiert wurden, sonst Weibull-Kurven-Fit als "
                   "Naeherung - oder manuell im Reiter 'Kunden-Konfiguration' auf Weibull-Naeherung, "
                   "Survival-Analyse oder Chain-Ladder festgelegt (siehe method/method_label je "
                   "by_buchungskreis.<code>.total); Chain-Ladder als unabhaengige Vergleichsrechnung je "
                   "Buchungskreis in JEDEM Fall zusaetzlich erhalten "
                   f"(aktuell: {n_survival} Buchungskreis(e) mit Survival-Analyse, {n_weibull} mit "
                   f"Weibull-Naeherung, {n_chain_ladder} mit Chain-Ladder als primaerer Methode).",
        "as_of": as_of,
        "warranty_period_months": global_default_months,
        "by_buchungskreis": by_buchungskreis,
        "group_total_eur": {
            "total_reported_eur": round(group_reported_eur, 2),
            "total_estimated_ultimate_eur": round(group_ultimate_eur, 2),
            "total_reserve_eur": round(group_reserve_eur, 2),
            "chain_ladder_total_reserve_eur": round(group_reserve_eur_cl, 2),
            "n_buchungskreise": len(bk_codes),
        },
        "exposure_data_available": any_exposure,
        "primary_method_by_buchungskreis": method_by_bk,
        "disclaimer": (
            "Primaere Methode je Buchungskreis (Stand 2026-10-20): "
            + (f"Fuer {n_survival} von {len(method_by_bk)} Buchungskreis(en) liegen bereits Stueckzahl-/"
               "Exposure-Daten vor (importiert aus dem SAP-SD-Rechnungsexport, siehe Import-Tab "
               "'Verkaufte Stueckzahl') - fuer diese wird eine ECHTE empirische Survival-/Life-Table-"
               "Analyse gerechnet (Hazard(t) = neue Schadenfaelle im Reifegradmonat t / zu diesem "
               "Zeitpunkt noch 'at risk' befindliche verkaufte Einheiten; F(t) = 1 - Produkt(1-Hazard(s)) "
               "fuer s=0..t). " if n_survival else "")
            + (f"Fuer {n_weibull} Buchungskreis(e) ist ein Weibull-Kurven-Fit auf die gepoolte, "
               "volumengewichtete Melde-Verlaufskurve der Schadendaten allein (Annaeherung; kumulierte "
               "Meldequote F(t) = 1 - exp(-(t/Eta)^Beta)) die primaere Methode - entweder automatisch, "
               "weil noch keine Stueckzahl-/Exposure-Daten vorliegen, oder manuell im Reiter "
               "'Kunden-Konfiguration' so festgelegt. " if n_weibull else "")
            + (f"Fuer {n_chain_ladder} Buchungskreis(e) wurde Chain-Ladder manuell als primaere "
               "(massgebliche) Methode festgelegt (Reiter 'Kunden-Konfiguration', Feld "
               "'Berechnungsmethode') - in diesem Fall ist die primaere Rechnung by_buchungskreis.<code>."
               "total identisch mit der weiterhin separat ausgewiesenen chain_ladder_comparison. "
               if n_chain_ladder else "")
            + f"Welches Verfahren je Buchungskreis tatsaechlich verwendet wurde: {method_summary}. "
            "JEDER BUCHUNGSKREIS wird in seiner EIGENEN funktionalen Waehrung gerechnet (siehe "
            "by_buchungskreis) - die konsolidierte EUR-Summe (group_total_eur) dient ausschliesslich "
            "der Konzern-Uebersicht, NICHT als Grundlage fuer eine einzelne statutarische Buchung. "
            "Die Chain-Ladder-Rechnung (chain_ladder_comparison je Buchungskreis) bleibt in JEDEM Fall "
            "als unabhaengige Vergleichsrechnung ausgewiesen und sollte zur Plausibilisierung "
            "herangezogen werden - weichen primaere Methode und Chain-Ladder stark voneinander ab, ist "
            "das ein Hinweis auf eine noch unsichere Schaetzung. Wie bisher weicht auch je Buchungskreis "
            "die Summe der Aera-Rueckstellungen von dessen Gesamtrechnung ab (uebliche Eigenschaft einer "
            "segmentierten Rechnung). Fuer eine einzelne bilanzielle Rueckstellung ist je Buchungskreis "
            "dessen eigene Gesamtrechnung (by_buchungskreis.<code>.total) massgeblich; vor Verwendung "
            "mit Rechnungslegung/Wirtschaftspruefer je Buchungskreis abstimmen - insbesondere, da die "
            "Survival-Analyse bei Buchungskreisen mit (noch) wenigen Kohorten mit importierter Stueckzahl "
            "auf den Gesamt-Buchungskreis-Kurvenwert zurueckfaellt (method_params.used_fallback_curve). "
            "Automatisch beim Import angelegte Buchungskreis-Stammdaten (Waehrung/FX-Kurs noch "
            "Platzhalter) sind vor Verwendung zu pruefen (siehe get_buchungskreise()). "
            f"Gewaehrleistungsdauer (global, als Rueckfallwert): {global_default_months} Monate - "
            "je Buchungskreis individuell ueberschreibbar im Reiter 'Kunden-Konfiguration' (z.B. "
            "Hyundai: 7 Jahre ODER 150.000 km, je nachdem was frueher eintritt); die tatsaechlich "
            "verwendete Dauer/Kilometerlimit je Buchungskreis steht in by_buchungskreis.<code>."
            "warranty_period_months/warranty_km_limit/warranty_terms_note. Ein gesetztes Kilometerlimit "
            "wird als Schadenfall-Filter umgesetzt (Faelle mit gemeldetem Kilometerstand ueber dem "
            "Limit werden ausgeschlossen, siehe rows_excluded_km_limit je Buchungskreis) - eine "
            "Naeherung, da keine Kilometerstand-Zeitreihe je Fahrzeug vorliegt, um den exakten "
            "Zeitpunkt der Grenzueberschreitung je Kohorte zu bestimmen. "
            "Die automatische Methodenwahl kann je Buchungskreis im Reiter 'Kunden-Konfiguration' "
            "manuell auf 'Weibull-Naeherung' oder 'Survival-Analyse' festgelegt werden (Feld "
            "'Berechnungsmethode') - siehe reserve_method_setting und method_selection je "
            "by_buchungskreis.<code>.total; eine manuell erzwungene Survival-Analyse faellt "
            "automatisch auf die Weibull-Naeherung zurueck, solange fuer diesen Buchungskreis "
            "keine Stueckzahl-/Exposure-Daten vorliegen (method_selection.fallback_note)."
        ),
    }
