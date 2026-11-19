# -*- coding: utf-8 -*-
"""
G-61 (2026-10-20): Nutzer-Wunsch - Export (Excel/Word/PDF) der Berechnungen
fuer die drei Gewährleistungs-Auswertungen:
  - IFRS-Gewährleistungsrückstellung (Chain-Ladder)
  - R+D-Feedback
  - Sales-Verhandlungsargument

Baut ausschließlich auf den bestehenden Datenfunktionen in
warranty_extractor.py auf (get_ifrs_provision/get_rd_feedback/
get_sales_argument) - keine eigene DB-Logik, keine Aenderung der
fachlichen Berechnung. Dieses Modul uebersetzt deren Ergebnis-Dicts in
eine gemeinsame Zwischenform ("Sections": KPI-Bloecke, Tabellen, Freitext)
und rendert diese Zwischenform einheitlich nach .xlsx / .docx / .pdf -
damit Format-Logik nur einmal existiert statt 3 Berichte x 3 Formate.

Öffentliche Schnittstelle für main.py:
    build_export(report, fmt, conn, **kwargs) -> (bytes, filename, mime_type)
      report: "ifrs-provision" | "rd-feedback" | "sales-argument"
      fmt:    "xlsx" | "docx" | "pdf"
"""
import io
from datetime import datetime, date

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.units import cm
from reportlab.platypus import (
    SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, KeepTogether,
)
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_LEFT

import warranty_extractor as _warranty

# ---------------------------------------------------------------------------
# Gemeinsame Konstanten / Hilfsfunktionen
# ---------------------------------------------------------------------------

NAVY_HEX = "17365D"
TEAL_HEX = "6D28D9"
LINE_HEX = "D9E2F0"
MUTED_HEX = "6B7A99"

_REPORT_TITLES = {
    "ifrs-provision": "IFRS-Gewährleistungsrückstellung (Survival-Analyse/Weibull je Buchungskreis, Chain-Ladder-Vergleich)",
    "rd-feedback": "R+D-Feedback - Gewährleistungsfälle Motor-Kettensystem",
    "sales-argument": "Sales-Verhandlungsargument - Gewährleistungsfälle",
    "kunde-argument": "Kunde-Argument - Technischer Faktor vs. tatsächliche Gewährleistungskosten",
}

# G-72 (2026-10-21, Nutzer-Wunsch): Export in der aktuell am Cockpit
# gewaehlten Sprache (EN/DE, siehe i18n.js) - vollstaendig bilingual bisher
# nur fuer "kunde-argument" (die zuletzt gebaute Auswertung); die anderen
# drei Berichte bleiben vorerst deutsch, auch wenn lang="en" uebergeben wird
# (kein Rueckschritt gegenueber vorher, nur noch nicht bilingual erweitert).
_EXPORT_EN = {
    "Kunde-Argument - Technischer Faktor vs. tatsächliche Gewährleistungskosten":
        "Customer Argument - Technical Factor vs. Actual Warranty Costs",
    "Buchungskreis (Schadenfälle)": "Company Code (Claims)",
    "Technischer Faktor (Einstellung)": "Technical Factor (Setting)",
    "(Standardwert, noch nicht gepflegt)": "(default value, not yet set)",
    "Notiz zum Faktor": "Note on the Factor",
    "Zeitraum (mit Umsatzdaten)": "Period (with Revenue Data)",
    "bis": "to",
    "Monat(e)": "month(s)",
    "Umsatz gesamt": "Total Revenue",
    "Ist-Kosten gesamt": "Total Actual Cost",
    "Ist-Kostenquote": "Actual Cost Ratio",
    "Einbehalt durch Kunde (laut Faktor)": "Withholding by Customer (per factor)",
    "Differenz (Einbehalt − Ist-Kosten)": "Difference (Withholding − Actual Cost)",
    "Lebenszeit-Kostenquote (IFRS-Hochrechnung, strengere Gegenprobe)": "Lifetime Cost Ratio (IFRS projection, stricter cross-check)",
    "davon zugrundeliegende Methode": "Underlying Method",
    "Zusammenfassung": "Summary",
    "Monatliche Übersicht": "Monthly Overview",
    "Jährliche Übersicht": "Annual Overview",
    "Monat": "Month",
    "Jahr": "Year",
    "Umsatz": "Revenue",
    "Fälle": "Claims",
    "Ist-Kosten": "Actual Cost",
    "Ist-Quote": "Actual Ratio",
    "Einbehalt (Faktor)": "Withholding (Factor)",
    "Differenz": "Difference",
    "Strategie: ": "Strategy: ",
    "Hinweis zur Methodik": "Note on Methodology",
    "1) Eigene Datenbasis als Verhandlungsgrundlage nutzen": "1) Use Your Own Data as the Basis for Negotiation",
    "Diese Auswertung regelmaessig (monatlich/quartalsweise) aktualisieren und dem Kunden als "
    "eigenstaendige, nachvollziehbare Kostenquote vorlegen - Verhandlung mit Fakten statt mit dem "
    "vom Kunden pauschal vorgegebenen Wert. Die Lebenszeit-Kostenquote aus der IFRS-Hochrechnung "
    "als zusaetzlichen, methodisch strengeren Beleg heranziehen.":
        "Update this analysis regularly (monthly/quarterly) and present it to the customer as an "
        "independent, traceable cost ratio - negotiate with facts instead of the flat-rate value set "
        "unilaterally by the customer. Use the lifetime cost ratio from the IFRS projection as an "
        "additional, methodologically stricter piece of evidence.",
    "2) Nicht zurechenbare Fälle herausrechnen": "2) Exclude Non-Attributable Claims",
    "DTC-Korrelation und Ausfallzeitpunkt-Verteilung (Reiter Sales-Argument) zeigen, welcher "
    "Anteil der Reklamationen tatsaechlich produktbedingt ist. Pruefen, ob der Faktor pauschal "
    "auch auf Schaeffler-Aera-Altfaelle angewendet wird, fuer die ggf. keine Haftungsuebernahme "
    "vorliegt.":
        "DTC correlation and failure-timing distribution (Sales Argument tab) show what share of "
        "complaints is actually product-related. Check whether the factor is applied flat-rate even "
        "to legacy Schaeffler-era claims for which no liability transfer may exist.",
    "3) Faktor an die tatsächliche Quote koppeln statt pauschal fixieren": "3) Tie the Factor to the Actual Ratio Instead of Fixing It Flat-Rate",
    "Z.B. gleitender 12-Monats-Durchschnitt der Ist-Kostenquote statt starrem Pauschalwert, mit "
    "vierteljaehrlicher Review-Klausel. Schrittweise Reduktion statt Komplettabschaffung "
    "vorschlagen.":
        "E.g. a rolling 12-month average of the actual cost ratio instead of a fixed flat value, "
        "with a quarterly review clause. Propose a gradual reduction instead of complete abolition.",
    "4) Produktverbesserung als Gegenleistung anbieten": "4) Offer Product Improvement in Return",
    "Erkenntnisse aus R+D-Feedback in konkrete Verbesserungsmassnahmen ueberfuehren und dem "
    "Kunden als Reduktionsargument vorlegen. Regelmaessiges, transparentes Reporting an den "
    "Kunden anbieten.":
        "Turn findings from R&D Feedback into concrete improvement measures and present them to the "
        "customer as a reduction argument. Offer regular, transparent reporting to the customer.",
    "5) Vertragliche Grundlage klären": "5) Clarify the Contractual Basis",
    "Pruefen, ob der Faktor vertraglich fixiert ist oder einseitig vom Kunden festgelegt wird, "
    "und ob eine Review-/Anpassungsklausel existiert oder nachverhandelt werden kann.":
        "Check whether the factor is contractually fixed or set unilaterally by the customer, and "
        "whether a review/adjustment clause exists or can be renegotiated.",
    "Laufende Kassenbetrachtung: Ist-Kosten eines Monats stammen ueberwiegend von "
    "FRUEHER verkauften Fahrzeugen, der Umsatz desselben Monats aus AKTUELLEN "
    "Lieferungen - kein exakter Kohorten-Vergleich (siehe lifetime_view fuer die "
    "kohortenscharfe Gegenprobe aus der IFRS-Hochrechnung). Stueckzahl-/Umsatzdaten "
    "koennen aktuell unter einem anderen Buchungskreis-Code importiert sein als die "
    "Schadenfaelle - siehe sales_buchungskreis_filter / /warranty/sales-units/overview.":
        "Current cash-basis view: a given month's actual cost stems mostly from vehicles sold "
        "EARLIER, while that month's revenue comes from CURRENT deliveries - not an exact cohort "
        "comparison (see lifetime_view for the cohort-accurate cross-check from the IFRS "
        "projection). Unit sales/revenue data may currently be imported under a different company "
        "code than the claims - see sales_buchungskreis_filter / /warranty/sales-units/overview.",
}


def _t(lang, de_text):
    """G-72: liefert die englische Entsprechung fuer lang='en', sonst den
    deutschen Originaltext unveraendert. Nur Strings in _EXPORT_EN werden
    uebersetzt (bisher nur 'kunde-argument') - ein fehlender Eintrag gibt
    einfach den deutschen Text zurueck (kein Fehler, kein Datenverlust)."""
    if lang != "en":
        return de_text
    return _EXPORT_EN.get(de_text, de_text)


def _fmt_num(v, decimals=0):
    if v is None:
        return "-"
    try:
        v = float(v)
    except (TypeError, ValueError):
        return str(v)
    if decimals == 0 and v == int(v):
        return f"{int(v):,}".replace(",", ".")
    s = f"{v:,.{decimals}f}"
    # US -> DE Tausender-/Dezimaltrennzeichen
    s = s.replace(",", "§").replace(".", ",").replace("§", ".")
    return s


def _fmt_pct(v):
    if v is None:
        return "-"
    return f"{v:.1f} %".replace(".", ",")


def _today_de():
    return date.today().strftime("%d.%m.%Y")


# ---------------------------------------------------------------------------
# Schritt 1: Rohdaten (aus warranty_extractor) -> generische "Sections"
#
# Eine Section ist eines von:
#   {"kind": "kpis",  "title": str, "items": [(label, value_str), ...]}
#   {"kind": "table", "title": str, "headers": [str,...], "rows": [[..],...]}
#   {"kind": "text",  "title": str, "text": str}
# ---------------------------------------------------------------------------

def _kpis_section(title, items):
    return {"kind": "kpis", "title": title, "items": items}


def _table_section(title, headers, rows):
    return {"kind": "table", "title": title, "headers": headers, "rows": rows}


def _text_section(title, text):
    return {"kind": "text", "title": title, "text": text}


def _primary_cohort_table_rows(cohorts):
    """Kohorten-Detailzeilen der PRIMAEREN Methode - G-64: das kann je
    Buchungskreis entweder die empirische Survival-Analyse (sobald
    Stueckzahl-Daten vorliegen) oder die Weibull-Naeherung sein; beide
    liefern dasselbe Feld 'reporting_fraction_at_maturity' (siehe
    _cohort_results_survival()/_cohort_results_weibull() in
    warranty_extractor.py)."""
    return [[
        c.get("cohort_sale_month"), c.get("development_month"),
        _fmt_num(c.get("reported_to_date_native")),
        f"{c.get('reporting_fraction_at_maturity'):.4f}".replace(".", ",") if c.get("reporting_fraction_at_maturity") is not None else "-",
        _fmt_num(c.get("estimated_ultimate_native")),
        _fmt_num(c.get("reserve_native")),
    ] for c in cohorts]


_PRIMARY_COHORT_HEADERS = ["Verkaufskohorte", "Reifegrad (Mon.)", "Gemeldet bis heute",
                            "Melde-/Ausfallquote F(t)", "Ultimate", "Rückstellung"]


def _cl_cohort_table_rows(cohorts):
    return [[
        c.get("cohort_sale_month"), c.get("development_month"),
        _fmt_num(c.get("reported_to_date_native")),
        f"{c.get('development_factor_to_ultimate'):.4f}".replace(".", ",") if c.get("development_factor_to_ultimate") is not None else "-",
        _fmt_num(c.get("estimated_ultimate_native")),
        _fmt_num(c.get("reserve_native")),
    ] for c in cohorts]


_CL_COHORT_HEADERS = ["Verkaufskohorte", "Reifegrad (Mon.)", "Gemeldet bis heute",
                       "CDF -> Ultimate", "Ultimate", "Rückstellung"]


_RESERVE_METHOD_SETTING_LABEL = {
    "auto": "Automatisch (empfiehlt sich - wählt je nach Datenlage)",
    "weibull": "Weibull-Näherung (manuell festgelegt)",
    "survival": "Survival-Analyse (manuell festgelegt)",
    "chain_ladder": "Chain-Ladder (manuell festgelegt)",
}


def _primary_method_kpi_items(total, currency):
    """G-64: die primaere Methode ist je Buchungskreis entweder die echte
    Survival-Analyse (sobald Stueckzahl-/Exposure-Daten importiert wurden)
    oder (sonst) die Weibull-Naeherung - siehe method/method_label/
    method_params in total (von _ifrs_calc_for_scope() in
    warranty_extractor.py). Baut die passenden Diagnose-Kennzahlen je
    tatsaechlich verwendeter Methode.

    G-66 (2026-10-21): zeigt zusaetzlich die (ggf. manuell uebersteuerte)
    Methodenwahl selbst (method_selection) - inkl. Hinweis, falls eine
    erzwungene Survival-Analyse mangels Exposure-Daten auf die Weibull-
    Naeherung zurueckgefallen ist."""
    method = total.get("method")
    mp = total.get("method_params") or {}
    sel = total.get("method_selection") or {}
    pref = sel.get("preference") or "auto"
    items = [
        ("Methodenwahl (Einstellung)", _RESERVE_METHOD_SETTING_LABEL.get(pref, pref)),
        ("Primäre Methode (tatsächlich verwendet)", total.get("method_label") or "-"),
        ("Gemeldeter Schaden bis heute", f"{_fmt_num(total.get('total_reported_native'))} {currency}"),
        ("Geschätzter Endschaden (Ultimate)", f"{_fmt_num(total.get('total_estimated_ultimate_native'))} {currency}"),
        ("Rückstellung (primäre Methode - maßgeblich)", f"{_fmt_num(total.get('total_reserve_native'))} {currency}"),
        ("Rückstellung (primäre Methode, EUR)", f"{_fmt_num(total.get('total_reserve_eur'), 2)} EUR"),
    ]
    if sel.get("fallback_note"):
        items.append(("Hinweis zur Methodenwahl", sel["fallback_note"]))
    if method == "survival":
        items.extend([
            ("Kohorten mit importierter Stückzahl", "-" if mp.get("n_cohorts_with_exposure") is None else str(mp["n_cohorts_with_exposure"])),
            ("Verkaufte Einheiten (Summe, Exposure)", _fmt_num(mp.get("total_exposure_units"))),
            ("Rückfallkurve verwendet (unreife Teilmenge)", "Ja" if mp.get("used_fallback_curve") else "Nein"),
        ])
    elif method == "chain_ladder":
        # G-67: Chain-Ladder als primaere Methode - die Entwicklungsfaktoren
        # sind identisch mit der stets mitgefuehrten Chain-Ladder-Vergleichs-
        # rechnung weiter unten (dort als eigene Tabelle ausgewiesen).
        items.append(("Hinweis", "Entwicklungsfaktoren (Age-to-Age) siehe Tabelle "
                                   "\"Chain-Ladder-Vergleich - Entwicklungsfaktoren\" weiter unten - "
                                   "identisch, da Chain-Ladder hier sowohl primäre Methode als auch "
                                   "Vergleichsrechnung ist."))
    else:
        items.extend([
            ("Weibull-Formparameter β (Beta)", "-" if mp.get("beta") is None else f"{mp['beta']:.4f}".replace(".", ",")),
            ("Weibull-Skalenparameter η (Eta, Monate)", "-" if mp.get("eta") is None else f"{mp['eta']:.2f}".replace(".", ",")),
            ("Güte des Kurven-Fits (R²)", "-" if mp.get("r_squared") is None else f"{mp['r_squared']:.4f}".replace(".", ",")),
            ("Stützpunkte des Fits", "-" if mp.get("n_fit_points") is None else str(mp["n_fit_points"])),
            ("Rückfallparameter verwendet (unreife Teilmenge)", "Ja" if mp.get("used_fallback_params") else "Nein"),
        ])
    return items


def _ifrs_entity_sections(code, entity):
    """Vollstaendige, nachvollziehbare Section-Folge fuer EINEN
    Buchungskreis: primaere Methode (Survival-Analyse, sobald Stueckzahl-
    Daten vorliegen, sonst Weibull-Naeherung - siehe G-64) + Chain-Ladder
    (Vergleichsrechnung), je mit Aera-Aufteilung und vollstaendigem
    Kohorten-Detail."""
    secs = []
    currency = entity.get("native_currency")
    total = entity.get("total") or {}
    cl = entity.get("chain_ladder_comparison") or {}
    cl_total = cl.get("total") or {}
    method_label = total.get("method_label") or "Primäre Methode"

    heading = f"Buchungskreis {code} - {entity.get('kunde_label') or code} ({entity.get('land') or '-'}, {currency})"

    kpi_items = _primary_method_kpi_items(total, currency)
    kpi_items.extend([
        ("Vergleich: Rückstellung Chain-Ladder", f"{_fmt_num(cl_total.get('total_reserve_native'))} {currency}"),
        ("FX-Kurs -> EUR", f"{entity.get('fx_rate_to_eur')}"),
        ("FX-Kurs-Hinweis", entity.get("fx_rate_note") or "-"),
        ("Gewährleistungsdauer (dieser Buchungskreis)", f"{entity.get('warranty_period_months')} Monate"),
        ("Kilometerlimit (dieser Buchungskreis)",
         f"{_fmt_num(entity.get('warranty_km_limit'))} km" if entity.get("warranty_km_limit") is not None else "kein Limit"),
        ("Vereinbarung / Notiz", entity.get("warranty_terms_note") or "-"),
        ("Ausgeschlossene Fälle (Kilometerlimit überschritten)", _fmt_num(entity.get("rows_excluded_km_limit"))),
    ])
    secs.append(_kpis_section(heading, kpi_items))

    by_era = entity.get("by_era") or {}
    if by_era:
        era_rows = [[
            era, _fmt_num(c.get("total_reported_native")),
            _fmt_num(c.get("total_estimated_ultimate_native")),
            _fmt_num(c.get("total_reserve_native")),
            _fmt_pct(c.get("share_of_total_reserve_native_pct")),
            _fmt_num(c.get("total_reserve_eur"), 2),
        ] for era, c in sorted(by_era.items())]
        secs.append(_table_section(
            f"{code}: {method_label} - Aufteilung nach Hersteller-Ära (Schaeffler/CATENSYS)",
            ["Ära", "Gemeldet", "Ultimate", "Rückstellung", "Anteil", "Rückstellung (EUR)"],
            era_rows))

    cohorts = total.get("cohorts") or []
    if cohorts:
        secs.append(_table_section(f"{code}: {method_label} - Kohorten-Detail (Gesamtrechnung)",
                                    _PRIMARY_COHORT_HEADERS, _primary_cohort_table_rows(cohorts)))
    for era, c in sorted(by_era.items()):
        era_cohorts = c.get("cohorts") or []
        if era_cohorts:
            secs.append(_table_section(f"{code}: {method_label} - Kohorten-Detail (Ära {era})",
                                        _PRIMARY_COHORT_HEADERS, _primary_cohort_table_rows(era_cohorts)))

    # Chain-Ladder-Vergleichsrechnung - vollstaendig mitgefuehrt fuer die
    # Nachvollziehbarkeit (zwei unabhaengige Methoden auf denselben Daten).
    dev_factors = cl_total.get("development_factors") or {}
    if dev_factors:
        rows = [[k, f"{v:.4f}".replace(".", ",")] for k, v in sorted(dev_factors.items(), key=lambda kv: int(kv[0]))]
        secs.append(_table_section(f"{code}: Chain-Ladder-Vergleich - Entwicklungsfaktoren (Age-to-Age)",
                                    ["Entwicklungsmonat n -> n+1", "Faktor"], rows))
    cl_cohorts = cl_total.get("cohorts") or []
    if cl_cohorts:
        secs.append(_table_section(f"{code}: Chain-Ladder-Vergleich - Kohorten-Detail (Gesamtrechnung)",
                                    _CL_COHORT_HEADERS, _cl_cohort_table_rows(cl_cohorts)))
    cl_by_era = cl.get("by_era") or {}
    if cl_by_era:
        era_rows = [[
            era, _fmt_num(c.get("total_reported_native")),
            _fmt_num(c.get("total_estimated_ultimate_native")),
            _fmt_num(c.get("total_reserve_native")),
            _fmt_pct(c.get("share_of_total_reserve_native_pct")),
        ] for era, c in sorted(cl_by_era.items())]
        secs.append(_table_section(f"{code}: Chain-Ladder-Vergleich - Aufteilung nach Hersteller-Ära",
                                    ["Ära", "Gemeldet", "Ultimate", "Rückstellung", "Anteil"], era_rows))

    return secs


def _ifrs_sections(data, lang="de"):
    sections = []
    if data.get("error"):
        return [_text_section("Hinweis", data["error"])], {}

    meta = {
        "Methode": data.get("method"),
        "Berechnungsstichtag": data.get("as_of"),
        "Gewährleistungsdauer (globaler Rückfallwert)": f"{data.get('warranty_period_months')} Monate - "
            "je Buchungskreis individuell überschreibbar, siehe Abschnitt je Buchungskreis unten",
        "Anzahl Buchungskreise": (data.get("group_total_eur") or {}).get("n_buchungskreise"),
        "Exposure-/Stückzahldaten verfügbar": "Ja" if data.get("exposure_data_available") else "Nein (siehe Hinweis unten)",
    }

    group = data.get("group_total_eur") or {}
    sections.append(_kpis_section("Konzern-Summe (konsolidiert in EUR, über alle Buchungskreise)", [
        ("Gemeldeter Schaden bis heute (EUR)", f"{_fmt_num(group.get('total_reported_eur'), 2)} EUR"),
        ("Geschätzter Endschaden (Ultimate, EUR)", f"{_fmt_num(group.get('total_estimated_ultimate_eur'), 2)} EUR"),
        ("Rückstellung primäre Methode (EUR, maßgeblich)", f"{_fmt_num(group.get('total_reserve_eur'), 2)} EUR"),
        ("Rückstellung Chain-Ladder-Vergleich (EUR)", f"{_fmt_num(group.get('chain_ladder_total_reserve_eur'), 2)} EUR"),
        ("Anzahl Buchungskreise", str(group.get("n_buchungskreise") or 0)),
    ]))

    by_bk = data.get("by_buchungskreis") or {}
    if by_bk:
        _method_de = {"survival": "Survival-Analyse (Stückzahl)", "weibull_approx": "Weibull-Näherung",
                      "chain_ladder": "Chain-Ladder"}
        overview_rows = [[
            code, ent.get("kunde_label") or code, ent.get("land") or "-", ent.get("native_currency"),
            _RESERVE_METHOD_SETTING_LABEL.get(ent.get("reserve_method_setting") or "auto", "Automatisch"),
            _method_de.get((ent.get("total") or {}).get("method"), (ent.get("total") or {}).get("method") or "-"),
            _fmt_num((ent.get("total") or {}).get("total_reserve_native")),
            _fmt_num((ent.get("total") or {}).get("total_reserve_eur"), 2),
        ] for code, ent in sorted(by_bk.items())]
        sections.append(_table_section(
            "Übersicht je Buchungskreis (Detail je Einheit folgt unten)",
            ["Buchungskreis", "Kunde", "Land", "Währung", "Methodenwahl (Einstellung)", "Primäre Methode (verwendet)",
             "Rückstellung (Landesw.)", "Rückstellung (EUR)"],
            overview_rows))

    for code, entity in sorted(by_bk.items()):
        sections.extend(_ifrs_entity_sections(code, entity))

    if data.get("disclaimer"):
        sections.append(_text_section("Hinweis / Disclaimer", data["disclaimer"]))

    return sections, meta


def _rd_feedback_sections(data, lang="de"):
    sections = []
    top_defs = [
        ("top_part_categories", "Bauteilkategorie"),
        ("top_cause_part_names", "Ursachen-Bauteil (Rohbezeichnung)"),
        ("top_phenomenon_codes", "Fehlerbild (Phenomenon)"),
        ("top_main_work_codes", "Arbeitscode"),
        ("top_engine_types", "Motortyp"),
        ("top_vehicle_names", "Fahrzeugmodell"),
    ]
    for key, label in top_defs:
        rows = data.get(key) or []
        if not rows:
            continue
        table_rows = [[
            r.get("key") or "-", _fmt_num(r.get("claims")), _fmt_num(r.get("cost_native")),
            _fmt_num(r.get("avg_months_of_use"), 1), _fmt_num(r.get("avg_mileage")),
        ] for r in rows]
        sections.append(_table_section(
            f"Top {label}",
            [label, "Fälle", "Kosten (Landeswährung)", "Ø Nutzungsdauer (Mon.)", "Ø Laufleistung (km)"],
            table_rows))

    dtc_rows = data.get("dtc_by_part_category") or []
    if dtc_rows:
        rows = [[r.get("part_category") or "-", r.get("dtc") or "-", _fmt_num(r.get("claims"))] for r in dtc_rows]
        sections.append(_table_section("DTC-Fehlercode je Bauteilkategorie", ["Bauteilkategorie", "DTC", "Fälle"], rows))

    trend_rows = data.get("claims_trend_by_period") or []
    if trend_rows:
        rows = [[r.get("period") or "-", _fmt_num(r.get("claims"))] for r in trend_rows]
        sections.append(_table_section("Fallzahl-Entwicklung je Reparaturmonat", ["Periode (Reparatur)", "Fälle"], rows))

    return sections, {}


def _sales_argument_sections(data, lang="de"):
    sections = []
    era_rows = data.get("by_manufacturer_era") or []
    if era_rows:
        rows = [[
            r.get("manufacturer_era") or "-", _fmt_num(r.get("claims")), _fmt_pct(r.get("share_of_claims_pct")),
            _fmt_num(r.get("cost_native")), _fmt_pct(r.get("share_of_cost_native_pct")),
            _fmt_num(r.get("avg_months_of_use"), 1), _fmt_num(r.get("avg_mileage")),
        ] for r in era_rows]
        sections.append(_table_section(
            "Nach Hersteller-Ära (Schaeffler/CATENSYS)",
            ["Ära", "Fälle", "Anteil Fälle", "Kosten (Landesw.)", "Anteil Kosten", "Ø Nutzungsdauer (Mon.)", "Ø Laufleistung (km)"],
            rows))

    dtc_rows = data.get("dtc_corroboration_by_part_category") or []
    if dtc_rows:
        rows = [[
            r.get("part_category") or "-", _fmt_num(r.get("claims")), _fmt_num(r.get("claims_with_timing_dtc")),
            _fmt_pct(r.get("share_with_timing_dtc_pct")),
        ] for r in dtc_rows]
        sections.append(_table_section("DTC-Korrelation je Bauteilkategorie", ["Bauteilkategorie", "Fälle", "davon mit Timing-DTC", "Anteil"], rows))

    bucket_order = ["< 12 Monate", "12-24 Monate", "24-36 Monate", "36-60 Monate", "> 60 Monate", "unbekannt"]
    by_bucket = {r.get("bucket"): r.get("claims") for r in (data.get("failure_timing_distribution") or [])}
    rows = [[b, _fmt_num(by_bucket[b])] for b in bucket_order if b in by_bucket]
    if rows:
        sections.append(_table_section("Ausfallzeitpunkt-Verteilung (Nutzungsdauer bis Reparatur)", ["Nutzungsdauer", "Fälle"], rows))

    if data.get("note"):
        sections.append(_text_section("Hinweis", data["note"]))

    return sections, {}


# G-71 (2026-10-21, Nutzer-Wunsch): Export fuer "Kunde-Argument" - technischer
# Faktor (Pauschalabzug des Kunden bei laufenden Zahlungen) vs. tatsaechliche
# Gewaehrleistungskosten, siehe get_kunde_argument() in warranty_extractor.py.
_KUNDE_ARGUMENT_STRATEGY_POINTS = [
    ("1) Eigene Datenbasis als Verhandlungsgrundlage nutzen",
     "Diese Auswertung regelmaessig (monatlich/quartalsweise) aktualisieren und dem Kunden als "
     "eigenstaendige, nachvollziehbare Kostenquote vorlegen - Verhandlung mit Fakten statt mit dem "
     "vom Kunden pauschal vorgegebenen Wert. Die Lebenszeit-Kostenquote aus der IFRS-Hochrechnung "
     "als zusaetzlichen, methodisch strengeren Beleg heranziehen."),
    ("2) Nicht zurechenbare Fälle herausrechnen",
     "DTC-Korrelation und Ausfallzeitpunkt-Verteilung (Reiter Sales-Argument) zeigen, welcher "
     "Anteil der Reklamationen tatsaechlich produktbedingt ist. Pruefen, ob der Faktor pauschal "
     "auch auf Schaeffler-Aera-Altfaelle angewendet wird, fuer die ggf. keine Haftungsuebernahme "
     "vorliegt."),
    ("3) Faktor an die tatsächliche Quote koppeln statt pauschal fixieren",
     "Z.B. gleitender 12-Monats-Durchschnitt der Ist-Kostenquote statt starrem Pauschalwert, mit "
     "vierteljaehrlicher Review-Klausel. Schrittweise Reduktion statt Komplettabschaffung "
     "vorschlagen."),
    ("4) Produktverbesserung als Gegenleistung anbieten",
     "Erkenntnisse aus R+D-Feedback in konkrete Verbesserungsmassnahmen ueberfuehren und dem "
     "Kunden als Reduktionsargument vorlegen. Regelmaessiges, transparentes Reporting an den "
     "Kunden anbieten."),
    ("5) Vertragliche Grundlage klären",
     "Pruefen, ob der Faktor vertraglich fixiert ist oder einseitig vom Kunden festgelegt wird, "
     "und ob eine Review-/Anpassungsklausel existiert oder nachverhandelt werden kann."),
]


def _kunde_argument_sections(data, lang="de"):
    sections = []
    currency = data.get("native_currency") or ""
    pct = data.get("deduction_pct")
    s = data.get("summary") or {}
    lv = data.get("lifetime_view")
    t = lambda de: _t(lang, de)

    kpi_items = [
        (t("Buchungskreis (Schadenfälle)"), data.get("buchungskreis") or "-"),
        (t("Technischer Faktor (Einstellung)"),
         f"{_fmt_num(pct, 1)} %" + (" " + t("(Standardwert, noch nicht gepflegt)") if data.get("deduction_pct_is_default") else "")),
        (t("Notiz zum Faktor"), data.get("deduction_note") or "-"),
        (t("Zeitraum (mit Umsatzdaten)"), f"{s.get('period_from') or '-'} {t('bis')} {s.get('period_to') or '-'} "
                                        f"({s.get('months_with_revenue') or 0} {t('Monat(e)')})"),
        (t("Umsatz gesamt"), f"{_fmt_num(s.get('total_revenue_native'))} {currency}"),
        (t("Ist-Kosten gesamt"), f"{_fmt_num(s.get('total_actual_cost_native'))} {currency}"),
        (t("Ist-Kostenquote"), _fmt_pct(s.get("actual_cost_ratio_pct"))),
        (t("Einbehalt durch Kunde (laut Faktor)"), f"{_fmt_num(s.get('total_deducted_native'))} {currency}"),
        (t("Differenz (Einbehalt − Ist-Kosten)"), f"{_fmt_num(s.get('total_diff_native'))} {currency}"),
    ]
    if lv:
        kpi_items.extend([
            (t("Lebenszeit-Kostenquote (IFRS-Hochrechnung, strengere Gegenprobe)"), _fmt_pct(lv.get("lifetime_cost_ratio_pct"))),
            (t("davon zugrundeliegende Methode"), lv.get("method") or "-"),
        ])
    sections.append(_kpis_section(t("Zusammenfassung"), kpi_items))

    monthly_rows = [[
        r.get("month"), f"{_fmt_num(r.get('revenue_native'))} {currency}", _fmt_num(r.get("claims")),
        f"{_fmt_num(r.get('actual_cost_native'))} {currency}", _fmt_pct(r.get("actual_cost_ratio_pct")),
        f"{_fmt_num(r.get('deducted_amount_native'))} {currency}" if r.get("deducted_amount_native") is not None else "-",
        f"{_fmt_num(r.get('diff_native'))} {currency}" if r.get("diff_native") is not None else "-",
    ] for r in (data.get("monthly") or [])]
    if monthly_rows:
        sections.append(_table_section(
            t("Monatliche Übersicht"),
            [t("Monat"), t("Umsatz"), t("Fälle"), t("Ist-Kosten"), t("Ist-Quote"), t("Einbehalt (Faktor)"), t("Differenz")],
            monthly_rows))

    yearly_rows = [[
        r.get("year"), f"{_fmt_num(r.get('revenue_native'))} {currency}", _fmt_num(r.get("claims")),
        f"{_fmt_num(r.get('actual_cost_native'))} {currency}", _fmt_pct(r.get("actual_cost_ratio_pct")),
        f"{_fmt_num(r.get('deducted_amount_native'))} {currency}" if r.get("deducted_amount_native") is not None else "-",
        f"{_fmt_num(r.get('diff_native'))} {currency}" if r.get("diff_native") is not None else "-",
    ] for r in (data.get("yearly") or [])]
    if yearly_rows:
        sections.append(_table_section(
            t("Jährliche Übersicht"),
            [t("Jahr"), t("Umsatz"), t("Fälle"), t("Ist-Kosten"), t("Ist-Quote"), t("Einbehalt (Faktor)"), t("Differenz")],
            yearly_rows))

    for sub_title, sub_text in _KUNDE_ARGUMENT_STRATEGY_POINTS:
        sections.append(_text_section(t("Strategie: ") + t(sub_title), t(sub_text)))

    if data.get("note"):
        sections.append(_text_section(t("Hinweis zur Methodik"), t(data["note"])))

    return sections, {}


_SECTION_BUILDERS = {
    "ifrs-provision": _ifrs_sections,
    "rd-feedback": _rd_feedback_sections,
    "sales-argument": _sales_argument_sections,
    "kunde-argument": _kunde_argument_sections,
}

_DATA_FETCHERS = {
    "ifrs-provision": lambda conn, **kw: _warranty.get_ifrs_provision(
        conn, as_of=kw.get("as_of") or None, buchungskreis=kw.get("buchungskreis") or None),
    "rd-feedback": lambda conn, **kw: _warranty.get_rd_feedback(conn, limit_top=kw.get("limit_top") or 20),
    "sales-argument": lambda conn, **kw: _warranty.get_sales_argument(conn),
    "kunde-argument": lambda conn, **kw: _warranty.get_kunde_argument(
        conn, buchungskreis=kw.get("buchungskreis") or None),
}


# ---------------------------------------------------------------------------
# Schritt 2a: Sections -> .xlsx (openpyxl)
# ---------------------------------------------------------------------------

def _xlsx_from_sections(title, sections, meta):
    wb = Workbook()
    ws = wb.active
    ws.title = "Übersicht"

    navy = Font(color="FFFFFF", bold=True, size=14)
    head_fill = PatternFill("solid", fgColor=NAVY_HEX)
    sub_fill = PatternFill("solid", fgColor="F5F0FF")
    bold = Font(bold=True)
    thin = Border(bottom=Side(style="thin", color=LINE_HEX))

    row = 1
    ws.cell(row, 1, "YCONN · Gewährleistung").font = Font(bold=True, size=11, color=MUTED_HEX)
    row += 1
    c = ws.cell(row, 1, title)
    c.font = navy
    c.fill = head_fill
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
    row += 1
    ws.cell(row, 1, f"Erstellt: {_today_de()}").font = Font(italic=True, color=MUTED_HEX, size=9)
    row += 2

    if meta:
        ws.cell(row, 1, "Kernparameter").font = bold
        row += 1
        for k, v in meta.items():
            ws.cell(row, 1, k)
            ws.cell(row, 2, str(v))
            row += 1
        row += 1

    for sec in sections:
        ws.cell(row, 1, sec["title"]).font = Font(bold=True, size=12, color=TEAL_HEX)
        row += 1
        if sec["kind"] == "kpis":
            for label, value in sec["items"]:
                ws.cell(row, 1, label).font = bold
                ws.cell(row, 2, value)
                row += 1
        elif sec["kind"] == "text":
            ws.cell(row, 1, sec["text"]).alignment = Alignment(wrap_text=True, vertical="top")
            ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=6)
            ws.row_dimensions[row].height = 60
            row += 1
        elif sec["kind"] == "table":
            for col_idx, h in enumerate(sec["headers"], start=1):
                hc = ws.cell(row, col_idx, h)
                hc.font = Font(bold=True, color="FFFFFF")
                hc.fill = PatternFill("solid", fgColor=TEAL_HEX)
                hc.border = thin
            row += 1
            for r in sec["rows"]:
                for col_idx, val in enumerate(r, start=1):
                    ws.cell(row, col_idx, val).border = thin
                row += 1
        row += 1

    # Spaltenbreiten grob automatisch
    widths = {}
    for col in ws.columns:
        letter = None
        max_len = 8
        for cell in col:
            if cell.value is None or cell.__class__.__name__ == "MergedCell":
                continue
            letter = letter or get_column_letter(cell.column)
            max_len = max(max_len, len(str(cell.value)))
        if letter:
            widths[letter] = min(max_len + 2, 48)
    for letter, w in widths.items():
        ws.column_dimensions[letter].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Schritt 2b: Sections -> .docx (python-docx)
# ---------------------------------------------------------------------------

def _docx_set_cell_shading(cell, hex_color):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.makeelement(qn("w:shd"), {qn("w:val"): "clear", qn("w:color"): "auto", qn("w:fill"): hex_color})
    tc_pr.append(shd)


def _docx_from_sections(title, sections, meta):
    doc = Document()
    for section in doc.sections:
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

    p = doc.add_paragraph("YCONN · Gewährleistung")
    p.runs[0].font.size = Pt(9)
    p.runs[0].font.color.rgb = RGBColor.from_string(MUTED_HEX)

    h = doc.add_heading(title, level=1)
    for run in h.runs:
        run.font.color.rgb = RGBColor.from_string(NAVY_HEX)

    p = doc.add_paragraph(f"Erstellt: {_today_de()}")
    p.runs[0].italic = True
    p.runs[0].font.size = Pt(9)
    p.runs[0].font.color.rgb = RGBColor.from_string(MUTED_HEX)

    if meta:
        doc.add_heading("Kernparameter", level=2)
        tbl = doc.add_table(rows=0, cols=2)
        tbl.style = "Light Grid Accent 1"
        for k, v in meta.items():
            row_cells = tbl.add_row().cells
            row_cells[0].text = str(k)
            row_cells[0].paragraphs[0].runs[0].bold = True
            row_cells[1].text = str(v)

    for sec in sections:
        doc.add_heading(sec["title"], level=2)
        if sec["kind"] == "kpis":
            tbl = doc.add_table(rows=0, cols=2)
            tbl.style = "Light Grid Accent 1"
            for label, value in sec["items"]:
                row_cells = tbl.add_row().cells
                row_cells[0].text = label
                row_cells[0].paragraphs[0].runs[0].bold = True
                row_cells[1].text = value
        elif sec["kind"] == "text":
            doc.add_paragraph(sec["text"])
        elif sec["kind"] == "table":
            headers = sec["headers"]
            tbl = doc.add_table(rows=1, cols=len(headers))
            tbl.style = "Light Grid Accent 1"
            tbl.alignment = WD_TABLE_ALIGNMENT.LEFT
            for i, h_ in enumerate(headers):
                cell = tbl.rows[0].cells[i]
                cell.text = h_
                cell.paragraphs[0].runs[0].bold = True
                cell.paragraphs[0].runs[0].font.color.rgb = RGBColor.from_string("FFFFFF")
                _docx_set_cell_shading(cell, TEAL_HEX)
            for r in sec["rows"]:
                cells = tbl.add_row().cells
                for i, val in enumerate(r):
                    cells[i].text = "" if val is None else str(val)
        doc.add_paragraph()

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Schritt 2c: Sections -> .pdf (reportlab)
# ---------------------------------------------------------------------------

def _pdf_from_sections(title, sections, meta):
    buf = io.BytesIO()
    docpdf = SimpleDocTemplate(
        buf, pagesize=A4,
        leftMargin=1.8 * cm, rightMargin=1.8 * cm, topMargin=1.8 * cm, bottomMargin=1.8 * cm,
        title=title,
    )
    styles = getSampleStyleSheet()
    style_small = ParagraphStyle("small", parent=styles["Normal"], fontSize=8, textColor=colors.HexColor("#" + MUTED_HEX))
    style_title = ParagraphStyle("title", parent=styles["Heading1"], textColor=colors.HexColor("#" + NAVY_HEX))
    style_h2 = ParagraphStyle("h2", parent=styles["Heading2"], textColor=colors.HexColor("#" + TEAL_HEX), spaceBefore=12)
    style_body = ParagraphStyle("body", parent=styles["Normal"], fontSize=9, leading=13)

    story = [
        Paragraph("YCONN · Gewährleistung", style_small),
        Paragraph(title, style_title),
        Paragraph(f"Erstellt: {_today_de()}", style_small),
        Spacer(1, 10),
    ]

    if meta:
        story.append(Paragraph("Kernparameter", style_h2))
        data = [[Paragraph(f"<b>{k}</b>", style_body), Paragraph(str(v), style_body)] for k, v in meta.items()]
        t = Table(data, colWidths=[6 * cm, 10 * cm])
        t.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#" + LINE_HEX)),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 3),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
        ]))
        story.append(t)
        story.append(Spacer(1, 8))

    for sec in sections:
        story.append(Paragraph(sec["title"], style_h2))
        if sec["kind"] == "kpis":
            data = [[Paragraph(f"<b>{label}</b>", style_body), Paragraph(str(value), style_body)]
                    for label, value in sec["items"]]
            t = Table(data, colWidths=[8 * cm, 8 * cm])
            t.setStyle(TableStyle([
                ("GRID", (0, 0), (-1, -1), 0.5, colors.HexColor("#" + LINE_HEX)),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ]))
            story.append(t)
        elif sec["kind"] == "text":
            story.append(Paragraph(sec["text"], style_body))
        elif sec["kind"] == "table":
            headers = [Paragraph(f"<b>{h}</b>", ParagraphStyle("th", parent=style_body, textColor=colors.white, fontSize=8)) for h in sec["headers"]]
            data = [headers]
            for r in sec["rows"]:
                data.append([Paragraph("" if v is None else str(v), ParagraphStyle("td", parent=style_body, fontSize=8)) for v in r])
            n_cols = len(sec["headers"])
            avail_w = (A4[0] - 3.6 * cm)
            col_w = avail_w / n_cols
            t = Table(data, colWidths=[col_w] * n_cols, repeatRows=1)
            t.setStyle(TableStyle([
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#" + TEAL_HEX)),
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#" + LINE_HEX)),
                ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#FAF5FF")]),
                ("TOPPADDING", (0, 0), (-1, -1), 3),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]))
            story.append(t)
        story.append(Spacer(1, 10))

    docpdf.build(story)
    return buf.getvalue()


# ---------------------------------------------------------------------------
# Öffentliche Schnittstelle
# ---------------------------------------------------------------------------

_MIME_TYPES = {
    "xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    "docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    "pdf": "application/pdf",
}


def build_export(report, fmt, conn, lang="de", **kwargs):
    """Baut den Export für einen der vier Gewährleistungs-Berichte.

    report: "ifrs-provision" | "rd-feedback" | "sales-argument" | "kunde-argument"
    fmt:    "xlsx" | "docx" | "pdf"
    conn:   offene sqlite3-Connection (siehe warranty_extractor.get_connection())
    lang:   "de" (Default) | "en" - G-72: Sprache des Exports, folgt dem
            EN/DE-Schalter des Cockpits (siehe i18n.js). Bisher nur fuer
            "kunde-argument" vollstaendig bilingual, siehe _EXPORT_EN oben;
            die anderen drei Berichte bleiben unveraendert deutsch.
    kwargs: zusaetzliche Parameter, die an die Datenfunktion durchgereicht
            werden (z.B. as_of= für ifrs-provision, limit_top= für rd-feedback)

    Rueckgabe: (bytes_content, filename, mime_type)
    """
    if report not in _SECTION_BUILDERS:
        raise ValueError(f"Unbekannter Bericht: {report}")
    if fmt not in _MIME_TYPES:
        raise ValueError(f"Unbekanntes Format: {fmt}")

    data = _DATA_FETCHERS[report](conn, **kwargs)
    sections, meta = _SECTION_BUILDERS[report](data, lang)
    title = _t(lang, _REPORT_TITLES[report])

    if fmt == "xlsx":
        content = _xlsx_from_sections(title, sections, meta)
    elif fmt == "docx":
        content = _docx_from_sections(title, sections, meta)
    else:
        content = _pdf_from_sections(title, sections, meta)

    stamp = datetime.now().strftime("%Y%m%d")
    filename = f"Gewaehrleistung_{report}_{stamp}.{fmt}"
    return content, filename, _MIME_TYPES[fmt]
