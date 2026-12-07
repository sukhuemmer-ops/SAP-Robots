"""
Konkrete SAP-Handler.
=====================
Pro SAP-Methode/-Transaktion ein Handler. Bekommt ``(task, payload)`` und gibt
einen Log-String zurueck. Verbindungs- und Passwortdaten kommen aus dem
Secret-Resolver (siehe ``secrets.py``).

Outputs (Excel-Reports etc.) landen unter dem Pfad aus ``REPORT_OUT_DIR``
(Default: ``./reports`` neben dem Worker). Pfad ist konfigurierbar per
Umgebungsvariable.
"""
from __future__ import annotations

import logging
import os
from datetime import datetime, date as _date
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Callable, Dict, Tuple

from sap_secrets import build_sap_rfc_params, build_sap_gui_params
import sap_db

log = logging.getLogger("worker.handlers")

REPORT_OUT_DIR = Path(os.getenv("REPORT_OUT_DIR", Path(__file__).resolve().parent / "reports"))
REPORT_OUT_DIR.mkdir(parents=True, exist_ok=True)


# ---------------------------------------------------------------------------
# Datums-Parser - tolerant gegen mehrere Formate und Encoding-Artefakte
# ---------------------------------------------------------------------------
def parse_date(value, default_today: bool = True):
    """
    Akzeptiert YYYYMMDD, YYYY-MM-DD, DD.MM.YYYY, DD/MM/YYYY, YYYY/MM/DD,
    'today'/'heute'/leer (-> heute), 'eom' (-> Monatsende).
    Entfernt URL-Encoding-Reste und Whitespace.
    """
    from datetime import date as _date, timedelta

    if value is None or value == "":
        if default_today:
            return datetime.now().date()
        raise ValueError("Datum fehlt.")

    s = str(value).strip()
    # Spezialwerte
    if s.lower() in ("today", "heute"):
        return datetime.now().date()
    if s.lower() in ("eom", "monatsende"):
        today = datetime.now().date()
        next_month = today.replace(day=28) + timedelta(days=4)
        return next_month - timedelta(days=next_month.day)

    # Encoding-Artefakte raeumen: %-Zeichen entfernen, dann nur Ziffern und Trenner behalten
    cleaned = s.replace("%", "")
    for fmt in ("%Y%m%d", "%Y-%m-%d", "%d.%m.%Y", "%d/%m/%Y", "%Y/%m/%d", "%Y.%m.%d"):
        try:
            return datetime.strptime(cleaned, fmt).date()
        except ValueError:
            continue

    # Letzte Notbremse: nur Ziffern uebrig lassen und als YYYYMMDD versuchen
    digits = "".join(c for c in cleaned if c.isdigit())
    if len(digits) == 8:
        try:
            return datetime.strptime(digits, "%Y%m%d").date()
        except ValueError:
            pass

    raise ValueError(
        f"Datum '{value}' nicht erkannt. Akzeptiert werden z. B. "
        "20260520, 2026-05-20, 20.05.2026, 'today' oder 'eom'."
    )


# ---------------------------------------------------------------------------
# Verbindungs-Helfer
# ---------------------------------------------------------------------------
def _rfc_connection():
    from pyrfc import Connection  # type: ignore  # pip install pyrfc
    params = build_sap_rfc_params("SAP")
    log.info("Oeffne RFC-Verbindung zu %s / Mandant %s als %s",
             params.get("ashost") or params.get("mshost"),
             params.get("client"), params.get("user"))
    return Connection(**params)


def _get_sapgui_from_rot():
    """
    Liest das SAP-GUI-Scripting-Objekt direkt aus der Windows Running Object Table (ROT).

    Hintergrund: Python's win32com.client.GetObject("SAPGUI") scheitert mit
    MK_E_SYNTAX (-2147221020), weil MkParseDisplayName() "SAPGUI" nicht als
    gueltigen OLE-Moniker erkennt. VBA's GetObject sucht hingegen direkt in der ROT.
    Dieses Verhalten bildet die Funktion nach.

    Voraussetzung: SAP GUI laeuft und Scripting ist aktiviert
    (SAP GUI Options → Accessibility & Scripting → Scripting).
    """
    import pythoncom           # type: ignore
    import win32com.client as wc  # type: ignore

    # COM muss pro Thread initialisiert werden (Flask-Worker-Threads rufen dies
    # aus einem anderen Thread auf als der Haupt-Thread).
    # CoInitialize() ist idempotent falls schon initialisiert (gibt S_FALSE zurueck).
    try:
        pythoncom.CoInitialize()
    except Exception:
        pass  # Bereits initialisiert oder anderer Apartment-Typ - ignorieren

    ctx    = pythoncom.CreateBindCtx(0)
    rot    = pythoncom.GetRunningObjectTable()
    enum_mk = rot.EnumRunning()

    while True:
        monikers = enum_mk.Next(1)
        if not monikers:
            break
        mk = monikers[0]
        try:
            name = mk.GetDisplayName(ctx, None)
            if name == "SAPGUI":
                obj = rot.GetObject(mk)
                return wc.Dispatch(obj.QueryInterface(pythoncom.IID_IDispatch))
        except Exception:
            continue

    raise RuntimeError(
        "SAP GUI nicht in der ROT gefunden. Bitte sicherstellen:\n"
        "  1. SAP GUI ist geoeffnet und eingeloggt.\n"
        "  2. SAP GUI Scripting ist aktiviert: Customizing → Accessibility & Scripting → Scripting → Enable.\n"
        "  3. Der Bridge-Prozess laeuft auf demselben Windows-Desktop wie SAP GUI."
    )


def _start_sapgui_if_needed(wait_sec: int = 12) -> None:
    """
    Startet saplogon.exe falls SAP GUI nicht in der ROT registriert ist.
    Wartet bis zu wait_sec Sekunden auf die ROT-Registrierung.
    """
    import time as _t
    try:
        _get_sapgui_from_rot()
        return  # SAP GUI laeuft bereits
    except RuntimeError:
        pass

    import subprocess
    sapgui_candidates = [
        r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe",
        r"C:\Program Files\SAP\FrontEnd\SAPgui\saplogon.exe",
        r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplgpad.exe",
        r"C:\Program Files\SAP\FrontEnd\SAPgui\saplgpad.exe",
    ]
    started = False
    for path in sapgui_candidates:
        if os.path.exists(path):
            log.info("Starte SAP GUI: %s", path)
            subprocess.Popen([path])
            started = True
            break

    if not started:
        log.warning("saplogon.exe nicht gefunden – bitte SAP GUI manuell starten")
        return

    # Auf ROT-Registrierung warten
    for i in range(wait_sec):
        _t.sleep(1)
        try:
            _get_sapgui_from_rot()
            log.info("SAP GUI nach %ds in ROT registriert", i + 1)
            return
        except RuntimeError:
            pass
    log.warning("SAP GUI nach %ds noch nicht in ROT – fahre fort", wait_sec)


def _find_saplogon_entry_for_host(ashost: str) -> str:
    """
    Liest SAPUILandscape.xml (inkl. aller <Include>-Dateien) und sucht einen
    Eintrag der zum gegebenen ashost passt. Gibt Eintragnamen zurück, '' wenn keiner.
    """
    import xml.etree.ElementTree as ET

    seen_paths: set = set()

    def _collect_files(start: str) -> list:
        """Folgt rekursiv allen <Include url="file:///..."> Verweisen."""
        result = []
        queue = [start]
        while queue:
            p = os.path.normpath(queue.pop(0))
            if p in seen_paths or not os.path.isfile(p):
                continue
            seen_paths.add(p)
            result.append(p)
            try:
                root = ET.parse(p).getroot()
                for inc in root.iter("Include"):
                    url = inc.get("url", "")
                    if url.startswith("file:///"):
                        queue.append(url[8:].replace("/", os.sep))
            except Exception:
                pass
        return result

    seed_paths: list[str] = [
        os.path.expandvars(r"%APPDATA%\SAP\Common\SAPUILandscape.xml"),
        os.path.expandvars(r"%APPDATA%\SAP\Common\SAPUILandscapeGlobal.xml"),
    ]
    try:
        sysdrive = os.environ.get("SYSTEMDRIVE", "C:")
        users_dir = os.path.join(sysdrive, "Users")
        if os.path.isdir(users_dir):
            for uname in os.listdir(users_dir):
                base = os.path.join(users_dir, uname, r"AppData\Roaming\SAP\Common")
                seed_paths += [os.path.join(base, "SAPUILandscape.xml"),
                               os.path.join(base, "SAPUILandscapeGlobal.xml")]
    except Exception:
        pass

    all_files: list[str] = []
    for s in seed_paths:
        all_files += _collect_files(s)

    for path in all_files:
        try:
            root = ET.parse(path).getroot()
            for svc in root.iter():
                name = svc.get("name", "")
                if not name:
                    continue
                raw = (svc.get("server", "") or svc.get("applicationserver", "")
                       or svc.get("host", ""))
                host_part = raw.split(":")[0].strip()
                if host_part and (ashost in host_part or host_part in ashost):
                    log.info("SAPUILandscape: Eintrag '%s' für %s in %s", name, ashost, path)
                    return name
        except Exception as _e:
            log.debug("SAPUILandscape parse error (%s): %s", path, _e)

    log.warning("SAPUILandscape: kein Eintrag für %s – nutze konfigurierten Namen", ashost)
    return ""


def _handle_multiple_logon_popup(session) -> bool:
    """
    App-Regel G-8: SAP Mehrfachanmeldungs-Dialog automatisch mit Option 2 bestätigen.

    Exakt nach dem funktionierenden VBS-Muster implementiert:

        session.findById("wnd[1]/usr/radMULTI_LOGON_OPT2").select
        session.findById("wnd[1]/usr/radMULTI_LOGON_OPT2").setFocus
        session.findById("wnd[1]/tbar[0]/btn[0]").press   ' 1. Mal
        session.findById("wnd[1]/tbar[0]/btn[0]").press   ' 2. Mal (wichtig!)

    Wichtig:
    - Kein Titel-Check (wnd1.text gibt unter win32com oft leeren String)
    - setFocus() nach select() ist zwingend (sonst ignoriert SAP die Auswahl)
    - btn[0].press() wird ZWEIMAL aufgerufen (SAP-Eigenheit bei diesem Dialog)
    - Gilt für Login (neu geöffnete Session) UND laufende Sessions (XD02 etc.)

    Gibt True zurück wenn wnd[1] vorhanden war und behandelt wurde.
    """
    import time as _t
    # WICHTIG: findById("wnd[1]", False) funktioniert in Python/win32com NICHT
    # zuverlässig – der False-Parameter hat in Python-COM andere Semantik als in VBS.
    # Deshalb: try/except um findById("wnd[1]") OHNE zweiten Parameter.
    try:
        wnd1 = session.findById("wnd[1]")
    except Exception:
        return False   # wnd[1] existiert nicht – kein Popup

    try:
        title = str(wnd1.text or "(n/a)")
    except Exception:
        title = "(n/a)"
    log.info("SAP Popup wnd[1] erkannt: '%s' – behandle als Mehrfachanmeldungs-Dialog (G-8)", title)

    # ── 1. Radio-Button Option 2: select() + setFocus() ───────────────────
    # Exakt wie im funktionierenden VBS-Muster: select DANN setFocus
    try:
        _radio = session.findById("wnd[1]/usr/radMULTI_LOGON_OPT2")
        _radio.select()
        _radio.setFocus()
        log.info("Mehrfachanmeldung: radMULTI_LOGON_OPT2 selektiert + Fokus")
    except Exception as _re:
        log.warning("Mehrfachanmeldung: Radio nicht gefunden (%s) – fahre mit OK fort", _re)

    _t.sleep(0.3)

    # ── 2. OK-Button ZWEIMAL drücken ──────────────────────────────────────
    # VBS-Muster drückt btn[0] zweimal – SAP-Eigenheit bei diesem Dialog
    try:
        _btn = session.findById("wnd[1]/tbar[0]/btn[0]")
        _btn.press()
        _t.sleep(0.3)
        _btn.press()
        _t.sleep(0.6)
        log.info("Mehrfachanmeldung: btn[0] 2× gedrückt – Dialog geschlossen")
        return True
    except Exception as _be:
        log.warning("Mehrfachanmeldung: OK-Button fehlgeschlagen (%s) – versuche Enter", _be)

    # ── 3. Letzter Ausweg: Enter auf wnd[1] ───────────────────────────────
    try:
        wnd1.sendVKey(0)
        _t.sleep(0.6)
        log.info("Mehrfachanmeldung: sendVKey(0) Fallback")
        return True
    except Exception as _ve:
        log.error("Mehrfachanmeldung: Alle Versuche fehlgeschlagen: %s", _ve)

    return False


def _gui_session(creds=None):
    """
    Oeffnet eine NEUE SAP-GUI-Scripting-Session via SAP Logon (OpenConnection).
    Benoetigt einen gueltigen SAP_GUI_CONNECTION-Eintragsnamen in .env.

    Wenn creds 'user' UND 'password' enthaelt, wird der Vault-Resolver komplett
    uebersprungen - so kann SAP_USER/SAP_PASSWORD in .env leer bleiben.
    """
    import win32com.client as wc  # type: ignore  # pip install pywin32
    if creds and creds.get("user") and creds.get("password"):
        # Vollstaendige Override - kein Vault-Lookup noetig
        cfg = {
            "connection": creds.get("connection") or os.getenv("SAP_GUI_CONNECTION", "") or os.getenv("SAP_GUI_CONNECTION_PRD", ""),
            "user":       creds["user"],
            "password":   creds["password"],
            "client":     creds.get("client") or os.getenv("SAP_CLIENT", ""),
            "lang":       creds.get("lang") or os.getenv("SAP_LANG", "DE"),
        }
        log.info("GUI-Session mit Cockpit-User '%s' (Mandant %s)", cfg["user"], cfg["client"])
    else:
        # Fallback: aus .env / Vault
        cfg = build_sap_gui_params()
        if creds:
            # Partial-Override (nur Mandant/Sprache)
            if creds.get("client"): cfg["client"] = creds["client"]
            if creds.get("lang"):   cfg["lang"]   = creds["lang"]
    sap_gui_auto = _get_sapgui_from_rot()
    application  = sap_gui_auto.GetScriptingEngine

    # OpenConnection – bei "not found" Eintrag auto-erkennen aus SAPUILandscape.xml
    def _open_conn(name: str):
        try:
            return application.OpenConnection(name, True)
        except Exception as _oc_e:
            if "connection entry not found" in str(_oc_e).lower():
                # Aus creds den Ziel-Host ableiten (für Landscape-Suche)
                _ashost = (creds or {}).get("ashost", "")
                if not _ashost:
                    # Aus dem Verbindungsnamen ableiten über _ASHOST_TO_GUI_CONN
                    for h, n in _ASHOST_TO_GUI_CONN.items():
                        if n == name:
                            _ashost = h
                            break
                detected = _find_saplogon_entry_for_host(_ashost) if _ashost else ""
                if detected and detected != name:
                    log.info("OpenConnection Fallback: '%s' → '%s'", name, detected)
                    return application.OpenConnection(detected, True)
            raise

    import time as _t
    connection = _open_conn(cfg["connection"])
    session = connection.Children(0)

    # Prüfen ob Login-Maske aktiv ist (try/except statt findById(..., False)
    # da der False-Parameter in Python/win32com nicht zuverlässig funktioniert)
    _on_login_screen = False
    try:
        session.findById("wnd[0]/usr/txtRSYST-BNAME")
        _on_login_screen = True
    except Exception:
        pass

    if _on_login_screen:
        # Exakt nach VBS-Muster: BNAME, BCODE, LANGU + setFocus + caretPosition
        try:
            session.findById("wnd[0]/usr/txtRSYST-MANDT").text = cfg["client"]
        except Exception:
            pass   # Mandant kann bereits vorbelegt sein
        session.findById("wnd[0]/usr/txtRSYST-BNAME").text = cfg["user"]
        session.findById("wnd[0]/usr/pwdRSYST-BCODE").text = cfg["password"]
        _langu_fld = session.findById("wnd[0]/usr/txtRSYST-LANGU")
        _langu_fld.text = cfg["lang"]
        _langu_fld.setFocus()
        try:
            _langu_fld.caretPosition = 2
        except Exception:
            pass
        session.findById("wnd[0]").sendVKey(0)

        # App-Regel G-8: Mehrfachanmeldungs-Dialog nach Login behandeln.
        # VBS-Muster: sendVKey 0 → sofort radMULTI_LOGON_OPT2.select+setFocus → btn[0].press × 2
        # Python: nach sendVKey kurz warten (Verbindungslatenz), dann 3 Versuche mit Abstand.
        _t.sleep(0.5)
        if not _handle_multiple_logon_popup(session):
            _t.sleep(0.8)
            if not _handle_multiple_logon_popup(session):
                _t.sleep(1.2)
                _handle_multiple_logon_popup(session)

    return connection, session


def _get_gui_session(creds=None, target_ashost: str = ""):
    """
    Haengt sich an eine LAUFENDE SAP-GUI-Session (ROT-Ansatz, kein SAP Logon).
    Respektiert G-5: bevorzugt Session auf ``target_ashost``, faellt auf eine
    beliebige freie Session zurueck wenn keine IP-/Hostname-Uebereinstimmung.

    Rueckgabe: (connection, session, should_close=False)
    should_close ist immer False – wir oeffnen KEINE neue Verbindung.

    WICHTIG: SAP GUI muss manuell geoeffnet und eingeloggt sein.
    OpenConnection (SAP Logon) wird bewusst nicht verwendet – der Verbindungsname
    in .env stimmt moeglicherweise nicht mit SAP Logon ueberein.
    """
    sap_gui = _get_sapgui_from_rot()
    app     = sap_gui.GetScriptingEngine

    def _host_matches(sess, target: str) -> bool:
        """Prueft ob die Session zum gewuenschten SAP-Server gehoert."""
        if not target:
            return True
        try:
            app_server = str(sess.info.applicationServer or "")
            # Vergleich: IP in Hostname, Hostname in IP, oder direkte Gleichheit
            return (target in app_server) or (app_server in target)
        except Exception:
            return True   # Info nicht lesbar → nicht ausschliessen

    # Alle verfuegbaren Sessions einsammeln
    all_sessions: list[tuple] = []     # (conn, sess, server_str)
    busy_sessions: list[str]  = []     # Diagnose: belegte Sessions
    try:
        n_conn = app.Children.Count
        log.info("GUI: %d SAP-Verbindung(en) gefunden", n_conn)
        for ci in range(n_conn):
            conn   = app.Children(ci)
            n_sess = conn.Children.Count
            for si in range(n_sess):
                sess = conn.Children(si)
                is_busy = getattr(sess, "Busy", False)   # default False → nicht vorschnell ausschliessen
                try:
                    server = str(sess.info.applicationServer or "?")
                    tx     = str(sess.info.transaction or "?")
                except Exception:
                    server, tx = "?", "?"
                if is_busy:
                    busy_sessions.append(f"conn[{ci}] sess[{si}] server={server} tx={tx} BUSY")
                    log.warning("GUI: Session conn[%d]/sess[%d] ist BUSY (tx=%s, server=%s) – wird übersprungen", ci, si, tx, server)
                    continue
                log.info("GUI: Freie Session gefunden – conn[%d]/sess[%d] server=%s tx=%s", ci, si, server, tx)
                all_sessions.append((conn, sess, server))
    except Exception as e:
        raise RuntimeError(
            f"GUI: Session-Auflistung fehlgeschlagen ({e}). "
            "SAP GUI ggf. nicht geoeffnet oder Scripting nicht aktiviert."
        )

    if not all_sessions:
        detail = ""
        if busy_sessions:
            detail = f" Gefundene belegte Sessions: {'; '.join(busy_sessions)}."
        raise RuntimeError(
            "Keine freie SAP GUI Session gefunden."
            f"{detail} Bitte sicherstellen:\n"
            f"  • SAP GUI ist geoeffnet und eingeloggt{' auf ' + target_ashost if target_ashost else ''}.\n"
            "  • Kein modaler Dialog / Popup ist offen (z.B. Mehrfachanmeldung, Hinweis).\n"
            "  • Die Session befindet sich im Easy Access Menu oder einer nicht-modalen Transaktion."
        )

    # Pass 1: Session auf dem richtigen System (G-5-konform)
    for conn, sess, server in all_sessions:
        if _host_matches(sess, target_ashost):
            log.info(
                "GUI: Session gefunden – Server=%s (Ziel-ashost=%s)",
                server, target_ashost or "(beliebig)",
            )
            return conn, sess, False

    # Pass 2: Kein Host-Match → erste verfuegbare Session verwenden (Warnung)
    conn, sess, server = all_sessions[0]
    log.warning(
        "GUI: Kein Session-Match fuer ashost='%s'. "
        "Verwende erste freie Session auf '%s' (G-5 eingeschraenkt erfuellt). "
        "Bitte sicherstellen, dass SAP GUI auf dem richtigen System eingeloggt ist.",
        target_ashost, server,
    )
    return conn, sess, False


# ---------------------------------------------------------------------------
# GUI Session mit Cockpit-Credentials (neue Session, automatischer Login)
# ---------------------------------------------------------------------------

# ashost → SAP-Logon-Verbindungsname (aus .env)
_ASHOST_TO_GUI_CONN: dict[str, str] = {}

def _init_ashost_map() -> None:
    """Füllt _ASHOST_TO_GUI_CONN aus Umgebungsvariablen."""
    global _ASHOST_TO_GUI_CONN
    _ASHOST_TO_GUI_CONN = {
        "172.28.189.8":  os.getenv("SAP_GUI_CONNECTION_SEP") or os.getenv("SAP_GUI_CONNECTION", ""),
        "172.28.189.11": os.getenv("SAP_GUI_CONNECTION_SEQ") or os.getenv("SAP_GUI_CONNECTION", ""),
    }

_init_ashost_map()


def _gui_session_with_sap_auth(sap_auth: dict):
    """
    Gibt (connection, session, should_close) zurück.

    Strategie (systemsensitiv):
      1. Alle laufenden Sessions prüfen – NUR Session auf Zielsystem (ashost) verwenden
      2. Session auf falschem System ODER SAP GUI nicht offen:
         a. Credentials (passwd) vorhanden → automatisch einloggen (SAP GUI starten falls nötig)
         b. Keine Credentials → klarer Fehler mit Handlungsanweisung
    """
    import time as _t
    ashost    = sap_auth.get("ashost", "")
    user      = sap_auth.get("user", "") or sap_auth.get("sap_username", "")
    passwd    = sap_auth.get("passwd", "") or sap_auth.get("password", "")
    client    = sap_auth.get("client", "") or os.getenv("SAP_CLIENT", "600")
    lang      = sap_auth.get("lang", "DE")
    conn_hint = (sap_auth.get("conn") or "").strip()

    # Systemname für Fehlermeldungen
    sys_label = _ASHOST_TO_GUI_CONN.get(ashost, "") or ashost or "SAP"

    def _host_matches(sess) -> bool:
        """True wenn Session auf dem Zielsystem läuft."""
        if not ashost:
            return True
        try:
            app_server = str(sess.info.applicationServer or "")
            return bool(app_server) and ((ashost in app_server) or (app_server in ashost))
        except Exception:
            return True   # Info nicht lesbar → nicht ausschließen

    # ── Schritt 1: Laufende Sessions auf RICHTIGEM System suchen ──────────────
    try:
        sap_gui_obj = _get_sapgui_from_rot()
        app_obj     = sap_gui_obj.GetScriptingEngine
        n_conn      = app_obj.Children.Count
        log.info("_gui_session_with_sap_auth: %d Verbindung(en) gefunden – suche Session auf %s", n_conn, ashost or "(beliebig)")
        for ci in range(n_conn):
            conn = app_obj.Children(ci)
            for si in range(conn.Children.Count):
                sess = conn.Children(si)
                if getattr(sess, "Busy", False):
                    continue
                if _host_matches(sess):
                    try:
                        server = str(sess.info.applicationServer or "?")
                    except Exception:
                        server = "?"
                    log.info("_gui_session_with_sap_auth: ✓ passende Session conn[%d]/sess[%d] server=%s", ci, si, server)
                    return conn, sess, False
        log.info("_gui_session_with_sap_auth: keine passende Session auf %s → Auto-Login", ashost)
    except Exception as _e:
        log.info("_gui_session_with_sap_auth: SAP GUI nicht erreichbar (%s) → Auto-Login", _e)

    # ── Schritt 2a: Auto-Login wenn Credentials vorhanden ─────────────────────
    if passwd:
        conn_name = conn_hint or _ASHOST_TO_GUI_CONN.get(ashost) or os.getenv("SAP_GUI_CONNECTION", "")
        if not conn_name:
            raise RuntimeError(
                f"Kein SAP-Logon-Eintrag für {ashost!r} konfiguriert.\n"
                "Bitte in worker/.env eintragen:\n"
                f"  SAP_GUI_CONNECTION_SEQ=<Eintragsname>  (für SEQ {ashost})\n"
                f"  SAP_GUI_CONNECTION_SEP=<Eintragsname>  (für SEP)"
            )
        _start_sapgui_if_needed(wait_sec=15)
        creds = {
            "connection": conn_name,
            "ashost":     ashost,          # für OpenConnection-Fallback
            "user":       user,
            "password":   passwd,
            "client":     client,
            "lang":       lang,
        }
        log.info("Auto-Login: user=%s conn=%s client=%s ashost=%s", user, conn_name, client, ashost)
        connection, session = _gui_session(creds)
        _t.sleep(1.5)
        return connection, session, True

    # ── Schritt 2b: Keine Credentials → Fehler ────────────────────────────────
    raise RuntimeError(
        f"Keine SAP GUI Session auf {sys_label} ({ashost}) gefunden und kein Passwort angegeben.\n"
        "Lösung: Im Buchungs-Dialog das SAP-Passwort eingeben (einmalig pro Browser-Sitzung)\n"
        f"oder SAP GUI manuell öffnen und auf {sys_label} einloggen."
    )


def _hide_session_window(session) -> None:
    """
    Versteckt das SAP GUI Fenster fuer Hintergrundausfuehrung.
    Strategie (erste die funktioniert gewinnt):
      1. GuiApplication.Visible = False  (sicherste SAP-native Methode)
      2. Win32 SW_HIDE via HWND
      3. iconify() → minimiert in Taskleiste (letzter Ausweg)
    """
    import time as _t
    _t.sleep(0.3)
    hidden = False

    # Versuch 1: GuiApplication.Visible = False (sicherste Methode)
    # session -> GuiConnection (Parent) -> GuiApplication (Parent)
    try:
        app = session.Parent.Parent
        app.Visible = False
        log.info("SAP GUI Fenster versteckt via GuiApplication.Visible=False")
        hidden = True
    except Exception as e:
        log.debug("GuiApplication.Visible fehlgeschlagen: %s", e)

    # Versuch 2: Win32 SW_HIDE via HWND
    if not hidden:
        try:
            hwnd = int(session.findById("wnd[0]").Handle)
            import win32gui, win32con  # type: ignore
            win32gui.ShowWindow(hwnd, win32con.SW_HIDE)
            log.info("SAP GUI Fenster versteckt via SW_HIDE (HWND=%d)", hwnd)
            hidden = True
        except Exception as e:
            log.debug("Win32 SW_HIDE fehlgeschlagen: %s", e)

    # Versuch 3: iconify → Taskleiste
    if not hidden:
        try:
            session.findById("wnd[0]").iconify()
            log.info("SAP GUI Fenster minimiert (iconify Fallback)")
        except Exception as e:
            log.debug("iconify fehlgeschlagen: %s", e)


def _show_session_window(session) -> None:
    """
    Macht das SAP GUI Fenster nach Hintergrundausfuehrung wieder sichtbar.
    """
    # Versuch 1: GuiApplication.Visible = True
    try:
        app = session.Parent.Parent
        app.Visible = True
        log.info("SAP GUI Fenster wieder sichtbar via GuiApplication.Visible=True")
        return
    except Exception as e:
        log.debug("GuiApplication.Visible restore fehlgeschlagen: %s", e)

    # Versuch 2: Win32 SW_SHOWNOACTIVATE
    try:
        hwnd = int(session.findById("wnd[0]").Handle)
        import win32gui, win32con  # type: ignore
        win32gui.ShowWindow(hwnd, win32con.SW_SHOWNOACTIVATE)
        log.info("SAP GUI Fenster wieder sichtbar via SW_SHOWNOACTIVATE (HWND=%d)", hwnd)
        return
    except Exception as e:
        log.debug("Win32 Show fehlgeschlagen: %s", e)

    # Versuch 3: restore() oder maximize()
    try:
        session.findById("wnd[0]").restore()
        log.info("SAP GUI Fenster restore() aufgerufen")
    except Exception:
        try:
            session.findById("wnd[0]").maximize()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# SAP-System → Host-Mapping
# ---------------------------------------------------------------------------
_SAP_SYSTEM_HOSTS = {
    # Feste Fallbacks – NICHT auf SAP_ASHOST zurückfallen (das zeigt auf SEQ)
    "SEP": os.getenv("SAP_ASHOST_SEP", "172.28.189.8"),
    "SEQ": os.getenv("SAP_ASHOST_SEQ", "172.28.189.11"),
    "SEE": os.getenv("SAP_ASHOST_SEE", "172.28.189.14"),
}
_SAP_SYSTEM_SYSNR = {
    # Feste Fallbacks – NICHT auf SAP_SYSNR zurückfallen (das zeigt auf 05 = SEQ)
    "SEP": os.getenv("SAP_SYSNR_SEP", "06"),
    "SEQ": os.getenv("SAP_SYSNR_SEQ", "05"),
    "SEE": os.getenv("SAP_SYSNR_SEE", "06"),
}
# Optionale Per-System-User/Passwort-Overrides (SAP_USER_SEQ etc. in .env)
_SAP_SYSTEM_USERS = {
    "SEP": os.getenv("SAP_USER_SEP", ""),
    "SEQ": os.getenv("SAP_USER_SEQ", ""),
    "SEE": os.getenv("SAP_USER_SEE", ""),
}
_SAP_SYSTEM_PASSWDS = {
    "SEP": os.getenv("SAP_PASSWORD_SEP", ""),
    "SEQ": os.getenv("SAP_PASSWORD_SEQ", ""),
    "SEE": os.getenv("SAP_PASSWORD_SEE", ""),
}

def _resolve_host(sap_auth: dict | None, env_params: dict) -> str:
    """Mappt sap_system (SEP/SEQ/SEE) auf den korrekten Host.
    sap_system hat Vorrang vor ashost aus der Session (Session kann veralteten Host haben).
    """
    auth = sap_auth or {}
    sys_id = auth.get("sap_system", "").upper()
    if sys_id in _SAP_SYSTEM_HOSTS:
        return _SAP_SYSTEM_HOSTS[sys_id]
    if auth.get("ashost"):
        return auth["ashost"]
    return env_params.get("ashost") or os.getenv("SAP_ASHOST", "172.28.189.8")

def _resolve_sysnr(sap_auth: dict | None, env_params: dict) -> str:
    """Mappt sap_system (SEP/SEQ/SEE) auf die korrekte Systemnummer.
    sap_system hat Vorrang vor sysnr aus der Session.
    """
    auth = sap_auth or {}
    sys_id = auth.get("sap_system", "").upper()
    if sys_id in _SAP_SYSTEM_SYSNR:
        return _SAP_SYSTEM_SYSNR[sys_id]
    if auth.get("sysnr"):
        return auth["sysnr"]
    return env_params.get("sysnr") or os.getenv("SAP_SYSNR", "06")

def _resolve_user(sap_auth: dict | None, env_params: dict) -> str:
    """Gibt den SAP-User zurück: sap_auth.user/sap_username > SAP_USER_<SYS> > SAP_USER."""
    auth = sap_auth or {}
    # Akzeptiert 'user' (pyrfc) oder 'sap_username' (Cockpit-Session)
    if auth.get("user"):
        return auth["user"]
    if auth.get("sap_username"):
        return auth["sap_username"]
    sys_id = auth.get("sap_system", "").upper()
    if sys_id:
        override = os.getenv(f"SAP_USER_{sys_id}", "") or _SAP_SYSTEM_USERS.get(sys_id, "")
        if override:
            return override
    return env_params.get("user") or os.getenv("SAP_USER", "")

def _resolve_passwd(sap_auth: dict | None, env_params: dict) -> str:
    """Gibt das SAP-Passwort zurück: sap_auth > SAP_PASSWORD_<SYS> (dynamisch) > SAP_PASSWORD."""
    auth = sap_auth or {}
    if auth.get("passwd"):
        return auth["passwd"]
    sys_id = auth.get("sap_system", "").upper()
    if sys_id:
        # Immer dynamisch lesen – kein Modul-Reimport nötig nach .env-Änderung
        override = os.getenv(f"SAP_PASSWORD_{sys_id}", "") or _SAP_SYSTEM_PASSWDS.get(sys_id, "")
        if override:
            return override
    return env_params.get("passwd") or os.getenv("SAP_PASSWORD", "")

# ---------------------------------------------------------------------------
# AP / BAPI -- FI-Beleg buchen
# ---------------------------------------------------------------------------
def _rfc_connection_with_auth(sap_auth: dict | None = None, config=None):
    """
    Baut RFC-Verbindung auf. Wenn ``sap_auth`` aus dem Payload kommt (Cockpit-Login),
    werden diese Werte bevorzugt – andernfalls Fallback auf .env / Vault.
    sap_system (SEP/SEQ/SEE) wird per _resolve_host() auf den korrekten Host gemappt.
    """
    from pyrfc import Connection  # type: ignore
    env_params = build_sap_rfc_params("SAP")
    ashost = _resolve_host(sap_auth, env_params)
    sysnr  = _resolve_sysnr(sap_auth, env_params)
    user   = _resolve_user(sap_auth, env_params)
    passwd = _resolve_passwd(sap_auth, env_params)
    sys_id = (sap_auth or {}).get("sap_system", "").upper()
    if sap_auth and sap_auth.get("user"):
        source = "Cockpit"
    elif sys_id and os.getenv(f"SAP_PASSWORD_{sys_id}"):
        source = f"SAP_{sys_id}_Override"
    else:
        source = ".env"
    log.info("RFC-Auth-Auflösung: user=%s passwd=%s sys=%s source=%s",
             user, "***" if passwd else "(leer)", sys_id or "default", source)
    params = {
        "ashost": ashost,
        "sysnr":  sysnr,
        "client": (sap_auth or {}).get("client") or env_params.get("client") or os.getenv("SAP_CLIENT"),
        "user":   user,
        "passwd": passwd,
        "lang":   (sap_auth or {}).get("lang") or env_params.get("lang") or os.getenv("SAP_LANG", "DE"),
    }
    log.info("RFC-Verbindung mit %s-Credentials: %s@%s Mdt.%s",
             source, params["user"], params["ashost"], params["client"])
    try:
        return Connection(config=config, **params) if config else Connection(**params)
    except Exception as _rfcp_exc:
        _rfcp_str = str(_rfcp_exc)
        if "RFC_NO_AUTHORITY" in _rfcp_str and "RFCPING" in _rfcp_str:
            # Benutzer authentifiziert, aber kein S_RFC fuer RFCPING.
            # Strategie A (SAP Note 2019384): USE_PING_ON_OPEN=0 als Connection-Parameter.
            # Strategie B (Fallback): benannte Destination aus sapnwrfc.ini verwenden –
            #   dort ist USE_PING_ON_OPEN=0 eingetragen; funktioniert auch in aelteren SDK-Versionen.
            # Zuerst Strategie A versuchen, dann B.
            params_a = dict(params, use_ping_on_open="0")
            try:
                log.info(
                    "RFCPING-Fallback A (use_ping_on_open=0): %s@%s",
                    params["user"], params["ashost"],
                )
                return Connection(config=config, **params_a) if config else Connection(**params_a)
            except Exception as _a_exc:
                if "RFC_NO_AUTHORITY" not in str(_a_exc) or "RFCPING" not in str(_a_exc):
                    raise
            # Strategie B: sapnwrfc.ini-Destination (USE_PING_ON_OPEN=0 in INI-Datei)
            _dest_map = {"SEP": "SEP_NP", "SEQ": "SEQ_NP", "SEE": "SEE_NP"}
            _dest = _dest_map.get(sys_id or "SEP", "SEP_NP")
            params_b = {
                "dest":   _dest,
                "user":   params["user"],
                "passwd": params["passwd"],
                "client": params["client"],
                "lang":   params["lang"],
            }
            log.info(
                "RFCPING-Fallback B (sapnwrfc.ini dest=%s): %s Mdt.%s",
                _dest, params["user"], params["client"],
            )
            try:
                return Connection(config=config, **params_b) if config else Connection(**params_b)
            except Exception as _b_exc:
                if "RFC_NO_AUTHORITY" in str(_b_exc) and "RFCPING" in str(_b_exc):
                    # RFC_NO_AUTHORITY und RFCPING im Text behalten damit uebergeordnete
                    # Handler (bapi_acc_document_post etc.) den Fallback erkennen koennen.
                    raise RuntimeError(
                        f"RFC_NO_AUTHORITY fuer RFCPING: Benutzer '{params['user']}' "
                        f"hat keine S_RFC-Berechtigung. "
                        f"Loesung 1: SAP BASIS S_RFC ACTVT=16 RFC_TYPE=FUGR RFC_NAME=RFC1. "
                        f"Loesung 2: SAP_USER/SAP_PASSWORD in .env mit Service-Account aktualisieren."
                    ) from _b_exc
                raise
        raise


def _rfc_connection_service_account(sap_auth: dict | None = None, config=None):
    """
    Fallback-Verbindung mit Service-Account aus .env.
    Verwendet per-System-Override (SAP_USER_SEQ / SAP_PASSWORD_SEQ etc.) wenn gesetzt,
    andernfalls globalen SAP_USER / SAP_PASSWORD.
    Leitet sys_id automatisch aus ashost ab wenn nicht explizit gesetzt.
    """
    from pyrfc import Connection  # type: ignore
    env_params = build_sap_rfc_params("SAP")
    sys_id = (sap_auth or {}).get("sap_system", "").upper()

    # Auto-Detect sys_id aus ashost wenn nicht explizit gesetzt
    # (passiert wenn Frontend sap_system nicht mitschickt)
    if not sys_id:
        ashost = _resolve_host(sap_auth, env_params)
        for _sid in ("SEP", "SEQ", "SEE"):
            if os.getenv(f"SAP_ASHOST_{_sid}") == ashost:
                sys_id = _sid
                log.info("Service-Account: sys_id auto-detected '%s' aus ashost %s", sys_id, ashost)
                break

    # Per-System Service-Account bevorzugen (z.B. SAP_USER_SEP=RFC_COFACE + SAP_PASSWORD_SEP=...)
    # Immer dynamisch aus os.getenv lesen – kein Bridge-Restart nach .env-Änderung nötig
    svc_user   = (os.getenv(f"SAP_USER_{sys_id}") or _SAP_SYSTEM_USERS.get(sys_id) or
                  env_params.get("user") or os.getenv("SAP_USER", "RFC_COFACE"))
    svc_passwd = (os.getenv(f"SAP_PASSWORD_{sys_id}") or _SAP_SYSTEM_PASSWDS.get(sys_id) or
                  env_params.get("passwd") or os.getenv("SAP_PASSWORD", ""))
    params = {
        "ashost": _resolve_host(sap_auth, env_params),
        "sysnr":  _resolve_sysnr(sap_auth, env_params),
        "client": (sap_auth or {}).get("client") or env_params.get("client") or os.getenv("SAP_CLIENT"),
        "user":   svc_user,
        "passwd": svc_passwd,
        "lang":   (sap_auth or {}).get("lang") or env_params.get("lang") or os.getenv("SAP_LANG", "DE"),
    }
    # Diagnose: Passwort-Quelle + ersten 3 Zeichen anzeigen (für SAP-Passwort-Debugging)
    _pw_src = ("env:SAP_PASSWORD_" + sys_id if os.getenv(f"SAP_PASSWORD_{sys_id}")
               else ("cached_dict" if _SAP_SYSTEM_PASSWDS.get(sys_id) else "global:SAP_PASSWORD"))
    _pw_preview = (svc_passwd[:3] + "***") if len(svc_passwd) > 3 else "***"
    log.info("RFC-Verbindung Service-Account (RFCPING-Fallback): %s@%s Mdt.%s  [sys=%s pw-src=%s pw=%s]",
             params["user"], params["ashost"], params["client"], sys_id or "?", _pw_src, _pw_preview)
    return Connection(config=config, **params) if config else Connection(**params)


def bapi_acc_document_post(task: dict, payload: dict) -> str:
    sap_auth = payload.get("_sap_auth") or payload.get("_sap_conn")

    # Geplante Buchungen (Scheduler): use_service_account=True -> direkt Service-Account,
    # SAP-System-Parameter (ashost/sysnr/client) kommen trotzdem aus sap_auth.
    use_service_acct = bool((sap_auth or {}).get("use_service_account"))

    if use_service_acct:
        log.info("Scheduler-Buchung: verwende Service-Account aus .env, System aus sap_auth.")
        conn = _rfc_connection_service_account(sap_auth)
    else:
        # Interaktive Buchung: zuerst Benutzer-Credentials versuchen.
        # Falls RFCPING-Berechtigung fehlt (RFC_NO_AUTHORITY auf RFCPING),
        # Fallback auf Service-Account aus .env (RFC_COFACE / SAP_USER).
        try:
            conn = _rfc_connection_with_auth(sap_auth)
        except Exception as _conn_exc:
            _exc_str = str(_conn_exc)
            if "RFC_NO_AUTHORITY" in _exc_str and "RFCPING" in _exc_str:
                sys_id    = (sap_auth or {}).get("sap_system", "").upper() or "SAP"
                user_disp = (sap_auth or {}).get("user") or (sap_auth or {}).get("sap_username", "?")
                log.warning(
                    "BAPI-Post: %s hat keine S_RFC fuer RFCPING auf %s → Fallback Service-Account.",
                    user_disp, sys_id,
                )
                conn = _rfc_connection_service_account(sap_auth)
            else:
                raise
    try:
        # Payload-Schluessel tolerant: akzeptiert Gross- und Kleinschreibung
        def _get(key):
            return payload.get(key) or payload.get(key.lower()) or payload.get(key.upper()) or {}

        doc_header   = _get("DOCUMENTHEADER") or _get("header")
        account_gl   = _get("ACCOUNTGL")      or _get("accountgl")      or []
        account_ap   = _get("ACCOUNTPAYABLE") or _get("accountpayable") or []
        account_ar   = _get("ACCOUNTRECEIVABLE") or _get("accountreceivable") or []
        account_tax  = _get("ACCOUNTTAX")     or _get("accounttax")     or []
        account_asset= _get("ACCOUNTASSET")   or _get("accountasset")   or []
        curr_amount  = _get("CURRENCYAMOUNT") or _get("currencyamount") or []

        # Betragsfelder normalisieren -> pyrfc erwartet float, nicht int
        # JSON-Parser liefert 2270 als int, 2270.33 als float – beides auf float casten
        _amount_fields = ("AMT_DOCCUR", "AMT_BASE", "AMT_DOCCUR2", "AMT_DOCCUR3",
                          "AMT_DOCCUR4", "AMT_DOCCUR5")
        for item in (curr_amount if isinstance(curr_amount, list) else []):
            for f in _amount_fields:
                if f in item and item[f] is not None:
                    try:
                        item[f] = float(item[f])
                    except (TypeError, ValueError):
                        pass
            # CURR_TYPE='00' (Belegwährung) muss gesetzt sein, sonst ignoriert SAP die Beträge
            if isinstance(item, dict) and not item.get('CURR_TYPE'):
                item['CURR_TYPE'] = '00'

        # ACCOUNTTAX vorbereiten (P-10: RESY Vorsteuer V1/V4; India tax_by_item FF/818)
        # TAX_BASE_AMOUNT / TAX_AMOUNT / COUNTRY / TAX_RATE / AMT_DOCCUR nicht (RFC_INVALID_PARAMETER).
        # Steuerbeträge laufen über CURRENCYAMOUNT (jeweils ein Eintrag pro ACCOUNTTAX-Item, CURR_TYPE='00').
        # GL_ACCOUNT + ACCT_KEY: nur bei tax_by_item (z.B. 0439 India T001-XMWST='X').
        _TAX_BAPI_FIELDS = {"ITEMNO_ACC", "TAX_CODE", "GL_ACCOUNT", "ACCT_KEY", "ITEMNO_TAX"}
        bapi_account_tax = []
        for item in (account_tax if isinstance(account_tax, list) else []):
            bapi_account_tax.append({k: v for k, v in item.items() if k in _TAX_BAPI_FIELDS})
        if bapi_account_tax:
            log.info("BAPI_ACC_DOCUMENT_POST: ACCOUNTTAX %d Eintraege (RESY P-10): %s",
                     len(bapi_account_tax),
                     ", ".join(f"{t.get('TAX_CODE','?')} Basis={item.get('TAX_BASE_AMOUNT',0):.2f} Steuer={item.get('TAX_AMOUNT',0):.2f}"
                               for t, item in zip(bapi_account_tax, account_tax)))

        # USERNAME in DOCUMENTHEADER: von SAP auf diesem System als Pflichtfeld gefordert.
        # Falls nicht bereits im Payload → aus sap_auth befüllen.
        if not doc_header.get("USERNAME"):
            _sap_user = (
                (sap_auth or {}).get("sap_username")
                or (sap_auth or {}).get("user")
                or ""
            )
            if _sap_user:
                doc_header["USERNAME"] = _sap_user.upper()

        # Datumsfelder normalisieren -> pyrfc erwartet YYYYMMDD (ohne Trennzeichen)
        for date_field in ("DOC_DATE", "PSTNG_DATE", "BASELINE_DATE"):
            raw = doc_header.get(date_field)
            if raw:
                try:
                    d = parse_date(raw, default_today=False)
                    doc_header[date_field] = d.strftime("%Y%m%d")
                except Exception:
                    pass  # unveraendert weitergeben - SAP gibt dann klare Fehlermeldung

        # GL_ACCOUNT: Regel G-9 — immer 10-stellig zero-padded an SAP übergeben.
        # Gilt für ACCOUNTGL, ACCOUNTTAX und ACCOUNTRECEIVABLE gleichermassen.
        for _lst in (account_gl, account_tax, account_ar):
            for _itm in (_lst if isinstance(_lst, list) else []):
                raw_gl = _itm.get("GL_ACCOUNT")
                if raw_gl is not None:
                    _itm["GL_ACCOUNT"] = str(raw_gl).strip().zfill(10)

        # BLINE_DATE in ACCOUNTPAYABLE: pyrfc erwartet datetime.date-Objekt (DATUM-Typ),
        # keinen String — separate Konvertierung notwendig.
        for ap_item in (account_ap if isinstance(account_ap, list) else []):
            raw = ap_item.get("BLINE_DATE")
            if raw and not isinstance(raw, _date):
                try:
                    ap_item["BLINE_DATE"] = parse_date(raw, default_today=False)
                except Exception:
                    pass

        # Trading Partner (Intercompany) -- Feld TRADE_ID in BAPIACGL09 (je GL-Position).
        # Akzeptiert aus dem Payload: "TRADE_ID", "trading_partner", "TRADING_PARTNER".
        # TRADING_PART im DOCUMENTHEADER existiert auf diesem System nicht (RFC_INVALID_PARAMETER).
        trading_partner = (
            payload.get("TRADE_ID")
            or payload.get("trade_id")
            or payload.get("trading_partner")
            or payload.get("TRADING_PARTNER")
        )
        # Falls das Cockpit TRADE_ID direkt in den ACCOUNTGL-Items mitschickt,
        # vorhandene Werte beibehalten – nur fehlende ergaenzen.
        if trading_partner:
            trading_partner = str(trading_partner).strip()
            for item in (account_gl if isinstance(account_gl, list) else []):
                if not item.get("TRADE_ID"):
                    item["TRADE_ID"] = trading_partner
            log.info("BAPI_ACC_DOCUMENT_POST: TRADE_ID (Trading Partner) = %s", trading_partner)

        import json as _json
        log.info("BAPI_ACC_DOCUMENT_POST: BUKRS=%s BLART=%s USER=%s DOC_DATE=%s GL-Pos=%d AP-Pos=%d",
                 doc_header.get("COMP_CODE","?"),
                 doc_header.get("DOC_TYPE","?"),
                 doc_header.get("USERNAME","?"),
                 doc_header.get("DOC_DATE","?"),
                 len(account_gl) if isinstance(account_gl, list) else 0,
                 len(account_ap) if isinstance(account_ap, list) else 0)

        call_kwargs = dict(
            DOCUMENTHEADER=doc_header,
            ACCOUNTGL=account_gl,
            ACCOUNTPAYABLE=account_ap,
            ACCOUNTRECEIVABLE=account_ar,
            CURRENCYAMOUNT=curr_amount,
        )
        if bapi_account_tax:
            call_kwargs["ACCOUNTTAX"] = bapi_account_tax
        if account_asset:
            call_kwargs["ACCOUNTASSET"] = account_asset

        # Vollständigen Payload loggen für Diagnose (Beträge/Felder sichtbar)
        try:
            log.debug("BAPI_ACC_DOCUMENT_POST payload:\n%s",
                      _json.dumps(call_kwargs, indent=2, default=str))
        except Exception:
            pass

        from decimal import InvalidOperation as _DecInvOp

        # ── Pre-Check via BAPI_ACC_DOCUMENT_CHECK ─────────────────────────────
        # CHECK gibt nur RETURN zurück (keine BCD-Output-Tabellen) → wir können
        # den echten SAP-Fehlertext lesen, bevor der decimal-Bug im POST zuschlägt.
        try:
            _chk = conn.call("BAPI_ACC_DOCUMENT_CHECK", **call_kwargs)
            _chk_errs = [r for r in _chk.get("RETURN", []) if r.get("TYPE") in ("E", "A")]
            _chk_warn = [r for r in _chk.get("RETURN", []) if r.get("TYPE") == "W"]
            for r in _chk_warn:
                log.warning("CHECK [W] %s/%s: %s (Feld: %s)",
                            r.get("ID",""), r.get("NUMBER",""), r.get("MESSAGE",""), r.get("FIELD",""))
            if _chk_errs:
                for r in _chk_errs:
                    log.error("CHECK [%s] %s/%s: %s (Feld: %s)",
                              r["TYPE"], r.get("ID",""), r.get("NUMBER",""),
                              r.get("MESSAGE",""), r.get("FIELD",""))
                _detail = "; ".join(
                    f"[{r.get('ID','?')}/{r.get('NUMBER','?')}] {r.get('MESSAGE','')}"
                    for r in _chk_errs
                )
                raise RuntimeError(f"SAP-Validierungsfehler (CHECK): {_detail}")
            log.info("BAPI_ACC_DOCUMENT_CHECK: OK (keine Fehler) → starte POST.")
        except RuntimeError:
            raise  # SAP-Validierungsfehler weitergeben
        except _DecInvOp:
            # CHECK hat ebenfalls decimal-Bug → überspringen, POST versuchen
            log.warning("BAPI_ACC_DOCUMENT_CHECK: decimal-Bug (kein Lesefehler-Diagnose möglich) → weiter zu POST.")
        except Exception as _chk_exc:
            log.warning("BAPI_ACC_DOCUMENT_CHECK nicht verfügbar oder fehlgeschlagen: %s → weiter zu POST.", _chk_exc)

        # ── Eigentlicher POST ──────────────────────────────────────────────────
        try:
            result = conn.call("BAPI_ACC_DOCUMENT_POST", **call_kwargs)
        except _DecInvOp:
            # pyrfc-Bug: leeres BCD-Feld in der BAPI-Antwortstruktur.
            # Tritt auf wenn SAP die Buchung ablehnt (leere Output-Tabellen → leere BCD-Felder).
            # BAPI_ACC_DOCUMENT_CHECK oben hätte den echten Fehler gezeigt.
            log.error("BAPI_ACC_DOCUMENT_POST: pyrfc decimal-Bug (leere BCD-Felder in Antwort – BAPI abgelehnt).")
            try:
                conn.call("BAPI_TRANSACTION_ROLLBACK")
                log.info("BAPI_TRANSACTION_ROLLBACK ausgeführt.")
            except Exception:
                pass
            raise RuntimeError(
                "SAP-Buchung fehlgeschlagen (pyrfc decimal-Bug – RETURN nicht lesbar). "
                "Bitte CHECK-Fehler im Log prüfen. Kein Beleg angelegt."
            )

        # Alle RETURN-Meldungen loggen für Diagnose
        for r in result.get("RETURN", []):
            lvl = (logging.ERROR if r["TYPE"] in ("E","A")
                   else logging.WARNING if r["TYPE"] == "W"
                   else logging.INFO)
            log.log(lvl, "BAPI RETURN [%s] ID=%s NR=%s: %s (Feld: %s)",
                    r["TYPE"], r.get("ID",""), r.get("NUMBER",""),
                    r.get("MESSAGE",""), r.get("FIELD",""))
        errs = [r for r in result.get("RETURN", []) if r["TYPE"] in ("E", "A")]
        if errs:
            detail = "; ".join(
                f"[{r.get('ID','?')}/{r.get('NUMBER','?')}] {r['MESSAGE']}" for r in errs
            )
            raise RuntimeError(f"BAPI-Fehler: {detail}")
        conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
        obj_key = result.get("OBJ_KEY") or result.get("OBJECTKEY") or ""
        # OBJ_KEY Format (je nach SAP-Konfiguration):
        #   "2300000510VV9 2026"           → parts[0] = "2300000510VV9", parts[1] = "2026"
        #   "BKPFF 2300000498VV9 2026 ..." → parts[0] = "BKPFF",         parts[1] = "2300000498VV9"
        # BELNR = erste 10 Ziffern des ersten numerisch-startenden Tokens
        doc_nr = ""
        if obj_key:
            parts = obj_key.split()
            for token in parts:
                if token and token[0].isdigit():
                    doc_nr = token[:10]   # z.B. "2300000510"
                    break
            if not doc_nr:
                doc_nr = obj_key[:10]
        log.info("BAPI_ACC_DOCUMENT_POST OK: Beleg %s (OBJ_KEY=%s)", doc_nr or "(leer)", obj_key)
        return {"doc_number": doc_nr or obj_key or "?", "obj_key": obj_key}
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# FI -- Cost-Allocation Eingangsrechnung (AP) bei lokalen Gesellschaften
# ---------------------------------------------------------------------------
# Steuercode + Geschäftsstelle je Buchungskreis (aus Buchungslogik-Excel)
_CA_TAX_BY_BUKRS = {
    # tax_on_ap=True  → TAX_CODE auf ACCOUNTPAYABLE statt ACCOUNTGL (FF/818 "taxes by item active")
    # taxjurcode      → TAXJURCODE auf Aufwands-GL erforderlich (FF/718 jurisdiction code)
    "0334": {"tax_code": "WH", "business_place": "", "tax_on_ap": True},
    "0436": {"tax_code": "J0", "business_place": "C199"},
    "0437": {"tax_code": "S1", "business_place": ""},
    "0438": {"tax_code": "V0", "business_place": "0438"},
    "0439": {"tax_code": "VQ", "business_place": "0004", "section_code": "0004", "tax_on_ap": True, "tax_on_gl": True, "taxes_by_item": True},
    "0440": {"tax_code": "U0", "business_place": "", "taxjurcode": "MI0000000"},
}

# Erwerbssteuer / Reverse-Charge-USt — Buchungsmuster aus historischen SAP-Belegen
# 0437 Slovakia (S1):  GL 480600 (Haben) + GL 260600 (Soll), Rate 23 %
# 0334 France   (WH):  GL 262800 (Haben) + GL 260600 (Soll), Rate 20 %
_CA_ACQ_TAX = {
    # Kontenschlüssel (ACCT_KEY) aus SAP Structure Editor / Test-Buchung 17.03.2026:
    #   MWS = Mehrwertsteuer-Ausgabe (Output-Steuer / HABEN → Verbindlichkeit FA)
    #   VST = Vorsteuer              (Input-Steuer  / SOLL  → Erstattungsanspruch)
    # CURRENCYAMOUNT nutzt TAX_AMT (nicht AMT_DOCCUR) für Steuerlinien.
    # Extra CURRENCYAMOUNT-Pos. (letzte) mit AMT_BASE = Steuerbemessungsgrundlage.
    "0437": {"rate": 0.23, "gl_haben": "480600", "acct_key_h": "MWS",
                           "gl_soll":  "260600", "acct_key_s": "VST",
             "text": "Erwerbsteuer S1"},
    "0334": {"rate": 0.20, "gl_haben": "262800", "acct_key_h": "MWS",
                           "gl_soll":  "260600", "acct_key_s": "VST",
             "text": "Einfuhr-USt/Erwerbsteuer WH"},
    # 0439 India (VQ): IGST 18% Reverse Charge — JII = Input (Soll 260003), JRI = Output (Haben 480003)
    # Buchungsmuster entspricht MS-Buchungen (ENTITY_META tax_by_item + tax_gl_input/output)
    "0439": {"rate": 0.18, "gl_haben": "480003", "acct_key_h": "JRI",
                           "gl_soll":  "260003", "acct_key_s": "JII",
             "text": "India IGST Reverse Charge VQ 18%"},
}

def cost_allocation_eingang(task: dict, payload: dict) -> dict:
    """
    Bucht Eingangsrechnungen (AP) für Cost-Allocation bei lokalen Tochtergesellschaften.
    Pro BUKRS: Lieferant L372961 (Haben/KR) + Aufwandskonto 619000 (Soll) + KST {BUKRS}-5019.
    payload.items = [{bukrs, amount, currency, doc_date, item_text, invoice_nr, gjahr, period_nr}]
    """
    sap_auth = payload.get("_sap_auth") or {}
    items    = payload.get("items") or []

    use_service_acct = bool(sap_auth.get("use_service_account"))
    try:
        if use_service_acct:
            log.info("CA-Buchung: verwende Service-Account aus .env, System aus sap_auth.")
            conn = _rfc_connection_service_account(sap_auth)
        else:
            try:
                conn = _rfc_connection_with_auth(sap_auth)
            except Exception as e_inner:
                if "RFC_NO_AUTHORITY" in str(e_inner) or "RFCPING" in str(e_inner):
                    user_disp = sap_auth.get("sap_username") or sap_auth.get("user") or "?"
                    sys_id    = sap_auth.get("sap_system") or "?"
                    log.info("CA-Buchung: %s hat keine S_RFC für RFCPING auf %s → Fallback Service-Account.",
                             user_disp, sys_id)
                    conn = _rfc_connection_service_account(sap_auth)
                else:
                    raise
    except Exception as e:
        return {"status": "error", "message": f"SAP-Verbindung fehlgeschlagen: {str(e)[:120]}"}

    results = []
    try:
        from decimal import InvalidOperation as _DecInvOp
        # Hilfsfunktion: ITEMNO_ACC wie _buildFb01Payload (JS) → 10-stellig zero-padded
        def _pad_item(n): return str(n).zfill(10)
        # GL-Konto 10-stellig zero-padded (BAPIACGL09.GL_ACCOUNT ist CHAR10)
        def _pad_gl(gl):  return str(gl).zfill(10)

        for item in items:
            bukrs      = str(item.get("bukrs", "")).strip().zfill(4)
            amount     = float(item.get("amount", 0))
            currency   = str(item.get("currency", "EUR")).strip()
            doc_date   = str(item.get("doc_date", "")).replace("-", "").strip()   # YYYYMMDD
            item_text  = str(item.get("item_text", "Cost Allocation"))[:50]
            invoice_nr = str(item.get("invoice_nr", ""))[:16]
            gjahr      = str(item.get("gjahr", doc_date[:4] if len(doc_date) >= 4 else ""))
            period_nr  = str(item.get("period_nr", "")).strip()
            tax_cfg    = _CA_TAX_BY_BUKRS.get(bukrs, {"tax_code": "Z4", "business_place": ""})
            tax_code   = str(item.get("tax_code") or tax_cfg["tax_code"]).strip()
            costcenter = str(item.get("costcenter") or f"{bukrs}-5019").strip()
            user       = (sap_auth.get("sap_username") or sap_auth.get("user") or "").upper()

            # Belegdatum als date-Objekt für BLINE_DATE (pyrfc erwartet datetime.date)
            try:
                from datetime import date as _dt_date
                bline = _dt_date(int(doc_date[:4]), int(doc_date[4:6]), int(doc_date[6:8]))
            except Exception:
                bline = None

            # ── DOCUMENTHEADER – exakt wie _buildFb01Payload ─────────────────
            doc_header = {
                "COMP_CODE":  bukrs,
                "DOC_DATE":   doc_date,
                "PSTNG_DATE": doc_date,
                "DOC_TYPE":   "KR",
                "USERNAME":   user,
                "HEADER_TXT": item_text[:25],
                "REF_DOC_NO": invoice_nr,
            }
            if gjahr:
                doc_header["FISC_YEAR"] = gjahr
            if period_nr:
                try:
                    doc_header["FIS_PERIOD"] = str(int(period_nr)).zfill(2)
                except Exception:
                    pass

            biz_place    = str(item.get("business_place") or tax_cfg.get("business_place", "")).strip()
            section_code = str(item.get("section_code")  or tax_cfg.get("section_code",   "")).strip()
            # tax_on_ap: TAX_CODE auf AP-Pos. (0439 India: FF/818 "taxes by item active")
            # tax_on_gl:  TAX_CODE ZUSÄTZLICH auf GL-Pos. (0439: VQ muss auf AP UND GL, sonst V0 in SAP)
            # taxes_by_item: T001-XMWST='X' → ACCOUNTTAX muss ITEMNO_TAX auf zugehöriges Item setzen
            tax_on_ap      = bool(tax_cfg.get("tax_on_ap", False))
            tax_on_gl      = bool(tax_cfg.get("tax_on_gl", False))
            taxes_by_item  = bool(tax_cfg.get("taxes_by_item", False))
            # taxjurcode: US-Jurisdiktion für FF/718 (0440 USA: MI0000000)
            taxjurcode   = str(item.get("taxjurcode") or tax_cfg.get("taxjurcode", "")).strip()

            # ── ACCOUNTPAYABLE Pos. 0000000001 ───────────────────────────────
            # BUSINESSPLACE + SECTIONCODE: Felder existieren in BAPIACAP09 (SEP bestätigt)
            ap_item = {
                "ITEMNO_ACC": _pad_item(1),
                "VENDOR_NO":  "L372961",
            }
            if bline:
                ap_item["BLINE_DATE"] = bline
            if item_text:
                ap_item["ITEM_TEXT"] = item_text
            if biz_place:
                ap_item["BUSINESSPLACE"] = biz_place
            if section_code:
                ap_item["SECTIONCODE"] = section_code
            # 0439: "taxes by item" aktiv → TAX_CODE muss auf AP-Pos. (nicht GL)
            if tax_on_ap:
                ap_item["TAX_CODE"] = tax_code

            # ── ACCOUNTGL + CURRENCYAMOUNT – wie _buildFb01Payload ───────────
            item_no  = 1
            gl_items = []
            curr_amount = [
                # AP = HABEN (Kredit an Lieferant) → negativer Betrag
                {"ITEMNO_ACC": _pad_item(1), "CURRENCY": currency,
                 "AMT_DOCCUR": float(-amount), "CURR_TYPE": "00"},
            ]

            item_no += 1
            gl_expense = {
                "ITEMNO_ACC": _pad_item(item_no),
                "GL_ACCOUNT": _pad_gl("619000"),   # → "0000619000"
                "COSTCENTER": costcenter,
                "ITEM_TEXT":  item_text,
            }
            # 0439: tax_on_ap=True → TAX_CODE auf AP; tax_on_gl=True → ZUSÄTZLICH auf GL (VQ sichtbar)
            # Alle anderen ohne tax_on_ap: TAX_CODE nur auf GL
            if not tax_on_ap or tax_on_gl:
                gl_expense["TAX_CODE"] = tax_code
            # 0440: Jurisdiktion für US-Steuer (FF/718)
            if taxjurcode:
                gl_expense["TAXJURCODE"] = taxjurcode
            gl_items.append(gl_expense)

            # Aufwands-CURRENCYAMOUNT (item 2)
            acq_cfg = _CA_ACQ_TAX.get(bukrs)
            curr_amount.append({"ITEMNO_ACC": _pad_item(item_no), "CURRENCY": currency,
                                 "AMT_DOCCUR": float(amount), "CURR_TYPE": "00"})

            # ── Erwerbssteuer / Reverse-Charge-USt ───────────────────────────
            #
            # taxes_by_item=False (0437 Slovakia S1, 0334 France WH):
            #   Manuelles ACCOUNTTAX mit AMT_BASE+AMT_DOCCUR auf Items 3+4 + Extra-Basispos. 5.
            #   Buchungsmuster bestätigt durch SAP Structure Editor Test (SEQ, 17.03.2026).
            #
            # taxes_by_item=True (0439 India VQ, T001-XMWST='X'):
            #   Identisches Muster wie _buildFb01Payload in mgmt-invoice.html (FB01-Transaktion).
            #   Voraussetzung für FF/818-Lösung (Einzelpostensteuer):
            #     1. ACCOUNTGL (item 2) bekommt ITEMNO_TAX=_pad_item(3) → zeigt auf JII (Input-Steuer)
            #     2. ACCOUNTTAX Input  (item 3) ITEMNO_TAX=_pad_item(2) → zeigt auf GL-Expense
            #     3. ACCOUNTTAX Output (item 4) ITEMNO_TAX=_pad_item(2) → zeigt auf GL-Expense
            #     4. CURRENCYAMOUNT items 3+4: AMT_BASE+AMT_DOCCUR (KEIN Item 5 für taxes_by_item)
            #   ITEMNO_TAX auf ACCOUNTGL selbst ist das fehlende Glied — nur in mgmt-invoice.html
            #   korrekt implementiert (glPos.ITEMNO_TAX=inputNo), in CA-Eingang bisher vergessen.
            #
            #  Historische Fehlercodes:
            #    FF/848 "tax base 0"    → AMT_DOCCUR = 0 oder fehlend auf Steuerlinien
            #    RW/619 "ESA wrong"     → falscher ACCT_KEY (ESA/ESE statt MWS/VST)
            #    FS/214 "tax code"      → Steuerkonten ohne TAX_CODE in ACCOUNTGL
            #    FF/818 "taxes by item" → ITEMNO_TAX fehlte auf ACCOUNTGL (item 2)
            #    RW/602 "AMT_BASE"      → AMT_BASE fehlte auf CURRENCYAMOUNT tax-Items 3/4
            account_tax = []
            if acq_cfg and not taxes_by_item:
                # ── Gesellschaften OHNE taxes_by_item (0437 Slovakia, 0334 France) ──
                acq_amount = round(amount * acq_cfg["rate"], 2)

                # Pos. 3: Input-Steuer SOLL (VST)
                item_no += 1
                account_tax.append({
                    "ITEMNO_ACC": _pad_item(item_no),
                    "GL_ACCOUNT": _pad_gl(acq_cfg["gl_soll"]),
                    "ACCT_KEY":   acq_cfg["acct_key_s"],    # VST
                    "TAX_CODE":   tax_code,
                })
                curr_amount.append({
                    "ITEMNO_ACC": _pad_item(item_no), "CURRENCY": currency,
                    "AMT_DOCCUR": float(acq_amount),
                    "AMT_BASE":   float(amount),
                    "CURR_TYPE":  "00"
                })

                # Pos. 4: Output-Steuer HABEN (MWS)
                item_no += 1
                account_tax.append({
                    "ITEMNO_ACC": _pad_item(item_no),
                    "GL_ACCOUNT": _pad_gl(acq_cfg["gl_haben"]),
                    "ACCT_KEY":   acq_cfg["acct_key_h"],    # MWS
                    "TAX_CODE":   tax_code,
                })
                curr_amount.append({
                    "ITEMNO_ACC": _pad_item(item_no), "CURRENCY": currency,
                    "AMT_DOCCUR": float(-acq_amount),
                    "AMT_BASE":   float(amount),
                    "CURR_TYPE":  "00"
                })

                # Pos. 5: Steuerbemessungsgrundlage (nur für taxes_by_item=False)
                item_no += 1
                curr_amount.append({
                    "ITEMNO_ACC": _pad_item(item_no), "CURRENCY": currency,
                    "AMT_DOCCUR": 0.0,
                    "AMT_BASE":   float(amount),
                    "CURR_TYPE":  "00"
                })

                log.info("CA-Eingang Erwerbssteuer (manuell): BUKRS=%s Rate=%.0f%% "
                         "Steuer=%.2f Basis=%.2f SOLL=%s(%s) HABEN=%s(%s)",
                         bukrs, acq_cfg["rate"] * 100, acq_amount, amount,
                         acq_cfg["gl_soll"], acq_cfg["acct_key_s"],
                         acq_cfg["gl_haben"], acq_cfg["acct_key_h"])

            elif acq_cfg and taxes_by_item:
                # ── taxes_by_item=True (0439 India VQ IGST 18%) ──
                # Exakt gleiche Logik wie _buildFb01Payload (mgmt-invoice.html).
                # ITEMNO_TAX muss auf ACCOUNTGL selbst gesetzt werden (FF/818-Fix).
                acq_amount = round(amount * acq_cfg["rate"], 2)
                gl_item_no = item_no            # item 2 = GL Expense
                input_item_no  = item_no + 1   # item 3 = JII Input-Steuer
                output_item_no = item_no + 2   # item 4 = JRI Output-Steuer

                # ACCOUNTGL item 2: ITEMNO_TAX → zeigt auf JII (input_item_no)
                gl_expense["ITEMNO_TAX"] = _pad_item(input_item_no)

                # Pos. 3: ACCOUNTTAX Input (JII) → ITEMNO_TAX zeigt auf GL-Expense (item 2)
                item_no += 1
                account_tax.append({
                    "ITEMNO_ACC": _pad_item(item_no),
                    "GL_ACCOUNT": _pad_gl(acq_cfg["gl_soll"]),     # 0000260003
                    "ACCT_KEY":   acq_cfg["acct_key_s"],            # JII
                    "TAX_CODE":   tax_code,
                    "ITEMNO_TAX": _pad_item(gl_item_no),            # → item 2 (GL Expense)
                })
                curr_amount.append({
                    "ITEMNO_ACC": _pad_item(item_no), "CURRENCY": currency,
                    "AMT_DOCCUR": float(acq_amount),
                    "AMT_BASE":   float(amount),
                    "CURR_TYPE":  "00"
                })

                # Pos. 4: ACCOUNTTAX Output (JRI) → ITEMNO_TAX zeigt auf GL-Expense (item 2)
                item_no += 1
                account_tax.append({
                    "ITEMNO_ACC": _pad_item(item_no),
                    "GL_ACCOUNT": _pad_gl(acq_cfg["gl_haben"]),     # 0000480003
                    "ACCT_KEY":   acq_cfg["acct_key_h"],             # JRI
                    "TAX_CODE":   tax_code,
                    "ITEMNO_TAX": _pad_item(gl_item_no),             # → item 2 (GL Expense)
                })
                curr_amount.append({
                    "ITEMNO_ACC": _pad_item(item_no), "CURRENCY": currency,
                    "AMT_DOCCUR": float(-acq_amount),
                    "AMT_BASE":   float(amount),
                    "CURR_TYPE":  "00"
                })
                # Kein Item 5 bei taxes_by_item (kein extra Basisposten)

                log.info("CA-Eingang IGST Reverse Charge (taxes_by_item): "
                         "BUKRS=%s Rate=%.0f%% Steuer=%.2f Basis=%.2f "
                         "GL-item=%s ITEMNO_TAX=%s JII=%s(%s) JRI=%s(%s)",
                         bukrs, acq_cfg["rate"] * 100, acq_amount, amount,
                         _pad_item(gl_item_no), _pad_item(input_item_no),
                         acq_cfg["gl_soll"], acq_cfg["acct_key_s"],
                         acq_cfg["gl_haben"], acq_cfg["acct_key_h"])

            log.info("CA-Eingang: BUKRS=%s Betrag=%.2f %s KST=%s TaxCode=%s TaxOnAP=%s "
                     "JurCode=%s RefDoc=%s GL=%d TAX=%d",
                     bukrs, amount, currency, costcenter, tax_code,
                     tax_on_ap, taxjurcode or "-", invoice_nr, len(gl_items), len(account_tax))

            call_kwargs = dict(
                DOCUMENTHEADER=doc_header,
                ACCOUNTGL=gl_items,
                ACCOUNTPAYABLE=[ap_item],
                CURRENCYAMOUNT=curr_amount,
            )
            if account_tax:
                call_kwargs["ACCOUNTTAX"] = account_tax

            try:
                result = conn.call("BAPI_ACC_DOCUMENT_POST", **call_kwargs)
            except _DecInvOp:
                log.error("CA-Eingang: pyrfc decimal-Bug (BUKRS=%s) – Buchung abgelehnt.", bukrs)
                try:
                    conn.call("BAPI_TRANSACTION_ROLLBACK")
                except Exception:
                    pass
                results.append({"bukrs": bukrs, "status": "error",
                                 "message": "SAP-Buchung fehlgeschlagen (decimal-Bug). Kein Beleg."})
                continue

            for r in result.get("RETURN", []):
                lvl = (logging.ERROR if r["TYPE"] in ("E", "A") else
                       logging.WARNING if r["TYPE"] == "W" else logging.INFO)
                log.log(lvl, "CA-Eingang RETURN [%s] %s: %s", r["TYPE"],
                        r.get("ID", ""), r.get("MESSAGE", ""))

            errs = [r for r in result.get("RETURN", []) if r["TYPE"] in ("E", "A")]
            if errs:
                detail = "; ".join(f"[{r.get('ID','?')}/{r.get('NUMBER','?')}] {r['MESSAGE']}" for r in errs)
                try:
                    conn.call("BAPI_TRANSACTION_ROLLBACK")
                except Exception:
                    pass
                results.append({"bukrs": bukrs, "status": "error", "message": detail})
                log.error("CA-Eingang FEHLER BUKRS=%s: %s", bukrs, detail)
                continue

            conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
            obj_key = result.get("OBJ_KEY") or result.get("OBJECTKEY") or ""
            doc_nr  = ""
            if obj_key:
                for token in obj_key.split():
                    if token and token[0].isdigit():
                        doc_nr = token[:10]
                        break
                if not doc_nr:
                    doc_nr = obj_key[:10]
            results.append({"bukrs": bukrs, "status": "ok", "doc_nr": doc_nr,
                             "amount": amount, "currency": currency})
            log.info("CA-Eingang OK: BUKRS=%s Beleg=%s", bukrs, doc_nr)

    finally:
        try:
            conn.close()
        except Exception:
            pass

    ok_cnt  = sum(1 for r in results if r["status"] == "ok")
    err_cnt = sum(1 for r in results if r["status"] == "error")
    return {
        "status":    "ok" if err_cnt == 0 else ("partial" if ok_cnt > 0 else "error"),
        "results":   results,
        "ok_count":  ok_cnt,
        "err_count": err_cnt,
    }


# ---------------------------------------------------------------------------
# FI -- Beleg stornieren (BAPI_ACC_DOCUMENT_REV)
# ---------------------------------------------------------------------------
def bapi_acc_document_rev(task: dict, payload: dict) -> str:
    """Storniert einen FI-Beleg via BAPI_ACC_DOCUMENT_REV."""
    sap_auth = payload.get("_sap_auth") or payload.get("_sap_conn")
    use_service_acct = bool((sap_auth or {}).get("use_service_account"))
    if use_service_acct:
        conn = _rfc_connection_service_account(sap_auth)
    else:
        try:
            conn = _rfc_connection_with_auth(sap_auth)
        except Exception as _conn_exc:
            _exc_str = str(_conn_exc)
            if "RFC_NO_AUTHORITY" in _exc_str and "RFCPING" in _exc_str:
                sys_id    = (sap_auth or {}).get("sap_system", "").upper() or "SAP"
                user_disp = (sap_auth or {}).get("user") or (sap_auth or {}).get("sap_username", "?")
                log.warning(
                    "BAPI-Rev: %s hat keine S_RFC für RFCPING auf %s → Fallback Service-Account.",
                    user_disp, sys_id,
                )
                conn = _rfc_connection_service_account(sap_auth)
            else:
                raise
    try:
        belnr = str(payload.get("BELNR") or payload.get("doc_number", "")).strip().zfill(10)
        bukrs = str(payload.get("BUKRS") or payload.get("comp_code", "")).strip()
        gjahr = str(payload.get("GJAHR") or payload.get("fiscal_year", "")).strip()
        user  = str((sap_auth or {}).get("user", "")).strip()

        if not belnr.strip("0") or not bukrs or not gjahr:
            raise ValueError(f"Pflichtfelder fehlen: BELNR={belnr}, BUKRS={bukrs}, GJAHR={gjahr}")

        from datetime import date as _date
        today = _date.today().strftime("%Y%m%d")
        # PSTNG_DATE aus Payload: Erlaubt Storno in Originalperiode (z.B. 20260731 für 07/2026)
        pstng_date = str(payload.get("PSTNG_DATE") or "").strip().replace("-", "").replace(".", "")
        if len(pstng_date) != 8 or not pstng_date.isdigit():
            pstng_date = today  # Fallback: heutiges Datum
        log.info("BAPI_ACC_DOCUMENT_REV: BELNR=%s BUKRS=%s GJAHR=%s PSTNG_DATE=%s USER=%s",
                 belnr, bukrs, gjahr, pstng_date, user)

        # Versuch 1: BAPI_ACC_DOCUMENT_REV (Standard-BAPI)
        storno_doc = None
        try:
            result = conn.call(
                "BAPI_ACC_DOCUMENT_REV",
                DOCUMENTHEADER={
                    "USERNAME":   user,
                    "COMP_CODE":  bukrs,
                    "DOC_DATE":   pstng_date,
                    "PSTNG_DATE": pstng_date,
                },
                REVERSAL={
                    "BELNR": belnr,
                    "BUKRS": bukrs,
                    "GJAHR": gjahr,
                    "REASON": "01",
                },
            )
            for r in result.get("RETURN", []):
                lvl = logging.ERROR if r["TYPE"] in ("E", "A") else logging.INFO
                log.log(lvl, "BAPI_ACC_DOCUMENT_REV RETURN [%s] %s: %s",
                        r["TYPE"], r.get("ID", ""), r.get("MESSAGE", ""))
            errs = [r for r in result.get("RETURN", []) if r["TYPE"] in ("E", "A")]
            if errs:
                raise RuntimeError("Storno-Fehler: " + "; ".join(
                    f"[{r.get('ID','?')}/{r.get('NUMBER','?')}] {r['MESSAGE']}" for r in errs))
            conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
            storno_doc = result.get("OBJ_KEY") or result.get("OBJECTKEY") or ""
            log.info("BAPI_ACC_DOCUMENT_REV OK: Stornobeleg %s", storno_doc)

        except Exception as _bapi_exc:
            _exc_str = str(_bapi_exc)
            # FU_NOT_FOUND = Funktionsbaustein existiert nicht im System → Fallback
            if "FU_NOT_FOUND" not in _exc_str and "FL 046" not in _exc_str and "Number:046" not in _exc_str:
                raise  # anderer Fehler → direkt weiterwerfen

            log.warning("BAPI_ACC_DOCUMENT_REV nicht verfügbar in diesem SAP-System (%s). "
                        "Versuche Fallback FI_DOCUMENT_REVERSE.", _exc_str[:80])

            # Versuch 2a: FI_DOCUMENT_REVERSE ohne I_-Präfix (SEP-Variante)
            try:
                result2 = conn.call(
                    "FI_DOCUMENT_REVERSE",
                    BUKRS=bukrs,
                    BELNR=belnr,
                    GJAHR=gjahr,
                    BUDAT=pstng_date,
                    BLDAT=pstng_date,
                    STGRD="01",
                )
                storno_doc = (result2.get("BELNR_NEW") or result2.get("E_BELNR") or "").strip()
                conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
                log.info("FI_DOCUMENT_REVERSE (ohne I_) OK: Stornobeleg %s", storno_doc)

            except Exception as _fb2_exc:
                _fb2_str = str(_fb2_exc)
                if "RFC_INVALID_PARAMETER" not in _fb2_str and "FU_NOT_FOUND" not in _fb2_str:
                    raise  # echter Fehler → direkt weiterwerfen

                # Versuch 2b: FI_DOCUMENT_REVERSE mit I_-Präfix
                log.warning("FI_DOCUMENT_REVERSE (kein Präfix) fehlgeschlagen (%s). "
                            "Versuche I_-Präfix.", _fb2_str[:80])
                try:
                    result2 = conn.call(
                        "FI_DOCUMENT_REVERSE",
                        I_BUKRS=bukrs,
                        I_BELNR=belnr,
                        I_GJAHR=gjahr,
                        I_BUDAT=pstng_date,
                        I_BLDAT=pstng_date,
                        I_STGRD="01",
                    )
                    storno_doc = (result2.get("E_BELNR") or result2.get("BELNR_NEW") or "").strip()
                    conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
                    log.info("FI_DOCUMENT_REVERSE (I_-Präfix) OK: Stornobeleg %s", storno_doc)

                except Exception as _fb_exc:
                    _fb_str = str(_fb_exc)
                    if "RFC_INVALID_PARAMETER" not in _fb_str and "FU_NOT_FOUND" not in _fb_str:
                        raise  # echter Fehler → direkt weiterwerfen

                    # Versuch 2c: Parameter per RFC_GET_FUNCTION_INTERFACE zur Laufzeit ermitteln
                    # (G-76, 2026-10-26, Nutzer-Wunsch: Storno 09/2026 nach Buchung 10/2026
                    #  schlug fehl, da dieses SAP-System FI_DOCUMENT_REVERSE nur ueber eine
                    #  Struktur-Parameter (z.B. I_ACCREV) anbietet, nicht ueber flache
                    #  BUKRS/BELNR/GJAHR/BUDAT-Top-Level-Parameter. Erweiterung: wenn keine
                    #  flachen Parameter gefunden werden, wird die Struktur des gefundenen
                    #  Import-Parameters per RFC_GET_STRUCTURE_DEFINITION aufgeloest und
                    #  verschachtelt befuellt.)
                    log.warning("FI_DOCUMENT_REVERSE (I_-Präfix) fehlgeschlagen (%s). "
                                "Ermittle Interface-Parameter dynamisch.", _fb_str[:80])
                    try:
                        iface = conn.call("RFC_GET_FUNCTION_INTERFACE",
                                          FUNCNAME="FI_DOCUMENT_REVERSE")
                        iface_params = iface.get("PARAMS", []) or []
                        param_names = {p.get("PARAMETER", "") for p in iface_params}
                        log.info("FI_DOCUMENT_REVERSE Interface-Parameter: %s",
                                 sorted(param_names))
                        log.info("FI_DOCUMENT_REVERSE Interface-Details: %s", [
                            {"name": p.get("PARAMETER", ""), "typ": p.get("TYP", ""),
                             "tabname": p.get("TABNAME", "")}
                            for p in iface_params
                        ])

                        def _resolve(candidates):
                            return next((n for n in candidates if n in param_names), None)

                        p_bukrs = _resolve(("BUKRS", "I_BUKRS", "COMP_CODE", "I_COMP_CODE",
                                            "COMPANY_CODE"))
                        p_belnr = _resolve(("BELNR", "I_BELNR", "ACCOUNTING_DOC_NO",
                                            "ACCOUNTING_DOCUMENT_NO", "I_BELNR_REV"))
                        p_gjahr = _resolve(("GJAHR", "I_GJAHR", "FISCAL_YEAR",
                                            "I_FISCAL_YEAR", "GJAHR_REV"))
                        p_budat = _resolve(("BUDAT", "I_BUDAT", "STODT", "I_STODT",
                                            "POSTING_DATE", "REVERSAL_DATE", "STGDT"))
                        p_bldat = _resolve(("BLDAT", "I_BLDAT", "DOC_DATE", "I_DOC_DATE",
                                            "DOCUMENT_DATE"))
                        p_stgrd = _resolve(("STGRD", "I_STGRD", "REVERSAL_REASON", "REASON",
                                            "I_REASON", "STOGRUND"))

                        missing = [lbl for lbl, v in [
                            ("BUKRS", p_bukrs), ("BELNR", p_belnr),
                            ("GJAHR", p_gjahr), ("BUDAT", p_budat),
                        ] if v is None]

                        if missing:
                            # Keine flachen Top-Level-Parameter vorhanden (dieses System
                            # kennt z.B. nur I_ACCREV + REVERSE_IMPOSSIBLE) -> den Import-
                            # Strukturparameter suchen und dessen Felder dynamisch aufloesen.
                            struct_param = next(
                                (p for p in iface_params
                                 if p.get("TABNAME", "") and p.get("TYP", "") in ("I", "C", "")),
                                None,
                            ) or next(
                                (p for p in iface_params if p.get("TABNAME", "")), None
                            )
                            if struct_param is None:
                                raise RuntimeError(
                                    f"FI_DOCUMENT_REVERSE: Pflichtparameter nicht erkannt: {missing}. "
                                    f"Systemparameter: {sorted(param_names)}"
                                )

                            struct_pname = struct_param.get("PARAMETER", "")
                            struct_tname = struct_param.get("TABNAME", "")
                            fielddef = conn.call("RFC_GET_STRUCTURE_DEFINITION",
                                                 TABNAME=struct_tname)
                            field_names = {
                                f.get("FIELDNAME", "").upper()
                                for f in (fielddef.get("FIELDS", []) or [])
                            }
                            log.info(
                                "FI_DOCUMENT_REVERSE: Struktur-Parameter %s (Typ %s), Felder: %s",
                                struct_pname, struct_tname, sorted(field_names),
                            )

                            def _resolve_field(candidates):
                                return next((n for n in candidates if n in field_names), None)

                            f_bukrs = _resolve_field(("BUKRS", "COMP_CODE", "COMPANY_CODE"))
                            f_belnr = _resolve_field(("BELNR", "ACCOUNTING_DOC_NO",
                                                      "ACCOUNTING_DOCUMENT_NO", "DOC_NO", "AWREF"))
                            f_gjahr = _resolve_field(("GJAHR", "FISCAL_YEAR"))
                            f_budat = _resolve_field(("BUDAT", "STODT", "POSTING_DATE",
                                                      "REVERSAL_DATE", "STGDT"))
                            f_bldat = _resolve_field(("BLDAT", "DOC_DATE", "DOCUMENT_DATE"))
                            f_stgrd = _resolve_field(("STGRD", "REVERSAL_REASON", "REASON",
                                                      "STOGRUND"))

                            struct_missing = [lbl for lbl, v in [
                                ("BUKRS", f_bukrs), ("BELNR", f_belnr),
                                ("GJAHR", f_gjahr), ("BUDAT", f_budat),
                            ] if v is None]
                            if struct_missing:
                                raise RuntimeError(
                                    f"FI_DOCUMENT_REVERSE: Felder in Struktur {struct_tname} "
                                    f"nicht erkannt: {struct_missing}. "
                                    f"Struktur-Felder: {sorted(field_names)}"
                                )

                            struct_value: dict = {
                                f_bukrs: bukrs,
                                f_belnr: belnr,
                                f_gjahr: gjahr,
                                f_budat: pstng_date,
                            }
                            if f_bldat:
                                struct_value[f_bldat] = pstng_date
                            if f_stgrd:
                                struct_value[f_stgrd] = "01"

                            log.info("FI_DOCUMENT_REVERSE (Struktur %s) Aufruf: %s=%s",
                                     struct_tname, struct_pname, struct_value)
                            result3 = conn.call("FI_DOCUMENT_REVERSE",
                                                **{struct_pname: struct_value})
                            if result3.get("REVERSE_IMPOSSIBLE"):
                                raise RuntimeError(
                                    "FI_DOCUMENT_REVERSE: Storno laut SAP nicht möglich "
                                    f"(REVERSE_IMPOSSIBLE={result3.get('REVERSE_IMPOSSIBLE')})."
                                )
                            storno_doc = (
                                result3.get("BELNR_NEW") or result3.get("E_BELNR") or
                                result3.get("BELNR") or ""
                            ).strip()
                            conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
                            log.info("FI_DOCUMENT_REVERSE (Struktur %s) OK: Stornobeleg %s",
                                     struct_tname, storno_doc)
                        else:
                            call_kwargs: dict = {
                                p_bukrs: bukrs,
                                p_belnr: belnr,
                                p_gjahr: gjahr,
                                p_budat: pstng_date,
                            }
                            if p_bldat:
                                call_kwargs[p_bldat] = pstng_date
                            if p_stgrd:
                                call_kwargs[p_stgrd] = "01"

                            log.info("FI_DOCUMENT_REVERSE (dynamisch) Aufruf: %s", call_kwargs)
                            result3 = conn.call("FI_DOCUMENT_REVERSE", **call_kwargs)
                            storno_doc = (
                                result3.get("BELNR_NEW") or result3.get("E_BELNR") or
                                result3.get("BELNR") or ""
                            ).strip()
                            conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
                            log.info("FI_DOCUMENT_REVERSE (dynamisch) OK: Stornobeleg %s",
                                     storno_doc)

                    except Exception as _dyn_exc:
                        _dyn_str = str(_dyn_exc)
                        if "FU_NOT_FOUND" in _dyn_str or "FL 046" in _dyn_str:
                            raise RuntimeError(
                                "SAP-Konfigurationsfehler: FI_DOCUMENT_REVERSE nicht verfügbar. "
                                f"Beleg {belnr}/{bukrs}/{gjahr} bitte manuell in SAP FB08 stornieren."
                            ) from None
                        raise

        storno_doc = storno_doc or "(kein Stornobeleg)"
        log.info("Storno abgeschlossen: Stornobeleg %s", storno_doc)
        return f"Storno erfolgreich: {storno_doc}"
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# AP / BAPI -- Offene Posten Lieferanten (FBL1N)
# ---------------------------------------------------------------------------
def bapi_vendor_open_items(task: dict, payload: dict) -> str:
    conn = _rfc_connection()
    try:
        res = conn.call(
            "BAPI_AP_ACC_GETOPENITEMS",
            COMPANYCODE=payload.get("comp_code", "1000"),
            VENDOR=payload.get("vendor"),
            KEYDATE=payload.get("keydate", datetime.now().strftime("%Y%m%d")),
        )
        items = res.get("LINEITEMS", [])
        return f"OP-Liste Lieferanten gezogen: {len(items)} Posten."
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# AR / BAPI -- Offene Posten Kunden (FBL5N) + Excel-Report
# ---------------------------------------------------------------------------
def bapi_customer_open_items(task: dict, payload: dict) -> str:
    """
    Zieht offene Posten je Kunde via BAPI_AR_ACC_GETKEYDATEBALANCE bzw.
    BAPI_AR_ACC_GETOPENITEMS, baut Altersstruktur (0-30/31-60/61-90/>90)
    und schreibt einen Excel-Bericht ins REPORT_OUT_DIR.

    Erwartete Payload-Felder (mit Defaults):
        comp_code        Buchungskreis              "1000"
        customer_from    Kunde von                  ""
        customer_to      Kunde bis                  "9999999999"
        keydate          Stichtag YYYYMMDD          heute
        aging_buckets    Altersklassen in Tagen     "30,60,90"
        currency         Berichts-Waehrung          "EUR"
    """
    comp_code     = payload.get("comp_code",     "1000")
    customer_from = payload.get("customer_from", "")
    customer_to   = payload.get("customer_to",   "9999999999")
    keydate       = parse_date(payload.get("keydate"), default_today=True)
    keydate_str   = keydate.strftime("%Y%m%d")
    buckets       = [int(x) for x in str(payload.get("aging_buckets", "30,60,90")).split(",")]

    # ---- 1. Daten aus SAP ziehen ----
    items = []
    conn = _rfc_connection()
    try:
        # Strategie: zuerst alle Kunden im Range ermitteln (DDIC: KNB1),
        # dann pro Kunde BAPI_AR_ACC_GETOPENITEMS aufrufen.
        # Fuer Demos reicht ein einziger Range-Call ueber RFC_READ_TABLE.
        cust_resp = conn.call(
            "RFC_READ_TABLE",
            QUERY_TABLE="KNB1",
            DELIMITER="|",
            FIELDS=[{"FIELDNAME": "KUNNR"}],
            OPTIONS=[{"TEXT": f"BUKRS = '{comp_code}'"}],
            ROWCOUNT=5000,
        )
        customers = [row["WA"].strip("|") for row in cust_resp.get("DATA", [])]
        customers = [c for c in customers if (not customer_from or c >= customer_from)
                                          and (not customer_to   or c <= customer_to)]
        log.info("FBL5N: %d Kunden im Range %s..%s", len(customers), customer_from, customer_to)

        for kunnr in customers:
            try:
                op = conn.call(
                    "BAPI_AR_ACC_GETOPENITEMS",
                    COMPANYCODE=comp_code,
                    CUSTOMER=kunnr,
                    KEYDATE=keydate_str,
                )
                for it in op.get("LINEITEMS", []):
                    items.append({
                        "Kunde":         kunnr,
                        "Belegnummer":   it.get("DOC_NO", ""),
                        "Belegart":      it.get("DOC_TYPE", ""),
                        "Belegdatum":    it.get("DOC_DATE", ""),
                        "Faelligkeit":   it.get("NETDUEDATE", "") or it.get("DUE_DATE", ""),
                        "Betrag":        float(it.get("AMT_DOCCUR", 0) or 0),
                        "Waehrung":      it.get("CURRENCY", ""),
                        "Buchungstext":  it.get("ITEM_TEXT", ""),
                    })
            except Exception as exc:  # noqa: BLE001
                log.warning("Kunde %s: %s", kunnr, exc)
    finally:
        conn.close()

    if not items:
        return "Keine offenen Posten gefunden - kein Report erzeugt."

    # ---- 2. Altersstruktur berechnen ----
    def bucket(due: str) -> str:
        if not due:
            return ">faellig"
        try:
            d = datetime.strptime(due, "%Y%m%d").date()
        except ValueError:
            return "unbekannt"
        days_overdue = (keydate - d).days
        if days_overdue < 0:
            return "nicht-faellig"
        last = 0
        for b in buckets:
            if days_overdue <= b:
                return f"{last+1}-{b} Tage"
            last = b
        return f">{buckets[-1]} Tage"

    for it in items:
        it["Bucket"] = bucket(it["Faelligkeit"])

    # ---- 3. Excel-Report schreiben ----
    fname = f"FBL5N_OP_Kunden_{comp_code}_{keydate_str}_{datetime.now().strftime('%H%M%S')}.xlsx"
    fpath = REPORT_OUT_DIR / fname
    _write_open_items_xlsx(fpath, items, comp_code, keydate, buckets)

    total = sum(it["Betrag"] for it in items)
    return (f"FBL5N: {len(items)} OP, Gesamt {total:,.2f} EUR. "
            f"Report: {fpath}")


def _write_open_items_xlsx(path, items, comp_code, keydate, buckets) -> None:
    """Schreibt OP-Liste + Pivot nach Altersbucket in eine .xlsx."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
    except ImportError as exc:
        raise RuntimeError(
            "openpyxl fehlt. Installiere: pip install openpyxl"
        ) from exc

    wb = Workbook()

    # --- Tab 1: Detail ---
    ws = wb.active
    ws.title = "Offene Posten"
    headers = ["Kunde", "Belegnummer", "Belegart", "Belegdatum", "Faelligkeit",
               "Bucket", "Betrag", "Waehrung", "Buchungstext"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0a66c2")
    for it in items:
        ws.append([it.get(h, "") for h in headers])
    for i, _ in enumerate(headers, start=1):
        ws.column_dimensions[chr(64+i)].width = 16

    # --- Tab 2: Altersanalyse ---
    pivot = wb.create_sheet("Altersanalyse")
    bucket_labels = ["nicht-faellig"] + [f"1-{buckets[0]} Tage"]
    last = buckets[0]
    for b in buckets[1:]:
        bucket_labels.append(f"{last+1}-{b} Tage"); last = b
    bucket_labels += [f">{buckets[-1]} Tage", ">faellig", "unbekannt"]

    by_bucket = {b: 0.0 for b in bucket_labels}
    by_bucket_count = {b: 0 for b in bucket_labels}
    for it in items:
        b = it.get("Bucket", "unbekannt")
        if b not in by_bucket:
            by_bucket[b] = 0.0; by_bucket_count[b] = 0
        by_bucket[b] += it["Betrag"]
        by_bucket_count[b] += 1

    pivot.append(["Altersklasse", "Anzahl Posten", "Summe EUR"])
    for cell in pivot[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0a66c2")
    for b in bucket_labels:
        if by_bucket_count[b] > 0:
            pivot.append([b, by_bucket_count[b], round(by_bucket[b], 2)])
    pivot.append(["GESAMT", sum(by_bucket_count.values()), round(sum(by_bucket.values()), 2)])
    pivot[pivot.max_row][0].font = Font(bold=True)
    pivot.column_dimensions["A"].width = 22
    pivot.column_dimensions["B"].width = 16
    pivot.column_dimensions["C"].width = 16

    # --- Tab 3: Meta ---
    meta = wb.create_sheet("Info")
    meta["A1"] = "Bericht"; meta["B1"] = "Offene Posten Kunden (FBL5N)"
    meta["A2"] = "Buchungskreis"; meta["B2"] = comp_code
    meta["A3"] = "Stichtag"; meta["B3"] = keydate.strftime("%d.%m.%Y")
    meta["A4"] = "Erzeugt"; meta["B4"] = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
    meta["A5"] = "Anzahl Posten"; meta["B5"] = len(items)
    meta["A6"] = "Altersklassen"; meta["B6"] = ", ".join(str(b) for b in buckets) + " Tage"
    for row in meta["A1":"A6"]:
        for cell in row:
            cell.font = Font(bold=True)
    meta.column_dimensions["A"].width = 20
    meta.column_dimensions["B"].width = 40

    wb.save(path)


# ---------------------------------------------------------------------------
# AP / BATCH -- AP-Aging via RFC_READ_TABLE (BSIK) — FBL1N-Bridge-Endpunkt
# ---------------------------------------------------------------------------
def batch_fbl1n_ap_aging(task: dict, payload: dict) -> dict:
    """
    Liest offene Lieferantenposten (FBL1N-Äquivalent) aus SAP-Tabelle BSIK
    via RFC_READ_TABLE und gibt eine strukturierte Item-Liste zurück.

    Payload:
        bukrs        str   Buchungskreis(e), kommagetrennt  z.B. '0435' oder '0435,0436'
        key_date     str   Stichtag YYYYMMDD / DD.MM.YYYY   (default: heute)
        normal_items bool  Normale Posten einbeziehen (UMSKZ = '')  default True
        special_gl   bool  Sonder-GL-Posten einbeziehen (UMSKZ ≠ '') default True
        months_back  int   Max. Belegsalter in Monaten       default 36

    Rückgabe:
        {"items": [...], "count": n, "stichtag": "YYYYMMDD", "n_no_eur_amt": n}
        n_no_eur_amt (G-172): Anzahl Posten in Fremdwaehrung ohne gepflegtes
        DMBE2 (Hauswaehrung 2) - deren Betrag ist NICHT in den EUR-Aging-
        Buckets enthalten (eur_amt=0 fuer diese Posten), um Waehrungs-
        Vermischung zu vermeiden.

    Felder je Item:
        bukrs, lifnr, supplier_name, belnr, gjahr, buzei,
        blart, bldat, budat, hkont, gl_text, gl_text_en, waers, wrbtr, dmbe2,
        eur_amt, zfbdt, duedate, sgtxt, umskz, days

    G-172 (2026-11-11, Nutzermeldung "Waehrungen nicht vermischen"): wrbtr
    ist der Betrag in BELEGWAEHRUNG (waers) - z.B. USD fuer BuKr 0440 - und
    darf NICHT pauschal als EUR-Betrag behandelt werden. dmbe2 ist der
    Betrag in HAUSWAEHRUNG 2, die beim Kunden konzernweit auf EUR
    eingestellt ist (unabhaengig vom jeweiligen Buchungskreis). eur_amt ist
    der tatsaechlich fuer die Aging-Buckets (d30/d60/d90/d90p) verwendete
    EUR-Betrag: = dmbe2, oder = wrbtr falls waers bereits 'EUR' ist und
    dmbe2 ausnahmsweise leer, sonst 0.0 (Fremdwaehrungsbeleg ohne gepflegtes
    DMBE2 - wird gezaehlt in n_no_eur_amt statt stillschweigend vermischt).

    G-171 (2026-11-11, Nutzermeldung "Fälligkeit falsch berechnet"): bis
    hierhin wurde ZFBDT (Basisdatum fuer die Faelligkeitsberechnung) direkt
    als Faelligkeitsdatum verwendet. ZFBDT ist aber nur das BASISDATUM -
    SAP berechnet das echte Nettofaelligkeitsdatum als ZFBDT + Nettotage
    der Zahlungsbedingung (Feld ZBD3T, in BSIK auf Belegebene mitgefuehrt).
    Ohne diesen Zuschlag wurden alle Posten mit Zahlungsziel (z.B. "30 Tage
    netto") um genau diese Zahlungszielspanne zu alt ausgewiesen (Beispiel
    aus der Nutzermeldung: ZFBDT/Belegdatum 05.10.2026 + ZBD3T=30 Tage →
    echte SAP-Faelligkeit 04.11.2026, bisher aber direkt als 05.10.2026
    uebernommen → Tage/Aging-Bucket massiv zu hoch berechnet).
    """
    from datetime import date as _date, timedelta as _timedelta

    sap_auth     = payload.get("_sap_auth")           # None → .env-Fallback
    bukrs_raw    = str(payload.get("bukrs", "")).strip()
    key_date     = parse_date(payload.get("key_date"), default_today=True)
    normal_items = bool(payload.get("normal_items", True))
    special_gl   = bool(payload.get("special_gl",  True))
    months_back  = int(payload.get("months_back", 36))

    bukrs_list = [b.strip() for b in bukrs_raw.split(",") if b.strip()] or ["0435"]

    # Datum-Untergrenze: months_back Monate vor Stichtag
    back_m = key_date.month - (months_back % 12)
    back_y = key_date.year  - (months_back // 12)
    if back_m <= 0:
        back_m += 12
        back_y -= 1
    from_date_str = _date(back_y, back_m, 1).strftime("%Y%m%d")
    key_date_str  = key_date.strftime("%Y%m%d")

    # G-171b (2026-11-11, Nutzermeldung "Faelligkeit immer noch falsch"):
    # ZBD3T allein (G-171) reichte nicht - beim Nutzer sind die Zahlungs-
    # bedingungen offenbar als "Netto X Tage" ueber die ERSTE Skonto-
    # Staffel mit 0% Skonto konfiguriert (ZBD1T=30, ZBD1P=0,000), nicht
    # ueber das eigentliche Netto-Tage-Feld ZBD3T (das bei diesen Belegen
    # leer/0 ist) - sichtbar im FBL1N-Screenshot des Nutzers an der
    # Spalte "Dayl" (=Tage 1. Skontostaffel) mit "CD P." (Skonto-%) = 0.
    # Das ist eine verbreitete, SAP-konforme Konfigurationsvariante: ohne
    # gepflegtes ZBD3T berechnet SAP die Nettofaelligkeit aus der LAENGSTEN
    # der vorhandenen Faelligkeits-/Skontostaffeln (ZBD1T/ZBD2T/ZBD3T) -
    # daher jetzt robust ueber alle drei Felder statt nur ZBD3T.
    # G-172 (2026-11-11, Nutzermeldung "Waehrungen nicht vermischen"): bisher
    # wurde WRBTR (Betrag in BELEGWAEHRUNG, z.B. USD fuer BuKr 0440) direkt
    # fuer die Aging-Betraege verwendet, aber ueberall im Cockpit/Export
    # pauschal mit "EUR" beschriftet ("cur":"EUR" hart codiert) - bei BuKr
    # "Alle" (mehrere Buchungskreise mit unterschiedlichen Beleg-/Haus-
    # waehrungen) wurden so de facto USD/CNY/KRW/... Betraege unkonvertiert
    # unter dem Label "EUR" summiert. DMBE2 (Betrag in Hauswaehrung 2) ist
    # beim Kunden konzernweit auf EUR eingestellt (unabhaengig von der
    # jeweiligen Beleg-/Hauswaehrung 1 des Buchungskreises) - daher jetzt
    # DMBE2 statt WRBTR fuer alle Aging-Betraege verwendet.
    bsik_fields = [
        "LIFNR", "BUKRS", "GJAHR", "BELNR", "BUZEI",
        "BLART", "BLDAT", "BUDAT", "WAERS", "WRBTR", "DMBE2",
        "ZFBDT", "ZBD1T", "ZBD2T", "ZBD3T", "SGTXT", "HKONT", "UMSKZ",
    ]

    conn = _rfc_connection_with_auth(sap_auth)
    all_rows: list = []
    try:
        for bukrs in bukrs_list:
            opts = [
                {"TEXT": f"BUKRS = '{bukrs}'"},
                {"TEXT": f"AND BUDAT >= '{from_date_str}'"},
            ]
            try:
                res = conn.call(
                    "RFC_READ_TABLE",
                    QUERY_TABLE="BSIK",
                    FIELDS=[{"FIELDNAME": f} for f in bsik_fields],
                    OPTIONS=opts,
                    ROWCOUNT=50000,
                )
                rows = _parse_rfc_table(res)
                log.info("BSIK %s: %d offene Posten gelesen", bukrs, len(rows))
                all_rows.extend(rows)
            except Exception as exc:
                log.error("BSIK RFC_READ_TABLE %s: %s", bukrs, exc)
                raise

        # Lieferantennamen aus LFA1
        lfa1_map: dict = {}
        try:
            lfa1_rows = _rfc_read(conn, "LFA1", ["LIFNR", "NAME1"], maxrows=10000)
            for r in lfa1_rows:
                lfa1_map[r.get("LIFNR", "").strip()] = r.get("NAME1", "").strip()
            log.info("LFA1: %d Lieferantennamen geladen", len(lfa1_map))
        except Exception as exc:
            log.warning("LFA1-Abruf fehlgeschlagen (Namen leer): %s", exc)

        # G/L-Konto-Bezeichnung (Account description) aus SKA1 + SKAT,
        # analog zum bestehenden Muster in worker/bridge.py (/stammdaten,
        # entity='konten'). Nur fuer die tatsaechlich vorkommenden HKONT-
        # Werte aufgeloest (klein, da nur die in diesem Lauf benoetigten
        # Konten gebraucht werden).
        gl_text_map: dict = {}
        gl_text_en_map: dict = {}
        hkont_set = {r.get("HKONT", "").strip() for r in all_rows if r.get("HKONT", "").strip()}
        try:
            if hkont_set:
                ktopl = "ZIKR"
                ska1_all = _rfc_read(conn, "SKA1", ["SAKNR", "KTOPL", "KTOKS", "XBILK"],
                                      [{"TEXT": f"KTOPL EQ '{ktopl}'"}], 5000)
                if not ska1_all:
                    ska1_raw = _rfc_read(conn, "SKA1", ["SAKNR", "KTOPL", "KTOKS", "XBILK"], None, 5000)
                    all_ktopl = sorted({r.get("KTOPL", "").strip() for r in ska1_raw if r.get("KTOPL", "").strip()})
                    ska1_all = [r for r in ska1_raw if r.get("KTOPL", "").strip() == ktopl]
                    if not ska1_all and all_ktopl:
                        ktopl = all_ktopl[0]
                        ska1_all = [r for r in ska1_raw if r.get("KTOPL", "").strip() == ktopl]
                ska1_set = {r.get("SAKNR", "").strip() for r in ska1_all if r.get("SAKNR", "").strip() in hkont_set}

                skat_all = _rfc_read(conn, "SKAT", ["SPRAS", "SAKNR", "KTOPL", "TXT20", "TXT50"],
                                      [{"TEXT": f"KTOPL EQ '{ktopl}'"}], 5000)
                if not skat_all:
                    skat_raw = _rfc_read(conn, "SKAT", ["SPRAS", "SAKNR", "KTOPL", "TXT20", "TXT50"], None, 5000)
                    skat_all = [r for r in skat_raw if r.get("KTOPL", "").strip() == ktopl]

                skat_map: dict = {}
                for r in skat_all:
                    saknr = r.get("SAKNR", "").strip()
                    spras = r.get("SPRAS", "").strip()
                    if saknr and (saknr in hkont_set or saknr in ska1_set) and spras:
                        skat_map.setdefault(saknr, {})[spras] = (
                            r.get("TXT20", "").strip(), r.get("TXT50", "").strip())

                def _skat_text(saknr, prefs):
                    langs = skat_map.get(saknr, {})
                    for p in prefs:
                        if p in langs:
                            return langs[p]
                    return ("", "")

                # G-167 (2026-11-10): zusaetzlich die englische SKAT-Sprachversion
                # (SPRAS 'E'/'EN') separat vorhalten, falls im Kontenplan
                # gepflegt, fuer den englischsprachigen Excel-Export
                # (/ap-aging/export-excel mit lang='en'). Kein Fallback auf
                # Deutsch hier - bleibt leer, wenn SAP keinen englischen Text
                # fuer das Konto hinterlegt hat; der Export faellt dann selbst
                # auf den deutschen Text zurueck statt eine leere Spalte zu
                # zeigen (siehe main.py).
                for saknr in hkont_set:
                    txt20, txt50 = _skat_text(saknr, ["D", "E", "DE", "EN"])
                    gl_text_map[saknr] = txt50 or txt20
                    txt20_en, txt50_en = _skat_text(saknr, ["E", "EN"])
                    gl_text_en_map[saknr] = txt50_en or txt20_en
                log.info("SKA1/SKAT: %d/%d Konten-Bezeichnungen geladen (KTOPL=%s), davon %d mit englischem Text",
                          sum(1 for v in gl_text_map.values() if v), len(hkont_set), ktopl,
                          sum(1 for v in gl_text_en_map.values() if v))
        except Exception as exc:
            log.warning("SKA1/SKAT-Abruf fehlgeschlagen (Account description leer): %s", exc)
    finally:
        conn.close()

    # Normal/Sonder-GL-Filter
    if not (normal_items and special_gl):
        if normal_items:
            all_rows = [r for r in all_rows if not r.get("UMSKZ", "").strip()]
        elif special_gl:
            all_rows = [r for r in all_rows if r.get("UMSKZ", "").strip()]
        else:
            all_rows = []

    # Items aufbauen
    items = []
    _n_no_eur_amt = 0  # G-172: Zaehler fuer Fremdwaehrungs-Belege ohne gepflegtes DMBE2
    for r in all_rows:
        lifnr = r.get("LIFNR", "").strip()
        zfbdt = r.get("ZFBDT", "").strip()
        # G-171/G-171b (2026-11-11): Nettofaelligkeit = ZFBDT (Basisdatum)
        # + die LAENGSTE der drei Zahlungsbedingungs-Tagesfelder
        # (ZBD1T/ZBD2T/ZBD3T), alle auf Belegebene in BSIK mitgefuehrt -
        # keine zusaetzliche T052-Abfrage noetig. Grund fuer "alle drei,
        # nicht nur ZBD3T": manche Zahlungsbedingungen hinterlegen "netto
        # X Tage" ueber die erste Skonto-Staffel mit 0% Skonto (ZBD1T=X,
        # ZBD1P=0) statt ueber das dedizierte Netto-Tage-Feld ZBD3T - genau
        # dieser Fall lag beim Nutzer vor (ZBD3T=0, aber ZBD1T=30 traegt
        # das tatsaechliche Zahlungsziel). Jedes Feld ist ein NUMC(3)
        # ("030" o.ae.); leer/nicht-numerisch → 0 Tage.
        def _days(fieldname):
            raw = r.get(fieldname, "").strip()
            try:
                return int(raw) if raw else 0
            except ValueError:
                return 0
        net_days = max(_days("ZBD1T"), _days("ZBD2T"), _days("ZBD3T"))

        duedate = ""
        days = 0
        if zfbdt and len(zfbdt) == 8:
            try:
                baseline = datetime.strptime(zfbdt, "%Y%m%d").date()
                due = baseline + _timedelta(days=net_days)
                duedate = due.strftime("%Y%m%d")
                days = (key_date - due).days
            except ValueError:
                pass
        # Betrag in Belegwaehrung (WRBTR) - nur noch zur Transparenz/Referenz
        # mitgefuehrt, NICHT mehr fuer die Aging-Betraege verwendet (G-172).
        try:
            wrbtr = float(r.get("WRBTR", "0").strip().replace(",", ".") or "0")
        except (ValueError, TypeError):
            wrbtr = 0.0
        waers = r.get("WAERS", "").strip()
        # G-172: Aging-Betraege in EUR (Hauswaehrung 2 / DMBE2) statt in
        # Belegwaehrung (WRBTR). Fallback NUR wenn der Beleg ohnehin schon
        # in EUR gebucht ist (WAERS == 'EUR') und DMBE2 ausnahmsweise leer
        # sein sollte - WRBTR ist dann identisch zu DMBE2. Ist der Beleg in
        # einer Fremdwaehrung (z.B. USD bei BuKr 0440) UND DMBE2 fehlt, wird
        # der Betrag bewusst NICHT in die EUR-Buckets uebernommen (sonst
        # genau die Waehrungs-Vermischung, die der Nutzer gemeldet hat) -
        # stattdessen gezaehlt und geloggt, damit SAP-seitig (fehlende
        # Hauswaehrung-2-Pflege im Buchungskreis) nachgebessert werden kann.
        try:
            dmbe2_raw = r.get("DMBE2", "").strip()
            dmbe2 = float(dmbe2_raw.replace(",", ".")) if dmbe2_raw else 0.0
        except (ValueError, TypeError):
            dmbe2 = 0.0
        if dmbe2:
            eur_amt = dmbe2
        elif waers == "EUR":
            eur_amt = wrbtr
        else:
            eur_amt = 0.0
            _n_no_eur_amt += 1
        # Aging-Buckets: EUR-Betrag in die passende Fälligkeitsklasse einordnen
        # d30  = Fällig <30 Tage   (1–29 Tage überfällig)
        # d60  = Fällig ≥30 Tage   (30–60 Tage überfällig)
        # d90  = Fällig >60 Tage   (61–90 Tage überfällig)
        # d90p = Fällig >90 Tage   (91+ Tage überfällig)
        d30 = d60 = d90 = d90p = 0.0
        if days > 90:
            d90p = eur_amt
        elif days > 60:
            d90 = eur_amt
        elif days >= 30:
            d60 = eur_amt
        elif days > 0:
            d30 = eur_amt
        # days <= 0 → noch nicht fällig → kein Bucket
        items.append({
            "bukrs":         r.get("BUKRS", "").strip(),
            "lifnr":         lifnr,
            "supplier_name": lfa1_map.get(lifnr, ""),
            "belnr":         r.get("BELNR", "").strip(),
            "gjahr":         r.get("GJAHR", "").strip(),
            "buzei":         r.get("BUZEI", "").strip(),
            "blart":         r.get("BLART", "").strip(),
            "bldat":         r.get("BLDAT", "").strip(),
            "budat":         r.get("BUDAT", "").strip(),
            "hkont":         r.get("HKONT", "").strip(),
            "gl_text":       gl_text_map.get(r.get("HKONT", "").strip(), ""),
            "gl_text_en":    gl_text_en_map.get(r.get("HKONT", "").strip(), ""),
            "waers":         r.get("WAERS", "").strip(),
            "wrbtr":         wrbtr,
            "dmbe2":         dmbe2,
            "eur_amt":       eur_amt,
            "zfbdt":         zfbdt,
            "duedate":       duedate,
            "sgtxt":         r.get("SGTXT", "").strip(),
            "umskz":         r.get("UMSKZ", "").strip(),
            "days":          days,
            "d30":           d30,
            "d60":           d60,
            "d90":           d90,
            "d90p":          d90p,
        })

    log.info("batch_fbl1n_ap_aging: %d Posten gesamt (Stichtag %s)", len(items), key_date_str)
    if _n_no_eur_amt:
        log.warning(
            "batch_fbl1n_ap_aging: %d Posten in Fremdwaehrung ohne gepflegtes DMBE2 "
            "(Hauswaehrung 2) - Betrag wurde NICHT in die EUR-Aging-Buckets uebernommen, "
            "um Waehrungs-Vermischung zu vermeiden (siehe G-172)", _n_no_eur_amt)
    return {
        "items": items,
        "count": len(items),
        "stichtag": key_date_str,
        "n_no_eur_amt": _n_no_eur_amt,
    }


# ---------------------------------------------------------------------------
# AR / RFC -- Offene Debitorenposten aus SAP BSID (FBL5N-Äquivalent)
# ---------------------------------------------------------------------------
def batch_fbl5n_ar_aging(task: dict, payload: dict) -> dict:
    """
    Liest offene Debitorenposten (FBL5N-Äquivalent) via BAPI_AR_ACC_GETOPENITEMS.

    Hinweis: RFC_READ_TABLE auf BSID schlägt in vielen SAP-Systemen fehl
    (TABLE_WITHOUT_DATA), weil BSID keine echte transparente DB-Tabelle ist.
    Stattdessen: Kundenliste aus KNB1, dann BAPI_AR_ACC_GETOPENITEMS je Kunde.

    Payload:
        bukrs        str   Buchungskreis(e), kommagetrennt  z.B. '0435' oder '0435,0436'
        key_date     str   Stichtag YYYYMMDD / DD.MM.YYYY   (default: heute)
        months_back  int   Nicht verwendet (BAPI liefert alle offenen Posten)
        kam_list     list  KAM-Zuordnungen [{kunnr, kam_name}]  optional

    Rückgabe:
        {"items": [...], "count": n, "stichtag": "YYYYMMDD"}

    Aging-Buckets (5 Stufen):
        d30   = 1–29 Tage überfällig
        d60   = 30–59 Tage überfällig
        d90   = 60–89 Tage überfällig
        d180  = 90–179 Tage überfällig
        d180p = >= 180 Tage überfällig
    """
    sap_auth    = payload.get("_sap_auth")
    bukrs_raw   = str(payload.get("bukrs", "")).strip()
    key_date    = parse_date(payload.get("key_date"), default_today=True)
    kam_raw     = payload.get("kam_list") or []

    # KAM-Lookup: kunnr (ohne führende Nullen) → kam_name
    kam_map: dict = {}
    for entry in kam_raw:
        k = str(entry.get("kunnr", "")).strip().lstrip("0")
        if k:
            kam_map[k] = entry.get("kam_name", "")

    bukrs_list   = [b.strip() for b in bukrs_raw.split(",") if b.strip()] or ["0435"]
    key_date_str = key_date.strftime("%Y%m%d")

    conn = _rfc_connection_with_auth(sap_auth)
    all_items: list = []
    try:
        for bukrs in bukrs_list:
            # 1) Kundenliste aus KNB1 (Buchungskreis-spezifische Debitorendaten)
            knb1_rows = []
            try:
                knb1_rows = _rfc_read(conn, "KNB1", ["KUNNR"], maxrows=5000,
                                      options=[{"TEXT": f"BUKRS = '{bukrs}'"}])
                log.info("KNB1 %s: %d Kunden", bukrs, len(knb1_rows))
            except Exception as exc:
                log.warning("KNB1 %s nicht lesbar, fallback auf KNA1: %s", bukrs, exc)
                try:
                    knb1_rows = _rfc_read(conn, "KNA1", ["KUNNR"], maxrows=5000)
                    log.info("KNA1 fallback: %d Kunden", len(knb1_rows))
                except Exception as exc2:
                    log.error("Kundenliste für %s nicht abrufbar: %s", bukrs, exc2)
                    continue

            customers = [r.get("KUNNR", "").strip() for r in knb1_rows if r.get("KUNNR", "").strip()]

            # 2) Kundennamen aus KNA1
            kna1_map: dict = {}
            try:
                kna1_rows = _rfc_read(conn, "KNA1", ["KUNNR", "NAME1"], maxrows=10000)
                for r in kna1_rows:
                    kna1_map[r.get("KUNNR", "").strip()] = r.get("NAME1", "").strip()
            except Exception as exc:
                log.warning("KNA1-Abruf fehlgeschlagen: %s", exc)

            # 3) Offene Posten je Kunde via BAPI
            # _sap_date: SAP-Datum (datetime.date oder String) → YYYYMMDD oder ''
            def _sap_date(raw) -> str:
                if raw is None:
                    return ""
                if hasattr(raw, "year"):
                    d = raw.strftime("%Y%m%d")
                    return d if d > "19000101" else ""
                s = str(raw).replace("-", "").replace(".", "").replace(":", "").strip()
                return s if (len(s) == 8 and s > "19000101") else ""

            # Strategie für NETDUEDATE:
            # NET="X" + KEYDATE=Stichtag filtert SAP auf NUR fällige Posten → 0 Treffer
            # wenn alle Posten noch nicht fällig sind.
            # Lösung: NET="X" + KEYDATE="99991231" (fern) holt ALLE offenen Posten mit
            # SAP-berechnetem NETDUEDATE; wir berechnen Altersstruktur selbst.
            # Fallback: ohne NET (NETDUEDATE null) → BSLINE_DATE → DOC_DATE.
            use_net:      bool | None = None   # None = noch nicht getestet
            net_keydate:  str         = "99991231"
            bapi_ok = bapi_err = 0
            _first_item_logged = False
            for kunnr in customers:
                try:
                    if use_net is None:
                        # Probe: erster Kunde mit NET="X" + fern-Keydate
                        try:
                            op_net = conn.call(
                                "BAPI_AR_ACC_GETOPENITEMS",
                                COMPANYCODE=bukrs, CUSTOMER=kunnr,
                                KEYDATE=net_keydate, NET="X",
                            )
                            items_net = op_net.get("LINEITEMS", [])
                            if items_net:
                                # NETDUEDATE muss befüllt UND von DOC_DATE verschieden sein.
                                # Wenn NETDUEDATE == DOC_DATE kalkuliert SAP mit 0 Zahlungsziel →
                                # Zahlungsbedingungen fehlen im Debitorenstamm → Z_FI_DUE_DATE nutzen.
                                first = items_net[0]
                                nd_val  = _sap_date(first.get("NETDUEDATE"))
                                doc_val = (_sap_date(first.get("DOC_DATE")) or
                                           _sap_date(first.get("PSTNG_DATE")))
                                if nd_val and nd_val != doc_val:
                                    use_net = True
                                    op = op_net
                                    log.info("NET='X' → NETDUEDATE=%s ≠ DOC_DATE=%s (%s) → OK",
                                             nd_val, doc_val, bukrs)
                                else:
                                    # NETDUEDATE leer oder = DOC_DATE → Z_FI_DUE_DATE nötig
                                    use_net = False
                                    op = op_net   # items liegen vor, Fallback-Kette greift
                                    log.warning("NET='X' NETDUEDATE=%r == DOC_DATE=%r → Z_FI_DUE_DATE (%s)",
                                                nd_val, doc_val, bukrs)
                            else:
                                # Erster Kunde hat keine Posten – ohne NET prüfen
                                op_nonet = conn.call(
                                    "BAPI_AR_ACC_GETOPENITEMS",
                                    COMPANYCODE=bukrs, CUSTOMER=kunnr,
                                    KEYDATE=key_date_str,
                                )
                                if op_nonet.get("LINEITEMS"):
                                    use_net = False
                                    op = op_nonet
                                    log.warning("NET='X' filtert alle Posten – weiter ohne NET (%s)", bukrs)
                                else:
                                    use_net = True   # beide leer, Kunde hat keine Posten
                                    op = op_net
                        except Exception as net_exc:
                            log.warning("NET='X' nicht verfügbar (%s) – ohne NET: %s", bukrs, net_exc)
                            use_net = False
                            op = conn.call(
                                "BAPI_AR_ACC_GETOPENITEMS",
                                COMPANYCODE=bukrs, CUSTOMER=kunnr,
                                KEYDATE=key_date_str,
                            )
                    elif use_net:
                        op = conn.call(
                            "BAPI_AR_ACC_GETOPENITEMS",
                            COMPANYCODE=bukrs, CUSTOMER=kunnr,
                            KEYDATE=net_keydate, NET="X",
                        )
                    else:
                        op = conn.call(
                            "BAPI_AR_ACC_GETOPENITEMS",
                            COMPANYCODE=bukrs, CUSTOMER=kunnr,
                            KEYDATE=key_date_str,
                        )

                    line_items = op.get("LINEITEMS", [])
                    # Einmalig Feldnamen UND Datumswerte loggen
                    if line_items and not _first_item_logged:
                        _first_item_logged = True
                        first = line_items[0]
                        log.info("BAPI_AR_ACC_GETOPENITEMS Felder: %s", list(first.keys()))
                        log.info("Datumswerte erster Posten: NETDUEDATE=%r BSLINE_DATE=%r "
                                 "DOC_DATE=%r PSTNG_DATE=%r",
                                 first.get("NETDUEDATE"), first.get("BSLINE_DATE"),
                                 first.get("DOC_DATE"), first.get("PSTNG_DATE"))
                        # G-128 (2026-11-04): Diagnose fuer das Soll/Haben-Vorzeichen
                        # (DRCRK/SHKZG). log.info landet nur in der Konsole des
                        # laufenden Dienstes - hier zusaetzlich einmalig in eine Datei
                        # geschrieben, damit sich das tatsaechlich von diesem
                        # SAP-System gelieferte Feld nachtraeglich pruefen laesst, ohne
                        # die Konsole live mitlesen zu muessen.
                        try:
                            import json as _json_diag
                            diag_path = os.path.join(os.path.dirname(__file__), "_ar_sign_diag.json")
                            with open(diag_path, "w", encoding="utf-8") as _f:
                                _json_diag.dump(
                                    {"bukrs": bukrs, "kunnr": kunnr, "first_item": first},
                                    _f, indent=2, default=str, ensure_ascii=False,
                                )
                        except Exception as _diag_exc:
                            log.warning("Sign-Diagnose-Datei konnte nicht geschrieben werden: %s", _diag_exc)
                    _faedt_null = 0
                    for it in line_items:
                        bldat = (_sap_date(it.get("DOC_DATE")) or
                                 _sap_date(it.get("PSTNG_DATE")) or
                                 _sap_date(it.get("BLDAT")) or "")

                        # Fälligkeitsdatum (Priorität):
                        # 1. NETDUEDATE (von SAP berechnet, nur wenn NET="X" aktiv)
                        # 2. BSLINE_DATE (Basisdatum, frühestmögliche Fälligkeit)
                        # 3. DOC_DATE / PSTNG_DATE (Belegdatum als Näherung)
                        faedt = (_sap_date(it.get("NETDUEDATE")) or
                                 _sap_date(it.get("NET_DUE_DT")) or
                                 _sap_date(it.get("DUEON")) or
                                 _sap_date(it.get("DUE_DATE")) or
                                 _sap_date(it.get("BSLINE_DATE")) or
                                 _sap_date(it.get("ZFBDT")) or
                                 bldat)          # DOC_DATE als letzter Fallback

                        if not faedt:
                            _faedt_null += 1

                        # G-128 (2026-11-04): BAPI_AR_ACC_GETOPENITEMS liefert
                        # AMT_DOCCUR/WRBTR UNVORZEICHNET (immer positiv) - das
                        # Soll/Haben-Kennzeichen kommt separat. Erster Fix-Versuch
                        # hat DRCRK/SHKZG geprueft (Standard-BAPI-Feldname lt.
                        # SAP-Doku) - per Diagnose-Datei (_ar_sign_diag.json, Run
                        # #17) empirisch widerlegt: dieses System liefert das
                        # Kennzeichen unter dem Feldnamen DB_CR_IND ('S'=Soll/
                        # Debit, 'H'=Haben/Credit). DRCRK/SHKZG bleiben als
                        # Fallback, falls ein anderer SAP-Mandant/eine andere
                        # BAPI-Version davon abweicht. Bisher wurde das Kennzeichen
                        # gar nicht ausgewertet, wodurch Gutschriften/Zahlungen
                        # (Haben-Posten) IMMER positiv in die Alterungs-Buckets
                        # einsortiert wurden, obwohl sie die Forderung mindern
                        # sollten (siehe SAP-Standardreport "List of Customer Line
                        # Items": Beleg 1800023902/0334 zeigt dort -151,20 EUR, das
                        # Cockpit zeigte weiterhin +151,20 EUR - Run #17 bestaetigt).
                        # Unbekannter/fehlender Indikator → wie bisher positiv
                        # behandelt (kein Verhaltenswechsel ohne Befund).
                        drcrk = str(it.get("DB_CR_IND") or it.get("DRCRK") or it.get("SHKZG") or "").strip().upper()
                        sign = -1.0 if drcrk == "H" else 1.0
                        try:
                            wrbtr = sign * float(it.get("AMT_DOCCUR") or it.get("WRBTR") or 0)
                        except (ValueError, TypeError):
                            wrbtr = 0.0

                        # Überfälligkeitstage
                        days = 0
                        if faedt:
                            try:
                                due  = datetime.strptime(faedt, "%Y%m%d").date()
                                days = (key_date - due).days
                            except ValueError:
                                pass

                        # 5-Stufen Aging-Buckets
                        d30 = d60 = d90 = d180 = d180p = 0.0
                        if days >= 180:
                            d180p = wrbtr
                        elif days >= 90:
                            d180 = wrbtr
                        elif days >= 60:
                            d90 = wrbtr
                        elif days >= 30:
                            d60 = wrbtr
                        elif days > 0:
                            d30 = wrbtr

                        belnr = str(it.get("DOC_NO") or it.get("BELNR") or "").strip()
                        gjahr = str(it.get("FISC_YEAR") or it.get("GJAHR") or "").strip()
                        buzei = str(it.get("ITEM_NO") or it.get("BUZEI") or "").strip()
                        blart = str(it.get("DOC_TYPE") or it.get("BLART") or "").strip()
                        waers = str(it.get("CURRENCY") or it.get("WAERS") or "").strip()
                        sgtxt = str(it.get("ITEM_TEXT") or it.get("SGTXT") or "").strip()

                        kunnr_short = kunnr.lstrip("0")
                        spgl = str(it.get("SP_GL_IND") or "").strip()
                        all_items.append({
                            "bukrs":         bukrs,
                            "kunnr":         kunnr,
                            "customer_name": kna1_map.get(kunnr, ""),
                            "kam":           kam_map.get(kunnr_short, ""),
                            "belnr":         belnr,
                            "gjahr":         gjahr,
                            "buzei":         buzei,
                            "blart":         blart,
                            "bldat":         bldat,
                            "budat":         bldat,   # BAPI liefert kein BUDAT separat
                            "faedt":         faedt,
                            "waers":         waers,
                            "wrbtr":         wrbtr,
                            "dmbtr":         wrbtr,
                            "sgtxt":         sgtxt,
                            "spgl":          spgl,    # G-244: Sonder-GL-Kennzeichen (SP_GL_IND), '' = normaler Posten
                            "rebzg":         "",
                            "zuonr":         str(it.get("ALLOC_NMBR") or it.get("ZUONR") or "").strip(),
                            "xblnr":         str(it.get("REF_DOC_NO") or it.get("XBLNR") or "").strip(),
                            "days":          days,
                            "d30":           d30,
                            "d60":           d60,
                            "d90":           d90,
                            "d180":          d180,
                            "d180p":         d180p,
                        })
                    if _faedt_null and line_items:
                        log.warning("Fälligkeitsdatum fehlt bei %d/%d Posten für %s/%s",
                                    _faedt_null, len(line_items), bukrs, kunnr)
                    bapi_ok += 1
                except Exception as exc:
                    bapi_err += 1
                    if bapi_err <= 5:   # nur erste 5 Fehler loggen
                        log.warning("BAPI_AR_ACC_GETOPENITEMS %s/%s: %s", bukrs, kunnr, exc)

            _spgl_count = sum(1 for _it in all_items if _it.get("bukrs") == bukrs and _it.get("spgl"))
            log.info("AR-Aging %s: %d Kunden OK, %d Fehler, %d Posten gesamt (davon %d Sonder-GL-Posten)",
                     bukrs, bapi_ok, bapi_err, len(all_items), _spgl_count)

    finally:
        conn.close()

    log.info("batch_fbl5n_ar_aging: %d Posten gesamt (Stichtag %s)", len(all_items), key_date_str)
    return {"items": all_items, "count": len(all_items), "stichtag": key_date_str}


# ---------------------------------------------------------------------------
# AR / Phase 2 – Fälligkeitsdatum via Z_FI_DUE_DATE berechnen
# ---------------------------------------------------------------------------
def calc_ar_due_dates(task: dict, payload: dict) -> dict:
    """
    Phase 2 des AR-Overdue-Prozesses: Fälligkeitsdatum für jeden Posten
    aus Z_FI_DUE_DATE abrufen und Aging-Buckets neu berechnen.

    Payload:
        items      list   Liste der Posten (aus Phase 1)
        key_date   str    Stichtag YYYYMMDD (default: heute)
        _sap_auth  dict   SAP-Credentials

    Rückgabe:
        {"items": [...aktualisiert...], "updated_count": N, "empty_count": M,
         "error_count": E, "same_count": S}
    """
    sap_auth = payload.get("_sap_auth")
    items    = payload.get("items", [])
    key_date = parse_date(payload.get("key_date"), default_today=True)

    if not items:
        return {"items": [], "updated_count": 0, "empty_count": 0,
                "error_count": 0, "same_count": 0}

    def _sap_date(raw) -> str:
        if raw is None:
            return ""
        if hasattr(raw, "year"):
            d = raw.strftime("%Y%m%d")
            return d if d > "19000101" else ""
        s = str(raw).replace("-", "").replace(".", "").replace(":", "").strip()
        return s if (len(s) == 8 and s > "19000101") else ""

    conn = _rfc_connection_with_auth(sap_auth)
    try:
        _doc_cache: dict = {}
        _n_updated = _n_zfi_err = _n_same_as_doc = _n_empty = 0

        for it in items:
            key = (it["bukrs"], it["belnr"], it["gjahr"])
            if key not in _doc_cache:
                item_buzei = str(int(it.get("buzei") or 1)).zfill(3)
                try_list   = [item_buzei] + [b for b in ("001","002","003") if b != item_buzei]
                zfi_result = ""
                zfi_err    = None
                for buz in try_list:
                    try:
                        r = conn.call(
                            "Z_FI_DUE_DATE",
                            BUKRS=it["bukrs"],
                            BELNR=str(it["belnr"]).zfill(10),
                            GJAHR=it["gjahr"],
                            BUZEI=buz,
                        )
                        zfi_result = _sap_date(r.get("E_FAEDT", ""))
                        if zfi_result:
                            break
                    except Exception as zfi_exc:
                        zfi_err = zfi_exc
                if not zfi_result and zfi_err:
                    _n_zfi_err += 1
                    if _n_zfi_err <= 5:
                        log.warning("Z_FI_DUE_DATE %s: %s", key, zfi_err)
                _doc_cache[key] = zfi_result

            faedt_new = _doc_cache.get(key, "")
            if not faedt_new:
                _n_empty += 1
            elif faedt_new != it.get("bldat", ""):
                it["faedt"] = faedt_new
                try:
                    due  = datetime.strptime(faedt_new, "%Y%m%d").date()
                    days = (key_date - due).days
                except ValueError:
                    days = 0
                it["days"] = days
                w = it.get("wrbtr", 0.0)
                d30 = d60 = d90 = d180 = d180p = 0.0
                if days >= 180:   d180p = w
                elif days >= 90:  d180  = w
                elif days >= 60:  d90   = w
                elif days >= 30:  d60   = w
                elif days > 0:    d30   = w
                it.update(d30=d30, d60=d60, d90=d90, d180=d180, d180p=d180p)
                _n_updated += 1
            else:
                _n_same_as_doc += 1

        log.info("calc_ar_due_dates: %d unique Belege · %d aktualisiert · "
                 "%d Sofortzahler/Gutschrift · %d leer · %d Fehler",
                 len(_doc_cache), _n_updated, _n_same_as_doc, _n_empty, _n_zfi_err)
    finally:
        conn.close()

    return {
        "items":         items,
        "updated_count": _n_updated,
        "empty_count":   _n_empty,
        "error_count":   _n_zfi_err,
        "same_count":    _n_same_as_doc,
    }


# ---------------------------------------------------------------------------
# SFTP / FTP – Datei-Synchronisation (extern → lokal)
# ---------------------------------------------------------------------------

# ---------------------------------------------------------------------------
# AR-Overdue / Automatischer Export je Buchungskreis (G-247, 2026-11-26,
# Nutzer-Wunsch nach dem SAP Import: "Exportieren in Excel ... je
# Buchungskreis einzeln" + "ermoegliche mir den Pfad, wo der Export
# automatisch stattfindet" + "erstelle mir ... einen Ordner 'Overdue_JJJJ-MM-TT'")
# ---------------------------------------------------------------------------
def ar_overdue_export_save(task: dict, payload: dict) -> dict:
    """
    Speichert eine im Browser (ExcelJS) erzeugte Customer-Overdue-Export-Datei
    lokal auf der Festplatte des Worker-Rechners. Das Workbook selbst wird
    bewusst weiterhin im Browser erzeugt (buildFullExcelBuffer() in
    cockpit/customer-overdue.html) - identische Formatierung/Aggregation wie
    der bisherige manuelle Export-Button -, denn der Browser kann keinen
    beliebigen lokalen Dateisystempfad ansprechen. Der Worker uebernimmt daher
    nur das Entgegennehmen (Base64) und Schreiben auf die Festplatte, einmal
    je Buchungskreis, direkt im Anschluss an jeden SAP Import.
    """
    import base64

    base_path   = str(payload.get("base_path", "")).strip()
    folder      = str(payload.get("folder", "")).strip()
    filename    = str(payload.get("filename", "")).strip()
    content_b64 = payload.get("content_base64", "")

    if not base_path:
        raise ValueError("Kein Export-Verzeichnis konfiguriert")
    if base_path.startswith("http://") or base_path.startswith("https://"):
        raise ValueError(
            "Export-Verzeichnis darf keine URL sein. Bitte einen Windows-Pfad "
            "angeben (z.B. C:\\Daten\\CustomerOverdue-Export)."
        )
    if not filename:
        raise ValueError("Kein Dateiname angegeben")
    if not content_b64:
        raise ValueError("Keine Datei-Daten erhalten")

    target_dir = os.path.join(base_path, folder) if folder else base_path
    os.makedirs(target_dir, exist_ok=True)

    target_path = os.path.join(target_dir, filename)
    raw = base64.b64decode(content_b64)
    with open(target_path, "wb") as f:
        f.write(raw)

    log.info("AR-Overdue Auto-Export gespeichert: %s (%d Bytes)", target_path, len(raw))
    return {"path": target_path, "bytes": len(raw)}


def sftp_sync_handler(task: dict, payload: dict) -> dict:
    """
    Synchronisiert Dateien von einem SFTP- oder FTP-Server in ein lokales Verzeichnis.

    Payload:
        protocol    str   'sftp' (default) oder 'ftp'
        host        str   Hostname / IP
        port        int   Port (SFTP: 22, FTP: 21)
        username    str
        password    str
        remote_path str   Verzeichnis auf dem Server
        local_path  str   Lokales Zielverzeichnis (wird angelegt falls nötig)
        test_only   bool  Nur Verbindung testen, keine Dateien kopieren

    Rückgabe:
        {"files_synced": N, "files_skipped": M, "files": [...]}
    """
    import os, stat as _stat

    import stat as _stat_mod
    from datetime import timezone as _tz

    protocol    = str(payload.get("protocol", "sftp")).lower()
    host        = str(payload.get("host", "")).strip()
    port        = int(payload.get("port") or (22 if protocol == "sftp" else 21))
    username    = str(payload.get("username", ""))
    password    = str(payload.get("password", ""))
    remote_path = str(payload.get("remote_path", "/"))
    local_path  = str(payload.get("local_path", ""))
    test_only   = bool(payload.get("test_only", False))
    date_filter = str(payload.get("date_filter", "week")).lower()  # day|week|month|year|all
    only_workdays = bool(payload.get("only_workdays", True))

    if not host:
        raise ValueError("Kein SFTP/FTP-Host konfiguriert")
    if not local_path:
        raise ValueError("Kein lokales Zielverzeichnis konfiguriert")
    if local_path.startswith("http://") or local_path.startswith("https://"):
        raise ValueError(
            "Lokales Zielverzeichnis darf keine URL sein. "
            "Bitte einen Windows-Pfad angeben (z.B. C:\\Daten\\SFTP-Import) oder "
            "den lokalen OneDrive-Sync-Pfad des SharePoint-Ordners verwenden."
        )

    # Werktage-Prüfung (Mo=0 … Fr=4, Sa=5, So=6)
    if only_workdays and not test_only:
        today_wd = datetime.now().weekday()
        if today_wd >= 5:
            log.info("SFTP-Sync: heute Wochenende (weekday=%d) – übersprungen.", today_wd)
            return {"files_synced": 0, "files_skipped": 0, "files": [],
                    "message": "Wochenende – kein Sync (nur Werktage aktiv)"}

    # Altersgrenze berechnen
    now_ts = datetime.now(_tz.utc).timestamp()
    filter_days = {"day": 1, "week": 7, "month": 30, "year": 365}.get(date_filter, None)
    cutoff_ts   = (now_ts - filter_days * 86400) if filter_days else None
    log.info("SFTP-Sync: date_filter=%s cutoff=%s", date_filter,
             datetime.fromtimestamp(cutoff_ts).strftime("%Y-%m-%d") if cutoff_ts else "–")

    def _within_filter(mtime_ts) -> bool:
        """True wenn Datei innerhalb des Altersfilters liegt."""
        if cutoff_ts is None or mtime_ts is None:
            return True
        return mtime_ts >= cutoff_ts

    os.makedirs(local_path, exist_ok=True)

    files_synced  = 0
    files_skipped = 0
    synced_names: list = []

    if protocol == "sftp":
        import paramiko
        transport = paramiko.Transport((host, port))
        try:
            transport.connect(username=username, password=password)
            sftp = paramiko.SFTPClient.from_transport(transport)
            try:
                if test_only:
                    sftp.listdir(remote_path)
                    return {"files_synced": 0, "files_skipped": 0, "files": [],
                            "message": f"Verbindung OK (SFTP {host}:{port})"}
                remote_files = sftp.listdir_attr(remote_path)
                for entry in remote_files:
                    if _stat_mod.S_ISDIR(entry.st_mode):
                        continue
                    # Altersfilter
                    if not _within_filter(entry.st_mtime):
                        files_skipped += 1
                        continue
                    remote_file = remote_path.rstrip("/") + "/" + entry.filename
                    local_file  = os.path.join(local_path, entry.filename)
                    # Überspringen wenn lokal schon vorhanden und gleich groß
                    if os.path.exists(local_file):
                        if os.path.getsize(local_file) == (entry.st_size or 0):
                            files_skipped += 1
                            continue
                    sftp.get(remote_file, local_file)
                    files_synced += 1
                    synced_names.append(entry.filename)
                    log.info("SFTP: %s → %s", remote_file, local_file)
            finally:
                sftp.close()
        finally:
            transport.close()

    else:  # FTP
        import ftplib
        ftp = ftplib.FTP()
        ftp.connect(host, port, timeout=30)
        try:
            ftp.login(username, password)
            ftp.cwd(remote_path)
            if test_only:
                ftp.nlst()
                ftp.quit()
                return {"files_synced": 0, "files_skipped": 0, "files": [],
                        "message": f"Verbindung OK (FTP {host}:{port})"}
            remote_names = ftp.nlst()
            for name in remote_names:
                # Altersfilter via MDTM
                if cutoff_ts is not None:
                    try:
                        mdtm_resp = ftp.sendcmd(f"MDTM {name}")  # "213 YYYYMMDDHHMMSS"
                        mdtm_str  = mdtm_resp.split()[-1]
                        mtime_dt  = datetime.strptime(mdtm_str, "%Y%m%d%H%M%S").replace(tzinfo=_tz.utc)
                        if mtime_dt.timestamp() < cutoff_ts:
                            files_skipped += 1
                            continue
                    except Exception:
                        pass  # MDTM nicht unterstützt → nicht filtern
                try:
                    remote_size = ftp.size(name)
                except Exception:
                    remote_size = None
                local_file = os.path.join(local_path, os.path.basename(name))
                if os.path.exists(local_file) and remote_size is not None:
                    if os.path.getsize(local_file) == remote_size:
                        files_skipped += 1
                        continue
                with open(local_file, "wb") as lf:
                    ftp.retrbinary(f"RETR {name}", lf.write)
                files_synced += 1
                synced_names.append(os.path.basename(name))
                log.info("FTP: %s → %s", name, local_file)
            ftp.quit()
        except Exception:
            try: ftp.quit()
            except Exception: pass
            raise

    log.info("SFTP-Sync abgeschlossen: %d kopiert, %d übersprungen", files_synced, files_skipped)
    return {
        "files_synced":  files_synced,
        "files_skipped": files_skipped,
        "files":         synced_names,
    }


# ---------------------------------------------------------------------------
# AR / SQL -- Offene Posten Kunden direkt aus Sybase ASE (BSID-Tabelle)
# ---------------------------------------------------------------------------
def sql_customer_open_items(task: dict, payload: dict) -> str:
    """
    Wie ``bapi_customer_open_items``, aber statt BAPI direkter SQL-Zugriff auf
    SAP-Tabellen in Sybase ASE. Brauchst, wenn kein NW RFC SDK installiert ist.

    Liest aus:
        BSID  - offene Debitorenposten (open AR items)
        KNA1  - Kundenstamm (allgemein)

    Erwartete Payload-Felder (mit Defaults):
        comp_code        Buchungskreis              "1000"
        customer_from    Kunde von                  "0000000000"
        customer_to      Kunde bis                  "9999999999"
        keydate          Stichtag YYYYMMDD          heute
        aging_buckets    Altersklassen in Tagen     "30,60,90"

    Ausgabe: dreitabige Excel-Datei nach ``REPORT_OUT_DIR``.
    """
    comp_code     = payload.get("comp_code",     "1000")
    customer_from = payload.get("customer_from", "0000000000") or "0000000000"
    customer_to   = payload.get("customer_to",   "9999999999") or "9999999999"
    keydate       = parse_date(payload.get("keydate"), default_today=True)
    keydate_str   = keydate.strftime("%Y%m%d")
    buckets       = [int(x) for x in str(payload.get("aging_buckets", "30,60,90")).split(",")]
    mandt         = os.getenv("SAP_CLIENT", "600")
    # SAP-on-ASE Tabellen liegen in einem Schema (Owner) - default 'SAPSR3'.
    # Fuer voll qualifizierten Namen 'DB.SCHEMA' kannst du z. B. SAP_DB_SCHEMA=SEQ.SAPSR3 setzen.
    schema = os.getenv("SAP_DB_SCHEMA", "SAPSR3")
    pfx = f"{schema}." if schema else ""
    log.info("FBL5N (SQL): Schema=%s Mandant=%s BUKRS=%s Kunde %s..%s Stichtag=%s",
             schema or "(kein)", mandt, comp_code, customer_from, customer_to, keydate_str)

    sql = f"""
        SELECT
            b.KUNNR,
            k.NAME1,
            b.BELNR,
            b.BLART,
            b.BLDAT,
            b.BUDAT,
            b.ZFBDT,
            b.WAERS,
            b.DMBTR,
            b.WRBTR,
            b.SGTXT,
            b.SHKZG
        FROM {pfx}BSID b
        LEFT JOIN {pfx}KNA1 k
               ON k.MANDT = b.MANDT
              AND k.KUNNR = b.KUNNR
        WHERE b.MANDT = ?
          AND b.BUKRS = ?
          AND b.KUNNR BETWEEN ? AND ?
          AND b.BUDAT <= ?
        ORDER BY b.KUNNR, b.BLDAT
    """
    items = []
    conn = sap_db.get_connection()
    try:
        cur = conn.cursor()
        cur.execute(sql, mandt, comp_code, customer_from, customer_to, keydate_str)
        for row in cur.fetchall():
            sign = -1 if (row[11] or "").strip() == "H" else 1
            betrag_hw = float(row[8] or 0) * sign
            betrag_bw = float(row[9] or 0) * sign
            items.append({
                "Kunde":         (row[0] or "").strip(),
                "Name":          (row[1] or "").strip(),
                "Belegnummer":   (row[2] or "").strip(),
                "Belegart":      (row[3] or "").strip(),
                "Belegdatum":    str(row[4] or ""),
                "Buchungsdatum": str(row[5] or ""),
                "Faelligkeit":   str(row[6] or ""),
                "Waehrung":      (row[7] or "").strip(),
                "Betrag (HW)":   round(betrag_hw, 2),
                "Betrag (BW)":   round(betrag_bw, 2),
                "Buchungstext":  (row[10] or "").strip(),
            })
    finally:
        conn.close()

    if not items:
        return "Keine offenen Debitorenposten gefunden - kein Report erzeugt."

    # ---- Altersbucket berechnen ----
    def bucket(due) -> str:
        try:
            d = parse_date(due, default_today=False)
        except Exception:
            return "unbekannt"
        days_overdue = (keydate - d).days
        if days_overdue < 0:
            return "nicht-faellig"
        last = 0
        for b in buckets:
            if days_overdue <= b:
                return f"{last+1}-{b} Tage"
            last = b
        return f">{buckets[-1]} Tage"

    for it in items:
        # ZFBDT (Basisdatum Faelligkeit) bevorzugt, sonst BUDAT als Fallback
        due = it["Faelligkeit"] if it["Faelligkeit"] else it["Buchungsdatum"]
        it["Bucket"] = bucket(due)

    # ---- Excel-Report schreiben ----
    fname = f"FBL5N_SQL_OP_Kunden_{comp_code}_{keydate_str}_{datetime.now().strftime('%H%M%S')}.xlsx"
    fpath = REPORT_OUT_DIR / fname
    _write_sql_open_items_xlsx(fpath, items, comp_code, keydate, buckets, mandt)

    total = sum(it["Betrag (HW)"] for it in items)
    return (f"FBL5N (SQL): {len(items)} OP, Gesamt {total:,.2f}. "
            f"Report: {fpath.name}")


def _write_sql_open_items_xlsx(path, items, comp_code, keydate, buckets, mandt) -> None:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill

    wb = Workbook()

    # Tab 1: Detail
    ws = wb.active
    ws.title = "Offene Posten"
    headers = ["Kunde", "Name", "Belegnummer", "Belegart", "Belegdatum", "Buchungsdatum",
               "Faelligkeit", "Bucket", "Waehrung", "Betrag (HW)", "Betrag (BW)", "Buchungstext"]
    ws.append(headers)
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0a66c2")
    for it in items:
        ws.append([it.get(h, "") for h in headers])
    for i in range(1, len(headers)+1):
        ws.column_dimensions[chr(64+i)].width = 16

    # Tab 2: Altersanalyse
    pivot = wb.create_sheet("Altersanalyse")
    bucket_labels = ["nicht-faellig", f"1-{buckets[0]} Tage"]
    last = buckets[0]
    for b in buckets[1:]:
        bucket_labels.append(f"{last+1}-{b} Tage"); last = b
    bucket_labels += [f">{buckets[-1]} Tage", "unbekannt"]

    by_bucket = {b: 0.0 for b in bucket_labels}
    by_bucket_count = {b: 0 for b in bucket_labels}
    for it in items:
        b = it.get("Bucket", "unbekannt")
        if b not in by_bucket:
            by_bucket[b] = 0.0; by_bucket_count[b] = 0
        by_bucket[b] += it["Betrag (HW)"]
        by_bucket_count[b] += 1

    pivot.append(["Altersklasse", "Anzahl Posten", "Summe HW"])
    for cell in pivot[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0a66c2")
    for b in bucket_labels:
        if by_bucket_count[b] > 0:
            pivot.append([b, by_bucket_count[b], round(by_bucket[b], 2)])
    pivot.append(["GESAMT", sum(by_bucket_count.values()), round(sum(by_bucket.values()), 2)])
    pivot[pivot.max_row][0].font = Font(bold=True)
    for col, width in zip("ABC", [22, 16, 16]):
        pivot.column_dimensions[col].width = width

    # Tab 3: Info
    meta = wb.create_sheet("Info")
    meta["A1"] = "Bericht"; meta["B1"] = "Offene Posten Kunden (SQL/Sybase ASE)"
    meta["A2"] = "Datenquelle"; meta["B2"] = "BSID + KNA1 ueber ODBC"
    meta["A3"] = "Mandant"; meta["B3"] = mandt
    meta["A4"] = "Buchungskreis"; meta["B4"] = comp_code
    meta["A5"] = "Stichtag"; meta["B5"] = keydate.strftime("%d.%m.%Y")
    meta["A6"] = "Erzeugt"; meta["B6"] = datetime.now().strftime("%d.%m.%Y %H:%M:%S")
    meta["A7"] = "Anzahl Posten"; meta["B7"] = len(items)
    meta["A8"] = "Altersklassen"; meta["B8"] = ", ".join(str(b) for b in buckets) + " Tage"
    for row in meta["A1":"A8"]:
        for cell in row:
            cell.font = Font(bold=True)
    meta.column_dimensions["A"].width = 22
    meta.column_dimensions["B"].width = 50

    wb.save(path)


# ---------------------------------------------------------------------------
# Diagnose: ASE-Ping
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Web-Pivot fuer Offene Posten Kunden (HTML)
# ---------------------------------------------------------------------------
def _write_pivot_html(path, items, comp_code, keydate, buckets, mandt):
    """Erzeugt eine Pivot-HTML-Tabelle: Kunde x Bucket, Summe Betrag (HW)."""
    # Bucket-Labels in sinnvoller Reihenfolge
    labels = ["nicht-faellig", f"1-{buckets[0]} Tage"]
    last = buckets[0]
    for b in buckets[1:]:
        labels.append(f"{last+1}-{b} Tage")
        last = b
    labels.append(f">{buckets[-1]} Tage")
    # "unbekannt" nur anhaengen wenn vorhanden
    if any(it.get("Bucket") == "unbekannt" for it in items):
        labels.append("unbekannt")

    # Pivot aufbauen
    pivot = {}     # (Kunde, Name) -> {bucket: summe}
    col_tot = {b: 0.0 for b in labels}
    grand = 0.0
    for it in items:
        key = (it["Kunde"], it["Name"])
        if key not in pivot:
            pivot[key] = {b: 0.0 for b in labels}
        b = it.get("Bucket", "unbekannt")
        if b not in pivot[key]:
            pivot[key][b] = 0.0
            col_tot.setdefault(b, 0.0)
        v = float(it.get("Betrag (HW)", 0) or 0)
        pivot[key][b] += v
        col_tot[b] += v
        grand += v

    def fmt(x):
        if not x: return ""
        return f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    rows = []
    for (kunde, name) in sorted(pivot.keys()):
        cells = "".join(f"<td class='num'>{fmt(pivot[(kunde,name)].get(b,0))}</td>" for b in labels)
        row_total = sum(pivot[(kunde,name)].values())
        rows.append(
            f"<tr><td>{kunde}</td><td>{name}</td>{cells}"
            f"<td class='num total'>{fmt(row_total)}</td></tr>"
        )

    total_row = (
        "<tr class='gtotal'><td colspan='2'>Gesamtergebnis</td>"
        + "".join(f"<td class='num'>{fmt(col_tot[b])}</td>" for b in labels)
        + f"<td class='num'>{fmt(grand)}</td></tr>"
    )

    header_buckets = "".join(f"<th>{b}</th>" for b in labels)
    html = f"""<!doctype html>
<html lang="de">
<head>
<meta charset="utf-8">
<title>Offene Posten Kunden - Pivot</title>
<style>
  body {{ margin:0; padding:20px; background:#f6f7f9; color:#1a1a1a;
    font-family:-apple-system,"Segoe UI",Roboto,Arial,sans-serif; font-size:13px; }}
  h1 {{ font-size:20px; margin:0 0 4px 0; }}
  .meta {{ color:#666; font-size:12px; margin-bottom:18px; }}
  table {{ border-collapse:collapse; background:#fff; box-shadow:0 1px 3px rgba(0,0,0,.06); }}
  th, td {{ border:1px solid #e3e5e8; padding:6px 10px; text-align:left; }}
  th {{ background:#f3f4f6; font-weight:600; font-size:12px; }}
  thead tr:first-child th {{ background:#0a66c2; color:#fff; }}
  td.num {{ text-align:right; font-variant-numeric:tabular-nums; }}
  td.total {{ font-weight:600; background:#f9fafb; }}
  tr.gtotal td {{ background:#0a66c2; color:#fff; font-weight:700; }}
  tr:hover td:not(.gtotal) {{ background:#f9fafb; }}
  .summary {{ display:flex; gap:18px; margin-bottom:14px; flex-wrap:wrap; }}
  .summary .box {{ background:#fff; border:1px solid #e3e5e8; padding:10px 16px; border-radius:8px; }}
  .summary .v {{ font-size:18px; font-weight:700; color:#0a66c2; }}
  .summary .l {{ font-size:11px; color:#666; }}
</style>
</head>
<body>
<h1>Offene Posten Kunden</h1>
<div class="meta">
  Buchungskreis <b>{comp_code}</b> &middot; Mandant <b>{mandt}</b> &middot;
  Stichtag <b>{keydate.strftime("%d.%m.%Y")}</b> &middot;
  Erzeugt {datetime.now().strftime("%d.%m.%Y %H:%M:%S")}
</div>
<div class="summary">
  <div class="box"><div class="v">{len(items)}</div><div class="l">Posten</div></div>
  <div class="box"><div class="v">{len(pivot)}</div><div class="l">Kunden</div></div>
  <div class="box"><div class="v">{fmt(grand)}</div><div class="l">Gesamt EUR (HW)</div></div>
</div>
<table>
  <thead>
    <tr>
      <th colspan="2" style="background:#0958a8">Summe von Betrag (HW)</th>
      <th colspan="{len(labels)}">Bucket</th>
      <th></th>
    </tr>
    <tr>
      <th>Kunde</th><th>Name</th>
      {header_buckets}
      <th>Gesamtergebnis</th>
    </tr>
  </thead>
  <tbody>
    {''.join(rows)}
    {total_row}
  </tbody>
</table>
</body>
</html>"""
    with open(path, "w", encoding="utf-8") as f:
        f.write(html)


# ---------------------------------------------------------------------------
# SD / Queue -- SD-Rechnung anlegen (Antrag in Queue-Datei, ohne RFC SDK)
# ---------------------------------------------------------------------------
def queue_sd_invoice_create(task, payload):
    """
    Schreibt eine SD-Rechnungs-Anforderung als JSON in den Queue-Ordner.
    Wird benoetigt, solange kein NW RFC SDK installiert ist - der Antrag
    kann dann manuell via LSMW oder VF01-Massenupload importiert werden.

    Erwartete Payload-Felder:
        doc_date         Datum YYYYMMDD oder 'today'
        amount           Betrag (Dezimal)
        customer         Kundennummer (10 Stellen)
        plant            Werk
        po_reference     Auftragsbezeichnung / Bestellnummer Kunde
        service_type     Leistungsart / Material
        currency         Waehrung (EUR, USD, ...)
        payment_terms    Zahlungsbedingung (z. B. 0001)
        tax_code         Steuerkennzeichen (z. B. A1)
    """
    import json
    from pathlib import Path as _P

    keydate = parse_date(payload.get("doc_date"), default_today=True)
    record = {
        "_id":            datetime.now().strftime("%Y%m%d_%H%M%S"),
        "_created":       datetime.now().isoformat(timespec="seconds"),
        "_status":        "pending",
        "doc_date":       keydate.strftime("%Y%m%d"),
        "amount":         payload.get("amount", ""),
        "customer":       payload.get("customer", ""),
        "plant":          payload.get("plant", ""),
        "po_reference":   payload.get("po_reference", ""),
        "service_type":   payload.get("service_type", ""),
        "currency":       payload.get("currency", "EUR"),
        "payment_terms":  payload.get("payment_terms", ""),
        "tax_code":       payload.get("tax_code", ""),
    }

    # Pflichtfeld-Check
    missing = [k for k in ("amount", "customer") if not record[k]]
    if missing:
        raise RuntimeError(f"Pflichtfelder fehlen: {missing}")

    queue_dir = _P(os.getenv("QUEUE_OUT_DIR", REPORT_OUT_DIR.parent / "queue"))
    queue_dir.mkdir(parents=True, exist_ok=True)
    fname = f"sd_invoice_{record['_id']}.json"
    fpath = queue_dir / fname
    with open(fpath, "w", encoding="utf-8") as f:
        json.dump(record, f, indent=2, ensure_ascii=False)

    # CSV-Sammeltabelle fortschreiben (LSMW-tauglich)
    import csv
    csv_path = queue_dir / "sd_invoices_queue.csv"
    is_new = not csv_path.exists()
    with open(csv_path, "a", encoding="utf-8", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(record.keys()))
        if is_new:
            w.writeheader()
        w.writerow(record)

    return (f"SD-Rechnungsantrag aufgenommen: Kunde {record['customer']}, "
            f"Betrag {record['amount']} {record['currency']}, "
            f"Datum {record['doc_date']}. Datei: {fname}")


# ---------------------------------------------------------------------------
# SD / BAPI -- SD-Rechnung via BAPI_SALESORDER_CREATEFROMDAT2 (braucht pyrfc)
# ---------------------------------------------------------------------------
def bapi_sd_invoice_create(task, payload):
    """
    Erstellt einen SD-Auftrag (= Vorstufe einer Rechnung) via BAPI.
    Benoetigt installierten NW RFC SDK und pyrfc.

    Erwartete Payload-Felder: siehe queue_sd_invoice_create.
    Zusaetzlich optional:
        doc_type         Auftragsart, default 'TA' (Standardauftrag)
                          'L2' = Lastschriftanforderung
                          'G2' = Gutschriftanforderung
        sales_org        Verkaufsorganisation, default '1000'
        distr_chan       Vertriebsweg, default '10'
        division         Sparte, default '00'
        item_category    Positionstyp, default 'TAD' (Service)
    """
    conn = _rfc_connection()
    try:
        keydate = parse_date(payload.get("doc_date"), default_today=True)
        order_header = {
            "DOC_TYPE":   payload.get("doc_type",   "TA"),
            "SALES_ORG":  payload.get("sales_org",  "1000"),
            "DISTR_CHAN": payload.get("distr_chan", "10"),
            "DIVISION":   payload.get("division",   "00"),
            "PURCH_NO_C": payload.get("po_reference", "")[:35],
            "DOC_DATE":   keydate.strftime("%Y%m%d"),
            "CURRENCY":   payload.get("currency", "EUR"),
            "PMNTTRMS":   payload.get("payment_terms", ""),
        }
        order_partners = [{"PARTN_ROLE": "AG", "PARTN_NUMB": payload.get("customer", "")}]
        order_items = [{
            "ITM_NUMBER":  "000010",
            "MATERIAL":    payload.get("service_type", ""),
            "PLANT":       payload.get("plant", ""),
            "TARGET_QTY":  1,
            "TARGET_QU":   payload.get("unit", "LE"),
            "ITEM_CATEG":  payload.get("item_category", "TAD"),
            "TAX_CLASS1":  payload.get("tax_code", ""),
        }]
        order_conditions = [{
            "ITM_NUMBER":  "000010",
            "COND_TYPE":   "PR00",
            "COND_VALUE":  float(payload.get("amount", 0)),
            "CURRENCY":    payload.get("currency", "EUR"),
        }]
        result = conn.call(
            "BAPI_SALESORDER_CREATEFROMDAT2",
            ORDER_HEADER_IN=order_header,
            ORDER_PARTNERS=order_partners,
            ORDER_ITEMS_IN=order_items,
            ORDER_CONDITIONS_IN=order_conditions,
        )
        errs = [r for r in result.get("RETURN", []) if r["TYPE"] in ("E", "A")]
        if errs:
            raise RuntimeError("BAPI-Fehler: " + "; ".join(r["MESSAGE"] for r in errs))
        conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
        salesdoc = result.get("SALESDOCUMENT") or "(keine Nummer)"
        return f"SD-Auftrag erstellt: Belegnummer {salesdoc} - Folgeschritt: VF01 zur Rechnung."
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# SD / BAPI -- Mehrfach-Positionen: SD-Auftrag + Sofortverrechnung (VF01)
# ---------------------------------------------------------------------------
def bapi_sd_invoice_create_multi(task, payload):
    """
    Erstellt einen SD-Auftrag mit beliebig vielen Positionen und ruft
    anschliessend BAPI_BILLINGDOC_CREATEMULTIPLE auf.

    Payload-Felder:
        customer        Kundennummer (Sold-To)
        sales_org       Verkaufsorganisation  (default ZTA)
        doc_type        Auftragsart            (default C060)
        distr_chan      Vertriebsweg           (default 10)
        division        Sparte                 (default 10)
        sales_office    Verkaufsbüro           (default 1000)
        sales_group     Verkaufsgruppe         (default 1000)
        material        Materialnummer         (default 000000000000000013)
        plant           Werk                   (default 0435)
        currency        Waehrung               (default EUR)
        payment_terms   Zahlungsbedingung      (default '0000')
        tax_code        MWSt-Kennzeichen (MWSKZ; default Z4)
        doc_date        Belegdatum YYYYMMDD    (default heute)
        items           Liste von Positionen:
            item_nr      z. B. '000010', '000020', …
            buchungstext Kurztext (max 40 Zeichen)
            betrag       Wert in Waehrung
    """
    # BCD-Bug-Workaround: _fill_bcd() belegt alle numerischen Felder mit 0 vor,
    # damit pyrfc keine leeren BCD-Strings (Decimal("")) bekommt. Kein config-Parameter nötig.
    sap_auth = payload.get("_sap_auth") or payload.get("_sap_conn")
    try:
        conn = _rfc_connection_with_auth(sap_auth)
    except Exception as _conn_exc:
        if "RFC_NO_AUTHORITY" in str(_conn_exc) and "RFCPING" in str(_conn_exc):
            sys_id    = (sap_auth or {}).get("sap_system", "").upper() or "SAP"
            user_disp = (sap_auth or {}).get("user") or (sap_auth or {}).get("sap_username", "?")
            log.warning(
                "IC-Buchung: %s hat keine S_RFC für RFCPING auf %s → Fallback Service-Account.",
                user_disp, sys_id,
            )
            conn = _rfc_connection_service_account(sap_auth)
        else:
            raise
    try:
        from pyrfc import Decimal  # pyrfc-eigener Decimal-Typ (= Python decimal.Decimal)

        D0 = Decimal("0")

        # RFC-Feldtypen die KEINE numerischen Standardwerte brauchen:
        # CHAR=0, DATE=1, TIME=3, BYTE=4, TABLE=5, NULL=14,
        # ABAPOBJECT=16, STRUCTURE=17, STRING=29, XSTRING=30
        _NON_NUMERIC = frozenset([0, 1, 3, 4, 5, 14, 16, 17, 29, 30])

        def _fill_bcd(conn, rows, func_name, param_name):
            """Setzt alle numerischen Felder auf "0" (pyrfc-Bug-Workaround).
            "0" wird von pyrfc für BCD, NUM, FLOAT, INT, DECF akzeptiert.
            Wirft Exception wenn get_function_description fehlschlägt."""
            desc  = conn.get_function_description(func_name)
            # pyrfc 3.3: parameters ist eine Liste von dicts (nicht Objekte)
            param = next((p for p in desc.parameters if p['name'] == param_name), None)
            if not param:
                log.warning("_fill_bcd: Parameter %s nicht in %s gefunden", param_name, func_name)
                return rows
            # Diagnose: alle Keys im Parameter-Dict loggen
            if isinstance(param, dict):
                log.info("_fill_bcd %s.%s param-keys: %s", func_name, param_name, list(param.keys()))
            type_desc = param.get('type_description') if isinstance(param, dict) else getattr(param, 'type_description', None)
            if not type_desc:
                log.warning("_fill_bcd: %s.%s – keine type_description (param-keys: %s)",
                            func_name, param_name,
                            list(param.keys()) if isinstance(param, dict) else type(param))
                return rows
            try:
                fields_iter = list(type_desc.fields)
            except Exception as e:
                log.error("_fill_bcd: Fehler bei type_desc.fields für %s.%s: %s", func_name, param_name, e)
                return rows
            log.info("_fill_bcd %s.%s: type_desc hat %d Felder", func_name, param_name, len(fields_iter))
            num_fields = []
            for fld in fields_iter:
                ft = fld.get('field_type') if isinstance(fld, dict) else getattr(fld, 'field_type', None)
                try:
                    ft_int = int(ft)
                except (TypeError, ValueError):
                    ft_int = -1
                fname = fld['name'] if isinstance(fld, dict) else fld.name
                # Alles was NICHT ein bekannter nicht-numerischer Typ ist → "0"
                if ft_int not in _NON_NUMERIC and ft_int >= 0:
                    num_fields.append(fname)
                elif ft_int < 0:
                    # Unbekannter Typ: String-Fallback
                    ft_str = str(ft).upper()
                    if any(k in ft_str for k in ('BCD', 'NUM', 'FLOAT', 'INT', 'DECF')):
                        num_fields.append(fname)
            log.info("_fill_bcd %s.%s: %d numerische Felder → '%s'…",
                     func_name, param_name, len(num_fields),
                     ", ".join(num_fields[:5]))
            for row in rows:
                for fn in num_fields:
                    if fn not in row or row[fn] == "" or row[fn] is None:
                        row[fn] = "0"
            return rows

        _BAPI = "BAPI_SALESORDER_CREATEFROMDAT2"

        # Datum: posting_date (DD.MM.YYYY) oder doc_date (YYYYMMDD)
        raw_date = payload.get("posting_date") or payload.get("doc_date")
        keydate = parse_date(raw_date, default_today=True)
        if raw_date and "." in str(raw_date):
            parts = str(raw_date).split(".")
            keydate_str = f"{parts[2]}{parts[1]}{parts[0]}" if len(parts) == 3 else keydate.strftime("%Y%m%d")
        else:
            keydate_str = keydate.strftime("%Y%m%d")

        currency = payload.get("currency", "EUR")
        material = payload.get("material", "000000000000000013")
        plant    = payload.get("plant",    "C060")
        items_in = payload.get("items", [])

        order_header = {
            "DOC_TYPE":   payload.get("doc_type",     "ZTA"),
            "SALES_ORG":  payload.get("sales_org",    "C060"),
            "DISTR_CHAN": payload.get("distr_chan",   "10"),
            "DIVISION":   payload.get("division",     "10"),
            "SALES_OFF":  payload.get("sales_office", "1000"),
            "SALES_GRP":  payload.get("sales_group",  "100"),
            "DOC_DATE":   keydate_str,
            "CURRENCY":   currency,
            "PMNTTRMS":   payload.get("payment_terms", ""),
            "INCOTERMS1": payload.get("inco1", "FCA"),
            "INCOTERMS2": payload.get("inco2", "Germany"),
            "ORD_REASON": payload.get("augru", "Z06"),
            "PURCH_NO_C": payload.get("bstkd", "Service Level Agreement")[:35],
            "PRICE_DATE": keydate_str,
        }
        order_partners = [
            {"PARTN_ROLE": "AG", "PARTN_NUMB": str(payload.get("customer", ""))},
            {"PARTN_ROLE": "WE", "PARTN_NUMB": str(payload.get("customer", ""))},
        ]

        order_items      = []
        order_conditions = []
        order_text       = []

        for i, pos in enumerate(items_in):
            item_nr = str((i + 1) * 10).zfill(6)
            betrag  = Decimal(str(pos.get("betrag", 0) or 0))
            text    = str(pos.get("buchungstext", ""))[:40]
            taxm1   = str(pos.get("taxm1", payload.get("taxm1", "0")))
            ktgrm   = str(pos.get("ktgrm", payload.get("ktgrm", "")))

            item_row = {
                "ITM_NUMBER": item_nr,
                "MATERIAL":   material,
                "PLANT":      plant,
                "TARGET_QTY": Decimal("1"),  # BCD-Feld: Decimal
                "TARGET_QU":  "PC",
                "ITEM_CATEG": payload.get("item_category", "ZTAD"),
                "SHORT_TEXT": text,
                "CUST_MAT22": payload.get("kdmat", ""),
            }
            if taxm1:
                item_row["TAX_CLASS1"] = taxm1
            if ktgrm:
                item_row["MATL_GRP_4"] = ktgrm
            order_items.append(item_row)

            order_conditions.append({
                "ITM_NUMBER": item_nr,
                "COND_TYPE":  "PR00",
                "COND_VALUE": betrag,          # BCD-Feld: Decimal
                "CURRENCY":   currency,
                "COND_P_UNT": Decimal("1"),    # BCD-Feld: Decimal
                "COND_UNIT":  "PC",
            })
            order_text.append({
                "ITM_NUMBER": item_nr,
                "TEXT_ID":    "ARKTX",
                "LANGU":      "DE",
                "FORMAT_COL": "*",
                "TEXT_LINE":  text,
            })

        # BCD-Felder auffüllen: zuerst explizite Decimal-Werte (oben gesetzt),
        # dann _fill_bcd für alle weiteren unbekannten BCD-Felder in der Struktur
        _hdr_list        = _fill_bcd(conn, [order_header],    _BAPI, "ORDER_HEADER_IN")
        order_header     = _hdr_list[0] if _hdr_list else order_header
        order_items      = _fill_bcd(conn, order_items,      _BAPI, "ORDER_ITEMS_IN")
        order_conditions = _fill_bcd(conn, order_conditions, _BAPI, "ORDER_CONDITIONS_IN")
        order_partners   = _fill_bcd(conn, order_partners,   _BAPI, "ORDER_PARTNERS")

        # Diagnose: alle Felder mit "" oder None loggen (potenzielle BCD-Fehlerquelle)
        def _log_empty(name, rows_or_struct):
            lst = rows_or_struct if isinstance(rows_or_struct, list) else [rows_or_struct]
            for i, row in enumerate(lst):
                empties = [k for k, v in row.items() if v == "" or v is None]
                if empties:
                    log.warning("BAPI-Diagnose %s[%d] leere Felder: %s", name, i, empties)
        _log_empty("ORDER_HEADER_IN", order_header)
        _log_empty("ORDER_ITEMS_IN", order_items)
        _log_empty("ORDER_CONDITIONS_IN", order_conditions)
        _log_empty("ORDER_PARTNERS", order_partners)

        result = conn.call(
            _BAPI,
            ORDER_HEADER_IN=order_header,
            ORDER_PARTNERS=order_partners,
            ORDER_ITEMS_IN=order_items,
            ORDER_CONDITIONS_IN=order_conditions,
            ORDER_TEXT=order_text,
        )

        errs = [r for r in result.get("RETURN", []) if r["TYPE"] in ("E", "A")]
        if errs:
            conn.call("BAPI_TRANSACTION_ROLLBACK")
            raise RuntimeError("BAPI Auftrag-Fehler: " + "; ".join(r["MESSAGE"] for r in errs))

        conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
        salesdoc = result.get("SALESDOCUMENT") or ""
        if not salesdoc:
            raise RuntimeError("BAPI hat keine Auftragsnummer zurückgegeben.")

        # Sofort verrechnen: Faktura anlegen
        billing_result = conn.call(
            "BAPI_BILLINGDOC_CREATEMULTIPLE",
            BILLINGDATAIN=[{
                "REF_DOC":      salesdoc,
                "REF_DOC_CA":   "C",
                "BILL_DATE":    keydate.strftime("%Y%m%d"),
            }],
        )
        conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")

        bill_docs = billing_result.get("BILLINGDOCUMENTITEM", [])
        invoice_nr = bill_docs[0].get("BILL_DOC", "") if bill_docs else ""

        all_msgs = result.get("RETURN", []) + billing_result.get("RETURN", [])
        return {
            "status":       "ok",
            "sales_order":  salesdoc,
            "invoice_nr":   invoice_nr,
            "result":       {"RETURN": all_msgs},
        }
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# SD / GUI -- SD-Rechnung via SAP GUI Scripting (VA01/VF01) - VBA-portierbar
# ---------------------------------------------------------------------------
def gui_sd_invoice_create(task, payload):
    """
    Erstellt eine SD-Rechnung via SAP GUI Scripting (Single-Item, Legacy).
    Haengt sich bevorzugt an eine laufende SAP-GUI-Session (VBA-Ansatz).
    """
    # Legacy-Payload-Format (sap_user/sap_password) → _sap_auth normalisieren
    sap_auth = payload.get("_sap_auth") or {
        "user":   payload.get("sap_user", ""),
        "passwd": payload.get("sap_password", ""),
        "client": payload.get("sap_client", ""),
        "lang":   "EN",
    }
    safe_payload = {k: v for k, v in payload.items() if not k.startswith("sap_")}
    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    try:
        from gui_scripts.sd_invoice import record_invoice  # lazy import
        return record_invoice(session, safe_payload)
    finally:
        if should_close:
            try:
                connection.CloseSession(session.Id)
            except Exception:
                pass


# ---------------------------------------------------------------------------
# SD / GUI -- Multi-Position SD-Rechnung (VBA-Portierung: VA01 + Faktura)
# ---------------------------------------------------------------------------
def gui_sd_invoice_create_multi(task, payload):
    """
    Erstellt eine SD-Rechnung mit beliebig vielen Positionen via SAP GUI Scripting.

    Ablauf:
        1. GUI-Session öffnen  → VA01 (Auftrag anlegen, multi-item)
        2. RFC Service-Account → BAPI_BILLINGDOC_CREATEMULTIPLE (Faktura)

    Umgeht den pyrfc 3.3 BCD-Bug bei BAPI_SALESORDER_CREATEFROMDAT2.
    Credentials kommen aus payload['_sap_auth'] (Cockpit-Anmeldefenster).
    """
    sap_auth = payload.get("_sap_auth") or payload.get("_sap_conn") or {}

    # GUI-Session: password-Key muss 'password' sein (nicht 'passwd' wie in RFC)
    creds = {
        "user":     sap_auth.get("user", ""),
        "password": sap_auth.get("passwd", ""),    # rechnung.html sendet 'passwd'
        "client":   sap_auth.get("client", ""),
        "lang":     sap_auth.get("lang", "DE"),
    }
    use_creds = creds if (creds["user"] and creds["password"]) else None

    # _sap_auth aus safe_payload entfernen (Logging-Schutz)
    safe_payload = {k: v for k, v in payload.items() if k != "_sap_auth"}

    # Schutz gegen vertauschte sales_org / doc_type aus altem localStorage-Cache
    # (alter Bug: Auftragsart-Feld enthielt "C060" und VKOrg enthielt "ZTA")
    _sorg = safe_payload.get("sales_org", "")
    _dtype = safe_payload.get("doc_type", "")
    if _sorg in ("ZTA", "ZG2") and _dtype not in ("ZTA", "ZG2"):
        log.warning(
            "Payload-Korrektur: sales_org='%s' und doc_type='%s' waren vertauscht "
            "(veralteter localStorage-Cache). Tausche → sales_org='%s', doc_type='%s'.",
            _sorg, _dtype, _dtype or "C060", _sorg,
        )
        safe_payload = dict(safe_payload)
        safe_payload["sales_org"] = _dtype or "C060"
        safe_payload["doc_type"]  = _sorg
    # Werk-Korrektur: 0435 ist falsch für C060-Aufträge (VBA-Referenz: C060)
    if safe_payload.get("plant") == "0435":
        log.warning("Payload-Korrektur: plant='0435' → 'C060' (veralteter Cache).")
        safe_payload = dict(safe_payload)
        safe_payload["plant"] = "C060"

    # ── Schritt 1: GUI → VA01 anlegen ────────────────────────────────────────
    # G-5: Session auf dem System des angemeldeten Benutzers (ashost aus _sap_auth)
    target_ashost = sap_auth.get("ashost", "")
    debug_mode    = bool(payload.get("debug", False))
    background    = bool(payload.get("background", True))   # Standard: Hintergrund

    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    if background:
        _hide_session_window(session)
    gui_result = {}
    gui_error  = None
    try:
        from gui_scripts.sd_invoice import record_invoice_multi, _StepTracer  # lazy import
        tracer     = _StepTracer(session)
        gui_result = record_invoice_multi(session, safe_payload, tracer=tracer)
    except Exception as exc:
        gui_error = str(exc)
        # Schritte aus dem Tracer holen (falls schon befüllt)
        try:
            steps = tracer.steps
        except NameError:
            steps = []
        # Im Debug-Modus: Schrittprotokoll zurückgeben, Fehler nicht weiterwerfen
        if debug_mode:
            return {
                "status":  "debug_error",
                "error":   gui_error,
                "steps":   steps,
            }
        raise
    finally:
        if should_close:
            try:
                connection.CloseSession(session.Id)
            except Exception:
                pass

    steps       = gui_result.get("steps", [])
    sales_order = gui_result.get("sales_order", "")
    invoice_nr  = gui_result.get("invoice_nr", "")

    # Im Debug-Modus: Schrittprotokoll zurückgeben, ohne Faktura anzulegen
    if debug_mode:
        return {
            "status":      "debug_ok",
            "sales_order": sales_order,
            "steps":       steps,
        }

    if not sales_order:
        raise RuntimeError(
            f"GUI-Schritt fehlgeschlagen – keine Auftragsnummer. Detail: {gui_result}"
        )

    # GUI hat Faktura bereits angelegt → BAPI-Fallback überspringen
    if invoice_nr:
        log.info("Faktura: SO %s → Rechnung %s (GUI)", sales_order, invoice_nr)
        return {
            "status":      "ok",
            "sales_order": sales_order,
            "invoice_nr":  invoice_nr,
            "result":      {"RETURN": []},
            "steps":       steps,
        }

    # ── Kein BAPI-Fallback für Faktura-Erstellung ────────────────────────────
    # BAPI_BILLINGDOC_CREATEMULTIPLE läuft unter Service-Account RFC_COFACE,
    # nicht unter dem angemeldeten SAP-GUI-Benutzer (HUEMMKMA).
    # Faktura-Erstellung MUSS über SAP GUI (VF01) erfolgen.
    # Wenn GUI-Billing leer → Fehlermeldung zurückgeben, kein BAPI-Fallback.
    log.warning(
        "Faktura: SO %s → GUI-Billing ohne Ergebnis (Faktura-Nr leer). "
        "BAPI-Fallback deaktiviert (würde falschen Benutzer RFC_COFACE verwenden).",
        sales_order,
    )
    return {
        "status":      "error",
        "sales_order": sales_order,
        "invoice_nr":  "",
        "result":      {"RETURN": [{"TYPE": "E", "MESSAGE": "GUI-Faktura-Erstellung fehlgeschlagen – bitte SAP-Log prüfen"}]},
        "steps":       steps,
    }


def gui_sd_invoice_from_excel(task, payload):
    """
    Batch-Rechnungserstellung aus Excel-Control-Sheet.

    Akzeptiert entweder:
      a) 'filepath' → liest Excel-Datei serverseitig via parse_control_sheet()
      b) 'rows'     → nimmt vorgelesene Zeilen (client-seitig geparst via SheetJS)

    Format der Zeilen in 'rows' (aus rechnung.html / SheetJS):
        customer     str   Kunden-Nr (Spalte A)
        name         str   Kundenname (Spalte B, info only)
        datum        str   MM/YYYY (Spalte C) → wird in letzten Tag konvertiert
        buchungstext str   Positionstext (Spalte D)
        betrag       float Betrag (Spalte E)
        leistungsart str   Leistungsart (Spalte F)
        currency     str   Währung (Spalte G, default EUR)
        zterm        str   Zahlungsbedingung (Spalte H, default 0001)
        mwst         int   MWSt-Code (Spalte I)
        invoice_nr   str   Vorhandene Nr. (Spalte J)
        status       str   Status (Spalte K) → 'ready created' → skip
        row          int   Zeilennummer (1-basiert, für Protokoll)

    Pflicht:
        _sap_auth    SAP-Credentials (wie bei GUI_SD_INVOICE_MULTI)

    Optional:
        debug    bool  → gibt nur ersten Nicht-Skip-Lauf zurück, bucht nicht

    Rückgabe:
        {
          'status':   'ok' | 'partial' | 'error'
          'total':    int
          'ok':       int
          'skipped':  int
          'errors':   int
          'results':  [{'row', 'customer', 'buchungstext', 'sales_order',
                         'error', 'skipped', 'steps'}]
        }
    """
    from gui_scripts.sd_invoice import (
        parse_control_sheet,
        record_invoice_from_control_sheet,
        _last_day_of_month,
        SKIP_STATUS,
    )

    sap_auth   = payload.get("_sap_auth") or payload.get("_sap_conn") or {}
    debug_mode = bool(payload.get("debug", False))

    # ── Zeilen beschaffen ────────────────────────────────────────────────────
    rows_raw = payload.get("rows")
    if rows_raw:
        # Vorgelesene Zeilen aus dem Browser (SheetJS) normalisieren
        rows: list[dict] = []
        for i, r in enumerate(rows_raw):
            customer = str(r.get("customer") or r.get("kunden_nr") or "").strip()
            if not customer:
                continue
            datum = str(r.get("datum") or "").strip()
            status_str = str(r.get("status") or "").strip().lower()
            mwst_raw = r.get("mwst") or r.get("mwst_code") or 0
            try:
                mwst = int(float(mwst_raw))
            except (ValueError, TypeError):
                mwst = 0
            try:
                betrag = float(r.get("betrag") or 0)
            except (ValueError, TypeError):
                betrag = 0.0

            row_dict = {
                "row":          r.get("row") or (i + 5),   # Standardmäßig ab Zeile 5
                "customer":     customer,
                "name":         str(r.get("name") or ""),
                "datum":        datum,
                "buchungstext": str(r.get("buchungstext") or "")[:40],
                "betrag":       betrag,
                "leistungsart": str(r.get("leistungsart") or "Management-Service"),
                "currency":     str(r.get("currency") or r.get("waehrung") or "EUR"),
                "zterm":        str(r.get("zterm") or r.get("payment_terms") or "0001"),
                "mwst":         mwst,
                "invoice_nr":   str(r.get("invoice_nr") or ""),
                "status":       str(r.get("status") or ""),
                "skip":         status_str in SKIP_STATUS,
                "posting_date": _last_day_of_month(datum) if datum else "",
            }
            rows.append(row_dict)
    elif payload.get("filepath"):
        rows = parse_control_sheet(payload["filepath"])
    else:
        raise ValueError("Entweder 'rows' (JSON-Array) oder 'filepath' muss angegeben werden.")

    if not rows:
        return {"status": "ok", "total": 0, "ok": 0, "skipped": 0, "errors": 0, "results": []}

    # ── GUI-Session aufbauen ────────────────────────────────────────────────
    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    try:
        run_rows = rows
        if debug_mode:
            # Debug: nur erster Nicht-Skip-Lauf
            run_rows = [r for r in rows if not r.get("skip")][:1]
        results = record_invoice_from_control_sheet(session, run_rows)
    finally:
        if should_close:
            try:
                connection.CloseSession(session.Id)
            except Exception:
                pass

    ok_count   = sum(1 for r in results if r.get("sales_order") and not r.get("error"))
    skip_count = sum(1 for r in results if r.get("skipped"))
    err_count  = sum(1 for r in results if r.get("error"))

    if err_count == 0:
        status = "ok"
    elif ok_count > 0:
        status = "partial"
    else:
        status = "error"

    return {
        "status":  status,
        "total":   len(results),
        "ok":      ok_count,
        "skipped": skip_count,
        "errors":  err_count,
        "results": results,
    }


def sql_ping(task: dict, payload: dict) -> str:
    """Health-Check der ASE-DB-Verbindung."""
    return sap_db.ping()


# ---------------------------------------------------------------------------
# MM / SQL -- Materialbelegliste MB51 aus Sybase ASE (MKPF + MSEG)
# ---------------------------------------------------------------------------
def sql_mb51(task: dict, payload: dict) -> str:
    """
    Liest Materialbelege (Warenbewegungen) direkt aus MKPF + MSEG via Sybase ASE.
    Entspricht dem Inhalt der SAP-Transaktion MB51.

    Payload-Parameter (alle optional):
        date_from    YYYYMMDD  Buchungsdatum von  (default: 01.01. aktuelles Jahr)
        date_to      YYYYMMDD  Buchungsdatum bis  (default: heute)
        werks        Werk-Filter (leer = alle)
        matnr        Material-Filter, Teilstring moeglich (leer = alle)
        bwart        Bewegungsart-Filter (leer = alle)
        out_path     Ausgabepfad  (default: C:\\DEV\\Tariff-Database\\MB51_<ts>.xlsx)
        max_rows     Zeilengrenze (default: 200000)
    """
    today = datetime.today()
    date_from = payload.get("date_from") or f"{today.year}0101"
    date_to   = payload.get("date_to")   or today.strftime("%Y%m%d")
    werks     = (payload.get("werks") or "").strip()
    matnr     = (payload.get("matnr") or "").strip()
    bwart     = (payload.get("bwart") or "").strip()
    max_rows  = int(payload.get("max_rows", 200000))
    mandt     = os.getenv("SAP_CLIENT", "600")
    schema    = os.getenv("SAP_DB_SCHEMA", "SAPSR3")
    pfx       = f"{schema}." if schema else ""

    ts       = today.strftime("%Y%m%d_%H%M%S")
    out_path = payload.get("out_path") or os.path.join(
        r"C:\DEV\Tariff-Database", f"MB51_{ts}.xlsx"
    )

    log.info("MB51 SQL: %s–%s  Werk=%s  Material=%s  BewArt=%s  Schema=%s",
             date_from, date_to, werks or "*", matnr or "*", bwart or "*", schema)

    sql = f"""
        SELECT TOP {max_rows}
            h.MBLNR   AS Belegnummer,
            h.MJAHR   AS Jahr,
            h.BUDAT   AS Buchungsdatum,
            h.BLDAT   AS Belegdatum,
            h.CPUDT   AS Erfassungsdatum,
            h.USNAM   AS Benutzer,
            h.TCODE   AS Transaktion,
            h.XBLNR   AS Referenzbeleg,
            h.BKTXT   AS Belegkopftext,
            i.ZEILE   AS Position,
            i.BWART   AS Bewegungsart,
            i.MATNR   AS Material,
            i.WERKS   AS Werk,
            i.LGORT   AS Lagerort,
            i.CHARG   AS Charge,
            i.MENGE   AS Menge,
            i.MEINS   AS Mengeneinheit,
            i.DMBTR   AS Betrag_HW,
            i.WAERS   AS Waehrung,
            i.EBELN   AS Bestellnummer,
            i.EBELP   AS Bestellposition,
            i.LIFNR   AS Lieferant,
            i.KUNNR   AS Kunde,
            i.KOSTL   AS Kostenstelle,
            i.AUFNR   AS Auftrag,
            i.SGTXT   AS Positionstext
        FROM {pfx}MKPF h
        JOIN {pfx}MSEG i
          ON h.MANDT = i.MANDT
         AND h.MBLNR = i.MBLNR
         AND h.MJAHR = i.MJAHR
        WHERE h.MANDT = ?
          AND h.BUDAT BETWEEN ? AND ?
    """
    params: list = [mandt, date_from, date_to]
    if werks:
        sql += "  AND i.WERKS = ?\n"; params.append(werks)
    if matnr:
        sql += "  AND i.MATNR LIKE ?\n"; params.append(f"%{matnr}%")
    if bwart:
        sql += "  AND i.BWART = ?\n"; params.append(bwart)
    sql += "  ORDER BY h.BUDAT DESC, h.MBLNR, i.ZEILE"

    conn = sap_db.get_connection()
    try:
        cur = conn.cursor()
        cur.execute(sql, params)
        columns = [desc[0] for desc in cur.description]
        rows = cur.fetchall()
    finally:
        conn.close()

    log.info("MB51: %d Zeilen gelesen.", len(rows))

    # --- Excel ---
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise RuntimeError("openpyxl fehlt: pip install openpyxl") from exc

    wb = Workbook()
    ws = wb.active
    ws.title = "MB51"

    hdr_fill = PatternFill("solid", fgColor="1F4E79")
    hdr_font = Font(bold=True, color="FFFFFF", size=10)
    for ci, col in enumerate(columns, 1):
        c = ws.cell(row=1, column=ci, value=col)
        c.fill = hdr_fill; c.font = hdr_font
        c.alignment = Alignment(horizontal="center")

    date_cols = {"Buchungsdatum", "Belegdatum", "Erfassungsdatum"}
    for ri, row in enumerate(rows, 2):
        for ci, val in enumerate(row, 1):
            if columns[ci - 1] in date_cols and val:
                try:
                    val = datetime.strptime(str(val).strip(), "%Y%m%d").strftime("%d.%m.%Y")
                except (ValueError, TypeError):
                    pass
            ws.cell(row=ri, column=ci, value=val)

    for ci, col in enumerate(columns, 1):
        sample = [str(ws.cell(row=r, column=ci).value or "") for r in range(2, min(len(rows)+2, 52))]
        w = max(len(col), *(len(s) for s in sample), 8)
        ws.column_dimensions[get_column_letter(ci)].width = min(w + 2, 40)

    ws2 = wb.create_sheet("Abfrage-Info")
    for label, val in [
        ("Datum von", date_from), ("Datum bis", date_to),
        ("Werk", werks or "(alle)"), ("Material", matnr or "(alle)"),
        ("Bewegungsart", bwart or "(alle)"), ("Mandant", mandt),
        ("Schema", schema), ("Zeilen gesamt", len(rows)),
        ("Erstellt am", today.strftime("%d.%m.%Y %H:%M:%S")),
    ]:
        ws2.append([label, val])

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    wb.save(out_path)
    log.info("Gespeichert: %s", out_path)

    return (f"MB51-Export: {len(rows)} Warenbewegungen "
            f"({date_from}–{date_to}) gespeichert unter {out_path}")


# G-89 (2026-10-27, Nutzer-Wunsch): Wareneingang-Reiter im US-Tariff-
# Cockpit "wie die SAP-Transaktion MB51" - JSON-Variante von sql_mb51()
# oben (dort Excel-Export). Gleiche Tabellen/Felder (MKPF+MSEG via
# sap_db/Sybase-ASE-Direktzugriff, kein RFC noetig fuer die Bewegungsdaten
# selbst), zusaetzlich MAKT/LFA1-Texte ueber dieselbe ASE-Verbindung
# nachgeladen (Standardtabellen, ueber denselben Schema-Zugriff erreichbar
# wie MKPF/MSEG - kein RFC-Umweg noetig). Default-Bewegungsart im Frontend
# ist "101" (Wareneingang zum Bestellung), hier aber generisch per BWART-
# Parameter filterbar (leer = alle, wie in sql_mb51).
def goods_receipt_report(task: dict, payload: dict) -> dict:
    """
    Wareneingang / Materialbelege (wie SAP-Transaktion MB51), aus MKPF+MSEG
    via Sybase-ASE-Direktzugriff gelesen.

    Payload-Felder:
        date_from   str  Buchungsdatum (BUDAT) von, YYYYMMDD (default: 01.01. akt. Jahr)
        date_to     str  Buchungsdatum (BUDAT) bis, YYYYMMDD (default: heute)
        werks       str  Werk-Filter (leer = alle)
        matnr       str  Material-Filter, Teilstring (leer = alle)
        bwart       str  Bewegungsart-Filter (leer = alle, kommagetrennte
                          Liste moeglich, z. B. "101,102" fuer Wareneingang
                          oder "601,602" fuer Warenausgang/Verkauf an Kunden
                          ohne Bezug, siehe Nutzer-Rueckfrage 2026-10-27)
        lifnr       str  Lieferanten-Filter (leer = alle)
        kunnr       str  Kunden-Filter (leer = alle; relevant bei BWART
                          601/602 - "beim Verkauf an dem Kunden", da dort
                          KUNNR statt LIFNR auf dem Materialbeleg gefuellt
                          ist)
        maxrows     int  max. Datensaetze (default 5000)

    Returns:
        {"rows": [...], "meta": {...}, "status": "ok"} bzw.
        {"status": "error", "message": "..."} bei Fehlern.
    """
    try:
        date_from = (payload.get("date_from") or "").strip()
        date_to   = (payload.get("date_to") or "").strip()
        werks     = (payload.get("werks") or "").strip()
        matnr_f   = (payload.get("matnr") or "").strip()
        bwart     = (payload.get("bwart") or "").strip()
        lifnr_f   = (payload.get("lifnr") or "").strip()
        # G-89 Nachtrag (2026-10-27, Nutzer-Wunsch): "und beim Verkauf an
        # dem Kunden 601 und 602" (korrigiert vom Nutzer, urspruenglich
        # 501/502 genannt) - Materialbelege mit Warenausgang an Kunden
        # (BWART 601/602) fuellen KUNNR statt LIFNR; derselbe Reiter/
        # dieselbe Tabelle wird dafuer wiederverwendet (siehe KNA1-Lookup
        # unten), nur mit eigenem optionalem Kunden-Filter.
        kunnr_f   = (payload.get("kunnr") or "").strip()
        # G-102 (2026-11-02, Nutzer-Wunsch): EBELN-Filter (kommagetrennte
        # Liste von Bestellnummern) - Alternative zum unsicheren WERKS-
        # Filter, um Materialbelege praezise auf bereits per RFC/BUKRS
        # bekannte Bestellungen einzugrenzen (siehe
        # us_tariff_goods_receipt_import_by_bukrs() im Orchestrator).
        ebeln_f   = (payload.get("ebeln") or "").strip()
        maxrows   = int(payload.get("maxrows", 5000))

        today = datetime.today()
        if not date_from:
            date_from = f"{today.year}0101"
        if not date_to:
            date_to = today.strftime("%Y%m%d")

        mandt  = os.getenv("SAP_CLIENT", "600")
        schema = os.getenv("SAP_DB_SCHEMA", "SAPSR3")
        pfx    = f"{schema}." if schema else ""

        sql = f"""
            SELECT TOP {maxrows}
                h.MBLNR, h.MJAHR, h.BUDAT, h.BLDAT, h.XBLNR, h.BKTXT,
                i.ZEILE, i.BWART, i.MATNR, i.WERKS, i.LGORT, i.CHARG,
                i.MENGE, i.MEINS, i.DMBTR, i.WAERS, i.EBELN, i.EBELP,
                i.LIFNR, i.KUNNR, i.SGTXT
            FROM {pfx}MKPF h
            JOIN {pfx}MSEG i
              ON h.MANDT = i.MANDT
             AND h.MBLNR = i.MBLNR
             AND h.MJAHR = i.MJAHR
            WHERE h.MANDT = ?
              AND h.BUDAT BETWEEN ? AND ?
        """
        # G-89 Nachtrag (2026-10-27, Nutzer-Wunsch): "Wareneingang nur
        # Bewegungsart 101 and 102" - BWART akzeptiert jetzt eine
        # kommagetrennte Liste (101 = Wareneingang zum Bestellung, 102 =
        # Stornierung davon), nicht nur einen einzelnen Wert.
        bwart_list = [b.strip() for b in bwart.split(",") if b.strip()] if bwart else []

        params: list = [mandt, date_from, date_to]
        if werks:
            sql += "  AND i.WERKS = ?\n"; params.append(werks)
        if matnr_f:
            sql += "  AND i.MATNR LIKE ?\n"; params.append(f"%{matnr_f}%")
        if bwart_list:
            qmarks = ",".join("?" for _ in bwart_list)
            sql += f"  AND i.BWART IN ({qmarks})\n"; params.extend(bwart_list)
        if lifnr_f:
            sql += "  AND i.LIFNR = ?\n"; params.append(lifnr_f)
        if kunnr_f:
            sql += "  AND i.KUNNR = ?\n"; params.append(kunnr_f)
        if ebeln_f:
            ebeln_list = [e.strip() for e in ebeln_f.split(",") if e.strip()]
            if ebeln_list:
                qmarks = ",".join("?" for _ in ebeln_list)
                sql += f"  AND i.EBELN IN ({qmarks})\n"; params.extend(ebeln_list)
        sql += "  ORDER BY h.BUDAT DESC, h.MBLNR, i.ZEILE"

        log.info("Wareneingang (MB51) SQL: %s–%s Werk=%s Material=%s BewArt=%s Lieferant=%s Kunde=%s EBELN-Filter=%d",
                 date_from, date_to, werks or "*", matnr_f or "*", bwart or "*", lifnr_f or "*", kunnr_f or "*",
                 len(ebeln_f.split(",")) if ebeln_f else 0)

        conn = sap_db.get_connection()
        try:
            cur = conn.cursor()
            cur.execute(sql, params)
            cols = [d[0] for d in cur.description]
            raw = cur.fetchall()
        finally:
            conn.close()

        idx = {c: i for i, c in enumerate(cols)}

        def _col(row, name):
            return row[idx[name]]

        matnr_set = sorted({str(_col(r, "MATNR")).strip() for r in raw if _col(r, "MATNR")})
        lifnr_set = sorted({str(_col(r, "LIFNR")).strip() for r in raw if _col(r, "LIFNR")})
        kunnr_set = sorted({str(_col(r, "KUNNR")).strip() for r in raw if _col(r, "KUNNR")})

        mtext_by_matnr = {}
        lfa1_by_lifnr  = {}
        kna1_by_kunnr  = {}
        if matnr_set or lifnr_set or kunnr_set:
            conn2 = sap_db.get_connection()
            try:
                cur2 = conn2.cursor()
                if matnr_set:
                    qmarks = ",".join("?" for _ in matnr_set)
                    try:
                        cur2.execute(
                            f"SELECT MATNR, MAKTX FROM {pfx}MAKT "
                            f"WHERE MANDT = ? AND SPRAS = 'D' AND MATNR IN ({qmarks})",
                            [mandt] + matnr_set,
                        )
                        for matnr_, maktx in cur2.fetchall():
                            mtext_by_matnr[str(matnr_).strip()] = (maktx or "").strip()
                    except Exception as _em:
                        log.warning("Wareneingang: MAKT-Lookup fehlgeschlagen: %s", str(_em)[:160])
                if lifnr_set:
                    qmarks = ",".join("?" for _ in lifnr_set)
                    try:
                        cur2.execute(
                            f"SELECT LIFNR, NAME1, LAND1, ORT01 FROM {pfx}LFA1 "
                            f"WHERE MANDT = ? AND LIFNR IN ({qmarks})",
                            [mandt] + lifnr_set,
                        )
                        for lifnr_, name1, land1, ort01 in cur2.fetchall():
                            lfa1_by_lifnr[str(lifnr_).strip()] = {
                                "name1": (name1 or "").strip(),
                                "land1": (land1 or "").strip(),
                                "ort01": (ort01 or "").strip(),
                            }
                    except Exception as _el:
                        log.warning("Wareneingang: LFA1-Lookup fehlgeschlagen: %s", str(_el)[:160])
                if kunnr_set:
                    # G-89 Nachtrag (2026-10-27, Nutzer-Wunsch): Kunden-Name
                    # analog zum Lieferanten-Lookup oben, fuer BWART 601/602
                    # ("beim Verkauf an dem Kunden").
                    qmarks = ",".join("?" for _ in kunnr_set)
                    try:
                        cur2.execute(
                            f"SELECT KUNNR, NAME1, LAND1, ORT01 FROM {pfx}KNA1 "
                            f"WHERE MANDT = ? AND KUNNR IN ({qmarks})",
                            [mandt] + kunnr_set,
                        )
                        for kunnr_, name1, land1, ort01 in cur2.fetchall():
                            kna1_by_kunnr[str(kunnr_).strip()] = {
                                "name1": (name1 or "").strip(),
                                "land1": (land1 or "").strip(),
                                "ort01": (ort01 or "").strip(),
                            }
                    except Exception as _ek:
                        log.warning("Wareneingang: KNA1-Lookup fehlgeschlagen: %s", str(_ek)[:160])
            finally:
                conn2.close()

        rows = []
        for r in raw:
            matnr_v = str(_col(r, "MATNR") or "").strip()
            lifnr_v = str(_col(r, "LIFNR") or "").strip()
            lfa1_v  = lfa1_by_lifnr.get(lifnr_v, {})
            rows.append({
                "mblnr":  str(_col(r, "MBLNR") or "").strip(),
                "mjahr":  str(_col(r, "MJAHR") or "").strip(),
                "budat":  str(_col(r, "BUDAT") or "").strip(),
                "bldat":  str(_col(r, "BLDAT") or "").strip(),
                "xblnr":  str(_col(r, "XBLNR") or "").strip(),
                "bktxt":  str(_col(r, "BKTXT") or "").strip(),
                "zeile":  str(_col(r, "ZEILE") or "").strip(),
                "bwart":  str(_col(r, "BWART") or "").strip(),
                "matnr":  matnr_v,
                "mtext":  mtext_by_matnr.get(matnr_v, ""),
                "werks":  str(_col(r, "WERKS") or "").strip(),
                "lgort":  str(_col(r, "LGORT") or "").strip(),
                "charg":  str(_col(r, "CHARG") or "").strip(),
                "menge":  _safe_float(_col(r, "MENGE")),
                "meins":  str(_col(r, "MEINS") or "").strip(),
                "dmbtr":  _safe_float(_col(r, "DMBTR")),
                "waers":  str(_col(r, "WAERS") or "").strip(),
                "ebeln":  str(_col(r, "EBELN") or "").strip(),
                "ebelp":  str(_col(r, "EBELP") or "").strip(),
                "lifnr":  lifnr_v,
                "lname":  lfa1_v.get("name1", ""),
                "land1":  lfa1_v.get("land1", ""),
                "ort01":  lfa1_v.get("ort01", ""),
                "kunnr":  str(_col(r, "KUNNR") or "").strip(),
                "kname":  kna1_by_kunnr.get(str(_col(r, "KUNNR") or "").strip(), {}).get("name1", ""),
                "sgtxt":  str(_col(r, "SGTXT") or "").strip(),
            })

        log.info("Wareneingang (MB51): %d Zeilen gelesen.", len(rows))
        return {
            "rows": rows,
            "meta": {
                "date_from": date_from, "date_to": date_to,
                "werks": werks or "(alle)", "bwart": bwart or "(alle)",
                "count": len(rows),
            },
            "status": "ok",
        }
    except Exception as e:
        log.exception("goods_receipt_report: Unerwarteter Fehler")
        return {"status": "error", "message": str(e)}


# ---------------------------------------------------------------------------
# SQL -- Personal-Rueckstellung: Belegnummern-Lookup (BKPF/BSEG via ASE)
# ---------------------------------------------------------------------------
def sql_rst_doc_lookup(task: dict, payload: dict) -> dict:
    """
    Sucht zu bereits (retroaktiv oder direkt in SAP) gebuchten Personal-
    Rueckstellungs-Zeilen die passende SAP-Belegnummer, indem BKPF/BSEG
    direkt per SQL (Sybase ASE) nach Kontenzeilen mit passendem HKONT,
    Kostenstelle und Betrag durchsucht werden. Kein RFC/BAPI-Aufruf noetig,
    daher auch kein SAP-Passwort erforderlich (nutzt den readonly_dev
    DB-User aus sap_db.py).

    Payload:
        comp_code    Buchungskreis                       "0435"
        gjahr        Geschaeftsjahr                       "2026"
        budat_from   Buchungsdatum von   YYYYMMDD
        budat_to     Buchungsdatum bis   YYYYMMDD
        rows         [{nr, konto, kst, betrag}, ...]      Zeilen aus der App
                      kst dabei im App-Format "0435-5090" (BUKRS-KOSTL);
                      es wird nur die Kostenstellen-Ziffernfolge verglichen.

    Rueckgabe: {"lines": [
        {"nr": 1, "status": "matched", "belnr": "2100012345", "gjahr": "2026",
         "budat": "20260731", "blart": "SA", "xblnr": "..."},
        {"nr": 2, "status": "not_found"},
        {"nr": 3, "status": "ambiguous", "candidates": ["210001...", "210002..."]},
    ]}
    """
    import re

    comp_code  = (payload.get("comp_code") or "0435").strip()
    gjahr      = (payload.get("gjahr") or "").strip()
    budat_from = (payload.get("budat_from") or "").strip()
    budat_to   = (payload.get("budat_to") or "").strip()
    rows_in    = payload.get("rows") or []
    if not rows_in:
        raise RuntimeError("Keine Zeilen zum Abgleich übergeben (payload.rows fehlt).")
    if not gjahr or not budat_from or not budat_to:
        raise RuntimeError("gjahr, budat_from und budat_to sind Pflicht.")

    mandt  = os.getenv("SAP_CLIENT", "600")
    schema = os.getenv("SAP_DB_SCHEMA", "SAPSR3")
    pfx    = f"{schema}." if schema else ""

    def _kostl_digits(kst: str) -> str | None:
        """Zieht die reine Kostenstellen-Ziffernfolge aus 'BUKRS-KOSTL' o.ae."""
        if not kst:
            return None
        digits = re.findall(r"\d+", str(kst).split("-")[-1])
        if not digits:
            return None
        return str(int(digits[0]))  # führende Nullen entfernen für Vergleich

    # Eindeutige Konten sammeln (10-stellig, wie GL_ACCOUNT beim BAPI-Post)
    hkont_set = sorted({str(r.get("konto", "")).strip().zfill(10)
                         for r in rows_in if r.get("konto")})
    if not hkont_set:
        raise RuntimeError("Keine Konten (HKONT) in den übergebenen Zeilen gefunden.")

    placeholders = ", ".join("?" for _ in hkont_set)
    sql = f"""
        SELECT
            h.BELNR   AS Belegnummer,
            h.GJAHR   AS Jahr,
            h.BLART   AS Belegart,
            h.BUDAT   AS Buchungsdatum,
            h.XBLNR   AS Referenzbeleg,
            h.BKTXT   AS Kopftext,
            i.HKONT   AS Konto,
            i.KOSTL   AS Kostenstelle,
            i.DMBTR   AS Betrag,
            i.SHKZG   AS SollHaben
        FROM {pfx}BKPF h
        JOIN {pfx}BSEG i
          ON h.MANDT = i.MANDT AND h.BUKRS = i.BUKRS
         AND h.BELNR = i.BELNR AND h.GJAHR = i.GJAHR
        WHERE h.MANDT = ?
          AND h.BUKRS = ?
          AND h.GJAHR = ?
          AND h.BUDAT BETWEEN ? AND ?
          AND i.HKONT IN ({placeholders})
        ORDER BY h.BELNR, i.BUZEI
    """
    params = [mandt, comp_code, gjahr, budat_from, budat_to, *hkont_set]

    log.info("RST_DOC_LOOKUP: BUKRS=%s GJAHR=%s BUDAT=%s..%s Konten=%s",
              comp_code, gjahr, budat_from, budat_to, hkont_set)

    conn = sap_db.get_connection()
    try:
        cur = conn.cursor()
        cur.execute(sql, params)
        candidates = []
        for row in cur.fetchall():
            belnr, jahr, blart, budat, xblnr, bktxt, hkont, kostl, dmbtr, shkzg = row
            sign = -1 if (shkzg or "").strip() == "H" else 1
            candidates.append({
                "belnr": (belnr or "").strip(),
                "gjahr": (jahr or "").strip(),
                "blart": (blart or "").strip(),
                "budat": str(budat or ""),
                "xblnr": (xblnr or "").strip(),
                "bktxt": (bktxt or "").strip(),
                "hkont": (hkont or "").strip(),
                "kostl_digits": _kostl_digits(kostl) if kostl else None,
                "betrag_signed": round(float(dmbtr or 0) * sign, 2),
            })
    finally:
        conn.close()

    log.info("RST_DOC_LOOKUP: %d BSEG-Kandidatenzeilen gefunden.", len(candidates))

    results = []
    for r in rows_in:
        nr     = r.get("nr")
        konto  = str(r.get("konto", "")).strip().zfill(10)
        kostl  = _kostl_digits(r.get("kst", ""))
        betrag = round(float(r.get("betrag", 0)), 2)

        hits = [c for c in candidates
                if c["hkont"] == konto
                and c["kostl_digits"] == kostl
                and abs(c["betrag_signed"] - betrag) < 0.01]

        belnrs = sorted({h["belnr"] for h in hits})
        if len(belnrs) == 1:
            best = next(h for h in hits if h["belnr"] == belnrs[0])
            results.append({
                "nr": nr, "status": "matched", "belnr": best["belnr"],
                "gjahr": best["gjahr"], "budat": best["budat"],
                "blart": best["blart"], "xblnr": best["xblnr"],
            })
        elif len(belnrs) == 0:
            results.append({"nr": nr, "status": "not_found"})
        else:
            results.append({"nr": nr, "status": "ambiguous", "candidates": belnrs})

    n_matched = sum(1 for x in results if x["status"] == "matched")
    log.info("RST_DOC_LOOKUP: %d/%d Zeilen eindeutig zugeordnet.", n_matched, len(results))

    return {"lines": results, "matched": n_matched, "total": len(results)}


# ---------------------------------------------------------------------------
# GUI -- SD Externe AR-Rechnung (0440 / C051 / Ford Motor)
# ---------------------------------------------------------------------------
def gui_sd_ext_invoice_create_multi(task, payload):
    """
    Erstellt eine externe AR-Rechnung (VA01) für Company Code 0440 via SAP GUI Scripting.
    VKORG=C051, VKBUR=6000, EXW/US, KTGRM=Z4, WERKS=C082, KDMAT pro Position.

    Payload:
        customer      : SAP-Kundennummer
        header_text   : Kopftext (BSTKD, max 30 Zeichen)
        posting_date  : DD.MM.YYYY (letzter Monatstag wenn leer)
        datum         : MM/YYYY (Alternative zu posting_date)
        currency      : Währung (Standard: USD)
        items         : [{buchungstext, customer_material, betrag, currency}]
        _sap_auth     : SAP-Credentials
        debug         : bool (nur Schrittprotokoll, kein Sichern)
    """
    sap_auth = payload.get("_sap_auth") or payload.get("_sap_conn") or {}
    safe_payload = {k: v for k, v in payload.items() if k != "_sap_auth"}
    debug_mode   = bool(payload.get("debug", False))
    background   = bool(payload.get("background", True))

    # ── Faktura-Nachbuchen: existing_sales_order überspringt VA01 komplett ───
    # Verwendet SAP GUI Scripting (VA02 → Sales document → Billing → F11)
    # wie in _create_billing_ext() – analog zu 0435/_create_billing_and_export_pdf.
    existing_so = str(payload.get("existing_sales_order", "")).strip()
    if existing_so:
        log.info("Faktura-Nachbuchen: Auftrag %s → GUI VA02→Billing (kein VA01)", existing_so)
        nb_conn, nb_sess, nb_close = _gui_session_with_sap_auth(sap_auth)
        try:
            from gui_scripts.sd_invoice_ext import _create_billing_ext
            invoice_nr = _create_billing_ext(nb_sess, existing_so)
            if invoice_nr:
                log.info("Faktura-Nachbuchen OK: %s für Auftrag %s", invoice_nr, existing_so)
                return {
                    "status":      "ok",
                    "sales_order": existing_so,
                    "invoice_nr":  invoice_nr,
                    "result":      {"RETURN": []},
                    "steps":       [{"name": f"Faktura-Nachbuchen (GUI VA02→Billing)", "invoice_nr": invoice_nr}],
                }
            err_text = "Faktura-Nr. nicht in Statusleiste – SAP-Log prüfen"
            log.warning("Faktura-Nachbuchen: kein Ergebnis für Auftrag %s", existing_so)
            return {
                "status":      "error",
                "sales_order": existing_so,
                "invoice_nr":  "",
                "result":      {"RETURN": [{"TYPE": "E", "MESSAGE": err_text}]},
                "steps":       [],
            }
        except Exception as e:
            log.error("Faktura-Nachbuchen fehlgeschlagen: %s", e)
            return {
                "status":      "error",
                "sales_order": existing_so,
                "invoice_nr":  "",
                "result":      {"RETURN": [{"TYPE": "E", "MESSAGE": str(e)}]},
                "steps":       [],
            }
        finally:
            if nb_close:
                try:
                    nb_conn.CloseSession(nb_sess.Id)
                except Exception:
                    pass

    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    if background:
        _hide_session_window(session)

    gui_result = {}
    try:
        from gui_scripts.sd_invoice_ext import record_invoice_ext_multi  # noqa
        from gui_scripts.sd_invoice import _StepTracer
        tracer     = _StepTracer(session)
        gui_result = record_invoice_ext_multi(session, safe_payload, tracer=tracer)
    except Exception as exc:
        steps = []
        try:
            steps = tracer.steps
        except NameError:
            pass
        if debug_mode:
            return {"status": "debug_error", "error": str(exc), "steps": steps}
        raise
    finally:
        if should_close:
            try:
                connection.CloseSession(session.Id)
            except Exception:
                pass

    steps       = gui_result.get("steps", [])
    sales_order = gui_result.get("sales_order", "")
    invoice_nr  = gui_result.get("invoice_nr", "")

    if debug_mode:
        return {"status": "debug_ok", "sales_order": sales_order, "steps": steps}

    if not sales_order:
        raise RuntimeError(
            f"GUI-Schritt fehlgeschlagen – keine Auftragsnummer. Detail: {gui_result}"
        )

    # GUI hat Faktura bereits angelegt → fertig
    if invoice_nr:
        log.info("Faktura: SO %s → Rechnung %s (GUI)", sales_order, invoice_nr)
        return {
            "status":      "ok",
            "sales_order": sales_order,
            "invoice_nr":  invoice_nr,
            "result":      {"RETURN": []},
            "steps":       steps,
        }

    # ── GUI-Billing ohne Ergebnis → BAPI-Fallback mit User-Credentials ──────
    # Unterschied zu gui_sd_invoice_create_multi: hier nutzen wir _rfc_connection_with_auth
    # mit den Cockpit-Credentials (HUEMMKMA), NICHT den Service-Account RFC_COFACE.
    # HUEMMKMA hat SD-Faktura-Berechtigung (erstellt bereits VA01-Aufträge).
    log.info(
        "GUI-Faktura fehlt → BAPI_BILLINGDOC_CREATEMULTIPLE mit User-Credentials (%s)",
        sap_auth.get("sap_username") or sap_auth.get("user", "?"),
    )
    try:
        from datetime import datetime as _dt
        conn = _rfc_connection_with_auth(sap_auth)
        bill_result = conn.call(
            "BAPI_BILLINGDOC_CREATEMULTIPLE",
            BILLINGDATAIN=[{
                "REF_DOC":    sales_order,
                "REF_DOC_CA": "C",
                "BILL_DATE":  _dt.now().strftime("%Y%m%d"),
            }],
        )
        conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
        conn.close()
        bill_docs  = bill_result.get("BILLINGDOCUMENTITEM", [])
        invoice_nr = bill_docs[0].get("BILL_DOC", "") if bill_docs else ""
        ret_msgs   = bill_result.get("RETURN", [])
        if invoice_nr:
            log.info("BAPI-Faktura angelegt: %s für Auftrag %s", invoice_nr, sales_order)
        else:
            err_text = "; ".join(
                m.get("MESSAGE", "") for m in ret_msgs if m.get("TYPE") in ("E", "A")
            ) or "Keine Faktura-Nr. zurückgegeben"
            log.warning("BAPI-Billing ohne Faktura-Nr.: %s | RETURN=%r", err_text, ret_msgs)
            return {
                "status":      "error",
                "sales_order": sales_order,
                "invoice_nr":  "",
                "result":      {"RETURN": ret_msgs or [{"TYPE": "E", "MESSAGE": err_text}]},
                "steps":       steps,
            }
    except Exception as bapi_e:
        log.error("BAPI-Billing fehlgeschlagen: %s", bapi_e)
        return {
            "status":      "error",
            "sales_order": sales_order,
            "invoice_nr":  "",
            "result":      {"RETURN": [{"TYPE": "E", "MESSAGE": f"BAPI-Billing-Fehler: {bapi_e}"}]},
            "steps":       steps,
        }

    return {
        "status":      "ok",
        "sales_order": sales_order,
        "invoice_nr":  invoice_nr,
        "result":      {"RETURN": []},
        "steps":       steps,
    }


# ---------------------------------------------------------------------------
# AR / GUI -- PDF-Export für bereits vorhandene Faktura (VF02/GOS)
# ---------------------------------------------------------------------------

def gui_ext_invoice_pdf_download(task, payload):
    """
    Für eine bereits vorhandene Faktura/FI-Beleg:
      1. PDF via VF03 (SD Billing Display) herunterladen → GOS Export
      2. PDF als GOS-Anhang in FB02 (FI Beleg) hochladen
    Payload:
        invoice_nr  : FI-Belegnummer ODER SD-Faktura-Nr. (z. B. "0009301194")
        fi_doc_nr   : FI-Belegnummer explizit (optional, wenn abweichend von invoice_nr)
        sd_doc_nr   : SD-Faktura-Nr. explizit (optional)
        bukrs       : Buchungskreis (Standard: "0440")
        gjahr       : Geschäftsjahr (Standard: aktuelles Jahr)
        _sap_auth   : SAP-Credentials
    Rückgabe:
        { status, invoice_nr, pdf_path, fi_attach }
    """
    sap_auth   = payload.get("_sap_auth") or payload.get("_sap_conn") or {}
    invoice_nr = str(payload.get("invoice_nr", "")).strip()
    fi_doc_nr  = str(payload.get("fi_doc_nr",  invoice_nr)).strip()
    sd_doc_nr  = str(payload.get("sd_doc_nr",  invoice_nr)).strip()
    bukrs      = str(payload.get("bukrs", "0440")).strip()
    gjahr      = str(payload.get("gjahr", "")).strip() or None

    if not invoice_nr:
        return {"status": "error", "invoice_nr": "", "pdf_path": "",
                "fi_attach": False, "error": "invoice_nr fehlt"}

    conn, sess, should_close = _gui_session_with_sap_auth(sap_auth)

    try:
        from gui_scripts.sd_invoice_ext import (
            _export_pdf_existing_invoice,
            _attach_pdf_to_fi_doc,
        )

        # Schritt 1: PDF via VF03 herunterladen (GOS-Export)
        log.info("PDF+Upload: VF03 PDF-Export für SD-Doc %s", sd_doc_nr)
        pdf_path = _export_pdf_existing_invoice(sess, sd_doc_nr)

        pdf_ok     = bool(pdf_path)
        fi_attach  = False

        # Schritt 2: PDF in FB02 als GOS-Anhang hochladen
        if pdf_ok:
            log.info("PDF+Upload: FB02 Anhang für FI-Doc %s | Datei=%s", fi_doc_nr, pdf_path)
            fi_attach = _attach_pdf_to_fi_doc(sess, fi_doc_nr, pdf_path, bukrs, gjahr)
        else:
            log.warning("PDF+Upload: kein PDF heruntergeladen – FB02-Upload übersprungen")

        status = "ok" if (pdf_ok or fi_attach) else "error"
        err    = "" if status == "ok" else "PDF-Export und FB02-Upload fehlgeschlagen"
        log.info("PDF+Upload: pdf_ok=%s fi_attach=%s", pdf_ok, fi_attach)
        return {
            "status":     status,
            "invoice_nr": invoice_nr,
            "pdf_path":   pdf_path or "",
            "fi_attach":  fi_attach,
            "error":      err,
        }
    except Exception as e:
        log.error("PDF+Upload fehlgeschlagen: %s", e)
        return {"status": "error", "invoice_nr": invoice_nr,
                "pdf_path": "", "fi_attach": False, "error": str(e)}
    finally:
        if should_close:
            try:
                conn.CloseSession(sess.Id)
            except Exception:
                pass


# ---------------------------------------------------------------------------
# AP / GUI -- Zahllauf F110
# ---------------------------------------------------------------------------
def gui_f110_payment_run(task: dict, payload: dict) -> str:
    sap_auth = payload.get("_sap_auth") or {}
    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    try:
        session.findById("wnd[0]/tbar[0]/okcd").text = "/nF110"
        session.findById("wnd[0]").sendVKey(0)
        today = payload.get("run_date", datetime.now().strftime("%d.%m.%Y"))
        ident = payload.get("ident", datetime.now().strftime("R%H%M"))
        session.findById("wnd[0]/usr/ctxtREGUTL-LAUFD").text = today
        session.findById("wnd[0]/usr/ctxtREGUTL-LAUFI").text = ident
        session.findById("wnd[0]/usr/tabsTS_BANK/tabpPARA").select()
        para = session.findById("wnd[0]/usr/tabsTS_BANK/tabpPARA/ssubPAGE:SAPF110V:1102")
        para.findById("ctxtREGUV-ZAHLT").text = payload.get("pay_date", today)
        session.findById("wnd[0]/tbar[1]/btn[15]").press()    # Vorschlag
        import time as _time
        _time.sleep(int(payload.get("proposal_wait_sec", 30)))
        session.findById("wnd[0]/tbar[1]/btn[17]").press()    # Durchfuehrung
        return f"F110 angestossen (Lauf {today}/{ident}). Status in SM37 verifizieren."
    finally:
        if should_close:
            try:
                connection.CloseSession(session.Id)
            except Exception:
                pass


# ---------------------------------------------------------------------------
# AA / Batch -- Abschreibung AFAB
# ---------------------------------------------------------------------------
def batch_afab_depreciation(task: dict, payload: dict) -> str:
    log.info("AFAB Lauf wuerde geplant: %s", payload)
    return "AFAB-Job eingeplant (Skelett - echte Variante in Produktion ergaenzen)."


# ---------------------------------------------------------------------------
# Diagnose: RFC_PING
# ---------------------------------------------------------------------------
def rfc_ping(task: dict, payload: dict) -> str:
    conn = _rfc_connection()
    try:
        conn.call("RFC_PING")
        return "RFC_PING OK"
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Stammdaten – Debitoren / Kreditoren / GL-Konten / Kostenstellen
# ---------------------------------------------------------------------------
def _parse_rfc_table(result: dict) -> list:
    """RFC_READ_TABLE-Ergebnis anhand der FIELDS-Offsets parsen."""
    fields = result.get("FIELDS", [])
    records = []
    for row in result.get("DATA", []):
        wa = row.get("WA", "")
        rec = {}
        for f in fields:
            name = f.get("FIELDNAME", "")
            try:
                offset = int(f.get("OFFSET", 0))
                length = int(f.get("LENGTH", 0))
                rec[name] = wa[offset:offset + length].strip() if length > 0 else ""
            except (ValueError, TypeError):
                rec[name] = ""
        records.append(rec)
    return records


def _rfc_read(conn, table: str, fields: list, options: list = None, maxrows: int = 1000, rowskips: int = 0) -> list:
    """Kurz-Wrapper um RFC_READ_TABLE."""
    kwargs = dict(
        QUERY_TABLE=table,
        FIELDS=[{"FIELDNAME": f} for f in fields],
        ROWCOUNT=maxrows,
    )
    if rowskips:
        kwargs["ROWSKIPS"] = rowskips
    if options:
        kwargs["OPTIONS"] = options
    result = conn.call("RFC_READ_TABLE", **kwargs)
    return _parse_rfc_table(result)


def _rfc_read_all(conn, table: str, fields: list, options: list = None,
                   page_size: int = 5000, max_total: int = 100000) -> list:
    """G-195: liest eine KOMPLETTE RFC_READ_TABLE-Ergebnismenge seitenweise
    (ROWSKIPS), statt wie _rfc_read() nur die erste ROWCOUNT-Seite.

    Hintergrund: RFC_READ_TABLE liefert pro Aufruf maximal ROWCOUNT Zeilen -
    bei groesseren Ergebnismengen (z.B. VBRK fuer einen Buchungskreis mit
    mehreren tausend Fakturen seit 2022) wurden ohne Pagination neuere Zeilen
    STILLSCHWEIGEND abgeschnitten (kein Fehler, einfach nur die ersten
    ROWCOUNT Zeilen in Tabellenreihenfolge - nicht notwendigerweise
    chronologisch). Das fuehrte z.B. bei BuKr 0440 dazu, dass "Letztes
    Fakturadatum" trotz vollem Datumsbereich immer auf einem alten Stand
    haengen blieb, weil der Cutoff schon vor den neueren Belegen griff.

    max_total ist eine Sicherheitsgrenze (Performance/Speicher) - wird sie
    erreicht, bricht die Funktion mit einer Warnung ab (fetched Daten bleiben
    aber nutzbar, ggf. nur unvollstaendig)."""
    all_rows: list = []
    skip = 0
    while True:
        try:
            batch = _rfc_read(conn, table, fields, options, maxrows=page_size, rowskips=skip)
        except Exception as _page_exc:
            if skip == 0:
                raise   # erste Seite: Fehler normal durchreichen (z.B. TABLE_WITHOUT_DATA)
            log.warning(
                "_rfc_read_all: Seite ab ROWSKIPS=%d fuer Tabelle %s fehlgeschlagen (%s) "
                "- gebe bisher geladene %d Zeile(n) zurueck.", skip, table, _page_exc, len(all_rows),
            )
            break
        all_rows.extend(batch)
        if len(batch) < page_size:
            break
        skip += page_size
        if len(all_rows) >= max_total:
            log.warning(
                "_rfc_read_all: Sicherheitslimit %d Zeilen fuer Tabelle %s erreicht "
                "(QUERY_TABLE=%s) - evtl. sind weitere Daten vorhanden, die hier "
                "nicht geladen wurden.", max_total, table, table,
            )
            break
    return all_rows


def bapi_stammdaten(task: dict, payload: dict) -> dict:
    """
    Liest SAP-Stammdaten via RFC_READ_TABLE.
    payload.entity: 'debitoren' | 'kreditoren' | 'konten' | 'kostenstellen'
    payload.comp_code: Buchungskreis (default '0435')
    payload.kokrs: Kostenrechnungskreis für KST (default = comp_code)
    payload.maxrows: max. Zeilen je Tabelle (default 1000)

    G-178: bei entity='kreditoren' zusaetzlich je Lieferant "letzte_buchung"
    (juengstes BUDAT aus BSIK/BSAK der letzten 2 Jahre, YYYYMMDD oder leer)
    und "aktuell" (bool, True wenn mindestens eine Buchung in den letzten
    2 Jahren vorliegt) - siehe Kommentar im entity=='kreditoren'-Zweig.
    """
    sap_auth  = payload.get("_sap_auth")
    entity    = payload.get("entity", "debitoren")
    comp_code = payload.get("comp_code", "0435")
    kokrs     = payload.get("kokrs") or comp_code
    maxrows   = int(payload.get("maxrows", 1000))
    conn = _rfc_connection_with_auth(sap_auth)

    try:
        if entity == "debitoren":
            # Buchungskreisdaten
            knb1 = _rfc_read(conn, "KNB1",
                ["KUNNR","BUKRS","AKONT","ZTERM"],
                [{"TEXT": f"BUKRS EQ '{comp_code}'"}], maxrows)
            kunnr_set = {r["KUNNR"] for r in knb1 if r.get("KUNNR")}
            # Allgemeine Adressdaten
            kna1_raw = _rfc_read(conn, "KNA1",
                ["KUNNR","NAME1","ORT01","LAND1","TELF1"], [], maxrows * 2)
            kna1 = {r["KUNNR"]: r for r in kna1_raw if r.get("KUNNR") in kunnr_set}
            records = []
            for r in knb1:
                n = kna1.get(r["KUNNR"], {})
                records.append({
                    "nr": r["KUNNR"], "name": n.get("NAME1",""),
                    "city": n.get("ORT01",""), "land": n.get("LAND1",""),
                    "tel": n.get("TELF1",""),
                    "akont": r.get("AKONT",""), "zterm": r.get("ZTERM",""),
                })

        elif entity == "kreditoren":
            # G-97: SPERR (zentrale Sperre LFA1 + Buchungskreis-Sperre LFB1)
            # zusaetzlich gelesen, um einen "status"-Wert (Active/Non-Active)
            # liefern zu koennen - fuer cockpit/lieferanten.html ("Aus SAP
            # laden"). Rein additiv, bestehende Aufrufer (z. B. zinsen.html)
            # lesen nur ihre eigene feste Feldliste.
            lfb1 = _rfc_read(conn, "LFB1",
                ["LIFNR","BUKRS","AKONT","ZTERM","SPERR"],
                [{"TEXT": f"BUKRS EQ '{comp_code}'"}], maxrows)
            lifnr_set = {r["LIFNR"] for r in lfb1 if r.get("LIFNR")}
            lfa1_raw = _rfc_read(conn, "LFA1",
                ["LIFNR","NAME1","ORT01","LAND1","TELF1","SPERR"], [], maxrows * 2)
            lfa1 = {r["LIFNR"]: r for r in lfa1_raw if r.get("LIFNR") in lifnr_set}
            records = []
            for r in lfb1:
                n = lfa1.get(r["LIFNR"], {})
                blocked = (
                    str(r.get("SPERR", "")).strip().upper() == "X"
                    or str(n.get("SPERR", "")).strip().upper() == "X"
                )
                records.append({
                    "nr": r["LIFNR"], "name": n.get("NAME1",""),
                    "city": n.get("ORT01",""), "land": n.get("LAND1",""),
                    "tel": n.get("TELF1",""),
                    "akont": r.get("AKONT",""), "zterm": r.get("ZTERM",""),
                    "status": "Non-Active" if blocked else "Active",
                })

            # G-178 (2026-11-16, Nutzer-Wunsch): zusaetzliches Feld "aktuell"
            # je Lieferant - true, wenn innerhalb der letzten 2 Jahre
            # (Buchungsdatum BUDAT) mindestens EIN Beleg auf diesen
            # Lieferanten in diesem Buchungskreis gebucht wurde. Sowohl
            # offene (BSIK) als auch bereits ausgeglichene/bezahlte (BSAK)
            # Posten zaehlen, da ein voll bezahlter Lieferant sonst
            # faelschlich als "nicht aktuell" erschiene, obwohl er erst
            # letzte Woche eine Rechnung hatte. Bewusst EIN Bulk-Read je
            # Tabelle (BUKRS+BUDAT-gefiltert) statt eines Reads je
            # Lieferant - analog zum bereits bestehenden BSIK-Bulk-Read in
            # batch_fbl1n_ap_aging() oben. Liefert je Lieferant zusaetzlich
            # "letzte_buchung" (juengstes BUDAT als YYYYMMDD, leer wenn
            # keine Buchung in den letzten 2 Jahren) und "aktuell" (bool).
            _today = _date.today()
            try:
                _cutoff_date = _today.replace(year=_today.year - 2)
            except ValueError:
                # 29. Februar im Schaltjahr - vor 2 Jahren gab es diesen Tag
                # nicht, daher auf den 28. ausweichen.
                _cutoff_date = _today.replace(year=_today.year - 2, day=28)
            cutoff = _cutoff_date.strftime("%Y%m%d")

            letzte_buchung: dict = {}
            for _tbl in ("BSIK", "BSAK"):
                try:
                    _rows = _rfc_read(conn, _tbl, ["LIFNR", "BUDAT"],
                        [{"TEXT": f"BUKRS = '{comp_code}'"},
                         {"TEXT": f"AND BUDAT >= '{cutoff}'"}],
                        maxrows=50000)
                    for _row in _rows:
                        _lifnr = _row.get("LIFNR", "").strip()
                        _budat = _row.get("BUDAT", "").strip()
                        if _lifnr and _budat and _budat > letzte_buchung.get(_lifnr, ""):
                            letzte_buchung[_lifnr] = _budat
                except Exception as exc:
                    log.warning("bapi_stammdaten: %s-Abfrage fuer 'aktuell' (2J) fehlgeschlagen: %s", _tbl, exc)

            for rec in records:
                _lb = letzte_buchung.get(rec["nr"], "")
                rec["letzte_buchung"] = _lb
                rec["aktuell"] = bool(_lb)

        elif entity == "konten":
            skb1 = _rfc_read(conn, "SKB1",
                ["SAKNR","BUKRS","XSPEA","XLOEV","WAERS"],
                [{"TEXT": f"BUKRS EQ '{comp_code}'"}], maxrows)
            saknr_set = {r["SAKNR"] for r in skb1 if r.get("SAKNR")}
            ska1_raw = _rfc_read(conn, "SKA1",
                ["SAKNR","KTOPL","TXT20","TXT50","KTOKS","XBILK"], [],                ["SAKNR","KTOPL","TXT20","TXT50","KTOKS","XBILK"], [],
                maxrows * 2)
            ska1 = {r["SAKNR"]: r for r in ska1_raw if r.get("SAKNR") in saknr_set}
            records = []
            for r in skb1:
                n = ska1.get(r["SAKNR"], {})
                records.append({
                    "nr":    r["SAKNR"],
                    "name":  n.get("TXT20", "") or n.get("TXT50", ""),
                    "name50": n.get("TXT50", ""),
                    "ktoks": n.get("KTOKS", ""),
                    "xbilk": n.get("XBILK", ""),
                    "bukrs": r.get("BUKRS", ""),
                    "xspea": r.get("XSPEA", ""),
                    "xloev": r.get("XLOEV", ""),
                    "waers": r.get("WAERS", ""),
                })

        elif entity == "kostenstellen":
            csks = _rfc_read(conn, "CSKS",
                ["KOSTL","KOKRS","DATBI","DATAB","VERAK","ABTEI","MCCOA"],
                [{"TEXT": f"KOKRS EQ '{kokrs}'"}], maxrows)
            cskt_raw = _rfc_read(conn, "CSKT",
                ["KOSTL","KOKRS","SPRAS","KTEXT"],
                [{"TEXT": f"KOKRS EQ '{kokrs}' AND SPRAS EQ 'D'"}], maxrows * 2)
            cskt = {r["KOSTL"]: r for r in cskt_raw if r.get("KOSTL")}
            records = []
            for r in csks:
                t = cskt.get(r["KOSTL"], {})
                records.append({
                    "nr":    r["KOSTL"],
                    "name":  t.get("KTEXT", ""),
                    "kokrs": r.get("KOKRS", ""),
                    "verak": r.get("VERAK", ""),
                    "abtei": r.get("ABTEI", ""),
                    "datbi": r.get("DATBI", ""),
                    "datab": r.get("DATAB", ""),
                })
        else:
            records = []

        return {"status": "ok", "entity": entity, "records": records, "count": len(records)}

    finally:
        conn.close()


def bapi_offene_posa(task: dict, payload: dict) -> dict:
    """
    G-98: Liest offene Bestellungen (EKKO-BSTYP='F') und Lieferplaene
    (EKKO-BSTYP='L') inkl. Positionen (EKPO) via RFC_READ_TABLE, gruppiert
    nach Lieferant (LIFNR). "Offen" = Kopf+Position nicht geloescht
    (LOEKZ leer) UND Lieferung nicht als abgeschlossen markiert
    (EKPO-ELIKZ leer) - Standard-SAP-Definition (wie ME2L/ME2M).

    Bewusst OHNE Buchungskreis-Filter (EKKO hat kein direktes BUKRS-Feld) -
    das Frontend ordnet die Zeilen selbst nur den bereits geladenen,
    bukrs-gefilterten Lieferanten zu.

    payload.maxrows_ekpo: max. EKPO-Zeilen (default 20000)

    Rueckgabe: {"status":"ok", "by_vendor": {LIFNR: [ {ebeln, bstyp, bsart,
    ebelp, matnr, txz01, menge, meins, bedat, waers}, ... ] }, "count": N,
    "po_count": Anzahl distinkter Beleg-Nrn.}
    """
    sap_auth     = payload.get("_sap_auth")
    maxrows_ekpo = int(payload.get("maxrows_ekpo", 20000))
    conn = _rfc_connection_with_auth(sap_auth)

    try:
        ekko_rows = _rfc_read(conn, "EKKO",
            ["EBELN", "BSTYP", "BSART", "LIFNR", "BEDAT", "WAERS", "ZTERM"],
            [{"TEXT": "( BSTYP EQ 'F' OR BSTYP EQ 'L' ) AND LOEKZ EQ ''"}],
            maxrows_ekpo)
        ekko_by_ebeln = {r["EBELN"]: r for r in ekko_rows if r.get("EBELN")}

        if not ekko_by_ebeln:
            return {"status": "ok", "by_vendor": {}, "count": 0, "po_count": 0}

        ekpo_rows = _rfc_read(conn, "EKPO",
            ["EBELN", "EBELP", "MATNR", "TXZ01", "MENGE", "MEINS", "WERKS"],
            [{"TEXT": "LOEKZ EQ '' AND ELIKZ EQ ''"}],
            maxrows_ekpo)

        by_vendor: dict[str, list] = {}
        ebeln_seen: set[str] = set()
        for r in ekpo_rows:
            ebeln = r.get("EBELN", "")
            hdr = ekko_by_ebeln.get(ebeln)
            if not hdr:
                continue   # kein offener PO/SA-Kopf (anderer Belegtyp oder geloescht)
            lifnr = hdr.get("LIFNR", "")
            if not lifnr:
                continue
            by_vendor.setdefault(lifnr, []).append({
                "ebeln":  ebeln,
                "bstyp":  hdr.get("BSTYP", ""),
                "bsart":  hdr.get("BSART", ""),
                "ebelp":  r.get("EBELP", ""),
                "matnr":  r.get("MATNR", ""),
                "txz01":  r.get("TXZ01", ""),
                "menge":  r.get("MENGE", ""),
                "meins":  r.get("MEINS", ""),
                "bedat":  hdr.get("BEDAT", ""),
                "waers":  hdr.get("WAERS", ""),
                # G-99: Zahlungsbedingung DIESES Belegs (EKKO-ZTERM) - kann
                # vom aktuellen Lieferantenstamm (LFB1-ZTERM) abweichen,
                # wenn die Bestellung vor einer Aenderung angelegt wurde.
                "zterm":  hdr.get("ZTERM", ""),
            })
            ebeln_seen.add(ebeln)

        return {
            "status": "ok",
            "by_vendor": by_vendor,
            "count": sum(len(v) for v in by_vendor.values()),
            "po_count": len(ebeln_seen),
        }

    finally:
        conn.close()


def bapi_zterm_konzernabgleich(task: dict, payload: dict) -> dict:
    """
    G-100: Konzernweiter (Buchungskreis-uebergreifender) Abgleich der
    Zahlungsbedingung je Lieferant: Lieferantenstamm (LFB1, alle
    Buchungskreise) vs. tatsaechlich in offenen Bestellungen/Lieferplaenen
    verwendete ZTerm (EKKO). Siehe Docstring-Kommentar oben im Patch fuer
    die Abgleichslogik.

    payload.maxrows: max. LFB1-Zeilen (default 20000)
    payload.maxrows_ekpo: max. EKPO-Zeilen fuer den PO/SA-Abgleich (default 20000)

    Rueckgabe: {"status":"ok", "vendors": [ {lifnr, name,
    bukrs_zterm: [{bukrs, zterm}], bukrs_mismatch: bool,
    po_zterm: [{zterm, count}], po_count: int, po_mismatch: bool}, ... ],
    "count": N}
    """
    sap_auth     = payload.get("_sap_auth")
    maxrows      = int(payload.get("maxrows", 20000))
    maxrows_ekpo = int(payload.get("maxrows_ekpo", 20000))
    conn = _rfc_connection_with_auth(sap_auth)

    try:
        # ── 1. Lieferantenstamm ueber ALLE Buchungskreise (kein BUKRS-Filter) ──
        lfb1_rows = _rfc_read(conn, "LFB1", ["LIFNR", "BUKRS", "ZTERM"], [], maxrows)
        bukrs_zterm_by_lifnr: dict[str, list] = {}
        lifnr_set: set[str] = set()
        for r in lfb1_rows:
            lifnr = r.get("LIFNR", "")
            if not lifnr:
                continue
            lifnr_set.add(lifnr)
            bukrs_zterm_by_lifnr.setdefault(lifnr, []).append({
                "bukrs": r.get("BUKRS", ""), "zterm": r.get("ZTERM", ""),
            })

        lfa1_raw = _rfc_read(conn, "LFA1", ["LIFNR", "NAME1"], [], maxrows)
        name_by_lifnr = {r["LIFNR"]: r.get("NAME1", "") for r in lfa1_raw if r.get("LIFNR") in lifnr_set}

        # ── 2. Offene Bestellungen/Lieferplaene (wie bapi_offene_posa) ──────
        ekko_rows = _rfc_read(conn, "EKKO",
            ["EBELN", "BSTYP", "LIFNR", "ZTERM"],
            [{"TEXT": "( BSTYP EQ 'F' OR BSTYP EQ 'L' ) AND LOEKZ EQ ''"}],
            maxrows_ekpo)
        ekko_by_ebeln = {r["EBELN"]: r for r in ekko_rows if r.get("EBELN")}

        po_zterm_by_lifnr: dict[str, dict] = {}   # lifnr -> {zterm: set(ebeln)}
        if ekko_by_ebeln:
            ekpo_rows = _rfc_read(conn, "EKPO", ["EBELN", "EBELP"],
                [{"TEXT": "LOEKZ EQ '' AND ELIKZ EQ ''"}], maxrows_ekpo)
            ebeln_open = {r["EBELN"] for r in ekpo_rows if r.get("EBELN") in ekko_by_ebeln}
            for ebeln in ebeln_open:
                hdr = ekko_by_ebeln[ebeln]
                lifnr = hdr.get("LIFNR", "")
                zterm = hdr.get("ZTERM", "")
                if not lifnr:
                    continue
                bucket = po_zterm_by_lifnr.setdefault(lifnr, {})
                bucket.setdefault(zterm, set()).add(ebeln)

        # ── 3. Zusammenfuehren + Abgleich ────────────────────────────────────
        vendors = []
        for lifnr in sorted(lifnr_set):
            bukrs_list = bukrs_zterm_by_lifnr.get(lifnr, [])
            vendor_zterms = {e["zterm"] for e in bukrs_list if e.get("zterm")}
            bukrs_mismatch = len(vendor_zterms) > 1

            po_zterm_map = po_zterm_by_lifnr.get(lifnr, {})
            # G-117 (2026-11-03, Nutzer-Wunsch): "wissen, welche PO/SA mit den
            # Stammdaten der Lieferanten bei Zahlungsbedingungen nicht stimmen
            # oder stimmen" - bisher wurden die einzelnen Beleg-Nrn. (ebelns)
            # hier gesammelt, aber nur ihre ANZAHL (len(ebelns)) zurueckgegeben -
            # welche PO/SA konkret betroffen sind, ging verloren. Jetzt werden
            # die sortierten Beleg-Nrn. selbst mit ausgegeben (Frontend zeigt sie
            # in der neuen Spalte "PO/SA" an, je ZTerm-Gruppe farblich markiert).
            po_zterm_list = [
                {"zterm": zt, "count": len(ebelns), "ebeln": sorted(ebelns)}
                for zt, ebelns in sorted(po_zterm_map.items())
            ]
            po_mismatch = any(
                (zt not in vendor_zterms) for zt in po_zterm_map.keys() if zt
            )

            if not bukrs_list and not po_zterm_list:
                continue   # kein Buchungskreis-Eintrag UND keine offene PO/SA

            vendors.append({
                "lifnr": lifnr,
                "name": name_by_lifnr.get(lifnr, ""),
                "bukrs_zterm": bukrs_list,
                "bukrs_mismatch": bukrs_mismatch,
                "po_zterm": po_zterm_list,
                "po_count": sum(e["count"] for e in po_zterm_list),
                "po_mismatch": po_mismatch,
            })

        return {"status": "ok", "vendors": vendors, "count": len(vendors)}

    finally:
        conn.close()


def bapi_bankverbindungen_konzernabgleich(task: dict, payload: dict) -> dict:
    """
    G-182 (2026-11-16, Nutzer-Wunsch): "weltweit fuer alle Buchungskreise
    die Bankverbindungen der Lieferanten abgleichen" - anders als die
    Zahlungsbedingung (LFB1-ZTERM, siehe bapi_zterm_konzernabgleich) sind
    Bankverbindungen (LFBK) in SAP grundsaetzlich auf LIEFERANTEN-Ebene
    gepflegt, NICHT je Buchungskreis - es gibt also keine "je BuKr andere
    Bankverbindung" zu vergleichen. "Weltweit/alle Buchungskreise" bedeutet
    hier: ALLE Lieferanten (unabhaengig vom aktuell im Frontend gewaehlten
    Buchungskreis) werden einbezogen, nicht nur die eines einzelnen BuKr.

    Der eigentliche "Abgleich" (Nutzer-Entscheidung: "Zusaetzlich Duplikate
    erkennen") ist deshalb eine Datenqualitaets-/Betrugspruefung: wird
    dieselbe Bankverbindung (bevorzugt per IBAN, sonst per Bankland+
    Bankschluessel+Kontonummer) bei MEHREREN UNTERSCHIEDLICHEN Lieferanten
    hinterlegt? Das ist ein klassischer SAP-Internal-Controls-Check (z.B.
    Hinweis auf Kollusion, doppelt angelegte Lieferanten oder Tippfehler).

    Liest (System aus sap_auth, wie bapi_zterm_konzernabgleich - KEIN
    BUKRS-Filter):
      - LFBK (Bankverbindungen je Lieferant, i.d.R. mehrere je BVTYP)
      - LFA1 (Name/Land je Lieferant)
      - LFB1 (nur BUKRS, um anzuzeigen in welchen Buchungskreisen der
        Lieferant ueberhaupt gebucht wird - rein informativ)
      - BNKA (Bankstammdaten fuer Bankname/SWIFT - best effort: falls diese
        Tabelle nicht lesbar ist oder IBAN in LFBK nicht existiert, wird
        degradiert, aber ohne Abbruch, fortgesetzt)

    payload.maxrows: max. LFBK/LFA1/LFB1-Zeilen (default 50000)
    payload.maxrows_bnka: max. BNKA-Zeilen (default 50000)

    Rueckgabe: {"status":"ok", "accounts": [ {lifnr, name, land1,
    bukrs: [...], banks, bankl, bankn, bkont, bvtyp, koinh, iban,
    bank_name, swift, dup_count, dup_other: [{lifnr, name}]}, ... ],
    "count": N, "duplicate_groups": M, "iban_available": bool}
    """
    sap_auth    = payload.get("_sap_auth")
    maxrows     = int(payload.get("maxrows", 50000))
    maxrows_bnka = int(payload.get("maxrows_bnka", 50000))
    conn = _rfc_connection_with_auth(sap_auth)

    try:
        # ── 1. Bankverbindungen ueber ALLE Buchungskreise (kein BUKRS-Filter,
        #      LFBK ist ohnehin nicht BUKRS-abhaengig) ──────────────────────
        lfbk_fields = ["LIFNR", "BANKS", "BANKL", "BANKN", "BKONT", "BVTYP", "KOINH", "IBAN"]
        iban_available = True
        try:
            lfbk_rows = _rfc_read(conn, "LFBK", lfbk_fields, [], maxrows)
        except Exception as exc:
            # Aeltere SAP-Releases/Custom-Systeme koennen das IBAN-Feld in
            # LFBK fehlen haben (IBAN urspruenglich in separater Tabelle
            # "IBAN" gepflegt) - ohne IBAN weiter machen statt abzubrechen,
            # Duplikat-Erkennung faellt dann auf Bankland+Schluessel+Konto-Nr.
            # zurueck (siehe unten).
            log.warning("bapi_bankverbindungen_konzernabgleich: LFBK mit IBAN fehlgeschlagen (%s), erneut ohne IBAN-Feld", exc)
            iban_available = False
            lfbk_fields = ["LIFNR", "BANKS", "BANKL", "BANKN", "BKONT", "BVTYP", "KOINH"]
            lfbk_rows = _rfc_read(conn, "LFBK", lfbk_fields, [], maxrows)

        lifnr_set: set[str] = {r.get("LIFNR", "") for r in lfbk_rows if r.get("LIFNR")}

        # ── 2. Name/Land je Lieferant ────────────────────────────────────────
        lfa1_raw = _rfc_read(conn, "LFA1", ["LIFNR", "NAME1", "LAND1"], [], maxrows)
        name_by_lifnr = {r["LIFNR"]: r.get("NAME1", "") for r in lfa1_raw if r.get("LIFNR") in lifnr_set}
        land_by_lifnr = {r["LIFNR"]: r.get("LAND1", "") for r in lfa1_raw if r.get("LIFNR") in lifnr_set}

        # ── 3. Buchungskreise je Lieferant (rein informativ) ────────────────
        lfb1_rows = _rfc_read(conn, "LFB1", ["LIFNR", "BUKRS"], [], maxrows)
        bukrs_by_lifnr: dict[str, set] = {}
        for r in lfb1_rows:
            lifnr = r.get("LIFNR", "")
            if lifnr in lifnr_set and r.get("BUKRS"):
                bukrs_by_lifnr.setdefault(lifnr, set()).add(r["BUKRS"])

        # ── 4. Bankstammdaten (Bankname/SWIFT) - best effort, kein Abbruch ──
        bank_master: dict[tuple, dict] = {}
        try:
            bnka_rows = _rfc_read(conn, "BNKA", ["BANKS", "BANKL", "BANKA", "SWIFT"], [], maxrows_bnka)
            for r in bnka_rows:
                bank_master[(r.get("BANKS", ""), r.get("BANKL", ""))] = {
                    "name": r.get("BANKA", ""), "swift": r.get("SWIFT", ""),
                }
        except Exception as exc:
            log.warning("bapi_bankverbindungen_konzernabgleich: BNKA-Abfrage fehlgeschlagen: %s", exc)

        # ── 5. Flache Liste aller Bankverbindungen (eine Zeile je LFBK-Satz,
        #      nicht je Lieferant - ein Lieferant kann mehrere BVTYP haben) ──
        def _norm(s):
            return (s or "").strip().upper().replace(" ", "")

        def _dup_key(r):
            iban = _norm(r.get("IBAN", ""))
            if iban:
                return "IBAN:" + iban
            bankn = _norm(r.get("BANKN", ""))
            if not bankn:
                return None   # komplett leere Bankverbindung - nicht vergleichbar
            return "ACC:" + _norm(r.get("BANKS", "")) + "|" + _norm(r.get("BANKL", "")) + "|" + bankn

        accounts = []
        for r in lfbk_rows:
            lifnr = r.get("LIFNR", "")
            if not lifnr:
                continue
            if not r.get("BANKN") and not r.get("IBAN", ""):
                continue   # leere Bankverbindungs-Zeile (z.B. ungenutzter BVTYP) ueberspringen
            key = _dup_key(r)
            bm = bank_master.get((r.get("BANKS", ""), r.get("BANKL", "")), {})
            accounts.append({
                "lifnr": lifnr,
                "name": name_by_lifnr.get(lifnr, ""),
                "land1": land_by_lifnr.get(lifnr, ""),
                "bukrs": sorted(bukrs_by_lifnr.get(lifnr, [])),
                "banks": r.get("BANKS", ""),
                "bankl": r.get("BANKL", ""),
                "bankn": r.get("BANKN", ""),
                "bkont": r.get("BKONT", ""),
                "bvtyp": r.get("BVTYP", ""),
                "koinh": r.get("KOINH", ""),
                "iban": r.get("IBAN", "") if iban_available else None,
                "bank_name": bm.get("name", ""),
                "swift": bm.get("swift", ""),
                "_dup_key": key,
            })

        # ── 6. Duplikat-Erkennung: dieselbe Bankverbindung bei MEHREREN
        #      UNTERSCHIEDLICHEN Lieferanten (derselbe Lieferant mit 2x
        #      derselben Verbindung, z.B. ueber mehrere BVTYP, zaehlt NICHT
        #      als Duplikat) ──────────────────────────────────────────────
        lifnr_by_key: dict[str, set] = {}
        for a in accounts:
            if a["_dup_key"]:
                lifnr_by_key.setdefault(a["_dup_key"], set()).add(a["lifnr"])

        dup_keys = {k for k, lifnrs in lifnr_by_key.items() if len(lifnrs) > 1}
        for a in accounts:
            other_lifnrs = (lifnr_by_key.get(a["_dup_key"], set()) - {a["lifnr"]}) if a["_dup_key"] in dup_keys else set()
            a["dup_count"] = len(lifnr_by_key.get(a["_dup_key"], set())) if a["_dup_key"] in dup_keys else 1
            a["dup_other"] = [
                {"lifnr": other, "name": name_by_lifnr.get(other, "")}
                for other in sorted(other_lifnrs)
            ]
            del a["_dup_key"]

        accounts.sort(key=lambda a: (a["lifnr"], a["bvtyp"]))

        return {
            "status": "ok",
            "accounts": accounts,
            "count": len(accounts),
            "duplicate_groups": len(dup_keys),
            "iban_available": iban_available,
        }

    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Handler-Registry  (method, tcode) -> function
# ---------------------------------------------------------------------------
def gui_va42_zterm_change(task: dict, payload: dict) -> dict:
    """
    Ändert ZTERM in Kundenverträgen via VA42 (SAP GUI Scripting).
    payload: { contracts: [vbeln, ...], new_zterm: "X004", _sap_auth: {...} }
    Nutzt laufende SAP-GUI-Session (G-5).
    """
    import time
    sap_auth   = payload.get("_sap_auth") or {}
    contracts  = payload.get("contracts", [])
    new_zterm  = str(payload.get("new_zterm", "")).strip()
    background = bool(payload.get("background", True))   # Standard: Hintergrund

    if not contracts:
        return {"status": "error", "message": "Keine Vertragsnummern übergeben"}
    if not new_zterm:
        return {"status": "error", "message": "new_zterm fehlt"}

    target_ashost = sap_auth.get("ashost", "")

    # Session holen: Auto-Login via _gui_session_with_sap_auth
    existing_session_hidden = False
    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    log.info("VA42: SAP GUI Session für User=%s (neu=%s, background=%s)",
             sap_auth.get("user"), should_close, background)
    if background:
        _hide_session_window(session)
        if not should_close:
            existing_session_hidden = True

    results = []
    try:
        for vbeln in contracts:
            vbeln = str(vbeln).strip()
            if not vbeln:
                continue
            step = {"vbeln": vbeln, "status": "ok", "message": ""}
            try:
                # /nVA42 aufrufen
                session.findById("wnd[0]/tbar[0]/okcd").text = "/nVA42"
                session.findById("wnd[0]").sendVKey(0)
                time.sleep(1.5)

                # Vertragsnummer eingeben
                session.findById("wnd[0]/usr/ctxtKEAD-VBELN").text = vbeln
                session.findById("wnd[0]").sendVKey(0)
                time.sleep(2.0)

                # ZTERM-Feld suchen und setzen
                try:
                    zf = session.findAllByName("VBKD-ZTERM")
                    if zf and zf.count > 0:
                        zf.elementAt(0).text = new_zterm
                    else:
                        step["status"]  = "warn"
                        step["message"] = "VBKD-ZTERM Feld nicht gefunden"
                        results.append(step)
                        continue
                except Exception as e:
                    step["status"]  = "warn"
                    step["message"] = f"ZTERM setzen: {e}"
                    results.append(step)
                    continue

                # Sichern (F11)
                session.findById("wnd[0]").sendVKey(11)
                time.sleep(1.0)
                step["message"] = f"ZTERM={new_zterm} gesetzt und gesichert"
            except Exception as e:
                step["status"]  = "error"
                step["message"] = str(e)
            results.append(step)

        ok    = sum(1 for r in results if r["status"] == "ok")
        warn  = sum(1 for r in results if r["status"] == "warn")
        err   = sum(1 for r in results if r["status"] == "error")
        log.info("gui_va42_zterm_change: %d ok, %d warn, %d err", ok, warn, err)
        return {
            "status":   "ok" if err == 0 else "partial",
            "ok":       ok,
            "warn":     warn,
            "errors":   err,
            "results":  results,
        }
    finally:
        if existing_session_hidden:
            _show_session_window(session)
        if should_close and connection:
            try:
                connection.CloseSession(session.Id)
            except Exception:
                pass


def gui_xd02_kzterm_change(task: dict, payload: dict) -> dict:
    """
    Aendert KNVV-ZTERM (Vertriebsbereich → Faktura-Tab, Screen 7325) via XD02.
    payload: { customers: [kunnr, ...], bukrs: "0439", new_zterm: "X004",
               vkorg: "0439", vtweg: "10", spart: "00", _sap_auth: {...} }
    """
    import time as _t
    sap_auth   = payload.get("_sap_auth") or {}
    customers  = payload.get("customers", [])
    bukrs      = str(payload.get("bukrs", "0439")).strip()
    new_zterm  = str(payload.get("new_zterm", "")).strip()
    background = bool(payload.get("background", True))
    vkorg      = str(payload.get("vkorg", bukrs)).strip()   # Default = bukrs (z.B. "0439")
    vtweg      = str(payload.get("vtweg", "10")).strip()
    spart      = str(payload.get("spart", "00")).strip()

    if not customers:
        return {"status": "error", "message": "Keine Kundennummern uebergeben"}
    if not new_zterm:
        return {"status": "error", "message": "new_zterm fehlt"}

    target_ashost = sap_auth.get("ashost", "")

    # Session holen
    existing_session_hidden = False
    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    log.info("XD02: Session fuer User=%s (neu=%s)", sap_auth.get("user"), should_close)
    if background:
        _hide_session_window(session)
        if not should_close:
            existing_session_hidden = True

    results = []
    try:
        # ── Session-Bereinigung vor dem ersten Kunden ──────────────────────
        # Wenn die Session z.B. noch den Mehrfachanmeldungs-Dialog offen hat
        # (wnd[1] aktiv), scheitern ALLE nachfolgenden wnd[0]-Operationen lautlos.
        # Hier einmalig vor der Schleife bereinigen.
        import time as _t
        # Pre-loop: Session bereinigen bevor wir Transaktionen aufrufen.
        # try/except statt findById(..., False) – False-Parameter funktioniert
        # in Python/win32com nicht zuverlässig (gibt None zurück auch wenn wnd[1] offen ist).
        for _pre in range(5):
            try:
                session.findById("wnd[1]")   # wirft Exception wenn nicht vorhanden
                _handle_multiple_logon_popup(session)
                _t.sleep(0.8)
                log.info("XD02 pre-loop: Popup-Bereinigung Versuch %d", _pre + 1)
            except Exception:
                break   # kein wnd[1] mehr → fertig

        for kunnr in customers:
            kunnr = str(kunnr).strip()
            if not kunnr:
                continue
            step = {"kunnr": kunnr, "status": "ok", "message": "", "zterm_old": "", "zterm_new": new_zterm}
            try:
                # ── 1. XD02 aufrufen ──────────────────────────────────────
                session.findById("wnd[0]/tbar[0]/okcd").text = "/nXD02"
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(2.0)

                # Popups direkt nach Navigation abräumen (Mehrfachanmeldung,
                # Hinweistext, Mode-Change-Dialog …) BEVOR wir Felder setzen.
                # Ohne diesen Schritt scheitern alle findById-Aufrufe auf wnd[0]
                # lautlos, wenn wnd[1] noch offen ist.
                for _pn in range(4):
                    try:
                        _wnd1 = session.findById("wnd[1]")   # Exception wenn nicht vorhanden
                        # Mehrfachanmeldungs-Dialog (App-Regel G-8) oder allg. Hinweis
                        if not _handle_multiple_logon_popup(session):
                            _wnd1.sendVKey(0)
                        _t.sleep(0.8)
                        log.info("XD02 %s: Post-Nav Popup Versuch %d behandelt", kunnr, _pn + 1)
                    except Exception:
                        break   # kein wnd[1] → weiter

                # ── 2. Einstiegsmaske befuellen ───────────────────────────────
                # BUKRS muss gefuellt sein – ohne Buchungskreis navigiert SAP nicht
                # weg von der Einstiegsmaske und TAXI_TABSTRIP_HEAD fehlt komplett.
                log.info("XD02 %s: Befuelle Einstiegsmaske (KUNNR=%s BUKRS=%s VKORG=%s VTWEG=%s SPART=%s)",
                         kunnr, kunnr, bukrs, vkorg, vtweg, spart)
                _fields_set = 0
                for fid, val in [
                    ("wnd[0]/usr/ctxtRF02D-KUNNR", kunnr),
                    ("wnd[0]/usr/ctxtRF02D-BUKRS", bukrs),    # Buchungskreis immer mitgeben (G-8)
                    ("wnd[0]/usr/ctxtRF02D-VKORG", vkorg),
                    ("wnd[0]/usr/ctxtRF02D-VTWEG", vtweg),
                    ("wnd[0]/usr/ctxtRF02D-SPART", spart),
                ]:
                    try:
                        session.findById(fid).text = val
                        _fields_set += 1
                    except Exception as _fe:
                        log.warning("XD02 %s: Feld '%s' nicht setzbar: %s", kunnr, fid, _fe)

                # Kein einziges Feld gesetzt → Screen vermutlich noch nicht bereit
                # Retry nach zusaetzlicher Wartezeit
                if _fields_set == 0:
                    log.warning("XD02 %s: 0 Felder gesetzt – Screen noch nicht bereit? Warte und retry …", kunnr)
                    _t.sleep(2.5)
                    for fid, val in [
                        ("wnd[0]/usr/ctxtRF02D-KUNNR", kunnr),
                        ("wnd[0]/usr/ctxtRF02D-BUKRS", bukrs),
                        ("wnd[0]/usr/ctxtRF02D-VKORG", vkorg),
                        ("wnd[0]/usr/ctxtRF02D-VTWEG", vtweg),
                        ("wnd[0]/usr/ctxtRF02D-SPART", spart),
                    ]:
                        try:
                            session.findById(fid).text = val
                            _fields_set += 1
                        except Exception as _fe2:
                            log.error("XD02 %s: Retry Feld '%s' fehlgeschlagen: %s", kunnr, fid, _fe2)
                    if _fields_set == 0:
                        raise RuntimeError(
                            f"XD02 Einstiegsmaske nicht erreichbar – kein Feld setzbar. "
                            f"SAP-Screen ist moeglicherweise kein XD02-Einstieg "
                            f"(Popup noch offen oder falsche Transaktion)."
                        )

                log.info("XD02 %s: %d/5 Felder gesetzt", kunnr, _fields_set)

                session.findById("wnd[0]").sendVKey(0)   # Enter
                _t.sleep(2.0)

                # ── 3. Evtl. Dialoge nach Enter bestaetigen ───────────────
                for _ in range(3):
                    try:
                        _wnd1 = session.findById("wnd[1]")   # Exception wenn nicht vorhanden
                        if not _handle_multiple_logon_popup(session):
                            _wnd1.sendVKey(0)
                        _t.sleep(0.8)
                    except Exception:
                        break   # kein wnd[1] → weiter

                # ── 4. Vertriebsbereich-Tab (T\03) auswaehlen ──────────────
                # Mit BUKRS gefuellt: TAXI_TABSTRIP_HEAD hat T\01=Allg, T\02=BuKr, T\03=VKBer
                tab_selected = False
                outer_tab_attempts = [
                    "wnd[0]/usr/tabsTAXI_TABSTRIP_HEAD/tabpT\\03",   # Vertriebsbereich (Standard)
                    "wnd[0]/usr/tabsTAXI_TABSTRIP_HEAD/tabpKNVV",
                    "wnd[0]/usr/tabsTABSTRIP_VERK/tabpT\\03",
                    "wnd[0]/usr/tabsTABSTRIP1/tabpT\\03",
                ]
                for tab_id in outer_tab_attempts:
                    try:
                        session.findById(tab_id).select()
                        _t.sleep(1.0)
                        tab_selected = True
                        log.info("XD02: Vertriebsbereich-Tab gewaehlt: %s", tab_id)
                        break
                    except Exception:
                        pass

                # ── 4b. Faktura-Unterreiter im Vertriebsbereich anwaehlen ────
                # Immer versuchen, da SAP sonst evtl. auf Vertrieb/Versand-Tab steht
                faktura_tab_selected = False
                faktura_tab_attempts = [
                    # Menü: Springen → Vertriebsbereichsdaten → Faktura  (zuverlaessigste Methode)
                    "wnd[0]/mbar/menu[2]/menu[1]/menu[2]",
                ]
                for ftab_id in faktura_tab_attempts:
                    try:
                        session.findById(ftab_id).select()
                        _t.sleep(1.0)
                        faktura_tab_selected = True
                        log.info("XD02: Faktura-Unterreiter gewaehlt: %s", ftab_id)
                        break
                    except Exception:
                        pass

                # Wenn weder Outer-Tab noch Faktura-Menü – letzter Fallback direkt
                if not tab_selected and not faktura_tab_selected:
                    log.warning("XD02: Weder Outer-Tab noch Faktura-Menü gefunden – versuche direkte Feld-Adressierung")

                # ── 5. KNVV-ZTERM lesen und setzen (Screen 7325, Faktura-Tab) ──
                # Pfade gemaess VBS-Vorlage (KNVV, nicht KNB1; Screen 7325, nicht 7215)
                # T\03 = Vertriebsbereich-Outer-Tab; ssubSUBSCREEN_BODY nach Faktura-Unterreiter
                field_paths = [
                    "wnd[0]/usr/tabsTAXI_TABSTRIP_HEAD/tabpT\\03/ssubSUBSCREEN_BODY:SAPMF02D:7325/ctxtKNVV-ZTERM",
                    "wnd[0]/usr/subSUBSCREEN_BODY:SAPMF02D:7325/ctxtKNVV-ZTERM",
                    "wnd[0]/usr/ssubSUBSCREEN_BODY:SAPMF02D:7325/ctxtKNVV-ZTERM",
                    "wnd[0]/usr/tabsTAXI_TABSTRIP_HEAD/tabpFAKT/ssubSUBSCREEN_BODY:SAPMF02D:7325/ctxtKNVV-ZTERM",
                    "wnd[0]/usr/tabsTABSTRIP_VERK/tabpT\\03/ssubSUBSCREEN_BODY:SAPMF02D:7325/ctxtKNVV-ZTERM",
                    "wnd[0]/usr/tabsTABSTRIP1/tabpT\\03/ssubSUBSCREEN_BODY:SAPMF02D:7325/ctxtKNVV-ZTERM",
                    "wnd[0]/usr/ctxtKNVV-ZTERM",
                ]

                zterm_old = ""
                zterm_field = None
                used_path   = ""

                for fp in field_paths:
                    try:
                        f = session.findById(fp)
                        zterm_old   = (f.text or "").strip()
                        zterm_field = f
                        used_path   = fp
                        log.info("XD02: Feld gefunden: %s  (alt='%s')", fp, zterm_old)
                        break
                    except Exception:
                        pass

                # Fallback: findAllByName
                if zterm_field is None:
                    for ftype in ("GuiCTextField", "GuiTextField"):
                        try:
                            zf = session.findAllByName("KNVV-ZTERM", ftype)
                            if zf and zf.count > 0:
                                zterm_field = zf.elementAt(0)
                                zterm_old   = (zterm_field.text or "").strip()
                                used_path   = f"findAllByName(KNVV-ZTERM,{ftype})"
                                log.info("XD02: Feld via findAllByName: alt='%s'", zterm_old)
                                break
                        except Exception:
                            pass

                step["zterm_old"] = zterm_old

                if zterm_field is None:
                    step["status"]  = "error"
                    step["message"] = "KNVV-ZTERM Feld nicht gefunden (alle Pfade versucht)"
                    log.error("XD02 %s: Feld nicht gefunden", kunnr)
                    # XD02 abbrechen
                    try:
                        session.findById("wnd[0]").sendVKey(12)
                    except Exception:
                        pass
                    results.append(step)
                    continue

                # Neuen Wert setzen
                zterm_field.setFocus()
                _t.sleep(0.1)
                zterm_field.text = new_zterm
                _t.sleep(0.3)
                log.info("XD02 %s: ZTERM %s→%s gesetzt via %s", kunnr, zterm_old, new_zterm, used_path)

                # ── 6. Sichern ────────────────────────────────────────────
                session.findById("wnd[0]").sendVKey(11)   # Ctrl+S / F11 = Sichern
                _t.sleep(1.5)

                # Evtl. Bestaetigungs-Dialog (z.B. Redundanzwarnung)
                try:
                    session.findById("wnd[1]").sendVKey(0)
                    _t.sleep(0.8)
                except Exception:
                    pass

                # ── 7. Statusbar pruefen (wie VBS-Vorlage) ────────────────
                try:
                    sbar = (session.findById("wnd[0]/sbar").text or "").strip()
                    log.info("XD02 %s: Statusbar nach Save: '%s'", kunnr, sbar)
                    sbar_l = sbar.lower()
                    if any(w in sbar_l for w in ("gesichert", "saved", "geaendert", "changed", "updated")):
                        step["message"] = f"KNVV-ZTERM {zterm_old}→{new_zterm} gesichert ({sbar})"
                    elif any(w in sbar_l for w in ("fehler", "error", "ungueltig", "invalid", "nicht definiert")):
                        step["status"]  = "error"
                        step["message"] = f"SAP Fehler: {sbar}"
                    else:
                        step["status"]  = "warn"
                        step["message"] = f"KNVV-ZTERM {zterm_old}→{new_zterm} – SAP: '{sbar}' (bitte pruefen)"
                except Exception:
                    step["message"] = f"KNVV-ZTERM {zterm_old}→{new_zterm} gesetzt (Statusbar nicht lesbar)"

            except Exception as e:
                step["status"]  = "error"
                step["message"] = str(e)
                log.exception("XD02 Ausnahme fuer Kunde %s", kunnr)
            finally:
                # XD02 schliessen → Easy Access Menu
                try:
                    session.findById("wnd[0]/tbar[0]/okcd").text = "/n"
                    session.findById("wnd[0]").sendVKey(0)
                    _t.sleep(0.5)
                except Exception:
                    pass
            results.append(step)

        ok   = sum(1 for r in results if r["status"] == "ok")
        warn = sum(1 for r in results if r["status"] == "warn")
        err  = sum(1 for r in results if r["status"] == "error")
        log.info("gui_xd02_kzterm_change: %d ok, %d warn, %d err", ok, warn, err)
        return {
            "status":  "ok" if err == 0 and warn == 0 else "partial",
            "ok":      ok,
            "warn":    warn,
            "errors":  err,
            "results": results,
        }
    finally:
        if existing_session_hidden:
            _show_session_window(session)
        if should_close and connection:
            try:
                connection.CloseSession(session.Id)
            except Exception:
                pass




def bapi_vendor_change(task: dict, payload: dict) -> dict:
    """
    Aendert Lieferantenstammdaten via BAPI_VENDOR_CHANGE.
    payload: { lifnr, centralData, centralDataX, companyData, companyDataX,
               purchasingData, purchasingDataX, _sap_auth }
    """
    sap_auth = payload.get("_sap_auth") or {}
    lifnr    = str(payload.get("lifnr", "")).strip()
    if not lifnr:
        return {"status": "error", "message": "lifnr fehlt"}

    conn = _get_rfc_connection(sap_auth)
    try:
        result = conn.call(
            "BAPI_VENDOR_CHANGE",
            VENDORNO        = lifnr,
            CENTRALDATA     = payload.get("centralData",     {}) or {},
            CENTRALDATAX    = payload.get("centralDataX",    {}) or {},
            COMPANYDATA     = payload.get("companyData",     {}) or {},
            COMPANYDATAX    = payload.get("companyDataX",    {}) or {},
            PURCHASINGDATA  = payload.get("purchasingData",  {}) or {},
            PURCHASINGDATAX = payload.get("purchasingDataX", {}) or {},
        )
        messages = result.get("RETURN", [])
        errors   = [m for m in messages if m.get("TYPE") in ("E", "A")]
        if errors:
            return {"status": "error",
                    "message": "; ".join(m.get("MESSAGE", "") for m in errors),
                    "messages": messages}
        conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
        return {"status": "ok", "messages": messages}
    finally:
        try:
            conn.close()
        except Exception:
            pass


def gui_mk02_zterm_change(task: dict, payload: dict) -> dict:
    """
    Aendert ZTERM (Zahlungsbedingung) in Lieferantenstammdaten via MK02 (SAP GUI).
    payload: { vendors: [lifnr, ...], new_zterm: "Z030", ekorg: "0001",
               bukrs: "0439", background: false, _sap_auth: {...} }
    """
    import time as _t
    sap_auth   = payload.get("_sap_auth") or {}
    vendors    = payload.get("vendors", [])
    new_zterm  = str(payload.get("new_zterm", "")).strip()
    ekorg      = str(payload.get("ekorg", "0001")).strip()
    background = bool(payload.get("background", False))

    if not vendors:
        return {"status": "error", "message": "Keine Lieferanten uebergeben"}
    if not new_zterm:
        return {"status": "error", "message": "new_zterm fehlt"}

    existing_session_hidden = False
    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    log.info("MK02-ZTERM: Session fuer User=%s (neu=%s)", sap_auth.get("user"), should_close)
    if background:
        _hide_session_window(session)
        if not should_close:
            existing_session_hidden = True

    results = []
    try:
        for _pre in range(3):
            try:
                session.findById("wnd[1]")
                _handle_multiple_logon_popup(session)
                _t.sleep(0.8)
            except Exception:
                break

        for lifnr in vendors:
            lifnr = str(lifnr).strip()
            if not lifnr:
                continue
            step = {"lifnr": lifnr, "status": "ok", "message": "", "zterm_new": new_zterm}
            try:
                session.findById("wnd[0]").maximize()
                session.findById("wnd[0]/tbar[0]/okcd").text = "/nMK02"
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(1.5)

                for _ml in range(3):
                    try:
                        session.findById("wnd[1]")
                        _handle_multiple_logon_popup(session)
                        _t.sleep(0.8)
                    except Exception:
                        break

                log.info("MK02-ZTERM %s: LIFNR=%s EKORG=%s", lifnr, lifnr, ekorg)
                for fid, val in [
                    ("wnd[0]/usr/chkRF02K-D0610", True),
                    ("wnd[0]/usr/ctxtRF02K-LIFNR", lifnr),
                    ("wnd[0]/usr/ctxtRF02K-EKORG", ekorg),
                ]:
                    try:
                        el = session.findById(fid)
                        if isinstance(val, bool):
                            el.selected = val
                        else:
                            el.text = val
                    except Exception as _fe:
                        log.debug("MK02-ZTERM %s: Feld %s: %s", lifnr, fid, _fe)

                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(2.0)

                for _ml in range(3):
                    try:
                        session.findById("wnd[1]")
                        if not _handle_multiple_logon_popup(session):
                            session.findById("wnd[1]").sendVKey(0)
                        _t.sleep(0.8)
                    except Exception:
                        break

                # Statusleiste nach Navigation pruefen (Fehlermeldung sichtbar machen)
                try:
                    sbar_nav = (session.findById("wnd[0]/sbar").text or "").strip()
                    if sbar_nav:
                        log.info("MK02-ZTERM %s: Statusbar nach Enter: '%s'", lifnr, sbar_nav)
                except Exception:
                    pass

                zterm_set = False
                # Alle bekannten Feldvarianten versuchen (SAP-systemabhaengig)
                for fid in [
                    "wnd[0]/usr/ctxtLFM1-ZTERM",   # Standardvariante (ctxt)
                    "wnd[0]/usr/txtLFM1-ZTERM",    # Text-Feld-Variante
                    "wnd[0]/usr/cmbLFM1-ZTERM",    # Combo-Box-Variante
                    "wnd[0]/usr/subSUB:SAPLMGM1:0220/ctxtLFM1-ZTERM",
                ]:
                    try:
                        el = session.findById(fid)
                        old = (el.text or "").strip()
                        el.text = new_zterm
                        step["zterm_old"] = old
                        zterm_set = True
                        log.info("MK02-ZTERM %s: Feld '%s' ZTERM '%s' -> '%s'", lifnr, fid, old, new_zterm)
                        break
                    except Exception:
                        pass

                if not zterm_set:
                    for name in ["LFM1-ZTERM", "ZTERM"]:
                        try:
                            fields = session.findAllByName(name)
                            if fields and fields.count > 0:
                                old = (fields.elementAt(0).text or "").strip()
                                fields.elementAt(0).text = new_zterm
                                step["zterm_old"] = old
                                zterm_set = True
                                log.info("MK02-ZTERM %s: findAllByName('%s') ZTERM '%s' -> '%s'", lifnr, name, old, new_zterm)
                                break
                        except Exception as _fe2:
                            log.debug("MK02-ZTERM %s: findAllByName(%s): %s", lifnr, name, _fe2)
                    if zterm_set:
                        pass  # found via findAllByName

                if not zterm_set:
                    log.error("MK02-ZTERM %s: LFM1-ZTERM nicht gefunden. Sbar='%s'",
                              lifnr, sbar_nav if "sbar_nav" in dir() else "?")
                    step["status"]  = "error"
                    step["message"] = "LFM1-ZTERM Feld nicht gefunden"
                    results.append(step)
                    try:
                        session.findById("wnd[0]/tbar[0]/okcd").text = "/n"
                        session.findById("wnd[0]").sendVKey(0)
                        _t.sleep(0.5)
                    except Exception:
                        pass
                    continue

                session.findById("wnd[0]/tbar[0]/btn[11]").press()
                _t.sleep(1.5)

                try:
                    sbar   = (session.findById("wnd[0]/sbar").text or "").strip()
                    sbar_l = sbar.lower()
                    log.info("MK02-ZTERM %s: Statusbar: '%s'", lifnr, sbar)
                    if any(w in sbar_l for w in ("gesichert", "saved", "geaendert", "changed")):
                        step["message"] = "ZTERM=" + new_zterm + " gesetzt (" + sbar + ")"
                    elif any(w in sbar_l for w in ("fehler", "error", "ungueltig", "invalid")):
                        step["status"]  = "error"
                        step["message"] = "SAP Fehler: " + sbar
                    else:
                        step["status"]  = "warn"
                        step["message"] = "ZTERM=" + new_zterm + " - Statusbar: '" + sbar + "'"
                except Exception:
                    step["message"] = "ZTERM=" + new_zterm + " gesetzt"

            except Exception as e:
                step["status"]  = "error"
                step["message"] = str(e)
                log.exception("MK02-ZTERM Ausnahme fuer Lieferant %s", lifnr)
            finally:
                try:
                    session.findById("wnd[0]/tbar[0]/okcd").text = "/n"
                    session.findById("wnd[0]").sendVKey(0)
                    _t.sleep(0.5)
                except Exception:
                    pass
            results.append(step)

        ok   = sum(1 for r in results if r["status"] == "ok")
        warn = sum(1 for r in results if r["status"] == "warn")
        err  = sum(1 for r in results if r["status"] == "error")
        log.info("gui_mk02_zterm_change: %d ok, %d warn, %d err", ok, warn, err)
        if ok > 0:
            _save_module_version(
                triggered_by="gui_mk02_zterm_change",
                description="MK02 ZTERM-Aenderung (" + new_zterm + "): " + str(ok) + " ok",
            )
        return {
            "status":  "ok" if err == 0 and warn == 0 else "partial",
            "ok":      ok, "warn": warn, "errors": err, "results": results,
        }
    except Exception as e:
        log.exception("gui_mk02_zterm_change: Unerwarteter Fehler")
        return {"status": "error", "message": str(e), "results": results}
    finally:
        if should_close and connection:
            try:
                connection.CloseConnection()
            except Exception:
                pass
        elif existing_session_hidden:
            try:
                _show_session_window(session)
            except Exception:
                pass


def gui_fk02_intad_change(task: dict, payload: dict) -> dict:
    """
    Aendert LFB1-INTAD (E-Mail Sachbearbeiter) via FK02 (SAP GUI Scripting).

    Exakt nach VBS-Aufzeichnung:
      1. maximize + /nFK02 + Enter
      2. Alle Checkboxen D0110-D0220+D0610 = True
      3. LIFNR setzen, BUKRS setzen + setFocus + caretPosition=4
      4. Enter -> Lieferantendaten laden
      5. 5x tbar[1]/btn[8] + txtLFB1-INTAD .text + setFocus + caretPosition
      6. btn[11] sichern, btn[12] zurueck

    payload: { vendors_intad: [{lifnr, email, bukrs}, ...],
               bukrs: "0439",  background: false,  _sap_auth: {...} }
    """
    import time as _t
    sap_auth      = payload.get("_sap_auth") or {}
    vendors_intad = payload.get("vendors_intad", [])
    bukrs         = str(payload.get("bukrs", "0439")).strip()
    background    = bool(payload.get("background", False))

    if not vendors_intad:
        return {"status": "error", "message": "vendors_intad fehlt"}

    existing_session_hidden = False
    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    log.info("FK02-INTAD: Session fuer User=%s (neu=%s)", sap_auth.get("user"), should_close)
    if background:
        _hide_session_window(session)
        if not should_close:
            existing_session_hidden = True

    results = []
    try:
        # Pre-loop: Mehrfachanmeldungs-Dialog abaeumen
        for _pre in range(3):
            try:
                session.findById("wnd[1]")
                _handle_multiple_logon_popup(session)
                _t.sleep(0.8)
            except Exception:
                break

        for entry in vendors_intad:
            lifnr     = str(entry.get("lifnr", "")).strip()
            new_email = str(entry.get("email", "")).strip()
            bukrs_v   = str(entry.get("bukrs", bukrs)).strip() or bukrs
            step = {"lifnr": lifnr, "status": "ok", "message": "", "email": new_email}
            if not lifnr:
                step["status"]  = "error"
                step["message"] = "LIFNR fehlt"
                results.append(step)
                continue
            try:
                # Schritt 1: FK02 aufrufen (exakt wie VBS)
                log.info("FK02-INTAD %s: Navigiere zu /nFK02 ...", lifnr)
                session.findById("wnd[0]").maximize()
                session.findById("wnd[0]/tbar[0]/okcd").text = "/nFK02"
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(1.5)
                try:
                    cur_tx = session.findById("wnd[0]/tbar[0]/okcd").text or ""
                    log.info("FK02-INTAD %s: Nach Navigation – tbar tcode='%s'", lifnr, cur_tx.strip())
                except Exception:
                    pass

                # Popups nach FK02-Navigation abaeumen
                for _ml in range(3):
                    try:
                        session.findById("wnd[1]")
                        if _handle_multiple_logon_popup(session):
                            _t.sleep(0.8)
                        else:
                            break
                    except Exception:
                        break

                # Schritt 2: Alle Checkboxen setzen (wie VBS)
                for chk in [
                    "wnd[0]/usr/chkRF02K-D0110",
                    "wnd[0]/usr/chkRF02K-D0120",
                    "wnd[0]/usr/chkRF02K-D0130",
                    "wnd[0]/usr/chkRF02K-D0210",
                    "wnd[0]/usr/chkRF02K-D0215",
                    "wnd[0]/usr/chkRF02K-D0220",
                    "wnd[0]/usr/chkRF02K-D0610",
                ]:
                    try:
                        session.findById(chk).selected = True
                    except Exception as _ce:
                        log.debug("FK02-INTAD %s: Checkbox %s: %s", lifnr, chk, _ce)

                # Schritt 3: LIFNR eingeben
                session.findById("wnd[0]/usr/ctxtRF02K-LIFNR").text = lifnr

                # Schritt 4: BUKRS + setFocus + caretPosition (wie VBS)
                bk_fld = session.findById("wnd[0]/usr/ctxtRF02K-BUKRS")
                bk_fld.text = bukrs_v
                bk_fld.setFocus()
                bk_fld.caretPosition = 4
                log.info("FK02-INTAD %s: LIFNR=%s BUKRS=%s", lifnr, lifnr, bukrs_v)

                # Schritt 5: Enter -> Lieferantendaten laden + 5x tbar[1]/btn[8] (wie VBS)
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(2.0)
                for _nav in range(5):
                    try:
                        session.findById("wnd[0]/tbar[1]/btn[8]").press()
                        _t.sleep(0.5)
                    except Exception as _ne:
                        log.debug("FK02-INTAD %s: btn[8] #%d: %s", lifnr, _nav + 1, _ne)
                        break

                # Schritt 6: txtLFB1-INTAD .text setzen + setFocus + caretPosition (wie VBS)
                try:
                    intad_fld = session.findById("wnd[0]/usr/txtLFB1-INTAD")
                    intad_old = (intad_fld.text or "").strip()
                    intad_fld.text = new_email
                    intad_fld.setFocus()
                    intad_fld.caretPosition = len(new_email)
                    log.info("FK02-INTAD %s: INTAD '%s' -> '%s'", lifnr, intad_old, new_email)
                    step["intad_old"] = intad_old
                except Exception as _ie:
                    log.error("FK02-INTAD %s: txtLFB1-INTAD nicht gefunden: %s", lifnr, _ie)
                    step["status"]  = "error"
                    step["message"] = "LFB1-INTAD nicht gefunden: " + str(_ie)
                    results.append(step)
                    try:
                        session.findById("wnd[0]/tbar[0]/okcd").text = "/n"
                        session.findById("wnd[0]").sendVKey(0)
                        _t.sleep(0.5)
                    except Exception:
                        pass
                    continue

                # Schritt 7: btn[11] sichern, btn[12] zurueck (wie VBS)
                session.findById("wnd[0]/tbar[0]/btn[11]").press()
                _t.sleep(1.5)
                try:
                    session.findById("wnd[0]/tbar[0]/btn[12]").press()
                    _t.sleep(0.5)
                except Exception:
                    pass

                # Statusleiste pruefen
                try:
                    sbar   = (session.findById("wnd[0]/sbar").text or "").strip()
                    sbar_l = sbar.lower()
                    log.info("FK02-INTAD %s: Statusbar: '%s'", lifnr, sbar)
                    if any(w in sbar_l for w in ("gesichert", "saved", "geaendert", "changed")):
                        step["message"] = "LFB1-INTAD gesetzt (" + sbar + ")"
                    elif any(w in sbar_l for w in ("fehler", "error", "ungueltig", "invalid")):
                        step["status"]  = "error"
                        step["message"] = "SAP Fehler: " + sbar
                    else:
                        step["status"]  = "warn"
                        step["message"] = "LFB1-INTAD gesetzt - Statusbar: '" + sbar + "'"
                except Exception:
                    step["message"] = "LFB1-INTAD '" + new_email + "' gesetzt"

            except Exception as e:
                step["status"]  = "error"
                step["message"] = str(e)
                log.exception("FK02-INTAD Ausnahme fuer Lieferant %s", lifnr)
            finally:
                try:
                    session.findById("wnd[0]/tbar[0]/okcd").text = "/n"
                    session.findById("wnd[0]").sendVKey(0)
                    _t.sleep(0.5)
                except Exception:
                    pass
            results.append(step)

        ok   = sum(1 for r in results if r["status"] == "ok")
        warn = sum(1 for r in results if r["status"] == "warn")
        err  = sum(1 for r in results if r["status"] == "error")
        log.info("gui_fk02_intad_change: %d ok, %d warn, %d err", ok, warn, err)
        if ok > 0:
            _save_module_version(
                triggered_by="gui_fk02_intad_change",
                description="FK02 LFB1-INTAD-Aenderung (" + bukrs + "): " + str(ok) + " ok",
            )
        return {
            "status":  "ok" if err == 0 and warn == 0 else "partial",
            "ok":      ok, "warn": warn, "errors": err, "results": results,
        }
    except Exception as e:
        log.exception("gui_fk02_intad_change: Unerwarteter Fehler")
        return {"status": "error", "message": str(e), "results": results}
    finally:
        if should_close and connection:
            try:
                connection.CloseConnection()
            except Exception:
                pass
        elif existing_session_hidden:
            try:
                _show_session_window(session)
            except Exception:
                pass

# ---------------------------------------------------------------------------
# SALES / CO-PA – Sales Report (VBRK/VBRP + optionales COPA CE4xxxx)
# ---------------------------------------------------------------------------
def copa_sales_report(task: dict, payload: dict) -> dict:
    """
    SAP Sales-Report mit Material, Kunde und Gesellschaft.

    Primärquelle: SD-Faktura-Belege via RFC_READ_TABLE (VBRK + VBRP + KNA1 + MAKT).
    Optional:     CO-PA Einzelposten via CE4<operating_concern> (konfigurierbar).

    Payload-Felder:
        comp_codes          str | list  Buchungskreise, kommagetrennt (leer = alle)
        date_from           str         Belegdatum von (YYYYMMDD oder DD.MM.YYYY)
        date_to             str         Belegdatum bis
        customer_filter     str         Kundennummer oder Prefix (optional)
        material_filter     str         Materialnummer oder Prefix (optional)
        source              str         "vbrk" (SD-Billing) | "copa" (COPA CE4)
        operating_concern   str         Ergebnisobjektbereich für COPA, z.B. "0001"
        maxrows             int         max. Datensätze (default 5000)

    Returns:
        {"rows": [...], "meta": {...}, "status": "ok"}
    """
    sap_auth  = payload.get("_sap_auth")
    source    = payload.get("source", "vbrk").lower()
    maxrows   = int(payload.get("maxrows", 5000))

    # Buchungskreis-Liste aufbauen
    raw_codes = payload.get("comp_codes", "") or payload.get("comp_code", "")
    if isinstance(raw_codes, list):
        comp_codes = [c.strip() for c in raw_codes if c.strip()]
    else:
        comp_codes = [c.strip() for c in str(raw_codes).split(",") if c.strip()]

    date_from_raw = payload.get("date_from", "")
    date_to_raw   = payload.get("date_to", "")
    try:
        dt_from = parse_date(date_from_raw, default_today=False) if date_from_raw else None
        dt_to   = parse_date(date_to_raw,   default_today=True)  if date_to_raw   else None
    except ValueError as e:
        return {"status": "error", "message": str(e)}

    date_from_sap = dt_from.strftime("%Y%m%d") if dt_from else ""
    date_to_sap   = dt_to.strftime("%Y%m%d")   if dt_to   else ""

    customer_filter = (payload.get("customer_filter") or "").strip()
    material_filter = (payload.get("material_filter") or "").strip()

    # CO-PA-Lesezugriff immer über Service-Account (RFC_COFACE) —
    # COPA-Tabellen erfordern spezielle Leseberechtigungen, die HUEMMKMA nicht hat.
    sys_id = (sap_auth or {}).get("sap_system", "").upper() or "SAP"
    log.info("COPA-Import: verwende Service-Account für CE1-Lesezugriff auf %s.", sys_id)
    conn = _rfc_connection_service_account(sap_auth)

    try:
        rows = []

        if source == "copa":
            concern = (payload.get("operating_concern") or "0001").strip()
            # CE1xxxx = CO-PA Ist-Einzelposten Cost-Based (was KE24 anzeigt)
            # CE2xxxx = Plan-Einzelposten
            # CE4xxxx = Ergebnissegmente (Stamm)
            table = "CE1" + concern

            def _is_table_empty_err(ex):
                s = str(ex)
                return "TABLE_WITHOUT_DATA" in s or ("718" in s and "AD" in s)

            # --- WHERE-Filter: GJAHR + PERDE ---
            # VRGAR = 'F' NICHT im WHERE: RFC_READ_TABLE kann VRGAR in CE1-Tabellen
            # nicht als WHERE-Bedingung auswerten (TABLE_WITHOUT_DATA trotz vorhandener Daten).
            # VRGAR wird stattdessen client-seitig gefiltert.
            # BUKRS wird nach DD03L-Bestätigung ergänzt (s.u.).
            options    = []
            first_cond = True
            if dt_from:
                options.append({"TEXT": "GJAHR >= '" + dt_from.strftime("%Y") + "'"})
                first_cond = False
            if dt_to:
                pfx = "" if first_cond else "AND "
                options.append({"TEXT": pfx + "GJAHR <= '" + dt_to.strftime("%Y") + "'"})
                first_cond = False
            # PERDE (Buchungsperiode 001-012) ergänzen wenn Datum-Range innerhalb eines Jahres liegt
            # → drastisch weniger Zeilen (CE11000 hat > 16.000 Zeilen/Jahr!)
            if dt_from and dt_to and dt_from.year == dt_to.year:
                options.append({"TEXT": "AND PERDE >= '" + str(dt_from.month).zfill(3) + "'"})
                options.append({"TEXT": "AND PERDE <= '" + str(dt_to.month).zfill(3) + "'"})
                log.info("COPA: PERDE-WHERE ergänzt: %s–%s (Monat %d–%d in GJAHR %d).",
                         str(dt_from.month).zfill(3), str(dt_to.month).zfill(3),
                         dt_from.month, dt_to.month, dt_from.year)
            log.info("COPA: WHERE initial: %s", [o["TEXT"] for o in options])

            # --- Felder: RFC_READ_TABLE Limit 512 Bytes/Zeile ---
            # CE11000 ist sehr breit (VVxxx-Wertfelder) → nur benötigte Felder angeben.
            # Basis-Felder (aus SE16N bestätigt, ~63 Bytes): BUKRS optional
            # Platzhalter — werden nach DD03L-Validierung neu gesetzt (s.u.)
            base_no_bukrs = ["GJAHR", "PERDE", "BUDAT", "VRGAR", "WAERS", "VBELN", "KNDNR", "ARTNR"]
            base_w_bukrs  = base_no_bukrs + ["BUKRS"]  # Kompatibilitäts-Alias

            # --- DD03L: alle Felder von CE1xxxx lesen ---
            amount_vv  = []   # CURR-Felder  = Betragsfelder
            qty_vv     = []   # QUAN-Felder  = Mengenfelder
            rev_vv     = []   # VVU*/VVE*    = Revenue-Kandidaten
            cost_vv    = []   # VVK*/WEINS   = Kostenfelder (COGS-Kostenschichtung)
            dd_all_fns = set()  # alle Feldnamen lt. DDIC
            try:
                dd_opts = [{"TEXT": "TABNAME = '" + table + "'"}]
                dd_rows = _rfc_read(conn, "DD03L",
                                    ["FIELDNAME", "DATATYPE", "LENG"],
                                    dd_opts, maxrows=400)
                for dr in dd_rows:
                    fn = (dr.get("FIELDNAME") or "").strip()
                    dt = (dr.get("DATATYPE") or "").strip()
                    if not fn or fn.startswith("."):
                        continue
                    dd_all_fns.add(fn)
                    if fn.startswith("VV"):
                        if dt in ("CURR", "DEC", "FLTP"):
                            amount_vv.append(fn)
                            if fn.startswith("VVK"):
                                cost_vv.append(fn)   # Kostenfeld (VVK05=Rohst., VVK10=Kauft., ...)
                        elif dt == "QUAN":
                            qty_vv.append(fn)
                    # ERLOS = Revenue, ABSMG = Sales Quantity — standard COPA-Felder (kein VV-Prefix)
                    elif fn == "ERLOS" and dt in ("CURR", "DEC", "FLTP"):
                        amount_vv.append(fn)   # Fallback nach VVU/VVE
                    elif fn == "ABSMG" and dt in ("QUAN", "DEC", "FLTP"):
                        qty_vv.insert(0, fn)   # Primäres Mengenfeld (VVP01 als Fallback)
                    # WEINS = Wareneinsatz (Goods Usage) — kein VV-Prefix, kein ERLOS
                    elif fn == "WEINS" and dt in ("CURR", "DEC", "FLTP"):
                        cost_vv.insert(0, fn)  # Erster Kostenkomplex
                rev_vv = [f for f in amount_vv
                          if f.startswith("VVU") or f.startswith("VVE") or f == "ERLOS"]
                # Explizit-Fallback: bekannte Kostenfelder erzwingen, falls DD03L sie nicht fand
                # (passiert wenn DATATYPE in DD03L ≠ CURR/DEC/FLTP oder DD03L nicht lesbar)
                for _xf in ["WEINS", "VVK05", "VVK10", "VVK15"]:
                    if _xf in dd_all_fns and _xf not in cost_vv:
                        cost_vv.insert(0 if _xf == "WEINS" else len(cost_vv), _xf)
                        log.info("COPA: Kostenfeld %s explizit ergänzt (DD03L-Fallback).", _xf)
                log.info("COPA DD03L: %d Felder gesamt, %d Betrag (%d Revenue), %d Menge, %d Kosten in %s.",
                         len(dd_all_fns), len(amount_vv), len(rev_vv), len(qty_vv), len(cost_vv), table)
                if rev_vv:
                    log.info("COPA Revenue-Kand.: %s", rev_vv)
                if qty_vv:
                    log.info("COPA Mengenfelder : %s", qty_vv)
                if cost_vv:
                    log.info("COPA Kostenfelder : %s", cost_vv[:8])
            except Exception as _de:
                log.warning("COPA: DD03L für %s nicht lesbar: %s", table, str(_de)[:100])

            # BUKRS in WHERE ergänzen → drastisch weniger Zeilen (5000-Limit-Schutz)
            # SAP speichert BUKRS intern 4-stellig mit führenden Nullen → '0435'
            if comp_codes and "BUKRS" in dd_all_fns:
                codes_4d = list({c.zfill(4) for c in comp_codes})
                pfx = "AND " if options else ""
                if len(codes_4d) == 1:
                    options.append({"TEXT": pfx + "BUKRS = '" + codes_4d[0] + "'"})
                else:
                    # Mehrere Buchungskreise: OR-Verknüpfung (bleibt <72 Zeichen für ≤5 Codes)
                    cond = " OR ".join("BUKRS = '" + c + "'" for c in codes_4d)
                    options.append({"TEXT": pfx + "(" + cond + ")"})
                log.info("COPA: WHERE BUKRS=%s ergänzt → %s", codes_4d,
                         [o["TEXT"] for o in options])
            elif comp_codes:
                log.warning("COPA: BUKRS nicht in DDIC — WHERE-Filter auf Buchungskreis nicht möglich!")

            # Basis-Felder: nur nehmen wenn in DD03L bestätigt
            # WICHTIG: Nicht-existente Felder in RFC_READ_TABLE FIELDS → TABLE_WITHOUT_DATA (nicht FIELD_NOT_VALID)!
            # WRTTP = Währungstyp (10=BuKrs-Währg, 12=BuKrs+PrCtr, B0=Konzernwährg, B2=Konzern+PrCtr)
            # KE24 filtert standardmäßig auf WRTTP='10' → wir müssen dasselbe tun!
            _must_cands = ["GJAHR", "PERDE", "BUDAT", "VRGAR", "WRTTP"]
            _opt_cands  = ["VBELN", "KNDNR", "ARTNR", "BUKRS", "VKORG", "FKART", "AUBEL", "VRKME", "ABSMG_ME"]
            # VKORG     = Verkaufsorganisation (SOrg in KE24, z.B. "C060")
            # FKART     = Faktura-Art (BllT in KE24, z.B. "ZAF1", "ZAF2")
            # AUBEL     = Kundenauftrag (Sales Order in KE24)
            # VRKME     = Verkaufsmengeneinheit (ME-Spalte, oft nicht in CE11000)
            # ABSMG_ME  = Mengeneinheit zu ABSMG (Abrechnungsmenge), Data Element MEINS
            # Bekannte Kostenfelder: immer in Base-Felder aufnehmen (unabhängig vom value_tries-Fallback)
            _cost_cands = ["WEINS", "VVK05", "VVK10", "VVK15"]
            if dd_all_fns:
                _must = [f for f in _must_cands if f in dd_all_fns]
                _skip_must = [f for f in _must_cands if f not in dd_all_fns]
                if _skip_must:
                    log.warning("COPA: Felder nicht in CE11000-DDIC, werden entfernt: %s", _skip_must)
                _confirmed_opt = [f for f in _opt_cands if f in dd_all_fns]
                _skip_opt = [f for f in _opt_cands if f not in dd_all_fns]
                if _skip_opt:
                    log.info("COPA: Opt. Felder nicht in DDIC: %s", _skip_opt)
                _confirmed_cost = [f for f in _cost_cands if f in dd_all_fns]
                _skip_cost = [f for f in _cost_cands if f not in dd_all_fns]
                if _skip_cost:
                    log.info("COPA: Kostenfelder nicht in DDIC: %s", _skip_cost)
                if _confirmed_cost:
                    log.info("COPA: Kostenfelder fix in Base: %s", _confirmed_cost)
            else:
                # DD03L nicht lesbar → alle versuchen
                _must = _must_cands
                _confirmed_opt = _opt_cands
                _confirmed_cost = _cost_cands
            # VRGAR immer einschließen (wird für client-seitigen Filter gebraucht)
            if "VRGAR" not in _must:
                _must = ["VRGAR"] + _must

            base_all    = _must + _confirmed_opt + _confirmed_cost   # + Kostenfelder immer dabei
            base_no_bkr = [f for f in base_all if f != "BUKRS"]      # ohne BUKRS
            base_min    = _must + _confirmed_cost                     # Pflicht + Kosten

            # Wertfelder-Tries: alle Revenue-Felder zuerst, dann schrittweise reduzieren
            # CE11000: 40 CURR-Felder, 512-Byte-Limit → alle 12 VVU/VVE + 1 VVP ≈ 200 Bytes → ok
            value_tries = []
            if rev_vv and qty_vv:
                # Primärer Versuch: Revenue + Kosten + Menge (max. ~20 Felder, gut innerhalb 512 Bytes)
                value_tries.append(rev_vv + cost_vv[:6] + qty_vv[:1])
                value_tries.append(rev_vv + qty_vv[:1])         # ohne Kosten (Fallback)
                value_tries.append(rev_vv[:6] + qty_vv[:1])     # 6 Revenue + Menge
                value_tries.append(rev_vv[:3] + qty_vv[:1])     # 3 Revenue + Menge
            if rev_vv:
                value_tries.append(rev_vv + cost_vv[:6])        # Revenue + Kosten ohne Menge
                value_tries.append(rev_vv)                       # alle Revenue ohne Menge
                value_tries.append(rev_vv[:6])
                value_tries.append(rev_vv[:3])
            if amount_vv and qty_vv:
                value_tries.append(amount_vv[:3] + qty_vv[:1])
            if amount_vv:
                value_tries.append(amount_vv[:3])
            value_tries += [
                ["VV010", "VV050"],
                ["VV010"],
                ["WRBTR", "ABSMG"],
                ["WRBTR"],
                [],
            ]

            copa_rows     = None
            used_vfields  = []
            has_bukrs     = False
            table_no_data = False

            # Basen in ABSTEIGENDER Vollständigkeit: erst voll (mit BUKRS), dann ohne, dann minimal
            # → BUKRS im ersten Versuch → Client-Filter funktioniert; Fallback auf schmalere Bases
            bases_to_try = []
            bases_to_try.append(base_all)                             # vollständig (mit BUKRS)
            if base_no_bkr != base_all:
                bases_to_try.append(base_no_bkr)                     # ohne BUKRS
            if base_min not in (base_no_bkr, base_all):
                bases_to_try.append(base_min)                         # nur Pflichtfelder

            for base in bases_to_try:
                if copa_rows is not None:
                    break
                base_twd = False   # TABLE_WITHOUT_DATA für diese Base
                for vf in value_tries:
                    # Duplikate entfernen (Kostenfelder sind jetzt in base UND ggf. in cost_vv)
                    fields_try = list(dict.fromkeys(base + vf))
                    log.info("COPA: Versuch mit Feldern: %s", fields_try)
                    try:
                        copa_rows    = _rfc_read(conn, table, fields_try, options, maxrows=maxrows)
                        used_vfields = vf
                        has_bukrs    = "BUKRS" in base
                        log.info("COPA: %d Zeilen aus %s (Wertfelder=%s, BUKRS=%s).",
                                 len(copa_rows), table, vf or "keine", has_bukrs)
                        break
                    except Exception as _fe:
                        _fe_s = str(_fe)
                        if _is_table_empty_err(_fe):
                            base_twd = True
                            log.warning("COPA: TABLE_WITHOUT_DATA (base=%s, vf=%s). Nächste Base.",
                                        [f for f in base if f not in _must] or "min", vf)
                            break   # gleiches WHERE → andere vf helfen nicht; aber andere base prüfen
                        if "DATA_BUFFER_EXCEEDED" in _fe_s or "FIELD_NOT_VALID" in _fe_s:
                            log.warning("COPA: Felder nicht lesbar: %s. Nächste Runde.", _fe_s[:100])
                            continue
                        return {"status": "error", "message": f"CE11000 Lesefehler: {_fe_s}"}
                if base_twd and copa_rows is None:
                    table_no_data = True   # alle bases für diesen vf-set gescheitert

            if copa_rows is None:
                gjahr_from = str(dt_from.year) if dt_from else "?"
                gjahr_to   = str(dt_to.year)   if dt_to   else "?"
                if table_no_data:
                    return {
                        "rows": [], "status": "ok",
                        "warning": (
                            f"CE11000: Keine Buchungen für GJAHR {gjahr_from}–{gjahr_to}. "
                            f"Bitte einen anderen Zeitraum wählen."
                        ),
                        "meta": {"count": 0, "source": "copa"},
                    }
                return {"status": "error",
                        "message": "CE11000: Kein lesbares Feldschema. "
                                   "Bitte RFC_READ_TABLE-Berechtigung für CE11000 prüfen."}

            # Diagnose: erste Zeile ausgeben — welche Felder haben tatsächlich Werte?
            if copa_rows:
                first_row = copa_rows[0]
                nonzero = {k: str(v).strip() for k, v in first_row.items()
                           if str(v or "").strip() not in ("", "0", "0.000", "0.00", "0.0")}
                log.info("COPA Diagnose (Zeile 1 von %d): GJAHR=%s VRGAR=%s BUKRS=%s "
                         "Nicht-Null-Felder=%s",
                         len(copa_rows),
                         (first_row.get("GJAHR") or "?").strip(),
                         (first_row.get("VRGAR") or "?").strip(),
                         (first_row.get("BUKRS") or "?").strip(),
                         list(nonzero.keys()))
                # Alle VV-Felder im Rohformat loggen → zeigt exakte SAP-Rückgabe inkl. Whitespace
                vv_raw = {k: repr(v) for k, v in first_row.items() if k.startswith("VV")}
                if vv_raw:
                    log.info("COPA Diagnose VV-Felder ROH (Zeile 1): %s", vv_raw)

            # Client-seitiger VRGAR-Filter: nur Ist-Buchungen (F = Faktura/Ist)
            # VRGAR kann nicht im RFC_READ_TABLE WHERE verwendet werden (CE1-Tabellen-Einschränkung)
            before_vrgar = len(copa_rows)
            copa_rows = [r for r in copa_rows if (r.get("VRGAR") or "").strip() == "F"]
            log.info("COPA: VRGAR='F'-Filter: %d → %d Zeilen.", before_vrgar, len(copa_rows))

            # Client-seitiger WRTTP-Filter: nur Währungstyp '10' (Buchungskreiswährung)
            # KE24 zeigt standardmäßig WRTTP=10 (Company Code Currency).
            # CE11000 speichert Beträge für jeden Währungstyp (10,12,B0,B2) → ohne Filter 4× zu hoch!
            if "WRTTP" in dd_all_fns:
                before_wrttp = len(copa_rows)
                copa_rows = [r for r in copa_rows if (r.get("WRTTP") or "").strip() == "10"]
                log.info("COPA: WRTTP='10'-Filter (BuKrs-Währg): %d → %d Zeilen.", before_wrttp, len(copa_rows))
            else:
                log.warning("COPA: WRTTP nicht im DDIC — Währungstyp-Filter übersprungen "
                            "(Beträge können mehrfach gezählt sein!).")

            # Client-seitiger BUKRS-Filter
            # CE11000 kann BUKRS ohne führende Null speichern (z.B. "435" statt "0435")
            if comp_codes and has_bukrs:
                norm_codes = set()
                for c in comp_codes:
                    norm_codes.add(c)
                    norm_codes.add(c.lstrip("0") or "0")   # "0435" → "435"
                    norm_codes.add(c.zfill(4))              # "435"  → "0435"
                before = len(copa_rows)
                copa_rows = [r for r in copa_rows if r.get("BUKRS", "").strip() in norm_codes]
                log.info("COPA: BUKRS-Filter %s (normalisiert: %s): %d → %d Zeilen.",
                         comp_codes, sorted(norm_codes), before, len(copa_rows))
            elif comp_codes:
                log.warning("COPA: BUKRS nicht in Feldern — Buchungskreis-Filter übersprungen.")

            def _or_opts(field: str, vals: list) -> list:
                """RFC_READ_TABLE OPTIONS mit OR-Bedingungen (SAIS-kompatibel, kein IN-Operator)."""
                opts = []
                for i, v in enumerate(vals):
                    pfx = "" if i == 0 else " OR "
                    opts.append({"TEXT": pfx + field + " = '" + v + "'"})
                return opts

            # KNA1-Lookup für Kundennamen (COPA) — OR statt IN (SAIS blockt IN-Klausel)
            kndnr_set = {(r.get("KNDNR") or "").strip() for r in copa_rows if (r.get("KNDNR") or "").strip()}
            copa_kna1 = {}
            if kndnr_set:
                kndnr_list = list(kndnr_set)
                for i in range(0, len(kndnr_list), 80):
                    chunk = kndnr_list[i:i+80]
                    try:
                        kna1_r = _rfc_read(conn, "KNA1", ["KUNNR", "NAME1"],
                                           _or_opts("KUNNR", chunk), maxrows=5000)
                        for k in kna1_r:
                            copa_kna1[k["KUNNR"].strip()] = k.get("NAME1", "").strip()
                    except Exception as e_kna1:
                        log.warning("COPA: KNA1-Lookup fehlgeschlagen: %s", str(e_kna1)[:120])
            log.info("COPA: KNA1-Lookup: %d Kundennamen geladen (aus %d eindeutigen KNDNR).",
                     len(copa_kna1), len(kndnr_set))

            # MAKT-Lookup für Materialbeschreibungen (COPA) — OR statt IN, SPRAS-Filter Python-seitig
            artnr_set = {(r.get("ARTNR") or "").strip() for r in copa_rows if (r.get("ARTNR") or "").strip()}
            copa_makt = {}
            if artnr_set:
                artnr_list = list(artnr_set)
                for i in range(0, len(artnr_list), 80):
                    chunk = artnr_list[i:i+80]
                    try:
                        makt_r = _rfc_read(conn, "MAKT", ["MATNR", "SPRAS", "MAKTX"],
                                           _or_opts("MATNR", chunk), maxrows=5000)
                        for m in makt_r:
                            if (m.get("SPRAS") or "").strip() != "D":
                                continue
                            matnr_k = m["MATNR"].strip()
                            maktx   = m.get("MAKTX", "").strip()
                            copa_makt[matnr_k] = maktx
                            copa_makt[matnr_k.lstrip("0") or "0"] = maktx
                    except Exception as e_makt:
                        log.warning("COPA: MAKT-Lookup fehlgeschlagen: %s", str(e_makt)[:120])
            log.info("COPA: MAKT-Lookup: %d Materialtexte geladen (aus %d eindeutigen ARTNR).",
                     len(copa_makt), len(artnr_set))

            # VBRP-Lookup als Fallback für Revenue/Menge (CE11000 VVU/VVE sind in laufendem Jahr oft 0)
            # Join: CE11000.VBELN + CE11000.ARTNR = VBRP.VBELN + VBRP.MATNR
            # VBELN in CE11000 kann weniger als 10 Zeichen haben (Stripping) → auf 10 Stellen auffüllen
            vbeln_raw_set = {(r.get("VBELN") or "").strip() for r in copa_rows if (r.get("VBELN") or "").strip()}
            # Für SAP-Abfrage immer auf 10 Stellen auffüllen (VBELN = CHAR(10))
            vbeln_padded  = {v: v.zfill(10) for v in vbeln_raw_set}
            vbrp_idx      = {}   # key: (vbeln_10, matnr) → {netwr, fkimg, vrkme}
            if vbeln_padded:
                padded_list = list(set(vbeln_padded.values()))
                for i in range(0, len(padded_list), 80):
                    chunk = padded_list[i:i+80]
                    try:
                        vbrp_r = _rfc_read(conn, "VBRP",
                                           ["VBELN", "POSNR", "MATNR", "NETWR", "FKIMG", "VRKME"],
                                           _or_opts("VBELN", chunk), maxrows=5000)
                        for pos in vbrp_r:
                            vbeln_10 = pos["VBELN"].strip().zfill(10)
                            matnr_k  = pos["MATNR"].strip()
                            vbrp_idx[(vbeln_10, matnr_k)] = {
                                "netwr": _safe_float(pos.get("NETWR", "")),
                                "fkimg": _safe_float(pos.get("FKIMG", "")),
                                "vrkme": (pos.get("VRKME") or "").strip(),
                            }
                    except Exception as e_vbrp:
                        log.warning("COPA: VBRP-Lookup fehlgeschlagen: %s", str(e_vbrp)[:120])
            log.info("COPA: VBRP-Lookup: %d Positionen geladen (aus %d VBELN).",
                     len(vbrp_idx), len(vbeln_raw_set))

            # Fallback wenn VBELN-Join leer: VBRK nach Datum lesen → Join über KUNAG+MATNR+Monat
            # RFC_COFACE hat keine S_TABU_DIS für VBRK → User-Connection (HUEMMKMA) verwenden
            vbrp_copa_idx = {}   # key: (kunnr, matnr, month_2d) → {netwr, fkimg, vrkme}
            if len(vbrp_idx) == 0 and (date_from_sap or date_to_sap):
                log.info("COPA: VBELN-Join leer → Fallback VBRK/VBRP nach Datum (User-Connection).")
                conn_vbrk = None
                try:
                    conn_vbrk = _rfc_connection_with_auth(sap_auth)
                    log.info("COPA: User-Connection für VBRK-Fallback geöffnet.")
                except Exception as e_uc:
                    log.warning("COPA: User-Connection fehlgeschlagen → VBRK-Fallback übersprungen: %s",
                                str(e_uc)[:100])
                if conn_vbrk:
                    try:
                        vbrk_fb_opts = []
                        # FKDAT-Range auf einer Zeile (SAIS: mehrzeilige OPTIONS → TABLE_WITHOUT_DATA)
                        if date_from_sap and date_to_sap:
                            vbrk_fb_opts.append({"TEXT": "FKDAT >= '" + date_from_sap + "' AND FKDAT <= '" + date_to_sap + "'"})
                        elif date_from_sap:
                            vbrk_fb_opts.append({"TEXT": "FKDAT >= '" + date_from_sap + "'"})
                        elif date_to_sap:
                            vbrk_fb_opts.append({"TEXT": "FKDAT <= '" + date_to_sap + "'"})
                        if comp_codes and len(comp_codes) == 1:
                            vbrk_fb_opts.append({"TEXT": "AND BUKRS = '" + comp_codes[0].zfill(4) + "'"})
                        try:
                            vbrk_fb = _rfc_read(conn_vbrk, "VBRK",
                                                ["VBELN", "KUNAG", "FKDAT", "WAERS"],
                                                vbrk_fb_opts, maxrows=maxrows)
                            vbrk_fb_idx = {r["VBELN"].strip(): r for r in vbrk_fb}
                            log.info("COPA: VBRK-Fallback: %d Belege geladen.", len(vbrk_fb_idx))
                            # VBRP für gefundene VBELN lesen
                            vbeln_fb_list = list(vbrk_fb_idx.keys())
                            for i in range(0, len(vbeln_fb_list), 80):
                                chunk_fb = vbeln_fb_list[i:i+80]
                                try:
                                    vbrp_fb_r = _rfc_read(conn_vbrk, "VBRP",
                                                          ["VBELN", "MATNR", "NETWR", "FKIMG", "VRKME"],
                                                          _or_opts("VBELN", chunk_fb), maxrows=5000)
                                    for pos in vbrp_fb_r:
                                        hdr   = vbrk_fb_idx.get(pos["VBELN"].strip(), {})
                                        fkdat = hdr.get("FKDAT", "")
                                        m2d   = fkdat[4:6] if len(fkdat) >= 6 else "00"
                                        kunnr = hdr.get("KUNAG", "").strip()
                                        matnr = pos["MATNR"].strip()
                                        key   = (kunnr, matnr, m2d)
                                        if key not in vbrp_copa_idx:
                                            vbrp_copa_idx[key] = {"netwr": 0.0, "fkimg": 0.0, "vrkme": ""}
                                        vbrp_copa_idx[key]["netwr"] += _safe_float(pos.get("NETWR", ""))
                                        vbrp_copa_idx[key]["fkimg"] += _safe_float(pos.get("FKIMG", ""))
                                        if not vbrp_copa_idx[key]["vrkme"]:
                                            vbrp_copa_idx[key]["vrkme"] = (pos.get("VRKME") or "").strip()
                                except Exception as e_fb2:
                                    log.warning("COPA: VBRP-Fallback chunk fehlgeschlagen: %s", str(e_fb2)[:100])
                            log.info("COPA: VBRP-Fallback-Index: %d Einträge (KUNNR+MATNR+Monat).", len(vbrp_copa_idx))
                        except Exception as e_vbrk_fb:
                            log.warning("COPA: VBRK-Fallback fehlgeschlagen: %s", str(e_vbrk_fb)[:120])
                    finally:
                        try:
                            conn_vbrk.close()
                        except Exception:
                            pass

            # Diagnose KNA1/MAKT für erste 3 Zeilen
            for _di, _dr in enumerate(copa_rows[:3]):
                _dk = (_dr.get("KNDNR") or "").strip()
                _da = (_dr.get("ARTNR") or "").strip()
                log.info("COPA Diagnose[%d]: KNDNR=%r→kname=%r | ARTNR=%r(len=%d)→mtext=%r",
                         _di, _dk, copa_kna1.get(_dk, "N/A"),
                         _da, len(_da),
                         copa_makt.get(_da) or copa_makt.get(_da.zfill(18)) or "N/A")

            # Revenue-/Mengen-Kandidatenlisten (außerhalb Schleife berechnen)
            _rev_cands = (rev_vv if rev_vv else []) + \
                         (amount_vv if amount_vv else []) + \
                         ["VV010", "WRBTR"]
            _qty_cands = (qty_vv if qty_vv else []) + ["VV050", "ABSMG"]
            log.info("COPA Revenue-Kandidaten: %s", _rev_cands[:8])

            for r in copa_rows:
                gjahr_raw = (r.get("GJAHR") or "").strip()
                perde_raw = (r.get("PERDE") or "").strip()
                budat_raw = (r.get("BUDAT") or "").strip()
                if budat_raw and budat_raw != "00000000":
                    budat_disp = budat_raw
                elif gjahr_raw and perde_raw:
                    budat_disp = gjahr_raw + perde_raw.zfill(2) + "01"
                elif gjahr_raw:
                    budat_disp = gjahr_raw + "0101"
                else:
                    budat_disp = ""
                # Revenue: erstes VV-Feld mit konvertiertem Float != 0.0
                netwr_val = next(
                    (v for f in _rev_cands
                     for v in [_safe_float(r.get(f, ""))]
                     if v != 0.0),
                    0.0)
                fkimg_val = next(
                    (v for f in _qty_cands
                     for v in [_safe_float(r.get(f, ""))]
                     if v != 0.0),
                    0.0)
                kndnr_k   = (r.get("KNDNR") or "").strip()
                artnr_k   = (r.get("ARTNR") or "").strip()
                vbeln_k   = (r.get("VBELN") or "").strip()
                vbeln_10  = vbeln_k.zfill(10)   # VBRP.VBELN ist immer 10-stellig
                # MAKT: genaue Suche, dann ohne führende Nullen
                mtext_val = (copa_makt.get(artnr_k)
                             or copa_makt.get(artnr_k.lstrip("0") or "0")
                             or "")
                # VBRP-Fallback 1: direkt über VBELN (zfill 10)
                vbrp_pos  = vbrp_idx.get((vbeln_10, artnr_k), {})
                if netwr_val == 0.0:
                    netwr_val = vbrp_pos.get("netwr", 0.0)
                if fkimg_val == 0.0:
                    fkimg_val = vbrp_pos.get("fkimg", 0.0)
                vrkme_val = ((r.get("ABSMG_ME") or "").strip()
                             or (r.get("VRKME") or "").strip()
                             or vbrp_pos.get("vrkme", ""))
                # VBRP-Fallback 2: VBRK-Datum-Join (KUNNR+MATNR+Monat)
                if (netwr_val == 0.0 or not vrkme_val) and vbrp_copa_idx:
                    month_2d = str(int(perde_raw or 0)).zfill(2) if perde_raw else "00"
                    fb = (vbrp_copa_idx.get((kndnr_k, artnr_k, month_2d))
                          or vbrp_copa_idx.get((kndnr_k.lstrip("0") or "0", artnr_k, month_2d)))
                    if fb:
                        if netwr_val == 0.0:
                            netwr_val = fb["netwr"]
                        if fkimg_val == 0.0:
                            fkimg_val = fb["fkimg"]
                        if not vrkme_val:
                            vrkme_val = fb["vrkme"]
                # Kostenfelder aus CE11000 extrahieren (Kostenschichtung)
                cost_detail = {}
                for _cf in cost_vv:
                    _cv = _safe_float(r.get(_cf, ""))
                    if _cv != 0.0:
                        cost_detail[_cf] = _cv
                # Diagnose: erste Zeile mit Kosten loggen
                if len(rows) == 0:
                    log.info("COPA row[0] Kosten-RAW: WEINS=%r VVK05=%r VVK10=%r VVK15=%r cost_vv=%s",
                             r.get("WEINS","?"), r.get("VVK05","?"),
                             r.get("VVK10","?"), r.get("VVK15","?"), cost_vv[:8])
                rows.append({
                    "bukrs":       (r.get("BUKRS") or "").strip(),
                    "vkorg":       (r.get("VKORG") or "").strip(),   # Verkaufsorg. (SOrg)
                    "kunnr":       kndnr_k,
                    "matnr":       artnr_k,
                    "vbeln":       vbeln_k,                           # Fakturabeleg
                    "fkart":       (r.get("FKART") or "").strip(),   # Faktura-Art (BllT)
                    "aubel":       (r.get("AUBEL") or "").strip(),   # Kundenauftrag
                    "budat":       budat_disp,
                    "gjahr":       gjahr_raw,
                    "perde":       perde_raw,
                    "netwr":       netwr_val,
                    "waers":       (r.get("WAERS") or "EUR").strip(),
                    "fkimg":       fkimg_val,
                    "vrkme":       vrkme_val,
                    "kname":       copa_kna1.get(kndnr_k, ""),
                    "mtext":       mtext_val,
                    # Kostenfelder (Kostenschichtung KE24)
                    "weins":       _safe_float(r.get("WEINS", "")),   # Wareneinsatz gesamt
                    "vvk05":       _safe_float(r.get("VVK05", "")),   # Rohstoff
                    "vvk10":       _safe_float(r.get("VVK10", "")),   # Kaufteile Fremd
                    "vvk15":       _safe_float(r.get("VVK15", "")),   # Verpackung
                    "cost_detail": cost_detail,                        # alle VVK*-Werte ≠ 0
                    "source":      "copa",
                    "_dbg":        {k: str(v) for k, v in r.items()},  # Diagnose
                })

        else:
            # SD-Faktura VBRK + VBRP
            # RFC_COFACE hat keine S_TABU_DIS für VBRK → User-Connection erforderlich.
            # (Identisches Problem wie beim COPA-VBRK-Fallback, s. Kommentar oben.)
            # SAIS blockt IN-Operator in RFC_READ_TABLE → OR-Bedingungen verwenden.
            _vbrk_conn_owned = False
            conn_v = conn  # Fallback: Service-Account
            try:
                conn_v = _rfc_connection_with_auth(sap_auth)
                _vbrk_conn_owned = True
                log.info("VBRK: User-Connection geöffnet (S_TABU_DIS für VBRK/VBRP).")
            except Exception as _ev:
                _evs = str(_ev)
                if "RFC_NO_AUTHORITY" in _evs and "RFCPING" in _evs:
                    log.warning("VBRK: Kein S_RFC für RFCPING → Fallback Service-Account.")
                else:
                    raise

            def _or_conds(field: str, vals: list, prefix: str = "") -> list:
                """OR-Bedingungen für RFC_READ_TABLE (SAIS blockt IN-Operator)."""
                opts = []
                for i, v in enumerate(vals):
                    pfx_inner = "" if i == 0 else " OR "
                    opts.append({"TEXT": pfx_inner + field + " = '" + v + "'"})
                if prefix and opts:
                    # Erste Zeile mit AND/OR-Prefix + öffnende Klammer, letzte schließen
                    opts[0]["TEXT"]  = prefix + " ( " + opts[0]["TEXT"]
                    opts[-1]["TEXT"] = opts[-1]["TEXT"] + " )"
                return opts

            try:
                # RFC_READ_TABLE auf diesem SAP-System verarbeitet mehrzeilige OPTIONS
                # nicht korrekt → TABLE_WITHOUT_DATA obwohl Daten vorhanden.
                # Lösung: NUR EINE einzige OPTIONS-Zeile (<72 Zeichen) verwenden.
                # BUKRS/KUNAG/mehrere Codes → client-seitig filtern nach dem Laden.
                codes_4d = list({c.zfill(4) for c in comp_codes}) if comp_codes else []

                # SAP-WHERE Strategie (SAIS/SEP):
                # Dieses System verarbeitet MEHRZEILIGE OPTIONS nicht korrekt → TABLE_WITHOUT_DATA.
                # Daher NUR EINE einzige OPTIONS-Zeile (≤72 Zeichen).
                #
                # Optimierung für 0439 (VKORG C042 = Indien) und 0440 (VKORG C051 =
                # Catensys US, siehe gui_sd_ext_invoice_create_multi):
                # VKORG = 'C0xx' AND FKDAT >= 'date' passt in EINE Zeile (<72 Zeichen).
                # → Nur die VKORG-eigenen Belege werden gelesen → kein Buchungskreis-Mischproblem.
                # → Alle Rechnungen dieses BKR sind im Ergebnis, egal wie viele andere BKR-Belege
                #   es insgesamt gibt (ohne diese Optimierung kappt maxrows=5000 die GLOBALE,
                #   ungefilterte FKDAT-Query evtl. schon vor den neueren Belegen dieses BKR - G-195).
                #
                # Für andere Buchungskreise (ohne VKORG-Mapping): Fallback auf reinen
                # FKDAT-Filter (bisheriges Verhalten, anfällig für das o.g. Problem).
                # BUKRS/KUNAG/FKDAT-Obergrenzen weiterhin client-seitig filtern.
                _VKORG_MAP = {"0439": "C042", "0440": "C051"}   # BKR → Verkaufsorg für VBRK-WHERE-Optimierung (G-195)
                vbrk_opt = []
                if codes_4d and len(codes_4d) == 1 and codes_4d[0] in _VKORG_MAP and date_from_sap:
                    vkorg = _VKORG_MAP[codes_4d[0]]
                    where_str = f"VKORG = '{vkorg}' AND FKDAT >= '{date_from_sap}'"
                    if len(where_str) <= 72:
                        vbrk_opt = [{"TEXT": where_str}]
                        log.info("VBRK: VKORG-optimierter WHERE für BKR %s (VKORG=%s): %s",
                                 codes_4d[0], vkorg, where_str)
                if not vbrk_opt and date_from_sap:
                    vbrk_opt = [{"TEXT": "FKDAT >= '" + date_from_sap + "'"}]
                # kein date_from -> kein WHERE -> maxrows schuetzt vor Ueberflut

                log.info("VBRK: WHERE=%s  client-BUKRS-Filter=%s  client-KUNAG-Filter=%s",
                         [o["TEXT"] for o in vbrk_opt], codes_4d or "—", customer_filter or "—")
                vbrk_fields = ["VBELN", "BUKRS", "KUNAG", "FKDAT", "NETWR", "WAERK", "FKART", "XBLNR"]
                try:
                    # G-195 (Nutzerwunsch): ROWCOUNT fuer VBRK leer lassen (=0 -> laut
                    # RFC_READ_TABLE unlimitiert), damit groessere Ergebnismengen (z.B.
                    # BuKr 0440: >5000 Fakturen seit 2022) nicht an der ersten Seite
                    # stillschweigend abgeschnitten werden. NUR wenn ein WHERE (vbrk_opt)
                    # gesetzt ist - ohne WHERE bleibt maxrows als Schutz vor Ueberflutung
                    # aktiv (siehe Kommentar oben: "kein date_from -> kein WHERE -> maxrows
                    # schuetzt vor Ueberflut").
                    vbrk_maxrows = 0 if vbrk_opt else maxrows
                    vbrk_rows = _rfc_read(conn_v, "VBRK", vbrk_fields, vbrk_opt, maxrows=vbrk_maxrows)
                except Exception as _e:
                    _es = str(_e)
                    if "TABLE_WITHOUT_DATA" in _es or ("718" in _es and "AD" in _es):
                        log.warning("VBRK: TABLE_WITHOUT_DATA — Zeitraum/Buchungskreis prüfen. WHERE=%s",
                                    [o["TEXT"] for o in vbrk_opt])
                        # Diagnose: Binäre Jahressuche — welches ist das neueste Jahr mit VBRK-Daten?
                        # maxrows=1 ohne WHERE gibt den ÄLTESTEN Beleg (kleinste VBELN).
                        # Deshalb: rückwärts durch die Jahre suchen bis Daten gefunden.
                        _diag_msg = ""
                        _latest_year_found = None
                        _latest_fkdat_found = ""
                        try:
                            import datetime as _dt_mod
                            _cur_year = _dt_mod.date.today().year
                            for _yr in range(_cur_year, _cur_year - 8, -1):   # bis 8 Jahre zurück
                                try:
                                    _yr_rows = _rfc_read(
                                        conn_v, "VBRK", ["VBELN", "FKDAT"],
                                        [{"TEXT": f"FKDAT >= '{_yr}0101'"}], maxrows=1)
                                    if _yr_rows:
                                        _latest_year_found = _yr
                                        _latest_fkdat_found = (_yr_rows[0].get("FKDAT") or "").strip()
                                        break
                                except Exception:
                                    pass   # Jahr nicht verfügbar → weiter zurück
                            if _latest_year_found:
                                log.info("VBRK Diagnose: Neuestes Jahr mit Daten = %d (FKDAT-Beispiel %s). "
                                         "Angefragter Zeitraum %s–%s liegt jenseits der verfügbaren Daten.",
                                         _latest_year_found, _latest_fkdat_found, date_from_sap, date_to_sap)
                                _diag_msg = (
                                    f"VBRK: Neueste verfügbare Faktura-Daten in SEP sind aus {_latest_year_found} "
                                    f"(FKDAT-Beispiel: {_latest_fkdat_found}). "
                                    f"Für den gewählten Zeitraum ({(date_from_sap or '')[:4]}–{(date_to_sap or '')[:4]}) gibt es keine Belege. "
                                    f"Bitte Datum von/bis auf {_latest_year_found} setzen."
                                )
                            else:
                                log.warning("VBRK Diagnose: Keine Daten in den letzten 8 Jahren gefunden "
                                            "— Tabelle möglicherweise leer oder keine Berechtigung.")
                                _diag_msg = (
                                    "VBRK: Keine Faktura-Belege in den letzten 8 Jahren gefunden. "
                                    "Möglicherweise fehlt RFC_COFACE die S_TABU_DIS-Berechtigung für VBRK, "
                                    "oder die Tabelle ist im verbundenen Mandanten leer."
                                )
                        except Exception as _de:
                            _des = str(_de)
                            log.warning("VBRK Diagnose: Fehler: %s", _des[:120])
                            _diag_msg = f"VBRK-Lesefehler: {_des[:200]}"
                        return {
                            "rows":    [],
                            "status":  "ok",
                            "warning": _diag_msg or "Keine VBRK-Belege für den gewählten Zeitraum/Buchungskreis.",
                            "meta":    {"count": 0, "comp_codes": comp_codes, "source": "vbrk",
                                        "where": [o["TEXT"] for o in vbrk_opt]},
                        }
                    raise

                if not vbrk_rows:
                    return {
                        "rows":   [],
                        "meta":   {"count": 0, "comp_codes": comp_codes, "source": "vbrk"},
                        "status": "ok",
                    }
                log.info("VBRK: %d Belege SAP-seitig geladen.", len(vbrk_rows))

                # G-195-Diagnose (temporaer): Debug-Trace in Datei, da Bridge-Konsole
                # fuer Claude nicht einsehbar ist. Schreibt pro Lauf eine Zeile mit
                # WHERE-Klausel, Roh-Zeilenzahl, BUKRS-Verteilung und Connection-Quelle.
                try:
                    import json as _json_dbg
                    from collections import Counter as _Counter_dbg
                    _bukrs_dist = dict(_Counter_dbg(r.get("BUKRS", "").strip() for r in vbrk_rows))
                    _fkdats_dbg = sorted(r.get("FKDAT", "").strip() for r in vbrk_rows if r.get("FKDAT"))
                    _vbelns_dbg = sorted(r.get("VBELN", "").strip() for r in vbrk_rows)
                    _dbg_entry = {
                        "ts":              datetime.now().isoformat(),
                        "codes_4d":        codes_4d,
                        "where":           [o["TEXT"] for o in vbrk_opt],
                        "maxrows":         maxrows,
                        "raw_row_count":   len(vbrk_rows),
                        "bukrs_dist":      _bukrs_dist,
                        "fkdat_min":       _fkdats_dbg[0] if _fkdats_dbg else None,
                        "fkdat_max":       _fkdats_dbg[-1] if _fkdats_dbg else None,
                        "vbeln_min":       _vbelns_dbg[0] if _vbelns_dbg else None,
                        "vbeln_max":       _vbelns_dbg[-1] if _vbelns_dbg else None,
                        "vbrk_conn_owned": _vbrk_conn_owned,
                    }
                    with open(r"C:\WF\sap-robots\worker\_vbrk_debug.log", "a", encoding="utf-8") as _dbgf:
                        _dbgf.write(_json_dbg.dumps(_dbg_entry, ensure_ascii=False) + "\n")
                except Exception as _dbg_exc:
                    log.warning("G-195-Diagnose: Debug-Trace fehlgeschlagen: %s", _dbg_exc)

                # Client-seitiger BUKRS-Filter (wenn nicht im WHERE, z.B. mehrere Buchungskreise)
                if codes_4d:
                    norm_codes = set()
                    for _c in codes_4d:
                        norm_codes.add(_c)
                        norm_codes.add(_c.lstrip("0") or "0")
                    before_bk = len(vbrk_rows)
                    vbrk_rows = [r for r in vbrk_rows if r.get("BUKRS", "").strip() in norm_codes]
                    log.info("VBRK: BUKRS client-Filter %s: %d → %d Belege.", codes_4d, before_bk, len(vbrk_rows))

                # Client-seitiger FKDAT-Filter (obere Grenze -- SAP-seitig nicht moeglich)
                if date_to_sap:
                    before_dt = len(vbrk_rows)
                    vbrk_rows = [r for r in vbrk_rows if r.get("FKDAT", "").strip() <= date_to_sap]
                    log.info("VBRK: FKDAT client-Filter <= '%s': %d -> %d Belege.",
                             date_to_sap, before_dt, len(vbrk_rows))

                # Client-seitiger KUNAG-Filter (Prefix-Suche)
                if customer_filter:
                    before_kn = len(vbrk_rows)
                    vbrk_rows = [r for r in vbrk_rows
                                 if r.get("KUNAG", "").strip() >= customer_filter]
                    log.info("VBRK: KUNAG client-Filter >= '%s': %d → %d Belege.",
                             customer_filter, before_kn, len(vbrk_rows))

                if not vbrk_rows:
                    return {
                        "rows":   [],
                        "meta":   {"count": 0, "comp_codes": comp_codes, "source": "vbrk"},
                        "status": "ok",
                        "warning": "Keine VBRK-Belege nach BUKRS/KUNAG-Filter. Buchungskreis oder Kundenfilter prüfen.",
                    }

                vbrk_idx   = {r["VBELN"].strip(): r for r in vbrk_rows}
                vbeln_list = list(vbrk_idx.keys())

                # VBRP: OR-Bedingungen statt IN (SAIS blockt IN-Operator)
                vbrp_rows = []
                vbrp_f    = ["VBELN", "POSNR", "MATNR", "NETWR", "MWSBP", "FKIMG", "VRKME", "VGBEL"]
                for i in range(0, len(vbeln_list), 50):   # 50er-Chunks (OR-Liste ≤~1200 Bytes)
                    chunk    = vbeln_list[i:i + 50]
                    vbrp_opt = _or_conds("VBELN", chunk)
                    if material_filter:
                        vbrp_opt.append({"TEXT": "AND MATNR >= '" + material_filter + "'"})
                    try:
                        part = _rfc_read(conn_v, "VBRP", vbrp_f, vbrp_opt, maxrows=maxrows)
                        vbrp_rows.extend(part)
                    except Exception as _ep:
                        log.warning("VBRK: VBRP-Chunk fehlgeschlagen: %s", str(_ep)[:120])
                log.info("VBRK: %d VBRP-Positionen geladen.", len(vbrp_rows))

                # KNA1: Kundenstamm (Name, Land, Ort) — OR-Bedingungen
                kunnr_set = {r["KUNAG"].strip() for r in vbrk_rows if r.get("KUNAG")}
                kna1_idx  = {}   # kunnr → {name1, land1, ort01}
                for i in range(0, len(list(kunnr_set)), 80):
                    chunk = list(kunnr_set)[i:i + 80]
                    try:
                        kna1_r = _rfc_read(conn_v, "KNA1", ["KUNNR", "NAME1", "LAND1", "ORT01"],
                                           _or_conds("KUNNR", chunk), maxrows=5000)
                        for k in kna1_r:
                            kna1_idx[k["KUNNR"].strip()] = {
                                "name1": k.get("NAME1", "").strip(),
                                "land1": k.get("LAND1", "").strip(),
                                "ort01": k.get("ORT01", "").strip(),
                            }
                    except Exception as _ek:
                        log.warning("VBRK: KNA1-Lookup fehlgeschlagen: %s", str(_ek)[:120])

                # MAKT: Materialtexte — OR-Bedingungen + SPRAS-Filter Python-seitig
                matnr_set = {r["MATNR"].strip() for r in vbrp_rows if r.get("MATNR")}
                makt_idx  = {}
                for i in range(0, len(list(matnr_set)), 80):
                    chunk = list(matnr_set)[i:i + 80]
                    try:
                        makt_r = _rfc_read(conn_v, "MAKT", ["MATNR", "SPRAS", "MAKTX"],
                                           _or_conds("MATNR", chunk), maxrows=5000)
                        for m in makt_r:
                            if (m.get("SPRAS") or "").strip() != "D":
                                continue
                            makt_idx[m["MATNR"].strip()] = m.get("MAKTX", "").strip()
                    except Exception as _em:
                        log.warning("VBRK: MAKT-Lookup fehlgeschlagen: %s", str(_em)[:120])

            finally:
                if _vbrk_conn_owned:
                    try:
                        conn_v.close()
                    except Exception:
                        pass

            for pos in vbrp_rows:
                vbeln  = pos["VBELN"].strip()
                hdr    = vbrk_idx.get(vbeln, {})
                kunnr  = hdr.get("KUNAG", "").strip()
                matnr  = pos.get("MATNR", "").strip()
                rows.append({
                    "vbeln":  vbeln,
                    "posnr":  pos.get("POSNR", "").strip(),
                    "bukrs":  hdr.get("BUKRS", "").strip(),
                    "kunnr":  kunnr,
                    "kname":  (kna1_idx.get(kunnr) or {}).get("name1", ""),
                    "land1":  (kna1_idx.get(kunnr) or {}).get("land1", ""),
                    "ort01":  (kna1_idx.get(kunnr) or {}).get("ort01", ""),
                    "matnr":  matnr,
                    "mtext":  makt_idx.get(matnr, ""),
                    "budat":  hdr.get("FKDAT", "").strip(),
                    "netwr":  _safe_float(pos.get("NETWR", "")),
                    "waers":  hdr.get("WAERK", "EUR").strip(),
                    "fkart":  hdr.get("FKART", "").strip(),
                    "fkimg":  _safe_float(pos.get("FKIMG", "")),   # Abrechnungsmenge
                    "vrkme":  str(pos.get("VRKME") or "").strip(),                   # Mengeneinheit
                    "vgbel":  str(pos.get("VGBEL") or "").strip().lstrip("0"),    # Vorbeleg (Lieferschein) aus VBRP
                    "xblnr":  str(hdr.get("XBLNR") or "").strip().lstrip("0"),    # Referenzbeleg aus VBRK-Header
                    "source": "vbrk",
                })

        meta = {
            "count":      len(rows),
            "comp_codes": comp_codes,
            "date_from":  date_from_sap,
            "date_to":    date_to_sap,
            "source":     source,
            "maxrows":    maxrows,
        }
        if source == "copa":
            _lv = locals()
            meta["copa_table"]    = _lv.get("table", "")
            meta["amount_fields"]  = _lv.get("amount_vv", [])
            meta["revenue_fields"] = _lv.get("rev_vv", [])
            meta["qty_fields"]     = _lv.get("qty_vv", [])
            meta["used_vfields"]   = _lv.get("used_vfields", [])
        return {"rows": rows, "meta": meta, "status": "ok"}

    except Exception as e:
        log.exception("copa_sales_report: Unerwarteter Fehler")
        return {"status": "error", "message": str(e)}
    finally:
        try:
            conn.close()
        except Exception:
            pass


def _safe_float(val) -> float:
    """SAP-Betragstring (z.B. '1.234,56-') in float umwandeln."""
    if val is None:
        return 0.0
    s = str(val).strip()
    if not s:
        return 0.0
    neg = s.endswith("-")
    s   = s.replace("-", "").replace(",", ".").replace(" ", "")
    if s.count(".") > 1:
        parts = s.split(".")
        s = "".join(parts[:-1]) + "." + parts[-1]
    try:
        result = float(s)
        return -result if neg else result
    except ValueError:
        return 0.0


# ---------------------------------------------------------------------------
# PURCHASING – MM-Eingangsrechnungen (RBKP/RSEG) - G-86 (2026-10-27, Nutzer-Wunsch)
# ---------------------------------------------------------------------------
def mm_invoice_report(task: dict, payload: dict) -> dict:
    """
    Eingangsrechnungen von Lieferanten (MM-Rechnungspruefung) per RFC_READ_TABLE.

    Direktes Gegenstueck zu copa_sales_report(source="vbrk") - dort VBRK/VBRP
    (Rechnungen AN Kunden), hier RBKP/RSEG (Rechnungen VON Lieferanten).
    Uebernimmt dieselbe, empirisch ermittelte SAIS/SEP-WHERE-Strategie (siehe
    Kommentare in copa_sales_report): nur EINE einzige OPTIONS-Zeile fuer die
    Haupt-Tabellenabfrage (RBKP), OR-Bedingungen statt IN-Operator fuer die
    Positions-/Stammdaten-Lookups (RSEG/LFA1/MAKT).

    Besonderheit ggue. VBRK/VBRP: RBKP/RSEG-Belegnummern (BELNR) sind NICHT
    jahresuebergreifend eindeutig (Nummernkreis wird jaehrlich neu vergeben) -
    die RSEG-Abfrage muss deshalb zusaetzlich nach GJAHR gruppiert werden
    (siehe _or_conds()-Aufruf mit prefix="GJAHR EQ '<jahr>' AND").

    Payload-Felder:
        comp_codes      str | list  Buchungskreise, kommagetrennt (leer = alle)
        date_from       str         Rechnungsdatum (BUDAT) von (YYYYMMDD oder DD.MM.YYYY)
        date_to         str         Rechnungsdatum (BUDAT) bis
        vendor_filter   str         Lieferantennummer oder Prefix (optional)
        material_filter str         Materialnummer oder Prefix (optional)
        maxrows         int         max. Datensaetze (default 5000)

    Returns:
        {"rows": [...], "meta": {...}, "status": "ok"}
    """
    sap_auth = payload.get("_sap_auth")
    maxrows  = int(payload.get("maxrows", 5000))

    raw_codes = payload.get("comp_codes", "") or payload.get("comp_code", "")
    if isinstance(raw_codes, list):
        comp_codes = [c.strip() for c in raw_codes if c.strip()]
    else:
        comp_codes = [c.strip() for c in str(raw_codes).split(",") if c.strip()]

    date_from_raw = payload.get("date_from", "")
    date_to_raw   = payload.get("date_to", "")
    try:
        dt_from = parse_date(date_from_raw, default_today=False) if date_from_raw else None
        dt_to   = parse_date(date_to_raw,   default_today=True)  if date_to_raw   else None
    except ValueError as e:
        return {"status": "error", "message": str(e)}

    date_from_sap = dt_from.strftime("%Y%m%d") if dt_from else ""
    date_to_sap   = dt_to.strftime("%Y%m%d")   if dt_to   else ""

    vendor_filter   = (payload.get("vendor_filter") or "").strip()
    material_filter = (payload.get("material_filter") or "").strip()

    conn = _rfc_connection_service_account(sap_auth)

    def _or_conds(field: str, vals: list, prefix: str = "") -> list:
        """OR-Bedingungen fuer RFC_READ_TABLE (SAIS blockt IN-Operator) -
        lokale Kopie der gleichnamigen Helper-Funktion in copa_sales_report()."""
        opts = []
        for i, v in enumerate(vals):
            pfx_inner = "" if i == 0 else " OR "
            opts.append({"TEXT": pfx_inner + field + " = '" + v + "'"})
        if prefix and opts:
            opts[0]["TEXT"]  = prefix + " ( " + opts[0]["TEXT"]
            opts[-1]["TEXT"] = opts[-1]["TEXT"] + " )"
        return opts

    try:
        rows = []

        # RBKP-Haupttabelle: User-Connection (S_TABU_DIS), Fallback Service-Account.
        _rbkp_conn_owned = False
        conn_v = conn
        try:
            conn_v = _rfc_connection_with_auth(sap_auth)
            _rbkp_conn_owned = True
            log.info("RBKP: User-Connection geoeffnet (S_TABU_DIS fuer RBKP/RSEG).")
        except Exception as _ev:
            _evs = str(_ev)
            if "RFC_NO_AUTHORITY" in _evs and "RFCPING" in _evs:
                log.warning("RBKP: Kein S_RFC fuer RFCPING -> Fallback Service-Account.")
            else:
                raise

        try:
            codes_4d = list({c.zfill(4) for c in comp_codes}) if comp_codes else []

            rbkp_opt = []
            if date_from_sap:
                rbkp_opt = [{"TEXT": "BUDAT >= '" + date_from_sap + "'"}]
            # kein date_from -> kein WHERE -> maxrows schuetzt vor Ueberflut

            log.info("RBKP: WHERE=%s  client-BUKRS-Filter=%s  client-LIFNR-Filter=%s",
                     [o["TEXT"] for o in rbkp_opt], codes_4d or "—", vendor_filter or "—")
            rbkp_fields = ["BELNR", "GJAHR", "BUKRS", "LIFNR", "BUDAT", "WAERS", "RMWWR", "XBLNR"]
            try:
                rbkp_rows = _rfc_read(conn_v, "RBKP", rbkp_fields, rbkp_opt, maxrows=maxrows)
            except Exception as _e:
                _es = str(_e)
                if "TABLE_WITHOUT_DATA" in _es or ("718" in _es and "AD" in _es):
                    log.warning("RBKP: TABLE_WITHOUT_DATA - Zeitraum/Buchungskreis pruefen. WHERE=%s",
                                [o["TEXT"] for o in rbkp_opt])
                    return {
                        "rows":    [],
                        "status":  "ok",
                        "warning": "Keine RBKP-Belege fuer den gewaehlten Zeitraum/Buchungskreis.",
                        "meta":    {"count": 0, "comp_codes": comp_codes, "source": "rbkp",
                                    "where": [o["TEXT"] for o in rbkp_opt]},
                    }
                raise

            if not rbkp_rows:
                return {
                    "rows":   [],
                    "meta":   {"count": 0, "comp_codes": comp_codes, "source": "rbkp"},
                    "status": "ok",
                }
            log.info("RBKP: %d Belege SAP-seitig geladen.", len(rbkp_rows))

            if codes_4d:
                norm_codes = set()
                for _c in codes_4d:
                    norm_codes.add(_c)
                    norm_codes.add(_c.lstrip("0") or "0")
                before_bk = len(rbkp_rows)
                rbkp_rows = [r for r in rbkp_rows if r.get("BUKRS", "").strip() in norm_codes]
                log.info("RBKP: BUKRS client-Filter %s: %d -> %d Belege.", codes_4d, before_bk, len(rbkp_rows))

            if date_to_sap:
                before_dt = len(rbkp_rows)
                rbkp_rows = [r for r in rbkp_rows if r.get("BUDAT", "").strip() <= date_to_sap]
                log.info("RBKP: BUDAT client-Filter <= '%s': %d -> %d Belege.",
                         date_to_sap, before_dt, len(rbkp_rows))

            if vendor_filter:
                before_lf = len(rbkp_rows)
                rbkp_rows = [r for r in rbkp_rows if r.get("LIFNR", "").strip() >= vendor_filter]
                log.info("RBKP: LIFNR client-Filter >= '%s': %d -> %d Belege.",
                         vendor_filter, before_lf, len(rbkp_rows))

            if not rbkp_rows:
                return {
                    "rows":   [],
                    "meta":   {"count": 0, "comp_codes": comp_codes, "source": "rbkp"},
                    "status": "ok",
                    "warning": "Keine RBKP-Belege nach BUKRS/LIFNR-Filter. Buchungskreis oder Lieferantenfilter pruefen.",
                }

            # BELNR allein ist NICHT jahresuebergreifend eindeutig -> Index auf (BELNR,GJAHR).
            rbkp_idx = {(r["BELNR"].strip(), r["GJAHR"].strip()): r for r in rbkp_rows}
            by_year: dict[str, list[str]] = {}
            for belnr, gjahr in rbkp_idx.keys():
                by_year.setdefault(gjahr, []).append(belnr)

            # RSEG: pro Geschaeftsjahr gruppiert (siehe Docstring), OR-Bedingungen in 50er-Chunks.
            rseg_rows = []
            rseg_f    = ["BELNR", "GJAHR", "BUZEI", "EBELN", "EBELP", "MATNR", "MENGE", "MEINS", "WRBTR"]
            for gjahr, belnr_list in by_year.items():
                for i in range(0, len(belnr_list), 50):
                    chunk    = belnr_list[i:i + 50]
                    rseg_opt = _or_conds("BELNR", chunk, prefix=f"GJAHR EQ '{gjahr}' AND")
                    if material_filter:
                        rseg_opt.append({"TEXT": "AND MATNR >= '" + material_filter + "'"})
                    try:
                        part = _rfc_read(conn_v, "RSEG", rseg_f, rseg_opt, maxrows=maxrows)
                        rseg_rows.extend(part)
                    except Exception as _ep:
                        log.warning("RBKP: RSEG-Chunk (GJAHR %s) fehlgeschlagen: %s", gjahr, str(_ep)[:120])
            log.info("RBKP: %d RSEG-Positionen geladen.", len(rseg_rows))

            # LFA1: Lieferantenstamm (Name, Land, Ort) - OR-Bedingungen.
            lifnr_set = {r["LIFNR"].strip() for r in rbkp_rows if r.get("LIFNR")}
            lfa1_idx  = {}
            for i in range(0, len(list(lifnr_set)), 80):
                chunk = list(lifnr_set)[i:i + 80]
                try:
                    lfa1_r = _rfc_read(conn_v, "LFA1", ["LIFNR", "NAME1", "LAND1", "ORT01"],
                                       _or_conds("LIFNR", chunk), maxrows=5000)
                    for l in lfa1_r:
                        lfa1_idx[l["LIFNR"].strip()] = {
                            "name1": l.get("NAME1", "").strip(),
                            "land1": l.get("LAND1", "").strip(),
                            "ort01": l.get("ORT01", "").strip(),
                        }
                except Exception as _el:
                    log.warning("RBKP: LFA1-Lookup fehlgeschlagen: %s", str(_el)[:120])

            # MAKT: Materialtexte - OR-Bedingungen + SPRAS-Filter Python-seitig.
            matnr_set = {r["MATNR"].strip() for r in rseg_rows if r.get("MATNR")}
            makt_idx  = {}
            for i in range(0, len(list(matnr_set)), 80):
                chunk = list(matnr_set)[i:i + 80]
                try:
                    makt_r = _rfc_read(conn_v, "MAKT", ["MATNR", "SPRAS", "MAKTX"],
                                       _or_conds("MATNR", chunk), maxrows=5000)
                    for m in makt_r:
                        if (m.get("SPRAS") or "").strip() != "D":
                            continue
                        makt_idx[m["MATNR"].strip()] = m.get("MAKTX", "").strip()
                except Exception as _em:
                    log.warning("RBKP: MAKT-Lookup fehlgeschlagen: %s", str(_em)[:120])

        finally:
            if _rbkp_conn_owned:
                try:
                    conn_v.close()
                except Exception:
                    pass

        for pos in rseg_rows:
            belnr = pos.get("BELNR", "").strip()
            gjahr = pos.get("GJAHR", "").strip()
            hdr   = rbkp_idx.get((belnr, gjahr), {})
            lifnr = hdr.get("LIFNR", "").strip()
            matnr = pos.get("MATNR", "").strip()
            rows.append({
                "belnr":  belnr,
                "gjahr":  gjahr,
                "buzei":  pos.get("BUZEI", "").strip(),
                "bukrs":  hdr.get("BUKRS", "").strip(),
                "lifnr":  lifnr,
                "lname":  (lfa1_idx.get(lifnr) or {}).get("name1", ""),
                "land1":  (lfa1_idx.get(lifnr) or {}).get("land1", ""),
                "ort01":  (lfa1_idx.get(lifnr) or {}).get("ort01", ""),
                "matnr":  matnr,
                "mtext":  makt_idx.get(matnr, ""),
                "budat":  hdr.get("BUDAT", "").strip(),
                "wrbtr":  _safe_float(pos.get("WRBTR", "")),
                "waers":  hdr.get("WAERS", "EUR").strip(),
                "ebeln":  str(pos.get("EBELN") or "").strip().lstrip("0"),
                "ebelp":  str(pos.get("EBELP") or "").strip(),
                "menge":  _safe_float(pos.get("MENGE", "")),
                "meins":  str(pos.get("MEINS") or "").strip(),
                "xblnr":  str(hdr.get("XBLNR") or "").strip(),
                "source": "rbkp",
            })

        meta = {
            "count":      len(rows),
            "comp_codes": comp_codes,
            "date_from":  date_from_sap,
            "date_to":    date_to_sap,
            "source":     "rbkp",
            "maxrows":    maxrows,
        }
        return {"rows": rows, "meta": meta, "status": "ok"}

    except Exception as e:
        log.exception("mm_invoice_report: Unerwarteter Fehler")
        return {"status": "error", "message": str(e)}
    finally:
        try:
            conn.close()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# BAPI_INCOMINGINVOICE_CREATE  (MIRO-Buchung via RFC)
# ---------------------------------------------------------------------------
def bapi_incominginvoice_create(task: dict, payload: dict) -> str:
    """
    Bucht eine Eingangsrechnung mit Bestellbezug via BAPI_INCOMINGINVOICE_CREATE.

    Payload-Felder (aus mgmt-invoice.html):
        _sap_auth      – SAP-Credentials (user, passwd, sap_system, ashost, …)
        HEADERDATA     – dict: INVOICE_IND, COMP_CODE, DOC_DATE, PSTNG_DATE,
                                GROSS_AMOUNT, CURRENCY, CALC_TAX_IND, HEADERTEXT, REF_DOC_NO
        ITEMDATA       – list of: INVOICE_DOC_ITEM, PO_NUMBER, PO_ITEM,
                                   QUANTITY, PO_UNIT, ITEM_AMOUNT, TAX_CODE
    """
    sap_auth = payload.get("_sap_auth") or payload.get("_sap_conn")

    try:
        conn = _rfc_connection_with_auth(sap_auth)
    except Exception as _conn_exc:
        _exc_str = str(_conn_exc)
        if "RFC_NO_AUTHORITY" in _exc_str and "RFCPING" in _exc_str:
            sys_id    = (sap_auth or {}).get("sap_system", "").upper() or "SAP"
            user_disp = (sap_auth or {}).get("user") or (sap_auth or {}).get("sap_username", "?")
            log.warning(
                "MIRO: %s hat keine S_RFC für RFCPING auf %s → Fallback Service-Account.",
                user_disp, sys_id,
            )
            conn = _rfc_connection_service_account(sap_auth)
        else:
            raise

    hdr_raw = payload.get("HEADERDATA") or {}
    items_raw = payload.get("ITEMDATA") or []

    # HEADERDATA normalisieren
    # Hinweis: BAPI_INCOMINGINVOICE_CREATE hat KEIN USERNAME-Feld in HEADERDATA →
    # Dieses Feld darf NICHT übergeben werden (RFC_INVALID_PARAMETER).
    header = {
        "INVOICE_IND":  str(hdr_raw.get("INVOICE_IND", "X")),
        "COMP_CODE":    str(hdr_raw.get("COMP_CODE", "")),
        "DOC_DATE":     parse_date(hdr_raw.get("DOC_DATE", "")),
        "PSTNG_DATE":   parse_date(hdr_raw.get("PSTNG_DATE", "")),
        "BLINE_DATE":   parse_date(hdr_raw.get("BLINE_DATE") or hdr_raw.get("DOC_DATE", "")),
        "GROSS_AMOUNT": float(hdr_raw.get("GROSS_AMOUNT", 0.0)),
        "CURRENCY":     str(hdr_raw.get("CURRENCY", "EUR")),
        "CALC_TAX_IND": str(hdr_raw.get("CALC_TAX_IND", "X")),
        "HEADER_TXT":   str(hdr_raw.get("HEADER_TXT") or hdr_raw.get("HEADERTEXT") or ""),
        "REF_DOC_NO":   str(hdr_raw.get("REF_DOC_NO", "")),
    }

    if not header["COMP_CODE"]:
        raise ValueError("HEADERDATA.COMP_CODE fehlt.")

    # ITEMDATA normalisieren
    items = []
    for it in items_raw:
        item = {
            "INVOICE_DOC_ITEM": str(it.get("INVOICE_DOC_ITEM", "")),
            "PO_NUMBER":        str(it.get("PO_NUMBER", "")),
            "PO_ITEM":          str(it.get("PO_ITEM", "")),
            "ITEM_AMOUNT":      float(it.get("ITEM_AMOUNT", 0.0)),
            "TAX_CODE":         str(it.get("TAX_CODE", "")),
        }
        # QUANTITY/PO_UNIT nur wenn explizit übergeben (Dienstleistungs-POs: nicht erlaubt)
        if "QUANTITY" in it and it["QUANTITY"] not in (None, "", 0):
            item["QUANTITY"] = float(it["QUANTITY"])
            item["PO_UNIT"]  = str(it.get("PO_UNIT", "ST"))
        items.append(item)

    log.info(
        "BAPI_INCOMINGINVOICE_CREATE: BUKRS=%s DOC_DATE=%s GROSS=%s PO=%s Positionen=%d",
        header["COMP_CODE"], header["DOC_DATE"], header["GROSS_AMOUNT"],
        items[0]["PO_NUMBER"] if items else "–", len(items),
    )

    result = conn.call(
        "BAPI_INCOMINGINVOICE_CREATE",
        HEADERDATA=header,
        ITEMDATA=items,
    )

    # RETURN auswerten
    ret_msgs = result.get("RETURN") or []
    errors   = [r for r in ret_msgs if r.get("TYPE") in ("E", "A")]
    warnings = [r for r in ret_msgs if r.get("TYPE") == "W"]
    for w in warnings:
        log.warning("MIRO RETURN W: %s %s", w.get("ID", ""), w.get("MESSAGE", ""))

    doc_nr  = str(result.get("INVOICEDOCNUMBER", "")).strip()
    fy      = str(result.get("FISCALYEAR", "")).strip()

    if errors:
        msgs = "; ".join(e.get("MESSAGE", str(e)) for e in errors)
        raise RuntimeError(f"BAPI_INCOMINGINVOICE_CREATE Fehler: {msgs}")

    if not doc_nr.strip("0"):
        # Keine Belegnummer aber auch kein E-Return → Status aus RETURN lesen
        info_msgs = [r for r in ret_msgs if r.get("TYPE") in ("S", "I")]
        if info_msgs:
            msgs = "; ".join(r.get("MESSAGE", "") for r in info_msgs)
            raise RuntimeError(f"MIRO-Buchung ohne Belegnummer: {msgs}")
        raise RuntimeError("BAPI_INCOMINGINVOICE_CREATE: Keine Belegnummer zurückgegeben.")

    # Commit
    conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
    log.info("MIRO gebucht: Beleg %s Geschäftsjahr %s", doc_nr, fy)

    return f"MIRO-Beleg gebucht: {doc_nr} (GJ {fy})"


# ---------------------------------------------------------------------------
# GOS-Anhang: PDF an SAP FI-Dokument anhängen
# ---------------------------------------------------------------------------
def gos_attach_pdf(task: dict, payload: dict):
    """
    Hängt eine PDF-Datei via GOS (Generic Object Services) an ein SAP FI-Dokument an.
    Technisch: SO_DOCUMENT_INSERT_API1 + BINARY_RELATION_CREATE_COMMIT.
    Objekt-Typ BUS2012 (Buchhaltungsbeleg) mit Schlüssel BUKRS+BELNR+GJAHR.
    """
    import base64 as _b64

    sap_auth = payload.get("_sap_auth") or payload.get("_sap_conn")

    bukrs   = str(payload.get("bukrs", "")).strip()
    belnr   = str(payload.get("belnr", "")).strip().zfill(10)
    gjahr   = str(payload.get("gjahr", "")).strip()
    fname   = str(payload.get("filename", "Rechnung.pdf"))[:40]
    pdf_b64 = payload.get("pdf_content_b64", "")

    if not all([bukrs, belnr, gjahr, pdf_b64]):
        raise ValueError("Pflichtfelder fehlen: bukrs, belnr, gjahr, pdf_content_b64")

    try:
        pdf_bytes = _b64.b64decode(pdf_b64)
    except Exception as exc:
        raise ValueError(f"PDF-Base64-Dekodierung fehlgeschlagen: {exc}") from exc

    # PDF in 255-Byte-Zeilen aufteilen (SOLI-Tabelle, Feld LINE = CHAR255)
    chunk_size = 255
    obj_content = []
    for i in range(0, len(pdf_bytes), chunk_size):
        chunk = pdf_bytes[i : i + chunk_size]
        # Auf genau 255 Bytes mit Nullen auffüllen
        padded = chunk.ljust(chunk_size, b"\x00")
        obj_content.append({"LINE": padded})

    # SAPoffice-Operationen laufen unter dem eingeloggten Benutzer (HUEMMKMA),
    # der ein SAPoffice-Postfach besitzt. Der Service-Account (RFC_COFACE) hat
    # kein Postfach → Fehler SO/A/005 bei SO_FOLDER_ROOT_ID_GET.
    conn = _rfc_connection_with_auth(sap_auth)
    try:
        # Schritt 0: SAPoffice-Ordner ermitteln (Private → Global → ohne Folder)
        folder_id, folder_tp = "", ""
        for region in ("F", "G", "C"):
            try:
                r = conn.call("SO_FOLDER_ROOT_ID_GET", REGION=region)
                folder_id = r.get("FOLDER_ID", "")
                folder_tp = region
                log.info("GOS-Anhang: Folder-ID=%s (REGION=%s)", folder_id, region)
                break
            except Exception as e_f:
                err_key = str(e_f)
                if "005" in err_key or "SO_005" in err_key or "X_ERROR" in err_key:
                    # Kein SAPoffice-Postfach für diesen User – ohne Folder fortfahren
                    log.warning("SO_FOLDER_ROOT_ID_GET(REGION=%s): kein Postfach (SO/A/005), "
                                "fahre ohne Folder fort", region)
                    break
                log.warning("SO_FOLDER_ROOT_ID_GET(REGION=%s) fehlgeschlagen: %s", region, e_f)

        # Schritt 1: SAPoffice-Dokument anlegen
        call_kwargs: dict = {
            "DOCUMENT_DATA": {
                "OBJ_NAME"  : fname,
                "OBJ_DESCR" : fname,
                "OBJ_LANGU" : "D",
                "SENSITIVTY": "G",
                "DOC_SIZE"  : str(len(pdf_bytes)),
            },
            "DOCUMENT_TYPE": "EXT",
            "CONTENTS_HEX" : obj_content,
        }
        if folder_id:
            call_kwargs["FOLDER_ROOT_TP"] = folder_tp
            call_kwargs["FOLDER_ID"]      = folder_id
        doc_result = conn.call("SO_DOCUMENT_INSERT_API1", **call_kwargs)

        ret_msgs = doc_result.get("RETURN", [])
        errors   = [r for r in ret_msgs if r.get("TYPE") in ("E", "A")]
        if errors:
            msgs = "; ".join(e.get("MESSAGE", str(e)) for e in errors)
            raise RuntimeError(f"SO_DOCUMENT_INSERT_API1 Fehler: {msgs}")

        doc_info = doc_result.get("DOCUMENT_INFO", {})
        doc_id   = doc_info.get("DOC_ID", "").strip()
        if not doc_id:
            raise RuntimeError("SO_DOCUMENT_INSERT_API1: Keine DOC_ID zurückgegeben")

        log.info("GOS-Anhang: SAPoffice-Dokument erstellt DOC_ID=%s für %s/%s/%s",
                 doc_id, bukrs, belnr, gjahr)

        # Schritt 2: Verknüpfung mit FI-Dokument (BUS2012: BUKRS+BELNR+GJAHR)
        obj_key_b = bukrs + belnr + gjahr        # 4+10+4 = 18 Zeichen
        class_key_a = {
            "FOLTP": doc_info.get("FOLDER_ROOT_TP", "F"),
            "FOLID": doc_info.get("FOLDER_ID", ""),
            "DOCTP": doc_info.get("OBJ_TYPE", "PDF"),
            "DOCID": doc_id,
            "DOCNO": doc_info.get("OBJ_NAME", fname),
            "OBJTP": "PDF",
            "OBJNO": doc_id,
        }

        conn.call(
            "BINARY_RELATION_CREATE_COMMIT",
            CLASSNAME_A="MESSAGE",
            CLASSKEY_A=class_key_a,
            CLASSNAME_B="BUS2012",
            CLASSKEY_B=obj_key_b,
            RELATIONTYPE="ATTA",
        )

        log.info("GOS-Anhang: PDF '%s' (%d Bytes) an BUS2012 %s angehängt",
                 fname, len(pdf_bytes), obj_key_b)
        return (f"PDF \"{fname}\" ({len(pdf_bytes):,} Bytes) erfolgreich an "
                f"FI-Beleg {belnr} ({bukrs} / GJ {gjahr}) angehängt. DOC_ID: {doc_id}")

    finally:
        try:
            conn.close()
        except Exception:
            pass


# ---------------------------------------------------------------------------
# IFRS 16 — Monatliche Zinsbuchung
# FB01: Soll 756000 (Zinsaufwand) / Haben 489001 (Lease Liability)
# ---------------------------------------------------------------------------
def fb01_ifrs16_interest(task: dict, payload: dict) -> dict:
    """Bucht den monatlichen IFRS16-Zinsaufwand via BAPI_ACC_DOCUMENT_POST.
    Erwartet im payload:
      - bukrs         : Buchungskreis (z.B. '0435')
      - amount        : Zinsbetrag (float/str)
      - currency      : Währung (z.B. 'EUR')
      - period_date   : ISO-Datum des Periodenabschlusses
      - gl_debit      : Zinsaufwand-Konto (default '756000')
      - gl_credit     : Lease Liability-Konto (default '489001')
      - cost_center   : Kostenstelle (optional, nur für Debit-Seite)
      - contract_name : Vertragsbezeichnung (für ITEM_TEXT)
      - period        : Periodennummer (für ITEM_TEXT)
      - _sap_auth     : SAP-Verbindungsparameter
    """
    def _pad(gl: str) -> str:
        return str(gl).strip().zfill(10)

    bukrs         = str(payload.get("bukrs", "")).strip()
    amount        = float(payload.get("amount", 0))
    currency      = str(payload.get("currency", "EUR")).strip()
    period_date   = str(payload.get("period_date", "")).strip()
    gl_debit      = _pad(payload.get("gl_debit", "756000"))
    gl_credit     = _pad(payload.get("gl_credit", "489001"))
    cost_center   = str(payload.get("cost_center", "")).strip()
    contract_name = str(payload.get("contract_name", "")).strip()
    period        = payload.get("period", "")
    sap_auth      = payload.get("_sap_auth") or payload.get("_sap_conn") or {}

    item_text = f"IFRS16 Zinsen P{period} {contract_name}"[:50]

    # DEBIT_CRED existiert nicht in BAPIACGL09 auf diesem System.
    # Soll/Haben kommt aus Vorzeichen in CURRENCYAMOUNT: + = Soll, − = Haben.
    gl_debit_item: dict = {
        "ITEMNO_ACC": "1",
        "GL_ACCOUNT":  gl_debit,
        "ITEM_TEXT":   item_text,
    }
    if cost_center:
        gl_debit_item["COSTCENTER"] = cost_center

    bapi_payload = {
        "_sap_auth": sap_auth,
        "DOCUMENTHEADER": {
            "BUS_ACT":    "RFBU",
            "USERNAME":   sap_auth.get("user") or sap_auth.get("sap_username", ""),
            "COMP_CODE":  bukrs,
            "DOC_DATE":   period_date,
            "PSTNG_DATE": period_date,
            # CURRENCY + LEDGER_GRP existieren nicht in BAPIACHE09 auf diesem System
            # (ältere SAP-Version) → RFC_INVALID_PARAMETER. Ledger = alle aktiven Ledger.
            "DOC_TYPE":   "SA",          # Sachkontenbeleg — Pflichtfeld für BAPI
            "HEADER_TXT": item_text[:25],
        },
        # DEBIT_CRED existiert nicht in BAPIACGL09 auf diesem System.
        # Soll/Haben kommt aus Vorzeichen in CURRENCYAMOUNT: + = Soll, − = Haben.
        "ACCOUNTGL": [
            gl_debit_item,
            {
                "ITEMNO_ACC": "2",
                "GL_ACCOUNT":  gl_credit,
                "ITEM_TEXT":   item_text,
            },
        ],
        # CURRENCY in CURRENCYAMOUNT (nicht in DOCUMENTHEADER) — wie cost_alloc_eingang
        "CURRENCYAMOUNT": [
            {"ITEMNO_ACC": "1", "CURRENCY": currency, "AMT_DOCCUR":  amount, "CURR_TYPE": "00"},
            {"ITEMNO_ACC": "2", "CURRENCY": currency, "AMT_DOCCUR": -amount, "CURR_TYPE": "00"},
        ],
    }

    log.info(
        "IFRS16 Zinsbuchung: BuKrs=%s Betrag=%.2f %s Kto %s / %s KST=%s (alle Ledger)",
        bukrs, amount, currency, gl_debit, gl_credit, cost_center or "—"
    )
    return bapi_acc_document_post({"method": "BAPI", "tcode": "BAPI_ACC_DOCUMENT_POST"}, bapi_payload)


# ---------------------------------------------------------------------------
# IFRS 16 — Neutralisierung (Tilgung Leasingverbindlichkeit, monatlich)
# BAPI_ACC_DOCUMENT_POST:
#   ACCOUNTGL Pos.1  gl_debit  (Leasingverbindlichkeit)  S
#   ACCOUNTGL Pos.2  gl_credit (670050 Neutralisierung)  H
# ---------------------------------------------------------------------------

def fb01_ifrs16_repayment(task: dict, payload: dict) -> dict:
    """Bucht die monatliche IFRS16-Neutralisierung (Tilgung) via BAPI_ACC_DOCUMENT_POST.
    payload: bukrs, amount, currency, period_date, gl_debit, gl_credit,
             cost_center (opt.), contract_name, period, _sap_auth
    """
    def _pad(gl: str) -> str:
        return str(gl).strip().zfill(10)

    bukrs         = str(payload.get("bukrs", "")).strip()
    amount        = float(payload.get("amount", 0))
    currency      = str(payload.get("currency", "EUR")).strip()
    period_date   = str(payload.get("period_date", "")).strip()
    gl_debit      = _pad(payload.get("gl_debit",  "152000"))   # Leasingverbindlichkeit
    gl_credit     = _pad(payload.get("gl_credit", "670050"))   # Neutralisierung
    cost_center   = str(payload.get("cost_center", "")).strip()
    contract_name = str(payload.get("contract_name", "")).strip()
    period        = payload.get("period", "")
    sap_auth      = payload.get("_sap_auth") or payload.get("_sap_conn") or {}

    item_text = f"IFRS16 Neutralisierung P{period} {contract_name}"[:50]

    # DEBIT_CRED existiert nicht in BAPIACGL09 auf diesem System.
    # Soll/Haben kommt aus Vorzeichen in CURRENCYAMOUNT: + = Soll, − = Haben.
    # 489001 (Leasingverbindlichkeit) darf KEINE CO-Zuweisung haben (KI/281-Warnung)
    gl_debit_item: dict = {
        "ITEMNO_ACC": "1",
        "GL_ACCOUNT":  gl_debit,
        "ITEM_TEXT":   item_text,
    }

    # 670050 (Neutralisierung) benötigt CO-Zuweisung (KI/235-Fehler ohne COSTCENTER)
    gl_credit_item: dict = {
        "ITEMNO_ACC": "2",
        "GL_ACCOUNT":  gl_credit,
        "ITEM_TEXT":   item_text,
    }
    if cost_center:
        gl_credit_item["COSTCENTER"] = cost_center

    bapi_payload = {
        "_sap_auth": sap_auth,
        "DOCUMENTHEADER": {
            "BUS_ACT":    "RFBU",
            "USERNAME":   sap_auth.get("user") or sap_auth.get("sap_username", ""),
            "COMP_CODE":  bukrs,
            "DOC_DATE":   period_date,
            "PSTNG_DATE": period_date,
            # CURRENCY + LEDGER_GRP existieren nicht in BAPIACHE09 auf diesem System
            # (ältere SAP-Version) → RFC_INVALID_PARAMETER. Ledger = alle aktiven Ledger.
            "DOC_TYPE":   "SA",          # Sachkontenbeleg — Pflichtfeld für BAPI
            "HEADER_TXT": item_text[:25],
        },
        "ACCOUNTGL": [
            gl_debit_item,
            gl_credit_item,
        ],
        # CURRENCY in CURRENCYAMOUNT (nicht in DOCUMENTHEADER) — wie cost_alloc_eingang
        "CURRENCYAMOUNT": [
            {"ITEMNO_ACC": "1", "CURRENCY": currency, "AMT_DOCCUR":  amount, "CURR_TYPE": "00"},
            {"ITEMNO_ACC": "2", "CURRENCY": currency, "AMT_DOCCUR": -amount, "CURR_TYPE": "00"},
        ],
    }

    log.info(
        "IFRS16 Neutralisierung: BuKrs=%s Betrag=%.2f %s Dr %s / Cr %s KST=%s (alle Ledger)",
        bukrs, amount, currency, gl_debit, gl_credit, cost_center or "—"
    )
    return bapi_acc_document_post({"method": "BAPI", "tcode": "BAPI_ACC_DOCUMENT_POST"}, bapi_payload)


# ---------------------------------------------------------------------------
# IFRS 16 — Freie Korrekturbuchung (z. B. FY2025-Nachbuchungen)
# BAPI_ACC_DOCUMENT_POST: 2 GL-Positionen mit explizitem Soll/Haben-Konto.
# CO-Objekt (COSTCENTER) wird automatisch gesetzt wenn Konto ∈ {670050, 756000}.
# ---------------------------------------------------------------------------
def fb01_ifrs16_correction(task: dict, payload: dict) -> dict:
    """Freie 2-Zeilen Korrekturbuchung für IFRS16.

    Payload-Felder:
      bukrs        : Buchungskreis  (z.B. '0435')
      gl_debit     : Soll-Konto     (wird auf 10 Stellen aufgefüllt)
      gl_credit    : Haben-Konto    (wird auf 10 Stellen aufgefüllt)
      amount       : Betrag         (positiv; Richtung aus Soll/Haben)
      currency     : Währung         (default 'EUR')
      period_date  : ISO-Buchungsdatum  (z.B. '2026-01-31')
      header_txt   : Belegkopftext  (max 25 Zeichen, z.B. 'korr. IFRS16 -FY2025')
      item_txt     : Positionstext  (max 50 Zeichen, z.B. Vertragsname)
      cost_center  : Kostenstelle   (wird auf CO-relevante Konten gesetzt)
      _sap_auth    : SAP-Verbindungsparameter
    """
    def _pad(gl: str) -> str:
        return str(gl).strip().zfill(10)

    # Konten, die eine CO-Zuweisung benötigen
    CO_ACCOUNTS = {"0000670050", "0000756000"}

    bukrs       = str(payload.get("bukrs",       "")).strip()
    gl_debit    = _pad(payload.get("gl_debit",   ""))
    gl_credit   = _pad(payload.get("gl_credit",  ""))
    amount      = float(payload.get("amount",    0))
    currency    = str(payload.get("currency",    "EUR")).strip()
    period_date = str(payload.get("period_date", "")).strip()
    header_txt  = str(payload.get("header_txt",  "IFRS16 Korrektur"))[:25]
    item_txt    = str(payload.get("item_txt",    ""))[:50]
    cost_center = str(payload.get("cost_center", "")).strip()
    sap_auth    = payload.get("_sap_auth") or payload.get("_sap_conn") or {}

    gl_dr_item: dict = {"ITEMNO_ACC": "1", "GL_ACCOUNT": gl_debit,  "ITEM_TEXT": item_txt}
    gl_cr_item: dict = {"ITEMNO_ACC": "2", "GL_ACCOUNT": gl_credit, "ITEM_TEXT": item_txt}

    if cost_center:
        if gl_debit  in CO_ACCOUNTS:
            gl_dr_item["COSTCENTER"] = cost_center
        if gl_credit in CO_ACCOUNTS:
            gl_cr_item["COSTCENTER"] = cost_center

    bapi_payload = {
        "_sap_auth": sap_auth,
        "DOCUMENTHEADER": {
            "BUS_ACT":    "RFBU",
            "USERNAME":   sap_auth.get("user") or sap_auth.get("sap_username", ""),
            "COMP_CODE":  bukrs,
            "DOC_DATE":   period_date,
            "PSTNG_DATE": period_date,
            # LEDGER_GRP existiert nicht in BAPIACHE09 auf diesem System → RFC_INVALID_PARAMETER
            "DOC_TYPE":   "SA",
            "HEADER_TXT": header_txt,
        },
        "ACCOUNTGL": [gl_dr_item, gl_cr_item],
        "CURRENCYAMOUNT": [
            {"ITEMNO_ACC": "1", "CURRENCY": currency, "AMT_DOCCUR":  amount, "CURR_TYPE": "00"},
            {"ITEMNO_ACC": "2", "CURRENCY": currency, "AMT_DOCCUR": -amount, "CURR_TYPE": "00"},
        ],
    }
    log.info(
        "IFRS16 Korrektur: BuKrs=%s Betrag=%.2f %s Dr %s / Cr %s KST=%s Kopf='%s' (alle Ledger)",
        bukrs, amount, currency, gl_debit, gl_credit, cost_center or "—", header_txt
    )
    return bapi_acc_document_post({"method": "BAPI", "tcode": "BAPI_ACC_DOCUMENT_POST"}, bapi_payload)


# ---------------------------------------------------------------------------
# IFRS 16 — ROU-Aktivierung (Zugangsbuchung, einmalig)
# BAPI_ACC_DOCUMENT_POST:
#   ACCOUNTASSET  Pos.1  ASSET_NO / MOVE_TYPE D10  →  Anlage 84100 BS75
#   ACCOUNTGL     Pos.2  GL_ACCOUNT 0000489001      →  Leasing-Verbindlichkeit Cr
# ---------------------------------------------------------------------------
def fb01_ifrs16_initial(task: dict, payload: dict) -> dict:
    """ROU-Zugangsbuchung: Dr Anlage (Leasing) / Cr 489001 (Leasing-Verbindlichkeit).

    Payload-Felder:
      bukrs          : Buchungskreis  (z.B. '0435')
      amount         : Barwert (float/str)
      currency       : Währung         (default 'EUR')
      period_date    : ISO-Datum des Leasingbeginns
      gl_debit       : ROU-Anlage-GL   (default '84100')  – nur für Logging
      gl_credit      : Verbindlichkeit (default '489001')
      sap_asset      : SAP-Anlagennummer (z.B. '10000313')
      sap_asset_sub  : Unternummer       (default '0')
      contract_name  : Vertragsbezeichnung
      _sap_auth      : SAP-Verbindungsparameter
    """
    def _pad(gl: str) -> str:
        return str(gl).strip().zfill(10)

    bukrs          = str(payload.get("bukrs",         "")).strip()
    amount         = float(payload.get("amount",      0))
    currency       = str(payload.get("currency",      "EUR")).strip()
    period_date    = str(payload.get("period_date",   "")).strip()
    gl_credit      = _pad(payload.get("gl_credit",    "489001"))
    sap_asset      = str(payload.get("sap_asset",     "")).strip()
    sap_asset_sub  = str(payload.get("sap_asset_sub", "0")).strip()
    contract_name  = str(payload.get("contract_name", "")).strip()
    sap_auth       = payload.get("_sap_auth") or payload.get("_sap_conn") or {}

    item_text_dr = f"IFRS16 ROU Zugang {contract_name}"[:50]
    item_text_cr = f"IFRS16 Leasing Liability {contract_name}"[:50]

    if not sap_asset:
        return {"ok": False, "error": "sap_asset (Anlagennummer) fehlt im Payload."}
    if not bukrs:
        return {"ok": False, "error": "bukrs (Buchungskreis) fehlt im Payload."}
    if amount <= 0:
        return {"ok": False, "error": f"Ungültiger Betrag: {amount}"}

    bapi_payload = {
        "_sap_auth": sap_auth,
        "DOCUMENTHEADER": {
            "BUS_ACT":    "RFBU",
            "USERNAME":   sap_auth.get("user") or sap_auth.get("sap_username", ""),
            "COMP_CODE":  bukrs,
            "DOC_DATE":   period_date,
            "PSTNG_DATE": period_date,
            # CURRENCY + LDGRP existieren nicht in BAPIACHE09 auf diesem System
            # (ältere SAP-Version) → RFC_INVALID_PARAMETER. Währung kommt aus CURRENCYAMOUNT.
            "DOC_TYPE":   "AA",          # Anlagenbeleg (FI-AA Zugangsbuchung)
            "HEADER_TXT": item_text_dr[:25],
        },
        # Soll: Anlage-Zugang (D10 = Leasing) — BAPI ermittelt GL 84100 aus Anlagenstamm
        "ACCOUNTASSET": [
            {
                "ITEMNO_ACC": "1",
                "ASSET_NO":   sap_asset,
                "SUB_NUMBER": sap_asset_sub,
                "MOVE_TYPE":  "D10",
                "ITEM_TEXT":  item_text_dr,
            }
        ],
        # Haben: Leasing-Verbindlichkeit (G-9: 10-stellig)
        # DEBIT_CRED existiert nicht in BAPIACGL09 auf diesem System.
        # Vorzeichen in CURRENCYAMOUNT bestimmt Soll/Haben: negativ = Haben (wie cost_alloc).
        "ACCOUNTGL": [
            {
                "ITEMNO_ACC": "2",
                "GL_ACCOUNT":  gl_credit,
                "ITEM_TEXT":   item_text_cr,
            }
        ],
        # Soll(+) für Anlage, Haben(-) für Verbindlichkeit.
        # CURRENCY in CURRENCYAMOUNT (nicht in DOCUMENTHEADER) — wie cost_alloc_eingang
        "CURRENCYAMOUNT": [
            {"ITEMNO_ACC": "1", "CURRENCY": currency, "AMT_DOCCUR":  amount, "CURR_TYPE": "00"},
            {"ITEMNO_ACC": "2", "CURRENCY": currency, "AMT_DOCCUR": -amount, "CURR_TYPE": "00"},
        ],
    }

    log.info(
        "IFRS16 ROU Zugangsbuchung: BuKrs=%s Anlage=%s/%s Betrag=%.2f %s Cr %s",
        bukrs, sap_asset, sap_asset_sub, amount, currency, gl_credit
    )
    return bapi_acc_document_post({"method": "BAPI", "tcode": "BAPI_ACC_DOCUMENT_POST"}, bapi_payload)


def fb01_ifrs16_slb(task: dict, payload: dict) -> dict:
    """Bucht Sales-und-Leaseback (SLB) als Mehrzeilen-Dokument via BAPI_ACC_DOCUMENT_POST.
    payload: bukrs, partner, period_date, reference, currency, lines=[{account,sh,text,amount}], dry_run

    G-248 (2026-11-26, Nutzer-Wunsch "Buchung findet statt unter nur IFRS Ledger" +
    "Buchung gegenueber Partner 0334 (Buchungskreis)"): diese Funktion existierte
    bereits, hatte aber zwei Fehler, die eine korrekte Buchung verhindert haetten:
      1. Es fehlte jede Ledger-Einschraenkung. Ohne sie bucht BAPI_ACC_DOCUMENT_POST
         in BEIDE Ledger (lokal + IFRS) - auf diesem System (SEP) bestaetigt NICHT
         per LEDGER_GRP (Feld existiert nicht in BAPIACHE09, RFC_INVALID_PARAMETER -
         siehe bapi_ifrs16_interest()), sondern per ACC_PRINCIPLE='IFRS'.
      2. Der Intercompany-Partner wurde ueber PART_PRCTR (Partner-Profitcenter)
         statt ueber das tatsaechliche Trading-Partner-Feld TRADE_ID gesetzt - jetzt
         als Top-Level-Payload-Key "TRADE_ID", den bapi_acc_document_post() bereits
         automatisch auf jede ACCOUNTGL-Position ueberschreibt (siehe dort).

    G-251 (2026-11-26, SAP-Fehler "[KI/235] Account 502050 requires an assignment
    to a CO object"): bestimmte Sachkonten sind CO-relevant und benoetigen eine
    Zuordnung zu einem Controlling-Objekt (Kostenstelle oder Profitcenter) auf
    der jeweiligen Buchungszeile, sonst lehnt BAPI_ACC_DOCUMENT_CHECK/POST mit
    [KI/235] ab. Die noetigen Werte stammen aus dem Original-Makro (Post_Rst.bas,
    Posting_Provisions()), das diese Buchung bisher manuell per SAP-GUI-Scripting
    durchgefuehrt hat - siehe SLB_CO_OBJECT_BY_ACCOUNT unten.
    """
    def _pad(gl) -> str:
        return str(gl).strip().zfill(10)

    bukrs       = str(payload.get("bukrs",      "0435")).strip()
    partner     = str(payload.get("partner",    "0334")).strip()
    period_date = str(payload.get("period_date", "")).strip()
    reference   = str(payload.get("reference",  "SLB-CAT-FRANCE")).strip()
    currency    = str(payload.get("currency",   "EUR")).strip()
    lines       = payload.get("lines", [])
    dry_run     = bool(payload.get("dry_run", False))
    sap_auth    = payload.get("_sap_auth") or payload.get("_sap_conn") or {}

    if not lines:
        return {"ok": False, "error": "Keine Buchungszeilen uebergeben."}
    if not period_date:
        return {"ok": False, "error": "period_date fehlt."}

    sap_date = period_date.replace("-", "")  # YYYYMMDD

    # G-251: CO-Objekt-Zuordnung je Sachkonto (Kostenstelle ODER Profitcenter),
    # exakt wie im Original-Makro Post_Rst.bas/Posting_Provisions() manuell per
    # SAP-GUI gesetzt (ctxtCOBL-KOSTL bzw. ctxtCOBL-PRCTR). COSTCENTER ist in
    # BAPIACGL09 auf diesem System bereits mehrfach bestaetigt (siehe
    # fb01_ifrs16_interest/repayment/correction, bapi_ifrs16_interest).
    # PROFIT_CTR (SAP-Standardname fuer Profitcenter in derselben Struktur) ist
    # hier noch nicht per BAPI erprobt - falls das Feld auf diesem System auch
    # nicht existiert, meldet SAP wieder RFC_INVALID_PARAMETER "field
    # 'PROFIT_CTR' not found" (wie zuvor bei LEDGER_GRP/REFERENCE).
    SLB_CO_OBJECT_BY_ACCOUNT = {
        _pad("540000"): {"COSTCENTER": "0435-5013"},
        _pad("502050"): {"PROFIT_CTR": "A-0100-000"},
    }

    accountgl      = []
    currencyamount = []
    # DEBIT_CRED existiert nicht in BAPIACGL09 auf diesem System.
    # Soll (sh=40) → positiver Betrag, Haben (sh=50) → negativer Betrag.
    for idx, line in enumerate(lines, start=1):
        account    = _pad(line.get("account", ""))
        is_debit   = str(line.get("sh", "40")).strip() == "40"
        text       = str(line.get("text", ""))[:50]
        amount     = abs(float(line.get("amount", 0)))
        signed_amt = amount if is_debit else -amount
        gl_item = {"ITEMNO_ACC": str(idx), "GL_ACCOUNT": account, "ITEM_TEXT": text}
        gl_item.update(SLB_CO_OBJECT_BY_ACCOUNT.get(account, {}))  # G-251: KI/235
        accountgl.append(gl_item)
        currencyamount.append({"ITEMNO_ACC": str(idx), "CURRENCY": currency,
                               "AMT_DOCCUR": signed_amt, "CURR_TYPE": "00"})

    _username = sap_auth.get("user") or sap_auth.get("sap_username", "")
    bapi_payload = {
        "_sap_auth": sap_auth,
        "DOCUMENTHEADER": {
            "BUS_ACT": "RFBU", "USERNAME": _username,
            "COMP_CODE": bukrs, "DOC_DATE": sap_date, "PSTNG_DATE": sap_date,
            "DOC_TYPE": "SA",
            # G-250: OBJ_TYPE entfernt - war unbestaetigt (kein anderer Aufrufer
            # von BAPI_ACC_DOCUMENT_POST in dieser Codebase setzt dieses Feld)
            # und nach den zwei bereits aufgetretenen RFC_INVALID_PARAMETER-
            # Fehlern (LDGRP, REFERENCE) nicht ohne Beleg zu riskieren - BAPI
            # leitet den Objekttyp ohnehin aus DOC_TYPE ab.
            # G-250 (2026-11-26, SAP-Fehler "field 'REFERENCE' not found"):
            # REFERENCE existiert nicht in BAPIACHE09 auf diesem System - das
            # tatsaechliche Feld fuer die Belegkopf-Referenz (BKPF-XBLNR) heisst
            # hier REF_DOC_NO, siehe cost_alloc_eingang weiter oben ("DOCUMENTHEADER
            # - exakt wie _buildFb01Payload"), wo es bereits produktiv funktioniert.
            # Max. 16 Zeichen (SAP-Feldlaenge BKPF-XBLNR).
            "REF_DOC_NO": reference[:16],
            # G-248: LEDGER_GRP existiert nicht in BAPIACHE09 auf diesem System
            # (RFC_INVALID_PARAMETER) - ACC_PRINCIPLE='IFRS' ist der bestaetigt
            # funktionierende Weg, NUR im IFRS-Ledger zu buchen (siehe
            # bapi_ifrs16_interest() oben).
            "ACC_PRINCIPLE": "IFRS",
        },
        # G-248: Trading Partner (Intercompany) ueber TRADE_ID (BAPIACGL09), nicht
        # PART_PRCTR (Partner-Profitcenter) - bapi_acc_document_post() uebertraegt
        # diesen Top-Level-Wert automatisch auf jede ACCOUNTGL-Position ohne
        # eigenes TRADE_ID.
        "TRADE_ID": partner,
        "ACCOUNTGL": accountgl, "CURRENCYAMOUNT": currencyamount,
    }

    if dry_run:
        log.info("IFRS16 SLB (dry_run, kein POST): BuKrs=%s Partner=%s Datum=%s Ref=%s %d Zeilen",
                 bukrs, partner, sap_date, reference, len(lines))
        return {"status": "ok", "ok": True, "dry_run": True, "doc_number": "",
                "DOCUMENTHEADER": bapi_payload["DOCUMENTHEADER"],
                "ACCOUNTGL": accountgl, "CURRENCYAMOUNT": currencyamount,
                "TRADE_ID": partner}

    log.info("IFRS16 SLB: BuKrs=%s Partner=%s Datum=%s Ref=%s %d Zeilen",
             bukrs, partner, sap_date, reference, len(lines))
    return bapi_acc_document_post({"method": "BAPI", "tcode": "BAPI_ACC_DOCUMENT_POST"}, bapi_payload)
# ---------------------------------------------------------------------------
# AS01 – Anlage anlegen via SAP GUI Scripting
# ---------------------------------------------------------------------------

def gui_as01_create_asset(task: dict, payload: dict) -> dict:
    """
    Legt Anlagen (Fixed Assets) via SAP GUI Scripting Transaktion AS01 an.

    payload = {
        "bukrs":      "0435",          # Buchungskreis (Default 0435)
        "transaktion": "AS01",         # AS01 oder AS02 (Default AS01)
        "assets": [                    # Liste der anzulegenden Anlagen
            {
                "anlage_klasse":  "70000",
                "buchungstext":   "Leas-back-Maschine",
                "kost_verantw":   "Herr von Bauer",
                "anlage_bez":     "1ERE MC TIRAGE DAIMLER",
                "aktiv_datum":    "31.12.2024",
                "kostenstelle":   "0435-2030",
                "werk":           "C060",
                "lieferant":      "L372960",
                "po":             "10002080",
                "innen_auf":      "",
                "nd_ifrs":        "5",
                "nd_hgb":         "5",
                "serien_nr":      "1183900/1188900",
                "quantity":       "1",
            },
            ...
        ],
        "_sap_auth": { ... }
    }

    Returns:
        { "results": [ { "idx": 0, "anlage_nr": "10000271", "status": "ok",
                         "message": "Asset Number created HGB" }, ... ],
          "gesamt": N, "ok": K, "fehler": F }
    """
    import time as _t, re as _re

    sap_auth   = payload.get("_sap_auth") or {}
    bukrs      = str(payload.get("bukrs", "0435")).strip()
    transaktion = str(payload.get("transaktion", "AS01")).strip().upper()
    assets     = payload.get("assets", [])

    if not assets:
        return {"status": "error", "message": "Keine Anlagen uebergeben (assets leer)"}

    # ── GUI-Session holen (Auto-Login wenn SAP nicht offen) ─────────────────
    existing_hidden = False
    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    log.info("AS01: Session fuer User=%s (neu=%s)", sap_auth.get("user"), should_close)

    _hide_session_window(session)
    existing_hidden = True

    # ── Popup-Bereinigung (Mehrfachanmeldung etc.) ────────────────────────────
    for _pre in range(5):
        try:
            session.findById("wnd[1]")
            _handle_multiple_logon_popup(session)
            _t.sleep(0.8)
        except Exception:
            break

    results = []
    ok_cnt = err_cnt = 0

    try:
        T08 = ("wnd[0]/usr/subTABSTRIP:SAPLATAB:0100/tabsTABSTRIP100/tabpTAB08"
               "/ssubSUBSC:SAPLATAB:0201/subAREA1:SAPLAIST:1190/tblSAPLAISTTC_ANLB")
        TAB = "wnd[0]/usr/subTABSTRIP:SAPLATAB:0100/tabsTABSTRIP100"

        for idx, a in enumerate(assets):
            anlkl    = str(a.get("anlage_klasse", "")).strip()
            btext    = str(a.get("buchungstext",  "")).strip()
            kverant  = str(a.get("kost_verantw",  "")).strip()
            aktiv    = str(a.get("aktiv_datum",   "")).strip()
            kostl    = str(a.get("kostenstelle",  "")).strip()
            werk     = str(a.get("werk",          "")).strip()
            lifnr    = str(a.get("lieferant",     "")).strip()
            po_val   = str(a.get("po",            "")).strip()
            nd_ifrs  = str(a.get("nd_ifrs",       "5")).strip()
            nd_hgb   = str(a.get("nd_hgb",        "5")).strip()
            sernr    = str(a.get("serien_nr",     "")).strip()
            qty      = str(a.get("quantity",      "1")).strip()

            res = {"idx": idx, "anlage_nr": "", "status": "error",
                   "buchungstext": btext, "message": ""}
            try:
                # ── 1. Transaktion aufrufen ───────────────────────────────
                session.findById("wnd[0]").maximize()
                session.findById("wnd[0]/tbar[0]/okcd").text = transaktion
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(1.2)

                # Popup abräumen
                for _pn in range(4):
                    try:
                        session.findById("wnd[1]")
                        _handle_multiple_logon_popup(session)
                        _t.sleep(0.7)
                    except Exception:
                        break

                # ── 2. Einstiegsmaske ─────────────────────────────────────
                session.findById("wnd[0]/usr/ctxtANLA-ANLKL").text = anlkl
                session.findById("wnd[0]/usr/ctxtANLA-BUKRS").text = bukrs
                session.findById("wnd[0]/tbar[1]/btn[7]").press()
                _t.sleep(1.0)

                # ── 3. Tab 01 – Allgemeine Daten ─────────────────────────
                def _set(fid, val):
                    try:
                        session.findById(fid).text = val
                    except Exception as _e:
                        log.warning("AS01 idx=%d: Feld '%s' nicht setzbar: %s", idx, fid, _e)

                base01 = (f"{TAB}/tabpTAB01/ssubSUBSC:SAPLATAB:0200"
                          f"/subAREA1:SAPLAIST:1140")
                _set(f"{base01}/txtANLA-TXT50", btext[:40])
                _set(f"{base01}/txtANLA-TXA50", kverant)
                _set(f"{base01}/txtANLA-SERNR",  sernr[:15])
                _set(f"{base01}/txtANLA-MENGE",  qty)

                if anlkl != "89100":
                    _set(f"{base01}/ctxtANLA-MEINS", "PC")
                else:
                    base01a = (f"{TAB}/tabpTAB01/ssubSUBSC:SAPLATAB:0200"
                               f"/subAREA3:SAPLAIST:1142")
                    _set(f"{base01a}/ctxtANLA-AKTIV", aktiv)

                # ── 4. Tab 02 – Zeitabhängige Daten ──────────────────────
                session.findById(f"{TAB}/tabpTAB02").select()
                _t.sleep(0.5)
                base02 = (f"{TAB}/tabpTAB02/ssubSUBSC:SAPLATAB:0201"
                          f"/subAREA1:SAPLAIST:1145")
                _set(f"{base02}/ctxtANLZ-KOSTL", kostl)
                _set(f"{base02}/ctxtANLZ-WERKS", werk)

                # ── 5. Tab 04 – Herkunft / Lieferant ─────────────────────
                session.findById(f"{TAB}/tabpTAB03").select()
                session.findById(f"{TAB}/tabpTAB04").select()
                _t.sleep(0.5)

                if anlkl == "89100":
                    base04 = (f"{TAB}/tabpTAB04/ssubSUBSC:SAPLATAB:0201"
                              f"/subAREA1:SAPLAIST:1181")
                else:
                    base04 = (f"{TAB}/tabpTAB04/ssubSUBSC:SAPLATAB:0202"
                              f"/subAREA1:SAPLAIST:1181")
                _set(f"{base04}/ctxtANLA-LIFNR", lifnr)
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(0.5)
                _set(f"{base04}/txtANLA-HERST", po_val)

                # ── 6. Tab 08 – Abschreibungsparameter ───────────────────
                session.findById(f"{TAB}/tabpTAB08").select()
                _t.sleep(0.8)

                _set(f"{T08}/txtANLB-NDJAR[4,0]", nd_ifrs)
                _set(f"{T08}/txtANLB-NDJAR[4,2]", nd_hgb)
                _set(f"{T08}/txtANLB-NDJAR[4,4]", nd_hgb)
                _set(f"{T08}/txtANLB-NDJAR[4,6]", nd_hgb)

                afabg_ifrs = "01.01.2040" if nd_ifrs == "5" else aktiv
                _set(f"{T08}/ctxtANLB-AFABG[6,0]", afabg_ifrs)
                _set(f"{T08}/ctxtANLB-AFABG[6,2]", aktiv)
                _set(f"{T08}/ctxtANLB-AFABG[6,4]", aktiv)
                _set(f"{T08}/ctxtANLB-AFABG[6,6]", aktiv)

                # Focus + Enter → Prüfung ND/AfA-Beginn
                try:
                    fnd42 = session.findById(f"{T08}/txtANLB-NDJAR[4,2]")
                    fnd42.setFocus()
                    fnd42.caretPosition = 3
                except Exception:
                    pass
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(0.6)

                # Hinweis "Start of calculation in the future" abräumen
                for _hv in range(4):
                    sbar = session.findById("wnd[0]/sbar").text or ""
                    if "future" in sbar.lower() or "afabg" in sbar.lower():
                        session.findById("wnd[0]").sendVKey(0)
                        _t.sleep(0.4)
                    else:
                        break

                # Sonderbehandlung Klasse 89100
                if anlkl == "89100":
                    for _ in range(4):
                        session.findById("wnd[0]").sendVKey(0)
                        _t.sleep(0.3)

                # ── 7. Speichern ──────────────────────────────────────────
                session.findById("wnd[0]/tbar[0]/btn[11]").press()
                _t.sleep(1.5)

                # Ggf. Popup-Hinweise wegdrücken (wnd[1])
                for _ in range(6):
                    try:
                        session.findById("wnd[1]")
                        session.findById("wnd[0]").sendVKey(0)
                        _t.sleep(0.5)
                    except Exception:
                        break

                # ── 8. AnlageNr ermitteln ─────────────────────────────────
                # SAP gibt pro Abschreibungsbereich eine Warnung aus
                # ("Different ordinary depreciation start date in area XX").
                # Wir quittieren ALLE Warnungen (bis zu 20 Bereiche).
                # Nach dem letzten Enter wartet SAP ~1s bevor die Erfolgsmeldung
                # erscheint → deshalb extra Sleep NACH der Schleife.
                _WARN_PATTERNS = (
                    "depreciation", "check", "abschreibung",
                    "afabg", "nutzungsdauer", "future", "area",
                )

                sbar_text       = ""
                anlage_nr_found = ""

                # Alle Warnungen quittieren – OHNE die Statusbar danach zu lesen
                # (SAP braucht Zeit bis die Erfolgsmeldung erscheint)
                for _sb in range(20):
                    sbar_text = (session.findById("wnd[0]/sbar").text or "").strip()
                    log.info("AS01 idx=%d Statusbar [%d]: %s", idx, _sb, sbar_text)

                    # Erfolgsfall direkt in Schleife
                    m = _re.search(r'\b(\d{7,10})\b', sbar_text)
                    if m:
                        anlage_nr_found = m.group(1)
                        break
                    if "created" in sbar_text.lower():
                        anlage_nr_found = (sbar_text[-21:][:8].strip()
                                           if anlkl != "89100"
                                           else sbar_text[-24:][:9].strip())
                        break

                    sbar_lower = sbar_text.lower()
                    if any(p in sbar_lower for p in _WARN_PATTERNS):
                        session.findById("wnd[0]").sendVKey(0)
                        _t.sleep(0.5)
                        continue

                    # Leere / unbekannte Statusbar → Schleife verlassen,
                    # OHNE Enter zu drücken – SAP verarbeitet noch
                    break

                # ── Kritischer Wait: nach letztem Warning-Enter braucht SAP
                #    bis zu 1.5s bis die Erfolgsmeldung in der Statusbar landet
                if not anlage_nr_found:
                    _t.sleep(1.5)
                    sbar_text = (session.findById("wnd[0]/sbar").text or "").strip()
                    log.info("AS01 idx=%d Statusbar final: %s", idx, sbar_text)
                    m = _re.search(r'\b(\d{7,10})\b', sbar_text)
                    if m:
                        anlage_nr_found = m.group(1)
                    elif "created" in sbar_text.lower():
                        anlage_nr_found = (sbar_text[-21:][:8].strip()
                                           if anlkl != "89100"
                                           else sbar_text[-24:][:9].strip())

                # Fallback 1: Fenstertitel (z. B. "Change Fixed Asset 10000305 0")
                if not anlage_nr_found:
                    try:
                        wnd_title = (session.findById("wnd[0]").text or "").strip()
                        log.info("AS01 idx=%d Fenstertitel: %s", idx, wnd_title)
                        m = _re.search(r'\b(\d{7,10})\b', wnd_title)
                        if m:
                            anlage_nr_found = m.group(1)
                            log.info("AS01 idx=%d: AnlageNr aus Fenstertitel = %s",
                                     idx, anlage_nr_found)
                    except Exception as _e:
                        log.warning("AS01 idx=%d: Fenstertitel-Lesefehler: %s", idx, _e)

                # Fallback 2: ANLN1-Feld direkt lesen (ctxt = Eingabefeld, txt = Anzeige)
                if not anlage_nr_found:
                    for _fid in [
                        "wnd[0]/usr/ctxtANLA-ANLN1",
                        "wnd[0]/usr/txtANLA-ANLN1",
                        "wnd[0]/usr/subHEAD:SAPLANI1:0001/ctxtANLA-ANLN1",
                        "wnd[0]/usr/subHEAD:SAPLANI1:0001/txtANLA-ANLN1",
                        "wnd[0]/usr/subHEAD:SAPLANI1:0100/ctxtANLA-ANLN1",
                        "wnd[0]/usr/subHEAD:SAPLANI1:0100/txtANLA-ANLN1",
                        "wnd[0]/usr/subHEAD:SAPLANO:0001/ctxtANLA-ANLN1",
                    ]:
                        try:
                            v = (session.findById(_fid).text or "").strip()
                            if _re.fullmatch(r'\d{7,10}', v):
                                anlage_nr_found = v
                                log.info("AS01 idx=%d: AnlageNr aus Feld '%s' = %s",
                                         idx, _fid, v)
                                break
                        except Exception:
                            pass

                if anlage_nr_found:
                    res["anlage_nr"] = anlage_nr_found
                    res["status"]    = "ok"
                    res["message"]   = sbar_text
                    ok_cnt += 1
                else:
                    res["status"]  = "error"
                    res["message"] = sbar_text or "Unbekannter Fehler (keine AnlageNr gefunden)"
                    err_cnt += 1

                # Zurück (btn[12] / F3)
                try:
                    session.findById("wnd[0]/tbar[0]/btn[12]").press()
                except Exception:
                    pass

            except Exception as _exc:
                log.exception("AS01 idx=%d: Ausnahme bei Anlage '%s'", idx, btext)
                res["status"]  = "error"
                res["message"] = str(_exc)
                err_cnt += 1
                # Versuche, zurück auf Grundbild zu kommen
                try:
                    session.findById("wnd[0]/tbar[0]/btn[12]").press()
                    _t.sleep(0.5)
                except Exception:
                    pass

            results.append(res)

    finally:
        if existing_hidden:
            _show_session_window(session)
        if should_close:
            try:
                connection.closeSession(session.id)
            except Exception:
                pass

    return {
        "results": results,
        "gesamt":  len(assets),
        "ok":      ok_cnt,
        "fehler":  err_cnt,
    }

# ---------------------------------------------------------------------------
# IFRS 16 — ROU-Aktivierung via SAP GUI Scripting / FB01
# ---------------------------------------------------------------------------
def gui_fb01_ifrs16_initial(task: dict, payload: dict) -> dict:
    """Bucht IFRS16 ROU-Zugangsbuchung via FB01 (SAP GUI Scripting).

    Buchungslogik gemäß VBScript-Vorlage + verifiziertem SAP-Beleg 8200000015:
      Pos. 1: BS=75 (Anlagen-Haben), Anlage sap_asset, Buchungsart 120 → D10 Zugang Leasing
      Pos. 2: BS=40 (GL-Soll),       Konto gl_credit (489001), Betrag positiv
    Beide Positionen mit positivem Betrag eingeben — SAP ermittelt Soll/Haben intern.

    Payload-Felder:
      bukrs, currency, period_date, amount, gl_credit (default '489001'),
      sap_asset, sap_asset_sub, contract_name, profit_center (optional), _sap_auth
    """
    import time as _t, re as _re
    from datetime import datetime as _dt

    sap_auth      = payload.get("_sap_auth") or {}
    bukrs         = str(payload.get("bukrs", "0435")).strip()
    currency      = str(payload.get("currency", "EUR")).strip()
    period_date   = str(payload.get("period_date", "")).strip()
    amount        = float(payload.get("amount", 0))
    gl_credit     = str(payload.get("gl_credit", "489001")).strip()
    sap_asset     = str(payload.get("sap_asset", "")).strip()
    contract_name = str(payload.get("contract_name", "")).strip()
    profit_center = str(payload.get("profit_center", "")).strip()

    if not sap_asset:
        return {"ok": False, "error": "sap_asset (Anlagennummer) fehlt im Payload."}
    if amount <= 0:
        return {"ok": False, "error": f"Ungültiger Betrag: {amount}"}

    # Datum: ISO → DD.MM.YYYY, Periode als 2-stellige Monatsnummer
    try:
        d = _dt.strptime(period_date[:10], "%Y-%m-%d")
        bldat = d.strftime("%d.%m.%Y")
        monat = str(d.month).zfill(2)
    except Exception:
        bldat = period_date
        monat = ""

    # Betrag im deutschen Dezimalformat (Komma als Dezimaltrenner)
    amt_str   = f"{amount:.2f}".replace(".", ",")
    item_text = f"IFRS16 ROU Zugang {contract_name}"[:50]

    log.info("GUI FB01 IFRS16 Aktivierung: BuKrs=%s Anlage=%s Betrag=%s %s Cr %s",
             bukrs, sap_asset, amt_str, currency, gl_credit)

    # ── GUI-Session ──────────────────────────────────────────────────────────
    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    existing_hidden = False
    try:
        _hide_session_window(session)
        existing_hidden = True

        # Popups abräumen
        for _ in range(5):
            try:
                session.findById("wnd[1]")
                _handle_multiple_logon_popup(session)
                _t.sleep(0.8)
            except Exception:
                break

        # ── 1. FB01 aufrufen ─────────────────────────────────────────────────
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = "/nFB01"
        session.findById("wnd[0]").sendVKey(0)
        _t.sleep(1.5)

        # ── 2. Belegkopf ─────────────────────────────────────────────────────
        try:
            session.findById("wnd[0]/usr/ctxtBKPF-BUKRS").text = bukrs
        except Exception:
            pass
        session.findById("wnd[0]/usr/ctxtBKPF-BLDAT").text = bldat
        session.findById("wnd[0]/usr/ctxtBKPF-BUDAT").text = bldat
        try:
            session.findById("wnd[0]/usr/txtBKPF-MONAT").text = monat
        except Exception:
            pass
        try:
            session.findById("wnd[0]/usr/txtBKPF-WAERS").text = currency
        except Exception:
            pass
        # Referenz = Anlagennummer (wie im Beleg 8200000015)
        session.findById("wnd[0]/usr/txtBKPF-XBLNR").text = sap_asset[:16]

        # ── 2b. Kopfzeile committen: Enter damit BLDAT/BUKRS/WAERS validiert werden ─
        # Ohne diesen Enter verwirft SAP NEWKO (Anlage) beim Fokus-Wechsel,
        # weil BLDAT im internen SAP-Zustand noch nicht bestätigt ist.
        session.findById("wnd[0]").sendVKey(0)
        _t.sleep(0.8)
        # Popup nach Kopfzeilen-Enter abräumen
        for _ in range(3):
            try:
                session.findById("wnd[1]")
                _handle_multiple_logon_popup(session)
                _t.sleep(0.6)
            except Exception:
                break

        # ── 3. Pos. 1: Anlage BS=75, Buchungsart 120 (→ D10 Zugang Leasing) ─
        session.findById("wnd[0]/usr/ctxtRF05A-NEWBS").text = "75"
        session.findById("wnd[0]/usr/ctxtRF05A-NEWKO").text = sap_asset
        session.findById("wnd[0]/usr/ctxtRF05A-NEWBW").text = "120"
        session.findById("wnd[0]/usr/ctxtRF05A-NEWBW").setFocus()
        _t.sleep(0.3)
        # Enter → Pos.1-Detail (Anlage)
        session.findById("wnd[0]").sendVKey(0)
        _t.sleep(1.2)
        # Popup abräumen
        for _ in range(3):
            try:
                session.findById("wnd[1]")
                _handle_multiple_logon_popup(session)
                _t.sleep(0.6)
            except Exception:
                break

        # ── 4. Anlagen-Positionsdetail ────────────────────────────────────────
        session.findById("wnd[0]/usr/txtBSEG-WRBTR").text = amt_str
        try:
            session.findById("wnd[0]/usr/txtBSEG-MENGE").text = "1"
        except Exception:
            pass
        try:
            session.findById("wnd[0]/usr/txtBSEG-ZUONR").text = sap_asset[:18]
        except Exception:
            pass
        session.findById("wnd[0]/usr/ctxtBSEG-SGTXT").text = item_text

        # ── 5. Pos. 2: GL BS=40, Konto 489001 ───────────────────────────────
        session.findById("wnd[0]/usr/ctxtRF05A-NEWBS").text = "40"
        session.findById("wnd[0]/usr/ctxtRF05A-NEWKO").text = gl_credit
        session.findById("wnd[0]/usr/ctxtRF05A-NEWKO").setFocus()
        for _ in range(3):
            session.findById("wnd[0]").sendVKey(0)
            _t.sleep(0.6)

        # ── 6. GL-Positionsdetail ─────────────────────────────────────────────
        session.findById("wnd[0]/usr/txtBSEG-WRBTR").text = amt_str
        try:
            session.findById("wnd[0]/usr/txtBSEG-ZUONR").text = sap_asset[:18]
        except Exception:
            pass
        session.findById("wnd[0]/usr/ctxtBSEG-SGTXT").text = item_text
        if profit_center:
            try:
                session.findById(
                    "wnd[0]/usr/subBLOCK:SAPLKACB:1016/ctxtCOBL-PRCTR"
                ).text = profit_center
            except Exception:
                log.warning("FB01 IFRS16: Profitcenter '%s' nicht setzbar.", profit_center)

        # ── 7. Speichern ──────────────────────────────────────────────────────
        session.findById("wnd[0]/tbar[0]/btn[11]").press()
        _t.sleep(1.5)

        # Evtl. Bestätigungs-Button (wie im VBScript btn[15])
        try:
            session.findById("wnd[0]/tbar[0]/btn[15]").press()
            _t.sleep(0.8)
        except Exception:
            pass

        # Warnungen in wnd[1] wegdrücken (falls vorhanden)
        for _ in range(4):
            try:
                session.findById("wnd[1]")
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(0.5)
            except Exception:
                break

        # ── 8. Ergebnis ──────────────────────────────────────────────────────
        sap_msg = ""
        try:
            sap_msg = (session.findById("wnd[0]/sbar").text or "").strip()
        except Exception:
            pass

        log.info("FB01 IFRS16 Aktivierung Ergebnis: %s", sap_msg)

        m = _re.search(r"Beleg\s+(\d+)", sap_msg)
        doc_nr = m.group(1) if m else ""

        if doc_nr:
            return {"ok": True, "status": "ok", "belnr": doc_nr,
                    "message": sap_msg, "sap_msg": sap_msg}
        return {"ok": False, "status": "error",
                "error": sap_msg or "Keine SAP-Bestätigung (kein Beleg in Statuszeile).",
                "message": sap_msg}

    except Exception as exc:
        log.exception("gui_fb01_ifrs16_initial: Fehler")
        return {"ok": False, "status": "error", "error": str(exc)}
    finally:
        if existing_hidden:
            _show_session_window(session)
        if should_close:
            try:
                connection.closeSession(session.id)
            except Exception:
                pass


# ---------------------------------------------------------------------------
# AB01L – IFRS16 ROU Aktivierung (Anlagenzugang via SAP GUI Scripting)
# Aufgezeichnetes Script vom User 2026-08-07 (vollständige Fassung).
# ---------------------------------------------------------------------------
def gui_ab01l_ifrs16_rou(task: dict, payload: dict) -> dict:
    """IFRS16 ROU-Aktivierung via AB01L (SAP GUI Scripting).

    Buchungsablauf (aufgezeichnetes Script 2026-08-07, vollständig):
      1. AB01L aufrufen
      2. wnd[1]: BuKrs, ANLN1, ANLN2, BWASL="120" direkt (kein F4), btn[7]
      3. Tab1: LDGRP="0L", BLDAT, BUDAT, BZDAT, ANBTR, MENGE, SGTXT
      4. Tab2: MONAT, BLART, GKONT, XBLNR, ZUONR
      5. Tab4: Langtext / Note
      6. Tab1 erneut selektieren → btn[11] Sichern → Popup → btn[12]

    Payload:
      bukrs          : Buchungskreis            (Default: '0435')
      sap_asset      : Anlagennummer ANLN1      (z.B. '10000306')
      sap_asset_sub  : Unter-Anlage ANLN2       (Default: '0')
      period_date    : Buchungsdatum BUDAT      (YYYY-MM-DD)
      bldat          : Belegdatum / Lease-Start (YYYY-MM-DD, Default = period_date)
      amount         : Anschaffungsbetrag
      gl_credit      : Gegenkonto GKONT         (Default: '489001')
      contract_name  : Buchungstext SGTXT
      monat          : Buchungsperiode           (Default: Monat aus period_date, 2-stellig)
      blart          : Belegart                 (Default: 'AA')
      ldgrp          : IFRS-Ledger-Gruppe       (Default: '0L')
      dry_run        : True → kein btn[11]-Sichern
    """
    import time as _t, re as _re
    from datetime import datetime as _dt

    sap_auth      = payload.get("_sap_auth") or {}
    bukrs         = str(payload.get("bukrs", "0435")).strip()
    sap_asset     = str(payload.get("sap_asset", "")).strip()
    sap_asset_sub = str(payload.get("sap_asset_sub", "0")).strip()
    period_date   = str(payload.get("period_date", "")).strip()
    bldat_raw     = str(payload.get("bldat", period_date)).strip()
    amount        = float(payload.get("amount", 0))
    gl_credit     = str(payload.get("gl_credit", "489001")).strip()
    contract_name = str(payload.get("contract_name", "")).strip()
    blart         = str(payload.get("blart", "AA")).strip()
    monat_p       = str(payload.get("monat", "")).strip()
    ldgrp         = str(payload.get("ldgrp", "0L")).strip()   # '0L' = Ledger-Gruppe in SEP (bestätigt: frühere Buchungen liefen mit 0L)
    dry_run       = bool(payload.get("dry_run", False))

    # Datumsformatierung DD.MM.YYYY
    try:
        d_budat = _dt.strptime(period_date[:10], "%Y-%m-%d")
        budat   = d_budat.strftime("%d.%m.%Y")
        monat   = monat_p or str(d_budat.month).zfill(2)
    except Exception:
        budat = period_date
        monat = monat_p

    try:
        d_bldat = _dt.strptime(bldat_raw[:10], "%Y-%m-%d")
        bldat   = d_bldat.strftime("%d.%m.%Y")
    except Exception:
        d_bldat = None
        bldat = bldat_raw

    # BZDAT (Bewertungsdatum): SAP-Regel → BZDAT und BUDAT müssen im selben Geschäftsjahr liegen.
    # Liegt BLDAT in einem anderen Jahr als BUDAT → BZDAT = BUDAT setzen (garantiert gleiches GJ).
    try:
        if d_bldat and d_budat and d_bldat.year != d_budat.year:
            d_bzdat = d_budat          # sicherste Option: BZDAT = BUDAT (gleicher Tag)
            log.warning("AB01L BZDAT-KORREKTUR: BLDAT=%s (GJ %s) ≠ BUDAT-GJ %s → "
                        "BZDAT wird auf BUDAT=%s gesetzt",
                        bldat, d_bldat.year, d_budat.year,
                        d_budat.strftime("%d.%m.%Y"))
        else:
            d_bzdat = d_bldat or d_budat
    except Exception:
        d_bzdat = d_budat
    bzdat = d_bzdat.strftime("%d.%m.%Y") if d_bzdat else bldat
    log.info("AB01L BZDAT=%s  BLDAT=%s  BUDAT=%s", bzdat, bldat, budat)

    amt_str  = f"{amount:.2f}".replace(".", ",")
    # SGTXT max 25 Zeichen (wie im aufgezeichneten Script)
    sgtxt    = (f"IFRS16 {contract_name}" if contract_name else f"IFRS16 ROU {sap_asset}")[:25]
    note_txt = f"Note: Aktivierung ROU Asset-Nr.{sap_asset}"

    log.info("GUI AB01L IFRS16: BuKrs=%s Anlage=%s/%s BLDAT=%s BUDAT=%s Betrag=%s Cr=%s",
             bukrs, sap_asset, sap_asset_sub, bldat, budat, amt_str, gl_credit)

    # ── Tab-Pfad-Präfixe ──────────────────────────────────────────────────────
    _TS   = "wnd[0]/usr/subTABSTRIP:SAPLATAB:0100/tabsTABSTRIP100"
    TAB1  = f"{_TS}/tabpTAB01/ssubSUBSC:SAPLATAB:0200"
    TAB2  = f"{_TS}/tabpTAB02/ssubSUBSC:SAPLATAB:0200"
    TAB4  = f"{_TS}/tabpTAB04/ssubSUBSC:SAPLATAB:0201"
    AREA2 = f"{TAB1}/subAREA2:SAPLAMDPS2I:1100"
    A1_T2 = f"{TAB2}/subAREA1:SAPLAMDPS2I:1000"
    A3_T2 = f"{TAB2}/subAREA3:SAPLAMDPS2I:1002"

    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    existing_hidden = False

    # RFC_INVALID_PARAMETER... nein: "The control could not be found by id" (2026-09-21) —
    # nach einem frischen Auto-Login (+ Mehrfachanmeldungs-Popup) braucht der AB01L-Bildschirm
    # nach einem Tab-Wechsel gelegentlich länger als die feste Wartezeit, bis die Subscreen-
    # Controls tatsächlich existieren. _find_retry() federt das ab, statt die feste Sleep-Zeit
    # pauschal (und auf Kosten aller, auch schnellen, Aufrufe) zu erhöhen.
    def _dump_debug(context_label: str):
        """Diagnose des tatsächlichen Bildschirmzustands, wenn ein erwartetes Feld nicht
        gefunden wird — damit der nächste Fehlversuch harte Evidenz liefert (z.B. ob ein
        Popup/Warnung blockiert, welcher Tab wirklich aktiv ist, oder eine SAP-Statusmeldung
        wie 'Eingabe zu lang' vorliegt), statt weiter zu raten."""
        try:
            try:
                w1 = session.findById("wnd[1]")
                popup_txt = ""
                try:
                    popup_txt = w1.text or ""
                except Exception:
                    pass
                log.error("AB01L DEBUG [%s]: wnd[1]-Popup vorhanden! Text='%s'", context_label, popup_txt)
            except Exception:
                log.error("AB01L DEBUG [%s]: kein Popup (wnd[1]) offen.", context_label)
            try:
                tabstrip = session.findById(_TS)
                sel = [c.Text for c in tabstrip.Children if getattr(c, "Selected", False)]
                log.error("AB01L DEBUG [%s]: TabStrip-Kinder=%s aktiv=%s",
                          context_label, [c.Text for c in tabstrip.Children], sel)
            except Exception as _e2:
                log.error("AB01L DEBUG [%s]: Tab-Status nicht lesbar: %s", context_label, _e2)
            try:
                sbar = session.findById("wnd[0]/sbar").text
                log.error("AB01L DEBUG [%s]: Statusleiste = '%s'", context_label, sbar)
            except Exception:
                pass
        except Exception as _dbg_exc:
            log.error("AB01L DEBUG [%s]: Diagnose selbst fehlgeschlagen: %s", context_label, _dbg_exc)

    def _find_retry(fid: str, tries: int = 5, delay: float = 0.6, debug_label: str = ""):
        last_exc = None
        for _i in range(tries):
            try:
                return session.findById(fid)
            except Exception as _e:
                last_exc = _e
                _t.sleep(delay)
        _dump_debug(debug_label or fid)
        raise last_exc

    def _dump_popup_content(ctrl, depth: int = 0, max_depth: int = 5) -> list:
        """Liest ein Popup (wnd[1]) rekursiv aus — nicht nur den Fenstertitel (ctrl.Text),
        sondern auch Inhalte von Kind-Controls (Labels, Tabellen/ALV-Grids), damit z.B. bei
        'Document lines: Display messages' die TATSAECHLICHEN Meldungszeilen sichtbar werden.
        Bestaetigt 2026-09-21: dieses Popup erschien bei einer ERFOLGREICHEN Buchung (Beleg
        8200000046 wurde in SAP angelegt), aber log zeigte nur den Fenstertitel -> ok=False
        wurde faelschlich zurueckgegeben, weil die sbar danach leer gelesen wurde."""
        lines = []
        indent = "  " * depth
        try:
            ctype = getattr(ctrl, "Type", "?")
        except Exception:
            ctype = "?"
        try:
            cname = getattr(ctrl, "Name", "?")
        except Exception:
            cname = "?"
        text_val = ""
        try:
            text_val = ctrl.Text
        except Exception:
            pass
        if text_val:
            lines.append(f"{indent}[{ctype}] {cname} = '{text_val}'")
        # ALV/Tabellen-Grids (GuiShell) enthalten Meldungslisten oft nur als Zell-Werte,
        # nicht als .Text der Kind-Controls -> gesondert per RowCount/ColumnOrder auslesen.
        try:
            if ctype == "GuiShell" and hasattr(ctrl, "RowCount"):
                row_count = min(int(ctrl.RowCount), 20)
                cols = []
                try:
                    cols = [c for c in ctrl.ColumnOrder][:8]
                except Exception:
                    pass
                for r in range(row_count):
                    cells = []
                    for c in cols:
                        try:
                            cells.append(f"{c}={ctrl.GetCellValue(r, c)}")
                        except Exception:
                            pass
                    if cells:
                        lines.append(f"{indent}  ALV-Zeile {r}: " + " | ".join(cells))
        except Exception as _alv_exc:
            lines.append(f"{indent}  (ALV-Dump fehlgeschlagen: {_alv_exc})")
        if depth < max_depth:
            try:
                for child in ctrl.Children:
                    lines.extend(_dump_popup_content(child, depth + 1, max_depth))
            except Exception:
                pass
        return lines

    try:
        _hide_session_window(session)
        existing_hidden = True

        # Eventuelle Popups bereinigen
        for _ in range(5):
            try:
                session.findById("wnd[1]")
                _handle_multiple_logon_popup(session)
                _t.sleep(0.6)
            except Exception:
                break

        # ── 1. AB01L aufrufen ─────────────────────────────────────────────────
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = "/nAB01L"
        session.findById("wnd[0]").sendVKey(0)
        _t.sleep(1.8)

        # ── 2. Anfangsdialog wnd[1]: BuKrs, Anlage, Buchungsart ──────────────
        session.findById("wnd[1]/usr/ctxtRAIFP2-BUKRS").text = bukrs
        session.findById("wnd[1]/usr/ctxtRAIFP2-ANLN1").text = sap_asset
        session.findById("wnd[1]/usr/ctxtRAIFP2-ANLN2").text = sap_asset_sub
        # BWASL direkt als "120" setzen – kein F4 nötig
        session.findById("wnd[1]/usr/ctxtGV_RAIFP1_BWASL").text = "120"
        session.findById("wnd[1]/usr/ctxtGV_RAIFP1_BWASL").setFocus()
        session.findById("wnd[1]/usr/ctxtGV_RAIFP1_BWASL").caretPosition = 3
        session.findById("wnd[1]/tbar[0]/btn[7]").press()
        _t.sleep(2.0)

        # ── 3. Tab 1: LDGRP, Datum, Betrag, Text ─────────────────────────────
        # Erster Feldzugriff nach dem Bildschirmwechsel → mit Retry (siehe _find_retry oben).
        _find_retry(
            f"{TAB1}/subAREA1:SAPLAMDPS2I:0221/ctxtRAIFP1-LDGRP",
            debug_label="Tab1-LDGRP"
        ).text = ldgrp

        session.findById(
            f"{AREA2}/subSUBSCREEN1:SAPLAMDPS2I:0200/ctxtRAIFP1-BLDAT"
        ).text = bldat

        session.findById(
            f"{AREA2}/subSUBSCREEN2:SAPLAMDPS2I:0201/ctxtRAIFP1-BUDAT"
        ).text = budat

        # BZDAT = Bewertungsdatum: ggf. korrigiert (01.01.<GJ>) wenn BLDAT/BUDAT in versch. GJ
        session.findById(
            f"{AREA2}/subSUBSCREEN3:SAPLAMDPS2I:0202/ctxtRAIFP1-BZDAT"
        ).text = bzdat

        # ANBTR direkt setzen (kein F9-Clear nötig laut neuem Script)
        session.findById(
            f"{AREA2}/subSUBSCREEN4:SAPLAMDPS2I:0214/txtRAIFP2-ANBTR"
        ).text = amt_str

        session.findById(
            f"{AREA2}/subSUBSCREEN5:SAPLAMDPS2I:0216/txtRAIFP2-MENGE"
        ).text = "1"

        sgtxt_fid = f"{AREA2}/subSUBSCREEN6:SAPLAMDPS2I:0206/txtRAIFP2-SGTXT"
        session.findById(sgtxt_fid).text = sgtxt
        session.findById(sgtxt_fid).setFocus()
        session.findById(sgtxt_fid).caretPosition = len(sgtxt)

        # ── 4. Tab 2: Periode, Belegart, Gegenkonto, Referenz, Zuordnung ─────
        session.findById(f"{_TS}/tabpTAB02").select()
        _t.sleep(0.5)

        # War am 2026-09-21 die konkrete Fehlerstelle ("The control could not be found by
        # id"): mit Retry statt Direktzugriff, siehe _find_retry oben.
        _find_retry(
            f"{A1_T2}/subSUBSCREEN1:SAPLAMDPS2I:0203/txtRAIFP2-MONAT",
            debug_label="Tab2-MONAT"
        ).text = monat

        session.findById(
            f"{A1_T2}/subSUBSCREEN2:SAPLAMDPS2I:0204/ctxtRAIFP1-BLART"
        ).text = blart

        session.findById(
            f"{A1_T2}/subSUBSCREEN3:SAPLAMDPS2I:0213/ctxtRAIFP2-GKONT"
        ).text = gl_credit

        # Referenz = Anlagennummer
        session.findById(
            f"{A3_T2}/subSUBSCREEN1:SAPLAMDPS2I:0207/txtRAIFP1-XBLNR"
        ).text = sap_asset

        # Zuordnung = Anlagennummer
        zuonr_fid = f"{A3_T2}/subSUBSCREEN2:SAPLAMDPS2I:0208/txtRAIFP2-ZUONR"
        session.findById(zuonr_fid).text = sap_asset
        session.findById(zuonr_fid).setFocus()
        session.findById(zuonr_fid).caretPosition = len(sap_asset)

        # ── 5. Tab 4: Langtext / Notiz ────────────────────────────────────────
        try:
            session.findById(f"{_TS}/tabpTAB04").select()
            _t.sleep(0.5)
            note_fid = f"{TAB4}/subAREA1:SAPLAMDS:0600/cntlEDITOR/shell"
            session.findById(note_fid).text = note_txt + "\r\n"
            session.findById(note_fid).setSelectionIndexes(len(note_txt) + 2,
                                                            len(note_txt) + 2)
        except Exception:
            log.warning("AB01L: Tab4-Langtext nicht setzbar (wird übersprungen)")

        # ── 6. Zurück zu Tab 1 (wie im Script) ───────────────────────────────
        session.findById(f"{_TS}/tabpTAB01").select()
        _t.sleep(0.4)

        if dry_run:
            log.info("AB01L dry_run=True → kein Sichern, Felder gefüllt.")
            return {"ok": True, "dry_run": True,
                    "msg": "AB01L Felder gefüllt, kein Buchen (dry_run=True)"}

        # ── 7. Sichern (btn[11] = F11) ───────────────────────────────────────
        session.findById("wnd[0]/tbar[0]/btn[11]").press()
        _t.sleep(2.5)

        # Popups nach Sichern: bis zu 4 Dialoge (Warnungen + Bestätigung) abarbeiten.
        # Voller Inhalts-Dump (nicht nur Fenstertitel!) je Popup — bestaetigt 2026-09-21:
        # 'Document lines: Display messages' erschien bei einer ERFOLGREICHEN Buchung
        # (Beleg 8200000046 in SAP angelegt), aber es wurde nur der Fenstertitel geloggt.
        # Die sbar war danach leer -> ok=False wurde trotz erfolgreicher Buchung gemeldet.
        popup_dump_all = []
        for _pi in range(4):
            _t.sleep(1.0)
            try:
                w1 = session.findById("wnd[1]")
            except Exception:
                break   # kein Popup mehr → fertig
            try:
                dump_lines = _dump_popup_content(w1)
                popup_dump_all.extend(dump_lines)
                log.info("AB01L Popup[%d] Inhalt:\n%s", _pi, "\n".join(dump_lines) or "(leer)")
            except Exception as _pd_exc:
                log.warning("AB01L Popup[%d]: Inhalts-Dump fehlgeschlagen: %s", _pi, _pd_exc)
            # Immer mit Enter/btn[0] bestätigen (Warnung oder Buchungsbestätigung)
            try:
                session.findById("wnd[1]/tbar[0]/btn[0]").press()
            except Exception:
                try:
                    session.findById("wnd[0]").sendVKey(0)
                except Exception:
                    pass

        # ── Statusleiste lesen (mit Retry) — VOR btn[12], das die sbar löscht ────
        # Bestaetigt 2026-09-21: nach aufwendiger Popup-Verarbeitung kann SAP die
        # Bestätigungsmeldung ('Dokument ... wurde gebucht') erst leicht verzögert in
        # die Statusleiste schreiben. Daher mehrfach mit kurzen Pausen versuchen statt
        # nach einem einzigen, evtl. verfrühten Leerwert aufzugeben.
        sap_msg = ""
        for _si in range(5):
            try:
                sap_msg = (session.findById("wnd[0]/sbar").text or "").strip()
            except Exception:
                sap_msg = ""
            if sap_msg:
                break
            _t.sleep(0.5)

        # btn[12] Abschluss / Rücksprung (wie im aufgezeichneten Script)
        try:
            session.findById("wnd[0]/tbar[0]/btn[12]").press()
            _t.sleep(0.6)
        except Exception:
            pass

        # Falls sbar weiterhin leer war, noch einmal versuchen
        if not sap_msg:
            try:
                sap_msg = (session.findById("wnd[0]/sbar").text or "").strip()
            except Exception:
                pass

        # G-262 (2026-11-30, Nutzer-Fund: Beleg 0435/8200000063 wurde in SAP korrekt gebucht,
        # aber die Belegnummer wurde NICHT in die App übernommen): ungekürzten Text für die
        # Belegnummer-Suche aufheben - sap_msg wird weiter unten für Anzeige/Logging auf 500
        # Zeichen gekürzt, aber die Beleg-Regex muss den vollständigen Popup-Dump sehen, sonst
        # geht eine erst spät im Dump stehende Belegnummer durch die Kürzung verloren
        # (bestätigt: "...document no. 0435 8200000063" stand erst nach Zeichen 500 im Dump
        # und wurde dadurch nie erkannt, obwohl SAP korrekt gebucht hatte - ok war zwar True,
        # belnr blieb aber leer).
        _full_text_for_belnr = sap_msg or " | ".join(popup_dump_all)

        # Letzter Fallback: sbar blieb komplett leer → Popup-Inhalt verwenden (enthält bei
        # einer erfolgreichen Buchung oft ebenfalls Beleg-/Bestätigungstext in ALV-Zeilen).
        if not sap_msg and popup_dump_all:
            sap_msg = _full_text_for_belnr[:500]
            log.warning("AB01L: sbar leer nach Sichern — Fallback auf Popup-Inhalt: %s", sap_msg)

        # Belegnummer extrahieren: zuerst gezielt nach dem SAP-Anlagenbuchungstext
        # "document no. <BuKr> <Beleg>" suchen (eindeutig, keine Verwechslung mit
        # ZEILE-Nummern o.ä.), sonst als Fallback die erste 7–10-stellige Zahl - IMMER im
        # ungekürzten _full_text_for_belnr suchen, nicht im ggf. gekürzten sap_msg.
        belnr = ""
        m = _re.search(r"document no\.?\s*\S*\s+(\d{8,10})", _full_text_for_belnr, _re.IGNORECASE)
        if not m:
            m = _re.search(r"\b(\d{7,10})\b", _full_text_for_belnr)
        if m:
            belnr = m.group(1)

        ok = bool(belnr) or any(
            kw in _full_text_for_belnr.lower()
            for kw in ["gebucht", "saved", "document", "beleg", "posted", "angelegt",
                       "zugangsbuchung", "anlagenbewegung"]
        )
        log.info("AB01L Ergebnis: ok=%s belnr=%s sap_msg=%s", ok, belnr, sap_msg)
        return {"ok": ok, "belnr": belnr, "sap_msg": sap_msg}

    except Exception as exc:
        log.exception("gui_ab01l_ifrs16_rou: Fehler")
        return {"ok": False, "status": "error", "error": str(exc)}
    finally:
        if existing_hidden:
            _show_session_window(session)
        if should_close:
            try:
                connection.closeSession(session.id)
            except Exception:
                pass


# ---------------------------------------------------------------------------
# FB01 IFRS16 INTEREST – GL-Buchung via SAP GUI Scripting mit LDGRP=0L
# Ersetzt BAPI_ACC_DOCUMENT_POST, weil BAPIACHE09 auf SEP kein LEDGER_GRP-Feld hat.
# ---------------------------------------------------------------------------
def gui_fb01_ifrs16_interest(task: dict, payload: dict) -> dict:
    """IFRS16 GL-Buchung (Zins/Neutralisierung/Korrektur) via FB01 mit LDGRP='0L'.

    Buchungsablauf FB01:
      1. /nFB01 aufrufen
      2. Header: BLART=SA, BLDAT=BUDAT=period_date, WAERS, LDGRP='0L'
      3. PK=40 / gl_debit → Enter → Pos.1: WRBTR, KOSTL, SGTXT
      4. PK=50 / gl_credit → Enter → Pos.2: WRBTR, SGTXT
      5. F11 (Sichern) → Belegnummer aus Statusleiste

    Payload:
      bukrs         : Buchungskreis
      amount        : Betrag (float)
      currency      : Währung (default 'EUR')
      period_date   : Buchungsdatum YYYY-MM-DD
      gl_debit      : Sollkonto (z.B. '756000' oder '0000756000')
      gl_credit     : Habenkonto (z.B. '489001')
      cost_center   : Kostenstelle für Sollseite (optional)
      contract_name : Vertragsbezeichnung → SGTXT/BKTXT
      period        : Periodennummer → SGTXT
      ldgrp         : Ledger-Gruppe (default '0L')
      dry_run       : True → kein Sichern
    """
    import time as _t
    import re as _re
    from datetime import datetime as _dt

    sap_auth      = payload.get("_sap_auth") or payload.get("_sap_conn") or {}
    bukrs         = str(payload.get("bukrs", "0435")).strip()
    amount        = float(payload.get("amount", 0))
    currency      = str(payload.get("currency", "EUR")).strip()
    period_date   = str(payload.get("period_date", "")).strip()
    # GL-Konten für GUI ohne führende Nullen (SAP-GUI akzeptiert beides, lstrip sicherer)
    gl_debit      = str(payload.get("gl_debit", "756000")).strip().lstrip("0") or "756000"
    gl_credit     = str(payload.get("gl_credit", "489001")).strip().lstrip("0") or "489001"
    cost_center   = str(payload.get("cost_center", "")).strip()
    contract_name = str(payload.get("contract_name", "")).strip()
    period        = str(payload.get("period", "")).strip()
    ldgrp         = str(payload.get("ldgrp", "IFRS")).strip()  # 'IFRS' = IFRS-Ledger-Gruppe in SEP
    dry_run       = bool(payload.get("dry_run", False))

    try:
        d_date   = _dt.strptime(period_date[:10], "%Y-%m-%d")
        sap_date = d_date.strftime("%d.%m.%Y")
        gjahr    = str(d_date.year)
    except Exception:
        sap_date = period_date
        gjahr    = period_date[:4] if len(period_date) >= 4 else ""

    amt_str    = f"{amount:.2f}".replace(".", ",")
    item_text  = f"IFRS16 Zinsen P{period} {contract_name}"[:50]
    header_txt = item_text[:25]

    log.info("GUI FB01 IFRS16 Zins: BuKrs=%s %s %s Dr=%s/Cr=%s KST=%s LDGRP=%s%s",
             bukrs, amt_str, currency, gl_debit, gl_credit,
             cost_center or "—", ldgrp, " [DRY]" if dry_run else "")

    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    existing_hidden = False
    try:
        _hide_session_window(session)
        existing_hidden = True

        # Popups bereinigen
        for _ in range(5):
            try:
                session.findById("wnd[1]")
                _handle_multiple_logon_popup(session)
                _t.sleep(0.6)
            except Exception:
                break

        # ── 1. FB01 aufrufen ─────────────────────────────────────────────────
        session.findById("wnd[0]").maximize()
        session.findById("wnd[0]/tbar[0]/okcd").text = "/nFB01"
        session.findById("wnd[0]").sendVKey(0)
        _t.sleep(1.5)

        # ── 2. Belegkopf füllen ──────────────────────────────────────────────
        # BUKRS kann im Anmelde-Context schon gesetzt sein; try/except
        try:
            session.findById("wnd[0]/usr/ctxtBKPF-BUKRS").text = bukrs
        except Exception:
            pass
        try:
            session.findById("wnd[0]/usr/ctxtBKPF-BLART").text = "SA"
        except Exception:
            pass
        session.findById("wnd[0]/usr/ctxtBKPF-BLDAT").text = sap_date
        session.findById("wnd[0]/usr/ctxtBKPF-BUDAT").text = sap_date
        # WAERS: in manchen SEP-Versionen txt, in anderen ctxt
        for _wfid in ["wnd[0]/usr/txtBKPF-WAERS", "wnd[0]/usr/ctxtBKPF-WAERS"]:
            try:
                session.findById(_wfid).text = currency
                break
            except Exception:
                pass
        try:
            session.findById("wnd[0]/usr/txtBKPF-BKTXT").text = header_txt
        except Exception:
            pass

        # ── LDGRP – Hauptzweck dieses GUI-Handlers ───────────────────────────
        # Posting nur in 0L (IFRS-Ledger); ohne LDGRP → alle Ledger (falsch!)
        ldgrp_set = False
        for _lfid in ["wnd[0]/usr/ctxtBKPF-LDGRP", "wnd[0]/usr/txtBKPF-LDGRP"]:
            try:
                session.findById(_lfid).text = ldgrp
                ldgrp_set = True
                log.info("FB01 LDGRP='%s' gesetzt (%s).", ldgrp, _lfid)
                break
            except Exception:
                pass
        if not ldgrp_set:
            log.warning("FB01: LDGRP-Feld nicht gefunden → Buchung geht an ALLE Ledger! "
                        "Buchung wird trotzdem durchgeführt (Systemkonfiguration prüfen).")

        # ── ACC_PRINCIPLE – Buchung nur im IFRS-Ledger (0L) ─────────────────
        # BKPF-XACCHD (ACC PRINCIPLE = 'IFRS') zusätzlich zu LDGRP setzen,
        # damit die Buchung ausschließlich im IFRS-Ledger gebucht wird und
        # nicht in lokales GAAP-Ledger (Belegfehler ohne dieses Feld).
        acc_principle_set = False
        for _apfid in ["wnd[0]/usr/ctxtBKPF-XACCHD", "wnd[0]/usr/txtBKPF-XACCHD",
                        "wnd[0]/usr/ctxtBKPF-ACCPRINC", "wnd[0]/usr/txtBKPF-ACCPRINC"]:
            try:
                session.findById(_apfid).text = "IFRS"
                acc_principle_set = True
                log.info("FB01 ACC_PRINCIPLE='IFRS' gesetzt (%s).", _apfid)
                break
            except Exception:
                pass
        if not acc_principle_set:
            log.warning("FB01: ACC_PRINCIPLE-Feld nicht gefunden (wnd[0]/usr/ctxtBKPF-XACCHD). "
                        "Buchung wird trotzdem durchgeführt — SAP-Feldname prüfen.")

        # ── 3. Pos.1 Buchungsschlüssel + Konto eintragen ─────────────────────
        session.findById("wnd[0]/usr/ctxtRF05A-NEWBS").text = "40"   # Soll/Debit
        session.findById("wnd[0]/usr/ctxtRF05A-NEWKO").text = gl_debit
        session.findById("wnd[0]").sendVKey(0)   # Enter → Positionsmaske 1
        _t.sleep(1.2)
        # Popup abfangen (BuKrs-Auswahl, Mehrfachanmeldung etc.)
        for _ in range(3):
            try:
                session.findById("wnd[1]")
                _handle_multiple_logon_popup(session)
                _t.sleep(0.5)
            except Exception:
                break

        # ── 4. Pos.1 Detail (Debit) ───────────────────────────────────────────
        session.findById("wnd[0]/usr/txtBSEG-WRBTR").text = amt_str
        if cost_center:
            try:
                session.findById("wnd[0]/usr/ctxtBSEG-KOSTL").text = cost_center
            except Exception:
                log.warning("FB01: KOSTL nicht setzbar (Feld nicht gefunden)")
        for _sfid in ["wnd[0]/usr/ctxtBSEG-SGTXT", "wnd[0]/usr/txtBSEG-SGTXT"]:
            try:
                session.findById(_sfid).text = item_text
                break
            except Exception:
                pass

        # ── 5. Pos.2 Buchungsschlüssel + Konto ───────────────────────────────
        session.findById("wnd[0]/usr/ctxtRF05A-NEWBS").text = "50"   # Haben/Credit
        session.findById("wnd[0]/usr/ctxtRF05A-NEWKO").text = gl_credit
        session.findById("wnd[0]").sendVKey(0)   # Enter → Positionsmaske 2
        _t.sleep(1.2)
        for _ in range(3):
            try:
                session.findById("wnd[1]")
                _handle_multiple_logon_popup(session)
                _t.sleep(0.5)
            except Exception:
                break

        # ── 6. Pos.2 Detail (Credit) ──────────────────────────────────────────
        # SAP füllt Betrag automatisch (Differenz); sicherheitshalber setzen
        try:
            session.findById("wnd[0]/usr/txtBSEG-WRBTR").text = amt_str
        except Exception:
            pass
        for _sfid in ["wnd[0]/usr/ctxtBSEG-SGTXT", "wnd[0]/usr/txtBSEG-SGTXT"]:
            try:
                session.findById(_sfid).text = item_text
                break
            except Exception:
                pass

        if dry_run:
            log.info("gui_fb01_ifrs16_interest: dry_run=True → kein Sichern.")
            return {"status": "ok", "dry_run": True,
                    "message": f"FB01 Felder gefüllt (dry_run, LDGRP={ldgrp_set})"}

        # ── 7. Sichern (F11 = tbar btn[11]) ──────────────────────────────────
        session.findById("wnd[0]/tbar[0]/btn[11]").press()
        _t.sleep(2.0)

        # Post-Sichern-Popups abarbeiten
        for _pi in range(4):
            _t.sleep(0.8)
            try:
                session.findById("wnd[1]")
                log.info("FB01 Post-Sichern Popup %d", _pi)
                try:
                    session.findById("wnd[1]/tbar[0]/btn[0]").press()
                except Exception:
                    session.findById("wnd[0]").sendVKey(0)
                _t.sleep(0.5)
            except Exception:
                break

        # ── 8. Statusleiste + Belegnummer ─────────────────────────────────────
        sap_msg = ""
        try:
            sap_msg = (session.findById("wnd[0]/sbar").text or "").strip()
        except Exception:
            pass
        log.info("gui_fb01_ifrs16_interest sbar: '%s'", sap_msg)

        # "Beleg 1234567890 wurde gebucht in Buchungskreis 0435"
        import re as _re2
        belnr = ""
        m = _re2.search(r"Beleg\s+(\d+)", sap_msg, _re2.IGNORECASE)
        if m:
            belnr = m.group(1)
        else:
            m = _re2.search(r"\b(\d{7,10})\b", sap_msg)
            if m:
                belnr = m.group(1)

        if belnr:
            log.info("gui_fb01_ifrs16_interest OK: Beleg=%s BuKrs=%s GJ=%s LDGRP_gesetzt=%s",
                     belnr, bukrs, gjahr, ldgrp_set)
            return {
                "status":  "ok",
                "BELNR":   belnr,
                "GJAHR":   gjahr,
                "BUKRS":   bukrs,
                "message": f"Beleg {belnr}/{gjahr} in BuKrs {bukrs} (Ledger {ldgrp})",
            }
        else:
            log.error("gui_fb01_ifrs16_interest FEHLER: sbar='%s'", sap_msg)
            return {"status": "error", "message": sap_msg or "FB01: Kein Beleg gebucht"}

    except Exception as exc:
        log.exception("gui_fb01_ifrs16_interest: unerwarteter Fehler")
        return {"status": "error", "message": str(exc)}
    finally:
        if existing_hidden:
            _show_session_window(session)
        if should_close:
            try:
                connection.closeSession(session.id)
            except Exception:
                pass


# ---------------------------------------------------------------------------
# BAPI IFRS16 INTEREST – BAPI_ACC_DOCUMENT_POST (ersetzt GUI-Handler)
# ACC_PRINCIPLE='IFRS' + LEDGER_GRP='0L' → nur IFRS-Ledger (0L)
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# G-268 (2026-12-01): IFRS16 - tatsaechlich gebuchte Miete aus SAP lesen
# ---------------------------------------------------------------------------
def bapi_ifrs16_rent_read(task: dict, payload: dict) -> dict:
    """Liest die in SAP gebuchten Mietbelege (Sachkonto, Default 670050) via
    RFC_READ_TABLE auf BSIS (Sachkonten-Einzelposten), damit das IFRS16-Cockpit
    Mieterhoehungen aus der tatsaechlich gebuchten Miete erkennen kann.

    Payload:
      bukrs      : Buchungskreis (Pflicht)
      gl         : Sachkonto(en), kommagetrennt, Default '670050'
                   (G-269: 670050 Leasing vehicles, 670000 Occupancy costs)
      date_from  : YYYY-MM-DD (Default: heute - 24 Monate)
      date_to    : YYYY-MM-DD (Default: heute)

    Rueckgabe: {"ok": True, "items": [{belnr,gjahr,buzei,budat,bldat,blart,shkzg,
               amount(+Soll/-Haben),waers,sgtxt,zuonr,lifnr,vendor}], "count": n}
    Die Neutralisierungsbuchungen des Cockpits (Soll 489001 / Haben 670050) sind
    Haben-Posten (shkzg='H') und koennen im Cockpit herausgefiltert werden.
    """
    from datetime import date as _date, datetime as _dt

    sap_auth  = payload.get("_sap_auth") or {}
    bukrs     = str(payload.get("bukrs", "")).strip()
    gl_list   = [g.strip().zfill(10) for g in str(payload.get("gl", "670050")).split(",") if g.strip()] or ["0000670050"]
    gl        = ",".join(g.lstrip("0") for g in gl_list)
    today     = _date.today()
    def _d(v, dflt):
        try:
            return _dt.strptime(str(v)[:10], "%Y-%m-%d").date()
        except Exception:
            return dflt
    d_from = _d(payload.get("date_from"), _date(today.year - 2, today.month, 1))
    d_to   = _d(payload.get("date_to"), today)
    if not bukrs:
        return {"ok": False, "message": "Buchungskreis fehlt"}

    fields = ["BUKRS", "HKONT", "GJAHR", "BELNR", "BUZEI", "BUDAT", "BLDAT", "BLART",
              "SHKZG", "WRBTR", "DMBTR", "WAERS", "SGTXT", "ZUONR"]
    conn = _rfc_connection_with_auth(sap_auth)
    try:
        rows = []
        for _gl in gl_list:
            opts = [
                {"TEXT": f"BUKRS = '{bukrs}' AND HKONT = '{_gl}'"},
                {"TEXT": f"AND BUDAT >= '{d_from.strftime('%Y%m%d')}'"},
                {"TEXT": f"AND BUDAT <= '{d_to.strftime('%Y%m%d')}'"},
            ]
            try:
                rows += _rfc_read_all(conn, "BSIS", fields, opts, page_size=5000, max_total=50000)
            except Exception as exc:
                log.info("IFRS16 RENT READ: BSIS %s leer/nicht lesbar (%s)", _gl, exc)
            # Bereits ausgeglichene Posten (falls Konto OP-gefuehrt ist) zusaetzlich aus BSAS
            try:
                rows += _rfc_read_all(conn, "BSAS", fields, opts, page_size=5000, max_total=50000)
            except Exception as exc:
                log.info("IFRS16 RENT READ: BSAS %s nicht lesbar/leer (%s)", _gl, exc)

        # Lieferant je Beleg (Kreditorenzeile KOART='K' in BSEG) - optional
        vendor_by_doc: dict = {}
        docs = sorted({(r.get("BELNR", ""), r.get("GJAHR", "")) for r in rows})
        try:
            for i in range(0, len(docs), 20):
                chunk = docs[i:i+20]
                o = [{"TEXT": f"BUKRS = '{bukrs}' AND KOART = 'K' AND ("}]
                for j, (b, g) in enumerate(chunk):
                    o.append({"TEXT": f"{'OR ' if j else ''}( BELNR = '{b}' AND GJAHR = '{g}' )"})
                o.append({"TEXT": ")"})
                for v in _rfc_read(conn, "BSEG", ["BELNR", "GJAHR", "LIFNR"], o, maxrows=500):
                    vendor_by_doc[(v.get("BELNR", ""), v.get("GJAHR", ""))] = v.get("LIFNR", "").lstrip("0")
            names: dict = {}
            lifnrs = sorted({x for x in vendor_by_doc.values() if x})
            for i in range(0, len(lifnrs), 20):
                o = []
                for j, l in enumerate(lifnrs[i:i+20]):
                    o.append({"TEXT": f"{'OR ' if j else ''}LIFNR = '{l.zfill(10) if l.isdigit() else l}'"})
                for v in _rfc_read(conn, "LFA1", ["LIFNR", "NAME1"], o, maxrows=100):
                    names[v.get("LIFNR", "").lstrip("0")] = v.get("NAME1", "")
        except Exception as exc:
            log.warning("IFRS16 RENT READ: Lieferanten nicht ermittelbar (%s)", exc)
            names = {}
    finally:
        try:
            conn.close()
        except Exception:
            pass

    items = []
    seen = set()
    for r in rows:
        key = (r.get("BELNR"), r.get("GJAHR"), r.get("BUZEI"))
        if key in seen:
            continue
        seen.add(key)
        def _amt(v):
            try:
                v = str(v).strip()
                neg = v.endswith("-")
                f = float(v.rstrip("-").replace(",", "") or 0)
                return -f if neg else f
            except Exception:
                return 0.0
        wrbtr = _amt(r.get("WRBTR"))
        sign  = 1 if r.get("SHKZG") == "S" else -1
        def _iso(x):
            x = str(x or "")
            return f"{x[0:4]}-{x[4:6]}-{x[6:8]}" if len(x) >= 8 and x[:8].isdigit() else x
        lif = vendor_by_doc.get((r.get("BELNR", ""), r.get("GJAHR", "")), "")
        items.append({
            "belnr": r.get("BELNR", ""), "gjahr": r.get("GJAHR", ""), "buzei": r.get("BUZEI", ""),
            "hkont": str(r.get("HKONT", "")).lstrip("0"),
            "budat": _iso(r.get("BUDAT")), "bldat": _iso(r.get("BLDAT")), "blart": r.get("BLART", ""),
            "shkzg": r.get("SHKZG", ""), "amount": round(sign * abs(wrbtr), 2),
            "waers": r.get("WAERS", ""), "sgtxt": r.get("SGTXT", ""), "zuonr": r.get("ZUONR", ""),
            "lifnr": lif, "vendor": names.get(lif, ""),
        })
    items.sort(key=lambda x: (x["budat"], x["belnr"]))
    log.info("IFRS16 RENT READ %s/%s %s..%s: %d Posten", bukrs, gl, d_from, d_to, len(items))
    return {"ok": True, "items": items, "count": len(items), "gl": gl, "bukrs": bukrs}


def bapi_ifrs16_interest(task: dict, payload: dict) -> dict:
    """IFRS16 GL-Buchung (Zins/Neutralisierung/Korrektur) via BAPI_ACC_DOCUMENT_POST.

    Ersetzt gui_fb01_ifrs16_interest vollständig.
    DOCUMENTHEADER.LEDGER_GRP='0L' + ACC_PRINCIPLE='IFRS' → Buchung ausschließlich
    im IFRS-Ledger. Ohne ACC_PRINCIPLE würde BAPI_ACC_DOCUMENT_POST in BEIDE Ledger
    (lokal + IFRS) buchen.

    Payload-Schlüssel (identisch zu gui_fb01_ifrs16_interest):
      bukrs, amount, currency, period_date,
      gl_debit, gl_credit, cost_center,
      contract_name, period, ldgrp, dry_run
    """
    from datetime import datetime as _dt

    sap_auth      = payload.get("_sap_auth") or payload.get("_sap_conn") or {}
    bukrs         = str(payload.get("bukrs", "0435")).strip()
    amount        = float(payload.get("amount", 0))
    currency      = str(payload.get("currency", "EUR")).strip()
    period_date   = str(payload.get("period_date", "")).strip()
    gl_debit      = str(payload.get("gl_debit", "756000")).strip().zfill(10)
    gl_credit     = str(payload.get("gl_credit", "489001")).strip().zfill(10)
    cost_center   = str(payload.get("cost_center", "")).strip()
    contract_name = str(payload.get("contract_name", "")).strip()
    period        = str(payload.get("period", "")).strip()
    ldgrp         = str(payload.get("ldgrp", "IFRS")).strip()  # 'IFRS' = IFRS-Ledger-Gruppe in SEP
    dry_run       = bool(payload.get("dry_run", False))

    try:
        d_date   = _dt.strptime(period_date[:10], "%Y-%m-%d")
        sap_date = d_date.strftime("%Y%m%d")   # BAPI-Format: YYYYMMDD
        gjahr    = str(d_date.year)
    except Exception:
        sap_date = period_date.replace("-", "")[:8]
        gjahr    = period_date[:4] if len(period_date) >= 4 else ""

    item_text  = f"IFRS16 Zinsen P{period} {contract_name}"[:50]
    header_txt = item_text[:25]

    # G-7: USERNAME Pflichtfeld
    sap_username = (
        (sap_auth or {}).get("sap_username")
        or (sap_auth or {}).get("user")
        or ""
    ).upper()

    log.info("BAPI IFRS16 Zins: BuKrs=%s %.4f %s Dr=%s Cr=%s KST=%s ACC_PRINCIPLE=IFRS%s",
             bukrs, amount, currency, gl_debit, gl_credit,
             cost_center or "—", " [DRY]" if dry_run else "")

    # ── DOCUMENTHEADER ─────────────────────────────────────────────────────
    # LEDGER_GRP='IFRS'    → Buchung NUR im IFRS-Ledger (Ledger-Gruppe in SEP heißt 'IFRS')
    # ACC_PRINCIPLE='IFRS' → zusätzlich nötig damit BAPI nicht beide Ledger belastet
    doc_header = {
        "BUS_ACT":       "RFBU",       # Geschäftsprozess = Finanzbuchhaltung (Pflichtfeld)
        "COMP_CODE":     bukrs,
        "DOC_TYPE":      "SA",
        "DOC_DATE":      sap_date,
        "PSTNG_DATE":    sap_date,
        # CURRENCY + LEDGER_GRP: existieren NICHT in BAPIACHE09 auf SEP → RFC_INVALID_PARAMETER.
        # Bestätigt 2026-08-21: "field 'LEDGER_GRP' not found".
        # Currency kommt nur über CURRENCYAMOUNT; Ledger-Steuerung via ACC_PRINCIPLE.
        "HEADER_TXT":    header_txt,
        "USERNAME":      sap_username,
        # KEIN LEDGER_GRP → existiert nicht in BAPIACHE09 auf SEP (RFC_INVALID_PARAMETER)
        "ACC_PRINCIPLE": "IFRS",       # Buchungsprinzip IFRS → nur IFRS-Ledger (SAP bestätigt: Feld vorhanden)
    }

    # ── ACCOUNTGL: Soll (Debit) / Haben (Credit) ───────────────────────────
    # Diese Funktion bedient sowohl Zinsbuchung als auch Neutralisierung
    # (siehe Dispatch-Tabelle: FB01_IFRS16_INTEREST und FB01_IFRS16_REPAYMENT
    # zeigen beide hierher). Die beiden Buchungsarten haben seit der
    # Soll/Haben-Korrektur (2026) UNTERSCHIEDLICHE CO-relevante Seiten:
    #   Zinsen:          Dr 756xxx (GuV, KST-pflichtig) / Cr 489xxx (Bilanz, kein CO)
    #   Neutralisierung: Dr 489xxx (Bilanz, kein CO)     / Cr 670xxx (GuV, KST-pflichtig)
    # COSTCENTER darf daher NICHT pauschal auf die Debit-Position gelegt
    # werden (das lag vor diesem Fix bei Neutralisierung auf 489001 und
    # führte zu SAP-Fehler [KI/235] "Account 670050 requires an assignment
    # to a CO object", weil 670050 dadurch ohne COSTCENTER blieb).
    # Stattdessen: COSTCENTER auf die Position, deren Konto tatsächlich
    # CO-pflichtig ist – unabhängig davon, ob es Soll oder Haben ist.
    #
    # G-10 (2026-10-06): eine feste Konten-Allowlist (vormals CO_ACCOUNTS =
    # {670050, 756000}) erfasst nur die Standardkonten. Verträge können aber
    # abweichende Konten hinterlegt haben (z.B. Vertrag "Gebäude": 489100 statt
    # 489001, 670000 statt 670050) — mit der Allowlist blieb 670000 dann ohne
    # COSTCENTER und SAP lehnte mit [KI/235] ab. Da jede Buchung dieser Funktion
    # IMMER aus genau einer Leasingverbindlichkeit (Bilanzkonto, Kontenkreis
    # 489xxx) und einem GuV-Gegenkonto (Zinsaufwand 756xxx oder Neutralisierungs-
    # Gegenkonto, z.B. 670xxx) besteht, wird die CO-Pflicht jetzt generisch über
    # den Kontenkreis bestimmt statt über eine feste Kontoliste: 489xxx ist nie
    # CO-pflichtig, jedes andere Konto in dieser Buchung ist es immer.
    def _is_bilanzkonto(gl: str) -> bool:
        return gl.strip().lstrip("0").startswith("489")

    gl_debit_pos: dict = {
        "ITEMNO_ACC": "0000000001",
        "GL_ACCOUNT": gl_debit,        # G-9: zfill(10) bereits oben
        "COMP_CODE":  bukrs,
        "ITEM_TEXT":  item_text,
    }
    if cost_center and not _is_bilanzkonto(gl_debit):
        gl_debit_pos["COSTCENTER"] = cost_center

    # ── ACCOUNTGL: Haben (Credit) ──────────────────────────────────────────
    gl_credit_pos: dict = {
        "ITEMNO_ACC": "0000000002",
        "GL_ACCOUNT": gl_credit,       # G-9: zfill(10) bereits oben
        "COMP_CODE":  bukrs,
        "ITEM_TEXT":  item_text,
    }
    if cost_center and not _is_bilanzkonto(gl_credit):
        gl_credit_pos["COSTCENTER"] = cost_center

    # ── CURRENCYAMOUNT: Währung NUR hier, nicht in DOCUMENTHEADER ──────────
    curr_amount = [
        {"ITEMNO_ACC": "0000000001", "CURRENCY": currency,
         "AMT_DOCCUR": float(amount),  "CURR_TYPE": "00"},
        {"ITEMNO_ACC": "0000000002", "CURRENCY": currency,
         "AMT_DOCCUR": float(-amount), "CURR_TYPE": "00"},
    ]

    if dry_run:
        log.info("bapi_ifrs16_interest: dry_run=True → kein POST.")
        return {
            "status":         "ok",
            "dry_run":        True,
            "DOCUMENTHEADER": doc_header,
            "ACCOUNTGL":      [gl_debit_pos, gl_credit_pos],
            "CURRENCYAMOUNT": curr_amount,
        }

    # ── BAPI-Aufruf via bapi_acc_document_post ─────────────────────────────
    # Nutzt vorhandene Infrastruktur: RFCPING-Fallback, CHECK, POST, COMMIT,
    # OBJ_KEY-Parsing, decimal-Bug-Handling.
    bapi_payload = {
        "_sap_auth":      sap_auth,
        "DOCUMENTHEADER": doc_header,
        "ACCOUNTGL":      [gl_debit_pos, gl_credit_pos],
        "CURRENCYAMOUNT": curr_amount,
    }
    try:
        result = bapi_acc_document_post(task, bapi_payload)
        if isinstance(result, str):
            import json as _j
            result = _j.loads(result)
        doc_nr = str(result.get("doc_number") or result.get("BELNR") or "")
        log.info("bapi_ifrs16_interest OK: Beleg=%s BuKrs=%s GJ=%s", doc_nr, bukrs, gjahr)
        return {
            "status":     "ok",
            "doc_number": doc_nr,    # _sapPost liest res.doc_number
            "BELNR":      doc_nr,    # Kompatibilität zu GUI-Handler
            "GJAHR":      gjahr,
            "BUKRS":      bukrs,
            "obj_key":    result.get("obj_key", ""),
            "message":    f"Beleg {doc_nr}/{gjahr} in BuKrs {bukrs} (IFRS-Ledger {ldgrp})",
        }
    except Exception as exc:
        log.exception("bapi_ifrs16_interest: BAPI-Fehler")
        return {"status": "error", "message": str(exc)}


# ---------------------------------------------------------------------------
# FB01 IFRS16 DEBUG – Schritt-für-Schritt-Diagnose
# ---------------------------------------------------------------------------
def gui_fb01_ifrs16_debug(task: dict, payload: dict) -> dict:
    """Debug-Handler für gui_fb01_ifrs16_initial.

    Führt die FB01-Buchung Schritt für Schritt aus und liest nach jedem
    Schritt den Screen-Zustand (Statusleiste, Fenstertitel, Feldwerte,
    Popup-Info). Mit max_step=N kann der Ablauf nach N Schritten gestoppt
    werden um zu sehen, auf welchem Screen SAP sich befindet.

    Payload-Parameter (zusätzlich zu den normalen FB01-Feldern):
      max_step  : int  — bis zu welchem Schritt ausführen (default: 99)
      dry_run   : bool — wenn True, wird Schritt 11 (Sichern) übersprungen

    Rückgabe: { ok, steps: [{nr, name, ok, sbar, title, fields, popup, error}], ... }
    """
    import time as _t
    import re as _re
    from datetime import datetime as _dt

    sap_auth      = payload.get("_sap_auth") or {}
    bukrs         = str(payload.get("bukrs", "0435")).strip()
    currency      = str(payload.get("currency", "EUR")).strip()
    period_date   = str(payload.get("period_date", "")).strip()
    amount        = float(payload.get("amount", 0))
    gl_credit     = str(payload.get("gl_credit", "489001")).strip()
    sap_asset     = str(payload.get("sap_asset", "")).strip()
    sap_asset_sub = str(payload.get("sap_asset_sub", "0")).strip().zfill(4)
    contract_name = str(payload.get("contract_name", "")).strip()
    profit_center = str(payload.get("profit_center", "")).strip()
    max_step      = int(payload.get("max_step", 99))
    dry_run       = bool(payload.get("dry_run", True))   # Standard: kein Sichern

    try:
        d     = _dt.strptime(period_date[:10], "%Y-%m-%d")
        bldat = d.strftime("%d.%m.%Y")
        monat = str(d.month).zfill(2)
    except Exception:
        bldat = period_date
        monat = ""

    amt_str   = f"{amount:.2f}".replace(".", ",")
    item_text = f"IFRS16 ROU Zugang {contract_name}"[:50]

    steps      = []
    step_nr    = 0
    aborted    = False

    def _snap(session):
        """Liest aktuellen Screen-Zustand – alle wichtigen Felder + Popup."""
        info = {}
        # Statusleiste
        try:
            info["sbar"] = (session.findById("wnd[0]/sbar").text or "").strip()
        except Exception:
            pass
        # Fenstertitel
        try:
            info["title"] = (session.findById("wnd[0]").text or "").strip()
        except Exception:
            pass
        # Tbar OK-Code (aktueller TCode / Befehl)
        try:
            info["okcd"] = (session.findById("wnd[0]/tbar[0]/okcd").text or "").strip()
        except Exception:
            pass
        # Popup wnd[1]?
        try:
            p = session.findById("wnd[1]")
            info["popup_title"] = (p.text or "").strip()
            try:
                info["popup_text"] = " | ".join(
                    (session.findById(f"wnd[1]/usr/txtMESSTXT{i}").text or "").strip()
                    for i in range(1, 5)
                    if session.findById(f"wnd[1]/usr/txtMESSTXT{i}", False)
                )
            except Exception:
                pass
        except Exception:
            pass
        # Häufige Felder: welche existieren gerade?
        probe_fields = {
            "BLDAT":  "wnd[0]/usr/ctxtBKPF-BLDAT",
            "NEWBS":  "wnd[0]/usr/ctxtRF05A-NEWBS",
            "NEWKO":  "wnd[0]/usr/ctxtRF05A-NEWKO",
            "NEWBW":  "wnd[0]/usr/ctxtRF05A-NEWBW",
            "WRBTR":  "wnd[0]/usr/txtBSEG-WRBTR",
            "SGTXT":  "wnd[0]/usr/ctxtBSEG-SGTXT",
            "ANLN1":  "wnd[0]/usr/ctxtBSEG-ANLN1",
            "ANLN2":  "wnd[0]/usr/ctxtBSEG-ANLN2",
            "ANBWA":  "wnd[0]/usr/ctxtBSEG-ANBWA",
            "HKONT":  "wnd[0]/usr/ctxtBSEG-HKONT",
            "XBLNR":  "wnd[0]/usr/txtBKPF-XBLNR",
        }
        found_fields = {}
        for label, fid in probe_fields.items():
            try:
                v = session.findById(fid).text
                found_fields[label] = v
            except Exception:
                pass
        info["fields"] = found_fields
        return info

    def do_step(name, fn):
        nonlocal step_nr, aborted
        step_nr += 1
        if step_nr > max_step or aborted:
            steps.append({"nr": step_nr, "name": name, "skipped": True})
            return True
        log.info("FB01-DEBUG Schritt %d: %s", step_nr, name)
        try:
            fn()
            _t.sleep(0.5)
            snap = _snap(session)
            steps.append({"nr": step_nr, "name": name, "ok": True, **snap})
            return True
        except Exception as ex:
            snap = {}
            try:
                snap = _snap(session)
            except Exception:
                pass
            log.error("FB01-DEBUG Schritt %d '%s' fehlgeschlagen: %s", step_nr, name, ex)
            steps.append({"nr": step_nr, "name": name, "ok": False, "error": str(ex), **snap})
            aborted = True
            return False

    connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
    existing_hidden = False
    try:
        _hide_session_window(session)
        existing_hidden = True

        # Ggf. Mehrfachanmeldungs-Popup schließen
        for _ in range(5):
            try:
                session.findById("wnd[1]")
                _handle_multiple_logon_popup(session)
                _t.sleep(0.8)
            except Exception:
                break

        # ── SCHRITT 1: FB01 aufrufen ──────────────────────────────────────────
        def _s1():
            session.findById("wnd[0]").maximize()
            session.findById("wnd[0]/tbar[0]/okcd").text = "/nFB01"
            session.findById("wnd[0]").sendVKey(0)
            _t.sleep(1.5)
        do_step("S1: /nFB01 aufrufen", _s1)

        # ── SCHRITT 2: Belegkopf füllen ──────────────────────────────────────
        def _s2():
            try:
                session.findById("wnd[0]/usr/ctxtBKPF-BUKRS").text = bukrs
            except Exception:
                pass
            session.findById("wnd[0]/usr/ctxtBKPF-BLDAT").text = bldat
            session.findById("wnd[0]/usr/ctxtBKPF-BUDAT").text = bldat
            try:
                session.findById("wnd[0]/usr/txtBKPF-MONAT").text = monat
            except Exception:
                pass
            try:
                session.findById("wnd[0]/usr/txtBKPF-WAERS").text = currency
            except Exception:
                pass
            session.findById("wnd[0]/usr/txtBKPF-XBLNR").text = sap_asset[:16]
        do_step("S2: Belegkopf (Datum, Währung, Referenz)", _s2)

        # ── SCHRITT 2b: Kopfzeile committen (Enter) ───────────────────────────
        def _s2b():
            session.findById("wnd[0]").sendVKey(0)
            _t.sleep(0.8)
            for _ in range(3):
                try:
                    session.findById("wnd[1]")
                    _handle_multiple_logon_popup(session)
                    _t.sleep(0.6)
                except Exception:
                    break
        do_step("S2b: Enter nach Kopffeldern (BLDAT/BUKRS/WAERS committen)", _s2b)

        # ── SCHRITT 3: BS+Konto+Buchungsart eintragen ─────────────────────────
        def _s3():
            session.findById("wnd[0]/usr/ctxtRF05A-NEWBS").text = "75"
            session.findById("wnd[0]/usr/ctxtRF05A-NEWKO").text = sap_asset
            session.findById("wnd[0]/usr/ctxtRF05A-NEWBW").text = "120"
            session.findById("wnd[0]/usr/ctxtRF05A-NEWBW").setFocus()
            _t.sleep(0.3)
        do_step("S3: BS=75 / Konto / NEWBW=120 eintragen (noch kein Enter)", _s3)

        # ── SCHRITT 4: Enter → Pos.1-Detail ──────────────────────────────────
        def _s4():
            session.findById("wnd[0]").sendVKey(0)
            _t.sleep(1.2)
            for _ in range(3):
                try:
                    session.findById("wnd[1]")
                    _handle_multiple_logon_popup(session)
                    _t.sleep(0.6)
                except Exception:
                    break
        do_step("S4: Enter → Pos.1-Detail (Anlage)", _s4)

        # ── SCHRITT 5: Popup behandeln falls vorhanden, 2. Enter ──────────────
        def _s5():
            try:
                session.findById("wnd[1]")
                # Popup vorhanden – Enter drücken
                log.info("FB01-DEBUG S5: wnd[1] Popup erkannt → Enter")
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(0.8)
            except Exception:
                pass  # kein Popup
        do_step("S5: Popup prüfen / 2. Enter (falls Popup)", _s5)

        # ── SCHRITT 6: 3. Enter (extra, falls Screen noch Header) ─────────────
        def _s6():
            try:
                session.findById("wnd[1]")
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(0.8)
            except Exception:
                pass
            # Probe: ist WRBTR schon da?
            try:
                _ = session.findById("wnd[0]/usr/txtBSEG-WRBTR")
                log.info("FB01-DEBUG S6: txtBSEG-WRBTR gefunden ✓")
            except Exception:
                log.warning("FB01-DEBUG S6: txtBSEG-WRBTR NICHT gefunden – Screen prüfen")
        do_step("S6: Probe WRBTR / Screen-Check", _s6)

        # ── SCHRITT 7: Pos.1 Betrag setzen ───────────────────────────────────
        def _s7():
            session.findById("wnd[0]/usr/txtBSEG-WRBTR").text = amt_str
        do_step(f"S7: WRBTR={amt_str} setzen", _s7)

        # ── SCHRITT 8: Pos.1 Felder (Menge, Zuordnung, Text) ─────────────────
        def _s8():
            try:
                session.findById("wnd[0]/usr/txtBSEG-MENGE").text = "1"
            except Exception:
                pass
            try:
                session.findById("wnd[0]/usr/txtBSEG-ZUONR").text = sap_asset[:18]
            except Exception:
                pass
            session.findById("wnd[0]/usr/ctxtBSEG-SGTXT").text = item_text
        do_step("S8: Pos.1 Menge / Zuordnung / Text", _s8)

        # ── SCHRITT 9: BS=40 / Konto 489001 + Enter ──────────────────────────
        def _s9():
            session.findById("wnd[0]/usr/ctxtRF05A-NEWBS").text = "40"
            session.findById("wnd[0]/usr/ctxtRF05A-NEWKO").text = gl_credit
            session.findById("wnd[0]/usr/ctxtRF05A-NEWKO").setFocus()
            session.findById("wnd[0]").sendVKey(0)
            _t.sleep(1.0)
            # ggf. Popup
            try:
                session.findById("wnd[1]")
                session.findById("wnd[0]").sendVKey(0)
                _t.sleep(0.6)
            except Exception:
                pass
        do_step("S9: BS=40 / Konto=489001 + Enter → Pos.2-Detail", _s9)

        # ── SCHRITT 10: Pos.2 Betrag + Text ──────────────────────────────────
        def _s10():
            session.findById("wnd[0]/usr/txtBSEG-WRBTR").text = amt_str
            try:
                session.findById("wnd[0]/usr/txtBSEG-ZUONR").text = sap_asset[:18]
            except Exception:
                pass
            session.findById("wnd[0]/usr/ctxtBSEG-SGTXT").text = item_text
            if profit_center:
                try:
                    session.findById(
                        "wnd[0]/usr/subBLOCK:SAPLKACB:1016/ctxtCOBL-PRCTR"
                    ).text = profit_center
                except Exception:
                    log.warning("FB01-DEBUG S10: Profitcenter nicht setzbar")
        do_step("S10: Pos.2 WRBTR / Zuordnung / Text", _s10)

        # ── SCHRITT 11: Prüfen + Sichern ─────────────────────────────────────
        def _s11():
            if dry_run:
                log.info("FB01-DEBUG S11: dry_run=True → Sichern übersprungen")
                return
            session.findById("wnd[0]/tbar[0]/btn[11]").press()
            _t.sleep(1.5)
            try:
                session.findById("wnd[0]/tbar[0]/btn[15]").press()
                _t.sleep(0.8)
            except Exception:
                pass
            for _ in range(4):
                try:
                    session.findById("wnd[1]")
                    session.findById("wnd[0]").sendVKey(0)
                    _t.sleep(0.5)
                except Exception:
                    break
        do_step("S11: Sichern (tbar btn[11])" + (" [ÜBERSPRUNGEN dry_run]" if dry_run else ""), _s11)

        # ── SCHRITT 12: Ergebnis lesen ────────────────────────────────────────
        belnr = ""
        sap_msg = ""
        def _s12():
            nonlocal belnr, sap_msg
            sap_msg = (session.findById("wnd[0]/sbar").text or "").strip()
            m = _re.search(r"Beleg\s+(\d+)", sap_msg)
            belnr = m.group(1) if m else ""
            log.info("FB01-DEBUG S12: sbar='%s' belnr='%s'", sap_msg, belnr)
        do_step("S12: Statuszeile / Belegnummer lesen", _s12)

        return {
            "ok":      not aborted,
            "aborted": aborted,
            "dry_run": dry_run,
            "belnr":   belnr if not dry_run else "",
            "sap_msg": sap_msg,
            "steps":   steps,
            "stopped_at": step_nr if aborted else None,
        }

    except Exception as exc:
        log.exception("gui_fb01_ifrs16_debug: unerwarteter Fehler")
        return {"ok": False, "error": str(exc), "steps": steps}
    finally:
        if existing_hidden:
            _show_session_window(session)
        if should_close:
            try:
                connection.closeSession(session.id)
            except Exception:
                pass


# ---------------------------------------------------------------------------
# RFC Interface-Diagnose
# ---------------------------------------------------------------------------
def rfc_get_function_interface(task: dict, payload: dict) -> dict:
    """Gibt die Interface-Parameter eines SAP-Funktionsbausteins zurück.
    Nützlich zur Diagnose, wenn Standard-Parameternamen nicht passen.
    payload: { _sap_auth: {...}, FUNCNAME: 'FI_DOCUMENT_REVERSE' }
    """
    sap_auth = payload.get("_sap_auth") or {}
    funcname = str(payload.get("FUNCNAME", "")).strip()
    if not funcname:
        raise ValueError("FUNCNAME fehlt")

    # Service-Account verwenden (kein RFCPING-Problem)
    conn = _rfc_connection_service_account(sap_auth)
    try:
        iface = conn.call("RFC_GET_FUNCTION_INTERFACE", FUNCNAME=funcname)
        params = [
            {
                "name":    p.get("PARAMETER", ""),
                "typ":     p.get("TYP", ""),      # I=Import E=Export T=Table C=Changing
                "exid":    p.get("EXID", ""),
                "tabname": p.get("TABNAME", ""),
            }
            for p in (iface.get("PARAMS") or [])
        ]
        log.info("RFC_GET_FUNCTION_INTERFACE %s: %d Parameter", funcname, len(params))
        return {"funcname": funcname, "params": params}
    finally:
        conn.close()



# =============================================================================
# INDIA EXPORT INVOICE – SAP-Lesen + Excel-Generator
# =============================================================================

def _fmt_xls_date(s: str) -> str:
    """YYYY-MM-DD oder YYYYMMDD → DD.MM.YYYY; sonst unverändert."""
    s = str(s or "").strip()
    if len(s) == 10 and s[4] == '-':
        return f"{s[8:]}.{s[5:7]}.{s[:4]}"
    if len(s) == 8 and s.isdigit():
        return f"{s[6:8]}.{s[4:6]}.{s[:4]}"
    return s


def _india_export_excel_bytes(data: dict) -> bytes:
    """Erzeugt 3-Sheet Excel (INVOICE / PL / EVD) als Bytes."""
    import io as _io
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    YELLOW = PatternFill("solid", fgColor="FFFF00")
    _all_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"),  bottom=Side(style="thin")
    )

    def _c(ws, row, col, value, bold=False, sz=10, align="left",
           fill=None, border=None, italic=False, numfmt=None):
        c = ws.cell(row=row, column=col, value=value)
        c.font      = Font(name="Calibri", bold=bold, size=sz, italic=italic)
        c.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
        if fill:   c.fill   = fill
        if border: c.border = border
        if numfmt: c.number_format = numfmt
        return c

    def _mg(ws, r1, c1, r2, c2):
        ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)

    # ── USD in Worten ──────────────────────────────────────────────────────────
    _ones = ["","one","two","three","four","five","six","seven","eight","nine",
             "ten","eleven","twelve","thirteen","fourteen","fifteen","sixteen",
             "seventeen","eighteen","nineteen"]
    _tens = ["","","twenty","thirty","forty","fifty","sixty","seventy","eighty","ninety"]
    def _n2w(n):
        if n < 0:    return "minus " + _n2w(-n)
        if n == 0:   return "zero"
        if n < 20:   return _ones[n]
        if n < 100:  return _tens[n//10]+("" if n%10==0 else " "+_ones[n%10])
        if n < 1000: return _ones[n//100]+" hundred"+("" if n%100==0 else " and "+_n2w(n%100))
        if n < 1_000_000: return _n2w(n//1000)+" thousand"+("" if n%1000==0 else " "+_n2w(n%1000))
        return _n2w(n//1_000_000)+" million"+("" if n%1_000_000==0 else " "+_n2w(n%1_000_000))
    def usd_words(amt):
        d = int(amt); c = round((amt - d)*100)
        parts = []
        if d: parts.append(_n2w(d)+" dollar"+("s" if d!=1 else ""))
        if c: parts.append(_n2w(c)+" cent"+("s"  if c!=1 else ""))
        return (" and ".join(parts)).capitalize()+" only"

    # ── INVOICE Sheet ──────────────────────────────────────────────────────────
    def build_invoice(ws):
        for col, w in enumerate([18,5,12,28,22,18,14,14], 1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w

        r = 1
        _mg(ws,r,1,r,8); _c(ws,r,1,"CUSTOM INVOICE",bold=True,sz=13,align="center")
        ws.row_dimensions[r].height = 22; r += 1
        _mg(ws,r,1,r,8)
        _c(ws,r,1,'"SUPPLY MEANT FOR EXPORT UNDER LETTER OF UNDERTAKING WITHOUT PAYMENT OF IGST".',
           sz=9,align="center",italic=True)
        ws.row_dimensions[r].height = 14; r += 1

        # Exporter block
        _mg(ws,r,1,r+5,3)
        _c(ws,r,1,"Exporter :\nCATENSYS INDIA PVT LTD\nGate No- 431\n"
           "RMK Industrial Park I ,Badhalawadi Pune\nMAHARASHTRA - 410507 | India",sz=9)
        _c(ws,r,5,"Invoice No & Date:",bold=True,sz=9)
        _inv_dt_fmt = _fmt_xls_date(data.get("invoice_date",""))
        _c(ws,r,6,f"{data['invoice_no']}  {_inv_dt_fmt}",sz=9)
        _c(ws,r,7,"Exporter ref:",bold=True,sz=9); _c(ws,r,8,"AAJCC9420G",sz=9)
        _c(ws,r+1,5,"Buyer Order No. & Date",bold=True,sz=9)
        _c(ws,r+1,6,data.get("po_number",""),sz=9)
        _c(ws,r+2,5,f"Delivery Number - {data.get('delivery_no','')}",sz=9)
        _c(ws,r+3,5,f"LUT ARN {data.get('lut_arn','')}",sz=9)
        for dr in range(6): ws.row_dimensions[r+dr].height = 14
        r += 6

        _c(ws,r,1,"Delivery Address & Notify Party",bold=True,sz=9)
        _mg(ws,r,1,r,3); _c(ws,r,5,"Buyer",bold=True,sz=9); r += 1
        for line in [data.get("buyer_name",""),data.get("buyer_addr1",""),
                     data.get("buyer_addr2",""),data.get("buyer_country",""),"STATE CODE-13"]:
            _mg(ws,r,1,r,3); _c(ws,r,1,line,sz=9)
            _mg(ws,r,5,r,8); _c(ws,r,5,line,sz=9)
            ws.row_dimensions[r].height = 13; r += 1

        ship = [("Pre-carriage by","ROAD","Place of Receipt Pre-carrier","MUMBAI AIR PORT"),
                ("Vessel/Flight No","BY AIR","Port of Loading","MUMBAI AIR PORT"),
                ("Port of Discharge",data.get("port_of_discharge",""),
                 "Final Destination",data.get("final_destination",""))]
        for l1,v1,l2,v2 in ship:
            _c(ws,r,1,l1,bold=True,sz=9); _c(ws,r,3,l2,bold=True,sz=9)
            if l1=="Pre-carriage by":
                _c(ws,r,5,"Country of origin of Goods.",bold=True,sz=9)
                _c(ws,r,7,"Country of Final Destination",bold=True,sz=9)
            ws.row_dimensions[r].height = 13; r += 1
            _c(ws,r,1,v1,sz=9); _c(ws,r,3,v2,sz=9)
            if l1=="Pre-carriage by":
                _c(ws,r,5,"PUNE, MAHARASHTRA, INDIA",sz=9)
                _c(ws,r,7,data.get("final_destination","JAPAN"),sz=9)
            elif l1=="Vessel/Flight No":
                _c(ws,r,5,"PAN NO. AAJCC9420G",sz=9)
                _c(ws,r,7,f"Delivery Terms  {data.get('delivery_terms','FCA PUNE')}",sz=9)
            ws.row_dimensions[r].height = 13; r += 1
        _c(ws,r,5,"GST NO. 27AAJCC9420G1ZL",sz=9); ws.row_dimensions[r].height=13; r+=1
        _c(ws,r,5,f"Payment Terms  {data.get('payment_terms','')}",sz=9)
        _c(ws,r,6,"leonardlogistics Pvt Ltd",sz=9); ws.row_dimensions[r].height=13; r+=1

        # Table header
        for col,txt in [(1,"Mark & Nos / Container No."),(3,"No & Kind of pkgs"),
                        (4,"Description of Goods"),(6,"Quantity NOS."),(7,"Unit Price USD"),(8,"Amount USD")]:
            _c(ws,r,col,txt,bold=True,sz=9,align="center",border=_all_border)
        ws.row_dimensions[r].height = 18; r += 1

        _c(ws,r,1,data.get("case_ref","CASE NO - 01 TO 08"),sz=9); ws.row_dimensions[r].height=13; r+=1
        _c(ws,r,3,"TOTAL NO OF",sz=9); ws.row_dimensions[r].height=13; r+=1
        _c(ws,r,3,f"CASES - {data.get('total_cases',8)}",sz=9)
        _c(ws,r,4,data.get("goods_desc","AUTOMOTIVE PARTS A"),bold=True,sz=9)
        ws.row_dimensions[r].height=13; r+=1

        total_qty=0; total_usd=0
        exc = float(data.get("exchange_rate",1) or 1)
        for item in data.get("items",[]):
            qty=item.get("qty",0); up=item.get("unit_price",0); amt=qty*up
            total_qty+=qty; total_usd+=amt
            _c(ws,r,3,"1",sz=9); _c(ws,r,4,item.get("description",""),sz=9)
            _c(ws,r,6,qty,sz=9,align="right",numfmt="#,##0")
            _c(ws,r,7,up, sz=9,align="right",numfmt="#,##0.0000")
            _c(ws,r,8,amt,sz=9,align="right",numfmt="#,##0.00")
            ws.row_dimensions[r].height=13; r+=1
            for extra in item.get("extra_nos",[]):
                _c(ws,r,4,extra,sz=9); ws.row_dimensions[r].height=13; r+=1
            _c(ws,r,4,"HSN CODE",bold=True,sz=9); ws.row_dimensions[r].height=13; r+=1
            _c(ws,r,4,item.get("hsn_code","87089900"),sz=9); ws.row_dimensions[r].height=13; r+=1

        total_inr = round(total_usd*exc,2)
        _c(ws,r,1,"Amount Chargeable (in words):",bold=True,sz=9)
        _c(ws,r,3,"USD -",bold=True,sz=9)
        _c(ws,r,4,usd_words(total_usd),sz=9)
        _c(ws,r,7,"TOTAL VALUE",bold=True,sz=9,align="center")
        _c(ws,r,8,total_usd,bold=True,sz=9,align="right",numfmt="#,##0.00")
        ws.row_dimensions[r].height=16; r+=1
        _c(ws,r,1,f"Exchange Rate: 1 USD = {exc} INR",sz=9,italic=True)
        _c(ws,r,7,"INR EQUIVALENT",bold=True,sz=9,align="center")
        _c(ws,r,8,total_inr,bold=True,sz=9,align="right",numfmt="#,##0.00")
        ws.row_dimensions[r].height=14; r+=2
        _mg(ws,r,1,r,8)
        _c(ws,r,1,"CERTIFIED that the particulars given above are true and correct and amount indicated "
           "represents the price actually charged and that there is no flow back of any part of it to "
           "the buyer directly or indirectly.",sz=9)
        ws.row_dimensions[r].height=36; r+=3
        _c(ws,r,6,"For CATENSYS INDIA PVT LTD",bold=True,sz=9); r+=3
        _c(ws,r,6,"Authorised Signatory",sz=9)

    # ── PL Sheet ───────────────────────────────────────────────────────────────
    def build_pl(ws):
        for col,w in enumerate([18,5,12,28,12,12,22],1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w
        r=1
        _mg(ws,r,1,r,7); _c(ws,r,1,"PACKING LIST",bold=True,sz=13,align="center")
        ws.row_dimensions[r].height=22; r+=1
        _mg(ws,r,1,r+5,3)
        _c(ws,r,1,"Exporter :\nCATENSYS INDIA PVT LTD\nGate No- 431\n"
           "RMK Industrial Park I ,Badhalawadi Pune\nMAHARASHTRA - 410507 | India",sz=9)
        _c(ws,r,5,"Invoice No & Date:",bold=True,sz=9)
        _pl_dt_fmt = _fmt_xls_date(data.get("invoice_date",""))
        _c(ws,r,6,f"{data['invoice_no']}  {_pl_dt_fmt}",sz=9)
        _c(ws,r,7,"Exporter ref: AAJCC9420G",sz=9)
        _c(ws,r+1,5,"Buyer Order No. & Date",bold=True,sz=9)
        _c(ws,r+1,6,data.get("po_number",""),sz=9)
        _c(ws,r+2,5,f"LUT ARN {data.get('lut_arn','')}",sz=9)
        _c(ws,r+3,5,f"Delivery Number - {data.get('delivery_no','')}",sz=9)
        for dr in range(6): ws.row_dimensions[r+dr].height=13
        r+=6

        _c(ws,r,1,"Delivery Address & Notify Party",bold=True,sz=9)
        _c(ws,r,5,"Buyer",bold=True,sz=9); r+=1
        for line in [data.get("buyer_name",""),data.get("buyer_addr1",""),
                     data.get("buyer_addr2",""),data.get("buyer_country",""),"STATE CODE-13"]:
            _c(ws,r,1,line,sz=9); _c(ws,r,5,line,sz=9)
            ws.row_dimensions[r].height=13; r+=1

        for l1,v1,l2,v2 in [
            ("Pre-carriage by","ROAD","Place of Receipt Pre-carrier","MUMBAI AIR PORT"),
            ("Vessel/Flight No","BY AIR","Port of Loading","MUMBAI AIR PORT"),
            ("Port of Discharge",data.get("port_of_discharge",""),
             "Final Destination",data.get("final_destination","")),
        ]:
            _c(ws,r,1,l1,bold=True,sz=9); _c(ws,r,3,l2,bold=True,sz=9)
            ws.row_dimensions[r].height=13; r+=1
            _c(ws,r,1,v1,sz=9); _c(ws,r,3,v2,sz=9)
            ws.row_dimensions[r].height=13; r+=1

        for col,txt in [(1,"Mark & Nos /\nContainer No."),(3,"No & Kind\nof pkgs"),
                        (4,"Description of Goods"),(6,"Quantity\nNOS."),(7,"Remarks")]:
            _c(ws,r,col,txt,bold=True,sz=9,align="center",border=_all_border)
        ws.row_dimensions[r].height=22; r+=1

        pallets=data.get("pallets",[])
        tqty=sum(p.get("qty",0) for p in pallets)
        tgw =sum(p.get("gross_weight",0) for p in pallets)
        tnw =sum(p.get("net_weight",0)  for p in pallets)

        _c(ws,r,1,data.get("case_ref","CASE NO - 01 TO 08"),sz=9)
        _c(ws,r,3,f"TOTAL NO OF\nCASES - {len(pallets)}",sz=9)
        _c(ws,r,4,data.get("goods_desc","AUTOMOTIVE PARTS A"),bold=True,sz=9)
        _c(ws,r,6,tqty,sz=9,align="center",numfmt="#,##0")
        _c(ws,r,7,f"SIZE: {data.get('pallet_size','800 X 600 X 380 MM')}",sz=9)
        ws.row_dimensions[r].height=22; r+=1

        for item in data.get("items",[]):
            _c(ws,r,3,"1",sz=9)
            _c(ws,r,4,item.get("description",""),sz=9)
            # GR.WT. und NT.WT. zusammen in Remarks-Zelle
            _c(ws,r,7,f"GR. WT.  - {tgw:.0f} KGS.\nNT. WT.  - {tnw:.0f} KGS." if tnw else f"GR. WT.  - {tgw:.0f} KGS.",sz=9)
            ws.row_dimensions[r].height=22; r+=1
            for i,extra in enumerate(item.get("extra_nos",[])):
                _c(ws,r,4,extra,sz=9)
                ws.row_dimensions[r].height=13; r+=1
            _c(ws,r,4,"HSN CODE",bold=True,sz=9); ws.row_dimensions[r].height=13; r+=1
            _c(ws,r,4,item.get("hsn_code","87089900"),sz=9); ws.row_dimensions[r].height=13; r+=1

        _c(ws,r,1,f"TOTAL NO. OF PACKAGES = CASES - {len(pallets)}",bold=True,sz=9)
        ws.row_dimensions[r].height=14; r+=2

        # Pallet summary
        _mg(ws,r,1,r,4); _c(ws,r,1,"PALLET SUMMARY",bold=True,sz=10,align="center",fill=YELLOW)
        ws.row_dimensions[r].height=18; r+=1
        for col,txt in [(1,"Pallet No."),(2,"QTY (NOS)"),(3,"Gross Weight (KG)"),(4,"Net Weight (KG)")]:
            _c(ws,r,col,txt,bold=True,sz=9,align="center",border=_all_border,fill=YELLOW)
        ws.row_dimensions[r].height=16; r+=1
        for p in pallets:
            _c(ws,r,1,p.get("pallet_no",""),sz=9,align="center",border=_all_border)
            _c(ws,r,2,p.get("qty",0),sz=9,align="center",border=_all_border,numfmt="#,##0")
            _c(ws,r,3,p.get("gross_weight",0),sz=9,align="center",border=_all_border,numfmt="#,##0.00")
            _c(ws,r,4,p.get("net_weight",0),sz=9,align="center",border=_all_border,numfmt="#,##0.00")
            ws.row_dimensions[r].height=14; r+=1
        _c(ws,r,1,"TOTAL",bold=True,sz=9,align="center",border=_all_border,fill=YELLOW)
        _c(ws,r,2,tqty,bold=True,sz=9,align="center",border=_all_border,numfmt="#,##0")
        _c(ws,r,3,tgw, bold=True,sz=9,align="center",border=_all_border,numfmt="#,##0.00")
        _c(ws,r,4,tnw, bold=True,sz=9,align="center",border=_all_border,numfmt="#,##0.00")
        ws.row_dimensions[r].height=14; r+=3
        _c(ws,r,5,"For CATENSYS INDIA PVT LTD",bold=True,sz=9); r+=3
        _c(ws,r,5,"Authorised Signatory",sz=9)

    # ── EVD Sheet ──────────────────────────────────────────────────────────────
    def build_evd(ws):
        for col,w in enumerate([42,6,6,18,12,22,12,18],1):
            ws.column_dimensions[openpyxl.utils.get_column_letter(col)].width = w
        r=1
        _mg(ws,r,1,r,8); _c(ws,r,1,"ANNEXURE 'A'",bold=True,sz=13,align="center")
        ws.row_dimensions[r].height=22; r+=2
        _mg(ws,r,2,r,7)
        c=ws.cell(row=r,column=2,value="EXPORT VALUE DECLARATION")
        c.font=Font(name="Calibri",bold=True,size=12)
        c.alignment=Alignment(horizontal="center",vertical="center")
        c.border=Border(left=Side(style="medium"),right=Side(style="medium"),
                        top=Side(style="medium"),bottom=Side(style="medium"))
        ws.row_dimensions[r].height=24; r+=2
        _mg(ws,r,1,r,8)
        _c(ws,r,1,"See Rule 7 Of Customs Valuation (Determination Of Value Of Export Goods) RULES, 2007",
           sz=9,italic=True)
        ws.row_dimensions[r].height=14; r+=2

        def ev(label, *vals):
            nonlocal r
            _c(ws,r,1,label,bold=True,sz=10)
            for i,v in enumerate(vals):
                _c(ws,r,4+i,str(v),sz=10)
            ws.row_dimensions[r].height=18; r+=1

        ev("1. SHIPPING BILL NO. & DATE:")
        ev("2. INVOICE NO.:",data.get("invoice_no",""),"DATED:",_fmt_xls_date(data.get("invoice_date","")))
        ev("3. NATURE OF TRANSACTION:","SALE: YES   GIFT   SALE ON CONSIGNMENT BASIS   SAMPLE   OTHER")
        r+=1; ev("4. METHOD OF VALUATION","RULE 3   RULE 4   RULE 5   RULE 6")
        r+=1; ev("5. WHETHER SELLER AND BUYER ARE RELATED","","NO")
        r+=1; ev("6. IF YES, WHETHER RELATIONSHIP HAS INFLUENCED THE PRICE","","NO")
        r+=1; ev("7. TERMS OF PAYMENT:","",data.get("payment_terms",""))
        ev("8. TERMS OF DELIVERY:","",data.get("delivery_terms","FCA PUNE"))
        ev("9. PREVIOUS EXPORTS OF IDENTICAL / SIMILAR GOODS, IF ANY","","----")
        r+=2; ev("10. ANY OTHER RELEVANT INFORMATION (ATTACH SEPARATE SHEET, IF NECESSARY)")
        r+=1
        _c(ws,r,1,"DECLARATION",bold=True,sz=10); ws.row_dimensions[r].height=18; r+=1
        for decl in [
            "1. I/WE HEREBY DECLARE THAT THE INFORMATION FURNISHED ABOVE IS TRUE, COMPLETE AND CORRECT IN EVERY RESPECT.",
            "2. I/WE ALSO UNDERTAKE TO BRING TO THE NOTICE OF PROPER OFFICER ANY PARTICULAR WHICH SUBSEQUENTLY COMES TO MY/OUR KNOWLEDGE WHICH WILL HAVE BEARING ON A VALUATION."
        ]:
            _mg(ws,r,1,r,8); _c(ws,r,1,decl,sz=9); ws.row_dimensions[r].height=24; r+=1
        r+=2
        _c(ws,r,1,"PLACE: Talegaon MIDC, PUNE",sz=10); ws.row_dimensions[r].height=18; r+=1
        _c(ws,r,1,f"DATED: {data.get('invoice_date','')}",sz=10); ws.row_dimensions[r].height=18
        r+=3; _c(ws,r,5,"For CATENSYS INDIA PVT LTD",bold=True,sz=10)
        r+=3; _c(ws,r,5,"Authorised Signatory",sz=9)

    wb = openpyxl.Workbook()
    ws_inv = wb.active; ws_inv.title = "INVOICE"
    ws_pl  = wb.create_sheet("PL")
    ws_evd = wb.create_sheet("EVD")
    build_invoice(ws_inv)
    build_pl(ws_pl)
    build_evd(ws_evd)
    buf = _io.BytesIO(); wb.save(buf)
    return buf.getvalue()


def _india_export_pdf_bytes(data: dict) -> bytes:
    """Erzeugt 3-seitiges PDF (Custom Invoice / Packing List / Annexure A) als Bytes."""
    import io as _io
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.lib import colors
    from reportlab.pdfgen import canvas as rl_canvas
    from reportlab.platypus import Table, TableStyle, Paragraph
    from reportlab.lib.styles import ParagraphStyle

    W, H = A4           # 595.28 × 841.89 pts
    LM   = 14 * mm
    RM   = 14 * mm
    TM   = 12 * mm
    TW   = W - LM - RM

    # ── number → words ────────────────────────────────────────────────────────
    _ones = ["","one","two","three","four","five","six","seven","eight","nine",
             "ten","eleven","twelve","thirteen","fourteen","fifteen","sixteen",
             "seventeen","eighteen","nineteen"]
    _tens = ["","","twenty","thirty","forty","fifty","sixty","seventy","eighty","ninety"]
    def _n2w(n):
        if n < 0:         return "minus " + _n2w(-n)
        if n == 0:        return "zero"
        if n < 20:        return _ones[n]
        if n < 100:       return _tens[n//10] + ("" if n%10==0 else " " + _ones[n%10])
        if n < 1_000:     return _ones[n//100] + " hundred" + ("" if n%100==0 else " and " + _n2w(n%100))
        if n < 1_000_000: return _n2w(n//1000) + " thousand" + ("" if n%1000==0 else " " + _n2w(n%1000))
        return _n2w(n//1_000_000) + " million" + ("" if n%1_000_000==0 else " " + _n2w(n%1_000_000))
    def _usd_words(amt):
        d = int(amt); c2 = round((amt - d) * 100)
        parts = []
        if d:  parts.append(_n2w(d)  + " dollar" + ("s" if d  != 1 else ""))
        if c2: parts.append(_n2w(c2) + " cent"   + ("s" if c2 != 1 else ""))
        return (" and ".join(parts)).capitalize() + " only"

    buf = _io.BytesIO()
    cv  = rl_canvas.Canvas(buf, pagesize=A4)

    # ── canvas helpers ─────────────────────────────────────────────────────────
    def t(x, y, s, sz=8, bold=False, italic=False, align="L"):
        fn = "Helvetica-Bold" if bold else ("Helvetica-Oblique" if italic else "Helvetica")
        cv.setFont(fn, sz)
        s = "" if s is None else str(s)
        if   align == "C": cv.drawCentredString(x, y, s)
        elif align == "R": cv.drawRightString(x, y, s)
        else:              cv.drawString(x, y, s)

    def hln(y, x1=None, x2=None, lw=0.5):
        cv.setLineWidth(lw)
        cv.line(x1 if x1 is not None else LM, y,
                x2 if x2 is not None else W - RM, y)

    def draw_tbl(tbl, x, y):
        """Platypus Table an (x, y) = oben-links platzieren; gibt Höhe zurück."""
        _, h = tbl.wrapOn(cv, TW, H)
        tbl.drawOn(cv, x, y - h)
        return h

    FS = 8   # base font size
    LS = 10  # line height

    # ── Stammdaten ────────────────────────────────────────────────────────────
    def _fmt_de(s):
        """YYYY-MM-DD → DD.MM.YYYY; YYYYMMDD → DD.MM.YYYY; sonst unverändert."""
        s = str(s or "").strip()
        if len(s) == 10 and s[4] == '-':
            return f"{s[8:]}.{s[5:7]}.{s[:4]}"
        if len(s) == 8 and s.isdigit():
            return f"{s[6:8]}.{s[4:6]}.{s[:4]}"
        return s

    inv_no   = data.get("invoice_no", "")
    inv_dt   = _fmt_de(data.get("invoice_date", ""))
    po_no    = data.get("po_number", "")
    del_no   = data.get("delivery_no", "")
    lut_arn  = data.get("lut_arn", "")
    buyer    = data.get("buyer_name", "")
    baddr1   = data.get("buyer_addr1", "")
    baddr2   = data.get("buyer_addr2", "")
    bcountry = data.get("buyer_country", "")
    port     = data.get("port_of_discharge", "")
    fdest    = data.get("final_destination", "")
    inco     = data.get("delivery_terms", "FCA PUNE")
    pterm    = data.get("payment_terms", "")
    exc      = float(data.get("exchange_rate", 1) or 1)
    case_ref    = data.get("case_ref", "CASE NO - 01 TO 08")
    total_cases = data.get("total_cases", 8)
    goods_desc  = data.get("goods_desc", "AUTOMOTIVE PARTS A")
    pallet_sz   = data.get("pallet_size", "800 X 600 X 380 MM")
    items   = data.get("items", [])
    pallets = data.get("pallets", [])

    total_usd = sum((it.get("qty",0) or 0) * (it.get("unit_price",0) or 0) for it in items)
    total_inr = round(total_usd * exc, 2)
    tqty = sum(p.get("qty", 0)          for p in pallets)
    tgw  = sum(p.get("gross_weight", 0) for p in pallets)
    tnw  = sum(p.get("net_weight", 0)   for p in pallets)

    RIGHT = W - RM
    MID   = LM + TW * 0.452   # = E-Spalte Anfang (45,2 % aus Excel-Spaltenbreiten)

    # ── gemeinsame Layout-Blöcke ──────────────────────────────────────────────
    def draw_header_block(y):
        CM = LM + TW * 0.452  # Mittelspalte = E-Spalte Anfang (45,2 % aus Excel)
        CR = LM + TW * 0.798  # Rechtsspalte = G-Spalte Anfang (79,8 % aus Excel)

        # ── Linke Spalte: Absender ──
        yy = y
        for i, ln in enumerate(["Exporter :",
                                 "CATENSYS INDIA PVT LTD",
                                 "Gate No- 431",
                                 "RMK Industrial Park I ,Badhalawadi Pune",
                                 "MAHARASHTRA - 410507 | India"]):
            t(LM+2, yy-LS+2, ln, sz=FS, bold=(i <= 1))
            yy -= LS

        # ── Rechte Spalte: Exporter ref + IEC NO ──
        t(CR+2, y-LS+2,     "Exporter ref:", sz=FS, bold=True)
        t(CR+22*mm, y-LS+2, "AAJCC9420G",   sz=FS)
        t(CR+2, y-2*LS+2,   "IEC NO:",      sz=FS, bold=True)

        # ── Mittlere Spalte: Invoice / PO / LUT / Delivery ──
        my = y
        t(CM+2, my-LS+2,    "Invoice No & Date:", sz=FS, bold=True)
        t(CM+35*mm, my-LS+2, inv_no,              sz=FS)
        t(CM+56*mm, my-LS+2, inv_dt,              sz=FS)
        my -= LS
        t(CM+2, my-LS+2,    "Buyer Order No. & Date", sz=FS, bold=True)
        my -= LS
        t(CM+2, my-LS+2,    po_no, sz=FS)
        my -= LS
        t(CM+2, my-LS+2,    f"LUT Application Reference Number (ARN) {lut_arn}", sz=FS)
        my -= LS
        t(CM+2, my-LS+2,    f"Delivery Number - {del_no}", sz=FS)
        my -= LS

        new_y = min(yy, my) - 4
        hln(new_y)
        return new_y

    def draw_buyer_block(y):
        y -= 2
        t(LM+2,  y-LS+2, "Delivery Address & Notify Party", sz=FS, bold=True)
        t(MID+2, y-LS+2, "Buyer",                           sz=FS, bold=True)
        y -= LS
        for ln in [buyer, baddr1, baddr2, bcountry, "STATE CODE-13"]:
            if not ln: continue
            t(LM+2,  y-LS+2, ln, sz=FS)
            t(MID+2, y-LS+2, ln, sz=FS)
            y -= LS
        hln(y)
        return y

    def draw_shipping_block(y, full=True, show_country=False):
        """
        Spalten: Q1=0% | Q2=25% | Q3=50% | Q4=75%
        Template-Layout:
          Zeile 0: Pre-carriage(Q1) | Place of Receipt(Q2) | Country of Origin(Q3) | Country Final Dest(Q4)
          Zeile 1: Vessel(Q1)       | Port of Loading(Q2)  | [PAN – nur Invoice]  | [Inco – nur Invoice]
          Zeile 2: Port of Disc(Q1) | Final Dest(Q2)
        full=True → Invoice: zeigt alle 4 Spalten + extra PAN/GST/Inco-Zeilen
        show_country=True → PL: zeigt Q3/Q4 (Country) nur für Zeile 0, kein PAN/GST
        """
        y -= 2
        Q1 = LM; Q2 = LM+TW*0.25; Q3 = LM+TW*0.50; Q4 = LM+TW*0.75
        rows = [
            ("Pre-carriage by",   "ROAD",     "Place of Receipt Pre-carrier", "MUMBAI AIR PORT"),
            ("Vessel/Flight No.", "BY AIR",   "Port of Loading",              "MUMBAI AIR PORT"),
            ("Port of Discharge", port,       "Final Destination",            fdest),
        ]
        for i, (l1, v1, l2, v2) in enumerate(rows):
            # Q1: linke Spalte Label
            t(Q1+2, y-LS+2, l1, sz=FS, bold=True)
            # Q2: zweite Spalte Label
            t(Q2+2, y-LS+2, l2, sz=FS, bold=True)
            # Q3/Q4: Country-Spalten (nur Zeile 0)
            if (full or show_country) and i == 0:
                t(Q3+2, y-LS+2, "Country of origin of Goods.",  sz=FS, bold=True)
                t(Q4+2, y-LS+2, "Country of Final Destination", sz=FS, bold=True)
            y -= LS
            # Werte
            t(Q1+2, y-LS+2, v1, sz=FS)
            t(Q2+2, y-LS+2, v2, sz=FS)
            if (full or show_country) and i == 0:
                t(Q3+2, y-LS+2, "PUNE, MAHARASHTRA, INDIA", sz=FS)
                t(Q4+2, y-LS+2, fdest or "JAPAN",           sz=FS)
            if full and i == 1:
                t(Q3+2, y-LS+2, "PAN NO. AAJCC9420G",          sz=FS)
                t(Q4+2, y-LS+2, f"Delivery Terms: {inco}",     sz=FS)
            y -= LS
        if full:
            t(Q3+2, y-LS+2, "GST NO. 27AAJCC9420G1ZL",         sz=FS)
            t(Q4+2, y-LS+2, "IEC NO. AAJCC9420G",               sz=FS)
            y -= LS
            t(Q3+2, y-LS+2, f"Payment Terms: {pterm}",          sz=FS)
            t(Q4+2, y-LS+2, "FF: leonardlogistics Pvt Ltd",     sz=FS)
            y -= LS
        hln(y)
        return y

    _ts_base = [
        ('FONTNAME',      (0,0), (-1,-1), 'Helvetica'),
        ('FONTSIZE',      (0,0), (-1,-1), 8),
        ('VALIGN',        (0,0), (-1,-1), 'MIDDLE'),
        ('GRID',          (0,0), (-1,-1), 0.5, colors.black),
        ('LEFTPADDING',   (0,0), (-1,-1), 2),
        ('RIGHTPADDING',  (0,0), (-1,-1), 2),
        ('TOPPADDING',    (0,0), (-1,-1), 2),
        ('BOTTOMPADDING', (0,0), (-1,-1), 2),
    ]

    # ════════════════════════════════════════════════════════════════════════════
    # SEITE 1 — CUSTOM INVOICE
    # ════════════════════════════════════════════════════════════════════════════
    y = H - TM
    t(W/2, y-8, "CUSTOM INVOICE", sz=14, bold=True, align="C")
    y -= 16
    t(W/2, y-5,
      '"SUPPLY MEANT FOR EXPORT UNDER LETTER OF UNDERTAKING WITHOUT PAYMENT OF IGST".',
      sz=7, italic=True, align="C")
    y -= 10
    hln(y)

    y = draw_header_block(y - 2)
    y = draw_buyer_block(y)
    y = draw_shipping_block(y, full=True)

    # Items-Tabelle (6 Spalten) – Breiten aus Excel-Spaltenproportionen A+B, C, D+E, F, G, H
    y -= 2
    cw6 = [TW*0.205, TW*0.083, TW*0.425, TW*0.084, TW*0.096, TW*0.107]
    hdrs6 = ["Mark & Nos /\nContainer No.", "No & Kind\nof Pkgs",
              "Description of Goods", "Quantity\nNOS.",
              "Unit Price\nUSD", "Amount\nUSD"]
    td = [hdrs6,
          # Zusammenfassungszeile: case_ref | TOTAL NO OF\nCASES-N | goods_desc | leer | leer | leer
          [case_ref, f"TOTAL NO OF\nCASES - {total_cases}", goods_desc, "", "", ""]]
    for it in items:
        qty = it.get("qty", 0) or 0
        up  = it.get("unit_price", 0) or 0
        amt = qty * up
        td.append(["", "1", it.get("description",""), f"{qty:,}", f"{up:.4f}", f"{amt:,.2f}"])
        for ex in it.get("extra_nos", []):
            td.append(["", "", ex, "", "", ""])
        td.append(["", "", "HSN CODE", "", "", ""])
        td.append(["", "", it.get("hsn_code","87089900"), "", "", ""])
    td.append([f"USD - {_usd_words(total_usd)}", "", "", "", "TOTAL VALUE",      f"{total_usd:,.2f}"])
    td.append([f"Exchange Rate: 1 USD = {exc} INR", "", "", "", "INR EQUIVALENT", f"{total_inr:,.2f}"])

    ts6 = _ts_base + [
        ('FONTNAME',  (0,0),  (5,0),   'Helvetica-Bold'),
        ('ALIGN',     (0,0),  (5,0),   'CENTER'),
        ('ALIGN',     (3,1),  (5,-1),  'RIGHT'),
        ('FONTNAME',  (4,-2), (5,-1),  'Helvetica-Bold'),
        ('SPAN',      (0,-2), (3,-2)),
        ('SPAN',      (0,-1), (3,-1)),
    ]
    tbl6 = Table(td, colWidths=cw6)
    tbl6.setStyle(TableStyle(ts6))
    y -= draw_tbl(tbl6, LM, y) + 6

    cert = ("CERTIFIED that the particulars given above are true and correct and amount "
            "indicated represents the price actually charged and that there is no flow "
            "back of any part of it to the buyer directly or indirectly.")
    ps_c = ParagraphStyle("c", fontName="Helvetica", fontSize=8, leading=10)
    p_c  = Paragraph(cert, ps_c)
    _, ph = p_c.wrapOn(cv, TW, 60)
    p_c.drawOn(cv, LM, y - ph)
    y -= ph + 18
    t(RIGHT-55*mm, y+4, "For CATENSYS INDIA PVT LTD", sz=8, bold=True)
    t(RIGHT-55*mm, y-12, "Authorised Signatory", sz=8)
    cv.showPage()

    # ════════════════════════════════════════════════════════════════════════════
    # SEITE 2 — PACKING LIST
    # ════════════════════════════════════════════════════════════════════════════
    y = H - TM
    t(W/2, y-8, "PACKING LIST", sz=14, bold=True, align="C")
    y -= 16
    hln(y)
    y = draw_header_block(y - 2)
    y = draw_buyer_block(y)
    y = draw_shipping_block(y, full=False, show_country=True)

    # PL Items-Tabelle (5 Spalten) – Breiten aus Excel PL-Spaltenproportionen (A+B, C, D+E, F, G)
    y -= 2
    cw5 = [TW*0.257, TW*0.152, TW*0.237, TW*0.188, TW*0.165]
    hdrs5 = ["Mark & Nos /\nContainer No.", "No & Kind\nof Pkgs",
              "Description of Goods", "Quantity\nNOS.", "Remarks"]
    pl = [hdrs5,
          # Zusammenfassungszeile (Excel Zeile 26-27): case_ref | TOTAL NO OF\nCASES-N | goods_desc | leer | leer
          [case_ref, f"TOTAL NO OF\nCASES - {len(pallets)}", goods_desc, "", ""]]
    gw_str = f"GR. WT. - {tgw:.0f} KGS." if tgw else ""
    nw_str = f"NT. WT. - {tnw:.0f} KGS." if tnw else ""
    for it in items:
        qty_it = it.get("qty", 0) or 0
        qty_str = f"{int(qty_it):,}" if qty_it else ""
        # Menge + SIZE auf eigener Zeile (Excel Zeile 29: F=qty, G=SIZE)
        pl.append(["", "", "", qty_str, f"SIZE: {pallet_sz}"])
        # Item-Zeile: Nr. + Beschreibung + GR.WT. in Remarks (Excel Zeile 30)
        pl.append(["", "1", it.get("description",""), "", gw_str])
        # Extra-Nos: NT.WT. in erster Zeile (Excel Zeile 31), dann leer
        for i2, ex in enumerate(it.get("extra_nos",[])):
            pl.append(["", "", ex, "", nw_str if i2 == 0 else ""])
        pl.append(["", "", "HSN CODE", "", ""])
        pl.append(["", "", it.get("hsn_code","87089900"), "", ""])
    # TOTAL-Zeile am Ende der Tabelle mit Gesamtmenge
    pl.append(["", "", "", f"{int(tqty):,}" if tqty else "", ""])

    ts5 = _ts_base + [
        ('FONTNAME', (0,0), (4,0),    'Helvetica-Bold'),  # Header-Zeile fett
        ('FONTNAME', (0,1), (2,1),    'Helvetica-Bold'),  # Summary-Zeile (case_ref/TOTAL/goods) fett
        ('FONTNAME', (3,-1), (3,-1),  'Helvetica-Bold'),  # TOTAL-Zeile Menge fett
        ('ALIGN',    (0,0), (4,0),    'CENTER'),           # Header zentriert
        ('ALIGN',    (3,0), (3,-1),   'CENTER'),           # Qty-Spalte immer zentriert
        ('VALIGN',   (0,1), (4,1),    'TOP'),              # Summary-Zeile oben ausrichten
        ('VALIGN',   (0,2), (4,2),    'MIDDLE'),           # Menge+SIZE-Zeile mittig
    ]
    tbl5 = Table(pl, colWidths=cw5)
    tbl5.setStyle(TableStyle(ts5))
    y -= draw_tbl(tbl5, LM, y) + 4

    # ── Footer: TOTAL lines (left) + company name (right) at same Y level ──
    y_tot = y - 6
    t(LM+2, y_tot,      f"TOTAL NO. OF PACKAGES =    CASES - {len(pallets)}", sz=8, bold=True)
    t(LM+2, y_tot-13,   f"TOTAL GROSS WEIGHT =    GR. WT. - {tgw:.0f} KGS.", sz=8, bold=True)
    t(LM+2, y_tot-26,   f"TOTAL NET WEIGHT =    NT. WT. - {tnw:.0f} KGS.",   sz=8, bold=True)

    # Company name right-aligned, at TOTAL GROSS WEIGHT level
    t(RIGHT-72*mm, y_tot-13, "For-Catensys India Private Limited", sz=8, bold=True)

    # ── Declaration below totals ──
    y_decl = y_tot - 44
    t(LM+2, y_decl,      "Declaration :", sz=8, bold=True)
    y_decl -= 12
    t(LM+2, y_decl,      "We declare that this invoice shows the actual price of goods", sz=8)
    y_decl -= 11
    t(LM+2, y_decl,      "described and that all particular's are true and correct.", sz=8)
    cv.showPage()

    # ════════════════════════════════════════════════════════════════════════════
    # SEITE 3 — ANNEXURE A (EVD)
    # ════════════════════════════════════════════════════════════════════════════
    y = H - TM
    t(W/2, y-8, "ANNEXURE 'A'", sz=14, bold=True, align="C")
    y -= 22

    bx = LM + TW * 0.12; bw = TW * 0.76
    cv.setLineWidth(1.5)
    cv.rect(bx, y-20, bw, 20)
    t(W/2, y-14, "EXPORT VALUE DECLARATION", sz=12, bold=True, align="C")
    y -= 28

    t(W/2, y,
      "See Rule 7 Of Customs Valuation (Determination Of Value Of Export Goods) RULES, 2007",
      sz=8, italic=True, align="C")
    y -= 18

    for row in [
        ("1. SHIPPING BILL NO. & DATE:", ""),
        ("2. INVOICE NO.:", f"{inv_no}   DATED:  {inv_dt}"),
        ("3. NATURE OF TRANSACTION:", "SALE: YES   GIFT   SALE ON CONSIGNMENT BASIS   SAMPLE   OTHER"),
        None,
        ("4. METHOD OF VALUATION", "RULE 3   RULE 4   RULE 5   RULE 6"),
        None,
        ("5. WHETHER SELLER AND BUYER ARE RELATED", "NO"),
        None,
        ("6. IF YES, WHETHER RELATIONSHIP HAS INFLUENCED THE PRICE", "NO"),
        None,
        ("7. TERMS OF PAYMENT:", pterm),
        ("8. TERMS OF DELIVERY:", inco),
        ("9. PREVIOUS EXPORTS OF IDENTICAL / SIMILAR GOODS, IF ANY", "----"),
        None, None,
        ("10. ANY OTHER RELEVANT INFORMATION (ATTACH SEPARATE SHEET, IF NECESSARY)", ""),
    ]:
        if row is None:
            y -= 8; continue
        label, val = row
        t(LM+2, y, label, sz=9, bold=True)
        if val:
            t(LM+TW*0.55, y, val, sz=9)
        y -= 14

    y -= 8
    t(LM+2, y, "DECLARATION", sz=10, bold=True)
    y -= 14

    ps_d = ParagraphStyle("d", fontName="Helvetica", fontSize=9, leading=12)
    for decl in [
        ("1. I/WE HEREBY DECLARE THAT THE INFORMATION FURNISHED ABOVE IS TRUE, "
         "COMPLETE AND CORRECT IN EVERY RESPECT."),
        ("2. I/WE ALSO UNDERTAKE TO BRING TO THE NOTICE OF PROPER OFFICER ANY "
         "PARTICULAR WHICH SUBSEQUENTLY COMES TO MY/OUR KNOWLEDGE WHICH WILL "
         "HAVE BEARING ON A VALUATION."),
    ]:
        p = Paragraph(decl, ps_d)
        _, ph = p.wrapOn(cv, TW, 60)
        p.drawOn(cv, LM, y - ph)
        y -= ph + 6

    y -= 12
    t(LM+2, y, "PLACE: Talegaon MIDC, PUNE", sz=9)
    y -= 14
    t(LM+2, y, f"DATED: {inv_dt}", sz=9)
    y -= 30
    t(RIGHT-60*mm, y+4, "For CATENSYS INDIA PVT LTD", sz=9, bold=True)
    t(RIGHT-60*mm, y-14, "Authorised Signatory", sz=9)

    cv.showPage()
    cv.save()
    return buf.getvalue()


# ── Paletten-Konfiguration (aus Sheet2 der Excel-Vorlage) ────────────────────
_PALLET_QTY_PER_UNIT  = 480    # Stück pro Palette
_PALLET_GROSS_KG      = 53.5   # Bruttogewicht pro Palette in KG
_PALLET_NET_KG        = 41.5   # Nettogewicht pro Palette in KG
_PALLET_SIZE          = "800 X 600 X 380 MM"

def _auto_pallets(items: list) -> list:
    """
    Berechnet Palettenliste automatisch aus den Positionsmengen.
    Konfiguration: 480 Stk/Palette, 53,5 kg Brutto, 41,5 kg Netto (Sheet2).
    """
    import math
    total_qty = sum(float(it.get("qty", 0) or 0) for it in items)
    if total_qty <= 0:
        return []
    num_pallets  = max(1, math.ceil(total_qty / _PALLET_QTY_PER_UNIT))
    base_qty     = int(total_qty // num_pallets)
    remainder    = int(total_qty - base_qty * num_pallets)
    pallets = []
    for i in range(num_pallets):
        pqty = base_qty + (1 if i < remainder else 0)
        pallets.append({
            "pallet_no":    str(i + 1),
            "qty":          pqty,
            "gross_weight": _PALLET_GROSS_KG,
            "net_weight":   _PALLET_NET_KG,
        })
    return pallets


def _enrich_pallet_data(payload: dict) -> dict:
    """
    Ergänzt payload um Palettendaten falls noch nicht vorhanden.
    Berechnet auch case_ref und total_cases dynamisch.
    """
    p = dict(payload)
    if not p.get("pallets"):
        p["pallets"] = _auto_pallets(p.get("items", []))
    num_pal = len(p["pallets"])
    if num_pal > 0:
        if not p.get("pallet_size"):
            p["pallet_size"] = _PALLET_SIZE
        if not p.get("total_cases"):
            p["total_cases"] = num_pal
        if not p.get("case_ref"):
            p["case_ref"] = f"CASE NO - 01 TO {num_pal:02d}" if num_pal > 1 else "CASE NO - 01"
    return p


def india_export_generate_pdf(task: dict, payload: dict) -> dict:
    """Erzeugt India Export Invoice PDF (Custom Invoice / PL / Annexure A)."""
    import base64
    try:
        payload = _enrich_pallet_data(payload)
        pdf_bytes = _india_export_pdf_bytes(payload)
        inv_no    = str(payload.get("invoice_no","export")).replace("/","_")
        filename  = f"India_Export_{inv_no}.pdf"
        return {
            "status":   "ok",
            "filename": filename,
            "data":     base64.b64encode(pdf_bytes).decode("ascii"),
            "size":     len(pdf_bytes),
        }
    except Exception as exc:
        log.error("india_export_generate_pdf: %s", exc, exc_info=True)
        return {"status": "error", "message": str(exc)}


def india_export_list_invoices(task: dict, payload: dict) -> dict:
    """
    Listet SAP SD Fakturen für 0439 (Auslandskunden) in einem Datumsbereich.
    payload: date_from (YYYYMMDD), date_to (YYYYMMDD), _sap_auth
    """
    date_from = str(payload.get("date_from", "")).strip()
    date_to   = str(payload.get("date_to",   "")).strip()
    sap_auth  = payload.get("_sap_auth", {})

    try:
        conn = _rfc_connection_with_auth(sap_auth)
    except Exception as _ce:
        if "RFC_NO_AUTHORITY" in str(_ce) and "RFCPING" in str(_ce):
            log.warning("india_export_list: RFCPING-Fallback auf Service-Account.")
            conn = _rfc_connection_service_account(sap_auth)
        else:
            raise
    def _fmt_date(raw):
        return f"{raw[6:8]}.{raw[4:6]}.{raw[0:4]}" if len(raw) == 8 else raw

    def _f(v):
        try:    return float(str(v or "0").replace(",","."))
        except: return 0.0

    try:
        # ── Versuch 1: BAPI_BILLINGDOC_GETLIST (kein S_TABU_DIS nötig) ──────
        bapi_result = None
        try:
            bapi_params = {"BILLINGDATEFROM": date_from, "BILLINGDATETO": date_to}
            bapi_result = conn.call("BAPI_BILLINGDOC_GETLIST", **bapi_params)
        except Exception as _bapi_exc:
            log.warning("BAPI_BILLINGDOC_GETLIST fehlgeschlagen: %s – Fallback auf RFC_READ_TABLE", _bapi_exc)

        if bapi_result is not None:
            # BAPI-Ergebnis verarbeiten
            raw_list = bapi_result.get("BILLINGDOCUMENTLIST", []) or []
            # nur BUKRS = 0439 / 439
            bapi_rows = [r for r in raw_list
                         if str(r.get("COMP_CODE","")).strip().lstrip("0") == "439"
                         or str(r.get("BUKRS","")).strip().lstrip("0") == "439"]
            if not bapi_rows and raw_list:
                # Fallback: kein COMP_CODE-Feld, zeige alle (kann nach Käufer gefiltert werden)
                bapi_rows = raw_list

            # Kundennamen aus KNA1 nachladen
            kunnrs = list({str(r.get("PAYER","") or r.get("KUNAG","")).strip()
                           for r in bapi_rows if r.get("PAYER") or r.get("KUNAG")})
            kna1_map = {}
            chunk = 50
            for i in range(0, len(kunnrs), chunk):
                batch = kunnrs[i:i+chunk]
                try:
                    cond = " OR ".join(f"KUNNR = '{k}'" for k in batch if k)
                    if cond:
                        rows = _rfc_read(conn, "KNA1", ["KUNNR","NAME1","LAND1"],
                                         options=[{"TEXT": cond}], maxrows=chunk)
                        for r in rows:
                            kna1_map[r["KUNNR"].strip()] = r
                except Exception:
                    pass  # KNA1 auch nicht lesbar → nur BAPI-Daten

            invoices = []
            for h in bapi_rows:
                cust_no = str(h.get("PAYER","") or h.get("KUNAG","")).strip()
                cust    = kna1_map.get(cust_no, {})
                land1   = cust.get("LAND1","").strip()
                if land1 == "DE":
                    continue
                raw_dt  = str(h.get("BILLING_DATE","") or h.get("FKDAT","")).replace("-","")
                vbeln   = str(h.get("BILLING_DOCUMENT","") or h.get("VBELN","")).strip()
                invoices.append({
                    "billing_doc": vbeln.lstrip("0"),
                    "vbeln":       vbeln,
                    "date":        _fmt_date(raw_dt),
                    "customer_no": cust_no.lstrip("0"),
                    "buyer_name":  cust.get("NAME1","").strip() or str(h.get("NAME1","")).strip(),
                    "country":     land1,
                    "currency":    str(h.get("CURRENCY","") or h.get("WAERK","")).strip(),
                    "amount":      _f(h.get("NET_VALUE") or h.get("NETWR")),
                    "po_number":   str(h.get("PURCH_NO_C","") or h.get("BSTNK","")).strip(),
                })
            invoices.sort(key=lambda x: x["vbeln"], reverse=True)
            return {"invoices": invoices, "count": len(invoices), "source": "bapi"}

        # ── Versuch 2: RFC_READ_TABLE auf VBRK ───────────────────────────────
        try:
            opts = ["BUKRS = '0439'"]
            if date_from: opts.append(f"AND FKDAT >= '{date_from}'")
            if date_to:   opts.append(f"AND FKDAT <= '{date_to}'")
            vbrk_rows = _rfc_read(conn, "VBRK",
                ["VBELN","FKDAT","KUNAG","BSTNK","WAERK","NETWR"],
                options=[{"TEXT": o} for o in opts], maxrows=500)
        except Exception as _t_exc:
            err_str = str(_t_exc)
            if "TABLE_WITHOUT_DATA" in err_str or "NO_AUTHORITY" in err_str or "718" in err_str:
                log.warning("RFC_READ_TABLE VBRK: keine Berechtigung (%s) → Manual-Mode", err_str[:80])
                return {
                    "invoices":    [],
                    "count":       0,
                    "manual_mode": True,
                    "message":     (
                        "RFC_READ_TABLE: keine Lese-Berechtigung für VBRK "
                        "(S_TABU_DIS fehlt für Service-Account). "
                        "Bitte Faktura-Nr. direkt eingeben."
                    ),
                }
            raise

        # KNA1 für Kundennamen
        kunnrs = list({r.get("KUNAG","").strip() for r in vbrk_rows if r.get("KUNAG","").strip()})
        kna1_map = {}
        chunk = 50
        for i in range(0, len(kunnrs), chunk):
            batch = kunnrs[i:i+chunk]
            try:
                cond = " OR ".join(f"KUNNR = '{k}'" for k in batch)
                rows = _rfc_read(conn, "KNA1", ["KUNNR","NAME1","LAND1"],
                                 options=[{"TEXT": cond}], maxrows=chunk)
                for r in rows:
                    kna1_map[r["KUNNR"].strip()] = r
            except Exception:
                pass

        invoices = []
        for h in vbrk_rows:
            cust_no = h.get("KUNAG","").strip()
            cust    = kna1_map.get(cust_no, {})
            land1   = cust.get("LAND1","").strip()
            if land1 in ("DE",""):
                continue
            invoices.append({
                "billing_doc": h.get("VBELN","").strip().lstrip("0"),
                "vbeln":       h.get("VBELN","").strip(),
                "date":        _fmt_date(h.get("FKDAT","")),
                "customer_no": cust_no.lstrip("0"),
                "buyer_name":  cust.get("NAME1","").strip(),
                "country":     land1,
                "currency":    h.get("WAERK","").strip(),
                "amount":      _f(h.get("NETWR")),
                "po_number":   h.get("BSTNK","").strip(),
            })
        invoices.sort(key=lambda x: x["vbeln"], reverse=True)
        return {"invoices": invoices, "count": len(invoices), "source": "rfc_read"}
    finally:
        try: conn.close()
        except: pass


def india_export_read_invoice(task: dict, payload: dict) -> dict:
    """
    Liest SAP SD Faktura-Kopf + Positionen + Kundendaten für den India Export Invoice.
    payload:
      billing_doc: VBELN (10-stellig oder mit führendem LI, z.B. '0090000441' oder 'LI2026100441')
      _sap_auth: SAP-Auth-Dict
    """
    billing_doc = str(payload.get("billing_doc", "")).strip()
    sap_auth    = payload.get("_sap_auth", {})

    # Normalisierung: rein numerisch → auf 10 Stellen auffüllen
    belnr = billing_doc.zfill(10) if billing_doc.lstrip("0").isdigit() else billing_doc

    try:
        conn = _rfc_connection_with_auth(sap_auth)
    except Exception as _ce:
        if "RFC_NO_AUTHORITY" in str(_ce) and "RFCPING" in str(_ce):
            log.warning("india_export_read: RFCPING-Fallback auf Service-Account.")
            conn = _rfc_connection_service_account(sap_auth)
        else:
            raise
    try:
        # VBRK – Kopf
        vbrk = _rfc_read(conn, "VBRK",
            ["VBELN","FKDAT","KUNAG","BSTNK","WAERK","KURRF","NETWR","INCO1","INCO2","ZTERM"],
            options=[{"TEXT": f"VBELN = '{belnr}'"}], maxrows=1)
        if not vbrk:
            raise ValueError(f"Faktura '{billing_doc}' nicht in VBRK gefunden")
        h = vbrk[0]

        # VBRP – Positionen
        vbrp = _rfc_read(conn, "VBRP",
            ["VBELN","POSNR","MATNR","ARKTX","FKIMG","MEINS","NETPR","NETWR","VGBEL","KDMAT"],
            options=[{"TEXT": f"VBELN = '{belnr}'"}], maxrows=200)

        # KNA1 – Kundenstamm
        cust_no = h.get("KUNAG","").strip()
        kna1 = _rfc_read(conn, "KNA1",
            ["KUNNR","NAME1","NAME2","STRAS","ORT01","PSTLZ","LAND1"],
            options=[{"TEXT": f"KUNNR = '{cust_no}'"}], maxrows=1)
        cust = kna1[0] if kna1 else {}

        # Datum formatieren YYYYMMDD → DD.MM.YYYY
        raw = h.get("FKDAT","")
        inv_date = f"{raw[6:8]}.{raw[4:6]}.{raw[0:4]}" if len(raw)==8 else raw

        # Exchange Rate
        try:    exc = round(float(h.get("KURRF","0") or "0"), 4)
        except: exc = 0.0

        delivery_no = (vbrp[0].get("VGBEL","") if vbrp else "").strip().lstrip("0")

        items = []
        for row in vbrp:
            try:    qty = float((row.get("FKIMG","0") or "0").replace(",","."))
            except: qty = 0.0
            try:    up  = float((row.get("NETPR","0") or "0").replace(",","."))
            except: up  = 0.0
            kdmat = row.get("KDMAT","").strip()
            items.append({
                "item_no":     row.get("POSNR","").lstrip("0"),
                "material":    row.get("MATNR","").strip().lstrip("0"),
                "description": row.get("ARKTX","").strip(),
                "qty":         qty,
                "unit":        row.get("MEINS","").strip(),
                "unit_price":  up,
                "extra_nos":   [kdmat] if kdmat else [],
                "hsn_code":    "87089900",
            })

        inco1 = h.get("INCO1","").strip()
        inco2 = h.get("INCO2","").strip()
        delivery_terms = f"{inco1} {inco2}".strip() or "FCA PUNE"

        return {
            "billing_doc":     belnr.lstrip("0"),
            "invoice_no":      belnr.lstrip("0"),
            "invoice_date":    inv_date,
            "customer_no":     cust_no.lstrip("0"),
            "po_number":       h.get("BSTNK","").strip(),
            "currency":        h.get("WAERK","USD").strip(),
            "exchange_rate":   exc,
            "delivery_no":     delivery_no,
            "delivery_terms":  delivery_terms,
            "payment_terms":   "",
            "buyer_name":      cust.get("NAME1","").strip(),
            "buyer_addr1":     cust.get("STRAS","").strip(),
            "buyer_addr2":     f"{cust.get('PSTLZ','').strip()} {cust.get('ORT01','').strip()}".strip(),
            "buyer_country":   cust.get("LAND1","").strip(),
            "items":           items,
            # User ergänzt:
            "lut_arn":         "",
            "port_of_discharge": "",
            "final_destination": "",
            "case_ref":        "CASE NO - 01 TO 08",
            "goods_desc":      "AUTOMOTIVE PARTS A",
            "total_cases":     8,
            "pallet_size":     "800 X 600 X 380 MM",
            "pallets":         [],
        }
    finally:
        try: conn.close()
        except: pass


def india_export_generate(task: dict, payload: dict) -> dict:
    """
    Erzeugt India Export Invoice Excel (INVOICE/PL/EVD).
    payload enthält alle Felder aus india_export_read_invoice + pallets + optionale Überschreibungen.
    Gibt base64-kodiertes Excel zurück.
    """
    import base64
    try:
        payload = _enrich_pallet_data(payload)
        xls_bytes = _india_export_excel_bytes(payload)
        inv_no    = str(payload.get("invoice_no","export")).replace("/","_")
        filename  = f"India_Export_{inv_no}.xlsx"
        return {
            "status":   "ok",
            "filename": filename,
            "data":     base64.b64encode(xls_bytes).decode("ascii"),
            "size":     len(xls_bytes),
        }
    except Exception as exc:
        log.error("india_export_generate: %s", exc, exc_info=True)
        return {"status": "error", "message": str(exc)}

def india_export_kna1_sync(task: dict, payload: dict) -> dict:
    """
    Fragt KNA1 für eine Liste von KUNNR-Nummern ab und gibt
    ein Mapping kunnr → {land1, ort01, name1} zurück.
    Wird genutzt um bestehende sales_runs nachträglich mit Kundenstammdaten anzureichern.
    """
    sap_auth  = payload.get("_sap_auth") or {}
    kunnr_list = payload.get("kunnr_list") or []
    if not kunnr_list:
        return {"status": "ok", "kna1": {}, "count": 0}

    conn = None
    conn_owned = False
    try:
        try:
            conn = _rfc_connection_with_auth(sap_auth)
            conn_owned = True
        except Exception as _e:
            log.warning("KNA1-Sync: Kein S_RFC für RFCPING (%s) → Fallback Service-Account.", _e)
            conn = _rfc_connection()   # Service-Account aus .env
        kna1_idx: dict = {}
        # In Chunks à 80 abfragen (OR-Bedingungen)
        for i in range(0, len(kunnr_list), 80):
            chunk = kunnr_list[i:i + 80]
            try:
                rows = _rfc_read(conn, "KNA1",
                                 ["KUNNR", "NAME1", "LAND1", "ORT01", "STRAS", "PSTLZ"],
                                 _or_conds("KUNNR", chunk), maxrows=5000)
                for k in rows:
                    kn = k.get("KUNNR", "").strip()
                    if kn:
                        kna1_idx[kn] = {
                            "name1": k.get("NAME1", "").strip(),
                            "land1": k.get("LAND1", "").strip(),
                            "ort01": k.get("ORT01", "").strip(),
                            "stras": k.get("STRAS", "").strip(),
                            "pstlz": k.get("PSTLZ", "").strip(),
                        }
            except Exception as exc:
                log.warning("KNA1-Sync Chunk %d: %s", i, exc)

        log.info("KNA1-Sync: %d Kunden geladen (von %d angefragt)", len(kna1_idx), len(kunnr_list))
        return {"status": "ok", "kna1": kna1_idx, "count": len(kna1_idx)}
    except Exception as exc:
        log.error("india_export_kna1_sync: %s", exc, exc_info=True)
        return {"status": "error", "message": str(exc)}
    finally:
        if conn:
            try: conn.close()
            except: pass


# ---------------------------------------------------------------------------
# IC-KONSOLIDIERUNG (G-240, 2026-11-25, Nutzer-Wunsch) - automatischer Abgleich
# der Schulden- und Finanzkonsolidierung zwischen den Buchungskreisen, ersetzt
# die bisher manuelle Excel-Pivot-Abstimmung ("Catensys Group IC
# Reconciliation.XLSX", Reiter Loan/AEKO/Working Capital).
#
# Kontenbereich (aus der vom Nutzer gelieferten Datei, Reiter "Kontenbereich-
# Konfig" 1:1 uebernommen) + die beiden "Beine" je Kategorie (welche Konten
# "meine Forderung/Ertrag gegenueber Partner X" sind und welche "meine
# Verbindlichkeit/Aufwand gegenueber Partner X" - diese beiden Beine werden
# gegeneinander gespiegelt): aus den vier Screenshots der bestehenden Pivot-
# Tabellen abgeleitet (Loan: oberer Pivot = Forderung, unterer = Verbindlich-
# keit; AEKO: oberer Pivot = Ertrag {751100,759200}, unterer = Aufwand
# {570200}; Working Capital: oberer Pivot = Forderung/Debitoren-Seite,
# unterer = Verbindlichkeit/Kreditoren-Seite). WICHTIG: diese Zuordnung ist
# aus den Screenshots abgeleitet, nicht vom Nutzer Konto-fuer-Konto bestaetigt
# (sein ausdruecklicher Wunsch war "leite es ab, ich pruefe es beim Testen") -
# beim ersten Live-Pull bitte die Pivot-Zuordnung gegen die bekannten
# Vormonats-Zahlen gegenchecken.
IC_KONSOLIDIERUNG_KONTEN: dict[str, tuple[str, str]] = {
    # Konto:            (Kategorie,         Leg)
    "120000": ("Loan", "forderung"),
    "120009": ("Loan", "forderung"),
    "120020": ("Loan", "forderung"),
    "120029": ("Loan", "forderung"),
    "250199": ("Loan", "forderung"),
    "420200": ("Loan", "verbindlichkeit"),
    "420249": ("Loan", "verbindlichkeit"),
    "420250": ("Loan", "verbindlichkeit"),

    "751100": ("AEKO", "ertrag"),
    "759200": ("AEKO", "ertrag"),
    "570200": ("AEKO", "aufwand"),

    "460000": ("WorkingCapital", "forderung"),
    "460020": ("WorkingCapital", "forderung"),
    "460095": ("WorkingCapital", "forderung"),
    "470030": ("WorkingCapital", "forderung"),
    "475000": ("WorkingCapital", "forderung"),
    "445000": ("WorkingCapital", "forderung"),
    "250000": ("WorkingCapital", "verbindlichkeit"),
    "250020": ("WorkingCapital", "verbindlichkeit"),
    "250090": ("WorkingCapital", "verbindlichkeit"),
    "250099": ("WorkingCapital", "verbindlichkeit"),
}

# App-Regel Z-6 (siehe zinsen.html): VV6 gehoert nicht zum Konsolidierungskreis
# - hier aus Konsistenzgruenden ebenfalls ausgeschlossen (sowohl als eigener
# Buchungskreis als auch als Partnergesellschaft).
IC_KONSOLIDIERUNG_AUSGESCHLOSSEN_BUKRS = {"VV6"}

# Je Kategorie genau 2 Beine, die sich spiegeln sollen (Reihenfolge beliebig).
IC_KONSOLIDIERUNG_LEG_PAARE = {
    "Loan":            ("forderung", "verbindlichkeit"),
    "AEKO":            ("ertrag", "aufwand"),
    "WorkingCapital":  ("forderung", "verbindlichkeit"),
}


def ic_konsolidierung_pull(task: dict, payload: dict) -> dict:
    """
    Automatischer IC-Konsolidierungs-Abgleich (G-240).

    Liest je der oben definierten ~21 IC-Konten die BSEG-Belegzeilen (ein
    RFC_READ_TABLE-Aufruf PRO Konto, WHERE-Klausel bewusst auf eine einzige
    Bedingung "HKONT = '...'" beschraenkt - dieses SAP-System verarbeitet
    mehrzeilige OPTIONS bei grossen Bewegungsdaten-Tabellen nicht zuverlaessig,
    siehe die ausfuehrliche Dokumentation dieses Verhaltens in
    copa_sales_report()/mm_invoice_report() weiter oben in dieser Datei -
    GJAHR/BUKRS/Periode werden daher client-seitig gefiltert, nicht im
    SAP-WHERE). Trading-Partner kommt aus BSEG-VBUND (siehe Kommentar in
    cockpit/customer-overdue.html: "SAP-Feld VBUND (Trading Partner)" ist das
    in diesem System bestaetigt richtige Feld). Fuer Belegwaehrung/Periode
    folgt ein kleiner BKPF-Lookup (BUKRS+BELNR+GJAHR -> MONAT, WAERS),
    gechunkt per OR-Bedingungen (wie der KNA1-Lookup in copa_sales_report()).

    Payload-Felder:
        gjahr        str   Geschaeftsjahr, z.B. "2026" (Pflicht, sonst aktuelles Jahr)
        period_bis   str   Buchungsperiode bis (01-12), kumulativ ab 01 (Default: aktueller Monat)
        comp_codes   list  optionaler Buchungskreis-Filter (leer = alle, clientseitig)
        maxrows      int   Sicherheitsgrenze je BSEG-Konto-Query (Default 20000)

    Returns:
        {
          "status": "ok",
          "categories": {
            "Loan": {"pairs": [...], "leg1": "forderung", "leg2": "verbindlichkeit"},
            "AEKO": {...}, "WorkingCapital": {...}
          },
          "meta": {"gjahr": ..., "period_bis": ..., "row_count": ..., "unmatched_bkpf": ...}
        }

        Jedes "pairs"-Element:
          {"bukrs": "...", "partner": "...", "waehrung": "...",
           "leg1_betrag": float, "leg2_betrag": float, "differenz": float,
           "abweichung": bool}
    """
    sap_auth   = payload.get("_sap_auth")
    gjahr      = str(payload.get("gjahr") or datetime.now().year).strip()
    period_bis = str(payload.get("period_bis") or datetime.now().month).zfill(2)
    maxrows    = int(payload.get("maxrows", 20000))

    raw_codes = payload.get("comp_codes", "")
    if isinstance(raw_codes, list):
        comp_filter = {c.strip().zfill(4) if c.strip().isdigit() else c.strip()
                       for c in raw_codes if c.strip()}
    else:
        comp_filter = {c.strip().zfill(4) if c.strip().isdigit() else c.strip()
                       for c in str(raw_codes).split(",") if c.strip()}

    conn = _rfc_connection_with_auth(sap_auth)

    def _or_conds(field: str, vals: list, prefix: str = "") -> list:
        """OR-Bedingungen fuer RFC_READ_TABLE (SAIS blockt IN-Operator) -
        lokale Kopie der gleichnamigen Helper-Funktion weiter oben in dieser Datei."""
        opts = []
        for i, v in enumerate(vals):
            pfx_inner = "" if i == 0 else " OR "
            opts.append({"TEXT": pfx_inner + field + " = '" + v + "'"})
        if prefix and opts:
            opts[0]["TEXT"]  = prefix + " ( " + opts[0]["TEXT"]
            opts[-1]["TEXT"] = opts[-1]["TEXT"] + " )"
        return opts

    try:
        bseg_fields = ["BUKRS", "BELNR", "GJAHR", "BUZEI", "HKONT", "VBUND", "SHKZG", "DMBTR", "WRBTR"]
        raw_rows: list = []
        skipped_konten: list = []

        for konto, (kategorie, leg) in IC_KONSOLIDIERUNG_KONTEN.items():
            konto_padded = konto.zfill(10)
            # G-241 (2026-11-25, Live-Test-Fund): ohne GJAHR-Filter hier wurde
            # pro Konto die KOMPLETTE Beleghistorie ueber alle Geschaeftsjahre
            # und Buchungskreise gelesen (RFC_READ_TABLE kennt keinen
            # impliziten Zeitraum) - bei 21 Konten lief das in einen Timeout
            # der Bridge-Verbindung. GJAHR passt als zweite Bedingung noch
            # locker in die fuer dieses System erlaubte EINZEILIGE OPTIONS-
            # Zeile (siehe Dokumentation weiter oben in dieser Datei), reduziert
            # die gelesene Datenmenge aber drastisch (ein Jahr statt aller).
            opt = [{"TEXT": "HKONT = '" + konto_padded + "' AND GJAHR = '" + gjahr + "'"}]
            try:
                rows = _rfc_read_all(conn, "BSEG", bseg_fields, opt, page_size=5000, max_total=maxrows)
            except Exception as _e:
                _es = str(_e)
                if "TABLE_WITHOUT_DATA" in _es:
                    log.info("IC-Konsolidierung: Konto %s keine Belege (TABLE_WITHOUT_DATA).", konto)
                    continue
                log.warning("IC-Konsolidierung: Konto %s RFC-Fehler, uebersprungen: %s", konto, _e)
                skipped_konten.append({"konto": konto, "error": _es})
                continue
            for r in rows:
                r["_kategorie"] = kategorie
                r["_leg"] = leg
            raw_rows.extend(rows)

        log.info("IC-Konsolidierung: %d BSEG-Zeilen ueber %d Konten geladen.",
                 len(raw_rows), len(IC_KONSOLIDIERUNG_KONTEN))

        # Clientseitig: nur das gewaehlte Geschaeftsjahr, VV6 ausschliessen (Z-6)
        raw_rows = [r for r in raw_rows
                    if r.get("GJAHR", "").strip() == gjahr
                    and r.get("BUKRS", "").strip() not in IC_KONSOLIDIERUNG_AUSGESCHLOSSEN_BUKRS
                    and r.get("VBUND", "").strip() not in IC_KONSOLIDIERUNG_AUSGESCHLOSSEN_BUKRS]

        if comp_filter:
            raw_rows = [r for r in raw_rows if r.get("BUKRS", "").strip() in comp_filter]

        # BKPF-Lookup fuer MONAT (Buchungsperiode) + WAERS (Belegwaehrung),
        # gechunkt je (BUKRS, GJAHR)-Gruppe mit OR-Bedingungen auf BELNR
        # (analog zum RSEG/KNA1-Lookup in copa_sales_report()/mm_invoice_report()).
        bkpf_lookup: dict[tuple, dict] = {}
        from collections import defaultdict as _dd
        by_bukrs_gjahr: dict[tuple, set] = _dd(set)
        for r in raw_rows:
            by_bukrs_gjahr[(r.get("BUKRS", "").strip(), r.get("GJAHR", "").strip())].add(r.get("BELNR", "").strip())

        unmatched_bkpf = 0
        for (bukrs, gj), belnrs in by_bukrs_gjahr.items():
            belnr_list = [b for b in belnrs if b]
            for i in range(0, len(belnr_list), 80):
                chunk = belnr_list[i:i + 80]
                prefix = "GJAHR EQ '" + gj + "' AND BUKRS EQ '" + bukrs + "' AND"
                opts = _or_conds("BELNR", chunk, prefix=prefix)
                try:
                    bkpf_rows = _rfc_read(conn, "BKPF", ["BUKRS", "BELNR", "GJAHR", "MONAT", "BUDAT", "WAERS"],
                                           opts, maxrows=5000)
                except Exception as _e:
                    log.warning("IC-Konsolidierung: BKPF-Lookup BUKRS=%s GJAHR=%s fehlgeschlagen: %s",
                                bukrs, gj, _e)
                    continue
                for br in bkpf_rows:
                    key = (br.get("BUKRS", "").strip(), br.get("BELNR", "").strip(), br.get("GJAHR", "").strip())
                    bkpf_lookup[key] = {"MONAT": br.get("MONAT", "").strip(), "WAERS": br.get("WAERS", "").strip()}

        # Zusammenfuehren + Betrag mit Vorzeichen (S=Soll/+, H=Haben/-) +
        # Periodenfilter (kumulativ bis period_bis)
        enriched: list = []
        for r in raw_rows:
            key = (r.get("BUKRS", "").strip(), r.get("BELNR", "").strip(), r.get("GJAHR", "").strip())
            hdr = bkpf_lookup.get(key)
            if not hdr:
                unmatched_bkpf += 1
                continue
            monat = hdr["MONAT"].zfill(2) if hdr["MONAT"] else ""
            if monat and monat > period_bis:
                continue
            betrag = _safe_float(r.get("WRBTR") or r.get("DMBTR"))
            if r.get("SHKZG", "").strip().upper() == "H":
                betrag = -betrag
            enriched.append({
                "kategorie": r["_kategorie"],
                "leg":       r["_leg"],
                "bukrs":     r.get("BUKRS", "").strip(),
                "partner":   r.get("VBUND", "").strip() or "(ohne Partner)",
                "waehrung":  hdr["WAERS"] or "?",
                "betrag":    betrag,
            })

        # Gruppieren: (Kategorie, Leg, BuKr, Partner, Waehrung) -> Summe
        grouped: dict[tuple, float] = {}
        for e in enriched:
            gkey = (e["kategorie"], e["leg"], e["bukrs"], e["partner"], e["waehrung"])
            grouped[gkey] = grouped.get(gkey, 0.0) + e["betrag"]

        # Spiegel-Abgleich je Kategorie: Leg1[BuKr=A,Partner=B] gegen
        # Leg2[BuKr=B,Partner=A] (gleiche Waehrung) - sollte sich zu ~0 summieren.
        TOLERANZ = 0.5
        categories_out: dict = {}
        for kategorie, (leg1, leg2) in IC_KONSOLIDIERUNG_LEG_PAARE.items():
            leg1_map = {(b, p, w): amt for (k, l, b, p, w), amt in grouped.items() if k == kategorie and l == leg1}
            leg2_map = {(b, p, w): amt for (k, l, b, p, w), amt in grouped.items() if k == kategorie and l == leg2}

            pair_keys = set()
            for (b, p, w) in leg1_map:
                pair_keys.add((b, p, w))
            for (b, p, w) in leg2_map:
                pair_keys.add((p, b, w))  # gespiegelt: leg2 steht an der Partner-Position

            pairs = []
            for (bukrs, partner, waehrung) in sorted(pair_keys):
                leg1_amt = leg1_map.get((bukrs, partner, waehrung), 0.0)
                leg2_amt = leg2_map.get((partner, bukrs, waehrung), 0.0)
                diff = round(leg1_amt + leg2_amt, 2)
                pairs.append({
                    "bukrs": bukrs, "partner": partner, "waehrung": waehrung,
                    "leg1_betrag": round(leg1_amt, 2), "leg2_betrag": round(leg2_amt, 2),
                    "differenz": diff, "abweichung": abs(diff) > TOLERANZ,
                })
            categories_out[kategorie] = {"leg1": leg1, "leg2": leg2, "pairs": pairs}

        return {
            "status": "ok",
            "categories": categories_out,
            "meta": {
                "gjahr": gjahr, "period_bis": period_bis,
                "row_count": len(enriched), "bseg_row_count": len(raw_rows),
                "unmatched_bkpf": unmatched_bkpf, "skipped_konten": skipped_konten,
            },
        }
    except Exception as exc:
        log.error("ic_konsolidierung_pull: Unerwarteter Fehler: %s", exc, exc_info=True)
        return {"status": "error", "message": str(exc)}
    finally:
        try:
            conn.close()
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════════════════
# SUB-LEDGER / GL ABSTIMMUNG  (G-241, 2026-12-04)
# ══════════════════════════════════════════════════════════════════════════

def subledger_rm11_handler(task: dict, payload: dict) -> dict:
    """
    G-241 (2026-12-04): RM11 (RFSSLD00) – Differenz Nebenbuch ↔ Hauptbuch.

    Liest BSAS (ausgeglichene Debitoren-/Kreditoren-Posten) bzw. ANLC (Anlagen-
    Werte) aus SAP via RFC_READ_TABLE und vergleicht mit den Salden aus BSIS/BSAS
    auf den korrespondierenden Abstimmkonten in GLT0.

    Abstimmkonten-Mapping je Art (payload.recon_type):
      D → Abstimmkonto aus KNA1/KNB1 (Feld AKONT) – Standard: 140000
      K → Abstimmkonto aus LFB1 (Feld AKONT)       – Standard: 160000
      A → Abstimmkonto aus T095 (Feld KTKON)        – Standard: 080000-084999
      ALL → alle drei Arten

    Payload:  bukrs, recon_type (D/K/A/ALL), key_date, currency, diffs_only
    Returns:  { status, items: [{art, recon_konto, bezeichnung,
                                  nebenbuch, hauptbuch, differenz}] }
    """
    from datetime import datetime as _dt

    sap_auth    = payload.get("_sap_auth")
    bukrs       = str(payload.get("bukrs") or "0334").strip().zfill(4)
    recon_type  = str(payload.get("recon_type") or "ALL").upper()
    key_date    = str(payload.get("key_date") or _dt.now().strftime("%Y-%m-%d")).strip()
    currency    = str(payload.get("currency") or "LC").upper()
    diffs_only  = bool(payload.get("diffs_only", True))

    # SAP-Datumsformat YYYYMMDD
    sap_date = key_date.replace("-", "")
    gjahr    = sap_date[:4]

    conn = _rfc_connection_with_auth(sap_auth)
    items: list = []

    def _read_glt0_saldo(konto: str) -> float:
        """GLT0: Summe aller Perioden bis zum Stichtag-Monat."""
        konto10 = konto.strip().zfill(10)
        monat   = int(sap_date[4:6]) if len(sap_date) >= 6 else 12
        try:
            rows = _rfc_read_all(
                conn, "GLT0",
                ["BUKRS", "RACCT", "RYEAR", "RPMAX", "HSL01", "HSL02", "HSL03",
                 "HSL04", "HSL05", "HSL06", "HSL07", "HSL08", "HSL09", "HSL10",
                 "HSL11", "HSL12", "HSLVT"],
                [{"TEXT": f"BUKRS = '{bukrs}' AND RACCT = '{konto10}' AND RYEAR = '{gjahr}'"}],
                page_size=100, max_total=200,
            )
            if not rows:
                return 0.0
            # Vortrag + Perioden 1..monat aufsummieren
            total = 0.0
            for r in rows:
                try:
                    total += float(str(r.get("HSLVT") or "0").replace(",", "."))
                except Exception:
                    pass
                for p in range(1, monat + 1):
                    try:
                        total += float(str(r.get(f"HSL{p:02d}") or "0").replace(",", "."))
                    except Exception:
                        pass
            return total
        except Exception as e:
            log.warning("RM11: GLT0-Lese-Fehler Konto %s: %s", konto, e)
            return 0.0

    def _read_nebenbuch_saldo_dk(tabelle: str, akont_feld: str,
                                  recon_konten: list[str]) -> dict[str, float]:
        """
        Liest BSIK/BSAK (Kreditoren) oder BSID/BSAD (Debitoren) und summiert
        die Salden je Abstimmkonto (AKONT aus LFB1/KNB1).
        Strategie: RFC_READ_TABLE auf BSIK/BSID (offene Posten) →
        zugehöriges Abstimmkonto kommt aus der Stammdatentabelle.
        Vereinfachung: wir lesen BSEG WHERE BUKRS+GJAHR+HKONT (Abstimmkonto)
        und summieren DMBTR (Hauswährung) gemäß SHKZG (H=Haben=negativ).
        """
        saldo_per_konto: dict[str, float] = {}
        for konto in recon_konten:
            konto10 = konto.strip().zfill(10)
            try:
                rows = _rfc_read_all(
                    conn, "BSEG",
                    ["BUKRS", "BELNR", "GJAHR", "HKONT", "SHKZG", "DMBTR"],
                    [{"TEXT": f"BUKRS = '{bukrs}' AND HKONT = '{konto10}' AND GJAHR = '{gjahr}'"}],
                    page_size=5000, max_total=50000,
                )
                saldo = 0.0
                for r in rows:
                    try:
                        betrag = float(str(r.get("DMBTR") or "0").replace(",", "."))
                        if str(r.get("SHKZG", "")).strip() == "H":
                            betrag = -betrag
                        saldo += betrag
                    except Exception:
                        pass
                saldo_per_konto[konto] = saldo
            except Exception as e:
                _es = str(e)
                if "TABLE_WITHOUT_DATA" not in _es:
                    log.warning("RM11: BSEG-Lese-Fehler Konto %s: %s", konto, e)
                saldo_per_konto[konto] = 0.0
        return saldo_per_konto

    # ── Abstimmkonten aus SAP ermitteln ──────────────────────────────────
    recon_konten_d: list[str] = []
    recon_konten_k: list[str] = []
    recon_konten_a: list[str] = []

    if recon_type in ("D", "ALL"):
        # KNB1: Debitoren-Stamm → AKONT
        try:
            rows_knb1 = _rfc_read_all(
                conn, "KNB1", ["BUKRS", "KUNNR", "AKONT"],
                [{"TEXT": f"BUKRS = '{bukrs}'"}],
                page_size=5000, max_total=100000,
            )
            recon_konten_d = list({r.get("AKONT", "").strip() for r in rows_knb1 if r.get("AKONT", "").strip()})
        except Exception as e:
            log.warning("RM11: KNB1-Lese-Fehler: %s", e)
            recon_konten_d = ["140000", "141000"]

    if recon_type in ("K", "ALL"):
        # LFB1: Kreditoren-Stamm → AKONT
        try:
            rows_lfb1 = _rfc_read_all(
                conn, "LFB1", ["BUKRS", "LIFNR", "AKONT"],
                [{"TEXT": f"BUKRS = '{bukrs}'"}],
                page_size=5000, max_total=100000,
            )
            recon_konten_k = list({r.get("AKONT", "").strip() for r in rows_lfb1 if r.get("AKONT", "").strip()})
        except Exception as e:
            log.warning("RM11: LFB1-Lese-Fehler: %s", e)
            recon_konten_k = ["160000", "161000"]

    if recon_type in ("A", "ALL"):
        # T095: Anlagen-Abstimmkonten
        try:
            rows_t095 = _rfc_read_all(
                conn, "T095", ["BUKRS", "KTKON"],
                [{"TEXT": f"BUKRS = '{bukrs}'"}],
                page_size=1000, max_total=5000,
            )
            recon_konten_a = list({r.get("KTKON", "").strip() for r in rows_t095 if r.get("KTKON", "").strip()})
        except Exception as e:
            log.warning("RM11: T095-Lese-Fehler: %s", e)
            recon_konten_a = ["080000", "084100"]

    # Kontobezeichnungen aus SKB1
    skat_lookup: dict[str, str] = {}
    all_konten = recon_konten_d + recon_konten_k + recon_konten_a
    if all_konten:
        try:
            chunk = all_konten[:30]  # RFC_READ_TABLE Zeilenlimit
            cond_parts = [f"SAKNR = '{k.strip().zfill(10)}'" for k in chunk]
            cond = " OR ".join(cond_parts)
            rows_skat = _rfc_read_all(
                conn, "SKAT", ["SAKNR", "TXT50"],
                [{"TEXT": f"SPRAS = 'D' AND KTOPL = 'INT' AND ( {cond} )"}],
                page_size=200, max_total=200,
            )
            for r in rows_skat:
                skat_lookup[r.get("SAKNR", "").strip().lstrip("0")] = r.get("TXT50", "").strip()
        except Exception as e:
            log.warning("RM11: SKAT-Lese-Fehler: %s", e)

    # ── Vergleich berechnen ───────────────────────────────────────────────
    art_config = []
    if recon_type in ("D", "ALL"):
        art_config.append(("D", recon_konten_d))
    if recon_type in ("K", "ALL"):
        art_config.append(("K", recon_konten_k))
    if recon_type in ("A", "ALL"):
        art_config.append(("A", recon_konten_a))

    for art, konten in art_config:
        nebenbuch_map = _read_nebenbuch_saldo_dk("BSEG", "AKONT", konten)
        for konto in konten:
            nb_saldo = nebenbuch_map.get(konto, 0.0)
            gl_saldo = _read_glt0_saldo(konto)
            diff     = round(nb_saldo - gl_saldo, 2)
            if diffs_only and abs(diff) < 0.01:
                continue
            bezeichnung = skat_lookup.get(konto.lstrip("0"), "")
            items.append({
                "art":          art,
                "recon_konto":  konto,
                "bezeichnung":  bezeichnung,
                "nebenbuch":    round(nb_saldo, 2),
                "hauptbuch":    round(gl_saldo, 2),
                "differenz":    diff,
            })

    log.info("RM11: BK %s, %d Abstimmkonten analysiert, %d Ergebnisse (diffs_only=%s).",
             bukrs, len(all_konten), len(items), diffs_only)
    return {"status": "ok", "items": items}


def subledger_grni_handler(task: dict, payload: dict) -> dict:
    """
    G-241 rev.2 (2026-12-04): MR11 GR/IR – offene WE/RE-Positionen.

    Spiegelt SAP-Transaktion MR11 (Maintain GR/IR Clearing Account):
    Liest Einkaufsbelege (EKKO) für den Buchungskreis und liest dann die
    Warenbewegungshistorie (EKBE) je Bestellposition.

    Für jede Bestellposition wird berechnet:
      WE-Wert  = Summe WRBTR wo BEWTP='E' (Wareneingänge, inkl. Stornos)
      RE-Wert  = Summe WRBTR wo BEWTP='Q' (Rechnungseingänge, inkl. Stornos)
      Differenz = WE-Wert - RE-Wert

    Positionen mit abs(Differenz) >= min_amt werden zurückgegeben.

    Payload:  bukrs, po_date_from (YYYY-MM-DD), po_date_to (YYYY-MM-DD),
              key_date (YYYY-MM-DD), lifnr (optional), min_amt (EUR)
    Returns:  { status, items: [{ebeln, ebelp, po_datum, lieferant,
                                  material, kurztext, menge_we, menge_re,
                                  diff_menge, we_wert, re_wert, diff_wert, alter}] }
    """
    from datetime import datetime as _dt, date as _date

    sap_auth     = payload.get("_sap_auth")
    bukrs        = str(payload.get("bukrs") or "0334").strip().zfill(4)
    key_date     = str(payload.get("key_date") or _dt.now().strftime("%Y-%m-%d")).strip()
    min_amt      = float(payload.get("min_amt") or 0.01)
    lifnr_filter = str(payload.get("lifnr") or "").strip()

    # PO-Datumsbereich (Standard: letzte 2 Jahre bis Stichtag)
    try:
        kd = _dt.strptime(key_date, "%Y-%m-%d").date()
    except Exception:
        kd = _date.today()

    raw_from = payload.get("po_date_from") or ""
    raw_to   = payload.get("po_date_to")   or ""
    po_from  = raw_from.replace("-", "") if raw_from else str(kd.year - 1) + "0101"
    po_to    = raw_to.replace("-", "")   if raw_to   else kd.strftime("%Y%m%d")

    sap_key_date = kd.strftime("%Y%m%d")

    conn = _rfc_connection_with_auth(sap_auth)
    items: list = []
    from collections import defaultdict as _dd

    # ── Schritt 1: WERKS-Liste für Buchungskreis via T001K ───────────────
    # T001K: Bewertungskreise (BWKEY = WERKS in Standard-ECC, BUKRS-Zuordnung).
    # EKBE hat ein WERKS-Feld → direkter BK-Filter über WERKS möglich.
    # (EKKO hat kein zuverlässiges BUKRS-Feld in diesem SAP-System.)
    werks_list: list[str] = []
    try:
        rows_t001k = _rfc_read_all(
            conn, "T001K",
            ["BWKEY", "BUKRS"],
            [{"TEXT": f"BUKRS = '{bukrs}'"}],
            page_size=500, max_total=1000,
        )
        werks_list = [r.get("BWKEY", "").strip() for r in rows_t001k if r.get("BWKEY", "").strip()]
    except Exception as e:
        log.warning("GRNI: T001K-Lese-Fehler: %s", e)

    _debug = {"bukrs": bukrs, "werks": werks_list, "po_from": po_from, "po_to": po_to}
    log.info("GRNI: T001K → %d WERKS für BK %s: %s", len(werks_list), bukrs, werks_list)

    # ── Schritt 2: EKBE – EINE RFC-Abfrage je WERKS (kein OR!) ───────────
    # Dieses SAP-System blockiert "AND ( WERKS = 'x' OR WERKS = 'y' )" als
    # "verdächtige WHERE-Bedingung". Lösung: separater _rfc_read_all-Aufruf
    # pro WERKS. BUDAT-Bereich: 3 Jahre zurück (kein po_from auf BUDAT-Ebene,
    # da po_from das Bestelldatum ist, nicht das WE-Datum).
    from datetime import timedelta as _td
    budat_min = (kd - _td(days=3*366)).strftime("%Y%m%d")

    ekbe_rows: list = []
    ekbe_fields = ["EBELN", "EBELP", "BEWTP", "BWART",
                   "BUDAT", "MENGE", "WRBTR", "DMBTR", "MATNR", "WERKS"]

    if werks_list:
        for w in werks_list:
            # Je Werk ein einfacher AND-Filter, kein OR → kein Sicherheitsfehler
            cond = f"BUDAT >= '{budat_min}' AND BUDAT <= '{sap_key_date}' AND WERKS = '{w}'"
            try:
                rows = _rfc_read_all(conn, "EKBE", ekbe_fields,
                                     [{"TEXT": cond}],
                                     page_size=5000, max_total=100000)
                ekbe_rows.extend(rows)
            except Exception as e:
                if "TABLE_WITHOUT_DATA" not in str(e):
                    log.warning("GRNI: EKBE-WERKS-Fehler (WERKS=%s): %s", w, e)
    else:
        log.warning("GRNI: Keine WERKS für BK %s – Fallback ohne WERKS-Filter.", bukrs)
        try:
            ekbe_rows = _rfc_read_all(
                conn, "EKBE", ekbe_fields,
                [{"TEXT": f"BUDAT >= '{budat_min}' AND BUDAT <= '{sap_key_date}'"}],
                page_size=5000, max_total=50000)
        except Exception as e:
            log.warning("GRNI: EKBE-Fallback-Fehler: %s", e)

    _debug["ekbe_rows"] = len(ekbe_rows)
    log.info("GRNI: %d EKBE-Zeilen gelesen.", len(ekbe_rows))

    if not ekbe_rows:
        return {"status": "ok", "items": [], "_debug": _debug}

    # ── Schritt 3: Aggregation ALLER EKBE-Zeilen (ohne EKKO-Filter) ────────
    # Erst alles aggregieren, dann nur die Diff-EBELNs einzeln aus EKKO
    # laden. Das vermeidet 900+ OR-Chunk-Abfragen auf EKKO (die alle mit
    # "DB_Error: Der Parser lieferte den Fehler" scheitern).
    agg: dict = _dd(lambda: {
        "we_wert": 0.0, "re_wert": 0.0,
        "we_menge": 0.0, "re_menge": 0.0,
        "budat_last": "", "matnr": "", "werks": "",
    })
    for r in ekbe_rows:
        ebeln = r.get("EBELN", "").strip()
        ebelp = r.get("EBELP", "").strip()
        if not ebeln:
            continue
        bewtp = r.get("BEWTP", "").strip()
        budat = r.get("BUDAT", "").strip()
        wrbtr_raw = str(r.get("WRBTR") or r.get("DMBTR") or "0")
        menge_raw = str(r.get("MENGE") or "0")
        try:
            wrbtr = float(wrbtr_raw.replace(",", "."))
            menge = float(menge_raw.replace(",", "."))
        except Exception:
            wrbtr, menge = 0.0, 0.0
        key = (ebeln, ebelp)
        if budat > agg[key]["budat_last"]: agg[key]["budat_last"] = budat
        if r.get("MATNR"): agg[key]["matnr"] = r.get("MATNR", "").strip()
        if r.get("WERKS"): agg[key]["werks"] = r.get("WERKS", "").strip()
        if bewtp == "E":
            agg[key]["we_wert"]  += wrbtr
            agg[key]["we_menge"] += menge
        elif bewtp == "Q":
            agg[key]["re_wert"]  += wrbtr
            agg[key]["re_menge"] += menge

    # ── Schritt 4: Diff-EBELNs ermitteln ────────────────────────────────
    diff_ebelns = {k[0] for k, v in agg.items()
                   if abs(v["we_wert"] - v["re_wert"]) >= min_amt}
    _debug["agg_total"]   = len(agg)
    _debug["diff_ebelns"] = len(diff_ebelns)
    log.info("GRNI: %d (EBELN,EBELP) aggregiert, %d Diff-EBELNs (min_amt=%.2f)",
             len(agg), len(diff_ebelns), min_amt)

    # ── Schritt 5: EKKO einzeln pro Diff-EBELN (KEIN OR!) ───────────────
    # Dieses SAP blockiert auch "EBELN='x' OR EBELN='y'" ohne Klammern.
    # Nur Single-EBELN-Queries laufen sicher: "EBELN = 'xxxxxxxxxx'".
    # Da diff_ebelns typischerweise klein ist (<50), sind die Einzelabfragen
    # performant genug.
    ekko_map: dict = {}
    for ebeln in diff_ebelns:
        try:
            rows_ekko = _rfc_read_all(
                conn, "EKKO", ["EBELN", "EKORG", "LIFNR", "BEDAT"],
                [{"TEXT": f"EBELN = '{ebeln}'"}],
                page_size=10, max_total=50)
            for r in rows_ekko:
                ebeln_k = r.get("EBELN", "").strip()
                bedat   = r.get("BEDAT", "").strip()
                if po_from <= bedat <= po_to:
                    ekko_map[ebeln_k] = r
                elif not po_from and not po_to:
                    ekko_map[ebeln_k] = r
        except Exception as e:
            log.warning("GRNI: EKKO-Einzelfehler (EBELN=%s): %s", ebeln, e)

    # Optional: Lieferantenfilter client-seitig
    if lifnr_filter:
        ekko_map = {k: v for k, v in ekko_map.items()
                    if v.get("LIFNR", "").strip() == lifnr_filter}

    _debug["ekko_filtered"] = len(ekko_map)
    log.info("GRNI: %d Bestellungen nach PO-Datum-Filter.", len(ekko_map))

    # EBELNs außerhalb des PO-Datumfilters aus agg entfernen
    if po_from or po_to:
        agg = {k: v for k, v in agg.items() if k[0] in ekko_map}

    # ── Schritt 6: EKPO – Kurztext, einzeln pro EBELN ───────────────────
    ekpo_map: dict = {}
    for ebeln in {k[0] for k in agg.keys()}:
        try:
            rows_ekpo = _rfc_read_all(
                conn, "EKPO", ["EBELN", "EBELP", "MATNR", "TXZ01", "WERKS"],
                [{"TEXT": f"EBELN = '{ebeln}'"}],
                page_size=100, max_total=500)
            for r in rows_ekpo:
                ekpo_map[(r["EBELN"].strip(), r["EBELP"].strip())] = r
        except Exception as e:
            log.warning("GRNI: EKPO-Einzelfehler (EBELN=%s): %s", ebeln, e)

    # ── Schritt 7: LFA1 – Lieferantennamen, einzeln pro LIFNR ───────────
    lifnr_set = {v.get("LIFNR", "").strip() for v in ekko_map.values()
                 if v.get("LIFNR", "").strip()}
    lfa1_map: dict[str, str] = {}
    for lifnr in lifnr_set:
        try:
            rows_lfa1 = _rfc_read_all(conn, "LFA1", ["LIFNR", "NAME1"],
                [{"TEXT": f"LIFNR = '{lifnr}'"}], page_size=10, max_total=50)
            for r in rows_lfa1:
                lfa1_map[r.get("LIFNR", "").strip()] = r.get("NAME1", "").strip()
        except Exception as e:
            log.warning("GRNI: LFA1-Fehler (LIFNR=%s): %s", lifnr, e)

    # ── Schritt 8: Differenz-Items zusammenstellen ───────────────────────
    for (ebeln, ebelp), vals in agg.items():
        diff_wert  = round(vals["we_wert"] - vals["re_wert"], 2)
        diff_menge = round(vals["we_menge"] - vals["re_menge"], 3)
        if abs(diff_wert) < min_amt:
            continue
        ekko_info = ekko_map.get(ebeln, {})
        ekpo_info = ekpo_map.get((ebeln, ebelp), {})
        lifnr     = ekko_info.get("LIFNR", "").strip()
        lieferant = lfa1_map.get(lifnr, lifnr)
        matnr     = (ekpo_info.get("MATNR") or vals["matnr"] or "").strip()
        kurztext  = (ekpo_info.get("TXZ01") or "").strip()
        werks     = (ekpo_info.get("WERKS") or vals["werks"] or "").strip()
        bedat_sap = ekko_info.get("BEDAT", "").strip()
        po_datum  = (f"{bedat_sap[:4]}-{bedat_sap[4:6]}-{bedat_sap[6:]}"
                     if len(bedat_sap) == 8 else bedat_sap)
        budat_last = vals["budat_last"]
        try:
            alter = (kd - _dt.strptime(budat_last, "%Y%m%d").date()).days
        except Exception:
            alter = 0
        items.append({
            "ebeln": ebeln, "ebelp": ebelp, "po_datum": po_datum,
            "lieferant": lieferant, "material": matnr, "kurztext": kurztext,
            "werk": werks,
            "menge_we":  round(vals["we_menge"], 3),
            "menge_re":  round(vals["re_menge"], 3),
            "diff_menge": diff_menge,
            "we_wert":   round(vals["we_wert"], 2),
            "re_wert":   round(vals["re_wert"], 2),
            "diff_wert": diff_wert,
            "alter":     alter,
        })

    items.sort(key=lambda x: abs(x["diff_wert"]), reverse=True)
    log.info("GRNI: BK %s, %d Positionen mit WE/RE-Differenz (min_amt=%.2f). Debug=%s",
             bukrs, len(items), min_amt, _debug)
    return {"status": "ok", "items": items, "_debug": _debug}


def subledger_mb5l_handler(task: dict, payload: dict) -> dict:
    """
    G-241 MB5L (2026-12-04): List of Stock Values – Materialbestandswerte vs. GL-Konten.

    Spiegelt SAP-Transaktion MB5L (RM07MBST / SAPLKKBL):
      MM-Seite   = Summe MBEW.SALK3 je Bewertungsklasse (BKLAS) für BWKEY des BK
      GL-Seite   = GLT0-Saldo der korrespondierenden Bestandskonten (BSX-Konten)
      Differenz  = MM-Seite - GL-Seite   (sollte 0 sein)

    Konten-Mapping:
      T001  BUKRS → KTOPL
      T030  KTOPL + KTOSL='BSX' + BKLAS → KONTS (Bestandskonto)
      T001K BUKRS → BWKEY (Bewertungskreis = Werk)
      MBEW  BWKEY + MATNR → BKLAS + SALK3 (aktueller Bestandswert in HW)

    Payload:  bukrs, key_date (YYYY-MM-DD), diffs_only (bool)
    Returns:  { status, items: [{gl_konto, bklas, bezeichnung,
                                  mm_wert, gl_wert, differenz, waers}],
                _debug: {...} }
    """
    from datetime import datetime as _dt

    sap_auth  = payload.get("_sap_auth")
    bukrs     = str(payload.get("bukrs") or "0334").strip().zfill(4)
    key_date  = str(payload.get("key_date") or _dt.now().strftime("%Y-%m-%d")).strip()
    diffs_only = bool(payload.get("diffs_only", False))

    try:
        kd = _dt.strptime(key_date, "%Y-%m-%d")
    except Exception:
        kd = _dt.now()
    gjahr  = str(kd.year)
    monat  = kd.month

    conn  = _rfc_connection_with_auth(sap_auth)
    items: list = []
    _debug: dict = {"bukrs": bukrs, "key_date": key_date}

    # ── Schritt 1: BWKEY-Liste für Buchungskreis via T001K ───────────────
    bwkey_list: list[str] = []
    try:
        rows_t001k = _rfc_read_all(
            conn, "T001K", ["BWKEY", "BUKRS"],
            [{"TEXT": f"BUKRS = '{bukrs}'"}],
            page_size=500, max_total=1000,
        )
        bwkey_list = [r.get("BWKEY", "").strip() for r in rows_t001k if r.get("BWKEY", "").strip()]
    except Exception as e:
        log.warning("MB5L: T001K-Fehler: %s", e)
    _debug["bwkey"] = bwkey_list
    log.info("MB5L: BK %s → %d BWKEY: %s", bukrs, len(bwkey_list), bwkey_list)

    if not bwkey_list:
        return {"status": "ok", "items": [], "_debug": _debug}

    # ── Schritt 2: Kontenplan (KTOPL) aus T001 ───────────────────────────
    ktopl = "INT"
    try:
        rows_t001 = _rfc_read_all(
            conn, "T001", ["BUKRS", "KTOPL"],
            [{"TEXT": f"BUKRS = '{bukrs}'"}],
            page_size=10, max_total=10,
        )
        if rows_t001:
            ktopl = rows_t001[0].get("KTOPL", "INT").strip() or "INT"
    except Exception as e:
        log.warning("MB5L: T001-Fehler: %s", e)
    _debug["ktopl"] = ktopl

    # ── Schritt 3: BSX-Bestandskonten aus T030 ───────────────────────────
    # T030: Automatische Kontenfindung – KTOSL='BSX' = Wareneingang/Bestandsbuchung
    bklas_to_konto: dict[str, str] = {}
    try:
        rows_t030 = _rfc_read_all(
            conn, "T030", ["KTOPL", "KTOSL", "BKLAS", "KONTS"],
            [{"TEXT": f"KTOPL = '{ktopl}' AND KTOSL = 'BSX'"}],
            page_size=500, max_total=2000,
        )
        for r in rows_t030:
            bk = r.get("BKLAS", "").strip()
            ko = r.get("KONTS", "").strip()
            if bk and ko:
                bklas_to_konto[bk] = ko
    except Exception as e:
        log.warning("MB5L: T030-Fehler: %s", e)
    _debug["bklas_konten"] = len(bklas_to_konto)
    log.info("MB5L: %d BSX-Konten aus T030 (KTOPL=%s).", len(bklas_to_konto), ktopl)

    # ── Schritt 4: MBEW lesen – Materialbestandswerte ─────────────────────
    # MBEW: BWKEY (Bewertungskreis), MATNR, BKLAS (Bewertungsklasse),
    #       SALK3 (Bestandswert HW gesamt), LBKUM (Bestandsmenge bewertend)
    # WICHTIG: Wie bei EKBE – kein OR und KEINE Klammern um WHERE-Bedingung!
    # Ein RFC-Aufruf je BWKEY → "BWKEY = 'C095'" (kein "( BWKEY = 'C095' )")
    mbew_rows: list = []
    for w in bwkey_list:
        cond = f"BWKEY = '{w}'"   # kein Klammer-Wrapper!
        try:
            rows = _rfc_read_all(
                conn, "MBEW",
                ["BWKEY", "MATNR", "BKLAS", "LBKUM", "SALK3", "WAERS"],
                [{"TEXT": cond}],
                page_size=5000, max_total=200000,
            )
            mbew_rows.extend(rows)
            log.info("MB5L: MBEW BWKEY=%s → %d Zeilen.", w, len(rows))
        except Exception as e:
            # Alle Fehler loggen (auch TABLE_WITHOUT_DATA), damit wir sehen was passiert
            log.warning("MB5L: MBEW-Fehler BWKEY=%s: %s", w, e)
    _debug["mbew_rows"] = len(mbew_rows)
    log.info("MB5L: %d MBEW-Zeilen gesamt.", len(mbew_rows))

    # ── Schritt 5: MM-Seite aggregieren je Bestandskonto ─────────────────
    from collections import defaultdict as _dd
    mm_by_konto: dict[str, float] = _dd(float)
    bklas_by_konto: dict[str, list] = _dd(list)
    waers_by_konto: dict[str, str] = {}

    for r in mbew_rows:
        bklas = r.get("BKLAS", "").strip()
        konto = bklas_to_konto.get(bklas, "")
        if not konto:
            continue
        salk3_raw = str(r.get("SALK3") or "0")
        try:
            salk3 = float(salk3_raw.replace(",", "."))
        except Exception:
            salk3 = 0.0
        mm_by_konto[konto] += salk3
        if bklas not in bklas_by_konto[konto]:
            bklas_by_konto[konto].append(bklas)
        if not waers_by_konto.get(konto):
            waers_by_konto[konto] = r.get("WAERS", "").strip()

    # ── Schritt 6: Kontobezeichnungen aus SKAT (je Konto einzeln, kein OR!) ─
    # SKAT: verdächtige WHERE-Bedingung bei "AND ( SAKNR = '...' OR ... )"
    # Lösung: ein Aufruf je Konto, kein Klammer-Wrapper.
    # KTOPL kommt aus T001 (hier: 'ZIKR', NICHT hardcoded 'INT')
    skat_lookup: dict[str, str] = {}
    all_konten = list(mm_by_konto.keys())
    for k in all_konten[:30]:
        k10 = k.strip().zfill(10)
        cond = f"SPRAS = 'D' AND KTOPL = '{ktopl}' AND SAKNR = '{k10}'"
        try:
            rows_skat = _rfc_read_all(
                conn, "SKAT", ["SAKNR", "TXT50"],
                [{"TEXT": cond}],
                page_size=5, max_total=5,
            )
            for r in rows_skat:
                skat_lookup[r.get("SAKNR", "").strip().lstrip("0")] = r.get("TXT50", "").strip()
        except Exception as e:
            log.warning("MB5L: SKAT-Fehler Konto %s: %s", k, e)

    # ── Schritt 7: GL-Seite aus GLT0 ─────────────────────────────────────
    def _gl_saldo(konto: str) -> float:
        konto10 = konto.strip().zfill(10)
        try:
            rows = _rfc_read_all(
                conn, "GLT0",
                ["BUKRS", "RACCT", "RYEAR", "RPMAX",
                 "HSLVT"] + [f"HSL{p:02d}" for p in range(1, 13)],
                [{"TEXT": f"BUKRS = '{bukrs}' AND RACCT = '{konto10}' AND RYEAR = '{gjahr}'"}],
                page_size=50, max_total=50,
            )
            total = 0.0
            for r in rows:
                try:
                    total += float(str(r.get("HSLVT") or "0").replace(",", "."))
                except Exception:
                    pass
                for p in range(1, monat + 1):
                    try:
                        total += float(str(r.get(f"HSL{p:02d}") or "0").replace(",", "."))
                    except Exception:
                        pass
            return total
        except Exception as e:
            log.warning("MB5L: GLT0-Fehler Konto %s: %s", konto, e)
            return 0.0

    # ── Schritt 8: Ergebnis zusammenstellen ──────────────────────────────
    for konto, mm_wert in mm_by_konto.items():
        gl_wert  = _gl_saldo(konto)
        differenz = round(mm_wert - gl_wert, 2)
        if diffs_only and abs(differenz) < 0.01:
            continue
        bezeichnung = skat_lookup.get(konto.lstrip("0"), "")
        bklas_str   = ", ".join(sorted(bklas_by_konto.get(konto, [])))
        items.append({
            "gl_konto":    konto,
            "bklas":       bklas_str,
            "bezeichnung": bezeichnung,
            "mm_wert":     round(mm_wert, 2),
            "gl_wert":     round(gl_wert, 2),
            "differenz":   differenz,
            "waers":       waers_by_konto.get(konto, ""),
        })

    items.sort(key=lambda x: abs(x["differenz"]), reverse=True)
    log.info("MB5L: BK %s, %d Konten, %d Ergebnisse (diffs_only=%s). Debug=%s",
             bukrs, len(all_konten), len(items), diffs_only, _debug)
    return {"status": "ok", "items": items, "_debug": _debug}


# ---------------------------------------------------------------------------
# Handler-Dispatch-Tabelle
# ---------------------------------------------------------------------------
HANDLERS: dict[tuple[str, str], callable] = {
    ("BAPI", "BAPI_ACC_DOCUMENT_POST"):      bapi_acc_document_post,
    ("BAPI", "BAPI_ACC_DOCUMENT_REV"):       bapi_acc_document_rev,
    ("BAPI", "COST_ALLOC_EINGANG"):          cost_allocation_eingang,
    ("BAPI", "BAPI_INCOMINGINVOICE_CREATE"): bapi_incominginvoice_create,
    ("BAPI", "FBL1N"):                   bapi_vendor_open_items,
    ("BAPI", "FBL5N"):                   bapi_customer_open_items,
    ("BAPI", "AR_OVERDUE_SYNC"):         batch_fbl5n_ar_aging,
    ("BAPI", "AR_OVERDUE_CALC_DUE"):     calc_ar_due_dates,
    ("BAPI", "RFC_PING"):                rfc_ping,
    ("BAPI", "RFC_GET_FUNCTION_INTERFACE"): rfc_get_function_interface,
    ("SQL",  "FBL5N"):                   sql_customer_open_items,
    ("SQL",  "ASE_PING"):                sql_ping,
    ("SQL",  "MB51"):                    sql_mb51,
    ("SQL",  "RST_DOC_LOOKUP"):          sql_rst_doc_lookup,
    ("*",    "MB51"):                    sql_mb51,
    ("Queue","SD_INVOICE"):              queue_sd_invoice_create,
    ("BAPI", "SD_INVOICE"):              bapi_sd_invoice_create,
    ("BAPI", "SD_INVOICE_MULTI"):        bapi_sd_invoice_create_multi,
    ("GUI",  "SD_INVOICE"):              gui_sd_invoice_create,
    ("GUI",  "SD_INVOICE_MULTI"):        gui_sd_invoice_create_multi,
    ("GUI",  "SD_INVOICE_FROM_EXCEL"):   gui_sd_invoice_from_excel,
    ("GUI",  "SD_EXT_INVOICE_MULTI"):   gui_sd_ext_invoice_create_multi,
    ("GUI",  "EXT_INVOICE_PDF"):        gui_ext_invoice_pdf_download,
    ("GUI",  "F110"):                    gui_f110_payment_run,
    ("GUI",  "VA42_ZTERM"):              gui_va42_zterm_change,
    ("GUI",  "XD02_KZTERM"):             gui_xd02_kzterm_change,
    ("GUI",  "MK02_ZTERM"):              gui_mk02_zterm_change,
    ("GUI",  "FK02_INTAD"):              gui_fk02_intad_change,
    ("Batch","AFAB"):                    batch_afab_depreciation,
    ("BAPI", "STAMMDATEN"):              bapi_stammdaten,
    ("BAPI", "OFFENE_POSA"):             bapi_offene_posa,
    ("BAPI", "ZTERM_KONZERNABGLEICH"):   bapi_zterm_konzernabgleich,
    ("BAPI", "BANKVERBINDUNGEN_KONZERNABGLEICH"): bapi_bankverbindungen_konzernabgleich,   # G-182
    ("BAPI", "BAPI_VENDOR_CHANGE"):      bapi_vendor_change,
    ("BAPI", "COPA_SALES_REPORT"):       copa_sales_report,
    ("BAPI", "MM_INVOICE_REPORT"):       mm_invoice_report,
    ("BAPI", "GOS_ATTACH_PDF"):          gos_attach_pdf,
    ("BAPI", "AB01L_IFRS16_ROU"):         gui_ab01l_ifrs16_rou,      # AB01L: IFRS16 ROU Aktivierung (aufgezeichnetes Script 2026-08-07)
    ("BAPI", "FB01_IFRS16_INITIAL"):      gui_fb01_ifrs16_initial,   # Legacy: FB01 (Felder-IDs unklar, durch AB01L ersetzt)
    ("BAPI", "FB01_IFRS16_DEBUG"):       gui_fb01_ifrs16_debug,     # Schritt-für-Schritt-Diagnose
    ("BAPI", "FB01_IFRS16_INTEREST"):    bapi_ifrs16_interest,   # BAPI (LDGRP='IFRS' + ACC_PRINCIPLE='IFRS')
    ("BAPI", "FB01_IFRS16_REPAYMENT"):   bapi_ifrs16_interest,   # gleiche GL-Logik, BAPI
    ("BAPI", "IFRS16_RENT_READ"):        bapi_ifrs16_rent_read,  # G-268: gebuchte Miete (670050) aus SAP lesen
    ("BAPI", "FB01_IFRS16_CORRECTION"):  bapi_ifrs16_interest,   # Korrektur via BAPI
    ("BAPI", "FB01_IFRS16_SLB"):         fb01_ifrs16_slb,
    ("GUI",  "AS01_CREATE"):             gui_as01_create_asset,
    ("BAPI", "INDIA_EXPORT_LIST"):        india_export_list_invoices,
    ("BAPI", "INDIA_EXPORT_READ"):       india_export_read_invoice,
    ("BAPI", "INDIA_EXPORT_GENERATE"):     india_export_generate,
    ("BAPI", "INDIA_EXPORT_GENERATE_PDF"): india_export_generate_pdf,
    ("BAPI", "IC_KONSOLIDIERUNG_PULL"): ic_konsolidierung_pull,
    ("BAPI", "SUBLEDGER_RM11"):         subledger_rm11_handler,
    ("BAPI", "SUBLEDGER_GRNI"):         subledger_grni_handler,
    ("BAPI", "SUBLEDGER_MB5L"):         subledger_mb5l_handler,
}


