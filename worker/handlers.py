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
    return Connection(config=config, **params) if config else Connection(**params)


def _rfc_connection_service_account(sap_auth: dict | None = None, config=None):
    """
    Fallback-Verbindung mit Service-Account aus .env.
    Verwendet per-System-Override (SAP_USER_SEQ / SAP_PASSWORD_SEQ etc.) wenn gesetzt,
    andernfalls globalen SAP_USER / SAP_PASSWORD.
    """
    from pyrfc import Connection  # type: ignore
    env_params = build_sap_rfc_params("SAP")
    sys_id = (sap_auth or {}).get("sap_system", "").upper()
    # Per-System Service-Account bevorzugen (z.B. SAP_USER_SEQ=RFC_USER)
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
    log.info("RFC-Verbindung Service-Account (RFCPING-Fallback): %s@%s Mdt.%s  [pw-src=%s pw=%s]",
             params["user"], params["ashost"], params["client"], _pw_src, _pw_preview)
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
        # Interaktive Buchung: Benutzer-Credentials verwenden.
        # Bei RFCPING-Sperre (S_RFC fehlt für RFC1): klare Fehlermeldung ausgeben.
        # → SAP BASIS muss S_RFC (RFC_TYPE=FUGR, RFC_NAME=RFC1, ACTVT=16) für den Benutzer in diesem System freigeben.
        try:
            conn = _rfc_connection_with_auth(sap_auth)
        except Exception as _conn_exc:
            _exc_str = str(_conn_exc)
            if "RFC_NO_AUTHORITY" in _exc_str and "RFCPING" in _exc_str:
                sys_id    = (sap_auth or {}).get("sap_system", "").upper() or "SAP"
                user_disp = (sap_auth or {}).get("user") or (sap_auth or {}).get("sap_username", "?")
                log.warning(
                    "BAPI-Post: %s hat keine S_RFC für RFCPING auf %s → Fallback Service-Account.",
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
    "0439": {"tax_code": "VQ", "business_place": "0004", "section_code": "0004", "tax_on_ap": True},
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
            # tax_on_ap: TAX_CODE auf AP-Pos. statt GL (0439 India: FF/818 "taxes by item active")
            tax_on_ap    = bool(tax_cfg.get("tax_on_ap", False))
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
            # 0439: TAX_CODE ist auf AP-Pos. → auf GL NICHT setzen (FF/818)
            # Alle anderen: TAX_CODE auf GL-Linie
            if not tax_on_ap:
                gl_expense["TAX_CODE"] = tax_code
            # 0440: Jurisdiktion für US-Steuer (FF/718)
            if taxjurcode:
                gl_expense["TAXJURCODE"] = taxjurcode
            gl_items.append(gl_expense)

            # Aufwands-CURRENCYAMOUNT (kein AMT_BASE hier — kommt als eigene Extra-Pos.)
            acq_cfg = _CA_ACQ_TAX.get(bukrs)
            curr_amount.append({"ITEMNO_ACC": _pad_item(item_no), "CURRENCY": currency,
                                 "AMT_DOCCUR": float(amount), "CURR_TYPE": "00"})

            # ── Erwerbssteuer / Reverse-Charge-USt (0437 Slovakia 23%, 0334 France 20%) ──
            # Buchungsmuster aus SAP Structure Editor (Test-Buchung BUKRS=0334):
            #
            #  ACCOUNTTAX:
            #    Pos.3  GL=260600  ACCT_KEY=VST  TAX_CODE=WH   (Vorsteuer SOLL)
            #    Pos.4  GL=262800  ACCT_KEY=MWS  TAX_CODE=WH   (Mehrwertsteuer HABEN)
            #
            #  CURRENCYAMOUNT:
            #    Pos.3  TAX_AMT=+Steuerbetrag   (SOLL  → positiv)
            #    Pos.4  TAX_AMT=-Steuerbetrag   (HABEN → negativ)
            #    Pos.5  AMT_BASE=Nettobetrag    (extra Basisposition, kein Konto)
            #
            #  Ursachen früherer Fehler:
            #    FF/848 "tax base 0"  → AMT_DOCCUR statt TAX_AMT für Steuerlinien
            #    RW/619 "ESA wrong"   → falscher ACCT_KEY (ESA/ESE statt MWS/VST)
            #    FS/214 "tax code"    → Steuerkonten ohne TAX_CODE in ACCOUNTGL
            account_tax = []
            if acq_cfg:
                acq_amount = round(amount * acq_cfg["rate"], 2)

                # Pos. 3: Input-Steuer SOLL — Vorsteuer (VST)
                # Bestätigt durch SAP Structure Editor Test (SEQ, 17.03.2026, Doc 1900032113):
                # CURRENCYAMOUNT nutzt AMT_DOCCUR (positiv) + AMT_BASE = Nettobetrag
                item_no += 1
                account_tax.append({
                    "ITEMNO_ACC": _pad_item(item_no),
                    "GL_ACCOUNT": _pad_gl(acq_cfg["gl_soll"]),    # 0000260600
                    "ACCT_KEY":   acq_cfg["acct_key_s"],           # VST
                    "TAX_CODE":   tax_code,
                })
                curr_amount.append({
                    "ITEMNO_ACC": _pad_item(item_no), "CURRENCY": currency,
                    "AMT_DOCCUR": float(acq_amount),   # SOLL → positiv
                    "AMT_BASE":   float(amount),        # Steuerbemessungsgrundlage
                    "CURR_TYPE":  "00"
                })

                # Pos. 4: Output-Steuer HABEN — Mehrwertsteuer (MWS)
                item_no += 1
                account_tax.append({
                    "ITEMNO_ACC": _pad_item(item_no),
                    "GL_ACCOUNT": _pad_gl(acq_cfg["gl_haben"]),    # 0000262800
                    "ACCT_KEY":   acq_cfg["acct_key_h"],            # MWS
                    "TAX_CODE":   tax_code,
                })
                curr_amount.append({
                    "ITEMNO_ACC": _pad_item(item_no), "CURRENCY": currency,
                    "AMT_DOCCUR": float(-acq_amount),  # HABEN → negativ
                    "AMT_BASE":   float(amount),        # Steuerbemessungsgrundlage
                    "CURR_TYPE":  "00"
                })

                # Pos. 5: Steuerbemessungsgrundlage — extra CURRENCYAMOUNT (kein Konto)
                item_no += 1
                curr_amount.append({
                    "ITEMNO_ACC": _pad_item(item_no), "CURRENCY": currency,
                    "AMT_DOCCUR": 0.0,
                    "AMT_BASE":   float(amount),
                    "CURR_TYPE":  "00"
                })

                log.info("CA-Eingang Erwerbssteuer (ACCOUNTTAX MWS/VST + TAX_AMT): "
                         "BUKRS=%s Rate=%.0f%% Steuer=%.2f Basis=%.2f "
                         "SOLL=%s(VST) HABEN=%s(MWS)",
                         bukrs, acq_cfg["rate"] * 100, acq_amount, amount,
                         acq_cfg["gl_soll"], acq_cfg["gl_haben"])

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

        log.info("BAPI_ACC_DOCUMENT_REV: BELNR=%s BUKRS=%s GJAHR=%s USER=%s", belnr, bukrs, gjahr, user)

        # Versuch 1: BAPI_ACC_DOCUMENT_REV (Standard-BAPI)
        storno_doc = None
        try:
            result = conn.call(
                "BAPI_ACC_DOCUMENT_REV",
                DOCUMENTHEADER={
                    "USERNAME":   user,
                    "COMP_CODE":  bukrs,
                    "DOC_DATE":   today,
                    "PSTNG_DATE": today,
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
                    BUDAT=today,
                    BLDAT=today,
                    STGRD="01",
                )
                storno_doc = (result2.get("BELNR_NEW") or result2.get("E_BELNR") or "").strip()
                conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
                log.info("FI_DOCUMENT_REVERSE (ohne I_) OK: Stornobeleg %s", storno_doc)

            except Exception as _fb2_exc:
                _fb2_str = str(_fb2_exc)
                if "RFC_INVALID_PARAMETER" not in _fb2_str and "FU_NOT_FOUND" not in _fb2_str:
                    raise  # echter Fehler → direkt weiterwerfen

                # Versuch 2b: FI_DOCUMENT_REVERSE mit I_-Präfix (klassische Variante)
                log.warning("FI_DOCUMENT_REVERSE ohne I_-Präfix fehlgeschlagen (%s). "
                            "Versuche mit I_-Präfix.", _fb2_str[:80])
                try:
                    result2 = conn.call(
                        "FI_DOCUMENT_REVERSE",
                        I_BUKRS=bukrs,
                        I_BELNR=belnr,
                        I_GJAHR=gjahr,
                        I_BUDAT=today,
                        I_BLDAT=today,
                        I_STGRD="01",
                    )
                    storno_doc = (result2.get("E_BELNR") or result2.get("BELNR_NEW") or "").strip()
                    conn.call("BAPI_TRANSACTION_COMMIT", WAIT="X")
                    log.info("FI_DOCUMENT_REVERSE (I_-Präfix) OK: Stornobeleg %s", storno_doc)

                except Exception as _fb_exc:
                    _fb_str = str(_fb_exc)
                    if "FU_NOT_FOUND" in _fb_str or "FL 046" in _fb_str or "Number:046" in _fb_str:
                        raise RuntimeError(
                            "SAP-Konfigurationsfehler: Weder BAPI_ACC_DOCUMENT_REV noch FI_DOCUMENT_REVERSE "
                            f"sind im System verfügbar. "
                            f"Alternativ: Beleg {belnr}/{bukrs}/{gjahr} manuell in SAP über FB08 stornieren."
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
    creds = {
        "user":     payload.get("sap_user", ""),
        "password": payload.get("sap_password", ""),
        "client":   payload.get("sap_client", ""),
    }
    use_creds = creds if any(creds.values()) else None
    safe_payload = {k: v for k, v in payload.items() if not k.startswith("sap_")}
    connection, session, should_close = _get_gui_session(creds=use_creds)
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

    if sap_auth.get("user") and sap_auth.get("passwd"):
        connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
        if background:
            _hide_session_window(session)
    else:
        connection, session, should_close = _get_gui_session(
            creds=use_creds, target_ashost=target_ashost
        )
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
    creds = {
        "user":     sap_auth.get("user", ""),
        "password": sap_auth.get("passwd", ""),
        "client":   sap_auth.get("client", ""),
        "lang":     sap_auth.get("lang", "DE"),
    }
    use_creds     = creds if (creds["user"] and creds["password"]) else None
    target_ashost = sap_auth.get("ashost", "")

    connection, session, should_close = _get_gui_session(
        creds=use_creds, target_ashost=target_ashost
    )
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


# ---------------------------------------------------------------------------
# AP / GUI -- Zahllauf F110
# ---------------------------------------------------------------------------
def gui_f110_payment_run(task: dict, payload: dict) -> str:
    connection, session, should_close = _get_gui_session()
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


def _rfc_read(conn, table: str, fields: list, options: list = None, maxrows: int = 1000) -> list:
    """Kurz-Wrapper um RFC_READ_TABLE."""
    kwargs = dict(
        QUERY_TABLE=table,
        FIELDS=[{"FIELDNAME": f} for f in fields],
        ROWCOUNT=maxrows,
    )
    if options:
        kwargs["OPTIONS"] = options
    result = conn.call("RFC_READ_TABLE", **kwargs)
    return _parse_rfc_table(result)


def bapi_stammdaten(task: dict, payload: dict) -> dict:
    """
    Liest SAP-Stammdaten via RFC_READ_TABLE.
    payload.entity: 'debitoren' | 'kreditoren' | 'konten' | 'kostenstellen'
    payload.comp_code: Buchungskreis (default '0435')
    payload.kokrs: Kostenrechnungskreis für KST (default = comp_code)
    payload.maxrows: max. Zeilen je Tabelle (default 1000)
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
            lfb1 = _rfc_read(conn, "LFB1",
                ["LIFNR","BUKRS","AKONT","ZTERM"],
                [{"TEXT": f"BUKRS EQ '{comp_code}'"}], maxrows)
            lifnr_set = {r["LIFNR"] for r in lfb1 if r.get("LIFNR")}
            lfa1_raw = _rfc_read(conn, "LFA1",
                ["LIFNR","NAME1","ORT01","LAND1","TELF1"], [], maxrows * 2)
            lfa1 = {r["LIFNR"]: r for r in lfa1_raw if r.get("LIFNR") in lifnr_set}
            records = []
            for r in lfb1:
                n = lfa1.get(r["LIFNR"], {})
                records.append({
                    "nr": r["LIFNR"], "name": n.get("NAME1",""),
                    "city": n.get("ORT01",""), "land": n.get("LAND1",""),
                    "tel": n.get("TELF1",""),
                    "akont": r.get("AKONT",""), "zterm": r.get("ZTERM",""),
                })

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

    # Session holen: zuerst laufende SAP GUI Session, ggf. neue via SAP Logon
    existing_session_hidden = False
    if sap_auth.get("user") and sap_auth.get("passwd"):
        connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
        log.info("VA42: SAP GUI Session für User=%s (neu=%s, background=%s)",
                 sap_auth.get("user"), should_close, background)
        if background:
            _hide_session_window(session)
            if not should_close:
                existing_session_hidden = True  # bestehende Session → nach Ausführung wieder einblenden
    else:
        connection, session, should_close = _get_gui_session(target_ashost=target_ashost)
        log.info("VA42: Laufende SAP GUI Session verwendet")
        if background:
            _hide_session_window(session)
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
    if sap_auth.get("user") and sap_auth.get("passwd"):
        connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
        log.info("XD02: Session fuer User=%s (neu=%s)", sap_auth.get("user"), should_close)
        if background:
            _hide_session_window(session)
            if not should_close:
                existing_session_hidden = True
    else:
        connection, session, should_close = _get_gui_session(target_ashost=target_ashost)
        log.info("XD02: Laufende SAP GUI Session verwendet")
        if background:
            _hide_session_window(session)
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

    target_ashost = sap_auth.get("ashost", "")
    existing_session_hidden = False
    if sap_auth.get("user") and sap_auth.get("passwd"):
        connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
        log.info("MK02-ZTERM: Session fuer User=%s (neu=%s)", sap_auth.get("user"), should_close)
        if background:
            _hide_session_window(session)
            if not should_close:
                existing_session_hidden = True
    else:
        connection, session, should_close = _get_gui_session(target_ashost=target_ashost)
        log.info("MK02-ZTERM: Laufende SAP GUI Session verwendet")
        if background:
            _hide_session_window(session)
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

    target_ashost = sap_auth.get("ashost", "")
    existing_session_hidden = False
    if sap_auth.get("user") and sap_auth.get("passwd"):
        connection, session, should_close = _gui_session_with_sap_auth(sap_auth)
        log.info("FK02-INTAD: Session fuer User=%s (neu=%s)", sap_auth.get("user"), should_close)
        if background:
            _hide_session_window(session)
            if not should_close:
                existing_session_hidden = True
    else:
        connection, session, should_close = _get_gui_session(target_ashost=target_ashost)
        log.info("FK02-INTAD: Laufende SAP GUI Session verwendet")
        if background:
            _hide_session_window(session)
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
                        if date_from_sap:
                            vbrk_fb_opts.append({"TEXT": "FKDAT >= '" + date_from_sap + "'"})
                        if date_to_sap:
                            pfx = "AND " if vbrk_fb_opts else ""
                            vbrk_fb_opts.append({"TEXT": pfx + "FKDAT <= '" + date_to_sap + "'"})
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
            vbrk_opt = []
            if date_from_sap:
                vbrk_opt.append({"TEXT": "FKDAT >= '" + date_from_sap + "'"})
            if date_to_sap:
                vbrk_opt.append({"TEXT": "AND FKDAT <= '" + date_to_sap + "'"})
            if comp_codes:
                codes_str = ",".join("'" + c + "'" for c in comp_codes)
                vbrk_opt.append({"TEXT": "AND BUKRS IN (" + codes_str + ")"})
            if customer_filter:
                vbrk_opt.append({"TEXT": "AND KUNAG >= '" + customer_filter + "'"})

            vbrk_fields = ["VBELN", "BUKRS", "KUNAG", "FKDAT", "NETWR", "WAERS", "FKART"]
            try:
                vbrk_rows = _rfc_read(conn, "VBRK", vbrk_fields, vbrk_opt, maxrows=maxrows)
            except Exception as _e:
                _es = str(_e)
                if "TABLE_WITHOUT_DATA" in _es or ("718" in _es and "AD" in _es):
                    return {
                        "rows":    [],
                        "status":  "ok",
                        "warning": "Tabelle VBRK enthält keine Daten in diesem SAP-System. "
                                   "Bitte wechseln Sie auf SEP (Produktion).",
                        "meta":    {"count": 0, "comp_codes": comp_codes, "source": "vbrk",
                                    "hint": "VBRK leer — SEP (Produktion) verwenden"},
                    }
                raise

            if not vbrk_rows:
                return {
                    "rows":   [],
                    "meta":   {"count": 0, "comp_codes": comp_codes, "source": "vbrk"},
                    "status": "ok",
                }

            vbrk_idx   = {r["VBELN"].strip(): r for r in vbrk_rows}
            vbeln_list = list(vbrk_idx.keys())

            vbrp_rows = []
            for i in range(0, len(vbeln_list), 100):
                chunk    = vbeln_list[i:i + 100]
                in_str   = ",".join("'" + v + "'" for v in chunk)
                vbrp_opt = [{"TEXT": "VBELN IN (" + in_str + ")"}]
                vbrp_f   = ["VBELN", "POSNR", "MATNR", "NETWR", "MWSBP", "FKIMG", "VRKME"]
                if material_filter:
                    vbrp_opt.append({"TEXT": "AND MATNR >= '" + material_filter + "'"})
                try:
                    part = _rfc_read(conn, "VBRP", vbrp_f, vbrp_opt, maxrows=maxrows)
                    vbrp_rows.extend(part)
                except Exception:
                    pass

            kunnr_set = {r["KUNAG"].strip() for r in vbrk_rows if r.get("KUNAG")}
            kna1_idx  = {}
            for i in range(0, len(list(kunnr_set)), 100):
                chunk    = list(kunnr_set)[i:i + 100]
                in_str   = ",".join("'" + k + "'" for k in chunk)
                kna1_opt = [{"TEXT": "KUNNR IN (" + in_str + ")"}]
                try:
                    kna1_r = _rfc_read(conn, "KNA1", ["KUNNR", "NAME1"], kna1_opt, maxrows=5000)
                    for k in kna1_r:
                        kna1_idx[k["KUNNR"].strip()] = k.get("NAME1", "").strip()
                except Exception:
                    pass

            matnr_set = {r["MATNR"].strip() for r in vbrp_rows if r.get("MATNR")}
            makt_idx  = {}
            for i in range(0, len(list(matnr_set)), 100):
                chunk    = list(matnr_set)[i:i + 100]
                in_str   = ",".join("'" + m + "'" for m in chunk)
                makt_opt = [{"TEXT": "MATNR IN (" + in_str + ") AND SPRAS = 'D'"}]
                try:
                    makt_r = _rfc_read(conn, "MAKT", ["MATNR", "MAKTX"], makt_opt, maxrows=5000)
                    for m in makt_r:
                        makt_idx[m["MATNR"].strip()] = m.get("MAKTX", "").strip()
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
                    "kname":  kna1_idx.get(kunnr, ""),
                    "matnr":  matnr,
                    "mtext":  makt_idx.get(matnr, ""),
                    "budat":  hdr.get("FKDAT", "").strip(),
                    "netwr":  _safe_float(pos.get("NETWR", "")),
                    "waers":  hdr.get("WAERS", "EUR").strip(),
                    "fkart":  hdr.get("FKART", "").strip(),
                    "fkimg":  _safe_float(pos.get("FKIMG", "")),   # Abrechnungsmenge
                    "vrkme":  str(pos.get("VRKME") or "").strip(), # Mengeneinheit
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

    # Generelle Regel: angemeldeter Benutzer wird als Buchungsbenutzer an SAP übergeben.
    # USERNAME in HEADERDATA → SAP trägt diesen User als Erfasser im Beleg ein (nicht Service-Account).
    _miro_user = (
        (sap_auth or {}).get("sap_username") or
        (sap_auth or {}).get("user") or ""
    ).upper()

    # HEADERDATA normalisieren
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
    if _miro_user:
        header["USERNAME"] = _miro_user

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

    # RFC_COFACE: hat RFCPING-Auth (verbindet) aber kein persönl. SAPoffice-Profil
    # HUEMMKMA: hat SAPoffice aber kein RFCPING → RFC_NO_AUTHORITY beim Connect
    # Lösung: Service-Account + globaler SAPoffice-Ordner (REGION='G') der kein
    #         persönliches Postfach des Aufrufers benötigt
    # Immer Service-Account: RFC_COFACE hat RFCPING-Auth + Zugriff auf globalen SAPoffice-Ordner
    conn = _rfc_connection_service_account(sap_auth)
    try:
        # Schritt 0: SAPoffice-Ordner für RFC_COFACE ermitteln
        # Versuche Private (F) → dann Global (G) → dann ohne Folder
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
                    # RFC_COFACE hat kein SAPoffice-Profil – SAP-Basis-Aktion nötig
                    raise RuntimeError(
                        "SAP-Konfigurationsfehler: RFC_COFACE hat kein SAPoffice-Postfach. "
                        "Bitte SAP-Basis beauftragen:\n"
                        "  Option A (empfohlen): Transaktion SBWP → Einstellungen → "
                        "Administrative Funktionen → Benutzer anlegen → RFC_COFACE\n"
                        "  Option B: S_RFC-Berechtigung (ACTVT=16, RFC_TYPE=FUGR, "
                        "RFC_NAME=SYST) für Benutzer HUEMMKMA ergänzen"
                    ) from e_f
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
# Handler-Dispatch-Tabelle
# ---------------------------------------------------------------------------
HANDLERS: dict[tuple[str, str], callable] = {
    ("BAPI", "BAPI_ACC_DOCUMENT_POST"):      bapi_acc_document_post,
    ("BAPI", "BAPI_ACC_DOCUMENT_REV"):       bapi_acc_document_rev,
    ("BAPI", "COST_ALLOC_EINGANG"):          cost_allocation_eingang,
    ("BAPI", "BAPI_INCOMINGINVOICE_CREATE"): bapi_incominginvoice_create,
    ("BAPI", "FBL1N"):                   bapi_vendor_open_items,
    ("BAPI", "FBL5N"):                   bapi_customer_open_items,
    ("BAPI", "RFC_PING"):                rfc_ping,
    ("SQL",  "FBL5N"):                   sql_customer_open_items,
    ("SQL",  "ASE_PING"):                sql_ping,
    ("SQL",  "MB51"):                    sql_mb51,
    ("*",    "MB51"):                    sql_mb51,
    ("Queue","SD_INVOICE"):              queue_sd_invoice_create,
    ("BAPI", "SD_INVOICE"):              bapi_sd_invoice_create,
    ("BAPI", "SD_INVOICE_MULTI"):        bapi_sd_invoice_create_multi,
    ("GUI",  "SD_INVOICE"):              gui_sd_invoice_create,
    ("GUI",  "SD_INVOICE_MULTI"):        gui_sd_invoice_create_multi,
    ("GUI",  "SD_INVOICE_FROM_EXCEL"):   gui_sd_invoice_from_excel,
    ("GUI",  "F110"):                    gui_f110_payment_run,
    ("GUI",  "VA42_ZTERM"):              gui_va42_zterm_change,
    ("GUI",  "XD02_KZTERM"):             gui_xd02_kzterm_change,
    ("GUI",  "MK02_ZTERM"):              gui_mk02_zterm_change,
    ("GUI",  "FK02_INTAD"):              gui_fk02_intad_change,
    ("Batch","AFAB"):                    batch_afab_depreciation,
    ("BAPI", "STAMMDATEN"):              bapi_stammdaten,
    ("BAPI", "BAPI_VENDOR_CHANGE"):      bapi_vendor_change,
    ("BAPI", "COPA_SALES_REPORT"):       copa_sales_report,
    ("BAPI", "GOS_ATTACH_PDF"):          gos_attach_pdf,
}
