"""
G-277 (2026-12-01): YCONN Claude-Konsole – Programmier- und Kommunikationskonsole mit Claude.

Claude arbeitet im Projektordner sap-robots mit READ-ONLY-Werkzeugen (Ordner auflisten,
Dateien lesen, durchsuchen). Aenderungen an Dateien und Shell-Befehle werden von Claude
nur VORGESCHLAGEN und erst ausgefuehrt, wenn der Benutzer in der Konsole auf "Ausfuehren"
klickt (POST /claude_console/apply/{id}). Vor jeder Dateiaenderung wird eine Sicherung
<datei>.bak-console-YYYYMMDD-HHMMSS angelegt.

Sicherheit:
  - Alle Endpunkte nur von localhost erreichbar (Umgehung: Umgebungsvariable
    YCONN_CONSOLE_ALLOW_REMOTE=1).
  - Pfade sind auf den Ordner sap-robots beschraenkt, Schluessel-/Zertifikatsdateien,
    Datenbanken und .git sind gesperrt.
  - Anmeldung bei Claude ueber den im Cockpit hinterlegten API-Key (KI-Konfiguration),
    der Key verlaesst den Server nie.

Einbindung in main.py:
    import claude_console as _cconsole
    app.include_router(_cconsole.build_router(<callable -> (api_key, model)>))
"""
from __future__ import annotations

import fnmatch
import json
import os
import re
import secrets
import subprocess
import threading
import time
import urllib.error
import urllib.request
import uuid
from datetime import datetime
from pathlib import Path
from typing import Callable, Optional

from fastapi import APIRouter, Body, HTTPException, Request

ROOT = Path(__file__).resolve().parent.parent          # ...\sap-robots
DEFAULT_MODEL = "claude-sonnet-4-5"
MAX_TOOL_ROUNDS = 15
API_URL = "https://api.anthropic.com/v1/messages"

_DENY_NAMES = {"bridge.key", "secret.key", "key.pem", "cert.pem", ".env"}
_DENY_SUFFIX = (".db", ".db-wal", ".db-shm", ".key", ".pem", ".pfx", ".p12", ".sqlite")
_DENY_DIRS = {".git"}
_SKIP_WALK = {".git", "__pycache__", "node_modules", "backups", "pdf_archive", "invoices",
              "rechnungen", "_to_delete", "ai_chromadb", "rueckstellung_attachments", "data"}
_TEXT_EXT = {".py", ".html", ".js", ".css", ".json", ".md", ".txt", ".bat", ".ini", ".cfg",
             ".sql", ".csv", ".xml", ".yml", ".yaml", ".toml", ".ps1", ".vbs", ".mako"}

_PROPOSALS: dict = {}          # id -> proposal
_PROGRESS:  dict = {}          # session -> {round, tool, arg, ts}
# G-280 (2026-12-03): mehrere parallele Konsolen-Zugaenge (z.B. zwei Browser-Tabs) sollen
# sich nicht gegenseitig die offenen Vorschlaege anzeigen/vermischen. Jede Browser-Session
# erzeugt sich selbst eine Session-ID (sessionStorage, pro Tab eigenstaendig) und schickt sie
# als Header X-CC-Session mit. _tls haelt sie fuer die Dauer EINES Requests (thread-lokal).
_tls = threading.local()

# G-282 (2026-12-03): zweite Anmeldung per E-Mail + Code-Freigabe, damit eine weitere
# Person (gleicher Firmen-E-Mail-Domain) die Konsole parallel nutzen kann, OHNE auf
# der Server-Maschine selbst zu sitzen und OHNE einen eigenen API-Key zu benoetigen -
# nach Verifizierung wird der bestehende, gemeinsame Haupt-Zugang verwendet.
ALLOWED_EMAIL_DOMAINS = {"catensys.com"}
CODE_TTL_SEC = 600            # 10 Minuten gueltig
TOKEN_TTL_SEC = 12 * 3600     # 12 Stunden eingeloggt
MAX_CODE_ATTEMPTS = 5
_LOGIN_CODES: dict = {}        # email -> {"code","expires","attempts"}
_LOGIN_TOKENS: dict = {}       # token -> {"email","expires"}


def _email_allowed(email: str) -> bool:
    email = (email or "").strip().lower()
    if "@" not in email:
        return False
    domain = email.rsplit("@", 1)[1]
    return domain in ALLOWED_EMAIL_DOMAINS


def _network_allowed(request: Request) -> bool:
    """Nur Server selbst (localhost) oder ausdruecklich per ENV freigegebenes Netzwerk -
    unabhaengig vom Login-Token (wird fuer die Login-Endpunkte selbst benoetigt, da dort
    noch kein Token existieren kann)."""
    host = (request.client.host if request.client else "") or ""
    return host in ("127.0.0.1", "::1", "localhost") or os.getenv("YCONN_CONSOLE_ALLOW_REMOTE") == "1"


def _valid_login_token(token: str) -> Optional[str]:
    """Gibt die E-Mail zurueck, wenn der Token gueltig und nicht abgelaufen ist."""
    if not token:
        return None
    entry = _LOGIN_TOKENS.get(token)
    if not entry or entry["expires"] < time.time():
        _LOGIN_TOKENS.pop(token, None)
        return None
    return entry["email"]


# ── Hilfsfunktionen ─────────────────────────────────────────────────────────
def _guard(request: Request):
    # _tls wird pro Thread wiederverwendet (Thread-Pool) - bei jedem Request zuerst
    # zuruecksetzen, damit keine E-Mail aus einem FRUEHEREN, fremden Request haengen bleibt.
    _tls.login_email = None
    email = _valid_login_token(request.headers.get("X-CC-Login-Token", ""))
    if email:
        _tls.login_email = email
    host = (request.client.host if request.client else "") or ""
    if host in ("127.0.0.1", "::1", "localhost") or os.getenv("YCONN_CONSOLE_ALLOW_REMOTE") == "1" or email:
        return
    raise HTTPException(403, "Claude-Konsole ist nur direkt am Server (localhost) oder nach "
                              "E-Mail-Anmeldung (Firmen-Adresse) freigegeben.")


def _rel(p: Path) -> str:
    try:
        return str(p.relative_to(ROOT)).replace("\\", "/") or "."
    except ValueError:
        return str(p)


def _safe_path(rel: str, must_exist: bool = True) -> Path:
    rel = (rel or ".").strip().replace("\\", "/")
    if rel.lower().startswith(str(ROOT).replace("\\", "/").lower()):
        rel = rel[len(str(ROOT)):].lstrip("/\\")
    p = (ROOT / rel).resolve()
    try:
        p.relative_to(ROOT)
    except ValueError:
        raise ValueError(f"Pfad ausserhalb des Projektordners: {rel}")
    if any(part in _DENY_DIRS for part in p.parts):
        raise ValueError("Zugriff auf .git ist gesperrt")
    if p.name.lower() in _DENY_NAMES or p.name.lower().endswith(_DENY_SUFFIX):
        raise ValueError(f"Zugriff auf {p.name} ist gesperrt (Schluessel/Datenbank)")
    if must_exist and not p.exists():
        raise ValueError(f"Nicht gefunden: {rel}")
    return p


def _read_text(p: Path) -> str:
    raw = p.read_bytes()
    for enc in ("utf-8", "cp1252", "latin-1"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace")


# ── Werkzeuge (read-only + Vorschlaege) ─────────────────────────────────────
def t_list_dir(path: str = ".", include_backups: bool = False) -> str:
    p = _safe_path(path)
    if not p.is_dir():
        raise ValueError("Kein Ordner")
    out = []
    for e in sorted(p.iterdir(), key=lambda x: (not x.is_dir(), x.name.lower())):
        n = e.name
        if n in _DENY_DIRS:
            continue
        if not include_backups and (".bak" in n or n.endswith(".OLD-unused-shadowed-stale-copy")):
            continue
        if e.is_dir():
            out.append(f"[DIR]  {n}/")
        else:
            try:
                st = e.stat()
                out.append(f"       {n}  ({st.st_size:,} B, {datetime.fromtimestamp(st.st_mtime):%Y-%m-%d %H:%M})")
            except OSError:
                out.append(f"       {n}")
        if len(out) >= 400:
            out.append("... (gekuerzt)")
            break
    return f"{_rel(p)}/\n" + "\n".join(out)


def t_read_file(path: str, start_line: int = 1, max_lines: int = 400) -> str:
    p = _safe_path(path)
    if p.is_dir():
        raise ValueError("Ist ein Ordner – list_dir verwenden")
    if p.stat().st_size > 8_000_000:
        raise ValueError("Datei zu gross (>8 MB)")
    lines = _read_text(p).splitlines()
    start = max(1, int(start_line or 1))
    cnt = max(1, min(int(max_lines or 400), 800))
    chunk = lines[start - 1:start - 1 + cnt]
    body = "\n".join(f"{start + i:6d}\t{l[:600]}" for i, l in enumerate(chunk))
    more = f"\n... ({len(lines)} Zeilen gesamt, weiter mit start_line={start + cnt})" if start - 1 + cnt < len(lines) else ""
    return f"{_rel(p)} (Zeilen {start}-{start + len(chunk) - 1} von {len(lines)})\n{body}{more}"


def t_search(pattern: str, path: str = ".", glob: str = "", max_results: int = 80, ignore_case: bool = True) -> str:
    base = _safe_path(path)
    rx = re.compile(pattern, re.I if ignore_case else 0)
    globs = [g.strip() for g in (glob or "").split(",") if g.strip()]
    hits, scanned, t0 = [], 0, time.time()
    files = [base] if base.is_file() else None
    def _iter():
        if files:
            yield from files
            return
        for dp, dns, fns in os.walk(base):
            dns[:] = [d for d in dns if d not in _SKIP_WALK]
            for fn in fns:
                yield Path(dp) / fn
    for f in _iter():
        n = f.name
        if ".bak" in n or n.lower() in _DENY_NAMES or n.lower().endswith(_DENY_SUFFIX):
            continue
        if globs and not any(fnmatch.fnmatch(n, g) for g in globs):
            continue
        if not globs and f.suffix.lower() not in _TEXT_EXT:
            continue
        try:
            if f.stat().st_size > 5_000_000:
                continue
            text = _read_text(f)
        except OSError:
            continue
        scanned += 1
        for i, line in enumerate(text.splitlines(), 1):
            if rx.search(line):
                hits.append(f"{_rel(f)}:{i}: {line.strip()[:300]}")
                if len(hits) >= int(max_results or 80):
                    return "\n".join(hits) + "\n... (Trefferlimit erreicht)"
        if time.time() - t0 > 40:
            hits.append("... (Zeitlimit 40 s – Suche eingrenzen)")
            break
    return "\n".join(hits) if hits else f"Keine Treffer ({scanned} Dateien durchsucht)"


def t_propose_edit(path: str, old_str: str, new_str: str, description: str = "") -> str:
    p = _safe_path(path, must_exist=False)
    if p.exists():
        if not old_str:
            raise ValueError("old_str fehlt (fuer neue Dateien: Datei darf noch nicht existieren)")
        text = _read_text(p).replace("\r\n", "\n")
        c = text.count(old_str.replace("\r\n", "\n"))
        if c != 1:
            raise ValueError(f"old_str kommt {c}x vor – muss genau 1x vorkommen (mehr Kontext angeben)")
    elif old_str:
        raise ValueError("Datei existiert nicht – fuer neue Datei old_str leer lassen")
    pid = uuid.uuid4().hex[:8]
    _PROPOSALS[pid] = {"id": pid, "type": "edit", "path": _rel(p), "old_str": old_str, "new_str": new_str,
                       "description": description, "status": "pending", "created": datetime.now().isoformat(),
                       "session": getattr(_tls, "session", "default")}
    return f"Vorschlag #{pid} angelegt (Aenderung an {_rel(p)}). Wartet auf Bestaetigung durch den Benutzer – noch NICHT ausgefuehrt."


def t_propose_command(command: str, cwd: str = ".", description: str = "") -> str:
    p = _safe_path(cwd)
    if not p.is_dir():
        raise ValueError("cwd ist kein Ordner")
    pid = uuid.uuid4().hex[:8]
    _PROPOSALS[pid] = {"id": pid, "type": "command", "command": command, "cwd": _rel(p),
                       "description": description, "status": "pending", "created": datetime.now().isoformat(),
                       "session": getattr(_tls, "session", "default")}
    return f"Vorschlag #{pid} angelegt (Befehl). Wartet auf Bestaetigung durch den Benutzer – noch NICHT ausgefuehrt."


TOOLS = {
    "list_dir": t_list_dir, "read_file": t_read_file, "search": t_search,
    "propose_edit": t_propose_edit, "propose_command": t_propose_command,
}

TOOL_SCHEMAS = [
    {"name": "list_dir", "description": "Listet einen Ordner im Projekt sap-robots (relativer Pfad, '.' = Projektwurzel). Backup-Dateien (.bak*) werden standardmaessig ausgeblendet.",
     "input_schema": {"type": "object", "properties": {"path": {"type": "string"}, "include_backups": {"type": "boolean"}}, "required": ["path"]}},
    {"name": "read_file", "description": "Liest eine Textdatei mit Zeilennummern (max. 800 Zeilen pro Aufruf).",
     "input_schema": {"type": "object", "properties": {"path": {"type": "string"}, "start_line": {"type": "integer"}, "max_lines": {"type": "integer"}}, "required": ["path"]}},
    {"name": "search", "description": "Regex-Suche ueber Dateien (wie grep). glob optional, kommagetrennt, z.B. '*.py,*.html'.",
     "input_schema": {"type": "object", "properties": {"pattern": {"type": "string"}, "path": {"type": "string"}, "glob": {"type": "string"}, "max_results": {"type": "integer"}, "ignore_case": {"type": "boolean"}}, "required": ["pattern"]}},
    {"name": "propose_edit", "description": "Schlaegt eine Dateiaenderung vor: old_str (muss exakt 1x vorkommen) wird durch new_str ersetzt. Fuer eine NEUE Datei old_str leer lassen. Wird erst nach Klick des Benutzers ausgefuehrt.",
     "input_schema": {"type": "object", "properties": {"path": {"type": "string"}, "old_str": {"type": "string"}, "new_str": {"type": "string"}, "description": {"type": "string"}}, "required": ["path", "old_str", "new_str", "description"]}},
    {"name": "propose_command", "description": "Schlaegt einen Windows-Shell-Befehl (cmd.exe) vor, z.B. python-Skript, Test, pip. Wird erst nach Klick des Benutzers ausgefuehrt (Timeout 120 s).",
     "input_schema": {"type": "object", "properties": {"command": {"type": "string"}, "cwd": {"type": "string"}, "description": {"type": "string"}}, "required": ["command", "description"]}},
]

SYSTEM_PROMPT = f"""Du bist Claude in der YCONN-Programmierkonsole (SAP Automation Cockpit der Catensys Group).
Projektordner: {ROOT}  (Windows). Wichtige Teile: orchestrator/main.py (FastAPI, Port 8000, SQLite orchestrator.db),
worker/handlers.py + worker/bridge.py (SAP-RFC/GUI-Bridge, Port 8765), cockpit/*.html (Web-Oberflaeche, Vanilla JS).
SAP-Systeme: SEQ (Produktiv) und SEP. Arbeite praezise und sicherheitsbewusst.

Regeln:
- Du kannst Dateien nur LESEN (list_dir, read_file, search). Aenderungen und Befehle NUR ueber propose_edit /
  propose_command vorschlagen – der Benutzer entscheidet per Klick. Behaupte nie, etwas sei schon geaendert oder ausgefuehrt.
- Lies vor einer Aenderung die betroffene Stelle; old_str muss exakt (inkl. Einrueckung) und eindeutig sein.
- Konvention im Projekt: Aenderungen mit Kommentar "G-<Nr> (Datum): Begruendung" dokumentieren.
- Keine Befehle, die SAP-Buchungen ausloesen, Daten loeschen oder Dienste beenden, ohne ausdrueckliche Bitte des Benutzers.
- Antworte auf Deutsch, knapp, mit Codebloecken wo sinnvoll. Heute ist {datetime.now():%d.%m.%Y}."""


# ── Claude-API ──────────────────────────────────────────────────────────────
def _call_claude(api_key: str, model: str, messages: list) -> dict:
    body = json.dumps({"model": model, "max_tokens": 8000, "system": SYSTEM_PROMPT,
                       "tools": TOOL_SCHEMAS, "messages": messages}).encode()
    req = urllib.request.Request(API_URL, data=body, method="POST", headers={
        "Content-Type": "application/json", "x-api-key": api_key, "anthropic-version": "2023-06-01"})
    try:
        with urllib.request.urlopen(req, timeout=180) as r:
            return json.loads(r.read().decode())
    except urllib.error.HTTPError as e:
        detail = e.read().decode(errors="replace")[:600]
        raise HTTPException(502, f"Claude-API Fehler {e.code}: {detail}")
    except urllib.error.URLError as e:
        raise HTTPException(502, f"Claude-API nicht erreichbar: {e.reason}")


def _trim_history(messages: list, limit_chars: int = 400_000) -> list:
    """Alte Werkzeug-Ergebnisse kuerzen, damit der Verlauf nicht unbegrenzt waechst."""
    size = len(json.dumps(messages))
    if size <= limit_chars:
        return messages
    for m in messages[:-4]:
        if isinstance(m.get("content"), list):
            for b in m["content"]:
                if b.get("type") == "tool_result" and isinstance(b.get("content"), str) and len(b["content"]) > 1500:
                    b["content"] = b["content"][:1500] + "\n... (aelteres Ergebnis gekuerzt)"
    return messages


# ── Router ──────────────────────────────────────────────────────────────────
def build_router(
    get_credentials: Callable[[], tuple],
    get_account_credentials: Optional[Callable] = None,
    list_accounts: Optional[Callable] = None,
    send_code_email: Optional[Callable[[str, str], bool]] = None,
) -> APIRouter:
    router = APIRouter(prefix="/claude_console", tags=["Claude-Konsole"])

    # G-282 (2026-12-03): E-Mail+Code-Anmeldung fuer eine zweite Person (Firmen-Domain).
    # Diese zwei Endpunkte laufen bewusst VOR _guard() (sonst koennte sich niemand erst
    # einloggen) - Schutz hier ist stattdessen: nur erlaubte Domain + Rate-Limit ueber
    # MAX_CODE_ATTEMPTS + kurze Code-Gueltigkeit.
    @router.post("/login/direct")
    def cc_login_direct(request: Request, body: dict = Body(...)):
        """Direkter Localhost-Login ohne E-Mail-Code (nur von 127.0.0.1/::1/localhost)."""
        host = (request.client.host if request.client else "") or ""
        if host not in ("127.0.0.1", "::1", "localhost"):
            raise HTTPException(403, "Direkter Login ist nur vom lokalen Rechner (localhost) erlaubt.")
        email = (body.get("email") or "").strip().lower()
        if not _email_allowed(email):
            raise HTTPException(400, "Nur Firmen-E-Mail-Adressen (@" +
                                 ", @".join(sorted(ALLOWED_EMAIL_DOMAINS)) + ") sind zugelassen.")
        token = secrets.token_urlsafe(24)
        _LOGIN_TOKENS[token] = {"email": email, "expires": time.time() + TOKEN_TTL_SEC}
        return {"ok": True, "token": token, "email": email, "ttl_sec": TOKEN_TTL_SEC}

    @router.post("/login/request_code")
    def cc_login_request_code(request: Request, body: dict = Body(...)):
        if not _network_allowed(request):
            raise HTTPException(403, "Konsole ist fuer dieses Netzwerk nicht freigegeben.")
        email = (body.get("email") or "").strip().lower()
        if not _email_allowed(email):
            raise HTTPException(400, "Nur Firmen-E-Mail-Adressen (@" +
                                 ", @".join(sorted(ALLOWED_EMAIL_DOMAINS)) + ") sind zugelassen.")
        code = f"{secrets.randbelow(1_000_000):06d}"
        _LOGIN_CODES[email] = {"code": code, "expires": time.time() + CODE_TTL_SEC, "attempts": 0}
        if not send_code_email or not send_code_email(email, code):
            raise HTTPException(502, "E-Mail konnte nicht gesendet werden (SMTP nicht konfiguriert?). "
                                      "Bitte SMTP unter Rückstellung → SMTP-Konfiguration einrichten.")
        return {"ok": True, "sent_to": email, "ttl_sec": CODE_TTL_SEC}

    @router.post("/login/verify_code")
    def cc_login_verify_code(request: Request, body: dict = Body(...)):
        if not _network_allowed(request):
            raise HTTPException(403, "Konsole ist fuer dieses Netzwerk nicht freigegeben.")
        email = (body.get("email") or "").strip().lower()
        code = (body.get("code") or "").strip()
        entry = _LOGIN_CODES.get(email)
        if not entry or entry["expires"] < time.time():
            _LOGIN_CODES.pop(email, None)
            raise HTTPException(400, "Kein gültiger Code angefordert oder Code abgelaufen – bitte neu anfordern.")
        if entry["attempts"] >= MAX_CODE_ATTEMPTS:
            _LOGIN_CODES.pop(email, None)
            raise HTTPException(429, "Zu viele Fehlversuche – bitte neuen Code anfordern.")
        if code != entry["code"]:
            entry["attempts"] += 1
            raise HTTPException(400, f"Code falsch ({MAX_CODE_ATTEMPTS - entry['attempts']} Versuche übrig).")
        _LOGIN_CODES.pop(email, None)
        token = secrets.token_urlsafe(24)
        _LOGIN_TOKENS[token] = {"email": email, "expires": time.time() + TOKEN_TTL_SEC}
        return {"ok": True, "token": token, "email": email, "ttl_sec": TOKEN_TTL_SEC}

    @router.get("/status")
    def cc_status(request: Request):
        _guard(request)
        sess = request.headers.get("X-CC-Session") or "default"
        key, model = get_credentials()
        accounts = list_accounts() if list_accounts else []
        return {"api_key_set": bool(key), "key_hint": ("…" + key[-4:]) if key else "",
                "model": model if (model or "").startswith("claude") else DEFAULT_MODEL,
                "root": str(ROOT), "accounts": accounts, "login_email": getattr(_tls, "login_email", None),
                "pending": [p for p in _PROPOSALS.values() if p["status"] == "pending" and p.get("session", "default") == sess]}

    # ── Schnellstart-Buttons (Bridge / Orchestrator / Cockpit) ──────────────
    _BAT_WHITELIST = {
        "bridge":       ROOT / "Bridge starten.bat",
        "orchestrator": ROOT / "Orchestrator starten.bat",
        "cockpit":      ROOT / "Cockpit oeffnen.bat",
    }

    @router.post("/run_bat")
    def cc_run_bat(request: Request, body: dict = Body(...)):
        _guard(request)
        name = str(body.get("bat") or "")
        bat = _BAT_WHITELIST.get(name)
        if not bat:
            raise HTTPException(400, f"Unbekanntes Bat-Script: {name!r}")
        if not bat.exists():
            raise HTTPException(404, f"Datei nicht gefunden: {bat.name}")
        import subprocess
        # start in neuem cmd-Fenster (non-blocking)
        subprocess.Popen(
            f'start "" "{bat}"',
            shell=True, cwd=str(ROOT),
            creationflags=getattr(subprocess, "CREATE_NEW_CONSOLE", 0x00000010),
        )
        return {"ok": True, "bat": bat.name}

    @router.get("/progress")
    def cc_progress(request: Request):
        _guard(request)
        sess_key = request.headers.get("X-CC-Session") or "default"
        p = _PROGRESS.get(sess_key)
        if not p:
            return {"status": "idle"}
        return {"status": "running", "round": p["round"], "total": p["total"],
                "tool": p["tool"], "arg": p["arg"], "elapsed": round(time.time() - p["ts"], 1)}

    @router.post("/chat")
    def cc_chat(request: Request, body: dict = Body(...)):
        _guard(request)
        _tls.session = request.headers.get("X-CC-Session") or "default"
        account_id = body.get("account_id")
        account_label = "Haupt-Zugang (KI-Konfiguration)"
        if account_id and account_id != "primary" and get_account_credentials:
            key, cfg_model, account_label = get_account_credentials(account_id)
            if not key:
                raise HTTPException(400, f"Zugang '{account_id}' hat keinen gueltigen API-Key.")
        else:
            key, cfg_model = get_credentials()
        if not key:
            raise HTTPException(400, "Kein Claude-API-Key hinterlegt (Cockpit → KI-Konfiguration).")
        model = (body.get("model") or "").strip() or (cfg_model if (cfg_model or "").startswith("claude") else DEFAULT_MODEL)
        messages = _trim_history(list(body.get("messages") or []))
        if not messages or messages[-1].get("role") != "user":
            raise HTTPException(400, "Letzte Nachricht muss vom Benutzer sein.")
        tool_log, new_props, usage = [], [], {"input_tokens": 0, "output_tokens": 0}
        sess_key = getattr(_tls, "session", "default")
        _PROGRESS[sess_key] = {"round": 0, "total": MAX_TOOL_ROUNDS, "tool": "…", "arg": "", "status": "running", "ts": time.time()}
        try:
          for _round in range(MAX_TOOL_ROUNDS):
            _PROGRESS[sess_key].update({"round": _round + 1, "tool": "Claude denkt…", "arg": "", "ts": time.time()})
            resp = _call_claude(key, model, messages)
            for k in usage:
                usage[k] += int((resp.get("usage") or {}).get(k, 0))
            content = resp.get("content") or []
            messages.append({"role": "assistant", "content": content})
            if resp.get("stop_reason") != "tool_use":
                break
            results = []
            for b in content:
                if b.get("type") != "tool_use":
                    continue
                name, args = b.get("name"), b.get("input") or {}
                short = args.get("path") or args.get("pattern") or args.get("command") or ""
                _PROGRESS[sess_key].update({"tool": name, "arg": str(short)[:80], "ts": time.time()})
                before = set(_PROPOSALS)
                try:
                    out = TOOLS[name](**args)
                    ok = True
                except Exception as exc:
                    out, ok = f"FEHLER: {exc}", False
                for pid in set(_PROPOSALS) - before:
                    new_props.append(_PROPOSALS[pid])
                tool_log.append({"tool": name, "arg": str(short)[:160], "ok": ok})
                results.append({"type": "tool_result", "tool_use_id": b.get("id"),
                                "content": out[:60_000], "is_error": not ok})
            messages.append({"role": "user", "content": results})
          else:
            messages.append({"role": "assistant", "content": [{"type": "text",
                             "text": f"(Abgebrochen nach {MAX_TOOL_ROUNDS} Werkzeug-Runden – bitte Auftrag eingrenzen.)"}]})
        finally:
          _PROGRESS.pop(sess_key, None)
        reply = "\n".join(b.get("text", "") for b in messages[-1]["content"] if b.get("type") == "text")
        return {"messages": messages, "reply": reply, "tool_log": tool_log,
                "proposals": new_props, "model": model, "usage": usage, "account_label": account_label}

    @router.post("/apply/{pid}")
    def cc_apply(pid: str, request: Request):
        _guard(request)
        p = _PROPOSALS.get(pid)
        if not p:
            raise HTTPException(404, "Vorschlag nicht gefunden (Server neu gestartet?)")
        if p["status"] != "pending":
            raise HTTPException(409, f"Vorschlag ist bereits {p['status']}")
        if p["type"] == "edit":
            f = _safe_path(p["path"], must_exist=False)
            if f.exists():
                raw = f.read_bytes()
                text = _read_text(f)
                crlf = "\r\n" in text
                norm = text.replace("\r\n", "\n")
                old = p["old_str"].replace("\r\n", "\n")
                if norm.count(old) != 1:
                    p["status"] = "failed"
                    raise HTTPException(409, "Datei hat sich geaendert – old_str nicht mehr eindeutig. Bitte Claude erneut fragen.")
                new_text = norm.replace(old, p["new_str"].replace("\r\n", "\n"), 1)
                if crlf:
                    new_text = new_text.replace("\n", "\r\n")
                bak = f.with_name(f.name + f".bak-console-{datetime.now():%Y%m%d-%H%M%S}")
                bak.write_bytes(raw)
                f.write_bytes(new_text.encode("utf-8"))
                result = f"Geaendert: {p['path']} (Sicherung: {bak.name})"
            else:
                f.parent.mkdir(parents=True, exist_ok=True)
                f.write_bytes(p["new_str"].encode("utf-8"))
                result = f"Neue Datei angelegt: {p['path']}"
            p["status"], p["result"] = "applied", result
            return {"ok": True, "result": result, "proposal": p}
        # Befehl
        cwd = _safe_path(p["cwd"])
        try:
            r = subprocess.run(p["command"], shell=True, cwd=str(cwd), capture_output=True, timeout=120)
            dec = lambda b: (b or b"").decode("utf-8", errors="replace") if b"\x00" not in (b or b"") else (b or b"").decode("utf-16", errors="replace")
            out = (dec(r.stdout) + (("\n[stderr]\n" + dec(r.stderr)) if r.stderr else ""))[-20_000:]
            result = f"Exit-Code {r.returncode}\n{out}"
            p["status"] = "applied"
        except subprocess.TimeoutExpired:
            result, p["status"] = "Abbruch: Timeout nach 120 s", "failed"
        p["result"] = result
        return {"ok": p["status"] == "applied", "result": result, "proposal": p}

    @router.post("/reject/{pid}")
    def cc_reject(pid: str, request: Request):
        _guard(request)
        p = _PROPOSALS.get(pid)
        if not p:
            raise HTTPException(404, "Vorschlag nicht gefunden")
        if p["status"] == "pending":
            p["status"] = "rejected"
        return {"ok": True, "proposal": p}

    return router
