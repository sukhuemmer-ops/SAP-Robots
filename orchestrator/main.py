"""
SAP Robot Orchestrator
======================
FastAPI-Backend, das das Cockpit (Web-UI) mit den Workern (Windows-VMs mit SAP GUI)
verbindet. Verantwortlichkeiten:

* Persistente Speicherung von Robots, Tasks, Zeitplaenen, Runs (SQLite via SQLAlchemy)
* REST-API fuer das Cockpit (Tasks anlegen, starten, Status abfragen)
* Job-Queue: Worker pollen offene Runs und melden Ergebnisse zurueck
* Scheduler (APScheduler) fuer wiederkehrende Laeufe

Starten (Entwicklung):
    pip install -r requirements.txt
    uvicorn main:app --reload --host 0.0.0.0 --port 8000

API-Doku (automatisch):
    https://localhost:8000/docs
"""
from __future__ import annotations

import asyncio
import logging
import os
import pathlib
from contextlib import asynccontextmanager
from datetime import datetime
from typing import List, Optional

from apscheduler.schedulers.background import BackgroundScheduler
from apscheduler.triggers.cron import CronTrigger
from apscheduler.triggers.date import DateTrigger
import io
from fastapi import Body, Depends, FastAPI, File, Form, HTTPException, Response, UploadFile, status
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import Response, StreamingResponse

# Verschlüsselung – Modul liegt im Projektstamm (ein Verzeichnis über orchestrator/)
import sys as _sys
import pathlib as _pathlib
_PROJ_ROOT = _pathlib.Path(__file__).parent.parent
if str(_PROJ_ROOT) not in _sys.path:
    _sys.path.insert(0, str(_PROJ_ROOT))
try:
    from crypto import encrypt as _enc, decrypt as _dec  # type: ignore
    _CRYPTO_OK = True
except ImportError:
    _CRYPTO_OK = False
    def _enc(v): return v   # type: ignore
    def _dec(v): return v   # type: ignore
from fastapi.middleware.cors import CORSMiddleware
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel
from sqlalchemy import (Boolean, Column, DateTime, Float, ForeignKey, Integer, String, Text,
                        create_engine, text)
from sqlalchemy.orm import (DeclarativeBase, Mapped, Session, mapped_column,
                            relationship, sessionmaker)

logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("orchestrator")

# G-20 (2026-10-08): neues Modul "U.S. Tariff" - PDF-Import (CBP Form 7501
# Entry Summary) uebernommen aus der eigenstaendigen Desktop-App unter
# C:\DEV\Tariff-Database (cbp7501_extractor.py), siehe
# orchestrator/us_tariff_extractor.py. Eigene SQLite-Datenbank
# (us_tariff.db, getrennt von orchestrator.db), Endpunkte unter /us-tariff/...
import us_tariff_extractor as _ustariff
import warranty_extractor as _warranty
import warranty_export as _warranty_export
try:
    _ustariff.get_connection().close()   # legt us_tariff.db + Schema an, falls noch nicht vorhanden
    log.info("U.S.-Tariff-Modul: Datenbank %s bereit.", _ustariff.DEFAULT_DB_PATH)
except Exception as _ustariff_exc:
    log.warning("U.S.-Tariff-Modul: Datenbank-Init fehlgeschlagen: %s", _ustariff_exc)

# G-26 (2026-10-12): neues Modul "IC-Pricing" - VK13-Konditionsexport
# (Inter-Company-Preise, Konditionsart PI01) hochladen und als formatierte
# Excel-Datei exportieren, siehe orchestrator/ic_pricing.py. Eigene SQLite-
# Datenbank (ic_pricing.db), Endpunkte unter /ic-pricing/...
import ic_pricing as _icpricing
try:
    _icpricing.get_connection().close()
    log.info("IC-Pricing-Modul: Datenbank %s bereit.", _icpricing.DEFAULT_DB_PATH)
except Exception as _icpricing_exc:
    log.warning("IC-Pricing-Modul: Datenbank-Init fehlgeschlagen: %s", _icpricing_exc)

# ----------------------------------------------------------------------------
# Datenbank — Pfad aus db_config.json oder Umgebungsvariable
# ----------------------------------------------------------------------------
_APP_ENV    = os.getenv("APP_ENV", "prod")
_ORC_DIR    = pathlib.Path(__file__).parent
_CONFIG_FILE = _ORC_DIR / "db_config.json"

import json as _json

def _load_db_path() -> str:
    """Liest den DB-Pfad aus db_config.json oder ORCHESTRATOR_DB-Env-Variable."""
    env_override = os.getenv("ORCHESTRATOR_DB", "").strip()
    if env_override:
        return env_override
    if _CONFIG_FILE.exists():
        try:
            cfg = _json.loads(_CONFIG_FILE.read_text(encoding="utf-8"))
            p = cfg.get("db_path", "").strip()
            if p:
                log.info("DB-Pfad aus db_config.json: %s", p)
                return p
        except Exception as exc:
            log.warning("db_config.json konnte nicht gelesen werden: %s", exc)
    default = str(_ORC_DIR / "orchestrator.db")
    return default

_DB_PATH    = _load_db_path()

# ── Buchungskreis-Registry (SEP & SEQ) ──────────────────────────────────────
BUKRS_LIST = [
    {"code": "VV9",  "name": "Catensys Holding",  "full": "Catensys Holding GmbH"},
    {"code": "0334", "name": "Catensys France",    "full": "Catensys France S.A.S."},
    {"code": "0435", "name": "Catensys Germany",   "full": "Catensys Germany GmbH"},
    {"code": "0436", "name": "Catensys China",     "full": "Catensys China Co. Ltd."},
    {"code": "0437", "name": "Catensys Slovakia",  "full": "Catensys Slovakia s.r.o."},
    {"code": "0438", "name": "Catensys Korea",     "full": "Catensys Korea Co. Ltd."},
    {"code": "0439", "name": "Catensys India",     "full": "Catensys India Pvt. Ltd."},
    {"code": "0440", "name": "Catensys US",        "full": "Catensys US Inc."},
    {"code": "0441", "name": "Catensys Japan",     "full": "Catensys Japan K.K."},
]
BUKRS_CODES = [b["code"] for b in BUKRS_LIST]

DATABASE_URL = f"sqlite:///{_DB_PATH}"
engine = create_engine(
    DATABASE_URL,
    connect_args={"check_same_thread": False, "timeout": 30},
)

# Rechnungen-PDF-Ablage (relativ zum Orchestrator-Verzeichnis → ../rechnungen/)
RECHNUNGEN_DIR = pathlib.Path(__file__).parent.parent / "rechnungen"
RECHNUNGEN_DIR.mkdir(parents=True, exist_ok=True)
INVOICES_DIR = pathlib.Path(__file__).parent.parent / "invoices"
INVOICES_DIR.mkdir(parents=True, exist_ok=True)
CONTRACTS_DIR = pathlib.Path(__file__).parent.parent / "cockpit" / "assets" / "contracts"
CONTRACTS_DIR.mkdir(parents=True, exist_ok=True)
RUECK_ATTACH_DIR = pathlib.Path(__file__).parent / "rueckstellung_attachments"
RUECK_ATTACH_DIR.mkdir(parents=True, exist_ok=True)
SessionLocal = sessionmaker(bind=engine, autoflush=False, autocommit=False)


class Base(DeclarativeBase):
    pass


class Robot(Base):
    __tablename__ = "robots"
    id: Mapped[str] = mapped_column(String(8), primary_key=True)  # AP/AR/GL/AA
    name: Mapped[str] = mapped_column(String(64))
    domain: Mapped[str] = mapped_column(String(64))
    tasks: Mapped[List["Task"]] = relationship(back_populates="robot")


class Task(Base):
    __tablename__ = "tasks"
    id: Mapped[int] = mapped_column(primary_key=True)
    robot_id: Mapped[str] = mapped_column(ForeignKey("robots.id"))
    name: Mapped[str] = mapped_column(String(128))
    tcode: Mapped[str] = mapped_column(String(64))           # z. B. "F110" oder "BAPI_ACC_DOCUMENT_POST"
    method: Mapped[str] = mapped_column(String(16))          # GUI | BAPI | OData | Batch
    description: Mapped[str] = mapped_column(Text, default="")
    parameters: Mapped[str] = mapped_column(Text, default="{}")  # JSON-String mit Default-Parametern
    robot: Mapped[Robot] = relationship(back_populates="tasks")
    runs: Mapped[List["Run"]] = relationship(back_populates="task", cascade="all, delete-orphan")


class Schedule(Base):
    __tablename__ = "schedules"
    id: Mapped[int] = mapped_column(primary_key=True)
    task_id: Mapped[int] = mapped_column(ForeignKey("tasks.id"))
    cron: Mapped[str] = mapped_column(String(64))            # z. B. "0 6 * * *"
    active: Mapped[int] = mapped_column(Integer, default=1)


class Run(Base):
    __tablename__ = "runs"
    id: Mapped[int] = mapped_column(primary_key=True)
    task_id: Mapped[int] = mapped_column(ForeignKey("tasks.id"))
    status: Mapped[str] = mapped_column(String(16), default="queued")   # queued|running|ok|error
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    started_at: Mapped[Optional[datetime]] = mapped_column(DateTime, nullable=True)
    finished_at: Mapped[Optional[datetime]] = mapped_column(DateTime, nullable=True)
    worker_id: Mapped[Optional[str]] = mapped_column(String(64), nullable=True)
    log: Mapped[str] = mapped_column(Text, default="")
    payload: Mapped[str] = mapped_column(Text, default="{}")  # JSON-Parameter fuer diesen Lauf
    task: Mapped[Task] = relationship(back_populates="runs")


class ZinsenSchedule(Base):
    """Monatlicher Buchungsplan fuer Zinsen (genau ein Eintrag, id=1)."""
    __tablename__ = "zinsen_schedule"
    id: Mapped[int]        = mapped_column(primary_key=True)
    cron: Mapped[str]      = mapped_column(String(64), default="30 7 30 * *")
    sap_system: Mapped[str]= mapped_column(String(8),  default="SEQ")
    active: Mapped[int]    = mapped_column(Integer,    default=1)


class ZinsenRunOnce(Base):
    """Einmalige Zinsbuchung zu einem bestimmten Zeitpunkt."""
    __tablename__ = "zinsen_run_once"
    id: Mapped[int]          = mapped_column(primary_key=True)
    fire_at: Mapped[datetime]= mapped_column(DateTime)
    sap_system: Mapped[str]  = mapped_column(String(8),  default="SEQ")
    periode: Mapped[str]     = mapped_column(String(8),  default="")   # z. B. "06/2026"
    status: Mapped[str]      = mapped_column(String(16), default="pending")  # pending|running|ok|error|cancelled
    bapi_jobs: Mapped[str]   = mapped_column(Text, default="[]")   # JSON-Array der BAPI-Aufrufe
    result: Mapped[str]      = mapped_column(Text, default="")     # JSON-Ergebnis nach Ausführung
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class PayrollImport(Base):
    """PayRoll-Import (FIBU LOGA CSV) – gespeichert nach dem Hochladen."""
    __tablename__ = "payroll_imports"
    id: Mapped[int]             = mapped_column(primary_key=True)
    doc_id: Mapped[str]         = mapped_column(String(64))          # LOGA-ID
    run_date: Mapped[str]       = mapped_column(String(32))          # TT.MM.JJJJ
    comp_code: Mapped[str]      = mapped_column(String(8))           # Buchungskreis
    currency: Mapped[str]       = mapped_column(String(4))
    row_count: Mapped[int]      = mapped_column(Integer, default=0)
    file_name: Mapped[str]      = mapped_column(String(256), default="")
    imported_by: Mapped[str]    = mapped_column(String(128), default="")  # SAP-Username
    sap_system: Mapped[str]     = mapped_column(String(16), default="")
    status: Mapped[str]         = mapped_column(String(16), default="imported")
    # imported | validated | booked | reversed | error
    booking_doc_nr: Mapped[str] = mapped_column(String(32), default="")
    storno_doc_nr:  Mapped[str] = mapped_column(String(32), default="")
    created_at: Mapped[datetime]= mapped_column(DateTime, default=datetime.utcnow)
    lines: Mapped[List["PayrollImportLine"]] = relationship(
        back_populates="imp", cascade="all, delete-orphan")


class PayrollImportLine(Base):
    """Einzelne Buchungszeile eines PayRoll-Imports."""
    __tablename__ = "payroll_import_lines"
    id: Mapped[int]           = mapped_column(primary_key=True)
    import_id: Mapped[int]    = mapped_column(ForeignKey("payroll_imports.id"))
    nr: Mapped[int]           = mapped_column(Integer)
    comp_code: Mapped[str]    = mapped_column(String(8))
    currency: Mapped[str]     = mapped_column(String(4))
    pk: Mapped[int]           = mapped_column(Integer)       # 40=Soll, 50=Haben
    account: Mapped[str]      = mapped_column(String(16))    # Sachkonto
    amount: Mapped[str]       = mapped_column(String(32))    # Betrag als String
    costcenter: Mapped[str]   = mapped_column(String(32), default="")
    assignment: Mapped[str]   = mapped_column(String(64), default="")
    item_text: Mapped[str]    = mapped_column(String(256), default="")
    tax_code: Mapped[str]     = mapped_column(String(8), default="")   # SAP-Vorsteuerkennzeichen (P-10)
    imp: Mapped["PayrollImport"] = relationship(back_populates="lines")


class PersRstImport(Base):
    """Personal-Rückstellung Import – gespeichert nach dem Excel-Upload."""
    __tablename__ = "pers_rst_imports"
    id:          Mapped[int]      = mapped_column(primary_key=True)
    periode:     Mapped[str]      = mapped_column(String(16))           # "07/2026"
    post_date:   Mapped[str]      = mapped_column(String(8),  default="") # "20260731"
    fisc_year:   Mapped[str]      = mapped_column(String(4),  default="")
    fisc_per:    Mapped[str]      = mapped_column(String(4),  default="")
    comp_code:   Mapped[str]      = mapped_column(String(8),  default="0435")
    currency:    Mapped[str]      = mapped_column(String(4),  default="EUR")
    file_name:   Mapped[str]      = mapped_column(String(256),default="")
    imported_by: Mapped[str]      = mapped_column(String(128),default="")
    row_count:   Mapped[int]      = mapped_column(Integer,    default=0)
    total_net:   Mapped[float]    = mapped_column(default=0.0)
    status:      Mapped[str]      = mapped_column(String(16), default="imported")
    # imported | booked | partial | error
    created_at:  Mapped[datetime] = mapped_column(DateTime,   default=datetime.utcnow)
    lines: Mapped[List["PersRstImportLine"]] = relationship(
        back_populates="imp", cascade="all, delete-orphan")


class PersRstImportLine(Base):
    """Einzelne Buchungszeile eines Personal-Rückstellung-Imports."""
    __tablename__ = "pers_rst_import_lines"
    id:          Mapped[int]   = mapped_column(primary_key=True)
    import_id:   Mapped[int]   = mapped_column(ForeignKey("pers_rst_imports.id"))
    nr:          Mapped[int]   = mapped_column(Integer)
    bezeichnung: Mapped[str]   = mapped_column(String(128), default="")
    typ:         Mapped[str]   = mapped_column(String(8),   default="")  # Lohn|SV
    kst:         Mapped[str]   = mapped_column(String(32),  default="")
    konto:       Mapped[str]   = mapped_column(String(16),  default="")
    gkto:        Mapped[str]   = mapped_column(String(16),  default="")
    betrag:      Mapped[float] = mapped_column(default=0.0)
    item_text:   Mapped[str]   = mapped_column(String(256), default="")
    doc_nr:      Mapped[str]   = mapped_column(String(32),  default="")
    status:      Mapped[str]   = mapped_column(String(16),  default="pending")
    # pending | booked | storniert | error
    error_msg:   Mapped[str]   = mapped_column(String(512), default="")
    storno_doc_nr: Mapped[str] = mapped_column(String(32),  default="")
    imp: Mapped["PersRstImport"] = relationship(back_populates="lines")


class InvoiceRecord(Base):
    """Rechnungsgruppe aus dem Excel-Import (Rechnungserstellungs-Modul)."""
    __tablename__ = "invoice_records"
    id:           Mapped[int]      = mapped_column(primary_key=True)
    group_key:    Mapped[str]      = mapped_column(String(128), unique=True)  # "103054|06/2026"
    kunden_nr:    Mapped[str]      = mapped_column(String(32))
    name:         Mapped[str]      = mapped_column(String(256), default="")
    periode:      Mapped[str]      = mapped_column(String(16))               # "06/2026"
    sap_date:     Mapped[str]      = mapped_column(String(8),  default="")
    leistungsart: Mapped[str]      = mapped_column(String(64), default="Management-Service")
    mwst_code:    Mapped[str]      = mapped_column(String(8),  default="Z4")
    waehrung:     Mapped[str]      = mapped_column(String(4),  default="EUR")
    zterm:        Mapped[str]      = mapped_column(String(4),  default="0001")  # Zahlungsbedingungen (G-83)
    tax_rate:     Mapped[str]      = mapped_column(String(4),  default="")      # "" = Automatisch (Ausland/IC), "19" = 19% Inland (G-84)
    total:        Mapped[float]    = mapped_column(default=0.0)
    status:       Mapped[str]      = mapped_column(String(32), default="offen")  # offen|erstellt|storniert
    invoice_nr:   Mapped[str]      = mapped_column(String(64), default="")
    order_nr:     Mapped[str]      = mapped_column(String(64), default="")
    positions_json: Mapped[str]    = mapped_column(Text,       default="[]")  # JSON-Array der Positionen
    is_storno:    Mapped[int]      = mapped_column(Integer,    default=0)
    bukrs:        Mapped[str]      = mapped_column(String(4),  default="0435")  # Buchungskreis
    sap_belnr:    Mapped[str]      = mapped_column(String(20), default="")      # SAP-Belegnummer nach CA-Buchung
    imported_at:  Mapped[datetime] = mapped_column(DateTime,   default=datetime.utcnow)
    updated_at:   Mapped[datetime] = mapped_column(DateTime,   default=datetime.utcnow)


class InvoiceEmailConfig(Base):
    """E-Mail-Konfiguration pro Kundennummer für automatischen Rechnungsversand."""
    __tablename__ = "invoice_email_configs"
    id:               Mapped[int]      = mapped_column(primary_key=True)
    kunden_nr:        Mapped[str]      = mapped_column(String(32), unique=True)
    name:             Mapped[str]      = mapped_column(String(256), default="")
    recipient_email:  Mapped[str]      = mapped_column(String(256))
    sender_email:     Mapped[str]      = mapped_column(String(256))
    smtp_host:        Mapped[str]      = mapped_column(String(256), default="")
    smtp_port:        Mapped[int]      = mapped_column(Integer,     default=587)
    smtp_user:        Mapped[str]      = mapped_column(String(256), default="")
    smtp_pass:        Mapped[str]      = mapped_column(String(256), default="")
    smtp_tls:         Mapped[int]      = mapped_column(Integer,     default=1)   # 1=STARTTLS
    subject_template: Mapped[str]      = mapped_column(Text, default="Rechnung {invoice_nr} – {name} – {periode}")
    body_template:    Mapped[str]      = mapped_column(Text, default="Sehr geehrte Damen und Herren,\n\nim Anhang finden Sie unsere Rechnung {invoice_nr} für den Zeitraum {periode}.\n\nMit freundlichen Grüßen\nCatensys Germany GmbH")
    status:           Mapped[str]      = mapped_column(String(16),  default="aktiv")   # aktiv|inaktiv
    auto_send:        Mapped[int]      = mapped_column(Integer,     default=0)    # 1=auto nach Erstellung
    created_at:       Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)
    updated_at:       Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)


class InvoiceEmailHistory(Base):
    """Versandprotokoll für Rechnungs-E-Mails."""
    __tablename__ = "invoice_email_history"
    id:               Mapped[int]      = mapped_column(primary_key=True)
    invoice_record_id: Mapped[int]     = mapped_column(Integer, default=0)
    kunden_nr:        Mapped[str]      = mapped_column(String(32), default="")
    invoice_nr:       Mapped[str]      = mapped_column(String(64), default="")
    periode:          Mapped[str]      = mapped_column(String(16), default="")
    recipient_email:  Mapped[str]      = mapped_column(String(256))
    sender_email:     Mapped[str]      = mapped_column(String(256))
    subject:          Mapped[str]      = mapped_column(String(512), default="")
    status:           Mapped[str]      = mapped_column(String(16),  default="ausstehend")  # gesendet|fehler|ausstehend
    error_msg:        Mapped[str]      = mapped_column(Text,        default="")
    sent_at:          Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)


class AiConfig(Base):
    """KI-Provider-Konfiguration (Claude / OpenAI) – wird von voice_bot.py geladen."""
    __tablename__ = "ai_config"
    id:         Mapped[int] = mapped_column(primary_key=True)
    provider:   Mapped[str] = mapped_column(String(32),  default="claude")   # claude | openai
    api_key:    Mapped[str] = mapped_column(Text,        default="")
    model:      Mapped[str] = mapped_column(String(128), default="")
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class ConsoleAccount(Base):
    """G-281 (2026-12-03): zusaetzliche, eigenstaendige Claude-Zugaenge NUR fuer die
    Claude-Konsole (orchestrator/claude_console.py). Getrennt von der globalen
    KI-Konfiguration (AiConfig/ai_config), die z.B. vom Sprachassistenten genutzt wird,
    damit mehrere Benutzer in der Konsole parallel mit ihrem EIGENEN API-Key arbeiten
    koennen, ohne sich gegenseitig den globalen Zugang zu ueberschreiben."""
    __tablename__ = "console_accounts"
    id:         Mapped[int] = mapped_column(primary_key=True)
    label:      Mapped[str] = mapped_column(String(128))             # z.B. "huemmkma@catensys.com"
    api_key:    Mapped[str] = mapped_column(Text,        default="")
    model:      Mapped[str] = mapped_column(String(128), default="")
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class SapUser(Base):
    """SAP-Benutzer fuer die Benutzerverwaltung im Cockpit.
    Passwort wird NICHT gespeichert – Eingabe erfolgt zur Laufzeit."""
    __tablename__ = "sap_users"
    id: Mapped[int] = mapped_column(primary_key=True)
    display_name: Mapped[str] = mapped_column(String(128))          # Anzeigename z. B. "Max Mustermann"
    sap_username: Mapped[str] = mapped_column(String(64))           # SAP-Login z. B. "MMUSTERMANN"
    sap_system: Mapped[str] = mapped_column(String(32), default="") # System-ID z. B. "SEP600"
    ashost: Mapped[str] = mapped_column(String(128), default="")    # Application-Server-Host
    sysnr: Mapped[str] = mapped_column(String(4), default="00")     # System-Nummer
    client: Mapped[str] = mapped_column(String(4), default="")      # Mandant z. B. "100"
    lang: Mapped[str] = mapped_column(String(4), default="DE")      # Anmeldesprache
    role: Mapped[str] = mapped_column(String(32), default="Standard") # System | Admin | Standard
    notes: Mapped[str] = mapped_column(Text, default="")
    active: Mapped[int] = mapped_column(Integer, default=1)
    le_companies: Mapped[str] = mapped_column(Text, default="")     # Komma-sep. BuKrs: "435,436,439"
    email: Mapped[str] = mapped_column(String(256), default="")     # E-Mail für Benachrichtigungen
    app_passwd_hash: Mapped[str] = mapped_column(Text, default="") # YCONN App-Passwort (pbkdf2, kein SAP)
    created_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class UserModulePermission(Base):  # noqa: E302 (defined below SapUser)
    """Modul-Berechtigungen je Benutzer und Gesellschaft.
    level: 0=Kein Zugriff, 1=Lesen, 2=Buchen, 3=Genehmigen (FCO/CEO)"""
    __tablename__ = "user_module_permissions"
    id:           Mapped[int] = mapped_column(primary_key=True)
    user_id:      Mapped[int] = mapped_column(Integer, ForeignKey("sap_users.id", ondelete="CASCADE"), index=True)
    company_code: Mapped[str] = mapped_column(String(8))
    module:       Mapped[str] = mapped_column(String(64))
    level:        Mapped[int] = mapped_column(Integer, default=0)


class LEPackageStatus(Base):
    """Fertigstellungs-Status einzelner LE-Package-Blätter je Gesellschaft/Geschäftsjahr."""
    __tablename__ = "le_package_status"
    id:                 Mapped[int]      = mapped_column(primary_key=True)
    company_code:       Mapped[str]      = mapped_column(String(8))
    fiscal_year:        Mapped[str]      = mapped_column(String(8))
    sheet_code:         Mapped[str]      = mapped_column(String(32))
    # Status: not_started | in_progress | validiert | erledigt | rueckfrage | fehler | na
    status:             Mapped[str]      = mapped_column(String(32), default="not_started")
    # Prüferstatus: not_submitted | submitted | approved | question
    pruefstatus:        Mapped[str]      = mapped_column(String(32), default="not_submitted")
    validation_errors:  Mapped[int]      = mapped_column(Integer, default=0)
    validation_warnings: Mapped[int]     = mapped_column(Integer, default=0)
    comment:            Mapped[str]      = mapped_column(Text, default="")
    updated_by:         Mapped[str]      = mapped_column(String(128), default="")
    updated_at:         Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class LEPackageQuery(Base):
    """Rückfragen (offene Fragen/Issues) je Sheet und Gesellschaft."""
    __tablename__ = "le_package_queries"
    id:           Mapped[int]      = mapped_column(primary_key=True)
    company_code: Mapped[str]      = mapped_column(String(8))
    fiscal_year:  Mapped[str]      = mapped_column(String(8))
    sheet_code:   Mapped[str]      = mapped_column(String(32))
    text:         Mapped[str]      = mapped_column(Text, default="")
    due_date:     Mapped[str]      = mapped_column(String(10), default="")   # ISO date
    status:       Mapped[str]      = mapped_column(String(16), default="open")  # open | resolved
    created_by:   Mapped[str]      = mapped_column(String(128), default="")
    created_at:   Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class LEPackageLucaNetImport(Base):
    """LucaNet-Import-Log je Gesellschaft/GJ."""
    __tablename__ = "le_package_lucanet_imports"
    id:           Mapped[int]      = mapped_column(primary_key=True)
    company_code: Mapped[str]      = mapped_column(String(8))
    fiscal_year:  Mapped[str]      = mapped_column(String(8))
    status:       Mapped[str]      = mapped_column(String(16), default="ok")  # ok | error
    message:      Mapped[str]      = mapped_column(Text, default="")
    imported_by:  Mapped[str]      = mapped_column(String(128), default="")
    imported_at:  Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class LEPackageConfig(Base):
    """LucaNet-OID-Konfiguration je Gesellschaft + Berichtstyp."""
    __tablename__ = "le_package_config"
    id:           Mapped[int]      = mapped_column(primary_key=True)
    company_code: Mapped[str]      = mapped_column(String(8))
    report_type:  Mapped[str]      = mapped_column(String(32))
    lucanet_oid:  Mapped[str]      = mapped_column(String(64), default="")
    notes:        Mapped[str]      = mapped_column(Text, default="")
    updated_at:   Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class LucaNetConnection(Base):
    """LucaNet-Verbindungskonfiguration (Singleton, id=1). Gespeichert in DB statt .env."""
    __tablename__ = "lucanet_connection"
    id:         Mapped[int]      = mapped_column(primary_key=True)
    url:        Mapped[str]      = mapped_column(String(256), default="")
    username:   Mapped[str]      = mapped_column(String(128), default="")
    password:   Mapped[str]      = mapped_column(String(256), default="")
    db_name:    Mapped[str]      = mapped_column(String(128), default="catensys")
    api_token:  Mapped[str]      = mapped_column(String(512), default="")   # direkter Bearer-Token (Alternative zu User/PW)
    login_path: Mapped[str]      = mapped_column(String(256), default="")   # custom Login-Pfad (leer = auto)
    model_key:  Mapped[str]      = mapped_column(String(64),  default="")   # LucaNet modelkey aus edgar.config (z.B. 21544)
    updated_by: Mapped[str]      = mapped_column(String(128), default="")
    updated_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class LEReportData(Base):
    """LucaNet-Positionsdaten aus Excel-Import (Bilanz, GuV, Cashflow etc.)."""
    __tablename__ = "le_report_data"
    id:           Mapped[int]      = mapped_column(primary_key=True)
    company_code: Mapped[str]      = mapped_column(String(8))
    fiscal_year:  Mapped[str]      = mapped_column(String(8))
    report_type:  Mapped[str]      = mapped_column(String(32))   # balance_sheet|pnl|cashflow|fassets|equity
    oid:          Mapped[str]      = mapped_column(String(128), default="")  # ln:goto/LNFC/catensys?oid=XXXX
    position:     Mapped[str]      = mapped_column(String(512), default="")  # Positionsbezeichnung (Col D)
    value:        Mapped[float]    = mapped_column(Float, default=0.0)       # Wert GJ (Col E)
    value_prev:   Mapped[float]    = mapped_column(Float, default=0.0)       # Wert VJ (Col F falls vorhanden)
    currency:     Mapped[str]      = mapped_column(String(8),  default="")
    period_end:   Mapped[str]      = mapped_column(String(20), default="")   # '2025-12-31'
    imported_by:  Mapped[str]      = mapped_column(String(128), default="")
    imported_at:  Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class LucaNetSqlConfig(Base):
    """SQL-Server-Verbindung zur Catensys_LucaNet_Export Datenbank (Singleton, id=1)."""
    __tablename__ = "lucanet_sql_config"
    id:         Mapped[int]      = mapped_column(primary_key=True)
    server:     Mapped[str]      = mapped_column(String(256), default="")   # IP oder Hostname
    port:       Mapped[int]      = mapped_column(Integer,     default=1433)
    database:   Mapped[str]      = mapped_column(String(128), default="Catensys_LucaNet_Export")
    username:   Mapped[str]      = mapped_column(String(128), default="")
    password:   Mapped[str]      = mapped_column(String(256), default="")
    driver:     Mapped[str]      = mapped_column(String(128), default="ODBC Driver 17 for SQL Server")
    updated_by: Mapped[str]      = mapped_column(String(128), default="")
    updated_at: Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)


class LESheetData(Base):
    """Zeilenwerte für Index-Sheets (Anhang 1-24, X1, X2) je Gesellschaft/GJ/Sheet."""
    __tablename__ = "le_sheet_data"
    id:           Mapped[int]      = mapped_column(primary_key=True)
    company_code: Mapped[str]      = mapped_column(String(8))
    fiscal_year:  Mapped[str]      = mapped_column(String(8))
    sheet_code:   Mapped[str]      = mapped_column(String(16))
    row_code:     Mapped[str]      = mapped_column(String(64))
    col_a:        Mapped[str]      = mapped_column(String(512), default="")   # Label / Beschreibung
    col_b:        Mapped[str]      = mapped_column(String(256), default="")   # Wert / Spalte B
    col_c:        Mapped[str]      = mapped_column(String(256), default="")   # Wert / Spalte C
    col_d:        Mapped[str]      = mapped_column(String(256), default="")   # Wert / Spalte D
    col_e:        Mapped[str]      = mapped_column(String(256), default="")   # Wert / Spalte E
    is_header:    Mapped[bool]     = mapped_column(default=False)
    sort_order:   Mapped[int]      = mapped_column(Integer, default=0)
    updated_by:   Mapped[str]      = mapped_column(String(128), default="")
    updated_at:   Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class FixedAsset(Base):
    """Fixed-Asset-Eingaben aus dem Cockpit (AS01/AS02), persistiert vor SAP-Übergabe."""
    __tablename__ = "fixed_assets"
    id:           Mapped[int]      = mapped_column(primary_key=True)
    bukrs:        Mapped[str]      = mapped_column(String(4),   default="0435")
    transaktion:  Mapped[str]      = mapped_column(String(8),   default="AS01")
    typ:          Mapped[str]      = mapped_column(String(16),  default="Kauf")      # Leasing | Kauf
    anlage_klasse: Mapped[str]     = mapped_column(String(8),   default="")
    buchungstext: Mapped[str]      = mapped_column(String(128), default="")
    kost_verantw: Mapped[str]      = mapped_column(String(64),  default="")
    anlage_bez:   Mapped[str]      = mapped_column(String(256), default="")
    aktiv_datum:  Mapped[str]      = mapped_column(String(10),  default="")
    kostenstelle: Mapped[str]      = mapped_column(String(32),  default="")
    werk:         Mapped[str]      = mapped_column(String(8),   default="")
    lieferant:    Mapped[str]      = mapped_column(String(16),  default="")
    po:           Mapped[str]      = mapped_column(String(64),  default="")
    innen_auf:    Mapped[str]      = mapped_column(String(16),  default="")
    nd_ifrs:      Mapped[str]      = mapped_column(String(4),   default="5")
    nd_hgb:       Mapped[str]      = mapped_column(String(4),   default="5")
    serien_nr:    Mapped[str]      = mapped_column(String(64),  default="")
    quantity:     Mapped[str]      = mapped_column(String(8),   default="1")
    # SAP-Ergebnis (nach AS01-Ausführung befüllt)
    anlage_nr:    Mapped[str]      = mapped_column(String(16),  default="")
    sap_status:   Mapped[str]      = mapped_column(String(16),  default="offen")     # offen | angelegt | fehler
    sap_message:  Mapped[str]      = mapped_column(Text,        default="")
    created_by:   Mapped[str]      = mapped_column(String(64),  default="")
    created_at:   Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)
    updated_at:   Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)


# ============================================================================
# 3W SMART DATABASE ENGINE
# ============================================================================
# Layer 2: 3W-Schicht — WHO did WHAT and WHY (Buchungs-Audit-Trail)
# ============================================================================
class ThreeWAnswer(Base):
    """10W-Schicht: Vollständiges Wissensmodell — Wer/Was/Warum/Wie/Wann/Wo/Womit/Risiken/Alternativen/Erfahrung/Ergebnis."""
    __tablename__ = "three_w_answers"
    id:             Mapped[int]      = mapped_column(primary_key=True)
    # W1 – WER (WHO)
    who:            Mapped[str]      = mapped_column(String(64))
    # W2 – WAS (WHAT)
    action_type:    Mapped[str]      = mapped_column(String(64))
    action_desc:    Mapped[str]      = mapped_column(String(512), default="")
    object_ref:     Mapped[str]      = mapped_column(String(128), default="")
    module:         Mapped[str]      = mapped_column(String(32),  default="")
    # W3 – WARUM (WHY)
    business_rule:  Mapped[str]      = mapped_column(String(64),  default="")
    why_desc:       Mapped[str]      = mapped_column(String(512), default="")
    # W4 – WIE (HOW) — Methode, Prozess, Werkzeug
    wie:            Mapped[str]      = mapped_column(String(512), default="")
    # W5 – WANN (WHEN) — geplant vs. tatsächlich
    when_ts:        Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)
    wann_geplant:   Mapped[Optional[datetime]] = mapped_column(DateTime, nullable=True)
    # W6 – WO (WHERE) — System, Modul, Pfad, Buchungskreis
    wo:             Mapped[str]      = mapped_column(String(256), default="")
    sap_system:     Mapped[str]      = mapped_column(String(8),   default="")
    comp_code:      Mapped[str]      = mapped_column(String(8),   default="")
    periode:        Mapped[str]      = mapped_column(String(16),  default="")
    # W7 – WOMIT (WITH WHAT) — BAPI, Werkzeug, Ressourcen
    womit:          Mapped[str]      = mapped_column(String(512), default="")
    # W8 – WELCHE RISIKEN (WHICH RISKS)
    risiken:        Mapped[str]      = mapped_column(Text,        default="")
    # W9 – WELCHE ALTERNATIVEN (WHICH ALTERNATIVES)
    alternativen:   Mapped[str]      = mapped_column(Text,        default="")
    # W10 – WELCHE ERFAHRUNG / WELCHES ERGEBNIS (EXPERIENCE + RESULT)
    erfahrung:      Mapped[str]      = mapped_column(Text,        default="")
    ergebnis:       Mapped[str]      = mapped_column(Text,        default="")
    # META
    status:         Mapped[str]      = mapped_column(String(16),  default="ok")
    metadata_json:  Mapped[str]      = mapped_column(Text,        default="{}")


# ============================================================================
# KNOWLEDGE UNIVERSE — 13-Schichten-Wissensmodell
# ============================================================================
class KnowledgeUniverse(Base):
    """Knowledge Universe: Strukturiertes Wissen in 13 Schichten.
    Jedes Objekt ist kein Datensatz — es ist Wissen mit Kontext, Beziehung und Herkunft."""
    __tablename__ = "knowledge_universe"
    id:            Mapped[int]      = mapped_column(primary_key=True)
    # Klassifikation
    layer:         Mapped[str]      = mapped_column(String(32))
    # business|finance|sap|ai|human|learning|prediction|experience|rule|process|risk|audit|innovation
    object_type:   Mapped[str]      = mapped_column(String(32), default="concept")
    # concept|entity|rule|pattern|decision|risk|process|experience|prediction|fact
    key:           Mapped[str]      = mapped_column(String(256), unique=True)  # eindeutiger Schlüssel
    title:         Mapped[str]      = mapped_column(String(512))
    summary:       Mapped[str]      = mapped_column(String(1024), default="")
    body_json:     Mapped[str]      = mapped_column(Text, default="{}")  # strukturierter Inhalt
    # Wissensqualität
    confidence:    Mapped[int]      = mapped_column(Integer, default=3)   # 1–5
    importance:    Mapped[int]      = mapped_column(Integer, default=3)   # 1–5
    # Herkunft
    source_module: Mapped[str]      = mapped_column(String(32),  default="")
    source_ref:    Mapped[str]      = mapped_column(String(256), default="")
    source_type:   Mapped[str]      = mapped_column(String(32),  default="manual")
    # manual|automatic|sap|document|experience|ai
    created_by:    Mapped[str]      = mapped_column(String(64),  default="system")
    # Kontext
    tags_json:     Mapped[str]      = mapped_column(Text, default="[]")
    valid_from:    Mapped[Optional[datetime]] = mapped_column(DateTime, nullable=True)
    valid_until:   Mapped[Optional[datetime]] = mapped_column(DateTime, nullable=True)
    active:        Mapped[int]      = mapped_column(Integer, default=1)
    created_at:    Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    updated_at:    Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    relations:     Mapped[List["KnowledgeRelation"]] = relationship(
        "KnowledgeRelation", foreign_keys="KnowledgeRelation.from_id",
        back_populates="from_node", cascade="all, delete-orphan")


class KnowledgeRelation(Base):
    """Wissensbeziehungen: Wie Wissen miteinander verbunden ist."""
    __tablename__ = "knowledge_relations"
    id:            Mapped[int]  = mapped_column(primary_key=True)
    from_id:       Mapped[int]  = mapped_column(ForeignKey("knowledge_universe.id"))
    to_id:         Mapped[int]  = mapped_column(ForeignKey("knowledge_universe.id"))
    relation_type: Mapped[str]  = mapped_column(String(32))
    # depends_on|contradicts|supports|derives_from|replaces|extends|causes|prevents
    strength:      Mapped[int]  = mapped_column(Integer, default=3)  # 1–5
    note:          Mapped[str]  = mapped_column(String(512), default="")
    created_at:    Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    from_node:     Mapped["KnowledgeUniverse"] = relationship(
        "KnowledgeUniverse", foreign_keys=[from_id], back_populates="relations")


# ============================================================================
# KNOWLEDGE DECISION ENGINE — Argumentations- und Begründungslogik
# ============================================================================
class DecisionRequest(Base):
    """Decision Engine: Jede Entscheidung wird vollständig begründet.
    Das System argumentiert — es entscheidet nicht blind."""
    __tablename__ = "decision_requests"
    id:               Mapped[int]      = mapped_column(primary_key=True)
    # Frage / Kontext
    question:         Mapped[str]      = mapped_column(Text)
    context_json:     Mapped[str]      = mapped_column(Text, default="{}")
    # Wer fragte / welches Modul
    asked_by:         Mapped[str]      = mapped_column(String(64), default="")
    module:           Mapped[str]      = mapped_column(String(32), default="")
    # Entscheidungsergebnis
    recommendation:   Mapped[str]      = mapped_column(Text, default="")
    # Pro-Argumente
    arguments_pro:    Mapped[str]      = mapped_column(Text, default="[]")    # JSON
    # Contra-Argumente
    arguments_contra: Mapped[str]      = mapped_column(Text, default="[]")    # JSON
    # Risiken
    risks_json:       Mapped[str]      = mapped_column(Text, default="[]")    # JSON
    # Alternativen
    alternatives_json:Mapped[str]      = mapped_column(Text, default="[]")    # JSON
    # Referenziertes Wissen
    knowledge_refs:   Mapped[str]      = mapped_column(Text, default="[]")    # JSON: [knowledge_universe.id]
    # Qualität
    confidence:       Mapped[int]      = mapped_column(Integer, default=3)    # 1–5
    decided_by:       Mapped[str]      = mapped_column(String(16), default="engine")  # engine|human
    # Status
    status:           Mapped[str]      = mapped_column(String(16), default="pending")
    # pending|decided|overridden|archived
    human_override:   Mapped[str]      = mapped_column(Text, default="")
    rationale:        Mapped[str]      = mapped_column(Text, default="")
    # Zeitstempel
    created_at:       Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    decided_at:       Mapped[Optional[datetime]] = mapped_column(DateTime, nullable=True)
    # Lerneffekt: wurde die Entscheidung korrekt? (Feedback-Loop)
    outcome_correct:  Mapped[Optional[int]] = mapped_column(Integer, nullable=True)  # 1=korrekt, 0=falsch
    outcome_note:     Mapped[str]      = mapped_column(Text, default="")


# ============================================================================
# Layer 3: Wissensschicht — Buchungsregeln, BAPI-Muster, Fehlerlösungen
# ============================================================================
class KnowledgeItem(Base):
    """Wissensschicht: Strukturiertes Domänenwissen aus dem Buchungsbetrieb."""
    __tablename__ = "knowledge_items"
    id:            Mapped[int]      = mapped_column(primary_key=True)
    category:      Mapped[str]      = mapped_column(String(32))   # rule | bapi | error | note | pattern
    key:           Mapped[str]      = mapped_column(String(128))  # Eindeutiger Schlüssel
    title:         Mapped[str]      = mapped_column(String(256))
    body:          Mapped[str]      = mapped_column(Text, default="")  # Markdown-Inhalt
    source_module: Mapped[str]      = mapped_column(String(32),  default="")  # zinsen | payroll | rechnung
    source_ref:    Mapped[str]      = mapped_column(String(128), default="")  # z.B. "three_w_answers:42"
    tags_json:     Mapped[str]      = mapped_column(Text,        default="[]")  # JSON-Array
    confidence:    Mapped[int]      = mapped_column(Integer,     default=3)   # 1–5
    active:        Mapped[int]      = mapped_column(Integer,     default=1)
    created_at:    Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)
    updated_at:    Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)


# ============================================================================
# Layer 4: Lernschicht — Aggregierte Muster und Statistiken
# ============================================================================
class LearningPattern(Base):
    """Lernschicht: Automatisch erkannte Buchungsmuster aus dem Betrieb."""
    __tablename__ = "learning_patterns"
    id:               Mapped[int]      = mapped_column(primary_key=True)
    pattern_type:     Mapped[str]      = mapped_column(String(64))   # booking_frequency | error_rate | amount_drift
    pattern_key:      Mapped[str]      = mapped_column(String(128))  # z.B. "zinsen:044:monthly_amount"
    description:      Mapped[str]      = mapped_column(String(512), default="")
    occurrence_count: Mapped[int]      = mapped_column(Integer,     default=1)
    last_seen:        Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)
    data_json:        Mapped[str]      = mapped_column(Text,        default="{}")  # Statistik-Rohdaten
    created_at:       Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)


# ============================================================================
# Layer 5: Reorganisationsschicht — Verbesserungsvorschläge (nie automatisch)
# ============================================================================
class StructureSuggestion(Base):
    """Reorganisationsschicht: Strukturvorschläge — werden NIEMALS automatisch umgesetzt."""
    __tablename__ = "structure_suggestions"
    id:           Mapped[int]              = mapped_column(primary_key=True)
    stype:        Mapped[str]              = mapped_column(String(32))   # db_schema | workflow | ui | data_quality
    title:        Mapped[str]              = mapped_column(String(256))
    description:  Mapped[str]             = mapped_column(Text, default="")
    priority:     Mapped[int]             = mapped_column(Integer,  default=3)  # 1=niedrig … 5=kritisch
    status:       Mapped[str]             = mapped_column(String(16), default="open")  # open | accepted | rejected | done
    proposed_by:  Mapped[str]             = mapped_column(String(64), default="system")
    proposed_at:  Mapped[datetime]        = mapped_column(DateTime,  default=datetime.utcnow)
    decided_at:   Mapped[Optional[datetime]] = mapped_column(DateTime, nullable=True)
    notes:        Mapped[str]             = mapped_column(Text, default="")


# ============================================================================
# Layer 6: Governance-Schicht — App-Regeln persistent in der DB
# ============================================================================
class ZtermChangeLog(Base):
    """Protokoll aller Zahlungsbedingungsänderungen (XD02 / VA42)."""
    __tablename__ = "zterm_change_log"
    id:          Mapped[int]      = mapped_column(primary_key=True)
    kunnr:       Mapped[str]      = mapped_column(String(10))
    kname:       Mapped[str]      = mapped_column(String(100), default="")
    bukrs:       Mapped[str]      = mapped_column(String(4), default="")
    tcode:       Mapped[str]      = mapped_column(String(10))
    vbeln:       Mapped[str]      = mapped_column(String(10), default="")
    zterm_old:   Mapped[str]      = mapped_column(String(10), default="")
    zterm_new:   Mapped[str]      = mapped_column(String(10))
    sap_system:  Mapped[str]      = mapped_column(String(10), default="")
    changed_by:  Mapped[str]      = mapped_column(String(50))
    changed_at:  Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    status:      Mapped[str]      = mapped_column(String(10), default="ok")
    note:        Mapped[str]      = mapped_column(Text, default="")


class GovernanceRule(Base):
    """Governance-Schicht: App-Regeln dauerhaft in der DB (Single Source of Truth)."""
    __tablename__ = "governance_rules"
    id:          Mapped[int]      = mapped_column(primary_key=True)
    rule_id:     Mapped[str]      = mapped_column(String(16), unique=True)  # G-5, G-7, Z-5-R, P-10 …
    module:      Mapped[str]      = mapped_column(String(32), default="global")  # global | zinsen | payroll | rechnung
    title:       Mapped[str]      = mapped_column(String(256))
    description: Mapped[str]      = mapped_column(Text, default="")
    priority:    Mapped[int]      = mapped_column(Integer, default=3)  # 1=info … 5=kritisch/sicherheitsrelevant
    active:      Mapped[int]      = mapped_column(Integer, default=1)
    created_at:  Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class ModuleVersion(Base):
    """Versions-Snapshot ganzer Dateien — automatisch nach erfolgreichem Modul-Lauf."""
    __tablename__ = "module_versions"
    id:             Mapped[int]      = mapped_column(primary_key=True)
    module_name:    Mapped[str]      = mapped_column(String(128))   # z.B. "handlers.py"
    version_number: Mapped[int]      = mapped_column(Integer)       # Auto-Zähler pro Modul
    file_path:      Mapped[str]      = mapped_column(String(512))   # absoluter Pfad
    file_content:   Mapped[str]      = mapped_column(Text)          # kompletter Dateiinhalt
    file_hash:      Mapped[str]      = mapped_column(String(64))    # SHA-256 — Duplikat-Schutz
    file_size:      Mapped[int]      = mapped_column(Integer, default=0)
    triggered_by:   Mapped[str]      = mapped_column(String(128), default="")  # Handler-Name
    description:    Mapped[str]      = mapped_column(Text, default="")
    created_at:     Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class RueckstellungRequest(Base):
    """Rückstellungs-/Abgrenzungsantrag – 3-Schritt-Workflow: Erstellung → Approval → Buchung."""
    __tablename__ = "rueckstellung_requests"
    id:               Mapped[int]      = mapped_column(primary_key=True)
    workflow:         Mapped[str]      = mapped_column(String(16), default="direkt")
    kategorie:        Mapped[str]      = mapped_column(String(64), default="")
    art:              Mapped[str]      = mapped_column(String(64), default="")       # Rückstellung/Abgrenzung/Sonstige
    beschreibung:     Mapped[str]      = mapped_column(Text, default="")
    betrag:           Mapped[float]    = mapped_column(default=0.0)
    waehrung:         Mapped[str]      = mapped_column(String(4), default="EUR")
    konto_soll:       Mapped[str]      = mapped_column(String(16), default="")
    konto_haben:      Mapped[str]      = mapped_column(String(16), default="")
    kostenstelle:     Mapped[str]      = mapped_column(String(16), default="")
    bukrs_json:       Mapped[str]      = mapped_column(Text, default="[]")
    periode:          Mapped[str]      = mapped_column(String(16), default="")
    buchungsdatum:    Mapped[str]      = mapped_column(String(10), default="")
    referenz:         Mapped[str]      = mapped_column(String(128), default="")
    sap_system:       Mapped[str]      = mapped_column(String(16), default="SEQ")
    blart:            Mapped[str]      = mapped_column(String(4), default="SA")
    status:           Mapped[str]      = mapped_column(String(32), default="ausstehend")
    requires_approval: Mapped[int]    = mapped_column(Integer, default=1)
    submitted_by:       Mapped[str]      = mapped_column(String(128), default="")
    submitted_by_email: Mapped[str]      = mapped_column(String(256), default="")    # Einreicher E-Mail (für Reply-To)
    approver_name:      Mapped[str]      = mapped_column(String(128), default="")    # Genehmiger Name
    approver_email:     Mapped[str]      = mapped_column(String(256), default="")    # Genehmiger E-Mail
    approved_by:      Mapped[str]      = mapped_column(String(128), default="")
    approval_comment: Mapped[str]      = mapped_column(Text, default="")
    sap_doc_nrs:      Mapped[str]      = mapped_column(Text, default="")
    created_at:       Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    updated_at:       Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    approvals: Mapped[List["RueckstellungApproval"]] = relationship(
        back_populates="request", cascade="all, delete-orphan")


class RueckstellungApproval(Base):
    """Freigabe-/Ablehnungs-Protokoll für Rückstellungsanträge."""
    __tablename__ = "rueckstellung_approvals"
    id:         Mapped[int]      = mapped_column(primary_key=True)
    request_id: Mapped[int]      = mapped_column(ForeignKey("rueckstellung_requests.id"))
    action:     Mapped[str]      = mapped_column(String(32))
    actor:      Mapped[str]      = mapped_column(String(128), default="")
    comment:    Mapped[str]      = mapped_column(Text, default="")
    ts:         Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    request:    Mapped["RueckstellungRequest"] = relationship(back_populates="approvals")


class RueckstellungAttachment(Base):
    """Dateianhänge zu Rückstellungsanträgen (Drag & Drop Upload)."""
    __tablename__ = "rueckstellung_attachments"
    id:          Mapped[int]      = mapped_column(primary_key=True)
    request_id:  Mapped[int]      = mapped_column(ForeignKey("rueckstellung_requests.id"))
    filename:    Mapped[str]      = mapped_column(String(256), default="")
    filepath:    Mapped[str]      = mapped_column(String(512), default="")
    filesize:    Mapped[int]      = mapped_column(Integer, default=0)
    uploaded_at: Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    uploaded_by: Mapped[str]      = mapped_column(String(128), default="")


class RueckstellungSmtpConfig(Base):
    """Globale SMTP-Konfiguration für Rückstellungs-Benachrichtigungen (Singleton id=1)."""
    __tablename__ = "rueckstellung_smtp_config"
    id:        Mapped[int] = mapped_column(primary_key=True)
    smtp_host: Mapped[str] = mapped_column(String(256), default="")
    smtp_port: Mapped[int] = mapped_column(Integer, default=587)
    smtp_user: Mapped[str] = mapped_column(String(256), default="")
    smtp_pass: Mapped[str] = mapped_column(String(256), default="")
    smtp_from: Mapped[str] = mapped_column(String(256), default="")
    smtp_tls:  Mapped[int] = mapped_column(Integer, default=1)   # 1=STARTTLS, 2=SSL, 0=plain
    aktiv:     Mapped[int] = mapped_column(Integer, default=0)


class RueckstellungKontenplan(Base):
    """Admin-vordefinierte Sachkonten + Kostenstellen pro Gesellschaft/Kategorie/Art."""
    __tablename__ = "rueckstellung_kontenplan"
    id:           Mapped[int] = mapped_column(primary_key=True)
    bukrs:        Mapped[str] = mapped_column(String(8),   default="")   # leer = gilt für alle Gesellschaften
    kategorie:    Mapped[str] = mapped_column(String(64))
    art:          Mapped[str] = mapped_column(String(128), default="")   # Spezifischer Typ (z.B. "Urlaub")
    konto_soll:   Mapped[str] = mapped_column(String(16), default="")   # Bilanz-Konto
    konto_haben:  Mapped[str] = mapped_column(String(16), default="")   # Aufwandskonto (Gegenkonto)
    kostenstelle: Mapped[str] = mapped_column(String(16), default="")
    blart:        Mapped[str] = mapped_column(String(4),  default="SA")
    aktiv:        Mapped[int] = mapped_column(Integer,    default=1)
    sort_order:   Mapped[int] = mapped_column(Integer,    default=0)


class RueckstellungTemplate(Base):
    """Import-Vorlagen je Buchungskreis + Kategorie (indirekter Workflow)."""
    __tablename__ = "rueckstellung_templates"
    id:           Mapped[int] = mapped_column(primary_key=True)
    bukrs:        Mapped[str] = mapped_column(String(16), default="")   # "" = alle
    kategorie:    Mapped[str] = mapped_column(String(64), default="")   # "" = alle
    name:         Mapped[str] = mapped_column(String(128), default="")
    beschreibung: Mapped[str] = mapped_column(Text, default="")
    spalten_json: Mapped[str] = mapped_column(Text, default="[]")
    aktiv:        Mapped[int] = mapped_column(Integer, default=1)
    created_at:   Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    updated_at:   Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)




class AfaRun(Base):
    """Einmaliger AfA-Lauf (BAPI_AFAPOSTING_POST) zu einem bestimmten Zeitpunkt."""
    __tablename__ = "afa_runs"
    id:          Mapped[int]      = mapped_column(primary_key=True)
    fire_at:     Mapped[datetime] = mapped_column(DateTime)               # geplanter Startzeitpunkt (UTC)
    bukrs:       Mapped[str]      = mapped_column(String(8))              # Buchungskreis
    fiscal_year: Mapped[str]      = mapped_column(String(4))             # Geschäftsjahr
    period:      Mapped[str]      = mapped_column(String(2))             # Periode 01-12
    reason:      Mapped[str]      = mapped_column(String(1), default="1") # 1=Erst, 2=Wdh, 3=Neustart
    testrun:     Mapped[int]      = mapped_column(Integer, default=1)    # 1=Testlauf, 0=Echtlauf
    stop_on_warn:Mapped[int]      = mapped_column(Integer, default=0)
    posting_date:Mapped[str]      = mapped_column(String(8), default="") # YYYYMMDD (leer=auto)
    sap_system:  Mapped[str]      = mapped_column(String(8), default="SEQ")
    status:      Mapped[str]      = mapped_column(String(16), default="pending")
    # pending | running | ok | error | cancelled
    result:      Mapped[str]      = mapped_column(Text, default="")      # JSON-Ergebnis
    created_by:  Mapped[str]      = mapped_column(String(64), default="")
    created_at:  Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


# ----------------------------------------------------------------------------
# Pydantic-Schemas (API)
# ----------------------------------------------------------------------------
# ── AfaRun Schemas ──────────────────────────────────────────────────────────
class AfaRunIn(BaseModel):
    fire_at:      str               # ISO-Datetime lokale Zeit, z. B. "2026-07-31T23:00:00"
    bukrs:        str               # Buchungskreis
    fiscal_year:  str               # Geschäftsjahr
    period:       str               # Periode 01–12
    reason:       str  = "1"        # 1=Erstbuchung, 2=Wiederholen, 3=Neustart
    testrun:      bool = True
    stop_on_warn: bool = False
    posting_date: str  = ""         # YYYYMMDD; leer = letzter Tag der Periode
    sap_system:   str  = "SEP"   # G-5: immer SEP (Produktivsystem ab 07/2026)
    created_by:   str  = ""

class AfaRunOut(BaseModel):
    model_config = {"from_attributes": True}
    id:           int
    fire_at:      datetime
    bukrs:        str
    fiscal_year:  str
    period:       str
    reason:       str
    testrun:      int
    stop_on_warn: int
    posting_date: str
    sap_system:   str
    status:       str
    result:       str
    created_by:   str
    created_at:   datetime

# ── PayRoll Schemas ──────────────────────────────────────────────────────────
class PayrollLineIn(BaseModel):
    nr: int
    comp_code: str
    currency: str
    pk: int
    account: str
    amount: float
    costcenter: str = ""
    assignment: str = ""
    item_text: str = ""
    tax_code: str = ""   # SAP-Vorsteuerkennzeichen (App-Regel P-10, nur RESY-Zeilen)


class PayrollImportIn(BaseModel):
    doc_id: str
    run_date: str
    comp_code: str
    currency: str
    row_count: int
    file_name: str = ""
    imported_by: str = ""
    sap_system: str = ""
    lines: List[PayrollLineIn] = []


class PayrollLineUpdate(BaseModel):
    """Felder, die nach dem Import manuell korrigiert werden dürfen."""
    costcenter: Optional[str] = None
    item_text:  Optional[str] = None
    assignment: Optional[str] = None


class PayrollStatusIn(BaseModel):
    status: str          # validated | booked | error | reversed
    booking_doc_nr: str = ""


class PayrollStornoIn(BaseModel):
    storno_doc_nr: str = ""


class PersRstLineIn(BaseModel):
    nr:          int
    bezeichnung: str   = ""
    typ:         str   = ""
    kst:         str   = ""
    konto:       str
    gkto:        str
    betrag:      float
    item_text:   str   = ""


class PersRstImportIn(BaseModel):
    periode:     str
    post_date:   str   = ""
    fisc_year:   str   = ""
    fisc_per:    str   = ""
    comp_code:   str   = "0435"
    currency:    str   = "EUR"
    file_name:   str   = ""
    imported_by: str   = ""
    total_net:   float = 0.0
    lines: List[PersRstLineIn] = []


class PersRstLineStatusIn(BaseModel):
    status:    str        # booked | error
    doc_nr:    str = ""
    error_msg: str = ""


class InvoicePositionIn(BaseModel):
    buchungstext: str
    betrag: float


class InvoiceRecordIn(BaseModel):
    group_key:    str
    kunden_nr:    str
    name:         str  = ""
    periode:      str
    sap_date:     str  = ""
    leistungsart: str  = "Management-Service"
    mwst_code:    str  = "Z4"
    waehrung:     str  = "EUR"
    zterm:        str  = "0001"
    tax_rate:     str  = ""
    total:        float = 0.0
    status:       str  = "offen"
    invoice_nr:   str  = ""
    order_nr:     str  = ""
    positions:    List[InvoicePositionIn] = []
    is_storno:    int  = 0
    bukrs:        str  = "0435"


class InvoiceStatusIn(BaseModel):
    status:     str
    invoice_nr: Optional[str] = None   # None = nicht ändern; "" = explizit leeren
    order_nr:   Optional[str] = None
    sap_belnr:  str = ""   # SAP-Belegnummer nach CA-Eingangsrechnungsbuchung
    sap_msg:    str = ""


class InvoiceEmailConfigIn(BaseModel):
    kunden_nr:        str
    name:             str  = ""
    recipient_email:  str
    sender_email:     str
    smtp_host:        str  = ""
    smtp_port:        int  = 587
    smtp_user:        str  = ""
    smtp_pass:        str  = ""
    smtp_tls:         int  = 1
    subject_template: str  = "Rechnung {invoice_nr} – {name} – {periode}"
    body_template:    str  = "Sehr geehrte Damen und Herren,\n\nim Anhang finden Sie unsere Rechnung {invoice_nr} für den Zeitraum {periode}.\n\nMit freundlichen Grüßen\nCatensys Germany GmbH"
    status:           str  = "aktiv"
    auto_send:        int  = 0


# ── Fixed-Asset Schemas ───────────────────────────────────────────────────────
class FixedAssetIn(BaseModel):
    bukrs:         str = "0435"
    transaktion:   str = "AS01"
    typ:           str = "Kauf"
    anlage_klasse: str = ""
    buchungstext:  str = ""
    kost_verantw:  str = ""
    anlage_bez:    str = ""
    aktiv_datum:   str = ""
    kostenstelle:  str = ""
    werk:          str = ""
    lieferant:     str = ""
    po:            str = ""
    innen_auf:     str = ""
    nd_ifrs:       str = "5"
    nd_hgb:        str = "5"
    serien_nr:     str = ""
    quantity:      str = "1"
    anlage_nr:     str = ""
    sap_status:    str = "offen"
    sap_message:   str = ""
    created_by:    str = ""

class FixedAssetOut(FixedAssetIn):
    id:         int
    created_at: datetime
    updated_at: datetime
    class Config:
        from_attributes = True


class SapUserIn(BaseModel):
    display_name: str
    sap_username: str
    sap_system: str = ""
    ashost: str = ""
    sysnr: str = "00"
    client: str = ""
    lang: str = "DE"
    role: str = "Standard"  # System | Admin | Standard
    notes: str = ""
    active: int = 1
    le_companies: str = ""   # Komma-sep. BuKrs für LE-Package-Zugang, z. B. "435,436"
    email: str = ""          # E-Mail für Benachrichtigungen


class SapUserOut(SapUserIn):
    id: int
    created_at: str = ""   # Als String – robust gegen T vs. Space-Separator in SQLite

    class Config:
        from_attributes = True


class TaskIn(BaseModel):
    robot_id: str
    name: str
    tcode: str
    method: str
    description: str = ""
    parameters: str = "{}"


class TaskOut(TaskIn):
    id: int

    class Config:
        from_attributes = True


class RunOut(BaseModel):
    id: int
    task_id: int
    status: str
    created_at: datetime
    started_at: Optional[datetime]
    finished_at: Optional[datetime]
    worker_id: Optional[str]
    log: str

    class Config:
        from_attributes = True


class RunUpdate(BaseModel):
    status: str               # running | ok | error
    log: Optional[str] = None
    worker_id: Optional[str] = None


# ── 10W-Modell Schemas ────────────────────────────────────────────────────────
class ThreeWAnswerIn(BaseModel):
    # W1 WER
    who:           str
    # W2 WAS
    action_type:   str
    action_desc:   str  = ""
    object_ref:    str  = ""
    module:        str  = ""
    business_rule: str  = ""
    why_desc:      str  = ""
    sap_system:    str  = ""
    comp_code:     str  = ""
    periode:       str  = ""
    # W4 WIE
    wie:           str  = ""
    # W5 WANN
    wann_geplant:  Optional[datetime] = None
    # W6 WO
    wo:            str  = ""
    sap_system:    str  = ""
    comp_code:     str  = ""
    periode:       str  = ""
    # W7 WOMIT
    womit:         str  = ""
    # W8 WELCHE RISIKEN
    risiken:       str  = ""
    # W9 WELCHE ALTERNATIVEN
    alternativen:  str  = ""
    # W10 ERFAHRUNG + ERGEBNIS
    erfahrung:     str  = ""
    ergebnis:      str  = ""
    # META
    status:        str  = "ok"
    metadata_json: str  = "{}"


class ThreeWAnswerOut(ThreeWAnswerIn):
    id:      int
    when_ts: datetime
    class Config:
        from_attributes = True


# ── Knowledge Universe Schemas ────────────────────────────────────────────────
class KnowledgeUniverseIn(BaseModel):
    layer:         str
    object_type:   str  = "concept"
    key:           str
    title:         str
    summary:       str  = ""
    body_json:     str  = "{}"
    confidence:    int  = 3
    importance:    int  = 3
    source_module: str  = ""
    source_ref:    str  = ""
    source_type:   str  = "manual"
    created_by:    str  = "system"
    tags_json:     str  = "[]"
    valid_from:    Optional[datetime] = None
    valid_until:   Optional[datetime] = None
    active:        int  = 1


class KnowledgeUniverseOut(KnowledgeUniverseIn):
    id:         int
    created_at: datetime
    updated_at: datetime
    class Config:
        from_attributes = True


class KnowledgeRelationIn(BaseModel):
    from_id:       int
    to_id:         int
    relation_type: str
    strength:      int  = 3
    note:          str  = ""


class KnowledgeRelationOut(KnowledgeRelationIn):
    id:         int
    created_at: datetime
    class Config:
        from_attributes = True


# ── Decision Engine Schemas ────────────────────────────────────────────────────
class DecisionRequestIn(BaseModel):
    question:     str
    context_json: str  = "{}"
    asked_by:     str  = ""
    module:       str  = ""


class DecisionOut(BaseModel):
    id:                int
    question:          str
    recommendation:    str
    arguments_pro:     str
    arguments_contra:  str
    risks_json:        str
    alternatives_json: str
    knowledge_refs:    str
    confidence:        int
    decided_by:        str
    status:            str
    rationale:         str
    created_at:        datetime
    decided_at:        Optional[datetime]
    class Config:
        from_attributes = True


class KnowledgeItemIn(BaseModel):
    category:      str
    key:           str
    title:         str
    body:          str  = ""
    source_module: str  = ""
    source_ref:    str  = ""
    tags_json:     str  = "[]"
    confidence:    int  = 3
    active:        int  = 1


class KnowledgeItemOut(KnowledgeItemIn):
    id:         int
    created_at: datetime
    updated_at: datetime
    class Config:
        from_attributes = True


class StructureSuggestionIn(BaseModel):
    stype:       str
    title:       str
    description: str  = ""
    priority:    int  = 3
    status:      str  = "open"
    proposed_by: str  = "system"
    notes:       str  = ""


class StructureSuggestionOut(StructureSuggestionIn):
    id:          int
    proposed_at: datetime
    decided_at:  Optional[datetime]
    class Config:
        from_attributes = True


class GovernanceRuleIn(BaseModel):
    rule_id:     str
    module:      str  = "global"
    title:       str
    description: str  = ""
    priority:    int  = 3
    active:      int  = 1


class GovernanceRuleOut(GovernanceRuleIn):
    id:         int
    created_at: datetime
    class Config:
        from_attributes = True


# ----------------------------------------------------------------------------
# Lifecycle + Seed
# ----------------------------------------------------------------------------
def get_db():
    db = SessionLocal()
    try:
        yield db
    finally:
        db.close()


def seed_if_empty() -> None:
    """Legt die vier Robots an, falls die DB noch leer ist."""
    with SessionLocal() as db:
        if db.query(Robot).count() == 0:
            defaults = [
                ("AP", "Robot-AP", "Accounts Payable"),
                ("AR", "Robot-AR", "Accounts Receivable"),
                ("GL", "Robot-GL", "General Ledger"),
                ("AA", "Robot-AA", "Asset Accounting"),
            ]
            for rid, name, domain in defaults:
                db.add(Robot(id=rid, name=name, domain=domain))
            db.commit()
            log.info("Datenbank initialisiert mit 4 Robots.")
        # Zinsen-Task sicherstellen
        if not db.query(Task).filter(Task.tcode == "ZINSEN_BAPI").first():
            db.add(Task(robot_id="GL", name="Zinsbuchung IC-Darlehen",
                        tcode="ZINSEN_BAPI", method="BAPI",
                        description="Monatliche IC-Zinsbuchung via BAPI_ACC_DOCUMENT_POST"))
            db.commit()
            log.info("Zinsen-Task angelegt.")
        # ZinsenSchedule sicherstellen (id=1)
        if not db.get(ZinsenSchedule, 1):
            db.add(ZinsenSchedule(id=1, cron="30 7 30 * *", sap_system="SEQ", active=1))
            db.commit()
            log.info("ZinsenSchedule angelegt (Standard: Tag 30, 07:30, SEQ).")
        # ── 3W Governance-Seed: App-Regeln (nur falls noch keine vorhanden) ─────
        if db.query(GovernanceRule).count() == 0:
            _seed_governance_rules(db)
        # ── Rückstellungs-Kontenplan: immer idempotent sicherstellen ────────────
        _ensure_kontenplan(db)
        # ── Import-Vorlagen: Standard-Templates ───────────────────────────────
        if db.query(RueckstellungTemplate).count() == 0:
            _seed_rueck_templates(db)


def _seed_rueck_templates(db: Session) -> None:
    """Standard Import-Vorlagen für Rückstellungsanträge."""
    import json as _json
    templates = [
        ("", "", "Standard-Vorlage",
         "Universelle Vorlage für alle Buchungskreise und Kategorien",
         '[{"label": "Buchungstext", "field": "beschreibung", "required": true, "type": "text"}, {"label": "Betrag (EUR)", "field": "betrag", "required": true, "type": "number"}, {"label": "Kostenstelle", "field": "kostenstelle", "required": false, "type": "text"}, {"label": "Buchungsdatum", "field": "buchungsdatum", "required": true, "type": "date"}, {"label": "Periode (MM/JJJJ)", "field": "periode", "required": false, "type": "text"}, {"label": "Referenz", "field": "referenz", "required": false, "type": "text"}]'),
        ("", "Personalrückstellung", "Personalrückstellung-Vorlage",
         "Vorlage für Personalrückstellungen inkl. Kostenstelle und Mitarbeiteranzahl",
         '[{"label": "Buchungstext", "field": "beschreibung", "required": true, "type": "text"}, {"label": "Betrag (EUR)", "field": "betrag", "required": true, "type": "number"}, {"label": "Kostenstelle", "field": "kostenstelle", "required": true, "type": "text"}, {"label": "Periode (MM/JJJJ)", "field": "periode", "required": true, "type": "text"}, {"label": "Buchungsdatum", "field": "buchungsdatum", "required": true, "type": "date"}, {"label": "Mitarbeiteranzahl", "field": "referenz", "required": false, "type": "text"}]'),
    ]
    for bukrs, kat, name, beschr, cols in templates:
        db.add(RueckstellungTemplate(
            bukrs=bukrs, kategorie=kat, name=name,
            beschreibung=beschr, spalten_json=cols, aktiv=1))
    db.commit()
    log.info("Rückstellungs-Import-Vorlagen initialisiert (%d Einträge).", len(templates))


# Mapping-Tabelle der Rückstellungen
# Format: (bukrs, kategorie, art, konto_soll, konto_haben, kostenstelle, blart, sort_order)
# bukrs="" → gilt für alle Gesellschaften; bukrs="0435" → gesellschafts-spezifisch
_KONTENPLAN_DEFAULTS = [
    # ── Gesellschafts-spezifische Einträge (Bilanz-Konto + Aufwandskonto) ────────
    ("0334", "Personal",       "Urlaub",                            "399011", "631010", "", "SA",  1),
    ("0435", "Gewährleistung", "Sozialabgaben auf Urlaub & Bonus",  "390011", "640000", "", "SA",  2),
    ("0436", "Produktion",     "Bonus- und Tantiemen",              "390004", "645000", "", "SA",  3),
    ("0437", "Recht",          "Jubiläum",                          "399020", "668000", "", "SA",  4),
    ("0438", "Vertrieb",       "Jubiläum",                          "399028", "639000", "", "SA",  5),
    ("0439", "Steuern",        "Pension",                           "370000", "640000", "", "SA",  6),
    ("0440", "Prüfungskosten", "Pension - FRA",                     "370008", "677000", "", "SA",  7),
    ("0441", "Logistik",       "Altersteilzeit",                    "390002", "640000", "", "SA",  8),
    ("VV9",  "Sonstige",       "Gleitzeit",                         "390005", "682200", "", "SA",  9),
    # ── Globale Einträge (aus Excel; Aufwandskonto je Gesellschaft zu pflegen) ───
    ("", "Personal",       "Urlaub",                                "399011", "", "", "SA", 10),
    ("", "Personal",       "Weihnachtsgeld",                        "390012", "", "", "SA", 11),
    ("", "Personal",       "Sonstige Personalaufwendungen",         "390003", "", "", "SA", 12),
    ("", "Personal",       "Sonderzahlungen",                       "399012", "", "", "SA", 13),
    ("", "Personal",       "Variable Vergütung",                    "390007", "", "", "SA", 14),
    ("", "Gewährleistung", "Garantie",                              "391000", "", "", "SA", 15),
    ("", "Gewährleistung", "Instandhaltung",                        "398000", "", "", "SA", 16),
    ("", "Vertrieb",       "Drohverlust",                           "397000", "", "", "SA", 17),
    ("", "Vertrieb",       "Verkaufsaufwendungen (Boni und Rabatte)", "394510", "", "", "SA", 18),
    ("", "Vertrieb",       "Sonstige Rückstellung Vertrieb",        "394550", "", "", "SA", 19),
    ("", "Steuern",        "Sonstige Steuern",                      "389008", "", "", "SA", 20),
    ("", "Steuern",        "Latente Steuern",                       "385000", "", "", "SA", 21),
    ("", "Steuern",        "Körperschaftsteuer",                    "381000", "", "", "SA", 22),
    ("", "Steuern",        "Kapitalertragsteuer",                   "382000", "", "", "SA", 23),
    ("", "Prüfungskosten", "Honorare",                              "489050", "", "", "SA", 24),
    ("", "Logistik",       "Fracht",                                "394500", "", "", "SA", 25),
    ("", "Logistik",       "Zoll",                                  "394200", "", "", "SA", 26),
    ("", "Sonstige",       "Restrukturierung",                      "390001", "", "", "SA", 27),
    ("", "Sonstige",       "Ausstehende Rechnungen",                "393000", "", "", "SA", 28),
    ("", "Sonstige",       "Sonstige Rückstellungen",               "390000", "", "", "SA", 29),
]

# Gültige Kategorien — alle anderen werden beim Start bereinigt
_VALID_KATEGORIEN = {
    "Personal", "Gewährleistung", "Produktion", "Recht",
    "Vertrieb", "Steuern", "Prüfungskosten", "Logistik", "Sonstige",
}

def _seed_kontenplan(db: Session) -> None:
    """Erst-Befüllung (leere Tabelle)."""
    _ensure_kontenplan(db)

def _ensure_kontenplan(db: Session) -> None:
    """Idempotent: bereinigt ungültige Kategorien und fügt fehlende Mapping-Einträge hinzu."""
    # ── Schritt 1: Veraltete / falsch benannte Kategorien löschen ──────────────
    stale = db.query(RueckstellungKontenplan).filter(
        ~RueckstellungKontenplan.kategorie.in_(_VALID_KATEGORIEN)
    ).all()
    if stale:
        for s in stale:
            db.delete(s)
        db.commit()
        log.info("Kontenplan: %d veraltete Einträge (ungültige Kategorie) gelöscht.", len(stale))
    # ── Schritt 2: Fehlende Default-Einträge ergänzen ──────────────────────────
    added = 0
    for bukrs, kat, art, soll, haben, kst, blart, sort in _KONTENPLAN_DEFAULTS:
        exists = db.query(RueckstellungKontenplan).filter(
            RueckstellungKontenplan.bukrs     == bukrs,
            RueckstellungKontenplan.kategorie == kat,
            RueckstellungKontenplan.art       == art,
        ).first()
        if not exists:
            db.add(RueckstellungKontenplan(
                bukrs=bukrs, kategorie=kat, art=art,
                konto_soll=soll, konto_haben=haben,
                kostenstelle=kst, blart=blart, aktiv=1, sort_order=sort))
            added += 1
    if added:
        db.commit()
        log.info("Kontenplan: %d neue Mapping-Einträge ergänzt.", added)


def _seed_governance_rules(db: Session) -> None:
    """Legt die App-Regeln als Governance-Einträge an (einmalig beim ersten Start)."""
    rules = [
        # Global
        ("G-1",  "global",   5, "Passwörter niemals speichern",
         "Passwörter werden NICHT in der DB gespeichert. Eingabe nur zur Laufzeit / sessionStorage."),
        ("G-2",  "global",   5, "Kein .env-Commit",
         ".env-Dateien dürfen niemals ins Git-Repository committed werden."),
        ("G-5",  "zinsen",   5, "SAP-System aus session.sap_system (Priorität)",
         "SAP_CONN.system wird IMMER aus session.sap_system gesetzt, BEVOR session.ashost geprüft wird."),
        ("G-6",  "global",   4, "SEP/SEQ-Systemdefinition",
         "SEP = 172.28.189.8 (Produktion), SEQ = 172.28.189.11 (Qualitätssystem)."),
        ("G-7",  "global",   5, "RFC-Username immer aus session.sap_username",
         "RFC-Username kommt ausschließlich aus session.sap_username (HUEMMKMA). Nie aus manuellem Input."),
        ("G-9",  "global",   3, "Globaler Benutzer/SAP-System-Header",
         "Alle Cockpit-Seiten zeigen angemeldeten Benutzer + SAP-System (SEP/SEQ) via AUTH.renderHeader()."),
        # Zinsen
        ("Z-5",  "zinsen",   4, "Monatlicher Zinsbetrag: Tageszins × Monatstage",
         "Zinsen = Darlehensbetrag × Zinssatz / 360 × Tage. Z-5-R: Restschuld nach Rückzahlungen."),
        ("Z-5-R","zinsen",   4, "Restschuld-Zinsen bei Tilgungen",
         "Z-5 verwendet getLoanRestschuld(): Darlehensbetrag abzgl. aller Rückzahlungen bis Periodenende."),
        ("Z-SAP","zinsen",   5, "Buchungsnummer: 10-stellige BELNR aus OBJ_KEY links",
         "SAP-Belegnummer (BELNR) = linke 10 Zeichen von OBJ_KEY. Niemals aus BAPI_RETURN.MESSAGE."),
        # Payroll
        ("P-8",  "payroll",  3, "Einmal pro Monat – Duplikat-Sperre",
         "Pro Buchungskreis und Monat darf nur eine Lohnbuchhaltungsdatei importiert werden."),
        ("P-9",  "payroll",  3, "Booking Doc Nr: 18-stelliges OBJ_KEY-Format",
         "Format: BELNR(10) + BUKRS(4) + GJAHR(4) = 18 Stellen. Migration für 10-stellige Altdaten."),
        ("P-10", "payroll",  3, "Steuercode nur für RESY-Zeilen",
         "SAP-Vorsteuerkennzeichen (z.B. P1) wird nur bei RESY-Zeilen in payroll_import_lines gesetzt."),
        # Rechnung
        ("R-9",  "rechnung", 3, "1 Rechnung pro Tochter/Monat",
         "Pro Kunden-Nr und Periode darf nur eine Rechnung erstellt werden (Duplikat-Sperre)."),
    ]
    for rule_id, module, priority, title, description in rules:
        db.add(GovernanceRule(
            rule_id=rule_id, module=module, priority=priority,
            title=title, description=description, active=1,
        ))
    db.commit()
    log.info("Governance-Regeln angelegt (%d App-Regeln).", len(rules))


def _migrate_db() -> None:
    """Ergaenzt fehlende Spalten in bestehenden Tabellen (SQLite ALTER TABLE)."""
    import sqlite3
    db_path = DATABASE_URL.replace("sqlite:///", "")
    try:
        con = sqlite3.connect(db_path)
        cur = con.cursor()

        # sap_users: le_companies (neu ab v5 – LE-Package Gesellschafts-Zugang)
        cur.execute("PRAGMA table_info(sap_users)")
        su_cols = {row[1] for row in cur.fetchall()}
        if "le_companies" not in su_cols:
            cur.execute("ALTER TABLE sap_users ADD COLUMN le_companies TEXT NOT NULL DEFAULT ''")
            log.info("Migration: sap_users Spalte 'le_companies' hinzugefuegt.")
        if "email" not in su_cols:
            cur.execute("ALTER TABLE sap_users ADD COLUMN email VARCHAR(256) NOT NULL DEFAULT ''")
            log.info("Migration: sap_users Spalte 'email' hinzugefuegt.")
        if "app_passwd_hash" not in su_cols:
            cur.execute("ALTER TABLE sap_users ADD COLUMN app_passwd_hash TEXT NOT NULL DEFAULT ''")
            log.info("Migration: sap_users Spalte 'app_passwd_hash' hinzugefuegt.")
        # Rollen-Migration: Buchung / Readonly / Approver → Standard
        cur.execute(
            "UPDATE sap_users SET role = 'Standard' WHERE role IN ('Buchung','Readonly','Approver')"
        )
        if cur.rowcount:
            log.info("Migration: %d Benutzer-Rollen auf 'Standard' umgestellt.", cur.rowcount)
        # Bestehende Admins → System-User (volle Berechtigung inkl. System-Konfiguration)
        cur.execute(
            "UPDATE sap_users SET role = 'System' WHERE role = 'Admin'"
        )
        if cur.rowcount:
            log.info("Migration: %d Admin-Benutzer auf 'System' umgestellt.", cur.rowcount)
        con.commit()

        # zinsen_run_once: bapi_jobs, result (neu ab v2)
        cur.execute("PRAGMA table_info(zinsen_run_once)")
        existing = {row[1] for row in cur.fetchall()}
        for col, typedef in [
            ("bapi_jobs", "TEXT NOT NULL DEFAULT '[]'"),
            ("result",    "TEXT NOT NULL DEFAULT ''"),
        ]:
            if col not in existing:
                cur.execute(f"ALTER TABLE zinsen_run_once ADD COLUMN {col} {typedef}")
                log.info("Migration: Spalte '%s' zu zinsen_run_once hinzugefuegt.", col)

        # payroll_imports: created_at, sap_system (neu ab v3)
        cur.execute("PRAGMA table_info(payroll_imports)")
        pi_cols = {row[1] for row in cur.fetchall()}
        for col, typedef in [
            ("created_at",     "DATETIME"),
            ("sap_system",     "VARCHAR(8) NOT NULL DEFAULT 'SEQ'"),
            ("booking_doc_nr", "VARCHAR(32) NOT NULL DEFAULT ''"),
            ("storno_doc_nr",  "VARCHAR(32) NOT NULL DEFAULT ''"),
        ]:
            if col not in pi_cols:
                cur.execute(f"ALTER TABLE payroll_imports ADD COLUMN {col} {typedef}")
                log.info("Migration: Spalte '%s' zu payroll_imports hinzugefuegt.", col)

        # payroll_import_lines: assignment, item_text (neu ab v3)
        cur.execute("PRAGMA table_info(payroll_import_lines)")
        pl_cols = {row[1] for row in cur.fetchall()}
        for col, typedef in [
            ("assignment", "VARCHAR(64) NOT NULL DEFAULT ''"),
            ("item_text",  "VARCHAR(255) NOT NULL DEFAULT ''"),
            ("costcenter", "VARCHAR(32) NOT NULL DEFAULT ''"),
            ("tax_code",   "VARCHAR(8) NOT NULL DEFAULT ''"),   # P-10: SAP-Vorsteuerkennzeichen
        ]:
            if col not in pl_cols:
                cur.execute(f"ALTER TABLE payroll_import_lines ADD COLUMN {col} {typedef}")
                log.info("Migration: Spalte '%s' zu payroll_import_lines hinzugefuegt.", col)

        # pers_rst_import_lines: storno_doc_nr (neu – Storno-Feature Personal-RST)
        cur.execute("PRAGMA table_info(pers_rst_import_lines)")
        prl_cols = {row[1] for row in cur.fetchall()}
        for col, typedef in [
            ("storno_doc_nr", "VARCHAR(32) NOT NULL DEFAULT ''"),
        ]:
            if col not in prl_cols:
                cur.execute(f"ALTER TABLE pers_rst_import_lines ADD COLUMN {col} {typedef}")
                log.info("Migration: Spalte '%s' zu pers_rst_import_lines hinzugefuegt.", col)

        # App-Regel P-9: booking_doc_nr auf 18-stelliges OBJ_KEY-Format hochrechnen
        # Format: BELNR(10) + BUKRS(4) + GJAHR(4) = 18 Stellen
        # Bestehende Eintraege mit 10-stelliger Nummer werden automatisch migriert.
        cur.execute("""
            SELECT id, booking_doc_nr, comp_code, run_date
            FROM payroll_imports
            WHERE status = 'booked'
              AND length(booking_doc_nr) = 10
              AND booking_doc_nr GLOB '[0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9][0-9]'
        """)
        for row in cur.fetchall():
            imp_id, belnr, bukrs, run_date = row
            # Geschaeftsjahr aus run_date (Format: DD.MM.YYYY oder YYYY-MM-DD)
            gjahr = ''
            if run_date and len(run_date) >= 4:
                import re as _re
                m = _re.search(r'(\d{4})$', run_date) or _re.search(r'^(\d{4})', run_date)
                if m:
                    gjahr = m.group(1)
            if gjahr and bukrs and len(bukrs) <= 4:
                obj_key = belnr + bukrs.ljust(4)[:4] + gjahr
                if len(obj_key) == 18:
                    cur.execute("UPDATE payroll_imports SET booking_doc_nr = ? WHERE id = ?",
                                (obj_key, imp_id))
                    log.info("Migration P-9: Import #%s booking_doc_nr %s → %s", imp_id, belnr, obj_key)

        # ── 10W-Erweiterung: three_w_answers (W4–W10 + wann_geplant + wo + womit) ──
        cur.execute("PRAGMA table_info(three_w_answers)")
        tw_cols = {row[1] for row in cur.fetchall()}
        for col, typedef in [
            ("wie",          "TEXT NOT NULL DEFAULT ''"),
            ("wann_geplant", "DATETIME"),
            ("wo",           "TEXT NOT NULL DEFAULT ''"),
            ("womit",        "TEXT NOT NULL DEFAULT ''"),
            ("risiken",      "TEXT NOT NULL DEFAULT ''"),
            ("alternativen", "TEXT NOT NULL DEFAULT ''"),
            ("erfahrung",    "TEXT NOT NULL DEFAULT ''"),
            ("ergebnis",     "TEXT NOT NULL DEFAULT ''"),
        ]:
            if col not in tw_cols:
                cur.execute(f"ALTER TABLE three_w_answers ADD COLUMN {col} {typedef}")
                log.info("Migration 10W: Spalte '%s' zu three_w_answers hinzugefuegt.", col)

        # ── mgmt_invoice_runs: transaction → sap_transaction (Task #151) ──
        cur.execute("PRAGMA table_info(mgmt_invoice_runs)")
        mir_cols = {row[1] for row in cur.fetchall()}
        if "transaction" in mir_cols and "sap_transaction" not in mir_cols:
            # Umbenennung via temporäre Tabelle (SQLite unterstützt kein RENAME COLUMN < 3.25)
            cur.execute("ALTER TABLE mgmt_invoice_runs ADD COLUMN sap_transaction TEXT NOT NULL DEFAULT ''")
            cur.execute("UPDATE mgmt_invoice_runs SET sap_transaction = \"transaction\"")
            log.info("Migration: mgmt_invoice_runs.transaction → sap_transaction kopiert.")
        elif "sap_transaction" not in mir_cols and "transaction" not in mir_cols:
            pass  # Tabelle noch nicht vorhanden – create_all legt sie korrekt an
        for col, typedef in [
            ("sap_system",     "TEXT NOT NULL DEFAULT 'SEQ'"),
            ("vendor",         "TEXT NOT NULL DEFAULT 'L372961'"),
            ("tax_code",       "TEXT NOT NULL DEFAULT ''"),
            ("business_place", "TEXT NOT NULL DEFAULT ''"),
        ]:
            if col not in mir_cols:
                cur.execute(f"ALTER TABLE mgmt_invoice_runs ADD COLUMN {col} {typedef}")
                log.info("Migration: mgmt_invoice_runs Spalte '%s' hinzugefuegt.", col)

        # invoice_records: sap_belnr (CA-Eingangsrechnung Belegnummer, ab v7)
        cur.execute("PRAGMA table_info(invoice_records)")
        ir_cols = {row[1] for row in cur.fetchall()}
        if "sap_belnr" not in ir_cols:
            cur.execute("ALTER TABLE invoice_records ADD COLUMN sap_belnr VARCHAR(20) NOT NULL DEFAULT ''")
            log.info("Migration: Spalte 'sap_belnr' zu invoice_records hinzugefuegt.")

        # invoice_records: zterm (Zahlungsbedingungen, G-83 2026-10-27 Nutzer-Wunsch)
        if "zterm" not in ir_cols:
            cur.execute("ALTER TABLE invoice_records ADD COLUMN zterm VARCHAR(4) NOT NULL DEFAULT '0001'")
            log.info("Migration: Spalte 'zterm' zu invoice_records hinzugefuegt.")

        # invoice_records: tax_rate (19% USt Inland vs. Automatisch, G-84 2026-10-27 Nutzer-Wunsch)
        if "tax_rate" not in ir_cols:
            cur.execute("ALTER TABLE invoice_records ADD COLUMN tax_rate VARCHAR(4) NOT NULL DEFAULT ''")
            log.info("Migration: Spalte 'tax_rate' zu invoice_records hinzugefuegt.")

        # ── le_package_status: pruefstatus + validation_errors/warnings (ab LE-Package v2) ──
        cur.execute("PRAGMA table_info(le_package_status)")
        lps_cols = {row[1] for row in cur.fetchall()}
        for col, typedef in [
            ("pruefstatus",        "VARCHAR(32) NOT NULL DEFAULT 'not_submitted'"),
            ("validation_errors",  "INTEGER NOT NULL DEFAULT 0"),
            ("validation_warnings","INTEGER NOT NULL DEFAULT 0"),
            ("comment",            "TEXT NOT NULL DEFAULT ''"),
            ("updated_by",         "VARCHAR(128) NOT NULL DEFAULT ''"),
        ]:
            if col not in lps_cols:
                cur.execute(f"ALTER TABLE le_package_status ADD COLUMN {col} {typedef}")
                log.info("Migration: le_package_status Spalte '%s' hinzugefuegt.", col)

        # ── le_report_data: neue Spalten (LucaNet Excel-Import, ab v4) ──────────
        cur.execute("PRAGMA table_info(le_report_data)")
        lrd_cols = {row[1] for row in cur.fetchall()}

        if "row_code" in lrd_cols:
            # Alte Tabellenstruktur (row_code NOT NULL) → Tabelle neu bauen
            log.info("Migration: le_report_data alte Struktur (row_code) erkannt — Tabelle wird neu erstellt.")
            cur.execute("""CREATE TABLE le_report_data_new (
                id          INTEGER NOT NULL PRIMARY KEY AUTOINCREMENT,
                company_code VARCHAR(8)   NOT NULL,
                fiscal_year  VARCHAR(8)   NOT NULL,
                report_type  VARCHAR(32)  NOT NULL,
                oid          VARCHAR(128) NOT NULL DEFAULT '',
                position     VARCHAR(512) NOT NULL DEFAULT '',
                value        REAL         NOT NULL DEFAULT 0.0,
                value_prev   REAL         NOT NULL DEFAULT 0.0,
                currency     VARCHAR(8)   NOT NULL DEFAULT '',
                period_end   VARCHAR(20)  NOT NULL DEFAULT '',
                imported_by  VARCHAR(128) NOT NULL DEFAULT '',
                imported_at  DATETIME
            )""")
            # Bestehende Daten übernehmen (soweit kompatibel)
            cur.execute("""INSERT INTO le_report_data_new
                (id, company_code, fiscal_year, report_type)
                SELECT id, company_code, fiscal_year, report_type FROM le_report_data""")
            cur.execute("DROP TABLE le_report_data")
            cur.execute("ALTER TABLE le_report_data_new RENAME TO le_report_data")
            log.info("Migration: le_report_data neu erstellt (row_code entfernt, neue Spalten vorhanden).")
        else:
            for col, typedef in [
                ("oid",         "VARCHAR(128) NOT NULL DEFAULT ''"),
                ("position",    "VARCHAR(512) NOT NULL DEFAULT ''"),
                ("value",       "REAL NOT NULL DEFAULT 0.0"),
                ("value_prev",  "REAL NOT NULL DEFAULT 0.0"),
                ("currency",    "VARCHAR(8) NOT NULL DEFAULT ''"),
                ("period_end",  "VARCHAR(20) NOT NULL DEFAULT ''"),
                ("imported_by", "VARCHAR(128) NOT NULL DEFAULT ''"),
                ("imported_at", "DATETIME"),
            ]:
                if col not in lrd_cols:
                    cur.execute(f"ALTER TABLE le_report_data ADD COLUMN {col} {typedef}")
                    log.info("Migration: le_report_data Spalte '%s' hinzugefuegt.", col)

        # ── lucanet_connection: api_token + login_path (ab LE-Package v3) ──
        cur.execute("PRAGMA table_info(lucanet_connection)")
        ln_cols = {row[1] for row in cur.fetchall()}
        for col, typedef in [
            ("api_token",  "VARCHAR(512) NOT NULL DEFAULT ''"),
            ("login_path", "VARCHAR(256) NOT NULL DEFAULT ''"),
            ("model_key",  "VARCHAR(64)  NOT NULL DEFAULT ''"),
        ]:
            if col not in ln_cols:
                cur.execute(f"ALTER TABLE lucanet_connection ADD COLUMN {col} {typedef}")
                log.info("Migration: lucanet_connection Spalte '%s' hinzugefuegt.", col)

        # ── lucanet_sql_config (neu ab LE-Package v4) ──
        # Wird per create_all angelegt; keine ALTER TABLE nötig.

        # ── Knowledge Universe + Decision Engine: per create_all (neue Tabellen) ──
        # Neue Tabellen werden automatisch via Base.metadata.create_all angelegt.
        # Hier kein ALTER TABLE noetig — reine Neuerstellung.
        con.commit()
        con.close()
        log.info("Migration abgeschlossen (10W + Knowledge Universe + Decision Engine).")

    except Exception as exc:
        log.warning("DB-Migration fehlgeschlagen (ignoriert): %s", exc)

    # ── Rückstellungs-Tabellen: explizit anlegen falls fehlend (Task #121) ──
    # create_all() legt neue Tabellen nur beim ersten Start an. Falls die DB
    # vor Task #121 erzeugt wurde, fehlen diese Tabellen — daher hier nachholen.
    try:
        import sqlite3 as _sq2
        _db2 = DATABASE_URL.replace("sqlite:///", "")
        _con2 = _sq2.connect(_db2, timeout=5)
        _cur2 = _con2.cursor()
        _cur2.executescript("""
            CREATE TABLE IF NOT EXISTS rueckstellung_requests (
                id               INTEGER PRIMARY KEY AUTOINCREMENT,
                workflow         VARCHAR(16)  NOT NULL DEFAULT 'direkt',
                kategorie        VARCHAR(64)  NOT NULL DEFAULT '',
                beschreibung     TEXT         NOT NULL DEFAULT '',
                betrag           REAL         NOT NULL DEFAULT 0.0,
                waehrung         VARCHAR(4)   NOT NULL DEFAULT 'EUR',
                konto_soll       VARCHAR(16)  NOT NULL DEFAULT '',
                konto_haben      VARCHAR(16)  NOT NULL DEFAULT '',
                kostenstelle     VARCHAR(16)  NOT NULL DEFAULT '',
                bukrs_json       TEXT         NOT NULL DEFAULT '[]',
                periode          VARCHAR(16)  NOT NULL DEFAULT '',
                buchungsdatum    VARCHAR(10)  NOT NULL DEFAULT '',
                referenz         VARCHAR(128) NOT NULL DEFAULT '',
                sap_system       VARCHAR(16)  NOT NULL DEFAULT 'SEQ',
                blart            VARCHAR(4)   NOT NULL DEFAULT 'SA',
                status           VARCHAR(32)  NOT NULL DEFAULT 'offen',
                requires_approval INTEGER     NOT NULL DEFAULT 0,
                submitted_by     VARCHAR(128) NOT NULL DEFAULT '',
                approved_by      VARCHAR(128) NOT NULL DEFAULT '',
                approval_comment TEXT         NOT NULL DEFAULT '',
                sap_doc_nrs      TEXT         NOT NULL DEFAULT '',
                created_at       DATETIME,
                updated_at       DATETIME
            );
            CREATE TABLE IF NOT EXISTS rueckstellung_approvals (
                id         INTEGER PRIMARY KEY AUTOINCREMENT,
                request_id INTEGER NOT NULL REFERENCES rueckstellung_requests(id),
                action     VARCHAR(32) NOT NULL,
                actor      VARCHAR(128) NOT NULL DEFAULT '',
                comment    TEXT         NOT NULL DEFAULT '',
                ts         DATETIME
            );
            CREATE TABLE IF NOT EXISTS rueckstellung_kontenplan (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                kategorie    VARCHAR(64)  NOT NULL DEFAULT '',
                konto_soll   VARCHAR(16)  NOT NULL DEFAULT '',
                konto_haben  VARCHAR(16)  NOT NULL DEFAULT '',
                kostenstelle VARCHAR(16)  NOT NULL DEFAULT '',
                blart        VARCHAR(4)   NOT NULL DEFAULT 'SA',
                aktiv        INTEGER      NOT NULL DEFAULT 1,
                sort_order   INTEGER      NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS rueckstellung_templates (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                bukrs        VARCHAR(8)   NOT NULL DEFAULT '',
                kategorie    VARCHAR(64)  NOT NULL DEFAULT '',
                name         VARCHAR(128) NOT NULL DEFAULT '',
                beschreibung TEXT         NOT NULL DEFAULT '',
                spalten_json TEXT         NOT NULL DEFAULT '[]',
                aktiv        INTEGER      NOT NULL DEFAULT 1
            );
            CREATE TABLE IF NOT EXISTS afa_runs (
                id           INTEGER PRIMARY KEY AUTOINCREMENT,
                fire_at      DATETIME     NOT NULL,
                bukrs        VARCHAR(8)   NOT NULL DEFAULT '',
                fiscal_year  VARCHAR(4)   NOT NULL DEFAULT '',
                period       VARCHAR(2)   NOT NULL DEFAULT '01',
                reason       VARCHAR(1)   NOT NULL DEFAULT '1',
                testrun      INTEGER      NOT NULL DEFAULT 1,
                stop_on_warn INTEGER      NOT NULL DEFAULT 0,
                posting_date VARCHAR(8)   NOT NULL DEFAULT '',
                sap_system   VARCHAR(8)   NOT NULL DEFAULT 'SEQ',
                status       VARCHAR(16)  NOT NULL DEFAULT 'pending',
                result       TEXT         NOT NULL DEFAULT '',
                created_by   VARCHAR(64)  NOT NULL DEFAULT '',
                created_at   DATETIME     NOT NULL DEFAULT CURRENT_TIMESTAMP
            );
        """)
        _con2.commit()

        # ── rueckstellung_kontenplan: bukrs+art Spalten + Tabellenrekonstruktion ──
        _cur2.execute("PRAGMA table_info(rueckstellung_kontenplan)")
        kp_cols = {row[1] for row in _cur2.fetchall()}
        if "art" not in kp_cols or "bukrs" not in kp_cols:
            log.info("Migration: rueckstellung_kontenplan wird neu erstellt (bukrs+art+composite unique).")
            # Eventuelle Reste eines fehlgeschlagenen früheren Durchlaufs bereinigen
            _cur2.execute("DROP TABLE IF EXISTS rueckstellung_kontenplan_new")
            _cur2.execute("""
                CREATE TABLE rueckstellung_kontenplan_new (
                    id           INTEGER PRIMARY KEY AUTOINCREMENT,
                    bukrs        VARCHAR(8)   NOT NULL DEFAULT '',
                    kategorie    VARCHAR(64)  NOT NULL DEFAULT '',
                    art          VARCHAR(128) NOT NULL DEFAULT '',
                    konto_soll   VARCHAR(16)  NOT NULL DEFAULT '',
                    konto_haben  VARCHAR(16)  NOT NULL DEFAULT '',
                    kostenstelle VARCHAR(16)  NOT NULL DEFAULT '',
                    blart        VARCHAR(4)   NOT NULL DEFAULT 'SA',
                    aktiv        INTEGER      NOT NULL DEFAULT 1,
                    sort_order   INTEGER      NOT NULL DEFAULT 0,
                    UNIQUE(bukrs, kategorie, art)
                )""")
            # art-Spalte verwenden wenn vorhanden, sonst Leerstring
            art_col = "art" if "art" in kp_cols else "''"
            _cur2.execute(f"""INSERT OR IGNORE INTO rueckstellung_kontenplan_new
                (id, bukrs, kategorie, art, konto_soll, konto_haben, kostenstelle, blart, aktiv, sort_order)
                SELECT id, '', kategorie, {art_col},
                       konto_soll, konto_haben, kostenstelle, blart, aktiv, sort_order
                FROM rueckstellung_kontenplan""")
            _cur2.execute("DROP TABLE rueckstellung_kontenplan")
            _cur2.execute("ALTER TABLE rueckstellung_kontenplan_new RENAME TO rueckstellung_kontenplan")
            _con2.commit()
            log.info("Migration: rueckstellung_kontenplan neu erstellt mit bukrs+art-Spalten.")

        # ── rueckstellung_requests: neue Spalten für 3-Schritt-Workflow ──────
        _cur2.execute("PRAGMA table_info(rueckstellung_requests)")
        rr_cols = {row[1] for row in _cur2.fetchall()}
        for _col, _typedef in [
            ("art",                "VARCHAR(64)  NOT NULL DEFAULT ''"),
            ("approver_name",      "VARCHAR(128) NOT NULL DEFAULT ''"),
            ("approver_email",     "VARCHAR(256) NOT NULL DEFAULT ''"),
            ("submitted_by_email", "VARCHAR(256) NOT NULL DEFAULT ''"),
        ]:
            if _col not in rr_cols:
                _cur2.execute(f"ALTER TABLE rueckstellung_requests ADD COLUMN {_col} {_typedef}")
                log.info("Migration: rueckstellung_requests Spalte '%s' hinzugefuegt.", _col)
        _con2.commit()
        _con2.close()
        log.info("Migration Rueckstellung: Tabellen sichergestellt (CREATE IF NOT EXISTS).")
    except Exception as _exc2:
        log.warning("Migration Rueckstellung fehlgeschlagen: %s", _exc2)


scheduler = BackgroundScheduler(
    job_defaults={"misfire_grace_time": 3600, "coalesce": True}
)


def trigger_run(task_id: int) -> None:
    """Wird vom Scheduler aufgerufen: legt einen neuen Run in den Status 'queued'."""
    with SessionLocal() as db:
        run = Run(task_id=task_id, status="queued")
        db.add(run)
        db.commit()
        log.info("Run %d fuer Task %d eingereiht (scheduler).", run.id, task_id)


def trigger_zinsen_run(sap_system: str, periode: str) -> None:
    """Zinsen-Buchungslauf: legt Run mit Payload (sap_system, periode) an."""
    import json
    with SessionLocal() as db:
        zs = db.get(ZinsenSchedule, 1)
        # Zinsen-Task per Name suchen
        task = db.query(Task).filter(Task.tcode == "ZINSEN_BAPI").first()
        if not task:
            log.error("Zinsen-Task nicht gefunden – Buchung abgebrochen.")
            return
        payload = json.dumps({"sap_system": sap_system, "periode": periode})
        run = Run(task_id=task.id, status="queued", payload=payload)
        db.add(run)
        db.commit()
        log.info("Zinsen-Run %d eingereiht (System=%s, Periode=%s).", run.id, sap_system, periode)


# ── Bridge-Auth + TLS (G-TLS-Auth, Nov. 2026) ────────────────────────────────
# Die Bridge verlangt jetzt einen X-Bridge-Key-Header und spricht nur noch
# TLS. bridge.key/cert.pem liegen im Projektstamm (gleiches Muster wie
# secret.key fuer crypto.py).
import ssl as _ssl_mod

_BRIDGE_KEY_PATH = _ORC_DIR.parent / "bridge.key"
try:
    _BRIDGE_KEY = _BRIDGE_KEY_PATH.read_text(encoding="utf-8").strip()
except Exception:
    _BRIDGE_KEY = ""
    log.warning("bridge.key nicht gefunden (%s) - Bridge-Aufrufe ohne Auth-Header.", _BRIDGE_KEY_PATH)

_BRIDGE_CERT_PATH = _ORC_DIR.parent / "cert.pem"
try:
    _BRIDGE_SSL_CONTEXT = _ssl_mod.create_default_context(cafile=str(_BRIDGE_CERT_PATH))
except Exception as _exc:
    _BRIDGE_SSL_CONTEXT = None
    log.warning("cert.pem nicht gefunden/ungueltig (%s): %s - Bridge-Aufrufe ohne TLS-Verifikation.", _BRIDGE_CERT_PATH, _exc)


def _bridge_post(path: str, body: dict, timeout: int = 90) -> dict:
    """HTTP-POST an die Bridge via urllib (stdlib – kein requests noetig)."""
    import json as _json
    import urllib.request as _ur
    import urllib.error as _ue
    url  = f"https://localhost:8765{path}"
    data = _json.dumps(body).encode("utf-8")
    headers = {"Content-Type": "application/json"}
    if _BRIDGE_KEY:
        headers["X-Bridge-Key"] = _BRIDGE_KEY
    req  = _ur.Request(url, data=data, headers=headers, method="POST")
    try:
        with _ur.urlopen(req, timeout=timeout, context=_BRIDGE_SSL_CONTEXT) as resp:
            return _json.loads(resp.read().decode("utf-8"))
    except _ue.HTTPError as e:
        body_txt = e.read().decode("utf-8", errors="replace")
        return {"status": "error", "message": f"HTTP {e.code}: {body_txt}"}
    except Exception as exc:
        return {"status": "error", "message": f"Bridge nicht erreichbar: {exc}"}


def _bridge_get(path: str, timeout: int = 30) -> dict:
    """HTTP-GET an die Bridge via urllib (stdlib – kein requests noetig),
    G-109 (2026-11-02): fuer /sap-db-connection/status noetig, analog zu
    _bridge_post() oben."""
    import json as _json
    import urllib.request as _ur
    import urllib.error as _ue
    url = f"https://localhost:8765{path}"
    headers = {}
    if _BRIDGE_KEY:
        headers["X-Bridge-Key"] = _BRIDGE_KEY
    req = _ur.Request(url, headers=headers, method="GET")
    try:
        with _ur.urlopen(req, timeout=timeout, context=_BRIDGE_SSL_CONTEXT) as resp:
            return _json.loads(resp.read().decode("utf-8"))
    except _ue.HTTPError as e:
        body_txt = e.read().decode("utf-8", errors="replace")
        return {"status": "error", "message": f"HTTP {e.code}: {body_txt}"}
    except Exception as exc:
        return {"status": "error", "message": f"Bridge nicht erreichbar: {exc}"}


def trigger_zinsen_run_once(run_once_id: int) -> None:
    """Einmalige Zinsbuchung: ruft Bridge direkt fuer jeden BAPI-Job auf."""
    import json as _json

    # Status auf "running" setzen
    try:
        with SessionLocal() as db:
            ro = db.get(ZinsenRunOnce, run_once_id)
            if not ro or ro.status not in ("pending", "error"):
                log.warning("RunOnce %d: unerwarteter Status '%s', Abbruch.",
                            run_once_id, ro.status if ro else "not found")
                return
            ro.status = "running"
            db.commit()
            jobs_raw = ro.bapi_jobs or "[]"
            periode  = ro.periode
            sap_sys  = ro.sap_system
    except Exception as exc:
        log.error("RunOnce %d: DB-Fehler beim Statuswechsel: %s", run_once_id, exc)
        return

    # Jobs deserialisieren
    try:
        jobs = _json.loads(jobs_raw)
    except Exception as exc:
        jobs = []
        log.error("RunOnce %d: bapi_jobs nicht parsebar: %s", run_once_id, exc)

    if not jobs:
        with SessionLocal() as db:
            ro = db.get(ZinsenRunOnce, run_once_id)
            if ro:
                ro.status = "error"
                ro.result = _json.dumps({"errors": [
                    {"loan": "–", "msg": "Keine BAPI-Jobs gespeichert. Eintrag neu anlegen."}
                ]})
                db.commit()
        log.error("RunOnce %d: bapi_jobs leer – keine Buchung.", run_once_id)
        return

    log.info("RunOnce %d: starte %d BAPI-Jobs (Periode %s, System %s).",
             run_once_id, len(jobs), periode, sap_sys)

    ok_list, err_list = [], []
    for i, job in enumerate(jobs):
        loan_ref = job.get("_loan_ref", f"Job-{i}")
        log.info("RunOnce %d – Job %d/%d: %s", run_once_id, i+1, len(jobs), loan_ref)
        data = _bridge_post("/run", job)
        if data.get("status") == "ok":
            doc = data.get("doc_number") or data.get("message") or "?"
            ok_list.append({"loan": loan_ref, "doc": doc})
            log.info("RunOnce %d – OK: %s Belegnr. %s", run_once_id, loan_ref, doc)
        else:
            msg = data.get("message") or data.get("error") or str(data)
            err_list.append({"loan": loan_ref, "msg": msg})
            log.error("RunOnce %d – FEHLER: %s → %s", run_once_id, loan_ref, msg)

    final_status = "error" if err_list else "ok"
    result_json  = _json.dumps({"ok": ok_list, "errors": err_list})
    try:
        with SessionLocal() as db:
            ro = db.get(ZinsenRunOnce, run_once_id)
            if ro:
                ro.status = final_status
                ro.result = result_json
                db.commit()
    except Exception as exc:
        log.error("RunOnce %d: DB-Fehler beim Ergebnis-Speichern: %s", run_once_id, exc)

    log.info("RunOnce %d abgeschlossen: Status=%s, %d OK, %d Fehler.",
             run_once_id, final_status, len(ok_list), len(err_list))


def _auto_periode() -> str:
    """Gibt die aktuelle Buchungsperiode als MM/YYYY zurück."""
    now = datetime.utcnow()
    return f"{now.month:02d}/{now.year}"


def trigger_afa_run(afa_run_id: int) -> None:
    """Wird vom APScheduler aufgerufen – führt den AfA-Lauf aus."""
    log.info("AfA-Lauf %d gestartet.", afa_run_id)
    with SessionLocal() as db:
        try:
            ar = db.get(AfaRun, afa_run_id)
            if not ar or ar.status != "pending":
                log.warning("AfA-Lauf %d nicht mehr pending (%s) – übersprungen.",
                            afa_run_id, ar.status if ar else "not found")
                return
            ar.status = "running"
            db.commit()
        except Exception as exc:
            log.error("AfA-Lauf %d: DB-Fehler beim Start: %s", afa_run_id, exc)
            return

    import json as _json
    sap_auth = None   # Fallback auf .env Service-Account
    try:
        # worker/ zum sys.path hinzufügen, dann direkt 'from handlers import ...'
        # (nicht 'from worker.handlers' — sobald worker/ im path ist, ist 'worker'
        # kein Package-Name mehr, sondern das Root-Verzeichnis).
        import sys as _sys, os as _os
        _worker_dir = _os.path.abspath(_os.path.join(_os.path.dirname(__file__), '..', 'worker'))
        if _worker_dir not in _sys.path:
            _sys.path.insert(0, _worker_dir)
        from handlers import batch_afab_depreciation  # type: ignore  # noqa: E402
        payload = {
            "bukrs":        ar.bukrs,
            "fiscal_year":  ar.fiscal_year,
            "period":       ar.period,
            "reason":       ar.reason,
            "testrun":      bool(ar.testrun),
            "stop_on_warn": bool(ar.stop_on_warn),
            "posting_date": ar.posting_date,
            "sap_system":   ar.sap_system or "SEP",  # G-5: immer SEP
            "_sap_auth":    sap_auth,
        }
        result = batch_afab_depreciation({}, payload)
        final_status = "ok"
        result_json = _json.dumps(result, ensure_ascii=False, default=str)
    except Exception as exc:
        log.error("AfA-Lauf %d: Fehler: %s", afa_run_id, exc)
        final_status = "error"
        result_json = _json.dumps({"error": str(exc)}, ensure_ascii=False)

    with SessionLocal() as db:
        try:
            ar = db.get(AfaRun, afa_run_id)
            if ar:
                ar.status = final_status
                ar.result = result_json
                db.commit()
                # MAB Auto-Hook: AFA-Lauf Erfolg → Monatsabschluss markieren
                if final_status == "ok":
                    try:
                        # posting_date = "YYYYMMDD" oder "YYYY-MM-DD"
                        pd = (ar.posting_date or "").replace("-", "")
                        if len(pd) == 8:
                            _mab_period = f"{pd[4:6]}/{pd[0:4]}"
                        else:
                            import datetime as _dt
                            _now = _dt.datetime.utcnow()
                            _mab_period = f"{_now.month:02d}/{_now.year}"
                        _mab_entity = ar.bukrs if ar.bukrs else "0435"
                        _mark_monatsabschluss(_mab_entity, "AFA-Lauf", _mab_period,
                                              "done", "system",
                                              f"Auto: AfA-Lauf #{afa_run_id}")
                    except Exception as _mab_exc:
                        log.warning("MAB-Hook AFA-Lauf fehlgeschlagen: %s", _mab_exc)
        except Exception as exc:
            log.error("AfA-Lauf %d: DB-Fehler beim Speichern: %s", afa_run_id, exc)
    log.info("AfA-Lauf %d abgeschlossen: %s", afa_run_id, final_status)


def reload_schedules() -> None:
    """Liest alle aktiven Schedules aus der DB und plant sie im APScheduler ein."""
    scheduler.remove_all_jobs()
    with SessionLocal() as db:
        # Standard-Schedules (Robots/Tasks)
        for s in db.query(Schedule).filter(Schedule.active == 1).all():
            try:
                trigger = CronTrigger.from_crontab(s.cron)
                scheduler.add_job(trigger_run, trigger=trigger, args=[s.task_id], id=f"sched-{s.id}")
            except Exception as exc:    # noqa: BLE001
                log.warning("Schedule %s ungueltig (%s): %s", s.id, s.cron, exc)
        # Zinsen Monatsplan
        zs = db.get(ZinsenSchedule, 1)
        if zs and zs.active:
            try:
                trigger = CronTrigger.from_crontab(zs.cron)
                scheduler.add_job(trigger_zinsen_run, trigger=trigger,
                                  args=[zs.sap_system, "auto"],
                                  id="zinsen-monthly")
                log.info("Zinsen-Monatsplan registriert: %s (%s)", zs.cron, zs.sap_system)
            except Exception as exc:    # noqa: BLE001
                log.warning("Zinsen-Monatsplan ungueltig: %s", exc)
        # Einmalige Zinsbuchungen (pending, noch in der Zukunft)
        for ro in db.query(ZinsenRunOnce).filter(ZinsenRunOnce.status == "pending").all():
            if ro.fire_at > datetime.utcnow():
                scheduler.add_job(trigger_zinsen_run_once,
                                  trigger=DateTrigger(run_date=ro.fire_at),
                                  args=[ro.id], id=f"zinsen-once-{ro.id}")
                log.info("Einmalige Zinsbuchung %d eingeplant fuer %s.", ro.id, ro.fire_at)
        # AfA-Laeufe (pending) - G-14 (2026-10-07): auch bereits faellige/vergangene
        # pending-Laeufe wieder einplanen (sofort), statt sie beim Neustart endgueltig
        # zu verwaisen (gleicher Fix wie in create_afa_run).
        for ar in db.query(AfaRun).filter(AfaRun.status == "pending").all():
            if ar.fire_at > datetime.utcnow():
                scheduler.add_job(trigger_afa_run,
                                  trigger=DateTrigger(run_date=ar.fire_at),
                                  args=[ar.id], id=f"afa-run-{ar.id}",
                                  replace_existing=True)
                log.info("AfA-Lauf %d eingeplant fuer %s.", ar.id, ar.fire_at)
            else:
                scheduler.add_job(trigger_afa_run,
                                  args=[ar.id], id=f"afa-run-{ar.id}",
                                  replace_existing=True)
                log.info("AfA-Lauf %d: fire_at (%s) bereits faellig/vergangen - wird sofort nachgeholt.",
                         ar.id, ar.fire_at)
        # SFTP-Sync: alle aktiven Configs – Werktags (Mo–Fr) 12:00 und 14:00 Europe/Berlin
        # Alte SFTP-Jobs entfernen, danach neu anlegen
        for _job in scheduler.get_jobs():
            if _job.id.startswith("sftp-sync-"):
                scheduler.remove_job(_job.id)
        sftp_cfgs = db.execute(
            text("SELECT id FROM sftp_config WHERE active=1 AND host != ''")
        ).fetchall()
        for _row in sftp_cfgs:
            _cfg_id = _row[0]
            for slot, suffix in [("0 12 * * 1-5", "1200"), ("0 14 * * 1-5", "1400")]:
                job_id = f"sftp-sync-{_cfg_id}-{suffix}"
                try:
                    trigger = CronTrigger.from_crontab(slot, timezone="Europe/Berlin")
                    scheduler.add_job(trigger_sftp_sync, trigger=trigger,
                                      kwargs={"config_id": _cfg_id, "triggered_by": "scheduler"},
                                      id=job_id, replace_existing=True)
                    log.info("SFTP-Sync Job '%s' registriert (%s Europe/Berlin).", job_id, slot)
                except Exception as exc:
                    log.warning("SFTP-Sync Job '%s' Fehler: %s", job_id, exc)
        # G-193 (Nutzer-Wunsch: "Sales-Daten bei Start des App immer
        # aktualisieren"): einmaliger Sales-Data-Auto-Import, kurz nach jedem
        # App-Start (reload_schedules() laeuft bei jedem Start - siehe
        # lifespan()) - NICHT wiederkehrend (Nutzer-Entscheidung), daher kein
        # CronTrigger wie bei SFTP-Sync oben, sondern ein einmaliger
        # DateTrigger mit kurzer Verzoegerung, damit der Orchestrator zuerst
        # fertig hochfaehrt und sofort Anfragen beantworten kann (siehe
        # Modul-Kommentar bei trigger_sales_data_auto_import()).
        from datetime import timedelta as _timedelta
        scheduler.add_job(
            trigger_sales_data_auto_import,
            trigger=DateTrigger(run_date=datetime.utcnow() + _timedelta(seconds=10)),
            id="sales-data-auto-import-startup", replace_existing=True,
        )
        log.info("G-193 Sales-Data-Auto-Import fuer App-Start eingeplant (+10s).")


def _seed_new_modules_status() -> None:
    """Setzt Status 01-07/2026 für neu hinzugefügte Module, falls noch nicht vorhanden."""
    NEW_MODULES = ["IC-Reconciliation", "Fremdwährungsbewertung"]
    PAST_MONTHS = ["01/2026","02/2026","03/2026","04/2026","05/2026","06/2026","07/2026"]
    now = datetime.utcnow().isoformat()
    with SessionLocal() as db:
        inserted = 0
        for entity in [e["bukrs"] for e in MONATSABSCHLUSS_ENTITIES]:
            for modul in NEW_MODULES:
                for period in PAST_MONTHS:
                    exists = db.execute(
                        text("SELECT id FROM monatsabschluss_status WHERE entity=:e AND modul=:m AND period=:p"),
                        {"e": entity, "m": modul, "p": period}
                    ).fetchone()
                    if not exists:
                        db.execute(text("""
                            INSERT INTO monatsabschluss_status
                              (entity, modul, period, status, booked_at, booked_by, notes, created_at)
                            VALUES (:e,:m,:p,'done',:now,'bulk-set','Neue Module: 01-07/2026 erledigt',:now)
                        """), {"e": entity, "m": modul, "p": period, "now": now})
                        inserted += 1
        db.commit()
    if inserted:
        log.info("Neue Module: %d Status-Einträge angelegt (IC-Reconciliation, Fremdwährungsbewertung).", inserted)


@asynccontextmanager
async def lifespan(_: FastAPI):
    Base.metadata.create_all(engine)   # neue Tabellen anlegen
    _migrate_db()                       # fehlende Spalten in bestehenden Tabellen ergaenzen
    seed_if_empty()
    _seed_new_modules_status()          # Status für neue Module vorbelegen
    _cleanup_leaked_created_by()        # Selbstheilung: alte created_by-Leaks bereinigen
    scheduler.start()
    reload_schedules()
    log.info("Orchestrator gestartet.")
    yield
    scheduler.shutdown()


app = FastAPI(title="SAP Robot Orchestrator", lifespan=lifespan)
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],            # in Produktion einschraenken
    allow_methods=["*"],
    allow_headers=["*"],
)

# Cockpit-Seiten über https://localhost:8000/cockpit/ erreichbar machen
# (nötig für Mikrofon-Zugriff in Browsern – file:// wird teilweise blockiert)
# HTML-Dateien werden mit no-cache ausgeliefert, damit Änderungen sofort sichtbar sind.
_COCKPIT_DIR = pathlib.Path(__file__).parent.parent / "cockpit"
if _COCKPIT_DIR.exists():
    from starlette.staticfiles import StaticFiles as _SF
    from starlette.responses import FileResponse as _FR

    class NoCacheStaticFiles(_SF):
        """StaticFiles mit no-cache für .html, damit Änderungen sofort greifen."""
        async def get_response(self, path: str, scope):
            resp = await super().get_response(path, scope)
            if isinstance(resp, _FR) and path.endswith(".html"):
                resp.headers["Cache-Control"] = "no-cache, no-store, must-revalidate"
                resp.headers["Pragma"] = "no-cache"
                resp.headers["Expires"] = "0"
            return resp

    app.mount("/cockpit", NoCacheStaticFiles(directory=str(_COCKPIT_DIR), html=True), name="cockpit")


# ----------------------------------------------------------------------------
# Endpoints: Robots & Tasks (Cockpit)
# ----------------------------------------------------------------------------
@app.get("/robots")
def list_robots(db: Session = Depends(get_db)):
    return [
        {
            "id": r.id, "name": r.name, "domain": r.domain,
            "task_count": len(r.tasks),
        }
        for r in db.query(Robot).all()
    ]


@app.get("/tasks", response_model=List[TaskOut])
def list_tasks(robot_id: Optional[str] = None, db: Session = Depends(get_db)):
    q = db.query(Task)
    if robot_id:
        q = q.filter(Task.robot_id == robot_id)
    return q.order_by(Task.id).all()


@app.post("/tasks", response_model=TaskOut, status_code=201)
def create_task(payload: TaskIn, db: Session = Depends(get_db)):
    if not db.get(Robot, payload.robot_id):
        raise HTTPException(404, f"Robot {payload.robot_id} unbekannt.")
    t = Task(**payload.model_dump())
    db.add(t); db.commit(); db.refresh(t)
    return t


@app.put("/tasks/{task_id}", response_model=TaskOut)
def update_task(task_id: int, payload: TaskIn, db: Session = Depends(get_db)):
    t = db.get(Task, task_id)
    if not t:
        raise HTTPException(404)
    for k, v in payload.model_dump().items():
        setattr(t, k, v)
    db.commit(); db.refresh(t)
    return t


@app.delete("/tasks/{task_id}", status_code=204)
def delete_task(task_id: int, db: Session = Depends(get_db)):
    t = db.get(Task, task_id)
    if not t:
        raise HTTPException(404)
    db.delete(t); db.commit()


# ----------------------------------------------------------------------------
# Endpoints: Runs (Cockpit -> startet; Worker -> aktualisiert)
# ----------------------------------------------------------------------------
@app.post("/tasks/{task_id}/run", response_model=RunOut, status_code=201)
def enqueue_run(task_id: int, db: Session = Depends(get_db)):
    """Cockpit-Button 'Jetzt ausfuehren' -> legt Run in den Status 'queued'."""
    if not db.get(Task, task_id):
        raise HTTPException(404, "Task unbekannt.")
    run = Run(task_id=task_id, status="queued")
    db.add(run); db.commit(); db.refresh(run)
    log.info("Run %d fuer Task %d manuell eingereiht.", run.id, task_id)
    return run


@app.get("/runs", response_model=List[RunOut])
def list_runs(task_id: Optional[int] = None, status_filter: Optional[str] = None,
              limit: int = 50, db: Session = Depends(get_db)):
    q = db.query(Run)
    if task_id:
        q = q.filter(Run.task_id == task_id)
    if status_filter:
        q = q.filter(Run.status == status_filter)
    return q.order_by(Run.id.desc()).limit(limit).all()


# --- Worker-Endpoints ---
@app.post("/worker/claim", response_model=Optional[RunOut])
def claim_next_run(worker_id: str, robot_id: Optional[str] = None,
                   db: Session = Depends(get_db)):
    """Worker fragt nach naechstem offenen Job. Optional gefiltert auf seinen Robot."""
    q = db.query(Run).filter(Run.status == "queued")
    if robot_id:
        q = q.join(Task).filter(Task.robot_id == robot_id)
    run = q.order_by(Run.id.asc()).first()
    if not run:
        return None
    run.status = "running"
    run.started_at = datetime.utcnow()
    run.worker_id = worker_id
    db.commit(); db.refresh(run)
    log.info("Run %d an Worker %s vergeben.", run.id, worker_id)
    return run


@app.post("/worker/runs/{run_id}", response_model=RunOut)
def update_run(run_id: int, update: RunUpdate, db: Session = Depends(get_db)):
    """Worker meldet Fortschritt/Ergebnis zurueck."""
    run = db.get(Run, run_id)
    if not run:
        raise HTTPException(404)
    if update.status not in ("running", "ok", "error"):
        raise HTTPException(400, "Ungueltiger Status.")
    run.status = update.status
    if update.log:
        run.log = (run.log or "") + update.log + "\n"
    if update.worker_id:
        run.worker_id = update.worker_id
    if update.status in ("ok", "error"):
        run.finished_at = datetime.utcnow()
    db.commit(); db.refresh(run)
    return run


# ----------------------------------------------------------------------------
# Endpoints: Schedules
# ----------------------------------------------------------------------------
class ScheduleIn(BaseModel):
    task_id: int
    cron: str        # Standard-Crontab, z. B. "0 6 * * *"
    active: int = 1


@app.get("/schedules")
def list_schedules(db: Session = Depends(get_db)):
    return [
        {"id": s.id, "task_id": s.task_id, "cron": s.cron, "active": s.active}
        for s in db.query(Schedule).all()
    ]


@app.post("/schedules", status_code=201)
def create_schedule(payload: ScheduleIn, db: Session = Depends(get_db)):
    if not db.get(Task, payload.task_id):
        raise HTTPException(404, "Task unbekannt.")
    s = Schedule(**payload.model_dump())
    db.add(s); db.commit(); db.refresh(s)
    reload_schedules()
    return {"id": s.id}


@app.delete("/schedules/{schedule_id}", status_code=204)
def delete_schedule(schedule_id: int, db: Session = Depends(get_db)):
    s = db.get(Schedule, schedule_id)
    if not s:
        raise HTTPException(404)
    db.delete(s); db.commit()
    reload_schedules()


# ----------------------------------------------------------------------------
# Endpoints: SAP-Benutzerverwaltung
# ----------------------------------------------------------------------------
def _safe_dec(v: str) -> str:
    """Entschlüsselt einen Wert – bei Fehler (z. B. Plaintext-Altdaten) Originalwert zurückgeben."""
    if not v:
        return v
    try:
        return _dec(v)
    except Exception:
        return v   # Plaintext-Fallback (Altdaten vor Verschlüsselung)

def _sap_user_decrypt(u: "SapUser") -> "SapUser":
    """Entschlüsselt sensitive Felder eines SapUser-ORM-Objekts in-place."""
    u.sap_username = _safe_dec(u.sap_username)
    u.ashost       = _safe_dec(u.ashost)
    return u


def _sap_user_to_dict(u: "SapUser") -> dict:
    """Serialisiert einen SapUser sicher zu dict – robust gegen Datetime-Formatvarianten."""
    return {
        "id":           u.id,
        "display_name": u.display_name or "",
        "sap_username": u.sap_username or "",
        "sap_system":   u.sap_system   or "",
        "ashost":       u.ashost       or "",
        "sysnr":        u.sysnr        or "",
        "client":       u.client       or "",
        "lang":         u.lang         or "DE",
        "role":         u.role         if u.role in ("System","Admin","Standard") else "Standard",
        "notes":        u.notes        or "",
        "active":       u.active       if u.active is not None else 1,
        "le_companies": u.le_companies or "",
        "email":         u.email          or "",
        "has_app_login": 1 if u.app_passwd_hash else 0,
        "created_at":    str(u.created_at) if u.created_at else "",
    }

@app.get("/sap-users")
def list_sap_users(active_only: bool = False, db: Session = Depends(get_db)):
    try:
        q = db.query(SapUser)
        if active_only:
            q = q.filter(SapUser.active == 1)
        rows = q.order_by(SapUser.display_name).all()
        return [_sap_user_to_dict(_sap_user_decrypt(u)) for u in rows]
    except Exception as exc:
        log.exception("GET /sap-users Fehler: %s", exc)
        raise HTTPException(status_code=500, detail=str(exc))


@app.get("/sap-users/{user_id}")
def get_sap_user(user_id: int, db: Session = Depends(get_db)):
    u = db.get(SapUser, user_id)
    if not u:
        raise HTTPException(404, "Benutzer nicht gefunden.")
    return _sap_user_to_dict(_sap_user_decrypt(u))


@app.post("/sap-users", status_code=201)
def create_sap_user(payload: SapUserIn, db: Session = Depends(get_db)):
    data = payload.model_dump()
    data["sap_username"] = _enc(data.get("sap_username", ""))
    data["ashost"]       = _enc(data.get("ashost", ""))
    u = SapUser(**data)
    db.add(u); db.commit(); db.refresh(u)
    log.info("SAP-Benutzer angelegt: %s", u.display_name)
    return _sap_user_to_dict(_sap_user_decrypt(u))


@app.put("/sap-users/{user_id}")
def update_sap_user(user_id: int, payload: SapUserIn, db: Session = Depends(get_db)):
    u = db.get(SapUser, user_id)
    if not u:
        raise HTTPException(404, "Benutzer nicht gefunden.")
    data = payload.model_dump()
    data["sap_username"] = _enc(data.get("sap_username", ""))
    data["ashost"]       = _enc(data.get("ashost", ""))
    for k, v in data.items():
        setattr(u, k, v)
    db.commit(); db.refresh(u)
    log.info("SAP-Benutzer aktualisiert: %s", u.display_name)
    return _sap_user_to_dict(_sap_user_decrypt(u))


@app.delete("/sap-users/{user_id}", status_code=204)
def delete_sap_user(user_id: int, db: Session = Depends(get_db)):
    u = db.get(SapUser, user_id)
    if not u:
        raise HTTPException(404, "Benutzer nicht gefunden.")
    db.delete(u); db.commit()
    log.info("SAP-Benutzer geloescht: ID %d", user_id)


# ─── App-Login (kein SAP – nur YCONN-Passwort) ────────────────────────────────
import hashlib as _hl, hmac as _hmac, os as _os, secrets as _sec

def _hash_app_pw(password: str) -> str:
    salt = _sec.token_hex(16)
    h = _hl.pbkdf2_hmac("sha256", password.encode(), salt.encode(), 260000).hex()
    return f"{salt}:{h}"

def _verify_app_pw(password: str, stored: str) -> bool:
    try:
        salt, h = stored.split(":", 1)
        check = _hl.pbkdf2_hmac("sha256", password.encode(), salt.encode(), 260000).hex()
        return _hmac.compare_digest(h, check)
    except Exception:
        return False


@app.post("/sap-users/{user_id}/set-app-password", status_code=200)
def set_app_password(user_id: int, payload: dict = Body(...), db: Session = Depends(get_db)):
    """Admin setzt YCONN App-Passwort für einen Benutzer (kein SAP nötig)."""
    u = db.get(SapUser, user_id)
    if not u:
        raise HTTPException(404, "Benutzer nicht gefunden.")
    pw = (payload.get("password") or "").strip()
    if not pw:
        # Passwort löschen (App-Login deaktivieren)
        u.app_passwd_hash = ""
        db.commit()
        log.info("App-Login deaktiviert: user_id=%d", user_id)
        return {"ok": True, "has_app_login": False}
    if len(pw) < 6:
        raise HTTPException(400, "Passwort muss mindestens 6 Zeichen lang sein.")
    u.app_passwd_hash = _hash_app_pw(pw)
    db.commit()
    log.info("App-Passwort gesetzt: user_id=%d, pw_len=%d", user_id, len(pw))
    return {"ok": True, "has_app_login": True}


@app.post("/auth/app-login", status_code=200)
def app_login(payload: dict = Body(...), db: Session = Depends(get_db)):
    """Authentifiziert einen Benutzer mit YCONN App-Passwort (ohne SAP)."""
    user_id = payload.get("user_id")
    password = (payload.get("password") or "").strip()
    if not user_id or not password:
        raise HTTPException(400, "user_id und password sind erforderlich.")
    u = db.get(SapUser, int(user_id))
    if not u:
        raise HTTPException(404, "Benutzer nicht gefunden.")
    log.info("App-Login Versuch: user_id=%d (%s), hash_gesetzt=%s, hash_len=%d, pw_len=%d",
             u.id, u.display_name,
             bool(u.app_passwd_hash), len(u.app_passwd_hash or ""), len(password))
    if not u.app_passwd_hash:
        raise HTTPException(403, "App-Login nicht aktiviert.")
    ok = _verify_app_pw(password, u.app_passwd_hash)
    log.info("App-Login Verifikation: user_id=%d, ok=%s", u.id, ok)
    if not ok:
        raise HTTPException(401, "Falsches Passwort.")
    log.info("App-Login erfolgreich: user_id=%d (%s)", u.id, u.display_name)
    return _sap_user_to_dict(_sap_user_decrypt(u))


@app.get("/sap-users/{user_id}/permissions")
def get_user_permissions(user_id: int, db: Session = Depends(get_db)):
    """Modul-Berechtigungen eines Benutzers: {company_code: {module: level}}"""
    if not db.get(SapUser, user_id):
        raise HTTPException(404, "Benutzer nicht gefunden.")
    rows = db.query(UserModulePermission).filter(
        UserModulePermission.user_id == user_id
    ).all()
    result: dict = {}
    for r in rows:
        result.setdefault(r.company_code, {})[r.module] = r.level
    return result


@app.put("/sap-users/{user_id}/permissions", status_code=200)
def set_user_permissions(
    user_id: int,
    payload: dict = Body(...),
    db: Session = Depends(get_db)
):
    """Bulk-Update: payload = {company_code: {module: level}}"""
    if not db.get(SapUser, user_id):
        raise HTTPException(404, "Benutzer nicht gefunden.")
    db.query(UserModulePermission).filter(
        UserModulePermission.user_id == user_id
    ).delete()
    for company_code, modules in payload.items():
        if not isinstance(modules, dict):
            continue
        for module, level in modules.items():
            db.add(UserModulePermission(
                user_id=user_id,
                company_code=str(company_code),
                module=str(module),
                level=int(level) if str(level).isdigit() else 0
            ))
    db.commit()
    log.info("Modul-Berechtigungen aktualisiert: user_id=%d", user_id)
    return {"ok": True}


# ============================================================================
# LE-Package – Status-Tracking + LucaNet-Konfig
# ============================================================================

# Stammdaten der Konzerngesellschaften (aus config-Sheet des Templates)
_LE_COMPANIES = [
    {"code": "VV6",  "name": "LEO II.-VV6 GmbH",                   "country": "DE",  "currency": "EUR", "default_oid": "2407762"},
    {"code": "VV9",  "name": "CATENSYS Holding GmbH",               "country": "DE",  "currency": "EUR", "default_oid": "2407761"},
    {"code": "0435", "name": "CATENSYS Germany GmbH",               "country": "DE",  "currency": "EUR", "default_oid": "2407717"},
    {"code": "0334", "name": "CATENSYS France SAS",                  "country": "FR",  "currency": "EUR", "default_oid": "2407731"},
    {"code": "0436", "name": "CATENSYS Chain Drive (Nanjing) Co.",   "country": "CN",  "currency": "CNY", "default_oid": "2407719"},
    {"code": "0437", "name": "CATENSYS Slovakia s.r.o.",             "country": "SK",  "currency": "EUR", "default_oid": "2407721"},
    {"code": "0438", "name": "CATENSYS Korea Ltd.",                  "country": "KR",  "currency": "KRW", "default_oid": "2407723"},
    {"code": "0439", "name": "CATENSYS India Pvt. Ltd.",             "country": "IN",  "currency": "INR", "default_oid": "2407725"},
    {"code": "0440", "name": "CATENSYS USA LLC",                     "country": "US",  "currency": "USD", "default_oid": "2411691"},
    {"code": "0441", "name": "CATENSYS Japan K.K.",                  "country": "JP",  "currency": "JPY", "default_oid": "2407729"},
]

# Index-Blätter aus dem LE-Package-Template
_LE_SHEETS = [
    {"code": "Checks",  "name_de": "Validierungen und Checks",                 "name_en": "Validation and checks",                     "std": "-"},
    {"code": "Equity",  "name_de": "Kapitalveränderungsrechnung",              "name_en": "Equity Statement",                          "std": "-"},
    {"code": "1",       "name_de": "Angaben zur Belastung des Anlagevermögens","name_en": "Notes – collateralization of assets",        "std": "IFRS 7"},
    {"code": "1A",      "name_de": "Dauer der Abschreibung",                   "name_en": "Depreciation period",                       "std": "IAS 16, IAS 36"},
    {"code": "2",       "name_de": "Angaben zur Belastung der Vorräte",        "name_en": "Notes – collateralization of inventory",     "std": "IAS 2"},
    {"code": "3",       "name_de": "Forderungen aus Lieferungen und Leistungen","name_en": "Trade accounts receivable",                 "std": "IAS 32, IFRS 9, IFRS 7"},
    {"code": "3A",      "name_de": "Forderungen Verbund",                      "name_en": "Receivables from affiliated companies",      "std": "IAS 27, IAS 32, IFRS 9, IFRS 8"},
    {"code": "4",       "name_de": "Sonstige Vermögenswerte / Finanzielle VA", "name_en": "Other assets and financial assets",          "std": "IAS 1, IAS 32, IFRS 9"},
    {"code": "5",       "name_de": "Angaben zur Belastung weiterer Aktiva",    "name_en": "Notes – collateralization of other assets",  "std": "IFRS 7"},
    {"code": "6",       "name_de": "Aktive Rechnungsabgrenzung",               "name_en": "Prepaid expenses and accrued income",        "std": "IAS 1"},
    {"code": "7",       "name_de": "Ertragsteuerforderungen/-verbindlichkeiten","name_en": "Income tax receivables and liabilities",    "std": "IAS 1, IAS 12"},
    {"code": "8",       "name_de": "Bankguthaben",                             "name_en": "Bank deposits",                              "std": "IAS 7"},
    {"code": "9",       "name_de": "Rückstellungsspiegel",                     "name_en": "Provision / accrual analysis",               "std": "IAS 37"},
    {"code": "10",      "name_de": "Verbindlichkeiten aus L+L",                "name_en": "Trade accounts payable",                     "std": "IAS 1, IFRS 9, IFRS 7"},
    {"code": "10A",     "name_de": "Verbindlichkeiten Verbund",                "name_en": "Liabilities to affiliated companies",        "std": "IFRS 9, IAS 27"},
    {"code": "11",      "name_de": "Verbindlichkeiten gegenüber Kreditinstituten","name_en": "Bank liabilities",                        "std": "IAS 7, IAS 32, IFRS 9, IFRS 7"},
    {"code": "11A",     "name_de": "Avale",                                    "name_en": "Guarantees",                                 "std": "-"},
    {"code": "12",      "name_de": "Sonstige Verbindlichkeiten / finanzielle VB","name_en": "Miscellaneous Liabilities",                "std": "IAS 1, IAS 32, IFRS 9"},
    {"code": "12A",     "name_de": "Vertragliche Fälligkeit der fin. VB",      "name_en": "Contractual maturity of financial liabilities","std": "IFRS 7"},
    {"code": "13",      "name_de": "Passive Rechnungsabgrenzung",              "name_en": "Deferred income and accrued expenses",       "std": "IAS 1"},
    {"code": "14",      "name_de": "Umsätze nach Regionen & Tätigkeitsbereichen","name_en": "Net sales by regions & function area",    "std": "IFRS 5, IFRS 8"},
    {"code": "15",      "name_de": "Aufgliederung übriger Erträge / a.o.",     "name_en": "Classification of other out-of-period items","std": "IAS 1, IAS 38"},
    {"code": "16",      "name_de": "Personalaufwand",                          "name_en": "Labour expenses",                            "std": "IAS 1, IAS 19"},
    {"code": "17",      "name_de": "Erträge WP / Ausleihungen",                "name_en": "Income from other long term securities",     "std": "IAS 18, IFRS 9"},
    {"code": "18",      "name_de": "Gesamtzinsertrag und -aufwand",            "name_en": "Total interest income and expenses",         "std": "IAS 1, IFRS 15"},
    {"code": "19",      "name_de": "Latente Steuern",                          "name_en": "Deferred taxes",                             "std": "IAS 12"},
    {"code": "20",      "name_de": "Leasing",                                  "name_en": "Leases",                                     "std": "IFRS 16"},
    {"code": "21",      "name_de": "Haftungsverhältnisse",                     "name_en": "Financial Obligations",                      "std": "IAS 37"},
    {"code": "22",      "name_de": "Eventualschulden",                         "name_en": "Contingent liabilities",                     "std": "IAS 37"},
    {"code": "23",      "name_de": "Gesamthonorar Abschlussprüfer",            "name_en": "Disclosure of auditor fees",                 "std": "§ 285 HGB"},
    {"code": "24",      "name_de": "Mitarbeiterzahlen",                        "name_en": "Employee numbers",                           "std": "§ 285 HGB"},
    {"code": "X1",      "name_de": "Derivative Finanzinstrumente",             "name_en": "Additional Disclosures – Financial Instruments","std": "IAS 32, IFRS 9, IFRS 7"},
    {"code": "X2",      "name_de": "Erläuterung Bewertungseinheiten",          "name_en": "Explanation of micro-hedges",                "std": "IAS 32, IFRS 9, IFRS 7"},
    {"code": "Code",    "name_de": "Gesellschaftsinformationen",               "name_en": "Information of the company",                 "std": "-"},
]


@app.get("/le-package/companies", tags=["LE-Package"])
def le_companies_list():
    """Gibt alle Konzerngesellschaften mit Default-LucaNet-OID zurück."""
    return _LE_COMPANIES


@app.get("/le-package/sheets", tags=["LE-Package"])
def le_sheets_list():
    """Gibt die vollständige Index-Blattliste zurück."""
    return _LE_SHEETS


@app.get("/le-package/status", tags=["LE-Package"])
def le_status_list(company_code: str = "", fiscal_year: str = "2025",
                   db: Session = Depends(get_db)):
    q = db.query(LEPackageStatus).filter(LEPackageStatus.fiscal_year == fiscal_year)
    if company_code:
        q = q.filter(LEPackageStatus.company_code == company_code)
    rows = q.all()
    return [{"id": r.id, "company_code": r.company_code, "fiscal_year": r.fiscal_year,
             "sheet_code": r.sheet_code, "status": r.status,
             "pruefstatus": r.pruefstatus, "validation_errors": r.validation_errors,
             "validation_warnings": r.validation_warnings,
             "comment": r.comment, "updated_by": r.updated_by,
             "updated_at": r.updated_at.isoformat() if r.updated_at else ""}
            for r in rows]


class LucaNetConnectionIn(BaseModel):
    url:        str = ""
    username:   str = ""
    password:   str = ""        # leer = Passwort nicht ändern (Beibehaltung)
    db_name:    str = "catensys"
    api_token:  str = ""        # leer = Token nicht ändern
    login_path: str = ""        # custom Login-Pfad, z.B. /api/v2/auth/login
    model_key:  str = ""        # LucaNet modelkey aus edgar.config (z.B. 21544)
    updated_by: str = ""


class LucaNetSqlConfigIn(BaseModel):
    server:     str = ""
    port:       int = 1433
    database:   str = "Catensys_LucaNet_Export"
    username:   str = ""
    password:   str = ""        # leer = Passwort nicht ändern
    driver:     str = "ODBC Driver 17 for SQL Server"
    updated_by: str = ""


class LEStatusIn(BaseModel):
    company_code:        str
    fiscal_year:         str = "2025"
    sheet_code:          str
    status:              str = "not_started"
    pruefstatus:         str = "not_submitted"
    validation_errors:   int = 0
    validation_warnings: int = 0
    comment:             str = ""
    updated_by:          str = ""


@app.post("/le-package/status", tags=["LE-Package"], status_code=201)
def le_status_upsert(payload: LEStatusIn, db: Session = Depends(get_db)):
    """Erstellt oder aktualisiert den Status eines Sheets (Upsert)."""
    row = (db.query(LEPackageStatus)
             .filter(LEPackageStatus.company_code == payload.company_code,
                     LEPackageStatus.fiscal_year  == payload.fiscal_year,
                     LEPackageStatus.sheet_code   == payload.sheet_code)
             .first())
    if row:
        row.status              = payload.status
        row.pruefstatus         = payload.pruefstatus
        row.validation_errors   = payload.validation_errors
        row.validation_warnings = payload.validation_warnings
        row.comment             = payload.comment
        row.updated_by          = payload.updated_by
        row.updated_at          = datetime.utcnow()
    else:
        row = LEPackageStatus(
            company_code=payload.company_code, fiscal_year=payload.fiscal_year,
            sheet_code=payload.sheet_code, status=payload.status,
            pruefstatus=payload.pruefstatus,
            validation_errors=payload.validation_errors,
            validation_warnings=payload.validation_warnings,
            comment=payload.comment, updated_by=payload.updated_by)
        db.add(row)
    db.commit()
    return {"ok": True, "id": row.id}


# ─── LE-Package: Rückfragen ──────────────────────────────────────────────────

class LEQueryIn(BaseModel):
    company_code: str
    fiscal_year:  str = "2025"
    sheet_code:   str
    text:         str
    due_date:     str = ""
    status:       str = "open"
    created_by:   str = ""


@app.get("/le-package/queries", tags=["LE-Package"])
def le_queries_list(company_code: str = "", fiscal_year: str = "2025",
                    status: str = "", db: Session = Depends(get_db)):
    q = db.query(LEPackageQuery)
    if company_code:
        q = q.filter(LEPackageQuery.company_code == company_code)
    if fiscal_year:
        q = q.filter(LEPackageQuery.fiscal_year == fiscal_year)
    if status:
        q = q.filter(LEPackageQuery.status == status)
    rows = q.order_by(LEPackageQuery.due_date, LEPackageQuery.created_at).all()
    return [{"id": r.id, "company_code": r.company_code, "fiscal_year": r.fiscal_year,
             "sheet_code": r.sheet_code, "text": r.text, "due_date": r.due_date,
             "status": r.status, "created_by": r.created_by,
             "created_at": r.created_at.isoformat() if r.created_at else ""}
            for r in rows]


@app.post("/le-package/queries", tags=["LE-Package"], status_code=201)
def le_query_create(payload: LEQueryIn, db: Session = Depends(get_db)):
    row = LEPackageQuery(company_code=payload.company_code, fiscal_year=payload.fiscal_year,
                         sheet_code=payload.sheet_code, text=payload.text,
                         due_date=payload.due_date, status=payload.status,
                         created_by=payload.created_by)
    db.add(row); db.commit()
    return {"ok": True, "id": row.id}


@app.patch("/le-package/queries/{query_id}", tags=["LE-Package"])
def le_query_update(query_id: int, payload: dict, db: Session = Depends(get_db)):
    row = db.get(LEPackageQuery, query_id)
    if not row:
        raise HTTPException(status_code=404, detail="Not found")
    for k, v in payload.items():
        if hasattr(row, k):
            setattr(row, k, v)
    db.commit()
    return {"ok": True}


@app.delete("/le-package/queries/{query_id}", tags=["LE-Package"], status_code=204)
def le_query_delete(query_id: int, db: Session = Depends(get_db)):
    row = db.get(LEPackageQuery, query_id)
    if row:
        db.delete(row); db.commit()


# ─── LE-Package: LucaNet-Verbindungskonfiguration ────────────────────────────

@app.get("/le-package/lucanet-connection", tags=["LE-Package"])
def le_lucanet_connection_get(db: Session = Depends(get_db)):
    """Gibt die gespeicherte LucaNet-Verbindungskonfiguration zurück (Passwort maskiert)."""
    row = db.query(LucaNetConnection).first()
    if not row:
        return {"url": "", "username": "", "db_name": "catensys",
                "configured": False, "updated_by": "", "updated_at": ""}
    return {
        "url":         row.url,
        "username":    row.username,
        "db_name":     row.db_name,
        "login_path":  row.login_path,
        "has_token":   bool(row.api_token),
        "model_key":   row.model_key or "",
        "configured":  bool(row.url and (row.username or row.api_token)),
        "updated_by":  row.updated_by,
        "updated_at":  row.updated_at.isoformat() if row.updated_at else "",
    }


@app.post("/le-package/lucanet-connection", tags=["LE-Package"])
def le_lucanet_connection_save(data: LucaNetConnectionIn, db: Session = Depends(get_db)):
    """Speichert oder aktualisiert die LucaNet-Verbindungskonfiguration."""
    row = db.query(LucaNetConnection).first()
    if row:
        row.url        = data.url.rstrip("/")
        row.username   = data.username
        if data.password:     row.password   = data.password
        if data.api_token:    row.api_token  = data.api_token
        row.db_name    = data.db_name
        row.login_path = data.login_path
        if hasattr(data, 'model_key') and data.model_key:
            row.model_key = data.model_key
        row.updated_by = data.updated_by
        row.updated_at = datetime.utcnow()
    else:
        row = LucaNetConnection(
            url=data.url.rstrip("/"), username=data.username,
            password=data.password, db_name=data.db_name,
            api_token=data.api_token, login_path=data.login_path,
            model_key=getattr(data, 'model_key', '') or '',
            updated_by=data.updated_by)
        db.add(row)
    db.commit()
    log.info("LucaNet-Verbindung gespeichert: URL=%s, User=%s, DB=%s, Token=%s",
             row.url, row.username, row.db_name, "ja" if row.api_token else "nein")
    return {"ok": True, "message": "LucaNet-Verbindung gespeichert."}


# ─── LucaNet REST-Client ─────────────────────────────────────────────────────

class LucaNetClient:
    """Schlanker HTTP-Client für die LucaNet Cloud REST-API (Bearer-Token-Auth)."""

    # Bekannte Probe-Endpunkte: Wir prüfen der Reihe nach welcher antwortet.
    # 200/403/404 = Server erreichbar; 401 = Token ungültig
    PROBE_PATHS = [
        "/rest/api/databases",
        "/rest/api/",
        "/api/core/databases",
        "/api/core/companies",
        "/api/",
        "/",
    ]

    def __init__(self, base_url: str, api_token: str) -> None:
        import requests as _req
        from requests.adapters import HTTPAdapter
        try:
            from urllib3.util.retry import Retry
            retry = Retry(
                total=3, backoff_factor=1,
                status_forcelist=(429, 500, 502, 503, 504),
                allowed_methods=("GET", "POST"),
            )
        except Exception:
            retry = None

        self.base_url = base_url.rstrip("/")
        self.session = _req.Session()
        self.session.headers.update({
            "Authorization": f"Bearer {api_token}",
            "Accept": "application/json",
            "User-Agent": "YCONN-LE-Package/1.0",
        })
        if retry:
            from requests.adapters import HTTPAdapter
            self.session.mount("https://", HTTPAdapter(max_retries=retry))
            self.session.mount("http://",  HTTPAdapter(max_retries=retry))

    def probe(self) -> dict:
        """Verbindungstest: probiert bekannte Endpunkte und gibt Status zurück."""
        import requests as _req
        for path in self.PROBE_PATHS:
            url = f"{self.base_url}{path}"
            try:
                r = self.session.get(url, timeout=(10, 30))
                if r.status_code == 401:
                    return {"ok": False, "status": 401,
                            "message": f"API-Token abgelehnt (HTTP 401) — {url}"}
                # 200–404: Server antwortet → Verbindung OK
                data = None
                try:
                    data = r.json()
                except Exception:
                    pass
                return {"ok": True, "status": r.status_code,
                        "endpoint": url, "data": data}
            except (_req.exceptions.ConnectionError,
                    _req.exceptions.Timeout):
                continue
        return {"ok": False, "status": 0,
                "message": "LucaNet nicht erreichbar (Verbindungsfehler auf allen Probe-Pfaden)."}

    def get(self, endpoint: str, params: dict | None = None) -> dict:
        url = f"{self.base_url}/{endpoint.lstrip('/')}"
        r = self.session.get(url, params=params, timeout=(10, 60))
        r.raise_for_status()
        return r.json()


# ─── LucaNet: Gesellschaft → OID-Mapping (aus Excel config-Sheet C4:C13) ─────
# ln:goto/LNFC/catensys?oid=XXXXXXX
LN_COMPANY_OID: dict[str, str] = {
    "0435": "2407717",   # CATENSYS Germany   (435 DE)
    "435":  "2407717",
    "0334": "2407731",   # CATENSYS Frankreich (334 FRA)
    "334":  "2407731",
    "0436": "2407719",   # CATENSYS Nanjing   (436 CHN)
    "436":  "2407719",
    "0437": "2407721",   # CATENSYS Slowakei  (437 SVK)
    "437":  "2407721",
    "0438": "2407723",   # CATENSYS Korea     (438 KOR)
    "438":  "2407723",
    "0439": "2407725",   # CATENSYS Indien    (439 IND)
    "439":  "2407725",
    "0440": "2411691",   # CATENSYS USA       (440 USA)
    "440":  "2411691",
    "0441": "2407729",   # CATENSYS Japan     (441 JPN)
    "441":  "2407729",
    "VV6":  "2407762",   # LEO II -VV6 GmbH
    "vv6":  "2407762",
}

def ln_company_oid(company_code: str) -> str:
    """Gibt den vollständigen LucaNet OID-Link für eine SAP-Gesellschaft zurück."""
    raw_oid = LN_COMPANY_OID.get(company_code.strip(), "")
    if raw_oid:
        return f"ln:goto/LNFC/catensys?oid={raw_oid}"
    return ""


# ─── LucaNet: Gesellschaft → lokale Währung (aus Excel config-Sheet) ─────────
# Entspricht der Currency-Tabelle im config-Blatt (EUR/USD/JPY/INR/CNY/KRW)
LN_COMPANY_CURRENCY: dict[str, str] = {
    "0435": "EUR",   # CATENSYS Germany
    "435":  "EUR",
    "0334": "EUR",   # CATENSYS Frankreich
    "334":  "EUR",
    "0436": "CNY",   # CATENSYS China/Nanjing
    "436":  "CNY",
    "0437": "EUR",   # CATENSYS Slowakei
    "437":  "EUR",
    "0438": "KRW",   # CATENSYS Korea
    "438":  "KRW",
    "0439": "INR",   # CATENSYS Indien
    "439":  "INR",
    "0440": "USD",   # CATENSYS USA
    "440":  "USD",
    "0441": "JPY",   # CATENSYS Japan
    "441":  "JPY",
    "VV6":  "EUR",   # LEO II -VV6 GmbH
    "vv6":  "EUR",
}

def ln_company_currency(company_code: str) -> str:
    """Gibt die lokale Währung einer SAP-Gesellschaft zurück (Default: EUR)."""
    return LN_COMPANY_CURRENCY.get(company_code.strip(),
           LN_COMPANY_CURRENCY.get(company_code.strip().lstrip("0"), "EUR"))


# ─── LucaNet: P&L-Positionen (OID-Mapping aus Excel-Sheet „P&L", Spalte A) ──
# Gilt für alle Gesellschaften (Konzern UKV, Stand 2025)
# Konto-OID-URI → (Positionsname, report_type, Zeilenreihenfolge)
PNL_POSITIONS: list[dict] = [
    {"oid": "2409240",  "name": "Revenues",                                  "type": "pnl", "sort": 10},
    {"oid": "2410242",  "name": "Cost materials",                             "type": "pnl", "sort": 20},
    {"oid": "2409241",  "name": "Cost of goods sold",                         "type": "pnl", "sort": 30},
    {"oid": "2409814",  "name": "Gross profit on sale",                       "type": "pnl", "sort": 40},
    {"oid": "2409243",  "name": "Cost of R&D",                                "type": "pnl", "sort": 50},
    {"oid": "2409244",  "name": "Selling expenses",                           "type": "pnl", "sort": 60},
    {"oid": "2409245",  "name": "General admin expenses",                     "type": "pnl", "sort": 70},
    {"oid": "2409764",  "name": "Operational result",                         "type": "pnl", "sort": 80},
    {"oid": "2409246",  "name": "Other operating income & expenses",          "type": "pnl", "sort": 90},
    {"oid": "2409247",  "name": "Exchange gains / losses",                    "type": "pnl", "sort": 100},
    {"oid": "2480845",  "name": "Financial result",                           "type": "pnl", "sort": 110},
    {"oid": "2410868",  "name": "Interest income loans rcble. and fin. recv.","type": "pnl", "sort": 120},
    {"oid": "2410874",  "name": "Interest expense financial debt (FLAC)",     "type": "pnl", "sort": 130},
    {"oid": "2410875",  "name": "Other Interest expense",                     "type": "pnl", "sort": 140},
    {"oid": "2409765",  "name": "Earnings before tax",                        "type": "pnl", "sort": 150},
    {"oid": "2409248",  "name": "Taxes",                                      "type": "pnl", "sort": 160},
    {"oid": "2409249",  "name": "Net income (UKV)",                           "type": "pnl", "sort": 170},
]

def pnl_oid_uri(raw_oid: str) -> str:
    return f"ln:goto/LNFC/catensys?oid={raw_oid}"


# ─── LE-Package: LucaNet Edgar-Client (echte Add-In-API) ────────────────────

class LucaNetEdgarClient:
    """
    Verbindet sich über den LucaNet Edgar-Servlet (SarahResource/Edgar).
    Endpunkt laut VBA-Analyse von lucanet.xlam:
      GET {base_url}/SarahResource/Edgar?modelkey={key}&uilocale=en&login&username={user}&password={pwd}
      → Response enthält sessionID
      GET {base_url}/SarahResource/Edgar?modelkey={key}&uilocale=en&sessionID={sid}&...
      → Report-Daten als XML
    """

    SERVLET_PATH = "/SarahResource/Edgar"

    def __init__(self, base_url: str, username: str, password: str,
                 model_key: str = "") -> None:
        import requests as _req
        self.base_url   = base_url.rstrip("/")
        self.username   = username
        self.password   = password
        self.model_key  = model_key or ""
        self.session_id = ""
        self._sess = _req.Session()
        self._sess.headers.update({
            "Accept": "text/html,application/xhtml+xml,application/xml,*/*",
            "User-Agent": "LucaNet.Excel-Add-In/16.0",
        })

    def _edgar_url(self, **params) -> str:
        import urllib.parse
        base = f"{self.base_url}{self.SERVLET_PATH}"
        p = {}
        if self.model_key:
            p["modelkey"] = self.model_key
        p["uilocale"] = "en"
        p.update(params)
        return base + "?" + urllib.parse.urlencode(p)

    def login(self) -> dict:
        """Login und sessionID holen."""
        import requests as _req
        import urllib.parse
        import re as _re

        url = (f"{self.base_url}{self.SERVLET_PATH}"
               f"?modelkey={urllib.parse.quote(self.model_key)}"
               f"&uilocale=en"
               f"&login"
               f"&username={urllib.parse.quote(self.username)}"
               f"&password={urllib.parse.quote(self.password)}")
        try:
            r = self._sess.get(url, timeout=(10, 30), allow_redirects=True)
            body = r.text

            # ── 1. Alle Cookies sammeln (JSESSIONID, sessionID, sid, …) ────────
            all_cookies = dict(self._sess.cookies)
            all_cookies.update(dict(r.cookies))
            cookie_sid = (all_cookies.get("JSESSIONID")
                          or all_cookies.get("sessionID")
                          or all_cookies.get("sessionid")
                          or all_cookies.get("sid"))
            if cookie_sid:
                self.session_id = cookie_sid
                return {"ok": True, "status": r.status_code, "session_id": self.session_id,
                        "via": "cookie", "preview": body[:400],
                        "all_cookies": list(all_cookies.keys())}

            # ── 2. Body-Patterns für SessionID (viele LucaNet-Formate) ─────────
            # ── LucaNet EdgarResponse HTML-Format: <td>OK</td><tr><td>{UUID}</td>
            edgar_ok_m = _re.search(
                r'<td>OK</td>\s*</tr>\s*<tr[^>]*>\s*<td>([0-9a-f\-]{8,})</td>',
                body, _re.IGNORECASE | _re.DOTALL
            )
            if edgar_ok_m:
                self.session_id = edgar_ok_m.group(1)
                return {"ok": True, "status": r.status_code, "session_id": self.session_id,
                        "via": "edgar_html_table", "preview": body[:400]}

            sid_patterns = [
                r'<sessionID[^>]*>([A-Za-z0-9\-_]{8,})</sessionID>',      # <sessionID>XYZ</sessionID>
                r'<session[^>]+id[=\s"\'>]+([A-Za-z0-9\-_]{8,})',          # <session id="XYZ">
                r'sessionID\s*=\s*["\']?([A-Za-z0-9\-_]{8,})',             # sessionID="XYZ" or sessionID=XYZ
                r'sessionId\s*[=:]\s*["\']?([A-Za-z0-9\-_]{8,})',          # sessionId="XYZ"
                r'session_id\s*[=:]\s*["\']?([A-Za-z0-9\-_]{8,})',         # session_id=XYZ
                r'"sessionID"\s*:\s*"([A-Za-z0-9\-_]{8,})"',               # JSON: "sessionID":"XYZ"
                r'"sessionId"\s*:\s*"([A-Za-z0-9\-_]{8,})"',               # JSON: "sessionId":"XYZ"
                r'\bsid=([A-Za-z0-9\-_]{12,})',                             # &sid=XYZ
                r'SID[=\s:"\']+([A-Za-z0-9\-_]{12,})',                     # SID=XYZ
                # UUID in any <td>
                r'<td>([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})</td>',
            ]
            for pat in sid_patterns:
                m = _re.search(pat, body, _re.IGNORECASE)
                if m:
                    self.session_id = m.group(1)
                    return {"ok": True, "status": r.status_code, "session_id": self.session_id,
                            "via": f"body_pattern:{pat[:40]}", "preview": body[:400]}

            # ── 3. Redirect-URL auf SessionID prüfen ──────────────────────────
            if r.history:
                for redirect in r.history:
                    loc = redirect.headers.get("Location", "")
                    m = _re.search(r'sessionID=([A-Za-z0-9\-_]{8,})', loc, _re.IGNORECASE)
                    if m:
                        self.session_id = m.group(1)
                        return {"ok": True, "status": r.status_code, "session_id": self.session_id,
                                "via": "redirect_location", "preview": body[:400]}

            # ── 4. Response-Headers prüfen ────────────────────────────────────
            for hdr in ("X-Session-ID", "X-SessionID", "X-Auth-Token"):
                hval = r.headers.get(hdr, "")
                if hval:
                    self.session_id = hval
                    return {"ok": True, "status": r.status_code, "session_id": self.session_id,
                            "via": f"header:{hdr}", "preview": body[:400]}

            # ── 5. Nichts gefunden → vollständige Debug-Info zurück ───────────
            # LucaNet-eigene Sarah-Error-Header auslesen
            sarah_error   = r.headers.get("sarah-error-message", "")
            sarah_code    = r.headers.get("sarah-error-code", "")
            return {
                "ok": False,
                "status": r.status_code,
                "message": sarah_error or "Kein Session-ID in Body, Cookies oder Headers gefunden.",
                "sarah_error_code": sarah_code,
                "sarah_error_message": sarah_error,
                "preview": body[:800],
                "response_headers": {k: v for k, v in r.headers.items()
                                     if k.lower().startswith("sarah") or k.lower() in
                                     ("content-type", "content-length", "server", "x-error")},
                "all_cookies": list(all_cookies.keys()),
                "content_type": r.headers.get("Content-Type", ""),
            }
        except (_req.exceptions.ConnectionError, _req.exceptions.Timeout) as e:
            return {"ok": False, "status": 0, "message": str(e)[:200]}

    def probe(self) -> dict:
        """Prüft ob der Edgar-Servlet erreichbar ist (ohne Login)."""
        import requests as _req
        url = f"{self.base_url}{self.SERVLET_PATH}"
        try:
            r = self._sess.get(url, timeout=(8, 20), allow_redirects=True)
            return {"ok": r.status_code not in (404, 0),
                    "status": r.status_code, "endpoint": url,
                    "preview": r.text[:200]}
        except (_req.exceptions.ConnectionError, _req.exceptions.Timeout) as e:
            return {"ok": False, "status": 0, "message": str(e)[:200]}

    def logoff(self) -> None:
        if not self.session_id:
            return
        import urllib.parse
        url = (f"{self.base_url}{self.SERVLET_PATH}"
               f"?modelkey={urllib.parse.quote(self.model_key)}"
               f"&uilocale=en"
               f"&sessionID={urllib.parse.quote(self.session_id)}"
               f"&logoff")
        try:
            self._sess.get(url, timeout=(5, 10))
        except Exception:
            pass
        self.session_id = ""


# ─── LE-Package: Edgar Rohdaten-Probe ────────────────────────────────────────

@app.get("/le-package/lucanet-edgar-raw-probe", tags=["LE-Package"])
def le_edgar_raw_probe(
    extra_qs: str = "",           # z.B. "getTableValues&period=20261231"
    fiscal_year: str = "2026",
    company_code: str = "0435",
    db: Session = Depends(get_db),
):
    """Loggt per Edgar ein und ruft /SarahResource/Edgar mit beliebigen QS-Params ab.
       Gibt die rohe Server-Antwort zurück — für API-Exploration."""
    import json as _json
    import urllib.parse as _uparse
    from fastapi.responses import JSONResponse

    def _s(o):
        return _json.loads(_json.dumps(o, default=str))

    conn = db.query(LucaNetConnection).first()
    if not conn or not conn.url:
        return JSONResponse({"ok": False, "message": "Keine Verbindung konfiguriert."})

    _probe_mk  = conn.model_key or ""
    _probe_db  = conn.db_name   or ""
    # modelkey = DB-Name (z.B. "catensys"), edgar.config-Zahl ist KEINE DB — nicht als modelkey!
    ln_db = _probe_mk or _probe_db or "catensys"
    edgar = LucaNetEdgarClient(conn.url, conn.username or "", conn.password or "", ln_db)
    lr = edgar.login()
    if not lr.get("ok"):
        return JSONResponse(_s({"ok": False, "message": lr.get("message", "Login fehlgeschlagen.")}))

    sid  = edgar.session_id
    fy   = fiscal_year          # z.B. "2026"
    sd   = f"01.01.{fy}"       # "01.01.2026"
    ed   = f"31.12.{fy}"       # "31.12.2026"

    # OID + lokale Währung
    import requests as _req
    org_oid_raw = LN_COMPANY_OID.get(company_code, LN_COMPANY_OID.get(company_code.lstrip("0"), ""))
    if not org_oid_raw:
        log.warning("le_edgar_raw_probe: company '%s' hat keine OID — Fallback auf 0435", company_code)
        org_oid_raw = "2407717"
    org_oid_uri = f"ln:goto/LNFC/{ln_db}?oid={org_oid_raw}"
    rev_oid_raw = "2409240"   # Revenues (globale Position, gleich für alle Gesellschaften)
    rev_oid_uri = f"ln:goto/LNFC/{ln_db}?oid={rev_oid_raw}"
    currency    = ln_company_currency(company_code)
    base_url    = (f"{conn.url.rstrip('/')}{LucaNetEdgarClient.SERVLET_PATH}"
                   f"?modelkey={_uparse.quote(ln_db)}&uilocale=en")

    def _run(label: str, method: str = "GET", params: dict | None = None,
             raw_qs: str = "") -> dict:
        """Führt einen einzelnen Edgar-Request aus und gibt Diagnose zurück."""
        try:
            if params:
                req = _req.Request(method, base_url, params=params)
                prep = edgar._sess.prepare_request(req)
                actual_url = prep.url
                r = edgar._sess.send(prep, timeout=(8, 20))
            else:
                url = f"{base_url}&{raw_qs}" if raw_qs else base_url
                actual_url = url
                r = edgar._sess.request(method, url, timeout=(8, 20))
            return {
                "probe": label,
                "actual_url": actual_url[actual_url.find("/SarahResource"):actual_url.find("/SarahResource")+300]
                              if "/SarahResource" in actual_url else actual_url[:200],
                "status": r.status_code,
                "body_len": len(r.text),
                "preview": r.text[:1000],
                "sarah_error": r.headers.get("sarah-error-message", ""),
                "all_headers": {k: v for k, v in r.headers.items()
                                if k.lower().startswith("sarah") or k.lower() in
                                ("content-type","content-length","x-error","x-status")},
            }
        except Exception as e:
            return {"probe": label, "status": 0, "preview": str(e)[:300], "actual_url": ""}

    results = []

    if extra_qs:
        qs = extra_qs.replace("{sid}", sid)
        if "sessionID=" not in qs:
            qs = f"sessionID={sid}&{qs}"
        results.append(_run("extra_qs", raw_qs=qs))
    else:
        # ── Gruppe A: params-Dict — requests enkodiert OID-URI selbst ─────────
        # Das ist die korrekte Methode: kein manuelles Enkodieren
        common = dict(sessionID=sid, datenebene="Ist",
                      bewertungsebene="Konzern (UKV)",
                      periodizitaet="M", startdatum=sd, enddatum=ed,
                      waehrung=currency)
        results.append(_run("A1-params-dict-URI-DE", params={
            **common, "stichwort": "Fin",
            "oe": org_oid_uri, "konto": rev_oid_uri}))
        results.append(_run("A2-params-dict-URI-EN", params={
            **common, "keyword": "Fin",
            "orgelement": org_oid_uri, "account": rev_oid_uri}))
        results.append(_run("A3-params-dict-raw-OID-DE", params={
            **common, "stichwort": "Fin",
            "oe": org_oid_raw, "konto": rev_oid_raw}))
        results.append(_run("A4-params-dict-raw-OID-EN", params={
            **common, "keyword": "Fin",
            "orgelement": org_oid_raw, "account": rev_oid_raw}))
        results.append(_run("A5-params-dict-no-konto", params={
            **common, "stichwort": "Fin", "oe": org_oid_uri}))
        results.append(_run("A6-params-HBI-UKV", params={
            **common, "stichwort": "Fin",
            "bewertungsebene": "HB I (UKV)",
            "oe": org_oid_uri, "konto": rev_oid_uri}))

        # ── Gruppe B: manuell enkodierte URLs (wie bisher) ───────────────────
        _q0 = lambda s: _uparse.quote(s, safe='')      # alles enkodiert
        _q1 = lambda s: _uparse.quote(s, safe='/')     # slash frei (Python-Default)
        _q2 = lambda s: _uparse.quote(s, safe=':/')    # colon+slash frei
        for label, enc_fn in [("B1-safe-none", _q0), ("B2-safe-slash", _q1),
                               ("B3-safe-colon-slash", _q2)]:
            qs = (f"sessionID={sid}&stichwort=Fin&datenebene=Ist"
                  f"&bewertungsebene=Konzern+%28UKV%29"
                  f"&oe={enc_fn(org_oid_uri)}&konto={enc_fn(rev_oid_uri)}"
                  f"&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}")
            results.append(_run(label, raw_qs=qs))

        # ── Gruppe C: POST statt GET ──────────────────────────────────────────
        results.append(_run("C1-POST-params-URI", method="POST", params={
            **common, "stichwort": "Fin",
            "oe": org_oid_uri, "konto": rev_oid_uri}))

        # ── Gruppe D: ISO-Datum ──────────────────────────────────────────────
        results.append(_run("D1-ISO-date", params={
            **common, "stichwort": "Fin",
            "startdatum": f"{fy}-01-01", "enddatum": f"{fy}-12-31",
            "oe": org_oid_uri, "konto": rev_oid_uri}))

        # ── Gruppe E: bewertungsebene-Varianten (LucaNet GUI zeigt "Konzern-UKV") ──
        for bw_label, bw_val in [
            ("E1-Konzern-UKV-hyphen",  "Konzern-UKV"),
            ("E2-KonzernUKV-nospace",  "KonzernUKV"),
            ("E3-Konzern-only",        "Konzern"),
            ("E4-HBI-only",            "HB I"),
            ("E5-no-bw",               None),          # ohne bewertungsebene
            ("E6-bw-empty",            ""),
        ]:
            p = {k: v for k, v in common.items() if k != "bewertungsebene"}
            if bw_val is not None:
                p["bewertungsebene"] = bw_val
            results.append(_run(bw_label, params={
                **p, "stichwort": "Fin",
                "oe": org_oid_raw, "konto": rev_oid_raw}))

        # ── Gruppe F: Periodiziät-Varianten + ohne Datum ──────────────────────
        for f_label, f_extra in [
            ("F1-perio-Y",      {"periodizitaet": "Y"}),
            ("F2-perio-A",      {"periodizitaet": "A"}),
            ("F3-no-perio",     {}),
            ("F4-schluessel",   {"schluesselwort": "Fin"}),   # andere DE-Schreibweise
        ]:
            p = {k: v for k, v in common.items()
                 if k not in ("periodizitaet",)}
            results.append(_run(f_label, params={
                **p, "stichwort": "Fin",
                "oe": org_oid_raw, "konto": rev_oid_raw,
                **f_extra}))

        # ── Gruppe G: Vorjahr (fy-1) — häufigste Ursache für leere Antwort ───
        fy_prev  = str(int(fy) - 1)
        sd_prev  = f"01.01.{fy_prev}"
        ed_prev  = f"31.12.{fy_prev}"
        for g_label, g_bw, g_dn in [
            ("G1-prev-KonzernUKV-Ist",  "Konzern (UKV)", "Ist"),
            ("G2-prev-HBI-UKV-Ist",     "HB I (UKV)",    "Ist"),
            ("G3-prev-KonzernUKV-Plan", "Konzern (UKV)", "Plan"),
        ]:
            results.append(_run(g_label, params={
                "sessionID": sid, "stichwort": "Fin",
                "datenebene": g_dn, "bewertungsebene": g_bw,
                "oe": org_oid_raw, "konto": rev_oid_raw,
                "periodizitaet": "M", "startdatum": sd_prev, "enddatum": ed_prev,
                "waehrung": currency}))

        # ── Gruppe H: Plan-Daten aktuelles GJ ────────────────────────────────
        results.append(_run("H1-cur-Plan-Konzern", params={
            "sessionID": sid, "stichwort": "Fin", "datenebene": "Plan",
            "bewertungsebene": "Konzern (UKV)",
            "oe": org_oid_raw, "konto": rev_oid_raw,
            "periodizitaet": "M", "startdatum": sd, "enddatum": ed,
            "waehrung": currency}))

        # ── Gruppe I: Andere stichwort-Werte ──────────────────────────────────
        for i_label, i_kw in [
            ("I1-GuV",    "GuV"),
            ("I2-Bilanz", "Bilanz"),
            ("I3-BWA",    "BWA"),
            ("I4-FIN",    "FIN"),
            ("I5-Fin-no-oe", "Fin"),  # ohne oe-Filter
        ]:
            p2 = {"sessionID": sid, "stichwort": i_kw, "datenebene": "Ist",
                  "periodizitaet": "M", "startdatum": sd, "enddatum": ed,
                  "waehrung": currency}
            if i_label != "I5-Fin-no-oe":
                p2["oe"] = org_oid_raw
                p2["konto"] = rev_oid_raw
            results.append(_run(i_label, params=p2))

        # ── Gruppe J: Ohne bewertungsebene + ohne oe/konto (Discovery) ────────
        results.append(_run("J1-bare-sid-only", params={"sessionID": sid, "stichwort": "Fin"}))
        results.append(_run("J2-no-oe-no-konto", params={
            "sessionID": sid, "stichwort": "Fin", "datenebene": "Ist",
            "periodizitaet": "M", "startdatum": sd, "enddatum": ed, "waehrung": currency}))
        results.append(_run("J3-prev-no-oe-no-konto", params={
            "sessionID": sid, "stichwort": "Fin", "datenebene": "Ist",
            "periodizitaet": "M", "startdatum": sd_prev, "enddatum": ed_prev,
            "waehrung": currency}))

    edgar.logoff()
    return JSONResponse({"ok": True, "session_id": sid[:8] + "…",
                         "org_oid_uri": org_oid_uri, "currency": currency,
                         "results": results})


# ─── LE-Package: Edgar-Login testen ──────────────────────────────────────────

@app.post("/le-package/lucanet-edgar-login", tags=["LE-Package"])
def le_lucanet_edgar_login(db: Session = Depends(get_db)):
    """Testet den LucaNet Edgar-Servlet-Login (SarahResource/Edgar) mit gespeicherten Credentials."""
    import json as _json
    from fastapi.responses import JSONResponse

    def _safe(obj):
        """Konvertiert beliebige Objekte in JSON-sichere Primitive (kein Kreisbezug)."""
        return _json.loads(_json.dumps(obj, default=str))

    cfg = db.query(LucaNetConnection).first()
    if not cfg or not cfg.url:
        raise HTTPException(400, "Keine LucaNet-Verbindung konfiguriert.")

    # Schritt 1: Servlet erreichbar?
    probe_client = LucaNetEdgarClient(cfg.url, "", "", cfg.model_key or "")
    probe = _safe(probe_client.probe())

    # Schritt 2: Login mit mehreren modelkey-Kandidaten
    login_attempts = []
    login_ok = None
    if cfg.username and cfg.password:
        db_name = cfg.db_name or "catensys"
        mk_candidates = []
        if cfg.model_key:
            mk_candidates.append((cfg.model_key, f"model_key={cfg.model_key}"))
        if db_name and db_name != cfg.model_key:
            mk_candidates.append((db_name, f"db_name={db_name}"))
        mk_candidates.append(("", "modelkey=(leer)"))

        for mk, label in mk_candidates:
            c = LucaNetEdgarClient(cfg.url, cfg.username or "", cfg.password or "", mk)
            raw = c.login()
            # Nur flache, sichere Primitive speichern
            attempt = {
                "modelkey":   str(mk or "(leer)"),
                "label":      str(label),
                "ok":         bool(raw.get("ok", False)),
                "status":     int(raw.get("status") or 0),
                "message":    str(raw.get("sarah_error_message") or raw.get("message", "")),
                "preview":    str(raw.get("preview") or "")[:500],
                "content_type": str(raw.get("content_type", "")),
                "cookies":    [str(k) for k in (raw.get("all_cookies") or [])],
                "via":        str(raw.get("via", "")),
            }
            if raw.get("ok"):
                attempt["session_id"] = str(raw.get("session_id", ""))
                c.logoff()
            login_attempts.append(attempt)
            if raw.get("ok"):
                login_ok = attempt
                break

    result = {
        "servlet_url":    f"{cfg.url.rstrip('/')}{LucaNetEdgarClient.SERVLET_PATH}",
        "model_key":      str(cfg.model_key or ""),
        "db_name":        str(cfg.db_name or ""),
        "probe":          probe,
        "login":          login_ok or (login_attempts[-1] if login_attempts else None),
        "login_attempts": login_attempts,
    }
    return JSONResponse(content=result)


# ─── LE-Package: LucaNet API-Explorer ───────────────────────────────────────

# Alle bekannten LucaNet REST-Pfade die wir per GET erkunden
_LN_EXPLORE_PATHS = [
    # ── Edgar-Servlet (echte LucaNet-Add-In-API) ─────────────────────────────
    # Dies ist der tatsächliche Endpunkt laut VBA-Analyse des lucanet.xlam
    "/SarahResource/Edgar",
    "/SarahResource/Edgar?modelkey=",          # ohne modelkey → Fehlerseite aber erreichbar
    "/lucanet/SarahResource/Edgar",
    "/SarahResource/",
    # ── REST API (neuere LucaNet-Versionen) ───────────────────────────────────
    "/api/core/ping",
    "/api/health",
    "/api/status",
    "/rest/api/",
    "/rest/api/databases",
    "/api/core/databases",
    "/api/core/companies",
    "/api/core/periods",
    "/api/core/currencies",
    "/api/core/users",
    "/api/core/user",
    # ── Reporting ────────────────────────────────────────────────────────────
    "/api/reporting/reports",
    "/api/reporting/balance-sheet",
    "/api/reporting/income-statement",
    "/api/reporting/cash-flow",
    "/api/reporting/equity",
    "/api/reports",
    "/api/reports/list",
    # ── Data Export ──────────────────────────────────────────────────────────
    "/api/data/export",
    "/api/data-export",
    "/rest/api/v1/data-export",
    "/rest/api/data",
    # ── LucaNet Cloud Context-Paths ──────────────────────────────────────────
    "/lucanet/api/core/databases",
    "/lucanet/api/core/companies",
    "/lucanet/rest/api/databases",
    "/lucanet/api/health",
    "/lucanet/",
    # ── Ältere Konventionen / Swagger ────────────────────────────────────────
    "/api/v1/companies",
    "/api/v1/periods",
    "/api/v1/reports",
    "/api/v2/companies",
    "/swagger/index.html",
    "/openapi.json",
    "/api-docs",
    "/v3/api-docs",
]

@app.get("/le-package/lucanet-api-explore", tags=["LE-Package"])
def le_lucanet_api_explore(db: Session = Depends(get_db)):
    """Testet alle bekannten LucaNet REST-Endpunkte per GET und gibt Ergebnisse zurück."""
    import requests as _req
    import json as _json

    cfg = db.query(LucaNetConnection).first()
    if not cfg or not cfg.url:
        raise HTTPException(400, "Keine LucaNet-Verbindung konfiguriert.")
    api_token = cfg.api_token or ""
    base_url = cfg.url.rstrip("/")

    session = _req.Session()
    if api_token:
        session.headers.update({
            "Authorization": f"Bearer {api_token}",
            "Accept": "application/json",
            "User-Agent": "YCONN-LE-Package/1.0",
        })
    else:
        session.headers.update({
            "Accept": "application/json",
            "User-Agent": "YCONN-LE-Package/1.0",
        })

    results = []
    for path in _LN_EXPLORE_PATHS:
        url = f"{base_url}{path}"
        entry = {"path": path, "url": url, "status": None, "ok": False,
                 "content_type": "", "preview": "", "error": ""}
        try:
            r = session.get(url, timeout=(8, 20), allow_redirects=True)
            entry["status"] = r.status_code
            ct = r.headers.get("content-type", "")
            entry["content_type"] = ct
            # Als "interessant" gilt: 200/201/202/206 oder 403 (Auth nötig aber erreichbar)
            entry["ok"] = r.status_code in (200, 201, 202, 206, 403)
            # Preview: erste 400 Zeichen Body (JSON oder Text)
            try:
                body = r.json()
                entry["preview"] = _json.dumps(body, ensure_ascii=False)[:400]
            except Exception:
                entry["preview"] = r.text[:400]
        except (_req.exceptions.ConnectionError, _req.exceptions.Timeout) as e:
            entry["error"] = str(e)[:120]
        results.append(entry)

    reachable = [r for r in results if r["status"] is not None]
    interesting = [r for r in results if r["ok"]]
    return {
        "base_url": base_url,
        "has_token": bool(api_token),
        "total_paths": len(_LN_EXPLORE_PATHS),
        "reachable": len(reachable),
        "interesting": len(interesting),
        "results": results,
    }


# ─── LE-Package: LucaNet-API-Import ─────────────────────────────────────────

@app.post("/le-package/lucanet-import", tags=["LE-Package"])
def le_lucanet_import(company_code: str, fiscal_year: str = "2025",
                       imported_by: str = "",
                       db: Session = Depends(get_db)):
    """Verbindet sich per API mit LucaNet, prüft Erreichbarkeit und protokolliert den Import."""
    import os
    import requests as _req

    # Credentials: DB hat Vorrang vor .env
    conn_cfg  = db.query(LucaNetConnection).first()
    base_url  = ((conn_cfg.url      if conn_cfg and conn_cfg.url      else None)
                 or os.getenv("LUCANET_URL", "")).rstrip("/")
    user      = ((conn_cfg.username if conn_cfg and conn_cfg.username else None)
                 or os.getenv("LUCANET_USER", ""))
    password  = ((conn_cfg.password if conn_cfg and conn_cfg.password else None)
                 or os.getenv("LUCANET_PASSWORD", ""))
    _mk_raw   = (conn_cfg.model_key if conn_cfg and conn_cfg.model_key else "")
    _db       = (conn_cfg.db_name   if conn_cfg and conn_cfg.db_name   else "")
    # Numerischer model_key = edgar.config-OID (oe-Parameter), KEIN DB-Name → nicht als modelkey!
    # Nicht-numerischer model_key (z.B. "catensys-prod") = echter DB-Override
    _mk       = "" if (_mk_raw and _mk_raw.strip().isdigit()) else _mk_raw
    ln_db     = _mk or _db or os.getenv("LUCANET_DB", "catensys")
    ln_db_alt = _db if (_mk and _db and _mk != _db) else ""
    # Auswertungsmodell-OID: aus model_key-Feld (wenn numerisch) oder edgar.config-Datei
    _edgar_oe_candidate = _mk_raw if (_mk_raw and _mk_raw.strip().isdigit()) else ""
    # edgar.config: VOLLSTÄNDIG loggen — steckt dort ggf. mehr als die OID?
    _edgar_stichwort_from_config = ""
    for _ec_path in [
        os.path.expandvars(r"%APPDATA%\LucaNet\edgar.config"),
        os.path.expandvars(r"%LOCALAPPDATA%\LucaNet\edgar.config"),
        r"C:\ProgramData\LucaNet\edgar.config",
    ]:
        try:
            _ec_raw = open(_ec_path, encoding="utf-8", errors="ignore").read()
            log.info("LucaNet edgar.config [%s] VOLLINHALT: %s", _ec_path, repr(_ec_raw[:800]))
            for _ecl in _ec_raw.splitlines():
                _ecl = _ecl.strip()
                if not _ecl:
                    continue
                if not _edgar_oe_candidate and _ecl.isdigit() and int(_ecl) > 1000:
                    _edgar_oe_candidate = _ecl
                # Nicht-numerische Zeile könnte Berichtsschlüssel/stichwort sein
                elif not _ecl.isdigit() and len(_ecl) >= 2 and _ecl.isalpha():
                    _edgar_stichwort_from_config = _ecl
                    log.info("LucaNet edgar.config → möglicher Berichtsschlüssel: '%s'", _ecl)
            break
        except Exception:
            pass
    if _edgar_oe_candidate:
        log.info("LucaNet oe-Kandidat (edgar.config OID): %s", _edgar_oe_candidate)

    # ── LucaNet Financial Client (LNFC) Youniverse-Konfigurationsdateien suchen ──
    # Pfad: <ProgramDataDir>\.users\<user>\<server>\LNFC\<database>\config\
    _ln_server_clean = (base_url.replace("https://","").replace("http://","").split("/")[0]
                        if base_url else "")
    _lnfc_config_dirs = [
        os.path.expandvars(
            rf"%ProgramData%\LucaNet\Youniverse\.users\{user}\{_ln_server_clean}\LNFC\{ln_db}\config"),
        os.path.expandvars(
            rf"%AppData%\LucaNet\Youniverse\.users\{user}\{_ln_server_clean}\LNFC\{ln_db}\config"),
        os.path.expandvars(
            rf"%LocalAppData%\LucaNet\Youniverse\.users\{user}\{_ln_server_clean}\LNFC\{ln_db}\config"),
        # Ohne user-Subdirectory (bei manchen Versionen)
        os.path.expandvars(
            rf"%ProgramData%\LucaNet\Youniverse\{_ln_server_clean}\LNFC\{ln_db}\config"),
    ]
    for _lnfc_dir in _lnfc_config_dirs:
        try:
            if os.path.isdir(_lnfc_dir):
                for _lnfc_f in os.listdir(_lnfc_dir):
                    _lnfc_path = os.path.join(_lnfc_dir, _lnfc_f)
                    try:
                        _lnfc_content = open(_lnfc_path, encoding="utf-8", errors="ignore").read()
                        log.info("LucaNet LNFC-Config [%s] INHALT: %s",
                                 _lnfc_path, repr(_lnfc_content[:600]))
                        # Stichwort aus Konfigdatei extrahieren (alpha-Strings)
                        for _lc in _lnfc_content.splitlines():
                            _lc = _lc.strip()
                            if _lc and _lc.isalpha() and 2 <= len(_lc) <= 20:
                                if not _edgar_stichwort_from_config:
                                    _edgar_stichwort_from_config = _lc
                                    log.info("LucaNet LNFC-Config Stichwort-Kandidat: '%s'", _lc)
                    except Exception:
                        pass
        except Exception:
            pass

    api_token = (conn_cfg.api_token  if conn_cfg and conn_cfg.api_token  else "")
    login_path= (conn_cfg.login_path if conn_cfg and conn_cfg.login_path else "")

    if not base_url:
        return {"ok": False, "message": "LucaNet-URL nicht konfiguriert. Bitte unter LucaNet-Import → Verbindung konfigurieren eintragen."}
    # Benutzername nur Pflicht wenn kein API-Token vorhanden
    if not api_token and not user:
        return {"ok": False, "message": "Benutzername nicht konfiguriert (oder API-Token fehlt)."}

    # ── API-Token vorhanden: LucaNetClient verwenden ──────────────────────────
    if api_token:
        try:
            client = LucaNetClient(base_url, api_token)
            result = client.probe()
            if result["ok"]:
                ep   = result.get("endpoint", base_url)
                sc   = result.get("status", "—")
                ok   = True
                msg  = (f"LucaNet Verbindung OK (API-Token, HTTP {sc} auf {ep}). "
                        f"Gesellschaft {company_code}, GJ {fiscal_year}.")
            else:
                ok  = False
                msg = result.get("message", "Verbindung fehlgeschlagen.")
        except Exception as e:
            ok  = False
            msg = str(e)
        log_row = LEPackageLucaNetImport(
            company_code=company_code, fiscal_year=fiscal_year,
            status="ok" if ok else "error", message=msg, imported_by=imported_by)
        db.add(log_row); db.commit()
        return {"ok": ok, "message": msg, "imported_at": log_row.imported_at.isoformat()}

    # ── Edgar-Login (GET-basiert, funktioniert mit lncloudXXXX) ─────────────
    import re as _re
    edgar = LucaNetEdgarClient(base_url, user, password, ln_db)
    login_res = edgar.login()

    ok  = False
    msg = ""
    rows_imported = 0

    if not login_res.get("ok"):
        msg = (login_res.get("sarah_error_message")
               or login_res.get("message")
               or "Edgar-Login fehlgeschlagen.")
        log.warning("LucaNet-Import fehlgeschlagen (%s): %s", company_code, msg)
        log_row = LEPackageLucaNetImport(
            company_code=company_code, fiscal_year=fiscal_year,
            status="error", message=msg, imported_by=imported_by)
        db.add(log_row); db.commit()
        return {"ok": False, "message": msg,
                "imported_at": log_row.imported_at.isoformat()}

    # Login OK → Daten per Edgar-Servlet abrufen
    sid = edgar.session_id
    fy  = fiscal_year
    sd  = f"01.01.{fy}"
    ed  = f"31.12.{fy}"

    # OID + lokale Währung aus Mapping-Tabellen
    import urllib.parse as _uparse
    _q  = _uparse.quote
    org_raw  = LN_COMPANY_OID.get(company_code,
               LN_COMPANY_OID.get(company_code.lstrip("0"), ""))
    if not org_raw:
        log.warning("LucaNet-Import: company '%s' hat keine OID-Zuordnung in LN_COMPANY_OID "
                    "— Fallback auf CATENSYS Germany (0435)!", company_code)
        org_raw = "2407717"
    org_oid  = f"ln:goto/LNFC/{ln_db}?oid={org_raw}"
    rev_oid  = f"ln:goto/LNFC/{ln_db}?oid=2409240"   # Revenues-Kontrollposition (global)
    currency = ln_company_currency(company_code)       # lokale Währung je Gesellschaft

    log.info("LucaNet-Import: company=%s → oid=%s currency=%s db=%s",
             company_code, org_raw, currency, ln_db)

    # =@Lucanet()-Parameterformat — URI-OIDs + rohe OIDs + ISO-Datum als Fallback
    _base    = f"sessionID={sid}"
    rev_raw  = "2409240"
    fy_prev  = str(int(fy) - 1)   # Vorjahr als Fallback
    sd_prev  = f"01.01.{fy_prev}"
    ed_prev  = f"31.12.{fy_prev}"
    # Gesellschaftsnummer als alternativer oe-Wert (nicht OID, sondern Code)
    co_short = company_code.lstrip("0") or company_code   # "0435" → "435"

    # ══ Session-Initialisierung: Auswertungsmodell öffnen (XLAM-Schritt 2) ════
    # Der EDGAR-Servlet braucht nach Login noch einen "Öffnen"-Aufruf für das
    # Auswertungsmodell, bevor Positionsdaten abgerufen werden können.
    # Ohne diesen Schritt → OK + _ENDE_ für ALLE Daten-Queries.
    if _edgar_oe_candidate:
        _init_params = [
            ("openBericht",          _edgar_oe_candidate),
            ("open",                 _edgar_oe_candidate),
            ("openAuswertung",       _edgar_oe_candidate),
            ("openModel",            _edgar_oe_candidate),
            ("openReport",           _edgar_oe_candidate),
            ("selectBericht",        _edgar_oe_candidate),
            ("loadBericht",          _edgar_oe_candidate),
            ("initBericht",          _edgar_oe_candidate),
            ("berichtOeffnen",       _edgar_oe_candidate),
            ("auswertung",           _edgar_oe_candidate),
        ]
        for _ip_name, _ip_val in _init_params:
            try:
                _init_url = (f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}"
                             f"?modelkey={_uparse.quote(ln_db)}&uilocale=en"
                             f"&sessionID={_uparse.quote(sid)}"
                             f"&{_ip_name}={_ip_val}")
                _r_init = edgar._sess.get(_init_url, timeout=(5, 10))
                _resp_init = _r_init.text[:300]
                log.info("LucaNet Init[%s=%s] → HTTP %d | %s",
                         _ip_name, _ip_val, _r_init.status_code, _resp_init)
                # Wenn Response anders als "OK + _ENDE_" → diese Initalisierung
                # hat etwas bewirkt → Daten-Probe direkt testen
                if _r_init.status_code == 200 and "_ENDE_" not in _r_init.text:
                    log.info("LucaNet Init[%s] → ANDERE Antwort! Teste sofort Datenabruf.", _ip_name)
                    _verify_url = (f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}"
                                   f"?modelkey={_uparse.quote(ln_db)}&uilocale=en"
                                   f"&sessionID={_uparse.quote(sid)}"
                                   f"&datenebene=Ist&oe={org_raw}"
                                   f"&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}")
                    _r_verify = edgar._sess.get(_verify_url, timeout=(10, 20))
                    log.info("LucaNet DataCheck nach Init[%s] → %s", _ip_name, _r_verify.text[:300])
            except Exception as _ie:
                log.debug("LucaNet Init[%s] Fehler: %s", _ip_name, _ie)

    # ── Discovery-Probes: Server nach Berichten/Schema fragen ─────────────────
    # Wenn eines davon KEIN "OK + _ENDE_" zurückgibt → wertvolle Serverinfo
    # Auch Sentinel-Probe mit ungültigem Befehl um Server-Verhalten zu verstehen
    _DISCOVERY_PROBES = [
        f"{_base}&listBerichte",
        f"{_base}&listAuswertungen",
        f"{_base}&listReports",
        f"{_base}&getBerichte",
        f"{_base}&getReports",
        f"{_base}&catalog",
        f"{_base}&schema",
        f"{_base}&help",
        f"{_base}&info",
        f"{_base}&mode=info",
        f"{_base}&listStichwort",
        f"{_base}&listBerichtsschluessel",
        f"{_base}&getBerichtsschluessel",
        f"{_base}&listOE",
        f"{_base}&getOE",
        # Sentinel: absichtlich ungültiger Befehl — unterscheidet "kein Ergebnis" vs "unknown command"
        f"{_base}&INVALID_COMMAND_SENTINEL_XYZ123=test",
    ]
    for _dp in _DISCOVERY_PROBES:
        for _locale in ("en", "de"):
            try:
                _dp_url = (f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}"
                           f"?modelkey={_uparse.quote(ln_db)}&uilocale={_locale}&{_dp}")
                _dp_r = edgar._sess.get(_dp_url, timeout=(5, 10))
                _full_body = _dp_r.text   # VOLLSTÄNDIG speichern
                _is_empty = "_ENDE_" in _full_body and len(_full_body) < 400
                if not _is_empty:
                    log.info("LucaNet Discovery[%s|%s] → HTTP %d | VOLL: %s",
                             _dp.split("&", 1)[1] if "&" in _dp else _dp,
                             _locale, _dp_r.status_code, repr(_full_body[:1200]))
                else:
                    log.debug("LucaNet Discovery[%s|%s] → empty",
                              _dp.split("&", 1)[1] if "&" in _dp else _dp, _locale)
            except Exception as _dpe:
                log.debug("LucaNet Discovery error [%s]: %s", _locale, _dpe)
    log.info("LucaNet Discovery-Probes abgeschlossen (%d×2 locale) — "
             "interessante Antworten oben geloggt.", len(_DISCOVERY_PROBES))

    # Aus edgar.config extrahierter Berichtsschlüssel ganz vorne (höchste Priorität)
    _extra_stichwort_probes: list[str] = []
    if _edgar_stichwort_from_config:
        _sk = _edgar_stichwort_from_config
        _extra_stichwort_probes += [
            f"{_base}&stichwort={_sk}&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
            f"{_base}&stichwort={_sk}&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd_prev}&enddatum={ed_prev}&waehrung={currency}",
            f"{_base}&stichwort={_sk}&datenebene=Ist&oe={_q(org_oid)}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
            f"{_base}&stichwort={_sk}&datenebene=Ist&oe={org_raw}",
            f"{_base}&stichwort={_sk}",
        ]

    # ── uilocale=de Basis-Parameter (mit /locale/-Prefix im sessionID-Param) ──
    _base_de = f"sessionID={sid}"   # gleicher sid, aber Requests laufen mit uilocale=de
    # Hinweis: _base_de wird bei Requests via _locale_probes als uilocale=de übergeben

    DATA_PROBES = _extra_stichwort_probes + [
        # ── GJ aktuell: OID als URI (DE/EN) ──────────────────────────────────
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=Konzern+%28UKV%29&oe={_q(org_oid)}&konto={_q(rev_oid)}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&keyword=Fin&datalevel=Ist&valuationlevel=Konzern+%28UKV%29&orgelement={_q(org_oid)}&account={_q(rev_oid)}&periodicity=M&startdate={sd}&enddate={ed}&currency={currency}",
        # Rohe OID-Zahlen (DE/EN)
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=Konzern+%28UKV%29&oe={org_raw}&konto={rev_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&keyword=Fin&datalevel=Ist&valuationlevel=Konzern+%28UKV%29&orgelement={org_raw}&account={rev_raw}&periodicity=M&startdate={sd}&enddate={ed}&currency={currency}",
        # Ohne konto (alle Positionen) — breiteste GJ-Abfrage
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=Konzern+%28UKV%29&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&keyword=Fin&datalevel=Ist&valuationlevel=Konzern+%28UKV%29&orgelement={org_raw}&periodicity=M&startdate={sd}&enddate={ed}&currency={currency}",
        # HB I (UKV) Einzelgesellschaft
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=HB+I+%28UKV%29&oe={org_raw}&konto={rev_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&keyword=Fin&datalevel=Ist&valuationlevel=HB+I+%28UKV%29&orgelement={org_raw}&account={rev_raw}&periodicity=M&startdate={sd}&enddate={ed}&currency={currency}",
        # HB I ohne konto
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=HB+I+%28UKV%29&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        # ISO-Datumsformat
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=Konzern+%28UKV%29&oe={org_raw}&konto={rev_raw}&periodizitaet=M&startdatum={fy}-01-01&enddatum={fy}-12-31&waehrung={currency}",
        # Plan-Daten GJ aktuell (falls Ist noch nicht gebucht)
        f"{_base}&stichwort=Fin&datenebene=Plan&bewertungsebene=Konzern+%28UKV%29&oe={org_raw}&konto={rev_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&stichwort=Fin&datenebene=Plan&bewertungsebene=HB+I+%28UKV%29&oe={org_raw}&konto={rev_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        # ── GJ Vorjahr (fy-1): häufigste Ursache für leere Antwort ──────────
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=Konzern+%28UKV%29&oe={org_raw}&konto={rev_raw}&periodizitaet=M&startdatum={sd_prev}&enddatum={ed_prev}&waehrung={currency}",
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=HB+I+%28UKV%29&oe={org_raw}&konto={rev_raw}&periodizitaet=M&startdatum={sd_prev}&enddatum={ed_prev}&waehrung={currency}",
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=Konzern+%28UKV%29&oe={org_raw}&periodizitaet=M&startdatum={sd_prev}&enddatum={ed_prev}&waehrung={currency}",
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=HB+I+%28UKV%29&oe={org_raw}&periodizitaet=M&startdatum={sd_prev}&enddatum={ed_prev}&waehrung={currency}",
        f"{_base}&keyword=Fin&datalevel=Ist&valuationlevel=Konzern+%28UKV%29&orgelement={org_raw}&account={rev_raw}&periodicity=M&startdate={sd_prev}&enddate={ed_prev}&currency={currency}",
        f"{_base}&keyword=Fin&datalevel=Ist&valuationlevel=Konzern+%28UKV%29&orgelement={org_raw}&periodicity=M&startdate={sd_prev}&enddate={ed_prev}&currency={currency}",
        # ── Ohne oe-Filter (Discovery: globale Daten) ─────────────────────────
        f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=Konzern+%28UKV%29&konto={rev_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&stichwort=Fin&datenebene=Ist&konto={rev_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&stichwort=Fin&datenebene=Ist&konto={rev_raw}&periodizitaet=M&startdatum={sd_prev}&enddatum={ed_prev}&waehrung={currency}",
        # ── Andere stichwort-Werte (breit gestreut) ───────────────────────────
        *[f"{_base}&stichwort={_sk}&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}"
          for _sk in ("GuV","Bilanz","BWA","FIN","GUV","BILANZ",
                      "Cashflow","CF","Cash","IC","Konsolidierung",
                      "Reporting","REPORTING","Notes","NOTE","Anhang",
                      "IFRS","HGB","Annual","PL","BS","IS","CG",
                      "CATENSYS","CAT","Konzern","ALL","ALL_DATA",
                      "FinanzAnalyse","Jahresabschluss","JAB")],
        f"{_base}&stichwort=GuV&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd_prev}&enddatum={ed_prev}&waehrung={currency}",
        # ── Minimale Probe ohne oe/konto/dates ────────────────────────────────
        f"{_base}&oe={org_raw}&konto={rev_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&stichwort=Fin&oe={org_raw}",
        f"{_base}&stichwort=Fin",
        # ── NEU: Englische Parameterwerte (CFP Add-In Stil, uilocale=en) ──────
        # CFP Add-In nutzt "Actual" statt "Ist", "Data imports" statt "Konzern (UKV)"
        f"{_base}&stichwort=fin&datenebene=Actual&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&stichwort=fin&datenebene=Actual&bewertungsebene=Data+imports&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&stichwort=fin&datenebene=Actual&oe={org_raw}&konto={rev_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&stichwort=fin&datenebene=Actual&oe={_q(org_oid)}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&stichwort=fin&datenebene=Actual&oe={org_raw}",
        f"{_base}&stichwort=fin&datenebene=Actual",
        f"{_base}&stichwort=stat&datenebene=Actual&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&stichwort=fin",  # absolut minimal
        # ── Auswertungsmodell-OID als stichwort (edgar.config-Wert = Report-Modell) ─
        # Hypothese: stichwort ist kein Text-Keyword sondern eine OID-Zahl
        *([f"{_base}&stichwort={_edgar_oe_candidate}&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
           f"{_base}&stichwort={_edgar_oe_candidate}&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd_prev}&enddatum={ed_prev}&waehrung={currency}",
           f"{_base}&stichwort={_edgar_oe_candidate}&datenebene=Ist&oe={org_raw}",
           f"{_base}&stichwort={_edgar_oe_candidate}&oe={org_raw}",
           f"{_base}&stichwort={_edgar_oe_candidate}",
           # bericht / auswertungsmodell als eigener Parameter
           f"{_base}&bericht={_edgar_oe_candidate}&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
           f"{_base}&auswertungsmodell={_edgar_oe_candidate}&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
           f"{_base}&berichtsmodell={_edgar_oe_candidate}&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
           f"{_base}&modell={_edgar_oe_candidate}&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
           ] if _edgar_oe_candidate else []),
        # ── Minimal: nur oe + date, kein stichwort ────────────────────────────
        f"{_base}&datenebene=Ist&oe={org_raw}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&datenebene=Ist&oe={org_raw}&periodizitaet=J&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&datenebene=Ist&oe={org_raw}&startdatum={sd}&enddatum={ed}",
        # ── oe als Gesellschaftsnummer (nicht OID) ─────────────────────────────
        f"{_base}&stichwort=Fin&datenebene=Ist&oe={company_code}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&stichwort=Fin&datenebene=Ist&oe={co_short}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&datenebene=Ist&oe={company_code}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        f"{_base}&datenebene=Ist&oe={co_short}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
        # ── getTableValues + period=YYYYMMDD (XLAM-Hint aus Code-Kommentar) ───
        # Möglicherweise der echte XLAM-URL-Stil: Flag-Param + ISO-Einzeldatum
        f"{_base}&getTableValues&oe={org_raw}&period={fy}1231&waehrung={currency}",
        f"{_base}&getTableValues&oe={org_raw}&period={fy}1231",
        f"{_base}&getTableValues&period={fy}1231",
        f"{_base}&getValues&oe={org_raw}&period={fy}1231&waehrung={currency}",
        f"{_base}&getData&oe={org_raw}&period={fy}1231&waehrung={currency}",
        f"{_base}&export&oe={org_raw}&period={fy}1231&waehrung={currency}",
        # Ohne &-Flag, nur als Wert
        f"{_base}&action=getTableValues&oe={org_raw}&period={fy}1231&waehrung={currency}",
        f"{_base}&action=getData&oe={org_raw}&period={fy}1231&waehrung={currency}",
        # Vorjahr
        f"{_base}&getTableValues&oe={org_raw}&period={fy_prev}1231&waehrung={currency}",
    ]
    # ── edgar.config OID als Fallback-oe (Modell-Root → Konzern-Daten) ─────────
    # NACH company-spezifischen Probes: Root-OID gibt Konzern-Gesamt, nicht Einzelgesellschaft
    if _edgar_oe_candidate and _edgar_oe_candidate != org_raw:
        DATA_PROBES = DATA_PROBES + [
            f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=Konzern+%28UKV%29&oe={_edgar_oe_candidate}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
            f"{_base}&stichwort=Fin&datenebene=Ist&oe={_edgar_oe_candidate}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
            f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=HB+I+%28UKV%29&oe={_edgar_oe_candidate}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
            f"{_base}&stichwort=GuV&datenebene=Ist&oe={_edgar_oe_candidate}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
            f"{_base}&stichwort=Bilanz&datenebene=Ist&oe={_edgar_oe_candidate}&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}",
            f"{_base}&stichwort=Fin&oe={_edgar_oe_candidate}",
            f"{_base}&stichwort=Fin&datenebene=Ist&bewertungsebene=Konzern+%28UKV%29&oe={_edgar_oe_candidate}&periodizitaet=M&startdatum={sd_prev}&enddatum={ed_prev}&waehrung={currency}",
            f"{_base}&stichwort=Fin&datenebene=Ist&oe={_edgar_oe_candidate}&periodizitaet=M&startdatum={sd_prev}&enddatum={ed_prev}&waehrung={currency}",
        ]

    raw_body     = ""
    data_probe   = ""
    data_ok      = False
    working_qs   = ""    # probe-QS der funktioniert hat (für full-fetch)
    probe_results: list[dict] = []  # Debug-Log aller Probes

    # DATA_PROBES laufen mit uilocale=en; zusätzlich erste 15 Probes auch mit uilocale=de
    _LOCALES_FOR_PROBES = ["en"] * len(DATA_PROBES)
    # Ersten 15 Probes auch auf Deutsch testen
    _DE_PROBES = [(p, "de") for p in DATA_PROBES[:15]]
    _ALL_PROBE_RUNS = ([(p, "en") for p in DATA_PROBES] + _DE_PROBES)

    for probe_qs, _probe_locale in _ALL_PROBE_RUNS:
        try:
            url = (f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}"
                   f"?modelkey={_uparse.quote(ln_db)}&uilocale={_probe_locale}&{probe_qs}")
            r = edgar._sess.get(url, timeout=(10, 30), allow_redirects=True)
            body = r.text
            # VOLLSTÄNDIG loggen falls Antwort ungewöhnlich (nicht nur OK+_ENDE_)
            _body_unusual = "_ENDE_" not in body or len(body) > 400
            if _body_unusual:
                log.info("LucaNet DataProbe[%s|%s] UNGEWÖHNLICH → HTTP %d | %s",
                         probe_qs[:70], _probe_locale, r.status_code, repr(body[:1500]))
            # Prüfe auf EdgarResponse mit Daten (mehr als nur OK + UUID + _ENDE_)
            rows = _re.findall(r'<tr[^>]*>(.*?)</tr>', body, _re.DOTALL | _re.IGNORECASE)
            non_trivial = [row for row in rows
                           if not _re.search(r'OK|_ENDE_|[0-9a-f]{8}-[0-9a-f]{4}', row, _re.I)]
            probe_results.append({"qs": f"[{_probe_locale}] " + probe_qs[:70],
                                   "status": r.status_code,
                                   "rows": len(rows), "non_trivial": len(non_trivial)})
            if r.status_code == 200 and len(non_trivial) >= 1:
                raw_body   = body
                data_probe = probe_qs.split("&")[1]  # erster Parameter nach sessionID
                working_qs = probe_qs
                data_ok    = True
                break
            # auch kurze Antworten merken (für Debug)
            if not raw_body and r.status_code == 200:
                raw_body = body[:800]
        except Exception as _e:
            probe_results.append({"qs": f"[{_probe_locale}] " + probe_qs[:70],
                                   "status": 0, "error": str(_e)[:100]})
            raw_body = str(_e)[:200]
            continue

    # ── Wenn Probe mit konto= funktioniert: full-fetch OHNE konto für alle Positionen ──
    if data_ok and "konto=" in working_qs and len(_re.findall(r'<tr', raw_body)) < 20:
        full_qs = _re.sub(r'&konto=[^&]*', '', working_qs)
        try:
            full_url = (f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}"
                        f"?modelkey={_uparse.quote(ln_db)}&uilocale=en&{full_qs}")
            r_full = edgar._sess.get(full_url, timeout=(10, 30), allow_redirects=True)
            if r_full.status_code == 200:
                full_rows = _re.findall(r'<tr[^>]*>(.*?)</tr>', r_full.text, _re.DOTALL | _re.IGNORECASE)
                full_non_trivial = [row for row in full_rows
                                    if not _re.search(r'OK|_ENDE_|[0-9a-f]{8}-[0-9a-f]{4}', row, _re.I)]
                if len(full_non_trivial) >= len(_re.findall(r'<tr', raw_body)):
                    raw_body   = r_full.text
                    data_probe = data_probe + " (full)"
                    log.info("LucaNet full-fetch ohne konto: %d Zeilen", len(full_non_trivial))
        except Exception as _fe:
            log.warning("LucaNet full-fetch fehlgeschlagen: %s", _fe)

    # ── Wenn alle Proben mit ln_db scheitern: auch ohne modelkey + alt-Keys versuchen ──
    if not data_ok:
        extra_mk_variants: list[str] = [""]  # leer = kein modelkey in URL
        if ln_db_alt:
            extra_mk_variants.append(ln_db_alt)
        # db_name-Fallback (falls _mk gesetzt war und nun ln_db != catensys)
        if "catensys" not in extra_mk_variants and "catensys" != ln_db:
            extra_mk_variants.append("catensys")
        for mk_alt in extra_mk_variants:
            if data_ok:
                break
            for _fallback_locale in ("en", "de"):
                if data_ok:
                    break
                mk_part = (f"?modelkey={_uparse.quote(mk_alt)}&uilocale={_fallback_locale}&"
                           if mk_alt else f"?uilocale={_fallback_locale}&")
                for probe_qs in DATA_PROBES[:6]:   # nur die besten 6 Proben wiederholen
                    try:
                        url_alt = f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}{mk_part}{probe_qs}"
                        r_alt = edgar._sess.get(url_alt, timeout=(10, 30), allow_redirects=True)
                        body_alt = r_alt.text
                        rows_alt = _re.findall(r'<tr[^>]*>(.*?)</tr>', body_alt, _re.DOTALL | _re.IGNORECASE)
                        nt_alt = [row for row in rows_alt
                                  if not _re.search(r'OK|_ENDE_|[0-9a-f]{8}-[0-9a-f]{4}', row, _re.I)]
                        probe_results.append({"qs": f"[mk={mk_alt}|{_fallback_locale}] " + probe_qs[:55],
                                              "status": r_alt.status_code, "non_trivial": len(nt_alt)})
                        if r_alt.status_code == 200 and len(nt_alt) >= 1:
                            raw_body   = body_alt
                            data_probe = f"mk={mk_alt or 'NONE'}|{_fallback_locale} " + probe_qs.split("&")[1]
                            working_qs = probe_qs
                            data_ok    = True
                            break
                        if not raw_body and r_alt.status_code == 200:
                            raw_body = body_alt[:800]
                    except Exception as _ae:
                        probe_results.append({"qs": f"[mk={mk_alt}|{_fallback_locale}]",
                                              "status": 0, "error": str(_ae)[:80]})

    # Alle Probes loggen — nur Zusammenfassung (nicht 50 Zeilen)
    _probe_hits  = [p for p in probe_results if p.get("non_trivial", 0) > 0]
    _probe_first5 = [f"{p['qs'][:60]}→{p.get('non_trivial',0)}rows" for p in probe_results[:5]]
    log.info("LucaNet probe_results (%s, %d Probes): erste5=%s; Treffer=%s",
             company_code, len(probe_results), _probe_first5, _probe_hits or "KEINE")
    # VOLLSTÄNDIGE Raw-Antwort der letzten Probe loggen (damit wir sehen was der Server zurückschickt)
    if not data_ok and raw_body:
        log.info("LucaNet letzte raw_body (vollständig): %s", repr(raw_body[:2000]))

    if data_ok:
        # ── Positionen parsen und in LEReportData speichern ──────────────
        # Erwartetes Format (EdgarResponse HTML-Tabelle):
        # <tr><td>OK</td></tr>
        # <tr><td>{OID}</td><td>{Bezeichnung}</td><td>{Wert_GJ}</td><td>{Wert_VJ}</td></tr>
        # ...
        # <tr><td>_ENDE_</td></tr>
        tds_per_row = []
        for row in _re.findall(r'<tr[^>]*>(.*?)</tr>', raw_body, _re.DOTALL | _re.IGNORECASE):
            cells = _re.findall(r'<td[^>]*>(.*?)</td>', row, _re.DOTALL | _re.IGNORECASE)
            cells = [_re.sub(r'<[^>]+>', '', c).strip() for c in cells]
            if cells:
                tds_per_row.append(cells)

        # P&L-Positionsnamen (zur Klassifizierung report_type)
        _PNL_KEYWORDS = {
            "revenue", "revenues", "cost", "gross profit", "selling", "admin",
            "operational result", "earnings", "net income", "interest", "taxes",
            "exchange", "financial result", "ebit", "ebitda", "depreciation",
            "umsatz", "kosten", "vertrieb", "verwaltung", "zinsen", "steuern",
            "jahresergebnis", "operatives", "finanzergebnis",
        }

        # GJ aus working_qs bestimmen (VOR dem Delete — könnte Vorjahr sein!)
        # Multi-Format: startdatum=DD.MM.YYYY, startdatum=YYYY-MM-DD, startdate=... (EN)
        import re as _re2
        fy_stored = fiscal_year
        _fy_match = (
            _re2.search(r'startdatum=\d{2}\.\d{2}\.(\d{4})', working_qs) or
            _re2.search(r'startdatum=(\d{4})-\d{2}-\d{2}',  working_qs) or
            _re2.search(r'startdate=\d{2}\.\d{2}\.(\d{4})',  working_qs) or
            _re2.search(r'startdate=(\d{4})-\d{2}-\d{2}',   working_qs)
        )
        if _fy_match:
            fy_stored = _fy_match.group(1)

        # Alte Daten löschen — sowohl fiscal_year (angefordert) als auch fy_stored (tatsächlich)
        _fy_del_set = {fiscal_year, fy_stored}
        for _fy_del in _fy_del_set:
            for rtype in ("balance_sheet", "pnl", "edgar"):
                db.query(LEReportData).filter(
                    LEReportData.company_code == company_code,
                    LEReportData.fiscal_year  == _fy_del,
                    LEReportData.report_type  == rtype,
                ).delete(synchronize_session=False)

        for cells in tds_per_row:
            if not cells or cells[0] in ("OK", "_ENDE_"):
                continue
            # UUID-Zeile (Session-ID) überspringen
            if _re.match(r'^[0-9a-f]{8}-', cells[0], _re.I):
                continue
            try:
                oid      = cells[0] if len(cells) > 0 else ""
                position = cells[1] if len(cells) > 1 else ""
                val_str  = cells[2].replace(".", "").replace(",", ".") if len(cells) > 2 else "0"
                val_pv   = cells[3].replace(".", "").replace(",", ".") if len(cells) > 3 else "0"
                value    = float(val_str) if val_str else 0.0
                value_prev = float(val_pv) if val_pv else 0.0
                # report_type aus Positions-Bezeichnung ableiten (Bilanz oder GuV)
                pos_lower = position.lower()
                rtype = "pnl" if any(kw in pos_lower for kw in _PNL_KEYWORDS) else "balance_sheet"
                db.add(LEReportData(
                    company_code=company_code, fiscal_year=fy_stored,
                    report_type=rtype, oid=str(oid), position=str(position),
                    value=value, value_prev=value_prev,
                    currency=currency, period_end=f"31.12.{fy_stored}",   # einheitlich DE-Format
                    imported_by=imported_by,
                ))
                rows_imported += 1
            except (ValueError, IndexError):
                continue
        db.commit()
        ok  = True
        fy_note = f" (GJ {fy_stored})" if fy_stored != fiscal_year else ""
        msg = (f"Edgar-Import OK (via {data_probe}){fy_note}: {rows_imported} Positionen "
               f"importiert. Gesellschaft {company_code}, GJ {fiscal_year}.")
    else:
        # Login war OK, aber Datenabruf lieferte keine parsebaren Positionen.
        ok = True   # Login selbst war erfolgreich

        # ── Diagnose: Cookie-Check + Minimal-Probe ohne sessionID im URL ──────
        _cookies = dict(edgar._sess.cookies)
        log.info("LucaNet-Session-Cookies nach Login: %s",
                 {k: v[:20]+'…' if len(v) > 20 else v for k,v in _cookies.items()})

        # Minimal-Probe: NUR Cookie-Session, keine sessionID im URL (Java HttpSession)
        try:
            _min_url = (f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}"
                        f"?modelkey={_uparse.quote(ln_db)}&uilocale=en"
                        f"&stichwort=Fin")
            log.info("LucaNet Cookie-only Probe URL: %s", _min_url)
            _r_min = edgar._sess.get(_min_url, timeout=(10, 20))
            log.info("LucaNet Cookie-only → HTTP %d | body=%s | headers=%s",
                     _r_min.status_code, _r_min.text[:200],
                     {k:v for k,v in _r_min.headers.items()
                      if 'sarah' in k.lower() or 'content' in k.lower() or 'error' in k.lower()})
        except Exception as _me:
            log.warning("LucaNet Cookie-only Probe Fehler: %s", _me)

        # Discovery: leerer Request (server zeigt was er erwartet)
        try:
            _disc_url = (f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}"
                         f"?modelkey={_uparse.quote(ln_db)}&uilocale=en"
                         f"&sessionID={_uparse.quote(sid)}")
            log.info("LucaNet Discovery-URL (nur sessionID): %s", _disc_url)
            _r_disc = edgar._sess.get(_disc_url, timeout=(10, 20))
            log.info("LucaNet Discovery → HTTP %d | %s", _r_disc.status_code, _r_disc.text[:300])
        except Exception as _de:
            log.warning("LucaNet Discovery Probe Fehler: %s", _de)

        # ── Zweiter Login-Versuch MIT Auswertungsmodell-OID (falls edgar.config gesetzt) ──
        # Hypothese: login ohne Modell-OID → keine Positionen abrufbar
        if _edgar_oe_candidate:
            import requests as _req2
            _ln_user = (conn_cfg.username if conn_cfg else "") or os.getenv("LUCANET_USER", "")
            _ln_pw   = (conn_cfg.password if conn_cfg else "") or os.getenv("LUCANET_PASS", "")
            for _am_param in ("auswertungsmodell", "bericht", "modell", "berichtsmodell"):
                try:
                    _login2_url = (
                        f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}"
                        f"?modelkey={_uparse.quote(ln_db)}&uilocale=en&login"
                        f"&username={_uparse.quote(_ln_user)}"
                        f"&password={_uparse.quote(_ln_pw)}"
                        f"&{_am_param}={_edgar_oe_candidate}"
                    )
                    log.info("LucaNet Login-Test mit %s=%s: %s…", _am_param, _edgar_oe_candidate,
                             _login2_url[:120])
                    _r2 = edgar._sess.get(_login2_url, timeout=(10, 20))
                    log.info("LucaNet Login[%s] → HTTP %d | %s", _am_param,
                             _r2.status_code, _r2.text[:200])
                    # Wenn neue SID in Antwort → auch Datenabruf testen
                    import re as _re3
                    _sid2_m = _re3.search(
                        r'<td>([0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})</td>',
                        _r2.text, _re3.IGNORECASE)
                    if _sid2_m:
                        _sid2 = _sid2_m.group(1)
                        log.info("LucaNet Login[%s] lieferte neue SID %s… — teste Datenabruf",
                                 _am_param, _sid2[:8])
                        _test2_url = (
                            f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}"
                            f"?modelkey={_uparse.quote(ln_db)}&uilocale=en"
                            f"&sessionID={_uparse.quote(_sid2)}"
                            f"&datenebene=Ist&oe={org_raw}"
                            f"&periodizitaet=M&startdatum={sd}&enddatum={ed}&waehrung={currency}"
                        )
                        _r2d = edgar._sess.get(_test2_url, timeout=(10, 20))
                        log.info("LucaNet Daten[%s,SID2] → HTTP %d | %s",
                                 _am_param, _r2d.status_code, _r2d.text[:300])
                except Exception as _l2e:
                    log.warning("LucaNet Login2[%s] Fehler: %s", _am_param, _l2e)

        # Erste vollständige Probe-URL loggen (nicht truncated!)
        if DATA_PROBES:
            _full_url_0 = (f"{base_url}{LucaNetEdgarClient.SERVLET_PATH}"
                           f"?modelkey={_uparse.quote(ln_db)}&uilocale=en&{DATA_PROBES[0]}")
            log.info("LucaNet Probe[0] vollständige URL: %s", _full_url_0)

        probe_summary = "; ".join(
            f"{p['qs'][:50]}→{p.get('non_trivial',0)}rows"
            for p in probe_results[:8]
        )
        msg = (f"Edgar-Login OK (SID: {sid[:8]}…), aber alle {len(DATA_PROBES)} Proben "
               f"lieferten keine Positionen. Proben-Log: {probe_summary}")
        log.warning("LucaNet-Datenabruf ohne Ergebnis (%s): Cookies=%s letzte Antwort=%s",
                    company_code, list(_cookies.keys()), raw_body[:200])

    edgar.logoff()

    log.info("LucaNet-Import (%s, GJ %s): %s", company_code, fiscal_year, msg)
    log_row = LEPackageLucaNetImport(
        company_code=company_code, fiscal_year=fiscal_year,
        status="ok" if ok else "error", message=msg, imported_by=imported_by)
    db.add(log_row); db.commit()

    return {"ok": ok, "message": msg, "rows_imported": rows_imported,
            "session_id": sid[:8] + "…" if sid else "",
            "data_probe": data_probe,
            "raw_preview": raw_body[:400] if not data_ok else "",
            "imported_at": log_row.imported_at.isoformat()}


# ─── LucaNet Excel-Import ────────────────────────────────────────────────────

# Sheet-Name → report_type Mapping
_LN_SHEET_MAP: dict[str, str] = {
    "Balance Sheet":       "balance_sheet",
    "P&L":                 "pnl",
    "Cashflow(DRS21)":     "cashflow",
    "CFLW":                "cashflow",
    "FAssets":             "fassets",
    "Equity":              "equity",
}

def _parse_lucanet_sheet(ws, report_type: str) -> list[dict]:
    """Liest eine LucaNet-Excel-Seite und gibt die Positionsdaten zurück.
    Struktur: Zeile 1-9 = Parameter, ab Zeile 13 = Daten
    Col A = OID, Col B = Kurzname, Col D = Bezeichnung, Col E = Wert GJ, Col F = Wert VJ
    """
    # Metadaten aus Zeilen 1-9
    meta: dict = {}
    for row in ws.iter_rows(min_row=1, max_row=9, max_col=2, values_only=True):
        if row[0] and row[1] is not None:
            meta[str(row[0])] = row[1]

    # Währung aus Zeile 13 (col E) oder Metadaten
    currency = str(meta.get("Währung", "")).strip() or "CNY"

    # Enddatum → period_end
    period_end = ""
    ed = meta.get("Enddatum")
    if ed:
        try:
            from datetime import datetime as _dt
            if isinstance(ed, _dt):
                period_end = ed.strftime("%Y-%m-%d")
            else:
                period_end = str(ed)[:10]
        except Exception:
            period_end = str(ed)[:10]

    rows_out = []
    for row in ws.iter_rows(min_row=13, max_col=7, values_only=True):
        oid = str(row[0] or "").strip()
        if not oid or not oid.startswith("ln:"):
            continue
        position = str(row[3] or row[1] or "").strip()
        try:
            value = float(row[4] or 0)
        except (TypeError, ValueError):
            value = 0.0
        try:
            value_prev = float(row[5] or 0)
        except (TypeError, ValueError):
            value_prev = 0.0

        rows_out.append({
            "report_type": report_type,
            "oid":         oid,
            "position":    position,
            "value":       value,
            "value_prev":  value_prev,
            "currency":    currency,
            "period_end":  period_end,
        })
    return rows_out


def _detect_xlsm_meta(wb) -> dict:
    """Liest Gesellschaft und Geschäftsjahr aus dem Cover-Sheet eines LucaNet-XLSM.
    Gibt {'company_code': '0436', 'fiscal_year': '2025', 'company_name': '...'} zurück.
    """
    result = {}
    if "Cover" not in wb.sheetnames:
        return result
    ws = wb["Cover"]
    # E20 = VLOOKUP-Ergebnis z.B. '436 CHN' → company_code
    e20 = ws["E20"].value
    if e20:
        raw = str(e20).strip().split()[0]          # '436 CHN' → '436'
        result["company_code"] = raw.zfill(4)      # '436' → '0436'
    # E25 = Vollständiger Gesellschaftsname
    e25 = ws["E25"].value
    if e25:
        result["company_name"] = str(e25).strip().replace("\r\n", " ").replace("\n", " ")
    # E17 = Enddatum 31.12.2025 → fiscal_year '2025'
    e17 = ws["E17"].value
    if e17:
        from datetime import datetime as _dt
        if isinstance(e17, _dt):
            result["fiscal_year"] = str(e17.year)
        else:
            s = str(e17).strip()
            # DD.MM.YYYY oder YYYY-MM-DD
            for fmt in ("%d.%m.%Y", "%Y-%m-%d"):
                try:
                    result["fiscal_year"] = str(_dt.strptime(s[:10], fmt).year)
                    break
                except ValueError:
                    pass
    return result


@app.post("/le-package/lucanet-excel-import", tags=["LE-Package"])
def le_lucanet_excel_import(
    company_code: str = "",
    fiscal_year:  str = "",
    imported_by:  str = "",
    file: UploadFile = File(...),
    db:   Session = Depends(get_db),
):
    """Importiert LucaNet-Positionsdaten aus einer Excel-Datei (.xlsm/.xlsx).
    company_code und fiscal_year werden automatisch aus dem Cover-Sheet erkannt
    wenn nicht angegeben. Löscht vorhandene Daten und ersetzt sie."""
    import io
    try:
        import openpyxl
    except ImportError:
        raise HTTPException(500, "openpyxl nicht installiert (pip install openpyxl)")

    if not file.filename or not file.filename.lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(400, "Nur .xlsx oder .xlsm Dateien erlaubt.")

    contents = file.file.read()
    try:
        wb = openpyxl.load_workbook(io.BytesIO(contents), data_only=True, keep_vba=False)
    except Exception as e:
        raise HTTPException(400, f"Excel-Datei konnte nicht geöffnet werden: {e}")

    # Metadaten aus Cover-Sheet lesen (Gesellschaft + GJ)
    detected = _detect_xlsm_meta(wb)
    if not company_code:
        company_code = detected.get("company_code", "")
    if not fiscal_year:
        fiscal_year = detected.get("fiscal_year", "2025")
    if not company_code:
        raise HTTPException(422, "Gesellschaftscode konnte nicht aus der Datei erkannt werden. "
                                 "Bitte company_code als Parameter übergeben.")

    # Alle passenden Sheets verarbeiten
    all_rows: list[dict] = []
    sheets_found: list[str] = []
    for sheet_name, report_type in _LN_SHEET_MAP.items():
        if sheet_name in wb.sheetnames:
            parsed = _parse_lucanet_sheet(wb[sheet_name], report_type)
            if parsed:
                all_rows.extend(parsed)
                sheets_found.append(f"{sheet_name}({len(parsed)})")

    if not all_rows:
        raise HTTPException(422, "Keine LucaNet-Positionsdaten gefunden. "
                                 "Bitte eine vom LucaNet Add-in befüllte Datei hochladen.")

    # Bestehende Daten ersetzen
    db.query(LEReportData).filter(
        LEReportData.company_code == company_code,
        LEReportData.fiscal_year  == fiscal_year,
    ).delete()

    now = datetime.utcnow()
    for r in all_rows:
        db.add(LEReportData(
            company_code = company_code,
            fiscal_year  = fiscal_year,
            report_type  = r["report_type"],
            oid          = r["oid"],
            position     = r["position"],
            value        = r["value"],
            value_prev   = r["value_prev"],
            currency     = r["currency"],
            period_end   = r["period_end"],
            imported_by  = imported_by,
            imported_at  = now,
        ))

    # Import-Log
    db.add(LEPackageLucaNetImport(
        company_code = company_code,
        fiscal_year  = fiscal_year,
        status       = "ok",
        message      = (f"Excel-Import OK: {', '.join(sheets_found)} "
                        f"| {len(all_rows)} Positionen | {file.filename}"),
        imported_by  = imported_by,
    ))
    db.commit()

    return {
        "ok":               True,
        "rows":             len(all_rows),
        "sheets":           sheets_found,
        "company_code":     company_code,
        "fiscal_year":      fiscal_year,
        "company_name":     detected.get("company_name", ""),
        "auto_detected":    bool(detected),
        "message":          f"{len(all_rows)} Positionen aus {len(sheets_found)} Sheets importiert "
                            f"(Gesellschaft {company_code}, GJ {fiscal_year}).",
    }


# ─── LucaNet SQL-Server Konfiguration & Import ───────────────────────────────

def _ln_sql_read_schema(con) -> dict[str, list[str]]:
    """Liest INFORMATION_SCHEMA → {Tabellenname: [Spalte1, Spalte2, ...]}."""
    cur = con.cursor()
    cur.execute("""
        SELECT TABLE_NAME, COLUMN_NAME
        FROM INFORMATION_SCHEMA.COLUMNS
        WHERE TABLE_NAME LIKE 'EXP[_]%'
           OR TABLE_NAME IN ('Prefix', 'MetaInfo')
        ORDER BY TABLE_NAME, ORDINAL_POSITION
    """)
    result: dict[str, list[str]] = {}
    for tbl, col in cur.fetchall():
        result.setdefault(tbl, []).append(col)
    return result


def _ln_find_col(cols: list[str], *keywords: str) -> str:
    """Findet erste Spalte die eines der Keywords enthält (case-insensitive).
    Gibt erste Spalte zurück falls kein Treffer."""
    for kw in keywords:
        kl = kw.lower()
        for c in cols:
            if kl in c.lower():
                return c
    return cols[0] if cols else ""


def _ln_read_table(cur, table: str, cols: list[str]) -> list[dict]:
    """Liest gesamte Tabelle als Liste von Dicts."""
    if not cols:
        return []
    cur.execute(f"SELECT * FROM dbo.[{table}]")
    return [dict(zip(cols, row)) for row in cur.fetchall()]


def _ln_sql_connect(cfg: "LucaNetSqlConfig"):
    """Baut eine pyodbc-Verbindung zur LucaNet-Export-DB auf."""
    try:
        import pyodbc  # type: ignore
    except ImportError:
        raise HTTPException(500, "pyodbc nicht installiert. Bitte 'pip install pyodbc' ausführen.")
    cs = (
        f"DRIVER={{{cfg.driver}}};"
        f"SERVER={cfg.server},{cfg.port};"
        f"DATABASE={cfg.database};"
        f"UID={cfg.username};"
        f"PWD={cfg.password};"
        "TrustServerCertificate=yes;"
        "Encrypt=yes;"
    )
    try:
        return pyodbc.connect(cs, timeout=10)
    except Exception as e:
        raise HTTPException(502, f"SQL-Server Verbindung fehlgeschlagen: {e}")


@app.get("/le-package/lucanet-sql-config", tags=["LE-Package"])
def le_ln_sql_config_get(db: Session = Depends(get_db)):
    """Liefert die gespeicherte SQL-Server-Konfiguration (Passwort maskiert)."""
    cfg = db.get(LucaNetSqlConfig, 1)
    if not cfg:
        return {"server": "", "port": 1433, "database": "Catensys_LucaNet_Export",
                "username": "", "password_set": False,
                "driver": "ODBC Driver 17 for SQL Server"}
    return {
        "server":       cfg.server,
        "port":         cfg.port,
        "database":     cfg.database,
        "username":     cfg.username,
        "password_set": bool(cfg.password),
        "driver":       cfg.driver,
        "updated_by":   cfg.updated_by,
        "updated_at":   cfg.updated_at.isoformat() if cfg.updated_at else "",
    }


@app.post("/le-package/lucanet-sql-config", tags=["LE-Package"])
def le_ln_sql_config_save(payload: LucaNetSqlConfigIn, db: Session = Depends(get_db)):
    """Speichert die SQL-Server-Konfiguration."""
    cfg = db.get(LucaNetSqlConfig, 1)
    if not cfg:
        cfg = LucaNetSqlConfig(id=1)
        db.add(cfg)
    cfg.server     = payload.server
    cfg.port       = payload.port
    cfg.database   = payload.database
    cfg.username   = payload.username
    if payload.password:           # leer = nicht überschreiben
        cfg.password = payload.password
    cfg.driver     = payload.driver or "ODBC Driver 17 for SQL Server"
    cfg.updated_by = payload.updated_by
    cfg.updated_at = datetime.utcnow()
    db.commit()
    return {"ok": True, "message": "SQL-Konfiguration gespeichert."}


@app.post("/le-package/lucanet-sql-test", tags=["LE-Package"])
def le_ln_sql_test(db: Session = Depends(get_db)):
    """Testet die SQL-Server-Verbindung und listet verfügbare EXP_* Tabellen."""
    cfg = db.get(LucaNetSqlConfig, 1)
    if not cfg or not cfg.server:
        raise HTTPException(400, "Keine SQL-Konfiguration gespeichert.")
    con = _ln_sql_connect(cfg)
    try:
        cur = con.cursor()
        cur.execute("""
            SELECT TABLE_NAME
            FROM INFORMATION_SCHEMA.TABLES
            WHERE TABLE_TYPE='BASE TABLE' AND TABLE_NAME LIKE 'EXP_%'
            ORDER BY TABLE_NAME
        """)
        tables = [r[0] for r in cur.fetchall()]
        # Kurze Zeilenzahl aus EXP_Facts
        facts_count = None
        if "EXP_Facts" in tables:
            cur.execute("SELECT COUNT(*) FROM dbo.EXP_Facts")
            facts_count = cur.fetchone()[0]
        return {"ok": True, "tables": tables, "facts_rows": facts_count,
                "message": f"Verbindung OK — {len(tables)} EXP-Tabellen gefunden."}
    finally:
        con.close()


@app.get("/le-package/lucanet-sql-schema", tags=["LE-Package"])
def le_ln_sql_schema(db: Session = Depends(get_db)):
    """Liest Spaltennamen aller EXP_* Tabellen + 3 Beispielzeilen aus EXP_Facts."""
    cfg = db.get(LucaNetSqlConfig, 1)
    if not cfg or not cfg.server:
        raise HTTPException(400, "Keine SQL-Konfiguration gespeichert.")
    con = _ln_sql_connect(cfg)
    try:
        cur = con.cursor()
        schema: dict = {}
        cur.execute("""
            SELECT TABLE_NAME, COLUMN_NAME, DATA_TYPE
            FROM INFORMATION_SCHEMA.COLUMNS
            WHERE TABLE_NAME LIKE 'EXP_%'
            ORDER BY TABLE_NAME, ORDINAL_POSITION
        """)
        for tbl, col, dtype in cur.fetchall():
            schema.setdefault(tbl, []).append({"column": col, "type": dtype})
        # Beispielzeilen EXP_Facts
        sample = []
        if "EXP_Facts" in schema:
            cur.execute("SELECT TOP 3 * FROM dbo.EXP_Facts")
            cols = [c[0] for c in cur.description]
            for row in cur.fetchall():
                sample.append(dict(zip(cols, row)))
        return {"ok": True, "schema": schema, "facts_sample": sample}
    finally:
        con.close()


# Mapping: LucaNet AccountType/Prefix → report_type
_LN_ACCOUNT_TYPE_MAP: dict[str, str] = {
    "BS":  "balance_sheet",
    "PL":  "pnl",
    "CF":  "cashflow",
    "EQ":  "equity",
    "FA":  "fassets",
}


@app.post("/le-package/lucanet-sql-import", tags=["LE-Package"])
def le_ln_sql_import(
    company_code:     str  = "",      # leer = alle Gesellschaften importieren
    fiscal_year:      str  = "2025",
    data_level:       str  = "Ist",
    adjustment_level: str  = "",      # Bewertungsebene, z.B. "Konzern (UKV)"
    workspace:        str  = "",
    imported_by:      str  = "",
    db:               Session = Depends(get_db),
):
    """Importiert LucaNet-Finanzdaten direkt aus dem SQL-Server (schema-first, kein JOIN).
    company_code leer = alle Gesellschaften. Löscht vorhandene Daten und ersetzt sie."""
    cfg = db.get(LucaNetSqlConfig, 1)
    if not cfg or not cfg.server:
        raise HTTPException(400, "Keine SQL-Server-Konfiguration gespeichert.")

    con = _ln_sql_connect(cfg)
    try:
        cur = con.cursor()

        # ── 1. Schema lesen (keine Spaltenannahmen) ───────────────────────
        schema = _ln_sql_read_schema(con)

        # Spaltennamen aller relevanten Tabellen
        org_cols  = schema.get("EXP_OrganisationStructure", [])
        acc_cols  = schema.get("EXP_AccountStructure", [])
        per_cols  = schema.get("EXP_Period", [])
        dl_cols   = schema.get("EXP_DataLevel", [])
        ws_cols   = schema.get("EXP_Workspace", [])
        fct_cols  = schema.get("EXP_Facts", [])
        pre_cols  = schema.get("Prefix", [])

        if not fct_cols:
            raise HTTPException(500, "Tabelle EXP_Facts nicht gefunden oder leer.")

        # Key-Spalten der Dimensionstabellen (erste Spalte = PK)
        org_key = org_cols[0] if org_cols else ""
        acc_key = acc_cols[0] if acc_cols else ""
        per_key = per_cols[0] if per_cols else ""
        dl_key  = dl_cols[0]  if dl_cols  else ""
        ws_key  = ws_cols[0]  if ws_cols  else ""
        pre_key = pre_cols[0] if pre_cols else ""

        # Name-Spalten (Fallback auf zweite Spalte)
        org_name = _ln_find_col(org_cols, "name", "bezeichn"); org_name = org_name or (org_cols[1] if len(org_cols)>1 else org_key)
        org_code = _ln_find_col(org_cols, "code", "kuerz", "short")
        acc_name = _ln_find_col(acc_cols, "name", "bezeichn"); acc_name = acc_name or (acc_cols[1] if len(acc_cols)>1 else acc_key)
        acc_code = _ln_find_col(acc_cols, "code", "kuerz", "short", "nummer")
        per_name = _ln_find_col(per_cols, "name", "bezeichn"); per_name = per_name or (per_cols[1] if len(per_cols)>1 else per_key)
        per_end  = _ln_find_col(per_cols, "end", "ende", "bis", "stop")
        per_start= _ln_find_col(per_cols, "start", "begin", "von")
        dl_name  = _ln_find_col(dl_cols,  "name", "bezeichn"); dl_name  = dl_name  or (dl_cols[1]  if len(dl_cols)>1  else dl_key)
        ws_name  = _ln_find_col(ws_cols,  "name", "bezeichn"); ws_name  = ws_name  or (ws_cols[1]  if len(ws_cols)>1  else ws_key)
        pre_code = _ln_find_col(pre_cols, "code", "kuerz", "short", "name")

        # Facts-FK-Spalten (enthält Key-Name der Dimensionstabelle)
        fct_org  = _ln_find_col(fct_cols, "organisation", "org")
        fct_acc  = _ln_find_col(fct_cols, "account", "acc", "konto")
        fct_per  = _ln_find_col(fct_cols, "period")
        fct_dl   = _ln_find_col(fct_cols, "datalevel", "data_level", "daten")
        fct_ws   = _ln_find_col(fct_cols, "workspace")
        fct_val  = _ln_find_col(fct_cols, "value", "amount", "wert", "betrag")

        if not all([fct_org, fct_acc, fct_per, fct_val]):
            raise HTTPException(500,
                f"EXP_Facts Spalten nicht erkannt. Gefunden: {fct_cols}")

        # ── 2. Dimensionstabellen in Memory laden ─────────────────────────
        orgs  = {r[org_key]:  r for r in _ln_read_table(cur, "EXP_OrganisationStructure", org_cols)}
        accs  = {r[acc_key]:  r for r in _ln_read_table(cur, "EXP_AccountStructure",      acc_cols)}
        pers  = {r[per_key]:  r for r in _ln_read_table(cur, "EXP_Period",                per_cols)}
        dls   = {r[dl_key]:   r for r in _ln_read_table(cur, "EXP_DataLevel",             dl_cols)}
        pres  = {r[pre_key]:  r for r in _ln_read_table(cur, "Prefix",                    pre_cols)} if pre_cols else {}

        # ── 3. Perioden-Keys für das GJ filtern ───────────────────────────
        fy_int = int(fiscal_year)
        def _year_of(per_row: dict) -> int:
            """Ermittelt GJ aus Perioden-Row."""
            for col in [per_end, per_start, per_name]:
                v = per_row.get(col) if col else None
                if v is None: continue
                s = str(v)
                if fiscal_year in s: return fy_int
                try:
                    from datetime import datetime as _dt
                    if hasattr(v, "year"): return v.year
                    d = _dt.strptime(s[:10], "%Y-%m-%d"); return d.year
                except: pass
            return 0
        per_fy_keys = {k for k, r in pers.items() if _year_of(r) == fy_int}
        if not per_fy_keys:
            per_fy_keys = set(pers.keys())   # Fallback: alle

        # ── 4. DataLevel-Key ermitteln ────────────────────────────────────
        dl_filter_key = None
        if data_level:
            for k, r in dls.items():
                if str(r.get(dl_name, "")).strip().lower() == data_level.strip().lower():
                    dl_filter_key = k; break

        # ── 5. Gesellschaft(en) bestimmen ─────────────────────────────────
        # company_code leer = alle; sonst Suche nach Name/Code
        if company_code:
            cc_lower = company_code.lower().lstrip("0")
            org_filter_keys = {
                k for k, r in orgs.items()
                if cc_lower in str(r.get(org_name, "")).lower()
                or cc_lower in str(r.get(org_code, "")).lower().lstrip("0")
                or company_code in str(r.get(org_code, ""))
            }
            if not org_filter_keys:
                org_filter_keys = set(orgs.keys())  # Fallback: alle
        else:
            org_filter_keys = set(orgs.keys())       # keine Auswahl = alle

        # ── 6. EXP_Facts: Korrekte GROUP BY mit JOIN nach SQL-Muster ──────────
        # EXP_Facts.PeriodID = NVARCHAR "YYYY-MM" | OrgElementID = NVARCHAR "334 FRA"
        # JOIN EXP_AccountStructure für AccountLevel5 als Positionsname (wie SQL-Beispiel)
        org_filter_keys = {k for k in org_filter_keys if k is not None}

        # AccountLevel-Spalte in EXP_AccountStructure (bevorzuge Level5)
        acc_level_col = next(
            (c for c in acc_cols if c.lower() == "accountlevel5"),
            next((c for c in acc_cols if "level" in c.lower()), acc_name)
        )

        # ── Diagnose (einmalig) ───────────────────────────────────────────
        cur.execute("SELECT TOP 3 [PeriodID] FROM dbo.[EXP_Facts]")
        sample_pids = [str(r[0]) for r in cur.fetchall()]
        cur.execute("SELECT DISTINCT TOP 10 [DataLevelName] FROM dbo.[EXP_Facts]")
        sample_dls  = [str(r[0]) for r in cur.fetchall()]
        cur.execute("SELECT DISTINCT TOP 5 [AdjustmentLevelName] FROM dbo.[EXP_Facts]")
        sample_adjs = [str(r[0]) for r in cur.fetchall()]
        log.info("EXP_Facts: PID=%s | DL=%s | Adj=%s | AccLevelCol=%s",
                 sample_pids, sample_dls, sample_adjs, acc_level_col)

        # ── WHERE aufbauen ────────────────────────────────────────────────
        # KEIN Org-Filter in SQL: OrganisationElementID in EXP_Facts ist BIGINT,
        # unsere Keys aus EXP_OrganisationStructure sind NVARCHAR — Typ-Konflikt.
        # → Org-Filterung nach dem Fetch in Python via OrganisationElementName.
        where_parts: list[str] = []
        params: list = []

        # Period: PeriodID ist NVARCHAR "YYYY-MM"
        where_parts.append("Fkt.[PeriodID] LIKE ?")
        params.append(f"{fiscal_year}-%")

        # DataLevel: LIKE (case-insensitive) — findet "Ist", "2025 Ist", "IST" etc.
        if data_level:
            where_parts.append("LOWER(Fkt.[DataLevelName]) LIKE LOWER(?)")
            params.append(f"%{data_level}%")

        # AdjustmentLevel (Bewertungsebene): exakter Match, z.B. "Konzern (UKV)"
        if adjustment_level:
            where_parts.append("Fkt.[AdjustmentLevelName] = ?")
            params.append(adjustment_level)

        where_sql = f"WHERE {' AND '.join(where_parts)}" if where_parts else ""

        # ── GROUP BY + JOIN wie im SQL-Beispiel ──────────────────────────
        sql_agg = (
            f"SELECT Fkt.[{fct_org}], Fkt.[OrganisationElementName], "
            f"Fkt.[{fct_acc}], "
            f"ISNULL(Acs.[{acc_level_col}], Fkt.[ReportElementName]) AS _acc_name, "
            f"SUM(CAST(Fkt.[{fct_val}] AS FLOAT)) AS _val "
            f"FROM dbo.[EXP_Facts] Fkt "
            f"LEFT JOIN dbo.[EXP_AccountStructure] Acs "
            f"    ON Fkt.[{fct_acc}] = Acs.[{acc_key}] "
            f"{where_sql} "
            f"GROUP BY Fkt.[{fct_org}], Fkt.[OrganisationElementName], "
            f"Fkt.[{fct_acc}], ISNULL(Acs.[{acc_level_col}], Fkt.[ReportElementName])"
        )
        log.info("LucaNet SQL-Import: GROUP BY (Org=%d, GJ=%s, DL=%s, Adj=%s, AccLvl=%s)…",
                 len(org_filter_keys), fiscal_year, data_level, adjustment_level, acc_level_col)
        cur.execute(sql_agg, params)
        agg_raw = cur.fetchall()
        log.info("LucaNet SQL-Import: %d Zeilen aggregiert.", len(agg_raw))

        # ── 7. Perioden-Enddatum aus Memory ───────────────────────────────
        def _report_type(prefix_code: str, acc_name_val: str) -> str:
            p = (prefix_code or "").upper()
            n = (acc_name_val or "").upper()
            for k, v in _LN_ACCOUNT_TYPE_MAP.items():
                if p.startswith(k): return v
            if any(x in n for x in ("CASH", "CF", "CASHFLOW")): return "cashflow"
            if any(x in n for x in ("EQUITY", "EK", "EIGENK")): return "equity"
            if any(x in n for x in ("ASSET", "ANLAGE", "FA")):  return "fassets"
            if any(x in n for x in ("P&L", "PL", "GUV", "INCOME")): return "pnl"
            return "balance_sheet"

        max_pe_val = None
        for _, per_row in pers.items():
            if _year_of(per_row) != fy_int: continue
            v = per_row.get(per_end) if per_end else None
            if v and hasattr(v, "year") and (max_pe_val is None or v > max_pe_val):
                max_pe_val = v
        pe_str = max_pe_val.strftime("%Y-%m-%d") if max_pe_val else f"{fiscal_year}-12-31"

        # ── 8. agg dict aus SQL-Ergebnis + Python Org-Filter ────────────────
        import re as _re

        # Org-Namen aus agg_raw vorab sammeln um Org-Filter zu bauen
        # company_code → filter by numeric prefix in OrganisationElementName
        cc_lower = company_code.lower().lstrip("0") if company_code else ""

        agg: dict[tuple, dict] = {}
        for row in agg_raw:
            o_id, o_name_raw, a_id, a_name_raw, val_raw = row
            val    = float(val_raw or 0)
            o_name = str(o_name_raw or o_id)
            a_name = str(a_name_raw or a_id)

            # Org-Code: numerisches Präfix aus Name (z.B. "436 CHN" → "0436")
            m = _re.match(r"(\d+)", o_name.strip())
            o_code = m.group(1) if m else ""

            # Python Org-Filter (company_code leer = alle importieren)
            if cc_lower:
                o_code_lc = o_code.lstrip("0").lower()
                o_name_lc = o_name.lower()
                if cc_lower not in o_name_lc and cc_lower not in o_code_lc:
                    continue  # nicht im Filter → überspringen

            # Prefix für report_type: aus Account-Dict (falls verfügbar)
            acc_row = accs.get(a_id, {})
            a_pre   = str(acc_row.get("PrefixKey", acc_row.get("Prefix", "")) or "")
            if a_pre and a_pre in pres:
                a_pre = str(pres[a_pre].get(pre_code, a_pre) or a_pre)

            agg[(o_id, a_id)] = {
                "value":       val,
                "position":    a_name,
                "report_type": _report_type(a_pre, a_name),
                "period_end":  pe_str,
                "co_name":     o_name,
                "co_code":     o_code,
            }

        if not agg:
            return {"ok": False, "rows": 0,
                    "agg_rows": len(agg_raw),
                    "message": (f"Keine Daten für GJ {fiscal_year} / DataLevel='{data_level}' gefunden. "
                                f"Verfügbare DataLevels: {sample_dls}"),
                    "hint": (f"PeriodID-Sample={sample_pids} | "
                             f"AdjustmentLevels={sample_adjs} | "
                             f"Org-Keys={len(org_filter_keys)} | "
                             f"AccLevelCol={acc_level_col} | "
                             f"PARAMS[0:4]: {params[:4]}")}

        # ── 8. Bestehende Daten löschen und neue speichern ────────────────
        # Betroffene Gesellschaftscodes
        companies_imported: set[str] = set()
        now = datetime.utcnow()

        # Lösche für alle betroffenen Kombis
        affected_co_codes: set[str] = set()
        for (o_key, _), info in agg.items():
            co = info["co_code"] or info["co_name"] or str(o_key)
            # Normalisiere auf 4-stelligen Code
            co_norm = co.zfill(4) if co.isdigit() else co[:8]
            affected_co_codes.add(co_norm)

        for co_c in affected_co_codes:
            db.query(LEReportData).filter(
                LEReportData.company_code == co_c,
                LEReportData.fiscal_year  == fiscal_year,
            ).delete()

        rows_added = 0
        for (o_key, a_key), info in agg.items():
            co = info["co_code"] or info["co_name"] or str(o_key)
            co_norm = co.zfill(4) if co.isdigit() else co[:8]
            companies_imported.add(co_norm)
            db.add(LEReportData(
                company_code = co_norm,
                fiscal_year  = fiscal_year,
                report_type  = info["report_type"],
                oid          = f"sql:{a_key}",
                position     = info["position"],
                value        = info["value"],
                value_prev   = 0.0,
                currency     = "",
                period_end   = info["period_end"],
                imported_by  = imported_by,
                imported_at  = now,
            ))
            rows_added += 1

        cos_str = ", ".join(sorted(companies_imported))
        db.add(LEPackageLucaNetImport(
            company_code = company_code or "ALL",
            fiscal_year  = fiscal_year,
            status       = "ok",
            message      = (f"SQL-Import OK: {rows_added} Positionen | "
                            f"GJ {fiscal_year} | DataLevel={data_level} | "
                            f"Gesellschaften: {cos_str}"),
            imported_by  = imported_by,
        ))
        db.commit()

        return {
            "ok":          True,
            "rows":        rows_added,
            "agg_rows":    len(agg_raw),
            "companies":   sorted(companies_imported),
            "fiscal_year": fiscal_year,
            "data_level":  data_level,
            "message":     (f"{rows_added} Positionen für {len(companies_imported)} Gesellschaft(en) "
                            f"importiert (GJ {fiscal_year}, DataLevel={data_level})."),
        }

    finally:
        con.close()


@app.get("/le-package/lucanet-sql-workspaces", tags=["LE-Package"])
def le_ln_sql_workspaces(db: Session = Depends(get_db)):
    """Listet verfügbare Workspaces, DataLevels und Perioden aus der SQL-DB (schema-first)."""
    cfg = db.get(LucaNetSqlConfig, 1)
    if not cfg or not cfg.server:
        raise HTTPException(400, "Keine SQL-Konfiguration gespeichert.")
    con = _ln_sql_connect(cfg)
    try:
        schema = _ln_sql_read_schema(con)
        cur = con.cursor()

        def _rows(table: str) -> list[dict]:
            return _ln_read_table(cur, table, schema.get(table, []))

        # Workspaces
        ws_rows = _rows("EXP_Workspace")
        ws_cols = schema.get("EXP_Workspace", [])
        ws_key  = _ln_find_col(ws_cols, "key", "id")
        ws_name = _ln_find_col(ws_cols, "name", "bezeichn", "label")
        workspaces = [{"id": str(r.get(ws_key, "")), "name": str(r.get(ws_name, ""))}
                      for r in ws_rows]

        # DataLevels
        dl_rows = _rows("EXP_DataLevel")
        dl_cols = schema.get("EXP_DataLevel", [])
        dl_key  = _ln_find_col(dl_cols, "key", "id")
        dl_name = _ln_find_col(dl_cols, "name", "bezeichn", "label")
        data_levels = [{"id": str(r.get(dl_key, "")), "name": str(r.get(dl_name, ""))}
                       for r in dl_rows]

        # Perioden (neueste 30)
        per_cols = schema.get("EXP_Period", [])
        per_key  = _ln_find_col(per_cols, "key", "id")
        per_name = _ln_find_col(per_cols, "name", "bezeichn")
        per_start= _ln_find_col(per_cols, "start", "begin", "von")
        per_end  = _ln_find_col(per_cols, "end", "ende", "bis")
        per_rows = _rows("EXP_Period")
        # Sortiere absteigend nach End-Datum
        def _pe(r: dict) -> str:
            v = r.get(per_end, "")
            return str(v)[:10] if v else ""
        per_rows_sorted = sorted(per_rows, key=_pe, reverse=True)[:30]
        periods = [{"id": str(r.get(per_key, "")),
                    "name": str(r.get(per_name, "")),
                    "start": str(r.get(per_start, ""))[:10] if r.get(per_start) else "",
                    "end":   _pe(r)} for r in per_rows_sorted]

        # AdjustmentLevels (Bewertungsebenen) direkt aus EXP_Facts
        cur.execute(
            "SELECT DISTINCT [AdjustmentLevelName] FROM dbo.[EXP_Facts] "
            "WHERE [AdjustmentLevelName] IS NOT NULL ORDER BY [AdjustmentLevelName]"
        )
        adjustment_levels = [{"name": str(r[0])} for r in cur.fetchall() if r[0]]

        # Gesellschaften aus EXP_OrganisationStructure
        org_cols = schema.get("EXP_OrganisationStructure", [])
        org_name = _ln_find_col(org_cols, "name", "bezeichn")
        org_rows = _rows("EXP_OrganisationStructure")
        companies = sorted(set(str(r.get(org_name, "")) for r in org_rows if r.get(org_name)))

        return {"ok": True, "workspaces": workspaces, "data_levels": data_levels,
                "adjustment_levels": adjustment_levels,
                "periods": periods, "companies": companies,
                "schema_keys": {t: cols[:5] for t, cols in schema.items()}}
    finally:
        con.close()


@app.get("/le-package/lucanet-data", tags=["LE-Package"])
def le_lucanet_data_get(
    company_code: str,
    fiscal_year:  str  = "2025",
    report_type:  str  = "",
    db:           Session = Depends(get_db),
):
    """Gibt gespeicherte LucaNet-Positionsdaten zurück."""
    q = db.query(LEReportData).filter(
        LEReportData.company_code == company_code,
        LEReportData.fiscal_year  == fiscal_year,
    )
    if report_type:
        q = q.filter(LEReportData.report_type == report_type)
    rows = q.order_by(LEReportData.report_type, LEReportData.id).all()
    return [{"id": r.id, "report_type": r.report_type, "oid": r.oid,
             "position": r.position, "value": r.value, "value_prev": r.value_prev,
             "currency": r.currency, "period_end": r.period_end,
             "imported_by": r.imported_by,
             "imported_at": r.imported_at.isoformat() if r.imported_at else ""
             } for r in rows]


@app.get("/le-package/lucanet-diagnose", tags=["LE-Package"])
def le_lucanet_diagnose(
    company_code: str = "0435",
    fiscal_year:  str = "2025",
    db: Session = Depends(get_db),
):
    """Zeigt was in der DB steht + letzte Import-Logs — für Fehlerdiagnose."""
    from sqlalchemy import func

    # 1. Zusammenfassung je report_type
    summary = []
    for rt in ("pnl", "balance_sheet", "cashflow", "fassets", "equity", "provisions"):
        rows = db.query(LEReportData).filter(
            LEReportData.company_code == company_code,
            LEReportData.fiscal_year  == fiscal_year,
            LEReportData.report_type  == rt,
        ).all()
        if rows:
            sample = rows[:3]
            summary.append({
                "report_type": rt,
                "count": len(rows),
                "imported_at": rows[0].imported_at.isoformat() if rows[0].imported_at else "",
                "imported_by": rows[0].imported_by,
                "sample": [{"oid": r.oid, "position": r.position[:40], "value": r.value}
                           for r in sample],
            })

    # 2. Import-Logs
    logs = db.query(LEPackageLucaNetImport).filter(
        LEPackageLucaNetImport.company_code == company_code,
        LEPackageLucaNetImport.fiscal_year  == fiscal_year,
    ).order_by(LEPackageLucaNetImport.id.desc()).limit(8).all()

    # 3. Mapping-Info
    org_raw = LN_COMPANY_OID.get(company_code,
              LN_COMPANY_OID.get(company_code.lstrip("0"), "?"))

    return {
        "company_code": company_code,
        "fiscal_year":  fiscal_year,
        "ln_org_oid":   f"ln:goto/LNFC/catensys?oid={org_raw}",
        "db_summary":   summary,
        "total_rows":   sum(s["count"] for s in summary),
        "import_logs":  [{"status": l.status,
                          "message": (l.message or "")[:200],
                          "imported_by": l.imported_by,
                          "imported_at": l.imported_at.isoformat() if l.imported_at else ""}
                         for l in logs],
    }


@app.post("/le-package/lucanet-excel-seed", tags=["LE-Package"])
def le_lucanet_excel_seed(
    company_code: str,
    fiscal_year:  str = "2025",
    imported_by:  str = "system",
    db: Session = Depends(get_db),
):
    """Fügt P&L-Daten direkt aus der bekannten Excel-Struktur in die DB ein.
       Workaround solange Edgar-API keinen Datenabruf liefert.
       Quelle: Excel P&L-Sheet, Spalte A (OID), Spalte D (31.12.YYYY-Werte).
       Aktuell implementiert: 0435 GJ 2025 (CATENSYS Germany, Konzern UKV, EUR).
    """
    from datetime import datetime as _dt

    # ── Bekannte P&L-OIDs und Werte aus Excel-Screenshot (P&L-Tab) ────────────
    # OID-URI (Spalte A), Positionsname (Spalte B), Wert 31.12.2025 (Spalte D)
    PNL_ROWS_0435_2025 = [
        {"oid": "ln:goto/LNFC/catensys?oid=2409240",  "position": "Revenues",                                   "value": 25785890.0,   "sort": 10},
        {"oid": "ln:goto/LNFC/catensys?oid=2410242",  "position": "Cost materials",                              "value": -16982961.0,  "sort": 20},
        {"oid": "ln:goto/LNFC/catensys?oid=2409241",  "position": "Cost of goods sold",                          "value": -2638976.0,   "sort": 30},
        {"oid": "ln:goto/LNFC/catensys?oid=2409814",  "position": "Gross profit on sale",                        "value": 6163952.0,    "sort": 40},
        {"oid": "ln:goto/LNFC/catensys?oid=2409243",  "position": "Cost of R&D",                                 "value": -2095106.0,   "sort": 50},
        {"oid": "ln:goto/LNFC/catensys?oid=2409244",  "position": "Selling expenses",                            "value": -853672.0,    "sort": 60},
        {"oid": "ln:goto/LNFC/catensys?oid=2409245",  "position": "General admin expenses",                      "value": -5718009.0,   "sort": 70},
        {"oid": "ln:goto/LNFC/catensys?oid=2409764",  "position": "Operational result",                          "value": -2502835.0,   "sort": 80},
        {"oid": "ln:goto/LNFC/catensys?oid=2409246",  "position": "Other operating income & expenses",           "value": -1160346.0,   "sort": 90},
        {"oid": "ln:goto/LNFC/catensys?oid=2409247",  "position": "Exchange gains / losses",                     "value": 115863.0,     "sort": 100},
        {"oid": "ln:goto/LNFC/catensys?oid=2480845",  "position": "Financial result",                            "value": 484776.0,     "sort": 110},
        {"oid": "ln:goto/LNFC/catensys?oid=2410868",  "position": "Interest income loans rcble. and fin. recv.", "value": 913308.0,     "sort": 120},
        {"oid": "ln:goto/LNFC/catensys?oid=2410874",  "position": "Interest expense financial debt (FLAC)",      "value": -86748.0,     "sort": 130},
        {"oid": "ln:goto/LNFC/catensys?oid=2410875",  "position": "Other Interest expense",                      "value": -236006.0,    "sort": 140},
        {"oid": "ln:goto/LNFC/catensys?oid=2409765",  "position": "Earnings before tax",                         "value": -3062542.0,   "sort": 150},
        {"oid": "ln:goto/LNFC/catensys?oid=2409248",  "position": "Taxes",                                       "value": -71321.0,     "sort": 160},
        {"oid": "ln:goto/LNFC/catensys?oid=2409249",  "position": "Net income (UKV)",                            "value": -3133863.0,   "sort": 170},
    ]

    cc  = company_code.lstrip("0") or company_code
    fy  = fiscal_year

    # Nur 0435 hat bekannte Daten
    if cc not in ("435",) and company_code not in ("0435",):
        return {"ok": False,
                "message": f"Keine bekannten Seed-Daten für {company_code} GJ {fy}. "
                           "Bitte die LucaNet-Excel-Datei hochladen."}

    now = _dt.utcnow()
    # Alte pnl-Zeilen für diese Gesellschaft löschen
    db.query(LEReportData).filter(
        LEReportData.company_code == company_code,
        LEReportData.fiscal_year  == fy,
        LEReportData.report_type  == "pnl",
    ).delete(synchronize_session=False)

    for row in PNL_ROWS_0435_2025:
        db.add(LEReportData(
            company_code  = company_code,
            fiscal_year   = fy,
            report_type   = "pnl",
            oid           = row["oid"],
            position      = row["position"],
            value         = row["value"],
            value_prev    = 0.0,
            currency      = ln_company_currency(company_code),
            period_end    = f"31.12.{fy}",
            imported_at   = now,
            imported_by   = imported_by,
        ))

    # Import-Log
    db.add(LEPackageLucaNetImport(
        company_code = company_code,
        fiscal_year  = fy,
        status       = "ok",
        message      = f"Excel-Seed: {len(PNL_ROWS_0435_2025)} P&L-Positionen (CATENSYS Germany, Konzern UKV, EUR)",
        imported_by  = imported_by,
        imported_at  = now,
    ))
    db.commit()

    return {"ok": True, "inserted": len(PNL_ROWS_0435_2025),
            "company_code": company_code, "fiscal_year": fy, "report_type": "pnl"}


@app.delete("/le-package/lucanet-data", tags=["LE-Package"])
def le_lucanet_data_delete(
    company_code: str,
    fiscal_year:  str = "2025",
    report_type:  str = "",
    db: Session = Depends(get_db),
):
    """Löscht LucaNet-Positionsdaten (alle report_types oder einen bestimmten)."""
    q = db.query(LEReportData).filter(
        LEReportData.company_code == company_code,
        LEReportData.fiscal_year  == fiscal_year,
    )
    if report_type:
        q = q.filter(LEReportData.report_type == report_type)
    deleted = q.delete(synchronize_session=False)
    db.commit()
    return {"ok": True, "deleted": deleted,
            "company_code": company_code, "fiscal_year": fiscal_year,
            "report_type": report_type or "alle"}


@app.get("/le-package/lucanet-imports", tags=["LE-Package"])
def le_lucanet_imports_list(company_code: str = "", fiscal_year: str = "2025",
                             db: Session = Depends(get_db)):
    """Gibt die letzten LucaNet-Import-Logs zurück."""
    q = db.query(LEPackageLucaNetImport)
    if company_code:
        q = q.filter(LEPackageLucaNetImport.company_code == company_code)
    if fiscal_year:
        q = q.filter(LEPackageLucaNetImport.fiscal_year == fiscal_year)
    rows = q.order_by(LEPackageLucaNetImport.imported_at.desc()).limit(20).all()
    return [{"id": r.id, "company_code": r.company_code, "fiscal_year": r.fiscal_year,
             "status": r.status, "message": r.message, "imported_by": r.imported_by,
             "imported_at": r.imported_at.isoformat() if r.imported_at else ""}
            for r in rows]


@app.get("/le-package/config", tags=["LE-Package"])
def le_config_list(company_code: str = "", db: Session = Depends(get_db)):
    q = db.query(LEPackageConfig)
    if company_code:
        q = q.filter(LEPackageConfig.company_code == company_code)
    rows = q.all()
    return [{"id": r.id, "company_code": r.company_code, "report_type": r.report_type,
             "lucanet_oid": r.lucanet_oid, "notes": r.notes,
             "updated_at": r.updated_at.isoformat() if r.updated_at else ""}
            for r in rows]


class LEConfigIn(BaseModel):
    company_code: str
    report_type:  str    # base | balance_sheet | pnl | cashflow | fixed_assets | equity | provisions | hbi
    lucanet_oid:  str = ""
    notes:        str = ""


@app.post("/le-package/config", tags=["LE-Package"], status_code=201)
def le_config_upsert(payload: LEConfigIn, db: Session = Depends(get_db)):
    """Erstellt oder aktualisiert einen LucaNet-OID-Eintrag (Upsert)."""
    row = (db.query(LEPackageConfig)
             .filter(LEPackageConfig.company_code == payload.company_code,
                     LEPackageConfig.report_type  == payload.report_type)
             .first())
    if row:
        row.lucanet_oid = payload.lucanet_oid
        row.notes       = payload.notes
        row.updated_at  = datetime.utcnow()
    else:
        row = LEPackageConfig(company_code=payload.company_code,
                              report_type=payload.report_type,
                              lucanet_oid=payload.lucanet_oid,
                              notes=payload.notes)
        db.add(row)
    db.commit()
    return {"ok": True, "id": row.id}


@app.delete("/le-package/status/{status_id}", tags=["LE-Package"], status_code=204)
def le_status_delete(status_id: int, db: Session = Depends(get_db)):
    row = db.get(LEPackageStatus, status_id)
    if row:
        db.delete(row); db.commit()


# ─── LE-Package: Report-Data (Bilanz, GuV, Cashflow …) ──────────────────────

class LEReportDataIn(BaseModel):
    company_code: str
    fiscal_year:  str = "2025"
    report_type:  str                         # balance_sheet|pnl|cashflow|fixed_assets|provisions|equity|hbi
    row_code:     str
    val_curr:     str = ""
    val_prev:     str = ""
    val_c:        str = ""
    val_d:        str = ""
    val_e:        str = ""
    notes:        str = ""
    updated_by:   str = ""


@app.get("/le-package/report-data", tags=["LE-Package"])
def le_report_data_get(company_code: str, fiscal_year: str = "2025",
                        report_type: str = "", db: Session = Depends(get_db)):
    q = db.query(LEReportData).filter(
        LEReportData.company_code == company_code,
        LEReportData.fiscal_year  == fiscal_year,
    )
    if report_type:
        q = q.filter(LEReportData.report_type == report_type)
    return [
        {"id": r.id, "company_code": r.company_code, "fiscal_year": r.fiscal_year,
         "report_type": r.report_type, "row_code": r.row_code,
         "val_curr": r.val_curr, "val_prev": r.val_prev,
         "val_c": r.val_c, "val_d": r.val_d, "val_e": r.val_e,
         "notes": r.notes, "updated_by": r.updated_by,
         "updated_at": r.updated_at.isoformat() if r.updated_at else ""}
        for r in q.all()
    ]


@app.post("/le-package/report-data", tags=["LE-Package"], status_code=201)
def le_report_data_upsert(payload: LEReportDataIn, db: Session = Depends(get_db)):
    row = (db.query(LEReportData)
             .filter(LEReportData.company_code == payload.company_code,
                     LEReportData.fiscal_year  == payload.fiscal_year,
                     LEReportData.report_type  == payload.report_type,
                     LEReportData.row_code     == payload.row_code)
             .first())
    if row:
        row.val_curr   = payload.val_curr
        row.val_prev   = payload.val_prev
        row.val_c      = payload.val_c
        row.val_d      = payload.val_d
        row.val_e      = payload.val_e
        row.notes      = payload.notes
        row.updated_by = payload.updated_by
        row.updated_at = datetime.utcnow()
    else:
        row = LEReportData(
            company_code=payload.company_code, fiscal_year=payload.fiscal_year,
            report_type=payload.report_type, row_code=payload.row_code,
            val_curr=payload.val_curr, val_prev=payload.val_prev,
            val_c=payload.val_c, val_d=payload.val_d, val_e=payload.val_e,
            notes=payload.notes, updated_by=payload.updated_by,
        )
        db.add(row)
    db.commit(); db.refresh(row)
    return {"id": row.id}


# ─── LE-Package: Sheet-Data (Index Anhang 1-24, X1, X2) ─────────────────────

class LESheetDataIn(BaseModel):
    company_code: str
    fiscal_year:  str = "2025"
    sheet_code:   str
    row_code:     str
    col_a:        str = ""
    col_b:        str = ""
    col_c:        str = ""
    col_d:        str = ""
    col_e:        str = ""
    is_header:    bool = False
    sort_order:   int  = 0
    updated_by:   str  = ""


@app.get("/le-package/sheet-data", tags=["LE-Package"])
def le_sheet_data_get(company_code: str, fiscal_year: str = "2025",
                       sheet_code: str = "", db: Session = Depends(get_db)):
    q = db.query(LESheetData).filter(
        LESheetData.company_code == company_code,
        LESheetData.fiscal_year  == fiscal_year,
    )
    if sheet_code:
        q = q.filter(LESheetData.sheet_code == sheet_code)
    q = q.order_by(LESheetData.sheet_code, LESheetData.sort_order)
    return [
        {"id": r.id, "company_code": r.company_code, "fiscal_year": r.fiscal_year,
         "sheet_code": r.sheet_code, "row_code": r.row_code,
         "col_a": r.col_a, "col_b": r.col_b, "col_c": r.col_c,
         "col_d": r.col_d, "col_e": r.col_e,
         "is_header": r.is_header, "sort_order": r.sort_order,
         "updated_by": r.updated_by,
         "updated_at": r.updated_at.isoformat() if r.updated_at else ""}
        for r in q.all()
    ]


@app.post("/le-package/sheet-data", tags=["LE-Package"], status_code=201)
def le_sheet_data_upsert(payload: LESheetDataIn, db: Session = Depends(get_db)):
    row = (db.query(LESheetData)
             .filter(LESheetData.company_code == payload.company_code,
                     LESheetData.fiscal_year  == payload.fiscal_year,
                     LESheetData.sheet_code   == payload.sheet_code,
                     LESheetData.row_code     == payload.row_code)
             .first())
    if row:
        row.col_a      = payload.col_a
        row.col_b      = payload.col_b
        row.col_c      = payload.col_c
        row.col_d      = payload.col_d
        row.col_e      = payload.col_e
        row.is_header  = payload.is_header
        row.sort_order = payload.sort_order
        row.updated_by = payload.updated_by
        row.updated_at = datetime.utcnow()
    else:
        row = LESheetData(
            company_code=payload.company_code, fiscal_year=payload.fiscal_year,
            sheet_code=payload.sheet_code, row_code=payload.row_code,
            col_a=payload.col_a, col_b=payload.col_b, col_c=payload.col_c,
            col_d=payload.col_d, col_e=payload.col_e,
            is_header=payload.is_header, sort_order=payload.sort_order,
            updated_by=payload.updated_by,
        )
        db.add(row)
    db.commit(); db.refresh(row)
    return {"id": row.id}


@app.delete("/le-package/sheet-data/{row_id}", tags=["LE-Package"], status_code=204)
def le_sheet_data_delete(row_id: int, db: Session = Depends(get_db)):
    row = db.get(LESheetData, row_id)
    if row:
        db.delete(row); db.commit()


@app.get("/health")
def health():
    return {"status": "ok", "time": datetime.utcnow().isoformat(), "env": _APP_ENV}

@app.get("/env")
def get_env():
    labels = {"dev": "🟡 ENTWICKLUNG", "test": "🔵 TEST", "prod": "🔴 PRODUKTION"}
    return {
        "env":   _APP_ENV,
        "label": labels.get(_APP_ENV, _APP_ENV),
        "db":    os.getenv("ORCHESTRATOR_DB", "orchestrator.db"),
    }


# ----------------------------------------------------------------------------
# Zahlungsbedingungen-Protokoll
# ----------------------------------------------------------------------------
class RueckstellungIn(BaseModel):
    workflow:            str = "genehmigung"   # immer 3-Schritt
    kategorie:           str = ""
    art:                 str = ""              # Rückstellung / Abgrenzung / Sonstige
    beschreibung:        str = ""
    betrag:              float = 0.0
    waehrung:            str = "EUR"
    konto_soll:          str = ""
    konto_haben:         str = ""
    kostenstelle:        str = ""
    bukrs_json:          str = "[]"
    periode:             str = ""
    buchungsdatum:       str = ""
    referenz:            str = ""
    sap_system:          str = "SEP"
    blart:               str = "SA"
    submitted_by:        str = ""
    submitted_by_email:  str = ""   # E-Mail des Einreichers → Reply-To
    approver_name:       str = ""
    approver_email:      str = ""

class RueckstellungApprovalLog(BaseModel):
    id:      int
    action:  str
    actor:   str = ""
    comment: str = ""
    ts:      datetime
    model_config = {"from_attributes": True}

class RueckstellungOut(RueckstellungIn):
    id:               int
    status:           str
    requires_approval: int
    approved_by:      str
    approval_comment: str
    sap_doc_nrs:      str
    created_at:       datetime
    updated_at:       datetime
    approvals:        List[RueckstellungApprovalLog] = []
    model_config = {"from_attributes": True}


class KontenplanIn(BaseModel):
    bukrs:        str = ""   # leer = gilt für alle Gesellschaften
    kategorie:    str
    art:          str = ""   # Spezifischer Typ innerhalb der Kategorie (z.B. "Urlaub")
    konto_soll:   str = ""   # Bilanz-Konto
    konto_haben:  str = ""   # Aufwandskonto (Gegenkonto)
    kostenstelle: str = ""
    blart:        str = "SA"
    aktiv:        int = 1
    sort_order:   int = 0

class KontenplanOut(KontenplanIn):
    id: int
    model_config = {"from_attributes": True}


class RueckstellungTemplateIn(BaseModel):
    bukrs:        str = ""
    kategorie:    str = ""
    name:         str = ""
    beschreibung: str = ""
    spalten_json: str = "[]"
    aktiv:        int = 1

class RueckstellungTemplateOut(RueckstellungTemplateIn):
    id:         int
    created_at: datetime
    updated_at: datetime
    model_config = {"from_attributes": True}


class ZtermLogIn(BaseModel):
    kunnr:      str
    kname:      str = ""
    bukrs:      str = ""
    tcode:      str
    vbeln:      str = ""
    zterm_old:  str = ""
    zterm_new:  str
    sap_system: str = ""
    changed_by: str
    status:     str = "ok"
    note:       str = ""

class ZtermLogOut(ZtermLogIn):
    id:         int
    changed_at: datetime
    class Config:
        from_attributes = True

@app.post("/zterm-log", response_model=ZtermLogOut, status_code=201, tags=["Protokoll"])
def create_zterm_log(payload: ZtermLogIn, db: Session = Depends(get_db)):
    entry = ZtermChangeLog(**payload.model_dump())
    db.add(entry); db.commit(); db.refresh(entry)
    return entry

@app.get("/zterm-log", response_model=List[ZtermLogOut], tags=["Protokoll"])
def get_zterm_log(
    kunnr: Optional[str] = None,
    tcode: Optional[str] = None,
    limit: int = 200,
    db: Session = Depends(get_db)
):
    from sqlalchemy import desc
    q = db.query(ZtermChangeLog)
    if kunnr:
        q = q.filter(ZtermChangeLog.kunnr == kunnr)
    if tcode:
        q = q.filter(ZtermChangeLog.tcode == tcode)
    return q.order_by(desc(ZtermChangeLog.changed_at)).limit(limit).all()


# ----------------------------------------------------------------------------
# Endpoints: PayRoll-Buchungen
# ----------------------------------------------------------------------------
@app.post("/payroll/imports", status_code=201)
def create_payroll_import(payload: PayrollImportIn, db: Session = Depends(get_db)):
    """Speichert importierte FIBU-LOGA-Daten sofort nach dem CSV-Upload."""
    imp = PayrollImport(
        doc_id=payload.doc_id,       run_date=payload.run_date,
        comp_code=payload.comp_code, currency=payload.currency,
        row_count=payload.row_count, file_name=payload.file_name,
        imported_by=payload.imported_by, sap_system=payload.sap_system,
    )
    db.add(imp); db.flush()          # imp.id sofort verfügbar
    for ln in payload.lines:
        db.add(PayrollImportLine(
            import_id=imp.id,  nr=ln.nr,
            comp_code=ln.comp_code, currency=ln.currency,
            pk=ln.pk,          account=ln.account,
            amount=str(ln.amount),
            costcenter=ln.costcenter, assignment=ln.assignment,
            item_text=ln.item_text,
            tax_code=ln.tax_code,
        ))
    db.commit(); db.refresh(imp)
    log.info("PayRoll-Import %d gespeichert: %s (%s, %d Zeilen).",
             imp.id, payload.doc_id, payload.comp_code, payload.row_count)
    return {"id": imp.id, "doc_id": imp.doc_id,
            "row_count": imp.row_count, "status": imp.status}


@app.get("/payroll/imports")
def list_payroll_imports(limit: int = 50, db: Session = Depends(get_db)):
    """Listet alle gespeicherten PayRoll-Importe (neueste zuerst)."""
    rows = (db.query(PayrollImport)
              .order_by(PayrollImport.created_at.desc())
              .limit(limit).all())
    return [
        {"id": r.id, "doc_id": r.doc_id or "", "run_date": r.run_date or "",
         "comp_code": r.comp_code or "", "currency": r.currency or "EUR",
         "row_count": r.row_count or 0, "file_name": r.file_name or "",
         "imported_by": r.imported_by or "", "sap_system": r.sap_system or "",
         "status": r.status or "imported", "booking_doc_nr": r.booking_doc_nr or "",
         "storno_doc_nr": r.storno_doc_nr or "",
         "created_at": r.created_at.isoformat() if r.created_at else ""}
        for r in rows
    ]


@app.get("/payroll/imports/{import_id}")
def get_payroll_import(import_id: int, db: Session = Depends(get_db)):
    """Gibt einen Import inkl. aller Buchungszeilen zurück."""
    imp = db.get(PayrollImport, import_id)
    if not imp:
        raise HTTPException(404, "Import nicht gefunden.")
    lines = [
        {"nr": ln.nr, "comp_code": ln.comp_code, "currency": ln.currency,
         "pk": ln.pk, "account": ln.account, "amount": float(ln.amount),
         "costcenter": ln.costcenter, "assignment": ln.assignment,
         "item_text": ln.item_text, "tax_code": ln.tax_code or ""}
        for ln in sorted(imp.lines, key=lambda x: x.nr)
    ]
    return {"id": imp.id, "doc_id": imp.doc_id or "", "run_date": imp.run_date or "",
            "comp_code": imp.comp_code or "", "currency": imp.currency or "EUR",
            "row_count": imp.row_count or 0, "file_name": imp.file_name or "",
            "imported_by": imp.imported_by or "", "sap_system": imp.sap_system or "",
            "status": imp.status or "imported", "booking_doc_nr": imp.booking_doc_nr or "",
            "storno_doc_nr": imp.storno_doc_nr or "",
            "created_at": imp.created_at.isoformat() if imp.created_at else "",
            "lines": lines}


@app.patch("/payroll/imports/{import_id}/status")
def update_payroll_status(import_id: int, body: PayrollStatusIn,
                          db: Session = Depends(get_db)):
    imp = db.get(PayrollImport, import_id)
    if not imp:
        raise HTTPException(404, "Import nicht gefunden.")
    imp.status = body.status
    if body.booking_doc_nr:
        imp.booking_doc_nr = body.booking_doc_nr
    db.commit()
    return {"id": imp.id, "status": imp.status, "booking_doc_nr": imp.booking_doc_nr}


@app.patch("/payroll/imports/{import_id}/storno")
def update_payroll_storno(import_id: int, body: PayrollStornoIn,
                          db: Session = Depends(get_db)):
    imp = db.get(PayrollImport, import_id)
    if not imp:
        raise HTTPException(404, "Import nicht gefunden.")
    imp.status = "reversed"
    if body.storno_doc_nr:
        imp.storno_doc_nr = body.storno_doc_nr
    db.commit()
    return {"id": imp.id, "status": imp.status, "storno_doc_nr": imp.storno_doc_nr}


@app.delete("/payroll/imports/{import_id}", status_code=204)
def delete_payroll_import(import_id: int, db: Session = Depends(get_db)):
    imp = db.get(PayrollImport, import_id)
    if not imp:
        raise HTTPException(404, "Import nicht gefunden.")
    if imp.status not in ("imported", "error", "validated"):
        raise HTTPException(409, f"Import im Status '{imp.status}' kann nicht geloescht werden.")
    db.delete(imp)
    db.commit()


@app.patch("/payroll/imports/{import_id}/lines/{line_nr}")
def update_payroll_line(import_id: int, line_nr: int,
                        payload: PayrollLineUpdate, db: Session = Depends(get_db)):
    line = (db.query(PayrollImportLine)
              .filter(PayrollImportLine.import_id == import_id,
                      PayrollImportLine.nr == line_nr)
              .first())
    if not line:
        raise HTTPException(404, "Zeile nicht gefunden.")
    if payload.costcenter is not None: line.costcenter = payload.costcenter
    if payload.item_text  is not None: line.item_text  = payload.item_text
    if payload.assignment is not None: line.assignment  = payload.assignment
    db.commit()
    return {"nr": line.nr, "costcenter": line.costcenter,
            "item_text": line.item_text, "assignment": line.assignment}


@app.put("/payroll/imports/{import_id}/lines", tags=["PayRoll"])
def replace_payroll_lines(import_id: int, payload: PayrollImportIn,
                          db: Session = Depends(get_db)):
    """
    Ersetzt alle Zeilen eines PayRoll-Imports vollständig (z.B. nach RESY-Aufteilung).
    Löscht bestehende Zeilen und schreibt die neuen aus dem Body.
    """
    imp = db.get(PayrollImport, import_id)
    if not imp:
        raise HTTPException(404, "Import nicht gefunden.")
    # Alle bestehenden Zeilen löschen
    db.query(PayrollImportLine).filter(
        PayrollImportLine.import_id == import_id
    ).delete(synchronize_session=False)
    # Neue Zeilen einfügen
    for l in payload.lines:
        db.add(PayrollImportLine(
            import_id  = import_id,
            nr         = l.nr,
            comp_code  = l.comp_code,
            currency   = l.currency,
            pk         = l.pk,
            account    = l.account,
            amount     = str(l.amount),
            costcenter = l.costcenter,
            assignment = l.assignment,
            item_text  = l.item_text,
            tax_code   = l.tax_code,
        ))
    imp.row_count = len(payload.lines)
    db.commit()
    log.info("PUT /payroll/imports/%d/lines: %d Zeilen ersetzt.", import_id, len(payload.lines))
    return {"import_id": import_id, "lines_written": len(payload.lines)}


@app.post("/payroll/resy-parse", tags=["PayRoll"])
async def payroll_resy_parse(file: UploadFile = File(...)):
    """
    RESY-PDF hochladen und nach Steuerkennzeichen aufteilen.
    Gibt Brutto-Summen je RESY-Steuerkennzeichen zurück:
    { "NONE": float, "V0": float, "V1": float, "V7": float }
    App-Regel P-10: nur SOLL-Zeilen mit Kostenstelle 0435-XXXX.
    """
    import re
    import pdfplumber

    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(400, "Nur PDF-Dateien werden unterstützt.")

    raw = await file.read()
    try:
        with pdfplumber.open(io.BytesIO(raw)) as pdf:
            text = "\n".join(
                page.extract_text() or "" for page in pdf.pages
            )
    except Exception as e:
        raise HTTPException(422, f"PDF konnte nicht gelesen werden: {e}")

    all_lines = text.splitlines()
    lines_with_0435 = [l for l in all_lines if "0435" in l]
    log.info("RESY-Parse '%s': %d Zeilen gesamt, %d Zeilen mit '0435'",
             file.filename, len(all_lines), len(lines_with_0435))
    log.info("RESY-Parse erste 30 Zeilen:\n%s", "\n".join(all_lines[:30]))
    if lines_with_0435:
        log.info("RESY-Parse 0435-Zeilen (max 20):\n%s",
                 "\n".join(lines_with_0435[:20]))

    # Parsing-Logik für RESY-PDF-Format:
    # {Beleg} {Name} {ArtKz} {Beschreibung} SOLL {0435-XXXX} [{V19|V7|V0}] {VSt-Betrag} {Brutto-Betrag}
    # Beispiel ohne Steuer: "533 Sabine M. VER Verpflegungspauschale SOLL 0435-5019 0,00 14,00"
    # Beispiel 19% VSt:     "... BEL sonstige Belege 19% ... SOLL 0435-5019 V19 12,34 77,34"
    # Beispiel 7% VSt:      "547 Sabine M. BEL sonstige Belege 7% ... SOLL 0435-5019 V7 1,58 24,10"
    # Kürzungen (FRU / ABE / MIA) = negative Bruttobeträge → einschließen (reduzieren V0 auf Netto)
    #
    # RESY-PDF → SAP-Steuerkennzeichen-Mapping (App-Regel P-10):
    #   V19 → V1  (19% Vorsteuer)
    #   V7  → V7  (7% Vorsteuer; applyResySplit mappt V7 → SAP V4)
    #   V0  → V0  (steuerfrei)
    #   leer → V0 (kein Steuerkennzeichen = steuerfrei / o.VSt)
    RESY_PDF_TAX_MAP = {"V19": "V1", "V7": "V7", "V0": "V0"}
    totals: dict = {"V0": 0.0, "V1": 0.0, "V7": 0.0}
    for line in all_lines:
        if "0435" not in line or "SOLL" not in line:
            continue
        # Format nach KST: [optionales Steuerkz V19/V7/V0] VSt-Betrag Brutto-Betrag (Zeilenende)
        m = re.search(
            r"0435-\d{4}\s+(?:(V\d+)\s+)?(-?[\d.]+,\d{2})\s+(-?[\d.]+,\d{2})\s*$",
            line
        )
        if not m:
            continue
        resy_tax = m.group(1)  # z.B. "V19", "V7", "V0" oder None
        # Mapping auf SAP-Steuerkennzeichen; unbekannte Codes → V0
        tax_code = RESY_PDF_TAX_MAP.get(resy_tax, "V0") if resy_tax else "V0"
        # Letzte Spalte = Bruttobetrag (Deutsche Zahlen: 1.234,56 → 1234.56)
        brutto_str = m.group(3).replace(".", "").replace(",", ".")
        try:
            brutto = float(brutto_str)
        except ValueError:
            continue
        # Negative Beträge (Kürzungen) einschließen — sie reduzieren V0 korrekt auf Netto
        totals[tax_code] += brutto

    # Runden
    for k in list(totals.keys()):
        totals[k] = round(totals[k], 2)

    log.info("RESY-Parse '%s': %s", file.filename, totals)

    # Debug-Info mitsenden wenn keine Beträge gefunden — ermöglicht Regex-Anpassung
    if all(v == 0.0 for v in totals.values()):
        totals["_debug_lines"] = lines_with_0435[:15] if lines_with_0435 else all_lines[:15]
        totals["_debug_total_lines"] = len(all_lines)

    return totals


# ----------------------------------------------------------------------------
# Endpoints: InvoiceRecord (Rechnungserstellung)
# ----------------------------------------------------------------------------
import json as _json


@app.get("/invoice_records")
def list_invoice_records(
    status:  Optional[str] = None,
    periode: Optional[str] = None,
    bukrs:   Optional[str] = None,
    db: Session = Depends(get_db),
):
    q = db.query(InvoiceRecord)
    if status:  q = q.filter(InvoiceRecord.status  == status)
    if periode: q = q.filter(InvoiceRecord.periode == periode)
    if bukrs:   q = q.filter(InvoiceRecord.bukrs   == bukrs)
    rows = q.order_by(InvoiceRecord.periode.desc(), InvoiceRecord.kunden_nr).all()
    return [_invoice_to_dict(r) for r in rows]


@app.post("/invoice_records", status_code=201)
def create_invoice_record(rec: InvoiceRecordIn, db: Session = Depends(get_db)):
    """Einzelnen Datensatz manuell anlegen (aus Frontend-Formular)."""
    positions_json = _json.dumps(
        [p.model_dump() for p in rec.positions], ensure_ascii=False
    )
    existing = db.query(InvoiceRecord).filter_by(group_key=rec.group_key).first()
    if existing:
        raise HTTPException(409, f"group_key '{rec.group_key}' existiert bereits")
    obj = InvoiceRecord(
        group_key=rec.group_key, kunden_nr=rec.kunden_nr, name=rec.name,
        periode=rec.periode, sap_date=rec.sap_date, leistungsart=rec.leistungsart,
        mwst_code=rec.mwst_code, waehrung=rec.waehrung, total=rec.total,
        status=rec.status, invoice_nr=rec.invoice_nr, order_nr=rec.order_nr,
        positions_json=positions_json, is_storno=rec.is_storno, bukrs=rec.bukrs,
    )
    db.add(obj)
    db.commit()
    db.refresh(obj)
    return _invoice_to_dict(obj)


@app.post("/invoice_records/bulk", status_code=200)
def upsert_invoice_records(records: List[InvoiceRecordIn], db: Session = Depends(get_db)):
    deduped: dict = {}
    for rec in records:
        deduped[rec.group_key] = rec
    records = list(deduped.values())
    inserted = updated = 0
    for rec in records:
        positions_json = _json.dumps(
            [p.model_dump() for p in rec.positions], ensure_ascii=False
        )
        existing = db.query(InvoiceRecord).filter_by(group_key=rec.group_key).first()
        if existing:
            # Update wenn:
            # a) Status=offen (Draft-Update)
            # b) Status=erstellt + alte invoice_nr ist kurz (Auftragsnr) + neue ist länger (FI-Beleg)
            is_fi_beleg_update = (
                existing.status == "erstellt"
                and existing.invoice_nr and len(existing.invoice_nr) <= 7
                and rec.invoice_nr and len(rec.invoice_nr) >= 8
            )
            if existing.status == "offen" or is_fi_beleg_update:
                existing.name         = rec.name
                existing.sap_date     = rec.sap_date
                existing.leistungsart = rec.leistungsart
                existing.mwst_code    = rec.mwst_code
                existing.waehrung     = rec.waehrung
                existing.zterm        = rec.zterm
                existing.tax_rate     = rec.tax_rate
                existing.total        = rec.total
                existing.positions_json = positions_json
                existing.is_storno    = rec.is_storno
                existing.invoice_nr   = rec.invoice_nr
                existing.order_nr     = rec.order_nr
                existing.status       = rec.status
                existing.updated_at   = datetime.utcnow()
                updated += 1
        else:
            db.add(InvoiceRecord(
                group_key=rec.group_key, kunden_nr=rec.kunden_nr, name=rec.name,
                periode=rec.periode, sap_date=rec.sap_date, leistungsart=rec.leistungsart,
                mwst_code=rec.mwst_code, waehrung=rec.waehrung, zterm=rec.zterm, tax_rate=rec.tax_rate, total=rec.total,
                status=rec.status, invoice_nr=rec.invoice_nr, order_nr=rec.order_nr,
                positions_json=positions_json, is_storno=rec.is_storno, bukrs=rec.bukrs,
            ))
            inserted += 1
    db.commit()
    return {"inserted": inserted, "updated": updated}


@app.patch("/invoice_records/{record_id}")
def update_invoice_record(
    record_id: int,
    body: InvoiceStatusIn,
    db: Session = Depends(get_db),
):
    rec = db.get(InvoiceRecord, record_id)
    if not rec:
        raise HTTPException(404, "Datensatz nicht gefunden")
    rec.status = body.status
    if body.invoice_nr is not None:
        rec.invoice_nr = body.invoice_nr
    if body.order_nr is not None:
        rec.order_nr = body.order_nr
    if body.sap_belnr is not None:
        rec.sap_belnr = body.sap_belnr
    rec.updated_at = datetime.utcnow()
    db.commit()
    return _invoice_to_dict(rec)


@app.delete("/invoice_records/by-group", status_code=204)
def delete_invoice_by_group_key(group_key: str, db: Session = Depends(get_db)):
    """Löscht einen Rechnungsdatensatz anhand des group_key (nur Status offen/draft)."""
    rec = db.query(InvoiceRecord).filter(InvoiceRecord.group_key == group_key).first()
    if rec and rec.status in ("offen", "open", "draft"):
        db.delete(rec)
        db.commit()
    return None


@app.delete("/invoice_records/{record_id}", status_code=204)
def delete_invoice_record(record_id: int, db: Session = Depends(get_db)):
    """Löscht einen offenen Rechnungsdatensatz (nur Status 'offen' erlaubt)."""
    rec = db.get(InvoiceRecord, record_id)
    if not rec:
        raise HTTPException(404, "Datensatz nicht gefunden")
    if rec.status not in ("offen", "open"):
        raise HTTPException(409, f"Nur offene Rechnungen können gelöscht werden (Status: {rec.status})")
    db.delete(rec)
    db.commit()
    return None


def _invoice_to_dict(r: InvoiceRecord) -> dict:
    try:
        positions = _json.loads(r.positions_json or "[]")
    except Exception:
        positions = []
    # PDF vorhanden? Suche nach invoice_nr.pdf im Rechnungen-Verzeichnis
    has_pdf = False
    if r.invoice_nr:
        has_pdf = (RECHNUNGEN_DIR / f"{r.invoice_nr}.pdf").exists()
    return {
        "id": r.id, "group_key": r.group_key, "kunden_nr": r.kunden_nr,
        "name": r.name, "periode": r.periode, "sap_date": r.sap_date,
        "leistungsart": r.leistungsart, "mwst_code": r.mwst_code,
        "waehrung": r.waehrung, "zterm": getattr(r, "zterm", "0001") or "0001",
        "tax_rate": getattr(r, "tax_rate", "") or "",
        "total": r.total, "status": r.status,
        "invoice_nr": r.invoice_nr, "order_nr": r.order_nr,
        "sap_belnr": getattr(r, "sap_belnr", "") or "",
        "positions": positions, "is_storno": bool(r.is_storno),
        "bukrs": getattr(r, "bukrs", "0435") or "0435",
        "has_pdf": has_pdf,
        "imported_at": r.imported_at.isoformat() if r.imported_at else "",
        "updated_at":  r.updated_at.isoformat()  if r.updated_at  else "",
    }


# ─── Rechnungs-PDF Upload / Download ────────────────────────────────────────

@app.post("/invoice_records/{record_id}/pdf", status_code=200)
async def upload_invoice_pdf(record_id: int, file: UploadFile = File(...), db: Session = Depends(get_db)):
    """Speichert eine Rechnungs-PDF unter rechnungen/{invoice_nr}.pdf."""
    rec = db.get(InvoiceRecord, record_id)
    if not rec:
        raise HTTPException(404, "Datensatz nicht gefunden")
    if not rec.invoice_nr:
        raise HTTPException(400, "Faktura-Nr. fehlt — bitte zuerst eintragen")
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(400, "Nur PDF-Dateien erlaubt")

    dest = RECHNUNGEN_DIR / f"{rec.invoice_nr}.pdf"
    content = await file.read()
    dest.write_bytes(content)
    log.info("PDF gespeichert: %s (%d Bytes)", dest, len(content))
    return {"ok": True, "path": str(dest), "size": len(content)}


@app.get("/invoice_records/{record_id}/pdf")
def download_invoice_pdf(record_id: int, db: Session = Depends(get_db)):
    """Liefert die gespeicherte PDF-Rechnung."""
    from fastapi.responses import FileResponse
    rec = db.get(InvoiceRecord, record_id)
    if not rec:
        raise HTTPException(404, "Datensatz nicht gefunden")
    if not rec.invoice_nr:
        raise HTTPException(404, "Keine Faktura-Nr. vorhanden")
    dest = RECHNUNGEN_DIR / f"{rec.invoice_nr}.pdf"
    if not dest.exists():
        raise HTTPException(404, "PDF nicht vorhanden")
    return FileResponse(
        path=str(dest),
        media_type="application/pdf",
        filename=f"Rechnung_{rec.invoice_nr}.pdf",
    )


# ── Fixed-Asset CRUD ─────────────────────────────────────────────────────────
@app.get("/fixed-assets", response_model=List[FixedAssetOut], tags=["Fixed-Assets"])
def list_fixed_assets(
    sap_status: Optional[str] = None,
    db: Session = Depends(get_db),
):
    q = db.query(FixedAsset)
    if sap_status:
        q = q.filter(FixedAsset.sap_status == sap_status)
    return q.order_by(FixedAsset.id).all()


@app.post("/fixed-assets", response_model=FixedAssetOut, status_code=201, tags=["Fixed-Assets"])
def create_fixed_asset(payload: FixedAssetIn, db: Session = Depends(get_db)):
    now = datetime.utcnow()
    rec = FixedAsset(**payload.model_dump(), created_at=now, updated_at=now)
    db.add(rec)
    db.commit()
    db.refresh(rec)
    return rec


@app.get("/fixed-assets/{asset_id}", response_model=FixedAssetOut, tags=["Fixed-Assets"])
def get_fixed_asset(asset_id: int, db: Session = Depends(get_db)):
    rec = db.get(FixedAsset, asset_id)
    if not rec:
        raise HTTPException(404, "Fixed-Asset nicht gefunden")
    return rec


@app.put("/fixed-assets/{asset_id}", response_model=FixedAssetOut, tags=["Fixed-Assets"])
def update_fixed_asset(asset_id: int, payload: FixedAssetIn, db: Session = Depends(get_db)):
    rec = db.get(FixedAsset, asset_id)
    if not rec:
        raise HTTPException(404, "Fixed-Asset nicht gefunden")
    for k, v in payload.model_dump().items():
        setattr(rec, k, v)
    rec.updated_at = datetime.utcnow()
    db.commit()
    db.refresh(rec)
    return rec


@app.delete("/fixed-assets/{asset_id}", status_code=204, tags=["Fixed-Assets"])
def delete_fixed_asset(asset_id: int, db: Session = Depends(get_db)):
    rec = db.get(FixedAsset, asset_id)
    if rec:
        db.delete(rec)
        db.commit()


@app.post("/fixed-assets/bulk-save", tags=["Fixed-Assets"])
def bulk_save_fixed_assets(items: List[FixedAssetIn], db: Session = Depends(get_db)):
    """Speichert eine Liste von Fixed-Assets (create oder update per id-Feld in Body)."""
    out = []
    now = datetime.utcnow()
    for item in items:
        data = item.model_dump()
        asset_id = data.pop("id", None)
        if asset_id:
            rec = db.get(FixedAsset, int(asset_id))
            if rec:
                for k, v in data.items():
                    setattr(rec, k, v)
                rec.updated_at = now
                db.commit()
                db.refresh(rec)
                out.append(rec)
                continue
        rec = FixedAsset(**data, created_at=now, updated_at=now)
        db.add(rec)
        db.commit()
        db.refresh(rec)
        out.append(rec)
    return [FixedAssetOut.model_validate(r) for r in out]


# ── Fixed-Asset Leasing-Verträge ─────────────────────────────────────────────
@app.get("/assets/contracts", tags=["Fixed-Assets"])
def list_asset_contracts():
    """Liste aller AnlageNr., für die ein Leasing-Vertrag (PDF) gespeichert ist."""
    return {"contracts": [f.stem for f in CONTRACTS_DIR.glob("*.pdf")]}

@app.post("/assets/{anlage_nr}/contract", status_code=200, tags=["Fixed-Assets"])
async def upload_asset_contract(anlage_nr: str, file: UploadFile = File(...)):
    """Speichert Leasing-Vertrag unter cockpit/assets/contracts/{anlage_nr}.pdf."""
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(400, "Nur PDF-Dateien erlaubt")
    safe = anlage_nr.strip().replace("/", "_").replace("\\", "_")
    dest = CONTRACTS_DIR / f"{safe}.pdf"
    content = await file.read()
    dest.write_bytes(content)
    log.info("Vertrag gespeichert: %s (%d Bytes)", dest, len(content))
    return {"ok": True, "path": str(dest), "size": len(content)}

@app.get("/assets/{anlage_nr}/contract", tags=["Fixed-Assets"])
def download_asset_contract(anlage_nr: str):
    """Liefert den gespeicherten Leasing-Vertrag als PDF."""
    from fastapi.responses import FileResponse
    safe = anlage_nr.strip().replace("/", "_").replace("\\", "_")
    dest = CONTRACTS_DIR / f"{safe}.pdf"
    if not dest.exists():
        raise HTTPException(404, "Kein Vertrag vorhanden")
    return FileResponse(path=str(dest), media_type="application/pdf",
                        filename=f"Vertrag_{safe}.pdf")

@app.delete("/assets/{anlage_nr}/contract", status_code=204, tags=["Fixed-Assets"])
def delete_asset_contract(anlage_nr: str):
    """Löscht den gespeicherten Leasing-Vertrag."""
    safe = anlage_nr.strip().replace("/", "_").replace("\\", "_")
    dest = CONTRACTS_DIR / f"{safe}.pdf"
    if dest.exists():
        dest.unlink()

# ─────────────────────────────────────────────────────────────────────────────
@app.get("/invoices/file")
def get_invoice_file_b64(invoice_nr: str):
    """Liefert Invoice_{invoice_nr}.pdf aus dem invoices-Verzeichnis als base64."""
    import base64 as _b64
    fname = f"Invoice_{invoice_nr}.pdf"
    fpath = INVOICES_DIR / fname
    if not fpath.exists():
        raise HTTPException(404, f"Datei {fname} nicht gefunden in {INVOICES_DIR}")
    with open(fpath, "rb") as f:
        content_b64 = _b64.b64encode(f.read()).decode()
    return {"filename": fname, "content_b64": content_b64}


@app.get("/invoices/preview/{invoice_nr}")
def preview_invoice_pdf(invoice_nr: str):
    """Liefert Invoice_{invoice_nr}.pdf direkt als PDF zum Anzeigen im Browser."""
    from fastapi.responses import FileResponse
    fname = f"Invoice_{invoice_nr}.pdf"
    fpath = INVOICES_DIR / fname
    if not fpath.exists():
        raise HTTPException(404, f"Datei {fname} nicht gefunden in {INVOICES_DIR}")
    return FileResponse(path=str(fpath), media_type="application/pdf", filename=fname)


# ============================================================================
# INVOICE E-MAIL — Konfiguration & Versand
# ============================================================================

def _email_config_to_dict(c: "InvoiceEmailConfig") -> dict:
    return {
        "id": c.id, "kunden_nr": c.kunden_nr, "name": c.name,
        "recipient_email": c.recipient_email, "sender_email": c.sender_email,
        "smtp_host": c.smtp_host, "smtp_port": c.smtp_port,
        "smtp_user": c.smtp_user, "smtp_pass": c.smtp_pass,
        "smtp_tls": c.smtp_tls,
        "subject_template": c.subject_template, "body_template": c.body_template,
        "status": c.status, "auto_send": c.auto_send,
        "created_at": c.created_at.isoformat(), "updated_at": c.updated_at.isoformat(),
    }


def _email_history_to_dict(h: "InvoiceEmailHistory") -> dict:
    return {
        "id": h.id, "invoice_record_id": h.invoice_record_id,
        "kunden_nr": h.kunden_nr, "invoice_nr": h.invoice_nr,
        "periode": h.periode, "recipient_email": h.recipient_email,
        "sender_email": h.sender_email, "subject": h.subject,
        "status": h.status, "error_msg": h.error_msg,
        "sent_at": h.sent_at.isoformat(),
    }


def _send_invoice_email(cfg: "InvoiceEmailConfig", rec: "InvoiceRecord", db: "Session") -> dict:
    """Versendet die Rechnung per SMTP und schreibt Eintrag in invoice_email_history."""
    import smtplib, ssl
    from email.message import EmailMessage

    invoice_nr = rec.invoice_nr or ""
    periode    = rec.periode    or ""
    name       = rec.name       or cfg.name or ""

    subject = cfg.subject_template.format(invoice_nr=invoice_nr, name=name, periode=periode,
                                          kunden_nr=rec.kunden_nr)
    body    = cfg.body_template.format(invoice_nr=invoice_nr, name=name, periode=periode,
                                       kunden_nr=rec.kunden_nr)

    hist = InvoiceEmailHistory(
        invoice_record_id=rec.id, kunden_nr=rec.kunden_nr,
        invoice_nr=invoice_nr, periode=periode,
        recipient_email=cfg.recipient_email, sender_email=cfg.sender_email,
        subject=subject, status="ausstehend",
    )
    db.add(hist); db.commit(); db.refresh(hist)

    try:
        # SMTP-Konfiguration prüfen
        if not cfg.smtp_host or not cfg.smtp_host.strip():
            raise ValueError(
                "SMTP-Server nicht konfiguriert. "
                "Bitte smtp_host im E-Mail-Tab (Rechnungserstellung → E-Mail → Konfiguration bearbeiten) eintragen."
            )
        if not cfg.smtp_user or not cfg.smtp_pass:
            raise ValueError(
                "SMTP-Zugangsdaten fehlen (Benutzername / Passwort). "
                "Bitte im E-Mail-Tab eintragen."
            )

        msg = EmailMessage()
        msg["From"]    = cfg.sender_email
        msg["To"]      = cfg.recipient_email
        msg["Subject"] = subject
        msg.set_content(body)

        # PDF anhängen wenn vorhanden
        pdf_path = RECHNUNGEN_DIR / f"{invoice_nr}.pdf"
        if pdf_path.exists():
            msg.add_attachment(pdf_path.read_bytes(),
                               maintype="application", subtype="pdf",
                               filename=f"Rechnung_{invoice_nr}.pdf")

        smtp_host = cfg.smtp_host.strip()
        if cfg.smtp_tls:
            ctx = ssl.create_default_context()
            with smtplib.SMTP(smtp_host, cfg.smtp_port, timeout=15) as s:
                s.starttls(context=ctx)
                s.login(cfg.smtp_user, cfg.smtp_pass)
                s.send_message(msg)
        else:
            with smtplib.SMTP_SSL(smtp_host, cfg.smtp_port, context=ssl.create_default_context(), timeout=15) as s:
                s.login(cfg.smtp_user, cfg.smtp_pass)
                s.send_message(msg)

        hist.status = "gesendet"
        hist.error_msg = ""
        db.commit()
        log.info("E-Mail gesendet: %s → %s", invoice_nr, cfg.recipient_email)
        return {"ok": True, "history_id": hist.id}

    except Exception as e:
        hist.status   = "fehler"
        hist.error_msg = str(e)
        db.commit()
        log.error("E-Mail Fehler: %s", e)
        return {"ok": False, "error": str(e), "history_id": hist.id}


# ── E-Mail Konfiguration CRUD ────────────────────────────────────────────────

@app.get("/invoice_email_configs", tags=["E-Mail"])
def list_email_configs(db: Session = Depends(get_db)):
    rows = db.query(InvoiceEmailConfig).order_by(InvoiceEmailConfig.kunden_nr).all()
    return [_email_config_to_dict(r) for r in rows]


@app.post("/invoice_email_configs", status_code=201, tags=["E-Mail"])
def create_email_config(payload: InvoiceEmailConfigIn, db: Session = Depends(get_db)):
    existing = db.query(InvoiceEmailConfig).filter_by(kunden_nr=payload.kunden_nr).first()
    if existing:
        raise HTTPException(409, f"Konfiguration für Kd. {payload.kunden_nr} existiert bereits")
    cfg = InvoiceEmailConfig(**payload.model_dump())
    db.add(cfg); db.commit(); db.refresh(cfg)
    return _email_config_to_dict(cfg)


@app.put("/invoice_email_configs/{cfg_id}", tags=["E-Mail"])
def update_email_config(cfg_id: int, payload: InvoiceEmailConfigIn, db: Session = Depends(get_db)):
    cfg = db.get(InvoiceEmailConfig, cfg_id)
    if not cfg:
        raise HTTPException(404, "Konfiguration nicht gefunden")
    for k, v in payload.model_dump().items():
        setattr(cfg, k, v)
    cfg.updated_at = datetime.utcnow()
    db.commit(); db.refresh(cfg)
    return _email_config_to_dict(cfg)


@app.delete("/invoice_email_configs/{cfg_id}", status_code=204, tags=["E-Mail"])
def delete_email_config(cfg_id: int, db: Session = Depends(get_db)):
    cfg = db.get(InvoiceEmailConfig, cfg_id)
    if not cfg:
        raise HTTPException(404, "Konfiguration nicht gefunden")
    db.delete(cfg); db.commit()


# ── E-Mail Versand ───────────────────────────────────────────────────────────

@app.post("/invoice_records/{record_id}/send_email", tags=["E-Mail"])
def send_invoice_email(record_id: int, db: Session = Depends(get_db)):
    """Versendet die Rechnung per E-Mail an die konfigurierte Adresse."""
    rec = db.get(InvoiceRecord, record_id)
    if not rec:
        raise HTTPException(404, "Datensatz nicht gefunden")
    if not rec.invoice_nr:
        raise HTTPException(400, "Faktura-Nr. fehlt")
    cfg = db.query(InvoiceEmailConfig).filter_by(kunden_nr=rec.kunden_nr).first()
    if not cfg:
        raise HTTPException(404, f"Keine E-Mail-Konfiguration für Kunde {rec.kunden_nr}")
    if cfg.status != "aktiv":
        raise HTTPException(400, "E-Mail-Konfiguration ist inaktiv")
    return _send_invoice_email(cfg, rec, db)


# ── E-Mail Historie ──────────────────────────────────────────────────────────

@app.get("/invoice_email_history", tags=["E-Mail"])
def list_email_history(
    kunden_nr: Optional[str] = None,
    limit: int = 100,
    db: Session = Depends(get_db),
):
    q = db.query(InvoiceEmailHistory)
    if kunden_nr:
        q = q.filter(InvoiceEmailHistory.kunden_nr == kunden_nr)
    rows = q.order_by(InvoiceEmailHistory.sent_at.desc()).limit(limit).all()
    return [_email_history_to_dict(r) for r in rows]


# ── KI-Provider-Konfiguration ───────────────────────────────────────────────

@app.get("/ai_config", tags=["KI-Konfiguration"])
def get_ai_config(db: Session = Depends(get_db)):
    """Aktuelle KI-Konfiguration (API-Key wird maskiert zurückgegeben)."""
    row = db.query(AiConfig).first()
    if not row:
        return {"provider": "claude", "api_key": "", "api_key_set": False, "model": "", "updated_at": None}
    masked = ("*" * (len(row.api_key) - 4) + row.api_key[-4:]) if len(row.api_key) > 4 else ("*" * len(row.api_key))
    return {
        "provider":    row.provider,
        "api_key":     masked,
        "api_key_set": bool(row.api_key),
        "model":       row.model,
        "updated_at":  row.updated_at.isoformat() if row.updated_at else None,
    }


@app.put("/ai_config", tags=["KI-Konfiguration"])
def save_ai_config(
    provider: str = "",
    api_key:  str = "",
    model:    str = "",
    db: Session = Depends(get_db),
):
    """KI-Konfiguration speichern. Leeres api_key → bestehenden Key behalten."""
    row = db.query(AiConfig).first()
    if not row:
        row = AiConfig()
        db.add(row)
    if provider: row.provider = provider
    if api_key:  row.api_key  = api_key
    if model:    row.model    = model
    row.updated_at = datetime.utcnow()
    db.commit()
    return {"ok": True, "provider": row.provider, "model": row.model}


@app.get("/ai_config/full", tags=["KI-Konfiguration"])
def get_ai_config_full(db: Session = Depends(get_db)):
    """Vollständige Konfiguration inkl. API-Key – nur für internen voice_bot-Aufruf."""
    row = db.query(AiConfig).first()
    if not row:
        return {"provider": "claude", "api_key": os.getenv("ANTHROPIC_API_KEY", ""), "model": ""}
    # Fallback: wenn kein Key in DB, Env-Variable nehmen
    key = row.api_key or os.getenv("ANTHROPIC_API_KEY", "")
    return {"provider": row.provider, "api_key": key, "model": row.model}


# ── G-281 (2026-12-03): zusaetzliche Claude-Zugaenge fuer die parallele Nutzung
#    der Claude-Konsole (mehrere Benutzer/Tabs, je eigener API-Key) ─────────────

@app.get("/claude_console/accounts", tags=["Claude-Konsole"])
def cc_list_accounts(db: Session = Depends(get_db)):
    """Liste aller zusaetzlichen Konsolen-Zugaenge (API-Key maskiert)."""
    rows = db.query(ConsoleAccount).order_by(ConsoleAccount.id).all()
    return [{
        "id": r.id, "label": r.label,
        "key_hint": ("…" + r.api_key[-4:]) if len(r.api_key) > 4 else ("*" * len(r.api_key)),
        "model": r.model,
    } for r in rows]


@app.post("/claude_console/accounts", tags=["Claude-Konsole"])
def cc_add_account(label: str = Body(...), api_key: str = Body(...), model: str = Body(""), db: Session = Depends(get_db)):
    """Neuen Konsolen-Zugang anlegen. Der API-Key wird vom Benutzer selbst eingegeben
    und ausschliesslich serverseitig gespeichert/verwendet."""
    label = (label or "").strip()
    api_key = (api_key or "").strip()
    if not label or not api_key:
        raise HTTPException(400, "Bezeichnung und API-Key sind erforderlich.")
    row = ConsoleAccount(label=label, api_key=api_key, model=(model or "").strip(), updated_at=datetime.utcnow())
    db.add(row)
    db.commit()
    return {"ok": True, "id": row.id, "label": row.label}


@app.delete("/claude_console/accounts/{account_id}", tags=["Claude-Konsole"])
def cc_delete_account(account_id: int, db: Session = Depends(get_db)):
    row = db.query(ConsoleAccount).filter(ConsoleAccount.id == account_id).first()
    if not row:
        raise HTTPException(404, "Zugang nicht gefunden.")
    db.delete(row)
    db.commit()
    return {"ok": True}


@app.get("/ai_config/test", tags=["KI-Konfiguration"])
def test_ai_config(db: Session = Depends(get_db)):
    """Testet die gespeicherte KI-Konfiguration mit einem Mini-Aufruf."""
    import urllib.request as _ur, json as _js
    row = db.query(AiConfig).first()
    if not row:
        return {"ok": False, "error": "Keine Konfiguration in der Datenbank", "provider": None}
    key      = row.api_key or os.getenv("ANTHROPIC_API_KEY", "")
    provider = row.provider or "claude"
    model    = row.model or ""
    if not key:
        return {"ok": False, "error": "API-Key fehlt", "provider": provider}
    try:
        if provider == "openai":
            model = model or "gpt-4o-mini"
            payload = _js.dumps({
                "model": model, "max_tokens": 5,
                "messages": [{"role": "user", "content": "Ping"}],
            }).encode()
            req = _ur.Request(
                "https://api.openai.com/v1/chat/completions",
                data=payload,
                headers={"Content-Type": "application/json", "Authorization": f"Bearer {key}"},
                method="POST",
            )
            with _ur.urlopen(req, timeout=15) as r:
                result = _js.loads(r.read().decode())
            text = result["choices"][0]["message"]["content"]
        else:
            # Claude via urllib (kein anthropic-Paket nötig)
            model = model or "claude-haiku-4-5-20251001"
            payload = _js.dumps({
                "model": model, "max_tokens": 5,
                "messages": [{"role": "user", "content": "Ping"}],
            }).encode()
            req = _ur.Request(
                "https://api.anthropic.com/v1/messages",
                data=payload,
                headers={
                    "Content-Type": "application/json",
                    "x-api-key": key,
                    "anthropic-version": "2023-06-01",
                },
                method="POST",
            )
            with _ur.urlopen(req, timeout=15) as r:
                result = _js.loads(r.read().decode())
            text = result["content"][0]["text"]
        return {"ok": True, "provider": provider, "model": model, "response": text}
    except Exception as exc:
        return {"ok": False, "provider": provider, "model": model, "error": str(exc)}


# ============================================================================
# 3W SMART DATABASE ENGINE -- API-Endpunkte
# ============================================================================

@app.post("/3w/answers", response_model=ThreeWAnswerOut, status_code=201, tags=["3W-Engine"])
def create_3w_answer(payload: ThreeWAnswerIn, db: Session = Depends(get_db)):
    item = ThreeWAnswer(**payload.model_dump())
    db.add(item); db.commit(); db.refresh(item)
    return item


@app.get("/3w/answers", tags=["3W-Engine"])
def list_3w_answers(
    module: Optional[str] = None, who: Optional[str] = None,
    action_type: Optional[str] = None, sap_system: Optional[str] = None,
    periode: Optional[str] = None, limit: int = 100,
    db: Session = Depends(get_db),
):
    q = db.query(ThreeWAnswer)
    if module:      q = q.filter(ThreeWAnswer.module      == module)
    if who:         q = q.filter(ThreeWAnswer.who         == who)
    if action_type: q = q.filter(ThreeWAnswer.action_type == action_type)
    if sap_system:  q = q.filter(ThreeWAnswer.sap_system  == sap_system)
    if periode:     q = q.filter(ThreeWAnswer.periode      == periode)
    rows = q.order_by(ThreeWAnswer.when_ts.desc()).limit(limit).all()
    return [{"id": r.id, "who": r.who, "action_type": r.action_type,
             "action_desc": r.action_desc, "object_ref": r.object_ref,
             "module": r.module, "business_rule": r.business_rule,
             "why_desc": r.why_desc, "wie": r.wie, "wo": r.wo,
             "womit": r.womit, "risiken": r.risiken, "alternativen": r.alternativen,
             "erfahrung": r.erfahrung, "ergebnis": r.ergebnis,
             "sap_system": r.sap_system, "comp_code": r.comp_code,
             "periode": r.periode, "status": r.status,
             "when_ts": r.when_ts.isoformat()} for r in rows]


@app.get("/3w/stats", tags=["3W-Engine"])
def get_3w_stats(db: Session = Depends(get_db)):
    return {
        "three_w_answers":       db.query(ThreeWAnswer).count(),
        "knowledge_items":       db.query(KnowledgeItem).count(),
        "learning_patterns":     db.query(LearningPattern).count(),
        "structure_suggestions": db.query(StructureSuggestion).count(),
        "governance_rules":      db.query(GovernanceRule).count(),
        "knowledge_universe":    db.query(KnowledgeUniverse).count(),
        "knowledge_relations":   db.query(KnowledgeRelation).count(),
        "decision_requests":     db.query(DecisionRequest).count(),
    }


@app.post("/3w/knowledge", response_model=KnowledgeItemOut, status_code=201, tags=["3W-Engine"])
def create_knowledge_item(payload: KnowledgeItemIn, db: Session = Depends(get_db)):
    existing = db.query(KnowledgeItem).filter(KnowledgeItem.key == payload.key).first()
    if existing:
        for k, v in payload.model_dump().items():
            setattr(existing, k, v)
        existing.updated_at = datetime.utcnow()
        db.commit(); db.refresh(existing)
        return existing
    item = KnowledgeItem(**payload.model_dump())
    db.add(item); db.commit(); db.refresh(item)
    return item


@app.get("/3w/knowledge", tags=["3W-Engine"])
def list_knowledge_items(
    category: Optional[str] = None, source_module: Optional[str] = None,
    active: Optional[int] = 1, db: Session = Depends(get_db),
):
    q = db.query(KnowledgeItem)
    if category:      q = q.filter(KnowledgeItem.category      == category)
    if source_module: q = q.filter(KnowledgeItem.source_module == source_module)
    if active is not None: q = q.filter(KnowledgeItem.active   == active)
    rows = q.order_by(KnowledgeItem.updated_at.desc()).limit(200).all()
    return [{"id": r.id, "category": r.category, "key": r.key, "title": r.title,
             "body": r.body, "source_module": r.source_module, "source_ref": r.source_ref,
             "tags_json": r.tags_json, "confidence": r.confidence, "active": r.active,
             "created_at": r.created_at.isoformat(),
             "updated_at": r.updated_at.isoformat()} for r in rows]


@app.post("/3w/patterns", status_code=201, tags=["3W-Engine"])
def upsert_learning_pattern(
    pattern_type: str, pattern_key: str,
    description: str = "", data_json: str = "{}",
    db: Session = Depends(get_db),
):
    p = db.query(LearningPattern).filter(
        LearningPattern.pattern_type == pattern_type,
        LearningPattern.pattern_key  == pattern_key,
    ).first()
    if p:
        p.occurrence_count += 1
        p.last_seen = datetime.utcnow()
        if description: p.description = description
        if data_json:   p.data_json   = data_json
        db.commit()
        return {"id": p.id, "occurrence_count": p.occurrence_count}
    p = LearningPattern(
        pattern_type=pattern_type, pattern_key=pattern_key,
        description=description, data_json=data_json,
    )
    db.add(p); db.commit(); db.refresh(p)
    return {"id": p.id, "occurrence_count": 1}


@app.get("/3w/patterns", tags=["3W-Engine"])
def list_learning_patterns(pattern_type: Optional[str] = None, db: Session = Depends(get_db)):
    q = db.query(LearningPattern)
    if pattern_type: q = q.filter(LearningPattern.pattern_type == pattern_type)
    rows = q.order_by(LearningPattern.occurrence_count.desc()).limit(100).all()
    return [{"id": r.id, "pattern_type": r.pattern_type, "pattern_key": r.pattern_key,
             "description": r.description, "occurrence_count": r.occurrence_count,
             "last_seen": r.last_seen.isoformat(), "data_json": r.data_json} for r in rows]


@app.post("/3w/suggestions", response_model=StructureSuggestionOut, status_code=201, tags=["3W-Engine"])
def create_suggestion(payload: StructureSuggestionIn, db: Session = Depends(get_db)):
    item = StructureSuggestion(**payload.model_dump())
    db.add(item); db.commit(); db.refresh(item)
    return item


@app.get("/3w/suggestions", tags=["3W-Engine"])
def list_suggestions(status: Optional[str] = None, db: Session = Depends(get_db)):
    q = db.query(StructureSuggestion)
    if status: q = q.filter(StructureSuggestion.status == status)
    rows = q.order_by(StructureSuggestion.proposed_at.desc()).limit(100).all()
    return [{"id": r.id, "stype": r.stype, "title": r.title, "description": r.description,
             "priority": r.priority, "status": r.status, "proposed_by": r.proposed_by,
             "proposed_at": r.proposed_at.isoformat(),
             "notes": r.notes} for r in rows]


@app.patch("/3w/suggestions/{suggestion_id}", tags=["3W-Engine"])
def update_suggestion(suggestion_id: int, status: str, notes: str = "",
                      db: Session = Depends(get_db)):
    item = db.get(StructureSuggestion, suggestion_id)
    if not item:
        raise HTTPException(404, "Vorschlag nicht gefunden")
    item.status = status
    if notes: item.notes = notes
    if status in ("accepted", "rejected", "done"):
        item.decided_at = datetime.utcnow()
    db.commit()
    return {"id": item.id, "status": item.status}


@app.get("/3w/rules", tags=["3W-Engine"])
def list_governance_rules(
    module: Optional[str] = None, active: Optional[int] = None,
    db: Session = Depends(get_db),
):
    q = db.query(GovernanceRule)
    if module: q = q.filter(GovernanceRule.module == module)
    if active is not None: q = q.filter(GovernanceRule.active == active)
    rows = q.order_by(GovernanceRule.rule_id).all()
    return [{"id": r.id, "rule_id": r.rule_id, "module": r.module,
             "title": r.title, "description": r.description,
             "priority": r.priority, "active": r.active,
             "created_at": r.created_at.isoformat()} for r in rows]


@app.post("/3w/rules", response_model=GovernanceRuleOut, status_code=201, tags=["3W-Engine"])
def create_governance_rule(payload: GovernanceRuleIn, db: Session = Depends(get_db)):
    existing = db.query(GovernanceRule).filter(GovernanceRule.rule_id == payload.rule_id).first()
    if existing:
        for k, v in payload.model_dump().items():
            setattr(existing, k, v)
        db.commit(); db.refresh(existing)
        return existing
    item = GovernanceRule(**payload.model_dump())
    db.add(item); db.commit(); db.refresh(item)
    return item


@app.patch("/3w/rules/{rule_id_str}", tags=["3W-Engine"])
def toggle_governance_rule(rule_id_str: str, active: int, db: Session = Depends(get_db)):
    item = db.query(GovernanceRule).filter(GovernanceRule.rule_id == rule_id_str).first()
    if not item:
        raise HTTPException(404, "Regel nicht gefunden")
    item.active = active
    db.commit()
    return {"rule_id": item.rule_id, "active": item.active}


# ============================================================================
# MODULE VERSIONS API — Datei-Snapshots / Backup
# ============================================================================

@app.get("/module-versions", tags=["Versionierung"])
def list_module_versions(db: Session = Depends(get_db)):
    """Alle Module mit ihrer letzten Version."""
    rows = (
        db.query(ModuleVersion)
        .order_by(ModuleVersion.module_name, ModuleVersion.version_number.desc())
        .all()
    )
    # Pro Modul die neueste + alle älteren zurückgeben
    result = []
    for r in rows:
        result.append({
            "id":             r.id,
            "module_name":    r.module_name,
            "version_number": r.version_number,
            "file_path":      r.file_path,
            "file_size":      r.file_size,
            "file_hash":      r.file_hash[:12],
            "triggered_by":   r.triggered_by,
            "description":    r.description,
            "created_at":     r.created_at.isoformat() if r.created_at else "",
        })
    return result


@app.get("/module-versions/{version_id}/content", tags=["Versionierung"])
def get_module_version_content(version_id: int, db: Session = Depends(get_db)):
    """Vollständigen Dateiinhalt einer Version zurückgeben."""
    row = db.query(ModuleVersion).filter(ModuleVersion.id == version_id).first()
    if not row:
        raise HTTPException(404, "Version nicht gefunden")
    return {
        "id":             row.id,
        "module_name":    row.module_name,
        "version_number": row.version_number,
        "file_path":      row.file_path,
        "file_content":   row.file_content,
        "file_size":      row.file_size,
        "triggered_by":   row.triggered_by,
        "description":    row.description,
        "created_at":     row.created_at.isoformat() if row.created_at else "",
    }


@app.post("/module-versions/{version_id}/restore", tags=["Versionierung"])
def restore_module_version(version_id: int, db: Session = Depends(get_db)):
    """Datei einer Version wiederherstellen (Backup→Datei schreiben)."""
    import shutil, os
    row = db.query(ModuleVersion).filter(ModuleVersion.id == version_id).first()
    if not row:
        raise HTTPException(404, "Version nicht gefunden")
    file_path = row.file_path
    # Aktuellen Stand als Sicherung daneben speichern
    if os.path.exists(file_path):
        backup_path = file_path + ".before_restore"
        shutil.copy2(file_path, backup_path)
    try:
        with open(file_path, "w", encoding="utf-8") as f:
            f.write(row.file_content)
    except Exception as e:
        raise HTTPException(500, f"Schreiben fehlgeschlagen: {e}")
    return {
        "status":         "restored",
        "module_name":    row.module_name,
        "version_number": row.version_number,
        "file_path":      file_path,
    }


@app.post("/module-versions/save", tags=["Versionierung"], status_code=201)
def save_module_version_manual(
    payload: dict,
    db: Session = Depends(get_db)
):
    """Manuellen Snapshot einer Datei speichern.
    Body: { file_path, triggered_by?, description? }
    """
    import hashlib, os
    file_path    = payload.get("file_path", "")
    triggered_by = payload.get("triggered_by", "manuell")
    description  = payload.get("description", "")
    if not file_path or not os.path.exists(file_path):
        raise HTTPException(400, f"Datei nicht gefunden: {file_path}")
    with open(file_path, "r", encoding="utf-8", errors="replace") as f:
        content = f.read()
    file_hash   = hashlib.sha256(content.encode()).hexdigest()
    module_name = os.path.basename(file_path)
    # Duplikat-Schutz
    last = (db.query(ModuleVersion)
              .filter(ModuleVersion.module_name == module_name)
              .order_by(ModuleVersion.version_number.desc())
              .first())
    if last and last.file_hash == file_hash:
        return {"status": "unchanged", "version_number": last.version_number, "id": last.id}
    next_ver = (last.version_number + 1) if last else 1
    row = ModuleVersion(
        module_name    = module_name,
        version_number = next_ver,
        file_path      = file_path,
        file_content   = content,
        file_hash      = file_hash,
        file_size      = len(content.encode()),
        triggered_by   = triggered_by,
        description    = description,
    )
    db.add(row); db.commit(); db.refresh(row)
    return {"status": "saved", "version_number": next_ver, "id": row.id}


@app.delete("/module-versions/{version_id}", tags=["Versionierung"])
def delete_module_version(version_id: int, db: Session = Depends(get_db)):
    """Einzelne Version aus der DB löschen."""
    row = db.query(ModuleVersion).filter(ModuleVersion.id == version_id).first()
    if not row:
        raise HTTPException(404, "Version nicht gefunden")
    db.delete(row); db.commit()
    return {"status": "deleted", "id": version_id}


# ============================================================================
# KNOWLEDGE UNIVERSE API -- 13-Schichten-Wissensmodell
# ============================================================================

@app.post("/knowledge", response_model=KnowledgeUniverseOut, status_code=201, tags=["Knowledge-Universe"])
def create_knowledge(payload: KnowledgeUniverseIn, db: Session = Depends(get_db)):
    existing = db.query(KnowledgeUniverse).filter(KnowledgeUniverse.key == payload.key).first()
    if existing:
        for k, v in payload.model_dump().items():
            setattr(existing, k, v)
        existing.updated_at = datetime.utcnow()
        db.commit(); db.refresh(existing)
        return existing
    item = KnowledgeUniverse(**payload.model_dump())
    db.add(item); db.commit(); db.refresh(item)
    return item


@app.get("/knowledge", tags=["Knowledge-Universe"])
def list_knowledge(
    layer: Optional[str] = None, object_type: Optional[str] = None,
    source_module: Optional[str] = None, active: Optional[int] = 1,
    search: Optional[str] = None, limit: int = 100,
    db: Session = Depends(get_db),
):
    q = db.query(KnowledgeUniverse)
    if layer:         q = q.filter(KnowledgeUniverse.layer == layer)
    if object_type:   q = q.filter(KnowledgeUniverse.object_type == object_type)
    if source_module: q = q.filter(KnowledgeUniverse.source_module == source_module)
    if active is not None: q = q.filter(KnowledgeUniverse.active == active)
    if search:
        like = f"%{search}%"
        q = q.filter(
            (KnowledgeUniverse.title.ilike(like)) |
            (KnowledgeUniverse.summary.ilike(like)) |
            (KnowledgeUniverse.tags_json.ilike(like))
        )
    rows = q.order_by(KnowledgeUniverse.importance.desc(),
                      KnowledgeUniverse.updated_at.desc()).limit(limit).all()
    return [{"id": r.id, "layer": r.layer, "object_type": r.object_type,
             "key": r.key, "title": r.title, "summary": r.summary,
             "confidence": r.confidence, "importance": r.importance,
             "source_module": r.source_module, "source_type": r.source_type,
             "created_by": r.created_by, "tags_json": r.tags_json,
             "active": r.active, "created_at": r.created_at.isoformat(),
             "updated_at": r.updated_at.isoformat()} for r in rows]


@app.get("/knowledge/universe/{ku_id}", tags=["Knowledge-Universe"])
def get_ku_entry(ku_id: int, db: Session = Depends(get_db)):
    r = db.get(KnowledgeUniverse, ku_id)
    if not r:
        raise HTTPException(404)
    return {"id": r.id, "layer": r.layer, "object_type": r.object_type,
            "key": r.key, "title": r.title, "summary": r.summary,
            "confidence": r.confidence, "importance": r.importance,
            "source_module": r.source_module, "source_type": r.source_type,
            "created_by": r.created_by, "tags_json": r.tags_json,
            "active": r.active, "created_at": r.created_at.isoformat(),
            "updated_at": r.updated_at.isoformat()}


@app.patch("/knowledge/universe/{ku_id}", tags=["Knowledge-Universe"])
def patch_ku_entry(ku_id: int, payload: dict, db: Session = Depends(get_db)):
    r = db.get(KnowledgeUniverse, ku_id)
    if not r:
        raise HTTPException(404)
    for k, v in payload.items():
        if hasattr(r, k):
            setattr(r, k, v)
    r.updated_at = datetime.utcnow()
    db.commit()
    return {"ok": True}


@app.delete("/knowledge/universe/{ku_id}", status_code=204, tags=["Knowledge-Universe"])
def delete_ku_entry(ku_id: int, db: Session = Depends(get_db)):
    r = db.get(KnowledgeUniverse, ku_id)
    if r:
        db.delete(r); db.commit()


# ── Decision Requests ────────────────────────────────────────────────────────

class DecisionRequestIn(BaseModel):
    question:       str
    recommendation: str = ""
    confidence:     float = 0.0
    module:         str = ""
    asked_by:       str = ""


@app.post("/decisions", response_model=dict, status_code=201, tags=["Decision-Engine"])
def create_decision(payload: DecisionRequestIn, db: Session = Depends(get_db)):
    item = DecisionRequest(**payload.model_dump())
    db.add(item); db.commit(); db.refresh(item)
    return {"id": item.id, "status": item.status}


# ============================================================================
# KNOWLEDGE DECISION ENGINE -- Argumentations- und Begruendungslogik
# ============================================================================

def _run_decision_engine(question: str, context: dict, module: str, db) -> dict:
    """Regelbasierte Entscheidungslogik aus Knowledge Universe + Governance Rules."""
    import json as _json2
    keywords = [w for w in question.lower().split() if len(w) > 3][:8]
    knowledge_refs, pro_args, contra_args, risks, alternatives = [], [], [], [], []
    confidence_sum, confidence_count = 0, 0

    for kw in keywords:
        items = db.query(KnowledgeUniverse).filter(
            KnowledgeUniverse.active == 1,
            (KnowledgeUniverse.title.ilike(f"%{kw}%")) |
            (KnowledgeUniverse.summary.ilike(f"%{kw}%")) |
            (KnowledgeUniverse.tags_json.ilike(f"%{kw}%"))
        ).limit(5).all()
        for item in items:
            if item.id not in [r["id"] for r in knowledge_refs]:
                knowledge_refs.append({"id": item.id, "layer": item.layer,
                                       "title": item.title, "confidence": item.confidence})
                confidence_sum += item.confidence; confidence_count += 1
                if item.layer in ("rule", "finance", "sap", "business"):
                    pro_args.append(f"[{item.layer.upper()}] {item.title}: {item.summary[:120]}")
                elif item.layer == "risk":
                    risks.append(f"{item.title}: {item.summary[:120]}")
                elif item.layer == "experience":
                    pro_args.append(f"[ERFAHRUNG] {item.title}: {item.summary[:120]}")

    rules = db.query(GovernanceRule).filter(GovernanceRule.active == 1).all()
    matching_rules = []
    for rule in rules:
        rule_terms = (rule.title + " " + rule.description).lower()
        if any(kw in rule_terms for kw in keywords):
            matching_rules.append(rule)
            pro_args.append(f"[APP-REGEL {rule.rule_id}] {rule.title}")
            confidence_sum += 4; confidence_count += 1

    past = db.query(DecisionRequest).filter(
        DecisionRequest.status == "archived",
        DecisionRequest.outcome_correct == 1
    ).order_by(DecisionRequest.decided_at.desc()).limit(3).all()
    for p in past:
        if any(kw in p.question.lower() for kw in keywords):
            alternatives.append(f"Fruehere Entscheidung: {p.question[:80]} -> {p.recommendation[:80]}")

    risk_items = db.query(KnowledgeUniverse).filter(
        KnowledgeUniverse.layer == "risk", KnowledgeUniverse.active == 1).limit(5).all()
    for ri in risk_items:
        if any(kw in (ri.title + ri.summary).lower() for kw in keywords):
            if ri.title not in risks:
                risks.append(f"{ri.title}: {ri.summary[:100]}")
            contra_args.append(f"[RISIKO] {ri.title}")

    patterns = db.query(LearningPattern).filter(
        LearningPattern.pattern_type == "fehler").limit(3).all()
    for pat in patterns:
        if any(kw in pat.description.lower() for kw in keywords):
            contra_args.append(f"[LERNMUSTER] {pat.description[:100]}")

    if confidence_count > 0:
        avg_conf = confidence_sum / confidence_count
        rule_bonus = min(len(matching_rules) * 0.3, 1.0)
        raw_conf = min(avg_conf + rule_bonus, 5.0)
    else:
        raw_conf = 2.0
    confidence = max(1, min(5, round(raw_conf)))

    if confidence >= 4 and len(pro_args) > 0 and len(contra_args) == 0:
        recommendation = (f"Empfehlung: AUSFUEHREN. {len(pro_args)} unterstuetzende Argumente, "
                          f"keine kritischen Risiken. Konfidenz: {confidence}/5.")
    elif confidence >= 3:
        recommendation = (f"Empfehlung: MIT VORSICHT AUSFUEHREN. {len(pro_args)} Pro-Argumente, "
                          f"{len(contra_args)} Gegenargumente. Konfidenz: {confidence}/5.")
    else:
        recommendation = (f"Empfehlung: PRUEFUNG ERFORDERLICH. Unzureichendes Wissen. "
                          f"Konfidenz: {confidence}/5. Manuelle Ueberpruefung empfohlen.")

    rationale = (f"Basierend auf {len(knowledge_refs)} Wissensobjekten, "
                 f"{len(matching_rules)} App-Regeln, {len(past)} frueheren Entscheidungen. "
                 f"Modul: {module or 'global'}.")

    return {
        "recommendation":    recommendation,
        "arguments_pro":     _json2.dumps(pro_args,       ensure_ascii=False),
        "arguments_contra":  _json2.dumps(contra_args,    ensure_ascii=False),
        "risks_json":        _json2.dumps(risks,           ensure_ascii=False),
        "alternatives_json": _json2.dumps(alternatives,   ensure_ascii=False),
        "knowledge_refs":    _json2.dumps(knowledge_refs,  ensure_ascii=False),
        "confidence":        confidence,
        "rationale":         rationale,
    }


@app.post("/decisions", response_model=DecisionOut, status_code=201, tags=["Decision-Engine"])
def request_decision(payload: DecisionRequestIn, db: Session = Depends(get_db)):
    """Knowledge Decision Engine: Fragt Knowledge Universe ab und gibt begruendete Empfehlung."""
    import json as _json2
    ctx = {}
    try: ctx = _json2.loads(payload.context_json)
    except Exception: pass
    result = _run_decision_engine(payload.question, ctx, payload.module, db)
    req = DecisionRequest(
        question=payload.question, context_json=payload.context_json,
        asked_by=payload.asked_by, module=payload.module,
        status="decided", decided_by="engine", decided_at=datetime.utcnow(),
        **result,
    )
    db.add(req); db.commit(); db.refresh(req)
    return req


@app.get("/decisions", tags=["Decision-Engine"])
def list_decisions(
    module: Optional[str] = None, asked_by: Optional[str] = None,
    status: Optional[str] = None, limit: int = 50,
    db: Session = Depends(get_db),
):
    q = db.query(DecisionRequest)
    if module:   q = q.filter(DecisionRequest.module   == module)
    if asked_by: q = q.filter(DecisionRequest.asked_by == asked_by)
    if status:   q = q.filter(DecisionRequest.status   == status)
    rows = q.order_by(DecisionRequest.created_at.desc()).limit(limit).all()
    return [{"id": r.id, "question": r.question, "recommendation": r.recommendation,
             "confidence": r.confidence, "status": r.status, "module": r.module,
             "asked_by": r.asked_by, "created_at": r.created_at.isoformat(),
             "decided_at": r.decided_at.isoformat() if r.decided_at else None} for r in rows]


@app.get("/decisions/stats/summary", tags=["Decision-Engine"])
def decision_stats(db: Session = Depends(get_db)):
    total    = db.query(DecisionRequest).count()
    archived = db.query(DecisionRequest).filter(DecisionRequest.status == "archived").count()
    correct  = db.query(DecisionRequest).filter(DecisionRequest.outcome_correct == 1).count()
    return {"total": total, "archived": archived, "correct_outcomes": correct,
            "accuracy": round(correct / max(archived, 1) * 100, 1)}


@app.get("/decisions/{decision_id}", response_model=DecisionOut, tags=["Decision-Engine"])
def get_decision(decision_id: int, db: Session = Depends(get_db)):
    item = db.get(DecisionRequest, decision_id)
    if not item:
        raise HTTPException(404, "Entscheidung nicht gefunden")
    return item


@app.patch("/decisions/{decision_id}/feedback", tags=["Decision-Engine"])
def decision_feedback(
    decision_id: int, outcome_correct: int, outcome_note: str = "",
    db: Session = Depends(get_db),
):
    """Feedback-Loop: War die Entscheidung korrekt? Lerneffekt -> Experience Layer."""
    import json as _json2
    item = db.get(DecisionRequest, decision_id)
    if not item:
        raise HTTPException(404, "Entscheidung nicht gefunden")
    item.outcome_correct = outcome_correct
    item.outcome_note    = outcome_note
    item.status          = "archived"
    db.commit()
    if outcome_correct == 1:
        exp_key = f"decision_outcome_{item.id}"
        if not db.query(KnowledgeUniverse).filter(KnowledgeUniverse.key == exp_key).first():
            exp = KnowledgeUniverse(
                layer="experience", object_type="decision",
                key=exp_key,
                title=f"Entscheidung: {item.question[:80]}",
                summary=item.recommendation[:200],
                body_json=_json2.dumps({"question": item.question,
                    "recommendation": item.recommendation,
                    "confidence": item.confidence, "module": item.module,
                    "outcome_note": outcome_note}, ensure_ascii=False),
                confidence=item.confidence, importance=3,
                source_module=item.module or "decision_engine",
                source_ref=f"decision:{item.id}", source_type="automatic",
                created_by=item.asked_by or "system",
            )
            db.add(exp); db.commit()
            log.info("Lerneffekt: Decision #%d als Erfahrung gespeichert.", item.id)
    return {"id": item.id, "outcome_correct": item.outcome_correct, "status": item.status}


# ============================================================================
# DB-KONFIGURATION  –  GET /db-config  ·  /test  ·  /set  ·  /migrate
# ============================================================================

@app.get("/db-config", tags=["DB-Konfiguration"])
def get_db_config():
    """Aktuelle DB-Verbindung + Tabellenstatistiken."""
    import sqlite3 as _sq
    p = pathlib.Path(_DB_PATH)
    tables: dict = {}
    conn_ok = False
    conn_err = ""
    try:
        con = _sq.connect(_DB_PATH, timeout=5)
        cur = con.cursor()
        cur.execute("SELECT name FROM sqlite_master WHERE type='table' ORDER BY name")
        for (tname,) in cur.fetchall():
            try:
                cur.execute(f'SELECT COUNT(*) FROM "{tname}"')
                tables[tname] = cur.fetchone()[0]
            except Exception:
                tables[tname] = -1
        con.close()
        conn_ok = True
    except Exception as exc:
        conn_err = str(exc)

    cfg_meta: dict = {}
    if _CONFIG_FILE.exists():
        try:
            cfg_meta = _json.loads(_CONFIG_FILE.read_text(encoding="utf-8"))
        except Exception:
            pass

    return {
        "db_path":          _DB_PATH,
        "db_exists":        p.exists(),
        "db_size_bytes":    p.stat().st_size if p.exists() else 0,
        "connection_ok":    conn_ok,
        "connection_error": conn_err,
        "table_count":      len(tables),
        "tables":           tables,
        "config_file":      str(_CONFIG_FILE),
        "config_active":    _CONFIG_FILE.exists(),
        "config_meta":      cfg_meta,
        "default_target":   "Z:\\DB\\orchestrator.db",
    }


@app.post("/db-config/test", tags=["DB-Konfiguration"])
def test_db_path(payload: dict):
    """Testet, ob ein Pfad beschreibbar und als SQLite-DB nutzbar ist."""
    import sqlite3 as _sq
    db_path = payload.get("db_path", "").strip()
    if not db_path:
        raise HTTPException(400, "db_path fehlt")
    p = pathlib.Path(db_path)
    if not p.parent.exists():
        return {"status": "error",
                "message": f"Verzeichnis nicht gefunden: {p.parent}"}
    try:
        con = _sq.connect(str(p), timeout=5)
        con.execute("PRAGMA journal_mode=WAL")
        con.execute("CREATE TABLE IF NOT EXISTS _yconn_probe (id INTEGER PRIMARY KEY)")
        con.execute("INSERT INTO _yconn_probe VALUES (NULL)")
        con.execute("DELETE FROM _yconn_probe")
        con.execute("DROP TABLE _yconn_probe")
        con.commit()
        con.close()
        # Temporäre Testdatei wieder löschen (nur wenn neu angelegt)
        is_new = p.exists() and p.stat().st_size < 4096
        exists_before = p.exists()
        return {
            "status":       "ok",
            "message":      "Verbindung und Schreibzugriff OK",
            "db_path":      str(p),
            "dir_exists":   True,
            "file_exists":  exists_before,
            "size_bytes":   p.stat().st_size if p.exists() else 0,
        }
    except Exception as exc:
        return {"status": "error", "message": str(exc)}


@app.post("/db-config/set", tags=["DB-Konfiguration"])
def set_db_config(payload: dict):
    """Speichert neuen DB-Pfad in db_config.json. Neustart erforderlich."""
    db_path    = payload.get("db_path", "").strip()
    updated_by = payload.get("updated_by", "manuell")
    if not db_path:
        raise HTTPException(400, "db_path fehlt")
    p = pathlib.Path(db_path)
    if not p.parent.exists():
        raise HTTPException(400, f"Verzeichnis nicht gefunden: {p.parent}")
    cfg = {
        "db_path":       str(p),
        "db_dir":        str(p.parent),
        "previous_path": _DB_PATH,
        "updated_at":    datetime.utcnow().isoformat(),
        "updated_by":    updated_by,
    }
    try:
        _CONFIG_FILE.write_text(
            _json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8"
        )
        log.info("DB-Konfiguration geändert → %s (durch %s)", db_path, updated_by)
    except Exception as exc:
        raise HTTPException(500, f"Config-Datei konnte nicht gespeichert werden: {exc}")
    return {
        "status":          "saved",
        "message":         "Konfiguration gespeichert. Orchestrator jetzt neu starten.",
        "db_path":         str(p),
        "restart_required": True,
    }


@app.get("/server-info", tags=["System"])
def server_info():
    """Gibt Netzwerk-IP, Hostname und Zugriffs-URL des Servers zurück."""
    import socket as _sock
    hostname = _sock.gethostname()
    # Primäre Netzwerk-IP ermitteln (nicht 127.0.0.1)
    primary_ip = "127.0.0.1"
    try:
        s = _sock.socket(_sock.AF_INET, _sock.SOCK_DGRAM)
        s.connect(("8.8.8.8", 80))
        primary_ip = s.getsockname()[0]
        s.close()
    except Exception:
        pass
    # Alle Netzwerk-IPs sammeln
    all_ips = []
    try:
        for info in _sock.getaddrinfo(hostname, None, _sock.AF_INET):
            ip = info[4][0]
            if ip not in all_ips:
                all_ips.append(ip)
    except Exception:
        all_ips = [primary_ip]
    port = 8000
    return {
        "hostname":    hostname,
        "primary_ip":  primary_ip,
        "all_ips":     all_ips,
        "port":        port,
        "cockpit_url": f"http://{primary_ip}:{port}/cockpit/startseite.html",
        "login_url":   f"http://{primary_ip}:{port}/cockpit/login.html",
        "api_docs":    f"http://{primary_ip}:{port}/docs",
        "db_path":     _DB_PATH,
    }


# ── Backup ────────────────────────────────────────────────────────────────────
_BACKUP_VERSION_FILE = pathlib.Path(__file__).parent.parent / "backups" / "backup_version.json"
_BACKUP_DIR          = pathlib.Path(__file__).parent.parent / "backups"
_BACKUP_SCRIPT       = pathlib.Path(__file__).parent.parent / "backup.py"


@app.get("/backup/list", tags=["Backup"])
def backup_list():
    """Gibt die Backup-Historie zurück."""
    if not _BACKUP_VERSION_FILE.exists():
        return {"version": 0, "backups": []}
    import json as _j
    try:
        data = _j.loads(_BACKUP_VERSION_FILE.read_text(encoding="utf-8"))
        # Datei-Existenz prüfen
        for b in data.get("backups", []):
            f = _BACKUP_DIR / b["filename"]
            b["exists"] = f.exists()
            b["path"]   = str(f)
        return data
    except Exception as exc:
        raise HTTPException(500, f"Fehler beim Lesen der Backup-Historie: {exc}")


@app.post("/backup/create", tags=["Backup"])
def backup_create(payload: dict = {}):
    """Erstellt einen neuen App-Backup (läuft synchron, dauert ~5s)."""
    import subprocess as _sp
    import sys as _sys
    note = (payload or {}).get("note", "")
    args = [_sys.executable, str(_BACKUP_SCRIPT)]
    if note:
        args += ["--note", note]
    try:
        result = _sp.run(
            args,
            capture_output=True, text=True, timeout=120,
            cwd=str(_BACKUP_SCRIPT.parent),
        )
        if result.returncode != 0:
            raise HTTPException(500, f"Backup fehlgeschlagen: {result.stderr or result.stdout}")
        # Neu gelesene Version zurückgeben
        if _BACKUP_VERSION_FILE.exists():
            import json as _j
            data = _j.loads(_BACKUP_VERSION_FILE.read_text(encoding="utf-8"))
            last = data["backups"][-1] if data["backups"] else {}
            return {"status": "ok", "backup": last, "output": result.stdout}
        return {"status": "ok", "output": result.stdout}
    except HTTPException:
        raise
    except Exception as exc:
        raise HTTPException(500, str(exc))


@app.delete("/backup/{filename}", tags=["Backup"])
def backup_delete(filename: str):
    """Löscht eine Backup-ZIP-Datei und den Eintrag aus der Historie."""
    import json as _j
    # Sicherheitsprüfung: nur .zip, kein Pfad-Traversal
    if "/" in filename or "\\" in filename or not filename.endswith(".zip"):
        raise HTTPException(400, "Ungültiger Dateiname")
    f = _BACKUP_DIR / filename
    if f.exists():
        f.unlink()
    # Aus JSON entfernen
    if _BACKUP_VERSION_FILE.exists():
        data = _j.loads(_BACKUP_VERSION_FILE.read_text(encoding="utf-8"))
        data["backups"] = [b for b in data["backups"] if b["filename"] != filename]
        _BACKUP_VERSION_FILE.write_text(_j.dumps(data, indent=2, ensure_ascii=False), encoding="utf-8")
    return {"status": "ok"}


@app.post("/db-config/migrate", tags=["DB-Konfiguration"])
def migrate_db(payload: dict):
    """Kopiert alle Daten der aktuellen DB in eine neue Zieldatei (SQLite backup API)."""
    import sqlite3 as _sq
    target = payload.get("target_path", "").strip()
    if not target:
        raise HTTPException(400, "target_path fehlt")
    tp = pathlib.Path(target)
    if not tp.parent.exists():
        raise HTTPException(400, f"Zielverzeichnis nicht gefunden: {tp.parent}")
    if tp.resolve() == pathlib.Path(_DB_PATH).resolve():
        raise HTTPException(400, "Quelle und Ziel sind identisch")
    try:
        src = _sq.connect(_DB_PATH, timeout=10)
        dst = _sq.connect(str(tp), timeout=10)
        src.backup(dst, pages=200)   # pages=-1 = alles auf einmal; 200 = schonend
        src.close()
        dst.close()
        size = tp.stat().st_size
        log.info("DB-Migration abgeschlossen: %s → %s (%d bytes)", _DB_PATH, target, size)
        return {
            "status":           "ok",
            "message":          f"Migration erfolgreich – {size:,} Bytes kopiert",
            "source_path":      _DB_PATH,
            "target_path":      str(tp),
            "target_size_bytes": size,
        }
    except Exception as exc:
        raise HTTPException(500, f"Migration fehlgeschlagen: {exc}")

# ── Rückstellungs-Request-Endpoints ──────────────────────────────────────────
@app.get("/rueckstellung/requests", response_model=List[RueckstellungOut], tags=["Rückstellung"])
def list_rueckstellungen(status: str = "", submitted_by: str = "", db: Session = Depends(get_db)):
    q = db.query(RueckstellungRequest)
    if status:
        q = q.filter(RueckstellungRequest.status == status)
    if submitted_by:
        q = q.filter(RueckstellungRequest.submitted_by == submitted_by)
    return q.order_by(RueckstellungRequest.created_at.desc()).all()


def _get_rueck_smtp(db) -> "RueckstellungSmtpConfig | None":
    """Liefert aktive SMTP-Config aus DB, oder None."""
    try:
        cfg = db.query(RueckstellungSmtpConfig).filter(
            RueckstellungSmtpConfig.aktiv == 1
        ).first()
        return cfg
    except Exception:
        return None


def _send_approval_email(
    to_email: str, to_name: str,
    submitted_by: str, submitted_by_email: str,
    req_id: int, betrag: float, beschreibung: str,
    kategorie: str = "", periode: str = "",
    db=None,
) -> None:
    """Sendet HTML-Freigabe-Benachrichtigung per E-Mail (nur wenn SMTP konfiguriert)."""
    import smtplib, ssl, os
    from email.mime.multipart import MIMEMultipart
    from email.mime.text import MIMEText

    # ── SMTP-Konfiguration: DB hat Vorrang, sonst .env ──────────────────────
    smtp_host = smtp_user = smtp_pass = smtp_from = ""
    smtp_port = 587
    smtp_tls  = 1  # 1=STARTTLS, 2=SSL, 0=plain
    if db:
        cfg = _get_rueck_smtp(db)
        if cfg and cfg.smtp_host:
            smtp_host = cfg.smtp_host
            smtp_port = cfg.smtp_port or 587
            smtp_user = cfg.smtp_user
            smtp_pass = cfg.smtp_pass
            smtp_from = cfg.smtp_from or cfg.smtp_user
            smtp_tls  = cfg.smtp_tls
    if not smtp_host:
        smtp_host = os.getenv("SMTP_HOST", "")
        smtp_port = int(os.getenv("SMTP_PORT", "587"))
        smtp_user = os.getenv("SMTP_USER", "")
        smtp_pass = os.getenv("SMTP_PASS", "")
        smtp_from = os.getenv("SMTP_FROM", smtp_user)
    if not smtp_host or not to_email:
        log.info("E-Mail-Benachrichtigung übersprungen (kein SMTP oder kein Empfänger).")
        return

    app_url = "https://localhost:8000/cockpit/rueckstellung.html"
    betrag_fmt = f"{betrag:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    html_body = f"""<!DOCTYPE html>
<html><head><meta charset="utf-8">
<style>
  body{{font-family:Arial,sans-serif;background:#f4f4f7;margin:0;padding:20px}}
  .card{{background:#fff;border-radius:10px;max-width:600px;margin:0 auto;
         box-shadow:0 2px 12px rgba(0,0,0,.1);overflow:hidden}}
  .header{{background:#1a1a2e;padding:24px 28px;color:#fff}}
  .header h2{{margin:0;font-size:20px;color:#fb7185}}
  .header p{{margin:6px 0 0;color:#94a3b8;font-size:13px}}
  .body{{padding:24px 28px}}
  .label{{font-size:11px;color:#64748b;font-weight:700;text-transform:uppercase;
          letter-spacing:.06em;margin-bottom:2px}}
  .value{{font-size:14px;color:#1e293b;margin-bottom:14px}}
  .highlight{{font-size:22px;font-weight:700;color:#fb7185}}
  .btn{{display:inline-block;background:#fb7185;color:#fff;padding:12px 28px;
        border-radius:8px;text-decoration:none;font-weight:700;font-size:14px;
        margin-top:16px}}
  .footer{{background:#f8fafc;border-top:1px solid #e2e8f0;padding:14px 28px;
           font-size:11px;color:#94a3b8;text-align:center}}
  .from-badge{{background:#fef3c7;border:1px solid #fcd34d;border-radius:6px;
               padding:8px 12px;font-size:12px;color:#92400e;margin-bottom:16px}}
</style></head><body>
<div class="card">
  <div class="header">
    <h2>📋 Rückstellungsantrag – Freigabe erforderlich</h2>
    <p>YCONN SAP Finance Cockpit · Antrag #{req_id}</p>
  </div>
  <div class="body">
    <p>Hallo <strong>{to_name}</strong>,</p>
    <div class="from-badge">
      ✉ Diese Anfrage wurde von <strong>{submitted_by}</strong>
      {f'&lt;{submitted_by_email}&gt;' if submitted_by_email else ''} eingereicht.
    </div>
    <div class="label">Betrag</div>
    <div class="highlight">{betrag_fmt} EUR</div>
    <div class="label">Beschreibung</div>
    <div class="value">{beschreibung}</div>
    <div class="label">Kategorie</div>
    <div class="value">{kategorie or '—'}</div>
    <div class="label">Periode</div>
    <div class="value">{periode or '—'}</div>
    <div class="label">Antrag-Nr.</div>
    <div class="value">#{req_id}</div>
    <a href="{app_url}" class="btn">🔐 Zur Freigabe öffnen</a>
  </div>
  <div class="footer">
    YCONN SAP Finance Robots · Bitte nicht auf diese E-Mail antworten.
    {f'Bei Rückfragen wenden Sie sich an {submitted_by} ({submitted_by_email}).' if submitted_by_email else ''}
  </div>
</div>
</body></html>"""

    # Fallback-Plaintext
    plain_body = (
        f"Hallo {to_name},\n\n"
        f"Antrag #{req_id} von {submitted_by} benötigt Ihre Freigabe.\n"
        f"Betrag: {betrag_fmt} EUR\n"
        f"Beschreibung: {beschreibung}\n\n"
        f"Bitte öffnen Sie: {app_url}\n\n"
        f"YCONN SAP Finance Robots"
    )

    msg = MIMEMultipart("alternative")
    msg["Subject"] = f"[YCONN] Rückstellungsantrag #{req_id} – Freigabe von {submitted_by}"
    msg["From"]    = f"{submitted_by} via YCONN <{smtp_from}>" if submitted_by else smtp_from
    msg["To"]      = to_email
    if submitted_by_email:
        msg["Reply-To"] = f"{submitted_by} <{submitted_by_email}>" if submitted_by else submitted_by_email
    msg.attach(MIMEText(plain_body, "plain", "utf-8"))
    msg.attach(MIMEText(html_body,  "html",  "utf-8"))

    try:
        if smtp_tls == 2:   # SSL
            ctx = ssl.create_default_context()
            with smtplib.SMTP_SSL(smtp_host, smtp_port, context=ctx, timeout=15) as s:
                if smtp_user: s.login(smtp_user, smtp_pass)
                s.sendmail(smtp_from, [to_email], msg.as_string())
        else:               # STARTTLS oder plain
            with smtplib.SMTP(smtp_host, smtp_port, timeout=15) as s:
                if smtp_tls == 1:
                    s.starttls()
                if smtp_user: s.login(smtp_user, smtp_pass)
                s.sendmail(smtp_from, [to_email], msg.as_string())
        log.info("Approval-E-Mail an %s gesendet (Antrag #%d).", to_email, req_id)
    except Exception as exc:
        log.warning("E-Mail-Versand fehlgeschlagen: %s", exc)


@app.post("/rueckstellung/requests", response_model=RueckstellungOut, status_code=201, tags=["Rückstellung"])
def create_rueckstellung(payload: RueckstellungIn, db: Session = Depends(get_db)):
    # 3-Schritt-Workflow: immer ausstehend (Approval erforderlich)
    req = RueckstellungRequest(
        **payload.model_dump(),
        requires_approval=1,
        status="ausstehend"
    )
    db.add(req)
    db.commit()
    db.refresh(req)
    db.add(RueckstellungApproval(request_id=req.id, action="submitted",
                                  actor=payload.submitted_by, comment="Antrag zur Genehmigung eingereicht"))
    db.commit()
    db.refresh(req)
    # E-Mail an Genehmiger senden
    if payload.approver_email:
        _send_approval_email(
            to_email=payload.approver_email,
            to_name=payload.approver_name or payload.approver_email,
            submitted_by=payload.submitted_by,
            submitted_by_email=payload.submitted_by_email,
            req_id=req.id,
            betrag=payload.betrag,
            beschreibung=payload.beschreibung,
            kategorie=payload.kategorie,
            periode=getattr(payload, "buchungsperiode", ""),
            db=db,
        )
    return req


# ── SMTP-Konfiguration ───────────────────────────────────────────────────────

class SmtpConfigSchema(BaseModel):
    smtp_host: str = ""
    smtp_port: int = 587
    smtp_user: str = ""
    smtp_pass: str = ""   # leer = unverändert lassen
    smtp_from: str = ""
    smtp_tls: int = 1
    aktiv: int = 0


@app.get("/rueckstellung/smtp-config", tags=["Rückstellung"])
def get_rueck_smtp_config(db: Session = Depends(get_db)):
    cfg = db.get(RueckstellungSmtpConfig, 1)
    if not cfg:
        cfg = RueckstellungSmtpConfig(id=1)
    return {
        "smtp_host": cfg.smtp_host,
        "smtp_port": cfg.smtp_port,
        "smtp_user": cfg.smtp_user,
        "smtp_pass": "",  # nie zurückgeben
        "smtp_from": cfg.smtp_from,
        "smtp_tls": cfg.smtp_tls,
        "aktiv": cfg.aktiv,
    }


@app.put("/rueckstellung/smtp-config", tags=["Rückstellung"])
def save_rueck_smtp_config(payload: SmtpConfigSchema, db: Session = Depends(get_db)):
    cfg = db.get(RueckstellungSmtpConfig, 1)
    if not cfg:
        cfg = RueckstellungSmtpConfig(id=1)
        db.add(cfg)
    cfg.smtp_host = payload.smtp_host
    cfg.smtp_port = payload.smtp_port
    cfg.smtp_user = payload.smtp_user
    if payload.smtp_pass:          # nur überschreiben wenn neu eingegeben
        cfg.smtp_pass = payload.smtp_pass
    cfg.smtp_from = payload.smtp_from or payload.smtp_user
    cfg.smtp_tls  = payload.smtp_tls
    cfg.aktiv     = payload.aktiv
    db.commit()
    return {"ok": True}


@app.post("/rueckstellung/smtp-config/test", tags=["Rückstellung"])
def test_rueck_smtp_config(payload: SmtpConfigSchema, db: Session = Depends(get_db)):
    """Sendet eine Test-E-Mail, um die SMTP-Einstellungen zu prüfen."""
    import smtplib, ssl
    from email.mime.text import MIMEText

    # Passwort: aus Payload, sonst aus DB
    smtp_pass = payload.smtp_pass
    if not smtp_pass:
        cfg = db.get(RueckstellungSmtpConfig, 1)
        smtp_pass = cfg.smtp_pass if cfg else ""

    try:
        msg = MIMEText("YCONN SMTP-Test erfolgreich!", "plain", "utf-8")
        msg["Subject"] = "[YCONN] SMTP-Test"
        msg["From"]    = payload.smtp_from or payload.smtp_user
        msg["To"]      = payload.smtp_from or payload.smtp_user
        if payload.smtp_tls == 2:
            ctx = ssl.create_default_context()
            with smtplib.SMTP_SSL(payload.smtp_host, payload.smtp_port, context=ctx, timeout=10) as s:
                if payload.smtp_user: s.login(payload.smtp_user, smtp_pass)
                s.sendmail(msg["From"], [msg["To"]], msg.as_string())
        else:
            with smtplib.SMTP(payload.smtp_host, payload.smtp_port, timeout=10) as s:
                if payload.smtp_tls == 1: s.starttls()
                if payload.smtp_user: s.login(payload.smtp_user, smtp_pass)
                s.sendmail(msg["From"], [msg["To"]], msg.as_string())
        return {"ok": True, "msg": f"Test-E-Mail an {msg['To']} gesendet."}
    except Exception as exc:
        return {"ok": False, "msg": str(exc)}


# ─────────────────────────────────────────────────────────────────────────────

@app.get("/rueckstellung/approval-queue", response_model=List[RueckstellungOut], tags=["Rückstellung"])
def get_approval_queue(approver_email: str = "", db: Session = Depends(get_db)):
    """Gibt alle Anträge zurück, die auf Freigabe durch den angegebenen Genehmiger warten."""
    q = db.query(RueckstellungRequest).filter(RueckstellungRequest.status == "ausstehend")
    if approver_email:
        q = q.filter(RueckstellungRequest.approver_email == approver_email)
    return q.order_by(RueckstellungRequest.created_at.asc()).all()


@app.get("/rueckstellung/requests/{request_id}", response_model=RueckstellungOut, tags=["Rückstellung"])
def get_rueckstellung(request_id: int, db: Session = Depends(get_db)):
    req = db.get(RueckstellungRequest, request_id)
    if not req:
        raise HTTPException(404, "Antrag nicht gefunden")
    return req


@app.patch("/rueckstellung/requests/{request_id}/approve", response_model=RueckstellungOut, tags=["Rückstellung"])
def approve_rueckstellung(request_id: int, payload: dict, db: Session = Depends(get_db)):
    req = db.get(RueckstellungRequest, request_id)
    if not req:
        raise HTTPException(404, "Antrag nicht gefunden")
    if req.status not in ("ausstehend", "offen"):
        raise HTTPException(400, f"Antrag kann nicht genehmigt werden (Status: {req.status})")
    actor   = payload.get("actor", "")
    comment = payload.get("comment", "")
    req.status = "genehmigt"; req.approved_by = actor
    req.approval_comment = comment; req.updated_at = datetime.utcnow()
    db.add(RueckstellungApproval(request_id=req.id, action="approved", actor=actor, comment=comment))
    db.commit(); db.refresh(req)
    return req


@app.patch("/rueckstellung/requests/{request_id}/reject", response_model=RueckstellungOut, tags=["Rückstellung"])
def reject_rueckstellung(request_id: int, payload: dict, db: Session = Depends(get_db)):
    req = db.get(RueckstellungRequest, request_id)
    if not req:
        raise HTTPException(404, "Antrag nicht gefunden")
    if req.status not in ("ausstehend", "offen", "genehmigt"):
        raise HTTPException(400, f"Antrag kann nicht abgelehnt werden (Status: {req.status})")
    actor = payload.get("actor", ""); comment = payload.get("comment", "")
    req.status = "abgelehnt"; req.updated_at = datetime.utcnow()
    db.add(RueckstellungApproval(request_id=req.id, action="rejected", actor=actor, comment=comment))
    db.commit(); db.refresh(req)
    return req


@app.patch("/rueckstellung/requests/{request_id}/booked", response_model=RueckstellungOut, tags=["Rückstellung"])
def mark_rueckstellung_booked(request_id: int, payload: dict, db: Session = Depends(get_db)):
    req = db.get(RueckstellungRequest, request_id)
    if not req:
        raise HTTPException(404, "Antrag nicht gefunden")
    doc_nrs = payload.get("sap_doc_nrs", ""); actor = payload.get("actor", "system")
    req.status = "gebucht"; req.sap_doc_nrs = doc_nrs; req.updated_at = datetime.utcnow()
    db.add(RueckstellungApproval(request_id=req.id, action="booked",
                                  actor=actor, comment=f"SAP-Belege: {doc_nrs}"))
    db.commit(); db.refresh(req)
    return req


@app.patch("/rueckstellung/requests/{request_id}/cancel", response_model=RueckstellungOut, tags=["Rückstellung"])
def cancel_rueckstellung(request_id: int, payload: dict, db: Session = Depends(get_db)):
    req = db.get(RueckstellungRequest, request_id)
    if not req:
        raise HTTPException(404, "Antrag nicht gefunden")
    if req.status == "gebucht":
        raise HTTPException(400, "Gebuchte Anträge können nicht storniert werden")
    actor = payload.get("actor", ""); req.status = "storniert"; req.updated_at = datetime.utcnow()
    db.add(RueckstellungApproval(request_id=req.id, action="cancelled",
                                  actor=actor, comment=payload.get("comment", "")))
    db.commit(); db.refresh(req)
    return req


@app.delete("/rueckstellung/requests/{request_id}", status_code=204, tags=["Rückstellung"])
def delete_rueckstellung(request_id: int, db: Session = Depends(get_db)):
    req = db.get(RueckstellungRequest, request_id)
    if not req:
        raise HTTPException(404, "Antrag nicht gefunden")
    if req.status == "gebucht":
        raise HTTPException(400, "Gebuchte Anträge können nicht gelöscht werden")
    db.delete(req); db.commit()


# ── Kontenplan-Endpoints ─────────────────────────────────────────────────────

@app.get("/rueckstellung/kontenplan", response_model=List[KontenplanOut], tags=["Rückstellung"])
def list_kontenplan(db: Session = Depends(get_db)):
    return db.query(RueckstellungKontenplan).order_by(
        RueckstellungKontenplan.sort_order, RueckstellungKontenplan.id).all()


@app.post("/rueckstellung/kontenplan", response_model=KontenplanOut, status_code=201, tags=["Rückstellung"])
def create_kontenplan(payload: KontenplanIn, db: Session = Depends(get_db)):
    entry = RueckstellungKontenplan(**payload.model_dump())
    db.add(entry); db.commit(); db.refresh(entry)
    return entry


@app.put("/rueckstellung/kontenplan/{entry_id}", response_model=KontenplanOut, tags=["Rückstellung"])
def update_kontenplan(entry_id: int, payload: KontenplanIn, db: Session = Depends(get_db)):
    entry = db.get(RueckstellungKontenplan, entry_id)
    if not entry:
        raise HTTPException(404, "Eintrag nicht gefunden")
    for k, v in payload.model_dump().items():
        setattr(entry, k, v)
    db.commit(); db.refresh(entry)
    return entry


@app.delete("/rueckstellung/kontenplan/{entry_id}", status_code=204, tags=["Rückstellung"])
def delete_kontenplan(entry_id: int, db: Session = Depends(get_db)):
    entry = db.get(RueckstellungKontenplan, entry_id)
    if not entry:
        raise HTTPException(404, "Eintrag nicht gefunden")
    db.delete(entry); db.commit()


# ── Template-Endpoints ────────────────────────────────────────────────────────

@app.get("/rueckstellung/templates", response_model=List[RueckstellungTemplateOut], tags=["Rückstellung"])
def list_templates(bukrs: str = "", kategorie: str = "", db: Session = Depends(get_db)):
    q = db.query(RueckstellungTemplate)
    if bukrs:
        q = q.filter(RueckstellungTemplate.bukrs == bukrs)
    if kategorie:
        q = q.filter(RueckstellungTemplate.kategorie == kategorie)
    return q.order_by(RueckstellungTemplate.id).all()


@app.post("/rueckstellung/templates", response_model=RueckstellungTemplateOut, status_code=201, tags=["Rückstellung"])
def create_template(payload: RueckstellungTemplateIn, db: Session = Depends(get_db)):
    now = datetime.utcnow()
    tpl = RueckstellungTemplate(**payload.model_dump(), created_at=now, updated_at=now)
    db.add(tpl); db.commit(); db.refresh(tpl)
    return tpl


@app.put("/rueckstellung/templates/{tpl_id}", response_model=RueckstellungTemplateOut, tags=["Rückstellung"])
def update_template(tpl_id: int, payload: RueckstellungTemplateIn, db: Session = Depends(get_db)):
    tpl = db.get(RueckstellungTemplate, tpl_id)
    if not tpl:
        raise HTTPException(404, "Vorlage nicht gefunden")
    for k, v in payload.model_dump().items():
        setattr(tpl, k, v)
    tpl.updated_at = datetime.utcnow()
    db.commit(); db.refresh(tpl)
    return tpl


@app.delete("/rueckstellung/templates/{tpl_id}", status_code=204, tags=["Rückstellung"])
def delete_template(tpl_id: int, db: Session = Depends(get_db)):
    tpl = db.get(RueckstellungTemplate, tpl_id)
    if not tpl:
        raise HTTPException(404, "Vorlage nicht gefunden")
    db.delete(tpl); db.commit()


# ── Rückstellung Attachments ──────────────────────────────────────────────────
@app.post("/rueckstellung/requests/{request_id}/attachments", tags=["Rückstellung"])
async def upload_rueck_attachment(
    request_id: int,
    files: List[UploadFile] = File(...),
    uploaded_by: str = "",
    db: Session = Depends(get_db),
):
    """Speichert einen oder mehrere Dateianhänge zu einem Rückstellungsantrag."""
    req = db.get(RueckstellungRequest, request_id)
    if not req:
        raise HTTPException(404, "Antrag nicht gefunden")
    saved = []
    target_dir = RUECK_ATTACH_DIR / str(request_id)
    target_dir.mkdir(parents=True, exist_ok=True)
    for f in files:
        safe_name = f.filename.replace("/", "_").replace("\\", "_") if f.filename else "file"
        dest = target_dir / safe_name
        # Vermeidet Überschreiben: Präfix bei Duplikat
        counter = 1
        while dest.exists():
            stem, suffix = pathlib.Path(safe_name).stem, pathlib.Path(safe_name).suffix
            dest = target_dir / f"{stem}_{counter}{suffix}"
            counter += 1
        content = await f.read()
        dest.write_bytes(content)
        att = RueckstellungAttachment(
            request_id=request_id,
            filename=dest.name,
            filepath=str(dest),
            filesize=len(content),
            uploaded_by=uploaded_by,
        )
        db.add(att)
        saved.append({"filename": dest.name, "size": len(content)})
    db.commit()
    return {"ok": True, "uploaded": saved}


@app.get("/rueckstellung/requests/{request_id}/attachments", tags=["Rückstellung"])
def list_rueck_attachments(request_id: int, db: Session = Depends(get_db)):
    """Listet alle Anhänge eines Rückstellungsantrags."""
    atts = db.query(RueckstellungAttachment).filter(
        RueckstellungAttachment.request_id == request_id
    ).order_by(RueckstellungAttachment.uploaded_at).all()
    return [
        {"id": a.id, "filename": a.filename, "filesize": a.filesize,
         "uploaded_at": a.uploaded_at.isoformat() if a.uploaded_at else "",
         "uploaded_by": a.uploaded_by}
        for a in atts
    ]


@app.get("/rueckstellung/attachments/{att_id}/download", tags=["Rückstellung"])
def download_rueck_attachment(att_id: int, inline: int = 0, db: Session = Depends(get_db)):
    """Lädt einen Anhang herunter. inline=1 → Browser zeigt Datei direkt an (PDF/Bild)."""
    import mimetypes
    from fastapi.responses import FileResponse, Response
    att = db.get(RueckstellungAttachment, att_id)
    if not att:
        raise HTTPException(404, "Anhang nicht gefunden")
    p = pathlib.Path(att.filepath)
    if not p.exists():
        raise HTTPException(404, "Datei nicht gefunden")
    mime, _ = mimetypes.guess_type(att.filename)
    mime = mime or "application/octet-stream"
    if inline:
        # Content-Disposition: inline → Browser rendert PDF/Bild direkt
        content = p.read_bytes()
        return Response(
            content=content,
            media_type=mime,
            headers={"Content-Disposition": f'inline; filename="{att.filename}"'},
        )
    return FileResponse(path=str(p), filename=att.filename, media_type=mime)


@app.delete("/rueckstellung/attachments/{att_id}", status_code=204, tags=["Rückstellung"])
def delete_rueck_attachment(att_id: int, db: Session = Depends(get_db)):
    """Löscht einen Anhang (Datei + DB-Eintrag)."""
    att = db.get(RueckstellungAttachment, att_id)
    if not att:
        raise HTTPException(404, "Anhang nicht gefunden")
    try:
        pathlib.Path(att.filepath).unlink(missing_ok=True)
    except Exception:
        pass
    db.delete(att); db.commit()


# ── AfA-Lauf Endpoints ────────────────────────────────────────────────────────
@app.get("/afa/runs", response_model=List[AfaRunOut], tags=["AfA-Lauf"])
def list_afa_runs(sap_system: str = "", status: str = "",
                  db: Session = Depends(get_db)):
    q = db.query(AfaRun)
    if sap_system:
        q = q.filter(AfaRun.sap_system == sap_system)
    if status:
        q = q.filter(AfaRun.status == status)
    return q.order_by(AfaRun.fire_at.desc()).limit(200).all()


@app.post("/afa/runs", response_model=AfaRunOut, status_code=201, tags=["AfA-Lauf"])
def create_afa_run(payload: AfaRunIn, db: Session = Depends(get_db)):
    from datetime import timezone
    # fire_at als UTC parsen (naive oder mit TZ)
    try:
        fire_at = datetime.fromisoformat(payload.fire_at.replace("Z", "+00:00"))
        if fire_at.tzinfo is not None:
            fire_at = fire_at.astimezone(timezone.utc).replace(tzinfo=None)
    except ValueError:
        raise HTTPException(400, f"Ungültiges fire_at-Format: {payload.fire_at!r}")
    ar = AfaRun(
        fire_at      = fire_at,
        bukrs        = payload.bukrs.strip(),
        fiscal_year  = payload.fiscal_year.strip(),
        period       = payload.period.strip().zfill(2),
        reason       = payload.reason,
        testrun      = 1 if payload.testrun else 0,
        stop_on_warn = 1 if payload.stop_on_warn else 0,
        posting_date = payload.posting_date.strip(),
        sap_system   = payload.sap_system,
        created_by   = payload.created_by,
        status       = "pending",
    )
    db.add(ar); db.commit(); db.refresh(ar)
    # Im Scheduler eintragen (sofort)
    # G-14 (2026-10-07): fire_at kann durch Request-Laufzeit/Rundung bereits in der
    # Vergangenheit liegen (z.B. "jetzt" oder "+5s" gewaehlt) - ohne diesen Fallback
    # wurde der Job dann STILL NIE eingeplant und blieb fuer immer auf status='pending'
    # haengen (kein Fehler, keine Ausfuehrung - nur der "Sofort"-Button konnte ihn retten).
    if fire_at > datetime.utcnow():
        scheduler.add_job(trigger_afa_run,
                          trigger=DateTrigger(run_date=fire_at),
                          args=[ar.id], id=f"afa-run-{ar.id}",
                          replace_existing=True)
        log.info("AfA-Lauf %d für %s eingeplant.", ar.id, fire_at)
    else:
        # faellig oder in der Vergangenheit -> sofort ausfuehren statt stillschweigend zu verwerfen
        scheduler.add_job(trigger_afa_run,
                          args=[ar.id], id=f"afa-run-{ar.id}",
                          replace_existing=True)
        log.info("AfA-Lauf %d: fire_at (%s) bereits faellig/vergangen - wird sofort ausgefuehrt.",
                 ar.id, fire_at)
    return ar


@app.get("/afa/runs/{run_id}", response_model=AfaRunOut, tags=["AfA-Lauf"])
def get_afa_run(run_id: int, db: Session = Depends(get_db)):
    ar = db.get(AfaRun, run_id)
    if not ar:
        raise HTTPException(404, "AfA-Lauf nicht gefunden")
    return ar


@app.patch("/afa/runs/{run_id}/cancel", response_model=AfaRunOut, tags=["AfA-Lauf"])
def cancel_afa_run(run_id: int, db: Session = Depends(get_db)):
    ar = db.get(AfaRun, run_id)
    if not ar:
        raise HTTPException(404, "AfA-Lauf nicht gefunden")
    if ar.status not in ("pending",):
        raise HTTPException(409, f"Nur pending-Laeufe koennen storniert werden (aktuell: {ar.status})")
    ar.status = "cancelled"
    db.commit(); db.refresh(ar)
    try:
        scheduler.remove_job(f"afa-run-{run_id}")
    except Exception:
        pass
    return ar


@app.delete("/afa/runs/{run_id}", status_code=204, tags=["AfA-Lauf"])
def delete_afa_run(run_id: int, db: Session = Depends(get_db)):
    ar = db.get(AfaRun, run_id)
    if not ar:
        raise HTTPException(404, "AfA-Lauf nicht gefunden")
    if ar.status == "running":
        raise HTTPException(409, "Laufender AfA-Job kann nicht geloescht werden")
    try:
        scheduler.remove_job(f"afa-run-{run_id}")
    except Exception:
        pass
    db.delete(ar); db.commit()


@app.post("/afa/runs/{run_id}/execute", response_model=AfaRunOut, tags=["AfA-Lauf"])
def execute_afa_run_now(run_id: int, db: Session = Depends(get_db)):
    """Fuehrt einen pending AfA-Lauf sofort aus (unabhaengig vom fire_at)."""
    ar = db.get(AfaRun, run_id)
    if not ar:
        raise HTTPException(404, "AfA-Lauf nicht gefunden")
    if ar.status != "pending":
        raise HTTPException(409, f"Nur pending-Laeufe koennen sofort ausgefuehrt werden (aktuell: {ar.status})")
    scheduler.add_job(trigger_afa_run, args=[run_id],
                      id=f"afa-run-{run_id}-now", replace_existing=True)
    return ar


# ── Buchungskreis-Registry Endpoint ───────────────────────────────────────────
@app.get("/bukrs", tags=["System"])
def get_bukrs_list():
    """Gibt alle konfigurierten Buchungskreise (SEP & SEQ) zurück."""
    return BUKRS_LIST



# ── AP-Aging / FBL1N-Import ───────────────────────────────────────────────────

class ApAgingRun(Base):
    """Gespeicherter AP-Aging-Import aus SAP (mit vollständigen Einzelposten)."""
    __tablename__ = "ap_aging_runs"
    id:           Mapped[int]      = mapped_column(primary_key=True)
    stichtag:     Mapped[str]      = mapped_column(String(10))   # 'YYYY-MM-DD'
    stichtag_fmt: Mapped[str]      = mapped_column(String(10), default="")  # 'DD.MM.YYYY'
    bukrs_list:   Mapped[str]      = mapped_column(String(200))  # 'VV9,0334,...'
    normal_items: Mapped[bool]     = mapped_column(Boolean, default=True)
    special_gl:   Mapped[bool]     = mapped_column(Boolean, default=True)
    months_back:  Mapped[int]      = mapped_column(Integer, default=36)
    item_count:   Mapped[int]      = mapped_column(Integer, default=0)
    sap_system:   Mapped[str]      = mapped_column(String(16), default="")
    created_by:   Mapped[str]      = mapped_column(String(128), default="")
    created_at:   Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    items_json:   Mapped[str]      = mapped_column(Text, default="[]")  # JSON-Array


# Migration: Tabelle anlegen falls nicht vorhanden
with engine.connect() as _conn:
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS ap_aging_runs ("
        "id           INTEGER PRIMARY KEY AUTOINCREMENT,"
        "stichtag     TEXT    NOT NULL,"
        "stichtag_fmt TEXT    NOT NULL DEFAULT '',"
        "bukrs_list   TEXT    NOT NULL DEFAULT '',"
        "normal_items INTEGER NOT NULL DEFAULT 1,"
        "special_gl   INTEGER NOT NULL DEFAULT 1,"
        "months_back  INTEGER NOT NULL DEFAULT 36,"
        "item_count   INTEGER NOT NULL DEFAULT 0,"
        "sap_system   TEXT    NOT NULL DEFAULT '',"
        "created_by   TEXT    NOT NULL DEFAULT '',"
        "created_at   TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,"
        "items_json   TEXT    NOT NULL DEFAULT '[]'"
        ")"
    ))
    _conn.commit()


class ApAgingImportIn(BaseModel):
    bukrs:        str  = ""
    key_date:     str  = ""
    normal_items: bool = True
    special_gl:   bool = True
    months_back:  int  = 36


def _sanitize_created_by(value: str, max_len: int = 64) -> str:
    """Schuetzt vor versehentlichem Leaken von Session-/Zugangsdaten ueber
    Felder wie 'created_by' (historischer Bug: ein Frontend-Fallback schickte
    einmal das komplette, im Klartext gespeicherte Session-Objekt inkl.
    SAP-Passwort statt nur des Benutzernamens). Weist alles zurueck, das wie
    ein serialisiertes Objekt aussieht, verdaechtige Schluessel enthaelt oder
    zu lang ist, statt es ungeprueft in die DB zu schreiben."""
    v = (value or "").strip()
    if not v:
        return ""
    looks_like_object = v.startswith("{") or v.startswith("[")
    suspicious_keys = ("passwd", "password", "\"pw\"", "ashost", "sysnr")
    if looks_like_object or any(k in v.lower() for k in suspicious_keys) or len(v) > max_len:
        log.warning(
            "created_by-Wert verworfen (sieht nach Objekt/Zugangsdaten aus statt Benutzername), Laenge=%d",
            len(v),
        )
        return "unknown"
    return v[:max_len]


class ApAgingSaveIn(BaseModel):
    stichtag:     str
    stichtag_fmt: str  = ""
    bukrs_list:   str  = ""
    normal_items: bool = True
    special_gl:   bool = True
    months_back:  int  = 36
    sap_system:   str  = ""
    created_by:   str  = ""
    items:        list = []


@app.post("/ap-aging/import", tags=["Reporting"])
def ap_aging_import(body: ApAgingImportIn):
    payload = {
        "bukrs":        body.bukrs,
        "key_date":     body.key_date,
        "normal_items": body.normal_items,
        "special_gl":   body.special_gl,
        "months_back":  body.months_back,
    }
    result = _bridge_post("/ap-aging/fbl1n-import", payload, timeout=300)
    if result.get("status") == "error":
        raise HTTPException(502, f"SAP-Import fehlgeschlagen: {result.get('message','?')}")
    return result


@app.post("/ap-aging/imports", tags=["Reporting"])
def ap_aging_save(body: ApAgingSaveIn):
    import json as _json
    with SessionLocal() as db:
        run = ApAgingRun(
            stichtag     = body.stichtag,
            stichtag_fmt = body.stichtag_fmt or body.stichtag,
            bukrs_list   = body.bukrs_list,
            normal_items = body.normal_items,
            special_gl   = body.special_gl,
            months_back  = body.months_back,
            item_count   = len(body.items),
            sap_system   = body.sap_system,
            created_by   = _sanitize_created_by(body.created_by),
            items_json   = _json.dumps(body.items, ensure_ascii=False),
        )
        db.add(run)
        db.commit()
        db.refresh(run)
        return {"id": run.id, "item_count": run.item_count, "created_at": str(run.created_at)}


@app.get("/ap-aging/imports", tags=["Reporting"])
def ap_aging_list():
    with SessionLocal() as db:
        runs = db.execute(
            text("SELECT id, stichtag, stichtag_fmt, bukrs_list, normal_items, special_gl, "
                 "months_back, item_count, sap_system, created_by, created_at "
                 "FROM ap_aging_runs ORDER BY created_at DESC")
        ).fetchall()
        return [dict(r._mapping) for r in runs]


@app.get("/ap-aging/imports/{run_id}", tags=["Reporting"])
def ap_aging_get(run_id: int):
    import json as _json
    with SessionLocal() as db:
        row = db.execute(
            text("SELECT * FROM ap_aging_runs WHERE id = :id"),
            {"id": run_id}
        ).fetchone()
        if not row:
            raise HTTPException(404, "Import nicht gefunden")
        d = dict(row._mapping)
        d["items"] = _json.loads(d.pop("items_json", "[]"))
        return d


@app.delete("/ap-aging/imports/{run_id}", tags=["Reporting"])
def ap_aging_delete(run_id: int):
    with SessionLocal() as db:
        result = db.execute(
            text("DELETE FROM ap_aging_runs WHERE id = :id"), {"id": run_id}
        )
        db.commit()
        if result.rowcount == 0:
            raise HTTPException(404, "Import nicht gefunden")
        return {"deleted": run_id}


@app.post("/ap-aging/export-excel", tags=["Reporting"])
def ap_aging_export_excel(payload: dict):
    """Erzeugt eine farbige Excel-Datei (openpyxl) mit AP-Aging-Daten."""
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.drawing.image import Image as XLImage
    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.utils.units import pixels_to_EMU

    # G-165 (2026-11-10): echtes YCONN-Logo statt Text-Platzhalter "Logo" in
    # A1 - gleiche Bilddatei wie der AR-Overdue-Export (cockpit/customer-
    # overdue.html). G-165b (2026-11-10, Nutzer-Muster): Logo vergroessert
    # (42px -> 140px) und Kopfbereich auf ein durchgehendes Navy-Band in
    # Zeile 1 umgestellt (Titel+Untertitel zweizeilig in EINER Zelle),
    # direkt gefolgt von einer kleinen Trennzeile und der Tabellen-Kopfzeile
    # - anhand des vom Nutzer zurueckgeschickten, manuell nachgebauten
    # Musters (Aging_AP_20261110_YCONN_Muster.xlsx, Sheet 1) uebernommen und
    # einheitlich auf alle drei Sheets angewendet.
    LOGO_PATH = _COCKPIT_DIR / "yconn-logo-small.png"
    LOGO_PX = 140
    META_ROW1_HEIGHT = 109.5

    def _add_logo(ws):
        if not LOGO_PATH.exists():
            c = ws.cell(1, 1, "Logo")
            c.font = Font(bold=True, color="FFFFFF", size=11)
            return
        img = XLImage(str(LOGO_PATH))
        img.width = LOGO_PX
        img.height = LOGO_PX
        marker = AnchorMarker(col=0, colOff=pixels_to_EMU(4), row=0, rowOff=pixels_to_EMU(4))
        img.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(pixels_to_EMU(LOGO_PX), pixels_to_EMU(LOGO_PX)))
        ws.add_image(img)

    raw_data  = payload.get("rawData",  [])
    gl_data   = payload.get("glData",   [])
    sup_data  = payload.get("supData",  [])
    stichtag  = payload.get("stichtag", "30.06.2026")
    bukrs_val = payload.get("bukrs",    "(Mehrere Elemente)")
    dt_str    = stichtag.replace(".", "")  # "30062026"

    # G-170 (2026-11-10, Nutzervorgabe): Kopfzeilen-Untertitel zeigt die
    # tatsaechliche Gesellschaft statt pauschal "Catensys Group", wenn im
    # Cockpit genau EIN Buchungskreis gefiltert ist (bukrs_val ist dann ein
    # einzelner Code, sonst der Platzhalter "(Mehrere Elemente)" - siehe
    # exportExcel() in ap_aging.html). Bei mehreren/allen Buchungskreisen
    # bleibt "Catensys Group" als Sammelbezeichnung bestehen.
    # Hinweis: Nutzerangabe war BuKr "0449" -> Catensys India; da "0449" in
    # keiner Buchungskreis-Liste dieses Cockpits vorkommt (nur 0439), wurde
    # hier zu "0439" korrigiert - bitte mit dem Nutzer verifizieren.
    BUKRS_COMPANY_NAMES = {
        "0334": "Catensys France",
        "0435": "Catensys Germany",
        "0436": "Catensys China",
        "0437": "Catensys Slovakia",
        "0438": "Catensys Korea",
        "0439": "Catensys India",
        "0440": "Catensys US inc.",
        "0441": "Catensys Japan",
    }
    company_subtitle = BUKRS_COMPANY_NAMES.get(bukrs_val.strip(), "Catensys Group") \
        if isinstance(bukrs_val, str) else "Catensys Group"
    lang      = (payload.get("lang") or "de").strip().lower()
    if lang not in ("de", "en"):
        lang = "de"

    # G-166 (2026-11-10): englische Version des Reports auf Nutzerwunsch.
    # Nur die festen Beschriftungen (Titel, Spaltenkoepfe, Sheet-Namen,
    # Summenzeile) werden uebersetzt - die eigentlichen SAP-Daten (G/L-
    # Bezeichnungen, Lieferantennamen, Bemerkungen) kommen unveraendert aus
    # SAP und bleiben deutsch, unabhaengig von lang. default "de" haelt
    # bestehende Aufrufer ohne lang-Feld unveraendert.
    TXT = {
        "de": {
            "sheet1_name": "Aging_AP_GL-Abstimmung",
            "sheet3_name": f"AP-Kreditoren-{dt_str[:6]}",
            "title1": f"Aging -AP-GL Abstimmung  per {stichtag}",
            "title2": f"Aging -Kreditoren per {stichtag}",
            "title3": f"Aging AP {stichtag}",
            "hdr1": ["G/L Account", "Account description", "Company Code", "Local Currency 2",
                     "Fällig <30 days", "Fällig >=30 days", "Fällig >60 days", "Fällig >90 days"],
            "hdr2": ["Supplier Nr", "Supplier name", "Company Code", "Local Currency 2",
                     "Fällig <30 days", "Fällig >=30 days", "Fällig >60 days", "Fällig >90 days"],
            # G-173 (2026-11-11, Nutzerwunsch "Berechnung je Beleg-Waehrung
            # und Waehrung2 pruefbar machen"): zwei zusaetzliche Spalten
            # "Whg." (Beleg-Waehrung, unkonvertiert) und "Betrag (Beleg-
            # Whg.)" direkt vor den EUR-Aging-Spalten - analog SAP FBL1N
            # ("Amount in doc. curr." / "Curr."), damit der EUR-Betrag
            # (Waehrung 2) gegen den urspruenglichen Belegbetrag geprueft
            # werden kann.
            "hdr3": ["BuKr","G/L","Konto","Lieferant","Belegnr.","Art",
                     "Belegdatum","Fällig Datum","Tage","Whg.","Betrag (Beleg-Whg.)",
                     "<30 Tage",">=30 Tage",">60 Tage",">90 Tage","Bemerkung"],
            "total": "Gesamtergebnis",
            # G-168 (2026-11-10, Nutzer-Anhang "Werthaltigkeit_Verbindlichkeit"):
            # neue Kreuztabelle Lieferant x Jahr (Jahr = Belegdatum).
            "sheet4_name": "Werthaltigkeit_Verbindlichkeit",
            "title4": f"Werthaltigkeit der Verbindlichkeiten per {stichtag}",
            "filter_label": "Buchungskreis:",
            "hdr4_acct": "Supplier Nr",
            "hdr4_name": "Lieferant",
            "hdr4_bukrs": "Company Code",
            "hdr4_cur": "Local Currency 2",
            "total_short": "Summe",
            "year_unknown": "Unbekannt",
            # G-174 (2026-11-12, Nutzerwunsch "pruefen, dass Betraege mit
            # richtiger Waehrung berechnet werden"): neues Blatt zeigt je
            # Fremdwaehrung, wie viele Posten KEIN DMBE2 (Waehrung 2) haben
            # und daher bewusst nicht in den EUR-Summen der anderen Blaetter
            # enthalten sind (keine Vermischung, siehe G-172).
            "sheet5_name": "Ohne_Waehrung2",
            "title5": f"Posten ohne Betrag in Währung 2 (DMBE2) per {stichtag}",
            "hdr5": ["Beleg-Währung", "Anzahl Posten", "Summe (Beleg-Währung, unkonvertiert)", "Anteil an offenen Posten"],
            "hdr5_note": "Diese Posten sind in SAP in Fremdwährung gebucht, aber ohne gepflegten Betrag in Währung 2 "
                          "(DMBE2/Hauswährung 2) - sie sind daher bewusst NICHT in den EUR-Aging-Summen der anderen "
                          "Blätter enthalten (keine Vermischung unterschiedlicher Währungen).",
        },
        "en": {
            "sheet1_name": "Aging_AP_GL-Reconciliation",
            "sheet3_name": f"AP-Vendors-{dt_str[:6]}",
            "title1": f"Aging - AP-GL Reconciliation as of {stichtag}",
            "title2": f"Aging - Accounts Payable as of {stichtag}",
            "title3": f"Aging AP as of {stichtag}",
            "hdr1": ["G/L Account", "Account Description", "Company Code", "Local Currency 2",
                     "Due <30 days", "Due >=30 days", "Due >60 days", "Due >90 days"],
            "hdr2": ["Supplier No.", "Supplier Name", "Company Code", "Local Currency 2",
                     "Due <30 days", "Due >=30 days", "Due >60 days", "Due >90 days"],
            # G-173: siehe deutsches hdr3 oben - gleiche zwei neuen Spalten.
            "hdr3": ["Co.Code","G/L","Account","Vendor","Doc. No.","Type",
                     "Doc. Date","Due Date","Days","Curr.","Amount (doc. curr.)",
                     "<30 days",">=30 days",">60 days",">90 days","Remark"],
            "total": "Grand Total",
            # G-168 (2026-11-10): englische Version der neuen Werthaltigkeits-
            # Kreuztabelle; "Vendor" statt "Supplier Name" und "Co.Code:" als
            # Filterhinweis, passend zum vom Nutzer zurueckgeschickten Muster.
            "sheet4_name": "Payables_Validity",
            "title4": f"Validity of Payables as of {stichtag}",
            "filter_label": "Co.Code:",
            "hdr4_acct": "Supplier No.",
            "hdr4_name": "Vendor",
            "hdr4_bukrs": "Company Code",
            "hdr4_cur": "Local Currency 2",
            "total_short": "Total",
            "year_unknown": "Unknown",
            # G-174: siehe deutsches Blatt 5 oben.
            "sheet5_name": "No_Currency2",
            "title5": f"Items without Local Currency 2 (DMBE2) amount as of {stichtag}",
            "hdr5": ["Doc. Currency", "Item Count", "Total (doc. currency, unconverted)", "Share of open items"],
            "hdr5_note": "These items are posted in SAP in a foreign currency but have no Local Currency 2 "
                         "(DMBE2) amount maintained - they are therefore deliberately NOT included in the EUR "
                         "aging totals on the other sheets (no mixing of currencies).",
        },
    }[lang]

    wb = openpyxl.Workbook()
    wb.remove(wb.active)  # leeres Standard-Sheet entfernen

    # ── Stilhilfen ──────────────────────────────────────────────────────────
    HDR_FILL  = PatternFill("solid", fgColor="1F4E79")
    HDR_FONT  = Font(bold=True, color="FFFFFF", size=10)
    TITLE_FONT = Font(bold=True, size=11)
    TOTAL_FONT = Font(bold=True, size=10)
    TOTAL_FILL = PatternFill("solid", fgColor="D9D9D9")
    CAT_FILL  = PatternFill("solid", fgColor="DBEAFE")
    CAT_FONT  = Font(color="1D4ED8", size=10)
    SCH_FILL  = PatternFill("solid", fgColor="FFF7ED")
    SCH_FONT  = Font(color="C2410C", size=10)
    DEF_FONT  = Font(size=10)
    THIN = Side(style="thin", color="B0B0B0")
    CELL_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    NUM_FMT = '#,##0.00'

    def _set_hdr(ws, row, cols):
        for ci, val in enumerate(cols, 1):
            c = ws.cell(row=row, column=ci, value=val)
            c.fill = HDR_FILL; c.font = HDR_FONT
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = CELL_BORDER

    def _set_num(c, val):
        c.number_format = NUM_FMT
        c.alignment = Alignment(horizontal="right")
        c.border = CELL_BORDER
        try: c.value = float(val) if val not in (None, "") else 0.0
        except: c.value = 0.0

    def _meta_rows(ws, title, n_cols):
        """Kopf-Bereich wie im vom Nutzer zurueckgeschickten Muster: Zeile 1
        ist ein durchgehendes Navy-Band ueber die volle Spaltenbreite mit dem
        YCONN-Logo in Spalte A und Titel+Gesellschaft zweizeilig (G-170:
        Gesellschaftsname aus BUKRS_COMPANY_NAMES anhand des gefilterten
        Buchungskreises, sonst "Catensys Group" als Sammelbezeichnung); Zeile 2
        eine kleine Trennzeile; die Tabellen-Kopfzeile folgt direkt in Zeile 3
        (keine Luecke mehr). Einheitlich auf allen Sheets.
        Der Titel-Text sitzt in einer über die ganze Zeile zusammengefuehrten
        Zelle mit einem festen Einzug (statt in einer festen Spalte B) - auf
        den schmalen Spalten von Sheet 3 (BuKr/G-L nur 6-8 Zeichen breit)
        wuerde das 140px-Logo sonst die ganze Spalte B verdecken und den Text
        dahinter unsichtbar machen (gleiches Problem wie im AR-Overdue-Export,
        dort über einen Einzug statt Spaltenstart geloest - siehe reportHeader()
        in customer-overdue.html)."""
        ws.row_dimensions[1].height = META_ROW1_HEIGHT
        for c in range(1, n_cols + 1):
            ws.cell(1, c).fill = HDR_FILL
        _add_logo(ws)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=n_cols)
        tcell = ws.cell(1, 1)
        tcell.value = f"{title}\n{company_subtitle}"
        tcell.font = Font(bold=True, color="FFFFFF", size=11)
        LOGO_FOOTPRINT_PX = LOGO_PX + 4 + 14  # Logo + linker Versatz + kleiner Abstand
        PX_PER_INDENT_UNIT = 7  # grobe Kalibrierung (Calibri 11, per Render geprueft)
        title_indent = round(LOGO_FOOTPRINT_PX / PX_PER_INDENT_UNIT)
        tcell.alignment = Alignment(horizontal="left", vertical="center",
                                     wrap_text=True, indent=title_indent)
        ws.row_dimensions[2].height = 4.5

    # ── Sheet 1: GL-Abstimmung ───────────────────────────────────────────────
    ws1 = wb.create_sheet(TXT["sheet1_name"])
    _meta_rows(ws1, TXT["title1"], 8)
    hdr1 = TXT["hdr1"]
    HDR_ROW1 = 3
    _set_hdr(ws1, HDR_ROW1, hdr1)
    totals1 = [0.0, 0.0, 0.0, 0.0]
    for r in gl_data:
        dr = ws1.max_row + 1
        ws1.cell(dr, 1, r.get("gl","")).border = CELL_BORDER
        # G-167 (2026-11-10): bei lang='en' die englische SKAT-Kontobezeichnung
        # verwenden, falls in SAP gepflegt (gl_text_en) - sonst auf den
        # deutschen Text zurueckfallen statt die Spalte leer zu lassen (SAP
        # haelt fuer viele interne Konten keine englische Sprachversion vor).
        gl_desc = (r.get("gl_text_en") or r.get("gl_text", "")) if lang == "en" else r.get("gl_text", "")
        ws1.cell(dr, 2, gl_desc).border = CELL_BORDER
        ws1.cell(dr, 3, r.get("bukrs","")).border = CELL_BORDER
        ws1.cell(dr, 4, r.get("cur","EUR")).border = CELL_BORDER
        for ci, k in enumerate(["d30","d60","d90","d90p"], 5):
            _set_num(ws1.cell(dr, ci), r.get(k, 0))
            totals1[ci-5] += float(r.get(k, 0) or 0)
    tr = ws1.max_row + 1
    ws1.cell(tr, 1, TXT["total"]).font = TOTAL_FONT
    for ci, v in enumerate(totals1, 5):
        c = ws1.cell(tr, ci, v); c.fill = TOTAL_FILL; c.font = TOTAL_FONT
        c.number_format = NUM_FMT; c.alignment = Alignment(horizontal="right")
    ws1.column_dimensions["A"].width = 20
    ws1.column_dimensions["B"].width = 30
    ws1.column_dimensions["C"].width = 16
    for col in range(4, 9): ws1.column_dimensions[get_column_letter(col)].width = 18

    # ── Sheet 2: Kreditoren Aging ────────────────────────────────────────────
    sh2_name = f"Aging_AP_{dt_str[:6]}"
    ws2 = wb.create_sheet(sh2_name)
    _meta_rows(ws2, TXT["title2"], 8)
    hdr2 = TXT["hdr2"]
    HDR_ROW2 = 3
    _set_hdr(ws2, HDR_ROW2, hdr2)
    totals2 = [0.0, 0.0, 0.0, 0.0]
    for r in sup_data:
        dr = ws2.max_row + 1
        ws2.cell(dr, 1, r.get("account","")).border = CELL_BORDER
        ws2.cell(dr, 2, r.get("sup","")).border = CELL_BORDER
        ws2.cell(dr, 3, r.get("bukrs","")).border = CELL_BORDER
        ws2.cell(dr, 4, r.get("cur","EUR")).border = CELL_BORDER
        for ci, k in enumerate(["d30","d60","d90","d90p"], 5):
            _set_num(ws2.cell(dr, ci), r.get(k, 0))
            totals2[ci-5] += float(r.get(k, 0) or 0)
    tr2 = ws2.max_row + 1
    ws2.cell(tr2, 1, TXT["total"]).font = TOTAL_FONT
    for ci, v in enumerate(totals2, 5):
        c = ws2.cell(tr2, ci, v); c.fill = TOTAL_FILL; c.font = TOTAL_FONT
        c.number_format = NUM_FMT; c.alignment = Alignment(horizontal="right")
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 40
    ws2.column_dimensions["C"].width = 16
    for col in range(4, 9): ws2.column_dimensions[get_column_letter(col)].width = 18

    # ── Sheet "Werthaltigkeit_Verbindlichkeit" / "Payables_Validity" ───────
    # G-168 (2026-11-10, Nutzer-Anhang): Kreuztabelle Lieferant x Jahr
    # (Jahr = Belegdatum/BLDAT, lt. Nutzerentscheidung) auf Basis der
    # Einzelposten (raw_data); Betrag je Position = d30+d60+d90+d90p
    # (Summe aller Aging-Buckets = offener Gesamtbetrag des Belegs).
    # G-168b (2026-11-10, Nutzer-Screenshot): zusaetzliche Spalte
    # "Company Code" direkt nach dem Lieferanten - dafuer jetzt EINE Zeile
    # je (Lieferant, Buchungskreis)-Kombination statt einer ueber alle BuKr
    # summierten Zeile (konsistent mit "je Buchungskreis eine eigene Zeile"
    # aus Sheet 1/2). Zeilen sortiert nach Lieferantenname, dann BuKr.
    try:
        stichtag_year = int(stichtag.strip().split(".")[-1])
    except Exception:
        stichtag_year = datetime.utcnow().year
    YEAR_MIN4, YEAR_MAX4 = 1990, stichtag_year + 1

    pivot_map: dict = {}
    years_seen: set = set()
    for r in raw_data:
        acct  = r.get("account", "")
        sup   = r.get("sup", "")
        bukrs = r.get("bukrs", "")
        key = (acct, sup, bukrs)
        docdate = str(r.get("docdate") or "").strip()
        year = TXT["year_unknown"]
        if len(docdate) >= 4 and docdate[:4].isdigit():
            y_candidate = int(docdate[:4])
            # G-168b (2026-11-10, Nutzer-Hinweis "Spalte Jahr 2204 pruefen"):
            # fuer vereinzelte Belege liefert SAP ein BLDAT, dessen erste 4
            # Zeichen keine plausible Jahreszahl ergeben (z.B. "2204" statt
            # "2026" - vermutlich ein abweichendes Datumsformat fuer diese
            # Belege). Ein unplausibles Jahr (ausserhalb eines Bereichs rund
            # um den Stichtag) wird nicht als eigene Spalte angezeigt,
            # sondern faellt in den "Unbekannt"-Bucket - keine Betraege
            # gehen verloren, es entsteht nur keine irrefuehrende
            # Pseudo-Jahres-Spalte mehr.
            if YEAR_MIN4 <= y_candidate <= YEAR_MAX4:
                year = str(y_candidate)
        years_seen.add(year)
        amt = sum(float(r.get(k, 0) or 0) for k in ("d30", "d60", "d90", "d90p"))
        bucket = pivot_map.setdefault(key, {})
        bucket[year] = bucket.get(year, 0.0) + amt

    years_sorted = sorted(years_seen, key=lambda y: (y == TXT["year_unknown"], y))
    # G-168c (2026-11-10, Nutzerwunsch): zusaetzliche Spalte "Local Currency 2"
    # direkt nach "Company Code" - wie in Sheet 1/2 ("hdr1"/"hdr2") fest auf
    # "EUR" gesetzt, da raw_data auf Einzelpostenebene aktuell keine eigene
    # Waehrung je Position mitfuehrt (Frontend-Mapping in ap_aging.html gibt
    # WAERS aus SAP derzeit nicht durch) und diese Reports durchgaengig in
    # EUR (Local Currency 2) gefuehrt werden, exakt wie vom Nutzer gewuenscht.
    n_cols4 = 4 + len(years_sorted) + 1  # Lieferanten-Nr + Name + BuKr + Waehrung + Jahre + Summe

    ws4 = wb.create_sheet(TXT["sheet4_name"])
    _meta_rows(ws4, TXT["title4"], n_cols4)

    FILTER_ROW4 = 3
    ws4.cell(FILTER_ROW4, 1, TXT["filter_label"]).font = Font(bold=True, size=10)
    ws4.cell(FILTER_ROW4, 2, bukrs_val).font = Font(size=10)
    ws4.row_dimensions[FILTER_ROW4].height = 16

    HDR_ROW4 = 4
    hdr4 = [TXT["hdr4_acct"], TXT["hdr4_name"], TXT["hdr4_bukrs"], TXT["hdr4_cur"]] + years_sorted + [TXT["total_short"]]
    _set_hdr(ws4, HDR_ROW4, hdr4)

    rows4 = sorted(pivot_map.items(), key=lambda kv: ((kv[0][1] or "").lower(), kv[0][2] or ""))
    totcol4 = 4 + len(years_sorted) + 1
    col_totals4 = [0.0] * len(years_sorted)
    grand_total4 = 0.0
    for (acct, sup, bukrs), year_vals in rows4:
        dr = ws4.max_row + 1
        ws4.cell(dr, 1, acct).border = CELL_BORDER
        ws4.cell(dr, 2, sup).border = CELL_BORDER
        ws4.cell(dr, 3, bukrs).border = CELL_BORDER
        ws4.cell(dr, 4, "EUR").border = CELL_BORDER
        row_total = 0.0
        for ci, yr in enumerate(years_sorted, 5):
            v = year_vals.get(yr, 0.0)
            _set_num(ws4.cell(dr, ci), v)
            col_totals4[ci - 5] += v
            row_total += v
        _set_num(ws4.cell(dr, totcol4), row_total)
        grand_total4 += row_total
    tr4 = ws4.max_row + 1
    ws4.cell(tr4, 1, TXT["total_short"]).font = TOTAL_FONT
    for ci, v in enumerate(col_totals4 + [grand_total4], 5):
        c = ws4.cell(tr4, ci, v); c.fill = TOTAL_FILL; c.font = TOTAL_FONT
        c.number_format = NUM_FMT; c.alignment = Alignment(horizontal="right")

    ws4.column_dimensions["A"].width = 14
    ws4.column_dimensions["B"].width = 40
    ws4.column_dimensions["C"].width = 14
    ws4.column_dimensions["D"].width = 16
    for ci in range(5, totcol4 + 1):
        ws4.column_dimensions[get_column_letter(ci)].width = 16
    ws4.freeze_panes = ws4.cell(HDR_ROW4 + 1, 1).coordinate

    # ── Sheet 3: AP-Kreditoren Einzelposten ─────────────────────────────────
    # G-173: zwei neue Spalten "Whg."/"Betrag (Beleg-Whg.)" zwischen "Tage"
    # und den EUR-Aging-Spalten (siehe hdr3 oben) - Spaltenzahl 14 -> 16.
    ws3 = wb.create_sheet(TXT["sheet3_name"])
    _meta_rows(ws3, TXT["title3"], 16)
    HDR3 = TXT["hdr3"]
    _set_hdr(ws3, 3, HDR3)
    BEM_COL = 16  # Spalte P = "Bemerkung"
    for r in raw_data:
        dr = ws3.max_row + 1
        bem = r.get("bemerkung") or ""
        is_cat = "catensys" in bem.lower()
        is_sch = "schaeffler" in bem.lower()
        vals = [
            r.get("bukrs",""), r.get("gl",""), r.get("account",""), r.get("sup",""),
            r.get("docnum",""), r.get("dtype",""), r.get("docdate",""), r.get("duedate",""),
            r.get("days",""), r.get("waers",""), r.get("wrbtr",0),
            r.get("d30",0), r.get("d60",0), r.get("d90",0), r.get("d90p",0),
            bem
        ]
        for ci, val in enumerate(vals, 1):
            cell = ws3.cell(dr, ci, val)
            cell.border = CELL_BORDER
            cell.font = DEF_FONT
            if ci in (11, 12, 13, 14, 15):
                cell.number_format = NUM_FMT
                cell.alignment = Alignment(horizontal="right")
            if ci == BEM_COL:
                if is_cat:
                    cell.fill = CAT_FILL; cell.font = CAT_FONT
                    cell.alignment = Alignment(horizontal="center")
                elif is_sch:
                    cell.fill = SCH_FILL; cell.font = SCH_FONT
                    cell.alignment = Alignment(horizontal="center")
        if is_cat or is_sch:
            row_fill = CAT_FILL if is_cat else SCH_FILL
            for ci in range(1, BEM_COL):
                ws3.cell(dr, ci).fill = row_fill
    col_widths3 = [6,8,14,40,14,6,12,12,7,8,14,12,12,12,12,18]
    for ci, w in enumerate(col_widths3, 1):
        ws3.column_dimensions[get_column_letter(ci)].width = w
    ws3.freeze_panes = "A4"

    # ── Sheet 5: Ohne Waehrung2 / No_Currency2 (G-174) ──────────────────────
    # Zeigt je Beleg-Waehrung, wie viele offene Posten KEIN DMBE2 (Waehrung 2)
    # gepflegt haben (Flag "noEur2" kommt pro Zeile vom Frontend/Backend aus
    # batch_fbl1n_ap_aging, siehe worker/handlers.py) - bewusst nicht in die
    # EUR-Summen der anderen Blaetter gemischt (G-172).
    open_rows = [r for r in raw_data if not r.get("bemerkung")]
    no_eur2_rows = [r for r in open_rows if r.get("noEur2")]
    cur_breakdown: dict[str, dict] = {}
    for r in no_eur2_rows:
        w = r.get("waers") or "(leer)"
        b = cur_breakdown.setdefault(w, {"count": 0, "sum": 0.0})
        b["count"] += 1
        try:
            b["sum"] += float(r.get("wrbtr") or 0)
        except (ValueError, TypeError):
            pass
    cur_rows_sorted = sorted(cur_breakdown.items(), key=lambda kv: -kv[1]["count"])

    ws5 = wb.create_sheet(TXT["sheet5_name"])
    _meta_rows(ws5, TXT["title5"], 4)
    HDR5 = TXT["hdr5"]
    _set_hdr(ws5, 3, HDR5)
    total_open = len(open_rows)
    total_no_eur2 = len(no_eur2_rows)
    for w, b in cur_rows_sorted:
        dr = ws5.max_row + 1
        pct = (b["count"] / total_open * 100) if total_open else 0.0
        ws5.cell(dr, 1, w).border = CELL_BORDER
        c2 = ws5.cell(dr, 2, b["count"]); c2.border = CELL_BORDER
        c2.alignment = Alignment(horizontal="right")
        _set_num(ws5.cell(dr, 3), b["sum"])
        c4 = ws5.cell(dr, 4, round(pct, 1)); c4.border = CELL_BORDER
        c4.number_format = "0.0\"%\""
        c4.alignment = Alignment(horizontal="right")
    tr5 = ws5.max_row + 1
    ws5.cell(tr5, 1, TXT["total_short"]).font = TOTAL_FONT
    ws5.cell(tr5, 2, total_no_eur2).font = TOTAL_FONT
    ws5.cell(tr5, 2).alignment = Alignment(horizontal="right")
    tot_pct = (total_no_eur2 / total_open * 100) if total_open else 0.0
    c4t = ws5.cell(tr5, 4, round(tot_pct, 1)); c4t.font = TOTAL_FONT
    c4t.number_format = "0.0\"%\""
    c4t.alignment = Alignment(horizontal="right")
    for ci in range(1, 5):
        ws5.cell(tr5, ci).fill = TOTAL_FILL
    note_row = tr5 + 2
    ws5.cell(note_row, 1, TXT["hdr5_note"]).font = Font(italic=True, size=9, color="64748B")
    ws5.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=4)
    ws5.column_dimensions["A"].width = 16
    ws5.column_dimensions["B"].width = 14
    ws5.column_dimensions["C"].width = 32
    ws5.column_dimensions["D"].width = 18
    ws5.freeze_panes = "A4"

    # ── Datei in Speicher schreiben ──────────────────────────────────────────
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    lang_suffix = "_EN" if lang == "en" else ""
    fname = f"Aging_AP_{stichtag.replace('.', '-')}_YCONN{lang_suffix}.xlsx"
    return Response(
        content=buf.read(),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'}
    )


# ─────────────────────────────────────────────────────────────────────────────
# IC-PRICING (Inter-Company-Konditionen, SAP VK13 / Konditionsart PI01)
# G-26 (2026-10-12): Nutzer-Wunsch - VK13-Export hochladen, jederzeit als
# formatierte Excel-Datei exportieren. Siehe orchestrator/ic_pricing.py.
# ─────────────────────────────────────────────────────────────────────────────

@app.post("/ic-pricing/import", tags=["Reporting"])
async def ic_pricing_import(file: UploadFile = File(...), sales_org: str = "",
                             plant: str = "", valid_on: str = "", uploaded_by: str = ""):
    """Importiert eine VK13-Exportdatei (Excel .xlsx/.xls ODER Text .txt/.csv,
    Tab- oder Semikolon-getrennt). Spalten werden anhand ihres Namens erkannt.
    Ersetzt den kompletten Datenbestand (Zeitpunkt-Momentaufnahme der
    Konditionen, kein kumulierender Beleg-Log)."""
    fname = file.filename or "upload"
    if not fname.lower().endswith((".xlsx", ".xlsm", ".xls", ".txt", ".csv")):
        raise HTTPException(400, "Bitte eine Excel- (.xlsx) oder Text-/CSV-Datei "
                                  "aus dem VK13-Export hochladen.")
    file_bytes = await file.read()
    try:
        parsed = await run_in_threadpool(_icpricing.parse_import_file, file_bytes, fname)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        log.exception("IC-Pricing-Import fehlgeschlagen")
        raise HTTPException(500, f"Datei konnte nicht verarbeitet werden: {exc}")

    conn = _icpricing.get_connection()
    try:
        n = _icpricing.import_entries(
            conn, parsed["entries"], fname,
            sales_org_hint=sales_org, plant_hint=plant, valid_on_hint=valid_on,
            uploaded_by=uploaded_by,
        )
    finally:
        conn.close()
    log.info("IC-Pricing: %s importiert (%s Zeilen, Sales Org %s, Plant %s).",
              fname, n, sales_org, plant)
    return {
        "file_name": fname,
        "rows_total": parsed["rows_total"],
        "rows_imported": n,
        "columns_found": parsed["columns_found"],
    }


@app.get("/ic-pricing/entries", tags=["Reporting"])
def ic_pricing_list_entries(limit: int = 2000, offset: int = 0, search: str = ""):
    conn = _icpricing.get_connection()
    try:
        return _icpricing.list_entries(conn, limit=limit, offset=offset, search=search)
    finally:
        conn.close()


@app.get("/ic-pricing/last-import", tags=["Reporting"])
def ic_pricing_last_import():
    conn = _icpricing.get_connection()
    try:
        return _icpricing.get_last_import(conn) or {}
    finally:
        conn.close()


@app.delete("/ic-pricing/entries", tags=["Reporting"])
def ic_pricing_clear(confirm: bool = False):
    if not confirm:
        raise HTTPException(400, "Bitte mit ?confirm=true bestaetigen.")
    conn = _icpricing.get_connection()
    try:
        _icpricing.clear_all(conn)
    finally:
        conn.close()
    return {"status": "ok"}


@app.get("/ic-pricing/export-excel", tags=["Reporting"])
def ic_pricing_export_excel(sales_org: str = "", plant: str = "", valid_on: str = ""):
    """Erzeugt eine formatierte Excel-Datei mit den aktuell gespeicherten
    IC-Pricing-Konditionen."""
    conn = _icpricing.get_connection()
    try:
        xlsx_bytes = _icpricing.export_to_excel(conn, sales_org=sales_org,
                                                 plant=plant, valid_on=valid_on)
    finally:
        conn.close()
    stamp = datetime.utcnow().strftime("%Y%m%d")
    fname = f"IC-Pricing_{plant or 'ALL'}_{stamp}_YCONN.xlsx"
    return Response(
        content=xlsx_bytes,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{fname}"'}
    )


# ─────────────────────────────────────────────────────────────────────────────
# AR-OVERDUE (Customer Open Items – Überfällige Debitorenposten)
# ─────────────────────────────────────────────────────────────────────────────

class ArOverdueRun(Base):
    """Gespeicherter BSID-Import (offene Debitorenposten) aus SAP."""
    __tablename__ = "ar_overdue_runs"
    id:           Mapped[int]      = mapped_column(primary_key=True)
    stichtag:     Mapped[str]      = mapped_column(String(10))       # 'YYYY-MM-DD'
    stichtag_fmt: Mapped[str]      = mapped_column(String(10), default="")  # 'DD.MM.YYYY'
    bukrs_list:   Mapped[str]      = mapped_column(String(200), default="")
    months_back:  Mapped[int]      = mapped_column(Integer, default=36)
    item_count:   Mapped[int]      = mapped_column(Integer, default=0)
    sap_system:   Mapped[str]      = mapped_column(String(16), default="")
    created_by:   Mapped[str]      = mapped_column(String(128), default="")
    created_at:   Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    items_json:   Mapped[str]      = mapped_column(Text, default="[]")


class KamEntry(Base):
    """Key Account Manager – Kundenzuordnung."""
    __tablename__ = "ar_kam_entries"
    id:            Mapped[int]      = mapped_column(primary_key=True)
    kunnr:         Mapped[str]      = mapped_column(String(20), unique=True)
    customer_name: Mapped[str]      = mapped_column(String(120), default="")
    land1:         Mapped[str]      = mapped_column(String(3),   default="")
    kam_name:      Mapped[str]      = mapped_column(String(80),  default="")
    account:       Mapped[str]      = mapped_column(String(80),  default="")
    account_group: Mapped[str]      = mapped_column(String(40),  default="")
    comments:      Mapped[str]      = mapped_column(Text, default="")
    updated_at:    Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class ArOverdueComment(Base):
    """Kommentar / Verantwortlicher / Maßnahmen je Debitor."""
    __tablename__ = "ar_overdue_comments"
    id:             Mapped[int]      = mapped_column(primary_key=True)
    kunnr:          Mapped[str]      = mapped_column(String(20))
    bukrs:          Mapped[str]      = mapped_column(String(10), default="")
    comment:        Mapped[str]      = mapped_column(Text, default="")
    responsibility: Mapped[str]      = mapped_column(String(80), default="")
    deadline:       Mapped[str]      = mapped_column(String(12), default="")
    action_items:   Mapped[str]      = mapped_column(Text, default="")
    updated_by:     Mapped[str]      = mapped_column(String(80), default="")
    updated_at:     Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


class ArOverdueItemComment(Base):
    """Kommentar / Verantwortlicher / Maßnahmen je einzelnem offenen Posten (Beleg)."""
    __tablename__ = "ar_overdue_item_comments"
    id:             Mapped[int]      = mapped_column(primary_key=True)
    bukrs:          Mapped[str]      = mapped_column(String(10), default="")
    belnr:          Mapped[str]      = mapped_column(String(10), default="")
    gjahr:          Mapped[str]      = mapped_column(String(4),  default="")
    buzei:          Mapped[str]      = mapped_column(String(3),  default="")
    comment:        Mapped[str]      = mapped_column(Text, default="")
    responsibility: Mapped[str]      = mapped_column(String(80), default="")
    deadline:       Mapped[str]      = mapped_column(String(12), default="")
    action_items:   Mapped[str]      = mapped_column(Text, default="")
    updated_by:     Mapped[str]      = mapped_column(String(80), default="")
    updated_at:     Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)


# Migrations
with engine.connect() as _conn:
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS ar_overdue_runs ("
        "id           INTEGER PRIMARY KEY AUTOINCREMENT,"
        "stichtag     TEXT    NOT NULL,"
        "stichtag_fmt TEXT    NOT NULL DEFAULT '',"
        "bukrs_list   TEXT    NOT NULL DEFAULT '',"
        "months_back  INTEGER NOT NULL DEFAULT 36,"
        "item_count   INTEGER NOT NULL DEFAULT 0,"
        "sap_system   TEXT    NOT NULL DEFAULT '',"
        "created_by   TEXT    NOT NULL DEFAULT '',"
        "created_at   TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,"
        "items_json   TEXT    NOT NULL DEFAULT '[]'"
        ")"
    ))
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS ar_kam_entries ("
        "id            INTEGER PRIMARY KEY AUTOINCREMENT,"
        "kunnr         TEXT    NOT NULL UNIQUE,"
        "customer_name TEXT    NOT NULL DEFAULT '',"
        "land1         TEXT    NOT NULL DEFAULT '',"
        "kam_name      TEXT    NOT NULL DEFAULT '',"
        "account       TEXT    NOT NULL DEFAULT '',"
        "account_group TEXT    NOT NULL DEFAULT '',"
        "comments      TEXT    NOT NULL DEFAULT '',"
        "updated_at    TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP"
        ")"
    ))
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS ar_overdue_comments ("
        "id             INTEGER PRIMARY KEY AUTOINCREMENT,"
        "kunnr          TEXT    NOT NULL,"
        "bukrs          TEXT    NOT NULL DEFAULT '',"
        "comment        TEXT    NOT NULL DEFAULT '',"
        "responsibility TEXT    NOT NULL DEFAULT '',"
        "deadline       TEXT    NOT NULL DEFAULT '',"
        "action_items   TEXT    NOT NULL DEFAULT '',"
        "updated_by     TEXT    NOT NULL DEFAULT '',"
        "updated_at     TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,"
        "UNIQUE(kunnr, bukrs)"
        ")"
    ))
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS ar_overdue_item_comments ("
        "id             INTEGER PRIMARY KEY AUTOINCREMENT,"
        "bukrs          TEXT    NOT NULL DEFAULT '',"
        "belnr          TEXT    NOT NULL DEFAULT '',"
        "gjahr          TEXT    NOT NULL DEFAULT '',"
        "buzei          TEXT    NOT NULL DEFAULT '',"
        "comment        TEXT    NOT NULL DEFAULT '',"
        "responsibility TEXT    NOT NULL DEFAULT '',"
        "deadline       TEXT    NOT NULL DEFAULT '',"
        "action_items   TEXT    NOT NULL DEFAULT '',"
        "updated_by     TEXT    NOT NULL DEFAULT '',"
        "updated_at     TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,"
        "UNIQUE(bukrs, belnr, gjahr, buzei)"
        ")"
    ))
    _conn.commit()


def _cleanup_leaked_created_by() -> None:
    """Einmalige Selbstheilung beim Start: repariert Zeilen, die vor dem Fix
    in ap_aging.html (siehe _sanitize_created_by) versehentlich das komplette
    Session-Objekt inkl. SAP-Klartextpasswort im created_by-Feld gespeichert
    hatten. Laeuft bei jedem Start, ist nach der ersten Bereinigung ein
    schneller No-Op (keine Treffer mehr) und erfordert keinen manuellen
    Eingriff an der DB-Datei."""
    try:
        with engine.connect() as _conn:
            total = 0
            for _table in ("ap_aging_runs", "ar_overdue_runs"):
                rows = _conn.execute(text(
                    f"SELECT id, created_by FROM {_table} "
                    f"WHERE length(created_by) > 64 OR created_by LIKE '{{%' OR created_by LIKE '[%'"
                )).fetchall()
                for _rid, _raw in rows:
                    _safe = _sanitize_created_by(_raw)
                    _conn.execute(
                        text(f"UPDATE {_table} SET created_by = :cb WHERE id = :id"),
                        {"cb": _safe, "id": _rid},
                    )
                total += len(rows)
            if total:
                _conn.commit()
                log.warning(
                    "Startup-Bereinigung: %d alte created_by-Werte repariert (sahen nach "
                    "Objekt/Zugangsdaten statt Benutzername aus).", total,
                )
    except Exception as _exc:
        log.warning("Startup-Bereinigung von created_by fehlgeschlagen (wird beim naechsten Start erneut versucht): %s", _exc)


# Hinweis: Aufruf erfolgt in lifespan() (Startup-Hook), NICHT hier auf
# Modulebene - main.py muss fuer Alembic (migrations/env.py) sicher
# importierbar sein, ohne beim blossen Import echte DB-Schreibzugriffe
# auszuloesen (siehe G-TLS-Auth/Alembic, Nov. 2026).


class ArOverdueSyncIn(BaseModel):
    bukrs:       str = "0435"
    key_date:    str = ""       # YYYYMMDD, leer = heute
    months_back: int = 36
    sap_system:  str = ""
    created_by:  str = ""


class KamEntryIn(BaseModel):
    kunnr:         str
    customer_name: str = ""
    land1:         str = ""
    kam_name:      str = ""
    account:       str = ""
    account_group: str = ""
    comments:      str = ""


class ArOverdueCommentIn(BaseModel):
    kunnr:          str
    bukrs:          str = ""
    comment:        str = ""
    responsibility: str = ""
    deadline:       str = ""
    action_items:   str = ""
    updated_by:     str = ""


class ArOverdueItemCommentIn(BaseModel):
    bukrs:          str = ""
    belnr:          str = ""
    gjahr:          str = ""
    buzei:          str = ""
    comment:        str = ""
    responsibility: str = ""
    deadline:       str = ""
    action_items:   str = ""
    updated_by:     str = ""


@app.post("/ar-overdue/sync", tags=["Reporting"])
def ar_overdue_sync(body: ArOverdueSyncIn):
    """Liest BSID aus SAP und speichert den Run in der DB."""
    import json as _json
    from datetime import date as _date

    # KAM-Liste aus DB laden und mitschicken
    with SessionLocal() as db:
        kam_rows = db.execute(text("SELECT kunnr, kam_name FROM ar_kam_entries")).fetchall()
        kam_list = [{"kunnr": r.kunnr, "kam_name": r.kam_name} for r in kam_rows]

    payload = {
        "bukrs":       body.bukrs,
        "key_date":    body.key_date,
        "months_back": body.months_back,
        "kam_list":    kam_list,
    }
    result = _bridge_post("/ar-overdue/bsid-import", payload, timeout=300)
    if result.get("status") == "error":
        raise HTTPException(502, f"SAP-Import fehlgeschlagen: {result.get('message','?')}")

    stichtag_raw = result.get("stichtag", _date.today().strftime("%Y%m%d"))
    stichtag_iso = f"{stichtag_raw[:4]}-{stichtag_raw[4:6]}-{stichtag_raw[6:]}"
    stichtag_fmt = f"{stichtag_raw[6:]}.{stichtag_raw[4:6]}.{stichtag_raw[:4]}"
    items        = result.get("items", [])

    with SessionLocal() as db:
        run = ArOverdueRun(
            stichtag     = stichtag_iso,
            stichtag_fmt = stichtag_fmt,
            bukrs_list   = body.bukrs,
            months_back  = body.months_back,
            item_count   = len(items),
            sap_system   = body.sap_system or "SEP",
            created_by   = _sanitize_created_by(body.created_by),
            items_json   = _json.dumps(items, ensure_ascii=False),
        )
        db.add(run)
        db.commit()
        db.refresh(run)
        return {
            "id":         run.id,
            "stichtag":   stichtag_iso,
            "item_count": run.item_count,
            "created_at": str(run.created_at),
        }


@app.get("/ar-overdue/runs", tags=["Reporting"])
def ar_overdue_runs_list():
    with SessionLocal() as db:
        rows = db.execute(text(
            "SELECT id, stichtag, stichtag_fmt, bukrs_list, months_back, "
            "item_count, sap_system, created_by, created_at "
            "FROM ar_overdue_runs ORDER BY created_at DESC"
        )).fetchall()
        return [dict(r._mapping) for r in rows]


@app.get("/ar-overdue/runs/{run_id}", tags=["Reporting"])
def ar_overdue_run_get(run_id: int):
    import json as _json
    with SessionLocal() as db:
        row = db.execute(
            text("SELECT * FROM ar_overdue_runs WHERE id = :id"), {"id": run_id}
        ).fetchone()
        if not row:
            raise HTTPException(404, "Run nicht gefunden")
        d = dict(row._mapping)
        items = _json.loads(d.pop("items_json", "[]"))

        # Klärungs-Felder je einzelnem Posten (Beleg) nachladen und zuordnen
        # (Schlüssel: Buchungskreis + Belegnummer + Geschäftsjahr + Positionsnummer)
        ic_rows = db.execute(text(
            "SELECT bukrs, belnr, gjahr, buzei, comment, responsibility, deadline, action_items "
            "FROM ar_overdue_item_comments"
        )).fetchall()
        ic_map = {
            (r.bukrs, r.belnr, r.gjahr, r.buzei): dict(r._mapping)
            for r in ic_rows
        }
        for it in items:
            key = (it.get("bukrs", ""), it.get("belnr", ""), it.get("gjahr", ""), it.get("buzei", ""))
            c = ic_map.get(key, {})
            it["comment"]        = c.get("comment", "")
            it["responsibility"] = c.get("responsibility", "")
            it["deadline"]       = c.get("deadline", "")
            it["action_items"]   = c.get("action_items", "")

        d["items"] = items
        return d


@app.delete("/ar-overdue/runs/{run_id}", tags=["Reporting"])
def ar_overdue_run_delete(run_id: int):
    with SessionLocal() as db:
        r = db.execute(
            text("DELETE FROM ar_overdue_runs WHERE id = :id"), {"id": run_id}
        )
        db.commit()
        if r.rowcount == 0:
            raise HTTPException(404, "Run nicht gefunden")
        return {"deleted": run_id}


class ArOverdueCalcDueIn(BaseModel):
    sap_system: str = ""


@app.post("/ar-overdue/runs/{run_id}/calc-due", tags=["Reporting"])
def ar_overdue_calc_due(run_id: int, body: ArOverdueCalcDueIn = ArOverdueCalcDueIn()):
    """
    Phase 2: Fälligkeitsdaten via Z_FI_DUE_DATE berechnen und den Run aktualisieren.
    Lädt items_json aus der DB, ruft den Worker-Handler calc_ar_due_dates auf,
    speichert die aktualisierten Items zurück.
    """
    import json as _json
    with SessionLocal() as db:
        row = db.execute(
            text("SELECT * FROM ar_overdue_runs WHERE id = :id"), {"id": run_id}
        ).fetchone()
        if not row:
            raise HTTPException(404, "Run nicht gefunden")
        d        = dict(row._mapping)
        items    = _json.loads(d.get("items_json", "[]"))
        stichtag = d.get("stichtag", "")          # YYYY-MM-DD

    key_date_str = stichtag.replace("-", "") if stichtag else ""

    payload = {
        "items":    items,
        "key_date": key_date_str,
    }
    result = _bridge_post("/ar-overdue/calc-due", payload, timeout=600)
    if result.get("status") == "error":
        raise HTTPException(502, f"Fälligkeitsberechnung fehlgeschlagen: {result.get('message','?')}")

    updated_items = result.get("items", items)
    with SessionLocal() as db:
        db.execute(
            text("UPDATE ar_overdue_runs SET items_json = :j WHERE id = :id"),
            {"j": _json.dumps(updated_items, ensure_ascii=False), "id": run_id},
        )
        db.commit()

    return {
        "run_id":        run_id,
        "updated_count": result.get("updated_count", 0),
        "empty_count":   result.get("empty_count", 0),
        "error_count":   result.get("error_count", 0),
        "same_count":    result.get("same_count", 0),
        "item_count":    len(updated_items),
    }


@app.get("/ar-overdue/summary", tags=["Reporting"])
def ar_overdue_summary(run_id: int = 0):
    """
    Gibt eine verdichtete Kundenzusammenfassung zurück (1 Zeile pro Debitor).
    Schlägt KAM + Kommentare nach und hängt sie an.
    """
    import json as _json
    with SessionLocal() as db:
        if run_id:
            row = db.execute(
                text("SELECT * FROM ar_overdue_runs WHERE id = :id"), {"id": run_id}
            ).fetchone()
        else:
            row = db.execute(
                text("SELECT * FROM ar_overdue_runs ORDER BY created_at DESC LIMIT 1")
            ).fetchone()
        if not row:
            return {"items": [], "stichtag": ""}
        d = dict(row._mapping)
        items = _json.loads(d.get("items_json", "[]"))
        stichtag = d.get("stichtag", "")

        # KAM + Kommentare nachladen
        kam_rows = db.execute(text("SELECT kunnr, kam_name FROM ar_kam_entries")).fetchall()
        kam_map  = {r.kunnr.lstrip("0"): r.kam_name for r in kam_rows}

        cmt_rows = db.execute(text(
            "SELECT kunnr, comment, responsibility, deadline, action_items "
            "FROM ar_overdue_comments"
        )).fetchall()
        cmt_map  = {r.kunnr: dict(r._mapping) for r in cmt_rows}

    # Pro Debitor UND Waehrung aggregieren.
    # G-131 (2026-11-05): Vorher wurde pro Debitor (kunnr) aggregiert und
    # "waers" nur vom jeweils ERSTEN verarbeiteten Posten uebernommen - hat
    # ein Debitor Posten in mehreren Originalwaehrungen (z.B. INR und USD),
    # wurden deren Betraege blind zusammenaddiert und unter einer einzigen,
    # moeglicherweise falschen Waehrung ausgewiesen. Fix: Aggregationsschluessel
    # ist jetzt (kunnr, waers) - ein Debitor mit mehreren Waehrungen erzeugt
    # jetzt mehrere Zeilen, je eine pro Waehrung, analog zur Mehrwaehrungs-
    # Aufschluesselung der KPI-Kacheln und des Excel-Exports.
    agg: dict = {}
    for it in items:
        kunnr = it.get("kunnr", "").strip()
        waers = it.get("waers") or "?"
        key = (kunnr, waers)
        if key not in agg:
            agg[key] = {
                "kunnr":         kunnr,
                "customer_name": it.get("customer_name", ""),
                "bukrs":         it.get("bukrs", ""),
                "waers":         waers,
                "kam":           it.get("kam", "") or kam_map.get(kunnr.lstrip("0"), ""),
                "total":         0.0,
                "d30":           0.0,
                "d60":           0.0,
                "d90":           0.0,
                "d180":          0.0,
                "d180p":         0.0,
                "not_due":       0.0,
                "comment":       "",
                "responsibility":"",
                "deadline":      "",
                "action_items":  "",
            }
        a = agg[key]
        wrbtr = it.get("wrbtr", 0.0)
        a["total"]  += wrbtr
        a["d30"]    += it.get("d30",   0.0)
        a["d60"]    += it.get("d60",   0.0)
        a["d90"]    += it.get("d90",   0.0)
        a["d180"]   += it.get("d180",  0.0)
        a["d180p"]  += it.get("d180p", 0.0)
        overdue = it.get("d30",0) + it.get("d60",0) + it.get("d90",0) + it.get("d180",0) + it.get("d180p",0)
        a["not_due"] += max(0.0, wrbtr - overdue)

    # Kommentare einfügen (weiterhin pro Debitor, nicht pro Waehrung - ein
    # Debitor hat nur einen Kommentar/Verantwortlichen, unabhaengig davon,
    # ob seine offenen Posten in mehrere Waehrungs-Zeilen aufgeteilt sind).
    for key, a in agg.items():
        kunnr = key[0]
        c = cmt_map.get(kunnr, {})
        a["comment"]        = c.get("comment", "")
        a["responsibility"] = c.get("responsibility", "")
        a["deadline"]       = c.get("deadline", "")
        a["action_items"]   = c.get("action_items", "")

    result = sorted(agg.values(), key=lambda x: x["d60"] + x["d90"] + x["d180"] + x["d180p"], reverse=True)
    return {"items": result, "stichtag": stichtag, "run_id": d.get("id")}


@app.get("/ar-overdue/trend", tags=["Reporting"])
def ar_overdue_trend(bukrs: str = "", limit: int = 12):
    """Gibt Trend-Daten (Überfälligkeitssummen je Run) für Chart zurück.

    G-127 (2026-11-04): Vorher wurde bukrs nur als Vor-Filter auf
    ar_overdue_runs.bukrs_list angewendet (welche RUNS überhaupt
    berücksichtigt werden) - die Summenbildung selbst lief aber immer über
    ALLE items eines Runs, unabhängig vom bukrs-Parameter. Da ein Run
    praktisch immer alle Buchungskreise enthaelt, hatte der Filter dadurch
    nie eine sichtbare Wirkung: der Trend-Chart zeigte nach Auswahl eines
    einzelnen Buchungskreises weiterhin die Summe ueber ALLE Buchungskreise.
    Fix: items werden jetzt zusaetzlich auf Item-Ebene nach bukrs gefiltert,
    bevor die Alterungsklassen aufsummiert werden. Ausserdem: bukrs wird
    jetzt parametrisiert statt per f-String in die SQL eingebettet (war eine
    SQL-Injection-Luecke, da bukrs ein ungeprüfter Query-Parameter ist).
    """
    import json as _json
    with SessionLocal() as db:
        q = "SELECT id, stichtag, stichtag_fmt, items_json FROM ar_overdue_runs "
        params = {"lim": limit}
        if bukrs:
            q += "WHERE bukrs_list LIKE :bukrs_like "
            params["bukrs_like"] = f"%{bukrs}%"
        q += "ORDER BY stichtag DESC LIMIT :lim"
        rows = db.execute(text(q), params).fetchall()

    # G-131 (2026-11-05): "total_overdue"/d30..d180p oben summierten bisher
    # blind ueber ALLE Waehrungen eines Runs hinweg (EUR, USD, INR, ...) -
    # finanziell nicht aussagekraeftig, da Betraege in verschiedenen
    # Originalwaehrungen vorliegen und nicht einfach addiert werden duerfen.
    # Die blended-Felder bleiben fuer Abwaertskompatibilitaet erhalten, neu
    # dazu kommt "by_currency": je Run eine Aufschluesselung nach waers mit
    # denselben Alterungsklassen-Summen, analog zur Mehrwaehrungs-
    # Aufschluesselung der KPI-Kacheln im Cockpit.
    trend = []
    for row in reversed(rows):   # ältester zuerst für Chart
        items = _json.loads(row.items_json or "[]")
        if bukrs:
            items = [it for it in items if it.get("bukrs") == bukrs]
        totals = {"d30": 0.0, "d60": 0.0, "d90": 0.0, "d180": 0.0, "d180p": 0.0}
        by_currency: dict = {}
        for it in items:
            cur = it.get("waers") or "?"
            if cur not in by_currency:
                by_currency[cur] = {"d30": 0.0, "d60": 0.0, "d90": 0.0, "d180": 0.0, "d180p": 0.0}
            for k in totals:
                v = it.get(k, 0.0)
                totals[k] += v
                by_currency[cur][k] += v
        for cur, b in by_currency.items():
            b["total_overdue"] = sum(b.values())
        trend.append({
            "run_id":      row.id,
            "stichtag":    row.stichtag,
            "stichtag_fmt": row.stichtag_fmt,
            "total_overdue": sum(totals.values()),
            "by_currency": by_currency,
            **totals,
        })
    return trend


# ── KAM-Liste ─────────────────────────────────────────────────────────────────

@app.get("/ar-overdue/kam", tags=["Reporting"])
def ar_kam_list():
    with SessionLocal() as db:
        rows = db.execute(text("SELECT * FROM ar_kam_entries ORDER BY kunnr")).fetchall()
        return [dict(r._mapping) for r in rows]


@app.post("/ar-overdue/kam", tags=["Reporting"])
def ar_kam_upsert(body: KamEntryIn):
    with SessionLocal() as db:
        existing = db.execute(
            text("SELECT id FROM ar_kam_entries WHERE kunnr = :k"), {"k": body.kunnr}
        ).fetchone()
        if existing:
            db.execute(text(
                "UPDATE ar_kam_entries SET customer_name=:cn, land1=:l, kam_name=:kn, "
                "account=:ac, account_group=:ag, comments=:co, updated_at=CURRENT_TIMESTAMP "
                "WHERE kunnr=:k"
            ), {"cn": body.customer_name, "l": body.land1, "kn": body.kam_name,
                "ac": body.account, "ag": body.account_group, "co": body.comments,
                "k": body.kunnr})
        else:
            db.execute(text(
                "INSERT INTO ar_kam_entries (kunnr, customer_name, land1, kam_name, account, account_group, comments) "
                "VALUES (:kunnr, :cn, :l, :kn, :ac, :ag, :co)"
            ), {"kunnr": body.kunnr, "cn": body.customer_name, "l": body.land1,
                "kn": body.kam_name, "ac": body.account, "ag": body.account_group,
                "co": body.comments})
        db.commit()
    return {"status": "ok", "kunnr": body.kunnr}


@app.delete("/ar-overdue/kam/{entry_id}", tags=["Reporting"])
def ar_kam_delete(entry_id: int):
    with SessionLocal() as db:
        r = db.execute(text("DELETE FROM ar_kam_entries WHERE id = :id"), {"id": entry_id})
        db.commit()
        if r.rowcount == 0:
            raise HTTPException(404, "KAM-Eintrag nicht gefunden")
    return {"deleted": entry_id}


class KamBulkIn(BaseModel):
    entries: list[KamEntryIn]
    overwrite: bool = True   # True = leere Tabelle vor Import


@app.post("/ar-overdue/kam/bulk", tags=["Reporting"])
def ar_kam_bulk_import(body: KamBulkIn):
    """Bulk-Import der iKAM-Liste (z.B. aus Excel).
    Mit overwrite=true werden alle bestehenden Einträge ersetzt."""
    inserted = updated = 0
    with SessionLocal() as db:
        if body.overwrite:
            db.execute(text("DELETE FROM ar_kam_entries"))
        for e in body.entries:
            kunnr = str(e.kunnr).strip().zfill(10)
            exists = db.execute(
                text("SELECT id FROM ar_kam_entries WHERE kunnr = :k"), {"k": kunnr}
            ).fetchone()
            if exists:
                db.execute(text(
                    "UPDATE ar_kam_entries SET customer_name=:cn, land1=:l, kam_name=:kn, "
                    "account=:ac, account_group=:ag, comments=:co, updated_at=CURRENT_TIMESTAMP "
                    "WHERE kunnr=:k"
                ), {"cn": e.customer_name, "l": e.land1, "kn": e.kam_name,
                    "ac": e.account, "ag": e.account_group, "co": e.comments, "k": kunnr})
                updated += 1
            else:
                db.execute(text(
                    "INSERT INTO ar_kam_entries (kunnr, customer_name, land1, kam_name, "
                    "account, account_group, comments) VALUES (:k,:cn,:l,:kn,:ac,:ag,:co)"
                ), {"k": kunnr, "cn": e.customer_name, "l": e.land1, "kn": e.kam_name,
                    "ac": e.account, "ag": e.account_group, "co": e.comments})
                inserted += 1
        db.commit()
    return {"inserted": inserted, "updated": updated, "total": inserted + updated}


# ── Kommentare / Verantwortliche ───────────────────────────────────────────────

@app.get("/ar-overdue/comments", tags=["Reporting"])
def ar_comments_list(bukrs: str = ""):
    with SessionLocal() as db:
        if bukrs:
            rows = db.execute(
                text("SELECT * FROM ar_overdue_comments WHERE bukrs = :b OR bukrs = ''"),
                {"b": bukrs}
            ).fetchall()
        else:
            rows = db.execute(text("SELECT * FROM ar_overdue_comments")).fetchall()
        return [dict(r._mapping) for r in rows]


@app.post("/ar-overdue/comments", tags=["Reporting"])
def ar_comment_upsert(body: ArOverdueCommentIn):
    with SessionLocal() as db:
        existing = db.execute(
            text("SELECT id FROM ar_overdue_comments WHERE kunnr=:k AND bukrs=:b"),
            {"k": body.kunnr, "b": body.bukrs}
        ).fetchone()
        now = datetime.utcnow().isoformat()
        if existing:
            db.execute(text(
                "UPDATE ar_overdue_comments SET comment=:co, responsibility=:re, "
                "deadline=:dl, action_items=:ai, updated_by=:ub, updated_at=:ua "
                "WHERE kunnr=:k AND bukrs=:b"
            ), {"co": body.comment, "re": body.responsibility, "dl": body.deadline,
                "ai": body.action_items, "ub": body.updated_by, "ua": now,
                "k": body.kunnr, "b": body.bukrs})
        else:
            db.execute(text(
                "INSERT INTO ar_overdue_comments "
                "(kunnr, bukrs, comment, responsibility, deadline, action_items, updated_by, updated_at) "
                "VALUES (:k, :b, :co, :re, :dl, :ai, :ub, :ua)"
            ), {"k": body.kunnr, "b": body.bukrs, "co": body.comment,
                "re": body.responsibility, "dl": body.deadline, "ai": body.action_items,
                "ub": body.updated_by, "ua": now})
        db.commit()
    return {"status": "ok", "kunnr": body.kunnr}


@app.get("/ar-overdue/item-comments", tags=["Reporting"])
def ar_item_comments_list(bukrs: str = ""):
    with SessionLocal() as db:
        if bukrs:
            rows = db.execute(
                text("SELECT * FROM ar_overdue_item_comments WHERE bukrs = :b"),
                {"b": bukrs}
            ).fetchall()
        else:
            rows = db.execute(text("SELECT * FROM ar_overdue_item_comments")).fetchall()
        return [dict(r._mapping) for r in rows]


@app.post("/ar-overdue/item-comments", tags=["Reporting"])
def ar_item_comment_upsert(body: ArOverdueItemCommentIn):
    with SessionLocal() as db:
        existing = db.execute(
            text(
                "SELECT id FROM ar_overdue_item_comments "
                "WHERE bukrs=:bu AND belnr=:be AND gjahr=:gj AND buzei=:bz"
            ),
            {"bu": body.bukrs, "be": body.belnr, "gj": body.gjahr, "bz": body.buzei}
        ).fetchone()
        now = datetime.utcnow().isoformat()
        if existing:
            db.execute(text(
                "UPDATE ar_overdue_item_comments SET comment=:co, responsibility=:re, "
                "deadline=:dl, action_items=:ai, updated_by=:ub, updated_at=:ua "
                "WHERE bukrs=:bu AND belnr=:be AND gjahr=:gj AND buzei=:bz"
            ), {"co": body.comment, "re": body.responsibility, "dl": body.deadline,
                "ai": body.action_items, "ub": body.updated_by, "ua": now,
                "bu": body.bukrs, "be": body.belnr, "gj": body.gjahr, "bz": body.buzei})
        else:
            db.execute(text(
                "INSERT INTO ar_overdue_item_comments "
                "(bukrs, belnr, gjahr, buzei, comment, responsibility, deadline, action_items, updated_by, updated_at) "
                "VALUES (:bu, :be, :gj, :bz, :co, :re, :dl, :ai, :ub, :ua)"
            ), {"bu": body.bukrs, "be": body.belnr, "gj": body.gjahr, "bz": body.buzei,
                "co": body.comment, "re": body.responsibility, "dl": body.deadline,
                "ai": body.action_items, "ub": body.updated_by, "ua": now})
        db.commit()
    return {"status": "ok", "bukrs": body.bukrs, "belnr": body.belnr, "gjahr": body.gjahr, "buzei": body.buzei}


# ─────────────────────────────────────────────────────────────────────────────
# AR-Overdue / Automatischer Export je Buchungskreis (G-247, 2026-11-26,
# Nutzer-Wunsch nach dem SAP Import: "Exportieren in Excel ... je
# Buchungskreis einzeln" + "ermoegliche mir den Pfad, wo der Export
# automatisch stattfindet" + "erstelle mir ... einen Ordner 'Overdue_JJJJ-MM-TT'")
# ─────────────────────────────────────────────────────────────────────────────
class ArOverdueExportSettings(Base):
    """Globale Einstellung für den automatischen CustomerOverdue-Export (key→value)."""
    __tablename__ = "ar_overdue_export_settings"
    id:    Mapped[int] = mapped_column(primary_key=True)
    key:   Mapped[str] = mapped_column(String(64), unique=True)
    value: Mapped[str] = mapped_column(Text, default="")


try:
    import sqlite3 as _aoes_sq
    _aoes_db  = DATABASE_URL.replace("sqlite:///", "")
    _aoes_con = _aoes_sq.connect(_aoes_db, timeout=5)
    _aoes_con.execute("""
        CREATE TABLE IF NOT EXISTS ar_overdue_export_settings (
            id    INTEGER PRIMARY KEY AUTOINCREMENT,
            key   TEXT UNIQUE NOT NULL,
            value TEXT DEFAULT ''
        )
    """)
    # Standardwert eintragen falls noch nicht vorhanden (leer = noch nicht konfiguriert)
    _aoes_con.execute(
        "INSERT OR IGNORE INTO ar_overdue_export_settings (key, value) VALUES ('export_path', '')"
    )
    _aoes_con.commit()
    _aoes_con.close()
    log.info("ArOverdueExportSettings-Tabelle bereit.")
except Exception as _aoes_ex:
    log.warning("ArOverdueExportSettings-Migration fehlgeschlagen: %s", _aoes_ex)


@app.get("/ar-overdue/export-settings", tags=["Reporting"])
def get_ar_overdue_export_settings(db: Session = Depends(get_db)):
    rows = db.query(ArOverdueExportSettings).all()
    return {r.key: r.value for r in rows}


@app.post("/ar-overdue/export-settings", tags=["Reporting"])
def upsert_ar_overdue_export_settings(payload: dict, db: Session = Depends(get_db)):
    for k, v in payload.items():
        r = db.query(ArOverdueExportSettings).filter(ArOverdueExportSettings.key == k).first()
        if r:
            r.value = str(v)
        else:
            db.add(ArOverdueExportSettings(key=k, value=str(v)))
    db.commit()
    return {"ok": True}


class ArOverdueExportSaveIn(BaseModel):
    base_path:      str
    folder:         str = ""
    filename:       str
    content_base64: str


@app.post("/ar-overdue/export-save", tags=["Reporting"])
def ar_overdue_export_save_route(body: ArOverdueExportSaveIn):
    """
    Speichert eine im Browser erzeugte Customer-Overdue-Export-Datei (ein
    Workbook je Buchungskreis) lokal auf der Festplatte des Worker-Rechners -
    der Browser selbst kann keinen beliebigen lokalen Pfad ansprechen.
    """
    payload = {
        "base_path":      body.base_path,
        "folder":         body.folder,
        "filename":       body.filename,
        "content_base64": body.content_base64,
    }
    result = _bridge_post("/ar-overdue/export-save", payload, timeout=60)
    if result.get("status") == "error":
        raise HTTPException(502, f"Export-Speichern fehlgeschlagen: {result.get('message','?')}")
    return result



# ─────────────────────────────────────────────────────────────────────────────
# SFTP / FTP – Datei-Synchronisation (extern → lokal)
# ─────────────────────────────────────────────────────────────────────────────

class SftpConfig(Base):
    """FTP/SFTP-Verbindungskonfiguration – mehrere Einträge möglich."""
    __tablename__ = "sftp_config"
    id           : Mapped[int]      = mapped_column(primary_key=True)
    name         : Mapped[str]      = mapped_column(String(128), default="")       # Anzeigename
    protocol     : Mapped[str]      = mapped_column(String(8),   default="sftp")   # 'sftp' | 'ftp'
    host         : Mapped[str]      = mapped_column(String(255), default="")
    port         : Mapped[int]      = mapped_column(Integer,     default=22)
    username     : Mapped[str]      = mapped_column(String(128), default="")
    password     : Mapped[str]      = mapped_column(String(256), default="")
    remote_path  : Mapped[str]      = mapped_column(String(512), default="/")
    local_path   : Mapped[str]      = mapped_column(String(512), default="")
    date_filter  : Mapped[str]      = mapped_column(String(8),   default="week")   # day|week|month|year|all
    only_workdays: Mapped[int]      = mapped_column(Integer,     default=1)        # 1=nur Werktage
    active       : Mapped[int]      = mapped_column(Integer,     default=1)
    updated_at   : Mapped[datetime] = mapped_column(DateTime,    default=datetime.utcnow)


class SftpRun(Base):
    """Protokoll jedes SFTP/FTP-Synchronisationslaufs."""
    __tablename__ = "sftp_runs"
    id            : Mapped[int]      = mapped_column(primary_key=True)
    config_id     : Mapped[int]      = mapped_column(Integer,    default=1)
    started_at    : Mapped[datetime] = mapped_column(DateTime, default=datetime.utcnow)
    finished_at   : Mapped[Optional[datetime]] = mapped_column(DateTime, nullable=True)
    status        : Mapped[str]      = mapped_column(String(16), default="running")
    files_synced  : Mapped[int]      = mapped_column(Integer,    default=0)
    files_skipped : Mapped[int]      = mapped_column(Integer,    default=0)
    triggered_by  : Mapped[str]      = mapped_column(String(32), default="")
    error_msg     : Mapped[str]      = mapped_column(Text,       default="")


# DB-Migration SFTP
with engine.connect() as _conn:
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS sftp_config ("
        "id            INTEGER PRIMARY KEY AUTOINCREMENT,"
        "name          TEXT    NOT NULL DEFAULT '',"
        "protocol      TEXT    NOT NULL DEFAULT 'sftp',"
        "host          TEXT    NOT NULL DEFAULT '',"
        "port          INTEGER NOT NULL DEFAULT 22,"
        "username      TEXT    NOT NULL DEFAULT '',"
        "password      TEXT    NOT NULL DEFAULT '',"
        "remote_path   TEXT    NOT NULL DEFAULT '/',"
        "local_path    TEXT    NOT NULL DEFAULT '',"
        "date_filter   TEXT    NOT NULL DEFAULT 'week',"
        "only_workdays INTEGER NOT NULL DEFAULT 1,"
        "active        INTEGER NOT NULL DEFAULT 1,"
        "updated_at    TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP"
        ")"
    ))
    # Spalten-Migration (bestehende Tabelle ergänzen)
    for _col, _dflt in [("name", "''"), ("date_filter", "'week'"), ("only_workdays", "1")]:
        try:
            _conn.execute(text(f"ALTER TABLE sftp_config ADD COLUMN {_col} TEXT NOT NULL DEFAULT {_dflt}"))
        except Exception:
            pass
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS sftp_runs ("
        "id            INTEGER PRIMARY KEY AUTOINCREMENT,"
        "config_id     INTEGER NOT NULL DEFAULT 1,"
        "started_at    TIMESTAMP NOT NULL DEFAULT CURRENT_TIMESTAMP,"
        "finished_at   TIMESTAMP,"
        "status        TEXT    NOT NULL DEFAULT 'running',"
        "files_synced  INTEGER NOT NULL DEFAULT 0,"
        "files_skipped INTEGER NOT NULL DEFAULT 0,"
        "triggered_by  TEXT    NOT NULL DEFAULT '',"
        "error_msg     TEXT    NOT NULL DEFAULT ''"
        ")"
    ))
    try:
        _conn.execute(text("ALTER TABLE sftp_runs ADD COLUMN config_id INTEGER NOT NULL DEFAULT 1"))
    except Exception:
        pass
    _conn.commit()


def trigger_sftp_sync(config_id: int = 1, triggered_by: str = "scheduler") -> None:
    """Startet SFTP-Sync für eine bestimmte Config via Bridge."""
    with SessionLocal() as db:
        cfg = db.get(SftpConfig, config_id)
        if not cfg or not cfg.active or not cfg.host:
            log.info("SFTP-Sync config_id=%d: kein aktiver Config-Eintrag – übersprungen.", config_id)
            return
        # Werte VOR dem Session-Close lesen (DetachedInstanceError vermeiden)
        _protocol      = cfg.protocol
        _host          = cfg.host
        _port          = cfg.port
        _username      = cfg.username
        _password      = cfg.password
        _remote_path   = cfg.remote_path
        _local_path    = cfg.local_path
        _date_filter   = cfg.date_filter   or "week"
        _only_workdays = cfg.only_workdays if cfg.only_workdays is not None else 1

        run = SftpRun(config_id=config_id, triggered_by=triggered_by)
        db.add(run)
        db.commit()
        db.refresh(run)
        run_id = run.id

    payload = {
        "protocol":      _protocol,
        "host":          _host,
        "port":          _port,
        "username":      _username,
        "password":      _password,
        "remote_path":   _remote_path,
        "local_path":    _local_path,
        "date_filter":   _date_filter,
        "only_workdays": bool(_only_workdays),
    }
    try:
        result = _bridge_post("/filesync/sync", payload, timeout=300)
        status        = "ok" if result.get("status") == "ok" else "error"
        files_synced  = result.get("files_synced", 0)
        files_skipped = result.get("files_skipped", 0)
        error_msg     = result.get("message", "") if status == "error" else ""
    except Exception as exc:
        status = "error"; files_synced = 0; files_skipped = 0; error_msg = str(exc)

    with SessionLocal() as db:
        db.execute(text(
            "UPDATE sftp_runs SET status=:s, files_synced=:fs, files_skipped=:fsk, "
            "finished_at=:fa, error_msg=:em WHERE id=:id"
        ), {"s": status, "fs": files_synced, "fsk": files_skipped,
            "fa": datetime.utcnow(), "em": error_msg, "id": run_id})
        db.commit()
    log.info("SFTP-Sync config=%d run=%d: %s · synced=%d skipped=%d",
             config_id, run_id, status, files_synced, files_skipped)


class SftpConfigIn(BaseModel):
    name          : str = ""
    protocol      : str = "sftp"
    host          : str = ""
    port          : int = 22
    username      : str = ""
    password      : str = ""
    remote_path   : str = "/"
    local_path    : str = ""
    date_filter   : str = "week"   # day|week|month|year|all
    only_workdays : int = 1
    active        : int = 1


# ── Multi-Config Endpoints ────────────────────────────────────────────────────

@app.get("/filesync/configs", tags=["SFTP"])
def sftp_configs_list():
    """Alle SFTP-Verbindungen."""
    with SessionLocal() as db:
        rows = db.execute(text(
            "SELECT id, name, protocol, host, port, username, password, "
            "remote_path, local_path, date_filter, only_workdays, active "
            "FROM sftp_config ORDER BY id"
        )).fetchall()
        result = []
        for r in rows:
            d = dict(r._mapping)
            d["password"] = "●●●●●●" if d.get("password") else ""
            result.append(d)
        return result


@app.post("/filesync/configs", tags=["SFTP"])
def sftp_config_create(body: SftpConfigIn):
    """Neue SFTP-Verbindung anlegen."""
    with SessionLocal() as db:
        cfg = SftpConfig(
            name=body.name, protocol=body.protocol, host=body.host,
            port=body.port, username=body.username, password=body.password,
            remote_path=body.remote_path, local_path=body.local_path,
            date_filter=body.date_filter, only_workdays=body.only_workdays,
            active=body.active,
        )
        db.add(cfg)
        db.commit()
        db.refresh(cfg)
        new_id = cfg.id
    reload_schedules()
    return {"status": "ok", "id": new_id}


@app.put("/filesync/configs/{cfg_id}", tags=["SFTP"])
def sftp_config_update(cfg_id: int, body: SftpConfigIn):
    """SFTP-Verbindung aktualisieren."""
    with SessionLocal() as db:
        cfg = db.get(SftpConfig, cfg_id)
        if not cfg:
            raise HTTPException(404, "Verbindung nicht gefunden")
        pw = body.password if body.password not in ("●●●●●●", "") else cfg.password
        cfg.name          = body.name
        cfg.protocol      = body.protocol
        cfg.host          = body.host
        cfg.port          = body.port
        cfg.username      = body.username
        cfg.password      = pw
        cfg.remote_path   = body.remote_path
        cfg.local_path    = body.local_path
        cfg.date_filter   = body.date_filter
        cfg.only_workdays = body.only_workdays
        cfg.active        = body.active
        cfg.updated_at    = datetime.utcnow()
        db.commit()
    reload_schedules()
    return {"status": "ok"}


@app.delete("/filesync/configs/{cfg_id}", tags=["SFTP"])
def sftp_config_delete(cfg_id: int):
    """SFTP-Verbindung löschen."""
    with SessionLocal() as db:
        cfg = db.get(SftpConfig, cfg_id)
        if not cfg:
            raise HTTPException(404, "Verbindung nicht gefunden")
        db.delete(cfg)
        db.commit()
    reload_schedules()
    return {"status": "ok"}


@app.post("/filesync/test/{cfg_id}", tags=["SFTP"])
def sftp_test_by_id(cfg_id: int):
    """Testet eine SFTP-Verbindung via Bridge."""
    with SessionLocal() as db:
        cfg = db.get(SftpConfig, cfg_id)
        if not cfg or not cfg.host:
            raise HTTPException(400, "Keine Konfiguration gespeichert")
        payload = {
            "protocol":    cfg.protocol,
            "host":        cfg.host,
            "port":        cfg.port,
            "username":    cfg.username,
            "password":    cfg.password,
            "remote_path": cfg.remote_path,
            "local_path":  cfg.local_path,
            "test_only":   True,
        }
    result = _bridge_post("/filesync/sync", payload, timeout=30)
    if result.get("status") == "error":
        raise HTTPException(502, result.get("message", "Verbindung fehlgeschlagen"))
    return {"status": "ok", "message": result.get("message", "Verbindung OK")}


@app.post("/filesync/sync/{cfg_id}", tags=["SFTP"])
def sftp_sync_by_id(cfg_id: int):
    """Manueller Sync für eine bestimmte SFTP-Verbindung."""
    trigger_sftp_sync(config_id=cfg_id, triggered_by="manual")
    with SessionLocal() as db:
        run = db.execute(
            text("SELECT * FROM sftp_runs WHERE config_id=:c ORDER BY id DESC LIMIT 1"),
            {"c": cfg_id}
        ).fetchone()
    if not run:
        return {"status": "ok"}
    r = dict(run._mapping)
    return {"status": r["status"], "files_synced": r["files_synced"],
            "files_skipped": r["files_skipped"], "error_msg": r["error_msg"]}


@app.get("/filesync/runs", tags=["SFTP"])
def sftp_runs_list(config_id: Optional[int] = None, limit: int = 50):
    with SessionLocal() as db:
        if config_id:
            rows = db.execute(text(
                "SELECT id, config_id, started_at, finished_at, status, files_synced, "
                "files_skipped, triggered_by, error_msg FROM sftp_runs "
                "WHERE config_id=:c ORDER BY id DESC LIMIT :l"
            ), {"c": config_id, "l": limit}).fetchall()
        else:
            rows = db.execute(text(
                "SELECT id, config_id, started_at, finished_at, status, files_synced, "
                "files_skipped, triggered_by, error_msg FROM sftp_runs "
                "ORDER BY id DESC LIMIT :l"
            ), {"l": limit}).fetchall()
        return [dict(r._mapping) for r in rows]


# ── Backward-compat: erste Verbindung ────────────────────────────────────────

@app.get("/filesync/config", tags=["SFTP"])
def sftp_config_get():
    with SessionLocal() as db:
        row = db.execute(text("SELECT * FROM sftp_config ORDER BY id LIMIT 1")).fetchone()
        if not row:
            return {"id": 0, "name": "", "protocol": "sftp", "host": "", "port": 22,
                    "username": "", "password": "", "remote_path": "/",
                    "local_path": "", "date_filter": "week", "only_workdays": 1, "active": 1}
        d = dict(row._mapping)
        d["password"] = "●●●●●●" if d.get("password") else ""
        return d


@app.post("/filesync/test", tags=["SFTP"])
def sftp_test():
    with SessionLocal() as db:
        row = db.execute(text("SELECT * FROM sftp_config ORDER BY id LIMIT 1")).fetchone()
        if not row or not row.host:
            raise HTTPException(400, "Keine Konfiguration gespeichert")
        payload = {
            "protocol":    row.protocol,
            "host":        row.host,
            "port":        row.port,
            "username":    row.username,
            "password":    row.password,
            "remote_path": row.remote_path,
            "local_path":  row.local_path,
            "test_only":   True,
        }
    result = _bridge_post("/filesync/sync", payload, timeout=30)
    if result.get("status") == "error":
        raise HTTPException(502, result.get("message", "Verbindung fehlgeschlagen"))
    return {"status": "ok", "message": result.get("message", "Verbindung OK")}


@app.post("/filesync/sync", tags=["SFTP"])
def sftp_sync_manual():
    with SessionLocal() as db:
        row = db.execute(text("SELECT id FROM sftp_config ORDER BY id LIMIT 1")).fetchone()
    cfg_id = row[0] if row else 1
    trigger_sftp_sync(config_id=cfg_id, triggered_by="manual")
    with SessionLocal() as db:
        run = db.execute(
            text("SELECT * FROM sftp_runs WHERE config_id=:c ORDER BY id DESC LIMIT 1"),
            {"c": cfg_id}
        ).fetchone()
    if not run:
        return {"status": "ok"}
    r = dict(run._mapping)
    return {"status": r["status"], "files_synced": r["files_synced"],
            "files_skipped": r["files_skipped"], "error_msg": r["error_msg"]}


# ─────────────────────────────────────────────────────────────────────────────
# GLOBALE BUCHUNGSHISTORIE
# ─────────────────────────────────────────────────────────────────────────────

class GlobalBookingEntry(Base):
    __tablename__ = "global_booking_history"
    id          : Mapped[int]      = mapped_column(primary_key=True)
    module      : Mapped[str]      = mapped_column(String(32),  default="")
    bukrs       : Mapped[str]      = mapped_column(String(8),   default="")
    sap_system  : Mapped[str]      = mapped_column(String(16),  default="")
    doc_date    : Mapped[str]      = mapped_column(String(10),  default="")
    yr          : Mapped[str]      = mapped_column(String(4),   default="")
    period      : Mapped[str]      = mapped_column(String(2),   default="")
    belnr       : Mapped[str]      = mapped_column(String(18),  default="")
    obj_key     : Mapped[str]      = mapped_column(String(20),  default="")
    ref_doc_no  : Mapped[str]      = mapped_column(String(64),  default="")
    header_txt  : Mapped[str]      = mapped_column(String(128), default="")
    amount      : Mapped[float]    = mapped_column(Float,       default=0.0)
    currency    : Mapped[str]      = mapped_column(String(4),   default="EUR")
    description : Mapped[str]      = mapped_column(String(256), default="")
    booked_by   : Mapped[str]      = mapped_column(String(128), default="")
    booked_at   : Mapped[str]      = mapped_column(String(32),  default="")
    status      : Mapped[str]      = mapped_column(String(16),  default="booked")
    source      : Mapped[str]      = mapped_column(String(16),  default="app")

# Migration
with engine.connect() as _conn:
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS global_booking_history ("
        "id          INTEGER PRIMARY KEY AUTOINCREMENT,"
        "module      TEXT NOT NULL DEFAULT '',"
        "bukrs       TEXT NOT NULL DEFAULT '',"
        "sap_system  TEXT NOT NULL DEFAULT '',"
        "doc_date    TEXT NOT NULL DEFAULT '',"
        "yr          TEXT NOT NULL DEFAULT '',"
        "period      TEXT NOT NULL DEFAULT '',"
        "belnr       TEXT NOT NULL DEFAULT '',"
        "obj_key     TEXT NOT NULL DEFAULT '',"
        "ref_doc_no  TEXT NOT NULL DEFAULT '',"
        "header_txt  TEXT NOT NULL DEFAULT '',"
        "amount      REAL NOT NULL DEFAULT 0.0,"
        "currency    TEXT NOT NULL DEFAULT 'EUR',"
        "description TEXT NOT NULL DEFAULT '',"
        "booked_by   TEXT NOT NULL DEFAULT '',"
        "booked_at   TEXT NOT NULL DEFAULT '',"
        "status      TEXT NOT NULL DEFAULT 'booked',"
        "source      TEXT NOT NULL DEFAULT 'app'"
        ")"
    ))
    _conn.commit()

class GlobalBookingIn(BaseModel):
    module      : str   = ""
    bukrs       : str   = ""
    sap_system  : str   = ""
    doc_date    : str   = ""
    yr          : str   = ""
    period      : str   = ""
    belnr       : str   = ""
    obj_key     : str   = ""
    ref_doc_no  : str   = ""
    header_txt  : str   = ""
    amount      : float = 0.0
    currency    : str   = "EUR"
    description : str   = ""
    booked_by   : str   = ""
    booked_at   : str   = ""
    status      : str   = "booked"
    source      : str   = "app"

@app.post("/booking-history", tags=["Global"])
def booking_history_save(body: GlobalBookingIn):
    with SessionLocal() as db:
        row = GlobalBookingEntry(
            module=body.module, bukrs=body.bukrs, sap_system=body.sap_system,
            doc_date=body.doc_date, yr=body.yr, period=body.period,
            belnr=body.belnr, obj_key=body.obj_key,
            ref_doc_no=body.ref_doc_no, header_txt=body.header_txt,
            amount=body.amount, currency=body.currency,
            description=body.description, booked_by=body.booked_by,
            booked_at=body.booked_at or datetime.utcnow().isoformat(),
            status=body.status, source=body.source,
        )
        db.add(row); db.commit(); db.refresh(row)
        return {"id": row.id, "status": "saved"}


@app.get("/booking-history", tags=["Global"])
def booking_history_list(
    module: str = "", bukrs: str = "", limit: int = 500,
    db: Session = Depends(get_db)
):
    q = db.query(GlobalBookingEntry).order_by(GlobalBookingEntry.id.desc())
    if module:
        q = q.filter(GlobalBookingEntry.module == module)
    if bukrs:
        q = q.filter(GlobalBookingEntry.bukrs == bukrs)
    rows = q.limit(limit).all()
    return [
        {
            "id": r.id, "module": r.module, "bukrs": r.bukrs,
            "sap_system": r.sap_system, "doc_date": r.doc_date,
            "yr": r.yr, "period": r.period, "belnr": r.belnr,
            "obj_key": r.obj_key, "ref_doc_no": r.ref_doc_no,
            "header_txt": r.header_txt, "amount": r.amount,
            "currency": r.currency, "description": r.description,
            "booked_by": r.booked_by, "booked_at": r.booked_at,
            "status": r.status, "source": r.source,
        }
        for r in rows
    ]
# ═══════════════════════════════════════════════════════════════════════════════
# USt-Firmenwagen
# ═══════════════════════════════════════════════════════════════════════════════

class UstFirmenwagenRun(Base):
    __tablename__ = "ust_firmenwagen_runs"
    id           : Mapped[int]  = mapped_column(Integer, primary_key=True, autoincrement=True)
    periode      : Mapped[str]  = mapped_column(String(20),  default="")
    post_date    : Mapped[str]  = mapped_column(String(10),  default="")
    bukrs        : Mapped[str]  = mapped_column(String(8),   default="0435")
    fis_period   : Mapped[str]  = mapped_column(String(4),   default="")
    fisc_year    : Mapped[str]  = mapped_column(String(4),   default="")
    ref_doc      : Mapped[str]  = mapped_column(String(64),  default="")
    header_txt   : Mapped[str]  = mapped_column(String(128), default="")
    sap_system   : Mapped[str]  = mapped_column(String(16),  default="SEP")
    total_amount : Mapped[float]= mapped_column(Float,       default=0.0)
    row_count    : Mapped[int]  = mapped_column(Integer,     default=0)
    status       : Mapped[str]  = mapped_column(String(16),  default="saved")
    created_by   : Mapped[str]  = mapped_column(String(128), default="")
    created_at   : Mapped[str]  = mapped_column(String(32),  default="")
    lines_json   : Mapped[str]  = mapped_column(Text,        default="[]")

# Migration
with engine.connect() as _conn:
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS ust_firmenwagen_runs ("
        "id           INTEGER PRIMARY KEY AUTOINCREMENT,"
        "periode      TEXT NOT NULL DEFAULT '',"
        "post_date    TEXT NOT NULL DEFAULT '',"
        "bukrs        TEXT NOT NULL DEFAULT '0435',"
        "fis_period   TEXT NOT NULL DEFAULT '',"
        "fisc_year    TEXT NOT NULL DEFAULT '',"
        "ref_doc      TEXT NOT NULL DEFAULT '',"
        "header_txt   TEXT NOT NULL DEFAULT '',"
        "sap_system   TEXT NOT NULL DEFAULT 'SEP',"
        "total_amount REAL NOT NULL DEFAULT 0.0,"
        "row_count    INTEGER NOT NULL DEFAULT 0,"
        "status       TEXT NOT NULL DEFAULT 'saved',"
        "created_by   TEXT NOT NULL DEFAULT '',"
        "created_at   TEXT NOT NULL DEFAULT '',"
        "lines_json   TEXT NOT NULL DEFAULT '[]'"
        ")"
    ))
    _conn.commit()

class UwLineIn(BaseModel):
    persnr       : str   = ""
    nachname     : str   = ""
    kostenstelle : str   = ""
    gvw          : float = 0.0
    fahrten      : float = 0.0
    amount       : float = 0.0
    status       : str   = "pending"
    belnr        : str   = ""

class UwRunIn(BaseModel):
    periode    : str          = ""
    post_date  : str          = ""
    bukrs      : str          = "0435"
    fis_period : str          = ""
    fisc_year  : str          = ""
    ref_doc    : str          = ""
    header_txt : str          = ""
    sap_system : str          = "SEP"
    created_by : str          = ""
    lines      : list[UwLineIn] = []

def _uw_status(lines: list) -> str:
    if not lines:
        return "saved"
    booked = sum(1 for l in lines if l.get("status") == "booked")
    if booked == len(lines):
        return "booked"
    if booked > 0:
        return "partial"
    return "saved"

@app.post("/ust-firmenwagen", tags=["USt-Firmenwagen"])
def uw_create(body: UwRunIn):
    import json as _json
    lines_data = [l.model_dump() for l in body.lines]
    total = round(sum(l["amount"] for l in lines_data), 2)
    with SessionLocal() as db:
        run = UstFirmenwagenRun(
            periode=body.periode, post_date=body.post_date, bukrs=body.bukrs,
            fis_period=body.fis_period, fisc_year=body.fisc_year,
            ref_doc=body.ref_doc, header_txt=body.header_txt,
            sap_system=body.sap_system, total_amount=total,
            row_count=len(lines_data), status=_uw_status(lines_data),
            created_by=body.created_by,
            created_at=datetime.utcnow().isoformat(),
            lines_json=_json.dumps(lines_data, ensure_ascii=False),
        )
        db.add(run)
        db.commit()
        db.refresh(run)
        return {"id": run.id, "total_amount": run.total_amount, "row_count": run.row_count}

@app.patch("/ust-firmenwagen/{run_id}", tags=["USt-Firmenwagen"])
def uw_update(run_id: int, body: UwRunIn):
    import json as _json
    lines_data = [l.model_dump() for l in body.lines]
    total = round(sum(l["amount"] for l in lines_data), 2)
    with SessionLocal() as db:
        run = db.get(UstFirmenwagenRun, run_id)
        if not run:
            raise HTTPException(status_code=404, detail="Run not found")
        run.periode      = body.periode or run.periode
        run.post_date    = body.post_date or run.post_date
        run.bukrs        = body.bukrs or run.bukrs
        run.fis_period   = body.fis_period or run.fis_period
        run.fisc_year    = body.fisc_year or run.fisc_year
        run.ref_doc      = body.ref_doc or run.ref_doc
        run.header_txt   = body.header_txt or run.header_txt
        run.sap_system   = body.sap_system or run.sap_system
        run.total_amount = total
        run.row_count    = len(lines_data)
        run.status       = _uw_status(lines_data)
        run.lines_json   = _json.dumps(lines_data, ensure_ascii=False)
        db.commit()
        db.refresh(run)
        return {"id": run.id, "total_amount": run.total_amount,
                "row_count": run.row_count, "status": run.status}

@app.get("/ust-firmenwagen", tags=["USt-Firmenwagen"])
def uw_list(limit: int = 50):
    with SessionLocal() as db:
        runs = db.execute(
            text("SELECT * FROM ust_firmenwagen_runs ORDER BY id DESC LIMIT :l"),
            {"l": limit}
        ).mappings().all()
        return [dict(r) for r in runs]

@app.get("/ust-firmenwagen/{run_id}", tags=["USt-Firmenwagen"])
def uw_get(run_id: int):
    with SessionLocal() as db:
        run = db.get(UstFirmenwagenRun, run_id)
        if not run:
            raise HTTPException(status_code=404, detail="Run not found")
        import json as _json
        result = {
            "id": run.id, "periode": run.periode, "post_date": run.post_date,
            "bukrs": run.bukrs, "fis_period": run.fis_period, "fisc_year": run.fisc_year,
            "ref_doc": run.ref_doc, "header_txt": run.header_txt, "sap_system": run.sap_system,
            "total_amount": run.total_amount, "row_count": run.row_count,
            "status": run.status, "created_by": run.created_by, "created_at": run.created_at,
            "lines": _json.loads(run.lines_json or "[]"),
        }
        return result

@app.delete("/ust-firmenwagen/{run_id}", tags=["USt-Firmenwagen"])
def uw_delete(run_id: int):
    with SessionLocal() as db:
        run = db.get(UstFirmenwagenRun, run_id)
        if not run:
            raise HTTPException(status_code=404, detail="Run not found")
        db.delete(run)
        db.commit()
    return Response(status_code=204)


# ═══════════════════════════════════════════════════════════════════════════════
# Management-Service Eingangsrechnungen
# ═══════════════════════════════════════════════════════════════════════════════

class MgmtInvoiceRun(Base):
    __tablename__ = "mgmt_invoice_runs"
    id          : Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    periode     : Mapped[str] = mapped_column(String(8),   default="")   # YYYY-MM
    doc_date    : Mapped[str] = mapped_column(String(10),  default="")
    pstng_date  : Mapped[str] = mapped_column(String(10),  default="")
    bukrs       : Mapped[str] = mapped_column(String(8),   default="")   # Buchungskreis
    sap_transaction : Mapped[str] = mapped_column(String(10),  default="")   # FB01 / MIRO
    ref_doc_no  : Mapped[str] = mapped_column(String(64),  default="")
    header_txt  : Mapped[str] = mapped_column(String(128), default="")
    sap_system  : Mapped[str] = mapped_column(String(16),  default="SEQ")
    vendor      : Mapped[str] = mapped_column(String(20),  default="L372961")
    tax_code    : Mapped[str] = mapped_column(String(4),   default="")
    business_place: Mapped[str] = mapped_column(String(10), default="")
    gross_amount: Mapped[float] = mapped_column(Float,     default=0.0)
    status      : Mapped[str] = mapped_column(String(20),  default="open")   # open/booked/error
    belnr       : Mapped[str] = mapped_column(String(20),  default="")       # SAP Belegnummer
    sap_msg     : Mapped[str] = mapped_column(Text,        default="")
    lines_json  : Mapped[str] = mapped_column(Text,        default="[]")
    created_by  : Mapped[str] = mapped_column(String(128), default="")
    created_at  : Mapped[str] = mapped_column(String(32),  default="")
    booked_at   : Mapped[str] = mapped_column(String(32),  default="")

with engine.connect() as _conn:
    _conn.execute(text("""
        CREATE TABLE IF NOT EXISTS mgmt_invoice_runs (
            id            INTEGER PRIMARY KEY AUTOINCREMENT,
            periode       TEXT NOT NULL DEFAULT '',
            doc_date      TEXT NOT NULL DEFAULT '',
            pstng_date    TEXT NOT NULL DEFAULT '',
            bukrs         TEXT NOT NULL DEFAULT '',
            sap_transaction TEXT NOT NULL DEFAULT '',
            ref_doc_no    TEXT NOT NULL DEFAULT '',
            header_txt    TEXT NOT NULL DEFAULT '',
            sap_system    TEXT NOT NULL DEFAULT 'SEQ',
            vendor        TEXT NOT NULL DEFAULT 'L372961',
            tax_code      TEXT NOT NULL DEFAULT '',
            business_place TEXT NOT NULL DEFAULT '',
            gross_amount  REAL NOT NULL DEFAULT 0.0,
            status        TEXT NOT NULL DEFAULT 'open',
            belnr         TEXT NOT NULL DEFAULT '',
            sap_msg       TEXT NOT NULL DEFAULT '',
            lines_json    TEXT NOT NULL DEFAULT '[]',
            created_by    TEXT NOT NULL DEFAULT '',
            created_at    TEXT NOT NULL DEFAULT '',
            booked_at     TEXT NOT NULL DEFAULT ''
        )
    """))
    _conn.commit()

class MgmtInvoiceIn(BaseModel):
    periode      : str   = ""
    doc_date     : str   = ""
    pstng_date   : str   = ""
    bukrs        : str   = ""
    sap_transaction : str   = "FB01"
    ref_doc_no   : str   = ""
    header_txt   : str   = ""
    sap_system   : str   = "SEQ"
    vendor       : str   = "L372961"
    tax_code     : str   = ""
    business_place: str  = ""
    gross_amount : float = 0.0
    status       : str   = "open"
    belnr        : str   = ""
    sap_msg      : str   = ""
    lines        : list  = []
    created_by   : str   = ""

@app.get("/mgmt-invoice", tags=["Management Invoice"])
def mi_list(periode: str = "", limit: int = 100):
    with SessionLocal() as db:
        q = "SELECT * FROM mgmt_invoice_runs"
        params: dict = {}
        if periode:
            q += " WHERE periode = :p"
            params["p"] = periode
        q += " ORDER BY id DESC LIMIT :l"
        params["l"] = limit
        rows = db.execute(text(q), params).mappings().all()
        return [dict(r) for r in rows]

@app.post("/mgmt-invoice", tags=["Management Invoice"])
def mi_create(body: MgmtInvoiceIn):
    import json as _json
    now = datetime.utcnow().isoformat()
    with SessionLocal() as db:
        run = MgmtInvoiceRun(
            periode=body.periode, doc_date=body.doc_date, pstng_date=body.pstng_date,
            bukrs=body.bukrs, sap_transaction=body.sap_transaction, ref_doc_no=body.ref_doc_no,
            header_txt=body.header_txt, sap_system=body.sap_system, vendor=body.vendor,
            tax_code=body.tax_code, business_place=body.business_place,
            gross_amount=body.gross_amount, status=body.status,
            belnr=body.belnr, sap_msg=body.sap_msg,
            lines_json=_json.dumps(body.lines, ensure_ascii=False),
            created_by=body.created_by, created_at=now,
        )
        db.add(run); db.commit(); db.refresh(run)
        return {"id": run.id, "status": run.status}

@app.patch("/mgmt-invoice/{run_id}", tags=["Management Invoice"])
def mi_update(run_id: int, body: MgmtInvoiceIn):
    import json as _json
    now = datetime.utcnow().isoformat()
    with SessionLocal() as db:
        run = db.get(MgmtInvoiceRun, run_id)
        if not run:
            raise HTTPException(status_code=404, detail="Run nicht gefunden")
        for field in ("periode", "doc_date", "pstng_date", "bukrs", "sap_transaction",
                      "ref_doc_no", "header_txt", "sap_system", "vendor", "tax_code",
                      "business_place", "gross_amount", "status", "belnr", "sap_msg"):
            val = getattr(body, field, None)
            if val is not None and val != "":
                setattr(run, field, val)
        if body.lines:
            run.lines_json = _json.dumps(body.lines, ensure_ascii=False)
        if body.belnr and not run.booked_at:
            run.booked_at = now
        db.commit(); db.refresh(run)
        return {"id": run.id, "status": run.status, "belnr": run.belnr, "sap_msg": run.sap_msg}

@app.delete("/mgmt-invoice/{run_id}", tags=["Management Invoice"])
def mi_delete(run_id: int):
    with SessionLocal() as db:
        run = db.get(MgmtInvoiceRun, run_id)
        if not run:
            raise HTTPException(status_code=404, detail="Run nicht gefunden")
        db.delete(run); db.commit()
        return {"deleted": run_id}


# ══════════════════════════════════════════════════════════════════════════
# SALES REPORT – CO-PA / SD-Billing
# ══════════════════════════════════════════════════════════════════════════

class SalesRun(Base):
    __tablename__ = "sales_runs"
    id           : Mapped[int]   = mapped_column(Integer, primary_key=True, autoincrement=True)
    label        : Mapped[str]   = mapped_column(String(128), default="")
    date_from    : Mapped[str]   = mapped_column(String(10),  default="")
    date_to      : Mapped[str]   = mapped_column(String(10),  default="")
    comp_codes   : Mapped[str]   = mapped_column(String(256), default="")
    source       : Mapped[str]   = mapped_column(String(16),  default="vbrk")
    row_count    : Mapped[int]   = mapped_column(Integer,     default=0)
    total_revenue: Mapped[float] = mapped_column(Float,       default=0.0)
    currency     : Mapped[str]   = mapped_column(String(8),   default="EUR")
    sap_system   : Mapped[str]   = mapped_column(String(16),  default="")
    created_by   : Mapped[str]   = mapped_column(String(128), default="")
    created_at   : Mapped[str]   = mapped_column(String(32),  default="")
    rows_json    : Mapped[str]   = mapped_column(Text,        default="[]")
    meta_json    : Mapped[str]   = mapped_column(Text,        default="{}")


with engine.connect() as _conn:
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS sales_runs ("
        "id            INTEGER PRIMARY KEY AUTOINCREMENT,"
        "label         TEXT NOT NULL DEFAULT '',"
        "date_from     TEXT NOT NULL DEFAULT '',"
        "date_to       TEXT NOT NULL DEFAULT '',"
        "comp_codes    TEXT NOT NULL DEFAULT '',"
        "source        TEXT NOT NULL DEFAULT 'vbrk',"
        "row_count     INTEGER NOT NULL DEFAULT 0,"
        "total_revenue REAL    NOT NULL DEFAULT 0.0,"
        "currency      TEXT NOT NULL DEFAULT 'EUR',"
        "sap_system    TEXT NOT NULL DEFAULT '',"
        "created_by    TEXT NOT NULL DEFAULT '',"
        "created_at    TEXT NOT NULL DEFAULT '',"
        "rows_json     TEXT NOT NULL DEFAULT '[]',"
        "meta_json     TEXT NOT NULL DEFAULT '{}'"
        ")"
    ))
    _conn.commit()


class SalesImportIn(BaseModel):
    comp_codes        : str         = ""
    date_from         : str         = ""
    date_to           : str         = ""
    source            : str         = "vbrk"
    operating_concern : str         = "0001"
    customer_filter   : str         = ""
    material_filter   : str         = ""
    maxrows           : int         = 5000
    sap_auth          : dict | None = None


class SalesSaveIn(BaseModel):
    label      : str  = ""
    date_from  : str  = ""
    date_to    : str  = ""
    comp_codes : str  = ""
    source     : str  = "vbrk"
    sap_system : str  = ""
    created_by : str  = ""
    currency   : str  = "EUR"
    rows       : list = []
    meta       : dict = {}


@app.post("/sales/import", tags=["Sales"])
def sales_import(body: SalesImportIn):
    """Startet SAP-Import (VBRK/VBRP oder CO-PA CE4xxxx) via Bridge."""
    payload = {
        "comp_codes":        body.comp_codes,
        "date_from":         body.date_from,
        "date_to":           body.date_to,
        "source":            body.source,
        "operating_concern": body.operating_concern,
        "customer_filter":   body.customer_filter,
        "material_filter":   body.material_filter,
        "maxrows":           body.maxrows,
        "_sap_auth":         body.sap_auth,
    }
    result = _bridge_post("/sales/copa-import", payload, timeout=300)
    if result.get("status") == "error":
        raise HTTPException(502, f"SAP-Import fehlgeschlagen: {result.get('message','?')}")
    return result


class IcKonsolidierungPullIn(BaseModel):
    gjahr       : str         = ""
    period_bis  : str         = ""
    comp_codes  : str         = ""
    maxrows     : int         = 20000
    sap_auth    : dict | None = None


@app.post("/ic-konsolidierung/pull", tags=["Reporting"])
def ic_konsolidierung_pull_route(body: IcKonsolidierungPullIn):
    """
    Automatischer IC-Konsolidierungs-Abgleich (G-240, 2026-11-25, Nutzer-
    Wunsch): zieht die BSEG-Belegzeilen der IC-Konten live per RFC und
    gleicht Loan/AEKO/Working Capital zwischen Buchungskreis und
    Partnergesellschaft ab - ersetzt die bisherige manuelle Excel-Pivot-
    Abstimmung ("Catensys Group IC Reconciliation.XLSX").
    """
    payload = {
        "gjahr":      body.gjahr,
        "period_bis": body.period_bis,
        "comp_codes": body.comp_codes,
        "maxrows":    body.maxrows,
        "_sap_auth":  body.sap_auth,
    }
    result = _bridge_post("/ic-konsolidierung/pull", payload, timeout=300)
    if result.get("status") == "error":
        raise HTTPException(502, f"IC-Konsolidierung fehlgeschlagen: {result.get('message','?')}")
    return result


# ══════════════════════════════════════════════════════════════════════════
# IC-KONSOLIDIERUNG – IMPORT (G-243, 03.12.2026)
# Zieht SAP-Daten via Bridge, speichert Header + Pairs in orchestrator.db
# ══════════════════════════════════════════════════════════════════════════

class IcImportRun(Base):
    __tablename__ = "ic_import_runs"
    id          : Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    label       : Mapped[str] = mapped_column(String(128), default="")
    gjahr       : Mapped[str] = mapped_column(String(4),   default="")
    period_bis  : Mapped[str] = mapped_column(String(2),   default="")
    comp_codes  : Mapped[str] = mapped_column(String(256), default="")
    sap_system  : Mapped[str] = mapped_column(String(16),  default="SEQ")
    row_count   : Mapped[int] = mapped_column(Integer,     default=0)
    pair_count  : Mapped[int] = mapped_column(Integer,     default=0)
    mismatch_cnt: Mapped[int] = mapped_column(Integer,     default=0)
    status      : Mapped[str] = mapped_column(String(16),  default="ok")
    created_by  : Mapped[str] = mapped_column(String(128), default="")
    created_at  : Mapped[str] = mapped_column(String(32),  default="")
    meta_json   : Mapped[str] = mapped_column(Text,        default="{}")


class IcImportLine(Base):
    __tablename__ = "ic_import_lines"
    id          : Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    run_id      : Mapped[int] = mapped_column(Integer, nullable=False)
    category    : Mapped[str] = mapped_column(String(32),  default="")
    bukrs       : Mapped[str] = mapped_column(String(10),  default="")
    partner     : Mapped[str] = mapped_column(String(10),  default="")
    waehrung    : Mapped[str] = mapped_column(String(5),   default="")
    leg1_betrag : Mapped[float] = mapped_column(Float,     default=0.0)
    leg2_betrag : Mapped[float] = mapped_column(Float,     default=0.0)
    differenz   : Mapped[float] = mapped_column(Float,     default=0.0)
    abweichung  : Mapped[int]   = mapped_column(Integer,   default=0)   # 0/1


with engine.connect() as _conn:
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS ic_import_runs ("
        "id           INTEGER PRIMARY KEY AUTOINCREMENT,"
        "label        TEXT NOT NULL DEFAULT '',"
        "gjahr        TEXT NOT NULL DEFAULT '',"
        "period_bis   TEXT NOT NULL DEFAULT '',"
        "comp_codes   TEXT NOT NULL DEFAULT '',"
        "sap_system   TEXT NOT NULL DEFAULT 'SEQ',"
        "row_count    INTEGER NOT NULL DEFAULT 0,"
        "pair_count   INTEGER NOT NULL DEFAULT 0,"
        "mismatch_cnt INTEGER NOT NULL DEFAULT 0,"
        "status       TEXT NOT NULL DEFAULT 'ok',"
        "created_by   TEXT NOT NULL DEFAULT '',"
        "created_at   TEXT NOT NULL DEFAULT '',"
        "meta_json    TEXT NOT NULL DEFAULT '{}'"
        ")"
    ))
    _conn.execute(text(
        "CREATE TABLE IF NOT EXISTS ic_import_lines ("
        "id           INTEGER PRIMARY KEY AUTOINCREMENT,"
        "run_id       INTEGER NOT NULL,"
        "category     TEXT NOT NULL DEFAULT '',"
        "bukrs        TEXT NOT NULL DEFAULT '',"
        "partner      TEXT NOT NULL DEFAULT '',"
        "waehrung     TEXT NOT NULL DEFAULT '',"
        "leg1_betrag  REAL NOT NULL DEFAULT 0.0,"
        "leg2_betrag  REAL NOT NULL DEFAULT 0.0,"
        "differenz    REAL NOT NULL DEFAULT 0.0,"
        "abweichung   INTEGER NOT NULL DEFAULT 0"
        ")"
    ))
    _conn.commit()


class IcImportIn(BaseModel):
    gjahr      : str         = ""
    period_bis : str         = ""
    comp_codes : str         = ""
    label      : str         = ""
    maxrows    : int         = 20000
    sap_auth   : dict | None = None


@app.post("/ic-konsolidierung/import", tags=["Reporting"])
def ic_konsolidierung_import(body: IcImportIn):
    """
    G-243 (03.12.2026): SAP-Daten per RFC ziehen und dauerhaft in
    ic_import_runs / ic_import_lines speichern.
    Gibt die neue Run-ID und Kurzstatistik zurück.
    """
    import json as _json
    payload = {
        "gjahr":      body.gjahr,
        "period_bis": body.period_bis,
        "comp_codes": body.comp_codes,
        "maxrows":    body.maxrows,
        "_sap_auth":  body.sap_auth,
    }
    result = _bridge_post("/ic-konsolidierung/pull", payload, timeout=300)
    if result.get("status") == "error":
        raise HTTPException(502, f"IC-Import fehlgeschlagen: {result.get('message','?')}")

    cats   = result.get("categories") or {}
    meta   = result.get("meta") or {}
    now    = datetime.utcnow().isoformat(timespec="seconds")

    # Pairs zählen
    all_pairs   = [(cat, p) for cat, cdata in cats.items() for p in (cdata.get("pairs") or [])]
    pair_count  = len(all_pairs)
    mismatch_cnt= sum(1 for _, p in all_pairs if p.get("abweichung"))
    row_count   = meta.get("bseg_row_count") or meta.get("row_count") or 0

    label = (body.label or "").strip() or f"IC-Import {body.gjahr}/{body.period_bis}"

    with SessionLocal() as db:
        run = IcImportRun(
            label        = label,
            gjahr        = body.gjahr,
            period_bis   = body.period_bis,
            comp_codes   = body.comp_codes,
            sap_system   = "SEQ",
            row_count    = row_count,
            pair_count   = pair_count,
            mismatch_cnt = mismatch_cnt,
            status       = "ok",
            created_by   = "",
            created_at   = now,
            meta_json    = _json.dumps(meta, ensure_ascii=False),
        )
        db.add(run); db.flush()   # run.id verfügbar

        for cat, p in all_pairs:
            db.add(IcImportLine(
                run_id      = run.id,
                category    = cat,
                bukrs       = p.get("bukrs", ""),
                partner     = p.get("partner", ""),
                waehrung    = p.get("waehrung", ""),
                leg1_betrag = float(p.get("leg1_betrag") or 0),
                leg2_betrag = float(p.get("leg2_betrag") or 0),
                differenz   = float(p.get("differenz") or 0),
                abweichung  = 1 if p.get("abweichung") else 0,
            ))
        db.commit(); db.refresh(run)
        return {
            "id":          run.id,
            "label":       run.label,
            "gjahr":       run.gjahr,
            "period_bis":  run.period_bis,
            "row_count":   run.row_count,
            "pair_count":  run.pair_count,
            "mismatch_cnt":run.mismatch_cnt,
            "created_at":  run.created_at,
            "categories":  cats,   # vollständige Daten für sofortige UI-Anzeige
            "meta":        meta,
        }


@app.get("/ic-konsolidierung/imports", tags=["Reporting"])
def ic_konsolidierung_imports_list():
    """G-243: Liste aller gespeicherten IC-Import-Runs (neueste zuerst)."""
    with SessionLocal() as db:
        rows = db.execute(text(
            "SELECT id,label,gjahr,period_bis,comp_codes,sap_system,"
            "row_count,pair_count,mismatch_cnt,status,created_by,created_at "
            "FROM ic_import_runs ORDER BY created_at DESC LIMIT 200"
        )).fetchall()
        return [dict(r._mapping) for r in rows]


@app.get("/ic-konsolidierung/imports/{run_id}", tags=["Reporting"])
def ic_konsolidierung_import_detail(run_id: int):
    """G-243: Drilldown – alle Pairs eines gespeicherten Imports."""
    with SessionLocal() as db:
        hdr = db.execute(
            text("SELECT * FROM ic_import_runs WHERE id=:id"), {"id": run_id}
        ).fetchone()
        if not hdr:
            raise HTTPException(404, "Import nicht gefunden")
        lines = db.execute(
            text("SELECT * FROM ic_import_lines WHERE run_id=:id ORDER BY category,bukrs"),
            {"id": run_id}
        ).fetchall()
        return {
            "run":   dict(hdr._mapping),
            "lines": [dict(r._mapping) for r in lines],
        }


@app.delete("/ic-konsolidierung/imports/{run_id}", tags=["Reporting"])
def ic_konsolidierung_import_delete(run_id: int):
    """G-244 (03.12.2026): Löschen eines IC-Import-Runs und seiner Pairs."""
    with SessionLocal() as db:
        # Header prüfen
        hdr = db.execute(
            text("SELECT id FROM ic_import_runs WHERE id=:id"), {"id": run_id}
        ).fetchone()
        if not hdr:
            raise HTTPException(404, "Import nicht gefunden")
        # Pairs löschen
        db.execute(text("DELETE FROM ic_import_lines WHERE run_id=:id"), {"id": run_id})
        # Header löschen
        db.execute(text("DELETE FROM ic_import_runs WHERE id=:id"), {"id": run_id})
        db.commit()
        log.info("IC-Import #%d gelöscht (G-244).", run_id)
        return {"status": "deleted", "id": run_id}


# ══════════════════════════════════════════════════════════════════════════
# SUB-LEDGER / GL ABSTIMMUNG  (G-241, 2026-12-04, Nutzer-Wunsch)
# RM11 (RFSSLD00) – Differenz Nebenbuch ↔ Hauptbuch
# GRNI          – Offene WE/RE-Positionen (Goods Received Not Invoiced)
# ══════════════════════════════════════════════════════════════════════════

class SubledgerRM11In(BaseModel):
    bukrs       : str  = "0334"
    recon_type  : str  = "ALL"   # D / K / A / ALL
    key_date    : str  = ""      # ISO-Date YYYY-MM-DD
    currency    : str  = "LC"    # LC / DC / LC2
    diffs_only  : bool = True
    sap_auth    : dict | None = None


class SubledgerGRNIIn(BaseModel):
    bukrs         : str        = "0334"
    key_date      : str        = ""
    po_date_from  : str        = ""    # YYYY-MM-DD, Default: Vorjahr-01-01
    po_date_to    : str        = ""    # YYYY-MM-DD, Default: Stichtag
    lifnr         : str        = ""    # optional Lieferantenfilter
    min_amt       : float      = 0.01
    sap_auth      : dict | None = None


@app.post("/subledger/rm11", tags=["Reporting"])
def subledger_rm11(body: SubledgerRM11In):
    """
    G-241 (2026-12-04): Ruft RFSSLD00 / RM11 über die SAP-Bridge auf und
    gibt den Differenzbericht Nebenbuch ↔ Hauptbuch zurück.
    Rückgabe: { items: [ { art, recon_konto, bezeichnung,
                            nebenbuch, hauptbuch, differenz } ] }
    """
    payload = {
        "bukrs":      body.bukrs,
        "recon_type": body.recon_type,
        "key_date":   body.key_date,
        "currency":   body.currency,
        "diffs_only": body.diffs_only,
        "_sap_auth":  body.sap_auth,
    }
    result = _bridge_post("/subledger/rm11", payload, timeout=300)
    if result.get("status") == "error":
        raise HTTPException(502, f"RM11 fehlgeschlagen: {result.get('message', '?')}")
    return result


@app.post("/subledger/grni", tags=["Reporting"])
def subledger_grni(body: SubledgerGRNIIn):
    """
    G-241 (2026-12-04): Liest offene WE/RE-Positionen (GRNI) aus SAP via Bridge.
    Rückgabe: { items: [ { beleg, datum, lieferant, bestellung, material,
                            menge_we, betrag, alter } ] }
    """
    payload = {
        "bukrs":        body.bukrs,
        "key_date":     body.key_date,
        "po_date_from": body.po_date_from,
        "po_date_to":   body.po_date_to,
        "lifnr":        body.lifnr,
        "min_amt":      body.min_amt,
        "_sap_auth":    body.sap_auth,
    }
    result = _bridge_post("/subledger/grni", payload, timeout=300)
    if result.get("status") == "error":
        raise HTTPException(502, f"GRNI fehlgeschlagen: {result.get('message', '?')}")
    return result


class SubledgerMB5LIn(BaseModel):
    bukrs: str = "0334"
    key_date: str = ""
    diffs_only: bool = False
    sap_auth: dict | None = None


@app.post("/subledger/mb5l", tags=["Reporting"])
def subledger_mb5l(body: SubledgerMB5LIn):
    """
    G-241 MB5L (2026-12-04): Materialbestandswerte (MM) vs. GL-Bestandskonten.
    Spiegelt SAP-Transaktion MB5L (RM07MBST / SAPLKKBL).
    """
    payload = {
        "bukrs":      body.bukrs,
        "key_date":   body.key_date,
        "diffs_only": body.diffs_only,
        "_sap_auth":  body.sap_auth,
    }
    result = _bridge_post("/subledger/mb5l", payload, timeout=180)
    if result.get("status") == "error":
        raise HTTPException(502, f"MB5L fehlgeschlagen: {result.get('message', '?')}")
    return result


@app.post("/sales/runs", tags=["Sales"])
def sales_save(body: SalesSaveIn):
    import json as _json
    now   = datetime.utcnow().isoformat(timespec="seconds")
    total = sum(float(r.get("revenue", 0) or 0) for r in body.rows)
    with SessionLocal() as db:
        run = SalesRun(
            label         = body.label or f"Sales {body.date_from}–{body.date_to}",
            date_from     = body.date_from,
            date_to       = body.date_to,
            comp_codes    = body.comp_codes,
            source        = body.source,
            row_count     = len(body.rows),
            total_revenue = round(total, 2),
            currency      = body.currency or "EUR",
            sap_system    = body.sap_system,
            created_by    = body.created_by,
            created_at    = now,
            rows_json     = _json.dumps(body.rows, ensure_ascii=False),
            meta_json     = _json.dumps(body.meta, ensure_ascii=False),
        )
        db.add(run); db.commit(); db.refresh(run)
        return {"id": run.id, "row_count": run.row_count,
                "total_revenue": run.total_revenue, "created_at": now}


@app.get("/sales/runs", tags=["Sales"])
def sales_list():
    with SessionLocal() as db:
        rows = db.execute(text(
            "SELECT id,label,date_from,date_to,comp_codes,source,"
            "row_count,total_revenue,currency,sap_system,created_by,created_at "
            "FROM sales_runs ORDER BY created_at DESC"
        )).fetchall()
        return [dict(r._mapping) for r in rows]


@app.get("/sales/runs/{run_id}", tags=["Sales"])
def sales_get(run_id: int):
    import json as _json
    with SessionLocal() as db:
        row = db.execute(
            text("SELECT * FROM sales_runs WHERE id=:id"), {"id": run_id}
        ).fetchone()
        if not row:
            raise HTTPException(404, "Sales-Run nicht gefunden")
        d = dict(row._mapping)
        d["rows"] = _json.loads(d.pop("rows_json", "[]"))
        d["meta"] = _json.loads(d.pop("meta_json", "{}"))
        return d


@app.get("/sales/runs/{run_id}/report", tags=["Sales"])
def sales_report_filtered(
    run_id: int,
    bukrs:  str = "",
    kunnr:  str = "",
    matnr:  str = "",
    period: str = "",
):
    import json as _json
    with SessionLocal() as db:
        row = db.execute(
            text("SELECT rows_json,meta_json FROM sales_runs WHERE id=:id"),
            {"id": run_id}
        ).fetchone()
        if not row:
            raise HTTPException(404, "Sales-Run nicht gefunden")
        rows = _json.loads(row.rows_json or "[]")
        meta = _json.loads(row.meta_json or "{}")
    if bukrs:
        rows = [r for r in rows if r.get("bukrs","").startswith(bukrs)]
    if kunnr:
        rows = [r for r in rows if r.get("kunnr","").startswith(kunnr)]
    if matnr:
        rows = [r for r in rows if r.get("matnr","").startswith(matnr)]
    if period:
        rows = [r for r in rows if str(r.get("period",""))==period
                                or str(r.get("gjahr",""))==period]
    total_rev = sum(float(r.get("revenue",0) or 0) for r in rows)
    return {"rows": rows, "meta": meta,
            "filtered_count": len(rows), "filtered_total": round(total_rev,2)}


@app.delete("/sales/runs/{run_id}", tags=["Sales"])
def sales_delete(run_id: int):
    with SessionLocal() as db:
        result = db.execute(
            text("DELETE FROM sales_runs WHERE id=:id"), {"id": run_id}
        )
        db.commit()
        if result.rowcount == 0:
            raise HTTPException(404, "Sales-Run nicht gefunden")
        return {"deleted": run_id}


# ---------------------------------------------------------------------------
# Budget Endpoints
# ---------------------------------------------------------------------------

def _get_budget_engine():
    import importlib.util, sys as _sys
    _worker_dir = _pathlib.Path(__file__).parent.parent / "worker"
    _spec = importlib.util.spec_from_file_location(
        "budget_engine", _worker_dir / "budget_engine.py"
    )
    if _spec is None:
        raise HTTPException(503, "budget_engine.py nicht gefunden")
    mod = importlib.util.module_from_spec(_spec)
    _sys.modules["budget_engine"] = mod
    _spec.loader.exec_module(mod)
    return mod


def _get_budget_reports():
    import importlib.util, sys as _sys
    _worker_dir = _pathlib.Path(__file__).parent.parent / "worker"
    _spec = importlib.util.spec_from_file_location(
        "budget_reports", _worker_dir / "budget_reports.py"
    )
    if _spec is None:
        raise HTTPException(503, "budget_reports.py nicht gefunden")
    mod = importlib.util.module_from_spec(_spec)
    _sys.modules["budget_reports"] = mod
    _spec.loader.exec_module(mod)
    return mod


@app.get("/budget/summary", tags=["Budget"])
def budget_summary():
    """Lade Budget-KPIs aus den Input-Daten (Sales, Material, FX)."""
    try:
        eng = _get_budget_engine()
        return eng.get_budget_summary()
    except Exception as exc:
        raise HTTPException(500, str(exc))


@app.post("/budget/lucanet-databook", tags=["Budget"])
def budget_lucanet_databook():
    """Erzeuge LucaNet DataBook Excel (Download)."""
    from fastapi.responses import Response
    try:
        eng = _get_budget_engine()
        xls_bytes = eng.generate_lucanet_databook()
        return Response(
            content=xls_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": "attachment; filename=lucanet_databook.xlsx"},
        )
    except Exception as exc:
        raise HTTPException(500, str(exc))


@app.post("/budget/lucanet-upload", tags=["Budget"])
def budget_lucanet_upload():
    """Lade Budget-Daten direkt zu LucaNet hoch."""
    try:
        eng = _get_budget_engine()
        result = eng.lucanet_upload()
        return result
    except Exception as exc:
        raise HTTPException(500, str(exc))


@app.get("/budget/reports", tags=["Budget"])
def budget_reports():
    """
    Lese LucaNet-Report-Dateien (GuV, Bilanz, Cashflow) für 2026/2027/2028
    und gib strukturierte Finanzdaten zurück.
    """
    try:
        rep = _get_budget_reports()
        return rep.get_reports()
    except Exception as exc:
        raise HTTPException(500, str(exc))


def _get_material_price_analysis():
    import importlib.util, sys as _sys
    _worker_dir = _pathlib.Path(__file__).parent.parent / "worker"
    _spec = importlib.util.spec_from_file_location(
        "material_price_analysis", _worker_dir / "material_price_analysis.py"
    )
    if _spec is None:
        raise HTTPException(503, "material_price_analysis.py nicht gefunden")
    mod = importlib.util.module_from_spec(_spec)
    _sys.modules["material_price_analysis"] = mod
    _spec.loader.exec_module(mod)
    return mod


@app.get("/budget/material-analysis", tags=["Budget"])
def budget_material_analysis():
    """
    Materialpreisanalyse: Budget (FC 6+6) vs Ist (COPA/VBRK) je Material × Entität.
    Budget-Quelle: Sales Master Excel. Ist-Quelle: neuester sales_run in DB.
    """
    try:
        mod = _get_material_price_analysis()
        return mod.get_material_price_analysis()
    except Exception as exc:
        raise HTTPException(500, str(exc))


def _get_ist_vs_budget():
    import importlib.util, sys as _sys
    _worker_dir = _pathlib.Path(__file__).parent.parent / "worker"
    _spec = importlib.util.spec_from_file_location(
        "ist_vs_budget", _worker_dir / "ist_vs_budget.py"
    )
    if _spec is None:
        raise HTTPException(503, "ist_vs_budget.py nicht gefunden")
    mod = importlib.util.module_from_spec(_spec)
    _sys.modules["ist_vs_budget"] = mod
    _spec.loader.exec_module(mod)
    return mod


@app.get("/budget/ist-vs-budget", tags=["Budget"])
def budget_ist_vs_budget():
    """
    Ist (FC 6+6) vs Budget Vergleich je Gesellschaft und Monat.
    Liest Entity-Fcst-Review-Dateien + Sales Master.
    FC 6+6 = H1 2026 Ist + H2 2026 Forecast.
    """
    try:
        mod = _get_ist_vs_budget()
        return mod.get_ist_vs_budget()
    except Exception as exc:
        raise HTTPException(500, str(exc))


# ═══════════════════════════════════════════════════════════════════════════════
# BUDGET — FC 6+6 2026
# ═══════════════════════════════════════════════════════════════════════════════

def _get_budget_engine():
    """Lazy-Import von budget_engine aus dem worker-Verzeichnis."""
    import importlib.util, sys as _sys
    _worker_dir = _pathlib.Path(__file__).parent.parent / "worker"
    _spec = importlib.util.spec_from_file_location(
        "budget_engine", _worker_dir / "budget_engine.py"
    )
    if _spec is None:
        raise HTTPException(503, "budget_engine.py nicht gefunden")
    mod = importlib.util.module_from_spec(_spec)
    _sys.modules.setdefault("budget_engine", mod)
    _spec.loader.exec_module(mod)
    return mod


@app.get("/budget/summary", tags=["Budget"])
def budget_summary():
    """
    Lädt alle Budget-Quelldateien aus data/ und gibt aggregierte KPIs zurück.
    Cached wird nicht — jeder Aufruf liest die aktuellen Dateien.
    """
    try:
        eng = _get_budget_engine()
        result = eng.get_budget_summary()
        return result
    except Exception as exc:
        log.error("budget_summary Fehler: %s", exc, exc_info=True)
        raise HTTPException(500, str(exc))


@app.post("/budget/lucanet-databook", tags=["Budget"])
def budget_lucanet_databook():
    """
    Generiert das LucaNet DataBook Excel (5 Blätter) und gibt es als Download zurück.
    """
    try:
        eng = _get_budget_engine()
        # Daten laden
        fx    = eng.load_fx_rates()
        sales = eng.load_sales_data(fx)
        mat   = eng.load_material_cost(fx)
        if "error" in sales:
            raise HTTPException(422, sales["error"])
        datenebene = os.getenv("LUCANET_DATENEBENE", "2026 FC 6+6")
        xlsx_bytes = eng.generate_lucanet_databook(sales, mat, datenebene)
        filename = f"LucaNet_DataBook_{datenebene.replace(' ','_')}.xlsx"
        return Response(
            content=xlsx_bytes,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f'attachment; filename="{filename}"'},
        )
    except HTTPException:
        raise
    except Exception as exc:
        log.error("budget_lucanet_databook Fehler: %s", exc, exc_info=True)
        raise HTTPException(500, str(exc))


@app.post("/budget/lucanet-upload", tags=["Budget"])
def budget_lucanet_upload():
    """
    Generiert das DataBook und lädt es direkt in LucaNet hoch.
    Gibt {ok, message, detail} zurück.
    """
    try:
        eng = _get_budget_engine()
        fx    = eng.load_fx_rates()
        sales = eng.load_sales_data(fx)
        mat   = eng.load_material_cost(fx)
        if "error" in sales:
            raise HTTPException(422, sales["error"])
        datenebene = os.getenv("LUCANET_DATENEBENE", "2026 FC 6+6")
        xlsx_bytes = eng.generate_lucanet_databook(sales, mat, datenebene)
        filename   = f"LucaNet_DataBook_{datenebene.replace(' ','_')}.xlsx"
        result = eng.lucanet_upload(xlsx_bytes, filename)
        return result
    except HTTPException:
        raise
    except Exception as exc:
        log.error("budget_lucanet_upload Fehler: %s", exc, exc_info=True)
        raise HTTPException(500, str(exc))


# ══════════════════════════════════════════════════════════════════════════
# BRIDGE PROXY – leitet /bridge/run intern an die Bridge (localhost:8765) weiter
# Wird benötigt, wenn der Browser die Bridge (Port 8765) nicht direkt erreicht.
# ══════════════════════════════════════════════════════════════════════════

@app.post("/bridge/run", tags=["Bridge-Proxy"])
def bridge_proxy_run(body: dict):
    """Proxy: nimmt einen /run-Body entgegen und leitet ihn an die Bridge weiter."""
    result = _bridge_post("/run", body, timeout=120)
    from fastapi.responses import JSONResponse
    status_code = 502 if result.get("status") == "error" else 200
    return JSONResponse(content=result, status_code=status_code)


# ══════════════════════════════════════════════════════════════════════════
# IFRS16 – Leasingverträge & Buchungen
# ══════════════════════════════════════════════════════════════════════════

class Ifrs16Contract(Base):
    __tablename__ = "ifrs16_contracts"
    id                   : Mapped[int]   = mapped_column(Integer, primary_key=True, autoincrement=True)
    name                 : Mapped[str]   = mapped_column(String(256), default="")
    entity               : Mapped[str]   = mapped_column(String(16),  default="")
    country              : Mapped[str]   = mapped_column(String(64),  default="Germany")
    asset_type           : Mapped[str]   = mapped_column(String(8),   default="OTHER")
    lease_start          : Mapped[str]   = mapped_column(String(10),  default="")
    fixed_periods        : Mapped[int]   = mapped_column(Integer,     default=36)
    monthly_payment      : Mapped[float] = mapped_column(Float,       default=0.0)
    non_lease_component  : Mapped[float] = mapped_column(Float,       default=0.0)
    annual_rate          : Mapped[float] = mapped_column(Float,       default=0.072)
    currency             : Mapped[str]   = mapped_column(String(8),   default="EUR")
    sap_asset_no         : Mapped[str]   = mapped_column(String(32),  default="")
    sap_asset_subnumber  : Mapped[str]   = mapped_column(String(8),   default="0")
    residual_value       : Mapped[float] = mapped_column(Float,       default=0.0)
    purchase_option      : Mapped[str]   = mapped_column(String(4),   default="no")
    purchase_option_price: Mapped[float] = mapped_column(Float,       default=0.0)
    initial_pv           : Mapped[float] = mapped_column(Float,       default=0.0)
    rou_asset            : Mapped[float] = mapped_column(Float,       default=0.0)
    gl_interest_expense  : Mapped[str]   = mapped_column(String(16),  default="756000")
    gl_lease_liability   : Mapped[str]   = mapped_column(String(16),  default="489001")
    gl_rou_asset         : Mapped[str]   = mapped_column(String(16),  default="")
    gl_repayment         : Mapped[str]   = mapped_column(String(16),  default="")
    cost_center          : Mapped[str]   = mapped_column(String(32),  default="")
    status               : Mapped[str]   = mapped_column(String(16),  default="active")
    notes                : Mapped[str]   = mapped_column(Text,        default="")
    # G-268 (2026-12-01): Mieterhoehungen als JSON-Liste [{"date":"YYYY-MM-DD","payment":1234.56,"pct":3.0}]
    rent_escalations     : Mapped[str]   = mapped_column(Text,        default="")
    # G-270 (2026-12-01): mietfreie Monate ab Vertragsbeginn (Zahlung = 0)
    rent_free_months     : Mapped[int]   = mapped_column(Integer,     default=0)
    # G-275 (2026-12-01): abweichende (pauschale) erste Rate; 0 = keine Abweichung
    first_payment        : Mapped[float] = mapped_column(Float,       default=0.0)
    # G-276 (2026-12-01): Zahlungszeitpunkt 0 = Monatsende (nachschuessig), 1 = Monatsanfang (vorschuessig)
    payment_in_advance   : Mapped[int]   = mapped_column(Integer,     default=0)
    created_at           : Mapped[str]   = mapped_column(String(32),  default="")
    updated_at           : Mapped[str]   = mapped_column(String(32),  default="")


class Ifrs16Posting(Base):
    __tablename__ = "ifrs16_postings"
    id          : Mapped[int]   = mapped_column(Integer, primary_key=True, autoincrement=True)
    contract_id : Mapped[int]   = mapped_column(Integer, default=0)
    period      : Mapped[int]   = mapped_column(Integer, default=0)
    period_date : Mapped[str]   = mapped_column(String(10), default="")
    posting_type: Mapped[str]   = mapped_column(String(16), default="interest")
    amount      : Mapped[float] = mapped_column(Float,      default=0.0)
    sap_belnr   : Mapped[str]   = mapped_column(String(20), default="")
    sap_bukrs   : Mapped[str]   = mapped_column(String(8),  default="")
    status      : Mapped[str]   = mapped_column(String(16), default="open")
    booked_at   : Mapped[str]   = mapped_column(String(32), default="")
    sap_msg     : Mapped[str]   = mapped_column(Text,       default="")
    created_at  : Mapped[str]   = mapped_column(String(32), default="")


class Ifrs16EntityConfig(Base):
    """Aktiv/Inaktiv-Schalter je Buchungskreis (G-12, 2026-10-07): solange ein
    Buchungskreis hier auf active=False steht, lehnt _sapPost() im Frontend jede
    SAP-Buchung fuer Vertraege dieses Buchungskreises sofort ab (kein Bridge-Call).
    Gedacht fuer Buchungskreise mit bekannt unvollstaendigen GL-Stammdaten
    (z.B. 0436-0439 ohne gepflegte gl_interest_expense/gl_lease_liability), die
    erst nach Korrektur der Kontendaten wieder freigeschaltet werden sollen."""
    __tablename__ = "ifrs16_entity_config"
    entity     : Mapped[str]  = mapped_column(String(16), primary_key=True)
    active     : Mapped[bool] = mapped_column(Boolean, default=True)
    updated_at : Mapped[str]  = mapped_column(String(32), default="")


# Migration: Tabellen anlegen (CREATE TABLE IF NOT EXISTS — sicher bei Mehrfachstart)
with engine.connect() as _conn:
    _conn.execute(text("""
        CREATE TABLE IF NOT EXISTS ifrs16_contracts (
            id                   INTEGER PRIMARY KEY AUTOINCREMENT,
            name                 TEXT    NOT NULL,
            entity               TEXT    NOT NULL DEFAULT '',
            country              TEXT    NOT NULL DEFAULT 'Germany',
            asset_type           TEXT    NOT NULL DEFAULT 'OTHER',
            lease_start          TEXT    NOT NULL DEFAULT '',
            fixed_periods        INTEGER NOT NULL DEFAULT 36,
            monthly_payment      REAL    NOT NULL DEFAULT 0,
            non_lease_component  REAL    NOT NULL DEFAULT 0,
            annual_rate          REAL    NOT NULL DEFAULT 0.072,
            currency             TEXT    NOT NULL DEFAULT 'EUR',
            sap_asset_no         TEXT    NOT NULL DEFAULT '',
            sap_asset_subnumber  TEXT    NOT NULL DEFAULT '0',
            residual_value       REAL    NOT NULL DEFAULT 0,
            purchase_option      TEXT    NOT NULL DEFAULT 'no',
            purchase_option_price REAL   NOT NULL DEFAULT 0,
            initial_pv           REAL    NOT NULL DEFAULT 0,
            rou_asset            REAL    NOT NULL DEFAULT 0,
            gl_interest_expense  TEXT    NOT NULL DEFAULT '756000',
            gl_lease_liability   TEXT    NOT NULL DEFAULT '489001',
            gl_rou_asset         TEXT    NOT NULL DEFAULT '',
            gl_repayment         TEXT    NOT NULL DEFAULT '',
            cost_center          TEXT    NOT NULL DEFAULT '',
            status               TEXT    NOT NULL DEFAULT 'active',
            notes                TEXT    NOT NULL DEFAULT '',
            created_at           TEXT,
            updated_at           TEXT
        )
    """))
    _conn.execute(text("""
        CREATE TABLE IF NOT EXISTS ifrs16_postings (
            id           INTEGER PRIMARY KEY AUTOINCREMENT,
            contract_id  INTEGER NOT NULL DEFAULT 0,
            period       INTEGER NOT NULL DEFAULT 0,
            period_date  TEXT    NOT NULL DEFAULT '',
            posting_type TEXT    NOT NULL DEFAULT 'interest',
            amount       REAL    NOT NULL DEFAULT 0,
            sap_belnr    TEXT    NOT NULL DEFAULT '',
            sap_bukrs    TEXT    NOT NULL DEFAULT '',
            status       TEXT    NOT NULL DEFAULT 'open',
            booked_at    TEXT,
            sap_msg      TEXT    NOT NULL DEFAULT '',
            created_at   TEXT
        )
    """))
    _conn.execute(text("""
        CREATE TABLE IF NOT EXISTS ifrs16_entity_config (
            entity     TEXT PRIMARY KEY,
            active     INTEGER NOT NULL DEFAULT 1,
            updated_at TEXT
        )
    """))
    # G-12 (2026-10-07): Einmalige Seed-Werte nach Nutzerentscheidung — 0435 (Default-
    # Buchungskreis) und 0440 (USA, GL-Stammdaten bereits korrekt) bleiben aktiv; die
    # uebrigen Buchungskreise mit unvollstaendigen GL-Stammdaten (0436-0439) werden bis
    # auf Weiteres deaktiviert. INSERT OR IGNORE -> ueberschreibt NIE einen spaeteren,
    # manuellen Toggle ueber PATCH /ifrs16/entities/{entity} bei einem Neustart.
    _conn.execute(text("""
        INSERT OR IGNORE INTO ifrs16_entity_config (entity, active, updated_at) VALUES
            ('0435', 1, :ts), ('0440', 1, :ts),
            ('0436', 0, :ts), ('0437', 0, :ts), ('0438', 0, :ts), ('0439', 0, :ts)
    """), {"ts": datetime.utcnow().isoformat()})
    # G-268 (2026-12-01): Spalte fuer Mieterhoehungen (Index/Staffel) nachruesten.
    _ifrs_cols = [r[1] for r in _conn.execute(text("PRAGMA table_info(ifrs16_contracts)")).fetchall()]
    if "rent_escalations" not in _ifrs_cols:
        _conn.execute(text("ALTER TABLE ifrs16_contracts ADD COLUMN rent_escalations TEXT NOT NULL DEFAULT ''"))
    if "rent_free_months" not in _ifrs_cols:   # G-270
        _conn.execute(text("ALTER TABLE ifrs16_contracts ADD COLUMN rent_free_months INTEGER NOT NULL DEFAULT 0"))
    if "first_payment" not in _ifrs_cols:   # G-275
        _conn.execute(text("ALTER TABLE ifrs16_contracts ADD COLUMN first_payment REAL NOT NULL DEFAULT 0"))
    if "payment_in_advance" not in _ifrs_cols:   # G-276
        _conn.execute(text("ALTER TABLE ifrs16_contracts ADD COLUMN payment_in_advance INTEGER NOT NULL DEFAULT 0"))
    _conn.commit()

# ── Pydantic ──────────────────────────────────────────────────────────────

class Ifrs16ContractIn(BaseModel):
    name:                str
    entity:              str
    country:             str  = "Germany"
    asset_type:          str  = "OTHER"
    lease_start:         str
    fixed_periods:       int
    monthly_payment:     float
    non_lease_component: float = 0.0
    annual_rate:         float
    currency:            str  = "EUR"
    sap_asset_no:        str  = ""
    sap_asset_subnumber: str  = "0"
    residual_value:      float = 0.0
    purchase_option:     str  = "no"
    purchase_option_price: float = 0.0
    initial_pv:          float = 0.0
    rou_asset:           float = 0.0
    gl_interest_expense: str  = "756000"
    gl_lease_liability:  str  = "489001"
    gl_rou_asset:        str  = ""
    gl_repayment:        str  = ""
    cost_center:         str  = ""
    status:              str  = "active"
    notes:               str  = ""
    rent_escalations:    str  = ""   # G-268: JSON-Liste der Mieterhoehungen
    rent_free_months:    int  = 0    # G-270: mietfreie Monate ab Beginn
    first_payment:       float = 0.0 # G-275: abweichende erste Rate (0 = keine)
    payment_in_advance:  int  = 0    # G-276: 1 = Zahlung zum Monatsanfang (vorschuessig)

class Ifrs16PostingPatch(BaseModel):
    sap_belnr:  str  = ""
    sap_bukrs:  str  = ""
    status:     str  = "booked"
    sap_msg:    str  = ""

# ── Endpoints ─────────────────────────────────────────────────────────────

@app.get("/ifrs16/contracts", tags=["IFRS16"])
def ifrs16_get_contracts():
    with SessionLocal() as db:
        rows = db.query(Ifrs16Contract).order_by(Ifrs16Contract.id).all()
        return [r.__dict__ for r in rows]

@app.post("/ifrs16/contracts", tags=["IFRS16"])
def ifrs16_create_contract(body: Ifrs16ContractIn):
    with SessionLocal() as db:
        row = Ifrs16Contract(**body.dict())
        db.add(row)
        db.commit()
        db.refresh(row)
        return row.__dict__

@app.get("/ifrs16/contracts/{cid}", tags=["IFRS16"])
def ifrs16_get_contract(cid: int):
    with SessionLocal() as db:
        row = db.query(Ifrs16Contract).filter(Ifrs16Contract.id == cid).first()
        if not row:
            raise HTTPException(404, "Vertrag nicht gefunden")
        return row.__dict__

@app.patch("/ifrs16/contracts/{cid}", tags=["IFRS16"])
def ifrs16_patch_contract(cid: int, body: dict):
    with SessionLocal() as db:
        row = db.query(Ifrs16Contract).filter(Ifrs16Contract.id == cid).first()
        if not row:
            raise HTTPException(404, "Vertrag nicht gefunden")
        for k, v in body.items():
            if hasattr(row, k):
                setattr(row, k, v)
        row.updated_at = datetime.utcnow().isoformat()
        db.commit()
        db.refresh(row)
        return row.__dict__

@app.delete("/ifrs16/contracts/{cid}", tags=["IFRS16"])
def ifrs16_delete_contract(cid: int):
    with SessionLocal() as db:
        db.query(Ifrs16Posting).filter(Ifrs16Posting.contract_id == cid).delete()
        db.query(Ifrs16Contract).filter(Ifrs16Contract.id == cid).delete()
        db.commit()
    return {"status": "deleted"}

@app.get("/ifrs16/entities", tags=["IFRS16"])
def ifrs16_get_entities():
    """Aktiv/Inaktiv-Status je Buchungskreis (G-12). Liefert einen Eintrag fuer jeden
    Buchungskreis, der aktuell in mind. einem Vertrag vorkommt, PLUS alle explizit in
    ifrs16_entity_config konfigurierten (auch wenn gerade kein Vertrag dazu existiert).
    Ein Buchungskreis ohne eigenen Konfig-Eintrag gilt als aktiv (Default = offen)."""
    with SessionLocal() as db:
        cfg_rows = db.query(Ifrs16EntityConfig).all()
        cfg = {r.entity: bool(r.active) for r in cfg_rows}
        contract_entities = {
            e for (e,) in db.query(Ifrs16Contract.entity).distinct().all() if e
        }
        all_entities = sorted(set(cfg.keys()) | contract_entities)
        return [{"entity": e, "active": cfg.get(e, True)} for e in all_entities]

@app.patch("/ifrs16/entities/{entity}", tags=["IFRS16"])
def ifrs16_set_entity_active(entity: str, body: dict):
    if "active" not in body:
        raise HTTPException(422, "Feld 'active' (bool) erforderlich")
    active = bool(body["active"])
    with SessionLocal() as db:
        row = db.query(Ifrs16EntityConfig).filter(Ifrs16EntityConfig.entity == entity).first()
        if not row:
            row = Ifrs16EntityConfig(entity=entity)
            db.add(row)
        row.active = active
        row.updated_at = datetime.utcnow().isoformat()
        db.commit()
        db.refresh(row)
        return {"entity": row.entity, "active": bool(row.active)}

@app.get("/ifrs16/postings", tags=["IFRS16"])
def ifrs16_get_postings(contract_id: Optional[int] = None):
    with SessionLocal() as db:
        q = db.query(Ifrs16Posting)
        if contract_id:
            q = q.filter(Ifrs16Posting.contract_id == contract_id)
        rows = q.order_by(Ifrs16Posting.contract_id, Ifrs16Posting.period).all()
        return [r.__dict__ for r in rows]

@app.post("/ifrs16/postings", tags=["IFRS16"])
def ifrs16_create_posting(body: dict):
    with SessionLocal() as db:
        row = Ifrs16Posting(**{k: v for k, v in body.items() if hasattr(Ifrs16Posting, k)})
        db.add(row)
        db.commit()
        db.refresh(row)
        return row.__dict__

@app.patch("/ifrs16/postings/{pid}", tags=["IFRS16"])
def ifrs16_patch_posting(pid: int, body: Ifrs16PostingPatch):
    with SessionLocal() as db:
        row = db.query(Ifrs16Posting).filter(Ifrs16Posting.id == pid).first()
        if not row:
            raise HTTPException(404, "Posting nicht gefunden")
        row.sap_belnr = body.sap_belnr
        row.sap_bukrs = body.sap_bukrs
        row.status    = body.status
        row.sap_msg   = body.sap_msg
        row.booked_at = datetime.utcnow().isoformat()
        db.commit()
        db.refresh(row)
        return row.__dict__

@app.delete("/ifrs16/postings/contract/{cid}", tags=["IFRS16"])
def ifrs16_delete_postings_for_contract(cid: int):
    with SessionLocal() as db:
        db.query(Ifrs16Posting).filter(Ifrs16Posting.contract_id == cid).delete()
        db.commit()
    return {"status": "deleted"}


@app.post("/ifrs16/postings/batch-storno", tags=["IFRS16"])
def ifrs16_batch_storno(body: dict):
    """Storniert alle gebuchten IFRS16-Positionen für einen Buchungskreis + GJ
    und setzt den Status auf 'open' zurück, damit sie neu gebucht werden können.

    Body:
      bukrs        : Buchungskreis (z.B. '0435')
      gjahr        : Geschäftsjahr (z.B. '2026')
      posting_type : optional — 'interest' | 'repayment' | leer = alle
      _sap_auth    : SAP-Verbindungsparameter
    """
    bukrs        = str(body.get("bukrs", "")).strip()
    gjahr        = str(body.get("gjahr", "")).strip()
    posting_type = str(body.get("posting_type", "")).strip()
    sap_auth     = body.get("_sap_auth") or {}

    if not bukrs or not gjahr:
        raise HTTPException(400, "bukrs und gjahr sind Pflichtfelder.")

    with SessionLocal() as db:
        q = db.query(Ifrs16Posting).filter(
            Ifrs16Posting.sap_bukrs == bukrs,
            Ifrs16Posting.status    == "booked",
        )
        if posting_type:
            q = q.filter(Ifrs16Posting.posting_type == posting_type)
        postings = q.all()

    if not postings:
        return {"ok": True, "storniert": 0, "fehler": 0,
                "message": "Keine gebuchten Positionen für diese Kriterien gefunden."}

    ok_list:  list[str] = []
    err_list: list[dict] = []

    for p in postings:
        if not p.sap_belnr or not p.sap_belnr.strip():
            err_list.append({"id": p.id, "msg": "Kein SAP-Beleg vorhanden"})
            continue

        # Buchungsdatum: Storno in Originalperiode
        pstng_date = (p.period_date or "").replace("-", "")
        if len(pstng_date) != 8 or not pstng_date.isdigit():
            from datetime import date as _d
            pstng_date = _d.today().strftime("%Y%m%d")

        job = {
            "method":  "BAPI",
            "tcode":   "BAPI_ACC_DOCUMENT_REV",
            "payload": {
                "_sap_auth":  sap_auth,
                "BELNR":      p.sap_belnr.strip().zfill(10),
                "BUKRS":      bukrs,
                "GJAHR":      gjahr,
                "PSTNG_DATE": pstng_date,
            },
        }
        try:
            result = _bridge_post("/run", job, timeout=60)
        except Exception as exc:
            err_list.append({"id": p.id, "belnr": p.sap_belnr, "msg": str(exc)[:200]})
            continue

        # _bridge_post wirft NIE Exceptions — Statusprüfung ist Pflicht!
        if result.get("status") != "ok":
            err_msg = result.get("message") or result.get("msg") or "SAP-Fehler (kein Detail)"
            err_list.append({"id": p.id, "belnr": p.sap_belnr, "msg": err_msg[:300]})
            continue  # DB NICHT zurücksetzen — SAP-Storno ist fehlgeschlagen

        # Erst nach erfolgreichem SAP-Storno die DB zurücksetzen
        ok_list.append(p.sap_belnr)
        storno_doc = str(result.get("result") or result.get("message") or "")
        with SessionLocal() as db:
            row = db.query(Ifrs16Posting).filter(Ifrs16Posting.id == p.id).first()
            if row:
                row.status    = "open"
                row.sap_belnr = ""
                row.sap_msg   = f"Storniert (0L-Fix) — Stornobeleg: {storno_doc}"
                row.booked_at = ""
                db.commit()

    return {
        "ok":       len(err_list) == 0,
        "storniert": len(ok_list),
        "fehler":    len(err_list),
        "storniert_belege": ok_list,
        "fehler_detail":    err_list,
        "message":   (f"{len(ok_list)} Belege storniert und auf 'offen' zurückgesetzt. "
                      f"{len(err_list)} Fehler."),
    }


@app.post("/ifrs16/storno-interface-check", tags=["IFRS16"])
def ifrs16_storno_interface_check(body: dict):
    """Diagnostik: Gibt die tatsächlichen Parameter-Namen von FI_DOCUMENT_REVERSE
    aus dem SAP-System zurück (via RFC_GET_FUNCTION_INTERFACE).
    Body: { _sap_auth: {...} }
    """
    sap_auth = body.get("_sap_auth") or {}
    job = {
        "method":  "BAPI",
        "tcode":   "RFC_GET_FUNCTION_INTERFACE",
        "payload": {
            "_sap_auth": sap_auth,
            "FUNCNAME":  "FI_DOCUMENT_REVERSE",
        },
    }
    result = _bridge_post("/run", job, timeout=30)
    return {
        "status":  result.get("status"),
        "message": result.get("message", ""),
        "result":  result.get("result", ""),
        "raw":     result,
    }


@app.post("/ifrs16/postings/batch-restore-belnr", tags=["IFRS16"])
def ifrs16_batch_restore_belnr(body: dict):
    """Stellt sap_belnr-Werte für Postings wieder her, die irrtümlich zurückgesetzt wurden.
    Nützlich nach fehlerhaftem Batch-Storno, der die DB zurücksetzte ohne SAP zu stornieren.

    Body:
      restores: [ { id: int, sap_belnr: str } ]   — liste der wiederherzustellenden Einträge
      sap_bukrs: str   — Buchungskreis (wird auf alle Einträge angewendet, falls angegeben)
    """
    restores  = body.get("restores") or []
    sap_bukrs = str(body.get("sap_bukrs", "")).strip()

    if not restores:
        raise HTTPException(400, "restores-Liste ist leer oder fehlt.")

    ok_list:  list[dict] = []
    err_list: list[dict] = []

    with SessionLocal() as db:
        for entry in restores:
            pid   = entry.get("id")
            belnr = str(entry.get("sap_belnr", "") or "").strip()
            if not pid or not belnr:
                err_list.append({"id": pid, "msg": "id oder sap_belnr fehlt"})
                continue
            row = db.query(Ifrs16Posting).filter(Ifrs16Posting.id == pid).first()
            if not row:
                err_list.append({"id": pid, "msg": "Posting nicht gefunden"})
                continue
            row.sap_belnr = belnr.zfill(10)
            row.status    = "booked"
            if sap_bukrs:
                row.sap_bukrs = sap_bukrs
            row.sap_msg = f"sap_belnr manuell wiederhergestellt: {belnr}"
            ok_list.append({"id": pid, "sap_belnr": row.sap_belnr})
        db.commit()

    return {
        "ok":          len(err_list) == 0,
        "restored":    len(ok_list),
        "fehler":      len(err_list),
        "restored_list":  ok_list,
        "fehler_detail":  err_list,
        "message":     f"{len(ok_list)} Belege wiederhergestellt. {len(err_list)} Fehler.",
    }


# ══════════════════════════════════════════════════════════════════════════
# IFRS16 — KORREKTURBUCHUNGEN (z. B. FY2025-Nachbuchungen)
# ══════════════════════════════════════════════════════════════════════════

class Ifrs16Correction(Base):
    __tablename__ = "ifrs16_corrections"
    id          : Mapped[int]   = mapped_column(Integer, primary_key=True, autoincrement=True)
    bukrs       : Mapped[str]   = mapped_column(String(8),  default="0435")
    name        : Mapped[str]   = mapped_column(String(64), default="")
    category    : Mapped[str]   = mapped_column(String(32), default="")
    gl_debit    : Mapped[str]   = mapped_column(String(10), default="")
    gl_credit   : Mapped[str]   = mapped_column(String(10), default="")
    amount      : Mapped[float] = mapped_column(Float,      default=0.0)
    currency    : Mapped[str]   = mapped_column(String(4),  default="EUR")
    period_date : Mapped[str]   = mapped_column(String(10), default="")
    header_txt  : Mapped[str]   = mapped_column(String(32), default="")
    cost_center : Mapped[str]   = mapped_column(String(20), default="")
    status      : Mapped[str]   = mapped_column(String(16), default="open")
    sap_belnr   : Mapped[str]   = mapped_column(String(20), default="")
    sap_msg     : Mapped[str]   = mapped_column(Text,       default="")
    created_at  : Mapped[str]   = mapped_column(String(32), default="")


with engine.connect() as _corr_conn:
    _corr_conn.execute(text("""
        CREATE TABLE IF NOT EXISTS ifrs16_corrections (
            id          INTEGER PRIMARY KEY AUTOINCREMENT,
            bukrs       TEXT NOT NULL DEFAULT '0435',
            name        TEXT NOT NULL DEFAULT '',
            category    TEXT NOT NULL DEFAULT '',
            gl_debit    TEXT NOT NULL DEFAULT '',
            gl_credit   TEXT NOT NULL DEFAULT '',
            amount      REAL NOT NULL DEFAULT 0,
            currency    TEXT NOT NULL DEFAULT 'EUR',
            period_date TEXT NOT NULL DEFAULT '',
            header_txt  TEXT NOT NULL DEFAULT '',
            cost_center TEXT NOT NULL DEFAULT '',
            status      TEXT NOT NULL DEFAULT 'open',
            sap_belnr   TEXT NOT NULL DEFAULT '',
            sap_msg     TEXT NOT NULL DEFAULT '',
            created_at  TEXT NOT NULL DEFAULT ''
        )
    """))
    _corr_conn.commit()


class Ifrs16CorrectionIn(BaseModel):
    bukrs:       str   = "0435"
    name:        str   = ""
    category:    str   = ""
    gl_debit:    str
    gl_credit:   str
    amount:      float
    currency:    str   = "EUR"
    period_date: str
    header_txt:  str   = "korr. IFRS16 -FY2025"
    cost_center: str   = ""


class Ifrs16CorrectionPatch(BaseModel):
    status:    Optional[str] = None
    sap_belnr: Optional[str] = None
    sap_msg:   Optional[str] = None


@app.get("/ifrs16/corrections", tags=["IFRS16"])
def corr_list():
    with SessionLocal() as db:
        rows = db.execute(text("SELECT * FROM ifrs16_corrections ORDER BY id")).mappings().all()
    return [dict(r) for r in rows]


@app.post("/ifrs16/corrections", tags=["IFRS16"])
def corr_create(body: Ifrs16CorrectionIn):
    from datetime import datetime as _dt
    with SessionLocal() as db:
        obj = Ifrs16Correction(**body.model_dump(), created_at=_dt.utcnow().isoformat())
        db.add(obj); db.commit(); db.refresh(obj)
    return {"id": obj.id, "status": "created"}


@app.post("/ifrs16/corrections/bulk", tags=["IFRS16"])
def corr_bulk(rows: list[Ifrs16CorrectionIn]):
    from datetime import datetime as _dt
    now = _dt.utcnow().isoformat()
    with SessionLocal() as db:
        for r in rows:
            db.add(Ifrs16Correction(**r.model_dump(), created_at=now))
        db.commit()
    return {"status": "ok", "count": len(rows)}


@app.patch("/ifrs16/corrections/{cid}", tags=["IFRS16"])
def corr_patch(cid: int, body: Ifrs16CorrectionPatch):
    with SessionLocal() as db:
        obj = db.get(Ifrs16Correction, cid)
        if not obj:
            raise HTTPException(status_code=404, detail="not found")
        for k, v in body.model_dump(exclude_none=True).items():
            setattr(obj, k, v)
        db.commit()
    return {"status": "ok"}


@app.delete("/ifrs16/corrections", tags=["IFRS16"])
def corr_delete_all():
    with SessionLocal() as db:
        db.execute(text("DELETE FROM ifrs16_corrections"))
        db.commit()
    return {"status": "deleted"}


# ══════════════════════════════════════════════════════════════════════════
# IFRS16 — SALES-UND-LEASEBACK
# ══════════════════════════════════════════════════════════════════════════

class SlbRun(Base):
    __tablename__ = "slb_runs"
    id          : Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    bukrs       : Mapped[str] = mapped_column(String(8),  default="0435")
    partner     : Mapped[str] = mapped_column(String(8),  default="0334")
    period_date : Mapped[str] = mapped_column(String(10), default="")
    reference   : Mapped[str] = mapped_column(String(32), default="")
    currency    : Mapped[str] = mapped_column(String(4),  default="EUR")
    doc_number  : Mapped[str] = mapped_column(String(32), default="")
    lines_json  : Mapped[str] = mapped_column(Text,       default="[]")
    status      : Mapped[str] = mapped_column(String(16), default="ok")
    created_by  : Mapped[str] = mapped_column(String(64), default="")
    created_at  : Mapped[str] = mapped_column(String(32), default="")


with engine.connect() as _slb_conn:
    _slb_conn.execute(text(
        "CREATE TABLE IF NOT EXISTS slb_runs ("
        "id          INTEGER PRIMARY KEY AUTOINCREMENT,"
        "bukrs       TEXT NOT NULL DEFAULT '0435',"
        "partner     TEXT NOT NULL DEFAULT '0334',"
        "period_date TEXT NOT NULL DEFAULT '',"
        "reference   TEXT NOT NULL DEFAULT '',"
        "currency    TEXT NOT NULL DEFAULT 'EUR',"
        "doc_number  TEXT NOT NULL DEFAULT '',"
        "lines_json  TEXT NOT NULL DEFAULT '[]',"
        "status      TEXT NOT NULL DEFAULT 'ok',"
        "created_by  TEXT NOT NULL DEFAULT '',"
        "created_at  TEXT NOT NULL DEFAULT ''"
        ")"
    ))
    _slb_conn.commit()


@app.get("/ifrs16/slb-runs", tags=["IFRS16"])
def slb_get_runs():
    with SessionLocal() as db:
        rows = db.execute(text("SELECT * FROM slb_runs ORDER BY id DESC")).mappings().all()
        return [dict(r) for r in rows]


@app.post("/ifrs16/slb-book", tags=["IFRS16"])
def slb_book(body: dict):
    """Bucht eine SLB-Korrektur via Bridge und speichert das Ergebnis.

    G-248 (2026-11-26): dry_run durchgereicht - bei einem Testlauf wird NICHTS
    in SAP gebucht (siehe fb01_ifrs16_slb() im Worker) und auch kein Eintrag in
    slb_runs gespeichert, da kein echter Beleg entstanden ist.
    """
    import json as _json_
    sap_auth    = body.get("_sap_auth", {})
    lines       = body.get("lines",       [])
    bukrs       = body.get("bukrs",       "0435")
    partner     = body.get("partner",     "0334")
    period_date = body.get("period_date", "")
    reference   = body.get("reference",   "SLB-CAT-FRANCE")
    currency    = body.get("currency",    "EUR")
    username    = body.get("username",    sap_auth.get("sap_username", ""))
    dry_run     = bool(body.get("dry_run", False))

    bridge_body = {
        "method": "BAPI",
        "tcode":  "FB01_IFRS16_SLB",
        "payload": {
            "_sap_auth":  sap_auth,
            "bukrs":      bukrs,
            "partner":    partner,
            "period_date": period_date,
            "reference":  reference,
            "currency":   currency,
            "lines":      lines,
            "dry_run":    dry_run,
        }
    }
    result = _bridge_post("/run", bridge_body, timeout=120)

    if dry_run or result.get("dry_run"):
        return result

    doc_number = result.get("doc_number") or result.get("belnr") or result.get("BELNR") or ""
    ok         = result.get("ok", False) or result.get("status") in ("ok", "success") or bool(doc_number)
    status     = "ok" if ok else "error"

    now = datetime.now().isoformat(timespec="seconds")
    with SessionLocal() as db:
        db.execute(text(
            "INSERT INTO slb_runs (bukrs,partner,period_date,reference,currency,"
            "doc_number,lines_json,status,created_by,created_at) "
            "VALUES (:b,:p,:pd,:ref,:cur,:doc,:lj,:st,:by,:at)"
        ), {"b": bukrs, "p": partner, "pd": period_date, "ref": reference,
            "cur": currency, "doc": doc_number, "lj": _json_.dumps(lines),
            "st": status, "by": username, "at": now})
        db.commit()

    # G-249 (2026-11-26, Nutzer-Wunsch "mit dem Erledigungsstatus"): MAB Auto-Hook
    # - nach erfolgreicher Buchung den Monat (abgeleitet aus period_date) im
    # gemeinsamen Monatsabschluss-Checklisten-Modul als erledigt markieren,
    # exakt wie bei AFA-Lauf/Reisekosten/Management-Service.
    if status == "ok":
        try:
            _pd = (period_date or "").replace("-", "")
            if len(_pd) == 8:
                _mab_period = f"{_pd[4:6]}/{_pd[0:4]}"
            else:
                _now = datetime.utcnow()
                _mab_period = f"{_now.month:02d}/{_now.year}"
            _mark_monatsabschluss(bukrs, "Sales-und-Leaseback (France)", _mab_period,
                                  "done", username or "system",
                                  f"Auto: SLB-Beleg {doc_number}")
        except Exception as _mab_exc:
            log.warning("MAB-Hook Sales-und-Leaseback fehlgeschlagen: %s", _mab_exc)

    return result


@app.delete("/ifrs16/slb-runs/{rid}", tags=["IFRS16"])
def slb_delete_run(rid: int):
    with SessionLocal() as db:
        db.execute(text("DELETE FROM slb_runs WHERE id=:id"), {"id": rid})
        db.commit()
    return {"status": "deleted"}


# ══════════════════════════════════════════════════════════════════════════
# MONATSABSCHLUSS – Status-Tracking
# ══════════════════════════════════════════════════════════════════════════

class MonatsabschlussStatus(Base):
    __tablename__ = "monatsabschluss_status"
    id         : Mapped[int] = mapped_column(Integer, primary_key=True, autoincrement=True)
    entity     : Mapped[str] = mapped_column(String(16),  default="0435")
    modul      : Mapped[str] = mapped_column(String(128), default="")
    period     : Mapped[str] = mapped_column(String(10),  default="")   # MM/YYYY
    status     : Mapped[str] = mapped_column(String(16),  default="open")  # open|done
    booked_at  : Mapped[str] = mapped_column(String(32),  default="")
    booked_by  : Mapped[str] = mapped_column(String(64),  default="")
    notes      : Mapped[str] = mapped_column(Text,        default="")
    created_at : Mapped[str] = mapped_column(String(32),  default="")

with engine.connect() as _conn:
    _conn.execute(text("""
        CREATE TABLE IF NOT EXISTS monatsabschluss_status (
            id         INTEGER PRIMARY KEY AUTOINCREMENT,
            entity     TEXT NOT NULL DEFAULT '0435',
            modul      TEXT NOT NULL DEFAULT '',
            period     TEXT NOT NULL DEFAULT '',
            status     TEXT NOT NULL DEFAULT 'open',
            booked_at  TEXT NOT NULL DEFAULT '',
            booked_by  TEXT NOT NULL DEFAULT '',
            notes      TEXT NOT NULL DEFAULT '',
            created_at TEXT NOT NULL DEFAULT ''
        )
    """))
    _conn.commit()

# G-Nachtrag (2026-10-28, Nutzer-Wunsch): "Reisekosten" wurde in zwei
# getrennt nachverfolgbare Module aufgespalten - "Reisekosten (PayRoll)"
# und "Reisekosten (Kreditkarten)" (siehe MONATSABSCHLUSS_MODULES unten).
# Einmalige, idempotente Datenmigration: bestehende monatsabschluss_status-
# Zeilen des alten Modulnamens "Reisekosten" (z.B. die manuell abgehakten
# Monate 01-09/2026) werden auf BEIDE neuen Modulnamen kopiert, damit die
# Monatshistorie nicht ploetzlich als "offen" erscheint - wir koennen im
# Nachhinein nicht mehr unterscheiden, welcher der beiden Wege gemeint war.
# NOT EXISTS-Guard macht das Statement bei jedem Start sicher wiederholbar
# (laeuft nur einmal tatsaechlich etwas ein). Lief aus einem technischen
# Grund (Direktzugriff auf die SQLite-Datei von aussen schlug mit
# "disk I/O error" fehl, vermutlich WAL-Locking auf dem Netzlaufwerk) nicht
# als einmaliges Admin-Skript, sondern hier ueber die bestehende App-
# Engine, die den Zugriff bereits zuverlaessig beherrscht.
with engine.connect() as _conn:
    for _new_modul in ("Reisekosten (PayRoll)", "Reisekosten (Kreditkarten)"):
        _conn.execute(text("""
            INSERT INTO monatsabschluss_status
                (entity, modul, period, status, booked_at, booked_by, notes, created_at)
            SELECT entity, :new_modul, period, status, booked_at, booked_by, notes, created_at
            FROM monatsabschluss_status
            WHERE modul = 'Reisekosten'
              AND NOT EXISTS (
                  SELECT 1 FROM monatsabschluss_status s2 WHERE s2.modul = :new_modul
              )
        """), {"new_modul": _new_modul})
    _conn.commit()

# G-Nachtrag (2026-10-28, Nutzer-Meldung): "die Management Services wurde
# leider nicht im Status 10/2026 als erledigte Aufgabe gezeichnet, obwohl
# diese bereits in 10/2026 von App erledigt ist." Ursache gefunden: der
# Ausgangsrechnungen-Hook in mgmt-invoice.html schrieb period='' (leerer
# String) statt "MM/YYYY", weil _currentPeriode zum Buchungszeitpunkt
# (26.10.2026, 6 Gesellschaften, echte SAP-Belegnummern in notes
# verifiziert) leer war und kein DOM-Fallback existierte (jetzt im
# Frontend behoben). Einmalige, idempotente Reparatur der bereits
# verwaisten Zeilen: period wird aus booked_at abgeleitet (Monat/Jahr der
# tatsaechlichen Buchung) - WHERE period='' matcht nach dem ersten Lauf
# nichts mehr, daher bei jedem Start sicher wiederholbar.
with engine.connect() as _conn:
    _conn.execute(text("""
        UPDATE monatsabschluss_status
        SET period = strftime('%m', booked_at) || '/' || strftime('%Y', booked_at)
        WHERE period = ''
          AND booked_at != ''
          AND modul LIKE 'Management-Service%'
    """))
    _conn.commit()

MONATSABSCHLUSS_MODULES = [
    {"modul": "IC-Loan-Zinsen",                        "link": "zinsen.html",        "icon": "💰", "auto": True},
    {"modul": "Schaeffler-Zinsen",                     "link": "zinsen.html",        "icon": "💰", "auto": True},
    {"modul": "Dubag-Zinsen",                          "link": "zinsen.html",        "icon": "💰", "auto": True},
    {"modul": "AFA-Lauf",                              "link": "afa.html",           "icon": "📉", "auto": True},
    {"modul": "ARAP",                                  "link": "ap_aging.html",      "icon": "📊", "auto": False},
    {"modul": "Ust KFZ-Firmenwagen",                   "link": "payroll.html",       "icon": "🚗", "auto": True},
    {"modul": "Rückstellungen",                        "link": "rueckstellung.html", "icon": "📋", "auto": True},
    {"modul": "Reisekosten (PayRoll)",                 "link": "payroll.html",       "icon": "✈️",  "auto": True},
    {"modul": "Reisekosten (Kreditkarten)",            "link": "reisekosten.html",   "icon": "💳", "auto": True},
    {"modul": "Management-Service-Ausgangsrechnungen", "link": "mgmt-invoice.html",  "icon": "📄", "auto": True},
    {"modul": "Management-Service-Eingangsrechnungen", "link": "mgmt-invoice.html",  "icon": "📄", "auto": True},
    {"modul": "Payroll",                               "link": "payroll.html",       "icon": "👥", "auto": True},
    {"modul": "IC-Reconciliation",                     "link": "",                   "icon": "🔄", "auto": False},
    {"modul": "Fremdwährungsbewertung",                "link": "",                   "icon": "💱", "auto": False},
    {"modul": "Sales-und-Leaseback (France)",          "link": "ifrs16.html",        "icon": "💱", "auto": True},
]

MONATSABSCHLUSS_ENTITIES = [
    {"bukrs": "0435", "name": "0435-Catensys Germany"},
    {"bukrs": "0334", "name": "0334-Catensys France"},
    {"bukrs": "0436", "name": "0436-Catensys China"},
    {"bukrs": "0437", "name": "0437-Catensys Slovakia"},
    {"bukrs": "0438", "name": "0438-Catensys Korea"},
    {"bukrs": "0439", "name": "0439-Catensys India"},
    {"bukrs": "0440", "name": "0440-Catensys US"},
    {"bukrs": "VV6",  "name": "VV6-VV Gruppe"},
    {"bukrs": "VV9",  "name": "VV9-VV Beteiligungs"},
]

def _mark_monatsabschluss(entity: str, modul: str, period: str,
                           status: str = "done", user: str = "", notes: str = ""):
    """Setzt oder aktualisiert Monatsabschluss-Status (upsert)."""
    with SessionLocal() as db:
        row = db.query(MonatsabschlussStatus).filter(
            MonatsabschlussStatus.entity == entity,
            MonatsabschlussStatus.modul  == modul,
            MonatsabschlussStatus.period == period
        ).first()
        now = datetime.utcnow().isoformat()
        if row:
            row.status    = status
            row.booked_at = now if status == "done" else ""
            row.booked_by = user
            row.notes     = notes
        else:
            row = MonatsabschlussStatus(
                entity=entity, modul=modul, period=period,
                status=status,
                booked_at=now if status == "done" else "",
                booked_by=user, notes=notes, created_at=now
            )
            db.add(row)
        db.commit()

class MonatsabschlussMarkBody(BaseModel):
    entity : str
    modul  : str
    period : str
    status : str = "done"
    user   : str = ""
    notes  : str = ""

@app.get("/monatsabschluss/config", tags=["Monatsabschluss"])
def get_monatsabschluss_config():
    return {"modules": MONATSABSCHLUSS_MODULES, "entities": MONATSABSCHLUSS_ENTITIES}

@app.get("/monatsabschluss/status", tags=["Monatsabschluss"])
def get_monatsabschluss_status(entity: str = "0435", year: str = "2026"):
    with SessionLocal() as db:
        rows = db.query(MonatsabschlussStatus).filter(
            MonatsabschlussStatus.entity == entity,
            MonatsabschlussStatus.period.like(f"%/{year}")
        ).all()
        return [r.__dict__ for r in rows]

@app.post("/monatsabschluss/mark", tags=["Monatsabschluss"])
def mark_monatsabschluss(body: MonatsabschlussMarkBody):
    _mark_monatsabschluss(body.entity, body.modul, body.period,
                          body.status, body.user, body.notes)
    return {"status": "ok", "entity": body.entity, "modul": body.modul,
            "period": body.period, "new_status": body.status}

# Modul-Mapping: global_booking_history.module → MAB-Modulname(n)
_MAB_MODULE_MAP: dict[str, list[str]] = {
    "payroll":          ["Payroll"],
    "ust-firmenwagen":  ["Ust KFZ-Firmenwagen"],
    "zinsen":           ["IC-Loan-Zinsen"],        # Default; Schaeffler/Dubag nicht trennbar
    "rueckstellung":    ["Rückstellungen"],
    "pers-rst":         ["Rückstellungen"],        # neuer Modulname (payroll.html)
    "reisekosten":          ["Reisekosten (PayRoll)"],
    "reisekosten-kreditkarte": ["Reisekosten (Kreditkarten)"],
    "mgmt-invoice":     ["Management-Service-Ausgangsrechnungen",
                         "Management-Service-Eingangsrechnungen"],
    "afa":              ["AFA-Lauf"],
    "arap":             ["ARAP"],
}

@app.post("/monatsabschluss/mark-all-past", tags=["Monatsabschluss"])
def mark_all_past_monatsabschluss(entity: str = "0435", year: str = "2026",
                                   up_to_month: int = 0):
    """Markiert alle Monate bis (inkl.) up_to_month als erledigt. 0 = bis Vormonat."""
    from datetime import datetime as _dt2
    now = _dt2.utcnow()
    cutoff = up_to_month if up_to_month else (now.month - 1 if now.year == int(year) else 12)
    cutoff = max(0, min(12, cutoff))
    marked = 0
    for mon in range(1, cutoff + 1):
        period = f"{mon:02d}/{year}"
        for mod in MONATSABSCHLUSS_MODULES:
            _mark_monatsabschluss(entity, mod["modul"], period,
                                  "done", "bulk-set", "Bulk: Vergangene Monate erledigt")
            marked += 1
    return {"status": "ok", "marked": marked, "up_to_month": cutoff}

@app.get("/monatsabschluss/export", tags=["Monatsabschluss"])
def export_monatsabschluss_excel(entity: str = "0435", year: str = "2026"):
    """Erstellt Excel-Export der Monatsabschluss-Übersicht."""
    import io
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment
    from fastapi.responses import StreamingResponse

    with SessionLocal() as db:
        rows = db.query(MonatsabschlussStatus).filter(
            MonatsabschlussStatus.entity == entity,
            MonatsabschlussStatus.period.like(f"%/{year}")
        ).all()
    smap: dict[str, str] = {f"{r.modul}|{r.period}": r.status for r in rows}

    months_iso   = [f"{m:02d}/{year}" for m in range(1, 13)]
    months_label = [f"{m:02d}/{year[2:]}" for m in range(1, 13)]

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = f"Monatsabschluss {year}"

    # Fills / fonts
    hdr_fill   = PatternFill("solid", fgColor="0C1530")
    done_fill  = PatternFill("solid", fgColor="14532D")
    open_fill  = PatternFill("solid", fgColor="1E293B")
    foot_fill  = PatternFill("solid", fgColor="0F172A")
    hdr_font   = Font(color="94A3B8", bold=True, size=10, name="Segoe UI")
    done_font  = Font(color="22C55E", bold=True, size=12, name="Segoe UI")
    open_font  = Font(color="374151", size=11, name="Segoe UI")
    modul_font = Font(color="CBD5E1", size=11, name="Segoe UI")
    foot_font  = Font(color="94A3B8", bold=True, size=10, name="Segoe UI")
    ctr        = Alignment(horizontal="center", vertical="center")

    # Title
    ws.merge_cells("A1:N1")
    title_cell = ws["A1"]
    entity_names = {e["bukrs"]: e["name"] for e in MONATSABSCHLUSS_ENTITIES}
    title_cell.value = f"STATUS MONATSABSCHLUSS  {entity_names.get(entity, entity)}  |  {year}"
    title_cell.font  = Font(color="38BDF8", bold=True, size=13, name="Segoe UI")
    title_cell.fill  = PatternFill("solid", fgColor="0C1A3A")
    title_cell.alignment = ctr
    ws.row_dimensions[1].height = 28

    # Header row
    headers = ["Modul"] + months_label + ["YTD"]
    for col, hdr in enumerate(headers, 1):
        c = ws.cell(row=2, column=col, value=hdr)
        c.fill = hdr_fill; c.font = hdr_font; c.alignment = ctr
    ws.row_dimensions[2].height = 22

    # Data rows
    for ri, mod in enumerate(MONATSABSCHLUSS_MODULES, 3):
        ws.cell(row=ri, column=1, value=f"{mod['icon']}  {mod['modul']}").font = modul_font
        ws.cell(row=ri, column=1).fill = PatternFill("solid", fgColor="111827")
        done_count = 0
        for ci, period in enumerate(months_iso, 2):
            is_done = smap.get(f"{mod['modul']}|{period}") == "done"
            c = ws.cell(row=ri, column=ci,
                        value="✓" if is_done else "")
            c.fill      = done_fill if is_done else open_fill
            c.font      = done_font if is_done else open_font
            c.alignment = ctr
            if is_done: done_count += 1
        ytd_pct = f"{round(done_count / 12 * 100)}%"
        ytd_cell = ws.cell(row=ri, column=14, value=ytd_pct)
        ytd_cell.font      = Font(color="22C55E" if done_count == 12 else
                                   "F59E0B" if done_count > 0 else "64748B",
                                  bold=True, size=10, name="Segoe UI")
        ytd_cell.alignment = ctr
        ytd_cell.fill      = PatternFill("solid", fgColor="111827")
        ws.row_dimensions[ri].height = 20

    # Footer
    foot_row = len(MONATSABSCHLUSS_MODULES) + 3
    ws.cell(row=foot_row, column=1, value="Monatsfortschritt").font = foot_font
    ws.cell(row=foot_row, column=1).fill = foot_fill
    for ci, period in enumerate(months_iso, 2):
        cnt = sum(1 for m in MONATSABSCHLUSS_MODULES
                  if smap.get(f"{m['modul']}|{period}") == "done")
        pct = round(cnt / len(MONATSABSCHLUSS_MODULES) * 100) if MONATSABSCHLUSS_MODULES else 0
        c = ws.cell(row=foot_row, column=ci, value=f"{pct}%")
        c.fill = foot_fill
        c.font = Font(color="22C55E" if pct == 100 else "F59E0B" if pct > 0 else "475569",
                      bold=True, size=10, name="Segoe UI")
        c.alignment = ctr
    ws.cell(row=foot_row, column=14).fill = foot_fill
    ws.row_dimensions[foot_row].height = 20

    # Column widths
    ws.column_dimensions["A"].width = 42
    for ch in "BCDEFGHIJKLM":
        ws.column_dimensions[ch].width = 9
    ws.column_dimensions["N"].width = 8

    out = io.BytesIO()
    wb.save(out); out.seek(0)
    fname = f"Monatsabschluss_{entity}_{year}.xlsx"
    from fastapi.responses import StreamingResponse as _SR
    return _SR(
        out,
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f"attachment; filename={fname}"}
    )

@app.post("/monatsabschluss/backfill", tags=["Monatsabschluss"])
def backfill_monatsabschluss(entity: str = "0435", year: str = "2026"):
    """Liest global_booking_history und setzt MAB-Status für bereits gebuchte Einträge."""
    marked = []
    with SessionLocal() as db:
        rows = db.query(GlobalBookingEntry).filter(
            GlobalBookingEntry.yr == year,
            GlobalBookingEntry.bukrs == entity,
            GlobalBookingEntry.status == "booked",
        ).all()
        for row in rows:
            moduls = _MAB_MODULE_MAP.get(row.module, [])
            if not moduls:
                continue
            try:
                mon = int(row.period) if row.period else 0
            except ValueError:
                mon = 0
            if mon < 1 or mon > 12:
                continue
            period = f"{mon:02d}/{year}"
            for modul in moduls:
                _mark_monatsabschluss(entity, modul, period, "done",
                                      row.booked_by or "backfill",
                                      f"Backfill: {row.description or row.module}")
                marked.append({"modul": modul, "period": period})
    return {"status": "ok", "marked": len(marked), "details": marked}


# ----------------------------------------------------------------------------
# Endpoints: Personal-Rückstellung
# ----------------------------------------------------------------------------
@app.post("/pers-rst/imports", status_code=201, tags=["Personal-RST"])
def create_pers_rst_import(payload: PersRstImportIn, db: Session = Depends(get_db)):
    """Speichert generierten Buchungsplan nach dem Excel-Upload."""
    imp = PersRstImport(
        periode=payload.periode,   post_date=payload.post_date,
        fisc_year=payload.fisc_year, fisc_per=payload.fisc_per,
        comp_code=payload.comp_code, currency=payload.currency,
        file_name=payload.file_name, imported_by=payload.imported_by,
        row_count=len(payload.lines), total_net=payload.total_net,
    )
    db.add(imp); db.flush()
    for ln in payload.lines:
        db.add(PersRstImportLine(
            import_id=imp.id,   nr=ln.nr,
            bezeichnung=ln.bezeichnung, typ=ln.typ,
            kst=ln.kst,         konto=ln.konto,
            gkto=ln.gkto,       betrag=ln.betrag,
            item_text=ln.item_text,
        ))
    db.commit(); db.refresh(imp)
    log.info("PersRST-Import %d gespeichert: %s, %d Zeilen, Netto %.2f EUR.",
             imp.id, imp.periode, imp.row_count, imp.total_net)
    return {"id": imp.id, "periode": imp.periode,
            "row_count": imp.row_count, "status": imp.status}


@app.get("/pers-rst/imports", tags=["Personal-RST"])
def list_pers_rst_imports(limit: int = 50, db: Session = Depends(get_db)):
    """Listet alle Personal-Rückstellung-Importe (neueste zuerst)."""
    rows = (db.query(PersRstImport)
              .order_by(PersRstImport.created_at.desc())
              .limit(limit).all())
    return [
        {"id": r.id, "periode": r.periode or "",
         "post_date": r.post_date or "", "fisc_year": r.fisc_year or "",
         "fisc_per": r.fisc_per or "",
         "comp_code": r.comp_code or "0435", "currency": r.currency or "EUR",
         "file_name": r.file_name or "", "imported_by": r.imported_by or "",
         "row_count": r.row_count or 0, "total_net": r.total_net or 0.0,
         "status": r.status or "imported",
         "created_at": r.created_at.isoformat() if r.created_at else ""}
        for r in rows
    ]


@app.get("/pers-rst/imports/{import_id}", tags=["Personal-RST"])
def get_pers_rst_import(import_id: int, db: Session = Depends(get_db)):
    """Gibt einen Import inkl. aller Buchungszeilen zurück."""
    imp = db.get(PersRstImport, import_id)
    if not imp:
        raise HTTPException(404, "Import nicht gefunden.")
    lines = [
        {"nr": ln.nr, "bezeichnung": ln.bezeichnung, "typ": ln.typ,
         "kst": ln.kst, "konto": ln.konto, "gkto": ln.gkto,
         "betrag": ln.betrag, "item_text": ln.item_text,
         "doc_nr": ln.doc_nr, "status": ln.status, "error_msg": ln.error_msg,
         "storno_doc_nr": ln.storno_doc_nr}
        for ln in sorted(imp.lines, key=lambda x: x.nr)
    ]
    return {"id": imp.id, "periode": imp.periode or "",
            "post_date": imp.post_date or "", "fisc_year": imp.fisc_year or "",
            "fisc_per": imp.fisc_per or "",
            "comp_code": imp.comp_code or "0435", "currency": imp.currency or "EUR",
            "file_name": imp.file_name or "", "imported_by": imp.imported_by or "",
            "row_count": imp.row_count or 0, "total_net": imp.total_net or 0.0,
            "status": imp.status or "imported",
            "created_at": imp.created_at.isoformat() if imp.created_at else "",
            "lines": lines}


@app.patch("/pers-rst/imports/{import_id}/lines/{nr}", tags=["Personal-RST"])
def update_pers_rst_line(import_id: int, nr: int, body: PersRstLineStatusIn,
                          db: Session = Depends(get_db)):
    """Aktualisiert Status + SAP-Belegnummer einer Buchungszeile nach BAPI-Aufruf."""
    ln = (db.query(PersRstImportLine)
            .filter(PersRstImportLine.import_id == import_id,
                    PersRstImportLine.nr         == nr)
            .first())
    if not ln:
        raise HTTPException(404, "Zeile nicht gefunden.")
    ln.status    = body.status
    ln.doc_nr    = body.doc_nr
    ln.error_msg = body.error_msg
    # Eltern-Status aktualisieren
    imp = db.get(PersRstImport, import_id)
    if imp:
        stati = [l.status for l in imp.lines]
        if all(s == "booked" for s in stati):
            imp.status = "booked"
        elif any(s == "error" for s in stati):
            imp.status = "partial"
        elif any(s == "booked" for s in stati):
            imp.status = "partial"
    db.commit()
    return {"ok": True}


@app.post("/pers-rst/imports/{import_id}/storno", tags=["Personal-RST"])
def pers_rst_storno(import_id: int, body: dict):
    """Storniert alle gebuchten Zeilen eines Personal-Rückstellung-Imports in SAP.

    Rollierendes Monatsprinzip: die Rückstellung des Vormonats (z.B. 08/2026)
    wird storniert, sobald die neue Rückstellung des aktuellen Monats (z.B.
    09/2026) gebucht ist.

    G-78 (2026-10-26, Nutzer-Wunsch): Storno NICHT mehr über BAPI_ACC_DOCUMENT_REV /
    FI_DOCUMENT_REVERSE (auf diesem SAP-System technisch stornounfaehig: BAPI_ACC_
    DOCUMENT_REV existiert dort nicht, FI_DOCUMENT_REVERSE ist nicht remote-faehig —
    CALL_FUNCTION_NOT_REMOTE). Stattdessen dieselbe BAPI wie bei der Original-Buchung
    (BAPI_ACC_DOCUMENT_POST, siehe rstPostRow in payroll.html) mit vertauschtem
    Soll/Haben: pro Zeile wird dieselbe Kontierung (Konto/Gegenkonto, Kostenstelle/
    Profitcenter) erneut gebucht, aber mit negiertem Vorzeichen je Position — BAPI_ACC_
    DOCUMENT_POST leitet Soll (PK 40, positiver Betrag) bzw. Haben (PK 50, negativer
    Betrag) automatisch aus dem Vorzeichen von AMT_DOCCUR ab. Analog zum bereits
    etablierten manuellen Gegenbuchungs-Storno in payroll.html/executeStorno().

    Jede Zeile wird einzeln als eigener Gegenbuchungs-Beleg gebucht (eigener neuer
    BELNR). Nur Zeilen mit status == 'booked' und vorhandener doc_nr werden berück-
    sichtigt. Der DB-Status einer Zeile wird NUR nach erfolgreichem SAP-Storno auf
    'storniert' gesetzt — bei SAP-Fehler bleibt die Zeile unverändert.

    Body:
      _sap_auth  : SAP-Verbindungsparameter
      pstng_date : optional, Buchungsdatum fürs Storno (YYYYMMDD) — Default: 1. des
                   Monats nach der Import-Periode (z.B. Periode 09/2026 -> 01.10.2026)
    """
    sap_auth    = body.get("_sap_auth") or {}
    pstng_date_override = str(body.get("pstng_date", "")).strip()

    with SessionLocal() as db:
        imp = db.get(PersRstImport, import_id)
        if not imp:
            raise HTTPException(404, "Import nicht gefunden.")
        bukrs = (imp.comp_code or "0435").strip()
        periode = (imp.periode or "").strip()
        zeilen = [
            {
                "nr": l.nr, "doc_nr": l.doc_nr,
                "konto": l.konto, "gkto": l.gkto, "betrag": l.betrag,
                "kst": l.kst, "item_text": l.item_text,
            }
            for l in imp.lines if l.status == "booked" and (l.doc_nr or "").strip()
        ]

    if not zeilen:
        return {"ok": True, "storniert": 0, "fehler": 0,
                "message": "Keine gebuchten Zeilen mit Belegnummer für diesen Import gefunden."}

    if pstng_date_override and len(pstng_date_override) == 8 and pstng_date_override.isdigit():
        pstng_date = pstng_date_override
    else:
        # Default (G-77, 2026-10-26, Nutzer-Wunsch): 1. des Monats NACH der
        # Rueckstellungs-Periode des Imports (z.B. Periode 09/2026 -> Storno
        # zum 01.10.2026) statt heutigem Datum -- analog zum automatischen
        # Rollier-Storno in payroll.html/rstAutoStornoPreviousPeriod, damit
        # auch der manuelle "Reversal"-Button im selben Monat storniert wie
        # die automatische Buchungskette. Nur falls aus imp.periode kein
        # gueltiges Datum ableitbar ist, Fallback auf heute.
        import re as _re
        from datetime import date as _d
        _pm = _re.match(r"^(\d{1,2})/(\d{4})$", periode or "")
        if _pm:
            _pmonth, _pyear = int(_pm.group(1)), int(_pm.group(2))
            _nmonth, _nyear = _pmonth + 1, _pyear
            if _nmonth > 12:
                _nmonth, _nyear = 1, _nyear + 1
            pstng_date = f"{_nyear:04d}{_nmonth:02d}01"
        else:
            pstng_date = _d.today().strftime("%Y%m%d")

    fisc_year = pstng_date[:4]
    fisc_per  = str(int(pstng_date[4:6]))
    sap_user  = (sap_auth.get("sap_username") or sap_auth.get("user") or "").strip()

    ok_list:  list[dict] = []
    err_list: list[dict] = []

    for z in sorted(zeilen, key=lambda x: x["nr"]):
        betrag   = float(z["betrag"] or 0)
        gk_first = str(z["gkto"] or "").strip()[:1]
        item_text = ("STORNO " + (z["item_text"] or "")).strip()[:50]

        item1 = {
            "ITEMNO_ACC": "1",
            "GL_ACCOUNT": str(z["konto"] or "").strip().zfill(10),
            "ITEM_TEXT":  item_text,
            "ALLOC_NMBR": "RST-Personal-Storno",
            "COSTCENTER": z["kst"] or "",
        }
        item2 = {
            "ITEMNO_ACC": "2",
            "GL_ACCOUNT": str(z["gkto"] or "").strip().zfill(10),
            "ITEM_TEXT":  item_text,
            "ALLOC_NMBR": "RST-Personal-Storno",
        }
        # Gegenkonto: "3*/4*" -> Profitcenter, "6*" -> Kostenstelle (wie rstPostRow)
        if gk_first in ("3", "4"):
            item2["PROFIT_CTR"] = "A-0101-000"
        elif gk_first == "6":
            item2["COSTCENTER"] = z["kst"] or ""

        job = {
            "method":  "BAPI",
            "tcode":   "BAPI_ACC_DOCUMENT_POST",
            "payload": {
                "_sap_auth": sap_auth,
                "DOCUMENTHEADER": {
                    "BUS_ACT":    "RFBU",
                    "USERNAME":   sap_user,
                    "COMP_CODE":  bukrs,
                    "DOC_TYPE":   "SA",
                    "DOC_DATE":   pstng_date,
                    "PSTNG_DATE": pstng_date,
                    "FISC_YEAR":  fisc_year,
                    "FIS_PERIOD": fisc_per,
                    "REF_DOC_NO": z["doc_nr"].strip(),
                    "HEADER_TXT": f"STORNO {z['doc_nr'].strip()}"[:25],
                },
                "ACCOUNTGL": [item1, item2],
                "CURRENCYAMOUNT": [
                    {"ITEMNO_ACC": "1", "CURRENCY": "EUR", "AMT_DOCCUR": -betrag},
                    {"ITEMNO_ACC": "2", "CURRENCY": "EUR", "AMT_DOCCUR":  betrag},
                ],
            },
        }
        try:
            result = _bridge_post("/run", job, timeout=60)
        except Exception as exc:
            err_list.append({"nr": z["nr"], "belnr": z["doc_nr"], "msg": str(exc)[:200]})
            continue

        # _bridge_post wirft NIE Exceptions — Statusprüfung ist Pflicht!
        if result.get("status") != "ok":
            err_msg = result.get("message") or result.get("msg") or "SAP-Fehler (kein Detail)"
            err_list.append({"nr": z["nr"], "belnr": z["doc_nr"], "msg": err_msg[:300]})
            continue  # DB NICHT ändern — SAP-Storno ist fehlgeschlagen

        storno_doc = str(result.get("doc_number") or result.get("obj_key") or "")
        with SessionLocal() as db2:
            row = (db2.query(PersRstImportLine)
                     .filter(PersRstImportLine.import_id == import_id,
                             PersRstImportLine.nr         == z["nr"])
                     .first())
            if row:
                row.status        = "storniert"
                row.storno_doc_nr = storno_doc[:32]
                row.error_msg     = ""
                db2.commit()
        ok_list.append({"nr": z["nr"], "belnr": z["doc_nr"], "storno_belnr": storno_doc})

    # Import-Status aktualisieren
    with SessionLocal() as db3:
        imp3 = db3.get(PersRstImport, import_id)
        if imp3:
            stati = [l.status for l in imp3.lines]
            if all(s == "storniert" for s in stati):
                imp3.status = "storniert"
            elif any(s in ("storniert", "error") for s in stati):
                imp3.status = "partial"
            db3.commit()

    return {
        "ok":         len(err_list) == 0,
        "storniert":  len(ok_list),
        "fehler":     len(err_list),
        "storniert_zeilen": ok_list,
        "fehler_detail":    err_list,
        "message":    (f"{len(ok_list)} Zeile(n) storniert und auf 'storniert' gesetzt. "
                        f"{len(err_list)} Fehler."),
    }


# ══════════════════════════════════════════════════════════════════════════════
# INDIA EXPORT INVOICE – Orchestrator-Endpoints
# ══════════════════════════════════════════════════════════════════════════════

class IndiaExportListIn(BaseModel):
    date_from : str         = ""
    date_to   : str         = ""
    sap_auth  : dict | None = None


class IndiaExportReadIn(BaseModel):
    billing_doc : str         = ""
    sap_auth    : dict | None = None


class IndiaExportGenerateIn(BaseModel):
    invoice_no        : str   = ""
    invoice_date      : str   = ""
    billing_doc       : str   = ""
    po_number         : str   = ""
    delivery_no       : str   = ""
    lut_arn           : str   = ""
    buyer_name        : str   = ""
    buyer_addr1       : str   = ""
    buyer_addr2       : str   = ""
    buyer_country     : str   = ""
    port_of_discharge : str   = ""
    final_destination : str   = ""
    delivery_terms    : str   = "FCA PUNE"
    payment_terms     : str   = ""
    goods_desc        : str   = "AUTOMOTIVE PARTS A"
    case_ref          : str   = "CASE NO - 01 TO 08"
    total_cases       : int   = 8
    pallet_size       : str   = "800 X 600 X 380 MM"
    exchange_rate     : float = 0.0
    items             : list  = []
    pallets           : list  = []


@app.post("/india-export/list-invoices", tags=["India Export"])
def india_export_list_ep(body: IndiaExportListIn):
    """Listet SAP SD Fakturen 0439 für Auslandskunden (LAND1 != DE)."""
    payload = {
        "date_from": body.date_from,
        "date_to":   body.date_to,
        "_sap_auth": body.sap_auth,
    }
    result = _bridge_post("/india-export/list-invoices", payload, timeout=120)
    if result.get("status") == "error":
        raise HTTPException(502, f"SAP-Liste fehlgeschlagen: {result.get('message','?')}")
    return result


@app.post("/india-export/read-invoice", tags=["India Export"])
def india_export_read_invoice_ep(body: IndiaExportReadIn):
    """Liest SAP SD Faktura (VBRK/VBRP/KNA1) für India Export Invoice."""
    payload = {
        "billing_doc": body.billing_doc,
        "_sap_auth":   body.sap_auth,
    }
    result = _bridge_post("/india-export/read-invoice", payload, timeout=60)
    if result.get("status") == "error":
        raise HTTPException(502, f"SAP-Lesen fehlgeschlagen: {result.get('message','?')}")
    return result


@app.post("/india-export/generate", tags=["India Export"])
def india_export_generate_ep(body: IndiaExportGenerateIn):
    """Erzeugt Export-Invoice Excel (INVOICE/PL/EVD) und gibt base64 zurück."""
    payload = body.model_dump()
    result = _bridge_post("/india-export/generate", payload, timeout=60)
    if result.get("status") == "error":
        raise HTTPException(500, f"Excel-Generierung fehlgeschlagen: {result.get('message','?')}")
    return result


@app.post("/india-export/generate-pdf", tags=["India Export"])
def india_export_generate_pdf_ep(body: IndiaExportGenerateIn):
    """Erzeugt Export-Invoice PDF (Custom Invoice / PL / Annexure A) und gibt base64 zurück."""
    payload = body.model_dump()
    result = _bridge_post("/india-export/generate-pdf", payload, timeout=60)
    if result.get("status") == "error":
        raise HTTPException(500, f"PDF-Generierung fehlgeschlagen: {result.get('message','?')}")
    return result


# ── India Export: KNA1-Synchronisation (Land/Ort in bestehende sales_runs schreiben) ──
class IndiaExportKna1SyncIn(BaseModel):
    sap_auth: dict | None = None

@app.post("/india-export/sync-kna1", tags=["India Export"])
def india_export_sync_kna1(body: IndiaExportKna1SyncIn):
    """
    Liest KNA1 (LAND1/ORT01/NAME1) für alle Kunden aus bestehenden 0439-sales_runs
    und schreibt die Daten in die rows_json aller betroffenen Runs zurück.
    Nur Zeilen mit leeren land1/ort01 werden aktualisiert.
    """
    import json as _json

    # 1. Alle kunnr aus 0439-Runs sammeln die noch kein land1 haben
    with SessionLocal() as db:
        runs = db.query(SalesRun).filter(
            SalesRun.comp_codes.contains("0439")
        ).all()

    kunnr_set: set = set()
    for run in runs:
        try:
            rows = _json.loads(run.rows_json or "[]")
        except Exception:
            rows = []
        for r in rows:
            if str(r.get("bukrs", "")).strip().zfill(4) == "0439":
                # Sync wenn land1/ort01 ODER stras/pstlz fehlen
                if not r.get("land1") or not r.get("ort01") or not r.get("stras"):
                    kn = str(r.get("kunnr", "")).strip()
                    if kn:
                        kunnr_set.add(kn)

    if not kunnr_set:
        return {"ok": True, "message": "Alle Einträge haben bereits Kundenstammdaten.", "updated_rows": 0}

    # 2. KNA1 über Bridge abfragen
    bridge_payload = {
        "kunnr_list": list(kunnr_set),
        "_sap_auth":  body.sap_auth,
    }
    result = _bridge_post("/india-export/kna1-sync", bridge_payload, timeout=120)
    if result.get("status") == "error":
        raise HTTPException(502, f"KNA1-Abfrage fehlgeschlagen: {result.get('message','?')}")

    kna1_map: dict = result.get("kna1", {})   # kunnr → {land1, ort01, name1}
    if not kna1_map:
        return {"ok": True, "message": "KNA1 lieferte keine Daten zurück.", "updated_rows": 0}

    # 3. Alle Runs aktualisieren
    updated_rows = 0
    with SessionLocal() as db:
        for run in db.query(SalesRun).filter(SalesRun.comp_codes.contains("0439")).all():
            try:
                rows = _json.loads(run.rows_json or "[]")
            except Exception:
                continue
            changed = False
            for r in rows:
                if str(r.get("bukrs", "")).strip().zfill(4) != "0439":
                    continue
                kn = str(r.get("kunnr", "")).strip()
                kna1 = kna1_map.get(kn) or kna1_map.get(kn.lstrip("0"))
                if not kna1:
                    continue
                row_changed = False
                if not r.get("land1") and kna1.get("land1"):
                    r["land1"] = kna1["land1"]
                    row_changed = True
                if not r.get("ort01") and kna1.get("ort01"):
                    r["ort01"] = kna1["ort01"]
                    row_changed = True
                if not r.get("kname") and kna1.get("name1"):
                    r["kname"] = kna1["name1"]
                    row_changed = True
                if not r.get("stras") and kna1.get("stras"):
                    r["stras"] = kna1["stras"]
                    row_changed = True
                if not r.get("pstlz") and kna1.get("pstlz"):
                    r["pstlz"] = kna1["pstlz"]
                    row_changed = True
                if row_changed:
                    changed = True
                    updated_rows += 1
            if changed:
                run.rows_json = _json.dumps(rows, ensure_ascii=False)
                db.add(run)
        db.commit()

    return {
        "ok":           True,
        "kunnr_queried": len(kunnr_set),
        "kna1_found":   len(kna1_map),
        "updated_rows": updated_rows,
        "message":      f"KNA1-Sync abgeschlossen: {updated_rows} Zeilen in {len(runs)} Runs aktualisiert.",
    }


# ── India Export: Fakturen-Liste aus DB (sales_runs) ─────────────────────────
# Gutschrift-/Storno-Faktura-Arten die NICHT als Ausgangsrechnung gelten
_CREDIT_FKARTS = {"RE", "RK", "G2", "L2", "S1", "S2", "ZREC", "ZCRE"}

def _derive_land_ort(kname: str) -> tuple:
    """Leitet land1/ort01 aus dem Kundennamen ab (Fallback wenn KNA1-Daten fehlen)."""
    import re as _re
    n = kname.upper()
    land1 = ""
    ort01 = ""
    if "INDIA" in n:
        land1 = "IN"
        ort01 = "India"
    elif "KOREA" in n:
        land1 = "KR"
        ort01 = "Korea"
    elif "CHAIN" in n or "CHINA" in n or "CHINE" in n:
        land1 = "CN"
        ort01 = "China"
    elif "FRANCE" in n:
        land1 = "FR"
        ort01 = "France"
    elif "JAPAN" in n:
        land1 = "JP"
        ort01 = "Japan"
    # Stadt aus Klammern extrahieren, z.B. "(Nanjing)" oder "(Gujrat)"
    if land1:
        m = _re.search(r'\(([^)]+)\)', kname)
        if m:
            ort01 = m.group(1).strip()
    return land1, ort01

@app.get("/india-export/invoices-from-db", tags=["India Export"])
def india_export_invoices_from_db(
    date_from: str = "",
    date_to:   str = "",
    run_id:    int = 0,
):
    """
    Liest bereits importierte SD-Fakturen aus sales_runs für Buchungskreis 0439.
    Gruppiert nach VBELN, filtert Gutschriften heraus.
    Gibt zurück: [{billing_doc, date, customer_no, buyer_name, amount, currency, billing_type}]
    """
    import json as _json

    with SessionLocal() as db:
        q = db.query(SalesRun)
        if run_id:
            q = q.filter(SalesRun.id == run_id)
        else:
            # alle Runs die 0439 enthalten
            q = q.filter(SalesRun.comp_codes.contains("0439"))
        runs = q.order_by(SalesRun.id.desc()).all()

    if not runs:
        return {"invoices": [], "count": 0, "run_count": 0,
                "message": "Keine Sales-Report-Daten für 0439 gefunden. Bitte zuerst im Sales-Report importieren."}

    # SAP Datumsformat YYYYMMDD
    df_sap = date_from.replace("-", "") if date_from else ""
    dt_sap = date_to.replace("-", "")   if date_to   else ""

    def _pick_delno(row: dict) -> str:
        """VBRP.VGBEL bevorzugt, Fallback VBRK.XBLNR (nur wenn rein numerisch)."""
        vg = str(row.get("vgbel", "") or "").strip()
        if vg:
            return vg
        xb = str(row.get("xblnr", "") or "").strip()
        if xb and xb.isdigit():
            return xb
        return ""

    # Sammle alle Zeilen über alle Runs, neuester Run hat Vorrang (neuerer Run überschreibt vbeln)
    vbeln_map: dict = {}   # vbeln → dict
    for run in reversed(runs):   # ältester zuerst, neuester überschreibt
        try:
            rows = _json.loads(run.rows_json or "[]")
        except Exception:
            rows = []
        for r in rows:
            bukrs = str(r.get("bukrs", "")).strip().zfill(4)
            if bukrs != "0439":
                continue
            fkart = str(r.get("fkart", "")).strip().upper()
            if fkart in _CREDIT_FKARTS:
                continue   # Gutschriften / Stornos überspringen
            waers = str(r.get("waers", "")).strip().upper()
            vbeln = str(r.get("vbeln", "")).strip()
            if not vbeln:
                continue
            budat = str(r.get("budat", "")).strip().replace("-", "")
            if df_sap and budat < df_sap:
                continue
            if dt_sap and budat > dt_sap:
                continue
            # pro vbeln: Summe der netwr-Beträge, erste Zeile als Stammdaten
            if vbeln not in vbeln_map:
                vbeln_map[vbeln] = {
                    "billing_doc":   vbeln.lstrip("0") or vbeln,
                    "vbeln_raw":     vbeln,
                    "date":          budat[:4] + "-" + budat[4:6] + "-" + budat[6:] if len(budat) == 8 else budat,
                    "customer_no":   str(r.get("kunnr", "")).strip(),
                    "buyer_name":    str(r.get("kname", "")).strip(),
                    "material_no":   str(r.get("matnr", "")).strip().lstrip("0"),
                    "material_desc": str(r.get("mtext", "")).strip(),
                    "delivery_no":   _pick_delno(r),
                    "land1":         str(r.get("land1", "")).strip(),
                    "ort01":         str(r.get("ort01", "")).strip(),
                    "amount":        0.0,
                    "quantity":      0.0,
                    "currency":      waers or "USD",
                    "billing_type":  fkart,
                    "source_run":    run.id,
                }
            else:
                # Ergänze fehlende Felder aus späteren Zeilen
                if not vbeln_map[vbeln].get("delivery_no"):
                    dn = _pick_delno(r)
                    if dn:
                        vbeln_map[vbeln]["delivery_no"] = dn
                if not vbeln_map[vbeln].get("land1"):
                    v = str(r.get("land1", "")).strip()
                    if v: vbeln_map[vbeln]["land1"] = v
                if not vbeln_map[vbeln].get("ort01"):
                    v = str(r.get("ort01", "")).strip()
                    if v: vbeln_map[vbeln]["ort01"] = v
            vbeln_map[vbeln]["amount"] = round(
                vbeln_map[vbeln]["amount"] + float(r.get("netwr", 0) or 0), 2
            )
            vbeln_map[vbeln]["quantity"] = round(
                vbeln_map[vbeln]["quantity"] + float(r.get("fkimg", 0) or 0), 3
            )

    # Name-basierter Fallback für leere land1/ort01 (Excel-Import hat keine KNA1-Daten)
    for v in vbeln_map.values():
        if not v.get("land1") and not v.get("ort01"):
            dl, do = _derive_land_ort(v.get("buyer_name", ""))
            if dl:
                v["land1"] = dl
                v["ort01"] = do

    invoices = sorted(vbeln_map.values(), key=lambda x: x["date"], reverse=True)
    return {
        "invoices":  invoices,
        "count":     len(invoices),
        "run_count": len(runs),
        "latest_run": runs[0].id if runs else None,
        "latest_run_date": runs[0].created_at if runs else None,
    }


@app.get("/india-export/invoice-from-db", tags=["India Export"])
def india_export_invoice_from_db(billing_doc: str):
    """
    Liest Faktura-Detaildaten aus sales_runs.rows_json — kein SAP-Zugriff nötig.
    Gibt dasselbe Format wie india_export_read_invoice zurück,
    mit leeren Adress-/Logistik-Feldern die der Benutzer manuell befüllt.
    """
    import json as _json

    if not billing_doc:
        raise HTTPException(400, "billing_doc fehlt")

    # Normalisierung: führende Nullen entfernen und 10-stellig für Vergleich
    doc_stripped = billing_doc.lstrip("0") or billing_doc
    doc_padded10 = billing_doc.zfill(10) if billing_doc.lstrip("0").isdigit() else billing_doc

    with SessionLocal() as db:
        runs = db.query(SalesRun)\
                 .filter(SalesRun.comp_codes.contains("0439"))\
                 .order_by(SalesRun.id.desc())\
                 .all()

    if not runs:
        raise HTTPException(404, "Keine Sales-Report-Daten für 0439 vorhanden")

    matching_rows = []
    meta_hdr: dict = {}   # Kopfdaten aus erster passender Zeile

    for run in reversed(runs):   # neuester Run gewinnt
        try:
            rows = _json.loads(run.rows_json or "[]")
        except Exception:
            rows = []
        for r in rows:
            vbeln = str(r.get("vbeln", "")).strip()
            # Vergleich: beide Varianten (stripped / padded)
            if vbeln.lstrip("0") != doc_stripped and vbeln != doc_padded10:
                continue
            matching_rows.append(r)
            if not meta_hdr:
                meta_hdr = r

    if not matching_rows:
        raise HTTPException(404, f"Faktura '{billing_doc}' nicht in gespeicherten Sales-Daten gefunden")

    # ── Items aufbauen ────────────────────────────────────────────────────────
    # pro Zeile ein Positionseintrag (jede Zeile ist eine VBRP-Position)
    items = []
    total_net = 0.0
    seen_posnr = set()
    for r in matching_rows:
        posnr = str(r.get("posnr", "")).strip() or str(len(items))
        if posnr in seen_posnr:
            continue
        seen_posnr.add(posnr)
        qty     = float(r.get("fkimg", 0) or 0)
        netwr   = float(r.get("netwr",  0) or 0)
        up      = round(netwr / qty, 4) if qty else 0.0
        total_net += netwr
        kdmat = str(r.get("kdmat", "")).strip()
        items.append({
            "material":    str(r.get("matnr", "")).strip(),
            "description": str(r.get("mtext", "")).strip() or str(r.get("matnr", "")).strip(),
            "qty":         qty,
            "unit":        str(r.get("vrkme", "PC")).strip() or "PC",
            "unit_price":  up,
            "net_value":   round(netwr, 2),
            "extra_nos":   [kdmat] if kdmat else [],
            "hsn_code":    "87089900",   # Standard; manuell überschreibbar
        })

    # ── Kopfdaten ─────────────────────────────────────────────────────────────
    budat = str(meta_hdr.get("budat", "")).strip().replace("-", "")
    if len(budat) == 8:
        inv_date = f"{budat[:4]}-{budat[4:6]}-{budat[6:]}"
    else:
        inv_date = budat

    vbeln_clean = str(meta_hdr.get("vbeln", "")).strip().lstrip("0") or billing_doc
    currency    = str(meta_hdr.get("waers", "USD")).strip()

    # invoice_no: bevorzuge xblnr (z.B. "LI2026100441"), fallback auf billing_doc
    xblnr_raw = str(meta_hdr.get("xblnr", "")).strip()
    invoice_no = xblnr_raw if xblnr_raw and not xblnr_raw.isdigit() else vbeln_clean

    # delivery_no aus rows_json (vgbel bevorzugt, xblnr als Fallback wenn rein numerisch)
    def _pick_dn(row: dict) -> str:
        vg = str(row.get("vgbel", "") or "").strip()
        if vg: return vg
        xb = str(row.get("xblnr", "") or "").strip()
        if xb and xb.isdigit(): return xb
        return ""
    delivery_no = _pick_dn(meta_hdr)
    if not delivery_no:
        for r in matching_rows:
            delivery_no = _pick_dn(r)
            if delivery_no:
                break

    # Adresse: stras/pstlz aus KNA1-Sync wenn vorhanden
    kname_str   = str(meta_hdr.get("kname", "")).strip()
    stras       = str(meta_hdr.get("stras", "")).strip()
    pstlz       = str(meta_hdr.get("pstlz", "")).strip()
    ort01       = str(meta_hdr.get("ort01", "")).strip()
    land1       = str(meta_hdr.get("land1", "")).strip()
    if not land1 or not ort01:
        _derived = _derive_land_ort(kname_str)
        if not land1: land1 = _derived[0]
        if not ort01: ort01 = _derived[1]

    if stras:
        buyer_addr1 = stras
        buyer_addr2 = f"{pstlz} {ort01}".strip() if (pstlz or ort01) else ""
    else:
        buyer_addr1 = ort01
        buyer_addr2 = ""

    # final_destination aus Land ableiten
    _dest_map = {
        "JP": "JAPAN", "CN": "CHINA", "KR": "KOREA",
        "FR": "FRANCE", "DE": "GERMANY", "US": "USA",
        "IN": "INDIA", "GB": "UNITED KINGDOM",
    }
    final_dest = _dest_map.get(land1.upper(), land1)

    return {
        "billing_doc":      vbeln_clean,
        "invoice_no":       invoice_no,
        "invoice_date":     inv_date,
        "customer_no":      str(meta_hdr.get("kunnr", "")).strip(),
        "buyer_name":       kname_str,
        "buyer_addr1":      buyer_addr1,
        "buyer_addr2":      buyer_addr2,
        "buyer_country":    land1,
        "po_number":        "",   # BSTNK nicht in rows_json — manuell befüllen
        "delivery_no":      delivery_no,
        "currency":         currency,
        "net_value":        round(total_net, 2),
        "exchange_rate":    0.0,   # manuell eintragen
        "billing_type":     str(meta_hdr.get("fkart", "")).strip(),
        "delivery_terms":   "FCA PUNE",
        "payment_terms":    "",
        "port_of_discharge":"",
        "final_destination": final_dest,
        "lut_arn":          "",
        "items":            items,
        "_source":          "db",   # Hinweis: aus DB gelesen, nicht von SAP
    }


# ============================================================================
# AI-OFFLINE Endpoints (Ollama + RAG)
# ============================================================================
# Voraussetzung: Ollama laeuft auf localhost:11434
#                pip install chromadb sentence-transformers
# ============================================================================

import json as _json_ai
import threading
import urllib.request
import urllib.error

OLLAMA_BASE  = os.getenv("OLLAMA_BASE_URL", "http://localhost:11434")
AI_SKILLS_DIR = pathlib.Path(__file__).parent / "ai_skills"

# YCONN-spezifischer Systemprompt — wird bei jedem Chat vorangestellt
_YCONN_SYSTEM = """Du bist ein erfahrener Senior-Entwickler fuer das YCONN SAP Finance Robots System.

=== YCONN ARCHITEKTUR ===
- Orchestrator: FastAPI, Port 8000  (Datei: orchestrator/main.py, ~11000 Zeilen)
- Bridge:       Flask,   Port 8765  (SAP RFC-Proxy)
- Frontend:     Vanilla-JS HTML in cockpit/ (kein Framework, kein Build-Step)
- Datenbank:    SQLite via SQLAlchemy ORM

=== KRITISCHE SAP-REGELN (niemals verletzen) ===
- Immer SEP verwenden: ashost=172.28.189.8, sysnr=06, Mandant=600
- NIEMALS SEQ — verursacht Kontosperrung
- SAP-Sprache: lang="EN" immer
- G-7: Bei jedem BAPI-Aufruf USERNAME=sap_auth.get("user") in DOCUMENTHEADER/HEADERDATA
- G-9: Alle GL_ACCOUNT-Felder → 10-stellig mit fuehrenden Nullen (str(x).zfill(10))

=== CODING-STANDARDS ===
- Python: async/await mit FastAPI, Pydantic-Models, SQLAlchemy ORM
- JavaScript: Vanilla JS, keine Bibliotheken ausser SheetJS/XLSX fuer Excel
- HTML: Dark-Theme mit CSS-Variablen (--bg:#0d1117, --accent:#1f6feb, --ok:#10b981)
- API-Referenz: AP (KR-Buchungen), AP-Referenz aus invoice_records.REF_DOC_NO

=== ANTWORTFORMAT ===
- Antworte auf Deutsch, ausser der Benutzer fragt auf Englisch
- Code-Bloecke immer mit Sprache markieren (```python, ```javascript, ```html)
- Sei praezise und direkt; erklaere nur was gefragt wird
"""


def _ollama_request(path: str, payload: dict, stream: bool = False):
    """Einfacher HTTP-Request an Ollama (kein requests-Paket noetig)."""
    url  = OLLAMA_BASE + path
    data = _json_ai.dumps(payload).encode()
    req  = urllib.request.Request(url, data=data,
                                   headers={"Content-Type": "application/json"},
                                   method="POST")
    try:
        resp = urllib.request.urlopen(req, timeout=120)
        return resp
    except urllib.error.URLError as e:
        raise HTTPException(503, f"Ollama nicht erreichbar ({OLLAMA_BASE}): {e.reason}")


def _rag_available() -> bool:
    try:
        import chromadb  # noqa
        import sentence_transformers  # noqa
        return True
    except ImportError:
        return False


# ── GET /ai/status ────────────────────────────────────────────────────────────
@app.get("/ai/status", tags=["AI-Offline"])
def ai_status():
    """Ollama-Verbindung + RAG-Status pruefen."""
    # Ollama pruefen
    ollama_ok = False
    ollama_models = []
    try:
        req  = urllib.request.Request(OLLAMA_BASE + "/api/tags", method="GET")
        resp = urllib.request.urlopen(req, timeout=4)
        data = _json_ai.loads(resp.read())
        ollama_models = [m["name"] for m in data.get("models", [])]
        ollama_ok = True
    except Exception as e:
        ollama_error = str(e)

    # RAG-Status
    rag_status = {"available": False, "reason": "chromadb/sentence-transformers nicht installiert"}
    if _rag_available():
        try:
            from ai_rag import get_rag
            rag_status = get_rag().status()
            rag_status["available"] = rag_status.get("ready", False)
        except Exception as e:
            rag_status = {"available": False, "reason": str(e)}

    return {
        "ollama": {
            "ok": ollama_ok,
            "base_url": OLLAMA_BASE,
            "models": ollama_models,
        },
        "rag": rag_status,
    }


# ── GET /ai/models ────────────────────────────────────────────────────────────
@app.get("/ai/models", tags=["AI-Offline"])
def ai_models():
    """Listet installierte Ollama-Modelle auf."""
    try:
        req  = urllib.request.Request(OLLAMA_BASE + "/api/tags", method="GET")
        resp = urllib.request.urlopen(req, timeout=6)
        data = _json_ai.loads(resp.read())
        return {"models": data.get("models", [])}
    except urllib.error.URLError as e:
        raise HTTPException(503, f"Ollama nicht erreichbar: {e}")


# ── GET /ai/skills ────────────────────────────────────────────────────────────
@app.get("/ai/skills", tags=["AI-Offline"])
def ai_skills_list():
    """Listet verfuegbare Skill-Prompts aus orchestrator/ai_skills/ auf."""
    AI_SKILLS_DIR.mkdir(parents=True, exist_ok=True)
    skills = []
    for f in sorted(AI_SKILLS_DIR.glob("*.md")):
        # Ersten Frontmatter-Block und ersten H1-Titel lesen
        try:
            lines = f.read_text(encoding="utf-8").splitlines()
            name = f.stem
            title = name
            description = ""
            for line in lines:
                if line.startswith("# "):
                    title = line[2:].strip()
                    break
            # description aus Frontmatter
            in_fm = False
            for line in lines:
                if line.strip() == "---":
                    in_fm = not in_fm
                    continue
                if in_fm and line.startswith("description:"):
                    description = line[12:].strip().strip('"')
                    break
            skills.append({"id": name, "title": title, "description": description})
        except Exception:
            continue
    return {"skills": skills}


@app.get("/ai/skills/{skill_id}", tags=["AI-Offline"])
def ai_skill_content(skill_id: str):
    """Gibt den Prompt-Inhalt eines Skills zurueck (Frontmatter wird entfernt)."""
    if ".." in skill_id or "/" in skill_id or "\\" in skill_id:
        raise HTTPException(400, "Ungueltige skill_id")
    fpath = AI_SKILLS_DIR / f"{skill_id}.md"
    if not fpath.exists():
        raise HTTPException(404, f"Skill '{skill_id}' nicht gefunden")
    raw = fpath.read_text(encoding="utf-8")
    content = raw
    if raw.startswith("---"):
        end = raw.find("---", 3)
        if end != -1:
            content = raw[end + 3:].lstrip("\n")
    return {"id": skill_id, "content": content, "raw": raw}


@app.post("/ai/skills", tags=["AI-Offline"], status_code=201)
def ai_skill_create(body: dict = Body(...)):
    """
    Legt einen neuen Skill an oder ueberschreibt einen bestehenden.
    Body: { "id": "mein-skill", "title": "Mein Skill", "description": "...", "content": "..." }
    """
    skill_id    = (body.get("id") or "").strip().lower()
    title       = (body.get("title") or "").strip()
    description = (body.get("description") or "").strip()
    content     = (body.get("content") or "").strip()

    if not skill_id:
        raise HTTPException(400, "id fehlt")
    if not title:
        raise HTTPException(400, "title fehlt")
    if not content:
        raise HTTPException(400, "content fehlt")
    # Nur sichere Dateinamen erlauben
    import re as _re
    if not _re.match(r'^[a-z0-9_\-]+$', skill_id):
        raise HTTPException(400, "id darf nur Kleinbuchstaben, Zahlen, - und _ enthalten")

    AI_SKILLS_DIR.mkdir(parents=True, exist_ok=True)
    fpath = AI_SKILLS_DIR / f"{skill_id}.md"

    # Datei mit Frontmatter schreiben
    fm = f"---\nname: {skill_id}\ndescription: \"{description}\"\n---\n\n# {title}\n\n{content}\n"
    fpath.write_text(fm, encoding="utf-8")
    return {"ok": True, "id": skill_id, "file": str(fpath)}


@app.delete("/ai/skills/{skill_id}", status_code=204, tags=["AI-Offline"])
def ai_skill_delete(skill_id: str):
    """Loescht einen Skill."""
    if ".." in skill_id or "/" in skill_id or "\\" in skill_id:
        raise HTTPException(400, "Ungueltige skill_id")
    fpath = AI_SKILLS_DIR / f"{skill_id}.md"
    if not fpath.exists():
        raise HTTPException(404, f"Skill '{skill_id}' nicht gefunden")
    fpath.unlink()
    return Response(status_code=204)


# ── POST /ai/index ────────────────────────────────────────────────────────────
@app.post("/ai/index", tags=["AI-Offline"])
def ai_index(body: dict = Body(default={})):
    """
    Indexiert die YCONN-Codebasis in ChromaDB.
    body: { "force": false }  →  force=true erzwingt Neu-Indexierung aller Dateien
    """
    if not _rag_available():
        raise HTTPException(503, "chromadb oder sentence-transformers nicht installiert. "
                                 "Bitte install_ai.bat ausfuehren.")
    from ai_rag import get_rag
    force = body.get("force", False)
    try:
        result = get_rag().index_codebase(force=force)
        return {"ok": True, **result}
    except Exception as e:
        raise HTTPException(500, str(e))


# ── POST /ai/chat ─────────────────────────────────────────────────────────────
@app.post("/ai/chat", tags=["AI-Offline"])
async def ai_chat(body: dict = Body(...)):
    """
    Chat mit dem lokalen LLM via Ollama.
    Unterstuetzt optionalen RAG-Kontext aus der YCONN-Codebasis.

    Body:
    {
      "model":    "qwen2.5-coder:7b",
      "messages": [{"role":"user","content":"..."}],
      "use_rag":  true,
      "stream":   true
    }
    """
    model     = body.get("model", "qwen2.5-coder:7b")
    messages  = body.get("messages", [])
    use_rag   = body.get("use_rag", True)
    do_stream = body.get("stream", True)
    skill_id  = body.get("skill_id", "")   # optionaler Skill-Prompt

    if not messages:
        raise HTTPException(400, "messages fehlt")

    # Letzten User-Message fuer RAG-Suche extrahieren
    last_user = next(
        (m["content"] for m in reversed(messages) if m.get("role") == "user"),
        ""
    )

    # RAG-Kontext aufbauen
    rag_context = ""
    if use_rag and _rag_available() and last_user:
        try:
            from ai_rag import get_rag
            rag_context = get_rag().build_context(last_user, k=5)
        except Exception as e:
            log.warning("RAG-Suche fehlgeschlagen: %s", e)

    # Skill-Prompt laden (wenn angegeben)
    skill_prompt = ""
    if skill_id:
        skill_path = AI_SKILLS_DIR / f"{skill_id}.md"
        if skill_path.exists():
            raw = skill_path.read_text(encoding="utf-8")
            # Frontmatter entfernen
            if raw.startswith("---"):
                end = raw.find("---", 3)
                if end != -1:
                    raw = raw[end + 3:].lstrip("\n")
            skill_prompt = raw

    # Systemprompt zusammensetzen:
    # Skill-Prompt (Persona) + YCONN-Regeln + RAG-Kontext
    if skill_prompt:
        system_content = skill_prompt + "\n\n---\n\n" + _YCONN_SYSTEM
    else:
        system_content = _YCONN_SYSTEM
    if rag_context:
        system_content += "\n\n" + rag_context

    # Nachrichten fuer Ollama aufbauen
    ollama_messages = [{"role": "system", "content": system_content}] + messages

    payload = {
        "model":    model,
        "messages": ollama_messages,
        "stream":   do_stream,
        "options": {
            "temperature": 0.2,   # niedrig → deterministisch fuer Code
            "num_ctx":     8192,
        },
    }

    if do_stream:
        # Streaming via SSE
        def generate():
            try:
                resp = _ollama_request("/api/chat", payload, stream=True)
                for line in resp:
                    line = line.strip()
                    if not line:
                        continue
                    try:
                        chunk = _json_ai.loads(line)
                        # Ollama-Fehler abfangen (z.B. Modell nicht installiert)
                        if "error" in chunk:
                            yield f"data: {_json_ai.dumps({'error': chunk['error']})}\n\n"
                            yield "data: [DONE]\n\n"
                            break
                        delta = chunk.get("message", {}).get("content", "")
                        if delta:
                            yield f"data: {_json_ai.dumps({'content': delta})}\n\n"
                        if chunk.get("done"):
                            yield "data: [DONE]\n\n"
                            break
                    except _json_ai.JSONDecodeError:
                        continue
            except HTTPException as e:
                yield f"data: {_json_ai.dumps({'error': e.detail})}\n\n"
            except Exception as e:
                yield f"data: {_json_ai.dumps({'error': str(e)})}\n\n"

        return StreamingResponse(generate(), media_type="text/event-stream",
                                 headers={"Cache-Control": "no-cache",
                                          "X-Accel-Buffering": "no"})
    else:
        # Nicht-Streaming
        resp = _ollama_request("/api/chat", payload)
        data = _json_ai.loads(resp.read())
        return {
            "content": data.get("message", {}).get("content", ""),
            "model":   data.get("model"),
            "done":    data.get("done", True),
        }



# ══════════════════════════════════════════════════════════════════════════════
# REISEKOSTEN – Kreditkarten-Abrechnung / SAP-Buchung
# ══════════════════════════════════════════════════════════════════════════════

class Reisekosten(Base):
    """Einzelne Reisekosten-Position aus Kreditkartenabrechnung."""
    __tablename__ = "reisekosten"
    id:               Mapped[int]   = mapped_column(primary_key=True)
    # Aus PDF
    mitarbeiter:      Mapped[str]   = mapped_column(String(128), default="")
    kreditkarte:      Mapped[str]   = mapped_column(String(32),  default="")
    umsatzdatum:      Mapped[str]   = mapped_column(String(12),  default="")
    buchungsdatum:    Mapped[str]   = mapped_column(String(12),  default="")
    zahlungsempfaenger: Mapped[str] = mapped_column(Text,        default="")
    betrag_orig:      Mapped[float] = mapped_column(default=0.0)
    waers_orig:       Mapped[str]   = mapped_column(String(4),   default="EUR")
    kurs:             Mapped[float] = mapped_column(default=1.0)
    betrag_eur:       Mapped[float] = mapped_column(default=0.0)
    # SAP-Buchungsfelder (entspricht Excel-Template)
    doc_date:         Mapped[str]   = mapped_column(String(12),  default="")
    doc_nr:           Mapped[str]   = mapped_column(String(32),  default="")
    zuordnung:        Mapped[str]   = mapped_column(String(64),  default="")
    entgelt:          Mapped[str]   = mapped_column(Text,        default="")
    periode:          Mapped[int]   = mapped_column(default=0)
    mwst:             Mapped[int]   = mapped_column(default=0)
    waers:            Mapped[str]   = mapped_column(String(4),   default="EUR")
    konto:            Mapped[str]   = mapped_column(String(20),  default="685200")
    gegenkonto:       Mapped[str]   = mapped_column(String(20),  default="")
    kostenstelle:     Mapped[str]   = mapped_column(String(20),  default="")
    # Status
    status:           Mapped[str]   = mapped_column(String(16),  default="offen")
    sap_belegnr:      Mapped[str]   = mapped_column(String(32),  default="")
    sap_bukrs:        Mapped[str]   = mapped_column(String(8),   default="0435")
    sap_gjahr:        Mapped[str]   = mapped_column(String(4),   default="")
    # Metadaten
    pdf_datei:        Mapped[str]   = mapped_column(String(256), default="")
    erstellt_am:      Mapped[str]   = mapped_column(String(32),  default="")
    erstellt_von:     Mapped[str]   = mapped_column(String(64),  default="")


# ── Migration: Tabelle anlegen falls nicht vorhanden ─────────────────────────
try:
    import sqlite3 as _rk_sq
    _rk_db = DATABASE_URL.replace("sqlite:///", "")
    _rk_con = _rk_sq.connect(_rk_db, timeout=5)
    _rk_con.execute("""
        CREATE TABLE IF NOT EXISTS reisekosten (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mitarbeiter TEXT DEFAULT '', kreditkarte TEXT DEFAULT '',
            umsatzdatum TEXT DEFAULT '', buchungsdatum TEXT DEFAULT '',
            zahlungsempfaenger TEXT DEFAULT '',
            betrag_orig REAL DEFAULT 0.0, waers_orig TEXT DEFAULT 'EUR',
            kurs REAL DEFAULT 1.0, betrag_eur REAL DEFAULT 0.0,
            doc_date TEXT DEFAULT '', doc_nr TEXT DEFAULT '',
            zuordnung TEXT DEFAULT '', entgelt TEXT DEFAULT '',
            periode INTEGER DEFAULT 0, mwst INTEGER DEFAULT 0,
            waers TEXT DEFAULT 'EUR', konto TEXT DEFAULT '685200',
            gegenkonto TEXT DEFAULT '', kostenstelle TEXT DEFAULT '',
            status TEXT DEFAULT 'offen', sap_belegnr TEXT DEFAULT '',
            sap_bukrs TEXT DEFAULT '0435', sap_gjahr TEXT DEFAULT '',
            pdf_datei TEXT DEFAULT '', erstellt_am TEXT DEFAULT '',
            erstellt_von TEXT DEFAULT ''
        )
    """)
    _rk_con.commit()
    _rk_con.close()
    log.info("Reisekosten-Tabelle bereit.")
except Exception as _rk_ex:
    log.warning("Reisekosten-Migration fehlgeschlagen: %s", _rk_ex)


# ── Pydantic-Schemas ──────────────────────────────────────────────────────────
class ReisekostenIn(BaseModel):
    mitarbeiter:        str   = ""
    kreditkarte:        str   = ""
    umsatzdatum:        str   = ""
    buchungsdatum:      str   = ""
    zahlungsempfaenger: str   = ""
    betrag_orig:        float = 0.0
    waers_orig:         str   = "EUR"
    kurs:               float = 1.0
    betrag_eur:         float = 0.0
    doc_date:           str   = ""
    doc_nr:             str   = ""
    zuordnung:          str   = ""
    entgelt:            str   = ""
    periode:            int   = 0
    mwst:               int   = 0
    waers:              str   = "EUR"
    konto:              str   = "685200"
    gegenkonto:         str   = ""
    kostenstelle:       str   = ""
    status:             str   = "offen"
    sap_bukrs:          str   = "0435"
    pdf_datei:          str   = ""
    erstellt_von:       str   = ""


class ReisekostenOut(ReisekostenIn):
    id:          int
    sap_belegnr: str = ""
    sap_gjahr:   str = ""
    erstellt_am: str = ""
    model_config = {"from_attributes": True}


# ── Hilfsfunktion: PDF parsen ─────────────────────────────────────────────────
def _parse_reisekosten_pdf(pdf_bytes: bytes, filename: str) -> dict:
    """
    Extrahiert Transaktionen aus einer deutschen Kreditkarten-PDF-Abrechnung.
    Erkennt: Kartennummer, Inhaber, sowie Tabelle mit Umsatzdatum/Buchungsdatum/
    Zahlungsempfänger/Betrag+Währung/Kurs/Betrag/EUR.
    Filtert Saldozeilen und Lastschriften heraus.
    """
    import pdfplumber, re, io

    meta = {"kartennummer": "", "inhaber": "", "filename": filename}
    transactions = []
    # G-21 (2026-10-09): Summenabgleich gegen den Abrechnungssaldo lt. PDF -
    # sammelt ALLE erkannten Zeilen (auch die per skip_keywords ausgefilterten,
    # z.B. Jahresentgelt/Einzahlung Guthaben/Saldo-Zeilen), damit sich pruefen
    # laesst, ob pdfplumber wirklich jede Zeile der Tabelle gefunden hat.
    all_rows = []
    statement_total = None
    # G-124 (2026-11-04): Anfangssaldo (Saldo-Übertrag aus der Vorperiode, Zeile
    # "Abrechnungssaldo vom DD.MM.YYYY  -X,XX") getrennt vom Endsaldo erfasst,
    # damit der Summenabgleich beide Salden korrekt einbezieht statt nur den
    # Endsaldo gegen die Zeilensumme zu pruefen (siehe lines_match unten).
    anfangssaldo = None

    skip_keywords = [
        "abrechnungssaldo", "lastschrifteinzug", "verfügungsrahmen",
        "kartennummer", "karteninhaber", "zu zahlender", "übertrag",
        "saldo", "gutschrift steuer", "jahresentgelt",
        # G-18 (2026-10-07): "Einzahlung Guthaben" ist eine Guthaben-Aufladung der
        # Kreditkarte durch das Unternehmen, keine Reisekosten-Ausgabe - raus damit.
        "einzahlung", "guthaben",
    ]

    def clean_num(s: str) -> float:
        if not s:
            return 0.0
        s = s.strip().replace("\xa0", "").replace(" ", "")
        s = s.replace(".", "").replace(",", ".")
        try:
            return float(s)
        except ValueError:
            return 0.0

    def parse_de_date(s: str) -> str:
        """Normalisiert DD.M.YYYY → YYYY-MM-DD (ISO)."""
        if not s:
            return ""
        m = re.match(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", s.strip())
        if m:
            return f"{m.group(3)}-{m.group(2).zfill(2)}-{m.group(1).zfill(2)}"
        return s.strip()

    date_re = re.compile(r"^\d{1,2}\.\d{1,2}\.\d{4}$")

    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        full_text = "\n".join(p.extract_text() or "" for p in pdf.pages)

        # Kartennummer + Inhaber aus Text
        # Das Commerzbank-Format hat Labels und Werte je in einer gemeinsamen Zeile:
        #   Zeile N:   "Kartennummer  Karteninhaber/in  Verfügungsrahmen"
        #   Zeile N+1: "552757******6890  BJOERN ANDREAS BODENSTEIN  1000 EUR"
        # Alternativ: Labels und Werte je einzeln untereinander.
        lines = [l.strip() for l in full_text.splitlines()]

        # Abrechnungssaldo (Gesamtsumme lt. PDF) fuer den Summenabgleich.
        # G-124: Es gibt im Commerzbank-Format zwei "Abrechnungssaldo"-Zeilen:
        #   "Abrechnungssaldo vom DD.MM.YYYY  -X,XX"  -> Anfangssaldo (Vorperiode)
        #   "Abrechnungssaldo  -Y,YY"                 -> Endsaldo (diese Periode)
        # anfangssaldo_re matcht NUR die "vom DATE"-Zeile, endsaldo_re (wie bisher
        # total_re) matcht die "vom DATE"-Zeile NICHT (das Wort "vom" blockt die
        # Zahlengruppe direkt nach "abrechnungssaldo"), sondern nur die
        # Endsaldo-Zeile - genau das vorherige (korrekte) Verhalten von total_re.
        anfangssaldo_re = re.compile(
            r"abrechnungssaldo\s+vom\s+[\d.]+\s+(-?[\d.,]+)", re.IGNORECASE
        )
        endsaldo_re = re.compile(r"abrechnungssaldo\s+(-?[\d.,]+)", re.IGNORECASE)
        for l in lines:
            if anfangssaldo is None:
                m_anfang = anfangssaldo_re.search(l)
                if m_anfang:
                    anfangssaldo = clean_num(m_anfang.group(1))
                    continue
            if statement_total is None:
                m_total = endsaldo_re.search(l)
                if m_total:
                    statement_total = clean_num(m_total.group(1))
            if anfangssaldo is not None and statement_total is not None:
                break

        kn_re   = re.compile(r"([\d][\d*\s\-]{6,}[\d])")   # Kartennummer-Muster
        eur_re  = re.compile(r"\d[\d.,]+\s*EUR\s*$")        # Verfügungsrahmen am Ende

        for i, l in enumerate(lines):
            ll = l.lower()
            # Beide Labels in einer Zeile → Wert-Zeile N+1 aufteilen
            if "kartennummer" in ll and "karteninhaber" in ll:
                for j in range(i + 1, min(i + 4, len(lines))):
                    nxt = lines[j]
                    if not nxt or any(kw in nxt.lower() for kw in ("umsatzdatum", "buchungsdatum")):
                        continue
                    # Verfügungsrahmen am Ende abschneiden (z.B. "1000 EUR")
                    nxt_clean = eur_re.sub("", nxt).strip()
                    # Kartennummer: führende Folge von Ziffern+Sternen
                    kn_m = kn_re.match(nxt_clean)
                    if kn_m:
                        kn_raw = kn_m.group(1).strip()
                        meta["kartennummer"] = kn_raw
                        rest = nxt_clean[kn_m.end():].strip()
                        if rest:
                            meta["inhaber"] = rest
                    break

            # Label "Kartennummer" allein in einer Zeile → Wert nächste Zeile
            elif "kartennummer" in ll and not meta["kartennummer"]:
                for j in range(i + 1, min(i + 4, len(lines))):
                    nxt = lines[j]
                    if nxt and not any(kw in nxt.lower() for kw in ("karteninhaber", "verfügungsrahmen", "umsatz")):
                        meta["kartennummer"] = re.sub(r"\s+", " ", nxt).strip()
                        break

            # Label "Karteninhaber" allein in einer Zeile → Wert nächste Zeile
            elif "karteninhaber" in ll and not meta["inhaber"]:
                for j in range(i + 1, min(i + 4, len(lines))):
                    nxt = lines[j]
                    if nxt and not any(kw in nxt.lower() for kw in ("kartennummer", "verfügungsrahmen", "umsatz")):
                        meta["inhaber"] = nxt.strip()
                        break

        for page in pdf.pages:
            # G-17 (2026-10-07): Fix fuer "Import liest nur die erste Seite".
            # Ursache: der Fallback weiter unten prüfte den GLOBALEN
            # "transactions"-Sammler ueber ALLE Seiten statt des Ergebnisses
            # der aktuellen Seite. Sobald Seite 1 ueber die Tabellen-Erkennung
            # auch nur eine Zeile lieferte, war "transactions" ab da nie mehr
            # leer - der Zeilen-Fallback griff dann fuer KEINE Folgeseite mehr,
            # selbst wenn pdfplumber auf einer Folgeseite (haeufig bei
            # Fortsetzungs-Tabellen ohne eigene Rahmenlinien/Kopfzeile) gar
            # keine Tabelle erkannte. Ergebnis: alle Transaktionen ab Seite 2
            # wurden lautlos verworfen. Fix: pro Seite in "page_transactions"
            # sammeln und NUR anhand dieser Seite entscheiden, ob der
            # Zeilen-Fallback fuer sie noetig ist; erst danach in den
            # globalen Sammler uebernehmen.
            page_transactions = []
            page_all_rows = []

            # Tabellen-Extraktion mit pdfplumber
            tables = page.extract_tables()
            for table in tables:
                for row in table:
                    if not row:
                        continue
                    cells = [str(c or "").strip() for c in row]
                    # Mindestens 4 Zellen, erste Zelle sieht nach Datum aus
                    if len(cells) < 4:
                        continue
                    if not date_re.match(cells[0]):
                        continue
                    row_text = " ".join(cells).lower()
                    excluded = any(kw in row_text for kw in skip_keywords)

                    umsatz_dt  = parse_de_date(cells[0])
                    buchung_dt = parse_de_date(cells[1]) if len(cells) > 1 else ""
                    zahlungsemp = cells[2] if len(cells) > 2 else ""
                    # Betrag EUR ist letzte numerische Spalte
                    betrag_eur = 0.0
                    kurs       = 1.0
                    waers_orig = "EUR"
                    betrag_orig = 0.0

                    # Letztes Element: Betrag/EUR
                    for c in reversed(cells[3:]):
                        v = clean_num(c)
                        if v != 0.0:
                            betrag_eur = v
                            break
                    # Vorletztes: Kurs oder Orig-Betrag+Währung
                    remaining = [c for c in cells[3:] if clean_num(c) != betrag_eur or c == ""]
                    if remaining:
                        for c in reversed(remaining):
                            v = clean_num(c)
                            if v != 0.0:
                                kurs = v
                                break
                        # Währung aus verbleibenden Zellen
                        for c in cells[3:]:
                            m_cur = re.search(r"\b([A-Z]{3})\b", c)
                            if m_cur and m_cur.group(1) != "EUR":
                                waers_orig = m_cur.group(1)
                                break

                    # Mehrzeilige Beschreibungen zusammenführen
                    zahlungsemp = re.sub(r"\s+", " ", zahlungsemp).strip()

                    tx = {
                        "umsatzdatum":       umsatz_dt,
                        "buchungsdatum":     buchung_dt,
                        "zahlungsempfaenger": zahlungsemp,
                        "betrag_eur":        betrag_eur,
                        "betrag_orig":       betrag_orig if betrag_orig else betrag_eur,
                        "waers_orig":        waers_orig,
                        "kurs":              kurs,
                    }
                    page_all_rows.append(tx)
                    if not excluded:
                        page_transactions.append(tx)

            # Fallback: Zeilenbasiertes Parsing wenn DIESE Seite keine Tabellen lieferte
            if not page_transactions:
                for line in (page.extract_text() or "").splitlines():
                    parts = line.strip().split()
                    if len(parts) < 3:
                        continue
                    if not date_re.match(parts[0]):
                        continue
                    row_text = line.lower()
                    excluded = any(kw in row_text for kw in skip_keywords)
                    # Letztes Token als Betrag
                    try:
                        betrag_eur = clean_num(parts[-1])
                        if betrag_eur == 0.0:
                            continue
                        umsatz_dt  = parse_de_date(parts[0])
                        buchung_dt = parse_de_date(parts[1]) if date_re.match(parts[1]) else ""
                        start_desc = 2 if date_re.match(parts[1]) else 1
                        zahlungsemp = " ".join(parts[start_desc:-1])
                        tx = {
                            "umsatzdatum":       umsatz_dt,
                            "buchungsdatum":     buchung_dt,
                            "zahlungsempfaenger": zahlungsemp,
                            "betrag_eur":        betrag_eur,
                            "betrag_orig":       betrag_eur,
                            "waers_orig":        "EUR",
                            "kurs":              1.0,
                        }
                        page_all_rows.append(tx)
                        if not excluded:
                            page_transactions.append(tx)
                    except Exception:
                        continue

            transactions.extend(page_transactions)
            all_rows.extend(page_all_rows)

    # Summenabgleich: Anfangssaldo (Vorperiode) + Summe ALLER erkannten Zeilen
    # (auch ausgefilterte, z.B. der Lastschrifteinzug der Vorperiode) muss den
    # Endsaldo lt. PDF ergeben. G-124 (2026-11-04): vorher wurde nur die
    # Zeilensumme gegen den Endsaldo geprueft, OHNE den Anfangssaldo einzu-
    # beziehen - das ergab einen systematischen Fehlbetrag in genau Hoehe des
    # Anfangssaldos, weil der Lastschrifteinzug (Rueckzahlung der Vorperiode)
    # in der Zeilensumme steckt, der dazugehoerige Anfangssaldo aber nicht.
    sum_all_lines = round(sum(r["betrag_eur"] for r in all_rows), 2)
    sum_transactions = round(sum(t["betrag_eur"] for t in transactions), 2)
    meta["anfangssaldo"] = anfangssaldo
    meta["endsaldo"] = statement_total
    meta["statement_total"] = statement_total
    meta["sum_all_lines"] = sum_all_lines
    meta["sum_transactions"] = sum_transactions
    meta["lines_match"] = (
        abs((anfangssaldo or 0.0) + sum_all_lines - statement_total) < 0.01
        if statement_total is not None else None
    )

    return {"meta": meta, "transactions": transactions}


# ── Endpoints ─────────────────────────────────────────────────────────────────

@app.post("/reisekosten/parse-pdf", tags=["Reisekosten"])
async def reisekosten_parse_pdf(file: UploadFile = File(...), db: Session = Depends(get_db)):
    """PDF-Kreditkartenabrechnung hochladen und Transaktionen extrahieren."""
    if not file.filename.lower().endswith(".pdf"):
        raise HTTPException(400, "Nur PDF-Dateien werden akzeptiert.")
    pdf_bytes = await file.read()
    try:
        result = _parse_reisekosten_pdf(pdf_bytes, file.filename)
    except Exception as ex:
        log.error("PDF-Parse Fehler: %s", ex, exc_info=True)
        raise HTTPException(500, f"PDF konnte nicht gelesen werden: {ex}")

    # Pruefen, ob eine Datei mit demselben Namen bereits importiert wurde.
    existing = db.query(Reisekosten).filter(Reisekosten.pdf_datei.ilike(file.filename)).all()
    result["meta"]["duplicate_filename"] = bool(existing)
    if existing:
        result["meta"]["duplicate_count"] = len(existing)
        timestamps = sorted(e.erstellt_am for e in existing if e.erstellt_am)
        result["meta"]["duplicate_first_imported"] = timestamps[0] if timestamps else ""

    return result


@app.get("/reisekosten/", response_model=List[ReisekostenOut], tags=["Reisekosten"])
def list_reisekosten(
    status: str = "",
    mitarbeiter: str = "",
    db: Session = Depends(get_db),
):
    q = db.query(Reisekosten)
    if status:
        q = q.filter(Reisekosten.status == status)
    if mitarbeiter:
        q = q.filter(Reisekosten.mitarbeiter.ilike(f"%{mitarbeiter}%"))
    return q.order_by(Reisekosten.id.desc()).all()


def _next_reisekosten_docnr(db: Session, prefix: str = ""):
    """
    Ermittelt die naechste freie Reisekosten-Belegnummer.
    Format: {prefix}{JJ}{SEQ:03d}  z.B. "01608" + "26" + "001" -> "0160826001"
    prefix leer -> globale Einstellung 'docnr_prefix' (Tabelle reisekosten_settings),
    Standardwert "01608" falls dort nichts hinterlegt ist.
    SEQ = hoechste bereits vergebene laufende Nummer fuer Prefix+Jahr + 1.
    Rueckgabe: (doc_nr, prefix, seq)
    """
    from datetime import datetime as _dt
    import re as _re

    if not prefix:
        setting = db.query(ReisekostenSettings).filter(
            ReisekostenSettings.key == "docnr_prefix"
        ).first()
        prefix = (setting.value.strip() if setting and setting.value else "") or "01608"

    yy = _dt.now().strftime("%y")
    pattern = f"{prefix}{yy}"
    existing = db.query(Reisekosten.doc_nr).filter(
        Reisekosten.doc_nr.like(f"{pattern}%")
    ).all()
    seq = 0
    num_re = _re.compile(rf"^{_re.escape(pattern)}(\d+)$")
    for (dn,) in existing:
        m = num_re.match(dn or "")
        if m:
            seq = max(seq, int(m.group(1)))
    return f"{pattern}{seq + 1:03d}", prefix, seq + 1


@app.post("/reisekosten/", response_model=List[ReisekostenOut], status_code=201, tags=["Reisekosten"])
def create_reisekosten(items: List[ReisekostenIn], response: Response, db: Session = Depends(get_db)):
    """
    Mehrere Reisekosten-Positionen auf einmal speichern.
    Sicherheitsnetz gegen doppelten PDF-Import: Positionen, die bereits mit
    demselben Dateinamen (pdf_datei) UND denselben Belegdaten (Karte/Mitarbeiter +
    Umsatzdatum + Zahlungsempfaenger + Betrag) vorhanden sind, werden uebersprungen.
    Anzahl der uebersprungenen Duplikate steht im Response-Header 'X-Duplicates-Skipped'.

    G-21 (2026-10-09): Bugfix nach Nutzer-Meldung - eine Kreditkartenabrechnung
    kann echte, getrennte Buchungen mit IDENTISCHEM Betrag/Datum/Text enthalten
    (z.B. zwei Hotelbuchungen am selben Tag zum selben Preis, siehe Screenshot
    "HOLIDAY INN CALAIS" 2x -434,34 am 18.9.2026). Die bisherige Logik hat
    bereits akzeptierte Positionen sofort selbst zur Duplikat-Sperre
    hinzugefuegt ("verhindert auch Duplikate innerhalb desselben Imports") -
    dadurch wurde die zweite, echte Position desselben Imports faelschlich
    uebersprungen. Fix: Duplikat-Schutz zaehlt jetzt mit einem Counter, wie
    oft eine Signatur BEREITS IN DER DB vorkommt, und erlaubt pro Import
    genau so viele neue Positionen mit derselben Signatur, wie dort noch
    NICHT vorhanden sind. Ein kompletter Doppel-Import derselben Datei wird
    weiterhin vollstaendig uebersprungen, echte Mehrfach-Positionen innerhalb
    eines neuen Imports werden jetzt aber alle uebernommen. Der Summenabgleich
    in _parse_reisekosten_pdf (meta.lines_match) dient als zusaetzliches
    Sicherheitsnetz, um einen durch die PDF-Extraktion tatsaechlich
    verlorenen Positionseintrag zu erkennen.
    """
    from collections import Counter
    from datetime import datetime as _dt
    import re as _re2

    def _dup_key(pdf_datei, kreditkarte, mitarbeiter, zuordnung, umsatzdatum, zahlungsempfaenger, betrag_eur):
        ident = (kreditkarte or mitarbeiter or zuordnung or "").strip().lower()
        zahlung = _re2.sub(r"\s+", " ", (zahlungsempfaenger or "").strip().lower())
        return ((pdf_datei or "").strip().lower(), ident, (umsatzdatum or "").strip(),
                 zahlung, round(float(betrag_eur or 0), 2))

    # Wie oft jede Signatur bereits in der DB existiert (unabhaengig vom
    # Status offen/gebucht) - ein Import darf pro Signatur genau so viele
    # NEUE Positionen anlegen, wie dort noch nicht vorhanden sind.
    existing_counts = Counter()
    for pdf_datei, kreditkarte, mitarbeiter, zuordnung, umsatzdatum, zahlungsempfaenger, betrag_eur in db.query(
        Reisekosten.pdf_datei, Reisekosten.kreditkarte, Reisekosten.mitarbeiter, Reisekosten.zuordnung,
        Reisekosten.umsatzdatum, Reisekosten.zahlungsempfaenger, Reisekosten.betrag_eur,
    ).all():
        existing_counts[_dup_key(pdf_datei, kreditkarte, mitarbeiter, zuordnung, umsatzdatum,
                                   zahlungsempfaenger, betrag_eur)] += 1

    to_create = []
    skipped = 0
    for item in items:
        key = _dup_key(item.pdf_datei, item.kreditkarte, item.mitarbeiter, item.zuordnung,
                        item.umsatzdatum, item.zahlungsempfaenger, item.betrag_eur)
        if existing_counts[key] > 0:
            existing_counts[key] -= 1
            skipped += 1
            continue
        to_create.append(item)

    # Fehlende Doc.Nr. automatisch vergeben: {prefix}{JJ}{SEQ:03d}, z.B. 0160826001
    missing_docnr = [item for item in to_create if not (item.doc_nr or "").strip()]
    if missing_docnr:
        _, doc_prefix, next_seq = _next_reisekosten_docnr(db)
        yy = _dt.now().strftime("%y")
        pattern = f"{doc_prefix}{yy}"
        seq = next_seq - 1
        for item in missing_docnr:
            seq += 1
            item.doc_nr = f"{pattern}{seq:03d}"

    created = []
    for item in to_create:
        data = item.model_dump()
        data["erstellt_am"] = _dt.now().strftime("%Y-%m-%d %H:%M")
        if not data.get("doc_date") and data.get("umsatzdatum"):
            data["doc_date"] = data["umsatzdatum"]
        if not data.get("entgelt") and data.get("zahlungsempfaenger"):
            data["entgelt"] = data["zahlungsempfaenger"][:50]
        if not data.get("periode") and data.get("umsatzdatum"):
            try:
                data["periode"] = int(data["umsatzdatum"][5:7])
            except Exception:
                pass
        r = Reisekosten(**data)
        db.add(r)
        db.flush()
        created.append(r)
    db.commit()
    for r in created:
        db.refresh(r)

    response.headers["X-Duplicates-Skipped"] = str(skipped)
    if skipped:
        log.info("Reisekosten-Import: %d von %d Position(en) als Duplikat uebersprungen.", skipped, len(items))
    return created


@app.put("/reisekosten/{rk_id}", response_model=ReisekostenOut, tags=["Reisekosten"])
def update_reisekosten(rk_id: int, payload: ReisekostenIn, db: Session = Depends(get_db)):
    r = db.get(Reisekosten, rk_id)
    if not r:
        raise HTTPException(404, "Eintrag nicht gefunden.")
    data = payload.model_dump()
    # Doc.Nr. nie mit einem leeren Wert ueberschreiben; fehlt sie weiterhin -> automatisch vergeben.
    new_doc_nr = (data.get("doc_nr") or "").strip()
    if not new_doc_nr:
        new_doc_nr = r.doc_nr or ""
    if not new_doc_nr:
        new_doc_nr, _, _ = _next_reisekosten_docnr(db)
    data["doc_nr"] = new_doc_nr
    for k, v in data.items():
        setattr(r, k, v)
    db.commit()
    db.refresh(r)
    return r


@app.delete("/reisekosten/all", tags=["Reisekosten"])
def delete_all_reisekosten(db: Session = Depends(get_db)):
    """Löscht alle Reisekosten-Einträge (Bulk-Delete)."""
    count = db.query(Reisekosten).delete()
    db.commit()
    return {"ok": True, "deleted": count}


@app.delete("/reisekosten/{rk_id}", tags=["Reisekosten"])
def delete_reisekosten(rk_id: int, db: Session = Depends(get_db)):
    r = db.get(Reisekosten, rk_id)
    if not r:
        raise HTTPException(404, "Eintrag nicht gefunden.")
    db.delete(r)
    db.commit()
    return {"ok": True}


# ═══════════════════════════════════════════════════════════════════════════
# Reisekosten-Konfiguration: Mitarbeiter → Lieferanten-Nr → Kostenstelle
# ═══════════════════════════════════════════════════════════════════════════

class ReisekostenConfig(Base):
    """Mapping Karteninhaber → SAP-Lieferant + Kostenstelle + Doc.Nr.-Präfix."""
    __tablename__ = "reisekosten_config"
    id:             Mapped[int] = mapped_column(primary_key=True)
    mitarbeiter:    Mapped[str] = mapped_column(String(128), default="")
    lieferanten_nr: Mapped[str] = mapped_column(String(32),  default="")
    kostenstelle:   Mapped[str] = mapped_column(String(32),  default="")
    konto:          Mapped[str] = mapped_column(String(20),  default="685200")
    doc_nr_prefix:  Mapped[str] = mapped_column(String(20),  default="")   # z.B. "01608"
    aktiv:          Mapped[int] = mapped_column(default=1)


try:
    import sqlite3 as _rkc_sq
    _rkc_db  = DATABASE_URL.replace("sqlite:///", "")
    _rkc_con = _rkc_sq.connect(_rkc_db, timeout=5)
    _rkc_con.execute("""
        CREATE TABLE IF NOT EXISTS reisekosten_config (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mitarbeiter    TEXT DEFAULT '',
            lieferanten_nr TEXT DEFAULT '',
            kostenstelle   TEXT DEFAULT '',
            konto          TEXT DEFAULT '685200',
            doc_nr_prefix  TEXT DEFAULT '',
            aktiv          INTEGER DEFAULT 1
        )
    """)
    # Migration: Spalte nachrüsten falls Tabelle bereits existiert
    try:
        _rkc_con.execute("ALTER TABLE reisekosten_config ADD COLUMN doc_nr_prefix TEXT DEFAULT ''")
    except Exception:
        pass
    _rkc_con.commit()
    _rkc_con.close()
    log.info("ReisekostenConfig-Tabelle bereit.")
except Exception as _rkc_ex:
    log.warning("ReisekostenConfig-Migration fehlgeschlagen: %s", _rkc_ex)


class ReisekostenConfigIn(BaseModel):
    mitarbeiter:    str = ""
    lieferanten_nr: str = ""
    kostenstelle:   str = ""
    konto:          str = "685200"
    doc_nr_prefix:  str = ""
    aktiv:          int = 1


class ReisekostenConfigOut(ReisekostenConfigIn):
    id: int
    model_config = {"from_attributes": True}


# ── Doc.Nr.-Generator: Format PPPPPJJXXX  (Prefix + 2-stelliges Jahr + 3-stellige Seq.) ──
@app.get("/rk-config/next-doc-nr", tags=["Reisekosten"])
def next_doc_nr(prefix: str = "", db: Session = Depends(get_db)):
    """
    Gibt die nächste freie Dokumentnummer zurück.
    Format: {prefix}{JJ}{SEQ:03d}  z.B. 0160826001
    SEQ = höchste bereits verwendete Nummer für diesen Prefix+Jahr + 1.
    """
    from datetime import datetime as _dt
    import re as _re
    yy = _dt.now().strftime("%y")          # z.B. "26"
    if not prefix:
        # Fallback: globale Einstellung 'docnr_prefix' (Standard "01608")
        setting = db.query(ReisekostenSettings).filter(
            ReisekostenSettings.key == "docnr_prefix"
        ).first()
        prefix = (setting.value.strip() if setting and setting.value else "") or "01608"

    pattern = f"{prefix}{yy}"             # z.B. "0160826"
    # Alle doc_nr die mit pattern beginnen
    existing = db.query(Reisekosten.doc_nr).filter(
        Reisekosten.doc_nr.like(f"{pattern}%")
    ).all()
    seq = 0
    num_re = _re.compile(rf"^{_re.escape(pattern)}(\d+)$")
    for (dn,) in existing:
        m = num_re.match(dn or "")
        if m:
            seq = max(seq, int(m.group(1)))
    next_nr = f"{pattern}{seq + 1:03d}"
    return {"doc_nr": next_nr, "prefix": prefix, "year": yy, "seq": seq + 1}


# Eigenes Prefix /rk-config — vermeidet Konflikt mit /reisekosten/{rk_id}
@app.get("/rk-config", response_model=List[ReisekostenConfigOut], tags=["Reisekosten"])
def list_rk_config(db: Session = Depends(get_db)):
    return db.query(ReisekostenConfig).order_by(ReisekostenConfig.mitarbeiter).all()


@app.post("/rk-config", response_model=ReisekostenConfigOut, status_code=201, tags=["Reisekosten"])
def create_rk_config(payload: ReisekostenConfigIn, db: Session = Depends(get_db)):
    r = ReisekostenConfig(**payload.model_dump())
    db.add(r)
    db.commit()
    db.refresh(r)
    return r


@app.put("/rk-config/{cfg_id}", response_model=ReisekostenConfigOut, tags=["Reisekosten"])
def update_rk_config(cfg_id: int, payload: ReisekostenConfigIn, db: Session = Depends(get_db)):
    r = db.get(ReisekostenConfig, cfg_id)
    if not r:
        raise HTTPException(404, "Konfiguration nicht gefunden.")
    for k, v in payload.model_dump().items():
        setattr(r, k, v)
    db.commit()
    db.refresh(r)
    return r


@app.delete("/rk-config/{cfg_id}", tags=["Reisekosten"])
def delete_rk_config(cfg_id: int, db: Session = Depends(get_db)):
    r = db.get(ReisekostenConfig, cfg_id)
    if not r:
        raise HTTPException(404, "Konfiguration nicht gefunden.")
    db.delete(r)
    db.commit()
    return {"ok": True}


@app.get("/rk-config/lookup", tags=["Reisekosten"])
def lookup_rk_config(mitarbeiter: str = "", db: Session = Depends(get_db)):
    """Gibt ersten aktiven Treffer zurück (case-insensitive Teilstring-Suche)."""
    q = db.query(ReisekostenConfig).filter(ReisekostenConfig.aktiv == 1)
    if mitarbeiter:
        q = q.filter(ReisekostenConfig.mitarbeiter.ilike(f"%{mitarbeiter}%"))
    r = q.first()
    if not r:
        return {}
    return ReisekostenConfigOut.model_validate(r).model_dump()


# ── MWST-Zuordnung: automatische Erkennung anhand Zahlungsempfänger ──────────
class ReisekostenMwstRegel(Base):
    """Suchmuster im Zahlungsempfänger → automatisch zu setzender MWST-Satz (0/7/19)."""
    __tablename__ = "reisekosten_mwst_regeln"
    id:          Mapped[int] = mapped_column(primary_key=True)
    muster:      Mapped[str] = mapped_column(String(128), default="")   # z.B. "LUFTHAN"
    mwst:        Mapped[int] = mapped_column(default=0)                  # 0, 7 oder 19
    bezeichnung: Mapped[str] = mapped_column(String(128), default="")   # optionale Notiz, z.B. "Flüge"
    aktiv:       Mapped[int] = mapped_column(default=1)
    sort_order:  Mapped[int] = mapped_column(default=0)


try:
    import sqlite3 as _rkm_sq
    _rkm_db  = DATABASE_URL.replace("sqlite:///", "")
    _rkm_con = _rkm_sq.connect(_rkm_db, timeout=5)
    _rkm_con.execute("""
        CREATE TABLE IF NOT EXISTS reisekosten_mwst_regeln (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            muster      TEXT DEFAULT '',
            mwst        INTEGER DEFAULT 0,
            bezeichnung TEXT DEFAULT '',
            aktiv       INTEGER DEFAULT 1,
            sort_order  INTEGER DEFAULT 0
        )
    """)
    _rkm_con.commit()
    _rkm_con.close()
    log.info("ReisekostenMwstRegel-Tabelle bereit.")
except Exception as _rkm_ex:
    log.warning("ReisekostenMwstRegel-Migration fehlgeschlagen: %s", _rkm_ex)


class ReisekostenMwstRegelIn(BaseModel):
    muster:      str = ""
    mwst:        int = 0
    bezeichnung: str = ""
    aktiv:       int = 1
    sort_order:  int = 0


class ReisekostenMwstRegelOut(ReisekostenMwstRegelIn):
    id: int
    model_config = {"from_attributes": True}


@app.get("/rk-mwst-regeln", response_model=List[ReisekostenMwstRegelOut], tags=["Reisekosten"])
def list_rk_mwst_regeln(db: Session = Depends(get_db)):
    return db.query(ReisekostenMwstRegel).order_by(
        ReisekostenMwstRegel.sort_order, ReisekostenMwstRegel.id
    ).all()


@app.post("/rk-mwst-regeln", response_model=ReisekostenMwstRegelOut, status_code=201, tags=["Reisekosten"])
def create_rk_mwst_regel(payload: ReisekostenMwstRegelIn, db: Session = Depends(get_db)):
    if not payload.muster.strip():
        raise HTTPException(400, "Suchmuster darf nicht leer sein.")
    if payload.mwst not in (0, 7, 19):
        raise HTTPException(400, "MWST muss 0, 7 oder 19 sein.")
    r = ReisekostenMwstRegel(**payload.model_dump())
    db.add(r)
    db.commit()
    db.refresh(r)
    return r


@app.put("/rk-mwst-regeln/{regel_id}", response_model=ReisekostenMwstRegelOut, tags=["Reisekosten"])
def update_rk_mwst_regel(regel_id: int, payload: ReisekostenMwstRegelIn, db: Session = Depends(get_db)):
    r = db.get(ReisekostenMwstRegel, regel_id)
    if not r:
        raise HTTPException(404, "Regel nicht gefunden.")
    if payload.mwst not in (0, 7, 19):
        raise HTTPException(400, "MWST muss 0, 7 oder 19 sein.")
    for k, v in payload.model_dump().items():
        setattr(r, k, v)
    db.commit()
    db.refresh(r)
    return r


@app.delete("/rk-mwst-regeln/{regel_id}", tags=["Reisekosten"])
def delete_rk_mwst_regel(regel_id: int, db: Session = Depends(get_db)):
    r = db.get(ReisekostenMwstRegel, regel_id)
    if not r:
        raise HTTPException(404, "Regel nicht gefunden.")
    db.delete(r)
    db.commit()
    return {"ok": True}


# ── Steuerkennzeichen: MWST % → SAP-Steuerkennzeichen (konfigurierbar) ───────
class ReisekostenSteuerkennzeichen(Base):
    """Zuordnung MWST-Satz (0/7/19) → SAP-Steuerkennzeichen (z.B. V0/V9/V1)."""
    __tablename__ = "reisekosten_steuerkennzeichen"
    id:       Mapped[int] = mapped_column(primary_key=True)
    mwst:     Mapped[int] = mapped_column(unique=True, default=0)   # 0, 7 oder 19
    sap_code: Mapped[str] = mapped_column(String(8), default="")   # z.B. "V0", "V9", "V1"


try:
    import sqlite3 as _rks_sq
    _rks_db  = DATABASE_URL.replace("sqlite:///", "")
    _rks_con = _rks_sq.connect(_rks_db, timeout=5)
    _rks_con.execute("""
        CREATE TABLE IF NOT EXISTS reisekosten_steuerkennzeichen (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            mwst     INTEGER UNIQUE DEFAULT 0,
            sap_code TEXT DEFAULT ''
        )
    """)
    # Vorbelegung mit den bisherigen (bislang fest im Code stehenden) Werten,
    # falls die Tabelle noch leer ist — ändert nichts an bereits gepflegten Werten.
    for _mwst_seed, _code_seed in ((0, "V0"), (7, "V4"), (19, "V1")):
        _rks_con.execute(
            "INSERT OR IGNORE INTO reisekosten_steuerkennzeichen (mwst, sap_code) VALUES (?, ?)",
            (_mwst_seed, _code_seed)
        )
    _rks_con.commit()
    _rks_con.close()
    log.info("ReisekostenSteuerkennzeichen-Tabelle bereit.")
except Exception as _rks_ex:
    log.warning("ReisekostenSteuerkennzeichen-Migration fehlgeschlagen: %s", _rks_ex)


class ReisekostenSteuerkennzeichenIn(BaseModel):
    mwst:     int = 0
    sap_code: str = ""


class ReisekostenSteuerkennzeichenOut(ReisekostenSteuerkennzeichenIn):
    id: int
    model_config = {"from_attributes": True}


@app.get("/rk-steuerkennzeichen", response_model=List[ReisekostenSteuerkennzeichenOut], tags=["Reisekosten"])
def list_rk_steuerkennzeichen(db: Session = Depends(get_db)):
    return db.query(ReisekostenSteuerkennzeichen).order_by(ReisekostenSteuerkennzeichen.mwst).all()


@app.put("/rk-steuerkennzeichen/{mwst}", response_model=ReisekostenSteuerkennzeichenOut, tags=["Reisekosten"])
def update_rk_steuerkennzeichen(mwst: int, payload: ReisekostenSteuerkennzeichenIn, db: Session = Depends(get_db)):
    if mwst not in (0, 7, 19):
        raise HTTPException(400, "MWST muss 0, 7 oder 19 sein.")
    if not payload.sap_code.strip():
        raise HTTPException(400, "SAP-Steuerkennzeichen darf nicht leer sein.")
    r = db.query(ReisekostenSteuerkennzeichen).filter(ReisekostenSteuerkennzeichen.mwst == mwst).first()
    if not r:
        r = ReisekostenSteuerkennzeichen(mwst=mwst, sap_code=payload.sap_code.strip())
        db.add(r)
    else:
        r.sap_code = payload.sap_code.strip()
    db.commit()
    db.refresh(r)
    return r


def _reisekosten_tax_code(db: "Session", mwst: int) -> str:
    """Liefert das konfigurierte SAP-Steuerkennzeichen für einen MWST-Satz.
    Fallback auf die bisherigen Standardwerte, falls (noch) nichts konfiguriert ist."""
    r = db.query(ReisekostenSteuerkennzeichen).filter(ReisekostenSteuerkennzeichen.mwst == mwst).first()
    if r and r.sap_code:
        return r.sap_code
    return "V0" if mwst == 0 else ("V4" if mwst == 7 else "V1")


# ── Belegnummer-Settings ──────────────────────────────────────────────────────
class ReisekostenSettings(Base):
    """Globale Einstellungen für Reisekosten (key→value)."""
    __tablename__ = "reisekosten_settings"
    id:    Mapped[int] = mapped_column(primary_key=True)
    key:   Mapped[str] = mapped_column(String(64), unique=True)
    value: Mapped[str] = mapped_column(Text, default="")


try:
    import sqlite3 as _rks_sq
    _rks_db  = DATABASE_URL.replace("sqlite:///", "")
    _rks_con = _rks_sq.connect(_rks_db, timeout=5)
    _rks_con.execute("""
        CREATE TABLE IF NOT EXISTS reisekosten_settings (
            id    INTEGER PRIMARY KEY AUTOINCREMENT,
            key   TEXT UNIQUE NOT NULL,
            value TEXT DEFAULT ''
        )
    """)
    # Standardwert eintragen falls noch nicht vorhanden
    _rks_con.execute(
        "INSERT OR IGNORE INTO reisekosten_settings (key, value) VALUES ('docnr_prefix', '01608')"
    )
    _rks_con.commit()
    _rks_con.close()
    log.info("ReisekostenSettings-Tabelle bereit.")
except Exception as _rks_ex:
    log.warning("ReisekostenSettings-Migration fehlgeschlagen: %s", _rks_ex)


@app.get("/rk-settings", tags=["Reisekosten"])
def get_rk_settings(db: Session = Depends(get_db)):
    rows = db.query(ReisekostenSettings).all()
    return {r.key: r.value for r in rows}


@app.post("/rk-settings", tags=["Reisekosten"])
def upsert_rk_settings(payload: dict, db: Session = Depends(get_db)):
    for k, v in payload.items():
        r = db.query(ReisekostenSettings).filter(ReisekostenSettings.key == k).first()
        if r:
            r.value = str(v)
        else:
            db.add(ReisekostenSettings(key=k, value=str(v)))
    db.commit()
    return {"ok": True}


@app.get("/rk-config/next-docnr", tags=["Reisekosten"])
def next_docnr(db: Session = Depends(get_db)):
    """
    Generiert die nächste Belegnummer nach Schema: {prefix}{JJ}{XXX}
    Beispiel: 01608 + 26 + 001 → 0160826001
    Zähler basiert auf vorhandenen doc_nr-Werten im aktuellen Jahrgang.
    """
    from datetime import datetime as _dt
    # Prefix aus Settings lesen
    setting = db.query(ReisekostenSettings).filter(
        ReisekostenSettings.key == "docnr_prefix"
    ).first()
    prefix = setting.value if setting else "01608"
    jj = _dt.now().strftime("%y")          # z.B. "26"
    pattern = f"{prefix}{jj}"             # z.B. "0160826"

    # Höchste laufende Nummer des aktuellen Jahres finden
    from sqlalchemy import func as _func
    rows = db.query(Reisekosten.doc_nr).filter(
        Reisekosten.doc_nr.like(f"{pattern}%")
    ).all()
    max_seq = 0
    for (doc_nr,) in rows:
        if doc_nr and len(doc_nr) > len(pattern):
            try:
                seq = int(doc_nr[len(pattern):])
                if seq > max_seq:
                    max_seq = seq
            except ValueError:
                pass
    next_seq = max_seq + 1
    doc_nr = f"{pattern}{str(next_seq).zfill(3)}"
    return {"doc_nr": doc_nr, "prefix": prefix, "jj": jj, "seq": next_seq}


@app.post("/reisekosten/{rk_id}/book-sap", tags=["Reisekosten"])
def book_reisekosten_sap(rk_id: int, db: Session = Depends(get_db)):
    """
    Einzelne Reisekosten-Position in SAP buchen.
    BAPI_ACC_DOCUMENT_POST: Dr. Konto (685200) / Cr. Kreditoren (Mitarbeiter-Lieferant).
    SAP: SEP 172.28.189.8, Sysnr 06, Mandant 600. Sprache EN.
    """
    r = db.get(Reisekosten, rk_id)
    if not r:
        raise HTTPException(404, "Eintrag nicht gefunden.")
    if r.status == "gebucht":
        raise HTTPException(400, f"Bereits gebucht (Belegnr. {r.sap_belegnr}).")
    if not r.gegenkonto:
        raise HTTPException(400, "GegenKonto (Lieferantennummer) fehlt.")
    if not r.konto:
        raise HTTPException(400, "SAP-Konto fehlt.")
    if not (r.doc_nr or "").strip():
        # Sicherheitsnetz: Doc.Nr. sollte beim Anlegen/Speichern bereits vergeben sein.
        r.doc_nr, _, _ = _next_reisekosten_docnr(db)
        db.commit()
        db.refresh(r)

    from datetime import date as _date
    import json

    sap_auth_local = None
    try:
        from worker.sap_secrets import load_sap_auth
        sap_auth_local = load_sap_auth()
    except Exception:
        pass

    doc_date_str   = r.doc_date or r.umsatzdatum or _date.today().isoformat()
    pstng_date_str = _date.today().isoformat()
    betrag         = abs(r.betrag_eur)
    bukrs          = r.sap_bukrs or "0435"
    username       = (sap_auth_local or {}).get("user", "")

    # Gutschrift/Rückbuchung (negativer Betrag auf der Kreditkartenabrechnung):
    # Buchungsrichtung umkehren — Kreditor im Soll, Aufwand im Haben.
    is_gutschrift = r.betrag_eur < 0
    d_c_gl = "H" if is_gutschrift else "S"   # Aufwand: normal Soll, bei Gutschrift Haben
    d_c_ap = "S" if is_gutschrift else "H"   # Kreditor: normal Haben, bei Gutschrift Soll

    # BAPI-Parameter aufbauen
    doc_header = {
        "DOC_DATE":   doc_date_str,
        "PSTNG_DATE": pstng_date_str,
        "COMP_CODE":  bukrs,
        "DOC_TYPE":   "KR",
        "REF_DOC_NO": r.doc_nr or "",
        "HEADER_TXT": f"Reisekosten {r.mitarbeiter} {r.umsatzdatum}",
        "USERNAME":   username.upper() if username else "",
    }

    vendor_no = r.gegenkonto.lstrip("L").lstrip("l").strip()

    account_gl = [{
        "GL_ACCOUNT":  str(r.konto).strip().zfill(10),
        "D_C":         d_c_gl,        # Soll = Aufwand, bei Gutschrift Haben
        "AMT_DOCCUR":  betrag,
        "COSTCENTER":  r.kostenstelle.replace("-", "").strip() if r.kostenstelle else "",
        "ITEM_TEXT":   (r.entgelt or r.zahlungsempfaenger)[:50],
        "ALLOC_NMBR":  r.zuordnung[:18] if r.zuordnung else "",
        "TAX_CODE":    _reisekosten_tax_code(db, r.mwst),
    }]

    account_ap = [{
        "VENDOR_NO":   vendor_no,
        "D_C":         d_c_ap,        # Haben = Kreditoren, bei Gutschrift Soll
        "AMT_DOCCUR":  betrag,
        "ITEM_TEXT":   (r.entgelt or r.zahlungsempfaenger)[:50],
        "PMNT_BLOCK":  "",
    }]

    curr_amount = [{
        "CURRENCY":    r.waers or "EUR",
        "AMT_DOCCUR":  betrag,
    }]

    bapi_payload = {
        "DOCUMENTHEADER": doc_header,
        "ACCOUNTGL":      account_gl,
        "ACCOUNTPAYABLE": account_ap,
        "CURRENCYAMOUNT": curr_amount,
    }

    # SAP-Aufruf über bestehenden /bapi-Proxy-Endpoint
    import httpx
    try:
        resp = httpx.post(
            "http://127.0.0.1:8000/bapi",
            json=bapi_payload,
            timeout=60,
        )
        resp.raise_for_status()
        result = resp.json()
    except Exception as ex:
        log.error("SAP-Buchung fehlgeschlagen: %s", ex)
        raise HTTPException(502, f"SAP-Verbindungsfehler: {ex}")

    # Ergebnis auswerten
    return_msgs = result.get("RETURN", [])
    errors   = [m for m in return_msgs if m.get("TYPE") in ("E", "A")]
    success  = result.get("OBJECTKEY", "") or result.get("OBJ_KEY", "")
    belnr    = ""
    gjahr    = ""
    if success and len(success) >= 14:
        belnr = success[:10].lstrip("0")
        gjahr = success[10:14]

    if errors:
        msgs = "; ".join(m.get("MESSAGE", "") for m in errors)
        raise HTTPException(422, f"SAP-Fehler: {msgs}")

    r.status      = "gebucht"
    r.sap_belegnr = belnr
    r.sap_gjahr   = gjahr
    db.commit()
    db.refresh(r)
    log.info("Reisekosten %d gebucht: %s/%s", rk_id, belnr, gjahr)

    # MAB Auto-Hook: Reisekosten (Kreditkarten) - Nutzer-Wunsch 2026-10-28
    # "Reisekosten für Kreditkarten - bitte in Status Monatsabschluss
    # ergaenzen". Period aus dem Buchungsdatum (pstng_date_str, YYYY-MM-DD)
    # abgeleitet, da dieses Modul kein separates Perioden-Feld hat.
    try:
        _rk_period = f"{pstng_date_str[5:7]}/{pstng_date_str[0:4]}"
        _mark_monatsabschluss(bukrs, "Reisekosten (Kreditkarten)", _rk_period,
                              "done", username or "system", f"Auto: SAP {belnr}")
    except Exception as _mab_exc:
        log.warning("Reisekosten book-sap: MAB-Hook fehlgeschlagen: %s", _mab_exc)

    # Globale Buchungshistorie (fuer Uebersicht / Buchungshistorie-Seiten,
    # analog zu saveGlobalBooking() in den anderen YCONN-Modulen)
    try:
        with SessionLocal() as _hdb:
            _hdb.add(GlobalBookingEntry(
                module="reisekosten-kreditkarte", bukrs=bukrs, sap_system="SEP",
                doc_date=doc_date_str, yr=gjahr, period=pstng_date_str[5:7],
                belnr=belnr, obj_key=f"{belnr}{gjahr}" if belnr and gjahr else "",
                header_txt=f"Reisekosten (Kreditkarte) {r.mitarbeiter}",
                amount=betrag, currency=r.waers or "EUR",
                description=f"Reisekosten (Kreditkarte) {r.mitarbeiter} {r.umsatzdatum or ''}",
                booked_by=username or "system", booked_at=datetime.utcnow().isoformat(),
                status="booked", source="app",
            ))
            _hdb.commit()
    except Exception as _hist_exc:
        log.warning("Reisekosten book-sap: Buchungshistorie-Eintrag fehlgeschlagen: %s", _hist_exc)

    return {"ok": True, "sap_belegnr": belnr, "sap_gjahr": gjahr, "entry": ReisekostenOut.model_validate(r)}


# ----------------------------------------------------------------------------
# Endpunkte: U.S. Tariff (CBP Form 7501 Entry Summary) - G-20 (2026-10-08)
# ----------------------------------------------------------------------------
# PDF-Lese-/Parse-Logik uebernommen aus der eigenstaendigen Desktop-App unter
# C:\DEV\Tariff-Database (cbp7501_extractor.py) - siehe
# orchestrator/us_tariff_extractor.py. Eigene, von orchestrator.db getrennte
# SQLite-Datenbank (us_tariff.db), analog zum Design der Originalapp.
#
# Zunaechst (erste Ausbaustufe, 2026-10-08) nur: (1) PDF-Import/-Parsing,
# (2) SAP-Anbindung nach dem gleichen Bridge-Login-Muster wie alle anderen
# YCONN-Module (SAP_SYSTEMS-Auswahl + Passwort-Prompt im Frontend, Buchungen
# ueber /bridge/run) - noch OHNE konkrete Buchungslogik fuer Zoll-Positionen,
# die muesste separat spezifiziert werden.

# G-20 (2026-10-08): Bugfix nach Nutzer-Meldung "Problem mit Import pdf unter
# US tariff" - ein Import-Request hing ca. 35 Minuten (durchgehende pdfplumber
# FontBBox-Warnungen im Log), weil process_pdf() synchron im Request-Handler
# lief und dabei die GESAMTE Orchestrator-Event-Loop blockierte - jede andere
# Anfrage (auch ein versehentlicher Doppel-Klick/Doppel-Upload desselben
# Batches) stand in dieser Zeit komplett still, was wie ein kompletter
# Absturz wirkt. Fix: jede Datei laeuft jetzt in einem eigenen Thread
# (run_in_threadpool), die Event-Loop bleibt frei, und ein Timeout von 90s
# pro Datei verhindert, dass eine einzelne problematische PDF den ganzen
# Batch (oder gar den ganzen Server) unbegrenzt blockiert.
_US_TARIFF_IMPORT_TIMEOUT_S = 90.0


@app.post("/us-tariff/import-pdf", tags=["U.S. Tariff"])
async def us_tariff_import_pdf(files: List[UploadFile] = File(...)):
    """Importiert eine oder mehrere CBP-Form-7501-PDFs (Entry Summary von
    Spediteuren wie Dachser). Findet je PDF die passenden Seiten inkl.
    Continuation Sheets, extrahiert Kopf- und Positionsdaten und speichert
    sie in der modul-eigenen SQLite-Datenbank. Re-Import derselben
    Entry-Nr. ist sicher (aktualisiert bestehenden Datensatz) - und zwar
    unabhaengig vom Dateinamen (G-116, 2026-11-02): wird dieselbe Entry-
    Summary unter einem anderen Dateinamen erneut hochgeladen (z.B. nach
    erneutem E-Mail-Download mit "(1)"-Suffix), wird das erkannt und als
    Aktualisierung desselben Entrys behandelt statt als neuer, doppelt
    gezaehlter Datensatz - siehe save_document() in us_tariff_extractor.py.

    Jede Datei wird in einem eigenen Thread verarbeitet (blockiert die
    Orchestrator-Event-Loop nicht) und mit einem Timeout von 90s abgesichert,
    damit eine einzelne problematische PDF nicht den ganzen Batch oder andere
    YCONN-Module lahmlegt."""
    results = []
    for f in files:
        if not (f.filename or "").lower().endswith(".pdf"):
            results.append({"file_name": f.filename, "status": "skipped",
                             "message": "Keine PDF-Datei.", "entries": []})
            continue
        pdf_bytes = await f.read()
        try:
            # Kein gemeinsam genutztes SQLite-Connection-Objekt uebergeben:
            # import_pdf_bytes() oeffnet/schliesst dann seine eigene
            # Verbindung INNERHALB des Worker-Threads (sqlite3-Objekte
            # duerfen nicht Thread-uebergreifend verwendet werden).
            r = await asyncio.wait_for(
                run_in_threadpool(_ustariff.import_pdf_bytes, pdf_bytes, f.filename),
                timeout=_US_TARIFF_IMPORT_TIMEOUT_S,
            )
        except asyncio.TimeoutError:
            log.warning(
                "U.S.-Tariff-Import: Zeitueberschreitung bei %s (>%.0fs) - "
                "Datei wird uebersprungen, Verarbeitung laeuft im Hintergrund "
                "ggf. weiter.", f.filename, _US_TARIFF_IMPORT_TIMEOUT_S,
            )
            r = {"file_name": f.filename, "status": "error",
                 "message": f"Zeitueberschreitung beim Verarbeiten "
                            f"(>{_US_TARIFF_IMPORT_TIMEOUT_S:.0f}s) - Datei "
                            f"uebersprungen. Bitte Datei pruefen oder erneut "
                            f"versuchen.",
                 "entries": []}
        except Exception as exc:
            log.exception("U.S.-Tariff-Import fehlgeschlagen fuer %s", f.filename)
            r = {"file_name": f.filename, "status": "error",
                 "message": str(exc), "entries": []}
        results.append(r)

    total_entries = sum(len(r.get("entries", [])) for r in results)
    return {"files_processed": len(results), "entries_found": total_entries,
            "results": results}


@app.get("/us-tariff/ocr-status", tags=["U.S. Tariff"])
def us_tariff_ocr_status():
    """Diagnose: ist der OCR-Bild-PDF-Fallback auf diesem Rechner einsatz-
    bereit (Tesseract-Binary gefunden+aufrufbar, PyMuPDF/pdf2image fuer die
    Rasterisierung installiert)? Hilft zu klaeren, ob leere/fehlende
    Betraege bei importierten Entries an nicht lesbaren Bild-PDFs liegen."""
    return _ustariff.get_ocr_status()


@app.get("/us-tariff/entries", tags=["U.S. Tariff"])
def us_tariff_list_entries(limit: int = 100, offset: int = 0, search: str = "", month: str = ""):
    """Listet importierte Entry Summaries (neueste zuerst), optional gefiltert
    nach Entry-Nr./Quelldatei/Port (einfache Suche) sowie (G-103) nach Monat
    (YYYY-MM, abgeleitet aus entry_date - siehe _entry_month_bucket()) bzw.
    month="none" fuer Entries ohne auswertbares Entry-Datum."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_entries(conn, limit=limit, offset=offset, search=search, month=month)
    finally:
        conn.close()


# G-103 (2026-11-02, Nutzer-Wunsch): "anhand Entry-Nr. und Entry Datum der
# Verzollung die Verzollungsbetrag jeder Monat und gesamt ermitteln und
# monatliche Werte zu filtern anhand Entry Datum" - siehe
# get_entries_monthly_summary() fuer die Monats-/Gesamt-Aggregation
# (Duty/MPF/Tax/Other/Grand Total je Monat, entry_date-basiert).
@app.get("/us-tariff/entries/monthly-summary", tags=["U.S. Tariff"])
def us_tariff_entries_monthly_summary():
    """Verzollungsbetrag (Duty/MPF/Tax/Other/Grand Total) je Monat und
    gesamt, gruppiert nach entry_date - siehe get_entries_monthly_summary()."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.get_entries_monthly_summary(conn)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_entries_monthly_summary: Unerwarteter Fehler")
        raise HTTPException(500, f"Entries-Monatsuebersicht: {type(exc).__name__}: {exc}")


@app.get("/us-tariff/entries/{entry_id}", tags=["U.S. Tariff"])
def us_tariff_get_entry(entry_id: int):
    """Gibt einen Entry Summary inkl. aller Warenpositionen zurueck."""
    conn = _ustariff.get_connection()
    try:
        entry = _ustariff.fetch_entry_with_lines(conn, entry_id)
        if not entry:
            raise HTTPException(404, "Entry nicht gefunden.")
        return entry
    finally:
        conn.close()


# G-20 (2026-10-08): Nutzer-Wunsch - importierte Daten sollen sich wieder
# loeschen lassen (Pendant zur "DB-leeren"-Funktion der alten Desktop-App).
@app.delete("/us-tariff/entries/{entry_id}", tags=["U.S. Tariff"])
def us_tariff_delete_entry(entry_id: int):
    """Loescht einen einzelnen Entry Summary samt aller Warenpositionen.
    Die Import-Historie (/us-tariff/processed-files) bleibt unveraendert."""
    conn = _ustariff.get_connection()
    try:
        deleted = _ustariff.delete_entry(conn, entry_id)
        if not deleted:
            raise HTTPException(404, "Entry nicht gefunden.")
        return {"ok": True, "entry_id": entry_id}
    finally:
        conn.close()


@app.delete("/us-tariff/entries", tags=["U.S. Tariff"])
def us_tariff_clear_entries(confirm: bool = False):
    """Loescht ALLE importierten Entry Summaries + Warenpositionen (kompletter
    Reset). Erfordert ?confirm=true, um einen versehentlichen Aufruf zu
    verhindern. Die Import-Historie bleibt erhalten."""
    if not confirm:
        raise HTTPException(
            400,
            "Zur Sicherheit muss das Leeren der Datenbank explizit bestaetigt "
            "werden (?confirm=true).",
        )
    conn = _ustariff.get_connection()
    try:
        result = _ustariff.clear_all_entries(conn)
        log.info("U.S.-Tariff: Datenbestand geleert (%s Entries, %s Positionen).",
                  result["entries_deleted"], result["lines_deleted"])
        return {"ok": True, **result}
    finally:
        conn.close()


@app.get("/us-tariff/processed-files", tags=["U.S. Tariff"])
def us_tariff_processed_files(limit: int = 50):
    """Liste der bisher importierten PDF-Dateien (Status, Fundstellen) -
    fuer die Import-Historie in der Web-Oberflaeche."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_processed_files(conn, limit=limit)
    finally:
        conn.close()


# G-20 (2026-10-08): Stammdaten/Konfiguration aus der alten Desktop-App
# uebernommen (Kundenstamm, HTSUS-Konfiguration, Tariff-Report-Historie) -
# auf Nutzerwunsch, vorerst als reine Nachschlage-Endpunkte ohne
# Verknuepfung zu den importierten Entries/Positionen.
@app.get("/us-tariff/stammdaten/htsus-config", tags=["U.S. Tariff"])
def us_tariff_stammdaten_htsus_config(search: str = ""):
    """HTSUS-Code -> Zollsatz / erstattungsfaehig ja-nein / Kommentare."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_htsus_claim_config(conn, search=search)
    finally:
        conn.close()


# G-200 (2026-11-19, Nutzer-Wunsch "neue Spalte fuer erstattungsfaehige HTS
# Code...ob die Erstattung von CBP oder Kunden [ist] und ermoegliche direkt
# entsprechenden Kunde"; noch am selben Tag per Nutzer-Korrektur auf MEHRERE
# Kunden pro HTS-Code erweitert): eigenstaendiges statisches Feld je HTS-Code,
# getrennt von der bereits bestehenden "Erstattung Kunden/CBP"-Konfiguration
# (siehe UsTariffCbpKundeConfigIn oben) - siehe Schema-Kommentar bei
# _migrate_htsus_claim_config_table() in us_tariff_extractor.py.
class UsTariffHtsusErstattungKundeIn(BaseModel):
    kunden_nr: str
    kundenname: str = ""


class UsTariffHtsusErstattungIn(BaseModel):
    htsus_no: str
    erstattung_partei: str
    kunden: List[UsTariffHtsusErstattungKundeIn] = []


@app.post("/us-tariff/stammdaten/htsus-config/erstattung", tags=["U.S. Tariff"])
def us_tariff_stammdaten_htsus_config_erstattung_save(body: UsTariffHtsusErstattungIn):
    """Speichert, ob die Erstattung fuer EINEN HTS-Code an CBP oder einen
    oder mehrere Kunden geht (eine Zeile der HTSUS-Konfigurationstabelle)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.save_htsus_claim_config_erstattung(
            conn, body.htsus_no, body.erstattung_partei,
            kunden=[{"kunden_nr": k.kunden_nr, "kundenname": k.kundenname} for k in body.kunden])
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    finally:
        conn.close()


@app.get("/us-tariff/stammdaten/mat-kunde", tags=["U.S. Tariff"])
def us_tariff_stammdaten_mat_kunde(search: str = ""):
    """SAP-Material-Nr. -> Kunden-Nr./Kundenname (Material-Kunde-Zuordnung,
    entspricht dem Kundenstamm der alten App)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_mat_kunde_zuordnung(conn, search=search)
    finally:
        conn.close()


# G-22 (2026-10-09): Nutzer-Wunsch - Kundenstamm (Material-Kunde-Zuordnung)
# wird in der Praxis manuell in einer laufend gepflegten Excel-Arbeitstabelle
# (z.B. "DB-Data.xlsx") eingetragen. Dieser Endpunkt macht den Import dieser
# Zuordnung wiederholbar nutzbar (statt einer einmaligen Hand-Migration) -
# erster Baustein einer allgemeinen "Stammdaten aus Excel importieren"-Logik.
@app.post("/us-tariff/stammdaten/import-excel-matkunde", tags=["U.S. Tariff"])
async def us_tariff_stammdaten_import_excel_matkunde(file: UploadFile = File(...)):
    """Leitet die Material-Kunde-Zuordnung (Kundenstamm) aus einer
    hochgeladenen Excel-Arbeitstabelle ab (Spaltenerkennung anhand des
    Namens, z.B. 'MatNo.Sap'/'SAP Customer No') und ergaenzt
    stammdaten_zuord_mat_kd um neu gefundene Kombinationen. Bereits
    vorhandene Kombinationen werden nicht doppelt angelegt - ein erneuter
    Upload (auch derselben Datei) ist daher gefahrlos wiederholbar."""
    if not (file.filename or "").lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(400, "Bitte eine Excel-Datei (.xlsx) hochladen.")
    xlsx_bytes = await file.read()

    # G-45 (2026-10-14): Bugfix nach Nutzer-Meldung "Import von Excel-Datei
    # funktioniert nicht" (CBP-Report-Import, siehe Endpunkt weiter unten) -
    # derselbe Fehler steckt auch hier: die SQLite-Connection wurde IM
    # Request-Handler (Event-Loop-Thread) erzeugt und dann an
    # run_in_threadpool() uebergeben, das die Funktion in einem ANDEREN
    # Thread ausfuehrt - sqlite3-Connections sind per Default an ihren
    # Erzeugungs-Thread gebunden ("SQLite objects created in a thread can
    # only be used in that same thread"). Der bestehende, funktionierende
    # PDF-Import (siehe import_pdf_bytes()) macht es richtig: die Connection
    # wird ERST INNERHALB der per run_in_threadpool ausgefuehrten Funktion
    # erzeugt. Fix hier analog: Verbindung erst im Worker-Thread oeffnen.
    def _do_import_matkunde():
        conn = _ustariff.get_connection()
        try:
            return _ustariff.import_mat_kunde_from_excel(conn, xlsx_bytes)
        finally:
            conn.close()

    try:
        result = await run_in_threadpool(_do_import_matkunde)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        log.exception("Stammdaten-Excel-Import (Kundenstamm) fehlgeschlagen")
        raise HTTPException(500, f"Excel konnte nicht verarbeitet werden: {exc}")
    log.info("U.S.-Tariff: Kundenstamm aus Excel importiert (%s): %s neu, %s bereits vorhanden.",
              file.filename, result["distinct_pairs_new"], result["distinct_pairs_already_present"])
    return result


@app.get("/us-tariff/stammdaten/mat-lieferant", tags=["U.S. Tariff"])
def us_tariff_stammdaten_mat_lieferant(search: str = ""):
    """SAP-Material-Nr. -> Lieferant-Nr./Lieferantenname (Material-Lieferant-
    Zuordnung, Gegenstueck zum Kundenstamm - Lieferantenstamm)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_mat_lieferant_zuordnung(conn, search=search)
    finally:
        conn.close()


# G-73 (2026-10-22, Nutzer-Wunsch): "ermoegliche mir den Lieferanten mit
# Material eine Zuordnung wie beim Kunden durch einen Excel Import" -
# Gegenstueck zu /us-tariff/stammdaten/import-excel-matkunde oben, gleiche
# additive/duplikatfreie Logik, andere Zieltabelle/Spalten.
@app.post("/us-tariff/stammdaten/import-excel-matlieferant", tags=["U.S. Tariff"])
async def us_tariff_stammdaten_import_excel_matlieferant(file: UploadFile = File(...)):
    """Leitet die Material-Lieferant-Zuordnung (Lieferantenstamm) aus einer
    hochgeladenen Excel-Arbeitstabelle ab (Spaltenerkennung anhand des
    Namens, z.B. 'Material-Nr.'/'Lieferant-Nr') und ergaenzt
    stammdaten_zuord_mat_lief um neu gefundene Kombinationen. Bereits
    vorhandene Kombinationen werden nicht doppelt angelegt - ein erneuter
    Upload (auch derselben Datei) ist daher gefahrlos wiederholbar."""
    if not (file.filename or "").lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(400, "Bitte eine Excel-Datei (.xlsx) hochladen.")
    xlsx_bytes = await file.read()

    # Analog zum Kundenstamm-Import oben (G-45 (2026-10-14)): Connection
    # erst INNERHALB der per run_in_threadpool ausgefuehrten Funktion
    # oeffnen, da sqlite3-Connections an ihren Erzeugungs-Thread gebunden
    # sind.
    def _do_import_matlieferant():
        conn = _ustariff.get_connection()
        try:
            return _ustariff.import_mat_lieferant_from_excel(conn, xlsx_bytes)
        finally:
            conn.close()

    try:
        result = await run_in_threadpool(_do_import_matlieferant)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        log.exception("Stammdaten-Excel-Import (Lieferantenstamm) fehlgeschlagen")
        raise HTTPException(500, f"Excel konnte nicht verarbeitet werden: {exc}")
    log.info("U.S.-Tariff: Lieferantenstamm aus Excel importiert (%s): %s neu, %s bereits vorhanden.",
              file.filename, result["distinct_pairs_new"], result["distinct_pairs_already_present"])
    return result


@app.get("/us-tariff/stammdaten/kunde-settings", tags=["U.S. Tariff"])
def us_tariff_stammdaten_kunde_settings():
    """Kunden-Claim-Einstellungen (Key/Value)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_kunde_settings(conn)
    finally:
        conn.close()


# G-149/G-150 (2026-11-06, Nutzer-Wunsch + Korrektur): "Konfiguration"-
# Reiter - pro KUNDE festlegen, fuer welche seiner bezahlten Zoll-Tarife
# CBP, der Kunde oder beide die Kosten uebernehmen. G-150 hat die
# urspruengliche G-149-Annahme "global pro Tarif" korrigiert - siehe
# Schema-Kommentar bei tariff_cbp_kunde_config in us_tariff_extractor.py.
class UsTariffCbpKundeConfigIn(BaseModel):
    duty_code_idx: int
    kunden_nr: str
    owner_type: str
    kundenname: str = ""
    comment: str = ""


@app.get("/us-tariff/stammdaten/cbp-kunde-config", tags=["U.S. Tariff"])
def us_tariff_stammdaten_cbp_kunde_config(kunden_nr: str):
    """Konfigurations-Tabelle fuer EINEN Kunden: nur dessen tatsaechlich
    bezahlte Zoll-Tarife, mit bisher bezahlter Summe (fuer diesen Kunden)
    und hinterlegter CBP/Kunde-Zuordnung."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_cbp_kunde_config(conn, kunden_nr)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    finally:
        conn.close()


@app.get("/us-tariff/stammdaten/kunden-liste", tags=["U.S. Tariff"])
def us_tariff_stammdaten_kunden_liste(bukrs: Optional[str] = None):
    """Alle bekannten Kunden (Kunden-Nr. + Name) fuer den Kunde-Auswahl-
    Dropdown der Konfiguration - Kundengruppen (G-151) erscheinen hier
    bereits als EIN Eintrag, siehe list_distinct_kunden_fuer_tariff().

    bukrs: optional (G-204, 2026-11-19, Nutzer-Wunsch "nur Kunden im
    Catensys US (0440)" fuer das "Erstattung von"-Dropdown) - schraenkt
    auf einen SAP-Buchungskreis ein, z. B. ?bukrs=0440. Ohne Parameter
    unveraendertes Verhalten (volle konzernweite Liste), damit andere
    Aufrufer (z. B. die Verrechnung-Seite) nicht betroffen sind."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_distinct_kunden_fuer_tariff(conn, bukrs=bukrs)
    finally:
        conn.close()


# G-151 (2026-11-06, Nutzer-Wunsch): "Für einen Kunde (Ford Motor) läuft die
# Erstattung unter dem Kunde Ford Motor und unter einer Kundennummer 88425 -
# bitte zusammenfassen." Kundengruppen fassen mehrere SAP-Kundennummern, die
# zum selben realen Kunden gehoeren, zu einem Eintrag zusammen. Siehe
# Schema-Kommentar bei tariff_kunden_gruppe in us_tariff_extractor.py.
class UsTariffKundenGruppeIn(BaseModel):
    gruppenname: str
    mitglieder: List[str]
    gruppe_id: Optional[int] = None


@app.get("/us-tariff/stammdaten/kunden-liste-roh", tags=["U.S. Tariff"])
def us_tariff_stammdaten_kunden_liste_roh():
    """Alle bekannten Kunden OHNE Gruppierung (Rohliste) - Basis fuer die
    Mitglieder-Auswahl beim Anlegen/Bearbeiten einer Kundengruppe."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_kunden_roh(conn)
    finally:
        conn.close()


@app.get("/us-tariff/stammdaten/kunden-gruppen", tags=["U.S. Tariff"])
def us_tariff_stammdaten_kunden_gruppen():
    """Alle Kundengruppen mit ihren Mitgliedern."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_kunden_gruppen(conn)
    finally:
        conn.close()


@app.post("/us-tariff/stammdaten/kunden-gruppen", tags=["U.S. Tariff"])
def us_tariff_stammdaten_kunden_gruppen_save(body: UsTariffKundenGruppeIn):
    """Legt eine Kundengruppe an oder aktualisiert eine bestehende (Name +
    komplette Mitgliederliste wird ersetzt)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.save_kunden_gruppe(
            conn, body.gruppenname, body.mitglieder, gruppe_id=body.gruppe_id)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    finally:
        conn.close()


@app.delete("/us-tariff/stammdaten/kunden-gruppen/{gruppe_id}", tags=["U.S. Tariff"])
def us_tariff_stammdaten_kunden_gruppen_delete(gruppe_id: int):
    """Loescht eine Kundengruppe - ihre Mitglieder erscheinen danach wieder
    als einzelne Kunden."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.delete_kunden_gruppe(conn, gruppe_id)
    finally:
        conn.close()


# G-152 (2026-11-06, Nutzer-Wunsch): Verrechnungs-/Vollstaendigkeits-Report -
# "Erstelle mir eine Report, wo bereits an Kunden verrechnet oder an CBP
# beantragt wurde, mit dem Ziel das all Zoll-Tariff Beträge vollständig
# verrechnet wurde [...] monatlich zu evaluieren [...] gleichzeitig eine
# Erlöse-Abgrenzung nach IFRS [...] Vertrag der Erstattung bereits
# unterschrieben und Zusage für die Auszahlung bei CBP anhand CBP-Portal
# Feedback." Siehe Schema-Kommentar bei tariff_monatsabgleich und
# get_monatsabgleich_report()/save_monatsabgleich() in
# us_tariff_extractor.py fuer die Design-Entscheidungen.
class UsTariffMonatsabgleichIn(BaseModel):
    year_month: str
    duty_code_idx: int
    kunden_nr: str
    kunde_status: str = "offen"
    kunde_betrag: Optional[float] = None
    kunde_datum: str = ""
    vertrag_unterschrieben: bool = False
    vertrag_datum: str = ""
    cbp_portal_zusage: bool = False
    cbp_zusage_betrag: Optional[float] = None
    cbp_zusage_datum: str = ""
    comment: str = ""


@app.get("/us-tariff/verrechnung/report", tags=["U.S. Tariff"])
def us_tariff_verrechnung_report(kunden_nr: str = "", year_month_von: str = "",
                                  year_month_bis: str = "", nur_offen: bool = False):
    """Verrechnungs-/Vollstaendigkeits-Report: je (Monat, Tarif-Code, Kunde)
    seit 01.01.2025 bezahlter Betrag, CBP-Antragsstatus, Kunden-
    Verrechnung, IFRS-Erloesabgrenzung und Gesamtstatus."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.get_monatsabgleich_report(
            conn, kunden_nr=kunden_nr or None,
            year_month_von=year_month_von or None,
            year_month_bis=year_month_bis or None,
            nur_offen=nur_offen)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    finally:
        conn.close()


@app.post("/us-tariff/verrechnung", tags=["U.S. Tariff"])
def us_tariff_verrechnung_save(body: UsTariffMonatsabgleichIn):
    """Speichert die Kunden-Verrechnung und/oder IFRS-Erloesabgrenzung fuer
    EINEN Monat/Tarif/Kunde (eine Zeile des Verrechnungs-Reports)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.save_monatsabgleich(
            conn, body.year_month, body.duty_code_idx, body.kunden_nr,
            kunde_status=body.kunde_status, kunde_betrag=body.kunde_betrag,
            kunde_datum=body.kunde_datum,
            vertrag_unterschrieben=body.vertrag_unterschrieben, vertrag_datum=body.vertrag_datum,
            cbp_portal_zusage=body.cbp_portal_zusage, cbp_zusage_betrag=body.cbp_zusage_betrag,
            cbp_zusage_datum=body.cbp_zusage_datum, comment=body.comment)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    finally:
        conn.close()


@app.post("/us-tariff/stammdaten/cbp-kunde-config", tags=["U.S. Tariff"])
def us_tariff_stammdaten_cbp_kunde_config_save(body: UsTariffCbpKundeConfigIn):
    """Speichert die CBP/Kunde-Zuordnung fuer EINEN Tarif UND EINEN Kunden
    (eine Zeile der Konfigurationstabelle)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.save_cbp_kunde_config(
            conn, body.duty_code_idx, body.kunden_nr, body.owner_type,
            kundenname=body.kundenname, comment=body.comment)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    finally:
        conn.close()


@app.get("/us-tariff/stammdaten/tariff-report", tags=["U.S. Tariff"])
def us_tariff_stammdaten_tariff_report(limit: int = 100, offset: int = 0, search: str = ""):
    """Monatliche Tariff-Report-Historie (Zoll-/Steuer-Aufschluesselung je
    Entry+HTS-Code+Kunde) - paginiert, da gross (ueber 1700 Zeilen)."""
    conn = _ustariff.get_connection()
    try:
        return {
            "total": _ustariff.count_tariff_report(conn, search=search),
            "rows": _ustariff.list_tariff_report(conn, limit=limit, offset=offset, search=search),
        }
    finally:
        conn.close()


# G-44 (2026-10-14): Nutzer-Wunsch - CBP-Report (Excel-Export aus dem
# offiziellen CBP/ACE-Portal, "PBC U.S. Customs and Border Protection
# Report (Main)") importieren und mit den eigenen PDF-Auswertungen zu einer
# gemeinsamen "Report for Finance"-Gesamtuebersicht verknuepfen - siehe
# Nutzer-Flowchart "Solutions_Tariff_US.xlsx". Die weiteren dort
# skizzierten SAP-Quellen (Kundenstamm/OPOS Kunden-/Lieferant-All) folgen
# in einem spaeteren Ausbauschritt.
@app.post("/us-tariff/cbp-report/import-excel", tags=["U.S. Tariff"])
async def us_tariff_cbp_report_import_excel(file: UploadFile = File(...)):
    """Importiert den offiziellen CBP-Report aus einer hochgeladenen Excel-
    Datei (Blatt mit Spalte 'Entry Summary Number' - Spaltenerkennung
    anhand des Namens, nicht der Position) in cbp_report_lines. Ein
    erneuter Import ersetzt Zeilen mit demselben Schluessel (Entry-Nr./
    Line-Nr./Ordinal-Nr./House-BOL-Nr.) statt sie zu duplizieren."""
    if not (file.filename or "").lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(400, "Bitte eine Excel-Datei (.xlsx) hochladen.")
    xlsx_bytes = await file.read()

    # G-45 (2026-10-14): Bugfix nach Nutzer-Meldung "Import von Excel-Datei
    # funktioniert nicht" - Fehler war "SQLite objects created in a thread
    # can only be used in that same thread": die Connection wurde im
    # Request-Handler (Event-Loop-Thread) erzeugt und dann an
    # run_in_threadpool() uebergeben, das die uebergebene Funktion in einem
    # ANDEREN (Worker-)Thread ausfuehrt. Fix: Connection erst INNERHALB der
    # per run_in_threadpool ausgefuehrten Funktion oeffnen (analog zum
    # bereits korrekt funktionierenden PDF-Import, siehe import_pdf_bytes()).
    def _do_import_cbp_report():
        conn = _ustariff.get_connection()
        try:
            return _ustariff.import_cbp_report_from_excel(conn, xlsx_bytes, file.filename)
        finally:
            conn.close()

    try:
        result = await run_in_threadpool(_do_import_cbp_report)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        log.exception("CBP-Report-Excel-Import fehlgeschlagen")
        raise HTTPException(500, f"Excel konnte nicht verarbeitet werden: {exc}")
    log.info("U.S.-Tariff: CBP-Report aus Excel importiert (%s): %s Zeile(n), %s Entry Summaries.",
              file.filename, result["rows_imported"], result["distinct_entries"])
    return result


@app.get("/us-tariff/cbp-report/imports", tags=["U.S. Tariff"])
def us_tariff_cbp_report_imports(limit: int = 50):
    """Import-Historie des CBP-Reports (analog zu /us-tariff/processed-files)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_cbp_report_imports(conn, limit=limit)
    finally:
        conn.close()


# G-210 (2026-11-20, Nutzer-Wunsch "Excel-Datei in Details-CBP inkl. Status
# importieren - beantragte CBP-Vorgaenge, die vom CBP-Portal erstattet
# werden"): separater Import fuer den CBP-Portal-Export "ES-003 Entry
# Summary Line Tariff Details with Liquidation" - aktualisiert NUR
# liquidation_status/liquidation_date auf bereits vorhandenen
# cbp_report_lines-Zeilen (siehe Modul-Kommentar bei
# import_cbp_liquidation_from_excel()), zerstoert also keine bereits
# importierten CBP-Report-Daten.
@app.post("/us-tariff/cbp-report/import-liquidation-excel", tags=["U.S. Tariff"])
async def us_tariff_cbp_report_import_liquidation_excel(file: UploadFile = File(...)):
    """Importiert Liquidation Status/Date aus einer hochgeladenen Excel-
    Datei (Blatt mit den Spalten 'Entry Summary Number'/'Entry Summary Line
    Number'/'Tariff Ordinal Number'/'Liquidation Status') und aktualisiert
    nur diese beiden Felder auf den passenden, bereits vorhandenen
    cbp_report_lines-Zeilen."""
    if not (file.filename or "").lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(400, "Bitte eine Excel-Datei (.xlsx) hochladen.")
    xlsx_bytes = await file.read()

    # G-45-Muster (siehe import-excel oben): Connection erst INNERHALB der
    # per run_in_threadpool ausgefuehrten Funktion oeffnen.
    def _do_import_cbp_liquidation():
        conn = _ustariff.get_connection()
        try:
            return _ustariff.import_cbp_liquidation_from_excel(conn, xlsx_bytes, file.filename)
        finally:
            conn.close()

    try:
        result = await run_in_threadpool(_do_import_cbp_liquidation)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        log.exception("CBP-Liquidation-Excel-Import fehlgeschlagen")
        raise HTTPException(500, f"Excel konnte nicht verarbeitet werden: {exc}")
    log.info("U.S.-Tariff: CBP-Liquidation aus Excel importiert (%s): %s von %s Zeile(n) zugeordnet.",
              file.filename, result["rows_matched"], result["rows_total"])
    return result


@app.get("/us-tariff/cbp-report/liquidation-imports", tags=["U.S. Tariff"])
def us_tariff_cbp_report_liquidation_imports(limit: int = 50):
    """Import-Historie des Liquidation-Imports (analog zu .../cbp-report/imports)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_cbp_liquidation_imports(conn, limit=limit)
    finally:
        conn.close()


@app.get("/us-tariff/cbp-report/lines", tags=["U.S. Tariff"])
def us_tariff_cbp_report_lines(entry_summary_number: str = "", search: str = "",
                                limit: int = 500, offset: int = 0):
    """Positions-Detailliste des CBP-Reports - fuer eine einzelne Entry-Nr.
    (Drill-down aus der Finance-Uebersicht) oder als durchsuchbare
    Gesamtliste."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_cbp_report_lines(
            conn, entry_summary_number=entry_summary_number or None,
            search=search, limit=limit, offset=offset)
    finally:
        conn.close()


@app.get("/us-tariff/finance-overview", tags=["U.S. Tariff"])
def us_tariff_finance_overview(search: str = "", limit: int = 200, offset: int = 0):
    """"Report for Finance" - verknuepfte Gesamtuebersicht: eigene PDF-
    Auswertung vs. offizieller CBP-Report, je Entry-Nr. abgeglichen."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.get_finance_overview(conn, search=search, limit=limit, offset=offset)
    finally:
        conn.close()


# G-55 (2026-10-16): Nutzer-Meldung - nach der Migration von der alten
# Desktop-App auf dieses Modul waren die Stammdaten (Kundenstamm, HTSUS-
# Konfiguration, Kunden-Einstellungen, Tariff-Datenbank) nicht vollstaendig
# uebernommen worden. Ursache: us_tariff_extractor.migrate_legacy_
# stammdaten() existierte bereits (vermutlich als Vorbereitung angelegt),
# wurde aber nirgends im Code aufgerufen - kein Endpunkt, kein Button, kein
# Start-Hook. Der statische Hinweistext im Cockpit ("... 1x uebernommen")
# war entsprechend falsch; die vier Tabellen waren tatsaechlich leer.
# Fix: zwei neue Endpunkte - Status (damit das Cockpit den echten Stand
# zeigen kann) und ein expliziter Migrations-Trigger (siehe Docstring unten,
# warum NICHT automatisch bei jedem Start).
@app.get("/us-tariff/stammdaten/legacy-status", tags=["U.S. Tariff"])
def us_tariff_stammdaten_legacy_status():
    """Aktueller Stand der aus der alten Desktop-App uebernommenen
    Stammdaten-Tabellen (Zeilenzahlen je Tabelle), plus ob die alte
    Datenbank unter LEGACY_STAMMDATEN_DB_PATH gerade erreichbar ist."""
    conn = _ustariff.get_connection()
    try:
        counts = {}
        for t in ("htsus_claim_config", "stammdaten_zuord_mat_kd",
                  "claim_kunde_settings", "stammdaten_db_tariff"):
            counts[t] = conn.execute(f"SELECT COUNT(*) FROM {t}").fetchone()[0]
        return {
            "counts": counts,
            "legacy_db_path": _ustariff.LEGACY_STAMMDATEN_DB_PATH,
            "legacy_db_reachable": os.path.isfile(_ustariff.LEGACY_STAMMDATEN_DB_PATH),
        }
    finally:
        conn.close()


@app.post("/us-tariff/stammdaten/migrate-legacy", tags=["U.S. Tariff"])
def us_tariff_stammdaten_migrate_legacy():
    """Fuehrt migrate_legacy_stammdaten() aus: uebernimmt Kundenstamm,
    HTSUS-Konfiguration, Kunden-Einstellungen und Tariff-Datenbank aus der
    alten Desktop-App-Datenbank (cbp7501.db). Ersetzt die eigenen
    Stammdaten-Tabellen dabei KOMPLETT (DELETE+INSERT) mit dem Stand der
    alten App - daher bewusst nur ueber diesen expliziten Endpunkt/Button
    ausloesbar und nicht automatisch bei jedem Serverstart: sonst wuerden
    z.B. ueber den Excel-Import neu hinzugefuegte Kundenstamm-Zeilen bei
    jedem Neustart wieder verworfen."""
    conn = _ustariff.get_connection()
    try:
        try:
            result = _ustariff.migrate_legacy_stammdaten(
                conn, _ustariff.LEGACY_STAMMDATEN_DB_PATH)
        except FileNotFoundError as exc:
            raise HTTPException(404, str(exc))
        except Exception as exc:
            log.exception("Stammdaten-Migration aus alter App fehlgeschlagen")
            raise HTTPException(500, f"Migration fehlgeschlagen: {exc}")
        log.info("U.S.-Tariff: Stammdaten aus alter App (cbp7501.db) migriert: %s", result)
        return result
    finally:
        conn.close()


# G-56 (2026-10-16): Nutzer-Wunsch - drei neue Detail-Tabs in der U.S.-
# Tariff-Seite: "Details-CBP" (Einzelpositionen des CBP/ACE-Reports),
# "Details-Kunde" (Entries/Positionen gruppiert nach Kunde) und "Details-
# Zusammenfassung" (Gesamt-Kennzahlen ueber alle Quellen). Details-CBP
# nutzt den bereits bestehenden list_cbp_report_lines()/Endpunkt-Unterbau
# (war schon da, aber von keinem Tab aus erreichbar) plus einen neuen
# Count-Endpunkt fuer die Seitenzahl-Anzeige; Details-Kunde und
# Details-Zusammenfassung sind neu (siehe get_kunde_overview() /
# get_details_zusammenfassung() in us_tariff_extractor.py).
# G-57 (2026-10-16): aus drei Tabs wurden drei eigenstaendige Seiten.
# G-58 (2026-10-16): Bezeichnung "PBC" -> "CBP" korrigiert (Nutzer-Meldung:
# "PBC" war ein Tippfehler/Verwechslung, die uebrige App nennt diesen
# Report durchgaengig "CBP-Report" - siehe Finance-Report-Tab).
@app.get("/us-tariff/details/cbp", tags=["U.S. Tariff"])
def us_tariff_details_cbp(search: str = "", limit: int = 100, offset: int = 0,
                           entry_nr: str = "", entry_datum: str = "", hts_code: str = "", status: str = ""):
    """Details-CBP: durchsuchbare, paginierte Liste aller Einzelpositionen
    des importierten CBP/ACE-Reports (cbp_report_lines). entry_nr/entry_datum/
    hts_code/status sind die Spalten-Filter aus der Filterzeile (G-158) -
    sie UND-verknuepfen sich mit `search` und schraenken auch `duty_sum`
    (Summe Zollbetrag ueber ALLE Treffer, nicht nur die aktuelle Seite) ein."""
    conn = _ustariff.get_connection()
    try:
        kwargs = dict(search=search, entry_nr=entry_nr, entry_datum=entry_datum,
                       hts_code=hts_code, status=status)
        return {
            "total": _ustariff.count_cbp_report_lines(conn, **kwargs),
            "duty_sum": _ustariff.sum_cbp_report_lines_duty(conn, **kwargs),
            "goods_value_sum": _ustariff.sum_cbp_report_lines_goods_value(conn, **kwargs),
            "rows": _ustariff.list_cbp_report_lines(conn, limit=limit, offset=offset, **kwargs),
        }
    finally:
        conn.close()


@app.get("/us-tariff/details/cbp/filter-options", tags=["U.S. Tariff"])
def us_tariff_details_cbp_filter_options():
    """Vorschlagslisten fuer die durchsuchbaren Spalten-Filter-Dropdowns im
    'Details-CBP'-Tab (G-158)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.get_cbp_report_lines_filter_options(conn)
    finally:
        conn.close()


@app.get("/us-tariff/details/cbp/monthly-summary", tags=["U.S. Tariff"])
def us_tariff_details_cbp_monthly_summary(search: str = "", entry_nr: str = "",
                                           entry_datum: str = "", hts_code: str = "", status: str = ""):
    """G-181 (Nutzer-Wunsch: 'die summe der verzollte Wert und Zollbetrag je
    Monat gruppieren'): monatliche Summen (Warenwert/Zollbetrag/HMF/MPF) im
    'Details-CBP'-Tab, respektiert dieselben Spalten-Filter wie die
    Einzelpositionen-Liste."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.get_cbp_report_lines_monthly_summary(
            conn, search=search, entry_nr=entry_nr, entry_datum=entry_datum,
            hts_code=hts_code, status=status,
        )
    finally:
        conn.close()


@app.get("/us-tariff/report-gesamt", tags=["U.S. Tariff"])
def us_tariff_report_gesamt(search: str = "", limit: int = 100, offset: int = 0,
                             entry_nr: str = "", entry_datum: str = "", hts_code: str = "", status: str = "",
                             matnr: str = "", lieferant: str = "", kunde: str = "",
                             entry_jahr: str = "", entry_monat: str = ""):
    """G-184 (Nutzer-Wunsch: 'Auf Basis CBP-Input Data Details ... Report
    "Report-Gesamt" ... Erweiterung der Information auf Material und
    Lieferanten und Kundenbeziehungen'): wie /us-tariff/details/cbp, je
    Zeile zusaetzlich um die verknuepfte(n) Material-Nr./Lieferant/Kunde
    angereichert (siehe get_report_gesamt() fuer die Verknuepfungslogik).
    matnr/lieferant/kunde sind zusaetzliche Teilstring-Filter auf den neuen
    Spalten. entry_jahr/entry_monat (G-186): Jahr-/Monat-Filter auf
    Entry-Datum, unabhaengig voneinander oder kombiniert nutzbar."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.get_report_gesamt(
            conn, limit=limit, offset=offset, search=search, entry_nr=entry_nr,
            entry_datum=entry_datum, hts_code=hts_code, status=status,
            matnr=matnr, lieferant=lieferant, kunde=kunde,
            entry_jahr=entry_jahr, entry_monat=entry_monat,
        )
    finally:
        conn.close()


@app.get("/us-tariff/report-gesamt/monthly-summary", tags=["U.S. Tariff"])
def us_tariff_report_gesamt_monthly_summary(search: str = "", entry_nr: str = "",
                                             entry_datum: str = "", hts_code: str = "", status: str = "",
                                             matnr: str = "", lieferant: str = "", kunde: str = "",
                                             entry_jahr: str = "", entry_monat: str = ""):
    """G-187 (Nutzer-Wunsch: 'ich moechte aus dem Report welche Betraege
    haben wir im Jahr oder Monat bezahlt haben und soll uebersichtlich
    dargestellt werden'): monatliche Summen (Warenwert/Zollbetrag/HMF/MPF)
    im 'Report-Gesamt'-Tab, respektiert ALLE Filter der Einzelpositionen-
    Liste (SQL- UND Material/Lieferant/Kunde-Filter) - siehe
    get_report_gesamt_monthly_summary()."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.get_report_gesamt_monthly_summary(
            conn, search=search, entry_nr=entry_nr, entry_datum=entry_datum,
            hts_code=hts_code, status=status, matnr=matnr, lieferant=lieferant,
            kunde=kunde, entry_jahr=entry_jahr, entry_monat=entry_monat,
        )
    finally:
        conn.close()


@app.get("/us-tariff/report-gesamt/filter-options", tags=["U.S. Tariff"])
def us_tariff_report_gesamt_filter_options():
    """Vorschlagslisten fuer die durchsuchbaren Spalten-Filter-Dropdowns im
    'Report-Gesamt'-Tab (G-184) - Entry-Nr./-Datum/HTS-Code/Status wie bei
    Details-CBP, zusaetzlich Material/Lieferant/Kunde."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.get_report_gesamt_filter_options(conn)
    finally:
        conn.close()


# G-190 (2026-11-18, Nutzer-Wunsch: "der neue Report 'PDF-CBP-Abgleich' ist
# nicht notwendig. bitte das Report loeschen."): die /us-tariff/abgleich*-
# Endpunkte des G-189-Tabs wurden hier wieder entfernt (siehe
# cockpit/us-tariff-abgleich.html - geloescht - und us_tariff_extractor.py,
# wo get_pdf_cbp_abgleich()/get_pdf_cbp_abgleich_filter_options() ebenfalls
# entfernt wurden). Die Kernidee lebt stattdessen als zusaetzliche Spalte
# "PDF-Import" in /us-tariff/report-gesamt weiter.


@app.get("/us-tariff/details/kunde", tags=["U.S. Tariff"])
def us_tariff_details_kunde(search: str = ""):
    """Details-Kunde: Tariff-Datenbank (stammdaten_db_tariff) gruppiert
    nach Kunde - Entry-/Positionsanzahl, Rechnungswert- und Claim-Summen
    je Kunden-Nr."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.get_kunde_overview(conn, search=search)
    finally:
        conn.close()


@app.get("/us-tariff/details/kunde/{kunden_nr}", tags=["U.S. Tariff"])
def us_tariff_details_kunde_rows(kunden_nr: str, search: str = ""):
    """Details-Kunde Drill-down: alle Tariff-Datenbank-Zeilen eines
    einzelnen Kunden."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_kunde_rows(conn, kunden_nr, search=search)
    finally:
        conn.close()


@app.get("/us-tariff/details/zusammenfassung", tags=["U.S. Tariff"])
def us_tariff_details_zusammenfassung():
    """Details-Zusammenfassung: Gesamt-Kennzahlen ueber alle Quellen dieses
    Moduls (PDF-Import, CBP-Report, Kundenstamm, Abweichungsanalyse) auf
    einen Blick."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.get_details_zusammenfassung(conn)
    finally:
        conn.close()


# G-87 (2026-10-27, Nutzer-Wunsch): Details-Zusammenfassung - kompletter
# Prozess (Lieferanten -> Einkauf -> Goods-in-Transit -> US-Verzollung ->
# Warehouse -> Verkauf an Kunde) pro Material in einer Tabelle, siehe
# ausfuehrlicher Kommentar bei get_process_overview() in
# us_tariff_extractor.py fuer die Material<->Zoll-Verknuepfungs-
# Einschraenkung (per Rueckfrage mit dem Nutzer geklaert).
@app.get("/us-tariff/process-overview", tags=["U.S. Tariff"])
def us_tariff_process_overview(bukrs: str = "", date_from: str = "", date_to: str = ""):
    """Kompletter Prozess (Einkauf+Verkauf pro Material, Verzollung separat
    nur nach Zeitraum) - siehe get_process_overview()."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.get_process_overview(conn, bukrs=bukrs, date_from=date_from, date_to=date_to)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_process_overview: Unerwarteter Fehler")
        raise HTTPException(500, f"Process-Overview: {type(exc).__name__}: {exc}")


@app.get("/us-tariff/tdb-entry-detail", tags=["U.S. Tariff"])
def us_tariff_tdb_entry_detail(entry_no: str = ""):
    """G-110 (2026-11-02, Nutzer-Wunsch mit CBP-Entry-Summary-Screenshot):
    zeilen-genaue Aufschluesselung EINER Entry-Nr. (Material/Datum/Betrag)
    aus der Tariff-Datenbank - siehe get_tdb_entry_detail()."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.get_tdb_entry_detail(conn, entry_no=entry_no)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_tdb_entry_detail: Unerwarteter Fehler")
        raise HTTPException(500, f"Tdb-Entry-Detail: {type(exc).__name__}: {exc}")


@app.get("/us-tariff/process-tree", tags=["U.S. Tariff"])
def us_tariff_process_tree(bukrs: str = "", date_from: str = "", date_to: str = ""):
    """G-95 (2026-10-29, Nutzer-Wunsch, Skizze): Baumstruktur CBP Entry-Nr.
    (eigene PDF-Entry-Summary) -> Lieferant -> Material -> Kunde - siehe
    get_process_tree()."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.get_process_tree(conn, bukrs=bukrs, date_from=date_from, date_to=date_to)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_process_tree: Unerwarteter Fehler")
        raise HTTPException(500, f"Process-Tree: {type(exc).__name__}: {exc}")


# G-193 (2026-11-18, Nutzer-Wunsch: "leider koennte die Sales-Daten bis
# heute nicht importiert werden. ... bitte stelle mir fest, dass die
# Sales-Daten bei Start des App immer die Daten aktualisieren"): automatischer
# Sales-Data-Import bei JEDEM App-Start/Neustart, ohne dass jemand den
# "Aus SAP importieren"-Button im Sales-Data-Reiter klicken muss. Ausloeser
# war eine konkret erkannte Datenluecke: die IC-Rechnungen von Catensys
# Germany (BuKr 0435, Nummernkreis 90xxxxxx) in sales_data reichten nur bis
# Rechnungs-Nr. ~90013333, waehrend die Dachser-PDF-Importe bereits
# Rechnungsnummern bis 90121244 referenzieren - der manuelle Import war also
# schlicht nicht aktuell genug.
#
# Nutzer-Entscheidung auf Rueckfrage: BuKr-Liste 0334/0435/0436/0440 (NICHT
# "alle" - 0437/0438/0439 bewusst ausgenommen), Zeitraum je Lauf IMMER
# 01.01.2022 bis heute (voller Re-Import wie der manuelle Button, dank
# UNIQUE(vbeln,posnr)/Upsert in upsert_sales_data() unschaedlich - keine
# Duplikate), und NUR bei App-Start (keine zusaetzliche taegliche
# Wiederholung).
#
# Technisch moeglich, OHNE dass dafuer ein interaktives SAP-Passwort noetig
# waere: copa_sales_report() in worker/handlers.py (das die Bridge-Route
# /sales/copa-import hinter _bridge_post() aufruft) verwendet fuer den
# CO-PA-/VBRK-Lesezugriff IMMER den Service-Account aus der .env der Bridge
# (_rfc_connection_service_account()) - das gilt unveraendert auch beim
# manuellen Button-Klick im Cockpit (Kommentar dort: "CO-PA-Lesezugriff
# immer ueber Service-Account (RFC_COFACE)"). _sap_auth=None ist damit
# fuer GENAU diesen Import ausdruecklich vorgesehen, kein unsauberer
# Workaround.
#
# Laeuft NICHT blockierend in lifespan() (jeder SAP-RFC-Aufruf kann bis zu
# 300s dauern, x4 BuKr waeren im ungluecklichsten Fall 20 Minuten) - lifespan()
# muss sofort fertig werden, damit der Orchestrator antwortet. Stattdessen
# wird hier nur ein einmaliger Job im bereits vorhandenen APScheduler
# (BackgroundScheduler, laeuft in eigenem Thread) mit kurzer Verzoegerung
# eingeplant - siehe Registrierung in reload_schedules() (dort auch bei
# jedem Neustart automatisch neu eingeplant, siehe "Nur bei App-Start").
def trigger_sales_data_auto_import() -> None:
    """Wird vom APScheduler kurz nach jedem App-Start einmalig aufgerufen -
    importiert Sales-Data (SD-Fakturen, VBRK/VBRP) fuer die konfigurierten
    Catensys-Konzern-Buchungskreise automatisch nach, OHNE interaktives
    SAP-Passwort (Service-Account-Fallback, siehe Modul-Kommentar oben).
    Buchungskreise/Zeitraum-Strategie sind bewusst hartkodiert (Nutzer-
    Entscheidung 2026-11-18) statt konfigurierbar, um die Komplexitaet gering
    zu halten - bei Bedarf hier anpassen.

    G-193-Nachtrag (2026-11-18, Nutzer-Meldung "leider hat der Import von
    Sales-Data aus SAP nicht [funktioniert]"): da der Orchestrator ohne
    Log-Datei laeuft (nur stdout/stderr der Konsole, siehe
    logging.basicConfig oben ohne FileHandler), war im Nachhinein nicht
    pruefbar, ob/warum der automatische Lauf fehlgeschlagen ist - jeder
    Lauf/Buchungskreis wird deshalb jetzt zusaetzlich dauerhaft in
    sales_data_auto_import_log geschrieben (abrufbar ueber GET
    /us-tariff/sales-data/auto-import-status)."""
    log.info("G-193 Sales-Data-Auto-Import gestartet.")
    bukrs_list = ["0334", "0435", "0436", "0440"]
    date_from = "20220101"
    date_to = datetime.utcnow().strftime("%Y%m%d")
    run_started_at = datetime.utcnow().isoformat()
    total_imported = 0
    total_fetched = 0
    errors = []
    for bukrs in bukrs_list:
        status, fetched, imported, message = "error", 0, 0, ""
        try:
            payload = {
                "comp_codes":      bukrs,
                "date_from":       date_from,
                "date_to":         date_to,
                "source":          "vbrk",
                "customer_filter": "",
                "material_filter": "",
                "maxrows":         5000,
                "_sap_auth":       None,   # G-193: Service-Account-Fallback, siehe Modul-Kommentar
            }
            result = _bridge_post("/sales/copa-import", payload, timeout=300)
            if result.get("status") == "error":
                message = result.get("message", "?")
                errors.append(f"{bukrs}: {message}")
                log.warning("G-193 Sales-Data-Auto-Import BuKr %s fehlgeschlagen: %s", bukrs, message)
            else:
                rows = result.get("rows", [])
                conn = _ustariff.get_connection()
                try:
                    saved = _ustariff.upsert_sales_data(conn, rows)
                finally:
                    conn.close()
                total_imported += saved
                total_fetched += len(rows)
                status, fetched, imported = "ok", len(rows), saved
                log.info("G-193 Sales-Data-Auto-Import BuKr %s: %d importiert (aus %d SAP-Zeilen).",
                          bukrs, saved, len(rows))
        except Exception as exc:
            message = f"{type(exc).__name__}: {exc}"
            errors.append(f"{bukrs}: {message}")
            log.warning("G-193 Sales-Data-Auto-Import BuKr %s: Ausnahme: %s", bukrs, exc)
        finally:
            try:
                _log_conn = _ustariff.get_connection()
                try:
                    _log_conn.execute(
                        "INSERT INTO sales_data_auto_import_log "
                        "(run_started_at, bukrs, status, fetched, imported, message, finished_at) "
                        "VALUES (?,?,?,?,?,?,?)",
                        (run_started_at, bukrs, status, fetched, imported, message,
                         datetime.utcnow().isoformat()),
                    )
                    _log_conn.commit()
                finally:
                    _log_conn.close()
            except Exception as log_exc:
                log.warning("G-193 Sales-Data-Auto-Import: Protokollierung fehlgeschlagen (%s): %s",
                            bukrs, log_exc)
    log.info("G-193 Sales-Data-Auto-Import abgeschlossen: %d BuKr verarbeitet, %d Position(en) "
              "importiert (aus %d SAP-Zeilen gesamt)%s.",
              len(bukrs_list), total_imported, total_fetched,
              (" - Fehler: " + "; ".join(errors)) if errors else "")


@app.get("/us-tariff/sales-data/auto-import-status", tags=["U.S. Tariff"])
def us_tariff_sales_data_auto_import_status():
    """G-193-Nachtrag: zeigt den letzten automatischen Sales-Data-Import
    (bei App-Start) je Buchungskreis, damit ohne Konsolen-/Log-Zugriff auf
    den Orchestrator-Prozess geprueft werden kann, ob/wann/mit welchem
    Ergebnis der Lauf zuletzt stattgefunden hat."""
    try:
        conn = _ustariff.get_connection()
        try:
            last_run = conn.execute(
                "SELECT MAX(run_started_at) FROM sales_data_auto_import_log"
            ).fetchone()[0]
            if not last_run:
                return {"last_run": None, "rows": []}
            rows = conn.execute(
                "SELECT bukrs, status, fetched, imported, message, finished_at "
                "FROM sales_data_auto_import_log WHERE run_started_at = ? ORDER BY bukrs",
                (last_run,),
            ).fetchall()
            return {
                "last_run": last_run,
                "rows": [
                    {"bukrs": r[0], "status": r[1], "fetched": r[2], "imported": r[3],
                     "message": r[4], "finished_at": r[5]}
                    for r in rows
                ],
            }
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_sales_data_auto_import_status: Unerwarteter Fehler")
        raise HTTPException(500, f"Auto-Import-Status: {type(exc).__name__}: {exc}")


# G-85 (2026-10-27, Nutzer-Wunsch): Reiter "Sales-Data" - Rechnungen, die an
# Kunden erstellt wurden, automatisiert per SAP-RFC (VBRK/VBRP: Kunden-Nr.,
# Datum, Material, Menge, Preis etc.) in die US-Tariff-Datenbank importieren.
# Nutzt denselben Bridge-Endpunkt /sales/copa-import wie das bestehende
# Sales-Report-Modul (siehe /sales/import oben) - source wird hier fest auf
# "vbrk" (SD-Faktura) gesetzt, da genau diese Rechnungen gemeint sind, nicht
# CO-PA-Einzelposten. Anders als /sales/import (das nur eine Vorschau
# liefert, Speichern ist dort ein separater Schritt /sales/runs) schreibt
# dieser Endpunkt die zurueckgelieferten Zeilen SOFORT dauerhaft in die
# us_tariff.db-Tabelle sales_data ("automatisch importieren" lt. Nutzer-
# Wunsch) - ein erneuter Import ueberschreibt bestehende Positionen
# (UNIQUE(vbeln,posnr), siehe upsert_sales_data()).
class UsTariffSalesImportIn(BaseModel):
    comp_codes:      str = ""
    date_from:       str = ""
    date_to:         str = ""
    customer_filter: str = ""
    material_filter: str = ""
    maxrows:         int = 5000
    sap_auth:        dict | None = None


@app.post("/us-tariff/sales-data/import", tags=["U.S. Tariff"])
def us_tariff_sales_data_import(body: UsTariffSalesImportIn):
    """Importiert SD-Faktura-Positionen (Rechnungen an Kunden) per SAP-RFC
    (VBRK/VBRP ueber die Bridge) und speichert sie dauerhaft in der
    US-Tariff-Datenbank (Tabelle sales_data)."""
    # G-85 Nachtrag (2026-10-27): Nutzer-Meldung "Internal Server Error" ohne
    # sichtbaren Grund im Frontend - try/except mit log.exception() + echter
    # Fehlermeldung im HTTPException-Detail statt Starlettes generischer
    # 500-Plaintext-Antwort, damit der Fehler direkt im Cockpit sichtbar wird.
    try:
        payload = {
            "comp_codes":        body.comp_codes,
            "date_from":         body.date_from,
            "date_to":           body.date_to,
            "source":            "vbrk",   # SD-Faktura (Rechnungen), nicht CO-PA
            "customer_filter":   body.customer_filter,
            "material_filter":   body.material_filter,
            "maxrows":           body.maxrows,
            "_sap_auth":         body.sap_auth,
        }
        result = _bridge_post("/sales/copa-import", payload, timeout=300)
        if result.get("status") == "error":
            raise HTTPException(502, f"SAP-Import fehlgeschlagen: {result.get('message','?')}")
        rows = result.get("rows", [])
        conn = _ustariff.get_connection()
        try:
            saved = _ustariff.upsert_sales_data(conn, rows)
        finally:
            conn.close()
        return {
            "status":   "ok",
            "imported": saved,
            "fetched":  len(rows),
            "warning":  result.get("warning", ""),
            "meta":     result.get("meta", {}),
        }
    except HTTPException:
        raise
    except Exception as exc:
        log.exception("us_tariff_sales_data_import: Unerwarteter Fehler")
        raise HTTPException(500, f"Sales-Data-Import: {type(exc).__name__}: {exc}")


@app.get("/us-tariff/sales-data", tags=["U.S. Tariff"])
def us_tariff_sales_data_list(limit: int = 200, offset: int = 0, search: str = "",
                               date_from: str = "", date_to: str = ""):
    """Listet bereits importierte Sales-Data-Positionen aus der
    US-Tariff-Datenbank (nicht live aus SAP - siehe /sales-data/import)."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.list_sales_data(conn, limit=limit, offset=offset, search=search,
                                              date_from=date_from, date_to=date_to)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_sales_data_list: Unerwarteter Fehler")
        raise HTTPException(500, f"Sales-Data-Liste: {type(exc).__name__}: {exc}")


@app.get("/us-tariff/sales-data/summary", tags=["U.S. Tariff"])
def us_tariff_sales_data_summary():
    """KPI-Kennzahlen fuer den Sales-Data-Reiter (Anzahl Positionen/
    Rechnungen/Kunden, Gesamtbetrag je Waehrung, juengstes Fakturadatum)."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.sales_data_summary(conn)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_sales_data_summary: Unerwarteter Fehler")
        raise HTTPException(500, f"Sales-Data-Summary: {type(exc).__name__}: {exc}")


@app.delete("/us-tariff/sales-data/{entry_id}", tags=["U.S. Tariff"])
def us_tariff_sales_data_delete(entry_id: int):
    """Loescht eine einzelne importierte Sales-Data-Position."""
    try:
        conn = _ustariff.get_connection()
        try:
            deleted = _ustariff.delete_sales_data_entry(conn, entry_id)
        finally:
            conn.close()
        if not deleted:
            raise HTTPException(404, "Sales-Data-Eintrag nicht gefunden")
        return {"status": "ok"}
    except HTTPException:
        raise
    except Exception as exc:
        log.exception("us_tariff_sales_data_delete: Unerwarteter Fehler")
        raise HTTPException(500, f"Sales-Data-Loeschen: {type(exc).__name__}: {exc}")


@app.delete("/us-tariff/sales-data", tags=["U.S. Tariff"])
def us_tariff_sales_data_clear(confirm: bool = False):
    """Loescht ALLE importierten Sales-Data-Positionen (Reset). Erfordert
    confirm=true als Sicherung gegen versehentliches Leeren."""
    if not confirm:
        raise HTTPException(400, "Bestaetigung erforderlich (confirm=true)")
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.clear_sales_data(conn)
        finally:
            conn.close()
    except HTTPException:
        raise
    except Exception as exc:
        log.exception("us_tariff_sales_data_clear: Unerwarteter Fehler")
        raise HTTPException(500, f"Sales-Data-Reset: {type(exc).__name__}: {exc}")


# G-86 (2026-10-27, Nutzer-Wunsch): Purchasing-Data - Gegenstueck zu
# Sales-Data oben, aber fuer Eingangsrechnungen von Lieferanten (MM-
# Rechnungspruefung, RBKP/RSEG) statt Rechnungen an Kunden (VBRK/VBRP).
# Nutzer-Wunsch explizit per Rueckfrage bestaetigt: "Eingangsrechnungen
# (RBKP/RSEG)" - direktes Pendant zu Sales-Data, nur umgekehrte Richtung
# ("Rechnungen von Lieferanten"). Try/except+log.exception() von Anfang an
# eingebaut (Lehre aus dem Sales-Data-500-Fehler oben).
class UsTariffPurchasingImportIn(BaseModel):
    comp_codes:      str = ""
    date_from:       str = ""
    date_to:         str = ""
    vendor_filter:   str = ""
    material_filter: str = ""
    maxrows:         int = 5000
    sap_auth:        dict | None = None


@app.post("/us-tariff/purchasing-data/import", tags=["U.S. Tariff"])
def us_tariff_purchasing_data_import(body: UsTariffPurchasingImportIn):
    """Importiert MM-Rechnungspositionen (Eingangsrechnungen von
    Lieferanten) per SAP-RFC (RBKP/RSEG ueber die Bridge) und speichert sie
    dauerhaft in der US-Tariff-Datenbank (Tabelle purchasing_data)."""
    try:
        payload = {
            "comp_codes":        body.comp_codes,
            "date_from":         body.date_from,
            "date_to":           body.date_to,
            "vendor_filter":     body.vendor_filter,
            "material_filter":   body.material_filter,
            "maxrows":           body.maxrows,
            "_sap_auth":         body.sap_auth,
        }
        result = _bridge_post("/purchasing/mm-import", payload, timeout=300)
        if result.get("status") == "error":
            raise HTTPException(502, f"SAP-Import fehlgeschlagen: {result.get('message','?')}")
        rows = result.get("rows", [])
        conn = _ustariff.get_connection()
        try:
            saved = _ustariff.upsert_purchasing_data(conn, rows)
        finally:
            conn.close()
        return {
            "status":   "ok",
            "imported": saved,
            "fetched":  len(rows),
            "warning":  result.get("warning", ""),
            "meta":     result.get("meta", {}),
        }
    except HTTPException:
        raise
    except Exception as exc:
        log.exception("us_tariff_purchasing_data_import: Unerwarteter Fehler")
        raise HTTPException(500, f"Purchasing-Data-Import: {type(exc).__name__}: {exc}")


@app.get("/us-tariff/purchasing-data", tags=["U.S. Tariff"])
def us_tariff_purchasing_data_list(limit: int = 200, offset: int = 0, search: str = "",
                                    date_from: str = "", date_to: str = ""):
    """Listet bereits importierte Purchasing-Data-Positionen aus der
    US-Tariff-Datenbank (nicht live aus SAP - siehe /purchasing-data/import)."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.list_purchasing_data(conn, limit=limit, offset=offset, search=search,
                                                    date_from=date_from, date_to=date_to)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_purchasing_data_list: Unerwarteter Fehler")
        raise HTTPException(500, f"Purchasing-Data-Liste: {type(exc).__name__}: {exc}")


@app.get("/us-tariff/purchasing-data/summary", tags=["U.S. Tariff"])
def us_tariff_purchasing_data_summary():
    """KPI-Kennzahlen fuer den Purchasing-Data-Reiter (Anzahl Positionen/
    Rechnungen/Lieferanten, Gesamtbetrag je Waehrung, juengstes Rechnungsdatum)."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.purchasing_data_summary(conn)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_purchasing_data_summary: Unerwarteter Fehler")
        raise HTTPException(500, f"Purchasing-Data-Summary: {type(exc).__name__}: {exc}")


@app.delete("/us-tariff/purchasing-data/{entry_id}", tags=["U.S. Tariff"])
def us_tariff_purchasing_data_delete(entry_id: int):
    """Loescht eine einzelne importierte Purchasing-Data-Position."""
    try:
        conn = _ustariff.get_connection()
        try:
            deleted = _ustariff.delete_purchasing_data_entry(conn, entry_id)
        finally:
            conn.close()
        if not deleted:
            raise HTTPException(404, "Purchasing-Data-Eintrag nicht gefunden")
        return {"status": "ok"}
    except HTTPException:
        raise
    except Exception as exc:
        log.exception("us_tariff_purchasing_data_delete: Unerwarteter Fehler")
        raise HTTPException(500, f"Purchasing-Data-Loeschen: {type(exc).__name__}: {exc}")


@app.delete("/us-tariff/purchasing-data", tags=["U.S. Tariff"])
def us_tariff_purchasing_data_clear(confirm: bool = False):
    """Loescht ALLE importierten Purchasing-Data-Positionen (Reset).
    Erfordert confirm=true als Sicherung gegen versehentliches Leeren."""
    if not confirm:
        raise HTTPException(400, "Bestaetigung erforderlich (confirm=true)")
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.clear_purchasing_data(conn)
        finally:
            conn.close()
    except HTTPException:
        raise
    except Exception as exc:
        log.exception("us_tariff_purchasing_data_clear: Unerwarteter Fehler")
        raise HTTPException(500, f"Purchasing-Data-Reset: {type(exc).__name__}: {exc}")


# G-89 (2026-10-27, Nutzer-Wunsch): Wareneingang - Gegenstueck zu Sales-
# Data/Purchasing-Data oben, aber fuer Materialbelege (wie SAP-Transaktion
# MB51, aus MKPF+MSEG). Import laeuft ueber sap_db/Sybase-ASE-Direktzugriff
# statt RFC, siehe worker/handlers.py::goods_receipt_report(). Default-
# Bewegungsart im Frontend ist "101,102" (Wareneingang zum Bestellung +
# Stornierung), siehe Nutzer-Rueckfrage/-Nachtrag.
class UsTariffGoodsReceiptImportIn(BaseModel):
    date_from: str = ""
    date_to:   str = ""
    werks:     str = ""
    matnr:     str = ""
    bwart:     str = "101,102"
    lifnr:     str = ""
    kunnr:     str = ""
    maxrows:   int = 5000


@app.post("/us-tariff/goods-receipt/import", tags=["U.S. Tariff"])
def us_tariff_goods_receipt_import(body: UsTariffGoodsReceiptImportIn):
    """Importiert Materialbelege (Wareneingang, wie MB51) per Sybase-ASE-
    Direktzugriff (RBKP/RSEG-unabhaengig - eigene DB-Verbindung) und
    speichert sie dauerhaft in der US-Tariff-Datenbank (Tabelle
    goods_receipts)."""
    try:
        payload = {
            "date_from": body.date_from,
            "date_to":   body.date_to,
            "werks":     body.werks,
            "matnr":     body.matnr,
            "bwart":     body.bwart,
            "lifnr":     body.lifnr,
            "kunnr":     body.kunnr,
            "maxrows":   body.maxrows,
        }
        result = _bridge_post("/goods-receipt/mb51-import", payload, timeout=300)
        if result.get("status") == "error":
            raise HTTPException(502, f"SAP-Import fehlgeschlagen: {result.get('message','?')}")
        rows = result.get("rows", [])
        conn = _ustariff.get_connection()
        try:
            saved = _ustariff.upsert_goods_receipts(conn, rows)
        finally:
            conn.close()
        return {
            "status":   "ok",
            "imported": saved,
            "fetched":  len(rows),
            "warning":  result.get("warning", ""),
            "meta":     result.get("meta", {}),
        }
    except HTTPException:
        raise
    except Exception as exc:
        log.exception("us_tariff_goods_receipt_import: Unerwarteter Fehler")
        raise HTTPException(500, f"Wareneingang-Import: {type(exc).__name__}: {exc}")


class UsTariffGoodsReceiptImportByBukrsIn(BaseModel):
    bukrs:   str = "0440"
    bwart:   str = "101,102"
    maxrows: int = 5000


@app.post("/us-tariff/goods-receipt/import-by-bukrs", tags=["U.S. Tariff"])
def us_tariff_goods_receipt_import_by_bukrs(body: UsTariffGoodsReceiptImportByBukrsIn):
    """G-102: Importiert Wareneingang (MB51, Tabelle goods_receipts) fuer
    einen Buchungskreis OHNE Werk-Filter - stattdessen praezise ueber die
    bereits per RFC/BUKRS korrekt zugeordneten Bestellnummern (EBELN) aus
    purchasing_data (vermeidet eine unsichere/widerspruechliche Werk-
    Zuordnung, siehe purchasing_data_bestellungen_by_bukrs()).
    Datumsbereich: Rechnungsdatum-Minimum aus purchasing_data bis heute
    (deckt die ca. 4-woechige Goods-in-Transit-Laufzeit und spaetere
    physische Wareneingaenge ab)."""
    try:
        conn = _ustariff.get_connection()
        try:
            basis = _ustariff.purchasing_data_bestellungen_by_bukrs(conn, body.bukrs)
        finally:
            conn.close()

        bestellungen = basis["bestellungen"]
        if not bestellungen:
            return {
                "status": "ok", "imported": 0, "fetched": 0,
                "message": f"Keine Bestellungen (EBELN) in purchasing_data fuer Buchungskreis {body.bukrs} gefunden.",
                "ebeln_count": 0,
            }

        date_from = basis["date_from"] or ""
        date_to   = datetime.now().strftime("%Y%m%d")

        payload = {
            "date_from": date_from,
            "date_to":   date_to,
            "bwart":     body.bwart,
            "ebeln":     ",".join(bestellungen),
            "maxrows":   body.maxrows,
        }
        result = _bridge_post("/goods-receipt/mb51-import", payload, timeout=300)
        if result.get("status") == "error":
            raise HTTPException(502, f"SAP-Import fehlgeschlagen: {result.get('message','?')}")
        rows = result.get("rows", [])
        conn = _ustariff.get_connection()
        try:
            saved = _ustariff.upsert_goods_receipts(conn, rows)
        finally:
            conn.close()
        return {
            "status":      "ok",
            "imported":    saved,
            "fetched":     len(rows),
            "ebeln_count": len(bestellungen),
            "date_from":   date_from,
            "date_to":     date_to,
            "bukrs":       body.bukrs,
            "warning":     result.get("warning", ""),
            "meta":        result.get("meta", {}),
        }
    except HTTPException:
        raise
    except Exception as exc:
        log.exception("us_tariff_goods_receipt_import_by_bukrs: Unerwarteter Fehler")
        raise HTTPException(500, f"Wareneingang-Import (je Buchungskreis): {type(exc).__name__}: {exc}")


# G-109 (2026-11-02, Nutzer-Wunsch): Proxy-Endpoints zur Bridge fuer die
# Sybase-ASE/ODBC-Verbindungsdaten (Server/Port/DB/Benutzer/Passwort), die
# fuer genau diesen MB51-Import (und COPA-/MM-Import) benutzt werden - siehe
# worker/bridge.py: /sap-db-connection/status, /save, /test. ANDERE
# Verbindung als das RFC-/SAP-GUI-Login (eigener DB-Service-Account). Das
# Cockpit spricht nur mit dem Orchestrator, daher reine Durchreiche ohne
# eigene Logik - die Bridge besitzt die .env und den laufenden Prozess.
class UsTariffSapDbConnectionIn(BaseModel):
    host: str = ""
    port: str = ""
    dbname: str = ""
    user: str = ""
    password: str = ""
    schema: str = ""


@app.get("/us-tariff/sap-db-connection", tags=["U.S. Tariff"])
def us_tariff_sap_db_connection_status():
    """Aktuelle (nicht-geheime) ODBC-Verbindungsdaten fuer den MB51-/COPA-/
    MM-Import - siehe worker/bridge.py:/sap-db-connection/status."""
    return _bridge_get("/sap-db-connection/status")


@app.post("/us-tariff/sap-db-connection", tags=["U.S. Tariff"])
def us_tariff_sap_db_connection_save(body: UsTariffSapDbConnectionIn):
    """Speichert neue ODBC-Zugangsdaten (Passwort wird in der Bridge
    verschluesselt abgelegt) und testet die Verbindung sofort - siehe
    worker/bridge.py:/sap-db-connection/save."""
    return _bridge_post("/sap-db-connection/save", body.dict(), timeout=30)


@app.post("/us-tariff/sap-db-connection/test", tags=["U.S. Tariff"])
def us_tariff_sap_db_connection_test():
    """Testet die aktuell gesetzte ODBC-Verbindung ohne zu speichern - siehe
    worker/bridge.py:/sap-db-connection/test."""
    return _bridge_post("/sap-db-connection/test", {}, timeout=30)


@app.get("/us-tariff/goods-receipt", tags=["U.S. Tariff"])
def us_tariff_goods_receipt_list(limit: int = 200, offset: int = 0, search: str = "",
                                  date_from: str = "", date_to: str = ""):
    """Listet bereits importierte Wareneingangs-Positionen aus der
    US-Tariff-Datenbank (nicht live aus SAP - siehe /goods-receipt/import)."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.list_goods_receipts(conn, limit=limit, offset=offset, search=search,
                                                  date_from=date_from, date_to=date_to)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_goods_receipt_list: Unerwarteter Fehler")
        raise HTTPException(500, f"Wareneingang-Liste: {type(exc).__name__}: {exc}")


@app.get("/us-tariff/goods-receipt/summary", tags=["U.S. Tariff"])
def us_tariff_goods_receipt_summary():
    """KPI-Kennzahlen fuer den Wareneingang-Reiter (Anzahl Positionen/
    Materialbelege/Materialien, juengstes Buchungsdatum)."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.goods_receipts_summary(conn)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_goods_receipt_summary: Unerwarteter Fehler")
        raise HTTPException(500, f"Wareneingang-Summary: {type(exc).__name__}: {exc}")


@app.post("/us-tariff/tariff-db/import-excel", tags=["U.S. Tariff"])
async def us_tariff_db_import_excel(file: UploadFile = File(...)):
    """G-178 (2026-11-16, Nutzer-Meldung "Details-Zusammenfassung zeigt fuer
    Oktober keine Zoll/Claim-Werte, obwohl PDF und CBP-Report importiert
    wurden"): der urspruengliche Tariff-DB-Import (G-91/G-94) war eine
    einmalige Migration ohne Upload-Moeglichkeit - DB_Tariff.xlsx wurde seit
    September 2026 nicht mehr nachimportiert. Macht den Import wiederholbar
    (analog zu /us-tariff/cbp-report/import-excel), damit der Nutzer
    monatlich eine aktualisierte DB_Tariff.xlsx (Blatt 'Data') selbst
    hochladen kann - ein erneuter Import ersetzt die enthaltenen Monate
    komplett (siehe import_tariff_db_from_excel()-Docstring), unabhaengig
    vom (typischerweise wechselnden, kumulativen) Dateinamen."""
    if not (file.filename or "").lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(400, "Bitte eine Excel-Datei (.xlsx) hochladen.")
    xlsx_bytes = await file.read()

    # G-45-Muster (siehe CBP-Report-Import oben): Connection erst INNERHALB
    # der per run_in_threadpool ausgefuehrten Funktion oeffnen.
    def _do_import_tariff_db():
        conn = _ustariff.get_connection()
        try:
            return _ustariff.import_tariff_db_from_excel(conn, xlsx_bytes, file.filename)
        finally:
            conn.close()

    try:
        result = await run_in_threadpool(_do_import_tariff_db)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        log.exception("Tariff-DB-Excel-Import fehlgeschlagen")
        raise HTTPException(500, f"Excel konnte nicht verarbeitet werden: {exc}")
    log.info("U.S.-Tariff: Tariff-DB aus Excel importiert (%s): %s Zeile(n), Monate %s.",
              file.filename, result["rows_imported"], result["months_replaced"])
    return result


@app.get("/us-tariff/tariff-db/imports", tags=["U.S. Tariff"])
def us_tariff_db_imports(limit: int = 50):
    """G-178: Import-Historie des Tariff-DB-Imports (analog zu
    /us-tariff/cbp-report/imports)."""
    conn = _ustariff.get_connection()
    try:
        return _ustariff.list_tariff_db_imports(conn, limit=limit)
    finally:
        conn.close()


@app.get("/us-tariff/tariff-db", tags=["U.S. Tariff"])
def us_tariff_db_list(limit: int = 500, offset: int = 0, search: str = "",
                       date_from: str = "", date_to: str = ""):
    """G-91 (2026-10-29)/G-178 (2026-11-16): listet die aus DB_Tariff.xlsx
    importierten Zeilen (tariff_db_import) - eine Zeile je Entry-Nr.+Line
    Item, mit saemtlichen 78 Originalfeldern der Excel. Seit G-178 per
    /us-tariff/tariff-db/import-excel wiederholt (monatlich) nachimportierbar,
    nicht mehr nur der einmalige G-91-Erstimport."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.list_tariff_db(conn, search=search, date_from=date_from,
                                             date_to=date_to, limit=limit, offset=offset)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_db_list: Unerwarteter Fehler")
        raise HTTPException(500, f"Tariff-DB-Liste: {type(exc).__name__}: {exc}")


@app.get("/us-tariff/tariff-db/summary", tags=["U.S. Tariff"])
def us_tariff_db_summary():
    """G-91: KPI-Kennzahlen fuer den Tariff-DB-Abschnitt (Anzahl Zeilen/
    Entries/Materialien, Summe TAX, Zeitraum)."""
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.tariff_db_summary(conn)
        finally:
            conn.close()
    except Exception as exc:
        log.exception("us_tariff_db_summary: Unerwarteter Fehler")
        raise HTTPException(500, f"Tariff-DB-Summary: {type(exc).__name__}: {exc}")


@app.delete("/us-tariff/goods-receipt/{entry_id}", tags=["U.S. Tariff"])
def us_tariff_goods_receipt_delete(entry_id: int):
    """Loescht eine einzelne importierte Wareneingangs-Position."""
    try:
        conn = _ustariff.get_connection()
        try:
            deleted = _ustariff.delete_goods_receipts_entry(conn, entry_id)
        finally:
            conn.close()
        if not deleted:
            raise HTTPException(404, "Wareneingang-Eintrag nicht gefunden")
        return {"status": "ok"}
    except HTTPException:
        raise
    except Exception as exc:
        log.exception("us_tariff_goods_receipt_delete: Unerwarteter Fehler")
        raise HTTPException(500, f"Wareneingang-Loeschen: {type(exc).__name__}: {exc}")


@app.delete("/us-tariff/goods-receipt", tags=["U.S. Tariff"])
def us_tariff_goods_receipt_clear(confirm: bool = False):
    """Loescht ALLE importierten Wareneingangs-Positionen (Reset). Erfordert
    confirm=true als Sicherung gegen versehentliches Leeren."""
    if not confirm:
        raise HTTPException(400, "Bestaetigung erforderlich (confirm=true)")
    try:
        conn = _ustariff.get_connection()
        try:
            return _ustariff.clear_goods_receipts(conn)
        finally:
            conn.close()
    except HTTPException:
        raise
    except Exception as exc:
        log.exception("us_tariff_goods_receipt_clear: Unerwarteter Fehler")
        raise HTTPException(500, f"Wareneingang-Reset: {type(exc).__name__}: {exc}")


# G-59 (2026-10-20): Nutzer-Wunsch - neues Cockpit-Modul "Gewaehrleistung"
# (Warranty) fuer die von Hyundai/KIA zurueckgemeldeten Gewaehrleistungs-
# faelle am Motor-Kettensystem (siehe warranty_extractor.py fuer die
# vollstaendige fachliche Herleitung - Dedup-Schluessel, Hersteller-Aera
# Schaeffler/CATENSYS, Chain-Ladder-IFRS-Rueckstellung).
class WarrantySettingsIn(BaseModel):
    native_currency:         str = ""
    fx_rate_to_eur:          str = ""
    fx_rate_note:            str = ""
    fx_rate_asof:            str = ""
    warranty_period_months:  str = ""


# G-63 (2026-10-20): Stammdaten eines Buchungskreises (rechtliche Einheit) -
# ersetzt den vormals einzigen globalen FX-Kurs in WarrantySettingsIn.
class WarrantyBuchungskreisIn(BaseModel):
    land:             str = ""
    kunde_label:      str = ""
    native_currency:  str = ""
    fx_rate_to_eur:   str = ""
    fx_rate_note:     str = ""
    fx_rate_asof:     str = ""


# G-65 (2026-10-20, Nutzer-Wunsch): Kunden-/Buchungskreis-individuelle
# Gewaehrleistungsvereinbarung (z.B. Hyundai: 7 Jahre ODER 150.000 km, je
# nachdem was frueher eintritt) - Reiter "Kunden-Konfiguration".
# G-66/G-67 (2026-10-21, Nutzer-Wunsch): reserve_method erlaubt zusaetzlich,
# die Berechnungsmethode der IFRS-Rueckstellung je Buchungskreis manuell
# festzulegen ('' / 'auto' = automatisch wie bisher, 'weibull', 'survival',
# 'chain_ladder' - G-67: Chain-Ladder auch als primaere Methode waehlbar).
class WarrantyTermsIn(BaseModel):
    warranty_months:      str = ""
    warranty_km:           str = ""
    warranty_terms_note:   str = ""
    reserve_method:        str = ""


# G-70 (2026-10-21, Nutzer-Wunsch): "Technischer Faktor" - Pauschalabzug (in
# %), den der Kunde (z.B. Hyundai) bei laufenden Zahlungen wegen Gewaehr-
# leistung/Reklamation aus Werkstaetten von Endverbrauchern einbehaelt -
# Reiter "Kunde-Argument".
class TechnicalDeductionIn(BaseModel):
    technical_deduction_pct:   str = ""
    technical_deduction_note:  str = ""


def _do_import_warranty_excel(xlsx_bytes, file_name, uploaded_by, buchungskreis, land):
    # G-45-Threadsafety-Fix (siehe cbp-report/import-excel oben): die
    # SQLite-Connection wird HIER, innerhalb der im Threadpool
    # ausgefuehrten Funktion, erzeugt - nicht im Async-Handler und dann
    # hereingereicht - sonst "SQLite objects created in a thread can only
    # be used in that same thread".
    conn = _warranty.get_connection()
    try:
        return _warranty.import_warranty_claims_from_excel(
            conn, xlsx_bytes, file_name, uploaded_by=uploaded_by,
            buchungskreis=buchungskreis or None, land=land or None)
    finally:
        conn.close()


@app.post("/warranty/import-excel", tags=["Gewaehrleistung"])
async def warranty_import_excel(file: UploadFile = File(...), buchungskreis: str = Form(""), land: str = Form("")):
    """Importiert Gewaehrleistungs-Rohdaten (Blatt 'DB') aus einer
    hochgeladenen Excel-Datei. G-63: gilt fuer alle Kunden/Laender/
    Buchungskreise - buchungskreis/land ordnen diesen Import einer
    rechtlichen Einheit zu (leer = bisheriger Platzhalter, Hyundai/KIA-
    Korea-Datenquelle). Ein erneuter Import ersetzt Zeilen mit demselben
    Schluessel (notification/R-O-No/SEQ) statt sie zu duplizieren."""
    if not (file.filename or "").lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(400, "Bitte eine Excel-Datei (.xlsx) hochladen.")
    xlsx_bytes = await file.read()
    try:
        result = await run_in_threadpool(_do_import_warranty_excel, xlsx_bytes, file.filename, "", buchungskreis, land)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        log.exception("Gewaehrleistung-Excel-Import fehlgeschlagen")
        raise HTTPException(500, f"Excel konnte nicht verarbeitet werden: {exc}")
    log.info("Gewaehrleistung: Excel importiert (%s, Buchungskreis=%s): %s Zeile(n), %s administrativ, %s verworfen.",
              file.filename, result.get("buchungskreis") or "(aus Datei)", result["rows_imported"],
              result["rows_admin"], result["rows_skipped"])
    return result


@app.get("/warranty/imports", tags=["Gewaehrleistung"])
def warranty_imports(limit: int = 50, kind: str = ""):
    """Import-Historie des Gewaehrleistungs-Moduls (Schadendaten UND
    Stueckzahl/Exposure-Importe - G-64; optional per kind filterbar:
    'claims' oder 'sales_units')."""
    conn = _warranty.get_connection()
    try:
        return _warranty.list_warranty_imports(conn, limit=limit, kind=kind or None)
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# G-64 (2026-10-20): Verkaufte Stueckzahl (Exposure-Daten) - Grundlage einer
# echten, zensierten Survival-Analyse der IFRS-Rueckstellung statt der
# bisherigen Weibull-Naeherung auf Schadendaten allein (siehe TODO bei
# _fit_weibull() in warranty_extractor.py und get_ifrs_provision()).
# ---------------------------------------------------------------------------

def _do_import_sales_units_excel(xlsx_bytes, file_name, uploaded_by, buchungskreis):
    conn = _warranty.get_connection()
    try:
        return _warranty.import_sales_units_from_excel(
            conn, xlsx_bytes, file_name, uploaded_by=uploaded_by,
            buchungskreis=buchungskreis or None)
    finally:
        conn.close()


@app.post("/warranty/sales-units/import-excel", tags=["Gewaehrleistung"])
async def warranty_sales_units_import_excel(file: UploadFile = File(...), buchungskreis: str = Form("")):
    """Importiert verkaufte Stueckzahl (Exposure-Daten) aus dem SAP-SD-
    Rechnungsexport (Blatt 'Sales': Company Code/Sold-To Party/Material/
    Billing Date/Billed Quantity/...). G-64: gilt fuer alle Kunden/Laender/
    Buchungskreise - der Buchungskreis wird je Zeile direkt aus der Spalte
    'Company Code' uebernommen; buchungskreis dient nur als Rueckfallwert,
    falls eine Datei diese Spalte (noch) nicht enthaelt. Sobald fuer einen
    Buchungskreis Stueckzahl vorliegt, stellt die IFRS-Rueckstellung
    (/warranty/ifrs-provision) fuer GENAU DIESEN Buchungskreis automatisch
    von der Weibull-Naeherung auf eine echte Survival-Analyse um. Ein
    erneuter Import derselben Datei ersetzt deren Zeilen (keine Duplikate)."""
    if not (file.filename or "").lower().endswith((".xlsx", ".xlsm")):
        raise HTTPException(400, "Bitte eine Excel-Datei (.xlsx) hochladen.")
    xlsx_bytes = await file.read()
    try:
        result = await run_in_threadpool(_do_import_sales_units_excel, xlsx_bytes, file.filename, "", buchungskreis)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception as exc:
        log.exception("Gewaehrleistung-Stueckzahl-Import fehlgeschlagen")
        raise HTTPException(500, f"Excel konnte nicht verarbeitet werden: {exc}")
    log.info("Gewaehrleistung: Stueckzahl importiert (%s): %s Zeile(n), %s verworfen, Buchungskreis(e): %s.",
              file.filename, result["rows_imported"], result["rows_skipped"],
              ", ".join(result.get("buchungskreise") or []) or "-")
    return result


@app.get("/warranty/sales-units/overview", tags=["Gewaehrleistung"])
def warranty_sales_units_overview():
    """Zusammenfassung der importierten Stueckzahl je Buchungskreis (fuer
    den Import-Tab - wie viele Einheiten/Zeitraum bereits vorliegen)."""
    conn = _warranty.get_connection()
    try:
        return _warranty.get_sales_units_overview(conn)
    finally:
        conn.close()


@app.delete("/warranty/imports/{kind}/{file_name}", tags=["Gewaehrleistung"])
def warranty_delete_import(kind: str, file_name: str):
    """G-69 (2026-10-21): Loescht einen abgeschlossenen Import vollstaendig
    (Rohdaten-Zeilen UND Import-Historie-Eintrag) - fuer den Fall, dass
    dieselbe fachliche Datei unter neuem Dateinamen erneut importiert
    wurde (Replace-on-Reimport erkennt nur denselben Dateinamen als
    Duplikat) und die alte Version sonst doppelt in alle Summen
    einfliesst. kind: 'claims' oder 'sales_units'."""
    conn = _warranty.get_connection()
    try:
        return _warranty.delete_import(conn, file_name, kind)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    finally:
        conn.close()


@app.get("/warranty/overview", tags=["Gewaehrleistung"])
def warranty_overview():
    """Gesamt-Kennzahlen: Fallzahl, Kosten (Landeswaehrung + EUR-Umrechnung),
    Zeitraum, Aufteilung nach Hersteller-Aera/Bauteilkategorie/Hersteller."""
    conn = _warranty.get_connection()
    try:
        return _warranty.get_overview(conn)
    finally:
        conn.close()


@app.get("/warranty/rd-feedback", tags=["Gewaehrleistung"])
def warranty_rd_feedback(limit_top: int = 20):
    """Teil a) des Nutzer-Wunsches: Haeufigkeits-/Musteranalyse je
    Bauteil, Fehlerbild (DTC/phenomenon) und Motor-/Fahrzeugtyp fuer R+D
    zur Ursachen- und Loesungsfindung."""
    conn = _warranty.get_connection()
    try:
        return _warranty.get_rd_feedback(conn, limit_top=limit_top)
    finally:
        conn.close()


@app.get("/warranty/sales-argument", tags=["Gewaehrleistung"])
def warranty_sales_argument():
    """Teil b) des Nutzer-Wunsches: Evidenz-Zusammenstellung fuer die
    Kunden-Verhandlung (Hersteller-Aera, DTC-Korrelation, Ausfallzeitpunkt-
    Verteilung) - OB ein gemeldeter Fehler tatsaechlich dem eigenen
    Produkt zuzurechnen ist."""
    conn = _warranty.get_connection()
    try:
        return _warranty.get_sales_argument(conn)
    finally:
        conn.close()


@app.get("/warranty/ifrs-provision", tags=["Gewaehrleistung"])
def warranty_ifrs_provision(as_of: str = "", buchungskreis: str = ""):
    """Teil c) des Nutzer-Wunsches: IFRS-Gewaehrleistungsrueckstellung -
    Weibull-Kurven-Fit (primaer) mit Chain-Ladder als Vergleichsrechnung,
    JE BUCHUNGSKREIS (G-63: gilt nicht nur fuer einen Kunden/eine
    Gesellschaft in Korea) plus nach EUR konsolidierte Konzern-Summe.
    buchungskreis filtert optional auf genau eine rechtliche Einheit."""
    conn = _warranty.get_connection()
    try:
        return _warranty.get_ifrs_provision(conn, as_of=as_of or None, buchungskreis=buchungskreis or None)
    finally:
        conn.close()


@app.get("/warranty/buchungskreise", tags=["Gewaehrleistung"])
def warranty_buchungskreise_list():
    """G-63: Stammdaten aller Buchungskreise (Land, Kunde-Label, funktionale
    Waehrung, FX-Kurs -> EUR) - ersetzt den vormals einzigen globalen
    FX-Kurs aus /warranty/settings."""
    conn = _warranty.get_connection()
    try:
        return _warranty.get_buchungskreise(conn)
    finally:
        conn.close()


@app.post("/warranty/buchungskreise/{code}", tags=["Gewaehrleistung"])
def warranty_buchungskreise_upsert(code: str, body: WarrantyBuchungskreisIn):
    """Legt einen Buchungskreis an oder aktualisiert dessen Stammdaten."""
    conn = _warranty.get_connection()
    try:
        return _warranty.upsert_buchungskreis(conn, code, body.dict(), updated_by="")
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    finally:
        conn.close()


@app.post("/warranty/buchungskreise/{code}/warranty-terms", tags=["Gewaehrleistung"])
def warranty_buchungskreise_warranty_terms(code: str, body: WarrantyTermsIn):
    """G-65: Setzt/aendert NUR die Gewaehrleistungsvereinbarung (Dauer in
    Monaten/Kilometerlimit/Notiz) eines bereits existierenden
    Buchungskreises - Reiter 'Kunden-Konfiguration'. Laesst Land/Kunde-
    Label/Waehrung/FX-Kurs dieses Buchungskreises unberuehrt (siehe
    upsert_buchungskreis_warranty_terms()). G-66/G-67: reserve_method legt
    zusaetzlich die Berechnungsmethode der IFRS-Rueckstellung fuer diesen
    Buchungskreis manuell fest ('' / 'auto' = automatisch, 'weibull',
    'survival', 'chain_ladder')."""
    conn = _warranty.get_connection()
    try:
        return _warranty.upsert_buchungskreis_warranty_terms(
            conn, code, warranty_months=body.warranty_months, warranty_km=body.warranty_km,
            warranty_terms_note=body.warranty_terms_note, reserve_method=body.reserve_method,
            updated_by="")
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    finally:
        conn.close()


@app.post("/warranty/buchungskreise/{code}/technical-deduction", tags=["Gewaehrleistung"])
def warranty_buchungskreise_technical_deduction(code: str, body: TechnicalDeductionIn):
    """G-70 (2026-10-21, Nutzer-Wunsch): Setzt/aendert NUR den "technischen
    Faktor" (Pauschalabzug in % bei laufenden Zahlungen wegen Gewaehr-
    leistung/Reklamation) eines bereits existierenden Buchungskreises -
    Reiter 'Kunde-Argument'. Laesst alle anderen Stammdaten dieses
    Buchungskreises unberuehrt (siehe upsert_buchungskreis_technical_deduction())."""
    conn = _warranty.get_connection()
    try:
        return _warranty.upsert_buchungskreis_technical_deduction(
            conn, code, technical_deduction_pct=body.technical_deduction_pct,
            technical_deduction_note=body.technical_deduction_note, updated_by="")
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    finally:
        conn.close()


@app.get("/warranty/kunde-argument", tags=["Gewaehrleistung"])
def warranty_kunde_argument(buchungskreis: str = "", sales_buchungskreis: str = ""):
    """G-70 (2026-10-21, Nutzer-Wunsch): Vergleicht den vom Kunden (z.B.
    Hyundai) bei laufenden Zahlungen einbehaltenen "technischen Faktor"
    (Pauschalabzug in % wegen Gewaehrleistung/Reklamation) mit den
    tatsaechlichen Gewaehrleistungskosten - monatlich/jaehrlich, plus
    strengere Lebenszeit-Kostenquote aus der IFRS-Hochrechnung als
    Gegenprobe. buchungskreis: Schadenfaelle-Buchungskreis (leer =
    Platzhalter-Buchungskreis der bisherigen Hyundai/KIA-Korea-Quelle).
    sales_buchungskreis: optional die Stueckzahl-/Umsatzdaten auf einen
    bestimmten Buchungskreis-Code filtern (leer = alle)."""
    conn = _warranty.get_connection()
    try:
        return _warranty.get_kunde_argument(
            conn, buchungskreis=buchungskreis or None, sales_buchungskreis=sales_buchungskreis or None)
    finally:
        conn.close()


@app.get("/warranty/settings", tags=["Gewaehrleistung"])
def warranty_settings_get():
    conn = _warranty.get_connection()
    try:
        return _warranty.get_settings(conn)
    finally:
        conn.close()


@app.post("/warranty/settings", tags=["Gewaehrleistung"])
def warranty_settings_update(body: WarrantySettingsIn):
    values = {k: v for k, v in body.dict().items() if v}
    conn = _warranty.get_connection()
    try:
        return _warranty.update_settings(conn, values, updated_by="")
    finally:
        conn.close()


# G-61 (2026-10-20): Nutzer-Wunsch - Export (Excel/Word/PDF) der drei
# Gewaehrleistungs-Auswertungen (IFRS-Rueckstellung, R+D-Feedback,
# Sales-Argument). Die eigentliche Datei-Erzeugung liegt vollstaendig in
# warranty_export.py (build_export) - hier nur Routing/Validierung und
# Rueckgabe als binaere Response, analog zu den bestehenden Excel-Downloads
# (siehe z.B. /ap-aging/export oben).
_WARRANTY_EXPORT_FORMATS = {"xlsx", "docx", "pdf"}
_WARRANTY_EXPORT_REPORTS = {"ifrs-provision", "rd-feedback", "sales-argument", "kunde-argument"}


@app.get("/warranty/{report}/export", tags=["Gewaehrleistung"])
def warranty_export(report: str, format: str = "xlsx", as_of: str = "", limit_top: int = 20,
                     buchungskreis: str = "", lang: str = "de"):
    """Export einer der vier Gewaehrleistungs-Auswertungen als Datei.

    report: ifrs-provision | rd-feedback | sales-argument | kunde-argument
    format: xlsx | docx | pdf
    as_of:  nur fuer ifrs-provision - Berechnungsstichtag (YYYY-MM-DD), leer = heute
    limit_top: nur fuer rd-feedback - Anzahl Top-Eintraege je Auswertung
    buchungskreis: nur fuer ifrs-provision - optional auf eine rechtliche Einheit filtern (leer = alle)
    lang: G-72 - "de" (Default) oder "en", folgt dem EN/DE-Schalter des Cockpits;
          bisher nur fuer kunde-argument vollstaendig bilingual (siehe warranty_export.py)
    """
    if report not in _WARRANTY_EXPORT_REPORTS:
        raise HTTPException(404, f"Unbekannter Bericht: {report}")
    fmt = (format or "xlsx").lower()
    if fmt not in _WARRANTY_EXPORT_FORMATS:
        raise HTTPException(400, f"Unbekanntes Format: {format} (erlaubt: xlsx, docx, pdf)")
    lang = "en" if (lang or "de").lower().startswith("en") else "de"

    conn = _warranty.get_connection()
    try:
        content, filename, mime = _warranty_export.build_export(
            report, fmt, conn, lang=lang, as_of=as_of or None, limit_top=limit_top, buchungskreis=buchungskreis or None)
    except ValueError as exc:
        raise HTTPException(400, str(exc))
    except Exception:
        log.exception("Gewaehrleistung-Export fehlgeschlagen (report=%s, format=%s)", report, fmt)
        raise HTTPException(500, "Export konnte nicht erzeugt werden.")
    finally:
        conn.close()

    return Response(
        content=content,
        media_type=mime,
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# ══════════════════════════════════════════════════════════════════════════
# G-277 (2026-12-01): Claude-Konsole (Programmier- und Kommunikationskonsole)
# Siehe orchestrator/claude_console.py. Anmeldung bei Claude ueber den API-Key
# aus der KI-Konfiguration (/ai_config); Claude liest nur, Aenderungen/Befehle
# werden vorgeschlagen und erst nach Klick in cockpit/claude-console.html ausgefuehrt.
# ══════════════════════════════════════════════════════════════════════════
import claude_console as _cconsole

def _cconsole_credentials():
    with SessionLocal() as _db:
        _row = _db.query(AiConfig).first()
        _key = ((_row.api_key if _row and (_row.provider or "claude") == "claude" else "") or os.getenv("ANTHROPIC_API_KEY", ""))
        _model = (_row.model if _row else "") or ""
    return _key, _model

# G-281 (2026-12-03): zusaetzliche benannte Zugaenge (ConsoleAccount) – account_id=None
# oder "primary" liefert weiterhin den globalen Zugang (_cconsole_credentials) zurueck.
def _cconsole_account_credentials(account_id):
    if not account_id or account_id == "primary":
        key, model = _cconsole_credentials()
        return key, model, "Haupt-Zugang (KI-Konfiguration)"
    with SessionLocal() as _db:
        _row = _db.query(ConsoleAccount).filter(ConsoleAccount.id == int(account_id)).first()
        if not _row:
            return "", "", ""
        return _row.api_key, (_row.model or ""), _row.label

def _cconsole_list_accounts():
    with SessionLocal() as _db:
        rows = _db.query(ConsoleAccount).order_by(ConsoleAccount.id).all()
        return [{"id": r.id, "label": r.label} for r in rows]

# G-282 (2026-12-03): Versand des Anmelde-Codes per E-Mail (Konsolen-Login fuer eine
# zweite Person) - nutzt die bestehende, globale SMTP-Konfiguration (Rueckstellung-Modul,
# "Rückstellung -> SMTP-Konfiguration"), da dies die einzige im Projekt gepflegte SMTP-
# Konfiguration ist.
def _cconsole_send_code(email: str, code: str) -> bool:
    import smtplib, ssl
    from email.mime.text import MIMEText
    with SessionLocal() as _db:
        cfg = _get_rueck_smtp(_db)
    if not cfg or not cfg.smtp_host:
        log.warning("Claude-Konsole: Login-Code nicht gesendet - kein SMTP konfiguriert.")
        return False
    try:
        body_lines = [
            f"Ihr Anmelde-Code fuer die YCONN Claude-Konsole: {code}",
            "",
            f"Der Code ist {_cconsole.CODE_TTL_SEC // 60} Minuten gueltig.",
            "Falls Sie diesen Code nicht angefordert haben, ignorieren Sie diese E-Mail.",
        ]
        msg = MIMEText("\n".join(body_lines), "plain", "utf-8")
        msg["Subject"] = f"[YCONN] Anmelde-Code Claude-Konsole: {code}"
        msg["From"] = cfg.smtp_from or cfg.smtp_user
        msg["To"] = email
        if cfg.smtp_tls == 2:
            with smtplib.SMTP_SSL(cfg.smtp_host, cfg.smtp_port, context=ssl.create_default_context(), timeout=15) as s:
                if cfg.smtp_user: s.login(cfg.smtp_user, cfg.smtp_pass)
                s.sendmail(msg["From"], [email], msg.as_string())
        else:
            with smtplib.SMTP(cfg.smtp_host, cfg.smtp_port, timeout=15) as s:
                if cfg.smtp_tls == 1: s.starttls()
                if cfg.smtp_user: s.login(cfg.smtp_user, cfg.smtp_pass)
                s.sendmail(msg["From"], [email], msg.as_string())
        log.info("Claude-Konsole: Login-Code an %s gesendet.", email)
        return True
    except Exception as exc:
        log.warning("Claude-Konsole: Login-Code-Versand an %s fehlgeschlagen: %s", email, exc)
        return False

app.include_router(_cconsole.build_router(
    _cconsole_credentials, _cconsole_account_credentials, _cconsole_list_accounts, _cconsole_send_code
))
