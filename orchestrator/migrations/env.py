"""
YCONN Orchestrator - Alembic env.py
=====================================
Bindet main.py's bestehende SQLAlchemy-Objekte (Base, engine, _load_db_path)
ein, statt eine zweite, parallele DB-Konfiguration zu pflegen.

WICHTIG - Sicherheit beim Import von main.py:
main.py ist zugleich die FastAPI-App (uvicorn main:app) UND die Quelle der
SQLAlchemy-Modelle. Ein blosser "import main" fuehrt NUR Modul-Top-Level-Code
aus (Modelldefinitionen, Engine-Erstellung, Verzeichnis-Anlage) - echte
Seiteneffekte wie Base.metadata.create_all(), Scheduler-Start oder die
Startup-Selbstheilung (_cleanup_leaked_created_by) laufen bewusst erst im
FastAPI-"lifespan"-Hook, der hier NIE ausgeloest wird (siehe main.py,
G-TLS-Auth/Alembic, Nov. 2026). "alembic revision/upgrade" ist damit sicher,
auch wenn der Orchestrator-Prozess gerade laeuft oder gestoppt ist.

WICHTIG - ad-hoc CREATE-TABLE-Bestand:
Dutzende bestehende Tabellen wurden ueber rohes SQL ("CREATE TABLE IF NOT
EXISTS ...", main.py) angelegt, NICHT als SQLAlchemy-Modell (class X(Base)).
Sie sind daher nicht in Base.metadata enthalten. include_object() unten
blendet solche "nur in der DB, nicht in der Metadata vorhandenen" Tabellen
beim autogenerate-Vergleich explizit aus, damit Alembic sie NIEMALS zum
Loeschen vorschlaegt. Alembic verwaltet ab sofort nur NEUE Schema-Aenderungen
(neue Tabellen/Spalten als SQLAlchemy-Modell) - der bestehende ad-hoc-Bestand
bleibt unangetastet und wird weiterhin wie bisher behandelt.
"""
from __future__ import annotations

import sys
from logging.config import fileConfig
from pathlib import Path

from alembic import context

# orchestrator/-Verzeichnis in sys.path aufnehmen, damit "import main" greift
# (alembic.ini setzt zusaetzlich prepend_sys_path = ., das deckt den
# Normalfall "alembic aus orchestrator/ heraus ausgefuehrt" bereits ab -
# dies hier ist ein Fallback, falls alembic aus einem anderen cwd laeuft).
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import main as _app  # noqa: E402  (nach sys.path-Anpassung)

config = context.config

if config.config_file_name is not None:
    fileConfig(config.config_file_name)

# Modelle aus main.py - Autogenerate vergleicht hiergegen.
target_metadata = _app.Base.metadata


def include_object(object, name, type_, reflected, compare_to):
    """Blendet bestehende ad-hoc-Tabellen (rohes SQL, main.py) aus dem
    autogenerate-Vergleich aus: eine in der DB reflektierte Tabelle ohne
    Gegenstueck in Base.metadata wird NIE zum Loeschen vorgeschlagen."""
    if type_ == "table" and reflected and compare_to is None:
        return False
    return True


def run_migrations_offline() -> None:
    """Migrationen ohne aktive DB-Verbindung generieren (reine SQL-Ausgabe)."""
    url = str(_app.engine.url)
    context.configure(
        url=url,
        target_metadata=target_metadata,
        include_object=include_object,
        literal_binds=True,
        render_as_batch=True,  # SQLite: ALTER TABLE nur eingeschraenkt moeglich
        dialect_opts={"paramstyle": "named"},
    )
    with context.begin_transaction():
        context.run_migrations()


def run_migrations_online() -> None:
    """Migrationen gegen die echte, bereits in main.py konfigurierte Engine
    ausfuehren (gleiche connect_args/Timeout wie der Orchestrator selbst)."""
    connectable = _app.engine

    with connectable.connect() as connection:
        context.configure(
            connection=connection,
            target_metadata=target_metadata,
            include_object=include_object,
            render_as_batch=True,  # SQLite: ALTER TABLE nur eingeschraenkt moeglich
        )
        with context.begin_transaction():
            context.run_migrations()


if context.is_offline_mode():
    run_migrations_offline()
else:
    run_migrations_online()
