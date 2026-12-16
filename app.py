"""
SteVe Ladehistorie – Web-Frontend
==================================
Berechtigungsstufen:
  admin        – Userverwaltung + Dashboard/Historie/Export wie Buchhaltung
  buchhaltung  – Alle Chips, alle Zeiträume, Excel-Export
  userplus     – Eigene Chips, Monatsansicht, kein Export (derzeit wie user)
  user         – Eigene Chips, nur Monatsansicht, kein Export
"""

import os
import io
import logging
import sqlite3
import subprocess
import hashlib
import re
import json
import base64
import requests
from cryptography.fernet import Fernet, InvalidToken
from werkzeug.security import generate_password_hash, check_password_hash as _check_pw
import secrets
from datetime import datetime, date
from dateutil.relativedelta import relativedelta
from functools import wraps

from flask import (
    Flask, render_template, request, redirect, url_for,
    session, flash, send_file, g, abort, jsonify
)
from werkzeug.middleware.proxy_fix import ProxyFix
from werkzeug.utils import secure_filename
from flask_limiter import Limiter
from flask_limiter.util import get_remote_address
from flask_wtf.csrf import CSRFProtect
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import defaultdict

# ─────────────────────────────────────────────
# Konfiguration
# ─────────────────────────────────────────────

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH  = os.path.join(BASE_DIR, "data", "users.db")
INVOICE_DIR = os.path.join(BASE_DIR, "data", "invoices")   # Rechnungs-Uploads (persistentes Volume)
INVOICE_MAX_BYTES = 10 * 1024 * 1024                        # 10 MB je Datei

# SteVe-DB-Verbindung aus Umgebungsvariablen (via docker-compose env_file)
DOCKER_CONTAINER = os.environ.get("DOCKER_CONTAINER", "steve-db-1")
DB_NAME          = os.environ.get("DB_NAME",          "steve")
DB_USER          = os.environ.get("DB_USER",          "steve")
DB_PASSWORD      = os.environ.get("DB_PASSWORD",      "")
STEVE_VERSION    = os.environ.get("STEVE_VERSION",    "current")

def _default_app_container(db_name: str) -> str:
    """App-Container aus dem DB-Containernamen ableiten (…-db-… → …-app-…)."""
    if "-db-" in db_name:
        return db_name.replace("-db-", "-app-")
    if db_name.endswith("-db"):
        return db_name[:-3] + "-app"
    if db_name.endswith("-db-1"):
        return db_name[:-5] + "-app-1"
    return db_name
# Container mit der SteVe-Anwendung (für das Log). Überschreibbar in der .env.
STEVE_APP_CONTAINER = os.environ.get("STEVE_APP_CONTAINER", "") or _default_app_container(DOCKER_CONTAINER)

ROLES = ["admin", "buchhaltung", "userplus", "user"]
APP_VERSION = "1.13.0"

# ─────────────────────────────────────────────
# Logging
# ─────────────────────────────────────────────

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger("steve")

def audit(action: str, detail: str = ""):
    ip   = request.remote_addr if request else "-"
    user = session.get("username", "-") if session else "-"
    msg  = f"{action} | user={user} | ip={ip}"
    if detail:
        msg += f" | {detail}"
    log.info(msg)


# ─────────────────────────────────────────────
# App
# ─────────────────────────────────────────────

app = Flask(__name__)
def _load_secret_key() -> str:
    """SECRET_KEY aus .env; sonst einmalig erzeugen und im Daten-Volume ablegen,
    damit alle Gunicorn-Worker und Neustarts denselben Key nutzen."""
    sk = os.environ.get("SECRET_KEY", "")
    if sk and not sk.startswith("bitte-"):
        return sk
    path = os.path.join(BASE_DIR, "data", "secret_key")
    os.makedirs(os.path.dirname(path), exist_ok=True)
    try:
        # O_EXCL: nur der erste Worker legt die Datei an, die anderen lesen sie
        fd = os.open(path, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
        with os.fdopen(fd, "w") as f:
            f.write(secrets.token_hex(32))
        log.warning("SECRET_KEY nicht in .env gesetzt – neuen Key in %s erzeugt.", path)
    except FileExistsError:
        pass
    for _ in range(50):  # falls ein anderer Worker gerade noch schreibt
        with open(path) as f:
            sk = f.read().strip()
        if sk:
            return sk
        import time; time.sleep(0.05)
    raise RuntimeError(f"SECRET_KEY-Datei {path} ist leer")

app.secret_key = _load_secret_key()
app.wsgi_app = ProxyFix(app.wsgi_app, x_for=1, x_proto=1, x_host=1)  # echte Client-IP vom Proxy
app.config["SESSION_COOKIE_SECURE"]   = True
app.config["SESSION_COOKIE_HTTPONLY"] = True
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
app.config["WTF_CSRF_TIME_LIMIT"]     = 3600  # 1h
app.config["MAX_CONTENT_LENGTH"]      = INVOICE_MAX_BYTES + 1024 * 1024  # Upload-Obergrenze (+Headroom)

csrf    = CSRFProtect(app)
limiter = Limiter(get_remote_address, app=app, default_limits=[])

@app.after_request
def log_access(response):
    if request.path.startswith("/static/") or request.path == "/favicon.ico":
        return response
    user = session.get("username", "-") if session else "-"
    log.info(
        '%s %s %s | %d | user=%s',
        request.remote_addr,
        request.method,
        request.full_path.rstrip("?"),
        response.status_code,
        user,
    )
    return response

@app.template_filter("de_num")
def de_num(value, decimals: int = 3) -> str:
    """Zahl im deutschen Format: 1.234,567"""
    try:
        v = float(value)
    except (TypeError, ValueError):
        return "–" if value in (None, "", "NULL") else str(value)
    s = f"{v:,.{decimals}f}"                      # 1,234.567
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


@app.template_filter("local_dt")
def local_dt(value) -> str:
    """UTC-String aus der SQLite → '21.10.2026 14:50' in Europe/Berlin"""
    if not value:
        return "–"
    try:
        from zoneinfo import ZoneInfo
        from datetime import timezone
        dt = datetime.strptime(str(value)[:19].replace("T", " "), "%Y-%m-%d %H:%M:%S")
        return dt.replace(tzinfo=timezone.utc).astimezone(ZoneInfo("Europe/Berlin")).strftime("%d.%m.%Y %H:%M")
    except Exception:
        return str(value)


def utc_to_local(value):
    """SteVe-UTC-String → naive datetime in Europe/Berlin (für Excel), sonst None."""
    try:
        from zoneinfo import ZoneInfo
        from datetime import timezone
        dt = datetime.strptime(str(value)[:19], "%Y-%m-%d %H:%M:%S")
        return dt.replace(tzinfo=timezone.utc).astimezone(ZoneInfo("Europe/Berlin")).replace(tzinfo=None)
    except Exception:
        return None


@app.template_filter("de_dt")
def de_dt(value) -> str:
    """SteVe-Zeit (UTC) '2026-09-01 05:12:33' → '01.09.2026 07:12' (Ortszeit)"""
    if not value or value == "NULL":
        return "–"
    return local_dt(value)


@app.context_processor
def inject_globals():
    return {
        "app_version": APP_VERSION,
        "steve_version": STEVE_VERSION,
    }

# ─────────────────────────────────────────────
# SQLite – internes User-Management
# ─────────────────────────────────────────────

def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(DB_PATH)
        g.db.row_factory = sqlite3.Row
    return g.db

@app.teardown_appcontext
def close_db(e=None):
    db = g.pop("db", None)
    if db:
        db.close()

def init_db():
    db = sqlite3.connect(DB_PATH)
    db.row_factory = sqlite3.Row
    db.executescript("""
        CREATE TABLE IF NOT EXISTS web_users (
            id                  INTEGER PRIMARY KEY AUTOINCREMENT,
            username            TEXT    NOT NULL UNIQUE,
            password            TEXT    NOT NULL,
            role                TEXT    NOT NULL DEFAULT 'user',
            steve_user          TEXT    DEFAULT NULL,
            created_at          TEXT    DEFAULT NULL,
            password_changed_at TEXT    DEFAULT NULL,
            last_login          TEXT    DEFAULT NULL
        );
        CREATE TABLE IF NOT EXISTS web_sessions (
            sid         TEXT PRIMARY KEY,
            user_id     INTEGER NOT NULL,
            username    TEXT    NOT NULL,
            ip          TEXT,
            user_agent  TEXT,
            created_at  TEXT    NOT NULL,
            last_seen   TEXT    NOT NULL
        );
        CREATE TABLE IF NOT EXISTS app_settings (
            key   TEXT PRIMARY KEY,
            value TEXT
        );
        CREATE TABLE IF NOT EXISTS departments (
            id   INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL UNIQUE
        );
        CREATE TABLE IF NOT EXISTS invoices (
            id             INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id        INTEGER NOT NULL,
            period         TEXT,
            invoice_number TEXT,
            orig_name      TEXT NOT NULL,
            stored_name    TEXT NOT NULL,
            content_type   TEXT,
            size           INTEGER,
            uploaded_by    TEXT,
            uploaded_at    TEXT NOT NULL
        );
    """)
    os.makedirs(INVOICE_DIR, exist_ok=True)
    # Migration: Spalten nachrüsten falls sie noch fehlen
    cols = {r[1] for r in db.execute("PRAGMA table_info(web_users)")}
    if "created_at" not in cols:
        db.execute("ALTER TABLE web_users ADD COLUMN created_at TEXT DEFAULT NULL")
    if "password_changed_at" not in cols:
        db.execute("ALTER TABLE web_users ADD COLUMN password_changed_at TEXT DEFAULT NULL")
    if "last_login" not in cols:
        db.execute("ALTER TABLE web_users ADD COLUMN last_login TEXT DEFAULT NULL")
    scols = {r[1] for r in db.execute("PRAGMA table_info(web_sessions)")}
    if "last_active" not in scols:
        db.execute("ALTER TABLE web_sessions ADD COLUMN last_active TEXT DEFAULT NULL")
        db.execute("UPDATE web_sessions SET last_active = last_seen")
    db.commit()

    row = db.execute("SELECT COUNT(*) AS cnt FROM web_users").fetchone()
    if row["cnt"] == 0:
        pw_hash = hash_password("admin")
        now = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")
        db.execute(
            "INSERT INTO web_users (username, password, role, created_at, password_changed_at) VALUES (?, ?, ?, ?, ?)",
            ("admin", pw_hash, "admin", now, now)
        )
        db.commit()
    db.close()

PASSWORD_POLICY_TEXT = ("mindestens 12 Zeichen, mit Groß- und Kleinbuchstaben, "
                        "mindestens einer Ziffer und einem Sonderzeichen")


def check_password_policy(pw: str):
    """(ok, fehlermeldung) – prüft die Passwort-Richtlinie."""
    if pw is None or len(pw) < 12:
        return False, "Das Passwort muss " + PASSWORD_POLICY_TEXT + " enthalten."
    if not re.search(r"[a-z]", pw) or not re.search(r"[A-Z]", pw) \
            or not re.search(r"\d", pw) or not re.search(r"[^A-Za-z0-9]", pw):
        return False, "Das Passwort muss " + PASSWORD_POLICY_TEXT + " enthalten."
    return True, ""


def hash_password(pw: str) -> str:
    return generate_password_hash(pw)

def verify_password(pw: str, hashed: str) -> bool:
    # Rückwärtskompatibilität: alte SHA-256-Hashes (64 hex Zeichen)
    if len(hashed) == 64 and re.fullmatch(r'[0-9a-f]{64}', hashed):
        import hashlib
        return hashlib.sha256(pw.encode()).hexdigest() == hashed
    return _check_pw(hashed, pw)

def _validate_date(d: str) -> str:
    """Wirft ValueError bei ungültigem Datumsformat."""
    if not re.fullmatch(r'\d{4}-\d{2}-\d{2}( \d{2}:\d{2}:\d{2})?', d):
        raise ValueError(f"Ungültiges Datum: {d!r}")
    return d

def _sanitize_chip(chip: str) -> str:
    """Nur erlaubte Zeichen für RFID-Chip-IDs (Hex, Bindestriche, alphanumerisch)."""
    if not re.fullmatch(r'[0-9A-Za-z:\-]{1,64}', chip):
        raise ValueError(f"Ungültige Chip-ID: {chip!r}")
    return chip

# ─────────────────────────────────────────────
# SteVe-DB-Abfragen via docker exec
# ─────────────────────────────────────────────

def run_mysql(sql: str) -> list:
    cmd = [
        "docker", "exec",
        "--env", f"MYSQL_PWD={DB_PASSWORD}",  # nicht in Prozessliste sichtbar
        DOCKER_CONTAINER,
        "mysql",
        f"--user={DB_USER}",
        "--batch",
        "--skip-column-names",
        "--default-character-set=utf8mb4",
        DB_NAME,
        "-e", sql,
    ]
    result = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8")
    rows = []
    for line in result.stdout.splitlines():
        if not line.strip():
            continue
        rows.append(line.split("\t"))
    return rows


def _hex_raw(h: str) -> str:
    """HEX-Spalte → Text, unverändert (inkl. Zeilenumbrüchen)."""
    if not h or h == "NULL":
        return ""
    try:
        return bytes.fromhex(h).decode("utf-8")
    except Exception:
        return ""


def fetch_ocpp_tags() -> list:
    """Alle OCPP-Tags aus SteVe mit Kommentar, Status und Nutzung – für die Tag-Suche."""
    tbl = "transaction_start" if STEVE_VERSION == "current" else "`transaction`"
    rows = run_mysql(f"""
        SELECT t.ocpp_tag_pk, t.id_tag, HEX(COALESCE(t.parent_id_tag, '')),
               HEX(COALESCE(t.note, '')), t.expiry_date, t.max_active_transaction_count,
               u.cnt, u.last_start, (t.expiry_date IS NOT NULL AND t.expiry_date < UTC_TIMESTAMP())
        FROM ocpp_tag t
        LEFT JOIN (SELECT id_tag, COUNT(*) AS cnt, MAX(start_timestamp) AS last_start
                   FROM {tbl} GROUP BY id_tag) u ON u.id_tag = t.id_tag
        ORDER BY t.id_tag;""")
    tags = []
    for r in rows:
        if len(r) < 9:
            continue
        raw = _hex_raw(r[3])
        tags.append({
            "pk":       int(r[0]),
            "id_tag":   r[1],
            "parent":   _hex_raw(r[2]),
            "note":     raw,                      # Original inkl. Zeilenumbrüchen
            "expiry":   local_dt(r[4]) if _nn(r[4]) else "",
            "expired":  r[8] == "1",
            "blocked":  r[5] == "0",
            "tx_count": int(r[6]) if _nn(r[6]) else 0,
            "last_use": local_dt(r[7]) if _nn(r[7]) else "",
        })
    return tags


_EVSE_SCHEMA = None

def has_evse_schema() -> bool:
    """
    SteVe >= 3.13 hat die Tabelle `connector` in `evse` umbenannt
    (connector_pk -> evse_pk, connector_id -> evse_id).
    Wird einmal erkannt und gecacht; bei leerem Ergebnis (DB nicht erreichbar)
    wird nicht gecacht, damit der nächste Aufruf erneut prüft.
    """
    global _EVSE_SCHEMA
    if _EVSE_SCHEMA is not None:
        return _EVSE_SCHEMA
    rows = run_mysql(
        "SELECT COUNT(*) FROM information_schema.columns "
        "WHERE table_schema = DATABASE() AND table_name = 'transaction_start' "
        "AND column_name = 'evse_pk';"
    )
    if not rows:
        return True  # Default: aktuelles Schema
    _EVSE_SCHEMA = rows[0][0] == "1"
    log.info("SteVe-Schema erkannt: %s", "evse (3.13+)" if _EVSE_SCHEMA else "connector (3.7–3.12)")
    return _EVSE_SCHEMA


def fetch_chip_notes() -> list:
    """Alle eindeutigen, nicht-leeren Notes aus ocpp_tag (HEX-kodiert)."""
    sql = "SELECT DISTINCT HEX(note) AS note_hex FROM ocpp_tag WHERE note IS NOT NULL AND note != '' ORDER BY note;"
    rows = run_mysql(sql)
    notes = []
    for r in rows:
        if not r or not r[0]:
            continue
        try:
            note = bytes.fromhex(r[0]).decode("utf-8")
        except Exception:
            note = r[0]
        note = " - ".join(p.strip() for p in note.replace("\r", "\n").split("\n") if p.strip())
        if note:
            notes.append(note)
    return notes


def fetch_assigned_notes() -> list:
    """Notes, die bereits einem internen Web-User zugewiesen sind."""
    db = get_db()
    rows = db.execute(
        "SELECT steve_user FROM web_users WHERE steve_user IS NOT NULL"
    ).fetchall()
    return [r["steve_user"] for r in rows]


def fetch_chips_for_note(note: str) -> list:
    """Alle RFID-Chips, deren Note mit dem gespeicherten Wert übereinstimmt."""
    # Note HEX-kodiert vergleichen um Sonderzeichen zu umgehen
    sql = f"SELECT id_tag FROM ocpp_tag WHERE HEX(note) != '' ORDER BY id_tag;"
    rows = run_mysql(sql)
    # Alle Chips laden und Note dekodiert vergleichen
    sql_all = "SELECT id_tag, HEX(note) AS note_hex FROM ocpp_tag WHERE note IS NOT NULL AND note != '';"
    rows_all = run_mysql(sql_all)
    chips = []
    for r in rows_all:
        if len(r) < 2:
            continue
        try:
            chip_note = bytes.fromhex(r[1]).decode("utf-8")
        except Exception:
            chip_note = r[1]
        chip_note = " - ".join(p.strip() for p in chip_note.replace("\r", "\n").split("\n") if p.strip())
        if chip_note == note:
            chips.append(r[0])
    return chips


def fetch_all_chips() -> list:
    """Alle Chips mit Note (HEX-kodiert für sichere Übertragung)."""
    sql = "SELECT id_tag, HEX(note) AS note_hex FROM ocpp_tag ORDER BY id_tag;"
    rows = run_mysql(sql)
    result = []
    for r in rows:
        if len(r) < 2:
            continue
        note_raw = r[1]
        try:
            note = bytes.fromhex(note_raw).decode("utf-8") if note_raw else ""
        except Exception:
            note = note_raw
        note = " - ".join(p.strip() for p in note.replace("\r", "\n").split("\n") if p.strip())
        result.append({"id_tag": r[0], "note": note})
    return result


def _sanitize_station(cb_id: str) -> str:
    """charge_box_id für SQL – keine Anführungszeichen/Backslashes/Steuerzeichen."""
    if not cb_id or not re.fullmatch(r'[^\'"\\`\x00-\x1f]{1,255}', cb_id):
        raise ValueError(f"Ungültige Wallbox-ID: {cb_id!r}")
    return cb_id


def fetch_transactions(chips: list, date_from: str, date_to: str, station: str = None) -> list:
    """
    Ladevorgänge für eine Liste von Chips in einem Zeitraum.
    station gesetzt → stattdessen alle Ladevorgänge dieser Wallbox (chips wird ignoriert).
    """
    if station:
        st = _sanitize_station(station)
        where_cur, where_old = f"c.charge_box_id = '{st}'", f"t.charge_box_id = '{st}'"
    else:
        if not chips:
            return []
        chip_list = ", ".join(f"'{_sanitize_chip(c)}'" for c in chips)
        where_cur, where_old = f"ts.id_tag IN ({chip_list})", f"t.id_tag IN ({chip_list})"
    date_from = _validate_date(date_from)
    date_to   = _validate_date(date_to)
    if STEVE_VERSION == "current":
        # SteVe 3.13+: connector -> evse
        if has_evse_schema():
            conn_join = "LEFT JOIN evse c               ON ts.evse_pk        = c.evse_pk"
            conn_col  = "c.evse_id"
        else:
            conn_join = "LEFT JOIN connector c          ON ts.connector_pk   = c.connector_pk"
            conn_col  = "c.connector_id"
        sql = f"""
            SELECT
                ts.transaction_pk                                   AS id,
                ts.id_tag                                           AS chip,
                COALESCE(wu.username,'')                            AS benutzer,
                c.charge_box_id                                     AS station,
                {conn_col}                                          AS anschluss,
                ts.start_timestamp                                  AS start_time,
                te.stop_timestamp                                   AS stop_time,
                ROUND(TIMESTAMPDIFF(SECOND,ts.start_timestamp,te.stop_timestamp)/60.0,1) AS dauer_min,
                ts.start_value                                      AS zaehler_start,
                te.stop_value                                       AS zaehler_ende,
                ROUND((te.stop_value - ts.start_value)/1000.0,3)   AS energie_kwh,
                te.stop_reason                                      AS stopgrund
            FROM transaction_start ts
            LEFT JOIN transaction_stop te  ON ts.transaction_pk = te.transaction_pk
            {conn_join}
            LEFT JOIN ocpp_tag ot          ON ts.id_tag         = ot.id_tag
            LEFT JOIN user_ocpp_tag uot    ON ot.ocpp_tag_pk    = uot.ocpp_tag_pk
            LEFT JOIN web_user wu          ON uot.user_pk       = wu.web_user_pk
            WHERE {where_cur}
              AND ts.start_timestamp BETWEEN '{date_from}' AND '{date_to}'
            ORDER BY ts.start_timestamp;
        """
    else:
        sql = f"""
            SELECT
                t.transaction_pk                                    AS id,
                t.id_tag                                            AS chip,
                COALESCE(CONCAT(u.first_name,' ',u.last_name),'')  AS benutzer,
                t.charge_box_id                                     AS station,
                t.connector_id                                      AS anschluss,
                t.start_timestamp                                   AS start_time,
                t.stop_timestamp                                    AS stop_time,
                ROUND(TIMESTAMPDIFF(SECOND,t.start_timestamp,t.stop_timestamp)/60.0,1) AS dauer_min,
                t.start_value                                       AS zaehler_start,
                t.stop_value                                        AS zaehler_ende,
                ROUND((t.stop_value - t.start_value)/1000.0,3)     AS energie_kwh,
                t.stop_reason                                       AS stopgrund
            FROM `transaction` t
            LEFT JOIN ocpp_tag ot ON t.id_tag = ot.id_tag
            LEFT JOIN `user` u    ON ot.ocpp_tag_pk = u.ocpp_tag_pk
            WHERE {where_old}
              AND t.start_timestamp BETWEEN '{date_from}' AND '{date_to}'
            ORDER BY t.start_timestamp;
        """
    cols = ["id","chip","benutzer","station","anschluss","start_time","stop_time",
            "dauer_min","zaehler_start","zaehler_ende","energie_kwh","stopgrund"]
    rows = run_mysql(sql)
    result = []
    for r in rows:
        if len(r) < len(cols):
            continue
        tx = dict(zip(cols, r))
        tx["leistung_kw"] = avg_power_kw(tx.get("energie_kwh"), tx.get("dauer_min"))
        result.append(tx)
    peaks = fetch_peak_power([tx["id"] for tx in result])
    for tx in result:
        tx["max_kw"] = peaks.get(str(tx["id"]))
    return result


# Leistung in W, auch wenn eine Wallbox kW meldet
_POWER_W = "CAST(mv.value AS DECIMAL(14,3)) * IF(mv.unit = 'kW', 1000, 1)"

def _tx_ids(ids) -> str:
    """Nur ganzzahlige Transaktions-IDs in SQL übernehmen."""
    return ", ".join(str(int(i)) for i in ids if str(i).isdigit())


def fetch_peak_power(tx_ids: list) -> dict:
    """Höchste gemessene Gesamtleistung je Ladevorgang → {transaction_pk: kW}."""
    if STEVE_VERSION != "current":
        return {}
    ids = _tx_ids(tx_ids)
    if not ids:
        return {}
    rows = run_mysql(f"""
        SELECT mv.transaction_pk, ROUND(MAX({_POWER_W}) / 1000, 2)
        FROM connector_meter_value mv
        WHERE mv.transaction_pk IN ({ids})
          AND mv.measurand = 'Power.Active.Import' AND mv.phase IS NULL
        GROUP BY mv.transaction_pk;""")
    out = {}
    for r in rows:
        if len(r) >= 2 and r[1] not in ("", "NULL"):
            out[r[0]] = float(r[1])
    return out


LIVE_STALE_MIN = 15   # Laufende Vorgänge ohne Messwert seit X min ausblenden (Hänger)
LIVE_WINDOW_MIN = 20  # Messwerte dieses Zeitraums für die Live-Anzeige auswerten
# Anschluss-Status, bei denen ein offener Vorgang als laufend gilt
LIVE_STATUSES = ("Charging", "SuspendedEV", "SuspendedEVSE", "Occupied", "Finishing")


# ─────────────────────────────────────────────
# Wallbox-Übersicht
# ─────────────────────────────────────────────

# OCPP-Status → (deutsche Bezeichnung, Bootstrap-Farbe)
OCPP_STATUS = {
    "Available":     ("Frei",                 "success"),
    "Preparing":     ("Auto angesteckt",      "info"),
    "Charging":      ("Lädt",                 "primary"),
    "SuspendedEV":   ("Pausiert (Auto)",      "warning"),
    "SuspendedEVSE": ("Pausiert (Wallbox)",   "warning"),
    "Finishing":     ("Beendet, noch steckt", "info"),
    "Reserved":      ("Reserviert",           "secondary"),
    "Occupied":      ("Belegt",               "primary"),
    "Unavailable":   ("Nicht verfügbar",      "secondary"),
    "Faulted":       ("Störung",              "danger"),
}

def _hex_text(h: str) -> str:
    if not h or h == "NULL":
        return ""
    try:
        t = bytes.fromhex(h).decode("utf-8")
    except Exception:
        return ""
    return " ".join(t.split())

def _nn(v):
    return None if v in (None, "", "NULL") else v

def _ago_s(ts):
    try:
        dt = datetime.strptime(str(ts)[:19], "%Y-%m-%d %H:%M:%S")
    except (TypeError, ValueError):
        return None
    return max(0, int((datetime.utcnow() - dt).total_seconds()))


_HB_CACHE = {"t": 0, "v": None}

def heartbeat_interval_s() -> int:
    """Heartbeat-Intervall aus den SteVe-Einstellungen (Fallback 15 min), 10 min gecacht."""
    import time
    if _HB_CACHE["v"] and time.time() - _HB_CACHE["t"] < 600:
        return _HB_CACHE["v"]
    rows = run_mysql("SELECT heartbeat_interval_in_seconds FROM settings LIMIT 1;")
    try:
        v = int(rows[0][0])
    except (IndexError, ValueError, TypeError):
        v = 900
    _HB_CACHE.update(t=time.time(), v=v)
    return v


def fetch_wallboxes() -> dict:
    if STEVE_VERSION != "current":
        return {"boxes": [], "heartbeat_s": 0}
    evse = has_evse_schema()
    t_conn, c_pk, c_id = ("evse", "evse_pk", "evse_id") if evse else ("connector", "connector_pk", "connector_id")

    boxes = {}
    for r in run_mysql("""
        SELECT charge_box_id, endpoint_address, ocpp_protocol, registration_status,
               charge_point_vendor, charge_point_model, charge_point_serial_number,
               charge_box_serial_number, fw_version, fw_update_status, fw_update_timestamp,
               meter_type, meter_serial_number, last_heartbeat_timestamp,
               HEX(description), HEX(note), diagnostics_status, iccid
        FROM charge_box ORDER BY charge_box_id;"""):
        if len(r) < 18:
            continue
        boxes[r[0]] = {
            "id": r[0], "endpoint": _nn(r[1]), "ocpp": _nn(r[2]), "registration": _nn(r[3]),
            "vendor": _nn(r[4]), "model": _nn(r[5]),
            "serial": _nn(r[6]) or _nn(r[7]),
            "firmware": _nn(r[8]), "fw_status": _nn(r[9]),
            "fw_status_at": local_dt(r[10]) if _nn(r[10]) else None,
            "meter": " ".join(x for x in (_nn(r[11]), _nn(r[12])) if x) or None,
            "last_hb_ago": _ago_s(_nn(r[13])), "last_hb": local_dt(r[13]) if _nn(r[13]) else None,
            "_last_hb_raw": _nn(r[13]),
            "description": _hex_text(r[14]), "note": _hex_text(r[15]),
            "diagnostics": _nn(r[16]), "iccid": _nn(r[17]),
            "connectors": [], "box_status": None,
            "month_count": 0, "month_kwh": 0.0, "last_tx": None,
        }

    # Letzter Status je Anschluss (Anschluss 0 = Status der ganzen Wallbox)
    for r in run_mysql(f"""
        SELECT e.charge_box_id, e.{c_id}, cs.status, cs.error_code, HEX(cs.error_info),
               cs.vendor_error_code, cs.status_timestamp
        FROM {t_conn} e
        LEFT JOIN connector_status cs
               ON cs.{c_pk} = e.{c_pk}
              AND cs.status_timestamp = (SELECT MAX(x.status_timestamp) FROM connector_status x
                                         WHERE x.{c_pk} = e.{c_pk})
        ORDER BY e.charge_box_id, e.{c_id};"""):
        if len(r) < 7 or r[0] not in boxes:
            continue
        status = _nn(r[2])
        label, color = OCPP_STATUS.get(status, (status or "Unbekannt", "secondary"))
        err = _nn(r[3])
        c = {"nr": r[1], "status": status, "label": label, "color": color,
             "error": err if err and err != "NoError" else None,
             "error_info": _hex_text(r[4]) or None, "vendor_error": _nn(r[5]),
             "since": local_dt(r[6]) if _nn(r[6]) else None, "since_ago": _ago_s(_nn(r[6])),
             "_raw_ts": _nn(r[6]), "live": None}
        if str(r[1]) == "0":
            boxes[r[0]]["box_status"] = c
        else:
            boxes[r[0]]["connectors"].append(c)

    # Statistik laufender Monat (UTC-Monatsgrenze wie im Rest der App)
    month_start = date.today().replace(day=1).strftime("%Y-%m-%d 00:00:00")
    for r in run_mysql(f"""
        SELECT e.charge_box_id, COUNT(*),
               ROUND(SUM(GREATEST(COALESCE(te.stop_value - ts.start_value, 0), 0)) / 1000, 3)
        FROM transaction_start ts
        JOIN {t_conn} e ON ts.{c_pk} = e.{c_pk}
        LEFT JOIN transaction_stop te ON te.transaction_pk = ts.transaction_pk
        WHERE ts.start_timestamp >= '{month_start}'
        GROUP BY e.charge_box_id;"""):
        if len(r) >= 3 and r[0] in boxes:
            boxes[r[0]]["month_count"] = int(r[1] or 0)
            boxes[r[0]]["month_kwh"] = float(r[2]) if _nn(r[2]) else 0.0
    for r in run_mysql(f"""
        SELECT e.charge_box_id, MAX(ts.start_timestamp)
        FROM transaction_start ts JOIN {t_conn} e ON ts.{c_pk} = e.{c_pk}
        GROUP BY e.charge_box_id;"""):
        if len(r) >= 2 and r[0] in boxes and _nn(r[1]):
            boxes[r[0]]["last_tx"] = local_dt(r[1])

    # Laufende Ladevorgänge an die Anschlüsse hängen
    for lv in fetch_live_charging(None):
        b = boxes.get(lv["station"])
        if not b:
            continue
        for c in b["connectors"]:
            if str(c["nr"]) == str(lv["anschluss"]):
                c["live"] = {k: lv[k] for k in ("power_kw", "power_src", "energy_kwh", "dauer_min", "name", "chip", "phases", "updated")}

    # Online-Status: letzter Kontakt = jüngster Heartbeat oder Statuswechsel
    hb = heartbeat_interval_s()
    limit = 2 * hb + 120
    out = []
    for b in boxes.values():
        stamps = [b.pop("_last_hb_raw")] + [c.pop("_raw_ts") for c in b["connectors"]]
        if b["box_status"]:
            stamps.append(b["box_status"].pop("_raw_ts"))
        stamps = [s for s in stamps if s]
        last = max(stamps) if stamps else None
        b["last_contact"] = local_dt(last) if last else None
        b["last_contact_ago"] = _ago_s(last)
        b["online"] = b["last_contact_ago"] is not None and b["last_contact_ago"] <= limit
        b["faulted"] = any(c["status"] == "Faulted" or c["error"] for c in b["connectors"]) or \
                       bool(b["box_status"] and (b["box_status"]["status"] == "Faulted" or b["box_status"]["error"]))
        b["charging"] = sum(1 for c in b["connectors"] if c["live"])
        b["power_kw"] = round(sum((c["live"] or {}).get("power_kw") or 0 for c in b["connectors"]), 2)
        out.append(b)
    return {"boxes": out, "heartbeat_s": hb, "offline_after_s": limit}

_UNIT_FACTOR = {"kW": 1000.0, "kWh": 1000.0, "kVA": 1000.0, "kvar": 1000.0}

def _meter_sample(measurand, phase, unit, value):
    """
    Ein Messwert → ((Messgröße, Phase), Wert in W/Wh/A/V) oder None.
    Leere Messgröße = Energy.Active.Import.Register (OCPP-Default),
    Phasen wie 'L1-N' werden auf 'L1' vereinheitlicht.
    """
    try:
        v = float(value)
    except (TypeError, ValueError):
        return None
    measurand = measurand if measurand not in ("", "NULL") else "Energy.Active.Import.Register"
    ph = phase if phase not in ("", "NULL") else ""
    if ph[:2] in ("L1", "L2", "L3"):
        ph = ph[:2]
    elif ph == "N":
        return None
    return (measurand, ph), v * _UNIT_FACTOR.get(unit, 1.0)


def _live_power(m: dict, energy_series: list, currents: list):
    """
    Aktuelle Ladeleistung in W und woher sie kommt:
      'meter'  – von der Wallbox gemeldet (gesamt oder Summe der Phasen)
      'energy' – aus dem Zählerstand-Anstieg der letzten Minuten berechnet
      'current'– geschätzt aus Strom × Spannung
    """
    total = m.get(("Power.Active.Import", ""))
    if total:
        return total[0], "meter"
    phases = [m.get(("Power.Active.Import", p)) for p in ("L1", "L2", "L3")]
    if any(phases):
        return sum(p[0] for p in phases if p), "meter"

    # Zählerstand-Differenz: jüngster Wert gegen einen mind. 60 s älteren
    if len(energy_series) >= 2:
        def _ts(t):
            return datetime.strptime(str(t)[:19], "%Y-%m-%d %H:%M:%S")
        t1, e1 = energy_series[-1]
        for t0, e0 in reversed(energy_series[:-1]):
            dt = (_ts(t1) - _ts(t0)).total_seconds()
            if dt >= 60:
                if e1 >= e0:
                    return (e1 - e0) * 3600 / dt, "energy"
                break

    if any(c is not None for c in currents):
        volts = []
        for p in ("L1", "L2", "L3"):
            v = m.get(("Voltage", p))
            volts.append(v[0] if v and 150 < v[0] < 300 else 230.0)
        return sum((c or 0) * u for c, u in zip(currents, volts)), "current"
    return None, None


def fetch_live_charging(chips: list = None) -> list:
    """
    Laufende Ladevorgänge (Start ohne Stop) mit den letzten Messwerten.
    chips=None → alle Chips (Buchhaltung/Admin).
    """
    if STEVE_VERSION != "current":
        return []
    chip_sql = ""
    if chips is not None:
        if not chips:
            return []
        chip_sql = "AND ts.id_tag IN (" + ", ".join(f"'{_sanitize_chip(c)}'" for c in chips) + ")"
    if has_evse_schema():
        t_conn, pk, col = "evse", "evse_pk", "evse_id"
    else:
        t_conn, pk, col = "connector", "connector_pk", "connector_id"
    # Je offener Vorgang: aktueller Anschluss-Status und ob es der jüngste
    # Vorgang an diesem Anschluss ist (ältere offene Vorgänge = Hänger ohne Stop)
    rows = run_mysql(f"""
        SELECT ts.transaction_pk, ts.id_tag, c.charge_box_id, c.{col},
               ts.start_timestamp, ts.start_value,
               (SELECT cs.status FROM connector_status cs
                 WHERE cs.{pk} = ts.{pk}
                 ORDER BY cs.status_timestamp DESC LIMIT 1)            AS cur_status,
               (ts.transaction_pk = (SELECT MAX(x.transaction_pk) FROM transaction_start x
                                      WHERE x.{pk} = ts.{pk}))         AS is_latest,
               ts.{pk}
        FROM transaction_start ts
        LEFT JOIN transaction_stop te ON ts.transaction_pk = te.transaction_pk
        LEFT JOIN {t_conn} c ON ts.{pk} = c.{pk}
        WHERE te.transaction_pk IS NULL
          AND ts.start_timestamp > UTC_TIMESTAMP() - INTERVAL 30 DAY
          {chip_sql}
        ORDER BY ts.start_timestamp;""")
    txs = {}
    for r in rows:
        if len(r) >= 9:
            txs[r[0]] = {"id": r[0], "chip": r[1], "station": r[2], "anschluss": r[3],
                         "start_time": r[4], "start_value": r[5],
                         "status": _nn(r[6]), "is_latest": r[7] == "1", "conn_pk": r[8]}
    if not txs:
        return []

    ids = _tx_ids(txs.keys())
    # Offener Vorgang je Anschluss – manche Wallboxen schicken MeterValues ohne
    # transactionId, SteVe speichert sie dann mit transaction_pk = NULL.
    by_conn = {tx["conn_pk"]: tx for tx in txs.values() if tx["is_latest"] and _nn(tx["conn_pk"])}
    conn_ids = _tx_ids(by_conn.keys()) or "NULL"
    cols = f"""mv.transaction_pk, COALESCE(mv.measurand, ''), COALESCE(mv.phase, ''),
               COALESCE(mv.unit, ''), mv.value, mv.value_timestamp, mv.{pk}"""
    # Alle Messwerte der letzten LIVE_WINDOW_MIN Minuten; Wallboxen schicken
    # Leistung, Energie und Ströme oft in getrennten MeterValues-Nachrichten.
    vals = run_mysql(f"""
        SELECT {cols}
        FROM connector_meter_value mv
        WHERE (mv.transaction_pk IN ({ids})
               OR (mv.transaction_pk IS NULL AND mv.{pk} IN ({conn_ids})))
          AND mv.value_timestamp > UTC_TIMESTAMP() - INTERVAL {LIVE_WINDOW_MIN} MINUTE
        ORDER BY mv.value_timestamp;""")
    # Vorgänge ohne aktuelle Werte: wenigstens den letzten Zählerstand holen
    missing = _tx_ids(set(txs) - {r[0] for r in vals if r})
    if missing:
        vals += run_mysql(f"""
            SELECT {cols}
            FROM connector_meter_value mv
            JOIN (SELECT transaction_pk, MAX(value_timestamp) AS last_ts
                  FROM connector_meter_value
                  WHERE transaction_pk IN ({missing})
                  GROUP BY transaction_pk) m
              ON mv.transaction_pk = m.transaction_pk AND mv.value_timestamp = m.last_ts;""")
    vals.sort(key=lambda r: r[5] if len(r) > 5 else "")
    for r in vals:
        if len(r) < 7:
            continue
        if r[0] in txs:
            pass
        elif _nn(r[0]) is None and r[6] in by_conn and r[5] >= by_conn[r[6]]["start_time"]:
            r[0] = by_conn[r[6]]["id"]          # Messwert ohne Transaktion → laufender Vorgang am Anschluss
        else:
            continue
        tx = txs[r[0]]
        sample = _meter_sample(r[1], r[2], r[3], r[4])
        if not sample:
            continue
        key, v = sample
        tx.setdefault("m", {})[key] = (v, r[5])          # letzter Wert je Messgröße/Phase
        if key == ("Energy.Active.Import.Register", ""):
            tx.setdefault("energy_series", []).append((r[5], v))
        if not tx.get("last_ts") or r[5] > tx["last_ts"]:
            tx["last_ts"] = r[5]

    stale = _utc(minutes=LIVE_STALE_MIN)
    notes = {c["id_tag"]: c["note"] for c in fetch_all_chips()}
    out = []
    for tx in txs.values():
        m = tx.get("m", {})
        # Läuft, wenn der Anschluss laut Wallbox gerade belegt ist und das der jüngste
        # Vorgang dort ist – unabhängig davon, wie oft die Wallbox Messwerte schickt.
        # Ohne passenden Status gilt die alte Regel: keine Messwerte seit X min → Hänger.
        if not tx["is_latest"]:
            continue
        if tx["status"] not in LIVE_STATUSES:
            ref = tx.get("last_ts") or tx["start_time"]
            if tx["status"] in ("Available", "Faulted", "Unavailable") or str(ref)[:19] < stale:
                continue
        val = lambda k: (m.get(k) or (None,))[0]
        try:
            energy = (val(("Energy.Active.Import.Register", "")) - float(tx["start_value"])) / 1000
        except (ValueError, TypeError):
            energy = None
        currents = [val(("Current.Import", p)) for p in ("L1", "L2", "L3")]
        power_w, power_src = _live_power(m, tx.get("energy_series", []), currents)
        offered  = val(("Power.Offered", ""))
        start    = datetime.strptime(str(tx["start_time"])[:19], "%Y-%m-%d %H:%M:%S")
        out.append({
            "id":         tx["id"],
            "chip":       tx["chip"],
            "name":       notes.get(tx["chip"], ""),
            "station":    tx["station"] or "",
            "anschluss":  tx["anschluss"] or "",
            "start":      local_dt(tx["start_time"]),
            "dauer_min":  int((datetime.utcnow() - start).total_seconds() // 60),
            "power_kw":   round(power_w / 1000, 2) if power_w is not None else None,
            "power_src":  power_src,
            "offered_kw": round(offered / 1000, 1) if offered is not None else None,
            "energy_kwh": round(energy, 2) if energy is not None and energy >= 0 else None,
            "currents":   [round(c, 1) if c is not None else None for c in currents],
            "phases":     sum(1 for c in currents if c is not None and c >= 1.0),
            "updated":    local_dt(tx.get("last_ts")) if tx.get("last_ts") else None,
            "status":     tx["status"],
        })
    return out


def avg_power_kw(kwh, minutes):
    """Durchschnittliche Ladeleistung = Energie / Dauer (None, wenn nicht berechenbar)."""
    try:
        kwh, minutes = float(kwh), float(minutes)
    except (TypeError, ValueError):
        return None
    if minutes <= 0 or kwh < 0:
        return None
    return round(kwh / (minutes / 60.0), 2)

# ─────────────────────────────────────────────
# Statistik-Abfragen
# ─────────────────────────────────────────────

def fetch_monthly_stats_for_chips(chips: list, months: list) -> list:
    """
    Gibt für jeden Monat (YYYY-MM) die Summe kWh + Anzahl Ladevorgänge zurück.
    months: Liste von {'value': 'YYYY-MM', 'label': '...'}
    Rückgabe: [{'month': 'YYYY-MM', 'label': '...', 'kwh': float, 'count': int}]
    """
    if not chips:
        return [{"month": m["value"], "label": m["label"], "kwh": 0.0, "count": 0} for m in months]
    chip_list = ", ".join(f"'{_sanitize_chip(c)}'" for c in chips)
    # Ältester und neuester Monat – unabhängig von der Reihenfolge der Liste
    values   = sorted(m["value"] for m in months)
    oldest   = values[0] + "-01 00:00:00"
    newest_m = values[-1]
    y, mo = int(newest_m[:4]), int(newest_m[5:7])
    newest_last = (date(y, mo, 1) + relativedelta(months=1) - relativedelta(days=1)).strftime("%Y-%m-%d 23:59:59")

    if STEVE_VERSION == "current":
        sql = f"""
            SELECT DATE_FORMAT(ts.start_timestamp,'%Y-%m') AS ym,
                   COUNT(*) AS cnt,
                   ROUND(SUM((te.stop_value - ts.start_value)/1000.0),3) AS kwh
            FROM transaction_start ts
            LEFT JOIN transaction_stop te ON ts.transaction_pk = te.transaction_pk
            WHERE ts.id_tag IN ({chip_list})
              AND ts.start_timestamp BETWEEN '{oldest}' AND '{newest_last}'
              AND te.stop_value IS NOT NULL
            GROUP BY ym ORDER BY ym;
        """
    else:
        sql = f"""
            SELECT DATE_FORMAT(t.start_timestamp,'%Y-%m') AS ym,
                   COUNT(*) AS cnt,
                   ROUND(SUM((t.stop_value - t.start_value)/1000.0),3) AS kwh
            FROM `transaction` t
            WHERE t.id_tag IN ({chip_list})
              AND t.start_timestamp BETWEEN '{oldest}' AND '{newest_last}'
              AND t.stop_value IS NOT NULL
            GROUP BY ym ORDER BY ym;
        """
    rows = run_mysql(sql)
    db_data = {}
    for r in rows:
        if len(r) >= 3:
            db_data[r[0]] = {"count": int(r[1] or 0), "kwh": float(r[2] or 0)}
    result = []
    for m in months:
        d = db_data.get(m["value"], {"count": 0, "kwh": 0.0})
        result.append({"month": m["value"], "label": m["label"], "kwh": d["kwh"], "count": d["count"]})
    return result


def fetch_daily_stats_for_chips(chips: list, ym: str) -> dict:
    """
    kWh + Anzahl pro Tag für einen Monat.
    Rückgabe: {'YYYY-MM-DD': kwh, 'YYYY-MM-DD_count': int, ...}
    """
    if not chips:
        return {}
    chip_list  = ", ".join(f"'{_sanitize_chip(c)}'" for c in chips)
    date_from, date_to = month_range(ym)
    if STEVE_VERSION == "current":
        sql = f"""
            SELECT DATE(ts.start_timestamp) AS d,
                   COUNT(*) AS cnt,
                   ROUND(SUM((te.stop_value - ts.start_value)/1000.0),3) AS kwh
            FROM transaction_start ts
            LEFT JOIN transaction_stop te ON ts.transaction_pk = te.transaction_pk
            WHERE ts.id_tag IN ({chip_list})
              AND ts.start_timestamp BETWEEN '{date_from}' AND '{date_to}'
              AND te.stop_value IS NOT NULL
            GROUP BY d ORDER BY d;
        """
    else:
        sql = f"""
            SELECT DATE(t.start_timestamp) AS d,
                   COUNT(*) AS cnt,
                   ROUND(SUM((t.stop_value - t.start_value)/1000.0),3) AS kwh
            FROM `transaction` t
            WHERE t.id_tag IN ({chip_list})
              AND t.start_timestamp BETWEEN '{date_from}' AND '{date_to}'
              AND t.stop_value IS NOT NULL
            GROUP BY d ORDER BY d;
        """
    rows   = run_mysql(sql)
    result = {}
    for r in rows:
        if len(r) >= 3:
            result[r[0]]               = float(r[2] or 0)
            result[r[0] + "_count"]    = int(r[1] or 0)
    return result


def filter_chips_by_note(all_chips_info: list, note_filter: str) -> list:
    """
    Filtert Chip-Liste nach Substring im Note-Feld (case-insensitive).
    note_filter leer → alle zurückgeben.
    """
    if not note_filter:
        return all_chips_info
    f = note_filter.lower()
    return [c for c in all_chips_info if f in (c["note"] or c["id_tag"]).lower()]


def build_note_to_chips(chips_info: list) -> dict:
    """Gruppiert Chip-Liste nach Note → {note: [id_tag, ...]}."""
    note_to_chips = {}
    for c in chips_info:
        note = c["note"] or c["id_tag"]
        note_to_chips.setdefault(note, []).append(c["id_tag"])
    return note_to_chips


def fetch_daily_stats_by_note(ym: str, note_filter: str = "") -> dict:
    """
    Buchhaltung: kWh pro Tag und Note für einen Monat.
    note_filter: optionaler Substring-Filter auf das Note-Feld.
    Rückgabe: {'labels': [...], 'datasets': [{'note':..., 'data':[kwh,...]}, ...]}
    """
    chips_info    = filter_chips_by_note(fetch_all_chips(), note_filter)
    note_to_chips = build_note_to_chips(chips_info)

    days = get_days_in_month(ym)
    datasets = []
    for note, chips in sorted(note_to_chips.items()):
        stats = fetch_daily_stats_for_chips(chips, ym)
        datasets.append({
            "note": note,
            "data": [stats.get(d["value"], 0.0) for d in days],
        })
    return {
        "labels":   [d["label"] for d in days],
        "datasets": datasets,
    }


def fetch_monthly_stats_by_note(months: list, note_filter: str = "") -> dict:
    """
    Buchhaltung: kWh pro Monat aufgeteilt nach Chip-Note.
    note_filter: optionaler Substring-Filter auf das Note-Feld.
    Rückgabe: {'labels': [...Monate...], 'datasets': [{'note': '...', 'data': [kwh,...]}, ...]}
    """
    chips_info    = filter_chips_by_note(fetch_all_chips(), note_filter)
    note_to_chips = build_note_to_chips(chips_info)

    labels = [m["label"] for m in months]
    datasets = []
    for note, chips in sorted(note_to_chips.items()):
        stats = fetch_monthly_stats_for_chips(chips, months)
        datasets.append({
            "note": note,
            "data": [s["kwh"] for s in stats],
        })
    return {"labels": labels, "datasets": datasets}


# ─────────────────────────────────────────────
# Excel-Export (nur Buchhaltung)
# ─────────────────────────────────────────────

FONT_NAME = "Segoe UI"

# ── Excel-Stil-Konstanten ────────────────────────────────────
_XL_SUBHEAD_FILL = PatternFill("solid", fgColor="2E75B6")
_XL_ALT_FILL     = PatternFill("solid", fgColor="DEEAF1")
_XL_TOTAL_FILL   = PatternFill("solid", fgColor="BDD7EE")
_XL_WHITE_FILL   = PatternFill("solid", fgColor="FFFFFF")
_XL_THIN         = Side(style="thin", color="B8CCE4")
_XL_BORDER       = Border(left=_XL_THIN, right=_XL_THIN, top=_XL_THIN, bottom=_XL_THIN)
_XL_CENTER       = Alignment(horizontal="center", vertical="center")
_XL_LEFT         = Alignment(horizontal="left",   vertical="center")
_XL_RIGHT        = Alignment(horizontal="right",  vertical="center")

_XL_SUBHEAD_FONT = Font(name=FONT_NAME, bold=True, color="FFFFFF", size=10)
_XL_BODY_FONT    = Font(name=FONT_NAME, size=10)
_XL_TOTAL_FONT   = Font(name=FONT_NAME, bold=True, size=10, color="1F4E79")
_XL_LINK_FONT    = Font(name=FONT_NAME, size=10, color="1F4E79", underline="single")

# Spalten-Definition: (key_in_tx, Spaltenüberschrift, Breite, Ausrichtung)
_XL_COLUMNS = [
    ("id",            "Trans.-ID",          10, _XL_RIGHT),
    ("chip",          "RFID-Chip",          16, _XL_LEFT),
    ("benutzer",      "Benutzer",           18, _XL_LEFT),
    ("station",       "Ladestation",        22, _XL_LEFT),
    ("anschluss",     "Anschluss",          11, _XL_CENTER),
    ("start_time",    "Start",              20, _XL_CENTER),
    ("stop_time",     "Ende",               20, _XL_CENTER),
    ("dauer_min",     "Dauer (min)",        12, _XL_RIGHT),
    ("zaehler_start", "Zähler Start (Wh)", 18, _XL_RIGHT),
    ("zaehler_ende",  "Zähler Ende (Wh)",  18, _XL_RIGHT),
    ("energie_kwh",   "Energie (kWh)",      15, _XL_RIGHT),
    ("leistung_kw",   "Ø Leistung (kW)",   15, _XL_RIGHT),
    ("max_kw",        "Max. Leistung (kW)", 17, _XL_RIGHT),
    ("stopgrund",     "Stopgrund",          18, _XL_LEFT),
]


def _xl_hdr_cell(ws, row, col, val):
    c = ws.cell(row=row, column=col, value=val)
    c.font = _XL_SUBHEAD_FONT; c.fill = _XL_SUBHEAD_FILL
    c.alignment = _XL_CENTER;  c.border = _XL_BORDER
    ws.row_dimensions[row].height = 20
    return c


def _xl_data_cell(ws, row, col, val, align, fill):
    c = ws.cell(row=row, column=col, value=val)
    c.font = _XL_BODY_FONT; c.fill = fill
    c.alignment = align; c.border = _XL_BORDER
    return c


def _xl_total_cell(ws, row, col, val, align):
    c = ws.cell(row=row, column=col, value=val)
    c.font = _XL_TOTAL_FONT; c.fill = _XL_TOTAL_FILL
    c.alignment = align; c.border = _XL_BORDER
    return c


def _xl_link_cell(ws, row, col, val, target_sheet, fill):
    c = ws.cell(row=row, column=col, value=val)
    c.hyperlink = f"#'{target_sheet}'!A1"
    c.font = _XL_LINK_FONT; c.fill = fill
    c.border = _XL_BORDER; c.alignment = _XL_LEFT
    return c


def _xl_sheet_header(ws, title_val, sub_val, n_cols):
    ws.sheet_view.showGridLines = False
    ws.merge_cells(f"A1:{get_column_letter(n_cols)}1")
    t = ws["A1"]
    t.value = title_val
    t.font  = Font(name=FONT_NAME, bold=True, size=14, color="1F4E79")
    t.alignment = _XL_CENTER
    ws.row_dimensions[1].height = 30
    ws.merge_cells(f"A2:{get_column_letter(n_cols)}2")
    s = ws["A2"]
    s.value = sub_val
    s.font  = Font(name=FONT_NAME, italic=True, size=10, color="595959")
    s.alignment = _XL_CENTER
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 8


def build_excel(transactions: list, label: str, date_from: str = "", date_to: str = "",
                chip_notes_map: dict = None) -> bytes:
    """Baut eine Excel-Datei im Format des Original-Skripts.

    Sheets:
      1. Auswertung nach Benutzer  – Zusammenfassung pro Name
      2. Übersicht pro Chip        – alle Chips mit Link zu Detailblatt
      3..N  Ein Detailblatt pro RFID-Chip

    chip_notes_map: optional dict {id_tag -> note_string} für alle bekannten Chips,
                    auch solche ohne Transaktionen im Zeitraum.
    """
    if chip_notes_map is None:
        chip_notes_map = {}

    # ── Daten nach Chip gruppieren ───────────────────────────
    all_data: dict = {}
    for tx in transactions:
        chip = tx.get("chip", "")
        if not chip:
            continue
        all_data.setdefault(chip, []).append(tx)

    # Alle bekannten Chips einschließen (auch ohne Transaktionen)
    for chip in chip_notes_map:
        all_data.setdefault(chip, [])

    # ── Statistiken vorberechnen ─────────────────────────────
    chip_stats: dict = {}
    for chip, rows in all_data.items():
        energy   = sum(float(r.get("energie_kwh") or 0) for r in rows
                       if r.get("energie_kwh") not in (None, "NULL", ""))
        duration = sum(float(r.get("dauer_min") or 0)   for r in rows
                       if r.get("dauer_min") not in (None, "NULL", ""))
        benutzer = (rows[0].get("benutzer") or "").strip() if rows else ""
        # note aus der Map bevorzugen (enthält Chip-Kommentar aus ocpp_tag)
        note = chip_notes_map.get(chip, "") or ""
        chip_stats[chip] = {
            "energy":   round(energy, 3),
            "duration": round(duration, 1),
            "count":    len(rows),
            "benutzer": benutzer,
            "note":     note,
        }

    user_stats: dict = defaultdict(lambda: {"energy": 0.0, "duration": 0.0, "count": 0, "chips": []})
    for chip, st in chip_stats.items():
        name = st["benutzer"] or st["note"] or f"(kein Name – {chip})"
        user_stats[name]["energy"]   += st["energy"]
        user_stats[name]["duration"] += st["duration"]
        user_stats[name]["count"]    += st["count"]
        user_stats[name]["chips"].append(chip)

    date_from_str = date_from[:10] if date_from else ""
    date_to_str   = date_to[:10]   if date_to   else ""
    zeitraum_sub  = (f"Zeitraum: {date_from_str} bis {date_to_str}"
                     if date_from_str else label)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ── Sheet 1: Auswertung nach Benutzer ────────────────────
    ws_user = wb.create_sheet("Auswertung nach Benutzer")
    _xl_sheet_header(ws_user,
        f"SteVe Ladehistorie – Auswertung nach Benutzer – {label}",
        zeitraum_sub, 4)

    for ci, h in enumerate(["Benutzer", "Ladevorgänge", "Ges. Energie (kWh)", "RFID-Chips"], 1):
        _xl_hdr_cell(ws_user, 4, ci, h)

    urow = 5
    for name, st in sorted(user_stats.items()):
        fill = _XL_ALT_FILL if urow % 2 == 0 else _XL_WHITE_FILL
        _xl_data_cell(ws_user, urow, 1, name,          _XL_LEFT,  fill)
        _xl_data_cell(ws_user, urow, 2, st["count"],   _XL_RIGHT, fill)
        c = _xl_data_cell(ws_user, urow, 3, st["energy"], _XL_RIGHT, fill)
        c.number_format = "0.000"
        _xl_data_cell(ws_user, urow, 4, ", ".join(st["chips"]), _XL_LEFT, fill)
        ws_user.row_dimensions[urow].height = 18
        urow += 1

    if urow > 5:
        _xl_total_cell(ws_user, urow, 1, "GESAMT", _XL_LEFT)
        _xl_total_cell(ws_user, urow, 2, f"=SUM(B5:B{urow-1})", _XL_RIGHT)
        c = _xl_total_cell(ws_user, urow, 3, f"=SUM(C5:C{urow-1})", _XL_RIGHT)
        c.number_format = "0.000"
        _xl_total_cell(ws_user, urow, 4, "", _XL_LEFT)

    ws_user.column_dimensions["A"].width = 28
    ws_user.column_dimensions["B"].width = 14
    ws_user.column_dimensions["C"].width = 20
    ws_user.column_dimensions["D"].width = 50

    # ── Sheet 2: Übersicht pro Chip ──────────────────────────
    ws_summary = wb.create_sheet("Übersicht pro Chip")
    _xl_sheet_header(ws_summary,
        f"SteVe Ladehistorie – Übersicht pro Chip – {label}",
        zeitraum_sub, 6)

    for ci, h in enumerate(["RFID-Chip", "Note / Kommentar", "Benutzer",
                              "Ladevorgänge", "Ges. Energie (kWh)", "Blatt"], 1):
        _xl_hdr_cell(ws_summary, 4, ci, h)

    summary_row = 5
    for chip, st in chip_stats.items():
        fill = _XL_ALT_FILL if summary_row % 2 == 0 else _XL_WHITE_FILL
        sheet_name = chip[:31]
        _xl_link_cell(ws_summary, summary_row, 1, chip, sheet_name, fill)
        _xl_data_cell(ws_summary, summary_row, 2, st["note"],     _XL_LEFT,  fill)
        _xl_data_cell(ws_summary, summary_row, 3, st["benutzer"], _XL_LEFT,  fill)
        _xl_data_cell(ws_summary, summary_row, 4, st["count"],    _XL_RIGHT, fill)
        c = _xl_data_cell(ws_summary, summary_row, 5, st["energy"], _XL_RIGHT, fill)
        c.number_format = "0.000"
        _xl_link_cell(ws_summary, summary_row, 6, sheet_name, sheet_name, fill)
        ws_summary.row_dimensions[summary_row].height = 18
        summary_row += 1

    if summary_row > 5:
        _xl_total_cell(ws_summary, summary_row, 1, "GESAMT", _XL_LEFT)
        for col in (2, 3, 6):
            _xl_total_cell(ws_summary, summary_row, col, "", _XL_LEFT)
        _xl_total_cell(ws_summary, summary_row, 4, f"=SUM(D5:D{summary_row-1})", _XL_RIGHT)
        c = _xl_total_cell(ws_summary, summary_row, 5, f"=SUM(E5:E{summary_row-1})", _XL_RIGHT)
        c.number_format = "0.000"

    ws_summary.column_dimensions["A"].width = 20
    ws_summary.column_dimensions["B"].width = 28
    ws_summary.column_dimensions["C"].width = 22
    ws_summary.column_dimensions["D"].width = 14
    ws_summary.column_dimensions["E"].width = 20
    ws_summary.column_dimensions["F"].width = 22

    # ── Ein Detailblatt pro Chip ─────────────────────────────
    for chip, rows in sorted(all_data.items()):
        safe_name = chip[:31]
        note      = chip_notes_map.get(chip, "") or ""
        ws = wb.create_sheet(safe_name)
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A4"

        n_cols = len(_XL_COLUMNS)
        ws.merge_cells(f"A1:{get_column_letter(n_cols)}1")
        t = ws["A1"]
        t.value     = (f"Ladehistorie: {chip}"
                       + (f"  |  {note}" if note else "")
                       + f"  |  {label}")
        t.font      = Font(name=FONT_NAME, bold=True, size=12, color="1F4E79")
        t.alignment = _XL_CENTER
        ws.row_dimensions[1].height = 26

        ws.merge_cells(f"A2:{get_column_letter(n_cols)}2")
        ws["A2"].value     = zeitraum_sub
        ws["A2"].font      = Font(name=FONT_NAME, italic=True, size=9, color="595959")
        ws["A2"].alignment = _XL_CENTER
        ws.row_dimensions[2].height = 16
        ws.row_dimensions[3].height = 6

        for col_idx, (_, col_label, width, _align) in enumerate(_XL_COLUMNS, 1):
            _xl_hdr_cell(ws, 3, col_idx, col_label)
            ws.column_dimensions[get_column_letter(col_idx)].width = width
        ws.row_dimensions[3].height = 20

        if not rows:
            ws.merge_cells(f"A4:{get_column_letter(n_cols)}4")
            c = ws["A4"]
            c.value     = "Keine Ladevorgänge im gewählten Zeitraum."
            c.font      = Font(name=FONT_NAME, italic=True, size=10, color="595959")
            c.alignment = _XL_CENTER
            continue

        for row_idx, tx in enumerate(rows, 4):
            fill = _XL_ALT_FILL if row_idx % 2 == 0 else _XL_WHITE_FILL
            ws.row_dimensions[row_idx].height = 18
            for col_idx, (key, _, _, align) in enumerate(_XL_COLUMNS, 1):
                raw = tx.get(key, "")
                val = None if raw in ("NULL", None, "") else raw
                if key in ("start_time", "stop_time"):
                    val = utc_to_local(val) or val
                elif key in ("anschluss", "zaehler_start", "zaehler_ende"):
                    try: val = int(val)
                    except: pass
                elif key in ("dauer_min", "energie_kwh", "leistung_kw", "max_kw"):
                    try: val = float(val)
                    except: pass
                c = ws.cell(row=row_idx, column=col_idx, value=val)
                c.font = _XL_BODY_FONT; c.fill = fill
                c.alignment = align; c.border = _XL_BORDER
                if key == "energie_kwh" and val is not None:
                    c.number_format = "0.000"
                elif key == "dauer_min" and val is not None:
                    c.number_format = "0.0"
                elif key in ("start_time", "stop_time") and isinstance(val, datetime):
                    c.number_format = "DD.MM.YYYY HH:MM"
                elif key in ("leistung_kw", "max_kw") and val is not None:
                    c.number_format = "0.00"

        total_row = len(rows) + 4
        ws.row_dimensions[total_row].height = 20

        # Zuerst alle Zellen der SUMME-Zeile stylen/befüllen,
        # Spaltennummern für SUM-Spalten ermitteln
        dauer_col  = next(i for i, (k,_,_,_) in enumerate(_XL_COLUMNS, 1) if k == "dauer_min")
        energie_col= next(i for i, (k,_,_,_) in enumerate(_XL_COLUMNS, 1) if k == "energie_kwh")
        merge_end  = dauer_col - 1  # Merge endet eine Spalte vor dauer_min

        # Alle Zellen ZUERST befüllen/stylen, dann erst mergen
        for col_idx, (key, _, _, _align) in enumerate(_XL_COLUMNS, 1):
            if key in ("dauer_min", "energie_kwh"):
                col_letter = get_column_letter(col_idx)
                c = ws.cell(row=total_row, column=col_idx,
                            value=f"=SUM({col_letter}4:{col_letter}{total_row-1})")
                c.font = _XL_TOTAL_FONT; c.fill = _XL_TOTAL_FILL
                c.border = _XL_BORDER; c.alignment = _XL_RIGHT
                c.number_format = "0.000" if key == "energie_kwh" else "0.0"
            else:
                val = "SUMME" if col_idx == 1 else ""
                c = ws.cell(row=total_row, column=col_idx, value=val)
                c.font = _XL_TOTAL_FONT; c.fill = _XL_TOTAL_FILL
                c.border = _XL_BORDER
                if col_idx == 1:
                    c.alignment = _XL_RIGHT

        # Merge: A bis Spalte vor dauer_min; dauer_min + energie_kwh bleiben eigene Zellen
        ws.merge_cells(f"A{total_row}:{get_column_letter(merge_end)}{total_row}")

    wb.calculation.calcMode = "auto"
    wb.calculation.fullCalcOnLoad = True
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.read()

# ─────────────────────────────────────────────
# Auth-Hilfsfunktionen
# ─────────────────────────────────────────────

# ─────────────────────────────────────────────
# Session-Tracking (serverseitig, für Admin-Übersicht + Abmelden erzwingen)
# ─────────────────────────────────────────────

SESSION_ONLINE_MIN  = 5     # gilt als "online", wenn letzte Aktivität jünger ist

def _env_int(name: str, default: int) -> int:
    try:
        return max(0, int(os.environ.get(name, default)))
    except ValueError:
        return default

# Sitzungs-Limits (0 = aus), per .env überschreibbar
SESSION_IDLE_MIN     = _env_int("SESSION_IDLE_MIN", 60)      # Abmeldung nach X min ohne Klick
SESSION_MAX_HOURS    = _env_int("SESSION_MAX_HOURS", 12)     # Höchstdauer ab Anmeldung
SESSION_MAX_PER_USER = _env_int("SESSION_MAX_PER_USER", 3)   # gleichzeitige Sitzungen je Benutzer
SESSION_KEEP_DAYS    = 31   # Obergrenze für Altlasten in der Tabelle

from datetime import timedelta as _td
app.config["PERMANENT_SESSION_LIFETIME"] = _td(hours=SESSION_MAX_HOURS) if SESSION_MAX_HOURS else _td(days=SESSION_KEEP_DAYS)


def _is_auto_refresh() -> bool:
    """Hintergrund-Abfragen (Live-Kacheln, Sitzungsliste …) zählen nicht als Aktivität."""
    return request.headers.get("X-Auto-Refresh") == "1"


def _expired_reason(row) -> str:
    """'' wenn gültig, sonst Grund für die Abmeldung."""
    if SESSION_MAX_HOURS and row["created_at"] < _utc(hours=SESSION_MAX_HOURS):
        return "max"
    if SESSION_IDLE_MIN and (row["last_active"] or row["last_seen"]) < _utc(minutes=SESSION_IDLE_MIN):
        return "idle"
    return ""


def purge_expired_sessions(db) -> None:
    db.execute("DELETE FROM web_sessions WHERE last_seen < ?", (_utc(days=SESSION_KEEP_DAYS),))
    if SESSION_MAX_HOURS:
        db.execute("DELETE FROM web_sessions WHERE created_at < ?", (_utc(hours=SESSION_MAX_HOURS),))
    if SESSION_IDLE_MIN:
        db.execute("DELETE FROM web_sessions WHERE COALESCE(last_active, last_seen) < ?",
                   (_utc(minutes=SESSION_IDLE_MIN),))

def _utc(dt=None, **delta) -> str:
    from datetime import timedelta
    return ((dt or datetime.utcnow()) - timedelta(**delta)).strftime("%Y-%m-%d %H:%M:%S")

def create_session_row(db) -> None:
    sid = secrets.token_urlsafe(24)
    session["sid"] = sid
    now = _utc()
    purge_expired_sessions(db)
    db.execute("INSERT INTO web_sessions (sid, user_id, username, ip, user_agent, created_at, last_seen, last_active) "
               "VALUES (?,?,?,?,?,?,?,?)",
               (sid, session["user_id"], session["username"], request.remote_addr,
                (request.headers.get("User-Agent") or "")[:300], now, now, now))
    if SESSION_MAX_PER_USER:
        # Älteste Sitzungen des Benutzers beenden, wenn das Limit überschritten ist
        old = db.execute("SELECT sid FROM web_sessions WHERE user_id=? AND sid<>? "
                         "ORDER BY COALESCE(last_active, last_seen) DESC, rowid DESC LIMIT -1 OFFSET ?",
                         (session["user_id"], sid, SESSION_MAX_PER_USER - 1)).fetchall()
        for r in old:
            db.execute("DELETE FROM web_sessions WHERE sid=?", (r["sid"],))
        if old:
            log.info("SESSION_LIMIT | user=%s | ip=%s | beendet=%d",
                     session["username"], request.remote_addr, len(old))
    db.commit()

def end_sessions_of_user(db, user_id: int, keep_sid: str = None) -> int:
    if keep_sid:
        cur = db.execute("DELETE FROM web_sessions WHERE user_id=? AND sid<>?", (user_id, keep_sid))
    else:
        cur = db.execute("DELETE FROM web_sessions WHERE user_id=?", (user_id,))
    db.commit()
    return cur.rowcount

@app.before_request
def track_session():
    if request.endpoint in (None, "static", "favicon") or "user_id" not in session:
        return
    db  = get_db()
    sid = session.get("sid")
    if not sid:
        # Session von vor dem Update → einmalig registrieren statt rauszuwerfen
        create_session_row(db)
        return
    row = db.execute("SELECT created_at, last_seen, last_active FROM web_sessions WHERE sid=?",
                     (sid,)).fetchone()
    reason = "ended" if not row else _expired_reason(row)
    if reason:
        # Vom Admin beendet, Limit erreicht oder abgelaufen
        if row:
            db.execute("DELETE FROM web_sessions WHERE sid=?", (sid,))
            db.commit()
        log.info("SESSION_%s | user=%s | ip=%s",
                 {"ended": "ENDED", "idle": "IDLE_TIMEOUT", "max": "MAX_AGE"}[reason],
                 session.get("username"), request.remote_addr)
        session.clear()
        flash({"ended": "Deine Sitzung wurde beendet. Bitte melde dich erneut an.",
               "idle":  f"Du wurdest nach {SESSION_IDLE_MIN} Minuten ohne Aktivität abgemeldet.",
               "max":   f"Deine Sitzung ist nach {SESSION_MAX_HOURS} Stunden abgelaufen. "
                        f"Bitte melde dich erneut an."}[reason], "warning")
        if request.path.startswith(("/api/", "/admin/api/")) or _is_auto_refresh():
            abort(401)   # Seite lädt neu → Login zeigt die Meldung
        return redirect(url_for("login"))
    now, active = _utc(), not _is_auto_refresh()
    # Schreibzugriffe drosseln: höchstens einmal pro Minute
    if row["last_seen"] < _utc(seconds=60) or (active and (row["last_active"] or "") < _utc(seconds=60)):
        if active:
            db.execute("UPDATE web_sessions SET last_seen=?, last_active=?, ip=? WHERE sid=?",
                       (now, now, request.remote_addr, sid))
        else:
            db.execute("UPDATE web_sessions SET last_seen=?, ip=? WHERE sid=?",
                       (now, request.remote_addr, sid))
        db.commit()


def short_ua(ua: str) -> str:
    """User-Agent → 'Chrome · Windows'"""
    ua = ua or ""
    browser = next((n for k, n in [("Edg/", "Edge"), ("OPR/", "Opera"), ("Firefox/", "Firefox"),
                                   ("Chrome/", "Chrome"), ("Safari/", "Safari")] if k in ua), "Unbekannt")
    os_ = next((n for k, n in [("Windows", "Windows"), ("Android", "Android"), ("iPhone", "iPhone"),
                               ("iPad", "iPad"), ("Mac OS", "macOS"), ("Linux", "Linux")] if k in ua), "")
    return f"{browser} · {os_}" if os_ else browser


def login_required(f):
    @wraps(f)
    def decorated(*args, **kwargs):
        if "user_id" not in session:
            return redirect(url_for("login"))
        return f(*args, **kwargs)
    return decorated


def role_required(*roles):
    def decorator(f):
        @wraps(f)
        def decorated(*args, **kwargs):
            # Passwortänderung erzwingen bevor andere Seiten zugänglich sind
            if session.get("must_change_password") and request.endpoint != "change_password":
                return redirect(url_for("change_password"))
            if "user_id" not in session:
                return redirect(url_for("login"))
            if session.get("role") not in roles:
                abort(403)
            return f(*args, **kwargs)
        return decorated
    return decorator

def view_role() -> str:
    """Admin sieht Dashboard/Historie/Export wie die Buchhaltung."""
    r = session.get("role")
    return "buchhaltung" if r == "admin" else r

# ─────────────────────────────────────────────
# Zeitraum-Hilfsfunktionen
# ─────────────────────────────────────────────

_MONATE = ["Januar", "Februar", "März", "April", "Mai", "Juni", "Juli",
           "August", "September", "Oktober", "November", "Dezember"]

def monat_label(d) -> str:
    """Deutscher Monatsname + Jahr, unabhängig von der System-Locale."""
    return f"{_MONATE[d.month - 1]} {d.year}"


def get_months(n=12, include_current=True) -> list:
    """Gibt n Monate zurück, optional mit dem laufenden Monat voran."""
    months = []
    today = date.today().replace(day=1)
    start = 0 if include_current else 1
    for i in range(start, n + start):
        d = today - relativedelta(months=i)
        label = monat_label(d)
        months.append({
            "value": d.strftime("%Y-%m"),
            "label": label,
            "label_select": label + (" (aktuell)" if i == 0 else ""),
            "is_current": i == 0,
        })
    return months


# Auswählbare Zeiträume im Dashboard (nur Admin): Wert → Beschriftung
DASH_RANGES = [("12", "letzte 12 Monate"), ("24", "letzte 24 Monate"),
               ("36", "letzte 36 Monate"), ("all", "gesamter Zeitraum")]
DASH_RANGE_MAX = 180   # Obergrenze für „gesamter Zeitraum“ (Monate)


def months_since_first_tx() -> tuple:
    """(Anzahl Monate seit dem ersten Ladevorgang inkl. laufendem, 'YYYY-MM' oder None)."""
    tbl = "transaction_start" if STEVE_VERSION == "current" else "`transaction`"
    rows = run_mysql(f"SELECT DATE_FORMAT(MIN(start_timestamp),'%Y-%m') FROM {tbl};")
    first = _nn(rows[0][0]) if rows and rows[0] else None
    if not first or not re.fullmatch(r"\d{4}-\d{2}", first):
        return 12, None
    today = date.today()
    n = (today.year - int(first[:4])) * 12 + today.month - int(first[5:7]) + 1
    return max(12, min(n, DASH_RANGE_MAX)), first


def dash_range() -> tuple:
    """
    Gewählter Statistik-Zeitraum → (key, Anzahl Monate inkl. laufendem, Beschriftung).
    Nur der Admin darf vom Standard (12 Monate) abweichen.
    """
    key = request.args.get("range", "12")
    if session.get("role") != "admin" or key not in dict(DASH_RANGES) or key == "12":
        return "12", 12, "letzte 12 Monate"
    if key != "all":
        return key, int(key), dict(DASH_RANGES)[key]
    n, first = months_since_first_tx()
    return "all", n, f"gesamter Zeitraum (seit {first[5:7]}/{first[:4]})" if first else "gesamter Zeitraum"


def get_past_months(n=12) -> list:
    return get_months(n, include_current=False)


def month_range(ym: str) -> tuple:
    y, m = int(ym[:4]), int(ym[5:7])
    first = date(y, m, 1)
    last  = first + relativedelta(months=1) - relativedelta(days=1)
    return first.strftime("%Y-%m-%d 00:00:00"), last.strftime("%Y-%m-%d 23:59:59")


def get_days_in_month(ym: str) -> list:
    y, m = int(ym[:4]), int(ym[5:7])
    first = date(y, m, 1)
    last  = first + relativedelta(months=1) - relativedelta(days=1)
    days = []
    cur = first
    while cur <= last:
        days.append({"value": cur.strftime("%Y-%m-%d"), "label": cur.strftime("%d.%m.%Y")})
        cur += relativedelta(days=1)
    return days

# ─────────────────────────────────────────────
# Routen – Auth
# ─────────────────────────────────────────────

@app.route("/")
def index():
    if "user_id" in session:
        return redirect(url_for("dashboard"))
    return redirect(url_for("login"))


@app.route("/login", methods=["GET", "POST"])
@limiter.limit("10 per minute")
def login():
    if "user_id" in session:
        return redirect(url_for("index"))
    if request.method == "POST":
        username = request.form.get("username", "").strip()
        password = request.form.get("password", "")
        db = get_db()
        user = db.execute(
            "SELECT * FROM web_users WHERE username = ?", (username,)
        ).fetchone()
        if user and verify_password(password, user["password"]):
            session.clear()
            session["user_id"] = user["id"]
            session["username"] = user["username"]
            session["role"] = user["role"]
            session.permanent = True
            create_session_row(db)
            # Last-Login timestamp aktualisieren
            now = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")
            db.execute("UPDATE web_users SET last_login=? WHERE id=?", (now, user["id"]))
            db.commit()
            audit("LOGIN_OK", f"role={user['role']}")
            # Erstes Login: created_at == password_changed_at → Passwort ändern erzwingen
            ca  = user["created_at"]
            pca = user["password_changed_at"]
            if ca and pca and ca == pca and user["role"] != "admin":
                session["must_change_password"] = True
                return redirect(url_for("change_password"))
            return redirect(url_for("dashboard"))
        log.warning("LOGIN_FAIL | user=%s | ip=%s", username, request.remote_addr)
        flash("Benutzername oder Passwort falsch.", "danger")
    return render_template("login.html")


@app.route("/logout")
def logout():
    if session.get("sid"):
        db = get_db()
        db.execute("DELETE FROM web_sessions WHERE sid=?", (session["sid"],))
        db.commit()
        audit("LOGOUT")
    session.clear()
    return redirect(url_for("login"))


@app.route("/change-password", methods=["GET", "POST"])
@login_required
def change_password():
    """Eigenes Passwort ändern (für alle Rollen außer admin, erzwungen beim Erst-Login)."""
    must_change = session.get("must_change_password", False)
    error = None
    if request.method == "POST":
        current_pw  = request.form.get("current_password", "")
        new_pw      = request.form.get("new_password", "").strip()
        confirm_pw  = request.form.get("confirm_password", "").strip()
        db = get_db()
        user = db.execute("SELECT * FROM web_users WHERE id=?", (session["user_id"],)).fetchone()
        if not user or not verify_password(current_pw, user["password"]):
            error = "Das aktuelle Passwort ist falsch."
        elif not check_password_policy(new_pw)[0]:
            error = check_password_policy(new_pw)[1]
        elif new_pw != confirm_pw:
            error = "Die neuen Passwörter stimmen nicht überein."
        else:
            now = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")
            db.execute(
                "UPDATE web_users SET password=?, password_changed_at=? WHERE id=?",
                (hash_password(new_pw), now, session["user_id"])
            )
            db.commit()
            session.pop("must_change_password", None)
            n = end_sessions_of_user(db, session["user_id"], keep_sid=session.get("sid"))
            audit("PASSWORD_CHANGE", f"andere_sessions_beendet={n}")
            flash("Passwort erfolgreich geändert.", "success")
            role = session.get("role")
            if role == "admin":
                return redirect(url_for("admin_users"))
            return redirect(url_for("dashboard"))
    return render_template("change_password.html", must_change=must_change, error=error)

# ─────────────────────────────────────────────
# Routen – Dashboard & Ladehistorie
# ─────────────────────────────────────────────

@app.route("/dashboard")
@role_required("user", "userplus", "buchhaltung", "admin")
def dashboard():
    role     = view_role()
    is_admin = session.get("role") == "admin"
    # Monatsauswahl: Admin kann jeden Monat seit dem ersten Ladevorgang auswerten
    n_select = months_since_first_tx()[0] if is_admin else 12
    months   = get_months(n_select, include_current=True)
    all_chips_info = fetch_all_chips() if role == "buchhaltung" else []

    # Statistik für die Stat-Cards (letzte 12 Monate inkl. laufendem Monat)
    if role == "buchhaltung":
        chips = [c["id_tag"] for c in all_chips_info]
    else:
        chips = own_chips()
    init_stats = fetch_monthly_stats_for_chips(chips, get_months(12, include_current=True))
    init_kwh   = round(sum(s["kwh"] for s in init_stats), 3)
    init_count = sum(s["count"] for s in init_stats)

    today_ym = date.today().strftime("%Y-%m")
    return render_template("dashboard.html",
                           months=months,
                           role=role,
                           username=session["username"],
                           all_chips_info=all_chips_info,
                           init_kwh=init_kwh,
                           init_count=init_count,
                           today_ym=today_ym,
                           ranges=DASH_RANGES if is_admin else [],
                           show_live=session.get("role") != "buchhaltung")


@app.route("/api/stats")
@role_required("user", "userplus", "buchhaltung", "admin")
def api_stats():
    """JSON-Endpunkt für Chart.js-Daten."""
    role        = view_role()
    ym          = request.args.get("month", "")        # leer = Übersicht 12 Monate
    note_filter = request.args.get("note_filter", "").strip()

    if role == "buchhaltung":
        # Für Totals nur die gefilterten Chips verwenden
        filtered_chips_info = filter_chips_by_note(fetch_all_chips(), note_filter)
        filtered_chips = [c["id_tag"] for c in filtered_chips_info]
        if ym:
            # Tagesauflösung: gestapelter Balken pro Tag, aufgeteilt nach Note
            data = fetch_daily_stats_by_note(ym, note_filter)
            day_stats = fetch_daily_stats_for_chips(filtered_chips, ym)
            days = get_days_in_month(ym)
            total_kwh = round(sum(day_stats.get(d["value"], 0.0) for d in days), 3)
            total_cnt = sum(day_stats.get(d["value"] + "_count", 0) for d in days)
        else:
            range_key, n_months, range_label = dash_range()
            months = list(reversed(get_months(n_months, include_current=True)))
            if range_key != "12":
                # Längerer Zeitraum: nur Gesamtwerte je Monat (kWh + Anzahl),
                # die Aufteilung nach Person wäre nicht mehr lesbar
                summary = fetch_monthly_stats_for_chips(filtered_chips, months)
                return jsonify({
                    "type": "totals",
                    "labels": [f"{m['value'][5:7]}/{m['value'][2:4]}" for m in months],
                    "months": [m["value"] for m in months],
                    "data":   [s["kwh"] for s in summary],
                    "counts": [s["count"] for s in summary],
                    "total_kwh":   round(sum(s["kwh"] for s in summary), 3),
                    "total_count": sum(s["count"] for s in summary),
                    "note_filter": note_filter,
                    "range_label": range_label,
                })
            # Monatsauflösung: gestapelter Balken pro Monat
            data = fetch_monthly_stats_by_note(months, note_filter)
            summary = fetch_monthly_stats_for_chips(filtered_chips, months)
            total_kwh = round(sum(s["kwh"] for s in summary), 3)
            total_cnt = sum(s["count"] for s in summary)
        return jsonify({
            "type": "stacked",
            "labels": data["labels"],
            "datasets": data["datasets"],
            "total_kwh": total_kwh,
            "total_count": total_cnt,
            "note_filter": note_filter,
        })
    else:
        # user / userplus: einfacher Balken kWh pro Monat oder pro Tag
        db       = get_db()
        user_row = db.execute("SELECT steve_user FROM web_users WHERE id=?",
                              (session["user_id"],)).fetchone()
        steve_user = user_row["steve_user"] if user_row else None
        chips    = fetch_chips_for_note(steve_user) if steve_user else []
        if ym:
            # Tagesauflösung für den gewählten Monat
            days  = get_days_in_month(ym)
            stats = fetch_daily_stats_for_chips(chips, ym)
            labels = [d["label"] for d in days]
            data   = [stats.get(d["value"], 0.0) for d in days]
            counts = [stats.get(d["value"] + "_count", 0) for d in days]
            return jsonify({
                "type": "bar_daily",
                "labels": labels,
                "data":   data,
                "total_kwh":   round(sum(data), 3),
                "total_count": sum(counts),
            })
        else:
            # Aktueller Monat + 12 vergangene, älteste zuerst für Chart
            months = list(reversed(get_months(12, include_current=True)))
            stats  = fetch_monthly_stats_for_chips(chips, months)
            return jsonify({
                "type": "bar",
                "labels": [s["label"] for s in stats],
                "data":   [s["kwh"]  for s in stats],
                "total_kwh":   round(sum(s["kwh"]   for s in stats), 3),
                "total_count": sum(s["count"] for s in stats),
            })


def own_chips() -> list:
    """Chips des angemeldeten users/userplus (über die zugewiesene Note)."""
    row = get_db().execute("SELECT steve_user FROM web_users WHERE id=?",
                           (session["user_id"],)).fetchone()
    return fetch_chips_for_note(row["steve_user"]) if row and row["steve_user"] else []


@app.route("/api/live")
@role_required("user", "userplus", "admin")
def api_live():
    """Laufende Ladevorgänge – Admin alle, sonst nur eigene Chips. Nicht für die Buchhaltung."""
    if view_role() == "buchhaltung":
        data = fetch_live_charging(None)
    else:
        data = fetch_live_charging(own_chips())
        for d in data:
            d["name"] = ""          # eigene Vorgänge – Name nicht nötig
    return jsonify(data)


@app.route("/wallboxen")
@role_required("buchhaltung", "admin")
def wallboxes():
    return render_template("wallboxes.html", username=session["username"])


@app.route("/api/wallboxen")
@role_required("buchhaltung", "admin")
def api_wallboxes():
    return jsonify(fetch_wallboxes())


@app.route("/wallboxen/<path:cb_id>")
@role_required("buchhaltung", "admin")
def wallbox_history(cb_id):
    """Ladevorgänge einer Wallbox – Monat wählbar, laufende Vorgänge inklusive."""
    try:
        _sanitize_station(cb_id)
    except ValueError:
        abort(404)
    if not run_mysql(f"SELECT 1 FROM charge_box WHERE charge_box_id = '{cb_id}';"):
        abort(404)
    box = next((b for b in fetch_wallboxes()["boxes"] if b["id"] == cb_id), {"id": cb_id})

    ym = request.args.get("month", "") or date.today().strftime("%Y-%m")
    if not re.fullmatch(r"\d{4}-\d{2}", ym):
        ym = date.today().strftime("%Y-%m")
    cur = datetime.strptime(ym, "%Y-%m").date()
    prev_ym = (cur - relativedelta(months=1)).strftime("%Y-%m")
    next_ym = (cur + relativedelta(months=1)).strftime("%Y-%m")
    if next_ym > date.today().strftime("%Y-%m"):
        next_ym = None

    date_from, date_to = month_range(ym)
    txs = fetch_transactions([], date_from, date_to, station=cb_id)

    # Name je Chip (Kommentar in SteVe), laufende Vorgänge mit Live-Werten ergänzen
    notes = {c["id_tag"]: c["note"] for c in fetch_all_chips()}
    live  = {str(l["id"]): l for l in fetch_live_charging(None) if l["station"] == cb_id}
    for tx in txs:
        tx["name"] = notes.get(tx["chip"]) or tx.get("benutzer") or ""
        tx["running"] = _nn(tx.get("stop_time")) is None
        if tx["running"]:
            l = live.get(str(tx["id"]))
            tx["live"] = l
            if l:
                tx["energie_kwh"] = l["energy_kwh"]
                tx["dauer_min"]   = l["dauer_min"]

    def _f(v):
        try:
            return float(v)
        except (TypeError, ValueError):
            return 0.0

    total_kwh = round(sum(_f(t["energie_kwh"]) for t in txs), 3)
    total_min = sum(_f(t["dauer_min"]) for t in txs if not t["running"])

    # Zusammenfassung je Person
    per = {}
    for t in txs:
        key = t["name"] or t["chip"]
        p = per.setdefault(key, {"name": key, "count": 0, "kwh": 0.0, "min": 0.0})
        p["count"] += 1
        p["kwh"]   += _f(t["energie_kwh"])
        p["min"]   += _f(t["dauer_min"])
    per_person = sorted(per.values(), key=lambda p: -p["kwh"])

    return render_template("wallbox_history.html",
                           box=box, txs=list(reversed(txs)), ym=ym,
                           period_label=monat_label(cur),
                           prev_ym=prev_ym, next_ym=next_ym,
                           months=get_months(24),
                           total_kwh=total_kwh,
                           avg_kw=avg_power_kw(sum(_f(t["energie_kwh"]) for t in txs if not t["running"]), total_min),
                           per_person=per_person,
                           username=session["username"])


@app.route("/history")
@role_required("user", "userplus", "buchhaltung", "admin")
def history():
    role        = view_role()
    ym          = request.args.get("month", "")
    chip_filter = request.args.getlist("chips")
    note_filter = request.args.get("note_filter", "Mitarbeiter").strip()

    if not ym:
        flash("Bitte wähle einen Monat aus.", "warning")
        return redirect(url_for("dashboard"))

    # Zeitraum
    date_from, date_to = month_range(ym)
    period_label = monat_label(datetime.strptime(ym, "%Y-%m"))

    # Chips ermitteln
    if role == "buchhaltung":
        all_chips_info_full = fetch_all_chips()
        # Note-Filter anwenden (Chip-Auswahl hat Vorrang vor Note-Filter)
        if chip_filter:
            chips = chip_filter
        else:
            filtered = filter_chips_by_note(all_chips_info_full, note_filter)
            chips = [c["id_tag"] for c in filtered]
    else:
        db = get_db()
        user = db.execute("SELECT * FROM web_users WHERE id=?", (session["user_id"],)).fetchone()
        steve_user = user["steve_user"] if user else None
        if not steve_user:
            flash("Deinem Konto ist noch kein Chip-Kommentar zugewiesen.", "warning")
            return redirect(url_for("dashboard"))
        chips = fetch_chips_for_note(steve_user)

    transactions = fetch_transactions(chips, date_from, date_to)

    total_energy = 0.0
    for tx in transactions:
        try:
            total_energy += float(tx.get("energie_kwh") or 0)
        except (ValueError, TypeError):
            pass

    total_min = 0.0
    for tx in transactions:
        try:
            total_min += float(tx.get("dauer_min") or 0)
        except (ValueError, TypeError):
            pass
    avg_kw = avg_power_kw(total_energy, total_min)
    all_chips_info = fetch_all_chips() if role == "buchhaltung" else []

    # Kein Export für den laufenden Monat
    today_ym     = date.today().strftime("%Y-%m")
    allow_export = (role == "buchhaltung") and (ym != today_ym)

    return render_template("history.html",
                           transactions=transactions,
                           period_label=period_label,
                           total_energy=round(total_energy, 3),
                           avg_kw=avg_kw,
                           role=role,
                           ym=ym,
                           all_chips_info=all_chips_info,
                           selected_chips=chip_filter,
                           note_filter=note_filter,
                           allow_export=allow_export,
                           username=session["username"])


@app.route("/export")
@role_required("buchhaltung", "admin")
def export():
    ym          = request.args.get("month", "")
    chip_filter = request.args.getlist("chips")
    note_filter = request.args.get("note_filter", "").strip()
    if not ym:
        flash("Bitte wähle einen Monat aus.", "warning")
        return redirect(url_for("dashboard"))

    date_from, date_to = month_range(ym)
    label = monat_label(datetime.strptime(ym, "%Y-%m"))

    # Alle bekannten Chips mit Notes laden (auch ohne Transaktionen im Zeitraum)
    all_chips_info = fetch_all_chips()
    if chip_filter:
        chips = chip_filter
        chip_notes_map = {c["id_tag"]: c["note"] for c in all_chips_info
                          if c["id_tag"] in chip_filter}
    else:
        filtered = filter_chips_by_note(all_chips_info, note_filter)
        chips = [c["id_tag"] for c in filtered]
        chip_notes_map = {c["id_tag"]: c["note"] for c in filtered}

    transactions = fetch_transactions(chips, date_from, date_to)
    xlsx_bytes = build_excel(transactions, label, date_from, date_to,
                             chip_notes_map=chip_notes_map)

    audit("EXPORT", f"month={ym} chips={len(chips)} rows={len(transactions)}")
    return send_file(
        io.BytesIO(xlsx_bytes),
        as_attachment=True,
        download_name=f"Ladehistorie_{ym}.xlsx",
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

# ─────────────────────────────────────────────
# Routen – Admin / Benutzerverwaltung
# ─────────────────────────────────────────────

@app.route("/admin/users")
@role_required("admin")
def admin_users():
    db = get_db()
    users = db.execute("SELECT * FROM web_users ORDER BY username").fetchall()
    return render_template("admin_users.html", users=users,
                           online_min=SESSION_ONLINE_MIN,
                           username=session["username"])


def sessions_overview() -> list:
    db = get_db()
    purge_expired_sessions(db)
    db.commit()
    online_since = _utc(minutes=SESSION_ONLINE_MIN)
    out = []
    for s in db.execute("SELECT s.*, u.role FROM web_sessions s "
                        "LEFT JOIN web_users u ON u.id = s.user_id "
                        "WHERE s.last_seen >= ? ORDER BY s.last_seen DESC",
                        (_utc(days=SESSION_KEEP_DAYS),)):
        out.append({
            "sid":        s["sid"],
            "username":   s["username"],
            "role":       s["role"] or "?",
            "ip":         s["ip"] or "",
            "client":     short_ua(s["user_agent"]),
            "created_at": local_dt(s["created_at"]),
            "last_seen":  local_dt(s["last_active"] or s["last_seen"]),
            "online":     s["last_seen"] >= online_since,
            "current":    s["sid"] == session.get("sid"),
        })
    return out


@app.route("/admin/api/sessions")
@role_required("admin")
def admin_api_sessions():
    return jsonify(sessions_overview())


@app.route("/admin/sessions/<sid>/end", methods=["POST"])
@role_required("admin")
def admin_session_end(sid):
    if sid == session.get("sid"):
        flash("Die eigene Sitzung beendest du über „Abmelden“.", "warning")
        return redirect(url_for("admin_users"))
    db  = get_db()
    row = db.execute("SELECT username FROM web_sessions WHERE sid=?", (sid,)).fetchone()
    db.execute("DELETE FROM web_sessions WHERE sid=?", (sid,))
    db.commit()
    audit("SESSION_END", f"target_name={row['username'] if row else '?'}")
    flash(f"Sitzung von {row['username'] if row else '?'} beendet.", "success")
    return redirect(url_for("admin_users"))


@app.route("/admin/users/new", methods=["GET", "POST"])
@role_required("admin")
def admin_user_new():
    all_notes = fetch_chip_notes()
    assigned  = fetch_assigned_notes()
    available = [n for n in all_notes if n not in assigned]

    if request.method == "POST":
        uname = request.form.get("username", "").strip()
        pw    = request.form.get("password", "").strip()
        role  = request.form.get("role", "user")
        steve = request.form.get("steve_user", "") or None

        force_pw = request.form.get("force_pw_change") == "on"
        pol_ok, pol_msg = check_password_policy(pw)
        if not uname or not pw:
            flash("Benutzername und Passwort sind Pflichtfelder.", "danger")
        elif role not in ROLES:
            flash("Ungültige Rolle.", "danger")
        elif not pol_ok:
            flash(pol_msg, "danger")
        else:
            db = get_db()
            try:
                now = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")
                # force_pw_change: created_at == password_changed_at → Login erzwingt Änderung
                # kein force: password_changed_at auf NULL setzen → kein Zwang
                pw_changed_at = now if force_pw else None
                db.execute(
                    "INSERT INTO web_users (username, password, role, steve_user, created_at, password_changed_at) VALUES (?,?,?,?,?,?)",
                    (uname, hash_password(pw), role, steve, now, pw_changed_at)
                )
                db.commit()
                audit("USER_CREATE", f"new_user={uname} role={role}")
                flash(f"Benutzer '{uname}' angelegt.", "success")
                return redirect(url_for("admin_users"))
            except sqlite3.IntegrityError:
                flash(f"Benutzername '{uname}' ist bereits vergeben.", "danger")

    return render_template("admin_user_form.html",
                           action="new",
                           available_steve_users=available,
                           roles=ROLES,
                           form={},
                           username=session["username"])


@app.route("/admin/users/<int:uid>/edit", methods=["GET", "POST"])
@role_required("admin")
def admin_user_edit(uid):
    db   = get_db()
    user = db.execute("SELECT * FROM web_users WHERE id=?", (uid,)).fetchone()
    if not user:
        abort(404)

    all_notes = fetch_chip_notes()
    assigned  = fetch_assigned_notes()
    # Aktuell zugewiesene Note bleibt auswählbar
    available = [n for n in all_notes if n not in assigned or n == user["steve_user"]]

    if request.method == "POST":
        uname = request.form.get("username", "").strip()
        pw    = request.form.get("password", "").strip()
        role  = request.form.get("role", "user")
        steve = request.form.get("steve_user", "") or None

        force_pw = request.form.get("force_pw_change") == "on"
        pw_ok, pw_msg = check_password_policy(pw) if pw else (True, "")
        if not uname:
            flash("Benutzername ist ein Pflichtfeld.", "danger")
        elif role not in ROLES:
            flash("Ungültige Rolle.", "danger")
        elif not pw_ok:
            flash(pw_msg, "danger")
        else:
            try:
                if pw:
                    now = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")
                    # Wenn force_pw_change: created_at auf now setzen, password_changed_at auch auf now
                    # → ca == pca → Zwang beim nächsten Login
                    # Wenn nicht: password_changed_at auf NULL → kein Zwang
                    if force_pw and role != "admin":
                        db.execute(
                            "UPDATE web_users SET username=?, password=?, role=?, steve_user=?, created_at=?, password_changed_at=? WHERE id=?",
                            (uname, hash_password(pw), role, steve, now, now, uid)
                        )
                    else:
                        db.execute(
                            "UPDATE web_users SET username=?, password=?, role=?, steve_user=?, password_changed_at=? WHERE id=?",
                            (uname, hash_password(pw), role, steve, None, uid)
                        )
                else:
                    # Kein neues Passwort — nur force_pw_change Flag anpassen
                    if force_pw and role != "admin":
                        # created_at auf jetzt, password_changed_at auch → Zwang
                        now = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")
                        db.execute(
                            "UPDATE web_users SET username=?, role=?, steve_user=?, created_at=?, password_changed_at=? WHERE id=?",
                            (uname, role, steve, now, now, uid)
                        )
                    else:
                        db.execute(
                            "UPDATE web_users SET username=?, role=?, steve_user=?, password_changed_at=? WHERE id=?",
                            (uname, role, steve, None, uid)
                        )
                db.commit()
                audit("USER_EDIT", f"target_uid={uid} new_name={uname} role={role}")
                flash(f"Benutzer '{uname}' aktualisiert.", "success")
                return redirect(url_for("admin_users"))
            except sqlite3.IntegrityError:
                flash(f"Benutzername '{uname}' ist bereits vergeben.", "danger")

    return render_template("admin_user_form.html",
                           action="edit",
                           uid=uid,
                           available_steve_users=available,
                           roles=ROLES,
                           form=dict(user),
                           username=session["username"])


@app.route("/admin/users/<int:uid>/delete", methods=["POST"])
@role_required("admin")
def admin_user_delete(uid):
    if uid == session["user_id"]:
        flash("Du kannst dich nicht selbst löschen.", "danger")
        return redirect(url_for("admin_users"))
    db = get_db()
    target = db.execute("SELECT username FROM web_users WHERE id=?", (uid,)).fetchone()
    db.execute("DELETE FROM web_users WHERE id=?", (uid,))
    db.commit()
    end_sessions_of_user(db, uid)
    audit("USER_DELETE", f"target_uid={uid} target_name={target['username'] if target else '?'}")
    flash("Benutzer gelöscht.", "success")
    return redirect(url_for("admin_users"))


@app.route("/admin/users/<int:uid>/reset-password", methods=["POST"])
@role_required("admin")
def admin_user_reset_pw(uid):
    new_pw = request.form.get("new_password", "").strip()
    if not new_pw:
        flash("Neues Passwort darf nicht leer sein.", "danger")
        return redirect(url_for("admin_users"))
    db = get_db()
    target = db.execute("SELECT username FROM web_users WHERE id=?", (uid,)).fetchone()
    db.execute("UPDATE web_users SET password=? WHERE id=?", (hash_password(new_pw), uid))
    db.commit()
    end_sessions_of_user(db, uid)
    audit("PASSWORD_RESET", f"target_uid={uid} target_name={target['username'] if target else '?'}")
    flash("Passwort wurde zurückgesetzt.", "success")
    return redirect(url_for("admin_users"))

# ─────────────────────────────────────────────
# Error Handler
# ─────────────────────────────────────────────

# ─────────────────────────────────────────────
# Admin: OCPP-Tags – nach dem Kommentar („Additional Note“) suchen, ID anzeigen
# ─────────────────────────────────────────────

@app.route("/admin/tags")
@role_required("admin")
def ocpp_tags():
    return render_template("ocpp_tags.html", tags=fetch_ocpp_tags(),
                           departments=list_departments(), api_ready=steve_api_configured(),
                           username=session["username"])


CURVE_POINTS = 400   # Diagramm: so viele Stützstellen höchstens je Ladevorgang


def fetch_tx_curve(tx_id: int):
    """
    Verlauf eines Ladevorgangs aus den SteVe-Messwerten: Leistung (kW) und geladene
    Energie (kWh) über die Zeit, auf höchstens CURVE_POINTS Stützstellen verdichtet.
    Rückgabe None, wenn es den Vorgang nicht gibt.
    """
    if STEVE_VERSION != "current":
        return None
    if has_evse_schema():
        t_conn, pk, col = "evse", "evse_pk", "evse_id"
    else:
        t_conn, pk, col = "connector", "connector_pk", "connector_id"
    head = run_mysql(f"""
        SELECT ts.id_tag, c.charge_box_id, c.{col}, ts.{pk},
               ts.start_timestamp, te.stop_timestamp, ts.start_value, te.stop_value,
               UNIX_TIMESTAMP(ts.start_timestamp),
               COALESCE(UNIX_TIMESTAMP(te.stop_timestamp), UNIX_TIMESTAMP()),
               te.stop_reason
        FROM transaction_start ts
        LEFT JOIN transaction_stop te ON te.transaction_pk = ts.transaction_pk
        LEFT JOIN {t_conn} c ON c.{pk} = ts.{pk}
        WHERE ts.transaction_pk = {int(tx_id)}
        ORDER BY te.event_timestamp DESC LIMIT 1;""")
    if not head or len(head[0]) < 11:
        return None
    h = head[0]
    running = _nn(h[5]) is None
    try:
        t0, t1 = float(h[8]), float(h[9])
        start_wh = float(h[6])
    except (TypeError, ValueError):
        return None
    duration = max(t1 - t0, 1)
    bucket = max(1, int(-(-duration // CURVE_POINTS)))        # Sekunden je Stützstelle
    conn_pk = h[3] if str(h[3]).isdigit() else "NULL"
    # Messwerte des Vorgangs; dazu Werte ohne transactionId vom selben Anschluss im Zeitraum
    rows = run_mysql(f"""
        SELECT FLOOR(UNIX_TIMESTAMP(mv.value_timestamp) / {bucket}) * {bucket} AS t,
               COALESCE(mv.measurand, ''), COALESCE(mv.phase, ''), COALESCE(mv.unit, ''),
               AVG(CAST(mv.value AS DECIMAL(20,4))), MAX(CAST(mv.value AS DECIMAL(20,4))),
               MAX(UNIX_TIMESTAMP(mv.value_timestamp))
        FROM connector_meter_value mv
        WHERE (mv.transaction_pk = {int(tx_id)}
               OR (mv.transaction_pk IS NULL AND mv.{pk} = {conn_pk}
                   AND mv.value_timestamp BETWEEN FROM_UNIXTIME({t0}) AND FROM_UNIXTIME({t1})))
          AND COALESCE(mv.measurand, '') IN ('', 'Energy.Active.Import.Register', 'Power.Active.Import')
          AND mv.value REGEXP '^-?[0-9]+([.][0-9]+)?$'
        GROUP BY t, COALESCE(mv.measurand, ''), COALESCE(mv.phase, ''), COALESCE(mv.unit, '')
        ORDER BY t;""")
    buckets = {}
    for r in rows:
        if len(r) < 7:
            continue
        is_energy = r[1] in ("", "Energy.Active.Import.Register")
        sample = _meter_sample(r[1], r[2], r[3], r[5] if is_energy else r[4])
        if not sample:
            continue
        (measurand, phase), v = sample
        b = buckets.setdefault(int(float(r[0])), {})
        if is_energy:
            if phase == "":
                b["wh"], b["wh_t"] = v, float(r[6])     # Zählerstand mit seinem echten Zeitpunkt
        elif phase == "":
            b["p_total"] = v
        else:
            b["p_phases"] = b.get("p_phases", 0.0) + v

    points, prev = [], None            # prev = (t, Wh) der letzten Stützstelle mit Zählerstand
    for t in sorted(buckets):
        b = buckets[t]
        power = b.get("p_total", b.get("p_phases"))
        wh = b.get("wh")
        if power is None and wh is not None and prev and b["wh_t"] > prev[0] and wh >= prev[1]:
            power = (wh - prev[1]) * 3600 / (b["wh_t"] - prev[0])   # aus dem Zählerstand berechnet
        if wh is not None:
            prev = (b["wh_t"], wh)
        points.append({
            "t": t * 1000,
            "kw":  round(power / 1000, 2) if power is not None else None,
            "kwh": round((wh - start_wh) / 1000, 3) if wh is not None and wh >= start_wh else None,
        })

    try:
        energy = round((float(h[7]) - start_wh) / 1000, 3)
    except (TypeError, ValueError):
        energy = next((p["kwh"] for p in reversed(points) if p["kwh"] is not None), None)
    kws = [p["kw"] for p in points if p["kw"] is not None]
    minutes = round(duration / 60, 1)
    return {
        "id": int(tx_id), "chip": h[0], "station": _nn(h[1]) or "", "anschluss": _nn(h[2]) or "",
        "start": local_dt(h[4]), "stop": None if running else local_dt(h[5]),
        "running": running, "dauer_min": minutes,
        "energy_kwh": energy,
        "avg_kw": avg_power_kw(energy, minutes) if not running else None,
        # wie in den Tabellen: höchster Einzelmesswert; sonst Maximum der Kurve
        "max_kw": fetch_peak_power([tx_id]).get(str(tx_id), max(kws) if kws else None),
        "stopgrund": _nn(h[10]) or "",
        "bucket_s": bucket,
        "points": points,
    }


@app.route("/api/tx/<int:tx_id>/curve")
@role_required("user", "userplus", "admin")
def api_tx_curve(tx_id):
    """
    Verlauf (Leistung/Energie) eines Ladevorgangs für das Diagramm.
    Admin: jeder Vorgang. Benutzer: nur Vorgänge mit eigenen Chips. Nicht für die Buchhaltung.
    """
    curve = fetch_tx_curve(tx_id)
    if curve is None or (session.get("role") != "admin" and curve["chip"] not in own_chips()):
        # fremde Vorgänge wie nicht vorhandene behandeln
        return jsonify(error="Ladevorgang nicht gefunden."), 404
    curve["name"] = {c["id_tag"]: c["note"] for c in fetch_all_chips()}.get(curve["chip"], "")
    return jsonify(curve)


@app.route("/admin/tags/<int:pk>")
@role_required("admin")
def ocpp_tag_history(pk):
    """Alle Ladevorgänge eines Tags, neueste zuerst."""
    tag = next((t for t in fetch_ocpp_tags() if t["pk"] == pk), None)
    if not tag:
        abort(404)
    try:
        txs = fetch_transactions([tag["id_tag"]], "2000-01-01 00:00:00", "2100-01-01 00:00:00")
    except ValueError:
        txs = []
        flash("Die ID dieses Tags enthält Sonderzeichen – Ladevorgänge können nicht geladen werden.", "warning")

    def _f(v):
        try:
            return float(v)
        except (TypeError, ValueError):
            return 0.0

    for tx in txs:
        tx["running"] = _nn(tx.get("stop_time")) is None
    done = [t for t in txs if not t["running"]]
    total_kwh = round(sum(_f(t["energie_kwh"]) for t in done), 3)
    return render_template("tag_history.html",
                           tag=tag, txs=list(reversed(txs)),
                           total_kwh=total_kwh,
                           avg_kw=avg_power_kw(total_kwh, sum(_f(t["dauer_min"]) for t in done)),
                           stations=sorted({t["station"] for t in txs if _nn(t["station"])}),
                           username=session["username"])


# ─────────────────────────────────────────────
# Admin: SteVe-Log ansehen (OCPP-Meldungen) und unbekannte Tags finden
# ─────────────────────────────────────────────

_CONTAINER_RE = re.compile(r"^[A-Za-z0-9][A-Za-z0-9_.-]*$")

# Logback-Zeile: "[INFO ] 2026-11-18 09:10:50,423 de.rwth…WebSocketLogger (qtp…) - <msg>"
# re.search, damit evtl. Docker-/Compose-Präfixe davor ignoriert werden.
_LOG_RE = re.compile(
    r"\[(?P<level>INFO|ERROR|WARN|DEBUG|TRACE)\s*\]\s+"
    r"(?P<ts>\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}),\d+\s+"
    r"(?P<logger>\S+)\s+\((?P<thread>[^)]*)\)\s+-\s+"
    r"(?P<msg>.*)$"
)
_CB_RE    = re.compile(r"chargeBoxId=([^,\]]+)")
_FRAME_RE = re.compile(r"(Received|Sending):\s*(\[.*\])\s*$")
# Klartext-Zeile von SteVe: "... idTag '043b…' is INVALID (not present in DB)."
_INVALID_RE = re.compile(r"idTag\s+'([^']+)'")
LOG_AUTH_ACTIONS = ("Authorize", "StartTransaction")


def steve_app_container() -> str:
    return STEVE_APP_CONTAINER


def _read_docker_logs(lines: int):
    """(ok, text, err) – holt die letzten N Zeilen des App-Containers über den Docker-Socket."""
    container = steve_app_container()
    if not _CONTAINER_RE.match(container or ""):
        return False, "", f"Ungültiger Container-Name: {container!r}"
    try:
        result = subprocess.run(
            ["docker", "logs", "--tail", str(int(lines)), container],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=25,
        )
    except subprocess.TimeoutExpired:
        return False, "", "Zeitüberschreitung beim Lesen des Logs."
    except Exception as e:                                   # docker nicht erreichbar o.ä.
        return False, "", str(e)[:300]
    if result.returncode != 0:
        return False, "", (result.stderr or "").strip()[:300]
    # docker trennt stdout/stderr – beides zusammen, später nach Zeit sortiert
    return True, (result.stdout or "") + (result.stderr or ""), ""


def parse_steve_log(text: str, known_tags: set):
    """
    Logtext → (events, unknown).
    events:  geparste Logback-Zeilen (neueste zuerst) für die Rohansicht.
    unknown: je unbekanntem idTag ein Eintrag (nicht in ocpp_tag) mit Anzahl/Zeit/Wallboxen.
    """
    events = []
    auth = []                     # aus WebSocketLogger-Frames (Received Authorize/StartTransaction)
    invalid = []                  # aus Klartext-Zeilen "idTag '…' is INVALID"
    status_by_msg = {}
    thread_cb = {}                # letzte bekannte Wallbox je Thread (für Zeilen ohne chargeBoxId)
    for raw in text.splitlines():
        m = _LOG_RE.search(raw)
        if not m:
            continue                                        # Fortsetzungs-/Fremdzeilen überspringen
        msg = m.group("msg")
        thread = m.group("thread")
        cbm = _CB_RE.search(msg)
        cb = cbm.group(1).strip() if cbm else ""
        if cb:
            thread_cb[thread] = cb
        events.append({
            "ts":     m.group("ts"),
            "level":  m.group("level"),
            "logger": m.group("logger").rsplit(".", 1)[-1],
            "cb":     cb,
            "msg":    msg,
        })
        fm = _FRAME_RE.search(msg)
        if fm:
            direction, arr_s = fm.group(1), fm.group(2)
            try:
                arr = json.loads(arr_s)
            except (ValueError, TypeError):
                arr = None
            if arr and direction == "Received" and len(arr) >= 4 and arr[0] == 2 and arr[2] in LOG_AUTH_ACTIONS:
                payload = arr[3] if isinstance(arr[3], dict) else {}
                id_tag = payload.get("idTag")
                if id_tag:
                    auth.append({"msgid": str(arr[1]), "ts": m.group("ts"), "cb": cb,
                                 "action": arr[2], "id_tag": str(id_tag), "thread": thread})
            elif arr and direction == "Sending" and len(arr) >= 3 and arr[0] == 3 and isinstance(arr[2], dict):
                status = (arr[2].get("idTagInfo") or {}).get("status")
                if status:
                    status_by_msg[str(arr[1])] = status
            continue
        # Kein Frame: Klartext-Ablehnung eines unbekannten Tags?
        if "INVALID" in msg.upper():
            im = _INVALID_RE.search(msg)
            if im:
                invalid.append({"ts": m.group("ts"), "id_tag": im.group(1).strip(), "thread": thread})

    # Versuche sammeln; Frame und zugehörige INVALID-Zeile sind dasselbe Ereignis
    attempts = []
    covered = set()
    for a in auth:
        a["status"] = status_by_msg.get(a["msgid"], "")
        attempts.append(a)
        covered.add((a["id_tag"], a["thread"], a["ts"][:19]))
    for iv in invalid:
        if (iv["id_tag"], iv["thread"], iv["ts"][:19]) in covered:
            continue                                        # schon über den Frame erfasst
        attempts.append({"ts": iv["ts"], "cb": thread_cb.get(iv["thread"], ""),
                         "action": "Authorize", "id_tag": iv["id_tag"], "status": "Invalid"})

    grouped = {}
    for a in attempts:
        if a["id_tag"].lower() in known_tags:
            continue                                         # schon in SteVe angelegt → kein unbekannter Tag
        g = grouped.setdefault(a["id_tag"], {
            "id_tag": a["id_tag"], "count": 0, "first": a["ts"], "last": a["ts"],
            "stations": set(), "actions": set(), "status": "",
        })
        g["count"] += 1
        g["last"] = max(g["last"], a["ts"])
        g["first"] = min(g["first"], a["ts"])
        if a["cb"]:
            g["stations"].add(a["cb"])
        g["actions"].add(a["action"])
        if a.get("status"):
            g["status"] = a["status"]

    unknown = []
    for g in grouped.values():
        unknown.append({
            "id_tag":   g["id_tag"],
            "count":    g["count"],
            "first":    local_dt(g["first"]),
            "last":     local_dt(g["last"]),
            "last_raw": g["last"],
            "stations": sorted(g["stations"]),
            "actions":  sorted(g["actions"]),
            "status":   g["status"],
        })
    unknown.sort(key=lambda u: u["last_raw"], reverse=True)
    events.reverse()                                         # neueste zuerst
    return events, unknown


@app.route("/admin/log")
@role_required("admin")
def steve_log_page():
    boxes = [r[0] for r in run_mysql("SELECT charge_box_id FROM charge_box ORDER BY charge_box_id;") if r]
    return render_template("log.html", wallboxes=boxes,
                           container=steve_app_container(),
                           departments=list_departments(), api_ready=steve_api_configured(),
                           username=session["username"])


@app.route("/api/log")
@role_required("admin")
def api_log():
    try:
        lines = int(request.args.get("lines", 500))
    except (TypeError, ValueError):
        lines = 500
    lines = max(50, min(lines, 5000))

    ok, text, err = _read_docker_logs(lines)
    if not ok:
        hint = ""
        if "No such container" in err or "no such container" in err:
            hint = (f" Der App-Container „{steve_app_container()}“ wurde nicht gefunden. "
                    "Bitte STEVE_APP_CONTAINER in der .env auf den Namen des SteVe-App-Containers setzen "
                    "(docker ps zeigt ihn).")
        return jsonify(ok=False, error=(err or "Log nicht lesbar.") + hint,
                       container=steve_app_container()), 200

    events, _ = parse_steve_log(text, set())
    seen = sorted({e["cb"] for e in events if e["cb"]})
    db_boxes = [r[0] for r in run_mysql("SELECT charge_box_id FROM charge_box ORDER BY charge_box_id;") if r]
    wallboxes = sorted(set(seen) | set(db_boxes))
    return jsonify(
        ok=True, container=steve_app_container(), lines=lines,
        generated_at=datetime.utcnow().replace(microsecond=0).isoformat() + "Z",
        wallboxes=wallboxes,
        events=events[:2500],       # Rohansicht begrenzen
        truncated=len(events) > 2500,
    )


# ─────────────────────────────────────────────
# Einstellungen: App-Settings, Abteilungen, SteVe-REST-API
# ─────────────────────────────────────────────

def _fernet() -> Fernet:
    """Symmetrischer Schlüssel aus dem SECRET_KEY (stabil über das Daten-Volume)."""
    key = base64.urlsafe_b64encode(hashlib.sha256(app.secret_key.encode() if isinstance(app.secret_key, str)
                                                  else app.secret_key).digest())
    return Fernet(key)


def enc_secret(plain: str) -> str:
    if not plain:
        return ""
    return _fernet().encrypt(plain.encode("utf-8")).decode("ascii")


def dec_secret(token: str) -> str:
    if not token:
        return ""
    try:
        return _fernet().decrypt(token.encode("ascii")).decode("utf-8")
    except (InvalidToken, ValueError):
        return ""                                   # SECRET_KEY geändert → neu eingeben


def get_setting(key: str, default: str = "") -> str:
    row = get_db().execute("SELECT value FROM app_settings WHERE key=?", (key,)).fetchone()
    return row["value"] if row and row["value"] is not None else default


def set_setting(key: str, value: str):
    db = get_db()
    db.execute("INSERT INTO app_settings (key, value) VALUES (?, ?) "
               "ON CONFLICT(key) DO UPDATE SET value=excluded.value", (key, value or ""))
    db.commit()


def list_departments() -> list:
    return [r["name"] for r in get_db().execute("SELECT name FROM departments ORDER BY name")]


# -- SteVe REST API ---------------------------------------------------

def steve_api_base() -> str:
    """Basis-URL der SteVe-API ohne abschließenden Slash; Default aus App-Container + Port."""
    base = get_setting("steve_api_base", "").strip()
    if not base:
        base = f"http://{steve_app_container()}:8180/steve"
    return base.rstrip("/")


def steve_api_creds() -> tuple:
    return get_setting("steve_api_user", ""), dec_secret(get_setting("steve_api_pass_enc", ""))


def steve_api_configured() -> bool:
    user, pw = steve_api_creds()
    return bool(user and pw)


def steve_api_request(method: str, path: str, payload=None, timeout: int = 15):
    """
    (ok, status, data, err) – ruft die SteVe-REST-API mit Basic Auth auf.
    data ist das geparste JSON (oder None), err eine kurze Fehlermeldung.
    """
    user, pw = steve_api_creds()
    if not (user and pw):
        return False, 0, None, "Keine API-Zugangsdaten hinterlegt (unter Einstellungen)."
    url = steve_api_base() + path
    try:
        r = requests.request(method, url, json=payload, auth=(user, pw),
                              timeout=timeout, headers={"Accept": "application/json"})
    except requests.exceptions.ConnectionError:
        return False, 0, None, f"SteVe unter {steve_api_base()} nicht erreichbar (Netzwerk/URL prüfen)."
    except requests.exceptions.Timeout:
        return False, 0, None, "Zeitüberschreitung bei der SteVe-API."
    except requests.exceptions.RequestException as e:
        return False, 0, None, str(e)[:200]
    try:
        data = r.json()
    except ValueError:
        data = None
    if r.status_code in (200, 201):
        return True, r.status_code, data, ""
    # Fehlermeldung aus der API ziehen
    msg = ""
    if isinstance(data, dict):
        msg = data.get("message") or data.get("error") or ""
        errs = data.get("fieldErrors") or data.get("errors")
        if errs and isinstance(errs, list):
            msg = (msg + " " + "; ".join(str(e.get("message", e) if isinstance(e, dict) else e) for e in errs)).strip()
    if r.status_code == 401:
        msg = msg or "Anmeldung an der SteVe-API fehlgeschlagen (Benutzer/Passwort)."
    return False, r.status_code, data, (msg or f"SteVe antwortete mit HTTP {r.status_code}.")[:300]


NOTE_MAX_LEN = 1000


def _normalize_note(raw: str) -> str:
    """Notiz wie in der Benutzer-Verknüpfung: Zeilen mit ' - ' verbunden."""
    return " - ".join(p.strip() for p in (raw or "").replace("\r", "\n").split("\n") if p.strip())


def update_ocpp_tag_api(pk: int, new_note: str, blocked):
    """Notiz (und optional Sperrung) eines Tags ändern; übrige Felder bleiben erhalten. (ok, err)."""
    ok, status, cur, err = steve_api_request("GET", f"/api/v1/ocppTags/{int(pk)}")
    if not ok or not isinstance(cur, dict):
        return False, err or "Tag in SteVe nicht gefunden."
    max_c = cur.get("maxActiveTransactionCount")
    if blocked is True:
        max_c = 0
    elif blocked is False:
        max_c = max_c if (max_c not in (None, 0)) else -1     # entsperren: unbegrenzt (SteVe-Konvention)
    body = {
        "idTag":                     cur.get("idTag"),
        "parentIdTag":               cur.get("parentIdTag"),
        "expiryDate":                cur.get("expiryDate"),
        "maxActiveTransactionCount": max_c,
        "note":                      new_note,
    }
    ok, status, data, err = steve_api_request("PUT", f"/api/v1/ocppTags/{int(pk)}", payload=body)
    if ok:
        audit("TAG_UPDATE_API", f"pk={pk} blocked={blocked}")
        return True, ""
    return False, err


def delete_ocpp_tag_api(pk: int):
    ok, status, data, err = steve_api_request("DELETE", f"/api/v1/ocppTags/{int(pk)}")
    if ok:
        audit("TAG_DELETE_API", f"pk={pk}")
        return True, ""
    if status == 422 and ("transaction" in err.lower() or "referen" in err.lower() or "constraint" in err.lower()):
        err = "Der Tag kann nicht gelöscht werden, weil noch Daten (z. B. Transaktionen) darauf verweisen."
    return False, err


def create_ocpp_tag_api(id_tag: str, note: str):
    """Tag über die SteVe-API anlegen. (ok, err)."""
    ok, status, data, err = steve_api_request(
        "POST", "/api/v1/ocppTags",
        payload={"idTag": id_tag, "note": note, "maxActiveTransactionCount": 1},
    )
    if ok:
        audit("TAG_CREATE_API", f"id_tag={id_tag}")
        return True, ""
    if status == 422 and ("exist" in err.lower() or "unique" in err.lower() or "duplicate" in err.lower()):
        err = f"Der Tag {id_tag} existiert in SteVe bereits."
    return False, err


# -- Routen -----------------------------------------------------------

@app.route("/admin/settings")
@role_required("admin")
def settings_page():
    return render_template("settings.html",
                           api_base=get_setting("steve_api_base", "") or f"http://{steve_app_container()}:8180/steve",
                           api_base_default=f"http://{steve_app_container()}:8180/steve",
                           api_user=get_setting("steve_api_user", ""),
                           api_pass_set=bool(get_setting("steve_api_pass_enc", "")),
                           departments=list_departments(),
                           username=session["username"])


@app.route("/api/settings/steve", methods=["POST"])
@role_required("admin")
def settings_steve_save():
    data = request.get_json(silent=True) or {}
    base = (data.get("base_url") or "").strip()
    user = (data.get("user") or "").strip()
    pw   = data.get("password")
    if base and not re.match(r"^https?://", base):
        return jsonify(ok=False, error="Die Basis-URL muss mit http:// oder https:// beginnen."), 400
    set_setting("steve_api_base", base)
    set_setting("steve_api_user", user)
    if pw:                                           # leer = vorhandenes Passwort behalten
        set_setting("steve_api_pass_enc", enc_secret(pw))
    audit("SETTINGS_STEVE_API", f"base={base} user={user} pw_changed={bool(pw)}")
    return jsonify(ok=True)


@app.route("/api/settings/steve/test", methods=["POST"])
@role_required("admin")
def settings_steve_test():
    # ungespeicherte Werte aus dem Formular testen (Passwort optional = gespeichertes nehmen)
    data = request.get_json(silent=True) or {}
    base = (data.get("base_url") or "").strip()
    user = (data.get("user") or "").strip()
    pw   = data.get("password")
    saved_user, saved_pw = steve_api_creds()
    t_user = user or saved_user
    t_pw   = pw if pw else saved_pw
    if not (t_user and t_pw):
        return jsonify(ok=False, error="Bitte Benutzer und Passwort angeben."), 200
    t_base = (base or steve_api_base()).rstrip("/")
    try:
        r = requests.get(t_base + "/api/v1/ocppTags", params={"ocppTagPk": 0},
                         auth=(t_user, t_pw), timeout=12, headers={"Accept": "application/json"})
    except requests.exceptions.ConnectionError:
        return jsonify(ok=False, error=f"{t_base} nicht erreichbar – Netzwerk/URL prüfen."), 200
    except requests.exceptions.RequestException as e:
        return jsonify(ok=False, error=str(e)[:200]), 200
    if r.status_code == 200:
        return jsonify(ok=True, message="Verbindung erfolgreich – API erreichbar und Anmeldung gültig.")
    if r.status_code == 401:
        detail = ""
        try:
            j = r.json()
            detail = j.get("message") or j.get("error") or ""
        except ValueError:
            detail = (r.text or "")[:200]
        hint = ""
        dl = detail.lower()
        if "invalid password" in dl:
            hint = " → Passwort stimmt nicht (API-Passwort prüfen)."
        elif "disabled" in dl or "does not exist" in dl or "api access" in dl:
            hint = " → Benutzer unbekannt/deaktiviert oder api_password nicht gesetzt (SteVe-App neu starten nicht vergessen)."
        return jsonify(ok=False, error=("Erreichbar, aber Anmeldung abgelehnt. SteVe meldet: "
                                        + (detail or "(keine Meldung)") + hint))
    return jsonify(ok=False, error=f"Antwort HTTP {r.status_code} von {t_base}: {(r.text or '')[:200]}")


@app.route("/api/settings/departments", methods=["GET", "POST", "DELETE"])
@role_required("admin")
def settings_departments():
    db = get_db()
    if request.method == "POST":
        name = ((request.get_json(silent=True) or {}).get("name") or "").strip()
        if not name:
            return jsonify(ok=False, error="Bitte einen Namen angeben."), 400
        if len(name) > 100:
            return jsonify(ok=False, error="Der Name ist zu lang."), 400
        try:
            db.execute("INSERT INTO departments (name) VALUES (?)", (name,))
            db.commit()
        except sqlite3.IntegrityError:
            return jsonify(ok=False, error="Diese Abteilung gibt es schon."), 400
        audit("DEPARTMENT_ADD", f"name={name}")
    elif request.method == "DELETE":
        name = ((request.get_json(silent=True) or {}).get("name") or "").strip()
        db.execute("DELETE FROM departments WHERE name=?", (name,))
        db.commit()
        audit("DEPARTMENT_DEL", f"name={name}")
    return jsonify(ok=True, departments=list_departments())


# ─────────────────────────────────────────────
# Admin: Tag anlegen (Option 1 Auto / Option 2 Mitarbeiter) über die SteVe-API
# ─────────────────────────────────────────────

_USERNAME_RE = re.compile(r"^[A-Za-z0-9._-]{3,64}$")


@app.route("/api/tags/create", methods=["POST"])
@role_required("admin")
def api_tag_create():
    if not steve_api_configured():
        return jsonify(ok=False, error="Die SteVe-API ist noch nicht eingerichtet. "
                       "Bitte unter Einstellungen die Zugangsdaten hinterlegen und testen."), 400

    data   = request.get_json(silent=True) or {}
    option = data.get("option")
    id_tag = (data.get("id_tag") or "").strip()
    if not id_tag:
        return jsonify(ok=False, error="Die Tag-ID fehlt."), 400
    if len(id_tag) > 255:
        return jsonify(ok=False, error="Die Tag-ID ist zu lang."), 400

    # ── Option 1: Städtisches Auto ────────────────────────────
    if option == "vehicle":
        chip  = (data.get("chip_number") or "").strip()
        dept  = (data.get("department") or "").strip()
        plate = (data.get("plate") or "").strip()
        if not re.fullmatch(r"\d{4}", chip):
            return jsonify(ok=False, error="Die ChipNummer muss aus genau 4 Ziffern bestehen."), 400
        if dept not in list_departments():
            return jsonify(ok=False, error="Bitte eine gültige Abteilung wählen."), 400
        if not plate:
            return jsonify(ok=False, error="Bitte ein Kennzeichen angeben."), 400
        note = f"{chip}\n{dept}\n{plate}"
        ok, err = create_ocpp_tag_api(id_tag, note)
        if not ok:
            return jsonify(ok=False, error=err), 400
        return jsonify(ok=True, message=f"Tag {id_tag} angelegt (Fahrzeug, {dept}).")

    # ── Option 2: Mitarbeiter (+ Benutzer anlegen) ────────────
    if option == "employee":
        name  = (data.get("full_name") or "").strip()
        uname = (data.get("username") or "").strip()
        pw    = (data.get("password") or "")
        if not name:
            return jsonify(ok=False, error="Bitte Vor- und Nachname angeben."), 400
        if not _USERNAME_RE.fullmatch(uname):
            return jsonify(ok=False, error="Benutzername: 3–64 Zeichen, nur Buchstaben, Ziffern, . _ -"), 400
        pol_ok, pol_msg = check_password_policy(pw)
        if not pol_ok:
            return jsonify(ok=False, error=pol_msg), 400
        db = get_db()
        if db.execute("SELECT 1 FROM web_users WHERE username=?", (uname,)).fetchone():
            return jsonify(ok=False, error=f"Benutzername „{uname}“ ist bereits vergeben."), 400

        note = f"Mitarbeiter - {name}"
        ok, err = create_ocpp_tag_api(id_tag, note)
        if not ok:
            return jsonify(ok=False, error=err), 400

        # Tag ist angelegt – jetzt den verknüpften Benutzer anlegen (Rolle user, muss PW ändern)
        try:
            now = datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")
            db.execute(
                "INSERT INTO web_users (username, password, role, steve_user, created_at, password_changed_at) "
                "VALUES (?,?,?,?,?,?)",
                (uname, hash_password(pw), "user", note, now, now),   # created==changed → Zwang zur Änderung
            )
            db.commit()
            audit("USER_CREATE", f"new_user={uname} role=user via=tag")
        except sqlite3.IntegrityError:
            return jsonify(ok=True, warning=True,
                           message=f"Tag {id_tag} wurde angelegt, aber der Benutzer „{uname}“ "
                                   "konnte nicht angelegt werden (bereits vergeben). Bitte den Benutzer "
                                   "manuell in der Benutzerverwaltung ergänzen.")
        return jsonify(ok=True, message=f"Tag {id_tag} angelegt und Benutzer „{uname}“ verknüpft "
                                        "(muss das Passwort beim ersten Login ändern).")

    return jsonify(ok=False, error="Unbekannte Option."), 400


@app.route("/api/tags/<int:pk>/update", methods=["POST"])
@role_required("admin")
def api_tag_update(pk):
    if not steve_api_configured():
        return jsonify(ok=False, error="Die SteVe-API ist nicht eingerichtet (Einstellungen)."), 400
    data = request.get_json(silent=True) or {}
    note = (data.get("note") or "").replace("\r\n", "\n").replace("\r", "\n").strip()
    blocked = bool(data.get("blocked")) if "blocked" in data else None
    if len(note) > NOTE_MAX_LEN:
        return jsonify(ok=False, error=f"Der Kommentar darf höchstens {NOTE_MAX_LEN} Zeichen lang sein."), 400
    if any(ord(c) < 32 and c not in "\n\t" for c in note):
        return jsonify(ok=False, error="Der Kommentar enthält unzulässige Steuerzeichen."), 400

    tag = next((t for t in fetch_ocpp_tags() if t["pk"] == pk), None)
    if not tag:
        return jsonify(ok=False, error="Tag nicht gefunden – bitte Seite neu laden."), 404
    old_key, new_key = _normalize_note(tag["note"]), _normalize_note(note)

    ok, err = update_ocpp_tag_api(pk, note, blocked)
    if not ok:
        return jsonify(ok=False, error=err), 400

    # Verknüpfte Benutzerkonten hängen an der Notiz – bei Änderung mitführen
    moved = []
    if old_key and new_key and old_key != new_key:
        db = get_db()
        moved = [u["username"] for u in
                 db.execute("SELECT username FROM web_users WHERE steve_user = ?", (old_key,))]
        if moved:
            db.execute("UPDATE web_users SET steve_user = ? WHERE steve_user = ?", (new_key, old_key))
            db.commit()
            audit("TAG_USERS_MOVED", f"users={','.join(moved)}")
    msg = f"Tag {tag['id_tag']} aktualisiert."
    if moved:
        msg += f" Konto {', '.join(moved)} auf die neue Notiz umgestellt."
    return jsonify(ok=True, message=msg, moved=moved, tags=fetch_ocpp_tags())


@app.route("/api/tags/<int:pk>/delete", methods=["POST"])
@role_required("admin")
def api_tag_delete(pk):
    if not steve_api_configured():
        return jsonify(ok=False, error="Die SteVe-API ist nicht eingerichtet (Einstellungen)."), 400
    tag = next((t for t in fetch_ocpp_tags() if t["pk"] == pk), None)
    if not tag:
        return jsonify(ok=False, error="Tag nicht gefunden – bitte Seite neu laden."), 404

    ok, err = delete_ocpp_tag_api(pk)
    if not ok:
        return jsonify(ok=False, error=err), 400

    msg = f"Tag {tag['id_tag']} gelöscht."
    key = _normalize_note(tag["note"])
    if key:
        linked = [u["username"] for u in
                  get_db().execute("SELECT username FROM web_users WHERE steve_user = ?", (key,))]
        if linked and not fetch_chips_for_note(key):
            msg += f" Hinweis: Konto {', '.join(linked)} hat jetzt keinen Chip mehr."
    return jsonify(ok=True, message=msg, tags=fetch_ocpp_tags())


# ─────────────────────────────────────────────
# Rechnungen: Buchhaltung/Admin laden hoch, Mitarbeiter sehen die eigenen
# ─────────────────────────────────────────────

_INVOICE_MAGIC = [
    (b"%PDF",                    "application/pdf", "pdf"),
    (b"\x89PNG\r\n\x1a\n",       "image/png",       "png"),
    (b"\xff\xd8\xff",            "image/jpeg",      "jpg"),
    (b"GIF87a",                  "image/gif",       "gif"),
    (b"GIF89a",                  "image/gif",       "gif"),
]


def _sniff_invoice(head: bytes):
    """(mimetype, ext) anhand der Dateisignatur, oder (None, None)."""
    for sig, mime, ext in _INVOICE_MAGIC:
        if head.startswith(sig):
            return mime, ext
    if head[:4] == b"RIFF" and head[8:12] == b"WEBP":
        return "image/webp", "webp"
    return None, None


def list_employees():
    """Mitarbeiter-Konten (Rollen user/userplus) für die Zuordnung."""
    return get_db().execute(
        "SELECT id, username, steve_user FROM web_users "
        "WHERE role IN ('user', 'userplus') ORDER BY COALESCE(steve_user, username) COLLATE NOCASE"
    ).fetchall()


def _invoice_label(row) -> str:
    return (row["steve_user"] or row["username"]) if row else ""


@app.route("/rechnungen")
@role_required("buchhaltung", "admin")
def invoices_page():
    db = get_db()
    employees = list_employees()
    sel = request.args.get("user_id", "")
    sql = ("SELECT i.*, u.username, u.steve_user FROM invoices i "
           "JOIN web_users u ON u.id = i.user_id")
    params = ()
    if sel.isdigit():
        sql += " WHERE i.user_id = ?"
        params = (int(sel),)
    sql += " ORDER BY i.period DESC, i.uploaded_at DESC"
    rows = db.execute(sql, params).fetchall()

    # Vormonat vorbelegen; je Mitarbeiter die Monate, für die schon eine Rechnung da ist
    t = date.today()
    pm_y, pm_m = (t.year, t.month - 1) if t.month > 1 else (t.year - 1, 12)
    default_period = f"{pm_y}-{pm_m:02d}"
    taken = {}
    for r in db.execute("SELECT user_id, period FROM invoices WHERE period IS NOT NULL"):
        taken.setdefault(str(r["user_id"]), []).append(r["period"])
    emp_list = [{"id": e["id"], "label": (e["steve_user"] or e["username"])
                 + (f" ({e['username']})" if e["steve_user"] else "")} for e in employees]
    return render_template("rechnungen.html", invoices=rows, employees=employees,
                           selected=sel, username=session["username"],
                           default_period=default_period,
                           emp_json=emp_list, taken_json=taken)


@app.route("/rechnungen/upload", methods=["POST"])
@role_required("buchhaltung", "admin")
def invoice_upload():
    db = get_db()
    user_id = (request.form.get("user_id") or "").strip()
    period  = (request.form.get("period") or "").strip()
    number  = (request.form.get("invoice_number") or "").strip()[:64]
    file    = request.files.get("file")

    emp = db.execute("SELECT id FROM web_users WHERE id = ? AND role IN ('user','userplus')",
                     (user_id,)).fetchone() if user_id.isdigit() else None
    if not emp:
        flash("Bitte einen gültigen Mitarbeiter auswählen.", "danger")
        return redirect(url_for("invoices_page"))
    if not re.fullmatch(r"\d{4}-\d{2}", period):
        flash("Bitte einen gültigen Monat (Zeitraum) wählen.", "danger")
        return redirect(url_for("invoices_page"))
    if not file or not file.filename:
        flash("Bitte eine Datei auswählen.", "danger")
        return redirect(url_for("invoices_page"))

    head = file.stream.read(64)
    file.stream.seek(0, os.SEEK_END)
    size = file.stream.tell()
    file.stream.seek(0)
    mime, ext = _sniff_invoice(head)
    if not mime:
        flash("Nur PDF- oder Bilddateien (PNG, JPG, GIF, WebP) sind erlaubt.", "danger")
        return redirect(url_for("invoices_page"))
    if size == 0:
        flash("Die Datei ist leer.", "danger")
        return redirect(url_for("invoices_page"))
    if size > INVOICE_MAX_BYTES:
        flash(f"Die Datei ist zu groß (max. {INVOICE_MAX_BYTES // (1024*1024)} MB).", "danger")
        return redirect(url_for("invoices_page"))

    if db.execute("SELECT 1 FROM invoices WHERE user_id = ? AND period = ?",
                  (int(user_id), period)).fetchone():
        flash("Für diesen Mitarbeiter gibt es für diesen Monat bereits eine Rechnung. "
              "Zum Ersetzen zuerst die vorhandene löschen.", "danger")
        return redirect(url_for("invoices_page", user_id=user_id))

    stored = secrets.token_hex(16) + "." + ext
    orig = secure_filename(file.filename) or ("rechnung." + ext)
    if not orig.lower().endswith("." + ext):
        orig = orig.rsplit(".", 1)[0] + "." + ext
    file.save(os.path.join(INVOICE_DIR, stored))
    db.execute(
        "INSERT INTO invoices (user_id, period, invoice_number, orig_name, stored_name, "
        "content_type, size, uploaded_by, uploaded_at) VALUES (?,?,?,?,?,?,?,?,?)",
        (int(user_id), period, number, orig, stored, mime, size, session["username"],
         datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")),
    )
    db.commit()
    audit("INVOICE_UPLOAD", f"user_id={user_id} period={period} number={number!r} file={orig}")
    flash("Rechnung hochgeladen.", "success")
    return redirect(url_for("invoices_page", user_id=user_id))


@app.route("/rechnungen/<int:iid>/delete", methods=["POST"])
@role_required("buchhaltung", "admin")
def invoice_delete(iid):
    db = get_db()
    inv = db.execute("SELECT * FROM invoices WHERE id = ?", (iid,)).fetchone()
    if inv:
        try:
            os.remove(os.path.join(INVOICE_DIR, inv["stored_name"]))
        except OSError:
            pass
        db.execute("DELETE FROM invoices WHERE id = ?", (iid,))
        db.commit()
        audit("INVOICE_DELETE", f"id={iid} user_id={inv['user_id']}")
        flash("Rechnung gelöscht.", "success")
    return redirect(request.referrer or url_for("invoices_page"))


@app.route("/meine-rechnungen")
@role_required("user", "userplus")
def my_invoices():
    rows = get_db().execute(
        "SELECT * FROM invoices WHERE user_id = ? ORDER BY period DESC, uploaded_at DESC",
        (session["user_id"],)).fetchall()
    return render_template("meine_rechnungen.html", invoices=rows, username=session["username"])


@app.route("/rechnungen/<int:iid>/download")
@role_required("user", "userplus", "buchhaltung", "admin")
def invoice_download(iid):
    inv = get_db().execute("SELECT * FROM invoices WHERE id = ?", (iid,)).fetchone()
    if not inv:
        abort(404)
    if session.get("role") not in ("buchhaltung", "admin") and inv["user_id"] != session.get("user_id"):
        abort(404)                                   # fremde Rechnung: wie nicht vorhanden behandeln
    path = os.path.join(INVOICE_DIR, inv["stored_name"])
    if not os.path.isfile(path):
        abort(404)
    return send_file(path, mimetype=inv["content_type"] or "application/octet-stream",
                     as_attachment=True, download_name=inv["orig_name"])


@app.errorhandler(413)
def _too_large(e):
    if request.path.startswith("/rechnungen"):
        flash(f"Die Datei ist zu groß (max. {INVOICE_MAX_BYTES // (1024*1024)} MB).", "danger")
        return redirect(url_for("invoices_page"))
    return "Request Entity Too Large", 413


@app.route("/favicon.ico")
def favicon():
    return "", 204


@app.errorhandler(403)
def forbidden(e):
    return render_template("error.html", code=403, msg="Zugriff verweigert."), 403

@app.errorhandler(404)
def not_found(e):
    return render_template("error.html", code=404, msg="Seite nicht gefunden."), 404

# ─────────────────────────────────────────────
# Start
# ─────────────────────────────────────────────

if __name__ == "__main__":
    init_db()
    app.run(host="0.0.0.0", port=5000, debug=False)
