#!/usr/bin/env python3
"""
Sistema sencillo de pedidos de almuerzos para empresas.
No requiere librerías externas: usa solo Python + SQLite.
"""
from __future__ import annotations

from datetime import datetime, date

import csv
from collections import Counter
import hashlib
import hmac
import html
import io
import json
import os
import re
import secrets
import sqlite3
import sys
import threading
import time
import unicodedata
from datetime import date, datetime
from zoneinfo import ZoneInfo
from http import cookies
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, urlencode, urlparse
from email.parser import BytesParser
from email.policy import default as email_default_policy
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = Path(os.environ.get("DATA_DIR", str(BASE_DIR / "datos"))).expanduser().resolve()
DB_PATH = DATA_DIR / "pedidos.db"
CONFIG_PATH = BASE_DIR / "config.json"
HOST = "0.0.0.0"
try:
    PORT = int(os.environ.get("PORT", "8080"))
except ValueError:
    PORT = 8080

DATA_DIR.mkdir(exist_ok=True)

DEFAULT_CONFIG = {
    "restaurant_name": "Urpicha Restaurante",
    "admin_username": "Jorge",
    "admin_password": "1978",
    "secret_key": secrets.token_hex(32),
    "order_deadline": "11:30",
}

# Empresas que siempre deben existir en el sistema.
# El token privado se genera solo la primera vez y se conserva en la base de datos.
DEFAULT_COMPANIES = [
    ("Liderman", "liderman"),
    ("Aeropuerto", "aeropuerto"),
    ("Talma", "talma"),
    ("Policía", "policia"),
]


def load_config() -> dict:
    if not CONFIG_PATH.exists():
        CONFIG_PATH.write_text(json.dumps(DEFAULT_CONFIG, indent=2, ensure_ascii=False), encoding="utf-8")
    try:
        cfg = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
    except (json.JSONDecodeError, OSError):
        cfg = DEFAULT_CONFIG.copy()
    changed = False
    for key, value in DEFAULT_CONFIG.items():
        if key not in cfg:
            cfg[key] = value
            changed = True
    if changed:
        CONFIG_PATH.write_text(json.dumps(cfg, indent=2, ensure_ascii=False), encoding="utf-8")

    # En producción, las variables de entorno tienen prioridad sobre config.json.
    env_overrides = {
        "restaurant_name": "RESTAURANT_NAME",
        "secret_key": "SECRET_KEY",
        "order_deadline": "ORDER_DEADLINE",
    }
    for config_key, env_key in env_overrides.items():
        env_value = os.environ.get(env_key)
        if env_value:
            cfg[config_key] = env_value
    return cfg


CONFIG = load_config()

TALMA_ROSTER_PATH = BASE_DIR / "talma_personas.xlsx"

def load_talma_roster() -> dict:
    """Carga exclusivamente la base oficial de personas TALMA desde talma_personas.xlsx."""
    roster = {}
    try:
        workbook = load_workbook(TALMA_ROSTER_PATH, read_only=True, data_only=True)
        sheet = workbook.active
        rows = sheet.iter_rows(values_only=True)
        headers = [str(v or "").strip().upper() for v in next(rows)]
        dni_idx = headers.index("DNI")
        name_idx = headers.index("NOMBRE_APELLIDOS")
        area_idx = headers.index("AREA")
        email_idx = headers.index("EMAIL")
        for row in rows:
            if not row:
                continue
            raw_dni = row[dni_idx]
            dni = str(raw_dni).strip() if raw_dni is not None else ""
            if dni.endswith(".0"):
                dni = dni[:-2]
            name = str(row[name_idx] or "").strip()
            area = str(row[area_idx] or "").strip()
            email = str(row[email_idx] or "").strip().lower()
            if dni and email:
                roster[f"{email}|{dni}"] = {
                    "email": email, "dni": dni, "nombre": name, "area": area
                }
        workbook.close()
    except Exception as error:
        print(f"[TALMA] No se pudo leer la base Excel de personas: {error}", file=sys.stderr)
    return roster

TALMA_ROSTER = load_talma_roster()



def db() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, timeout=15)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def hash_talma_password(password: str, salt_hex: str | None = None) -> tuple[str, str]:
    salt = bytes.fromhex(salt_hex) if salt_hex else os.urandom(16)
    digest = hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, 180_000)
    return digest.hex(), salt.hex()


def verify_talma_password(password: str, password_hash: str, password_salt: str) -> bool:
    try:
        digest, _ = hash_talma_password(password, password_salt)
        return hmac.compare_digest(digest, password_hash)
    except Exception:
        return False


def police_username(full_name: str) -> str:
    """Return the first surname as a simple, accent-insensitive login name."""
    first = str(full_name or "").strip().split(maxsplit=1)[0] if str(full_name or "").strip() else ""
    return normalize_key(first).replace(" ", "")


def employee_from_session(value: str | None):
    if not value:
        return None
    try:
        uid, expires, signature = value.split(":")
        payload = f"{uid}:{expires}"
        expected = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
        if int(expires) < time.time() or not hmac.compare_digest(signature, expected):
            return None
        with db() as conn:
            return conn.execute("SELECT * FROM restaurant_employees WHERE id=? AND active=1", (uid,)).fetchone()
    except (ValueError, TypeError):
        return None


def valid_employee_session(value: str | None) -> bool:
    return employee_from_session(value) is not None


def employee_has_permission(value: str | None, permission: str) -> bool:
    employee = employee_from_session(value)
    if not employee:
        return False
    try:
        return permission in json.loads(employee["permissions"])
    except (TypeError, ValueError):
        return False


def valid_police_session(value: str | None) -> bool:
    if not value:
        return False
    try:
        uid, expires, signature = value.split(":")
        payload = f"policia:{uid}:{expires}"
        expected = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
        if int(expires) < time.time() or not hmac.compare_digest(signature, expected):
            return False
        with db() as conn:
            return conn.execute("SELECT 1 FROM police_people WHERE id=? AND active=1", (uid,)).fetchone() is not None
    except (ValueError, TypeError):
        return False


def police_person_for_credentials(identity: str, password: str):
    """Find an active police account by first surname or full name and verify its password."""
    normalized = normalize_key(identity)
    if not normalized:
        return None
    with db() as conn:
        people = conn.execute("SELECT * FROM police_people WHERE active=1 ORDER BY id").fetchall()
    candidates = []
    for person in people:
        identifiers = {
            normalize_key(person["username"]),
            normalize_key(person["surnames"]),
            normalize_key(person["full_name"]),
            normalize_key(f'{person["given_names"]} {person["surnames"]}'),
        }
        if normalized not in identifiers:
            continue
        candidates.append(person)
    if len(candidates) > 1:
        full_name_matches = [
            person for person in candidates
            if normalized in {
                normalize_key(person["full_name"]),
                normalize_key(f'{person["given_names"]} {person["surnames"]}'),
            }
        ]
        if not full_name_matches:
            return None
        candidates = full_name_matches
    for person in candidates:
        try:
            digest = hashlib.pbkdf2_hmac(
                "sha256", password.encode("utf-8"), bytes.fromhex(person["password_salt"]), 180_000
            ).hex()
        except (ValueError, TypeError):
            continue
        if hmac.compare_digest(digest, person["password_hash"]):
            return person
    return None


def police_orders_session_value(person_id: int) -> str:
    expires = str(int(time.time()) + 12 * 3600)
    payload = f"police_orders:{person_id}:{expires}"
    signature = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
    return f"{person_id}:{expires}:{signature}"


def police_orders_person_from_session(value: str | None):
    if not value:
        return None
    try:
        person_id, expires, signature = value.split(":")
        if int(expires) < time.time():
            return None
        payload = f"police_orders:{person_id}:{expires}"
        expected = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(signature, expected):
            return None
        with db() as conn:
            return conn.execute(
                "SELECT * FROM police_people WHERE id=? AND active=1", (person_id,)
            ).fetchone()
    except (ValueError, TypeError):
        return None


def preserve_legacy_manual_users_table(conn: sqlite3.Connection) -> None:
    """Keep pre-DNI manual-user rows instead of dropping the legacy table."""
    exists = conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name='talma_manual_users'"
    ).fetchone()
    if not exists:
        return
    columns = {row["name"] for row in conn.execute("PRAGMA table_info(talma_manual_users)")}
    if "dni" in columns:
        return

    legacy_name = "talma_manual_users_legacy"
    suffix = 2
    while conn.execute(
        "SELECT 1 FROM sqlite_master WHERE type='table' AND name=?", (legacy_name,)
    ).fetchone():
        legacy_name = f"talma_manual_users_legacy_{suffix}"
        suffix += 1
    conn.execute(f'ALTER TABLE talma_manual_users RENAME TO "{legacy_name}"')


def get_talma_manual_user(email: str, dni: str, include_inactive: bool = False):
    email = email.strip().lower()
    dni = dni.strip()
    if not email or not dni:
        return None

    with db() as conn:
        # Make login independent from whether the admin page was opened first,
        # while retaining any legacy rows for manual migration.
        preserve_legacy_manual_users_table(conn)

        conn.execute("""
            CREATE TABLE IF NOT EXISTS talma_manual_users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                dni TEXT NOT NULL UNIQUE,
                employee_name TEXT NOT NULL,
                area TEXT NOT NULL,
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            )
        """)

        query = "SELECT * FROM talma_manual_users WHERE lower(email)=? AND dni=?"
        params = (email, dni)
        if not include_inactive:
            query += " AND active=1"
        return conn.execute(query, params).fetchone()

def init_db() -> None:
    with db() as conn:
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS companies (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                slug TEXT NOT NULL UNIQUE,
                token TEXT NOT NULL UNIQUE,
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS menu_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                menu_date TEXT NOT NULL,
                category TEXT NOT NULL CHECK(category IN ('entrada','fondo')),
                name TEXT NOT NULL,
                active INTEGER NOT NULL DEFAULT 1,
                UNIQUE(menu_date, category, name)
            );

            CREATE TABLE IF NOT EXISTS orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                company_id INTEGER NOT NULL,
                order_date TEXT NOT NULL,
                employee_name TEXT NOT NULL,
                employee_key TEXT NOT NULL,
                dni TEXT NOT NULL DEFAULT '',
                phone TEXT NOT NULL DEFAULT '',
                area TEXT NOT NULL DEFAULT '',
                entry_item TEXT NOT NULL,
                main_item TEXT NOT NULL,
                notes TEXT NOT NULL DEFAULT '',
                delivery_type TEXT NOT NULL DEFAULT 'Empresa',
                created_at TEXT NOT NULL,
                FOREIGN KEY(company_id) REFERENCES companies(id) ON DELETE CASCADE,
                UNIQUE(company_id, order_date, employee_key)
            );
            CREATE TABLE IF NOT EXISTS restaurant_employees (
                id INTEGER PRIMARY KEY AUTOINCREMENT, username TEXT NOT NULL UNIQUE,
                display_name TEXT NOT NULL, password_hash TEXT NOT NULL, password_salt TEXT NOT NULL,
                role TEXT NOT NULL CHECK(role IN ('mesero','caja','cocina')),
                permissions TEXT NOT NULL DEFAULT '[]', active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS police_people (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                full_name TEXT NOT NULL,
                surnames TEXT NOT NULL DEFAULT '',
                given_names TEXT NOT NULL DEFAULT '',
                username TEXT NOT NULL,
                password_hash TEXT NOT NULL,
                password_salt TEXT NOT NULL,
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS restaurant_app_settings (
                setting_key TEXT PRIMARY KEY, setting_value TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS restaurant_tables (
                id INTEGER PRIMARY KEY AUTOINCREMENT, table_number TEXT NOT NULL UNIQUE,
                active INTEGER NOT NULL DEFAULT 1
            );
            CREATE TABLE IF NOT EXISTS restaurant_orders (
                id INTEGER PRIMARY KEY AUTOINCREMENT, table_number TEXT NOT NULL,
                order_date TEXT NOT NULL, status TEXT NOT NULL DEFAULT 'abierta',
                created_at TEXT NOT NULL, created_by TEXT NOT NULL,
                takeaway INTEGER NOT NULL DEFAULT 0, paid INTEGER NOT NULL DEFAULT 0
            );
            CREATE TABLE IF NOT EXISTS restaurant_audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                event_at TEXT NOT NULL,
                actor TEXT NOT NULL,
                action TEXT NOT NULL,
                details TEXT NOT NULL,
                event_date TEXT NOT NULL
            );
            CREATE TRIGGER IF NOT EXISTS restaurant_audit_no_update
            BEFORE UPDATE ON restaurant_audit_log
            BEGIN SELECT RAISE(ABORT, 'El registro es de solo lectura'); END;
            CREATE TRIGGER IF NOT EXISTS restaurant_audit_no_delete
            BEFORE DELETE ON restaurant_audit_log
            BEGIN SELECT RAISE(ABORT, 'El registro es de solo lectura'); END;
            CREATE TABLE IF NOT EXISTS restaurant_extras (
                id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE,
                price REAL NOT NULL DEFAULT 0, active INTEGER NOT NULL DEFAULT 1,
                category TEXT NOT NULL DEFAULT 'extra',
                created_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS restaurant_order_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT, order_id INTEGER NOT NULL,
                category TEXT NOT NULL CHECK(category IN ('entrada','fondo','extra','bebida')),
                item_name TEXT NOT NULL, quantity INTEGER NOT NULL DEFAULT 1,
                unit_price REAL NOT NULL DEFAULT 0, FOREIGN KEY(order_id) REFERENCES restaurant_orders(id) ON DELETE CASCADE
            );
                        CREATE TABLE IF NOT EXISTS order_settings (
                id INTEGER PRIMARY KEY CHECK(id=1),
                closing_time TEXT NOT NULL DEFAULT '11:30',
                manual_open_date TEXT NOT NULL DEFAULT '',
                manual_closed INTEGER NOT NULL DEFAULT 0,
                updated_at TEXT NOT NULL
            );
            """
        )

        # Migración compatible de order_settings:
        # versiones anteriores usaban manual_open; las versiones actuales
        # usan manual_open_date + manual_closed. Nunca se debe asumir que
        # CREATE TABLE IF NOT EXISTS actualiza una tabla existente.
        settings_columns = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(order_settings)").fetchall()
        }
        if "closing_time" not in settings_columns:
            conn.execute(
                "ALTER TABLE order_settings ADD COLUMN closing_time TEXT NOT NULL DEFAULT '11:30'"
            )
        if "manual_open_date" not in settings_columns:
            conn.execute(
                "ALTER TABLE order_settings ADD COLUMN manual_open_date TEXT NOT NULL DEFAULT ''"
            )
        if "manual_closed" not in settings_columns:
            conn.execute(
                "ALTER TABLE order_settings ADD COLUMN manual_closed INTEGER NOT NULL DEFAULT 0"
            )
        if "updated_at" not in settings_columns:
            conn.execute(
                "ALTER TABLE order_settings ADD COLUMN updated_at TEXT NOT NULL DEFAULT ''"
            )
        menu_columns = {row['name'] for row in conn.execute("PRAGMA table_info(menu_items)")}
        if "price" not in menu_columns:
            conn.execute("ALTER TABLE menu_items ADD COLUMN price REAL NOT NULL DEFAULT 0")
        restaurant_order_columns = {row["name"] for row in conn.execute("PRAGMA table_info(restaurant_orders)")}
        if "takeaway" not in restaurant_order_columns:
            conn.execute("ALTER TABLE restaurant_orders ADD COLUMN takeaway INTEGER NOT NULL DEFAULT 0")
        if "paid" not in restaurant_order_columns:
            conn.execute("ALTER TABLE restaurant_orders ADD COLUMN paid INTEGER NOT NULL DEFAULT 0")
        restaurant_extra_columns = {row["name"] for row in conn.execute("PRAGMA table_info(restaurant_extras)")}
        if "category" not in restaurant_extra_columns:
            conn.execute("ALTER TABLE restaurant_extras ADD COLUMN category TEXT NOT NULL DEFAULT 'extra'")
        order_item_schema = conn.execute(
            "SELECT sql FROM sqlite_master WHERE type='table' AND name='restaurant_order_items'"
        ).fetchone()
        if order_item_schema and "'bebida'" not in (order_item_schema["sql"] or ""):
            conn.execute("ALTER TABLE restaurant_order_items RENAME TO restaurant_order_items_before_categories")
            conn.execute("""CREATE TABLE restaurant_order_items (
                id INTEGER PRIMARY KEY AUTOINCREMENT, order_id INTEGER NOT NULL,
                category TEXT NOT NULL CHECK(category IN ('entrada','fondo','extra','bebida')),
                item_name TEXT NOT NULL, quantity INTEGER NOT NULL DEFAULT 1,
                unit_price REAL NOT NULL DEFAULT 0,
                FOREIGN KEY(order_id) REFERENCES restaurant_orders(id) ON DELETE CASCADE
            )""")
            conn.execute("""INSERT INTO restaurant_order_items(id,order_id,category,item_name,quantity,unit_price)
                            SELECT id,order_id,category,item_name,quantity,unit_price
                            FROM restaurant_order_items_before_categories""")
            conn.execute("DROP TABLE restaurant_order_items_before_categories")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_restaurant_orders_date ON restaurant_orders(order_date,status)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_restaurant_audit_date ON restaurant_audit_log(event_date,id)")
        jorge_seeded = conn.execute(
            "SELECT 1 FROM restaurant_app_settings WHERE setting_key='default_jorge_login_v1'"
        ).fetchone()
        if not jorge_seeded:
            default_salt = os.urandom(16)
            default_hash = hashlib.pbkdf2_hmac("sha256", b"1978", default_salt, 180_000)
            existing_jorge = conn.execute(
                "SELECT id FROM restaurant_employees WHERE lower(username)='jorge'"
            ).fetchone()
            default_account = (
                "Jorge", default_hash.hex(), default_salt.hex(), "mesero",
                json.dumps(["mesero", "caja", "cocina", "resumen"]), now_iso(),
            )
            if existing_jorge:
                conn.execute(
                    """UPDATE restaurant_employees SET display_name=?,password_hash=?,password_salt=?,
                       role=?,permissions=?,active=1 WHERE id=?""",
                    (*default_account[:-1], existing_jorge["id"]),
                )
            else:
                conn.execute(
                    """INSERT INTO restaurant_employees
                       (username,display_name,password_hash,password_salt,role,permissions,created_at)
                       VALUES('jorge',?,?,?,?,?,?)""",
                    default_account,
                )
            conn.execute(
                "INSERT INTO restaurant_app_settings(setting_key,setting_value) VALUES('default_jorge_login_v1','1')"
            )

        # Si la base anterior tenía manual_open=1, conservar su intención
        # convirtiéndola en reapertura manual para el día actual.
        settings_columns = {
            row["name"]
            for row in conn.execute("PRAGMA table_info(order_settings)").fetchall()
        }
        if "manual_open" in settings_columns:
            legacy = conn.execute(
                "SELECT manual_open FROM order_settings WHERE id=1"
            ).fetchone()
            if legacy and int(legacy["manual_open"] or 0):
                conn.execute(
                    """UPDATE order_settings
                       SET manual_open_date=?, manual_closed=0
                       WHERE id=1 AND (manual_open_date IS NULL OR manual_open_date='')""",
                    (today_iso(),),
                )
        conn.execute(
            """UPDATE order_settings
               SET closing_time=COALESCE(NULLIF(closing_time,''), ?),
                   manual_open_date=COALESCE(manual_open_date,''),
                   manual_closed=COALESCE(manual_closed,0),
                   updated_at=COALESCE(updated_at,'')
               WHERE id=1""",
            (str(CONFIG.get("order_deadline", "11:30")),),
        )

        # Personas TALMA manuales: preserve legacy rows under an archive table
        # if the old schema used a code instead of DNI.
        preserve_legacy_manual_users_table(conn)

        conn.execute("""
            CREATE TABLE IF NOT EXISTS talma_manual_users (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                dni TEXT NOT NULL UNIQUE,
                employee_name TEXT NOT NULL,
                area TEXT NOT NULL,
                active INTEGER NOT NULL DEFAULT 1,
                created_at TEXT NOT NULL
            )
        """)
        conn.execute("CREATE INDEX IF NOT EXISTS idx_talma_manual_email ON talma_manual_users(email)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_talma_manual_dni ON talma_manual_users(dni)")

        # Ajustes administrativos para todas las personas TALMA, incluidas las
        # que proceden del Excel oficial. La clave por DNI conserva el Excel intacto.
        conn.execute("""
            CREATE TABLE IF NOT EXISTS talma_person_settings (
                dni TEXT PRIMARY KEY,
                email TEXT NOT NULL DEFAULT '',
                employee_name TEXT NOT NULL DEFAULT '',
                area TEXT NOT NULL DEFAULT '',
                pu REAL NOT NULL DEFAULT 1.54,
                active INTEGER NOT NULL DEFAULT 1,
                updated_at TEXT NOT NULL DEFAULT ''
            )
        """)
        settings_columns = {row["name"] for row in conn.execute("PRAGMA table_info(talma_person_settings)").fetchall()}
        for column, definition in (("email", "TEXT NOT NULL DEFAULT ''"),
                                   ("employee_name", "TEXT NOT NULL DEFAULT ''"),
                                   ("area", "TEXT NOT NULL DEFAULT ''"),
                                   ("pu", "REAL NOT NULL DEFAULT 1.54"),
                                   ("active", "INTEGER NOT NULL DEFAULT 1"),
                                   ("updated_at", "TEXT NOT NULL DEFAULT ''")):
            if column not in settings_columns:
                conn.execute(f"ALTER TABLE talma_person_settings ADD COLUMN {column} {definition}")
        # Cada persona oficial y manual tiene desde ahora su P/U persistido.
        # INSERT OR IGNORE conserva cualquier valor o baja que ya configuró el administrador.
        conn.executemany(
            """INSERT OR IGNORE INTO talma_person_settings
               (dni,email,employee_name,area,pu,active,updated_at) VALUES(?,?,?,?,1.54,1,?)""",
            [(str(person.get("dni", "")).strip(), str(person.get("email", "")).strip().lower(),
              str(person.get("nombre", "")).strip(), str(person.get("area", "")).strip(), now_iso())
             for person in TALMA_ROSTER.values() if str(person.get("dni", "")).strip()],
        )
        conn.execute(
            """INSERT OR IGNORE INTO talma_person_settings
               (dni,email,employee_name,area,pu,active,updated_at)
               SELECT dni,email,employee_name,area,1.54,active,? FROM talma_manual_users""",
            (now_iso(),),
        )

        # Migración compatible: versiones anteriores no tenían DNI.
        columns = {row["name"] for row in conn.execute("PRAGMA table_info(orders)").fetchall()}
        if "dni" not in columns:
            conn.execute("ALTER TABLE orders ADD COLUMN dni TEXT NOT NULL DEFAULT ''")
        if "phone" not in columns:
            conn.execute("ALTER TABLE orders ADD COLUMN phone TEXT NOT NULL DEFAULT ''")
        if "login_code" not in columns:
            conn.execute("ALTER TABLE orders ADD COLUMN login_code TEXT NOT NULL DEFAULT ''")
        if "login_email" not in columns:
            conn.execute("ALTER TABLE orders ADD COLUMN login_email TEXT NOT NULL DEFAULT ''")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_talma_dni ON orders(dni)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_talma_code ON orders(login_code)")
        conn.execute("CREATE INDEX IF NOT EXISTS idx_orders_talma_email ON orders(login_email)")
        # Add missing default companies, but preserve all existing names,
        # active states, tokens, and historical orders during a deploy.
        for company_name, company_slug in DEFAULT_COMPANIES:
            existing = conn.execute(
                "SELECT id FROM companies WHERE slug=?",
                (company_slug,),
            ).fetchone()
            if not existing:
                conn.execute(
                    "INSERT INTO companies(name, slug, token, created_at) VALUES (?, ?, ?, ?)",
                    (company_name, company_slug, secrets.token_urlsafe(18), now_iso()),
                )

        conn.execute(
        "INSERT OR IGNORE INTO order_settings(id, closing_time, manual_open_date, manual_closed, updated_at) VALUES(1, ?, '', 0, ?)",
        (str(CONFIG.get("order_deadline", "11:30")), datetime.now().isoformat(timespec="seconds")),
        )
        police_columns = {row["name"] for row in conn.execute("PRAGMA table_info(police_people)")}
        if "surnames" not in police_columns:
            conn.execute("ALTER TABLE police_people ADD COLUMN surnames TEXT NOT NULL DEFAULT ''")
        if "given_names" not in police_columns:
            conn.execute("ALTER TABLE police_people ADD COLUMN given_names TEXT NOT NULL DEFAULT ''")
        police_seed = [
            "CONTRERAS ARCE Marylin E.", "DIAZ RODRIGUEZ Monica", "RODRIGUEZ PAREDES Giovanna",
            "OSCCO PONGO Luis Daniel", "ALANOCA CONDORI Lides", "ANCCA ARAPA Jorge Luis",
            "SANTOS TICONA Waldir", "CALLOSANI TINTAYA Cris", "ARUA TORRES Belinda",
            "TORRES DIAZ Nadia", "GUEVARA VASQUEZ Luis", "VELAZCO NIÑA Judith Tatiana",
            "HUARSAYA MAYTA Javier", "QUISPE QUISPE Sandra", "MAQUERA MANDAMIENTO Erickson",
            "MARCA ALE Victor",
        ]
        for full_name in police_seed:
            words = full_name.strip().split()
            surnames, given_names = " ".join(words[:2]), " ".join(words[2:])
            username = police_username(surnames)
            if not conn.execute("SELECT 1 FROM police_people WHERE lower(full_name)=lower(?)", (full_name,)).fetchone():
                salt = os.urandom(16)
                digest = hashlib.pbkdf2_hmac("sha256", b"2026", salt, 180_000)
                conn.execute(
                    "INSERT INTO police_people(full_name,surnames,given_names,username,password_hash,password_salt,active,created_at) VALUES(?,?,?,?,?,?,1,?)",
                    (full_name, surnames, given_names, username, digest.hex(), salt.hex(), now_iso()),
                )
        conn.commit()
    start_backup_worker()


LOCAL_TZ = ZoneInfo("America/Lima")



def local_now() -> datetime:
    return datetime.now(LOCAL_TZ)


def today_iso() -> str:
    return local_now().date().isoformat()


def now_iso() -> str:
    return local_now().replace(tzinfo=None, microsecond=0).isoformat(sep=" ")


# ---------------------------------------------------------------------------
# Persistencia y copias de seguridad
# ---------------------------------------------------------------------------
BACKUP_DIR = DATA_DIR / "backups"
BACKUP_DIR.mkdir(parents=True, exist_ok=True)

def backup_database() -> Path | None:
    """Crea una copia consistente diaria de SQLite y conserva 30 días."""
    try:
        backup_date = today_iso()
        target = BACKUP_DIR / f"pedidos_{backup_date}.db"
        if target.exists():
            return target
        temp = BACKUP_DIR / f".pedidos_{backup_date}_{os.getpid()}_{threading.get_ident()}_{secrets.token_hex(4)}.tmp"
        if temp.exists():
            temp.unlink()
        source = db()
        try:
            destination = sqlite3.connect(temp)
            try:
                source.backup(destination)
            finally:
                destination.close()
        finally:
            source.close()
        # Another process may have finished today's backup while this one ran.
        if target.exists():
            temp.unlink(missing_ok=True)
            return target
        os.replace(temp, target)
        backups = sorted(BACKUP_DIR.glob("pedidos_*.db"), key=lambda x: x.name, reverse=True)
        for old in backups[30:]:
            try:
                old.unlink()
            except OSError:
                pass
        return target
    except Exception as error:
        print(f"[BACKUP] No se pudo crear la copia: {error}", file=sys.stderr)
        return None

def _backup_worker() -> None:
    while True:
        try:
            backup_database()
            time.sleep(3600)
        except Exception as error:
            print(f"[BACKUP] Error en el proceso diario: {error}", file=sys.stderr)
            time.sleep(300)

_backup_thread_started = False
_backup_thread_lock = threading.Lock()

def start_backup_worker() -> None:
    global _backup_thread_started
    with _backup_thread_lock:
        if _backup_thread_started:
            return
        _backup_thread_started = True
        # The worker performs the initial backup. Calling backup_database here
        # as well races the worker for the same temporary filename on startup.
        threading.Thread(target=_backup_worker, name="backup-diario", daemon=True).start()


def get_order_settings() -> dict:
    """Obtiene la configuración persistente de cierre/reapertura desde SQLite."""
    init_db()
    with db() as conn:
        row = conn.execute(
            "SELECT closing_time, manual_open_date, manual_closed, updated_at FROM order_settings WHERE id=1"
        ).fetchone()
    if not row:
        return {
            "closing_time": str(CONFIG.get("order_deadline", "11:30")),
            "manual_open_date": "",
            "manual_closed": False,
            "updated_at": "",
        }
    return {
        "closing_time": row["closing_time"] or "11:30",
        "manual_open_date": row["manual_open_date"] or "",
        "manual_closed": bool(row["manual_closed"]),
        "updated_at": row["updated_at"] or "",
    }


def _valid_hhmm(value: str) -> bool:
    return bool(re.fullmatch(r"(?:[01]\d|2[0-3]):[0-5]\d", str(value or "")))


def set_order_settings(closing_time: str | None = None, manual_open_date: str | None = None,
                       manual_closed: bool | None = None) -> dict:
    current = get_order_settings()
    new_time = closing_time if closing_time is not None else current["closing_time"]
    new_open = manual_open_date if manual_open_date is not None else current["manual_open_date"]
    new_closed = int(manual_closed) if manual_closed is not None else int(current["manual_closed"])
    if not _valid_hhmm(new_time):
        raise ValueError("La hora de cierre debe tener formato HH:MM.")
    with db() as conn:
        conn.execute(
            """UPDATE order_settings
               SET closing_time=?, manual_open_date=?, manual_closed=?, updated_at=?
               WHERE id=1""",
            (new_time, new_open or "", new_closed, datetime.now().isoformat(timespec="seconds")),
        )
        conn.commit()
    return get_order_settings()


def _today_close_datetime() -> datetime:
    settings = get_order_settings()
    hh, mm = map(int, settings["closing_time"].split(":"))
    return local_now().replace(hour=hh, minute=mm, second=0, microsecond=0)


def is_order_closed(order_date: str) -> bool:
    """Cierra el día actual según la hora configurada por el administrador."""
    if order_date != today_iso():
        return False
    settings = get_order_settings()
    if settings["manual_open_date"] == order_date and not settings["manual_closed"]:
        return False
    if settings["manual_closed"]:
        return True
    return local_now() >= _today_close_datetime()


def seconds_until_close() -> int:
    settings = get_order_settings()
    if settings["manual_open_date"] == today_iso() and not settings["manual_closed"]:
        return 0
    if settings["manual_closed"]:
        return 0
    return max(0, int((_today_close_datetime() - local_now()).total_seconds()))


def format_close_time(value: str | None = None) -> str:
    raw = value or get_order_settings()["closing_time"]
    try:
        hh, mm = map(int, raw.split(":"))
    except Exception:
        return "11:30 a. m."
    suffix = "a. m." if hh < 12 else "p. m."
    h12 = hh % 12 or 12
    return f"{h12}:{mm:02d} {suffix}"


def orders_open_status() -> tuple[bool, str]:
    settings = get_order_settings()
    if settings["manual_open_date"] == today_iso() and not settings["manual_closed"]:
        return True, "Abiertos manualmente"
    if settings["manual_closed"]:
        return False, "Cerrados manualmente"
    if is_order_closed(today_iso()):
        return False, f"Cerrados desde las {format_close_time(settings['closing_time'])}"
    return True, f"Abiertos hasta las {format_close_time(settings['closing_time'])}"


def normalize_key(text: str) -> str:
    text = unicodedata.normalize("NFKD", text).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9]+", " ", text.lower()).strip()


def slugify(text: str) -> str:
    slug = normalize_key(text).replace(" ", "-")
    return slug or f"empresa-{secrets.token_hex(3)}"


def esc(value: object) -> str:
    return html.escape(str(value), quote=True)


def page(title: str, body: str, extra_head: str = "") -> str:
    restaurant = esc(CONFIG.get("restaurant_name", "Mi Restaurante"))
    return f"""<!doctype html>
<html lang="es">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>{esc(title)} · {restaurant}</title>
<style>
:root{{--bg:#f3f5f8;--card:#fff;--text:#182b39;--muted:#607181;--brand:#1d637a;--brand2:#174e60;--danger:#b5473d;--ok:#147653;--line:#dfe6eb;--surface:#edf3f6;--accent:#2b7183}}
*{{box-sizing:border-box}} body{{position:relative;margin:0;font-family:"Segoe UI Variable","Segoe UI",system-ui,-apple-system,sans-serif;background:var(--bg);color:var(--text);line-height:1.5}}
.brand-watermark{{position:absolute;z-index:1;pointer-events:none;right:2vw;bottom:190px;width:min(28vw,340px);height:min(24vh,210px);background:url('/static/urpicha-system-logo.png') center/contain no-repeat;opacity:.075;mix-blend-mode:multiply}}
body>*:not(.brand-watermark){{position:relative;z-index:2}}
a{{color:var(--brand);text-decoration:none}} .topbar{{background:linear-gradient(110deg,#142f3e,#1d5264);color:#fff;padding:14px clamp(16px,3vw,32px);display:flex;justify-content:space-between;align-items:center;gap:15px;box-shadow:0 4px 18px rgba(20,47,62,.16)}}
.topbar-brand{{display:flex;align-items:center;gap:12px;min-width:0}}
.brand-mark{{display:grid;place-items:center;width:38px;height:38px;flex:0 0 38px;border-radius:11px;background:#1d637a;color:#fff;font-size:19px;font-weight:900}}

.topbar strong{{font-size:18px;line-height:1.2;letter-spacing:.01em}} .topbar a{{color:#fff}} .wrap{{max-width:1280px;margin:30px auto;padding:0 22px}} .narrow{{max-width:560px}}
.card{{background:var(--card);border:1px solid var(--line);border-radius:18px;padding:24px;margin-bottom:20px;box-shadow:0 8px 24px rgba(24,54,43,.045)}}
h1,h2,h3{{margin-top:0;line-height:1.2;letter-spacing:-.02em}} h1{{font-size:30px}} h2{{font-size:21px}} .muted{{color:var(--muted)}} .grid{{display:grid;gap:18px}} .grid2{{grid-template-columns:repeat(2,minmax(0,1fr))}} .grid3{{grid-template-columns:repeat(3,minmax(0,1fr))}}
label{{display:block;font-weight:650;margin:12px 0 6px}} input,select,textarea{{width:100%;padding:12px 13px;border:1px solid #d1dce3;border-radius:11px;font:inherit;background:#fff;color:var(--text);transition:border-color .16s,box-shadow .16s}} input:focus,select:focus,textarea:focus{{outline:0;border-color:#2b7183;box-shadow:0 0 0 3px rgba(43,113,131,.15)}} textarea{{min-height:108px;resize:vertical}}
button,.btn{{display:inline-block;border:0;border-radius:11px;padding:11px 16px;background:var(--brand);color:#fff;font-weight:750;cursor:pointer;transition:background .16s,transform .16s,box-shadow .16s}} button:hover,.btn:hover{{background:var(--brand2);box-shadow:0 5px 14px rgba(20,72,91,.17);transform:translateY(-1px)}} .btn.secondary{{background:#e7eff3;color:#294b5d}} .btn.secondary:hover{{background:#d8e6ec}} .btn.danger{{background:var(--danger)}} .btn.small{{padding:7px 10px;font-size:13px}}
.notice{{padding:12px 14px;border-radius:9px;margin:12px 0}} .notice.ok{{background:#ecfdf3;color:var(--ok);border:1px solid #abefc6}} .notice.error{{background:#fef3f2;color:var(--danger);border:1px solid #fecdca}}
table{{width:100%;border-collapse:collapse;font-size:14px}} th,td{{border-bottom:1px solid var(--line);padding:11px 10px;text-align:left;vertical-align:top}} th{{background:#edf3f6;color:#355368;font-size:12px;letter-spacing:.045em}} .table-wrap{{overflow:auto;border-radius:12px}} .actions{{display:flex;gap:10px;flex-wrap:wrap;align-items:center}}
.stat{{padding:18px;border:1px solid var(--line);border-radius:16px;background:#fff}} .stat b{{display:block;font-size:28px;margin-top:6px;color:var(--brand)}}
.menu-choice{{border:1px solid var(--line);border-radius:10px;padding:12px;margin:8px 0}} .menu-choice input{{width:auto;margin-right:8px}} .ticket{{border:2px dashed #333;padding:12px;margin:0 0 12px;break-inside:avoid;background:#fff}} .ticket h3{{margin-bottom:8px}}
.registered-orders{{margin:0;padding-left:22px}} .registered-orders li{{padding:8px 0;border-bottom:1px solid var(--line)}} .registered-orders li:last-child{{border-bottom:0}}
footer{{text-align:center;color:var(--muted);padding:30px 16px;font-size:13px;line-height:1.65;border-top:1px solid var(--line);margin-top:32px;background:rgba(255,255,255,.55)}} .support-footer{{max-width:1180px;margin:0 auto}}
.admin-tabs{{display:flex;gap:7px;flex-wrap:wrap;background:#e7eff3;border:1px solid #d4e0e7;border-radius:15px;padding:7px;margin:0 0 20px;box-shadow:0 4px 14px rgba(20,47,62,.035)}}
.admin-tabs a{{padding:10px 16px;border-radius:10px;font-weight:750;color:#35566a;transition:background .16s,color .16s}} .admin-tabs a:hover{{background:#d7e5eb}} .admin-tabs a.active{{background:var(--brand);color:#fff;box-shadow:0 3px 8px rgba(29,99,122,.2)}}
@media(max-width:760px){{.grid2,.grid3{{grid-template-columns:1fr}} .topbar{{padding:12px 16px}}.wrap{{margin:22px auto;padding:0 15px}}.card{{padding:19px;border-radius:16px}}h1{{font-size:26px}}h2{{font-size:20px}}button,.btn{{min-height:44px}}}}
@media print{{.no-print,.topbar,footer,.brand-watermark{{display:none!important}} body{{background:#fff}} .wrap{{max-width:none;margin:0;padding:0}} .card{{border:0;box-shadow:none;padding:0}} .ticket{{page-break-inside:avoid}}}}
</style>
{extra_head}
</head>
<body>
<div class="brand-watermark" aria-hidden="true"></div>
<div class="topbar"><div class="topbar-brand"><span class="brand-mark" aria-hidden="true">U</span><strong>URPICHA</strong></div></div>
{body}
<footer>
<div class="support-footer">
<img class="footer-logo" src="/static/urpicha-system-logo.png" alt="Urpicha System">
<strong>Soporte del sistema</strong><br>
Cualquier duda o sugerencia respecto al sistema, comunicarse por:<br>
931099267 &nbsp;|&nbsp; 921682225 &nbsp;|&nbsp; sebasoa0711@gmail.com
<br><span>Todos los derechos reservados · Urpicha Restaurante</span>
</div>
</footer>
<style>.footer-logo{{display:block;width:148px;height:112px;object-fit:contain;border:0;outline:0;box-shadow:none;margin:0 auto 8px;border-radius:0;background:transparent}}</style>
</body></html>"""


def get_company(slug: str, token: str | None = None):
    with db() as conn:
        if token is None:
            return conn.execute("SELECT * FROM companies WHERE slug=? AND active=1", (slug,)).fetchone()
        return conn.execute("SELECT * FROM companies WHERE slug=? AND token=? AND active=1", (slug, token)).fetchone()


def get_menu(menu_date: str):
    with db() as conn:
        for category, required_name in (("entrada", "Sin entrada"), ("fondo", "Sin segundo")):
            rows = conn.execute(
                "SELECT id,name FROM menu_items WHERE menu_date=? AND category=? ORDER BY id", (menu_date, category)
            ).fetchall()
            matching = [row for row in rows if normalize_key(row["name"]) == normalize_key(required_name)]
            exact = next((row for row in matching if row["name"] == required_name), None)
            existing = exact or (matching[0] if matching else None)
            if existing:
                conn.execute("UPDATE menu_items SET name=?,active=1 WHERE id=?", (required_name, existing["id"]))
                for duplicate in matching:
                    if duplicate["id"] != existing["id"]:
                        conn.execute("UPDATE menu_items SET active=0 WHERE id=?", (duplicate["id"],))
            else:
                conn.execute("INSERT OR IGNORE INTO menu_items(menu_date,category,name,active) VALUES(?,?,?,1)",
                             (menu_date, category, required_name))
        rows = conn.execute(
            "SELECT * FROM menu_items WHERE menu_date=? AND active=1 ORDER BY category, id", (menu_date,)
        ).fetchall()
    entries = [r for r in rows if r["category"] == "entrada"]
    mains = [r for r in rows if r["category"] == "fondo"]
    entries.sort(key=lambda row: (normalize_key(row["name"]) != "sin entrada", row["id"]))
    mains.sort(key=lambda row: (normalize_key(row["name"]) != "sin segundo", row["id"]))
    return {"entrada": entries, "fondo": mains}


def get_public_menu(menu_date: str):
    """Obtiene el menú público y recupera el menú del día si quedó vacío."""
    menu = get_menu(menu_date)
    has_entries = any(normalize_key(item["name"]) != "sin entrada" for item in menu["entrada"])
    has_mains = any(normalize_key(item["name"]) != "sin segundo" for item in menu["fondo"])
    if has_entries and has_mains:
        return menu
    if menu_date == today_iso():
        defaults = [
            ("entrada", "Sopa del día"),
            ("entrada", "Ensalada fresca"),
            ("fondo", "Pollo al horno con arroz"),
            ("fondo", "Lomo saltado"),
        ]
        with db() as conn:
            existing = {(r["category"], r["name"]) for r in conn.execute(
                "SELECT category,name FROM menu_items WHERE menu_date=?", (menu_date,)
            ).fetchall()}
            categories_with_real_dishes = {
                category for category,name in existing
                if (category == "entrada" and normalize_key(name) != "sin entrada")
                or (category == "fondo" and normalize_key(name) != "sin segundo")
            }
            missing = [(menu_date,c,n) for c,n in defaults if c not in categories_with_real_dishes and (c,n) not in existing]
            if missing:
                conn.executemany(
                    "INSERT OR IGNORE INTO menu_items(menu_date,category,name) VALUES (?,?,?)", missing
                )
                conn.commit()
        menu = get_menu(menu_date)
    return menu


RESTAURANT_PRICE_KEYS = (
    "menu", "entry_only", "second_only", "takeaway_menu", "takeaway_entry", "takeaway_second",
)
MENU_SALE_MARKER = "__MENU_DEL_DIA__"
MENU_ENTRY_DETAIL_PREFIX = "__MENU_ENTRADA__:"
MENU_SECOND_DETAIL_PREFIX = "__MENU_SEGUNDO__:"


def get_restaurant_prices(menu: dict | None = None) -> dict[str, float]:
    """Return configured combo prices, falling back to the previous dish prices."""
    menu = menu or get_public_menu(today_iso())
    actual_entries = [row for row in menu["entrada"] if normalize_key(row["name"]) != "sin entrada"]
    actual_seconds = [row for row in menu["fondo"] if normalize_key(row["name"]) != "sin segundo"]
    first_entry = float(actual_entries[0]["price"] or 0) if actual_entries else 0.0
    first_second = float(actual_seconds[0]["price"] or 0) if actual_seconds else 0.0
    defaults = {
        "menu": first_entry + first_second,
        "entry_only": first_entry,
        "second_only": first_second,
        "takeaway_menu": 0.0,
        "takeaway_entry": 0.0,
        "takeaway_second": 0.0,
    }
    with db() as conn:
        saved = {
            row["setting_key"].removeprefix("restaurant_price_"): row["setting_value"]
            for row in conn.execute(
                "SELECT setting_key,setting_value FROM restaurant_app_settings WHERE setting_key LIKE 'restaurant_price_%'"
            )
        }
    for key in RESTAURANT_PRICE_KEYS:
        if key in saved:
            try:
                defaults[key] = max(0.0, min(10000.0, round(float(saved[key]), 2)))
            except (TypeError, ValueError):
                pass
    return defaults


def session_value() -> str:
    expires = str(int(time.time()) + 8 * 3600)
    payload = f"admin:{expires}"
    sig = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
    return f"{payload}:{sig}"


def valid_session(value: str | None) -> bool:
    if not value:
        return False
    try:
        user, expires, sig = value.split(":", 2)
        if user != "admin" or int(expires) < time.time():
            return False
        payload = f"{user}:{expires}"
        expected = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
        return hmac.compare_digest(sig, expected)
    except (ValueError, TypeError):
        return False





def normalize_talma_area(area: str) -> str:
    """Devuelve el nombre estándar del área TALMA para reportes y filtros."""
    value = str(area or "").strip().upper()
    compact = re.sub(r"[^A-Z0-9]", "", value)
    if compact in {"PAX", "PAXHANDLING", "PAXHANDLINGAREA", "FAX"}:
        return "PAX"
    if compact in {"RAMPA", "RANPA", "RAMFA", "RAMP"}:
        return "RAMPA"
    if compact in {"CARGA", "CARCA", "CARG"}:
        return "CARGA"
    if compact == "OMA":
        return "OMA"
    return value


def get_talma_person_by_dni(dni: str):
    """Busca una persona TALMA exclusivamente por DNI.

    La identidad de TALMA para pedidos se basa en el DNI, tanto si la
    persona proviene del Excel oficial como si fue registrada manualmente.
    """
    dni = str(dni or "").strip()
    if not dni:
        return None

    with db() as conn:
        table = conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='talma_person_settings'").fetchone()
        if table:
            setting = conn.execute("SELECT * FROM talma_person_settings WHERE dni=?", (dni,)).fetchone()
            if setting and not int(setting["active"] or 0):
                return None
            if setting and setting["employee_name"]:
                return {"email": setting["email"], "dni": dni, "nombre": setting["employee_name"],
                        "area": setting["area"], "manual": False}

    # Primero revisar personas manuales, que también tienen DNI único.
    with db() as conn:
        exists = conn.execute(
            "SELECT name FROM sqlite_master WHERE type='table' AND name='talma_manual_users'"
        ).fetchone()
        if exists:
            row = conn.execute(
                "SELECT email,dni,employee_name,area,active FROM talma_manual_users WHERE dni=? AND active=1",
                (dni,),
            ).fetchone()
            if row:
                return {
                    "email": row["email"],
                    "dni": row["dni"],
                    "nombre": row["employee_name"],
                    "area": row["area"],
                    "manual": True,
                }

    # Después, la base oficial de TALMA. Se indexa por DNI y no por correo.
    for record in TALMA_ROSTER.values():
        if str(record.get("dni", "")).strip() == dni:
            result = dict(record)
            result["manual"] = False
            return result
    return None


def resolve_talma_login(email: str, dni: str):
    email = email.strip().lower()
    dni = dni.strip()
    if not email or not dni:
        return None

    with db() as conn:
        table = conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='talma_person_settings'").fetchone()
        if table:
            setting = conn.execute("SELECT * FROM talma_person_settings WHERE dni=?", (dni,)).fetchone()
            if setting and not int(setting["active"] or 0):
                return None
            if setting and setting["email"] and setting["email"].lower() == email:
                manual = get_talma_manual_user(email, dni)
                return {"email": email, "dni": dni,
                        "nombre": setting["employee_name"] or (manual["employee_name"] if manual else ""),
                        "area": setting["area"] or (manual["area"] if manual else ""),
                        "manual": bool(manual)}

    manual = get_talma_manual_user(email, dni)
    if manual is not None:
        return {
            "email": manual["email"],
            "dni": manual["dni"],
            "nombre": manual["employee_name"],
            "area": manual["area"],
            "manual": True,
        }

    record = TALMA_ROSTER.get(f"{email}|{dni}")
    if record:
        result = dict(record)
        result["manual"] = False
        return result
    return None

def talma_employee_session_value(record: dict) -> str:
    expires = str(int(time.time()) + 12 * 3600)
    payload = f"talma_employee:{record['email']}:{record['dni']}:{expires}"
    sig = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
    return f"{payload}:{sig}"


def valid_talma_employee_session(value: str | None) -> dict | None:
    if not value:
        return None
    try:
        user, email, dni, expires, sig = value.split(":", 4)
        if user != "talma_employee" or int(expires) < time.time():
            return None
        payload = f"{user}:{email}:{dni}:{expires}"
        expected = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
        if not hmac.compare_digest(sig, expected):
            return None
        return resolve_talma_login(email, dni)
    except (ValueError, TypeError):
        return None


def talma_employee_login_page(token: str, error: str = "") -> str:
    notice = f'<div class="notice error">{esc(error)}</div>' if error else ""
    body = f"""
<main class="talma-login-shell">
<div class="talma-login-card">
<div class="talma-brand">TALMA</div>
<div class="talma-line"></div>
<h1>Acceso a pedidos</h1>
<p class="talma-subtitle">Ingresa con tu correo y DNI registrados.</p>
{notice}
<form method="post" action="/empresa/talma/login">
<input type="hidden" name="token" value="{esc(token)}">
<label>Correo electrónico</label>
<input type="email" name="email" autocomplete="username" required placeholder="correo@empresa.com">
<label>DNI</label>
<input type="text" name="dni" inputmode="numeric" autocomplete="username" required placeholder="DNI" maxlength="8">
<p class="talma-help">El sistema valida ambos datos y carga automáticamente tu nombre y área.</p>
<button type="submit">Ingresar</button>
</form>
</div>
</main>"""
    extra="""<style>
.talma-login-shell{min-height:100vh;display:flex;align-items:center;justify-content:center;padding:30px;background:linear-gradient(145deg,#eef3f6 0%,#e2edf2 100%)}
.talma-login-card{width:min(440px,100%);background:#fff;border:1px solid #d3e0e7;border-radius:18px;padding:34px;box-shadow:0 18px 50px rgba(20,55,72,.12)}
.talma-brand{font-size:28px;font-weight:900;letter-spacing:4px;color:#1d637a}.talma-line{height:4px;width:62px;background:#2b7183;border-radius:6px;margin:10px 0 24px}
.talma-login-card h1{font-size:25px;margin-bottom:8px;color:#182b39}.talma-subtitle{color:#667085;margin-top:0;margin-bottom:22px}
.talma-login-card input{margin-bottom:6px}.talma-login-card button{width:100%;margin-top:12px;background:#1d637a}.talma-login-card button:hover{background:#174e60}
.talma-help{font-size:12px;color:#7b8794;margin-top:10px;line-height:1.45}
</style>"""
    return page("Acceso TALMA", body, extra)


def police_orders_login_page(token: str, error: str = "") -> str:
    notice = f'<div class="notice error">{esc(error)}</div>' if error else ""
    body = f"""
<main class="talma-login-shell">
<div class="talma-login-card">
<div class="talma-brand">POLICÍA</div>
<div class="talma-line"></div>
<h1>Acceso a pedidos</h1>
<p class="talma-subtitle">Ingresa con tu nombre completo o primer apellido y tu contraseña.</p>
{notice}
<form method="post" action="/empresa/policia/login">
<input type="hidden" name="token" value="{esc(token)}">
<label>Nombre y apellidos</label>
<input type="text" name="usuario" autocomplete="username" required autofocus placeholder="Nombre completo o primer apellido">
<label>Contraseña</label>
<input type="password" name="password" autocomplete="current-password" required placeholder="Contraseña">
<p class="talma-help">Al ingresar, tus pedidos quedarán registrados automáticamente con tu nombre y apellidos.</p>
<button type="submit">Ingresar</button>
</form>
</div>
</main>"""
    extra = """<style>
.talma-login-shell{min-height:100vh;display:flex;align-items:center;justify-content:center;padding:30px;background:linear-gradient(145deg,#eef3f6 0%,#e2edf2 100%)}
.talma-login-card{width:min(440px,100%);background:#fff;border:1px solid #d3e0e7;border-radius:18px;padding:34px;box-shadow:0 18px 50px rgba(20,55,72,.12)}
.talma-brand{font-size:24px;font-weight:900;letter-spacing:2px;color:#1d637a}.talma-line{height:4px;width:62px;background:#2b7183;border-radius:6px;margin:10px 0 24px}
.talma-login-card h1{font-size:25px;margin-bottom:8px;color:#182b39}.talma-subtitle{color:#667085;margin-top:0;margin-bottom:22px}
.talma-login-card input{box-sizing:border-box;width:100%;margin-bottom:6px}.talma-login-card button{width:100%;margin-top:12px;background:#1d637a}.talma-login-card button:hover{background:#174e60}
.talma-help{font-size:12px;color:#7b8794;margin-top:10px;line-height:1.45}
</style>"""
    return page("Acceso Policía a pedidos", body, extra)

def normalize_report_header(value: object) -> str:
    text = unicodedata.normalize("NFKD", str(value or "")).encode("ascii", "ignore").decode("ascii")
    return re.sub(r"[^a-z0-9]+", " ", text.lower()).strip()


def read_multipart_file(handler: BaseHTTPRequestHandler, field_name: str, max_bytes: int = 20_000_000):
    """Lee un único archivo de un formulario multipart sin depender del módulo cgi."""
    try:
        length = int(handler.headers.get("Content-Length", "0"))
    except ValueError:
        length = 0
    if length <= 0 or length > max_bytes:
        raise ValueError("El archivo está vacío o supera el límite de 20 MB.")
    raw = handler.rfile.read(length)
    content_type = handler.headers.get("Content-Type", "")
    if "multipart/form-data" not in content_type:
        raise ValueError("El formulario de archivo no es multipart/form-data.")
    mime = b"Content-Type: " + content_type.encode("utf-8") + b"\r\nMIME-Version: 1.0\r\n\r\n" + raw
    message = BytesParser(policy=email_default_policy).parsebytes(mime)
    for part in message.iter_parts():
        if part.get_content_disposition() == "form-data" and part.get_param("name", header="content-disposition") == field_name:
            filename = part.get_filename() or "historico.xlsx"
            return filename, part.get_payload(decode=True) or b""
    raise ValueError("No se encontró el archivo Excel.")


def extract_historical_orders(workbook):
    """Extrae filas de un Excel anterior usando encabezados flexibles."""
    aliases = {
        "fecha": {"fecha", "date", "dia", "fecha pedido"},
        "empresa": {"empresa", "company", "compania"},
        "nombre": {"empleado", "nombre", "nombre y apellido", "persona", "trabajador"},
        "area": {"area", "area o sede", "sede"},
        "entrada": {"entrada", "plato de entrada"},
        "fondo": {"plato de fondo", "fondo", "segundo", "plato fondo", "main"},
        "observacion": {"observacion", "observaciones", "sugerencias", "notas"},
    }
    records = []
    for sheet in workbook.worksheets:
        rows = list(sheet.iter_rows(values_only=True))
        if not rows:
            continue
        header_idx = None
        mapping = {}
        for i, raw_header in enumerate(rows[:10]):
            normalized = [normalize_report_header(v) for v in raw_header]
            candidate = {}
            for idx, h in enumerate(normalized):
                for field, names in aliases.items():
                    if h in names and field not in candidate:
                        candidate[field] = idx
            if "nombre" in candidate and ("fecha" in candidate or "entrada" in candidate):
                header_idx = i
                mapping = candidate
                break
        if header_idx is None:
            continue

        for raw in rows[header_idx + 1:]:
            def val(field):
                idx = mapping.get(field)
                return raw[idx] if idx is not None and idx < len(raw) else ""

            name = re.sub(r"\s+", " ", str(val("nombre") or "")).strip()
            entry = re.sub(r"\s+", " ", str(val("entrada") or "")).strip()
            fondo = re.sub(r"\s+", " ", str(val("fondo") or "")).strip()
            if not name and not entry and not fondo:
                continue

            raw_date = val("fecha")
            if isinstance(raw_date, datetime):
                order_date = raw_date.strftime("%Y-%m-%d")
            elif isinstance(raw_date, date):
                order_date = raw_date.isoformat()
            else:
                parsed = None
                raw_text = re.sub(r"\s+", " ", str(raw_date or "")).strip()
                for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y"):
                    try:
                        parsed = datetime.strptime(raw_text, fmt)
                        break
                    except ValueError:
                        pass
                order_date = parsed.strftime("%Y-%m-%d") if parsed else raw_text

            records.append({
                "fecha": order_date,
                "empresa": re.sub(r"\s+", " ", str(val("empresa") or "")).strip(),
                "nombre": name,
                "area": re.sub(r"\s+", " ", str(val("area") or "")).strip(),
                "entrada": entry,
                "fondo": fondo,
                "observacion": re.sub(r"\s+", " ", str(val("observacion") or "")).strip(),
            })
    return records


def build_historical_report(workbook, historical_records, current_records):
    """Añade al Excel un detalle unificado y reportes por persona y por día."""
    all_records = []
    seen = set()

    for record in historical_records + current_records:
        key = (
            normalize_key(record.get("fecha", "")),
            normalize_key(record.get("empresa", "")),
            normalize_key(record.get("nombre", "")),
            normalize_key(record.get("entrada", "")),
            normalize_key(record.get("fondo", "")),
        )
        if not key[0] or not key[2]:
            continue
        if key in seen:
            continue
        seen.add(key)
        all_records.append(record)

    # El detalle queda ordenado alfabéticamente por persona para identificarla rápidamente.
    # Dentro de cada persona, sus almuerzos se ordenan por fecha y empresa para que
    # el N° Almuerzo siga una secuencia lógica.
    all_records.sort(key=lambda r: (normalize_key(r.get("nombre", "")), normalize_key(r.get("empresa", "")), r.get("fecha", "")))

    # Reemplaza las hojas de reporte para que la actualización sea idempotente.
    for name in ("REPORTE PEDIDOS", "DETALLE UNIFICADO"):
        if name in workbook.sheetnames:
            del workbook[name]

    detail = workbook.create_sheet("DETALLE UNIFICADO")
    headers = ["Fecha", "Empresa", "Persona", "Área", "Entrada", "Plato de fondo", "Observación", "N° Almuerzo"]
    detail.append(headers)

    person_counts = {}
    for record in all_records:
        person_key = (normalize_key(record["empresa"]), normalize_key(record["nombre"]))
        person_counts[person_key] = person_counts.get(person_key, 0) + 1

    running = {}
    for record in all_records:
        person_key = (normalize_key(record["empresa"]), normalize_key(record["nombre"]))
        running[person_key] = running.get(person_key, 0) + 1
        detail.append([
            record["fecha"], record["empresa"], record["nombre"], record["area"],
            record["entrada"], record["fondo"], record["observacion"], running[person_key]
        ])

    report = workbook.create_sheet("REPORTE PEDIDOS")
    report.append(["REPORTE HISTÓRICO DE ALMUERZOS"])
    report.append([f"Generado: {local_now().strftime('%d/%m/%Y %H:%M')}"])
    report.append([f"Total de registros: {len(all_records)}"])
    report.append([])
    report.append(["RESUMEN POR PERSONA"])
    report.append(["Empresa", "Persona", "Total almuerzos", "Último pedido"])

    by_person = {}
    for record in all_records:
        key = (record["empresa"], record["nombre"])
        item = by_person.setdefault(key, {"total": 0, "last": "", "entries": Counter(), "mains": Counter()})
        item["total"] += 1
        item["last"] = max(item["last"], record["fecha"])
        if record["entrada"]:
            item["entries"][record["entrada"]] += 1
        if record["fondo"]:
            item["mains"][record["fondo"]] += 1

    for (empresa, nombre), item in sorted(by_person.items(), key=lambda x: (normalize_key(x[0][0]), normalize_key(x[0][1]))):
        report.append([empresa, nombre, item["total"], item["last"]])

    report.append([])
    report.append(["RESUMEN POR DÍA"])
    report.append(["Fecha", "Empresa", "Pedidos"])
    by_day = Counter((r["fecha"], r["empresa"]) for r in all_records)
    for (fecha, empresa), total in sorted(by_day.items()):
        report.append([fecha, empresa, total])

    report.append([])
    report.append(["PLATOS MÁS PEDIDOS"])
    report.append(["Tipo", "Plato", "Cantidad"])
    dish_counts = Counter()
    for record in all_records:
        if record["entrada"]:
            dish_counts[("Entrada", record["entrada"])] += 1
        if record["fondo"]:
            dish_counts[("Plato de fondo", record["fondo"])] += 1
    for (kind, dish), total in dish_counts.most_common():
        report.append([kind, dish, total])

    # Formato
    header_fill = PatternFill("solid", fgColor="176B43")
    header_font = Font(color="FFFFFF", bold=True)
    thin = Side(style="thin", color="D0D5DD")
    for sheet in (detail, report):
        for row in sheet.iter_rows():
            for cell in row:
                cell.alignment = Alignment(vertical="top", wrap_text=True)
                cell.border = Border(bottom=thin)
        for cell in sheet[1]:
            cell.fill = header_fill
            cell.font = header_font
        sheet.freeze_panes = "A2"
    if detail.max_row > 1:
        detail.auto_filter.ref = detail.dimensions
    if report.max_row > 1:
        # El resumen por persona también queda alfabético.
        report.auto_filter.ref = f"A6:D{5 + len(by_person) + 1}" if by_person else "A6:D6"

    for idx, width in enumerate([14, 18, 28, 18, 32, 36, 30, 14], 1):
        detail.column_dimensions[get_column_letter(idx)].width = width
    for idx, width in enumerate([20, 30, 18, 18], 1):
        report.column_dimensions[get_column_letter(idx)].width = width

    return len(all_records), len(by_person)


class AppHandler(BaseHTTPRequestHandler):
    server_version = "Almuerzos/1.0"

    def log_message(self, fmt: str, *args) -> None:
        sys.stdout.write("[%s] %s\n" % (self.log_date_time_string(), fmt % args))

    def parse_cookies(self) -> cookies.SimpleCookie:
        jar = cookies.SimpleCookie()
        if self.headers.get("Cookie"):
            jar.load(self.headers["Cookie"])
        return jar

    def is_admin(self) -> bool:
        jar = self.parse_cookies()
        value = jar.get("admin_session")
        return valid_session(value.value if value else None)

    def read_form(self) -> dict[str, str]:
        try:
            length = int(self.headers.get("Content-Length", "0"))
        except ValueError:
            length = 0
        raw = self.rfile.read(min(length, 2_000_000)).decode("utf-8", "replace")
        parsed = parse_qs(raw, keep_blank_values=True)
        multi_value_fields = {
            "permiso", "seleccion", "cantidad", "menu_entrada", "menu_fondo", "menu_cantidad",
            "extra_seleccion", "extra_cantidad", "bebida_seleccion", "bebida_cantidad",
        }
        return {k: ",".join(v) if k in multi_value_fields else (v[0] if v else "") for k, v in parsed.items()}

    def send_html(self, content: str, status: int = 200, headers: dict | None = None) -> None:
        data = content.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/html; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("X-Frame-Options", "SAMEORIGIN")
        self.send_header("Referrer-Policy", "same-origin")
        self.send_header("Cache-Control", "no-store, no-cache, must-revalidate, max-age=0")
        self.send_header("Pragma", "no-cache")
        if headers:
            for key, value in headers.items():
                self.send_header(key, value)
        self.end_headers()
        self.wfile.write(data)

    def send_text(self, text: str, status: int = 200) -> None:
        data = text.encode("utf-8")
        self.send_response(status)
        self.send_header("Content-Type", "text/plain; charset=utf-8")
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def send_bytes(self, data: bytes, content_type: str, filename: str) -> None:
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Disposition", f'attachment; filename="{filename}"')
        self.send_header("Content-Length", str(len(data)))
        self.end_headers()
        self.wfile.write(data)

    def redirect(self, location: str, cookie_header: str | list[str] | None = None) -> None:
        self.send_response(303)
        self.send_header("Location", location)
        if cookie_header:
            for value in cookie_header if isinstance(cookie_header, list) else [cookie_header]:
                self.send_header("Set-Cookie", value)
        self.end_headers()

    def require_admin(self, permission: str = "dashboard") -> bool:
        if self.is_admin():
            return True
        jar = self.parse_cookies()
        token = jar.get("restaurant_session")
        if token and employee_has_permission(token.value, permission):
            return True
        self.redirect("/admin")
        return False

    def do_GET(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path.rstrip("/") or "/"
        query = {k: v[0] for k, v in parse_qs(parsed.query).items()}

        if path == "/":
            self.home()
        elif path == "/health":
            self.send_text("ok")
        elif path == "/admin":
            self.admin_login(query.get("error"))
        elif path == "/admin/logout":
            self.redirect("/admin", ["admin_session=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax",
                                      "restaurant_session=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax"])
        elif path == "/admin/personal":
            if self.require_admin("staff"): self.restaurant_staff_admin(query)
        elif path == "/admin/personal-restaurante":
            if self.require_admin("staff"): self.restaurant_staff_admin(query)
        elif path == "/admin/personal/editar":
            if self.require_admin("staff"): self.restaurant_staff_edit_page(query)
        elif path == "/admin/registro":
            if self.require_admin("registro"): self.restaurant_audit_page(query)
        elif path == "/restaurante/login": self.restaurant_login_page(query)
        elif path == "/restaurante/logout": self.redirect("/restaurante/login", "restaurant_session=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax")
        elif path.startswith("/restaurante/"):
            employee = self.restaurant_employee()
            if not employee: self.redirect("/restaurante/login")
            elif path in ("/restaurante/mesa", "/restaurante/mesero") and self.restaurant_allowed(employee, "mesero"): self.waiter_page(employee, query)
            elif path == "/restaurante/caja" and self.restaurant_allowed(employee, "caja"): self.cashier_page(employee, query)
            elif path == "/restaurante/cocina" and self.restaurant_allowed(employee, "cocina"): self.kitchen_page(employee, query)
            elif path == "/restaurante/resumen" and self.restaurant_allowed(employee, "resumen"): self.restaurant_summary_page(employee)
            else: self.send_html(page("Sin permiso", '<main class="wrap narrow"><div class="card"><h1>Acceso no autorizado</h1><p>Tu cuenta no tiene permiso para este apartado.</p></div></main>'), 403)
        elif path in ("/admin/dashboard", "/admin/pedidos"):
            if self.require_admin("dashboard"):
                self.admin_dashboard(query)
        elif path == "/admin/pedidos/configuracion":
            if self.require_admin("dashboard"):
                self.admin_order_settings(query)
        elif path == "/admin/pedidos/manual":
            if self.require_admin("dashboard"):
                self.admin_manual_order(query)
        elif path == "/admin/personas":
            if self.require_admin("personas"):
                self.admin_personas(query)
        elif path == "/admin/personas/excel":
            if self.require_admin("personas"):
                self.admin_personas_excel(query)
        elif path == "/admin/resumen":
            if self.require_admin("resumen_visual"):
                self.admin_resumen(query)
        elif path == "/admin/export.csv":
            if self.require_admin("dashboard"):
                self.export_csv(query)
        elif path == "/admin/cupones":
            if self.require_admin("dashboard"):
                self.coupons(query)
        elif path.startswith("/empresa/") and path.endswith("/excel"):
            self.company_export_excel(path.split("/")[2], query)
        elif path == "/empresa/talma/login":
            self.send_html(talma_employee_login_page(query.get("token", ""), query.get("error", "")))
        elif path == "/empresa/talma/logout":
            self.redirect(f"/empresa/talma/login?{urlencode({'token':query.get('token','')})}", "talma_employee_session=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax")
        elif path == "/empresa/policia/login":
            token = query.get("token", "").strip()
            company = get_company("policia", token) if token else None
            police_cookie = self.parse_cookies().get("police_orders_session")
            person = police_orders_person_from_session(police_cookie.value if police_cookie else None)
            if company and person and not query.get("error"):
                self.redirect(f"/empresa/policia?{urlencode({'token':token})}")
            else:
                self.send_html(police_orders_login_page(token, query.get("error", "")))
        elif path == "/empresa/policia/logout":
            self.redirect(f"/empresa/policia/login?{urlencode({'token':query.get('token','')})}", "police_orders_session=; Path=/; Max-Age=0; HttpOnly; SameSite=Lax")
        elif path.startswith("/empresa/") and path.endswith("/pdf"):
            self.company_export_pdf(path.split("/")[2], query)
        elif path.startswith("/empresa/"):
            self.employee_form(path.split("/", 2)[2], query)
        else:
            self.send_html(page("No encontrado", '<main class="wrap narrow"><div class="card"><h1>404</h1><p>Página no encontrada.</p></div></main>'), 404)

    def do_POST(self) -> None:
        parsed = urlparse(self.path)
        path = parsed.path.rstrip("/") or "/"
        if path == "/admin/login":
            self.login()
        elif path == "/restaurante/login": self.restaurant_login()
        elif path == "/restaurante/caja/pagado":
            employee = self.restaurant_employee()
            if employee and self.restaurant_allowed(employee, "caja"): self.toggle_restaurant_order_paid(employee)
            else: self.send_html("No autorizado", 403)
        elif path == "/restaurante/caja/eliminar":
            employee = self.restaurant_employee()
            if employee and self.restaurant_allowed(employee, "caja"): self.delete_restaurant_order(employee)
            else: self.send_html("No autorizado", 403)
        elif path.startswith(("/admin/personal-restaurante/", "/admin/personal/")):
            if self.require_admin("staff"): self.restaurant_staff_action(path)
        elif path == "/admin/mesa":
            if self.require_admin("staff"): self.restaurant_table_action()
        elif path.startswith("/restaurante/"):
            employee = self.restaurant_employee()
            role = "mesero" if path in ("/restaurante/mesero", "/restaurante/mesa") else "caja" if path == "/restaurante/caja" else "cocina"
            if not employee or not self.restaurant_allowed(employee, role): self.send_html("No autorizado", 403)
            elif role == "mesero": self.save_restaurant_order(employee)
            elif role == "caja": self.save_restaurant_prices(employee)
            elif path == "/restaurante/cocina": self.update_restaurant_order_status(employee)
            else: self.send_html("No encontrado", 404)
        elif path == "/admin/menu":
            if self.require_admin("dashboard"):
                self.save_menu()
        elif path == "/admin/empresa":
            if self.require_admin("dashboard"):
                self.create_company()
        elif path == "/admin/empresa/toggle":
            if self.require_admin("dashboard"):
                self.toggle_company()
        elif path == "/admin/pedido/eliminar":
            if self.require_admin("dashboard"):
                self.delete_order()
        elif path == "/admin/historico-excel":
            if self.require_admin("dashboard"):
                self.update_historical_excel()
        elif path == "/admin/pedidos/configuracion":
            if self.require_admin("dashboard"):
                self.save_order_settings()
        elif path == "/admin/pedidos/reabrir":
            if self.require_admin("dashboard"):
                self.reopen_orders()
        elif path == "/admin/pedidos/cerrar-manual":
            if self.require_admin("dashboard"):
                self.close_orders_manual()
        elif path == "/admin/pedidos/manual":
            if self.require_admin("dashboard"):
                self.save_manual_order()
        elif path == "/empresa/talma/login":
            self.talma_employee_login()
        elif path == "/empresa/policia/login":
            self.police_orders_login()
        elif path.startswith("/pedido/"):
            self.submit_order(path.split("/", 2)[2])
        else:
            self.send_html(page("No encontrado", '<main class="wrap narrow"><div class="card"><h1>404</h1></div></main>'), 404)

    def home(self) -> None:

        body = f"""
<main class="wrap narrow">
<div class="card">
<h1>Pedidos de almuerzo</h1>
<p>Los trabajadores deben ingresar mediante el enlace privado de su empresa.</p>
<p class="muted">Administrador del restaurante: use el panel para publicar el menú y revisar pedidos.</p>
<a class="btn" href="/admin">Ingresar al panel administrador</a>
</div>
</main>"""
        self.send_html(page("Inicio", body))

    def whatsapp_link(self, message: str = "") -> str:
        number=re.sub(r"\D","",str(CONFIG.get("whatsapp_number","51921682225")))
        return f"https://wa.me/{number}?text={quote(message)}" if number else ""

    def talma_employee_login(self) -> None:
        form = self.read_form()
        token = form.get("token", "").strip()
        email = form.get("email", "").strip().lower()
        dni = form.get("dni", "").strip()
        record = resolve_talma_login(email, dni)
        company = get_company("talma", token) if token else get_company("talma")
        if company:
            token = company["token"]
        if not company:
            self.send_html(page("Enlace inválido", '<main class="wrap narrow"><div class="card"><h1>Enlace inválido</h1><p>El enlace de TALMA no es válido.</p></div></main>'), 403)
            return
        if not record:
            self.redirect(f"/empresa/talma/login?{urlencode({'token':token,'error':'Correo o DNI incorrecto.'})}")
            return
        value = talma_employee_session_value(record)
        secure = "; Secure" if self.headers.get("X-Forwarded-Proto") == "https" else ""
        location = f"/empresa/talma?{urlencode({'token':token,'ok_login':'1'})}"
        self.redirect(location, f"talma_employee_session={value}; Path=/; Max-Age=43200; HttpOnly; SameSite=Lax{secure}")

    def police_orders_login(self) -> None:
        form = self.read_form()
        token = form.get("token", "").strip()
        company = get_company("policia", token) if token else None
        person = police_person_for_credentials(form.get("usuario", ""), form.get("password", ""))
        if not company:
            self.send_html(page("Enlace inválido", '<main class="wrap narrow"><div class="card"><h1>Enlace inválido</h1><p>Solicita un enlace vigente de pedidos de la Policía.</p></div></main>'), 403)
            return
        if not person:
            self.redirect(f"/empresa/policia/login?{urlencode({'token':token,'error':'Nombre o contraseña incorrectos, o cuenta inactiva.'})}")
            return
        value = police_orders_session_value(int(person["id"]))
        secure = "; Secure" if self.headers.get("X-Forwarded-Proto") == "https" else ""
        location = f"/empresa/policia?{urlencode({'token':token,'ok_login':'1'})}"
        self.redirect(location, f"police_orders_session={value}; Path=/; Max-Age=43200; HttpOnly; SameSite=Lax{secure}")

    def display_area(self, company_slug: str, area: str) -> str:
        value = str(area or "").strip()
        if company_slug.lower() == "talma" and value.upper() == "PAXHANDLING":
            return "PAX"
        return value

    def employee_form(self, slug: str, query: dict[str, str]) -> None:
        token = query.get("token", "").strip()
        is_police = slug.lower() == "policia"
        company = get_company(slug, token) if token else (None if is_police else get_company(slug))
        if not company:
            self.send_html(page("Enlace inválido", '<main class="wrap narrow"><div class="card"><h1>Enlace inválido</h1><p>Solicite a su empresa un enlace actualizado.</p></div></main>'), 403)
            return
        token = company["token"]
        is_talma = slug.lower() == "talma"
        talma_employee = None
        police_employee = None
        if is_talma:
            talma_employee = valid_talma_employee_session(self.parse_cookies().get("talma_employee_session").value if self.parse_cookies().get("talma_employee_session") else None)
            if not talma_employee:
                self.redirect(f"/empresa/talma/login?{urlencode({'token':token})}")
                return
        if is_police:
            police_cookie = self.parse_cookies().get("police_orders_session")
            police_employee = police_orders_person_from_session(police_cookie.value if police_cookie else None)
            if not police_employee:
                self.redirect(f"/empresa/policia/login?{urlencode({'token':token})}")
                return
        requested_date = query.get("fecha", today_iso())
        try:
            datetime.strptime(requested_date, "%Y-%m-%d")
        except ValueError:
            requested_date = today_iso()
        menu = get_public_menu(requested_date)
        with db() as conn:
            public_orders = conn.execute(
                """SELECT employee_name, dni, created_at FROM orders
                   WHERE company_id=? AND order_date=?
                   ORDER BY created_at DESC, id DESC""",
                (company["id"], requested_date),
            ).fetchall()
            talma_monthly_summary = None
            if is_talma and talma_employee:
                current_month = today_iso()[:7]
                year, month = (int(part) for part in current_month.split("-"))
                next_month = f"{year + (1 if month == 12 else 0):04d}-{1 if month == 12 else month + 1:02d}-01"
                monthly_count = conn.execute(
                    """SELECT COUNT(*) FROM orders
                       WHERE company_id=? AND dni=? AND order_date>=? AND order_date<?""",
                    (company["id"], str(talma_employee["dni"]), f"{current_month}-01", next_month),
                ).fetchone()[0]
                person_setting = conn.execute(
                    "SELECT pu FROM talma_person_settings WHERE dni=?",
                    (str(talma_employee["dni"]),),
                ).fetchone()
                pu = float(person_setting["pu"]) if person_setting else 1.54
                talma_monthly_summary = (int(monthly_count), pu, int(monthly_count) * pu)
        notice = ""
        if query.get("ok") == "1":
            notice = '<div class="notice ok">Pedido registrado correctamente.</div>'
        elif query.get("error"):
            notice = f'<div class="notice error">{esc(query["error"])}</div>'

        settings = get_order_settings()
        manual_open = settings["manual_open_date"] == requested_date and not settings["manual_closed"]
        closed_for_date = is_order_closed(requested_date)
        if closed_for_date:
            wa=self.whatsapp_link(f"Hola, necesito realizar un pedido fuera de horario para {company['name']}.")
            wa_button=(f'<a class="btn" target="_blank" rel="noopener" href="{esc(wa)}"> Comunicarme por WhatsApp</a>'
                       if wa else '<p><b>Comunícate por WhatsApp con el responsable de la empresa para coordinar la entrega.</b></p>')
            menu_html=f"""<div class="notice error">
<b> Pedidos cerrados</b>
<p>Los pedidos para <b>{esc(fecha_con_dia(requested_date))}</b> se cerraron a las <b>{esc(format_close_time())}</b> (hora de Perú).</p>
{wa_button}
</div>"""
            submit=""
        elif not menu["entrada"] or not menu["fondo"]:
            menu_html = '<div class="notice error">Todavía no se ha publicado un menú completo para esta fecha. Vuelve a cargar la página después de abrir los pedidos.</div>'
            submit = ""
        else:
            entries = "".join(
                f'<label class="menu-choice"><input required type="radio" name="entrada" value="{esc(item["name"])}"> {esc(item["name"])}</label>'
                for item in menu["entrada"]
            )
            mains = "".join(
                f'<label class="menu-choice"><input required type="radio" name="fondo" value="{esc(item["name"])}"> {esc(item["name"])}</label>'
                for item in menu["fondo"]
            )
            menu_html = f"""
<div class="grid grid2">
<div><h3>Entrada</h3>{entries}</div>
<div><h3>Plato de fondo</h3>{mains}</div>
</div>"""
            submit = '<button type="submit">Enviar mi pedido</button>'

        observation_html = "" if closed_for_date else '<label>Observación (opcional)</label><textarea name="observaciones" maxlength="300" placeholder="Ejemplo: sin cebolla, poco arroz..."></textarea>'
        employee_identity_html = (
            f'<div class="notice ok talma-welcome">Acceso correcto. Hola, <b>{esc(talma_employee["nombre"])}</b>.<br><span>Área: {esc(self.display_area("talma", talma_employee["area"]))}</span></div>'
            if is_talma else
            f'<div class="notice ok talma-welcome">Sesión iniciada como <b>{esc(police_employee["given_names"])} {esc(police_employee["surnames"])}</b>. Tu pedido se guardará con este nombre.</div>'
            if is_police else ""
        )
        manual_identity_html = "" if (is_talma or is_police) else '<div class="grid grid2">\n<div>\n<label>Nombre y apellido</label>\n<input name="nombre" required maxlength="100" placeholder="Ejemplo: Juan Pérez">\n</div>\n<div>\n<label>Área o sede</label>\n<input name="area" required maxlength="80" placeholder="Ejemplo: RAMPA">\n</div>\n</div>'
        phone_html = "" if is_talma else '<label>Teléfono *</label><input type="tel" name="telefono" required maxlength="30" autocomplete="tel" inputmode="tel" placeholder="Ejemplo: 987 654 321">'
        police_logout_html = f'<a class="btn secondary" href="/empresa/policia/logout?token={esc(token)}">Cerrar sesión</a>' if is_police else ""
        talma_monthly_html = ""
        if talma_monthly_summary is not None:
            monthly_count, pu, monthly_total = talma_monthly_summary
            month_names = ("enero", "febrero", "marzo", "abril", "mayo", "junio",
                           "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre")
            month_year, month_number = (int(part) for part in today_iso()[:7].split("-"))
            month_label = f"{month_names[month_number - 1]} {month_year}"
            talma_monthly_html = f"""
<section class="card talma-monthly-contribution" aria-label="Resumen mensual de pedidos y aporte">
  <div><span class="muted">Pedidos de {esc(month_label)}</span><strong>{monthly_count}</strong></div>
  <div><span class="muted">P/U · Aporte del trabajador</span><strong>S/ {monthly_total:.2f}</strong><small>{monthly_count} × S/ {pu:.2f}</small></div>
</section>
<style>
.talma-monthly-contribution{{display:grid;grid-template-columns:1fr 1fr;gap:14px;margin:18px 0;padding:18px 20px;border:1px solid #cfe1e8;border-radius:14px;background:linear-gradient(135deg,#f5fafc,#fff)}}
.talma-monthly-contribution>div{{display:flex;flex-direction:column;gap:4px}}
.talma-monthly-contribution strong{{font-size:24px;color:#1d637a}}
.talma-monthly-contribution small{{font-size:12px;color:#667085}}
@media(max-width:520px){{.talma-monthly-contribution{{grid-template-columns:1fr}}}}
</style>"""

        if public_orders:
            public_order_rows = "".join(
                f'<li><b>{esc(o["employee_name"])}</b> — pedido registrado a las <b>{esc(o["created_at"][11:16])}</b></li>'
                for o in public_orders
            )
            public_orders_html = f"""
<div class="card">
<h2>Pedidos registrados</h2>
<p class="muted">Registros de {esc(company['name'])} para la fecha seleccionada.</p>
<ul class="registered-orders">{public_order_rows}</ul>
</div>"""
        else:
            public_orders_html = """
<div class="card">
<h2>Pedidos registrados</h2>
<p class="muted">Todavía no hay pedidos registrados para esta fecha.</p>
</div>"""

        if requested_date == today_iso() and manual_open:
            countdown_html = f"""<div class="countdown-box" style="background:#ecfdf3;border:2px solid #12b76a;border-radius:14px;padding:14px;text-align:center;margin:14px 0;color:#05603a">
 <b>Pedidos abiertos manualmente.</b> La hora normal de cierre sigue siendo <b>{esc(format_close_time(settings["closing_time"]))}</b>.
 </div>"""
        elif requested_date == today_iso() and not is_order_closed(requested_date):
            remaining = seconds_until_close()
            countdown_html = f"""<div class="countdown-box" style="background:#fff7ed;border:2px solid #f79009;border-radius:14px;padding:14px;text-align:center;margin:14px 0;color:#7a2e0e">
 <b>Quedan <span id="countdown"></span> para el cierre de pedidos de hoy a las {esc(format_close_time())}.</b>
 </div>
 <script>
(function(){{
 const end=Date.now()+{remaining}*1000, out=document.getElementById("countdown");
 function tick(){{
  let n=Math.max(0,Math.floor((end-Date.now())/1000));
  let h=Math.floor(n/3600),m=Math.floor((n%3600)/60),sec=n%60;
  out.textContent=(h?String(h).padStart(2,"0")+" h ":"")+String(m).padStart(2,"0")+" min "+String(sec).padStart(2,"0")+" s";
  if(n<=0) location.reload(); else setTimeout(tick,1000);
 }}
 tick();
}})();
 </script>"""
        else:
            countdown_html = ""

        body = f"""
<main class="wrap narrow">
<div class="card">
<div class="actions" style="justify-content:space-between;align-items:center">
<h1 style="margin:0">Menú de {esc(company['name'])}</h1>
{f'<a class="btn secondary" href="/empresa/talma/logout?token={esc(token)}">Cerrar sesión</a>' if is_talma else ''}
</div>
<div class="notice" style="margin:12px 0">
  <b>¿Para qué día quieres hacer tu pedido?</b>
  <form method="get" action="/empresa/{esc(slug)}" style="display:flex;gap:10px;align-items:end;flex-wrap:wrap;margin-top:10px">
    <input type="hidden" name="token" value="{esc(token)}">
    <div>
      <label>Fecha del pedido</label>
      <input type="date" id="fecha-pedido" name="fecha" value="{esc(requested_date)}" min="{today_iso()}" required>
      <div id="dia-pedido" class="muted" style="margin-top:6px;font-weight:700"></div>
    </div>
    <button type="submit" class="btn secondary">Ver menú de ese día</button>
     <a class="btn secondary" href="/empresa/{esc(slug)}?token={esc(token)}&fecha={esc(requested_date)}&actualizar=1">Actualizar</a>
  </form>
  <p class="muted" style="margin-bottom:0">Puedes elegir hoy o una fecha futura. El pedido quedará registrado para la fecha seleccionada.</p>
</div>
<p class="muted">Fecha seleccionada: <b>{esc(fecha_con_dia(requested_date))}</b> · Hora límite: <b>{esc(format_close_time())}</b> (hora de Perú)</p>
{countdown_html}
{notice}
<form method="post" action="/pedido/{esc(slug)}">
<input type="hidden" name="token" value="{esc(token)}">
<input type="hidden" name="fecha" value="{esc(requested_date)}">
{employee_identity_html}{manual_identity_html}{phone_html}
{menu_html}
{observation_html}
{submit}
</form>
{police_logout_html}
</div>
{talma_monthly_html}
{public_orders_html}

<div class="card no-print" style="margin-top:24px">
<h3>Reporte del día</h3>
<p class="muted">Descarga los pedidos de la fecha seleccionada.</p>
<div class="actions">
<a class="btn secondary" href="/empresa/{esc(slug)}/excel?token={esc(token)}&fecha={esc(requested_date)}">Excel del día</a>
<a class="btn secondary" href="/empresa/{esc(slug)}/pdf?token={esc(token)}&fecha={esc(requested_date)}">PDF del día</a>
</div>
</div>
</main>"""
        self.send_html(page("Realizar pedido", body))

    def submit_order(self, slug: str) -> None:
        form = self.read_form()
        token = form.get("token", "")
        company = get_company(slug, token)
        if not company:
            self.send_html(page("No autorizado", '<main class="wrap narrow"><div class="card"><h1>No autorizado</h1></div></main>'), 403)
            return
        order_date = form.get("fecha", today_iso()).strip()
        is_talma = slug.lower() == "talma"
        is_police = slug.lower() == "policia"
        talma_employee = None
        police_employee = None
        if is_talma:
            cookie = self.parse_cookies().get("talma_employee_session")
            talma_employee = valid_talma_employee_session(cookie.value if cookie else None)
            if not talma_employee:
                self.redirect(f"/empresa/talma/login?{urlencode({'token':token})}")
                return
            name = talma_employee["nombre"]
            area = talma_employee["area"]
            dni = talma_employee["dni"]
            login_code = talma_employee["dni"]
            login_email = talma_employee["email"]
        elif is_police:
            cookie = self.parse_cookies().get("police_orders_session")
            police_employee = police_orders_person_from_session(cookie.value if cookie else None)
            if not police_employee:
                self.redirect(f"/empresa/policia/login?{urlencode({'token':token})}")
                return
            name = f'{police_employee["given_names"]} {police_employee["surnames"]}'.strip()
            dni = ""
            area = company["name"]
            login_code = police_employee["username"]
            login_email = ""
            phone = re.sub(r"[^0-9+() .-]", "", form.get("telefono", "").strip())[:30]
        else:
            name = form.get("nombre", "").strip()
            dni = ""
            area = form.get("area", "").strip()
            phone = re.sub(r"[^0-9+() .-]", "", form.get("telefono", "").strip())[:30]
            login_code = ""
            login_email = ""
        if is_talma:
            phone = ""
        entry = form.get("entrada", "").strip()
        main = form.get("fondo", "").strip()
        notes = form.get("observaciones", "").strip()
        delivery = "Entrega en empresa"
        error = None
        try:
            datetime.strptime(order_date, "%Y-%m-%d")
        except ValueError:
            error = "Fecha inválida."
        if order_date < today_iso():
            error = "No se pueden registrar pedidos para una fecha pasada."
        if is_order_closed(order_date):
            error = f"Los pedidos del día actual se cierran a las {format_close_time()} (hora de Perú). Si necesita un pedido fuera de horario, comuníquese por WhatsApp para coordinar la entrega."
        if len(name) < 3:
            error = "Ingrese su nombre y apellido."
        if not is_talma and not 7 <= len(re.sub(r"\D", "", phone)) <= 15:
            error = "Ingresa un número de teléfono válido (de 7 a 15 dígitos)."
        menu = get_public_menu(order_date)
        valid_entries = {r["name"] for r in menu["entrada"]}
        valid_mains = {r["name"] for r in menu["fondo"]}
        if entry not in valid_entries or main not in valid_mains:
            error = "Seleccione platos válidos del menú publicado."
        if error:
            params = urlencode({"token": token, "fecha": order_date, "error": error})
            self.redirect(f"/empresa/{quote(slug)}?{params}")
            return
        try:
            with db() as conn:
                employee_key = (f"talma:{dni}" if is_talma else
                                f"policia:{police_employee['id']}" if is_police else normalize_key(name))
                conn.execute(
                    """INSERT INTO orders(company_id, order_date, employee_name, employee_key, dni, phone, area, entry_item, main_item, notes, delivery_type, created_at, login_code, login_email)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (company["id"], order_date, name, employee_key, dni, phone, area, entry, main, notes, delivery, now_iso(), login_code, login_email),
                )
        except sqlite3.IntegrityError:
            duplicate_message = ("Ya existe un pedido para esa cuenta en la fecha seleccionada." if is_police
                                 else "Ya existe un pedido para ese usuario en la fecha seleccionada." if is_talma
                                 else "Ya existe un pedido con ese nombre en la fecha seleccionada.")
            params = urlencode({"token": token, "fecha": order_date, "error": duplicate_message})
            self.redirect(f"/empresa/{quote(slug)}?{params}")
            return
        self.redirect(f"/empresa/{quote(slug)}?{urlencode({'token':token,'fecha':order_date,'ok':'1'})}")

    def _company_orders(self, company_id: int, order_date: str = ""):
        with db() as conn:
            sql = """SELECT o.id,o.order_date,o.employee_name,o.dni,o.phone,o.area,o.entry_item,
                            o.main_item,o.notes,o.delivery_type,o.created_at
                     FROM orders o WHERE o.company_id=?"""
            args=[company_id]
            if order_date:
                sql += " AND o.order_date=?"
                args.append(order_date)
            sql += " ORDER BY o.order_date DESC,o.employee_name COLLATE NOCASE,o.id"
            return conn.execute(sql,args).fetchall()

    def company_export_excel(self, slug: str, query: dict[str,str]) -> None:
        token=query.get("token","")
        company=get_company(slug,token)
        if not company:
            self.send_html(page("Enlace inválido",'<main class="wrap narrow"><div class="card"><h1>Enlace inválido</h1></div></main>'),403); return
        requested_date=query.get("fecha","").strip()
        if not requested_date:
            self.send_html(page("Fecha requerida", '<main class="wrap narrow"><div class="card"><h1>Fecha requerida</h1><p>Selecciona una fecha para descargar el reporte.</p></div></main>'), 400)
            return
        rows=self._company_orders(company["id"],requested_date)
        wb=Workbook(); ws=wb.active; ws.title="Pedidos"
        headers=["Fecha","Nombre","DNI","Teléfono","Área / sede","Entrada","Plato de fondo","Observación","Tipo entrega","Hora"]
        ws.append(headers)
        for r in rows:
            ws.append([r["order_date"],r["employee_name"],r["dni"] or "",r["phone"] or "",r["area"] or "",r["entry_item"],r["main_item"],r["notes"] or "",r["delivery_type"] or "",(r["created_at"] or "")[11:16]])
        for i,w in enumerate([14,32,15,18,20,34,38,45,22,10],1): ws.column_dimensions[get_column_letter(i)].width=w
        for c in ws[1]:
            c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor="176B43"); c.alignment=Alignment(horizontal="center")
        for row in ws.iter_rows(min_row=2):
            for c in row: c.alignment=Alignment(vertical="top",wrap_text=True)
        out=io.BytesIO(); wb.save(out)
        suffix=f"_{requested_date}"
        self.send_bytes(out.getvalue(),"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",f"pedidos_{company['slug']}{suffix}.xlsx")

    def company_export_pdf(self, slug: str, query: dict[str,str]) -> None:
        token=query.get("token","")
        company=get_company(slug,token)
        if not company:
            self.send_html(page("Enlace inválido",'<main class="wrap narrow"><div class="card"><h1>Enlace inválido</h1></div></main>'),403); return
        requested_date=query.get("fecha","").strip()
        if not requested_date:
            self.send_html(page("Fecha requerida", '<main class="wrap narrow"><div class="card"><h1>Fecha requerida</h1><p>Selecciona una fecha para descargar el reporte.</p></div></main>'), 400)
            return
        rows=self._company_orders(company["id"],requested_date)
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.lib.enums import TA_CENTER
        from reportlab.platypus import SimpleDocTemplate,Table,TableStyle,Paragraph,Spacer
        out=io.BytesIO()
        doc=SimpleDocTemplate(out,pagesize=landscape(A4),rightMargin=20,leftMargin=20,topMargin=20,bottomMargin=20)
        styles=getSampleStyleSheet()
        title=ParagraphStyle("ExportTitle",parent=styles["Title"],alignment=TA_CENTER,fontSize=18)
        small=ParagraphStyle("Small",parent=styles["BodyText"],fontSize=7,leading=9)
        story=[Paragraph(f"Pedidos — {html.escape(company['name'])}",title),
               Paragraph(f"Fecha: {html.escape(requested_date)}",styles["Normal"]),Spacer(1,8)]
        data=[["Fecha","Nombre","DNI","Teléfono","Área / sede","Entrada","Plato de fondo","Observación","Entrega","Hora"]]
        for r in rows:
            data.append([Paragraph(str(r["order_date"]),small),Paragraph(str(r["employee_name"]),small),Paragraph(str(r["dni"] or ""),small),Paragraph(str(r["phone"] or ""),small),Paragraph(str(r["area"] or ""),small),Paragraph(str(r["entry_item"]),small),Paragraph(str(r["main_item"]),small),Paragraph(str(r["notes"] or ""),small),Paragraph(str(r["delivery_type"] or ""),small),Paragraph(str((r["created_at"] or "")[11:16]),small)])
        table=Table(data,repeatRows=1,colWidths=[42,78,44,55,55,82,90,100,55,30])
        table.setStyle(TableStyle([("BACKGROUND",(0,0),(-1,0),colors.HexColor("#176B43")),("TEXTCOLOR",(0,0),(-1,0),colors.white),("FONTNAME",(0,0),(-1,0),"Helvetica-Bold"),("GRID",(0,0),(-1,-1),.35,colors.HexColor("#D0D5DD")),("VALIGN",(0,0),(-1,-1),"TOP"),("FONTSIZE",(0,0),(-1,-1),7)]))
        story += [table,Spacer(1,8),Paragraph(f"Total de pedidos: {len(rows)}",styles["Heading3"])]
        doc.build(story); out.seek(0)
        suffix=requested_date or "historial"
        self.send_bytes(out.getvalue(),"application/pdf",f"pedidos_{company['slug']}_{suffix}.pdf")

    def admin_login(self, error: str | None) -> None:
        if self.is_admin():
            self.redirect("/admin/dashboard")
            return
        employee = self.restaurant_employee()
        if employee:
            try:
                permissions = set(json.loads(employee["permissions"]))
            except (KeyError, TypeError, ValueError):
                permissions = set()
            destinations = [("dashboard", "/admin/dashboard"), ("personas", "/admin/personas"),
                            ("resumen_visual", "/admin/resumen"), ("talma", "/admin/talma/"),
                            ("policia", "/admin/policia/"), ("staff", "/admin/personal"),
                            ("resumen", "/restaurante/resumen"), ("mesero", "/restaurante/mesa"), ("caja", "/restaurante/caja"),
                            ("cocina", "/restaurante/cocina")]
            self.redirect(next((href for key, href in destinations if key in permissions), "/admin?error=1"))
            return
        notice = '<div class="notice error">Contraseña incorrecta.</div>' if error else ""
        body = f"""
<main class="wrap narrow"><div class="card">
<h1>Ingresar a Urpicha</h1>
{notice}
<form method="post" action="/admin/login">
<label>Usuario</label><input type="text" name="usuario" autocomplete="username" required autofocus>
<label>Contraseña</label><input type="password" name="password" autocomplete="current-password" required>
<button type="submit">Ingresar</button>
</form>
<p class="muted">Usa tu cuenta de personal para entrar a los apartados que tienes autorizados.</p>
</div></main>"""
        self.send_html(page("Administrador", body))

    def login(self) -> None:
        form = self.read_form()
        supplied_user = form.get("usuario", "").strip().casefold()
        expected_user = str(CONFIG.get("admin_username", "Jorge")).strip().casefold()
        supplied_password = form.get("password", "")
        expected_password = str(CONFIG.get("admin_password", "1978"))
        if hmac.compare_digest(supplied_user, expected_user) and hmac.compare_digest(supplied_password, expected_password):
            value = session_value()
            secure = "; Secure" if self.headers.get("X-Forwarded-Proto") == "https" else ""
            self.redirect("/admin/dashboard", f"admin_session={value}; Path=/; Max-Age=28800; HttpOnly; SameSite=Lax{secure}")
            return
        with db() as conn:
            employee = conn.execute("SELECT * FROM restaurant_employees WHERE lower(username)=? AND active=1", (supplied_user,)).fetchone()
        if employee:
            salt = bytes.fromhex(employee["password_salt"])
            digest = hashlib.pbkdf2_hmac("sha256", supplied_password.encode(), salt, 180_000).hex()
            if hmac.compare_digest(digest, employee["password_hash"]):
                expires = str(int(time.time()) + 8 * 3600)
                payload = f"{employee['id']}:{expires}"
                signature = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
                secure = "; Secure" if self.headers.get("X-Forwarded-Proto") == "https" else ""
                permissions = set(json.loads(employee["permissions"]))
                destinations = [("dashboard", "/admin/dashboard"), ("personas", "/admin/personas"),
                                ("resumen_visual", "/admin/resumen"), ("talma", "/admin/talma/"),
                                ("policia", "/admin/policia/"), ("staff", "/admin/personal"),
                                ("registro", "/admin/registro"),
                                ("resumen", "/restaurante/resumen"), ("mesero", "/restaurante/mesa"), ("caja", "/restaurante/caja"),
                                ("cocina", "/restaurante/cocina")]
                target = next((href for key, href in destinations if key in permissions), "/admin")
                self.redirect(target, f"restaurant_session={payload}:{signature}; Path=/; Max-Age=28800; HttpOnly; SameSite=Lax{secure}")
                return
        self.redirect("/admin?error=1")

    def admin_section_page(self, title: str, body: str, active: str, extra_head: str = "") -> None:
        """Render the main administration sections inside the shared Urpicha sidebar."""
        links = [
            ("dashboard", "/admin/dashboard", "Dashboard"),
            ("personas", "/admin/personas", "Personas y consumo"),
            ("resumen_visual", "/admin/resumen", "Resumen visual"),
            ("talma", "/admin/talma/", "TALMA"),
            ("policia", "/admin/policia/", "POLICÍA"),
            ("staff", "/admin/personal", "Personal"),
            ("registro", "/admin/registro", "Registro"),
            ("mesa", "/restaurante/mesa", "Mesa"),
            ("caja", "/restaurante/caja", "Caja"),
            ("cocina", "/restaurante/cocina", "Cocina"),
        ]
        nav_items = links if self.is_admin() else [item for item in links if self._has_permission(item[0])]
        nav = "".join(
            f'<a class="{"active" if key == active else ""}" href="{href}"'
            f'{" aria-current=\"page\"" if key == active else ""}>{label}</a>'
            for key, href, label in nav_items
        )
        shell = f"""<div class="admin-shell">
<aside class="admin-sidebar no-print">
  <a class="admin-brand" href="/admin/dashboard" aria-label="Urpicha, ir al dashboard"><span class="admin-brand-mark">U</span><span class="admin-brand-copy">URPICHA<small>ADMINISTRACIÓN</small></span></a>
  <nav class="admin-tabs" aria-label="Navegación de administración">{nav}</nav>
  <div class="admin-sidebar-footer"><a href="/admin/logout"><span aria-hidden="true">↪</span><span>Cerrar sesión</span></a></div>
</aside>
<div class="admin-main">{body}</div>
</div>"""
        styles = """<style>
.topbar{display:none}
.admin-shell{min-height:calc(100vh - 32px);display:grid;grid-template-columns:256px minmax(0,1fr);background:transparent;color:#18212c}
.admin-sidebar{position:sticky;top:0;align-self:start;box-sizing:border-box;display:flex;flex-direction:column;gap:24px;height:100vh;overflow-y:auto;padding:24px 16px 18px;background:#142f3e;color:#f5f9fc;box-shadow:8px 0 24px rgba(15,39,52,.08)}
.admin-brand{display:flex;align-items:center;gap:11px;min-height:54px;padding:0 8px 16px;border-bottom:1px solid rgba(229,240,248,.16);color:#fff;text-decoration:none;font-size:16px;font-weight:850;letter-spacing:.055em}
.admin-brand-mark{display:grid;place-items:center;width:36px;height:36px;flex:0 0 36px;border-radius:11px;background:#1d637a;color:#fff;font-size:18px;font-weight:900;box-shadow:inset 0 0 0 1px rgba(255,255,255,.14)}
.admin-brand-copy{display:block}.admin-brand-copy small{display:block;margin-top:3px;color:#a9c0ca;font-size:9px;letter-spacing:.14em;font-weight:700}
.admin-main{min-width:0}
.admin-sidebar .admin-tabs{display:flex;flex-direction:column;gap:5px;margin:0;padding:0;border:0;border-radius:0;background:transparent;box-shadow:none}
.admin-sidebar .admin-tabs a{display:flex;align-items:center;min-height:42px;padding:10px 12px;border-radius:9px;color:#e5eef4;text-decoration:none;font-size:14px;font-weight:650;transition:background .16s,color .16s}
.admin-sidebar .admin-tabs a:hover{background:#1d4052;color:#fff}.admin-sidebar .admin-tabs a.active{background:#2b5267;color:#fff;box-shadow:inset 3px 0 #66c1cc}
.admin-sidebar-footer{margin-top:auto;padding-top:13px;border-top:1px solid rgba(229,240,248,.16)}
.admin-sidebar-footer a{display:flex;align-items:center;gap:11px;min-height:42px;padding:9px 12px;border-radius:8px;color:#d8e5ea;font-size:14px;font-weight:650;transition:background .16s,color .16s}
.admin-sidebar-footer a:hover{background:#1d4052;color:#fff}
.permissions-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:7px 12px;margin:9px 0 12px}.permissions-grid label{display:flex;align-items:center;gap:7px;font-size:13px;font-weight:600}.permissions-grid input{width:auto;margin:0}
@media(max-width:760px){.admin-shell{grid-template-columns:minmax(0,1fr);align-content:start}.admin-sidebar{position:static;height:auto;gap:12px;padding:12px 14px 10px}.admin-brand{min-height:40px;padding:0 7px 10px;font-size:15px}.admin-sidebar .admin-tabs{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:5px}.admin-sidebar .admin-tabs a{min-height:40px;padding:8px 10px;font-size:13px}.admin-sidebar-footer{margin-top:0;padding-top:7px}.admin-sidebar-footer a{min-height:38px;padding:7px 10px;font-size:13px}}
</style>"""
        self.send_html(page(title, shell, styles + extra_head))

    def admin_personas(self, query: dict[str, str]) -> None:
        company_filter = query.get("empresa", "").strip()
        search = query.get("buscar", "").strip()
        date_from = query.get("desde", "").strip()
        date_to = query.get("hasta", "").strip()
        for key, value in (("desde", date_from), ("hasta", date_to)):
            if value:
                try:
                    datetime.strptime(value, "%Y-%m-%d")
                except ValueError:
                    if key == "desde": date_from = ""
                    else: date_to = ""
        with db() as conn:
            companies = conn.execute("SELECT * FROM companies WHERE active=1 ORDER BY name COLLATE NOCASE").fetchall()
            filters, args = [], []
            if company_filter.isdigit():
                filters.append("o.company_id=?"); args.append(int(company_filter))
            if date_from:
                filters.append("o.order_date>=?"); args.append(date_from)
            if date_to:
                filters.append("o.order_date<=?"); args.append(date_to)
            if search:
                term = f"%{search}%"
                filters.append("(o.employee_name LIKE ? OR o.dni LIKE ? OR o.phone LIKE ? OR o.area LIKE ?)")
                args.extend([term, term, term, term])
            where = (" WHERE " + " AND ".join(filters)) if filters else ""
            rows = conn.execute(
                f"""SELECT c.name AS company_name, o.employee_name, o.dni, MAX(o.phone) AS phone, MAX(o.area) AS area,
                           COUNT(*) AS total_consumo, MIN(o.order_date) AS primer_pedido,
                           MAX(o.order_date) AS ultimo_pedido
                    FROM orders o JOIN companies c ON c.id=o.company_id
                    {where}
                    GROUP BY c.id, o.employee_key, o.employee_name, o.dni
                    ORDER BY c.name COLLATE NOCASE, o.employee_name COLLATE NOCASE""", args).fetchall()

        options = '<option value="">Todas las empresas</option>' + "".join(
            f'<option value="{c["id"]}" {"selected" if str(c["id"])==company_filter else ""}>{esc(c["name"])}</option>' for c in companies
        )
        rows_html = "".join(
            f'<tr><td><b>{esc(r["employee_name"])}</b></td><td>{esc(r["company_name"])}</td>'
            f'<td>{esc(r["dni"]) if r["dni"] else "—"}</td><td>{esc(r["phone"]) if r["phone"] else "—"}</td><td>{esc(r["area"]) if r["area"] else "—"}</td>'
            f'<td><strong>{r["total_consumo"]}</strong></td><td>{esc(r["primer_pedido"])}</td><td>{esc(r["ultimo_pedido"])}</td></tr>'
            for r in rows
        ) or '<tr><td colspan="8">No se encontraron personas.</td></tr>'

        body=f"""
<main class="wrap">
<div class="actions no-print" style="justify-content:space-between;margin-bottom:16px"><h1 style="margin:0"> Base de datos · Personas y consumo</h1><a href="/admin/dashboard">← Pedidos</a></div>
<div class="card no-print"><h2>Buscar persona</h2>
<form method="get" action="/admin/personas" class="grid grid3">
<div><label>Nombre, DNI, teléfono o área</label><input name="buscar" value="{esc(search)}" placeholder="Ej. Juan, 987654321, RAMPA"></div>
<div><label>Empresa</label><select name="empresa">{options}</select></div>
<div><label>Desde</label><input type="date" name="desde" value="{esc(date_from)}"></div>
<div><label>Hasta</label><input type="date" name="hasta" value="{esc(date_to)}"></div>
<div style="align-self:end"><button>Buscar</button> <a class="btn secondary" href="/admin/personas">Limpiar</a></div>
<div style="align-self:end"><a class="btn" href="/admin/personas/excel?{urlencode({'buscar':search,'empresa':company_filter,'desde':date_from,'hasta':date_to})}">Generar reporte Excel</a></div>
</form></div>
<div class="grid grid3"><div class="stat">Personas encontradas<b>{len(rows)}</b></div>
<div class="stat">Empresas<b>{len(companies)}</b></div><div class="stat">Consumos en el período<b>{sum(int(r["total_consumo"]) for r in rows)}</b></div></div>
<div class="card"><h2>Consumo por persona</h2>
<p class="muted">TALMA se identifica principalmente por DNI; las demás empresas por nombre.</p>
<div class="table-wrap"><table><thead><tr><th>Nombre</th><th>Empresa</th><th>DNI</th><th>Teléfono</th><th>Área</th><th>Total almuerzos</th><th>Primer pedido</th><th>Último pedido</th></tr></thead>
<tbody>{rows_html}</tbody></table></div></div></main>"""
        self.admin_section_page("Base de datos · Personas", body, "personas")

    def admin_personas_excel(self, query: dict[str, str]) -> None:
        company_filter = query.get("empresa", "").strip()
        search = query.get("buscar", "").strip()
        date_from = query.get("desde", "").strip()
        date_to = query.get("hasta", "").strip()
        for key, value in (("desde", date_from), ("hasta", date_to)):
            if value:
                try:
                    datetime.strptime(value, "%Y-%m-%d")
                except ValueError:
                    self.send_html(page("Fecha inválida", '<main class="wrap narrow"><div class="card"><h1>Fecha inválida</h1><p>Usa fechas con formato válido para generar el Excel.</p><a href="/admin/personas">Volver</a></div></main>'), 400)
                    return
        filters, args = [], []
        if company_filter.isdigit():
            filters.append("o.company_id=?"); args.append(int(company_filter))
        if date_from:
            filters.append("o.order_date>=?"); args.append(date_from)
        if date_to:
            filters.append("o.order_date<=?"); args.append(date_to)
        if search:
            term = f"%{search}%"
            filters.append("(o.employee_name LIKE ? OR o.dni LIKE ? OR o.phone LIKE ? OR o.area LIKE ?)")
            args.extend([term, term, term, term])
        where = (" WHERE " + " AND ".join(filters)) if filters else ""
        with db() as conn:
            rows = conn.execute(
                f"""SELECT c.name AS company_name,o.order_date,o.employee_name,o.dni,o.phone,o.area,
                           o.entry_item,o.main_item,o.notes,o.delivery_type,o.created_at
                    FROM orders o JOIN companies c ON c.id=o.company_id
                    {where}
                    ORDER BY o.order_date,c.name COLLATE NOCASE,o.employee_name COLLATE NOCASE,o.id""", args
            ).fetchall()
        wb = Workbook(); ws = wb.active; ws.title = "Consumos"
        period = f"{date_from or 'Inicio del historial'} al {date_to or 'Fin del historial'}"
        ws.append([f"REPORTE DE CONSUMOS — {period}"])
        ws.append(["Empresa", "Fecha", "Nombre", "DNI", "Teléfono", "Área / sede", "Entrada", "Plato de fondo", "Observación", "Modalidad", "Hora"])
        for r in rows:
            ws.append([r["company_name"],r["order_date"],r["employee_name"],r["dni"] or "",r["phone"] or "",r["area"] or "",r["entry_item"],r["main_item"],r["notes"] or "",r["delivery_type"] or "",(r["created_at"] or "")[11:16]])
        total_row = ws.max_row + 1
        ws.cell(total_row, 1, "TOTAL DE CONSUMOS EN EL PERÍODO")
        ws.cell(total_row, 2, len(rows))
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=11)
        for c in ws[1]:
            c.font = Font(bold=True, color="FFFFFF", size=14); c.fill = PatternFill("solid", fgColor="176B43")
        for c in ws[2]:
            c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill("solid", fgColor="176B43"); c.alignment = Alignment(horizontal="center")
        for c in ws[total_row]:
            c.font = Font(bold=True); c.fill = PatternFill("solid", fgColor="D9EAD3")
        for i, width in enumerate([22,14,32,15,18,20,32,38,42,22,10], 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.freeze_panes = "A3"; ws.auto_filter.ref = f"A2:K{max(2, total_row-1)}"
        out = io.BytesIO(); wb.save(out)
        from_name = date_from or "inicio"
        to_name = date_to or "hoy"
        self.send_bytes(out.getvalue(), "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", f"reporte_consumos_{from_name}_{to_name}.xlsx")

    def admin_resumen(self, query: dict[str, str]) -> None:
        selected_date = query.get("fecha", today_iso())
        try:
            datetime.strptime(selected_date, "%Y-%m-%d")
        except ValueError:
            selected_date = today_iso()
        with db() as conn:
            company_rows = conn.execute(
                """SELECT c.id, c.name, c.slug, COUNT(o.id) AS total
                   FROM companies c
                   LEFT JOIN orders o ON o.company_id=c.id AND o.order_date=?
                   WHERE c.active=1 GROUP BY c.id
                   ORDER BY CASE c.slug WHEN 'liderman' THEN 1 WHEN 'aeropuerto' THEN 2
                   WHEN 'talma' THEN 3 WHEN 'policia' THEN 4 ELSE 5 END, c.name""",
                (selected_date,)).fetchall()
        grand_total=sum(int(r["total"]) for r in company_rows)
        talma_total = next((int(r["total"]) for r in company_rows if r["slug"] == "talma"), 0)
        with db() as conn:
            talma_pax = int(conn.execute(
                """SELECT COUNT(*) FROM orders o JOIN companies c ON c.id=o.company_id
                   WHERE c.slug='talma' AND o.order_date=?
                     AND (
                        UPPER(TRIM(o.area))='PAX'
                        OR UPPER(REPLACE(TRIM(o.area),' ',''))='PAXHANDLING'
                        OR UPPER(TRIM(o.area))='FAX'
                     )""",
                (selected_date,)
            ).fetchone()[0])
        talma_general = max(talma_total - talma_pax, 0)
        cards=[]
        for r in company_rows:
            if r["slug"] == "talma":
                cards.append(f'<div class="big-company-card"><div class="company-name">TALMA</div><div class="talma-split"><div><span>TALMA</span><strong>{talma_general}</strong></div><div><span>PAX</span><strong>{talma_pax}</strong></div></div><div class="company-label">PEDIDOS DEL DÍA</div></div>')
            else:
                cards.append(f'<div class="big-company-card"><div class="company-name">{esc(r["name"])}</div><div class="company-total">{r["total"]}</div><div class="company-label">MENÚS / PEDIDOS</div></div>')
        cards="".join(cards)
        body=f"""
<main class="wrap">
<div class="actions no-print" style="justify-content:space-between;margin-bottom:16px"><h1 style="margin:0"> Resumen de almuerzos</h1><a href="/admin/dashboard">← Panel</a></div>
<div class="card no-print"><form method="get" action="/admin/resumen" class="actions" style="align-items:end">
<div><label>Fecha</label><input type="date" name="fecha" value="{esc(selected_date)}" required></div><button>Actualizar</button>
<a class="btn secondary" href="/admin/resumen?fecha={today_iso()}">Hoy</a></form></div>
<div class="hero-total"><div class="hero-kicker">TOTAL GENERAL</div><div class="hero-number">{grand_total}</div><div class="hero-date">{esc(fecha_con_dia(selected_date))}</div></div>
<div class="company-cards">{cards}</div>
<div class="card" style="text-align:center"><h2>Resumen de {esc(fecha_con_dia(selected_date))}</h2><p class="muted">Esta pantalla se actualiza automáticamente cada 30 segundos.</p></div>
</main><script>setTimeout(function(){{ location.reload(); }},30000);</script>"""
        extra="""<style>
.hero-total{background:linear-gradient(135deg,#142f3e,#1d637a);color:white;border-radius:24px;padding:32px;text-align:center;margin-bottom:24px;box-shadow:0 14px 40px rgba(20,47,62,.20)}
.hero-kicker{font-weight:800;letter-spacing:3px;font-size:14px;opacity:.9}.hero-number{font-size:72px;font-weight:900;line-height:1;margin:10px 0}.hero-date{font-size:20px;font-weight:700}
.company-cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:20px;margin-bottom:24px}.big-company-card{background:white;border:1px solid #dfe6eb;border-radius:22px;padding:26px;text-align:center;box-shadow:0 8px 24px rgba(20,47,62,.07)}.company-name{font-size:25px;font-weight:900}.company-total{font-size:64px;font-weight:900;margin:12px 0;color:#1d637a}.company-label{font-size:13px;font-weight:800;letter-spacing:1.5px;color:#667085}.talma-split{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin:14px 0 12px}.talma-split>div{border:1px solid #dfe6eb;border-radius:16px;padding:10px 8px;background:#f3f7f9}.talma-split span{display:block;font-size:12px;font-weight:900;letter-spacing:1px;color:#667085}.talma-split strong{display:block;font-size:42px;line-height:1.05;margin-top:5px;color:#1d637a}
</style>"""
        self.admin_section_page("Resumen de almuerzos", body, "resumen_visual", extra)

    def admin_order_settings(self, query: dict[str, str]) -> None:
        settings = get_order_settings()
        is_open, status = orders_open_status()
        message = ""
        if query.get("ok") == "1":
            message = '<div class="notice ok">Configuración de pedidos guardada correctamente.</div>'
        elif query.get("error"):
            message = f'<div class="notice error">{esc(query["error"])}</div>'
        manual_open = settings["manual_open_date"] == today_iso() and not settings["manual_closed"]
        body = f"""
<main class="wrap narrow">
<div class="actions no-print" style="justify-content:space-between;margin-bottom:16px">
  <h1 style="margin:0">Gestión de pedidos</h1>
  <a href="/admin/pedidos">← Volver a pedidos</a>
</div>
{message}
<div class="card">
  <h2>Horario de cierre</h2>
  <p class="muted">Esta es la hora normal de cierre. Cambiarla no modifica los pedidos ya registrados.</p>
  <form method="post" action="/admin/pedidos/configuracion">
    <label>Hora de cierre de pedidos</label>
    <input type="time" name="closing_time" value="{esc(settings['closing_time'])}" required>
    <button type="submit" style="margin-top:12px">Guardar hora de cierre</button>
  </form>
</div>
<div class="card">
  <h2>Estado de pedidos</h2>
  <div class="notice {'ok' if is_open else 'error'}">
    <b>{esc(status)}</b>
    {"<br>La reapertura manual está activa para hoy. La hora normal sigue siendo " + esc(format_close_time(settings["closing_time"])) + "." if manual_open else ""}
  </div>
  <div class="actions">
    <form method="post" action="/admin/pedidos/reabrir">
      <button type="submit">Abrir pedidos ahora</button>
    </form>
    <form method="post" action="/admin/pedidos/cerrar-manual" onsubmit="return confirm('¿Cerrar los pedidos manualmente?')">
      <button type="submit" class="btn danger">🔒 Cerrar pedidos ahora</button>
    </form>
  </div>
  <p class="muted">Abrir pedidos ahora <b>no cambia</b> la hora normal. La reapertura manual solo se aplica a hoy.</p>
</div>
<div class="card">
  <h2>Pedido manual</h2>
  <p class="muted">Registra un pedido recibido por teléfono, WhatsApp u otro medio. Esta opción funciona aunque los pedidos públicos estén cerrados.</p>
  <a class="btn" href="/admin/pedidos/manual">Ingresar pedido manual</a>
</div>
</main>"""
        self.send_html(page("Gestión de pedidos", body))

    def save_order_settings(self) -> None:
        form = self.read_form()
        closing_time = form.get("closing_time", "").strip()
        if not _valid_hhmm(closing_time):
            self.redirect("/admin/pedidos/configuracion?error=La+hora+debe+tener+formato+HH%3AMM")
            return
        current = get_order_settings()
        set_order_settings(closing_time=closing_time,
                           manual_open_date=current["manual_open_date"],
                           manual_closed=current["manual_closed"])
        self.redirect("/admin/pedidos/configuracion?ok=1")

    def reopen_orders(self) -> None:
        settings = get_order_settings()
        # Dentro del horario normal, una reapertura manual vuelve al estado
        # normal y no muestra el aviso "Pedidos abiertos manualmente".
        close_dt = _today_close_datetime()
        manual_open_date = "" if local_now() < close_dt else today_iso()
        set_order_settings(
            closing_time=settings["closing_time"],
            manual_open_date=manual_open_date,
            manual_closed=False,
        )
        self.redirect("/admin/pedidos/configuracion?ok=1")

    def close_orders_manual(self) -> None:
        settings = get_order_settings()
        set_order_settings(closing_time=settings["closing_time"], manual_open_date="", manual_closed=True)
        self.redirect("/admin/pedidos/configuracion?ok=1")

    def admin_manual_order(self, query: dict[str, str]) -> None:
        requested_date = query.get("fecha", today_iso())
        try:
            datetime.strptime(requested_date, "%Y-%m-%d")
        except ValueError:
            requested_date = today_iso()
        with db() as conn:
            companies = conn.execute(
                """SELECT * FROM companies WHERE active=1
                   ORDER BY CASE slug WHEN 'liderman' THEN 1 WHEN 'aeropuerto' THEN 2
                   WHEN 'talma' THEN 3 WHEN 'policia' THEN 4 ELSE 5 END, name"""
            ).fetchall()
        menu = get_menu(requested_date)
        company_id = query.get("empresa", "")
        selected_slug = ""
        for company in companies:
            if company_id == str(company["id"]):
                selected_slug = str(company["slug"])
                break
        is_talma = selected_slug == "talma"

        message = '<div class="notice ok">Pedido manual registrado correctamente.</div>' if query.get("ok")=="1" else (
            f'<div class="notice error">{esc(query["error"])}</div>' if query.get("error") else "")
        company_options = "".join(
            f'<option value="{c["id"]}" {"selected" if company_id == str(c["id"]) else ""}>{esc(c["name"])}</option>'
            for c in companies)
        entry_options = "".join(f'<option value="{esc(x["name"])}">{esc(x["name"])}</option>' for x in menu["entrada"])
        main_options = "".join(f'<option value="{esc(x["name"])}">{esc(x["name"])}</option>' for x in menu["fondo"])

        if is_talma:
            manual_person_fields = f"""
<label>DNI del trabajador *</label>
<input name="dni" inputmode="numeric" maxlength="8" minlength="8" pattern="[0-9]{{8}}" required placeholder="Ejemplo: 71206879">
<p class="muted" style="margin-top:6px">El sistema identificará automáticamente nombre y área desde la base de personas TALMA. El DNI es el único identificador de la persona.</p>
"""
            extra_fields = f"""
<label>Observación</label>
<textarea name="observaciones" maxlength="300" placeholder="Ejemplo: sin cebolla, poco arroz..."></textarea>
"""
        else:
            manual_person_fields = f"""
<label>Nombre y apellido *</label><input name="nombre" maxlength="100" required placeholder="Ejemplo: Juan Pérez">
<label>DNI</label><input name="dni" maxlength="20" placeholder="Opcional">
<label>Área o sede</label><input name="area" maxlength="80" placeholder="Ejemplo: RAMPA">
"""
            extra_fields = f"""
<label>Observación</label><textarea name="observaciones" maxlength="300" placeholder="Ejemplo: sin cebolla"></textarea>
<label>Modalidad de entrega</label><select name="delivery_type"><option value="Entrega en empresa">Entrega en empresa</option><option value="Para llevar">Para llevar</option></select>
"""

        body=f"""
<main class="wrap narrow">
<div class="actions no-print" style="justify-content:space-between;margin-bottom:16px">
  <h1 style="margin:0">Ingresar pedido manual</h1><a href="/admin/pedidos">← Volver a pedidos</a>
</div>
{message}
<div class="card">
<form method="get" action="/admin/pedidos/manual" class="actions" style="align-items:end;gap:12px">
  <div><label>Fecha del pedido</label><input type="date" name="fecha" value="{esc(requested_date)}" required></div>
  <div><label>Empresa</label><select name="empresa" required><option value="">Seleccionar empresa</option>{company_options}</select></div>
  <button type="submit" class="btn secondary">Cargar menú</button>
</form>
</div>
<div class="card">
<form method="post" action="/admin/pedidos/manual">
<input type="hidden" name="fecha" value="{esc(requested_date)}">
<input type="hidden" name="empresa_id" value="{esc(company_id)}">
{manual_person_fields}
<div class="grid grid2">
<div><label>Entrada *</label><select name="entrada" required><option value="">Seleccionar entrada</option>{entry_options}</select></div>
<div><label>Plato de fondo *</label><select name="fondo" required><option value="">Seleccionar plato</option>{main_options}</select></div>
</div>
{extra_fields}
<button type="submit" style="margin-top:14px">Registrar pedido manual</button>
</form>
</div>
</main>"""
        self.send_html(page("Pedido manual", body))

    def save_manual_order(self) -> None:
        form=self.read_form()
        company_id=form.get("empresa_id","").strip()
        order_date=form.get("fecha",today_iso()).strip()
        name=form.get("nombre","").strip()
        dni=form.get("dni","").strip()
        area=form.get("area","").strip()
        entry=form.get("entrada","").strip()
        main=form.get("fondo","").strip()
        notes=form.get("observaciones","").strip()
        delivery=form.get("delivery_type","Entrega en empresa").strip() or "Entrega en empresa"
        try: datetime.strptime(order_date,"%Y-%m-%d")
        except ValueError:
            self.redirect("/admin/pedidos/manual?error=Fecha+inválida"); return
        if not company_id.isdigit() or not entry or not main:
            self.redirect(f"/admin/pedidos/manual?{urlencode({'fecha':order_date,'empresa':company_id,'error':'Completa los campos obligatorios'})}"); return

        with db() as conn:
            company=conn.execute("SELECT * FROM companies WHERE id=? AND active=1",(int(company_id),)).fetchone()
            menu=get_menu(order_date)
            valid_entries={r["name"] for r in menu["entrada"]}
            valid_mains={r["name"] for r in menu["fondo"]}
            error=None
            if not company:
                error="Empresa inválida."
            elif entry not in valid_entries or main not in valid_mains:
                error="La entrada o el plato de fondo no pertenecen al menú de esa fecha."

            if not error and company["slug"] == "talma":
                dni = re.sub(r"\D", "", dni)
                if len(dni) != 8:
                    error="Ingresa un DNI TALMA válido de 8 dígitos."
                else:
                    person = get_talma_person_by_dni(dni)
                    if not person:
                        error=f"No se encontró una persona TALMA con el DNI {dni}."
                    else:
                        # Para TALMA el DNI es la identidad única y se reutilizan
                        # automáticamente el nombre y el área de la base oficial.
                        name = str(person.get("nombre") or "").strip()
                        area = str(person.get("area") or "").strip()
                        employee_key = f"talma:{dni}"
                        email = str(person.get("email") or "").strip().lower()
                        login_code = ""
                        login_email = email
            elif not error:
                if len(name) < 3:
                    error="Completa el nombre y apellido."
                else:
                    employee_key=f"manual:{secrets.token_hex(10)}"
                    login_code = ""
                    login_email = ""

            if error:
                self.redirect(f"/admin/pedidos/manual?{urlencode({'fecha':order_date,'empresa':company_id,'error':error})}"); return

            try:
                conn.execute(
                    """INSERT INTO orders(company_id,order_date,employee_name,employee_key,dni,area,
                       entry_item,main_item,notes,delivery_type,created_at,login_code,login_email)
                       VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)""",
                    (company["id"],order_date,name,employee_key,dni,area,entry,main,notes,delivery,now_iso(),login_code,login_email))
                conn.commit()
            except sqlite3.IntegrityError as exc:
                if company["slug"] == "talma" and "UNIQUE" in str(exc).upper():
                    error=f"El DNI {dni} ya tiene un pedido registrado para el {order_date}."
                else:
                    error="No se pudo registrar el pedido porque ya existe un registro equivalente."
                self.redirect(f"/admin/pedidos/manual?{urlencode({'fecha':order_date,'empresa':company_id,'error':error})}"); return

        self.redirect(f"/admin/pedidos/manual?{urlencode({'fecha':order_date,'empresa':company_id,'ok':'1'})}")

    def restaurant_employee(self):
        if self.is_admin():
            return {
                "id": "admin", "username": str(CONFIG.get("admin_username", "Jorge")),
                "display_name": "Administración", "role": "admin", "active": 1,
                "permissions": json.dumps(["mesero", "caja", "cocina", "resumen"]),
                "is_admin": True,
            }
        jar = self.parse_cookies(); token = jar.get("restaurant_session")
        if not token: return None
        try:
            uid, expires, signature = token.value.split(":")
            payload = f"{uid}:{expires}"
            expected = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
            if int(expires) < time.time() or not hmac.compare_digest(signature, expected): return None
            with db() as conn: return conn.execute("SELECT * FROM restaurant_employees WHERE id=? AND active=1", (uid,)).fetchone()
        except Exception: return None

    def _has_permission(self, permission: str) -> bool:
        jar = self.parse_cookies()
        token = jar.get("restaurant_session")
        return bool(token and employee_has_permission(token.value, permission))

    @staticmethod
    def restaurant_allowed(employee, permission: str) -> bool:
        try: return permission in json.loads(employee["permissions"])
        except Exception: return False

    def restaurant_login_page(self, query):
        notice = '<div class="notice error">Usuario o contraseña incorrectos, o cuenta inactiva.</div>' if query.get("error") else ""
        body = f'<main class="wrap narrow"><div class="card"><h1>Acceso del personal</h1>{notice}<form method="post" action="/restaurante/login"><label>Usuario</label><input name="usuario" required><label>Contraseña</label><input type="password" name="password" required><button>Ingresar</button></form><p class="muted">Acceso para personal de Urpicha Restaurante.</p></div></main>'
        self.send_html(page("Acceso del personal", body))

    def restaurant_login(self):
        form = self.read_form()
        with db() as conn: employee = conn.execute("SELECT * FROM restaurant_employees WHERE lower(username)=? AND active=1", (form.get("usuario", "").strip().lower(),)).fetchone()
        good = False
        if employee:
            digest = hashlib.pbkdf2_hmac("sha256", form.get("password", "").encode(), bytes.fromhex(employee["password_salt"]), 180_000).hex()
            good = hmac.compare_digest(digest, employee["password_hash"])
        if not good: self.redirect("/restaurante/login?error=1"); return
        expires = str(int(time.time()) + 8 * 3600); payload = f"{employee['id']}:{expires}"
        sig = hmac.new(CONFIG["secret_key"].encode(), payload.encode(), hashlib.sha256).hexdigest()
        role = employee["role"]
        available = [p for p in (role, "mesero", "caja", "cocina", "resumen") if self.restaurant_allowed(employee, p)]
        target_page = "mesa" if available and available[0] == "mesero" else (available[0] if available else "")
        target = f"/restaurante/{target_page}" if target_page else "/restaurante/login?error=1"
        secure = "; Secure" if self.headers.get("X-Forwarded-Proto") == "https" else ""
        self.redirect(target, f"restaurant_session={payload}:{sig}; Path=/; Max-Age=28800; HttpOnly; SameSite=Lax{secure}")

    def restaurant_staff_admin(self, query):
        with db() as conn:
            staff = conn.execute("SELECT * FROM restaurant_employees ORDER BY display_name").fetchall()
            tables = conn.execute("SELECT * FROM restaurant_tables ORDER BY CAST(table_number AS INTEGER),table_number").fetchall()
        rows = "".join(self.restaurant_staff_row(x) for x in staff) or '<tr><td colspan="7">Aún no hay empleados.</td></tr>'
        trows = "".join(f'<tr><td>Mesa {esc(t["table_number"])}</td><td>{"Activa" if t["active"] else "Inactiva"}</td><td><form method="post" action="/admin/mesa"><input type="hidden" name="id" value="{t["id"]}"><button name="accion" value="estado" class="btn small secondary">Cambiar estado</button></form></td></tr>' for t in tables) or '<tr><td colspan="3">No hay mesas configuradas.</td></tr>'
        roles = ("mesero", "caja", "cocina")
        role = query.get("rol", "mesero") if query.get("rol", "mesero") in roles else "mesero"
        selected_permissions = [p for p in query.get("permisos", "").split(",") if p]
        staff_notice = (f'<div class="notice error">{esc(query["error"])}</div>' if query.get("error") else
                        f'<div class="notice ok">Cuenta creada. Usuario de acceso: <b>{esc(query.get("usuario", ""))}</b></div>' if query.get("ok") else
                        '<div class="notice ok">Cambios guardados.</div>' if query.get("actualizado") else
                        '<div class="notice ok">Cuenta eliminada.</div>' if query.get("eliminado") else "")
        body = f'''<main class="admin-dashboard"><div class="admin-titlebar"><div><h1>Personal</h1><p class="muted">Crea cuentas y elige a qué secciones puede entrar cada persona.</p></div></div>
{staff_notice}<section class="card"><h2>Añadir persona</h2><form method="post" action="/admin/personal/crear"><div class="grid grid2"><div><label>Nombre completo</label><input name="nombre" required maxlength="100" value="{esc(query.get("nombre", ""))}"></div><div><label>Usuario de acceso (opcional)</label><input name="usuario" maxlength="50" placeholder="Se genera desde el nombre" value="{esc(query.get("usuario_input", ""))}"></div><div><label>Contraseña inicial</label><input name="password" type="password" required minlength="8" autocomplete="new-password"></div><div><label>Sección inicial</label><select name="rol"><option value="mesero" {"selected" if role=="mesero" else ""}>Mesa</option><option value="caja" {"selected" if role=="caja" else ""}>Caja</option><option value="cocina" {"selected" if role=="cocina" else ""}>Cocina</option></select></div></div><p><b>Permisos del sistema</b></p><div class="permissions-grid">{self.permission_checks(selected_permissions)}</div><p><button>Crear cuenta</button></p></form></section>
<section class="card"><h2>Empleados</h2><p class="muted">Las contraseñas no se pueden consultar; se guardan protegidas. Usa “Modificar” para establecer una nueva.</p><div class="table-wrap"><table><thead><tr><th>Nombre</th><th>Usuario</th><th>Contraseña</th><th>Puesto</th><th>Permisos</th><th>Estado</th><th>Acciones</th></tr></thead><tbody>{rows}</tbody></table></div></section>
<section class="card"><h2>Mesas</h2><form method="post" action="/admin/mesa" class="actions"><input type="hidden" name="accion" value="crear"><input name="numero" required placeholder="Número o nombre de mesa"><button>Añadir mesa</button></form><div class="table-wrap"><table><thead><tr><th>Mesa</th><th>Estado</th><th></th></tr></thead><tbody>{trows}</tbody></table></div></section></main>'''
        self.admin_section_page("Personal", body, "staff")

    @staticmethod
    def permission_options():
        return (("dashboard", "Dashboard"), ("personas", "Personas y consumo"),
                ("resumen_visual", "Resumen visual"), ("resumen", "Resumen restaurante"),
                ("talma", "TALMA"), ("policia", "POLICÍA"),
                ("staff", "Personal"), ("mesero", "Mesa"), ("caja", "Caja"),
                ("cocina", "Cocina"), ("registro", "Registro"))

    def permission_checks(self, selected=()):
        selected = set(selected)
        return " ".join(
            f'<label><input type="checkbox" name="permiso" value="{key}" {"checked" if key in selected else ""}> {label}</label>'
            for key, label in self.permission_options()
        )

    def restaurant_staff_action(self, path):
        form = self.read_form()
        actor = self.restaurant_employee() or {"display_name": "Administración"}
        try:
            if path.endswith("/permisos"):
                allowed = {key for key, _ in self.permission_options()}
                permissions = [p for p in form.get("permiso", "").split(",") if p in allowed]
                if not permissions: raise ValueError("Selecciona al menos un permiso.")
                with db() as conn:
                    employee = conn.execute("SELECT display_name FROM restaurant_employees WHERE id=?", (form.get("id"),)).fetchone()
                    conn.execute("UPDATE restaurant_employees SET permissions=? WHERE id=?", (json.dumps(permissions), form.get("id")))
                    if employee:
                        self.record_restaurant_event(conn, actor, "Permisos actualizados", f"Permisos de {employee['display_name']} actualizados.")
            elif path.endswith("/crear"):
                name = form.get("nombre", "").strip()
                requested_username = form.get("usuario", "").strip().lower()
                username = requested_username or police_username(name)
                password = form.get("password", ""); role = form.get("rol", "")
                allowed = {key for key, _ in self.permission_options()}
                permissions = [p for p in form.get("permiso", "").split(",") if p in allowed]
                if role not in ("mesero", "caja", "cocina") or len(password) < 8 or not username or len(name) < 2 or not permissions: raise ValueError("Completa el nombre, contraseña y al menos un permiso.")
                if not re.fullmatch(r"[a-z0-9._-]{2,50}", username):
                    raise ValueError("El usuario debe tener entre 2 y 50 caracteres: letras, números, punto, guion o guion bajo.")
                salt = os.urandom(16); digest = hashlib.pbkdf2_hmac("sha256", password.encode(), salt, 180_000)
                with db() as conn:
                    if requested_username and conn.execute("SELECT 1 FROM restaurant_employees WHERE lower(username)=lower(?)", (username,)).fetchone():
                        raise ValueError("Ese usuario ya está en uso. Escribe otro nombre de usuario.")
                    if not requested_username:
                        base = username
                        suffix = 2
                        while conn.execute("SELECT 1 FROM restaurant_employees WHERE lower(username)=lower(?)", (username,)).fetchone():
                            username = f"{base}{suffix}"
                            suffix += 1
                    conn.execute("INSERT INTO restaurant_employees(username,display_name,password_hash,password_salt,role,permissions,created_at) VALUES(?,?,?,?,?,?,?)", (username,name,digest.hex(),salt.hex(),role,json.dumps(permissions),now_iso()))
                    self.record_restaurant_event(conn, actor, "Personal creado", f"Cuenta de {name} creada con usuario {username}.")
                self.redirect("/admin/personal?" + urlencode({"ok": "1", "usuario": username}))
                return
            elif path.endswith("/editar"):
                employee_id = form.get("id", "")
                name = form.get("nombre", "").strip()
                username = form.get("usuario", "").strip().lower()
                role = form.get("rol", "")
                password = form.get("password", "")
                allowed = {key for key, _ in self.permission_options()}
                permissions = [p for p in form.get("permiso", "").split(",") if p in allowed]
                if not employee_id.isdigit() or len(name) < 2 or not re.fullmatch(r"[a-z0-9._-]{2,50}", username):
                    raise ValueError("Revisa el nombre y el usuario de acceso.")
                if role not in ("mesero", "caja", "cocina") or not permissions:
                    raise ValueError("Selecciona un puesto y al menos un permiso.")
                if password and len(password) < 8:
                    raise ValueError("La contraseña nueva debe tener al menos 8 caracteres.")
                with db() as conn:
                    existing = conn.execute("SELECT id,display_name,username FROM restaurant_employees WHERE id=?", (employee_id,)).fetchone()
                    if not existing:
                        raise ValueError("No se encontró esa cuenta.")
                    duplicate = conn.execute("SELECT 1 FROM restaurant_employees WHERE lower(username)=lower(?) AND id<>?", (username, employee_id)).fetchone()
                    if duplicate:
                        raise ValueError("Ese usuario ya está en uso. Escribe otro nombre de usuario.")
                    if password:
                        salt = os.urandom(16)
                        digest = hashlib.pbkdf2_hmac("sha256", password.encode(), salt, 180_000)
                        conn.execute("UPDATE restaurant_employees SET display_name=?,username=?,role=?,permissions=?,password_hash=?,password_salt=? WHERE id=?",
                                     (name, username, role, json.dumps(permissions), digest.hex(), salt.hex(), employee_id))
                    else:
                        conn.execute("UPDATE restaurant_employees SET display_name=?,username=?,role=?,permissions=? WHERE id=?",
                                     (name, username, role, json.dumps(permissions), employee_id))
                    changes = "Datos y permisos actualizados" + ("; contraseña cambiada" if password else "")
                    self.record_restaurant_event(conn, actor, "Personal modificado", f"{changes} para {existing['display_name']} ({existing['username']}) → {name} ({username}).")
                self.redirect("/admin/personal?actualizado=1")
                return
            elif path.endswith("/eliminar"):
                employee_id = form.get("id", "")
                if not employee_id.isdigit():
                    raise ValueError("Cuenta no válida.")
                actor_is_admin = actor.get("is_admin", False) if isinstance(actor, dict) else False
                actor_id = actor.get("id") if isinstance(actor, dict) else actor["id"]
                if not actor_is_admin and str(actor_id) == employee_id:
                    raise ValueError("No puedes eliminar la cuenta que estás usando.")
                with db() as conn:
                    employee = conn.execute("SELECT display_name,username FROM restaurant_employees WHERE id=?", (employee_id,)).fetchone()
                    if not employee:
                        raise ValueError("No se encontró esa cuenta.")
                    self.record_restaurant_event(conn, actor, "Personal eliminado", f"Cuenta de {employee['display_name']} ({employee['username']}) eliminada.")
                    conn.execute("DELETE FROM restaurant_employees WHERE id=?", (employee_id,))
                self.redirect("/admin/personal?eliminado=1")
                return
            else:
                with db() as conn:
                    employee = conn.execute("SELECT display_name,active FROM restaurant_employees WHERE id=?", (form.get("id"),)).fetchone()
                    conn.execute("UPDATE restaurant_employees SET active=CASE active WHEN 1 THEN 0 ELSE 1 END WHERE id=?", (form.get("id"),))
                    if employee:
                        self.record_restaurant_event(conn, actor, "Estado de personal actualizado", f"Cuenta de {employee['display_name']} {'desactivada' if employee['active'] else 'activada'}.")
            self.redirect("/admin/personal")
        except (sqlite3.IntegrityError, ValueError) as error:
            if path.endswith("/crear"):
                message = "Ese usuario ya está en uso. Escribe otro nombre de usuario." if isinstance(error, sqlite3.IntegrityError) else str(error)
                state = {"error": message, "nombre": form.get("nombre", ""), "usuario_input": form.get("usuario", ""),
                         "rol": form.get("rol", "mesero"), "permisos": form.get("permiso", "")}
                self.redirect("/admin/personal?" + urlencode(state))
                return
            if path.endswith("/editar"):
                state = {"id": form.get("id", ""), "error": str(error), "nombre": form.get("nombre", ""),
                         "usuario": form.get("usuario", ""), "rol": form.get("rol", "mesero"),
                         "permisos": form.get("permiso", "")}
                self.redirect("/admin/personal/editar?" + urlencode(state))
                return
            body = f'<main class="wrap"><div class="card"><h1>No se pudo guardar</h1><p>{esc(str(error) or "El usuario ya existe.")}</p><a href="/admin/personal">Volver</a></div></main>'; self.send_html(page("Error", body), 400)

    def restaurant_staff_edit_page(self, query):
        employee_id = query.get("id", "")
        with db() as conn:
            employee = conn.execute("SELECT * FROM restaurant_employees WHERE id=?", (employee_id,)).fetchone() if employee_id.isdigit() else None
        if not employee:
            body = '<main class="wrap narrow"><div class="card"><h1>No se encontró esa cuenta</h1><a href="/admin/personal">Volver a Personal</a></div></main>'
            self.send_html(page("Personal", body), 404)
            return
        name = query.get("nombre", employee["display_name"])
        username = query.get("usuario", employee["username"])
        role = query.get("rol", employee["role"])
        if role not in ("mesero", "caja", "cocina"): role = "mesero"
        raw_permissions = query.get("permisos")
        permissions = raw_permissions.split(",") if raw_permissions is not None else json.loads(employee["permissions"])
        notice = f'<div class="notice error">{esc(query["error"])}</div>' if query.get("error") else ""
        body = f'''<main class="admin-dashboard"><div class="admin-titlebar"><div><h1>Modificar personal</h1><p class="muted">{esc(employee["display_name"])} · deja la contraseña vacía para conservarla.</p></div></div>{notice}
<section class="card"><form method="post" action="/admin/personal/editar"><input type="hidden" name="id" value="{employee["id"]}"><div class="grid grid2"><div><label>Nombre completo</label><input name="nombre" required maxlength="100" value="{esc(name)}"></div><div><label>Usuario de acceso</label><input name="usuario" required maxlength="50" value="{esc(username)}"></div><div><label>Contraseña protegida</label><input type="text" value="No se puede consultar" disabled></div><div><label>Establecer nueva contraseña (opcional)</label><input name="password" type="password" minlength="8" autocomplete="new-password" placeholder="Mínimo 8 caracteres"></div><div><label>Puesto</label><select name="rol"><option value="mesero" {"selected" if role=="mesero" else ""}>Mesa</option><option value="caja" {"selected" if role=="caja" else ""}>Caja</option><option value="cocina" {"selected" if role=="cocina" else ""}>Cocina</option></select></div></div><p><b>Permisos del sistema</b></p><div class="permissions-grid">{self.permission_checks(permissions)}</div><p><button>Guardar cambios</button> <a class="btn secondary" href="/admin/personal">Cancelar</a></p></form></section></main>'''
        self.admin_section_page("Modificar personal", body, "staff")

    @staticmethod
    def record_restaurant_event(conn, actor, action, details):
        event_at = now_iso()
        actor_name = actor if isinstance(actor, str) else actor.get("display_name", "Administración") if isinstance(actor, dict) else actor["display_name"]
        conn.execute(
            "INSERT INTO restaurant_audit_log(event_at,event_date,actor,action,details) VALUES(?,?,?,?,?)",
            (event_at, event_at[:10], actor_name, action, details),
        )

    def restaurant_audit_page(self, query):
        selected_date = query.get("fecha", today_iso())
        try:
            datetime.strptime(selected_date, "%Y-%m-%d")
        except ValueError:
            selected_date = today_iso()
        search = query.get("buscar", "").strip()[:120]
        sql = "SELECT * FROM restaurant_audit_log WHERE event_date=?"
        params = [selected_date]
        if search:
            sql += " AND (actor LIKE ? OR action LIKE ? OR details LIKE ?)"
            term = f"%{search}%"
            params.extend((term, term, term))
        sql += " ORDER BY id DESC"
        with db() as conn:
            events = conn.execute(sql, params).fetchall()
        rows = "".join(
            f'<tr><td>{esc(event["event_at"][11:19])}</td><td>{esc(event["action"])}</td><td>{esc(event["details"])}</td><td>{esc(event["actor"])}</td></tr>'
            for event in events
        ) or '<tr><td colspan="4">No hay movimientos para esta fecha y búsqueda.</td></tr>'
        body = f'''<main class="admin-dashboard"><div class="admin-titlebar"><div><h1>Registro</h1><p class="muted">Historial de movimientos del restaurante. Los eventos guardados no se pueden modificar desde el sistema.</p></div></div>
<section class="card"><form method="get" action="/admin/registro" class="actions"><div><label for="registro-fecha">Día</label><input id="registro-fecha" type="date" name="fecha" value="{esc(selected_date)}"></div><div><label for="registro-buscar">Buscar en el registro</label><input id="registro-buscar" name="buscar" value="{esc(search)}" maxlength="120" placeholder="Mesa, persona, acción..."></div><button>Buscar</button><a class="btn secondary" href="/admin/registro">Limpiar</a></form></section>
<section class="card"><p class="muted">{len(events)} movimiento(s) · {esc(selected_date)}</p><div class="table-wrap"><table><thead><tr><th>Hora</th><th>Acción</th><th>Detalle</th><th>Realizado por</th></tr></thead><tbody>{rows}</tbody></table></div></section></main>'''
        self.admin_section_page("Registro", body, "registro")

    def restaurant_staff_row(self, employee):
        permissions = set(json.loads(employee["permissions"]))
        checks = self.permission_checks(permissions)
        role_label = "Mesa" if employee["role"] == "mesero" else employee["role"].title()
        return f'''<tr><td>{esc(employee["display_name"])}</td><td>{esc(employee["username"])}</td><td><span aria-label="Contraseña protegida">••••••••</span></td><td>{role_label}</td><td><form method="post" action="/admin/personal/permisos"><input type="hidden" name="id" value="{employee["id"]}"><div class="permissions-grid">{checks}</div><button class="btn small secondary">Guardar permisos</button></form></td><td>{"Activo" if employee["active"] else "Inactivo"}</td><td><div class="actions"><a class="btn small secondary" href="/admin/personal/editar?id={employee["id"]}">Modificar</a><form method="post" action="/admin/personal/estado"><input type="hidden" name="id" value="{employee["id"]}"><button class="btn small secondary">{"Desactivar" if employee["active"] else "Activar"}</button></form><form method="post" action="/admin/personal/eliminar" onsubmit="return confirm('¿Eliminar permanentemente esta cuenta de personal?');"><input type="hidden" name="id" value="{employee["id"]}"><button class="btn small danger">Eliminar</button></form></div></td></tr>'''

    def restaurant_table_action(self):
        form = self.read_form()
        with db() as conn:
            if form.get("accion") == "crear":
                number = form.get("numero", "").strip()
                if number: conn.execute("INSERT OR IGNORE INTO restaurant_tables(table_number) VALUES(?)", (number,))
            else: conn.execute("UPDATE restaurant_tables SET active=CASE active WHEN 1 THEN 0 ELSE 1 END WHERE id=?", (form.get("id"),))
        self.redirect("/admin/personal")

    def restaurant_shell(self, title, body, employee, permission, extra_head=""):
        is_admin = isinstance(employee, dict) and employee.get("is_admin")
        nav_items = (
            ("dashboard", "/admin/dashboard", "Dashboard"),
            ("personas", "/admin/personas", "Personas y consumo"),
            ("resumen_visual", "/admin/resumen", "Resumen visual"),
            ("talma", "/admin/talma/", "TALMA"),
            ("policia", "/admin/policia/", "POLICÍA"),
            ("staff", "/admin/personal", "Personal"),
            ("registro", "/admin/registro", "Registro"),
            ("mesero", "/restaurante/mesa", "Mesa"),
            ("caja", "/restaurante/caja", "Caja"),
            ("cocina", "/restaurante/cocina", "Cocina"),
            ("resumen", "/restaurante/resumen", "Resumen restaurante"),
        )
        visible_items = nav_items if is_admin else [item for item in nav_items if self.restaurant_allowed(employee, item[0])]
        links = "".join(
            f'<a class="{"active" if key == permission else ""}" href="{href}"'
            f'{" aria-current=\"page\"" if key == permission else ""}>{label}</a>'
            for key, href, label in visible_items
        )
        home = "/admin/dashboard" if is_admin or self.restaurant_allowed(employee, "dashboard") else (visible_items[0][1] if visible_items else "/admin")
        brand = "ADMINISTRACIÓN" if is_admin or any(key in {item[0] for item in visible_items} for key in ("dashboard", "personas", "resumen_visual", "talma", "policia", "staff")) else "RESTAURANTE"
        footer_link = '<a href="/admin/logout">Cerrar sesión</a>'
        content = f'<div class="admin-shell"><aside class="admin-sidebar"><a class="admin-brand" href="{home}"><span class="admin-brand-mark">U</span><span class="admin-brand-copy">URPICHA<small>{brand}</small></span></a><nav class="admin-tabs">{links}</nav><div class="admin-sidebar-footer">{footer_link}</div></aside><div class="admin-main">{body}</div></div>'
        styles = """<style>
.topbar{display:none}
.admin-shell{min-height:100vh;display:grid;grid-template-columns:256px minmax(0,1fr);background:#f3f5f8;color:#182b39}
.admin-sidebar{position:sticky;top:0;align-self:start;box-sizing:border-box;display:flex;flex-direction:column;gap:20px;height:100vh;overflow-y:auto;padding:24px 16px 18px;background:#142f3e;color:#f5f9fc;box-shadow:8px 0 24px rgba(15,39,52,.08)}
.admin-brand{display:flex;align-items:center;gap:11px;min-height:54px;padding:0 8px 16px;border-bottom:1px solid rgba(229,240,248,.16);color:#fff;text-decoration:none;font-size:16px;font-weight:850;letter-spacing:.055em}
.admin-brand-mark{display:grid;place-items:center;width:36px;height:36px;flex:0 0 36px;border-radius:11px;background:#1d637a;color:#fff;font-size:18px;font-weight:900;box-shadow:inset 0 0 0 1px rgba(255,255,255,.14)}
.admin-brand-copy{display:block;line-height:1.2}.admin-brand-copy small{display:block;margin-top:4px;color:#a9c0ca;font-size:9px;letter-spacing:.14em;font-weight:700}
.admin-main{min-width:0}.admin-sidebar .admin-tabs{display:flex;flex-direction:column;gap:5px;margin:0;padding:0;border:0;border-radius:0;background:transparent;box-shadow:none}
.admin-sidebar .admin-tabs a{display:flex;align-items:center;min-height:42px;padding:10px 12px;border-radius:9px;color:#e5eef4;text-decoration:none;font-size:14px;font-weight:650;transition:background .16s,color .16s}
.admin-sidebar .admin-tabs a:hover{background:#1d4052;color:#fff}.admin-sidebar .admin-tabs a.active{background:#2b5267;color:#fff;box-shadow:inset 3px 0 #66c1cc}
.admin-sidebar-footer{margin-top:auto;padding-top:13px;border-top:1px solid rgba(229,240,248,.16)}.admin-sidebar-footer a{display:flex;align-items:center;min-height:42px;padding:9px 12px;border-radius:9px;color:#d8e5ea;text-decoration:none;font-size:14px;font-weight:650}.admin-sidebar-footer a:hover{background:#1d4052;color:#fff}
.staff-content{max-width:1600px;margin:0 auto;padding:30px clamp(20px,3vw,44px) 48px}.staff-content>h1,.staff-content .admin-titlebar h1{margin:0;color:#182b39;font-size:clamp(25px,2.2vw,32px);letter-spacing:-.035em}.staff-content>h1+p{margin:6px 0 20px}.staff-content>.card{padding:22px 24px;margin-bottom:16px;border:1px solid #dfe6eb;border-radius:16px;box-shadow:0 5px 18px rgba(20,47,62,.05)}.staff-content .admin-titlebar{display:flex;align-items:center;gap:16px;margin:0 0 18px}.staff-content .admin-titlebar p{margin:6px 0 0;color:#607181}
.food-grid{display:grid;grid-template-columns:repeat(auto-fit,minmax(220px,1fr));gap:14px}.food-card{background:#fff;border:1px solid #dfe6eb;border-radius:14px;padding:18px}.order-line{display:grid;grid-template-columns:minmax(0,1fr) 120px auto;gap:10px;align-items:end;margin:10px 0}.order-line select,.order-line input{width:100%;box-sizing:border-box}.meal-line{grid-template-columns:minmax(0,1fr) minmax(0,1fr) 92px auto}.order-category{margin:18px 0;padding:18px;border:1px solid #e3e9ed;border-radius:14px;background:#fbfcfd}.order-category h2{margin:3px 0 8px;color:#203849}.order-category .muted{margin:4px 0 12px}.order-kicker{font-size:10px;font-weight:850;letter-spacing:.14em;color:#1d637a}.takeaway-choice{display:flex;align-items:center;gap:12px;margin:18px 0;padding:15px;border:1px solid #cfe1e8;border-radius:12px;background:#f1f8fa;cursor:pointer}.takeaway-choice input{width:20px;height:20px;flex:0 0 20px;margin:0}.takeaway-choice span,.takeaway-choice small{display:block}.takeaway-choice small{margin-top:3px;color:#607181;font-weight:400}.takeaway-badge{display:inline-block;margin-left:8px;padding:4px 8px;border-radius:7px;background:#eaf4f6;color:#1d637a;font-size:11px;vertical-align:middle}.kitchen-ticket{background:#fff;border:1px solid #dfe6eb;border-left:5px solid #1d637a;border-radius:14px;padding:18px;margin:12px 0;font-size:18px;box-shadow:0 4px 14px rgba(20,47,62,.05)}.kitchen-ticket h2{margin:0 0 10px}
@media(max-width:760px){.admin-shell{grid-template-columns:minmax(0,1fr);align-content:start}.admin-sidebar{position:static;height:auto;gap:12px;padding:12px 14px 10px}.admin-brand{min-height:42px;padding:0 7px 10px;font-size:15px}.admin-sidebar .admin-tabs{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:5px}.admin-sidebar .admin-tabs a{min-height:42px;padding:8px 10px;font-size:13px}.admin-sidebar-footer{margin-top:0;padding-top:7px}.admin-sidebar-footer a{min-height:40px;padding:7px 10px;font-size:13px}.staff-content{padding:20px 14px 32px}.staff-content>.card{padding:18px 16px}.staff-content .admin-titlebar{align-items:flex-start}.order-line,.meal-line{grid-template-columns:minmax(0,1fr) 92px;gap:8px}.meal-line>div:first-child{grid-column:1/-1}.order-line button{grid-column:1/-1}}
@media(max-width:420px){.admin-sidebar .admin-tabs{grid-template-columns:1fr}.order-line,.meal-line{grid-template-columns:minmax(0,1fr)}.meal-line>div:first-child{grid-column:auto}}
</style>"""
        self.send_html(page(title, content, styles + extra_head))

    def waiter_page(self, employee, query):
        today = today_iso()
        menu = get_public_menu(today)
        prices = get_restaurant_prices(menu)
        with db() as conn:
            tables = conn.execute("SELECT * FROM restaurant_tables WHERE active=1 ORDER BY CAST(table_number AS INTEGER),table_number").fetchall()
            extras = conn.execute("SELECT * FROM restaurant_extras WHERE active=1 AND category='extra' ORDER BY name COLLATE NOCASE").fetchall()
            beverages = conn.execute("SELECT * FROM restaurant_extras WHERE active=1 AND category='bebida' ORDER BY name COLLATE NOCASE").fetchall()
        table_options = "".join(f'<option>{esc(t["table_number"])}</option>' for t in tables) or '<option value="">No hay mesas activas</option>'
        entry_options = "".join(
            f'<option value="{"" if normalize_key(item["name"]) == "sin entrada" else item["id"]}">{esc(item["name"])}</option>'
            for item in menu["entrada"]
        )
        second_options = "".join(
            f'<option value="{"" if normalize_key(item["name"]) == "sin segundo" else item["id"]}">{esc(item["name"])}</option>'
            for item in menu["fondo"]
        )
        extra_options = '<option value="">Selecciona un extra</option>' + "".join(f'<option value="{item["id"]}">{esc(item["name"])} · S/ {float(item["price"] or 0):.2f}</option>' for item in extras)
        beverage_options = '<option value="">Selecciona una bebida</option>' + "".join(f'<option value="{item["id"]}">{esc(item["name"])} · S/ {float(item["price"] or 0):.2f}</option>' for item in beverages)
        menu_row = f'<div class="order-line meal-line"><div><label>Entrada</label><select name="menu_entrada">{entry_options}</select></div><div><label>Segundo</label><select name="menu_fondo">{second_options}</select></div><div><label>Cantidad</label><input name="menu_cantidad" type="number" min="1" max="30" value="1"></div><button type="button" class="btn small secondary remove-line">Quitar</button></div>'
        extra_row = f'<div class="order-line"><div><label>Extra</label><select name="extra_seleccion">{extra_options}</select></div><div><label>Cantidad</label><input name="extra_cantidad" type="number" min="1" max="30" value="1"></div><button type="button" class="btn small secondary remove-line">Quitar</button></div>'
        drink_row = f'<div class="order-line"><div><label>Bebida</label><select name="bebida_seleccion">{beverage_options}</select></div><div><label>Cantidad</label><input name="bebida_cantidad" type="number" min="1" max="30" value="1"></div><button type="button" class="btn small secondary remove-line">Quitar</button></div>'
        notice = '<div class="notice ok">Comanda enviada a cocina.</div>' if query.get("ok") else ""
        if query.get("error"):
            notice = f'<div class="notice error">{esc(query["error"])}</div>'
        body = f'''<main class="staff-content"><div class="admin-titlebar"><div><h1>Mesa</h1><p class="muted">Prepara la comanda para cada mesa · {esc(fecha_con_dia(today))}</p></div></div>{notice}
<form method="post" action="/restaurante/mesa" class="card waiter-order"><label>Mesa</label><select name="mesa" required>{table_options}</select>
<section class="order-category"><div><span class="order-kicker">OPCIÓN 1</span><h2>Menú del día</h2><p class="muted">Completo S/ {prices['menu']:.2f} · solo entrada S/ {prices['entry_only']:.2f} · solo segundo S/ {prices['second_only']:.2f}. Elige “Sin entrada” o “Sin segundo” para pedir solo una parte.</p></div><div id="menu-lines">{menu_row}</div><button type="button" class="btn secondary add-line" data-target="menu-lines">Añadir otra opción de menú</button></section>
<section class="order-category"><span class="order-kicker">OPCIÓN 2</span><h2>Extras</h2>{'<div id="extra-lines">'+extra_row+'</div><button type="button" class="btn secondary add-line" data-target="extra-lines">Añadir otro extra</button>' if extras else '<p class="muted">No hay extras disponibles. Caja puede agregarlos.</p>'}</section>
<section class="order-category"><span class="order-kicker">OPCIÓN 3</span><h2>Bebidas</h2>{'<div id="drink-lines">'+drink_row+'</div><button type="button" class="btn secondary add-line" data-target="drink-lines">Añadir otra bebida</button>' if beverages else '<p class="muted">No hay bebidas disponibles. Caja puede agregarlas.</p>'}</section>
<label class="takeaway-choice"><input type="checkbox" name="para_llevar" value="1"><span><b>Para llevar</b><small>Se aplicará el recargo según el tipo de menú elegido.</small></span></label><button type="submit">Enviar comanda</button></form></main>
<script>
(()=>{{document.querySelectorAll('.add-line').forEach(button=>button.addEventListener('click',()=>{{const list=document.getElementById(button.dataset.target);const row=list.querySelector('.order-line').cloneNode(true);row.querySelectorAll('select').forEach(s=>s.selectedIndex=0);row.querySelectorAll('input').forEach(i=>i.value=1);list.appendChild(row);}}));document.querySelector('.waiter-order').addEventListener('click',event=>{{if(!event.target.classList.contains('remove-line'))return;const row=event.target.closest('.order-line'),list=row.parentElement;if(list.querySelectorAll('.order-line').length>1)row.remove();else{{row.querySelectorAll('select').forEach(s=>s.selectedIndex=0);row.querySelectorAll('input').forEach(i=>i.value=1);}}}});}})();
</script>'''
        self.restaurant_shell("Mesa", body, employee, "mesero")

    def save_restaurant_order(self, employee):
        form = self.read_form()
        table = form.get("mesa", "").strip()
        today = today_iso()
        menu = get_public_menu(today)
        prices = get_restaurant_prices(menu)
        takeaway = form.get("para_llevar") in ("1", "on", "true")

        def values(key):
            if key not in form:
                return []
            raw = form.get(key, "")
            return raw.split(",")

        entry_ids, second_ids = values("menu_entrada"), values("menu_fondo")
        menu_quantities = values("menu_cantidad")
        if not (len(entry_ids) == len(second_ids) == len(menu_quantities)) or len(entry_ids) > 30:
            self.redirect(f"/restaurante/mesa?{urlencode({'error':'Revisa las opciones y cantidades del menú.'})}")
            return
        extra_ids, extra_quantities = values("extra_seleccion"), values("extra_cantidad")
        drink_ids, drink_quantities = values("bebida_seleccion"), values("bebida_cantidad")
        if len(extra_ids) != len(extra_quantities) or len(drink_ids) != len(drink_quantities):
            self.redirect(f"/restaurante/mesa?{urlencode({'error':'Revisa las selecciones y cantidades de extras y bebidas.'})}")
            return

        with db() as conn:
            active = conn.execute("SELECT 1 FROM restaurant_tables WHERE table_number=? AND active=1", (table,)).fetchone()
            if not active:
                self.redirect(f"/restaurante/mesa?{urlencode({'error':'Selecciona una mesa activa.'})}")
                return
            items = []
            for entry_id, second_id, raw_quantity in zip(entry_ids, second_ids, menu_quantities):
                if not entry_id and not second_id:
                    continue
                try:
                    quantity = int(raw_quantity)
                    if not 1 <= quantity <= 30:
                        raise ValueError
                except (TypeError, ValueError):
                    self.redirect(f"/restaurante/mesa?{urlencode({'error':'La cantidad debe estar entre 1 y 30.'})}")
                    return
                entry = conn.execute("SELECT name FROM menu_items WHERE id=? AND menu_date=? AND category='entrada' AND active=1", (entry_id, today)).fetchone() if entry_id else None
                second = conn.execute("SELECT name FROM menu_items WHERE id=? AND menu_date=? AND category='fondo' AND active=1", (second_id, today)).fetchone() if second_id else None
                if (entry_id and not entry) or (second_id and not second):
                    self.redirect(f"/restaurante/mesa?{urlencode({'error':'Una opción ya no pertenece al menú de hoy.'})}")
                    return
                if entry and second:
                    kind, price = "Menú", prices["menu"]
                    items.append(("extra", MENU_SALE_MARKER, quantity, price))
                    items.append(("entrada", MENU_ENTRY_DETAIL_PREFIX + entry["name"], quantity, 0.0))
                    items.append(("fondo", MENU_SECOND_DETAIL_PREFIX + second["name"], quantity, 0.0))
                elif entry:
                    kind, price = "Solo entrada", prices["entry_only"]
                    items.append(("entrada", entry["name"], quantity, price))
                else:
                    kind, price = "Solo segundo", prices["second_only"]
                    items.append(("fondo", second["name"], quantity, price))
                if takeaway:
                    fee_key = "takeaway_menu" if entry and second else "takeaway_entry" if entry else "takeaway_second"
                    if prices[fee_key] > 0:
                        items.append(("extra", f"Recargo para llevar · {kind}", quantity, prices[fee_key]))

            for source, ids, quantities, category in (
                ("extra", extra_ids, extra_quantities, "extra"),
                ("bebida", drink_ids, drink_quantities, "bebida"),
            ):
                for raw_id, raw_quantity in zip(ids, quantities):
                    if not raw_id:
                        continue
                    try:
                        item_id, quantity = int(raw_id), int(raw_quantity)
                        if not 1 <= quantity <= 30:
                            raise ValueError
                    except (TypeError, ValueError):
                        self.redirect(f"/restaurante/mesa?{urlencode({'error':'Hay una selección o cantidad inválida.'})}")
                        return
                    item = conn.execute("SELECT name,price FROM restaurant_extras WHERE id=? AND active=1 AND category=?", (item_id, category)).fetchone()
                    if not item:
                        self.redirect(f"/restaurante/mesa?{urlencode({'error':f'Ese {source} ya no está disponible.'})}")
                        return
                    items.append((category, item["name"], quantity, float(item["price"] or 0)))
            if not items:
                self.redirect(f"/restaurante/mesa?{urlencode({'error':'Añade un menú, extra o bebida a la comanda.'})}")
                return
            cursor = conn.execute(
                "INSERT INTO restaurant_orders(table_number,order_date,created_at,created_by,takeaway) VALUES(?,?,?,?,?)",
                (table, today, now_iso(), employee["display_name"], int(takeaway)),
            )
            conn.executemany(
                "INSERT INTO restaurant_order_items(order_id,category,item_name,quantity,unit_price) VALUES(?,?,?,?,?)",
                [(cursor.lastrowid, category, name, quantity, price) for category, name, quantity, price in items],
            )
            item_summary = ", ".join(
                f"{quantity} × {name.removeprefix(MENU_ENTRY_DETAIL_PREFIX).removeprefix(MENU_SECOND_DETAIL_PREFIX)}"
                for category, name, quantity, price in items if name != MENU_SALE_MARKER
            )
            self.record_restaurant_event(
                conn, employee, "Comanda creada",
                f"Comanda #{cursor.lastrowid} de mesa {table} creada" + (" para llevar" if takeaway else "") + f". {item_summary}.",
            )
        self.redirect("/restaurante/mesa?ok=1")

    def cashier_page(self, employee, query):
        today = today_iso()
        menu = get_public_menu(today)
        prices = get_restaurant_prices(menu)
        with db() as conn:
            items = conn.execute("SELECT * FROM restaurant_extras WHERE active=1 ORDER BY category,name COLLATE NOCASE").fetchall()
            orders = conn.execute("SELECT id,table_number,created_at,status,takeaway,paid,(SELECT COALESCE(SUM(quantity*unit_price),0) FROM restaurant_order_items i WHERE i.order_id=o.id) total FROM restaurant_orders o WHERE order_date=? ORDER BY id DESC", (today,)).fetchall()
        price_labels = {"menu":"Menú completo", "entry_only":"Solo entrada", "second_only":"Solo segundo", "takeaway_menu":"Recargo para llevar · menú", "takeaway_entry":"Recargo para llevar · solo entrada", "takeaway_second":"Recargo para llevar · solo segundo"}
        price_inputs = "".join(f'<label class="price-setting">{label}<span><b>S/</b><input name="precio_config|{key}" type="number" min="0" max="10000" step="0.10" value="{prices[key]:.2f}" required></span></label>' for key,label in price_labels.items())
        item_inputs = "".join(f'<div class="price-item"><label>{esc(item["name"])}</label><select name="extra_category|{item["id"]}" aria-label="Tipo de {esc(item["name"])}"><option value="extra" {"selected" if item["category"]=="extra" else ""}>Extra</option><option value="bebida" {"selected" if item["category"]=="bebida" else ""}>Bebida</option></select><span><b>S/</b><input name="extra_price|{item["id"]}" type="number" min="0" max="10000" step="0.10" value="{float(item["price"] or 0):.2f}" required></span></div>' for item in items) or '<p class="muted">Aún no hay extras ni bebidas cargados.</p>'
        rows = "".join(
            f'''<tr><td>Mesa {esc(order["table_number"])}</td><td>{esc(order["created_at"][11:16])}</td><td>{"Para llevar" if order["takeaway"] else "En mesa"}</td><td>S/ {float(order["total"]):.2f}</td><td><span class="payment-state {"is-paid" if order["paid"] else "is-pending"}">{"Pagado" if order["paid"] else "Pendiente"}</span></td><td>{esc(order["status"])}</td><td><div class="actions order-actions"><form method="post" action="/restaurante/caja/pagado"><input type="hidden" name="id" value="{order["id"]}"><button class="btn small {"secondary" if order["paid"] else ""}">{"Marcar pendiente" if order["paid"] else "Marcar pagado"}</button></form><form method="post" action="/restaurante/caja/eliminar" onsubmit="return confirm('¿Eliminar esta comanda? Si sigue pendiente, también se quitará de Cocina.');"><input type="hidden" name="id" value="{order["id"]}"><button class="btn small danger">Eliminar</button></form></div></td></tr>'''
            for order in orders
        ) or '<tr><td colspan="7">Sin comandas.</td></tr>'
        notice = '<div class="notice ok">Precios y productos guardados.</div>' if query.get("ok") else ""
        if query.get("pago"):
            notice = '<div class="notice ok">Estado de pago actualizado.</div>'
        elif query.get("eliminado"):
            notice = '<div class="notice ok">Comanda eliminada. Si estaba pendiente, ya no aparece en Cocina.</div>'
        if query.get("error"):
            notice = f'<div class="notice error">{esc(query["error"])}</div>'
        body=f'''<main class="staff-content"><div class="admin-titlebar"><div><h1>Caja</h1><p class="muted">Configura los precios del menú, extras y bebidas.</p></div></div>{notice}
<section class="card"><h2>Precios del menú</h2><p class="muted">Define el precio del menú completo y de cada opción cuando se pide solo una parte. Configura también el recargo para llevar.</p><form method="post" action="/restaurante/caja"><div class="price-settings-grid">{price_inputs}</div><button>Guardar precios del menú</button></form></section>
<section class="card"><h2>Extras y bebidas</h2><p class="muted">Ajusta cada precio o cambia su tipo. Los cambios se aplican a nuevas comandas.</p><form method="post" action="/restaurante/caja">{item_inputs}<button>Guardar extras y bebidas</button></form></section>
<section class="card"><h2>Añadir producto</h2><form method="post" action="/restaurante/caja" class="actions add-product"><div><label>Nombre</label><input name="extra_nombre" maxlength="80" required placeholder="Gaseosa, agua, postre..."></div><div><label>Tipo</label><select name="extra_categoria"><option value="extra">Extra</option><option value="bebida">Bebida</option></select></div><div><label>Precio (S/)</label><input name="extra_precio" type="number" min="0" max="10000" step="0.10" required placeholder="5.00"></div><button>Añadir producto</button></form></section>
<section class="card"><h2>Comandas del día</h2><div class="table-wrap"><table><thead><tr><th>Mesa</th><th>Hora</th><th>Entrega</th><th>Total</th><th>Pago</th><th>Preparación</th><th>Acciones</th></tr></thead><tbody>{rows}</tbody></table></div></section></main>'''
        extra = '''<style>
.price-settings-grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:12px;margin:16px 0 20px}.price-setting{display:grid;gap:6px;padding:14px;border:1px solid #e3e9ed;border-radius:12px;background:#f8fafb;font-size:13px;font-weight:700}.price-setting span,.price-item span{display:flex;align-items:center;gap:6px}.price-setting input,.price-item input{min-width:0;width:100%;box-sizing:border-box}.price-item{display:grid;grid-template-columns:minmax(150px,1fr) minmax(110px,180px) minmax(120px,180px);gap:12px;align-items:center;margin:9px 0;padding:10px 12px;border:1px solid #e6ebef;border-radius:10px}.price-item label{margin:0}.price-item select{width:100%;box-sizing:border-box}.add-product{align-items:end}.add-product>div{flex:1;min-width:150px}.add-product input,.add-product select{width:100%;box-sizing:border-box}@media(max-width:760px){.price-settings-grid{grid-template-columns:repeat(2,minmax(0,1fr))}.price-item{grid-template-columns:1fr 1fr}.price-item label{grid-column:1/-1}}@media(max-width:480px){.price-settings-grid,.price-item{grid-template-columns:1fr}.price-item label{grid-column:auto}}
.order-actions{align-items:center;gap:6px;flex-wrap:nowrap}.order-actions form{margin:0}.payment-state{display:inline-block;padding:5px 9px;border-radius:999px;font-size:12px;font-weight:750;white-space:nowrap}.payment-state.is-paid{background:#e8f5ee;color:#24704f}.payment-state.is-pending{background:#fff3e8;color:#9a5311}.btn.danger{background:#b42318;color:#fff}.btn.danger:hover{background:#912018}@media(max-width:900px){.order-actions{align-items:stretch;flex-direction:column;min-width:125px}.order-actions button{width:100%}}
</style>'''
        self.restaurant_shell("Caja", body, employee, "caja", extra)

    def save_restaurant_prices(self, employee):
        form = self.read_form()
        changes = []
        with db() as conn:
            for key in RESTAURANT_PRICE_KEYS:
                raw = form.get(f"precio_config|{key}")
                if raw is None:
                    continue
                try:
                    price = round(float(raw), 2)
                except (TypeError, ValueError):
                    self.redirect(f"/restaurante/caja?{urlencode({'error':'Hay un precio del menú inválido.'})}")
                    return
                if not 0 <= price <= 10000:
                    self.redirect(f"/restaurante/caja?{urlencode({'error':'Los precios deben estar entre S/ 0 y S/ 10 000.'})}")
                    return
                setting_key = f"restaurant_price_{key}"
                previous = conn.execute("SELECT setting_value FROM restaurant_app_settings WHERE setting_key=?", (setting_key,)).fetchone()
                if previous and float(previous["setting_value"]) != price:
                    changes.append(f"{key}: S/ {float(previous['setting_value']):.2f} → S/ {price:.2f}")
                conn.execute("INSERT INTO restaurant_app_settings(setting_key,setting_value) VALUES(?,?) ON CONFLICT(setting_key) DO UPDATE SET setting_value=excluded.setting_value", (setting_key, f"{price:.2f}"))
            for key, value in form.items():
                if key.startswith("extra_price|"):
                    try:
                        ident = int(key.split("|",1)[1]); price = round(float(value),2)
                    except (ValueError, TypeError):
                        continue
                    if 0 <= price <= 10000:
                        category = form.get(f"extra_category|{ident}", "extra")
                        if category in ("extra", "bebida"):
                            previous = conn.execute("SELECT name,price,category FROM restaurant_extras WHERE id=? AND active=1", (ident,)).fetchone()
                            if previous and (float(previous["price"] or 0) != price or previous["category"] != category):
                                changes.append(f"{previous['name']}: S/ {float(previous['price'] or 0):.2f} → S/ {price:.2f}; tipo {category}")
                            conn.execute("UPDATE restaurant_extras SET price=?,category=? WHERE id=? AND active=1", (price,category,ident))
            extra_name = form.get("extra_nombre", "").strip()
            if extra_name:
                try:
                    extra_price = round(float(form.get("extra_precio", "")), 2)
                except (ValueError, TypeError):
                    self.redirect(f"/restaurante/caja?{urlencode({'error':'Ingresa un precio válido para el producto.'})}")
                    return
                category = form.get("extra_categoria", "extra")
                if category not in ("extra", "bebida") or not 0 <= extra_price <= 10000:
                    self.redirect(f"/restaurante/caja?{urlencode({'error':'Revisa el tipo y el precio del producto.'})}")
                    return
                existing = conn.execute("SELECT id FROM restaurant_extras WHERE lower(name)=lower(?)", (extra_name,)).fetchone()
                if existing:
                    previous = conn.execute("SELECT price,category FROM restaurant_extras WHERE id=?", (existing["id"],)).fetchone()
                    if float(previous["price"] or 0) != extra_price or previous["category"] != category or not conn.execute("SELECT active FROM restaurant_extras WHERE id=?", (existing["id"],)).fetchone()["active"]:
                        changes.append(f"{extra_name}: actualizado a S/ {extra_price:.2f} ({category})")
                    conn.execute("UPDATE restaurant_extras SET price=?,category=?,active=1 WHERE id=?", (extra_price,category,existing["id"]))
                else:
                    conn.execute("INSERT INTO restaurant_extras(name,price,category,created_at) VALUES(?,?,?,?)", (extra_name,extra_price,category,now_iso()))
                    changes.append(f"Producto {extra_name} agregado: S/ {extra_price:.2f} ({category})")
            if changes:
                self.record_restaurant_event(conn, employee, "Precios o productos actualizados", "; ".join(changes))
        self.redirect("/restaurante/caja?ok=1")

    def toggle_restaurant_order_paid(self, employee):
        order_id = self.read_form().get("id", "")
        if not order_id.isdigit():
            self.redirect(f"/restaurante/caja?{urlencode({'error':'Comanda no válida.'})}")
            return
        with db() as conn:
            existing = conn.execute(
                "SELECT paid FROM restaurant_orders WHERE id=? AND order_date=?", (int(order_id), today_iso())
            ).fetchone()
            if not existing:
                self.redirect(f"/restaurante/caja?{urlencode({'error':'No se encontró la comanda de hoy.'})}")
                return
            new_paid = 0 if existing["paid"] else 1
            order = conn.execute("SELECT table_number FROM restaurant_orders WHERE id=?", (int(order_id),)).fetchone()
            conn.execute("UPDATE restaurant_orders SET paid=? WHERE id=?", (new_paid, int(order_id)))
            self.record_restaurant_event(conn, employee, "Pago actualizado",
                                         f"Comanda #{order_id} de mesa {order['table_number']}: {('marcada pagada' if new_paid else 'marcada pendiente')}.")
        self.redirect("/restaurante/caja?pago=actualizado")

    def delete_restaurant_order(self, employee):
        order_id = self.read_form().get("id", "")
        if not order_id.isdigit():
            self.redirect(f"/restaurante/caja?{urlencode({'error':'Comanda no válida.'})}")
            return
        with db() as conn:
            order = conn.execute("SELECT table_number FROM restaurant_orders WHERE id=? AND order_date=?", (int(order_id), today_iso())).fetchone()
            if not order:
                self.redirect(f"/restaurante/caja?{urlencode({'error':'No se encontró la comanda de hoy.'})}")
                return
            self.record_restaurant_event(conn, employee, "Comanda eliminada",
                                         f"Comanda #{order_id} de mesa {order['table_number']} eliminada. Se quitó de Cocina si seguía pendiente.")
            cursor = conn.execute(
                "DELETE FROM restaurant_orders WHERE id=? AND order_date=?", (int(order_id), today_iso())
            )
            if cursor.rowcount != 1:
                self.redirect(f"/restaurante/caja?{urlencode({'error':'No se encontró la comanda de hoy.'})}")
                return
        self.redirect("/restaurante/caja?eliminado=1")

    def kitchen_page(self, employee, query):
        with db() as conn:
            orders=conn.execute("SELECT o.id,o.table_number,o.takeaway,i.category,i.item_name,i.quantity FROM restaurant_orders o JOIN restaurant_order_items i ON i.order_id=o.id WHERE o.order_date=? AND o.status='abierta' ORDER BY o.id,i.category,i.id",(today_iso(),)).fetchall()
        grouped={}
        for r in orders:
            order=grouped.setdefault(r["id"],{"mesa":r["table_number"],"takeaway":bool(r["takeaway"]),"entrada":[],"fondo":[],"adicionales":[]})
            item_name = r["item_name"]
            if item_name == MENU_SALE_MARKER or item_name.startswith("Recargo para llevar"):
                continue
            if item_name.startswith(MENU_ENTRY_DETAIL_PREFIX):
                key, item_name = "entrada", item_name[len(MENU_ENTRY_DETAIL_PREFIX):]
            elif item_name.startswith(MENU_SECOND_DETAIL_PREFIX):
                key, item_name = "fondo", item_name[len(MENU_SECOND_DETAIL_PREFIX):]
            else:
                key = r["category"] if r["category"] in ("entrada","fondo") else "adicionales"
            order[key].append(f'{r["quantity"]} × {esc(item_name)}')
        tickets="".join(f'<article class="kitchen-ticket"><h2>Mesa {esc(o["mesa"])} {"<span class=\"takeaway-badge\">PARA LLEVAR</span>" if o["takeaway"] else ""}</h2><div>Entradas: {", ".join(o["entrada"]) or "—"}</div><div>Segundos: {", ".join(o["fondo"]) or "—"}</div>{"<div>Extras y bebidas: "+", ".join(o["adicionales"])+"</div>" if o["adicionales"] else ""}<form method="post" action="/restaurante/cocina"><input type="hidden" name="id" value="{oid}"><button>Marcar listo</button></form></article>' for oid,o in grouped.items()) or '<div class="card">No hay comandas pendientes.</div>'
        body=f'<main class="staff-content"><h1>Cocina</h1><p class="muted">Comandas pendientes · se actualiza automáticamente.</p>{tickets}</main>'
        self.restaurant_shell("Cocina",body,employee,"cocina", '<meta http-equiv="refresh" content="8">')

    def restaurant_summary_page(self, employee):
        today = today_iso()
        with db() as conn:
            status = conn.execute(
                "SELECT status,COUNT(*) AS qty FROM restaurant_orders WHERE order_date=? GROUP BY status",
                (today,),
            ).fetchall()
            item_records = conn.execute(
                """SELECT i.order_id,i.category,i.item_name,i.quantity,i.unit_price
                   FROM restaurant_order_items i JOIN restaurant_orders o ON o.id=i.order_id
                   WHERE o.order_date=? ORDER BY o.id,i.id""",
                (today,),
            ).fetchall()
            total_orders = conn.execute("SELECT COUNT(*) FROM restaurant_orders WHERE order_date=?", (today,)).fetchone()[0]
            sales = conn.execute(
                """SELECT COALESCE(SUM(i.quantity*i.unit_price),0)
                   FROM restaurant_order_items i JOIN restaurant_orders o ON o.id=i.order_id
                   WHERE o.order_date=?""", (today,),
            ).fetchone()[0]
        status_counts = {row["status"]: int(row["qty"]) for row in status}
        grouped_orders = {}
        for item in item_records:
            grouped_orders.setdefault(item["order_id"], []).append(item)
        sales_by_item = {}

        def add_summary_item(category, name, quantity, total):
            key = (category, name)
            current = sales_by_item.setdefault(key, {"category": category, "item_name": name, "qty": 0, "total": 0.0})
            current["qty"] += int(quantity)
            current["total"] += float(total or 0)

        for order_items in grouped_orders.values():
            menu_markers = [item for item in order_items if item["item_name"] == MENU_SALE_MARKER]
            entry_items = [item for item in order_items if item["category"] == "entrada" and not item["item_name"].startswith(MENU_ENTRY_DETAIL_PREFIX)]
            second_items = [item for item in order_items if item["category"] == "fondo" and not item["item_name"].startswith(MENU_SECOND_DETAIL_PREFIX)]
            is_legacy_menu = (
                not menu_markers and entry_items and second_items
                and all(float(item["unit_price"] or 0) == 0 for item in second_items)
                and sum(int(item["quantity"]) for item in entry_items) == sum(int(item["quantity"]) for item in second_items)
                and sum(int(item["quantity"]) * float(item["unit_price"] or 0) for item in entry_items) > 0
            )
            if menu_markers:
                add_summary_item("menu", "Menú del día", sum(int(item["quantity"]) for item in menu_markers),
                                 sum(int(item["quantity"]) * float(item["unit_price"] or 0) for item in menu_markers))
            elif is_legacy_menu:
                add_summary_item("menu", "Menú del día", sum(int(item["quantity"]) for item in entry_items),
                                 sum(int(item["quantity"]) * float(item["unit_price"] or 0) for item in entry_items))
            for item in order_items:
                if item["item_name"] == MENU_SALE_MARKER or item["item_name"].startswith((MENU_ENTRY_DETAIL_PREFIX, MENU_SECOND_DETAIL_PREFIX)):
                    continue
                if is_legacy_menu and item in entry_items + second_items:
                    continue
                add_summary_item(item["category"], item["item_name"], item["quantity"], int(item["quantity"]) * float(item["unit_price"] or 0))
        item_rows = "".join(
            f'<tr><td>{"Menú" if row["category"] == "menu" else "Entrada" if row["category"] == "entrada" else "Bebida" if row["category"] == "bebida" else "Extra" if row["category"] == "extra" else "Segundo"}</td><td>{esc(row["item_name"])}</td><td>S/ {float(row["total"] or 0) / int(row["qty"]):.2f}</td><td>{int(row["qty"])}</td><td>S/ {float(row["total"] or 0):.2f}</td></tr>'
            for row in sorted(sales_by_item.values(), key=lambda row: (row["category"], row["item_name"].casefold()))
        ) or '<tr><td colspan="5">Aún no hay comandas.</td></tr>'
        body = f'''<main class="staff-content"><h1>Resumen del día</h1><p class="muted">{esc(fecha_con_dia(today))}</p>
<div class="grid grid3"><div class="stat">Comandas<b>{total_orders}</b></div><div class="stat">Pendientes<b>{status_counts.get("abierta", 0)}</b></div><div class="stat">Total registrado<b>S/ {float(sales or 0):.2f}</b></div></div>
<section class="card"><h2>Ventas por tipo</h2><div class="table-wrap"><table><thead><tr><th>Tipo</th><th>Detalle</th><th>Precio c/u</th><th>Cantidad</th><th>Total</th></tr></thead><tbody>{item_rows}</tbody></table></div></section></main>'''
        self.restaurant_shell("Resumen", body, employee, "resumen")

    def update_restaurant_order_status(self, employee):
        order_id = self.read_form().get("id", "")
        with db() as conn:
            order = conn.execute("SELECT table_number FROM restaurant_orders WHERE id=? AND status='abierta'", (order_id,)).fetchone()
            cursor = conn.execute("UPDATE restaurant_orders SET status='lista' WHERE id=? AND status='abierta'", (order_id,))
            if cursor.rowcount and order:
                self.record_restaurant_event(conn, employee, "Comanda lista", f"Comanda #{order_id} de mesa {order['table_number']} marcada como lista en Cocina.")
        self.redirect("/restaurante/cocina")

    def admin_dashboard(self, query: dict[str, str]) -> None:
        selected_date = query.get("fecha", today_iso())
        try:
            datetime.strptime(selected_date, "%Y-%m-%d")
        except ValueError:
            selected_date = today_iso()
        selected_company = query.get("empresa", "")
        with db() as conn:
            companies = conn.execute(
                """SELECT * FROM companies
                   ORDER BY CASE slug
                       WHEN 'liderman' THEN 1
                       WHEN 'aeropuerto' THEN 2
                       WHEN 'talma' THEN 3
                       WHEN 'policia' THEN 4
                       ELSE 5
                   END, name"""
            ).fetchall()
            filters = ["o.order_date=?"]
            args: list[object] = [selected_date]
            if selected_company.isdigit():
                filters.append("o.company_id=?")
                args.append(int(selected_company))
            orders = conn.execute(
                f"""SELECT o.*, c.name AS company_name FROM orders o
                    JOIN companies c ON c.id=o.company_id
                    WHERE {' AND '.join(filters)} ORDER BY o.created_at DESC, o.id DESC""",
                args,
            ).fetchall()
            total_today = conn.execute("SELECT COUNT(*) FROM orders WHERE order_date=?", (selected_date,)).fetchone()[0]
            company_total = conn.execute("SELECT COUNT(*) FROM companies WHERE active=1").fetchone()[0]
            entry_summary = conn.execute(
                "SELECT entry_item, COUNT(*) qty FROM orders WHERE order_date=? GROUP BY entry_item ORDER BY qty DESC, entry_item",
                (selected_date,),
            ).fetchall()
            main_summary = conn.execute(
                "SELECT main_item, COUNT(*) qty FROM orders WHERE order_date=? GROUP BY main_item ORDER BY qty DESC, main_item",
                (selected_date,),
            ).fetchall()
        menu = get_menu(selected_date)
        entries_text = "\n".join(r["name"] for r in menu["entrada"] if normalize_key(r["name"]) != "sin entrada")
        mains_text = "\n".join(r["name"] for r in menu["fondo"] if normalize_key(r["name"]) != "sin segundo")
        entry_menu_view = "".join(f"<li>{esc(r['name'])}</li>" for r in menu["entrada"]) or "<li><span class='muted'>No hay entradas publicadas para este día.</span></li>"
        main_menu_view = "".join(f"<li>{esc(r['name'])}</li>" for r in menu["fondo"]) or "<li><span class='muted'>No hay platos de fondo publicados para este día.</span></li>" 
        host = self.headers.get("Host", f"localhost:{PORT}")
        scheme = "https" if self.headers.get("X-Forwarded-Proto") == "https" else "http"

        company_options = '<option value="">Todas</option>' + "".join(
            f'<option value="{c["id"]}" {"selected" if str(c["id"])==selected_company else ""}>{esc(c["name"])}</option>' for c in companies
        )
        company_rows = "".join(
            f"""<tr><td>{esc(c['name'])}</td><td><code>{esc(scheme)}://{esc(host)}/empresa/{esc(c['slug'])}?token={esc(c['token'])}</code></td>
<td>{'Activa' if c['active'] else 'Inactiva'}</td><td><form method="post" action="/admin/empresa/toggle"><input type="hidden" name="id" value="{c['id']}"><button class="btn small secondary">{'Desactivar' if c['active'] else 'Activar'}</button></form></td></tr>"""
            for c in companies
        ) or '<tr><td colspan="4">No hay empresas.</td></tr>'
        order_rows = "".join(
            f"""<tr><td>{esc(o['company_name'])}</td><td>{esc(o['dni']) if o['company_name'].lower() == 'talma' and o['dni'] else '—'}</td><td>{esc(o['employee_name'])}</td><td>{esc(o['area'])}</td><td>{esc(o['entry_item'])}</td><td>{esc(o['main_item'])}</td><td>{esc(o['delivery_type'])}</td><td>{esc(o['notes'])}</td><td>{esc(o['created_at'][11:16])}</td>
<td><form method="post" action="/admin/pedido/eliminar" onsubmit="return confirm('¿Eliminar pedido?')"><input type="hidden" name="id" value="{o['id']}"><input type="hidden" name="fecha" value="{esc(selected_date)}"><button class="btn small danger">Eliminar</button></form></td></tr>"""
            for o in orders
        ) or '<tr><td colspan="10">No hay pedidos para el filtro seleccionado.</td></tr>'
        entry_rows = "".join(f"<li>{esc(r['entry_item'])}: <b>{r['qty']}</b></li>" for r in entry_summary) or "<li>Sin pedidos</li>"
        main_rows = "".join(f"<li>{esc(r['main_item'])}: <b>{r['qty']}</b></li>" for r in main_summary) or "<li>Sin pedidos</li>"
        export_params = urlencode({"fecha": selected_date, "empresa": selected_company})
        if query.get("ok"):
            notice = f'<div class="notice ok"> Menú guardado correctamente para <b>{esc(selected_date)}</b>. Se volvió a leer desde la base de datos para comprobar que quedó almacenado.</div>'
        elif query.get("menu_error"):
            notice = f'<div class="notice error">{esc(query["menu_error"])}</div>'
        else:
            notice = ""

        dashboard_links = [
            ("dashboard", "/admin/dashboard", "Dashboard"),
            ("personas", "/admin/personas", "Personas y consumo"),
            ("resumen_visual", "/admin/resumen", "Resumen visual"),
            ("talma", "/admin/talma/", "TALMA"),
            ("policia", "/admin/policia/", "POLICÍA"),
            ("staff", "/admin/personal", "Personal"),
            ("mesero", "/restaurante/mesa", "Mesa"),
            ("caja", "/restaurante/caja", "Caja"),
            ("cocina", "/restaurante/cocina", "Cocina"),
            ("resumen", "/restaurante/resumen", "Resumen restaurante"),
        ]
        if not self.is_admin():
            dashboard_links = [item for item in dashboard_links if self._has_permission(item[0])]
        dashboard_nav = "".join(
            f'<a class="{"active" if key == "dashboard" else ""}" href="{href}"'
            f'{" aria-current=\"page\"" if key == "dashboard" else ""}>{label}</a>'
            for key, href, label in dashboard_links
        )

        body = f"""
<div class="admin-shell">
<aside class="admin-sidebar no-print">
  <a class="admin-brand" href="/admin/dashboard" aria-label="Urpicha, ir al dashboard"><span class="admin-brand-mark">U</span><span class="admin-brand-copy">URPICHA<small>ADMINISTRACIÓN</small></span></a>
  <nav class="admin-tabs" aria-label="Navegación de administración">{dashboard_nav}</nav>
  <div class="admin-sidebar-footer"><a href="/admin/logout"><span aria-hidden="true">↪</span><span>Cerrar sesión</span></a></div>
</aside>
<div class="admin-main">
<main class="admin-dashboard">
<div class="admin-titlebar no-print"><div><h1>Resumen</h1><p class="muted">Panel de gestión de pedidos y menú</p></div></div>
{notice}
<div class="grid grid3 admin-kpis">
<div class="stat">Pedidos del día<b>{total_today}</b></div><div class="stat">Empresas activas<b>{company_total}</b></div><div class="stat">Fecha seleccionada<b style="font-size:18px">{esc(selected_date)}</b></div>
</div>
<div class="card no-print admin-operations">
<h2>Gestión de pedidos</h2>
<p class="muted">Configura el horario, reabre pedidos después del cierre sin cambiar la hora configurada o registra un pedido manual.</p>
<div class="actions">
<a class="btn secondary" href="/admin/pedidos/configuracion">Configurar hora de cierre</a>
<form method="post" action="/admin/pedidos/reabrir" style="display:inline"><button type="submit">Abrir pedidos ahora</button></form>
<a class="btn" href="/admin/pedidos/manual">Ingresar pedido manual</a>
</div>
</div>

<div class="card no-print admin-menu-query">
<h2> Consultar menú de cualquier día</h2>
<form method="get" action="/admin/dashboard" class="actions" style="align-items:end;gap:12px;flex-wrap:wrap">
  <div>
    <label>Selecciona una fecha</label>
    <input type="date" name="fecha" value="{esc(selected_date)}" required>
  </div>
  <input type="hidden" name="empresa" value="{esc(selected_company)}">
  <button type="submit">Ver menú</button>
</form>
<div class="grid grid2" style="margin-top:14px">
  <div>
    <h3>Entradas — {esc(fecha_con_dia(selected_date))}</h3>
    <ul>{entry_menu_view}</ul>
  </div>
  <div>
    <h3>Platos de fondo — {esc(fecha_con_dia(selected_date))}</h3>
    <ul>{main_menu_view}</ul>
  </div>
</div>
<p class="muted" style="margin-bottom:0">Al cambiar la fecha y pulsar <b>Ver menú</b>, se carga directamente el menú guardado para ese día desde la base de datos.</p>
</div>

<div class="card no-print admin-menu-editor">
<h2>Menú diario</h2>
<form method="post" action="/admin/menu">
<div class="grid grid2"><div><label>Fecha</label><input type="date" name="fecha" value="{esc(selected_date)}" required></div><div><p class="muted">Escriba un plato por línea. Al guardar, reemplaza el menú de esa fecha.</p></div></div>
<div class="grid grid2"><div><label>Entradas</label><div class="menu-required-option">✓ Sin entrada <small>Opción permanente · no se puede eliminar</small></div><textarea name="entradas" required>{esc(entries_text)}</textarea></div><div><label>Platos de fondo</label><div class="menu-required-option">✓ Sin segundo <small>Opción permanente · no se puede eliminar</small></div><textarea name="fondos" required>{esc(mains_text)}</textarea></div></div>
<button>Guardar menú de esta fecha</button>
</form>
<div class="notice" style="margin-top:10px">
  <b>Menú cargado para {esc(selected_date)}</b><br>
  Entradas guardadas: <b>{len(menu["entrada"])}</b> · Platos de fondo guardados: <b>{len(menu["fondo"])}</b>.
  <a href="/admin/dashboard?fecha={esc(selected_date)}">Volver a cargar esta fecha</a>
</div>
</div>

<div class="card no-print admin-companies">
<h2>Empresas y enlaces privados</h2>
<form method="post" action="/admin/empresa" class="actions"><input name="nombre" required placeholder="Nombre de la nueva empresa" style="max-width:420px"><button>Crear empresa</button></form>
<div class="table-wrap"><table><thead><tr><th>Empresa</th><th>Enlace para empleados</th><th>Estado</th><th></th></tr></thead><tbody>{company_rows}</tbody></table></div>
</div>



<div class="card admin-order-summary">
<h2>Pedidos y resumen</h2>
<form method="get" action="/admin/dashboard" class="grid grid3 no-print">
<div><label>Fecha</label><input type="date" name="fecha" value="{esc(selected_date)}"></div><div><label>Empresa</label><select name="empresa">{company_options}</select></div><div style="align-self:end"><button>Aplicar filtro</button></div>
</form>
<div class="grid grid2"><div><h3>Entradas</h3><ul>{entry_rows}</ul></div><div><h3>Fondos</h3><ul>{main_rows}</ul></div></div>
<div class="actions no-print" style="margin-bottom:14px"><a class="btn secondary" href="/admin/export.csv?{export_params}">Descargar CSV/Excel</a><a class="btn" target="_blank" href="/admin/cupones?{export_params}">Generar cupones</a></div>
<div class="table-wrap"><table><thead><tr><th>Empresa</th><th>DNI</th><th>Empleado</th><th>Área</th><th>Entrada</th><th>Fondo</th><th>Modalidad</th><th>Observación</th><th>Hora</th><th></th></tr></thead><tbody>{order_rows}</tbody></table></div>
</div>

<div class="card no-print admin-history" id="excel-historico">
<h2> Actualizar un Excel pasado / reporte histórico</h2>
<p class="muted">Esta opción está dentro del panel de <b>Pedidos</b>. Sube aquí un Excel de días o meses anteriores y el sistema lo combinará con los pedidos que ya están registrados actualmente.</p>
<div class="grid grid2">
  <div>
    <h3>1. Seleccionar Excel antiguo</h3>
    <form method="post" action="/admin/historico-excel" enctype="multipart/form-data">
      <input type="file" name="excel_historico" accept=".xlsx,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" required style="width:100%;box-sizing:border-box;margin-bottom:10px">
      <button type="submit">Actualizar Excel y generar reporte</button>
    </form>
  </div>
  <div>
    <h3>2. ¿Qué genera?</h3>
    <ul>
      <li><b>DETALLE UNIFICADO:</b> todos los pedidos antiguos + actuales.</li>
      <li><b>Orden alfabético:</b> las personas aparecen de A a Z.</li>
      <li><b>N° Almuerzo:</b> se acumula por persona.</li>
      <li><b>REPORTE PEDIDOS:</b> totales por persona, día y plato.</li>
    </ul>
  </div>
</div>
<p class="muted" style="margin-bottom:0"><b>Importante:</b> el archivo original no se modifica. Se descarga una copia nueva con el reporte actualizado.</p>
</div>
</main>
</div>
</div>"""
        dashboard_styles = """<style>
.topbar{display:none}
.admin-shell{min-height:100vh;display:grid;grid-template-columns:256px minmax(0,1fr);background:transparent;color:#18212c}
.admin-sidebar{position:sticky;top:0;align-self:start;box-sizing:border-box;display:flex;flex-direction:column;gap:24px;height:100vh;overflow-y:auto;padding:24px 16px 18px;background:#142f3e;color:#f5f9fc;box-shadow:8px 0 24px rgba(15,39,52,.08)}
.admin-brand{display:flex;align-items:center;gap:11px;min-height:54px;padding:0 8px 16px;border-bottom:1px solid rgba(229,240,248,.16);color:#fff;text-decoration:none;font-size:16px;font-weight:850;letter-spacing:.055em}
.admin-brand-mark{display:grid;place-items:center;width:36px;height:36px;flex:0 0 36px;border-radius:11px;background:#1d637a;color:#fff;font-size:18px;font-weight:900;box-shadow:inset 0 0 0 1px rgba(255,255,255,.14)}
.admin-brand-copy{display:block}.admin-brand-copy small{display:block;margin-top:3px;color:#a9c0ca;font-size:9px;letter-spacing:.14em;font-weight:700}
.admin-main{min-width:0}
.admin-dashboard{max-width:1380px;padding:34px clamp(20px,3.2vw,48px);margin:0 auto}
.admin-titlebar{display:flex;justify-content:space-between;align-items:center;gap:18px;margin:0 2px 22px}
.admin-titlebar h1{margin:0;color:#182b39;font-size:30px;letter-spacing:-.035em}
.admin-titlebar p{margin:5px 0 0;font-size:14px}
.admin-titlebar>a{display:inline-flex;align-items:center;min-height:40px;padding:8px 14px;border:1px solid #dbe3eb;border-radius:9px;background:#fff;color:#314c5e;font-size:14px;font-weight:750}
.admin-titlebar>a:hover{background:#edf3f7}
.admin-sidebar .admin-tabs{display:flex;flex-direction:column;gap:5px;margin:0;padding:0;border:0;border-radius:0;background:transparent;box-shadow:none}
.admin-sidebar .admin-tabs a{display:flex;align-items:center;min-height:42px;padding:10px 12px;border-radius:9px;color:#e5eef4;text-decoration:none;font-size:14px;font-weight:650;transition:background .16s,color .16s}
.admin-sidebar .admin-tabs a:hover{background:#1d4052;color:#fff}
.admin-sidebar .admin-tabs a.active{background:#2b5267;color:#fff;box-shadow:none}
.admin-sidebar-footer{margin-top:auto;padding-top:13px;border-top:1px solid rgba(229,240,248,.16)}
.admin-sidebar-footer a{display:flex;align-items:center;gap:11px;min-height:42px;padding:9px 12px;border-radius:8px;color:#d8e5ea;font-size:14px;font-weight:650;transition:background .16s,color .16s}
.admin-sidebar-footer a:hover{background:#1d4052;color:#fff}
.admin-dashboard .notice{border-radius:10px}
.admin-kpis{grid-template-columns:repeat(3,minmax(0,1fr));gap:14px;margin-bottom:18px}
.admin-kpis .stat{min-height:88px;padding:15px 18px;border:1px solid #edf0f4;border-radius:10px;background:#fff;box-shadow:none;color:#536275;font-size:13px}
.admin-kpis .stat>b{font-size:27px;color:#172c3b}
.admin-kpis .stat:nth-child(2)>b{color:#1d637a}
.admin-kpis .stat:nth-child(3)>b{font-size:16px!important;color:#42586a}
.admin-dashboard>.card{padding:22px 23px;margin-bottom:16px;border:1px solid #e6ebf0;border-radius:11px;box-shadow:0 3px 12px rgba(24,44,58,.035)}
.admin-dashboard>.card h2{margin-bottom:9px;font-size:19px;color:#203849}
.admin-dashboard>.card h3{font-size:15px;color:#355368}
.admin-dashboard .muted{line-height:1.55}
.admin-operations .actions{gap:10px;align-items:stretch}
.admin-operations .actions>.btn,.admin-operations .actions>form button{display:inline-flex;align-items:center;justify-content:center;min-height:46px;padding:11px 18px;border:1px solid transparent;border-radius:10px;font-family:inherit;font-size:14px;font-weight:700;line-height:1.25;text-align:center}
.admin-operations .actions>.btn.secondary{background:#e7eff3;border-color:#d5e2e8;color:#294b5d}
.admin-operations .actions>.btn.secondary:hover{background:#d8e6ec}
.admin-operations .actions>form button{background:#174e60;color:#fff;cursor:pointer}
.admin-operations .actions>form button:hover{background:#123e4e}
.admin-operations .actions>a[href="/admin/pedidos/manual"]{background:#1d637a;color:#fff}
.admin-operations .actions>a[href="/admin/pedidos/manual"]:hover{background:#174e60}
.admin-menu-query input[type=date],.admin-order-summary input[type=date]{min-width:190px}
.admin-menu-editor textarea{min-height:128px}
.menu-required-option{display:flex;align-items:center;gap:8px;margin:6px 0 8px;padding:9px 11px;border:1px solid #cfe1e8;border-radius:9px;background:#f1f8fa;color:#1d637a;font-size:13px;font-weight:750}.menu-required-option small{color:#607181;font-size:11px;font-weight:500}
.admin-menu-editor .notice{background:#f1f7f2;border-color:#d9e8dd;color:#385c4d}
.admin-companies .actions input{max-width:460px;padding-right:14px}
.admin-companies .table-wrap{margin-top:14px;border:1px solid #e6ebf0}
.admin-companies table{min-width:620px}
.admin-companies code{display:inline-block;max-width:100%;padding:5px 7px;border-radius:7px;background:#f1f5f8;color:#426074;white-space:normal;word-break:break-all}
.admin-order-summary .table-wrap{border:1px solid #e6ebf0}
.admin-order-summary table{min-width:900px}
.admin-order-summary .grid2{margin:14px 0}
.admin-history{background:#fff}
.admin-history h3{margin-bottom:8px}
@media(max-width:760px){
 .admin-shell{grid-template-columns:minmax(0,1fr);align-content:start}
 .admin-sidebar{position:static;height:auto;gap:12px;padding:12px 14px 10px}
 .admin-brand{min-height:40px;padding:0 7px 10px;font-size:15px}
 .admin-sidebar .admin-tabs{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:5px}
 .admin-sidebar .admin-tabs a{min-height:40px;padding:8px 10px;font-size:13px}
 .admin-sidebar-footer{margin-top:0;padding-top:7px}
 .admin-sidebar-footer a{min-height:38px;padding:7px 10px;font-size:13px}
 .admin-dashboard{margin:0 auto;padding:22px 14px}
 .admin-titlebar{align-items:flex-start;flex-direction:row;margin:0 2px 16px}
 .admin-titlebar h1{font-size:25px}
 .admin-titlebar>a{align-self:center;white-space:nowrap}
 .admin-dashboard>.card{padding:18px 16px;margin-bottom:13px}
 .admin-kpis{grid-template-columns:repeat(2,minmax(0,1fr));gap:10px;margin-bottom:15px}
 .admin-kpis .stat{min-height:76px;padding:12px 13px;font-size:12px;line-height:1.3}
 .admin-kpis .stat>b{font-size:23px}
 .admin-kpis .stat:nth-child(3){grid-column:1/-1;min-height:66px}
 .admin-kpis .stat:nth-child(3)>b{font-size:16px!important}
 .admin-dashboard .actions>.btn,.admin-dashboard .actions>form{flex:1 1 100%}
 .admin-dashboard .actions>form button{width:100%}
 .admin-menu-query input[type=date],.admin-order-summary input[type=date]{min-width:0}
}
</style>"""
        self.send_html(page("Panel administrador", body, dashboard_styles))

    def save_menu(self) -> None:
        """Guarda de forma atómica el menú de una fecha y verifica inmediatamente lo almacenado."""
        form = self.read_form()
        raw_date = form.get("fecha", "").strip()

        # Acepta tanto el valor nativo del <input type="date"> como DD/MM/YYYY
        # por si el navegador/formulario envía una fecha localizada.
        menu_date = raw_date
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y"):
            try:
                parsed_date = datetime.strptime(raw_date, fmt)
                menu_date = parsed_date.strftime("%Y-%m-%d")
                break
            except ValueError:
                continue
        else:
            params = urlencode({
                "fecha": today_iso(),
                "menu_error": "Fecha inválida. Seleccione una fecha válida del calendario."
            })
            self.redirect(f"/admin/dashboard?{params}")
            return

        def unique_dishes(raw_text: str) -> list[str]:
            result: list[str] = []
            seen: set[str] = set()
            for line in (raw_text or "").splitlines():
                # También acepta platos separados por ';' o por salto de línea.
                for part in re.split(r"[;\n]+", line):
                    dish = re.sub(r"\s+", " ", part).strip()
                    if not dish:
                        continue
                    dish = dish[:120]
                    key = normalize_key(dish)
                    if key and key not in seen:
                        seen.add(key)
                        result.append(dish)
            return result

        entries = [name for name in unique_dishes(form.get("entradas", "")) if normalize_key(name) != "sin entrada"]
        mains = [name for name in unique_dishes(form.get("fondos", "")) if normalize_key(name) != "sin segundo"]

        if not entries or not mains:
            params = urlencode({
                "fecha": menu_date,
                "menu_error": "Debes ingresar al menos una entrada y un plato de fondo para esa fecha."
            })
            self.redirect(f"/admin/dashboard?{params}")
            return
        entries.insert(0, "Sin entrada")
        mains.insert(0, "Sin segundo")

        try:
            with db() as conn:
                # Una única transacción: nunca queda una fecha parcialmente guardada.
                conn.execute("BEGIN IMMEDIATE")
                conn.execute("DELETE FROM menu_items WHERE menu_date=?", (menu_date,))
                conn.executemany(
                    "INSERT INTO menu_items(menu_date, category, name) VALUES (?, 'entrada', ?)",
                    [(menu_date, dish) for dish in entries],
                )
                conn.executemany(
                    "INSERT INTO menu_items(menu_date, category, name) VALUES (?, 'fondo', ?)",
                    [(menu_date, dish) for dish in mains],
                )

                # Verificación antes del COMMIT.
                stored_entries = conn.execute(
                    "SELECT name FROM menu_items WHERE menu_date=? AND category='entrada' AND active=1 ORDER BY id",
                    (menu_date,),
                ).fetchall()
                stored_mains = conn.execute(
                    "SELECT name FROM menu_items WHERE menu_date=? AND category='fondo' AND active=1 ORDER BY id",
                    (menu_date,),
                ).fetchall()

                saved_entries = [r["name"] for r in stored_entries]
                saved_mains = [r["name"] for r in stored_mains]
                if saved_entries != entries or saved_mains != mains:
                    raise sqlite3.Error("La verificación del menú guardado no coincide con los datos enviados.")

                conn.commit()

        except sqlite3.Error as error:
            print(f"Error al guardar/verificar el menú de {menu_date}: {error}", file=sys.stderr)
            params = urlencode({
                "fecha": menu_date,
                "menu_error": f"No se pudo guardar el menú del {menu_date}. Inténtelo nuevamente."
            })
            self.redirect(f"/admin/dashboard?{params}")
            return

        # Redirige a la misma fecha y muestra el menú recién guardado.
        self.redirect(
            f"/admin/dashboard?{urlencode({'fecha': menu_date, 'ok': '1', 'menu_guardado': '1'})}"
        )

    def create_company(self) -> None:
        form = self.read_form()
        name = form.get("nombre", "").strip()
        if not name:
            self.redirect("/admin/dashboard")
            return
        base = slugify(name)
        slug = base
        with db() as conn:
            n = 2
            while conn.execute("SELECT 1 FROM companies WHERE slug=?", (slug,)).fetchone():
                slug = f"{base}-{n}"
                n += 1
            conn.execute(
                "INSERT INTO companies(name, slug, token, created_at) VALUES (?, ?, ?, ?)",
                (name[:120], slug, secrets.token_urlsafe(18), now_iso()),
            )
        self.redirect("/admin/dashboard?ok=1")

    def toggle_company(self) -> None:
        form = self.read_form()
        if form.get("id", "").isdigit():
            with db() as conn:
                conn.execute("UPDATE companies SET active=CASE active WHEN 1 THEN 0 ELSE 1 END WHERE id=?", (int(form["id"]),))
        self.redirect("/admin/dashboard?ok=1")

    def update_historical_excel(self) -> None:
        try:
            filename, data = read_multipart_file(self, "excel_historico")
            if not filename.lower().endswith(".xlsx"):
                raise ValueError("Solo se aceptan archivos .xlsx.")
            workbook = load_workbook(io.BytesIO(data))
            historical = extract_historical_orders(workbook)

            with db() as conn:
                current_rows = conn.execute(
                    """SELECT o.order_date, c.name AS company_name, o.employee_name, o.area,
                              o.entry_item, o.main_item, o.notes
                       FROM orders o JOIN companies c ON c.id=o.company_id
                       ORDER BY o.order_date, c.name, o.employee_name"""
                ).fetchall()

            current = [{
                "fecha": r["order_date"],
                "empresa": r["company_name"],
                "nombre": r["employee_name"],
                "dni": r["dni"] if "dni" in r.keys() else "",
                "area": r["area"],
                "entrada": r["entry_item"],
                "fondo": r["main_item"],
                "observacion": r["notes"],
            } for r in current_rows]

            total, people = build_historical_report(workbook, historical, current)
            output = io.BytesIO()
            workbook.save(output)
            output.seek(0)

            safe_name = re.sub(r"[^A-Za-z0-9._-]+", "_", Path(filename).stem) or "pedidos_historico"
            download_name = f"{safe_name}_reporte_actualizado.xlsx"
            self.send_bytes(output.getvalue(),
                            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            download_name)
        except Exception as error:
            print(f"Error al actualizar Excel histórico: {error}", file=sys.stderr)
            message = esc(str(error))
            self.send_html(page("Error de Excel", f'<main class="wrap narrow"><div class="card"><h1>No se pudo actualizar el Excel</h1><p>{message}</p><a class="btn" href="/admin/dashboard">Volver al panel</a></div></main>'), 400)

    def delete_order(self) -> None:
        form = self.read_form()
        if form.get("id", "").isdigit():
            with db() as conn:
                conn.execute("DELETE FROM orders WHERE id=?", (int(form["id"]),))
        self.redirect(f"/admin/dashboard?{urlencode({'fecha':form.get('fecha',today_iso()),'ok':'1'})}")

    def filtered_orders(self, query: dict[str, str]):
        selected_date = query.get("fecha", today_iso())
        company = query.get("empresa", "")
        filters = ["o.order_date=?"]
        args: list[object] = [selected_date]
        if company.isdigit():
            filters.append("o.company_id=?")
            args.append(int(company))
        with db() as conn:
            rows = conn.execute(
                f"""SELECT o.*, c.name company_name FROM orders o JOIN companies c ON c.id=o.company_id
                    WHERE {' AND '.join(filters)} ORDER BY o.created_at DESC, o.id DESC""",
                args,
            ).fetchall()
        return selected_date, rows

    def export_csv(self, query: dict[str, str]) -> None:
        selected_date, rows = self.filtered_orders(query)
        output = io.StringIO(newline="")
        writer = csv.writer(output, delimiter=";")
        writer.writerow(["Empresa", "DNI", "Teléfono", "Empleado", "Área", "Entrada", "Plato de fondo", "Modalidad", "Observación", "Fecha", "Hora"])
        for r in rows:
            dni = r["dni"] if r["company_name"].lower() == "talma" else ""
            writer.writerow([r["company_name"], dni, r["phone"] or "", r["employee_name"], r["area"], r["entry_item"], r["main_item"], r["delivery_type"], r["notes"], r["order_date"], r["created_at"][11:16]])
        data = ("\ufeff" + output.getvalue()).encode("utf-8")
        self.send_bytes(data, "text/csv; charset=utf-8", f"pedidos-{selected_date}.csv")

    def coupons(self, query: dict[str, str]) -> None:
        selected_date, rows = self.filtered_orders(query)

        def dish_style(value: str, kind: str = "entry") -> str:
            # Ajusta automáticamente el tamaño para que ambos platos se vean grandes,
            # centrados y sin cortarse, respetando tildes y textos largos.
            length = len(value.strip())
            if kind == "entry":
                if length > 34:
                    return "font-size:22px;line-height:1.04"
                if length > 24:
                    return "font-size:27px;line-height:1.04"
                return "font-size:33px;line-height:1.02"
            if length > 42:
                return "font-size:18px;line-height:1.06"
            if length > 30:
                return "font-size:21px;line-height:1.06"
            return "font-size:25px;line-height:1.04"

        ticket_cards = []
        for idx, r in enumerate(rows, start=1):
            ticket_cards.append(
                f"""<section class="ticket">
<div class="ticket-top"><div class="ticket-number">TICKET {idx:03d}</div><div class="ticket-company">{esc((r['company_name'] or '').upper())}</div></div>
<div class="ticket-head">
  <div class="ticket-area">{esc(self.display_area((r['company_name'] or ''), (r['area'] or 'Sin área')).upper())}</div>
  <div class="ticket-person">{esc((r['employee_name'] or '').upper())}</div>
</div>
<div class="dish-entry" style="{dish_style(r['entry_item'], 'entry')}">{esc(r['entry_item'])}</div>
<div class="dish-main" style="{dish_style(r['main_item'], 'main')}">{esc(r['main_item'])}</div>
<div class="ticket-notes-title">OBSERVACIÓN</div>
<div class="ticket-notes">{esc(r['notes'] or '—')}</div>
</section>"""
            )

        pages = []
        for i in range(0, len(ticket_cards), 8):
            pages.append(f'<div class="ticket-page">{"".join(ticket_cards[i:i+8])}</div>')
        tickets = "".join(pages) or '<div class="notice error">No hay pedidos para imprimir.</div>'

        coupon_css = """
<style>
.coupon-wrap{max-width:1180px;margin:18px auto;padding:0 14px}
.coupon-card{background:#fff;border:1px solid var(--line);border-radius:14px;padding:16px;box-shadow:0 2px 10px rgba(16,24,40,.04)}
.ticket-page{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));grid-template-rows:repeat(4,1fr);gap:0;margin:12px auto 24px;max-width:190mm;min-height:273mm;background:#fff;border:1px solid #222}
.ticket{margin:0!important;border:1px solid #222!important;padding:4.5mm 4.5mm 4mm!important;min-width:0;min-height:0;display:flex;flex-direction:column;justify-content:flex-start;text-align:left;overflow:hidden;background:#fff}
.ticket-top{display:flex;justify-content:space-between;align-items:flex-start;min-height:16px}
.ticket-number{font-size:9px;font-weight:900;letter-spacing:.3px}
.ticket-company{font-size:8px;line-height:1;font-weight:900;letter-spacing:.5px;border:1px solid #222;padding:1px 3px;white-space:nowrap}
.ticket-head{text-align:center;margin-top:0;margin-bottom:8px}
.ticket-area{font-size:14px;line-height:1.02;font-weight:800;white-space:normal;overflow-wrap:anywhere}
.ticket-person{font-size:14px;line-height:1.02;font-weight:800;white-space:normal;overflow-wrap:anywhere;margin-top:1px}
.dish-entry,.dish-main{font-weight:1000;text-align:center;overflow-wrap:anywhere;word-break:normal;margin:0 auto}
.dish-entry{margin-top:4px;margin-bottom:22px}
.dish-main{margin-bottom:22px}
.ticket-notes-title{font-size:10px;line-height:1.05;font-weight:1000;margin-top:auto;margin-bottom:2px}
.ticket-notes{font-size:10px;line-height:1.15;font-weight:700;white-space:normal;overflow-wrap:anywhere}
@media(max-width:760px){.ticket-page{grid-template-columns:1fr;grid-template-rows:none;min-height:0}.ticket{min-height:250px}}
@page{size:A4 portrait;margin:8mm}
@media print{
  html,body{margin:0!important;padding:0!important;background:#fff!important}
  .coupon-wrap{max-width:none!important;margin:0!important;padding:0!important}
  .coupon-card{border:0!important;border-radius:0!important;box-shadow:none!important;padding:0!important;margin:0!important}
  .ticket-page{
    display:grid!important;
    width:194mm!important;
    max-width:194mm!important;
    height:281mm!important;
    min-height:281mm!important;
    box-sizing:border-box!important;
    grid-template-columns:repeat(2,minmax(0,1fr))!important;
    grid-template-rows:repeat(4,minmax(0,1fr))!important;
    grid-auto-rows:calc(281mm / 4)!important;
    gap:0!important;
    margin:0!important;
    page-break-after:always;
    break-after:page;
  }
  .ticket-page:last-child{page-break-after:auto;break-after:auto}
  .ticket{
    width:auto!important;
    height:auto!important;
    min-height:0!important;
    max-height:none!important;
    box-sizing:border-box!important;
    break-inside:avoid;
    page-break-inside:avoid;
  }
}
</style>
"""
        body = f"""
<main class="coupon-wrap"><div class="coupon-card">
<div class="actions no-print" style="margin-bottom:10px"><button onclick="window.print()">Imprimir / Guardar PDF</button><a class="btn secondary" href="/admin/dashboard?fecha={esc(selected_date)}">Volver</a></div>
<h1 class="no-print">Cupones — 8 por hoja</h1>
<p class="muted no-print" style="margin-top:-6px">Diseño ajustado al modelo solicitado, sin fecha y sin las etiquetas “Entrada” ni “Plato de fondo”.</p>
{tickets}
</div></main>"""
        self.send_html(page("Cupones", body, coupon_css))


def run() -> None:
    global PORT
    if len(sys.argv) > 1:
        try:
            PORT = int(sys.argv[1])
        except ValueError:
            print("Puerto inválido; usando 8080.")
            PORT = 8080
    init_db()
    server = ThreadingHTTPServer((HOST, PORT), AppHandler)
    print("=" * 62)
    print(f"Sistema iniciado: http://localhost:{PORT}")
    print(f"Panel administrador: http://localhost:{PORT}/admin")
    print(f"Contraseña inicial: {CONFIG.get('admin_password')}")
    print("Presione Ctrl+C para detener.")
    print("=" * 62)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print("\nServidor detenido.")
    finally:
        server.server_close()


if __name__ == "__main__":
    run()


WEEKDAYS_ES = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]

def fecha_con_dia(fecha_iso):
    try:
        d = datetime.strptime(str(fecha_iso), "%Y-%m-%d").date()
        meses = ["enero","febrero","marzo","abril","mayo","junio","julio","agosto","septiembre","octubre","noviembre","diciembre"]
        return f"{WEEKDAYS_ES[d.weekday()]} {d.day} de {meses[d.month-1]} de {d.year}"
    except Exception:
        return str(fecha_iso)
