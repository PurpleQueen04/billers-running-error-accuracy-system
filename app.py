
import os
import io
import json
import csv
import hashlib
import sqlite3
import secrets
import zipfile
from lxml import etree as ET

from datetime import datetime, date, timedelta
from functools import wraps, lru_cache

import pandas as pd

from flask import (
    Flask,
    render_template,
    request,
    Response,
    redirect,
    url_for,
    session,
    flash,
    send_file,
    abort,
    g
)

from werkzeug.security import (
    generate_password_hash,
    check_password_hash
)

from werkzeug.utils import secure_filename
from werkzeug.exceptions import HTTPException

try:
    import psycopg
    from psycopg.rows import dict_row
except ImportError:
    psycopg = None
    dict_row = None


# =========================================================
# APPLICATION CONFIGURATION
# =========================================================

APP_DIR = os.path.abspath(os.path.dirname(__file__))

DB_PATH = os.path.join(APP_DIR, "billers_system.db")

UPLOAD_FOLDER = os.path.join(APP_DIR, "uploads")
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

DATABASE_URL = os.environ.get("DATABASE_URL", "").strip()

# -------------------------------------------------
# REQUIRE POSTGRESQL IN PRODUCTION
# -------------------------------------------------

if (
    os.environ.get("RENDER", "").lower() == "true"
    and not DATABASE_URL
):
    raise RuntimeError(
        "DATABASE_URL is required in production. "
        "SQLite fallback is not allowed on Render."
    )
    
app = Flask(__name__)

SECRET_KEY = os.environ.get("SECRET_KEY")

if not SECRET_KEY and os.environ.get("RENDER", "").lower() == "true":
    raise RuntimeError(
        "SECRET_KEY environment variable is required in production."
    )

app.secret_key = SECRET_KEY or secrets.token_hex(32)

app.config["MAX_CONTENT_LENGTH"] = 50 * 1024 * 1024
app.config["UPLOAD_FOLDER"] = UPLOAD_FOLDER

app.config.update(
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=(
        os.environ.get("RENDER", "").lower() == "true"
    )
)

ALLOWED_EXTENSIONS = {
    ".ods",
    ".xlsx",
    ".xls",
    ".csv"
}

INTERNAL_ACCURACY = "ACCURACY"

EXTERNAL_ACCURACY = [
    "PER AUDITED ACCURACY",
    "PER AUDITED ACCURACY - WOC"
]

ERROR_ALIASES = {
    "billed_date": [
        "BILLED DATE"
    ],
    "source": [
        "SOURCE",
        "ORIGIN"
    ],
    "audit_type": [
        "AUDIT TYPE",
        "TYPE"
    ],
    "biller_name": [
        "BILLER NAME",
        "BILLER",
        "NAME"
    ],
    "username": [
        "USERNAME",
        "USER",
        "USER NAME"
    ],
    "id_number": [
        "ID NUMBER",
        "ID",
        "EMPLOYEE ID"
    ],
    "auditor": [
        "AUDITOR",
        "AUDIT BY"
    ],
    "pro": [
        "PRO",
        "PRO NUMBER",
        "PRO#"
    ],
    "zb_field": [
        "ZB FIELD",
        "FIELD"
    ],
    "error_details": [
        "ERROR DETAILS",
        "ERROR",
        "DETAILS"
    ],
    "project": [
        "PROJECT",
        "PROJECT NAME"
    ],
    "site": ["SITE", "LOCATION"]
}


# =========================================================
# DATABASE CONNECTION
# Supports SQLite and PostgreSQL / Supabase
# =========================================================

def is_postgres():
    return bool(DATABASE_URL)



def convert_placeholders(sql):
    """
    Convert SQLite-style ? placeholders to PostgreSQL %s.

    Ignore question marks inside:
    - Single-quoted strings
    - Double-quoted identifiers
    - SQL line comments
    - SQL block comments
    """

    if not is_postgres():
        return sql

    result = []
    i = 0
    length = len(sql)

    in_single_quote = False
    in_double_quote = False
    in_line_comment = False
    in_block_comment = False

    while i < length:

        char = sql[i]
        next_char = sql[i + 1] if i + 1 < length else ""

        if in_line_comment:
            result.append(char)

            if char == "\n":
                in_line_comment = False

            i += 1
            continue

        if in_block_comment:
            result.append(char)

            if char == "*" and next_char == "/":
                result.append(next_char)
                i += 2
                in_block_comment = False
                continue

            i += 1
            continue

        if in_single_quote:
            result.append(char)

            if char == "'" and next_char == "'":
                result.append(next_char)
                i += 2
                continue

            if char == "'":
                in_single_quote = False

            i += 1
            continue

        if in_double_quote:
            result.append(char)

            if char == '"' and next_char == '"':
                result.append(next_char)
                i += 2
                continue

            if char == '"':
                in_double_quote = False

            i += 1
            continue

        if char == "'":
            in_single_quote = True
            result.append(char)

        elif char == '"':
            in_double_quote = True
            result.append(char)

        elif char == "-" and next_char == "-":
            in_line_comment = True
            result.append(char)
            result.append(next_char)
            i += 2
            continue

        elif char == "/" and next_char == "*":
            in_block_comment = True
            result.append(char)
            result.append(next_char)
            i += 2
            continue

        elif char == "?":
            result.append("%s")

        else:
            result.append(char)

        i += 1

    return "".join(result)


class DatabaseCursor:

    def __init__(self, cursor, postgres=False):
        self.cursor = cursor
        self.postgres = postgres

    def execute(self, sql, params=None):
        sql = convert_placeholders(sql)

        if params is None:
            self.cursor.execute(sql)
        else:
            self.cursor.execute(sql, params)

        return self

    def executemany(self, sql, params):
        sql = convert_placeholders(sql)
        self.cursor.executemany(sql, params)
        return self

    def fetchone(self):
        return self.cursor.fetchone()

    def fetchall(self):
        return self.cursor.fetchall()

    @property
    def rowcount(self):
        return self.cursor.rowcount

    @property
    def lastrowid(self):
        if self.postgres:
            return None

        return getattr(
            self.cursor,
            "lastrowid",
            None
        )
        
    def close(self):
        self.cursor.close()


class DatabaseConnection:

    def __init__(self, connection, postgres=False):
        self.connection = connection
        self.postgres = postgres

    def execute(self, sql, params=None):
        cursor = self.connection.cursor()

        wrapped = DatabaseCursor(
            cursor,
            postgres=self.postgres
        )

        wrapped.execute(sql, params)

        return wrapped

    def executemany(self, sql, params):
        cursor = self.connection.cursor()

        wrapped = DatabaseCursor(
            cursor,
            postgres=self.postgres
        )

        wrapped.executemany(sql, params)

        return wrapped

    def commit(self):
        self.connection.commit()

    def rollback(self):
        self.connection.rollback()

    def close(self):
        self.connection.close()

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_value, traceback):

        try:
            if exc_type is None:
                self.commit()
            else:
                self.rollback()
    
        finally:
            self.close()
    
        return False


def db():
    """
    Return a database connection.

    Supabase uses PostgreSQL.
    Local development uses SQLite.
    """

    if is_postgres():

        if psycopg is None:
            raise RuntimeError(
                "PostgreSQL driver is missing. "
                "Install psycopg[binary]."
            )

        connection = psycopg.connect(
            DATABASE_URL,
            row_factory=dict_row,
            connect_timeout=15
        )

        return DatabaseConnection(
            connection,
            postgres=True
        )

    connection = sqlite3.connect(
        DB_PATH,
        timeout=30
    )

    connection.row_factory = sqlite3.Row
    connection.execute("PRAGMA foreign_keys = ON")

    return DatabaseConnection(
        connection,
        postgres=False
    )


# =========================================================
# DATABASE SCHEMA HELPERS
# =========================================================

def table_exists(con, table_name):

    if is_postgres():

        row = con.execute(
            """
            SELECT EXISTS (
                SELECT 1
                FROM information_schema.tables
                WHERE table_schema = 'public'
                AND table_name = ?
            ) AS found
            """,
            (table_name,)
        ).fetchone()

        return bool(row["found"])

    row = con.execute(
        """
        SELECT name
        FROM sqlite_master
        WHERE type = 'table'
        AND name = ?
        """,
        (table_name,)
    ).fetchone()

    return row is not None

def table_columns(con, table_name):

    if not table_name or not table_name.isidentifier():
        raise ValueError("Invalid table name.")

    if not table_exists(con, table_name):
        return set()

    if is_postgres():

        rows = con.execute(
            """
            SELECT column_name
            FROM information_schema.columns
            WHERE table_schema = 'public'
            AND table_name = ?
            """,
            (table_name,)
        ).fetchall()

        return {
            row["column_name"]
            for row in rows
        }

    rows = con.execute(
        f'PRAGMA table_info("{table_name}")'
    ).fetchall()

    return {
        row["name"]
        for row in rows
    }

def add_column_if_missing(
    con,
    table_name,
    column_name,
    column_definition
):

    allowed_tables = {
        "users",
        "projects",
        "user_projects",
        "error_records",
        "accuracy_records",
        "biller_responses",
        "import_history",
        "activity_logs",
        "schema_migrations"
    }

    if table_name not in allowed_tables:
        raise ValueError(
            f"Invalid database table: {table_name}"
        )

    if not table_name.isidentifier():
        raise ValueError("Invalid table name.")

    if not column_name.isidentifier():
        raise ValueError("Invalid column name.")

    if not column_definition:
        raise ValueError("Column definition is required.")

    columns = table_columns(con, table_name)

    if column_name in columns:
        return

    con.execute(
        f'''
        ALTER TABLE "{table_name}"
        ADD COLUMN "{column_name}" {column_definition}
        '''
    )


def ensure_accuracy_batch_column(con):
    """Safely add BATCH # storage to existing PostgreSQL or SQLite databases."""
    if is_postgres():
        con.execute(
            'ALTER TABLE "accuracy_records" '
            'ADD COLUMN IF NOT EXISTS "batch_no" TEXT'
        )
    else:
        add_column_if_missing(
            con,
            "accuracy_records",
            "batch_no",
            "TEXT"
        )


# =========================================================
# GENERAL HELPERS
# =========================================================

def normalize_text(value):

    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    return " ".join(
        str(value).strip().split()
    )


def normalize_batch_no(value):
    """Treat batch labels as identical regardless of case or zero padding."""
    text = normalize_text(value).upper()
    if not text:
        return ""

    if text.startswith("BATCH "):
        suffix = normalize_text(text[6:])
        if suffix.isdigit():
            return f"BATCH {int(suffix)}"

    return text


def batch_no_sql_expression():
    """Portable SQL expression matching normalize_batch_no for numeric BATCH labels."""
    value = "UPPER(TRIM(COALESCE(batch_no, '')))"
    # Avoid a literal % wildcard in parameterized SQL: psycopg treats it as
    # a formatting marker when query parameters are supplied.
    return (
        f"CASE WHEN SUBSTR({value}, 1, 6) = 'BATCH ' "
        f"THEN 'BATCH ' || CAST(CAST(TRIM(SUBSTR({value}, 7)) AS INTEGER) AS TEXT) "
        f"ELSE {value} END"
    )


def norm_header(value):

    return normalize_text(value).upper()


def normalize_site_name(value):
    """Normalize workbook Site labels to their canonical site names."""
    raw = normalize_text(value)
    if not raw:
        return ""
    folded = raw.casefold()
    if "leyte" in folded:
        return "Leyte"
    if "manila" in folded:
        return "Manila"
    return raw


def record_project_site(con, project_id, site):
    """Remember a normalized Site as one of a project's available sites."""
    site = normalize_site_name(site)
    if not site or project_id is None:
        return
    con.execute(
        """
        INSERT INTO project_sites (project_id, site)
        VALUES (?, ?)
        ON CONFLICT (project_id, site) DO NOTHING
        """,
        (int(project_id), site)
    )


def number_value(value):

    if value is None:
        return None

    text_value = normalize_text(value)

    if not text_value:
        return None

    text_value = (
        text_value
        .replace(",", "")
        .replace("%", "")
        .replace("₱", "")
        .replace("$", "")
    )

    try:
        return float(text_value)
    except (TypeError, ValueError):
        return None


def normalize_accuracy(value):

    result = number_value(value)

    if result is not None and 0 <= result <= 1:
        result *= 100

    return result


def parse_date(value):
    """Parse common workbook date values efficiently without pandas inference."""
    if value is None:
        return None

    if isinstance(value, datetime):
        return value.date()

    if isinstance(value, date):
        return value

    # pandas Timestamp and numpy date-like values expose to_pydatetime().
    to_python = getattr(value, "to_pydatetime", None)
    if callable(to_python):
        try:
            converted = to_python()
            if isinstance(converted, datetime):
                return converted.date()
            if isinstance(converted, date):
                return converted
        except (TypeError, ValueError, OverflowError):
            pass

    # Excel serial date values may appear when a column was not auto-converted.
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        try:
            if 1 <= float(value) <= 2958465:
                return (datetime(1899, 12, 30) + timedelta(days=float(value))).date()
        except (TypeError, ValueError, OverflowError):
            return None

    text_value = normalize_text(value)
    if not text_value:
        return None

    # ISO strings, including timestamps and timezone suffixes.
    try:
        return datetime.fromisoformat(text_value.replace("Z", "+00:00")).date()
    except (TypeError, ValueError, OverflowError):
        pass

    # Handle numeric dates directly. This avoids repeatedly calling
    # strptime() against many formats for every row in a large workbook.
    for separator in ("/", "-"):
        parts = [part.strip() for part in text_value.split(separator)]
        if len(parts) != 3 or not all(part.isdigit() for part in parts):
            continue

        try:
            first, second, third = (int(part) for part in parts)

            if len(parts[0]) == 4:
                return date(first, second, third)

            # Match datetime.strptime("%y")'s 1969-2068 year window.
            if len(parts[2]) == 2:
                third += 2000 if third <= 68 else 1900

            # Preserve the existing format priority: month/day before day/month.
            try:
                return date(third, first, second)
            except ValueError:
                return date(third, second, first)
        except (TypeError, ValueError, OverflowError):
            return None

    # Named-month dates: select the matching format shape instead of trying
    # every possible format for each value.
    candidates = ()
    if "," in text_value:
        month_token = text_value.split()[0]
        month_fmt = "%b" if len(month_token) == 3 else "%B"
        candidates = (f"{month_fmt} %d, %Y",)
    elif "-" in text_value:
        parts = text_value.split("-")
        if len(parts) == 3 and parts[0].strip().isalpha():
            month_fmt = "%b" if len(parts[0].strip()) == 3 else "%B"
            candidates = (f"{month_fmt}-%d-%Y",)
        elif len(parts) == 3 and parts[1].strip().isalpha():
            month_fmt = "%b" if len(parts[1].strip()) == 3 else "%B"
            candidates = (f"%d-{month_fmt}-%Y",)
    elif " " in text_value:
        parts = text_value.split()
        if len(parts) == 3 and parts[0].isalpha():
            month_fmt = "%b" if len(parts[0]) == 3 else "%B"
            candidates = (f"{month_fmt} %d %Y",)
        elif len(parts) == 3 and parts[1].isalpha():
            month_fmt = "%b" if len(parts[1]) == 3 else "%B"
            candidates = (f"%d {month_fmt} %Y",)

    for fmt in candidates:
        try:
            parsed = datetime.strptime(text_value, fmt).date()
            if 1900 <= parsed.year <= 9999:
                return parsed
        except (TypeError, ValueError, OverflowError):
            continue

    return None



def month_from_date(value):

    parsed = parse_date(value)

    if not parsed:
        return ""

    return parsed.strftime("%Y-%m")


def week_for_billed_date(value):

    parsed = parse_date(value)

    if not parsed:
        return ""

    return (
        f"{parsed.isocalendar().year}-"
        f"W{parsed.isocalendar().week:02d}"
    )


def allowed_file(filename):

    if not filename or "." not in filename:
        return False

    extension = os.path.splitext(filename)[1].lower()

    return extension in ALLOWED_EXTENSIONS


def fingerprint(parts, occurrence=0):

    payload = json.dumps(
        [
            normalize_text(part)
            for part in parts
        ] + [occurrence],
        ensure_ascii=False,
        default=str
    )

    return hashlib.sha256(
        payload.encode("utf-8")
    ).hexdigest()


# =========================================================
# COLUMN LOOKUP HELPERS
# =========================================================

def find_col(columns, aliases):

    normalized = {
        norm_header(column): column
        for column in columns
    }

    for alias in aliases:

        key = norm_header(alias)

        if key in normalized:
            return normalized[key]

    return None


def val(row, column, default=""):

    if not column:
        return default

    try:
        value = row[column]
    except (KeyError, IndexError, TypeError):
        return default

    if value is None:
        return default

    return value


# =========================================================
# DATABASE INITIALIZATION
# =========================================================

def init_db():

    with db() as con:

        # -------------------------------------------------
        # USERS
        # -------------------------------------------------

        if is_postgres():
            con.execute("""
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                    username TEXT NOT NULL UNIQUE,
                    password_hash TEXT NOT NULL,
                    role TEXT NOT NULL DEFAULT 'biller',
                    display_name TEXT,
                    site TEXT,
                    active INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT
                )
            """)
        else:
            con.execute("""
                CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT NOT NULL UNIQUE,
                    password_hash TEXT NOT NULL,
                    role TEXT NOT NULL DEFAULT 'biller',
                    display_name TEXT,
                    site TEXT,
                    active INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT
                )
            """)

        # Keep existing local databases compatible with the per-account Site field.
        add_column_if_missing(con, "users", "site", "TEXT")

        # -------------------------------------------------
        # USERS ROLE CONSTRAINT (PostgreSQL)
        # Keep the database role check in sync with supported roles.
        # This safely replaces the older constraint without changing
        # existing user records or account assignments.
        # -------------------------------------------------

        if is_postgres():
            con.execute("""
                ALTER TABLE users
                DROP CONSTRAINT IF EXISTS users_role_check
            """)
            con.execute("""
                ALTER TABLE users
                ADD CONSTRAINT users_role_check
                CHECK (role IN ('admin', 'qc', 'biller', 'supervisor'))
            """)

        # -------------------------------------------------
        # PROJECTS
        # -------------------------------------------------

        if is_postgres():
            con.execute("""
                CREATE TABLE IF NOT EXISTS projects (
                    id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                    project_name TEXT NOT NULL UNIQUE,
                    name TEXT,
                    role TEXT,
                    active INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT
                )
            """)
        else:
            con.execute("""
                CREATE TABLE IF NOT EXISTS projects (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    project_name TEXT NOT NULL UNIQUE,
                    name TEXT,
                    role TEXT,
                    active INTEGER NOT NULL DEFAULT 1,
                    created_at TEXT
                )
            """)

        # -------------------------------------------------
        # USER / PROJECT ASSOCIATION
        # One user can have multiple projects.
        # -------------------------------------------------

        if is_postgres():

            con.execute("""
                CREATE TABLE IF NOT EXISTS user_projects (
                    user_id INTEGER NOT NULL
                        REFERENCES users(id) ON DELETE CASCADE,
                    project_id INTEGER NOT NULL
                        REFERENCES projects(id) ON DELETE CASCADE,
                    PRIMARY KEY (user_id, project_id)
                )
            """)

        else:

            con.execute("""
                CREATE TABLE IF NOT EXISTS user_projects (
                    user_id INTEGER NOT NULL
                        REFERENCES users(id) ON DELETE CASCADE,
                    project_id INTEGER NOT NULL
                        REFERENCES projects(id) ON DELETE CASCADE,
                    PRIMARY KEY (user_id, project_id)
                )
            """)

        # -------------------------------------------------
        # ERROR RECORDS
        # -------------------------------------------------

        if is_postgres():
            con.execute("""
                CREATE TABLE IF NOT EXISTS error_records (
                    id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                    record_key TEXT NOT NULL UNIQUE,
                    billed_date TEXT,
                    week TEXT,
                    source TEXT,
                    audit_type TEXT,
                    biller_name TEXT,
                    username TEXT,
                    id_number TEXT,
                    auditor TEXT,
                    pro TEXT,
                    zb_field TEXT,
                    error_details TEXT,
                    verified_error TEXT DEFAULT '',
                    biller_comment TEXT,
                    qc_explanation TEXT,
                    qc_name TEXT,
                    updated_at TEXT,
                    project_id INTEGER
                )
            """)
        else:
            con.execute("""
                CREATE TABLE IF NOT EXISTS error_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    record_key TEXT NOT NULL UNIQUE,
                    billed_date TEXT,
                    week TEXT,
                    source TEXT,
                    audit_type TEXT,
                    biller_name TEXT,
                    username TEXT,
                    id_number TEXT,
                    auditor TEXT,
                    pro TEXT,
                    zb_field TEXT,
                    error_details TEXT,
                    verified_error TEXT DEFAULT '',
                    biller_comment TEXT,
                    qc_explanation TEXT,
                    qc_name TEXT,
                    updated_at TEXT,
                    project_id INTEGER
                )
            """)

        # -------------------------------------------------
        # ACCURACY RECORDS
        # -------------------------------------------------

        if is_postgres():
            con.execute("""
                CREATE TABLE IF NOT EXISTS accuracy_records (
                    id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                    sheet TEXT,
                    username TEXT,
                    biller_name TEXT,
                    month TEXT,
                    weekly TEXT,
                    record_date TEXT,
                    accuracy_type TEXT,
                    accuracy_value DOUBLE PRECISION,
                    bills_processed TEXT,
                    audited TEXT,
                    errors TEXT,
                    source_row INTEGER,
                    imported_at TEXT,
                    project_id INTEGER
                )
            """)
        else:
            con.execute("""
                CREATE TABLE IF NOT EXISTS accuracy_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    sheet TEXT,
                    username TEXT,
                    biller_name TEXT,
                    month TEXT,
                    weekly TEXT,
                    record_date TEXT,
                    accuracy_type TEXT,
                    accuracy_value REAL,
                    bills_processed TEXT,
                    audited TEXT,
                    errors TEXT,
                    source_row INTEGER,
                    imported_at TEXT,
                    project_id INTEGER
                )
            """)

        # -------------------------------------------------
        # BILLER RESPONSES
        # -------------------------------------------------

        if is_postgres():
            con.execute("""
                CREATE TABLE IF NOT EXISTS biller_responses (
                    id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                    record_key TEXT,
                    verified_error TEXT,
                    biller_comment TEXT,
                    qc_explanation TEXT,
                    qc_name TEXT,
                    updated_by TEXT,
                    updated_at TEXT,
                    UNIQUE(record_key)
                )
            """)
        else:
            con.execute("""
                CREATE TABLE IF NOT EXISTS biller_responses (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    record_key TEXT,
                    verified_error TEXT,
                    biller_comment TEXT,
                    qc_explanation TEXT,
                    qc_name TEXT,
                    updated_by TEXT,
                    updated_at TEXT,
                    UNIQUE(record_key)
                )
            """)
            
        # -------------------------------------------------
        # IMPORT HISTORY
        # -------------------------------------------------

        if is_postgres():
            con.execute("""
                CREATE TABLE IF NOT EXISTS import_history (
                    id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                    filename TEXT,
                    uploaded_by TEXT,
                    imported_by TEXT,
                    records_imported INTEGER DEFAULT 0,
                    imported_at TEXT,
                    sheet_name TEXT,
                    months_covered TEXT,
                    replacement_note TEXT
                )
            """)
        else:
            con.execute("""
                CREATE TABLE IF NOT EXISTS import_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    filename TEXT,
                    uploaded_by TEXT,
                    imported_by TEXT,
                    records_imported INTEGER DEFAULT 0,
                    imported_at TEXT,
                    sheet_name TEXT,
                    months_covered TEXT,
                    replacement_note TEXT
                )
            """)

        # -------------------------------------------------
        # ACTIVITY LOGS
        # -------------------------------------------------

        if is_postgres():
            con.execute("""
                CREATE TABLE IF NOT EXISTS activity_logs (
                    id INTEGER GENERATED BY DEFAULT AS IDENTITY PRIMARY KEY,
                    username TEXT,
                    action TEXT,
                    details TEXT,
                    created_at TEXT
                )
            """)
        else:
            con.execute("""
                CREATE TABLE IF NOT EXISTS activity_logs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT,
                    action TEXT,
                    details TEXT,
                    created_at TEXT
                )
            """)

        
        # -------------------------------------------------
        # SAFE ADDITION OF MISSING COLUMNS
        # -------------------------------------------------

        required_columns = {

            "users": {
                "display_name": "TEXT",
                "active": "INTEGER DEFAULT 1",
                "created_at": "TEXT"
            },

            "projects": {
                "name": "TEXT",
                "role": "TEXT",
                "active": "INTEGER DEFAULT 1",
                "created_at": "TEXT"
            },

            "error_records": {
                "billed_date": "TEXT",
                "week": "TEXT",
                "source": "TEXT",
                "audit_type": "TEXT",
                "biller_name": "TEXT",
                "username": "TEXT",
                "id_number": "TEXT",
                "auditor": "TEXT",
                "pro": "TEXT",
                "zb_field": "TEXT",
                "error_details": "TEXT",
                "source_row": "INTEGER",
                "imported_at": "TEXT",
                "verified_error": "TEXT DEFAULT ''",
                "biller_comment": "TEXT",
                "qc_explanation": "TEXT",
                "qc_name": "TEXT",
                "updated_at": "TEXT",
                "updated_by": "TEXT"
            },

            "accuracy_records": {
                "batch_no": "TEXT",
                "sheet": "TEXT",
                "username": "TEXT",
                "biller_name": "TEXT",
                "month": "TEXT",
                "weekly": "TEXT",
                "record_date": "TEXT",
                "accuracy_type": "TEXT",
                "accuracy_value": "REAL",
                "bills_processed": "TEXT",
                "audited": "TEXT",
                "errors": "TEXT",
                "source_row": "INTEGER",
                "imported_at": "TEXT"
            },

            "biller_responses": {
                "record_key": "TEXT",
                "verified_error": "TEXT",
                "biller_comment": "TEXT",
                "qc_explanation": "TEXT",
                "qc_name": "TEXT",
                "updated_by": "TEXT",
                "updated_at": "TEXT"
            },

            "import_history": {
                "filename": "TEXT",
                "uploaded_by": "TEXT",
                "imported_by": "TEXT",
                "records_imported": "INTEGER DEFAULT 0",
                "imported_at": "TEXT",
                "sheet_name": "TEXT",
                "months_covered": "TEXT",
                "replacement_note": "TEXT"
            },

            "activity_logs": {
                "username": "TEXT",
                "action": "TEXT",
                "details": "TEXT",
                "created_at": "TEXT"
            }
        }

        for table_name, columns in required_columns.items():

            for column_name, definition in columns.items():

                add_column_if_missing(
                    con,
                    table_name,
                    column_name,
                    definition
                )

        # -------------------------------------------------
        # PROJECT ID COLUMNS
        # Existing records remain NULL if they have no project.
        # -------------------------------------------------

        add_column_if_missing(
            con,
            "error_records",
            "project_id",
            "INTEGER"
        )

        add_column_if_missing(
            con,
            "accuracy_records",
            "project_id",
            "INTEGER"
        )

        add_column_if_missing(con, "projects", "site", "TEXT")
        add_column_if_missing(con, "error_records", "site", "TEXT")
        add_column_if_missing(con, "accuracy_records", "site", "TEXT")

        con.execute("""
            CREATE TABLE IF NOT EXISTS project_sites (
                project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
                site TEXT NOT NULL,
                PRIMARY KEY (project_id, site)
            )
        """)

        # Backfill accounts only when their assigned projects unambiguously
        # identify one site. Shared-project accounts with both sites remain
        # unset until Admin chooses their account site.
        con.execute("""
            UPDATE users
            SET site = (
                SELECT MIN(ps.site)
                FROM user_projects up
                INNER JOIN project_sites ps ON ps.project_id = up.project_id
                WHERE up.user_id = users.id
            )
            WHERE LOWER(COALESCE(role, '')) <> 'admin'
              AND (site IS NULL OR TRIM(site) = '')
              AND (
                  SELECT COUNT(DISTINCT ps.site)
                  FROM user_projects up
                  INNER JOIN project_sites ps ON ps.project_id = up.project_id
                  WHERE up.user_id = users.id
              ) = 1
        """)

        # -------------------------------------------------
        # ACCURACY IMPORT LOOKUP INDEX
        # Speeds up the existing-row lookup by sheet and
        # workbook source-row range during large imports.
        # Safe for existing data; does not modify records.
        # -------------------------------------------------
        con.execute("""
            CREATE INDEX IF NOT EXISTS idx_accuracy_records_sheet_source_row_id
            ON accuracy_records (sheet, source_row, id DESC)
        """)
        
        # -------------------------------------------------
        # ONE-TIME SYNC OF EXISTING BILLER RESPONSES
        # Preserve historical Biller and QC responses.
        # -------------------------------------------------

        con.execute("""
            CREATE TABLE IF NOT EXISTS schema_migrations (
                migration_name TEXT PRIMARY KEY,
                applied_at TEXT
            )
        """)

        
        # -------------------------------------------------
        # SAFE LEGACY PROJECT ASSIGNMENT BACKFILL
        # Copy old single-project assignments into the
        # many-to-many table without deleting/replacing rows.
        # -------------------------------------------------
        assignment_migration = "copy_legacy_assigned_project_id_v1"
        assignment_done = con.execute(
            "SELECT migration_name FROM schema_migrations WHERE migration_name = ?",
            (assignment_migration,)
        ).fetchone()
        if not assignment_done and "assigned_project_id" in table_columns(con, "users"):
            con.execute("""
                INSERT INTO user_projects (user_id, project_id)
                SELECT u.id, u.assigned_project_id
                FROM users u
                INNER JOIN projects p ON p.id = u.assigned_project_id
                WHERE u.assigned_project_id IS NOT NULL
                ON CONFLICT (user_id, project_id) DO NOTHING
            """)
        if not assignment_done:
            con.execute(
                "INSERT INTO schema_migrations (migration_name, applied_at) VALUES (?, ?)",
                (assignment_migration, datetime.now().isoformat(timespec="seconds"))
            )

        # -------------------------------------------------
        # CLEAR LEGACY AUTO-DISPUTED DEFAULTS
        # Only clear N values that have no saved Biller response
        # and no evidence of a manual Biller update.
        # -------------------------------------------------
        cleanup_migration = "clear_legacy_auto_disputed_defaults_v1"
        cleanup_done = con.execute(
            "SELECT migration_name FROM schema_migrations WHERE migration_name = ?",
            (cleanup_migration,)
        ).fetchone()

        if not cleanup_done:
            con.execute("""
                UPDATE error_records
                SET verified_error = ''
                WHERE UPPER(TRIM(COALESCE(verified_error, ''))) = 'N'
                  AND (biller_comment IS NULL OR TRIM(biller_comment) = '')
                  AND (updated_by IS NULL OR TRIM(updated_by) = '')
                  AND (updated_at IS NULL OR TRIM(updated_at) = '')
                  AND NOT EXISTS (
                      SELECT 1
                      FROM biller_responses br
                      WHERE br.record_key = error_records.record_key
                        AND NULLIF(TRIM(COALESCE(br.verified_error, '')), '') IS NOT NULL
                  )
            """)

            con.execute(
                "INSERT INTO schema_migrations (migration_name, applied_at) VALUES (?, ?)",
                (cleanup_migration, datetime.now().isoformat(timespec="seconds"))
            )

        # -------------------------------------------------
        # CLEAR LEGACY IMPORT DEFAULTS (Y/N)
        # Earlier imports may have stored a default Y or N.
        # Keep genuine responses and QC-reviewed records.
        # -------------------------------------------------
        cleanup_migration_v2 = "clear_legacy_import_verified_defaults_v2"
        cleanup_done_v2 = con.execute(
            "SELECT migration_name FROM schema_migrations WHERE migration_name = ?",
            (cleanup_migration_v2,)
        ).fetchone()

        if not cleanup_done_v2:
            con.execute("""
                UPDATE error_records
                SET verified_error = ''
                WHERE UPPER(TRIM(COALESCE(verified_error, ''))) IN ('Y', 'N')
                  AND (biller_comment IS NULL OR TRIM(biller_comment) = '')
                  AND (qc_explanation IS NULL OR TRIM(qc_explanation) = '')
                  AND (updated_by IS NULL OR TRIM(updated_by) = '')
                  AND NOT EXISTS (
                      SELECT 1
                      FROM biller_responses br
                      WHERE br.record_key = error_records.record_key
                        AND UPPER(TRIM(COALESCE(br.verified_error, ''))) IN ('Y', 'N')
                  )
            """)

            con.execute(
                "INSERT INTO schema_migrations (migration_name, applied_at) VALUES (?, ?)",
                (cleanup_migration_v2, datetime.now().isoformat(timespec="seconds"))
            )

        # -------------------------------------------------
        # CLEAR VERIFIED STATUS WHEN NO REASON WAS PROVIDED
        # Applies to both Biller and QC response storage.
        # -------------------------------------------------
        cleanup_migration_v3 = "clear_verified_status_without_reason_v3"
        cleanup_done_v3 = con.execute(
            "SELECT migration_name FROM schema_migrations WHERE migration_name = ?",
            (cleanup_migration_v3,)
        ).fetchone()

        if not cleanup_done_v3:
            con.execute("""
                UPDATE error_records
                SET verified_error = ''
                WHERE UPPER(TRIM(COALESCE(verified_error, ''))) IN ('Y', 'N')
                  AND (biller_comment IS NULL OR TRIM(biller_comment) = '')
                  AND (qc_explanation IS NULL OR TRIM(qc_explanation) = '')
                  AND NOT EXISTS (
                      SELECT 1
                      FROM biller_responses br
                      WHERE br.record_key = error_records.record_key
                        AND (
                            NULLIF(TRIM(COALESCE(br.biller_comment, '')), '') IS NOT NULL
                            OR NULLIF(TRIM(COALESCE(br.qc_explanation, '')), '') IS NOT NULL
                        )
                  )
            """)

            con.execute("""
                UPDATE biller_responses
                SET verified_error = ''
                WHERE UPPER(TRIM(COALESCE(verified_error, ''))) IN ('Y', 'N')
                  AND (biller_comment IS NULL OR TRIM(biller_comment) = '')
                  AND (qc_explanation IS NULL OR TRIM(qc_explanation) = '')
                  AND NOT EXISTS (
                      SELECT 1
                      FROM error_records er
                      WHERE er.record_key = biller_responses.record_key
                        AND (
                            NULLIF(TRIM(COALESCE(er.biller_comment, '')), '') IS NOT NULL
                            OR NULLIF(TRIM(COALESCE(er.qc_explanation, '')), '') IS NOT NULL
                        )
                  )
            """)

            con.execute(
                "INSERT INTO schema_migrations (migration_name, applied_at) VALUES (?, ?)",
                (cleanup_migration_v3, datetime.now().isoformat(timespec="seconds"))
            )

        migration_name = "copy_biller_responses_to_error_records_v1"

        migration = con.execute(
            """
            SELECT migration_name
            FROM schema_migrations
            WHERE migration_name = ?
            """,
            (migration_name,)
        ).fetchone()

        if not migration:

            con.execute("""
                UPDATE error_records
                SET
                    verified_error = CASE
                        WHEN EXISTS (
                            SELECT 1 FROM biller_responses br
                            WHERE br.record_key = error_records.record_key
                              AND NULLIF(TRIM(br.verified_error), '') IS NOT NULL
                        ) AND (
                            error_records.verified_error IS NULL
                            OR TRIM(error_records.verified_error) = ''
                            OR (UPPER(TRIM(error_records.verified_error)) = 'N'
                                AND EXISTS (
                                    SELECT 1 FROM biller_responses br
                                    WHERE br.record_key = error_records.record_key
                                      AND UPPER(TRIM(COALESCE(br.verified_error, ''))) = 'Y'
                                ))
                        ) THEN (
                            SELECT br.verified_error FROM biller_responses br
                            WHERE br.record_key = error_records.record_key
                        )
                        ELSE error_records.verified_error
                    END,
                    biller_comment = COALESCE(NULLIF(error_records.biller_comment, ''),
                        (SELECT br.biller_comment FROM biller_responses br WHERE br.record_key = error_records.record_key)),
                    qc_explanation = COALESCE(NULLIF(error_records.qc_explanation, ''),
                        (SELECT br.qc_explanation FROM biller_responses br WHERE br.record_key = error_records.record_key)),
                    qc_name = COALESCE(NULLIF(error_records.qc_name, ''),
                        (SELECT br.qc_name FROM biller_responses br WHERE br.record_key = error_records.record_key)),
                    updated_at = COALESCE(NULLIF(error_records.updated_at, ''),
                        (SELECT br.updated_at FROM biller_responses br WHERE br.record_key = error_records.record_key)),
                    updated_by = COALESCE(NULLIF(error_records.updated_by, ''),
                        (SELECT br.updated_by FROM biller_responses br WHERE br.record_key = error_records.record_key))
                WHERE EXISTS (
                    SELECT 1 FROM biller_responses br
                    WHERE br.record_key = error_records.record_key
                )
            """)

            con.execute(
                """
                INSERT INTO schema_migrations (
                    migration_name,
                    applied_at
                )
                VALUES (?, ?)
                """,
                (
                    migration_name,
                    datetime.now().isoformat(
                        timespec="seconds"
                    )
                )
            )


        # -------------------------------------------------
        # FINAL CLEANUP AFTER LEGACY RESPONSE SYNC
        # Run after copy_biller_responses_to_error_records_v1 so
        # legacy default N values cannot be restored afterward.
        # -------------------------------------------------
        cleanup_migration_v4 = "clear_unreasoned_verified_defaults_after_sync_v4"
        cleanup_done_v4 = con.execute(
            "SELECT migration_name FROM schema_migrations WHERE migration_name = ?",
            (cleanup_migration_v4,)
        ).fetchone()

        if not cleanup_done_v4:
            con.execute("""
                UPDATE error_records
                SET verified_error = ''
                WHERE UPPER(TRIM(COALESCE(verified_error, ''))) IN ('Y', 'N')
                  AND NULLIF(TRIM(COALESCE(biller_comment, '')), '') IS NULL
                  AND NULLIF(TRIM(COALESCE(qc_explanation, '')), '') IS NULL
                  AND NOT EXISTS (
                      SELECT 1
                      FROM biller_responses br
                      WHERE br.record_key = error_records.record_key
                        AND (
                            NULLIF(TRIM(COALESCE(br.biller_comment, '')), '') IS NOT NULL
                            OR NULLIF(TRIM(COALESCE(br.qc_explanation, '')), '') IS NOT NULL
                        )
                  )
            """)

            con.execute("""
                UPDATE biller_responses
                SET verified_error = ''
                WHERE UPPER(TRIM(COALESCE(verified_error, ''))) IN ('Y', 'N')
                  AND NULLIF(TRIM(COALESCE(biller_comment, '')), '') IS NULL
                  AND NULLIF(TRIM(COALESCE(qc_explanation, '')), '') IS NULL
                  AND NOT EXISTS (
                      SELECT 1
                      FROM error_records er
                      WHERE er.record_key = biller_responses.record_key
                        AND (
                            NULLIF(TRIM(COALESCE(er.biller_comment, '')), '') IS NOT NULL
                            OR NULLIF(TRIM(COALESCE(er.qc_explanation, '')), '') IS NOT NULL
                        )
                  )
            """)

            con.execute(
                "INSERT INTO schema_migrations (migration_name, applied_at) VALUES (?, ?)",
                (cleanup_migration_v4, datetime.now().isoformat(timespec="seconds"))
            )


# =========================================================
# PROJECT ASSIGNMENT HELPERS
# =========================================================

def get_user_project_ids(user_id=None):

    if user_id is None:
        user_id = session.get("user_id")

    if not user_id:
        return []

    with db() as con:

        user = con.execute(
            """
            SELECT id, role, active
            FROM users
            WHERE id = ?
            """,
            (user_id,)
        ).fetchone()

        if not user or not user["active"]:
            return []

        role = normalize_text(user["role"]).lower()

        if role == "admin":

            rows = con.execute(
                """
                SELECT id
                FROM projects
                WHERE active = 1
                ORDER BY project_name
                """
            ).fetchall()
        else:

            rows = con.execute(
                """
                SELECT p.id
                FROM projects p
                INNER JOIN user_projects up
                    ON up.project_id = p.id
                WHERE up.user_id = ?
                AND p.active = 1
                ORDER BY p.project_name
                """,
                (user_id,)
            ).fetchall()

        return sorted(
            int(row["id"])
            for row in rows
        )


def allowed_project_ids():
    return get_user_project_ids()


def user_has_project(user_id, project_id):

    try:
        user_id = int(user_id)
        project_id = int(project_id)
    except (TypeError, ValueError):
        return False

    with db() as con:

        user = con.execute(
            """
            SELECT role, active
            FROM users
            WHERE id = ?
            """,
            (user_id,)
        ).fetchone()

        if not user or not user["active"]:
            return False

        if normalize_text(user["role"]).lower() == "admin":

            project = con.execute(
                """
                SELECT id
                FROM projects
                WHERE id = ?
                AND active = 1
                """,
                (project_id,)
            ).fetchone()

            return project is not None

        project = con.execute(
            """
            SELECT id
            FROM projects
            WHERE id = ?
            AND active = 1
            """,
            (project_id,)
        ).fetchone()

        if not project:
            return False

        assignment = con.execute(
            """
            SELECT 1
            FROM user_projects
            WHERE user_id = ?
            AND project_id = ?
            """,
            (user_id, project_id)
        ).fetchone()

        return assignment is not None


def assign_user_projects(user_id, project_ids):

    try:
        user_id = int(user_id)
    except (TypeError, ValueError):
        raise ValueError("Invalid user ID.")

    clean_ids = set()

    for project_id in project_ids or []:

        try:
            clean_ids.add(int(project_id))
        except (TypeError, ValueError):
            continue

    with db() as con:

        user = con.execute(
            """
            SELECT id, role
            FROM users
            WHERE id = ?
            """,
            (user_id,)
        ).fetchone()

        if not user:
            raise ValueError("User account not found.")

        role = normalize_text(user["role"]).lower()

        if role == "admin":
            return

        if not clean_ids:
            raise ValueError(
                "Select at least one project."
            )

        placeholders = ",".join(
            ["?"] * len(clean_ids)
        )

        valid_projects = con.execute(
            f"""
            SELECT id
            FROM projects
            WHERE active = 1
            AND id IN ({placeholders})
            """,
            tuple(sorted(clean_ids))
        ).fetchall()

        valid_ids = {
            int(row["id"])
            for row in valid_projects
        }

        if valid_ids != clean_ids:
            raise ValueError(
                "One or more selected projects are invalid or inactive."
            )

        con.execute(
            """
            DELETE FROM user_projects
            WHERE user_id = ?
            """,
            (user_id,)
        )

        con.executemany(
            """
            INSERT INTO user_projects (
                user_id,
                project_id
            )
            VALUES (?, ?)
            """,
            [
                (user_id, project_id)
                for project_id in sorted(clean_ids)
            ]
        )



# =========================================================
# AUTHENTICATION AND ROLE DECORATORS
# =========================================================


def get_active_session_user():

    user_id = session.get("user_id")

    if not user_id:
        return None

    with db() as con:

        user = con.execute(
            """
            SELECT
                id,
                username,
                role,
                display_name,
                site,
                active
            FROM users
            WHERE id = ?
            """,
            (user_id,)
        ).fetchone()

    if not user or not user["active"]:
        session.clear()
        return None

    current_role = normalize_text(
        user["role"]
    ).lower()

    if current_role not in ("admin", "qc", "biller", "supervisor"):
        session.clear()
        return None

    session["username"] = user["username"]
    session["role"] = current_role
    session["site"] = "" if current_role == "admin" else (normalize_site_name(user["site"]) or "")

    session["display_name"] = (
        user["display_name"]
        or user["username"]
    )

    return user

def login_required(function):

    @wraps(function)
    def wrapper(*args, **kwargs):

        user = get_active_session_user()

        if not user:
            flash(
                "Your session has expired or your account is inactive. Please log in again.",
                "warning"
            )

            return redirect(url_for("login"))

        return function(*args, **kwargs)

    return wrapper


def role_required(*allowed_roles):

    normalized_roles = {
        normalize_text(role).lower()
        for role in allowed_roles
    }

    def decorator(function):

        @wraps(function)
        def wrapper(*args, **kwargs):

            user = get_active_session_user()

            if not user:
                flash(
                    "Your session has expired or your account is inactive. Please log in again.",
                    "warning"
                )

                return redirect(url_for("login"))

            current_role = normalize_text(
                user["role"]
            ).lower()

            if current_role not in normalized_roles:
                abort(403)

            return function(*args, **kwargs)

        return wrapper

    return decorator


def admin_required(function):

    return role_required("admin")(function)


def biller_required(function):

    return role_required("biller")(function)


def qc_required(function):

    return role_required("qc")(function)


def supervisor_required(function):

    return role_required("supervisor")(function)


# =========================================================
# ACTIVITY LOGGING
# =========================================================

def log_action(username, action, details=""):

    with db() as con:

        con.execute(
            """
            INSERT INTO activity_logs (
                username,
                action,
                details,
                created_at
            )
            VALUES (?, ?, ?, ?)
            """,
            (
                normalize_text(username),
                normalize_text(action),
                normalize_text(details),
                datetime.now().isoformat(timespec="seconds")
            )
        )


# =========================================================
# CSRF PROTECTION
# =========================================================

@app.before_request
def csrf_token():

    if "csrf_token" not in session:
        session["csrf_token"] = secrets.token_hex(32)


def validate_csrf():

    submitted = request.form.get("csrf_token", "")
    stored = session.get("csrf_token", "")

    if not submitted:
        app.logger.error("CSRF ERROR: Submitted token is missing")
        abort(400)

    if not stored:
        app.logger.error("CSRF ERROR: Session token is missing")
        abort(400)

    if not secrets.compare_digest(submitted, stored):
        app.logger.error("CSRF ERROR: Tokens do not match")
        abort(400)


@app.context_processor
def inject_globals():

    return {
        "csrf_token": session.get("csrf_token", "")
    }
    
# =========================================================
# WORKBOOK READING
# =========================================================

class ODSWorkbookSource:
    """A seekable ODS upload parsed one sheet and one bounded chunk at a time."""

    CHUNK_SIZE = 500
    SUPPORTED_SHEETS = {"ERROR", "INTERNAL", "EXTERNAL"}

    def __init__(self, stream, forced_sheet=None):
        self.stream = stream
        self.forced_sheet = normalize_text(forced_sheet).upper() if forced_sheet else None

    @staticmethod
    def _cell_text(cell):
        office = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
        text_ns = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
        value = (
            cell.get(office + "string-value")
            or cell.get(office + "date-value")
            or cell.get(office + "time-value")
            or cell.get(office + "boolean-value")
            or cell.get(office + "value")
        )
        paragraphs = []
        for paragraph in cell.iter(text_ns + "p"):
            paragraphs.append("".join(paragraph.itertext()))
        paragraph_text = "\n".join(part for part in paragraphs if part != "")
        if paragraph_text != "":
            return paragraph_text
        return value if value is not None else ""

    @classmethod
    def _row_values(cls, row_element):
        """Read only meaningful cells; defer blank repeats until a later value needs them."""
        table_ns = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
        cell_tags = {
            table_ns + "table-cell",
            table_ns + "covered-table-cell",
        }
        max_columns = 16384
        values = []
        pending_blank_columns = 0

        for cell in row_element:
            if cell.tag not in cell_tags:
                continue

            repeat_text = cell.get(table_ns + "number-columns-repeated", "1")
            try:
                repeat = max(1, min(int(repeat_text), max_columns))
            except (TypeError, ValueError):
                repeat = 1

            value = cls._cell_text(cell)

            span_text = cell.get(table_ns + "number-columns-spanned", "1")
            try:
                span = max(1, min(int(span_text), max_columns))
            except (TypeError, ValueError):
                span = 1

            # Preserve interior blank columns, but do not allocate trailing
            # repeated blanks commonly added by spreadsheet formatting.
            if value == "":
                pending_blank_columns += repeat + span - 1
                continue

            remaining = max_columns - len(values)
            if remaining <= 0:
                break

            blanks_to_add = min(pending_blank_columns, remaining)
            if blanks_to_add:
                values.extend([""] * blanks_to_add)
                remaining -= blanks_to_add
            pending_blank_columns = 0

            repeated_values = min(repeat, remaining)
            if repeated_values:
                values.extend([value] * repeated_values)
                remaining -= repeated_values

            span_blanks = min(span - 1, remaining)
            if span_blanks:
                values.extend([""] * span_blanks)

        return values

    def iter_chunks(self):
        """Yield (sheet_name, DataFrame-or-None); None marks an empty supported sheet."""
        table_ns = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
        self.stream.seek(0)
        try:
            archive = zipfile.ZipFile(self.stream)
        except (zipfile.BadZipFile, OSError) as exc:
            raise ValueError("The ODS workbook is invalid or corrupted.") from exc

        with archive:
            if "content.xml" not in archive.namelist():
                raise ValueError("The ODS workbook is missing content.xml.")
            with archive.open("content.xml") as xml_stream:
                stack = []
                current_sheet = None
                headers = None
                physical_row = 0
                rows = []
                row_indexes = []
                yielded_for_sheet = False

                try:
                    iterator = ET.iterparse(xml_stream, events=("start", "end"))
                    for event, element in iterator:
                        if event == "start":
                            stack.append(element)
                            if element.tag == table_ns + "table":
                                raw_name = element.get(table_ns + "name", "")
                                normalized = normalize_text(raw_name).upper()
                                if self.forced_sheet:
                                    # A section-specific upload must read the worksheet
                                    # whose actual tab name matches the requested section.
                                    # Ignore helper tabs such as Sheet4.
                                    current_sheet = (
                                        self.forced_sheet
                                        if normalized == self.forced_sheet
                                        else None
                                    )
                                else:
                                    current_sheet = normalized if normalized in self.SUPPORTED_SHEETS else None
                                headers = None
                                physical_row = 0
                                rows = []
                                row_indexes = []
                                yielded_for_sheet = False
                            continue

                        if element.tag == table_ns + "table-row" and current_sheet:
                            repeat_text = element.get(table_ns + "number-rows-repeated", "1")
                            try:
                                row_repeat = max(1, min(int(repeat_text), 1000000))
                            except (TypeError, ValueError):
                                row_repeat = 1

                            # Skip blank rows after the header whether they are
                            # represented as one repeated row or as many individual
                            # rows. Large ODS exports often contain hundreds of
                            # thousands of individually encoded empty rows.
                            if headers is not None:
                                cell_tags = {
                                    table_ns + "table-cell",
                                    table_ns + "covered-table-cell",
                                }
                                row_has_value = any(
                                    self._cell_text(cell) != ""
                                    for cell in element
                                    if cell.tag in cell_tags
                                )
                                if not row_has_value:
                                    physical_row += row_repeat
                                    # Avoid parent.remove(element): lxml searches the
                                    # parent's children for every row, which becomes
                                    # quadratic on very large worksheets. Clear this row
                                    # and discard preceding siblings in amortized O(n).
                                    parent = element.getparent()
                                    element.clear()
                                    if parent is not None:
                                        while element.getprevious() is not None:
                                            del parent[0]
                                    if stack:
                                        stack.pop()
                                    continue

                            row_values = self._row_values(element)

                            if headers is None:
                                if self.forced_sheet == "ERROR":
                                    normalized_values = {
                                        norm_header(value)
                                        for value in row_values
                                        if normalize_text(value)
                                    }
                                    has_username = bool(
                                        normalized_values
                                        & {"USERNAME", "USER", "USER NAME"}
                                    )
                                    has_pro = bool(
                                        normalized_values
                                        & {"PRO", "PRO NUMBER", "PRO#"}
                                    )
                                    physical_row += row_repeat
                                    if not (has_username and has_pro):
                                        # Ignore title/information rows until the
                                        # actual ERROR column-header row is found.
                                        continue
                                else:
                                    physical_row = row_repeat

                                headers = row_values
                            else:
                                has_data = any(value not in (None, "") for value in row_values)
                                if not has_data:
                                    physical_row += row_repeat
                                else:
                                    for _ in range(row_repeat):
                                        physical_row += 1
                                        padded = row_values[:len(headers)]
                                        if len(padded) < len(headers):
                                            padded.extend([""] * (len(headers) - len(padded)))
                                        rows.append(padded)
                                        # Preserve the actual source row number,
                                        # including rows before the detected header.
                                        row_indexes.append(physical_row - 2)
                                        if len(rows) >= self.CHUNK_SIZE:
                                            frame = pd.DataFrame(rows, columns=headers, index=row_indexes, dtype=object)
                                            yield current_sheet, frame
                                            yielded_for_sheet = True
                                            rows = []
                                            row_indexes = []

                            # Keep the current (cleared) row as the cursor;
                            # discard preceding siblings once instead of searching
                            # the parent's child list for this row on every iteration.
                            parent = element.getparent()
                            element.clear()
                            if parent is not None:
                                while element.getprevious() is not None:
                                    del parent[0]

                        elif element.tag == table_ns + "table":
                            finished_target_sheet = bool(current_sheet)
                            if current_sheet:
                                if self.forced_sheet == "ERROR" and headers is None:
                                    raise ValueError(
                                        "ERROR sheet could not find a header row containing USERNAME and PRO."
                                    )
                                if rows:
                                    frame = pd.DataFrame(rows, columns=headers or [], index=row_indexes, dtype=object)
                                    yield current_sheet, frame
                                    yielded_for_sheet = True
                                if not yielded_for_sheet:
                                    yield current_sheet, None

                            current_sheet = None
                            headers = None
                            rows = []
                            row_indexes = []
                            if len(stack) >= 2:
                                try:
                                    stack[-2].remove(element)
                                except ValueError:
                                    pass
                            element.clear()

                            # A section-specific upload needs no XML from later
                            # worksheets or workbook content once its target tab
                            # has been completely processed.
                            if finished_target_sheet and self.forced_sheet:
                                break

                        elif element.tag == table_ns + "table-row" and not current_sheet:
                            # Discard rows from unrelated tabs without retaining their XML.
                            if len(stack) >= 2:
                                try:
                                    stack[-2].remove(element)
                                except ValueError:
                                    pass
                            element.clear()

                        if stack:
                            stack.pop()
                except ET.ParseError as exc:
                    raise ValueError("The ODS workbook contains invalid XML and could not be read.") from exc


def read_source(file_storage, csv_sheet="ERROR", single_sheet=False):

    filename = secure_filename(
        file_storage.filename or "source"
    )

    extension = os.path.splitext(filename)[1].lower()

    if extension not in ALLOWED_EXTENSIONS:
        raise ValueError("Unsupported file type.")

    # ODS files are parsed directly from Flask's spooled upload stream.
    # Do not duplicate the complete compressed file in a second BytesIO buffer.
    if extension == ".ods":
        stream = file_storage.stream
        stream.seek(0)
        if not zipfile.is_zipfile(stream):
            raise ValueError("The uploaded ODS file is invalid or corrupted.")
        stream.seek(0)
        return ODSWorkbookSource(
            stream,
            forced_sheet=csv_sheet if single_sheet else None
        )

    file_bytes = file_storage.read()
    if not file_bytes:
        raise ValueError("The uploaded file is empty.")
    buffer = io.BytesIO(file_bytes)

    if extension == ".csv":
        last_error = None
        for encoding in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                buffer.seek(0)
                dataframe = pd.read_csv(buffer, encoding=encoding, dtype=object)
                sheet_name = normalize_text(csv_sheet).upper()
                if sheet_name not in {"ERROR", "INTERNAL", "EXTERNAL"}:
                    raise ValueError("Invalid CSV sheet selection.")
                return {sheet_name: dataframe}
            except UnicodeDecodeError as exc:
                last_error = exc
        raise ValueError(f"Unable to read CSV encoding: {last_error}")

    workbook = pd.ExcelFile(buffer)
    result = {}
    available_sheets = {
        normalize_text(name).upper(): name
        for name in workbook.sheet_names
    }
    for requested in ("ERROR", "INTERNAL", "EXTERNAL"):
        actual_name = available_sheets.get(requested)
        if actual_name is not None:
            result[requested] = pd.read_excel(
                workbook,
                sheet_name=actual_name,
                dtype=object,
                na_filter=False
            )
    if not result:
        raise ValueError(
            "No supported sheets found. Expected ERROR, INTERNAL, or EXTERNAL."
        )
    return result


# =========================================================
# PROJECT LOOKUP
# =========================================================

def get_import_project_id(con, project_name):

    project_name = normalize_text(project_name)

    if not project_name:
        return None

    row = con.execute(
        """
        SELECT id
        FROM projects
        WHERE LOWER(TRIM(project_name)) = LOWER(TRIM(?))
        AND active = 1
        """,
        (project_name,)
    ).fetchone()

    if not row:
        raise ValueError(
            f"Project '{project_name}' does not exist "
            "or is inactive. Please add or activate it "
            "under Admin > Project first."
        )

    return int(row["id"])


def resolve_workbook_project_id(
    con,
    project_name,
    default_project_id=None,
    allowed_project_ids=None
):
    """Resolve a row's project and enforce the uploader's project scope."""
    if normalize_text(project_name):
        project_id = get_import_project_id(con, project_name)
    elif default_project_id is not None:
        project_id = int(default_project_id)
        active = con.execute(
            "SELECT id FROM projects WHERE id = ? AND active = 1",
            (project_id,)
        ).fetchone()
        if not active:
            raise ValueError("The selected project does not exist or is inactive.")
    elif allowed_project_ids is not None and len(allowed_project_ids) == 1:
        project_id = int(allowed_project_ids[0])
    else:
        raise ValueError(
            "A PROJECT column is required when importing into multiple projects. "
            "Or select one project before uploading."
        )

    if allowed_project_ids is not None and int(project_id) not in {
        int(value) for value in allowed_project_ids
    }:
        raise ValueError(
            f"Project '{normalize_text(project_name) or project_id}' is not assigned to your QC account."
        )
    return int(project_id)


# =========================================================
# DATAFRAME HELPERS
# =========================================================

def dataframe_value(row, column, default=""):

    if not column:
        return default

    try:
        value = row[column]
    except (KeyError, TypeError):
        return default

    return normalize_text(value)


def get_error_columns(dataframe):

    columns = list(dataframe.columns)

    return {
        key: find_col(columns, aliases)
        for key, aliases in ERROR_ALIASES.items()
    }


# =========================================================
# ACCURACY COLUMN MAPPING
# =========================================================

def get_accuracy_columns(dataframe):

    columns = list(dataframe.columns)

    return {
        "username": find_col(
            columns,
            ["USER", "USERNAME", "USER NAME"]
        ),

        "biller_name": find_col(
            columns,
            ["NAME", "BILLER NAME", "BILLER"]
        ),

        "date": find_col(
            columns,
            ["DATE"]
        ),
        
        "month": find_col(
            columns,
            ["MONTH"]
        ),

        "weekly": find_col(
            columns,
            ["WEEKLY", "WEEK"]
        ),

        "audited": find_col(
            columns,
            ["AUDITED"]
        ),

        "bills_processed": find_col(
            columns,
            ["BILLS PROCESSED"]
        ),

        "internal_errors": find_col(
            columns,
            ["ERROR"]
        ),

        "external_woc_errors": find_col(
            columns,
            ["PROJECTED ERROR - WOC", "ERROR - WOC"]
        ),

        "internal_accuracy": find_col(
            columns,
            ["ACCURACY"]
        ),

        "external_wc_accuracy": find_col(
            columns,
            ["PER AUDITED ACCURACY"]
        ),

        "external_woc_accuracy": find_col(
            columns,
            ["PER AUDITED ACCURACY - WOC"]
        ),

        "project": find_col(
            columns,
            ["PROJECT", "PROJECT NAME"]
        ),

        "site": find_col(columns, ["SITE", "LOCATION"]),

        "batch_no": find_col(
            columns,
            ["BATCH #", "BATCH NO", "BATCH NUMBER"]
        )
    }



# =========================================================
# ERROR RECORD IMPORT - BATCH UPSERT
# =========================================================

def import_error_sheet(
    con,
    dataframe,
    default_project_id=None,
    allowed_project_ids=None,
    occurrences=None,
    imported_at=None
):
    if dataframe is None or dataframe.empty:
        return 0

    if imported_at is None:
        imported_at = datetime.now().isoformat(timespec="microseconds")

    columns = get_error_columns(dataframe)
    if not columns["username"] or not columns["pro"]:
        raise ValueError("ERROR sheet must contain USERNAME and PRO columns.")

    imported = 0
    if occurrences is None:
        occurrences = {}
    project_cache = {}
    batch = []
    upsert_sql = """
        INSERT INTO error_records (
            record_key, billed_date, week, source, audit_type, biller_name,
            username, id_number, auditor, pro, zb_field, error_details,
            project_id, site, verified_error, imported_at
        )
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '', ?)
        ON CONFLICT (record_key) DO UPDATE SET
            billed_date = EXCLUDED.billed_date,
            week = EXCLUDED.week,
            source = EXCLUDED.source,
            audit_type = EXCLUDED.audit_type,
            biller_name = EXCLUDED.biller_name,
            username = EXCLUDED.username,
            id_number = EXCLUDED.id_number,
            auditor = EXCLUDED.auditor,
            pro = EXCLUDED.pro,
            zb_field = EXCLUDED.zb_field,
            error_details = EXCLUDED.error_details,
            project_id = COALESCE(error_records.project_id, EXCLUDED.project_id),
            site = EXCLUDED.site,
            imported_at = EXCLUDED.imported_at
    """

    project_sites_to_record = set()

    for _, row in dataframe.iterrows():
        username = dataframe_value(row, columns["username"])
        pro = dataframe_value(row, columns["pro"])
        if not username or not pro:
            continue

        project_name = dataframe_value(row, columns["project"])
        cache_key = normalize_text(project_name).casefold() or f"default:{default_project_id}"
        if cache_key not in project_cache:
            project_cache[cache_key] = resolve_workbook_project_id(
                con, project_name, default_project_id, allowed_project_ids
            )
        project_id = project_cache[cache_key]

        billed_date = parse_date(val(row, columns["billed_date"]))
        billed_date_text = billed_date.isoformat() if billed_date else ""
        source = dataframe_value(row, columns["source"])
        audit_type = dataframe_value(row, columns["audit_type"])
        biller_name = dataframe_value(row, columns["biller_name"])
        id_number = dataframe_value(row, columns["id_number"])
        auditor = dataframe_value(row, columns["auditor"])
        zb_field = dataframe_value(row, columns["zb_field"])
        error_details = dataframe_value(row, columns["error_details"])
        site = normalize_site_name(dataframe_value(row, columns["site"]))
        if site and project_id is not None:
            project_sites_to_record.add((int(project_id), site))
        week = week_for_billed_date(billed_date_text)

        fingerprint_parts = [
            billed_date_text, source, audit_type, biller_name, username,
            id_number, auditor, pro, zb_field, error_details
        ]
        base_fingerprint = fingerprint(fingerprint_parts, occurrence=0)
        occurrence = occurrences.get(base_fingerprint, 0)
        occurrences[base_fingerprint] = occurrence + 1
        record_key = fingerprint(fingerprint_parts, occurrence=occurrence)

        batch.append((
            record_key, billed_date_text, week, source, audit_type,
            biller_name, username, id_number, auditor, pro, zb_field,
            error_details, project_id, site,
            imported_at
        ))
        imported += 1
        if len(batch) >= 500:
            con.executemany(upsert_sql, batch)
            batch.clear()

    if batch:
        con.executemany(upsert_sql, batch)

    # Persist each distinct Project/Site pair once per workbook instead of
    # issuing one database round-trip for every imported error row.
    if project_sites_to_record:
        con.executemany(
            """
            INSERT INTO project_sites (project_id, site)
            VALUES (?, ?)
            ON CONFLICT (project_id, site) DO NOTHING
            """,
            sorted(project_sites_to_record)
        )

    return imported


# =========================================================
# ACCURACY RECORD IMPORT - BATCH UPSERT
# INTERNAL:
#   ACCURACY
#
# EXTERNAL:
#   PER AUDITED ACCURACY       = WC
#   PER AUDITED ACCURACY - WOC = WOC
# =========================================================

def import_accuracy_sheet(
    con,
    dataframe,
    sheet_name,
    default_project_id=None,
    allowed_project_ids=None,
    imported_at=None
):
    if dataframe is None or dataframe.empty:
        return 0

    sheet_name = normalize_text(sheet_name).upper()
    if sheet_name not in ("INTERNAL", "EXTERNAL"):
        raise ValueError("Invalid accuracy sheet.")

    columns = get_accuracy_columns(dataframe)
    # ACT EXTERNAL project-wide rows do not belong to an individual
    # Biller, so USER and NAME may both be absent for those rows.
    # Individual accuracy imports still require both fields.
    if not columns["audited"]:
        raise ValueError(f"{sheet_name} sheet must contain AUDITED.")

    if sheet_name == "INTERNAL":
        accuracy_types = [(INTERNAL_ACCURACY, columns["internal_accuracy"], columns["internal_errors"])]
    else:
        accuracy_types = [
            (EXTERNAL_ACCURACY[0], columns["external_wc_accuracy"], columns["internal_errors"]),
            (EXTERNAL_ACCURACY[1], columns["external_woc_accuracy"], columns["external_woc_errors"])
        ]

    # -----------------------------------------------------
    # PRELOAD EXISTING ROWS IN ONE QUERY
    # The old implementation ran a SELECT for every workbook
    # row, which caused long-running imports and Gunicorn
    # worker timeouts on larger ODS files.
    # -----------------------------------------------------
    source_row_numbers = [int(index) + 2 for index in dataframe.index]
    first_source_row = min(source_row_numbers) if source_row_numbers else 2
    last_source_row = max(source_row_numbers) if source_row_numbers else 1

    existing_by_key = {}
    existing_blank_by_key = {}
    latest_blank_import_by_project = {}

    existing_rows = con.execute(
        """
        SELECT
            id,
            username,
            record_date,
            accuracy_type,
            source_row,
            project_id,
            imported_at
        FROM accuracy_records
        WHERE sheet = ? AND source_row BETWEEN ? AND ?
        ORDER BY id DESC
        """,
        (sheet_name, first_source_row, last_source_row)
    ).fetchall()

    # Identify the latest import batch containing blank dates
    # for each project.
    for existing in existing_rows:
        if normalize_text(existing["record_date"]):
            continue

        project_key = (
            int(existing["project_id"])
            if existing["project_id"] is not None
            else None
        )

        batch_time = normalize_text(existing["imported_at"])

        if not batch_time:
            continue

        current_latest = latest_blank_import_by_project.get(project_key)

        if current_latest is None or batch_time > current_latest:
            latest_blank_import_by_project[project_key] = batch_time

    # Build exact matches and safe fallback matches.
    for existing in existing_rows:
        username_key = normalize_text(existing["username"])
        date_key = normalize_text(existing["record_date"])
        accuracy_type_key = normalize_text(existing["accuracy_type"])
        source_row_key = int(existing["source_row"])

        project_key = (
            int(existing["project_id"])
            if existing["project_id"] is not None
            else None
        )

        existing_id = int(existing["id"])

        exact_key = (
            username_key,
            date_key,
            accuracy_type_key,
            source_row_key,
            project_key
        )

        existing_by_key.setdefault(exact_key, existing_id)

        batch_time = normalize_text(existing["imported_at"])

        # Only use blank-date records from the latest blank-date
        # import batch for that project.
        if (
            not date_key
            and batch_time
            == latest_blank_import_by_project.get(project_key)
        ):
            fallback_key = (
                username_key,
                accuracy_type_key,
                source_row_key,
                project_key
            )

            existing_blank_by_key.setdefault(
                fallback_key,
                existing_id
            )

    imported = 0
    project_cache = {}
    # Cache the ACT/non-ACT lookup by project ID as well. Project
    # resolution is already cached by workbook project name, but without
    # this second cache the importer still queried projects once per row.
    act_project_cache = {}

    if imported_at is None:
        imported_at = datetime.now().isoformat(timespec="microseconds")

    updates = []
    inserts = []
    # Collect distinct project/site pairs and write them once after
    # processing the chunk. Avoid a PostgreSQL round trip per workbook row.
    project_sites_to_record = set()

    for dataframe_index, row in dataframe.iterrows():
        source_row = int(dataframe_index) + 2
        project_name = dataframe_value(row, columns["project"])
        cache_key = normalize_text(project_name).casefold() or f"default:{default_project_id}"
        if cache_key not in project_cache:
            project_cache[cache_key] = resolve_workbook_project_id(
                con, project_name, default_project_id, allowed_project_ids
            )
        project_id = project_cache[cache_key]

        if project_id not in act_project_cache:
            project_row = con.execute(
                "SELECT project_name FROM projects WHERE id = ?",
                (project_id,)
            ).fetchone()
            act_project_cache[project_id] = bool(
                project_row
                and normalize_text(project_row["project_name"]).casefold() == "act"
            )
        is_act_project = act_project_cache[project_id]

        username = (
            dataframe_value(row, columns["username"])
            if columns["username"] else ""
        )
        is_project_wide_act_external = (
            sheet_name == "EXTERNAL"
            and is_act_project
            and not username
        )
        if is_project_wide_act_external:
            # Stable project-wide key; this is not a Biller username.
            username = "__ACT_PROJECT_WIDE__"
        elif not username:
            raise ValueError(
                f"{sheet_name} sheet must contain USER "
                "for projects other than ACT EXTERNAL."
            )

        biller_name = dataframe_value(row, columns["biller_name"])
        if not biller_name and not is_project_wide_act_external:
            raise ValueError(
                f"{sheet_name} sheet must contain NAME "
                "for individual accuracy records."
            )

        source_month = dataframe_value(row, columns["month"])
        record_date = parse_accuracy_date(
            val(row, columns["date"]), source_month
        )
        date_text = record_date.isoformat() if record_date else ""
        month = record_date.strftime("%Y-%m") if record_date else source_month
        weekly = week_for_billed_date(record_date) if record_date else dataframe_value(row, columns["weekly"])
        batch_no = normalize_batch_no(dataframe_value(row, columns["batch_no"]))
        site = normalize_site_name(dataframe_value(row, columns["site"]))
        if site and project_id is not None:
            project_sites_to_record.add((int(project_id), site))
        audited = number_value(val(row, columns["audited"])) or 0
        bills_processed = number_value(val(row, columns["bills_processed"]))

        for accuracy_type, accuracy_column, error_column in accuracy_types:
            if not accuracy_column:
                continue
            accuracy_value = normalize_accuracy(val(row, accuracy_column))
            if accuracy_value is None or not 0 <= accuracy_value <= 100:
                continue
            errors = number_value(val(row, error_column)) or 0

            
            project_key = (
                int(project_id)
                if project_id is not None
                else None
            )

            key = (
                username,
                date_text,
                accuracy_type,
                source_row,
                project_key
            )

            values = (
                biller_name,
                month,
                weekly,
                date_text,
                accuracy_value,
                bills_processed,
                audited,
                errors,
                imported_at,
                site,
                batch_no
            )

            existing_id = existing_by_key.get(key)

            # If the exact date match is missing, check the
            # latest blank-date import batch for this project.
            if existing_id is None and date_text:
                fallback_key = (
                    username,
                    accuracy_type,
                    source_row,
                    project_key
                )

                existing_id = existing_blank_by_key.get(
                    fallback_key
                )

            if existing_id is not None:
                updates.append((*values, existing_id))
            else:
                inserts.append((
                    sheet_name,
                    username,
                    biller_name,
                    month,
                    weekly,
                    date_text,
                    accuracy_type,
                    accuracy_value,
                    bills_processed,
                    audited,
                    errors,
                    source_row,
                    imported_at,
                    project_id,
                    site,
                    batch_no
                ))

            imported += 1


    # Persist each distinct project/site mapping once per chunk.
    # ON CONFLICT keeps existing mappings untouched and makes retries safe.
    if project_sites_to_record:
        con.executemany(
            """
            INSERT INTO project_sites (project_id, site)
            VALUES (?, ?)
            ON CONFLICT (project_id, site) DO NOTHING
            """,
            sorted(project_sites_to_record)
        )

    # Execute database writes in batches instead of issuing one
    # SELECT + UPDATE/INSERT cycle per row.
    
    update_sql = """
        UPDATE accuracy_records SET
            biller_name = ?,
            month = ?,
            weekly = ?,
            record_date = ?,
            accuracy_value = ?,
            bills_processed = ?,
            audited = ?,
            errors = ?,
            imported_at = ?,
            site = ?,
            batch_no = ?
        WHERE id = ?
    """
    insert_sql = """
        INSERT INTO accuracy_records (
            sheet, username, biller_name, month, weekly, record_date,
            accuracy_type, accuracy_value, bills_processed, audited,
            errors, source_row, imported_at, project_id, site, batch_no
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """

    if is_postgres():
        # Psycopg executemany still executes one statement per record.
        # A single multi-row statement per chunk reduces database round trips
        # for large ODS imports while remaining inside the caller's transaction.
        batch_size = 2000

        update_columns = (
            "biller_name, month, weekly, record_date, accuracy_value, "
            "bills_processed, audited, errors, imported_at, site, batch_no, id"
        )
        update_assignments = """
            biller_name = incoming.biller_name,
            month = incoming.month,
            weekly = incoming.weekly,
            record_date = incoming.record_date,
            accuracy_value = incoming.accuracy_value,
            bills_processed = incoming.bills_processed,
            audited = incoming.audited,
            errors = incoming.errors,
            imported_at = incoming.imported_at,
            site = incoming.site,
            batch_no = incoming.batch_no
        """

        for offset in range(0, len(updates), batch_size):
            batch = updates[offset:offset + batch_size]
            row_placeholders = "(" + ", ".join(["?"] * 12) + ")"
            values_sql = ", ".join(
                [row_placeholders] * len(batch)
            )
            params = [
                value
                for record in batch
                for value in record
            ]
            con.execute(
                f"""
                UPDATE accuracy_records AS target
                SET {update_assignments}
                FROM (VALUES {values_sql}) AS incoming ({update_columns})
                WHERE target.id = incoming.id
                """,
                params
            )

        insert_columns = (
            "sheet, username, biller_name, month, weekly, record_date, "
            "accuracy_type, accuracy_value, bills_processed, audited, "
            "errors, source_row, imported_at, project_id, site, batch_no"
        )

        for offset in range(0, len(inserts), batch_size):
            batch = inserts[offset:offset + batch_size]
            row_placeholders = "(" + ", ".join(["?"] * 16) + ")"
            values_sql = ", ".join(
                [row_placeholders] * len(batch)
            )
            params = [
                value
                for record in batch
                for value in record
            ]
            con.execute(
                f"""
                INSERT INTO accuracy_records ({insert_columns})
                VALUES {values_sql}
                """,
                params
            )

    else:
        # Keep the existing SQLite-compatible path unchanged.
        batch_size = 500
        for offset in range(0, len(updates), batch_size):
            con.executemany(update_sql, updates[offset:offset + batch_size])
        for offset in range(0, len(inserts), batch_size):
            con.executemany(insert_sql, inserts[offset:offset + batch_size])

    return imported


# =========================================================
# COMPLETE WORKBOOK IMPORT
# =========================================================

def import_workbook(
    con,
    sheets,
    filename,
    uploaded_by,
    default_project_id=None,
    allowed_project_ids=None,
    source_sheet=None,
    import_metadata=None
):
    # Run the schema check once per workbook, not once per ODS chunk.
    ensure_accuracy_batch_column(con)

    total_imported = 0

    sheet_import_counts = {
        "ERROR": 0,
        "INTERNAL": 0,
        "EXTERNAL": 0
    }

    workbook_imported_at = datetime.now().isoformat(timespec="microseconds")

    if isinstance(sheets, ODSWorkbookSource):
        seen_supported_sheets = set()
        error_occurrences = {}

        # ODS parsing and database writes happen sheet-by-sheet in chunks.
        for sheet_name, dataframe in sheets.iter_chunks():
            seen_supported_sheets.add(sheet_name)

            if dataframe is None or dataframe.empty:
                continue

            if sheet_name == "ERROR":
                sheet_imported = import_error_sheet(
                    con,
                    dataframe,
                    default_project_id,
                    allowed_project_ids,
                    occurrences=error_occurrences,
                    imported_at=workbook_imported_at
                )

                sheet_import_counts["ERROR"] += sheet_imported
                total_imported += sheet_imported

            elif sheet_name in ("INTERNAL", "EXTERNAL"):
                sheet_imported = import_accuracy_sheet(
                    con,
                    dataframe,
                    sheet_name,
                    default_project_id,
                    allowed_project_ids,
                    imported_at=workbook_imported_at
                )

                sheet_import_counts[sheet_name] += sheet_imported
                total_imported += sheet_imported

        if not seen_supported_sheets:
            raise ValueError(
                "No supported sheets found. Expected ERROR, INTERNAL, or EXTERNAL."
            )

    else:
        error_dataframe = sheets.get("ERROR")
        internal_dataframe = sheets.get("INTERNAL")
        external_dataframe = sheets.get("EXTERNAL")

        if error_dataframe is not None:
            sheet_import_counts["ERROR"] += import_error_sheet(
                con,
                error_dataframe,
                default_project_id,
                allowed_project_ids,
                imported_at=workbook_imported_at
            )

        if internal_dataframe is not None:
            sheet_import_counts["INTERNAL"] += import_accuracy_sheet(
                con,
                internal_dataframe,
                "INTERNAL",
                default_project_id,
                allowed_project_ids,
                imported_at=workbook_imported_at
            )

        if external_dataframe is not None:
            sheet_import_counts["EXTERNAL"] += import_accuracy_sheet(
                con,
                external_dataframe,
                "EXTERNAL",
                default_project_id,
                allowed_project_ids,
                imported_at=workbook_imported_at
            )

        total_imported = sum(sheet_import_counts.values())
        
    # -----------------------------------------------------
    # EXACT MONTHLY REPLACEMENT FOR INTERNAL / EXTERNAL
    # Keep the previous import history, but remove older active
    # accuracy rows only for months/projects present in this
    # successfully imported workbook. Other months, sheets,
    # and projects remain untouched.
    # -----------------------------------------------------

    imported_scopes = con.execute(
        """
        SELECT DISTINCT
            sheet,
            month,
            project_id
        FROM accuracy_records
        WHERE sheet IN ('INTERNAL', 'EXTERNAL')
          AND imported_at = ?
          AND month IS NOT NULL
          AND TRIM(month) <> ''
        """,
        (workbook_imported_at,)
    ).fetchall()

    for scope in imported_scopes:
        scope_sheet = normalize_text(scope["sheet"]).upper()
        scope_month = normalize_text(scope["month"])
        scope_project_id = scope["project_id"]

        if scope_sheet not in ("INTERNAL", "EXTERNAL") or not scope_month:
            continue

        if scope_project_id is None:
            con.execute(
                """
                DELETE FROM accuracy_records
                WHERE sheet = ?
                  AND month = ?
                  AND project_id IS NULL
                  AND COALESCE(imported_at, '') <> ?
                """,
                (scope_sheet, scope_month, workbook_imported_at)
            )
        else:
            con.execute(
                """
                DELETE FROM accuracy_records
                WHERE sheet = ?
                  AND month = ?
                  AND project_id = ?
                  AND COALESCE(imported_at, '') <> ?
                """,
                (
                    scope_sheet,
                    scope_month,
                    int(scope_project_id),
                    workbook_imported_at
                )
            )

    # -----------------------------------------------------
    # IMPORT HISTORY
    # Detect actual database columns to support both
    # older schemas and the expanded Supabase schema.
    # -----------------------------------------------------

    imported_at = datetime.now().isoformat(timespec="seconds")

    source_sheet = normalize_text(source_sheet).upper()
    months_covered = []
    if source_sheet in ("INTERNAL", "EXTERNAL"):
        month_rows = con.execute(
            """
            SELECT DISTINCT month
            FROM accuracy_records
            WHERE sheet = ?
              AND imported_at = ?
              AND month IS NOT NULL
              AND TRIM(month) <> ''
            ORDER BY month
            """,
            (source_sheet, workbook_imported_at)
        ).fetchall()
        months_covered = [
            normalize_text(row["month"])
            for row in month_rows
            if normalize_text(row["month"])
        ]

    replacement_note = ""
    if source_sheet in ("INTERNAL", "EXTERNAL"):
        replacement_note = (
            "Exact-month replacement applied only to the listed month/project scopes; other months and sheets were kept."
            if months_covered
            else "No month scope detected; no monthly replacement was applied."
        )

    if import_metadata is not None:
        import_metadata.update({
            "sheet_name": source_sheet,
            "months_covered": months_covered,
            "replacement_note": replacement_note,
            "records_imported": total_imported
        })

    if is_postgres():
        history_columns = {
            row["column_name"]
            for row in con.execute(
                """
                SELECT column_name
                FROM information_schema.columns
                WHERE table_schema = current_schema()
                  AND table_name = 'import_history'
                """
            ).fetchall()
        }
    else:
        history_columns = {
            row["name"]
            for row in con.execute(
                "PRAGMA table_info(import_history)"
            ).fetchall()
        }

    history_data = {
        "filename": secure_filename(filename or "source"),
        "uploaded_by": normalize_text(uploaded_by),
        "imported_by": normalize_text(uploaded_by),
        "records_imported": total_imported,
        "imported_at": imported_at,
        "sheet_name": source_sheet,
        "months_covered": ", ".join(months_covered),
        "replacement_note": replacement_note,
        "status": "SUCCESS"
    }

    insert_columns = [
        column
        for column in history_data
        if column in history_columns
    ]

    if not insert_columns:
        raise RuntimeError(
            "No compatible columns found in import_history."
        )

    columns_sql = ", ".join(insert_columns)
    placeholders = ", ".join(["?"] * len(insert_columns))

    values = tuple(
        history_data[column]
        for column in insert_columns
    )

    con.execute(
        f"""
        INSERT INTO import_history ({columns_sql})
        VALUES ({placeholders})
        """,
        values
    )

    # -----------------------------------------------------
    # ACTIVITY LOG
    # -----------------------------------------------------

    con.execute(
        """
        INSERT INTO activity_logs
            (username, action, details, created_at)
        VALUES (?, ?, ?, ?)
        """,
        (
            normalize_text(uploaded_by),
            "WORKBOOK IMPORT",
        (
            f"{filename}: {total_imported} rows imported or updated | "
            f"ERROR: {sheet_import_counts['ERROR']} | "
            f"INTERNAL: {sheet_import_counts['INTERNAL']} | "
            f"EXTERNAL: {sheet_import_counts['EXTERNAL']}"
        ),
            imported_at
        )
    )

    return total_imported


# =========================================================
# ACCURACY FORMATTING
# =========================================================

def format_accuracy(value):

    if value is None:
        return "—"

    try:
        return f"{float(value):.2f}%"
    except (TypeError, ValueError):
        return "—"


def weighted_accuracy(rows):

    total_audited = 0.0
    total_errors = 0.0

    for row in rows:

        audited = number_value(row["audited"])
        errors = number_value(row["errors"])

        if audited is not None:
            total_audited += audited

        if errors is not None:
            total_errors += errors

    if total_audited <= 0:
        return None

    result = (
        (total_audited - total_errors)
        / total_audited
    ) * 100

    return max(0.0, min(100.0, result))


def accuracy_totals(rows):

    total_audited = sum(
        number_value(row["audited"]) or 0
        for row in rows
    )

    total_errors = sum(
        number_value(row["errors"]) or 0
        for row in rows
    )

    return {
        "audited": total_audited,
        "errors": total_errors,
        "accuracy": weighted_accuracy(rows)
    }


# =========================================================
# MONTH FILTER HELPERS
# =========================================================

def get_biller_months(username, project_ids=None):

    project_ids = list(project_ids or [])

    if not project_ids:
        return []

    placeholders = ",".join(
        ["?"] * len(project_ids)
    )

    with db() as con:

        rows = con.execute(
            f"""
            SELECT DISTINCT month
            FROM accuracy_records
            WHERE username = ?
            AND project_id IN ({placeholders})
            AND month IS NOT NULL
            AND TRIM(month) <> ''
            ORDER BY month DESC
            """,
            (username, *project_ids)
        ).fetchall()

    return [
        row["month"]
        for row in rows
    ]


def selected_month_value(months, requested=None):

    if requested and requested in months:
        return requested

    return months[0] if months else ""


def month_year_options(project_ids=None):

    project_ids = list(project_ids or [])

    if not project_ids:
        return []

    placeholders = ",".join(
        ["?"] * len(project_ids)
    )

    with db() as con:

        rows = con.execute(
            f"""
            SELECT DISTINCT month
            FROM accuracy_records
            WHERE project_id IN ({placeholders})
            AND month IS NOT NULL
            AND TRIM(month) <> ''
            ORDER BY month DESC
            """,
            tuple(project_ids)
        ).fetchall()

    return [
        row["month"]
        for row in rows
    ]


# =========================================================
# ACCURACY RECORD RETRIEVAL
# =========================================================

def get_accuracy_rows(
    project_ids,
    username=None,
    month=None,
    sheet=None,
    accuracy_type=None
):

    project_ids = list(project_ids or [])

    if not project_ids:
        return []

    placeholders = ",".join(
        ["?"] * len(project_ids)
    )

    conditions = [
        f"ar.project_id IN ({placeholders})"
    ]

    params = list(project_ids)

    if username:
        conditions.append("ar.username = ?")
        params.append(username)

    if month:
        conditions.append("ar.month = ?")
        params.append(month)

    if sheet:
        conditions.append("ar.sheet = ?")
        params.append(sheet)

    if accuracy_type:
        conditions.append("ar.accuracy_type = ?")
        params.append(accuracy_type)

    where_clause = " AND ".join(conditions)

    with db() as con:

        rows = con.execute(
            f"""
            SELECT
                ar.id,
                ar.sheet,
                ar.username,
                ar.biller_name,
                ar.month,
                ar.weekly,
                ar.record_date,
                ar.accuracy_type,
                ar.accuracy_value,
                ar.bills_processed,
                ar.audited,
                ar.errors,
                ar.source_row,
                ar.imported_at,
                ar.project_id,
                p.project_name

            FROM accuracy_records ar

            LEFT JOIN projects p
                ON p.id = ar.project_id

            WHERE {where_clause}

            ORDER BY
                ar.record_date DESC,
                ar.username,
                ar.accuracy_type
            """,
            tuple(params)
        ).fetchall()

    return [dict(row) for row in rows]


# =========================================================
# GROUP ACCURACY ROWS
# =========================================================

def group_accuracy_rows(
    rows,
    group_by="username"
):

    allowed_group_fields = {
        "username",
        "project_id",
        "accuracy_type",
        "month",
        "weekly",
        "record_date"
    }

    if group_by not in allowed_group_fields:
        raise ValueError("Invalid grouping field.")

    grouped = {}

    for row in rows:

        key = row.get(group_by)

        grouped.setdefault(key, []).append(row)

    return grouped


# =========================================================
# PERIOD DATE HELPERS
# =========================================================

def get_period_start(value, period="MONTHLY"):

    parsed = parse_date(value)

    if not parsed:
        return None

    period = normalize_text(period).upper()

    if period == "DAILY":
        return parsed

    if period == "WEEKLY":

        return parsed - timedelta(
            days=parsed.weekday()
        )

    if period == "MONTHLY":

        return parsed.replace(day=1)

    raise ValueError(
        "Period must be DAILY, WEEKLY, or MONTHLY."
    )


def get_period_end(value, period="MONTHLY"):

    start = get_period_start(value, period)

    if not start:
        return None

    period = normalize_text(period).upper()

    if period == "DAILY":
        return start

    if period == "WEEKLY":
        return start + timedelta(days=6)

    if period == "MONTHLY":

        if start.month == 12:
            next_month = date(
                start.year + 1,
                1,
                1
            )
        else:
            next_month = date(
                start.year,
                start.month + 1,
                1
            )

        return next_month - timedelta(days=1)

    raise ValueError(
        "Period must be DAILY, WEEKLY, or MONTHLY."
    )


def previous_period_start(start, period="MONTHLY"):

    if not start:
        return None

    period = normalize_text(period).upper()

    if period == "DAILY":
        return start - timedelta(days=1)

    if period == "WEEKLY":
        return start - timedelta(days=7)

    if period == "MONTHLY":

        if start.month == 1:
            return date(
                start.year - 1,
                12,
                1
            )

        return date(
            start.year,
            start.month - 1,
            1
        )

    raise ValueError(
        "Period must be DAILY, WEEKLY, or MONTHLY."
    )


# =========================================================
# GET ACCURACY ROWS FOR A DATE PERIOD
# =========================================================

def get_period_rows(
    project_ids,
    start_date,
    end_date,
    username=None,
    accuracy_type=None
):

    project_ids = list(project_ids or [])

    if not project_ids:
        return []

    start_date = parse_date(start_date)
    end_date = parse_date(end_date)

    if not start_date or not end_date:
        return []

    placeholders = ",".join(
        ["?"] * len(project_ids)
    )

    conditions = [
        f"ar.project_id IN ({placeholders})",
        "ar.record_date >= ?",
        "ar.record_date <= ?"
    ]

    params = [
        *project_ids,
        start_date.isoformat(),
        end_date.isoformat()
    ]

    if username:
        conditions.append("ar.username = ?")
        params.append(username)

    if accuracy_type:
        conditions.append("ar.accuracy_type = ?")
        params.append(accuracy_type)

    where_clause = " AND ".join(conditions)

    with db() as con:

        rows = con.execute(
            f"""
            SELECT
                ar.*,
                p.project_name

            FROM accuracy_records ar

            LEFT JOIN projects p
                ON p.id = ar.project_id

            WHERE {where_clause}

            ORDER BY ar.record_date
            """,
            tuple(params)
        ).fetchall()

    return [dict(row) for row in rows]


# =========================================================
# IMPROVEMENT CALCULATION
# =========================================================

def calculate_improvement(
    current_accuracy,
    previous_accuracy
):

    if current_accuracy is None:
        return {
            "change": None,
            "status": "No Data",
            "note": "No current accuracy data available."
        }

    if previous_accuracy is None:
        return {
            "change": None,
            "status": "New Record",
            "note": (
                "New Record. No previous period "
                "is available for comparison."
            )
        }

    change = (
        current_accuracy - previous_accuracy
    )

    if change > 0.000001:

        status = "Improved"

        note = (
            f"Improved by {change:.2f}%"
        )

    elif change < -0.000001:

        status = "Declined"

        note = (
            f"Declined by {abs(change):.2f}%"
        )

    else:

        status = "No Change"

        change = 0.0

        note = "No change from the previous period."

    if current_accuracy < 90:

        note += ", but still below 90%."

    else:

        note += "."

    return {
        "change": change,
        "status": status,
        "note": note
    }


# =========================================================
# ACCURACY MONITORING
# =========================================================

def get_accuracy_monitoring(
    project_ids,
    period="MONTHLY"
):

    project_ids = list(project_ids or [])

    period = normalize_text(period).upper()

    if period not in (
        "DAILY",
        "WEEKLY",
        "MONTHLY"
    ):
        period = "MONTHLY"

    if not project_ids:
        return []

    placeholders = ",".join(
        ["?"] * len(project_ids)
    )

    with db() as con:

        rows = con.execute(
            f"""
            SELECT
                ar.project_id,
                p.project_name,
                ar.username,
                ar.biller_name,
                ar.accuracy_type,
                ar.record_date,
                ar.audited,
                ar.errors,
                ar.accuracy_value

            FROM accuracy_records ar

            LEFT JOIN projects p
                ON p.id = ar.project_id

            WHERE ar.project_id IN ({placeholders})
            AND ar.record_date IS NOT NULL
            AND TRIM(ar.record_date) <> ''

            ORDER BY
                ar.project_id,
                ar.username,
                ar.accuracy_type,
                ar.record_date
            """,
            tuple(project_ids)
        ).fetchall()

    source_rows = [dict(row) for row in rows]

    # -----------------------------------------------------
    # Group by project, biller, and accuracy type
    # -----------------------------------------------------

    grouped = {}

    for row in source_rows:

        key = (
            row["project_id"],
            row["username"],
            row["accuracy_type"]
        )

        grouped.setdefault(key, []).append(row)

    monitoring = []

    for key, biller_rows in grouped.items():

        project_id, username, accuracy_type = key

        valid_dates = [
            parse_date(row["record_date"])
            for row in biller_rows
        ]

        valid_dates = [
            value
            for value in valid_dates
            if value is not None
        ]

        if not valid_dates:
            continue

        latest_date = max(valid_dates)

        current_start = get_period_start(
            latest_date,
            period
        )

        current_end = get_period_end(
            latest_date,
            period
        )

        previous_start = previous_period_start(
            current_start,
            period
        )

        previous_end = current_start - timedelta(days=1)

        # -------------------------------------------------
        # Current period records
        # -------------------------------------------------

        current_rows = [
            row
            for row in biller_rows
            if (
                parse_date(row["record_date"])
                and current_start
                <= parse_date(row["record_date"])
                <= current_end
            )
        ]

        # -------------------------------------------------
        # Previous period records
        # -------------------------------------------------

        previous_rows = [
            row
            for row in biller_rows
            if (
                parse_date(row["record_date"])
                and previous_start
                <= parse_date(row["record_date"])
                <= previous_end
            )
        ]

        current_accuracy = weighted_accuracy(
            current_rows
        )

        previous_accuracy = weighted_accuracy(
            previous_rows
        )

        totals = accuracy_totals(
            current_rows
        )

        improvement = calculate_improvement(
            current_accuracy,
            previous_accuracy
        )

        first = biller_rows[0]

        monitoring.append({

            "project_id": project_id,

            "project_name": (
                first.get("project_name")
                or "Unassigned"
            ),

            "username": username,

            "biller_name": (
                first.get("biller_name")
                or username
            ),

            "accuracy_type": accuracy_type,

            "period": period,

            "period_start": current_start.isoformat(),

            "period_end": current_end.isoformat(),

            "previous_accuracy": previous_accuracy,

            "current_accuracy": current_accuracy,

            "audited": totals["audited"],

            "errors": totals["errors"],

            "change": improvement["change"],

            "status": improvement["status"],

            "note": improvement["note"]

        })

    monitoring.sort(
        key=lambda item: (
            item["project_name"] or "",
            item["biller_name"] or "",
            item["accuracy_type"] or ""
        )
    )

    return monitoring


# =========================================================
# BELOW 90% ACCURACY FILTER
# =========================================================

def get_below_90_accuracy(monitoring):

    result = {
        INTERNAL_ACCURACY: [],
        EXTERNAL_ACCURACY[0]: [],
        EXTERNAL_ACCURACY[1]: []
    }

    for row in monitoring:

        accuracy_type = row["accuracy_type"]

        accuracy = row["current_accuracy"]

        if accuracy is None or accuracy >= 90:
            continue

        if accuracy_type in result:
            result[accuracy_type].append(row)

    return result


# =========================================================
# INDEX / HOME
# =========================================================

@app.route("/")
def index():

    if not session.get("user_id"):
        return redirect(url_for("login"))

    role = normalize_text(
        session.get("role")
    ).lower()

    if role == "admin":
        return redirect(url_for("admin_dashboard"))

    if role == "qc":
        return redirect(url_for("qc_dashboard"))

    if role == "biller":
        return redirect(url_for("biller_dashboard"))

    if role == "supervisor":
        return redirect(url_for("supervisor_dashboard"))

    session.clear()

    flash("Invalid account role. Please log in again.", "danger")

    return redirect(url_for("login"))


# =========================================================
# LOGIN
# =========================================================

@app.route("/login", methods=["GET", "POST"])
def login():

    if session.get("user_id"):
        return redirect(url_for("index"))

    if request.method == "POST":

        validate_csrf()

        username = normalize_text(
            request.form.get("username")
        )

        password = request.form.get("password", "")

        if not username or not password:
            flash(
                "Please enter your username and password.",
                "warning"
            )

            return redirect(url_for("login"))

        with db() as con:

            user = con.execute(
                """
                SELECT
                    id,
                    username,
                    password_hash,
                    role,
                    display_name,
                    active
                FROM users
                WHERE LOWER(username) = LOWER(?)
                """,
                (username,)
            ).fetchone()

        if not user or not user["active"]:

            flash(
                "Invalid username or password.",
                "danger"
            )

            return redirect(url_for("login"))

        if not check_password_hash(
            user["password_hash"],
            password
        ):

            flash(
                "Invalid username or password.",
                "danger"
            )

            return redirect(url_for("login"))

        role = normalize_text(
            user["role"]
        ).lower()

        if role not in ("admin", "biller", "qc", "supervisor"):

            flash(
                "This account has an invalid role.",
                "danger"
            )

            return redirect(url_for("login"))

        session.clear()

        session["user_id"] = user["id"]
        session["username"] = user["username"]
        session["role"] = role
        session["display_name"] = (
            user["display_name"]
            or user["username"]
        )
        session["csrf_token"] = secrets.token_hex(32)

        log_action(
            user["username"],
            "LOGIN",
            f"{role.upper()} logged in"
        )

        flash(
            f"Welcome, {session['display_name']}!",
            "success"
        )

        return redirect(url_for("index"))

    return render_template("login.html")



# =========================================================
# LOGOUT
# =========================================================

@app.route("/logout", methods=["POST"])
@login_required
def logout():

    validate_csrf()

    username = session.get("username", "")

    log_action(
        username,
        "LOGOUT",
        "User logged out"
    )

    session.clear()

    flash(
        "You have been logged out.",
        "success"
    )

    return redirect(url_for("login"))





# =========================================================
# DASHBOARD ACCURACY TREND GRAPH
# =========================================================
def build_dashboard_graph_context(allowed_project_ids=None, username=None, site_filter=None):
    graph_period = normalize_text(request.args.get("graph_period")).lower() or "monthly"
    account_site = normalize_site_name(site_filter) if site_filter else ""
    graph_site = normalize_site_name(request.args.get("graph_site")) or account_site or "all"
    if account_site:
        graph_site = account_site
    if graph_period not in ("daily", "weekly", "monthly"):
        graph_period = "daily"

    allowed_set = None if allowed_project_ids is None else {int(v) for v in allowed_project_ids}

    with db() as con:
        project_rows = con.execute(
            "SELECT id, project_name, active FROM projects ORDER BY project_name"
        ).fetchall()

        site_rows = con.execute(
            "SELECT project_id, site FROM project_sites ORDER BY site"
        ).fetchall()
        project_site_map = {}
        for site_row in site_rows:
            project_site_map.setdefault(int(site_row["project_id"]), []).append(site_row["site"])

        projects = []
        for row in project_rows:
            pid = int(row["id"])
            if not bool(con_value(row, "active", 1)):
                continue
            if allowed_set is not None and pid not in allowed_set:
                continue
            projects.append({
                "id": pid,
                "project_name": row["project_name"],
                "sites": ", ".join(project_site_map.get(pid, []))
            })

        selected_project = normalize_text(request.args.get("graph_project_id")) or "all"
        visible_ids = {p["id"] for p in projects}
        if selected_project != "all":
            try:
                selected_id = int(selected_project)
            except (TypeError, ValueError):
                selected_id = None
            if selected_id not in visible_ids:
                selected_project = "all"

        graph_sites = (
            [account_site] if account_site else sorted({
                site for pid, values in project_site_map.items()
                if allowed_set is None or pid in allowed_set
                for site in values
            }, key=str.casefold)
        )

        # The dashboard graph can contain many years of imported rows.
        # Aggregate inside the database instead of materializing every row
        # and parsing dates/numbers in Python on each page request.
        ensure_accuracy_batch_column(con)

        conditions = [
            "record_date IS NOT NULL",
            "TRIM(record_date) != ''",
            "record_date >= ?",
            "(NOT (LOWER(TRIM(COALESCE(username, ''))) = '__act_project_wide__' "
            "AND UPPER(TRIM(COALESCE(sheet, ''))) = 'EXTERNAL' "
            "AND project_id IN (SELECT id FROM projects "
            "WHERE UPPER(TRIM(COALESCE(project_name, ''))) = 'ACT')) "
            "OR imported_at = (SELECT MAX(latest_ar.imported_at) "
            "FROM accuracy_records latest_ar "
            "WHERE latest_ar.project_id = accuracy_records.project_id "
            "AND LOWER(TRIM(COALESCE(latest_ar.username, ''))) = '__act_project_wide__' "
            "AND UPPER(TRIM(COALESCE(latest_ar.sheet, ''))) = 'EXTERNAL' "
            "AND latest_ar.imported_at IS NOT NULL "
            "AND COALESCE(NULLIF(TRIM(latest_ar.month), ''), SUBSTR(latest_ar.record_date, 1, 7)) "
            "= COALESCE(NULLIF(TRIM(accuracy_records.month), ''), SUBSTR(accuracy_records.record_date, 1, 7))))"
        ]
        params = ["2026-01-01"]

        if graph_site != "all":
            conditions.append("LOWER(TRIM(COALESCE(site, ''))) = LOWER(?)")
            params.append(graph_site)

        if allowed_set is not None:
            if not allowed_set:
                conditions.append("1 = 0")
            else:
                placeholders = ", ".join(["?"] * len(allowed_set))
                conditions.append(f"project_id IN ({placeholders})")
                params.extend(sorted(allowed_set))

        if selected_project != "all":
            conditions.append("project_id = ?")
            params.append(int(selected_project))

        if username:
            # Include ACT's shared project-wide EXTERNAL rows for assigned ACT
            # billers, while keeping their own rows for all other accuracy data.
            conditions.append(
                "(LOWER(COALESCE(username, '')) = LOWER(?) OR "
                "(LOWER(TRIM(COALESCE(username, ''))) = '__act_project_wide__' "
                "AND UPPER(TRIM(COALESCE(sheet, ''))) = 'EXTERNAL' "
                "AND project_id IN (SELECT id FROM projects "
                "WHERE UPPER(TRIM(COALESCE(project_name, ''))) = 'ACT')))"
            )
            params.append(normalize_text(username))

        where_sql = " AND ".join(conditions)

        batch_rows = con.execute(
            f"""
            SELECT DISTINCT TRIM(COALESCE(batch_no, '')) AS batch_no
            FROM accuracy_records
            WHERE {where_sql}
              AND TRIM(COALESCE(batch_no, '')) != ''
            ORDER BY batch_no DESC
            """,
            tuple(params)
        ).fetchall()

        graph_batch_options = sorted({
            normalize_batch_no(row["batch_no"])
            for row in batch_rows
            if normalize_batch_no(row["batch_no"])
        }, reverse=True)

        graph_selected_batch = normalize_batch_no(request.args.get("graph_batch")) or "all"
        if graph_selected_batch != "all" and graph_selected_batch not in graph_batch_options:
            graph_selected_batch = "all"

        aggregate_conditions = list(conditions)
        aggregate_params = list(params)
        if graph_selected_batch != "all":
            aggregate_conditions.append(f"{batch_no_sql_expression()} = ?")
            aggregate_params.append(graph_selected_batch)

        aggregate_where = " AND ".join(aggregate_conditions)

        if graph_period == "monthly":
            # Use the same month field/fallback as ACT External Monitoring.
            period_expression = "COALESCE(NULLIF(TRIM(month), ''), SUBSTR(record_date, 1, 7))"
        elif graph_period == "weekly":
            if is_postgres():
                period_expression = "TO_CHAR(DATE_TRUNC('week', record_date::date), 'YYYY-MM-DD')"
            else:
                period_expression = (
                    "DATE(record_date, '-' || "
                    "((CAST(STRFTIME('%w', record_date) AS INTEGER) + 6) % 7) || ' days')"
                )
        else:
            period_expression = "SUBSTR(record_date, 1, 10)"

        accuracy_type_expression = """
            CASE
                WHEN UPPER(REPLACE(REPLACE(TRIM(COALESCE(accuracy_type, '')), '-', '_'), ' ', '_'))
                    IN ('INTERNAL', 'INTERNAL_ACCURACY', 'ACCURACY')
                    THEN 'INTERNAL'
                WHEN UPPER(REPLACE(REPLACE(TRIM(COALESCE(accuracy_type, '')), '-', '_'), ' ', '_'))
                    IN ('EXTERNAL_WC', 'EXTERNAL_WC_ACCURACY', 'WC', 'PER_AUDITED_ACCURACY')
                    THEN 'EXTERNAL_WC'
                WHEN UPPER(REPLACE(REPLACE(TRIM(COALESCE(accuracy_type, '')), '-', '_'), ' ', '_'))
                    IN ('EXTERNAL_WOC', 'EXTERNAL_WOC_ACCURACY', 'WOC', 'PER_AUDITED_ACCURACY___WOC')
                    THEN 'EXTERNAL_WOC'
                ELSE NULL
            END
        """

        # Import normalizes audited/errors to numeric values stored as text.
        # Removing commas keeps SQL aggregation compatible with older rows.
        audited_expression = (
            "CAST(COALESCE(NULLIF(REPLACE(TRIM(COALESCE(audited, '0')), ',', ''), ''), '0') "
            "AS DOUBLE PRECISION)"
        )
        errors_expression = (
            "CAST(COALESCE(NULLIF(REPLACE(TRIM(COALESCE(errors, '0')), ',', ''), ''), '0') "
            "AS DOUBLE PRECISION)"
        )

        aggregate_rows = con.execute(
            f"""
            SELECT
                {period_expression} AS period_key,
                {accuracy_type_expression} AS accuracy_kind,
                SUM({audited_expression}) AS audited_total,
                SUM({errors_expression}) AS errors_total,
                AVG(CASE
                    WHEN LOWER(TRIM(COALESCE(username, ''))) = '__act_project_wide__'
                     AND UPPER(TRIM(COALESCE(sheet, ''))) = 'EXTERNAL'
                     AND project_id IN (SELECT id FROM projects
                         WHERE UPPER(TRIM(COALESCE(project_name, ''))) = 'ACT')
                    THEN accuracy_value
                    ELSE NULL
                END) AS project_imported_accuracy
            FROM accuracy_records
            WHERE {aggregate_where}
            GROUP BY {period_expression}, {accuracy_type_expression}
            HAVING {accuracy_type_expression} IS NOT NULL
            ORDER BY period_key
            """,
            tuple(aggregate_params)
        ).fetchall()

    period_totals = {}
    for row in aggregate_rows:
        key = normalize_text(row["period_key"])
        kind = normalize_text(row["accuracy_kind"])
        if not key or kind not in ("INTERNAL", "EXTERNAL_WC", "EXTERNAL_WOC"):
            continue
        if key < ("2026-01" if graph_period == "monthly" else "2026-01-01"):
            continue
        totals = period_totals.setdefault(
            key,
            {
                name: {"audited": 0.0, "errors": 0.0, "project_imported_accuracy": None}
                for name in ("INTERNAL", "EXTERNAL_WC", "EXTERNAL_WOC")
            }
        )
        totals[kind]["audited"] += number_value(row["audited_total"]) or 0
        totals[kind]["errors"] += number_value(row["errors_total"]) or 0
        imported_accuracy = number_value(row["project_imported_accuracy"])
        if imported_accuracy is not None:
            totals[kind]["project_imported_accuracy"] = imported_accuracy

    labels = sorted(period_totals)

    def series(kind):
        values = []
        for key in labels:
            totals = period_totals[key][kind]
            # ACT project-wide EXTERNAL accuracy must use the exact imported
            # workbook value, not a recalculation from audited/errors.
            if kind in ("EXTERNAL_WC", "EXTERNAL_WOC") and totals["project_imported_accuracy"] is not None:
                values.append(totals["project_imported_accuracy"])
            else:
                values.append(calculate_weighted_accuracy(
                    totals["audited"], totals["errors"]
                ))
        return values

    return {
        "graph_projects": projects,
        "graph_selected_project": selected_project,
        "graph_site": graph_site,
        "graph_sites": graph_sites,
        "graph_period": graph_period,
        "graph_batch_options": graph_batch_options,
        "graph_selected_batch": graph_selected_batch,
        "graph_labels": labels,
        "graph_internal": series("INTERNAL"),
        "graph_external_wc": series("EXTERNAL_WC"),
        "graph_external_woc": series("EXTERNAL_WOC")
    }

# =========================================================
# ADMIN DASHBOARD
# =========================================================

@app.route("/admin")
@login_required
@admin_required
def admin_dashboard():
    with db() as con:
        total_errors = con.execute(
            "SELECT COUNT(*) AS total FROM error_records"
        ).fetchone()
        disputed = con.execute(
            """
            SELECT COUNT(*) AS total
            FROM error_records
            WHERE UPPER(TRIM(COALESCE(verified_error, ''))) = 'N'
            """
        ).fetchone()
        pending = con.execute(
            """
            SELECT COUNT(*) AS total
            FROM error_records
            WHERE verified_error IS NULL OR TRIM(verified_error) = ''
            """
        ).fetchone()
        imports = con.execute(
            "SELECT COUNT(*) AS total FROM import_history"
        ).fetchone()
        verified = con.execute(
            """
            SELECT COUNT(*) AS total
            FROM error_records
            WHERE UPPER(TRIM(COALESCE(verified_error, ''))) = 'Y'
            """
        ).fetchone()
        active_users = con.execute(
            "SELECT COUNT(*) AS total FROM users WHERE active = 1"
        ).fetchone()

    counts = {
        "errors": int(total_errors["total"] or 0),
        "disputed": int(disputed["total"] or 0),
        "pending": int(pending["total"] or 0),
        "imports": int(imports["total"] or 0),
        "verified": int(verified["total"] or 0),
        "active_users": int(active_users["total"] or 0)
    }

    graph_context = build_dashboard_graph_context(allowed_project_ids=None)
    return render_template("admin.html", counts=counts, **graph_context)


@app.route("/admin/workbook-import")
@login_required
@admin_required
def admin_workbook_import():
    with db() as con:
        projects = con.execute(
            """
            SELECT id, project_name
            FROM projects
            WHERE active = 1
            ORDER BY project_name
            """
        ).fetchall()

    return render_template(
        "workbook_import.html",
        projects=projects
    )


@app.route("/qc/workbook-import")
@login_required
@qc_required
def qc_workbook_import():
    project_ids = get_user_project_ids()
    projects = []

    if project_ids:
        placeholders = ", ".join(["?"] * len(project_ids))
        with db() as con:
            rows = con.execute(
                f"""
                SELECT id, project_name
                FROM projects
                WHERE active = 1
                  AND id IN ({placeholders})
                ORDER BY project_name
                """,
                tuple(project_ids)
            ).fetchall()
        projects = [dict(row) for row in rows]

    return render_template(
        "qc_workbook_import.html",
        projects=projects
    )


@app.route("/admin/billers-below-90")
@login_required
@admin_required
def admin_billers_below_90():
    accuracy_context = build_accuracy_context(
        allowed_project_ids=None,
        selected_project=normalize_text(request.args.get("project_id")) or "all",
        period_type=normalize_text(request.args.get("period")).lower() or "monthly",
        selected_period=normalize_text(request.args.get("date")),
        below_from_date=normalize_text(request.args.get("below_from")),
        below_to_date=normalize_text(request.args.get("below_to")),
        below_category=normalize_text(request.args.get("below_category")).lower() or "all",
        below_batch=normalize_batch_no(request.args.get("below_batch")) or "all"
    )
    return render_template("billers_below_90.html", **accuracy_context)


@app.route("/admin/accuracy-improvement")
@login_required
@admin_required
def admin_accuracy_improvement():
    # This page only renders the current-vs-previous comparison table.
    # Skip building the separate period-history context: that recursively
    # reloads and re-aggregates the full accuracy dataset without being used
    # by this template, increasing memory use and request time on Render.
    accuracy_context = build_accuracy_context(
        allowed_project_ids=None,
        selected_project=normalize_text(request.args.get("project_id")) or "all",
        period_type=normalize_text(request.args.get("period")).lower() or "monthly",
        selected_period=normalize_text(request.args.get("date")),
        below_from_date=normalize_text(request.args.get("below_from")),
        below_to_date=normalize_text(request.args.get("below_to")),
        below_category=normalize_text(request.args.get("below_category")).lower() or "all",
        include_history=False
    )
    return render_template("accuracy_improvement.html", **accuracy_context)


# =========================================================
# ADMIN WORKBOOK UPLOAD
# =========================================================

@app.route("/admin/upload", methods=["POST"])
@login_required
@admin_required
def upload_workbook():
    validate_csrf()

    selected_project = normalize_text(request.form.get("project_id")) or "all"
    default_project_id = None
    if selected_project != "all":
        try:
            default_project_id = int(selected_project)
        except ValueError:
            flash("Invalid project selection.", "danger")
            return redirect(url_for("admin_workbook_import"))
        with db() as con:
            valid = con.execute(
                "SELECT id FROM projects WHERE id = ? AND active = 1",
                (default_project_id,)
            ).fetchone()
        if not valid:
            flash("Selected project does not exist or is inactive.", "danger")
            return redirect(url_for("admin_workbook_import"))

    upload_specs = (
        ("error_file", "ERROR"),
        ("internal_file", "INTERNAL"),
        ("external_file", "EXTERNAL")
    )

    try:
        upload_items = []
        for field_name, sheet_name in upload_specs:
            uploaded_file = request.files.get(field_name)
            if not uploaded_file or not uploaded_file.filename:
                continue

            filename = secure_filename(uploaded_file.filename)
            if os.path.splitext(filename)[1].lower() != ".ods":
                raise ValueError(f"{sheet_name} upload must be an ODS file.")

            sheets = read_source(
                uploaded_file,
                csv_sheet=sheet_name,
                single_sheet=True
            )
            upload_items.append((sheet_name, filename, sheets))

        if not upload_items:
            raise ValueError("Please select at least one ODS file.")

        total_imported = 0
        import_results = []

        # One transaction for the selected files: if one fails validation,
        # the selected group is rolled back rather than partially imported.
        with db() as con:
            for sheet_name, filename, sheets in upload_items:
                metadata = {}
                imported = import_workbook(
                    con,
                    sheets,
                    filename,
                    session.get("username", ""),
                    default_project_id=default_project_id,
                    allowed_project_ids=None,
                    source_sheet=sheet_name,
                    import_metadata=metadata
                )
                total_imported += imported
                months_label = ", ".join(metadata.get("months_covered", []))
                import_results.append({
                    "filename": filename,
                    "sheet": metadata.get("sheet_name") or sheet_name,
                    "months": months_label or "—",
                    "count": imported
                })

        flash(
            "Import completed successfully. "
            + f"Total: {total_imported} records imported or updated. "
            + " | ".join(
                f"{item['filename']} ({item['sheet']} / {item['months']}): {item['count']} records"
                for item in import_results
            ),
            "success"
        )
    except ValueError as exc:
        flash(f"Import failed: {str(exc)}", "danger")
    except Exception:
        app.logger.exception("Admin workbook import failed")
        flash("Workbook import failed. No successful import was confirmed. Please check the workbook format and server logs.", "danger")

    return redirect(url_for("admin_workbook_import"))


@app.route("/qc/upload", methods=["POST"])
@login_required
@qc_required
def qc_upload_workbook():
    validate_csrf()
    allowed_ids = get_user_project_ids(session.get("user_id"))
    if not allowed_ids:
        flash("Your QC account has no assigned active project.", "warning")
        return redirect(url_for("qc_workbook_import"))

    selected_project = normalize_text(request.form.get("project_id")) or ""
    default_project_id = None
    if selected_project and selected_project != "all":
        try:
            default_project_id = int(selected_project)
        except ValueError:
            flash("Invalid project selection.", "danger")
            return redirect(url_for("qc_workbook_import"))
        if default_project_id not in allowed_ids:
            abort(403)
    elif selected_project == "all":
        default_project_id = None
    else:
        flash("Please select an assigned project, or choose All Assigned Projects and include a PROJECT column.", "warning")
        return redirect(url_for("qc_workbook_import"))

    upload_specs = (
        ("error_file", "ERROR"),
        ("internal_file", "INTERNAL"),
        ("external_file", "EXTERNAL")
    )

    try:
        upload_items = []
        for field_name, sheet_name in upload_specs:
            uploaded_file = request.files.get(field_name)
            if not uploaded_file or not uploaded_file.filename:
                continue

            filename = secure_filename(uploaded_file.filename)
            if os.path.splitext(filename)[1].lower() != ".ods":
                raise ValueError(f"{sheet_name} upload must be an ODS file.")

            sheets = read_source(
                uploaded_file,
                csv_sheet=sheet_name,
                single_sheet=True
            )
            upload_items.append((sheet_name, filename, sheets))

        if not upload_items:
            raise ValueError("Please select at least one ODS file.")

        total_imported = 0
        import_results = []

        # Validate every imported row against this QC account's assigned projects.
        # All selected files share one transaction to avoid partial group imports.
        with db() as con:
            for sheet_name, filename, sheets in upload_items:
                metadata = {}
                imported = import_workbook(
                    con,
                    sheets,
                    filename,
                    session.get("username", ""),
                    default_project_id=default_project_id,
                    allowed_project_ids=allowed_ids,
                    source_sheet=sheet_name,
                    import_metadata=metadata
                )
                total_imported += imported
                months_label = ", ".join(metadata.get("months_covered", []))
                import_results.append({
                    "filename": filename,
                    "sheet": metadata.get("sheet_name") or sheet_name,
                    "months": months_label or "—",
                    "count": imported
                })

        flash(
            "Import completed successfully. "
            + f"Total: {total_imported} records imported or updated. "
            + " | ".join(
                f"{item['filename']} ({item['sheet']} / {item['months']}): {item['count']} records"
                for item in import_results
            ),
            "success"
        )
    except ValueError as exc:
        flash(f"Import failed: {str(exc)}", "danger")
    except Exception:
        app.logger.exception("QC workbook import failed")
        flash("Workbook import failed. No successful import was confirmed. Please check the workbook format and server logs.", "danger")

    return redirect(url_for("qc_workbook_import"))


# =========================================================
# ADMIN ACCOUNT MANAGEMENT
# =========================================================

@app.route("/admin/accounts")
@login_required
@role_required("admin", "qc")
def admin_accounts():

    accounts = []
    current_user = get_active_session_user()
    current_role = normalize_text(current_user["role"]).lower()
    qc_project_ids = set()

    with db() as con:

        if current_role == "qc":
            own_projects = con.execute(
                """
                SELECT project_id
                FROM user_projects
                WHERE user_id = ?
                """,
                (int(current_user["id"]),)
            ).fetchall()
            qc_project_ids = {int(row["project_id"]) for row in own_projects}

        users = con.execute(
            """
            SELECT
                id,
                username,
                display_name,
                role,
                site,
                active,
                created_at
            FROM users
            ORDER BY
                CASE LOWER(role)
                    WHEN 'admin' THEN 1
                    WHEN 'qc' THEN 2
                    WHEN 'supervisor' THEN 3
                    ELSE 4
                END,
                display_name,
                username
            """
        ).fetchall()

        
        if current_role == "qc":
            if qc_project_ids:
                placeholders = ",".join(["?"] * len(qc_project_ids))
                projects = con.execute(
                    f"""
                    SELECT id, project_name, active
                    FROM projects
                    WHERE id IN ({placeholders})
                    ORDER BY project_name
                    """,
                    tuple(sorted(qc_project_ids))
                ).fetchall()
            else:
                projects = []
        else:
            projects = con.execute(
                """
                SELECT id, project_name, active
                FROM projects
                ORDER BY project_name
                """
            ).fetchall()

        # Load all project assignments at once.
        assignments = con.execute(
            """
            SELECT
                up.user_id,
                p.id AS project_id,
                p.project_name
            FROM user_projects up
            INNER JOIN projects p
                ON p.id = up.project_id
            ORDER BY p.project_name
            """
        ).fetchall()

    assignment_map = {}

    for assignment in assignments:

        user_id = int(assignment["user_id"])

        assignment_map.setdefault(
            user_id,
            []
        ).append({
            "id": int(assignment["project_id"]),
            "name": assignment["project_name"]
        })

    for user in users:

        user_id = int(user["id"])
        user_role = normalize_text(user["role"]).lower()
        assigned = assignment_map.get(user_id, [])

        if current_role == "qc":
            assigned_to_qc = {item["id"] for item in assigned} & qc_project_ids
            if user_role not in ("qc", "biller") or not assigned_to_qc:
                continue
            assigned = [item for item in assigned if item["id"] in qc_project_ids]

        assigned_ids = [
            item["id"]
            for item in assigned
        ]

        assigned_names = [
            item["name"]
            for item in assigned
        ]
        accounts.append({
            "id": user_id,
            "username": user["username"],
            "display_name": (
                user["display_name"]
                or user["username"]
            ),
            "role": normalize_text(
                user["role"]
            ).upper(),
            "active": bool(user["active"]),
            "created_at": user["created_at"],
            "projects": (
                ", ".join(assigned_names)
                if assigned_names
                else (
                    "ALL PROJECTS"
                    if normalize_text(user["role"]).lower() == "admin"
                    else "No project assigned"
                )
            ),
            "assigned_project_ids": assigned_ids,
            "site": "Both Sites" if user_role == "admin" else (normalize_site_name(user["site"]) or "Not Set")
        })

    return render_template(
        "accounts.html",
        accounts=accounts,
        projects=projects,
        current_role=current_role
    )


# =========================================================
# CREATE ACCOUNT
# BILLER / QC / ADMIN / SUPERVISOR
# =========================================================

@app.route(
    "/admin/account/create",
    methods=["POST"]
)
@login_required
@role_required("admin", "qc")
def create_account():

    validate_csrf()

    current_user = get_active_session_user()
    current_role = normalize_text(current_user["role"]).lower()

    display_name = normalize_text(
        request.form.get("display_name")
        or request.form.get("name")
    )

    username = normalize_text(
        request.form.get("username")
    )

    role = normalize_text(
        request.form.get("role")
    ).lower()

    password = request.form.get(
        "password",
        ""
    )

    project_ids = (
        request.form.getlist("project_ids")
        or request.form.getlist("projects")
        or request.form.getlist("project_id")
    )
    account_site = normalize_site_name(request.form.get("site"))
    if role == "admin":
        account_site = ""

    if role != "admin" and account_site not in ("Manila", "Leyte"):
        flash("Please select Manila or Leyte for this account.", "warning")
        return redirect(url_for("admin_accounts"))

    if not display_name or not username or not password:

        flash(
            "Please complete all required account fields.",
            "warning"
        )

        return redirect(url_for("admin_accounts"))

    if len(password) < 6:

        flash(
            "Password must contain at least 6 characters.",
            "warning"
        )

        return redirect(url_for("admin_accounts"))

    allowed_new_roles = (
        ("biller", "qc")
        if current_role == "qc"
        else ("admin", "biller", "qc", "supervisor")
    )

    if role not in allowed_new_roles:

        flash(
            "You are not allowed to create this account role.",
            "danger"
        )

        return redirect(url_for("admin_accounts"))

    clean_project_ids = set()

    try:
        for project_id in project_ids:
            clean_project_ids.add(int(project_id))

    except (TypeError, ValueError):
        flash(
            "Invalid project selection.",
            "danger"
        )
        return redirect(url_for("admin_accounts"))

    if role in ("biller", "qc", "supervisor") and not clean_project_ids:

        flash(
            "Select at least one project for this account.",
            "warning"
        )

        return redirect(url_for("admin_accounts"))

    password_hash = generate_password_hash(password)

    try:

        with db() as con:

            duplicate = con.execute(
                """
                SELECT id
                FROM users
                WHERE LOWER(username) = LOWER(?)
                """,
                (username,)
            ).fetchone()

            if duplicate:

                flash(
                    "That username already exists.",
                    "danger"
                )

                return redirect(url_for("admin_accounts"))

            if role in ("biller", "qc", "supervisor"):

                placeholders = ",".join(
                    ["?"] * len(clean_project_ids)
                )

                valid_projects = con.execute(
                    f"""
                    SELECT id
                    FROM projects
                    WHERE active = 1
                    AND id IN ({placeholders})
                    """,
                    tuple(sorted(clean_project_ids))
                ).fetchall()

                valid_ids = {
                    int(row["id"])
                    for row in valid_projects
                }

                if valid_ids != clean_project_ids:
                    raise ValueError(
                        "One or more selected projects are invalid or inactive."
                    )

                if current_role == "qc":
                    own_projects = con.execute(
                        """
                        SELECT project_id
                        FROM user_projects
                        WHERE user_id = ?
                        """,
                        (int(current_user["id"]),)
                    ).fetchall()
                    own_project_ids = {int(row["project_id"]) for row in own_projects}
                    if not clean_project_ids.issubset(own_project_ids):
                        raise ValueError(
                            "You can assign accounts only to projects assigned to your QC account."
                        )

            # RETURNING id works with PostgreSQL
            # and modern SQLite.
            inserted = con.execute(
                """
                INSERT INTO users (
                    username,
                    password_hash,
                    role,
                    display_name,
                    site,
                    active,
                    created_at
                )
                VALUES (?, ?, ?, ?, ?, 1, ?)
                RETURNING id
                """,
                (
                    username,
                    password_hash,
                    role,
                    display_name,
                    account_site or None,
                    datetime.now().isoformat(timespec="seconds")
                )
            ).fetchone()

            if not inserted:

                raise RuntimeError(
                    "Unable to retrieve the new account ID."
                )

            new_user_id = int(inserted["id"])

            # Admin accounts automatically have access
            # to all active projects.
            if role in ("biller", "qc", "supervisor"):

                con.executemany(
                    """
                    INSERT INTO user_projects (
                        user_id,
                        project_id
                    )
                    VALUES (?, ?)
                    """,
                    [
                        (new_user_id, project_id)
                        for project_id in sorted(clean_project_ids)
                    ]
                )

            con.execute(
                """
                INSERT INTO activity_logs (
                    username,
                    action,
                    details,
                    created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    session.get("username", ""),
                    "CREATE ACCOUNT",
                    f"Created {role.upper()} account: {username}",
                    datetime.now().isoformat(timespec="seconds")
                )
            )

        flash(
            f"{role.upper()} account created successfully.",
            "success"
        )

    except ValueError as exc:

        flash(
            str(exc),
            "danger"
        )

    except Exception:

        app.logger.exception(
            "Account creation failed"
        )

        flash(
            "Unable to create account. "
            "Please check the account details.",
            "danger"
        )

    return redirect(url_for("admin_accounts"))


# =========================================================
# EDIT ACCOUNT
# UPDATE ACCOUNT DETAILS AND PROJECT ASSIGNMENTS
# =========================================================

@app.route(
    "/admin/account/edit",
    methods=["POST"]
)
@login_required
@admin_required
def edit_account():

    validate_csrf()

    user_id = request.form.get("user_id", "").strip()

    display_name = normalize_text(
        request.form.get("display_name")
    )

    username = normalize_text(
        request.form.get("username")
    )

    role = normalize_text(
        request.form.get("role")
    ).lower()

    password = request.form.get("password", "")

    submitted_project_ids = request.form.getlist(
        "project_ids"
    )
    account_site = normalize_site_name(request.form.get("site"))
    if role == "admin":
        account_site = ""

    if role != "admin" and account_site not in ("Manila", "Leyte"):
        flash("Please select Manila or Leyte for this account.", "warning")
        return redirect(url_for("admin_accounts"))

    if not user_id.isdigit():

        flash("Invalid account selected.", "danger")
        return redirect(url_for("admin_accounts"))

    user_id = int(user_id)

    if not display_name or not username:

        flash(
            "Please complete all required account fields.",
            "warning"
        )
        return redirect(url_for("admin_accounts"))

    if role not in ("admin", "biller", "qc", "supervisor"):

        flash("Invalid account role.", "danger")
        return redirect(url_for("admin_accounts"))

    if password and len(password) < 6:

        flash(
            "Password must contain at least 6 characters.",
            "warning"
        )
        return redirect(url_for("admin_accounts"))

    clean_project_ids = set()

    try:

        for project_id in submitted_project_ids:
            clean_project_ids.add(int(project_id))

    except (TypeError, ValueError):

        flash(
            "Invalid project selection.",
            "danger"
        )
        return redirect(url_for("admin_accounts"))

    try:

        with db() as con:

            # ---------------------------------------------
            # PREVENT CONCURRENT ADMIN ROLE CHANGES
            # ---------------------------------------------

            if is_postgres():

                con.execute(
                    """
                    SELECT pg_advisory_xact_lock(746281)
                    """
                )

            # ---------------------------------------------
            # CHECK TARGET ACCOUNT
            # ---------------------------------------------

            target = con.execute(
                """
                SELECT id, username, role, active
                FROM users
                WHERE id = ?
                """,
                (user_id,)
            ).fetchone()

            if not target:

                raise ValueError(
                    "The selected account does not exist."
                )

            old_role = normalize_text(
                target["role"]
            ).lower()

            # -------------------------------------------------
            # PREVENT ADMIN SELF-DEMOTION
            # -------------------------------------------------
            
            current_user_id = session.get("user_id")
            
            if (
                old_role == "admin"
                and role != "admin"
                and str(current_user_id) == str(user_id)
            ):
                raise ValueError(
                    "You cannot change your own Admin role."
                )

            # ---------------------------------------------
            # PREVENT DUPLICATE USERNAME
            # ---------------------------------------------

            duplicate = con.execute(
                """
                SELECT id
                FROM users
                WHERE LOWER(username) = LOWER(?)
                AND id != ?
                """,
                (username, user_id)
            ).fetchone()

            if duplicate:

                raise ValueError(
                    "That username is already being used."
                )

            # ---------------------------------------------
            # PREVENT DEMOTING THE LAST ACTIVE ADMIN
            # ---------------------------------------------

            if (
                old_role == "admin"
                and role != "admin"
                and target["active"]
            ):

                active_admins = con.execute(
                    """
                    SELECT COUNT(*) AS total
                    FROM users
                    WHERE LOWER(role) = 'admin'
                    AND active = 1
                    """
                ).fetchone()

                if int(active_admins["total"]) <= 1:

                    raise ValueError(
                        "Cannot change the role of the last "
                        "active Admin account."
                    )

            # ---------------------------------------------
            # VALIDATE PROJECT ASSIGNMENTS
            # ---------------------------------------------

            final_project_ids = set()

            if role in ("biller", "qc", "supervisor"):

                # Submitted assignments must be active.
                if clean_project_ids:

                    placeholders = ",".join(
                        ["?"] * len(clean_project_ids)
                    )

                    valid_projects = con.execute(
                        f"""
                        SELECT id
                        FROM projects
                        WHERE active = 1
                        AND id IN ({placeholders})
                        """,
                        tuple(sorted(clean_project_ids))
                    ).fetchall()

                    valid_ids = {
                        int(row["id"])
                        for row in valid_projects
                    }

                    if valid_ids != clean_project_ids:

                        raise ValueError(
                            "One or more selected projects "
                            "are invalid or inactive."
                        )

                # Preserve previously assigned inactive projects.
                existing_assignments = con.execute(
                    """
                    SELECT up.project_id
                    FROM user_projects up
                    INNER JOIN projects p
                        ON p.id = up.project_id
                    WHERE up.user_id = ?
                    AND p.active = 0
                    """,
                    (user_id,)
                ).fetchall()

                preserved_inactive_ids = {
                    int(row["project_id"])
                    for row in existing_assignments
                }

                final_project_ids = (
                    clean_project_ids |
                    preserved_inactive_ids
                )

                if not final_project_ids:

                    raise ValueError(
                        "Select at least one project "
                        "for QC, Biller, and Supervisor accounts."
                    )

            # Admin accounts use global active-project access.
            # Their individual project assignments are cleared.
            # ---------------------------------------------
            # UPDATE ACCOUNT DETAILS
            # ---------------------------------------------

            if password:

                password_hash = generate_password_hash(
                    password
                )

                con.execute(
                    """
                    UPDATE users
                    SET
                        display_name = ?,
                        username = ?,
                        role = ?,
                        site = ?,
                        password_hash = ?
                    WHERE id = ?
                    """,
                    (
                        display_name,
                        username,
                        role,
                        account_site or None,
                        password_hash,
                        user_id
                    )
                )

            else:

                con.execute(
                    """
                    UPDATE users
                    SET
                        display_name = ?,
                        username = ?,
                        role = ?,
                        site = ?
                    WHERE id = ?
                    """,
                    (
                        display_name,
                        username,
                        role,
                        account_site or None,
                        user_id
                    )
                )

            # ---------------------------------------------
            # UPDATE PROJECT ASSIGNMENTS
            # ---------------------------------------------

            con.execute(
                """
                DELETE FROM user_projects
                WHERE user_id = ?
                """,
                (user_id,)
            )

            if role in ("biller", "qc", "supervisor"):

                con.executemany(
                    """
                    INSERT INTO user_projects (
                        user_id,
                        project_id
                    )
                    VALUES (?, ?)
                    """,
                    [
                        (user_id, project_id)
                        for project_id in sorted(final_project_ids)
                    ]
                )

            # ---------------------------------------------
            # ACTIVITY LOG
            # ---------------------------------------------

            con.execute(
                """
                INSERT INTO activity_logs (
                    username,
                    action,
                    details,
                    created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    session.get("username", ""),
                    "EDIT ACCOUNT",
                    f"Updated account: {username} "
                    f"({old_role.upper()} to {role.upper()})",
                    datetime.now().isoformat(timespec="seconds")
                )
            )

        flash(
            f"Account '{username}' updated successfully.",
            "success"
        )

    except ValueError as exc:

        flash(str(exc), "danger")

    except Exception:

        app.logger.exception(
            "Account editing failed"
        )

        flash(
            "Unable to update account. "
            "Please check the account details.",
            "danger"
        )

    return redirect(url_for("admin_accounts"))


# =========================================================
# TOGGLE ACCOUNT STATUS
# ACTIVATE / DEACTIVATE ACCOUNT
# =========================================================

@app.route(
    "/admin/account/toggle-status",
    methods=["POST"]
)
@login_required
@admin_required
def toggle_account_status():

    validate_csrf()

    user_id = request.form.get(
        "user_id", ""
    ).strip()

    if not user_id.isdigit():

        flash(
            "Invalid account selected.",
            "danger"
        )
        return redirect(url_for("admin_accounts"))

    user_id = int(user_id)

    try:

        with db() as con:

            # ---------------------------------------------
            # PREVENT CONCURRENT ADMIN STATUS CHANGES
            # ---------------------------------------------

            if is_postgres():

                con.execute(
                    """
                    SELECT pg_advisory_xact_lock(746281)
                    """
                )

            # ---------------------------------------------
            # GET TARGET ACCOUNT
            # ---------------------------------------------

            target = con.execute(
                """
                SELECT
                    id,
                    username,
                    role,
                    active
                FROM users
                WHERE id = ?
                """,
                (user_id,)
            ).fetchone()

            if not target:

                raise ValueError(
                    "The selected account does not exist."
                )

            username = target["username"]

            role = normalize_text(
                target["role"]
            ).lower()

            currently_active = bool(
                target["active"]
            )

            # ---------------------------------------------
            # DETERMINE NEW STATUS
            # ---------------------------------------------

            new_status = 0 if currently_active else 1

            # ---------------------------------------------
            # PREVENT SELF-DEACTIVATION
            # ---------------------------------------------

            current_user_id = session.get("user_id")

            if (
                currently_active
                and str(current_user_id) == str(user_id)
            ):

                raise ValueError(
                    "You cannot deactivate your own account."
                )

            # ---------------------------------------------
            # PREVENT DEACTIVATING THE LAST ACTIVE ADMIN
            # ---------------------------------------------

            if currently_active and role == "admin":

                active_admins = con.execute(
                    """
                    SELECT COUNT(*) AS total
                    FROM users
                    WHERE LOWER(role) = 'admin'
                    AND active = 1
                    """
                ).fetchone()

                if int(active_admins["total"]) <= 1:

                    raise ValueError(
                        "Cannot deactivate the last active "
                        "Admin account."
                    )

            # ---------------------------------------------
            # UPDATE ACCOUNT STATUS
            # ---------------------------------------------

            con.execute(
                """
                UPDATE users
                SET active = ?
                WHERE id = ?
                """,
                (
                    new_status,
                    user_id
                )
            )

            # ---------------------------------------------
            # ACTIVITY LOG
            # ---------------------------------------------

            action = (
                "ACTIVATE ACCOUNT"
                if new_status
                else "DEACTIVATE ACCOUNT"
            )

            con.execute(
                """
                INSERT INTO activity_logs (
                    username,
                    action,
                    details,
                    created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    session.get("username", ""),
                    action,
                    f"{action.title()}: {username} "
                    f"(Account ID: {user_id})",
                    datetime.now().isoformat(timespec="seconds")
                )
            )

        # ---------------------------------------------
        # SUCCESS MESSAGE
        # ---------------------------------------------

        if new_status:

            flash(
                f"Account '{username}' activated successfully.",
                "success"
            )

        else:

            flash(
                f"Account '{username}' deactivated successfully.",
                "success"
            )

    except ValueError as exc:

        flash(
            str(exc),
            "danger"
        )

    except Exception:

        app.logger.exception(
            "Account status update failed"
        )

        flash(
            "Unable to update account status.",
            "danger"
        )

    return redirect(url_for("admin_accounts"))


# =========================================================
# DELETE ACCOUNT
# PRESERVE HISTORICAL RECORDS AND ACTIVITY LOGS
# =========================================================

@app.route(
    "/admin/account/delete",
    methods=["POST"]
)
@login_required
@admin_required
def delete_account():

    validate_csrf()

    user_id = request.form.get("user_id", "").strip()

    if not user_id.isdigit():
        flash("Invalid account selected.", "danger")
        return redirect(url_for("admin_accounts"))

    user_id = int(user_id)
    current_user_id = session.get("user_id")

    try:
        with db() as con:

            if is_postgres():
                con.execute("SELECT pg_advisory_xact_lock(746281)")

            target = con.execute(
                """
                SELECT id, username, role, active
                FROM users
                WHERE id = ?
                """,
                (user_id,)
            ).fetchone()

            if not target:
                raise ValueError("The selected account does not exist.")

            if str(current_user_id) == str(user_id):
                raise ValueError("You cannot delete your own account.")

            role = normalize_text(target["role"]).lower()

            if role == "admin" and bool(target["active"]):
                active_admins = con.execute(
                    """
                    SELECT COUNT(*) AS total
                    FROM users
                    WHERE LOWER(role) = 'admin'
                      AND active = 1
                    """
                ).fetchone()

                if int(active_admins["total"]) <= 1:
                    raise ValueError("Cannot delete the last active Admin account.")

            username = target["username"]

            # Remove project membership explicitly; historical records
            # and username-based audit/import history remain untouched.
            con.execute(
                "DELETE FROM user_projects WHERE user_id = ?",
                (user_id,)
            )

            con.execute(
                "DELETE FROM users WHERE id = ?",
                (user_id,)
            )

            con.execute(
                """
                INSERT INTO activity_logs (
                    username, action, details, created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    session.get("username", ""),
                    "DELETE ACCOUNT",
                    f"Deleted account: {username} (Account ID: {user_id})",
                    datetime.now().isoformat(timespec="seconds")
                )
            )

        flash(
            f"Account '{username}' deleted successfully. Historical records were preserved.",
            "success"
        )

    except ValueError as exc:
        flash(str(exc), "danger")

    except Exception:
        app.logger.exception("Account deletion failed")
        flash("Unable to delete account. Please check related records and try again.", "danger")

    return redirect(url_for("admin_accounts"))

# =========================================================
# UPDATE ACCOUNT PROJECT ASSIGNMENTS
# =========================================================

@app.route(
    "/admin/account/<int:user_id>/projects",
    methods=["POST"]
)
@login_required
@admin_required
def update_account_projects(user_id):

    validate_csrf()

    project_ids = (
        request.form.getlist("project_ids")
        or request.form.getlist("projects")
        or request.form.getlist("project_id")
    )

    clean_project_ids = set()

    for project_id in project_ids:

        try:
            clean_project_ids.add(
                int(project_id)
            )
        except (TypeError, ValueError):
            continue

    try:

        with db() as con:

            user = con.execute(
                """
                SELECT id, username, role
                FROM users
                WHERE id = ?
                """,
                (user_id,)
            ).fetchone()

            if not user:
                abort(404)

            role = normalize_text(
                user["role"]
            ).lower()

            if role == "admin":

                flash(
                    "Admin accounts automatically have access to all projects.",
                    "info"
                )

                return redirect(
                    url_for("admin_accounts") + f"#account-{user_id}"
                )

            if role not in ("biller", "qc"):
                abort(400)

            if not clean_project_ids:

                raise ValueError(
                    "Select at least one project."
                )

            placeholders = ",".join(
                ["?"] * len(clean_project_ids)
            )

            valid_projects = con.execute(
                f"""
                SELECT id
                FROM projects
                WHERE active = 1
                AND id IN ({placeholders})
                """,
                tuple(sorted(clean_project_ids))
            ).fetchall()

            valid_ids = {
                int(row["id"])
                for row in valid_projects
            }

            if valid_ids != clean_project_ids:

                raise ValueError(
                    "One or more selected projects are invalid or inactive."
                )

            # Replace only the account's assignments.
            con.execute(
                """
                DELETE FROM user_projects
                WHERE user_id = ?
                """,
                (user_id,)
            )

            con.executemany(
                """
                INSERT INTO user_projects (
                    user_id,
                    project_id
                )
                VALUES (?, ?)
                """,
                [
                    (user_id, project_id)
                    for project_id in sorted(clean_project_ids)
                ]
            )

            con.execute(
                """
                INSERT INTO activity_logs (
                    username,
                    action,
                    details,
                    created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    session.get("username", ""),
                    "UPDATE ACCOUNT PROJECTS",
                    (
                        f"Updated projects for "
                        f"{user['username']}"
                    ),
                    datetime.now().isoformat(timespec="seconds")
                )
            )

        flash(
            "Account project assignments updated successfully.",
            "success"
        )

    except ValueError as exc:

        flash(
            str(exc),
            "danger"
        )

    except Exception:

        app.logger.exception(
            "Account project update failed"
        )

        flash(
            "Unable to update account projects.",
            "danger"
        )

    return redirect(
        url_for("admin_accounts") + f"#account-{user_id}"
    )


# =========================================================
# ACTIVATE / DEACTIVATE ACCOUNT
# =========================================================

@app.route(
    "/admin/account/<int:user_id>/toggle",
    methods=["POST"]
)
@login_required
@admin_required
def toggle_account(user_id):

    validate_csrf()

    current_user_id = int(
        session.get("user_id")
    )

    try:

        with db() as con:

            user = con.execute(
                """
                SELECT
                    id,
                    username,
                    role,
                    active
                FROM users
                WHERE id = ?
                """,
                (user_id,)
            ).fetchone()

            if not user:
                abort(404)

            is_active = bool(user["active"])

            role = normalize_text(
                user["role"]
            ).lower()

            # Prevent self-deactivation.
            if user_id == current_user_id and is_active:

                flash(
                    "You cannot deactivate your own account.",
                    "danger"
                )

                return redirect(url_for("admin_accounts"))

            # Prevent deactivating the last active Admin.
            if role == "admin" and is_active:

                active_admins = con.execute(
                    """
                    SELECT COUNT(*) AS total
                    FROM users
                    WHERE LOWER(role) = 'admin'
                    AND active = 1
                    """
                ).fetchone()

                if int(active_admins["total"] or 0) <= 1:

                    flash(
                        "The last active Admin account cannot be deactivated.",
                        "danger"
                    )

                    return redirect(url_for("admin_accounts"))

            new_status = 0 if is_active else 1

            con.execute(
                """
                UPDATE users
                SET active = ?
                WHERE id = ?
                """,
                (
                    new_status,
                    user_id
                )
            )

            con.execute(
                """
                INSERT INTO activity_logs (
                    username,
                    action,
                    details,
                    created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    session.get("username", ""),
                    (
                        "DEACTIVATE ACCOUNT"
                        if new_status == 0
                        else "ACTIVATE ACCOUNT"
                    ),
                    f"{user['username']} account status changed",
                    datetime.now().isoformat(timespec="seconds")
                )
            )

        flash(
            (
                "Account deactivated successfully."
                if new_status == 0
                else "Account activated successfully."
            ),
            "success"
        )

    except Exception:

        app.logger.exception(
            "Account status update failed"
        )

        flash(
            "Unable to update account status.",
            "danger"
        )

    return redirect(url_for("admin_accounts"))


# =========================================================
# ADMIN PROJECT MANAGEMENT
# =========================================================

@app.route("/admin/projects")
@login_required
@admin_required
def admin_projects():

    project_list = []

    with db() as con:

        projects = con.execute(
            """
            SELECT
                id,
                project_name,
                name,
                role,
                active,
                created_at
            FROM projects
            ORDER BY project_name
            """
        ).fetchall()

        assignments = con.execute(
            """
            SELECT
                up.project_id,
                u.id AS user_id,
                u.display_name,
                u.username,
                u.role,
                u.active
            FROM user_projects up
            INNER JOIN users u
                ON u.id = up.user_id
            ORDER BY u.display_name, u.username
            """
        ).fetchall()

    assignment_map = {}

    for assignment in assignments:

        project_id = int(
            assignment["project_id"]
        )

        assignment_map.setdefault(
            project_id,
            []
        ).append({
            "user_id": int(assignment["user_id"]),
            "display_name": (
                assignment["display_name"]
                or assignment["username"]
            ),
            "username": assignment["username"],
            "role": normalize_text(
                assignment["role"]
            ).upper(),
            "active": bool(assignment["active"])
        })

    for project in projects:

        project_id = int(project["id"])

        assigned_accounts = assignment_map.get(
            project_id,
            []
        )

        account_names = []

        for account in assigned_accounts:

            status = (
                ""
                if account["active"]
                else " (INACTIVE)"
            )

            account_names.append(
                f"{account['display_name']} "
                f"({account['role']}){status}"
            )

        project_list.append({
            "id": project_id,
            "project_name": project["project_name"],
            "name": project["name"] or "",
            "role": normalize_text(
                project["role"]
            ).upper(),
            "active": bool(project["active"]),
            "created_at": project["created_at"],
            "assigned_accounts": (
                ", ".join(account_names)
                if account_names
                else "No accounts assigned"
            )
        })

    return render_template(
        "projects.html",
        projects=project_list
    )


# =========================================================
# CREATE PROJECT
# =========================================================

@app.route(
    "/admin/projects",
    methods=["POST"]
)
@app.route(
    "/admin/project/create",
    methods=["POST"]
)
@login_required
@admin_required
def create_project():

    validate_csrf()

    project_name = normalize_text(
        request.form.get("project_name")
    )
    if not project_name:

        flash(
            "Project Name is required.",
            "warning"
        )

        return redirect(url_for("admin_projects"))

    try:

        with db() as con:

            existing = con.execute(
                """
                SELECT id
                FROM projects
                WHERE LOWER(TRIM(project_name))
                    = LOWER(TRIM(?))
                """,
                (project_name,)
            ).fetchone()

            if existing:

                flash(
                    "A project with that name already exists.",
                    "danger"
                )

                return redirect(url_for("admin_projects"))

            # Keep legacy columns for database compatibility, but
            # project creation no longer requires or assigns a role/name.
            con.execute(
                """
                INSERT INTO projects (
                    project_name,
                    name,
                    role,
                    active,
                    created_at
                )
                VALUES (?, NULL, '', 1, ?)
                """,
                (
                    project_name,
                    datetime.now().isoformat(timespec="seconds")
                )
            )

            con.execute(
                """
                INSERT INTO activity_logs (
                    username,
                    action,
                    details,
                    created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    session.get("username", ""),
                    "CREATE PROJECT",
                    f"Created project: {project_name}",
                    datetime.now().isoformat(timespec="seconds")
                )
            )

        flash(
            "Project created successfully.",
            "success"
        )

    except Exception:

        app.logger.exception(
            "Project creation failed"
        )

        flash(
            "Unable to create project. Please check the project details.",
            "danger"
        )

    return redirect(url_for("admin_projects"))


# =========================================================
# EDIT PROJECT
# =========================================================

@app.route(
    "/admin/project/<int:project_id>/edit",
    methods=["POST"]
)
@login_required
@admin_required
def edit_project(project_id):

    validate_csrf()

    project_name = normalize_text(
        request.form.get("project_name")
    )
    if not project_name:

        flash(
            "Project Name is required.",
            "warning"
        )

        return redirect(url_for("admin_projects"))

    try:

        with db() as con:

            project = con.execute(
                """
                SELECT id, project_name
                FROM projects
                WHERE id = ?
                """,
                (project_id,)
            ).fetchone()

            if not project:
                abort(404)

            duplicate = con.execute(
                """
                SELECT id
                FROM projects
                WHERE LOWER(TRIM(project_name))
                    = LOWER(TRIM(?))
                AND id <> ?
                """,
                (project_name, project_id)
            ).fetchone()

            if duplicate:

                flash(
                    "Another project already uses that name.",
                    "danger"
                )

                return redirect(url_for("admin_projects"))

            old_name = project["project_name"]

            # Only update the project name. Legacy name/role columns
            # remain untouched for database compatibility.
            con.execute(
                """
                UPDATE projects
                SET project_name = ?
                WHERE id = ?
                """,
                (project_name, project_id)
            )

            con.execute(
                """
                INSERT INTO activity_logs (
                    username,
                    action,
                    details,
                    created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    session.get("username", ""),
                    "EDIT PROJECT",
                    f"Updated project {old_name} to {project_name}",
                    datetime.now().isoformat(timespec="seconds")
                )
            )

        flash(
            "Project updated successfully.",
            "success"
        )

    except Exception:

        app.logger.exception(
            "Project update failed"
        )

        flash(
            "Unable to update project.",
            "danger"
        )

    return redirect(url_for("admin_projects"))


# =========================================================
# ACTIVATE / DEACTIVATE PROJECT
# =========================================================

@app.route(
    "/admin/project/<int:project_id>/toggle",
    methods=["POST"]
)
@login_required
@admin_required
def toggle_project(project_id):

    validate_csrf()

    try:

        with db() as con:

            project = con.execute(
                """
                SELECT id, project_name, active
                FROM projects
                WHERE id = ?
                """,
                (project_id,)
            ).fetchone()

            if not project:
                abort(404)

            new_status = (
                0
                if bool(project["active"])
                else 1
            )

            con.execute(
                """
                UPDATE projects
                SET active = ?
                WHERE id = ?
                """,
                (
                    new_status,
                    project_id
                )
            )

            con.execute(
                """
                INSERT INTO activity_logs (
                    username,
                    action,
                    details,
                    created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    session.get("username", ""),
                    (
                        "DEACTIVATE PROJECT"
                        if new_status == 0
                        else "ACTIVATE PROJECT"
                    ),
                    (
                        f"{project['project_name']} "
                        f"status changed"
                    ),
                    datetime.now().isoformat(timespec="seconds")
                )
            )

        flash(
            (
                "Project deactivated. Historical records were preserved."
                if new_status == 0
                else "Project activated successfully."
            ),
            "success"
        )

    except Exception:

        app.logger.exception(
            "Project status update failed"
        )

        flash(
            "Unable to update project status.",
            "danger"
        )

    return redirect(url_for("admin_projects"))


# =========================================================
# ERROR DETAILS REVIEW
# Read-only review of every imported error record and explanation status.
# Admin sees all records; QC is limited to assigned projects.
# =========================================================
@app.route("/error-details-review")
@login_required
@role_required("admin", "qc")
def error_details_review():
    is_admin = normalize_text(session.get("role")).lower() == "admin"
    allowed_project_ids = [] if is_admin else get_user_project_ids()
    selected_project_id = normalize_text(request.args.get("project_id"))
    selected_site = normalize_site_name(request.args.get("site")) or "all"
    selected_date = normalize_text(request.args.get("date"))
    selected_biller = normalize_text(request.args.get("biller"))
    biller_status = normalize_text(request.args.get("biller_status")).lower() or "all"
    qc_status = normalize_text(request.args.get("qc_status")).lower() or "all"
    verified_status = normalize_text(request.args.get("verified_status")).upper() or "all"
    search_text = normalize_text(request.args.get("q"))
    try:
        page = max(1, int(request.args.get("page", 1)))
    except (TypeError, ValueError):
        page = 1
    if biller_status not in ("all", "pending", "submitted"):
        biller_status = "all"
    if qc_status not in ("all", "pending", "submitted"):
        qc_status = "all"
    if verified_status not in ("all", "Y", "N", "PENDING"):
        verified_status = "all"

    page_size = 100
    projects, sites, dates, billers, records = [], [], [], [], []
    total_records = pending_biller = pending_qc = 0
    total_pages = 1

    with db() as con:
        if is_admin:
            projects = con.execute("SELECT id, project_name FROM projects ORDER BY project_name").fetchall()
        elif allowed_project_ids:
            ph = ", ".join(["?"] * len(allowed_project_ids))
            projects = con.execute(f"SELECT id, project_name FROM projects WHERE id IN ({ph}) ORDER BY project_name", tuple(allowed_project_ids)).fetchall()

        valid_project_ids = {str(row["id"]) for row in projects}
        if selected_project_id and selected_project_id not in valid_project_ids:
            selected_project_id = ""

        scope_conditions, scope_params = [], []
        if not is_admin:
            if allowed_project_ids:
                scope_conditions.append("e.project_id IN (" + ", ".join(["?"] * len(allowed_project_ids)) + ")")
                scope_params.extend(allowed_project_ids)
            else:
                scope_conditions.append("1 = 0")
        if selected_project_id:
            scope_conditions.append("e.project_id = ?")
            scope_params.append(int(selected_project_id))
        if selected_site != "all":
            scope_conditions.append("LOWER(TRIM(COALESCE(e.site, ''))) = LOWER(?)")
            scope_params.append(selected_site)
        scope_sql = " WHERE " + " AND ".join(scope_conditions) if scope_conditions else ""
        scope_tail = " AND " if scope_sql else " WHERE "

        sites = [r["site"] for r in con.execute(
            "SELECT DISTINCT e.site FROM error_records e" + scope_sql + scope_tail +
            "e.site IS NOT NULL AND TRIM(e.site) <> '' ORDER BY e.site", scope_params
        ).fetchall()]
        dates = [r["billed_date"] for r in con.execute(
            "SELECT DISTINCT e.billed_date FROM error_records e" + scope_sql + scope_tail +
            "e.billed_date IS NOT NULL AND TRIM(e.billed_date) <> '' ORDER BY e.billed_date DESC", scope_params
        ).fetchall()]
        billers = con.execute(
            "SELECT DISTINCT COALESCE(NULLIF(TRIM(e.username), ''), e.biller_name) AS biller_value, e.biller_name, e.username "
            "FROM error_records e" + scope_sql + scope_tail +
            "(NULLIF(TRIM(e.username), '') IS NOT NULL OR NULLIF(TRIM(e.biller_name), '') IS NOT NULL) "
            "ORDER BY e.biller_name, e.username", scope_params
        ).fetchall()

        conditions, params = list(scope_conditions), list(scope_params)
        if selected_date:
            conditions.append("e.billed_date = ?")
            params.append(selected_date)
        if selected_biller:
            conditions.append("COALESCE(NULLIF(TRIM(e.username), ''), e.biller_name) = ?")
            params.append(selected_biller)
        if biller_status == "pending":
            conditions.append("NULLIF(TRIM(COALESCE(e.biller_comment, '')), '') IS NULL")
        elif biller_status == "submitted":
            conditions.append("NULLIF(TRIM(COALESCE(e.biller_comment, '')), '') IS NOT NULL")
        if qc_status == "pending":
            conditions.append("NULLIF(TRIM(COALESCE(e.qc_explanation, '')), '') IS NULL")
        elif qc_status == "submitted":
            conditions.append("NULLIF(TRIM(COALESCE(e.qc_explanation, '')), '') IS NOT NULL")
        if verified_status == "PENDING":
            conditions.append("NULLIF(TRIM(COALESCE(e.verified_error, '')), '') IS NULL")
        elif verified_status in ("Y", "N"):
            conditions.append("UPPER(TRIM(COALESCE(e.verified_error, ''))) = ?")
            params.append(verified_status)
        if search_text:
            conditions.append("(LOWER(COALESCE(e.pro, '')) LIKE LOWER(?) OR LOWER(COALESCE(e.username, '')) LIKE LOWER(?) "
                              "OR LOWER(COALESCE(e.biller_name, '')) LIKE LOWER(?) OR LOWER(COALESCE(e.error_details, '')) LIKE LOWER(?) "
                              "OR LOWER(COALESCE(e.biller_comment, '')) LIKE LOWER(?) OR LOWER(COALESCE(e.qc_explanation, '')) LIKE LOWER(?))")
            term = "%" + search_text + "%"
            params.extend([term] * 6)
        where_sql = " WHERE " + " AND ".join(conditions) if conditions else ""

        summary = con.execute(
            "SELECT COUNT(*) AS total, "
            "SUM(CASE WHEN NULLIF(TRIM(COALESCE(e.biller_comment, '')), '') IS NULL THEN 1 ELSE 0 END) AS pending_biller, "
            "SUM(CASE WHEN NULLIF(TRIM(COALESCE(e.qc_explanation, '')), '') IS NULL THEN 1 ELSE 0 END) AS pending_qc "
            "FROM error_records e LEFT JOIN projects p ON p.id = e.project_id" + where_sql, params
        ).fetchone()
        total_records = int(summary["total"] or 0)
        pending_biller = int(summary["pending_biller"] or 0)
        pending_qc = int(summary["pending_qc"] or 0)
        total_pages = max(1, (total_records + page_size - 1) // page_size)
        page = min(page, total_pages)

        records = con.execute(
            "SELECT e.record_key, e.billed_date, e.week, e.source, e.audit_type, e.biller_name, e.username, "
            "e.pro, e.zb_field, e.error_details, e.verified_error, e.biller_comment, e.qc_explanation, "
            "e.qc_name, e.updated_at, e.site, p.project_name "
            "FROM error_records e LEFT JOIN projects p ON p.id = e.project_id" + where_sql +
            " ORDER BY CASE WHEN e.billed_date IS NULL OR e.billed_date = '' THEN 1 ELSE 0 END, "
            "e.billed_date DESC, e.username, e.pro LIMIT ? OFFSET ?",
            params + [page_size, (page - 1) * page_size]
        ).fetchall()

    return render_template(
        "error_details_review.html", records=records, projects=projects, sites=sites, dates=dates,
        billers=billers, selected_project_id=selected_project_id, selected_site=selected_site,
        selected_date=selected_date, selected_biller=selected_biller, biller_status=biller_status,
        qc_status=qc_status, verified_status=verified_status, search_text=search_text,
        page=page, page_size=page_size, total_pages=total_pages, total_records=total_records,
        pending_biller=pending_biller, pending_qc=pending_qc, is_admin=is_admin
    )


# =========================================================
# ADMIN ERROR RECORD LIST
# Shows all records, including unassigned records.
# =========================================================

@app.route("/admin/errors")
@login_required
@admin_required
def admin_errors():

    selected_project_id = normalize_text(request.args.get("project_id"))
    selected_site = normalize_site_name(request.args.get("site")) or "all"
    selected_date = normalize_text(request.args.get("date"))

    with db() as con:

        projects = con.execute(
            """
            SELECT id, project_name
            FROM projects
            ORDER BY project_name
            """
        ).fetchall()

        valid_project_ids = {
            str(row["id"])
            for row in projects
        }

        if selected_project_id and selected_project_id not in valid_project_ids:
            selected_project_id = ""

        # Build the available date list using the current Project and Site filters.
        date_query = """
            SELECT DISTINCT e.billed_date
            FROM error_records e
            WHERE e.billed_date IS NOT NULL
              AND TRIM(e.billed_date) <> ''
        """
        date_params = []

        if selected_project_id:
            date_query += " AND e.project_id = ?"
            date_params.append(int(selected_project_id))
        if selected_site != "all":
            date_query += " AND LOWER(TRIM(COALESCE(e.site, ''))) = LOWER(?)"
            date_params.append(selected_site)

        date_query += " ORDER BY e.billed_date DESC"
        date_rows = con.execute(date_query, date_params).fetchall()
        dates = [row["billed_date"] for row in date_rows]

        if selected_date and selected_date not in dates:
            selected_date = ""

        query = """
            SELECT
                e.record_key,
                e.billed_date,
                e.week,
                e.biller_name,
                e.username,
                e.pro,
                e.source,
                e.auditor,
                e.audit_type,
                e.project_id,
                p.project_name,
                e.site
            FROM error_records e
            LEFT JOIN projects p
                ON p.id = e.project_id
        """
        params = []
        conditions = []

        if selected_project_id:
            conditions.append("e.project_id = ?")
            params.append(int(selected_project_id))
        if selected_site != "all":
            conditions.append("LOWER(TRIM(COALESCE(e.site, ''))) = LOWER(?)")
            params.append(selected_site)
        if selected_date:
            conditions.append("e.billed_date = ?")
            params.append(selected_date)

        if conditions:
            query += " WHERE " + " AND ".join(conditions)

        query += """
            ORDER BY
                CASE
                    WHEN e.billed_date IS NULL
                        OR e.billed_date = ''
                    THEN 1
                    ELSE 0
                END,
                e.billed_date DESC,
                e.record_key DESC
        """

        records = con.execute(query, params).fetchall()
        sites = [row["site"] for row in con.execute(
            "SELECT DISTINCT site FROM project_sites ORDER BY site"
        ).fetchall()]

    return render_template(
        "admin_errors.html",
        records=records,
        projects=projects,
        selected_project_id=selected_project_id,
        selected_site=selected_site,
        selected_date=selected_date,
        dates=dates,
        sites=sites
    )

# =========================================================
# ADMIN ERROR DETAILS
# Read-only view of all error records.
# =========================================================

@app.route("/admin/error-details")
@login_required
@admin_required
def admin_error_details():

    selected_date = normalize_text(
        request.args.get("date")
    )

    with db() as con:

        date_rows = con.execute(
            """
            SELECT DISTINCT billed_date
            FROM error_records
            WHERE billed_date IS NOT NULL
            AND TRIM(billed_date) <> ''
            ORDER BY billed_date DESC
            """
        ).fetchall()

        dates = [
            row["billed_date"]
            for row in date_rows
        ]

        if selected_date and selected_date not in dates:

            flash(
                "The selected date is invalid.",
                "warning"
            )

            selected_date = ""

        # Automatically select the latest date
        # when Admin first opens the page.
        if not selected_date:
            selected_date = dates[0] if dates else ""

        if selected_date:

            rows = con.execute(
                """
                SELECT
                    e.record_key,
                    e.billed_date,
                    e.week,
                    e.source,
                    e.audit_type,
                    e.biller_name,
                    e.username,
                    e.id_number,
                    e.auditor,
                    e.pro,
                    e.zb_field,
                    e.error_details,
                    e.verified_error,
                    e.biller_comment,
                    e.qc_explanation,
                    e.qc_name,
                    e.updated_at,
                    e.project_id,
                    p.project_name
                FROM error_records e
                LEFT JOIN projects p
                    ON p.id = e.project_id
                WHERE e.billed_date = ?
                ORDER BY e.source_row DESC
                """,
                (selected_date,)
            ).fetchall()

        else:

            rows = []

    errors = [
        dict(row)
        for row in rows
    ]

    projects = []
    with db() as con:
        placeholders = ",".join(["?"] * len(project_ids))
        project_rows = con.execute(
            f"SELECT id, project_name FROM projects WHERE active = 1 AND id IN ({placeholders}) ORDER BY project_name",
            tuple(project_ids)
        ).fetchall()
        projects = [dict(row) for row in project_rows]

    return render_template(
        "errors.html",
        errors=errors,
        dates=dates,
        selected_date=selected_date,
        projects=projects
    )

# =========================================================
# ADMIN EDIT ORIGINAL ERROR RECORD DETAILS
# Does not modify Biller or QC responses.
# =========================================================

@app.route(
    "/admin/error/<record_key>",
    methods=["GET", "POST"]
)
@login_required
@admin_required
def edit_error(record_key):

    with db() as con:

        record = con.execute(
            """
            SELECT *
            FROM error_records
            WHERE record_key = ?
            """,
            (record_key,)
        ).fetchone()

        if not record:
            abort(404)

        if request.method == "POST":

            validate_csrf()

            billed_date_input = normalize_text(
                request.form.get("billed_date")
            )

            parsed_date = (
                parse_date(billed_date_input)
                if billed_date_input
                else None
            )

            if billed_date_input and not parsed_date:

                flash(
                    "Please enter a valid billed date.",
                    "danger"
                )

                return redirect(
                    url_for(
                        "edit_error",
                        record_key=record_key
                    )
                )

            billed_date = (
                parsed_date.isoformat()
                if parsed_date
                else ""
            )

            week = normalize_text(
                request.form.get("week")
            )

            if not week and billed_date:
                week = week_for_billed_date(billed_date)

            source = normalize_text(
                request.form.get("source")
            )

            audit_type = normalize_text(
                request.form.get("audit_type")
            )

            biller_name = normalize_text(
                request.form.get("biller_name")
            )

            username = normalize_text(
                request.form.get("username")
            )

            id_number = normalize_text(
                request.form.get("id_number")
            )

            auditor = normalize_text(
                request.form.get("auditor")
            )

            pro = normalize_text(
                request.form.get("pro")
            )

            zb_field = normalize_text(
                request.form.get("zb_field")
            )

            error_details = normalize_text(
                request.form.get("error_details")
            )

            if not username or not pro:

                flash(
                    "Username and PRO are required.",
                    "warning"
                )

                return redirect(
                    url_for(
                        "edit_error",
                        record_key=record_key
                    )
                )

            # Only original audit fields are updated.
            # Do not update:
            # verified_error
            # biller_comment
            # qc_explanation
            # qc_name
            # project_id
            con.execute(
                """
                UPDATE error_records
                SET
                    billed_date = ?,
                    week = ?,
                    source = ?,
                    audit_type = ?,
                    biller_name = ?,
                    username = ?,
                    id_number = ?,
                    auditor = ?,
                    pro = ?,
                    zb_field = ?,
                    error_details = ?
                WHERE record_key = ?
                """,
                (
                    billed_date,
                    week,
                    source,
                    audit_type,
                    biller_name,
                    username,
                    id_number,
                    auditor,
                    pro,
                    zb_field,
                    error_details,
                    record_key
                )
            )

            con.execute(
                """
                INSERT INTO activity_logs (
                    username,
                    action,
                    details,
                    created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    session.get("username", ""),
                    "EDIT ERROR RECORD",
                    f"Updated original audit fields for {record_key}",
                    datetime.now().isoformat(timespec="seconds")
                )
            )

            flash(
                "Error record updated. Biller and QC responses were preserved.",
                "success"
            )

            return redirect(
                url_for("admin_errors")
            )

    return render_template(
        "edit_error.html",
        record=record
    )


# =========================================================
# ACCURACY HELPERS
# =========================================================

ACCURACY_TYPES = (
    "INTERNAL",
    "EXTERNAL_WC",
    "EXTERNAL_WOC"
)



def normalize_accuracy_type(value):

    value = normalize_text(value).upper()

    value = value.replace("-", "_")
    value = value.replace(" ", "_")

    # INTERNAL
    if value in (
        "INTERNAL",
        "INTERNAL_ACCURACY",
        "ACCURACY"
    ):
        return "INTERNAL"

    # EXTERNAL WITH CLAIMS
    if value in (
        "EXTERNAL_WC",
        "EXTERNAL_WC_ACCURACY",
        "WC",
        "PER_AUDITED_ACCURACY"
    ):
        return "EXTERNAL_WC"

    # EXTERNAL WITHOUT CLAIMS
    if value in (
        "EXTERNAL_WOC",
        "EXTERNAL_WOC_ACCURACY",
        "WOC",
        "PER_AUDITED_ACCURACY___WOC"
    ):
        return "EXTERNAL_WOC"

    return None

@lru_cache(maxsize=24)
def _cached_month_number(month_name):
    """Convert a repeated abbreviated or full month name only once."""
    fmt = "%b" if len(month_name) == 3 else "%B"
    return datetime.strptime(month_name, fmt).month


@lru_cache(maxsize=128)
def _cached_accuracy_year_month(raw_month):
    """Resolve repeated workbook month labels once per distinct label."""
    raw = normalize_text(raw_month)
    if not raw:
        return None

    # Also support YYYY-MM labels.
    if len(raw) == 7 and raw[4] == "-":
        try:
            year, month = (int(part) for part in raw.split("-"))
            if 1 <= month <= 12 and 1 <= year <= 9999:
                return year, month
        except (TypeError, ValueError, OverflowError):
            return None

    parts = raw.replace("-", " ").split()
    if len(parts) < 2:
        return None

    month_name = parts[0].strip()
    year_text = parts[-1].strip()
    if not year_text.isdigit():
        return None

    try:
        year = int(year_text)
        if len(year_text) == 2:
            year += 2000 if year <= 68 else 1900
        month = _cached_month_number(month_name)
        if 1 <= year <= 9999:
            return year, month
    except (TypeError, ValueError, OverflowError):
        return None

    return None


def parse_accuracy_date(value, month_value=None):
    """Parse full dates and short dates using the row's month and year."""
    parsed = parse_date(value)
    if parsed is not None:
        return parsed

    raw_date = normalize_text(value)
    raw_month = normalize_text(month_value)
    if not raw_date or not raw_month:
        return None

    year_month = _cached_accuracy_year_month(raw_month)
    if year_month is None:
        return None

    year, _source_month = year_month

    # Short date values are month-name plus day, with the separator optional.
    parts = raw_date.replace("-", " ").split()
    if len(parts) != 2 or not parts[1].isdigit():
        return None

    try:
        month = _cached_month_number(parts[0])
        day = int(parts[1])
        return date(year, month, day)
    except (TypeError, ValueError, OverflowError):
        return None



def accuracy_period_key(value, period_type, month_value=None):
    """Return a stable period key, resolving short dates using the row month."""
    parsed = parse_accuracy_date(value, month_value)

    if parsed is None:
        raw_month = normalize_text(month_value)
        # If record_date is absent but MONTH is present, monthly summaries
        # can still include the row without inventing a specific day.
        if period_type == "monthly" and raw_month:
            year_month = _cached_accuracy_year_month(raw_month)
            if year_month:
                year, month = year_month
                return date(year, month, 1).strftime("%Y-%m")

    if not parsed:
        return None

    if period_type == "daily":
        return parsed.isoformat()
    if period_type == "weekly":
        monday = parsed - timedelta(days=parsed.weekday())
        return monday.isoformat()
    if period_type == "monthly":
        return parsed.strftime("%Y-%m")
    return None


def accuracy_period_dates(period_key, period_type):

    if not period_key:
        return None, None

    try:

        if period_type == "daily":

            start = date.fromisoformat(period_key)
            return start, start

        if period_type == "weekly":

            start = date.fromisoformat(period_key)

            return (
                start,
                start + timedelta(days=6)
            )

        if period_type == "monthly":

            year, month = map(
                int,
                period_key.split("-")
            )

            start = date(year, month, 1)

            if month == 12:

                end = date(year + 1, 1, 1) - timedelta(days=1)

            else:

                end = date(year, month + 1, 1) - timedelta(days=1)

            return start, end

    except (ValueError, TypeError):

        return None, None

    return None, None


def previous_accuracy_period(period_key, period_type):

    start, end = accuracy_period_dates(
        period_key,
        period_type
    )

    if not start:
        return None

    if period_type == "daily":

        previous = start - timedelta(days=1)

        return previous.isoformat()

    if period_type == "weekly":

        previous = start - timedelta(days=7)

        return previous.isoformat()

    if period_type == "monthly":

        if start.month == 1:

            previous = date(
                start.year - 1,
                12,
                1
            )

        else:

            previous = date(
                start.year,
                start.month - 1,
                1
            )

        return previous.strftime("%Y-%m")

    return None


def format_accuracy(value):

    if value is None:
        return "—"

    try:

        return f"{float(value):.2f}%"

    except (ValueError, TypeError):

        return "—"


def calculate_weighted_accuracy(audited, errors):

    audited = number_value(audited) or 0
    errors = number_value(errors) or 0

    if audited <= 0:
        return None

    return (
        (audited - errors)
        / audited
    ) * 100


# =========================================================
# GET ACCURACY RECORDS
# =========================================================

def get_accuracy_records(project_ids=None, start_date=None):

    with db() as con:

        # Existing deployments may not have run the optional init-db CLI.
        ensure_accuracy_batch_column(con)

        base_query = """
            SELECT
                id,
                sheet,
                username,
                biller_name,
                month,
                weekly,
                record_date,
                accuracy_type,
                accuracy_value,
                bills_processed,
                audited,
                errors,
                source_row,
                project_id,
                imported_at,
                batch_no,
                site
            FROM accuracy_records
            WHERE (
                (record_date IS NOT NULL AND TRIM(record_date) != '')
                OR (month IS NOT NULL AND TRIM(month) != '')
            )
        """

        params = ()

        if project_ids is not None:

            project_ids = [
                int(project_id)
                for project_id in project_ids
            ]

            if not project_ids:
                return []

            placeholders = ", ".join(
                ["?"] * len(project_ids)
            )

            base_query += f"""
                AND project_id IN ({placeholders})
            """

            params = tuple(project_ids)

        # record_date is normalized to ISO YYYY-MM-DD during import.
        # Apply optional dashboard cutoffs in SQL to avoid loading old history.
        if start_date:
            base_query += " AND record_date >= ?"
            params = (*params, start_date)

        base_query += " ORDER BY record_date"

        rows = con.execute(
            base_query,
            params
        ).fetchall()

    records = [dict(row) for row in rows]
    for record in records:
        record["batch_no"] = normalize_batch_no(record.get("batch_no"))
    return records

# =========================================================
# BUILD ACCURACY SUMMARY
# =========================================================


def build_accuracy_context(
    allowed_project_ids=None,
    selected_project="all",
    period_type="monthly",
    selected_period=None,
    below_from_date=None,
    below_to_date=None,
    below_category="all",
    history_project="all",
    history_period_type="monthly",
    selected_batch="all",
    history_batch="all",
    below_batch="all",
    include_history=True,
    min_record_date=None,
    selected_site="all",
    history_site="all",
    use_request_site=True,
    history_only=False
):
    if period_type not in ("daily", "weekly", "monthly"):
        period_type = "monthly"
    if history_period_type not in ("daily", "weekly", "monthly"):
        history_period_type = "monthly"

    selected_batch = normalize_batch_no(selected_batch) or "all"
    history_batch = normalize_batch_no(history_batch) or "all"
    below_batch = normalize_batch_no(below_batch) or "all"

    if selected_site == "all" and use_request_site:
        selected_site = normalize_site_name(request.args.get("site")) or "all"
    # Non-admin accounts are restricted to their assigned Site.
    if normalize_text(session.get("role")).lower() != "admin" and session.get("site"):
        selected_site = normalize_site_name(session.get("site"))

    
    # -----------------------------------------------------
    # INDEPENDENT BELOW 90% DATE RANGE
    # -----------------------------------------------------

    try:
        below_from = (
            date.fromisoformat(below_from_date)
            if below_from_date else None
        )
    except (TypeError, ValueError):
        below_from = None

    try:
        below_to = (
            date.fromisoformat(below_to_date)
            if below_to_date else None
        )
    except (TypeError, ValueError):
        below_to = None

    if below_from and below_to and below_from > below_to:
        below_from, below_to = below_to, below_from
    
    below_category = normalize_text(
        below_category
    ).lower() or "all"

    if below_category not in ("all", "internal", "external"):
        below_category = "all"

    allowed_set = None
    if allowed_project_ids is not None:
        allowed_set = {int(value) for value in allowed_project_ids}

    records = get_accuracy_records(
        sorted(allowed_set) if allowed_set is not None else None,
        start_date=min_record_date
    )

    selected_site = normalize_site_name(selected_site) or "all"
    history_site = normalize_site_name(history_site) or "all"
    if normalize_text(session.get("role")).lower() != "admin" and session.get("site"):
        history_site = normalize_site_name(session.get("site"))
    if selected_site.casefold() == "all":
        selected_site = "all"
    else:
        records = [row for row in records
                   if normalize_site_name(row.get("site")).casefold() == selected_site.casefold()]

    with db() as con:
        project_rows = con.execute(
            "SELECT id, project_name, active FROM projects ORDER BY project_name"
        ).fetchall()

    project_names = {int(row["id"]): row["project_name"] for row in project_rows}

    # Validate the requested project against the viewer's permitted set.
    if selected_project != "all":
        try:
            selected_id = int(selected_project)
        except (TypeError, ValueError):
            selected_id = None
        if selected_id is None or (allowed_set is not None and selected_id not in allowed_set):
            selected_project = "all"
        else:
            records = [
                row for row in records
                if row.get("project_id") is not None
                and int(row["project_id"]) == selected_id
            ]


    
    # Batch options are sourced from both INTERNAL and EXTERNAL accuracy sheets.
    batch_options = sorted({
        normalize_batch_no(row.get("batch_no"))
        for row in records
        if normalize_batch_no(row.get("batch_no"))
    }, reverse=True)
    below_batch_options = list(batch_options)
    below_batch = normalize_batch_no(below_batch) or "all"
    if below_batch != "all" and below_batch not in below_batch_options:
        below_batch = "all"
    below_records = list(records)

    selected_batch = normalize_batch_no(selected_batch) or "all"
    if selected_batch != "all" and selected_batch not in batch_options:
        selected_batch = "all"
    if selected_batch != "all":
        records = [row for row in records if normalize_text(row.get("batch_no")) == selected_batch]

    # A history-only recursive call needs only the accuracy period
    # aggregates. Avoid loading ERROR rows and calculating dashboard,
    # Below 90%, and improvement sections a second time.
    if history_only:
        history_period_keys = set()
        history_row_periods = {}
        for row in records:
            key = accuracy_period_key(
                row.get("record_date"),
                period_type,
                row.get("month")
            )
            if key and key >= "2026-01":
                history_row_periods[id(row)] = key
                history_period_keys.add(key)

        history_totals = {
            key: {kind: {"audited": 0.0, "errors": 0.0} for kind in ACCURACY_TYPES}
            for key in history_period_keys
        }
        for row in records:
            key = history_row_periods.get(id(row))
            kind = normalize_accuracy_type(row.get("accuracy_type"))
            if key not in history_totals or kind not in ACCURACY_TYPES:
                continue
            history_totals[key][kind]["audited"] += number_value(row.get("audited")) or 0
            history_totals[key][kind]["errors"] += number_value(row.get("errors")) or 0

        history_period_rows = []
        for key in sorted(history_totals, reverse=True):
            item = {"period": key}
            for kind in ACCURACY_TYPES:
                totals = history_totals[key][kind]
                item[kind] = calculate_weighted_accuracy(totals["audited"], totals["errors"])
            history_period_rows.append(item)

        return {
            "period_history": history_period_rows,
            "selected_project": str(selected_project),
            "batch_options": batch_options,
            "selected_batch": selected_batch
        }

    # -----------------------------------------------------
    # GET ALL ERROR DATES
    # Use BILLED DATE from ERROR sheet
    # -----------------------------------------------------

    error_conditions = [
        "billed_date IS NOT NULL",
        "TRIM(billed_date) != ''"
    ]

    error_params = [min_record_date] if min_record_date else []
    if min_record_date:
        # billed_date is normalized to ISO YYYY-MM-DD during import.
        error_conditions.append("billed_date >= ?")

    if allowed_set is not None:

        if not allowed_set:
            error_rows = []

        else:
            placeholders = ", ".join(
                ["?"] * len(allowed_set)
            )

            error_conditions.append(
                f"project_id IN ({placeholders})"
            )

            error_params.extend(sorted(allowed_set))

            if selected_project != "all":
                error_conditions.append("project_id = ?")
                error_params.append(int(selected_project))

            with db() as con:

                error_rows = con.execute(
                    f"""
                    SELECT billed_date, project_id, imported_at, site
                    FROM error_records
                    WHERE {" AND ".join(error_conditions)}
                    """,
                    tuple(error_params)
                ).fetchall()

    else:

        if selected_project != "all":
            error_conditions.append("project_id = ?")
            error_params.append(int(selected_project))

        with db() as con:

            error_rows = con.execute(
                f"""
                SELECT billed_date, project_id, imported_at, site
                FROM error_records
                WHERE {" AND ".join(error_conditions)}
                """,
                tuple(error_params)
            ).fetchall()

    if selected_site != "all":
        error_rows = [row for row in error_rows
                      if normalize_site_name(row["site"]).casefold() == selected_site.casefold()]

    # -----------------------------------------------------
    # BUILD AVAILABLE PERIODS
    # Include every period present in the retained historical
    # records, regardless of when the records were imported.
    # -----------------------------------------------------

    period_keys = set()
    row_periods = {}

    # Include all historical accuracy records.
    for row in records:
        key = accuracy_period_key(
            row.get("record_date"),
            period_type,
            row.get("month")
        )

        # Accuracy Monitoring period options start at January 2026.
        # Older records remain stored but are excluded from this period selector.
        if key and key >= "2026-01":
            row_periods[id(row)] = key
            period_keys.add(key)

    # Include ERROR records from January 2026 onward as well.
    for row in error_rows:
        key = accuracy_period_key(
            row["billed_date"],
            period_type
        )

        if key and key >= "2026-01":
            period_keys.add(key)

    periods = sorted(period_keys)

    # Keep all Period Type choices available without submitting the Summary form.
    period_options_by_type = {}
    for option_type in ("daily", "weekly", "monthly"):
        option_keys = set()
        for row in records:
            option_key = accuracy_period_key(
                row.get("record_date"), option_type, row.get("month")
            )
            if option_key and option_key >= "2026-01":
                option_keys.add(option_key)
        for row in error_rows:
            option_key = accuracy_period_key(row["billed_date"], option_type)
            if option_key and option_key >= "2026-01":
                option_keys.add(option_key)
        period_options_by_type[option_type] = sorted(option_keys)

    # Full period history, aggregated with the same weighted-accuracy formula.
    period_history_map = {
        key: {kind: {"audited": 0.0, "errors": 0.0} for kind in ACCURACY_TYPES}
        for key in periods
    }
    for row in records:
        key = row_periods.get(id(row))
        kind = normalize_accuracy_type(row.get("accuracy_type"))
        if key not in period_history_map or kind not in ACCURACY_TYPES:
            continue
        period_history_map[key][kind]["audited"] += number_value(row.get("audited")) or 0
        period_history_map[key][kind]["errors"] += number_value(row.get("errors")) or 0

    period_history = []
    for key in sorted(period_history_map, reverse=True):
        item = {"period": key}
        for kind in ACCURACY_TYPES:
            totals = period_history_map[key][kind]
            item[kind] = calculate_weighted_accuracy(totals["audited"], totals["errors"])
        period_history.append(item)

    if selected_period not in period_keys:
        selected_period = periods[-1] if periods else ""

    previous_period = previous_accuracy_period(
        selected_period,
        period_type
    )

    def aggregate_record(target_map, group_key, row):
        username = normalize_text(row.get("username"))
        project_id = row.get("project_id")
        project_id = int(project_id) if project_id is not None else None
        accuracy_type = normalize_accuracy_type(row.get("accuracy_type"))
        item = target_map.setdefault(group_key, {
            "username": username,
            "biller_name": normalize_text(row.get("biller_name")) or username,
            "project_id": project_id,
            "project_name": project_names.get(project_id, "Unassigned") if project_id is not None else "Unassigned",
            "accuracy_type": accuracy_type,
            "audited": 0.0,
            "errors": 0.0,
            "bills_processed": 0.0
        })
        item["audited"] += number_value(row.get("audited")) or 0
        item["errors"] += number_value(row.get("errors")) or 0
        item["bills_processed"] += number_value(row.get("bills_processed")) or 0

    current_aggregates = {}
    previous_aggregates = {}
    for row in records:
        period_key = row_periods.get(id(row))
        accuracy_type = normalize_accuracy_type(row.get("accuracy_type"))
        if not period_key or accuracy_type not in ACCURACY_TYPES:
            continue
        project_id = row.get("project_id")
        project_id = int(project_id) if project_id is not None else None
        group_key = (normalize_text(row.get("username")), project_id, accuracy_type)
        if period_key == selected_period:
            aggregate_record(current_aggregates, group_key, row)
        elif period_key == previous_period:
            aggregate_record(previous_aggregates, group_key, row)

    summary = {}
    # Below 90% shows only INTERNAL and EXTERNAL (WOC source).
    # EXTERNAL_WC is intentionally excluded from this section.
    below_90 = {
        "INTERNAL": [],
        "EXTERNAL": []
    }
    for accuracy_type in ACCURACY_TYPES:
        matching = [item for item in current_aggregates.values() if item["accuracy_type"] == accuracy_type]
        audited = sum(item["audited"] for item in matching)
        errors = sum(item["errors"] for item in matching)
        bills = sum(item["bills_processed"] for item in matching)
        summary[accuracy_type] = {
            "audited": audited,
            "errors": errors,
            "bills_processed": bills,
            "accuracy": calculate_weighted_accuracy(audited, errors)
        }

    improvements = []
    for key, current in current_aggregates.items():
        current_accuracy = calculate_weighted_accuracy(current["audited"], current["errors"])
        current["accuracy"] = current_accuracy

        previous = previous_aggregates.get(key)
        previous_accuracy = (
            calculate_weighted_accuracy(previous["audited"], previous["errors"])
            if previous else None
        )
        if previous_accuracy is None:
            change = None
            status = "New Record"
            note = "No previous period record is available for comparison."
        else:
            change = current_accuracy - previous_accuracy if current_accuracy is not None else None
            if change is None:
                status, note = "No Data", "No audited records for this period."
            elif change > 0:
                status = "Improved"
                note = f"Improved by {change:.2f} percentage points" + (", but still below 90%." if current_accuracy < 90 else ".")
            elif change < 0:
                status = "Declined"
                note = f"Declined by {abs(change):.2f} percentage points."
            else:
                status, note = "No Change", "Accuracy remained the same."

        improvements.append({
            "biller_name": current["biller_name"],
            "username": current["username"],
            "project_id": current["project_id"],
            "project_name": current["project_name"],
            "accuracy_type": current["accuracy_type"],
            "previous_accuracy": previous_accuracy,
            "current_accuracy": current_accuracy,
            "change": change,
            "status": status,
            "note": note
        })

    # -----------------------------------------------------
    # INDEPENDENT BELOW 90% DATE RANGE FILTER
    # -----------------------------------------------------

    below_date_aggregates = {}

    for row in below_records:

        if below_batch != "all" and normalize_batch_no(row.get("batch_no")) != below_batch:
            continue

        accuracy_type = normalize_accuracy_type(
            row.get("accuracy_type")
        )

        if accuracy_type not in ("INTERNAL", "EXTERNAL_WOC"):
            continue

        record_day = parse_accuracy_date(
            row.get("record_date"),
            row.get("month")
        )

        if not record_day:
            continue

        if below_from and record_day < below_from:
            continue

        if below_to and record_day > below_to:
            continue

        project_id = row.get("project_id")
        project_id = int(project_id) if project_id is not None else None

        audited_value = number_value(row.get("audited")) or 0

        # Ignore rows/dates without audited volume.
        if audited_value <= 0:
            continue

        group_key = (
            normalize_text(row.get("username")),
            project_id,
            accuracy_type
        )

        date_key = record_day.isoformat()

        aggregate_key = (group_key, date_key)

        item = below_date_aggregates.setdefault(aggregate_key, {
            "username": normalize_text(row.get("username")),
            "biller_name": normalize_text(row.get("biller_name")) or normalize_text(row.get("username")),
            "project_id": project_id,
            "project_name": project_names.get(project_id, "Unassigned") if project_id is not None else "Unassigned",
            "accuracy_type": accuracy_type,
            "audited": 0.0,
            "errors": 0.0,
            "bills_processed": 0.0,
            "accuracy_weighted_sum": 0.0,
            "accuracy_weight": 0.0,
            "accuracy_fallback_sum": 0.0,
            "accuracy_fallback_count": 0
        })

        accuracy_value = number_value(row.get("accuracy_value"))
        item["audited"] += audited_value
        item["errors"] += number_value(row.get("errors")) or 0
        item["bills_processed"] += number_value(row.get("bills_processed")) or 0

        if accuracy_value is not None and 0 <= accuracy_value <= 100:
            if audited_value > 0:
                item["accuracy_weighted_sum"] += accuracy_value * audited_value
                item["accuracy_weight"] += audited_value
            item["accuracy_fallback_sum"] += accuracy_value
            item["accuracy_fallback_count"] += 1

    # Group daily aggregates by biller, project, and accuracy type.
    below_groups = {}

    for (group_key, date_key), item in below_date_aggregates.items():

        if item["accuracy_weight"] > 0:
            daily_accuracy = item["accuracy_weighted_sum"] / item["accuracy_weight"]
        elif item["accuracy_fallback_count"] > 0:
            daily_accuracy = item["accuracy_fallback_sum"] / item["accuracy_fallback_count"]
        else:
            daily_accuracy = None

        below_groups.setdefault(group_key, []).append({
            **item,
            "record_date": date_key,
            "accuracy": daily_accuracy
        })

    # Compare first available date against latest available date.
    for group_key, daily_items in below_groups.items():

        daily_items.sort(
            key=lambda item: item["record_date"]
        )

        # INITIAL and LATEST compare the first and last dates with
        # valid accuracy results. Totals below cover the entire selected range.
        accuracy_items = [
            item for item in daily_items
            if item.get("accuracy") is not None
        ]

        if not accuracy_items:
            continue

        first_record = accuracy_items[0]
        latest_record = accuracy_items[-1]

        first_accuracy = first_record["accuracy"]
        latest_accuracy = latest_record["accuracy"]

        range_audited = sum(item["audited"] for item in daily_items)
        range_errors = sum(item["errors"] for item in daily_items)
        range_bills_processed = sum(item["bills_processed"] for item in daily_items)

        if latest_accuracy is not None and latest_accuracy >= 90:
            continue

        if latest_accuracy is None:
            # No latest result in the selected date range:
            # do not calculate a change or classify it as Decreased.
            change = None
            status = "No Latest Data"

        elif first_accuracy is None:
            change = None
            status = "New Record"

        else:
            # CHANGE = LATEST ACCURACY - INITIAL ACCURACY.
            # Negative means accuracy decreased; positive means improved.
            change = latest_accuracy - first_accuracy

            if change < 0:
                status = "Decreased"
            elif change > 0:
                status = "Improved"
            else:
                status = "No Change"

        display_type = (
            "INTERNAL"
            if latest_record["accuracy_type"] == "INTERNAL"
            else "EXTERNAL"
        )

        below_90[display_type].append({
            **latest_record,
            "audited": range_audited,
            "errors": range_errors,
            "bills_processed": range_bills_processed,
            "initial_date": first_record["record_date"],
            "latest_date": latest_record["record_date"],
            "initial_accuracy": first_accuracy,
            "latest_accuracy": latest_accuracy,
            "change": change,
            "status": status,
            "accuracy_display": format_accuracy(latest_accuracy)
        })

    # -----------------------------------------------------
    # FILTER BELOW 90% BY CATEGORY
    # -----------------------------------------------------

    if below_category == "internal":
        below_90["EXTERNAL"] = []

    elif below_category == "external":
        below_90["INTERNAL"] = []

    # Prioritize billers who need the most attention:
    # 1) Decreased, especially the largest accuracy drop
    # 2) No improvement
    # 3) New records with no earlier result to compare
    # 4) Improving billers (still below 90%, but showing progress)
    # Within each group, lower latest accuracy comes first.
    attention_priority = {
        "Decreased": 0,
        "No Change": 1,
        "New Record": 2,
        "No Latest Data": 3,
        "Improved": 4
    }

    for accuracy_type in ("INTERNAL", "EXTERNAL"):
        below_90[accuracy_type].sort(
            key=lambda item: (
                attention_priority.get(item.get("status"), 4),
                -(item.get("change") or 0),
                item.get("accuracy") if item.get("accuracy") is not None else 101
            )
        )

    improvements.sort(key=lambda item: (
        item["project_name"], item["biller_name"], item["accuracy_type"]
    ))

    # Keep the separate Below 90% and Accuracy Improvement Monitoring
    # sections independent from the BATCH # filter used by the summary.
    if include_history and selected_batch != "all":
        unfiltered_context = build_accuracy_context(
            allowed_project_ids=sorted(allowed_set) if allowed_set is not None else None,
            selected_project=selected_project,
            period_type=period_type,
            selected_period=selected_period,
            below_from_date=below_from_date,
            below_to_date=below_to_date,
            below_category=below_category,
            selected_batch="all",
            history_batch="all",
            below_batch=below_batch,
            include_history=False,
            selected_site=selected_site
        )
        improvements = unfiltered_context["improvements"]

    with db() as con:
        site_rows = con.execute("SELECT project_id, site FROM project_sites ORDER BY site").fetchall()
    site_map = {}
    for site_row in site_rows:
        project_id = int(site_row["project_id"])
        if allowed_set is None or project_id in allowed_set:
            site_map.setdefault(project_id, []).append(site_row["site"])

    site_project_id = None
    if selected_project != "all":
        try:
            site_project_id = int(selected_project)
        except (TypeError, ValueError):
            pass
    visible_site_values = sorted({
        site for project_id, project_sites in site_map.items()
        if site_project_id is None or project_id == site_project_id
        for site in project_sites
    }, key=str.casefold)
    if allowed_set is None:
        visible_projects = [
            {"id": int(row["id"]), "project_name": row["project_name"],
             "sites": ", ".join(site_map.get(int(row["id"]), []))}
            for row in project_rows if bool(con_value(row, "active", 1))
        ]
    else:
        visible_projects = [
            {"id": int(row["id"]), "project_name": row["project_name"],
             "sites": ", ".join(site_map.get(int(row["id"]), []))}
            for row in project_rows
            if int(row["id"]) in allowed_set and bool(con_value(row, "active", 1))
        ]

    history_batches = batch_options
    if history_batch not in history_batches:
        history_batch = "all"
    history_site_options = sorted({
        site for project_id, project_sites in site_map.items()
        if history_project == "all" or str(project_id) == str(history_project)
        for site in project_sites
    }, key=str.casefold)
    if include_history:
        history_context = build_accuracy_context(
            allowed_project_ids=sorted(allowed_set) if allowed_set is not None else None,
            selected_project=history_project,
            period_type=history_period_type,
            selected_period=None,
            below_from_date=below_from_date,
            below_to_date=below_to_date,
            below_category=below_category,
            selected_batch=history_batch,
            include_history=False,
            selected_site=history_site,
            use_request_site=False,
            history_only=True
        )
        period_history = history_context["period_history"]
        history_project = history_context["selected_project"]
        history_batches = history_context["batch_options"]
        history_batch = history_context["selected_batch"]

    return {
        "below_from_date": (
            below_from.isoformat()
            if below_from else ""
        ),
        "below_to_date": (
            below_to.isoformat()
            if below_to else ""
        ),
        "below_category": below_category,
        "below_batch_options": below_batch_options,
        "below_batch": below_batch,
        "below_90": below_90,
        "format_accuracy": format_accuracy,
        "improvements": improvements,
        "period_type": period_type,
        "period_history": period_history,
        "history_project": str(history_project),
        "history_period_type": history_period_type,
        "history_site": history_site,
        "history_sites": history_site_options,
        "batch_options": batch_options,
        "selected_batch": selected_batch,
        "history_batches": history_batches if include_history else batch_options,
        "history_batch": str(history_batch),
        "periods": periods,
        "period_options_by_type": period_options_by_type,
        "projects": visible_projects,
        "selected_period": selected_period,
        "selected_project": str(selected_project),
        "selected_site": selected_site,
        "sites": visible_site_values,
        "summary": summary
    }


# =========================================================
# SAFE ROW VALUE HELPER
# =========================================================

def con_value(row, key, default=None):

    try:

        return row[key]

    except (KeyError, IndexError, TypeError):

        return default


# =========================================================
# ADMIN ACCURACY PAGE
# =========================================================

@app.route("/admin/accuracy")
@login_required
@admin_required
def admin_accuracy():

    period_type = normalize_text(
        request.args.get("period")
    ).lower() or "monthly"

    selected_project = normalize_text(
        request.args.get("project_id")
    ) or "all"

    selected_period = normalize_text(
        request.args.get("date")
    )

    below_from_date = normalize_text(
        request.args.get("below_from")
    )

    below_to_date = normalize_text(
        request.args.get("below_to")
    )

    below_category = normalize_text(
        request.args.get("below_category")
    ).lower() or "all"

    context = build_accuracy_context(
        allowed_project_ids=None,
        selected_project=selected_project,
        period_type=period_type,
        selected_period=selected_period,
        below_from_date=below_from_date,
        below_to_date=below_to_date,
        below_category=below_category,
        history_project=normalize_text(request.args.get("history_project_id")) or "all",
        history_period_type=normalize_text(request.args.get("history_period")).lower() or "monthly"
    )

    context["accuracy_endpoint"] = "admin_accuracy"

    return render_template(
        "accuracy.html",
        **context
    )


# =========================================================
# QC ACCURACY PAGE
# QC can only view accuracy for assigned projects.
# =========================================================

@app.route("/qc/accuracy")
@login_required
@qc_required
def qc_accuracy():

    allowed_ids = get_user_project_ids()

    period_type = normalize_text(
        request.args.get("period")
    ).lower() or "monthly"

    selected_project = normalize_text(
        request.args.get("project_id")
    ) or "all"

    selected_period = normalize_text(
        request.args.get("date")
    )

    below_from_date = normalize_text(
        request.args.get("below_from")
    )

    below_to_date = normalize_text(
        request.args.get("below_to")
    )

    below_category = normalize_text(
        request.args.get("below_category")
    ).lower() or "all"

    context = build_accuracy_context(
        allowed_project_ids=allowed_ids,
        selected_project=selected_project,
        period_type=period_type,
        selected_period=selected_period,
        below_from_date=below_from_date,
        below_to_date=below_to_date,
        below_category=below_category,
        history_project=normalize_text(request.args.get("history_project_id")) or "all",
        history_period_type=normalize_text(request.args.get("history_period")).lower() or "monthly"
    )

    context["accuracy_endpoint"] = "qc_accuracy"
    
    return render_template(
        "accuracy.html",
        **context
    )


# =========================================================
# BILLER: GET OWN ASSIGNED PROJECT IDS
# =========================================================

def get_biller_project_ids():

    user_id = session.get("user_id")

    if not user_id:
        return []

    return get_user_project_ids(user_id)


def get_act_external_accuracy_summary(project_ids):
    """
    Return project-wide ACT External accuracy for authorized project IDs.
    Use imported accuracy_value values directly; when multiple rows exist
    for a month/type, average those imported values rather than recalculating.
    Only rows from the latest EXTERNAL import for each project/month are used.
    """
    clean_ids = sorted({
        int(value) for value in (project_ids or [])
        if str(value).strip().isdigit()
    })
    if not clean_ids:
        return []

    placeholders = ", ".join(["?"] * len(clean_ids))

    with db() as con:
        rows = con.execute(
            f"""
            WITH external_rows AS (
                SELECT
                    ar.project_id,
                    CASE
                        WHEN TRIM(COALESCE(ar.month, '')) <> ''
                        THEN TRIM(ar.month)
                        ELSE SUBSTR(ar.record_date, 1, 7)
                    END AS period,
                    ar.imported_at,
                    ar.accuracy_type,
                    ar.accuracy_value,
                    ar.month,
                    ar.record_date
                FROM accuracy_records ar
                INNER JOIN projects p
                    ON p.id = ar.project_id
                WHERE ar.project_id IN ({placeholders})
                  AND UPPER(TRIM(COALESCE(p.project_name, ''))) = 'ACT'
                  AND UPPER(TRIM(COALESCE(ar.sheet, ''))) = 'EXTERNAL'
            ),
            latest_imports AS (
                SELECT
                    project_id,
                    period,
                    MAX(imported_at) AS latest_imported_at
                FROM external_rows
                GROUP BY project_id, period
            )
            SELECT
                er.period,
                er.accuracy_type,
                AVG(CAST(er.accuracy_value AS DOUBLE PRECISION)) AS accuracy
            FROM external_rows er
            INNER JOIN latest_imports li
                ON li.project_id = er.project_id
               AND li.period = er.period
               AND li.latest_imported_at = er.imported_at
            GROUP BY er.period, er.accuracy_type
            ORDER BY er.period DESC
            """,
            tuple(clean_ids)
        ).fetchall()

    summaries = {}
    for row in rows:
        raw_period = normalize_text(row["period"])
        raw_month = raw_period
        raw_date = ""

        parsed_date = parse_date(raw_date)
        if parsed_date is not None:
            period = parsed_date.strftime("%Y-%m")
        else:
            year_month = _cached_accuracy_year_month(raw_month)
            if year_month is not None:
                period = f"{year_month[0]:04d}-{year_month[1]:02d}"
            elif len(raw_period) == 7 and raw_period[4] == "-":
                period = raw_period
            else:
                continue

        # Keep the January 2026 cutoff while accepting month labels such as
        # "November 2026" as well as the canonical "2026-11" format.
        if period < "2026-01":
            continue

        # Imported rows are stored using canonical types such as EXTERNAL_WC
        # and EXTERNAL_WOC, not the original workbook column headings.
        accuracy_type = normalize_accuracy_type(row["accuracy_type"])
        item = summaries.setdefault(
            period,
            {"period": period, "external_wc": None, "external_woc": None}
        )
        if accuracy_type == "EXTERNAL_WC":
            item["external_wc"] = number_value(row["accuracy"])
        elif accuracy_type == "EXTERNAL_WOC":
            item["external_woc"] = number_value(row["accuracy"])

    return [summaries[key] for key in sorted(summaries, reverse=True)]

# =========================================================
# BILLER: ACCURACY SUMMARY FOR SELECTED MONTH
# =========================================================

def get_biller_accuracy_summary(
    username,
    project_ids,
    period_type="monthly",
    selected_period=None,
    selected_project="all",
    history_project="all",
    history_period_type="monthly",
    selected_batch="all",
    history_batch="all",
    include_history=True,
    selected_site="all",
    history_site="all"
):
    if period_type not in ("daily", "weekly", "monthly"):
        period_type = "monthly"
    if history_period_type not in ("daily", "weekly", "monthly"):
        history_period_type = "monthly"

    empty_summary = {
        "accuracy": None,
        "audited": 0,
        "errors": 0
    }

    all_project_ids = [int(value) for value in project_ids]
    if selected_project != "all":
        try:
            requested_project = int(selected_project)
        except (TypeError, ValueError):
            requested_project = None
        if requested_project in all_project_ids:
            project_ids = [requested_project]
        else:
            selected_project = "all"

    if not project_ids:
        return {
            "periods": [],
            "period_history": [],
            "batch_options": [],
            "selected_batch": "all",
            "history_batches": [],
            "history_batch": "all",
            "history_project": "all",
            "history_period_type": history_period_type,
            "projects": [],
            "selected_project": "all",
            "selected_site": selected_site,
            "sites": [],
            "selected_period": "",
            "period_type": period_type,
            "internal_summary": dict(empty_summary),
            "external_wc_summary": dict(empty_summary),
            "external_woc_summary": dict(empty_summary)
        }

    with db() as con:
        project_rows = con.execute(
            "SELECT id, project_name FROM projects WHERE id IN (" +
            ", ".join(["?"] * len(project_ids)) + ")",
            tuple(project_ids)
        ).fetchall()
    project_names = {
        int(row["id"]): row["project_name"] for row in project_rows
    }
    with db() as con:
        site_rows = con.execute(
            "SELECT project_id, site FROM project_sites WHERE project_id IN (" +
            ", ".join(["?"] * len(all_project_ids)) + ") ORDER BY site",
            tuple(all_project_ids)
        ).fetchall()
    project_site_map = {}
    for site_row in site_rows:
        project_site_map.setdefault(int(site_row["project_id"]), []).append(site_row["site"])

    placeholders = ", ".join(["?"] * len(project_ids))

    with db() as con:
        # Apply the additive migration before reading BATCH # on older databases.
        ensure_accuracy_batch_column(con)
        rows = con.execute(
            f"""
            SELECT
                username,
                record_date,
                month,
                weekly,
                sheet,
                imported_at,
                accuracy_type,
                audited,
                errors,
                accuracy_value,
                project_id,
                batch_no,
                site
            FROM accuracy_records
            WHERE project_id IN ({placeholders})
            ORDER BY record_date
            """,
            tuple(project_ids)
        ).fetchall()

    # Only use records from the latest imported workbook batch
    # for each assigned project and accuracy sheet. Older rows remain
    # in the database for history but cannot create stale filter dates.
    latest_imports = {}
    for row in rows:
        project_key = int(row["project_id"]) if row["project_id"] is not None else None
        sheet_key = normalize_text(row["sheet"]).upper()
        imported_at = normalize_text(row["imported_at"])
        if not imported_at:
            continue
        key = (project_key, sheet_key)
        if imported_at > latest_imports.get(key, ""):
            latest_imports[key] = imported_at

    # ACT project-wide External records are versioned per reporting month.
    # Keep the newest import for each ACT project/month, matching the shared
    # ACT External summary used by the dashboard. Other records retain the
    # existing latest-import-per-project/sheet behavior.
    latest_act_external_imports = {}
    for row in rows:
        project_key = int(row["project_id"]) if row["project_id"] is not None else None
        if (
            normalize_text(row["sheet"]).upper() != "EXTERNAL"
            or normalize_text(project_names.get(project_key, "")).upper() != "ACT"
            or normalize_text(row["username"]) != "__ACT_PROJECT_WIDE__"
        ):
            continue
        month_key = accuracy_period_key(row.get("record_date"), "monthly", row.get("month"))
        imported_at = normalize_text(row.get("imported_at"))
        if month_key and imported_at:
            key = (project_key, month_key)
            if imported_at > latest_act_external_imports.get(key, ""):
                latest_act_external_imports[key] = imported_at

    current_rows = []
    for row in rows:
        project_key = int(row["project_id"]) if row["project_id"] is not None else None
        sheet_key = normalize_text(row["sheet"]).upper()
        row_username = normalize_text(row["username"])
        is_act_shared_external = (
            sheet_key == "EXTERNAL"
            and normalize_text(project_names.get(project_key, "")).upper() == "ACT"
            and row_username == "__ACT_PROJECT_WIDE__"
        )
        if is_act_shared_external:
            month_key = accuracy_period_key(row.get("record_date"), "monthly", row.get("month"))
            latest_for_month = latest_act_external_imports.get((project_key, month_key))
            if not latest_for_month or normalize_text(row.get("imported_at")) != latest_for_month:
                continue
        elif normalize_text(row["imported_at"]) != latest_imports.get((project_key, sheet_key)):
            continue

        is_own_record = row_username.casefold() == normalize_text(username).casefold()
        if not (is_own_record or is_act_shared_external):
            continue
        current_rows.append(dict(row))

    selected_site = normalize_site_name(selected_site) or "all"
    if selected_site != "all":
        current_rows = [row for row in current_rows
                        if normalize_site_name(row.get("site")).casefold() == selected_site.casefold()]
    site_options = sorted({site for values in project_site_map.values() for site in values}, key=str.casefold)

    batch_options = sorted({
        normalize_text(row.get("batch_no"))
        for row in current_rows
        if normalize_text(row.get("batch_no"))
    }, reverse=True)
    if selected_batch != "all" and selected_batch not in batch_options:
        selected_batch = "all"
    if selected_batch != "all":
        current_rows = [
            row for row in current_rows
            if normalize_text(row.get("batch_no")) == selected_batch
        ]

    periods = set()
    row_periods = {}
    for index, row in enumerate(current_rows):
        period_key = accuracy_period_key(
            row.get("record_date"),
            period_type,
            row.get("month")
        )
        # Keep Biller Accuracy Monitoring period options at January 2026 onward.
        if period_key and period_key >= "2026-01":
            periods.add(period_key)
            row_periods[index] = period_key

    periods = sorted(periods)

    # Precompute available periods for each type so the dropdown can change
    # locally while the Summary remains unchanged until Apply is clicked.
    period_options_by_type = {}
    for option_type in ("daily", "weekly", "monthly"):
        option_keys = set()
        for row in current_rows:
            option_key = accuracy_period_key(
                row.get("record_date"), option_type, row.get("month")
            )
            if option_key and option_key >= "2026-01":
                option_keys.add(option_key)
        period_options_by_type[option_type] = sorted(option_keys)

    history_map = {
        key: {
            kind: {"audited": 0.0, "errors": 0.0, "imported_sum": 0.0, "imported_count": 0}
            for kind in ("INTERNAL", "EXTERNAL_WC", "EXTERNAL_WOC")
        }
        for key in periods
    }
    for index, row in enumerate(current_rows):
        key = row_periods.get(index)
        kind = normalize_accuracy_type(row.get("accuracy_type"))
        if key not in history_map or kind not in history_map[key]:
            continue
        history_map[key][kind]["audited"] += number_value(row.get("audited")) or 0
        history_map[key][kind]["errors"] += number_value(row.get("errors")) or 0
        imported_value = number_value(row.get("accuracy_value"))
        is_act_shared_external = (
            normalize_text(row.get("sheet")).upper() == "EXTERNAL"
            and normalize_text(project_names.get(int(row["project_id"]), "")).upper() == "ACT"
            and normalize_text(row.get("username")) == "__ACT_PROJECT_WIDE__"
        )
        if is_act_shared_external and kind in ("EXTERNAL_WC", "EXTERNAL_WOC") and imported_value is not None:
            history_map[key][kind]["imported_sum"] += imported_value
            history_map[key][kind]["imported_count"] += 1

    period_history = []
    for key in sorted(history_map, reverse=True):
        item = {"period": key}
        for kind in ("INTERNAL", "EXTERNAL_WC", "EXTERNAL_WOC"):
            totals = history_map[key][kind]
            if kind in ("EXTERNAL_WC", "EXTERNAL_WOC") and totals["imported_count"]:
                item[kind] = totals["imported_sum"] / totals["imported_count"]
            else:
                item[kind] = calculate_weighted_accuracy(totals["audited"], totals["errors"])
        period_history.append(item)

    if selected_period not in periods:
        selected_period = periods[-1] if periods else ""

    totals = {
        kind: {"audited": 0.0, "errors": 0.0, "imported_sum": 0.0, "imported_count": 0}
        for kind in ("INTERNAL", "EXTERNAL_WC", "EXTERNAL_WOC")
    }

    for index, row in enumerate(current_rows):
        if row_periods.get(index) != selected_period:
            continue

        accuracy_type = normalize_accuracy_type(row.get("accuracy_type"))
        if accuracy_type not in totals:
            continue

        totals[accuracy_type]["audited"] += number_value(row.get("audited")) or 0
        totals[accuracy_type]["errors"] += number_value(row.get("errors")) or 0
        imported_value = number_value(row.get("accuracy_value"))
        is_act_shared_external = (
            normalize_text(row.get("sheet")).upper() == "EXTERNAL"
            and normalize_text(project_names.get(int(row["project_id"]), "")).upper() == "ACT"
            and normalize_text(row.get("username")) == "__ACT_PROJECT_WIDE__"
        )
        if is_act_shared_external and accuracy_type in ("EXTERNAL_WC", "EXTERNAL_WOC") and imported_value is not None:
            totals[accuracy_type]["imported_sum"] += imported_value
            totals[accuracy_type]["imported_count"] += 1

    summaries = {}
    for accuracy_type, values in totals.items():
        summaries[accuracy_type] = {
            "audited": values["audited"],
            "errors": values["errors"],
            "accuracy": (
                values["imported_sum"] / values["imported_count"]
                if accuracy_type in ("EXTERNAL_WC", "EXTERNAL_WOC") and values["imported_count"]
                else calculate_weighted_accuracy(values["audited"], values["errors"])
            )
        }

    history_site = normalize_site_name(history_site) or "all"
    if normalize_text(session.get("role")).lower() != "admin" and session.get("site"):
        history_site = normalize_site_name(session.get("site"))

    history_batches = batch_options
    if history_batch not in history_batches:
        history_batch = "all"
    if include_history:
        history_context = get_biller_accuracy_summary(
            username,
            all_project_ids,
            period_type=history_period_type,
            selected_period=None,
            selected_project=history_project,
            selected_batch=history_batch,
            include_history=False,
            selected_site=history_site
        )
        period_history = history_context["period_history"]
        history_project = history_context["selected_project"]
        history_batches = history_context["batch_options"]
        history_batch = history_context["selected_batch"]

    return {
        "periods": periods,
        "period_options_by_type": period_options_by_type,
        "period_history": period_history,
        "history_project": str(history_project),
        "history_period_type": history_period_type,
        "history_site": history_site,
        "history_sites": site_options,
        "batch_options": batch_options,
        "selected_batch": selected_batch,
        "history_batches": history_batches if include_history else batch_options,
        "history_batch": str(history_batch),
        "projects": [
            {"id": project_id, "project_name": project_name,
             "sites": ", ".join(project_site_map.get(project_id, []))}
            for project_id, project_name in project_names.items()
            if project_id in all_project_ids
        ],
        "selected_project": str(project_ids[0]) if len(project_ids) == 1 and selected_project != "all" else "all",
        "selected_period": selected_period,
        "selected_site": selected_site,
        "sites": site_options,
        "period_type": period_type,
        "internal_summary": summaries["INTERNAL"],
        "external_wc_summary": summaries["EXTERNAL_WC"],
        "external_woc_summary": summaries["EXTERNAL_WOC"]
    }


# =========================================================
# BILLER ACCURACY MONITORING
# =========================================================
@app.route("/admin/biller-accuracy")
@app.route("/qc/biller-accuracy")
@app.route("/supervisor/biller-accuracy")
@app.route("/biller/biller-accuracy")
@login_required
def biller_accuracy_monitoring():
    role = normalize_text(session.get("role")).lower()
    requested_role = request.path.strip("/").split("/", 1)[0]
    if role not in ("admin", "qc", "supervisor", "biller") or role != requested_role:
        abort(403)
    allowed_ids = None if role == "admin" else (
        get_biller_project_ids() if role == "biller" else get_user_project_ids()
    )
    selected_project = normalize_text(request.args.get("project_id")) or "all"
    period_type = normalize_text(request.args.get("period")).lower() or "monthly"
    selected_period = normalize_text(request.args.get("date"))
    history_project = normalize_text(request.args.get("history_project_id")) or "all"
    history_period_type = normalize_text(request.args.get("history_period")).lower() or "monthly"
    selected_batch = normalize_text(request.args.get("batch_no")) or "all"
    history_batch = normalize_text(request.args.get("history_batch_no")) or "all"
    history_site = normalize_site_name(request.args.get("history_site")) or "all"
    if role == "biller":
        context = get_biller_accuracy_summary(
            session.get("username", ""), allowed_ids or [], period_type,
            selected_period, selected_project, history_project=history_project,
            history_period_type=history_period_type, selected_batch=selected_batch,
            history_batch=history_batch,
            selected_site=normalize_site_name(request.args.get("site")) or "all",
            history_site=history_site
        )
    else:
        context = build_accuracy_context(
            allowed_project_ids=allowed_ids, selected_project=selected_project,
            period_type=period_type, selected_period=selected_period,
            history_project=history_project, history_period_type=history_period_type,
            selected_batch=selected_batch, history_batch=history_batch,
            selected_site=normalize_site_name(request.args.get("site")) or "all",
            history_site=history_site
        )
    # Keep one authoritative context dictionary. build_accuracy_context()
    # already includes format_accuracy; passing it again as an explicit
    # keyword causes a duplicate-keyword TypeError for Admin, QC, and Supervisor.
    context["role"] = role
    context["format_accuracy"] = format_accuracy

    return render_template(
        "biller_accuracy_monitoring.html",
        **context
    )


# =========================================================
# BILLER DASHBOARD
# =========================================================

@app.route("/biller")
@login_required
@biller_required
def biller_dashboard():

    username = session.get("username", "")

    project_ids = get_biller_project_ids()

    if not project_ids:

        flash(
            "Your account has no assigned active project. Please contact Admin.",
            "warning"
        )

        response_counts = {
            "total": 0,
            "verified": 0,
            "disputed": 0,
            "pending": 0
        }

        accuracy_context = get_biller_accuracy_summary(
            username,
            [],
            request.args.get("period", "monthly"),
            request.args.get("date"),
            normalize_text(request.args.get("project_id")) or "all",
            history_project=normalize_text(request.args.get("history_project_id")) or "all",
            history_period_type=normalize_text(request.args.get("history_period")).lower() or "monthly"
        )

        graph_context = build_dashboard_graph_context(allowed_project_ids=[], username=username, site_filter=session.get("site"))
        return render_template("biller.html", response_counts=response_counts,
                               act_external_accuracy=[], format_accuracy=format_accuracy,
                               **graph_context)

    placeholders = ", ".join(
        ["?"] * len(project_ids)
    )

    with db() as con:

        rows = con.execute(
            f"""
            SELECT
                COUNT(*) AS total,
                SUM(
                    CASE
                        WHEN UPPER(TRIM(COALESCE(verified_error, '')))
                            = 'Y'
                        THEN 1 ELSE 0
                    END
                ) AS verified,
                SUM(
                    CASE
                        WHEN UPPER(TRIM(COALESCE(verified_error, '')))
                            = 'N'
                        THEN 1 ELSE 0
                    END
                ) AS disputed,
                SUM(
                    CASE
                        WHEN verified_error IS NULL
                            OR TRIM(verified_error) = ''
                        THEN 1 ELSE 0
                    END
                ) AS pending
            FROM error_records
            WHERE LOWER(TRIM(username)) = LOWER(TRIM(?))
            AND project_id IN ({placeholders})
            """,
            (username, *project_ids)
        ).fetchone()

    response_counts = {
        "total": int(rows["total"] or 0),
        "verified": int(rows["verified"] or 0),
        "disputed": int(rows["disputed"] or 0),
        "pending": int(rows["pending"] or 0)
    }

    accuracy_context = get_biller_accuracy_summary(
        username,
        project_ids,
        request.args.get("period", "monthly"),
        request.args.get("date"),
        normalize_text(request.args.get("project_id")) or "all",
        history_project=normalize_text(request.args.get("history_project_id")) or "all",
        history_period_type=normalize_text(request.args.get("history_period")).lower() or "monthly"
    )

    graph_context = build_dashboard_graph_context(allowed_project_ids=project_ids, username=username, site_filter=session.get("site"))
    act_external_accuracy = get_act_external_accuracy_summary(project_ids)
    return render_template("biller.html", response_counts=response_counts,
                           act_external_accuracy=act_external_accuracy,
                           format_accuracy=format_accuracy, **graph_context)


# =========================================================
# BILLER INTERNAL ACCURACY
# =========================================================

@app.route("/biller/accuracy")
@login_required
@biller_required
def biller_accuracy():
    return redirect(url_for("biller_internal_accuracy"))


@app.route("/biller/accuracy/internal")
@login_required
@biller_required
def biller_internal_accuracy():

    return redirect(
        url_for(
            "biller_dashboard",
            accuracy_type="INTERNAL",
            period=request.args.get("period", "monthly"),
            date=request.args.get("date", "")
        )
    )


# =========================================================
# BILLER EXTERNAL ACCURACY
# =========================================================

@app.route("/biller/accuracy/external")
@login_required
@biller_required
def biller_external_accuracy():

    return redirect(
        url_for(
            "biller_dashboard",
            accuracy_type="EXTERNAL",
            period=request.args.get("period", "monthly"),
            date=request.args.get("date", "")
        )
    )

# =========================================================
# BILLER ERROR RECORDS
# Own records and assigned projects only.
# =========================================================

@app.route("/biller/errors")
@login_required
@biller_required
def biller_errors():

    username = session.get("username", "")

    project_ids = get_biller_project_ids()
    selected_site = normalize_site_name(session.get("site")) or "all"
    sites = []

    if not project_ids:

        errors = []
        dates = []
        selected_date = ""

    else:

        placeholders = ", ".join(
            ["?"] * len(project_ids)
        )

        with db() as con:

            date_rows = con.execute(
                f"""
                SELECT DISTINCT billed_date
                FROM error_records
                WHERE LOWER(TRIM(username)) = LOWER(TRIM(?))
                AND project_id IN ({placeholders})
                AND billed_date IS NOT NULL
                AND TRIM(billed_date) <> ''
                ORDER BY billed_date DESC
                """,
                (username, *project_ids)
            ).fetchall()

            sites = [row["site"] for row in con.execute(
                "SELECT DISTINCT site FROM project_sites WHERE project_id IN (" + placeholders + ") ORDER BY site",
                tuple(project_ids)
            ).fetchall()]

            dates = [
                row["billed_date"]
                for row in date_rows
            ]

            selected_date = normalize_text(
                request.args.get("date")
            )

            if selected_date and selected_date not in dates:
                selected_date = ""

            # Automatically select the latest available date.
            if not selected_date:
                selected_date = dates[0] if dates else ""

            if selected_date:

                rows = con.execute(
                    f"""
                    SELECT
                        e.record_key,
                        e.billed_date,
                        e.pro,
                        e.project_id,
                        p.project_name,
                        e.week,
                        e.source,
                        e.username,
                        e.auditor,
                        e.audit_type,
                        e.biller_name,
                        e.zb_field,
                        e.error_details,
                        e.verified_error,
                        e.biller_comment,
                        e.qc_explanation,
                        e.qc_name,
                        e.updated_at,
                        e.site
                    FROM error_records e
                    LEFT JOIN projects p
                        ON p.id = e.project_id
                    WHERE LOWER(TRIM(e.username)) = LOWER(TRIM(?))
                    AND e.project_id IN ({placeholders})
                    AND e.billed_date = ?
                    ORDER BY e.source_row DESC
                    """,
                    (
                        username,
                        *project_ids,
                        selected_date
                    )
                ).fetchall()

            else:

                rows = []

        errors = [
            dict(row)
            for row in rows
            if selected_site == "all" or normalize_site_name(row["site"]).casefold() == selected_site.casefold()
        ]

    return render_template(
    "biller_errors.html",
    errors=errors,
    dates=dates,
    selected_date=selected_date,
    selected_site=selected_site,
    sites=sites
    )

# =========================================================
# QC DASHBOARD
# Redirect to QC Error Records.
# =========================================================

@app.route("/qc")
@login_required
@qc_required
def qc_dashboard():

    project_ids = get_user_project_ids()
    projects = []

    if project_ids:
        placeholders = ", ".join(["?"] * len(project_ids))
        with db() as con:
            rows = con.execute(
                f"""
                SELECT id, project_name
                FROM projects
                WHERE active = 1
                  AND id IN ({placeholders})
                ORDER BY project_name
                """,
                tuple(project_ids)
            ).fetchall()
        projects = [dict(row) for row in rows]

    graph_context = build_dashboard_graph_context(allowed_project_ids=project_ids, site_filter=session.get("site"))
    return render_template("qc_dashboard.html", projects=projects, **graph_context)


# =========================================================
# QC ERROR RECORDS
# Only VERIFIED ERROR = N and assigned projects.
# =========================================================

@app.route("/qc/errors")
@login_required
@qc_required
def qc_errors():

    project_ids = get_user_project_ids()
    selected_site = normalize_site_name(session.get("site")) or "all"
    sites = []

    if not project_ids:

        flash(
            "Your QC account has no assigned active project. Please contact Admin.",
            "warning"
        )

        return render_template(
            "errors.html",
            errors=[],
            dates=[],
            selected_date="",
            projects=[],
            selected_site=selected_site,
            sites=[]
        )

    placeholders = ", ".join(
        ["?"] * len(project_ids)
    )

    with db() as con:

        sites = [row["site"] for row in con.execute(
            "SELECT DISTINCT site FROM project_sites WHERE project_id IN (" + placeholders + ") ORDER BY site",
            tuple(project_ids)
        ).fetchall()]

        date_rows = con.execute(
            f"""
            SELECT DISTINCT billed_date
            FROM error_records
            WHERE project_id IN ({placeholders})
            AND UPPER(TRIM(COALESCE(verified_error, '')))
                = 'N'
            AND NULLIF(TRIM(COALESCE(biller_comment, '')), '') IS NOT NULL
            AND NULLIF(TRIM(COALESCE(qc_explanation, '')), '') IS NULL
            AND billed_date IS NOT NULL
            AND TRIM(billed_date) <> ''
            ORDER BY billed_date DESC
            """,
            tuple(project_ids)
        ).fetchall()

        dates = [
            row["billed_date"]
            for row in date_rows
        ]

        selected_date = normalize_text(
            request.args.get("date")
        )

        if selected_date and selected_date not in dates:
            selected_date = ""

        # Automatically select the latest available date
        # when QC first opens the page.
        if not selected_date:
            selected_date = dates[0] if dates else ""

        base_sql = f"""
            SELECT
                e.record_key,
                e.billed_date,
                e.pro,
                e.project_id,
                p.project_name,
                e.week,
                e.source,
                e.username,
                e.auditor,
                e.audit_type,
                e.biller_name,
                e.zb_field,
                e.error_details,
                e.verified_error,
                e.biller_comment,
                e.qc_explanation,
                e.qc_name,
                e.updated_at,
                e.site
            FROM error_records e
            LEFT JOIN projects p
                ON p.id = e.project_id
            WHERE e.project_id IN ({placeholders})
            AND UPPER(TRIM(COALESCE(e.verified_error, '')))
                = 'N'
            AND NULLIF(TRIM(COALESCE(e.biller_comment, '')), '') IS NOT NULL
            AND NULLIF(TRIM(COALESCE(e.qc_explanation, '')), '') IS NULL
        """

        if selected_date:

            rows = con.execute(
                base_sql + """
                AND e.billed_date = ?
                ORDER BY e.source_row DESC
                """,
                (
                    *project_ids,
                    selected_date
                )
            ).fetchall()

        else:

            rows = []

        # Supply only the QC account's assigned active projects to the
        # Workbook Import selector. This is template context only; the
        # existing server-side upload authorization remains unchanged.
        project_rows = con.execute(
            f"""
            SELECT id, project_name
            FROM projects
            WHERE active = 1
              AND id IN ({placeholders})
            ORDER BY project_name
            """,
            tuple(project_ids)
        ).fetchall()

    projects = [dict(row) for row in project_rows]

    errors = [dict(row) for row in rows
              if selected_site == "all" or normalize_site_name(row["site"]).casefold() == selected_site.casefold()]

    return render_template(
        "errors.html",
        errors=errors,
        dates=dates,
        selected_date=selected_date,
        projects=projects,
        page_mode="pending",
        selected_site=selected_site,
        sites=sites
    )


@app.route("/qc/error-details")
@login_required
@qc_required
def qc_error_details():

    project_ids = get_user_project_ids()
    selected_site = normalize_site_name(session.get("site")) or "all"
    sites = []

    if not project_ids:
        return render_template(
            "errors.html",
            errors=[],
            dates=[],
            selected_date="",
            projects=[],
            page_mode="completed",
            selected_site=selected_site,
            sites=[]
        )

    placeholders = ", ".join(["?"] * len(project_ids))

    with db() as con:
        sites = [row["site"] for row in con.execute(
            "SELECT DISTINCT site FROM project_sites WHERE project_id IN (" + placeholders + ") ORDER BY site",
            tuple(project_ids)
        ).fetchall()]
        date_rows = con.execute(
            f"""
            SELECT DISTINCT billed_date
            FROM error_records
            WHERE project_id IN ({placeholders})
              AND NULLIF(TRIM(COALESCE(qc_explanation, '')), '') IS NOT NULL
              AND billed_date IS NOT NULL
              AND TRIM(billed_date) <> ''
            ORDER BY billed_date DESC
            """,
            tuple(project_ids)
        ).fetchall()

        dates = [row["billed_date"] for row in date_rows]
        selected_date = normalize_text(request.args.get("date"))

        if selected_date and selected_date not in dates:
            selected_date = ""
        if not selected_date:
            selected_date = dates[0] if dates else ""

        rows = []
        if selected_date:
            rows = con.execute(
                f"""
                SELECT
                    e.record_key, e.billed_date, e.pro, e.project_id,
                    p.project_name, e.week, e.source, e.username,
                    e.auditor, e.audit_type, e.biller_name, e.zb_field,
                    e.error_details, e.verified_error, e.biller_comment,
                    e.qc_explanation, e.qc_name, e.updated_at, e.site
                FROM error_records e
                LEFT JOIN projects p ON p.id = e.project_id
                WHERE e.project_id IN ({placeholders})
                  AND NULLIF(TRIM(COALESCE(e.qc_explanation, '')), '') IS NOT NULL
                  AND e.billed_date = ?
                ORDER BY e.source_row DESC
                """,
                (*project_ids, selected_date)
            ).fetchall()

    return render_template(
        "errors.html",
        errors=[dict(row) for row in rows if selected_site == "all" or normalize_site_name(row["site"]).casefold() == selected_site.casefold()],
        dates=dates,
        selected_date=selected_date,
        projects=[],
        page_mode="completed",
        selected_site=selected_site,
        sites=sites
    )


# =========================================================
# SUPERVISOR DASHBOARD
# Read-only access to explicitly assigned projects only.
# =========================================================

@app.route("/supervisor")
@login_required
@supervisor_required
def supervisor_dashboard():

    project_ids = get_user_project_ids()

    projects = []
    selected_project = normalize_text(
        request.args.get("project_id")
    ) or "all"

    if project_ids:
        placeholders = ", ".join(["?"] * len(project_ids))

        with db() as con:
            projects = con.execute(
                f"""
                SELECT id, project_name
                FROM projects
                WHERE active = 1
                  AND id IN ({placeholders})
                ORDER BY project_name
                """,
                tuple(project_ids)
            ).fetchall()

        if selected_project != "all":
            try:
                selected_id = int(selected_project)
            except (TypeError, ValueError):
                selected_id = None

            if selected_id not in project_ids:
                selected_project = "all"

        scoped_ids = (
            [int(selected_project)]
            if selected_project != "all"
            else project_ids
        )
    else:
        scoped_ids = []
        selected_project = "all"

    counts = {
        "errors": 0,
        "accuracy": None,
        "billers": 0,
        "qcs": 0
    }

    if scoped_ids:
        placeholders = ", ".join(["?"] * len(scoped_ids))

        with db() as con:
            error_row = con.execute(
                f"""
                SELECT COUNT(*) AS total
                FROM error_records
                WHERE project_id IN ({placeholders})
                """,
                tuple(scoped_ids)
            ).fetchone()

            biller_row = con.execute(
                f"""
                SELECT COUNT(DISTINCT LOWER(TRIM(username))) AS total
                FROM accuracy_records
                WHERE project_id IN ({placeholders})
                  AND NULLIF(TRIM(COALESCE(username, '')), '') IS NOT NULL
                """,
                tuple(scoped_ids)
            ).fetchone()

            qc_row = con.execute(
                f"""
                SELECT COUNT(DISTINCT LOWER(TRIM(qc_name))) AS total
                FROM error_records
                WHERE project_id IN ({placeholders})
                  AND NULLIF(TRIM(COALESCE(qc_name, '')), '') IS NOT NULL
                """,
                tuple(scoped_ids)
            ).fetchone()

        accuracy_context = build_accuracy_context(
            allowed_project_ids=scoped_ids,
            min_record_date="2026-01-01"
        )

        total_audited = sum(
            item["audited"]
            for item in accuracy_context["summary"].values()
        )
        total_accuracy_errors = sum(
            item["errors"]
            for item in accuracy_context["summary"].values()
        )

        counts = {
            "errors": int(error_row["total"] or 0),
            "accuracy": calculate_weighted_accuracy(
                total_audited,
                total_accuracy_errors
            ),
            "billers": int(biller_row["total"] or 0),
            "qcs": int(qc_row["total"] or 0)
        }

    graph_context = build_dashboard_graph_context(allowed_project_ids=project_ids, site_filter=session.get("site"))
    return render_template(
        "supervisor.html", counts=counts, projects=projects,
        selected_project=selected_project, format_accuracy=format_accuracy,
        **graph_context
    )


# =========================================================
# SUPERVISOR ERROR RECORDS
# Read-only; excludes records without an explicit assigned project.
# =========================================================

@app.route("/supervisor/errors")
@login_required
@supervisor_required
def supervisor_errors():

    project_ids = get_user_project_ids()
    records = []
    period_type = normalize_text(request.args.get("period")).lower() or "monthly"
    if period_type not in ("daily", "weekly", "monthly"):
        period_type = "monthly"

    selected_period = normalize_text(request.args.get("date"))
    selected_source = normalize_text(request.args.get("source")) or "all"
    selected_site = normalize_site_name(session.get("site")) or "all"
    periods = []
    sources = []

    if project_ids:
        placeholders = ", ".join(["?"] * len(project_ids))

        with db() as con:
            rows = con.execute(
                f"""
                SELECT
                    e.record_key,
                    e.billed_date,
                    e.week,
                    e.biller_name,
                    e.username,
                    e.pro,
                    e.source,
                    e.auditor,
                    e.audit_type,
                    e.verified_error,
                    e.biller_comment,
                    e.qc_explanation,
                    e.qc_name,
                    p.project_name,
                    e.site
                FROM error_records e
                INNER JOIN projects p
                    ON p.id = e.project_id
                WHERE e.project_id IN ({placeholders})
                ORDER BY
                    CASE
                        WHEN e.billed_date IS NULL OR e.billed_date = ''
                        THEN 1 ELSE 0
                    END,
                    e.billed_date DESC,
                    e.record_key DESC
                """,
                tuple(project_ids)
            ).fetchall()

        all_records = [dict(row) for row in rows]
        site_options = sorted({normalize_site_name(row.get("site")) for row in all_records if normalize_site_name(row.get("site"))}, key=str.casefold)
        if selected_site != "all":
            all_records = [row for row in all_records if normalize_site_name(row.get("site")).casefold() == selected_site.casefold()]
        period_by_key = {}

        for index, record in enumerate(all_records):
            period_key = accuracy_period_key(
                record.get("billed_date"),
                period_type
            )
            if period_key:
                periods.append(period_key)
                period_by_key[index] = period_key

            source_value = normalize_text(record.get("source"))
            if source_value and source_value not in sources:
                sources.append(source_value)

        periods = sorted(set(periods))
        sources = sorted(sources, key=str.casefold)

        if selected_period not in periods:
            selected_period = periods[-1] if periods else ""

        filtered_records = []
        for index, record in enumerate(all_records):
            if period_by_key.get(index) != selected_period:
                continue
            if selected_source != "all" and normalize_text(record.get("source")) != selected_source:
                continue
            filtered_records.append(record)

        records = filtered_records

    return render_template(
        "supervisor_errors.html",
        records=records,
        periods=periods,
        period_type=period_type,
        selected_period=selected_period,
        sources=sources,
        selected_source=selected_source,
        selected_site=selected_site,
        sites=site_options if project_ids else []
    )


# =========================================================
# SUPERVISOR ACCURACY REPORTS / BILLER PERFORMANCE
# =========================================================

def render_supervisor_accuracy_page(page_title, page_description):

    allowed_ids = get_user_project_ids()

    context = build_accuracy_context(
        allowed_project_ids=allowed_ids,
        selected_project=normalize_text(
            request.args.get("project_id")
        ) or "all",
        period_type=normalize_text(
            request.args.get("period")
        ).lower() or "monthly",
        selected_period=normalize_text(
            request.args.get("date")
        ),
        below_from_date=normalize_text(
            request.args.get("below_from")
        ),
        below_to_date=normalize_text(
            request.args.get("below_to")
        ),
        below_category=normalize_text(
            request.args.get("below_category")
        ).lower() or "all",
        below_batch=normalize_text(request.args.get("below_batch")) or "all",
        history_project=normalize_text(request.args.get("history_project_id")) or "all",
        history_period_type=normalize_text(request.args.get("history_period")).lower() or "monthly"
    )

    context["accuracy_endpoint"] = request.endpoint
    context["page_title"] = page_title
    context["page_description"] = page_description
    context["page_tag"] = "SUPERVISOR VIEW"
    context["show_accuracy_summary"] = request.endpoint == "supervisor_accuracy"
    context["show_below_90"] = request.endpoint == "supervisor_biller_performance"
    context["show_improvements"] = False

    return render_template("accuracy.html", **context)


@app.route("/supervisor/accuracy")
@login_required
@supervisor_required
def supervisor_accuracy():

    return render_supervisor_accuracy_page(
        "Accuracy Reports",
        "View accuracy summaries and improvement monitoring for your assigned projects."
    )


@app.route("/supervisor/biller-performance")
@login_required
@supervisor_required
def supervisor_biller_performance():

    return render_supervisor_accuracy_page(
        "Biller Performance",
        "Review Biller accuracy and performance across your assigned projects."
    )


# =========================================================
# SUPERVISOR QC PERFORMANCE
# Read-only summary grouped by project and QC name.
# =========================================================

@app.route("/supervisor/qc-performance")
@login_required
@supervisor_required
def supervisor_qc_performance():

    project_ids = get_user_project_ids()
    rows = []

    if project_ids:
        placeholders = ", ".join(["?"] * len(project_ids))

        with db() as con:
            result = con.execute(
                f"""
                SELECT
                    p.project_name,
                    e.qc_name,
                    COUNT(*) AS total_records,
                    SUM(
                        CASE
                            WHEN UPPER(TRIM(COALESCE(e.verified_error, ''))) = 'Y'
                            THEN 1 ELSE 0
                        END
                    ) AS verified_errors,
                    SUM(
                        CASE
                            WHEN UPPER(TRIM(COALESCE(e.verified_error, ''))) = 'N'
                            THEN 1 ELSE 0
                        END
                    ) AS disputed_errors
                FROM error_records e
                INNER JOIN projects p
                    ON p.id = e.project_id
                WHERE e.project_id IN ({placeholders})
                  AND NULLIF(TRIM(COALESCE(e.qc_name, '')), '') IS NOT NULL
                GROUP BY p.id, p.project_name, LOWER(TRIM(e.qc_name)), e.qc_name
                ORDER BY p.project_name, e.qc_name
                """,
                tuple(project_ids)
            ).fetchall()

        rows = [dict(row) for row in result]

    return render_template(
        "supervisor_qc_performance.html",
        rows=rows
    )


# =========================================================
# SAVE BILLER / QC RESPONSE
# =========================================================

@app.route(
    "/response/<record_key>",
    methods=["POST"]
)
@login_required
def save_response(record_key):

    validate_csrf()

    role = normalize_text(
        session.get("role")
    ).lower()

    username = normalize_text(
        session.get("username")
    )

    user_id = session.get("user_id")

    if role not in ("biller", "qc"):

        abort(403)

    try:

        with db() as con:

            record = con.execute(
                """
                SELECT
                    record_key,
                    username,
                    project_id,
                    verified_error,
                    biller_comment,
                    qc_explanation,
                    qc_name,
                    updated_at,
                    updated_by
                FROM error_records
                WHERE record_key = ?
                """,
                (record_key,)
            ).fetchone()

            if not record:
                abort(404)

            project_id = record["project_id"]

            if project_id is None:
                abort(403)

            project_id = int(project_id)
            response_updated_at = datetime.now().isoformat(
                timespec="seconds"
            )

            response_updated_by = username

            # -------------------------------------------------
            # BILLER PERMISSIONS
            # -------------------------------------------------

            if role == "biller":

                allowed_ids = get_user_project_ids(
                    user_id
                )

                if project_id not in allowed_ids:
                    abort(403)

                if normalize_text(
                    record["username"]
                ).lower() != username.lower():

                    abort(403)

                verified_error = normalize_text(
                    request.form.get("verified_error")
                ).upper()

                biller_comment = (
                    request.form.get("biller_comment")
                    or ""
                ).strip()

                if verified_error not in ("Y", "N"):

                    flash(
                        "Please select Y or N for Verified Error.",
                        "warning"
                    )

                    return redirect(
                        url_for(
                            "biller_errors"
                        )
                    )

                if not biller_comment:
                    flash(
                        "Please add your reason/comment before submitting verification. The status will remain Pending until a reason is provided.",
                        "warning"
                    )
                    return redirect(url_for("biller_errors"))

                cursor = con.execute(
                    """
                    UPDATE error_records
                    SET
                        verified_error = ?,
                        biller_comment = ?,
                        updated_at = ?,
                        updated_by = ?
                    WHERE record_key = ?
                    AND project_id = ?
                    AND LOWER(TRIM(COALESCE(username, ''))) = ?
                    """,
                    (
                        verified_error,
                        biller_comment,
                        response_updated_at,
                        response_updated_by,
                        record_key,
                        project_id,
                        username.lower()
                    )
                )

                if cursor.rowcount != 1:

                    flash(
                        "Unable to update this record. Please refresh the page.",
                        "warning"
                    )

                    return redirect(
                        url_for("biller_errors")
                    )

                latest_record = con.execute(
                    """
                    SELECT
                        qc_explanation,
                        qc_name
                    FROM error_records
                    WHERE record_key = ?
                    AND project_id = ?
                    """,
                    (
                        record_key,
                        project_id
                    )
                ).fetchone()

                if not latest_record:
                    abort(404)

                con.execute(
                    """
                    INSERT INTO biller_responses (
                        record_key,
                        verified_error,
                        biller_comment,
                        qc_explanation,
                        qc_name,
                        updated_by,
                        updated_at
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT (record_key)
                    DO UPDATE SET
                        verified_error = excluded.verified_error,
                        biller_comment = excluded.biller_comment,
                        updated_by = excluded.updated_by,
                        updated_at = excluded.updated_at
                    """,
                    (
                        record_key,
                        verified_error,
                        biller_comment,
                        latest_record["qc_explanation"] or "",
                        latest_record["qc_name"] or "",
                        response_updated_by,
                        response_updated_at
                    )
                )

                action = "BILLER RESPONSE"

                details = (
                    f"{username} updated record "
                    f"{record_key}; Verified Error={verified_error}"
                )

            # -------------------------------------------------
            # QC PERMISSIONS
            # -------------------------------------------------

            elif role == "qc":

                allowed_ids = get_user_project_ids(user_id)

                if project_id not in allowed_ids:
                    abort(403)

                qc_name = normalize_text(
                    session.get("display_name")
                ) or username

                qc_edit_mode = normalize_text(
                    request.form.get("qc_edit_mode")
                ) == "1"

                qc_explanation = (
                    request.form.get("qc_explanation")
                    or ""
                ).strip()

                if not qc_explanation:
                    flash("QC Explanation is required.", "warning")
                    if qc_edit_mode:
                        return redirect(url_for(
                            "qc_error_details",
                            date=normalize_text(request.form.get("return_date"))
                        ))
                    return redirect(url_for("qc_errors"))

                if qc_edit_mode:
                    # Completed Error Details: QC may update only the
                    # Verified Error decision and QC Explanation.
                    if not normalize_text(record["qc_explanation"]):
                        abort(403)

                    verified_error = normalize_text(
                        request.form.get("verified_error")
                    ).upper()

                    if verified_error not in ("Y", "N"):
                        flash(
                            "Please select Y or N for Verified Error.",
                            "warning"
                        )
                        return redirect(url_for(
                            "qc_error_details",
                            date=normalize_text(request.form.get("return_date"))
                        ))

                    previous_verified_error = normalize_text(
                        record["verified_error"]
                    ).upper()

                    cursor = con.execute(
                        """
                        UPDATE error_records
                        SET
                            verified_error = ?,
                            qc_explanation = ?,
                            qc_name = ?,
                            updated_at = ?,
                            updated_by = ?
                        WHERE record_key = ?
                          AND project_id = ?
                          AND NULLIF(TRIM(COALESCE(qc_explanation, '')), '') IS NOT NULL
                        """,
                        (
                            verified_error,
                            qc_explanation,
                            qc_name,
                            response_updated_at,
                            response_updated_by,
                            record_key,
                            project_id
                        )
                    )

                    if cursor.rowcount != 1:
                        flash(
                            "Unable to update this completed record. Please refresh the page.",
                            "warning"
                        )
                        return redirect(url_for(
                            "qc_error_details",
                            date=normalize_text(request.form.get("return_date"))
                        ))

                    latest_record = con.execute(
                        """
                        SELECT verified_error, biller_comment
                        FROM error_records
                        WHERE record_key = ? AND project_id = ?
                        """,
                        (record_key, project_id)
                    ).fetchone()

                    if not latest_record:
                        abort(404)

                    con.execute(
                        """
                        INSERT INTO biller_responses (
                            record_key, verified_error, biller_comment,
                            qc_explanation, qc_name, updated_by, updated_at
                        )
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT (record_key)
                        DO UPDATE SET
                            verified_error = excluded.verified_error,
                            qc_explanation = excluded.qc_explanation,
                            qc_name = excluded.qc_name,
                            updated_by = excluded.updated_by,
                            updated_at = excluded.updated_at
                        """,
                        (
                            record_key,
                            latest_record["verified_error"],
                            latest_record["biller_comment"] or "",
                            qc_explanation,
                            qc_name,
                            response_updated_by,
                            response_updated_at
                        )
                    )

                    action = "QC RESPONSE EDIT"
                    details = (
                        f"{qc_name} edited completed record {record_key}; "
                        f"Verified Error: {previous_verified_error or '—'} "
                        f"→ {verified_error}; QC Explanation updated"
                    )

                else:
                    # Initial QC response remains restricted to records
                    # awaiting QC review (Verified Error = N).
                    if normalize_text(record["verified_error"]).upper() != "N":
                        abort(403)

                    verified_error = normalize_text(
                        request.form.get("verified_error")
                    ).upper()

                    if verified_error not in ("Y", "N"):
                        flash(
                            "Please select Y or N for Verified Error.",
                            "warning"
                        )
                        return redirect(url_for("qc_errors"))

                    cursor = con.execute(
                        """
                        UPDATE error_records
                        SET
                            verified_error = ?,
                            qc_explanation = ?,
                            qc_name = ?,
                            updated_at = ?,
                            updated_by = ?
                        WHERE record_key = ?
                          AND project_id = ?
                          AND UPPER(TRIM(COALESCE(verified_error, ''))) = 'N'
                        """,
                        (
                            verified_error,
                            qc_explanation,
                            qc_name,
                            response_updated_at,
                            response_updated_by,
                            record_key,
                            project_id
                        )
                    )

                    if cursor.rowcount != 1:
                        flash(
                            "This record has already been updated. Please refresh the page.",
                            "warning"
                        )
                        return redirect(url_for("qc_errors"))

                    latest_record = con.execute(
                        """
                        SELECT verified_error, biller_comment
                        FROM error_records
                        WHERE record_key = ? AND project_id = ?
                        """,
                        (record_key, project_id)
                    ).fetchone()

                    if not latest_record:
                        abort(404)

                    con.execute(
                        """
                        INSERT INTO biller_responses (
                            record_key, verified_error, biller_comment,
                            qc_explanation, qc_name, updated_by, updated_at
                        )
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        ON CONFLICT (record_key)
                        DO UPDATE SET
                            verified_error = excluded.verified_error,
                            qc_explanation = excluded.qc_explanation,
                            qc_name = excluded.qc_name,
                            updated_by = excluded.updated_by,
                            updated_at = excluded.updated_at
                        """,
                        (
                            record_key,
                            latest_record["verified_error"],
                            latest_record["biller_comment"] or "",
                            qc_explanation,
                            qc_name,
                            response_updated_by,
                            response_updated_at
                        )
                    )

                    action = "QC RESPONSE"
                    details = (
                        f"{qc_name} submitted QC explanation "
                        f"for record {record_key}"
                    )

            # -------------------------------------------------
            # ACTIVITY LOG
            # -------------------------------------------------

            con.execute(
                """
                INSERT INTO activity_logs (
                    username,
                    action,
                    details,
                    created_at
                )
                VALUES (?, ?, ?, ?)
                """,
                (
                    username,
                    action,
                    details,
                    datetime.now().isoformat(
                        timespec="seconds"
                    )
                )
            )

        flash(
            "Response saved successfully.",
            "success"
        )

    except HTTPException:
        raise

    except Exception:

        app.logger.exception(
            "Unable to save response"
        )

        flash(
            "Unable to save your response. Please try again.",
            "danger"
        )

    if role == "qc":

        if normalize_text(request.form.get("qc_edit_mode")) == "1":
            return redirect(
                url_for(
                    "qc_error_details",
                    date=normalize_text(request.form.get("return_date"))
                )
            )

        return redirect(
            url_for("qc_errors")
        )

    return redirect(
        url_for("biller_errors")
    )


# =========================================================
# EXPORT BILLER / QC RESPONSES
# ADMIN ONLY
# =========================================================

@app.route("/admin/export-responses")
@login_required
@admin_required
def export_responses():

    output = io.StringIO()

    writer = csv.writer(output)

    writer.writerow([
        "PROJECT",
        "SITE",
        "BILLED DATE",
        "WEEK",
        "BILLER NAME",
        "USERNAME",
        "PRO",
        "VERIFIED ERROR",
        "BILLER COMMENT",
        "QC NAME",
        "QC EXPLANATION",
        "UPDATED AT"
    ])

    with db() as con:

        rows = con.execute(
            """
            SELECT
                p.project_name,
                e.site,
                e.billed_date,
                e.week,
                e.biller_name,
                e.username,
                e.pro,
                e.verified_error,
                e.biller_comment,
                e.qc_name,
                e.qc_explanation,
                e.updated_at
            FROM error_records e
            LEFT JOIN projects p
                ON p.id = e.project_id
            ORDER BY
                e.billed_date DESC,
                e.source_row DESC
            """
        ).fetchall()

    for row in rows:

        writer.writerow([
            row["project_name"] or "Unassigned",
            row["site"] or "",
            row["billed_date"] or "",
            row["week"] or "",
            row["biller_name"] or "",
            row["username"] or "",
            row["pro"] or "",
            row["verified_error"] or "",
            row["biller_comment"] or "",
            row["qc_name"] or "",
            row["qc_explanation"] or "",
            row["updated_at"] or ""
        ])

    response = Response(
        output.getvalue(),
        mimetype="text/csv"
    )

    response.headers[
        "Content-Disposition"
    ] = (
        'attachment; filename="biller_qc_responses.csv"'
    )

    return response


# =========================================================
# ADMIN ACTIVITY LOGS
# =========================================================

def import_history_query(con, username=None):
    """Read import history across compatible legacy/current table schemas.

    Supabase installations may have only a subset of the optional history
    metadata columns. Select existing columns and provide safe aliases for
    fields the shared template expects; never alter or recreate the table.
    """
    columns = table_columns(con, "import_history")

    def field(column, alias=None, fallback="NULL"):
        alias = alias or column
        if column in columns:
            return f'"{column}" AS "{alias}"'
        return f'{fallback} AS "{alias}"'

    if "uploaded_by" in columns and "imported_by" in columns:
        uploader = (
            "COALESCE("
            "NULLIF(TRIM(COALESCE(uploaded_by, '')), ''), "
            "NULLIF(TRIM(COALESCE(imported_by, '')), '')"
            ")"
        )
    elif "uploaded_by" in columns:
        uploader = "COALESCE(uploaded_by, '')"
    elif "imported_by" in columns:
        uploader = "COALESCE(imported_by, '')"
    else:
        uploader = "''"

    selected = [
        field("id"),
        field("filename"),
        f'{uploader} AS "uploaded_by"',
        field("records_imported", fallback="0"),
        field("imported_at"),
        field("sheet_name"),
        field("months_covered"),
        field("replacement_note")
    ]

    order_column = (
        "id" if "id" in columns
        else "imported_at" if "imported_at" in columns
        else None
    )
    order_sql = f'"{order_column}" DESC' if order_column else "1"

    sql = (
        "SELECT " + ", ".join(selected) +
        " FROM import_history"
    )
    params = ()

    if username is not None:
        sql += f" WHERE LOWER(TRIM(COALESCE({uploader}, ''))) = LOWER(?)"
        params = (normalize_text(username),)

    sql += f" ORDER BY {order_sql} LIMIT 500"
    return con.execute(sql, params).fetchall()


@app.route("/admin/import-history")
@login_required
@admin_required
def admin_import_history():
    with db() as con:
        rows = import_history_query(con)
    return render_template(
        "import_history.html",
        history=[dict(row) for row in rows],
        scope="All system imports"
    )


@app.route("/qc/import-history")
@login_required
@qc_required
def qc_import_history():
    username = normalize_text(session.get("username"))
    with db() as con:
        rows = import_history_query(con, username=username)
    return render_template(
        "import_history.html",
        history=[dict(row) for row in rows],
        scope="Your QC imports"
    )


@app.route("/admin/logs")
@login_required
@admin_required
def admin_logs():

    with db() as con:

        rows = con.execute(
            """
            SELECT
                id,
                username,
                action,
                details,
                created_at
            FROM activity_logs
            ORDER BY id DESC
            LIMIT 500
            """
        ).fetchall()

    return render_template(
        "logs.html",
        rows=rows
    )


# =========================================================
# ERROR HANDLERS
# =========================================================

@app.errorhandler(400)
def bad_request(error):

    return render_template(
        "base.html",
        error_message="Bad request."
    ), 400


@app.errorhandler(403)
def forbidden(error):

    return render_template(
        "base.html",
        error_message="You do not have permission to access this page."
    ), 403


@app.errorhandler(404)
def not_found(error):

    return render_template(
        "base.html",
        error_message="The requested page or record was not found."
    ), 404


@app.errorhandler(500)
def internal_server_error(error):

    app.logger.exception(
        "Internal server error"
    )

    return render_template(
        "base.html",
        error_message="An unexpected server error occurred."
    ), 500


# =========================================================
# PRODUCTION ROLE CONSTRAINT MIGRATION
# Runs automatically when the web app starts on Render.
# =========================================================

def ensure_project_site_schema():
    """Apply additive Site migrations safely on existing production databases."""
    with db() as con:
        if is_postgres():
            con.execute("SELECT pg_advisory_xact_lock(746283)")
            con.execute("ALTER TABLE projects ADD COLUMN IF NOT EXISTS site TEXT")
            con.execute("ALTER TABLE users ADD COLUMN IF NOT EXISTS site TEXT")
            con.execute("ALTER TABLE error_records ADD COLUMN IF NOT EXISTS site TEXT")
            con.execute("ALTER TABLE accuracy_records ADD COLUMN IF NOT EXISTS site TEXT")
        else:
            add_column_if_missing(con, "projects", "site", "TEXT")
            add_column_if_missing(con, "users", "site", "TEXT")
            add_column_if_missing(con, "error_records", "site", "TEXT")
            add_column_if_missing(con, "accuracy_records", "site", "TEXT")


        con.execute("""
            CREATE TABLE IF NOT EXISTS project_sites (
                project_id INTEGER NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
                site TEXT NOT NULL,
                PRIMARY KEY (project_id, site)
            )
        """)

        # Backfill only when the assigned projects identify exactly one Site.
        # Accounts whose projects contain both Sites remain unset for Admin to choose.
        con.execute("""
            UPDATE users
            SET site = (
                SELECT MIN(ps.site)
                FROM user_projects up
                INNER JOIN project_sites ps ON ps.project_id = up.project_id
                WHERE up.user_id = users.id
            )
            WHERE LOWER(COALESCE(role, '')) <> 'admin'
              AND (site IS NULL OR TRIM(site) = '')
              AND (
                  SELECT COUNT(DISTINCT ps.site)
                  FROM user_projects up
                  INNER JOIN project_sites ps ON ps.project_id = up.project_id
                  WHERE up.user_id = users.id
              ) = 1
        """)


def ensure_supervisor_role_constraint():

    if not is_postgres():
        return

    with db() as con:

        # Serialize startup migrations across Gunicorn workers.
        con.execute("""
            SELECT pg_advisory_xact_lock(746282)
        """)

        current_constraint = con.execute("""
            SELECT pg_get_constraintdef(c.oid) AS definition
            FROM pg_constraint c
            INNER JOIN pg_class t
                ON t.oid = c.conrelid
            INNER JOIN pg_namespace n
                ON n.oid = t.relnamespace
            WHERE n.nspname = 'public'
            AND t.relname = 'users'
            AND c.conname = 'users_role_check'
            AND c.contype = 'c'
        """).fetchone()

        definition = (
            current_constraint["definition"].lower()
            if current_constraint
            else ""
        )

        if "supervisor" not in definition:

            con.execute("""
                ALTER TABLE users
                DROP CONSTRAINT IF EXISTS users_role_check
            """)

            con.execute("""
                ALTER TABLE users
                ADD CONSTRAINT users_role_check
                CHECK (
                    LOWER(role) IN (
                        'admin',
                        'qc',
                        'biller',
                        'supervisor'
                    )
                )
            """)

            app.logger.info(
                "Updated users_role_check to allow Supervisor role."
            )


# Apply additive, idempotent migrations automatically on Render.
# Existing imported records, responses, and assignments remain untouched.
if DATABASE_URL:
    ensure_project_site_schema()
    ensure_supervisor_role_constraint()


# =========================================================
# MANUAL DATABASE INITIALIZATION COMMAND
# =========================================================

@app.cli.command("init-db")
def initialize_database_command():

    init_db()

    print(
        "Database initialization completed successfully."
    )

# =========================================================
# LOCAL DEVELOPMENT
# Render uses the Procfile / Gunicorn command.
# =========================================================

if __name__ == "__main__":

    app.run(
        host="127.0.0.1",
        port=int(
            os.environ.get("PORT", 5001)
        ),
        debug=False
    )
