from flask import Flask, Response, abort, flash, redirect, render_template_string, request, session, url_for
from werkzeug.utils import secure_filename
import csv
from datetime import date
import fcntl
import io
import json
import os
import re
import sqlite3
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

app = Flask(__name__)
DB_PATH = os.environ.get("DATABASE_PATH", "/data/inventory.db")

def load_secret_key():
    configured_key = os.environ.get("SECRET_KEY")
    if configured_key:
        return configured_key
    data_dir = os.path.dirname(DB_PATH)
    os.makedirs(data_dir, exist_ok=True)
    key_path = os.path.join(data_dir, "flask_secret_key")
    lock_path = os.path.join(data_dir, ".flask_secret_key.lock")
    with open(lock_path, "a+b") as lock_file:
        fcntl.flock(lock_file, fcntl.LOCK_EX)
        try:
            with open(key_path, "rb") as key_file:
                key = key_file.read()
                if key:
                    return key
        except FileNotFoundError:
            pass
        key = os.urandom(32)
        fd = os.open(key_path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "wb") as key_file:
            key_file.write(key)
            key_file.flush()
            os.fsync(key_file.fileno())
        return key

app.secret_key = load_secret_key()
LWL_COLUMNS = [
    ("place", "Ort Str. Etage"),
    ("dv_kvz", "DV / KVZ"),
    ("from_point", "Von Wo DV / KVZ / Geb. Vert."),
    ("patchfield_from", "Patchfeld / Kassette"),
    ("fiber_port", "Faser / Port"),
    ("to_point", "Nach Wo DV / KVZ"),
    ("patchfield_to", "Patchfeld / Kassette 2"),
    ("fiber_to", "Faser"),
    ("completed", "E"),
    ("comment", "Bemerkung"),
]

FIELDS = [
    ("ap_model", "AP Modell"),
    ("serial_number", "Seriennummer"),
    ("mac_address", "MAC Adresse"),
    ("distribution", "Datenverteiler"),
    ("outlet_port", "Datendose / Port"),
    ("switch_name", "Switch"),
    ("switch_port", "Switch Port"),
    ("room", "Raum"),
]

def db():
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    conn.execute("""CREATE TABLE IF NOT EXISTS access_points (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        ap_model TEXT NOT NULL DEFAULT '', serial_number TEXT NOT NULL DEFAULT '',
        mac_address TEXT NOT NULL DEFAULT '', distribution TEXT NOT NULL DEFAULT '',
        outlet_port TEXT NOT NULL DEFAULT '', switch_name TEXT NOT NULL DEFAULT '',
        switch_port TEXT NOT NULL DEFAULT '', room TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)""")
    conn.execute("""CREATE TABLE IF NOT EXISTS sites (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        street TEXT NOT NULL,
        house_number TEXT NOT NULL,
        inventory_number TEXT NOT NULL DEFAULT '',
        default_ap_model TEXT NOT NULL DEFAULT '',
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
    )""")
    site_columns = {row["name"] for row in conn.execute("PRAGMA table_info(sites)")}
    if "inventory_number" not in site_columns:
        conn.execute("ALTER TABLE sites ADD COLUMN inventory_number TEXT NOT NULL DEFAULT ''")
    if "default_ap_model" not in site_columns:
        conn.execute("ALTER TABLE sites ADD COLUMN default_ap_model TEXT NOT NULL DEFAULT ''")
    columns = {row["name"] for row in conn.execute("PRAGMA table_info(access_points)")}
    if "site_id" not in columns:
        conn.execute("ALTER TABLE access_points ADD COLUMN site_id INTEGER REFERENCES sites(id)")
        legacy_table = conn.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='site_settings'").fetchone()
        old_site = conn.execute("SELECT street, house_number FROM site_settings WHERE id=1").fetchone() if legacy_table else None
        old_count = conn.execute("SELECT COUNT(*) FROM access_points").fetchone()[0]
        if old_site or old_count:
            street = old_site["street"] if old_site else ""
            house_number = old_site["house_number"] if old_site else ""
            cursor = conn.execute("INSERT INTO sites (street, house_number) VALUES (?, ?)", (street, house_number))
            conn.execute("UPDATE access_points SET site_id=? WHERE site_id IS NULL", (cursor.lastrowid,))
    columns = {row["name"] for row in conn.execute("PRAGMA table_info(access_points)")}
    if "doc_type_id" not in columns:
        conn.execute("ALTER TABLE access_points ADD COLUMN doc_type_id INTEGER")
    if "custom_data" not in columns:
        conn.execute("ALTER TABLE access_points ADD COLUMN custom_data TEXT NOT NULL DEFAULT '{}'")
    conn.execute("CREATE TABLE IF NOT EXISTS documentation_types (id INTEGER PRIMARY KEY AUTOINCREMENT, name TEXT NOT NULL UNIQUE, workflow_kind TEXT NOT NULL DEFAULT '', created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)")
    type_columns = {row["name"] for row in conn.execute("PRAGMA table_info(documentation_types)")}
    if "workflow_kind" not in type_columns:
        conn.execute("ALTER TABLE documentation_types ADD COLUMN workflow_kind TEXT NOT NULL DEFAULT ''")
    conn.execute("CREATE TABLE IF NOT EXISTS documentation_fields (id INTEGER PRIMARY KEY AUTOINCREMENT, type_id INTEGER NOT NULL REFERENCES documentation_types(id) ON DELETE CASCADE, field_key TEXT NOT NULL, label TEXT NOT NULL, required INTEGER NOT NULL DEFAULT 0, enabled INTEGER NOT NULL DEFAULT 1, position INTEGER NOT NULL DEFAULT 0, is_custom INTEGER NOT NULL DEFAULT 0, remember_values INTEGER NOT NULL DEFAULT 0, input_type TEXT NOT NULL DEFAULT 'text', UNIQUE(type_id, field_key))")
    conn.execute("CREATE TABLE IF NOT EXISTS app_migrations (name TEXT PRIMARY KEY)")
    conn.execute("INSERT OR IGNORE INTO documentation_types (name) VALUES ('Access Point')")
    ap_type_id = conn.execute("SELECT id FROM documentation_types WHERE name='Access Point'").fetchone()[0]
    if not conn.execute("SELECT 1 FROM app_migrations WHERE name='access_point_fields_seeded'").fetchone():
        for position, (field_key, label) in enumerate(FIELDS):
            conn.execute("INSERT OR IGNORE INTO documentation_fields (type_id,field_key,label,required,enabled,position,is_custom) VALUES (?,?,?,?,?,?,0)", (ap_type_id,field_key,label,1 if field_key=='ap_model' else 0,1,position))
        conn.execute("INSERT INTO app_migrations (name) VALUES ('access_point_fields_seeded')")
    field_columns = {row["name"] for row in conn.execute("PRAGMA table_info(documentation_fields)")}
    if "remember_values" not in field_columns:
        conn.execute("ALTER TABLE documentation_fields ADD COLUMN remember_values INTEGER NOT NULL DEFAULT 0")
    field_columns = {row["name"] for row in conn.execute("PRAGMA table_info(documentation_fields)")}
    if "input_type" not in field_columns:
        conn.execute("ALTER TABLE documentation_fields ADD COLUMN input_type TEXT NOT NULL DEFAULT 'text'")
    conn.execute("CREATE TABLE IF NOT EXISTS site_field_defaults (site_id INTEGER NOT NULL, type_id INTEGER NOT NULL, field_key TEXT NOT NULL, value TEXT NOT NULL, updated_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP, PRIMARY KEY(site_id,type_id,field_key))")
    conn.execute("""CREATE TABLE IF NOT EXISTS lwl_jobs (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        start_date TEXT NOT NULL,
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS lwl_connections (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        job_id INTEGER NOT NULL,
        place TEXT NOT NULL DEFAULT '',
        dv_kvz TEXT NOT NULL DEFAULT '',
        from_point TEXT NOT NULL DEFAULT '',
        patchfield_from TEXT NOT NULL DEFAULT '',
        fiber_port TEXT NOT NULL DEFAULT '',
        to_point TEXT NOT NULL DEFAULT '',
        patchfield_to TEXT NOT NULL DEFAULT '',
        fiber_to TEXT NOT NULL DEFAULT '',
        completed INTEGER NOT NULL DEFAULT 0,
        comment TEXT NOT NULL DEFAULT '',
        custom_data TEXT NOT NULL DEFAULT '{}'
    )""")
    lwl_connection_columns = {row["name"] for row in conn.execute("PRAGMA table_info(lwl_connections)")}
    if "custom_data" not in lwl_connection_columns:
        conn.execute("ALTER TABLE lwl_connections ADD COLUMN custom_data TEXT NOT NULL DEFAULT '{}'")
    conn.execute("CREATE INDEX IF NOT EXISTS idx_lwl_connections_job ON lwl_connections(job_id,id)")
    conn.execute("""CREATE TABLE IF NOT EXISTS lwl_fields (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        field_key TEXT NOT NULL UNIQUE,
        label TEXT NOT NULL,
        required INTEGER NOT NULL DEFAULT 0,
        enabled INTEGER NOT NULL DEFAULT 1,
        position INTEGER NOT NULL DEFAULT 0,
        is_custom INTEGER NOT NULL DEFAULT 0,
        input_type TEXT NOT NULL DEFAULT 'text'
    )""")
    lwl_field_columns = {row["name"] for row in conn.execute("PRAGMA table_info(lwl_fields)")}
    if "remember_values" not in lwl_field_columns:
        conn.execute("ALTER TABLE lwl_fields ADD COLUMN remember_values INTEGER NOT NULL DEFAULT 0")
    lwl_field_columns = {row["name"] for row in conn.execute("PRAGMA table_info(lwl_fields)")}
    if "input_type" not in lwl_field_columns:
        conn.execute("ALTER TABLE lwl_fields ADD COLUMN input_type TEXT NOT NULL DEFAULT 'text'")
    if not conn.execute("SELECT 1 FROM app_migrations WHERE name='lwl_fields_seeded'").fetchone():
        for position, (field_key, label) in enumerate(LWL_COLUMNS):
            conn.execute(
                "INSERT OR IGNORE INTO lwl_fields (field_key,label,required,enabled,position,is_custom) VALUES (?,?,?,1,?,0)",
                (field_key,label,1 if field_key=="place" else 0,position),
            )
        conn.execute("INSERT INTO app_migrations (name) VALUES ('lwl_fields_seeded')")
    if not conn.execute("SELECT 1 FROM app_migrations WHERE name='lwl_completed_is_checkbox'").fetchone():
        conn.execute("UPDATE lwl_fields SET input_type='checkbox',remember_values=0 WHERE field_key='completed'")
        conn.execute("INSERT INTO app_migrations (name) VALUES ('lwl_completed_is_checkbox')")
    if not conn.execute("SELECT 1 FROM app_migrations WHERE name='ap_model_uses_managed_dropdown'").fetchone():
        conn.execute("UPDATE documentation_fields SET remember_values=1 WHERE type_id=? AND field_key='ap_model'", (ap_type_id,))
        conn.execute("INSERT INTO app_migrations (name) VALUES ('ap_model_uses_managed_dropdown')")
    if not conn.execute("SELECT 1 FROM app_migrations WHERE name='old_device_return_template_seeded'").fetchone():
        return_type = conn.execute(
            "SELECT id FROM documentation_types WHERE workflow_kind='old_device_return' OR name='Altgeräte-Rücknahme'"
        ).fetchone()
        if return_type:
            return_type_id = return_type["id"]
            conn.execute(
                "UPDATE documentation_types SET workflow_kind='old_device_return' WHERE id=?",
                (return_type_id,),
            )
        else:
            cursor = conn.execute(
                "INSERT INTO documentation_types (name,workflow_kind) VALUES (?,?)",
                ("Altgeräte-Rücknahme", "old_device_return"),
            )
            return_type_id = cursor.lastrowid
        for field_key, label in (
            ("custom_device_type_model", "Gerätetyp/Modell"),
            ("custom_serial_number", "Seriennummer"),
        ):
            existing_field = conn.execute(
                "SELECT id FROM documentation_fields WHERE type_id=? AND lower(label)=lower(?)",
                (return_type_id, label),
            ).fetchone()
            if existing_field:
                conn.execute(
                    "UPDATE documentation_fields SET required=1,enabled=1 WHERE id=?",
                    (existing_field["id"],),
                )
            else:
                candidate_key = field_key
                suffix = 2
                while conn.execute(
                    "SELECT 1 FROM documentation_fields WHERE type_id=? AND field_key=?",
                    (return_type_id,candidate_key),
                ).fetchone():
                    candidate_key = field_key + "_" + str(suffix)
                    suffix += 1
                position = conn.execute(
                    "SELECT COALESCE(MAX(position),-1)+1 FROM documentation_fields WHERE type_id=?",
                    (return_type_id,),
                ).fetchone()[0]
                conn.execute(
                    "INSERT INTO documentation_fields (type_id,field_key,label,required,enabled,position,is_custom,remember_values) VALUES (?,?,?,?,1,?,1,0)",
                    (return_type_id,candidate_key,label,1,position),
                )
        conn.execute(
            "INSERT INTO app_migrations (name) VALUES ('old_device_return_template_seeded')"
        )
    if not conn.execute("SELECT 1 FROM app_migrations WHERE name='old_device_model_global_dropdown'").fetchone():
        return_type = conn.execute(
            "SELECT id FROM documentation_types WHERE workflow_kind='old_device_return'"
        ).fetchone()
        if return_type:
            conn.execute(
                "UPDATE documentation_fields SET remember_values=1 "
                "WHERE type_id=? AND lower(label)=lower(?) AND enabled=1",
                (return_type["id"], "Gerätetyp/Modell"),
            )
        conn.execute(
            "INSERT INTO app_migrations (name) VALUES ('old_device_model_global_dropdown')"
        )
    conn.execute("""CREATE TABLE IF NOT EXISTS network_documentation_types (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        name TEXT NOT NULL UNIQUE,
        kind TEXT NOT NULL DEFAULT 'custom',
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS network_documentation_fields (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        type_id INTEGER NOT NULL REFERENCES network_documentation_types(id) ON DELETE CASCADE,
        field_key TEXT NOT NULL,
        label TEXT NOT NULL,
        required INTEGER NOT NULL DEFAULT 0,
        enabled INTEGER NOT NULL DEFAULT 1,
        position INTEGER NOT NULL DEFAULT 0,
        input_type TEXT NOT NULL DEFAULT 'text',
        UNIQUE(type_id, field_key)
    )""")
    conn.execute("""CREATE TABLE IF NOT EXISTS network_documentation_records (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        type_id INTEGER NOT NULL REFERENCES network_documentation_types(id) ON DELETE CASCADE,
        data TEXT NOT NULL DEFAULT '{}',
        created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP
    )""")
    conn.execute(
        "INSERT OR IGNORE INTO network_documentation_types (name,kind) VALUES (?,?)",
        ("LWL-Dokumentation", "lwl"),
    )
    conn.execute("UPDATE access_points SET doc_type_id=? WHERE doc_type_id IS NULL", (ap_type_id,))
    conn.commit()
    return conn


def get_lwl_fields(conn, enabled_only=False):
    where = "WHERE enabled=1" if enabled_only else ""
    return [
        dict(row)
        for row in conn.execute(
            "SELECT * FROM lwl_fields " + where + " ORDER BY position,id"
        ).fetchall()
    ]


def get_lwl_field_suggestions(conn, fields):
    keys = {field["field_key"] for field in fields if field["remember_values"] and field["input_type"] != "checkbox" and field["field_key"] != "completed"}
    values = {key: set() for key in keys}
    if not keys:
        return {}
    rows = conn.execute("SELECT * FROM lwl_connections").fetchall()
    for row in rows:
        record = lwl_record_dict(row)
        for key in keys:
            value = record.get(key)
            if value and str(value).strip():
                values[key].add(str(value).strip())
    return {key: sorted(options, key=str.casefold) for key, options in values.items()}


def lwl_record_dict(row):
    record = dict(row)
    try:
        extra = json.loads(record.get("custom_data") or "{}")
    except (TypeError, ValueError):
        extra = {}
    if isinstance(extra, dict):
        record.update(extra)
    return record


def get_types(conn):
    return conn.execute("SELECT * FROM documentation_types ORDER BY id").fetchall()


def get_site_documentation_counts(conn, site_id):
    if not site_id:
        return []
    return conn.execute(
        "SELECT types.id, types.name, COUNT(records.id) AS total "
        "FROM documentation_types AS types "
        "JOIN access_points AS records "
        "ON records.doc_type_id=types.id AND records.site_id=? "
        "GROUP BY types.id, types.name ORDER BY types.id",
        (site_id,),
    ).fetchall()


def get_fields(conn, type_id):
    rows = conn.execute("SELECT field_key,label,required,is_custom FROM documentation_fields WHERE type_id=? AND enabled=1 ORDER BY position,id", (type_id,)).fetchall()
    return [(row["field_key"], row["label"]) for row in rows], {row["field_key"] for row in rows if row["required"]}, {row["field_key"] for row in rows if row["is_custom"]}


def get_checkbox_fields(conn, type_id):
    return {row["field_key"] for row in conn.execute(
        "SELECT field_key FROM documentation_fields WHERE type_id=? AND enabled=1 AND input_type='checkbox'",
        (type_id,),
    )}


def followup_field_role(field_key, label):
    normalized_key = re.sub(r"[^a-z0-9]", "", field_key.casefold())
    normalized_label = re.sub(r"[^a-z0-9]", "", label.casefold())
    normalized = normalized_key + normalized_label
    if re.search(r"rqnummer|rqnumber|hostname|hostnamen", normalized):
        return "rq_number"
    if re.search(r"vnummer|vnumber|benutzerkennung", normalized):
        return "v_number"
    if normalized_key in {"room", "customraum", "customroom"} or normalized_label in {"raum", "raumnummer", "room", "roomnumber"}:
        return "room"
    return None


def is_old_device_return_template(doc_type, fields):
    if not doc_type or doc_type["workflow_kind"] != "old_device_return":
        return False
    normalized_labels = {
        re.sub(r"[\W_]+", "", label.casefold())
        for _, label in fields
    }
    return {"gerätetypmodell", "seriennummer"}.issubset(normalized_labels)


def get_remember_fields(conn, type_id):
    return {row["field_key"] for row in conn.execute("SELECT field_key FROM documentation_fields WHERE type_id=? AND enabled=1 AND remember_values=1 AND input_type<>'checkbox'", (type_id,))}

def get_site_field_defaults(conn, site_id, type_id, remember_keys, current_type=None, current_site=None):
    defaults = {}
    if site_id:
        rows = conn.execute("SELECT field_key,value FROM site_field_defaults WHERE site_id=? AND type_id=?", (site_id,type_id)).fetchall()
        defaults = {row["field_key"]: row["value"] for row in rows if row["field_key"] in remember_keys}
    if current_type and current_type["name"] == "Access Point" and current_site and "ap_model" in remember_keys:
        defaults.setdefault("ap_model", current_site["default_ap_model"] or "")
    return defaults

def get_field_suggestions(conn, type_id, keys):
    values = {key: set() for key in keys}
    if not keys:
        return {}
    rows = conn.execute("SELECT * FROM access_points WHERE doc_type_id=?", (type_id,)).fetchall()
    if "ap_model" in keys:
        ap_type = conn.execute("SELECT name FROM documentation_types WHERE id=?", (type_id,)).fetchone()
        if ap_type and ap_type["name"] == "Access Point":
            for site in conn.execute("SELECT default_ap_model FROM sites WHERE TRIM(default_ap_model)<>''"):
                values["ap_model"].add(site["default_ap_model"].strip())
    base_keys = {key for key, _ in FIELDS}
    for row in rows:
        data = dict(row)
        try:
            custom = json.loads(data.get("custom_data") or "{}")
        except (TypeError, ValueError):
            custom = {}
        for key in keys:
            value = data.get(key) if key in base_keys else custom.get(key)
            if value and str(value).strip():
                values[key].add(str(value).strip())
    return {key: sorted(items, key=str.casefold)[:100] for key, items in values.items()}

def field_allows_autocorrect(field_key, label):
    text = re.sub(r"[^a-z0-9]", "", f"{field_key} {label}".casefold())
    identifier_terms = (
        "seriennummer", "serialnumber", "macadresse", "macaddress",
        "vnummer", "rqnummer", "hostname", "ipadresse", "ipaddress",
        "port", "inventarnummer", "kennnummer",
    )
    return not any(term in text for term in identifier_terms)


app.jinja_env.globals["field_allows_autocorrect"] = field_allows_autocorrect


def flatten_row(row):
    data = dict(row)
    try:
        data.update(json.loads(data.get("custom_data") or "{}"))
    except (TypeError, ValueError):
        pass
    return data

PAGE = r'''<!doctype html>
<html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover"><meta name="theme-color" content="#102b46"><meta name="format-detection" content="telephone=no"><title>Dokumentation</title>
<style>
:root{font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#172b3a;background:#f2f6f9;font-synthesis:none}*{box-sizing:border-box}body{margin:0}.top{background:#102b46;color:white;padding:24px max(20px,calc((100% - 1100px)/2));}.top small{color:#a9c8df;letter-spacing:.12em;text-transform:uppercase;font-weight:700}.top h1{margin:6px 0 0;font-size:clamp(1.4rem,4vw,2rem)}main{max-width:1100px;margin:26px auto;padding:0 18px}.actions{display:flex;gap:10px;flex-wrap:wrap;margin-bottom:18px}.button{border:0;border-radius:10px;padding:12px 16px;background:#087f8c;color:white;font-weight:700;text-decoration:none;cursor:pointer;font-size:.95rem}.button.secondary{background:white;color:#254357;border:1px solid #d6e1e8}.button.danger{background:#fff0ed;color:#a63f2d}.card{background:#fff;border:1px solid #e0e8ee;border-radius:16px;padding:20px;box-shadow:0 5px 18px #16324a0a;margin-bottom:18px}.card h2{margin:0 0 18px;font-size:1.1rem}.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}.field label{display:block;font-size:.83rem;font-weight:700;color:#405a6b;margin:0 0 6px}.field input,.field select{width:100%;height:46px;padding:10px 12px;border:1px solid #cad8e1;border-radius:9px;font:inherit;background:#fff}.field input[hidden]{display:none}.field .field-checkbox,.field .lwl-field-checkbox{display:flex;align-items:center;gap:10px;min-height:46px;margin:0;padding:10px 12px;border:1px solid #cad8e1;border-radius:9px;background:#fff;color:#172b3a;font-size:inherit;font-weight:500}.field .field-checkbox input,.field .lwl-field-checkbox input{appearance:auto;flex:none;width:20px;height:20px;margin:0;padding:0;border:0;border-radius:0;background:transparent;accent-color:#087f8c}.connection-form .field input[type=checkbox]{appearance:auto;display:inline-block;flex:0 0 22px;width:22px;min-width:22px;max-width:22px;height:22px;min-height:22px;padding:0;margin:0;border:0;border-radius:4px;background:transparent;accent-color:#087f8c}.field input:focus,.field select:focus,.search:focus{outline:3px solid #087f8c33;border-color:#087f8c}.form-foot{display:flex;gap:10px;margin-top:18px}.followup-note{padding:11px 13px;border:1px solid #c9e8e5;border-radius:10px;background:#e8f5f4;color:#176c70;font-size:.9rem}.return-device-note{border-color:#e8c39d;background:#fff4e8;color:#75431d;border-left:5px solid #d97729}.return-device-note strong{display:block;margin-bottom:4px;color:#873f12}.followup-option{display:flex;align-items:center;gap:10px;margin-top:16px;padding:12px;border:1px solid #d6e1e8;border-radius:10px;background:#f7fafb;font-weight:650}.followup-option input{flex:none;width:20px;height:20px;margin:0;accent-color:#087f8c}.followup-type-picker{margin-top:16px;padding:14px;border:1px solid #d6e1e8;border-radius:10px;background:#f7fafb}.next-step-title{display:block;margin-bottom:5px;color:#203746}.followup-type-picker label{display:block;margin-bottom:8px;color:#405a6b;font-size:.85rem;font-weight:500}.followup-type-picker select{width:100%;height:44px;padding:9px 11px;border:1px solid #cad8e1;border-radius:9px;background:#fff;font:inherit}.searchrow{display:flex;gap:10px;margin-bottom:14px}.search{flex:1;min-width:0;height:44px;border:1px solid #d3dfe7;border-radius:9px;padding:10px 12px;font:inherit}.count{color:#617988;font-size:.9rem;margin:0 0 12px}.tablewrap{overflow:auto}table{width:100%;border-collapse:collapse;font-size:.9rem}th{text-align:left;color:#5b7180;font-size:.75rem;text-transform:uppercase;letter-spacing:.04em;padding:11px 10px;border-bottom:1px solid #e1e9ee}td{padding:13px 10px;border-bottom:1px solid #edf1f4;vertical-align:top}tbody tr:last-child td{border:0}.actions-cell{white-space:nowrap}.link{color:#087f8c;font-weight:700;text-decoration:none}.empty{text-align:center;padding:30px;color:#647987}.flash{padding:12px;border-radius:9px;background:#e7f5f2;color:#12695d;margin-bottom:15px}.mobile-list{display:none}.mobile-item{background:#f7f9fb;border:1px solid #e1e9ee;border-radius:12px;padding:13px}.device-heading{display:flex;align-items:flex-start;justify-content:space-between;gap:10px}.device-title{min-width:0}.device-model{font-weight:750;font-size:1rem;line-height:1.25;overflow-wrap:anywhere}.device-room{font-size:.84rem;color:#617988;margin-top:4px;overflow-wrap:anywhere}.device-edit{flex:none;border-radius:8px;background:#e5f4f3;color:#087f8c;padding:8px 10px;text-decoration:none;font-size:.85rem;font-weight:700}.device-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px;margin-top:12px}.device-field{min-width:0;background:white;border:1px solid #e7edf1;border-radius:8px;padding:8px 9px}.device-label{display:block;color:#718491;font-size:.68rem;font-weight:700;text-transform:uppercase;letter-spacing:.04em;margin-bottom:3px}.device-value{display:block;color:#253f50;font-size:.88rem;line-height:1.3;overflow-wrap:anywhere}.device-delete{margin:10px 0 0 auto;display:block;border:0;background:none;color:#a45143;font-size:.82rem;cursor:pointer;padding:5px}.site-delete-search{margin:10px 0 12px;padding:12px;border:1px solid #d6e5eb;border-radius:12px;background:#f5f9fb}.site-delete-search label{display:block;margin:0 0 7px;color:#405a6b;font-size:.82rem;font-weight:750}.site-delete-search input{height:44px;border-color:#bfd1db;background:#fff;box-shadow:0 1px 3px #102b460c}.site-admin-list{display:flex;flex-direction:column;gap:8px}.site-admin-row{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:12px;border:1px solid #e1e9ee;border-radius:11px;background:#f8fafb;font-size:.9rem}.site-admin-row[hidden]{display:none}.site-admin-info{min-width:0;display:flex;flex-direction:column;gap:6px}.site-admin-address{font-weight:750;overflow-wrap:anywhere}.site-admin-meta{display:flex;flex-wrap:wrap;gap:6px}.site-admin-tag{display:inline-flex;align-items:center;border:1px solid #dce7ed;border-radius:999px;background:#fff;color:#526c7b;padding:4px 8px;font-size:.78rem;font-weight:650}.site-admin-count{background:#eaf0f4;color:#28485a}.site-admin-row form{margin:0;flex:none}.site-admin-row .device-delete{display:inline-flex;align-items:center;justify-content:center;min-height:40px;margin:0;padding:9px 12px;border:1px solid #f0d5ce;border-radius:9px;background:#fff0ed;color:#a63f2d;font-size:.85rem;font-weight:700;white-space:nowrap}.site-admin-controls{display:grid;grid-template-columns:minmax(0,1fr);gap:8px;align-items:center}.site-admin-controls .search{height:38px}.site-admin-row .device-delete{margin:0}.note{color:#708391;font-size:.85rem;margin-top:13px}.site-tools{margin-top:12px;border-top:1px solid #e7edf1;padding-top:10px}.site-selector-row{display:flex;align-items:center;gap:10px}.site-selector-row form{flex:1;min-width:0;margin:0}.site-selector-row .searchrow{margin-bottom:0}.site-selector-row .search{width:100%;min-width:0}.site-selector-row .site-tools-button{flex:none;white-space:nowrap}.management-button{width:180px;height:44px;min-height:44px;box-sizing:border-box;display:inline-flex;align-items:center;justify-content:center}.site-tools>summary{display:none}.site-tools h3{font-size:.95rem;margin:16px 0 10px}.site-tools-content{padding-top:3px}.site-doc-summary{display:flex;flex-wrap:wrap;gap:7px;margin-top:10px}.site-doc-tag{display:inline-flex;align-items:center;border:1px solid #c9e8e5;border-radius:999px;background:#e8f5f4;color:#087f8c;padding:6px 10px;font-size:.82rem;font-weight:700;text-decoration:none;cursor:pointer;transition:background .15s,border-color .15s}.site-doc-tag:hover,.site-doc-tag:focus-visible{background:#d8efec;border-color:#087f8c;outline:2px solid #087f8c44;outline-offset:2px}.site-doc-empty{color:#708391;font-size:.85rem}
@media(max-width:700px){main{margin:17px auto;padding:0 13px}.top{padding:20px 16px}.card{padding:16px;border-radius:13px}.grid{grid-template-columns:1fr;gap:12px}.desktop{display:none}.mobile-list{display:flex;flex-direction:column;gap:10px}.searchrow .button{padding:11px 12px}.form-foot .button{flex:1}.actions .button{flex:1;text-align:center}.searchrow{gap:7px}.doctype-row{display:flex;flex-direction:column;align-items:stretch}.doctype-row .search{width:100%;flex:none}.doctype-row .button{text-align:center}.site-admin-row{flex-direction:column;align-items:stretch;gap:10px}.site-admin-row form,.site-admin-row .device-delete{width:100%}.site-admin-row .device-delete{white-space:normal;text-align:center}.site-admin-address{font-size:.98rem}.site-selector-row{flex-direction:column;align-items:stretch;gap:8px}.site-selector-row .site-tools-button{width:100%;justify-content:center;text-align:center}.management-button{width:100%}}</style></head><body><header class="top"><a href="{{ url_for('home') }}" style="display:block;color:inherit;text-decoration:none"><small>IT Inventar</small><h1>Dokumentation</h1>{% if current_site %}<div style="margin-top:6px;color:#d1e2ef">{{ current_site.street }} {{ current_site.house_number }}</div>{% if current_site.inventory_number %}<div style="margin-top:3px;color:#a9c8df;font-size:.85rem">IM-/VITKO-Nummer · {{ current_site.inventory_number }}</div>{% endif %}{% else %}<div style="margin-top:6px;color:#d1e2ef">Bitte zuerst einen Standort auswählen</div>{% endif %}</a></header><main>
{% with messages = get_flashed_messages() %}{% if messages %}<div class="flash">{{ messages[0] }}</div>{% endif %}{% endwith %}
<div class="actions"><a class="button secondary" href="{{ url_for('lwl_index') }}">LWL-Verbindungen</a>{% if current_site and current_type %}<a class="button" href="#entry">＋ {{ current_type.name }} eintragen</a>{% elif current_site %}<a class="button" href="#documentation-type">＋ Vorlage wählen</a>{% else %}<a class="button" href="#new-site" onclick="toggleSiteTools(true)">＋ Standort anlegen</a>{% endif %}{% if current_site %}<button class="button secondary export-choice" type="button" data-url="{{ url_for('export_csv') }}" data-type="csv">↓ CSV · alle Arten</button><button class="button secondary export-choice" type="button" data-url="{{ url_for('export_xlsx') }}" data-type="xlsx">↓ Excel · alle Arten</button>{% endif %}</div>
<section class="card site-card" id="sites"><h2>Standort</h2>{% if sites %}<div class="site-selector-row"><form autocomplete="off" method="post" action="{{ url_for('select_site') }}"><div class="searchrow"><select autocomplete="off" class="search" name="site_id" onchange="this.form.submit()"><option value="">Standort auswählen …</option>{% for s in sites %}<option value="{{ s.id }}" {% if current_site and s.id==current_site.id %}selected{% endif %}>{{ s.street }} {{ s.house_number }}{% if s.inventory_number %} · {{ s.inventory_number }}{% endif %}</option>{% endfor %}</select></div></form><button class="button secondary management-button site-tools-button" id="site-tools-toggle" type="button" aria-controls="site-tools" aria-expanded="false" onclick="toggleSiteTools()">Standorte verwalten</button></div>{% if current_site %}<div class="site-doc-summary" aria-label="Dokumentierte Geräte nach Dokumentationsart">{% if site_documentation_counts %}{% for documentation_count in site_documentation_counts %}<a class="site-doc-tag" href="{{ url_for('select_documentation_type_from_tag', type_id=documentation_count.id) }}" aria-label="{{ documentation_count.name }}, {{ documentation_count.total }} Geräte. Übersicht öffnen">{{ documentation_count.name }} {{ documentation_count.total }}</a>{% endfor %}{% else %}<span class="site-doc-empty">Noch keine Geräte dokumentiert</span>{% endif %}</div>{% endif %}{% else %}<p class="note">Lege zuerst deinen aktuellen Standort an.</p>{% endif %}
<details class="site-tools" id="site-tools"><summary>Standorte verwalten</summary><div class="site-tools-content">
{% if current_site %}<h3>Aktuellen Standort bearbeiten</h3><form autocomplete="off" method="post" action="{{ url_for('update_site') }}"><div class="grid"><div class="field"><label for="edit_street">Straße</label><input autocomplete="off" autocorrect="on" autocapitalize="words" spellcheck="true" id="edit_street" name="street" value="{{ current_site.street }}" required></div><div class="field"><label for="edit_house_number">Hausnummer</label><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" id="edit_house_number" name="house_number" value="{{ current_site.house_number }}" required></div><div class="field"><label for="edit_inventory_number">IM-/VITKO-Nummer (optional)</label><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" id="edit_inventory_number" name="inventory_number" value="{{ current_site.inventory_number }}" placeholder="z. B. IM 123456"></div></div><div class="form-foot"><button class="button secondary" type="submit">Adresse aktualisieren</button></div></form>{% endif %}
<h3 id="new-site">Neuen Standort anlegen</h3><form autocomplete="off" method="post" action="{{ url_for('create_site') }}"><div class="grid"><div class="field"><label for="new_street">Straße</label><input autocomplete="off" autocorrect="on" autocapitalize="words" spellcheck="true" id="new_street" name="street" list="known-streets" placeholder="z. B. Hauptstraße" required><datalist id="known-streets">{% for street in known_streets %}<option value="{{ street }}">{% endfor %}</datalist></div><div class="field"><label for="new_house_number">Hausnummer</label><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" id="new_house_number" name="house_number" list="known-house-numbers" placeholder="z. B. 12a" required><datalist id="known-house-numbers"></datalist></div><div class="field"><label for="new_inventory_number">IM-/VITKO-Nummer (optional)</label><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" id="new_inventory_number" name="inventory_number" placeholder="z. B. IM 123456"></div></div><div class="form-foot"><button class="button" type="submit">Anlegen und öffnen</button></div></form>
</div>
{% if sites %}<h3>Standorte löschen</h3><div class="field site-delete-search"><label for="site-delete-search">Standort suchen</label><input id="site-delete-search" type="search" placeholder="Adresse oder IM-/VITKO-Nummer" autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false"></div><p class="note" id="site-delete-no-results" hidden>Kein passender Standort gefunden.</p><div class="site-admin-list">{% for s in sites %}{% set assigned = site_counts.get(s.id, 0) %}<div class="site-admin-row" data-search="{{ (s.street ~ ' ' ~ s.house_number ~ ' ' ~ s.inventory_number)|lower }}"><div class="site-admin-info"><strong class="site-admin-address">{{ s.street }} {{ s.house_number }}</strong><div class="site-admin-meta"><span class="site-admin-tag">{% if s.inventory_number %}IM-/VITKO: {{ s.inventory_number }}{% else %}keine IM-/VITKO-Nr.{% endif %}</span><span class="site-admin-tag site-admin-count">{{ assigned }} {{ 'Gerät' if assigned==1 else 'Geräte' }}</span></div></div><form autocomplete="off" method="post" action="{{ url_for('delete_site', site_id=s.id) }}" onsubmit="return confirm('Standort und alle zugeordneten Geräte löschen? Dieser Vorgang kann nicht rückgängig gemacht werden.')"><button class="device-delete" type="submit">Standort &amp; Geräte löschen</button></form></div>{% endfor %}</div>{% endif %}


</details></section>
<section class="card" id="documentation-type"><h2>Dokumentationsart</h2><form autocomplete="off" method="post" action="{{ url_for('select_documentation_type') }}"><div class="searchrow doctype-row"><select autocomplete="off" class="search" name="type_id" aria-label="Dokumentationsart auswählen" onchange="this.form.submit()"><option value="" {% if not current_type %}selected{% endif %}>Vorlage wählen …</option>{% set device_types = types|rejectattr('workflow_kind', 'equalto', 'old_device_return')|list %}{% set return_types = types|selectattr('workflow_kind', 'equalto', 'old_device_return')|list %}{% if device_types %}<optgroup label="Geräte dokumentieren">{% for type in device_types %}<option value="{{ type.id }}" {% if current_type and type.id==current_type.id %}selected{% endif %}>{{ type.name }}</option>{% endfor %}</optgroup>{% endif %}{% if return_types %}<optgroup label="Altgerät zurücknehmen">{% for type in return_types %}<option value="{{ type.id }}" {% if current_type and type.id==current_type.id %}selected{% endif %}>{{ type.name }}</option>{% endfor %}</optgroup>{% endif %}</select><a class="button secondary management-button" href="{{ url_for('manage_templates', type_id=current_type.id) if current_type else url_for('manage_templates') }}">Vorlagen verwalten</a></div></form></section>
{% if current_site and current_type %}<section class="card" id="entry"><h2>{{ 'Eintrag bearbeiten' if item else current_type.name ~ ' dokumentieren' }}</h2>{% if followup_context and not item %}{% if current_type.workflow_kind == 'old_device_return' %}<p class="followup-note return-device-note"><strong>Altgerät zurücknehmen</strong></p>{% else %}<p class="followup-note">Folgegerät für denselben Anwender. V-Nummer, Notebook-Hostname (RQ-Nummer) und – falls eingetragen – Raum sind vorgemerkt.</p>{% endif %}{% endif %}<form method="post" autocomplete="off" action="{{ url_for('save', record_id=item.id) if item else url_for('save') }}"><div class="grid">
{% for key,label in fields %}{% if key in checkbox_keys %}<div class="field"><label for="{{ key }}">{{ label }}</label><label class="field-checkbox" for="{{ key }}"><input type="checkbox" id="{{ key }}" name="{{ key }}" value="1" {% if item and item[key] %}checked{% endif %} {% if key in required_keys %}required{% endif %}></label></div>{% elif key in remember_keys %}<div class="field"><label for="{{ key }}_choice">{{ label }}</label><select autocomplete="off" class="remembered-select" id="{{ key }}_choice" name="{{ key }}_choice" data-input="{{ key }}_new" data-required="{% if key in required_keys %}1{% else %}0{% endif %}" onchange="toggleRememberedField(this)" {% if key in required_keys %}required{% endif %}><option value="" {% if (item and not item[key]) or (not item and not field_defaults.get(key)) %}selected{% endif %}>Wert auswählen …</option>{% for option in suggestions.get(key,[]) %}<option value="{{ option }}" {% if (item and item[key]==option) or (not item and field_defaults.get(key)==option) %}selected{% endif %}>{{ option }}</option>{% endfor %}<option value="__new__" {% if (item and item[key] and item[key] not in suggestions.get(key,[])) or (not item and not field_defaults.get(key) and not suggestions.get(key,[])) %}selected{% endif %}>Neuen Wert eingeben …</option></select><input id="{{ key }}_new" name="{{ key }}_new" value="{{ item[key] if item else field_defaults.get(key,'') }}" autocomplete="off" autocorrect="{{ 'on' if field_allows_autocorrect(key,label) else 'off' }}" autocapitalize="{{ 'sentences' if field_allows_autocorrect(key,label) else 'off' }}" spellcheck="{{ 'true' if field_allows_autocorrect(key,label) else 'false' }}" placeholder="Neuen Wert eingeben" {% if (item and (not item[key] or item[key] in suggestions.get(key,[]))) or (not item and (field_defaults.get(key) or suggestions.get(key,[]))) %}hidden{% endif %} {% if item and item[key] and item[key] not in suggestions.get(key,[]) and key in required_keys %}required{% endif %}></div>{% elif key=='ap_model' %}<div class="field"><label for="ap_model">{{ label }}</label><input id="ap_model" name="ap_model" value="{{ item.ap_model if item else preferred_model }}" autocomplete="off" autocorrect="{{ 'on' if field_allows_autocorrect(key,label) else 'off' }}" autocapitalize="{{ 'sentences' if field_allows_autocorrect(key,label) else 'off' }}" spellcheck="{{ 'true' if field_allows_autocorrect(key,label) else 'false' }}" placeholder="AP-Modell eingeben" {% if key in required_keys %}required{% endif %}></div>{% elif key=='mac_address' %}<div class="field"><label for="hardware_mac">{{ label }}</label><input id="hardware_mac" name="hardware_mac" value="{{ item[key] if item else '' }}" placeholder="z. B. AA:BB:CC:DD:EE:FF" autocomplete="off" autocorrect="off" autocapitalize="characters" spellcheck="false" inputmode="text" {% if key in required_keys %}required{% endif %}></div>{% elif key=='switch_name' %}<div class="field"><label for="network_switch_device">{{ label }}</label><input id="network_switch_device" name="network_switch_device" value="{{ item[key] if item else '' }}" autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" {% if key in required_keys %}required{% endif %}></div>{% else %}<div class="field"><label for="{{ key }}">{{ label }}</label><input id="{{ key }}" name="{{ key }}" value="{{ item[key] if item else field_defaults.get(key,'') }}" autocomplete="off" autocorrect="{{ 'on' if field_allows_autocorrect(key,label) else 'off' }}" autocapitalize="{{ 'sentences' if field_allows_autocorrect(key,label) else 'off' }}" spellcheck="{{ 'true' if field_allows_autocorrect(key,label) else 'false' }}" {% if key=='room' %}placeholder="z. B. 2. OG · Büro 2.14"{% endif %} {% if key in required_keys %}required{% endif %}></div>{% endif %}{% endfor %}
</div>{% if followup_fields_present %}<div class="followup-type-picker"><strong class="next-step-title">Nächster Schritt (optional)</strong><label for="followup_type_id">Nach dem Speichern kannst du ein weiteres Gerät dokumentieren oder ein Altgerät zurücknehmen.</label><select id="followup_type_id" name="followup_type_id" autocomplete="off"><option value="">Kein weiteres Gerät</option>{% if followup_types and can_offer_followup_types %}<optgroup label="Folgegerät dokumentieren">{% for type in followup_types %}<option value="{{ type.id }}">{{ type.name }}</option>{% endfor %}</optgroup>{% endif %}{% if return_types %}<optgroup label="Altgerät zurücknehmen">{% for type in return_types %}<option value="{{ type.id }}">{{ type.name }}</option>{% endfor %}</optgroup>{% endif %}</select></div>{% endif %}<div class="form-foot"><button class="button" type="submit">{{ 'Änderungen speichern' if item else 'Eintrag speichern' }}</button>{% if item %}<a class="button secondary" href="{{ url_for('index') }}">Abbrechen</a>{% endif %}</div></form></section>{% elif current_site %}<section class="card"><h2>Geräte dokumentieren</h2><div class="empty">Wähle oben eine Dokumentationsart aus, um Einträge zu erfassen.</div></section>{% else %}<section class="card"><h2>Geräte dokumentieren</h2><div class="empty">Wähle zuerst den Standort aus, an dem du gerade arbeitest.</div></section>{% endif %}
{% if current_type %}<section class="card" id="entries"><h2>Dokumentierte {{ current_type.name }}-Einträge</h2><p class="count">Gesamt: {{ total_devices }} {{ 'Gerät' if total_devices==1 else 'Geräte' }}</p>{% if current_site %}<p class="count">Standort: {{ current_site.street }} {{ current_site.house_number }}</p>{% endif %}<form autocomplete="off" class="searchrow" method="get"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" class="search" name="q" value="{{ q }}" placeholder="Einträge durchsuchen …"><button class="button" type="submit">Suchen</button>{% if q %}<a class="button secondary" href="{{ url_for('index') }}">Zurücksetzen</a>{% endif %}</form>{% if q %}<p class="count">{{ rows|length }} Treffer für „{{ q }}“</p>{% endif %}
{% if rows %}<div class="tablewrap desktop"><table><thead><tr>{% for key,label in fields %}<th>{{ label }}</th>{% endfor %}<th></th></tr></thead><tbody>{% for row in rows %}<tr>{% for key,label in fields %}<td>{% if key in checkbox_keys %}{{ '✓' if row[key] else '' }}{% else %}{{ row[key] or '–' }}{% endif %}</td>{% endfor %}<td class="actions-cell"><a class="link" href="{{ url_for('edit', record_id=row.id) }}">Bearbeiten</a> · <form autocomplete="off" style="display:inline" method="post" action="{{ url_for('delete', record_id=row.id) }}" onsubmit="return confirm('Diesen Eintrag löschen?')"><button class="link" style="border:0;background:none;padding:0;cursor:pointer" type="submit">Löschen</button></form></td></tr>{% endfor %}</tbody></table></div>
<div class="mobile-list">{% for row in rows %}<article class="mobile-item"><div class="device-heading"><div class="device-title"><div class="device-model">{% if fields and fields[0][0] in checkbox_keys %}{{ '✓' if row[fields[0][0]] else current_type.name }}{% else %}{{ row[fields[0][0]] if fields and row[fields[0][0]] else current_type.name }}{% endif %}</div></div><a class="device-edit" href="{{ url_for('edit', record_id=row.id) }}">Bearbeiten</a></div><div class="device-grid">{% for key,label in fields %}{% if not loop.first %}<div class="device-field"><span class="device-label">{{ label }}</span><span class="device-value">{% if key in checkbox_keys %}{{ '✓' if row[key] else '' }}{% else %}{{ row[key] or '–' }}{% endif %}</span></div>{% endif %}{% endfor %}</div><form autocomplete="off" method="post" action="{{ url_for('delete', record_id=row.id) }}" onsubmit="return confirm('Diesen Eintrag löschen?')"><button class="device-delete" type="submit">Eintrag löschen</button></form></article>{% endfor %}</div>
{% else %}<div class="empty">{% if q %}Keine passenden Einträge gefunden.{% else %}Noch keine Einträge für diese Dokumentationsart. Lege den ersten Eintrag oben an.{% endif %}</div>{% endif %}<p class="note">Die Daten werden lokal in einer SQLite-Datei im Docker-Datenvolume gespeichert.</p></section>{% endif %}</main><dialog id="export-dialog" style="border:0;border-radius:16px;padding:22px;max-width:calc(100% - 28px);width:420px;box-shadow:0 18px 60px #102b4633"><h2 style="margin:0 0 8px">Export teilen</h2><p id="export-status" class="note">Export wird vorbereitet …</p><div class="form-foot"><a id="export-download" class="button secondary" href="#" download>Herunterladen</a><button id="export-share" class="button" type="button" disabled>Per E-Mail / Teilen</button></div><div class="form-foot"><button id="export-close" class="button secondary" type="button">Schließen</button></div></dialog><script>const exportDialog=document.getElementById('export-dialog');let exportFile=null,exportObjectUrl=null;document.querySelectorAll('.export-choice').forEach(button=>button.addEventListener('click',async()=>{exportFile=null;if(exportObjectUrl)URL.revokeObjectURL(exportObjectUrl);exportObjectUrl=null;const status=document.getElementById('export-status'),download=document.getElementById('export-download'),share=document.getElementById('export-share');download.removeAttribute('href');share.disabled=true;status.textContent='Export wird vorbereitet …';exportDialog.showModal();try{const response=await fetch(button.dataset.url);if(!response.ok)throw new Error();const blob=await response.blob();const disposition=response.headers.get('Content-Disposition')||'';const match=disposition.match(/filename="?([^";]+)"?/i);const filename=match?match[1]:'netzwerk-dokumentation.'+button.dataset.type;exportFile=new File([blob],filename,{type:blob.type});exportObjectUrl=URL.createObjectURL(blob);download.href=exportObjectUrl;download.download=filename;share.disabled=false;status.textContent='Wähle Herunterladen oder öffne das Teilen-Menü und wähle Mail.'}catch(error){status.textContent='Der Export konnte nicht vorbereitet werden. Bitte Seite neu laden und erneut versuchen.'}}));document.getElementById('export-share').addEventListener('click',async()=>{const status=document.getElementById('export-status');if(!exportFile)return;if(!window.isSecureContext||!navigator.share||!navigator.canShare||!navigator.canShare({files:[exportFile]})){status.textContent='Teilen mit Mail wird von diesem Browser hier nicht unterstützt. Öffne die Seite über HTTPS oder lade die Datei herunter und teile sie anschließend über die Dateien-App.';setTimeout(()=>exportDialog.close(),2500);return}try{await navigator.share({files:[exportFile],title:exportFile.name})}catch(error){if(error.name!=='AbortError')status.textContent='Teilen wurde nicht abgeschlossen. Du kannst die Datei herunterladen.'}finally{exportDialog.close()}});document.getElementById('export-close').addEventListener('click',()=>exportDialog.close());exportDialog.addEventListener('close',()=>{const urlToRevoke=exportObjectUrl;setTimeout(()=>{if(urlToRevoke)URL.revokeObjectURL(urlToRevoke);if(exportObjectUrl===urlToRevoke)exportObjectUrl=null},1200)});document.getElementById('export-download').addEventListener('click',()=>setTimeout(()=>exportDialog.close(),0));function toggleRememberedField(select){const input=document.getElementById(select.dataset.input);if(!input)return;const custom=select.value==='__new__';input.hidden=!custom;input.required=custom&&select.dataset.required==='1';}document.querySelectorAll('.remembered-select').forEach(toggleRememberedField);function toggleFollowupType(){const checkbox=document.querySelector('[name="continue_followup"]');const picker=document.getElementById('followup-type-picker');const select=document.getElementById('followup_type_id');if(!checkbox||!picker||!select)return;picker.hidden=!checkbox.checked;select.disabled=!checkbox.checked;select.required=checkbox.checked;}function toggleApModel(){const select=document.getElementById('ap_model_choice');const input=document.getElementById('ap_model_new');const custom=select.value==='__new__';input.hidden=!custom;input.required=custom;}const knownSiteAddresses={{ known_site_addresses|tojson }};const newStreetInput=document.getElementById("new_street");const newHouseInput=document.getElementById("new_house_number");const houseNumberList=document.getElementById("known-house-numbers");function updateKnownHouseNumbers(){if(!newStreetInput||!houseNumberList)return;houseNumberList.replaceChildren();const values=[...new Set(knownSiteAddresses.filter(site=>site.street===newStreetInput.value).map(site=>site.house_number))].sort((a,b)=>a.localeCompare(b,undefined,{numeric:true}));values.forEach(value=>{const option=document.createElement("option");option.value=value;houseNumberList.appendChild(option)});}if(newStreetInput){newStreetInput.addEventListener("input",updateKnownHouseNumbers);updateKnownHouseNumbers();}function toggleSiteTools(forceOpen){const details=document.getElementById('site-tools');const button=document.getElementById('site-tools-toggle');if(!details)return;details.open=typeof forceOpen==='boolean'?forceOpen:!details.open;if(button)button.setAttribute('aria-expanded',details.open?'true':'false');}const entryForm=document.querySelector('#entry form');if(entryForm){entryForm.addEventListener('keydown',function(event){if(event.key!=='Enter'||!event.target.matches('input:not([type="hidden"]):not([hidden]),select:not([disabled]),textarea'))return;event.preventDefault();const fields=Array.from(entryForm.querySelectorAll('select:not([disabled]),input:not([type="hidden"]):not([hidden]),textarea'));const current=fields.indexOf(event.target);if(current>=0&&fields[current+1])fields[current+1].focus();});}const siteDeleteSearch=document.getElementById('site-delete-search');if(siteDeleteSearch){const siteDeleteRows=Array.from(document.querySelectorAll('.site-admin-row'));const siteDeleteEmpty=document.getElementById('site-delete-no-results');siteDeleteSearch.addEventListener('input',()=>{const query=siteDeleteSearch.value.trim().toLocaleLowerCase();let visible=0;siteDeleteRows.forEach(row=>{const match=(row.dataset.search||'').toLocaleLowerCase().includes(query);row.hidden=!match;if(match)visible++});if(siteDeleteEmpty)siteDeleteEmpty.hidden=!query||visible>0})}</script></body></html>'''


LWL_PAGE = r'''<!doctype html>
<html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover"><meta name="theme-color" content="#102b46"><meta name="format-detection" content="telephone=no"><title>LWL-Verbindungen · Dokumentation</title>
<style>
:root{font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#172b3a;background:#f2f6f9}*{box-sizing:border-box}body{margin:0}.top{background:#102b46;color:#fff;padding:22px max(18px,calc((100% - 1120px)/2))}.top small{color:#a9c8df;text-transform:uppercase;letter-spacing:.1em;font-weight:700}.top h1{margin:5px 0;font-size:clamp(1.35rem,4vw,2rem)}.top a{color:#d1e2ef}.top p{margin:5px 0 0;color:#d1e2ef}main{max-width:1120px;margin:20px auto;padding:0 16px}.card{background:#fff;border:1px solid #e0e8ee;border-radius:16px;padding:20px;margin-bottom:18px;box-shadow:0 5px 18px #16324a0a}.card h2{margin:0 0 12px;font-size:1.08rem}.button{display:inline-flex;align-items:center;justify-content:center;min-height:44px;border:0;border-radius:10px;padding:12px 16px;background:#087f8c;color:#fff;font:inherit;font-weight:700;text-decoration:none;cursor:pointer;font-size:.95rem}.button.secondary{background:#fff;color:#254357;border:1px solid #d6e1e8}.button.danger{background:#fff0ed;color:#a63f2d;border:1px solid #f0d5ce}.actions,.row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.page-actions{margin-bottom:18px}.muted{color:#617988}.note{font-size:.87rem;color:#617988;margin:8px 0}.searchrow{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:8px;margin-bottom:10px;width:100%;min-width:0}.searchrow>*{min-width:0}.searchrow input{display:block;width:100%;max-width:100%;min-width:0;flex:none;box-sizing:border-box}.searchrow button{white-space:nowrap}.input, input[type=date],input[type=text]{min-width:0;width:100%;height:46px;padding:10px 12px;border:1px solid #cad8e1;border-radius:9px;background:#fff;font:inherit}input,select,textarea{font-size:16px}.job-list{display:grid;grid-template-columns:repeat(auto-fit,minmax(min(100%,260px),1fr));gap:8px}.job-create-form{display:grid;grid-template-columns:minmax(0,1fr) max-content;gap:8px;align-items:end;width:100%;min-width:0}.job-date-field{min-width:0;width:100%;max-width:100%;overflow:hidden}.job-date-field label{display:block;margin:0 0 6px;font-size:.83rem;font-weight:700;color:#405a6b}.job-date-field input[type=date]{display:block;width:100%!important;max-width:100%!important;min-width:0!important;min-inline-size:0;max-inline-size:100%;box-sizing:border-box!important;-webkit-appearance:none;appearance:none}.job-actions form{margin:0}.job{display:block;border:1px solid #dfe8ed;border-radius:10px;padding:12px;background:#f8fafb;color:#203746;text-decoration:none}.job.active{border-color:#087f8c;background:#e8f5f4}.job strong,.job small{display:block}.job small{color:#617988;margin-top:3px}.grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}.connection-form .grid{gap:12px}.connection-form>.actions{margin-top:12px}.field{min-width:0}.connection-form .field input,.field select{display:block;width:100%;height:46px;padding:10px 12px;border:1px solid #cad8e1;border-radius:9px;background:#fff;font:inherit}.field input[hidden]{display:none}.field .field-checkbox,.field .lwl-field-checkbox{display:flex;align-items:center;gap:10px;min-height:46px;margin:0;padding:10px 12px;border:1px solid #cad8e1;border-radius:9px;background:#fff;color:#172b3a;font-size:inherit;font-weight:500}.field .field-checkbox input,.field .lwl-field-checkbox input{appearance:auto;flex:none;width:20px;height:20px;margin:0;padding:0;border:0;border-radius:0;background:transparent;accent-color:#087f8c}.connection-form .field input[type=checkbox]{appearance:auto;display:inline-block;flex:0 0 22px;width:22px;min-width:22px;max-width:22px;height:22px;min-height:22px;padding:0;margin:0;border:0;border-radius:4px;background:transparent;accent-color:#087f8c}.field label{display:block;font-size:.83rem;font-weight:700;color:#405a6b;margin:0 0 6px}.checkbox{display:flex;align-items:center;gap:10px;margin:16px 0;padding:12px;border:1px solid #d6e1e8;border-radius:10px;background:#f7fafb;font-weight:650}.checkbox input{flex:none;width:20px;height:20px;margin:0;accent-color:#087f8c}.flash{padding:11px 12px;border-radius:9px;background:#e7f5f2;color:#12695d;margin-bottom:12px}.tablewrap{overflow:auto}table{width:100%;min-width:1120px;border-collapse:collapse;font-size:.84rem}th{position:sticky;top:0;text-align:left;background:#102b46;color:#fff;padding:9px;border:1px solid #d7e1e8}td{padding:9px;border:1px solid #e1e9ee;vertical-align:top;overflow-wrap:anywhere}.mobile-list{display:none}.mobile-item{border:1px solid #e1e9ee;background:#f8fafb;border-radius:11px;padding:12px;margin:8px 0}.mobile-heading{display:flex;justify-content:space-between;gap:10px;align-items:flex-start}.mobile-heading strong{overflow-wrap:anywhere}.badge{display:inline-flex;padding:4px 8px;border-radius:999px;background:#fff0dc;color:#80501d;font-weight:700;font-size:.75rem;white-space:nowrap}.badge.done{background:#e2f4ee;color:#176b58}.mobile-fields{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:7px;margin:10px 0}.mobile-field{min-width:0;background:#fff;border:1px solid #e6edf1;border-radius:8px;padding:8px}.mobile-field small{display:block;color:#718491;font-size:.68rem;font-weight:700;text-transform:uppercase;margin-bottom:3px}.mobile-field span{overflow-wrap:anywhere}.connection-actions{display:grid;grid-template-columns:minmax(180px,1fr);gap:8px;min-width:190px}.connection-actions form{display:flex;margin:0}.connection-actions>*{width:100%;min-width:0}.connection-actions .button{width:100%;min-height:46px;padding:9px 10px;text-align:center;white-space:normal}.mobile-item form{display:inline-flex}.mobile-actions{display:grid;grid-template-columns:minmax(0,1fr);gap:8px}.mobile-actions>*{width:100%;min-width:0}.mobile-actions form{display:flex}.mobile-actions .button{width:100%;min-height:46px;flex:none;padding:9px 10px;text-align:center;white-space:normal}@media(max-width:700px){main{margin:17px auto;padding:0 8px}.top{padding:20px 16px}.card{padding:16px 12px;border-radius:13px;margin-bottom:14px}.job-create-form{grid-template-columns:minmax(0,1fr);width:100%}.job-date-field{width:100%;max-width:100%;min-width:0;overflow:hidden}.job-date-field input[type=date]{display:block;width:100%!important;max-width:100%!important;min-width:0!important;min-inline-size:0;max-inline-size:100%;box-sizing:border-box!important;-webkit-appearance:none;appearance:none}.job-create-form>.button{width:100%;min-height:46px}.job-actions{flex-direction:column;align-items:stretch;gap:9px}.job-actions>*,.job-actions form,.job-actions .button,.job-actions form .button{width:100%;min-width:0;flex:none;min-height:46px;text-align:center;white-space:normal}.job-actions form{display:flex}.grid{grid-template-columns:1fr;gap:12px}.connection-form{width:100%}.connection-form .field{width:100%;min-width:0}.connection-form .field input{display:block;width:100%;max-width:none;min-width:0;height:46px}.connection-form .actions .button{flex:1;text-align:center;min-height:46px}.actions .button{flex:1}.desktop-list{display:none}.mobile-list{display:block}.searchrow .button{flex:none}.job-list{grid-template-columns:1fr}}
</style></head><body><header class="top"><a href="{{ url_for('home') }}" style="display:block;color:inherit;text-decoration:none"><small>IT Inventar · Dokumentation</small><h1>LWL-Verbindungen</h1><p>Mehrere Adressen und einzelne Kabelverbindungen in einem Vorgang dokumentieren.</p></a></header><main>
{% with messages=get_flashed_messages() %}{% if messages %}<div class="flash">{{ messages[0] }}</div>{% endif %}{% endwith %}
<div class="actions page-actions"><a class="button secondary" href="{{ url_for('network_home') }}">Zur Netzdokumentation</a><a class="button secondary" href="{{ url_for('lwl_manage_fields') }}">LWL-Felder verwalten</a><a class="button" href="#new-job">＋ LWL-Vorgang anlegen</a></div>
<section class="card"><h2>LWL-Vorgänge</h2><form class="searchrow" method="get" action="{{ url_for('lwl_index') }}"><input class="input" type="search" name="q" value="{{ q }}" placeholder="Nach Startdatum oder Adresse suchen" autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false"><button class="button secondary" type="submit">Suchen</button></form>
{% if jobs %}<div class="job-list">{% for j in jobs %}<a class="job {% if job and job.id==j.id %}active{% endif %}" href="{{ url_for('lwl_index',job_id=j.id,q=q) }}"><strong>LWL-Vorgang #{{ j.id }}</strong><small>Startdatum: {{ j.start_date }} · {{ j.connection_count }} Kabelverbindungen</small>{% if j.address_summary %}<small>{{ j.address_summary }}</small>{% endif %}</a>{% endfor %}</div>{% elif q %}<p class="muted">Keine passenden LWL-Vorgänge gefunden.</p>{% else %}<p class="muted">Noch kein LWL-Vorgang angelegt.</p>{% endif %}</section>
<section class="card" id="new-job"><h2>Neuen LWL-Vorgang anlegen</h2><form method="post" action="{{ url_for('lwl_job_create') }}" class="job-create-form"><div class="job-date-field"><label for="lwl-start-date">Startdatum</label><input id="lwl-start-date" type="date" name="start_date" value="{{ today }}" required></div><button class="button" type="submit">Vorgang anlegen</button></form><p class="note">Das Datum dient nur zum Wiederfinden. Es wird nicht in die Kabeltabelle oder den Export übernommen.</p></section>
{% if job %}<section class="card"><h2>LWL-Vorgang #{{ job.id }}</h2><p class="muted">Startdatum: <strong>{{ job.start_date }}</strong> · {{ connections|length }} Kabelverbindungen</p><div class="actions job-actions"><a class="button secondary" href="{{ url_for('lwl_export_csv',job_id=job.id) }}">CSV herunterladen</a><a class="button secondary" href="{{ url_for('lwl_export_xlsx',job_id=job.id) }}">Excel herunterladen</a><form method="post" action="{{ url_for('lwl_job_delete',job_id=job.id) }}" onsubmit="return confirm('Diesen LWL-Vorgang mit allen Kabelverbindungen löschen?')"><button class="button danger" type="submit">Vorgang löschen</button></form></div></section>
<section class="card" id="connections"><h2>{% if editing %}Kabelverbindung bearbeiten{% else %}Kabelverbindung hinzufügen{% endif %}</h2><form class="connection-form" method="post" action="{{ url_for('lwl_connection_update') if editing else url_for('lwl_connection_add') }}"><input type="hidden" name="job_id" value="{{ job.id }}">{% if editing %}<input type="hidden" name="connection_id" value="{{ editing.id }}">{% endif %}<div class="grid">{% for key,label in lwl_columns %}<div class="field {% if key=='completed' or key in lwl_checkbox_keys %}checkbox-field{% endif %}">{% if key=='completed' or key in lwl_checkbox_keys %}<label for="lwl-{{ key }}">{% if key=='completed' %}Erledigt ({{ label }}){% else %}{{ label }}{% if key=='place' %} · Adresse{% endif %}{% endif %}</label><label class="lwl-field-checkbox" for="lwl-{{ key }}"><input type="checkbox" id="lwl-{{ key }}" name="{{ key }}" value="1" {% if editing and editing.get(key) %}checked{% endif %} {% if key in lwl_required_keys %}required{% endif %}></label>{% elif key in lwl_remember_keys %}{% set current_value=editing.get(key,'') if editing else '' %}{% set use_new=not current_value or current_value not in lwl_suggestions.get(key,[]) %}<label for="lwl-{{ key }}-choice">{{ label }}{% if key=='place' %} · Adresse{% endif %}</label><select autocomplete="off" class="lwl-remembered-select" id="lwl-{{ key }}-choice" name="{{ key }}_choice" data-input="lwl-{{ key }}-new" data-required="{% if key in lwl_required_keys %}1{% else %}0{% endif %}" onchange="toggleLwlRememberedField(this)" {% if key in lwl_required_keys %}required{% endif %}><option value="" {% if not current_value and not use_new %}selected{% endif %}>Wert auswählen …</option>{% for option in lwl_suggestions.get(key,[]) %}<option value="{{ option }}" {% if current_value==option %}selected{% endif %}>{{ option }}</option>{% endfor %}<option value="__new__" {% if use_new %}selected{% endif %}>Neuen Wert eingeben …</option></select><input id="lwl-{{ key }}-new" name="{{ key }}_new" value="{{ current_value if use_new else '' }}" {% if not use_new %}hidden{% endif %} {% if key in lwl_required_keys and use_new %}required{% endif %} placeholder="Neuen Wert eingeben" autocomplete="off" autocorrect="on" autocapitalize="sentences" spellcheck="true">{% else %}<label for="lwl-{{ key }}">{{ label }}{% if key=='place' %} · Adresse{% endif %}</label><input id="lwl-{{ key }}" name="{{ key }}" value="{{ editing.get(key,'') if editing else '' }}" {% if key=='place' %}placeholder="Ort, Straße, Etage"{% endif %} {% if key in lwl_required_keys %}required{% endif %} autocomplete="off" autocorrect="on" autocapitalize="sentences" spellcheck="true">{% endif %}</div>{% endfor %}</div><div class="actions"><button class="button" type="submit">{% if editing %}Änderungen speichern{% else %}Kabelverbindung speichern{% endif %}</button>{% if editing %}<a class="button secondary" href="{{ url_for('lwl_index',job_id=job.id) }}">Abbrechen</a>{% endif %}</div></form></section>
<section class="card"><h2>Kabelverbindungen</h2>{% if connections %}<div class="tablewrap desktop-list"><table><thead><tr>{% for key,label in lwl_columns %}<th>{{ label }}</th>{% endfor %}<th>Aktionen</th></tr></thead><tbody>{% for c in connections %}<tr>{% for key,label in lwl_columns %}<td>{% if key=='completed' or key in lwl_checkbox_keys %}{% if c.get(key) %}✓{% endif %}{% else %}{{ c.get(key,'') }}{% endif %}</td>{% endfor %}<td class="connection-actions"><a class="button secondary" href="{{ url_for('lwl_index',job_id=job.id,edit_id=c.id) }}">Bearbeiten</a>{% if 'completed' in lwl_field_keys %}<form method="post" action="{{ url_for('lwl_connection_toggle',connection_id=c.id) }}"><input type="hidden" name="job_id" value="{{ job.id }}"><button class="button secondary" type="submit">{% if c.completed %}Erledigt zurücknehmen{% else %}Als erledigt markieren{% endif %}</button></form>{% endif %}<form method="post" action="{{ url_for('lwl_connection_delete',connection_id=c.id) }}" onsubmit="return confirm('Diese Kabelverbindung löschen?')"><input type="hidden" name="job_id" value="{{ job.id }}"><button class="button danger" type="submit">Löschen</button></form></td></tr>{% endfor %}</tbody></table></div><div class="mobile-list">{% for c in connections %}<article class="mobile-item"><div class="mobile-heading"><strong>{{ c.place }}</strong>{% if 'completed' in lwl_field_keys %}<span class="badge {% if c.completed %}done{% endif %}">{% if c.completed %}Erledigt{% else %}Offen{% endif %}</span>{% endif %}</div><div class="mobile-fields">{% for key,label in lwl_columns if key!='place' and key!='completed' %}<div class="mobile-field"><small>{{ label }}</small><span>{% if key in lwl_checkbox_keys %}{{ '✓' if c.get(key) else '' }}{% else %}{{ c.get(key,'') or '–' }}{% endif %}</span></div>{% endfor %}</div><div class="mobile-actions"><a class="button secondary" href="{{ url_for('lwl_index',job_id=job.id,edit_id=c.id) }}">Bearbeiten</a>{% if 'completed' in lwl_field_keys %}<form method="post" action="{{ url_for('lwl_connection_toggle',connection_id=c.id) }}"><input type="hidden" name="job_id" value="{{ job.id }}"><button class="button secondary" type="submit">{% if c.completed %}Erledigt zurücknehmen{% else %}Als erledigt markieren{% endif %}</button></form>{% endif %}<form method="post" action="{{ url_for('lwl_connection_delete',connection_id=c.id) }}" onsubmit="return confirm('Diese Kabelverbindung löschen?')"><input type="hidden" name="job_id" value="{{ job.id }}"><button class="button danger" type="submit">Löschen</button></form></div></article>{% endfor %}</div>{% else %}<p class="muted">Für diesen Vorgang wurden noch keine Kabelverbindungen erfasst.</p>{% endif %}</section>{% endif %}
<script>
function toggleLwlRememberedField(select){const input=document.getElementById(select.dataset.input);if(!input)return;const useNew=select.value==="__new__";input.hidden=!useNew;input.required=select.dataset.required==="1"&&useNew;if(!useNew)input.value=""}
document.querySelectorAll(".lwl-remembered-select").forEach(toggleLwlRememberedField);
</script></main></body></html>'''



LWL_FIELDS_PAGE = r'''<!doctype html>
<html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover"><meta name="format-detection" content="telephone=no"><title>LWL-Felder verwalten · Dokumentation</title>
<style>
:root{font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#172b3a;background:#f2f6f9}*{box-sizing:border-box}body{margin:0}.top{background:#102b46;color:#fff;padding:22px max(18px,calc((100% - 1180px)/2))}.top small{color:#a9c8df;text-transform:uppercase;letter-spacing:.1em;font-weight:700}.top h1{margin:5px 0;font-size:clamp(1.35rem,4vw,2rem)}main{max-width:1180px;margin:22px auto;padding:0 14px}.card{background:#fff;border:1px solid #e0e8ee;border-radius:14px;padding:18px;margin-bottom:14px;box-shadow:0 5px 18px #16324a0a}.card h2{margin:0 0 12px;font-size:1.08rem}.button{display:inline-flex;box-sizing:border-box;align-items:center;justify-content:center;min-width:0;min-height:40px;line-height:1.2;border:0;border-radius:8px;padding:9px 12px;background:#087f8c;color:#fff;font-family:inherit;font-size:.92rem;font-weight:700;line-height:1.2;text-decoration:none;cursor:pointer;text-align:center}.button.secondary{background:#eaf0f4;color:#28485a;border:0}.button.danger{background:#fff0ed;color:#a63f2d;border:0}.flash{padding:10px;border-radius:8px;background:#e7f5f2;color:#12695d;margin-bottom:10px}.note{font-size:.9rem;color:#617988}.actions{display:flex;gap:8px;align-items:center;flex-wrap:wrap;margin-bottom:18px}.field-row{display:grid;grid-template-columns:minmax(0,1fr) auto auto auto 40px 40px auto;grid-template-areas:"label label label label label label label" "show required options save up down delete";gap:8px;align-items:center;padding:12px 0;border-top:1px solid #e7edf1;min-width:0}.field-row>*{min-width:0}.field-row .field-label{grid-area:label}.field-row .show-toggle{grid-area:show}.field-row .required-toggle{grid-area:required}.field-row .field-options{grid-area:options;display:flex;align-items:center;gap:10px;flex-wrap:wrap;white-space:normal}.field-row .save-field{grid-area:save;white-space:nowrap}.field-row [data-move=up],.field-row .move-up-slot{grid-area:up}.field-row [data-move=down],.field-row .move-down-slot{grid-area:down}.field-row .delete-field{grid-area:delete}.field-row input[type=text]{display:block;box-sizing:border-box;min-width:0;width:100%;height:40px;padding:8px 10px;border:1px solid #cad8e1;border-radius:8px;font:inherit;font-size:16px}.field-row label{display:flex;align-items:center;gap:6px;white-space:nowrap}.field-row .field-options{display:flex;align-items:center;gap:8px;flex-wrap:wrap;white-space:normal}.field-row label input[type=checkbox]{width:20px;height:20px;margin:0}.field-row button{box-sizing:border-box;min-width:0;min-height:40px;padding:9px 12px;font-family:inherit;font-size:.9rem;font-weight:700;line-height:1.2;text-align:center}.field-row .delete-field{white-space:nowrap}.move-button,.arrow-placeholder{width:40px;height:40px;padding:0;display:inline-flex;align-items:center;justify-content:center}.arrow-placeholder{cursor:default}.add-field{display:grid;grid-template-columns:minmax(0,1fr) auto auto auto;grid-template-areas:"name name name name" "required dropdown checkbox submit";gap:10px;align-items:center;min-width:0}.add-field .field-label{grid-area:name;box-sizing:border-box;width:100%;min-width:0;height:40px;padding:8px 10px;border:1px solid #cad8e1;border-radius:8px;font:inherit;font-size:16px}.add-field .required-option{grid-area:required}.add-field .dropdown-option{grid-area:dropdown}.add-field .checkbox-option{grid-area:checkbox}.add-field label{display:flex;align-items:center;gap:6px;white-space:nowrap;min-width:0}.add-field button{grid-area:submit;min-height:40px;padding:9px 12px;font-family:inherit;font-size:.9rem;font-weight:700;line-height:1.2}.add-field label input{flex:none;width:20px;height:20px}
@media(max-width:700px){main{margin:17px auto;padding:0 12px}.top{padding:20px 16px}.card{padding:16px 12px;border-radius:13px;margin-bottom:14px}.field-row{grid-template-columns:minmax(0,1fr) minmax(0,1fr);grid-template-areas:"label label" "show required" "options options" "save delete" "up down";gap:9px;padding:12px 0}.field-row .field-options{display:grid;grid-template-columns:minmax(0,1fr);gap:8px}.field-row .field-options label{white-space:normal}.field-row .save-field,.field-row .delete-field{width:100%;min-height:40px;padding:8px 6px;white-space:normal}.field-row .move-button,.field-row .arrow-placeholder{justify-self:center}.add-field{grid-template-columns:minmax(0,1fr);grid-template-areas:"name" "required" "dropdown" "checkbox" "submit";gap:10px}.add-field label{white-space:normal;line-height:1.3}.add-field button{width:100%}.actions .button{width:100%;text-align:center}}.field-row.field-editor{border:1px solid #dfe7ed;border-radius:12px;background:#fbfcfd;padding:14px;margin:12px 0;grid-template-areas:"name-caption name-caption name-caption name-caption name-caption name-caption name-caption" "label label label label label label label" "show required options save up down delete";gap:9px}.field-row .field-name-caption{grid-area:name-caption;font-size:.72rem;font-weight:750;letter-spacing:.04em;text-transform:uppercase;color:#718391;margin-bottom:-3px}.field-row .field-label{grid-area:label;height:44px;border-radius:9px}.field-row .show-toggle,.field-row .required-toggle{min-height:36px;padding:7px 9px;border:1px solid #dce5eb;border-radius:8px;background:#fff}.field-row .field-options{grid-area:options;background:#f0f5f8;border:1px solid #e0e8ee;border-radius:9px;padding:5px;gap:7px;white-space:normal}.field-row .field-options label{min-height:34px;padding:6px 8px;border:1px solid #dce5eb;border-radius:7px;background:#fff;white-space:nowrap}.field-row .save-field,.field-row .delete-field{border-radius:8px}.field-row .move-button,.field-row .arrow-placeholder{justify-self:center}
@media(max-width:900px){.field-row.field-editor{grid-template-columns:minmax(0,1fr) minmax(0,1fr);grid-template-areas:"name-caption name-caption" "label label" "show required" "options options" "save delete" "up down";gap:9px;padding:12px}.field-row .field-options{display:flex;flex-wrap:wrap;gap:6px}.field-row .field-options label{padding:6px 7px}.field-row .show-toggle,.field-row .required-toggle{justify-content:flex-start}.field-row .save-field,.field-row .delete-field{width:100%;min-height:42px;padding:8px 7px;white-space:normal}.field-row .move-button,.field-row .arrow-placeholder{justify-self:center}}.field-row.field-editor{grid-template-columns:minmax(110px,1fr) minmax(90px,auto) minmax(120px,auto) minmax(120px,auto) minmax(90px,auto) 40px 40px minmax(120px,auto);grid-template-areas:"name-caption name-caption name-caption name-caption name-caption name-caption name-caption name-caption" "label label label label label label label label" "show required options options save up down delete";gap:9px}.field-row .field-options{background:transparent;border:0;border-radius:0;padding:0;gap:10px;justify-content:flex-start}.field-row .field-options label{flex:0 1 auto;min-width:110px;justify-content:center}.field-row .save-field{min-width:90px}.field-row .delete-field{min-width:120px}
@media(max-width:900px){.field-row.field-editor{grid-template-columns:minmax(0,1fr) minmax(0,1fr);grid-template-areas:"name-caption name-caption" "label label" "show required" "options options" "save delete" "up down"}.field-row .field-options{display:flex;flex-direction:column;align-items:stretch;gap:8px}.field-row .field-options label{width:100%;justify-content:flex-start;min-height:40px}.field-row .save-field,.field-row .delete-field{min-width:0}}
.field-row.field-editor{grid-template-columns:repeat(4,minmax(0,1fr));grid-template-areas:"name-caption name-caption name-caption name-caption" "label label label label" "show required dropdown checkbox" "save up down delete";gap:9px}.field-row .show-toggle{grid-area:show}.field-row .required-toggle{grid-area:required}.field-row .dropdown-toggle{grid-area:dropdown}.field-row .checkbox-toggle{grid-area:checkbox}.field-row .show-toggle,.field-row .required-toggle,.field-row .dropdown-toggle,.field-row .checkbox-toggle{display:flex;align-items:center;justify-content:center;gap:8px;width:100%;min-width:0;min-height:44px;padding:8px;border:1px solid #dce5eb;border-radius:8px;background:#fff;white-space:nowrap}.field-row .save-field{grid-area:save;justify-self:start}.field-row [data-move=up],.field-row .move-up-slot{grid-area:up}.field-row [data-move=down],.field-row .move-down-slot{grid-area:down}.field-row .delete-field{grid-area:delete;justify-self:start}.field-row .move-button,.field-row .arrow-placeholder{justify-self:center}
@media(max-width:900px){.field-row.field-editor{grid-template-columns:repeat(2,minmax(0,1fr));grid-template-areas:"name-caption name-caption" "label label" "show required" "dropdown checkbox" "save delete" "up down";gap:9px}.field-row .show-toggle,.field-row .required-toggle,.field-row .dropdown-toggle,.field-row .checkbox-toggle{min-height:44px}.field-row .save-field,.field-row .delete-field{width:100%;min-width:0;justify-self:stretch}.field-row .move-button,.field-row .arrow-placeholder{justify-self:center}}.field-row.field-editor{grid-template-columns:repeat(4,minmax(120px,1fr)) minmax(100px,auto) 40px 40px minmax(130px,auto);grid-template-areas:"name-caption name-caption name-caption name-caption name-caption name-caption name-caption name-caption" "label label label label label label label label" "show required dropdown checkbox save up down delete";gap:9px}.field-row .save-field,.field-row .delete-field{width:100%;min-width:0;justify-self:stretch}.field-row .move-button,.field-row .arrow-placeholder{justify-self:center}
@media(max-width:900px){.field-row.field-editor{grid-template-columns:repeat(2,minmax(0,1fr));grid-template-areas:"name-caption name-caption" "label label" "show required" "dropdown checkbox" "save delete" "up down";gap:9px}.field-row .save-field,.field-row .delete-field{width:100%;min-width:0;justify-self:stretch}.field-row .move-button,.field-row .arrow-placeholder{justify-self:center}}@media(max-width:900px){.field-row.field-editor{grid-template-columns:repeat(6,minmax(0,1fr));grid-template-areas:"name-caption name-caption name-caption name-caption name-caption name-caption" "label label label label label label" "show show show required required required" "dropdown dropdown dropdown checkbox checkbox checkbox" "save save up down delete delete";gap:8px}.field-row .move-button,.field-row .arrow-placeholder{justify-self:stretch;width:40px;height:44px;padding:0}.field-row .show-toggle,.field-row .required-toggle,.field-row .dropdown-toggle,.field-row .checkbox-toggle{width:100%;min-width:0;min-height:44px;padding:7px;justify-content:center;gap:6px;white-space:nowrap}.field-row .save-field,.field-row .delete-field{width:100%;min-width:0;justify-self:stretch}}</style></head><body><header class="top"><a href="{{ url_for('home') }}" style="display:block;color:inherit;text-decoration:none"><small>IT Inventar · Dokumentation</small><h1>LWL-Felder verwalten</h1></a></header><main>
{% with messages=get_flashed_messages() %}{% if messages %}<div class="flash">{{ messages[0] }}</div>{% endif %}{% endwith %}
<div class="actions"><a class="button secondary" href="{{ url_for('lwl_index') }}">← Zur LWL-Dokumentation</a></div>
<section class="card"><h2>Felder der Kabelverbindung</h2><p class="note">Änderungen an Feldname, Pflicht, Dropdown und Sichtbarkeit gelten für Eingabemaske und CSV-/Excel-Export. Ausgeblendete Felder und ihre vorhandenen Werte bleiben gespeichert. Jedes Feld kann gelöscht werden; dabei werden seine gespeicherten Werte entfernt.</p>
{% for f in fields %}<form class="field-row field-editor" method="post"><input type="hidden" name="action" value="update_field"><input type="hidden" name="field_id" value="{{ f.id }}"><label class="show-toggle"><input type="checkbox" name="enabled" value="1" {% if f.enabled %}checked{% endif %}> Anzeigen</label><label class="field-name-caption" for="lwl-field-{{ f.id }}">Feldname</label><input id="lwl-field-{{ f.id }}" class="field-label" name="label" type="text" value="{{ f.label }}" autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" required><label class="required-toggle"><input type="checkbox" name="required" value="1" {% if f.required %}checked{% endif %}> Pflicht</label><label class="dropdown-toggle"><input type="checkbox" name="remember_values" value="1" {% if f.remember_values %}checked{% endif %} {% if f.input_type=='checkbox' %}disabled{% endif %}> Dropdown</label><label class="checkbox-toggle"><input type="checkbox" name="input_type" value="checkbox" {% if f.input_type=='checkbox' %}checked{% endif %} {% if f.field_key=='completed' %}disabled{% endif %}> Checkbox</label><button class="button save-field" type="submit">Speichern</button>{% if loop.first %}<button class="button secondary arrow-placeholder move-up-slot" type="button" disabled aria-hidden="true"></button>{% else %}<button class="button secondary move-button" data-move="up" type="submit" name="move" value="up" aria-label="Feld nach oben">↑</button>{% endif %}{% if loop.last %}<button class="button secondary arrow-placeholder move-down-slot" type="button" disabled aria-hidden="true"></button>{% else %}<button class="button secondary move-button" data-move="down" type="submit" name="move" value="down" aria-label="Feld nach unten">↓</button>{% endif %}<button class="button danger delete-field" type="submit" name="delete_field" value="1" formnovalidate onclick="return confirm('Dieses Feld und seine gespeicherten Werte löschen?')">Feld löschen</button></form>{% endfor %}
</section>
<section class="card"><h2>Feld hinzufügen</h2><form class="add-field" method="post"><input type="hidden" name="action" value="add_field"><input class="field-label" type="text" name="label" placeholder="z. B. Muffe / Spleißpunkt" autocomplete="off" autocorrect="on" autocapitalize="sentences" spellcheck="true" required><label class="required-option"><input type="checkbox" name="required" value="1"> Pflichtfeld</label><label class="dropdown-option"><input type="checkbox" name="remember_values" value="1"> Dropdown (mit bisherigen Werten)</label><label class="checkbox-option"><input type="checkbox" name="input_type" value="checkbox"> Checkbox</label><button class="button" type="submit">Hinzufügen</button></form></section>
</main></body></html>'''


@app.route("/lwl/fields", methods=["GET", "POST"])
def lwl_manage_fields():
    conn = db()
    if request.method == "POST":
        action = request.form.get("action", "")
        if action == "add_field":
            label = request.form.get("label", "").strip()
            if label:
                slug = re.sub(r"[^a-z0-9]+", "_", label.casefold()).strip("_") or "feld"
                base_key = "custom_" + slug
                field_key = base_key
                suffix = 2
                while conn.execute("SELECT 1 FROM lwl_fields WHERE field_key=?", (field_key,)).fetchone():
                    field_key = base_key + "_" + str(suffix)
                    suffix += 1
                position = conn.execute("SELECT COALESCE(MAX(position),-1)+1 FROM lwl_fields").fetchone()[0]
                input_type = "checkbox" if request.form.get("input_type") == "checkbox" else "text"
                remember_values = 1 if input_type == "text" and request.form.get("remember_values") == "1" else 0
                conn.execute(
                    "INSERT INTO lwl_fields (field_key,label,required,enabled,position,is_custom,remember_values,input_type) VALUES (?,?,?,1,?,1,?,?)",
                    (field_key,label,1 if request.form.get("required") else 0,position,remember_values,input_type),
                )
                conn.commit()
                flash("LWL-Feld hinzugefügt.")
        elif action == "update_field":
            field_id = request.form.get("field_id", "").strip()
            label = request.form.get("label", "").strip()
            field = conn.execute("SELECT * FROM lwl_fields WHERE id=?", (field_id,)).fetchone() if field_id.isdigit() else None
            if field and request.form.get("delete_field"):
                field_key = field["field_key"]
                base_keys = {key for key, _ in LWL_COLUMNS}
                if field_key in base_keys:
                    if field_key == "completed":
                        conn.execute("UPDATE lwl_connections SET completed=0")
                    else:
                        conn.execute("UPDATE lwl_connections SET " + field_key + "=''")
                else:
                    for record in conn.execute("SELECT id,custom_data FROM lwl_connections").fetchall():
                        try:
                            custom_values = json.loads(record["custom_data"] or "{}")
                        except (TypeError, ValueError):
                            custom_values = {}
                        if isinstance(custom_values, dict) and field_key in custom_values:
                            custom_values.pop(field_key, None)
                            conn.execute(
                                "UPDATE lwl_connections SET custom_data=? WHERE id=?",
                                (json.dumps(custom_values, ensure_ascii=False),record["id"]),
                            )
                conn.execute("DELETE FROM lwl_fields WHERE id=?", (field_id,))
                ordered = [row["id"] for row in conn.execute("SELECT id FROM lwl_fields ORDER BY position,id").fetchall()]
                for position, ordered_id in enumerate(ordered):
                    conn.execute("UPDATE lwl_fields SET position=? WHERE id=?", (position,ordered_id))
                conn.commit()
                flash("LWL-Feld und seine gespeicherten Werte gelöscht.")
            elif field and label:
                enabled = 1 if request.form.get("enabled") == "1" else 0
                required = 1 if enabled and request.form.get("required") == "1" else 0
                input_type = "checkbox" if request.form.get("input_type") == "checkbox" or field["field_key"] == "completed" else "text"
                remember_values = 1 if input_type == "text" and enabled and request.form.get("remember_values") == "1" else 0
                conn.execute(
                    "UPDATE lwl_fields SET label=?,enabled=?,required=?,remember_values=?,input_type=? WHERE id=?",
                    (label,enabled,required,remember_values,input_type,field_id),
                )
                move = request.form.get("move", "")
                if move in ("up","down"):
                    ordered = [row["id"] for row in conn.execute("SELECT id FROM lwl_fields ORDER BY position,id").fetchall()]
                    current_index = ordered.index(int(field_id))
                    target_index = current_index - 1 if move == "up" else current_index + 1
                    if 0 <= target_index < len(ordered):
                        ordered[current_index], ordered[target_index] = ordered[target_index], ordered[current_index]
                    for position, ordered_id in enumerate(ordered):
                        conn.execute("UPDATE lwl_fields SET position=? WHERE id=?", (position,ordered_id))
                conn.commit()
                flash("LWL-Feld gespeichert." if not move else ("LWL-Feld nach oben verschoben." if move == "up" else "LWL-Feld nach unten verschoben."))
        conn.close()
        return redirect(url_for("lwl_manage_fields"))
    fields = get_lwl_fields(conn)
    conn.close()
    return render_template_string(LWL_FIELDS_PAGE, fields=fields)


def lwl_return(job_id=None, q=""):
    return redirect(url_for("lwl_index", job_id=job_id, q=q or None))


@app.get("/lwl")
def lwl_index():
    conn = db()
    all_field_configs = get_lwl_fields(conn)
    field_configs = [field for field in all_field_configs if field["enabled"]]
    lwl_columns = [(field["field_key"], field["label"]) for field in field_configs]
    lwl_remember_keys = {field["field_key"] for field in field_configs if field["remember_values"] and field["input_type"] != "checkbox" and field["field_key"] != "completed"}
    lwl_checkbox_keys = {field["field_key"] for field in field_configs if field["input_type"] == "checkbox"}
    lwl_suggestions = get_lwl_field_suggestions(conn, field_configs)
    lwl_field_keys = {field["field_key"] for field in field_configs}
    lwl_required_keys = {field["field_key"] for field in field_configs if field["required"]}
    lwl_labels = {field["field_key"]: field["label"] for field in field_configs}
    query = request.args.get("q", "").strip()
    selected_id = request.args.get("job_id", "").strip()
    params = []
    where = ""
    if query:
        where = "WHERE j.start_date LIKE ? OR EXISTS (SELECT 1 FROM lwl_connections c WHERE c.job_id=j.id AND c.place LIKE ?)"
        params = ["%" + query + "%", "%" + query + "%"]
    jobs = conn.execute(
        "SELECT j.*, COUNT(c.id) AS connection_count "
        "FROM lwl_jobs j LEFT JOIN lwl_connections c ON c.job_id=j.id "
        + where + " GROUP BY j.id ORDER BY j.start_date DESC,j.id DESC",
        params,
    ).fetchall()
    job = conn.execute("SELECT * FROM lwl_jobs WHERE id=?", (selected_id,)).fetchone() if selected_id.isdigit() else None
    if selected_id.isdigit() and not job:
        conn.close()
        abort(404)
    connections = []
    editing = None
    if job:
        raw_connections = conn.execute(
            "SELECT * FROM lwl_connections WHERE job_id=? ORDER BY place COLLATE NOCASE,id",
            (job["id"],),
        ).fetchall()
        connections = [lwl_record_dict(row) for row in raw_connections]
        edit_id = request.args.get("edit_id", "").strip()
        edit_row = conn.execute(
            "SELECT * FROM lwl_connections WHERE id=? AND job_id=?",
            (edit_id, job["id"]),
        ).fetchone() if edit_id.isdigit() else None
        editing = lwl_record_dict(edit_row) if edit_row else None
    job_items = []
    for row in jobs:
        item = dict(row)
        addresses = conn.execute(
            "SELECT DISTINCT place FROM lwl_connections WHERE job_id=? AND trim(place)<>'' ORDER BY place COLLATE NOCASE",
            (row["id"],),
        ).fetchall()
        item["address_summary"] = " · ".join(address["place"] for address in addresses[:3])
        if len(addresses) > 3:
            item["address_summary"] += " · …"
        job_items.append(item)
    conn.close()
    return render_template_string(
        LWL_PAGE,
        jobs=job_items,
        job=job,
        connections=connections,
        editing=editing,
        lwl_columns=lwl_columns,
        lwl_field_keys=lwl_field_keys,
        lwl_required_keys=lwl_required_keys,
        lwl_labels=lwl_labels,
        lwl_remember_keys=lwl_remember_keys,
        lwl_checkbox_keys=lwl_checkbox_keys,
        lwl_suggestions=lwl_suggestions,
        q=query,
        today=date.today().isoformat(),
    )


@app.post("/lwl/jobs/create")
def lwl_job_create():
    start_date = request.form.get("start_date", "").strip()
    try:
        date.fromisoformat(start_date)
    except ValueError:
        flash("Bitte ein gültiges Startdatum auswählen.")
        return lwl_return()
    conn = db()
    cursor = conn.execute("INSERT INTO lwl_jobs (start_date) VALUES (?)", (start_date,))
    conn.commit()
    job_id = cursor.lastrowid
    conn.close()
    return lwl_return(job_id)


@app.post("/lwl/jobs/<int:job_id>/delete")
def lwl_job_delete(job_id):
    conn = db()
    conn.execute("DELETE FROM lwl_connections WHERE job_id=?", (job_id,))
    conn.execute("DELETE FROM lwl_jobs WHERE id=?", (job_id,))
    conn.commit()
    conn.close()
    flash("LWL-Vorgang und die zugehörigen Kabelverbindungen wurden gelöscht.")
    return lwl_return()


def lwl_connection_values(field_configs):
    values = {}
    for field in field_configs:
        key = field["field_key"]
        if key == "completed":
            values[key] = "1" if request.form.get("completed") == "1" else ""
            continue
        if field["input_type"] == "checkbox":
            values[key] = "1" if request.form.get(key) == "1" else ""
        elif field["remember_values"]:
            choice = request.form.get(key + "_choice", "").strip()
            values[key] = request.form.get(key + "_new", "").strip() if choice == "__new__" else choice
        else:
            values[key] = request.form.get(key, "").strip()
    completed = 1 if any(field["field_key"] == "completed" for field in field_configs) and request.form.get("completed") == "1" else 0
    missing = [
        field["label"]
        for field in field_configs
        if field["required"] and not values.get(field["field_key"], "")
    ]
    return values, completed, missing


@app.post("/lwl/connections/add")
def lwl_connection_add():
    job_id = request.form.get("job_id", "").strip()
    if not job_id.isdigit():
        flash("Bitte zuerst einen LWL-Vorgang auswählen.")
        return lwl_return()
    conn = db()
    if not conn.execute("SELECT 1 FROM lwl_jobs WHERE id=?", (job_id,)).fetchone():
        conn.close()
        abort(404)
    field_configs = get_lwl_fields(conn, enabled_only=True)
    values, completed, missing = lwl_connection_values(field_configs)
    if missing:
        conn.close()
        flash("Bitte die Pflichtfelder ausfüllen: " + ", ".join(sorted(set(missing))))
        return lwl_return(int(job_id))
    base_keys = {key for key, label in LWL_COLUMNS if key != "completed"}
    base_values = {key: values.get(key, "") for key in base_keys}
    custom_values = {
        key: value for key, value in values.items()
        if key not in base_keys and key != "completed"
    }
    conn.execute(
        "INSERT INTO lwl_connections (job_id,place,dv_kvz,from_point,patchfield_from,fiber_port,to_point,patchfield_to,fiber_to,completed,comment,custom_data) "
        "VALUES (?,?,?,?,?,?,?,?,?,?,?,?)",
        (job_id, base_values.get("place", ""), base_values.get("dv_kvz", ""),
         base_values.get("from_point", ""), base_values.get("patchfield_from", ""),
         base_values.get("fiber_port", ""), base_values.get("to_point", ""),
         base_values.get("patchfield_to", ""), base_values.get("fiber_to", ""),
         completed, base_values.get("comment", ""), json.dumps(custom_values, ensure_ascii=False)),
    )
    conn.commit()
    conn.close()
    flash("Kabelverbindung gespeichert.")
    return lwl_return(int(job_id))


@app.post("/lwl/connections/update")
def lwl_connection_update():
    job_id = request.form.get("job_id", "").strip()
    connection_id = request.form.get("connection_id", "").strip()
    if not job_id.isdigit() or not connection_id.isdigit():
        abort(404)
    conn = db()
    existing = conn.execute(
        "SELECT * FROM lwl_connections WHERE id=? AND job_id=?",
        (connection_id, job_id),
    ).fetchone()
    if not existing:
        conn.close()
        abort(404)
    field_configs = get_lwl_fields(conn, enabled_only=True)
    values, completed, missing = lwl_connection_values(field_configs)
    if missing:
        conn.close()
        flash("Bitte die Pflichtfelder ausfüllen: " + ", ".join(sorted(set(missing))))
        return lwl_return(int(job_id))
    base_keys = {key for key, label in LWL_COLUMNS if key != "completed"}
    assignments = []
    params = []
    for key in base_keys:
        if key in values:
            assignments.append(key + "=?")
            params.append(values[key])
    field_keys = {field["field_key"] for field in field_configs}
    if "completed" in field_keys:
        assignments.append("completed=?")
        params.append(completed)
    custom_values = {}
    try:
        custom_values = json.loads(existing["custom_data"] or "{}")
    except (TypeError, ValueError):
        pass
    if not isinstance(custom_values, dict):
        custom_values = {}
    for key, value in values.items():
        if key not in base_keys and key != "completed":
            custom_values[key] = value
    assignments.append("custom_data=?")
    params.append(json.dumps(custom_values, ensure_ascii=False))
    params.extend([connection_id, job_id])
    conn.execute(
        "UPDATE lwl_connections SET " + ",".join(assignments) + " WHERE id=? AND job_id=?",
        params,
    )
    conn.commit()
    conn.close()
    flash("Kabelverbindung aktualisiert.")
    return lwl_return(int(job_id))


@app.post("/lwl/connections/<int:connection_id>/toggle")
def lwl_connection_toggle(connection_id):
    job_id = request.form.get("job_id", "").strip()
    if not job_id.isdigit():
        abort(404)
    conn = db()
    row = conn.execute(
        "SELECT completed FROM lwl_connections WHERE id=? AND job_id=?",
        (connection_id, job_id),
    ).fetchone()
    if not row:
        conn.close()
        abort(404)
    conn.execute(
        "UPDATE lwl_connections SET completed=? WHERE id=? AND job_id=?",
        (0 if row["completed"] else 1, connection_id, job_id),
    )
    conn.commit()
    conn.close()
    return lwl_return(int(job_id))


@app.post("/lwl/connections/<int:connection_id>/delete")
def lwl_connection_delete(connection_id):
    job_id = request.form.get("job_id", "").strip()
    if not job_id.isdigit():
        abort(404)
    conn = db()
    conn.execute("DELETE FROM lwl_connections WHERE id=? AND job_id=?", (connection_id, job_id))
    conn.commit()
    conn.close()
    flash("Kabelverbindung gelöscht.")
    return lwl_return(int(job_id))


def lwl_export_rows(job_id):
    conn = db()
    job = conn.execute("SELECT * FROM lwl_jobs WHERE id=?", (job_id,)).fetchone()
    if not job:
        conn.close()
        abort(404)
    field_configs = get_lwl_fields(conn, enabled_only=True)
    columns = [(field["field_key"], field["label"]) for field in field_configs]
    raw_rows = conn.execute(
        "SELECT * FROM lwl_connections WHERE job_id=? ORDER BY place COLLATE NOCASE,id",
        (job_id,),
    ).fetchall()
    rows = [lwl_record_dict(row) for row in raw_rows]
    checkbox_keys = {field["field_key"] for field in field_configs if field["input_type"] == "checkbox"}
    for row in rows:
        for key in checkbox_keys:
            row[key] = "✓" if row.get(key) else ""
    conn.close()
    return job, rows, columns


@app.get("/lwl/jobs/<int:job_id>/export.csv")
def lwl_export_csv(job_id):
    job, rows, columns = lwl_export_rows(job_id)
    output = io.StringIO(newline="")
    writer = csv.writer(output, delimiter=";")
    writer.writerow([csv_excel_text(label) for _, label in columns])
    for row in rows:
        values = []
        for key, label in columns:
            value = "✓" if key == "completed" and row.get(key) else ("" if key == "completed" else row.get(key, ""))
            values.append(csv_excel_text(value))
        writer.writerow(values)
    filename = f"LWL_Verbindungen_{job['start_date']}_{job['id']}.csv"
    return Response(
        "﻿" + output.getvalue(),
        mimetype="text/csv; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/lwl/jobs/<int:job_id>/export.xlsx")
def lwl_export_xlsx(job_id):
    job, rows, columns = lwl_export_rows(job_id)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "LWL-Verbindungen"
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "A2"
    for column_index, (_, label) in enumerate(columns, 1):
        cell = sheet.cell(row=1, column=column_index, value=label)
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="102B46")
    for row_index, row in enumerate(rows, 2):
        for column_index, (key, label) in enumerate(columns, 1):
            value = "✓" if key == "completed" and row.get(key) else ("" if key == "completed" else row.get(key, ""))
            cell = sheet.cell(row=row_index, column=column_index, value=value)
            cell.data_type = "s"
            cell.number_format = "@"
    last_column = get_column_letter(max(1, len(columns)))
    sheet.auto_filter.ref = f"A1:{last_column}{max(1, len(rows) + 1)}"
    for column_index, (key, label) in enumerate(columns, 1):
        values = [label] + [
            ("✓" if key == "completed" and row.get(key) else ("" if key == "completed" else row.get(key, "")))
            for row in rows
        ]
        width = max((len(str(value or "")) for value in values), default=12)
        sheet.column_dimensions[get_column_letter(column_index)].width = min(max(width + 2, 12), 42)
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    filename = f"LWL_Verbindungen_{job['start_date']}_{job['id']}.xlsx"
    return Response(
        output.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.route("/templates", methods=["GET", "POST"])
def manage_templates():
    conn = db()
    if request.method == "POST":
        action = request.form.get("action", "")
        type_id = request.form.get("type_id", "").strip()
        if action == "create_type":
            name = request.form.get("name", "").strip()
            if name:
                try:
                    conn.execute("INSERT INTO documentation_types (name) VALUES (?)", (name,))
                    conn.commit()
                    from flask import flash
                    flash("Dokumentationsvorlage angelegt. Füge jetzt die gewünschten Felder hinzu.")
                except sqlite3.IntegrityError:
                    from flask import flash
                    flash("Diese Dokumentationsart gibt es bereits.")
        elif action == "add_field" and type_id.isdigit():
            label = request.form.get("label", "").strip()
            if label:
                slug = re.sub(r"[^a-z0-9]+", "_", label.lower()).strip("_") or "feld"
                field_key = "custom_" + slug
                existing = conn.execute("SELECT 1 FROM documentation_fields WHERE type_id=? AND field_key=?", (type_id, field_key)).fetchone()
                suffix = 2
                while existing:
                    field_key = "custom_" + slug + "_" + str(suffix)
                    existing = conn.execute("SELECT 1 FROM documentation_fields WHERE type_id=? AND field_key=?", (type_id, field_key)).fetchone()
                    suffix += 1
                position = conn.execute("SELECT COALESCE(MAX(position),-1)+1 FROM documentation_fields WHERE type_id=?", (type_id,)).fetchone()[0]
                input_type = "checkbox" if request.form.get("input_type") == "checkbox" else "text"
                remember_values = 1 if input_type == "text" and request.form.get("remember_values") else 0
                conn.execute("INSERT INTO documentation_fields (type_id,field_key,label,required,enabled,position,is_custom,remember_values,input_type) VALUES (?,?,?,?,1,?,1,?,?)", (type_id,field_key,label,1 if request.form.get("required") else 0,position,remember_values,input_type))
                conn.commit()
                from flask import flash
                flash("Feld hinzugefügt.")
        elif action == "update_field":
            field_id = request.form.get("field_id", "").strip()
            label = request.form.get("label", "").strip()
            move = request.form.get("move", "")
            field = conn.execute("SELECT id,field_key,is_custom,input_type FROM documentation_fields WHERE id=? AND type_id=?", (field_id,type_id)).fetchone() if field_id.isdigit() else None
            if field and request.form.get("delete_field"):
                field_key = field["field_key"]
                if field["is_custom"]:
                    for record in conn.execute("SELECT id,custom_data FROM access_points WHERE doc_type_id=?", (type_id,)).fetchall():
                        try:
                            custom_values = json.loads(record["custom_data"] or "{}")
                        except (TypeError, ValueError):
                            custom_values = {}
                        if field_key in custom_values:
                            custom_values.pop(field_key, None)
                            conn.execute("UPDATE access_points SET custom_data=? WHERE id=?", (json.dumps(custom_values,ensure_ascii=False),record["id"]))
                elif field_key in {key for key,_ in FIELDS}:
                    conn.execute("UPDATE access_points SET " + field_key + "='' WHERE doc_type_id=?", (type_id,))
                    if field_key == "ap_model":
                        conn.execute("UPDATE sites SET default_ap_model=''")
                conn.execute("DELETE FROM site_field_defaults WHERE type_id=? AND field_key=?", (type_id,field_key))
                conn.execute("DELETE FROM documentation_fields WHERE id=?", (field_id,))
                ordered = [row["id"] for row in conn.execute("SELECT id FROM documentation_fields WHERE type_id=? ORDER BY position,id", (type_id,)).fetchall()]
                for position, ordered_id in enumerate(ordered):
                    conn.execute("UPDATE documentation_fields SET position=? WHERE id=?", (position,ordered_id))
                conn.commit()
                from flask import flash
                flash("Feld und gespeicherte Werte gelöscht.")
            elif field and label:
                input_type = "checkbox" if request.form.get("input_type") == "checkbox" else "text"
                remember_values = 1 if input_type == "text" and request.form.get("remember_values") else 0
                conn.execute("UPDATE documentation_fields SET label=?, required=?, enabled=?, remember_values=?, input_type=? WHERE id=?", (label,1 if request.form.get("required") else 0,1 if request.form.get("enabled") else 0,remember_values,input_type,field_id))
                if move in ("up","down"):
                    ordered = [row["id"] for row in conn.execute("SELECT id FROM documentation_fields WHERE type_id=? ORDER BY position,id", (type_id,)).fetchall()]
                    index = ordered.index(int(field_id))
                    target = index - 1 if move == "up" else index + 1
                    if 0 <= target < len(ordered):
                        ordered[index], ordered[target] = ordered[target], ordered[index]
                    for position, ordered_id in enumerate(ordered):
                        conn.execute("UPDATE documentation_fields SET position=? WHERE id=?", (position,ordered_id))
                conn.commit()
                from flask import flash
                flash("Feld nach oben verschoben." if move == "up" else ("Feld nach unten verschoben." if move == "down" else "Feld gespeichert."))
        elif action == "delete_type" and type_id.isdigit():
            doc_type = conn.execute("SELECT name FROM documentation_types WHERE id=?", (type_id,)).fetchone()
            if doc_type and doc_type["name"] != "Access Point":
                conn.execute("DELETE FROM access_points WHERE doc_type_id=?", (type_id,))
                conn.execute("DELETE FROM site_field_defaults WHERE type_id=?", (type_id,))
                conn.execute("DELETE FROM documentation_fields WHERE type_id=?", (type_id,))
                conn.execute("DELETE FROM documentation_types WHERE id=?", (type_id,))
                conn.commit()
                if str(session.get("documentation_type_id")) == type_id:
                    session.pop("documentation_type_id", None)
                from flask import flash
                flash("Dokumentationsvorlage und alle zugehörigen Einträge gelöscht.")
            else:
                from flask import flash
                flash("Die Access-Point-Vorlage kann nicht gelöscht werden.")
        conn.close()
        return redirect(url_for("manage_templates", type_id=type_id or request.args.get("type_id", "")))
    types = sorted(
        get_types(conn),
        key=lambda doc_type: (doc_type["name"] == "Altgeräte-Rücknahme", doc_type["name"].casefold()),
    )
    selected_id = request.args.get("type_id", "").strip()
    selected = conn.execute("SELECT * FROM documentation_types WHERE id=?", (selected_id,)).fetchone() if selected_id.isdigit() else None
    if not selected and types:
        selected = types[0]
    fields = conn.execute("SELECT * FROM documentation_fields WHERE type_id=? ORDER BY position,id", (selected["id"],)).fetchall() if selected else []
    type_counts = {row["doc_type_id"]: row["total"] for row in conn.execute("SELECT doc_type_id,COUNT(*) AS total FROM access_points GROUP BY doc_type_id")}
    conn.close()
    return render_template_string(r'''<!doctype html><html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Vorlagen verwalten</title><style>*{box-sizing:border-box}body{font-family:-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;background:#f2f6f9;color:#172b3a;margin:0}main{max-width:1180px;margin:22px auto;padding:0 14px}.card{background:white;border:1px solid #e0e8ee;border-radius:14px;padding:18px;margin-bottom:14px}h1{font-size:1.4rem}.field{display:grid;grid-template-columns:minmax(0,1fr) auto auto auto 40px 40px auto;grid-template-areas:"label label label label label label label" "show required options save up down delete";gap:8px;align-items:center;padding:12px 0;border-top:1px solid #e7edf1}.field-editor{min-width:0}.field-editor .field-label{grid-area:label;width:100%}.field-editor .show-toggle{grid-area:show}.field-editor .required-toggle{grid-area:required}.field-editor .field-options{grid-area:options;display:flex;align-items:center;gap:10px;flex-wrap:wrap;white-space:normal}.field-editor .save-field{grid-area:save;white-space:nowrap}.field-editor [data-move=up],.field-editor .move-up-slot{grid-area:up}.field-editor [data-move=down],.field-editor .move-down-slot{grid-area:down}.field-editor .delete-field{grid-area:delete}.field input[type=text],.field input[type=number]{display:block;box-sizing:border-box;min-width:0;width:100%;height:40px;padding:8px 10px;border:1px solid #cad8e1;border-radius:8px;font:inherit;font-size:16px}.btn{display:inline-flex;box-sizing:border-box;align-items:center;justify-content:center;min-width:0;min-height:40px;line-height:1.2;padding:9px 12px;border:0;border-radius:8px;background:#087f8c;color:white;font:inherit;font-weight:700;text-decoration:none;cursor:pointer;text-align:center}.secondary{background:#eaf0f4;color:#28485a}.selected{background:#087f8c;color:#fff}.danger{background:#fff0ed;color:#a63f2d}.delete-field{white-space:nowrap}.move-button,.arrow-placeholder{width:40px;height:40px;padding:0;display:inline-flex;align-items:center;justify-content:center}.delete-template{margin-top:18px;padding-top:14px;border-top:1px solid #e7edf1}.row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}.row>input:not([type=hidden]){box-sizing:border-box;min-width:0;height:40px;flex:1 1 12rem;padding:8px 10px;border:1px solid #cad8e1;border-radius:8px;font:inherit;font-size:16px}.field{min-width:0}.field-options{display:flex;align-items:center;gap:8px;flex-wrap:wrap;white-space:normal}.field-options label{display:flex;align-items:center;gap:5px;white-space:nowrap}.note{color:#617988;font-size:.9rem}.flash{background:#e7f5f2;padding:10px;border-radius:8px;margin-bottom:10px}@media(max-width:700px){.row>input:not([type=hidden]){flex-basis:100%}.row>button{width:100%}.field-editor{grid-template-columns:minmax(0,1fr) minmax(0,1fr);grid-template-areas:"label label" "show required" "options options" "save delete" "up down";gap:9px;padding:12px 0}.field-editor .field-options{display:grid;grid-template-columns:minmax(0,1fr);gap:8px}.field-editor .field-options label{white-space:normal}.field-editor .save-field,.field-editor .delete-field{width:100%;min-height:40px;padding:8px 6px;white-space:normal}.field-editor .move-button,.field-editor .arrow-placeholder{justify-self:center}.add-field{display:grid;grid-template-columns:minmax(0,1fr);grid-template-areas:"name" "required" "dropdown" "checkbox" "submit";gap:10px}.add-field .field-label{grid-area:name;width:100%}.add-field .required-option{grid-area:required}.add-field .dropdown-option{grid-area:dropdown}.add-field .checkbox-option{grid-area:checkbox}.add-field label{white-space:normal;line-height:1.3}.add-field button{grid-area:submit;width:100%}}.field-editor{border:1px solid #dfe7ed;border-radius:12px;background:#fbfcfd;padding:14px;margin:12px 0;grid-template-areas:"name-caption name-caption name-caption name-caption name-caption name-caption name-caption" "label label label label label label label" "show required options save up down delete";gap:9px}.field-editor .field-name-caption{grid-area:name-caption;font-size:.72rem;font-weight:750;letter-spacing:.04em;text-transform:uppercase;color:#718391;margin-bottom:-3px}.field-editor .field-label{grid-area:label;height:44px;border-radius:9px}.field-editor .show-toggle,.field-editor .required-toggle{min-height:36px;padding:7px 9px;border:1px solid #dce5eb;border-radius:8px;background:#fff}.field-editor .field-options{background:#f0f5f8;border:1px solid #e0e8ee;border-radius:9px;padding:5px;gap:7px}.field-editor .field-options label{min-height:34px;padding:6px 8px;border:1px solid #dce5eb;border-radius:7px;background:#fff}.field-editor .save-field,.field-editor .delete-field{border-radius:8px}.field-editor .move-button,.field-editor .arrow-placeholder{justify-self:center}
@media(max-width:900px){.field-editor{grid-template-columns:minmax(0,1fr) minmax(0,1fr);grid-template-areas:"name-caption name-caption" "label label" "show required" "options options" "save delete" "up down";gap:9px;padding:12px}.field-editor .field-options{display:flex;flex-wrap:wrap;gap:6px}.field-editor .field-options label{white-space:nowrap;padding:6px 7px}.field-editor .show-toggle,.field-editor .required-toggle{justify-content:flex-start}.field-editor .save-field,.field-editor .delete-field{width:100%;min-height:42px;padding:8px 7px;white-space:normal}.field-editor .move-button,.field-editor .arrow-placeholder{justify-self:center}.add-field{grid-template-columns:minmax(0,1fr);grid-template-areas:"name" "required" "dropdown" "checkbox" "submit";gap:10px}.add-field label{white-space:normal;line-height:1.3}.add-field button{width:100%}}.field-editor{grid-template-columns:minmax(110px,1fr) minmax(90px,auto) minmax(120px,auto) minmax(120px,auto) minmax(90px,auto) 40px 40px minmax(120px,auto);grid-template-areas:"name-caption name-caption name-caption name-caption name-caption name-caption name-caption name-caption" "label label label label label label label label" "show required options options save up down delete";gap:9px}.field-editor .field-options{background:transparent;border:0;border-radius:0;padding:0;gap:10px;justify-content:flex-start}.field-editor .field-options label{flex:0 1 auto;min-width:110px;justify-content:center}.field-editor .save-field{min-width:90px}.field-editor .delete-field{min-width:120px}
@media(max-width:900px){.field-editor{grid-template-columns:minmax(0,1fr) minmax(0,1fr);grid-template-areas:"name-caption name-caption" "label label" "show required" "options options" "save delete" "up down"}.field-editor .field-options{display:flex;flex-direction:column;align-items:stretch;gap:8px}.field-editor .field-options label{width:100%;justify-content:flex-start;min-height:40px}.field-editor .save-field,.field-editor .delete-field{min-width:0}}
.field-editor{grid-template-columns:repeat(4,minmax(0,1fr));grid-template-areas:"name-caption name-caption name-caption name-caption" "label label label label" "show required dropdown checkbox" "save up down delete";gap:9px}.field-editor .show-toggle{grid-area:show}.field-editor .required-toggle{grid-area:required}.field-editor .dropdown-toggle{grid-area:dropdown}.field-editor .checkbox-toggle{grid-area:checkbox}.field-editor .show-toggle,.field-editor .required-toggle,.field-editor .dropdown-toggle,.field-editor .checkbox-toggle{display:flex;align-items:center;justify-content:center;gap:8px;width:100%;min-width:0;min-height:44px;padding:8px;border:1px solid #dce5eb;border-radius:8px;background:#fff;white-space:nowrap}.field-editor .save-field{grid-area:save;justify-self:start}.field-editor [data-move=up],.field-editor .move-up-slot{grid-area:up}.field-editor [data-move=down],.field-editor .move-down-slot{grid-area:down}.field-editor .delete-field{grid-area:delete;justify-self:start}.field-editor .move-button,.field-editor .arrow-placeholder{justify-self:center}
@media(max-width:900px){.field-editor{grid-template-columns:repeat(2,minmax(0,1fr));grid-template-areas:"name-caption name-caption" "label label" "show required" "dropdown checkbox" "save delete" "up down";gap:9px}.field-editor .show-toggle,.field-editor .required-toggle,.field-editor .dropdown-toggle,.field-editor .checkbox-toggle{min-height:44px}.field-editor .save-field,.field-editor .delete-field{width:100%;min-width:0;justify-self:stretch}.field-editor .move-button,.field-editor .arrow-placeholder{justify-self:center}.add-field{grid-template-columns:minmax(0,1fr);grid-template-areas:"name" "required" "dropdown" "checkbox" "submit";gap:10px}.add-field label{white-space:normal;line-height:1.3}.add-field button{width:100%}}.field-editor{grid-template-columns:repeat(4,minmax(120px,1fr)) minmax(100px,auto) 40px 40px minmax(130px,auto);grid-template-areas:"name-caption name-caption name-caption name-caption name-caption name-caption name-caption name-caption" "label label label label label label label label" "show required dropdown checkbox save up down delete";gap:9px}.field-editor .save-field,.field-editor .delete-field{width:100%;min-width:0;justify-self:stretch}.field-editor .move-button,.field-editor .arrow-placeholder{justify-self:center}
@media(max-width:900px){.field-editor{grid-template-columns:repeat(2,minmax(0,1fr));grid-template-areas:"name-caption name-caption" "label label" "show required" "dropdown checkbox" "save delete" "up down";gap:9px}.field-editor .save-field,.field-editor .delete-field{width:100%;min-width:0;justify-self:stretch}.field-editor .move-button,.field-editor .arrow-placeholder{justify-self:center}}@media(max-width:900px){.field-editor{grid-template-columns:repeat(6,minmax(0,1fr));grid-template-areas:"name-caption name-caption name-caption name-caption name-caption name-caption" "label label label label label label" "show show show required required required" "dropdown dropdown dropdown checkbox checkbox checkbox" "save save up down delete delete";gap:8px}.field-editor .move-button,.field-editor .arrow-placeholder{justify-self:stretch;width:40px;height:44px;padding:0}.field-editor .show-toggle,.field-editor .required-toggle,.field-editor .dropdown-toggle,.field-editor .checkbox-toggle{width:100%;min-width:0;min-height:44px;padding:7px;justify-content:center;gap:6px;white-space:nowrap}.field-editor .save-field,.field-editor .delete-field{width:100%;min-width:0;justify-self:stretch}}</style></head><body><main><h1>Dokumentationsvorlagen</h1>{% with messages=get_flashed_messages() %}{% if messages %}<div class="flash">{{ messages[0] }}</div>{% endif %}{% endwith %}<p><a class="btn secondary" href="{{ url_for('index') }}">← Zur Erfassung</a></p><section class="card"><h2>Vorlagen auswählen</h2><div class="row">{% for t in types %}<a class="btn {{ 'selected' if selected and selected.id==t.id else 'secondary' }}" href="{{ url_for('manage_templates',type_id=t.id) }}">{{ t.name }} · {{ type_counts.get(t.id,0) }}</a>{% endfor %}</div></section><section class="card"><h2>Neue Dokumentationsart</h2><form autocomplete="off" class="row" method="post"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="hidden" name="action" value="create_type"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" name="name" placeholder="z. B. Datendose" required><button class="btn" type="submit">Vorlage anlegen</button></form><p class="note">Neue Vorlagen starten ohne Felder. So kannst du sie passend zur Dokumentationsart zusammenstellen.</p></section>{% if selected %}<section class="card"><h2>Felder: {{ selected.name }}</h2>{% if fields %}{% for f in fields %}<form autocomplete="off" class="field field-editor" method="post"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="hidden" name="action" value="update_field"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="hidden" name="type_id" value="{{ selected.id }}"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="hidden" name="field_id" value="{{ f.id }}"><label class="show-toggle"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" name="enabled" type="checkbox" value="1" {% if f.enabled %}checked{% endif %}> Anzeigen</label><label class="field-name-caption" for="template-field-{{ f.id }}">Feldname</label><input id="template-field-{{ f.id }}" class="field-label" name="label" type="text" value="{{ f.label }}" autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" required><label class="required-toggle"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" name="required" type="checkbox" value="1" {% if f.required %}checked{% endif %}> Pflicht</label><label class="dropdown-toggle"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" name="remember_values" type="checkbox" value="1" {% if f.remember_values %}checked{% endif %} {% if f.input_type=='checkbox' %}disabled{% endif %}> Dropdown</label><label class="checkbox-toggle"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" name="input_type" type="checkbox" value="checkbox" {% if f.input_type=='checkbox' %}checked{% endif %}> Checkbox</label><button class="btn save-field" type="submit">Speichern</button>{% if not loop.first %}<button class="btn secondary move-button" data-move="up" type="submit" name="move" value="up" aria-label="Feld nach oben">↑</button>{% else %}<button class="btn secondary arrow-placeholder move-up-slot" type="button" disabled aria-hidden="true"></button>{% endif %}{% if not loop.last %}<button class="btn secondary move-button" data-move="down" type="submit" name="move" value="down" aria-label="Feld nach unten">↓</button>{% else %}<button class="btn secondary arrow-placeholder move-down-slot" type="button" disabled aria-hidden="true"></button>{% endif %}<button class="btn danger delete-field" type="submit" name="delete_field" value="1" formnovalidate onclick='return confirm("Dieses Feld und alle gespeicherten Werte aus den zugehörigen Einträgen löschen?")'>Feld löschen</button></form>{% endfor %}{% else %}<p class="note">Noch keine Felder angelegt.</p>{% endif %}<h3>Feld hinzufügen</h3><form autocomplete="off" class="row add-field" method="post"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="hidden" name="action" value="add_field"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="hidden" name="type_id" value="{{ selected.id }}"><input class="field-label" name="label" placeholder="Feldname, z. B. VLAN" autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" required><label class="required-option"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="checkbox" name="required" value="1"> Pflichtfeld</label><label class="dropdown-option"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="checkbox" name="remember_values" value="1"> Dropdown (mit bisherigen Werten)</label><label class="checkbox-option"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="checkbox" name="input_type" value="checkbox"> Checkbox</label><button class="btn" type="submit">Hinzufügen</button></form>{% if selected.name != 'Access Point' %}<div class="delete-template"><p class="note">Das Löschen entfernt auch alle Einträge dieser Vorlage.</p><form autocomplete="off" method="post" onsubmit="return confirm('Diese Dokumentationsvorlage und alle zugehörigen Einträge unwiderruflich löschen?')"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="hidden" name="action" value="delete_type"><input autocomplete="off" autocorrect="off" autocapitalize="off" spellcheck="false" type="hidden" name="type_id" value="{{ selected.id }}"><button class="btn danger" type="submit">Vorlage und Einträge löschen</button></form></div>{% endif %}</section>{% endif %}</main></body></html>''', types=types, selected=selected, fields=fields, type_counts=type_counts)

HOME_PAGE = r'''<!doctype html>
<html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover"><meta name="theme-color" content="#102b46"><meta name="format-detection" content="telephone=no"><title>Dokumentation</title>
<style>
:root{font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#172b3a;background:#f2f6f9}*{box-sizing:border-box}body{margin:0}.top{background:#102b46;color:#fff;padding:24px max(20px,calc((100% - 900px)/2))}.top small{color:#a9c8df;letter-spacing:.12em;text-transform:uppercase;font-weight:700}.top h1{margin:6px 0 0;font-size:clamp(1.6rem,5vw,2.2rem)}.top p{margin:7px 0 0;color:#d1e2ef}main{max-width:900px;margin:26px auto;padding:0 18px}.card{background:#fff;border:1px solid #e0e8ee;border-radius:16px;padding:22px;box-shadow:0 5px 18px #16324a0a}.card h2{margin:0 0 8px;font-size:1.2rem}.muted{margin:0 0 18px;color:#617988}.choices{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}.choice{display:flex;min-height:112px;flex-direction:column;justify-content:center;gap:7px;padding:20px;border-radius:12px;background:#087f8c;color:#fff;text-decoration:none;font-weight:700;border:2px solid #087f8c;transition:background .15s,border-color .15s}.choice strong{font-size:1.15rem}.choice span{font-size:.92rem;font-weight:500;line-height:1.4;color:#e5f6f6}.choice:hover{background:#076f7a;border-color:#076f7a}.choice:focus-visible{outline:3px solid #73c5cc;outline-offset:3px}@media(max-width:600px){.top{padding:20px 16px}main{margin:18px auto;padding:0 12px}.card{padding:16px}.choices{grid-template-columns:1fr;gap:10px}.choice{min-height:76px;padding:16px}.choice strong{font-size:1.05rem}}
</style></head><body><header class="top"><a href="{{ url_for('home') }}" style="display:block;color:inherit;text-decoration:none"><small>IT Inventar · Dokumentation</small><h1>Dokumentation</h1><p>Bitte den Dokumentationsbereich auswählen.</p></a></header><main><section class="card"><h2>Was möchtest du dokumentieren?</h2><p class="muted">Wähle den passenden Bereich aus.</p><div class="choices"><a class="choice" href="{{ url_for('index') }}"><strong>Gerätedokumentation</strong><span>Geräte an einem Standort erfassen und verwalten</span></a><a class="choice" href="{{ url_for('network_home') }}"><strong>Netzdokumentation</strong><span>Netzverbindungen und weitere Netzdaten dokumentieren</span></a></div></section></main></body></html>'''


@app.get("/")
def home():
    conn = db()
    conn.close()
    return render_template_string(HOME_PAGE)



NETDOC_PAGE = r'''<!doctype html>
<html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover"><meta name="theme-color" content="#102b46"><title>Netzdokumentation</title>
<style>
:root{font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#172b3a;background:#f2f6f9}*{box-sizing:border-box}body{margin:0}.top{background:#102b46;color:#fff;padding:24px max(20px,calc((100% - 900px)/2))}.top a{display:block;color:inherit;text-decoration:none}.top small{color:#a9c8df;letter-spacing:.12em;text-transform:uppercase;font-weight:700}.top h1{margin:6px 0 0;font-size:clamp(1.6rem,5vw,2.2rem)}.top p{margin:7px 0 0;color:#d1e2ef}main{max-width:900px;margin:26px auto;padding:0 18px}.card{background:#fff;border:1px solid #e0e8ee;border-radius:16px;padding:22px;box-shadow:0 5px 18px #16324a0a}.card h2{margin:0 0 14px;font-size:1.2rem}.picker{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:12px;align-items:center}.picker select{width:100%;min-width:0;height:52px;padding:10px 14px;border:1px solid #cad8e1;border-radius:10px;background:#fff;color:#263b4b;font:inherit;font-size:1rem}.button{display:inline-flex;align-items:center;justify-content:center;min-height:52px;padding:10px 18px;border:1px solid #d5e0e7;border-radius:10px;background:#fff;color:#28485a;text-decoration:none;font:inherit;font-weight:700;white-space:nowrap}.button:hover{background:#f5f8fa}.flash{padding:10px 12px;border-radius:8px;background:#e7f5f2;color:#12695d;margin-bottom:12px}@media(max-width:600px){.top{padding:20px 16px}main{margin:18px auto;padding:0 12px}.card{padding:16px}.picker{grid-template-columns:minmax(0,1fr);gap:10px}.picker select,.picker .button{width:100%;height:48px;min-height:48px}}
</style></head><body><header class="top"><a href="{{ url_for('home') }}"><small>IT Inventar · Dokumentation</small><h1>Netzdokumentation</h1><p>Bitte eine Dokumentationsart auswählen.</p></a></header><main>{% with messages=get_flashed_messages() %}{% if messages %}<div class="flash">{{ messages[0] }}</div>{% endif %}{% endwith %}<section class="card"><h2>Dokumentationsart</h2><form class="picker" method="get" action="{{ url_for('network_home') }}"><select name="type_id" aria-label="Dokumentationsart auswählen" autocomplete="off" onchange="if(this.value)this.form.submit()"><option value="" selected>Vorlage wählen …</option>{% for item in doc_types %}<option value="{{ item.id }}">{{ item.name }}</option>{% endfor %}</select><a class="button" href="{{ url_for('network_manage') }}">Dokumentationsarten verwalten</a></form></section></main></body></html>'''


NETWORK_MANAGE_PAGE = r'''<!doctype html><html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Netzdokumentation verwalten</title>
<style>
:root{font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#172b3a;background:#f2f6f9}*{box-sizing:border-box}body{margin:0}.top{background:#102b46;color:#fff;padding:22px max(18px,calc((100% - 900px)/2))}.top a{color:inherit;text-decoration:none}.top small{color:#a9c8df;font-weight:700;letter-spacing:.1em}.top h1{margin:5px 0;font-size:clamp(1.5rem,5vw,2.1rem)}main{max-width:900px;margin:22px auto;padding:0 16px}.card{background:white;border:1px solid #dfe7ed;border-radius:16px;padding:22px;margin-bottom:14px}.card h2{margin:0 0 14px}.muted{color:#617988}.button{display:inline-flex;align-items:center;justify-content:center;min-height:44px;padding:10px 16px;border:0;border-radius:10px;background:#087f8c;color:white;text-decoration:none;font:inherit;font-weight:700;cursor:pointer}.secondary{background:#eaf0f4;color:#28485a}.danger{background:#fff0ed;color:#a63f2d}.actions{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px}.field{display:grid;grid-template-columns:minmax(0,1fr) auto;gap:12px;align-items:center;padding:12px 0;border-top:1px solid #e7edf1}.input{width:100%;min-width:0;min-height:44px;padding:10px 12px;border:1px solid #cad8e1;border-radius:9px;font:inherit;font-size:16px}.row-actions{display:flex;gap:8px;flex-wrap:wrap}.flash{padding:10px 12px;background:#e7f5f2;color:#12695d;border-radius:8px;margin-bottom:12px}@media(max-width:600px){.top{padding:18px 14px}main{padding:0 12px}.card{padding:16px}.field{grid-template-columns:1fr}.row-actions .button,.actions .button{width:100%}}
</style></head><body><header class="top"><a href="{{ url_for('home') }}"><small>IT Inventar · Netzdokumentation</small><h1>Dokumentationsarten verwalten</h1></a></header><main><div class="actions"><a class="button secondary" href="{{ url_for('network_home') }}">← Zur Netzdokumentation</a></div>{% with messages=get_flashed_messages() %}{% if messages %}<div class="flash">{{ messages[0] }}</div>{% endif %}{% endwith %}
<section class="card"><h2>Neue Dokumentationsart</h2><p class="muted">Lege einen Bereich an und richte danach die Felder für die Erfassung ein.</p><form class="field" method="post"><input type="hidden" name="action" value="create"><input class="input" name="name" maxlength="100" placeholder="Name, z. B. Switches" required autocomplete="off"><button class="button" type="submit">Dokumentationsart anlegen</button></form></section>
<section class="card"><h2>Vorhandene Dokumentationsarten</h2>{% for item in doc_types %}<div class="field"><div><strong>{{ item.name }}</strong>{% if item.kind == 'lwl' %}<div class="muted">Bestehende LWL-Dokumentation</div>{% endif %}</div><div class="row-actions">{% if item.kind == 'lwl' %}<a class="button secondary" href="{{ url_for('lwl_index') }}">Öffnen</a>{% else %}<a class="button secondary" href="{{ url_for('network_fields',type_id=item.id) }}">Felder verwalten</a><a class="button secondary" href="{{ url_for('network_type',type_id=item.id) }}">Öffnen</a><form method="post" onsubmit="return confirm('Dokumentationsart und alle Einträge löschen?')"><input type="hidden" name="action" value="delete"><input type="hidden" name="type_id" value="{{ item.id }}"><button class="button danger" type="submit">Löschen</button></form>{% endif %}</div></div>{% else %}<p class="muted">Noch keine Dokumentationsarten angelegt.</p>{% endfor %}</section></main></body></html>'''


NETWORK_TYPE_PAGE = r'''<!doctype html><html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>{{ doc_type.name }} · Netzdokumentation</title>
<style>
:root{font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#172b3a;background:#f2f6f9}*{box-sizing:border-box}body{margin:0}.top{background:#102b46;color:#fff;padding:22px max(18px,calc((100% - 980px)/2))}.top a{color:inherit;text-decoration:none}.top small{color:#a9c8df;font-weight:700;letter-spacing:.1em}.top h1{margin:5px 0;font-size:clamp(1.5rem,5vw,2.1rem)}main{max-width:980px;margin:22px auto;padding:0 16px}.card{background:white;border:1px solid #dfe7ed;border-radius:16px;padding:22px;margin-bottom:14px}.card h2{margin:0 0 14px}.muted{color:#617988}.button{display:inline-flex;align-items:center;justify-content:center;min-height:44px;padding:10px 16px;border:0;border-radius:10px;background:#087f8c;color:white;text-decoration:none;font:inherit;font-weight:700;cursor:pointer}.secondary{background:#eaf0f4;color:#28485a}.danger{background:#fff0ed;color:#a63f2d}.actions{display:flex;gap:8px;flex-wrap:wrap;margin-bottom:14px}.form-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:14px}.input{width:100%;min-width:0;min-height:46px;padding:10px 12px;border:1px solid #cad8e1;border-radius:9px;font:inherit;font-size:16px}.entry label{display:block;font-weight:700;color:#405d70;margin-bottom:6px}.entry input[type=checkbox]{width:22px;height:22px}.checkbox-entry{display:flex;align-items:center;gap:10px;min-height:46px}.record{padding:14px 0;border-top:1px solid #e7edf1}.record-grid{display:grid;grid-template-columns:repeat(2,minmax(0,1fr));gap:8px 16px}.record-item{overflow-wrap:anywhere}.flash{padding:10px 12px;background:#e7f5f2;color:#12695d;border-radius:8px;margin-bottom:12px}@media(max-width:600px){.top{padding:18px 14px}main{padding:0 12px}.card{padding:16px}.form-grid,.record-grid{grid-template-columns:1fr}.actions .button,.submit{width:100%}}
</style></head><body><header class="top"><a href="{{ url_for('home') }}"><small>IT Inventar · Netzdokumentation</small><h1>{{ doc_type.name }}</h1></a></header><main><div class="actions"><a class="button secondary" href="{{ url_for('network_home') }}">← Zur Netzdokumentation</a><a class="button secondary" href="{{ url_for('network_fields',type_id=doc_type.id) }}">Felder verwalten</a><a class="button secondary" href="{{ url_for('network_export_csv',type_id=doc_type.id) }}">CSV exportieren</a><a class="button secondary" href="{{ url_for('network_export_xlsx',type_id=doc_type.id) }}">Excel exportieren</a></div>{% with messages=get_flashed_messages() %}{% if messages %}<div class="flash">{{ messages[0] }}</div>{% endif %}{% endwith %}
<section class="card"><h2>{{ doc_type.name }} dokumentieren</h2>{% if fields %}<form method="post"><div class="form-grid">{% for field in fields %}<div class="entry">{% if field.input_type == 'checkbox' %}<label for="field-{{ field.field_key }}">{{ field.label }}{% if field.required %} *{% endif %}</label><div class="checkbox-entry"><input id="field-{{ field.field_key }}" type="checkbox" name="{{ field.field_key }}" value="1"></div>{% else %}<label for="field-{{ field.field_key }}">{{ field.label }}{% if field.required %} *{% endif %}</label><input id="field-{{ field.field_key }}" class="input" name="{{ field.field_key }}" type="text" {% if field.required %}required{% endif %} autocomplete="off">{% endif %}</div>{% endfor %}</div><p><button class="button submit" type="submit">Eintrag speichern</button></p></form>{% else %}<p class="muted">Diese Dokumentationsart hat noch keine Felder. Lege sie unter „Felder verwalten“ an.</p>{% endif %}</section>
<section class="card"><h2>Dokumentierte Einträge</h2>{% for record in records %}<article class="record"><div class="record-grid">{% for field in fields_all %}{% set value = record.data.get(field.field_key) %}{% if field.enabled and (value is not none and value != '' and value != false) %}<div class="record-item"><strong>{{ field.label }}:</strong> {% if field.input_type == 'checkbox' %}✓{% else %}{{ value }}{% endif %}</div>{% endif %}{% endfor %}</div><form method="post" onsubmit="return confirm('Diesen Eintrag löschen?')"><input type="hidden" name="action" value="delete_record"><input type="hidden" name="record_id" value="{{ record.id }}"><button class="button danger" type="submit">Eintrag löschen</button></form></article>{% else %}<p class="muted">Noch keine Einträge vorhanden.</p>{% endfor %}</section></main></body></html>'''


NETWORK_FIELDS_PAGE = r'''<!doctype html><html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Felder · {{ doc_type.name }}</title>
<style>
:root{font-family:Inter,-apple-system,BlinkMacSystemFont,"Segoe UI",sans-serif;color:#172b3a;background:#f2f6f9}*{box-sizing:border-box}body{margin:0}.top{background:#102b46;color:#fff;padding:22px max(18px,calc((100% - 1050px)/2))}.top a{color:inherit;text-decoration:none}.top small{color:#a9c8df;font-weight:700;letter-spacing:.1em}.top h1{margin:5px 0;font-size:clamp(1.5rem,5vw,2.1rem)}main{max-width:1050px;margin:22px auto;padding:0 16px}.card{background:white;border:1px solid #dfe7ed;border-radius:16px;padding:22px;margin-bottom:14px}.card h2{margin:0 0 14px}.muted{color:#617988}.button{display:inline-flex;align-items:center;justify-content:center;min-height:42px;padding:9px 14px;border:0;border-radius:9px;background:#087f8c;color:white;text-decoration:none;font:inherit;font-weight:700;cursor:pointer}.secondary{background:#eaf0f4;color:#28485a}.danger{background:#fff0ed;color:#a63f2d}.actions{display:flex;gap:8px;margin-bottom:14px}.field{display:grid;grid-template-columns:minmax(0,1fr) auto auto auto;gap:10px;align-items:center;padding:12px 0;border-top:1px solid #e7edf1}.field-name{width:100%;min-width:0;height:42px;padding:8px 10px;border:1px solid #cad8e1;border-radius:8px;font:inherit;font-size:16px}.setting{display:flex;align-items:center;gap:6px;white-space:nowrap}.setting input{width:20px;height:20px}.add{display:grid;grid-template-columns:minmax(0,1fr) auto auto auto;gap:10px;align-items:center}.flash{padding:10px 12px;background:#e7f5f2;color:#12695d;border-radius:8px;margin-bottom:12px}@media(max-width:760px){.top{padding:18px 14px}main{padding:0 12px}.card{padding:16px}.field{grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}.field-name{grid-column:1/-1}.field .button{width:100%}.add{grid-template-columns:repeat(2,minmax(0,1fr))}.add .field-name{grid-column:1/-1}.actions .button{width:100%}.actions{flex-direction:column}}
</style></head><body><header class="top"><a href="{{ url_for('home') }}"><small>IT Inventar · Netzdokumentation</small><h1>Felder: {{ doc_type.name }}</h1></a></header><main><div class="actions"><a class="button secondary" href="{{ url_for('network_type',type_id=doc_type.id) }}">← Zur Dokumentation</a><a class="button secondary" href="{{ url_for('network_manage') }}">Dokumentationsarten verwalten</a></div>{% with messages=get_flashed_messages() %}{% if messages %}<div class="flash">{{ messages[0] }}</div>{% endif %}{% endwith %}
<section class="card"><h2>Vorhandene Felder</h2><p class="muted">Feldnamen, Sichtbarkeit, Pflicht und Checkbox-Typ lassen sich hier anpassen.</p>{% for field in fields %}<form class="field" method="post"><input type="hidden" name="action" value="update"><input type="hidden" name="field_id" value="{{ field.id }}"><input class="field-name" name="label" value="{{ field.label }}" required><label class="setting"><input type="checkbox" name="enabled" value="1" {% if field.enabled %}checked{% endif %}> Anzeigen</label><label class="setting"><input type="checkbox" name="required" value="1" {% if field.required %}checked{% endif %}> Pflicht</label><label class="setting"><input type="checkbox" name="is_checkbox" value="1" {% if field.input_type == 'checkbox' %}checked{% endif %}> Checkbox</label><button class="button" type="submit">Speichern</button><button class="button danger" name="action" value="delete" onclick="return confirm('Feld und gespeicherte Werte löschen?')">Feld löschen</button></form>{% else %}<p class="muted">Noch keine Felder vorhanden.</p>{% endfor %}</section>
<section class="card"><h2>Feld hinzufügen</h2><form class="add" method="post"><input type="hidden" name="action" value="add"><input class="field-name" name="label" placeholder="Feldname" required><label class="setting"><input type="checkbox" name="required" value="1"> Pflichtfeld</label><label class="setting"><input type="checkbox" name="is_checkbox" value="1"> Checkbox</label><button class="button" type="submit">Hinzufügen</button></form></section></main></body></html>'''


@app.get("/network/manage")
@app.post("/network/manage")
def network_manage():
    conn = db()
    if request.method == "POST":
        action = request.form.get("action")
        if action == "create":
            name = request.form.get("name", "").strip()
            if not name:
                flash("Bitte einen Namen eingeben.")
            else:
                try:
                    conn.execute("INSERT INTO network_documentation_types (name,kind) VALUES (?, 'custom')", (name,))
                    conn.commit()
                    flash("Dokumentationsart angelegt. Ergänze jetzt ihre Felder.")
                except sqlite3.IntegrityError:
                    flash("Dieser Name ist bereits vergeben.")
        elif action == "delete":
            type_id = request.form.get("type_id", type=int)
            item = conn.execute("SELECT id,kind FROM network_documentation_types WHERE id=?", (type_id,)).fetchone()
            if item and item["kind"] != "lwl":
                conn.execute("DELETE FROM network_documentation_records WHERE type_id=?", (type_id,))
                conn.execute("DELETE FROM network_documentation_fields WHERE type_id=?", (type_id,))
                conn.execute("DELETE FROM network_documentation_types WHERE id=?", (type_id,))
                conn.commit()
                flash("Dokumentationsart und ihre Einträge wurden gelöscht.")
        conn.close()
        return redirect(url_for("network_manage"))
    types = conn.execute("SELECT * FROM network_documentation_types ORDER BY CASE WHEN kind='lwl' THEN 0 ELSE 1 END,name COLLATE NOCASE").fetchall()
    conn.close()
    return render_template_string(NETWORK_MANAGE_PAGE, doc_types=types)


def get_network_export_data(type_id):
    conn = db()
    doc_type = conn.execute(
        "SELECT * FROM network_documentation_types WHERE id=? AND kind='custom'",
        (type_id,),
    ).fetchone()
    if not doc_type:
        conn.close()
        abort(404)
    fields = [
        dict(row)
        for row in conn.execute(
            "SELECT * FROM network_documentation_fields WHERE type_id=? AND enabled=1 ORDER BY position,id",
            (type_id,),
        ).fetchall()
    ]
    raw_records = conn.execute(
        "SELECT * FROM network_documentation_records WHERE type_id=? ORDER BY id",
        (type_id,),
    ).fetchall()
    records = []
    for row in raw_records:
        try:
            data = json.loads(row["data"] or "{}")
        except (TypeError, ValueError):
            data = {}
        records.append(data if isinstance(data, dict) else {})
    conn.close()
    return doc_type, fields, records


@app.get("/network/types/<int:type_id>/export.csv")
def network_export_csv(type_id):
    doc_type, fields, records = get_network_export_data(type_id)
    output = io.StringIO(newline="")
    writer = csv.writer(output, delimiter=";")
    writer.writerow([csv_excel_text(field["label"]) for field in fields])
    for record in records:
        values = []
        for field in fields:
            value = record.get(field["field_key"], "")
            if field["input_type"] == "checkbox":
                value = "✓" if value in ("1", True, 1, "✓") else ""
            values.append(csv_excel_text(value))
        writer.writerow(values)
    safe_name = secure_filename(doc_type["name"]) or "Netzdokumentation"
    return Response(
        "﻿" + output.getvalue(),
        mimetype="text/csv; charset=utf-8",
        headers={"Content-Disposition": f'attachment; filename="{safe_name}.csv"'},
    )


@app.get("/network/types/<int:type_id>/export.xlsx")
def network_export_xlsx(type_id):
    doc_type, fields, records = get_network_export_data(type_id)
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Dokumentation"
    sheet.sheet_view.showGridLines = False
    sheet.freeze_panes = "A2"
    for column_index, field in enumerate(fields, 1):
        cell = sheet.cell(row=1, column=column_index, value=field["label"])
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="102B46")
    for row_index, record in enumerate(records, 2):
        for column_index, field in enumerate(fields, 1):
            value = record.get(field["field_key"], "")
            if field["input_type"] == "checkbox":
                value = "✓" if value in ("1", True, 1, "✓") else ""
            cell = sheet.cell(row=row_index, column=column_index, value="" if value is None else str(value))
            cell.data_type = "s"
            cell.number_format = "@"
    for column_index, field in enumerate(fields, 1):
        values = [field["label"]] + [
            ("✓" if record.get(field["field_key"]) in ("1", True, 1, "✓") else "")
            if field["input_type"] == "checkbox"
            else record.get(field["field_key"], "")
            for record in records
        ]
        width = max((len(str(value or "")) for value in values), default=12)
        sheet.column_dimensions[get_column_letter(column_index)].width = min(max(width + 2, 12), 42)
    if fields:
        last_column = get_column_letter(len(fields))
        sheet.auto_filter.ref = f"A1:{last_column}{max(1, len(records) + 1)}"
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    safe_name = secure_filename(doc_type["name"]) or "Netzdokumentation"
    return Response(
        output.getvalue(),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{safe_name}.xlsx"'},
    )


@app.get("/network/types/<int:type_id>")
@app.post("/network/types/<int:type_id>")
def network_type(type_id):
    conn = db()
    doc_type = conn.execute("SELECT * FROM network_documentation_types WHERE id=? AND kind='custom'", (type_id,)).fetchone()
    if not doc_type:
        conn.close()
        abort(404)
    fields_all = [dict(row) for row in conn.execute("SELECT * FROM network_documentation_fields WHERE type_id=? ORDER BY position,id", (type_id,)).fetchall()]
    fields = [field for field in fields_all if field["enabled"]]
    if request.method == "POST":
        if request.form.get("action") == "delete_record":
            record_id = request.form.get("record_id", type=int)
            conn.execute("DELETE FROM network_documentation_records WHERE id=? AND type_id=?", (record_id,type_id))
            conn.commit()
            conn.close()
            flash("Eintrag gelöscht.")
            return redirect(url_for("network_type",type_id=type_id))
        data = {}
        missing = []
        for field in fields:
            value = "1" if field["input_type"] == "checkbox" and request.form.get(field["field_key"]) == "1" else ("" if field["input_type"] == "checkbox" else request.form.get(field["field_key"], "").strip())
            data[field["field_key"]] = value
            if field["required"] and not value:
                missing.append(field["label"])
        if missing:
            conn.close()
            flash("Bitte Pflichtfelder ausfüllen: " + ", ".join(missing))
            return redirect(url_for("network_type",type_id=type_id))
        conn.execute("INSERT INTO network_documentation_records (type_id,data) VALUES (?,?)", (type_id,json.dumps(data,ensure_ascii=False)))
        conn.commit()
        conn.close()
        flash("Eintrag gespeichert.")
        return redirect(url_for("network_type",type_id=type_id))
    record_rows = conn.execute("SELECT * FROM network_documentation_records WHERE type_id=? ORDER BY id DESC", (type_id,)).fetchall()
    records = []
    for row in record_rows:
        record = dict(row)
        try:
            record["data"] = json.loads(record.get("data") or "{}")
        except (TypeError,ValueError):
            record["data"] = {}
        records.append(record)
    conn.close()
    return render_template_string(NETWORK_TYPE_PAGE,doc_type=doc_type,fields=fields,fields_all=fields_all,records=records)


@app.get("/network/types/<int:type_id>/fields")
@app.post("/network/types/<int:type_id>/fields")
def network_fields(type_id):
    conn = db()
    doc_type = conn.execute("SELECT * FROM network_documentation_types WHERE id=? AND kind='custom'", (type_id,)).fetchone()
    if not doc_type:
        conn.close()
        abort(404)
    if request.method == "POST":
        action = request.form.get("action")
        if action == "add":
            label = request.form.get("label", "").strip()
            if label:
                slug = re.sub(r"[^a-z0-9]+", "_", label.casefold()).strip("_") or "feld"
                base = "custom_" + slug
                field_key = base
                suffix = 2
                while conn.execute("SELECT 1 FROM network_documentation_fields WHERE type_id=? AND field_key=?", (type_id,field_key)).fetchone():
                    field_key = base + "_" + str(suffix)
                    suffix += 1
                position = conn.execute("SELECT COALESCE(MAX(position),-1)+1 FROM network_documentation_fields WHERE type_id=?", (type_id,)).fetchone()[0]
                input_type = "checkbox" if request.form.get("is_checkbox") == "1" else "text"
                conn.execute("INSERT INTO network_documentation_fields (type_id,field_key,label,required,position,input_type) VALUES (?,?,?,?,?,?)",(type_id,field_key,label,1 if request.form.get("required")=="1" else 0,position,input_type))
                conn.commit()
                flash("Feld hinzugefügt.")
        elif action == "update":
            field_id = request.form.get("field_id", type=int)
            conn.execute("UPDATE network_documentation_fields SET label=?,enabled=?,required=?,input_type=? WHERE id=? AND type_id=?",(request.form.get("label","").strip(),1 if request.form.get("enabled")=="1" else 0,1 if request.form.get("required")=="1" else 0,"checkbox" if request.form.get("is_checkbox")=="1" else "text",field_id,type_id))
            conn.commit()
            flash("Feld gespeichert.")
        elif action == "delete":
            field_id = request.form.get("field_id", type=int)
            field = conn.execute("SELECT field_key FROM network_documentation_fields WHERE id=? AND type_id=?",(field_id,type_id)).fetchone()
            if field:
                rows = conn.execute("SELECT id,data FROM network_documentation_records WHERE type_id=?",(type_id,)).fetchall()
                for row in rows:
                    try:
                        data=json.loads(row["data"] or "{}")
                    except (TypeError,ValueError):
                        data={}
                    data.pop(field["field_key"],None)
                    conn.execute("UPDATE network_documentation_records SET data=? WHERE id=?",(json.dumps(data,ensure_ascii=False),row["id"]))
                conn.execute("DELETE FROM network_documentation_fields WHERE id=? AND type_id=?",(field_id,type_id))
                conn.commit()
                flash("Feld und seine gespeicherten Werte wurden gelöscht.")
        conn.close()
        return redirect(url_for("network_fields",type_id=type_id))
    fields = conn.execute("SELECT * FROM network_documentation_fields WHERE type_id=? ORDER BY position,id",(type_id,)).fetchall()
    conn.close()
    return render_template_string(NETWORK_FIELDS_PAGE,doc_type=doc_type,fields=fields)


@app.get("/network")
def network_home():
    conn = db()
    selected_type_id = request.args.get("type_id", type=int)
    if selected_type_id:
        selected_type = conn.execute(
            "SELECT id,kind FROM network_documentation_types WHERE id=?",
            (selected_type_id,),
        ).fetchone()
        conn.close()
        if selected_type:
            if selected_type["kind"] == "lwl":
                return redirect(url_for("lwl_index"))
            return redirect(url_for("network_type", type_id=selected_type["id"]))
        conn = db()
    doc_types = conn.execute(
        "SELECT * FROM network_documentation_types "
        "ORDER BY CASE WHEN kind='lwl' THEN 1 ELSE 0 END,name COLLATE NOCASE"
    ).fetchall()
    conn.close()
    return render_template_string(NETDOC_PAGE, doc_types=doc_types)

@app.get("/devices")
def index():
    q = request.args.get("q", "").strip()
    conn = db()
    sites = conn.execute("SELECT * FROM sites ORDER BY street, house_number").fetchall()
    known_streets = sorted({row["street"] for row in sites if row["street"]})
    known_site_addresses = [{"street":row["street"],"house_number":row["house_number"]} for row in sites]
    site_counts = {row["site_id"]: row["total"] for row in conn.execute("SELECT site_id, COUNT(*) AS total FROM access_points WHERE site_id IS NOT NULL GROUP BY site_id")}
    types = sorted(get_types(conn), key=lambda doc_type: doc_type["name"].casefold())
    if not session.get("_documentation_type_prompt_initialized"):
        session.pop("documentation_type_id", None)
        session.pop("followup_context", None)
        session["_documentation_type_prompt_initialized"] = True
    type_id = session.get("documentation_type_id")
    current_type = conn.execute("SELECT * FROM documentation_types WHERE id=?", (type_id,)).fetchone() if type_id else None
    if not current_type:
        session.pop("documentation_type_id", None)
        type_id = None
        fields, required_keys, custom_keys = [], set(), set()
        remember_keys = set()
        checkbox_keys = set()
        suggestions = {}
    else:
        type_id = current_type["id"]
        fields, required_keys, custom_keys = get_fields(conn, type_id)
        checkbox_keys = get_checkbox_fields(conn, type_id)
        remember_keys = get_remember_fields(conn, type_id)
        suggestions = get_field_suggestions(conn, type_id, remember_keys)
    followup_types = []
    return_types = []
    for candidate_type in types:
        candidate_fields, _, _ = get_fields(conn, candidate_type["id"])
        if is_old_device_return_template(candidate_type, candidate_fields):
            return_types.append(candidate_type)
            continue
        candidate_roles = {
            followup_field_role(key, label)
            for key, label in candidate_fields
            if followup_field_role(key, label)
        }
        if candidate_type["name"] == "Access Point" or {"v_number", "rq_number"}.issubset(candidate_roles):
            followup_types.append(candidate_type)
    followup_context = session.get("followup_context", {})
    followup_field_roles = {key: followup_field_role(key, label) for key, label in fields}
    followup_defaults = {
        key: followup_context[role]
        for key, role in followup_field_roles.items()
        if role and followup_context.get(role)
    }
    site_id = session.get("current_site_id")
    current_site = conn.execute("SELECT * FROM sites WHERE id=?", (site_id,)).fetchone() if site_id else None
    if site_id and not current_site:
        session.pop("current_site_id", None)
    site_documentation_counts = get_site_documentation_counts(conn, current_site["id"]) if current_site else []
    field_defaults = get_site_field_defaults(conn, current_site["id"] if current_site else None, type_id, remember_keys, current_type, current_site)
    field_defaults.update(followup_defaults)
    can_offer_followup_types = bool(followup_types)
    followup_fields_present = bool(followup_types or return_types)
    for field_key, default_value in field_defaults.items():
        if default_value and field_key in suggestions:
            suggestions[field_key] = sorted(set(suggestions[field_key] + [default_value]), key=str.casefold)[:100]
    preferred_model = current_site["default_ap_model"] if current_site and current_type and current_type["name"] == "Access Point" else ""
    total_devices = conn.execute("SELECT COUNT(*) FROM access_points WHERE site_id=? AND doc_type_id=?", (current_site["id"], type_id)).fetchone()[0] if current_site and current_type else 0
    models = [row["model"] for row in conn.execute("SELECT ap_model AS model FROM access_points WHERE TRIM(ap_model)<>'' UNION SELECT default_ap_model AS model FROM sites WHERE TRIM(default_ap_model)<>'' ORDER BY model COLLATE NOCASE")]
    ap_model_custom = not models
    rows = []
    if current_site and current_type:
        params = [current_site["id"], type_id]
        where = "site_id=? AND doc_type_id=?"
        if q:
            like = "%" + q + "%"
            searchable = [key for key, _ in fields if key in {base for base, _ in FIELDS}]
            clauses = [key + " LIKE ?" for key in searchable]
            if custom_keys:
                clauses.append("custom_data LIKE ?")
            if clauses:
                where += " AND (" + " OR ".join(clauses) + ")"
                params.extend([like] * len(clauses))
        rows = [flatten_row(row) for row in conn.execute("SELECT * FROM access_points WHERE " + where + " ORDER BY id DESC", params).fetchall()]
    conn.close()
    return render_template_string(PAGE, rows=rows, q=q, fields=fields, required_keys=required_keys, custom_keys=custom_keys, item=None, sites=sites, current_site=current_site, site_documentation_counts=site_documentation_counts, site_counts=site_counts, models=models, ap_model_custom=ap_model_custom, preferred_model=preferred_model, total_devices=total_devices, types=types, followup_types=followup_types, return_types=return_types, current_type=current_type, remember_keys=remember_keys, checkbox_keys=checkbox_keys, suggestions=suggestions, field_defaults=field_defaults, followup_context=followup_context, followup_fields_present=followup_fields_present, can_offer_followup_types=can_offer_followup_types, known_streets=known_streets, known_site_addresses=known_site_addresses)

@app.get("/documentation-type/select-from-tag/<int:type_id>")
def select_documentation_type_from_tag(type_id):
    conn = db()
    selected = conn.execute(
        "SELECT id FROM documentation_types WHERE id=?",
        (type_id,),
    ).fetchone()
    conn.close()
    if selected:
        session["documentation_type_id"] = selected["id"]
        session["_documentation_type_prompt_initialized"] = True
    return redirect(url_for("index", _anchor="entries"))


@app.post("/documentation-type/select")
def select_documentation_type():
    type_id = request.form.get("type_id", "").strip()
    conn = db()
    selected = conn.execute("SELECT id FROM documentation_types WHERE id=?", (type_id,)).fetchone() if type_id.isdigit() else None
    conn.close()
    if selected:
        session["documentation_type_id"] = selected["id"]
    else:
        session.pop("documentation_type_id", None)
        session.pop("followup_context", None)
    session["_documentation_type_prompt_initialized"] = True
    return redirect(url_for("index"))

@app.post("/sites/select")
def select_site():
    site_id = request.form.get("site_id", "").strip()
    conn = db()
    site = conn.execute("SELECT id FROM sites WHERE id=?", (site_id,)).fetchone() if site_id.isdigit() else None
    conn.close()
    if site:
        if session.get("current_site_id") != site["id"]:
            session.pop("followup_context", None)
        session["current_site_id"] = site["id"]
    else:
        session.pop("current_site_id", None)
        session.pop("followup_context", None)
    return redirect(url_for("index"))

@app.post("/sites/create")
def create_site():
    street = request.form.get("street", "").strip()
    house_number = request.form.get("house_number", "").strip()
    inventory_number = request.form.get("inventory_number", "").strip()
    if not street or not house_number:
        from flask import flash
        flash("Bitte Straße und Hausnummer eintragen.")
        return redirect(url_for("index"))
    conn = db()
    cursor = conn.execute("INSERT INTO sites (street, house_number, inventory_number) VALUES (?, ?, ?)", (street, house_number, inventory_number))
    conn.commit()
    session.pop("followup_context", None)
    session["current_site_id"] = cursor.lastrowid
    conn.close()
    from flask import flash
    flash("Standort angelegt und ausgewählt.")
    return redirect(url_for("index"))

@app.post("/sites/delete/<int:site_id>")
def delete_site(site_id):
    conn = db()
    site = conn.execute("SELECT id FROM sites WHERE id=?", (site_id,)).fetchone()
    if not site:
        conn.close()
        return redirect(url_for("index"))
    conn.execute("DELETE FROM access_points WHERE site_id=?", (site_id,))
    conn.execute("DELETE FROM site_field_defaults WHERE site_id=?", (site_id,))
    conn.execute("DELETE FROM sites WHERE id=?", (site_id,))
    conn.commit()
    conn.close()
    if session.get("current_site_id") == site_id:
        session.pop("current_site_id", None)
        session.pop("followup_context", None)
    from flask import flash
    flash("Standort und zugeordnete Geräte gelöscht.")
    return redirect(url_for("index"))

@app.post("/sites/update")
def update_site():
    site_id = session.get("current_site_id")
    if not site_id:
        return redirect(url_for("index"))
    street = request.form.get("street", "").strip()
    house_number = request.form.get("house_number", "").strip()
    inventory_number = request.form.get("inventory_number", "").strip()
    if not street or not house_number:
        from flask import flash
        flash("Bitte Straße und Hausnummer eintragen.")
        return redirect(url_for("index"))
    conn = db()
    conn.execute("UPDATE sites SET street=?, house_number=?, inventory_number=? WHERE id=?", (street, house_number, inventory_number, site_id))
    conn.commit()
    conn.close()
    from flask import flash
    flash("Standortadresse aktualisiert.")
    return redirect(url_for("index"))

@app.post("/save")
@app.post("/save/<int:record_id>")
def save(record_id=None):
    site_id = session.get("current_site_id")
    type_id = session.get("documentation_type_id")
    if not site_id or not type_id:
        from flask import flash
        flash("Bitte zuerst Standort und Dokumentationsart auswählen.")
        return redirect(url_for("index"))
    conn = db()
    doc_type = conn.execute("SELECT * FROM documentation_types WHERE id=?", (type_id,)).fetchone()
    if not doc_type:
        conn.close()
        return redirect(url_for("index"))
    fields, required_keys, custom_keys = get_fields(conn, type_id)
    remember_keys = get_remember_fields(conn, type_id)
    checkbox_keys = get_checkbox_fields(conn, type_id)
    if not fields:
        conn.close()
        from flask import flash
        flash("Diese Vorlage hat noch keine Felder. Bitte zuerst Felder hinzufügen.")
        return redirect(url_for("manage_templates", type_id=type_id))
    values = {}
    for key, label in fields:
        if key in checkbox_keys:
            value = "1" if request.form.get(key) == "1" else ""
        elif key in remember_keys:
            choice = request.form.get(key + "_choice", "").strip()
            value = request.form.get(key + "_new", "").strip() if choice == "__new__" else choice
        elif key == "ap_model":
            value = request.form.get("ap_model", "").strip()
        elif key == "mac_address":
            value = request.form.get("hardware_mac", "").strip()
        elif key == "switch_name":
            value = request.form.get("network_switch_device", "").strip()
        else:
            value = request.form.get(key, "").strip()
        values[key] = value
    continue_followup = request.form.get("continue_followup") == "1" or bool(request.form.get("followup_type_id", "").strip())
    followup_type = None
    new_followup_context = dict(session.get("followup_context", {}))
    if continue_followup:
        followup_type_id = request.form.get("followup_type_id", "").strip()
        followup_type = conn.execute(
            "SELECT id, name, workflow_kind FROM documentation_types WHERE id=?",
            (followup_type_id,),
        ).fetchone() if followup_type_id.isdigit() else None
        if not followup_type:
            conn.close()
            from flask import flash
            flash("Bitte wähle die Dokumentationsart des Folgegeräts aus.")
            return redirect(url_for("index"))
        followup_fields, _, _ = get_fields(conn, followup_type["id"])
        followup_roles = {
            followup_field_role(key, label)
            for key, label in followup_fields
            if followup_field_role(key, label)
        }
        is_return_type = is_old_device_return_template(followup_type, followup_fields)
        if is_return_type:
            pass
        elif followup_type["workflow_kind"] == "old_device_return":
            conn.close()
            from flask import flash
            flash("Die Vorlage für Altgeräte benötigt die Felder Gerätetyp/Modell und Seriennummer.")
            return redirect(url_for("index"))
        elif followup_type["name"] != "Access Point" and not {"v_number", "rq_number"}.issubset(followup_roles):
            conn.close()
            from flask import flash
            flash("Die Folgegeräte-Vorlage benötigt Felder für V-Nummer und RQ-Nummer.")
            return redirect(url_for("index"))
        for key, label in fields:
            role = followup_field_role(key, label)
            if role and values.get(key):
                new_followup_context[role] = values[key]
        missing_followup = [
            label for role, label in (("v_number", "V-Nummer"), ("rq_number", "RQ-Nummer"))
            if not new_followup_context.get(role)
        ]
        source_roles = {
            followup_field_role(key, label)
            for key, label in fields
            if followup_field_role(key, label)
        }
        source_has_user_context_fields = {"v_number", "rq_number"}.issubset(source_roles)
        if missing_followup and not is_return_type and source_has_user_context_fields:
            conn.close()
            from flask import flash
            flash("Für das Folgegerät fehlen: " + ", ".join(missing_followup) + ".")
            return redirect(url_for("index"))
    missing = [label for key, label in fields if key in required_keys and not values.get(key)]
    if missing:
        conn.close()
        from flask import flash
        flash("Bitte Pflichtfelder ausfüllen: " + ", ".join(missing))
        return redirect(url_for("index"))
    existing = conn.execute("SELECT custom_data FROM access_points WHERE id=? AND site_id=? AND doc_type_id=?", (record_id,site_id,type_id)).fetchone() if record_id else None
    custom_data = {}
    if existing:
        try:
            custom_data = json.loads(existing["custom_data"] or "{}")
        except (TypeError, ValueError):
            custom_data = {}
    base_keys = {key for key, _ in FIELDS}
    updates = {}
    for key, value in values.items():
        if key in base_keys:
            updates[key] = value
        elif key in custom_keys:
            custom_data[key] = value
    if doc_type["name"] == "Access Point" and "ap_model" in values and values["ap_model"]:
        conn.execute("UPDATE sites SET default_ap_model=? WHERE id=?", (values["ap_model"], site_id))
    for field_key in remember_keys:
        selected_value = values.get(field_key, "").strip()
        if selected_value:
            conn.execute("INSERT INTO site_field_defaults (site_id,type_id,field_key,value) VALUES (?,?,?,?) ON CONFLICT(site_id,type_id,field_key) DO UPDATE SET value=excluded.value, updated_at=CURRENT_TIMESTAMP", (site_id,type_id,field_key,selected_value))
    if record_id:
        if not existing:
            conn.close()
            abort(404)
        assignments = [key + "=?" for key in updates]
        params = list(updates.values())
        assignments.append("custom_data=?")
        params.extend([json.dumps(custom_data, ensure_ascii=False),record_id,site_id,type_id])
        conn.execute("UPDATE access_points SET " + ", ".join(assignments) + " WHERE id=? AND site_id=? AND doc_type_id=?", params)
        message = "Eintrag aktualisiert."
    else:
        insert_values = {key: "" for key, _ in FIELDS}
        insert_values.update(updates)
        keys = list(insert_values) + ["site_id","doc_type_id","custom_data"]
        params = list(insert_values.values()) + [site_id,type_id,json.dumps(custom_data, ensure_ascii=False)]
        conn.execute("INSERT INTO access_points (" + ", ".join(keys) + ") VALUES (" + ", ".join("?" for _ in keys) + ")", params)
        message = "Eintrag gespeichert."
    conn.commit()
    conn.close()
    from flask import flash
    if continue_followup:
        session["followup_context"] = new_followup_context
        session["documentation_type_id"] = followup_type["id"]
        action_message = "Änderungen gespeichert." if record_id else "Eintrag gespeichert."
        message = action_message + " Nächster Schritt: " + followup_type["name"] + "."
    elif not record_id:
        session.pop("followup_context", None)
    flash(message)
    return redirect(url_for("index"))

@app.get("/edit/<int:record_id>")
def edit(record_id):
    site_id = session.get("current_site_id")
    if not site_id:
        abort(404)
    conn = db()
    raw_item = conn.execute("SELECT * FROM access_points WHERE id=? AND site_id=?", (record_id,site_id)).fetchone()
    if not raw_item:
        conn.close()
        abort(404)
    session["documentation_type_id"] = raw_item["doc_type_id"]
    session["_documentation_type_prompt_initialized"] = True
    type_id = raw_item["doc_type_id"]
    current_type = conn.execute("SELECT * FROM documentation_types WHERE id=?", (type_id,)).fetchone()
    fields, required_keys, custom_keys = get_fields(conn, type_id)
    remember_keys = get_remember_fields(conn, type_id)
    checkbox_keys = get_checkbox_fields(conn, type_id)
    suggestions = get_field_suggestions(conn, type_id, remember_keys)
    item = flatten_row(raw_item)
    sites = conn.execute("SELECT * FROM sites ORDER BY street, house_number").fetchall()
    known_streets = sorted({row["street"] for row in sites if row["street"]})
    known_site_addresses = [{"street":row["street"],"house_number":row["house_number"]} for row in sites]
    types = sorted(get_types(conn), key=lambda doc_type: doc_type["name"].casefold())
    followup_types = []
    return_types = []
    for candidate_type in types:
        candidate_fields, _, _ = get_fields(conn, candidate_type["id"])
        if is_old_device_return_template(candidate_type, candidate_fields):
            return_types.append(candidate_type)
            continue
        candidate_roles = {
            followup_field_role(key, label)
            for key, label in candidate_fields
            if followup_field_role(key, label)
        }
        if candidate_type["name"] == "Access Point" or {"v_number", "rq_number"}.issubset(candidate_roles):
            followup_types.append(candidate_type)
    can_offer_followup_types = bool(followup_types)
    followup_fields_present = bool(followup_types or return_types)
    site_counts = {row["site_id"]: row["total"] for row in conn.execute("SELECT site_id, COUNT(*) AS total FROM access_points WHERE site_id IS NOT NULL GROUP BY site_id")}
    models = [row["model"] for row in conn.execute("SELECT ap_model AS model FROM access_points WHERE TRIM(ap_model)<>'' UNION SELECT default_ap_model AS model FROM sites WHERE TRIM(default_ap_model)<>'' ORDER BY model COLLATE NOCASE")]
    ap_model_custom = bool(item.get("ap_model")) and item["ap_model"] not in models
    current_site = conn.execute("SELECT * FROM sites WHERE id=?", (site_id,)).fetchone()
    site_documentation_counts = get_site_documentation_counts(conn, site_id)
    field_defaults = get_site_field_defaults(conn, site_id, type_id, remember_keys, current_type, current_site)
    for field_key, default_value in field_defaults.items():
        if default_value and field_key in suggestions:
            suggestions[field_key] = sorted(set(suggestions[field_key] + [default_value]), key=str.casefold)[:100]
    preferred_model = current_site["default_ap_model"] if current_site and current_type["name"]=="Access Point" else ""
    total_devices = conn.execute("SELECT COUNT(*) FROM access_points WHERE site_id=? AND doc_type_id=?", (site_id,type_id)).fetchone()[0]
    rows = [flatten_row(row) for row in conn.execute("SELECT * FROM access_points WHERE site_id=? AND doc_type_id=? ORDER BY id DESC", (site_id,type_id)).fetchall()]
    conn.close()
    return render_template_string(PAGE, rows=rows, q="", fields=fields, required_keys=required_keys, custom_keys=custom_keys, item=item, sites=sites, current_site=current_site, site_documentation_counts=site_documentation_counts, site_counts=site_counts, models=models, ap_model_custom=ap_model_custom, preferred_model=preferred_model, total_devices=total_devices, types=types, followup_types=followup_types, return_types=return_types, current_type=current_type, remember_keys=remember_keys, checkbox_keys=checkbox_keys, suggestions=suggestions, field_defaults=field_defaults, followup_fields_present=followup_fields_present, can_offer_followup_types=can_offer_followup_types, known_streets=known_streets, known_site_addresses=known_site_addresses)

@app.post("/delete/<int:record_id>")
def delete(record_id):
    site_id = session.get("current_site_id")
    if site_id:
        conn = db()
        conn.execute("DELETE FROM access_points WHERE id=? AND site_id=?", (record_id, site_id))
        conn.commit()
        conn.close()
    from flask import flash
    flash("Eintrag gelöscht.")
    return redirect(url_for("index"))

def get_site_export_data(conn, site_id):
    site = conn.execute("SELECT street,house_number,inventory_number FROM sites WHERE id=?", (site_id,)).fetchone() if site_id else None
    types = get_types(conn)
    records = []
    if site_id:
        for raw in conn.execute("SELECT * FROM access_points WHERE site_id=? ORDER BY id DESC", (site_id,)).fetchall():
            row = flatten_row(raw)
            row["documentation_type"] = next((t["name"] for t in types if t["id"] == row.get("doc_type_id")), "Unbekannt")
            records.append(row)
    documented_type_ids = {row.get("doc_type_id") for row in records}
    types = [doc_type for doc_type in types if doc_type["id"] in documented_type_ids]
    return site, types, records

@app.get("/export.xlsx")
def export_xlsx():
    site_id = session.get("current_site_id")
    conn = db()
    site, types, records = get_site_export_data(conn, site_id)
    fields_by_type = {doc_type["id"]: get_fields(conn, doc_type["id"])[0] for doc_type in types}
    checkbox_keys_by_type = {doc_type["id"]: get_checkbox_fields(conn, doc_type["id"]) for doc_type in types}
    conn.close()
    site_address = f"{site['street']} {site['house_number']}".strip() if site else ""
    inventory_number = site["inventory_number"] if site else ""
    max_columns = max([1 + len(fields) for fields in fields_by_type.values()] + [1])
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Gesamtexport"
    sheet.sheet_view.showGridLines = False
    current_row = 1
    for doc_type in types:
        fields = fields_by_type[doc_type["id"]]
        section_label = "Dokumentationsart: " + doc_type["name"]
        section_color = "B42318" if doc_type["workflow_kind"] == "old_device_return" else "087F8C"
        for column_index in range(1,max_columns+1):
            cell = sheet.cell(row=current_row,column=column_index,value=section_label if column_index==1 else "")
            cell.fill = PatternFill("solid",fgColor=section_color)
            cell.font = Font(bold=True,color="FFFFFF")
        current_row += 1
        headers = ["Standort"] + [label for _,label in fields]
        for column_index in range(1,max_columns+1):
            value = headers[column_index-1] if column_index <= len(headers) else ""
            cell = sheet.cell(row=current_row,column=column_index,value=value)
            cell.font = Font(bold=True,color="FFFFFF")
            cell.fill = PatternFill("solid",fgColor="102B46")
        current_row += 1
        for row in records:
            if row.get("doc_type_id") != doc_type["id"]:
                continue
            values = [site_address] + [("✓" if row.get(key) else "") if key in checkbox_keys_by_type[doc_type["id"]] else row.get(key,"") for key,_ in fields]
            for column_index, value in enumerate(values,1):
                cell = sheet.cell(row=current_row,column=column_index,value=value)
                cell.data_type = "s"
                cell.number_format = "@"
            current_row += 1
        current_row += 1
    for column in sheet.columns:
        letter = column[0].column_letter
        width = max(len(str(cell.value or "")) for cell in column)
        sheet.column_dimensions[letter].width = min(max(width + 2,14),42)
    site_filename = secure_filename(" ".join(part for part in [site["street"],site["house_number"],site["inventory_number"],"Gesamtdokumentation"] if part).strip()) if site else "netzwerk-dokumentation"
    output = io.BytesIO()
    workbook.save(output)
    output.seek(0)
    return Response(output.getvalue(),mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",headers={"Content-Disposition":f'attachment; filename="{site_filename}.xlsx"'})

def csv_excel_text(value):
    text = "" if value is None else str(value)
    if not text:
        return ""
    # A quoted Excel string literal preserves identifiers/dates as text and
    # keeps user-entered values as text instead of evaluating their contents.
    return '="' + text.replace('"', '""') + '"'


@app.get("/export.csv")
def export_csv():
    site_id = session.get("current_site_id")
    conn = db()
    site, types, records = get_site_export_data(conn, site_id)
    fields_by_type = {doc_type["id"]: get_fields(conn, doc_type["id"])[0] for doc_type in types}
    checkbox_keys_by_type = {doc_type["id"]: get_checkbox_fields(conn, doc_type["id"]) for doc_type in types}
    conn.close()
    site_address = f"{site['street']} {site['house_number']}".strip() if site else ""
    inventory_number = site["inventory_number"] if site else ""
    output = io.StringIO(newline="")
    writer = csv.writer(output,delimiter=";")
    for doc_type in types:
        fields = fields_by_type[doc_type["id"]]
        writer.writerow([csv_excel_text("Dokumentationsart: " + doc_type["name"])])
        writer.writerow([csv_excel_text("Standort")] + [csv_excel_text(label) for _,label in fields])
        for row in records:
            if row.get("doc_type_id") == doc_type["id"]:
                writer.writerow([csv_excel_text(site_address)] + [csv_excel_text(("✓" if row.get(key) else "") if key in checkbox_keys_by_type[doc_type["id"]] else row.get(key,"")) for key,_ in fields])
        writer.writerow([])
    site_filename = secure_filename(" ".join(part for part in [site["street"],site["house_number"],site["inventory_number"],"Gesamtdokumentation"] if part).strip()) if site else "netzwerk-dokumentation"
    return Response("\ufeff"+output.getvalue(),mimetype="text/csv; charset=utf-8",headers={"Content-Disposition":f'attachment; filename="{site_filename}.csv"'})

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=8086)
