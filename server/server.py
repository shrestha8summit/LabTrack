"""
LabTrack server (Days 3-8)

  - receives full reports (/api/inventory) and quick heartbeats (/api/heartbeat)
  - stores everything in SQLite, detects hardware changes
  - dashboard, upgrade planner, change log, printable (PDF) report,
    CSV and Excel (.xlsx) export

Standard library only - nothing to install.

Run:   python server.py            (default port 8000)
Open:  http://<this-PC-ip>:8000/
"""

import argparse
import configparser
import csv
import getpass
import hashlib
import hmac
import html
import io
import json
import os
import re
import secrets
import socket
import sqlite3
import subprocess
import sys
import threading
import time
import traceback
from collections import Counter
from concurrent.futures import ThreadPoolExecutor
from contextlib import closing
from datetime import datetime
from http.cookies import SimpleCookie
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from urllib.parse import parse_qs, quote, urlparse

import analysis
from xlsx_min import build_xlsx

BASE = Path(__file__).resolve().parent
DB_PATH = BASE / "labtrack.db"
ONLINE_SECONDS = 12 * 60            # agents send a heartbeat every 5 minutes
INVENTORY_REFRESH_SECONDS = 24 * 3600   # server asks for a full scan once a day
MAX_BODY = 2 * 1024 * 1024
LOW_RAM_GB = analysis.LOW_RAM_GB
TOKEN = ""

# --- dashboard login -------------------------------------------------------
# The password itself is NOT in this file. It is typed once when the server first
# starts, and only a salted PBKDF2 hash is saved in auth.json (next to this file).
AUTH_FILE = BASE / "auth.json"
PBKDF2_ITERATIONS = 200000
SESSION_SECONDS = 8 * 3600
SESSIONS = {}            # session token -> {"csrf": ..., "exp": ...}   (memory only)
LOGIN_FAILS = {}         # client ip -> (wrong attempts, locked until)
SESSION_LOCK = threading.Lock()

# UUIDs that some boards report for every machine (useless as an identity)
BAD_UUIDS = {"", "00000000-0000-0000-0000-000000000000",
             "ffffffff-ffff-ffff-ffff-ffffffffffff"}

COLS = ["hostname", "manufacturer", "model", "serial", "os", "cpu", "ram_gb",
        "ram_type", "storage", "has_hdd", "has_nvme", "gpu", "ip", "mac"]

SCHEMA = """
CREATE TABLE IF NOT EXISTS computers (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    key TEXT UNIQUE NOT NULL,
    hostname TEXT, manufacturer TEXT, model TEXT, serial TEXT, os TEXT, cpu TEXT,
    ram_gb INTEGER, ram_type TEXT, storage TEXT,
    has_hdd INTEGER, has_nvme INTEGER,
    gpu TEXT, ip TEXT, mac TEXT,
    first_seen INTEGER, last_seen INTEGER, last_inventory INTEGER,
    data TEXT
)"""

USERS_SCHEMA = """
CREATE TABLE IF NOT EXISTS pc_users (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    computer_id INTEGER NOT NULL,
    name TEXT, branch TEXT, year TEXT, roll TEXT, email TEXT,
    updated_at INTEGER
)"""

CHANGES_SCHEMA = """
CREATE TABLE IF NOT EXISTS changes (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    computer_id INTEGER NOT NULL,
    at INTEGER NOT NULL,
    field TEXT, old TEXT, new TEXT
)"""

# --------------------------------------------------------------------------
# Database
# --------------------------------------------------------------------------
def db():
    con = sqlite3.connect(DB_PATH, timeout=10)
    con.row_factory = sqlite3.Row
    return con


def init_db():
    with closing(db()) as con:
        con.execute(SCHEMA)
        con.execute(CHANGES_SCHEMA)
        con.execute(USERS_SCHEMA)
        if con.execute("SELECT 1 FROM sqlite_master WHERE type='table' AND name='assignments'").fetchone():
            # one-user-per-PC table from the previous version -> move into pc_users
            con.execute("INSERT INTO pc_users (computer_id, name, branch, year, roll, email, updated_at) "
                        "SELECT computer_id, name, branch, year, roll, email, updated_at FROM assignments")
            con.execute("DROP TABLE assignments")
        existing = {r["name"] for r in con.execute("PRAGMA table_info(computers)")}
        if "last_inventory" not in existing:        # database from an older version
            con.execute("ALTER TABLE computers ADD COLUMN last_inventory INTEGER")
            con.execute("UPDATE computers SET last_inventory = last_seen")
        removed = cleanup_duplicates(con)
        con.commit()
    if removed:
        print(f"Merged {removed} duplicate record(s) left by failed scans.")


def g(d, *path, default=""):
    """Safe nested lookup: g(data, 'cpu', 'name')."""
    for p in path:
        if isinstance(d, dict):
            d = d.get(p)
        elif isinstance(d, list) and isinstance(p, int) and 0 <= p < len(d):
            d = d[p]
        else:
            return default
        if d is None:
            return default
    return d


def s(value, limit=300):
    return str(value).strip()[:limit] if value is not None else ""


def identity_key(d):
    """
    One row per physical PC. UUID alone is not safe (cheap boards reuse the
    same UUID on many machines) and hostname alone changes when a PC is
    renamed, so combine UUID (or hostname if the UUID is junk) with the MAC.
    """
    uuid = s(d.get("system_uuid")).lower()
    mac = s(g(d, "network", "primary_mac")).lower()
    base = uuid if uuid not in BAD_UUIDS else s(d.get("hostname")).lower()
    return f"{base}|{mac}"


def is_empty_report(d):
    """A scan where PowerShell failed has no CPU and no RAM - never store it."""
    try:
        ram = int(g(d, "memory", "total_gb", default=0) or 0)
    except (TypeError, ValueError):
        ram = 0
    return not s(g(d, "cpu", "name")) and ram == 0


def find_row(con, d, key):
    """
    Find the existing record of this PC, or None. Tries, in order:
      1. the exact identity key (uuid|mac)
      2. same hostname + same (valid) UUID       -> network card / MAC changed
      3. same hostname + same MAC                -> UUID changed (BIOS update)
      4. same hostname, record is an empty placeholder from a failed scan
    Two real PCs with the same hostname but different UUID *and* MAC (cloned
    images) are never merged.
    """
    r = con.execute("SELECT id FROM computers WHERE key=?", (key,)).fetchone()
    if r:
        return r["id"]
    host = s(d.get("hostname")).lower()
    uuid = s(d.get("system_uuid")).lower()
    mac = s(g(d, "network", "primary_mac")).lower()
    if host and uuid and uuid not in BAD_UUIDS:
        r = con.execute("SELECT id FROM computers WHERE lower(hostname)=? AND lower(key) LIKE ?",
                        (host, uuid + "|%")).fetchone()
        if r:
            return r["id"]
    if host and mac:
        r = con.execute("SELECT id FROM computers WHERE lower(hostname)=? AND lower(mac)=?",
                        (host, mac)).fetchone()
        if r:
            return r["id"]
    if host:
        r = con.execute("SELECT id FROM computers WHERE lower(hostname)=? AND IFNULL(ram_gb,0)=0 "
                        "AND IFNULL(cpu,'')=''", (host,)).fetchone()
        if r:
            return r["id"]
    return None


def merge_junk(con, keep_id, hostname):
    """Delete empty placeholder records (failed scans) of this PC; keep their history."""
    if not hostname:
        return 0
    junk = con.execute(
        "SELECT id, first_seen FROM computers WHERE id != ? AND lower(hostname)=? "
        "AND IFNULL(ram_gb,0)=0 AND IFNULL(cpu,'')=''", (keep_id, hostname.lower())).fetchall()
    for j in junk:
        con.execute("UPDATE changes SET computer_id=? WHERE computer_id=?", (keep_id, j["id"]))
        con.execute("UPDATE pc_users SET computer_id=? WHERE computer_id=?", (keep_id, j["id"]))
        if j["first_seen"]:
            con.execute("UPDATE computers SET first_seen=MIN(IFNULL(first_seen, ?), ?) WHERE id=?",
                        (j["first_seen"], j["first_seen"], keep_id))
        con.execute("DELETE FROM computers WHERE id=?", (j["id"],))
    return len(junk)


def cleanup_duplicates(con):
    """Run at startup: remove empty placeholder rows when the same PC has a real record."""
    removed = 0
    good = con.execute("SELECT id, hostname FROM computers "
                       "WHERE IFNULL(ram_gb,0)>0 OR IFNULL(cpu,'')!=''").fetchall()
    for r in good:
        removed += merge_junk(con, r["id"], r["hostname"] or "")
    return removed


def store_report(d):
    storage = g(d, "storage", default=[])
    storage = storage if isinstance(storage, list) else []
    gpus = g(d, "gpu", default=[])
    gpus = gpus if isinstance(gpus, list) else []
    types = [s(x.get("type")) for x in storage if isinstance(x, dict)]

    try:
        ram_gb = int(g(d, "memory", "total_gb", default=0) or 0)
    except (TypeError, ValueError):
        ram_gb = 0

    now = int(time.time())
    row = {
        "key": identity_key(d),
        "hostname": s(d.get("hostname")),
        "manufacturer": s(d.get("manufacturer")),
        "model": s(d.get("model")),
        "serial": s(d.get("serial_number")),
        "os": s(g(d, "os", "name")),
        "cpu": s(g(d, "cpu", "name")),
        "ram_gb": ram_gb,
        "ram_type": s(g(d, "memory", "type")),
        "storage": " + ".join(
            f"{s(x.get('size'))} {s(x.get('type'))}" for x in storage if isinstance(x, dict)),
        "has_hdd": int("HDD" in types),
        "has_nvme": int(any("NVMe" in t for t in types)),
        "gpu": " / ".join(s(x.get("name")) for x in gpus if isinstance(x, dict)),
        "ip": s(g(d, "network", "primary_ip")),
        "mac": s(g(d, "network", "primary_mac")),
        "now": now,
        "data": json.dumps(d, ensure_ascii=False),
    }
    with closing(db()) as con:
        rid = find_row(con, d, row["key"])
        if rid:
            old = con.execute("SELECT id, data FROM computers WHERE id=?", (rid,)).fetchone()
            sets = ",".join(f"{c}=:{c}" for c in COLS)
            con.execute(f"UPDATE computers SET key=:key,{sets},last_seen=:now,"
                        f"last_inventory=:now,data=:data WHERE id=:id", dict(row, id=rid))
            try:                                       # compare with the previous report
                old_data = json.loads(old["data"]) if old["data"] else None
            except ValueError:
                old_data = None
            if isinstance(old_data, dict) and old_data:
                for field, before, after in analysis.diff_reports(old_data, d):
                    con.execute(
                        "INSERT INTO changes (computer_id, at, field, old, new) VALUES (?,?,?,?,?)",
                        (rid, now, field, before, after))
        else:
            cols = ",".join(COLS)
            vals = ",".join(":" + c for c in COLS)
            cur = con.execute(
                f"INSERT INTO computers (key,{cols},first_seen,last_seen,last_inventory,data) "
                f"VALUES (:key,{vals},:now,:now,:now,:data)", row)
            rid = cur.lastrowid
        merge_junk(con, rid, row["hostname"])
        con.commit()


def heartbeat(d):
    """Quick 'I am alive' from an agent. Tells the agent whether to send a full scan."""
    now = int(time.time())
    key = identity_key(d)
    with closing(db()) as con:
        rid = find_row(con, d, key)
        if not rid:
            return {"ok": True, "known": False, "send_inventory": True}
        r = con.execute("SELECT id, hostname, ram_gb, cpu, last_inventory FROM computers WHERE id=?",
                        (rid,)).fetchone()
        ip = s(g(d, "network", "primary_ip"))
        con.execute("UPDATE computers SET last_seen=?, ip=COALESCE(NULLIF(?, ''), ip) WHERE id=?",
                    (now, ip, r["id"]))
        con.commit()
    stale = now - (r["last_inventory"] or 0) > INVENTORY_REFRESH_SECONDS
    renamed = s(d.get("hostname")).lower() != (r["hostname"] or "").lower()
    empty = not (r["ram_gb"] or r["cpu"])          # placeholder from a failed scan
    return {"ok": True, "known": True, "send_inventory": bool(stale or renamed or empty)}


_INT_COLS = ("ram_gb", "has_hdd", "has_nvme", "first_seen", "last_seen", "last_inventory")


def norm_row(row):
    """sqlite Row -> dict with no NULLs (rows from older versions can be incomplete)."""
    r = dict(row)
    for k, v in r.items():
        if v is None:
            r[k] = 0 if k in _INT_COLS else ""
    return r


PC_SELECT = "SELECT c.* FROM computers c"

ASSIGN_FIELDS = ("name", "branch", "year", "roll", "email")
MAX_USERS_PER_PC = 20


def clean(value, limit=200):
    return " ".join(str(value or "").split())[:limit]


def attach_users(con, rows):
    """Add r['users'] (list) and joined a_name / a_branch / ... strings to each PC row dict."""
    by_pc = {}
    for u in con.execute("SELECT * FROM pc_users ORDER BY id"):
        by_pc.setdefault(u["computer_id"], []).append({k: ("" if u[k] is None else u[k]) for k in u.keys()})
    for r in rows:
        users = by_pc.get(r["id"], [])
        r["users"] = users
        for key in ASSIGN_FIELDS:
            vals = [u[key] for u in users]
            r["a_" + key] = (vals[0] if len(vals) == 1 else "; ".join(v or "-" for v in vals)) if any(vals) else ""


def save_user(con, computer_id, user_id, values):
    """user_id 0 = add a new user to the PC; otherwise update that user (all boxes empty = remove)."""
    vals = [clean(values.get(k)) for k in ASSIGN_FIELDS]
    now = int(time.time())
    if user_id:
        if not con.execute("SELECT 1 FROM pc_users WHERE id=? AND computer_id=?",
                           (user_id, computer_id)).fetchone():
            return
        if any(vals):
            con.execute("UPDATE pc_users SET name=?, branch=?, year=?, roll=?, email=?, updated_at=? "
                        "WHERE id=?", (*vals, now, user_id))
        else:
            con.execute("DELETE FROM pc_users WHERE id=?", (user_id,))
    elif any(vals):
        count = con.execute("SELECT COUNT(*) FROM pc_users WHERE computer_id=?", (computer_id,)).fetchone()[0]
        if count < MAX_USERS_PER_PC:
            con.execute("INSERT INTO pc_users (computer_id, name, branch, year, roll, email, updated_at) "
                        "VALUES (?,?,?,?,?,?,?)", (computer_id, *vals, now))


def delete_user(con, computer_id, user_id):
    con.execute("DELETE FROM pc_users WHERE id=? AND computer_id=?", (user_id, computer_id))


def import_assignments(text):
    """Lines of: PC name, Name, Branch, Year, Roll, Email (comma or tab separated).
    Several lines for one PC add several users. A line whose name + roll already exist on
    that PC updates that user instead of adding a duplicate."""
    delim = "\t" if "\t" in text else ","
    done, missing = 0, []
    with closing(db()) as con:
        by_host = {}
        for row in con.execute("SELECT id, hostname FROM computers"):
            by_host.setdefault((row["hostname"] or "").lower(), row["id"])
        for parts in csv.reader(io.StringIO(text), delimiter=delim):
            parts = [x.strip() for x in parts]
            if not parts or not any(parts):
                continue
            if parts[0].lower() in ("pc", "pc name", "computer", "hostname"):
                continue                                # header line
            pc_id = by_host.get(parts[0].lower())
            if pc_id is None:
                missing.append(parts[0])
                continue
            vals = dict(zip(ASSIGN_FIELDS, parts[1:6]))
            same = con.execute(
                "SELECT id FROM pc_users WHERE computer_id=? AND lower(IFNULL(name,''))=? "
                "AND lower(IFNULL(roll,''))=?",
                (pc_id, clean(vals.get("name")).lower(), clean(vals.get("roll")).lower())).fetchone()
            save_user(con, pc_id, same["id"] if same else 0, vals)
            done += 1
        con.commit()
    return done, missing


def load_pcs():
    """All computers with their parsed report and upgrade plan."""
    with closing(db()) as con:
        rows = [norm_row(x) for x in
                con.execute(PC_SELECT + " ORDER BY c.hostname COLLATE NOCASE").fetchall()]
        attach_users(con, rows)
    pcs = []
    for r in rows:
        try:
            d = json.loads(r["data"])
        except ValueError:
            d = {}
        pcs.append({"r": r, "d": d, "plan": analysis.plan(d)})
    return pcs


def recent_changes(limit=300, computer_id=None):
    sql = ("SELECT ch.*, c.hostname FROM changes ch JOIN computers c ON c.id = ch.computer_id "
           + ("WHERE ch.computer_id = ? " if computer_id else "")
           + "ORDER BY ch.at DESC LIMIT ?")
    args = (computer_id, limit) if computer_id else (limit,)
    with closing(db()) as con:
        return con.execute(sql, args).fetchall()


def count_changes_since(seconds):
    with closing(db()) as con:
        return con.execute("SELECT COUNT(*) FROM changes WHERE at > ?",
                           (time.time() - seconds,)).fetchone()[0]


# --------------------------------------------------------------------------
# Shared helpers for exports
# --------------------------------------------------------------------------
def short_cpu(name):
    name = name or ""
    for junk in ("(R)", "(TM)", "CPU ", "Processor "):
        name = name.replace(junk, "")
    return " ".join(name.split())


def ago(ts, now):
    sec = int(now - ts)
    if sec < 90:
        return "just now"
    if sec < 3600:
        return f"{sec // 60} min ago"
    if sec < 86400:
        return f"{sec // 3600} h ago"
    return f"{sec // 86400} d ago"


def when(ts):
    return datetime.fromtimestamp(ts).strftime("%Y-%m-%d %H:%M")


def _ram_speed(d):
    speeds = [m.get("speed_mhz") for m in g(d, "memory", "modules", default=[])
              if isinstance(m, dict) and m.get("speed_mhz")]
    return max(speeds) if speeds else ""


def _ram_summary(d):
    mem = g(d, "memory", default={})
    if not isinstance(mem, dict) or not mem:
        return ""
    mods = [m for m in mem.get("modules", []) if isinstance(m, dict)]
    text = f"{mem.get('total_gb', '')} GB {mem.get('type', '')}".strip()
    speed = _ram_speed(d)
    if speed:
        text += f" {speed} MHz"
    sizes = [m.get("size_gb") for m in mods]
    if sizes:
        if len(set(sizes)) == 1:
            text += f" ({len(sizes)} x {sizes[0]} GB)"
        else:
            text += " (" + " + ".join(str(x) for x in sizes) + " GB)"
    return text


def _ram_sticks(d):
    return " | ".join(
        f"{m.get('slot', '')}: {m.get('size_gb', '')} GB {m.get('type', '')} "
        f"{m.get('speed_mhz', '')} MHz {m.get('manufacturer', '')} {m.get('part_number', '')}".strip()
        for m in g(d, "memory", "modules", default=[]) if isinstance(m, dict))


def _cpu_summary(d):
    c = g(d, "cpu", default={})
    if not isinstance(c, dict) or not c:
        return ""
    text = f"{c.get('cores', '?')} cores / {c.get('threads', '?')} threads"
    try:
        text += f" @ {float(c.get('max_mhz')) / 1000:.2f} GHz max"
    except (TypeError, ValueError):
        pass
    return text


def _disks(d):
    return [x for x in g(d, "storage", default=[]) if isinstance(x, dict)]


def _disk_details(d):
    out = []
    for x in _disks(d):
        health = f", health {x['health']}" if x.get("health") else ""
        out.append(f"{x.get('size', '')} {x.get('type', '')} - {x.get('model', '')} "
                   f"({x.get('interface', '')}{health})")
    return " | ".join(out)


def _total_storage_gb(d):
    total = sum(int(x.get("size_bytes") or 0) for x in _disks(d))
    return round(total / 1e9) if total else ""


def _text_cell(value):
    """Stop Excel turning long digit-only values (serials) into 1.23E+11."""
    v = str(value or "")
    return f'="{v}"' if v.isdigit() and len(v) >= 11 else v


def _fw(d, key):
    v = g(d, "firmware", key, default=None)
    return "" if v is None else ("Yes" if v is True else "No" if v is False else v)


# (column header, function(row, data) -> value)
CSV_COLUMNS = [
    ("PC name", lambda r, d: r["hostname"]),
    ("Assigned to", lambda r, d: r.get("a_name", "")),
    ("Branch", lambda r, d: r.get("a_branch", "")),
    ("Year", lambda r, d: r.get("a_year", "")),
    ("Roll no", lambda r, d: r.get("a_roll", "")),
    ("Email", lambda r, d: r.get("a_email", "")),
    ("Manufacturer", lambda r, d: r["manufacturer"]),
    ("Model", lambda r, d: r["model"]),
    ("Serial number", lambda r, d: _text_cell(r["serial"])),
    ("System UUID", lambda r, d: d.get("system_uuid", "")),
    ("Motherboard", lambda r, d: f"{g(d,'motherboard','manufacturer')} {g(d,'motherboard','model')}".strip()),
    ("BIOS version", lambda r, d: g(d, "bios", "version")),
    ("BIOS date", lambda r, d: g(d, "bios", "date")),
    ("Operating system", lambda r, d: r["os"]),
    ("OS build", lambda r, d: g(d, "os", "build")),
    ("OS architecture", lambda r, d: g(d, "os", "architecture")),
    ("OS installed", lambda r, d: g(d, "os", "install_date")),
    ("CPU", lambda r, d: short_cpu(r["cpu"])),
    ("CPU cores", lambda r, d: g(d, "cpu", "cores")),
    ("CPU threads", lambda r, d: g(d, "cpu", "threads")),
    ("CPU max speed (MHz)", lambda r, d: g(d, "cpu", "max_mhz")),
    ("CPU summary", lambda r, d: _cpu_summary(d)),
    ("RAM total (GB)", lambda r, d: r["ram_gb"]),
    ("RAM type", lambda r, d: r["ram_type"]),
    ("RAM speed (MHz)", lambda r, d: _ram_speed(d)),
    ("RAM sticks", lambda r, d: g(d, "memory", "module_count")),
    ("RAM summary", lambda r, d: _ram_summary(d)),
    ("RAM stick details", lambda r, d: _ram_sticks(d)),
    ("Storage total (GB)", lambda r, d: _total_storage_gb(d)),
    ("Storage summary", lambda r, d: r["storage"]),
    ("Storage details", lambda r, d: _disk_details(d)),
    ("Has HDD", lambda r, d: "Yes" if r["has_hdd"] else "No"),
    ("Has NVMe", lambda r, d: "Yes" if r["has_nvme"] else "No"),
    ("GPU", lambda r, d: r["gpu"]),
    ("GPU driver", lambda r, d: g(d, "gpu", 0, "driver_version")),
    ("Boot mode", lambda r, d: g(d, "firmware", "type")),
    ("Secure Boot", lambda r, d: _fw(d, "secure_boot")),
    ("TPM present", lambda r, d: _fw(d, "tpm_present")),
    ("TPM version", lambda r, d: g(d, "firmware", "tpm_version")),
    ("IP address", lambda r, d: r["ip"]),
    ("MAC address", lambda r, d: r["mac"]),
    ("Workgroup / domain", lambda r, d: d.get("workgroup_or_domain", "")),
    ("Windows 11 readiness", lambda r, d: analysis.plan(d)["win11"]["label"]),
    ("Upgrade issues", lambda r, d: "; ".join(analysis.plan(d)["issues"])),
    ("Recommended action", lambda r, d: analysis.plan(d)["action"]),
    ("First seen", lambda r, d: when(r["first_seen"])),
    ("Last seen", lambda r, d: when(r["last_seen"])),
    ("Scanner version", lambda r, d: d.get("scanner_version", "")),
]
HEADERS = [h for h, _ in CSV_COLUMNS]


def _csv_safe(v):
    """Stop Excel running text such as =cmd(...) that came from a PC or a typed field."""
    if isinstance(v, str) and v[:1] in ("=", "+", "-", "@", "\t", "\r") and not v.startswith('="'):
        return "'" + v
    return v


def csv_export(pcs):
    buf = io.StringIO()
    w = csv.writer(buf)
    w.writerow(["No."] + HEADERS)
    for n, p in enumerate(pcs, 1):
        w.writerow([n] + [_csv_safe(fn(p["r"], p["d"])) for _, fn in CSV_COLUMNS])
    return ("\ufeff" + buf.getvalue()).encode("utf-8")   # BOM so Excel reads UTF-8 correctly


def _inv_style(header, value, plan):
    if header == "RAM total (GB)" and isinstance(value, int) and value < LOW_RAM_GB:
        return "bad"
    if header == "Has HDD" and value == "Yes":
        return "warn"
    if header == "Windows 11 readiness":
        return {"not_ready": "bad", "needs_settings": "warn", "unknown": "warn",
                "ready": "good", "already": "good"}.get(plan["win11"]["status"], "default")
    if header == "Recommended action":
        return {3: "bad", 2: "warn", 1: "warn"}.get(plan["severity"], "good")
    return "default"


def _widths(rows, header_count):
    widths = []
    for c in range(header_count):
        longest = max((len(str(r[c][0] if isinstance(r[c], tuple) else r[c]))
                       for r in rows if c < len(r)), default=8)
        widths.append(max(10, min(longest + 2, 55)))
    return widths


def _count_rows(counter, order=None):
    items = sorted(counter.items(), key=order or (lambda kv: (-kv[1], kv[0])))
    return [[k, v] for k, v in items]


def xlsx_export(pcs):
    now = time.time()
    total = len(pcs)
    online = sum(1 for p in pcs if now - p["r"]["last_seen"] <= ONLINE_SECONDS)
    storage_gb = sum(_total_storage_gb(p["d"]) or 0 for p in pcs)

    # --- Summary sheet ---
    summary = [
        [("LabTrack - Computer Lab Inventory Report", "title")],
        [f"Generated {datetime.now():%Y-%m-%d %H:%M}"], [],
        [("Key figures", "header"), ("", "header")],
        ["Computers in inventory", total],
        ["Reporting now (last 12 min)", online],
        ["Total RAM (GB)", sum(p["r"]["ram_gb"] for p in pcs)],
        ["Total storage (TB)", round(storage_gb / 1000, 1)],
        [f"PCs with under {LOW_RAM_GB} GB RAM", sum(1 for p in pcs if p["r"]["ram_gb"] < LOW_RAM_GB)],
        ["PCs with only HDD storage", sum(1 for p in pcs if p["plan"]["needs_ssd"])],
        ["PCs needing action", sum(1 for p in pcs if p["plan"]["severity"] > 0)],
        [],
    ]

    def section(title, counter, order=None):
        summary.append([(title, "header"), ("PCs", "header")])
        summary.extend(_count_rows(counter, order))
        summary.append([])

    section("RAM size", Counter(f"{p['r']['ram_gb']} GB" for p in pcs),
            lambda kv: int(kv[0].split()[0]))
    section("RAM type", Counter(p["r"]["ram_type"] or "Unknown" for p in pcs))
    section("Storage type", Counter(
        t for p in pcs for t in {x.get("type", "Unknown") for x in _disks(p["d"])} or {"None"}))
    section("Operating system", Counter(p["r"]["os"] or "Unknown" for p in pcs))
    section("Windows 11 readiness", Counter(p["plan"]["win11"]["label"] for p in pcs))
    section("Recommended action", Counter(p["plan"]["action"] for p in pcs))
    section("CPU model", Counter(short_cpu(p["r"]["cpu"]) or "Unknown" for p in pcs))

    # --- Inventory sheet ---
    inv = [[("No.", "header")] + [(h, "header") for h in HEADERS]]
    for n, p in enumerate(pcs, 1):
        row = [n]
        for h, fn in CSV_COLUMNS:
            v = fn(p["r"], p["d"])
            row.append((v, _inv_style(h, v, p["plan"])))
        inv.append(row)

    # --- Upgrade list ---
    up_headers = ["No.", "PC name", "Assigned to", "Recommended action", "Issues", "Windows 11 readiness",
                  "CPU", "RAM", "Storage", "Operating system", "IP address"]
    up = [[(h, "header") for h in up_headers]]
    n_up = 0
    for p in sorted(pcs, key=lambda x: (-x["plan"]["severity"], x["r"]["hostname"].lower())):
        pl = p["plan"]
        if pl["severity"] == 0:
            continue
        n_up += 1
        r = p["r"]
        style = {3: "bad", 2: "warn"}.get(pl["severity"], "default")
        up.append([n_up, r["hostname"], r.get("a_name", ""), (pl["action"], style), "; ".join(pl["issues"]), pl["win11"]["label"],
                   short_cpu(r["cpu"]), f"{r['ram_gb']} GB {r['ram_type']}", r["storage"],
                   r["os"], r["ip"]])

    # --- one row per person ---
    users_rows = [[(h, "header") for h in ("No.", "PC name", "Name", "Branch", "Year", "Roll no", "Email")]]
    for p in pcs:
        for u in p["r"].get("users", []):
            users_rows.append([len(users_rows), p["r"]["hostname"], u["name"], u["branch"], u["year"],
                               u["roll"], u["email"]])

    # --- Changes ---
    ch = [[(h, "header") for h in ("When", "PC name", "Component", "Before", "After")]]
    for c in recent_changes(1000):
        ch.append([when(c["at"]), c["hostname"], c["field"], c["old"], c["new"]])

    return build_xlsx([
        {"name": "Summary", "rows": summary, "widths": [38, 14]},
        {"name": "Inventory", "rows": inv, "widths": _widths(inv, len(HEADERS) + 1),
         "freeze_row": 1, "header_row": 1, "autofilter": 1},
        {"name": "Upgrade list", "rows": up, "widths": _widths(up, len(up_headers)),
         "freeze_row": 1, "header_row": 1, "autofilter": 1},
        {"name": "PC users", "rows": users_rows, "widths": [6, 20, 24, 16, 8, 12, 32],
         "freeze_row": 1, "header_row": 1, "autofilter": 1},
        {"name": "Hardware changes", "rows": ch, "widths": [18, 18, 18, 45, 45],
         "freeze_row": 1, "header_row": 1, "autofilter": 1},
    ])


# --------------------------------------------------------------------------
# Login: salted password hash + sessions
# --------------------------------------------------------------------------
def _hash_pw(password, salt, iterations):
    return hashlib.pbkdf2_hmac("sha256", password.encode("utf-8"), salt, iterations)


def has_password():
    return AUTH_FILE.exists()


def save_password(password):
    salt = secrets.token_bytes(16)
    AUTH_FILE.write_text(json.dumps({
        "algo": "pbkdf2_sha256", "iterations": PBKDF2_ITERATIONS,
        "salt": salt.hex(), "hash": _hash_pw(password, salt, PBKDF2_ITERATIONS).hex(),
    }), encoding="utf-8")
    try:
        os.chmod(AUTH_FILE, 0o600)
    except OSError:
        pass
    with SESSION_LOCK:
        SESSIONS.clear()                    # a new password logs everyone out


def check_password(password):
    try:
        data = json.loads(AUTH_FILE.read_text(encoding="utf-8"))
        salt, expected = bytes.fromhex(data["salt"]), bytes.fromhex(data["hash"])
        iterations = int(data["iterations"])
    except (OSError, ValueError, KeyError):
        return False
    return hmac.compare_digest(_hash_pw(password, salt, iterations), expected)


def prompt_new_password():
    while True:
        first = getpass.getpass("Choose the LabTrack dashboard password (at least 8 characters): ")
        if len(first) < 8:
            print("Too short - use at least 8 characters.")
            continue
        if first != getpass.getpass("Type it again: "):
            print("The two entries did not match.")
            continue
        save_password(first)
        print("Password saved. Only a salted hash is stored (auth.json).")
        return


def create_session():
    token = secrets.token_urlsafe(32)
    now = time.time()
    with SESSION_LOCK:
        for old in [t for t, v in SESSIONS.items() if v["exp"] < now]:
            del SESSIONS[old]
        SESSIONS[token] = {"csrf": secrets.token_urlsafe(16), "exp": now + SESSION_SECONDS}
    return token


# --------------------------------------------------------------------------
# HTML
# --------------------------------------------------------------------------
def esc(value, quote=True):
    return html.escape("" if value is None else str(value), quote)

CSS = """
:root{--bg:#f6f7f9;--card:#fff;--fg:#1c2330;--muted:#6b7482;--line:#e3e6ea;
--accent:#2b6cb0;--ok:#1f9d55;--warn:#c05621;--bad:#c53030}
@media (prefers-color-scheme:dark){:root{--bg:#12161c;--card:#1b212a;--fg:#e6e9ee;
--muted:#9aa4b2;--line:#2a323d;--accent:#63a4ff;--ok:#3ecf7a;--warn:#f0a35e;--bad:#ff7b7b}}
*{box-sizing:border-box}
body{margin:0;font:14px/1.45 system-ui,"Segoe UI",Arial,sans-serif;background:var(--bg);color:var(--fg)}
a{color:var(--accent);text-decoration:none} a:hover{text-decoration:underline}
header{padding:14px 24px;background:var(--card);border-bottom:1px solid var(--line);
display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:10px}
header h1{margin:0;font-size:20px}
nav a{padding:6px 12px;border-radius:8px;color:var(--fg)} nav a.on{background:var(--accent);color:#fff}
nav a:hover{text-decoration:none;background:var(--line)} nav a.on:hover{background:var(--accent)}
main{padding:20px 24px;max-width:1400px;margin:0 auto}
.cards{display:grid;grid-template-columns:repeat(auto-fit,minmax(160px,1fr));gap:12px;margin-bottom:18px}
.card{background:var(--card);border:1px solid var(--line);border-radius:10px;padding:14px 16px}
.card b{display:block;font-size:26px} .card span{color:var(--muted)}
.tools{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:12px}
input#q{padding:8px 10px;border:1px solid var(--line);border-radius:8px;min-width:240px;
background:var(--card);color:var(--fg)}
.chip{padding:6px 12px;border:1px solid var(--line);border-radius:999px;background:var(--card);
color:var(--fg);cursor:pointer;font:inherit}
.chip.on{background:var(--accent);border-color:var(--accent);color:#fff}
.btn{padding:7px 12px;border:1px solid var(--line);border-radius:8px;background:var(--card);
color:var(--fg);cursor:pointer;font:inherit}
.wrap{overflow-x:auto;background:var(--card);border:1px solid var(--line);border-radius:10px}
table{border-collapse:collapse;width:100%}
th,td{padding:9px 12px;text-align:left;border-bottom:1px solid var(--line);white-space:nowrap}
td.wrapcell{white-space:normal;min-width:220px}
#t th{cursor:pointer;user-select:none;color:var(--muted);font-weight:600}
tr:last-child td{border-bottom:0}
.dot{display:inline-block;width:9px;height:9px;border-radius:50%;margin-right:8px;background:var(--muted)}
.dot.on{background:var(--ok)}
.warn{color:var(--warn);font-weight:600} .bad{color:var(--bad);font-weight:600} .ok{color:var(--ok)}
.kv th{width:190px;color:var(--muted);font-weight:600}
h2{font-size:16px;margin:22px 0 8px}
pre{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:12px;overflow:auto}
.muted{color:var(--muted)}
.ipgrid{display:grid;grid-template-columns:repeat(auto-fill,minmax(44px,1fr));gap:4px}
.ip{padding:6px 0;text-align:center;border-radius:6px;font-size:12px;border:1px solid var(--line);
background:var(--card);cursor:default}
.ip.lab_on{background:rgba(31,157,85,.35)} .ip.lab_off{background:rgba(31,157,85,.12)}
.ip.windows{background:rgba(43,108,176,.35)} .ip.other{background:rgba(192,86,33,.30)}
.ip.free{color:var(--muted)} .ip.server{outline:2px solid var(--accent)}
.ip.key{display:inline-block;width:18px;padding:0 0;vertical-align:middle}
td.num,th.num{color:var(--muted);text-align:right;width:40px}
header .right a{padding:6px 10px}
.login{max-width:340px;margin:12vh auto;padding:26px;background:var(--card);
border:1px solid var(--line);border-radius:12px}
.login h1{margin:0 0 6px;font-size:22px}
.login input{width:100%;padding:10px;margin:12px 0;border:1px solid var(--line);border-radius:8px;
background:var(--bg);color:var(--fg);font:inherit}
.assign{display:flex;flex-wrap:wrap;gap:10px;align-items:flex-end;margin-bottom:6px}
.assign label{display:flex;flex-direction:column;font-size:12px;color:var(--muted)}
.assign input,td input,textarea{padding:7px 9px;border:1px solid var(--line);border-radius:6px;
background:var(--card);color:var(--fg);font:inherit}
.assign input{min-width:150px}
.plus{font-weight:700;font-size:15px;padding:2px 12px}
.rm{color:var(--bad)}
tr.addrow td{border-bottom:2px solid var(--line);padding:4px 12px}
@media print{
 @page{size:A4 landscape;margin:10mm}
 body{background:#fff;color:#000;font-size:11px} header,.noprint{display:none!important}
 main{padding:0;max-width:none} .card,.wrap{border:1px solid #999;background:#fff}
 th,td{white-space:normal;padding:4px 6px} .card b{font-size:18px}
 .warn,.bad,.ok{color:#000}
}
"""

JS = """
const rows=[...document.querySelectorAll('#t tbody tr')];
let filt='all';
function renumber(){
  let k=0;
  document.querySelectorAll('#t tbody tr').forEach(r=>{
    if(r.style.display!=='none'){k++; r.cells[0].textContent=k;}
  });
}
function apply(){
  const q=document.getElementById('q').value.toLowerCase();
  let n=0;
  rows.forEach(r=>{
    let ok=r.dataset.text.includes(q);
    if(filt==='low')ok=ok&&+r.dataset.ram<%LOW%;
    if(filt==='hdd')ok=ok&&r.dataset.hdd==='1';
    if(filt==='nvme')ok=ok&&r.dataset.nvme==='1';
    if(filt==='off')ok=ok&&r.dataset.online==='0';
    if(filt==='w11')ok=ok&&r.dataset.w11==='not_ready';
    r.style.display=ok?'':'none'; if(ok)n++;
  });
  document.getElementById('count').textContent=n;
  renumber();
}
document.getElementById('q').addEventListener('input',apply);
document.querySelectorAll('.chip').forEach(c=>c.addEventListener('click',()=>{
  document.querySelectorAll('.chip').forEach(x=>x.classList.remove('on'));
  c.classList.add('on'); filt=c.dataset.f; apply();
}));
document.querySelectorAll('#t th').forEach((th,i)=>th.addEventListener('click',()=>{
  if(i===0)return;
  const asc=th.dataset.asc!=='1'; th.dataset.asc=asc?'1':'0';
  const tb=document.querySelector('#t tbody');
  [...tb.rows].sort((a,b)=>{
    const x=a.cells[i].dataset.v??a.cells[i].textContent.trim();
    const y=b.cells[i].dataset.v??b.cells[i].textContent.trim();
    const nx=parseFloat(x), ny=parseFloat(y);
    const c=(!isNaN(nx)&&!isNaN(ny))?nx-ny:x.localeCompare(y);
    return asc?c:-c;
  }).forEach(r=>tb.appendChild(r));
  renumber();
}));
apply();
""".replace("%LOW%", str(LOW_RAM_GB))

NAV = [("/", "Dashboard"), ("/upgrade", "Upgrade planner"), ("/changes", "Hardware changes"),
       ("/assign", "Assignments"), ("/network", "Network / IPs"), ("/report", "Printable report")]


def page(title, body, active="/"):
    nav = "".join(f"<a href='{u}' class='{'on' if u == active else ''}'>{esc(n)}</a>" for u, n in NAV)
    return (
        "<!doctype html><html lang='en'><head><meta charset='utf-8'>"
        "<meta name='viewport' content='width=device-width,initial-scale=1'>"
        f"<title>{esc(title)}</title><style>{CSS}</style></head><body>"
        f"<header><h1>LabTrack</h1><nav>{nav}</nav><span class='right'>"
        f"<a href='/settings'>Settings</a><a href='/logout'>Log out</a></span></header>{body}</body></html>"
    )


def w11_tag(plan):
    st = plan["win11"]["status"]
    cls = {"already": "ok", "ready": "ok", "needs_settings": "warn",
           "not_ready": "bad", "unknown": "warn"}[st]
    return f"<span class='{cls}'>{esc(plan['win11']['label'])}</span>"


def cards(items):
    return "<div class='cards'>" + "".join(
        f"<div class='card'><b>{v}</b><span>{esc(label)}</span></div>" for v, label in items) + "</div>"


def dashboard_html(pcs):
    now = time.time()
    total = len(pcs)
    online = sum(1 for p in pcs if now - p["r"]["last_seen"] <= ONLINE_SECONDS)
    low = sum(1 for p in pcs if p["r"]["ram_gb"] < LOW_RAM_GB)
    hdd = sum(1 for p in pcs if p["r"]["has_hdd"])
    blocked = sum(1 for p in pcs if p["plan"]["win11"]["status"] == "not_ready")
    changes7 = count_changes_since(7 * 86400)

    trs = []
    for p in pcs:
        r = p["r"]
        is_on = now - r["last_seen"] <= ONLINE_SECONDS
        text = " ".join(str(r[c] or "") for c in
                        ("hostname", "manufacturer", "model", "serial", "os", "cpu",
                         "ram_type", "storage", "gpu", "ip", "mac",
                         "a_name", "a_branch", "a_year", "a_roll", "a_email")).lower()
        seen_full = datetime.fromtimestamp(r["last_seen"]).strftime("%Y-%m-%d %H:%M:%S")
        ram_cls = " class='warn'" if r["ram_gb"] < LOW_RAM_GB else ""
        sto_cls = " class='warn'" if r["has_hdd"] else ""
        who_tip = "\n".join(
            f"{u['name'] or '-'}: " + ", ".join(x for x in (u["branch"], u["year"], u["roll"], u["email"]) if x)
            for u in r["users"])
        who_html = esc(r["a_name"]) if r["a_name"] else "<span class='muted'>-</span>"
        trs.append(
            f"<tr data-text='{esc(text, quote=True)}' data-ram='{r['ram_gb']}' "
            f"data-hdd='{r['has_hdd']}' data-nvme='{r['has_nvme']}' "
            f"data-online='{int(is_on)}' data-w11='{p['plan']['win11']['status']}'>"
            f"<td class='num'></td>"
            f"<td><span class='dot {'on' if is_on else ''}'></span>"
            f"<a href='/pc/{r['id']}'>{esc(r['hostname'])}</a></td>"
            f"<td title='{esc(who_tip, quote=True)}'>{who_html}</td>"
            f"<td>{esc(short_cpu(r['cpu']))}</td>"
            f"<td data-v='{r['ram_gb']}'{ram_cls}>{r['ram_gb']} GB {esc(r['ram_type'])}</td>"
            f"<td{sto_cls}>{esc(r['storage'])}</td>"
            f"<td>{esc(r['os'])}</td>"
            f"<td>{w11_tag(p['plan'])}</td>"
            f"<td>{esc(r['ip'])}</td>"
            f"<td data-v='{r['last_seen']}' title='{seen_full}'>{ago(r['last_seen'], now)}</td>"
            f"</tr>"
        )

    if not trs:
        table = ("<p class='muted'>No computers have reported yet. On a lab PC, run "
                 "<b>install_agent.bat</b> as administrator.</p>")
    else:
        table = (
            "<div class='wrap'><table id='t'><thead><tr><th class='num'>#</th><th>PC</th><th>Assigned to</th><th>CPU</th><th>RAM</th>"
            "<th>Storage</th><th>OS</th><th>Windows 11</th><th>IP</th><th>Last seen</th></tr></thead><tbody>"
            + "".join(trs) + "</tbody></table></div>"
        )

    body = (
        "<main>"
        + cards([(total, "Computers"), (online, "Online now (last 12 min)"),
                 (low, f"Under {LOW_RAM_GB} GB RAM"), (hdd, "Using an HDD"),
                 (blocked, "Not Windows 11 ready"), (changes7, "Hardware changes (7 days)")])
        + "<div class='tools'><input id='q' placeholder='Search PC, user, roll, CPU, IP...' autofocus>"
        "<button class='chip on' data-f='all'>All</button>"
        f"<button class='chip' data-f='low'>RAM &lt; {LOW_RAM_GB} GB</button>"
        "<button class='chip' data-f='hdd'>Has HDD</button>"
        "<button class='chip' data-f='nvme'>NVMe</button>"
        "<button class='chip' data-f='w11'>Not Win 11 ready</button>"
        "<button class='chip' data-f='off'>Offline</button>"
        "<span class='muted'>Showing <b id='count'>0</b></span>"
        "<span style='flex:1'></span>"
        "<a class='btn' href='/export.xlsx'>Excel report (.xlsx)</a>"
        "<a class='btn' href='/export.csv'>CSV</a>"
        "<a class='btn' href='/report'>Print / PDF</a></div>"
        f"{table}</main><script>{JS}</script>"
    )
    return page("LabTrack", body, "/")


def upgrade_html(pcs):
    todo = sorted((p for p in pcs if p["plan"]["severity"] > 0),
                  key=lambda p: (-p["plan"]["severity"], p["r"]["hostname"].lower()))
    n_replace = sum(1 for p in pcs if p["plan"]["replace"])
    n_ram = sum(1 for p in pcs if p["plan"]["needs_ram"] and not p["plan"]["replace"])
    n_ssd = sum(1 for p in pcs if p["plan"]["needs_ssd"] and not p["plan"]["replace"])
    n_w11 = sum(1 for p in pcs if p["plan"]["action"] in
                ("Upgrade to Windows 11",
                 "Change BIOS settings (TPM / Secure Boot / UEFI), then upgrade to Windows 11"))

    rows = []
    for n, p in enumerate(todo, 1):
        r, pl = p["r"], p["plan"]
        cls = {3: "bad", 2: "warn"}.get(pl["severity"], "")
        rows.append(
            f"<tr><td class='num'>{n}</td><td><a href='/pc/{r['id']}'>{esc(r['hostname'])}</a></td>"
            f"<td>{esc(r['a_name'])}</td>"
            f"<td class='wrapcell {cls}'>{esc(pl['action'])}</td>"
            f"<td class='wrapcell'>{esc('; '.join(pl['issues']))}</td>"
            f"<td>{esc(short_cpu(r['cpu']))}</td>"
            f"<td>{r['ram_gb']} GB {esc(r['ram_type'])}</td>"
            f"<td>{esc(r['storage'])}</td><td>{esc(r['os'])}</td></tr>")
    table = ("<div class='wrap'><table><thead><tr><th class='num'>#</th><th>PC</th><th>Assigned to</th>"
             "<th>Recommended action</th><th>Why</th><th>CPU</th><th>RAM</th><th>Storage</th><th>OS</th></tr></thead><tbody>"
             + "".join(rows) + "</tbody></table></div>") if rows else \
        "<p class='muted'>Nothing to upgrade. All reporting PCs look fine.</p>"

    body = (
        "<main><h2 style='margin-top:0'>Upgrade planner</h2>"
        + cards([(len(todo), "PCs needing action"), (n_replace, "Replace (old platform)"),
                 (n_ram, "Need more RAM"), (n_ssd, "Need an SSD"), (n_w11, "Ready to move to Windows 11")])
        + "<p class='muted'>Windows 11 readiness is an estimate from CPU model, TPM, UEFI/Secure Boot, "
          "RAM and disk size. Confirm borderline PCs with Microsoft's PC Health Check.</p>"
        + table + "<p><a class='btn' href='/export.xlsx'>Excel report (.xlsx)</a></p></main>"
    )
    return page("Upgrade planner", body, "/upgrade")


def changes_html():
    items = recent_changes(300)
    rows = "".join(
        f"<tr><td>{when(c['at'])}</td><td><a href='/pc/{c['computer_id']}'>{esc(c['hostname'])}</a></td>"
        f"<td>{esc(c['field'])}</td><td class='wrapcell'>{esc(c['old'] or '-')}</td>"
        f"<td class='wrapcell'>{esc(c['new'] or '-')}</td></tr>" for c in items)
    table = ("<div class='wrap'><table><thead><tr><th>When</th><th>PC</th><th>Component</th>"
             "<th>Before</th><th>After</th></tr></thead><tbody>" + rows + "</tbody></table></div>") \
        if rows else "<p class='muted'>No hardware changes detected yet. Changes appear when a PC's " \
                     "next full scan differs from the previous one.</p>"
    return page("Hardware changes",
                "<main><h2 style='margin-top:0'>Hardware changes</h2>" + table + "</main>", "/changes")


def kv(rows):
    return ("<div class='wrap'><table class='kv'>" + "".join(
        f"<tr><th>{esc(k)}</th><td>{esc(str(v))}</td></tr>" for k, v in rows if v not in ("", None)
    ) + "</table></div>")


def grid(headers, rows):
    if not rows:
        return "<p class='muted'>Nothing reported.</p>"
    head = "".join(f"<th>{esc(h)}</th>" for h in headers)
    body = "".join("<tr>" + "".join(f"<td>{esc(str(c))}</td>" for c in r) + "</tr>" for r in rows)
    return f"<div class='wrap'><table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table></div>"


def csrf_input(csrf):
    return f"<input type='hidden' name='csrf' value='{esc(csrf, quote=True)}'>"


USERS_JS = """
let nfc=0;
function addUser(btn){
  const csrf=document.getElementById('csrfval').value, fid='nf'+(++nfc);
  const f=document.createElement('form'); f.id=fid; f.method='post'; f.action='/user/save';
  [['csrf',csrf],['computer_id',btn.dataset.id],['user_id','0'],['return_to','assign']].forEach(function(p){
    const i=document.createElement('input'); i.type='hidden'; i.name=p[0]; i.value=p[1]; f.appendChild(i);});
  document.body.appendChild(f);
  const tr=document.createElement('tr');
  function cell(el){const c=document.createElement('td'); if(el)c.appendChild(el); tr.appendChild(c); return c;}
  cell(null); cell(null).textContent=btn.dataset.pc;
  ['name','branch','year','roll','email'].forEach(function(n,k){
    const inp=document.createElement('input'); inp.name=n; inp.maxLength=200;
    inp.setAttribute('form',fid); inp.style.width=[160,110,70,100,200][k]+'px'; cell(inp);});
  const sb=document.createElement('button'); sb.className='btn'; sb.textContent='Save';
  sb.setAttribute('form',fid); cell(sb); cell(null);
  btn.closest('tr').before(tr); tr.querySelector('input').focus();
}
function addUserForm(){
  const box=document.getElementById('userforms');
  box.appendChild(document.getElementById('usertpl').content.cloneNode(true));
  const i=box.lastElementChild.querySelector('input[name=name]'); if(i)i.focus();
}
"""


def user_form(r, u, csrf, return_to):
    """One row of boxes for one user of a PC (u is None for a blank row)."""
    u = u or {}

    def field(label, name):
        return (f"<label>{label}<input name='{name}' maxlength='200' "
                f"value='{esc(u.get(name, ''), quote=True)}'></label>")
    remove = ("<button class='btn rm' formaction='/user/delete' formnovalidate "
              "onclick=\"return confirm('Remove this user from the PC?')\">&times; Remove</button>"
              ) if u.get("id") else ""
    return ("<form class='assign' method='post' action='/user/save'>" + csrf_input(csrf)
            + f"<input type='hidden' name='computer_id' value='{int(r['id'])}'>"
            + f"<input type='hidden' name='user_id' value='{int(u.get('id', 0))}'>"
            + f"<input type='hidden' name='return_to' value='{return_to}'>"
            + field("Name", "name") + field("Branch", "branch") + field("Year", "year")
            + field("Roll no", "roll") + field("Email", "email")
            + "<button class='btn'>Save</button>" + remove + "</form>")


def users_section(r, csrf):
    forms = "".join(user_form(r, u, csrf, "pc") for u in r["users"]) or user_form(r, None, csrf, "pc")
    return ("<h2>Assigned users</h2><div id='userforms'>" + forms + "</div>"
            "<template id='usertpl'>" + user_form(r, None, csrf, "pc") + "</template>"
            "<p><button type='button' class='btn plus' onclick='addUserForm()' "
            "title='Add another user to this PC'>+ Add user</button></p>"
            "<p class='muted'>Fill in the boxes and press Save. Press <b>+</b> to add another person to this PC; "
            "&times; Remove deletes one user.</p><script>" + USERS_JS + "</script>")


def detail_html(pc_id, csrf=""):
    with closing(db()) as con:
        row = con.execute(PC_SELECT + " WHERE c.id=?", (pc_id,)).fetchone()
        if row:
            r = norm_row(row)
            attach_users(con, [r])
    if not row:
        return None
    try:
        d = json.loads(r["data"]) if r["data"] else {}
    except ValueError:
        d = {}
    plan = analysis.plan(d)
    now = time.time()
    seen = datetime.fromtimestamp(r["last_seen"]).strftime("%Y-%m-%d %H:%M:%S")

    mods = [[m.get("slot", ""), f"{m.get('size_gb', '')} GB", m.get("type", ""),
             f"{m.get('speed_mhz', '')} MHz", m.get("manufacturer", ""), m.get("part_number", "")]
            for m in g(d, "memory", "modules", default=[]) if isinstance(m, dict)]
    disks = [[x.get("size", ""), x.get("type", ""), x.get("model", ""), x.get("interface", ""),
              x.get("health", ""), x.get("serial_number", "")] for x in _disks(d)]
    gpus = [[x.get("name", ""), x.get("driver_version", "")]
            for x in g(d, "gpu", default=[]) if isinstance(x, dict)]
    nics = [[x.get("name", ""), x.get("mac", ""), ", ".join(x.get("ipv4", []) or []),
             "virtual" if x.get("virtual") else ""]
            for x in g(d, "network", "adapters", default=[]) if isinstance(x, dict)]
    hist = [[when(c["at"]), c["field"], c["old"] or "-", c["new"] or "-"]
            for c in recent_changes(100, computer_id=pc_id)]

    body = (
        f"<main><h2 style='margin-top:0'>{esc(r['hostname'])} "
        "<a class='btn' href='/' style='font-size:13px;font-weight:400'>&larr; All computers</a></h2>"
        + users_section(r, csrf)
        + "<h2>Overview</h2>"
        + kv([
            ("Last seen", f"{seen} ({ago(r['last_seen'], now)})"),
            ("Last full scan", f"{when(r['last_inventory'] or r['last_seen'])}"),
            ("First seen", when(r["first_seen"])),
            ("Computer", f"{r['manufacturer']} {r['model']}".strip()),
            ("Serial number", r["serial"] or "(not set by manufacturer)"),
            ("System UUID", d.get("system_uuid", "")),
            ("Operating system", f"{g(d,'os','name')} (build {g(d,'os','build')}, {g(d,'os','architecture')})"),
            ("OS installed", g(d, "os", "install_date")),
            ("Processor", f"{g(d,'cpu','name')} - {g(d,'cpu','cores')} cores / {g(d,'cpu','threads')} threads"),
            ("Motherboard", f"{g(d,'motherboard','manufacturer')} {g(d,'motherboard','model')}".strip()),
            ("BIOS", f"{g(d,'bios','version')} ({g(d,'bios','date')})"),
            ("Boot mode / Secure Boot / TPM",
             f"{g(d,'firmware','type') or '?'} / {_fw(d,'secure_boot') or '?'} / "
             f"{g(d,'firmware','tpm_version') or ('none' if g(d,'firmware','tpm_present',default=None) is False else '?')}"),
            ("IP address", r["ip"]),
            ("MAC address", r["mac"]),
            ("Scanner version", d.get("scanner_version", "")),
        ])
        + "<h2>Upgrade advice</h2>"
        + kv([("Windows 11", plan["win11"]["label"]), ("Recommended action", plan["action"]),
              ("Issues", "; ".join(plan["issues"]) or "None")])
        + f"<h2>Memory - {r['ram_gb']} GB {esc(r['ram_type'])}</h2>"
        + grid(["Slot", "Size", "Type", "Speed", "Maker", "Part number"], mods)
        + "<h2>Storage</h2>" + grid(["Size", "Type", "Model", "Interface", "Health", "Serial"], disks)
        + "<h2>Graphics</h2>" + grid(["GPU", "Driver"], gpus)
        + "<h2>Network adapters</h2>" + grid(["Adapter", "MAC", "IPv4", ""], nics)
        + "<h2>Hardware history</h2>" + grid(["When", "Component", "Before", "After"], hist)
        + "<h2>Raw report</h2><details><summary>Show JSON</summary><pre>"
        + esc(json.dumps(d, indent=2, ensure_ascii=False)) + "</pre></details></main>"
    )
    return page(r["hostname"], body, "/")


def login_html(error=""):
    err = f"<p class='bad'>{esc(error)}</p>" if error else ""
    return ("<!doctype html><html lang='en'><head><meta charset='utf-8'>"
            "<meta name='viewport' content='width=device-width,initial-scale=1'><title>LabTrack login</title>"
            f"<style>{CSS}</style></head><body><div class='login'><h1>LabTrack</h1>"
            "<p class='muted'>Enter the dashboard password.</p>" + err +
            "<form method='post' action='/login'><input type='password' name='password' "
            "placeholder='Password' autofocus required><button class='btn' style='width:100%'>Log in</button>"
            "</form></div></body></html>")


def assign_html(pcs, csrf, msg=""):
    forms, rows = [], []

    def cell(fid, name, value, width):
        return (f"<td><input form='{fid}' name='{name}' maxlength='200' "
                f"value='{esc(value, quote=True)}' style='width:{width}px'></td>")

    for n, p in enumerate(pcs, 1):
        r = p["r"]
        users = r["users"] or [None]
        for i, u in enumerate(users):
            uid = u["id"] if u else 0
            fid = f"u{uid}" if u else f"b{r['id']}"
            forms.append(
                f"<form id='{fid}' method='post' action='/user/save'>{csrf_input(csrf)}"
                f"<input type='hidden' name='computer_id' value='{r['id']}'>"
                f"<input type='hidden' name='user_id' value='{uid}'>"
                f"<input type='hidden' name='return_to' value='assign'></form>")
            u = u or {}
            first = i == 0
            remove = (f"<button class='btn rm' form='{fid}' formaction='/user/delete' formnovalidate "
                      f"onclick=\"return confirm('Remove this user?')\" title='Remove this user'>&times;</button>"
                      if uid else "")
            rows.append(
                (f"<tr id='pc{r['id']}'>" if first else "<tr>")
                + f"<td class='num'>{n if first else ''}</td>"
                + (f"<td><a href='/pc/{r['id']}'>{esc(r['hostname'])}</a></td>" if first else "<td></td>")
                + cell(fid, "name", u.get("name", ""), 160) + cell(fid, "branch", u.get("branch", ""), 110)
                + cell(fid, "year", u.get("year", ""), 70) + cell(fid, "roll", u.get("roll", ""), 100)
                + cell(fid, "email", u.get("email", ""), 200)
                + f"<td><button class='btn' form='{fid}'>Save</button></td><td>{remove}</td></tr>")
        rows.append(
            f"<tr class='addrow'><td></td><td colspan='8'>"
            f"<button type='button' class='btn plus' data-id='{r['id']}' data-pc='{esc(r['hostname'], quote=True)}' "
            f"onclick='addUser(this)' title='Add another user to this PC'>+</button> "
            f"<span class='muted'>add another user</span></td></tr>")
    table = ("<div class='wrap'><table><thead><tr><th class='num'>#</th><th>PC</th><th>Name</th>"
             "<th>Branch</th><th>Year</th><th>Roll no</th><th>Email</th><th></th><th></th></tr></thead><tbody>"
             + "".join(rows) + "</tbody></table></div>") if pcs else \
        "<p class='muted'>No computers have reported yet.</p>"
    note = f"<p class='ok'><b>{esc(msg)}</b></p>" if msg else ""
    body = (
        "<main><h2 style='margin-top:0'>Assign users to PCs</h2>" + note
        + "<p class='muted'>Type the details and press <b>Save</b> on that row. Press <b>+</b> under a PC to add "
          "another person to it; <b>&times;</b> removes a user.</p>"
        + f"<input type='hidden' id='csrfval' value='{esc(csrf, quote=True)}'>"
        + "".join(forms) + table
        + "<h2>Import many at once</h2>"
          "<p class='muted'>Paste lines (or copy cells straight from Excel) in this order: "
          "<b>PC name, Name, Branch, Year, Roll no, Email</b>. Use one line per person; several lines with the "
          "same PC name add several users.</p>"
          f"<form method='post' action='/assign/import'>{csrf_input(csrf)}"
          "<textarea name='data' rows='6' style='width:100%;max-width:720px' "
          "placeholder='TIC-CS-L02-P03, Ram Sharma, Computer, 3rd, 21, ram@example.com'></textarea>"
          "<p><button class='btn'>Import</button></p></form></main>"
        + f"<script>{USERS_JS}</script>")
    return page("Assignments", body, "/assign")


def settings_html(csrf, msg="", error=""):
    note = (f"<p class='ok'><b>{esc(msg)}</b></p>" if msg else "") + \
           (f"<p class='bad'>{esc(error)}</p>" if error else "")
    body = (
        "<main><h2 style='margin-top:0'>Settings</h2>" + note
        + "<h2>Change dashboard password</h2>"
          "<form class='assign' method='post' action='/settings/password'>" + csrf_input(csrf)
        + "<label>Current password<input type='password' name='current' required></label>"
          "<label>New password (8+ characters)<input type='password' name='new1' required></label>"
          "<label>New password again<input type='password' name='new2' required></label>"
          "<button class='btn'>Change password</button></form>"
          "<p class='muted'>The password is stored only as a salted hash in auth.json on the server PC. "
          "After changing it, everyone is logged out. The lab PCs' reporting token (config.ini) is separate "
          "and cannot be used to view the dashboard.</p></main>")
    return page("Settings", body, "/settings")


def report_html(pcs):
    now = time.time()
    total = len(pcs)
    online = sum(1 for p in pcs if now - p["r"]["last_seen"] <= ONLINE_SECONDS)
    todo = sorted((p for p in pcs if p["plan"]["severity"] > 0),
                  key=lambda p: (-p["plan"]["severity"], p["r"]["hostname"].lower()))

    inv = "".join(
        f"<tr><td class='num'>{n}</td><td>{esc(p['r']['hostname'])}</td><td>{esc(p['r']['a_name'])}</td>"
        f"<td>{esc(p['r']['manufacturer'])} {esc(p['r']['model'])}</td>"
        f"<td>{esc(short_cpu(p['r']['cpu']))}</td>"
        f"<td>{p['r']['ram_gb']} GB {esc(p['r']['ram_type'])} {esc(str(_ram_speed(p['d'])))}</td>"
        f"<td>{esc(p['r']['storage'])}</td><td>{esc(p['r']['os'])}</td>"
        f"<td>{esc(p['plan']['win11']['label'])}</td><td>{esc(p['r']['ip'])}</td></tr>"
        for n, p in enumerate(pcs, 1))
    up = "".join(
        f"<tr><td class='num'>{n}</td><td>{esc(p['r']['hostname'])}</td><td>{esc(p['r']['a_name'])}</td>"
        f"<td>{esc(p['plan']['action'])}</td>"
        f"<td>{esc('; '.join(p['plan']['issues']))}</td></tr>" for n, p in enumerate(todo, 1))

    body = (
        "<main>"
        "<div class='noprint tools'><button class='btn' onclick='window.print()'>"
        "Print / Save as PDF</button><span class='muted'>In the print window choose "
        "&ldquo;Save as PDF&rdquo; as the printer.</span></div>"
        "<h2 style='margin-top:0'>Computer Lab Inventory Report</h2>"
        f"<p class='muted'>Generated {datetime.now():%Y-%m-%d %H:%M}</p>"
        + cards([(total, "Computers"), (online, "Online now"),
                 (sum(p['r']['ram_gb'] for p in pcs), "Total RAM (GB)"),
                 (sum(1 for p in pcs if p['r']['ram_gb'] < LOW_RAM_GB), f"Under {LOW_RAM_GB} GB RAM"),
                 (sum(1 for p in pcs if p['plan']['needs_ssd']), "HDD only"),
                 (len(todo), "Need action")])
        + "<h2>Upgrade list</h2>"
        + (("<div class='wrap'><table><thead><tr><th class='num'>#</th><th>PC</th><th>Assigned to</th><th>Recommended action</th><th>Why</th></tr>"
            "</thead><tbody>" + up + "</tbody></table></div>") if up else "<p>No upgrades needed.</p>")
        + "<h2>Full inventory</h2><div class='wrap'><table><thead><tr><th class='num'>#</th><th>PC</th><th>Assigned to</th><th>Model</th><th>CPU</th>"
          "<th>RAM</th><th>Storage</th><th>OS</th><th>Windows 11</th><th>IP</th></tr></thead><tbody>"
        + inv + "</tbody></table></div></main>"
    )
    return page("LabTrack report", body, "/report")


# --------------------------------------------------------------------------
# HTTP handler
# --------------------------------------------------------------------------
class Handler(BaseHTTPRequestHandler):
    server_version = "LabTrack/0.9"

    def _send(self, code, body, ctype="text/html; charset=utf-8", extra=None):
        if isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        self.send_header("X-Frame-Options", "DENY")
        self.send_header("X-Content-Type-Options", "nosniff")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, code, obj):
        self._send(code, json.dumps(obj), "application/json")

    def _redirect(self, location, extra=None):
        self.send_response(303)
        self.send_header("Location", location)
        self.send_header("Content-Length", "0")
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()

    def _session(self):
        """(token, session) of the logged-in browser, or (None, None)."""
        try:
            morsel = SimpleCookie(self.headers.get("Cookie", "")).get("lt_session")
        except Exception:
            return None, None
        if not morsel:
            return None, None
        with SESSION_LOCK:
            sess = SESSIONS.get(morsel.value)
            if sess and sess["exp"] >= time.time():
                return morsel.value, sess
        return None, None

    def do_GET(self):
        try:
            path = self.path.split("?", 1)[0]
            stamp = datetime.now().strftime("%Y-%m-%d")
            if path == "/health":
                return self._json(200, {"ok": True})
            if path == "/login":
                return self._send(200, login_html())
            token, sess = self._session()
            if path == "/logout":
                if token:
                    with SESSION_LOCK:
                        SESSIONS.pop(token, None)
                return self._redirect("/login", {"Set-Cookie": "lt_session=; Max-Age=0; Path=/; HttpOnly; SameSite=Lax"})
            if not sess:
                return self._redirect("/login")

            qs = parse_qs(urlparse(self.path).query)
            if path == "/":
                self._send(200, dashboard_html(load_pcs()))
            elif path == "/upgrade":
                self._send(200, upgrade_html(load_pcs()))
            elif path == "/changes":
                self._send(200, changes_html())
            elif path == "/assign":
                self._send(200, assign_html(load_pcs(), sess["csrf"], (qs.get("msg") or [""])[0][:300]))
            elif path == "/settings":
                self._send(200, settings_html(sess["csrf"]))
            elif path == "/network":
                prefix = (qs.get("subnet", [""])[0] or SUBNET).strip()
                if not re.fullmatch(r"\d{1,3}\.\d{1,3}\.\d{1,3}", prefix):
                    self._send(200, page("Network", "<main><p>Could not work out the network range. "
                                         "Open /network?subnet=192.168.0</p></main>", "/network"))
                else:
                    if qs.get("refresh"):
                        NET_CACHE.pop(prefix, None)
                    self._send(200, network_html(prefix, load_pcs(), scan_network(prefix)))
            elif path == "/report":
                self._send(200, report_html(load_pcs()))
            elif path.startswith("/pc/") and path[4:].isdigit():
                body = detail_html(int(path[4:]), sess["csrf"])
                if body is None:
                    self._send(404, page("Not found", "<main><p>Computer not found.</p></main>"))
                else:
                    self._send(200, body)
            elif path == "/export.csv":
                self._send(200, csv_export(load_pcs()), "text/csv; charset=utf-8",
                           {"Content-Disposition": f"attachment; filename=labtrack-{stamp}.csv"})
            elif path == "/export.xlsx":
                self._send(200, xlsx_export(load_pcs()),
                           "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                           {"Content-Disposition": f"attachment; filename=labtrack-{stamp}.xlsx"})
            else:
                self._send(404, page("Not found", "<main><p>Page not found.</p></main>"))
        except Exception:
            traceback.print_exc()
            self._send(500, "Server error")

    # ---- agents (token) ----------------------------------------------------
    def _agent_post(self, route):
        given = self.headers.get("X-Token", "")
        if not TOKEN or not hmac.compare_digest(given.encode(), TOKEN.encode()):
            return self._json(401, {"ok": False, "error": "bad token"})

        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0 or length > MAX_BODY:
            return self._json(400, {"ok": False, "error": "bad size"})

        try:
            data = json.loads(self.rfile.read(length).decode("utf-8"))
        except (ValueError, UnicodeDecodeError):
            return self._json(400, {"ok": False, "error": "bad json"})
        if not isinstance(data, dict) or not data.get("hostname"):
            return self._json(400, {"ok": False, "error": "missing hostname"})

        if route == "/api/inventory":
            if is_empty_report(data):
                print(f"[{datetime.now():%H:%M:%S}] ignored EMPTY report from "
                      f"{s(data.get('hostname'))} - scan failed on that PC")
                return self._json(422, {"ok": False, "error": "empty report"})
            store_report(data)
            print(f"[{datetime.now():%H:%M:%S}] full report from {s(data.get('hostname'))} "
                  f"({self.client_address[0]})")
            self._json(200, {"ok": True})
        else:
            self._json(200, heartbeat(data))

    # ---- browser forms (login + CSRF) -------------------------------------
    def _login(self, form):
        ip = self.client_address[0]
        now = time.time()
        with SESSION_LOCK:
            count, locked_until = LOGIN_FAILS.get(ip, (0, 0))
        if locked_until > now:
            return self._send(429, login_html("Too many wrong attempts. Wait a minute and try again."))
        if check_password(form.get("password", "")):
            with SESSION_LOCK:
                LOGIN_FAILS.pop(ip, None)
            token = create_session()
            return self._redirect("/", {"Set-Cookie": f"lt_session={token}; Max-Age={SESSION_SECONDS}; "
                                                      f"Path=/; HttpOnly; SameSite=Lax"})
        with SESSION_LOCK:
            count += 1
            LOGIN_FAILS[ip] = (0, now + 60) if count >= 5 else (count, 0)
        time.sleep(0.6)                                   # slows down guessing
        self._send(200, login_html("Wrong password."))

    def _form_post(self, route):
        length = int(self.headers.get("Content-Length") or 0)
        if length <= 0 or length > 512 * 1024:
            return self._send(413, "Too large")
        raw = self.rfile.read(length).decode("utf-8", "replace")
        form = {k: v[0] for k, v in parse_qs(raw, keep_blank_values=True).items()}

        if route == "/login":
            return self._login(form)
        token, sess = self._session()
        if not sess:
            return self._redirect("/login")
        if not hmac.compare_digest(form.get("csrf", "").encode(), sess["csrf"].encode()):
            return self._send(403, "Form expired - go back, reload the page and try again.")

        if route in ("/user/save", "/user/delete"):
            raw_cid, raw_uid = form.get("computer_id", ""), form.get("user_id", "")
            cid = int(raw_cid) if raw_cid.isdigit() else 0
            uid = int(raw_uid) if raw_uid.isdigit() else 0
            with closing(db()) as con:
                if con.execute("SELECT 1 FROM computers WHERE id=?", (cid,)).fetchone():
                    if route == "/user/delete":
                        delete_user(con, cid, uid)
                    else:
                        save_user(con, cid, uid, form)
                    con.commit()
            back = f"/pc/{cid}" if form.get("return_to") == "pc" else f"/assign?msg=Saved#pc{cid}"
            return self._redirect(back)

        if route == "/assign/import":
            done, missing = import_assignments(form.get("data", ""))
            msg = f"Imported {done} assignment(s)."
            if missing:
                msg += " No PC found named: " + ", ".join(missing[:10]) + ("..." if len(missing) > 10 else "")
            return self._redirect("/assign?msg=" + quote(msg))

        if route == "/settings/password":
            current, new1, new2 = form.get("current", ""), form.get("new1", ""), form.get("new2", "")
            if not check_password(current):
                return self._send(200, settings_html(sess["csrf"], error="Current password is wrong."))
            if len(new1) < 8:
                return self._send(200, settings_html(sess["csrf"], error="Use at least 8 characters."))
            if new1 != new2:
                return self._send(200, settings_html(sess["csrf"], error="The two new passwords differ."))
            save_password(new1)
            return self._redirect("/login", {"Set-Cookie": "lt_session=; Max-Age=0; Path=/; HttpOnly; SameSite=Lax"})

        self._send(404, "Not found")

    def do_POST(self):
        try:
            route = self.path.split("?", 1)[0]
            if route in ("/api/inventory", "/api/heartbeat"):
                self._agent_post(route)
            else:
                self._form_post(route)
        except Exception:
            traceback.print_exc()
            self._json(500, {"ok": False, "error": "server error"})

    def log_message(self, fmt, *args):       # heartbeats every 5 min would flood the console
        pass


# --------------------------------------------------------------------------
# Network scan: which addresses in 192.168.x.* are used / free
# --------------------------------------------------------------------------
IS_WINDOWS = sys.platform.startswith("win")
NET_CACHE = {}
NET_CACHE_SECONDS = 60
OWN_IP = ""
SUBNET = ""            # e.g. "192.168.0" (taken from config.ini or from this PC's IP)


def _ping(ip):
    cmd = (["ping", "-n", "1", "-w", "400", ip] if IS_WINDOWS
           else ["ping", "-c", "1", "-W", "1", ip])
    extra = {"creationflags": 0x08000000} if IS_WINDOWS else {}     # no console flash
    try:
        r = subprocess.run(cmd, capture_output=True, timeout=5, **extra)
    except (OSError, subprocess.TimeoutExpired):
        return False
    if r.returncode != 0:
        return False
    # Windows says "reply from <gateway>: Destination host unreachable" with exit code 0
    return b"TTL=" in r.stdout.upper() if IS_WINDOWS else True


def _arp_table(prefix):
    """IP -> MAC of devices that answered on the LAN (works even if they block ping)."""
    extra = {"creationflags": 0x08000000} if IS_WINDOWS else {}
    try:
        cmd = ["arp", "-a"] if IS_WINDOWS else ["ip", "neigh"]
        out = subprocess.run(cmd, capture_output=True, timeout=10, **extra).stdout.decode(
            "utf-8", "replace")
    except (OSError, subprocess.TimeoutExpired):
        return {}
    found = {}
    for line in out.splitlines():
        m = re.search(r"(\d+\.\d+\.\d+\.\d+)\s+(?:dev\s+\S+\s+lladdr\s+)?([0-9a-fA-F]{2}(?:[:-][0-9a-fA-F]{2}){5})", line)
        if not m or not m.group(1).startswith(prefix + "."):
            continue
        if IS_WINDOWS and "dynamic" not in line.lower():     # skips broadcast / multicast
            continue
        mac = m.group(2).replace("-", ":").upper()
        if mac != "FF:FF:FF:FF:FF:FF":
            found[m.group(1)] = mac
    return found


def _port_open(ip, port=445, timeout=0.5):
    try:
        with socket.create_connection((ip, port), timeout=timeout):
            return True
    except OSError:
        return False


def scan_network(prefix):
    """Ping every address once, then read the ARP table. Cached for a minute."""
    cached = NET_CACHE.get(prefix)
    if cached and time.time() - cached["at"] < NET_CACHE_SECONDS:
        return cached
    ips = [f"{prefix}.{i}" for i in range(1, 255)]
    with ThreadPoolExecutor(max_workers=64) as pool:
        replied = {ip for ip, ok in zip(ips, pool.map(_ping, ips)) if ok}
    arp = _arp_table(prefix)
    alive = replied | set(arp)
    with ThreadPoolExecutor(max_workers=32) as pool:
        smb = {ip for ip, ok in zip(sorted(alive), pool.map(_port_open, sorted(alive))) if ok}
    result = {"prefix": prefix, "at": time.time(), "alive": alive, "arp": arp, "smb": smb}
    NET_CACHE[prefix] = result
    return result


def _ranges(nums):
    """[1,2,3,5,7,8] -> '1-3, 5, 7-8'"""
    out, start, prev = [], None, None
    for n in sorted(nums):
        if start is None:
            start = prev = n
        elif n == prev + 1:
            prev = n
        else:
            out.append(f"{start}-{prev}" if prev > start else str(start))
            start = prev = n
    if start is not None:
        out.append(f"{start}-{prev}" if prev > start else str(start))
    return ", ".join(out)


def network_html(prefix, pcs, scan):
    now = time.time()
    known = {}
    for p in sorted(pcs, key=lambda x: x["r"]["last_seen"]):       # newest wins on same IP
        if p["r"]["ip"]:
            known[p["r"]["ip"]] = p

    cells, free, windows, others = [], [], [], []
    n_on = n_off = 0
    for i in range(1, 255):
        ip = f"{prefix}.{i}"
        mac = scan["arp"].get(ip, "")
        if ip in known:
            p = known[ip]
            on = now - p["r"]["last_seen"] <= ONLINE_SECONDS
            n_on, n_off = n_on + on, n_off + (not on)
            cls, tip = ("lab_on" if on else "lab_off",
                        f"{p['r']['hostname']} - LabTrack PC ({'online' if on else 'offline, address reserved'})")
        elif ip == OWN_IP:
            cls, tip = "lab_on", "This PC runs the LabTrack server"
        elif ip in scan["alive"]:
            if ip in scan["smb"]:
                cls, tip = "windows", f"Windows PC, not in LabTrack yet {mac}"
                windows.append((ip, mac))
            else:
                cls, tip = "other", f"Other device {mac}"
                others.append((ip, mac))
        else:
            cls, tip = "free", "Free"
            free.append(i)
        if ip == OWN_IP:
            cls += " server"
        cells.append(f"<div class='ip {cls}' title='{esc(ip + ' - ' + tip, quote=True)}'>{i}</div>")

    def table(rows):
        if not rows:
            return "<p class='muted'>None.</p>"
        return ("<div class='wrap'><table><thead><tr><th>IP address</th><th>MAC</th></tr></thead><tbody>"
                + "".join(f"<tr><td>{esc(ip)}</td><td>{esc(mac)}</td></tr>" for ip, mac in rows)
                + "</tbody></table></div>")

    free_full = "\n".join(f"{prefix}.{i}" for i in free)
    scanned = datetime.fromtimestamp(scan["at"]).strftime("%H:%M:%S")
    body = (
        f"<main><h2 style='margin-top:0'>Network &mdash; {esc(prefix)}.1 to {esc(prefix)}.254</h2>"
        + cards([(n_on + n_off, "LabTrack PCs"), (len(windows), "Windows PCs without the agent"),
                 (len(others), "Other devices"), (len(free), "Free addresses")])
        + f"<p class='muted'>Scanned at {scanned}. <a href='/network?subnet={esc(prefix)}&refresh=1'>"
          "Scan again</a> &nbsp;|&nbsp; other range: <form style='display:inline' method='get' action='/network'>"
          f"<input name='subnet' value='{esc(prefix, quote=True)}' size='11' "
          "style='padding:3px 6px'> <button class='btn' style='padding:3px 8px'>Scan</button></form></p>"
        + "<div class='ipgrid'>" + "".join(cells) + "</div>"
        "<p class='muted' style='margin-top:10px'>"
        "<span class='ip lab_on key'>&nbsp;</span> LabTrack PC online &nbsp; "
        "<span class='ip lab_off key'>&nbsp;</span> LabTrack PC offline (address reserved) &nbsp; "
        "<span class='ip windows key'>&nbsp;</span> Windows PC, no agent &nbsp; "
        "<span class='ip other key'>&nbsp;</span> other device &nbsp; "
        "<span class='ip free key'>&nbsp;</span> free</p>"
        "<h2>Windows PCs without the agent (install LabTrack here next)</h2>" + table(windows)
        + "<h2>Other devices (router, printer, phones, PCs with file sharing off)</h2>" + table(others)
        + f"<h2>Free addresses in {esc(prefix)}.x</h2>"
        f"<p><b>{esc(_ranges(free) or 'none')}</b></p>"
        f"<textarea id='freeips' readonly rows='6' style='width:100%;max-width:340px'>{esc(free_full)}</textarea>"
        "<p><button class='btn' onclick=\"document.getElementById('freeips').select()\">Select list</button></p>"
        "<p class='muted'>&ldquo;Free&rdquo; means nothing answered during the scan. A PC that is switched off, "
        "or a device that ignores the network, can look free while still holding that address. Check the "
        "router's DHCP list before giving out static IPs, and pick addresses outside the DHCP range "
        "if you can.</p></main>"
    )
    return page("Network", body, "/network")


def lan_ip():
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as sock:
            sock.connect(("10.255.255.255", 1))     # no packet is actually sent
            return sock.getsockname()[0]
    except OSError:
        return "127.0.0.1"


def main():
    global TOKEN
    parser = argparse.ArgumentParser(description="LabTrack server")
    parser.add_argument("--port", type=int, default=8000)
    parser.add_argument("--set-password", action="store_true",
                        help="set or reset the dashboard password, then exit")
    args = parser.parse_args()

    if args.set_password:
        prompt_new_password()
        return
    if not has_password():
        if not (sys.stdin and sys.stdin.isatty()):
            sys.exit("No dashboard password yet. Open a normal console and run:  python server.py --set-password")
        print("First start: choose a password for the dashboard.")
        prompt_new_password()

    cfg = configparser.ConfigParser()
    cfg.read(BASE / "config.ini", encoding="utf-8")
    TOKEN = cfg.get("labtrack", "token", fallback="").strip()
    if not TOKEN:
        sys.exit("No token found. Add 'token = something-secret' to config.ini "
                 "(same text on the server PC and on all lab PCs).")

    global OWN_IP, SUBNET
    init_db()
    ip = lan_ip()
    OWN_IP = ip
    SUBNET = cfg.get("labtrack", "subnet", fallback="").strip() or ".".join(ip.split(".")[:3])
    print("=" * 56)
    print(" LabTrack server is running")
    print(f" Dashboard : http://{ip}:{args.port}/   (login required)")
    print(f" Agents send reports to : http://{ip}:{args.port}   (put this in config.ini)")
    print(" Press Ctrl+C to stop")
    print("=" * 56)
    try:
        ThreadingHTTPServer(("0.0.0.0", args.port), Handler).serve_forever()
    except KeyboardInterrupt:
        print("\nStopped.")
    except OSError as e:
        sys.exit(f"Cannot start on port {args.port}: {e}")


if __name__ == "__main__":
    main()
