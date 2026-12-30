"""Database layer shared by the web app, the Excel import/export and the one-time import of the old Excel.

Everything lives in one SQLite file: data/inventory.db
"""
import os
import sqlite3
import datetime as dt

BASE = os.path.dirname(os.path.abspath(__file__))
DATA = os.path.join(BASE, "data")
DB_PATH = os.path.join(DATA, "inventory.db")
UPLOADS = os.path.join(DATA, "uploads")
BACKUPS = os.path.join(DATA, "backups")

KINDS = ["part", "instrument"]
STATUSES = ["OK", "Known issue", "Defective", "Under repair", "Missing",
            "Not verified", "Given away / lent out"]
ISSUE_STATUSES = ["Known issue", "Defective", "Under repair"]
WISH_STATUSES = ["Wanted", "Ordered", "Received", "Rejected"]

# code, label, sticker colour (same colours as the dot stickers in the move plan)
BANDS = [
    ("0.9", "0.9 µm", "#2F6FD6"),
    ("2.0", "2.0 µm", "#3FA34D"),
    ("2.3", "2.3 µm", "#F2D022"),
    ("2.7", "2.7 µm", "#F28C28"),
    ("3.0", "3.0 µm", "#D7263D"),
    ("BB", "Broadband / uncoated", "#FFFFFF"),
]
BAND_CODES = [b[0] for b in BANDS]
BAND_LABEL = {b[0]: b[1] for b in BANDS}

LIST_NAMES = {"category": "Categories", "location": "Locations", "person": "People"}

# (field, label) in the order shown on forms, in history and in the Excel export
ITEM_FIELDS = [
    ("kind", "Type"),
    ("name", "Name"),
    ("part_number", "Part number / model"),
    ("manufacturer", "Manufacturer"),
    ("category", "Category"),
    ("subcategory", "Sub-category"),
    ("description", "Description"),
    ("quantity", "Quantity"),
    ("min_qty", "Low-stock minimum"),
    ("bands", "Wavelength bands"),
    ("location", "Location"),
    ("responsible", "Responsible person"),
    ("status", "Status"),
    ("issues", "Known issues"),
    ("notes", "Notes"),
    ("serial_number", "Serial number"),
    ("asset_id", "University asset / QR no."),
    ("last_calibrated", "Last calibrated / checked"),
    ("next_due", "Next calibration / check due"),
    ("url", "Product web page"),
]
FIELD_LABEL = dict(ITEM_FIELDS)

SCHEMA = """
CREATE TABLE IF NOT EXISTS items(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    kind TEXT NOT NULL DEFAULT 'part',
    name TEXT NOT NULL,
    part_number TEXT NOT NULL DEFAULT '',
    manufacturer TEXT NOT NULL DEFAULT '',
    category TEXT NOT NULL DEFAULT '',
    subcategory TEXT NOT NULL DEFAULT '',
    description TEXT NOT NULL DEFAULT '',
    quantity INTEGER NOT NULL DEFAULT 1,
    old_list_qty INTEGER,
    min_qty INTEGER,
    bands TEXT NOT NULL DEFAULT '',
    location TEXT NOT NULL DEFAULT '',
    responsible TEXT NOT NULL DEFAULT '',
    status TEXT NOT NULL DEFAULT 'OK',
    issues TEXT NOT NULL DEFAULT '',
    notes TEXT NOT NULL DEFAULT '',
    serial_number TEXT NOT NULL DEFAULT '',
    asset_id TEXT NOT NULL DEFAULT '',
    last_calibrated TEXT NOT NULL DEFAULT '',
    next_due TEXT NOT NULL DEFAULT '',
    url TEXT NOT NULL DEFAULT '',
    source TEXT NOT NULL DEFAULT '',
    created_at TEXT,
    updated_at TEXT
);
CREATE TABLE IF NOT EXISTS loans(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    item_id INTEGER NOT NULL REFERENCES items(id) ON DELETE CASCADE,
    person TEXT NOT NULL,
    qty INTEGER NOT NULL DEFAULT 1,
    note TEXT NOT NULL DEFAULT '',
    taken_at TEXT,
    returned_at TEXT,
    returned_by TEXT
);
CREATE TABLE IF NOT EXISTS attachments(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    item_id INTEGER NOT NULL REFERENCES items(id) ON DELETE CASCADE,
    kind TEXT NOT NULL,          -- 'file' or 'link'
    title TEXT NOT NULL,
    target TEXT NOT NULL,        -- relative file path or URL
    added_by TEXT,
    added_at TEXT
);
CREATE TABLE IF NOT EXISTS history(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    item_id INTEGER,             -- kept even if the item is deleted
    item_label TEXT,
    ts TEXT,
    user TEXT,
    action TEXT,
    details TEXT
);
CREATE TABLE IF NOT EXISTS lists(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    list TEXT NOT NULL,
    value TEXT NOT NULL,
    UNIQUE(list, value)
);
CREATE TABLE IF NOT EXISTS wishlist(
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    name TEXT NOT NULL,
    part_number TEXT NOT NULL DEFAULT '',
    manufacturer TEXT NOT NULL DEFAULT '',
    qty INTEGER NOT NULL DEFAULT 1,
    url TEXT NOT NULL DEFAULT '',
    requested_by TEXT NOT NULL DEFAULT '',
    reason TEXT NOT NULL DEFAULT '',
    project TEXT NOT NULL DEFAULT '',
    price_eur REAL,
    status TEXT NOT NULL DEFAULT 'Wanted',
    notes TEXT NOT NULL DEFAULT '',
    item_id INTEGER,
    created_at TEXT,
    updated_at TEXT
);
CREATE INDEX IF NOT EXISTS idx_history_item ON history(item_id);
CREATE INDEX IF NOT EXISTS idx_loans_item ON loans(item_id);
CREATE INDEX IF NOT EXISTS idx_items_status ON items(status);
"""

DEFAULT_CATEGORIES = [
    "Lenses",
    "Mirrors, waveplates, beamsplitters, polarizers",
    "Filters and isolators",
    "Optical windows",
    "Gratings",
    "Integrating spheres",
    "Lens adapters, mounts and tubes",
    "Posts, clamps and bases",
    "Stages (flexure, manual, motorized)",
    "Actuators and motion controllers",
    "Breadboards and supports",
    "Optical rails",
    "Optical fibers and fiber components",
    "Detectors and power meters",
    "Lasers and light sources",
    "Cameras and microscopes",
    "Probe station parts",
    "Electrical and RF",
    "Current sources, SMUs, meters and TEC controllers",
    "Optical spectrum analyzers",
    "Lock-in amplifiers",
    "Oscilloscopes and RF instruments",
    "Computers",
    "Laser safety and alignment aids",
    "Tools and consumables",
    "Chemicals",
    "Uncategorized",
]
DEFAULT_LOCATIONS = ["Unknown"] + [f"Moving box {i:02d}" for i in range(1, 36)]


def now():
    return dt.datetime.now().strftime("%Y-%m-%d %H:%M")


def today():
    return dt.date.today().isoformat()


def connect(path=DB_PATH):
    os.makedirs(os.path.dirname(path), exist_ok=True)
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    return conn


def init_db(conn):
    conn.executescript(SCHEMA)
    if conn.execute("SELECT COUNT(*) FROM lists").fetchone()[0] == 0:
        for c in DEFAULT_CATEGORIES:
            add_list_value(conn, "category", c)
        for loc in DEFAULT_LOCATIONS:
            add_list_value(conn, "location", loc)
    conn.commit()


def add_list_value(conn, list_name, value):
    value = (value or "").strip()
    if not value:
        return False
    cur = conn.execute("INSERT OR IGNORE INTO lists(list, value) VALUES(?, ?)", (list_name, value))
    return cur.rowcount > 0


def list_values(conn, list_name):
    rows = conn.execute("SELECT value FROM lists WHERE list=?", (list_name,)).fetchall()
    vals = [r["value"] for r in rows]
    if list_name == "location":
        # natural order: named places first (A-Z), moving boxes after, by number
        return sorted(vals, key=lambda v: (v.startswith("Moving box"), v.lower()))
    return sorted(vals, key=str.lower)


def log(conn, item_id, item_label, user, action, details=""):
    conn.execute(
        "INSERT INTO history(item_id, item_label, ts, user, action, details) VALUES(?,?,?,?,?,?)",
        (item_id, item_label, now(), user or "(name not set)", action, details),
    )


def bands_to_text(bands):
    codes = [b for b in (bands or "").split(";") if b]
    return ", ".join(BAND_LABEL.get(b, b) for b in codes)


def parse_bands_text(text):
    """Accept '2.0; 2.3', '2.0 µm, 2.7 µm', 'Broadband' ... and return '2.0;2.3'."""
    out = []
    for part in str(text or "").replace(",", ";").split(";"):
        p = part.strip().lower().replace("µm", "").replace("um", "").strip()
        if not p:
            continue
        if p.startswith("broad") or p.startswith("bb") or p.startswith("uncoated"):
            code = "BB"
        else:
            try:
                code = f"{float(p):.1f}"
            except ValueError:
                continue
        if code in BAND_CODES and code not in out:
            out.append(code)
    return ";".join(sorted(out, key=BAND_CODES.index))
