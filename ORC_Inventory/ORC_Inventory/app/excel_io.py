"""Excel export of the whole inventory, and import of NEW items from the same layout."""
import datetime as dt
import io

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

import inventory_db as db

FONT = "Arial"
HEAD_FILL = PatternFill("solid", fgColor="1B1F2A")
HEAD_FONT = Font(name=FONT, bold=True, color="FFFFFF")
BODY_FONT = Font(name=FONT, size=10)
LINK_FONT = Font(name=FONT, size=10, color="2E4A7D", underline="single")

# (db column, Excel header, width)
ITEM_COLUMNS = [
    ("id", "ID", 6),
    ("kind", "Type", 11),
    ("name", "Name", 50),
    ("part_number", "Part number / model", 20),
    ("manufacturer", "Manufacturer", 16),
    ("category", "Category", 30),
    ("subcategory", "Sub-category", 20),
    ("quantity", "Quantity", 9),
    ("location", "Location", 18),
    ("responsible", "Responsible person", 18),
    ("status", "Status", 14),
    ("issues", "Known issues", 30),
    ("bands", "Wavelength bands", 22),
    ("min_qty", "Low-stock minimum", 10),
    ("serial_number", "Serial number", 16),
    ("asset_id", "University asset / QR no.", 16),
    ("last_calibrated", "Last calibrated / checked", 14),
    ("next_due", "Next calibration / check due", 14),
    ("description", "Description", 30),
    ("notes", "Notes", 40),
    ("url", "Product web page", 30),
    ("out_who", "Currently taken by", 20),
    ("old_list_qty", "Qty in old list", 9),
    ("source", "Source", 24),
    ("updated_at", "Last changed", 16),
]
HEADER_TO_COL = {h.lower(): c for c, h, _ in ITEM_COLUMNS}
READ_ONLY = {"id", "out_who", "old_list_qty", "source", "updated_at"}


def _style_header(ws, widths):
    for i, w in enumerate(widths, start=1):
        c = ws.cell(1, i)
        c.fill, c.font = HEAD_FILL, HEAD_FONT
        c.alignment = Alignment(vertical="center", wrap_text=True)
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "A2"


def export_workbook(conn):
    wb = openpyxl.Workbook()

    # ---- Items
    ws = wb.active
    ws.title = "Items"
    ws.append([h for _, h, _ in ITEM_COLUMNS])
    rows = conn.execute("""
        SELECT i.*, (SELECT GROUP_CONCAT(person || ' (' || qty || ')', ', ') FROM loans l
                     WHERE l.item_id=i.id AND l.returned_at IS NULL) AS out_who
        FROM items i ORDER BY i.kind DESC, i.category, i.name""").fetchall()
    url_col = [c for c, _, _ in ITEM_COLUMNS].index("url") + 1
    for r in rows:
        vals = []
        for col, _, _ in ITEM_COLUMNS:
            v = r[col]
            if col == "bands":
                v = db.bands_to_text(v)
            vals.append(v)
        ws.append(vals)
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = BODY_FONT
        u = row[url_col - 1]
        if u.value and str(u.value).startswith("http"):
            u.hyperlink, u.font = str(u.value), LINK_FONT
    _style_header(ws, [w for _, _, w in ITEM_COLUMNS])
    last = max(ws.max_row, 2)
    ws.auto_filter.ref = f"A1:{get_column_letter(len(ITEM_COLUMNS))}{last}"

    # dropdowns (also for new rows typed below the data)
    col_of = {c: get_column_letter(i) for i, (c, _, _) in enumerate(ITEM_COLUMNS, start=1)}
    end = last + 500
    dv_kind = DataValidation(type="list", formula1='"part,instrument"', allow_blank=True)
    dv_status = DataValidation(type="list", formula1='"' + ",".join(db.STATUSES) + '"', allow_blank=True)
    ws.add_data_validation(dv_kind)
    ws.add_data_validation(dv_status)
    dv_kind.add(f"{col_of['kind']}2:{col_of['kind']}{end}")
    dv_status.add(f"{col_of['status']}2:{col_of['status']}{end}")

    # ---- Lists (source for the Category / Location / Person dropdowns)
    wl = wb.create_sheet("Lists")
    lists = [("Categories", db.list_values(conn, "category")), ("Locations", db.list_values(conn, "location")),
             ("People", db.list_values(conn, "person"))]
    for ci, (title, vals) in enumerate(lists, start=1):
        wl.cell(1, ci, title)
        for ri, v in enumerate(vals, start=2):
            wl.cell(ri, ci, v).font = BODY_FONT
    _style_header(wl, [40, 24, 20])
    for (title, vals), field in zip(lists, ("category", "location", "responsible")):
        letter = get_column_letter([t for t, _ in lists].index(title) + 1)
        dv = DataValidation(type="list", formula1=f"=Lists!${letter}$2:${letter}${max(len(vals) + 1, 2)}",
                            allow_blank=True, showErrorMessage=False)
        ws.add_data_validation(dv)
        dv.add(f"{col_of[field]}2:{col_of[field]}{end}")

    # ---- Taken out now
    wo = wb.create_sheet("Taken out now")
    wo.append(["Item ID", "Item", "Person", "Qty", "Note", "Taken on", "Normal location"])
    for r in conn.execute("""SELECT l.*, i.name, i.location FROM loans l JOIN items i ON i.id=l.item_id
                             WHERE l.returned_at IS NULL ORDER BY l.taken_at"""):
        wo.append([r["item_id"], r["name"], r["person"], r["qty"], r["note"], r["taken_at"], r["location"]])
    _style_header(wo, [8, 50, 18, 6, 30, 16, 20])

    # ---- Wishlist
    ww = wb.create_sheet("Wishlist")
    wcols = [("name", "Item", 45), ("part_number", "Part number", 18), ("manufacturer", "Manufacturer", 14),
             ("qty", "Qty", 6), ("price_eur", "Price per unit (EUR)", 12), ("status", "Status", 10),
             ("requested_by", "Requested by", 14), ("project", "Project", 14), ("reason", "Why needed", 45),
             ("notes", "Notes", 30), ("url", "Web page", 30), ("created_at", "Added", 16)]
    ww.append([h for _, h, _ in wcols])
    for r in conn.execute("SELECT * FROM wishlist ORDER BY status, id"):
        ww.append([r[c] for c, _, _ in wcols])
    _style_header(ww, [w for _, _, w in wcols])

    # ---- Read me
    rm = wb.create_sheet("Read me")
    text = [
        "Lab inventory: Excel export",
        f"Exported {db.now()} from the Lab Inventory app. The app is the master copy: change things there.",
        "",
        "Sheets",
        "Items: every part and instrument. One row per part number for parts (with a quantity), "
        "one row per unit for instruments.",
        "Taken out now: who currently has which item.",
        "Wishlist: things to buy. Lists: the dropdown values for Category, Location and People.",
        "",
        "Adding many NEW items at once",
        "1. Add rows at the bottom of the Items sheet and leave the ID column EMPTY.",
        "2. Fill at least Name. Use the dropdowns for Type, Status, Category, Location and Responsible person.",
        "3. Wavelength bands: write e.g. '2.0 µm, 2.7 µm' or 'Broadband'. Dates as YYYY-MM-DD.",
        "4. In the app: Settings → Import from Excel. Only rows with an empty ID are added; "
        "rows that already have an ID are skipped, so editing them here does nothing.",
        "",
        "Status values",
        "OK = working / complete. Known issue = usable, but read the note (e.g. a wavelength offset). "
        "Defective = do not use. Under repair = sent away or being fixed. Missing = not found. "
        "Not verified = from the old list, not yet checked. Given away / lent out = outside the group.",
    ]
    for t in text:
        rm.append([t])
    rm.column_dimensions["A"].width = 120
    for row in rm.iter_rows():
        for c in row:
            c.font = BODY_FONT
            c.alignment = Alignment(wrap_text=True, vertical="top")
    for r in (1, 4, 9, 15):
        rm.cell(r, 1).font = Font(name=FONT, bold=True, size=12 if r == 1 else 10)

    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _cell_text(v):
    if v is None:
        return ""
    if isinstance(v, (dt.datetime, dt.date)):
        return v.strftime("%Y-%m-%d")
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


def import_new_items(conn, fileobj, user):
    """Add rows with an empty ID from the 'Items' sheet. Returns a summary dict."""
    wb = openpyxl.load_workbook(fileobj, data_only=True)
    ws = wb["Items"] if "Items" in wb.sheetnames else wb.worksheets[0]
    header = [_cell_text(c.value).lower() for c in ws[1]]
    colmap = {i: HEADER_TO_COL[h] for i, h in enumerate(header) if h in HEADER_TO_COL}
    if "name" not in colmap.values():
        raise ValueError("no 'Name' column found in the first row")
    added, skipped, warnings, new_list_vals = [], 0, [], set()
    for rnum, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        rec = {colmap[i]: _cell_text(v) for i, v in enumerate(row) if i in colmap}
        if not any(rec.values()):
            continue
        if rec.get("id"):
            skipped += 1
            continue
        if not rec.get("name"):
            warnings.append(f"Row {rnum}: no Name, skipped.")
            continue
        it = {c: rec.get(c, "") for c in rec if c not in READ_ONLY}
        it["kind"] = it.get("kind", "").lower() if it.get("kind", "").lower() in db.KINDS else "part"
        if it.get("status") not in db.STATUSES:
            if it.get("status"):
                warnings.append(f"Row {rnum}: unknown status '{it['status']}', set to OK.")
            it["status"] = "OK"
        try:
            it["quantity"] = int(float(it.get("quantity") or 1))
        except ValueError:
            warnings.append(f"Row {rnum}: quantity '{it.get('quantity')}' is not a number, set to 1.")
            it["quantity"] = 1
        try:
            it["min_qty"] = int(float(it["min_qty"])) if it.get("min_qty") else None
        except ValueError:
            it["min_qty"] = None
        it["bands"] = db.parse_bands_text(it.get("bands", ""))
        for d in ("last_calibrated", "next_due"):
            if it.get(d):
                try:
                    it[d] = dt.date.fromisoformat(it[d][:10]).isoformat()
                except ValueError:
                    warnings.append(f"Row {rnum}: '{it[d]}' is not a date (YYYY-MM-DD), left empty.")
                    it[d] = ""
        for field, list_name in (("category", "category"), ("location", "location"), ("responsible", "person")):
            if it.get(field) and db.add_list_value(conn, list_name, it[field]):
                new_list_vals.add(f"{db.LIST_NAMES[list_name][:-1]}: {it[field]}")
        stamp = db.now()
        cols = list(it.keys())
        cur = conn.execute(
            f"INSERT INTO items({', '.join(cols)}, source, created_at, updated_at) "
            f"VALUES({', '.join('?' * len(cols))}, ?, ?, ?)",
            [it[c] for c in cols] + ["Added via Excel import", stamp, stamp])
        db.log(conn, cur.lastrowid, it["name"], user, "added", f"from Excel import (row {rnum})")
        added.append((cur.lastrowid, it["name"]))
    return dict(added=added, skipped=skipped, warnings=warnings, new_list_vals=sorted(new_list_vals))
