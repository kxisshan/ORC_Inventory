"""One-time import of the old 'Lab_components_list.xlsx' into the new inventory database.

Usage:  python import_old_excel.py Lab_components_list.xlsx [--force]

Every imported item gets the status 'Not verified' so it shows up on the Verify page.
--force deletes an existing database first (only use this before you start verifying!).
"""
import argparse
import html
import os
import re
import sys
from collections import OrderedDict

import openpyxl

import inventory_db as db

CATEGORY_MAP = {
    "Lenses": "Lenses",
    "Mirrors, Waveplates, Beamsplitters": "Mirrors, waveplates, beamsplitters, polarizers",
    "Lens adapters,  mounts and tubes": "Lens adapters, mounts and tubes",
    "Optical fibers and related components": "Optical fibers and fiber components",
    "ND filters and isolator": "Filters and isolators",
    "Flexture stages": "Stages (flexure, manual, motorized)",
    "Photodiodes and power meters": "Detectors and power meters",
    "Integrating Spheres": "Integrating spheres",
    "Gratings": "Gratings",
    "Actuators, Adjusters, and Transducers": "Actuators and motion controllers",
    "Current drivers, Source, Meters & TEC controller": "Current sources, SMUs, meters and TEC controllers",
    "Optical Windows": "Optical windows",
    "Optical Tables, Breadboards, and Supports": "Breadboards and supports",
    "Optical Rails": "Optical rails",
    "Cables and Cords": "Electrical and RF",
    "Safety": "Laser safety and alignment aids",
    "Probers": "Probe station parts",
    "Cameras": "Cameras and microscopes",
    "Light Sources": "Lasers and light sources",
}

# Main-sheet part numbers that are instruments: each physical unit becomes its own entry
INSTRUMENTS_MAIN = {
    "ITC4020", "Keithley SMU 2400", "PCX 7401", "GDM-8341", "TED200C", "PM400", "PM100USB",
    "KDC101", "FiberLock", "Beam Scan LV", "PDA-S", "ET-5000", "ET-5000F",
    "EHD-092NIR-X (1/2)", "Norcada DFB Laser",
}
INSTRUMENTS_PO = {"MC2000B-EC", "MPZ601", "MST602", "MMR601"}
MAKER_OVERRIDE = {"ET-5000F": "Electro-Optics Technology", "GDM-8341": "GW Instek"}

DOMAIN_MAKER = {
    "thorlabs": "Thorlabs", "vigo": "VIGO Photonics", "leverrefluore": "Le Verre Fluoré",
    "tem-messtechnik": "TEM Messtechnik", "edmundoptics": "Edmund Optics",
    "eotech": "Electro-Optics Technology", "hamamatsu": "Hamamatsu", "ophiropt": "Ophir",
    "artifex": "Artifex Engineering", "newport": "Newport", "gigahertz-optik": "Gigahertz-Optik",
    "farnell": "Farnell", "laservision": "LASERVISION", "micromanipulator": "Micromanipulator",
}

# keyword -> category for purchase-order lines (first match wins)
PO_RULES = [
    (r"patch cable|fiber optic coupler|mating sleeve|fiber holder|fiber rotator|v-groove|"
     r"strain relief clamp for fiber|zsf-|zblan", "Optical fibers and fiber components"),
    (r"stripping tweezers|connector cleaner|spanner wrench|wipes|eye loupe|label printer", "Tools and consumables"),
    (r"refractive index liquid", "Chemicals"),
    (r"detector card|safety glasses", "Laser safety and alignment aids"),
    (r"objective|zoom lens|magnifying lens|extension tube|c-mount|microscope", "Cameras and microscopes"),
    (r"aspheric lens", "Lenses"),
    (r"beamsplitter|polarizer|wave plate|mirror(?! mount)", "Mirrors, waveplates, beamsplitters, polarizers"),
    (r"laser diode(?! and)", "Lasers and light sources"),
    (r"integrating sphere", "Integrating spheres"),
    (r"detector|photodetector", "Detectors and power meters"),
    (r"chopper", "Actuators and motion controllers"),
    (r"piezoelectric controller|stepper motor controller|midi-rack", "Actuators and motion controllers"),
    (r"translation stage|nanomax|flexure stages|multi-axis stages|top platform|clamping arm|magnetic clamps",
     "Stages (flexure, manual, motorized)"),
    (r"post holder|pedestal|mounting post|post mounting clamp|post base|thumbscrew|adjustable height platform",
     "Posts, clamps and bases"),
    (r"mount|adapter|rms", "Lens adapters, mounts and tubes"),
    (r"rf probe|ghz gsg", "Probe station parts"),
    (r"esd protection|connector kit|resistor", "Electrical and RF"),
]

BAND_CENTERS = {"0.9": 0.9, "2.0": 2.0, "2.3": 2.3, "2.7": 2.7, "3.0": 3.0}
NUM = r"(\d+(?:\.\d+)?)"


def clean(v):
    if v is None:
        return ""
    s = html.unescape(str(v)).replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def to_um(val, unit):
    v = float(val)
    return v / 1000.0 if unit.lower() == "nm" else v


def guess_bands(text):
    """Auto-tag wavelength bands from coating ranges / design wavelengths in the description."""
    t = text.replace("µ", "u").replace("μ", "u")
    found = set()
    rng = re.compile(NUM + r"\s*(nm|um)?\s*(?:-|–|to)\s*>?\s*" + NUM + r"\s*(nm|um)\b", re.I)
    for a, ua, b, ub in rng.findall(t):
        ua = ua or ub
        lo, hi = sorted((to_um(a, ua), to_um(b, ub)))
        for code, c in BAND_CENTERS.items():
            if lo - 1e-9 <= c <= hi + 1e-9:
                found.add(code)
    if not found and not rng.search(t):
        for v, u in re.findall(NUM + r"\s*(nm|um)\b", t, re.I):
            x = to_um(v, u)
            for code, c in BAND_CENTERS.items():
                if abs(x - c) / c <= 0.06:
                    found.add(code)
    if not found and re.search(r"gold|uncoated", t, re.I):
        found.add("BB")
    return ";".join(sorted(found, key=db.BAND_CODES.index))


def maker_from_url(url):
    for key, maker in DOMAIN_MAKER.items():
        if key in url.lower():
            return maker
    return ""


def norm_pn(pn):
    return re.sub(r"\s+", "", pn or "").upper()


def make_name(pn, desc):
    desc = desc.strip('" ').strip()
    if not desc:
        return pn
    if len(desc) < 25 and pn:
        return f"{pn} – {desc}"
    return desc


def insert_item(conn, it):
    stamp = db.now()
    cols = ["kind", "name", "part_number", "manufacturer", "category", "subcategory", "description",
            "quantity", "old_list_qty", "min_qty", "bands", "location", "responsible", "status", "issues",
            "notes", "serial_number", "asset_id", "last_calibrated", "next_due", "url", "source"]
    vals = [it.get(c, db_default(c)) for c in cols]
    cur = conn.execute(
        f"INSERT INTO items({', '.join(cols)}, created_at, updated_at) VALUES({', '.join('?' * len(cols))}, ?, ?)",
        vals + [stamp, stamp])
    db.log(conn, cur.lastrowid, it["name"], "import", "imported", it.get("_origin", ""))
    db.add_list_value(conn, "category", it.get("category"))
    return cur.lastrowid


def db_default(col):
    if col in ("old_list_qty", "min_qty"):
        return None
    if col == "quantity":
        return 1
    if col == "kind":
        return "part"
    if col == "status":
        return "Not verified"
    return ""


def read_main_sheet(ws):
    rows, cat, sub = [], "", ""
    for r in range(2, ws.max_row + 1):
        a, b, c, d, e, f = [ws.cell(r, i).value for i in range(1, 7)]
        if a:
            cat = clean(a)
        if b:
            sub = clean(b)
        if not (c or d):
            continue
        qty = None
        if e not in (None, ""):
            try:
                qty = int(float(str(e).strip()))
            except ValueError:
                qty = None
        rows.append(dict(row=r, category=cat, subcategory=sub, pn=clean(c), desc=clean(d), qty=qty,
                         url=clean(f)))
    return rows


def run(xlsx_path, db_path=db.DB_PATH, force=False):
    if os.path.exists(db_path):
        if not force:
            sys.exit(f"{db_path} already exists. Use --force to replace it (this deletes all data in it).")
        os.remove(db_path)
    conn = db.connect(db_path)
    db.init_db(conn)
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    report = OrderedDict()

    # ---------- 1. Main sheet ----------
    main = read_main_sheet(wb["Optical and mechanical"])
    po_rows = []
    if "Purchase Orders AQ_RI" in wb.sheetnames:
        ws = wb["Purchase Orders AQ_RI"]
        for r in range(2, ws.max_row + 1):
            pn, sup, desc, qty = [ws.cell(r, i).value for i in range(1, 5)]
            if not (pn or desc):
                continue
            try:
                q = int(float(str(qty).strip())) if qty not in (None, "") else 1
            except ValueError:
                q = 1
            po_rows.append(dict(row=r, pn=clean(pn), supplier=clean(sup), desc=clean(desc), qty=q))
    po_qty = {}
    for p in po_rows:
        po_qty[norm_pn(p["pn"])] = po_qty.get(norm_pn(p["pn"]), 0) + p["qty"]

    skipped_vigo, merged, parts = [], [], OrderedDict()
    n_instr = 0
    for m in main:
        pn, desc = m["pn"], m["desc"]
        category = CATEGORY_MAP.get(m["category"], m["category"] or "Uncategorized")
        origin = f"Old Excel, sheet 'Optical and mechanical', row {m['row']}"
        if pn.upper().startswith("PVI-"):
            skipped_vigo.append(f"{pn} (qty {m['qty']})")
            continue
        maker = maker_from_url(m["url"])
        notes = []
        qty = m["qty"]
        if qty is None:
            if norm_pn(pn) in po_qty:
                qty = po_qty[norm_pn(pn)]
            else:
                qty = 1
            notes.append("Quantity was missing in the old list.")
        if pn in INSTRUMENTS_MAIN:
            desc_short = desc.strip('" ').strip()
            name = f"{pn} – {desc_short}" if desc_short else pn
            maker = MAKER_OVERRIDE.get(pn, maker)
            if pn == "Keithley SMU 2400":
                name, pn, maker = "Keithley 2400 SourceMeter (SMU)", "2400", "Keithley"
            elif pn == "Norcada DFB Laser":
                name, pn, maker = "Norcada DFB laser", "", "Norcada"
            for k in range(1, qty + 1):
                n_instr += 1
                insert_item(conn, dict(
                    kind="instrument", name=name + (f" #{k}" if qty > 1 else ""), part_number=pn,
                    manufacturer=maker, category=category, subcategory=m["subcategory"],
                    quantity=1, old_list_qty=1, bands=guess_bands(desc), url=m["url"],
                    notes=" ".join(notes + ([f"Unit {k} of {qty} in the old list."] if qty > 1 else [])),
                    source="Old list: Optical and mechanical", _origin=origin))
            continue
        key = norm_pn(pn) or f"__row{m['row']}"
        if key in parts:  # duplicate part number in the old sheet -> merge
            p = parts[key]
            merged.append(f"{pn}: {p['old_list_qty']} + {m['qty']}")
            p["notes"] += (f" Listed twice in the old list ({p['old_list_qty']} under '{p['category']}' and "
                           f"{m['qty']} under '{category}'); quantities added.")
            p["old_list_qty"] += m["qty"] or 0
            p["quantity"] = p["old_list_qty"]
            p["_origin"] += f" + row {m['row']}"
            continue
        if norm_pn(pn) in po_qty:
            notes.append(f"The purchase-order list also has {po_qty[norm_pn(pn)]} of this "
                         f"(may be included in this count).")
        parts[key] = dict(
            kind="part", name=make_name(pn, desc), part_number=pn, manufacturer=maker,
            category=category, subcategory=m["subcategory"], quantity=qty,
            old_list_qty=m["qty"] if m["qty"] is not None else qty, bands=guess_bands(desc), url=m["url"],
            notes=" ".join(notes), source="Old list: Optical and mechanical", _origin=origin)
    for p in parts.values():
        p["notes"] = p["notes"].strip()
        insert_item(conn, p)
    report["Main sheet: parts"] = len(parts)
    report["Main sheet: instrument units"] = n_instr
    report["Main sheet: duplicates merged"] = merged
    report["Main sheet: VIGO detector lines replaced by the VIGO sheet"] = skipped_vigo

    # ---------- 2. VIGO detectors (one entry per detector) ----------
    n_vigo = 0
    if "Inventory of VIGO detectors" in wb.sheetnames:
        ws = wb["Inventory of VIGO detectors"]
        for r in range(2, ws.max_row + 1):
            loc, typ, pre, sn, detno, made, comment = [clean(ws.cell(r, i).value) for i in range(1, 8)]
            if not typ:
                continue
            n_vigo += 1
            notes = [f"Location in old list: {loc}." if loc else "",
                     f"Detector number: {detno}." if detno else "",
                     f"Pre-amplifier: {pre}." if pre else "",
                     f"Manufacturing date: {made}." if made else "",
                     f"Comment: {comment}." if comment else ""]
            insert_item(conn, dict(
                kind="instrument", name=f"VIGO {typ} detector" + (f" (no. {detno})" if detno else ""),
                part_number=typ, manufacturer="VIGO Photonics", category="Detectors and power meters",
                subcategory="VIGO MCT detectors", quantity=1, old_list_qty=1, serial_number=sn,
                notes=" ".join(x for x in notes if x), source="Old list: VIGO detectors",
                _origin=f"Old Excel, sheet 'Inventory of VIGO detectors', row {r}"))
    report["VIGO detectors"] = n_vigo

    # ---------- 3. Purchase orders: only what is not already in the main sheet ----------
    main_pns = {norm_pn(m["pn"]) for m in main if m["pn"]}
    po_new = OrderedDict()
    already = []
    for p in po_rows:
        key = norm_pn(p["pn"]) or f"__po{p['row']}"
        if key in main_pns:
            already.append(p["pn"])
            continue
        if key in po_new:
            po_new[key]["quantity"] += p["qty"]
            po_new[key]["old_list_qty"] += p["qty"]
            po_new[key]["notes"] = "Listed more than once in the purchase-order list; quantities added."
            po_new[key]["_origin"] += f" + row {p['row']}"
            continue
        desc = p["desc"]
        category = "Uncategorized"
        for pattern, cat in PO_RULES:
            if re.search(pattern, desc, re.I):
                category = cat
                break
        name = make_name(p["pn"], desc) if desc else p["pn"]
        if not p["supplier"] and not desc:
            name = p["pn"][:1].upper() + p["pn"][1:]
            name = name.replace("mlld pic", "MLLD PIC")
            category = "Cameras and microscopes"
        url = (f"https://www.thorlabs.com/thorproduct.cfm?partnumber={p['pn']}"
               if p["supplier"] == "Thorlabs" else "")
        if p["pn"] in INSTRUMENTS_PO:
            name = f"{p['pn']} – {desc}"
        po_new[key] = dict(
            kind="instrument" if p["pn"] in INSTRUMENTS_PO else "part",
            name=name, part_number=p["pn"] if (p["supplier"] or desc) else "",
            manufacturer=p["supplier"], category=category, quantity=p["qty"], old_list_qty=p["qty"],
            bands=guess_bands(desc), url=url, notes="", source="Old list: Purchase orders",
            _origin=f"Old Excel, sheet 'Purchase Orders AQ_RI', row {p['row']}")
    for p in po_new.values():
        insert_item(conn, p)
    report["Purchase orders: new items"] = len(po_new)
    report["Purchase orders: already in main sheet (noted there)"] = sorted(set(already))

    # ---------- 4. Purchase planner -> wishlist ----------
    n_wish = 0
    if "Purchase planner" in wb.sheetnames:
        ws = wb["Purchase planner"]
        for r in range(4, ws.max_row + 1):
            _, item, pn, detail, qty, url, who, why, project, price = [ws.cell(r, i).value for i in range(1, 11)]
            if not item:
                continue
            price_val = None
            if price not in (None, ""):
                s = str(price).strip().replace(".", "").replace(",", ".") if "," in str(price) else str(price)
                try:
                    price_val = float(s)
                except ValueError:
                    price_val = None
            stamp = db.now()
            conn.execute(
                "INSERT INTO wishlist(name, part_number, manufacturer, qty, url, requested_by, reason, project,"
                " price_eur, status, notes, created_at, updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)",
                (clean(item), clean(pn), maker_from_url(clean(url)), int(qty or 1), clean(url), clean(who),
                 clean(why), clean(project), price_val, "Wanted", clean(detail), stamp, stamp))
            if clean(who):
                db.add_list_value(conn, "person", clean(who))
            n_wish += 1
    report["Wishlist entries"] = n_wish
    conn.commit()
    report["Total items in database"] = conn.execute("SELECT COUNT(*) FROM items").fetchone()[0]
    conn.close()
    return report


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("xlsx")
    ap.add_argument("--force", action="store_true")
    a = ap.parse_args()
    for k, v in run(a.xlsx, force=a.force).items():
        print(f"{k}: {v}")
