"""Lab Inventory: a small web app to find where lab parts and instruments are.

Start it with start_inventory.bat (Windows), or:
    python app.py              -> http://127.0.0.1:5000, only this computer
    python app.py --lan        -> also reachable from other computers on the network
"""
import argparse
import datetime as dt
import os
import re
import secrets
import sqlite3
import threading
import webbrowser
import uuid

from flask import (Flask, abort, flash, g, make_response, redirect, render_template, request,
                   send_file, url_for)
from werkzeug.utils import secure_filename

import excel_io
import inventory_db as db
import shared_inventory as shared

app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 200 * 1024 * 1024  # 200 MB uploads (manuals)


@app.errorhandler(RuntimeError)
@app.errorhandler(TimeoutError)
@app.errorhandler(sqlite3.Error)
@app.errorhandler(OSError)
def storage_error(exc):
    app.logger.exception("Inventory storage error")
    g.storage_error = True
    return render_template("storage_error.html", error=str(exc)), 503


def _secret_key():
    os.makedirs(db.DATA, exist_ok=True)
    path = os.path.join(db.DATA, "secret.key")
    if not os.path.exists(path):
        with open(path, "w") as f:
            f.write(secrets.token_hex(32))
    with open(path) as f:
        return f.read().strip()


app.secret_key = _secret_key()


# ---------------------------------------------------------------- helpers
def get_db():
    if "conn" not in g:
        g.conn = shared.open_combined(g.user_id)
    return g.conn


@app.teardown_appcontext
def close_db(_exc):
    conn = g.pop("conn", None)
    if conn is not None:
        conn.close()
    lock = g.pop("inventory_lock", None)
    if lock is not None:
        lock.__exit__(None, None, None)


@app.before_request
def load_user():
    if request.endpoint in ("static", "choose_user"):
        return
    lock = shared.locked()
    lock.__enter__()
    g.inventory_lock = lock
    all_users = shared.users()
    selected = next((u for u in all_users if u[0] == request.cookies.get("inventory_user")), None)
    if not selected:
        if request.endpoint == "item_new" and request.method == "GET":
            kind = request.args.get("kind")
            if kind in db.KINDS:
                return redirect(url_for("choose_user", next_kind=kind))
        return redirect(url_for("choose_user"))
    g.user_id, g.user = selected[0], selected[1]


@app.context_processor
def inject_globals():
    if request.endpoint in ("static", "choose_user") or g.get("storage_error"):
        return dict(user=g.get("user", ""), n_unverified=0)
    conn = get_db()
    return dict(
        user=g.get("user", ""),
        people=db.list_values(conn, "person"),
        STATUSES=db.STATUSES, BANDS=db.BANDS, KINDS=db.KINDS,
        n_unverified=conn.execute("SELECT COUNT(*) FROM items WHERE status='Not verified'").fetchone()[0],
        today=db.today(),
    )


@app.template_filter("status_class")
def status_class(status):
    return "st-" + re.sub(r"[^a-z]+", "-", (status or "").lower()).strip("-")


@app.template_filter("bandlist")
def bandlist(bands):
    return [b for b in (bands or "").split(";") if b in db.BAND_LABEL]


@app.template_filter("due_class")
def due_class(date_str):
    if not date_str:
        return ""
    if date_str < db.today():
        return "overdue"
    soon = (dt.date.today() + dt.timedelta(days=30)).isoformat()
    return "due-soon" if date_str <= soon else ""


def user_name():
    return g.get("user") or ""


def to_int(v, default=None, minimum=None):
    try:
        x = int(str(v).strip())
    except (TypeError, ValueError):
        return default
    if minimum is not None and x < minimum:
        return minimum
    return x


def valid_date(v):
    v = (v or "").strip()
    try:
        return dt.date.fromisoformat(v).isoformat() if v else ""
    except ValueError:
        return ""


def parse_price(text):
    """'1518.75', '1.518,75', '8 500,00 €' -> float (None if empty or unreadable)."""
    s = (text or "").replace(" ", "").replace("\u00a0", "").replace("€", "").strip()
    if "," in s and "." in s:
        s = s.replace(".", "").replace(",", ".")
    elif "," in s:
        s = s.replace(",", ".")
    try:
        return float(s) if s else None
    except ValueError:
        return None


def item_label(it):
    return it["name"] + (f" ({it['part_number']})" if it["part_number"] else "")


ITEM_SELECT = """
SELECT i.*,
  (SELECT COALESCE(SUM(qty),0) FROM loans l WHERE l.item_id=i.id AND l.returned_at IS NULL) AS out_qty,
  (SELECT GROUP_CONCAT(person || CASE WHEN qty>1 THEN ' (' || qty || ')' ELSE '' END, ', ')
     FROM loans l WHERE l.item_id=i.id AND l.returned_at IS NULL) AS out_who,
  (SELECT COUNT(*) FROM attachments a WHERE a.item_id=i.id) AS n_files
FROM items i
"""
SEARCH_COLS = ["i.name", "i.part_number", "i.manufacturer", "i.category", "i.subcategory", "i.description",
               "i.location", "i.responsible", "i.serial_number", "i.asset_id", "i.issues", "i.notes"]


def get_item(item_id):
    it = get_db().execute(ITEM_SELECT + " WHERE i.id=?", (item_id,)).fetchone()
    if it is None:
        abort(404)
    return it


# ---------------------------------------------------------------- search / home
@app.route("/")
def index():
    conn = get_db()
    a = request.args
    q = a.get("q", "").strip()
    f = {k: a.get(k, "").strip() for k in ("kind", "category", "status", "band", "location", "person", "alert")}
    where, params = [], []
    for word in q.split():
        like = f"%{word}%"
        cond = " OR ".join(f"{c} LIKE ?" for c in SEARCH_COLS)
        cond += " OR EXISTS(SELECT 1 FROM loans l WHERE l.item_id=i.id AND l.returned_at IS NULL AND l.person LIKE ?)"
        where.append(f"({cond})")
        params += [like] * (len(SEARCH_COLS) + 1)
    if f["kind"]:
        where.append("i.kind=?"); params.append(f["kind"])
    if f["category"]:
        where.append("i.category=?"); params.append(f["category"])
    if f["status"] == "issues":
        where.append("i.status IN ('Known issue','Defective','Under repair')")
    elif f["status"]:
        where.append("i.status=?"); params.append(f["status"])
    if f["band"]:
        where.append("(';' || i.bands || ';') LIKE ?"); params.append(f"%;{f['band']};%")
    if f["location"]:
        where.append("i.location=?"); params.append(f["location"])
    if f["person"]:
        where.append("(i.responsible=? OR EXISTS(SELECT 1 FROM loans l WHERE l.item_id=i.id "
                     "AND l.returned_at IS NULL AND l.person=?))")
        params += [f["person"], f["person"]]
    if f["alert"] == "lowstock":
        where.append("i.min_qty IS NOT NULL AND i.quantity <= i.min_qty")
    elif f["alert"] == "caldue":
        where.append("i.next_due != '' AND i.next_due <= date('now', '+30 days')")
    elif f["alert"] == "out":
        where.append("EXISTS(SELECT 1 FROM loans l WHERE l.item_id=i.id AND l.returned_at IS NULL)")
    filtered = bool(q or any(f.values()))
    sql = ITEM_SELECT + (" WHERE " + " AND ".join(where) if where else "")
    order = "i.next_due='' , i.next_due" if f["alert"] == "caldue" else "i.category, i.name"
    items = conn.execute(sql + f" ORDER BY {order}", params).fetchall()

    stats = None
    recent = []
    if not filtered:
        one = lambda s: conn.execute(s).fetchone()[0]
        stats = dict(
            total=one("SELECT COUNT(*) FROM items"),
            instruments=one("SELECT COUNT(*) FROM items WHERE kind='instrument'"),
            unverified=one("SELECT COUNT(*) FROM items WHERE status='Not verified'"),
            issues=one("SELECT COUNT(*) FROM items WHERE status IN ('Known issue','Defective','Under repair')"),
            out=one("SELECT COUNT(DISTINCT item_id) FROM loans WHERE returned_at IS NULL"),
            lowstock=one("SELECT COUNT(*) FROM items WHERE min_qty IS NOT NULL AND quantity <= min_qty"),
            caldue=one("SELECT COUNT(*) FROM items WHERE next_due != '' AND next_due <= date('now','+30 days')"),
            overdue=one("SELECT COUNT(*) FROM items WHERE next_due != '' AND next_due < date('now')"),
            wishes=one("SELECT COUNT(*) FROM wishlist WHERE status IN ('Wanted','Ordered')"),
        )
        recent = conn.execute("SELECT * FROM history WHERE user != 'import' ORDER BY id DESC LIMIT 8").fetchall()
    return render_template(
        "index.html", items=items, q=q, f=f, filtered=filtered, stats=stats, recent=recent,
        categories=db.list_values(conn, "category"), locations=db.list_values(conn, "location"),
        instrument_view=(f["kind"] == "instrument"))


# ---------------------------------------------------------------- item page
@app.route("/item/<int:item_id>")
def item_page(item_id):
    conn = get_db()
    it = get_item(item_id)
    loans_open = conn.execute("SELECT * FROM loans WHERE item_id=? AND returned_at IS NULL ORDER BY id",
                              (item_id,)).fetchall()
    loans_past = conn.execute("SELECT * FROM loans WHERE item_id=? AND returned_at IS NOT NULL "
                              "ORDER BY id DESC LIMIT 10", (item_id,)).fetchall()
    files = conn.execute("SELECT * FROM attachments WHERE item_id=? ORDER BY id", (item_id,)).fetchall()
    hist = conn.execute("SELECT * FROM history WHERE item_id=? ORDER BY id DESC", (item_id,)).fetchall()
    available = max(it["quantity"] - it["out_qty"], 0)
    return render_template("item.html", it=it, loans_open=loans_open, loans_past=loans_past, files=files,
                           hist=hist, available=available)


def form_lists():
    conn = get_db()
    subcats = [r[0] for r in conn.execute(
        "SELECT DISTINCT subcategory FROM items WHERE subcategory != '' ORDER BY subcategory")]
    makers = [r[0] for r in conn.execute(
        "SELECT DISTINCT manufacturer FROM items WHERE manufacturer != '' ORDER BY manufacturer")]
    return dict(categories=db.list_values(conn, "category"), locations=db.list_values(conn, "location"),
                subcats=subcats, makers=makers)


def read_item_form():
    """Read the add/edit form. Returns (values, errors, new_list_values)."""
    fm = request.form
    v, errors, added = {}, [], []
    for field in ("name", "part_number", "manufacturer", "subcategory", "description", "issues", "notes",
                  "serial_number", "asset_id", "url"):
        v[field] = fm.get(field, "").strip()
    if v["subcategory"] == "__new__":
        v["subcategory"] = fm.get("subcategory_new", "").strip()
    v["kind"] = fm.get("kind") if fm.get("kind") in db.KINDS else "part"
    v["status"] = fm.get("status") if fm.get("status") in db.STATUSES else "OK"
    for field, list_name in (("category", "category"), ("location", "location"), ("responsible", "person")):
        val = fm.get(field, "").strip()
        if val == "__new__":
            val = fm.get(field + "_new", "").strip()
            if val and db.add_list_value(get_db(), list_name, val):
                added.append(f"{db.LIST_NAMES[list_name][:-1].lower()} '{val}'")
        v[field] = val
    v["quantity"] = to_int(fm.get("quantity"), default=1, minimum=0)
    v["min_qty"] = to_int(fm.get("min_qty"), default=None, minimum=0)
    v["bands"] = ";".join(b for b in db.BAND_CODES if b in fm.getlist("bands"))
    for field in ("last_calibrated", "next_due"):
        raw = fm.get(field, "").strip()
        v[field] = valid_date(raw)
        if raw and not v[field]:
            errors.append(f"{db.FIELD_LABEL[field]}: '{raw}' is not a date (use the date picker).")
    if not v["name"]:
        errors.append("Name is required.")
    return v, errors, added


@app.route("/item/new", methods=["GET", "POST"])
def item_new():
    conn = get_db()
    wish_id = to_int(request.values.get("wish"))
    if request.method == "POST":
        v, errors, added = read_item_form()
        if errors:
            for e in errors:
                flash(e, "error")
            return render_template("item_form.html", it=v, mode="new", wish_id=wish_id, **form_lists())
        stamp = db.now()
        cols = list(v.keys())
        cur = conn.execute(
            f"INSERT INTO items({', '.join(cols)}, source, created_at, updated_at) "
            f"VALUES({', '.join('?' * len(cols))}, ?, ?, ?)",
            [v[c] for c in cols] + ["Added in app", stamp, stamp])
        new_id = cur.lastrowid
        details = f"{v['quantity']} × in '{v['location'] or 'no location'}', status {v['status']}"
        if wish_id:
            conn.execute("UPDATE wishlist SET status='Received', item_id=?, updated_at=? WHERE id=?",
                         (new_id, stamp, wish_id))
            details += " (received from wishlist)"
        db.log(conn, new_id, item_label(v), user_name(), "added", details)
        conn.commit()
        for a in added:
            flash(f"Added new {a} to the lists.", "ok")
        flash("Saved.", "ok")
        return redirect(url_for("item_page", item_id=new_id))
    # GET: empty form, a copy of another item, or prefilled from the wishlist
    it = {"kind": request.args.get("kind", "part"), "status": "OK", "quantity": 1, "bands": "",
          "location": request.cookies.get("unpack_loc", "")}
    copy_id = to_int(request.args.get("copy"))
    if copy_id:
        src = get_item(copy_id)
        for k in ("kind", "name", "part_number", "manufacturer", "category", "subcategory", "description",
                  "bands", "location", "responsible", "url", "min_qty"):
            it[k] = src[k]
        it["quantity"] = 1 if src["kind"] == "instrument" else src["quantity"]
    if wish_id:
        w = conn.execute("SELECT * FROM wishlist WHERE id=?", (wish_id,)).fetchone()
        if w:
            it.update(name=w["name"], part_number=w["part_number"], manufacturer=w["manufacturer"],
                      quantity=w["qty"], url=w["url"], responsible=w["requested_by"],
                      notes=f"Bought via the wishlist (requested by {w['requested_by'] or '?'}"
                            f"{', project ' + w['project'] if w['project'] else ''}).")
    return render_template("item_form.html", it=it, mode="new", wish_id=wish_id, **form_lists())


@app.route("/item/<int:item_id>/edit", methods=["GET", "POST"])
def item_edit(item_id):
    conn = get_db()
    old = get_item(item_id)
    if request.method == "POST":
        v, errors, added = read_item_form()
        if errors:
            for e in errors:
                flash(e, "error")
            merged = dict(old); merged.update(v)
            return render_template("item_form.html", it=merged, mode="edit", **form_lists())
        changes = []
        for field, label in db.ITEM_FIELDS:
            a, b = old[field], v.get(field)
            if (a if a is not None else "") == (b if b is not None else ""):
                continue
            if field == "bands":
                a, b = db.bands_to_text(a) or "none", db.bands_to_text(b) or "none"
            if field in ("description", "issues", "notes"):
                short = (b or "")[:120] + ("…" if b and len(b) > 120 else "")
                changes.append(f"{label} changed to: '{short}'" if b else f"{label} cleared")
            else:
                changes.append(f"{label}: '{a if a not in (None, '') else '–'}' → '{b if b not in (None, '') else '–'}'")
        if changes:
            sets = ", ".join(f"{k}=?" for k in v)
            conn.execute(f"UPDATE items SET {sets}, updated_at=? WHERE id=?",
                         list(v.values()) + [db.now(), item_id])
            db.log(conn, item_id, item_label(v), user_name(), "edited", "; ".join(changes))
            conn.commit()
            flash("Saved.", "ok")
        else:
            flash("Nothing changed.", "info")
        for a in added:
            flash(f"Added new {a} to the lists.", "ok")
        return redirect(url_for("item_page", item_id=item_id))
    return render_template("item_form.html", it=old, mode="edit", **form_lists())


@app.post("/item/<int:item_id>/delete")
def item_delete(item_id):
    conn = get_db()
    it = get_item(item_id)
    conn.execute("DELETE FROM items WHERE id=?", (item_id,))
    db.log(conn, item_id, item_label(it), user_name(), "deleted",
           f"was {it['quantity']} × in '{it['location']}'")
    conn.commit()
    flash(f"Deleted '{it['name']}'.", "ok")
    return redirect(url_for("index"))


# ---------------------------------------------------------------- borrowing
@app.post("/item/<int:item_id>/take")
def item_take(item_id):
    conn = get_db()
    it = get_item(item_id)
    person = request.form.get("person", "").strip() or user_name()
    if not person:
        flash("Choose your name first (top right).", "error")
        return redirect(url_for("item_page", item_id=item_id))
    available = it["quantity"] - it["out_qty"]
    qty = to_int(request.form.get("qty"), default=1, minimum=1)
    if qty > available:
        flash(f"Only {available} available.", "error")
        return redirect(url_for("item_page", item_id=item_id))
    note = request.form.get("note", "").strip()
    conn.execute("INSERT INTO loans(item_id, person, qty, note, taken_at) VALUES(?,?,?,?,?)",
                 (item_id, person, qty, note, db.now()))
    db.log(conn, item_id, item_label(it), user_name() or person, "taken",
           f"{qty} × taken by {person}" + (f" – {note}" if note else ""))
    conn.commit()
    flash(f"Recorded: {person} has {qty} × this item.", "ok")
    return redirect(url_for("item_page", item_id=item_id))


@app.post("/loan/<int:loan_id>/return")
def loan_return(loan_id):
    conn = get_db()
    loan = conn.execute("SELECT * FROM loans WHERE id=?", (loan_id,)).fetchone()
    if loan is None or loan["returned_at"]:
        abort(404)
    it = get_item(loan["item_id"])
    conn.execute("UPDATE loans SET returned_at=?, returned_by=? WHERE id=?",
                 (db.now(), user_name(), loan_id))
    db.log(conn, it["id"], item_label(it), user_name(), "returned",
           f"{loan['qty']} × returned (was with {loan['person']}) to '{it['location']}'")
    conn.commit()
    flash(f"Returned. Please put it back in: {it['location'] or 'its location'}.", "ok")
    return redirect(request.form.get("next") or url_for("item_page", item_id=it["id"]))


# ---------------------------------------------------------------- manuals / attachments
@app.post("/item/<int:item_id>/attach")
def item_attach(item_id):
    conn = get_db()
    it = get_item(item_id)
    title = request.form.get("title", "").strip()
    link = request.form.get("link", "").strip()
    upload = request.files.get("file")
    if upload and upload.filename:
        fname = secure_filename(upload.filename) or "file"
        rel = os.path.join(str(item_id), uuid.uuid4().hex + "_" + fname)
        os.makedirs(os.path.join(shared.UPLOADS, str(item_id)), exist_ok=True)
        upload.save(os.path.join(shared.UPLOADS, rel))
        title = title or upload.filename
        conn.execute("INSERT INTO attachments(item_id, kind, title, target, added_by, added_at) "
                     "VALUES(?,?,?,?,?,?)", (item_id, "file", title, rel.replace("\\", "/"), user_name(), db.now()))
    elif link:
        if not re.match(r"^(https?://|file:|\\\\|[A-Za-z]:\\)", link):
            link = "https://" + link
        title = title or link
        conn.execute("INSERT INTO attachments(item_id, kind, title, target, added_by, added_at) "
                     "VALUES(?,?,?,?,?,?)", (item_id, "link", title, link, user_name(), db.now()))
    else:
        flash("Choose a file or paste a link.", "error")
        return redirect(url_for("item_page", item_id=item_id) + "#files")
    db.log(conn, item_id, item_label(it), user_name(), "manual/file added", title)
    conn.commit()
    flash("Added.", "ok")
    return redirect(url_for("item_page", item_id=item_id) + "#files")


@app.route("/file/<int:att_id>")
def file_open(att_id):
    a = get_db().execute("SELECT * FROM attachments WHERE id=?", (att_id,)).fetchone()
    if a is None or a["kind"] != "file":
        abort(404)
    path = os.path.normpath(os.path.join(shared.UPLOADS, a["target"]))
    if os.path.commonpath([os.path.abspath(path), os.path.abspath(shared.UPLOADS)]) != os.path.abspath(shared.UPLOADS) or not os.path.exists(path):
        abort(404)
    return send_file(path, download_name=os.path.basename(path).split("_", 1)[-1])


@app.post("/file/<int:att_id>/delete")
def file_delete(att_id):
    conn = get_db()
    a = conn.execute("SELECT * FROM attachments WHERE id=?", (att_id,)).fetchone()
    if a is None:
        abort(404)
    it = get_item(a["item_id"])
    conn.execute("DELETE FROM attachments WHERE id=?", (att_id,))
    db.log(conn, it["id"], item_label(it), user_name(), "manual/file removed", a["title"])
    conn.commit()
    flash("Removed.", "ok")
    return redirect(url_for("item_page", item_id=it["id"]) + "#files")


# ---------------------------------------------------------------- verification of the old list
@app.route("/verify")
def verify():
    conn = get_db()
    category = request.args.get("category", "")
    source = request.args.get("source", "")
    q = request.args.get("q", "").strip()
    where, params = ["status='Not verified'"], []
    if category:
        where.append("category=?"); params.append(category)
    if source:
        where.append("source=?"); params.append(source)
    for word in q.split():
        where.append("(name LIKE ? OR part_number LIKE ? OR description LIKE ? OR serial_number LIKE ?)")
        params += [f"%{word}%"] * 4
    items = conn.execute("SELECT * FROM items WHERE " + " AND ".join(where) + " ORDER BY category, name",
                         params).fetchall()
    total_old = conn.execute("SELECT COUNT(*) FROM items WHERE source LIKE 'Old list%'").fetchone()[0]
    done = conn.execute("SELECT COUNT(*) FROM items WHERE source LIKE 'Old list%' "
                        "AND status != 'Not verified'").fetchone()[0]
    missing = conn.execute("SELECT COUNT(*) FROM items WHERE source LIKE 'Old list%' "
                           "AND status='Missing'").fetchone()[0]
    sources = [r[0] for r in conn.execute("SELECT DISTINCT source FROM items WHERE source LIKE 'Old list%'")]
    cats = [r[0] for r in conn.execute("SELECT DISTINCT category FROM items WHERE status='Not verified' "
                                       "ORDER BY category")]
    return render_template("verify.html", items=items, total_old=total_old, done=done, missing=missing,
                           sources=sources, cats=cats, category=category, source=source, q=q,
                           locations=db.list_values(conn, "location"),
                           unpack_loc=request.cookies.get("unpack_loc", ""))


@app.post("/verify/location")
def verify_set_location():
    loc = request.form.get("unpack_loc", "")
    resp = make_response(redirect(request.form.get("next") or url_for("verify")))
    resp.set_cookie("unpack_loc", loc, max_age=60 * 60 * 24 * 30)
    return resp


@app.post("/verify/<int:item_id>")
def verify_item(item_id):
    conn = get_db()
    it = get_item(item_id)
    action = request.form.get("action")
    back = request.form.get("next") or url_for("verify")
    if action == "found":
        qty = to_int(request.form.get("qty"), default=it["quantity"], minimum=0)
        loc = request.form.get("location", "").strip()
        notes = it["notes"]
        expected = it["old_list_qty"]
        if expected is not None and qty != expected:
            notes = (notes + " " if notes else "") + f"Old list said {expected}, found {qty} on {db.today()}."
        conn.execute("UPDATE items SET status='OK', quantity=?, location=?, notes=?, updated_at=? WHERE id=?",
                     (qty, loc, notes, db.now(), item_id))
        db.log(conn, item_id, item_label(it), user_name(), "verified",
               f"found {qty}" + (f" of {expected} expected" if expected is not None else "")
               + f" in '{loc or 'no location'}'")
        flash(f"✓ {it['name'][:60]}: found {qty}.", "ok")
    elif action == "missing":
        conn.execute("UPDATE items SET status='Missing', updated_at=? WHERE id=?", (db.now(), item_id))
        db.log(conn, item_id, item_label(it), user_name(), "verified", "not found → status Missing")
        flash(f"✗ {it['name'][:60]}: marked as Missing.", "info")
    conn.commit()
    return redirect(back)


# ---------------------------------------------------------------- wishlist
@app.route("/wishlist", methods=["GET", "POST"])
def wishlist():
    conn = get_db()
    if request.method == "POST":
        fm = request.form
        name = fm.get("name", "").strip()
        if not name:
            flash("Name is required.", "error")
        else:
            requested_by = fm.get("requested_by", "").strip()
            if requested_by == "__new__":
                requested_by = fm.get("requested_by_new", "").strip()
                if requested_by:
                    db.add_list_value(conn, "person", requested_by)
            price_val = parse_price(fm.get("price_eur", ""))
            stamp = db.now()
            conn.execute(
                "INSERT INTO wishlist(name, part_number, manufacturer, qty, url, requested_by, reason, project, "
                "price_eur, status, created_at, updated_at) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
                (name, fm.get("part_number", "").strip(), fm.get("manufacturer", "").strip(),
                 to_int(fm.get("qty"), 1, 1), fm.get("url", "").strip(),
                 requested_by or user_name(), fm.get("reason", "").strip(),
                 fm.get("project", "").strip(), price_val, "Wanted", stamp, stamp))
            db.log(conn, None, f"Wishlist: {name}", user_name(), "wishlist: added", fm.get("reason", "").strip())
            conn.commit()
            flash("Added to the wishlist.", "ok")
        return redirect(url_for("wishlist"))
    show = request.args.get("show", "open")
    sql = "SELECT * FROM wishlist"
    if show == "open":
        sql += " WHERE status IN ('Wanted','Ordered')"
    rows = conn.execute(sql + " ORDER BY CASE status WHEN 'Wanted' THEN 0 WHEN 'Ordered' THEN 1 "
                              "WHEN 'Received' THEN 2 ELSE 3 END, id DESC").fetchall()
    total = sum((r["price_eur"] or 0) * (r["qty"] or 1) for r in rows if r["status"] == "Wanted")
    return render_template("wishlist.html", rows=rows, show=show, total=total,
                           WISH_STATUSES=db.WISH_STATUSES)


@app.post("/wishlist/<int:wid>/status")
def wishlist_status(wid):
    conn = get_db()
    w = conn.execute("SELECT * FROM wishlist WHERE id=?", (wid,)).fetchone()
    new = request.form.get("status")
    if w is None or new not in db.WISH_STATUSES:
        abort(400)
    if new == "Received":
        return redirect(url_for("item_new", wish=wid))
    conn.execute("UPDATE wishlist SET status=?, updated_at=? WHERE id=?", (new, db.now(), wid))
    db.log(conn, None, f"Wishlist: {w['name']}", user_name(), "wishlist: status", f"{w['status']} → {new}")
    conn.commit()
    return redirect(url_for("wishlist"))


@app.post("/wishlist/<int:wid>/delete")
def wishlist_delete(wid):
    conn = get_db()
    w = conn.execute("SELECT * FROM wishlist WHERE id=?", (wid,)).fetchone()
    if w:
        conn.execute("DELETE FROM wishlist WHERE id=?", (wid,))
        db.log(conn, None, f"Wishlist: {w['name']}", user_name(), "wishlist: deleted", "")
        conn.commit()
    return redirect(url_for("wishlist"))


# ---------------------------------------------------------------- history
@app.route("/history")
def history():
    conn = get_db()
    who = request.args.get("who", "")
    sql, params = "SELECT * FROM history WHERE user != 'import'", []
    if who:
        sql += " AND user=?"; params.append(who)
    rows = conn.execute(sql + " ORDER BY id DESC LIMIT 500", params).fetchall()
    return render_template("history.html", rows=rows, who=who)


# ---------------------------------------------------------------- settings: editable lists
LIST_FIELDS = {"category": [("items", "category")],
               "location": [("items", "location")],
               "person": [("items", "responsible"), ("loans", "person"), ("wishlist", "requested_by")]}


@app.route("/settings")
def settings():
    conn = get_db()
    lists = {}
    for name in db.LIST_NAMES:
        vals = []
        for v in db.list_values(conn, name):
            used = sum(conn.execute(f"SELECT COUNT(*) FROM {t} WHERE {c}=?", (v,)).fetchone()[0]
                       for t, c in LIST_FIELDS[name] if t == "items")
            vals.append((v, used))
        lists[name] = vals
    return render_template("settings.html", lists=lists, LIST_NAMES=db.LIST_NAMES)


@app.post("/settings/<list_name>")
def settings_change(list_name):
    if list_name not in db.LIST_NAMES:
        abort(404)
    conn = get_db()
    action = request.form.get("action")
    value = request.form.get("value", "").strip()
    new = request.form.get("new", "").strip()
    label = db.LIST_NAMES[list_name][:-1].lower()
    if action == "add" and new:
        if db.add_list_value(conn, list_name, new):
            flash(f"Added {label} '{new}'.", "ok")
        else:
            flash(f"'{new}' is already in the list.", "info")
    elif action == "rename" and value and new and new != value:
        try:
            conn.execute("UPDATE lists SET value=? WHERE list=? AND value=?", (new, list_name, value))
        except sqlite3.IntegrityError:
            flash(f"'{new}' already exists.", "error")
            return redirect(url_for("settings") + f"#{list_name}")
        n = 0
        for t, c in LIST_FIELDS[list_name]:
            n += conn.execute(f"UPDATE {t} SET {c}=? WHERE {c}=?", (new, value)).rowcount
        db.log(conn, None, f"List: {db.LIST_NAMES[list_name]}", user_name(), "renamed",
               f"'{value}' → '{new}' ({n} records updated)")
        flash(f"Renamed '{value}' to '{new}' ({n} records updated).", "ok")
    elif action == "delete" and value:
        used = sum(conn.execute(f"SELECT COUNT(*) FROM {t} WHERE {c}=?", (value,)).fetchone()[0]
                   for t, c in LIST_FIELDS[list_name] if t == "items")
        if used:
            flash(f"'{value}' is still used by {used} item(s). Rename it, or move those items first.", "error")
        else:
            conn.execute("DELETE FROM lists WHERE list=? AND value=?", (list_name, value))
            flash(f"Deleted '{value}'.", "ok")
    conn.commit()
    return redirect(url_for("settings") + f"#{list_name}")


@app.route("/choose-user", methods=["GET", "POST"])
def choose_user():
    with shared.locked():
        all_users = shared.users()
        if request.method == "POST":
            name = request.form.get("name", "")
            if name == "__new__":
                name = request.form.get("name_new", "")
            try:
                user_id = shared.create_user(name)
            except ValueError as exc:
                return render_template("choose_user.html", users=all_users, error=str(exc)), 400
            kind = request.args.get("next_kind")
            destination = url_for("item_new", kind=kind) if kind in db.KINDS else url_for("index")
            resp = make_response(redirect(destination))
            resp.set_cookie("inventory_user", user_id, max_age=60 * 60 * 24 * 365, httponly=True,
                            samesite="Lax")
            return resp
        return render_template("choose_user.html", users=all_users)


# ---------------------------------------------------------------- Excel export / import
@app.route("/export")
def export():
    buf = excel_io.export_workbook(get_db())
    return send_file(buf, as_attachment=True, download_name=f"Lab_Inventory_{db.today()}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/import", methods=["GET", "POST"])
def import_page():
    result = None
    if request.method == "POST":
        f = request.files.get("file")
        if not f or not f.filename.lower().endswith(".xlsx"):
            flash("Choose an .xlsx file.", "error")
        else:
            try:
                result = excel_io.import_new_items(get_db(), f, user_name())
                get_db().commit()
            except Exception as e:  # show the problem instead of a crash page
                get_db().rollback()
                flash(f"Could not read the file: {e}", "error")
    return render_template("import.html", result=result)


# ---------------------------------------------------------------- startup
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--lan", action="store_true", help="allow access from other computers on the network")
    ap.add_argument("--port", type=int, default=5000)
    ap.add_argument("--no-browser", action="store_true")
    args = ap.parse_args()
    with shared.locked():
        shared.users()
        backup = shared.backup()
    print(f"  Backup saved to {backup}")
    host = "0.0.0.0" if args.lan else "127.0.0.1"
    url = f"http://127.0.0.1:{args.port}/choose-user"
    print(f"\n  Lab Inventory is running at {url}")
    if args.lan:
        print("  Other computers on the network: http://<this computer's name or IP>:%d" % args.port)
    print("  Keep this window open. Close it to stop the app.\n")
    if not args.no_browser:
        threading.Timer(1.5, lambda: webbrowser.open(url)).start()
    try:
        from waitress import serve
        serve(app, host=host, port=args.port, threads=8)
    except ImportError:
        app.run(host=host, port=args.port, debug=False)


if __name__ == "__main__":
    main()
