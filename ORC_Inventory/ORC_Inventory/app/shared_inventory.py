"""Coordinated per-user change journals for the shared inventory."""
import contextlib
import json
import msvcrt
import os
import pathlib
import shutil
import sqlite3
import threading
import time
import unicodedata
import uuid
import zipfile

import inventory_db

ROOT = pathlib.Path(os.environ.get(
    "INVENTORY_DATA_DIR", r"S:\61501_Users\Kabir\orc_lab_data"))
USERS = ROOT / "users"
UPLOADS = ROOT / "uploads"
TABLES = ("items", "loans", "attachments", "history", "lists", "wishlist")
_thread_lock = threading.Lock()


@contextlib.contextmanager
def locked(timeout=30):
    if not ROOT.is_dir():
        raise RuntimeError(f"Shared inventory folder is unavailable: {ROOT}")
    if not _thread_lock.acquire(timeout=timeout):
        raise TimeoutError("Timed out waiting for the inventory lock")
    try:
        deadline = time.monotonic() + timeout
        while True:
            try:
                lockfile = open(ROOT / "inventory.lock", "a+b")
                break
            except PermissionError as exc:
                if time.monotonic() >= deadline:
                    raise TimeoutError(f"Cannot open the shared inventory lock: {exc}") from exc
                time.sleep(0.1)
        with lockfile:
            if lockfile.seek(0, os.SEEK_END) == 0:
                lockfile.write(b"\0")
                lockfile.flush()
            while True:
                try:
                    lockfile.seek(0)
                    msvcrt.locking(lockfile.fileno(), msvcrt.LK_NBLCK, 1)
                    break
                except OSError as exc:
                    if time.monotonic() >= deadline:
                        raise TimeoutError(f"Cannot acquire the shared inventory lock: {exc}") from exc
                    time.sleep(0.1)
            try:
                yield
            finally:
                lockfile.seek(0)
                msvcrt.locking(lockfile.fileno(), msvcrt.LK_UNLCK, 1)
    finally:
        _thread_lock.release()


def _read_only(path):
    if str(path).startswith("\\\\"):
        raise RuntimeError("Use a mapped drive letter for the shared inventory, not a UNC path")
    return sqlite3.connect(path.absolute().as_uri() + "?mode=ro", uri=True)


def _setup_metadata(conn, user_id, name, baseline):
    conn.executescript("""
        CREATE TABLE shared_owner (
            id TEXT PRIMARY KEY, name TEXT NOT NULL, baseline INTEGER NOT NULL
        );
        CREATE TABLE shared_changes (
            revision INTEGER NOT NULL, position INTEGER NOT NULL,
            table_name TEXT NOT NULL, operation TEXT NOT NULL, row_data TEXT NOT NULL,
            PRIMARY KEY (revision, position)
        );
    """)
    conn.execute("INSERT INTO shared_owner VALUES (?, ?, ?)", (user_id, name, baseline))
    conn.commit()


def initialize(source, uploads):
    """Create the initial Kabir database; never replace an existing setup."""
    source = pathlib.Path(source)
    uploads = pathlib.Path(uploads)
    if not source.is_file():
        raise RuntimeError(f"Source database does not exist: {source}")
    with locked():
        if USERS.exists() or UPLOADS.exists():
            raise RuntimeError("Shared inventory already exists; refusing to replace it")
        temp = ROOT / (".initializing-" + uuid.uuid4().hex)
        temp.mkdir()
        try:
            temp_users = temp / "users"
            temp_users.mkdir()
            user_id = uuid.uuid4().hex
            target = temp_users / (user_id + ".db")
            with contextlib.closing(_read_only(source)) as src, contextlib.closing(sqlite3.connect(target)) as dst:
                if src.execute("PRAGMA integrity_check").fetchone()[0] != "ok":
                    raise RuntimeError("Source database failed integrity_check")
                src.backup(dst)
                _setup_metadata(dst, user_id, "Kabir", 1)
                if dst.execute("PRAGMA integrity_check").fetchone()[0] != "ok":
                    raise RuntimeError("Migrated database failed integrity_check")
            if uploads.is_dir():
                shutil.copytree(uploads, temp / "uploads")
            else:
                (temp / "uploads").mkdir()
            with contextlib.closing(_read_only(target)) as check:
                for (relative,) in check.execute("SELECT target FROM attachments WHERE kind='file'"):
                    parts = pathlib.PureWindowsPath(relative)
                    if parts.is_absolute() or parts.drive or parts.root or ".." in parts.parts:
                        raise RuntimeError(f"Invalid attachment path: {relative}")
                    if not (temp / "uploads" / pathlib.Path(*parts.parts)).is_file():
                        raise RuntimeError(f"Missing attachment: {relative}")
            os.rename(temp / "uploads", UPLOADS)
            os.rename(temp_users, USERS)
        finally:
            if temp.exists():
                shutil.rmtree(temp)


def users():
    if not USERS.is_dir():
        raise RuntimeError("Shared inventory is not initialized. Run app\\setup_shared.bat first.")
    found = []
    for path in sorted(USERS.glob("*.db")):
        with contextlib.closing(_read_only(path)) as conn:
            row = conn.execute("SELECT id, name, baseline FROM shared_owner").fetchall()
            if len(row) != 1 or path.stem != row[0][0]:
                raise RuntimeError(f"Invalid inventory user database: {path.name}")
            found.append((row[0][0], row[0][1], bool(row[0][2]), path))
    if sum(u[2] for u in found) != 1:
        raise RuntimeError("The shared inventory must have exactly one baseline database")
    names = [u[1].casefold() for u in found]
    if len(set(names)) != len(names):
        raise RuntimeError("Duplicate user names in the shared inventory")
    return found


def create_user(name):
    name = unicodedata.normalize("NFKC", name).strip()
    if not name or len(name) > 80 or any(ord(c) < 32 for c in name):
        raise ValueError("Enter a name between 1 and 80 characters without control characters.")
    for user in users():
        if user[1].casefold() == name.casefold():
            return user[0]
    user_id = uuid.uuid4().hex
    path = USERS / (user_id + ".db")
    with contextlib.closing(sqlite3.connect(path)) as conn:
        _setup_metadata(conn, user_id, name, 0)
    return user_id


class SharedConnection(sqlite3.Connection):
    journal_path = None
    next_revision = None

    def commit(self):
        changes = self.execute(
            "SELECT table_name, operation, row_data FROM temp.change_capture ORDER BY position"
        ).fetchall()
        if changes:
            with contextlib.closing(sqlite3.connect(self.journal_path)) as journal:
                with journal:
                    journal.executemany(
                        "INSERT INTO shared_changes VALUES (?, ?, ?, ?, ?)",
                        [(self.next_revision, i, *row) for i, row in enumerate(changes)],
                    )
            self.next_revision += 1
            self.execute("DELETE FROM temp.change_capture")
        super().commit()


def open_combined(user_id):
    """Build a request-local view. Caller must hold the shared lock until close."""
    all_users = users()
    owner = next((u for u in all_users if u[0] == user_id), None)
    if owner is None:
        raise ValueError("The selected user no longer exists.")
    baseline = next(u for u in all_users if u[2])
    conn = sqlite3.connect(":memory:", factory=SharedConnection)
    try:
        with contextlib.closing(_read_only(baseline[3])) as src:
            src.backup(conn)
        conn.execute("PRAGMA foreign_keys = OFF")
        records = []
        revision_owners = {}
        for _, _, _, path in all_users:
            with contextlib.closing(_read_only(path)) as journal:
                changes = journal.execute(
                    "SELECT revision, position, table_name, operation, row_data FROM shared_changes"
                ).fetchall()
            for revision in {row[0] for row in changes}:
                if revision in revision_owners:
                    raise RuntimeError("Duplicate save revision found in user databases")
                revision_owners[revision] = path
            records.extend(changes)
        records.sort(key=lambda r: (r[0], r[1]))
        for _, _, table, operation, data in records:
            if table not in TABLES or operation not in ("put", "delete"):
                raise RuntimeError("Invalid shared inventory change")
            try:
                row = json.loads(data)
            except json.JSONDecodeError as exc:
                raise RuntimeError("Invalid shared inventory change data") from exc
            if not isinstance(row, dict) or "id" not in row:
                raise RuntimeError("Invalid shared inventory change record")
            if operation == "delete":
                conn.execute(f'DELETE FROM "{table}" WHERE id=?', (row["id"],))
            else:
                columns = list(row)
                allowed = {r[1] for r in conn.execute(f'PRAGMA table_info("{table}")')}
                if set(columns) != allowed:
                    raise RuntimeError(f"Invalid columns in {table} change")
                names = ", ".join(f'"{c}"' for c in columns)
                placeholders = ", ".join("?" for _ in columns)
                updates = ", ".join(f'"{c}"=excluded."{c}"' for c in columns if c != "id")
                conn.execute(
                    f'INSERT INTO "{table}" ({names}) VALUES ({placeholders}) '
                    f'ON CONFLICT(id) DO UPDATE SET {updates}',
                    [row[c] for c in columns],
                )
        sqlite3.Connection.commit(conn)
        conn.execute("PRAGMA foreign_keys = ON")
        violations = conn.execute("PRAGMA foreign_key_check").fetchone()
        if violations:
            raise RuntimeError("Combined inventory contains invalid references")
        conn.execute("""CREATE TEMP TABLE change_capture (
            position INTEGER PRIMARY KEY, table_name TEXT, operation TEXT, row_data TEXT
        )""")
        for table in TABLES:
            cols = [r[1] for r in conn.execute(f'PRAGMA table_info("{table}")')]
            for operation, prefix, event in (("put", "NEW", "INSERT"), ("put", "NEW", "UPDATE"),
                                             ("delete", "OLD", "DELETE")):
                values = ", ".join(f"'{c}', {prefix}.\"{c}\"" for c in cols)
                conn.execute(f"""
                    CREATE TEMP TRIGGER capture_{table}_{event}
                    AFTER {event} ON main."{table}"
                    BEGIN
                        INSERT INTO change_capture(table_name, operation, row_data)
                        VALUES ('{table}', '{operation}', json_object({values}));
                    END
                """)
        conn.row_factory = sqlite3.Row
        conn.journal_path = str(owner[3])
        conn.next_revision = max((r[0] for r in records), default=0) + 1
        return conn
    except Exception:
        conn.close()
        raise


def backup():
    """Create a consistent, complete archive; caller must hold the shared lock."""
    users()
    backup_dir = ROOT / "backups"
    backup_dir.mkdir(exist_ok=True)
    target = backup_dir / ("inventory-" + time.strftime("%Y%m%d-%H%M%S-") + uuid.uuid4().hex + ".zip")
    created = False
    try:
        with open(target, "xb") as file:
            created = True
            with zipfile.ZipFile(file, "w", compression=zipfile.ZIP_DEFLATED) as archive:
                for directory in (USERS, UPLOADS):
                    archive.writestr(directory.name + "/", "")
                    for path in directory.rglob("*"):
                        if path.is_file():
                            archive.write(path, path.relative_to(ROOT))
        with zipfile.ZipFile(target) as archive:
            if archive.testzip() is not None:
                raise RuntimeError("Backup archive failed validation")
    except Exception:
        if created:
            target.unlink()
        raise
    return target


if __name__ == "__main__":
    import argparse

    parser = argparse.ArgumentParser(description="Initialize or back up the shared inventory.")
    parser.add_argument("command", choices=("initialize", "backup"))
    parser.add_argument("--source", default=inventory_db.DB_PATH)
    parser.add_argument("--uploads", default=inventory_db.UPLOADS)
    args = parser.parse_args()
    if args.command == "initialize":
        initialize(args.source, args.uploads)
        print("Shared inventory initialized for Kabir.")
    else:
        with locked():
            print(f"Backup created: {backup()}")
