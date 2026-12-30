"""What has been handled already, kept in a small SQLite database."""
import sqlite3
from contextlib import contextmanager
from datetime import datetime, timezone

import config

FINISHED = ("completed", "not_supported", "exact_copy")


@contextmanager
def database():
    config.DATABASE_FILE.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(config.DATABASE_FILE)
    try:
        conn.execute("CREATE TABLE IF NOT EXISTS attachments (id TEXT PRIMARY KEY, name TEXT, details TEXT, handled_at TEXT)")
        conn.execute("""CREATE TABLE IF NOT EXISTS files (
            name TEXT, file_hash TEXT, size INTEGER, modified INTEGER, status TEXT, details TEXT, data_hash TEXT, handled_at TEXT,
            PRIMARY KEY (name, file_hash))""")
        yield conn
        conn.commit()
    finally:
        conn.close()


def now():
    return datetime.now(timezone.utc).isoformat()


def attachment_done(attachment_id):
    with database() as conn:
        return conn.execute("SELECT 1 FROM attachments WHERE id = ?", (attachment_id,)).fetchone() is not None


def record_attachment(attachment_id, name, details):
    with database() as conn:
        conn.execute("INSERT OR REPLACE INTO attachments VALUES (?, ?, ?, ?)", (attachment_id, name, details, now()))


def record_file(path, file_hash, status, details="", data_hash=None):
    info = path.stat()
    with database() as conn:
        conn.execute("INSERT OR REPLACE INTO files VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                     (path.name, file_hash, info.st_size, info.st_mtime_ns, status, details, data_hash, now()))


def file_done(path, file_hash=None):
    """True if this file is finished. Name, size and time are enough to know that without opening it."""
    info = path.stat()
    with database() as conn:
        rows = conn.execute("SELECT file_hash, size, modified FROM files WHERE name = ? AND status IN (?, ?, ?)", (path.name, *FINISHED)).fetchall()
    return any(row[1:] == (info.st_size, info.st_mtime_ns) or row[0] == file_hash for row in rows)


def names_with_data(data_hash):
    with database() as conn:
        return {row[0] for row in conn.execute("SELECT name FROM files WHERE data_hash = ? AND status = 'completed'", (data_hash,))}
