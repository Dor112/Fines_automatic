"""SQLite progress and an outbox shared by subsequent polls."""

from contextlib import contextmanager
import sqlite3
import time


SCHEMA = """
CREATE TABLE IF NOT EXISTS mail (
    mailbox TEXT NOT NULL,
    validity INTEGER NOT NULL,
    uid INTEGER NOT NULL,
    status TEXT NOT NULL,
    needs_mark INTEGER NOT NULL,
    outgoing BLOB,
    sender TEXT,
    recipient TEXT,
    attempts INTEGER NOT NULL DEFAULT 0,
    next_attempt INTEGER NOT NULL DEFAULT 0,
    sent_at INTEGER,
    PRIMARY KEY (mailbox, validity, uid)
);
CREATE TABLE IF NOT EXISTS folder_progress (
    mailbox TEXT NOT NULL,
    validity INTEGER NOT NULL,
    initial_uid INTEGER NOT NULL,
    last_uid INTEGER NOT NULL,
    PRIMARY KEY (mailbox, validity)
);
-- Only rows in this table can be sent. Legacy mail.outgoing stays inert.
CREATE TABLE IF NOT EXISTS report_items (
    mailbox TEXT NOT NULL,
    validity INTEGER NOT NULL,
    uid INTEGER NOT NULL,
    subject TEXT NOT NULL,
    documents TEXT NOT NULL,
    kind TEXT,
    reason TEXT NOT NULL,
    created_at INTEGER NOT NULL,
    PRIMARY KEY (mailbox, validity, uid)
);
"""


@contextmanager
def open_db(path):
    path.parent.mkdir(parents=True, exist_ok=True)
    connection = sqlite3.connect(path, timeout=15)
    connection.row_factory = sqlite3.Row
    try:
        connection.execute("PRAGMA secure_delete=ON")
        connection.executescript(SCHEMA)
        yield connection
    finally:
        connection.close()


def last_uid(db, mailbox, validity):
    row = db.execute(
        "SELECT last_uid FROM folder_progress WHERE mailbox=? AND validity=?",
        (mailbox, validity),
    ).fetchone()
    return row[0] if row else None


def initialize(db, mailbox, validity, boundary):
    with db:
        db.execute(
            "INSERT OR IGNORE INTO folder_progress VALUES (?, ?, ?, ?)",
            (mailbox, validity, boundary, boundary),
        )


def record(db, mailbox, validity, uid, status, *, subject=None, documents="", result=None, smtp=None):
    """Commit the cursor and the report entry together, including during a partial scan."""
    with db:
        inserted = db.execute(
            """INSERT OR IGNORE INTO mail
            (mailbox, validity, uid, status, needs_mark, sender, recipient)
            VALUES (?, ?, ?, ?, ?, ?, ?)""",
            (mailbox, validity, uid, status, status == "review",
             smtp.sender if smtp else None, smtp.recipient if smtp else None),
        )
        if inserted.rowcount and result is not None:
            db.execute(
                """INSERT INTO report_items (mailbox, validity, uid, subject, documents, kind, reason, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
                (mailbox, validity, uid, subject, documents, result.kind, result.reason, int(time.time())),
            )
        db.execute(
            """UPDATE folder_progress SET last_uid=MAX(last_uid, ?)
            WHERE mailbox=? AND validity=?""",
            (uid, mailbox, validity),
        )


def marks(db, mailbox, validity):
    return [row["uid"] for row in db.execute(
        """SELECT uid FROM mail JOIN folder_progress USING (mailbox, validity)
        WHERE mailbox=? AND validity=? AND uid>initial_uid AND needs_mark=1 ORDER BY uid""",
        (mailbox, validity),
    )]


def marked(db, mailbox, validity, uid):
    with db:
        db.execute(
            "UPDATE mail SET needs_mark=0 WHERE mailbox=? AND validity=? AND uid=?",
            (mailbox, validity, uid),
        )


def deliver_report(db, mailbox, validity, smtp, send):
    """Send one summary, merging new results into a pending retry for this destination."""
    with db:
        db.execute("BEGIN IMMEDIATE")
        now = int(time.time())
        items = db.execute(
            """SELECT uid, status, subject, documents, kind, reason, created_at, attempts, next_attempt
            FROM report_items JOIN mail USING (mailbox, validity, uid)
            WHERE mailbox=? AND validity=? AND sender=? AND recipient=? ORDER BY uid""",
            (mailbox, validity, smtp.sender, smtp.recipient),
        ).fetchall()
        if not items or max(row["next_attempt"] for row in items) > now:
            return None
        keys = [(mailbox, validity, row["uid"]) for row in items]
        try:
            send(items)
        except OSError as exc:
            attempts = max(row["attempts"] for row in items) + 1
            delay = min(3600, 60 * 2 ** min(attempts - 1, 6))
            retry = int(time.time()) + delay
            db.executemany(
                "UPDATE mail SET attempts=?, next_attempt=? WHERE mailbox=? AND validity=? AND uid=?",
                [(attempts, retry, *key) for key in keys],
            )
            return len(items), exc
        sent_at = int(time.time())
        db.executemany(
            """UPDATE mail SET sender=NULL, recipient=NULL, sent_at=?, next_attempt=0
            WHERE mailbox=? AND validity=? AND uid=?""",
            [(sent_at, *key) for key in keys],
        )
        db.executemany("DELETE FROM report_items WHERE mailbox=? AND validity=? AND uid=?", keys)
        return len(items), None
