"""SQLite progress and an outbox shared by subsequent polls."""

from contextlib import contextmanager
from dataclasses import dataclass
import sqlite3
import time

from .checker import Result


@dataclass(frozen=True)
class CheckedMail:
    uid: int
    status: str
    subject: str = ""
    documents: str = ""
    result: Result | None = None


SCHEMA = """
CREATE TABLE IF NOT EXISTS mail (
    mailbox TEXT NOT NULL,
    validity INTEGER NOT NULL,
    uid INTEGER NOT NULL,
    status TEXT NOT NULL,
    needs_mark INTEGER NOT NULL, -- 1 adds the review flag, -1 removes it, 0 needs no change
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
    recheck_id TEXT,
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
        with connection:
            connection.execute("BEGIN IMMEDIATE")
            columns = {row["name"] for row in connection.execute("PRAGMA table_info(report_items)")}
            if "recheck_id" not in columns:
                connection.execute("ALTER TABLE report_items ADD COLUMN recheck_id TEXT")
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


def record(db, mailbox, validity, smtp, messages, *, recheck_id=None):
    """Commit one new message or an entire completed recheck, without rewinding the cursor."""
    scope = (mailbox, validity)
    with db:
        if recheck_id:
            db.execute(
                "INSERT OR IGNORE INTO folder_progress VALUES (?, ?, 0, 0)", scope,
            )
        for item in messages:
            key = (*scope, item.uid)
            result = item.result
            changed = db.execute(
                """INSERT INTO mail (mailbox, validity, uid, status, needs_mark, sender, recipient)
                VALUES (?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(mailbox, validity, uid) DO UPDATE SET
                    status=excluded.status, sender=excluded.sender, recipient=excluded.recipient,
                    attempts=0, next_attempt=0, sent_at=NULL,
                    needs_mark=CASE WHEN excluded.status='ok' AND (mail.status='review' OR mail.needs_mark=-1)
                                    THEN -1 ELSE excluded.needs_mark END
                WHERE ? IS NOT NULL""",
                (*key, item.status, item.status == "review", smtp.sender if result else None,
                 smtp.recipient if result else None, recheck_id),
            )
            if not changed.rowcount:
                continue
            if result is None:
                db.execute("DELETE FROM report_items WHERE mailbox=? AND validity=? AND uid=?", key)
                continue
            db.execute(
                """INSERT OR REPLACE INTO report_items
                (mailbox, validity, uid, subject, documents, kind, reason, created_at, recheck_id)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                (*key, item.subject, item.documents, result.kind, result.reason, int(time.time()), recheck_id),
            )
        db.execute(
            """UPDATE folder_progress SET last_uid=MAX(last_uid, ?)
            WHERE mailbox=? AND validity=?""",
            (max((item.uid for item in messages), default=0), *scope),
        )


def marks(db, mailbox, validity, recheck_id=None):
    return [(row["uid"], row["needs_mark"]) for row in db.execute(
        """SELECT uid, needs_mark FROM mail JOIN folder_progress USING (mailbox, validity)
        LEFT JOIN report_items USING (mailbox, validity, uid)
        WHERE mailbox=? AND validity=? AND needs_mark<>0 AND (uid>initial_uid OR recheck_id IS NOT NULL)
        AND (? IS NULL OR recheck_id=?) ORDER BY uid""",
        (mailbox, validity, recheck_id, recheck_id),
    )]


def marked(db, mailbox, validity, uid):
    with db:
        db.execute(
            "UPDATE mail SET needs_mark=0 WHERE mailbox=? AND validity=? AND uid=?",
            (mailbox, validity, uid),
        )


def deliver_report(db, mailbox, validity, smtp, send, *, recheck_id=None):
    """Send one summary, merging new results into a pending retry for this destination."""
    with db:
        db.execute("BEGIN IMMEDIATE")
        now = int(time.time())
        items = db.execute(
            """SELECT uid, status, subject, documents, kind, reason, created_at, attempts, next_attempt, recheck_id
            FROM report_items JOIN mail USING (mailbox, validity, uid)
            WHERE mailbox=? AND validity=? AND sender=? AND recipient=?
              AND (? IS NULL OR recheck_id=?) ORDER BY uid""",
            (mailbox, validity, smtp.sender, smtp.recipient, recheck_id, recheck_id),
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
