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
CREATE INDEX IF NOT EXISTS pending_delivery ON mail(next_attempt) WHERE outgoing IS NOT NULL;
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
    return db.execute(
        "SELECT COALESCE(MAX(uid), 0) FROM mail WHERE mailbox=? AND validity=?",
        (mailbox, validity),
    ).fetchone()[0]


def record(db, mailbox, validity, uid, status, outgoing=None, sender=None, recipient=None):
    with db:
        db.execute(
            """INSERT OR IGNORE INTO mail
            (mailbox, validity, uid, status, needs_mark, outgoing, sender, recipient)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)""",
            (mailbox, validity, uid, status, status == "review", outgoing, sender, recipient),
        )


def marks(db, mailbox, validity):
    return [row["uid"] for row in db.execute(
        "SELECT uid FROM mail WHERE mailbox=? AND validity=? AND needs_mark=1 ORDER BY uid",
        (mailbox, validity),
    )]


def marked(db, mailbox, validity, uid):
    with db:
        db.execute(
            "UPDATE mail SET needs_mark=0 WHERE mailbox=? AND validity=? AND uid=?",
            (mailbox, validity, uid),
        )


def deliver_next(db, send):
    """Serialize submission. A concurrent run can only see a job after the transaction ends."""
    with db:
        db.execute("BEGIN IMMEDIATE")
        now = int(time.time())
        job = db.execute(
            """SELECT * FROM mail WHERE outgoing IS NOT NULL AND next_attempt<=?
            ORDER BY next_attempt, rowid LIMIT 1""",
            (now,),
        ).fetchone()
        if job is None:
            return None
        key = (job["mailbox"], job["validity"], job["uid"])
        try:
            send(job["outgoing"], job["sender"], job["recipient"])
        except OSError as exc:
            attempts = job["attempts"] + 1
            delay = min(3600, 60 * 2 ** min(attempts - 1, 6))
            db.execute(
                "UPDATE mail SET attempts=?, next_attempt=? WHERE mailbox=? AND validity=? AND uid=?",
                (attempts, int(time.time()) + delay, *key),
            )
            return job["uid"], False, type(exc).__name__
        db.execute(
            """UPDATE mail SET outgoing=NULL, sender=NULL, recipient=NULL, sent_at=?
            WHERE mailbox=? AND validity=? AND uid=?""",
            (int(time.time()), *key),
        )
        return job["uid"], True, None
