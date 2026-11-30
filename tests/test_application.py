from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from io import BytesIO
from pathlib import Path
import smtplib
import tempfile
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from fines import mail, state
from fines.checker import check_document
from fines.docx import read_docx
from fines.settings import ImapSettings, Settings, SmtpSettings


def document(variable, fixed="фиксированная часть", yellow=False):
    xml = f"""<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:body><w:p>
    <w:r><w:t>Банк </w:t></w:r>
    <w:r>{'<w:rPr><w:highlight w:val="yellow"/></w:rPr>' if yellow else ''}<w:t>{variable}</w:t></w:r>
    <w:r><w:t>, {fixed}.</w:t></w:r>
    </w:p></w:body></w:document>"""
    types = """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Override PartName="/word/document.xml"
    ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    </Types>"""
    buffer = BytesIO()
    with ZipFile(buffer, "w") as archive:
        archive.writestr("[Content_Types].xml", types)
        archive.writestr("word/document.xml", xml)
    return buffer.getvalue()


def wire(attachment):
    message = EmailMessage(policy=policy.SMTP)
    message["From"] = "origin@example.net"
    message["To"] = "fines@example.net"
    message["Subject"] = "Уведомление"
    message.set_content("Во вложении документ.")
    message.add_attachment(attachment, maintype="application", subtype="octet-stream", filename="test.docx")
    return message.as_bytes()


class FakeImap:
    def __init__(self, messages, flags=rb"(\Seen \*)"):
        self.messages = messages
        self.flags = flags
        self.marked = []

    def login(self, username, password):
        return "OK", []

    def select(self, folder):
        return "OK", [b"3"]

    def response(self, command):
        data = {"PERMANENTFLAGS": [self.flags], "UIDVALIDITY": [b"28"]}
        return command, data[command]

    def uid(self, command, *args):
        if command == "SEARCH":
            start = int(args[2].split(":")[0])
            return "OK", [" ".join(str(uid) for uid in self.messages if uid >= start).encode()]
        uid = int(args[0])
        if command == "STORE":
            self.marked.append((uid, *args[1:]))
            return "OK", [None]
        raw = self.messages[uid]
        if args[1] == "(RFC822.SIZE)":
            return "OK", [f"1 (UID {uid} RFC822.SIZE {len(raw)})".encode()]
        if args[1].startswith("(BODY.PEEK[]<0."):
            return "OK", [(f"1 (UID {uid} BODY[]<0> {{{len(raw)}}}".encode(), raw), b")"]
        raise AssertionError(args)

    def logout(self):
        return "BYE", []


class ApplicationTests(unittest.TestCase):
    def setUp(self):
        self.references = {"opkc-mcc": read_docx(document("Образец", yellow=True), masks=True)}

    def test_compare_according_to_reference(self):
        good = check_document(document("Другое наименование"), self.references)
        self.assertTrue(good.ok)
        changed = check_document(document("Банк", "исправленная часть", yellow=True), self.references)
        self.assertFalse(changed.ok)
        self.assertIn("исправленная часть", changed.reason)
        self.assertFalse(check_document(document(""), self.references).ok)
        self.assertFalse(check_document(b"not a Word file", self.references).ok)

    def test_both_results_loop_filter_and_retry(self):
        good = wire(document("Новое название"))
        bad = wire(document("Другое название", "исправленная часть"))
        smtp = SmtpSettings("smtp.example.net", 465, "ssl", "", "", "bot@example.net", "team@example.net")
        loop = mail.notice(smtp, "mailbox", 28, 1, "Проверено", check_document(document("ООО"), self.references), good)
        server = FakeImap({1: good, 2: bad, 3: loop})
        sent = []

        def submit(_settings, _timeout, raw, sender, recipient):
            self.assertEqual((sender, recipient), (smtp.sender, smtp.recipient))
            if not sent:
                sent.append(raw)
                raise smtplib.SMTPServerDisconnected("temporary")
            sent.append(raw)

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)
            settings = Settings(
                ImapSettings("imap.example.net", 993, "fines@example.net", "test", "Штрафы"),
                smtp, path / "state.sqlite3", path / "templates.json", 60, 10, 1_000_000,
            )
            with patch.object(mail.imaplib, "IMAP4_SSL", return_value=server), patch.object(mail, "submit", submit):
                with state.open_db(settings.database) as db, patch.object(state.time, "time", return_value=100):
                    with self.assertLogs("fines.mail", level="WARNING"):
                        self.assertFalse(mail.cycle(db, settings, self.references))
                    rows = db.execute("SELECT status, attempts FROM mail ORDER BY uid").fetchall()
                    self.assertEqual([tuple(row) for row in rows], [("ok", 1), ("review", 0), ("ignored", 0)])
                with state.open_db(settings.database) as db, patch.object(state.time, "time", return_value=200):
                    self.assertTrue(mail.cycle(db, settings, self.references))
                    self.assertTrue(mail.cycle(db, settings, self.references))
                    count = db.execute("SELECT COUNT(*) FROM mail WHERE outgoing IS NOT NULL").fetchone()[0]
                    self.assertEqual(count, 0)

        self.assertEqual(server.marked, [(2, "+FLAGS.SILENT", "(FinesNeedsReview)")])
        self.assertEqual(len(sent), 3)
        self.assertEqual(sent[0], sent[2])
        notices = [BytesParser(policy=policy.default).parsebytes(raw) for raw in sent[:2]]
        self.assertTrue(str(notices[0]["Subject"]).startswith("[ПРОВЕРЕНО]"))
        self.assertTrue(str(notices[1]["Subject"]).startswith("[ПРОВЕРИТЬ]"))
        self.assertIn("исправленная часть", notices[1].get_body().get_content())
        attached, = notices[1].iter_attachments()
        self.assertEqual(attached.get_payload(decode=True), bad)

    def test_accept_notice_if_imap_keyword_unsupported(self):
        smtp = SmtpSettings("smtp.example.net", 465, "ssl", "", "", "bot@example.net", "team@example.net")
        server = FakeImap({1: wire(b"damaged")}, flags=rb"(\Seen)")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)
            settings = Settings(
                ImapSettings("imap.example.net", 993, "fines@example.net", "test", "INBOX"),
                smtp, path / "state.sqlite3", path / "templates.json", 60, 10, 1_000_000,
            )
            with state.open_db(settings.database) as db, self.assertLogs("fines.mail", level="WARNING"):
                mail.scan(server, db, settings, self.references)
                status, needs_mark, payload = db.execute("SELECT status, needs_mark, outgoing FROM mail").fetchone()
        self.assertEqual((status, needs_mark), ("review", 1))
        self.assertIsNotNone(payload)
        self.assertFalse(server.marked)


if __name__ == "__main__":
    unittest.main()
