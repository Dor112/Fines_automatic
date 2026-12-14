from contextlib import redirect_stdout
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from io import BytesIO, StringIO
from pathlib import Path
import smtplib
import ssl
import tempfile
import unittest
from unittest.mock import Mock, patch
from zipfile import ZipFile

from fines import __main__ as cli
from fines import mail, settings, state
from fines.checker import check_document
from fines.docx import read_docx
from fines.settings import ImapSettings, Settings, SmtpSettings


def document(variable, fixed="фиксированная часть", yellow=False, table=""):
    xml = f"""<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:body><w:p>
    <w:r><w:t>Банк </w:t></w:r>
    <w:r>{'<w:rPr><w:highlight w:val="yellow"/></w:rPr>' if yellow else ''}<w:t>{variable}</w:t></w:r>
    <w:r><w:t>, {fixed}.</w:t></w:r>
    </w:p>{table}</w:body></w:document>"""
    types = """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
    <Override PartName="/word/document.xml"
    ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
    </Types>"""
    buffer = BytesIO()
    with ZipFile(buffer, "w") as archive:
        archive.writestr("[Content_Types].xml", types)
        archive.writestr("word/document.xml", xml)
    return buffer.getvalue()


def table_document(data_rows, *, masked=False, columns=("Платежная система", "Сумма штрафа, руб."), merges=None):
    merges = merges or {}

    def row(number, values, variable_cells=False):
        highlight = '<w:rPr><w:highlight w:val="yellow"/></w:rPr>'
        cells = []
        for column, value in enumerate(values, 1):
            merge = merges.get((number, column))
            properties = "" if merge is None else f'<w:tcPr><w:vMerge w:val="{merge}"/></w:tcPr>'
            mark = highlight if variable_cells and column > 1 else ""
            cells.append(f"<w:tc>{properties}<w:p><w:r>{mark}<w:t>{value}</w:t></w:r></w:p></w:tc>")
        return "<w:tr>" + "".join(cells) + "</w:tr>"

    body = row(1, columns) + "".join(row(number, values, masked) for number, values in enumerate(data_rows, 2))
    return document("Банк", yellow=True, table=f"<w:tbl>{body}</w:tbl>")


def wire(attachment):
    message = EmailMessage(policy=policy.SMTP)
    message["From"] = "origin@example.net"
    message["To"] = "fines@example.net"
    message["Subject"] = "Уведомление"
    message["Date"] = "Mon, 30 Nov 2026 12:00:00 +0300"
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

    def test_smtp_tls_error_names_step_and_keeps_pending_notification(self):
        server = FakeImap({})
        error = ssl.SSLError("synthetic server response")
        error.reason = "WRONG_VERSION_NUMBER"
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)
            config = Settings(
                ImapSettings("imap.example.test", 993, "fines@example.test", "test", "INBOX"),
                SmtpSettings("smtp.example.test", 25, "ssl", "", "", "bot@example.test", "team@example.test"),
                path / "fines.sqlite3", path / "templates.json", 60, 10, 1_000_000,
            )
            with (state.open_db(config.database) as db,
                  patch.object(mail.imaplib, "IMAP4_SSL", return_value=server),
                  patch.object(mail.smtplib, "SMTP_SSL", side_effect=error),
                  self.assertLogs("fines.mail", level="WARNING") as logs):
                state.record(db, "test", 1, 2, "review", b"notice", config.smtp.sender, config.smtp.recipient)
                self.assertFalse(mail.cycle(db, config, self.references))
                status = db.execute("SELECT attempts, outgoing IS NOT NULL FROM mail").fetchone()
                self.assertEqual(tuple(status), (1, 1))
            message = "\n".join(logs.output)
            self.assertIn("Подключение с TLS (ssl)", message)
            self.assertIn("ответ сервера не соответствует TLS", message)
            self.assertNotIn("synthetic server response", message)

    def test_smtp_adds_ca_file_to_verified_starttls_context(self):
        config_path = Path("settings") / "config.toml"
        config = settings.from_mapping(config_path, {
            "imap": {"host": "imap.example.test", "username": "fines@example.test", "folder": "INBOX"},
            "smtp": {
                "host": "smtp.example.test", "port": 25, "tls": "starttls", "ca_file": "corporate.pem",
                "sender": "bot@example.test", "recipient": "team@example.test",
            },
        }, {"FINES_IMAP_PASSWORD": "test"})
        context = ssl.create_default_context()
        client = Mock()
        certificate_error = ssl.SSLCertVerificationError("certificate rejected")
        certificate_error.verify_code = 62
        certificate_error.verify_message = "Hostname mismatch"
        client.starttls.side_effect = certificate_error
        with (patch.object(mail.ssl, "create_default_context", return_value=context),
              patch.object(context, "load_verify_locations") as load_ca,
              patch.object(mail.smtplib, "SMTP", return_value=client)):
            with self.assertRaisesRegex(mail.SmtpFailure, "62.*Hostname mismatch"):
                mail.submit(config.smtp, 10, b"notice", config.smtp.sender, config.smtp.recipient)
            load_ca.assert_called_once_with(cafile=config_path.parent / "corporate.pem")
        self.assertTrue(context.check_hostname)
        self.assertEqual(context.verify_mode, ssl.CERT_REQUIRED)
        client.starttls.assert_called_once_with(context=context)
        client.sendmail.assert_not_called()

    def test_imap_error_journal_identifies_step_without_echoing_secrets(self):
        server = FakeImap({})
        password = "do-not-log-this-password"
        cases = (
            (patch.object(mail.imaplib, "IMAP4_SSL", side_effect=ssl.SSLError("wrong version")),
             "Подключение: сбой TLS"),
            (patch.object(server, "login", side_effect=mail.imaplib.IMAP4.error(f"[AUTHENTICATIONFAILED] {password}")),
             "Вход в ящик (LOGIN): сервер отклонил вход"),
            (patch.object(server, "select", return_value=("NO", [b"[NONEXISTENT] missing"])),
             "Открытие папки (SELECT): папка не найдена"),
            (patch.object(server, "uid", return_value=("BAD", [b"unexpected command response"])),
             "Поиск новых писем (SEARCH): сервер отклонил команду"),
        )
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)
            config = Settings(
                ImapSettings("imap.example.test", 993, "fines@example.test", password, "Штрафы"),
                SmtpSettings("smtp.example.test", 465, "ssl", "", "", "bot@example.test", "team@example.test"),
                path / "fines.sqlite3", path / "templates.json", 60, 10, 1_000_000,
            )
            with state.open_db(config.database) as db, patch.object(mail.imaplib, "IMAP4_SSL", return_value=server):
                for scenario, message in cases:
                    with self.subTest(message=message), scenario, self.assertLogs("fines.mail", level="ERROR") as logs:
                        self.assertFalse(mail.cycle(db, config, self.references))
                    logged = "\n".join(logs.output)
                    self.assertIn(message, logged)
                    self.assertNotIn(password, logged)

    def test_imap_starttls_requires_a_verified_connection_before_login(self):
        server = FakeImap({})
        phases = []
        data = {
            "imap": {"host": "imap.example.test", "username": "fines@example.test", "folder": "INBOX"},
            "smtp": {"host": "smtp.example.test", "sender": "bot@example.test", "recipient": "team@example.test"},
        }

        def upgrade(*, ssl_context):
            phases.append("starttls")
            self.assertTrue(ssl_context.check_hostname)
            self.assertEqual(ssl_context.verify_mode, ssl.CERT_REQUIRED)
            return "OK", [b"TLS established"]

        def login(username, password):
            phases.append("login")
            return "OK", []

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "config.toml"
            passwords = {"FINES_IMAP_PASSWORD": "example-password"}
            old_config = settings.from_mapping(path, data, passwords)
            self.assertEqual((old_config.imap.tls, old_config.imap.port), ("ssl", 993))
            data["imap"]["tls"] = "starttls"
            config = settings.from_mapping(path, data, passwords)
            self.assertEqual((config.imap.tls, config.imap.port), ("starttls", 143))
            with (state.open_db(config.database) as db,
                  patch.object(mail.imaplib, "IMAP4", return_value=server) as dial,
                  patch.object(server, "starttls", create=True, side_effect=upgrade) as starttls,
                  patch.object(server, "login", side_effect=login) as sign_in):
                self.assertTrue(mail.cycle(db, config, self.references))
                self.assertEqual(phases, ["starttls", "login"])
                dial.assert_called_once_with("imap.example.test", 143, timeout=config.timeout_seconds)
                sign_in.reset_mock()
                starttls.side_effect = None
                starttls.return_value = ("NO", [b"TLS unavailable"])
                with self.assertLogs("fines.mail", level="ERROR") as logs:
                    self.assertFalse(mail.cycle(db, config, self.references))
                self.assertIn("Включение TLS (STARTTLS)", "\n".join(logs.output))
                sign_in.assert_not_called()

    def test_compare_according_to_reference(self):
        good = check_document(document("Другое наименование"), self.references)
        self.assertTrue(good.ok)
        changed = check_document(document("Банк", "исправленная часть", yellow=True), self.references)
        self.assertFalse(changed.ok)
        self.assertIn("исправленная часть", changed.reason)
        self.assertFalse(check_document(document(""), self.references).ok)
        self.assertFalse(check_document(b"not a Word file", self.references).ok)

    def test_payment_tables_allow_one_or_two_valid_data_rows(self):
        cases = (
            (("Платежная система", "Сумма штрафа, руб."), ("Мир", "1000"), ("Мир", "2500")),
            (("Платежная система", "Расчетный период", "Сумма МБВ, руб."),
             ("Мир", "Январь", "1000"), ("Мир", "Февраль", "2500")),
        )
        for columns, first, second in cases:
            for reference_rows in ((first,), (first, second)):
                with self.subTest(columns=columns, count=len(reference_rows)):
                    reference = read_docx(table_document(reference_rows, masked=True, columns=columns), masks=True)
                    templates = {"mir-mcc": reference}
                    for acceptable in ((first,), (first, second)):
                        self.assertTrue(check_document(table_document(acceptable, columns=columns), templates).ok)
                    for invalid in ((), (first, second, second), (first, ("Другая", *second[1:]))):
                        self.assertFalse(check_document(table_document(invalid, columns=columns), templates).ok)

    def test_other_tables_keep_their_row_count(self):
        columns = ("Поле", "Значение")
        rows = (("Реквизит", "А"),)
        reference = read_docx(table_document(rows, masked=True, columns=columns), masks=True)
        candidate = table_document(rows + (("Реквизит", "Б"),), columns=columns)
        self.assertFalse(check_document(candidate, {"opkc-mcc": reference}).ok)

    def test_isolated_word_merge_starts_are_equivalent_to_unmerged_cells(self):
        rows = (("Мир", "1000"), ("Мир", "1500"))
        reference = read_docx(table_document(rows[:1], masked=True), masks=True)
        marker = {(3, 1): "restart"}
        actual = table_document(rows, merges=marker)
        self.assertTrue(check_document(actual, {"opkc-mcc": reference}).ok)

        marked_reference = read_docx(table_document(rows, masked=True, merges=marker), masks=True)
        self.assertTrue(check_document(table_document(rows[:1]), {"opkc-mcc": marked_reference}).ok)

    def test_real_word_merge_remains_part_of_the_table_structure(self):
        rows = (("Мир", "1000"), ("", "1500"))
        real_merge = {(2, 1): "restart", (3, 1): "continue"}
        reference = read_docx(table_document(rows, masked=True), masks=True)
        actual = table_document(rows, merges=real_merge)
        self.assertFalse(check_document(actual, {"opkc-mcc": reference}).ok)

        merged_reference = read_docx(table_document(rows, masked=True, merges=real_merge), masks=True)
        actual_with_isolated_marker = table_document(rows, merges={**real_merge, (2, 2): "restart"})
        self.assertTrue(check_document(actual_with_isolated_marker, {"opkc-mcc": merged_reference}).ok)

    def test_check_uses_the_chosen_docx(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Документ Word.docx"
            path.write_bytes(document("Новое название"))
            with (patch.object(cli, "choose_file", return_value=path) as chooser,
                  patch.object(cli, "load_references", return_value=self.references),
                  redirect_stdout(StringIO()) as output):
                self.assertEqual(cli.main(["check"]), 0)
            self.assertEqual(chooser.call_args.kwargs["filetype"], ("Документы Word", "*.docx"))
            self.assertIn("СООТВЕТСТВУЕТ", output.getvalue())

    def test_check_cancel_does_not_load_references(self):
        with (patch.object(cli, "choose_file", return_value=None),
              patch.object(cli, "load_references", side_effect=AssertionError("Unexpected reference read")),
              redirect_stdout(StringIO()) as output):
            self.assertEqual(cli.main(["check"]), 0)
        self.assertIn("Выбор документа отменён", output.getvalue())

    def test_check_mail_uses_chosen_eml_and_previews_both_outcomes(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Входящее письмо.eml"
            path.write_bytes(wire(document("Новое название")))
            with (patch.object(cli, "choose_file", return_value=path) as chooser,
                  patch.object(cli, "load_references", return_value=self.references),
                  patch.object(cli, "cycle", side_effect=AssertionError("Unexpected mail access")),
                  redirect_stdout(StringIO()) as successful):
                self.assertEqual(cli.main(["check-mail"]), 0)
            self.assertEqual(chooser.call_args.kwargs["filetype"], ("Письма EML", "*.eml"))
            for snippet in ("[ПРОВЕРЕНО] Уведомление", "origin@example.net", "30 Nov 2026", "test.docx"):
                self.assertIn(snippet, successful.getvalue())

            path.write_bytes(wire(document("Новое название", "исправленная часть")))
            with (patch.object(cli, "choose_file", side_effect=AssertionError("Unexpected dialog")),
                  patch.object(cli, "load_references", return_value=self.references),
                  redirect_stdout(StringIO()) as review):
                self.assertEqual(cli.main(["check-mail", str(path)]), 1)
            self.assertIn("[ПРОВЕРИТЬ] Уведомление", review.getvalue())
            self.assertIn("исправленная часть", review.getvalue())

    def test_check_mail_cancel_does_not_load_references(self):
        with (patch.object(cli, "choose_file", return_value=None),
              patch.object(cli, "load_references", side_effect=AssertionError("Unexpected reference read")),
              redirect_stdout(StringIO()) as output):
            self.assertEqual(cli.main(["check-mail"]), 0)
        self.assertIn("Выбор письма отменён", output.getvalue())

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
