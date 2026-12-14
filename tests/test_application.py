from contextlib import redirect_stdout
from dataclasses import replace
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from io import BytesIO, StringIO
from pathlib import Path
from types import SimpleNamespace
import smtplib
import ssl
import tempfile
import unittest
from unittest.mock import Mock, patch
from zipfile import ZipFile

from fines import __main__ as cli
from fines import mail, settings, state
from fines.checker import check_document, load_references
from fines.docx import read_docx
from fines.settings import ImapSettings, Settings, SmtpSettings


def document(variable, fixed="фиксированная часть", yellow=False, table="", *, numbering_start=None,
             address="", intro_bank="", role="Кредитная организация"):
    header = ""
    if address:
        marked = '<w:rPr><w:highlight w:val="yellow"/></w:rPr>' if yellow else ""
        header = f"""<w:tbl><w:tr><w:tc><w:p><w:r><w:t>Уведомление</w:t></w:r></w:p></w:tc><w:tc>
        <w:p><w:r>{marked}<w:t>{address}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
        <w:p><w:r><w:t>АО «НСПК» уведомляет </w:t></w:r>
        <w:r>{marked}<w:t>{intro_bank or address}</w:t></w:r>
        <w:r><w:t> (далее – {role}) о следующем.</w:t></w:r></w:p>"""
    xml = f"""<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:body>{header}<w:p>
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
        if numbering_start is not None:
            archive.writestr("word/_rels/document.xml.rels", """<Relationships>
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
                              Target="numbering.xml"/></Relationships>""")
            archive.writestr("word/numbering.xml", f"""<w:numbering
                xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                <w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0">
                <w:start w:val="{numbering_start}"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>
                </w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
                </w:numbering>""")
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


def fine(*args, **kwargs):
    return document(*args, address="АО «Банк Пример»", **kwargs)


def wire(attachment, subject="Уведомление. Перерасчет МПС - Банк Пример"):
    message = EmailMessage(policy=policy.SMTP)
    message["From"] = "origin@example.net"
    message["To"] = "fines@example.net"
    message["Subject"] = subject
    message["Date"] = "Mon, 30 Nov 2026 12:00:00 +0300"
    message.set_content("Во вложении документ.")
    message.add_attachment(attachment, maintype="application", subtype="octet-stream", filename="test.docx")
    return message.as_bytes()


class FakeImap:
    def __init__(self, messages, flags=rb"(\Seen \*)"):
        self.messages = messages
        self.flags = flags
        self.marked = []
        self.selected = []
        self.fetched = []
        self.validity = b"28"
        self.omit_uidnext = False

    def login(self, username, password):
        return "OK", []

    def select(self, folder):
        self.selected.append(folder)
        return "OK", [str(len(self.messages)).encode()]

    def response(self, command):
        next_uid = str(max(self.messages, default=0) + 1).encode()
        data = {"PERMANENTFLAGS": [self.flags], "UIDVALIDITY": [self.validity],
                "UIDNEXT": [None if self.omit_uidnext else next_uid]}
        return command, data[command]

    def uid(self, command, *args):
        if command == "SEARCH":
            if args[2] == "*":
                return "OK", [str(max(self.messages)).encode() if self.messages else b""]
            start = int(args[2].split(":")[0])
            return "OK", [" ".join(str(uid) for uid in self.messages if uid >= start).encode()]
        uid = int(args[0])
        if command == "STORE":
            self.marked.append((uid, *args[1:]))
            return "OK", [None]
        raw = self.messages[uid]
        if args[1] == "(RFC822.SIZE)":
            self.fetched.append(uid)
            return "OK", [f"1 (UID {uid} RFC822.SIZE {len(raw)})".encode()]
        if args[1].startswith("(BODY.PEEK[]<0."):
            return "OK", [(f"1 (UID {uid} BODY[]<0> {{{len(raw)}}}".encode(), raw), b")"]
        raise AssertionError(args)

    def logout(self):
        return "BYE", []


class FieldEditingTests(unittest.TestCase):
    def test_shortcuts_work_in_both_layouts_and_stop_duplicate_paste(self):
        try:
            from fines import gui
        except ImportError as exc:
            if exc.name not in ("tkinter", "_tkinter"):
                raise
            self.skipTest("Tk is unavailable")

        with patch.object(gui.os, "name", "nt"):
            for key, symbol, action in (
                (86, "v", "<<Paste>>"), (86, "Cyrillic_em", "<<Paste>>"), (86, "??", "<<Paste>>"),
                (65, "a", "<<SelectAll>>"), (65, "Cyrillic_ef", "<<SelectAll>>"),
            ):
                with self.subTest(symbol=symbol):
                    event = SimpleNamespace(widget=Mock(), keycode=key, keysym=symbol, state=4)
                    self.assertEqual(gui.field_shortcut(event), "break")
                    event.widget.event_generate.assert_called_once_with(action)

            for key, symbol, state in ((67, "c", 4), (86, "v", 0x20004)):
                event = SimpleNamespace(widget=Mock(), keycode=key, keysym=symbol, state=state)
                self.assertIsNone(gui.field_shortcut(event))
                event.widget.event_generate.assert_not_called()


class ApplicationTests(unittest.TestCase):
    def setUp(self):
        self.references = {"opkc-mcc": read_docx(fine("Образец", yellow=True), masks=True)}

    def mail_config(self, tmp, folder="Штрафы"):
        return Settings(
            ImapSettings("imap.example.net", 993, "fines@example.net", "test", folder),
            SmtpSettings("smtp.example.net", 465, "ssl", "", "", "bot@example.net", "team@example.net"),
            Path(tmp) / "state.sqlite3", Path(tmp) / "templates.json", 60, 10, 1_000_000,
        )

    def test_only_a_fines_folder_is_allowed(self):
        for name in ("INBOX", "Входящие", "", "*", "%/Штрафы", "Штрафы/Архив", "Все штрафы", "Штрафы*"):
            with self.subTest(name=name), self.assertRaisesRegex(ValueError, "Штрафы"):
                self.mail_config(".", name)
        for name in ("штрафы", "INBOX/Штрафы", "INBOX.Штрафы", "Входящие/ШТРАФЫ"):
            self.assertEqual(self.mail_config(".", name).imap.folder, name)

    def test_recheck_includes_archive_and_updates_previous_results_only_once(self):
        good = wire(fine("Банк"))
        bad = wire(fine("Банк", "ошибка"))
        server = FakeImap({2: bad})
        with tempfile.TemporaryDirectory() as tmp:
            config = self.mail_config(tmp, "INBOX/Штрафы")
            with (state.open_db(config.database) as db,
                  patch.object(mail.imaplib, "IMAP4_SSL", return_value=server),
                  patch.object(mail, "submit") as send):
                self.assertTrue(mail.cycle(db, config, self.references))
                server.messages[5] = bad
                self.assertTrue(mail.cycle(db, config, self.references))
                server.messages[6] = send.call_args.args[2]  # An earlier report in the folder
                server.messages[5] = good
                server.messages[9] = good
                self.assertTrue(mail.cycle(db, config, self.references, recheck_all=True))
                self.assertEqual(send.call_count, 2)
                summary = BytesParser(policy=policy.default).parsebytes(send.call_args.args[2])
                self.assertIn("проверено 3, требуют проверки 1", str(summary["Subject"]))
                self.assertIn("Повторная проверка", summary.get_content())
                self.assertNotIn("UID 6", summary.get_content())
                self.assertEqual([(u, op) for u, op, _ in server.marked],
                                 [(5, "+FLAGS.SILENT"), (2, "+FLAGS.SILENT"), (5, "-FLAGS.SILENT")])
                self.assertEqual([tuple(row) for row in db.execute("SELECT uid,status FROM mail ORDER BY uid")],
                                 [(2, "review"), (5, "ok"), (6, "ignored"), (9, "ok")])
                self.assertTrue(mail.cycle(db, config, self.references))
                self.assertEqual(send.call_count, 2)
                server.messages[12] = good
                self.assertTrue(mail.cycle(db, config, self.references))
                self.assertEqual(server.fetched, [5, 2, 5, 6, 9, 12])
                self.assertEqual(server.selected, [mail.mailbox_name(config.imap.folder)] * 5)
                self.assertEqual(send.call_count, 3)

    def test_recheck_first_run_and_smtp_retry_have_distinct_report_ids(self):
        server = FakeImap({4: wire(fine("Банк"))})
        with tempfile.TemporaryDirectory() as tmp:
            config = self.mail_config(tmp)
            with (state.open_db(config.database) as db,
                  patch.object(mail.imaplib, "IMAP4_SSL", return_value=server),
                  patch.object(mail, "submit") as send,
                  patch.object(state.time, "time", return_value=1_700_000_000) as now):
                self.assertTrue(mail.cycle(db, config, self.references, recheck_all=True))
                first = BytesParser(policy=policy.default).parsebytes(send.call_args.args[2])
                send.side_effect = mail.SmtpFailure("test")
                with self.assertLogs("fines.mail", level="WARNING"):
                    self.assertFalse(mail.cycle(db, config, self.references, recheck_all=True))
                pending = send.call_args.args[2]
                second = BytesParser(policy=policy.default).parsebytes(pending)
                self.assertNotEqual(first["Message-ID"], second["Message-ID"])
                self.assertTrue(mail.cycle(db, config, self.references))
                self.assertEqual(send.call_count, 2)
                send.side_effect = None
                now.return_value += 61
                self.assertTrue(mail.cycle(db, config, self.references))
                self.assertEqual(send.call_count, 3)
                self.assertEqual(send.call_args.args[2], pending)
                self.assertEqual(server.fetched, [4, 4])

    def test_recheck_failure_does_not_publish_partial_results_or_rewind_progress(self):
        server = FakeImap({1: wire(fine("Банк")), 7: wire(fine("Банк"))})
        with tempfile.TemporaryDirectory() as tmp:
            config = self.mail_config(tmp)
            with (state.open_db(config.database) as db,
                  patch.object(mail.imaplib, "IMAP4_SSL", return_value=server),
                  patch.object(mail, "submit") as send):
                self.assertTrue(mail.cycle(db, config, self.references))
                with (patch.object(mail, "fetch_body", side_effect=[server.messages[1], mail.ImapFailure("test")]),
                      self.assertLogs("fines.mail", level="ERROR")):
                    self.assertFalse(mail.cycle(db, config, self.references, recheck_all=True))
                self.assertTrue(mail.cycle(db, config, self.references))
                self.assertEqual(db.execute("SELECT COUNT(*) FROM mail").fetchone()[0], 0)
                server.messages.clear()
                self.assertTrue(mail.cycle(db, config, self.references, recheck_all=True))
                self.assertEqual(db.execute("SELECT last_uid FROM folder_progress").fetchone()[0], 7)
                send.assert_not_called()

    def test_gui_passes_full_scan_only_to_first_poll(self):
        try:
            from fines import gui
        except ImportError as exc:
            if exc.name not in ("tkinter", "_tkinter"):
                raise
            self.skipTest("Tk is unavailable")
        window = Mock()
        window.stop_requested.is_set.side_effect = [False, False, True]
        with tempfile.TemporaryDirectory() as tmp:
            config = self.mail_config(tmp)
            with (patch.object(gui, "load_references", return_value=self.references),
                  patch.object(gui, "cycle", side_effect=[False, True]) as cycle):
                gui.Window.run(window, config, once=False, recheck_all=True)
                self.assertEqual([call.kwargs["recheck_all"] for call in cycle.call_args_list], [True, False])

    def test_skip_archive_and_legacy_queue_then_send_one_report(self):
        server = FakeImap(dict.fromkeys(range(1, 451), b"archive"))
        with tempfile.TemporaryDirectory() as tmp:
            config = self.mail_config(tmp, "INBOX/Штрафы")
            with (patch.object(mail.imaplib, "IMAP4_SSL", return_value=server),
                  patch.object(mail, "submit") as send):
                with state.open_db(config.database) as db:
                    key = '["imap.example.net", 993, "fines@example.net", "INBOX/Штрафы"]'
                    with db:
                        db.executemany(
                            """INSERT INTO mail (mailbox, validity, uid, status, needs_mark, outgoing,
                            sender, recipient) VALUES (?, 28, ?, 'review', 1, ?, ?, ?)""",
                            [(key if uid == 1 else "INBOX", uid, b"old", config.smtp.sender,
                              config.smtp.recipient) for uid in range(1, 451)],
                        )
                    self.assertTrue(mail.cycle(db, config, self.references))
                    send.assert_not_called()
                    self.assertEqual(server.fetched, [])
                with state.open_db(config.database) as db:
                    self.assertTrue(mail.cycle(db, config, self.references))
                    send.assert_not_called()
                    self.assertEqual(server.marked, [])
                    server.messages.update(dict.fromkeys(range(451, 461), wire(fine("Банк"))))
                    self.assertTrue(mail.cycle(db, config, self.references))
                    self.assertTrue(mail.cycle(db, config, self.references))
                    send.assert_called_once()
                    summary = BytesParser(policy=policy.default).parsebytes(send.call_args.args[2])
                    self.assertIn("проверено 10, требуют проверки 0", str(summary["Subject"]))
                    self.assertEqual(summary.get_content().count("[ПРОВЕРЕНО]"), 10)
                    self.assertEqual(server.selected, [mail.mailbox_name("INBOX/Штрафы")] * 4)
                    self.assertEqual(server.fetched, list(range(451, 461)))
                    self.assertFalse(server.marked)
                    self.assertEqual(db.execute("SELECT COUNT(outgoing) FROM mail").fetchone()[0], 450)

    def test_new_validity_skips_old_messages_even_without_uidnext(self):
        server = FakeImap({})
        server.omit_uidnext = True
        with tempfile.TemporaryDirectory() as tmp:
            config = self.mail_config(tmp)
            with state.open_db(config.database) as db:
                mail.scan(server, db, config, self.references)
                server.messages[1] = wire(fine("Банк"))
                mail.scan(server, db, config, self.references)
                server.validity = b"29"
                server.messages[2] = b"archive"
                mail.scan(server, db, config, self.references)
                server.messages[3] = wire(fine("Банк"))
                mail.scan(server, db, config, self.references)
                self.assertEqual(server.fetched, [1, 3])

    def test_retry_merges_results_only_for_same_folder_and_recipient(self):
        server = FakeImap({})
        with tempfile.TemporaryDirectory() as tmp:
            config = self.mail_config(tmp)
            with (state.open_db(config.database) as db,
                  patch.object(mail.imaplib, "IMAP4_SSL", return_value=server),
                  patch.object(mail, "submit") as send,
                  patch.object(state.time, "time", return_value=1_700_000_000) as now):
                self.assertTrue(mail.cycle(db, config, self.references))
                server.messages[1] = wire(fine("Банк"))
                send.side_effect = mail.SmtpFailure("test")
                with self.assertLogs("fines.mail", level="WARNING"):
                    self.assertFalse(mail.cycle(db, config, self.references))
                send.side_effect = None
                server.messages[2] = wire(b"broken")
                self.assertTrue(mail.cycle(db, config, self.references))
                now.return_value = 1_700_000_100
                other = replace(config, smtp=replace(config.smtp, recipient="other@example.net"))
                self.assertTrue(mail.cycle(db, other, self.references))
                self.assertTrue(mail.cycle(db, self.mail_config(tmp, "INBOX/Штрафы"), self.references))
                send.assert_called_once()
                with patch.object(server, "select", return_value=("NO", [b"[NONEXISTENT]"])):
                    with self.assertLogs("fines.mail", level="ERROR"):
                        self.assertFalse(mail.cycle(db, config, self.references))
                send.assert_called_once()
                self.assertTrue(mail.cycle(db, config, self.references))
                self.assertEqual(send.call_count, 2)
                summary = BytesParser(policy=policy.default).parsebytes(send.call_args.args[2])
                self.assertIn("проверено 2, требуют проверки 1", str(summary["Subject"]))
                self.assertEqual(db.execute("SELECT COUNT(*) FROM report_items").fetchone()[0], 0)

    def test_interrupted_scan_resumes_before_reporting(self):
        server = FakeImap({})
        with tempfile.TemporaryDirectory() as tmp:
            config = self.mail_config(tmp)
            with (state.open_db(config.database) as db,
                  patch.object(mail.imaplib, "IMAP4_SSL", return_value=server),
                  patch.object(mail, "submit") as send):
                self.assertTrue(mail.cycle(db, config, self.references))
                raw = wire(fine("Банк"))
                server.messages.update({1: raw, 2: raw})
                with (patch.object(mail, "fetch_body", side_effect=[raw, mail.ImapFailure("test")]),
                      self.assertLogs("fines.mail", level="ERROR")):
                    self.assertFalse(mail.cycle(db, config, self.references))
                send.assert_not_called()
                self.assertTrue(mail.cycle(db, config, self.references))
                self.assertEqual(server.fetched, [1, 2, 2])
                send.assert_called_once()
                summary = BytesParser(policy=policy.default).parsebytes(send.call_args.args[2])
                self.assertEqual(summary.get_content().count("[ПРОВЕРЕНО]"), 2)

    def test_smtp_tls_error_names_step_and_keeps_pending_notification(self):
        server = FakeImap({})
        error = ssl.SSLError("synthetic server response")
        error.reason = "WRONG_VERSION_NUMBER"
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)
            config = Settings(
                ImapSettings("imap.example.test", 993, "fines@example.test", "test", "Штрафы"),
                SmtpSettings("smtp.example.test", 25, "ssl", "", "", "bot@example.test", "team@example.test"),
                path / "fines.sqlite3", path / "templates.json", 60, 10, 1_000_000,
            )
            with (state.open_db(config.database) as db,
                  patch.object(mail.imaplib, "IMAP4_SSL", return_value=server),
                  patch.object(mail.smtplib, "SMTP_SSL", side_effect=error),
                  self.assertLogs("fines.mail", level="WARNING") as logs):
                self.assertTrue(mail.cycle(db, config, self.references))
                server.messages[2] = wire(fine("Банк"))
                self.assertFalse(mail.cycle(db, config, self.references))
                status = db.execute("SELECT attempts, (SELECT COUNT(*) FROM report_items) FROM mail").fetchone()
                self.assertEqual(tuple(status), (1, 1))
            message = "\n".join(logs.output)
            self.assertIn("Подключение с TLS (ssl)", message)
            self.assertIn("ответ сервера не соответствует TLS", message)
            self.assertNotIn("synthetic server response", message)

    def test_smtp_adds_ca_file_to_verified_starttls_context(self):
        config_path = Path("settings") / "config.toml"
        config = settings.from_mapping(config_path, {
            "imap": {"host": "imap.example.test", "username": "fines@example.test", "folder": "Штрафы"},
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
                self.assertTrue(mail.cycle(db, config, self.references))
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
            "imap": {"host": "imap.example.test", "username": "fines@example.test", "folder": "Штрафы"},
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
        good = check_document(fine("Другое наименование"), self.references)
        self.assertTrue(good.ok)
        changed = check_document(fine("Банк", "исправленная часть", yellow=True), self.references)
        self.assertFalse(changed.ok)
        self.assertIn("исправленная часть", changed.reason)
        self.assertFalse(check_document(fine(""), self.references).ok)
        self.assertFalse(check_document(b"not a Word file", self.references).ok)

    def test_mail_bank_variants_and_system_are_checked_against_docx(self):
        cases = (
            ("opkc-mcc", "Перерасчет МПС - РНКО ПЛАТЕЖНЫЙ ЦЕНТР (ООО)", "РНКО «Платежный Центр» (ООО)"),
            ("mir-mcc", "Перерасчёт - МИР - Банк Русский Стандарт", "АО «Банк Русский Стандарт»"),
            ("mir-mcc", "ПерерасчетМИР – Банк Хлынов", "АО КБ «Хлынов»"),
            ("opkc-sp", "Перерасчет - МПС — Альфа-Банк", "АО «АЛЬФА-БАНК»"),
        )
        for kind, title, address in cases:
            with self.subTest(title=title):
                role = "Эквайрер" if kind == "mir-mcc" else "Кредитная организация"
                template = document("Шаблон", yellow=True, address="Банк", role=role)
                templates = {kind: read_docx(template, masks=True)}
                data = document("Значение", address=address, role=role)
                subject = "FW: Согласование. Исходящий. " + title + " (ООО «Тест», 123456)"
                result = mail.inspect_message(wire(data, subject), templates).result
                self.assertTrue(result.ok, result.reason)

    def test_subject_differences_are_independent_and_do_not_hide_template_errors(self):
        data = fine("Значение")
        self.assertTrue(check_document(data, self.references).ok)
        for subject, expected, absent in (
            ("МИР - Банк Пример", "Платёжная система не совпадает", "Банк не совпадает"),
            ("МПС - Банк Пример Плюс (Банк Пример, 123)", "Банк не совпадает", "Платёжная система"),
            ("МПС - Банк (Пример, 123)", "не удалось определить название банка", "Банк не совпадает"),
            ("Письмо без темы", "не удалось однозначно определить", "Банк не совпадает"),
            ("МИР - МПС - Пример", "не удалось однозначно определить", "Банк не совпадает"),
        ):
            with self.subTest(subject=subject):
                result = mail.inspect_message(wire(data, subject), self.references).result
                self.assertFalse(result.ok)
                self.assertIn(expected, result.reason)
                self.assertNotIn(absent, result.reason)
        data = fine("Значение", fixed="изменение")
        result = mail.inspect_message(wire(data, "МИР - Сбербанк"), self.references).result
        self.assertFalse(result.ok)
        for detail in ("МИР", "МПС", "Сбербанк", "Банк Пример", "изменение"):
            self.assertIn(detail, result.reason)

    def test_bank_in_first_paragraph_must_agree_with_address(self):
        data = fine("Значение", intro_bank="ПАО Другой")
        result = mail.inspect_message(wire(data), self.references).result
        self.assertFalse(result.ok)
        self.assertIn("Банки в DOCX различаются", result.reason)

    def test_outlook_msg_uses_the_same_subject_check(self):
        from fines.msg import read_message
        folder = "__attach_version1.0_#00000000"
        streams = {
            ("__substg1.0_0037001F",): "МПС - Банк Другой".encode("utf-16-le"),
            (folder, "__substg1.0_3707001F"): "test.docx".encode("utf-16-le"),
            (folder, "__substg1.0_37010102"): fine("Значение"),
        }
        msg = Mock()
        msg.listdir.return_value = [[folder]]
        msg.exists.side_effect = lambda path: tuple(path) in streams
        msg.openstream.side_effect = lambda path: BytesIO(streams[tuple(path)])
        inspection = read_message(msg, self.references)
        self.assertEqual(inspection.docx_names, ("test.docx",))
        self.assertFalse(inspection.result.ok)
        self.assertIn("Банк не совпадает", inspection.result.reason)

    def test_mcc_address_keeps_all_three_values_and_checks_table_structure(self):
        def address(lines, *, masked=False, properties=""):
            mark = '<w:rPr><w:highlight w:val="yellow"/></w:rPr>' if masked else ""
            paragraphs = "".join(f"<w:p><w:r>{mark}<w:t>{line}</w:t></w:r></w:p>" for line in lines)
            table = (f"<w:tbl><w:tr>{properties}<w:tc><w:p/></w:tc>"
                     f"<w:tc>{paragraphs}</w:tc></w:tr></w:tbl>")
            return document("Банк", table=table)

        lines = ("Банк", "Город", "Улица")
        reference = read_docx(address(lines, masked=True), masks=True)
        templates = {"opkc-mcc": reference}
        joined = ("Банк", "Город</w:t><w:br/><w:t>Улица")
        self.assertTrue(check_document(address(lines), templates).ok)
        for properties in ("", "<w:tblPrEx/>"):
            self.assertTrue(check_document(address(joined, properties=properties), templates).ok)
        for invalid in (lines[:2], ("Банк", "Город</w:t><w:br/><w:t> "),
                        ("Банк", " </w:t><w:br/><w:t>Улица"), ("Банк", "А\nБ\nВ")):
            self.assertFalse(check_document(address(invalid), templates).ok)
        self.assertFalse(check_document(address(joined), {"opkc-sp": reference}).ok)
        self.assertFalse(check_document(address(lines, properties="<w:unexpected/>"), templates).ok)

    def test_mcc_decisions_keep_numbering_words_and_punctuation(self):
        templates = load_references(Path(__file__).resolve().parents[1] / "templates.json")
        first, second = [entry.value[0] for entry in templates["opkc-mcc"]
                         if entry.place in ("Основной текст / абзац 6 / фрагмент 1",
                                            "Основной текст / абзац 7 / фрагмент 1")]

        def decisions(one, two, start=None):
            props = '<w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr>' if start is not None else ""
            body = "".join(f"<w:p>{props}<w:r><w:t>{text}</w:t></w:r></w:p>" for text in (one, two))
            return document("Банк", table=body, numbering_start=start)

        reference = read_docx(decisions(first, second), masks=True)
        templates = {"opkc-mcc": reference}
        partial = first.replace("вознаграждений, по ставке", "вознаграждений по ставке")
        revised = partial.replace("ТСП в следующем размере", "ТСП, в следующем размере")
        self.assertNotEqual(first, partial)
        self.assertNotEqual(partial, revised)
        for text in (first, revised):
            self.assertTrue(check_document(decisions(text, second), templates).ok)
            auto = decisions(text[2:], second[3:], start=1)
            self.assertTrue(check_document(auto, templates).ok)
        for invalid in (partial, first.replace("ТСП в следующем", "ТСП, в следующем"),
                        revised.replace("5.5.2", "5.5.3"), revised.rstrip(":")):
            self.assertFalse(check_document(decisions(invalid, second), templates).ok)
        self.assertFalse(check_document(decisions(revised[2:], second[3:], start=2), templates).ok)
        self.assertFalse(check_document(decisions(revised[2:], second[3:]), templates).ok)
        self.assertFalse(check_document(decisions(revised, second), {"opkc-sp": reference}).ok)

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
            path.write_bytes(fine("Новое название"))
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
            path.write_bytes(wire(fine("Новое название")))
            with (patch.object(cli, "choose_file", return_value=path) as chooser,
                  patch.object(cli, "load_references", return_value=self.references),
                  patch.object(cli, "cycle", side_effect=AssertionError("Unexpected mail access")),
                  redirect_stdout(StringIO()) as successful):
                self.assertEqual(cli.main(["check-mail"]), 0)
            self.assertEqual(chooser.call_args.kwargs["filetype"][1], ("*.eml", "*.msg"))
            for snippet in ("[ПРОВЕРЕНО] Уведомление", "origin@example.net", "30 Nov 2026", "test.docx"):
                self.assertIn(snippet, successful.getvalue())

            path.write_bytes(wire(fine("Новое название", "исправленная часть")))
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
        good = wire(fine("Новое название"))
        bad = wire(fine("Другое название", "исправленная часть"))
        smtp = SmtpSettings("smtp.example.net", 465, "ssl", "", "", "bot@example.net", "team@example.net")
        server = FakeImap({})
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
                    self.assertTrue(mail.cycle(db, settings, self.references))
                    server.messages.update({1: good, 2: bad})
                    with self.assertLogs("fines.mail", level="WARNING"):
                        self.assertFalse(mail.cycle(db, settings, self.references))
                    rows = db.execute("SELECT status, attempts FROM mail ORDER BY uid").fetchall()
                    self.assertEqual([tuple(row) for row in rows], [("ok", 1), ("review", 1)])
                with state.open_db(settings.database) as db, patch.object(state.time, "time", return_value=200):
                    self.assertTrue(mail.cycle(db, settings, self.references))
                    server.messages[3] = sent[-1]
                    self.assertTrue(mail.cycle(db, settings, self.references))
                    self.assertEqual(db.execute("SELECT status FROM mail WHERE uid=3").fetchone()[0], "ignored")
                    count = db.execute("SELECT COUNT(*) FROM report_items").fetchone()[0]
                    self.assertEqual(count, 0)

        self.assertEqual(server.marked, [(2, "+FLAGS.SILENT", "(FinesNeedsReview)")])
        self.assertEqual(len(sent), 2)
        self.assertEqual(sent[0], sent[1])
        summary = BytesParser(policy=policy.default).parsebytes(sent[0])
        self.assertIn("проверено 2, требуют проверки 1", str(summary["Subject"]))
        body = summary.get_content()
        self.assertLess(body.index("[ПРОВЕРИТЬ]"), body.index("[ПРОВЕРЕНО]"))
        for expected in ("исправленная часть", "Уведомление", "test.docx", "UID 1", "UID 2",
                         "Соответствуют шаблону — 1"):
            self.assertIn(expected, body)
        self.assertFalse(list(summary.iter_attachments()))

    def test_accept_notice_if_imap_keyword_unsupported(self):
        smtp = SmtpSettings("smtp.example.net", 465, "ssl", "", "", "bot@example.net", "team@example.net")
        server = FakeImap({}, flags=rb"(\Seen)")
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp)
            settings = Settings(
                ImapSettings("imap.example.net", 993, "fines@example.net", "test", "Штрафы"),
                smtp, path / "state.sqlite3", path / "templates.json", 60, 10, 1_000_000,
            )
            with state.open_db(settings.database) as db, self.assertLogs("fines.mail", level="WARNING"):
                mail.scan(server, db, settings, self.references)
                server.messages[1] = wire(b"damaged")
                mail.scan(server, db, settings, self.references)
                status, needs_mark = db.execute("SELECT status, needs_mark FROM mail").fetchone()
                self.assertEqual(db.execute("SELECT COUNT(*) FROM report_items").fetchone()[0], 1)
        self.assertEqual((status, needs_mark), ("review", 1))
        self.assertFalse(server.marked)


if __name__ == "__main__":
    unittest.main()
