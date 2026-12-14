from pathlib import Path
import shutil
import subprocess
import sys
import tarfile
import tempfile
import tomllib
import unittest
from unittest.mock import Mock, patch

import build_server
from fines import mail, server
from server import install
if __package__:
    from .test_application import FakeImap, fine, wire
else:
    from test_application import FakeImap, fine, wire


class ServerTests(unittest.TestCase):
    def setUp(self):
        folder = tempfile.TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.home = Path(folder.name)
        self.config = self.home / "config.toml"
        source = (install.HERE / "config.example.toml").read_text(encoding="utf-8")
        source = (source.replace('username = ""', 'username = "example"', 1)
                  .replace('sender = ""', 'sender = "sender@example.com"')
                  .replace('recipient = ""', 'recipient = "test@example.com"')
                  .replace("/opt/fines-automation/", "").replace("/var/lib/fines-automation/", ""))
        self.config.write_text(source, encoding="utf-8")
        (self.home / "imap.password").write_text(" test$#' \" \n", encoding="utf-8")
        shutil.copyfile(build_server.ROOT / "templates.json", self.home / "templates.json")
        self.args = ["--config", str(self.config)]

    def test_probe_is_read_only_and_never_sends(self):
        imap = Mock()
        imap.login.return_value = imap.select.return_value = ("OK", [])
        imap.response.return_value = ("UIDVALIDITY", [b"1"])
        smtp = Mock()
        smtp.ehlo.return_value = (250, b"ok")
        with (patch.object(mail.imaplib, "IMAP4_SSL", return_value=imap),
              patch.object(mail.smtplib, "SMTP", return_value=smtp),
              self.assertLogs("fines.server", level="INFO") as logs):
            self.assertEqual(server.main(self.args + ["--probe"]), 0)
        self.assertNotIn("test$#", "".join(logs.output))
        imap.login.assert_called_once_with('"example"', " test$#' \" ")
        imap.select.assert_called_once_with(mail.mailbox_name("Штрафы"), readonly=True)
        imap.uid.assert_not_called()
        imap.logout.assert_called_once()
        smtp.starttls.assert_called_once()
        smtp.login.assert_not_called()
        smtp.sendmail.assert_not_called()
        smtp.close.assert_called_once()
        self.assertFalse((self.home / "fines.sqlite3").exists())

    def test_probe_rejects_inbox_and_missing_credentials(self):
        with (patch.object(mail.imaplib, "IMAP4_SSL") as connect,
              self.assertLogs("fines.server", level="ERROR")):
            self.config.write_text(self.config.read_text(encoding="utf-8").replace("Штрафы", "INBOX"),
                                   encoding="utf-8")
            self.assertEqual(server.main(self.args + ["--probe"]), 1)
            (self.home / "imap.password").unlink()
            self.assertEqual(server.main(self.args + ["--check"]), 1)
            connect.assert_not_called()

    def test_smtp_cert_and_host_applied_only_on_successful_probe(self):
        pem = self.home / "trusted.pem"
        pem.write_bytes(b"-----BEGIN CERTIFICATE-----\nexample\n-----END CERTIFICATE-----")
        original = self.config.read_bytes()
        def write(path, content, mode, gid):
            self.assertEqual(mode, 0o640)
            path.write_bytes(content)

        def probe(mode, option, config):
            self.assertEqual((mode, option), ("--probe", "--config"))
            self.assertEqual(self.config.read_bytes(), original)
            trial = server.load_config(Path(config))
            self.assertEqual(trial.smtp.ca_file.read_bytes(), pem.read_bytes())
            self.assertEqual(trial.smtp.host, "relay.example.org")
            self.assertEqual(trial.smtp.tls, "starttls")

        with (patch.object(install, "CONFIG", self.home), patch.object(install, "write_file", write),
              patch.object(install.ssl, "create_default_context"), patch("builtins.print"),
              patch.object(install, "check", side_effect=ValueError("failed")) as check):
            with self.assertRaisesRegex(ValueError, "failed"):
                install.configure_smtp_ca(pem)
            self.assertEqual(self.config.read_bytes(), original)
            self.assertEqual(list(self.home.glob("smtp-*.pem")), [])
            check.side_effect = probe
            install.configure_smtp_ca(pem, "relay.example.org")
        active = server.load_config(self.config)
        self.assertEqual(active.smtp.host, "relay.example.org")
        self.assertEqual(active.smtp.ca_file.read_bytes(), pem.read_bytes())
        self.assertEqual(active.imap.folder, "Штрафы")
        self.assertFalse((self.home / "fines.sqlite3").exists())

    def test_smtp_cert_rejects_private_key_or_bad_pem_before_probe(self):
        pem = self.home / "bad.pem"
        with patch.object(install, "CONFIG", self.home), patch.object(install, "check") as check:
            for data in (b"-----BEGIN CERTIFICATE-----\n-----BEGIN RSA PRIVATE KEY-----",
                         b"-----BEGIN CERTIFICATE-----\ninvalid\n-----END CERTIFICATE-----"):
                pem.write_bytes(data)
                with self.assertRaises((ValueError, OSError)):
                    install.configure_smtp_ca(pem)
            check.assert_not_called()

    def test_separate_runs_skip_archive_and_batch_new_mail(self):
        imap = FakeImap({1: b"archive"})
        with (patch.object(mail.imaplib, "IMAP4_SSL", return_value=imap),
              patch.object(mail, "submit") as send, self.assertLogs("fines", level="INFO")):
            self.assertEqual(server.main(self.args + ["--once"]), 0)
            self.assertEqual(imap.fetched, [])
            send.assert_not_called()
            imap.messages.update({2: wire(fine("Test")), 3: wire(b"not a docx")})
            self.assertEqual(server.main(self.args + ["--once"]), 0)
            self.assertEqual(server.main(self.args + ["--once"]), 0)
            self.assertEqual(imap.fetched, [2, 3])
            send.assert_called_once()
            summary = mail.BytesParser(policy=mail.policy.default).parsebytes(send.call_args.args[2])
            self.assertIn("проверено 2", str(summary["Subject"]))

    def test_installer_schedules_and_validation(self):
        for value, time in ((None, "*:00:00"), ("09:30", "09:30:00")):
            units = install.unit_files(install.calendar(value), "/usr/bin/python3")
            service = units["fines-automation.service"]
            self.assertIn("Type=oneshot", service)
            self.assertIn("User=fines-automation", service)
            self.assertIn("-m fines.server --once", service)
            self.assertIn("OnCalendar=*-*-* " + time + " Europe/Moscow", units["fines-automation.timer"])
            self.assertIn("Persistent=true", units["fines-automation.timer"])
        for bad in ("", "24:60", "7:30", "12:00\nUnit=other", "20:61"):
            with self.assertRaises(ValueError):
                install.calendar(bad)

    def test_installer_does_not_overwrite_existing_credentials(self):
        with (patch.object(install, "CONFIG", self.home), patch("builtins.input") as prompt,
              patch.object(install, "write_file") as write, patch("builtins.print")):
            install.configure(1000)
            write.assert_not_called()
            prompt.assert_not_called()

    def test_installation_with_simulated_linux_commands(self):
        app = self.home / "opt"
        conf = self.home / "etc"
        units = self.home / "units"
        written = {}

        def capture(path, data, mode=0o644, gid=0):
            written[path] = (data, mode, gid)

        def command(args, **kw):
            if args[:2] == ["systemctl", "is-active"]:
                return subprocess.CompletedProcess(args, 3, "inactive")
            return subprocess.CompletedProcess(args, 0)

        replies = ["", r"domain\test", "INBOX/Штрафы", "", "bot@example.org", "user@example.org"]
        with (patch.multiple(install, APP=app, CONFIG=conf, UNITS=units, PYTHON="/usr/bin/python3"),
              patch.object(install, "account", return_value=567),
              patch.object(install, "write_file", side_effect=capture),
              patch.object(install.subprocess, "run", side_effect=command) as run,
              patch.object(install.sys.stdin, "isatty", return_value=True),
              patch("builtins.input", side_effect=replies), patch("builtins.print"),
              patch.object(install.getpass, "getpass", return_value="private-example")):
            install.install(install.calendar("18:30"), False)
        self.assertEqual(written[conf / "imap.password"], (b"private-example", 0o640, 567))
        self.assertNotIn(conf / "smtp.password", written)
        config = written[conf / "config.toml"][0].decode()
        self.assertNotIn("private-example", config)
        self.assertEqual(tomllib.loads(config)["imap"]["username"], replies[1])
        self.assertIn(b"18:30:00 Europe/Moscow", written[units / "fines-automation.timer"][0])
        self.assertIn(app / "fines/server.py", written)
        calls = [call.args[0] for call in run.call_args_list]
        self.assertTrue(any("--check" in args for args in calls))
        self.assertFalse(any("--once" in args or "start" in args for args in calls))
        self.assertNotIn("private-example", str(calls))

    def test_archive_runs_without_site_packages_or_desktop(self):
        root = self.home / "src"
        for filename in build_server.FILES:
            dest = root / filename
            dest.parent.mkdir(exist_ok=True, parents=True)
            shutil.copyfile(build_server.ROOT / filename, dest)
        for extra in ("config.toml", "imap.password", "fines.sqlite3", "fines/gui.py", "server/secret"):
            (root / extra).write_text("excluded")
        with tarfile.open(build_server.build(root)) as archive:
            self.assertEqual(archive.getnames(), ["Fines-Server/" + name for name in build_server.FILES])
            for member in archive:
                self.assertTrue(member.isfile())
                dest = self.home / member.name
                dest.parent.mkdir(exist_ok=True, parents=True)
                dest.write_bytes(archive.extractfile(member).read())
        bundle = self.home / "Fines-Server"
        shutil.copyfile(bundle / "templates.json", self.home / "templates.json")
        for args in (["-I", "server/install.py", "--help"],
                     ["-E", "-m", "fines.server", *self.args, "--check"]):
            result = subprocess.run([sys.executable, "-B", "-S", "-X", "utf8", *args],
                                    cwd=bundle, capture_output=True, timeout=20)
            self.assertEqual(result.returncode, 0, result.stderr)
        self.assertFalse((self.home / "fines.sqlite3").exists())
