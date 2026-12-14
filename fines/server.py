"""Headless Linux service. No desktop or third-party dependencies."""

import argparse
import logging
import os
from pathlib import Path
import ssl
import sqlite3
import tomllib

from . import mail, settings, state
from .checker import load_references

LOG = logging.getLogger("fines.server")
CONFIG = Path("/etc/fines-automation/config.toml")


def load_config(path):
    with path.open("rb") as stream:
        data = tomllib.load(stream)
    # Keep secrets out of the service environment, arguments and config.toml.
    passwords = {}
    for name in ("imap", "smtp"):
        section = settings.section(data, name)
        if name == "smtp" and not section.get("username"):
            continue
        key = settings.word(section, "password_env", f"FINES_{name.upper()}_PASSWORD")
        secret = path.with_name(f"{name}.password")
        value = secret.read_text(encoding="utf-8").removesuffix("\n")
        if not value or any(c in value for c in "\r\n\x00"):
            raise ValueError(f"Нужен непустой однострочный пароль в {secret}.")
        passwords[key] = value
    return settings.from_mapping(path, data, passwords)


def probe(config):
    """EXAMINE and EHLO only. Never run a mail cycle or open the production database."""
    with mail.imap_session(config) as client:
        mail.imap_login(client, config.imap)
        mail.imap_request(
            "Открытие папки (EXAMINE)", client.select,
            mail.mailbox_name(config.imap.folder), readonly=True,
            fallback="проверьте путь к папке «Штрафы» и права на чтение",
        )
        _, raw = client.response("UIDVALIDITY")
        generations = mail.numbers(raw)
        if len(generations) != 1 or generations[0] < 1:
            raise mail.ImapFailure("Сервер не сообщил UIDVALIDITY папки.")
    LOG.info("IMAP доступен. Папка «%s» открыта для чтения.", config.imap.folder)
    with mail.smtp_session(config.smtp, config.timeout_seconds) as client:
        code, _ = client.ehlo()
        if code != 250:
            raise mail.SmtpFailure(f"SMTP отклонил EHLO, код {code}.")
    LOG.info("SMTP и TLS доступны. Отправка и право пересылки не проверялись.")


def main(argv=None):
    parser = argparse.ArgumentParser(description="Служба проверки штрафов")
    parser.add_argument("--config", type=Path, default=CONFIG)
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--check", action="store_true", help="Проверить настройки и шаблоны без сети")
    mode.add_argument("--probe", action="store_true", help="Проверить IMAP и SMTP без обработки писем")
    mode.add_argument("--once", action="store_true", help="Обработать новые письма один раз")
    args = parser.parse_args(argv)
    logging.basicConfig(level=logging.INFO, format="%(levelname)s %(message)s")
    try:
        config = load_config(args.config.resolve())
        templates = load_references(config.templates)
        if config.smtp.ca_file:
            ssl.create_default_context(cafile=str(config.smtp.ca_file))
        if args.check:
            LOG.info("Настройки и три шаблона проверены. Подключений к почте не было.")
        elif args.probe:
            probe(config)
        else:
            with state.open_db(config.database) as db:
                return 0 if mail.cycle(db, config, templates) else 1
        return 0
    except (mail.ImapFailure, mail.SmtpFailure, OSError, ValueError, sqlite3.Error) as exc:
        LOG.error("%s", exc)
        return 1


if __name__ == "__main__":
    os.umask(0o077)
    raise SystemExit(main())
