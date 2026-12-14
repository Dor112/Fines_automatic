"""Runtime configuration. Mail credentials come from environment variables."""

from dataclasses import dataclass
from email.errors import HeaderParseError
from email.headerregistry import Address
from pathlib import Path
import os
import re
import sys
import tomllib

DEFAULT_MAX_MAIL_BYTES = 15 * 1024 * 1024
IMAP_PORTS = {"ssl": 993, "starttls": 143}
SMTP_PORTS = {"ssl": 465, "starttls": 587}


@dataclass(frozen=True)
class ImapSettings:
    host: str
    port: int
    username: str
    password: str
    folder: str
    tls: str = "ssl"

    def __post_init__(self):
        parts = re.split(r"[/\\.]", self.folder)
        if (parts[-1].casefold() != "штрафы" or not all(parts)
                or any(c in "*%" or ord(c) < 32 for c in self.folder)):
            raise ValueError(
                "Разрешена только папка «Штрафы». Для вложенной папки укажите полный путь, "
                "например INBOX/Штрафы. Опрос всей папки INBOX запрещён."
            )


@dataclass(frozen=True)
class SmtpSettings:
    host: str
    port: int
    tls: str
    username: str
    password: str
    sender: str
    recipient: str
    ca_file: Path | None = None


@dataclass(frozen=True)
class Settings:
    imap: ImapSettings
    smtp: SmtpSettings
    database: Path
    templates: Path
    poll_seconds: int
    timeout_seconds: int
    max_mail_bytes: int


def section(data, name):
    value = data.get(name, {})
    if not isinstance(value, dict):
        raise ValueError(f"[{name}] должен быть разделом TOML.")
    return value


def word(data, key, default=""):
    value = data.get(key, default)
    if not isinstance(value, str) or not value.strip() or any(ord(c) < 32 for c in value):
        raise ValueError(f"Укажите корректное значение параметра {key}.")
    return value.strip()


def number(data, key, default, low, high):
    value = data.get(key, default)
    if type(value) is not int or not low <= value <= high:
        raise ValueError(f"Параметр {key} должен быть целым числом от {low} до {high}.")
    return value


def port(data, default):
    return number(data, "port", default, 1, 65535)


def secret(data, variable, default, environ, required):
    name = word(data, variable, default)
    if not re.fullmatch(r"[A-Za-z_][A-Za-z_0-9]*", name):
        raise ValueError(f"{variable} должен содержать имя переменной окружения.")
    if required and not environ.get(name):
        raise ValueError(f"Установите переменную окружения {name}.")
    return environ.get(name, "")


def address(data, key):
    text = word(data, key)
    try:
        result = Address(addr_spec=text)
        if not result.username or not result.domain or not text.isascii():
            raise ValueError
    except (ValueError, IndexError, HeaderParseError) as exc:
        raise ValueError(f"Укажите один почтовый адрес в параметре {key}.") from exc
    return result.addr_spec


def template_path(config_path, service):
    name = word(service, "templates", "templates.json")
    external = config_path.parent / name
    if getattr(sys, "frozen", False) and name == "templates.json" and not external.exists():
        return Path(__file__).resolve().parent.parent / "templates.json"
    return external


def load(path):
    with path.open("rb") as file:
        data = tomllib.load(file)
    return from_mapping(path, data, os.environ)


def from_mapping(path, data, environ, *, require_passwords=True):
    imap = section(data, "imap")
    smtp = section(data, "smtp")
    service = section(data, "service")
    imap_tls = word(imap, "tls", "ssl")
    smtp_tls = word(smtp, "tls", "ssl")
    if imap_tls not in IMAP_PORTS:
        raise ValueError("Параметр IMAP tls принимает ssl или starttls.")
    if smtp_tls not in SMTP_PORTS:
        raise ValueError("Параметр SMTP tls принимает ssl или starttls.")
    smtp_user = smtp.get("username", "")
    if smtp_user != "":
        smtp_user = word(smtp, "username")
    smtp_ca_file = smtp.get("ca_file", "")
    if smtp_ca_file != "":
        smtp_ca_file = path.parent / word(smtp, "ca_file")
    return Settings(
        ImapSettings(
            word(imap, "host"), port(imap, IMAP_PORTS[imap_tls]), word(imap, "username"),
            secret(imap, "password_env", "FINES_IMAP_PASSWORD", environ, require_passwords),
            word(imap, "folder"), imap_tls,
        ),
        SmtpSettings(
            word(smtp, "host"), port(smtp, SMTP_PORTS[smtp_tls]), smtp_tls, smtp_user,
            secret(smtp, "password_env", "FINES_SMTP_PASSWORD", environ, require_passwords) if smtp_user else "",
            address(smtp, "sender"), address(smtp, "recipient"),
            smtp_ca_file or None,
        ),
        path.parent / word(service, "database", "state/fines.sqlite3"),
        template_path(path, service),
        number(service, "poll_seconds", 60, 1, 86400),
        number(service, "timeout_seconds", 30, 1, 300),
        number(service, "max_mail_bytes", DEFAULT_MAX_MAIL_BYTES, 1024, 50 * 1024 * 1024),
    )
