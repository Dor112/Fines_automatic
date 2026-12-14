"""Install the Linux oneshot service and timer from the unpacked distribution."""

import argparse
import getpass
from hashlib import sha256
import json
import os
from pathlib import Path
import re
import ssl
import subprocess
import sys
import tempfile

if sys.version_info < (3, 11):
    raise SystemExit("Нужен системный Python 3.11 или новее. Попробуйте python3.11.")

import tomllib

HERE = Path(__file__).resolve().parent
NAME = "fines-automation"
APP = Path("/opt") / NAME
CONFIG = Path("/etc") / NAME
STATE = Path("/var/lib") / NAME
UNITS = Path("/etc/systemd/system")
MODULES = ("__init__", "server", "mail", "state", "settings", "checker", "subject", "docx")
PYTHON = Path(sys.executable).resolve()


def calendar(daily):
    if daily is None:
        return "*-*-* *:00:00 Europe/Moscow"
    if not re.fullmatch(r"(?:[01]\d|2[0-3]):[0-5]\d", daily, re.ASCII):
        raise ValueError("Нужно московское время в формате ЧЧ:ММ, например 09:00.")
    return f"*-*-* {daily}:00 Europe/Moscow"


def unit_files(schedule, python):
    if not re.fullmatch(r"/[A-Za-z0-9_./+-]+", str(python)):
        raise ValueError("Укажите системный Python по абсолютному пути без пробелов.")
    service = (HERE / f"{NAME}.service").read_text(encoding="utf-8")
    timer = (HERE / f"{NAME}.timer").read_text(encoding="utf-8")
    return {
        f"{NAME}.service": service.replace("@PYTHON@", str(python)),
        f"{NAME}.timer": timer.replace("@CALENDAR@", schedule),
    }


def write_file(path, data, mode=0o644, gid=0):
    """Replace one root-owned file atomically, including its final permissions."""
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as out:
        tmp = Path(out.name)
        try:
            out.write(data)
            out.flush()
            os.fchown(out.fileno(), 0, gid)
            os.fchmod(out.fileno(), mode)
            tmp.replace(path)
        finally:
            tmp.unlink(missing_ok=True)


def prompt(label, default=""):
    while True:
        value = input(f"{label}" + (f" [{default}]" if default else "") + ": ").strip() or default
        if value:
            return value


def configure(gid, edit=False):
    path = CONFIG / "config.toml"
    if path.exists() and not edit:
        print("Сохранены существующие настройки и пароли.")
        return
    if not sys.stdin.isatty():
        raise ValueError("Для ввода настроек нужен интерактивный терминал.")
    source = path if path.exists() else HERE / "config.example.toml"
    data = tomllib.loads(source.read_text(encoding="utf-8"))
    imap, smtp = data["imap"], data["smtp"]
    imap["host"] = prompt("Сервер IMAP", imap["host"])
    imap["username"] = prompt("Логин IMAP", imap["username"])
    imap["folder"] = prompt("Полный путь к папке", imap["folder"])
    smtp["host"] = prompt("Сервер SMTP", smtp["host"])
    smtp["sender"] = prompt("Адрес отправителя", smtp["sender"])
    smtp["recipient"] = prompt("Кому отправлять сводку", smtp["recipient"])
    secrets = {}
    for name in ("imap", "smtp"):
        if not data[name]["username"]:
            continue
        target = CONFIG / f"{name}.password"
        hint = " (Enter — оставить прежний)" if target.exists() else ""
        value = getpass.getpass(f"Пароль {name.upper()}{hint}: ")
        if value:
            secrets[target] = value.encode("utf-8")
        elif not target.exists():
            raise ValueError(f"Не введён пароль {name.upper()}.")
    for target, password in secrets.items():
        write_file(target, password, 0o640, gid)
    write_file(path, config_bytes(data), 0o640, gid)


def config_bytes(data):
    lines = []
    for section, fields in data.items():
        lines.append(f"[{section}]")
        for key, value in fields.items():
            lines.append(f"{key} = {json.dumps(value, ensure_ascii=False)}")
        lines.append("")
    return "\n".join(lines).encode("utf-8")


def account():
    import grp
    import pwd

    try:
        user = pwd.getpwnam(NAME)
    except KeyError:
        subprocess.run(["useradd", "--system", "--user-group", "--no-create-home",
                        "--home-dir", str(STATE), "--shell", "/usr/sbin/nologin", NAME], check=True)
        user = pwd.getpwnam(NAME)
    group = grp.getgrnam(NAME)
    if (user.pw_uid == 0 or group.gr_gid == 0 or user.pw_gid != group.gr_gid
            or user.pw_dir != str(STATE) or Path(user.pw_shell).name != "nologin"
            or set(group.gr_mem) - {NAME}):
        raise ValueError(f"Проверьте существующие служебную учётную запись и группу {NAME}.")
    return group.gr_gid


def check(mode, *options):
    try:
        subprocess.run(["runuser", "-u", NAME, "--", str(PYTHON), "-E", "-S", "-B", "-X", "utf8",
                        "-m", "fines.server", mode, *options], cwd=APP, check=True)
    except subprocess.CalledProcessError:
        raise ValueError("Проверка не пройдена. Причина указана выше.") from None


def configure_smtp_ca(source, host=None):
    """Only activate the supplied trust file after the installed service verifies TLS."""
    config = CONFIG / "config.toml"
    original = config.read_bytes()
    data = tomllib.loads(original.decode("utf-8"))
    smtp = data["smtp"]
    if host is not None:
        if not re.fullmatch(r"[A-Za-z0-9][A-Za-z0-9.-]*", host):
            raise ValueError("Укажите имя SMTP из приложения без порта и протокола.")
        smtp["host"] = host
    if smtp.get("tls", "ssl") not in ("ssl", "starttls"):
        raise ValueError("Для проверки сертификата включите TLS в разделе [smtp].")
    if not source.is_file() or source.stat().st_size > 2_000_000:
        raise ValueError("Нужен файл доверенных сертификатов PEM размером до 2 МБ.")
    pem = source.read_bytes()
    if b"PRIVATE KEY" in pem or b"-----BEGIN CERTIFICATE-----" not in pem:
        raise ValueError("Нужны публичные сертификаты PEM без закрытого ключа.")
    ssl.create_default_context(cadata=pem.decode("ascii"))
    gid = CONFIG.stat().st_gid
    dest = CONFIG / f"smtp-{sha256(pem).hexdigest()[:16]}.pem"
    smtp["ca_file"] = dest.name
    candidate = config_bytes(data)
    if tomllib.loads(candidate.decode("utf-8")) != data:
        raise ValueError("Формат настроек не поддерживается. Укажите ca_file вручную.")
    existed = dest.exists()
    if existed and dest.read_bytes() != pem:
        raise ValueError("Файл сертификата с таким именем уже существует.")
    with tempfile.NamedTemporaryFile(dir=CONFIG, suffix=".toml", delete=False) as out:
        trial = Path(out.name)
    try:
        if not existed:
            write_file(dest, pem, 0o640, gid)
        write_file(trial, candidate, 0o640, gid)
        check("--probe", "--config", str(trial))
        if config.read_bytes() != original:
            raise ValueError("Настройки изменились во время проверки. Повторите команду.")
        trial.replace(config)
    finally:
        if trial.exists() and not existed:
            dest.unlink(missing_ok=True)
        trial.unlink(missing_ok=True)
    print(f"Проверка пройдена. Для SMTP сохранён файл {dest}. Расписание не изменено.")


def install(schedule, edit):
    units = unit_files(schedule, PYTHON)
    subprocess.run(["systemd-analyze", "calendar", schedule], check=True)
    for unit in reversed(units):
        status = subprocess.run(["systemctl", "is-active", unit], stdout=subprocess.PIPE, text=True)
        if status.stdout.strip() not in {"inactive", "failed", "unknown"}:
            raise ValueError(f"Активна служба или таймер {unit}. Остановите таймер и дождитесь конца проверки.")
    gid = account()
    for path, owner, group, mode in (
        (APP, "root", "root", "755"), (APP / "fines", "root", "root", "755"),
        (CONFIG, "root", NAME, "750"), (STATE, NAME, NAME, "700"),
    ):
        subprocess.run(["install", "-d", "-o", owner, "-g", group, "-m", mode, str(path)], check=True)
    configure(gid, edit)
    for item in [*(f"fines/{name}.py" for name in MODULES), "templates.json"]:
        write_file(APP / item, (HERE.parent / item).read_bytes())
    check("--check")
    for name, text in units.items():
        write_file(UNITS / name, text.encode("utf-8"))
    subprocess.run(["systemd-analyze", "verify", *(str(UNITS / name) for name in units)], check=True)
    subprocess.run(["systemctl", "daemon-reload"], check=True)
    print("Файлы установлены. Следующий шаг — проверка подключения без отправки писем.")
    print(f"sudo {PYTHON} -I -S server/install.py --probe")
    print(f"sudo systemctl start {NAME}.service && sudo systemctl enable --now {NAME}.timer")


def main():
    parser = argparse.ArgumentParser(description="Установка проверки штрафов для systemd")
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--hourly", action="store_true", help="Каждый час в 00 минут")
    mode.add_argument("--daily", metavar="HH:MM", help="Ежедневно по Москве")
    mode.add_argument("--probe", action="store_true", help="Проверить доступ без отправки")
    mode.add_argument("--smtp-ca", type=Path, metavar="FILE.pem",
                      help="Проверить и подключить доверенный сертификат SMTP от ИТ")
    parser.add_argument("--smtp-host", help="Вместе с --smtp-ca проверить и сохранить имя SMTP из приложения")
    parser.add_argument("--configure", action="store_true", help="Повторно запросить настройки")
    args = parser.parse_args()
    if args.smtp_host is not None and not args.smtp_ca:
        parser.error("Для --smtp-host укажите --smtp-ca.")
    if sys.platform != "linux" or os.geteuid() != 0:
        parser.error("Установщик запускается через sudo на Linux с systemd.")
    if args.probe or args.smtp_ca:
        if args.configure:
            parser.error("Для --configure выберите расписание.")
        if args.smtp_ca:
            configure_smtp_ca(args.smtp_ca, args.smtp_host)
        else:
            check("--probe")
    else:
        install(calendar(args.daily), args.configure)


if __name__ == "__main__":
    try:
        main()
    except (ValueError, KeyError, OSError, subprocess.CalledProcessError) as exc:
        raise SystemExit(f"Ошибка: {exc}") from None
