"""Check a local DOCX or EML file, or poll the configured mail folder."""

import argparse
import logging
from pathlib import Path
import re
import sqlite3
import sys
import time

from . import settings, state
from .checker import KINDS, check_document, compile_references, load_references
from .docx import MAX_DOCX
from .mail import cycle, inspect_message, notification_subject

PROJECT = Path(__file__).resolve().parent.parent
LOG = logging.getLogger("fines")


def choose_file(command, *, title, filetype):
    try:
        from tkinter import Tk, TclError, filedialog
    except ImportError as exc:
        raise ValueError(f"Окно выбора недоступно. Укажите путь к файлу после {command}.") from exc
    try:
        root = Tk()
        try:
            root.withdraw()
            downloads = Path.home() / "Downloads"
            selected = filedialog.askopenfilename(
                parent=root,
                title=title,
                initialdir=str(downloads if downloads.is_dir() else Path.cwd()),
                filetypes=[filetype],
            )
        finally:
            root.destroy()
    except TclError as exc:
        raise ValueError(f"Не удалось открыть окно выбора. Укажите путь к файлу после {command}.") from exc
    return Path(selected) if selected else None


def display_line(value):
    safe = re.sub(r"[\x00-\x1f\x7f-\x9f\ud800-\udfff]", " ", value)
    return " ".join(safe.split())


def check_local_mail(path, template_path):
    if path is None:
        path = choose_file("check-mail", title="Выберите скачанное письмо", filetype=("Письма EML", "*.eml"))
    if path is None:
        print("Выбор письма отменён.")
        return 0
    if path.suffix.casefold() != ".eml":
        raise ValueError("Для ручной проверки выберите письмо в формате EML.")
    limit = settings.DEFAULT_MAX_MAIL_BYTES
    with path.open("rb") as file:
        raw = file.read(limit + 1)
    if len(raw) > limit:
        raise ValueError(f"Файл письма превышает лимит {limit // (1024 * 1024)} МиБ для ручной проверки.")
    inspected = inspect_message(raw, load_references(template_path))
    result = inspected.result
    print(f"Тема письма — {display_line(inspected.subject)}")
    print(f"Отправитель — {display_line(inspected.sender) or 'не указан'}")
    print(f"Дата письма — {display_line(inspected.date) or 'не указана'}")
    filenames = ", ".join(display_line(name) for name in inspected.docx_names)
    print(f"Вложения DOCX — {filenames or 'не найдены'}")
    print(f"Тема уведомления — {display_line(notification_subject(inspected.subject, result))}")
    print(f"Вид штрафа — {result.kind or 'не определён'}")
    print(result.reason)
    return 0 if result.ok else 1


def check_local_document(path, template_path):
    if path is None:
        path = choose_file("check", title="Выберите документ Word", filetype=("Документы Word", "*.docx"))
    if path is None:
        print("Выбор документа отменён.")
        return 0
    templates = load_references(template_path)
    with path.open("rb") as file:
        result = check_document(file.read(MAX_DOCX + 1), templates)
    print("СООТВЕТСТВУЕТ" if result.ok else "ТРЕБУЕТ ПРОВЕРКИ")
    if result.kind:
        print(result.kind)
    print(result.reason)
    return 0 if result.ok else 1


def main(argv=None):
    parser = argparse.ArgumentParser(description="Сверка писем со штрафами по трём шаблонам.")
    commands = parser.add_subparsers(dest="command", required=True)

    check = commands.add_parser("check", help="Проверить DOCX локально.")
    check.add_argument("document", nargs="?", type=Path, help="Путь к DOCX. Без пути откроется окно выбора.")
    check.add_argument("--templates", type=Path, default=PROJECT / "templates.json")

    check_mail = commands.add_parser("check-mail", help="Выбрать и проверить скачанное письмо EML.")
    check_mail.add_argument("email", nargs="?", type=Path, help="Путь к EML. Без пути откроется окно выбора.")
    check_mail.add_argument("--templates", type=Path, default=PROJECT / "templates.json")

    run = commands.add_parser("run", help="Опросить папку IMAP и отправить результаты по SMTP.")
    run.add_argument("--config", type=Path, default=PROJECT / "config.toml")
    run.add_argument("--once", action="store_true", help="Один цикл опроса и отправки.")

    build = commands.add_parser("build-templates", help="Собрать новый JSON из размеченных DOCX.")
    for key, title in KINDS.items():
        build.add_argument("--" + key, required=True, type=Path, help=title)
    build.add_argument("--output", required=True, type=Path)

    args = parser.parse_args(argv)
    try:
        if args.command == "check":
            return check_local_document(args.document, args.templates)

        if args.command == "check-mail":
            return check_local_mail(args.email, args.templates)

        if args.command == "build-templates":
            sources = {key: getattr(args, key.replace("-", "_")) for key in KINDS}
            compile_references(sources, args.output)
            print(f"Эталоны сохранены в {args.output}.")
            return 0

        logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
        config = settings.load(args.config.resolve())
        templates = load_references(config.templates)
        with state.open_db(config.database) as db:
            while True:
                ok = cycle(db, config, templates)
                if args.once:
                    return 0 if ok else 2
                time.sleep(config.poll_seconds)
    except KeyboardInterrupt:
        return 130
    except (OSError, ValueError, sqlite3.Error) as exc:
        print(f"Ошибка: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())
