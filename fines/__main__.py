"""Run a local DOCX check or poll the configured mail folder."""

import argparse
import logging
from pathlib import Path
import sqlite3
import sys
import time

from . import settings, state
from .checker import KINDS, check_document, compile_references, load_references
from .docx import MAX_DOCX
from .mail import cycle

PROJECT = Path(__file__).resolve().parent.parent
LOG = logging.getLogger("fines")


def main(argv=None):
    parser = argparse.ArgumentParser(description="Сверка писем со штрафами по трём шаблонам.")
    commands = parser.add_subparsers(dest="command", required=True)

    check = commands.add_parser("check", help="Проверить DOCX локально.")
    check.add_argument("document", type=Path)
    check.add_argument("--templates", type=Path, default=PROJECT / "templates.json")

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
            templates = load_references(args.templates)
            with args.document.open("rb") as file:
                result = check_document(file.read(MAX_DOCX + 1), templates)
            print("СООТВЕТСТВУЕТ" if result.ok else "ТРЕБУЕТ ПРОВЕРКИ")
            if result.kind:
                print(result.kind)
            print(result.reason)
            return 0 if result.ok else 1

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
