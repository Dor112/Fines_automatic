"""Reports shared by console and desktop file checks."""

import re

from .checker import check_document
from .docx import MAX_DOCX
from .mail import inspect_message, notification_subject
from .settings import DEFAULT_MAX_MAIL_BYTES


def display_line(value):
    safe = re.sub(r"[\x00-\x1f\x7f-\x9f\ud800-\udfff]", " ", value)
    return " ".join(safe.split())


def document_report(path, templates):
    with path.open("rb") as file:
        result = check_document(file.read(MAX_DOCX + 1), templates)
    lines = ["СООТВЕТСТВУЕТ" if result.ok else "ТРЕБУЕТ ПРОВЕРКИ"]
    if result.kind:
        lines.append(result.kind)
    lines.append(result.reason)
    return result.ok, "\n".join(lines)


def mail_report(path, templates):
    if path.suffix.casefold() != ".eml":
        raise ValueError("Для ручной проверки выберите письмо в формате EML.")
    with path.open("rb") as file:
        raw = file.read(DEFAULT_MAX_MAIL_BYTES + 1)
    if len(raw) > DEFAULT_MAX_MAIL_BYTES:
        size = DEFAULT_MAX_MAIL_BYTES // (1024 * 1024)
        raise ValueError(f"Файл письма превышает лимит {size} МиБ для ручной проверки.")
    inspected = inspect_message(raw, templates)
    result = inspected.result
    filenames = ", ".join(display_line(name) for name in inspected.docx_names)
    return result.ok, "\n".join((
        f"Тема письма — {display_line(inspected.subject)}",
        f"Отправитель — {display_line(inspected.sender) or 'не указан'}",
        f"Дата письма — {display_line(inspected.date) or 'не указана'}",
        f"Вложения DOCX — {filenames or 'не найдены'}",
        f"Тема уведомления — {display_line(notification_subject(inspected.subject, result))}",
        f"Вид штрафа — {result.kind or 'не определён'}",
        result.reason,
    ))
