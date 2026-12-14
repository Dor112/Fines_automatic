"""Read Outlook MSG properties and direct DOCX attachments without opening Outlook."""

from email import policy
from email.parser import HeaderParser
from io import BytesIO
from struct import error as StructError

from .mail import DOCX_TYPE, MailInspection, check_attachment


def property_text(msg, tag, folder=()):
    for suffix, encoding in (("001F", "utf-16-le"), ("001E", "cp1251")):
        path = [*folder, "__substg1.0_" + tag + suffix]
        if msg.exists(path):
            return msg.openstream(path).read().decode(encoding).rstrip("\0")
    return ""


def read_message(msg, templates):
    headers = HeaderParser(policy=policy.default).parsestr(property_text(msg, "007D"))
    subject = property_text(msg, "0037") or str(headers.get("Subject", ""))
    subject = " ".join(subject.split())[:200] or "Письмо без темы"
    sender = str(headers.get("From", "")) or property_text(msg, "5D01") or property_text(msg, "0C1A")
    date = str(headers.get("Date", ""))
    attachments = []
    for folder in msg.listdir(storages=True, streams=False):
        if len(folder) != 1 or not folder[0].startswith("__attach_version1.0_"):
            continue
        name = property_text(msg, "3707", folder) or property_text(msg, "3704", folder)
        if name.casefold().endswith(".docx") or property_text(msg, "370E", folder).casefold() == DOCX_TYPE:
            attachments.append((name or "Без имени", [*folder, "__substg1.0_37010102"]))
    names = tuple(name for name, _ in attachments)
    data = None
    if len(attachments) == 1:
        data_path = attachments[0][1]
        if msg.exists(data_path):
            data = msg.openstream(data_path).read()
    result = check_attachment(subject, names, data, templates)
    return MailInspection(subject, sender, date, names, result)


def inspect_msg(raw, templates):
    try:
        import olefile
    except ImportError:
        raise ValueError("Для чтения MSG установите olefile из requirements.txt.") from None
    try:
        with olefile.OleFileIO(BytesIO(raw)) as msg:
            return read_message(msg, templates)
    except (OSError, ValueError, IndexError, KeyError, TypeError, StructError, RecursionError) as exc:
        raise ValueError("Не удалось прочитать письмо MSG. Проверьте формат файла.") from exc
