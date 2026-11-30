"""IMAP ingestion and SMTP notices for both outcomes."""

import base64
from contextlib import suppress
from email import policy
from email.message import EmailMessage
from email.parser import BytesParser
from email.utils import formatdate, parseaddr
from hashlib import sha256
import imaplib
import json
import logging
import re
import smtplib
import ssl

from . import state
from .checker import Result, check_document

LOG = logging.getLogger(__name__)
MARK = "FinesNeedsReview"
LOOP_HEADER = "X-Fines-Automation"
DOCX_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


def imap_quote(value):
    return '"' + value.replace("\\", "\\\\").replace('"', '\\"') + '"'


def mailbox_name(name):
    """Quote an IMAP mailbox and encode non-ASCII spans in modified UTF-7."""
    spans = re.findall(r"[\x20-\x7e]+|[^\x20-\x7e]+", name)
    wire = "".join(
        span.replace("&", "&-") if span.isascii()
        else "&" + base64.b64encode(span.encode("utf-16be")).decode().rstrip("=").replace("/", ",") + "-"
        for span in spans
    )
    return imap_quote(wire)


def check_imap(reply, operation):
    status, data = reply
    if status != "OK":
        raise imaplib.IMAP4.error(operation)
    return data


def numbers(values):
    result = []
    for item in values or ():
        if isinstance(item, bytes):
            result.extend(int(part) for part in item.split())
    return result


def subject_of(message):
    return " ".join(str(message.get("Subject", "")).split())[:200] or "Письмо без темы"


def docx_attachments(message):
    for part in message.iter_parts() if message.is_multipart() else (message,):
        content_type = part.get_content_type()
        if content_type.startswith("multipart/"):
            yield from docx_attachments(part)
        elif content_type == DOCX_TYPE or (part.get_filename() or "").casefold().endswith(".docx"):
            yield part


def inspect_message(raw, sender, templates):
    subject = "Письмо без темы"
    try:
        message = BytesParser(policy=policy.default).parsebytes(raw)
        subject = subject_of(message)
        original_sender = parseaddr(str(message.get("From", "")))[1]
        if (str(message.get(LOOP_HEADER, "")) == "1"
                and original_sender.casefold() == sender.casefold()):
            return subject, None
        if message.defects:
            return subject, Result(False, None, "Не удалось разобрать структуру MIME письма.")
        attachments = list(docx_attachments(message))
        if not attachments:
            return subject, Result(False, None, "В письме нет вложения DOCX.")
        if len(attachments) != 1:
            return subject, Result(False, None, "В письме несколько вложений DOCX.")
        attachment = attachments[0]
        data = attachment.get_payload(decode=True)
        if not data or attachment.defects:
            return subject, Result(False, None, "Вложение DOCX пустое или повреждено при передаче.")
    except (ValueError, TypeError, AttributeError, IndexError, RecursionError):
        return subject, Result(False, None, "Не удалось разобрать структуру MIME письма.")
    return subject, check_document(data, templates)


def notice(settings, mailbox, validity, uid, subject, result, original):
    message = EmailMessage(policy=policy.SMTP)
    message["From"] = settings.sender
    message["To"] = settings.recipient
    message["Subject"] = f"{'[ПРОВЕРЕНО]' if result.ok else '[ПРОВЕРИТЬ]'} {subject}"
    message["Date"] = formatdate(localtime=False)
    identifier = sha256(json.dumps([mailbox, validity, uid]).encode()).hexdigest()[:40]
    message["Message-ID"] = f"<fines-{identifier}@{settings.sender.rsplit('@', 1)[1]}>"
    message[LOOP_HEADER] = "1"
    lines = [
        "Результат проверки — соответствует шаблону." if result.ok
        else "Результат проверки — требуется ручная проверка.",
        f"Вид штрафа — {result.kind or 'не определён'}.",
        "",
        result.reason,
        "",
        f"UID письма — {uid} (UIDVALIDITY {validity}).",
    ]
    if not result.ok and original is None:
        lines.append("Исходное письмо доступно во входящей папке IMAP.")
    message.set_content("\n".join(lines))
    if not result.ok and original is not None:
        message.add_attachment(original, maintype="application", subtype="octet-stream", filename="original.eml")
    return message.as_bytes()


def fetch_size(client, uid):
    data = check_imap(client.uid("FETCH", str(uid), "(RFC822.SIZE)"), "FETCH размера")
    for line in data or ():
        if isinstance(line, bytes):
            match = re.search(rb"\bRFC822\.SIZE\s+(\d+)\b", line, re.I)
            if match:
                return int(match[1])
    return None


def fetch_body(client, uid, limit):
    data = check_imap(client.uid("FETCH", str(uid), f"(BODY.PEEK[]<0.{limit + 1}>)"), "FETCH письма")
    for item in data or ():
        if isinstance(item, tuple) and isinstance(item[1], bytes):
            if re.search(rb"\bBODY\[\](?:<0>)?\s+\{\d+\}", item[0], re.I):
                return item[1]
    return None


def still_present(client, uid):
    data = check_imap(client.uid("SEARCH", None, "UID", str(uid)), "SEARCH письма")
    return uid in numbers(data)


def open_folder(client, folder):
    try:
        check_imap(client.select(folder), "SELECT папки")
    except imaplib.IMAP4.readonly:
        check_imap(client.select(folder, readonly=True), "EXAMINE папки")
        return False
    _, flags = client.response("PERMANENTFLAGS")
    joined = b" ".join(item for item in flags or () if isinstance(item, bytes))
    supported = joined.strip(b"() ").split()
    return b"\\*" in supported or MARK.lower().encode() in [f.lower() for f in supported]


def scan(client, db, settings, templates):
    imap, smtp = settings.imap, settings.smtp
    client.login(imap_quote(imap.username), imap.password)
    can_mark = open_folder(client, mailbox_name(imap.folder))
    _, raw_validity = client.response("UIDVALIDITY")
    generations = numbers(raw_validity)
    if len(generations) != 1 or generations[0] < 1:
        raise imaplib.IMAP4.error("Сервер не указал UIDVALIDITY.")
    validity = generations[0]
    mailbox = json.dumps([imap.host.lower(), imap.port, imap.username, imap.folder], ensure_ascii=False)
    start = state.last_uid(db, mailbox, validity) + 1
    data = check_imap(client.uid("SEARCH", None, "UID", f"{start}:*"), "SEARCH новых писем")
    for uid in sorted({n for n in numbers(data) if n >= start}):
        size = fetch_size(client, uid)
        oversized = size is not None and size > settings.max_mail_bytes
        raw = None if oversized else fetch_body(client, uid, settings.max_mail_bytes)
        if not oversized and raw is None:
            if still_present(client, uid):
                raise imaplib.IMAP4.error("Сервер не вернул тело найденного письма.")
            state.record(db, mailbox, validity, uid, "gone")
            continue
        if oversized or len(raw) > settings.max_mail_bytes:
            subject = "Письмо превышает лимит размера"
            result = Result(False, None, "Лимит размера входящего письма превышен.")
            raw = None
        else:
            subject, result = inspect_message(raw, smtp.sender, templates)
        if result is None:
            state.record(db, mailbox, validity, uid, "ignored")
            continue
        status = "ok" if result.ok else "review"
        outgoing = notice(smtp, mailbox, validity, uid, subject, result, raw)
        state.record(db, mailbox, validity, uid, status, outgoing, smtp.sender, smtp.recipient)
        LOG.info("UID %s: %s, уведомление поставлено в очередь.", uid, status)

    pending = state.marks(db, mailbox, validity)
    if pending and not can_mark:
        LOG.warning("Папка IMAP не поддерживает метку %s. Статусы сохранены в SQLite.", MARK)
    if can_mark:
        for uid in pending:
            check_imap(client.uid("STORE", str(uid), "+FLAGS.SILENT", f"({MARK})"), "STORE метки")
            state.marked(db, mailbox, validity, uid)


def submit(smtp, timeout, payload, sender, recipient):
    context = ssl.create_default_context()
    if smtp.tls == "ssl":
        client = smtplib.SMTP_SSL(smtp.host, smtp.port, timeout=timeout, context=context)
    else:
        client = smtplib.SMTP(smtp.host, smtp.port, timeout=timeout)
    try:
        if smtp.tls == "starttls":
            client.starttls(context=context)
        if smtp.username:
            client.login(smtp.username, smtp.password)
        client.sendmail(sender, [recipient], payload)
    finally:
        with suppress(OSError):
            client.close()


def cycle(db, settings, templates):
    imap = settings.imap
    ok = True
    client = None
    try:
        client = imaplib.IMAP4_SSL(
            imap.host, imap.port, ssl_context=ssl.create_default_context(), timeout=settings.timeout_seconds,
        )
        scan(client, db, settings, templates)
    except (imaplib.IMAP4.error, OSError, UnicodeError, ValueError) as exc:
        LOG.error("Опрос IMAP не завершён (%s).", type(exc).__name__)
        ok = False
    finally:
        if client is not None:
            with suppress(imaplib.IMAP4.error, OSError):
                client.logout()

    def send(payload, sender, recipient):
        return submit(settings.smtp, settings.timeout_seconds, payload, sender, recipient)

    while delivery := state.deliver_next(db, send):
        uid, success, error = delivery
        if success:
            LOG.info("UID %s: SMTP принял уведомление.", uid)
        else:
            LOG.warning("UID %s: SMTP недоступен или отклонил письмо (%s). Повтор запланирован.", uid, error)
            return False
    return ok
