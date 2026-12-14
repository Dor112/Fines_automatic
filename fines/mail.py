"""Read new fines from one IMAP folder and send a consolidated SMTP report."""

import base64
from contextlib import contextmanager, suppress
from dataclasses import dataclass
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
import socket
import ssl
from uuid import uuid4

from . import state
from .checker import Result, check_document

LOG = logging.getLogger(__name__)
MARK = "FinesNeedsReview"
LOOP_HEADER = "X-Fines-Automation"
DOCX_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
IMAP_ERRORS = (imaplib.IMAP4.error, OSError, ValueError)
IMAP_REPLIES = {
    "AUTHENTICATIONFAILED": "сервер отклонил вход. Проверьте формат логина, пароль и разрешение на вход по IMAP",
    "AUTHORIZATIONFAILED": "учётной записи не разрешён доступ к ящику",
    "PRIVACYREQUIRED": "сервер требует дополнительной защиты подключения",
    "NONEXISTENT": "папка не найдена. Уточните полный путь к папке «Штрафы»",
    "NOPERM": "у учётной записи нет прав на эту операцию",
    "UNAVAILABLE": "сервер или папка временно недоступны",
}


class ImapFailure(RuntimeError):
    pass


class SmtpFailure(OSError):
    pass


@dataclass(frozen=True)
class MailInspection:
    subject: str
    sender: str
    date: str
    docx_names: tuple[str, ...]
    result: Result | None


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


def imap_reply_reason(response):
    # Show only recognised protocol codes. An echoed command may contain a password.
    for code in re.findall(r"\[([A-Z][A-Z0-9-]*)\b", str(response).upper()):
        if code in IMAP_REPLIES:
            return IMAP_REPLIES[code]
    return None


def imap_exception_reason(exc, fallback):
    if isinstance(exc, ssl.SSLCertVerificationError):
        return "проверка сертификата TLS не прошла. Уточните имя сервера и доверенный сертификат"
    if isinstance(exc, ssl.SSLError):
        return "сбой TLS. Проверьте адрес и порт IMAP с TLS"
    if isinstance(exc, socket.gaierror):
        return "не удалось определить адрес сервера. Проверьте его имя и доступ к корпоративной сети"
    if isinstance(exc, TimeoutError):
        return "сервер не ответил вовремя. Проверьте порт и доступ к корпоративной сети"
    if isinstance(exc, ConnectionRefusedError):
        return "сервер отклонил соединение. Проверьте адрес и порт"
    if isinstance(exc, UnicodeError):
        return "не удалось закодировать параметры команды IMAP"
    if isinstance(exc, imaplib.IMAP4.abort):
        return imap_reply_reason(exc) or "сервер оборвал соединение или вернул неожиданный ответ"
    if isinstance(exc, OSError):
        return "сбой сетевого соединения"
    return imap_reply_reason(exc) or fallback


def imap_call(stage, fallback, command, *args, **kwargs):
    try:
        return command(*args, **kwargs)
    except imaplib.IMAP4.readonly:
        raise
    except IMAP_ERRORS as exc:
        raise ImapFailure(f"{stage}: {imap_exception_reason(exc, fallback)}.") from None


def imap_request(stage, command, *args, fallback="сервер отклонил команду", **kwargs):
    status, data = imap_call(stage, fallback, command, *args, **kwargs)
    if status != "OK":
        reason = imap_reply_reason(data) or fallback
        raise ImapFailure(f"{stage}: {reason}.")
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


def check_attachment(subject, names, data, templates):
    if not names:
        return Result(False, None, "В письме нет вложения DOCX.")
    if len(names) != 1:
        return Result(False, None, "В письме несколько вложений DOCX.")
    if not data:
        return Result(False, None, "Вложение DOCX пустое или повреждено при передаче.")
    return check_document(data, templates, subject=subject)


def inspect_message(raw, templates, *, own_sender=None):
    """Parse MIME and run the same attachment check for IMAP and local files."""
    subject = "Письмо без темы"
    sender = date = ""
    names = ()
    invalid = Result(False, None, "Не удалось разобрать структуру MIME письма.")
    try:
        message = BytesParser(policy=policy.default).parsebytes(raw)
        subject = subject_of(message)
        sender = str(message.get("From", ""))
        date = next((value for key, value in message.raw_items() if key.lower() == "date"), "")
        if (own_sender and str(message.get(LOOP_HEADER, "")) == "1"
                and parseaddr(sender)[1].casefold() == own_sender.casefold()):
            result = None
        elif message.defects:
            result = invalid
        else:
            attachments = list(docx_attachments(message))
            names = tuple(part.get_filename() or "Без имени" for part in attachments)
            data = None
            if len(attachments) == 1:
                data = attachments[0].get_payload(decode=True)
                if attachments[0].defects:
                    data = None
            result = check_attachment(subject, names, data, templates)
    except (ValueError, TypeError, AttributeError, IndexError, RecursionError):
        result = invalid
    return MailInspection(subject, sender, date, names, result)


def report_entry(subject, ok):
    return f"{'[ПРОВЕРЕНО]' if ok else '[ПРОВЕРИТЬ]'} {subject}"


def report_message(settings, mailbox, validity, items):
    smtp = settings.smtp
    review = sum(row["status"] == "review" for row in items)
    passed = len(items) - review
    message = EmailMessage(policy=policy.SMTP)
    message["From"] = smtp.sender
    message["To"] = smtp.recipient
    message["Subject"] = f"Штрафы — проверено {len(items)}, требуют проверки {review}"
    message["Date"] = formatdate(items[0]["created_at"], localtime=False)
    key = [mailbox, validity, smtp.sender, smtp.recipient, [row["uid"] for row in items]]
    # A deliberate recheck of the same UIDs is a new report. SMTP retries keep that ID.
    rechecks = sorted({row["recheck_id"] for row in items if row["recheck_id"]})
    if rechecks:
        key.append(rechecks)
    identifier = sha256(json.dumps(key).encode()).hexdigest()[:40]
    message["Message-ID"] = f"<fines-report-{identifier}@{smtp.sender.rsplit('@', 1)[1]}>"
    message[LOOP_HEADER] = "1"
    lines = [
        f"Папка «{settings.imap.folder}» · Проверено писем — {len(items)}",
        f"Соответствуют шаблону — {passed} · Требуют проверки — {review}",
        "",
    ]
    if rechecks:
        lines.insert(0, "Повторная проверка папки")
    for row in sorted(items, key=lambda item: item["status"] == "ok"):
        ok = row["status"] == "ok"
        lines.append(report_entry(row["subject"], ok))
        lines.append(f"UID {row['uid']} · {row['kind'] or 'Вид штрафа не определён'}")
        if row["documents"]:
            lines.append(f"DOCX — {row['documents']}")
        if not ok:
            lines.append(row["reason"])
        lines.append("")
    message.set_content("\n".join(lines))
    return message.as_bytes()


def fetch_size(client, uid):
    data = imap_request("Чтение размера письма (FETCH)", client.uid, "FETCH", str(uid), "(RFC822.SIZE)")
    for line in data or ():
        if isinstance(line, bytes):
            match = re.search(rb"\bRFC822\.SIZE\s+(\d+)\b", line, re.I)
            if match:
                return int(match[1])
    return None


def fetch_body(client, uid, limit):
    data = imap_request(
        "Чтение письма (FETCH)", client.uid, "FETCH", str(uid), f"(BODY.PEEK[]<0.{limit + 1}>)"
    )
    for item in data or ():
        if isinstance(item, tuple) and isinstance(item[1], bytes):
            if re.search(rb"\bBODY\[\](?:<0>)?\s+\{\d+\}", item[0], re.I):
                return item[1]
    return None


def still_present(client, uid):
    data = imap_request("Поиск письма (SEARCH)", client.uid, "SEARCH", None, "UID", str(uid))
    return uid in numbers(data)


def open_folder(client, folder):
    hint = "проверьте полный путь к папке «Штрафы» и права доступа"
    try:
        imap_request("Открытие папки (SELECT)", client.select, folder, fallback=hint)
    except imaplib.IMAP4.readonly:
        imap_request("Открытие папки для чтения (EXAMINE)", client.select, folder, readonly=True, fallback=hint)
        return False
    _, flags = client.response("PERMANENTFLAGS")
    joined = b" ".join(item for item in flags or () if isinstance(item, bytes))
    supported = joined.strip(b"() ").split()
    return b"\\*" in supported or MARK.lower().encode() in [f.lower() for f in supported]


def initial_boundary(client):
    _, raw = client.response("UIDNEXT")
    if raw and raw != [None]:
        values = numbers(raw)
        if len(values) != 1 or values[0] < 1:
            raise ImapFailure("Открытие папки: некорректный UIDNEXT.")
        return values[0] - 1
    # Some servers omit UIDNEXT. Ask only for the highest UID, without fetching messages.
    data = imap_request("Поиск последнего UID (SEARCH)", client.uid, "SEARCH", None, "UID", "*")
    return max(numbers(data), default=0)


def check_uid(client, uid, settings, templates):
    limit = settings.max_mail_bytes
    size = fetch_size(client, uid)
    oversized = size is not None and size > limit
    raw = None if oversized else fetch_body(client, uid, limit)
    if not oversized and raw is None:
        if still_present(client, uid):
            raise ImapFailure("Чтение письма: сервер не вернул тело найденного письма.")
        return state.CheckedMail(uid, "gone")
    if oversized or len(raw) > limit:
        result = Result(False, None, "Лимит размера входящего письма превышен.")
        return state.CheckedMail(uid, "review", "Письмо превышает лимит размера", result=result)
    inspected = inspect_message(raw, templates, own_sender=settings.smtp.sender)
    if inspected.result is None:
        return state.CheckedMail(uid, "ignored")
    documents = " ".join(", ".join(inspected.docx_names).split())[:500]
    status = "ok" if inspected.result.ok else "review"
    return state.CheckedMail(uid, status, inspected.subject, documents, inspected.result)


def imap_login(client, imap):
    imap_request(
        "Вход в ящик (LOGIN)", client.login, imap_quote(imap.username), imap.password,
        fallback="сервер отклонил вход. Проверьте формат логина, пароль и разрешение на вход по IMAP",
    )


def scan(client, db, settings, templates, *, recheck_id=None):
    imap, smtp = settings.imap, settings.smtp
    imap_login(client, imap)
    can_mark = open_folder(client, mailbox_name(imap.folder))
    _, raw_validity = client.response("UIDVALIDITY")
    generations = numbers(raw_validity)
    if len(generations) != 1 or generations[0] < 1:
        raise ImapFailure("Открытие папки: сервер не указал UIDVALIDITY.")
    validity = generations[0]
    mailbox = json.dumps([imap.host.lower(), imap.port, imap.username, imap.folder], ensure_ascii=False)
    last = state.last_uid(db, mailbox, validity)
    if last is None and not recheck_id:
        boundary = initial_boundary(client)
        state.initialize(db, mailbox, validity, boundary)
        LOG.info("Папка «%s» подключена. Архив до UID %s пропущен. Ожидаю новые письма.",
                 imap.folder, boundary)
        return mailbox, validity
    start = 1 if recheck_id else last + 1
    checked = reviews = 0
    stage = "Поиск всех писем (SEARCH)" if recheck_id else "Поиск новых писем (SEARCH)"
    data = imap_request(stage, client.uid, "SEARCH", None, "UID", f"{start}:*")
    uids = sorted({n for n in numbers(data) if n >= start})
    batch = []
    if recheck_id:
        LOG.info("Папка «%s». Найдено писем для перепроверки — %s.", imap.folder, len(uids))
    for index, uid in enumerate(uids, 1):
        item = check_uid(client, uid, settings, templates)
        if recheck_id:
            batch.append(item)
            if index % 25 == 0:
                LOG.info("Перепроверка папки «%s» — %s из %s.", imap.folder, index, len(uids))
        else:
            state.record(db, mailbox, validity, smtp, [item])
        if item.result is not None:
            checked += 1
            reviews += not item.result.ok

    if recheck_id:
        state.record(db, mailbox, validity, smtp, batch, recheck_id=recheck_id)
    LOG.info("Папка «%s». Проверено писем — %s, требуют проверки — %s.", imap.folder, checked, reviews)

    if reviews and not can_mark:
        LOG.warning("Папка IMAP не поддерживает метку %s. Статусы сохранены в SQLite.", MARK)
    if can_mark:
        for uid, mark in state.marks(db, mailbox, validity, recheck_id):
            operation = "+FLAGS.SILENT" if mark > 0 else "-FLAGS.SILENT"
            imap_request(
                "Запись метки (STORE)", client.uid, "STORE", str(uid), operation, f"({MARK})"
            )
            state.marked(db, mailbox, validity, uid)
    return mailbox, validity


def smtp_error_reason(exc):
    if isinstance(exc, ssl.SSLCertVerificationError):
        reason = "проверка сертификата TLS не прошла"
        code = getattr(exc, "verify_code", None)
        detail = " ".join(getattr(exc, "verify_message", "").split())[:180].rstrip(".")
        if code is not None:
            reason += f" (код {code})"
        if detail:
            reason += f" — {detail}"
        return reason
    if isinstance(exc, ssl.SSLError):
        if getattr(exc, "reason", None) in {"WRONG_VERSION_NUMBER", "UNKNOWN_PROTOCOL"}:
            return "ответ сервера не соответствует TLS. Проверьте сочетание порта и режима защиты"
        return "TLS-рукопожатие завершилось ошибкой. Уточните параметры TLS сервера"
    if isinstance(exc, smtplib.SMTPAuthenticationError):
        return f"сервер отклонил авторизацию (SMTP {exc.smtp_code})"
    if isinstance(exc, smtplib.SMTPRecipientsRefused):
        return "сервер отклонил получателя"
    if isinstance(exc, smtplib.SMTPResponseException):
        return f"сервер вернул код SMTP {exc.smtp_code}"
    if isinstance(exc, smtplib.SMTPNotSupportedError):
        return "сервер не объявил поддержку этой команды"
    if isinstance(exc, smtplib.SMTPServerDisconnected):
        return "сервер оборвал соединение или не ответил"
    if isinstance(exc, socket.gaierror):
        return "имя сервера не разрешилось. Проверьте адрес и доступ к корпоративной сети"
    if isinstance(exc, TimeoutError):
        return "сервер не ответил вовремя. Проверьте сеть и порт"
    if isinstance(exc, ConnectionRefusedError):
        return "сервер отклонил TCP-соединение. Проверьте адрес и порт"
    if isinstance(exc, UnicodeError):
        return "указанный способ авторизации не поддерживает символы в учётных данных"
    return "сбой сетевого соединения"


@contextmanager
def smtp_session(smtp, timeout):
    context = ssl.create_default_context()
    if smtp.ca_file is not None:
        try:
            context.load_verify_locations(cafile=smtp.ca_file)
        except (OSError, ValueError):
            raise SmtpFailure("Не удалось загрузить файл доверенных сертификатов SMTP. Проверьте путь и формат PEM") from None
    client = None
    stage = "Подключение"
    try:
        if smtp.tls == "ssl":
            stage = "Подключение с TLS (ssl)"
            client = smtplib.SMTP_SSL(smtp.host, smtp.port, timeout=timeout, context=context)
        else:
            client = smtplib.SMTP(smtp.host, smtp.port, timeout=timeout)
        if smtp.tls == "starttls":
            stage = "Включение TLS (STARTTLS)"
            client.starttls(context=context)
        if smtp.username:
            stage = "Вход в SMTP (AUTH)"
            client.login(smtp.username, smtp.password)
        stage = "Обмен с SMTP"
        yield client
    except SmtpFailure:
        raise
    except (OSError, UnicodeError) as exc:
        raise SmtpFailure(f"{stage}: {smtp_error_reason(exc)}") from None
    finally:
        if client is not None:
            with suppress(OSError):
                client.close()


def submit(smtp, timeout, payload, sender, recipient):
    with smtp_session(smtp, timeout) as client:
        try:
            client.sendmail(sender, [recipient], payload)
        except (OSError, UnicodeError) as exc:
            raise SmtpFailure(f"Отправка сообщения: {smtp_error_reason(exc)}") from None


@contextmanager
def imap_session(settings):
    imap = settings.imap
    client = None
    try:
        context = ssl.create_default_context()
        if imap.tls == "starttls":
            client = imap_call(
                "Подключение", "проверьте адрес и порт IMAP", imaplib.IMAP4,
                imap.host, imap.port, timeout=settings.timeout_seconds,
            )
            imap_request(
                "Включение TLS (STARTTLS)", client.starttls, ssl_context=context,
                fallback="сервер не подтвердил STARTTLS. Уточните доступные порт и режим TLS",
            )
        else:
            client = imap_call(
                "Подключение", "проверьте адрес и порт IMAP с TLS", imaplib.IMAP4_SSL,
                imap.host, imap.port, ssl_context=context, timeout=settings.timeout_seconds,
            )
        yield client
    finally:
        if client is not None:
            with suppress(imaplib.IMAP4.error, OSError):
                client.logout()


def cycle(db, settings, templates, *, recheck_all=False):
    recheck_id = uuid4().hex if recheck_all else None
    try:
        with imap_session(settings) as client:
            mailbox, validity = scan(client, db, settings, templates, recheck_id=recheck_id)
    except ImapFailure as exc:
        LOG.error("Ошибка IMAP. %s", exc)
        return False
    except IMAP_ERRORS as exc:
        LOG.error("Ошибка IMAP при обработке папки: %s.", imap_exception_reason(exc, "неожиданный ответ сервера"))
        return False

    def send(items):
        payload = report_message(settings, mailbox, validity, items)
        submit(settings.smtp, settings.timeout_seconds, payload, settings.smtp.sender, settings.smtp.recipient)

    delivery = state.deliver_report(db, mailbox, validity, settings.smtp, send, recheck_id=recheck_id)
    if delivery:
        count, error = delivery
        if error is not None:
            reason = str(error) if isinstance(error, SmtpFailure) else smtp_error_reason(error)
            LOG.warning("Ошибка SMTP. %s. Повтор отправки сводного отчёта запланирован.", reason)
            return False
        LOG.info("SMTP принял сводный отчёт. Писем в отчёте — %s.", count)
    return True
