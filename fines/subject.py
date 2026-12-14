"""Compare the payment system and bank in a mail subject with the Word notice."""

import re

SYSTEM = re.compile(r"(?<!\w)(МИР|МПС)\s*[-‐‑–—−]\s*", re.IGNORECASE)
BANK_FORMS = {"ао", "пао", "оао", "зао", "ооо", "кб", "акб", "рнко", "нко"}
ADDRESS = "Основной текст / таблица 1 / строка 1 / ячейка 2 / абзац 1 / фрагмент 1"
INTRO = "Основной текст / абзац 1 / фрагмент 1"


def bank_keys(name):
    words = re.findall(r"[^\W_]+", name.casefold().replace("ё", "е"))
    # Compare the whole name. Only standalone forms at its edges are optional.
    start, end = 0, len(words)
    while start < end and words[start] in BANK_FORMS:
        start += 1
    while end > start and words[end - 1] in BANK_FORMS:
        end -= 1
    words = words[start:end]
    if not words or words == ["банк"]:
        return set()
    # Keep a compact spelling for MIME folds, and allow «Банк Хлынов» vs «АО КБ Хлынов».
    keys = {"".join(words)}
    if words[0] == "банк":
        keys.add("".join(words[1:]))
    return keys


def document_banks(entries):
    text = {e.place: e.value[0] for e in entries if e.kind == "текст" and e.place in (ADDRESS, INTRO)}
    address = text.get(ADDRESS, "").strip()
    intro = re.fullmatch(r"АО «НСПК» уведомляет (.+?) \(далее – (?:Эквайрер|Кредитная организация)\) о следующем\.",
                         text.get(INTRO, ""))
    return address, intro[1].strip() if intro else ""


def subject_issues(subject, entries, template):
    expected = "МИР" if template == "mir-mcc" else "МПС"
    issues = []
    # MIME folding can remove the space after «Перерасчет». Skip the merchant in parentheses.
    heading = re.split(r"перерасч[её]т", subject, maxsplit=1, flags=re.I)[-1].partition("(")[0]
    markers = list(SYSTEM.finditer(heading))
    bank = ""
    if len(markers) != 1:
        issues.append(f"В теме не удалось однозначно определить МИР или МПС. В документе — {expected}.")
    else:
        marker = markers[0]
        system = marker[1].upper()
        if system != expected:
            issues.append(f"Платёжная система не совпадает. В теме — {system}, в документе — {expected}.")
        bank = heading[marker.end():].strip()

    address, intro = document_banks(entries)
    bank_id, address_id, intro_id = map(bank_keys, (bank, address, intro))
    if len(markers) == 1 and not bank_id:
        issues.append("В теме письма не удалось определить название банка.")
    if not address_id or not intro_id:
        issues.append("Не удалось определить банк в шапке или первом абзаце DOCX.")
    elif address_id.isdisjoint(intro_id):
        issues.append(f"Банки в DOCX различаются. В шапке — {address[:150]}, в тексте — {intro[:150]}.")
    if bank_id and address_id and bank_id.isdisjoint(address_id):
        issues.append(f"Банк не совпадает. В теме — {bank[:150]}, в документе — {address[:150]}.")
    return issues
