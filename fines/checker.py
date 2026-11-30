"""Compile highlighted references and compare every fixed part of a notice."""

from collections import Counter
from dataclasses import dataclass
from pathlib import Path
import json

from .docx import MAX_DOCX, DocxError, Entry, read_docx

KINDS = {
    "opkc-mcc": "ОПКЦ · неверный МСС",
    "opkc-sp": "ОПКЦ · идентификатор СП",
    "mir-mcc": "ПС «Мир» · неверный МСС",
}


@dataclass(frozen=True)
class Result:
    ok: bool
    kind: str | None
    reason: str


def compile_references(sources, target):
    templates = {}
    for identity, path in sources.items():
        with path.open("rb") as file:
            raw = file.read(MAX_DOCX + 1)
        entries = read_docx(raw, masks=True)
        if not any(isinstance(e.value, tuple) and None in e.value for e in entries):
            raise ValueError(f"В эталоне «{KINDS[identity]}» отсутствует жёлтая подсветка.")
        templates[identity] = [[e.place, e.kind, e.value] for e in entries]
    with target.open("x", encoding="utf-8") as file:
        json.dump({"version": 1, "templates": templates}, file, ensure_ascii=False, indent=2)
        file.write("\n")


def load_references(path: Path):
    with path.open(encoding="utf-8") as file:
        data = json.load(file)
    if not isinstance(data, dict) or data.get("version") != 1:
        raise ValueError("Неподдерживаемый формат файла эталонов.")
    raw = data.get("templates")
    if not isinstance(raw, dict) or set(raw) != set(KINDS):
        raise ValueError("Файл должен содержать три известных вида эталонов.")
    templates = {}
    for identity in KINDS:
        rows = raw[identity]
        if not isinstance(rows, list) or not rows:
            raise ValueError("Некорректная структура эталона.")
        entries = []
        for row in rows:
            if not isinstance(row, list) or len(row) != 3:
                raise ValueError("Некорректная запись эталона.")
            place, kind, value = row
            if not isinstance(place, str) or not isinstance(kind, str):
                raise ValueError("Некорректный тип или место записи эталона.")
            if kind == "текст":
                if not isinstance(value, list) or not value:
                    raise ValueError("Некорректный текст эталона.")
                if any(item is not None and not isinstance(item, str) for item in value):
                    raise ValueError("Некорректный фрагмент текста эталона.")
                value = tuple(value)
            elif not isinstance(value, str):
                raise ValueError("Некорректное значение записи эталона.")
            entries.append(Entry(place, kind, value))
        templates[identity] = entries
    return templates


def masked_equal(expected, actual):
    if None not in expected:
        return expected == (actual,)
    prefix = expected[0] or ""
    suffix = expected[-1] or ""
    if not actual.startswith(prefix) or not actual.endswith(suffix):
        return False
    end = len(actual) - len(suffix)
    cursor = len(prefix)
    for anchor in (piece for piece in expected[1:-1] if piece is not None):
        left = actual.find(anchor, cursor, end)
        if left < 0 or left != actual.rfind(anchor, cursor, end):
            return False
        if not actual[cursor:left].strip():
            return False
        cursor = left + len(anchor)
    return cursor < end and bool(actual[cursor:end].strip())


def same_value(expected, actual):
    if expected.kind == "текст":
        return masked_equal(expected.value, actual.value[0])
    return expected.value == actual.value


def excerpt(content, start=0):
    return ("…" if start else "") + content[start:start + 170] + (
        "…" if len(content) > start + 170 else ""
    )


def describe(entry):
    if entry.kind == "изображение":
        return "изображение"
    if isinstance(entry.value, tuple):
        content = "".join("⟨переменное поле⟩" if t is None else t for t in entry.value)
    else:
        content = entry.value
    return excerpt(content) if content else entry.kind


def difference(expected, actual):
    for reference, received in zip(expected, actual):
        if (reference.place, reference.kind) != (received.place, received.kind):
            return (f"{reference.place}. Ожидалось «{describe(reference)}», "
                    f"найдено «{describe(received)}» ({received.place}).")
        if not same_value(reference, received):
            if reference.kind == "изображение":
                return f"{reference.place}. Изменилось постоянное изображение."
            old, new = describe(reference), describe(received)
            if reference.kind == "текст" and None not in reference.value:
                expected_text, actual_text = reference.value[0], received.value[0]
                position = next((i for i, (a, b) in enumerate(zip(expected_text, actual_text))
                                 if a != b), min(len(expected_text), len(actual_text)))
                start = max(0, position - 55)
                old, new = excerpt(expected_text, start), excerpt(actual_text, start)
            return f"{reference.place}. Ожидалось «{old}», найдено «{new}»."
    if len(expected) > len(actual):
        reference = expected[len(actual)]
        return f"{reference.place}. Отсутствует «{describe(reference)}»."
    if len(actual) > len(expected):
        received = actual[len(expected)]
        return f"{received.place}. Лишний блок «{describe(received)}»."
    return ""


def fixed_text(entries):
    return Counter(
        "".join(e.value) for e in entries
        if e.kind == "текст" and None not in e.value
    )


def check_document(data, templates):
    try:
        actual = read_docx(data)
    except DocxError as exc:
        return Result(False, None, str(exc))

    differences = {name: difference(reference, actual) for name, reference in templates.items()}
    matches = [name for name, reason in differences.items() if not reason]
    if len(matches) == 1:
        return Result(True, KINDS[matches[0]], "Постоянный текст и структура совпадают с эталоном.")
    if matches:
        names = ", ".join(KINDS[name] for name in matches)
        return Result(False, None, f"Подходят несколько шаблонов ({names}).")

    actual_fixed = fixed_text(actual)
    counts = {name: sum((fixed_text(reference) & actual_fixed).values())
              for name, reference in templates.items()}
    best = max(counts.values())
    candidates = [name for name, score in counts.items() if score == best]
    if best and len(candidates) == 1:
        name = candidates[0]
        return Result(False, KINDS[name], differences[name])
    details = "\n".join(f"• {KINDS[name]} — {differences[name]}" for name in candidates)
    return Result(False, None, f"Вид уведомления неоднозначен.\n{details}")
