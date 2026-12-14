"""Compile highlighted references and compare every fixed part of a notice."""
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
import json

from .docx import MAX_DOCX, DocxError, Entry, read_docx
from .subject import subject_issues

KINDS = {
    "opkc-mcc": "ОПКЦ · неверный МСС",
    "opkc-sp": "ОПКЦ · идентификатор СП",
    "mir-mcc": "ПС «Мир» · неверный МСС",
}

REPEATABLE_TABLE_HEADERS = {
    (("Платежная система",), ("Расчетный период",), ("Сумма МБВ, руб.",)),
    (("Платежная система",), ("Сумма штрафа, руб.",)),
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


def normalize_vertical_merges(entries):
    """Ignore a merge start whose grid span has no continuation in the next row."""
    columns = {}
    starts = []
    continuations = set()
    for index, entry in enumerate(entries):
        if entry.kind != "ячейка":
            continue
        span, _, merges = entry.value.partition(":")
        vertical, _, horizontal = merges.partition("/")
        try:
            table, row, _ = entry.place.rsplit(" / ", 2)
            width = int(span)
            row_number = int(row.removeprefix("строка "))
        except ValueError:
            return entries
        if width < 1:
            return entries
        key = (table, row_number)
        column = columns.get(key, 0)
        columns[key] = column + width
        if vertical == "restart":
            starts.append((index, (table, row_number + 1, column, width), f"{span}:/{horizontal}"))
        elif vertical == "continue":
            continuations.add((table, row_number, column, width))

    standalone = {index: value for index, next_cell, value in starts if next_cell not in continuations}
    if not standalone:
        return entries
    updated = list(entries)
    for index, value in standalone.items():
        entry = entries[index]
        updated[index] = Entry(entry.place, entry.kind, value)
    return updated


def row_positions(entries):
    positions = {}
    for index, entry in enumerate(entries):
        if entry.kind == "строка":
            table = entry.place.rsplit(" / ", 1)[0]
            if table.count(" / ") == 1:
                positions.setdefault(table, []).append(index)
    return positions


def row_end(entries, start):
    prefix = entries[start].place + " / "
    return next(
        (index for index in range(start + 1, len(entries)) if not entries[index].place.startswith(prefix)),
        len(entries),
    )


def align_repeated_rows(reference, actual_rows):
    """Use the template's row mask for each data row in the two supported tables."""
    edits = []
    for table, rows in row_positions(reference).items():
        received = len(actual_rows.get(table, ()))
        if received not in (2, 3) or len(rows) not in (2, 3) or received == len(rows):
            continue
        header = tuple(e.value for e in reference[rows[0]:rows[1]] if e.kind == "текст")
        if header not in REPEATABLE_TABLE_HEADERS:
            continue

        first_end = row_end(reference, rows[1])
        first_place = reference[rows[1]].place
        second_place = table + " / строка 3"
        repeated = [
            Entry(second_place + e.place[len(first_place):], e.kind, e.value)
            for e in reference[rows[1]:first_end]
        ]
        if len(rows) == 2:
            edits.append((first_end, first_end, repeated))
        else:
            second_end = row_end(reference, rows[2])
            if reference[rows[2]:second_end] == repeated:
                edits.append((rows[2], second_end, []))

    aligned = list(reference)
    for start, end, replacement in sorted(edits, key=lambda edit: edit[0], reverse=True):
        aligned[start:end] = replacement
    return aligned


def align_mcc_address(reference, actual):
    """Match three masked address lines when Word joined the last two with a line break."""
    cell = "Основной текст / таблица 1 / строка 1 / ячейка 2"
    fields = [Entry(f"{cell} / абзац {n} / фрагмент 1", "текст", (None,)) for n in (1, 2, 3)]
    expected = [e for e in reference if e.place.startswith(cell + " / ")]
    received = [e for e in actual if e.place.startswith(cell + " / ")]
    if expected != fields or len(received) != 2:
        return reference
    # The standard mask matcher requires a non-empty value on each side of the break.
    start = reference.index(fields[1])
    joined = Entry(fields[1].place, "текст", (None, "\n", None))
    return reference[:start] + [joined] + reference[start + 2:]


def mbv_variant(fixed):
    """Both punctuation differences belong to a single version of the first decision."""
    first = "рассчитанных межбанковских вознаграждений, по ставке,"
    last = "выполненных в вышеуказанном ТСП в следующем размере:"
    if (not fixed.startswith("1. Применить ставку межбанковского вознаграждения,")
            or fixed.count(first) != 1 or not fixed.endswith(last)):
        return None
    body = fixed.removesuffix(last).replace(first, "рассчитанных межбанковских вознаграждений по ставке,")
    return body + "выполненных в вышеуказанном ТСП, в следующем размере:"


def align_mcc_decisions(reference, actual):
    """Compare Word list labels with the printed numbers in the MCC template."""
    expected = {e.place: e for e in reference}
    aligned = []
    for entry in actual:
        if entry.kind != "текст" or not entry.place.startswith("Основной текст / абзац "):
            aligned.append(entry)
            continue
        text = entry.value[0]
        if aligned and aligned[-1].kind == "нумерация":
            marker = aligned[-1]
            paragraph = marker.place.removesuffix(" / фрагмент 1")
            target = expected.get(marker.place)
            label = marker.value.removeprefix("0/decimal/")
            if (marker.value in ("0/decimal/1.", "0/decimal/2.")
                    and entry.place == paragraph + " / фрагмент 2"
                    and target and target.kind == "текст" and None not in target.value
                    and target.value[0].startswith(label + " ")):
                text = label + " " + text.removeprefix(" ")
                entry = Entry(marker.place, "текст", (text,))
                aligned.pop()

        original = expected.get(entry.place)
        if (original and original.kind == "текст" and None not in original.value
                and text == mbv_variant(original.value[0])):
            entry = original
        aligned.append(entry)
    return aligned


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


def check_document(data, templates, *, subject=None):
    try:
        actual = normalize_vertical_merges(read_docx(data))
    except DocxError as exc:
        return Result(False, None, str(exc))

    actual_rows = row_positions(actual)
    differences = {}
    for name, template in templates.items():
        reference = align_repeated_rows(normalize_vertical_merges(template), actual_rows)
        received = actual
        if name == "opkc-mcc":
            reference = align_mcc_address(reference, actual)
            received = align_mcc_decisions(reference, actual)
        differences[name] = difference(reference, received)

    def result_for(name):
        problems = subject_issues(subject, actual, name) if subject is not None else []
        if differences[name]:
            problems.append(differences[name])
        if problems:
            return Result(False, KINDS[name], "\n".join(problems))
        message = "Постоянный текст и структура совпадают с эталоном."
        if subject is not None:
            message += " Банк и платёжная система в теме совпадают с документом."
        return Result(True, KINDS[name], message)

    matches = [name for name, reason in differences.items() if not reason]
    if len(matches) == 1:
        return result_for(matches[0])
    if matches:
        names = ", ".join(KINDS[name] for name in matches)
        return Result(False, None, f"Подходят несколько шаблонов ({names}).")

    actual_fixed = fixed_text(actual)
    counts = {name: sum((fixed_text(reference) & actual_fixed).values())
              for name, reference in templates.items()}
    best = max(counts.values())
    candidates = [name for name, score in counts.items() if score == best]
    if best and len(candidates) == 1:
        return result_for(candidates[0])
    details = "\n".join(f"• {KINDS[name]} — {differences[name]}" for name in candidates)
    return Result(False, None, f"Вид уведомления неоднозначен.\n{details}")
