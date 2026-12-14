"""Read the visible structure used by the fine notices from a DOCX package."""

from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
from pathlib import PurePosixPath
import posixpath
import re
import unicodedata
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
V = "{urn:schemas-microsoft-com:vml}"

MAX_DOCX = 12 * 1024 * 1024
MAX_UNPACKED = 80 * 1024 * 1024
MAX_XML = 8 * 1024 * 1024

IGNORED = {
    W + name
    for name in (
        "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd",
        "commentReference", "proofErr", "lastRenderedPageBreak", "permStart",
        "permEnd", "del", "moveFrom", "sdtPr", "sdtEndPr", "pPr", "rPr", "tblPr",
        "tblGrid", "trPr", "tcPr", "sectPr",
    )
}
WRAPPERS = {W + name for name in ("sdt", "sdtContent", "customXml", "ins", "moveTo", "smartTag")}


class DocxError(ValueError):
    pass


@dataclass(frozen=True)
class Entry:
    place: str
    kind: str
    value: str | tuple[str | None, ...]


def val(element, name, default=None):
    if element is None:
        return default
    return element.get(W + name, default)


def prop(element, name, default=None):
    return val(element.find(W + name), "val", default)


def normalize(text):
    return unicodedata.normalize("NFC", text.translate({0xA0: " ", 0x202F: " "}))


def children(node):
    for child in node:
        if child.tag in IGNORED:
            continue
        # Word can emit an empty table-property override before the row's cells.
        if node.tag == W + "tr" and child.tag == W + "tblPrEx" and not len(child):
            continue
        if child.tag in WRAPPERS:
            yield from children(child)
        elif child.tag == MC + "AlternateContent":
            choice = child.find(MC + "Choice")
            if choice is None:
                choice = child.find(MC + "Fallback")
            if choice is None:
                raise DocxError("В документе есть нераспознанный альтернативный блок.")
            yield from children(choice)
        else:
            yield child


class Package:
    def __init__(self, archive):
        self.archive = archive
        entries = archive.infolist()
        self.names = {e.filename for e in entries}
        if len(self.names) != len(entries):
            raise DocxError("В архиве DOCX есть повторяющиеся части.")
        if len(entries) > 2000 or sum(e.file_size for e in entries) > MAX_UNPACKED:
            raise DocxError("DOCX превышает допустимый размер после распаковки.")
        self.relationships = {}
        self.hashes = {}

    def xml(self, path):
        if self.archive.getinfo(path).file_size > MAX_XML:
            raise DocxError("Часть XML превышает допустимый размер.")
        data = self.archive.read(path)
        if re.search(rb"<!\s*(?:DOCTYPE|ENTITY)", data.replace(b"\x00", b""), re.I):
            raise DocxError("DOCX содержит XML с объявлением DTD или сущности.")
        return ET.fromstring(data)

    def rels(self, part):
        if part not in self.relationships:
            path = PurePosixPath(part)
            rel_path = str(path.parent / "_rels" / (path.name + ".rels"))
            items = self.xml(rel_path) if rel_path in self.names else ()
            self.relationships[part] = {item.attrib["Id"]: item.attrib for item in items}
        return self.relationships[part]

    def target(self, part, rel_id, expected):
        rel = self.rels(part)[rel_id]
        if rel.get("TargetMode") == "External" or not rel["Type"].endswith("/" + expected):
            raise DocxError("Документ содержит неподдерживаемую ссылку на внешнюю часть.")
        target = rel["Target"]
        path = (target.lstrip("/") if target.startswith("/")
                else posixpath.join(posixpath.dirname(part), target))
        return posixpath.normpath(path)

    def image(self, part, rel_id):
        path = self.target(part, rel_id, "image")
        if path not in self.hashes:
            self.hashes[path] = sha256(self.archive.read(path)).hexdigest()
        return self.hashes[path]


class Numbering:
    """Resolve the numbering schemes used by the Word samples."""

    def __init__(self, package, part):
        related = next((key for key, rel in package.rels(part).items()
                        if rel["Type"].endswith("/numbering")), None)
        tree = package.xml(package.target(part, related, "numbering")) if related else ET.Element("empty")
        self.abstracts = {val(e, "abstractNumId"): e for e in tree.findall(W + "abstractNum")}
        self.instances = {val(e, "numId"): e for e in tree.findall(W + "num")}
        self.counts = {}

    def level(self, instance, level):
        abstract = self.abstracts[prop(instance, "abstractNumId")]
        override = next((e for e in instance.findall(W + "lvlOverride")
                         if val(e, "ilvl") == str(level)), None)
        definition = None if override is None else override.find(W + "lvl")
        if definition is None:
            definition = next((e for e in abstract.findall(W + "lvl")
                               if val(e, "ilvl") == str(level)), None)
        if definition is None:
            raise DocxError("Не найден уровень нумерации Word.")
        start = prop(definition, "start", "1")
        if override is not None:
            start = prop(override, "startOverride", start)
        return definition, int(start)

    def marker(self, paragraph):
        number = paragraph.find(f"{W}pPr/{W}numPr")
        if number is None:
            return None
        identity = prop(number, "numId")
        if identity == "0":
            return None
        level = int(prop(number, "ilvl", "0"))
        if not 0 <= level <= 8:
            raise DocxError("Некорректный уровень нумерации Word.")
        instance = self.instances[identity]
        counters = self.counts.setdefault(identity, {})
        definition, start = self.level(instance, level)
        counters[level] = counters.get(level, start - 1) + 1
        for deeper in tuple(counters):
            if deeper <= level:
                continue
            deeper_definition, _ = self.level(instance, deeper)
            restart = int(prop(deeper_definition, "lvlRestart", str(deeper)))
            if restart and level < restart:
                del counters[deeper]

        def replace(match):
            index = int(match[1]) - 1
            style, initial = self.level(instance, index)
            fmt = prop(style, "numFmt", "decimal")
            current = counters.get(index, initial)
            if fmt == "decimal":
                return str(current)
            if fmt == "decimalZero":
                return str(current).zfill(2)
            raise DocxError("В документе есть неподдерживаемый формат нумерации.")

        fmt = prop(definition, "numFmt", "decimal")
        if fmt not in {"decimal", "decimalZero", "bullet", "none"}:
            raise DocxError("В документе есть неподдерживаемый формат нумерации.")
        label = re.sub(r"%([1-9])", replace, prop(definition, "lvlText", ""))
        return f"{level}/{fmt}/{label}"


def page_field(instruction):
    command = " ".join(instruction.upper().split())
    if not command or command.split()[0] not in {"PAGE", "NUMPAGES", "SECTIONPAGES"}:
        raise DocxError("В документе есть неподдерживаемое вычисляемое поле Word.")
    return command


class Reader:
    def __init__(self, package, main, masks):
        self.package = package
        self.masks = masks
        self.numbering = Numbering(package, main)
        self.entries = []

    def paragraph(self, node, part):
        pieces = []
        events = []
        command = None
        result = False

        def text(value, yellow=False):
            if not value:
                return
            if yellow:
                if not pieces or pieces[-1] is not None:
                    pieces.append(None)
            elif pieces and pieces[-1] is not None:
                pieces[-1] += value
            else:
                pieces.append(value)

        def flush():
            if pieces and any(p is None or p.strip() for p in pieces):
                events.append(("текст", tuple(None if t is None else normalize(t) for t in pieces)))
            pieces.clear()

        def semantic(kind, value):
            flush()
            events.append((kind, value))

        def inline(parent, yellow=False):
            nonlocal command, result
            for child in children(parent):
                tag = child.tag
                if tag == W + "r":
                    highlight = child.find(f"{W}rPr/{W}highlight")
                    inline(child, self.masks and val(highlight, "val") == "yellow")
                elif tag == W + "fldChar":
                    transition = val(child, "fldCharType")
                    if transition == "begin" and command is None:
                        command, result = [], False
                    elif transition == "separate" and command is not None and not result:
                        result = True
                    elif transition == "end" and command is not None:
                        semantic("поле Word", page_field("".join(command)))
                        command, result = None, False
                    else:
                        raise DocxError("Нарушена структура вычисляемого поля Word.")
                elif tag == W + "instrText" and command is not None and not result:
                    command.append(child.text or "")
                elif command is not None:
                    if not result or tag not in {W + "t", W + "tab", W + "br"}:
                        raise DocxError("Поле Word содержит неподдерживаемый результат.")
                elif tag == W + "fldSimple":
                    semantic("поле Word", page_field(val(child, "instr", "")))
                elif tag == W + "t":
                    text(child.text or "", yellow)
                elif tag == W + "tab":
                    text("\t", yellow)
                elif tag in {W + "br", W + "cr"}:
                    if val(child, "type") not in {"page", "column"}:
                        text("\n", yellow)
                elif tag == W + "noBreakHyphen":
                    text("\u2011", yellow)
                elif tag == W + "softHyphen":
                    text("\u00ad", yellow)
                elif tag in {W + "drawing", W + "pict"}:
                    images = [e.get(R + "embed") for e in child.iter(A + "blip")]
                    images += [e.get(R + "id") for e in child.iter(V + "imagedata")]
                    if not images or None in images or child.find(".//" + W + "txbxContent") is not None:
                        raise DocxError("В документе есть неподдерживаемый рисунок или текстовый блок.")
                    for identity in images:
                        semantic("изображение", self.package.image(part, identity))
                elif tag == W + "hyperlink":
                    identity = child.get(R + "id")
                    destination = self.package.rels(part)[identity]["Target"] if identity else ""
                    semantic("ссылка", destination + "#" + val(child, "anchor", ""))
                    inline(child, yellow)
                    semantic("конец ссылки", "")
                else:
                    raise DocxError(f"Неподдерживаемый элемент DOCX ({tag.rsplit('}', 1)[-1]}).")

        inline(node)
        if command is not None:
            raise DocxError("Вычисляемое поле Word не закрыто.")
        flush()
        marker = self.numbering.marker(node)
        if marker is not None:
            events.insert(0, ("нумерация", marker))
        return events

    def walk(self, container, part, place):
        paragraphs = tables = 0
        for node in children(container):
            if node.tag == W + "p":
                events = self.paragraph(node, part)
                if events:
                    paragraphs += 1
                for i, (kind, value) in enumerate(events, 1):
                    self.entries.append(Entry(f"{place} / абзац {paragraphs} / фрагмент {i}", kind, value))
            elif node.tag == W + "tbl":
                tables += 1
                table = f"{place} / таблица {tables}"
                self.entries.append(Entry(table, "таблица", ""))
                for i, row in enumerate(children(node), 1):
                    if row.tag != W + "tr":
                        raise DocxError("Неподдерживаемая структура таблицы.")
                    location = f"{table} / строка {i}"
                    self.entries.append(Entry(location, "строка", ""))
                    for j, cell in enumerate(children(row), 1):
                        if cell.tag != W + "tc":
                            raise DocxError("Неподдерживаемая структура строки таблицы.")
                        cell_place = f"{location} / ячейка {j}"
                        properties = cell.find(W + "tcPr")
                        merge = ""
                        span = "1"
                        if properties is not None:
                            span = prop(properties, "gridSpan", "1")
                            vertical = properties.find(W + "vMerge")
                            horizontal = properties.find(W + "hMerge")
                            merge = "/".join(
                                "" if item is None else val(item, "val", "continue")
                                for item in (vertical, horizontal)
                            )
                        self.entries.append(Entry(cell_place, "ячейка", span + ":" + (merge or "/")))
                        self.walk(cell, part, cell_place)
            else:
                raise DocxError(f"Неподдерживаемый блок DOCX ({node.tag.rsplit('}', 1)[-1]}).")

    def read(self, main):
        root = self.package.xml(main)
        body = root.find(W + "body")
        if body is None:
            raise DocxError("В DOCX отсутствует основная часть документа.")
        self.walk(body, main, "Основной текст")
        if not self.entries:
            raise DocxError("DOCX не содержит текста или таблиц для сверки.")
        active = {}
        for section in body.iter(W + "sectPr"):
            references = {}
            for kind in ("header", "footer"):
                for child in section.findall(W + kind + "Reference"):
                    key = kind, val(child, "type", "default")
                    references[key] = self.package.target(main, child.get(R + "id"), kind)
            active.update(references)
            for (kind, appearance), part in sorted(references.items()):
                place = f"{'Верхний' if kind == 'header' else 'Нижний'} колонтитул ({appearance})"
                self.entries.append(Entry(place, "колонтитул", appearance))
                self.walk(self.package.xml(part), part, place)
            if any(appearance == "first" for _, appearance in active):
                title = val(section.find(W + "titlePg"), "val", "on")
                enabled = section.find(W + "titlePg") is not None and title not in {"0", "false", "off"}
                self.entries.append(Entry("Параметры колонтитула", "особая первая страница", str(enabled)))
        return self.entries


def read_docx(data, *, masks=False):
    if len(data) > MAX_DOCX:
        raise DocxError("DOCX превышает допустимый размер.")
    try:
        with ZipFile(BytesIO(data)) as archive:
            package = Package(archive)
            types = package.xml("[Content_Types].xml")
            main = next(e.attrib["PartName"].lstrip("/") for e in types
                        if e.get("ContentType") ==
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")
            return Reader(package, main, masks).read(main)
    except (BadZipFile, ET.ParseError, KeyError, StopIteration, RuntimeError, OSError, RecursionError) as exc:
        raise DocxError("DOCX не удалось прочитать или в нём отсутствует обязательная часть.") from exc
    except ValueError as exc:
        if isinstance(exc, DocxError):
            raise
        raise DocxError("DOCX содержит некорректные свойства Word.") from exc
