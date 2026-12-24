"""엑셀 파일에서 지정한 칸만 바꾼다. 파일 속 다른 부분은 건드리지 않아 도형, 차트, 단추, 인쇄 설정이 남는다.

openpyxl로 열었다 저장하면 도형과 단추가 사라진다. 그래서 읽기만 openpyxl로 하고 쓰기는 여기서 한다.
"""
from __future__ import annotations

import io
import posixpath
import re
import zipfile
from copy import deepcopy
from dataclasses import dataclass
from datetime import date
from difflib import SequenceMatcher
from html import unescape
from xml.sax.saxutils import escape

from lxml import etree
from openpyxl.formula.translate import Translator
from openpyxl.styles.numbers import BUILTIN_FORMATS_REVERSE
from openpyxl.utils import column_index_from_string, coordinate_to_tuple, get_column_letter, range_boundaries

from edit import EditError

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
LINK = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def _parts(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data)) as file:
        return {name: file.read(name) for name in file.namelist() if not name.endswith("/")}


def _pack(parts: dict[str, bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as file:
        for name, part in parts.items():
            file.writestr(name, part)
    return out.getvalue()


def _xml(part: bytes):
    return etree.fromstring(part, etree.XMLParser(resolve_entities=False, no_network=True, huge_tree=True))


def _bytes(root) -> bytes:
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def _book(parts: dict[str, bytes]) -> tuple[str, dict[str, str]]:
    """통합 문서의 자리와, 시트 이름마다 파일 자리."""
    rels = _xml(parts["_rels/.rels"])
    book = next(r.get("Target") for r in rels if r.get("Type", "").endswith("/officeDocument")).lstrip("/")
    folder, name = posixpath.split(book)
    links = {r.get("Id"): r.get("Target") for r in _xml(parts[f"{folder}/_rels/{name}.rels"])}
    place = lambda target: target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
    return book, {s.get("name"): place(links[s.get(LINK)]) for s in _xml(parts[book]).iter(MAIN + "sheet")}


def _unshare(cells: dict, ref: str) -> None:
    """함께 쓰는 수식의 첫 칸을 바꾸면 나머지 칸이 수식을 잃는다. 칸마다 제 수식을 적어 준다."""
    own = cells[ref].find(MAIN + "f") if ref in cells else None
    if own is None or own.get("t") != "shared" or not own.text:
        return
    for place, cell in cells.items():
        f = cell.find(MAIN + "f")
        if f is not None and f.get("t") == "shared" and f.get("si") == own.get("si") and place != ref:
            text = Translator("=" + own.text, ref).translate_formula(place)[1:]
            f.attrib.clear()
            f.text = text


def _cell(root, ref: str):
    """칸을 찾거나, 줄과 칸의 차례를 지켜 새로 만든다."""
    number, column = coordinate_to_tuple(ref)
    data = root.find(MAIN + "sheetData")
    row = next((r for r in data if int(r.get("r", 0)) >= number), None)
    if row is None or int(row.get("r")) != number:
        new = etree.Element(MAIN + "row", r=str(number))
        data.append(new) if row is None else row.addprevious(new)
        row = new
    order = lambda c: column_index_from_string(re.match(r"[A-Z]+", c.get("r"))[0])
    cell = next((c for c in row if order(c) >= column), None)
    if cell is None or cell.get("r") != ref:
        new = etree.Element(MAIN + "c", r=ref)
        style = row.get("s") if row.get("customFormat") in ("1", "true") else next((c.get("style") for c in root.iter(MAIN + "col") if int(c.get("min")) <= column <= int(c.get("max"))), None)
        if style:
            new.set("s", style)
        row.append(new) if cell is None else cell.addprevious(new)
        cell = new
        row.attrib.pop("spans", None)
    return cell


def _number_rows(root) -> None:
    """줄과 칸의 번호를 적지 않는 프로그램이 있다. 차례대로 적어 준다."""
    last = 0
    for row in root.find(MAIN + "sheetData"):
        last = int(row.get("r", last + 1))
        row.set("r", str(last))
        at = 0
        for cell in row:
            if cell.get("r"):
                at = column_index_from_string(re.match(r"[A-Z]+", cell.get("r"))[0])
            else:
                at += 1
                cell.set("r", f"{get_column_letter(at)}{last}")


def _unchain(parts: dict[str, bytes], book: str) -> None:
    """계산 차례표에 수식이 없어진 칸이 남으면 엑셀이 파일이 깨졌다고 한다. 없으면 엑셀이 다시 만든다."""
    for name in [n for n in parts if n.lower().endswith("calcchain.xml")]:
        del parts[name]
        for owner, mark in (("[Content_Types].xml", "PartName"), (posixpath.join(posixpath.dirname(book), "_rels", posixpath.basename(book) + ".rels"), "Target")):
            root = _xml(parts[owner])
            for node in list(root):
                if node.get(mark, "").lower().endswith("calcchain.xml"):
                    root.remove(node)
            parts[owner] = _bytes(root)


def reorder(data: bytes, title: str, first: int, order: list[int]) -> bytes:
    """first줄부터 order에 적힌 옛 줄을 차례로 놓는다. 줄을 통째로 옮겨 칸의 모양과 줄 높이가 따라간다. 수식이 없는 줄만 옮긴다.
    파일 속 다른 부분은 건드리지 않는다."""
    parts = _parts(data)
    book, sheets = _book(parts)
    root = _xml(parts[sheets[title]])
    _number_rows(root)
    rows = {int(r.get("r")): r for r in root.find(MAIN + "sheetData")}
    if sorted(order) != list(range(first, first + len(order))) or any(n not in rows for n in order):
        raise EditError("옮길 줄이 이어져 있지 않습니다.")
    if any(cell.find(MAIN + "f") is not None for n in order for cell in rows[n]):
        raise EditError("수식이 있는 줄은 옮기지 않습니다.")
    kept = {n: (dict(rows[n].attrib), list(rows[n])) for n in order}
    for new, old in zip(range(first, first + len(order)), order):
        row, (attrib, cells) = rows[new], kept[old]
        for child in list(row):
            row.remove(child)
        row.attrib.clear()
        row.attrib.update(attrib | {"r": str(new)})
        for cell in cells:
            cell.set("r", re.match(r"[A-Z]+", cell.get("r"))[0] + str(new))
            row.append(cell)
    parts[sheets[title]] = _bytes(root)
    return _pack(parts)


def add_sheet(data: bytes, title: str) -> bytes:
    """빈 시트를 맨 뒤에 더한다. 파일 속 다른 부분은 건드리지 않는다."""
    parts = _parts(data)
    book, sheets = _book(parts)
    if not title.strip() or len(title) > 31 or title[0] == "'" or title[-1] == "'" or re.search(r"[\\/?*\[\]:]", title) or title.lower() in {name.lower() for name in sheets}:
        raise EditError("시트 이름은 31자까지이고 \\ / ? * [ ] : 를 쓸 수 없으며, 작은따옴표로 시작하거나 끝날 수 없으며, 이미 있는 이름과 달라야 합니다.")
    folder, name = posixpath.split(book)
    n = next(n for n in range(1, 10000) if f"{folder}/worksheets/sheet{n}.xml".lower() not in {p.lower() for p in parts})
    parts[f"{folder}/worksheets/sheet{n}.xml"] = f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{MAIN[1:-1]}"><sheetData/></worksheet>'.encode()
    rels = _xml(parts[f"{folder}/_rels/{name}.rels"])
    link = next(f"rId{i}" for i in range(1, 10000) if f"rId{i}" not in {r.get("Id") for r in rels})
    kind = next((r.get("Type") for r in rels if r.get("Type", "").endswith("/worksheet")), "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet")
    etree.SubElement(rels, etree.QName(rels).namespace and f"{{{etree.QName(rels).namespace}}}Relationship", Id=link, Type=kind, Target=f"worksheets/sheet{n}.xml")
    parts[f"{folder}/_rels/{name}.rels"] = _bytes(rels)
    types = _xml(parts["[Content_Types].xml"])
    etree.SubElement(types, f"{{{etree.QName(types).namespace}}}Override", PartName=f"/{folder}/worksheets/sheet{n}.xml", ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
    parts["[Content_Types].xml"] = _bytes(types)
    root = _xml(parts[book])
    listed = root.find(MAIN + "sheets")
    made = etree.SubElement(listed, MAIN + "sheet", name=title, sheetId=str(max(int(s.get("sheetId")) for s in listed) + 1))
    made.set(LINK, link)
    parts[book] = _bytes(root)
    return _pack(parts)


def protect(cell, value, allow_formula: bool) -> None:
    """직접 편집과 도구 편집 모두 수식을 실수로 지우지 않게 한다."""
    if cell.data_type == "f" and allow_formula is not True and not (isinstance(value, str) and value.startswith("=") and value[1:].strip()):
        raise EditError(f"{cell.coordinate}에는 수식이 있어 바로 덮어쓰지 않았습니다. 수식을 없애고 값을 넣으려면 수식 덮어쓰기를 허용해야 합니다.")


@dataclass(frozen=True)
class Constant:
    """이전 판의 실제 값. '='로 시작하는 글도 수식으로 바꾸지 않는다."""
    value: object
    kind: str
    number_format: str | None = None


def _format(parts, book, cell, code):
    """날짜와 수를 서로 되돌릴 때 표시 형식만 바꾸고, 같은 서식을 쓰는 다른 칸은 그대로 둔다."""
    folder, name = posixpath.split(book)
    links = _xml(parts[f"{folder}/_rels/{name}.rels"])
    target = next(r.get("Target") for r in links if r.get("Type", "").endswith("/styles"))
    path = posixpath.normpath(posixpath.join(folder, target)).lstrip("/")
    root = _xml(parts[path])
    formats, styles = root.find(MAIN + "numFmts"), root.find(MAIN + "cellXfs")
    number = BUILTIN_FORMATS_REVERSE.get(code)
    if number is None:
        if formats is None:
            formats = etree.Element(MAIN + "numFmts")
            root.insert(0, formats)
        known = {item.get("formatCode"): int(item.get("numFmtId")) for item in formats}
        number = known.get(code)
        if number is None:
            number = max([163, *known.values()]) + 1
            etree.SubElement(formats, MAIN + "numFmt", numFmtId=str(number), formatCode=code)
            formats.set("count", str(len(formats)))
    style = deepcopy(styles[int(cell.get("s", 0))])
    style.set("numFmtId", str(number))
    style.set("applyNumberFormat", "1")
    cell.set("s", str(len(styles)))
    styles.append(style)
    styles.set("count", str(len(styles)))
    parts[path] = _bytes(root)


def patch(data: bytes, edits: dict[str, dict[str, object]], stale=lambda value: True) -> bytes:
    """edits는 {시트: {칸: 값}}. 값이 "="로 시작하면 수식이다. 저장된 계산값 가운데 stale인 것은 지워 엑셀이 열 때 다시 계산하게 한다."""
    parts = _parts(data)
    book, sheets = _book(parts)
    for title, cells in edits.items():
        root = _xml(parts[sheets[title]])
        _number_rows(root)
        for f in root.iter(MAIN + "f"):
            if f.get("t") in ("array", "dataTable") and f.get("ref"):
                left, top, right, bottom = range_boundaries(f.get("ref"))
                if any(top <= r <= bottom and left <= c <= right for r, c in map(coordinate_to_tuple, cells)) and (left, top) != (right, bottom):
                    raise EditError(f"{f.get('ref')}는 여러 칸을 한꺼번에 계산하는 배열 수식이라 한 칸만 고칠 수 없습니다. 엑셀에서 고쳐 주세요.")
        there = {c.get("r"): c for c in root.iter(MAIN + "c")}
        for ref, value in cells.items():
            _unshare(there, ref)
            cell = there[ref] = there[ref] if ref in there else _cell(root, ref)
            for child in list(cell):
                cell.remove(child)
            cell.attrib.pop("t", None)
            constant = value if isinstance(value, Constant) else None
            if constant is not None:
                if constant.number_format:
                    _format(parts, book, cell, constant.number_format)
                value = constant.value
            if value is None or value == "":
                continue
            if constant is not None and constant.kind == "e":
                cell.set("t", "e")
                etree.SubElement(cell, MAIN + "v").text = value
            elif isinstance(value, date):
                cell.set("t", "d")
                etree.SubElement(cell, MAIN + "v").text = value.isoformat()
            elif constant is None and isinstance(value, str) and value.startswith("="):
                etree.SubElement(cell, MAIN + "f").text = value[1:]
            elif isinstance(value, (bool, int, float)):
                if isinstance(value, bool):
                    cell.set("t", "b")
                etree.SubElement(cell, MAIN + "v").text = str(int(value)) if isinstance(value, bool) else repr(value)
            else:
                cell.set("t", "inlineStr")
                text = etree.SubElement(etree.SubElement(cell, MAIN + "is"), MAIN + "t")
                text.text = str(value)
                text.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        size = root.find(MAIN + "dimension")
        if size is not None:
            root.remove(size)
        parts[sheets[title]] = _bytes(root)
    old = False
    for name in sheets.values():
        root = _xml(parts[name])
        cells = [c for c in root.iter(MAIN + "c") if c.find(MAIN + "f") is not None and (c.find(MAIN + "v") is None or stale(c.find(MAIN + "v").text or ""))]
        for cell in cells:
            for value in cell.findall(MAIN + "v"):
                cell.remove(value)
            cell.attrib.pop("t", None)
        if cells:
            old, parts[name] = True, _bytes(root)
    if old:
        root = _xml(parts[book])
        calc = root.find(MAIN + "calcPr")
        if calc is None:
            calc = etree.Element(MAIN + "calcPr")
            after = [n for n in root if etree.QName(n).localname in ("definedNames", "externalReferences", "functionGroups", "sheets")][-1]
            after.addnext(calc)
        calc.set("fullCalcOnLoad", "1")
        parts[book] = _bytes(root)
    _unchain(parts, book)
    return _pack(parts)


def rename(data: bytes, names: dict[str, str]) -> bytes:
    """시트 이름과, 수식, 차트, 이름 정의에서 그 시트를 부르는 곳을 바꾼다."""
    parts = _parts(data)
    book = _book(parts)[0]
    root = _xml(parts[book])
    for sheet in root.iter(MAIN + "sheet"):
        sheet.set("name", names.get(sheet.get("name"), sheet.get("name")))
    parts[book] = _bytes(root)
    old = sorted(names, key=len, reverse=True)
    call = re.compile("|".join(f"'{re.escape(escape(n.replace(chr(39), chr(39) * 2)))}'!|(?<![\\w'.\\]]){re.escape(escape(n))}!" for n in old))
    plain = {escape(n): n for n in old} | {escape(n.replace("'", "''")): n for n in old}

    def put(match):
        return "'" + escape(names[plain[match[0].rstrip("!").strip("'")]].replace("'", "''")) + "'!"
    for name, part in parts.items():
        if name.startswith("xl/") and name.endswith(".xml") and not name.endswith("sharedStrings.xml"):
            text = part.decode("utf-8")
            new = re.sub(r">([^<>]*!)", lambda m: ">" + call.sub(put, m[1]), text)
            if new != text:
                parts[name] = new.encode("utf-8")
    return _pack(parts)


DRAW = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def share(pieces: list[str], after: str) -> list[str]:
    """바꾼 글을 글자 모양이 다른 조각들에 나눠 담는다. 바뀐 말은 그 말이 시작한 조각에 담는다."""
    made = [""] * len(pieces)
    owner = [n for n, piece in enumerate(pieces) for _ in piece]
    for kind, a, b, c, d in SequenceMatcher(None, "".join(pieces), after, autojunk=False).get_opcodes():
        if kind == "equal":
            for n, char in zip(owner[a:b], after[c:d]):
                made[n] += char
        else:
            made[owner[a if b > a else max(a - 1, 0)] if owner else 0] += after[c:d]  # 새로 끼운 말은 앞 글자의 조각에
    return made


def reword(data: bytes, change) -> bytes:
    """칸, 메모, 도형의 글을 바꾼다. 한 글이 여러 조각으로 나뉘어 있어도 이어서 본다."""
    parts = _parts(data)
    for name, part in parts.items():
        if not re.match(r"(?:xl/(?:sharedStrings|comments|worksheets|drawings|diagrams|charts)|ppt/(?!theme|slides/|notesSlides/))[^.]*\.xml$", name):
            continue
        root, touched = _xml(part), False
        for group in root.iter(MAIN + "si", MAIN + "is", MAIN + "text", DRAW + "p"):
            pieces = [t for t in group.iter(MAIN + "t", DRAW + "t") if etree.QName(t.getparent()).localname != "rPh"]
            text, new = "".join(t.text or "" for t in pieces), change("".join(t.text or "" for t in pieces))
            if new == text:
                continue
            made = [change(t.text or "") for t in pieces]
            if "".join(made) != new:
                made = share([t.text or "" for t in pieces], new)
            for node, word in zip(pieces, made):
                node.text, touched = word, True
        if touched:
            parts[name] = _bytes(root)
    return _pack(parts)


CODES = re.compile(r'(&(?:"[^"]*"|K(?:[0-9A-F]{6}|\d\d[+-]\d{3})|\d{1,3}(?!\d*-)|[A-Za-z]))')  # 인쇄용 머리글에 글과 섞여 있는 글꼴, 크기, 자리 표시
SETTINGS = re.compile(r"docProps/|\[Content_Types\]|(?:.*/)?(?:sharedStrings|styles|tableStyles|theme/[^/]+)\.xml$", re.I)


def drawn(data: bytes) -> list[str]:
    """엑셀의 칸과 파워포인트의 본문 말고 글이 적힐 수 있는 곳 전부: 도형, 차트, 인쇄용 머리글, 메모, 고르기 목록, 그림 설명, 저장된 다른 파일의 값.
    자리를 하나씩 적어 두면 빠진 자리의 글을 살피지 않은 채 내보내므로, 글이 없는 설정만 빼고 모두 읽는다."""
    found = []
    for name, part in _parts(data).items():
        if SETTINGS.match(name) or not re.search(r"\.(?:xml|rels|vml)$", name, re.I):
            continue
        if name.lower().endswith(".vml"):
            found += [unescape(re.sub(r"<[^>]*>", "", text)) for text in re.findall(r"<v:textbox.*?</v:textbox>", part.decode("utf-8", "replace"), re.S)]
            continue
        if name.startswith("xl/worksheets/"):  # 칸은 따로 읽는다
            part = re.sub(rb"<((?:\w+:)?sheetData)\b[^>]*>.*</\1>", b"", part, flags=re.S)
        try:
            root = _xml(part)
        except etree.XMLSyntaxError:  # 다른 프로그램이 넣어 둔 조각. 문서를 여는 데는 지장이 없다
            found += [unescape(a or b) for a, b in re.findall(r'>([^<>]+)<|="([^"<>]*[가-힣][^"<>]*)"', part.decode("utf-8", "replace"))]
            continue
        if re.match(r"ppt/slide(?:Master|Layout)s/", name):  # "마스터 제목 스타일을 편집하려면 클릭" 같은 안내
            for hint in root.xpath("//*[local-name()='sp'][*[local-name()='nvSpPr']/*/*[local-name()='ph'][not(@type='ftr' or @hasCustomPrompt='1')]]"):
                hint.getparent().remove(hint)
        for node in root.iter(etree.Element):
            kind = etree.QName(node).localname
            if node.tag == DRAW + "p" or node.tag in (MAIN + "text", MAIN + "si"):
                found.append("".join(t.text or "" for t in node.iter(DRAW + "t", MAIN + "t")))
            elif kind.endswith(("Header", "Footer")):
                found += CODES.split(node.text or "")[::2]
            elif kind == "v" or kind != "t" and re.search("[^\\W\\d_]", node.text or ""):
                found.append(node.text or "")
            for key, value in node.items():
                if key == "name" and kind in ("cmAuthor", "author"):
                    found.append("작성자: " + value)
                elif key == "name" and kind == "section":  # 발표 자료의 구역
                    found.append(value)
                elif key not in ("name", "typeface", "formatCode") and re.search(r"[가-힣@]|\d-\d{3,4}-\d{4}(?![\w-])", value):
                    found.append(value)
    return [text for text in dict.fromkeys(found) if text.strip()]
