"""엑셀 파일에서 지정한 칸만 바꾼다. 파일 속 다른 부분은 건드리지 않아 도형, 차트, 단추, 인쇄 설정이 남는다.

openpyxl로 열었다 저장하면 도형과 단추가 사라진다. 그래서 읽기만 openpyxl로 하고 쓰기는 여기서 한다.
"""

from __future__ import annotations

import io
import posixpath
import re
import struct
import zipfile
from copy import deepcopy
from dataclasses import dataclass
from datetime import date
from difflib import SequenceMatcher
from html import unescape
from pathlib import Path
from xml.sax.saxutils import escape

import openpyxl
from lxml import etree
from openpyxl.formula.translate import Translator
from openpyxl.styles.numbers import BUILTIN_FORMATS_REVERSE
from openpyxl.utils import column_index_from_string, coordinate_to_tuple, get_column_letter, range_boundaries
from openpyxl.utils.cell import SHEETRANGE_RE
from openpyxl.worksheet import _reader

from edit import EditError

MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
DRAWN = "{http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing}"
MC = "{http://schemas.openxmlformats.org/markup-compatibility/2006}"
OFFICE = "{urn:schemas-microsoft-com:office:office}"
LINK = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def _dated(value, *args, _from_excel=_reader.from_excel, **options):
    """날짜 서식이 걸린 수를 날짜로. openpyxl은 날짜가 될 수 없는 수(8자리 학번, 전화번호)를 버리고 #VALUE!로 읽어, 가리지 못한 번호가 사본에 남는다. 적힌 수 그대로 읽는다."""
    try:
        return _from_excel(value, *args, **options)
    except (OverflowError, ValueError):
        return value


_reader.from_excel = _dated


def plain(data: bytes) -> bytes:
    """한셀은 칸 서식을 제 것과 표준 것 두 벌로 묶어 적는다(xlsx로 저장해도 같다). openpyxl은 묶음을 건너뛰어 서식 번호가 밀리고,
    생년월일이 숫자로 읽히거나 파일이 열리지 않는다. 표준 것만 남긴다. 묶음이 없으면 받은 그대로 돌려준다."""
    with zipfile.ZipFile(io.BytesIO(data)) as old:
        if "xl/styles.xml" not in old.namelist() or b"AlternateContent" not in (part := old.read("xl/styles.xml")):
            return data
        root = _xml(part)
        while (both := root.find(f".//{MC}AlternateContent")) is not None:
            # 표준 것이 비었으면 한컴 것이라도 둔다. 자리가 비면 뒤의 서식 번호가 밀린다
            kept = max(both, key=lambda one: (len(one) > 0, one.tag == f"{MC}Fallback"), default=())
            at, above = both.getparent().index(both), both.getparent()
            above[at : at + 1] = list(kept)
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as new:
            for info in old.infolist():
                new.writestr(info, etree.tostring(root) if info.filename == "xl/styles.xml" else old.read(info))
    return out.getvalue()


_END = 0xFFFFFFFE
# 속이 빈 개체와 그림. 가리키는 줄과 도형을 그대로 둘 수 있어 문서가 깨지지 않는다
NO_OBJECT = (
    struct.pack("<8s16x5H6x9I", b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1", 0x3E, 3, 0xFFFE, 9, 6, 0, 1, 1, 0, 4096, _END, 0, _END, 0)
    + struct.pack("<I", 0) + b"\xff" * 432  # 자리표는 0번 구역
    + struct.pack("<2I", 0xFFFFFFFD, _END) + b"\xff" * 504
    + struct.pack("<64sH2B3I36xI8x", "Root Entry".encode("utf-16-le"), 22, 5, 1, *[0xFFFFFFFF] * 3, _END)
    + struct.pack("<68x3I48x", *[0xFFFFFFFF] * 3) * 3
)  # fmt: skip
NO_PICTURE = {
    ".emf": struct.pack("<2I8i4s3I2H3I4i", 1, 88, 0, 0, 1, 1, 0, 0, 100, 100, b" EMF", 0x10000, 108, 2, 1, 0, 0, 0, 0, 1024, 768, 320, 240)
    + struct.pack("<5I", 14, 20, 0, 16, 20),
    # 놓는 자리의 머리(22바이트, 끝은 검산값), 표준 머리(18), 끝줄(6)
    ".wmf": struct.pack("<I6HI", 0x9AC6CDD7, 0, 0, 0, 100, 100, 1440, 0) + struct.pack("<H", 0x9AC6 ^ 0xCDD7 ^ 1440)
    + struct.pack("<3HI H I H", 1, 9, 0x300, 12, 0, 3, 0) + struct.pack("<IH", 3, 0),
}  # fmt: skip


def _no_picture(name: str) -> bytes:
    from PIL import Image  # 한글 도구의 환경(hwpx-tools)에는 없다

    ext, out = posixpath.splitext(name)[1].lower(), io.BytesIO()
    if ext not in NO_PICTURE:
        Image.new("L", (1, 1), 255).save(out, Image.registered_extensions().get(ext, "PNG"))
    return NO_PICTURE.get(ext) or out.getvalue()


def emptied(file: zipfile.ZipFile) -> dict[str, bytes]:
    """엑셀에 끼워 넣은 것 가운데 안을 읽지 못하는 개체(옛 엑셀 따위)와 그 겉모습을 찍어 둔 그림을 비운 것으로."""

    def links(name):
        folder, base = posixpath.split(name)
        rels = f"{folder}/_rels/{base}.rels"
        return {
            r.get("Id"): posixpath.normpath(posixpath.join("/" + folder, r.get("Target"))).lstrip("/")
            for r in (_xml(file.read(rels)) if rels in names else ())
            if r.get("TargetMode") != "External" and r.get("Target")
        }

    names, blank = set(file.namelist()), {}
    lost = {
        n for n in names if n.lower().startswith("xl/embeddings/") and not re.search(r"\.(?:xlsx|pptx|docx)$", n, re.I)
    }
    for sheet in names if lost else ():
        if not sheet.startswith("xl/worksheets/") or not lost & {*(near := links(sheet)).values()}:
            continue
        root = _xml(file.read(sheet))
        gone = [one for one in root.iter(MAIN + "oleObject") if near.get(one.get(LINK)) in lost]
        # 겉모습은 개체에 바로 이어지거나(objectPr) 같은 번호의 VML 도형에 있다. 머리글 로고의 VML(legacyDrawingHF)은
        # 번호를 따로 매기므로 보지 않는다
        seen = {near.get(look.get(LINK)) for one in gone for look in one.iter(MAIN + "objectPr")}
        shapes = {f"_x0000_s{one.get('shapeId')}" for one in gone}
        for vml in {near.get(one.get(LINK)) for one in root.iter(MAIN + "legacyDrawing")} & names:
            drawn = links(vml)  # VML은 XML 문법이 틀린 채로도 저장된다
            page = etree.fromstring(
                file.read(vml), etree.XMLParser(recover=True, resolve_entities=False, no_network=True)
            )
            if page is None:  # 어느 도형의 것인지 알 수 없으면 모두 비운다
                seen |= {*drawn.values()}
                continue
            for shape in page.iter("{*}shape"):
                if {shape.get("id"), shape.get(OFFICE + "spid")} & shapes:
                    seen |= {drawn.get(image.get(OFFICE + "relid")) for image in shape.iter("{*}imagedata")}
        blank |= {name: _no_picture(name) for name in seen & names}
    return blank | dict.fromkeys(lost, NO_OBJECT)


def load_workbook(source, **options):
    """엑셀을 읽는다. 엔진은 openpyxl의 것 대신 이것으로 열어, 한셀이 저장한 파일도 서식이 밀리지 않게 한다."""
    data = source.read() if hasattr(source, "read") else Path(source).read_bytes()
    return openpyxl.load_workbook(io.BytesIO(plain(data)), **options)


def _parts(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(plain(data))) as file:
        return {name: file.read(name) for name in file.namelist() if not name.endswith("/")}


def _pack(parts: dict[str, bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as file:
        for name, part in parts.items():
            file.writestr(name, part)
    return out.getvalue()


def bare(data: bytes) -> bytes:
    """칸에 적힌 그대로 읽을 사본. openpyxl은 합친 칸에 덮인 값을 버리고, 링크가 걸린 빈 칸에는 주소를 값으로 넣으므로 둘 다 뺀다."""
    parts, freed = _parts(data), {}
    for name in parts:
        if name.startswith("xl/worksheets/"):
            cells, end, rest = parts[name].rpartition(b"sheetData>")  # 둘 다 칸 뒤에 적힌다
            freed[name] = (
                cells
                + end
                + re.sub(rb"<((?:\w+:)?(?:mergeCells|hyperlinks))\b[^>]*>.*?</\1\s*>", b"", rest, flags=re.S)
            )
    return _pack(parts | freed) if any(freed[name] != parts[name] for name in freed) else data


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
    place = lambda target: (
        target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
    )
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
        style = (
            row.get("s")
            if row.get("customFormat") in ("1", "true")
            else next(
                (c.get("style") for c in root.iter(MAIN + "col") if int(c.get("min")) <= column <= int(c.get("max"))),
                None,
            )
        )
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
        for owner, mark in (
            ("[Content_Types].xml", "PartName"),
            (posixpath.join(posixpath.dirname(book), "_rels", posixpath.basename(book) + ".rels"), "Target"),
        ):
            root = _xml(parts[owner])
            for node in list(root):
                if node.get(mark, "").lower().endswith("calcchain.xml"):
                    root.remove(node)
            parts[owner] = _bytes(root)


def floats(data: bytes, title: str) -> tuple[str, object, list[tuple]]:
    """시트에 얹은 그림, 도형, 차트. 파일 자리와 뿌리, 그리고 하나마다 (걸친 첫 줄, 끝 줄, 첫 열, 끝 열, 자리를 적은 요소)."""
    parts = _parts(data)
    place = _book(parts)[1][title]
    root, (folder, name) = _xml(parts[place]), posixpath.split(place)
    _number_rows(root)
    if (link := root.find(MAIN + "drawing")) is None:
        return "", None, []
    target = next(r.get("Target") for r in _xml(parts[f"{folder}/_rels/{name}.rels"]) if r.get("Id") == link.get(LINK))
    at = target.lstrip("/") if target.startswith("/") else posixpath.normpath(posixpath.join(folder, target))
    drawing, found = _xml(parts[at]), []
    tall, usual = (
        {int(r.get("r")): float(r.get("ht")) for r in root.find(MAIN + "sheetData") if r.get("ht")},
        root.find(MAIN + "sheetFormatPr"),
    )
    usual = float(usual.get("defaultRowHeight", 15)) if usual is not None else 15.0
    slip = 38100  # 3포인트. 눈에 띄지 않게 옆 줄을 스친 것은 걸친 것으로 보지 않는다
    for box in drawing.iterchildren(DRAWN + "twoCellAnchor", DRAWN + "oneCellAnchor"):
        spot = lambda end, what: int(box.findtext(f"{DRAWN}{end}/{DRAWN}{what}"))
        top, left = spot("from", "row") + 1, spot("from", "col") + 1
        if box.find(DRAWN + "to") is not None:
            bottom, right = (
                max(top, spot("to", "row") + (spot("to", "rowOff") > slip)),
                max(left, spot("to", "col") + (spot("to", "colOff") > 0)),
            )
        else:
            bottom, right, rest = top, left, spot("from", "rowOff") + int(box.find(DRAWN + "ext").get("cy"))
            while (rest := rest - tall.get(bottom, usual) * 12700) > slip:
                bottom += 1
        top += top < bottom and tall.get(top, usual) * 12700 - spot("from", "rowOff") <= slip
        found.append((top, bottom, left, right, box))
    return at, drawing, found


def charted(data: bytes) -> list[tuple[str, int, int]]:
    """차트가 값을 읽는 자리마다 (시트, 첫 줄, 끝 줄)."""
    refs = [
        m
        for name, part in _parts(data).items()
        if name.startswith("xl/charts/") and name.endswith(".xml")
        for f in _xml(part).iter("{*}f")
        for m in SHEETRANGE_RE.finditer((f.text or "").strip("()"))
    ]
    return [
        (m["quoted"] or m["notquoted"].strip(","), int(m["min_row"]), int(m["max_row"] or m["min_row"]))
        for m in refs
        if m["min_row"]
    ]


def reorder(data: bytes, title: str, first: int, order: list[int]) -> bytes:
    """first줄부터 order에 적힌 옛 줄을 차례로 놓는다. 줄을 통째로 옮겨 칸의 모양과 줄 높이, 한 줄 안에 얹은 사진이 따라간다. 수식이 없는 줄만 옮긴다.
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
    at, drawing, boxes = floats(data, title)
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
    for top, bottom, _, _, box in boxes:
        if top == bottom in order:
            # 윗줄을 조금 스친 사진은 제 줄에 맞춘다. 새 윗줄은 높이가 다르다
            if (above := box.find(f"{DRAWN}from/{DRAWN}row")).text == str(top - 2):
                above.text, box.find(f"{DRAWN}from/{DRAWN}rowOff").text = str(top - 1), "0"
            for node in box.iterfind(f"{DRAWN}*/{DRAWN}row"):
                node.text = str(int(node.text) + first + order.index(top) - top)
    if boxes:
        parts[at] = _bytes(drawing)
    parts[sheets[title]] = _bytes(root)
    return _pack(parts)


def check_name(title: str, names) -> None:
    """엑셀이 받는 새 시트 이름인가. names는 이미 있는 이름."""
    if (
        not title.strip()
        or len(title) > 31
        or title[0] == "'"
        or title[-1] == "'"
        or re.search(r"[\\/?*\[\]:]", title)
        or title.lower() in {name.lower() for name in names}
    ):
        raise EditError(
            "시트 이름은 31자까지이고 \\ / ? * [ ] : 를 쓸 수 없으며, 작은따옴표로 시작하거나 끝날 수 없으며, 이미 있는 이름과 달라야 합니다."
            + (
                " 이름은 〔학생1〕처럼 〔 〕로 적으면 실제 이름으로 돌아옵니다."
                if re.search(r"\[\D+\d+\]", title)
                else ""
            )
        )


def add_sheet(data: bytes, title: str, columns=()) -> bytes:
    """빈 시트를 맨 뒤에 더한다. columns는 차례대로 열의 (너비, 숨김). 파일 속 다른 부분은 건드리지 않는다."""
    parts = _parts(data)
    book, sheets = _book(parts)
    check_name(title, sheets)
    folder, name = posixpath.split(book)
    n = next(
        n for n in range(1, 10000) if f"{folder}/worksheets/sheet{n}.xml".lower() not in {p.lower() for p in parts}
    )
    cols = "".join(
        f'<col min="{c}" max="{c}" width="{width}" customWidth="1"{" hidden=" + chr(34) + "1" + chr(34) if hidden else ""}/>'
        for c, (width, hidden) in enumerate(columns, 1)
    )
    parts[f"{folder}/worksheets/sheet{n}.xml"] = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{MAIN[1:-1]}">{cols and f"<cols>{cols}</cols>"}<sheetData/></worksheet>'.encode()
    )
    rels = _xml(parts[f"{folder}/_rels/{name}.rels"])
    link = next(f"rId{i}" for i in range(1, 10000) if f"rId{i}" not in {r.get("Id") for r in rels})
    kind = next(
        (r.get("Type") for r in rels if r.get("Type", "").endswith("/worksheet")),
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet",
    )
    etree.SubElement(
        rels,
        etree.QName(rels).namespace and f"{{{etree.QName(rels).namespace}}}Relationship",
        Id=link,
        Type=kind,
        Target=f"worksheets/sheet{n}.xml",
    )
    parts[f"{folder}/_rels/{name}.rels"] = _bytes(rels)
    types = _xml(parts["[Content_Types].xml"])
    etree.SubElement(
        types,
        f"{{{etree.QName(types).namespace}}}Override",
        PartName=f"/{folder}/worksheets/sheet{n}.xml",
        ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml",
    )
    parts["[Content_Types].xml"] = _bytes(types)
    root = _xml(parts[book])
    listed = root.find(MAIN + "sheets")
    made = etree.SubElement(
        listed, MAIN + "sheet", name=title, sheetId=str(max(int(s.get("sheetId")) for s in listed) + 1)
    )
    made.set(LINK, link)
    parts[book] = _bytes(root)
    return _pack(parts)


def calculated(data: bytes, formulas: dict[str, dict]) -> bytes:
    """값이 든 칸에 그 값을 낸 수식을 더한다. formulas는 {시트: {(줄, 열): 수식이나 (배열이 덮는 범위, 수식)}}이고 줄과 열은 0부터.
    openpyxl은 수식과 계산해 둔 값을 함께 적지 못한다."""
    if not formulas:
        return data
    parts = _parts(data)
    _, sheets = _book(parts)
    for title, made in formulas.items():
        root = _xml(parts[sheets[title]])
        for cell in root.iter(MAIN + "c"):
            row, column = coordinate_to_tuple(cell.get("r"))
            if (formula := made.get((row - 1, column - 1))) is None:
                continue
            area, text = formula if isinstance(formula, tuple) else ("", formula)
            if cell.get("t") == "inlineStr":  # 수식이 낸 글은 적는 꼴이 다르다
                words = "".join(cell.itertext())
                del cell[:]
                cell.set("t", "str")
                etree.SubElement(cell, MAIN + "v").text = words
            node = etree.Element(MAIN + "f", {"t": "array", "ref": area} if area else {})
            node.text = text
            cell.insert(0, node)
        parts[sheets[title]] = _bytes(root)
    return _pack(parts)


def protect(cell, value, allow_formula: bool) -> None:
    """직접 편집과 도구 편집 모두 수식을 실수로 지우지 않게 한다."""
    if (
        cell.data_type == "f"
        and allow_formula is not True
        and not (isinstance(value, str) and value.startswith("=") and value[1:].strip())
    ):
        raise EditError(
            f"{cell.coordinate}에는 수식이 있어 바로 덮어쓰지 않았습니다. 수식을 없애고 값을 넣으려면 수식 덮어쓰기를 허용해야 합니다."
        )


@dataclass(frozen=True)
class Constant:
    """이전 판의 실제 값. kind가 f일 때만 수식이고, 다른 때는 '='로 시작하는 글도 수식으로 바꾸지 않는다."""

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


def _heads(parts, sheet: str, cells: dict) -> dict:
    """엑셀 표의 머리 칸을 바꾸면 표가 따로 적어 둔 열 이름도 바꾼다. 둘이 다르면 엑셀이 파일에 문제가 있다고 한다. 머리 칸의 값은 글이어야 하므로 글로 바꿔 돌려준다."""
    folder, name = posixpath.split(sheet)
    cells = dict(cells)
    for link in _xml(parts.get(f"{folder}/_rels/{name}.rels", b"<none/>")):
        if not link.get("Type", "").endswith("/table"):
            continue
        path = posixpath.normpath(posixpath.join("/" + folder, link.get("Target"))).lstrip("/")
        root = _xml(parts[path])
        left, top, _, _ = range_boundaries(root.get("ref"))
        columns = list(root.iter(MAIN + "tableColumn"))
        # 머리 칸 둘을 서로 바꿀 수 있게, 다 고친 뒤의 이름끼리 견준다
        after = [
            cells.get(f"{get_column_letter(left + n)}{top}", column.get("name")) for n, column in enumerate(columns)
        ]
        after = [str(value.value if isinstance(value, Constant) else value).lower() for value in after]
        for n, column in enumerate(columns):
            ref, old = f"{get_column_letter(left + n)}{top}", column.get("name")
            if ref not in cells or root.get("headerRowCount") == "0":
                continue
            value = cells[ref].value if isinstance(cells[ref], Constant) else cells[ref]
            new = "" if value is None else str(value)
            if not new.strip() or new.startswith("=") or after.count(new.lower()) > 1:
                raise EditError(
                    f"{ref}는 엑셀 표의 머리 칸입니다. 비우거나 수식을 넣을 수 없고, 같은 표의 다른 머리 칸과 이름이 달라야 합니다."
                )
            if new != old and any(
                re.search(rf"\[@?{re.escape(old)}\]", f.text or "")
                for file, part in parts.items()
                if file.startswith("xl/") and file.endswith(".xml")
                for f in _xml(part).iter(
                    *(
                        MAIN + kind
                        for kind in ("f", "formula", "calculatedColumnFormula", "totalsRowFormula", "definedName")
                    )
                )
            ):
                raise EditError(
                    f"{ref}의 이름 '{old}'을 부르는 수식이 있어 바꾸지 않았습니다. 엑셀에서 바꾸면 수식도 함께 바뀝니다."
                )
            column.set("name", new)
            cells[ref] = Constant(new, "s")
        parts[path] = _bytes(root)
    return cells


def patch(data: bytes, edits: dict[str, dict[str, object]], stale=lambda value: True, spill: bool = False) -> bytes:
    """edits는 {시트: {칸: 값}}. 값이 "="로 시작하면 수식이다. 저장된 계산값 가운데 stale인 것은 지워 엑셀이 열 때 다시 계산하게 한다.
    spill이면 배열 수식(FILTER, SORT)이 채운 칸을 고치려 할 때 멈추지 않고 그 칸도 지워 다시 계산하게 한다."""
    parts = _parts(data)
    book, sheets = _book(parts)
    looks, old = {}, False  # 칸마다 새 서식을 만들면 큰 표에서 서식이 넘친다
    for title, cells in edits.items():
        cells = _heads(parts, sheets[title], cells)
        root = _xml(parts[sheets[title]])
        _number_rows(root)
        for f in root.iter(MAIN + "f"):
            if f.get("t") in ("array", "dataTable") and f.get("ref"):
                left, top, right, bottom = range_boundaries(f.get("ref"))
                inside = [
                    ref
                    for ref in cells
                    if (at := coordinate_to_tuple(ref)) and top <= at[0] <= bottom and left <= at[1] <= right
                ]
                if spill and inside:
                    old = True  # 비운 칸은 엑셀이 다시 계산해야 채워진다
                    cells = {**cells, **{ref: None for ref in inside if coordinate_to_tuple(ref) != (top, left)}}
                elif inside and (left, top) != (right, bottom):
                    raise EditError(
                        f"{f.get('ref')}는 여러 칸을 한꺼번에 계산하는 배열 수식이라 한 칸만 고칠 수 없습니다. 엑셀에서 고쳐 주세요."
                    )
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
                    look = cell.get("s", "0"), constant.number_format
                    if look not in looks:
                        _format(parts, book, cell, constant.number_format)
                        looks[look] = cell.get("s")
                    cell.set("s", looks[look])
                value = constant.value
            if value is None or value == "":
                continue
            if constant is not None and constant.kind == "e":
                cell.set("t", "e")
                etree.SubElement(cell, MAIN + "v").text = value
            elif isinstance(value, date):
                cell.set("t", "d")
                etree.SubElement(cell, MAIN + "v").text = value.isoformat()
            elif (constant is None or constant.kind == "f") and isinstance(value, str) and value.startswith("="):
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
    for name in sheets.values():
        root = _xml(parts[name])
        cells = [
            c
            for c in root.iter(MAIN + "c")
            if c.find(MAIN + "f") is not None and (c.find(MAIN + "v") is None or stale(c.find(MAIN + "v").text or ""))
        ]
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
            after = [
                n
                for n in root
                if etree.QName(n).localname in ("definedNames", "externalReferences", "functionGroups", "sheets")
            ][-1]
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
    call = re.compile(
        "|".join(
            f"'{re.escape(escape(n.replace(chr(39), chr(39) * 2)))}'!|(?<![\\w'.\\]]){re.escape(escape(n))}!"
            for n in old
        )
    )
    plain = {escape(n): n for n in old} | {escape(n.replace("'", "''")): n for n in old}

    def put(match):
        return "'" + escape(names[plain[match[0].rstrip("!").strip("'")]].replace("'", "''")) + "'!"

    for name, part in parts.items():
        if name.startswith("xl/") and name.endswith(".xml") and not name.endswith("sharedStrings.xml"):
            # openpyxl은 한글을 '&#54617;'처럼 적는다
            text = (_bytes(_xml(part)) if b"&#" in part else part).decode("utf-8")
            new = re.sub(r">([^<>]*!)", lambda m: ">" + call.sub(put, m[1]), text)
            if new != text:
                parts[name] = new.encode("utf-8")
    return _pack(parts)


DRAW = "{http://schemas.openxmlformats.org/drawingml/2006/main}"


def share(pieces: list[str], after: str) -> list[str]:
    """바꾼 글을 글자 모양이 다른 조각들에 나눠 담는다. 바뀐 말은 그 말이 시작한 조각에 담는다."""
    made = [""] * len(pieces)
    owner = [n for n, piece in enumerate(pieces) for _ in piece]

    def put(old, new, at, split):
        """처음부터 글자로 견주면 긴 문단에서 몇십 초가 든다. 낱말로 먼저 견주고, 바뀐 낱말만 글자로 본다."""
        old, new = split(old), split(new)
        for kind, a, b, c, d in SequenceMatcher(None, old, new, autojunk=split is not list).get_opcodes():
            was, now = "".join(old[a:b]), "".join(new[c:d])
            if kind == "equal":
                for n, char in zip(owner[at : at + len(was)], now):
                    made[n] += char
            elif kind == "replace" and split is not list:
                put(was, now, at, list)
            else:
                made[owner[at if was else max(at - 1, 0)] if owner else 0] += now  # 새로 끼운 말은 앞 글자의 조각에
            at += len(was)

    put("".join(pieces), after, 0, re.compile(r"\s*\S+|\s+").findall)
    return made


def rewrite(lines: list[list], change) -> list:
    """줄마다 나눈 글 조각(.text)을 바꾸고, 바꾼 조각을 돌려준다. 줄바꿈 앞뒤의 말은 붙은 말이 아니므로 줄마다 따로 이어 본다."""
    touched = []
    for pieces in lines:
        was = [piece.text or "" for piece in pieces]
        text = "".join(was)
        if not text or (new := change(text)) == text:
            continue
        made = [change(piece) for piece in was]
        if "".join(made) != new:  # 이름이 조각 둘에 걸쳤거나, 문단으로 볼 때와 조사가 다르다
            made = share(was, new)
        for piece, old, word in zip(pieces, was, made):
            if old != word:
                piece.text = word
                touched.append(piece)
    return touched


def _lines(group, above: bool = False) -> list[list]:
    """문단이나 칸의 글 조각을 줄바꿈에서 나눈 줄마다. above면 본문 대신 윗주를 준다."""
    found = [[]]
    for node in group.iter(MAIN + "t", DRAW + "t", DRAW + "br"):
        if node.tag == DRAW + "br":
            found.append([])
        elif (node.getparent().tag == MAIN + "rPh") == above:
            found[-1].append(node)
    return found


def spoken(root) -> list[str]:
    """차트의 글. 문단마다 이어 읽고, 저장된 값은 하나씩 읽는다."""
    return [
        "\n".join("".join(t.text or "" for t in line) for line in _lines(node))
        if node.tag == DRAW + "p"
        else node.text or ""
        for node in root.iter(DRAW + "p", "{http://schemas.openxmlformats.org/drawingml/2006/chart}v")
    ]


def reworded(part: bytes, change) -> bytes:
    root, touched = _xml(part), False
    # 본문과 윗주는 따로 잇는다
    for group in root.iter(MAIN + "si", MAIN + "is", MAIN + "text", DRAW + "p"):
        for above in (False, True):
            touched = bool(rewrite(_lines(group, above), change)) or touched
    return _bytes(root) if touched else part


def reword(data: bytes, change) -> bytes:
    """칸, 메모, 도형의 글을 바꾼다. 한 글이 여러 조각으로 나뉘어 있어도 이어서 본다."""
    parts = _parts(data)
    for name, part in parts.items():
        if re.match(
            r"(?:xl/(?:sharedStrings|comments|worksheets|drawings|diagrams|charts)|ppt/(?!theme|slides/|notesSlides/))[^.]*\.xml$",
            name,
        ):
            parts[name] = reworded(part, change)
    return _pack(parts)


# 인쇄용 머리글에 글과 섞여 있는 글꼴, 크기, 자리 표시
CODES = re.compile(r'(&(?:"[^"]*"|K(?:[0-9A-F]{6}|\d\d[+-]\d{3})|\d{1,3}(?!\d*-)|[A-Za-z]))')
SETTINGS = re.compile(r"docProps/|\[Content_Types\]|(?:.*/)?(?:styles|tableStyles|theme/[^/]+)\.xml$", re.I)
# 칸에 바로 적은 글, 수식과 그 결과. 수는 뺀다
WORDS = re.compile(rb"<(?:\w+:)?(is|f|v)(?:\s[^>]*)?(?<!/)>(?!-?[\d.]+(?:E[-+]?\d+)?</).*?</(?:\w+:)?\1>", re.S)


def drawn(data: bytes) -> list[str]:
    """openpyxl과 파워포인트의 본문으로 읽히지 않는 글까지 전부: 합친 칸 밑에 남은 옛 글, 도형, 차트, 인쇄용 머리글, 메모, 고르기 목록, 그림 설명, 저장된 다른 파일의 값.
    자리를 하나씩 적어 두면 빠진 자리의 글을 살피지 않은 채 내보내므로, 글이 없는 설정만 빼고 모두 읽는다."""
    found = []
    for name, part in _parts(data).items():
        if SETTINGS.match(name) or not re.search(r"\.(?:xml|rels|vml)$", name, re.I):
            continue
        if name.lower().endswith(".vml"):
            found += [
                unescape(re.sub(r"<[^>]*>", "", text))
                for text in re.findall(r"<v:textbox.*?</v:textbox>", part.decode("utf-8", "replace"), re.S)
            ]
            continue
        # 칸은 따로 읽는다. 합친 칸이 있으면 그 밑에 남은 옛 글은 거기서 빠지므로 여기서도 읽는다
        if name.startswith("xl/worksheets/"):
            merged = b"mergeCell" in part
            part = re.sub(
                rb"<((?:\w+:)?sheetData)\b[^>]*>.*</\1>",
                lambda m: b"".join(w[0] for w in WORDS.finditer(m[0])) if merged else b"",
                part,
                flags=re.S,
            )
        try:
            root = _xml(part)
        except etree.XMLSyntaxError:  # 다른 프로그램이 넣어 둔 조각. 문서를 여는 데는 지장이 없다
            found += [
                unescape(a or b)
                for a, b in re.findall(r'>([^<>]+)<|="([^"<>]*[가-힣][^"<>]*)"', part.decode("utf-8", "replace"))
            ]
            continue
        if re.match(r"ppt/slide(?:Master|Layout)s/", name):  # "마스터 제목 스타일을 편집하려면 클릭" 같은 안내
            for hint in root.xpath(
                "//*[local-name()='sp'][*[local-name()='nvSpPr']/*/*[local-name()='ph'][not(@type='ftr' or @hasCustomPrompt='1')]]"
            ):
                hint.getparent().remove(hint)
        for node in root.iter(etree.Element):
            kind = etree.QName(node).localname
            if node.tag == DRAW + "p" or node.tag in (MAIN + "text", MAIN + "si", MAIN + "is"):
                # 윗주를 본문에 이으면 전화번호나 이름이 다른 글이 된다
                found += [
                    "\n".join("".join(t.text or "" for t in line) for line in _lines(node, above))
                    for above in (False, True)
                ]
            elif node.tag == MAIN + "f":  # 칸에서 읽은 수식과 같은 꼴이라야 두 번 읽지 않는다
                found.append("=" + (node.text or ""))
            elif kind.endswith(("Header", "Footer")):
                found += CODES.split(node.text or "")[::2]
            elif kind == "v" or kind != "t" and re.search("[^\\W\\d_]", node.text or ""):
                found.append(node.text or "")
            for key, value in node.items():
                if key == "name" and kind in ("cmAuthor", "author"):
                    found.append("작성자: " + value)
                elif key == "name" and kind in ("section", "definedName"):  # 발표 자료의 구역, 엑셀에서 칸에 붙인 이름
                    found.append(value)
                # 웹 주소가 아닌 링크(tel:01012345678, callto:…)의 번호도 본다. 웹 주소는 AI가 바꿔 돌려줄 수 있어
                # 되돌리지 않으므로, 번호를 가리면 링크가 끊긴다
                elif (
                    key not in ("name", "typeface", "formatCode")
                    and kind != "rFont"
                    and re.search(r"[가-힣@]|\d-\d{3,4}-\d{4}(?![\w-])|(?i:^\s*[a-z]{3,}:(?!//).*\d{4})", value)
                ):
                    found.append(value)
    return [text for text in dict.fromkeys(found) if text.strip()]
