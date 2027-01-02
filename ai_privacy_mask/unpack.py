"""앱이 바로 읽지 못하는 묶음과 옛 형식을 읽을 수 있는 짝으로 바꾼다. 원본은 건드리지 않는다."""

import errno
import io
import re
import stat
import zipfile
import zlib
from pathlib import Path

from cells import calculated, plain
import privacy
from edit import EditError

MAIN = {".xlsx": "spreadsheetml.sheet", ".pptx": "presentationml.presentation"}


def modern(source: Path, ext: str) -> bytes:
    """xls와 한셀(cell), 매크로나 서식 파일(xlsm, xltx, pptm, ppsx 등)을 xlsx, pptx로 바꾼다. 매크로는 버린다."""
    data = source.read_bytes()
    privacy._fits(data)
    if data[:2] == b"PK":  # 이름만 xls인 xlsx도 있다
        return plain(_bare(data, ext))
    if source.suffix.lower() == ".cell":  # 한셀 2010 이하이거나 암호가 걸렸다. 엑셀과 속이 달라 xlrd도 열지 못한다
        raise EditError("옛 한셀이거나 암호가 걸린 문서라 읽지 못했습니다.")
    if source.suffix.lower() != ".xls":
        raise EditError("암호가 걸렸거나 망가진 문서라 읽지 못했습니다.")
    return _xls(data) if data[:4] == b"\xd0\xcf\x11\xe0" or data[:1] == b"\x09" else _page(data)


def _bare(data: bytes, ext: str) -> bytes:
    """안의 문서는 그대로 두고 매크로 조각과 그것을 가리키는 줄만 빼고 보통 문서의 이름표를 단다."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as old, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as new:
        if any(name.startswith("xl/macrosheets/") for name in old.namelist()):
            raise EditError("옛 매크로 시트가 있어 읽지 못했습니다.")
        if "xl/workbook.bin" in old.namelist():  # xlsb와 같은 속으로 저장한 한셀
            raise EditError("바이너리로 저장한 문서라 읽지 못했습니다.")
        for info in old.infolist():
            if re.search(r"/vb[as][^/]*$", info.filename, re.I):
                continue
            part = old.read(info)
            if info.filename == "[Content_Types].xml":
                part = re.sub(
                    rb'ContentType="[^"]*\.main\+xml"',
                    f'ContentType="application/vnd.openxmlformats-officedocument.{MAIN[ext]}.main+xml"'.encode(),
                    part,
                )
                part = re.sub(rb'<Override [^>]*PartName\s*=\s*"[^"]*/vb[as][^"/]*"[^>]*/>', b"", part, flags=re.I)
            elif info.filename.endswith(".rels"):
                part = re.sub(
                    rb'<Relationship [^>]*Target\s*=\s*"(?:[^"]*/)?vb[as][^"/]*"[^>]*/>', b"", part, flags=re.I
                )
            new.writestr(info, part)
    return out.getvalue()


def _opened(data: bytes):
    """옛 엑셀과 시트마다의 수식, 옮기지 못하는 수식의 수."""
    import oldxls
    import xlrd

    def opened(**more):
        # on_demand: 수식을 읽을 때까지 파일의 속을 버리지 않는다
        book = xlrd.open_workbook(file_contents=data, logfile=io.StringIO(), on_demand=True, **more)
        book.sheets()
        return book

    try:
        try:
            book = opened(formatting_info=True)
        except Exception:  # noqa: BLE001 - 다른 프로그램이 만들어 모양 정보가 어긋난 파일도 값은 읽힌다
            book = opened()
        sums = [oldxls.formulas(book, n) for n in range(book.nsheets)]
    except (MemoryError, OSError):
        raise  # 파일이 아니라 PC의 탓이다
    except Exception as error:  # noqa: BLE001 - 암호가 걸렸거나 엑셀 파일이 아니다
        raise EditError("암호가 걸렸거나 망가진 엑셀이라 읽지 못했습니다.") from error
    return book, [made for made, _ in sums], sum(lost for _, lost in sums)


def valued(source: Path) -> int:
    """옛 엑셀에서 수식을 옮기지 못해 값만 남는 칸의 수."""
    data = source.read_bytes()
    return _opened(data)[2] if data[:4] == b"\xd0\xcf\x11\xe0" or data[:1] == b"\x09" else 0


def _xls(data: bytes) -> bytes:
    """값과 시트 이름, 수식, 표시 형식(날짜와 백분율), 합친 칸, 메모를 옮긴다. 옮기지 못하는 수식은 계산해 둔 값이 된다."""
    import xlrd
    from openpyxl import Workbook
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.comments import Comment
    from openpyxl.utils.datetime import CALENDAR_MAC_1904

    old, sums, _ = _opened(data)
    new = Workbook()
    new.remove(new.active)
    if old.datemode:
        new.epoch = CALENDAR_MAC_1904
    for sheet in old.sheets():
        page = new.create_sheet(sheet.name)
        page.sheet_state = (
            ("visible", "hidden", "veryHidden")[sheet.visibility]
            if any(not s.visibility for s in old.sheets())
            else "visible"
        )
        for r, look in sheet.rowinfo_map.items():
            if look.hidden:
                page.row_dimensions[r + 1].hidden = True
        for r in range(sheet.nrows):
            for c, cell in enumerate(sheet.row(r)):
                if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                    continue
                spot, value = page.cell(r + 1, c + 1), cell.value
                if cell.ctype == xlrd.XL_CELL_TEXT:
                    # '='로 시작하는 글이 수식이 되지 않게 한다
                    spot.value, spot.data_type = ILLEGAL_CHARACTERS_RE.sub("", value), "s"
                    continue
                if cell.ctype == xlrd.XL_CELL_ERROR:
                    spot.value, spot.data_type = xlrd.error_text_from_code.get(value, "#N/A"), "e"
                    continue
                spot.value = (
                    bool(value) if cell.ctype == xlrd.XL_CELL_BOOLEAN else int(value) if value.is_integer() else value
                )
                shape = (
                    old.format_map.get(old.xf_list[cell.xf_index].format_key)
                    if cell.xf_index is not None and old.xf_list
                    else None
                )
                spot.number_format = (
                    shape.format_str
                    if shape and shape.format_str
                    else "yyyy-mm-dd"
                    if cell.ctype == xlrd.XL_CELL_DATE
                    else "General"
                )
        for top, bottom, left, right in sheet.merged_cells:
            page.merge_cells(start_row=top + 1, end_row=bottom, start_column=left + 1, end_column=right)
        for (r, c), note in sheet.cell_note_map.items():
            if note.text.strip():
                page.cell(r + 1, c + 1).comment = Comment(note.text, "")
    return calculated(_saved(new), {sheet.name: made for sheet, made in zip(old.sheets(), sums) if made})


def _page(data: bytes) -> bytes:
    """나이스 같은 업무 화면이 이름만 xls로 내보낸 웹 표, 엑셀 2003 XML, 탭으로 나눈 글."""
    from lxml import html
    from openpyxl import Workbook

    if not privacy._plain(data):
        raise EditError("엑셀 파일이 아니라 읽지 못했습니다.")
    text = privacy._decode(data)
    if not text.lstrip().startswith("<"):
        pages = [("", [[(word, 1, 1) for word in line.split("\t")] for line in text.splitlines()])]
    else:
        page = html.fromstring(re.sub(r"^\s*<\?xml[^>]*\?>", "", text))
        pages = [(_mark(sheet, "name"), _cells(sheet)) for sheet in page.iter("worksheet")] or [("", _flow(page))]
    if not any(cell and cell[0] != "" for _, rows in pages for row in rows for cell in row):
        raise EditError("읽을 수 있는 표를 찾지 못했습니다.")
    book = Workbook()
    book.remove(book.active)
    for name, rows in pages:
        # taken: 위에서 내려온 합친 칸이 덮은 자리
        sheet, taken = book.create_sheet(re.sub(r"[\\/*?:\[\]]", " ", name) or None), set()
        for r, row in enumerate(rows, 1):
            c = 0
            for cell in row:
                c += 1
                if cell is None:
                    continue
                while (r, c) in taken:
                    c += 1
                value, down, right = cell
                down = min(down, len(rows) - r + 1)
                right = next((n for n in range(1, right) if (r, c + n) in taken), right)
                if value != "":
                    spot = sheet.cell(r, c)
                    spot.value = value
                    if isinstance(value, str):
                        spot.data_type = "s"  # '='로 시작하는 글이 수식이 되지 않게 한다
                if down > 1 or right > 1:
                    sheet.merge_cells(start_row=r, end_row=r + down - 1, start_column=c, end_column=c + right - 1)
                    taken.update((r + i, c + n) for i in range(1, down) for n in range(right))
                    c += right - 1
    return _saved(book)


def _line(node) -> str:
    return re.sub(r"\s+", " ", node.text_content()).strip()


def _mark(node, name: str) -> str:
    """ss:Index처럼 앞말이 붙은 속성. 읽을 때 소문자가 된다."""
    return next((value for key, value in node.attrib.items() if key.split(":")[-1] == name), "")


def _count(text: str) -> int:
    return min(int(text), 1_048_576) if text.strip().isdecimal() else 0  # 엑셀의 마지막 줄


def _cells(sheet) -> list[list]:
    """엑셀 2003 XML의 시트. 빈 줄과 빈칸은 적지 않고 다음 것에 제 번호(Index)를 달아 두므로, 그 자리를 None으로 채운다."""
    rows = []
    for node in sheet.iter("row"):
        rows += [[]] * (_count(_mark(node, "index")) - 1 - len(rows))
        row, c = [], 0  # c: 지금까지 채운 열
        for cell in node.iter("cell"):
            at, right = _count(_mark(cell, "index")) or c + 1, _count(_mark(cell, "mergeacross")) + 1
            row += [None] * (at - 1 - c)
            number = next(
                (
                    data
                    for data in cell.iter("data")
                    if _mark(data, "type") == "Number" and re.fullmatch(r"-?\d+(\.\d+)?(E[+-]?\d+)?", _line(data))
                ),
                None,
            )
            value = _line(cell) if number is None else float(_line(number))
            row.append(
                (
                    int(value) if number is not None and value.is_integer() else value,
                    _count(_mark(cell, "mergedown")) + 1,
                    right,
                )
            )
            c = at + right - 1
        rows.append(row)
        rows += [[]] * _count(_mark(node, "span"))
    return rows


def _down(cell) -> int:
    """웹 표의 칸이 덮는 줄 수. 표의 끝을 넘지 않는다."""
    most = _count(cell.get("rowspan", ""))
    return min(most, 1 + sum(1 for _ in cell.getparent().itersiblings("tr"))) if most > 1 else 1


INLINE = {
    "a",
    "abbr",
    "b",
    "big",
    "em",
    "font",
    "i",
    "label",
    "s",
    "small",
    "span",
    "strike",
    "strong",
    "sub",
    "sup",
    "u",
}


def _flow(page) -> list[list[tuple[str, int, int]]]:
    """화면에 보이는 차례대로, 표의 줄은 (글, 덮는 줄 수, 덮는 칸 수)로 나누고 표 밖의 글은 한 줄에 한 칸으로. 글을 하나도 빼지 않는다."""
    rows, words = [], []

    def flush():
        if line := re.sub(r"\s+", " ", "".join(words)).strip():
            rows.append([(line, 1, 1)])
        words.clear()

    def walk(node):
        block = node.tag not in INLINE
        if block:
            flush()
        if node.tag == "tr" and node.find(".//tr") is None:  # 표를 품은 줄은 자리를 잡으려고 쓴 것이라 안으로 들어간다
            # 칸 밖에 적힌 글
            loose = [text.strip() for text in (node.text, *(cell.tail for cell in node)) if text and text.strip()]
            rows.append(
                [
                    (_line(cell), _down(cell), _count(cell.get("colspan", "")) or 1)
                    for cell in node
                    if isinstance(cell.tag, str)
                ]
                + [(text, 1, 1) for text in loose]
            )
        elif isinstance(node.tag, str) and node.tag not in ("script", "style"):
            words.append(node.text or "")
            for child in node:
                walk(child)
                words.append(child.tail or "")
        if block:
            flush()

    walk(page)
    flush()
    return rows


def _saved(book) -> bytes:
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()


def _name(info: zipfile.ZipInfo) -> str:
    """윈도에서 만든 압축 파일은 한글 이름을 cp949로 적고 그렇다고 알리지 않는다. 맥은 utf-8로 적고 알리지 않는다."""
    if info.flag_bits & 0x800:
        return info.filename
    try:
        raw = info.filename.encode("cp437")
    except UnicodeEncodeError:  # 유니코드 이름을 덧붙여 둔 zip은 파이썬이 이미 바르게 읽었다
        return info.filename
    for code in ("utf-8", "cp949"):
        try:
            name = raw.decode(code)
        except UnicodeDecodeError:
            continue
        if code == "cp949" or raw.isascii() or re.search("[ᄀ-ᇿ가-힣]", name):
            return name
    return info.filename


def unzip(source: Path, folder: Path, most: int, left: int, junk: list[str] = ()) -> dict:
    """folder에 푼다. files에 푼 파일의 자리(path)와 zip 안에서 있던 폴더(folder), size에 푼 크기를 준다. 이름이 junk에 맞는 숨은 파일은 세지 않는다.
    파일이 most개보다 많으면 풀지 않고 수(over)만, 푼 크기가 left를 넘으면 big을 알린다. 암호가 걸렸거나 망가졌으면 EditError."""
    skip = [re.compile(test, re.I) for test in junk]
    try:
        with zipfile.ZipFile(source) as box:
            items = []
            for info in box.infolist():
                # 폴더 밖을 가리키는 '..'과 드라이브 이름은 버린다
                parts = [
                    re.sub(r'[<>:"|?*\x00-\x1f]', "_", part).rstrip(". ")
                    for part in _name(info).replace("\\", "/").split("/")
                ]
                parts = [part for part in parts if part] or ["이름 없음"]
                if (
                    not info.is_dir()
                    and not stat.S_ISLNK(info.external_attr >> 16)
                    and not any(test.search(part) for test in skip for part in parts)
                ):
                    items.append((info, parts))
            if len(items) > most:
                return {"over": len(items)}
            if any(info.flag_bits & 1 for info, _ in items):
                raise EditError("암호가 걸린 압축 파일입니다.")
            files, size = [], 0
            for n, (info, (*above, name)) in enumerate(items, 1):
                if len(name) > 80:  # 놓지 못하는 긴 이름. 자르면 사람 이름의 일부가 남아 가려지지 않는다
                    name = "긴 이름의 파일" + privacy.parted(name)[1]
                target = folder / str(n) / name  # 파일마다 제 폴더에 두어, 길거나 겹치는 폴더 이름을 만들지 않는다
                target.parent.mkdir(parents=True)
                with box.open(info) as inside, target.open("wb") as out:  # 적힌 크기를 믿지 않고 푼 만큼 센다
                    while part := inside.read(1 << 20):
                        if (size := size + len(part)) > left:
                            return {"big": True}
                        out.write(part)
                files.append({"path": f"{n}/{name}", "folder": "/".join(above)})
    except (zipfile.BadZipFile, NotImplementedError, RuntimeError, EOFError, OSError, zlib.error) as error:
        # 디스크가 가득 찼거나 잠긴 것은 파일의 탓이 아니다
        if isinstance(error, OSError) and error.errno not in (None, errno.EINVAL):
            raise
        raise EditError("압축 파일을 풀지 못했습니다.") from error
    return {"files": files, "size": size}
