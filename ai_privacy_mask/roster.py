"""교사가 등록해 둔 학생 명단. 출석부, 명렬표, 직접 만든 엑셀처럼 이름 열이 있는 파일이면 읽는다.

명단은 교사 PC에만 두고 AI가 보는 폴더에는 놓지 않는다. 보낼 때마다 글에 실제로 나온 이름과 학번만 그 일의 이름표에 더한다.
가명은 일마다 매기고 되돌릴 때는 일의 이름표만 쓰므로, 명단을 바꾸거나 지워도 지난 일은 그대로 되돌아온다.
"""

from __future__ import annotations

import io
import json
import re
from bisect import bisect_left
from contextlib import suppress
from copy import deepcopy
from datetime import date
from itertools import zip_longest
from pathlib import Path

import edit
from edit import EditError
from spots import own_text, paragraphs

NAME = re.compile(r"(?:학생)?(?:성명|이름)|학생명")
NUMBER = re.compile(r"학번|학생번호")
CHARGE = re.compile(r"(?:업무분장|분장업무|담당업무|업무내용|분장내용)(?:내용|내역)?")
TASK = re.compile(r"(?:업무|사무)(?:내용|내역)?$")  # '주요 업무', '분장사무'처럼 학교마다 다르게 적은 머리글
WHO = re.compile(NAME.pattern + r"|교사명|담당자|담당교사")
SUBJECT = re.compile(r"교과목?|과목|직위|직급|연번|순번?|번호|No\.?", re.I)
ORDER = re.compile(r"번호|번|출석번호")
LATIN = "A-Za-z\u00c0-\u024f\u1e00-\u1eff"  # José, Nguyễn처럼 부호가 붙은 글자까지
PERSON = re.compile(rf"[가-힣]{{2,5}}|(?=.{{2,40}}$)[{LATIN}][{LATIN} .'-]*(?:, ?[{LATIN}][{LATIN} .'-]*)?")
LIKELY = 0.1  # 등록된 이름이라 그냥 글에서 이름을 찾을 때(privacy.SURE)보다 낮게 잡는다


def _key(value) -> str:
    return re.sub(r"\s", "", str(value if value is not None else ""))


def _file(path: Path) -> tuple[bytes, str]:
    """명단의 내용과 형식. 옛 엑셀과 한셀은 자료로 넣을 때와 똑같이 xlsx로 바꿔 읽는다."""
    data, ext = path.read_bytes(), path.suffix.lower()
    if ext in (".xls", ".cell"):
        import unpack

        return unpack.modern(path, ".xlsx"), ".xlsx"
    return data, ext


def _grids(path: Path) -> tuple[list[str], list[list[list]]]:
    import privacy

    data, ext = _file(path)
    if ext == ".xlsx":
        # 합친 칸 밑에 남은 옛 값은 명단이 아니다
        return privacy.extract(Path("명단.xlsx"), data)[0], privacy.sheets(data)[1] + privacy._inner(data)[1]
    if ext == ".hwp":
        return privacy.extract(Path("명단.hwpx"), _hwpx(data))
    if ext not in (".csv", ".hwpx"):
        raise EditError("엑셀(xlsx, xls, csv)이나 한셀(cell), 한글(hwpx, hwp) 파일을 넣어 주세요.")
    return privacy.extract(path, data)


def _hwpx(data: bytes) -> bytes:
    from hwpx import HwpxDocument

    out = io.BytesIO()
    HwpxDocument.open(io.BytesIO(data)).save(out)
    return out.getvalue()


def _joined(path: Path) -> list[dict]:
    """표마다 합쳐져 비어 보이는 칸이 어느 칸에 딸렸는지. 순서는 _grids와 같다. 합친 칸을 적지 않는 csv는 비어 있다."""
    data, ext = _file(path)
    if ext == ".xlsx":
        import privacy
        from cells import load_workbook

        book, saved, out = load_workbook(io.BytesIO(data)), load_workbook(io.BytesIO(data), data_only=True), []
        for sheet in book.worksheets:  # 표를 읽을 때 빈 줄과 빈 열을 줄이므로 자리도 똑같이 줄인다(privacy._grid)
            found = privacy.filled(sheet, saved[sheet.title])
            filled = {c for row in found.values() for c in row}
            down = {r: n for n, r in enumerate(sorted(found), int(bool(found) and min(found) > 1))}
            across = {c: n for n, c in enumerate(sorted(filled | {c + 1 for c in filled}))}
            out.append(
                {
                    (down[r], across[c]): (down[area.min_row], across[area.min_col])
                    for area in sheet.merged_cells.ranges
                    if area.min_row in down and area.min_col in across
                    for r in range(area.min_row, area.max_row + 1)
                    if r in down
                    for c in range(area.min_col, area.max_col + 1)
                    if c in across
                }
            )
        return out
    if ext in (".hwp", ".hwpx"):
        from hwpx import HwpxDocument

        document = HwpxDocument.open(io.BytesIO(_hwpx(data) if ext == ".hwp" else data))
        return [
            {(g.row, g.column): tuple(g.anchor) for g in table.iter_grid()}
            for place in document.text.iter_paragraphs()
            for table in place.paragraph.tables
        ]
    return []


def charges(path: str) -> dict:
    """업무분장표에서 자리마다 맡은 업무를 읽는다. 업무분장 머리글이 있는 표만 보고, 합쳐져 빈 칸은 윗줄에서 이어 준다.
    rows는 {place(부서와 자리), name(성명, 있을 때), text}다. 교사가 고른 줄만 앱이 적어 두고 나머지는 버린다."""
    grids, joined = _grids(Path(path))[1], _joined(Path(path))
    rows, named = _charges(grids, joined)
    if not named:  # 이름 칸이 있는 표에서 정해진 머리글을 못 찾았을 때만 넓게 찾는다
        rows = _charges(grids, joined, True)[0]
    if not rows:
        raise EditError("이 파일에서 업무분장 표를 찾지 못했습니다. 표에서 맡은 업무를 복사해 붙여 넣어 주세요.")
    return {"rows": rows}


def _charges(grids: list, joined: list[dict], loose: bool = False) -> tuple[list[dict], bool]:
    """업무분장 줄과, 이름 칸까지 있는 머리글을 보았는지."""
    rows, text, width, named = [], None, 0, False
    for grid, joint in zip_longest(grids, joined, fillvalue={}):
        size = max((len(line) for line in grid), default=0)
        if size != width:  # 열 수가 같으면 쪽마다 나뉜 같은 표로 보고 앞 표의 머리글을 이어 쓴다
            text, width = None, size
        above: list[str] = []
        for down, line in enumerate(grid):
            cells = [str(cell if cell is not None else "").replace("\r\n", "\n").strip() for cell in line] + [""] * (
                size - len(line)
            )
            keys = [_key(cell) for cell in cells]
            at = next((n for n, key in enumerate(keys) if CHARGE.fullmatch(key)), None)
            who = next((n for n, key in enumerate(keys) if WHO.fullmatch(key)), None)
            # '업무'는 자리 이름('학사계')의 머리글로도 쓰여 더 자세한 머리글이 있으면 그쪽을 읽는다. 그래도
            # 둘이면('전년도 업무', '올해 업무') 고르지 않는다
            if loose and at is None and who is not None:
                found = [n for n, key in enumerate(keys) if n != who and TASK.search(key)]
                found = [n for n in found if keys[n] != "업무"] or found
                at = found[0] if len(found) == 1 else None
            # 제목 줄이나 값이 "업무분장"인 칸은 머리글이 아니다
            if at is not None and (who is not None or text is None and sum(map(bool, keys)) > 1):
                text, name, above, named = at, who, [], named or who is not None
                # 업무분장 머리글이 여러 칸에 걸쳐 있으면 그 칸을 모두 읽는다
                end = next((n for n in range(at + 1, size) if keys[n]), size)
                heads = [n for n in range(at) if not SUBJECT.fullmatch(keys[n])]
                continue
            whole = "" if text is None else ", ".join(filter(None, cells[text:end]))
            if not whole:
                continue
            own = [re.sub(r"\s*\n\s*", "", cells[n]) for n in heads]  # 칸 안에서 줄을 바꾼 부서 이름은 붙인다
            first = next((n for n, cell in enumerate(own) if cell), len(own))
            own = above = [*above[:first], *own[first:]]  # 처음 적힌 칸보다 왼쪽은 윗줄과 합쳐진 칸이다
            # 업무 오른쪽의 이름 칸이 윗줄과 합쳐져 있으면 그 이름이다. 그냥 빈 칸은 비워 둔다
            if name is not None and name > text and (down, name) in joint:
                top, left = joint[down, name]
                cells[name] = str(grid[top][left] or "").strip()
            rows.append(
                {
                    "place": " ".join(cell for n, cell in zip(heads, own) if cell and n != name),
                    "name": (own[heads.index(name)] if name in heads else cells[name]) if name is not None else "",
                    "text": whole,
                }
            )
    return rows, named


def read(path: str) -> dict:
    """명단 파일에서 학생을 읽는다. 양식을 외우지 않고 '성명'이나 '이름' 머리글 아래를 읽는다. 다른 열은 버린다.
    people은 {name, number(학번, 있을 때), no(번호, 있을 때)}, skipped는 이름 열에 있지만 이름으로 읽지 못한 칸이다."""
    import privacy

    lines, grids = _grids(Path(path))
    people, skipped, seen = [], [], {}

    def take(row, name, number, order, at=None):
        text = privacy.compose(str(row[name] if name < len(row) and row[name] is not None else "").strip())
        joined = re.sub(r"\s", "", text) if re.fullmatch(r"[가-힣\s]+", text) else text
        if (
            not joined
            or NAME.fullmatch(joined)
            or re.fullmatch(r"[\d.\s]*|합계|총계|계|인원|재적|전출|전입|담임", joined)
        ):
            return
        joined = "".join(split.get(at, (joined,)))
        if not PERSON.fullmatch(joined):
            skipped.append(text[:30])
            return
        cell = lambda at: row[at] if at is not None and at < len(row) and row[at] not in (None, "") else None
        whole = lambda v: str(int(v)) if isinstance(v, float) and v.is_integer() else str(v).strip()
        person = {"name": joined}
        code = whole(cell(number))
        if re.fullmatch(r"\d{4}-\d\d-\d\d", code):  # 날짜 서식이 걸린 학번 칸. 엑셀이 적어 둔 수로 되돌린다
            with suppress(ValueError):
                code = str((date.fromisoformat(code) - date(1899, 12, 30)).days)
        if re.fullmatch(r"[A-Za-z]?\d{4,12}", code):
            person["number"] = code
        if cell(order) is not None and re.fullmatch(r"\d{1,3}", whole(cell(order))):
            person["no"] = int(whole(cell(order)))
        # 번호가 다른 같은 이름은 다른 학생이다
        if (key := (joined, person.get("number"), person.get("no"))) not in seen:
            seen[key] = grid
            people.append(person)
        elif (
            seen[key] is grid and "number" not in person
        ):  # 학번 없이 한 표에 또 나왔으면 다른 반의 같은 이름일 수 있다
            skipped.append(f"{joined}(같은 이름이 또 있음)")

    for grid in grids:
        columns, split = None, privacy.split_names(grid)
        for r, row in enumerate(grid):
            keys = [_key(v) for v in row]
            at = [n for n, k in enumerate(keys) if NAME.fullmatch(k)]
            if at:  # 쪽마다 머리글이 다시 나오는 명단도, '번호 성명 번호 성명'처럼 옆으로 나란히 적은 명단도 있다
                find = lambda rule, a, b: next((n for n in range(a, b) if rule.fullmatch(keys[n])), None)
                edges = [0, *(n + 1 for n in at[:-1]), len(keys)]
                columns = [
                    (name, find(NUMBER, edges[i], edges[i + 1]), find(ORDER, edges[i], edges[i + 1]))
                    for i, name in enumerate(at)
                ]
            for one in columns if columns and not at else ():
                take(row, *one, (r, one[0]))
        if columns is None:  # 머리글이 없으면 절반 넘게 이름으로 보이는 열을 읽는다
            for c in range(max(map(len, grid), default=0)):
                cells = [_key(row[c]) for row in grid if c < len(row) and _key(row[c])]
                if len(cells) >= 3 and sum(privacy._looks_name(v) for v in cells) * 2 > len(cells):
                    for row in grid:
                        take(row, c, None, None)
                    break
    if not people:
        raise EditError("이름을 찾지 못했습니다. '성명'이나 '이름' 머리글 아래에 학생 이름이 있는 파일을 넣어 주세요.")
    groups = {
        re.sub(r"\s", "", v).replace("학년", "학년 ")
        for v in re.findall(
            r"\d\s?학년\s?\d{1,2}\s?반",
            "\n".join([*lines, *(str(v) for grid in grids for row in grid[:5] for v in row if isinstance(v, str))]),
        )
    }
    # 반이 여럿이면 어느 한 반의 명단으로 적지 않는다
    return {
        "people": people,
        "skipped": list(dict.fromkeys(skipped))[:20],
        "group": groups.pop() if len(groups) == 1 else "",
    }


def load(path: str, list_id: str = "") -> tuple[list[dict], list[str]]:
    """등록한 학생과 교사가 직접 넣은 말."""
    if not path or not Path(path).exists():
        return [], []
    data = json.loads(Path(path).read_text(encoding="utf-8"))
    return [
        p for one in data.get("lists", []) if not list_id or one.get("id") == list_id for p in one["people"]
    ], data.get("words", [])


_PLACE = re.compile(r"\[명단:(이름|성명|학번|번호)\]")
_NO_PLACE = "문서에 [명단:이름], [명단:학번], [명단:번호] 같은 명단 자리가 없습니다."


def _filled(text, person, order, *, excel=False):
    number = person.get("no")
    if number in (None, ""):
        number = order
    if excel and text == "[명단:번호]":
        return number
    values = {"이름": person["name"], "성명": person["name"], "학번": person.get("number") or "", "번호": number}
    return _PLACE.sub(lambda m: str(values[m[1]]), text)


def _sheet_rows(root, sheet, places, people, parts, workbook):
    """명단 자리가 있는 줄을 서식째 복제하고 뒤따르는 줄과 합친 칸의 주소를 옮긴다."""
    import cells
    import sheets
    from openpyxl.utils import get_column_letter
    from openpyxl.worksheet.cell_range import CellRange

    rows, extra = sorted(places), len(people) - 1

    def moved(r):
        return r + extra * bisect_left(rows, r)

    if moved(sheet.max_row + 1) - 1 > 1048576:
        raise EditError("명단을 채우면 엑셀의 최대 줄 수를 넘습니다.")
    if extra:
        if any(cell.data_type == "f" for tab in sheet.parent.worksheets for cell in tab._cells.values()):
            raise EditError(
                "수식이 있는 빈틀은 명단으로 채울 수 없습니다. 수식을 뺀 빈틀로 고쳐 달라고 한 뒤 다시 채워 주세요."
            )
        sheets.check_row_shift_safe(sheet, root, parts, workbook, rows)
    merged = root.find(cells.MAIN + "mergeCells")
    if merged is not None and extra:
        for node in list(merged):
            area = CellRange(node.get("ref"))
            top, bottom = area.min_row, area.max_row
            area.max_row = moved(bottom)
            area.min_row = moved(top)
            node.set("ref", area.coord)
            if top == bottom and top in places:
                for _ in range(extra):
                    area.shift(row_shift=1)
                    clone = deepcopy(node)
                    clone.set("ref", area.coord)
                    merged.append(clone)
        merged.set("count", str(len(merged)))
    cells._number_rows(root)
    changes = {}
    for row in list(root.find(cells.MAIN + "sheetData")):
        old = int(row.get("r"))
        if old < rows[0]:
            continue
        template = places.get(old, {})
        for i in range(len(people) if template else 1):
            new = moved(old) + i
            made = row
            if template and i < extra:
                made = deepcopy(row)
                row.addprevious(made)
            sheets._move_row(made, new)
            for column, text in template.items():
                ref = get_column_letter(column) + str(new)
                changes[ref] = cells.Constant(_filled(text, people[i], i + 1, excel=True), "s")
    return changes


def _fill_xlsx(data, people):
    import cells
    import sheets
    from cells import load_workbook

    # openpyxl로 다시 저장하면 도형과 단추가 빠질 수 있어 기존 엑셀 편집과 같이 시트의 줄만 바꾼다.
    parts, edits = cells._parts(data), {}
    workbook, paths = cells._book(parts)
    for sheet in load_workbook(io.BytesIO(data)).worksheets:
        places = {}
        ranges = sheets.array_ranges(sheet)
        for cell in sheet._cells.values():
            if isinstance(cell.value, str) and _PLACE.search(cell.value) and not sheets._formula(cell, ranges):
                places.setdefault(cell.row, {})[cell.column] = cell.value
        if places:
            path = paths[sheet.title]
            root = cells._xml(parts[path])
            edits[sheet.title] = _sheet_rows(root, sheet, places, people, parts, workbook)
            parts[path] = cells._bytes(root)
    if not edits:
        raise EditError(_NO_PLACE)
    result = cells.patch(cells._pack(parts), edits)
    saved = load_workbook(io.BytesIO(result))
    for title, changes in edits.items():
        for ref, wanted in changes.items():
            cell = saved[title][ref]
            if cell.data_type == "f" or cell.value != (None if wanted.value == "" else wanted.value):
                raise EditError("명단이 요청과 다르게 채워져 저장하지 않았습니다.")
    return result


def _copy_block(block):
    made = deepcopy(block)
    if edit._local(made) == "p":
        # 첫 문단의 구역 설정이나 문단에 딸린 표까지 여러 번 넣지 않는다.
        for run in edit._children(made, "run"):
            for child in list(run):
                if edit._local(child) in ("secPr", "tbl") or child.find(".//{*}colPr") is not None:
                    run.remove(child)
    block.addnext(made)
    return made


def _fill_hwpx(data, people):
    from hwpx import HwpxDocument

    document = HwpxDocument.open(io.BytesIO(data))
    found = False
    for section in document.sections:
        blocks, tables = {}, set()
        for node in paragraphs(section.element):
            if not _PLACE.search(own_text(node)):
                continue
            row = next((up for up in node.iterancestors() if edit._local(up) == "tr"), None)
            if row is None:
                blocks[node] = None
            elif row not in blocks:
                if len(people) > 1:
                    table, row = edit.table_row(node)
                    tables.add(table)
                blocks[row] = None
        if not blocks:
            continue
        found = True
        for block in reversed(blocks):
            # 원래 줄은 첫 학생에게 남기고, 뒤에서부터 사본을 바로 아래에 끼운다.
            for i in range(len(people), 0, -1):
                made = _copy_block(block) if i > 1 else block
                for node in paragraphs(made):
                    for lines in edit._children(node, "linesegarray"):
                        node.remove(lines)
                    before, fields = own_text(node), edit.fields(node)
                    if _PLACE.search(before) and not edit._inline(node, before, _filled(before, people[i - 1], i)):
                        raise EditError(edit.MIXED)
                    edit.fill(node, fields)
        for table in tables:
            edit.renumber_rows(table)
        section.mark_dirty()
    if not found:
        raise EditError(_NO_PLACE)
    return document


def fill(source_path: str, target_path: str, roster_path: str, list_id: str = "") -> dict:
    """PC 안에서 명단 자리를 학생별로 채워 새 파일에 저장한다. 호출자에게는 인원만 돌려준다."""
    source, target = Path(source_path), Path(target_path)
    ext = source.suffix.lower()
    if ext not in (".hwpx", ".xlsx"):
        raise EditError("한글(.hwpx)과 엑셀(.xlsx) 문서에서만 명단을 채울 수 있습니다.")
    people, _ = load(roster_path, list_id)
    if not people:
        raise EditError('등록된 학생 명단이 없습니다. 왼쪽 "교무수첩"의 학생 명단에서 먼저 넣어 주세요.')
    edit._new_target(source, target)
    # 번호 칸이 없는 명단은 학번의 끝이 번호다. 모두 읽힐 때만 쓴다. 섞이면 차례로 준 번호와 겹친다
    if not any(p.get("no") for p in people):
        import setuk

        seats = [setuk._seat(p.get("number") or "") for p in people]
        if all(len(seat) == 3 for seat in seats):
            people = [{**p, "no": seat[-1]} for p, seat in zip(people, seats)]
    data = source.read_bytes()
    made = _fill_hwpx(data, people) if ext == ".hwpx" else _fill_xlsx(data, people)
    edit.save_copy(source, target, data, made)
    return {"filled": len(people)}


def _written(names, text: str) -> set[str]:
    """외국 이름이 글에 적힌 꼴 그대로. 'Emily Carter'는 'Carter, Emily'로도, 명단과 대소문자를 달리해서도 적는다."""
    forms = set()
    for name in names:
        words = name.split()
        if re.match(rf"[{LATIN}]", name):
            forms |= {name} | {f"{' '.join(words[n:])}, {' '.join(words[:n])}" for n in range(1, len(words))}
    rule = "|".join(map(re.escape, sorted(forms, key=lambda form: (-len(form), form))))
    # 겹친 것도 본다. 'Kim, J. Park'에는 'Kim, J.'와 'J. Park'이 함께 있고, 어느 쪽인지는 이름표가 고른다
    found = re.findall(rf"(?<![{LATIN}])(?=({rule})(?![{LATIN}]))", text, re.I) if forms else []
    # 명단의 Will이나 May Martin이 보통 낱말 will이나 may Martin까지 가리지 않게 한다
    return {one for one in found if one in forms or " " in one and one[0].isupper()}


def _parts(people: list[dict]) -> tuple[set[str], dict[str, str | None]]:
    """어디에 있든 가릴 온전한 이름과, 문맥을 보고 가릴 짧은 말. 짧은 말은 성을 뗀 이름이다.
    짧은 말의 값은 그 이름의 주인이 한 명일 때 온전한 이름이다. '하늘', '한결'처럼 보통 낱말일 수 있어 따로 본다.
    '김솔' 같은 두 글자 이름은 온전한 이름이라 늘 가린다. 이름표가 앞뒤 글자를 보고 다른 낱말 속의 것은 건드리지 않는다."""
    import privacy

    full, owners = set(), {}
    for name in dict.fromkeys(p["name"] for p in people):  # 집합의 차례는 실행할 때마다 달라 번호가 바뀐다
        n = privacy._surname(name)
        full.add(name)
        if re.fullmatch(r"[가-힣]{3,4}", name) and n and len(name) - n >= 2:
            owners.setdefault(name[n:], set()).add(name)
        elif re.match(rf"[{LATIN}]", name):
            last, comma, first = (part.strip() for part in name.partition(","))
            plain = f"{first} {last}" if comma and first else name
            full.add(plain)
            for one in {plain, plain.title()} if plain.isupper() or plain.islower() else {plain}:
                # 소문자로 적은 명단의 will은 보통 낱말이라 글에서는 Will만 이름으로 본다
                if " " in one and not one.islower():
                    owners.setdefault(one.split()[0], set()).add(one)
    return full, {
        word: next(iter(names)) if len(names) == 1 else None for word, names in owners.items() if word not in full
    }


def _matches(word, text, starts, tail=""):
    if starts is not None and len(word) >= 2 and word[:2] not in starts:
        return
    if starts is None or len(word) < 2:
        yield from (m.span() for m in re.finditer(r"(?<![가-힣])" + re.escape(word) + tail, text))
        return
    rule, end = re.compile(tail), 0  # 말마다 규칙을 새로 만들지 않게 뒷말만 규칙으로 본다
    for at in starts[word[:2]]:
        if (
            at >= end
            and text.startswith(word, at)
            and not (at and "가" <= text[at - 1] <= "힣")
            and (m := rule.match(text, at + len(word)))
        ):
            end = m.end()  # finditer처럼 일치한 범위 안에서 다시 시작하지 않는다.
            yield at, end


def _called(word: str, text: str, starts=None) -> bool:
    """'가을이가', '하늘아', '보람 학생'처럼 사람을 부르는 꼴."""
    closed = (ord(word[-1]) - 0xAC00) % 28
    # 이름표가 짧은 이름을 바꿀 때 보는 뒷말(privacy.AFTER)에 드는 꼴만 쓴다. 여기서 이름이라 하고 바꾸지 못하면 실명이
    # 남는다.
    tail = (
        r"이(?:가|는|를|랑|도|와|한테|에게|의|네|만|야)|아(?![가-힣])"
        if closed
        else r"야(?![가-힣])|(?:한테|에게|네)(?![가-힣])"
    ) + r"| ?(?:학생|어머니|아버지)| (?:엄마|아빠|보호자|학부모)"
    return any(_matches(word, text, starts, "(?:" + tail + ")"))


def _likely(names, word: str) -> float:
    """낱말로 따로 선 자리 가운데 이름 찾기 모델이 가장 이름 같다고 본 곳의 확률."""
    matches = _matches(word, names.text, getattr(names, "word_starts", None))
    return max((float(names.chances[a:b].max()) for a, b in matches), default=0.0)


def names(path: str) -> list[str]:
    """명단에 있는 학생의 온전한 이름."""
    return [p["name"] for p in load(path)[0]]


def apply(book, names, path: str, text: str, grids: list[list[list]] = (), old: str = ""):
    """글에 나온 등록된 이름과 학번을 이 일의 이름표에 더한다. find 다음에 불러, 자동으로 찾은 것은 그 종류 그대로 둔다.
    old는 명단을 등록하기 전에 이미 놓아 둔 자료의 글이다. 거기에만 있는 이름도 더해 그 사본을 마저 가리게 한다.
    명단에 있는 온전한 이름과 학번을 모두 담은 이름표를 돌려준다."""
    import privacy

    people, words = load(path)
    listed = privacy.Book()
    if not people and not words:
        return listed
    whole, before = text + "\n" + old, len(book.pairs)
    full, short = _parts(people)
    for name in sorted(full):
        listed.add(name, "이름")
    for name in sorted(_written(full, whole)):
        listed.add(name, "이름")
    for word in words:
        listed.add(word, "이름")
        if " " in word:  # '그 아이'를 '그아이'로도 적는다
            for m in re.finditer("[ \u00a0]*".join(map(re.escape, word.split())), whole):
                listed.add(m[0], "이름")
    for number in sorted({p["number"] for p in people if p.get("number")}):
        listed.add(number, "학번")
    near = privacy.joined(listed, names, {*full, *short})
    spaced = {re.sub("[^가-힣]", "", m[1]) for rule in privacy.SPACED for m in rule.finditer(whole)}
    # '김솔세특'이나 '김 민 준'으로만 나온 이름
    for name in sorted(name for name in full if name in near or name in spaced):
        book.add(name, "이름")
    for m in re.finditer(
        rf"(?:{privacy.CELL[0]}|(?:성명|이름|학생)\s?[:：]\s?)([가-힣])[^\S\n]+([가-힣])(?= ?(?:[,\t|\"<>]|$))",
        whole,
        re.M,
    ):
        if m[1] + m[2] in full:  # 자리표의 '김  솔'
            book.add(m[1] + m[2], "이름")
            book.add(whole[m.start(1) : m.end()], "이름")
    book.learn(listed, whole, False)
    numeric = {
        str(int(v))
        for grid in grids
        for row in grid
        for v in row
        if isinstance(v, (int, float)) and not isinstance(v, bool) and float(v).is_integer()
    }
    for pair in book.pairs[before:]:  # 엑셀의 숫자 칸에 있던 학번은 되돌릴 때 숫자로 넣는다
        if pair["kind"] == "학번" and pair["real"] in numeric:
            pair["number"] = True
    # 이전 자료까지 합친 글에서의 포함 여부는 낱말 중간도 센다. 짧은 말은 모두 한글 두 글자 이상이다.
    starts = {}
    if short:
        for m in re.finditer(r"(?=([가-힣]{2}))", whole):
            starts.setdefault(m[1], []).append(m.start())
    for word, owner in short.items():
        if re.match(rf"[{LATIN}]", word) and word not in book.keep and owner not in book.keep:
            # 영어 글에서는 모델이 이름을 고르게 보지 못한다. 등록한 이름이라 대문자까지 같은 낱말이면 가린다
            if re.search(rf"(?<![{LATIN}]){re.escape(word)}(?![{LATIN}]|['’]t\b)", whole) and (
                len(word) > 2 or _likely(names, word) >= LIKELY
            ):
                names.people[word] = True  # 온전한 이름과 같은 사람으로 잇는다
                book.add(owner or word, "이름")
                book.link_given(names)
                book.add(word, "이름")  # 같은 이름이 둘이면 잇지 못한다
            continue
        # 온전한 이름이 함께 나왔으면 link_given이 같은 사람으로 잇는다. '한결이는'을 자동으로 '한결이'라는 이름으로
        # 찾았으면 이미 가려진다.
        if (
            word in book._real
            or word in book.keep
            or owner in book._real
            or owner in book.keep
            or word + "이" in book._real
        ):
            continue
        if not any(whole.startswith(word, at) for at in starts.get(word[:2], ())):
            continue
        if (
            word in near
            and names.mostly(word, names.text.find(word), privacy.SURE, privacy.AFTER)
            or _called(word, whole, starts)
            or _likely(names, word) >= LIKELY
        ):
            book.add(owner or word, "이름")
            book.link_given(names)
            book.add(word, "이름")  # 이름이 겹치거나 흔한 말 명단에 있어 잇지 못한 말은 따로 가린다
    book.link_given(names)
    for word in (name for grid in grids for _, name in privacy.split_names(grid).values()):
        if word in short:  # '미정'처럼 흔한 말이라 잇지 못한 이름도 이름 칸에 따로 적혔으면 가린다
            book.add(word, "이름")
    return listed


def sweep(books: list[str], path: str) -> list[str]:
    """명단을 새로 등록했다. 전에 '바꾸지 않기'로 풀어 둔 말이 등록된 이름이면 다시 가리게 한다. 등록된 말을 돌려준다."""
    import privacy

    people, words = load(path)
    full, short = _parts(people)
    listed = {*full, *short, *words, *(p["number"] for p in people if p.get("number"))}
    back = listed | {name[-1] for name in full if len(name) - (privacy._surname(name) or 1) == 1}  # 한 글자로 부른 말도
    for file in books:
        try:
            book = privacy.Book(file)
        except (ValueError, KeyError, OSError):  # 읽지 못하는 이름표의 일은 보낼 때 멈춘다
            continue
        if any(w in back for w in book.keep):
            book.keep = [w for w in book.keep if w not in back]
            book.save()
    return sorted(listed)
