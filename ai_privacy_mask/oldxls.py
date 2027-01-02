"""옛 엑셀(xls, BIFF8)의 수식을 글로 옮긴다. xlrd는 계산해 둔 값만 주고, 그 안의 수식 풀이는 괄호를 버려 A1-(B1-C1)을 A1-B1-C1로 읽는다.

아는 것만 옮긴다. 다른 파일이나 이름 정의를 가리키는 것처럼 모르는 것이 하나라도 있으면 그 칸은 수식 없이 값으로 남는다."""

from struct import error as StructError, unpack_from

from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.utils import get_column_letter, quote_sheetname
from xlrd.biffh import error_text_from_code
from xlrd.formula import func_defs, get_externsheet_local_range

BINARY = dict(zip(range(0x03, 0x12), ["+", "-", "*", "/", "^", "&", "<", "<=", "=", ">=", ">", "<>", " ", ",", ":"]))
# 엑셀 2007에 생긴 함수. xls에는 바깥 함수처럼 앞말을 달아 적지만 xlsx에는 그냥 적는다
NEWER = {"IFERROR", "COUNTIFS", "SUMIFS", "AVERAGEIF", "AVERAGEIFS"}
ADDED = "\0"  # 분석 도구의 함수 이름 앞에 붙여 둔다. 부르는 자리가 아니면 수식에 남아 아래 검사에 걸린다
ROWS, COLUMNS = 65536, 256


class Unknown(Exception):
    pass


def _ref(row: int, column: int, base) -> tuple[int, int, str, str]:
    """줄과 열. base가 있으면 함께 쓰는 수식이라 그 칸에서 떨어진 만큼으로 적혀 있다."""
    loose_row, loose_column, column = column & 0x8000, column & 0x4000, column & 0xFF
    if base and loose_row:
        row = (row + base[0]) % ROWS
    if base and loose_column:
        column = (column + base[1]) % COLUMNS
    return row, column, "" if loose_row else "$", "" if loose_column else "$"


def _cell(data: bytes, at: int, base) -> str:
    row, column, r, c = _ref(*unpack_from("<2H", data, at), base)
    return f"{c}{get_column_letter(column + 1)}{r}{row + 1}"


def _area(data: bytes, at: int, base) -> str:
    top, bottom, left, right = unpack_from("<4H", data, at)
    (r1, c1, a, b), (r2, c2, c, d) = _ref(top, left, base), _ref(bottom, right, base)
    if (r1, r2) == (0, ROWS - 1):  # 열 전체. xlsx는 줄이 더 많아 번호로 적으면 열 전체가 아니게 된다
        return f"{b}{get_column_letter(c1 + 1)}:{d}{get_column_letter(c2 + 1)}"
    if (c1, c2) == (0, COLUMNS - 1):
        return f"{a}{r1 + 1}:{c}{r2 + 1}"
    return f"{b}{get_column_letter(c1 + 1)}{a}{r1 + 1}:{d}{get_column_letter(c2 + 1)}{c}{r2 + 1}"


def _sheet(book, index: int) -> str:
    first, last = get_externsheet_local_range(book, index)
    if first < 0 or last < 0:
        raise Unknown  # 다른 파일이나 지운 시트
    names = book.sheet_names()
    return quote_sheetname(names[first] if first == last else f"{names[first]}:{names[last]}") + "!"


def _text(data: bytes, at: int) -> tuple[str, int]:
    size, wide = data[at], data[at + 1] & 1
    end = at + 2 + size * (1 + wide)
    return data[at + 2 : end].decode("utf-16-le" if wide else "latin-1"), end


def _number(value: float) -> str:
    return str(int(value)) if value.is_integer() and abs(value) < 1e15 else repr(value).upper()


def _formula(book, data: bytes, base=None) -> str:
    """셈할 차례대로 적힌 조각(data)을 수식의 글로. 괄호도 조각으로 적혀 있어 셈의 앞뒤를 따질 것이 없다."""
    at, stack = 0, []

    def take(count):
        if count > len(stack):
            raise Unknown
        taken = stack[len(stack) - count :]
        del stack[len(stack) - count :]
        return taken

    while at < len(data):
        code = data[at]
        kind = code if code < 0x20 else code & 0x1F | 0x20  # 0x40과 0x60은 같은 것을 값이나 배열로 쓴다는 표시
        at += 1
        if kind in BINARY:
            stack.append(BINARY[kind].join(take(2)))
        elif kind in (0x12, 0x13):
            stack.append("+-"[kind - 0x12] + take(1)[0])
        elif kind == 0x14:
            stack.append(take(1)[0] + "%")
        elif kind == 0x15:
            stack.append(f"({take(1)[0]})")
        elif kind == 0x16:  # 비워 둔 자리
            stack.append("")
        elif kind == 0x17:
            text, at = _text(data, at)
            stack.append('"' + text.replace('"', '""') + '"')
        elif kind == 0x19:  # 셈을 돕는 표시. 합계 단추의 SUM만 글이 있다
            sort, count = unpack_from("<BH", data, at)
            at += 3 + (count * 2 + 2 if sort & 0x04 else 0)
            if sort & 0x10:
                stack.append(f"SUM({take(1)[0]})")
        elif kind == 0x1C:
            stack.append(error_text_from_code[data[at]])
            at += 1
        elif kind == 0x1D:
            stack.append("TRUE" if data[at] else "FALSE")
            at += 1
        elif kind == 0x1E:
            stack.append(str(unpack_from("<H", data, at)[0]))
            at += 2
        elif kind == 0x1F:
            stack.append(_number(unpack_from("<d", data, at)[0]))
            at += 8
        elif kind in (0x21, 0x22):
            count = None
            if kind == 0x22:
                count, at = data[at] & 0x7F, at + 1
            index = unpack_from("<H", data, at)[0]
            at += 2
            if index == 255 and count:  # 첫 자리가 함수의 이름이다
                name, *given = take(count)
                if name.startswith(ADDED):
                    name = name[len(ADDED) :]
                elif not name.startswith("_xlfn."):
                    raise Unknown
                elif name[6:] in NEWER:
                    name = name[6:]
            elif index in func_defs:
                name, given = func_defs[index][0], take(func_defs[index][1] if count is None else count)
            else:
                raise Unknown
            stack.append(f"{name}({','.join(given)})")
        elif kind == 0x23:  # 이름 정의는 옮기지 않으므로 새 함수의 이름만 받는다
            name = book.name_obj_list[unpack_from("<H", data, at)[0] - 1].name
            if not name.startswith("_xlfn."):
                raise Unknown
            stack.append(name)
            at += 4
        elif kind == 0x39:  # EDATE, NETWORKDAYS처럼 그때는 분석 도구가 더해 주던 함수. 지금은 엑셀의 것이다
            index, name = unpack_from("<2H", data, at)
            if get_externsheet_local_range(book, index) != (-5, -5):
                raise Unknown
            stack.append(ADDED + book.addin_func_names[name - 1])
            at += 6
        elif kind in (0x24, 0x2C):
            stack.append(_cell(data, at, base if kind == 0x2C else None))
            at += 4
        elif kind in (0x25, 0x2D):
            stack.append(_area(data, at, base if kind == 0x2D else None))
            at += 8
        elif kind in (0x26, 0x29):  # 뒤에 그대로 적힌 범위의 셈을 미리 적어 둔 것
            at += 6 if kind == 0x26 else 2
        elif kind == 0x3A:
            stack.append(_sheet(book, unpack_from("<H", data, at)[0]) + _cell(data, at + 2, None))
            at += 6
        elif kind == 0x3B:
            stack.append(_sheet(book, unpack_from("<H", data, at)[0]) + _area(data, at + 2, None))
            at += 10
        else:
            raise Unknown
    if len(stack) != 1 or at != len(data):  # 잘린 조각
        raise Unknown
    return stack[0]


def _whole(book, data: bytes, base=None) -> str:
    text = _formula(book, data, base)
    # 다른 프로그램은 xls에 적을 수 없는 수식을 오류 하나로 적고 값은 맞게 적어 둔다
    if text.startswith("#") or ILLEGAL_CHARACTERS_RE.search(text):
        raise Unknown
    return text


def _part(record: bytes, at: int) -> bytes:
    """길이와 함께 적힌 조각. 길이가 모자란 것은 빈 것으로 돌려 옮기지 않는다."""
    size = unpack_from("<H", record, at)[0]
    data = record[at + 2 : at + 2 + size]
    return data if len(data) == size else b""


def formulas(book, number: int) -> tuple[dict, int]:
    """시트의 수식을 {(줄, 열): 수식이나 (배열이 덮는 범위, 수식)}으로, 그리고 옮기지 못한 칸의 수. 줄과 열은 0부터."""
    if not book.mem:  # 엑셀 4까지의 파일은 속이 남아 있지 않아 세지 못한다. 수식이 있을 수 있다고 본다
        return {}, 1
    data, at, depth = book.mem, book._sh_abs_posn[number], 0
    own, shared, last = {}, {}, None
    while at + 4 <= len(data):
        code, size = unpack_from("<2H", data, at)
        part, at = bytes(data[at + 4 : at + 4 + size]), at + 4 + size
        depth += {0x809: 1, 0x0A: -1}.get(code, 0)  # 시트 안에 차트가 제 시작과 끝을 가지고 들어 있다
        if depth == 0:
            break
        if depth > 1:
            continue
        if code == 0x06:
            last = unpack_from("<2H", part)
            own[last] = _part(part, 20)
        elif code in (0x4BC, 0x221):  # 바로 앞 칸부터 함께 쓰는 수식, 배열 수식
            skip = 8 if code == 0x4BC else 12
            shared[last] = (
                code,
                unpack_from("<2H2B", part),
                _part(part, skip),
            )
    made, lost = {}, 0
    for spot, body in own.items():
        try:
            if book.biff_version != 80:  # 엑셀 95까지의 조각은 꼴이 다르다
                raise Unknown
            if body[:1] != b"\x01":
                made[spot] = _whole(book, body)
                continue
            home = unpack_from("<2H", body, 1)
            code, (top, bottom, left, right), common = shared[home]
            if code == 0x4BC:
                made[spot] = _whole(book, common, spot)
            elif spot == home:
                area = f"{get_column_letter(left + 1)}{top + 1}:{get_column_letter(right + 1)}{bottom + 1}"
                made[spot] = area, _whole(book, common, spot)
        except (Unknown, KeyError, IndexError, ValueError, UnicodeDecodeError, StructError):
            lost += 1
    return made, lost
