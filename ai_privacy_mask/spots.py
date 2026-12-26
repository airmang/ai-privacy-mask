"""한글 문서를 미리보기 HTML로 그리고, 보이는 줄과 표 칸마다 원본 문단의 자리를 적는다.

자리(spot)는 "구역번호.문단번호"다. 문단번호는 그 구역 XML에 나오는 hp:p의 순서이고
표 칸과 글상자 속 문단도 함께 센다. 같은 규칙으로 원본 파일에서 문단을 되찾는다.
"""

from __future__ import annotations

import html
import io
import re
from contextlib import contextmanager
from copy import deepcopy
from hashlib import sha256
from importlib import import_module
from threading import RLock

from hwpx import HwpxDocument
from hwpx.layout import _page_measure as measure
from hwpx_automation.preview import layout_preview as engine
from lxml import etree

_LOCK = RLock()
# 글자 너비 함수를 저마다 들고 있는 곳
_WIDTHS = [
    import_module("hwpx." + name)
    for name in ("form_fit.measure", "layout.pages", "layout._page_measure", "layout._placement")
]
# 마지막은 줄 자리를 알 수 없어 문단을 통째로 그릴 때 쓴다
_LINE_MAKERS = ("_engine_line", "_positioned_cell_line", "_cell_line_markup", "_render_paragraph")
_CELL = re.compile(r'<div class="hwpx-engine-cell" data-engine-row="(\d+)" data-engine-column="(\d+)"')


@contextmanager
def _widths():
    """그리는 동안 글자 너비를 적어 두고 다시 쓴다. 엔진은 같은 글자의 너비를 수십만 번 다시 셈해 긴 문서를 그리는 시간의 거의 절반을 쓴다."""
    real, known = _WIDTHS[0].char_advance, {}

    def advance(ch, size, style=None):
        key = ch, size, id(style)
        if key not in known:
            known[key] = real(ch, size, style), style  # id()를 쓰므로 모양도 붙잡아 둔다
        return known[key][0]

    for module in _WIDTHS:
        module.char_advance = advance
    try:
        yield
    finally:
        for module in _WIDTHS:
            module.char_advance = real


# 이것만 든 칸의 줄 높이는 칸의 내용과 문서의 모양 목록이 정한다
_BARE = {"tc", "subList", "p", "run", "t", "linesegarray", "lineseg", "cellAddr", "cellSpan", "cellSz", "cellMargin"}
_CELLS: dict = {}  # 지난번에 그린 문서의 칸


@contextmanager
def _kept_cells():
    """지난번에 그린 칸과 똑같은 칸은 줄 높이를 다시 재지 않는다. 한 곳을 고칠 때마다 문서를 처음부터 그리는데, 표가 많으면 그 시간의 3분의 1이 바뀌지 않은 칸에 든다."""
    real, used, looks = measure._cell_row, {}, {}

    def row(sheet, table, cell, width=None):
        if any(_local(node) not in _BARE for node in cell.iter()) or any(
            sheet.labelled(node.get("paraPrIDRef")) for node in paragraphs(cell)
        ):
            return real(sheet, table, cell, width)  # 안에 표나 그림이 있거나 번호가 붙는 칸은 칸 밖의 것도 본다
        if id(sheet) not in looks:
            looks[id(sheet)] = sheet, (sha256(etree.tostring(sheet._header)).digest(), sheet._doubled, sheet.trace)
        key = (
            looks[id(sheet)][1],
            sheet.tab_stop,
            width,
            measure.cell_margins_of(cell, table),
            measure._size_protected(table),
            tuple(cell.items()),
            *(etree.tostring(node, with_tail=False) for node in cell if _local(node) != "cellAddr"),
        )
        used[key] = made = used.get(key) or _CELLS.get(key) or real(sheet, table, cell, width)
        return made

    measure._cell_row = row
    try:
        yield
        _CELLS.clear()
        _CELLS.update(used)
    finally:
        measure._cell_row = real


def _local(node) -> str:
    return node.tag.rsplit("}", 1)[-1] if isinstance(node.tag, str) else ""


def paragraphs(root) -> list:
    return [node for node in root.iter() if _local(node) == "p"]


def _cell_spots(table, spots: dict[int, str]) -> dict[tuple[int, int], str]:
    found = {}
    for row in table:
        if _local(row) != "tr":
            continue
        for cell in row:
            if _local(cell) != "tc":
                continue
            address = next((n for n in cell if _local(n) == "cellAddr"), None)
            body = next((n for n in cell if _local(n) == "subList"), None)
            first = next((n for n in body if _local(n) == "p"), None) if body is not None else None
            if address is not None and first is not None:
                found[int(address.get("rowAddr")), int(address.get("colAddr"))] = spots.get(id(first), "")
    return found


_BADGE = "한글에서 열면 쪽과 줄이 나뉘는 곳이나 일부 내용의 모양이 다를 수 있습니다"


def _covering(document, placed: list) -> bool:
    """종이나 쪽을 기준으로 놓은 개체를 글 앞에 놓인 것으로 볼 때 글과 겹치는지. 쪽을 셈하지 못하면 겹친다고 본다."""
    from hwpx.layout.pages import estimate_layout

    made = estimate_layout(document)
    if made.estimate.pages is None:
        return True
    home = {
        id(node): (n, i)
        for n, section in enumerate(document.sections)
        for i, p in enumerate(p for p in section.element if _local(p) == "p")
        for node in p.iter()
        if node in placed
    }
    lines = {(p.section, p.paragraph): p.lines for p in made.paragraphs}
    for node in placed:
        pos, size = node.find("{*}pos"), node.find("{*}sz")
        page = made.pages[lines[home[id(node)]][-1].position.page]
        paper = (0, 0, page.paper_width, page.paper_height)

        def span(side, away, rel, length, far):
            base = page.body if pos.get(rel) != "PAPER" else paper
            start, room, offset, long = base[side], base[side + 2], int(pos.get(away, 0)), int(size.get(length, 0))
            offset -= (offset >= 1 << 31) << 32
            align = pos.get(far)
            top = start + (
                room - offset - long
                if align in ("BOTTOM", "RIGHT")
                else (room - long) // 2 + offset
                if align == "CENTER"
                else offset
            )
            return top, top + long

        (left, right), (top, bottom) = (
            span(0, "horzOffset", "horzRelTo", "width", "horzAlign"),
            span(1, "vertOffset", "vertRelTo", "height", "vertAlign"),
        )
        for line in (
            line
            for own in lines.values()
            for line in own
            if line.position.page == page.page and (line.text or "").strip() and line.top is not None
        ):
            area = [a for a in page.column_areas if a.top <= line.top][-1]
            begin = (
                page.body[0]
                + (line.x or 0)
                + sum(area.widths[: line.position.column])
                + (sum(area.gaps[: line.position.column]) if area.gaps else area.gap * line.position.column)
            )
            if top < line.top + line.height and line.top < bottom and left < begin + line.width and begin < right:
                return True
    return False


@contextmanager
def _tagging():
    """미리보기 엔진의 줄 그리기 함수를 감싸 자리를 덧붙인다. 그린 모양은 바꾸지 않는다."""
    spots: dict[int, str] = {}
    keep: list = []  # id()를 쓰므로 그리는 동안 나무를 붙잡아 둔다
    saved = {
        name: getattr(engine, name)
        for name in (*_LINE_MAKERS, "_draw_engine_preview", "_positioned_table", "_page_numbering", "_engine_preview")
    }
    counted: list[int] = []  # 쪽마다 엔진이 센 쪽 번호

    def draw(document, *args, **kwargs):
        for number, section in enumerate(document.sections):
            for index, node in enumerate(paragraphs(section.element)):
                keep.append(node)
                spots[id(node)] = f"{number}.{index}"
        return saved["_draw_engine_preview"](document, *args, **kwargs)

    def preview(document, *args, **kwargs):
        """단이 바뀌는 구역에 종이나 쪽을 기준으로 놓은 개체(시험지 끝의 안내 상자)가 있으면 엔진이 쪽을 셈하지 못해 한 단으로 길게 그린다.
        그때는 그 개체를 글 앞에 놓인 것으로 보고 다시 그린다. 놓인 자리는 그대로고, 여기서 여는 문서는 그리는 데만 쓴다.
        그렇게 보면 글이 상자와 겹치는 문서는 글을 읽을 수 없으므로 엔진이 그리던 대로 둔다."""
        made = saved["_engine_preview"](document, *args, **kwargs)
        placed = (
            [
                node.getparent()
                for section in document.sections
                for node in section.element.iter("{*}pos")
                if node.get("vertRelTo") in ("PAPER", "PAGE")
                and node.getparent().get("textWrap") in ("TOP_AND_BOTTOM", "SQUARE")
            ]
            if made is None and document
            else []
        )
        for node in placed:
            node.set("textWrap", "IN_FRONT_OF_TEXT")
        return (
            saved["_engine_preview"](document, *args, **kwargs) if placed and not _covering(document, placed) else made
        )

    def numbering(*args, **kwargs):
        made = saved["_page_numbering"](*args, **kwargs)
        counted[:] = made.numbers
        return made

    def line_maker(original):
        def make(*args, **kwargs):
            made = original(*args, **kwargs)
            spot = next((spots[id(node)] for node in args[:2] if id(node) in spots), None)
            if not spot:
                return made
            markup = made[0] if isinstance(made, tuple) else made
            markup = re.sub("<(div|p) ", rf'<\1 data-spot="{spot}" ', markup, count=1)
            return (markup, *made[1:]) if isinstance(made, tuple) else markup

        return make

    def table(node, *args, **kwargs):
        markup = saved["_positioned_table"](node, *args, **kwargs)
        if markup is None:
            return None
        cells = _cell_spots(node, spots)

        def tag(match):
            spot = cells.get((int(match[1]), int(match[2])))
            return match[0] + (f' data-cell-spot="{spot}"' if spot else "")

        # 안쪽 표는 먼저 이 함수를 거쳐 이미 표시돼 있다.
        return re.sub(_CELL.pattern + r"(?! data-cell-spot)", tag, markup)

    engine._draw_engine_preview = draw
    engine._positioned_table = table
    engine._page_numbering = numbering
    engine._engine_preview = preview
    for name in _LINE_MAKERS:
        setattr(engine, name, line_maker(saved[name]))
    badges = getattr(engine, "_BADGES", {})  # 미리보기 위 딱지의 말을 교사가 읽을 말로 바꿔 둔다
    said = dict(badges)
    badges.update({kind: _BADGE for kind in said})
    try:
        yield counted
    finally:
        badges.update(said)
        for name, value in saved.items():
            setattr(engine, name, value)


# 미리보기 엔진이 개발자에게 하는 말과 표시(배치를 어림한 쪽의 딱지, 어림한 자리의 점선)는 교사에게 보이지 않는다.
# 한글이라면 그 쪽 안에 들어갈 내용이 넘친 자리는 숨기지 않고 쉬운 말로 알린다.
_PLAIN = """<style>
.hwpx-engine-page-status { display: none; }
[data-approx], .hwpx-engine-page[data-float-overflow=true] { outline: 0; }
.hwpx-engine-spill { background: #fff; border-top: 1px dashed #838b88; box-shadow: 0 0 0 1px #cfd4dc; }
.hwpx-engine-spill::before { color: #5a605d; background: none; content: '미리보기에서 쪽 아래로 이어진 내용입니다. 한글에서 배치를 확인해 주세요'; }
</style>"""


def render(data: bytes, title: str = "문서") -> str:
    with _LOCK, _widths(), _kept_cells(), _tagging() as counted:
        made = engine.render_layout_preview(data, title=html.escape(title)).html
    for index, number in enumerate(counted):  # 화면이 문서의 쪽 번호로 찾아가게 쪽마다 적어 둔다
        made = made.replace(
            f'<section id="hwpx-preview-page-{index + 1}" ',
            f'<section id="hwpx-preview-page-{index + 1}" data-number="{number}" ',
            1,
        )
    # 라이브러리가 개발자에게 하는 말이다. 문서가 깨진 것으로 보인다
    made = re.sub("⟦이어지는 (?:칸|문단)의 줄 위치 미확인⟧", "(앞쪽에서 이어지는 칸)", made)
    made = made.replace("</head>", _PLAIN + "</head>", 1)
    return re.sub(r"<script\b.*?</script>", "", made, flags=re.S | re.I)


def pages(data: bytes) -> dict:
    """쪽마다 찬 만큼과 맨 앞 글. 미리보기와 같은 셈(python-hwpx)을 쓴다."""
    from hwpx.layout.pages import estimate_layout

    with _LOCK, _widths():
        made = estimate_layout(data)
    if made.estimate.pages is None:
        return {
            "쪽 수": None,
            "까닭": "이 문서는 쪽을 어림할 수 없다. 교사에게 미리보기나 한글에서 쪽을 봐 달라고 한다.",
        }
    ends, first = {page.page: 0 for page in made.pages}, {}
    parts = [
        (line.position.page, line.position.column, line.top, line.height, line.text or "", (line.text or "").strip())
        for p in made.paragraphs
        for line in p.lines
    ]
    parts += [
        (
            row.page,
            row.column,
            row.top,
            row.height,
            " ".join(line.text for cell in row.cells for line in (cell.lines or cell.lines_with_tables) if line.text),
            True,
        )
        for table in made.tables
        for row in table.rows
    ]
    parts += [(o.page, o.column or 0, o.top, o.height, "[그림]", True) for o in made.objects if o.page is not None]
    for page, column, top, height, text, filled in parts:
        # 빈 줄은 찬 것으로 세지 않는다. 표는 글이 없어도 자리를 차지한다
        if top is not None and page in ends and filled:
            ends[page] = max(ends[page], top + (height or 0))
            if text.strip() and (page not in first or (column, top) < first[page][0]):
                first[page] = (column, top), text.strip()
    return {
        "쪽 수": made.estimate.pages,
        "쪽": [
            {
                "쪽": page.page + 1,
                "찬 만큼(%)": max(0, min(100, round(100 * (ends[page.page] - page.body[1]) / page.body[3]))),
                "첫 글": first.get(page.page, ((), ""))[1][:40],
            }
            for page in made.pages
        ],
    }


_MARKS = {"tab": "\t", "lineBreak": "\n", "nbSpace": "\u00a0", "fwSpace": "\u3000", "hyphen": "\u00ad"}


def _characters(node) -> str:
    out = [node.text or ""]
    for child in node:
        out += [_MARKS.get(_local(child), ""), child.tail or ""]
    return "".join(out)


def beside(node) -> str:
    """글 조각(hp:t) 안이 아니라 바로 옆에 적힌 탭과 줄바꿈. 한글이 아닌 프로그램이 만든 문서에 있다. python-hwpx의 paragraph.text와 같게 센다."""
    name = _local(node)
    return (
        "\t"
        if name == "tab" or name == "ctrl" and (node.get("id") or "").lower() == "tab"
        else "\n"
        if name == "lineBreak"
        else ""
    )


def own_text(node) -> str:
    """문단 자신의 글. 안에 든 표나 글상자의 글은 빼고 센다."""
    out = []
    for run in node:
        if _local(run) != "run":
            continue
        for text in run:
            out.append(_characters(text) if _local(text) == "t" else beside(text))
    return "".join(out)


def read(data: bytes) -> dict[str, str]:
    document = HwpxDocument.open(io.BytesIO(data))
    return {
        f"{number}.{index}": own_text(node)
        for number, section in enumerate(document.sections)
        for index, node in enumerate(paragraphs(section.element))
    }


def between(root, kind: str) -> list[tuple]:
    """변경 추적에서 넣은(insert) 글이나 지운(delete) 글이 적힌 곳마다 (요소, "text"나 "tail"). 끝 표시가 없으면 어디까지인지 모르므로 세지 않는다."""
    found, inside = [], None
    for node in root.iter():
        name = _local(node)
        if name == kind + "Begin":
            inside = []
        elif name == kind + "End":
            found += inside or []
            inside = None
        if inside is not None and name == "t":
            inside.append((node, "text"))
        elif inside is not None and _local(node.getparent()) == "t":
            inside.append((node, "tail"))
    return found


def revised(data: bytes) -> tuple[dict[str, str], dict[str, str], set[str]]:
    """자리마다 지금 글과, 변경 추적에서 고치기 전의 글. 그리고 메모인 자리."""
    roots = [section.element for section in HwpxDocument.open(io.BytesIO(data)).sections]
    memos = {
        f"{number}.{index}"
        for number, root in enumerate(roots)
        for index, node in enumerate(paragraphs(root))
        if any(_local(up) == "fieldBegin" and up.get("type") == "MEMO" for up in node.iterancestors())
    }

    def without(kind):
        found = {}
        for number, root in enumerate(map(deepcopy, roots)):
            for one, part in between(root, kind):
                setattr(one, part, "")
            found |= {f"{number}.{index}": own_text(node) for index, node in enumerate(paragraphs(root))}
        return found

    return without("delete"), without("insert"), memos


def tables(data: bytes, bare: bool = False) -> list[list[list]]:
    """표마다 줄과 칸을 "[자리] 글"로 준다. 빈칸도 자리가 나온다. 합친 칸에 덮인 곳은 "←"나 "↑"로 채워 열을 맞춘다. bare면 칸을 (자리, 글)의 목록으로 준다."""
    document, found = HwpxDocument.open(io.BytesIO(data)), []
    for number, section in enumerate(document.sections):
        nodes = paragraphs(section.element)  # id()를 쓰므로 붙잡아 둔다
        spot = {id(node): f"{number}.{index}" for index, node in enumerate(nodes)}
        for table in (node for node in section.element.iter() if _local(node) == "tbl"):
            cells = {}
            for row in (node for node in table if _local(node) == "tr"):
                for cell in (node for node in row if _local(node) == "tc"):
                    part = {_local(node): node for node in cell}
                    top, left = (int(part["cellAddr"].get(key)) for key in ("rowAddr", "colAddr"))
                    down, right = (
                        int(part["cellSpan"].get(key, 1)) if "cellSpan" in part else 1 for key in ("rowSpan", "colSpan")
                    )
                    for r in range(top, top + down):
                        for c in range(left, left + right):
                            cells[r, c] = "←" if c > left else "↑"
                    texts = [(spot[id(p)], own_text(p)) for p in part["subList"] if _local(p) == "p"]
                    cells[top, left] = texts if bare else " ".join(f"[{at}] {text}".strip() for at, text in texts)
            height, width = (max((at[i] for at in cells), default=-1) + 1 for i in (0, 1))
            found.append([[cells.get((r, c), "") for c in range(width)] for r in range(height)])
    return found
