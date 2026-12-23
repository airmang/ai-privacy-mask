"""한글 문서를 미리보기 HTML로 그리고, 보이는 줄과 표 칸마다 원본 문단의 자리를 적는다.

자리(spot)는 "구역번호.문단번호"다. 문단번호는 그 구역 XML에 나오는 hp:p의 순서이고
표 칸과 글상자 속 문단도 함께 센다. 같은 규칙으로 원본 파일에서 문단을 되찾는다.
"""
from __future__ import annotations

import html
import io
import re
from contextlib import contextmanager
from threading import RLock

from hwpx import HwpxDocument
from hwpx_automation.preview import layout_preview as engine

_LOCK = RLock()
_LINE_MAKERS = ("_engine_line", "_positioned_cell_line", "_cell_line_markup")
_CELL = re.compile(r'<div class="hwpx-engine-cell" data-engine-row="(\d+)" data-engine-column="(\d+)"')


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


@contextmanager
def _tagging():
    """미리보기 엔진의 줄 그리기 함수를 감싸 자리를 덧붙인다. 그린 모양은 바꾸지 않는다."""
    spots: dict[int, str] = {}
    keep: list = []  # id()를 쓰므로 그리는 동안 나무를 붙잡아 둔다
    saved = {name: getattr(engine, name) for name in (*_LINE_MAKERS, "_draw_engine_preview", "_positioned_table", "_page_numbering")}
    counted: list[int] = []  # 쪽마다 엔진이 센 쪽 번호

    def draw(document, *args, **kwargs):
        for number, section in enumerate(document.sections):
            for index, node in enumerate(paragraphs(section.element)):
                keep.append(node)
                spots[id(node)] = f"{number}.{index}"
        return saved["_draw_engine_preview"](document, *args, **kwargs)

    def numbering(*args, **kwargs):
        made = saved["_page_numbering"](*args, **kwargs)
        counted[:] = made.numbers
        return made

    def line_maker(original):
        def make(line, paragraph, *args, **kwargs):
            made = original(line, paragraph, *args, **kwargs)
            spot = spots.get(id(paragraph))
            if not spot:
                return made
            markup = made[0] if isinstance(made, tuple) else made
            markup = markup.replace("<div ", f'<div data-spot="{spot}" ', 1)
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
        return re.sub(_CELL.pattern + r'(?! data-cell-spot)', tag, markup)

    engine._draw_engine_preview = draw
    engine._positioned_table = table
    engine._page_numbering = numbering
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
    with _LOCK, _tagging() as counted:
        made = engine.render_layout_preview(data, title=html.escape(title)).html
    for index, number in enumerate(counted):  # 화면이 문서의 쪽 번호로 찾아가게 쪽마다 적어 둔다
        made = made.replace(f'<section id="hwpx-preview-page-{index + 1}" ', f'<section id="hwpx-preview-page-{index + 1}" data-number="{number}" ', 1)
    made = made.replace("</head>", _PLAIN + "</head>", 1)
    return re.sub(r"<script\b.*?</script>", "", made, flags=re.S | re.I)


_MARKS = {"tab": "\t", "lineBreak": "\n", "nbSpace": "\u00a0", "fwSpace": "\u3000", "hyphen": "\u00ad"}


def _characters(node) -> str:
    out = [node.text or ""]
    for child in node:
        out += [_MARKS.get(_local(child), ""), child.tail or ""]
    return "".join(out)


def beside(node) -> str:
    """글 조각(hp:t) 안이 아니라 바로 옆에 적힌 탭과 줄바꿈. 한글이 아닌 프로그램이 만든 문서에 있다. python-hwpx의 paragraph.text와 같게 센다."""
    name = _local(node)
    return "\t" if name == "tab" or name == "ctrl" and (node.get("id") or "").lower() == "tab" else "\n" if name == "lineBreak" else ""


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


def tables(data: bytes) -> list[list[list[str]]]:
    """표마다 줄과 칸을 "[자리] 글"로 준다. 빈칸도 자리가 나온다. 합친 칸에 덮인 곳은 "←"나 "↑"로 채워 열을 맞춘다."""
    document, found = HwpxDocument.open(io.BytesIO(data)), []
    for number, section in enumerate(document.sections):
        nodes = paragraphs(section.element)  # id()를 쓰므로 붙잡아 둔다
        spot = {id(node): f"[{number}.{index}]" for index, node in enumerate(nodes)}
        for table in (node for node in section.element.iter() if _local(node) == "tbl"):
            cells = {}
            for row in (node for node in table if _local(node) == "tr"):
                for cell in (node for node in row if _local(node) == "tc"):
                    part = {_local(node): node for node in cell}
                    top, left = (int(part["cellAddr"].get(key)) for key in ("rowAddr", "colAddr"))
                    down, right = (int(part["cellSpan"].get(key, 1)) if "cellSpan" in part else 1 for key in ("rowSpan", "colSpan"))
                    for r in range(top, top + down):
                        for c in range(left, left + right):
                            cells[r, c] = "←" if c > left else "↑"
                    cells[top, left] = " ".join(f"{spot[id(p)]} {own_text(p)}".strip() for p in part["subList"] if _local(p) == "p")
            height, width = (max((at[i] for at in cells), default=-1) + 1 for i in (0, 1))
            found.append([[cells.get((r, c), "") for c in range(width)] for r in range(height)])
    return found
