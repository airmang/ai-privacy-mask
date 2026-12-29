"""글자가 든 PDF를 글로 옮긴다. 가리는 일은 옮긴 글에 한다. PDF 자체는 고쳐 쓰지 않는다.

PDF에는 줄이 저절로 바뀐 것인지 새로 적은 것인지가 없어 모양으로 정한다. 가리개는 '김민'만 보고도 이름이라고 답하므로 먼저 묻지 않고,
모양대로 읽으면 이름이나 번호가 통째로 드러나는 자리만 가리개의 답으로 뒤집는다.
"""

from itertools import pairwise
import logging
import re
from statistics import median
from unicodedata import normalize

import pdfplumber
from pdfplumber.table import merge_edges
from pdfplumber.utils import cluster_objects

logging.getLogger("pdfminer").setLevel(logging.ERROR)  # 글꼴에 적힌 값이 조금 어긋날 때마다 화면에 적는다
# 글꼴에 어느 글자인지 적혀 있지 않은 것
LOST = re.compile(r"\(cid:\d+\)|\ufffd")
# 크롬으로 인쇄한 것 따위는 빈칸을 이런 글자로 적기도 한다
BLANK = re.compile(r"[\x00-\x1f\xa0]")
ITEM = re.compile(r"[□■○●◦ㅇ◇◆▪▫•·∙※▶▷☞①-⑳]|[-–*] |(?:\d{1,2}|[가-하])[.)] ")


def runs(chars):
    """같은 줄에서 이어 적은 글. 넓게 벌어진 곳(줄 없는 표의 칸, 두 단)은 나눈다."""
    out = []
    for row, line in enumerate(cluster_objects(chars, lambda c: -c["matrix"][5], 2)):
        for char in sorted(line, key=lambda c: c["x0"]):
            gap = char["x0"] - out[-1]["x1"] if out and out[-1]["row"] == row else None
            if gap is None or gap > char["size"]:
                out.append(
                    {
                        "row": row,
                        "text": "",
                        "size": char["size"],
                        **{k: char[k] for k in ("x0", "x1", "top", "bottom")},
                    }
                )
            elif gap > 0.3 * char["size"] and not out[-1]["text"].endswith(" "):
                out[-1]["text"] += " "
            out[-1]["text"] += BLANK.sub(" ", LOST.sub("□", char["text"]))
            out[-1]["x1"] = max(out[-1]["x1"], char["x1"])
    return [run for run in out if run["text"].strip()]


# 갈린 자리. (이으면, 안 이으면, 모양으로 짐작한 것)
CUTS = {"\ufdd0": ("", "\n", 0), "\ufdd1": ("", "\n", 1), "\ufdd2": ("", "<br>", 0), "\ufdd3": ("", "<br>", 1)}
CUT = re.compile("[\ufdd0-\ufdd3]")
MARK = re.compile(r"\[[가-힣A-Za-z ]+\d+\]")


def joined(lines, right, cell=False):
    """줄을 잇는다. 오른쪽 끝(right)까지 다음 줄의 첫 낱말이 들어갈 자리가 없던 줄은 저절로 바뀐 것으로 짐작한다.
    한글과 리브레오피스는 낱말 사이에서 바뀐 줄의 끝에 빈칸을 남긴다. 빈칸이 없으면 낱말 가운데서 갈린 것일 수 있어 CUTS로 적어 둔다."""
    text = lines[0]["text"] if lines else ""
    for before, after in pairwise(lines):
        size, said, then = after["size"], before["text"].strip(), after["text"].strip()
        word = len(then.split()[0]) if before["text"].endswith(" ") else 1
        full = before["x1"] + word * (after["x1"] - after["x0"]) / len(after["text"]) > right - 0.3 * size
        apart = not full or cell and 2 < len(said) < 8 or after["top"] - before["bottom"] > 1.2 * size
        apart = bool(apart or ITEM.match(then))
        if before["row"] == after["row"]:
            text += "\t"
        elif not before["text"].endswith(" "):
            text += "\ufdd0\ufdd1\ufdd2\ufdd3"[2 * cell + apart]
        elif apart:
            text = text.rstrip() + ("<br>" if cell else "\n")
        text += after["text"]
    return text.strip()


def settle(text, ask):
    """갈린 자리를 정한다. ask는 글을 가려 돌려준다."""

    def hidden(which):
        """한쪽으로만 읽은 글에서 가려진 곳과, 갈린 자리마다 그 앞뒤."""
        at, places, plain = 0, [], ""
        for piece in re.split(f"({CUT.pattern})", text):
            if piece in CUTS:
                places.append((at, at + len(CUTS[piece][which])))
                piece = CUTS[piece][which]
            plain, at = plain + piece, at + len(piece)
        spans, at = [], 0
        for n, kept in enumerate(MARK.split(ask(plain))):
            if (found := plain.find(kept, at)) < 0:
                break
            if n:
                spans.append((at, found))
            at = found + len(kept)
        else:
            spans += [(at, len(plain))] if at < len(plain) else []
        inside = [False] * (len(plain) + 1)
        for a, b in spans:
            inside[a:b] = [True] * (b - a)
        return [(a > 0 and inside[a - 1], b > a and inside[a], inside[b]) for a, b in places]

    guess = [CUTS[m[0]][2] for m in CUT.finditer(text)]
    if guess and ask:
        for n, (one, two) in enumerate(zip(hidden(0), hidden(1))):
            # 모양대로 읽으면 앞뒤가 모두 드러나는데 달리 읽으면 모두 가려질 때만 뒤집는다
            mine, other = (two, one) if guess[n] else (one, two)
            if not mine[0] and not mine[2] and other[0] and other[2]:
                guess[n] = not guess[n]
    choice = iter(guess)
    return CUT.sub(lambda m: CUTS[m[0]][next(choice)], text)


def columns(runs, page):
    """두 단으로 적은 쪽이면 위의 제목, 왼쪽, 오른쪽, 아래의 차례를 정한다. 줄 없는 표와는 글이 단을 채우는지로 가른다."""
    middle = page.bbox[0] + page.width / 2
    sides = [[r for r in runs if r["x1"] <= middle + 5], [r for r in runs if r["x0"] >= middle - 5]]
    if any(len(s) < 5 or median(r["x1"] - r["x0"] for r in s) < 0.25 * page.width for s in sides):
        return lambda item: 0
    start = min(r["top"] for side in sides for r in side)
    return lambda item: (
        1 if item["x1"] <= middle + 5 else 2 if item["x0"] >= middle - 5 else 0 if item["top"] <= start else 3
    )


def held(char, box):
    """글자의 가운데가 그 칸 안인지."""
    x, y = (char["x0"] + char["x1"]) / 2, (char["top"] + char["bottom"]) / 2
    return box[0] <= x < box[2] and box[1] <= y < box[3]


def grid(table, chars):
    """표를 |로 적을 줄들. 합친 칸은 첫 자리에만 값을 둔다. 어느 칸에도 들지 않은 글자는 chars에 남긴다."""

    def cell(box):
        if not box:
            return ""
        inside = [c for c in chars if held(c, box)]
        chars[:] = [c for c in chars if not held(c, box)]
        return re.sub(r"\s+", " ", joined(runs(inside), box[2] - 5, cell=True)).replace("|", "&#124;")

    rows = [[cell(box) for box in row.cells] for row in table.rows]
    return [row + [""] * (max(map(len, rows)) - len(row)) for row in rows]


def within(inner, outer):
    return (
        inner[0] >= outer[0] - 1 and inner[1] >= outer[1] - 1 and inner[2] <= outer[2] + 1 and inner[3] <= outer[3] + 1
    )


def find(page):
    """표. 바깥 세로줄을 지운 표는 가로줄의 양 끝에 세로줄이 있는 것으로 본다. 그러지 않으면 첫 열과 끝 열이 떨어져 나간다."""
    edges = merge_edges([e for e in page.edges if e["orientation"]], 3, 3, 3, 3)  # 빗금은 뺀다
    across = [e for e in edges if e["orientation"] == "h"]
    sides = []
    for line in edges:
        if line["orientation"] == "v":
            met = [
                e
                for e in across
                if e["x0"] - 3 <= line["x0"] <= e["x1"] + 3 and line["top"] - 3 <= e["top"] <= line["bottom"] + 3
            ]
            ends = {min(e["x0"] for e in met), max(e["x1"] for e in met)} if len(met) > 1 else ()
            sides += [{**line, "x0": x, "x1": x} for x in ends if abs(x - line["x0"]) > 5]
    found = [t for t in page.find_tables({"explicit_vertical_lines": sides}) if len(t.cells) > 1]
    # 다른 표를 품은 틀은 표로 보지 않는다. 안의 표를 두 번 적게 된다
    return [t for t in found if not any(o is not t and within(o.bbox, t.bbox) for o in found)]


def leaf(page, last):
    """한 쪽의 글과, 다음 쪽으로 이어질 수 있는 마지막 표(머리글, 열의 너비)."""
    page = page.dedupe_chars()  # 굵은 글씨를 두 번 겹쳐 찍은 PDF에서는 '김김민민준준'이 된다
    tables, rest = find(page), [c for c in page.chars if c["upright"]]
    grids = {}
    for table in tables:
        part = [c for c in rest if held(c, table.bbox)]
        rest = [c for c in rest if not held(c, table.bbox)]
        grids[id(table)] = grid(table, part)
        rest += part
    lines = runs(rest)
    place = columns(lines, page)
    tops = {}
    for r in lines:  # 같은 줄의 조각은 높이가 조금 달라도 왼쪽부터 읽는다
        tops.setdefault(r["row"], r["top"])
    items = [(place(r), tops[r["row"]], r["x0"], r) for r in lines]
    for table in tables:
        x0, top, x1, _ = table.bbox
        items.append((place({"x0": x0, "top": top, "x1": x1}), top, x0, table))
    items.sort(key=lambda i: i[:3])
    blocks, block, side = [], [], None

    def flush():
        if block:
            # 짧은 줄만 쌓인 쪽에서는 이름을 줄줄이 적은 것일 수 있어, 글의 너비를 반 쪽보다 좁게 보지 않는다
            same = [r for r in lines if place(r) == side]
            least = min(r["x0"] for r in same) + page.width * (0.25 if side in (1, 2) else 0.5)
            blocks.append(joined(block, max(least, *(r["x1"] for r in same))))
            block.clear()

    at = [n for n, item in enumerate(items) if not isinstance(item[3], dict)]
    for n, (where, _, _, item) in enumerate(items):
        if where != side or not isinstance(item, dict):
            flush()
        side = where
        if isinstance(item, dict):
            block.append(item)
            continue
        rows, widths = grids[id(item)], sorted({x - item.bbox[0] for cell in item.cells for x in (cell[0], cell[2])})
        widths = [b - a for a, b in pairwise(widths) if b - a > 3]
        head = rows[0]
        # 앞쪽의 마지막 표에서 이어진 것일 수 있다. 머리글('성명')이 없으면 가리개가 그 열을 모른다
        if last and n == at[0] and len(last[0]) == len(head) and len(last[1]) == len(widths):
            if all(abs(a - b) <= 3 for a, b in zip(last[1], widths)) and head != last[0]:
                head = last[0]
                rows.insert(0, head)
                blocks.append("(아래 표의 첫 줄은 앞쪽 표의 첫 줄을 되풀이해 적은 것이다.)")
        last = (head, widths)
        rows = ["| " + " | ".join(row) + " |" for row in rows]
        blocks.append("\n".join([rows[0], "|" + " --- |" * len(head), *rows[1:]]))
    flush()
    if turned := page.filter(lambda o: o["object_type"] == "char" and not o["upright"]).extract_text():
        blocks.append(turned)
    return "\n\n".join(blocks), last if tables else None


def read(path, ask=None):
    """(마크다운, 글을 읽지 못한 쪽, 글자 몇 개를 읽지 못한 쪽, 모두 몇 쪽). 스캔한 쪽과 글꼴이 깨진 쪽은 읽지 못한다."""
    out, blank, poor, last = [], [], [], None
    with pdfplumber.open(path) as pdf:
        for number, page in enumerate(pdf.pages, 1):
            text = "".join(c["text"] for c in page.chars)
            words, lost = len(re.sub(r"\s", "", BLANK.sub("", LOST.sub("", text)))), len(LOST.findall(text))
            drawn = sum((i["x1"] - i["x0"]) * (i["bottom"] - i["top"]) for i in page.images) / page.width / page.height
            if lost * 5 > words or words < 20 and drawn > 0.4 or not words:
                blank.append(number)
                body, last = "(이 쪽은 글자가 없는 그림이거나 글꼴이 깨져 읽지 못했다.)", None
            else:
                body, last = leaf(page, last)
                if lost:
                    poor.append(number)
                if drawn > 0.1:
                    body += "\n\n(이 쪽에 있는 그림과 그 속의 글은 옮기지 못했다.)"
            out.append(f"## {number}쪽\n\n{body}\n")
            page.close()  # 쪽마다 읽은 것을 버리지 않으면 긴 문서에서 메모리가 모자란다
    return settle(normalize("NFC", "\n".join(out)), ask), blank, poor, len(out)
