"""워드 문서(docx). 첨부를 글로 바꾸고(read), 모양을 지키며 글만 바꾼다(change). 미리보기(show)는 그림까지 보인다."""

import base64
import re
import zipfile
from html import unescape
from urllib.parse import unquote

import cells as xlsx
from edit import EditError

PICTURE = "(그림이 있던 자리. 읽지 않았다.)"
MATH = "> 이 문서에는 수식이 있는데 읽지 않았다. 수식이 필요하면 교사에게 묻는다.\n\n"


CSS = """body { margin: 0; padding: 24px 32px; font: 15px/1.6 Pretendard, 'Malgun Gothic', sans-serif; color: #1c1b19; overflow-wrap: anywhere; word-break: keep-all; zoom: var(--grown, 1); }
main { max-width: 800px; margin: 0 auto; } .note { max-width: 800px; margin: 0 auto 24px; color: #5d5a55; font-size: 13px; }
p { margin: 0 0 8px; min-height: 1em; } table { border-collapse: collapse; margin: 8px 0 16px; } td, th { padding: 6px 10px; border: 1px solid #a9a59d; vertical-align: top; text-align: left; font-weight: inherit; } td > p:last-child, th > p:last-child { margin: 0; } img { max-width: 100%; height: auto; } a { color: inherit; }"""


def _page(path: str, picture) -> tuple[str, bool]:
    """본문을 마크다운으로. 표는 표로 남기고, 그림과 수식, 머리말은 읽지 않는다."""
    import mammoth

    try:
        with open(path, "rb") as file:
            page = mammoth.convert_to_html(file, convert_image=picture).value
        math = b"<m:oMath" in zipfile.ZipFile(path).read("word/document.xml")
    except (zipfile.BadZipFile, KeyError) as error:
        raise EditError("워드 문서를 읽지 못했습니다. 암호가 걸려 있으면 풀고, 워드에서 다시 저장해 주세요.") from error
    return re.sub(r"<input[^>]*>", lambda box: "☑" if "checked" in box[0] else "☐", page), math


def _picture(image) -> list:
    """문서 안에 든 그림만 보인다. 바깥에 이어 둔 그림은 mammoth가 열지 않고, 브라우저가 그리지 못하는 형식(emf 등)은 자리만 알린다."""
    import mammoth

    if image.content_type in ("image/png", "image/jpeg", "image/gif", "image/bmp", "image/webp"):
        try:
            with image.open() as file:
                return [
                    mammoth.html.element(
                        "img",
                        {
                            "alt": image.alt_text or "",
                            "src": f"data:{image.content_type};base64,{base64.b64encode(file.read()).decode('ascii')}",
                        },
                    )
                ]
        except (mammoth.docx.files.InvalidFileReferenceError, KeyError):
            pass
    return [mammoth.html.text("(여기서 보일 수 없는 그림)")]


def show(path: str) -> str:
    """미리보기로 보일 HTML. mammoth가 글을 모두 이스케이프하고 정해진 태그만 낸다. 문서에 적힌 주소만 걷어 낸다."""
    page, math = _page(path, _picture)
    note = "머리말과 쪽 나눔은 보이지 않고, 모양은 워드와 다를 수 있습니다." + (
        " 수식은 보이지 않습니다." if math else ""
    )
    page = re.sub(r'(<a\b[^>]*?) href="(?!#)[^"]*"', r"\1", page)
    return f'<!doctype html><html lang="ko"><meta charset="utf-8"><style>{CSS}</style><body><p class="note">{note}</p><main>{page}</main></body></html>'


def _square(page: str) -> str:
    """합친 칸에 덮인 자리를 hwpx_tables처럼 "↑"와 "←"로 채운다. 마크다운에는 합친 칸이 없어 그대로 옮기면 아랫줄의 값이 옆 열로 밀린다. 칸 안의 표는 글로 편다."""
    from bs4 import BeautifulSoup

    soup = BeautifulSoup(page, "html.parser")
    cells = lambda row: row.find_all(["td", "th"], recursive=False)
    for table in reversed(soup.find_all("table")):  # 안쪽 표부터
        if table.find_parent("table"):
            for block in table.find_all(re.compile("^(?:p|li|h[1-6])$")):  # 글자 모양이 갈린 말 사이는 띄우지 않는다
                block.append(" ")
            table.replace_with(
                " / ".join(", ".join(cell.get_text().strip() for cell in cells(row)) for row in table.find_all("tr"))
            )
            continue
        covered = {}
        for r, row in enumerate(table.find_all("tr")):
            c = 0
            for cell in [*cells(row), None]:
                while (r, c) in covered:
                    filler = soup.new_tag("td", string=covered[r, c])
                    cell.insert_before(filler) if cell else row.append(filler)
                    c += 1
                if cell:
                    down, right = (int(cell.attrs.pop(name, 1)) for name in ("rowspan", "colspan"))
                    covered |= {(r + i, c + n): "←" if n else "↑" for i in range(down) for n in range(right) if i or n}
                    c += 1
    return str(soup)


def read(path: str) -> str:
    import mammoth
    from markdownify import markdownify

    page, math = _page(path, lambda _: [mammoth.html.text(PICTURE)])
    # 굵은 글씨 표시가 이름이나 번호에 붙으면 가리지 못한다.
    text = markdownify(
        _square(page),
        strip=["strong", "em", "s", "a"],
        heading_style="ATX",
        table_infer_header=True,
        escape_underscores=False,
        escape_asterisks=False,
    ).strip()
    if not re.search(r"\w", text.replace(PICTURE, "")):
        raise EditError("읽을 수 있는 글자를 찾지 못했습니다.")
    return (MATH if math else "") + text + "\n"


def given(path: str) -> str:
    """교사가 넣은 워드의 글. 원본의 사본도 함께 놓으므로, 본문 밖의 글도 확인 창에서 보이게 뒤에 붙인다."""
    text = read(path)
    try:
        with open(path, "rb") as file:
            lines = extract(file.read())[0]
    except EditError:  # 본문은 읽었으니 글로만 놓는다
        return text
    rest, old = [line.strip() for line in dict.fromkeys(lines) if line.strip() and line.strip() not in text], _old(path)
    listed = lambda title, lines: f"\n{title}\n\n" + "".join(f"- {line}\n" for line in lines) if lines else ""
    return (
        text
        + listed("본문 밖의 글(머리말, 꼬리말, 각주, 메모, 그림 설명)", [line for line in rest if line not in old])
        + listed(
            "변경 추적에 남은, 지우거나 고치기 전의 글(지금 문서의 내용이 아니다)",
            [line for line in rest if line in old],
        )
    )


def _old(path: str) -> set[str]:
    """변경 추적에만 남고 지금 문서에는 없는 문단의 글."""
    with open(path, "rb") as file:
        nodes = [
            node
            for name, part in xlsx._parts(file.read()).items()
            if BODY.match(name) and name.lower().endswith(".xml")
            for node in xlsx._xml(part).iter(W + "p")
        ]
    now, before = (
        {_text(pieces).strip() for node in nodes for pieces in _views(node, [skip])}
        for skip in (("지움", "필드"), ("넣음", "필드"))
    )
    return before - now


# ── 이름 바꾸기 ──────────────────────────────────────────────────────────────

W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
BODY = re.compile(r"(?:word|customXml)/.+\.(?:xml|rels)$", re.I)
# 글꼴과 모양 이름뿐이라 여기서 이름을 새로 찾지 않는다. 아는 이름은 여기서도 바뀐다(_zip_texts)
SETTINGS = re.compile(r"word/(?:styles\w*|fontTable|numbering|webSettings|theme/[^/]+)\.xml$", re.I)
WORDS, FIELDS = (W + "t", xlsx.DRAW + "t"), (W + "instrText", W + "delInstrText")
BREAKS = {W + "tab", W + "br", W + "cr", W + "ptab", xlsx.DRAW + "br"}
GONE, NEW = {W + "del", W + "moveFrom"}, {W + "ins", W + "moveTo"}


def _views(paragraph, skips=None) -> list[list]:
    """문단에서 이어 읽을 글 조각의 묶음. 이름은 글자 모양이 바뀌거나 철자 검사가 지나간 자리에서 여러 조각으로 갈린다.
    바뀐 내용 추적이 있으면 고친 뒤의 글과 고치기 전의 글을 따로 읽는다. 글상자 속 문단은 제 차례에 따로 본다."""
    found = []  # (조각 또는 None(탭과 줄바꿈), 자리)

    def walk(node, state):
        for child in node:
            tag = child.tag
            if tag in (paragraph.tag, W + "p", xlsx.DRAW + "p", W + "pPr", W + "rPr"):
                continue
            now = "지움" if tag in GONE else "넣음" if tag in NEW else state
            if tag in WORDS:
                found.append((child, now))
            elif tag == W + "delText":
                found.append((child, "지움"))
            elif tag in FIELDS:
                found.append((child, "필드"))
            elif tag in BREAKS:
                found.append((None, ""))
            else:
                walk(child, now)

    walk(paragraph, "")
    states = {state for _, state in found}
    skips = skips or [("지움", "필드")] + [("넣음", "필드")] * bool(states & {"지움", "넣음"}) + [
        ("", "지움", "넣음")
    ] * ("필드" in states)
    out = []
    for skip in skips:
        out.append([])
        for piece, state in found:
            if piece is None:
                out.append([])
            elif state not in skip:
                out[-1].append(piece)
    return [pieces for pieces in out if pieces]


def _text(pieces) -> str:
    return "".join(piece.text or "" for piece in pieces)


def change(data: bytes, change) -> bytes:
    """본문, 표, 머리말과 꼬리말, 각주, 메모, 글상자, 차트의 글을 문단으로 이어 보며 바꾼다. 속성에 적힌 글은 privacy._zip_texts가 바꾼다."""
    parts = xlsx._parts(data)
    for name, part in parts.items():
        if not BODY.match(name) or not name.lower().endswith(".xml"):
            continue
        root, touched = xlsx._xml(part), False
        for paragraph in root.iter(W + "p", xlsx.DRAW + "p"):
            for pieces in _views(paragraph):
                text, new = _text(pieces), change(_text(pieces))
                if new == text:
                    continue
                made = [change(piece.text or "") for piece in pieces]
                if "".join(made) != new:
                    made = xlsx.share([piece.text or "" for piece in pieces], new)
                for piece, word in zip(pieces, made):
                    piece.text, touched = word, True
                    if word != word.strip() and piece.tag.startswith(W):
                        piece.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        if touched:
            parts[name] = xlsx._bytes(root)
    return xlsx._pack(parts)


def _row(row) -> list[str]:
    """표 한 줄의 칸. 옆으로 합친 칸은 빈칸으로 채워 머리글과 열을 맞춘다."""
    cells = []
    for cell in row.iter(W + "tc"):
        if next(cell.iterancestors(W + "tr")) is not row:
            continue
        texts = [
            "".join(t.text or "" for t in p.iter(*WORDS) if not any(up.tag in GONE for up in t.iterancestors()))
            for p in cell.iterchildren(W + "p")
        ]
        wide = cell.find(f"{W}tcPr/{W}gridSpan")
        cells += ["\n".join(texts).strip()] + [""] * (int(wide.get(W + "val")) - 1 if wide is not None else 0)
    return cells


def extract(data: bytes) -> tuple[list[str], list[list[list]]]:
    """문서의 글과 표. 문단으로 잡히지 않는 글(메모를 쓴 사람, 그림 설명, 링크, 숨은 자료)도 함께 준다."""
    lines, tables, more, found = [], [], [], False
    for name, part in xlsx._parts(data).items():
        if not BODY.match(name) or SETTINGS.match(name):
            continue
        root = xlsx._xml(part)
        for node in root.iter(xlsx.etree.Element):
            kind = xlsx.etree.QName(node).localname
            if node.tag in (W + "p", xlsx.DRAW + "p"):
                found = True
                lines += map(_text, _views(node))
            elif node.tag == W + "tbl":
                tables.append([_row(row) for row in node.iter(W + "tr") if next(row.iterancestors(W + "tbl")) is node])
            elif kind != "t" and node.tag not in (W + "delText", *FIELDS) and re.search("[^\\W\\d_]", node.text or ""):
                more.append(node.text)
            for key, value in node.items():
                if key == W + "author":
                    more.append("작성자: " + value)
                elif kind in ("listItem", "listEntry") and re.search(r"\d{4}", value):  # 고르기 목록에 적힌 학번
                    more.append(value)
                elif kind != "rFonts" and re.search(
                    r"[가-힣@]|\d-\d{3,4}-\d{4}(?![\w-])|^tel:", shown := unquote(unescape(value))
                ):  # 주소는 퍼센트로 적힌 글자를 풀어 읽는다
                    more.append(shown)
    if not found:  # 다른 이름 공간으로 적은 문서(엄격한 OOXML)는 글을 놓친 채 지나가면 안 된다
        raise EditError("워드 문서를 읽지 못했습니다. 워드에서 docx로 다시 저장해 주세요.")
    return lines + [text for text in dict.fromkeys(more) if text.strip()], tables
