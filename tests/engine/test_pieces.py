"""서식이나 줄바꿈으로 조각난 값이 가린 사본에 남지 않는지. 남은 것은 가리개의 읽기 길을 거치지 않고 압축을 풀어 직접 본다.

따로 까는 묶음(aegis/package)에도 그대로 옮겨 돌린다. 자료는 모두 지어낸 것이다."""

import io
import os
import re
import subprocess
import sys
import zipfile

import pytest
from hwpx.document import HwpxDocument
from openpyxl import Workbook
from pptx import Presentation
from pptx.util import Inches

try:
    import ai_privacy_mask

    sys.path.insert(0, os.path.dirname(ai_privacy_mask.__file__))
except ImportError:  # 아테나의 저장소에서는 바로 옆에 있다
    pass
import privacy

W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
WORD = "application/vnd.openxmlformats-officedocument.wordprocessingml"
OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PACKAGE = "http://schemas.openxmlformats.org/package/2006"
HP = 'xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph"'
A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
FRONT, BACK = "표도윤 연락처 010-9473-", "2816 저녁에 전화"
BR = "<w:r><w:br/></w:r>"


def run(text: str, more: str = "") -> str:
    return f'<w:r>{more}<w:t xml:space="preserve">{text}</w:t></w:r>'


def make(path, body: str, header: str = ""):
    """본문과 머리말만 있는 워드 문서"""
    parts = {
        "[Content_Types].xml": f'<Types xmlns="{PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="{WORD}.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="{WORD}.header+xml"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="r1" Type="{OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>',
        "word/_rels/document.xml.rels": f'<Relationships xmlns="{PACKAGE}/relationships"><Relationship Id="h1" Type="{OFFICE}/header" Target="header1.xml"/></Relationships>',
        "word/document.xml": f'<w:document {W} xmlns:r="{OFFICE}"><w:body>{body}<w:sectPr><w:headerReference w:type="default" r:id="h1"/></w:sectPr></w:body></w:document>',
        "word/header1.xml": f"<w:hdr {W}>{header or '<w:p/>'}</w:hdr>",
    }
    with zipfile.ZipFile(path, "w") as file:
        for name, part in parts.items():
            file.writestr(name, part)
    return path


def trip(folder, source, hide=()):
    """가려서 놓고, 그 사본을 되돌린다."""
    book, desk = str(folder / "이름표.json"), folder / "desk"
    out = privacy.send(book, True, {}, [{"path": str(source), "name": source.name, "folder": str(desk)}], hide=hide)
    copy, back = desk / out["files"][0]["name"], folder / f"되돌림{source.suffix}"
    privacy.receive(book, {}, [{"path": str(copy), "target": str(back)}])
    return copy, back


def left(path) -> str:
    """조각의 글만 이어 붙인 것"""
    with zipfile.ZipFile(path) as file:
        parts = [file.read(name) for name in file.namelist()]
    return "\n".join(re.sub(r"<[^>]*>", "", part.decode("utf-8", "replace")) for part in parts)


def added(path, name: str, part: str):
    """한글 문서에 조각 하나를 더한다."""
    made = io.BytesIO(HwpxDocument.new().to_bytes())
    with zipfile.ZipFile(made, "a") as file:
        file.writestr(name, part)
    path.write_bytes(made.getvalue())
    return path


def hwpx(path, inside: str):
    """본문의 첫 문단에 글을 넣은 한글 문서"""
    document = HwpxDocument.new()
    document.add_paragraph("여기")
    with zipfile.ZipFile(io.BytesIO(document.to_bytes())) as old, zipfile.ZipFile(path, "w") as new:
        for info in old.infolist():
            new.writestr(info, old.read(info).replace("여기".encode(), inside.encode()))
    return path


def drawing(between: str) -> str:
    return f"<a:p><a:r><a:t>{FRONT}</a:t></a:r>{between}<a:r><a:rPr b='1'/><a:t>{BACK}</a:t></a:r></a:p>"


def chart(between: str) -> str:
    return f"<c:chartSpace {A} {C}><c:chart><c:title><c:tx><c:rich>{drawing(between)}</c:rich></c:tx></c:title></c:chart></c:chartSpace>"


def master(between: str) -> str:
    return (
        f'<masterPage {HP}><hp:subList><hp:p><hp:run charPrIDRef="0"><hp:t>{FRONT}</hp:t></hp:run>'
        f'<hp:run charPrIDRef="1"><hp:t>{between}{BACK}</hp:t></hp:run></hp:p></hp:subList></masterPage>'
    )


def deck(path, layout: bool, table: bool = False, text: str = FRONT + "\v" + BACK):
    made = Presentation()
    slide = made.slides.add_slide(made.slide_layouts[6])
    box = (made.slide_layouts[6] if layout else slide).shapes
    if table:
        frame = box.add_table(1, 1, 0, 0, Inches(3), Inches(1)).table.cell(0, 0).text_frame
    elif layout:
        frame = slide.shapes.add_textbox(0, 0, Inches(3), Inches(1)).text_frame
    else:
        frame = box.add_textbox(0, 0, Inches(3), Inches(1)).text_frame
    frame.text = text
    if layout:
        box._spTree.append(frame._parent._element)
    made.save(path)
    return path


def book(path, between: str):
    """도형 하나를 가진 엑셀. 도형은 openpyxl이 읽지 않으므로 조각만 더한다."""
    made, sheet = Workbook(), io.BytesIO()
    made.active["A1"] = "안내"
    made.save(sheet)
    with zipfile.ZipFile(sheet, "a") as file:
        file.writestr("xl/drawings/drawing1.xml", f"<wsDr {A}>{drawing(between)}</wsDr>")
    path.write_bytes(sheet.getvalue())
    return path


def cell(path):
    made = Workbook()
    made.active["A1"] = FRONT + "\n" + BACK
    made.save(path)
    return path


PLACES = {
    "한글 바탕쪽, 글자 모양": lambda d: added(d / "a.hwpx", "Contents/masterpage0.xml", master("")),
    "한글 바탕쪽, 줄바꿈": lambda d: added(d / "a.hwpx", "Contents/masterpage0.xml", master("<hp:lineBreak/>")),
    "한글 차트, 글자 모양": lambda d: added(d / "a.hwpx", "Chart/chart1.xml", chart("")),
    "한글 차트, 줄바꿈": lambda d: added(d / "a.hwpx", "Chart/chart1.xml", chart("<a:br/>")),
    "한글 본문, 줄바꿈": lambda d: hwpx(d / "a.hwpx", f"{FRONT}<hp:lineBreak/>{BACK}"),
    "워드 본문, 줄바꿈": lambda d: make(d / "a.docx", f"<w:p>{run(FRONT)}{BR}{run(BACK)}</w:p>"),
    "워드 머리말, 줄바꿈": lambda d: make(
        d / "a.docx", f"<w:p>{run('안내')}</w:p>", header=f"<w:p>{run(FRONT)}{BR}{run(BACK)}</w:p>"
    ),
    "워드 표, 줄바꿈": lambda d: make(
        d / "a.docx", f"<w:tbl><w:tr><w:tc><w:p>{run(FRONT)}{BR}{run(BACK)}</w:p></w:tc></w:tr></w:tbl>"
    ),
    "발표 자료, 줄바꿈": lambda d: deck(d / "a.pptx", False),
    "발표 자료 표, 줄바꿈": lambda d: deck(d / "a.pptx", False, True),
    "발표 자료 틀, 줄바꿈": lambda d: deck(d / "a.pptx", True),
    "엑셀 도형, 글자 모양": lambda d: book(d / "a.xlsx", ""),
    "엑셀 도형, 줄바꿈": lambda d: book(d / "a.xlsx", "<a:br/>"),
    "엑셀 칸, 줄바꿈": lambda d: cell(d / "a.xlsx"),
}


@pytest.mark.parametrize("place", PLACES)
def test_조각난_전화번호가_사본에_남지_않는다(tmp_path, place):
    source = PLACES[place](tmp_path)
    assert "9473" in left(source) and "2816" in left(source)
    copy, back = trip(tmp_path, source)
    masked = left(copy)
    assert "9473" not in masked and "2816" not in masked and "표도윤" not in masked
    assert re.search(r"\[전화\d+\]", masked) and "저녁에 전화" in masked  # 표시가 두 조각으로 갈리지 않는다
    assert re.search(r"010-9473-2816\s*저녁에 전화", left(back))


CUTS = [
    "010-9473-|2816",
    "010-9473|-2816",
    "010-94|73-2816",
    "010-|9473-|2816",
    "02-9473-|2816",
    "02 94|73 2816",
    "(02|)9473-2816",
    "010|)9473-2816",
]


@pytest.mark.parametrize("mark", ["줄바꿈", "탭"])
@pytest.mark.parametrize("cut", CUTS)
def test_번호가_어디에서_갈려도_남지_않는다(tmp_path, cut, mark):
    """줄이 글을 어디서 자를지는 고를 수 없다. 앞줄로 모은 뒤 보통 번호처럼 가린다."""
    torn = "연락처 " + cut + " 담당 김민준"
    tag = "br" if mark == "줄바꿈" else "tab"
    inside = f"<w:p>{f'<w:r><w:{tag}/></w:r>'.join(map(run, torn.split('|')))}</w:p>"
    hwp = "lineBreak" if mark == "줄바꿈" else "tab"
    sources = [
        make(tmp_path / "본문.docx", inside),
        make(tmp_path / "표.docx", f"<w:tbl><w:tr><w:tc>{inside}</w:tc></w:tr></w:tbl>"),
        hwpx(tmp_path / "본문.hwpx", torn.replace("|", f"<hp:{hwp}/>")),
        added(
            tmp_path / "바탕쪽.hwpx",
            "Contents/masterpage0.xml",
            master("").replace(FRONT, torn.replace("|", f"<hp:{hwp}/>")).replace(BACK, ""),
        ),
        *([deck(tmp_path / "발표.pptx", False, text=torn.replace("|", "\v"))] if mark == "줄바꿈" else []),
    ]
    text = tmp_path / "글.md"
    text.write_text(torn.replace("|", "  \n" if mark == "줄바꿈" else "\t"), encoding="utf-8")
    digits = re.compile(r"(?<![\[가-힣\d])\d{2,}")
    for source in [*sources, text]:
        (home := tmp_path / source.stem / source.suffix[1:]).mkdir(parents=True)
        copy, back = trip(home, source, ["김민준"])
        shown = copy.read_text(encoding="utf-8") if source == text else seen(copy)
        assert not digits.findall(re.sub(r"\[전화\d+\]", "", shown.split("연락처")[1][:60])), source.name
        assert re.search(r"\[전화\d+\]\s*담당 \[학생\d+\]", shown), source.name
        whole = back.read_text(encoding="utf-8") if source == text else seen(back)
        assert re.sub(r"\s", "", cut.replace("|", "") + "담당 김민준") in re.sub(r"\s", "", whole), source.name


def seen(path) -> str:
    """머리말과 이름표 따위를 뺀, 글이 적힌 조각만. 줄바꿈은 빈칸으로 둔다."""
    with zipfile.ZipFile(path) as file:
        parts = [
            file.read(n).decode("utf-8")
            for n in file.namelist()
            if re.search(r"(?:document|section0|masterpage0|slide1|chart1)\.xml$", n)
        ]
    return re.sub(r"<[^>]*>", "", re.sub(r"<(?:\w+:)?(?:br|tab|lineBreak)\b[^>]*>", " ", "".join(parts)))


@pytest.mark.parametrize(
    "lines",
    [
        ["2-1반", "02 모둠", "123-4567 상자", "점수 10-", "2024-11", "0101", "12345678", "3)", "2816"],
        ["품목 코드 010", "20260001"],
        ["도서", "010", "1200", "1500"],
    ],
)
@pytest.mark.parametrize("tag", ["br", "tab"])
def test_줄이_다른_수는_이어_읽지_않는다(tmp_path, lines, tag):
    source = make(tmp_path / "a.docx", f"<w:p>{f'<w:r><w:{tag}/></w:r>'.join(map(run, lines))}</w:p>")
    for path in trip(tmp_path, source):
        assert re.sub(r"<[^>]*>", "", document(path).replace(f"<w:{tag}/>", "|")).strip() == "|".join(lines)


@pytest.mark.parametrize("after", ["2. 준비물", "3학년", "010-3781-|5728", "20315"])
@pytest.mark.parametrize("tag", ["br", "tab"])
def test_다음_줄이_수로_시작해도_번호를_가린다(tmp_path, after, tag):
    lines = ["010-9473-", "2816", *after.split("|")]
    source = make(tmp_path / "a.docx", f"<w:p>{f'<w:r><w:{tag}/></w:r>'.join(map(run, lines))}</w:p>")
    copy, back = trip(tmp_path, source)
    assert not re.search("9473|2816|3781|5728", left(copy))
    assert re.sub(r"<[^>]*>", "", document(back)).strip() == "".join(lines)


def document(path) -> str:
    with zipfile.ZipFile(path) as file:
        return file.read("word/document.xml").decode("utf-8")


def test_번호_뒤의_글은_제_줄과_제_서식에_남는다(tmp_path):
    bold = "<w:rPr><w:b/></w:rPr>"
    body = f"<w:p>{run('010-9473-')}{BR}{run('2816 ')}{run('담당 김민준', bold)}{run(' 선생님')}</w:p>"
    back = document(trip(tmp_path, make(tmp_path / "a.docx", body), ["김민준"])[1])
    assert [re.sub(r"<[^>]*>", "", line).strip("\n") for line in back.split("<w:br/>")] == [
        "010-9473-2816",
        " 담당 김민준 선생님",
    ]
    assert re.search(r"<w:b/></w:rPr><w:t[^>]*>담당 김민준<", back)


def test_한글_바탕쪽에서_번호_뒤의_글은_제_글자_모양에_남는다(tmp_path):
    part = master("").replace(
        BACK + "</hp:t></hp:run>", '2816</hp:t></hp:run><hp:run charPrIDRef="7"><hp:t> 저녁</hp:t></hp:run>'
    )
    copy, back = trip(tmp_path, added(tmp_path / "a.hwpx", "Contents/masterpage0.xml", part))
    for path in (copy, back):
        with zipfile.ZipFile(path) as file:
            assert '<hp:run charPrIDRef="7"><hp:t> 저녁<' in file.read("Contents/masterpage0.xml").decode("utf-8")


def test_변경_추적으로_번호의_일부만_고친_워드는_남기지_않고_알린다(tmp_path):
    mark = 'w:id="1" w:author="가" w:date="2026-01-01T00:00:00Z"'
    old = run("9473-2816").replace("w:t", "w:delText")
    body = f"<w:p>{run('010-')}{BR}<w:del {mark}>{old}</w:del><w:ins {mark}>{run('3781-5728')}</w:ins></w:p>"
    with pytest.raises(privacy.EditError, match="변경 내용"):
        trip(tmp_path, make(tmp_path / "a.docx", body))
    # 통째로 고친 번호는 둘 다 가린다
    body = f"<w:p><w:del {mark}>{run('010-9473-2816').replace('w:t', 'w:delText')}</w:del><w:ins {mark}>{run('010-3781-5728')}</w:ins></w:p>"
    assert not re.search("9473|3781", left(trip(tmp_path, make(tmp_path / "b.docx", body))[0]))


TRACK = 'w:id="1" w:author="가" w:date="2026-01-01T00:00:00Z"'


def fixed(old: str, new: str) -> str:
    gone = run(old).replace("w:t", "w:delText")
    return f"<w:del {TRACK}>{gone}</w:del><w:ins {TRACK}>{run(new)}</w:ins>"


@pytest.mark.parametrize("tail", [("16", "99"), ("6", "9")])
def test_변경_추적으로_번호의_끝_한두_자리만_고쳐도_알린다(tmp_path, tail):
    body = f"<w:p>{run('010-')}{BR}{run('9473-28' + '1' * (2 - len(tail[0])))}{fixed(*tail)}</w:p>"
    with pytest.raises(privacy.EditError, match="변경 내용"):
        trip(tmp_path, make(tmp_path / "a.docx", body))


def test_변경_추적으로_번호가_아닌_글만_고친_워드는_그대로_오간다(tmp_path):
    body = f"<w:p>{run('안내')}{BR}{run('연락처 010-9473-2816 ')}{fixed('저녁', '오전')}{run('에 전화, 3월 ')}{fixed('5', '6')}{run('일')}</w:p>"
    copy, back = trip(tmp_path, make(tmp_path / "a.docx", body))
    assert not re.search("9473|2816", left(copy))
    assert re.sub(r"<[^>]*>", "", document(back)).strip() == "안내연락처 010-9473-2816 저녁오전에 전화, 3월 56일"


def hwpfix(old: str, new: str) -> str:
    mark = lambda kind, text: f'<hp:{kind}Begin Id="1" TcId="1"/>{text}<hp:{kind}End Id="1" TcId="1"/>'
    return mark("delete", old) + mark("insert", new)


@pytest.mark.parametrize(
    "before, old, new, after",
    [
        ("010-94|", "0", "", "73-2816"),  # 지운 글이 갈린 번호 사이에 있다
        ("보호자 010-3781-|5728 학생 010-94|73-", "2816", "1234", ""),  # 두 번째 번호
        ("", "010-9473-2816", "010-37|81-5728", ""),
        ("010-94|73-28", "16", "99", ""),
        ("010-9473-28", "16", "99", ""),
        ("연락처 (02", "", "|", ")9473-2816 확인"),  # 줄바꿈만 넣거나 지웠다
        ("연락처 (02", "|", "", ")9473-2816 확인"),
    ],
)
@pytest.mark.parametrize("kind", ["docx", "hwpx", "바탕쪽"])
def test_변경_추적과_얽혀_가리지_못하는_번호는_알린다(tmp_path, before, old, new, after, kind):
    if kind == "docx":
        lines = lambda text: BR.join(map(run, text.split("|")))
        change = f"<w:del {TRACK}>{lines(old).replace('w:t', 'w:delText')}</w:del><w:ins {TRACK}>{lines(new)}</w:ins>"
        source = make(tmp_path / "a.docx", f"<w:p>{lines(before)}{change}{lines(after)}</w:p>")
    else:
        inside = (before + hwpfix(old, new) + after).replace("|", "<hp:lineBreak/>")
        source = (
            hwpx(tmp_path / "a.hwpx", inside)
            if kind == "hwpx"
            else added(
                tmp_path / "a.hwpx", "Contents/masterpage0.xml", master("").replace(FRONT, inside).replace(BACK, "")
            )
        )
    with pytest.raises(privacy.EditError, match="변경 내용"):
        trip(tmp_path, source)


@pytest.mark.parametrize("cut", ["010-9473-|2816", "010-94|73-2816", "021231-4|123456"])
def test_엑셀_칸_안에_바로_적힌_글에서도_갈린_번호를_가린다(tmp_path, cut):
    made, sheet = Workbook(), io.BytesIO()
    made.active["A1"] = "여기"
    made.save(sheet)
    source = tmp_path / "a.xlsx"
    with zipfile.ZipFile(sheet) as old, zipfile.ZipFile(source, "w") as new:
        for info in old.infolist():
            part = old.read(info)
            if info.filename == "xl/worksheets/sheet1.xml":
                part = re.sub(
                    rb'<c r="A1"[^>]*>.*?</c>',
                    f'<c r="A1" t="inlineStr"><is><t>{cut.replace("|", chr(10))}</t></is></c>'.encode(),
                    part,
                )
            new.writestr(info, part)
    copy, back = trip(tmp_path, source)
    numbers = re.findall(r"\d{2,}", cut)
    assert not any(number in left(copy) for number in numbers if len(number) > 3)
    assert cut.replace("|", "") in left(back)


def test_번호에_붙여_쓴_이름의_서식이_남는다(tmp_path):
    body = f"<w:p>{run('010-9473-')}{BR}{run('2816(담당:')}{run('김민준', '<w:rPr><w:b/></w:rPr>')}{run(')')}</w:p>"
    back = document(trip(tmp_path, make(tmp_path / "a.docx", body), ["김민준"])[1])
    assert re.search(r"<w:b/></w:rPr><w:t[^>]*>김민준<", back)


def test_줄바꿈_앞뒤의_이름은_저마다_제_줄에서_바뀐다(tmp_path):
    """번호가 줄을 넘는 문단에서도 줄바꿈의 수와 다른 줄의 글, 굵은 글씨의 자리는 그대로다."""
    bold = "<w:rPr><w:b/></w:rPr>"
    lines = [
        run("김민준"),
        run("이서연 ") + run("010-9473-"),
        run("2816 ") + run("저녁", more=bold),
        run("박지후 010-") + run("5555-1234"),
    ]
    copy, back = trip(
        tmp_path, make(tmp_path / "a.docx", f"<w:p>{BR.join(lines)}</w:p>"), ["김민준", "이서연", "박지후"]
    )
    with zipfile.ZipFile(copy) as file:
        body = file.read("word/document.xml").decode("utf-8")
    shown = [re.sub(r"<[^>]*>", "", line).strip("\n") for line in body.strip().split("<w:br/>")]
    assert [re.sub(r"\d+\]", "]", line) for line in shown] == ["[학생]", "[학생] [전화]", " 저녁", "[학생] [전화]"]
    assert re.search(r'<w:b/></w:rPr><w:t xml:space="preserve">저녁<', body)
    with zipfile.ZipFile(back) as file:
        body = file.read("word/document.xml").decode("utf-8")
    assert [re.sub(r"<[^>]*>", "", line).strip("\n") for line in body.strip().split("<w:br/>")] == [
        "김민준",
        "이서연 010-9473-2816",
        " 저녁",
        "박지후 010-5555-1234",
    ]


@pytest.mark.parametrize("kind", ["hwpx", "docx"])
def test_줄바꿈_뒤의_이름표에_적힌_이름도_찾는다(tmp_path, kind):
    lines = ["개별화 계획 (2학기)", "학생: 국평화", "목표: 물건 값을 듣고 천 원짜리로 내기"]
    source = (
        hwpx(tmp_path / "a.hwpx", "<hp:lineBreak/>".join(lines))
        if kind == "hwpx"
        else make(tmp_path / "a.docx", f"<w:p>{BR.join(map(run, lines))}</w:p>")
    )
    assert "국평화" not in left(trip(tmp_path, source)[0])


def test_이름표와_이름_사이에서_줄이_갈려도_찾는다(tmp_path):
    assert "정의" not in left(trip(tmp_path, hwpx(tmp_path / "a.hwpx", "성명:<hp:lineBreak/>정의"))[0])


def test_가리개를_켜도_새_판이_나왔는지_인터넷에_묻지_않는다():
    env = {k: v for k, v in os.environ.items() if k not in ("CI", "HWPX_NO_UPDATE_CHECK")}
    code = """
import threading
names, start = [], threading.Thread.start
threading.Thread.start = lambda self: (names.append(self.name), start(self))
import privacy
print([name for name in names if "update" in name])
"""
    done = subprocess.run(
        [sys.executable, "-c", code], env=env, cwd=os.path.dirname(privacy.__file__), capture_output=True
    )
    assert done.stdout.strip() == b"[]"


@pytest.mark.parametrize(
    "before, old, new", [("010-94732", "816", "915"), ("0109473", "2816", "2915"), ("090304-31234", "56", "65")]
)
@pytest.mark.parametrize("kind", ["docx", "hwpx"])
def test_붙여_적은_번호의_일부를_고친_자취도_알린다(tmp_path, before, old, new, kind):
    before = before.replace("-", "")
    source = (
        make(tmp_path / "a.docx", f"<w:p>{run(before)}{fixed(old, new)}</w:p>")
        if kind == "docx"
        else hwpx(tmp_path / "a.hwpx", before + hwpfix(old, new))
    )
    with pytest.raises(privacy.EditError, match="변경 내용"):
        trip(tmp_path, source)
