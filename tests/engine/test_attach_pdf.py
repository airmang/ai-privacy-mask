"""PDF를 글로 옮겨 가린다. PDF는 여기서 만든 것만 쓴다."""

import ast
from pathlib import Path
import sys

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "aegis/attach"))
import pdf
from room import Room

PACKAGE = Path(__file__).resolve().parents[2] / "aegis/package/make.py"


def make(path, pages, image=False):
    """쪽마다 [(x, y, 글)]과 [(x0, y0, x1, y1)] 네모. 한 글자의 너비는 10이고 빈칸도 같다."""
    parts = [
        "<</Type/Catalog/Pages 2 0 R>>",
        f"<</Type/Pages/Count {len(pages)}/Kids[{' '.join(f'{7 + 2 * n} 0 R' for n in range(len(pages)))}]>>",
        "<</Type/Font/Subtype/Type0/BaseFont/T/Encoding/Identity-H/DescendantFonts[4 0 R]/ToUnicode 6 0 R>>",
        "<</Type/Font/Subtype/CIDFontType2/BaseFont/T/CIDSystemInfo<</Registry(Adobe)/Ordering(Identity)/Supplement 0>>/DW 1000/FontDescriptor 5 0 R>>",
        "<</Type/FontDescriptor/FontName/T/Flags 4/FontBBox[0 -200 1000 800]/Ascent 800/Descent -200/ItalicAngle 0/CapHeight 800/StemV 80>>",
    ]
    used = sorted({c for texts, _ in pages for *_, text in texts for c in text})
    table = "\n".join(f"<{ord(c):04x}> <{ord(c):04x}>" for c in used)
    stream = lambda body: f"<</Length {len(body.encode())}>>stream\n{body}\nendstream"
    parts.append(
        stream(f"1 begincodespacerange\n<0000> <ffff>\nendcodespacerange\n{len(used)} beginbfchar\n{table}\nendbfchar")
    )
    for n, (texts, boxes) in enumerate(pages):
        parts.append(
            f"<</Type/Page/Parent 2 0 R/MediaBox[0 0 600 800]/Contents {8 + 2 * n} 0 R/Resources<</Font<</F 3 0 R>>>>>>"
        )
        drawn = [
            box if isinstance(box, str) else "{} {} {} {} re S".format(*box[:2], box[2] - box[0], box[3] - box[1])
            for box in boxes
        ]
        drawn += [f"BT /F 10 Tf {x} {y} Td <{text.encode('utf-16-be').hex()}> Tj ET" for x, y, text in texts]
        parts.append(stream("\n".join(drawn)))
    out, at = b"%PDF-1.4\n", []
    for n, part in enumerate(parts, 1):
        at.append(len(out))
        out += f"{n} 0 obj\n{part}\nendobj\n".encode()
    start = len(out)
    out += f"xref\n0 {len(at) + 1}\n0000000000 65535 f \n".encode() + b"".join(b"%010d 00000 n \n" % a for a in at)
    path.write_bytes(out + f"trailer<</Size {len(at) + 1}/Root 1 0 R>>\nstartxref\n{start}\n%%EOF".encode())


def table(rows, top, widths=(100, 150, 200)):
    texts, boxes = [], []
    for r, row in enumerate(rows):
        x, y = 50, top - 20 * r
        for width, value in zip(widths, row):
            boxes.append((x, y - 20, x + width, y))
            texts.append((x + 5, y - 14, value))
            x += width
    return texts, boxes


LONG = "이번 상담에서 있었던 일을 길게 적어 줄이 저절로 바뀌게 한 글입니다 그리고 이 말은 박도"


def test_name_cut_by_the_end_of_a_line_is_read_whole(tmp_path):
    make(tmp_path / "a.pdf", [([(50, 700, LONG), (50, 685, "윤 학생이 한 말입니다"), (50, 640, "끝")], [])])
    text, blank, poor, pages = pdf.read(tmp_path / "a.pdf")
    assert "이 말은 박도윤 학생이 한 말입니다\n끝" in text and (blank, pages) == ([], 1)


def test_line_that_broke_between_words_keeps_the_space(tmp_path):
    make(tmp_path / "a.pdf", [([(50, 700, LONG[:-3] + "은 "), (50, 685, "박도윤 학생의 것")], [])])
    assert "말은은 박도윤 학생의 것" in pdf.read(tmp_path / "a.pdf")[0]


def test_stacked_names_are_not_joined(tmp_path):
    texts = [(50, 700, "참가 학생"), (50, 685, "김민준"), (50, 670, "이서연")]
    more, boxes = table([["이름", "비고"], ["김민준", ""], ["", ""]], 600, (40, 100))
    make(tmp_path / "a.pdf", [(texts + more + [(55, 550, "이서연"), (55, 541, "박도윤")], boxes)])
    text = pdf.read(tmp_path / "a.pdf")[0]
    assert "참가 학생\n김민준\n이서연" in text and "이서연<br>박도윤" in text


def test_table_going_on_to_the_next_page_keeps_its_head(tmp_path):
    """머리글('성명')을 잃은 쪽의 이름은 가리개가 놓친다. 다음 쪽에서 표가 옆으로 옮겨지고 위에 머리말이 있어도 같다."""
    more, boxes = table([["2", "가온", "010-3333-4444"], ["3", "이서연", "010-5555-6666"]], 600)
    make(
        tmp_path / "a.pdf",
        [
            table([["번호", "성명", "연락처"], ["1", "김민준", "010-1111-2222"]], 700),
            (
                [(50, 700 - 20 * n, f"머리말 {n}") for n in range(4)] + [(x + 20, *rest) for x, *rest in more],
                [(a + 20, b, c + 20, d) for a, b, c, d in boxes],
            ),
        ],
    )
    text = pdf.read(tmp_path / "a.pdf")[0]
    assert text.count("| 번호 | 성명 | 연락처 |") == 2 and "| 2 | 가온 | 010-3333-4444 |" in text
    assert text.index("## 2쪽") < text.index("머리말 3") < text.index("되풀이해") < text.index("가온")


def test_name_cut_in_a_narrow_cell_is_read_whole(tmp_path):
    texts, boxes = table([["학번", "이름"]], 700, (32, 32))
    boxes += [(50, 560, 82, 680), (82, 560, 114, 680), (50, 460, 82, 560), (82, 460, 97, 560)]
    texts += [(85, 640, "윤하"), (85, 628, "늘")]
    texts += [(85, 540, "윤"), (85, 528, "하"), (85, 516, "늘")]
    make(tmp_path / "a.pdf", [(texts, boxes)])
    text = pdf.read(tmp_path / "a.pdf")[0]
    assert text.count("윤하늘") == 2 and "<br>" not in text


def test_table_open_at_both_sides(tmp_path):
    """요즘 한글 문서는 표의 바깥 세로줄을 지운 것이 많다."""
    texts, _ = table([["성명", "연락처"], ["가온", "010-1111-2222"]], 700, (100, 200))
    lines = [(50, y, 350, y) for y in (700, 680, 660)] + [(150, 660, 150, 700)]
    make(tmp_path / "a.pdf", [(texts, lines)])
    assert "| 성명 | 연락처 |\n| --- | --- |\n| 가온 | 010-1111-2222 |" in pdf.read(tmp_path / "a.pdf")[0]


def test_slanted_line_does_not_stop_reading(tmp_path):
    texts, boxes = table([["성명", "확인"], ["가온", ""]], 700)
    make(tmp_path / "a.pdf", [(texts, [*boxes, "150 660 m 200 672 l 300 680 l S"])])
    assert "| 가온 |  |" in pdf.read(tmp_path / "a.pdf")[0]


def test_indented_line_goes_on_and_a_new_item_does_not(tmp_path):
    texts = [(50, 700, LONG), (70, 670, LONG[2:]), (70, 655, "윤 학생의 말"), (50, 625, LONG), (50, 610, "○ 새 항목")]
    make(tmp_path / "a.pdf", [(texts, [])])
    text = pdf.read(tmp_path / "a.pdf")[0]
    assert "이 말은 박도윤 학생의 말" in text and "박도\n○ 새 항목" in text


def test_blank_that_has_no_letter_is_a_space(tmp_path):
    """크롬과 몇몇 도구는 빈칸을 \\x01이나 \\x00으로 적는다. 그대로 두면 가리개가 이름을 못 찾거나 깨진 쪽으로 본다."""
    make(tmp_path / "a.pdf", [([(50, 700, "그리고\x01솔이가\x00왔다")], [])])
    assert pdf.read(tmp_path / "a.pdf") == ("## 1쪽\n\n그리고 솔이가 왔다\n", [], [], 1)


def test_two_columns_are_read_one_by_one(tmp_path):
    side = "왼쪽 단에 적은 글을 끝까지 채운 줄의"
    make(
        tmp_path / "a.pdf",
        [
            (
                [(200, 760, "두 단으로 적은 소식지의 제목")]
                + [(50, 700 - 15 * n, side) for n in range(6)]
                + [(320, 700 - 15 * n, side.replace("왼", "오른")[:21]) for n in range(6)],
                [],
            )
        ],
    )
    text = pdf.read(tmp_path / "a.pdf")[0]
    assert text.index("제목") < text.rindex("왼쪽") < text.index("오른쪽")


def test_bold_printed_twice_is_read_once(tmp_path):
    make(tmp_path / "a.pdf", [([(50, 700, "김민준 학생"), (50.3, 700, "김민준 학생")], [])])
    assert "\n김민준 학생\n" in pdf.read(tmp_path / "a.pdf")[0]


def test_pdf_is_placed_as_masked_words(tmp_path):
    folder = tmp_path / "자료"
    (folder / "AI 결과").mkdir(parents=True)
    pages = [
        table([["학번", "이름", "연락처"], ["20301", "윤하늘", "010-1234-5678"]], 700),
        ([(50, 700, LONG), (50, 685, "윤 학생이 한 말입니다")], []),
        ([], []),
    ]
    make(folder / "윤하늘 상담.pdf", pages)
    make(folder / "스캔.pdf", [([], [])])
    make(folder / "AI 결과/지난번.pdf", pages)
    (folder / "깨짐.pdf").write_bytes(b"%PDF-1.4 x")
    room = Room(folder, tmp_path / "home", "시험")
    try:
        assert room.bring() == (1, ["깨짐.pdf", "스캔.pdf"])
        news = room.report()
        assert "스캔.pdf" in news and "윤하늘 상담.pdf (3쪽)" in news
        (copy,) = room.files()
        text = copy.read_text(encoding="utf-8")
        assert copy.name == "[학생1] 상담.pdf.md"
        assert not [w for w in ("윤하늘", "20301", "1234", "박도윤", "하늘") if w in text]
        assert room.bring()[0] == 0  # 그대로인 PDF는 다시 읽지 않는다
        copy.write_text(text + "\n[학생1] 확인함\n", encoding="utf-8")
        assert room.collect() == [str(Path("AI 결과/윤하늘 상담.pdf.md"))]
        assert "윤하늘 확인함" in (folder / "AI 결과/윤하늘 상담.pdf.md").read_text(encoding="utf-8")
    finally:
        room.guard.close()


def test_guard_tells_where_a_name_was_cut(tmp_path):
    """모양만으로는 모르는 자리. 넓은 칸에 쌓인 '윤/하/늘'은 한 사람이고 '강솔/이슬'은 두 사람이다. '01. '은 새 항목의 번호일 수도 있다."""
    folder = tmp_path / "자료"
    folder.mkdir()
    texts, boxes = table([["학번", "이름"]], 700, (90, 90))
    boxes += [(50, y - 60, 140, y) for y in (680, 620)] + [(140, y - 60, 230, y) for y in (680, 620)]
    texts += [(55, 660, "203"), (55, 648, "01"), (145, 660, "윤"), (145, 648, "하"), (145, 636, "늘")]
    texts += [(55, 600, "20302"), (55, 588, "20303"), (145, 600, "강솔"), (145, 588, "이슬")]
    texts += [(50, 500, LONG), (50, 488, "윤 학생이 한 말이고 이 학생의 학번은 204"), (50, 476, "05. 오늘 상담함")]
    texts += [(50, 350, "1. 학번 20307"), (50, 338, "2. 상담일시 3월"), (50, 326, "학생 최가을"), (50, 314, "서명")]
    texts += [(50, 440, "참가"), (50, 428, "김민준"), (50, 416, "이서연")]
    make(folder / "a.pdf", [(texts, boxes)])
    room = Room(folder, tmp_path / "home", "시험")
    try:
        assert room.bring() == (1, [])
        text = room.files()[0].read_text(encoding="utf-8")
        real = room.restore(text)
    finally:
        room.guard.close()
    assert "| 20301 | 윤하늘 |" in real and "| 20302<br>20303 | 강솔<br>이슬 |" in real
    assert "박도윤 학생이 한 말이고 이 학생의 학번은 20405. 오늘" in real and "참가\n김민준\n이서연" in real
    assert "1. 학번 20307\n2. 상담일시 3월\n학생 최가을\n서명" in real
    assert not [w for w in ("203", "204", "하늘", "윤<", "솔", "슬", "박도", "민준", "서연") if w in text]


@pytest.mark.athena
@pytest.mark.skipif(not PACKAGE.exists(), reason="공개 소스에는 공개 가리개 폴더가 없다")
def test_엔진에_더한_것은_공개_가리개에도_담을지_정한다():
    """가리는 일은 아테나와 공개 가리개가 함께 쓴다. 한쪽에만 들어간 채 새 판이 나가지 않게 한다."""
    engine = Path(__file__).parent
    source = PACKAGE.read_text(encoding="utf-8")
    told = {
        node.targets[0].id: ast.literal_eval(node.value)
        for node in ast.parse(source).body
        if isinstance(node, ast.Assign) and node.targets[0].id in ("ENGINE", "ATHENA")
    }
    listed = [*told["ENGINE"].split(), *(name for names in told["ATHENA"].values() for name in names.split())]
    assert sorted(listed) == sorted(p.stem for p in engine.glob("*.py") if not p.stem.startswith(("test_", "conftest")))
