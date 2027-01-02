"""등록한 학생 명단: 읽기, 보낼 때 가리기, 보통 낱말과 같은 이름."""

import json
import os
import random
import re
import subprocess
import sys
from pathlib import Path
from unicodedata import normalize
from urllib.parse import quote

import pytest
from hwpx import HwpxDocument
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

import edit
import privacy
import roster
import spots
from edit import EditError


def _attendance(path, rows, head=("번호", "성명", "3/2", "3/3", "3/4"), title="2학년 3반 출석부"):
    book = Workbook()
    sheet = book.active
    sheet.append([title])
    sheet.merge_cells("A1:E1")
    sheet.append([])
    sheet.append(list(head))
    sheet.append([None, None, "월", "화", "수"])
    for row in rows:
        sheet.append(list(row))
    book.save(path)
    return str(path)


def _listed(tmp_path, people, words=()):
    file = tmp_path / "명단.json"
    file.write_text(
        json.dumps(
            {"lists": [{"people": [p if isinstance(p, dict) else {"name": p} for p in people]}], "words": list(words)},
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    return str(file)


def _send(tmp_path, text, listed, **more):
    return privacy.send(str(tmp_path / "이름표.json"), True, {"text": text}, [], roster=listed, **more)


@pytest.fixture
def lists(tmp_path):
    path = tmp_path / "등록.json"
    path.write_text(
        json.dumps(
            {
                "lists": [
                    {
                        "id": "가",
                        "people": [{"name": "별하", "number": "00123", "no": 7}, {"name": "나래", "no": None}],
                    },
                    {"id": "나", "people": [{"name": "별하", "number": "B1234"}]},
                ],
                "words": ["직접 넣은 말"],
            }
        ),
        encoding="utf-8",
    )
    return str(path)


@pytest.mark.athena
def test_엑셀_모든_시트에서_명단_줄만_늘리고_서식과_병합을_유지한다(tmp_path, lists):
    source, target = tmp_path / "양식.xlsx", tmp_path / "새로" / "결과.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["번호", "성명", "학번", "서명"])
    sheet.append(["[명단:번호]", "[명단:성명]", "[명단:학번]", None, "고정"])
    sheet.row_dimensions[2].height = 31
    sheet["B2"].font = Font(bold=True)
    sheet.merge_cells("E2:F2")
    sheet.append(["확인", "담임"])
    sheet.merge_cells("B3:C3")
    sheet.append(["[명단:번호]번 [명단:이름] ([명단:성명])"])
    book.create_sheet("둘").append(["[명단:이름]"])
    book.save(source)
    before = source.read_bytes()
    assert roster.fill(str(source), str(target), lists, "가") == {"filled": 2}
    assert source.read_bytes() == before
    made = load_workbook(target)
    sheet = made.active
    assert [row[:5] for row in sheet.values][1:] == [
        (7, "별하", "00123", None, "고정"),
        (2, "나래", None, None, "고정"),
        ("확인", "담임", None, None, None),
        ("7번 별하 (별하)", None, None, None, None),
        ("2번 나래 (나래)", None, None, None, None),
    ]
    assert sheet["B3"].font.bold and sheet.row_dimensions[3].height == 31
    assert {str(area) for area in sheet.merged_cells.ranges} == {"E2:F2", "E3:F3", "B4:C4"}
    assert list(made["둘"].values) == [("별하",), ("나래",)]


@pytest.mark.athena
@pytest.mark.parametrize(
    "case", ["학생 줄", "합계", "아래 줄", "다른 시트", "인쇄 영역", "자동 필터", "유효성", "다른 시트 목록", "차트"]
)
def test_명단을_늘리면_수식이나_범위가_어긋나는_파일은_저장하지_않는다(tmp_path, lists, case):
    from openpyxl.chart import BarChart, Reference
    from openpyxl.worksheet.datavalidation import DataValidation

    source, target = tmp_path / "양식.xlsx", tmp_path / "결과.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["번호", "성명", "점수", "가점"])
    sheet.append(["[명단:번호]", "[명단:성명]", 10, 1])
    sheet.append(["기준", 2, 8])
    if case == "학생 줄":
        sheet["E2"] = "=C2+D2"
    elif case == "합계":
        # 두 명을 채우고도 B2:B2를 그대로 두면 첫 학생만 센다. 수식 문자열 보존만으로는 틀린 결과다.
        sheet["B3"] = "=COUNTA(B2:B2)"
    elif case == "아래 줄":
        sheet["E3"] = "=C3/B3"
    elif case == "다른 시트":
        book.create_sheet("집계")["A1"] = "=Sheet!C3"
    elif case == "인쇄 영역":
        sheet.print_area = "A1:E3"
    elif case == "자동 필터":
        sheet.auto_filter.ref = "A1:E2"
    elif case == "유효성":
        rule = DataValidation(type="whole", operator="greaterThan", formula1="0")
        rule.add("C2")
        sheet.add_data_validation(rule)
    elif case == "다른 시트 목록":
        rule = DataValidation(type="list", formula1="Sheet!$B$2:$B$3")
        rule.add("A1")
        book.create_sheet("선택").add_data_validation(rule)
    elif case == "차트":
        chart = BarChart()
        chart.add_data(Reference(sheet, min_col=3, min_row=2, max_row=3))
        book.create_sheet("집계").add_chart(chart, "A1")
    book.save(source)
    before = source.read_bytes()
    with pytest.raises(EditError, match="수식을 뺀 빈틀로|범위|차트"):
        roster.fill(str(source), str(target), lists, "가")
    assert not target.exists() and source.read_bytes() == before


@pytest.mark.athena
def test_한_명은_줄을_늘리지_않고_수식과_범위를_그대로_둔다(tmp_path, lists):
    source, target = tmp_path / "양식.xlsx", tmp_path / "결과.xlsx"
    book = Workbook()
    sheet = book.active
    sheet.append(["번호", "성명"])
    sheet.append(["[명단:번호]", "[명단:성명]", '="[명단:이름]"'])
    sheet.append(["합계", "=COUNTA(B2:B2)"])
    sheet.auto_filter.ref = "A1:B2"
    book.save(source)
    assert roster.fill(str(source), str(target), lists, "나") == {"filled": 1}
    saved = load_workbook(target).active
    assert list(saved.values)[1:] == [(1, "별하", '="[명단:이름]"'), ("합계", "=COUNTA(B2:B2)", None)]
    assert saved.auto_filter.ref == "A1:B2"


@pytest.mark.athena
def test_명단을_고르지_않으면_같은_이름도_등록한_차례대로_전부_넣는다(tmp_path, lists):
    source, target = tmp_path / "양식.xlsx", tmp_path / "결과.xlsx"
    book = Workbook()
    book.active.append(["[명단:명칭]", "[명단:번호]", "[명단:이름]", "[명단:학번]"])
    book.save(source)
    assert roster.fill(str(source), str(target), lists) == {"filled": 3}
    assert list(load_workbook(target).active.values) == [
        ("[명단:명칭]", 7, "별하", "00123"),
        ("[명단:명칭]", 2, "나래", None),
        ("[명단:명칭]", 3, "별하", "B1234"),
    ]


@pytest.mark.athena
def test_엑셀에서_등호로_시작하는_값도_글로_채운다(tmp_path):
    source, target = tmp_path / "양식.xlsx", tmp_path / "결과.xlsx"
    book = Workbook()
    book.active.append(["[명단:이름]"])
    book.save(source)
    roster.fill(str(source), str(target), _listed(tmp_path, ["=1+1"]))
    cell = load_workbook(target).active["A1"]
    assert cell.data_type == "s" and cell.value == "=1+1"


def test_한글_표_안은_줄마다_밖은_문단마다_명단을_채운다(tmp_path, lists):
    source, target = tmp_path / "양식.hwpx", tmp_path / "결과.hwpx"
    doc = HwpxDocument.new()
    title = doc.add_paragraph("확인 [명단:")
    title.add_run("이름] ([명단:학번])", bold=True)
    table = doc.add_table(4, 3)
    for r, row in enumerate(
        [
            ["이름", "학번", "번호"],
            ["[명단:성명]", "[명단:학번]", "[명단:번호]번"],
            ["다시 [명단:이름]", "서명", ""],
            ["끝", "", ""],
        ]
    ):
        for c, text in enumerate(row):
            table.set_cell_text(r, c, text)
    doc.add_paragraph("마지막")
    doc.save(str(source))
    before = source.read_bytes()
    assert roster.fill(str(source), str(target), lists, "가") == {"filled": 2}
    assert source.read_bytes() == before
    data = target.read_bytes()
    assert [[cell.split("]", 1)[1].strip() for cell in row] for row in spots.tables(data)[0]] == [
        ["이름", "학번", "번호"],
        ["별하", "00123", "7번"],
        ["나래", "", "2번"],
        ["다시 별하", "서명", ""],
        ["다시 나래", "서명", ""],
        ["끝", "", ""],
    ]
    lines = list(spots.read(data).values())
    assert [line for line in lines if line.startswith("확인")] == ["확인 별하 (00123)", "확인 나래 ()"]
    assert lines[-1] == "마지막"
    saved = HwpxDocument.open(str(target))
    table = next(node for node in saved.sections[0].element.iter() if edit._local(node) == "tbl")
    assert table.get("rowCnt") == "6"
    for row in edit._children(table, "tr")[1:-1]:
        assert not any(edit._local(part) == "linesegarray" for part in row.iter())
    for node in spots.paragraphs(saved.sections[0].element):
        if "별하" in spots.own_text(node) or "나래" in spots.own_text(node):
            assert not any(edit._local(part) == "linesegarray" for part in node)


@pytest.mark.athena
@pytest.mark.parametrize("ext", [".hwpx", ".xlsx"])
def test_세로_병합한_자리에서는_학생을_겹쳐_넣지_않는다(tmp_path, lists, ext):
    source, target = tmp_path / ("양식" + ext), tmp_path / ("결과" + ext)
    if ext == ".hwpx":
        doc = HwpxDocument.new()
        table = doc.add_table(2, 2)
        table.merge_cells(0, 0, 1, 0)
        table.set_cell_text(0, 0, "[명단:이름]")
        doc.save(str(source))
    else:
        book = Workbook()
        book.active["A1"] = "[명단:이름]"
        book.active.merge_cells("A1:A2")
        book.save(source)
    before = source.read_bytes()
    with pytest.raises(EditError, match="세로로 합"):
        roster.fill(str(source), str(target), lists)
    assert not target.exists() and source.read_bytes() == before
    # 한 명이면 병합을 건드릴 필요가 없다.
    assert roster.fill(str(source), str(target), lists, "나") == {"filled": 1}


@pytest.mark.athena
def test_명단을_채우는_동안_바뀐_원본을_보호하고_임시_파일도_정리한다(tmp_path, lists, monkeypatch):
    source, target = tmp_path / "양식.xlsx", tmp_path / "결과.xlsx"
    book = Workbook()
    book.active.append(["[명단:성명]"])
    book.save(source)
    files = set(tmp_path.iterdir())
    fill = roster._fill_xlsx

    def changed(data, people):
        result = fill(data, people)
        source.write_bytes(b"changed")
        return result

    monkeypatch.setattr(roster, "_fill_xlsx", changed)
    with pytest.raises(EditError, match="원본이 바뀌었습니다"):
        roster.fill(str(source), str(target), lists)
    assert set(tmp_path.iterdir()) == files and source.read_bytes() == b"changed"


@pytest.mark.athena
def test_등록한_학생과_명단_자리가_있어야_새_파일에만_채운다(tmp_path, lists):
    source, target = tmp_path / "양식.xlsx", tmp_path / "결과.xlsx"
    book = Workbook()
    book.active.append(['="[명단:이름]"'])
    book.save(source)
    with pytest.raises(EditError, match="등록된 학생 명단이 없습니다"):
        roster.fill(str(source), str(target), "", "")
    with pytest.raises(EditError, match="등록된 학생 명단이 없습니다"):
        roster.fill(str(source), str(target), lists, "지운 명단")
    with pytest.raises(EditError, match="한글.*엑셀"):
        roster.fill("양식.hwp", str(target), lists)
    with pytest.raises(EditError, match="명단 자리가 없습니다"):
        roster.fill(str(source), str(target), lists)
    assert not target.exists()
    book.active.append(["[명단:이름]"])
    book.save(source)
    target.write_bytes(b"keep")
    for dest in (target, source):
        before = dest.read_bytes()
        with pytest.raises(EditError, match="원본"):
            roster.fill(str(source), str(dest), lists)
        assert dest.read_bytes() == before


def test_이름만_부른_자리와_확률이_글_전체를_찾을_때와_같다(monkeypatch):
    rng = random.Random(413)
    words = [
        "민",
        "민준",
        "민준이",
        "준이",
        "하늘",
        "지우",
        "김 민 준",
        "AA",
        "A.A",
        "Lee Su",
        "20315",
        "010-1234-5678",
        "가" * 41,
    ]
    tails = ["", "아", "아침", "야", "야말로", "이가", "이한테", "에게", "네", " 학생", "어머니", " 보호자"]
    monkeypatch.setattr(privacy.ner.Names, "_read", lambda self, group: None)
    monkeypatch.setattr(roster, "load", lambda path: ([{"name": "김하늘"}], []))
    for _ in range(40):
        text = "AAA 학생 " + " ".join(
            rng.choice(["김", "1", ".", "\n", ""]) + rng.choice(words) + rng.choice(tails) for _ in range(30)
        )
        names = privacy.ner.Names([text])
        names.chances[:] = rng.choices([0, 0.09, 0.1, 0.7], k=len(text))
        names.chances[:3] = [0, 0, 1]  # AA의 확률은 겹치지 않게, 부름은 둘째 A에서도 찾는다.
        for word in words:
            head = r"(?<![가-힣])" + re.escape(word)
            tail = (
                r"이(?:가|는|를|랑|도|와|한테|에게|의|네|만|야)|아(?![가-힣])"
                if (ord(word[-1]) - 0xAC00) % 28
                else r"야(?![가-힣])|(?:한테|에게|네)(?![가-힣])"
            ) + r"| ?(?:학생|어머니|아버지)| (?:엄마|아빠|보호자|학부모)"
            called = bool(re.search(head + "(?:" + tail + ")", text))
            likely = max(
                (float(names.chances[m.start() : m.end()].max()) for m in re.finditer(head, text)), default=0.0
            )
            assert roster._called(word, text) == called
            assert roster._called(word, text, names.word_starts) == called
            assert roster._likely(names, word) == likely
            assert privacy._person_somewhere(names, word) == (called or likely >= roster.LIKELY)
            if word == "하늘":
                old = rng.choice(["", "하늘", "하늘아", "밤하늘 학생"])
                book = privacy.Book()
                roster.apply(book, names, "", "", old=old)
                assert bool(book.pairs) == (
                    word in old and (bool(re.search(head + "(?:" + tail + ")", old)) or likely >= roster.LIKELY)
                )


def test_출석부에서_이름_열만_읽고_출결_표시는_버린다(tmp_path):
    out = roster.read(
        _attendance(
            tmp_path / "출석부.xlsx",
            [
                (1, "김하늘", "/", None, None),
                (2, "이 한 결", None, "◎", None),
                (3, "남궁민수", None, None, None),
                (None, "계", 1, 1, 0),
            ],
        )
    )
    assert out["people"] == [{"name": "김하늘", "no": 1}, {"name": "이한결", "no": 2}, {"name": "남궁민수", "no": 3}]
    assert out["skipped"] == [] and out["group"] == "2학년 3반"


def test_학번_열이_있으면_이름과_묶고_읽지_못한_칸은_알려_준다(tmp_path):
    out = roster.read(
        _attendance(
            tmp_path / "명렬표.xlsx",
            [(20301, "김하늘", "여"), (20302, "미정(전입 예정)", "남"), (20303, "박지수", "여")],
            head=("학번", "성명", "성별"),
            title="명렬표",
        )
    )
    assert out["people"] == [{"name": "김하늘", "number": "20301"}, {"name": "박지수", "number": "20303"}]
    assert out["skipped"] == ["미정(전입 예정)"]


def test_머리글이_없어도_이름이_많은_열을_읽고_이름이_없으면_넣지_않는다(tmp_path):
    (tmp_path / "명단.csv").write_text("1,김민준\n2,이서연\n3,박도윤\n", encoding="utf-8")
    assert [p["name"] for p in roster.read(str(tmp_path / "명단.csv"))["people"]] == ["김민준", "이서연", "박도윤"]
    (tmp_path / "예산.csv").write_text("항목,금액\n버스,300000\n", encoding="utf-8")
    with pytest.raises(EditError):
        roster.read(str(tmp_path / "예산.csv"))
    (tmp_path / "명단.pdf").write_bytes(b"%PDF")
    with pytest.raises(EditError):
        roster.read(str(tmp_path / "명단.pdf"))


def test_옆으로_나란히_적은_명단과_옛_엑셀도_읽고_번호가_다른_같은_이름은_따로_둔다(tmp_path):
    xlwt = pytest.importorskip("xlwt")
    book = xlwt.Workbook()
    sheet = book.add_sheet("1반")
    for r, row in enumerate(
        [
            ("1학년 1반 명렬표",),
            ("번호", "성명", "번호", "성명"),
            (1, "김하늘", 3, "김솔"),
            (2, "이한결", 4, "김하늘"),
            ("", "계", "", "인원"),
        ]
    ):
        for c, value in enumerate(row):
            sheet.write(r, c, value)
    book.save(str(tmp_path / "명렬표.xls"))
    out = roster.read(str(tmp_path / "명렬표.xls"))
    assert (
        sorted((p["no"], p["name"]) for p in out["people"])
        == [(1, "김하늘"), (2, "이한결"), (3, "김솔"), (4, "김하늘")]
        and out["skipped"] == []
    )


def test_두_글자_이름은_늘_가리고_등록한_이름을_지우지_않는다(tmp_path):
    listed = _listed(tmp_path, ["김솔", "이한결", "한결이"])
    out = _send(tmp_path, "김솔 건. 한결이 건 정리.", listed)
    assert "김솔" not in out["texts"]["text"] and "한결이" not in out["texts"]["text"]
    assert {"김솔", "한결이"} <= {p["real"] for p in out["pairs"]}


def test_같은_일에서_명단을_다시_살피면_이미_아는_이름도_먼저_놓은_자료에서_마저_가린다(tmp_path):
    listed, placed = _listed(tmp_path, ["편소이"]), tmp_path / "자료" / "기록.txt"
    _send(tmp_path, "편소이 건", listed)
    placed.parent.mkdir()
    placed.write_text("편소이 건 정리", encoding="utf-8")
    _send(tmp_path, "이어서", listed, placed=[str(placed)], rescan=True)
    assert "편소이" not in placed.read_text(encoding="utf-8")


def test_이름만_xls인_xlsx도_읽는다(tmp_path):
    made = _attendance(tmp_path / "출석부.xlsx", [(1, "김하늘")], head=("번호", "성명"))
    (tmp_path / "출석부.xls").write_bytes(open(made, "rb").read())
    assert roster.read(str(tmp_path / "출석부.xls"))["people"] == [{"name": "김하늘", "no": 1}]


def test_등록한_이름과_학번은_자동으로_못_찾아도_가린다(tmp_path):
    listed = _listed(tmp_path, [{"name": "편소이", "number": "20317"}, "김민준"], words=["쭈니"])
    text = "편소이 20317 건은 쭈니와 다시 이야기하기로 함. 버스 20317원 아님."
    out = _send(tmp_path, text, listed)
    assert (
        not any(word in out["texts"]["text"] for word in ("편소이", "쭈니")) and "20317 건" not in out["texts"]["text"]
    )
    # 글에 나온 것만 이름표에 든다
    assert {p["real"] for p in out["pairs"]} >= {"편소이", "20317", "쭈니"} and "김민준" not in out["added"]
    assert privacy.receive(str(tmp_path / "이름표.json"), {"a": out["texts"]["text"]}, [])["texts"]["a"] == text


@pytest.mark.parametrize(
    "text, hidden",
    [
        ("하늘이 맑아서 체험학습 가기 좋겠다.", False),
        ("하늘이가 어제 결석했어요.", True),
        ("오늘 하늘이 흐려서 운동장 수업을 못 했다.", False),
        ("한결같이 성실한 태도를 보임.", False),
        ("한결이는 발표를 잘함.", True),
        ("지수 함수 단원 평가 결과", False),
        ("지수는 수학을 좋아한다.", True),
        ("가을 운동회 계획", False),
        ("가을이가 전학 왔다.", True),
        ("정원 초과로 추첨함", False),
        ("정원이는 반장이다.", True),
        ("보람 학생 상담", True),
        ("하늘 엄마와 통화", True),
        ("하늘아 이리 와", True),
    ],
)
def test_보통_낱말과_같은_이름은_사람을_가리킬_때만_가린다(tmp_path, text, hidden):
    listed = _listed(tmp_path, ["김하늘", "이한결", "박지수", "최가을", "한정원", "윤보람"])
    out = _send(tmp_path, text, listed)
    assert (out["texts"]["text"] != text) == hidden, out["texts"]["text"]
    if hidden:
        assert len(out["pairs"]) == 1 and not any(
            name in out["texts"]["text"] for name in ("하늘", "한결", "지수", "가을", "정원", "보람")
        )


def test_이름이_겹치면_잇지_않고_따로_가리고_온전한_이름과_함께_나오면_같은_사람이다(tmp_path):
    listed = _listed(tmp_path, ["김민준", "이민준", "박서연"])
    out = _send(tmp_path, "민준이가 숙제를 안 냈다.", listed)
    assert "민준" not in out["texts"]["text"] and [p["real"] for p in out["pairs"]] == ["민준"]
    out = privacy.send(str(tmp_path / "둘.json"), True, {"text": "박서연 상담. 서연이는 요즘 밝다."}, [], roster=listed)
    assert "서연" not in out["texts"]["text"]
    assert [p["real"] for p in out["pairs"]] == ["박서연"]


def test_풀어_둔_이름은_그_일에서_가리지_않고_새로_등록하면_다시_가린다(tmp_path):
    listed, book = _listed(tmp_path, ["김하늘"]), str(tmp_path / "이름표.json")
    assert [p["real"] for p in privacy.preview(book, True, {"text": "김하늘 건 정리"}, [], roster=listed)["pairs"]] == [
        "김하늘"
    ]
    assert privacy.preview(book, True, {"text": "김하늘 건 정리"}, [], free=["김하늘"], roster=listed)["pairs"] == []
    assert _send(tmp_path, "김하늘 건 정리", listed, free=["김하늘"])["texts"]["text"] == "김하늘 건 정리"
    assert "김하늘" in roster.sweep([book], listed)
    assert "김하늘" not in _send(tmp_path, "김하늘 건", listed)["texts"]["text"]


def test_보호를_끈_일은_등록한_이름이_보여도_그대로_보내고_켠_일은_먼저_놓은_자료도_다시_살핀다(tmp_path):
    listed = _listed(tmp_path, ["편소이"])
    assert (
        privacy.send(str(tmp_path / "끈.json"), False, {"text": "편소이 건"}, [], roster=listed)["texts"]["text"]
        == "편소이 건"
    )
    placed = tmp_path / "자료" / "기록.txt"
    placed.parent.mkdir()
    placed.write_text("편소이 면담 기록", encoding="utf-8")
    assert (
        privacy.send(
            str(tmp_path / "끈.json"),
            False,
            {"text": "이어서 정리"},
            [],
            placed=[str(placed)],
            roster=listed,
            rescan=True,
        )["texts"]["text"]
        == "이어서 정리"
    )
    assert placed.read_text(encoding="utf-8") == "편소이 면담 기록"  # 보호를 끈 일은 먼저 놓은 자료도 바꾸지 않는다
    out = privacy.send(
        str(tmp_path / "켠.json"), True, {"text": "이어서 정리"}, [], placed=[str(placed)], roster=listed, rescan=True
    )
    assert "편소이" not in placed.read_text(encoding="utf-8") and out["added"][0] == "편소이"


def test_기억과_스킬_검사도_등록한_이름을_본다(tmp_path):
    listed = _listed(tmp_path, ["편소이"])
    assert privacy.check(["편소이 건은 짧게 쓴다"], roster=listed)["found"] == ["편소이"]
    assert privacy.check(["가정통신문은 두 쪽으로"], roster=listed)["bad"] == []
    # 이미 확인한 글에 있던 말이어도 등록한 학생 이름이면 건다. 명단을 넣기 전에 확인한 스킬을 다시 볼 때 쓴다.
    old = "편소이 건은 짧게 쓴다\n안전 업무"
    assert privacy.check([old], [old], roster=listed)["bad"] == [0] and privacy.check([old], [old])["bad"] == []
    # json에 \\u로 적은 이름도 AI가 읽는 대로 풀어서 본다
    assert privacy.check(['{"who": "\\ud3b8\\uc18c\\uc774"}'], roster=listed)["bad"] == [0]


def test_이름을_푼_뒤_명단에_넣으면_지난_대화에서_이름만_부른_말도_가린다(tmp_path):
    book, listed = str(tmp_path / "이름표.json"), tmp_path / "명단.json"
    said = "교사: 김민준 학생 상담 정리해 줘. 민준 학생은 요즘 밝아."
    privacy.send(book, True, {"text": said}, [], free=["김민준", "민준"])
    listed.write_text(json.dumps({"lists": [{"people": [{"name": "김민준"}]}]}, ensure_ascii=False), encoding="utf-8")
    roster.sweep([book], str(listed))
    assert (
        "민준"
        not in privacy.send(book, True, {"text": "이어서 해 줘", "said": said}, [], roster=str(listed))["texts"]["said"]
    )


def test_charges(tmp_path):
    """업무분장표: 합쳐진 부서 칸을 잇고, 머리글이 두 칸에 걸친 업무를 모두 읽는다."""
    from openpyxl import Workbook

    book = Workbook()
    sheet = book.active
    for row in (
        ["2027학년도 업무 분장"],
        ["부서", "업무", "성명", "교과", "업무 분장", None, "대체자"],
        ["교육\n정보부", "부장", "김가온", "정보", "NEIS 권한, 홈페이지", "컴퓨터실 관리", "이나래"],
        [None, "정보방송계", None, None, "수능방송, 정보공시", None, None],
        ["1학년부", "부장", "박다온", "수학", "학년 업무 총괄", None, None],
    ):
        sheet.append(row)
    sheet.merge_cells("E2:F2")
    sheet.merge_cells("A3:A4")
    book.save(tmp_path / "업무분장.xlsx")
    assert roster.charges(str(tmp_path / "업무분장.xlsx"))["rows"] == [
        {"place": "교육정보부 부장", "name": "김가온", "text": "NEIS 권한, 홈페이지, 컴퓨터실 관리"},
        {"place": "교육정보부 정보방송계", "name": "", "text": "수능방송, 정보공시"},
        {"place": "1학년부 부장", "name": "박다온", "text": "학년 업무 총괄"},
    ]
    # 순번이 있고, 한 사람의 업무가 여러 줄이며, 업무 값이 머리글과 같은 표
    listed = tmp_path / "목록.csv"
    listed.write_text(
        '업무분장,,,\n순번,부서,성명,담당업무\n\n1,교무부,김가온,시간표 작성\n2,,,업무분장\n3,,이나래,"성적 처리\n고사 운영"\n',
        encoding="utf-8",
        newline="\r\n",
    )
    assert roster.charges(str(listed))["rows"] == [
        {"place": "교무부", "name": "김가온", "text": "시간표 작성"},
        {"place": "교무부", "name": "김가온", "text": "업무분장"},
        {"place": "교무부", "name": "이나래", "text": "성적 처리\n고사 운영"},
    ]
    # 이름 칸이 업무 오른쪽에 있고 윗줄과 합쳐져 있으면 이름을 잇고, 그냥 빈 이름은 비워 둔다
    book = Workbook()
    sheet = book.active
    for line in (
        ["연번", "부서", "담당업무", "성명"],
        [1, "교무부", "학사일정", "김가온"],
        [2, "교무부", "시간표", None],
        [3, None, "충원 예정 업무", None],
    ):
        sheet.append(line)
    sheet.merge_cells("D2:D3")
    sheet.merge_cells("B3:B4")
    later = book.create_sheet("둘째")
    for line in (["연번", "부서", "담당업무", "성명"], [1, None, "공통 업무", None]):
        later.append(line)
    gap = book.create_sheet("셋째")  # 제목 위아래의 빈 줄과 왼쪽 빈 열
    for at, value in {
        "C3": "2026 업무분장표",
        "C6": "담당업무",
        "D6": "성명",
        "C7": "연수",
        "D7": "박다온",
        "C8": "방송",
    }.items():
        gap[at] = value
    gap.merge_cells("D7:D8")
    behind = tmp_path / "뒤.xlsx"
    book.save(behind)
    assert [(row["name"], row["text"]) for row in roster.charges(str(behind))["rows"]] == [
        ("김가온", "학사일정"),
        ("김가온", "시간표"),
        ("", "충원 예정 업무"),
        ("", "공통 업무"),
        ("박다온", "연수"),
        ("박다온", "방송"),
    ]
    document = HwpxDocument.new()
    table = document.add_table(3, 2)
    for r, line in enumerate((("담당업무", "성명"), ("학사일정", "김가온"), ("시간표", ""))):
        for c, value in enumerate(line):
            table.cell(r, c).text = value
    table.merge_cells(1, 1, 2, 1)
    document.save(tmp_path / "뒤.hwpx")
    assert [row["name"] for row in roster.charges(str(tmp_path / "뒤.hwpx"))["rows"]] == ["김가온", "김가온"]
    # 업무 머리글은 학교마다 다르다. '업무'가 자리 이름으로도 쓰이면 더 자세한 머리글이 업무다
    behind = tmp_path / "뒤.csv"
    for head in ("주요 업무", "분장사무", "세부 업무 내용"):
        behind.write_text(f"순,부서,업무,성명,{head}\n1,교무부,학사계,김가온,연수\n", encoding="utf-8")
        assert roster.charges(str(behind))["rows"] == [{"place": "교무부 학사계", "name": "김가온", "text": "연수"}]
    # 맡은 일이 '업무분장'인 사람
    behind.write_text(
        "부서,성명,주요 업무\n교무부,김가온,학사일정\n교무부,이나래,업무분장\n연구부,박다온,연수\n", encoding="utf-8"
    )
    assert [(row["name"], row["text"]) for row in roster.charges(str(behind))["rows"]] == [
        ("김가온", "학사일정"),
        ("이나래", "업무분장"),
        ("박다온", "연수"),
    ]
    # 어느 쪽인지 모르면 지난해 것을 읽지 않는다
    behind.write_text("성명,전년도 업무,올해 업무\n김가온,학사일정과 시간표 작성,출결\n", encoding="utf-8")
    with pytest.raises(roster.EditError, match="업무분장 표"):
        roster.charges(str(behind))
    # 쪽마다 되풀이된 머리글
    behind.write_text(
        "부서,성명,업무\n교무부,김가온,학사일정\n부서,성명,업무\n교무부,이나래,시간표\n", encoding="utf-8"
    )
    assert [(row["name"], row["text"]) for row in roster.charges(str(behind))["rows"]] == [
        ("김가온", "학사일정"),
        ("이나래", "시간표"),
    ]
    behind.write_text("성명,업무용 전화\n김가온,02-000-0000\n", encoding="utf-8")
    with pytest.raises(roster.EditError, match="업무분장 표"):
        roster.charges(str(behind))
    empty = tmp_path / "빈.csv"
    # 업무가 없는 명단은 읽지 않는다
    empty.write_text("번호,성명,주소\n1,김가온,서울시 어느구 어느길 12\n", encoding="utf-8")
    with pytest.raises(roster.EditError, match="업무분장 표"):
        roster.charges(str(empty))
    empty.write_text("가,나\n1,2\n", encoding="utf-8")
    with pytest.raises(roster.EditError, match="업무분장 표"):
        roster.charges(str(empty))


def test_같은_글과_명단이면_실행할_때마다_같은_번호를_준다():
    # 집합의 차례는 프로세스마다 다르다. 해시 씨앗을 바꿔 새로 띄워 본다.
    code = """
import privacy, roster
privacy.ner.Names._read = lambda self, group: None
roster.load = lambda path: ([{"name": n} for n in ("김하늘", "이한결", "박지수", "최가을", "한정원", "윤보람", "정보람")], [])
text = "보람아 하늘아 정원아 가을아 지수야 한결아"
book = privacy.Book()
roster.apply(book, privacy.ner.Names([text]), "", text)
print([(p["real"], p["fake"]) for p in book.pairs])
book = privacy.Book()
for n in range(1, 9):
    book.add(f"2030{n}", "학번")
for name in ("김하늘", "이한결", "박지수", "최가을"):
    book.add(name, "이름")
book.align(["20305 김하늘", "20306 이한결", "20307 박지수", "20308 최가을"], 0)
print([(p["real"], p["fake"]) for p in book.pairs])
"""
    made = [
        subprocess.run(
            [sys.executable, "-c", code],
            cwd=Path(roster.__file__).parent,
            env={**os.environ, "PYTHONHASHSEED": seed, "PYTHONIOENCODING": "utf-8"},
            capture_output=True,
            encoding="utf-8",
            check=True,
        ).stdout
        for seed in ("1", "2", "3")
    ]
    assert made[0].count("[학생1]") == 2 and made[0] == made[1] == made[2]


@pytest.mark.parametrize(
    "rows, names",
    [
        ([["번호", "성", "이름"], [1, "김", "가온"], [2, "남궁", "민"], [3, "이", "솔"]], ["김가온", "남궁민", "이솔"]),
        ([["이 름", "성 씨", "번호"], ["가온", "김", 1], ["여 우", "이", 2]], ["김가온", "이여우"]),
        ([["이름", "성", "이름", "성"], ["가온", "김", "나래", "이"]], ["김가온", "이나래"]),
        # 같은 성을 합친 칸
        (
            [["성", "", "이름"], ["김", "", "가온"], ["", "", "나래"], ["", "", "소피아"], ["이", "", "다온"]],
            ["김가온", "김나래", "소피아", "이다온"],
        ),
        ([["번호", "성명", ""], ["", "성", "이름"], [1, "김", "가온"]], ["김가온"]),
        ([["성", "이름"], ["김", "가온"], ["성", "이름"], ["이", "나래"]], ["김가온", "이나래"]),
        ([["성별", "이름"], ["남", "가온"], ["여", "나래"]], ["가온", "나래"]),
        # 성별을 '성'이라고 적었다
        ([["성", "이름"], ["남", "김가온"], ["여", "이솔"], ["여", "박나래"]], ["김가온", "이솔", "박나래"]),
        ([["성", "성명"], ["남", "김솔"], ["여", "이솔"]], ["김솔", "이솔"]),
        ([["성", "이름"], ["남", "김솔"], ["여", "박나래"]], ["김솔", "박나래"]),
        ([["성", "이름"], ["정", "정원"], ["김", "하늘"], ["이", "나래"]], ["정정원", "김하늘", "이나래"]),
        # 아래 표의 머리글에서 새로 정한다
        ([["번호", "성", "이름"], [1, "김", "가온"], ["번호", "성별", "성명"], [1, "남", "최봉"]], ["김가온", "최봉"]),
        # 이름 칸에 성까지 적었다
        ([["성", "이름"], ["김", "김솔"], ["최", "최봉"], ["박", "가온"]], ["김솔", "최봉", "박가온"]),
    ],
)
def test_성과_이름_칸이_나뉜_명단은_이어서_등록한다(tmp_path, rows, names):
    path = tmp_path / "명단.csv"
    path.write_text("\n".join(",".join(map(str, row)) for row in rows), encoding="utf-8")
    assert [p["name"] for p in roster.read(str(path))["people"]] == names


@pytest.mark.parametrize("groups, group", [(["2학년 1반", "2학년1반"], "2학년 1반"), (["2학년 1반", "2학년 2반"], "")])
def test_반이_여럿인_명단은_첫_반의_것으로_적지_않는다(tmp_path, groups, group):
    book = Workbook()
    book.remove(book.active)
    for n, title in enumerate(groups):
        sheet = book.create_sheet(f"표{n}")
        for row in ([f"{title} 명렬표"], ["번호", "성명"], [1, ("김가온", "이나래")[n]]):
            sheet.append(row)
    book.save(tmp_path / "명단.xlsx")
    out = roster.read(str(tmp_path / "명단.xlsx"))
    assert (out["group"], len(out["people"])) == (group, 2)


@pytest.mark.parametrize(
    "text, name",
    [
        ("김솔님 어머니께 보낼 문자 써 줘", "김솔"),
        ("김솔세특 초안 다듬어 줘", "김솔"),
        ("김솔보고서 정리해 줘", "김솔"),
        ("3반김솔 상담 일정", "김솔"),
        ("지율님 어머니께 보낼 문자 써 줘", "지율"),
        ("지율보고서 정리해 줘", "지율"),
        ("2학년3반지율 상담 일정", "지율"),
        ("표지율세특\n서한결세특\n박민세특\n김솔세특", "김솔"),
    ],
)
def test_다른_말에_붙여_쓴_두_글자_이름과_성을_뗀_이름도_가린다(tmp_path, text, name):
    out = _send(tmp_path, text, _listed(tmp_path, ["표지율", "김솔"]))
    assert name not in out["texts"]["text"]
    assert privacy.receive(str(tmp_path / "이름표.json"), out["texts"], [])["texts"]["text"] == text


@pytest.mark.parametrize(
    "text",
    [
        "이상기후를 조사한다.",
        "전부개정 법률의 신청서와 안내문",
        "정보공개 청구와 정보화 교육",
        "김치찌개와 김치전을 만든다.",
        "하늘색 도화지와 하늘공원 견학",
        "지수법칙과 지수방정식 단원",
        "이슬비가 내렸다. 이슬람 문화권",
        "보람찬 하루였다.",
        "3반이상 참여",
        "수상자가 많다.",
    ],
)
def test_이름과_글자가_같아도_다른_낱말의_앞_토막은_가리지_않는다(tmp_path, text):
    listed = _listed(
        tmp_path, ["이상", "전부", "정보", "안내", "신청", "김치", "김하늘", "박지수", "윤보람", "한이슬", "정수상"]
    )
    # 이미 아는 일에서도 같다
    _send(
        tmp_path,
        "이상 학생, 전부 학생, 정보 학생, 안내 학생, 신청 학생, 김치 학생, 김하늘, 박지수, 윤보람, 한이슬, 정수상",
        listed,
    )
    assert _send(tmp_path, text, listed)["texts"]["text"] == text


@pytest.mark.parametrize(
    "text",
    [
        "수상자는 김 솔 / 서 한 결입니다.",
        "참가자는 표 지 율, 서 한 결",
        "표·지·율, 서-한-결",
        "표　지　율과 서\u2009한\u2009결",
    ],
)
def test_띄어_쓴_이름이_나란히_있어도_명단의_이름은_모두_가린다(tmp_path, text):
    out = _send(tmp_path, text, _listed(tmp_path, ["표지율", "김솔", "서한결"]))
    assert not re.search("[율솔결]", out["texts"]["text"])
    assert privacy.receive(str(tmp_path / "이름표.json"), out["texts"], [])["texts"]["text"] == text


def test_주소와_파일_이름에_퍼센트로_적힌_이름도_가리고_주소는_그대로_되돌린다(tmp_path):
    listed, coded = _listed(tmp_path, ["표지율"]), quote("표지율")
    text = f"https://a.kr/f/{coded}.hwpx 를 참고해. 할인 50%와 https://a.kr/?q={quote('날씨')}"
    file = tmp_path / f"상담 {coded}.txt"
    file.write_text("가", encoding="utf-8")
    (tmp_path / "자료").mkdir()
    out = privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {"text": text, "nfd": "https://a.kr/" + quote(normalize("NFD", "표지율"))},
        [{"path": str(file), "name": file.name, "folder": str(tmp_path / "자료")}],
        roster=listed,
    )
    assert (
        out["texts"] == {"text": text.replace(coded, "[학생1]"), "nfd": "https://a.kr/[학생1]"}
        and out["files"][0]["name"] == "상담 [학생1].txt"
    )
    assert privacy.receive(str(tmp_path / "이름표.json"), out["texts"], [])["texts"]["text"] == text


def test_옛_한글_부호로_적은_주소의_이름도_가리고_그대로_되돌린다(tmp_path):
    text = f"https://a.kr/?q={quote('표지율', encoding='cp949')}&w={quote('날씨', encoding='cp949')} 와 https://a.kr/?q={quote('날씨', encoding='cp949')}"
    out = _send(tmp_path, text, _listed(tmp_path, ["표지율"]))["texts"]
    assert (
        quote("표지율", encoding="cp949") not in out["text"]
        and "[학생1]" in out["text"]
        and out["text"].endswith(text.split()[-1])
    )
    assert privacy.receive(str(tmp_path / "이름표.json"), out, [])["texts"]["text"] == text


def test_늘_가릴_말은_띄어쓰기가_달라도_가린다(tmp_path):
    assert (
        "그아이"
        not in _send(tmp_path, "무지개반 그아이 이야기", _listed(tmp_path, ["김솔"], ["무지개반 그 아이"]))["texts"][
            "text"
        ]
    )


def test_글과_표로_읽지_않는_자리에만_있는_명단의_이름도_사본에서_가린다(tmp_path):
    book = Workbook()
    book.active.append(["점수", 20315])
    book.active["B1"].number_format = '0"점 표지율"'
    book.save(tmp_path / "가.xlsx")
    (tmp_path / "자료").mkdir()
    listed = _listed(tmp_path, [{"name": "표지율", "number": "20315"}])
    privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {},
        [{"path": str(tmp_path / "가.xlsx"), "name": "가.xlsx", "folder": str(tmp_path / "자료")}],
        roster=listed,
    )
    assert "표지율" not in load_workbook(tmp_path / "자료" / "가.xlsx").active["B1"].number_format
    privacy.receive(
        str(tmp_path / "이름표.json"),
        {},
        [{"path": str(tmp_path / "자료" / "가.xlsx"), "target": str(tmp_path / "결과.xlsx")}],
    )
    assert "표지율" in load_workbook(tmp_path / "결과.xlsx").active["B1"].number_format


@pytest.mark.parametrize(
    "text",
    [
        "솔이가 오늘 다쳤어요.",
        "솔이는 수학을 잘함. 솔이의 태도가 좋음",
        "솔이한테 줄 상장",
        "솔이 어머니께 보낼 문자 써 줘",
        "김솔, 이민준이 다퉜고 솔이가 먼저 사과했다. 솔이랑 이야기함",
    ],
)
def test_한_글자_이름을_솔이라고_부른_곳도_같은_사람으로_가린다(tmp_path, text):
    out = _send(tmp_path, text, _listed(tmp_path, ["김솔", "표지율"]))
    assert "솔" not in out["texts"]["text"] and "학생이름" in out["texts"]["text"]
    assert privacy.receive(str(tmp_path / "이름표.json"), out["texts"], [])["texts"]["text"] == text


def test_한_글자_이름과_같은_낱말은_그_학생을_부른_일에서도_가리지_않는다(tmp_path):
    listed = _listed(tmp_path, ["최별", "김솔", "박은", "정봄", "김길", "최종", "박풀"])
    text = "별이 빛나는 밤\n솔이 울창한 산\n은이 금보다 싸다\n봄이 왔다\n길이가 길고 길이는 5cm"
    assert _send(tmp_path, text, listed)["texts"]["text"] == text
    assert _send(tmp_path, "별이가 울고 솔이가 웃었다. 은이는 가고 봄이는 왔다.\n" + text, listed)["texts"][
        "text"
    ].endswith("\n" + text)


@pytest.mark.parametrize(
    "text",
    [
        "풀이는 다음과 같다",
        pytest.param(
            "종이가 젖었다\n풀이는 다음과 같다",
            marks=pytest.mark.xfail(reason="지금 이름 모델이 아직 잘못 보는 말"),
        ),
        pytest.param("별이랑 달이랑 별이네", marks=pytest.mark.xfail(reason="지금 이름 모델이 아직 잘못 보는 말")),
    ],
)
def test_한_글자_이름과_같은_낱말은_짧은_글에서도_가리지_않는다(tmp_path, text):
    assert _send(tmp_path, text, _listed(tmp_path, ["최종", "박풀", "최별"]))["texts"]["text"] == text


def test_한_글자_이름이_같은_두_학생을_부르면_누구의_번호도_주지_않는다(tmp_path):
    out = _send(tmp_path, "김솔과 한솔이 다퉜고 솔이가 먼저 사과했다.", _listed(tmp_path, ["김솔", "한솔"]))
    assert "솔" not in out["texts"]["text"] and len(set(re.findall(r"\[\D+(\d+)\]", out["texts"]["text"]))) == 3


def test_칸에_벌려_적은_두_글자_이름도_명단에_있으면_가린다(tmp_path):
    text = "교탁\n김  솔\t표지율\t이\u3000안\n성명: 김  솔\n책상  정리\t이 안내문"
    out = _send(tmp_path, text, _listed(tmp_path, ["표지율", "김솔", "이안"]))
    assert not re.search("솔|이\u3000안", out["texts"]["text"]) and "책상  정리\t이 안내문" in out["texts"]["text"]
    assert privacy.receive(str(tmp_path / "이름표.json"), out["texts"], [])["texts"]["text"] == text


@pytest.mark.parametrize("hint", [None, "seen"])
def test_명단을_뒤늦게_넣어도_지난_말과_제목에서_성을_뗀_이름을_가린다(tmp_path, hint):
    book, title, listed = str(tmp_path / "이름표.json"), "가람 세특 다듬기", _listed(tmp_path, ["윤가람"])
    hints = {"text": "typed", **({"title": hint} if hint else {})}
    before = privacy.send(book, True, {"text": "안내문 써 줘", "title": title}, [], hints=hints)["texts"]["title"]
    assert before == title or not hint  # 새로 살피는 글에서는 명단이 없어도 찾을 수 있다
    roster.sweep([book], listed)
    assert (
        "가람"
        not in privacy.send(book, True, {"text": "이어서 해 줘", "title": title}, [], roster=listed, hints=hints)[
            "texts"
        ]["title"]
    )


def test_명단의_이름이_다른_말에_붙어_나오고_지난_글에도_있어도_보낸다(tmp_path):
    out = privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {"text": "한결세특 도와줘", "past": "한결 세특"},
        [],
        roster=_listed(tmp_path, ["서한결"]),
        hints={"text": "typed", "past": "seen"},
    )
    assert "한결" not in "".join(out["texts"].values())


def test_누름틀_안의_명단_자리를_채우면_한글이_인쇄하는_채운_글로_적는다(tmp_path, lists):
    source, target = tmp_path / "양식.hwpx", tmp_path / "결과.hwpx"
    doc = HwpxDocument.new()
    table = doc.add_table(1, 2)
    for column, prompt in enumerate(("[명단:이름]", "확인을 입력")):
        doc.fields.add(f"칸{column}", prompt=prompt, paragraph=table.cell(0, column).paragraphs[0])
    doc.save(str(source))
    roster.fill(str(source), str(target), lists, "가")
    fields = HwpxDocument.open(str(target)).fields.all
    assert [f.filled for f in fields] == [True, False] * 2 and not any("명단" in f.value for f in fields)


@pytest.mark.athena
def test_줄을_늘리지_못하는_엑셀_빈틀은_무엇_때문인지_알린다(tmp_path):
    book = Workbook()
    book.active.append(["번호", "성명"])
    book.active.append(["[명단:번호]", "[명단:성명]"])
    book.active.print_area = "A1:B2"
    book.active.auto_filter.ref = "A1:B2"
    book.save(tmp_path / "틀.xlsx")
    (tmp_path / "명단.json").write_text(
        json.dumps(
            {
                "lists": [
                    {"id": "a", "people": [{"name": name, "no": n} for n, name in enumerate(("김가상", "이가상"), 1)]}
                ]
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    with pytest.raises(EditError, match="자동 필터, 인쇄 영역"):
        roster.fill(str(tmp_path / "틀.xlsx"), str(tmp_path / "결과.xlsx"), str(tmp_path / "명단.json"))


@pytest.mark.athena
def test_번호_칸이_없으면_학번의_끝이_번호이고_한_표의_같은_이름은_알린다(tmp_path):
    source, target, lists = tmp_path / "틀.xlsx", tmp_path / "채움.xlsx", tmp_path / "명단.json"
    book = Workbook()
    book.active.append(["[명단:번호]", "[명단:이름]"])
    book.save(source)
    people = [{"name": "김가온", "number": "20103"}, {"name": "박다온", "number": "20106"}]
    lists.write_text(json.dumps({"lists": [{"id": "가", "people": people}]}), encoding="utf-8")
    roster.fill(str(source), str(target), str(lists), "가")
    assert [[c.value for c in row] for row in load_workbook(target).active] == [[3, "김가온"], [6, "박다온"]]

    book = Workbook()
    for row in (["반", "성명"], [1, "김가온"], [2, "김가온"], [2, "박다온"]):
        book.active.append(row)
    book.save(source)
    assert roster.read(str(source))["skipped"] == ["김가온(같은 이름이 또 있음)"]

    book = Workbook()  # 학번까지 같으면 과목마다 적은 같은 학생이다
    for row in (["학번", "성명", "과목"], [20103, "김가온", "국어"], [20103, "김가온", "수학"]):
        book.active.append(row)
    book.save(source)
    assert roster.read(str(source))["skipped"] == []


def test_학번_칸에_날짜_서식이_걸려도_학번으로_읽는다(tmp_path):
    book = Workbook()
    book.active.append(["학번", "성명"])
    book.active.append([20103, "김가온"])
    book.active["A2"].number_format = "yyyy-mm-dd"
    book.save(tmp_path / "명단.xlsx")
    assert roster.read(str(tmp_path / "명단.xlsx"))["people"] == [{"name": "김가온", "number": "20103"}]


@pytest.mark.parametrize(
    "text",
    ["윤 선생님, 김윤 학생 상담입니다. 윤이가 결석했습니다.", "학생: 최이\n이이가 결석했습니다."],
)
def test_선생님의_성이나_이와_같은_한_글자_이름도_부른_곳을_가린다(tmp_path, text):
    made = privacy.send(str(tmp_path / "이름표.json"), True, {"0": text}, [])["texts"]["0"]
    assert "윤" not in made and "이이가" not in made


@pytest.mark.parametrize("hint", ["typed", None])
def test_선생님의_성과_같은_학생_이름을_선생님의_온전한_이름으로_되돌리지_않는다(tmp_path, hint):
    text = "윤하람 선생님과 김윤 학생이 왔다. 윤 선생님이 상담했다. 윤이가 결석했다."
    made = privacy.send(str(tmp_path / "이름표.json"), True, {"0": text}, [], hints={"0": hint})["texts"]["0"]
    assert privacy.Book(tmp_path / "이름표.json").unmask(made, literal=False) == text


@pytest.mark.parametrize("known", [False, True])
def test_선생님의_성과_같은_학생_이름에_제_표시를_준다(tmp_path, known):
    path, listed = tmp_path / "이름표.json", _listed(tmp_path, ["김윤"]) if known else ""
    ask = lambda text: privacy.send(str(path), True, {"0": text}, [], roster=listed, hints={"0": "typed"})["texts"]["0"]
    back = lambda text: privacy.Book(path).unmask(text, literal=False)
    first = ask("윤하람 선생님이 왔다. 윤 선생님이 상담했다.")
    teacher = re.findall(r"\[[^]]+\]", first)[-1]
    assert back(f"{teacher}은 연수에 간다.") == "윤하람은 연수에 간다."
    second = ask("김윤 학생이 왔다. 윤이가 결석했다.")
    student = re.findall(r"\[[^]]+\]", second)[-1]
    assert student != teacher and back(second) == "김윤 학생이 왔다. 윤이가 결석했다."
    # 앞서 준 선생님의 표시는 뜻이 바뀌지 않는다
    assert back(f"{teacher}은 연수에 간다.") == "윤하람은 연수에 간다."
    # 성이 같은 선생님이 더 와도 학생 이름은 계속 가린다
    third = ask("윤가온 선생님이 왔다. 윤이랑 상담했다.")
    assert f"{student}이랑" in third


def test_성이_같은_다른_학생의_온전한_이름으로_이어지지_않는다(tmp_path):
    path = tmp_path / "이름표.json"
    ask = lambda text: privacy.send(str(path), True, {"0": text}, [], hints={"0": "typed"})["texts"]["0"]
    ask("윤하람 학생이 발표했다. 윤 학생이 상을 받았다.")
    made = re.findall(r"\[[^]]+\]", ask("김윤 학생의 출결 기록이다. 윤이가 결석했다."))
    # 공문에는 [학생이름1]을 [학생1]로 쓰게 한다(prompts.cjs)
    assert made[1].replace("이름", "") == made[0]
    assert privacy.Book(path).unmask(f"결석자: {made[1].replace('이름', '')}", literal=False) == "결석자: 김윤"


def test_학생을_먼저_보내도_성만_부른_선생님에게_학생의_표시를_주지_않는다(tmp_path):
    path = tmp_path / "이름표.json"
    ask = lambda text: privacy.send(str(path), True, {"0": text}, [], hints={"0": "typed"})["texts"]["0"]
    student = re.findall(r"\[[^]]+\]", ask("윤하람 선생님이 담임이다. 김윤 학생이 왔다. 윤이가 결석했다."))[-1]
    made = ask("윤 선생님이 상담했고 윤이가 왔다.")
    assert f"{student} 선생님" not in made and f"{student}이가 왔다." in made


def test_앞의_판이_만든_이름표를_이어_써도_바르게_되돌리고_가리라는_말을_가린다(tmp_path):
    path = tmp_path / "이름표.json"
    book = privacy.Book(path)
    book.pairs = [
        {"kind": "교사", "fake": "[교사1]", "real": "윤하람"},
        {"kind": "교사", "fake": "[교사이름1]", "real": "윤", "given": True, "also": ["called"]},
        {"kind": "학생", "fake": "[학생1]", "real": "김윤"},
        {"kind": "학생", "fake": "[학생3]", "real": "솔", "near": [["1조는 ", ", 민재다."]]},
    ]
    book.save()
    book = privacy.Book(path)
    assert book.unmask("[교사이름1]이가 결석했다.", literal=False) == "윤이가 결석했다."
    assert book.mask("윤이가 결석했다.") == "[학생이름1]이가 결석했다."
    assert book.unmask("1조는 [학생3]이다.", literal=False) == "1조는 솔이다."
    made = privacy.send(str(path), True, {"0": "2조 솔"}, [], hide=["솔"], hints={"0": "typed"})["texts"]["0"]
    assert "솔" not in made and privacy.Book(path).unmask(made, literal=False) == "2조 솔"


@pytest.mark.parametrize("learned", [False, True])
def test_앞의_판에서_가리라고_고른_말은_이어_써도_가린다(tmp_path, learned):
    path = tmp_path / "이름표.json"
    book = privacy.Book(path)
    book.pairs = [
        {"kind": "교사", "fake": "[교사1]", "real": "윤하람"},
        {"kind": "교사", "fake": "[교사이름1]", "real": "윤", "given": True, "also": ["called"], "explicit": True},
        {"kind": "학생", "fake": "[학생1]", "real": "김윤"},
    ]
    book.save()
    mine, known = (tmp_path / "새.json", [str(path)]) if learned else (path, [])
    for _ in range(2):  # 저장하고 다시 열어도
        made = privacy.send(str(mine), True, {"0": "2조 윤"}, [], known=known, hints={"0": "typed"})["texts"]["0"]
        assert "윤" not in made and privacy.Book(mine).unmask(made, literal=False) == "2조 윤"


def test_다른_사람의_성으로_부른_말에_한_글자_이름의_표시를_주지_않는다(tmp_path):
    path = tmp_path / "이름표.json"
    ask = lambda text: privacy.send(str(path), True, {"0": text}, [], hints={"0": "typed"})["texts"]["0"]
    ask("홍임 학생이 왔다. 임이가 결석했다.")
    for text in ("임지안 학생이 발표했다. 임 학생이 상을 받았다.", "임가온 선생님이 왔다. 임 선생님이 상담했다."):
        made = ask(text)
        mark = re.findall(r"\[[^]]+\]", made)[-1]
        assert privacy.Book(path).unmask(made, literal=False) == text
        assert len(re.findall(r"\[[^]]+\]", made)) < 2 or privacy.Book(path)._fake[mark]["real"] == "임"
        assert privacy.Book(path).unmask(mark.replace("이름", ""), literal=False) != "홍임"


def test_명단에_부호가_붙은_로마자_이름도_읽는다(tmp_path):
    path = tmp_path / "명단.csv"
    path.write_text("번호,이름\n1,José Peña\n2,Nguyễn Văn An\n3,김민준\n", encoding="utf-8")
    out = roster.read(str(path))
    assert [p["name"] for p in out["people"]] == ["José Peña", "Nguyễn Văn An", "김민준"] and not out["skipped"]


def sender(tmp_path, people):
    """명단을 등록하고 글을 가린다. 되돌리면 글자까지 같은지도 본다."""
    listed = tmp_path / "명단.json"
    listed.write_text(
        json.dumps({"lists": [{"id": "a", "name": "반", "people": [{"name": n} for n in people]}]}), encoding="utf-8"
    )

    def send(text):
        path = str(tmp_path / f"{len(list(tmp_path.iterdir()))}.json")
        made = privacy.send(path, True, {"t": text}, [], roster=str(listed))["texts"]["t"]
        assert privacy.Book(path).unmask(made) == text
        return made

    return send


def test_명단의_외국_이름은_영어_글에서_앞_이름만_적거나_성을_먼저_적어도_가린다(tmp_path):
    send = sender(tmp_path, ["Emily Carter", "Will Chen", "An Nguyen", "Noah O'Brien", "김민준"])
    assert send("Emily finished early and helped the group.") == "[학생이름1] finished early and helped the group."
    made = send("Emily Carter was absent. Emily came late. Emily's book.")
    assert made == "[학생1] was absent. [학생이름1] came late. [학생이름1]'s book."
    assert send("| Chen, Will | 92 |") == "| [학생1] | 92 |"
    assert "Brien" not in send("O'Brien, Noah was absent.")
    # 더 긴 낱말과 소문자로 적은 보통 낱말, 명단에 없는 성만 적은 말은 그대로 둔다
    assert send("Goodwill matters. We will eat an apple. Mr. Smith called.").count("[") == 0
    assert send("An apple a day.") == "An apple a day."
    assert "[" not in send("They don't know. Don't run.")


def test_성을_먼저_적은_외국_이름은_이웃한_칸이나_가운데_이름을_자르지_않는다(tmp_path):
    send = sender(tmp_path, ["J. Kim", "J. Park", "Mary Smith", "Mary Ann Smith", "Don Reed"])
    made = send("교사,학생,점수\nKim, J. Park,90\n")
    assert "Park" not in made and "Kim" in made  # 성만 적은 칸은 가리지 않는다
    for text in ("| Smith, Mary Ann | 92 |", "Smith, Mary Ann was late.", "Smith, Mary was late."):
        assert not [word for word in ("Smith", "Mary", "Ann") if word in send(text)]
    assert send("Don't run. They don't know.").count("[") == 0


def test_성을_먼저_적은_이름은_나온_자리마다_누구인지_본다(tmp_path):
    send = sender(tmp_path, ["J. KIM", "J. Carter", "J. Park", "Ana de la Cruz"])
    assert re.fullmatch(r"Kim, \[학생\d\]'s essay", send("Kim, J. Carter's essay"))
    made = send("교사,학생\nKim, J. Park\n\nKim, J. was absent. de la Cruz, Ana was late.")
    assert made.count("Kim") == 1 and not [word for word in ("Park", "J.", "Cruz", "Ana") if word in made]


@pytest.mark.parametrize("name", ["Carter, Emily", "EMILY CARTER", "emily carter", "CARTER, EMILY"])
def test_명단에_성을_먼저_적거나_한_가지_크기로만_적은_외국_이름도_가린다(tmp_path, name):
    send = sender(tmp_path, [name, "will torven"])
    for text in (name, "Emily Carter was late.", "Emily was late.", "| Carter, Emily | 92 |"):
        assert not [word for word in ("Emily", "Carter", "EMILY", "CARTER", "emily", "carter") if word in send(text)]
    send = sender(tmp_path, ["EMILY MCDONALD"])
    for text in ("EMILY was late.", "Emily McDonald was late.", "McDonald, Emily"):
        assert not re.search("emily|mcdonald", send(text), re.I)


def test_명단과_대소문자가_다른_보통_낱말이나_하이픈_이름을_잘라_가리지_않는다(tmp_path):
    send = sender(tmp_path, ["May Martin", "Martin Shaw"])
    assert re.fullmatch(r"When may \[학생\d\] leave\?", send("When may Martin Shaw leave?"))
    send = sender(tmp_path, ["Ann Hall", "ANN-MARIE DOYLE"])
    assert re.fullmatch(r"담당,이름,점수\nHALL, \[학생\d\],90", send("담당,이름,점수\nHALL, ANN-MARIE DOYLE,90"))
    send = sender(tmp_path, ["Will", "An", "Ai"])
    assert "[" not in send("We will eat an apple. AI 수업을 했다.")


def test_명단_파일에_성을_먼저_적은_외국_이름도_읽는다(tmp_path):
    path = tmp_path / "명단.csv"
    path.write_text('이름\n"Carter, Emily"\nNoah O\'Brien\n', encoding="utf-8")
    assert [p["name"] for p in roster.read(str(path))["people"]] == ["Carter, Emily", "Noah O'Brien"]


def test_소문자로_적은_명단은_보통_낱말을_가리지_않는다(tmp_path):
    send = sender(tmp_path, ["will torven"])
    assert "[" not in send("We will eat.") and "Will" not in send("Will was late.")
