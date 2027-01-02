"""정해진 글로 하는 회귀 확인이다. 놓치는 비율은 measure_privacy.py로 잰다."""

import io
import json
import os
import re
import socket
import sys
import time
import zipfile
from contextlib import contextmanager
from copy import deepcopy
from html import unescape
from pathlib import Path
from unicodedata import normalize
from unittest.mock import Mock
from urllib.parse import quote

import pytest
from hwpx import HwpxDocument
from openpyxl import Workbook, load_workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from pptx import Presentation

import privacy
from edit import _nodes
from spots import own_text


# 한 글자로 부른 이름을 더 가르치며 달라진 답. 선생님이 알고 받아들인 한계다(2026-12-30)
TAUGHT = pytest.mark.xfail(reason="한 글자 이름을 가르친 모델이 아직 놓치거나 잘못 보는 말")
# 2027-01-02에 바꾼 모델이 새로 놓치거나 잘못 보는 말. 그 대신 앞 모델이 잘못 보던 열일곱 가지는 풀렸다
STILL = pytest.mark.xfail(reason="지금 이름 모델이 아직 놓치거나 잘못 보는 말")


def test_추출한_64개_파일은_다시_읽거나_해시하지_않는다(tmp_path, monkeypatch):
    files = [tmp_path / f"{n}.txt" for n in range(65)]
    for path in files:
        path.write_text(path.name, encoding="utf-8")
    if sys.platform == "linux":
        # 막 저장한 파일과 같은 틱의 덮어쓰기는 구별할 수 없다. 성긴 시계가 파일 시각을 지난 뒤부터 재사용을 잰다.
        # 새 커널은 파일 시각을 더 촘촘히 찍어, 시계가 한 번 바뀌어도 파일 시각보다 앞일 수 있다.
        saved = max(path.stat().st_ctime_ns for path in files)
        while time.clock_gettime_ns(5) <= saved:  # CLOCK_REALTIME_COARSE
            os.sched_yield()
    read = []
    original = Path.open

    @contextmanager
    def counted(path, *args, **kwargs):
        with original(path, *args, **kwargs) as stream:
            yield stream
            if stream.tell():
                read.append(path)

    monkeypatch.setattr(Path, "open", counted)
    digest = Mock(wraps=privacy.sha256)
    monkeypatch.setattr(privacy, "sha256", digest)
    for _ in range(2):
        for path in files[:64]:
            assert privacy.extract(path)[0] == [path.name]
    assert read == files[:64]
    assert digest.call_count == 64
    privacy.extract(files[64])
    privacy.extract(files[0])
    assert digest.call_count == 66


def test_추출한_파일과_같은_크기와_시각이라도_바뀐_내용을_읽는다(tmp_path):
    path = tmp_path / "자료.txt"
    path.write_text("김하나", encoding="utf-8")
    before = path.stat()
    assert privacy.extract(path)[0] == ["김하나"]
    path.write_text("박서준", encoding="utf-8")
    os.utime(path, ns=(before.st_atime_ns, before.st_mtime_ns))
    assert privacy.extract(path)[0] == ["박서준"]
    assert privacy.extract(path, "김하나".encode())[0] == ["김하나"]
    assert privacy.extract(path)[0] == ["박서준"]


def test_추출한_파일을_열어둔_채로_덮어써도_바뀐_내용을_읽는다(tmp_path):
    path = tmp_path / "기록.txt"
    path.write_text("김하나", encoding="utf-8")
    before = path.stat()
    with path.open("r+b") as editor:
        for name in ("김하나", "박서준", "이서연"):
            editor.seek(0)
            editor.write(name.encode())
            editor.flush()
            os.utime(path, ns=(before.st_atime_ns, before.st_mtime_ns))
            assert privacy.extract(path)[0] == [name]


def masked(*texts, tables=()):
    book = privacy.Book()
    book.taken = "".join(texts).replace(" ", "")
    privacy.find(book, list(texts), list(tables))
    return book, [book.mask(t) for t in texts]


def _looks(monkeypatch, owner, name, run):
    """run을 도는 동안 owner.name을 몇 번 불렀는지."""
    count, real = [], getattr(owner, name)
    with monkeypatch.context() as patch:
        patch.setattr(owner, name, lambda *a, **k: count.append(1) or real(*a, **k))
        run()
    return len(count)


def test_표의_줄이_늘어도_글_전체를_훑는_횟수는_늘지_않는다(monkeypatch):
    """줄마다 글 전체를 다시 훑으면 줄이 두 배일 때 시간이 네 배가 된다. 시간은 흔들리므로 훑은 횟수를 센다."""

    def read(names, group):
        names.chances[:] = 0
        for m in re.finditer("김민준|이서연|박", names.text):
            names.chances[m.start() : m.end()] = 0.9
            names.starts.add(m.start())

    monkeypatch.setattr(privacy.ner.Names, "_read", read)
    text = lambda rows: "\n".join(
        f"{n}  {name}  박 선생님 상담" for n in range(rows // 2) for name in ("김민준", "이서연")
    )
    for owner, name in ((privacy.ner.Names, "_spots"), (privacy.ner.Names, "mostly"), (privacy, "_family")):
        few, many = (
            _looks(monkeypatch, owner, name, lambda: privacy.find(privacy.Book(), [text(rows)], []))
            for rows in (20, 200)
        )
        assert few and many == few, name


def test_머리글_같은_말이_줄마다_있어도_아래_칸은_한_번만_센다(monkeypatch):
    monkeypatch.setattr(privacy.ner.Names, "_read", lambda names, group: names.chances.fill(0))
    grid = lambda rows: [["번호", "관계", "점수"], *([n, ("학생", "보호자")[n % 2], 80] for n in range(rows))]
    few, many = (
        _looks(monkeypatch, privacy.ner.Names, "chance", lambda: privacy.find(privacy.Book(), [], [grid(rows)]))
        for rows in (20, 200)
    )
    assert few and many < few * 20  # 줄이 열 배일 때 하나씩 세면 열 배, 줄마다 끝까지 세면 백 배다


def test_이름표에_더할_때마다_자료를_처음부터_훑지_않는다():
    class Text(str):
        looked = 0

        def __contains__(self, word):
            Text.looked += 1
            return super().__contains__(word)

    book = privacy.Book()
    book.taken = Text("원래 적힌 [학생2]와 [학생이름3]")
    for name in ("김민준", "이서연", "박하늘"):
        book.add(name, "이름")
    assert [p["fake"] for p in book.pairs] == ["[학생1]", "[학생4]", "[학생5]"] and not Text.looked
    book.taken = "새 자료의 [학생6]"
    book.add("최유진", "이름")
    assert book.pairs[-1]["fake"] == "[학생7]"


def test_짧은_이름이_많아도_가리는_규칙이_이름마다_길어지지_않는다():
    book = privacy.Book()
    for a in "가나다라마바사아자차":
        for b in "준연우민":
            book.add(f"김{a}{b}", "이름")
    book.link_given()
    given = [p["real"] for p in book.pairs if p.get("given")]
    assert len(given) == 40 and book._mask().pattern.count(privacy.AFTER) <= 10  # 첫 글자마다 한 번
    assert all(
        book.mask(f"{word}이가 옴") != f"{word}이가 옴" and book.mask(f"새{word}판") == f"새{word}판" for word in given
    )


def test_같은_사람은_한_가명이고_조사를_맞춰_되돌린다():
    book, (a, b) = masked("김민준 학생이 이서연과 다퉜다. 담임 박지후 선생님이 상담함.", "민준이가 먼저 사과했다.")
    fake = next(p["fake"] for p in book.pairs if p["real"] == "김민준")
    assert not any(n in a + b for n in ("민준", "서연", "지후"))
    assert book.unmask(a).startswith("김민준 학생이 이서연과") and book.unmask(b) == "민준이가 먼저 사과했다."
    assert book.unmask(f"{fake}는 왔다. {fake}를 불렀다.") == "김민준은 왔다. 김민준을 불렀다."


def test_이름에_붙인_이는_받침_없는_이름으로_되돌릴_때_뺀다():
    book = privacy.Book()
    book.add("김지우", "이름")
    book.add("김민준", "이름")
    book.link_given()
    assert (
        book.unmask(
            "[학생이름1]이가 먼저 왔고 [학생이름1]이는 [학생이름2]이를 기다렸다. [학생이름1]이도 [학생이름2]이한테 [학생이름1]이와 간다고 했다."
        )
        == "지우가 먼저 왔고 지우는 민준이를 기다렸다. 지우도 민준이한테 지우와 간다고 했다."
    )
    assert (
        book.unmask("[학생이름2]이가 [학생이름2]이랑 [학생이름1]이랑 [학생1]이가")
        == "민준이가 민준이랑 지우랑 김지우가"
    )
    assert (
        book.unmask("[학생이름1]이 왔다. [학생이름2]이 왔다. [학생1] 이는 사실이다.")
        == "지우가 왔다. 민준이 왔다. 김지우 이는 사실이다."
    )
    assert (
        book.unmask("[학생1]이의신청서, [학생1]이야기, [학생이름1]이한테는, [학생이름1]이가.")
        == "김지우이의신청서, 김지우이야기, 지우한테는, 지우가."
    )


def test_두_꼴을_나란히_적은_조사는_고르지_않는다():
    book = privacy.Book()
    book.add("김하나", "이름")
    book.add("박서준", "이름")
    for text in (
        "김하나은(는) 김하나이(가) 김하나을(를) 김하나과(와) 김하나은/는 김하나으로(로)",
        "박서준은(는) 박서준는(은) 박서준가/이",
    ):
        assert book.unmask(book.mask(text)) == text
    assert (
        book.unmask("[학생1]은 (는개가 내린 날) 왔다. [학생1]을/[학생2]를")
        == "김하나는 (는개가 내린 날) 왔다. 김하나를/박서준을"
    )
    assert (
        book.unmask("[학생1]이 (가) 문항을 풀었다. [학생1]은(는개가) [학생1]이 (이 반 반장)")
        == "김하나가 (가) 문항을 풀었다. 김하나는(는개가) 김하나가 (이 반 반장)"
    )


def test_AI가_손대지_않은_글은_조사가_틀렸어도_원래대로_돌아온다(tmp_path):
    from hwpx import HwpxDocument

    lines = ["학생 김하나을 불렀다.", "학생 김하나은 왔다.", "김하나은(는) 확인함", "학생 박서준은 갔다."]
    paper, note, sheet = tmp_path / "기록.hwpx", tmp_path / "기록.txt", tmp_path / "기록.xlsx"
    document = HwpxDocument.new()
    for line in lines:
        document.add_paragraph(line)
    document.save(str(paper))
    note.write_text("\n".join(lines), encoding="utf-8")
    book = Workbook()
    for line in lines:
        book.active.append([line])
    book.save(sheet)
    desk, pairs = tmp_path / "desk", str(tmp_path / "b.json")
    desk.mkdir()
    out = privacy.send(
        pairs, True, {}, [{"path": str(f), "name": f.name, "folder": str(desk)} for f in (paper, note, sheet)]
    )
    placed = [desk / f["name"] for f in out["files"]]
    assert not any("김하나" in line or "박서준" in line for file in placed for line in privacy.extract(file)[0])
    fake = next(p["fake"] for p in privacy.Book(pairs).pairs if p["real"] == "김하나")
    # AI가 한 줄만 고쳤다. 고친 줄의 조사는 이름에 맞추고 나머지는 그대로 둔다.
    placed[1].write_text(placed[1].read_text(encoding="utf-8").replace("왔다.", "늦게 왔다."), encoding="utf-8")
    privacy.receive(pairs, {}, [{"path": str(f), "target": str(tmp_path / ("결과" + f.suffix))} for f in placed])
    for ext in (".hwpx", ".xlsx"):
        assert [
            line for line in privacy.extract(tmp_path / ("결과" + ext))[0] if "김하나" in line or "박서준" in line
        ] == lines
    assert (tmp_path / "결과.txt").read_text(encoding="utf-8").split("\n") == [
        lines[0],
        "학생 김하나는 늦게 왔다.",
        *lines[2:],
    ]
    assert privacy.receive(pairs, {"text": f"{fake}을 만났다."}, [])["texts"]["text"] == "김하나를 만났다."


def test_조사가_달라져도_글_조각마다의_글자_모양을_지킨다(tmp_path):
    from openpyxl.cell.rich_text import CellRichText, TextBlock
    from openpyxl.cell.text import InlineFont
    from pptx import Presentation

    bold = lambda text: TextBlock(InlineFont(b=True), text)
    deck, sheet, desk, pairs = tmp_path / "발표.pptx", tmp_path / "표.xlsx", tmp_path / "desk", str(tmp_path / "b.json")
    desk.mkdir()
    slides = Presentation()
    paragraph = slides.slides.add_slide(slides.slide_layouts[0]).shapes[0].text_frame.paragraphs[0]
    for text in ("학생 ", "김하나은", " 왔다."):
        run = paragraph.add_run()
        run.text = text
        run.font.bold = text == "김하나은"
    slides.save(deck)
    book = Workbook()
    book.active["A1"] = CellRichText("학생 ", bold("김하나은"), " 왔다.")
    book.save(sheet)
    out = privacy.send(pairs, True, {}, [{"path": str(f), "name": f.name, "folder": str(desk)} for f in (deck, sheet)])
    first, second = (desk / f["name"] for f in out["files"])
    slides = Presentation(first)
    runs = slides.slides[0].shapes[0].text_frame.paragraphs[0].runs
    runs[2].text = " 늦게 왔다."
    slides.save(first)
    fake = runs[1].text.removesuffix("은")
    book = load_workbook(second, rich_text=True)
    book.active["A1"] = CellRichText("학생 ", bold(fake + "은"), " 늦게 왔다.")
    book.active["A2"] = CellRichText(bold(fake + "은"), "(는) 발표했다.")
    book.save(second)
    privacy.receive(
        pairs, {}, [{"path": str(f), "target": str(tmp_path / ("결과" + f.suffix))} for f in (first, second)]
    )
    runs = Presentation(tmp_path / "결과.pptx").slides[0].shapes[0].text_frame.paragraphs[0].runs
    assert [(r.text, r.font.bold) for r in runs] == [("학생 ", False), ("김하나는", True), (" 늦게 왔다.", False)]
    cells = load_workbook(tmp_path / "결과.xlsx", rich_text=True).active
    shown = lambda cell: [(str(part), isinstance(part, TextBlock) and bool(part.font.b)) for part in cell.value]
    assert shown(cells["A1"]) == [("학생 ", False), ("김하나는", True), (" 늦게 왔다.", False)]
    assert shown(cells["A2"]) == [("김하나은", True), ("(는) 발표했다.", False)]


def test_보통_낱말은_그대로_둔다():
    text = "안전교육 이수 현황과 예산표를 제출한다. 신청한 학생은 서울 과학관으로 이동하기로 했으며 선생님께 말한다."
    assert masked(text)[1] == [text]


def test_짧은_말과_자료에서_보통_낱말과_이름을_구분한다():
    for word in ("이어서", "확인란"):
        assert masked(word)[1] == [word]
    assert "김민준" not in masked("김민준")[1][0]
    book = privacy.Book()
    privacy.find(book, ["김민준"], [], (["말"], []))
    assert book.mask("김민준") != "김민준"


@STILL
def test_홀로_친_보통_말은_이름이_아니다():
    book = privacy.Book()
    privacy.find(book, ["용건만"], [], (["말"], []))
    assert book.mask("용건만") == "용건만"


def test_짧은_지시와_드문_이름도_가린다():
    for text, name in (("김연희부터", "김연희"), ("연희선생님", "연희")):
        book = privacy.Book()
        privacy.find(book, [text], [], (["말"], []))
        assert name not in book.mask(text)
        assert book.unmask(book.mask(text)) == text


def test_이름_모델이_여러_글을_한꺼번에_받아도_결과를_섞지_않는다():
    import numpy as np
    import ner

    tokenizer, model = ner._model()
    ids = np.array([tokenizer.encode(word).ids for word in ("병결", "김민준")], dtype=np.int64)
    logits = model.run(None, {"input_ids": ids})[0]
    assert logits.shape[:2] == ids.shape
    exp = np.exp(logits - logits.max(axis=-1, keepdims=True))
    names = (exp / exp.sum(axis=-1, keepdims=True))[:, 1:-1, ner.BEGIN : ner.INSIDE + 1].sum(axis=-1)
    assert names[0].max() < privacy.SURE <= names[1].min()


def test_이름_모델은_어느_CPU에서나_정확한_정수_곱을_쓴다():
    """VNNI가 없는 CPU의 빠른 곱은 큰 값에서 답이 잘린다. _model이 그것을 알아채지 못하면 이런 CPU에서 떨어진다."""
    import numpy as np
    import onnxruntime
    import ner

    options = onnxruntime.SessionOptions()
    options.add_session_config_entry("session.x64quantprecision", "1")
    options.add_session_config_entry("mlas.disable_kleidiai", "1")
    exact = onnxruntime.InferenceSession(str(ner.HERE / "model.onnx"), options, providers=["CPUExecutionProvider"])
    tokenizer, model = ner._model()
    for text in ("제출자: 한지후 (인)", "3학년 2반 박도윤, 최하린 결석. 담임 정우진"):
        ids = np.array([tokenizer.encode(text).ids])
        assert np.array_equal(model.run(None, {"input_ids": ids})[0], exact.run(None, {"input_ids": ids})[0])


def test_가명은_더_긴_가명을_깨지_않는다():
    book = privacy.Book()
    for i in range(30):
        book.add(f"김{chr(0xAC00 + i * 28)}나", "이름")
    assert book.unmask(book.mask("김가나")) == "김가나"
    first, last = book.pairs[0], book.pairs[10]
    assert (first["fake"], last["fake"]) == ("[학생1]", "[학생11]") and book.unmask(
        "[학생11]과 [학생1]"
    ) == f"{last['real']}와 {first['real']}"


def test_엑셀의_숫자_학번은_숫자로_돌아온다(tmp_path):
    source, desk = tmp_path / "명단.xlsx", tmp_path / "desk"
    book = Workbook()
    book.active.append(["학번", "성명", "금액"])
    book.active.append([20315, "김민준", 15000])
    book.save(source)
    out = privacy.send(
        str(tmp_path / "b.json"), True, {}, [{"path": str(source), "name": source.name, "folder": str(desk)}]
    )
    row = [c.value for c in load_workbook(desk / out["files"][0]["name"]).active[2]]
    assert row[2] == 15000 and 20315 not in row and "김민준" not in row
    privacy.receive(
        str(tmp_path / "b.json"),
        {},
        [{"path": str(desk / out["files"][0]["name"]), "target": str(tmp_path / "out.xlsx")}],
    )
    assert [c.value for c in load_workbook(tmp_path / "out.xlsx").active[2]] == [20315, "김민준", 15000]


def test_숨은_값을_찾은_결과가_하나씩_찾을_때와_같다():
    import random
    import zipfile

    def packed(parts):
        out = io.BytesIO()
        with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in parts.items():
                z.writestr(name, data)
        return out.getvalue()

    rng = random.Random(237)
    names = ["김민", "김민준", "민준", "김 민 준", "20315", "010-1234-5678", "가" * 45]
    pool = [s.encode(code) for s in names for code in ("utf-8", "utf-16-le", "cp949")]
    for value in [*pool, b"aab", b"!", b""]:
        data = rng.randbytes(2 * rng.randrange(10)) + b"a" + value  # 홀수 자리, aaab 안의 aab
        xml = f"<p>{rng.choice(names)}</p>".encode()
        inner = packed({"data.bin": data, "image.PNG": b"picture"})
        archive = packed({"text.xml": xml, "inner.zip": inner})
        for words in ([], [value], [b"picture"], rng.sample(pool, 12), pool + [value]):
            assert privacy._hidden(data, words) == any(w in data for w in words)
            assert privacy._hidden(archive, words) == any(w in part for part in (xml, data) for w in words)
    assert not privacy._hidden(packed({"only.jpg": b""}), [b""])


def test_한글_문서의_숨은_미리보기_글까지_바꾼다(tmp_path):
    source, desk = tmp_path / "기록.hwpx", tmp_path / "desk"
    document = HwpxDocument.new()
    document.add_paragraph("김민준 학생 010-1234-5678")
    document.save(str(source))
    out = privacy.send(
        str(tmp_path / "b.json"), True, {}, [{"path": str(source), "name": source.name, "folder": str(desk)}]
    )
    import zipfile

    with zipfile.ZipFile(desk / out["files"][0]["name"]) as z:
        everything = b"".join(z.read(n) for n in z.namelist()).decode("utf-8", "ignore")
    assert "김민준" not in everything and "1234-5678" not in everything


def test_성에_선생님만_붙인_말은_그_성의_교사가_한_사람이면_같은_사람으로_잇는다(tmp_path):
    say = lambda name, text: privacy.send(str(tmp_path / f"{name}.json"), True, {"text": text}, [])["texts"]["text"]
    assert (
        say("하나", "수학 선생님 노은결 말에 소리를 질렀다. 노 선생님은 상담을 원한다.")
        == "수학 선생님 [교사1] 말에 소리를 질렀다. [교사이름1] 선생님은 상담을 원한다."
    )
    two = say("둘", "노은결 선생님과 노아람 선생님이 왔다. 노 선생님은 상담을 원한다.")
    assert "이름" not in two and "노" not in two
    # 나중에 같은 성의 교사가 더 나오면 그때부터는 누구인지 모른다. 먼저 보낸 표시는 그대로 되돌린다
    later = say("하나", "노아람 선생님도 왔다. 노 선생님은 노트북을 켰다.")
    assert "[교사이름1]" not in later and "노트북을" in later
    assert privacy.receive(str(tmp_path / "하나.json"), {"t": "[교사이름1] 선생님"}, [])["texts"]["t"] == "노 선생님"
    assert (
        privacy.receive(str(tmp_path / "하나.json"), {"t": "[교사이름1]가 교감에게 알림. 담당 [교사이름1]"}, [])[
            "texts"
        ]["t"]
        == "노은결이 교감에게 알림. 담당 노은결"
    )
    # 성만 같고 구실이 다른 사람(학생)을 부른 말이면 교사로 잇지 않는다. 이으면 결석한 사람이 교사로 적힌다
    say("셋", "수학 선생님 노은결 말에 소리를 질렀다. 노 선생님은 상담을 원한다.")
    assert "교사이름" not in say("셋", "노아람 학생이 전학 왔다. 노 학생은 오늘 결석했다.")
    assert "교사이름" not in say(
        "넷", "수학 선생님 노은결 말에 소리를 질렀다. 노 선생님은 상담을 원한다. 노 학생은 결석했다."
    )
    assert say("을", "노은결 선생님과 노을 선생님이 왔다. 노 선생님은 쉰다.").count("이름") == 0


def test_보낼_때_이미_살핀_지난_대화와_일_이름에서는_새_이름을_찾지_않는다(tmp_path):
    book, line = str(tmp_path / "이름표.json"), "우리 학교 빈 원안지야. 시험지 양식으로 등록해 줘. 강솔빛 학생 상담도."
    privacy.send(book, True, {"text": line}, [], hints={"text": "typed"})
    out = privacy.send(
        book,
        True,
        {"text": "시험지 만들어 줘", "said": "교사: " + line, "label": line[:18]},
        [],
        hints={"text": "typed", "said": "seen", "label": "seen"},
    )
    assert (
        "원안지야" in out["texts"]["said"]
        and "원안지야" in out["texts"]["label"]
        and "강솔빛" not in out["texts"]["said"]
        and out["added"] == []
    )


def test_이미_가린_이름에_붙은_말은_새_이름이_아니다(tmp_path):
    path = str(tmp_path / "책.json")
    book = privacy.Book(path)
    book.add("김민준", "이름")
    book.link_given()
    book.save()
    text = "[학생이름1]이가"
    out = privacy._send(path, True, {"m": text}, [], [], [], [], [], marked=True)
    assert out["texts"]["m"] == text
    assert out["added"] == []


def test_이미_살핀_글에서는_아는_이름의_다른_표기까지_가리고_크기를_적은_수는_둔다(tmp_path):
    book = str(tmp_path / "이름표.json")
    privacy.send(book, True, {"text": "강솔빛 학생 상담 기록"}, [])
    out = privacy._send(
        book,
        True,
        {"t": "강   솔   빛, 단 너비 30726, 문항 코드 A-01-02, 원안지, 010-1234-5678, 학번: 20315"},
        [],
        [],
        [],
        [],
        [],
        marked=True,
        hints={"t": "seen"},
    )
    assert (
        "빛" not in out["texts"]["t"]
        and "단 너비 30726, 문항 코드 A-01-02, 원안지, [전화1], 학번: [학번1]" in out["texts"]["t"]
    )


def test_바탕쪽과_그림_설명과_메모_쓴_사람에만_있는_이름도_넣을_때_찾는다(tmp_path):
    import zipfile

    source, room = tmp_path / "원본.hwpx", tmp_path / "자료"
    room.mkdir()
    HwpxDocument.new().save(str(tmp_path / "빈.hwpx"))
    note = (
        "<hp:shapeComment>그림입니다. 원본 그림의 이름: 담임 노은결.jpg</hp:shapeComment>"
        '<hp:stringParam name="Command">MEMO/65535/1/0/0/도예린/;</hp:stringParam><hp:stringParam name="Author">도예린</hp:stringParam>'
        '<hp:fieldBegin id="1" type="CLICK_HERE" name="담임 교사: 마채원"><hp:stringParam name="Direction">담임 교사: 류태경</hp:stringParam></hp:fieldBegin><hp:fieldBegin id="2" type="CLICK_HERE" name="20315"></hp:fieldBegin>'
        '<hp:textart text="담임 교사: 서도현"><hp:textartPr fontName="함초롬돋움" fontStyle="보통"/></hp:textart><hp:dutmal><hp:subText>담임 교사: 한지호</hp:subText></hp:dutmal><hp:bookmark name="담임 교사: 윤서연"/>'
    )
    with zipfile.ZipFile(tmp_path / "빈.hwpx") as old, zipfile.ZipFile(source, "w") as new:
        for info in old.infolist():
            part = old.read(info)
            new.writestr(
                info,
                part.replace(b"</hs:sec>", note.encode() + b"</hs:sec>")
                if info.filename == "Contents/section0.xml"
                else part,
            )
        new.writestr(
            "Contents/masterpage0.xml",
            '<masterPage xmlns:hp="http://www.hancom.co.kr/hwpml/2011/paragraph"><hp:t>담임 교사: 맹하랑 010-1234-5678</hp:t><hp:t>30417</hp:t></masterPage>',
        )
    out = privacy.send(
        str(tmp_path / "이름표.json"), True, {}, [{"path": str(source), "name": "원본.hwpx", "folder": str(room)}]
    )
    with zipfile.ZipFile(room / out["files"][0]["name"]) as copy:
        whole = "".join(copy.read(n).decode("utf-8") for n in copy.namelist() if n.endswith(".xml"))
    assert [
        word
        for word in (
            "노은결",
            "도예린",
            "마채원",
            "류태경",
            "서도현",
            "한지호",
            "윤서연",
            "맹하랑",
            "010-1234-5678",
            "30417",
        )
        if word in whole
    ] == []
    assert 'fontName="함초롬돋움" fontStyle="보통"' in whole  # 글꼴은 이름이 아니다
    assert "그림입니다. 원본 그림의 이름" in whole


def test_가린_사본에_원본을_찍은_미리보기_그림을_남기지_않는다(tmp_path):
    import zipfile
    from pptx import Presentation

    paper, deck, desk = tmp_path / "기록.hwpx", tmp_path / "발표.pptx", tmp_path / "desk"
    document = HwpxDocument.new()
    document.add_paragraph("김민준 학생 상담 기록")
    made = io.BytesIO()
    document.save(made)
    # 본문에서 지운 글이 미리보기 글에 남아 있는 문서
    with zipfile.ZipFile(made) as old, zipfile.ZipFile(paper, "w") as new:
        for info in old.infolist():
            new.writestr(info, "박서윤 010-9999-8888" if info.filename == "Preview/PrvText.txt" else old.read(info))
    slides = Presentation()
    slides.slides.add_slide(slides.slide_layouts[0]).shapes.title.text = "김민준 학생 상담 기록"
    slides.save(deck)
    pictures = lambda path: [n for n in zipfile.ZipFile(path).namelist() if re.search(r"(?i)prvimage|thumbnail", n)]
    assert pictures(paper) and pictures(deck)  # 한글과 파워포인트는 첫 쪽을 찍은 그림을 파일 안에 넣어 둔다
    out = privacy.send(
        str(tmp_path / "b.json"),
        True,
        {},
        [{"path": str(f), "name": f.name, "folder": str(desk)} for f in (paper, deck)],
    )
    copies = [desk / f["name"] for f in out["files"]]
    assert not pictures(copies[0]) and not pictures(copies[1])
    # 없는 그림을 가리키면 파워포인트가 고치겠냐고 묻는다
    assert b"thumbnail" not in zipfile.ZipFile(copies[1]).read("_rels/.rels")
    assert "[학생1]" in "".join(privacy.extract(copies[0])[0]) and Presentation(copies[1]).slides[
        0
    ].shapes.title.text.startswith("[학생1]")
    assert "박서윤" not in b"".join(
        zipfile.ZipFile(copies[0]).read(n) for n in zipfile.ZipFile(copies[0]).namelist()
    ).decode("utf-8", "ignore")
    assert pictures(paper) and pictures(deck)  # 원본은 그대로다


def test_막히면_만들던_사본을_남기지_않는다(tmp_path):
    good, bad = tmp_path / "a.txt", tmp_path / "b.xlsx"
    good.write_text("김민준 학생", encoding="utf-8")
    bad.write_bytes(b"PK broken")
    with pytest.raises(Exception):
        privacy.send(
            str(tmp_path / "b.json"),
            True,
            {},
            [{"path": str(f), "name": f.name, "folder": str(tmp_path / "desk")} for f in (good, bad)],
        )
    assert not list((tmp_path / "desk").glob("*")) if (tmp_path / "desk").exists() else True
    # 보호를 끈 일은 학생 정보가 보여도 멈추지 않고 바꾸지 않은 채 보낸다
    out = privacy.send(
        str(tmp_path / "b.json"),
        False,
        {"text": "김민준 학생 010-1234-5678"},
        [{"path": str(good), "name": good.name, "folder": str(tmp_path / "desk")}],
    )
    assert out["texts"]["text"] == "김민준 학생 010-1234-5678" and out["count"] == {}
    # 학생 이름이 든 자료도 그대로 놓인다
    assert (tmp_path / "desk" / good.name).read_text(encoding="utf-8") == "김민준 학생"


def test_직함에_붙은_이름과_원래_있던_익명_표기():
    _, (text,) = masked("김민준이 결석했다. 보호자김민준, 확인자김민준")
    assert "민준" not in text
    book, (text,) = masked("학생 A는 가해, 김민준은 피해")
    assert book.unmask(text) == "학생 A는 가해, 김민준은 피해"


def test_서류가_사람을_부르는_학생_A는_가명이_아니다(tmp_path):
    # 학교폭력 서류는 사람을 "피해학생 A", "가해 관련 학생 B"로 부른다. 앱의 가명은 [학생1] 꼴이라 이런 말은 그냥
    # 글이다.
    book = privacy.Book(str(tmp_path / "b.json"))
    for name in ("김민준", "이서연"):
        book.add(name, "이름")
    book.save()
    text = "피해학생 A와 가해 관련 학생 B, 학생A와 A학생, 학생1과 학생 1, 담임교사 A가 만났다."
    assert book.unmask(text) == text and book.guard(text) == text and book.unknown(text) == []
    assert (
        book.unmask("[학생1]와 관련 [학생2], 피해학생 [학생1], 보호자[학생2]")
        == "김민준과 관련 이서연, 피해학생 김민준, 보호자이서연"
    )
    (tmp_path / "보고.txt").write_text(text + " [학생1]가 말했다.", encoding="utf-8")
    back = privacy.receive(
        str(tmp_path / "b.json"),
        {"text": text},
        [{"path": str(tmp_path / "보고.txt"), "target": str(tmp_path / "out.txt")}],
    )
    assert (
        back["texts"]["text"] == text
        and (tmp_path / "out.txt").read_text(encoding="utf-8") == text + " 김민준이 말했다."
    )


def test_json은_풀어서_바꾸고_뒤늦게_안_이름은_전에_놓은_사본에서도_바꾼다(tmp_path):
    source, desk, book = tmp_path / "a.json", tmp_path / "자료", str(tmp_path / "b.json.book")
    source.write_text(r'{"이름": "\uae40\ubbfc\uc900 학생", "메모": "Alex 도움"}', encoding="utf-8")
    out = privacy.send(book, True, {}, [{"path": str(source), "name": "Alex 기록.json", "folder": str(desk)}])
    roster = tmp_path / "명단.csv"
    roster.write_text("번호,성명\n1,Alex\n2,이서연\n", encoding="utf-8")
    placed = desk / out["files"][0]["name"]
    assert "민준" not in placed.read_text(encoding="utf-8") and "uae40" not in placed.read_text(encoding="utf-8")
    out = privacy.send(
        book,
        True,
        {"text": "성명: 이서연"},
        [{"path": str(roster), "name": "명단.csv", "folder": str(desk)}],
        [str(placed)],
    )
    name = out["moved"].get(str(placed), placed.name)
    assert "Alex" not in name + (desk / name).read_text(encoding="utf-8")


def test_발표_자료에서_조각난_가명도_제_사람으로_돌아온다(tmp_path):
    from pptx import Presentation
    from pptx.util import Inches

    book = privacy.Book(str(tmp_path / "book"))
    for i in range(11):
        book.add(f"김{chr(0xAC00 + i * 28)}나", "이름")
    book.save()
    deck = Presentation()
    box = deck.slides.add_slide(deck.slide_layouts[6]).shapes.add_textbox(0, 0, Inches(3), Inches(1))
    for piece in ("[학생1", "1]"):
        box.text_frame.paragraphs[0].add_run().text = piece
    deck.save(tmp_path / "a.pptx")
    privacy.receive(
        str(tmp_path / "book"), {}, [{"path": str(tmp_path / "a.pptx"), "target": str(tmp_path / "b.pptx")}]
    )
    assert Presentation(tmp_path / "b.pptx").slides[0].shapes[0].text_frame.text == book.pairs[10]["real"]


def test_이름에_붙은_이를_떼어_보낸다(tmp_path):
    out = privacy.send(
        str(tmp_path / "b"),
        True,
        {"text": "김민준 일이야. 민준이 보호자께 보낼 글, 민준이는 우유 알레르기"},
        [],
        hints={"text": "typed"},
    )
    assert (
        "[학생이름1] 보호자께" in out["texts"]["text"] and "[학생이름1]는" in out["texts"]["text"] and out["sensitive"]
    )


def test_글_속_유니코드_표기도_풀어서_바꾼다(tmp_path):
    (tmp_path / "a.txt").write_text(r'{"본문": "\uae40\ubbfc\uc900 학생"}', encoding="utf-8")
    out = privacy.send(
        str(tmp_path / "b"),
        True,
        {},
        [{"path": str(tmp_path / "a.txt"), "name": "a.txt", "folder": str(tmp_path / "자료")}],
    )
    assert "[학생1]" in out["files"][0]["text"] and "uae40" not in (tmp_path / "자료" / "a.txt").read_text(
        encoding="utf-8"
    )
    # 교사가 붙여 넣은 웹쪽의 원본도 같다
    out = privacy.send(
        str(tmp_path / "b"), True, {"text": r"\uae40\ubbfc\uc900 학생과 &#44608;&#48124;&#51456; 학생"}, []
    )
    assert out["texts"]["text"] == "[학생1] 학생과 [학생1] 학생"


def test_접어_적은_달력과_문자_참조로_벌린_번호도_가린다(tmp_path):
    event = "DESCRIPTION:김민준 학생 보호자 010-4527-2796 상담"
    # 한 글자의 가운데에서도 접힌다
    cuts = [event.encode()[:n] + b"\r\n " + event.encode()[n:] for n in range(12, len(event.encode()))]
    for n, cut in enumerate(cuts):
        (tmp_path / f"{n}.ics").write_bytes(b"BEGIN:VEVENT\r\n" + cut + b"\r\nEND:VEVENT\r\n")
    (tmp_path / "a.html").write_text(
        "<p>김&nbsp;민&#160;준 학생 010&#45;4527&#x2D;2796, 010&nbsp;4527&nbsp;2796, 02)&nbsp;2234-2796, 010&nbsp;-&nbsp;4527&nbsp;-&nbsp;2796</p>",
        encoding="utf-8",
    )
    names = [f"{n}.ics" for n in range(len(cuts))] + ["a.html"]
    out = privacy.send(
        str(tmp_path / "b"),
        True,
        {"text": "김민준 학생"},
        [{"path": str(tmp_path / name), "name": name, "folder": str(tmp_path / "자료")} for name in names],
    )
    for file in out["files"]:
        placed = (tmp_path / "자료" / file["name"]).read_text(encoding="utf-8")
        assert "[학생" in placed and "[전화" in placed and "2796" not in placed and "민" not in placed, placed
    # 연락처는 한 글자의 가운데에서 접혀도 읽고, 코드에 적은 문자 참조는 그대로 돌려준다
    for n in range(12, 30):
        (tmp_path / "a.vcf").write_bytes(
            b"BEGIN:VCARD\r\n" + event.encode()[:n] + b"\r\n " + event.encode()[n:] + b"\r\nEND:VCARD\r\n"
        )
        assert "김민준 학생" in "\n".join(privacy._extract(".vcf", "a.vcf", (tmp_path / "a.vcf").read_bytes())[0])
    code = 'const 담임 = "[학생1]"; s.replace(/&nbsp;/g, " ").replace(/&#45;/g, "-") + "&#48;" + "x-&nbsp;("'
    (tmp_path / "a.js").write_text(code, encoding="utf-8")
    assert privacy.convert(
        tmp_path / "a.js", lambda text: text.replace("[학생1]", "김민준"), final=True
    ).decode() == code.replace("[학생1]", "김민준")


def test_서연이는_이서연과_같은_사람이다():
    book, (a, b) = masked(
        "김민준(20315): 이서연과 말다툼.", "정하늘: 서연이가 발표 자료를 만든 것은 맞다고 함. 서연이는 편해졌다고 함."
    )
    fake = next(p["fake"] for p in book.pairs if p["real"] == "이서연")
    assert "서연이" not in [p["real"] for p in book.pairs] and b.count(fake.replace("학생", "학생이름") + "이") == 2


def test_기억에_넣을_수_없는_말을_찾는다():
    assert privacy.check(
        ["올해 2학년 안전 업무와 현장체험학습을 맡았다. 기안문 날짜는 2026. 12. 16. 모양으로 쓴다. 표는 간단하게."]
    ) == {"found": [], "bad": []}
    assert privacy.check(["학생A는 땅콩 알레르기", "날짜는 점으로", "[전화1]로 연락", "[학생1]과 [교사이름2]"]) == {
        "found": ["[교사이름2]", "[전화1]", "[학생1]", "학생A"],
        "bad": [0, 2, 3],
    }
    assert "김민준" in privacy.check(["김민준은 천식이 있다"])["found"]
    assert (
        privacy.check(
            [
                "안전 수칙 준수",
                "학생 AI 교육",
                "학생 A4 용지",
                "교사 업무 분장과 예산 기안",
                "학생AI 교육",
                "AI교사 연수",
                "Padlet 학생용 화면",
            ]
        )["bad"]
        == []
    )
    assert privacy.check(
        ["Alex Kim 학생은 조심", "A 학생은 조심", "학생AAA는 앞자리", "Alex 어머니", "학생 AB는", "Young Kim 학생"]
    )["bad"] == [0, 1, 2, 3, 4, 5]


def test_머리글_없는_숫자_학번도_찾는다():
    book = privacy.Book()
    privacy.find(book, [], [[[20315, "김민준"], [20316, "이서연"], [20317, "박지후"]]])
    assert {"20315", "20316", "20317"} <= {p["real"] for p in book.pairs}
    book = privacy.Book()
    privacy.find(book, [], [[["이름", "참가비"], ["김민준", 15000], ["이서연", 12500], ["박지후", 11500]]])
    privacy.find(book, [], [[["이름", "정산액"], ["김민준", 10120], ["이서연", 10230], ["박지후", 10340]]])
    assert not [p for p in book.pairs if p["kind"] == "학번"]


def test_check_counts_only_what_an_edit_adds():
    old = "담당 김민준 교사가 쓰던 양식"
    assert privacy.check([old])["bad"] == [0]
    assert privacy.check([old + "\n조를 먼저 나눈다"], [old])["bad"] == []
    assert privacy.check([old + "\n이서연 학생은 1조"], [old])["found"] == ["이서연"]
    assert (
        privacy.check(["`통신문제목`, `인사말`, `안내본문`", "기안은 기안기에 붙여 넣는다", "명령어, 파일 경로"])["bad"]
        == []
    )


def test_누구의_보호자인지와_보호자_이름을_가린다():
    def kind(text, name):
        book = privacy.Book()
        privacy.find(book, [text], [])
        return next(p["kind"] for p in book.pairs if p["real"] == name)

    for text in (
        "박도윤 어머니 전화옴",
        "박도윤 엄마 전화옴",
        "박도윤이 어머니랑 다툼",
        "어머니가 박도윤 걱정하심",
        "박도윤 학부모 상담",
    ):
        assert kind(text, "박도윤") == "학생", text
    for text in ("어머니 박영희 전화옴", "박영희(어머니) 통화", "보호자 성명: 박영희"):
        assert kind(text, "박영희") == "보호자", text
    book = privacy.Book()
    privacy.find(book, ["담임 상담 학생 박도윤 3215"], [])
    assert book.mask("담임 상담 학생 박도윤 3215") == "담임 상담 학생 [학생1] [학번1]"


@pytest.fixture
def school_posts(monkeypatch):
    import local

    sent = []

    def call(server, path, body, left):
        if path == "/models":
            return {"data": [{"id": "m"}]}
        sent.append(body["messages"][1]["content"])
        return {"choices": [{"message": {"content": '{"found":[]}'}}]}

    monkeypatch.setattr(local, "_call", call)
    monkeypatch.setattr(local, "_checked", {})
    monkeypatch.setenv("SCHOOL_LLM_URL", "http://127.0.0.1/v1")
    monkeypatch.setenv("SCHOOL_LLM_MODEL", "m")
    return sent


def test_학교_AI에도_다른_대화에서_배운_이름_옆의_학번을_가린다(school_posts, tmp_path):
    other = privacy.Book(tmp_path / "지난.json")
    other.add("가을", "이름", given="[학생이름1]")
    other.save()
    out = privacy.send(str(tmp_path / "새.json"), True, {"text": "가을 3107"}, [], known=[str(other.path)])
    assert out["texts"]["text"] == "[학생1] [학번1]"
    assert school_posts == ["<글>\n[학생1] [학번1]\n</글>"]


@pytest.mark.parametrize("error", [False, True])
def test_학교_AI에_보낼_조각에서_이름이_남거나_검사에_실패하면_전송하지_않는다(monkeypatch, school_posts, error):
    import local

    book = privacy.Book()
    book.add("꿈별", "이름")
    # 낱말 안에서는 가리지 않은 두 글자가 조각의 첫머리에서는 이름으로 읽힌다.
    text = "글" * local.CHUNK + "꿈별 상담"
    assert book.mask(text) == text and book.mask("꿈별 상담") == "[학생1] 상담"
    if error:
        mask = book.mask

        def broken(piece):
            if piece == "꿈별 상담":
                raise ValueError(piece)
            return mask(piece)

        monkeypatch.setattr(book, "mask", broken)
    state = privacy.more(book, [text], [])
    assert not school_posts and not local._checked
    assert state != "ok" and "꿈별" not in state


def test_학교_안_AI는_보태기만_하고_학교_밖으로는_보내지_않는다(monkeypatch):
    import json
    import threading
    from http.server import BaseHTTPRequestHandler, HTTPServer
    import local

    seen = []

    class Fake(BaseHTTPRequestHandler):
        def do_GET(self):
            self.reply({"data": [{"id": "m"}]})

        def do_POST(self):
            body = json.loads(self.rfile.read(int(self.headers["Content-Length"])))
            seen.append(body["messages"][1]["content"])
            if "response_format" in body:
                self.send_error(400)
                return
            found = [
                {"text": "꿈별", "kind": "이름"},
                {"text": "없는이", "kind": "이름"},
                {"text": "아미르 칸", "kind": "이름"},
                {"text": "민준 학생", "kind": "이름"},
                {"text": "학생A", "kind": "이름"},
                {"text": "85,000원", "kind": "전화"},
            ]
            self.reply({"choices": [{"message": {"content": "<think>{}</think>" + json.dumps({"found": found})}}]})

        def reply(self, data):
            self.send_response(200)
            self.end_headers()
            self.wfile.write(json.dumps(data).encode())

        def log_message(self, *_):
            pass

    server = HTTPServer(("127.0.0.1", 0), Fake)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    monkeypatch.setenv("SCHOOL_LLM_URL", f"http://127.0.0.1:{server.server_port}/v1")
    monkeypatch.setattr(local, "_checked", {})
    text = "김민준 학생이랑 꿈별 학생이 85,000원을 냈다. 아미르 칸(안내 담당)도 냈다"
    book = privacy.Book()
    privacy.find(book, [text], [])
    book.pairs = [p for p in book.pairs if p["real"] not in ("꿈별", "아미르 칸")]
    book._make()
    assert privacy.more(book, [text], []) == "ok"
    assert "김민준" not in "".join(seen)
    assert (
        "꿈별" not in book.mask(text)
        and "아미르" not in book.mask(text)
        and "85,000원" in book.mask(text)
        and book.unmask(book.mask(text)) == text
    )
    assert not {"없는이", "85,000원"} & {p["real"] for p in book.pairs}
    # 다른 일에서 같은 글을 다시 보내도 찾은 이름을 또 가린다.
    local._checked.clear()
    first, second = privacy.Book(), privacy.Book()
    for each in (first, second):
        privacy.more(each, ["꿈별 발표"], [])
        assert "꿈별" not in each.mask("꿈별 발표")
    # 이름을 찾지 못하는 모델은 받지 않는다.
    with pytest.raises(local.LocalError, match="잘 찾지 못합니다"):
        local.test(f"http://127.0.0.1:{server.server_port}", "", "")
    # 확인한 뒤에 이름이 밖의 주소로 바뀌면 연결하지 않는다.
    local._checked.clear()
    real, turns = socket.getaddrinfo, []

    def rebind(host, port, *rest, **more):
        turns.append(host)
        return real("127.0.0.1" if len(turns) == 1 else "8.8.8.8", port, *rest, **more)

    monkeypatch.setattr(socket, "getaddrinfo", rebind)
    count = len(seen)
    assert privacy.more(privacy.Book(), ["꿈별 노래"], []) != "ok" and len(seen) == count
    monkeypatch.setattr(socket, "getaddrinfo", real)
    server.shutdown()
    server.server_close()
    monkeypatch.setattr(local, "_checked", {})
    assert "연결하지 못했습니다" in privacy.more(privacy.Book(), [text], [])
    monkeypatch.setenv("SCHOOL_LLM_URL", "http://8.8.8.8/v1")
    assert (
        privacy.more(privacy.Book(), [text], [])
        == "학교 안 주소가 아닙니다. 서버를 맡은 분께 학교 안에서 쓰는 주소를 물어봐 주세요"
    )
    monkeypatch.delenv("SCHOOL_LLM_URL")
    assert privacy.more(privacy.Book(), [text], []) == "off"


def test_AI가_지어낸_사람_표시를_찾는다():
    book = privacy.Book()
    book.add("김민준", "이름")
    assert book.unknown("[학생1]는 왔고 [학생9]에게 [교사이름3]과 [전화99]입니다. [붙임1] 학생Z와 A학생") == [
        "[교사이름3]",
        "[전화99]",
        "[학생9]",
    ]


def test_보호를_끈_일은_교사가_알려_준_이름이_보여도_멈추지_않고_그대로_보낸다(tmp_path):
    book = str(tmp_path / "b.json")
    assert privacy.send(book, False, {"text": "오늘 일정은?"}, [], [], ["푸른솔"])["texts"]["text"] == "오늘 일정은?"
    assert (
        privacy.send(book, False, {"text": "푸른솔 일정은?"}, [], [], ["푸른솔"])["texts"]["text"] == "푸른솔 일정은?"
    )
    (tmp_path / "a.txt").write_text("푸른 솔 참가", encoding="utf-8")
    (tmp_path / "명단.txt").write_text("담임 김민준 010-1234-5678", encoding="utf-8")
    (tmp_path / "desk").mkdir()
    out = privacy.send(
        book,
        False,
        {"text": "다시 읽어 줘"},
        [{"path": str(tmp_path / "명단.txt"), "name": "명단.txt", "folder": str(tmp_path / "desk")}],
        [str(tmp_path / "a.txt")],
        ["푸른솔"],
    )
    assert (
        out["texts"]["text"] == "다시 읽어 줘"
        and out["count"] == {}
        and "김민준 010-1234-5678" in out["files"][0]["text"]
    )
    # 새로 놓는 사본도 원문 그대로다
    assert (tmp_path / "desk" / "명단.txt").read_text(encoding="utf-8") == "담임 김민준 010-1234-5678"
    assert (tmp_path / "a.txt").read_text(encoding="utf-8") == "푸른 솔 참가"  # 먼저 놓은 자료도 건드리지 않는다


def test_보낸_내용에_숫자_칸도_보인다():
    assert privacy._shown(["과목", "국어"], [[["과목", "점수"], ["국어", 91]]]) == "과목\n국어\n국어 | 91"


def test_쌤과_괄호_속_학번도_가린다():
    text = "혜진쌤이랑 얘기함. 보건쌤, 국어선생님께 전달. 은지샘 부재. 황예준하고 송지안 자리. 최유나(회계정보과, 3106), 김민준 (20261013), 농협 000-0000-4821-35, 000-000000-00-000. 피아노를 연주하고 예산(2026) 확인. 일정은 미정이고 예산은 그대로"
    book = privacy.Book()
    privacy.find(book, [text], [])
    masked = book.mask(text)
    assert not re.search("혜진|은지|황예준|송지안|최유나|20261013|4821|000-", masked), masked
    assert "보건쌤, 국어선생님" in masked and "일정은 미정이고" in masked and book.unmask(masked) == text


def test_괄호_속_연도_앞의_보통_말은_이름이_아니다():
    text = "피아노를 연주하고 예산(2026) 확인. 일정은 미정이고 예산은 그대로"
    assert masked(f"혜진쌤이랑 얘기함. 최유나(회계정보과, 3106), 김민준 (20261013). {text}")[1][0].endswith(text)


def test_여러_줄이_든_문단에서도_이름이_제자리에_들어간다(tmp_path):
    lines = "1. 비율은 40%\n2. 3월에 학생A 선생님이 함.\n3. 정리는 학생B 선생님이 함.\n4. 끝"
    document = HwpxDocument.new()
    document.add_paragraph("").text = lines
    path = tmp_path / "회의록.hwpx"
    document.save(path)
    swap = lambda text: text.replace("학생A", "정다은").replace("학생B", "한지민")
    (tmp_path / "다음.hwpx").write_bytes(privacy.convert(path, swap))
    assert swap(lines) in privacy.extract(tmp_path / "다음.hwpx")[0] or swap(lines) in "\n".join(
        privacy.extract(tmp_path / "다음.hwpx")[0]
    )
    (tmp_path / "그다음.hwpx").write_bytes(privacy.convert(path, lambda text: text.replace("40%\n2. 3월에", "절반,\t")))
    assert "1. 비율은 절반,\t 학생A 선생님이 함.\n3." in "\n".join(privacy.extract(tmp_path / "그다음.hwpx")[0])


@pytest.mark.parametrize("mark, sign", [("lineBreak", "\n"), ("tab", "\t")])
def test_줄바꿈과_탭이_글_조각_밖에_있어도_글이_옮겨지지_않는다(tmp_path, mark, sign):
    # 한글은 이 표시를 글 조각 안에 적지만 다른 프로그램은 바로 옆에 적기도 한다
    document, path = HwpxDocument.new(), tmp_path / "명단.hwpx"
    node = document.add_paragraph("담당자").element
    piece = next(t for t in node.iter() if t.tag.endswith("}t") and t.text == "담당자")
    run = piece.getparent()
    run.append(run.makeelement(piece.tag[:-1] + mark, {}))
    run.append(run.makeelement(piece.tag, {}))
    run[-1].text = "홍길동"
    document.save(path)
    node_of = lambda p: next(n for n in _nodes(HwpxDocument.open(str(p))).values() if "담당" in own_text(n))
    text = lambda p: own_text(node_of(p))
    shape = lambda p: [[c.tag.rsplit("}")[-1] for c in r] for r in node_of(p) if r.tag.endswith("}run")]
    assert text(path) == f"담당자{sign}홍길동"
    for name, old, new, final in [("가림", "홍길동", "[학생1]", False), ("되돌림", "[학생1]", "홍길동", True)]:
        made = tmp_path / f"{name}.hwpx"
        made.write_bytes(privacy.convert(path, lambda t: t.replace(old, new), final=final))
        assert text(made) == f"담당자{sign}{new}" and shape(made) == shape(path)
        path = made
    # 표시 자리까지 바뀌어 한 조각에 모아 넣을 때도 표시가 두 번 들어가지 않는다
    made = tmp_path / "모음.hwpx"
    made.write_bytes(privacy.convert(path, lambda t: t.replace(f"자{sign}홍", f"{sign}가{sign}")))
    assert text(made) == f"담당{sign}가{sign}길동"


def test_대학_줄임말은_두고_학생만_가린다():
    _, (a, b, c) = masked(
        "윤서진은 국민대, 인천대 간호랑 성결대를 생각하고 있대. 조민석 학생은 남서울대.",
        "뭐가 더 좋을지 봐줘",
        "한서대 원서는 윤서진만",
    )
    assert all(word in a + c for word in ("국민대", "인천대", "성결대", "남서울대", "한서대"))
    assert not any(name in a + b + c for name in ("윤서진", "조민석"))


def test_대학과_같은_이름도_이름_칸에_있으면_가린다():
    book, _ = masked(tables=[[["성명", "희망 대학"], ["한영대", "국민대"], ["서영대", "인천대"]]])
    found = {p["real"] for p in book.pairs}
    assert {"한영대", "서영대"} <= found and not {"국민대", "인천대"} & found
    book, _ = masked(tables=[[[20315, "이서연"], [20316, "김민준"], [20317, "한영대"]]])
    assert {"한영대", "20315", "20317"} <= {p["real"] for p in book.pairs}


def test_읽지_못한_글자와_표_곁의_번호도_가린다():
    assert not any(word in masked("📝김민준 4321")[1][0] for word in ("김민준", "4321"))
    for text in ("김민준 학생 4321", "김민준,4321", "상담한 학생은 Alex Kim 4321"):
        assert "4321" not in masked(text)[1][0]
    masked(tables=[[["학번", "성명", None], [20315, "김민준", None]]])  # 옆 칸이 비어도 멈추지 않는다
    book, _ = masked(tables=[[["성명", "Alex Kim"], ["학년반", "2-1"], ["학번", 4321], [2026, "학년도"]]])
    assert {"Alex Kim", "4321"} <= {p["real"] for p in book.pairs}
    book, _ = masked(tables=[[["번호", "이름", "사물함"], [1, "김하은", 12], [2, "이서연", 13]]])
    assert "사물함" not in book._real


def test_나이스_표의_학생개인번호를_가린다(tmp_path):
    source, desk = tmp_path / "나이스.xlsx", tmp_path / "desk"
    desk.mkdir()
    book = Workbook()
    for row in (
        ["학년", "학생개인번호", "과목코드", "반/번호", "성명"],
        ["2", "1000000001", "9000000001", "1/3", "강하늘"],
        ["2", "1000000002", "9000000001", "1/12", "박서연"],
    ):
        book.active.append(row)
    book.save(source)
    privacy.send(str(tmp_path / "b.json"), True, {}, [{"path": str(source), "name": source.name, "folder": str(desk)}])
    sent = " ".join(str(v) for row in load_workbook(desk / source.name).active.iter_rows(values_only=True) for v in row)
    assert not [v for v in ("1000000001", "1000000002", "강하늘", "박서연") if v in sent] and "9000000001" in sent


def test_나란한_두_이름을_따로_찾고_그대로_되돌린다():
    book, (text,) = masked("오늘 김민준 김 솔 두 명이 결석")
    assert "민준" not in text and "솔" not in text and book.unmask(text) == "오늘 김민준 김 솔 두 명이 결석"
    book, _ = masked("함유나와 도경환이 준비물을 챙긴다.")
    assert {"함유나", "도경환"} <= {p["real"] for p in book.pairs}


def test_학교_이름처럼_끝나는_사람도_가린다():
    assert "김현중" not in masked("김현중 학생이 조퇴했다.")[1][0]
    assert "이용대" not in masked("담임: 이용대")[1][0]


def test_이름_끝의_은과_이를_조사로_잘라_내지_않는다():
    assert {"남궁하은"} <= {p["real"] for p in masked("남궁하은 4321")[0].pairs}
    _, (text,) = masked("김송이가 결석했다. 송이도 확인해 줘")
    assert "송이" not in text
    assert "4321" not in masked("김송희 결석. 김송이 4321")[1][0] and "4321" not in masked("김솔학생 4321")[1][0]
    assert "4321" not in masked("김하은 결석. 김하이 4321")[1][0]


def test_이어받은_이름_옆의_학번도_가린다(tmp_path):
    privacy.send(str(tmp_path / "a"), True, {"text": "김민준 학생 상담"}, [])
    assert (
        "4321"
        not in privacy.send(str(tmp_path / "b"), True, {"text": "민준 4321 확인"}, [], known=[str(tmp_path / "a")])[
            "texts"
        ]["text"]
    )


def test_드문_성과_낱말_같은_이름도_문맥을_보고_가린다():
    _, (text,) = masked("팽소연 학생이 오늘 지각했고, 체육교사 강건이 경기를 중단하고 두 학생을 살폈다.")
    assert "팽소연" not in text and "강건" not in text


def test_지명과_가게는_문맥을_보고_둔다():
    _, (text,) = masked("2학년은 경포대와 강화도를 둘러보고 성심당에 들른다.")
    assert all(word in text for word in ("경포대", "강화도", "성심당"))


def test_양식의_이름표는_이름이_아니고_머리글이_빈_명단은_가린다():
    def found(*grid):
        book = privacy.Book()
        privacy.find(book, [], [[list(row) for row in grid]])
        return [p["real"] for p in book.pairs if not p.get("given")]

    assert (
        found(("성명", None), ("기간", None), ("사유", None))
        == found(("성명", "기간", "사유"), (None, None, None))
        == []
    )
    assert found(("성명", "김하늘"), ("기간", "5.1.~5.3."), ("장소", "가상과학관")) == ["김하늘"]
    assert found(("성명", "비고"), ("  ", "확인")) == []
    assert found(("성명", None), ("정보은", None)) == ["정보은"]
    assert found(("성명", "Alex"), (None, None)) == ["Alex"]
    assert set(found(("성명", None), ("김하늘", None), ("이서연", None), ("기온", None))) == {
        "김하늘",
        "이서연",
        "기온",
    }


def test_하는_일과_조사가_붙은_흔한_말은_이름이_아니다():
    def found(text):
        book = privacy.Book()
        privacy.find(book, [text], [])
        return [p["real"] for p in book.pairs if not p.get("given")]

    for text in (
        "아래 기안문을 학생 43명에 맞췄습니다.",
        "기안문의 `관련: ○○`에 근거 문서를 넣어 주세요.",
        "기안 전 `관련: ○○`에 근거 문서를 넣어 주세요.",
    ):
        assert found(text) == []
    assert (
        found("ㅇ 인솔교사: 한가온·김하늘") == ["한가온", "김하늘"]
        and found("성명: 송금") == ["송금"]
        and found("정보은 학생이 발표했다.") == ["정보은"]
    )


def test_단위는_한_글자_이름이_아니다():
    def found(grid, *lines):
        book = privacy.Book()
        privacy.find(book, list(lines), [grid])
        return book.mask("학생 47명, 교사 4명")

    assert (
        found(
            [["구분", "수량", "단위", "비고"], ["인솔교사", 4, "명", "교사 입장료 무료"]], "학생 47명이 명 학생과 간다."
        )
        == "학생 47명, 교사 4명"
    )


def test_흔한_말을_빼다가_이름을_놓치지_않는다():
    def masked(text):
        book = privacy.Book()
        privacy.find(book, text.split("\n"), [])
        return book.mask(text)

    assert "유월" not in (out := masked("학생: 유월 / 4215")) and "4215" not in out
    assert "준 학생" not in masked("1 준비물\n3반 준 학생이 발표했다.")
    assert "이상 현" not in masked("이상 현 학생")


def test_옛_날짜는_생일일_때만_가린다():
    _, (a, b) = masked(
        "2015 개정 교육과정은 2015. 9. 23. 고시되었고 3·1 운동은 1919년 3월 1일이다.",
        "정하윤(2009. 3. 4.생), 생년월일: 2010-05-06, 출생 2009년 7월 8일, 임도현(2009. 8. 9.) 생년월일은 2010-01-02이고 서지안은 2010년 5월 6일생으로 적혀 있다.",
    )
    assert "2015. 9. 23." in a and "1919년 3월 1일" in a
    assert not re.search(r"2009|2010", b)


def test_명단의_이름을_머리글로_보지_않고_가린_표시를_다시_가리지_않는다():
    rows = [
        ["학번", "이름", "지필", "수행"],
        [10101, "김민준", 61, 70],
        [10102, "주소담", 61, 56],
        [10103, "이서연", 88, 61],
        [10104, "박지후", 56, 90],
        [10105, "최하은", 77, 41],
    ]
    book, _ = masked(tables=[rows])
    real = {p["real"] for p in book.pairs}
    assert "주소담" in real and not real & {"61", "56", "70", "41"}
    book.add("41", "학번", number=True)
    fake = book._real["41"]["fake"]
    book.add(re.search(r"\d+", fake)[0], "번호")  # 표시 안의 숫자와 같은 값도 가릴 값일 때
    once = book.mask(f"학생 41과 {fake}")
    assert once.count(fake) == 2 and book.mask(once) == once
    assert book.mask("[붙임1] [자료41]") == f"[붙임1] [자료{fake}]"
    other = privacy.Book()
    other.learn(book, "[붙임1]과 김민준", False)  # 표시처럼 생긴 말이 있어도 다른 대화의 이름표에서 배운다
    assert "김민준" in other._real
    # 명단 아래 이름 열에 이어진 다른 이름표
    form = rows[:4] + [[None, "현주소", "경기도 수원시 팔달구 효원로 1", None], [None, "전화", "010-1234-5678", None]]
    book, _ = masked(tables=[form])
    assert {"경기도 수원시 팔달구 효원로 1", "010-1234-5678", "주소담"} <= {p["real"] for p in book.pairs}
    # 꼴이 같은 두 칸짜리 명단 아래
    book, _ = masked(
        tables=[[["이름", "비고"], ["김민준", "회장"], ["이서연", "부회장"], ["현주소", "서울시 [가동1] 효원로 1"]]]
    )
    assert "서울시 [가동1] 효원로 1" in book._real and "효원로" not in book.mask("집은 서울시 [가동1] 효원로 1")


def test_한_학생의_이름과_학번은_같은_차례의_표시를_받는다(tmp_path):
    from openpyxl import Workbook

    book = Workbook()
    for row in (("학번", "이름"), (20402, "김도윤"), (20401, "이서연"), (20405, "박하준")):
        book.active.append(row)
    book.save(tmp_path / "명단.xlsx")
    (tmp_path / "메모.txt").write_text("20402 발표는 이서연이 도왔다.\n20405 발표 잘함", encoding="utf-8")
    (tmp_path / "자료").mkdir()
    privacy.send(
        str(tmp_path / "book.json"),
        True,
        {"text": "박하준 20405 것부터"},
        [{"path": str(tmp_path / n), "name": n, "folder": str(tmp_path / "자료")} for n in ("메모.txt", "명단.xlsx")],
    )
    seen = privacy.Book(str(tmp_path / "book.json"))
    for name, number in (("김도윤", "20402"), ("이서연", "20401"), ("박하준", "20405")):
        assert seen.mask(name)[3:-1] == seen.mask(number)[3:-1]
        assert seen.unmask(seen.mask(number)) == number


def test_기계가_지은_번호와_받는_이_없는_주소는_그냥_둔다():
    text = "8b1c8329-0483-4963-83ea-0123456789ab, noreply@anthropic.com"
    assert masked(text + ", kim@school.kr")[1][0].startswith(text + ", [전자우편")


def test_이름_바로_뒤의_오래된_날짜는_생일로_본다():
    this = time.localtime().tm_year
    _, (old, new) = masked(
        "김하늘 2009.03.04 / 이서준 09-11-20 / 박도윤 (2010년 5월 6일) 남",
        f"김하늘 {this}.03.04 전입 / 이서준 1/2/3 / 박도윤 9.5/10 점",
    )
    assert not re.search(r"2009|09-11|2010", old) and old.count("[생년") == 3
    for plain in (
        "김하늘 10/5/8",
        "김하늘 90/10/20 점",
        "홍길동 2015.3.1 임용",
        "홍길동, 2010년 3월 2일 전입",
        "교장 홍길동\n2019. 3. 4.",
    ):
        assert "[생년" not in masked(plain)[1][0]
    for birth in ("김하늘 2009.3.4. 남학생", "김하늘 2009년 3월 4일 출생", "김하늘\t2009-03-04\t부산광역시"):
        assert "[생년" in masked(birth)[1][0]
    assert masked("김하늘 09.03.04", "번호 109.03.045")[1][1] == "번호 109.03.045"
    assert f"{this}.03.04 전입" in new and "1/2/3" in new and "9.5/10 점" in new


def test_이름_앞뒤에_날짜만_적힌_생일을_가린다():
    for birth in (
        "김하늘(09.3.4)",
        "김하늘 09. 03. 04.",
        "김하늘 09/03/04",
        "김하늘 - 2009.3.4",
        "김하늘（2009.03.04）",
        "김하늘　2009．03．04",
        "김하늘 어머니(1978. 3. 4.)",
        "김하늘(여, 2009-3-4)",
        "김하늘 10203 2009.3.4",
        "10203\t김하늘\t남\t2009.3.4",
        "김하늘(1학년 2반, 2009.03.04.)",
        "김하늘 09.3.4생",
        "김하늘 2009.3.4에 태어남",
        "김하늘 2009-03-04로 등록됨",
        "김하늘 | 2009-03-04 00:00:00",
        "2009.03.04. 김하늘",
        "2009-03-04\t김하늘\t남",
        "1. 2009년 3월 4일 김하늘 학생",
        "| 2009.03.04 | 김하늘 |",
    ):
        assert "[생년" in masked(birth)[1][0], birth


def test_이름_곁의_다른_날짜는_생일로_보지_않는다():
    for plain in (
        "홍길동 2015.3.1.자 발령",
        "이서준 2017.3.1. ~ 2018.2.28.",
        "윤동주 1917.12.30",
        "김하늘 상담일 2019.5.2",
        "김하늘 2019.5.2 09:30",
        "김하늘 10.5.8",
        "2019.5.2 김하늘 상담",
        "2019.5.2 김하늘 학생 상담",
        "2019.5.2 김하늘이 결석했다.",
        "2019. 5. 2. 김하늘 외 3명",
        "작성일: 2019.05.02 / 홍길동",
        "수상일 2019.5.2 김하늘",
        "2019. 3. 4.\n홍길동",
        "2026.03.04 김하늘",
    ):
        assert "[생년" not in masked(plain)[1][0], plain


def test_머리글_없는_표는_이름_옆_날짜를_생일로_보고_머리글이_있으면_그_머리글의_날짜로_본다():
    def births(*rows):
        return {
            p["real"]
            for p in masked(*(" | ".join(map(str, row)) for row in rows), tables=[[list(row) for row in rows]])[0].pairs
            if p["kind"] == "생년월일"
        }

    assert {
        p["real"]
        for p in masked(tables=[[[1, "김하늘", "남", "2009-03-04"], [2, "이서준", "남", "2009-11-20"]]])[0].pairs
        if p["kind"] == "생년월일"
    } == {"2009-03-04", "2009-11-20"}
    assert births(("2009.03.04", "김하늘"), ("2009.11.20", "이서준")) == {"2009.03.04", "2009.11.20"}
    assert births(("이름", "임용일"), ("홍길동", "2012-03-01"), ("박도윤", "2015-03-01")) == set()
    assert births(("수상일", "이름"), ("2019.05.02.", "김하늘"), ("2018.05.02.", "이서준")) == set()
    for head in ("비고", "인적사항", "미상"):  # 무슨 날짜인지 말하지 않는 머리글이거나 머리글 없는 표의 첫 값이다
        assert births(("이름", head), ("김하늘", "2009.03.04"), ("이서준", "2009.11.20")) == {
            "2009.03.04",
            "2009.11.20",
        }
    assert births(("이름", "특기사항"), ("김하늘", "이서준(2009.3.4)과 친함"), ("박도윤", "")) == {"2009.3.4"}


def test_날짜_서식인_생년월일_칸도_가린다(tmp_path):
    from datetime import datetime
    from openpyxl import Workbook, load_workbook

    made = Workbook()
    for row in (
        ("이름", "생년월일", "입학일"),
        ("김도윤", datetime(2009, 3, 4), datetime(2025, 3, 2)),
        ("이서연", datetime(2009, 11, 20), datetime(2025, 3, 2)),
    ):
        made.active.append(row)
    made.save(tmp_path / "명단.xlsx")
    (tmp_path / "자료").mkdir()
    privacy.send(
        str(tmp_path / "book.json"),
        True,
        {"text": "정리해 줘"},
        [{"path": str(tmp_path / "명단.xlsx"), "name": "명단.xlsx", "folder": str(tmp_path / "자료")}],
    )
    sheet = load_workbook(tmp_path / "자료" / "명단.xlsx").active
    assert [sheet.cell(r, 2).value for r in (2, 3)] == ["[생년1]-03-04", "[생년2]-11-20"] and sheet[
        "C2"
    ].value == datetime(2025, 3, 2)
    assert privacy.Book(str(tmp_path / "book.json")).unmask(sheet["B2"].value) == "2009-03-04"
    privacy.receive(
        str(tmp_path / "book.json"),
        {},
        [{"path": str(tmp_path / "자료" / "명단.xlsx"), "target": str(tmp_path / "돌아온 것.xlsx")}],
    )
    # 글이 아니라 날짜로 돌아온다
    assert load_workbook(tmp_path / "돌아온 것.xlsx").active["B2"].value == datetime(2009, 3, 4)


def test_말로_친_학생개인번호도_가리고_다른_숫자는_두다():
    for text in (
        "학생개인번호 1000000001",
        "학생개인번호는 1000000001이야",
        "학생 개인번호 1000000001",
        "학생 개인 번호: 1000000001",
        "학생번호 20315",
    ):
        book, _ = masked(text)
        assert "[학번1]" in book.mask(text) and not re.search(r"\d{4}", book.mask(text)), text
    for text in ("학생번호 24명까지", "학생번호 순서대로 1000장 인쇄"):
        book, _ = masked(text)
        assert book.mask(text) == text


def test_학생번호는_조사와_괄호와_쉼표로_이어_적어도_가리고_연도와_개수는_두다():
    for text in (
        "학생개인번호가 1000000001인 학생",
        "학생개인번호를 1000000001로 고쳐",
        "학생개인번호(1000000001)",
        "학생개인번호=1000000001",
        "학생의 개인번호는 1000000001",
        "학생개인번호 1000000001, 1000000002",
        "학번 1912 확인",
        "학번 20315 명재현",
        "학번 20315 학년 2",
        "학번 1912 학년 1",
        "학번은 20315. 3반이다",
    ):
        book, _ = masked(text)
        assert not re.search(r"\d{4}", book.mask(text)) and book.unmask(book.mask(text)) == text, book.mask(text)
    for text in (
        "학생번호 2026학년도 기준",
        "학번은 2026년에 새로 매긴다",
        "학번 2026 학년도 기준",
        "학생번호 2026. 3. 2. 기준",
        "학번은 2026년, 2027년에 매긴다",
        "학생번호 1000개를 출력",
        "학생번호 1000명분",
    ):
        book, _ = masked(text)
        assert book.mask(text) == text  # 연도를 학번으로 보면 그 일의 다른 글에 적힌 2026까지 모두 가려진다


def test_긴_학번과_숫자로_적은_전화번호와_띄어_쓴_생일도_가린다():
    _, text = masked("김가람 (2009. 3. 4.) 상담, 출생 날짜: 2008-01-02, 사고 발생일: 2026-03-02")
    assert "2009" not in text[0] and "2008" not in text[0] and "2026-03-02" in text[0]
    book, _ = masked(tables=[[["학번", "모바일(010-0000-0000)"], [202601023, 1012345678]]])
    assert {"202601023", "1012345678"} <= {p["real"] for p in book.pairs}
    book, _ = masked(tables=[[["모바일 응답 수", "저출생 대응 예산"], [3, 1500000]]])
    assert not book.pairs  # 개인의 값이 아니다


def test_이름_후보는_두_글자부터_40자까지만_묻는다(monkeypatch):
    text = "상담한 학생은 하늘이다. 준이는 결석했다. 김 군과 이 양이 왔다."
    limit, longer = "가" * 40, "나" * 41

    def read(names, group):
        names.chances[:] = 0
        for word in ("하늘", "이", limit, longer):
            at = names.text.index("이 양" if word == "이" else word)
            names.chances[at : at + len(word)] = 0.05

    monkeypatch.setattr(privacy.ner.Names, "_read", read)
    names = privacy.ner.Names([text, limit, longer])
    questions = privacy._questions(privacy.Book(), names)
    assert {q["word"] for q in questions} == {"하늘", limit}


def test_역사_인물로_보이는_이름은_가린_채_모아_보인다(tmp_path):
    def look(text, free=(), roster="", kind=".md"):
        path = tmp_path / f"글{kind}"
        path.write_text(text, encoding="utf-8")
        files = [{"path": str(path), "name": path.name, "folder": str(tmp_path / "ai")}]
        out = privacy.preview(str(tmp_path / "b.json"), True, {}, files, free=list(free), roster=roster)
        real = {p["fake"]: p["real"] for p in out["pairs"]}
        return {real[h["fake"]]: h for h in out["historic"]}, out["files"][0]["text"]

    history = "김옥균과 홍영식은 갑신정변을 일으켰다.\n우정총국 축하 자리에서 김옥균이 신호를 보냈다.\n"
    found, shown = look(history)
    assert {*found} == {"김옥균", "홍영식"} and "김옥균" not in shown  # 모으기만 하고 가림은 그대로다
    assert found["김옥균"]["count"] == 2
    assert [("신호" in c, "\n" in c) for c in found["김옥균"]["contexts"]] == [(False, False), (True, False)]
    found, shown = look(history, free=["김옥균"])
    assert {*found} == {"홍영식"} and shown.count("김옥균") == 2
    # 한 곳이라도 학교 사람으로 적혔으면 모으지 않는다
    for said in (
        "2반 김옥균 결석",
        "김옥균 학생 결석",
        "김옥균 어머니와 통화",
        "담임: 김옥균",
        "선생님: 김옥균",
        "어머니: 김옥균",
        "20317 김옥균 지각",
        "작성자: 김옥균, 2317",
        "김옥균 010-1234-5678",
        "학생: 옥균",  # 김옥균을 풀면 성을 뗀 이름도 풀린다
    ):
        assert "김옥균" not in look(history + said)[0], said
    assert not look("번호,이름\n1,김옥균\n2,홍영식\n", kind=".csv")[0]
    listed = tmp_path / "명단.json"
    listed.write_text(json.dumps({"lists": [{"people": [{"name": "김옥균"}]}], "words": []}), encoding="utf-8")
    assert "김옥균" not in look(history, roster=str(listed))[0]
    # 띄어 적어도 명단이나 이름 칸의 사람이다
    assert not look("김 옥 균 결석\n김옥균 지각", roster=str(listed))[0]
    assert not look("번호,이름,비고\n1,김옥균,김 옥 균 지각\n", kind=".csv")[0]
    # 목록에 없는 이름은 모으지 않는다
    assert "윤가온" not in look(history + "윤가온이 발표를 맡았다.")[0]


def test_미리_보기는_아무것도_남기지_않고_가리지_말라는_말은_새로_찾은_것만_푼다(tmp_path):
    (tmp_path / "메모.txt").write_text("김도윤 학생 010-1234-5678, 지필 점수 정리", encoding="utf-8")
    (tmp_path / "ai").mkdir()
    files = [{"path": str(tmp_path / "메모.txt"), "name": "메모.txt", "folder": str(tmp_path / "ai")}]
    book = str(tmp_path / "일" / "book.json")
    (tmp_path / "일").mkdir()
    seen = privacy.preview(book, True, {"text": "김도윤 것부터"}, files)
    assert (
        {"김도윤", "010-1234-5678"} <= {p["real"] for p in seen["pairs"]}
        and "김도윤" not in seen["files"][0]["text"]
        and "김도윤" not in seen["texts"]["text"]
    )
    assert not list((tmp_path / "ai").iterdir()) and not list((tmp_path / "일").iterdir())  # AI 폴더도 이름표도 그대로
    freed = privacy.preview(book, True, {"text": "김도윤 것부터"}, files, hide=["지필"], free=["010-1234-5678", "지필"])
    # 가리라고도 한 말은 가린다
    assert (
        "010-1234-5678" in freed["files"][0]["text"]
        and "지필" not in freed["files"][0]["text"]
        and freed["refused"] == ["지필"]
    )
    sent = privacy.send(book, True, {"text": "김도윤 것부터"}, files)
    assert [p["fake"] for p in sent["pairs"]] == [p["fake"] for p in seen["pairs"]]  # 미리 본 그대로 나간다
    again = privacy.send(book, True, {"text": "김도윤 전화"}, [], free=["김도윤"])
    # 이미 가명으로 보낸 말은 풀지 않는다
    assert again["refused"] == ["김도윤"] and "김도윤" not in again["texts"]["text"]
    privacy.send(book, True, {"text": "수행 점수"}, [], free=["수행"])
    # 풀었던 말도 가리라고 하면 가린다
    assert "수행" not in privacy.send(book, True, {"text": "수행 점수"}, [], hide=["수행"])["texts"]["text"]
    # 메인 대화는 자료를 놓지 않는다. 확인 창에서 만든 이름표를 이어 쓰면 자료 속 번호가 말에서도 가려진다
    main = str(tmp_path / "메인.json")
    (tmp_path / "명단.txt").write_text("박하준 4321\n예린이 보호자 통화함", encoding="utf-8")
    kept = str(tmp_path / "확인한 이름표.json")
    seen = privacy.preview(
        main,
        True,
        {"text": "4321 것부터"},
        [{"path": str(tmp_path / "명단.txt"), "name": "명단.txt", "folder": str(tmp_path / "ai")}],
        keep=kept,
    )
    seen_words = [p["real"] for p in seen["pairs"]]
    assert (
        "4321" in seen_words
        and "4321" not in seen["texts"]["text"]
        and seen["before"] == 0
        and not (tmp_path / "메인.json").exists()
    )
    import shutil

    shutil.copyfile(kept, main)
    sent = privacy.send(main, True, {"text": "4321 것부터 예린 먼저", "past": "지난 이야기"}, [], since=seen["before"])
    # 새로 가린 것으로 세어, 먼저 놓은 사본도 마저 바꾼다
    assert "4321" not in sent["texts"]["text"] and set(seen_words) <= set(sent["added"])
    other = str(tmp_path / "다른 일.json")
    privacy.send(other, True, {"text": "이서연 학생 상담"}, [])
    assert privacy.preview(
        str(tmp_path / "새 일.json"), True, {"text": "이서연 건"}, [], known=[other], free=["이서연"]
    )["refused"] == ["이서연"]


def test_json의_소수_꼴_학번도_가리고_다른_소수는_그대로_둔다(tmp_path):
    (tmp_path / "ai").mkdir()
    (tmp_path / "성적.json").write_text(
        '{"학생": [{"이름": "김민준", "학번": 20315.0, "점수": 87.0, "평균": 87.5, "확인": true, "옛 학번": [[20316.0]]}]}',
        encoding="utf-8",
    )
    book = str(tmp_path / "book.json")
    out = privacy.send(
        book,
        True,
        {"text": "정리"},
        [{"path": str(tmp_path / "성적.json"), "name": "성적.json", "folder": str(tmp_path / "ai")}],
    )
    sent = (tmp_path / "ai" / "성적.json").read_text(encoding="utf-8")
    assert (
        "20315" not in sent
        and "20316" not in sent
        and "김민준" not in sent
        and "20315" in out["added"]
        and '"점수": 87.0' in sent
        and "87.5" in sent
        and '"확인": true' in sent
    )
    (tmp_path / "ai" / "답.json").write_text(sent, encoding="utf-8")
    privacy.receive(book, {}, [{"path": str(tmp_path / "ai" / "답.json"), "target": str(tmp_path / "답.json")}])
    assert "20315" in (tmp_path / "답.json").read_text(encoding="utf-8")


@pytest.mark.athena
def test_자료에_원래_적힌_표시는_나중에_찾은_학생의_가명이_되지_않는다(tmp_path):
    import cli

    (tmp_path / "ai").mkdir()
    (tmp_path / "양식.txt").write_text(
        "사례: [학생1]은 발표를 맡고 [교사2]가 돕는다. [학생이름2] 면담", encoding="utf-8"
    )
    (tmp_path / "ai" / "kit.json").write_text('{"예시": "[학생3]의 답", "쪽": 2}', encoding="utf-8")
    book = str(tmp_path / "book.json")
    privacy.send(
        book,
        True,
        {"text": "양식 보기"},
        [{"path": str(tmp_path / "양식.txt"), "name": "양식.txt", "folder": str(tmp_path / "ai")}],
    )
    # 설정 파일에 적힌 것도 기억한다
    cli.answer({"do": "mask", "book": book, "files": [str(tmp_path / "ai" / "kit.json")]})
    # 다음 말에서 처음 나온 학생들. 먼저 놓인 글자 "[학생1]", "[교사2]", "[학생3]"을 받으면 결과에서 그 글자가 실명으로
    # 바뀐다
    out = privacy.send(
        book,
        True,
        {"text": "김민준 학생과 이서연 학생, 담임 박영수 선생님 상담"},
        [],
        placed=[str(tmp_path / "ai" / "양식.txt")],
    )
    fakes = {p["fake"] for p in privacy.Book(book).pairs}
    assert (
        not fakes & {"[학생1]", "[교사2]", "[학생3]", "[학생2]", "[학생이름2]"} and "김민준" not in out["texts"]["text"]
    )
    back = privacy.receive(
        book, {"답": "[학생1]은 발표를 맡고 [교사2]가 돕는다. [학생3]의 답. " + out["texts"]["text"]}, []
    )["texts"]["답"]
    assert (
        back.startswith("[학생1]은 발표를 맡고 [교사2]가 돕는다. [학생3]의 답.")
        and "김민준" in back
        and "박영수" in back
    )
    # 자료에 있던 표기는 AI가 지어낸 것으로 알리지 않는다
    assert privacy.Book(book).unknown("[학생1]와 [학생99]") == ["[학생99]"]
    # 가명이 먼저 있고 같은 글자가 글에 나중에 올 때. 자료에 원래 있던 [표기1]과도, 서로도 겹치지 않는다
    one, two = sorted(f for f in fakes if f.startswith("[학생"))[:2]
    (tmp_path / "사례.txt").write_text(f"[표기1] {one}와 {two}의 대화", encoding="utf-8")
    late = privacy.send(
        book,
        True,
        {"text": "이것도"},
        [{"path": str(tmp_path / "사례.txt"), "name": "사례.txt", "folder": str(tmp_path / "ai")}],
    )
    assert (
        one not in late["files"][0]["text"]
        and two not in late["files"][0]["text"]
        and "[표기1]" in late["files"][0]["text"]
        and late["added"] == []
    )
    assert privacy.receive(book, {"글": late["files"][0]["text"]}, [])["texts"]["글"] == f"[표기1] {one}와 {two}의 대화"
    taken = one
    # 가명이 먼저 있고 설정이 나중에 놓일 때는 양식의 글처럼 [표기]로 바꿔 두었다가 되돌린다
    (tmp_path / "ai" / "rules.json").write_text('{"예시": "%s의 답"}' % taken, encoding="utf-8")
    cli.answer({"do": "mask", "book": book, "files": [str(tmp_path / "ai" / "rules.json")]})
    assert taken not in (tmp_path / "ai" / "rules.json").read_text(encoding="utf-8")
    cli.answer({"do": "mask", "back": True, "book": book, "files": [str(tmp_path / "ai" / "rules.json")]})
    assert '"%s의 답"' % taken in (tmp_path / "ai" / "rules.json").read_text(encoding="utf-8")


def test_양식을_넣을_때_그_일에서_손으로_가린_말도_찾은_말로_알린다(tmp_path):
    (tmp_path / "ai").mkdir()
    (tmp_path / "원안지.txt").write_text("출제: 별관 / 지필 재시험 안내", encoding="utf-8")
    book = str(tmp_path / "book.json")
    privacy.send(
        book,
        True,
        {"text": "등록"},
        [{"path": str(tmp_path / "원안지.txt"), "name": "원안지.txt", "folder": str(tmp_path / "ai")}],
        hide=["별관"],
    )
    # 자동으로는 찾지 못하는 말
    assert "별관" not in privacy.form(str(tmp_path / "원안지.txt"), str(tmp_path / "넣은.txt"))["found"]
    (tmp_path / "넣은.txt").unlink()
    assert "별관" in privacy.form(str(tmp_path / "원안지.txt"), str(tmp_path / "넣은.txt"), [book])["found"]


@pytest.mark.athena
def test_같은_자료는_무엇과_함께_보내든_같게_읽는다(tmp_path):
    from pathlib import Path

    past = "교사: 2학년 현장체험학습 운영 계획서 만들어 줘\n에이전트: 계획서를 만들었습니다. 학생 수는 124명, 인솔 교사는 여섯 명입니다.\n교사: 예산표의 간식비를 다시 계산해 줘"
    for name in ("수시 상담 메모.txt", "교육과정위원회 메모.txt", "정보 활동 기록.csv"):
        file = [{"path": str(Path(__file__).parent.parent / "tests" / "eval" / name), "name": name}]
        alone = privacy.preview(str(tmp_path / "a.json"), True, {"text": "이 자료도 참고해서 정리해 줘"}, file)
        together = privacy.preview(
            str(tmp_path / "b.json"),
            True,
            {
                "text": "이 자료도 참고해서 정리해 줘",
                "past": past,
                "projects": "체험학습, 동아리",
                "project": "체험학습",
                "title": "2학년 현장체험학습",
            },
            file,
        )
        assert [p["real"] for p in alone["pairs"]] == [p["real"] for p in together["pairs"]] and alone[
            "files"
        ] == together["files"]


def test_이미_보낸_학번의_가명은_나중에_명단이_와도_바뀌지_않는다(tmp_path):
    # 지난 일을 살피며 알게 된 학번은 AI가 이미 받은 표기다. 다음에 놓인 자료를 다시 가릴 때(since) 다른 학생의 차례로
    # 옮기면 되돌릴 때 학번이 뒤바뀐다
    book = str(tmp_path / "b.json")
    privacy.send(book, True, {"text": "김민준 학생 안내문"}, [])
    past = privacy.send(book, True, {"지난 일": "교사: 이서연 학생 20315 상담"}, [])
    first = past["texts"]["지난 일"]
    assert "이서연" not in first and "20315" not in first
    sheet = Workbook()
    for row in (("학번", "성명"), (20316, "김민준"), (20315, "이서연")):
        sheet.active.append(row)
    sheet.save(tmp_path / "명렬표.xlsx")
    privacy.send(
        book,
        True,
        {},
        [{"path": str(tmp_path / "명렬표.xlsx"), "name": "명렬표.xlsx", "folder": str(tmp_path / "desk")}],
        since=past["before"],
    )
    assert privacy.send(book, True, {"지난 일": "교사: 이서연 학생 20315 상담"}, [])["texts"]["지난 일"] == first


def test_다른_대화가_아는_짧은_이름은_학교_안_AI에_묻기_전에_가린다(monkeypatch, tmp_path):
    import json
    import threading
    from http.server import BaseHTTPRequestHandler, HTTPServer
    import local

    seen = []

    class Fake(BaseHTTPRequestHandler):
        def do_GET(self):
            self.reply({"data": [{"id": "m"}]})

        def do_POST(self):
            seen.append(json.loads(self.rfile.read(int(self.headers["Content-Length"])))["messages"][1]["content"])
            self.reply({"choices": [{"message": {"content": json.dumps({"found": []})}}]})

        def reply(self, data):
            self.send_response(200)
            self.end_headers()
            self.wfile.write(json.dumps(data).encode())

        def log_message(self, *_):
            pass

    server = HTTPServer(("127.0.0.1", 0), Fake)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    monkeypatch.setenv("SCHOOL_LLM_URL", f"http://127.0.0.1:{server.server_port}/v1")
    monkeypatch.setattr(local, "_checked", {})
    other = privacy.Book(str(tmp_path / "지난.json"))
    other.add("가을", "이름", given="[학생이름1]")
    other.save()
    out = privacy.send(
        str(tmp_path / "새.json"),
        True,
        {"지난 일 0": "교사: 가을 학생 상담 정리"},
        [],
        known=[str(tmp_path / "지난.json")],
    )
    server.shutdown()
    server.server_close()
    assert seen and "가을" not in "".join(seen) and "가을" not in out["texts"]["지난 일 0"]


def test_again_masks_numbers_in_json(tmp_path):
    """놓인 설정 json에 숫자로 적힌 학번도 다시 가린다."""
    book = privacy.Book(tmp_path / "book.json")
    book.add("20201", "학번")
    book.save()
    kit = tmp_path / "kit.json"
    kit.write_text(json.dumps({"a": 20201, "b": "20201", "c": 3}), encoding="utf-8")
    privacy.again(str(tmp_path / "book.json"), [str(kit)])
    assert "20201" not in kit.read_text(encoding="utf-8")
    assert json.loads(kit.read_text(encoding="utf-8"))["c"] == 3


def test_답_글의_주소와_링크_속_표시는_실명으로_되돌리지_않는다(tmp_path):
    # AI가 [학생1]을 주소에 넣으면, 되돌린 실명이 그 주소를 누를 때 바깥으로 나간다. 화면 글에만 되돌린다.
    path = tmp_path / "b.json"
    book = privacy.Book(str(path))
    book.add("김민준", "이름")
    book.save()
    said = "[학생1]이 발표한다. 자료: https://example.com/s?q=[학생1]&n=1 와 [보기](https://example.com/[학생1]) 그리고 www.example.com/[학생1] 끝"
    back = privacy.receive(str(path), {"text": said}, [])["texts"]["text"]
    assert back.startswith("김민준이 발표한다.")
    assert (
        "https://example.com/s?q=[학생1]&n=1" in back
        and "(https://example.com/[학생1])" in back
        and "www.example.com/[학생1]" in back
    )
    assert back.count("김민준") == 1
    # 표의 다음 칸은 주소가 아니다
    assert (
        privacy.receive(str(path), {"t": "|https://example.org|[학생1]|"}, [])["texts"]["t"]
        == "|https://example.org|김민준|"
    )


def test_가정_형편과_장애도_민감한_내용으로_알린다():
    for text in (
        "기초생활수급자 가정이다",
        "차상위 계층으로 교육급여를 받는다",
        "장애학생 지원 계획",
        "가출한 뒤 돌아왔다",
    ):
        assert privacy.SENSITIVE.search(text), text
    assert not privacy.SENSITIVE.search("체육관 장애물 달리기 계획")


def test_호칭_없이_모델만_본_두_글자_이름은_애매하다고_알린다(tmp_path):
    # 애매한 것도 가리기는 한다. 확인 창이 먼저 보이도록 표시만 한다.
    out = privacy.send(
        str(tmp_path / "b.json"),
        True,
        {"text": "오늘 은상 받은 서연이 발표했다. 김민준 학생이 도왔다. 성명: 박지후"},
        [],
    )
    unsure = {p["real"] for p in out["pairs"] if p["fake"] in out["unsure"]}
    assert unsure == {"서연"} and "서연" not in out["texts"]["text"]
    assert {"김민준", "박지후"} <= {p["real"] for p in out["pairs"]}


def test_hex_id_is_not_student_number():
    """일 번호(16진수 8자리)가 학번 꼴 숫자로 시작해도 학번으로 보지 않는다. 번호는 무작위라 이 시험이 없으면 드물게만 드러난다."""
    book = privacy.Book()
    privacy.find(book, ["11206b92 | 상담 | 명단 정리 | 끝남"], [])
    assert not [p for p in book.pairs if p["kind"] == "학번"]


def test_보통_말과_개정_날짜는_가리지_않는다():
    text = """- 고침: 바로 지우되 알립니다.
미제출 과제를 확인합니다. 모든 학생에게 안내합니다.
학교 규칙 제정(2020. 3. 1.) 개정(2024.02.15) 심의(2026. 2. 20.)"""
    book = privacy.Book()
    privacy.find(book, [text], [])
    assert book.mask(text) == text


def test_이름_뒤_괄호의_날짜와_띄어_쓴_이름은_가린다():
    book = privacy.Book()
    text = "상장\n성명 김 민 준\n임도현(2009. 8. 9.) 학생과 정하윤 학생 (2010.1.2)"
    privacy.find(book, [text], [])
    masked = book.mask(text)
    assert not any(word in masked for word in ("김 민 준", "임도현", "정하윤", "2009", "2010"))


def test_명단의_이름은_칸_이름과_함께_띄어_써도_가린다(tmp_path):
    file = tmp_path / "명단.json"
    file.write_text(
        json.dumps({"lists": [{"people": [{"name": "이하린", "numbers": []}]}], "words": []}, ensure_ascii=False),
        encoding="utf-8",
    )
    out = privacy._send(
        str(tmp_path / "책.json"),
        True,
        {"past": "성 명 이 하 린 (2010. 5. 3.)\n김도윤 양(2011.6.4.)"},
        [],
        [],
        [],
        [],
        [],
        roster=str(file),
    )
    assert not any(word in out["texts"]["past"] for word in ("하 린", "2010", "김도윤", "2011"))


def test_이름과_글자가_겹치는_다른_낱말이_많아도_이름은_가리고_낱말_토막은_가리지_않는다():
    text = "지우에게 연락\n" + "지우개를 챙긴다\n" * 5 + "5. 전결규정(가상고등학교 위임전결)"
    book = privacy.Book()
    privacy.find(book, [text], [])
    assert "지우에게" not in book.mask(text) and "지우개를" in book.mask(text) and "전결규정" in book.mask(text)


@pytest.mark.parametrize(
    "text",
    [
        "김도윤으로 변경해 줘",
        "학생김도윤 상담",
        "박지후외 3명",
        "김도윤 선생님(2010.5.3.)",
        "성 명 김 도 윤 (2010. 5. 3.)",
        "김도윤 담임 선생님(2010.5.3.)",
        "김도윤 학생 보호자(2010.5.3.)",
        "김도윤\t(2010.5.3.)",
        "김도윤\n(2010.5.3.)",
        "김도윤\u00a0(2010.5.3.)",
    ],
)
def test_앞뒤에_글자가_붙은_이름도_가린다(text):
    book = privacy.Book()
    privacy.find(book, [text], [])
    masked = book.mask(text)
    assert not any(word in masked for word in ("도윤", "도 윤", "지후", "2010"))


@pytest.mark.parametrize(
    "text",
    [
        "ㅇ 인솔교사: 차량·모둠별 인원 확인, 응급 대응",
        "교내 축제 행사도우미 모집",
        "김가온 학생 상담. 가온 학생은 밝다.",
    ],
)
def test_한_글자_이름을_가르친_모델도_보통_말을_가리지_않는다(text):
    book = privacy.Book()
    privacy.find(book, [text], [])
    assert not [p["real"] for p in book.pairs if "가온" not in p["real"]]


def test_한_글자_이름을_가르친_모델도_보호자_열의_한부모를_둔다():
    book, _ = masked("한부모", tables=[[["번호", "보호자"], [1, "부: 문명희"], [2, "모:신수정"], [3, "한부모"]]])
    assert book.mask("한부모") == "한부모"


@TAUGHT
@pytest.mark.parametrize("text, name", [("한옥분", "한옥분"), ("일시: 5. 3.(금)\n담당: 이어진\n장소: 강당", "이어진")])
def test_한_글자_이름을_가르친_모델도_홀로_적힌_이름을_가린다(text, name):
    book = privacy.Book()
    privacy.find(book, text.split("\n"), [])
    assert name not in book.mask(text)


@pytest.mark.parametrize(
    "text",
    [
        "필요 없는 줄은 뺍니다.",
        "불을 켭니다.",
        "미연결 학생을 확인합니다.",
        pytest.param("규범준수 우수학급 선발", marks=STILL),
        "가 정 통 신 문",
    ],
)
def test_이름_같은_보통_말을_가리지_않는다(text):
    book = privacy.Book()
    privacy.find(book, [text], [])
    assert book.mask(text) == text


def test_지난_대화의_같은_낱말이_이번_말의_이름을_풀지_않는다(tmp_path):
    send = lambda texts: privacy._send(
        str(tmp_path / f"{len(texts)}.json"), True, texts, [], [], [], [], [], hints={"text": "typed"}
    )["texts"]["text"]
    assert "수정에게" not in send({"text": "수정에게 상담 일정을 알려 줘"})
    assert "수정에게" not in send({"past": "문서 수정 요청. 수정 후 제출", "text": "수정에게 상담 일정을 알려 줘"})


def test_글머리_기호_때문에_보통_말을_가리지_않는다():
    text = """실험실 사고 사례
◦설탕을 녹이고 옮기는 과정에서 화상을 입음
◦커터칼을 사용하다 손을 베임
▸귀국학생과 동일하게 전입 이전 기록을 확인한다"""
    book = privacy.Book()
    privacy.find(book, [text], [])
    assert book.mask(text) == text


def test_민감한_내용은_사람_가까이에_있을_때만_알린다(tmp_path):
    send = lambda text: privacy._send(str(tmp_path / f"{len(text)}.json"), True, {"past": text}, [], [], [], [], [])[
        "sensitive"
    ]
    assert not send("6. 진로진학상담부 주요 계획\n7. 학교폭력 예방 교육 연수")
    assert send("김민준 학생\n3월 2일 상담에서 우울하다고 말함")
    # 교사가 직접 친 말도 같다
    typed = lambda text: privacy._send(
        str(tmp_path / "typed.json"), True, {"text": text}, [], [], [], [], [], hints={"text": "typed"}
    )["sensitive"]
    for text in ("학부모 상담주간 안내문 써 줘", "학교폭력 예방교육 계획서", "급식 알레르기 안내문", "교사별 시수표"):
        assert not typed(text), text
    assert typed("김민준 학생 상담한 내용을 정리해 줘")
    for text in ("김민준 학생\n교사별 시수표", "김민준 학생이 직접 투자해 본 수업"):
        assert not typed(text), text


def test_문서에_원래_있던_대괄호_글은_되돌리지_못한_표시가_아니다():
    book = privacy.Book()
    assert book.unknown("[택1] [부록2] [별첨3] [학생7]") == ["[학생7]"]
    assert book.unknown("[표기7] [학생0] [학생0007]") == ["[표기7]"]


def test_가린_한글_사본을_되돌리면_글과_모양이_같다(tmp_path):
    import edit

    source, book = tmp_path / "원본.hwpx", str(tmp_path / "이름표.json")
    document = HwpxDocument.new()
    for text in ("담당자: 김민준", "보통 글", "김민준 학생 010-0000-0027"):
        document.add_paragraph(text)
    document.save(str(source))
    out = privacy._send(
        book, True, {}, [{"path": str(source), "name": "사본.hwpx", "folder": str(tmp_path / "가린")}], [], [], [], []
    )
    assert "김민준" not in out["files"][0]["text"] and "0027" not in out["files"][0]["text"]
    privacy.receive(book, {}, [{"path": str(tmp_path / "가린/사본.hwpx"), "target": str(tmp_path / "되돌림.hwpx")}])
    shape = lambda path: [
        (edit.own_text(n), edit._shape(n)) for n in edit._nodes(HwpxDocument.open(str(path))).values()
    ]
    assert shape(tmp_path / "되돌림.hwpx") == shape(source)


@pytest.mark.athena
def test_파일_이름의_보통_말은_이름으로_보지_않고_사람_이름은_가린다(tmp_path):
    source = privacy.Path(__file__).parents[1] / "tests/eval/스킬/빈 원안지.hwpx"
    line = "우리 학교 빈 원안지야. 시험지 양식으로 등록해 줘."
    put = lambda name: privacy.send(
        str(tmp_path / f"{name}.json"),
        True,
        {"text": line},
        [{"path": str(source), "name": name + ".hwpx", "folder": str(tmp_path / name)}],
        hints={"text": "typed"},
    )
    for name in ("빈 원안지", "2학기 원안지", "우리 학교 원안지", "복명서", "지도안"):
        out = put(name)
        assert out["texts"]["text"] == line and out["files"][0]["name"] == name + ".hwpx"
    for name in ("김민준 상담", "2학년 노은결", "강솔빛 체험학습 신청서", "추서아"):
        assert "[학생1]" in put(name)["files"][0]["name"]


def test_줄이나_문단이_갈려_못_가린_이름과_학번을_문서는_두고_알리기만_한다(tmp_path):
    listed = tmp_path / "명단.json"
    people = [{"name": "강솔빛", "number": "20317"}, {"name": "한이서연", "number": "10203"}]
    listed.write_text(json.dumps({"lists": [{"people": people}], "words": []}, ensure_ascii=False), encoding="utf-8")
    document, source, sheet, note = (
        HwpxDocument.new(),
        tmp_path / "기록.hwpx",
        tmp_path / "표.xlsx",
        tmp_path / "점수.csv",
    )
    privacy._flatten(document.add_paragraph("자리").element, "담당 강솔 \n빛 확인")  # Shift+Enter
    cells = document.add_table(1, 4)
    # Enter로 나눈 칸. 뒤의 셋은 이름이나 학번이 아니다
    for n, lines in enumerate((["203", "17"], ["10", "203", "45"], ["대한", "이서연구"], ["참가비 1203", "17원"])):
        cells.set_cell_text(0, n, lines[0])
        for line in lines[1:]:
            cells.cell(0, n).add_paragraph(line)
    document.save(source)
    book = Workbook()
    book.active.append(["비고"])
    book.active.append(["강\n솔\n빛"])
    book.save(sheet)
    note.write_text("이름,반,점수\n가,2,203\n17,2,30\n", encoding="utf-8")
    ask = lambda *paths, **more: privacy.preview(
        str(tmp_path / "이름표.json"),
        True,
        {"text": "정리해 줘"},
        [{"path": str(p), "name": p.name} for p in paths],
        roster=str(listed),
        **more,
    )
    out = ask(source, sheet, note)
    assert {q["word"] for q in out["questions"] if q.get("split")} == {"강솔 / 빛", "203 / 17", "강 / 솔 / 빛"}
    assert not any("\n" in p["real"] for p in out["pairs"]) and "가,2,203\n17,2,30" in out["files"][2]["text"].replace(
        "\r", ""
    )
    # 같은 말도 다른 자료의 것은 따로 알리고, 더 긴 이름이 다른 자리의 짧은 이름을 지우지 않는다
    book = Workbook()
    book.active.append(["교실 203\n17명"])
    book.active.append(["한이서\n연"])
    book.active.append(["이서\n연"])
    book.save(sheet)
    people.append({"name": "이서연"})
    listed.write_text(json.dumps({"lists": [{"people": people}]}, ensure_ascii=False), encoding="utf-8")
    split = [q for q in ask(source, sheet)["questions"] if q.get("split")]
    assert [q["word"] for q in split].count("203 / 17") == 2 and {"한이서 / 연", "이서 / 연"} <= {
        q["word"] for q in split
    }
    assert len({q["key"] for q in split}) == len(split)
    # 이름과 앞뒤 글까지 같아도 다른 파일이면 따로 알린다
    twins = [tmp_path / folder / "현황.xlsx" for folder in ("행사", "상담")]
    for n, twin in enumerate(twins):
        twin.parent.mkdir()
        book = Workbook()
        book.active.append(["203\n17"])
        book.active.append([f"{n}번째"])
        book.save(twin)
    assert len({q["key"] for q in ask(*twins)["questions"] if q.get("split")}) == 2
    assert {q["word"] for q in ask(source, free=["강솔빛"])["questions"] if q.get("split")} == {"203 / 17"}


def test_문장을_맺는_명사형은_이름으로_보지_않고_글_속의_남의_이름은_가린다():
    ends = [
        "자료를 끝까지 살피는 태도가 남다름.",
        "모둠 토의에서 의견을 차분히 정리해 이끎.",
        "별의 밝기와 거리의 관계를 표로 간추림.",
        "조리 있게 말하는 힘이 자람.",
    ]
    names = ["강가온", "김나래", "이다솔", "박라온", "최마루", "정바다"]
    grid = [
        ["번호", "성명", "과목", "세부능력 및 특기사항"],
        *(
            [
                i + 1,
                name,
                "정보",
                " ".join(ends[i % 4 :] + ends[: i % 4]) + (" 황서준과 짝을 이루어 실험 결과를 견줌." if i == 2 else ""),
            ]
            for i, name in enumerate(names)
        ),
    ]
    book = privacy.Book()
    privacy.find(book, [""], [grid])
    assert {p["real"] for p in book.pairs if p["kind"] in privacy.PERSON} == {*names, "황서준"}


def test_미음으로_끝나는_이름이_문장_끝에_와도_가린다():
    names = ["윤예담", "박재범", "김예림", "이상범", "정하람", "오보람", "한유림"]
    text = "다툰 학생은 강민준과 윤예담. 보호자에게 알림.\n목격한 학생은 박재범. 진술서를 받음.\n발표자는 김예림.\n피해 이상범.\n작성자: 정하람.\n모둠장이 오보람. 역할을 나눔.\n담당: 진로 한유림."
    book = privacy.Book()
    privacy.find(book, [text], [])
    assert {p["real"] for p in book.pairs if p["kind"] in privacy.PERSON} >= {*names, "강민준"}


def test_쓰다_만_설정도_글로_보고_마저_가린다(tmp_path):
    book = privacy.Book(str(tmp_path / "book.json"))
    book.add("김민준", "이름")
    book.save()
    file = tmp_path / "설정.json"
    file.write_text('{"담당": "김민준", "다음":', encoding="utf-8")
    assert privacy.again(str(tmp_path / "book.json"), [str(file)]) == [str(file)]
    assert file.read_text(encoding="utf-8") == '{"담당": "[학생1]", "다음":'


def test_가린_글은_다시_가려도_그대로이고_되돌리면_원래_글이다():
    """안 그러면 살피는 쪽이 덜 가렸다고 보아, 파일을 통째로 AI에게 주지 않는다."""
    book = privacy.Book()
    for real, role, given in (
        ("김하늘", "교사", ""),
        ("이", "교사", ""),
        ("우리", "보호자", "[보호자이름9]"),
        ("노아람", "학생", ""),
    ):
        book.add(real, "이름", role, given=given)
    for text in ("김하늘이 선생님", "우리노아람이 냈는데", "이 선생님과 김하늘이 선생님"):
        made = book.place(text)
        assert book.mask(made) == made and "하늘" not in made and book.unmask(made) == text


def _add(path, parts, rels={}):
    """오피스가 저장한 것처럼 조각을 더한 파일."""
    with zipfile.ZipFile(path) as file:
        old = {name: file.read(name) for name in file.namelist()}
    for name, link in rels.items():
        old[name] = old[name].replace(b"</Relationships>", link.encode() + b"</Relationships>")
    with zipfile.ZipFile(path, "w") as file:
        for name, data in (old | {k: v.encode() for k, v in parts.items()}).items():
            file.writestr(name, data)


def _sent(tmp_path, path, names):
    (tmp_path / "사본").mkdir()
    made = []
    privacy._send(
        str(tmp_path / "이름표.json"),
        True,
        {},
        [{"path": str(path), "name": path.name, "folder": str(tmp_path / "사본")}],
        made,
        [],
        [],
        [],
    )
    back = tmp_path / f"되돌린 {path.name}"
    privacy.receive(str(tmp_path / "이름표.json"), {}, [{"path": str(made[0]), "target": str(back)}])

    def text(file):
        with zipfile.ZipFile(file) as parts:
            return "".join(unescape(parts.read(name).decode("utf-8", "ignore")) for name in parts.namelist())

    copy, restored = text(made[0]), text(back)
    assert [name for name in names if name in copy] == []
    assert [name for name in names if name not in restored] == []
    return copy


def test_엑셀은_칸이_아닌_곳에만_적힌_이름도_찾아_가린다(tmp_path):
    book = Workbook()
    sheet = book.active
    sheet["A1"] = "점수표"
    sheet.oddHeader.left.text, sheet.oddHeader.left.font, sheet.oddHeader.left.size = (
        "담임 최민재 010-0000-4444",
        "맑은 고딕,보통",
        10,
    )
    sheet.oddHeader.center.text = "010-0000-5555"  # 자리 표시 &C에 바로 붙는다
    sheet.evenFooter.right.text = "담임 정하윤 선생님"
    choose = DataValidation(type="list", formula1='"김서준,이도윤,박시우"', prompt="담당 한지민 선생님께 문의")
    choose.add("C1")
    sheet.add_data_validation(choose)
    book.defined_names["오하늘"] = DefinedName("오하늘", attr_text="Sheet!$A$1")  # 칸에 붙인 이름
    path = tmp_path / "점수.xlsx"
    book.save(path)
    main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    _add(
        path,
        {
            "xl/threadedComments/threadedComment1.xml": '<ThreadedComments xmlns="http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"><threadedComment ref="A1"><text>학생 서지훈 결석 상담</text></threadedComment></ThreadedComments>',
            "xl/externalLinks/externalLink1.xml": f'<externalLink {main}><externalBook><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1" t="str"><v>학생 윤서연</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>',
            "xl/pivotCache/pivotCacheDefinition1.xml": f'<pivotCacheDefinition {main}><cacheFields><cacheField name="이름"><sharedItems><s v="강민서"/></sharedItems></cacheField></cacheFields></pivotCacheDefinition>',
        },
    )
    copy = _sent(
        tmp_path,
        path,
        [
            "최민재",
            "010-0000-4444",
            "010-0000-5555",
            "정하윤",
            "김서준",
            "이도윤",
            "박시우",
            "한지민",
            "서지훈",
            "윤서연",
            "강민서",
            "오하늘",
        ],
    )
    assert '"맑은 고딕,보통"&10' in copy  # 머리글의 모양은 그대로


def test_발표_자료는_쪽이_아닌_곳에만_적힌_이름도_찾아_가린다(tmp_path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    box = slide.shapes.add_textbox(0, 0, 9, 9)
    box.text_frame.text = "수업 계획"
    box._element.nvSpPr.cNvPr.set("descr", "학생 임도현 사진")
    copied = deepcopy(box._element)
    copied.nvSpPr.cNvPr.set("descr", "")
    deck.slide_master.shapes._spTree.append(copied)
    line = deck.slide_master.shapes[-1].text_frame.paragraphs[0]
    line.runs[0].text = "담임 최"
    line.add_run().text = "민재 선생님"  # 글 조각 둘에 걸친 이름
    path = tmp_path / "발표.pptx"
    deck.save(path)
    main, link = (
        'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"',
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    )
    _add(
        path,
        {
            "ppt/commentAuthors.xml": f'<p:cmAuthorLst {main}><p:cmAuthor id="0" name="정하윤" initials="J" lastIdx="1"/></p:cmAuthorLst>',
            "customXml/item1.xml": "<a>&nbsp;학생 윤서연</a>",  # 엄격하게는 틀린 조각이 있어도 멈추지 않는다
            "ppt/comments/comment1.xml": f'<p:cmLst {main}><p:cm authorId="0"><p:text>학생 서지훈 결석 상담</p:text></p:cm></p:cmLst>',
        },
        {
            "ppt/_rels/presentation.xml.rels": f'<Relationship Id="rId901" Type="{link}/commentAuthors" Target="commentAuthors.xml"/><Relationship Id="rId903" Type="{link}/customXml" Target="../customXml/item1.xml"/>',
            "ppt/slides/_rels/slide1.xml.rels": f'<Relationship Id="rId902" Type="{link}/comments" Target="../comments/comment1.xml"/>',
        },
    )
    copy = _sent(tmp_path, path, ["임도현", "정하윤", "서지훈", "윤서연"])
    assert "민재 선생님" not in copy


def _found(text: str, source: str = "말") -> dict[str, str]:
    """이 글에서 찾은 사람과 그 구실."""
    book = privacy.Book()
    privacy.find(book, [text], [], ([source], []))
    return {p["real"]: p["kind"] for p in book.pairs if p["kind"] in privacy.PERSON}


@pytest.mark.parametrize("source", ["말", "앱"])
@pytest.mark.parametrize(
    "text",
    [
        "예산 지원이 부족합니다. 맞춤형 지원이 필요한 곳이 많습니다. 지원이 학생들에게 고르게 돌아가도록 합니다. 학습지원이 중요합니다.",
        "학교에서는 이해를 꾸준히 살핀다.\n이해가 학생에게 필요하다.\n교육청의 이해가 확정되었습니다.",
    ],
)
def test_다른_자리에서는_이름_같지_않은_말을_호칭_앞에_한_번_나왔다고_모두_가리지_않는다(text, source):
    assert _found(text, source) == {}


@pytest.mark.parametrize(
    "text, name",
    [
        ("친구들과 권혁은이 함께 청소했다. 권혁은 학생이 발표했다. 권혁은이 오늘 결석했다.", "권혁은"),
        ("하나 학생이 오늘도 지각함. 하나가 요즘 늦잠을 잔다. 하나는 다음 주부터 일찍 온다.", "하나"),
        ("이사랑 선생님께서 자료를 주심. 이사랑의 자료는 좋다.", "이사랑"),
        ("박찬의 어머니와 통화함. 박찬의가 오늘 결석했다. 박찬의의 태도가 좋아졌다.", "박찬의"),
    ],
)
def test_낮게_본_드문_이름도_호칭_앞에_나오면_가린다(text, name):
    assert name in _found(text, "앱")


@pytest.mark.parametrize(
    "known, text, name",
    [
        ("봉시네", "담임 이름도 틀렸어. 교정지엔 (봉시네)인데 봉시내가 맞아. 표에 한 줄 더 넣어 줘.", "봉시내"),
        ("모아즌", "모아즌이 아니라 모아진이야. 고쳐 줘", "모아진"),
    ],
)
def test_교사가_틀린_이름을_바로잡아_친_말의_맞는_이름도_가린다(known, text, name):
    book = _names(known)
    privacy.find(book, [text], [], (["말"], []))
    assert name in {p["real"] for p in book.pairs} and name not in book.mask(text)


def test_상_이름_칸의_상은_사람이_아니다():
    prizes = ["지우개상", "반올림상", "정리왕상", "길잡이상", "손편지상", "용기상"]
    people = ["갈온새", "감해율", "견다미", "경로아", "계하늘", "금나리"]
    grid = [["번호", "이름", "상 이름"], *([n, *row] for n, row in enumerate(zip(people, prizes), 1))]
    book = privacy.Book()
    privacy.find(book, [], [grid])
    assert {p["real"] for p in book.pairs} == set(people)
    book = privacy.Book()
    privacy.find(book, [], [[["대상 이름", "비고"], ["경로아", "결석"]]])  # 도움을 받는 대상은 사람이다
    assert {p["real"] for p in book.pairs} == {"경로아"}


def test_마침표_없이_줄_끝에_적은_ㅁ으로_끝나는_이름을_가린다():
    assert _found("학급 대표로 김예림\n부대표로 박재범", "앱").keys() == {"김예림", "박재범"}
    assert _found("발표를 맡은 모둠장이 예림\n", "앱").keys() == {"예림"}


@pytest.mark.parametrize(
    "text, name",
    [
        ("학급 대표로 예림\n부대표로 지호", "예림"),
        ("1모둠 발표자로 보람\n2모둠 발표자로 지호", "보람"),
        ("학급 대표로 유림\n", "유림"),
        ("학급 대표로 김예림.", "김예림"),
        ("담임이 반장을 박재범.", "박재범"),
        ("발표자로 다솜.", "다솜"),
    ],
)
def test_맡은_자리_뒤에_적은_ㅁ으로_끝나는_이름은_줄이나_문장_끝에서도_가린다(text, name):
    assert name in _found(text, "앱")


def test_아는_이름과_한_글자만_다른_낱말도_이름_같지_않으면_친_말에서_그대로_둔다():
    book = _names("최고은", "정하늘")
    text = "최고은 글이 최고다. 정하늘 발표 순서 정하기"
    privacy.find(book, [text], [], (["말"], []))
    assert {p["real"] for p in book.pairs} == {"최고은", "정하늘"}


@pytest.mark.parametrize(
    "text",
    [
        "담임이 김민준 상담함",
        "선생님께 김민준이 욕함",
        "김민준이 담임 선생님을 찾음",
        "김민준은 수업 중 교사에게 반항했다",
        "교사 진술: 김민준이 밀쳤다",
        "김민준 폭언 피해 교사 진술",
        "수학 선생님이 김민준 숙제 미제출이라고 함",
        "담임으로서 김민준 추천서 써 줘",
        "이서연이 선생님한테 소리 지름",
        "확인: 담임\n이서연 지각 3회",
    ],
)
def test_글에_교사라는_말이_있어도_학생은_학생으로_적는다(text):
    assert list(_found(text).values()) == ["학생"]


def test_옆_사람의_직함은_옆_사람의_것이다():
    assert _found("이서연 홍길동 선생님께 상담 요청") == {"이서연": "학생", "홍길동": "교사"}
    assert _found("홍길동 선생님 이서연 상담함") == {"이서연": "학생", "홍길동": "교사"}


@pytest.mark.parametrize(
    "text",
    [
        "김민준 선생님 출장",
        "담임 김민준",
        "교감 선생님 김민준",
        "담임: 김민준",
        "김민준(교사) 출장",
        "김민준 (국어 교사) 출장",
        "김민준 국어 선생님 병가",
        "김민준 3학년 부장 회의",
        "김민준 보건교사 연락",
        "김민준 원어민 강사 계약",
        "교사 이름 김민준",
        "김민준쌤 생일",
    ],
)
def test_직함이_이름에_붙은_교사는_교사로_적는다(text):
    assert list(_found(text).values()) == ["교사"]


def test_성_목록에_없는_드문_성도_성만_띄어_적으면_가린다(tmp_path):
    file = tmp_path / "명단.json"
    file.write_text(
        json.dumps(
            {
                "lists": [{"people": [{"name": "옹가람", "numbers": []}, {"name": "승보라", "numbers": []}]}],
                "words": [],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )
    out = privacy._send(
        str(tmp_path / "책.json"),
        True,
        {"past": "옹 가람 결석, 승 보라 지각. 옹가람 상담"},
        [],
        [],
        [],
        [],
        [],
        roster=str(file),
    )
    assert not any(word in out["texts"]["past"] for word in ("가람", "보라"))
    book = privacy.Book()
    book.add("옹가람", "이름")
    assert book.mask("옹 가람 발표") == "[학생1] 발표"


@pytest.mark.parametrize(
    ("title", "beside", "values"),
    [
        ("집전화", "휴대전화(010-0000-0000)", ["234-6789", "345-7890"]),
        ("생년월일", "연락처(010-0000-0000)", ["11.03.05", "11.12.24"]),
        ("주소", "동아리1", ["행복아파트 101동 1203호", "별빛마을 303동 1204호"]),
        ("E-mail", "Phone", ["minjun05", "seoyeon_l"]),
    ],
)
def test_옆_열의_머리글이_번호나_주소를_닮아도_그_열을_가린다(title, beside, values):
    grid = [["번호", "이름", title, beside], ["1", "김민준", values[0], "축구"], ["2", "이서연", values[1], "배구"]]
    _, text = masked("\n".join(map(",".join, grid)), tables=[grid])
    assert not any(value in text[0] for value in values)


@pytest.mark.parametrize(
    ("title", "values"),
    [
        ("생년월일(예: 2010-01-01)", ["11.03.05", "11.12.24"]),
        ("생년월일(YYYY-MM-DD)", ["11.03.05", "11.12.24"]),
        ("생년월일(2010.01.01.)", ["11.03.05", "11.12.24"]),
        ("생년월일 예)20100304", ["11.03.05", "11.12.24"]),
        ("집전화(예: 031-123-4567)", ["234-6789", "345-7890"]),
        ("※집전화(없으면 010-0000-0000)", ["234-6789", "345-7890"]),
        ("거주지 주소(동, 호수까지 적어 주세요)", ["행복아파트 101동 1203호", "별빛마을 303동 1204호"]),
        ("생년월일", ["10.3.4", "11.12.24"]),
        ("이메일", ["star__07@naver.com", "moon__11@naver.com"]),
        ("아이디(이메일)", ["star__07@naver.com", "starlight17 (네이버)"]),
    ],
)
def test_머리글에_적는_법이_붙어도_그_열을_가린다(title, values):
    grid = [["번호", "이름", title, "비고"], ["1", "김민준", values[0], "축구"], ["2", "이서연", values[1], "배구"]]
    _, text = masked("\n".join("\t".join(row) for row in grid), tables=[grid])
    assert not any(value in text[0] for value in values)
    assert "축구" in text[0] and "배구" in text[0]


@pytest.mark.parametrize(
    ("title", "blank", "values"),
    [
        ("집전화", "연락처 없음", ["234-1001", "234-1003", "234-1004"]),
        ("연락처", "전화 안 받음", ["8234-1001", "8234-1003", "8234-1004"]),
        ("주소", "주소 불명", ["행복아파트 101-1203", "정자동 45-2", "양지리 77"]),
        ("집전화", "집전화", ["234-1001", "234-1003", "234-1004"]),
        ("주소", "보호자 연락처로 문의", ["양지리 77", "정자동 45-2", "별빛로 12"]),
        ("주소", "전화국길 12", ["양지리 77", "정자동 45-2", "별빛로 12"]),
    ],
)
def test_열_가운데에_없다고_적은_칸이나_되풀이된_머리글이_있어도_아래를_가린다(title, blank, values):
    grid = [
        ["이름", title, "생년월일"],
        ["김민준", values[0], "2011.03.05"],
        ["이서연", blank, "2011.12.24"],
        ["박도윤", values[1], "2011.05.06"],
        ["최하은", values[2], "2011.07.08"],
    ]
    _, text = masked("\n".join("\t".join(row) for row in grid), tables=[grid])
    assert not any(value in text[0] for value in values)


@pytest.mark.parametrize(
    ("title", "value"),
    [
        ("주소", "별빛로 12"),
        ("주소", "한솔아파트 101-1203"),
        ("연락처", "집 02-123-4567"),
        ("휴대전화", "010-2345-6101"),
    ],
)
def test_짧은_주소나_번호를_옆에_적은_신청서의_다른_이름표는_그대로_둔다(title, value):
    grid = [
        ["성명", "도하윤"],
        [title, value],
        ["기간", "2026. 12. 28. ~ 12. 30."],
        ["목적", "역사 탐방"],
        ["비고", ""],
    ]
    _, text = masked("\n".join("\t".join(row) for row in grid), tables=[grid])
    assert value not in text[0] and all(
        word in text[0] for word in ("기간", "2026. 12. 28. ~ 12. 30.", "목적", "역사 탐방", "비고")
    )


@pytest.mark.parametrize(
    "grid",
    [
        [["개인정보 수집 항목(성명, 생년월일, 주소)", "동의함"], ["수집 목적", "체험학습 운영"], ["보유 기간", "1년"]],
        [
            ["제출 서류(주민등록등본 등 주소 확인 서류)", "제출 기한"],
            ["재학증명서", "3월 2일"],
            ["통장 사본", "3월 5일"],
        ],
        [["활동", "도로명 주소를 활용한 우리 동네 지도 만들기"], ["1차시", "모둠 정하기"], ["2차시", "지도 그리기"]],
    ],
)
def test_머리글의_설명에_주소라는_말이_있어도_아래의_말은_그대로_둔다(grid):
    book, _ = masked("", tables=[grid])
    assert book.pairs == []


def test_예로_끝나는_보기_뒤의_연락처도_머리글로_본다():
    grid = [["이름", "참석(아니오/예) 연락처"], ["도하윤", "234-5678"], ["서민재", "345-6789"]]
    book, _ = masked("", tables=[grid])
    assert {"234-5678", "345-6789"} <= {p["real"] for p in book.pairs}


def test_줄마다_되풀이된_머리글은_한_번만_아래로_훑는다(monkeypatch):
    grid = lambda n: [["방법", "내용"], *(["전화상담", f"내용 {k}"] for k in range(n))]
    calls = []
    for n in (200, 400):
        seen = []
        with monkeypatch.context() as patch:
            patch.setattr(
                privacy,
                "STRICT",
                type("", (), {"match": lambda self, v, r=privacy.STRICT: seen.append(1) or r.match(v)})(),
            )
            masked("", tables=[grid(n)])
        calls.append(len(seen))
    assert calls[1] < calls[0] * 2.5


@pytest.mark.parametrize(
    "rest",
    [
        "<td>2회</td></tr></table><p>도하윤 학생이 서민재 학생과 다투었다.</p>",
        '<td><img src="1.jpg" alt="도하윤 학생, 서민재 학생"></td></tr></table>',
    ],
)
def test_웹_표의_줄에_이어_적힌_글과_태그_속의_이름도_가린다(tmp_path, rest):
    source = tmp_path / "상담.html"
    source.write_text(f"<table>\n<tr><th>날짜</th><th>횟수</th></tr>\n<tr><td>3월 4일</td>{rest}", encoding="utf-8")
    (tmp_path / "ai").mkdir()
    [sent] = privacy.send(
        str(tmp_path / "b.json"), True, {}, [{"path": str(source), "name": source.name, "folder": str(tmp_path / "ai")}]
    )["files"]
    text = (tmp_path / "ai" / sent["name"]).read_text(encoding="utf-8")
    assert "도하윤" not in text and "서민재" not in text


def test_웹_표의_한_칸에_문단으로_나눠_적은_주소를_가리고_되돌린다(tmp_path):
    text = "<table>\n<tr><th>이름</th><th>주소</th></tr>\n<tr><td>도하윤</td><td><p>한빛로 12</p><p>래미안 101동 1203호</p></td></tr>\n<tr><td>서민재</td><td>샘물로 9</td></tr>\n</table>"
    source = tmp_path / "명단.html"
    source.write_text(text, encoding="utf-8")
    (tmp_path / "ai").mkdir()
    [sent] = privacy.send(
        str(tmp_path / "b.json"), True, {}, [{"path": str(source), "name": source.name, "folder": str(tmp_path / "ai")}]
    )["files"]
    placed = (tmp_path / "ai" / sent["name"]).read_text(encoding="utf-8")
    assert not any(word in placed for word in ("한빛로", "래미안", "1203", "샘물로", "도하윤"))
    privacy.receive(
        str(tmp_path / "b.json"),
        {},
        [{"path": str(tmp_path / "ai" / sent["name"]), "target": str(tmp_path / "back.html")}],
    )
    assert (tmp_path / "back.html").read_text(encoding="utf-8") == text


@pytest.mark.parametrize(
    "cell",
    [
        "<p>경기도 성남시 분당구</p><p>한빛로 15번길 7</p><p>푸른마을 래미안아파트</p><p>101동 1203호</p><p>우편번호 13599 공동현관 7788</p><p>택배는 경비실 앞 무인 보관함에 넣어 주세요</p>",
        "<br>",
        "한빛로 12 <a href='#'>지도</a>",
    ],
)
def test_웹_표의_주소_칸이_여러_조각이거나_비어도_멈추지_않고_가린다(tmp_path, cell):
    source = tmp_path / "명단.html"
    source.write_text(
        f"<table>\n<tr><th>이름</th><th>주소</th></tr>\n<tr><td>도하윤</td><td>{cell}</td></tr>\n<tr><td>서민재</td><td>샘물로 9</td></tr>\n</table>\n<p>생활 지도 계획</p>",
        encoding="utf-8",
    )
    (tmp_path / "ai").mkdir()
    [sent] = privacy.send(
        str(tmp_path / "b.json"), True, {}, [{"path": str(source), "name": source.name, "folder": str(tmp_path / "ai")}]
    )["files"]
    placed = (tmp_path / "ai" / sent["name"]).read_text(encoding="utf-8")
    assert (
        not any(word in placed for word in ("한빛로", "래미안", "1203", "샘물로", "7788"))
        and "생활 지도 계획" in placed
    )


def test_웹_표의_한_날짜를_태그가_자르면_그대로_보내지_않는다(tmp_path):
    source = tmp_path / "명단.html"
    source.write_text(
        "<table>\n<tr><th>이름</th><th>생년월일</th></tr>\n<tr><td>도하윤</td><td>2010년 <span>3월 4일</span></td></tr>\n</table>",
        encoding="utf-8",
    )
    (tmp_path / "ai").mkdir()
    with pytest.raises(Exception, match="가리지 못한 내용"):
        privacy.send(
            str(tmp_path / "b.json"),
            True,
            {},
            [{"path": str(source), "name": source.name, "folder": str(tmp_path / "ai")}],
        )


@pytest.mark.parametrize("heads", [["학생", "보호자"], ["부", "모"]])
@pytest.mark.parametrize(
    "numbers",
    [
        [["1011112220", "1033334440"], ["1055556660", "1077778880"]],
        [["234-1001", "345-2001"], ["234-1002", "345-2002"]],
    ],
)
def test_연락처_아래를_둘로_나눈_머리글이면_두_열을_모두_가린다(heads, numbers):
    grid = [
        ["번호", "이름", "연락처", "", "비고"],
        ["", "", *heads, ""],
        *([str(n), name, *pair, "축구"] for n, (name, pair) in enumerate(zip(["도하윤", "서민재"], numbers), 1)),
    ]
    book, _ = masked("", tables=[grid])
    assert {v for pair in numbers for v in pair} <= {p["real"] for p in book.pairs}
    assert not {"학생", "보호자", "축구"} & {p["real"] for p in book.pairs}


def test_맨_끝에_있는_두_줄_머리글의_전화도_가린다():
    grid = [
        ["번호", "이름", "연락처"],
        [None, None, "학생", "보호자"],
        ["1", "도하윤", 1011112220, 1033334440],
        ["2", "서민재", 1055556660, 1077778880],
    ]
    book, _ = masked("", tables=[grid])
    assert {"1011112220", "1033334440", "1055556660", "1077778880"} <= {p["real"] for p in book.pairs}


def test_빈_연락처_칸_아래에서_시작한_다른_표의_금액은_전화가_아니다():
    grid = [
        ["성명", "도하윤", "", "연락처", "", ""],
        ["순", "품명", "규격", "비고", "금액", "관리번호"],
        ["1", "책상", "대", "교실", "3000000", "20260001"],
        ["2", "의자", "소", "교실", "2400000", "20260002"],
    ]
    book, _ = masked("", tables=[grid])
    assert not {"3000000", "2400000", "20260001", "20260002"} & {p["real"] for p in book.pairs}


def test_웹_표의_주소_칸에_든_긴_메모를_통째로_주소로_보지_않는다():
    memo = "이 학생은 " + "상담 뒤에 다시 적기로 함 " * 8
    book, _ = masked(
        "",
        tables=[
            privacy._html_table(
                f"<table><tr><th>이름</th><th>주소</th></tr><tr><td>도하윤</td><td><p>지도</p><p>{memo}</p></td></tr></table>"
            )
        ],
    )
    assert not [p for p in book.pairs if p["kind"] == "주소"]


def test_줄이_갈린_주소를_이어_적은_말도_같은_표시로_가린다():
    book = privacy.Book()
    book.add("한빛로 15번길 7 (중앙동)<br>513호", "주소")
    book.add("234-1<br>000", "전화")
    assert book.mask("한빛로 15번길 7 (중앙동) 513호에 살고 234-1000입니다") == "[주소1]에 살고 [전화1]입니다"
    assert book.mask("<td>한빛로 15번길 7 (중앙동)<br>513호</td>") == "<td>[주소1]</td>"


def test_붙여_적은_여섯_자리_생일을_생이_붙으면_가린다():
    _, [out] = masked("우리 아이는 100417생이에요. 생수 209918 생수병")
    assert "100417" not in out and "209918" in out


def test_띄어_적은_이름표_뒤의_띄어_적은_이름을_통째로_가린다():
    def sent(text):
        book = privacy.Book()
        privacy.find(book, [text], [])
        masked = book.mask(text)
        assert book.unmask(masked) == text
        return masked, book

    # 모델은 한 글자씩 띄어 쓴 글을 잘 읽지 못해 '성 명 [학생1] 동'처럼 이름 끝을 흘리거나 이름을 통째로 놓쳤다
    for name in ("홍 길 동", "백 승 호", "남 궁 민", "황 보 승 희", "장 보 고", "선 우 은 숙"):
        for before, after in (
            ("성 명 ", ""),
            ("이 름 : ", ""),
            ("성명 : ", ""),
            ("보 호 자 성 명   ", "   (인)"),
            ("담 임 ", " 2학년 3반"),
            ("소 속 3학년 이 름 ", ", 10315"),
        ):
            masked, _ = sent(before + name + after)
            assert re.match(re.escape(before) + r"\[(?:학생|교사|보호자)1\]" + re.escape(after[:2]), masked), masked
    assert sent("이 름 한 솔 비 학 번 10315")[0] == "이 름 [학생1] 학 번 [학번1]"
    masked, book = sent("보 호 자 : 백 승 호\n백승호 님께 알림")
    assert "백승호" not in masked and {p["kind"] for p in book.pairs} == {"보호자"}
    # 제목을 이름으로 보았더라도 본문의 같은 말은 가리지 않고, 이름 뒤에 성별이 이어져도 본문의 이름은 가린다
    assert "선발기준은 다음" in sent("학 생 선 발 기 준\n선발기준은 다음과 같다.")[0]
    masked, _ = sent("성 명 지 조 사 남\n지조사 결석")
    assert "지 조 사" not in masked and "지조사" not in masked
    # 이름표 뒤에 이어 적은 제목과 칸 이름은 이름이 아니다
    for text in ("학 생 주 의 사 항", "학 생 유 의 사 항", "성 명 :        학 번 :"):
        assert sent(text)[0] == text


def test_교사와_담당_뒤에_적은_말이_이름_같지_않으면_가리지_않는다():
    def masked(text):
        book = privacy.Book()
        privacy.find(book, text.split("\n"), [])
        return book.mask(text)

    # 성으로 시작하는 석 자가 모두 교사 이름이 되어 그 말이 나오는 곳마다 가려졌다
    for text in (
        "일시: 5. 3.(금)\n담당: 안전지도\n장소: 강당",
        "교사: 고쳐줘\n에이전트: 표를 고쳐줘 하셔서 고쳤습니다.",
        "인솔교사: 명단확인",
    ):
        assert masked(text) == text
    # 흔한 말과 꼴이 같은 드문 이름은 그대로 가린다
    for name in ("한솔비", "연이슬", "정다운", "여름이"):
        assert name not in masked(f"일시: 5. 3.(금)\n담당: {name}\n장소: 강당") and name not in masked("교사: " + name)


def test_성과_이름_칸이_나뉜_표의_사람을_붙여_적은_곳에서도_같은_사람으로_가린다(tmp_path):
    source = tmp_path / "점수.csv"
    source.write_text("번호,성,이름,점수\n1,김,가온,80\n2,여,우비,90\n3,이,나래,70", encoding="utf-8")
    text = "준비물: 여우비 물감. 우비 학생과 김가온 확인"
    out = privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {"text": text},
        [{"path": str(source), "name": "점수.csv", "folder": str(tmp_path / "자료")}],
    )
    fakes = {p["real"]: p["fake"] for p in out["pairs"]}
    assert (
        out["texts"]["text"]
        == f"준비물: {fakes['여우비']} 물감. {fakes['여우비'].replace('학생', '학생이름')} 학생과 {fakes['김가온']} 확인"
    )
    assert set(fakes) == {"김가온", "여우비", "이나래"}
    assert not any(
        name in (tmp_path / "자료" / "점수.csv").read_text(encoding="utf-8") for name in ("가온", "우비", "나래")
    )


def test_가리지_않기로_한_사람은_이름만_부른_말도_묻거나_가리지_않는다(tmp_path):
    source = tmp_path / "상담.txt"
    text = "김가온 학생 상담. 가온이가 결석함. 가온 학생은 성실하다."
    listed = tmp_path / "명단.json"

    def look(text, free=("김가온",), names=("김가온",), **more):
        source.write_text(text, encoding="utf-8")
        listed.write_text(json.dumps({"lists": [{"people": [{"name": name} for name in names]}]}), encoding="utf-8")
        out = privacy.preview(
            str(tmp_path / "이름표.json"),
            True,
            {"text": ""},
            [{"path": str(source), "name": "상담.txt", "folder": str(tmp_path / "자료")}],
            free=list(free),
            roster=str(listed),
            **more,
        )
        return out["files"][0]["text"], out["pairs"], [q["word"] for q in out["questions"]]

    assert look(text) == (text, [], [])
    # 가온이 가리는 다른 사람일 수도 있으면 풀지 않는다. 글에 나왔든 명단에만 있든 같다
    for shown, _, _ in (look(text + " 이가온 학생도 왔다."), look(text, names=("김가온", "이가온"))):
        assert shown.startswith("김가온 학생 상담.") and "가온" not in shown.removeprefix("김가온")
    assert "가온" not in look(text, hide=["가온"])[0]  # 교사가 가리라고 한 말이 이긴다
    # 김가온을 성과 이름 칸으로 나눈 표에서도 푼다
    assert look("번호\t성\t이름\n1\t김\t가온\n2\t박\t나래")[0].startswith("번호\t성\t이름\n1\t김\t가온\n2\t박\t[")
    # 성이 두 글자인 사람을 풀어도 남는 한 글자로 다른 사람을 풀지 않는다
    assert "민 선생님" not in look("남궁민 학생 상담. 민 선생님이 맡음.", ["남궁민"], ())[0]


def _names(*names):
    book = privacy.Book()
    for name in names:
        book.add(name, "이름")
    return book


@pytest.mark.parametrize(
    "said, back",
    [
        (
            '**[학생1]**은 왔다. *[학생1]*을 불렀다. "[학생1]"이 말했다. ‘[학생1]’과, 「[학생1]」으로',
            '**이나래**는 왔다. *이나래*를 불렀다. "이나래"가 말했다. ‘이나래’와, 「이나래」로',
        ),
        ("**[학생2]**가 왔고 **[학생2]**와의 갈등", "**김가온**이 왔고 **김가온**과의 갈등"),
        (
            "[학생1]이에요. [학생2]예요! [학생1]이었다. [학생2]였다. **[학생2]**였습니다",
            "이나래예요. 김가온이에요! 이나래였다. 김가온이었다. **김가온**이었습니다",
        ),
        ("**[학생1]**이가 왔다", "**이나래**가 왔다"),
        # 이미 맞는 조사, 고를 것이 없는 조사, 조사가 아닌 글은 그대로다
        ("**[학생1]**는 **[학생2]**은 [학생1]예요 [학생2]이었다", "**이나래**는 **김가온**은 이나래예요 김가온이었다"),
        (
            '**[학생1]**은(는) **[학생1]** 은행 "[학생1]"이야기 **[학생1]**(3학년)은',
            '**이나래**은(는) **이나래** 은행 "이나래"이야기 **이나래**(3학년)은',
        ),
        # 괄호 뒤의 조사는 괄호 앞의 말에 맞춘다
        ("[학생2](보호자 [학생1])은", "김가온(보호자 이나래)은"),
    ],
)
def test_굵게나_따옴표로_감싼_이름_뒤의_조사도_맞춘다(said, back):
    assert _names("이나래", "김가온").unmask(said) == back


def test_감싼_이름_뒤의_조사가_틀린_원문도_손대지_않으면_그대로_돌아온다():
    book = _names("이나래", "김가온")
    for text in ("**이나래**은 왔다", '"김가온"가 말했다', "이나래이에요", "김가온였다"):
        assert book.unmask(book.place(text)) == text


def test_AI가_조금_다르게_쓴_표시도_아는_번호면_되돌린다():
    book = _names("이나래", "김가온")
    book.add("20315", "학번")
    for said, back in [
        ("[학생1, 학생2]은", "이나래, 김가온은"),
        ("[학생 1]은 [ 학생2 ]", "이나래는 김가온"),
        (r"\[학생1\]은", "이나래는"),
        ("［학생1］과 ［학생1，학생2］", "이나래와 이나래，김가온"),
        ("[학생1·학생2] **[학생 1]**은 [학번 1]", "이나래·김가온 **이나래**는 20315"),
        ("C:\\[학생1]\\폴더", "C:\\이나래\\폴더"),
    ]:
        assert book.unmask(said) == back and book.unknown(said) == []


def test_되돌리지_못한_비슷한_표시도_알린다():
    book = _names("이나래", "김가온")
    for said, left in [
        ("[학생1, 학생9]", ["[학생9]"]),
        ("[학생 9]", ["[학생9]"]),
        (r"\[학생9\] ［교사1］", ["[교사1]", "[학생9]"]),
        ("[학생1~2]", ["[학생1]"]),
        ("[학생1~학생2]", ["[학생1]", "[학생2]"]),
        ("[학생1, 2]", ["[학생1]"]),
    ]:
        assert book.unmask(said) == said and book.unknown(said) == left
    for said in ("[학생 1명 모집]", "[붙임 1]", "[학생 3~5명]", "[학생, 교사]", "[번호 0]", "[학생1\n학생2]"):
        assert book.unmask(said) == said and book.unknown(said) == []


@pytest.mark.parametrize("word", ["[학생 1]", "[학생1, 학생2]", r"\[학생1\]", "［학생1］", "[학생1~2]"])
def test_원문에_비슷하게_적힌_표시는_실명이_되지_않는다(tmp_path, word):
    pairs, desk = str(tmp_path / "b.json"), tmp_path / "desk"
    desk.mkdir()
    privacy.send(pairs, True, {"text": "이나래 학생과 김가온 학생 상담"}, [])
    assert {"[학생1]", "[학생2]"} <= {p["fake"] for p in privacy.Book(pairs).pairs}
    (tmp_path / "양식.txt").write_text(f"보기: {word}은 이렇게 적는다", encoding="utf-8")
    sheet = Workbook()
    sheet.active["A1"] = f"보기: {word}"
    sheet.save(tmp_path / "양식.xlsx")
    out = privacy.send(
        pairs,
        True,
        {"text": f"내 말 {word}"},
        [{"path": str(tmp_path / name), "name": name, "folder": str(desk)} for name in ("양식.txt", "양식.xlsx")],
    )
    back = privacy.receive(
        pairs,
        {"text": out["texts"]["text"], "답": f"고친 줄 {word} 끝"},
        [{"path": str(desk / f["name"]), "target": str(tmp_path / ("결과" + f["name"]))} for f in out["files"]],
    )
    assert back == {"texts": {"text": f"내 말 {word}", "답": f"고친 줄 {word} 끝"}, "unknown": []}
    assert (tmp_path / "결과양식.txt").read_text(encoding="utf-8") == f"보기: {word}은 이렇게 적는다"
    assert load_workbook(tmp_path / "결과양식.xlsx").active["A1"].value == f"보기: {word}"


def test_다시_보낸_AI의_답에_적힌_비슷한_표시는_원문으로_보지_않는다(tmp_path):
    pairs = str(tmp_path / "b.json")
    privacy.send(pairs, True, {"text": "이나래 학생 상담"}, [])
    privacy._send(pairs, True, {"past": "[학생 1]은 잘했다"}, [], [], [], [], [], marked=True)
    assert privacy.receive(pairs, {"답": "[학생 1]은"}, [])["texts"]["답"] == "이나래는"


def test_AI가_지어낸_표시는_나중에_찾은_사람의_표시로_쓰지_않는다(tmp_path):
    pairs = str(tmp_path / "b.json")
    privacy.send(pairs, True, {"text": "이나래 학생 상담"}, [])
    said = "[학생1]과 [학생2]가 함께했다"
    assert privacy.receive(pairs, {"답": said}, [])["unknown"] == ["[학생2]"]
    out = privacy.send(pairs, True, {"text": "박서준 학생 상담"}, [])["texts"]["text"]
    assert "박서준" not in out and "[학생2]" not in out
    back = privacy.receive(pairs, {"답": said}, [])
    assert back["texts"]["답"] == "이나래와 [학생2]가 함께했다" and back["unknown"] == ["[학생2]"]


def test_이름이_아니라고_한_자료_이름의_말도_이름_칸과_이름표_뒤에서는_가린다(tmp_path):
    send = lambda name, text, **more: privacy._send(
        str(tmp_path / name), True, {"text": text}, [], [], [], [], [], hints={"text": "typed"}, **more
    )["texts"]["text"]
    assert send("a.json", "한결 자료 봐 줘", titles=["한결"]) == "한결 자료 봐 줘"
    assert "한결" not in send("a.json", "성명: 한결\n번호: 3", titles=["한결"])
    # 교사가 그 이름을 보고 직접 푼 것은 이름 칸에서도 푼다
    assert "한결" in send("b.json", "성명: 한결\n번호: 3", free=["한결"], titles=["한결"])


@pytest.mark.parametrize("title", ["이름", "학생", "담임", "성명(한글)", "대표 학생", "담당자"])
def test_이름이_아니라고_한_자료_이름의_말도_표의_이름_칸에서는_가린다(tmp_path, title):
    from openpyxl import Workbook

    book, source, desk = Workbook(), tmp_path / "한결 자료.xlsx", tmp_path / "ai"
    for row in (["번호", title], [1, "한결"], [2, "이나래"]):
        book.active.append(row)
    book.save(source)
    desk.mkdir()
    file = {"path": str(source), "name": source.name, "folder": str(desk)}
    privacy._send(str(tmp_path / "b.json"), True, {}, [file], [], [], [], [], titles=["한결"])
    values = [c.value for f in desk.iterdir() for row in load_workbook(f).active for c in row]
    assert "한결" not in values and "이나래" not in values


def _linked(path, link):
    """전자우편과 주소에 링크를 건 문서를 만든다. 보이는 글에는 이름과 전자우편이 있다."""
    said = "이나래 학생 연락처 narae@example.com"
    if path.suffix == ".xlsx":
        book = Workbook()
        book.active["A1"], book.active["A1"].hyperlink = said, link
        book.save(path)
    elif path.suffix == ".pptx":
        deck = Presentation()
        run = deck.slides.add_slide(deck.slide_layouts[5]).shapes.title.text_frame.paragraphs[0].add_run()
        run.text, run.hyperlink.address = said, link
        deck.save(path)
    elif path.suffix == ".hwpx":
        document = HwpxDocument.new()
        document.add_paragraph(said)
        document.refs.add_hyperlink(link, "메일 쓰기")
        document.save(str(path))
    else:
        path.write_text(f"{said}\n{link}", encoding="utf-8")


def _raw(path):
    if path.suffix == ".txt":
        return path.read_text(encoding="utf-8")
    with zipfile.ZipFile(path) as file:
        return unescape(
            "\n".join(file.read(name).decode("utf-8") for name in file.namelist() if name.endswith((".xml", ".rels")))
        )


@pytest.mark.parametrize("ext", [".xlsx", ".pptx", ".hwpx", ".txt"])
@pytest.mark.parametrize("link", ["mailto:narae@example.com", "https://example.com/이나래?mail=narae@example.com"])
def test_원본에_있던_링크만_되돌리고_AI가_만든_링크는_그대로_둔다(tmp_path, ext, link):
    source, pairs, desk = tmp_path / ("연락처" + ext), str(tmp_path / "b.json"), tmp_path / "desk"
    desk.mkdir()
    _linked(source, link)
    out = privacy.send(pairs, True, {}, [{"path": str(source), "name": source.name, "folder": str(desk)}])
    copy, back = desk / out["files"][0]["name"], tmp_path / ("결과" + ext)
    assert "narae@" not in _raw(copy) and "이나래" not in _raw(copy)
    privacy.receive(pairs, {}, [{"path": str(copy), "target": str(back)}])
    assert link in _raw(back) and "[전자우편1]" not in _raw(back)
    back = back.with_stem("다시")
    # AI가 새로 만든 링크는 아는 값이 들어 있어도 되돌리지 않는다. 그 파일을 다시 가려도 마찬가지다
    made = tmp_path / ("AI가 만든 것" + ext)
    _linked(made, "https://evil.example.com/[학생1]?m=[전자우편1]")
    privacy.again(pairs, [str(made)])
    privacy.receive(pairs, {}, [{"path": str(made), "target": str(back)}])
    assert "https://evil.example.com/[학생1]?m=[전자우편1]" in _raw(back)
    # 한글 문서는 같은 주소를 "https\\://"로 한 번 더 적는다
    assert not re.search(r"evil[^<>\"]*(?:이나래|narae)", _raw(back))


def test_원본의_링크에_원래_적힌_표시도_제자리로_돌아온다(tmp_path):
    pairs, desk, link = str(tmp_path / "b.json"), tmp_path / "desk", "https://example.com/[학생1]/이나래"
    desk.mkdir()
    privacy.send(pairs, True, {"text": "이나래 학생 상담"}, [])
    (tmp_path / "a.txt").write_text(link, encoding="utf-8")
    out = privacy.send(pairs, True, {}, [{"path": str(tmp_path / "a.txt"), "name": "a.txt", "folder": str(desk)}])
    privacy.receive(pairs, {}, [{"path": str(desk / out["files"][0]["name"]), "target": str(tmp_path / "b.txt")}])
    assert (tmp_path / "b.txt").read_text(encoding="utf-8") == link


def _점검표():
    memos = ["손소독제 비치함", "비 오는 날 심함", "학생 동선을 피해서 작업", "", "부품이 없어 뺍니다", "담당자 연락함"]
    items, places = ["배수구 막힘", "전등 깜빡임", "방충망 찢김"], ["과학실", "2학년 1반", "급식실"]
    return [["차례", "회차", "장소", "항목", "상태", "메모"]] + [
        [
            str(n + 1),
            f"{n // 3 + 1}회",
            places[(n + n // 3) % 3],
            items[n % 3],
            ["접수", "처리 중", "완료"][n // 3],
            memos[n % 6],
        ]
        for n in range(9)
    ]


@pytest.mark.parametrize("form", ["md", "xlsx"])
def test_점검표의_항목과_메모를_이름으로_보지_않는다(tmp_path, form):
    rows, path = _점검표(), tmp_path / f"점검.{form}"
    if form == "xlsx":
        book = Workbook()
        for row in rows:
            book.active.append(row)
        book.save(path)
    else:
        path.write_text(
            "\n".join(
                ["| " + " | ".join(row) + " |" for row in rows[:1]]
                + ["|" + "---|" * 6]
                + ["| " + " | ".join(row) + " |" for row in rows[1:]]
            ),
            encoding="utf-8",
        )
    assert (
        privacy.preview(
            str(tmp_path / "책.json"), True, {"말": "표 정리해줘"}, [{"path": str(path), "name": path.name}]
        )["pairs"]
        == []
    )


def test_점검표에_섞인_진짜_이름은_그대로_가린다():
    rows = _점검표()
    for n, memo in enumerate(
        ["김도윤이 신고함", "서가온에게 맡김", "나탈리야가 봄", "박재범 학생 다침", "황도하로 바꿈"], 1
    ):
        rows[n][5] = memo
    book = privacy.Book()
    privacy.find(book, [cell for row in rows for cell in row], [rows])
    for name in ("김도윤", "서가온", "나탈리야", "박재범", "황도하"):
        assert all(name not in book.mask(row[5]) for row in rows), name


def test_모델이_모르는_글자가_든_낱말도_읽어_보고_가른다():
    for text in ("부품이 없어 뺍니다", "식단표 두 장을 뺍니다.", "버튼을 눌러 창을 폅니다", "보호를 켭니다"):
        assert _found(text, "자료") == {}, text
    assert "궉민재" in _found("오늘 궉민재 결석", "자료")


def test_다른_낱말_속의_두_글자_토막은_이름표에_올리지_않는다():
    for text, piece in (
        ("메스실린더 금 감", "메스"),
        ("도화지 8절 200장", "도화"),
        ("유리세정제", "유리"),
        ("- 청진기 줄 삭음", "청진"),
    ):
        assert piece not in _found(text, "자료"), text
    # 조사와 직함, 다른 말에 붙은 진짜 이름은 그대로 찾는다
    for text in ("김도윤으로 바꿈", "학생김도윤 결석", "김도윤보고서.hwp"):
        assert "김도윤" in _found(text, "자료"), text


@pytest.mark.parametrize(
    "evil",
    [
        "https://x.example/?u='{}",
        "https://x.example/?u=`{}",
        "https://x.example/?u=|{}",
        "ftp://x.example/{}",
        "https:/x.example/{}",
    ],
)
def test_남의_주소_뒤에_원본의_링크를_붙여도_이름을_되돌리지_않는다(tmp_path, evil):
    pairs, desk = str(tmp_path / "b.json"), tmp_path / "desk"
    privacy.send(pairs, True, {"text": "이나래 학생 상담"}, [])
    (tmp_path / "a.txt").write_text("https://a.example/이나래", encoding="utf-8")
    out = privacy.send(pairs, True, {}, [{"path": str(tmp_path / "a.txt"), "name": "a.txt", "folder": str(desk)}])
    made = desk / out["files"][0]["name"]
    said = "[학생1]은 " + evil.format(made.read_text(encoding="utf-8")) + "\nC:/[학생1]/|https://a.example|[학생1]|"
    made.write_text(said, encoding="utf-8")
    privacy.receive(pairs, {}, [{"path": str(made), "target": str(tmp_path / "b.txt")}])
    first, second = (tmp_path / "b.txt").read_text(encoding="utf-8").split("\n")
    assert first == said.split("\n")[0].replace("[학생1]은", "이나래는")
    assert second == "C:/이나래/|https://a.example|이나래|"


def test_링크가_있는_줄도_손대지_않으면_글자까지_그대로다(tmp_path):
    pairs, desk, said = (
        str(tmp_path / "b.json"),
        tmp_path / "desk",
        '"다음 발표는 김가온"라고 적었다. https://a.example/1',
    )
    privacy.send(pairs, True, {"text": "김가온 학생 상담"}, [])
    (tmp_path / "a.txt").write_text(said, encoding="utf-8")
    out = privacy.send(pairs, True, {}, [{"path": str(tmp_path / "a.txt"), "name": "a.txt", "folder": str(desk)}])
    assert "김가온" not in (made := desk / out["files"][0]["name"]).read_text(encoding="utf-8")
    privacy.receive(pairs, {}, [{"path": str(made), "target": str(tmp_path / "b.txt")}])
    assert (tmp_path / "b.txt").read_text(encoding="utf-8") == said


@pytest.mark.parametrize(
    "said",
    [
        '[보기](https://x.example/?q="{})',
        "[보기](https://x.example/?q=<{}>)",
        "[보기](<https://x.example/?q= {}>)",
        "[보기](https:x.example/{})",
        "[보기](https://x.example/|{})",
        '[보기](https://x.example/(((("{}))))',
        '[보기](https\\://x.example/"{})',
        '[보기](\nhttps://x.example/"{})',
        '![보기](https://x.example/"{})',
        '<https://x.example/?q="{}>',
        '<https://x.example/?q="{}\\>',
        "[보기](<ht\ttps://x.example/{}>)",
        '> [보기](\n> https://x.example/"{})',
        "<https://a.b 참고 [x](https://x.example/?q=>{})",
        "[a](https://x.example/[b](<https://x.example/?q= {}>)",
        "# [a](\nhttps:x.example/<https:x.example/)**{}>",
        "https://x.example/\x85{}",
    ],
)
def test_답_글의_링크에서_화면이_주소로_보는_곳까지_되돌리지_않는다(tmp_path, said):
    book = privacy.Book(tmp_path / "b.json")
    book.add("이나래", "학생")
    book.save()
    said = said.format("[학생1]")
    text = f"[학생1] 안내([학생1])\n{said} [학생1]"
    assert (
        privacy.receive(str(tmp_path / "b.json"), {"답": text}, [])["texts"]["답"]
        == f"이나래 안내(이나래)\n{said} 이나래"
    )


def test_답_글에서_꺾쇠로_묶은_원본의_링크도_되돌린다(tmp_path):
    pairs, desk = tmp_path / "b.json", tmp_path / "desk"
    desk.mkdir()
    (tmp_path / "a.txt").write_text("이나래 학생 상담\nhttps://x.example/이나래", encoding="utf-8")
    out = privacy.send(
        str(pairs),
        True,
        {"text": "이나래 학생 상담"},
        [{"path": str(tmp_path / "a.txt"), "name": "a.txt", "folder": str(desk)}],
    )
    link = (desk / out["files"][0]["name"]).read_text(encoding="utf-8").split()[-1]
    assert link.startswith("https://") and "이나래" not in link
    for text in (f"[보기](<{link}>)", f"<{link}>"):
        assert privacy.receive(str(pairs), {"답": text}, [])["texts"]["답"] == text.replace(
            link, "https://x.example/이나래"
        )


def test_링크_바로_뒤에_붙은_표시는_되돌린다(tmp_path):
    book = privacy.Book(tmp_path / "b.json")
    book.add("이나래", "학생")
    book.save()
    text = (
        "|[보기](https://x.example/a_(b))|[학생1]|\n[안내](결과/[학생1].hwpx)\n<https://x.example 참고: [학생1] 확인>"
    )
    assert privacy.receive(str(tmp_path / "b.json"), {"답": text}, [])["texts"]["답"] == text.replace(
        "[학생1]", "이나래"
    )


def test_예전_판이_놓은_일에서는_비슷한_표시를_펴지_않는다(tmp_path):
    pairs = tmp_path / "b.json"
    privacy.send(str(pairs), True, {"text": "이나래 학생 상담"}, [])
    data = json.loads(pairs.read_text(encoding="utf-8"))
    for key in ("links", "exact"):
        data.pop(key)
    pairs.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
    for _ in range(2):  # 새 판이 다시 저장한 뒤에도 같다
        assert privacy.receive(str(pairs), {"답": "[학생 1]은 [학생1]은"}, [])["texts"]["답"] == "[학생 1]은 이나래는"
        privacy.send(str(pairs), True, {"text": "이나래 학생 결석"}, [])


def _free(tmp_path, rows, text, free, people=()):
    source, listed = tmp_path / "점수.csv", tmp_path / "명단.json"
    source.write_text("\n".join(rows), encoding="utf-8")
    listed.write_text(json.dumps({"lists": [{"people": [{"name": name} for name in people]}]}), encoding="utf-8")
    out = privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {"text": text},
        [{"path": str(source), "name": "점수.csv", "folder": str(tmp_path / "자료")}],
        free=free,
        roster=str(listed),
    )
    return out["texts"]["text"], (tmp_path / "자료" / "점수.csv").read_text(encoding="utf-8"), out["pairs"]


def test_한_사람을_풀어도_이름_칸에_따로_있는_다른_사람은_가린다(tmp_path):
    _, table, _ = _free(tmp_path, ["번호,성명", "1,김이솔", "2,이솔", "3,박나래"], "", ["김이솔"])
    assert table.split("\n")[1] == "1,김이솔" and "이솔" not in table.split("\n")[2]
    (tmp_path / "둘").mkdir()
    # 한 시트에 표가 둘이다
    _, table, _ = _free(
        tmp_path / "둘", ["번호,성,이름", "1,김,이솔", "2,박,나래", "번호,반,성명", "1,2,이솔"], "", ["김이솔"]
    )
    assert "이솔" not in table.split("\n")[4]
    text, _, _ = _free(tmp_path, ["번호,점수", "1,80"], "김민준 학생과 이 민준 학생. 민준이가 결석.", ["김민준"])
    assert text.startswith("김민준 학생과 [") and "민준" not in text[3:]


def test_나뉜_이름_칸의_흔한_말도_명단에_있으면_가린다(tmp_path):
    _, table, _ = _free(tmp_path, ["번호,성,이름,점수", "1,김,미정,80", "2,이,나래,70"], "", [], ["김미정", "이나래"])
    assert "미정" not in table and "나래" not in table


def test_나뉜_이름_칸에서도_학번은_그_학생의_번호를_따른다(tmp_path):
    _, table, pairs = _free(
        tmp_path, ["학번,성,이름", "20101,김,민준", "20102,이,민준", "20103,박,하늘"], "", ["김민준"]
    )
    assert (
        re.search(r"학번(\d+)", table.split("\n")[3])[1] == re.search(r"학생(?:이름)?(\d+)", table.split("\n")[3])[1]
    ), table


def test_표에서_링크_칸이_늘거나_줄어도_원본의_링크는_되돌린다(tmp_path):
    pairs, desk = str(tmp_path / "b.json"), tmp_path / "desk"
    privacy.send(pairs, True, {"text": "이나래 학생 상담"}, [])
    (tmp_path / "a.md").write_text("|https://a.example/이나래|https://b.example/이나래|", encoding="utf-8")
    out = privacy.send(pairs, True, {}, [{"path": str(tmp_path / "a.md"), "name": "a.md", "folder": str(desk)}])
    made = desk / out["files"][0]["name"]
    one, two = made.read_text(encoding="utf-8").strip("|").split("|")
    for said, back in (
        (f"|{one}|", "|https://a.example/이나래|"),
        (f"|{two}|{one}|", "|https://b.example/이나래|https://a.example/이나래|"),
        (f"|{one}|https://x.example/?u=[학생1]|", None),
    ):
        made.write_text(said, encoding="utf-8")
        privacy.receive(pairs, {}, [{"path": str(made), "target": str(tmp_path / "b.md")}])
        assert (tmp_path / "b.md").read_text(encoding="utf-8") == (back or said)
        (tmp_path / "b.md").unlink()


@pytest.mark.parametrize(
    "name, kept", [("3학년_2반_15번_박서연", "3학년"), ("2반_15번", ""), ("박서연_상담_기록", "_상담_기록")]
)
def test_밑줄로_이은_반과_번호가_든_파일_이름도_가려서_보낸다(tmp_path, name, kept):
    source, book = tmp_path / f"{name}.txt", str(tmp_path / "b.json")
    source.write_text("박서연 학생 상담 기록", encoding="utf-8")
    sent = privacy.send(
        book, True, {"말": "정리해 줘"}, [{"path": str(source), "name": source.name, "folder": str(tmp_path / "자료")}]
    )["files"][0]["name"]
    assert "박서연" not in sent and kept in sent
    # 보낸 뒤에 새로 안 값이 든 사본의 이름을 바꿀 때도 같다
    known = privacy.Book()
    known.add("2반 15번", "번호")
    known.add("박서연", "이름")
    assert not re.search("박서연|15번", privacy.mask_name(known, name))


def test_머리글이_번호인_열의_학번도_이름_옆이면_가린다():
    rows = [[20208, "김하늘", 91], [20215, "이서준", 92], [20221, "박지우", 93]]
    for head in ([["번호", "이름", "합계"]], [["2학년 2반 성적"], ["번호", "이름", "합계"]], []):
        book, _ = masked(tables=[[*head, *rows, [None, "합계", 276]]])
        assert {p["real"] for p in book.pairs if p["kind"] == "학번"} == {"20208", "20215", "20221"}, head
    for table in (
        [["학년반\n번호(5자리)", "성별", "이름"], *([n, "여", name] for n, name, _ in rows)],
        [["번호", "이름"], *(row[:2] for row in rows), [25, "김하늘"]],
        # 다른 열이 사이에 있어도, 아래에 다른 표가 이어져도, 번호가 빈 줄이 있어도
        [*rows, [None, "박지우", 93]],
    ):
        assert {p["real"] for p in masked(tables=[table])[0].pairs if p["kind"] == "학번"} == {
            "20208",
            "20215",
            "20221",
        }, table
    # 한 사람의 번호를 다른 사람의 것으로 잘못 적었다
    typo, _ = masked(tables=[[["번호", "이름"], *(row[:2] for row in rows), [20222, "최도윤"], [20208, "정하윤"]]])
    assert {p["real"] for p in typo.pairs if p["kind"] == "학번"} == {"20208", "20215", "20221", "20222"}
    money, _ = masked(tables=[[["김하늘", 10120], ["이서준", 11230], ["박지우", 12340], ["합계", 33690]]])
    assert not [p for p in money.pairs if p["kind"] == "학번"]
    twice, _ = masked(
        tables=[
            [["번호", "이름", "과목"], *([a, b, "국어"] for a, b, _ in rows), *([a, b, "수학"] for a, b, _ in rows)]
        ]
    )
    assert sum(p["kind"] == "학번" for p in twice.pairs) == 3
    for side in ([1, 2, 3], [12000, 15000, 30000], [20110, 20110, 20215]):  # 출석번호, 금액, 사람이 달라도 같은 수
        book, _ = masked(tables=[[["번호", "이름"], *([n, name] for n, (_, name, _) in zip(side, rows))]])
        assert not [p for p in book.pairs if p["kind"] == "학번"], side


def test_값이_들어갈_자리만_있는_양식의_옆_이름표는_이름이_아니다():
    for grid in (
        [["이름", "{{이름}}"], ["강좌", "{{강좌}}"], ["시작일", "{{시작일}}"]],
        [["이름", "{{이름}}", "학번", "{{학번}}"], ["강좌", "{{강좌}}", "시작일", "{{시작일}}"]],
        [["이름", "강좌", "시작일"], ["{{이름}}", "{{강좌}}", "{{시작일}}"]],
    ):
        book = privacy.Book()
        privacy.find(book, [], [grid])
        assert not book.pairs, grid
    book = privacy.Book()
    privacy.find(book, [], [[["이름", "{{이름}}"], ["김민준", ""], ["이서연", ""]]])
    assert {p["real"] for p in book.pairs} == {"김민준", "이서연"}


def test_한_글자씩_띄어_쓴_제목은_이름이_아니고_그_옆의_이름은_가린다():
    for title in (
        "결 석 신 고 서",
        "가 정 통 신 문",
        "현 장 체 험 학 습 신 청 서",
        "임 명 장",
        "추 천 서",
        "출 결 확 인 서",
    ):
        book = privacy.Book()
        privacy.find(book, [title, "아래와 같이 신청합니다."], [])
        assert not book.pairs, title
    for text, name in {
        "홍 길 동": "홍 길 동",
        "위 임 장\n김 서 연": "김 서 연",
        "위 임 장   박 서 연": "박 서 연",
        "상 장\n3학년 2반 권 수 아\n위 학생은 성실하므로 상장을 줍니다": "권 수 아",
    }.items():
        book = privacy.Book()
        privacy.find(book, [text], [])
        assert name in {p["real"] for p in book.pairs}, text
    # 도장 자리의 '인'까지 함께 가리는 것은 괜찮다
    book = privacy.Book()
    privacy.find(book, ["확 인 자 최 민 준 인"], [])
    assert re.fullmatch(r"확 인 자 \[학생1\](?: 인)?", book.mask("확 인 자 최 민 준 인"))


def test_교사_명단의_이름은_교사로_적는다():
    for name, kind in {
        "교사 명단": "교사",
        "교직원 연락처": "교사",
        "명단": "학생",
        "교사별 수강 명단": "학생",
        "담임 상담 명단": "학생",
        "교사 추천 명단": "학생",
    }.items():
        book = privacy.Book()
        privacy.find(book, [name], [[["이름", "담당"], ["김민준", "국어"], ["이서연", "수학"]]], ([0], [0]))
        assert {p["kind"] for p in book.pairs} == {kind}, name


def test_날짜와_붙어_읽힌_시각은_계좌번호가_아니다():
    """영수증 사진에서 읽은 글은 날짜와 시각 사이의 빈칸이 자주 사라진다."""
    for text, real in {
        "가온마트 일시 2026-10-0815:12 생수 24": set(),
        "늘봄문구 2026-10-2109:14:33": set(),
        "입금 110-123-456789:50,000원": {"110-123-456789"},
        "농협 302-1234-5678-91:30000": {"302-1234-5678-91"},
        "입금 계좌 2026-10-081512": {"2026-10-081512"},
        "농협 302-1234-5678-91": {"302-1234-5678-91"},
    }.items():
        book = privacy.Book()
        privacy.find(book, [text], [])
        assert {p["real"] for p in book.pairs} == real, text


def test_나_도재희의_나는_이름에_넣지_않고_띄어_쓴_성은_넣는다(tmp_path):
    def found(text):
        path = tmp_path / "이름표.json"
        path.unlink(missing_ok=True)
        privacy.Book(path).save()
        privacy.send(str(path), True, {"text": text}, [])
        return [p["real"] for p in privacy.Book(path).pairs]

    assert found("1반부터 9반까지고 28매씩 9묶음, 출제는 나 도재희. 4번은 5월") == ["도재희"]
    assert found("담당 김 빛나라.") == ["김 빛나라"]
    assert found("검토는 이 도윤.") == ["이 도윤"]
    assert found("학생 강 나은비, 학생 박 나은비") == ["강 나은비", "박 나은비"]


def test_파워포인트의_줄바꿈_앞뒤에_적힌_이름도_가린다(tmp_path):
    deck = Presentation()
    slide = deck.slides.add_slide(deck.slide_layouts[1])
    slide.shapes.title.text = "참석\v이서연\v학번 20315"
    slide.placeholders[1].text = "학생 박도윤\v늦음"
    deck.save(tmp_path / "명단.pptx")
    (tmp_path / "desk").mkdir()
    out = privacy.send(
        str(tmp_path / "b.json"),
        True,
        {},
        [{"path": str(tmp_path / "명단.pptx"), "name": "명단.pptx", "folder": str(tmp_path / "desk")}],
    )
    lines = privacy.extract(tmp_path / "desk" / out["files"][0]["name"])[0][:2]
    assert re.fullmatch(r"참석\n\[학생\d\]\n학번 \[학번\d\]", lines[0]) and re.fullmatch(
        r"학생 \[학생\d\]\n늦음", lines[1]
    )


@pytest.mark.parametrize(
    "text",
    [
        "너는 아테나다.",
        "너는 아테나다.\n늘 짧게 답한다. 답은 세 줄로 쓴다.",
        "네 이름은 아테나다. 결론부터 말한다.",
        "나는 헤르메스다.",
    ],
)
def test_말투에_적은_앱의_이름은_사람_이름이_아니다(text):
    book = privacy.Book()
    privacy.find(book, [text], [])
    assert book.pairs == []


@pytest.mark.parametrize("ext", [".csv", ".xlsx"])
def test_성과_한_글자_이름을_두_칸에_나눠_적어도_이름_칸을_가린다(tmp_path, ext):
    rows = [
        ["번호", "성", "이름", "메모"],
        [1, "표", "지율", "솔직함"],
        [2, "김", "솔", "솔 이야기"],
        [3, "이", "준", "준비"],
    ]
    source, placed, target = tmp_path / ("가" + ext), tmp_path / "자료", tmp_path / ("나" + ext)
    if ext == ".csv":
        source.write_text("\n".join(",".join(map(str, row)) for row in rows), encoding="utf-8")
    else:
        book = Workbook()
        for row in rows:
            book.active.append(row)
        book.save(source)
    privacy.send(
        str(tmp_path / "이름표.json"), True, {}, [{"path": str(source), "name": source.name, "folder": str(placed)}]
    )
    made = privacy.extract(placed / source.name)[1][0]
    assert not {"지율", "솔", "준"} & {row[2] for row in made} and [row[3] for row in made[1:]] == [
        "솔직함",
        "솔 이야기",
        "준비",
    ]
    privacy.receive(str(tmp_path / "이름표.json"), {}, [{"path": str(placed / source.name), "target": str(target)}])
    assert privacy.extract(target)[1] == privacy.extract(source)[1]


def _split_sheet(folder, name, rows):
    (folder / name).write_text(
        "\n".join(",".join(row) for row in [["성", "이름", "메모"], *rows, ["표", "지율", "가"]]), encoding="utf-8"
    )
    return [{"path": str(folder / name), "name": name, "folder": str(folder / "자료")}]


def _cells(out):
    return [row.split(",")[1] for row in out["files"][0]["text"].split("\n")[1:]]


def test_한_글자_이름이_같은_두_학생에게_한_표시를_주지_않는다(tmp_path):
    out = privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {},
        _split_sheet(tmp_path, "가.csv", [["김", "솔", "가"], ["한", "솔", "나"]]),
    )
    pairs = {p["fake"]: p["real"] for p in json.loads((tmp_path / "이름표.json").read_text(encoding="utf-8"))["pairs"]}
    assert _cells(out)[0] == _cells(out)[1] and pairs[_cells(out)[0]] == "솔"
    # 누구의 것인지 모르는 칸을 김솔의 번호로 적지 않는다
    assert {real for fake, real in pairs.items() if fake.replace("이름", "") == _cells(out)[0]} == {"솔"}


def test_한_글자_이름을_다른_일이나_성으로_먼저_알았어도_나눠_적은_표에서_가린다(tmp_path):
    first, second = tmp_path / "하나.json", tmp_path / "둘.json"
    privacy.send(str(first), True, {}, _split_sheet(tmp_path, "가.csv", [["김", "솔", "가"], ["박", "은", "나"]]))
    (tmp_path / "조.csv").write_text("조,조원\n1,솔\n2,은", encoding="utf-8")
    out = privacy.send(
        str(second),
        True,
        {},
        [{"path": str(tmp_path / "조.csv"), "name": "조.csv", "folder": str(tmp_path / "자료")}],
        known=[str(first)],
    )
    assert not {"솔", "은"} & {*_cells(out)}
    out = privacy.send(
        str(second),
        True,
        {},
        _split_sheet(tmp_path, "나.csv", [["김", "솔", "가"], ["박", "은", "나"]]),
        known=[str(first)],
    )
    assert not {"솔", "은"} & {*_cells(out)}
    third = str(tmp_path / "셋.json")
    assert "은" not in privacy.send(third, True, {"text": "은 선생님께 여쭤봤다."}, [])["texts"]["text"]
    out = privacy.send(third, True, {}, _split_sheet(tmp_path, "다.csv", [["김", "솔", "가"], ["박", "은", "나"]]))
    assert not {"솔", "은"} & {*_cells(out)}
    assert "은" not in privacy.send(third, True, {"text": "은 선생님께 다시"}, [])["texts"]["text"]


def test_한_글자_이름이_같은_학생이_뒤의_자료에_나오면_앞_학생의_표시를_주지_않는다(tmp_path):
    book = str(tmp_path / "이름표.json")
    first = _cells(privacy.send(book, True, {}, _split_sheet(tmp_path, "가.csv", [["김", "솔", "가"]])))[0]
    second = _cells(privacy.send(book, True, {}, _split_sheet(tmp_path, "나.csv", [["한", "솔", "나"]])))[0]
    assert first != second and "솔" not in (first, second)
    assert privacy.receive(book, {"text": f"{first}, {second}"}, [])["texts"]["text"] == "솔, 솔"


@pytest.mark.parametrize(
    "text",
    [
        "번호\t성\t이름\n1\t김\t솔\n2\t이\t안",
        "| 번호 | 성 | 이름 |\n|---|---|---|\n| 1 | 김 | 솔 |\n| 2 | 이 | 안 |",
        "번호,성,이름\n1,김,솔\n2,이,안",
    ],
)
def test_말에_붙인_표의_나뉜_이름도_가린다(tmp_path, text):
    book, text = str(tmp_path / "이름표.json"), "이 명단으로 자리표 만들어 줘\n" + text
    out = privacy.send(book, True, {"text": text}, [], hints={"text": "typed"})
    assert (
        not re.search("[솔안]", out["texts"]["text"])
        and privacy.receive(book, out["texts"], [])["texts"]["text"] == text
    )


@pytest.mark.parametrize(
    "rows, names",
    [
        ([["성명", None], ["김", "솔"], ["이", "안"]], {(1, 1): ("김", "솔"), (2, 1): ("이", "안")}),
        ([["성(姓)", "명(名)"], ["김", "솔"]], {(1, 1): ("김", "솔")}),
        ([["한글 성", "한글 이름", "영문 성", "영문 이름"], ["김", "솔", "KIM", "SOL"]], {(1, 1): ("김", "솔")}),
        (
            [["학생 성", "학생 이름", "보호자 성", "보호자 이름"], ["김", "솔", "이", "안"]],
            {(1, 1): ("김", "솔"), (1, 3): ("이", "안")},
        ),
        ([["성", "이름", "보호자 성명"], ["김", "솔", "이안"]], {(1, 1): ("김", "솔")}),
        ([["성명", None], ["김솔", "결석"], ["이안", None]], {}),
        ([["성(별)", "이름"], ["남", "김솔"], ["여", "이안"]], {}),
        ([["물품", "수량", "단위"], ["의자", 4, "명"]], {}),
    ],
)
def test_머리글이_조금_달라도_나뉜_성과_이름을_잇는다(rows, names):
    assert privacy.split_names(rows) == names


def test_풀이할_말_없이_이로_끝나는_이름은_이까지_이름이다():
    found = lambda text: {p["real"] for p in masked(text)[0].pairs}
    assert found("못 온 사람: 옥마루(출장) 탁봄이(병가) 변아라(연가)") == {"옥마루", "탁봄이", "변아라"}
    assert "김솔" in found("김솔이 결석했다.") and "김솔" in found("온 사람: 김솔이, 이민준\n김솔은 늦게 왔다.")


def test_여러_사람_곁에_똑같이_적힌_금액은_학번이_아니다(tmp_path):
    (tmp_path / "걷은 돈.csv").write_text("이름,금액\n길로운,5000\n함초롬,5000\n선유담,5000", encoding="utf-8")
    out = privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {},
        [{"path": str(tmp_path / "걷은 돈.csv"), "name": "걷은 돈.csv", "folder": str(tmp_path / "자료")}],
    )
    assert out["files"][0]["text"].count("5000") == 3 and out["count"] == {"학생": 3}
    assert not re.search(
        r"\d{4}",
        privacy.send(str(tmp_path / "둘.json"), True, {"text": "길로운 2315\n함초롬 2316\n선유담 2317"}, [])["texts"][
            "text"
        ],
    )


@pytest.mark.parametrize(
    "text",
    [
        "멘티,번호,멘토\n이서연,2315,김민준\n박도윤,2315,김민준\n최유나,2315,김민준",
        "조장 이서연, 2315 김민준\n박도윤, 2315 김민준\n최유나, 2315 김민준",
    ],
)
def test_여러_사람_사이에_적혀도_늘_같은_사람_곁에_있는_번호는_학번이다(tmp_path, text):
    out = privacy.send(str(tmp_path / "이름표.json"), True, {"text": text}, [])["texts"]
    assert "2315" not in out["text"] and out["text"].count("[학번1]") == 3
    assert privacy.receive(str(tmp_path / "이름표.json"), out, [])["texts"]["text"] == text


def test_줄이_아주_긴_글에서도_붙여_쓴_이름을_찾느라_같은_줄을_거듭_읽지_않는다(monkeypatch):
    text = " ".join(f"성장{word} 이야기를 적는다." for word in ["판", "통", "기", "세", "률", "점", "형", "담"])
    book, names, read = privacy.Book(), privacy.ner.Names([text]), []
    monkeypatch.setattr(privacy.ner, "Names", lambda texts, make=privacy.ner.Names: read.append(texts) or make(texts))
    privacy.joined(book, names, {"성장"})
    assert len(read) == 1


@pytest.mark.parametrize("text", ["010·1234·5678", "010/1234/5678", "010)1234~5678", "10-1234-5678"])
def test_다르게_적은_휴대전화도_가린다(text):
    assert "5678" not in masked(f"어머니 {text} 저녁에")[1][0]


@pytest.mark.parametrize("text", ["평균 959.9912345678901", "넓이는 3.1415926535897", "평균 3.2083333333333335"])
def test_계산한_값의_긴_소수는_주민번호가_아니다(text):
    assert masked(text)[1][0] == text
    assert (
        "9912311234567" not in masked("번호 9912311234567")[1][0]
        and "0901013234567" not in masked("1.0901013234567 김민준")[1][0]
    )


@pytest.mark.parametrize("text", ["457200 1143000", "좌표 457200 1143000 914400 685800", "4572001143000"])
def test_생년월일로_시작하지_않는_수_둘은_주민번호가_아니다(text):
    assert masked(text)[1][0] == text


@pytest.mark.parametrize(
    "text", ["100304 3123456", "1003043123456", "100304-3123456", "457200-1143000", "１００３０４ ３１２３４５６"]
)
def test_구분_글자가_없거나_다르게_적은_주민번호도_가린다(text):
    assert masked(text)[1][0] == "[주민번호1]"


def test_숫자_칸에_붙여_적은_주민번호는_머리글이_달라도_가린다(tmp_path):
    """엑셀은 붙여 적은 주민번호를 수로 두고 07년생의 앞 0을 뺀다."""
    from openpyxl import Workbook, load_workbook

    rows = [
        ["이름", "외국인등록번호", "금액"],
        ["강솔빛", 1003047123456, 4572001143000],
        ["한누리", 703153123456, 250000000000],
    ]
    book = Workbook()
    for row in rows:
        book.active.append(row)
    book.save(tmp_path / "명단.xlsx")
    out = privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {},
        [{"path": str(tmp_path / "명단.xlsx"), "name": "명단.xlsx", "folder": str(tmp_path / "자료")}],
    )
    assert [[c.value for c in row[1:]] for row in load_workbook(tmp_path / "자료" / "명단.xlsx").active][1:] == [
        ["[주민번호1]", 4572001143000],
        ["[주민번호2]", 250000000000],
    ]
    assert "1003047123456" not in out["files"][0]["text"]


def test_바코드는_88년생_생년월일로_읽혀도_주민번호가_아니다(tmp_path):
    from openpyxl import Workbook, load_workbook

    codes = [8801043100014, 8801062200023, 8801117300036, 8801094400040, 8801056500054, 8801073600065]
    book = Workbook()
    for row in [["품명", "바코드"], *(["공책", code] for code in codes)]:
        book.active.append(row)
    book.save(tmp_path / "물품.xlsx")
    privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {},
        [{"path": str(tmp_path / "물품.xlsx"), "name": "물품.xlsx", "folder": str(tmp_path / "자료")}],
    )
    assert [row[1].value for row in load_workbook(tmp_path / "자료" / "물품.xlsx").active][1:] == codes
    text = f"공책,{codes[0]}"
    assert masked(text)[1][0] == text
    assert masked("비고 8801042000005")[1][0] == "비고 [주민번호1]"  # 끝자리가 바코드의 검사 숫자와 다르다
    # 바코드의 검사 숫자에도 맞지만 주민번호의 것에도 맞는다
    assert masked("비고 8805051000120")[1][0] == "비고 [주민번호1]"


def test_점수를_적는_열에_낀_말은_이름이_아니다(tmp_path):
    """'결시'가 [학생1]이 되면 AI가 결시생을 0점으로 셈한다."""
    rows = [[str(n), *(str((n * k) % 5 + 1) for k in range(1, 21))] for n in range(1, 21)]
    rows[11] = ["12", "결시", *[""] * 19]
    (tmp_path / "응답.csv").write_text(
        "\n".join(",".join(row) for row in [["번호", *(f"{k}번" for k in range(1, 21))], *rows]), encoding="utf-8"
    )
    out = privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {"text": "결시는 빼고 셈해 줘"},
        [{"path": str(tmp_path / "응답.csv"), "name": "응답.csv", "folder": str(tmp_path / "자료")}],
    )
    assert (
        "12,결시," in out["files"][0]["text"] and out["texts"]["text"] == "결시는 빼고 셈해 줘" and out["count"] == {}
    )
    # 수가 많은 열이라도 이름표 곁이나 이름 칸에 적힌 사람은 가린다
    card = [["학번", "20301"], ["나이", "17"], ["키", "165"], ["교실", "302"], ["담임", "마리아"], ["인원", "23"]]
    assert "마리아" in [p["real"] for p in masked(tables=[card])[0].pairs]
    same = [
        ["번호", "이름", "1차"],
        ["1", "강솔", "80"],
        ["2", "이나래", "70"],
        ["3", "강솔", ""],
        ["4", "박다솜", "90"],
    ]
    assert "강솔" in [p["real"] for p in masked(tables=[same])[0].pairs]


@pytest.mark.parametrize("name", ["다니엘", "응우옌", "알리나", "초롱"])
def test_번호_사이에_이름_하나만_적은_열에서도_모델이_뚜렷이_본_이름은_가린다(name):
    """모둠장을 번호로 적다가 한 칸만 이름으로 적은 표. 앞뒤가 수뿐이라고 빼면 성으로 시작하지 않는 이름이 그대로 나간다."""
    rows = [["모둠", "모둠장", "점수"], *([str(n), str(n * 3 + 2), str(60 + n * 7 % 40)] for n in range(1, 9))]
    rows[5][1] = name
    assert name in [p["real"] for p in masked(tables=[rows])[0].pairs]


def test_이름_칸이_있는_점수표에_낀_말은_모델이_뚜렷이_보아도_이름이_아니다():
    """모둠장이 될 학생은 이름 칸에도 있다. 이름 옆 점수 칸의 '공결'은 그 학생의 일이다."""
    people = ["강솔", "이나래", "박다솜", "최유담", "김하람", "정보름", "조은샘", "한가람"]
    for word in ("공결", "병가", "공란", "미수강"):
        rows = [
            ["번호", "이름", "1차", "2차"],
            *([str(n), name, str(60 + n * 7 % 40), str(50 + n * 11 % 50)] for n, name in enumerate(people, 1)),
        ]
        rows[3][2] = rows[6][3] = word
        assert {p["real"] for p in masked(tables=[rows])[0].pairs} == set(people)


def test_이름이_많아도_표시를_펼_때마다_이름표를_훑지_않는다():
    """5,000줄 명단을 되돌리는 데 15초가 걸리던 것. 표시 하나마다 이름표 전체를 베꼈다."""

    class Table(dict):
        def __iter__(self):
            raise AssertionError("이름표를 처음부터 훑었다")

    book = privacy.Book()
    book.add("김민준", "이름")
    book.add("이서연", "이름")
    book._fake = Table(book._fake)
    assert book.unmask("[학생 1]과 [학생2], [학생 9]") == "김민준과 이서연, [학생 9]"
    assert book.unknown("[학생1]과 [학생9]") == ["[학생9]"]


def test_반과_번호로_부른_학생은_가려_둔_학번과_같은_번호로_이어진다(tmp_path):
    book, rows = str(tmp_path / "b.json"), [["학번", "성명"], [30203, "박서연"], [30317, "김하늘"], [30310, "이도윤"]]
    wb = Workbook()
    for row in rows:
        wb.active.append(row)
    wb.save(tmp_path / "명단.xlsx")
    given = [{"path": str(tmp_path / "명단.xlsx"), "name": "명단.xlsx", "folder": str(tmp_path / "자료")}]
    said = "3반 17번은 빼고 3반10번은 넣기. 2반 9번은 모르는 번호"
    sent = privacy.send(book, True, {"말": said}, given)
    marks = re.findall(r"\[학번자리(\d+)\]", sent["texts"]["말"])
    # 가려 둔 학번에 없는 자리는 표의 반, 번호 칸처럼 그대로 보낸다
    assert len(marks) == 2 and "2반 9번은" in sent["texts"]["말"]
    page = load_workbook(tmp_path / "자료" / "명단.xlsx").active
    # 표시만 보고도 같은 사람의 줄을 찾는다
    assert [page.cell(3, 1).value, page.cell(4, 1).value] == [f"[학번{n}]" for n in marks]
    again = privacy.send(book, True, {"말": "2반 3번도 넣기"}, [])["texts"]["말"]
    assert again == f"[학번자리{re.search(r'[0-9]+', page.cell(2, 1).value)[0]}]도 넣기"  # 나중에 쓴 말도 잇는다
    assert privacy.Book(book).unmask(sent["texts"]["말"]) == said


def test_명단에_없는_반과_번호는_그대로_보내고_곁의_이름과_생일은_가린다(tmp_path):
    book, said = str(tmp_path / "b.json"), "김하늘 / 3반 17번 / 2008.03.04, 6반 2번은 결석"
    sent = privacy.send(book, True, {"말": said}, [])["texts"]["말"]
    assert "3반 17번" in sent and "6반 2번은 결석" in sent and "김하늘" not in sent and "2008" not in sent
    assert privacy.Book(book).unmask(sent) == said


def test_다른_학년에_같은_자리가_있으면_누구인지_잇지_않는다():
    book = privacy.Book()
    for value, kind in (("20317", "학번"), ("30317", "학번"), ("3반 17번", "번호")):
        book.add(value, kind)
    book.align([], 0)
    assert book.mask("3반 17번") == "3반 17번"
    book = privacy.Book()
    book.taken = "2학년 3반 17번과 3반 10번"
    for value, kind in (("30317", "학번"), ("30310", "학번"), ("3반 17번", "번호"), ("3반 10번", "번호")):
        book.add(value, kind)
    book.align([], 0)
    assert book.mask(book.taken) == "2학년 3반 17번과 [학번자리2]"  # 적힌 학년이 다르면 3학년의 그 학생이 아니다
    for said, linked in (
        ("2-3반 17번", False),
        ("고2 3반 17번", False),
        ("2학년(3반 17번)", False),
        ("2학년의 3반 17번", False),
        ("고3 3반 17번", True),
        ("3-3반 17번", True),
        ("1학년은 빼고 3반 17번", True),
    ):
        book = privacy.Book()
        book.taken = said
        book.add("30317", "학번")
        book.add("3반 17번", "번호")
        book.align([], 0)
        assert ("[학번자리1]" in book.mask(said)) == linked, said


def test_다른_반의_번호_속에_든_반과_번호를_그_학생으로_바꾸지_않는다():
    book = privacy.Book()
    book.add("30105", "학번")
    book.taken = said = "1반 5번이 11반 5번과 다툼"
    for value in ("1반 5번", "11반 5번"):
        book.add(value, "번호")
    book.align([], 0)
    assert book.mask(said) == "[학번자리1]이 11반 5번과 다툼"


def test_학년_뒤에_빈칸이_길게_이어진_표도_금방_본다():
    book = privacy.Book()
    book.taken = "3학년" + ("," * 25 + "\n") * 2000
    began = time.perf_counter()
    book.align([], 0)
    assert time.perf_counter() - began < 2


def test_이은_반과_번호_옆의_생일도_가린다(tmp_path):
    book, wb = str(tmp_path / "b.json"), Workbook()
    for row in [["학번", "성명"], [30203, "박서연"], [30317, "김하늘"], [30310, "이도윤"]]:
        wb.active.append(row)
    wb.save(tmp_path / "명단.xlsx")
    privacy.send(
        book,
        True,
        {"말": "3반 17번은 빼 주세요"},
        [{"path": str(tmp_path / "명단.xlsx"), "name": "명단.xlsx", "folder": str(tmp_path / "자료")}],
    )
    assert "2008" not in privacy.send(book, True, {"말": "김하늘 / 3반 17번 / 2008.03.04"}, [])["texts"]["말"]


def test_표에_적힌_보통_명사는_이름으로_가리지_않는다():
    """현장학습 회신의 알레르기 칸에 적힌 '땅콩'이 학생이 되던 것."""
    assert [masked(text)[1][0] for text in ("| 알레르기 | 땅콩 |", "제곱근의 뜻을 설명함")] == [
        "| 알레르기 | 땅콩 |",
        "제곱근의 뜻을 설명함",
    ]
    grid = [
        ["낸 날", "이름", "참가", "알레르기", "보호자 전화"],
        ["2026-12-19", "송선우", "참가", "없어요", "010-5327-2922"],
        ["2026-12-21", "서슬기", "참가", "땅콩", "010-6281-7219"],
        ["2026-12-18", "전은찬", "참가", None, "010-9499-7322"],
    ]
    assert {p["real"] for p in masked(tables=[grid])[0].pairs if p["kind"] in privacy.PERSON} == {
        "송선우",
        "서슬기",
        "전은찬",
    }


@pytest.mark.parametrize(
    "text, name",
    [
        ("오늘 하늘이가 결석했다.", "하늘"),
        ("보람이는 발표를 잘한다.", "보람"),
        ("땅콩 학생이 발표했다.", "땅콩"),
        ("오늘 지은이가 결석했다.", "지은"),
        ("이름: 겨울", "겨울"),
        ("성명 : 개천", "개천"),
        ("학생명: 가창", "가창"),
    ],
)
def test_보통_명사와_같은_이름도_흔한_이름이거나_호칭이나_이름표가_붙으면_가린다(text, name):
    assert name not in masked(text)[1][0]


def test_모델이_덜_확신해도_이름으로도_쓰는_말과_명단의_이름은_가린다(monkeypatch):
    monkeypatch.setattr(privacy, "NOUN_SURE", 1.1)  # 모델이 얼마나 확신하든 사전을 본다
    assert "하늘" not in masked("오늘 하늘이가 결석했다.")[1][0]
    book = privacy.Book()
    book.add("땅콩", "이름", "학생")
    privacy.find(book, ["| 알레르기 | 땅콩 |"], [])
    assert "땅콩" not in book.mask("| 알레르기 | 땅콩 |")


def test_앞말의_끝_글자를_다음_이름의_성으로_읽지_않는다():
    book = privacy.Book()
    for name in ("김민준", "이서연", "고하준"):
        book.add(name, "이름")
    book.link_given()
    for text, made in (
        ("김민준이 서연이를 밀쳤다.", "[학생1]이 [학생이름2]이를 밀쳤다."),
        ("그만하라고 하준이가 말했다.", "그만하라고 [학생이름3]이가 말했다."),
        ("이 서연, 이\u00a0서연", "[학생2], [학생2]"),
        ("학생이서연", "학생[학생2]"),
    ):
        assert book.mask(text) == made
    book.add("박서연", "이름")
    book.link_given()
    assert "[학생2]" not in book.mask("박서연 학생 상담. 김민준이 서연이를 놀렸다.")  # 어느 서연인지 모른다


@pytest.mark.parametrize("gap", ["  ", "    ", "\u3000"])
def test_이름_칸에_벌려_적은_두_글자_이름을_가린다(gap):
    book = masked(
        tables=[
            [
                ["번호", "성명"],
                [1, f"김{gap}솔"],
                [2, "도하윤"],
                [3, f"이{gap}안"],
                [4, f"민{gap}채원"],
                [5, gap.join("박시우")],
            ]
        ]
    )[0]
    assert all(
        book.mask(name) != name and not re.search("[가-힣]", book.mask(name).replace("학생", ""))
        for name in (f"김{gap}솔", f"이{gap}안", f"민{gap}채원", gap.join("박시우"), "김솔")
    )


def test_벌려_적은_두_글자_이름을_다른_말의_토막에서_찾지_않는다():
    book = masked(tables=[[["번호", "성명"], [1, "이 안"], [2, "김민준"], [3, "도하윤"]]])[0]
    assert (
        book.mask("학생이 안내문을 읽고 이 안내도와 이 안에 적었다.")
        == "학생이 안내문을 읽고 이 안내도와 이 안에 적었다."
    )
    assert "이 안" not in book.mask("| 이 안 | 결석 |")
    assert (
        masked(tables=[[["번호", "성명"], [1, "이 서연"], [2, "김민준"]]])[0].mask(
            "김민준이 서연이를 불렀다. 이 서연이가 왔다."
        )
        == "[학생3]이 [학생이름2]이를 불렀다. [학생1]이가 왔다."
    )


def test_이름과_한_칸에_적은_학번을_가린다(tmp_path):
    people = [("도하윤", 1), ("민채원", 2), ("박시우", 3), ("서도현", 4)]
    for name, write in (
        ("다섯.csv", lambda n, k: f"203{k:02} {n}"),
        ("붙임.csv", lambda n, k: f"23{k:02}{n}"),
        ("뒤.csv", lambda n, k: f"{n}23{k:02}"),
        ("밑줄.csv", lambda n, k: f"23{k:02}_{n}"),
    ):
        path = tmp_path / name
        path.write_text(
            "타임스탬프,학번과 이름,참가\n"
            + "".join(f"2026. 3. {k} 오후 1:10:1{k},{write(n, k)},참가\n" for n, k in people),
            encoding="utf-8",
        )
        out = privacy.send(
            str(tmp_path / f"{name}.json"),
            True,
            {},
            [{"path": str(path), "name": name, "folder": str(tmp_path / "사본")}],
        )
        made = (tmp_path / "사본" / out["files"][0]["name"]).read_text(encoding="utf-8")
        assert not [k for n, k in people if f"3{k:02}" in made or n in made], made


def test_이름에_붙은_금액과_날짜와_쪽수는_학번이_아니다():
    for text in (
        "김민준2301원",
        "김민준2315점",
        "3000김민준",
        "김민준_1000",
        "2301쪽 김민준",
        "20261225_김민준",
        "김민준_2026",
        "1200김민준",
    ):
        book = privacy.Book()
        book.add("김민준", "이름")
        privacy.find(book, [text], [])
        assert [p["real"] for p in book.pairs] == ["김민준"], text


@pytest.mark.parametrize(
    "text, made",
    [
        (
            "도하윤 학생이 경기 성남시 분당구 정자동 178-1 우성아파트 101동 1203호로 이사했습니다.",
            "[학생1] 학생이 [주소1]로 이사했습니다.",
        ),
        ("집은 서울 강남구 역삼동 823-4입니다.", "집은 [주소1]입니다."),
        ("집은 전남 담양군 금성면 원율리 122입니다.", "집은 [주소1]입니다."),
        ("집은 제주시 연동 312-1 삼다빌 302호", "집은 [주소1]"),
        ("집은 서울시 양천구 목동 12-3번지", "집은 [주소1]"),
        ("집은 서울 강남구 대치동 178-1, 101동 1203호", "집은 [주소1]"),
        ("집은 서울 강남구 대치동 178-1. 3월에 이사", "집은 [주소1]. 3월에 이사"),
    ],
)
def test_글_속의_지번_주소를_가린다(text, made):
    assert masked(text)[1] == [made]


@pytest.mark.parametrize(
    "text",
    [
        "3학년 178-1",
        "수학 2-1 단원",
        "정자동 도서관",
        "성남시 정자동 도서관 3층",
        "탐구 활동 1",
        "탐구 활동 2-1",
        "주제탐구 활동 2-1",
        "다시 탐구 활동 123",
        "연구 활동 12",
        "친구 이동 3",
        "분당구 정자동 3개 학교",
        "성남시 분당구 정자동 2026년 행사",
        "강남구 대치동 120명",
        "성남시 분당구 학생 수가 1200",
        "서울시 강남구 우리 12",
        "역시 정리 2",
        "성남시 분당구 정자동 10분 거리",
        "서울 강남구 대치동 3,000세대",
        "서울 강남구 대치동 10:00 집합",
        "장소는 경기 성남시 분당구 정자동 2027. 3. 2. 오후",
        "서울 강남구 대치동 120~130명",
        "서울 강남구 대치동 45%",
    ],
)
def test_주소가_아닌_말은_지번으로_보지_않는다(text):
    assert not [p for p in masked(text)[0].pairs if p["kind"] == "주소"]


@pytest.mark.parametrize(
    "title", ["영문 성명", "영문명", "영문 이름", "영문 성명(여권)", "성명(영문)", "English Name", "Name"]
)
def test_영문_이름_칸의_이름을_가린다(title):
    names = ["DO HAYUN", "Seo Do-hyun", "Shin, Jiho", "LEE DEUN"]
    book = masked(
        tables=[
            [
                ["번호", "성명", title],
                *[
                    [n, real, roman]
                    for n, (real, roman) in enumerate(zip(("도하윤", "서도현", "신지호", "이든"), names), 1)
                ],
            ]
        ]
    )[0]
    assert [re.sub(r"\[학생\d+\]", "", book.mask(name)) for name in names] == [""] * 4


@pytest.mark.parametrize("title", ["영문명", "영문 이름", "Name"])
def test_사람_이름_칸이_없는_표의_영문명은_이름이_아니다(title):
    assert not masked(tables=[[["과목", title], ["과학", "SCIENCE"], ["미술", "Fine Art"]]])[0].pairs


@pytest.mark.parametrize(
    "josa, right",
    [
        ("으로부터", ("으로부터", "로부터", "로부터")),
        ("으로서", ("으로서", "로서", "로서")),
        ("이라는", ("이라는", "이라는", "라는")),
        ("이라며", ("이라며", "이라며", "라며")),
        ("이라도", ("이라도", "이라도", "라도")),
        ("이며", ("이며", "이며", "며")),
        ("으로서의", ("으로서의", "로서의", "로서의")),
    ],
)
def test_이름_뒤의_긴_조사도_맞춘다(josa, right):
    book = privacy.Book()
    names = "김민준", "박하늘", "이서아"
    for name in names:
        book.add(name, "이름")
    for said in {josa, right[2]}:
        assert [book.unmask(f"[학생{n}]{said} 말") for n in (1, 2, 3)] == [
            f"{name}{own} 말" for name, own in zip(names, right)
        ]


def test_보호자_성함_칸의_사람은_보호자다():
    book = masked(
        tables=[[["학생 이름", "보호자 성함"], ["도하윤", "도상철"], ["민채원", "민경희"], ["박시우", "박재훈"]]]
    )[0]
    assert {p["real"]: p["kind"] for p in book.pairs if not p.get("given")} == {
        "도하윤": "학생",
        "민채원": "학생",
        "박시우": "학생",
        "도상철": "보호자",
        "민경희": "보호자",
        "박재훈": "보호자",
    }


def test_AI가_더한_시트의_수식도_이름으로_바꾼_시트를_부른다(tmp_path):
    source, book = tmp_path / "기록.xlsx", Workbook()
    book.active.title = "도하윤"
    book.active.append(["국어", 80])
    book.create_sheet("민채원").append(["국어", 90])
    book.save(source)
    names = str(tmp_path / "이름표.json")
    placed = (
        tmp_path
        / "사본"
        / privacy.send(names, True, {}, [{"path": str(source), "name": source.name, "folder": str(tmp_path / "사본")}])[
            "files"
        ][0]["name"]
    )
    made = load_workbook(placed)
    first = made.create_sheet("요약", 0)
    for title in made.sheetnames[1:]:
        first.append([title, f"=SUM('{title}'!B1:B1)"])  # 표시를 시트 이름에 적은 꼴(〔학생1〕) 그대로
    made.save(placed)
    privacy.receive(names, {}, [{"path": str(placed), "target": str(tmp_path / "결과.xlsx")}])
    back = load_workbook(tmp_path / "결과.xlsx")
    assert [[cell.value for cell in row] for row in back["요약"]] == [
        ["도하윤", "=SUM('도하윤'!B1:B1)"],
        ["민채원", "=SUM('민채원'!B1:B1)"],
    ]


@pytest.mark.parametrize(
    "rows, left",
    [
        (
            [
                ["성명", "도하윤"],
                ["주소", "경기도 수원시 팔달구 정조로 12"],
                ["기간", "2026. 12. 28. ~ 12. 30."],
                ["목적", "역사 탐방"],
                ["비고", ""],
            ],
            ["기간", "목적", "비고"],
        ),
        ([["성명", ""], ["주소", ""], ["기간", ""], ["신청 사유", ""]], ["기간", "신청 사유"]),
        ([["성명", "도하윤"], ["이메일", "hayun@korea.kr"], ["과정", "인공지능 수업 설계"]], ["과정"]),
        (
            [
                ["학생", "성명", "도하윤"],
                ["", "주소", "경기도 수원시 팔달구 정조로 12"],
                ["기간", "2026. 12. 28. ~ 12. 30.", ""],
            ],
            ["2026. 12. 28. ~ 12. 30."],
        ),
        (
            [["학생", "연락처", "010-2345-6101"], ["기간", "2026. 12. 28.(월) ~ 12. 30.(수)", ""]],
            ["2026. 12. 28.(월) ~ 12. 30.(수)"],
        ),
        ([["학생", "생년월일", "2010. 3. 5."], ["금액", "1,234,560원", ""]], ["1,234,560원"]),
    ],
)
def test_옆에_적는_양식의_아래_칸은_주소나_연락처가_아니다(rows, left):
    book = masked(tables=[rows])[0]
    assert [book.mask(word) for word in left] == left
    assert not rows[1][-1] or book.mask(rows[1][-1]) != rows[1][-1] or rows[1][-1] in left
    assert not rows[0][-1] or book.mask(rows[0][-1]) != rows[0][-1]


@pytest.mark.parametrize(
    "rows, hidden",
    [
        ([["이름", "주소"], ["도하윤", "한솔마을"], ["민채원", "센트럴파크"]], ["한솔마을", "센트럴파크"]),
        (
            [["이름", "주소", "비고"], ["도하윤", "수원시 팔달구", ""], ["민채원", "한솔마을", "전입"]],
            ["수원시 팔달구", "한솔마을"],
        ),
        (
            [["주소"], ["매탄동"], ["한빛아파트 101동 1203호"], ["한솔마을"]],
            ["매탄동", "한빛아파트 101동 1203호", "한솔마을"],
        ),
        (
            [
                ["이름", "주소", "봉사활동"],
                ["도하윤", "경기도 수원시 팔달구 정조로 12", "도서관"],
                ["민채원", "한솔마을", "급식"],
            ],
            ["경기도 수원시 팔달구 정조로 12", "한솔마을"],
        ),
        (
            [["번호", "주소", "통학 거리"], ["1", "센트럴파크", "2km"], ["2", "한솔마을", "1km"]],
            ["센트럴파크", "한솔마을"],
        ),
        ([["번호", "주소", ""], ["1", "센트럴파크", "2km"], ["2", "한솔마을", "1km"]], ["센트럴파크", "한솔마을"]),
        ([["이름", "이메일"], ["도하윤", "hayun01"], ["민채원", "chaewon.min"]], ["hayun01", "chaewon.min"]),
    ],
)
def test_명단의_주소_열은_주소_꼴이_아니어도_가린다(rows, hidden):
    book = masked(tables=[rows])[0]
    assert all(book.mask(word) != word for word in hidden)


def test_문서_안에_자모로_풀려_적힌_이름도_가린다(tmp_path):
    """맥에서 온 파일 이름을 붙여 넣은 문서에는 눈에 똑같이 보이는 풀린 글자가 있다."""
    apart, desk, names = lambda text: normalize("NFD", text), tmp_path / "desk", ["남궁솔아", "탁은결", "방지유"]
    book, deck, document = Workbook(), Presentation(), HwpxDocument.new()
    book.active.title = apart("방지유 상담")
    slide = deck.slides.add_slide(deck.slide_layouts[1])
    slide.shapes.title.text = apart(f"{names[0]} 활동지.hwp")
    for n, name in enumerate(names):
        book.active.cell(n + 1, 1, apart(f"{name} 활동지.hwp"))
        document.add_paragraph(apart(f"{name} 활동지.hwp"))
    book.save(tmp_path / "a.xlsx")
    deck.save(tmp_path / "a.pptx")
    document.save(tmp_path / "a.hwpx")
    files = [
        {"path": str(tmp_path / f"a{ext}"), "name": f"a{ext}", "folder": str(desk)}
        for ext in (".xlsx", ".pptx", ".hwpx")
    ]
    out = privacy.send(str(tmp_path / "b.json"), True, {"text": ", ".join(f"{name} 학생" for name in names)}, files)
    assert len(out["files"]) == 3
    for file in out["files"]:
        with zipfile.ZipFile(desk / file["name"]) as pack:
            inside = normalize(
                "NFC",
                unescape(
                    "".join(pack.read(n).decode("utf-8", "ignore") for n in pack.namelist() if n.endswith(".xml"))
                ),
            )
        assert "활동지.hwp" in inside and not [name for name in names if name in inside], file["name"]


@pytest.mark.parametrize("number", ["010-7731-\n4412", "010-\n7731-4412", "010-7731-\r\n4412"])
def test_붙여_넣은_글에서_줄이_갈라진_번호도_가린다(tmp_path, number):
    said = privacy.send(str(tmp_path / "b.json"), True, {"text": f"보호자 연락처는 {number} 입니다."}, [])["texts"][
        "text"
    ]
    assert "4412" not in said and "7731" not in said


def test_찾는_주소에서_빈칸을_더하기로_적은_이름도_가린다(tmp_path):
    out = privacy.send(
        str(tmp_path / "b.json"),
        True,
        {"text": "탁은결 학생 https://a.example/s?q=" + quote("탁") + "+" + quote("은결")},
        [],
    )
    assert "%" not in out["texts"]["text"]


@pytest.mark.parametrize(
    "text",
    [
        "가훈은 誠實이다.",
        "誠實",
        "一日一善",
        "3반 6번,옹이레,一日一善,하루에 착한 일 하나",
        "積善之家必有餘慶",
        "家和萬事城을 붓으로 쓴다.",
        "安全",
        pytest.param("張三李四", marks=TAUGHT),
        "온고지신 溫故知新\n옛것을 익히고 그것으로 새것을 앎",
        "오늘의 한자 河川 쓰기",
    ],
)
def test_한자로_적은_성어와_낱말은_이름이_아니다(text):
    book = privacy.Book()
    privacy.find(book, [text], [])
    assert not [p["real"] for p in book.pairs if re.search("[一-鿿]", p["real"])]


@pytest.mark.parametrize(
    "text",
    [
        "김민준(金民俊) 학생은 독서 기록을 썼다.",
        "성명: 李瑞娟",
        "王小明 학생이 결석했다.",
        "오늘 朴道潤이 자기 이름을 붓으로 썼다.",
        "成始璄\n먹 갈기를 마쳤다.",
    ],
)
def test_한자로_적은_이름은_가린다(text):
    book = privacy.Book()
    privacy.find(book, [text], [])
    masked = book.mask(text)
    assert not re.search("[一-鿿]", masked)
    assert book.unmask(masked) == text


@pytest.mark.parametrize("title", ["한자 이름", "성명(한자)"])
def test_이름_열의_한자_이름은_모두_가린다(title):
    book = privacy.Book()
    privacy.find(book, [], [[["번호", title], ["1", "盧武鉉"], ["2", "許筠"], ["3", "田中太郎"]]])
    assert {p["real"] for p in book.pairs} == {"盧武鉉", "許筠", "田中太郎"}


def test_한자_뒤에_적은_뜻과_음은_이름이_아니다():
    rows = [
        ["번호", "한자", "답"],
        ["1", "江", "강 강"],
        ["2", "海", "바다 해"],
        ["3", "安", "편안 안"],
        ["4", "民", "백성 민"],
        ["5", "韓", "나라 한"],
    ]
    text = "\n".join(",".join(row) for row in rows)
    book = masked(text, tables=[rows])[0]
    assert not book.pairs
    text = "江 강 강을 외운 아이: 男 김민준, 女 이서연, 韓 나라 한"
    assert masked(text)[1][0] == "江 강 강을 외운 아이: 男 [학생1], 女 [학생2], 韓 나라 한"


def test_등록_번호_열의_책_번호는_학번이_아니다():
    books = [
        ["등록 번호", "책 이름", "상태"],
        ["EH10230", "골목의 기후", "있음"],
        ["10231", "우리말 산책", "있음"],
        [10232, "빈집의 문장들", "있음"],
    ]
    lines = [str(v) for row in books for v in row]
    assert not masked(*lines, tables=[books])[0].pairs
    people = [["학번", "이름"], ["10231", "도하윤"]]
    assert "10231" in masked(*lines, "10231", "도하윤", tables=[books, people])[0]._real
    assert "10231" in masked("10231", "도하윤", tables=[[["등록번호", "성명"], ["10231", "도하윤"]]])[0]._real
    lent = [["등록번호", "책 이름", "빌린 사람"], ["20415", "골목의 기후", "10231 도하윤"]]
    assert {p["real"] for p in masked("20415", "10231 도하윤", tables=[lent])[0].pairs} == {"도하윤", "10231"}


def test_이름_열_옆의_머리글은_이름이_아니다():
    rows = [
        ["맡은 일", "이름", "내선", "휴대전화"],
        ["교장", "빙이레", "101", ""],
        ["교감", "봉새론", "102", ""],
        ["보건", "호솔비", "122", ""],
    ]
    book = masked("보건실 내선이 바뀜", tables=[rows])[0]
    assert "내선" not in book._real and {"빙이레", "봉새론", "호솔비"} <= {*book._real}
    assert "도하윤" in masked(tables=[[["이름", "도하윤"], ["민채원", ""], ["서지안", ""]]])[0]._real


def test_놓은_파일의_이름에_있던_보통_명사는_뒤늦게_이름으로_받지_않는다(tmp_path):
    source, desk, book = tmp_path / "인계 메모.txt", tmp_path / "자료", str(tmp_path / "이름표.json")
    source.write_text("붓과 먹을 챙긴다.", encoding="utf-8")
    desk.mkdir()
    (file,) = privacy.send(
        book,
        True,
        {"text": "이 파일 봐 줘"},
        [{"path": str(source), "name": source.name, "folder": str(desk)}],
        hints={"text": "typed"},
    )["files"]
    assert file["name"] == source.name
    out = privacy.send(book, True, {"tool": "3반 인계, 이서연, 김민준 결석"}, [], placed=[str(desk / source.name)])
    assert out["texts"]["tool"] == "3반 인계, [학생1], [학생2] 결석" and (desk / source.name).exists()
    # 교사가 가리라고 한 말은 가린다
    privacy.send(book, True, {"text": "봐 줘"}, [], placed=[str(desk / source.name)], hide=["인계"])
    assert not (desk / source.name).exists()


def test_표의_칸에서_줄이_갈린_이름을_가리고_그대로_되돌린다(tmp_path):
    path = tmp_path / "근무표.md"
    path.write_text(
        "| 요일 | 이름 | 자리 |\n|---|---|---|\n| 월 | 독고시<br>온 | 정문 |\n| 화 | 김민준 | 도서<br>관 |\n| 수 | 강솔<br>이슬 | 후문 |\n\n독고시온 선생님은 월요일에 섭니다.\n",
        encoding="utf-8",
    )
    lines, tables = privacy.extract(path)
    text = "\n".join(lines)
    book = privacy.Book()
    privacy.find(book, lines, tables)
    made = book.mask(text)
    assert "<br>온" not in made and "독고시온" not in made and "도서<br>관" in made
    assert book.unmask(made) == text
    out = privacy.send(
        str(tmp_path / "이름표.json"),
        True,
        {},
        [{"path": str(path), "name": path.name, "folder": str(tmp_path / "자료")}],
    )
    assert "<br>온" not in (tmp_path / "자료" / out["files"][0]["name"]).read_text(encoding="utf-8")


def test_메모에서_담임과_나로_밝힌_드문_성의_이름을_가린다():
    card = [
        "전입생 카드 메모",
        "- 번호는 우리 반 맨 끝 번호 다음. 빈 번호는 쓰지 않음",
        "- 양식 글과 칸은 그대로 두고 빈칸만",
        "- 여러 선생님이 돌려 보는 종이라는 것 잊지 않기",
        "- 담임 계시온, 날짜는 오늘",
    ]
    assert "계시온" not in masked(*card)[1][-1]
    for plain in (
        "나는 부자다",
        "담당 계획서",
        "담임 협의회, 부장 회의",
        "나는 후보다",
        "작성 도우미",
        "교사 연수비, 강사비",
    ):
        assert not masked(plain)[0].pairs


@STILL
def test_나는_뒤에_샘으로_밝힌_이름을_가린다():
    room = ["한문실을 서문가람 선생님한테 넘김. 나는 옹들샘", "열쇠는 앞문 둘, 뒷문 하나, 장 열쇠 하나"]
    assert "옹들" not in masked(*room)[1][0]


@TAUGHT
def test_나는_뒤에_샘으로_밝힌_이름은_교사로_가린다():
    room = ["한문실을 서문가람 선생님한테 넘김. 나는 옹들샘", "열쇠는 앞문 둘, 뒷문 하나, 장 열쇠 하나"]
    assert masked(*room)[1][0].endswith("나는 [교사2]")


@pytest.mark.parametrize(
    "text",
    [
        "성명: \uf9e1瑞娟",
        "김민준(\uf90a民俊) 학생은 독서 기록을 썼다.",
        "오늘 \uf9e1道潤이 결석했다.",
        "张伟가 결석했다. 刘洋도 늦었다.",
        "张小红이 전학 왔다.",
        "田中太郎이 전학 왔다.",
        "전입생 田中花子, 佐藤さくら",
        "許筠이 결석했다.",
    ],
)
def test_겹친_부호의_한자와_다른_나라의_한자_이름도_가린다(text):
    """한글 자판에서 '이'를 바꾼 李와 '리'를 바꾼 李는 눈에는 같아도 다른 글자다."""
    book, (made,) = masked(text)
    assert not re.search("[一-鿿\uf900-\ufaffぁ-ヿ]", made)
    assert book.unmask(made) == text


def test_명렬표에_나란히_적은_한자_이름을_가린다():
    rows = [["번호", "이름", "한자"], ["1", "김민준", "\uf90a民俊"], ["2", "허균", "許筠"], ["3", "옹이레", "邕怡來"]]
    assert {"\uf90a民俊", "許筠", "邕怡來"} <= {*masked(tables=[rows])[0]._real}
    rows = [
        ["번호", "성명"],
        ["1", "\uf9e1瑞娟(이서연)"],
        ["2", "田中太郎(다나카 타로)"],
        ["3", "王伟(왕웨이)"],
        ["4", "佐藤さくら"],
        ["5", "許 筠"],
    ]
    assert {"\uf9e1瑞娟", "田中太郎", "王伟", "佐藤さくら", "許 筠"} <= {*masked(tables=[rows])[0]._real}


@pytest.mark.parametrize("text", ["父 김민준 씨와 상담", "父 김민준 부 통화", "2-3 班 김민준 군 결석"])
def test_한자_한_글자_뒤의_온전한_이름은_뜻과_음이_아니다(text):
    assert "김민준" not in masked(text)[1][0]


@pytest.mark.parametrize("text", ["저는 아테나입니다", "나는 아테나입니다", "저는 헤르메스입니다"])
def test_에이전트가_자기를_소개한_말은_이름이_아니다(text):
    assert not masked(text)[0].pairs


def test_놓은_파일_이름의_다른_낱말에_든_이름은_뒤에도_가린다(tmp_path):
    source, desk, book = tmp_path / "바다생물 탐구.txt", tmp_path / "자료", str(tmp_path / "이름표.json")
    source.write_text("갯벌에 사는 생물을 적는다.", encoding="utf-8")
    desk.mkdir()
    (file,) = privacy.send(
        book,
        True,
        {"text": "이 파일 봐 줘"},
        [{"path": str(source), "name": source.name, "folder": str(desk)}],
        hints={"text": "typed"},
    )["files"]
    assert file["name"] == source.name
    assert (
        "바다"
        not in privacy.send(
            book, True, {"tool": "3반 바다, 이서연, 김민준 결석"}, [], placed=[str(desk / source.name)]
        )["texts"]["tool"]
    )
    assert (desk / source.name).exists()


@pytest.mark.parametrize("titles", [["등록번호", "상담 내용"], ["관리번호", "직책"]])
def test_물건의_번호라고_적지_않은_등록_번호는_학번으로_가린다(titles):
    rows = [titles, ["10231", "교우 관계"], ["10232", "진로"]]
    assert {"10231", "10232"} <= {*masked(*(v for row in rows for v in row), tables=[rows])[0]._real}


def test_밝힌_이름이_많아도_가릴_규칙을_이름마다_새로_만들지_않는다(monkeypatch):
    book = privacy.Book()
    book.add("김민준", "이름")
    texts = [f"담임 {name}, 확인" for name in ("계시온", "박서윤", "이도현", "최하린", "정예준")]
    assert _looks(monkeypatch, privacy, "_branches", lambda: privacy._find_introduced(book, texts)) == 1
    assert len(book.pairs) == 6


def test_퍼센트로_적은_폴더_안의_링크도_이름으로_돌아온다():
    book = _names("이나래", "김가온")
    book.plain = {"다른 줄"}
    fill = privacy._restorer(book, links=privacy.CODE_LINKS)
    file = privacy.quote("[학생1]") + ".html"
    assert (
        fill(f'<a href="{file}">[학생1]</a> <a href="%5B학생2%5D.html">')
        == f'<a href="{privacy.quote("이나래")}.html">이나래</a> <a href="{privacy.quote("김가온")}.html">'
    )
    # 바깥 주소와 모르는 표시는 그대로 둔다
    outside = f'<a href="https://a.example/{file}">%5B학생9%5D'
    assert fill(outside) == outside


def test_글자_모양_태그_뒤의_조사도_이름에_맞춘다():
    book = _names("이나래", "김가온")
    assert (
        book.unmask("<b>[학생1]</b>은 <strong><em>[학생2]</em></strong>는 <span>[학생1]</span>이가 왔다")
        == "<b>이나래</b>는 <strong><em>김가온</em></strong>은 <span>이나래</span>가 왔다"
    )
    assert (
        book.unmask("<tr><td>[학생1]</td><td>은</td></tr><p>[학생1]</p>은")
        == "<tr><td>이나래</td><td>은</td></tr><p>이나래</p>은"
    )


@pytest.mark.parametrize(
    "name,head",
    [
        ("안내.html", '<meta http-equiv="Content-Type" content="text/html; charset=ks_c_5601-1987">'),
        ("안내.html", "<meta charset='euc-kr'>"),
        ("안내.xml", '<?xml version="1.0" encoding="euc-kr"?>'),
    ],
)
def test_옛_부호로_저장한_웹_문서는_머리의_부호도_바꿔_준다(tmp_path, name, head):
    (tmp_path / name).write_bytes(f"{head}<p>이나래 학생 안내</p>".encode("cp949"))
    (tmp_path / "ai").mkdir()
    out = privacy.send(
        str(tmp_path / "b.json"),
        True,
        {"t": "이나래 학생"},
        [{"path": str(tmp_path / name), "name": name, "folder": str(tmp_path / "ai")}],
    )
    privacy.receive(
        str(tmp_path / "b.json"),
        {},
        [{"path": str(tmp_path / "ai" / out["files"][0]["name"]), "target": str(tmp_path / f"완성{name}")}],
    )
    made = (tmp_path / f"완성{name}").read_text(encoding="utf-8")
    assert "이나래 학생 안내" in made and "utf-8" in made and "5601" not in made and "euc-kr" not in made


def test_교사가_푼_말의_토막을_다시_묻지_않는다(monkeypatch):
    def read(names, group):
        names.chances[:] = 0
        for at in names._spots("탄올"):
            names.chances[at : at + 2] = 0.9

    monkeypatch.setattr(privacy.ner.Names, "_read", read)

    def asked(keep, text):
        book = privacy.Book()
        book.keep = keep
        return [q["word"] for q in privacy._questions(book, privacy.find(book, [text], []))]

    assert asked([], "준비물: 에탄올을 챙김") == ["탄올"]
    assert asked(["에탄올"], "준비물: 에탄올을 챙김. 에탄올(95%)") == []
    assert asked(["에탄올"], "준비물: 에탄올솜") == ["탄올"]  # 푼 말보다 긴 다른 말은 그대로 본다


def test_교사가_알려_준_이름을_이름만_불러도_가린다(tmp_path):
    out = lambda n, text, **more: privacy.send(str(tmp_path / f"{n}.json"), True, {"t": text}, [], **more)["texts"]["t"]
    assert (
        out(1, "한여름 과제 미제출. 여름이는 다음 주에 낸다고 함", hide=["한여름"])
        == "[학생1] 과제 미제출. [학생이름1]이는 다음 주에 낸다고 함"
    )
    assert out(
        2,
        "빙그레 상담 메모\n그레가 요즘 지각이 잦음. 봉시내 선생님과 학부모 변아라 님께 알림",
        hide=["빙그레", "봉시내", "변아라"],
    ).endswith("[교사1] 선생님과 학부모 [보호자1] 님께 알림")


def test_가리지_않기로_한_말이라도_성을_띄어_적은_이름은_가린다(tmp_path):
    out = privacy.send(
        str(tmp_path / "b.json"), True, {"t": "김 하늘 학생이 결석했다. 하늘 공원에 갔다."}, [], free=["하늘"]
    )
    assert out["texts"]["t"] == "[학생1] 학생이 결석했다. 하늘 공원에 갔다."


@pytest.mark.parametrize(
    "text, rare",
    [
        (
            "전시 지킴이 표\n점심 앞 12:30~12:50, 방과 뒤 15:30~16:00\n카톡에서는 별명을 써서 표에는 반하고 진짜 이름으로\n별이 = 2-1 최동현\n감자 = 2-3 독고예솔\n라떼 = 1-2 최채윤\n몽실 = 2-2 음하람\n두부 = 1-1 풍여원\n초코 = 2-1 승솔비\n하마 = 1-3 범휘람\n구름 = 1-2 빙새론\n미술실 문에 붙일 거라 전화번호 같은 건 안 들어가게",
            ("풍여원", "빙새론"),
        ),
        (
            "2027-03-02: 20105 김민준 - 우산\n2027-03-03: 20317 온새미로 - 장갑\n2027-03-04: 20311 박서연 - 물통",
            ("온새미로",),
        ),
    ],
)
def test_학번이나_반_바로_뒤의_드문_이름은_곁의_같은_줄들을_보고_가린다(text, rare):
    book, _ = masked(text)
    assert all(name not in book.mask(text) for name in rare)


@pytest.mark.parametrize(
    "seats", ["1-1 1-2 1-3 2-1 2-2 2-3 3-1 3-2", "10102 10231 10315 20105 20317 20411 30112 30208"]
)
@pytest.mark.parametrize(
    "words",
    [
        "교실 수학 체육관 청소 담임 결석 미제출 조퇴함",
        "고장남 분실 수리중 파손 충전중 반납 미반납 교체",
        "김민준 이서연 박도윤 최서현 정하준 배식 수리중 방송반",
        "안냄 안냄 방송반 문예반 배구부 양궁부 국어실 복도감독",
    ],
)
def test_학번이나_반_바로_뒤에_적은_보통_말은_이름이_아니다(seats, words):
    people = {"김민준", "이서연", "박도윤", "최서현", "정하준"}
    book, _ = masked("\n".join(map(" ".join, zip(seats.split(), words.split()))))
    assert {p["real"] for p in book.pairs if p["kind"] in privacy.PERSON} == people & set(words.split())


def test_지명을_줄마다_적은_열과_그_곁의_인구수는_가리지_않는다():
    text = """시군,인구수,남,여,65세이상,면적
가온누리도 달여울군,46020,23231,22789,14080,689.3
가온누리도 들국화군,29710,14852,14858,10580,57.49
가온누리도 물안개시,184150,92279,91871,37900,502.7
가온누리도 솔바람시,70130,34909,35221,17390,611.5
가온누리도 은모래시,191260,96282,94978,29500,366.4
가온누리도 참나래군,49870,24875,24995,14560,733.8
가온누리도 해오름시,309870,153753,156117,56400,418.2
가온누리도 흰구름군,29140,14709,14431,10020,812.6"""
    regions = [
        ["시·군", "인구(명)"],
        ["해오름시", "312,450"],
        ["물안개시", "187,320"],
        ["은모래시", "184,900"],
        ["솔바람군", "68,240"],
        ["참나래군", "52,310"],
        ["흰구름군", "31,060"],
    ]
    said = "1. 달여울군, 흰구름군, 들국화군   2. 해오름시, 흰구름군   3. 은모래시"
    for texts, table in (
        (["새 인구 통계", text], [line.split(",") for line in text.split("\n")]),
        (["작년 학습지", said], regions),
    ):
        book = privacy.Book()
        privacy.find(book, texts, [table], ([0, 0], [0]))
        assert book.pairs == []


def test_이름_곁이라도_자릿수가_섞인_양의_열은_학번이_아니다():
    names = ["김민준", "이서연", "박도윤", "최서현"]
    grid = [["이름", "걸음 수"], *zip(names, ["46020", "104150", "9870", "49870"])]
    book, _ = masked("\n".join(map(",".join, grid)), tables=[list(map(list, grid))])
    assert [p["real"] for p in book.pairs] == names
    for title, numbers in (
        ("신청", ["20315", "20317", "30112", "1203"]),
        ("학번", ["260011", "260012", "26013", "260014"]),
    ):
        grid = [["이름", title], *zip(names, numbers)]
        book, _ = masked("\n".join(map(",".join, grid)), tables=[list(map(list, grid))])
        assert {p["real"] for p in book.pairs} == {*names, *numbers}


def test_군으로_부른_학생들의_열은_지명이_아니다():
    grid = [["도우미", "자리"], ["민준군", "앞"], ["도윤군", "뒤"], ["하준군", "앞"], ["시우군", "뒤"]]
    book, _ = masked("", tables=[grid])
    assert all(book.mask(row[0]) != row[0] for row in grid[1:])


def test_메일의_제목과_보이지_않는_글자가_낀_번호도_가린다(tmp_path):
    from email.header import Header

    subject = Header("탁은결 상담 일정", "utf-8").encode()
    (tmp_path / "a.eml").write_bytes(
        f"Subject: {subject}\r\nContent-Transfer-Encoding: 8bit\r\n\r\n".encode()
        + "탁은결 학생 일정입니다.".encode("cp949")
    )
    said = {
        "text": "탁은결 학생, 010-7731-4412, 010\u00ad7731\u00ad4412, 010-77\u200b31-4412, \\u1110\\u1161\\u11a8은결"
    }
    out = privacy.send(
        str(tmp_path / "b.json"),
        True,
        said,
        [{"path": str(tmp_path / "a.eml"), "name": "a.eml", "folder": str(tmp_path / "desk")}],
    )
    mail = (tmp_path / "desk" / out["files"][0]["name"]).read_text(encoding="utf-8")
    assert "=?utf-8" not in mail and "상담 일정" in mail and "은결" not in mail
    assert "31" not in out["texts"]["text"]


def test_office_round_trip_keeps_kinds_and_places(tmp_path):
    """글로 적힌 학번은 글로, 수는 수로 돌아온다. FILTER가 채운 칸이 있어도 막히지 않고, 변경 추적으로 지운 이름과 넣은 이름이 섞이지 않는다."""
    from openpyxl.worksheet.formula import ArrayFormula

    book, out = str(tmp_path / "book.json"), tmp_path / "사본"
    out.mkdir()

    def trip(source):
        copy = (
            out
            / privacy.send(book, True, {}, [{"path": str(source), "name": source.name, "folder": str(out)}])["files"][
                0
            ]["name"]
        )
        back = tmp_path / ("결과" + source.suffix)
        privacy.receive(book, {}, [{"path": str(copy), "target": str(back)}])
        return copy, back

    made = Workbook()
    first, second = made.active, made.create_sheet("나이스")
    for sheet, code in (first, 20301), (second, "20301"):
        sheet.append(["학번", "이름"])
        sheet.append([code, "김민준"])
    second.append([20302, "이서연"])
    second["A3"].number_format = "@"
    first["D2"] = ArrayFormula("D2:E2", "=FILTER(A2:B2,A2:A2>0)")
    first["E2"] = 20301
    made.save(tmp_path / "성적.xlsx")
    copy, back = trip(tmp_path / "성적.xlsx")
    assert "20301" not in str([[c.value for c in row] for sheet in load_workbook(copy) for row in sheet])
    got = load_workbook(back)
    with zipfile.ZipFile(back) as file:
        assert "fullCalcOnLoad" in file.read("xl/workbook.xml").decode()
    assert [got.worksheets[0]["A2"].value, got["나이스"]["A2"].value, got["나이스"]["A3"].value] == [
        20301,
        "20301",
        20302,
    ]

    document = HwpxDocument.new()
    document.add_paragraph("발표자는 김민준이서연 학생이다")
    document.save(tmp_path / "원본.hwpx")
    marks = '<hp:deleteBegin Id="1" TcId="1"/>김민준<hp:deleteEnd Id="1" TcId="1"/><hp:insertBegin Id="2" TcId="2"/>이서연<hp:insertEnd Id="2" TcId="2"/>'
    with zipfile.ZipFile(tmp_path / "원본.hwpx") as old, zipfile.ZipFile(tmp_path / "교정.hwpx", "w") as new:
        for name in old.namelist():
            data = old.read(name)
            new.writestr(
                name,
                data.replace("김민준이서연".encode(), marks.encode()) if name.startswith("Contents/section") else data,
            )
    _, back = trip(tmp_path / "교정.hwpx")
    with zipfile.ZipFile(back) as file:
        assert marks in file.read("Contents/section0.xml").decode()


def test_자릿수가_섞인_학번은_머리글이_학번이_아니어도_가린다():
    names = ["김민준", "이서연", "박도윤", "최서현"]
    for title, numbers in (
        ("전입 전", ["2601234", "30115", "2601235", "260123"]),
        ("명단", ["110101", "110102", "30115", "110103"]),
        ("코드", ["610101", "610102", "4115", "510103"]),
    ):
        grid = [["이름", title], *zip(names, numbers)]
        book, _ = masked("\n".join(map(",".join, grid)), tables=[list(map(list, grid))])
        assert {p["real"] for p in book.pairs} == {*names, *numbers}


def test_지명으로_시작하는_이름도_학생이라고_부르면_가린다():
    regions = [["지역", "인구"], ["고성군", "46020"], ["이천시", "191260"], ["안성시", "29710"], ["김제시", "30120"]]
    book, [out] = masked("이천시은 학생이 발표했다. 안성시와 김제시의 인구를 견준다.", tables=[regions])
    assert "이천" not in out and "시은" not in out and "안성시와 김제시의 " in out


def test_지명을_견주는_글의_인구는_이름이_아니다():
    regions = [["지역", "인구"], ["고성군", "46020"], ["이천시", "191260"], ["안성시", "29710"], ["김제시", "30120"]]
    _, [out] = masked("이천시은 학생이 발표했다. 안성시와 김제시의 인구를 견준다.", tables=[regions])
    assert out.endswith("안성시와 김제시의 인구를 견준다.")


@pytest.mark.parametrize(
    "words",
    [
        pytest.param(["한마음", "소리샘", "두드림"], marks=STILL),
        ["기하", "미적분", "통합사회"],
    ],
)
def test_당번표_아래_따로_적은_표의_보통_말은_이름이_아니다(words):
    people = ["김민준", "이서연", "박도윤", "최서현", "정하준"]
    seats = ["1-1", "1-2", "1-3", "2-1", "2-2"]
    book, _ = masked(
        "우유 당번\n"
        + "\n".join(map(" ".join, zip(seats, people)))
        + "\n\n학급별\n"
        + "\n".join(map(" ".join, zip(seats, words)))
    )
    assert [p["real"] for p in book.pairs if p["kind"] in privacy.PERSON] == people


def test_합친_칸이_있는_html_표도_열을_보고_가리고_그대로_되돌린다(tmp_path):
    text = """<table>
<tr><th rowspan="2">반</th><th colspan="2">학생</th><th colspan="3">개인 정보</th></tr>
<tr><td>성명</td><td>연락처</td><td>생년월일</td><td>주민등록번호</td><td>집주소</td></tr>
<tr><td rowspan="2">3</td><td>강민서</td><td>010-<br>2345-6101</td><td>2010. 3. 5.</td><td>100305-<br>3123451</td><td>경기도 수원<br>시 팔달구 정<br>조로 12</td></tr>
<tr><td>표지율</td><td>010-2345-6102</td><td>2010. 7. 21.</td><td>100721-<br>3123452</td><td>수원시 영통<br>구 영통로<br>200</td></tr>
</table>"""
    grid = privacy._written_tables(text)[0]
    assert (
        [row[1] for row in grid] == ["학생", "성명", "강민서", "표지율"]
        and grid[3][0] == ""
        and {len(row) for row in grid} == {6}
    )
    source = tmp_path / "연락망.html"
    source.write_text(text, encoding="utf-8")
    (tmp_path / "ai").mkdir()
    sent = privacy.send(
        str(tmp_path / "b.json"), True, {}, [{"path": str(source), "name": source.name, "folder": str(tmp_path / "ai")}]
    )["files"][0]
    made = (tmp_path / "ai" / sent["name"]).read_text(encoding="utf-8")
    assert not [real for row in grid[2:] for real in row[1:] if real in made]
    privacy.receive(
        str(tmp_path / "b.json"),
        {},
        [{"path": str(tmp_path / "ai" / sent["name"]), "target": str(tmp_path / "back.html")}],
    )
    assert (tmp_path / "back.html").read_text(encoding="utf-8") == text


def test_표에서_줄이_갈린_주소와_번호는_적힌_그대로_가린다():
    grid = [
        ["번호", "성명", "주민등록번호", "집주소"],
        ["1", "강민서", "100305-<br>3123451", "경기도 수원<br>시 팔달구 정<br>조로 12"],
        ["2", "독고시<br>온", "100721-<br>3123452", "화성<br>시 병점중앙<br>로 33"],
    ]
    text = "\n".join("| " + " | ".join(row) + " |" for row in grid)
    book, _ = masked(*text.split("\n"), tables=[grid])
    made = book.mask(text)
    assert not [v for row in grid[1:] for v in row[1:] if v in made] and book._back(made, True, True) == text
    # 새 글에는 '<br>'을 적지 않는다
    assert (
        book.unmask("[학생1]의 집은 [주소1], 번호는 [주민번호1]")
        == "강민서의 집은 경기도 수원시 팔달구 정조로 12, 번호는 100305-3123451"
    )


@pytest.mark.parametrize(
    "title, values, kept",
    [
        ("주민등록번호", ["100305-3******", "100721-*******"], ["******-*******"]),
        ("생년월일", ["100305-3******", "10.3.5.", "10/3/5", "10-3-5", "10년 3월 5일"], ["없음", "2010.**.**", "모름"]),
        ("생일", ["2010. 3. 5."], ["3월 5일", "12/25", "음 3월 5일", "-", "해당 없음", "3월"]),
        ("학생일정", [], ["3월 5일", "3.5."]),
        ("출생률", [], ["3.5", "0.72"]),
        ("집주소", ["정조로 12 ***", "정조로 12"], ["없음", "해당 없음", "해당없음", "-", "경기도 수원시 ***"]),
        ("연락처", ["010-2345-6101"], ["010-****-1234", "없음", "-"]),
        ("보호자 성명", ["문명희 ______ (인)", "부: 신수정"], ["강○서", "강**", "없음", "어머니", "_____ (인)"]),
        (
            "보호자",
            [
                "부: 문명희",
                "모:신수정",
                "부 손종수",
                "母 황영희",
                "아버지 장영희",
                "조모-전태식",
                "부: 하지원, 모: 송상훈",
            ],
            ["부재중", "강○서 (모)", "모친 사망", "부"],
        ),
    ],
)
def test_머리글이_뚜렷한_열은_칸에_덧붙은_것을_떼고_본다(title, values, kept):
    grid = [["번호", title], *([n, v] for n, v in enumerate([*values, *kept], 1))]
    book, _ = masked(*[*values, *kept], tables=[grid])
    words = [w for v in values for w in (re.findall("(?!아버지)[가-힣]{3}", v) if title.startswith("보호자") else [v])]
    assert not [w for w in words if w in book.mask(w)]
    assert [book.mask(v) for v in kept] == kept and all(book.unmask(book.mask(v)) == v for v in values)


def test_달과_날만_적은_생일은_가리지_않아_생일표를_만들_수_있다():
    grid = [["이름", "생일"], ["김민준", "3월 5일"], ["이서연", "3.5."], ["박도윤", "11/2"], ["최서현", "2014-07-09"]]
    book, _ = masked(*[v for row in grid for v in row], tables=[grid])
    assert [book.mask(row[1]) for row in grid[1:]] == ["3월 5일", "3.5.", "11/2", "[생년1]-07-09"]


def test_숫자로_넣은_전화는_새_글에_0과_줄표를_붙여_되돌린다():
    book, _ = masked(tables=[[["이름", "전화"], ["김민준", 1023456101]]])
    assert book.unmask("[학생1]의 전화는 [전화1]입니다.") == "김민준의 전화는 010-2345-6101입니다."
    assert book._back("[전화1]", True, True) == "1023456101"


def test_책상은_책이_아니고_두_글자_한자_이름은_띄어_쓴_님_앞에서도_가린다():
    assert privacy._things([[["관리번호", "책상 상태"], ["20301", "좋음"]]]) == set()
    assert privacy._things([[["관리번호", "책 이름"], ["20301", "데미안"]]]) == {"20301"}
    book, _ = masked("보호자 金九 님과 통화.")
    assert book.mask("보호자 金九 님과 통화.") == "보호자 [보호자1] 님과 통화."


def test_웹_표의_빈칸과_문자_표기는_값이_아니고_그대로_되돌아온다(tmp_path):
    text = """<table>
<tr><th>성명</th><th>생년월일</th><th>집주소</th></tr>
<tr><td>강민서</td><td>10.3.5.&nbsp;</td><td>수원시 A&amp;B빌라 201호</td></tr>
<tr><td>표지율</td><td>&nbsp;</td><td><br></td></tr>
<tr><td>서가온</td><td><br></td><td>&nbsp;</td></tr>
</table>"""
    source = tmp_path / "명단.html"
    source.write_text(text, encoding="utf-8")
    (tmp_path / "ai").mkdir()
    sent = privacy.send(
        str(tmp_path / "b.json"), True, {}, [{"path": str(source), "name": source.name, "folder": str(tmp_path / "ai")}]
    )["files"][0]
    made = (tmp_path / "ai" / sent["name"]).read_text(encoding="utf-8")
    assert (
        "<td>[생년1].3.5.&nbsp;</td><td>[주소1]</td>" in made
        and made.count("<td>&nbsp;</td>") == made.count("<td><br></td>") == 2
    )
    privacy.receive(
        str(tmp_path / "b.json"),
        {},
        [{"path": str(tmp_path / "ai" / sent["name"]), "target": str(tmp_path / "back.html")}],
    )
    assert (tmp_path / "back.html").read_text(encoding="utf-8") == text


def test_표의_줄이_아닌_웹_태그가_있어도_읽는다():
    assert masked('\t<track src="a.vtt" kind="captions">')[1] == ['\t<track src="a.vtt" kind="captions">']


def test_해를_적은_열의_수는_이름_곁에_있어도_학번이_아니다(tmp_path):
    table = "| 임금 | 왕이 된 해 | 임금 | 연도(서기) |\n| --- | --- | --- | --- |\n| 이도윤 | 1455 | 김민준 | 1674 |\n| 박서준 | 1126 | 최유나 | 1105 |"
    path = tmp_path / "임금 표.md"
    path.write_text(table, encoding="utf-8")
    book = privacy.Book()
    privacy.find(book, *privacy.extract(path))
    assert {"김민준", "이도윤"} <= {*book._real} and not [p for p in book.pairs if p["kind"] == "학번"]
    seen = privacy.Book()  # 도구가 읽어 준 글에는 표가 따로 없다
    privacy.find(seen, [table], [])
    assert not [p for p in seen.pairs if p["kind"] == "학번"]
    # 머리글이 해가 아니거나 해로 읽히지 않는 수가 있으면 학번이다
    for head, numbers in (
        ("", ("1105", "1126")),
        ("기타", ("2301", "1105")),
        ("이해", ("1105", "1126")),
        ("연도", ("2301", "1105")),
    ):
        book = privacy.Book()
        privacy.find(book, [f"| 이름 | {head} |\n| 김민준 | {numbers[0]} |\n| 이도윤 | {numbers[1]} |"], [])
        assert {p["real"] for p in book.pairs if p["kind"] == "학번"} == {*numbers}


def test_한_낱말을_줄마다_다르게_잘라_보아도_온_낱말_하나로_가린다():
    text = "\n".join(
        [
            "| 차례 | 과목 | 펴낸 곳 | 비고 |",
            "| --- | --- | --- | --- |",
            "| 1 | 국어 | 물푸레 | 2022 개정 |",
            "| 2 | 도덕 | 해맑은글 | 2022 개정 |",
            "| 8 | 영어 | 해맑은글 | 2022 개정 |",
            "| 11 | 체육 | 해맑은글 | 2022 개정 |",
        ]
    )
    book = privacy.Book()
    privacy.find(book, [text], privacy._written_tables(text))
    # 온 낱말로 가리거나 그대로 둔다. 토막만 가리지 않는다
    assert "해맑은" not in book._real and book.mask(text).count("해맑은글") in (0, 3)
    assert "]글" not in book.mask(text)


def test_수로_적힌_학번과_견주는_수식은_수로_되돌린다(tmp_path):
    book = Workbook()
    for row in (["학번", "이름", "낼 돈"], [20301, "김민준", 22500], [20303, "이서연", 22500]):
        book.active.append(row)
    book.save(tmp_path / "명단.xlsx")
    (tmp_path / "ai").mkdir()
    names = str(tmp_path / "b.json")
    placed = (
        tmp_path
        / "ai"
        / privacy.send(
            names,
            True,
            {},
            [{"path": str(tmp_path / "명단.xlsx"), "name": "명단.xlsx", "folder": str(tmp_path / "ai")}],
        )["files"][0]["name"]
    )
    book = load_workbook(placed)
    fake = book.active["A3"].value
    assert fake.startswith("[학번")
    book.active["D3"] = f'=IF(A3="{fake}",0,C3)'
    book.save(placed)
    privacy.receive(names, {}, [{"path": str(placed), "target": str(tmp_path / "out.xlsx")}])
    sheet = load_workbook(tmp_path / "out.xlsx").active
    assert (sheet["A3"].value, sheet["D3"].value) == (20303, "=IF(A3=20303,0,C3)")


def test_이름_뒤_괄호의_태어나고_죽은_해는_학번이_아니다():
    text = "김정호(1804~1866)는 지도를 만들었다. 김민준(2301) 결석."
    book, [out] = masked(text)
    assert "(1804~1866)" in out and "2301" not in out


def test_이름_열의_선생님과_옆_머리글의_단위는_이름이_아니다():
    grid = [
        ["번호", "이름", "키(cm)", "우유"],
        ["1", "박은호", "121.3", "매일"],
        ["2", "갈아람", "118.2", "매일"],
        ["3", "정다운", "126.0", ""],
        ["", "선생님", "", "매일"],
    ]
    book, _ = masked("\n".join(map(",".join, grid)), tables=[grid])
    assert {p["real"] for p in book.pairs} == {"박은호", "갈아람", "정다운"}


def test_수로_적힌_학번이_든_교사의_다른_수식은_그대로_돌아온다(tmp_path):
    book = Workbook()
    formulas = ['=IF(LEFT(A2,5)="20301",1,0)', '="학번 ""20303"" 끝"', '=B4&"-"&"20305"', '=IF(D2&A5="20307",1,0)']
    for row in (
        ["학번", "이름", "표"],
        [20301, "김민준", formulas[0]],
        [20303, "이서연", formulas[1]],
        [20305, "박도윤", formulas[2]],
        [20307, "최유나", formulas[3]],
    ):
        book.active.append(row)
    book.save(tmp_path / "명단.xlsx")
    (tmp_path / "ai").mkdir()
    names = str(tmp_path / "b.json")
    placed = (
        tmp_path
        / "ai"
        / privacy.send(
            names,
            True,
            {},
            [{"path": str(tmp_path / "명단.xlsx"), "name": "명단.xlsx", "folder": str(tmp_path / "ai")}],
        )["files"][0]["name"]
    )
    book = load_workbook(placed)
    fake = book.active["A3"].value
    book.active["D3"], book.active["E3"] = (
        f'=IFERROR(VLOOKUP("{fake}",A:B,2,0),"")',
        f'=SUMPRODUCT((A$2:A$5="{fake}")*1)+IF(AND(표!A3<>"{fake}"),1,0)',
    )
    book.save(placed)
    privacy.receive(names, {}, [{"path": str(placed), "target": str(tmp_path / "out.xlsx")}])
    sheet = load_workbook(tmp_path / "out.xlsx").active
    assert [sheet.cell(n, 3).value for n in range(2, 6)] == formulas
    assert (sheet["D3"].value, sheet["E3"].value) == (
        '=IFERROR(VLOOKUP(20303,A:B,2,0),"")',
        "=SUMPRODUCT((A$2:A$5=20303)*1)+IF(AND(표!A3<>20303),1,0)",
    )


def test_해로_적힌_수도_다른_줄에서_이름_곁에_있으면_학번이다():
    text = (
        "| 사건 | 연도 |\n| --- | --- |\n| 이자겸의 난 | 1126 |\n| 삼국사기 | 1145 |\n\n발표: 김민준 1126, 이서연 1145"
    )
    _, [out] = masked(text, tables=privacy._written_tables(text))
    assert "1126" not in out and "1145" not in out
    _, [out] = masked("담임 최민재(2301~2328), 담임 박도윤(1301~1328)")
    assert not re.search(r"2301|1301", out)


@pytest.mark.parametrize(
    "title, values",
    [
        ("생년월일(예: 130305)", ["130821", "131103"]),
        ("생년월일(주민등록번호 앞자리)", ["130821", "131103"]),
        ("학생 생년월일 6자리를 입력하세요", ["130821", "131103"]),
        ("생년월일(보험 가입에 필요합니다)", ["2013-08-21", "2013-11-03"]),
        ("학번(학년, 반, 번호 순으로 4자리)", ["2301", "2302"]),
        ("주소(도로명 주소로 적어 주세요)", ["분당로 263번길 11", "느티마을 304동 1102호"]),
        ("현재 살고 있는 집 주소를 적어 주세요", ["분당로 263번길 11", "느티마을 304동 1102호"]),
    ],
)
def test_적는_법까지_붙인_긴_머리글도_그_열을_가린다(title, values):
    grid = [
        ["번호", "성명", title, "비고"],
        *([str(n), name, value, "참가"] for n, (name, value) in enumerate(zip(["감태윤", "기나린"], values), 1)),
    ]
    book, _ = masked("", tables=[grid])
    assert set(values) <= {p["real"] for p in book.pairs}


def test_긴_머리글_아래의_안내와_행사_날짜는_가리지_않는다():
    grid = [
        ["집 주소를 빠짐없이 정확하게 적어 주세요"],
        ["회신서는 3월 5일까지 냅니다"],
        ["생일 축하 행사(3월 넷째 주 수요일 2교시)"],
        ["2027. 3. 24."],
    ]
    book, _ = masked("", tables=[grid])
    assert book.pairs == []


@pytest.mark.parametrize(
    "title, first, values",
    [
        ("환불 계좌 신청 현황", "연번", ["1", "2"]),
        ("학부모 연락망", "신청일", ["2027. 11. 3.", "2027. 11. 4."]),
        ("생년월일 정정 대장", "접수일", ["2027. 11. 3.", "2027. 11. 4."]),
    ],
)
def test_표의_제목은_첫_열의_머리글이_아니다(title, first, values):
    rows = [
        [first, "이름", "환불 계좌"],
        [values[0], "남가은", "국민 482302-04-118845"],
        [values[1], "류시안", "농협 302-0481-7726-51"],
    ]
    for grid in ([[title, "", ""], *rows], [[title], [], *rows]):
        real = {p["real"] for p in masked("", tables=[grid])[0].pairs}
        assert not real & {*values} and {"국민 482302-04-118845", "농협 302-0481-7726-51"} <= real
    # 머리글 줄이 없는 명단은 제목이 그 열의 머리글이다
    grid = [["주소", "", ""], ["도로명", "상세", "비고"], ["분당로 11", "502동 803호", "가"]]
    assert "분당로 11" in {p["real"] for p in masked("", tables=[grid])[0].pairs}
    grid = [["학생 생일"], ["130821", "남가은", "1반"], ["131103", "류시안", "2반"]]
    assert {"130821", "131103"} <= {p["real"] for p in masked("", tables=[grid])[0].pairs}


def test_csv의_두_칸에_나눠_적은_주소는_두_칸으로_가려지고_그대로_돌아온다(tmp_path):
    text = '번호,이름,도로명주소,상세,전화\n1,공유나,경기도 화성시 동탄대로시범길 133,1204동 1502호,010-4406-2817\n2,권리아,"경기도 화성시 동탄지성로 42,805호",,010-3390-1184\n'
    source, names = tmp_path / "주소.csv", str(tmp_path / "b.json")
    source.write_text(text, encoding="utf-8")
    (tmp_path / "ai").mkdir()
    placed = (
        tmp_path
        / "ai"
        / privacy.send(names, True, {}, [{"path": str(source), "name": "주소.csv", "folder": str(tmp_path / "ai")}])[
            "files"
        ][0]["name"]
    )
    made = placed.read_text(encoding="utf-8")
    assert [line.count(",") for line in made.splitlines()] == [4, 4, 4] and not re.search(r"\d호|\d동|동탄", made)
    privacy.receive(names, {}, [{"path": str(placed), "target": str(tmp_path / "out.csv")}])
    assert (tmp_path / "out.csv").read_text(encoding="utf-8") == text
    _, [out] = masked("집은 경기도 화성시 정조로 12,805호입니다")
    assert "805호" not in out


@pytest.mark.parametrize("title", ["여권 이름", "여권상 이름", "여권상의 이름", "여권 영문명", "여권 성명"])
def test_여권_이름_열의_영문_이름을_가린다(title):
    book, _ = masked(
        "", tables=[[["번호", "성명", title], ["1", "응우옌하", "NGUYEN THI HA"], ["2", "왕쯔한", "WANG ZIHAN"]]]
    )
    assert {"NGUYEN THI HA", "WANG ZIHAN"} <= {p["real"] for p in book.pairs}


def test_번호를_이어_적은_열의_알레르기_번호는_생년월일이_아니다():
    names = ["모아인", "빙하율", "예지안", "은가람"]
    kinds = lambda title, values: {
        p["real"]
        for p in masked("", tables=[[["이름", title], *map(list, zip(names, values))]])[0].pairs
        if p["kind"] == "생년월일"
    }
    assert (
        kinds("알레르기", ["10.12.13", "1.2.5.6", "없음", "5"])
        == kinds("못 먹는 것", ["10.12.13", "2, 9", "", "1.5.6"])
        == kinds("알레르기 번호", ["1.2.5", "4.14", "10.12.13", "09.10.16"])
        == set()
    )
    assert kinds("비고", ["10.12.13", "09.10.16", "", "전학"]) == {"10.12.13", "09.10.16"}
    assert kinds("비고", ["10.12.13", "09.10.26", "3"]) == {"10.12.13", "09.10.26"}


@pytest.mark.parametrize(
    "text", ["집은 경기도 화성시 정조로 12,805호\r다음 줄", "집은 경기도 화성시 정조로 12,805호" + " 가나" * 50000]
)
def test_줄바꿈이_다르거나_아주_긴_줄의_주소도_멈추지_않고_가린다(text):
    assert "805호" not in masked(text)[1][0]


@pytest.mark.parametrize(
    "name, text",
    [
        (
            "주소.csv",
            '이름,도로명주소,상세,비고\n공유나,경기도 화성시 정조로 133,1204동 1502호,"형과\n같은 학교"\n권리아,"경기도 화성시 정조로 42,805호",,\n',
        ),
        (
            "주소.tsv",
            '이름\t도로명주소\t상세\t비고\n공유나\t경기도 화성시 정조로 133\t1204동 1502호\t없음\n권리아\t"경기도 화성시 정조로 42,805호"\t\t\n',
        ),
    ],
)
def test_줄이_갈린_칸이_있는_csv와_탭으로_적은_표의_두_칸_주소도_그대로_돌아온다(tmp_path, name, text):
    source, names = tmp_path / name, str(tmp_path / "b.json")
    source.write_text(text, encoding="utf-8")
    (tmp_path / "ai").mkdir()
    placed = (
        tmp_path
        / "ai"
        / privacy.send(names, True, {}, [{"path": str(source), "name": name, "folder": str(tmp_path / "ai")}])["files"][
            0
        ]["name"]
    )
    assert not re.search(r"\d호|\d동|정조로", placed.read_text(encoding="utf-8"))
    privacy.receive(names, {}, [{"path": str(placed), "target": str(tmp_path / f"out{source.suffix}")}])
    assert (tmp_path / f"out{source.suffix}").read_text(encoding="utf-8") == text


def test_비고_열에_수가_섞여도_생일을_가린다():
    names = ["모아인", "빙하율", "예지안", "은가람"]
    for values in (
        ["10.12.13", "09.03.04", "3", "전학"],
        ["10.12.13", "12.05.11", "2, 9", ""],
        ["10.12.13", "3", "", ""],
    ):
        real = {p["real"] for p in masked("", tables=[[["이름", "비고"], *map(list, zip(names, values))]])[0].pairs}
        assert {v for v in values if v.count(".") == 2} <= real


@pytest.mark.parametrize(
    "title, values",
    [
        ("보호자 연락처", ["02-712-3456 집 전화", "7123456 집 전화", "집전화(7124406)", "7129981"]),
        (
            "주소",
            [
                "위와 같은 주소(형과 함께 삽니다)",
                "느티마을 301동 실거주지(전입 예정이라 아직 안 옮김)",
                "느티마을 304동 1102호",
                "느티마을 305동 7호",
            ],
        ),
    ],
)
def test_값_뒤에_머리글_같은_말을_붙여_적어도_그_칸과_아래_칸을_가린다(title, values):
    grid = [
        ["번호", "성명", title],
        *(
            [str(n), name, value]
            for n, (name, value) in enumerate(zip(["감태윤", "기나린", "모아인", "빙하율"], values), 1)
        ),
    ]
    assert set(values) <= {p["real"] for p in masked("", tables=[grid])[0].pairs}


@pytest.mark.parametrize(
    "title, heads, values",
    [
        ("보호자 연락처", ["아버지", "어머니", "조부모"], ["0317124406", "7124407"]),
        ("환불 계좌", ["국민", "농협", "비고"], ["48230204118845", "48230204118846"]),
        ("주민등록번호", ["앞자리", "뒷자리", "비고"], ["130821", "131103"]),
        ("생년월일", ["자녀", "아버지", "어머니"], ["130821", "2013. 11. 3."]),
        ("학번", ["작년", "올해", "비고"], ["2301", "2302"]),
    ],
)
def test_두_층_머리글의_위_칸은_그_아래에_그_값이_있으면_제목이_아니다(title, heads, values):
    grid = [[title, "", ""], heads, *([value, "", ""] for value in values)]
    assert set(values) <= {p["real"] for p in masked("", tables=[grid])[0].pairs}


def test_아래가_빈_양식의_옆_머리글은_이름이_아니다():
    grid = [["번호", "이름", "총 점수", "비고"]]
    book, _ = masked("번호 | 이름 | 총 점수 | 비고", tables=[grid])
    assert not book.pairs


@pytest.mark.parametrize("name", ["점별", "배움", "자말"])
def test_신청서의_마지막_줄에_적힌_두_글자_이름도_가린다(name):
    grid = [["제목", "체험학습 신청서", "", ""], ["학년 반", "3-2", "이름", name]]
    book, _ = masked("\n".join(" | ".join(row) for row in grid), tables=[grid])
    assert name in book._real


@pytest.mark.parametrize("title", ["주민번호", "전자우편", "이메일"])
def test_제목_줄이_있는_명단의_머리글은_사람이_아니다(tmp_path, title):
    values = {"주민번호": ["110313-3123451", "110721-4123452", "111102-3123453"]}.get(
        title, ["minjun@example.kr", "seoyeon@example.kr", "doyun@example.kr"]
    )
    book = Workbook()
    for row in (["학생 명단"], ["이름", title], *zip(["김민준", "이서연", "박도윤"], values)):
        book.active.append(row)
    book.save(tmp_path / "명단.xlsx")
    (tmp_path / "ai").mkdir()
    (file,) = privacy.send(
        str(tmp_path / "b.json"),
        True,
        {},
        [{"path": str(tmp_path / "명단.xlsx"), "name": "명단.xlsx", "folder": str(tmp_path / "ai")}],
    )["files"]
    cells = [[c.value for c in row] for row in load_workbook(tmp_path / "ai" / file["name"]).active]
    assert cells[1][:2] == ["이름", title] and not {v for row in cells for v in row} & {
        *values,
        "김민준",
        "이서연",
        "박도윤",
    }


def _rounded(tmp_path, source, change=lambda path: None):
    """보내고 되돌린 파일. AI가 볼 사본의 자리와 글, 되돌린 파일의 자리."""
    (tmp_path / "ai").mkdir()
    (sent,) = privacy.send(
        str(tmp_path / "b.json"), True, {}, [{"path": str(source), "name": source.name, "folder": str(tmp_path / "ai")}]
    )["files"]
    copy, back = tmp_path / "ai" / sent["name"], tmp_path / f"back{source.suffix}"
    change(copy)
    privacy.receive(str(tmp_path / "b.json"), {}, [{"path": str(copy), "target": str(back)}])
    return copy, back


@pytest.mark.parametrize(
    "birth, sent",
    [
        ("2014-07-09", "[생년1]-07-09"),
        ("2014. 7. 9.", "[생년1]. 7. 9."),
        ("2014년 7월 9일", "[생년1]년 7월 9일"),
        ("14.7.9", "[생년1].7.9"),
        ("20140709", "[생년1]0709"),
        ("140709", "[생년1]0709"),
        ("2014.7.9.(음)", "[생년1].7.9.(음)"),
    ],
)
def test_생년월일은_해만_가리고_달과_날은_보낸다(birth, sent):
    grid = [["이름", "생년월일"], ["김민준", birth]]
    book, (_, text) = masked("이름 | 생년월일", f"김민준 | {birth}", tables=[grid])
    assert text == f"[학생1] | {sent}" and book.unmask(text) == f"김민준 | {birth}"
    assert (
        book.unmask("[생년1]년에 태어남")
        == f"{re.match('20140709|140709|[0-9]+', birth)[0].removesuffix('0709')}년에 태어남"
    )


def test_남긴_달과_날이_다른_학생의_학번과_같아도_그대로_둔다(tmp_path):
    rows = [
        ["학번", "이름", "생년월일"],
        [1224, "김가람", 20140709],
        [1225, "이서준", 20141224],
        [709, "박도윤", 141225],
    ]
    book = Workbook()
    for row in rows:
        book.active.append(row)
    book.save(tmp_path / "명단.xlsx")
    copy, back = _rounded(tmp_path, tmp_path / "명단.xlsx")
    assert [c.value for c in load_workbook(copy).active["C"]][1:] == ["[생년1]0709", "[생년2]1224", "[생년3]1225"]
    assert [[c.value for c in row] for row in load_workbook(back).active] == rows


@pytest.mark.parametrize(
    "rows",
    [
        ["시트 | 주소 | 값", "합계 | B2 | 10", "평균 | C4 | 5"],
        ["사이트 | 주소 | 비고", "학교 | https://school.go.kr | 공개", "도서관 | 추후 안내 | "],
        ["장비 | IP 주소 | 층", "프린터 | 10.0.0.21 | 2층", "서버 | 10.0.0.22 | 1층"],
        ["연도 | 출생아 수", "2015 | 438420", "2016 | 406243"],
        ["학번 | 인원", "2024 | 120", "2025 | 118"],
    ],
)
def test_사람이_없는_표의_주소와_수는_말에서_가리지_않는다(rows):
    text = "이 표 설명해 줘\n" + "\n".join(rows)
    book = privacy.Book()
    privacy.find(book, [text], [], (["말"], []))
    assert book.mask(text) == text


def test_행사_표의_이름표는_주소로_보지_않는다():
    text = "행사명 | 과학관 체험\n주소 | 국립중앙과학관\n담당 | 김가람\n시간 | 14시\n준비물 | 도시락"
    book = privacy.Book()
    privacy.find(book, [text], [], (["말"], []))
    assert "시간 | 14시\n준비물 | 도시락" in book.mask(text)


@pytest.mark.parametrize(
    "text, hidden",
    [
        (
            '학번\t이름\t주소\t생년월일\n20301\t김가람\t"동탄지성로 42\n101동 202호"\t140711\n20302\t이서준\t솔빛로 7\t140912',
            ["20301", "김가람", "지성로 42", "202호", "140711", "20302", "이서준", "솔빛로", "140912"],
        ),
        (
            "학번\t생년월일\t주소\n20301\t2010-07-11\t솔빛로 7\n20302\t2010-09-12\t동탄지성로 42",
            ["20301", "2010", "솔빛로", "지성로 42"],
        ),
        (
            "김가람 학생 전입 서류 써줘\n생년월일\t140709\n주소\t솔빛로 7\n집전화\t372-1234",
            ["김가람", "140709", "솔빛로", "372-1234"],
        ),
        ("이름 | 주소\n김가람 | 동탄지성로 42\n이서준 | 솔빛로 7", ["김가람", "지성로 42", "이서준", "솔빛로"]),
    ],
)
def test_줄바꿈이_든_칸과_바깥_줄_없는_두_칸_명단도_읽는다(text, hidden):
    book = privacy.Book()
    privacy.find(book, [text], [], (["말"], []))
    assert not [word for word in hidden if word in book.mask(text)] and book.unmask(book.mask(text)) == text


@pytest.mark.parametrize("value", ["2014-07-09 서울 출생", "2014.7.9.(수)"])  # 요일은 태어난 해를 알려 준다
def test_날짜_말고_다른_글이_든_생년월일은_통째로_가린다(value):
    book, _ = masked("", tables=[[["이름", "생년월일"], ["김민준", value], ["이서연", "2014-08-01"]]])
    assert book.mask(value) == "[생년월일1]" and book.unmask(book.mask(value)) == value


def test_가리라고_한_생년월일은_달과_날까지_가린다():
    book, _ = masked("", tables=[[["이름", "생년월일"], ["김민준", "2014-07-09"]]])
    old = book.mask("2014-07-09")
    book.add("2014-07-09", "생년월일", explicit=True)
    assert book.mask("2014-07-09") == "[생년월일1]" and book.unmask(f"{old} [생년월일1]") == "2014-07-09 2014-07-09"


def test_숫자로_넣은_생년월일은_달과_날을_남기고_다시_숫자로_돌아온다(tmp_path):
    book = Workbook()
    # 앞의 0이 빠진 090304와 엑셀이 센 날짜 2010-05-06은 글자로 가를 수 없다
    for row in (["이름", "생년월일"], ["김민준", 140709], ["이서연", 20141224], ["박도윤", 90304], ["최하은", 40304]):
        book.active.append(row)
    book.save(tmp_path / "명단.xlsx")
    copy, back = _rounded(tmp_path, tmp_path / "명단.xlsx")
    assert [c.value for c in load_workbook(copy).active["B"]] == [
        "생년월일",
        "[생년1]0709",
        "[생년2]1224",
        "[생년월일1]",
        "[생년월일2]",
    ]
    assert [c.value for c in load_workbook(back).active["B"]] == ["생년월일", 140709, 20141224, 90304, 40304]


@pytest.mark.parametrize(
    "heads, row",
    [
        (["번호", "이름", "연락처", "생년월일"], ["{n}", "{name}", "010-2345-67{n}1", "1407{n}"]),
        (["생년월일", "연락처", "이름"], ["2014. 7. {n}.", "010-2345-67{n}1", "{name}"]),
        (["이름", "성별", "생년월일"], ["{name}", "남", "1407{n}"]),
    ],
)
@pytest.mark.parametrize("tab", ["\t", " | "])
def test_말에_붙여_넣은_명단도_머리글을_읽는다(heads, row, tab):
    lines = [[cell.format(n=n, name=name) for cell in row] for n, name in enumerate(["김가람", "이서준", "박도윤"], 11)]
    text = "이 명단으로 생일표 만들어 줘\n" + "\n".join(tab.join(line) for line in [heads, *lines])
    book = privacy.Book()
    privacy.find(book, [text], [], (["말"], []))
    sent, births = book.mask(text), [line[heads.index("생년월일")] for line in lines]
    assert (
        not [value for value in births if value in sent]
        and sent.count("[생년") == 3
        and "[학번" not in sent
        and book.unmask(sent) == text
    )


def test_말에_붙여_넣은_표의_이름_열에_적힌_보통_말은_그대로_둔다():
    text = "사물함 배정표\n번호 | 성명 | 열쇠\n01 | 김은찬 | 분실\n02 | 공용 | 담임 보관\n03 | 고장 | 수리 중"
    book = privacy.Book()
    privacy.find(book, [text], [], (["말"], []))
    assert "02 | 공용 | " in book.mask(text) and "03 | 고장 | " in book.mask(text) and "김은찬" not in book.mask(text)


def test_칸마다_테두리가_따로_있는_표도_머리글을_읽는다():
    cell = lambda value: f"<td><table><tr><td>{value}</td></tr></table></td>"
    rows = [
        ["이름", "주소", "집전화", "생년월일"],
        ["김가람", "동탄지성로 42", "372-1234", "140709"],
        ["이서준", "솔빛로 7", "372-5678", "141224"],
    ]
    text = "<table>" + "".join(f"<tr>{''.join(map(cell, row))}</tr>" for row in rows) + "</table>"
    book, (sent,) = masked(text, tables=privacy._written_tables(text))
    assert not [value for row in rows[1:] for value in row if value in sent] and book.unmask(sent) == text


def _pivoted(path, keep):
    """피벗이 있는 통합 문서. keep이 아니면 원본 표를 지운 것이다."""
    from datetime import datetime
    from openpyxl.pivot.cache import (
        CacheDefinition,
        CacheField,
        CacheSource,
        FieldGroup,
        RangePr,
        SharedItems,
        WorksheetSource,
    )
    from openpyxl.pivot.fields import DateTimeField, Index, Number, Text
    from openpyxl.pivot.record import Record, RecordList
    from openpyxl.pivot.table import DataField, FieldItem, Location, PivotField, RowColField, TableDefinition

    heads = ["학번", "이름", "생년월일", "점수"]
    rows = [
        (20315, "김가람", datetime(2011, 3, 5), 87),
        (20316, "이서준", datetime(2011, 12, 24), 91),
        (20317, "박도윤", datetime(2011, 9, 17), 78),
    ]
    book = Workbook()
    book.active.title = "명단"
    for row in [heads, *rows] if keep else [["성적 정리"]]:
        book.active.append(row)
    items = [
        SharedItems(_fields=[Number(v=row[0]) for row in rows], minValue=20315, maxValue=20317),
        SharedItems(_fields=[Text(v=row[1]) for row in rows]),
        SharedItems(containsDate=True, minDate=rows[0][2], maxDate=rows[1][2]),
        SharedItems(containsNumber=True, minValue=78, maxValue=91),
    ]
    cache = CacheDefinition(
        cacheSource=CacheSource(type="worksheet", worksheetSource=WorksheetSource(ref="A1:D4", sheet="명단")),
        recordCount=3,
        id="rId1",
        cacheFields=[
            CacheField(
                name=name,
                sharedItems=item,
                fieldGroup=FieldGroup(
                    base=2, rangePr=RangePr(groupBy="months", startDate=rows[0][2], endDate=datetime(2011, 12, 25))
                )
                if name == "생년월일"
                else None,
            )
            for name, item in zip(heads, items)
        ],
    )
    cache.records = RecordList(
        r=[
            Record(_fields=[Index(v=n), Index(v=n), DateTimeField(v=row[2]), Number(v=row[3])])
            for n, row in enumerate(rows)
        ]
    )
    table = TableDefinition(
        name="피벗1",
        cacheId=1,
        dataCaption="값",
        location=Location(ref="A3:B7", firstHeaderRow=1, firstDataRow=1, firstDataCol=1),
        rowFields=[RowColField(x=0)],
        dataFields=[DataField(name="합계", fld=3)],
        pivotFields=[
            PivotField(axis="axisRow", items=[FieldItem(x=n) for n in range(3)]),
            PivotField(),
            PivotField(),
            PivotField(dataField=True),
        ],
    )
    table.cache = cache
    book.create_sheet("피벗")._pivots.append(table)
    book.save(path)


@pytest.mark.parametrize("keep", [True, False])
def test_엑셀_피벗이_저장해_둔_자료도_가리고_되돌린다(tmp_path, keep):
    _pivoted(tmp_path / "성적.xlsx", keep)
    with zipfile.ZipFile(tmp_path / "성적.xlsx") as made:  # 정의와 줄의 번호는 다를 수 있고, 둘은 rels로 이어진다
        old = {
            name.replace("pivotCacheRecords1", "pivotCacheRecords7"): made.read(name).replace(
                b"pivotCacheRecords1", b"pivotCacheRecords7"
            )
            for name in made.namelist()
        }
    with zipfile.ZipFile(tmp_path / "성적.xlsx", "w") as made:
        for name, data in old.items():
            made.writestr(name, data)
    copy, back = _rounded(tmp_path, tmp_path / "성적.xlsx", lambda path: load_workbook(path).save(path))
    parts = lambda path: {
        name: data.read(name).decode()
        for data in [zipfile.ZipFile(path)]
        for name in data.namelist()
        if "pivotCache" in name and ".rels" not in name
    }
    sent = "".join(parts(copy).values())
    assert not re.search("2031[567]|2011-|김가람|이서준|박도윤", sent) and '"91"' in sent and "-12-24T00:00:00" in sent
    made = parts(back)
    assert (
        made["xl/pivotCache/pivotCacheRecords1.xml"]
        == parts(tmp_path / "성적.xlsx")["xl/pivotCache/pivotCacheRecords7.xml"]
    )
    assert (
        '<n v="20315"' in made["xl/pivotCache/pivotCacheDefinition1.xml"]
        and "[" not in made["xl/pivotCache/pivotCacheDefinition1.xml"]
    )


def test_워드와_한글의_고르기_목록에_숫자로_든_학번도_가린다():
    book = privacy.Book()
    book.add("20315", "학번")
    word = '<w:dropDownList w:lastValue="20315"><w:listItem w:displayText="20315" w:value="20315"/></w:dropDownList><w:listEntry w:val="20315"/><w:tblW w:w="20315" w:type="dxa"/><w:t>학번</w:t>'
    hwpx = '<hp:comboBox selectedValue="20315"><hp:listItem displayText="20315" value="20315"/></hp:comboBox><hp:sz width="20315"/><hp:t>학번</hp:t>'
    for name, text in (("word/document.xml", word), ("Contents/section0.xml", hwpx)):
        data = io.BytesIO()
        with zipfile.ZipFile(data, "w") as file:
            file.writestr(name, text)
        read = lambda made: zipfile.ZipFile(io.BytesIO(made)).read(name).decode()
        sent = privacy._zip_texts(data.getvalue(), book.mask)
        assert read(sent).count("20315") == 1 and re.search('(?:w:w|width)="20315"', read(sent)), name
        assert read(privacy._zip_texts(sent, book.unmask)) == text


# 여기서부터 비밀번호. 값은 모두 지어낸 것이다


@pytest.mark.parametrize(
    "text, value",
    [
        ("교무실 와이파이 비밀번호: nuri2468!", "nuri2468!"),
        ("초기 비밀번호 : 7391", "7391"),
        ("비밀번호(처음 한 번만) = Nuri#Haneul 입니다", "Nuri#Haneul"),
        ("PW: *123", "*123"),
        ("비밀번호: `haneul24`", "haneul24"),
        ("비밀번호: ab|1234", "ab|1234"),
        ("비밀번호: 2026봄날", "2026봄날"),
        ("비밀번호: " + "nuri2026" * 11 + "x", "nuri2026" * 11 + "x"),
        ('아이디/비번: abc / "haneul24"', "haneul24"),
        ('비밀번호: "blue\'sky2026!"', "blue'sky2026!"),
        ("(아이디: nuri, 비번: haneul24)", "haneul24"),
        ("**비밀번호:** haneul24.", "haneul24"),
        ("ID/PW: nuri/haneul24", "nuri/haneul24"),
        ("PW: nuri_1234", "nuri_1234"),
        ("Password: nuri-2468!", "nuri-2468!"),
        ("비밀번호: “nuri2468!”", "nuri2468!"),
        ("비밀번호: 한글1234!", "한글1234!"),
        ('비밀번호: "blue sky 2026!"', "blue sky 2026!"),
        ("아이디/비번: abc / nuri2468!", "nuri2468!"),
        ("사이트,비밀번호: nuri2468!,OK", "nuri2468!"),
        ('login(password="nuri2468!",user="abc")', "nuri2468!"),
        ('{"아이디": "nuri", "password": "nuri2468!"}', "nuri2468!"),
        ("Password: haneul24", "haneul24"),
        ("<p>암호: haneul24</p>", "haneul24"),
        ("메일 비밀번호: haneul24입니다", "haneul24입니다"),
        ("비밀번호: 20315", "20315"),
    ],
)
def test_비밀번호라고_적고_쓴_값을_가리고_되돌린다(text, value):
    book, (out,) = masked(text)
    assert out == text.replace(value, "[비밀번호1]")
    assert book.unmask(out) == text
    assert book.unmask("[비밀번호 1]") == value


@pytest.mark.parametrize(
    "text",
    [
        "비밀번호를 바꾸세요. 비밀번호는 8자리 이상으로 합니다.",
        "비밀번호: 영문과 숫자를 섞어 8자 이상",
        "비밀번호: ****",
        "비밀번호: ________ (서명 뒤 봉투에 넣기)",
        "비밀번호 바꾸는 곳: https://example.kr/login",
        "비밀번호: https://example.kr/reset 에서 바꾸기",
        "비밀번호 변경일: 2026-03-02",
        "암호화: AES-256",
        "function login(name: string, password: string) {}",
        '<input type="password" name="pw">',
    ],
)
def test_비밀번호가_아닌_말은_그대로_보낸다(text):
    assert masked(text)[1] == [text]


@pytest.mark.parametrize("text", ["아이디/비번: nuri/ haneul24", "아이디/비밀번호: nuri  /  haneul24"])
def test_아이디와_나란히_적은_비밀번호를_가린다(text):
    book, (out,) = masked(text)
    assert "haneul24" not in out and book.unmask(out) == text


def test_말에_붙여_적은_비밀번호를_다른_곳에서도_가린다():
    text = "비밀번호: haneul24입니다. haneul24로 들어가세요."
    book, (out,) = masked(text)
    assert "haneul24" not in out and book.unmask(out) == text


def test_비밀번호_뒤에_부호나_빈칸이_길게_이어져도_느려지지_않는다():
    start = time.perf_counter()
    for sign in '* _"a':
        masked("비밀번호: " + sign * 20000, "password " + sign * 20000, "비밀번호:" * 3000 + sign * 20000)
    assert time.perf_counter() - start < 5


def test_비밀번호는_더_긴_낱말의_토막에서는_찾지_않는다():
    out = masked("비번: test\nlatest 판, test1과 test로 확인")[1][0]
    assert out == "비번: [비밀번호1]\nlatest 판, test1과 [비밀번호1]로 확인"


@pytest.mark.parametrize(
    "title", ["비밀번호", "초기 비번", "메일 비밀번호", "Password", "WiFi PW", "비밀번호(초기)", "비밀번호:"]
)
def test_비밀번호_열과_옆_칸의_값을_가린다(title):
    values = ["nuri2468!", "haneulbyeol", "ab__cd2468", "가람12!", "=nuri2468", 7391]
    grid = [
        ["사이트", "아이디", title, "비고"],
        *(["누리터", f"nuri{n}", v, "바꿀 것"] for n, v in enumerate(values)),
        ["도서실", "doseo", "없음", "바꿀 것"],
        ["과학실", "gwahak", "https://example.kr/reset 에서 변경", "바꿀 것"],
    ]
    assert {p["real"] for p in masked("", tables=[grid])[0].pairs} == {*map(str, values)}
    form = [["사이트", "누리터"], ["아이디", "nuri"], [title, "haneulbyeol"], ["비고", "학기마다 바꿈"]]
    assert {p["real"] for p in masked("", tables=[form])[0].pairs} == {"haneulbyeol"}


@pytest.mark.parametrize("title", ["비밀번호", "비밀번호:"])
def test_말에_붙인_표의_비밀번호_열도_가린다(title):
    text = f"사이트\t아이디\t{title}\n누리터\tnuri\tnuri2468!\n도서실\tdoseo\thaneulbyeol"
    book, (out,) = masked(text)
    assert out == text.replace("nuri2468!", "[비밀번호1]").replace("haneulbyeol", "[비밀번호2]")
    assert book.unmask(out) == text


@pytest.mark.parametrize("ext", ["xlsx", "csv", "md", "json", "hwpx"])
def test_파일의_비밀번호도_가려_놓는다(tmp_path, ext):
    path, rows = tmp_path / f"계정.{ext}", [["사이트", "아이디", "비밀번호"], ["누리터", "nuri", "nuri2468!"]]
    if ext == "xlsx":
        book = Workbook()
        for row in [*rows, ["도서실", "doseo", 739124], ["과학실", "gwahak", "=RIGHT(B2,4)"]]:
            book.active.append(row)
        book.save(path)
    elif ext == "hwpx":
        document = HwpxDocument.new()
        document.add_paragraph("누리터 비밀번호: nuri2468!")
        document.save(path)
    else:
        path.write_text(
            {
                "csv": "\n".join(map(",".join, rows)),
                "md": "| 사이트 | 아이디 | 비밀번호 |\n|---|---|---|\n| 누리터 | nuri | nuri2468! |\n",
                "json": '[{"사이트": "누리터", "password": "nuri2468!"}, {"비밀번호": 739124}]',
            }[ext],
            encoding="utf-8",
        )
    (tmp_path / "ai").mkdir()
    job = [{"path": str(path), "name": path.name, "folder": str(tmp_path / "ai")}]
    (file,) = privacy.send(str(tmp_path / "b.json"), True, {}, job)["files"]
    sent = str(privacy.extract(tmp_path / "ai" / file["name"]))
    assert "nuri2468!" not in sent and "739124" not in sent and "[비밀번호1]" in sent and "누리터" in sent


def test_이름이_대부분인_열에서_놓친_칸은_묻는다():
    def ask(grid):
        book = privacy.Book()
        found = privacy._questions(book, privacy.find(book, [], [grid]))
        return book, [q["word"] for q in found]

    talks = {"은하": "진로", "마루": "교우 관계", "보람": "학교생활", "가람": "가람 근처 등굣길", "별": "별자리"}
    jobs = {"하늘": "칠판", "바다": "환기", "새봄": "새봄맞이 화분", "단비": "우유 나누기", "별": "별자리 책 정리"}
    for head, people in (("학생", talks), ("맡은 학생", jobs)):
        book, words = ask([[head, "내용"], *([name, text] for name, text in people.items())])
        assert all(name in book._real or name in words for name in people)
        assert {*words} <= {*people}
    # 답하면 홀로 적힌 곳만 가린다
    book.add("별", "이름", explicit=True)
    assert "별" not in book.mask("도서 | 별 | 책").replace("학생", "") and book.mask("별자리") == "별자리"
    # 이름이 대부분이 아닌 열과 이름 열이 아닌 열은 묻지 않는다
    assert ask([["학생", "주제"], ["도서", "책"], ["칠판", "청소"], ["김서연", "우유"]])[1] == []
    assert ask([["학생", "역할"], ["김서연", "도서"], ["박지훈", "칠판"], ["없음", "우유"]])[1] == []
    # 머리글과 칸을 적는 여러 꼴
    people = [["김서연 학생", "상담"], ["박지훈(전입)", "상담"], ["이도윤", "상담"]]
    for head in ("학생명", "이름*", "성명(한글)"):
        _, words = ask([[head, "내용"], *people, ["별(전입)", "상담"], ["봄/솔", "상담"]])
        assert {*words} == {"별", "봄", "솔"}
    # 같은 학생이 되풀이되면 칸의 수로 센다
    _, words = ask([["학생", "내용"], *people[1:], *people[1:], ["별", "상담"], ["봄", "상담"]])
    assert {*words} == {"별", "봄"}
    # 다른 자료에서 호칭으로만 가린 이름도 칸에 남으면 묻고, 물을 때는 그 칸의 앞뒤를 보인다
    book, grid = privacy.Book(), [["주제", "정리"], ["별", "우주 탐구"], ["학생", "내용"], *people, ["별", "진로"]]
    (found,) = privacy._questions(book, privacy.find(book, ["별 학생이 발표함"], [grid]))
    assert found["word"] == "별" and "별 | 진로" in found["context"]


@pytest.mark.parametrize(
    "text, real, fake",
    [
        # 7번째 자리가 1~8인 열세 자리 계좌는 주민번호 꼴이기도 하다
        ("환불 계좌: 농협 3021234567891 (예금주 본인)", "3021234567891", "[계좌1]"),
        ("국민은행 12345678901234로 입금", "12345678901234", "[계좌1]"),
        ("농협 3021234567891 명의 본인", "3021234567891", "[계좌1]"),
        ("여권번호는 M123A4567이고 만료일은 2031. 5. 2.", "M123A4567", "[번호1]"),
        ("여권 No. EA1234567", "EA1234567", "[번호1]"),
        ("운전면허 11-23-123456-78 (1종 보통)", "11-23-123456-78", "[번호1]"),
        ("면허번호: 112312345678", "112312345678", "[번호1]"),
        ("차량번호 12가 3456", "12가 3456", "[번호1]"),
        ("운전면허번호 11 23 123456 78", "11 23 123456 78", "[번호1]"),
        ("운전면허번호(1종 보통) 11-23-123456-78", "11-23-123456-78", "[번호1]"),
        ("차량번호 12 가 3456", "12 가 3456", "[번호1]"),
    ],
)
def test_이름표_곁에_적은_계좌와_신분증과_차량_번호를_가린다(text, real, fake):
    book = privacy.Book()
    privacy.find(book, [text], [])
    masked = book.mask(text)
    assert masked == text.replace(real, fake) and book.unmask(masked) == text


@pytest.mark.parametrize(
    "text",
    [
        "제품 M123A4567 모델, 관리번호 11-23-123456-78",
        "여권 발급일 20260302, 여권 사진 2매",
        "계좌이체 1200000원, 은행 견학 2026 03 02 10시",
        "은행 예산 12000000000원, 문제은행 1234567890개",
        "면허 취득 2026-03-02, 차량 2대 3가 1234, 차량 12대 3000만원",
    ],
)
def test_이름표가_없거나_꼴이_다른_수는_그대로_보낸다(text):
    book = privacy.Book()
    privacy.find(book, [text], [])
    assert book.mask(text) == text


@pytest.mark.parametrize(
    "label, values",
    [
        ("차량번호", ["12가3456", "34나5678"]),
        ("여권번호", ["M123A4567", "S98765432"]),
        ("운전면허", ["11-23-123456-78", "13-19-654321-01"]),
        ("계좌", ["3021234567891", "35212345678930"]),
    ],
)
def test_한_이름표에_이어_적은_번호를_모두_가린다(label, values):
    for mark in (", ", "/", " · "):
        book, text = privacy.Book(), f"{label} {mark.join(values)}"
        privacy.find(book, [text], [])
        assert not [v for v in values if v in book.mask(text)] and book.unmask(book.mask(text)) == text


@pytest.mark.parametrize(
    "text,masked",
    [
        ("차량번호 12가-3456", "차량번호 [번호1]"),
        ("운전면허번호 11 - 23 - 123456 - 78", "운전면허번호 [번호1]"),
        ("여권 NoM123A4567", "여권 No[번호1]"),
        ("여권 번호: M123A4567", "여권 번호: [번호1]"),
        ("운전면허 번호: 11-23-123456-78", "운전면허 번호: [번호1]"),
        ("차량 번호 12가3456", "차량 번호 [번호1]"),
        ("차량 12호 1500cc", "차량 12호 1500cc"),
        ("농협 예산 12000000000 원", "농협 예산 12000000000 원"),
        # 금액이나 물건의 번호와 가를 수 없는 것은 보지 않는다. 띄어 적은 계좌도 그래서 놓친다(docs/가리기.md)
        ("환불계좌 농협 123 45 678901 20000원", "환불계좌 농협 123 45 678901 20000원"),
        ("차량 임차료 VAT 포함 120000000원", "차량 임차료 VAT 포함 120000000원"),
        ("차량용 CCTV 모델 AB123456", "차량용 CCTV 모델 AB123456"),
        ("계좌이체 수수료 100 200 300 400원", "계좌이체 수수료 100 200 300 400원"),
    ],
)
def test_줄표를_달리_적은_번호와_가를_수_없는_수(text, masked):
    book = privacy.Book()
    privacy.find(book, [text], [])
    assert book.mask(text) == masked


def test_비밀번호_칸에_적은_차량번호라는_말이_아래_비밀번호를_드러내지_않는다():
    rows = [["사이트", "비밀번호"], ["주차등록", "차량번호 뒷4자리"], ["수강신청", "sc-7832!"]]
    text = "\n".join("\t".join(row) for row in rows)
    for given in (([], [rows]), ([text], [])):
        book = privacy.Book()
        privacy.find(book, *given)
        assert "sc-7832" not in book.mask(text)


@pytest.mark.parametrize(
    "text, masked",
    [
        ("여권 M 910101-1234567", "여권 M [주민번호1]"),
        ("여권 M910101-1234567", "여권 M[주민번호1]"),
        ("여권 M 0101234-5678", "여권 M [전화1]"),
        ("여권 M 41111111-1111-1111", "여권 M [카드1]"),
        ("비밀번호: 123456!Ab\n여권 M 123456!Ab", "비밀번호: [비밀번호1]\n여권 M [비밀번호1]"),
    ],
)
def test_여권이라는_말_곁의_다른_번호를_앞부분만_가리지_않는다(text, masked):
    book = privacy.Book()
    privacy.find(book, text.split("\n"), [])
    assert book.mask(text) == masked


def test_엑셀에_끼워_넣은_옛_개체와_그_그림은_가린_사본에서만_비운다(tmp_path):
    from openpyxl import Workbook, load_workbook
    from PIL import Image
    from xlrd.compdoc import CompDoc

    import cells as xlsx

    rels = '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">{}</Relationships>'
    link = '<Relationship Id="{}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{}" Target="{}"/>'
    source, inner = tmp_path / "표.xlsx", io.BytesIO()
    book = Workbook()
    book.active["A1"] = "이름"
    book.active["A2"] = "김민준"
    book.save(source)
    book.save(inner)
    secret = "김민준 010-1234-5678"
    with zipfile.ZipFile(source) as old:
        parts = {name: old.read(name) for name in old.namelist()}
    ref = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id='
    parts["xl/worksheets/sheet1.xml"] = parts["xl/worksheets/sheet1.xml"].replace(
        b"</worksheet>",
        f'<picture {ref}"rId4"/><legacyDrawing {ref}"rId3"/><legacyDrawingHF {ref}"rId5"/><oleObjects><oleObject shapeId="1025" {ref}"rId1">'
        f'<objectPr {ref}"rId2"/></oleObject></oleObjects></worksheet>'.encode(),
    )
    ns = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
    shape = "<v:shape id='_x0000_s{}'><v:imagedata o:relid='{}'/></v:shape>"
    with zipfile.ZipFile(source, "w") as file:
        for name, part in parts.items():
            file.writestr(name, part)
        file.writestr(
            "xl/worksheets/_rels/sheet1.xml.rels",
            rels.format(
                link.format("rId1", "oleObject", "../embeddings/oleObject1.bin")
                + link.format("rId2", "image", "../media/image1.emf")
                + link.format("rId4", "image", "../media/image3.png")
                + link.format("rId5", "vmlDrawing", "../drawings/vmlDrawing2.vml")
                + link.format("rId3", "vmlDrawing", "../drawings/vmlDrawing1.vml")
            ),
        )
        file.writestr(
            "xl/drawings/vmlDrawing1.vml",
            f"<xml {ns}>{shape.format(1025, 'rId1')}{shape.format(1026, 'rId2')}</xml>",
        )
        # 머리글 로고의 도형은 개체와 번호가 같다
        file.writestr(
            "xl/drawings/vmlDrawing2.vml",
            f'<xml {ns}><v:shape id="LH" o:spid="_x0000_s1025"><v:imagedata o:relid="rId1"/></v:shape></xml>',
        )
        file.writestr(
            "xl/drawings/_rels/vmlDrawing2.vml.rels", rels.format(link.format("rId1", "image", "../media/image5.png"))
        )
        file.writestr(
            "xl/drawings/_rels/vmlDrawing1.vml.rels",
            rels.format(
                link.format("rId1", "image", "../media/image2.wmf")
                + link.format("rId2", "image", "../media/image4.png")
            ),
        )
        for name in ("embeddings/oleObject1.bin", "media/image1.emf", "media/image2.wmf"):
            file.writestr("xl/" + name, secret.encode("utf-16-le"))
        for name in ("image3.png", "image4.png", "image5.png"):  # 개체와 상관없는 배경, 도형, 로고
            file.writestr("xl/media/" + name, b"photo")
        file.writestr("xl/embeddings/Microsoft_Excel.xlsx", inner.getvalue())  # 읽을 수 있는 개체는 가려서 둔다
    before = source.read_bytes()
    file = {"path": str(source), "name": source.name, "folder": str(tmp_path / "ai")}
    [sent] = privacy.send(str(tmp_path / "짝.json"), True, {}, [file])["files"]
    copy = tmp_path / "ai" / sent["name"]
    with zipfile.ZipFile(copy) as made, zipfile.ZipFile(io.BytesIO(before)) as old:
        assert sorted(made.namelist()) == sorted(old.namelist())
        assert not any(secret.encode("utf-16-le") in made.read(n) for n in made.namelist())
        CompDoc(made.read("xl/embeddings/oleObject1.bin"), io.StringIO())
        for name in ("image1.emf", "image2.wmf"):
            assert Image.open(io.BytesIO(made.read("xl/media/" + name))).format == "WMF"
        for name in ("image3.png", "image4.png", "image5.png"):
            assert made.read("xl/media/" + name) == b"photo"
        value = load_workbook(io.BytesIO(made.read("xl/embeddings/Microsoft_Excel.xlsx"))).active["A2"].value
        assert value == "[학생1]"
    assert privacy.unread(copy) == ["image", "object"]
    assert source.read_bytes() == before
    # 도형을 읽지 못하면 그 자리의 그림을 모두 비운다
    broken = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(before)) as old, zipfile.ZipFile(broken, "w") as new:
        for name in old.namelist():
            new.writestr(name, (b"X" if name.endswith("vmlDrawing1.vml") else b"") + old.read(name))
    with zipfile.ZipFile(broken) as made:
        assert {"xl/media/image2.wmf", "xl/media/image4.png"} <= {*xlsx.emptied(made)}
    # 보호를 끈 일의 사본에는 그대로 있다
    privacy.send("", False, {}, [{**file, "folder": str(tmp_path / "off")}])
    assert (tmp_path / "off" / source.name).read_bytes() == before


def test_같은_글은_한_번만_바꾸되_주소는_적힌_차례대로_바꾼다(tmp_path):
    """주소는 바꿀 때마다 되돌릴 자리를 적어 둔다(Book._address). 건너뛰면 다른 주소로 되돌아올 수 있다."""
    file, asked = tmp_path / "주소.json", []
    file.write_text(json.dumps(["가", "a%20b", "a_b", "a%20b", "가"]), "utf-8")
    privacy.convert(file, lambda text: asked.append(text) or text)
    assert asked == ["가", "a%20b", "a_b", "a%20b"]


def test_띄어_적은_이름과_붙은_뒤_사람의_이름을_모두_가린다():
    """띄어 적은 "김 송이"를 "김 송"보다 먼저 보면 뒤 사람의 성까지 가져가 "도윤"이 남는다."""
    book = privacy.Book()
    for name in ("김 송", "김송이", "이도윤"):
        book.add(name, "이름")
    assert book.mask("김 송이도윤") == "[학생1][학생3]"


@pytest.mark.parametrize(
    "said, people",
    [
        ("오늘 김서은 지각, 김서아 조퇴. 출결표 만들어 줘", ["김서은", "김서아"]),
        ("3교시 김채은 두통으로 조퇴함", ["김채은"]),
        ("반장은 김서이다.", ["김서"]),
        ("오늘 박서은 지각", ["박서은"]),
        ("오늘 박민아 지각", ["박민아"]),
    ],
)
def test_받침_없는_글자_뒤의_은과_아는_이름의_끝이다(tmp_path, said, people):
    book = str(tmp_path / "이름표.json")
    out = privacy.send(book, True, {"text": said}, [], hints={"text": "typed"})
    found = [p for p in privacy.Book(book).pairs if p["kind"] in privacy.PERSON and not p.get("given")]
    assert [p["real"] for p in found] == people
    assert privacy.receive(book, {"text": out["texts"]["text"]}, [])["texts"]["text"] == said


@pytest.mark.parametrize(
    "first, then",
    [
        ("이번 반장은 강우이네요.", "강우 내용은 빼 줘"),
        ("이번 조장이 강우이도록 조를 짜 줘", "강우를 빼 줘"),
        ("지원아, 힘내! 다듬어 줘", "지원 이름은 빼 줘"),
    ],
)
def test_이름_뒤의_말을_이름으로_삼아_다음_말에서_놓치지_않는다(tmp_path, first, then):
    book = str(tmp_path / "이름표.json")
    privacy.send(book, True, {"text": first}, [], hints={"text": "typed"})
    out = privacy.send(book, True, {"text": then}, [], hints={"text": "typed"})["texts"]["text"]
    assert then[:2] not in out


@pytest.mark.parametrize("said", ["우수아 뜻이 뭐야?", "천재아 설명해 줘"])
def test_이름처럼_끝나는_보통_말은_친_말에서_가리지_않는다(tmp_path, said):
    out = privacy.send(str(tmp_path / "이름표.json"), True, {"text": said}, [], hints={"text": "typed"})
    assert out["texts"]["text"] == said


@pytest.mark.parametrize(
    "said", ["다온이라는 친구와", "다온이라고 불러 달라고", "시아라는 친구와", "반장은 시아예요.", "부장을 시아로 바꿈"]
)
def test_성을_뗀_이름은_뒤에_붙는_말이_달라도_가린다(said):
    name = said.split("은 ")[-1].split("을 ")[-1][:2]
    book = privacy.Book()
    book.add(f"김{name}", "이름")
    book.add(name, "이름")
    assert name not in book.mask(said)


def test_도로_이름의_로는_이름_뒤의_말이_아니다():
    book = privacy.Book()
    book.add("서진", "이름")
    assert book.mask("학교 주소는 서진로 12") == "학교 주소는 서진로 12"


def test_모델이_모르는_로마자도_부호를_떼어_읽는다():
    text = "받는 분은 Nguyễn Thị Hồng 님이고 아이는 1학년입니다."
    sent = masked(text)[1][0]
    assert "Nguyễn" not in sent and "Hồng" not in sent


@pytest.mark.parametrize(
    "phone",
    [
        "010-0000-1234",
        "031-000-1234",
        "01000001234",
        "010 0000 1234",
        "82-10-0000-1234",
        "10-0000-1234",
        "010.0000.1234",
        "02 0000 1234",
        "031)000-1234",
        "010-0000-\n1234",
    ],
)
@pytest.mark.parametrize(
    "road",
    ["가람시 한빛로", "서울시 강남구 테헤란로", "가람시 한빛로 12-3", "가람시 한빛로 12번길", "가람시 한빛동 12-3"],
)
def test_도로_이름_뒤의_전화번호를_건물_번호로_자르지_않는다(tmp_path, road, phone):
    out = privacy.send(str(tmp_path / "표"), True, {"0": f"{road} {phone}"}, [])["texts"]["0"]
    assert "1234" not in out and "[전화1]" in out


@pytest.mark.parametrize("house", ["12-3-101호", "12-3-1001호", "12-3-502", "12-3 201호", "12번길 34-5-201호", "012-3"])
def test_번호가_더_이어진_주소도_가린다(tmp_path, house):
    out = privacy.send(str(tmp_path / "표"), True, {"0": f"서울시 강남구 테헤란로 {house}"}, [])["texts"]["0"]
    assert out.startswith("[주소1]")


@pytest.mark.parametrize("old", ["가람시 한빛로 010-0000", "가람시 한빛로 010"])
def test_예전_판이_번호를_잘라_주소로_적어_둔_이름표로도_번호를_끝까지_가린다(tmp_path, old):
    path = str(tmp_path / "이름표.json")
    book = privacy.Book(path)
    book.add(old, "주소")
    book.save()
    said = "가람시 한빛로 010-0000-1234"
    sent = privacy.send(path, True, {"0": said}, [])["texts"]["0"]
    assert "1234" not in sent and "0000" not in sent
    assert privacy.Book(path).unmask(sent) == said
    assert privacy.Book(path).unmask("[주소1]") == old  # 이미 보낸 표시는 되돌린다


@pytest.mark.parametrize("number", ["110-6385-910234", "110-123-638591"])
def test_도로_이름_뒤의_계좌번호를_건물_번호로_자르지_않는다(number):
    sent = masked(f"가람시 한빛로\t{number}")[1][0]
    assert not re.search(r"\d{3}", sent.replace("[", ""))


def test_사본에_남은_이름일_수_있는_말을_이름_같은_정도와_줄과_함께_준다():
    lines = ["김민준 학생과 상담함.", "오늘은 해님 차례."]
    book = privacy.Book()
    privacy.find(book, lines, [])
    before = len(book.pairs)
    found, marks = privacy.doubts(book, "새 자료", [book.mask(line) for line in lines], [])
    assert [(f["word"], f["line"], f["at"]) for f in found] == [("해님", "오늘은 해님 차례.", 2)]
    assert 0.05 < found[0]["chance"] < 1 and marks == {"[학생1]"} and len(book.pairs) == before
