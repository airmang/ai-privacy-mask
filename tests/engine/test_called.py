"""한 글자로 부른 이름을 자리마다 가린다. 이름은 모두 지어낸 것이다."""

import json
from pathlib import Path
import random
import re
import time
import zipfile

import pytest

import called
import privacy


def _send(book, text, names=(), hint="typed"):
    listed = book.with_suffix(".명단")
    listed.write_text(json.dumps({"lists": [{"people": [{"name": n} for n in names]}], "words": []}), encoding="utf-8")
    return privacy.send(str(book), True, {"0": text}, [], roster=str(listed), hints={"0": hint})["texts"]["0"]


def _back(book, text):
    return privacy.Book(str(book)).unmask(text, literal=False)


def test_명단에_있는_학생을_한_글자로_불러도_가리고_그대로_되돌린다(tmp_path):
    text = "솔이가 결석했다. 솔아, 내일은 꼭 오렴.\n발표 순서: 솔, 하람, 도현"
    out = _send(tmp_path / "표", text, ["김솔", "윤하람", "박도현"])
    assert "솔" not in out and len(set(re.findall(r"\[학생이름\d+\]", out.split("\n")[0]))) == 1
    assert _back(tmp_path / "표", out) == text


def test_명단이_없어도_부르는_꼴이면_가린다(tmp_path):
    text = "솔이가 어제 결석했다."
    out = _send(tmp_path / "표", text)
    assert "솔" not in out and _back(tmp_path / "표", out) == text


def test_같은_글자의_학생이_있어도_다른_낱말은_둔다(tmp_path):
    text = "뒷산에 솔이 울창하다.\n길이가 길고 길이는 5cm"
    assert _send(tmp_path / "표", "김솔, 박길, 최종이 왔다.\n" + text, ["김솔", "박길", "최종"]).endswith("\n" + text)


@pytest.mark.xfail(reason="지금 이름 모델이 아직 놓치거나 잘못 보는 말")
def test_종이라는_학생이_있어도_종이는_둔다(tmp_path):
    assert _send(tmp_path / "표", "최종이 왔다.\n종이가 젖었다", ["최종"]).endswith("\n종이가 젖었다")


def test_다른_사람이_더해져도_먼저_보낸_표시는_같은_사람이다(tmp_path):
    """선생님의 성과 학생의 이름이 같은 글자여도 표시 하나가 두 사람을 가리키지 않는다."""
    book, sent = tmp_path / "표", {}
    for text in ("윤하람 선생님이 왔다.", "김윤 학생이 왔다. 윤이가 웃었다.", "한윤 학생도 왔다. 윤이가 울었다."):
        out = _send(book, text)
        assert _back(book, out) == text
        for mark in re.findall(r"\[[^\]]+\]", out):
            sent.setdefault(mark, _back(book, mark))
    assert {mark: _back(book, mark) for mark in sent} == sent
    assert not any("하람" in real for mark, real in sent.items() if mark.startswith("[학생"))


def test_AI가_돌려준_글에서도_같은_줄은_같게_가린다(tmp_path):
    book, text = tmp_path / "표", "발표 순서: 솔, 하람, 도현\n솔이가 결석했다."
    out = _send(book, text, ["김솔", "윤하람", "박도현"])
    assert _send(book, text, ["김솔", "윤하람", "박도현"], "seen") == out


def test_한_글자씩_띄어_적은_말은_이름으로_보지_않는다(tmp_path):
    text = "도 서 관 정 문 공 사"
    assert _send(tmp_path / "표", text, ["김정", "박문"]) == text


@pytest.mark.parametrize("word", ["사과", "문가", "구이", "차이", "고을", "지은", "모이"])
def test_받침과_어긋난_조사로_보이는_낱말은_그대로_돌아온다(tmp_path, word):
    for n, text in enumerate((f"제목 │ {word} 그림 │ 완료", f"{word} 풍경", f"- {word}", f"1조, {word}, 하람")):
        out = _send(tmp_path / str(n), text, ["김사", "박문", "윤구", "최차", "한고", "오지", "정모"])
        assert _back(tmp_path / str(n), out) == text


def test_이를_붙여_부른_이름_옆의_학번도_가린다(tmp_path):
    out = _send(tmp_path / "표", "정이 2217 조퇴")
    assert "2217" not in out and "정" not in out and _back(tmp_path / "표", out) == "정이 2217 조퇴"
    assert "정" not in _send(tmp_path / "표", "정이입니다.")


@pytest.mark.parametrize("hint", ["typed", "seen"])
@pytest.mark.parametrize("letter", "원찬결한솔")
def test_한_번_가린_줄은_뒤에_다시_풀리지_않는다(tmp_path, letter, hint):
    book, first = tmp_path / "표", None
    for text in (f"{letter}이가 조퇴했다.", f"{letter}이네", f"총 4명\n{letter}이네", f"{letter}이네"):
        out = _send(book, text, hint=hint if text == f"{letter}이네" else "typed")
        if first is None and text == f"{letter}이네":
            first = out
    assert out == first or letter not in out


@pytest.mark.parametrize("letter", "결한찬솔")
def test_탭으로_나눈_파일도_줄로_읽을_때와_같게_가린다(tmp_path, letter):
    book = tmp_path / "표"
    _send(book, f"{letter}이가 조퇴했다.")
    for by, ext in (("\t", "tsv"), (",", "csv")):
        path = tmp_path / f"표.{ext}"
        path.write_text(
            "\n".join(by.join(row) for row in (("조퇴", "오세라", "확인"), ("조퇴", f"{letter}이", "확인"))),
            encoding="utf-8",
        )
        folder = tmp_path / ext
        folder.mkdir()
        privacy.send(str(book), True, {}, [{"path": str(path), "name": path.name, "folder": str(folder)}])
        assert letter not in (folder / path.name).read_text(encoding="utf-8")


@pytest.mark.parametrize(
    "pairs, sent, real",
    [
        (
            [
                ("학생", "[학생1]", "김윤", {}),
                ("학생", "[학생이름1]", "윤", {"given": True, "called": True}),
                ("학생", "[학생2]", "한윤", {}),
            ],
            "[학생1] 학생이 왔다. [학생이름1]이가 웃었다.",
            "김윤 학생이 왔다. 윤이가 웃었다.",
        ),
        (
            [("교사", "[교사1]", "김솔", {}), ("교사", "[교사이름1]", "솔", {"given": True, "called": True})],
            "[교사1] 선생님이 왔다. [교사이름1]이가 웃었다.",
            "김솔 선생님이 왔다. 솔이가 웃었다.",
        ),
    ],
)
def test_옛_이름표로_보낸_글은_그대로_돌아온다(tmp_path, pairs, sent, real):
    book = tmp_path / "표"
    book.write_text(json.dumps({"pairs": [{"kind": k, "fake": f, "real": r} | more for k, f, r, more in pairs]}))
    assert _back(book, sent) == real
    letter = pairs[1][2]
    assert letter not in _send(book, f"{letter}이가 결석했다.", hint="seen")
    assert _back(book, sent) == real


def test_같은_글자의_선생님과_학생은_표시가_다르다(tmp_path):
    book, text = tmp_path / "표", "준 선생님과 준이가 왔다."
    _send(book, "박준 학생이 왔다. 준이가 웃었다.")
    out = _send(book, text)
    assert _back(book, out) == text and "[학생이름1] 선생님" not in out


def test_그렇게_부를_학생이_늘면_앞_학생의_표시를_쓰지_않는다(tmp_path):
    book = tmp_path / "표"
    first = _send(book, "김길 학생 명단\n길에게", ["김길"]).split("\n")[1]
    second = _send(book, "한길 학생에게 보낼 편지\n길에게", ["김길", "한길"]).split("\n")[1]
    assert first != second and _back(book, first) == "길에게"


def test_줄바꿈_없는_긴_글도_오래_걸리지_않는다(tmp_path):
    _send(tmp_path / "먼저", "찬이가 노래했다.")
    started = time.perf_counter()
    assert _send(tmp_path / "표", "찬이가 노래했다. " * 400).count("찬") < 8
    assert time.perf_counter() - started < 3


def _roster(tmp_path, *names):
    path = tmp_path / "명단.json"
    path.write_text(json.dumps({"lists": [{"people": [{"name": n} for n in names]}], "words": []}), encoding="utf-8")
    return str(path)


def _attach(book, path, names=()):
    folder = path.parent / ("사본-" + path.name)
    folder.mkdir()
    roster = _roster(path.parent, *names) if names else ""
    privacy.send(str(book), True, {}, [{"path": str(path), "name": path.name, "folder": str(folder)}], roster=roster)
    return folder / path.name


@pytest.mark.parametrize("text", ["정이(1반, 2208)", "린이(미술과, 2208)", "결이(2208)", "정이 (1반, 2208)"])
def test_부른_이름_뒤_괄호_안의_학번도_가린다(tmp_path, text):
    out = _send(tmp_path / "표", text)
    assert "2208" not in out and text[0] not in out and _back(tmp_path / "표", out) == text


@pytest.mark.parametrize("ext, by", [("csv", ","), ("tsv", "\t")])
@pytest.mark.parametrize("letter", "정원결별")
def test_칸_안에서_줄이_바뀌어도_부른_이름을_가린다(tmp_path, ext, by, letter):
    book, path = tmp_path / "표", tmp_path / f"표.{ext}"
    _send(book, f"{letter}이가 결석했다.")
    path.write_text(f'결석{by}최예림{by}확인\n결석{by}"{letter}이\n보충"{by}확인', encoding="utf-8")
    copy = _attach(book, path)
    made = copy.read_text(encoding="utf-8")
    assert f"{letter}이" not in made and "보충" in made and made.count(by) == 4
    assert privacy.Book(str(book)).unmask(made, literal=False) == path.read_text(encoding="utf-8")


def test_여러_일에_남을_글에서_명단의_학생을_한_글자로_부른_것도_찾는다(tmp_path):
    roster = _roster(tmp_path, "김솔", "박길")
    assert privacy.check(["솔이가 결석했다."], roster=roster) == {"found": ["솔"], "bad": [0]}
    assert privacy.check(["길이가 5cm인 막대", "복도 길이 확인"], roster=roster)["bad"] == []
    # 명단의 학생은 전에 있던 말이어도 걸고, 명단에 없는 말은 새로 들어온 것만 건다
    assert privacy.check(["솔이가 결석했다."], ["솔이가 결석했다."], roster)["bad"] == [0]
    assert privacy.check(["정이가 결석했다."])["bad"] == [0]
    assert privacy.check(["정이가 결석했다."], ["정이가 결석했다."])["bad"] == []


def test_양식에서도_한_글자로_부른_이름을_알린다(tmp_path):
    (tmp_path / "양식.txt").write_text("윤이 3215 결석", encoding="utf-8")
    found = privacy.form(str(tmp_path / "양식.txt"), str(tmp_path / "놓은.txt"))["found"]
    assert "3215" in found and "윤" in found


@pytest.mark.parametrize(
    "name, text",
    [
        ("최주", "주이가 연락했다."),
        ("최주", "주이가 결석했다."),
        ("박노", "노이가 전화했다."),
        ("최준", "준이엄마"),
        ("최준", "준이엄마에게 전화해."),
        ("박찬", "찬이엄마가 오셨다."),
        ("박원", "원이 엄마에게 전화해."),
        ("박이", "이이가 전화했다."),
    ],
)
def test_이름에_붙여_부른_이와_가족을_부르는_말은_남기고_그대로_되돌린다(tmp_path, name, text):
    out = _send(tmp_path / "표", text, [name])
    # 모델이 '주이'라는 두 글자 이름으로 보면 '이'까지 가린다. 최주와 다른 학생으로 적히지만, 그 짝을 지우면 진짜 '주이'가 샌다
    assert re.sub(r"\[학생(이름)?\d+\]이?", "◎", out) == "◎" + text[2:]
    assert _back(tmp_path / "표", out) == text


@pytest.mark.parametrize("text", ["사이가 좋다", "차이가 크다", "나이가 많다", "우리 사이는 좋다", "구이를 먹었다"])
def test_받침_없는_글자와_이가_이룬_낱말은_둔다(tmp_path, text):
    assert _send(tmp_path / "표", text, ["김사", "박차", "한나", "오구"]) == text


def test_표에서_정한_것은_보통_글로_옮지_않는다(tmp_path):
    book, table = tmp_path / "표", "측정 | 오세라 | 확인\n측정 | 류보미 | 확인\n측정 | 길이 | 확인"
    _send(book, table, ["박길"])
    assert _send(book, "측정 길이 확인") == "측정 길이 확인"


@pytest.mark.parametrize("word", ["길이", "길"])
def test_풀어_준_말은_다시_가리지_않거나_풀지_못한다고_알린다(tmp_path, word):
    book, table = tmp_path / "표", "담당 | 오세라 | 확인\n담당 | 류보미 | 확인\n담당 | 길이 | 확인"
    first = _send(book, table, ["박길"])
    assert "길" not in first
    out = privacy.send(
        str(book), True, {"0": table}, [], free=[word], roster=_roster(tmp_path, "박길"), hints={"0": "typed"}
    )
    assert word in out["refused"] or "길이" in out["texts"]["0"] and "길이" in _send(book, table, ["박길"])


def test_그렇게_부를_학생이_늘어난_일을_다시_열어도_한_표시만_쓴다(tmp_path):
    book = tmp_path / "표"
    old = [("학생", "[학생1]", "김솔", {}), ("학생", "[학생이름1]", "솔", {"given": True, "called": True})]
    book.write_text(json.dumps({"pairs": [{"kind": k, "fake": f, "real": r} | more for k, f, r, more in old]}))
    first = _send(book, "김솔 학생과 최솔 학생\n솔이가 결석했다.", ["김솔", "최솔"]).split("\n")[1]
    again = _send(book, "솔이가 결석했다.", ["김솔", "최솔"], "seen")
    assert first == again and "[학생이름1]" not in first and _back(book, "[학생이름1]이가") == "솔이가"


def test_명단이_늦게_들어오면_앞에서_둔_줄도_다시_본다(tmp_path):
    book = privacy.Book(str(tmp_path / "표"))
    book.add("김솔", "이름")
    book.call("솔", [])
    book.hear("솔이가 왔다.", {0: book.callers("솔")})
    assert book.mask("솔이가 왔다.") == "솔이가 왔다."
    book.call("솔", ["김솔"])
    assert "솔" not in book.mask("솔이가 왔다.")


def test_긴_표도_줄_수만큼만_걸린다(tmp_path):
    _send(tmp_path / "먼저", "찬이가 노래했다.")
    spent = []
    for rows in (1000, 4000):
        started = time.perf_counter()
        _send(tmp_path / str(rows), "\n".join(f"{n} | 솔 | 출석" for n in range(rows)), ["김솔"])
        spent.append(time.perf_counter() - started)
    assert spent[1] < 7 * spent[0] and spent[1] < 10  # 줄이 네 배면 네 배쯤이어야 한다


def test_이미_놓은_사본에도_뒤늦게_넣은_명단의_학생을_가린다(tmp_path):
    from guard import Guard

    book, source, folder = tmp_path / "표", tmp_path / "상담.txt", tmp_path / "새"
    source.write_text("솔이가 결석했다.\n복도 길이 확인\n정이는 발표했다.", encoding="utf-8")
    privacy.Book(str(book)).save()
    folder.mkdir()
    made = Guard.reapply(
        None,
        str(book),
        [{"path": str(source), "name": source.name, "folder": str(folder / "a")}],
        [],
        _roster(tmp_path, "김솔", "박길"),
    )
    text = (folder / "a" / made["files"][0]["name"]).read_text(encoding="utf-8")
    # 아는 학생만 보고 새 이름은 찾지 않는다
    assert "솔" not in text and text.endswith("이가 결석했다.\n복도 길이 확인\n정이는 발표했다.")


@pytest.mark.athena
def test_넘길_스킬에서도_한_글자로_부른_학생을_바꾼다(tmp_path):
    import share

    book, found = share._book("스킬", {"SKILL.md": "솔이가 결석했다.".encode()}, _roster(tmp_path, "김솔"))
    assert book.mask("솔이가 결석했다.").endswith("이가 결석했다.") and "솔" not in book.mask("솔이가 결석했다.")
    assert found


def test_엑셀의_칸도_가린_대로_다시_검사를_넘는다(tmp_path):
    from openpyxl import Workbook, load_workbook

    file = Workbook()
    for row in (
        ("구분", "학생", "비고"),
        ("결석", "최예림", "확인"),
        ("결석", "정이\n보충", "길이 5cm"),
        ("조퇴", "솔", ""),
    ):
        file.active.append(row)
    file.save(tmp_path / "명부.xlsx")
    book = tmp_path / "표"
    _send(book, "정이가 결석했다.")
    copy = _attach(book, tmp_path / "명부.xlsx", ["김솔"])
    rows = [[v or "" for v in row] for row in load_workbook(copy).active.values]
    assert rows[2][1].endswith("\n보충") and "정" not in rows[2][1] and rows[2][2] == "길이 5cm"
    assert rows[3][1].startswith("[")
    before = copy.read_bytes()
    privacy.again(str(book), [str(copy)])
    assert copy.read_bytes() == before


def test_사본을_따로_검사할_때도_한_글자로_부른_이름을_본다(tmp_path):
    from guard import Guard

    guard = Guard(tmp_path / "집")
    guard.dispatch("initialize", {"protocol": "0.3", "host": {"name": "시험", "version": "1"}})
    guard.dispatch("scope/open", {"scope": "일"})
    guard.dispatch("teach", {"scope": "일", "roster": _roster(tmp_path, "김솔")})
    (tmp_path / "표.csv").write_text('이름,비고\n김솔,결석\n확인,"솔이\n보충"', encoding="utf-8")
    file = {"id": "a", "path": str(tmp_path / "표.csv")}
    guard.dispatch("mask", {"scope": "일", "files": [{**file, "out": str(tmp_path / "사본")}]})
    (made,) = (tmp_path / "사본").iterdir()
    copy = {"id": "a", "path": str(made)}
    assert guard.dispatch("check", {"scope": "일", "files": [copy]})["clean"]
    made.write_text(made.read_text(encoding="utf-8") + "\n확인,솔이가 결석했다.", encoding="utf-8")
    assert not guard.dispatch("check", {"scope": "일", "files": [copy]})["clean"]


def test_받침_없는_글자의_학생이_있어도_두_글자_이름을_지우지_않는다(tmp_path):
    for names in (["최노"], ["최노", "노이"]):
        book = tmp_path / str(len(names))
        out = _send(book, "노이 학생이 결석했다.", names)
        assert "노이" not in out and _back(book, out) == "노이 학생이 결석했다."


def _opened(tmp_path, **teach):
    from guard import Guard

    guard = Guard(tmp_path / "집")
    guard.dispatch("initialize", {"protocol": "0.3", "host": {"name": "시험", "version": "1"}})
    guard.dispatch("scope/open", {"scope": "일"})
    if teach:
        guard.dispatch("teach", {"scope": "일", **teach})
    return lambda does, **p: guard.dispatch(does, {"scope": "일", **p})


def test_다시_가려도_먼저_내준_표시가_다른_사람에게_넘어가지_않는다(tmp_path):
    ask = _opened(tmp_path)
    out = ask("mask", texts={"x": "노이 학생이 왔다."}, hide=["노이"])["texts"]
    ask("teach", roster=_roster(tmp_path, "최노"))
    (tmp_path / "글.txt").write_text(out["x"], encoding="utf-8")
    ask("mask", files=[{"id": "a", "path": str(tmp_path / "글.txt"), "out": str(tmp_path / "사본")}], reapply=True)
    ask("mask", texts={"x": "박하늘 학생이 왔다."}, hide=["박하늘"])
    assert ask("restore", texts=out)["texts"]["x"] == "노이 학생이 왔다."


def test_표의_낱말을_풀어도_그_글자로_부른_학생은_가린다(tmp_path):
    table = "측정 | 오세라 | 확인\n측정 | 김나린 | 확인\n측정 | 길이 | 확인"
    book, listed = tmp_path / "표", tmp_path / "명단"
    listed.write_text(json.dumps({"lists": [{"people": [{"name": "최길"}]}], "words": []}))
    ask = lambda text, **p: privacy.send(str(book), True, {"0": text}, [], roster=str(listed), **p)["texts"]["0"]
    ask(table)
    assert "길이" in ask(table, free=["길이"]) and "길이" not in ask("길이가 결석했다.")


def test_명단에_새로_넣은_학생은_한_글자로_풀어_둔_말도_다시_가린다(tmp_path):
    import roster

    book, listed = tmp_path / "표", tmp_path / "명단"
    privacy.send(str(book), True, {"0": "솔이가 왔다."}, [], free=["솔"])
    listed.write_text(json.dumps({"lists": [{"people": [{"name": "김솔"}]}], "words": []}))
    roster.sweep([str(book)], str(listed))
    assert "솔" not in _send(book, "솔이가 왔다.", ["김솔"])


def test_앞_글에_온전한_이름이_있어도_새로_부른_말을_저장_전에_찾는다():
    assert privacy.check(["김솔 학생\n솔이가 결석했다."], ["김솔 학생"]) == {"found": ["솔"], "bad": [0]}


@pytest.mark.athena
def test_넘길_스킬의_줄이_바뀌는_칸도_바꾼다(tmp_path):
    import share

    (tmp_path / "보기").mkdir()
    (tmp_path / "보기/SKILL.md").write_text("---\nname: sample\ndescription: 보기\n---\n글\n", encoding="utf-8")
    (tmp_path / "보기/a.txt").write_text("정이가 결석했다.", encoding="utf-8")
    (tmp_path / "보기/b.csv").write_text('결석,"정이\n보충",확인', encoding="utf-8")
    seal = share.pack(str(tmp_path / "보기"))["seal"]
    share.pack(str(tmp_path / "보기"), str(tmp_path / "보기.zip"), seal=seal)
    with zipfile.ZipFile(tmp_path / "보기.zip") as box:
        assert "정이" not in box.read("sample/b.csv").decode()


@pytest.mark.parametrize("ext", ["tsv", "xlsx"])
@pytest.mark.parametrize("late", [False, True])
def test_늦게_넣은_명단도_표의_열을_보고_가리고_다시_검사를_넘는다(tmp_path, ext, late):
    from openpyxl import Workbook

    rows = [["담당", "오세라", "확인"], ["담당", "김나린", "확인"], ["담당", " 종이", "확인"], ["단위", "길이", "5cm"]]
    file = tmp_path / f"표.{ext}"
    if ext == "tsv":
        file.write_text("\n".join("\t".join(row) for row in rows), encoding="utf-8")
    else:
        book = Workbook()
        for row in rows:
            book.active.append(row)
        book.save(file)
    ask = _opened(tmp_path, roster=_roster(tmp_path, "오세라", "김나린", "김종", "최길"))
    ask("mask", files=[{"id": "a", "path": str(file), "out": str(tmp_path / "사본")}], reapply=late)
    (copy,) = (tmp_path / "사본").iterdir()
    assert "종이" not in str(privacy.extract(copy))
    assert ask("check", files=[{"id": "a", "path": str(copy)}])["clean"]


@pytest.mark.athena
def test_다른_파일의_학생_때문에_두_글자_이름이_스킬에_남지_않는다():
    import share

    for one, other in (("송이", "김송"), ("노이", "최노")):
        files = {"SKILL.md": f"{one} 학생이 결석했다.".encode(), "b.txt": f"{other} 학생이 왔다.".encode()}
        assert one not in share._book("스킬", files, "")[0].mask(f"{one} 학생이 결석했다.")


def test_같은_글자로_끝나는_두_학생의_표시가_섞이지_않는다(tmp_path):
    book, names = tmp_path / "표", ["김송", "박송이"]
    whole = _send(book, "박송이 학생이 왔다.", names)
    assert _send(book, "박송이 학생이 결석했다.", names).split("]")[0] == whole.split("]")[0]


def test_늦게_넣은_명단도_쉼표로_나눈_표의_열을_본다(tmp_path):
    ask = _opened(tmp_path, roster=_roster(tmp_path, "오세라", "김나린", "김종", "최길"))
    for word in ("종이", "길이"):
        file = tmp_path / f"{word}.csv"
        file.write_text(f"결석,오세라,확인\n결석,김나린,확인\n결석,{word},확인", encoding="utf-8")
        out = tmp_path / word
        ask("mask", files=[{"id": "a", "path": str(file), "out": str(out)}], reapply=True)
        (copy,) = out.iterdir()
        assert word not in copy.read_text(encoding="utf-8")


def test_갈린_이름의_가운데_글자를_다른_학생으로_보지_않는다(tmp_path):
    text = "| 20301 | 윤<br>하<br>늘 |"
    assert "하" in _send(tmp_path / "표", text, ["김하"])


@pytest.mark.parametrize(
    "text",
    [
        "우리 반 솔이가 결석했다.",
        "이번 주 솔이가 결석했다.",
        "우리 반 솔이한테 전했다.",
        "옆 반 솔이가 결석했다.",
        "또 한 번 솔이가 결석했다.",
    ],
)
def test_띄어_쓴_한_글자_낱말_뒤의_이름도_가린다(tmp_path, text):
    sent = _send(tmp_path / "표", text, ["김솔"])
    assert "솔" not in sent and _back(tmp_path / "표", sent) == text


def test_한_글자씩_띄어_쓴_제목의_글자는_부른_이름이_아니다():
    for text in ("정 문 공 솔", "공 사 솔", "정 솔 공 사"):
        assert "솔" not in [m[0] for m in called.SPOT.finditer(text)]


def test_가리라고_한_말_바로_뒤의_성은_가리고_이름_뒤의_조사는_둔다(tmp_path):
    sent = privacy.send(str(tmp_path / "표"), True, {"0": "가람중박 선생님께 전화해."}, [], hide=["가람중"])
    assert "박" not in sent["texts"]["0"]
    for name in ("김민준", "김\u00a0민준"):
        out = _send(tmp_path / f"표{len(name)}", f"{name} 학생 상담.\n{name}이 선생님께 전했다.", ["김민준"])
        assert "]이 선생님께" in out


@pytest.mark.parametrize("ext", ["docx", "pptx", "hwpx"])
def test_문서_사본에_남은_한_글자_이름도_검사에_걸린다(tmp_path, ext):
    ask = _opened(tmp_path, roster=_roster(tmp_path, "김솔"))
    ask("mask", texts={"0": "김솔 학생. 솔이가 왔다."})
    file, text = tmp_path / f"글.{ext}", "솔이가 결석했다."
    if ext == "docx":
        word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        with zipfile.ZipFile(file, "w") as made:
            made.writestr(
                "word/document.xml",
                f'<w:document xmlns:w="{word}"><w:body><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:body></w:document>',
            )
    elif ext == "pptx":
        from pptx import Presentation

        made = Presentation()
        made.slides.add_slide(made.slide_layouts[5]).shapes.title.text = text
        made.save(file)
    else:
        from hwpx.document import HwpxDocument

        made = HwpxDocument.new()
        made.add_paragraph(text)
        made.save(str(file))
    assert not ask("check", files=[{"id": "a", "path": str(file)}])["clean"]
    ask("mask", files=[{"id": "a", "path": str(file), "out": str(tmp_path / "사본")}])
    (copy,) = (tmp_path / "사본").iterdir()
    assert ask("check", files=[{"id": "a", "path": str(copy)}])["clean"]


def test_성을_뗀_이름과_온전한_이름이_같아도_부를_수_있는_사람을_모두_센다(tmp_path):
    text = "김한솔 학생과 한솔이가 왔다. 솔이가 결석했다."
    sent = _send(tmp_path / "표", text, ["김한솔", "한솔", "박솔"])
    pairs = privacy.Book(tmp_path / "표").pairs
    assert next(p for p in pairs if p["real"] == "솔")["spot"] == ["박솔", "한솔"]
    assert _back(tmp_path / "표", sent).endswith(" 솔이가 결석했다.")


def test_친_말의_한_글자는_뚜렷이_이름일_때만_가린다(tmp_path):
    made = lambda n, text: privacy.send(str(tmp_path / f"{n}.json"), True, {"0": text}, [], hints={"0": "typed"})
    assert made(1, "표도")["texts"]["0"] == "표도"
    assert "솔" not in made(2, "솔이 상담 잡아 줘")["texts"]["0"]


def test_앞에서_가렸거나_가리라고_한_한_글자_이름은_짧은_말에서도_가린다(tmp_path):
    typed = lambda name, text, hide=(): privacy.send(
        str(tmp_path / name), True, {"0": text}, [], hide=[*hide], hints={"0": "typed"}
    )["texts"]["0"]
    assert "설이" not in typed("a.json", "설이가 결석했다.")
    assert "설이" not in typed("a.json", "설이도 포함해 줘")
    assert "설이" not in typed("b.json", "매주 설이도 포함해 줘", ["설"])


@pytest.mark.parametrize("text", ["결석자: 김민준/솔", "결석/지각/솔", "솔.결석"])
def test_빗금이나_점으로_이어_적은_한_글자_이름은_파일_이름이_아니다(tmp_path, text):
    assert "솔" not in _send(tmp_path / "표", text)


@pytest.mark.parametrize("name", ["솔.txt", "솔 상담.txt", "솔_상담.csv", "김솔.txt"])
def test_한_글자로_부른_학생과_이름이_같은_파일도_보낼_수_있다(tmp_path, name):
    from guard import name_left

    (tmp_path / name).write_text("내용 확인", encoding="utf-8")
    (tmp_path / "사본").mkdir()
    file = {"path": str(tmp_path / name), "name": name, "folder": str(tmp_path / "사본")}
    privacy.send(str(tmp_path / "표"), True, {"0": "솔이가 결석했다."}, [file], hints={"0": "typed"})
    [copy] = (tmp_path / "사본").iterdir()
    assert "김솔" not in copy.name and not name_left(privacy.Book(str(tmp_path / "표")), copy)


@pytest.mark.parametrize(
    "name", ["솔.txt", "솔 (2).txt", "솔(1).txt", "솔 .txt", "솔 상담.txt", "솔_상담.txt", "솔이.txt"]
)
@pytest.mark.parametrize("body", ["내용 확인", "내용 0번"])
def test_파일_이름은_사본과_말과_다른_자료에서_똑같이_가린다(tmp_path, name, body):
    from guard import name_left

    said = f"솔이가 결석했다. 이 자료를 요약해 줘: {name}"
    (tmp_path / name).write_text(body, encoding="utf-8")
    (tmp_path / "안내.md").write_text(f"[결석 사유]({name})", encoding="utf-8")
    (tmp_path / "사본").mkdir()
    files = [{"path": str(tmp_path / n), "name": n, "folder": str(tmp_path / "사본")} for n in (name, "안내.md")]
    out = privacy.send(str(tmp_path / "표"), True, {"0": said}, files, hints={"0": "typed"})
    copy, book = out["files"][0]["name"], privacy.Book(str(tmp_path / "표"))
    assert "솔" not in copy and not name_left(book, Path(copy)) and book.mask(copy) == copy
    assert out["texts"]["0"].endswith(": " + copy) and out["files"][1]["text"] == f"[결석 사유]({copy})"
    assert book.unmask(copy) == name and book.unmask(out["texts"]["0"]) == said


def _give(tmp_path, text, files):
    """text와 함께 files({이름: 내용})를 그 차례로 보내고 (말, 사본의 {이름: 글})을 돌려준다. 막히지 않는지도 본다."""
    from guard import name_left

    (tmp_path / "사본").mkdir()
    for name, body in files.items():
        (tmp_path / name).write_text(body, encoding="utf-8")
    given = [{"path": str(tmp_path / name), "name": name, "folder": str(tmp_path / "사본")} for name in files]
    out = privacy.send(str(tmp_path / "표"), True, {"0": text}, given, hints={"0": "typed"})
    book, copies = privacy.Book(str(tmp_path / "표")), [file["name"] for file in out["files"]]
    assert not [name for name in copies if name_left(book, Path(name)) or book.mask(name) != name]
    assert [book.unmask(name) for name in copies] == [*files]
    return out["texts"]["0"], {file["name"]: file["text"] for file in out["files"]}


@pytest.mark.parametrize("order", [1, -1])
def test_먼저_놓는_자료에_적힌_뒤_자료의_이름도_같게_가린다(tmp_path, order):
    files = [("목록.md", "[가](솔_상담.txt)"), ("솔_상담.txt", "내용")][::order]
    _, copies = _give(tmp_path, "솔이가 결석했다. 요약해 줘: 솔_상담.txt", dict(files))
    [copy] = {*copies} - {"목록.md"}
    assert "솔" not in copy and copies["목록.md"] == f"[가]({copy})"


@pytest.mark.parametrize("order", [1, -1])
def test_짧은_파일_이름이_긴_이름의_끝을_가리지_않는다(tmp_path, order):
    files = [("학교 가는 길.txt", "내용"), ("길.txt", "내용")][::order]
    text, copies = _give(tmp_path, "길이가 결석했다. 학교 가는 길.txt와 길.txt를 봐 줘", dict(files))
    [copy] = {*copies} - {"학교 가는 길.txt"}
    assert "길" not in copy and f"학교 가는 길.txt와 {copy}를" in text


@pytest.mark.parametrize("name", ["솔_과제.txt", "솔_숙제.txt", "1_솔.txt", "상담_솔.txt", "솔_1.txt"])
def test_파일_이름의_밑줄은_그대로_남고_말과_링크도_같다(tmp_path, name):
    text, copies = _give(
        tmp_path, f"솔이가 결석했다. 이 자료 봐 줘: {name}", {name: "내용", "목록.md": f"[가]({name})"}
    )
    [copy] = {*copies} - {"목록.md"}
    assert "솔" not in copy and text.endswith(": " + copy) and copies["목록.md"] == f"[가]({copy})"


@pytest.mark.parametrize("names", [("솔_사진.txt", "솔 사진.txt"), ("상담 솔.txt", "상담_솔.txt")])
def test_밑줄과_빈칸만_다른_두_파일도_함께_보낸다(tmp_path, names):
    _, copies = _give(tmp_path, "솔이가 결석했다.", {names[0]: "가", names[1]: "나"})
    assert [*copies.values()] == ["가", "나"] and not any("솔" in name for name in copies)


@pytest.mark.parametrize("name", ["가람시_한빛로_010-0000-1234.txt", "경기도_가람시_한빛로_031-000-1234.txt"])
def test_주소와_이어진_파일_이름의_전화번호를_끝까지_가린다(tmp_path, name):
    text, [copy] = _give(tmp_path, f"이 자료 봐 줘: {name}", {name: "내용"})
    assert copy.endswith("_한빛로_[전화1].txt") and text.endswith(": " + copy)


def _copied(tmp_path, text, hide, *names):
    """파일을 함께 보내고 (보낸 글, 사본 이름, 되돌린 이름)을 준다."""
    (tmp_path / "사본").mkdir()
    files = []
    for name in names:
        (tmp_path / name).write_text("내용", encoding="utf-8")
        files.append({"path": str(tmp_path / name), "name": name, "folder": str(tmp_path / "사본")})
    out = privacy.send(str(tmp_path / "표"), True, {"0": text}, files, hide=hide, hints={"0": "typed"})
    made = [file["name"] for file in out["files"]]
    return out["texts"]["0"], made, [privacy.Book(str(tmp_path / "표")).unmask(name) for name in made]


@pytest.mark.parametrize(
    "text, hide, name, left",
    [
        ("김윤 학생 결석", [], "윤_하늘_상담.txt", "하늘"),
        ("봐 줘", ["010_0000"], "010_0000_1234.txt", "1234"),
        ("봐 줘", ["가람시_한빛로"], "가람시_한빛로_123_101동_201호.txt", "201"),
        ("김윤 학생 결석", ["김_서"], "김_서아_상담.txt", "아"),
        ("김 윤서 학생 결석. 윤서아 학생 결석.", [], "김_윤서아_상담.txt", "아"),
        ("봐 줘", ["보호자 010"], "보호자_010-0000-1234.txt", "1234"),
        ("봐 줘", ["보호자_010"], "보호자_010-0000-1234.txt", "1234"),
        ("김서아 학생 결석", ["상담_김"], "상담_김서아.txt", "서아"),
        ("민준호 학생 결석", ["김_민"], "김_민준호_상담.txt", "준호"),
        ("비밀번호: class_010", [], "class_010-0000-1234.txt", "1234"),
        ("봐 줘", [], "가람시_한빛로_110-123-456789.txt", "456789"),
    ],
)
def test_파일_이름에서_겹친_값의_끝이_남지_않는다(tmp_path, text, hide, name, left):
    _, (made,), (back,) = _copied(tmp_path, text, hide, name)
    assert left not in made and back.replace("_", " ") == name.replace("_", " ")


def test_겹친_값이_든_두_학생의_파일은_저마다_되돌아온다(tmp_path):
    names = ("1반_김서아.txt", "1반_김서야.txt")
    _, made, back = _copied(tmp_path, "김서 학생, 김서아 학생, 김서야 학생 결석", ["1반_김서"], *names)
    assert (*back,) == names and not re.search("서|아|야", "".join(made))


def test_글에서_겹친_값은_남은_글자도_가리고_그대로_되돌린다(tmp_path):
    said = "보호자 010-0000-1234로 전화함. 전화 010-0000-\n5678 이고 끝"
    out, *_ = _copied(tmp_path, said, ["보호자 010", "5678 이고"])
    assert not re.search(r"\d", re.sub(privacy.FAKE, "", out)) and "이고" not in out
    assert _back(tmp_path / "표", out) == said
    # 남은 글자는 되돌리는 데만 쓴다. 다른 글의 같은 글자를 가리지 않는다
    assert privacy.Book(str(tmp_path / "표")).mask("범위는 -0000-1234이다.") == "범위는 -0000-1234이다."


def test_겹친_값의_남은_글자는_표의_칸을_넘지_않는다(tmp_path):
    table = "이름,전화,담당\n김서아,010-0000-1234,김도윤\n"
    (tmp_path / "표.csv").write_text(table, encoding="utf-8")
    (tmp_path / "사본").mkdir()
    file = {"path": str(tmp_path / "표.csv"), "name": "표.csv", "folder": str(tmp_path / "사본")}
    out = privacy.send(str(tmp_path / "이름표"), True, {}, [file], hide=["서아,010", "1234,김"])
    made = (tmp_path / "사본" / out["files"][0]["name"]).read_text(encoding="utf-8")
    assert made.count(",") == 4 and "0000" not in made and "도윤" not in made
    assert privacy.Book(str(tmp_path / "이름표")).unmask(made) == table


@pytest.mark.parametrize("said", ["김서아 학생 2315 결석", "김서아 학생(2315) 결석", "김서아 학생 2009.3.4 출생"])
def test_겹친_값_옆의_번호를_그대로_찾는다(tmp_path, said):
    out, *_ = _copied(tmp_path, said, ["김서아", "서아 학생"])
    assert "2315" not in out and "2009" not in out and _back(tmp_path / "표", out) == said


@pytest.mark.parametrize("number", [" 2315", "(2009.3.4)"])
def test_가린_글을_옮겨_적고_덧붙인_번호도_찾는다(tmp_path, number):
    first, *_ = _copied(tmp_path, "김서아 학생 결석", ["김서아", "서아 학생"])
    assert "[조각1]" in first
    said = first.replace(" 결석", number + " 결석")
    out = privacy.send(str(tmp_path / "표"), True, {"0": said}, [], hints={"0": "typed"})["texts"]["0"]
    assert number[1:5] not in out


@pytest.mark.parametrize("left", ["윤", "솔"])
def test_가린_글을_옮겨_적고_덧붙인_이름도_가린다(tmp_path, left):
    first, *_ = _copied(tmp_path, f"이서{left} 상담", ["이서", "서" + left])
    assert "[조각1]" in first
    said = first.removesuffix(" 상담") + " 박가온 학생 상담"
    out = privacy.send(str(tmp_path / "표"), True, {"0": said}, [], hints={"0": "typed"})["texts"]["0"]
    assert "가온" not in out


def test_남은_글자의_표시는_다르게_써도_되돌리고_새로_안_값으로_세지_않는다(tmp_path):
    from guard import pairs, shown

    said = "보호자 010-0000-1234로 전화함"
    out, *_ = _copied(tmp_path, said, ["보호자 010"])
    book = privacy.Book(str(tmp_path / "표"))
    assert "[학생1][조각1]" in out and not [p for p in shown(pairs(book)) if p["kind"] == "조각"]
    for wrote in ("[학생1][조각 1]", "[학생1, 조각1]"):
        assert "0000-1234" in book.unmask(wrote) and not book.unknown(wrote)
    assert book.unknown("[조각9]") == ["[조각9]"]


def test_말에_적은_파일_이름은_겹친_값이_있어도_사본의_이름과_같다(tmp_path):
    name = "보호자_010-0000-1234.txt"
    out, (made,), _ = _copied(tmp_path, f"{name} 봐 줘", ["보호자 010"], name)
    assert made in out


def test_겹침이_길게_이어져도_빠르다():
    book = privacy.Book()
    for word in ("가나", "나가"):
        book.add(word, "이름", explicit=True)
    began = time.time()
    assert "가" not in re.sub(privacy.FAKE, "", book.mask("가나" * 10000, rest=True))
    assert time.time() - began < 3


def test_어떻게_겹쳐도_다시_보면_가릴_것이_없고_그대로_되돌아온다():
    from guard import name_left

    pick = random.Random(11)
    parts = "김 윤 서아 윤서아 하늘 민준호 남궁 3반 15번 20315 010 0000 1234 010-0000-1234 110-123-456789 가람시 한빛로 12 상담 _"
    for _ in range(400):
        name = "_".join(pick.choices(parts.split(), k=pick.randint(2, 6))).replace("-_", "-")
        book = privacy.Book()
        for _ in range(pick.randint(1, 4)):
            at = pick.randrange(len(name))
            word = name[at : at + pick.randint(2, 8)].strip("_- ").replace("_", pick.choice("_ "))
            if len(word) > 1:
                book.add(word, "이름", explicit=True)
        privacy._find_shapes(book, name.replace("_", " "))
        privacy._find_shapes(book, name)
        made, text = privacy.mask_name(book, name + ".txt"), book.mask(name, rest=True)
        book.place_files([made])
        assert not name_left(book, Path(made)) and book.mask(text) == text
        assert book.unmask(made).replace("_", " ") == (name + ".txt").replace("_", " ")


@pytest.mark.parametrize("name", ["박서아", "김도아", "이민아", "정지아"])
@pytest.mark.parametrize("said", ["오늘 {} 지각", "{} 생기부 써 줘"])
def test_아로_끝나는_이름을_통째로_가린다(tmp_path, name, said):
    assert name not in _send(tmp_path / "표", said.format(name))


def test_낱말로_끝나는_파일_이름은_그대로_둔다(tmp_path):
    out = _send(tmp_path / "표", "길이가 결석했다. 학교 가는 길.txt를 봐 줘")
    assert "길이" not in out and "학교 가는 길.txt" in out


def test_파일_이름에_남은_메일_주소도_보내기_전에_잡는다(tmp_path):
    from guard import name_left

    _send(tmp_path / "표", "메일은 haesol_@example.org 이다.")
    assert name_left(privacy.Book(str(tmp_path / "표")), Path("haesol_@example.org.txt"))


def test_자료_이름의_말이_이름이_아니라고_해도_한_글자로_부른_학생은_가린다(tmp_path):
    made = lambda n, **more: privacy._send(
        str(tmp_path / f"{n}.json"), True, {"0": "결이가 결석했다."}, [], [], [], [], [], **more
    )["texts"]["0"]
    assert "결이" not in made(1, titles=["한결"])
    # 교사가 사람 이름을 보고 직접 푼 것은 그 사람을 부른 말도 푼다
    assert "결이" in made(2, free=["한결"])


@pytest.mark.parametrize("name", ["옛.cell", "표.csv", "새.hwpx", "표.7z", "school/letter/references/표.md\n딸린 글"])
def test_파일_이름이_한_글자이면_이름으로_보지_않는다(name):
    book = privacy.Book()
    called.find(book, privacy.find(book, [name], []))
    assert book.mask(name) == name


def test_낱말_속의_글자는_앞_글에_있던_이름이_아니다():
    assert privacy.check(["솔직하게 쓴다.\n결석자: 솔"], ["솔직하게 쓴다."])["bad"] == [0]
    kept = "김쌤이 정한 틀로 쓴다."
    assert privacy.check([kept + "\n글은 짧게 쓴다."], [kept])["bad"] == []
    assert privacy.check([kept + "\n박쌤이 고쳤다."], [kept])["bad"] == [0]
