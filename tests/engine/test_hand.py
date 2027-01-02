"""AI 앱 없이 가린 사본을 만들고 되돌리는 명령. 따로 까는 묶음(aegis/package)에도 그대로 옮겨 돌린다. 자료는 모두 지어낸 것이다."""

import io
import os
from pathlib import Path
import shutil
import subprocess
import sys
import zipfile

from openpyxl import Workbook, load_workbook
from PIL import Image
import pytest

from test_pieces import make, run  # 따로 까는 묶음에서는 여기서 엔진의 자리를 찾는다

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "aegis/attach"))
import hand
from room import Fault, Room, door_of, scope_of

REAL = ("표도윤", "김민준", "30201", "010-9473-2816", "9473")


@pytest.fixture
def folder(tmp_path):
    folder = tmp_path / "표도윤 상담"
    (folder / "김민준").mkdir(parents=True)
    book = Workbook()
    for row in [["학번", "이름"], ["30201", "김민준"], ["30202", "표도윤"]]:
        book.active.append(row)
    book.save(folder / "성적.xlsx")
    (folder / "김민준/기록.txt").write_text("김민준 학생 상담. 전화 010-9473-2816\n", encoding="utf-8")
    picture = io.BytesIO()
    Image.new("RGB", (4, 4)).save(picture, "PNG")
    with zipfile.ZipFile(make(folder / "사진 든 글.docx", f"<w:p>{run('표도윤 학생 활동 사진')}</w:p>"), "a") as file:
        file.writestr("word/media/image1.png", picture.getvalue())
    (folder / "영상.mp4").write_bytes(b"x")
    return folder


def everything(folder) -> str:
    return "\n".join(
        f"{path.relative_to(folder)}\n{hand.seen(path)[0]}" for path in folder.rglob("*") if path.is_file()
    )


def snapshot(folder):
    return {path: path.read_bytes() for path in folder.rglob("*") if path.is_file()}


def test_사본만_새_폴더에_놓고_그림이_든_것은_따로_둔다(tmp_path, folder):
    before, home = snapshot(folder), tmp_path / "home"
    out = hand.copy(folder, home=home)
    assert snapshot(folder) == before
    assert out["folder"].parent == tmp_path and "표도윤" not in out["folder"].name
    assert out["pictures"].name == out["folder"].name + " 그림 확인"
    assert sorted(p.suffix for p in out["folder"].rglob("*") if p.is_file()) == [".txt", ".xlsx"]
    assert [p.suffix for p in out["pictures"].rglob("*") if p.is_file()] == [".docx"]
    whole = everything(out["folder"]) + everything(out["pictures"]) + str(out["copied"])
    assert not [word for word in REAL if word in whole]
    assert out["skipped"] == ["영상.mp4"]
    assert not [p for p in (home / "rooms").rglob("work/*")]  # 사본은 내놓은 것 하나뿐이다
    # 다시 만들면 덮지 않고, 표시는 그대로다
    again = hand.copy(folder, home=home)
    assert again["folder"].name == out["folder"].name + " (2)"
    assert again["copied"] == out["copied"] and everything(again["folder"]) == everything(out["folder"])


def test_고친_사본과_받은_글이_진짜_이름으로_돌아온다(tmp_path, folder):
    home = tmp_path / "home"
    out = hand.copy(folder, home=home)
    path = next(out["folder"].rglob("*.xlsx"))
    book = load_workbook(path)
    mark = book.active["B2"].value
    book.active["C2"] = f"{mark} 우수함 [학생99]"
    book.save(got := tmp_path / "받은 것.xlsx")
    stamp = got.read_bytes()
    done = hand.restore(folder, [got], home=home)
    assert done["files"] == [folder / "AI 결과/받은 것.xlsx"] and got.read_bytes() == stamp
    assert load_workbook(done["files"][0]).active["C2"].value == "김민준 우수함 [학생99]"
    assert done["marks"][mark] == "김민준" and done["unknown"] == ["[학생99]"]
    assert hand.restore(folder, [got], home=home)["files"] == [folder / "AI 결과/받은 것 (2).xlsx"]
    assert (
        hand.restore(folder, text=f"{mark}은 성실합니다. [학생99]", home=home)["text"]
        == "김민준은 성실합니다. [학생99]"
    )
    # 되돌린 결과에는 진짜 이름이 있다. 다시 만들 때 섞여 나가지 않는다
    assert "받은 것" not in str(hand.copy(folder, home=home)["copied"])
    (tmp_path / "그림.png").write_bytes(b"\x89PNG\xff")
    with pytest.raises(Fault, match="되돌리지 못합니다"):
        hand.restore(folder, [tmp_path / "그림.png"], home=home)


def test_파일_하나만_만들고_나온_폴더는_다시_넣지_않는다(tmp_path, folder):
    out = hand.copy(folder / "성적.xlsx", home=tmp_path / "home")
    assert out["folder"].parent == folder and len(out["copied"]) == 1
    whole = hand.copy(folder, home=tmp_path / "home")
    assert len(whole["copied"]) == 3


def test_명단은_배우기만_하고_내놓지_않는다(tmp_path, folder):
    (folder / "명단.csv").write_text("이름\n솔바람\n", encoding="utf-8")
    (folder / "글.txt").write_text("솔바람 결석\n", encoding="utf-8")
    out = hand.copy(folder, roster=folder / "명단.csv", home=tmp_path / "home")
    assert not [name for name in out["copied"] if "명단" in name] and "솔바람" not in everything(out["folder"])


def test_원본_폴더_안에는_놓지_않는다(tmp_path, folder):
    with pytest.raises(Fault, match="원본 폴더 안"):
        hand.copy(folder, to=folder / "사본", home=tmp_path / "home")
    out = hand.copy(folder, to=tmp_path / "보낼 것", home=tmp_path / "home")
    assert out["folder"] == tmp_path / "보낼 것"


def test_지운_뒤에는_되돌리지_않는다(tmp_path, folder):
    home = tmp_path / "home"
    with pytest.raises(Fault, match="사본이 없습니다"):
        hand.restore(folder, text="[학생1]", home=home)
    out = hand.copy(folder, home=home)
    hand.forget(folder, home=home)
    assert out["folder"].is_dir() and folder.is_dir()
    assert not [
        p for p in home.rglob("*") if p.is_file() and "김민준" in p.read_text(encoding="utf-8", errors="ignore")
    ]
    with pytest.raises(Fault, match="사본이 없습니다"):
        hand.restore(folder, text="[학생1]", home=home)


@pytest.mark.parametrize("value", ["김</w:t></w:r><w:r><w:t>민준", "010-94</w:t></w:r><w:r><w:t>73-2816"])
def test_가리개가_놓친_값도_내놓기_전에_따로_보고_뺀다(tmp_path, folder, monkeypatch, value):
    """가리기와 검사가 함께 놓친 것으로 꾸민다. 다른 자료에서 안 값이면 이 검사가 잡아야 한다."""
    real = Room.bring

    def bring(room):
        done = real(room)
        path = next(room.work.glob("*.docx"))
        with zipfile.ZipFile(path) as file:
            parts = {name: file.read(name) for name in file.namelist()}
        parts["word/document.xml"] = parts["word/document.xml"].replace("활동".encode(), value.encode())
        with zipfile.ZipFile(path, "w") as file:
            for name, part in parts.items():
                file.writestr(name, part)
        return done

    monkeypatch.setattr(Room, "bring", bring)
    out = hand.copy(folder, home=tmp_path / "home")
    assert out["notes"][hand.LEFT] == ["사진 든 글.docx"] and out["pictures"] is None and len(out["copied"]) == 2


def test_끼워_넣은_개체를_살필_수_없으면_뺀다(tmp_path, folder):
    with zipfile.ZipFile(folder / "사진 든 글.docx", "a") as file:
        file.writestr("word/embeddings/oleObject1.bin", b"\xd0\xcf\x11\xe0" + b"unknown object")
    out = hand.copy(folder, home=tmp_path / "home")
    assert out["notes"][hand.INSIDE] == ["사진 든 글.docx"] and len(out["copied"]) == 2


def test_앱이_없는_PC에서_명령으로_만들고_되돌리고_지운다(tmp_path, folder):
    tool = Path(hand.__file__).with_name("run.py")
    env = os.environ | {"PATH": str(tmp_path), "PYTHONIOENCODING": "utf-8"}
    home = ["--home", str(tmp_path / "home")]
    call = lambda *args, **more: subprocess.run(
        [sys.executable, str(tool), *map(str, args), *home],
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        **more,
    )
    made = call("copy", folder)
    assert made.returncode == 0 and "직접 보고 쓰세요" in made.stderr and "놓친 이름이 있을 수" in made.stderr
    text = next(tmp_path.glob("* 가린 사본/*/*.txt")).read_text(encoding="utf-8")
    back = call("restore", folder, input=text)
    assert "김민준 학생 상담. 전화 010-9473-2816" in back.stdout and "되돌린 표시" in back.stderr
    assert call("forget", folder).returncode == 0 and call("restore", folder, input=text).returncode == 1
    shutil.rmtree(folder)
    assert "없는 폴더" in call("copy", folder).stderr


def test_내놓기_전에_보이고_고른_대로_내놓는다(tmp_path, folder):
    (folder / "김민준/기록.txt").write_text("김민준 학생과 급식실 이야기", encoding="utf-8")
    asked, answers = [], ["급식실", "잘못 가린 말 풀기", "김민준", "이대로 내놓기"]

    def ask(question, options):
        asked.append(question)
        return answers.pop(0)

    made = hand.copy(folder, home=tmp_path / "home", ask=ask)
    assert "김민준" in asked[0] and "급식실" in asked[1] and "김민준" not in asked[3] and not answers
    text = everything(made["folder"])
    assert "김민준" in text and "급식실" not in text and "표도윤" not in text
    shown = []
    with pytest.raises(Fault):  # 그만두면 내놓지 않는다. 전에 본 이름도 다시 보인다
        hand.copy(
            folder, tmp_path / "둘째", home=tmp_path / "home", ask=lambda question, options: shown.append(question)
        )
    assert not (tmp_path / "둘째").exists() and "급식실" in shown[0]


def test_이름일_수_있는_말도_보이고_한_번에_가려_내놓는다(tmp_path):
    (folder := tmp_path / "자료").mkdir()
    rows = ["이름,비고", "김민준,-", "박도윤,-", "이서연,-", "가람,-", "별님,결석함"]
    (folder / "출석.csv").write_text("\n".join(rows) + "\n", encoding="utf-8")
    for _ in range(2):  # 다시 만들 때도 다시 보인다
        asked = []

        def ask(question, options):
            asked.append((question, [label for label, _ in options]))
            return "이대로 내놓기"

        made = hand.copy(folder, home=tmp_path / "home", ask=ask)
        [(question, labels)] = asked
        assert "별님 | 결석함" in question and "**" not in question and "이 1개도 가리기" in labels
        assert "별님" in everything(made["folder"])
    answers = ["이 1개도 가리기", "이대로 내놓기"]
    made = hand.copy(folder, home=tmp_path / "home", ask=lambda question, options: answers.pop(0))
    assert not answers and "별님" not in everything(made["folder"])


def test_파일_하나의_이름표를_지워도_다른_사본은_그대로_되돌아온다(tmp_path, folder):
    (folder / "둘째.txt").write_text("박도윤 학생 상담\n", encoding="utf-8")
    first, second, home = folder / "김민준/기록.txt", folder / "둘째.txt", tmp_path / "home"
    texts = []
    for path in (first, second):
        out = hand.copy(path, home=home)
        texts.append(next(out["folder"].rglob("*.txt")).read_text(encoding="utf-8"))
        shutil.rmtree(out["folder"])
    hand.forget(first, home=home)
    assert hand.restore(second, text=texts[1], home=home)["text"] == "박도윤 학생 상담\n"


def test_소리처럼_살필_수_없는_것이_든_문서는_빼고_알린다(tmp_path, folder):
    with zipfile.ZipFile(folder / "사진 든 글.docx", "a") as file:
        file.writestr("word/media/media1.wav", b"RIFF0000WAVE")
    out = hand.copy(folder, home=tmp_path / "home")
    assert out["notes"][hand.INSIDE] == ["사진 든 글.docx"]


def test_옛_글자로_적힌_파일도_되돌린_표시를_알린다(tmp_path, folder):
    home = tmp_path / "home"
    out = hand.copy(folder / "김민준/기록.txt", home=home)
    got = tmp_path / "받은 것.txt"
    got.write_bytes(next(out["folder"].rglob("*.txt")).read_text(encoding="utf-8").encode("cp949"))
    assert "김민준" in hand.restore(folder / "김민준/기록.txt", [got], home=home)["marks"].values()


def test_명단과_안쪽의_결과_폴더는_다음에도_내놓지_않는다(tmp_path, folder):
    (folder / "명단.csv").write_text("이름\n솔바람\n", encoding="utf-8")
    (folder / "1반/AI 결과").mkdir(parents=True)
    (folder / "1반/AI 결과/답.txt").write_text("솔바람 결석\n", encoding="utf-8")
    hand.copy(folder, roster=folder / "명단.csv", home=tmp_path / "home")
    copied = hand.copy(folder, home=tmp_path / "home")["copied"]
    assert not [name for name in copied if "명단" in name or "답" in name] and len(copied) == 3


def test_폴더에서_가리라고_한_말은_그_안의_파일_하나에서도_가린다(tmp_path, folder):
    (folder / "글.txt").write_text("급식실과 매점 이야기\n", encoding="utf-8")
    (folder / "둘째.txt").write_text("박도윤 학생 상담\n", encoding="utf-8")
    answers = ["급식실, 매점, 민준, 박도윤", "그대로 가리기", "매점", "매점", "이대로 내놓기"]
    hand.copy(folder, home=tmp_path / "home", ask=lambda question, options: answers.pop(0))
    made = [
        everything(hand.copy(folder / name, home=tmp_path / "home")["folder"])
        for name in ("글.txt", "둘째.txt", "김민준/기록.txt")
    ]
    assert "급식실" not in made[0] and "매점" in made[0]  # 풀어 준 말은 다시 가리지 않는다
    assert "[학생1] 학생 상담" in made[1]  # 이 파일에 없는 사람에게 표시를 주지 않는다
    assert "[학생1] 학생 상담" in made[2]


def test_이름표를_지우다_막혀도_다시_지울_수_있다(tmp_path, folder):
    home = tmp_path / "home"
    hand.copy(folder, home=home)
    shutil.rmtree(home / "rooms")
    hand.forget(folder, home=home)
    assert not list((home / "guard/scopes").glob("*/book.json"))


def test_폴더의_문은_다른_프로그램이_바깥에_걸_때_쓰는_자리를_피한다():
    """운영체제는 나가는 연결에 32768번(윈도와 맥은 49152번)부터 쓴다. 겹치면 열려 있지 않은 폴더를 열려 있다고 한다."""
    assert all(20000 <= door_of(scope_of(str(n))) < 32768 for n in range(5000))


def test_같은_폴더의_사본을_둘이_한꺼번에_다루지_않는다(tmp_path, folder):
    with hand.opened(folder, tmp_path / "home", lambda rel: True):
        with pytest.raises(Fault, match="다른 창"), hand.opened(folder, tmp_path / "home", lambda rel: True):
            pass
    with hand.opened(folder, tmp_path / "home", lambda rel: True):
        pass
