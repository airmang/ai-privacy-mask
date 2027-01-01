"""Claude Code와 Codex에 붙인 가리개. 앱은 켜지 않고 훅이 받는 것과 돌려주는 것만 본다."""

import base64
from datetime import date
from importlib.util import find_spec
import json
from pathlib import Path, PureWindowsPath
import re
import shutil
import sys
import tomllib
from unicodedata import normalize
from urllib.error import HTTPError
from urllib.request import ProxyHandler, Request, build_opener

from openpyxl import Workbook, load_workbook
from openpyxl.drawing.image import Image as Picture
from PIL import Image
import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "aegis/attach"))
import privacy
from room import Fault, Gone, Guard, Room, named, one_name
from run import codex, for_codex, main, own_env, serve, straight, way_out_codex

PHOTO = ["사진.png"] if find_spec("rapidocr") else []  # 사진용으로 깔지 않았으면 알리는 말이 달라 넣지 않는다
photos = pytest.mark.skipif(not PHOTO, reason="사진용 부품(rapidocr)이 있어야 도는 시험")


def test_windows_shim_is_opened_past_cmd(tmp_path):
    shim = tmp_path / "claude.cmd"
    shim.write_text('@ECHO off\r\n"%dp0%\\node_modules\\a\\claude.exe"   %*\r\n')
    assert straight(str(shim)) == [str(tmp_path / "node_modules/a/claude.exe")]
    shim.write_text('IF EXIST "%dp0%\\node.exe" (\r\n) & "%_prog%"  "%dp0%\\node_modules\\b\\codex.js" %*\r\n')
    assert straight(str(shim))[1:] == [str(tmp_path / "node_modules/b/codex.js")]
    shim.write_text("@python x %*")
    with pytest.raises(SystemExit):
        straight(str(shim))
    assert straight("/usr/bin/claude") == ["/usr/bin/claude"]


@pytest.fixture
def room(tmp_path):
    folder = tmp_path / "자료"
    (folder / "상담/박도윤").mkdir(parents=True)
    book = Workbook()
    for row in [["학번", "이름"], ["30201", "김민준"], ["30202", "이서연"], ["30203", "박도윤"]]:
        book.active.append(row)
    book.save(folder / "성적.xlsx")
    (folder / "상담/박도윤/기록.txt").write_text(
        "박도윤 학생 상담. 김민준 학생과 다툼. 민준이가 먼저 사과함.\n", encoding="utf-8"
    )
    if PHOTO:
        (folder / "사진.png").write_bytes(b"x")
    room = Room(folder, tmp_path / "home", "시험")
    assert room.bring() == (2, PHOTO)
    yield room
    room.guard.close()


def test_window_less_run_keeps_the_news_for_the_end(room):
    room.quiet = True
    (room.work / "요약.txt").write_text("[학생1] 요약", encoding="utf-8")
    assert not room.answer({"hook_event_name": "Stop"})
    assert "요약.txt" in room.report()


def test_what_no_hook_saw_is_masked_at_the_gate(room):
    """/btw나 !로 돌린 명령의 결과는 훅을 거치지 않는다."""
    signed = {"role": "assistant", "content": [{"type": "thinking", "thinking": "생각", "signature": "s"}]}
    body = {
        "model": "m",
        "system": [{"type": "text", "text": "You are Claude. 담임 김민준"}],
        "messages": [
            {"role": "user", "content": "김민준 어때?"},
            signed,
            {
                "role": "user",
                "content": [
                    {
                        "type": "tool_result",
                        "tool_use_id": "t",
                        "is_error": True,
                        "content": [
                            {"type": "text", "text": "서하늘 010-1234-5678"},
                            {"type": "image", "source": {"type": "base64", "data": "x"}},
                        ],
                    },
                    {"type": "document", "source": {"type": "text", "data": "이서연 기록"}},
                ],
            },
        ],
    }
    out = room.gate(body)
    assert not [
        word for word in ("김민준", "서하늘", "1234-5678", "이서연") if word in json.dumps(out, ensure_ascii=False)
    ]
    assert (
        out["messages"][1] == signed
        and "base64" not in str(out)
        and out["messages"][2]["content"][0]["tool_use_id"] == "t"
    )
    assert room.gate(out) == out
    plain = {"messages": [{"role": "user", "content": "급식실 청소 계획"}]}
    assert room.gate(plain) == plain
    say(room, "가려: 급식실")
    assert "급식실" not in str(room.gate(plain))  # 나중에 안 이름은 지난 글에서도 가린다


def test_name_told_late_leaves_what_ai_said_before(room):
    room.hide(["운동장"])  # 문을 처음 지나기 전에 이름이 늘어도 된다
    told = {
        "messages": [
            {"role": "user", "content": "급식실 이야기"},
            {
                "role": "assistant",
                "content": [
                    {"type": "thinking", "thinking": "급식실?", "signature": "s"},
                    {"type": "text", "text": "급식실은 90점"},
                    {
                        "type": "tool_use",
                        "id": "t",
                        "name": "Bash",
                        "input": {"command": "grep 급식실 a", "name": "급식실"},
                    },
                ],
            },
            {"role": "assistant", "content": "급식실"},
        ]
    }
    assert room.gate(told) == told
    say(room, "가려: 급식실")
    out = room.gate(told)
    assert "급식실" not in str(out) and [b["type"] for b in out["messages"][1]["content"]] == ["text", "tool_use"]


def test_gate_looks_everywhere_but_ids(room):
    body = {
        "model": "m",
        "tools": [{"name": "t", "description": "김민준 도구"}],
        "metadata": {"user_id": "30201"},
        "messages": [
            {
                "role": "user",
                "content": [
                    {
                        "type": "text",
                        "text": "<system-reminder>반장은 최유진 학생(010-7777-2222)</system-reminder>",
                        "cache_control": {"type": "ephemeral"},
                    }
                ],
            },
            {"role": "user", "content": None},
        ],
        "safeguards": [{"type": "x", "classifier_context": {"rules": ["Read(//home/최유진 학생 상담/**)"]}}],
    }
    out = room.gate(body)
    assert not [word for word in ("최유진", "7777-2222", "김민준") if word in json.dumps(out, ensure_ascii=False)]
    assert (
        out["metadata"] == body["metadata"]
        and out["tools"][0]["name"] == "t"
        and out["messages"][0]["content"][0]["cache_control"]
    )


def test_masked_way_to_the_work_folder_is_mended(room):
    masked = f"/Users/[학생1]/.aegis/rooms/{room.base.name}/work"

    def use(**given):
        return room.answer({"hook_event_name": "PreToolUse", "tool_name": "Read", "tool_input": given}).get(
            "hookSpecificOutput"
        )

    assert use(file_path=masked + "/[학생2].txt")["updatedInput"] == {
        "file_path": room.work.as_posix() + "/[학생2].txt"
    }
    assert use(command=f"cd '{masked}' && ls")["updatedInput"]["command"] == f"cd '{room.work.as_posix()}' && ls"
    assert use(file_path=str(room.work / "a.txt")) is None and "permissionDecision" in use(
        file_path=masked + "/../../x"
    )


def test_talk_that_went_around_the_gate_is_stopped(room):
    room.passed = False
    room.answer({"hook_event_name": "Stop"})
    assert "거치지 않고" in say(room, "안녕")["reason"]


def test_drive_root_is_not_found_in_every_command():
    assert (
        named(PureWindowsPath("E:/"), "dir E:\\\\a")
        and named(PureWindowsPath("E:/"), "ls /e/a")
        and not named(PureWindowsPath("E:/"), "sed 's/e/a/' x")
    )


def test_mac_file_names_in_loose_letters(tmp_path):
    folder = tmp_path / "자료"
    folder.mkdir()
    (tmp_path / "명단.csv").write_text("학번,이름\n30201,강솔빛\n", encoding="utf-8")
    (folder / normalize("NFD", "강솔빛 상담.txt")).write_text("강솔빛 학생 상담", encoding="utf-8")
    room = Room(folder, tmp_path / "home", "시험")
    room.learn(tmp_path / "명단.csv")
    room.bring()
    assert [p.name for p in room.files()] == ["[학생1] 상담.txt"]
    room.guard.close()


def test_original_folder_is_known_in_other_spellings(room):
    def run(command):
        return room.answer({"hook_event_name": "PreToolUse", "tool_name": "Bash", "tool_input": {"command": command}})

    assert (
        run(f"cat '{normalize('NFD', str(room.folder))}/a'")
        and run("cat " + str(room.folder).replace("/", "\\\\"))
        and not run("ls")
    )


def test_open_result_does_not_stop_the_others(room, monkeypatch):
    """윈도에서 엑셀로 열어 둔 결과는 바꿀 수 없다."""
    for name in ("가.txt", "나.txt"):
        (room.work / name).write_text("하나", encoding="utf-8")
    room.collect()
    for name in ("가.txt", "나.txt"):
        (room.work / name).write_text("둘", encoding="utf-8")
    move, busy = shutil.move, room.folder / "AI 결과/가.txt"

    def locked(source, target):
        if Path(target) == busy:
            raise PermissionError
        return move(source, target)

    monkeypatch.setattr(shutil, "move", locked)
    room.collect()
    assert [
        (room.folder / "AI 결과" / name).read_text(encoding="utf-8") for name in ("가.txt", "가 (2).txt", "나.txt")
    ] == ["하나", "둘", "둘"]


def say(room, text, **more):
    return room.answer({"hook_event_name": "UserPromptSubmit", "prompt": text, **more})


def test_copies_hold_no_real_name(room):
    names = [str(p.relative_to(room.work)) for p in room.files()]
    text = "\n".join(
        [
            *names,
            *(line for p in room.files() for line in privacy.extract(p)[0]),
            str(privacy.extract(room.work / "성적.xlsx")),
        ]
    )
    assert len(names) == 2 and not any(name in text for name in ("김민준", "이서연", "박도윤", "30201"))


def test_prompt_is_stopped_then_sent_masked(room):
    out = say(room, "이서연 학생 정리해 줘")
    assert out["decision"] == "block" and out["hookSpecificOutput"]["suppressOriginalPrompt"]
    sent = say(room, "ㅇ")["hookSpecificOutput"]["additionalContext"]
    assert "[학생2] 학생 정리해 줘" in sent and "이서연" not in sent
    assert say(room, "ㅇ") == {}  # 한 번 보낸 말은 다시 보내지 않는다
    assert say(room, "표로 만들어 줘") == {} and say(room, "[학생2] 다시") == {}
    assert say(room, "이거 봐", attachments=[{"type": "image"}])["decision"] == "block"


def test_window_sends_the_masked_words_by_itself(room):
    """창에서 쓰는 Claude Code는 막힌 말을 입력칸에 되돌려 놓는다. 가린 말은 따로 보내고, 남은 글 뒤에 친 말만 새 말로 본다."""
    room.direct = True

    def type_in(text):
        event = {"hook_event_name": "UserPromptSubmit", "prompt": text, "session_id": "가"}
        return room.answer(event), room.answer({**event, "hook_event_name": "Wake"}).get("text")

    first = "이서연 학생 정리해 줘"
    out, sent = type_in(first)
    assert out["decision"] == "block" and "[학생2] 학생 정리해 줘" in sent and "이서연" not in sent
    assert type_in(sent) == ({}, None)  # 가려 보낸 말도 훅을 한 번 더 거친다
    out, sent = type_in(first + "표로 만들어 줘")
    assert out["decision"] == "block" and sent.endswith("표로 만들어 줘") and "정리해" not in sent
    out, sent = type_in(first + "표로 만들어 줘가려: 운동장")
    assert "앞으로 가립니다: 운동장" in out["reason"] and sent is None
    assert "비우고" in type_in(first + "표로 만들어 줘가려: 운동장/clear")[0]["reason"]
    assert type_in("고마워") == ({}, None)
    out, sent = type_in(first)
    assert sent and type_in(first)[1]  # 같은 말을 또 보낼 수도 있다


def test_late_name_is_masked_in_placed_copies(room):
    (room.folder / "메모.txt").write_text("별빛이가 숙제를 안 냄\n", encoding="utf-8")
    room.bring()
    say(room, "가려: 별빛")
    assert "별빛" not in (room.work / "메모.txt").read_text(encoding="utf-8")
    assert room.collect() == []  # 가리개가 고친 것은 AI의 결과가 아니다


def test_results_come_back_and_originals_stay(room):
    before = {p: p.read_bytes() for p in room.folder.rglob("*") if p.is_file()}
    book = load_workbook(room.work / "성적.xlsx")
    book.active["C2"] = "[학생1] 우수"
    book.save(room.work / "성적.xlsx")
    (room.work / "정리 [학생1].md").write_text("[학생1]은 [학번1]", encoding="utf-8")
    (room.work / "일.py").write_text("print(1)", encoding="utf-8")
    assert "성적.xlsx" in room.answer({"hook_event_name": "Stop"})["systemMessage"]
    assert load_workbook(room.folder / "AI 결과/성적.xlsx").active["C2"].value == "김민준 우수"
    made = room.folder / "AI 결과/정리 김민준.md"
    assert made.read_text(encoding="utf-8") == "김민준은 30201"
    assert all(p.read_bytes() == data for p, data in before.items()) and not (room.folder / "AI 결과/일.py").exists()
    made.write_text("선생님이 고침", encoding="utf-8")  # 선생님이 고친 결과는 덮지 않는다
    (room.work / "정리 [학생1].md").write_text("[학생1] 다시", encoding="utf-8")
    assert room.collect() == [str(Path("AI 결과/정리 김민준 (2).md"))]
    assert made.read_text(encoding="utf-8") == "선생님이 고침"


def test_reopening_keeps_every_result(room):
    copy, result = room.work / "성적.xlsx", room.folder / "AI 결과/성적.xlsx"

    def write(path, cell, value):
        book = load_workbook(path)
        book.active[cell] = value
        book.save(path)

    write(copy, "C2", "우수")
    assert room.collect() == [str(Path("AI 결과/성적.xlsx"))]
    write(result, "C3", "이서연 격려")  # 선생님이 결과를 고친 뒤 다시 연다
    mine = result.read_bytes()
    assert room.bring() == (2, PHOTO) and room.collect() == []
    assert load_workbook(copy).active["C2"].value is None  # 원본의 사본은 늘 원본대로다
    again = room.work / "AI 결과/성적.xlsx"  # 지난 결과는 보통 자료처럼 가려 놓는다
    assert [load_workbook(again).active[c].value for c in ("C2", "C3")] == ["우수", "[학생2] 격려"]
    write(again, "C4", "전학")
    assert room.collect() == [str(Path("AI 결과/성적 (2).xlsx"))] and result.read_bytes() == mine
    write(again, "C4", "복학")  # 이 창에서 놓은 것은 새 판으로 바꾼다
    assert room.collect() == [str(Path("AI 결과/성적 (2).xlsx"))]
    assert load_workbook(room.folder / "AI 결과/성적 (2).xlsx").active["C4"].value == "복학"
    (room.work / "메모.md").write_text("[학생99]", encoding="utf-8")
    assert room.collect() == [str(Path("AI 결과/메모.md")) + " (되돌리지 못한 표시: [학생99])"]


def test_renamed_copy_does_not_stop_reopening(room):
    (room.work / "성적.xlsx").rename(room.work / "새 성적.xlsx")
    room.collect()
    room.bring()
    assert {"성적.xlsx", "AI 결과/새 성적.xlsx"} <= {p.relative_to(room.work).as_posix() for p in room.files()}


def test_late_name_never_stays(room):
    (room.folder / "운동장/안").mkdir(parents=True)
    (room.folder / "운동장/안/글.txt").write_text("오늘 할 일", encoding="utf-8")
    (room.folder / "표.json").write_text('{"운동장": 1}', encoding="utf-8")
    room.bring()
    say(room, "가려: 운동장")
    assert not any("운동장" in str(p) for p in room.work.rglob("*"))
    assert not any("운동장" in "".join(privacy.extract(p)[0]) for p in room.files())


def test_only_checked_files_stay(room, monkeypatch):
    """살펴서 깨끗한 파일만 AI 자리에 남는다. 아직 옮기지 못한 결과는 지우지 않고 따로 둔다."""
    (room.folder / "붙음.txt").write_text("운동장동장", encoding="utf-8")
    (room.folder / "표.json").write_text('{"운동장": 1}', encoding="utf-8")
    room.bring()
    (room.work / "초안.json").write_text('{"초안":', encoding="utf-8")  # AI가 쓰다 만 파일은 있어도 된다
    (room.work / "표.json").write_text('{"운동장": 2}', encoding="utf-8")
    call = room.guard.call

    def broken(method, params):
        # 가리개는 다 가리지 못한 파일을 거절할 수 있다
        if method == "restore" and "files" in params or params.get("reapply"):
            raise Fault("file_error")
        return call(method, params)

    with monkeypatch.context() as patch:
        patch.setattr(room.guard, "call", broken)
        say(room, "가려: 운동장, 동장")
    assert (
        (room.work / "초안.json").exists()
        and not (room.work / "붙음.txt").exists()
        and not (room.work / "표.json").exists()
    )
    assert [p.read_text(encoding="utf-8") for p in (room.base / "따로 둔 것").iterdir()] == ['{"운동장": 2}']
    message = room.answer({"hook_event_name": "Stop"})["systemMessage"]
    assert "따로 둔 것" in message and "옮기지 못했습니다: 초안.json" in message and "옮겨 두었습니다" not in message
    for _ in range(2):  # 다시 열 때도 같다
        room.bring()
        assert (room.work / "초안.json").exists()
        assert not any("운동장" in p.read_text(encoding="utf-8") for p in room.files() if p.suffix != ".xlsx")


def test_files_made_by_ai_are_looked_at_too(room):
    """AI가 자리에 만든 파일은 가린 사본이 아니다. 읽을 때마다, 이름을 새로 알 때마다 살핀다."""
    made = room.work / "출석부.csv"
    made.write_text("학번\n30201\n", encoding="utf-8")  # 학년, 반, 번호를 이어 붙여 만든 학번
    out = room.answer(
        {
            "hook_event_name": "PostToolUse",
            "tool_name": "Read",
            "tool_input": {"file_path": str(made)},
            "tool_response": "학번\n30201\n",
        }
    )
    assert "30201" not in out["hookSpecificOutput"]["updatedToolOutput"]
    (room.work / "점수.json").write_text(json.dumps({"운동장": 90}), encoding="utf-8")  # \\uc6b4처럼 적힌다
    (room.work / "운동장.png").write_bytes(b"\x89PNG\xff")
    (room.work / "__운동장.txt").write_text("운동장", encoding="utf-8")
    say(room, "가려: 운동장")
    names = {p.name for p in room.work.rglob("*") if p.is_file()}
    assert not names & {"운동장.png", "__운동장.txt"}
    ((mark, score),) = json.loads((room.work / "점수.json").read_text(encoding="utf-8")).items()
    assert score == 90 and room.restore(mark) == "운동장" != mark
    assert (room.folder / "AI 결과/운동장.png").exists()


def test_marks_are_never_undone_on_the_way_to_ai(room):
    room.mask({"0": "김민준 학생이 왔다. 민준이가 웃었다."})
    for text in ("[학생이름1]팀", "[학생이름1]모둠 발표", "2026[학번1]", "[학생이름1]팀에 [학생이름1]이가 있다"):
        assert room.mask({"0": text})["0"] == text
    assert room.mask({"0": "[학생이름1]팀 이서연"})["0"] == "[학생이름1]팀 [학생2]"


def test_long_prompt_waits_for_yes(room):
    (room.folder / "선생님 말.txt").write_text("회의", encoding="utf-8")
    room.bring()
    before = room.files()
    say(room, "김민준 학생 " + "가나다라 " * 2500)
    assert room.files() == before
    assert "선생님 말 (2).txt" in say(room, "ㅇ")["hookSpecificOutput"]["additionalContext"]
    assert (room.work / "선생님 말.txt").read_text(encoding="utf-8") == "회의" and room.collect() == []


def test_names_in_folders_and_keys(room):
    (room.folder / "운동장").mkdir()
    (room.folder / "운동장/글.txt").write_text("오늘 할 일", encoding="utf-8")
    (room.folder / "점수.json").write_text('{"이서연": 90, "메모": "김민준 학생"}', encoding="utf-8")
    assert room.bring()[1] == PHOTO and (room.work / "운동장/글.txt").exists()
    copy = room.work / "점수.json"
    assert json.loads(copy.read_text(encoding="utf-8")) == {"[학생2]": 90, "메모": "[학생1] 학생"}
    copy.write_text('{"[학생2]": 95}', encoding="utf-8")
    room.collect()
    assert json.loads((room.folder / "AI 결과/점수.json").read_text(encoding="utf-8")) == {"이서연": 95}
    out = say(room, "가려: 운동장")
    assert "가렸습니다" in out["reason"] and not any("운동장" in str(p) for p in room.work.rglob("*"))


def test_tools(room):
    def tool(when, name, **more):
        return room.answer({"hook_event_name": when, "tool_name": name, "tool_input": {}, **more}).get(
            "hookSpecificOutput", {}
        )

    assert (
        tool("PreToolUse", "Read", tool_input={"file_path": str(room.folder / "성적.xlsx")})["permissionDecision"]
        == "deny"
    )
    assert (
        tool("PreToolUse", "Bash", tool_input={"command": f"cat '{room.folder}/성적.xlsx'"})["permissionDecision"]
        == "deny"
    )
    assert tool("PreToolUse", "Read", tool_input={"file_path": str(room.work / "성적.xlsx")}) == {}
    out = tool("PostToolUse", "Bash", tool_response={"stdout": "이서연 010-1234-5678", "interrupted": False})
    assert out["updatedToolOutput"] == {"stdout": "[학생2] [전화1]", "interrupted": False}
    out = tool("PostToolUse", "mcp__x__y", tool_response={"이서연": 30202, "n": 3, "ok": True})
    assert out["updatedToolOutput"] == {"[학생2]": "[학번2]", "n": 3, "ok": True}
    out = tool("PostToolUse", "Read", tool_input={"file_path": "/어디/밖.txt"}, tool_response="이서연 결석")
    assert out["updatedToolOutput"] == "[학생2] 결석"
    out = tool(
        "PostToolUse", "mcp__x__y", tool_input={"file_path": str(room.work / "성적.xlsx")}, tool_response="이서연 결석"
    )
    assert out["updatedToolOutput"] == "[학생2] 결석"  # 사본의 경로를 받는 도구라고 답까지 사본의 글은 아니다
    for mark in "\n/":
        ids = mark.join(str(30201 + n % 3) for n in range(400))
        assert "3020" not in tool("PostToolUse", "Bash", tool_response=ids)["updatedToolOutput"]
    picture = "\n".join(["iVBORw0KGgoAAAANSUhEUg30202AAAB" + "A" * 45] * 40)
    # 그림은 학번으로 잘못 보지 않고 통째로 뺀다
    assert "3020" not in str(tool("PostToolUse", "Bash", tool_response=picture)["updatedToolOutput"])
    assert "서연" not in str(tool("PostToolUse", "Bash", tool_response={"stdout": "이서연서연", "n": 1}))
    out = tool("PostToolUse", "Bash", tool_response="[학생1]과 다툼. [학생이름1]이가 먼저 사과함.")
    assert out == {}  # 이미 가린 글은 그대로다
    assert (
        room.answer({"hook_event_name": "MessageDisplay", "delta": "[학생2]은 잘함"})["hookSpecificOutput"][
            "displayContent"
        ]
        == "이서연은 잘함"
    )


def test_name_already_sent_needs_a_new_talk(room):
    """뒤늦게 가린 이름이 지난 말이나 도구 결과로 이미 나갔으면 그 대화를 더 잇지 않는다."""
    assert say(room, "급식실 청소 계획 써 줘", session_id="가") == {}
    room.answer(
        {
            "hook_event_name": "PostToolUse",
            "tool_name": "Bash",
            "tool_input": {},
            "tool_response": "운동장 청소",
            "session_id": "나",
        }
    )
    out = room.answer(
        {
            "hook_event_name": "PostToolUse",
            "tool_name": "Bash",
            "tool_input": {},
            "tool_response": json.dumps({"n": "급식실\u2028김민준"}),
            "session_id": "라",
        }
    )
    assert "급식실" in str(out) and "[학생1]" in str(out)  # json이 이스케이프로 적은 글자도 알아본다
    say(room, "가려: 급식실, 운동장", session_id="다")
    for old in ("가", "나", "라"):
        assert "새 대화" in say(room, "그 학생은?", session_id=old)["reason"]
    # 막힌 말은 새 대화에서 이어 보낸다
    assert "그 학생은?" in say(room, "ㅇ", session_id="다")["hookSpecificOutput"]["additionalContext"]
    assert say(room, "다음은?", session_id="다") == {}


@pytest.mark.parametrize("at", ["mask", "없음"])  # 가릴 말이 확정된 뒤에, 또는 확정되기 전에 답이 끊긴다
def test_nothing_goes_until_the_guard_is_well_again(room, monkeypatch, at):
    (room.folder / "메모.txt").write_text("운동장 청소", encoding="utf-8")
    room.bring()
    call, down = room.guard.call, True

    def flaky(method, params):
        if down and method != at:
            raise Fault("답 없음")
        return call(method, params)

    monkeypatch.setattr(room.guard, "call", flaky)
    with pytest.raises(Fault):
        say(room, "가려: 운동장")  # 확정은 되었는데 답을 끝까지 받지 못했다
    # 도구는 이미 돌았다. 막아도 결과가 가므로 꼴은 두고 글만 지운 것으로 바꾼다
    out = room.answer(
        {
            "hook_event_name": "PostToolUse",
            "tool_name": "Read",
            "tool_input": {"file_path": str(room.work / "메모.txt")},
            "tool_response": {"type": "text", "file": {"content": "운동장 청소", "numLines": 1}},
        }
    )
    made = out["hookSpecificOutput"]["updatedToolOutput"]
    assert made["type"] == "text" and made["file"]["numLines"] == 1 and "운동장" not in str(made)
    with pytest.raises(Fault):
        room.gate({"messages": [{"role": "user", "content": "운동장"}]})
    down = False
    assert say(room, "자료 읽어 줘") == {} and "운동장" not in (room.work / "메모.txt").read_text(encoding="utf-8")


def test_answer_to_another_question_is_not_taken():
    guard = Guard([sys.executable, "-c", 'input(); print(\'{"id": 7, "result": {}}\')'])
    with pytest.raises(Fault):
        guard.call("check", {})
    guard.close()


def test_pictures_are_never_shown_to_ai(tmp_path):
    """그림이 든 문서도 가린 사본으로 놓되, 그림은 살필 수 없으므로 AI가 꺼내 보지 못하게 한다."""
    folder = tmp_path / "자료"
    folder.mkdir()
    picture = tmp_path / "로고.png"
    Image.new("RGB", (8, 8), "red").save(picture)
    book = Workbook()
    book.active["A1"] = "김민준 학생"
    book.active.add_image(Picture(str(picture)), "B2")
    book.save(folder / "안내.xlsx")
    room = Room(folder, tmp_path / "home", "시험")
    try:
        assert room.bring() == (1, []) and "안내.xlsx" in room.report()
        # 꺼낸 그림
        for name, tool in (
            ("그림.png", "Read"),
            ("그림.dat", "Read"),
            ("그림.pdf", "Read"),
            ("그림.png", "view_image"),
        ):
            (room.work / name).write_bytes(picture.read_bytes())
            event = {
                "hook_event_name": "PreToolUse",
                "tool_name": tool,
                "tool_input": {"file_path" if tool == "Read" else "path": str(room.work / name)},
            }
            assert room.answer(event)["hookSpecificOutput"]["permissionDecision"] == "deny"
        code = base64.b64encode(picture.read_bytes()).decode()
        for text in (code, "data:image/png;base64," + code):
            out = room.answer(
                {
                    "hook_event_name": "PostToolUse",
                    "tool_name": "Bash",
                    "tool_input": {},
                    "tool_response": {"stdout": text},
                }
            )
            assert code not in str(out["hookSpecificOutput"]["updatedToolOutput"])
        assert (
            room.answer(
                {
                    "hook_event_name": "PreToolUse",
                    "tool_name": "Read",
                    "tool_input": {"file_path": str(room.work / "안내.xlsx")},
                }
            )
            == {}
        )
        made = load_workbook(room.work / "안내.xlsx")
        made.active["A2"] = "[학생1] 확인"
        made.save(room.work / "안내.xlsx")
        room.collect()
        done = load_workbook(folder / "AI 결과/안내.xlsx").active
        assert done["A2"].value == "김민준 확인" and len(done._images) == 1
    finally:
        room.guard.close()


def test_codex_settings_do_not_split_the_path(room):
    """Codex는 -c의 키를 따옴표와 상관없이 점마다 나눈다. '.aegis'가 든 길은 값에 있어야 한다."""
    options = codex(room, "http://127.0.0.1:1/t/", ["exec"])
    items = [value for word, value in zip(options, options[1:]) if word == "-c"]
    assert not any('"' in item.partition("=")[0] for item in items)
    trusted = next(item for item in items if item.startswith("projects="))
    assert tomllib.loads(trusted) == {"projects": {str(room.work): {"trust_level": "trusted"}}}


def test_codex_shapes(room):
    def ask(name, **more):
        event = {"hook_event_name": name, **more}
        return for_codex(room, event, room.answer(event))

    assert "hookSpecificOutput" not in ask("UserPromptSubmit", prompt="김민준 학생")
    assert "[학생1] 학생" in ask("UserPromptSubmit", prompt="ㅇ")["hookSpecificOutput"]["additionalContext"]
    assert "김민준은 잘함" in ask("Stop", last_assistant_message="[학생1]은 잘함")["systemMessage"]
    room.smooth, room.passed = True, True  # 요청이 문을 지나는 것을 보았으면 막지 않고 알리기만 한다
    out = ask("UserPromptSubmit", prompt="김민준 학생")
    assert out.keys() == {"systemMessage"} and "[학생1] 학생" in out["systemMessage"]
    room.passed = False
    assert ask("PreToolUse", tool_name="Bash", tool_input={"command": "ls"})["decision"] == "block"


def test_codex_requests_are_masked_at_the_gate(room):
    body = {
        "model": "m",
        "instructions": "너는 Codex다",
        "max_output_tokens": 30201,
        "input": [
            {"type": "additional_tools", "role": "developer", "tools": [{"name": "exec", "description": "강민서"}]},
            {"type": "message", "role": "user", "content": [{"type": "input_text", "text": "김민준 어때?"}]},
            {"type": "reasoning", "id": "r", "summary": [], "encrypted_content": "30201"},
            {"type": "function_call", "call_id": "30201", "name": "exec", "arguments": '{"cmd": "grep 이서연"}'},
            {
                "type": "local_shell_call",
                "call_id": "b",
                "action": {"data": "이서연", "번호": 30202, "박도윤": [True, 7]},
            },
            {"type": "function_call", "call_id": "d", "name": "x", "arguments": '{"number":30202}'},
            {"type": "function_call_output", "call_id": "e", "output": "크기 9\n/9j/" + "Ab1+" * 60 + " 끝"},
            {"type": "function_call_output", "call_id": "30201", "output": "서하늘 010-1234-5678"},
            {
                "type": "custom_tool_call_output",
                "call_id": "c",
                "output": [
                    {"type": "input_text", "text": "박도윤"},
                    {"type": "input_image", "image_url": "data:image/png;base64,x"},
                ],
            },
        ],
    }
    out = room.gate(body)
    text = json.dumps(out["input"], ensure_ascii=False)
    assert not [w for w in ("김민준", "이서연", "박도윤", "서하늘", "1234-5678", "30202", "base64") if w in text]
    assert out["max_output_tokens"] == 30201 and out["input"][2] == body["input"][2]
    assert out["input"][3]["call_id"] == "30201" and out["input"][4]["action"]["[학생3]"] == [True, 7]
    assert json.loads(out["input"][5]["arguments"])["number"].startswith("[학번")
    assert "Ab1+" not in text and out["input"][6]["output"].endswith(" 끝")
    lines = ("Ab1+" * 19 + "\n") * 6
    for blob in ("Ab1+" * 60, lines, lines.replace("\n", "\n  "), lines.replace("\n", "\\n")):
        for tail in ("010-7777-8888", "PASS"):
            ask = {"input": [{"type": "function_call_output", "call_id": "f", "output": f"{blob}\n{tail}"}]}
            said = room.gate(ask)["input"][0]["output"]
            assert "Ab1+" not in said and "8888" not in said and ("PASS" in said) == (tail == "PASS")
    twice = {"input": [{"type": "function_call", "arguments": '{"cmd":"박도윤","cmd":"ls"}'}]}
    assert "박도윤" not in str(room.gate(twice))
    schema = {
        "text": {"format": {"schema": {"properties": {"이서연": {"enum": ["박도윤", "하"]}}, "required": ["이서연"]}}}
    }
    schema = json.dumps(room.gate(schema), ensure_ascii=False)
    assert "이서연" not in schema and "박도윤" not in schema and '"하"' in schema
    # 앱이 쓴 자리에서 지나친 이름도 선생님이 친 말에서는 찾는다
    assert "강민서" in text
    body["input"][1]["content"][0]["text"] = "강민서"
    assert "강민서" not in json.dumps(room.gate(body)["input"][1], ensure_ascii=False)


def test_codex_gate_refuses_what_it_cannot_read(room, tmp_path, monkeypatch):
    monkeypatch.setenv("CODEX_HOME", str(tmp_path))
    to, _ = way_out_codex()
    assert to("/v1/responses", {"chatgpt-account-id": "a"}) == "https://chatgpt.com/backend-api/codex/responses"
    assert to("/v1/models?a=1", {}) == "https://api.openai.com/v1/models?a=1"
    (tmp_path / "config.toml").write_text('openai_base_url = "https://school.example/v1/"')
    assert way_out_codex()[0]("/v1/responses", {}) == "https://school.example/v1/responses"
    (tmp_path / "config.toml").write_text('model_provider = "ollama"')
    with pytest.raises(SystemExit):
        way_out_codex()
    assert way_out_codex(["exec", "--ignore-user-config"])[0]("/v1/a", {}) == "https://api.openai.com/v1/a"

    sent = []

    class Out:
        def open(self, request, timeout):
            sent.append(request.data)
            raise OSError

    room.smooth, room.passed = True, False
    server = serve(room, "t", for_codex, (to, Out()))

    def ask(body, **headers):
        url = f"http://127.0.0.1:{server.server_port}/v1/responses"
        with pytest.raises(HTTPError) as error:
            build_opener(ProxyHandler({})).open(Request(url, body, headers))
        return error.value.code

    try:
        assert ask(None, Upgrade="websocket") == 426 and ask(b"\x28\xb5\x2f\xfd") == 400 and not sent
        assert ask(json.dumps({"input": "김민준"}).encode()) == 502 and "[학생1]" in sent[0].decode()
    finally:
        server.shutdown()
        server.server_close()


def test_다시_가리는_사이에_더_쓴_것은_덮지_않는다(room, monkeypatch):
    note = room.work / "메모.txt"
    note.write_text("급식실 이야기", encoding="utf-8")
    copies = room.copies

    def slow(files, *more, **kept):
        made = copies(files, *more, **kept)
        if note.exists():
            note.write_text("급식실 이야기\n더 쓴 줄", encoding="utf-8")
        return made

    monkeypatch.setattr(room, "copies", slow)
    say(room, "가려: 급식실")
    assert "더 쓴 줄" in (room.folder / "AI 결과/메모.txt").read_text(encoding="utf-8")


def test_명단이_바뀌면_전에_놓은_사본도_다시_가린다(tmp_path):
    folder = tmp_path / "자료"
    folder.mkdir()
    (folder / "기록.txt").write_text("812345 결석", encoding="utf-8")
    room = Room(folder, tmp_path / "home", "시험")
    room.bring()
    assert "812345" in room.files()[0].read_text(encoding="utf-8")
    room.guard.close()
    (tmp_path / "명단.csv").write_text("학번,이름\n812345,강솔빛\n", encoding="utf-8")
    room = Room(folder, tmp_path / "home", "시험")
    room.learn(tmp_path / "명단.csv")
    assert room.bring()[0] == 1 and "812345" not in room.files()[0].read_text(encoding="utf-8")
    room.learn(tmp_path / "명단.csv")
    assert room.bring()[0] == 0  # 같은 명단이면 그대로 둔다
    room.guard.close()


ROOT = Path(__file__).resolve().parents[2]
# 이 저장소의 자리와 따로 까는 묶음의 자리
TEXT_GUARD = [
    sys.executable,
    str(next(p for p in (ROOT / "aegis/examples/text_guard.py", ROOT / "rpp/examples/text_guard.py") if p.exists())),
]


def test_guard_that_only_knows_text(tmp_path):
    """글만 다루고 명단도 못 배우는 가리개로 바꿔 끼워도 할 수 있는 것만 하고 새지 않는다."""
    folder = tmp_path / "자료"
    (folder / "상담").mkdir(parents=True)
    (folder / "상담/김민준.txt").write_text("김민준 상담. 민준이가 왔다.", encoding="utf-8")
    Workbook().save(folder / "성적.xlsx")
    roster = tmp_path / "명단.csv"
    roster.write_text("학번, 이름\n30201,김민준 \n30202, 이서연\n", encoding="utf-8")
    # 글로만 보면 이스케이프된 이름을 놓친다
    (folder / "점수.json").write_text(json.dumps({"김민준": 30201}), encoding="utf-8")
    room = Room(folder, tmp_path / "home", "시험", TEXT_GUARD)
    try:
        room.learn(roster)
        assert room.bring() == (1, ["성적.xlsx", "점수.json"])
        copy = room.files()[0]
        assert "민준" not in str(copy.relative_to(room.work)) + copy.read_text(encoding="utf-8")
        assert "이서연" not in say(room, "이서연 어때?")["reason"].split("잘못")[0]
        copy.write_text(copy.read_text(encoding="utf-8") + " 끝.", encoding="utf-8")
        assert room.collect() == [str(Path("AI 결과/상담/김민준.txt"))]
        assert (folder / "AI 결과/상담/김민준.txt").read_text(encoding="utf-8") == "김민준 상담. 민준이가 왔다. 끝."
        assert "풀 수 없습니다" in say(room, "풀어: 이서연")["reason"]
        (room.work / "운동장.txt").write_text("운동장", encoding="utf-8")
        mark = copy.stem
        (room.work / "표.json").write_text(json.dumps({mark: 1}), encoding="utf-8")
        (room.work / "장소.json").write_text(json.dumps({"운동장": 1}), encoding="utf-8")
        say(room, "가려: 운동장")
        assert (
            not any("운동장" in p.name + p.read_text(encoding="utf-8") for p in room.files())
            and not (room.work / "장소.json").exists()
        )
        assert json.loads((folder / "AI 결과/표.json").read_text(encoding="utf-8")) == {"김민준": 1}
        for bad in ("학번\n1\n", ""):
            roster.write_text(bad, encoding="utf-8")
            with pytest.raises(Fault):
                room.learn(roster)
        other = Room(folder, tmp_path / "home", "시험")  # 가리개를 바꾸면 이름표가 다르므로 사본도 따로 둔다
        assert other.work != room.work and other.bring()[0] >= 3
        other.guard.close()
    finally:
        room.guard.close()


def test_이미_가린_자료를_읽을_때는_이름을_다시_찾지_않는다(room, monkeypatch):
    (room.folder / "상담.txt").write_text("김하늘 학생 상담\n별빛동아리 이야기를 함", encoding="utf-8")
    room.bring()
    asked, call = [], room.guard.call
    monkeypatch.setattr(room.guard, "call", lambda method, params: asked.append(method) or call(method, params))
    text = "\n".join(
        f"{n + 1}\t{line}"
        for n, line in enumerate(next(room.work.rglob("상담.txt")).read_text(encoding="utf-8").split("\n"))
    )
    body = {"messages": [{"role": "user", "content": [{"type": "tool_result", "tool_use_id": "t", "content": text}]}]}
    assert room.gate(body) == body and asked == ["check"]
    room.hide([word := "별빛동아리"])  # 뒤늦게 안 말은 가린다
    room.reapply()
    assert word not in str(room.gate(body))
    asked.clear()
    room.gate({"messages": [{"role": "user", "content": text + "\n최유진 결석"}]})
    assert "mask" in asked
    # 가린 줄 앞에 붙은 번호가 모두 줄 번호는 아니다
    for raw in (
        "01012345678\t[학생4] 학생 상담\n01022223333\t[학생4] 학생 상담",
        "30201\t[학생4] 학생 상담",
        "30201:",
        "010-[학생4] 학생 상담",
    ):
        raw = raw.replace("[학생4] 학생 상담", text.split("\n")[0].split("\t")[1])
        for out in (
            str(room.gate({"messages": [{"role": "user", "content": raw}]})),
            str(
                room.answer(
                    {"hook_event_name": "PostToolUse", "tool_name": "Bash", "tool_input": {}, "tool_response": raw}
                )
            ),
        ):
            assert "0101234" not in out and "30201" not in out
    room.hide(["999", "1000"])  # 줄 번호처럼 이어져도 아는 번호면 가린다
    raw = "999\t결석\n1000\t결석"
    room.note(["결석"])
    assert "999" not in str(room.gate({"messages": [{"role": "user", "content": raw}]})) and "1000" not in str(
        room.answer({"hook_event_name": "PostToolUse", "tool_name": "Bash", "tool_input": {}, "tool_response": raw})
    )
    room.broken = True
    assert "다시 열어" in say(room, "안녕")["reason"]
    for ask in (
        lambda: room.gate(body),
        lambda: room.answer({"hook_event_name": "PreToolUse", "tool_name": "Bash", "tool_input": {}}),
    ):
        with pytest.raises(Fault):
            ask()


def test_가리는_도중에_가리개가_멈춰도_먼저_놓은_사본은_남는다(room):
    placed = room.files()
    (room.folder / "새 상담.txt").write_text("김하늘 학생 상담", encoding="utf-8")
    room.guard.process.kill()
    room.guard.process.stdout.read()  # 윈도의 가상 환경은 파이썬을 한 번 더 띄워, 그 아이까지 꺼져야 닫힌다
    with pytest.raises(Gone):
        room.bring()
    assert room.files() == placed and room.state["in"]


def test_기다리다_멈춘_말은_보내지_않는다(room):
    room.direct, event = True, {"hook_event_name": "UserPromptSubmit", "session_id": "가", "prompt": "김민준 상담 정리"}
    wake = {**event, "hook_event_name": "Wake"}
    assert room.answer(event, lambda: True) == {} and room.answer(wake, lambda: True) == {"text": None}
    room.answer(event)
    assert "[학생1]" in room.answer(wake)["text"]


def test_앱_안에서_열어도_앱이_넘긴_값을_물려주지_않는다(monkeypatch):
    for name in ("CLAUDECODE", "CLAUDE_CODE_ENTRYPOINT", "CLAUDE_CODE_PROVIDER_MANAGED_BY_HOST"):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setenv("CLAUDE_CODE_MAX_OUTPUT_TOKENS", "9")
    monkeypatch.setenv("CLAUDE_CONFIG_DIR", "가")
    assert own_env()["CLAUDE_CODE_MAX_OUTPUT_TOKENS"] == "9"  # 터미널에서 선생님이 정한 값은 둔다
    monkeypatch.setenv("CLAUDE_CODE_ENTRYPOINT", "claude-desktop")
    assert [k for k in own_env() if k.startswith("CLAUDE")] == ["CLAUDE_CONFIG_DIR"]


def test_문을_지나지_않은_대화는_도구_앞에서_멈춘다(room):
    room.passed = False
    ask = {"hook_event_name": "PreToolUse", "tool_name": "Bash", "tool_input": {"command": "ls"}}
    assert (
        room.answer(ask)["continue"] is False
        and "거치지 않고" in room.report()
        and "거치지 않고" in say(room, "안녕")["reason"]
    )
    room.passed = True
    assert room.answer(ask) == {}


@pytest.mark.athena
def test_hancell_and_old_excel_are_masked_as_xlsx(tmp_path):
    import xlwt
    from test_unpack import hancell

    folder = tmp_path / "자료"
    folder.mkdir()
    rows = [["학번", "이름", "생년월일", "연락처"], ["30201", "김민준", date(2009, 3, 10), "010-1234-5678"]]
    book = Workbook()
    for row in rows:
        book.active.append(row)
    hancell(book, folder / "김민준 명단.cell")
    hancell(book, folder / "한셀이 저장한.xlsx")
    old = xlwt.Workbook()
    sheet, day = old.add_sheet("1"), xlwt.easyxf(num_format_str="yyyy-mm-dd")
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            sheet.write(r, c, value, day if isinstance(value, date) else xlwt.Style.default_style)
    old.save(str(folder / "옛 명단.xls"))
    (folder / "2010.cell").write_bytes(b"\xd0\xcf\x11\xe0" + b"\0" * 600)
    before = {p.name: p.read_bytes() for p in folder.iterdir()}
    room = Room(folder, tmp_path / "home", "시험")
    (left := room.base / "tmpabc" / "명단.xlsx").parent.mkdir()  # 지난번에 강제로 꺼지며 남은 것
    left.write_bytes(b"x")
    try:
        assert room.bring() == (3, ["2010.cell (엑셀이나 한셀에서 xlsx로 저장해 넣어 주세요)"])
        assert not left.exists()
        assert "옛 명단.xls" in (news := room.report()) and "차트" in news and "cell" not in news
        assert len(copies := room.files()) == 3 and {p.suffix for p in copies} == {".xlsx"}
        for path in copies:
            seen = path.name + str(privacy.extract(path))
            assert not [word for word in ("민준", "30201", "2009", "39882", "1234") if word in seen]
        assert room.bring()[0] == 0  # 원본이 그대로면 다시 바꾸지 않는다
        copy = next(p for p in copies if "명단" in p.name and "옛" not in p.name)
        made = load_workbook(copy)
        made.active["E1"] = made.active["B2"].value
        made.save(copy)
        assert room.collect() == [str(Path("AI 결과/김민준 명단.xlsx"))]
        done = load_workbook(folder / "AI 결과/김민준 명단.xlsx").active
        assert (done["E1"].value, done["A2"].value, done["D2"].value) == ("김민준", "30201", "010-1234-5678")
        assert {p.name: p.read_bytes() for p in folder.iterdir() if p.is_file()} == before
    finally:
        room.guard.close()


def photo(
    path, lines=("담임 김민준 선생님께 드립니다", "연락처 010-3482-1907 입니다", "학생 이서연 조퇴 부탁드려요"), **more
):
    from PIL import ImageDraw, ImageFont
    import scan

    image = Image.new("RGB", (900, 90 * len(lines) + 60), "white")
    font = ImageFont.truetype(str(scan.FONT), 34)
    for n, line in enumerate(lines):
        ImageDraw.Draw(image).text((60, 40 + n * 90), line, "black", font)
    image.save(path, **more)
    return image


def asked(tool, path):
    return {
        "hook_event_name": "PreToolUse",
        "tool_name": tool,
        "tool_input": {"file_path" if tool == "Read" else "path": str(path)},
    }


def carried(raw, kind="image/png"):
    """앱이 그림을 실어 보내는 두 가지 꼴. Claude Code와 Codex."""
    code = base64.b64encode(raw).decode()
    return (
        {"messages": [{"role": "user", "content": [
            {"type": "tool_result", "tool_use_id": "t", "content": [
                {"type": "image", "source": {"type": "base64", "media_type": kind, "data": code}}]}]}]},
        {"input": [{"type": "function_call_output", "call_id": "c", "output": [
            {"type": "input_image", "image_url": f"data:{kind};base64,{code}"}]}]},
    )  # fmt: skip


@pytest.mark.parametrize("name", ["김민준 결석계.png", "김민준 결석계.jpg"])
@photos
def test_사진은_표시로_바꾼_것만_AI에_간다(tmp_path, name):
    import scan

    folder = tmp_path / "자료"
    folder.mkdir()
    photo(folder / name)
    room = Room(folder, tmp_path / "home", "시험")
    try:
        assert room.bring() == (1, [])
        assert name in room.report()  # 얼굴과 손글씨는 가리지 못한다고 알린다
        [placed] = room.files()
        assert "민준" not in placed.name and placed.suffix in (".png", ".jpg")
        text = scan.look(str(placed))[0]["text"]
        assert not re.search("민준|서연|3482|1907", text) and "[전화1]" in text and "조퇴" in text, text
        for tool in ("Read", "view_image"):
            assert room.answer(asked(tool, placed)) == {}
        for body in carried(placed.read_bytes()):
            assert room.gate(body) == body
        # 원본과, 놓은 뒤에 달라진 그림은 가지 않는다
        for raw in ((folder / name).read_bytes(), placed.read_bytes() + b"x"):
            for body in carried(raw):
                assert base64.b64encode(raw).decode() not in json.dumps(room.gate(body))
        placed.write_bytes((folder / name).read_bytes())
        for tool in ("Read", "view_image"):
            assert room.answer(asked(tool, placed))["hookSpecificOutput"]["permissionDecision"] == "deny"
    finally:
        room.guard.close()


@photos
def test_사진_부품을_깔지_않았으면_사진을_넣지_않고_알린다(tmp_path, monkeypatch):
    folder = tmp_path / "자료"
    folder.mkdir()
    photo(folder / "쪽지.png")
    (folder / "글.txt").write_text("김민준 상담", encoding="utf-8")
    room = Room(folder, tmp_path / "home", "시험")
    try:
        assert room.bring() == (2, [])
        [placed] = [path.read_bytes() for path in room.files() if path.suffix == ".png"]
        room.report()
        monkeypatch.setattr("room.photo_parts", lambda: False)  # 사진용으로 깔았다가 기본으로 다시 깐 때
        count, [skipped] = room.bring()
        assert count == 0 and skipped == "쪽지.png (사진용으로 깔아야 넣습니다)"
        told = room.report()
        assert [path.suffix for path in room.files()] == [".txt"] and "그대로 보입니다" not in told
        assert "uv tool install --reinstall" in told and "[photo]" in told  # 까는 명령을 그대로 알린다
        for body in carried(placed):  # 이어 연 대화에 남은 사진도 가지 않는다
            assert base64.b64encode(placed).decode() not in json.dumps(room.gate(body))
    finally:
        room.guard.close()


@photos
def test_늦게_안_이름은_놓은_사진에서도_가린다(tmp_path):
    import scan

    folder = tmp_path / "자료"
    folder.mkdir()
    photo(folder / "쪽지.png", ["도서관 자리는 솔바람 옆입니다", "내일까지 정리해 주세요"])
    room = Room(folder, tmp_path / "home", "시험")
    try:
        room.bring()
        [placed] = room.files()
        old = placed.read_bytes()
        assert "솔바람" in scan.look(str(placed))[0]["text"]
        room.hide(["솔바람"])
        # 이미 대화에 든 그림도 다음 요청부터는 빠진다
        for body in carried(old):
            assert base64.b64encode(old).decode() not in json.dumps(room.gate(body))
        room.reapply()
        [placed] = room.files()
        assert "솔바람" not in scan.look(str(placed))[0]["text"]
        for body in carried(placed.read_bytes()):
            assert room.gate(body) == body
        assert room.collect() == [] and not (folder / "AI 결과").exists()
    finally:
        room.guard.close()


@photos
def test_그림으로_줄_수_없는_사진은_읽은_글만_놓는다(tmp_path, monkeypatch):
    """여러 쪽을 담은 tiff와, 표시를 적지 못한 사진."""
    import scan

    folder = tmp_path / "자료"
    folder.mkdir()
    pages = [photo(tmp_path / f"{n}.png", [f"{n}쪽 학생 이서연 결석"]).copy() for n in (1, 2)]
    pages[0].save(folder / "묶음.tif", save_all=True, append_images=pages[1:])
    photo(folder / "한 장.png")

    def broken(*args):
        raise ValueError("맞추지 못했다")

    monkeypatch.setattr(scan, "show", broken)
    room = Room(folder, tmp_path / "home", "시험")
    try:
        assert room.bring() == (2, [])
        assert [p.name for p in room.files()] == ["묶음.tif.md", "한 장.png.md"]
        texts = [p.read_text(encoding="utf-8") for p in room.files()]
        assert "2쪽" in texts[0] and "조퇴" in texts[1]
        assert not any(re.search("민준|서연|3482", text) for text in texts), texts
    finally:
        room.guard.close()


@photos
def test_다시_열어도_그대로인_사진은_새로_읽지_않는다(tmp_path, monkeypatch):
    import scan

    folder = tmp_path / "자료"
    folder.mkdir()
    photo(folder / "쪽지.png")
    room = Room(folder, tmp_path / "home", "시험")
    room.bring()
    [placed] = room.files()
    room.guard.close()
    monkeypatch.setattr(scan, "look", None)
    room = Room(folder, tmp_path / "home", "시험")
    try:
        assert room.bring() == (0, [])
        for body in carried(placed.read_bytes()):  # 이어서 여는 대화에 든 그림
            assert room.gate(body) == body
    finally:
        room.guard.close()


@photos
def test_놓은_사진은_앱이_다시_적지_않을_만큼_작다(tmp_path):
    """Claude Code는 큰 그림을 다시 적어 보낸다. 그러면 우리가 놓은 것인지 알 수 없어 문이 막는다."""
    import random

    folder = tmp_path / "자료"
    folder.mkdir()
    image = photo(tmp_path / "a.png").resize((3000, 1100))
    noise = Image.frombytes("RGB", (3000, 1100), random.Random(1).randbytes(3000 * 1100 * 3))
    Image.blend(image, noise, 0.3).save(folder / "거친 사진.jpg", quality=95)
    room = Room(folder, tmp_path / "home", "시험")
    try:
        room.bring()
        [placed] = room.files()
        assert placed.suffix == ".jpg" and placed.stat().st_size < 500_000 and max(Image.open(placed).size) <= 2000
        for body in carried(placed.read_bytes(), "image/jpeg"):
            assert room.gate(body) == body
    finally:
        room.guard.close()


@photos
def test_읽는_사이에_바뀐_사진은_새_사진으로_그리지_않는다(tmp_path, monkeypatch):
    import scan

    folder = tmp_path / "자료"
    folder.mkdir()
    photo(folder / "쪽지.png", ["도서관 자리 안내", "내일까지 정리해 주세요"])
    room = Room(folder, tmp_path / "home", "시험")
    copies = room.copies

    def swapped(*args, **more):
        photo(folder / "쪽지.png")
        return copies(*args, **more)

    monkeypatch.setattr(room, "copies", swapped)
    try:
        room.bring()
        [placed] = room.files()
        assert "도서관" in scan.look(str(placed))[0]["text"]
    finally:
        room.guard.close()


@photos
def test_명단이_바뀌면_지난_대화의_옛_사진은_보내지_않는다(tmp_path):
    folder = tmp_path / "자료"
    folder.mkdir()
    photo(folder / "쪽지.png", ["도서관 자리는 솔바람 옆입니다", "내일까지 정리해 주세요"])
    room = Room(folder, tmp_path / "home", "시험")
    room.bring()
    old = room.files()[0].read_bytes()
    room.guard.close()
    (folder / "쪽지.png").unlink()
    (tmp_path / "명단.csv").write_text("이름\n솔바람\n", encoding="utf-8")
    room = Room(folder, tmp_path / "home", "시험")
    try:
        room.learn(tmp_path / "명단.csv")
        room.bring()
        for body in carried(old):
            assert base64.b64encode(old).decode() not in json.dumps(room.gate(body))
    finally:
        room.guard.close()


@photos
def test_다시_가리는_사이에_고친_사진은_잃지_않는다(tmp_path, monkeypatch):
    folder = tmp_path / "자료"
    folder.mkdir()
    photo(folder / "쪽지.png", ["도서관 자리는 솔바람 옆입니다", "내일까지 정리해 주세요"])
    room = Room(folder, tmp_path / "home", "시험")
    try:
        room.bring()
        [placed] = room.files()
        made = placed.read_bytes() + b"AI"
        untouched = room.untouched

        def late(path):
            same = untouched(path)
            placed.write_bytes(made)
            return same

        monkeypatch.setattr(room, "untouched", late)
        room.hide(["솔바람"])
        room.reapply()
        room.collect()
        assert made in [p.read_bytes() for p in tmp_path.rglob("*.png")]
    finally:
        room.guard.close()


@photos
def test_사진이_있으면_얼굴은_그대로_보인다고_보내기_전에_알린다(tmp_path):
    folder = tmp_path / "자료"
    folder.mkdir()
    photo(folder / "쪽지.png")
    for _ in range(2):  # 다시 열어도 알린다
        room = Room(folder, tmp_path / "home", "시험")
        try:
            room.bring()
            first = say(room, "사진을 봐 줘")
            assert "얼굴" in first["systemMessage"] and "decision" not in first
            assert "얼굴" not in str(say(room, "고마워"))
        finally:
            room.guard.close()
    room = Room(folder, tmp_path / "home", "시험")
    try:
        room.bring()
        stopped = say(room, "김민준 학생 사진을 봐 줘")
        assert "얼굴" in stopped["reason"] and "[교사1]" in stopped["reason"]
    finally:
        room.guard.close()


@photos
def test_사진을_치운_자리에_바로_저장한_것도_잃지_않는다(tmp_path, monkeypatch):
    folder = tmp_path / "자료"
    folder.mkdir()
    photo(folder / "쪽지.png", ["도서관 자리는 솔바람 옆입니다", "내일까지 정리해 주세요"])
    room = Room(folder, tmp_path / "home", "시험")
    try:
        room.bring()
        [placed] = room.files()
        made = placed.read_bytes() + b"AI"
        unlink = Path.unlink

        def busy(path, *args, **more):
            if path.name == "빼는 사진":
                placed.write_bytes(made)
            unlink(path, *args, **more)

        monkeypatch.setattr(Path, "unlink", busy)
        room.hide(["솔바람"])
        room.reapply()
        monkeypatch.undo()
        room.collect()
        assert (folder / "AI 결과/쪽지.png").read_bytes() == made
    finally:
        room.guard.close()


@photos
def test_첫_말을_멈춰도_사진_알림은_다음_말에_나온다(tmp_path):
    folder = tmp_path / "자료"
    folder.mkdir()
    photo(folder / "쪽지.png")
    room = Room(folder, tmp_path / "home", "시험")
    try:
        room.bring()
        event = {"hook_event_name": "UserPromptSubmit", "prompt": "사진을 봐 줘"}
        gone = iter([False])
        room.answer(event, lambda: next(gone, True))  # 가리는 도중에 Esc로 멈췄다
        assert "얼굴" in room.answer(event)["systemMessage"]
    finally:
        room.guard.close()


def test_없는_사진을_열면_앱이_없다고_답하게_둔다(room):
    assert room.answer(asked("Read", room.work / "없는 사진.png")) == {}


@pytest.mark.skipif(sys.platform == "win32", reason="윈도는 사용자 폴더의 권한을 물려받는다")
def test_이름표와_사본은_이_PC의_다른_사용자가_읽지_못한다(room):
    home = room.home
    for folder in (room.base, home / "guard"):
        assert folder.stat().st_mode & 0o077 == 0


def ran(monkeypatch, capsys, *words):
    monkeypatch.setattr(sys, "argv", ["ai-privacy-mask", *map(str, words)])
    with pytest.raises(SystemExit) as out:
        main()
    told = capsys.readouterr()
    return out.value.code, told.out + told.err


def test_명령은_버전과_쓰는_법을_알린다(monkeypatch, capsys):
    code, told = ran(monkeypatch, capsys, "--version")
    assert code == 0 and told.startswith("ai-privacy-mask ")
    code, told = ran(monkeypatch, capsys, "--help")
    assert code == 0 and "--roster" in told and "예:" in told and "athena" not in told.lower()


@pytest.mark.parametrize("app, site", [("claude", "code.claude.com"), ("codex", "github.com/openai/codex")])
def test_앱이_없으면_어디서_까는지_알린다(tmp_path, monkeypatch, capsys, app, site):
    monkeypatch.setenv("PATH", "")
    code, told = ran(monkeypatch, capsys, tmp_path, "--app", app)
    assert code == 2 and app in told and site in told


def test_자료_안에_이름표를_두지_않는다(tmp_path, monkeypatch, capsys):
    folder = tmp_path / "자료"
    folder.mkdir()
    for home in (folder, folder / "가리개", tmp_path):
        code, told = ran(monkeypatch, capsys, folder, "--home", home)
        assert code == 2 and "겹칩니다" in told


def test_되돌린_이름이_결과_폴더_밖을_가리키지_않는다(room, tmp_path):
    for bad in ("../../밖", "..\\..\\밖", "..", "가/나"):
        made = one_name(bad)
        assert Path(made).name == made and made not in (".", "..") and "\\" not in made
    assert one_name("상담 정리..xlsx") == "상담 정리..xlsx"
    secret = tmp_path / "밖.txt"
    secret.write_text("밖의 글", encoding="utf-8")
    try:
        (room.work / "이은 글.txt").symlink_to(secret)
    except OSError:
        pytest.skip("윈도에서는 권한이 있어야 링크를 만든다")
    assert room.collect() == [] and not (room.folder / "AI 결과").exists()


def test_가릴_곳을_빠뜨려도_아는_이름이_든_요청은_보내지_않는다(room):
    assert room.left_in({"messages": [{"새 칸": {"김민준": 1}}]}) and not room.left_in(
        {"messages": [{"새 칸": "급식"}]}
    )
    with pytest.raises(Fault):
        room.gate({"messages": [], "김민준": 1})
    tools = {"tools": [{"name": "t", "input_schema": {"properties": {"김민준": {"type": "string"}}}}]}
    assert room.gate(tools)["tools"]  # 도구의 칸 이름은 앱이 정한 말이다
    # 'name'이 도구의 칸이면 그 설명은 글이다
    tools = {"tools": [{"name": "t", "input_schema": {"properties": {"name": {"description": "김민준 따위"}}}}]}
    assert "김민준" not in json.dumps(room.gate(tools), ensure_ascii=False)
    # API의 칸과 이름이 같은 도구의 칸도 그렇다
    for field in ("metadata", "required", "cache_control"):
        tools["tools"][0]["input_schema"]["properties"] = {field: {"type": "object", "description": "김민준 따위"}}
        assert "김민준" not in json.dumps(room.gate(tools), ensure_ascii=False)
    # AI에 묻는 것이 아닌 요청은 칸의 이름과 숫자까지 모두 본다
    for event in ({"name": "김민준"}, {"n": 30201}, {"metadata": {"who": "이서연"}}):
        assert room.left_in(event, every=True)
    assert not room.left_in({"name": "start", "n": 3, "ok": True}, every=True)


def test_앱의_지시문에_적힌_기억에서도_명단의_이름을_가린다(room, tmp_path):
    """앱이 지난 일을 적어 둔 기억은 지시문에 실린다. 자료와 대화에 아직 나오지 않은 학생이 거기 있을 수 있다."""
    listed = tmp_path / "명단.csv"
    listed.write_text("학번,이름\n20315,차은결\n20316,Aylin Kaya\n", encoding="utf-8")
    room.learn(listed)
    said = "You are Claude. Keep Python and Kahoot as they are.\n기억: 차은결 20315 상담함. Aylin Kaya was late. 하늘이 맑다."
    sent = room.gate({"system": [{"type": "text", "text": said}], "messages": []})["system"][0]["text"]
    assert not [w for w in ("차은결", "20315", "Aylin") if w in sent]
    assert sent.startswith("You are Claude. Keep Python and Kahoot as they are.") and sent.endswith("하늘이 맑다.")


def test_아는_이름이_든_지시문에서는_모르던_이름도_찾는다(room):
    for more in ("성명: 차은결", "담임 차은결 선생님"):
        sent = room.gate({"system": f"김민준 상담 기록\n{more}", "messages": []})["system"]
        assert "김민준" not in sent and "차은결" not in sent


def test_훅이_AI에_돌려주는_글에는_진짜_이름과_번호가_없다(room):
    """막은 까닭이나 바꾼 결과도 AI가 읽는다. 사람에게만 보이는 systemMessage와 reason은 빼고 본다."""
    real = "이서연 30202 010-1234-5678"
    tool = lambda name, given, **more: {"tool_name": name, "tool_input": given, "session_id": "가", **more}
    room.passed = True
    events = [
        {"hook_event_name": "PreToolUse", **tool("Read", {"file_path": str(room.folder / "이서연.txt")})},
        {"hook_event_name": "PreToolUse", **tool("Bash", {"command": f"cat {room.folder}/이서연.txt"})},
        {"hook_event_name": "PostToolUse", **tool("Bash", {"command": "ls"}, tool_response={"stdout": real})},
        {"hook_event_name": "PostToolUse", **tool("Read", {"file_path": "a"}, tool_response=[{"text": real}])},
    ]
    for event in events:
        told = json.dumps(room.answer(event).get("hookSpecificOutput") or {}, ensure_ascii=False)
        assert len(told) > 10, event
        assert not [w for w in ("이서연", "서연", "30202", "1234-5678") if w in told], told


def test_부호가_붙은_로마자_이름은_어떻게_적혀도_같은_이름이다(room):
    """맥은 é를 e와 부호로 나눠 적기도 한다."""
    room.hide(["José Peña"])
    asked = {"system": "José Peña", "messages": [{"role": "user", "content": "Jose\u0301 Pen\u0303a"}]}
    asked["system"] = normalize("NFD", asked["system"])
    sent = json.dumps(room.gate(asked), ensure_ascii=False)
    assert "Jos" not in sent and "Pe" not in sent


class Upstream:
    """가짜 AI 서버. 실제로 나간 요청의 본문을 모두 모은다."""

    def __init__(self):
        self.sent = []

    def open(self, request, timeout):
        self.sent.append((request.full_url, (request.data or b"").decode()))
        raise OSError


def test_나가는_요청에는_아는_이름과_번호가_없고_가리개가_멈추면_하나도_나가지_않는다(room):
    out = Upstream()
    server = serve(room, "t", lambda room, event, out: out, (lambda path, headers: "https://ai.example" + path, out))

    def ask(path, body):
        raw = body if isinstance(body, bytes) else json.dumps(body).encode()  # 앱처럼 한글을 \\u로 적어 보낸다
        with pytest.raises(HTTPError) as error:
            build_opener(ProxyHandler({})).open(Request(f"http://127.0.0.1:{server.server_port}{path}", raw))
        return error.value.code

    said = {"messages": [{"role": "user", "content": "이서연 학생 30202 전화 010-1234-5678"}]}
    try:
        for path in ("/v1/messages?beta=true", "/v1/messages/count_tokens"):
            assert ask(path, said) == 502
        assert len(out.sent) == 2
        for _, body in out.sent:
            assert json.loads(body)["messages"][0]["content"].startswith("[학생")
            assert not [
                w for w in ("이서연", "30202", "1234-5678") if w in json.dumps(json.loads(body), ensure_ascii=False)
            ]
        # AI에 묻는 것이 아닌 요청은 고치지 않고, 아는 이름이 들었으면 보내지 않는다
        assert ask("/api/event", {"prompt": "김민준"}) == 400 and ask("/api/event", b"\x1f\x8b") == 400
        assert len(out.sent) == 2 and ask("/api/event", {"event": "start"}) == 502 and len(out.sent) == 3
        room.guard.process.kill()
        room.guard.process.wait()
        said["messages"][0]["content"] += " 처음 나온 글"
        assert ask("/v1/messages", said) == 400 and len(out.sent) == 3
    finally:
        server.shutdown()
        server.server_close()
