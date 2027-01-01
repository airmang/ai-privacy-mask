"""Claude 데스크톱 앱에서 쓰는 길. 앱의 확장(mod)이 하는 물음을 차례대로 보내, 문이 내주는 것을 본다."""

import json
import os
from pathlib import Path
import signal
import subprocess
import sys
import threading
from urllib.error import HTTPError
from urllib.request import ProxyHandler, Request, build_opener

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "aegis/attach"))
from card import SEND, STOP, STOPPED
import desk
from desk import ASLEEP, Aside, DeskCard, place
from room import Room
from run import APPS, serve

TOOLS = [{"name": "AskUserQuestion", "input_schema": {}}]


class App:
    def __init__(self, folder, home):
        self.room, self.talk, self.n = Room(folder, home, "시험"), [], 0
        self.room.passed, self.room.card = False, DeskCard(self.room)
        self.room.past = self.room.card
        self.server = serve(self.room, "t", APPS["claude"][1], None, desktop=True)
        self.room.bring()

    def post(self, path, body, token="t"):
        ask = Request(
            f"http://127.0.0.1:{self.server.server_port}{path}",
            json.dumps(body).encode(),
            {"Authorization": f"Bearer {token}"},
        )
        try:
            return json.loads(build_opener(ProxyHandler({})).open(ask).read())
        except HTTPError as error:
            return error.code

    def fetch(self, path="/v1/messages", **body):
        self.n += 1
        raw = json.dumps({"model": "m", "tools": TOOLS, "messages": self.talk, **body}, ensure_ascii=False)
        out = self.post("/app", {"id": self.n, "path": path, "body": raw})
        while out.get("wait"):
            out = self.post("/app", {"id": self.n})
        return out

    def say(self, text):
        typed = self.post("/app", {"typed": text})["text"]
        out = self.post("/", {"hook_event_name": "UserPromptSubmit", "prompt": typed})
        assert "decision" not in out
        self.talk.append({"role": "user", "content": typed})
        return self.fetch()

    def choose(self, out, text):
        card = json.loads(out["text"])["content"][-1]
        self.talk.append({"role": "assistant", "content": [card]})
        event = {"tool_name": card["name"], "tool_use_id": card["id"], "tool_input": card["input"]}
        self.post("/", {"hook_event_name": "PostToolUse", **event, "tool_response": {"answers": {"q": text}}})
        said = {"type": "tool_result", "tool_use_id": card["id"], "content": text}
        self.talk.append({"role": "user", "content": [said]})
        return self.fetch()


@pytest.fixture
def app(tmp_path):
    (tmp_path / "자료").mkdir()
    (tmp_path / "자료/기록.txt").write_text("홍가온 학생은 수학을 어려워함.", encoding="utf-8")
    app = App(tmp_path / "자료", tmp_path / "집")
    yield app
    app.server.shutdown()
    app.server.server_close()
    app.room.guard.close()


def test_카드에서_보내라고_한_뒤에만_가린_요청을_내준다(app):
    out = app.say("홍가온 학생 응원 글")
    assert "body" not in out and "홍가온" in out["text"]
    sent = json.loads(app.choose(out, SEND)["body"])
    assert "홍가온" not in json.dumps(sent, ensure_ascii=False)
    assert sent["messages"][0]["content"] == "[학생1] 학생 응원 글" and len(sent["messages"]) == 1
    assert sent["system"][-1]["text"] == app.room.guide


def test_보내지_않기를_고르면_나가지_않는다(app):
    out = app.choose(app.say("홍가온 학생 응원 글"), STOP)
    assert "body" not in out and "보내지 않았습니다" in out["text"]


def test_mod가_보지_못한_말은_막는다(app):
    asleep = lambda: app.post("/", {"hook_event_name": "UserPromptSubmit", "prompt": "홍가온"}).get("reason") == ASLEEP
    app.post("/app", {"typed": "버려진 말"})
    assert asleep()
    app.say("안녕")
    assert asleep()  # 한 번 보았다고 다음 말까지 지나가지 않는다


def test_AI에_묻는_것이_아닌_요청도_아는_이름이_있으면_막는다(app):
    ask = lambda raw: app.post("/app", {"id": raw, "path": "/api/event", "body": raw})
    assert ask('{"a": "나무"}') == {"body": '{"a": "나무"}'}
    app.room.mask({"0": "홍가온 학생"})
    assert ask('{"a": "홍가온"}')["code"] == 400
    assert ask("name=%ED%99%8D")["code"] == 400  # 읽지 못하는 꼴은 보내지 않는다


def test_열쇠가_없으면_답하지_않는다(app):
    assert app.post("/app", {"shown": "[학생1]"}, "x") == 403
    assert app.post("/app", {"shown": "[학생1] 안녕"})["text"] == "홍가온 안녕"


def test_앱이_요청을_그만두면_카드의_답을_더_기다리지_않는다(app, monkeypatch):
    monkeypatch.setattr(desk, "WAIT", 0.1)
    monkeypatch.setattr(desk, "GONE", 0.3)
    app.say("홍가온 학생 응원 글")
    assert app.post("/app", {"id": "제목", "path": "/v1/messages", "body": json.dumps({"messages": app.talk})}) == {
        "wait": True
    }
    work = [t for t in threading.enumerate() if "work" in t.name]
    assert work
    for thread in work:
        thread.join(5)
        assert not thread.is_alive()


def test_가리개의_설정은_AI가_고치지_못하고_터미널로_열면_치운다(app):
    place(app.room, "http://127.0.0.1:1/", "t", {})
    own = app.room.work / ".claude"
    event = {"tool_name": "Write", "tool_use_id": "a", "tool_input": {"file_path": str(own / "settings.json")}}
    out = app.post("/", {"hook_event_name": "PreToolUse", **event})
    assert out["hookSpecificOutput"]["permissionDecision"] == "deny"
    (own / "settings.local.json").write_text("{}")
    with Aside(app.room):
        assert [p.name for p in own.rglob("*") if p.is_file()] == ["settings.local.json"]
    assert (own / "settings.json").is_file() and (own / "skills/apm-card/hooks/register.js").is_file()
    assert not app.room.files()[1:]


def test_터미널로_연_문은_앱이_묻는_것을_받지_않는다(tmp_path):
    (tmp_path / "자료").mkdir()
    room, sent = Room(tmp_path / "자료", tmp_path / "집", "시험"), []
    server = serve(room, "t", APPS["claude"][1], (lambda path, headers: sent.append(path), None))
    ask = Request(f"http://127.0.0.1:{server.server_port}/app", b'{"typed": "a"}', {"Authorization": "Bearer t"})
    with pytest.raises(HTTPError) as error:
        build_opener(ProxyHandler({})).open(ask)
    assert error.value.code == 404 and not sent
    server.shutdown()
    server.server_close()
    room.guard.close()


def test_일하다_새로_나온_내용을_보내지_않기로_하면_다음_말에도_내용이_빠진다(app):
    app.choose(app.say("응원 글"), SEND)
    app.talk.append({"role": "assistant", "content": [{"type": "tool_use", "id": "r", "name": "Bash", "input": {}}]})
    app.talk.append(
        {"role": "user", "content": [{"type": "tool_result", "tool_use_id": "r", "content": "윤서아 비밀글"}]}
    )
    out = app.fetch()
    assert "윤서아" in out["text"]
    app.talk.append(
        {"role": "assistant", "content": app.choose(out, STOP)["text"] and [{"type": "text", "text": STOPPED}]}
    )
    out = app.say("다른 일을 하자")
    sent = out.get("body") or app.choose(out, SEND)["body"]
    assert "비밀글" not in sent and "tool_result" in sent and "다른 일을 하자" in sent


def test_겹쳐_뜬_카드_하나를_승인해도_다른_카드의_이름은_다시_묻는다(app):
    first = app.say("응원 글")
    app.room.mask({"0": "윤서아 학생"})
    second = app.fetch()
    assert "윤서아" in second["text"] and "윤서아" not in first["text"]
    assert "윤서아" in app.choose(first, SEND)["text"]


def test_쓰이지_않은_말이_남아도_다음_말은_보내고_못_본_말은_막는다(app):
    for text in ("요약", "요약해 줘"):
        app.post("/app", {"typed": text})
    hook = lambda text: app.post("/", {"hook_event_name": "UserPromptSubmit", "prompt": text}).get("reason") == ASLEEP
    assert not hook("요약해 줘")
    assert hook("요약") and hook("요약해 줘")
    for text in ("표를 만들어 줘", "짧게 해 줘"):
        app.post("/app", {"typed": text})
    assert not hook("표를 만들어 줘\n\n짧게 해 줘")


def test_지난_카드의_늦은_답은_지금_말을_건드리지_않는다(app):
    old = app.say("홍가온 학생 응원 글")
    new = app.say("홍가온 학생 상담 글")
    assert "보내지 않았습니다" not in app.choose(old, STOP)["text"]
    assert app.room.card.typed == "[학생1] 학생 상담 글"
    app.choose(new, STOP)
    title = app.fetch(messages=[{"role": "user", "content": "title: [학생1] 학생 상담 글"}], tools=[])
    assert "상담" not in title.get("body", "")


def test_앱의_지시문에서는_아는_이름만_가리고_선생님의_지침에서는_새로_찾는다(app):
    guide = {"role": "system", "content": "윤문해주는 스킬"}
    mine = "<system-reminder>\n반장은 최유진 학생\n</system-reminder>"
    app.talk += [{"role": "user", "content": [{"type": "text", "text": mine}]}, guide]
    out = app.say("응원 글")
    assert "윤문해주" not in out["text"] and "최유진" in out["text"]
    guide["content"] = "홍가온 담당"
    sent = app.choose(out, SEND)["body"]
    assert "홍가온" not in sent and "최유진" not in sent


def test_카드_위의_안내를_앱이_따로_옮겨_적어도_그_말을_가리지_않는다(app):
    made = """3학년 2반 상담 기록

홍가온 학생: 진로 상담. 어머니 010-0000-1234.
서다온 학생: 모둠 활동에서 친구와 다퉜다. 솔이가 먼저 사과했다.
민하람 학생: 소리 목소리가 작아 발표를 어려워한다. 아버지 010-0000-5678.
"""
    (app.room.folder / "기록.txt").rename(app.room.folder / "상담기록.txt").write_text(made, encoding="utf-8")
    app.room.bring()
    card = app.say("응원 글")
    aside = json.loads(card["text"])["content"][0]["text"]
    assert "**소리**" in aside
    real = lambda: [p["real"] for p in app.room.past.pairs()]
    assert "소리" not in real()
    app.choose(card, STOP)
    told = [{"role": "user", "content": f"Assistant message tail (last 143 chars):\n{aside}\n\n{STOPPED}"}]
    app.fetch(messages=told, tools=[])
    assert "소리" not in real()
    assert "**소리**" not in str(app.room.past.strip({"messages": told}))


@pytest.mark.skipif(sys.platform == "win32", reason="Ctrl+C를 흉내 낼 수 없다")
def test_CtrlC로_닫으면_남은_결과를_옮기고_조용히_끝난다(tmp_path):
    (tmp_path / "자료").mkdir()
    (tmp_path / "자료/기록.txt").write_text("홍가온 학생은 수학을 어려워함.", encoding="utf-8")
    run = [sys.executable, Path(desk.__file__).with_name("run.py"), tmp_path / "자료", "--home", tmp_path / "집"]
    app = subprocess.Popen(
        [*run, "--app", "claude-desktop"], stderr=subprocess.PIPE, text=True, encoding="utf-8", start_new_session=True
    )
    while "Ctrl+C" not in app.stderr.readline():
        assert app.poll() is None
    work = next((tmp_path / "집/rooms").glob("*/work"))
    (work / "안내.txt").write_text("[학생1] 안내", encoding="utf-8")
    os.killpg(app.pid, signal.SIGINT)  # 터미널은 같은 창의 프로그램 모두에 보낸다
    said = app.communicate(timeout=60)[1]
    assert "Traceback" not in said and app.returncode == 0
    assert (tmp_path / "자료/AI 결과/안내.txt").read_text(encoding="utf-8") == "홍가온 안내"
