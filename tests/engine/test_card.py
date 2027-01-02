"""보내기 전 확인 카드. 앱 대신 요청과 훅을 차례대로 보내, AI로 나간 것과 나가지 않은 것을 본다."""

import json
from pathlib import Path
import sys
import threading
import time
from urllib.error import HTTPError
from urllib.request import ProxyHandler, Request, build_opener

import pytest

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "aegis/attach"))
from card import ASIDE, KEEP, OPEN, SEND, STOP, STOPPED, WRONG, Card
import room as rooms
from room import Room
from run import serve

TOOLS = [{"name": "AskUserQuestion", "input_schema": {}}]


class App:
    """Claude Code가 하는 만큼만 한다. 친 말과 답을 대화에 붙여 다시 보내고, 카드에 답하면 훅을 부른다."""

    def __init__(self, folder, home):
        self.sent, self.talk = [], []
        self.room = Room(folder, home, "시험")
        self.room.direct, self.room.passed, self.room.card = True, False, Card(self.room)
        self.room.past = self.room.card
        way = (lambda path, headers: "https://ai.example" + path, self)
        self.server = serve(self.room, "t", lambda room, event, out: out, way)
        self.room.bring()
        self.post("/api/hello", None, "HEAD")

    def open(self, request, timeout):
        self.sent.append(json.loads(request.data))
        raise OSError

    def post(self, path, body, method="POST"):
        url = f"http://127.0.0.1:{self.server.server_port}{path}"
        raw = None if body is None else json.dumps(body).encode()
        try:
            return json.loads(build_opener(ProxyHandler({})).open(Request(url, raw, method=method)).read() or b"null")
        except HTTPError as error:
            return error.code

    def ask(self, **more):
        return self.post("/v1/messages?beta=true", {"model": "m", "tools": TOOLS, "messages": self.talk, **more})

    def say(self, text):
        out = self.room.answer({"hook_event_name": "UserPromptSubmit", "prompt": text})
        assert "decision" not in out
        self.talk.append({"role": "user", "content": [{"type": "text", "text": text}]})
        return self.card(self.ask())

    def card(self, answer):
        """뜬 카드. 뜨지 않고 나갔으면 None."""
        if answer == 502:  # 가짜 AI 서버까지 갔다
            self.talk.append({"role": "assistant", "content": [{"type": "text", "text": "네"}]})
            return None
        self.talk.append({"role": "assistant", "content": answer["content"]})
        *self.told, card = answer["content"]
        return card

    def choose(self, card, text):
        question = card["input"]["questions"][0]["question"]
        event = {"tool_name": card["name"], "tool_use_id": card["id"], "tool_input": card["input"]}
        assert self.room.answer({"hook_event_name": "PreToolUse", **event}) == {}
        self.room.answer({"hook_event_name": "PostToolUse", **event, "tool_response": {"answers": {question: text}}})
        self.result(card, f'User has answered your questions: "{question}"="{text}"')
        return self.card(self.ask())

    def result(self, card, text, *more):
        block = {"type": "tool_result", "tool_use_id": card["id"], "content": text}
        self.talk.append({"role": "user", "content": [block, *more]})

    def escape(self, card):
        self.result(card, "declined", {"type": "text", "text": "[Request interrupted by user for tool use]"})

    def out(self):
        return json.dumps(self.sent, ensure_ascii=False)

    def close(self):
        self.server.shutdown()
        self.server.server_close()
        self.room.guard.close()


@pytest.fixture
def app(tmp_path):
    folder = tmp_path / "자료"
    folder.mkdir()
    (folder / "상담.txt").write_text("박도윤 학생 상담. 김민준 학생과 다툼. 010-1234-5678\n", encoding="utf-8")
    made = App(folder, tmp_path / "home")
    yield made
    made.close()


def shown(card):
    return card["input"]["questions"][0]["question"]


def options(card):
    return [option["label"] for option in card["input"]["questions"][0]["options"]]


@pytest.fixture
def listed(tmp_path):
    """모델이 '별님'을 이름으로 보지 못하지만, 이름 열에 있어 물을 수 있다."""
    folder = tmp_path / "자료"
    folder.mkdir()
    rows = ["이름,비고", "김민준,-", "박도윤,-", "이서연,-", "가람,-", "별님,결석함"]
    (folder / "출석.csv").write_text("\n".join(rows) + "\n", encoding="utf-8")
    made = App(folder, tmp_path / "home")
    yield made
    made.close()


def test_보내라고_한_뒤에만_나가고_카드는_AI가_보지_못한다(app):
    card = app.say("김민준 학생 이야기를 정리해 줘")
    assert "박도윤" in shown(card) and "김민준" in shown(card) and not app.sent
    assert app.choose(card, SEND) is None
    assert len(app.sent) == 1 and [m["role"] for m in app.sent[0]["messages"]] == ["user"]
    assert "이야기를 정리해 줘" in app.out()
    assert app.say("더 짧게 해 줘") is None  # 처음 나온 이름이 없으면 묻지 않는다
    assert not [w for w in ("김민준", "박도윤", card["id"], SEND, "answered") if w in app.out()]


def test_빠진_이름을_적으면_가리고_다시_묻는다(app):
    card = app.choose(app.say("급식실 이야기 정리해 줘"), "급식실")
    assert "급식실" in shown(card) and not app.sent
    app.choose(card, SEND)
    assert "급식실" not in app.out() and "이야기 정리해 줘" in app.out()


def test_잘못_가린_말은_풀려서_나가고_사본도_다시_만든다(app):
    card = app.choose(app.say("박도윤 학생 기록을 봐 줘"), WRONG)
    assert "박도윤" in [option["label"] for option in card["input"]["questions"][0]["options"]]
    card = app.choose(card, "박도윤")
    assert "박도윤" not in shown(card).split("보낼 말")[0] and not app.sent
    app.choose(card, SEND)
    [copy] = [p.read_text(encoding="utf-8") for p in app.room.files()]
    assert "박도윤" in copy and "김민준" not in copy and "박도윤" in app.out()


@pytest.mark.parametrize("way", ["보내지 않기", "멈추기", "이름을 더한 뒤 멈추기"])
def test_보내지_않기로_한_말은_그_뒤에도_나가지_않는다(app, way):
    card = app.say("김민준 비밀 이야기")
    if way == "보내지 않기":
        assert app.choose(card, STOP) == {"type": "text", "text": STOPPED}
    else:
        app.escape(app.choose(card, "급식실") if way == "이름을 더한 뒤 멈추기" else card)
    assert not app.sent
    app.choose(app.say("회의 준비해 줘"), SEND)
    app.say("이어서 해 줘")
    title = {"messages": [{"role": "user", "content": "제목을 지어라\n김민준 비밀 이야기\n회의 준비해 줘"}]}
    assert app.post("/v1/messages", title) == 502
    assert len(app.sent) == 3 and "회의" in app.out()
    assert not [w for w in ("비밀", "interrupted", "declined", STOPPED) if w in app.out()]


def test_함께_나가는_요청은_답을_기다리고_보내지_않으면_버린다(app):
    title = {"messages": [{"role": "user", "content": "제목을 지어라\n급식실 이야기 해 줘"}]}
    answers = []

    def start():
        thread = threading.Thread(target=lambda: answers.append(app.post("/v1/messages", title)))
        thread.start()
        time.sleep(0.5)
        return thread

    assert app.post("/v1/messages", title) == 400  # 아직 아무 말도 치지 않았다
    card = app.say("급식실 이야기 해 줘")
    waiting = start()
    assert app.post("/v1/messages/count_tokens", {"tools": TOOLS, "messages": app.talk}) == 400
    assert not answers and not app.sent
    app.choose(app.choose(card, "급식실"), SEND)
    waiting.join(20)
    assert (
        answers == [502] and len(app.sent) == 2 and "급식실" not in app.out()
    )  # 기다린 것도 새로 더한 이름까지 가린다
    card = app.say("서하준 학생 이야기")
    waiting = start()
    app.escape(card)
    assert app.say("다른 이야기") and len(app.sent) == 2
    waiting.join(20)
    assert answers == [502, 400]


def test_처음_나온_이름이_있을_때만_다시_묻고_다시_열어도_같다(app, tmp_path):
    app.choose(app.say("안녕"), SEND)
    card = app.say("서하준 학생도 봐 줘")
    assert "서하준" in shown(card) and "김민준" not in shown(card)
    app.choose(card, SEND)
    app.close()
    again = App(app.room.folder, tmp_path / "home")
    again.talk = app.talk
    assert again.say("김민준 이야기 이어서") is None
    assert card["id"] not in again.out() and "김민준" not in again.out()
    (app.room.folder / "새 자료.txt").write_text("청소 계획\n", encoding="utf-8")
    again.close()
    app.__dict__.update(App(app.room.folder, tmp_path / "home").__dict__)
    assert "가린 이름이 없어요" in shown(app.say("새 자료 봐 줘"))  # 새 자료는 가린 것이 없어도 한 번 묻는다


def test_앱이_문을_쓰는지_모르면_친_말을_막고_가려서_따로_보낸다(app):
    app.room.card.near = False
    out = app.room.answer({"hook_event_name": "UserPromptSubmit", "prompt": "김민준 이야기"})
    assert out["decision"] == "block" and "김민준" not in out["reason"]


def test_가리지_않은_말을_앞뒤_글과_함께_보이고_한_번에_가린다(listed):
    card = listed.say("정리해 줘")
    [told] = listed.told
    show = lambda text: listed.room.answer({"hook_event_name": "MessageDisplay", "delta": text})
    assert show(told["text"]) == {} and "김민준" in str(show("[학생1]은 잘함"))
    assert told["text"].startswith(ASIDE) and "**별님**" in told["text"] and "결석함" in told["text"]
    assert "(출석.csv)" in told["text"] and "김민준" not in told["text"]
    assert options(card) == [SEND, "이 1개도 가리기", OPEN, STOP] and "위의 1개" in shown(card)
    card = listed.choose(card, "이 1개도 가리기")
    assert not listed.told and "별님" in shown(card) and not listed.sent
    listed.choose(card, SEND)
    [copy] = [p.read_text(encoding="utf-8") for p in listed.room.files()]
    assert "별님" not in copy and "결석함" in copy
    assert ASIDE not in listed.out() and [m["role"] for m in listed.sent[0]["messages"]] == ["user"]


def test_이대로_보낸_말은_다시_묻지_않고_새_자료의_것만_묻는다(listed):
    listed.choose(listed.say("정리해 줘"), SEND)
    assert [p for p in listed.room.files() if "별님" in p.read_text(encoding="utf-8")]
    assert ASIDE not in listed.out()
    (listed.room.folder / "새 자료.txt").write_text("청소 계획. 김민준 학생 담당\n", encoding="utf-8")
    listed.room.bring()
    card = listed.say("새 자료도 봐 줘")
    assert not listed.told and "김민준" in shown(card) and "박도윤" not in shown(card)


def test_이름이_많으면_개수만_적고_잘못_가린_말은_그대로_적어서_푼다(tmp_path):
    folder = tmp_path / "자료"
    folder.mkdir()
    names = [a + b for a in ("김", "이", "박", "최", "정") for b in ("민준", "서연", "도윤")]
    (folder / "출석.csv").write_text("\n".join(["이름", *names, "가람", "별"]) + "\n", encoding="utf-8")
    app = App(folder, tmp_path / "home")
    try:
        card = app.say("정리해 줘")
        assert "이름 16개를 가렸어요" in shown(card) and "민준" not in shown(card)
        card = app.choose(card, "급식실, 가람")  # 이미 가린 말을 그대로 적으면 풀지 되묻는다
        assert options(card) == ["가람", "그대로 가리기"] and not app.sent
        card = app.choose(card, "그대로 가리기")
        assert "이름 17개를 가렸어요" in shown(card)
        card = app.choose(app.choose(card, "가람"), "가람")
        assert "이름 16개를 가렸어요" in shown(card) and "풀어" not in shown(card) and not app.sent
        [copy] = [p.read_text(encoding="utf-8") for p in app.room.files()]
        assert "가람" in copy and not [name for name in names if name in copy]
    finally:
        app.close()


def test_가린_글을_열면_복사본이_열리고_카드가_다시_뜬다(app, monkeypatch):
    opened = []
    monkeypatch.setattr(rooms, "launch", lambda path: opened.append((path, path.read_text(encoding="utf-8"))))
    card = app.choose(app.say("정리해 줘"), OPEN)
    [(path, text)] = opened
    assert "김민준" not in text and text in [p.read_text(encoding="utf-8") for p in app.room.files()]
    assert not path.is_relative_to(app.room.work) and SEND in options(card) and not app.sent
    app.choose(card, SEND)
    assert not path.exists() and len(app.sent) == 1

    def fail(path):
        raise OSError

    monkeypatch.setattr(rooms, "launch", fail)
    (app.room.folder / "새 자료.txt").write_text("김민준 청소\n", encoding="utf-8")
    app.room.bring()
    assert "열지 못했어요" in shown(app.choose(app.say("새 자료 봐 줘"), OPEN))


def test_보내지_않은_말은_카드가_없는_창에서_이어_열어도_나가지_않는다(app):
    app.choose(app.say("급식실 비밀 이야기"), STOP)
    app.room.past, app.room.card = app.room.card, None  # -p로 이어 연 것
    app.talk.append({"role": "user", "content": [{"type": "text", "text": "회의 준비해 줘"}]})
    assert app.ask() == 502
    assert "회의" in app.out() and not [w for w in ("비밀", STOPPED, "AskUserQuestion_", "answered") if w in app.out()]


def test_이름을_모두_풀어도_보내라고_할_때까지_나가지_않는다(tmp_path):
    (folder := tmp_path / "빈 자료").mkdir()
    app = App(folder, tmp_path / "home")
    try:
        card = app.choose(app.choose(app.say("김민준 이야기"), WRONG), "김민준")
        assert "가린 이름이 없어요" in shown(card) and not app.sent
        card = app.choose(card, "김민준")  # 풀었다가 다시 가린 이름도 보인다
        assert "김민준" in shown(card).split("보낼 말")[0] and not app.sent
        app.room.mask({"0": "박도윤 학생 결석"})  # 카드가 떠 있는 사이에 찾은 이름은 본 것이 아니다
        card = app.choose(card, SEND)
        assert "박도윤" in shown(card) and not app.sent
        app.choose(card, SEND)
        assert len(app.sent) == 1 and "김민준" not in app.out()
    finally:
        app.close()


def test_사본_하나를_읽지_못해도_다른_사본의_후보를_보이고_알린다(listed, monkeypatch):
    (listed.room.folder / "새 자료.txt").write_text("청소 계획\n", encoding="utf-8")
    listed.room.bring()
    call = listed.room.guard.call

    def broken(method, params):
        if method == "aegis/doubts" and any(f["id"] == "새 자료.txt" for f in params["files"]):
            raise rooms.Fault("읽지 못했습니다.")
        return call(method, params)

    monkeypatch.setattr(listed.room.guard, "call", broken)
    card = listed.say("정리해 줘")
    assert "**별님**" in listed.told[0]["text"] and "살피지 못한 사본이 1개 있어요: 새 자료.txt" in shown(card)


def test_열면_도는_파일은_폴더만_연다(app, monkeypatch):
    opened = []
    monkeypatch.setattr(rooms, "launch", opened.append)
    (app.room.work / "일.bat").write_text("echo", encoding="utf-8")
    app.room.view({"일.bat": {"room": "일.bat"}})
    assert opened == [app.room.viewed]


def test_폴더와_파일_이름에_남은_말도_보이고_가리면_사라진다(tmp_path):
    (folder := tmp_path / "자료" / "별님 차례").mkdir(parents=True)
    (folder / "청소.txt").write_text("청소 계획\n", encoding="utf-8")
    app = App(tmp_path / "자료", tmp_path / "home")
    try:
        card = app.say("정리해 줘")
        assert "**별님**" in app.told[0]["text"] and "의 이름)" in app.told[0]["text"]
        app.choose(app.choose(card, "이 1개도 가리기"), SEND)
        assert not app.told and not [p for p in app.room.files() if "별님" in str(p)]
    finally:
        app.close()


def test_이미_가린_말을_적어도_다른_자리에_남은_것까지_가린다(tmp_path):
    (folder := tmp_path / "자료").mkdir()
    (folder / "바다생물 탐구.txt").write_text("바다 학생 상담. 바다와 통화함\n", encoding="utf-8")
    app = App(folder, tmp_path / "home")
    try:
        app.room.hide(["바다"])
        card = app.say("정리해 줘")
        card = app.choose(app.choose(card, "바다"), KEEP)
        assert "모든 자리에서 가렸어요: 바다" in shown(card)
        card = app.choose(app.choose(card, "바다"), "탐구")  # 물음에 다른 말을 적어도 가린다
        assert "탐구" in shown(card)
        app.choose(card, SEND)
        assert not [
            w for p in app.room.files() for w in ("바다", "탐구") if w in p.name + p.read_text(encoding="utf-8")
        ]
    finally:
        app.close()


def test_창이_없을_때_새로_친_같은_말은_지우지_않는다(app):
    app.choose(app.say("한 줄로 요약해 줘"), STOP)
    app.room.past, app.room.card = app.room.card, None
    body = {"model": "m", "messages": [{"role": "user", "content": "한 줄로 요약해 줘"}]}
    assert app.post("/v1/messages", body) == 502 and "한 줄로 요약해 줘" in app.out()
