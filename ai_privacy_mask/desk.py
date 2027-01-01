"""Claude 데스크톱 앱의 Code 탭에서 가린 사본 폴더를 쓰게 한다. 가리는 일과 카드는 터미널에서와 같은 것(room.py, card.py)이 한다.

앱은 AI의 주소를 스스로 정해 우리 문으로 오지 않는다. 그래서 사본 폴더에 앱이 읽는 작은 확장(mod)을 놓는다.
mod는 나가는 요청마다 이 PC의 문에 먼저 묻고, 문이 준 것만 내보낸다. 문이 답하지 않으면 보내지 않는다.
설정 파일의 훅은 mod가 켜지지 않았을 때 친 말을 막는다. 앱이 첫 말로 제목을 따로 짓지 않게 하는 것도 이 훅이다."""

import json
import os
import re
import shutil
import threading
import time

from card import Card
from room import WIPED

WAIT = 20  # 한 번 물을 때 답을 기다리는 초. 카드의 답은 여러 번 다시 물으며 기다린다
GONE = 10  # 다시 묻지 않은 지 이만큼 지나면 앱이 그 요청을 그만둔 것이다
ASLEEP = (
    "앱의 가리개 확장이 켜지지 않아 보내지 않았습니다. 이 대화를 닫고, 폴더를 믿는다고 고른 뒤 새 대화를 열어 주세요."
)
OURS = ("settings.json", "skills/apm-card")

MOD = """// ai-privacy-mask가 만든 파일입니다. 폴더를 열 때마다 다시 만듭니다.
const AT = %(at)s
const NO = '가리개가 답하지 않아 보내지 않았습니다. ai-privacy-mask를 켠 창이 열려 있는지 보세요.'

async function ask($, body) {
  const r = await $.http.fetch(AT.url + 'app', {
    method: 'POST',
    headers: { authorization: 'Bearer ' + AT.token, 'content-type': 'application/json' },
    body: JSON.stringify(body),
    timeoutMs: 60000,
  })
  if (!r.ok) throw new Error(NO)
  return JSON.parse(r.text)
}

async function mask($, text, command) {
  return (await ask($, { typed: text, command })).text
}

async function real($, e, next) {
  if (!/\\[[가-힣]+\\d+\\]/.test(e.props.text ?? '')) return next(e)
  const { text } = await ask($, { shown: e.props.text })
  return next({ ...e, props: { ...e.props, text } })
}

export function register(on) {
  on('prompt.submit', async ($, e, next) => {
    const text = await mask($, e.text, !!(e.command || e.isMeta))
    if (text === null) return { drop: '가린 뒤에도 이름이 남아 보내지 않았습니다. 이름을 다른 말과 띄어 써 보세요.' }
    return next(e.command || e.isMeta ? e : { ...e, text })
  }).catch(($, e, next) => (next.called ? next(e) : { drop: NO }))

  on('command.run', async ($, e, next) => {
    if (!e.args) return next(e)
    const args = (await ask($, { args: e.args })).text
    return args === null ? { text: NO } : next({ ...e, args })
  }).catch(($, e, next) => (next.called ? next(e) : { text: NO }))

  on('http.fetch', async ($, e, next) => {
    if (next.origin.plugin !== 'engine' || e.init?.body == null) return next(e)
    if (typeof e.init.body !== 'string') return { deny: '가릴 수 없는 꼴이라 보내지 않았습니다.' }
    const id = Math.random().toString(36).slice(2) + Date.now()
    let out = await ask($, { id, path: new URL(e.url).pathname, body: e.init.body })
    while (out.wait) out = await ask($, { id })
    if (out.body !== undefined) return next({ ...e, init: { ...e.init, body: out.body } })
    return { value: { status: out.code, ok: out.code < 400, headers: { 'content-type': out.kind }, text: out.text } }
  }).catch(($, e, next) => (next.called ? next(e) : { deny: NO }))

  on('ui.render', { component: 'AssistantMessage' }, async ($, e, next) => real($, e, next))
  on('ui.render', { component: 'UserMessage' }, async ($, e, next) => real($, e, next))
}
"""


def place(room, url, token, near):
    """앱이 사본 폴더에서 읽는 설정과 mod를 놓는다."""
    own = room.work / ".claude"
    mod = own / "skills/apm-card"
    (mod / "hooks").mkdir(parents=True, exist_ok=True)
    (mod / ".claude-plugin").mkdir(exist_ok=True)
    call = {"type": "http", "url": url, "onFailure": "block", "headers": {"Authorization": f"Bearer {token}"}}
    waits = {"UserPromptSubmit": 900, "PreToolUse": 30, "PostToolUse": 300, "Stop": 300}
    hooks = {event: [{"hooks": [{**call, "timeout": wait}]}] for event, wait in waits.items()}
    hooks["UserPromptSubmit"][0]["hooks"][0]["statusMessage"] = "이름을 가리는 중"
    env = {"CLAUDE_CODE_DISABLE_FILE_MENTIONS": "1", "CLAUDE_CODE_AUTO_CONNECT_IDE": "false", **near}
    put = lambda path, data: path.write_text(
        data if isinstance(data, str) else json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8"
    )
    put(
        own / "settings.json",
        {
            "disableAllHooks": False,
            "disableRemoteControl": True,  # 카드에는 진짜 이름이 있다. 이 PC 밖의 화면으로 보내지 않는다
            "remoteControlAtStartup": False,
            "env": env,
            "hooks": hooks,
        },
    )
    put(
        mod / ".claude-plugin/plugin.json",
        {"name": "apm-card", "version": "0.0.1", "description": "AI에 보내기 전에 가린 이름을 확인합니다"},
    )
    put(mod / "hooks/hooks.json", {"modules": ["./register.js"]})
    put(mod / "hooks/register.js", MOD % {"at": json.dumps({"url": url, "token": token})})


class Aside:
    """터미널에서 여는 동안 앱의 것을 치워 둔다. 같은 사본 폴더라 그대로 두면 터미널의 Claude Code도 읽는다."""

    def __init__(self, room):
        self.own, self.away = room.work / ".claude", room.base / "앱 설정"

    def move(self, here, there):
        for name in OURS:
            if (here / name).exists():
                shutil.rmtree(there / name, ignore_errors=True)
                (there / name).parent.mkdir(parents=True, exist_ok=True)
                os.replace(here / name, there / name)

    def __enter__(self):
        self.move(self.own, self.away)

    def __exit__(self, *_):
        self.move(self.away, self.own)


def guided(body, guide):
    """터미널에서는 여는 명령으로 주는 안내(--append-system-prompt)를, 앱에는 줄 길이 없어 나가는 요청에 더한다."""
    if not body.get("tools"):
        return body
    told = body.get("system") or []
    told = [{"type": "text", "text": told}] if isinstance(told, str) else told
    return {**body, "system": [*told, {"type": "text", "text": guide}]}


class DeskCard(Card):
    more = "빠진 이름이나 잘못 가린 말이 있으면 직접 적는 칸에 그대로 적어 주세요."  # 앱의 칸에는 번호가 없다


class Desk:
    """mod가 묻는 것에 답한다. decide는 요청을 살펴 (보낼 글, None)이나 (None, (코드, 글, 꼴))을 준다."""

    def __init__(self, room, decide):
        self.room, self.decide, self.jobs, self.lock = room, decide, {}, threading.Lock()
        self.met = []  # mod가 먼저 보고 가린 말

    def answer(self, asked):
        room = self.room
        if "typed" in asked:
            text = self.typed(asked["typed"])
            if text is not None:  # 명령에 붙인 말은 앱이 바꾸지 못하게 해 친 그대로 훅에 온다
                self.met = self.met[-9:]
                self.met.append((asked["typed"] if asked.get("command") else text).strip())
            return {"text": text}
        if "args" in asked:
            return {"text": self.typed(asked["args"])}
        if "shown" in asked:
            own = room.answer({"hook_event_name": "MessageDisplay", "delta": asked["shown"]}).get("hookSpecificOutput")
            return {"text": own["displayContent"] if own else asked["shown"]}
        if "body" in asked:
            job = {"done": threading.Event(), "seen": time.time(), "asking": 1, "out": None}
            with self.lock:
                self.jobs[asked["id"]] = job
            threading.Thread(
                target=self.work, args=(asked["id"], job, asked["path"], asked["body"]), daemon=True
            ).start()
        else:
            job = self.jobs[asked["id"]]
            job["asking"] = 1
        done = job["done"].wait(WAIT)
        job["asking"], job["seen"] = 0, time.time()
        if not done:
            return {"wait": True}
        with self.lock:
            self.jobs.pop(asked["id"], None)
        return job["out"]

    def typed(self, text):
        """친 말을 가린다. 앱의 대화 기록에도 진짜 이름이 남지 않는다. 우리에게 하는 말은 그대로 두면 훅이 받고 막는다."""
        room = self.room
        with room.lock:
            if room.card:
                room.card.near = True
            if room.broken or text.strip().startswith(("가려:", "풀어:")):
                return text
            masked = room.mask({"0": text})["0"]
        return None if masked == WIPED else masked

    def work(self, name, job, path, body):
        left = lambda: not job["asking"] and time.time() - job["seen"] > GONE
        sent, said = self.decide(path, body.encode(), left)
        job["out"] = {"body": sent.decode()} if said is None else dict(zip(("code", "text", "kind"), said))
        job["done"].set()
        if left():  # 앱이 그만둔 요청은 가지러 오지 않는다
            with self.lock:
                self.jobs.pop(name, None)

    def seen(self, prompt):
        """mod가 본 말인지. 일하는 동안 친 말들은 이어 붙어 한꺼번에 올 수 있다. 그보다 앞서 보았다가 쓰이지 않은 말은 잊는다."""
        flat = lambda text: re.sub(r"\s+", "", text)
        for end in range(len(self.met), 0, -1):
            for start in range(end):
                if flat("".join(self.met[start:end])) == flat(prompt):
                    del self.met[:end]
                    return True
        return not prompt.strip()

    def hook(self, event):
        """설정 파일의 훅. mod가 보지 못한 말은 막는다."""
        if event["hook_event_name"] == "UserPromptSubmit":
            if not self.seen(event["prompt"]):
                return {
                    "decision": "block",
                    "reason": ASLEEP,
                    "hookSpecificOutput": {"hookEventName": "UserPromptSubmit", "suppressOriginalPrompt": True},
                }
        if event["hook_event_name"] == "PreToolUse" and event["tool_name"] in ("Edit", "Write", "NotebookEdit"):
            path = event["tool_input"].get("file_path") or event["tool_input"].get("notebook_path") or ""
            if (self.room.work / path).resolve().is_relative_to(self.room.work / ".claude"):
                said = "가리개의 설정이라 고치지 않습니다."
                return {
                    "hookSpecificOutput": {
                        "hookEventName": "PreToolUse",
                        "permissionDecision": "deny",
                        "permissionDecisionReason": said,
                    }
                }
        return None
