"""폴더의 이름과 번호를 가린 채 Claude Code나 Codex를 연다. 결과는 진짜 이름으로 되돌려 그 폴더의 'AI 결과'에 둔다.

    uv run --project app/engine python aegis/attach/run.py <폴더> [--app claude|codex] [--roster 명단.csv] [-- 앱에 넘길 것]

AI 앱 없이 사본만 만들고 되돌리는 명령(copy, restore, forget)은 hand.py에 있다. 가리는 일은 모두 room.py가 한다. 여기에는 앱마다 다른 것만 둔다.
"""

import argparse
import errno
from http.client import HTTPException
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from importlib import metadata
import json
import os
from pathlib import Path
import re
import secrets
import shlex
import select
import shutil
import socket
import ssl
import subprocess
import sys
import threading
import time
import tomllib
from urllib.error import HTTPError
from urllib.request import HTTPSHandler, Request, build_opener

from card import Card, Unasked, message, stream
from desk import Aside, Desk, DeskCard, guided, place
import hand
from room import GUARD, STUCK, Fault, Gone, Room, door_of

EVENTS = {"UserPromptSubmit": 120, "PreToolUse": 30, "PostToolUse": 300, "Stop": 300}  # 기다리는 초
# 이보다 앞선 Claude Code는 붙여 넣은 그림을 훅에 알리지 않고, 더 앞선 것은 훅이 실패해도 그냥 보낸다
OLDEST = (2, 1, 348)
# @로 부른 파일과 편집기에서 연 파일은 앱이 훅을 거치지 않고 끼워 넣으므로 끈다.
SHUT = {
    "disableAllHooks": False,
    "env": {"CLAUDE_CODE_DISABLE_FILE_MENTIONS": "1", "CLAUDE_CODE_AUTO_CONNECT_IDE": "false"},
}
# 우리 문이나 훅을 거치지 않고 자료를 보내는 것
OPENERS = {
    "--settings",
    "--bare",
    "--safe-mode",
    "--ide",
    "--bg",
    "--background",
    "--file",
    "--cloud",
    "--teleport",
    "--remote-control",
    "--rc",
}
# Codex에서는 이미 도는 서버나 다른 AI에 붙는 것과, 그런 일을 하는 하위 명령. 설정은 우리가 적는 것과 겹치면 안 된다
OPENERS_CODEX = {"--oss", "--local-provider", "--remote", "--cloud", "--enable", "--disable", "--profile"}
COMMANDS_CODEX = {"agents", "cloud", "app-server", "exec-server", "remote-control", "queue", "review", "mcp-server"}
OURS_CODEX = re.compile(r"\s*[\"']?(?:model_provider|openai_base_url|chatgpt_base_url|features|hooks|profile)")
OLDEST_CODEX = (0, 177, 3)  # 훅의 답과 요청의 꼴을 확인한 판


def way_out():
    """Claude Code가 가던 길 그대로 AI에 닿는다. (요청의 자리로 주소를 정하는 것, 여는 것). 연결 설정은 그 앱의 설정 파일에 적혀 있을 수도 있고, 앱은 그것을 먼저 쓴다."""
    own = Path(os.environ.get("CLAUDE_CONFIG_DIR", Path.home() / ".claude")) / "settings.json"
    try:
        os.environ.update(
            {k: str(v) for k, v in (json.loads(own.read_text(encoding="utf-8-sig") or "{}").get("env") or {}).items()}
            if own.is_file()
            else {}
        )
    except (ValueError, AttributeError):
        sys.exit(f"Claude Code 설정 파일을 읽지 못했습니다. 내용을 고쳐 주세요: {own}")
    if other := [
        name
        for name in ("BEDROCK", "VERTEX", "FOUNDRY", "ANTHROPIC_AWS", "MANTLE", "ANTHROPIC_GOOGLE_CLOUD", "GATEWAY")
        if os.environ.get("CLAUDE_CODE_USE_" + name, "0").lower() not in ("", "0", "false", "no", "off")
    ]:
        sys.exit(f"{other[0]}로 연결한 Claude Code는 보내는 글을 살필 수 없어 열지 않습니다.")
    base = (os.environ.get("ANTHROPIC_BASE_URL") or "https://api.anthropic.com").rstrip("/")
    return lambda path, headers: base + path, opener("NODE_EXTRA_CA_CERTS")


def way_out_codex(rest=()):
    """Codex가 가던 길. ChatGPT로 로그인했으면 ChatGPT, API 키면 OpenAI다. 요청의 머리글로 안다."""
    own = Path(os.environ.get("CODEX_HOME", Path.home() / ".codex")) / "config.toml"
    read = own.is_file() and "--ignore-user-config" not in rest
    try:
        config = tomllib.loads(own.read_text(encoding="utf-8-sig")) if read else {}
    except ValueError:
        sys.exit(f"Codex 설정 파일을 읽지 못했습니다. 내용을 고쳐 주세요: {own}")
    if config.get("model_provider", "openai") != "openai":
        sys.exit(f"{config['model_provider']}로 연결한 Codex는 보내는 글을 살필 수 없어 열지 않습니다.")
    base = config.get("openai_base_url")

    def to(path, headers):
        rest = path.removeprefix("/v1")
        if base:
            return base.rstrip("/") + rest
        return (
            "https://chatgpt.com/backend-api/codex"
            if headers.get("chatgpt-account-id")
            else "https://api.openai.com/v1"
        ) + rest

    return to, opener("CODEX_CA_CERTIFICATE")


def opener(name):
    """name은 학교 망의 인증서를 앱에 따로 알려 둔 PC에서 그 파일을 적는 환경 변수."""
    trust = ssl.create_default_context()
    # 파이썬 3.13부터 까다로워져, 앱은 받는 학교 망의 인증서를 거절한다. 누가 서명했는지와 주소는 그대로 본다
    trust.verify_flags &= ~ssl.VERIFY_X509_STRICT
    if os.environ.get(name):
        try:
            trust.load_verify_locations(os.environ[name])
        except OSError:  # 앱도 이 파일이 없으면 알리고 지나간다
            print(f"{name}의 인증서를 읽지 못했습니다: {os.environ[name]}", file=sys.stderr)
    return build_opener(HTTPSHandler(context=trust))


def near():
    """우리 문은 이 PC 안에 있다. 프록시를 쓰는 망에서 앱이 가리기 전의 글을 프록시로 보내지 않게 한다."""
    kept = [os.environ[name] for name in ("NO_PROXY", "no_proxy") if os.environ.get(name)]
    # AI가 짠 코드가 python-hwpx를 부를 때도 새 판이 나왔는지 인터넷에 묻지 않게 한다
    return {"HWPX_NO_UPDATE_CHECK": "1"} | dict.fromkeys(
        ("NO_PROXY", "no_proxy"), ",".join(dict.fromkeys([*kept, "127.0.0.1"]))
    )


def own_env():
    """Claude 앱이나 Claude Code 안에서 이 도구를 열면, 앱이 제 것으로 넘긴 값(CLAUDE_CODE_ENTRYPOINT 따위) 때문에 Claude Code가 우리 문을 쓰라는 설정을 버리고 AI로 바로 간다.
    그 값들을 지워 터미널에서 연 것과 같게 한다."""
    inside = {"CLAUDECODE", "CLAUDE_CODE_ENTRYPOINT", "CLAUDE_CODE_PROVIDER_MANAGED_BY_HOST"} & os.environ.keys()
    return {
        k: v
        for k, v in os.environ.items()
        if k != "ANTHROPIC_UNIX_SOCKET"
        and not (inside and k.startswith("CLAUDE") and k not in ("CLAUDE_CONFIG_DIR", "CLAUDE_CODE_GIT_BASH_PATH"))
    }


def claude(room, url, rest):
    """HTTP 훅을 바로 부른다. 실패하면 하던 일을 막는다(onFailure). 화면의 글도 훅(MessageDisplay)이 되돌린다."""
    hooks = {
        event: [
            {
                "hooks": [
                    {
                        "type": "http",
                        "url": url,
                        "timeout": wait,
                        "onFailure": "block",
                        "headers": {"Authorization": "Bearer $AEGIS_TOKEN"},
                        "allowedEnvVars": ["AEGIS_TOKEN"],
                    }
                ]
            }
        ]
        # 첫 말은 자료를 다 가릴 때까지 기다린다
        for event, wait in {**EVENTS, "UserPromptSubmit": 900, "MessageDisplay": 10}.items()
    }
    hooks["UserPromptSubmit"][0]["hooks"][0]["statusMessage"] = "이름을 가리는 중"
    room.passed = False
    room.past = Card(room)  # 창에서 묻고 답한 것은 -p로 이어 열 때도 뺀다
    room.quiet = bool({"-p", "--print"} & set(rest))
    if not room.quiet:  # 창에서는 막힌 말이 입력칸에 되돌아와 ㅇ만 치기 어렵다. 가린 말을 훅이 따로 보낸다
        room.direct = True
        if "review" in room.features:
            room.card = room.past
        hooks["UserPromptSubmit"][0]["hooks"].append(
            {
                "type": "command",
                "command": sys.executable,
                "args": [str(Path(__file__).with_name("post.py")), "900", "wake"],
                "asyncRewake": True,
                "timeout": 900,
            }
        )
    config = room.base / "settings.json"
    config.write_text(
        json.dumps({"hooks": hooks, **SHUT, "env": {**SHUT["env"], **near(), "ANTHROPIC_BASE_URL": url.rstrip("/")}}),
        encoding="utf-8",
    )
    return ["--settings", str(config), "--append-system-prompt", room.guide, *rest]


def codex(room, url, rest):
    """AI로 가는 요청은 모두 우리 문이 가린다. 훅은 할 말을 알리고, 작업 폴더 밖을 막고, 결과를 옮기는 데 쓴다. 명령 훅만 있어 post.py를 거친다.
    화면의 글을 바꾸는 훅이 없어, 답이 끝나면 되돌린 답을 한 번 더 보인다."""

    def command(wait):  # Codex는 시간이 넘은 훅을 막지 않고 지나치므로, 그보다 먼저 실패했다고 알린다
        return json.dumps(
            subprocess.list2cmdline([sys.executable, str(Path(__file__).with_name("post.py")), str(wait - 5)])
        )

    room.passed, room.smooth, room.quiet = False, True, rest[:1] == ["exec"]
    config = [
        f'hooks.{event}=[{{hooks=[{{type="command",command={command(wait)},timeout={wait}}}]}}]'
        for event, wait in EVENTS.items()
        if event != "PostToolUse"  # 도구의 결과는 문이 가린다. 긴 명령의 중간 출력처럼 훅에 알리지 않는 것까지
    ]
    config += [
        f"developer_instructions={json.dumps(room.guide, ensure_ascii=False)}",
        # 길을 키에 적으면 Codex가 '.aegis'의 점에서 키를 나눈다. 그래서 값에 적는다
        f'projects={{{json.dumps(str(room.work), ensure_ascii=False)}={{trust_level="trusted"}}}}',
        'model_provider="openai"',
        f'openai_base_url="{url}v1"',
        "features.enable_request_compression=false",  # 눌러 담은 요청은 문이 읽지 못한다
    ]
    # 훅은 이 창에서만 쓰는 것이라 저장된 승인이 없다. 승인을 건너뛰지 않으면 Codex가 훅을 부르지 않는다.
    options = ["--dangerously-bypass-hook-trust", *(part for item in config for part in ("-c", item))]
    if rest[:1] == ["exec"]:
        return ["exec", "--skip-git-repo-check", *options, *rest[1:]]
    return ["--no-daemon", *options, *rest]  # 이미 도는 Codex 서버에 붙으면 여기 적은 설정을 쓰지 않는다


def for_codex(room, event, out):
    own = out.get("hookSpecificOutput", {})
    if out.get("continue") is False:  # 도구 앞에서는 이 답을 모르고 지나친다
        return {"decision": "block", "reason": out["stopReason"]}
    own.pop("updatedInput", None)  # 바꾸려면 허락까지 해야 해서, 선생님께 묻는 창을 건너뛴다
    own.pop("suppressOriginalPrompt", None)
    if own.keys() == {"hookEventName"}:
        del out["hookSpecificOutput"]
    if (
        event["hook_event_name"] == "Stop"
        and (said := event.get("last_assistant_message"))
        and (real := room.restore(said)) != said
    ):
        out["systemMessage"] = "\n\n".join(
            filter(None, ["진짜 이름으로 되돌린 답:\n" + real, out.get("systemMessage")])
        )
    return out


def serve(room, token, shape, way, desktop=False):
    to, out = way or (None, None)

    def decide(path, body, left):
        """AI로 나가려는 요청을 훅을 거치지 않은 글까지 마지막으로 가린다. (보낼 글, None)이나, 보내지 않고 대신 할 (None, (코드, 답, 꼴))을 준다."""
        said = lambda code, data: (None, (code, json.dumps(data, ensure_ascii=False), "application/json"))
        refuse = lambda why: said(400, {"type": "error", "error": {"type": "invalid_request_error", "message": why}})
        try:
            while True:
                with room.lock:
                    if not (room.smooth or path.startswith("/v1/messages")):  # 사용 기록처럼 AI에 묻는 것이 아닌 요청
                        if room.broken or room.left_in(json.loads(body), every=True):
                            return said(400, {})
                        return body, None
                    room.passed = True
                    made = room.gate(room.past.strip(json.loads(body)) if room.past else json.loads(body))
                    ask = room.card and room.card.turn(made, "count_tokens" in path)
                    if not ask:
                        made = guided(made, room.guide) if desktop else made
                        return json.dumps(made, ensure_ascii=False).encode(), None
                    if ask != "wait":
                        answer = message(made.get("model"), ask)
                        if made.get("stream"):
                            return None, (200, stream(answer).decode(), "text/event-stream")
                        return said(200, answer)
                if not room.card.waiting(left):  # 잠그지 않고 기다려야 카드의 답이 들어온다
                    raise Unasked
        except Unasked:
            return refuse(
                "가린 이름을 아직 확인하지 않아 보내지 않았습니다. 할 말을 먼저 치고 확인 카드에 답해 주세요."
            )
        except Exception as error:
            print(f"가리개 오류: {type(error).__name__}", file=sys.stderr)
            return refuse("가리개가 답하지 않아 보내지 않았습니다.")

    desk = Desk(room, decide) if desktop else None

    class Hook(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def do_HEAD(self):  # Claude Code가 켜지며 이 길이 열렸는지 본다. 우리 문을 쓴다는 뜻이기도 하다
            if room.card:
                room.card.near = True
            self.reply(200, {})

        def do_GET(self):
            if desk:
                return self.reply(404, {})
            if self.headers.get("upgrade"):  # 웹소켓은 살피지 못한다. Codex는 이 답을 받으면 보통 요청으로 보낸다
                self.protocol_version = "HTTP/1.1"  # 1.0으로 답하면 몇 초 동안 다시 걸어 본다
                return self.reply(426, {})
            self.forward(None)

        def forward(self, body):
            """앱이 AI에 보내는 요청을 살펴 넘기고, 답은 그대로 흘린다."""
            if room.smooth:
                room.passed = True  # Codex는 창을 열 때 쓸 수 있는 AI의 목록부터 묻는다
            if body:
                body, said = decide(self.path, body, self.left)
                if said:
                    code, text, kind = said
                    return self.reply(code, text.encode(), kind)
            headers = {
                k: v
                for k, v in self.headers.items()
                if k.lower() not in ("host", "content-length", "connection", "transfer-encoding")
            }
            try:
                answer = out.open(Request(to(self.path, self.headers), body, headers, method=self.command), timeout=900)
            except HTTPError as error:
                answer = error
            except (OSError, HTTPException) as error:
                return self.reply(
                    502,
                    {"type": "error", "error": {"type": "api_error", "message": f"AI 서버에 닿지 못했습니다: {error}"}},
                )
            with answer:
                try:
                    self.send_response(answer.status)
                    for name, value in answer.headers.items():
                        if name.lower() not in ("connection", "transfer-encoding", "content-length"):
                            self.send_header(name, value)
                    self.end_headers()
                    while part := answer.read1(65536):
                        self.wfile.write(part)
                except (OSError, HTTPException):
                    pass  # 선생님이 답을 멈췄거나 연결이 끊겼다. 앱이 안다

        def do_POST(self):
            body = self.rfile.read(int(self.headers.get("content-length", 0)))
            if self.path not in ("/", "/app") and not desk:
                return self.forward(body)
            if not secrets.compare_digest(self.headers.get("authorization", ""), f"Bearer {token}"):
                return self.reply(403, {})
            try:
                if self.path not in ("/", "/app") or self.path == "/app" and not desk:
                    return self.reply(404, {})  # 앱의 대화를 열어 둔 채 같은 폴더를 터미널로 열면 가리기 전의 글이 온다
                event = json.loads(body)
                if self.path == "/app":
                    return self.reply(200, desk.answer(event))
                if desk and (said := desk.hook(event)):
                    return self.reply(200, said)
                self.reply(200, shape(room, event, room.answer(event, self.left)))
            except Exception as error:  # 실패를 알려야 앱이 막는다. 내용은 적지 않는다
                print(f"가리개 오류: {type(error).__name__}", file=sys.stderr)
                self.reply(500, {})

        def left(self):
            """물어본 쪽이 답을 기다리지 않고 끊었는지. 앞의 일을 기다리는 동안 선생님이 Esc로 멈춘 것이다."""
            try:
                return bool(select.select([self.connection], [], [], 0)[0]) and not self.connection.recv(
                    1, socket.MSG_PEEK
                )
            except OSError:
                return True

        def reply(self, code, data, kind="application/json"):
            raw = data if isinstance(data, bytes) else json.dumps(data, ensure_ascii=False).encode()
            self.send_response(code)
            self.send_header("content-type", kind)
            self.send_header("content-length", str(len(raw)))
            self.end_headers()
            if self.command != "HEAD":
                self.wfile.write(raw)

    class Server(ThreadingHTTPServer):
        allow_reuse_address = os.name != "nt"  # 윈도에서는 이 값이 같은 문을 둘이 여는 것을 허락한다

        def handle_error(self, request, client_address):
            pass  # 끊긴 연결의 긴 오류 글이 앱의 화면을 덮지 않게 한다

    # 폴더마다 정해진 문 하나. 같은 폴더를 두 번 열면 이름표를 서로 덮어쓰므로 둘째는 열리지 않게 한다.
    server = Server(("127.0.0.1", door_of(room.scope)), Hook)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return server


def straight(program):
    """npm이 윈도에 만든 .cmd를 거치면 줄이 바뀐 안내문 뒤가 모두 버려진다. 그 파일이 부르는 것을 바로 부른다."""
    if Path(program).suffix.lower() not in (".cmd", ".bat"):
        return [program]
    found = re.search(
        r'"%(?:~dp0|dp0%)\\?([^"]+\.(exe|[cm]?js))"\s+%\*',
        Path(program).read_text(encoding="utf-8", errors="replace"),
        re.I,
    )
    if not found:
        sys.exit(f"{program}을 바로 열 수 없습니다. 앱을 공식 설치 파일로 깔아 주세요.")
    target = str(Path(program).parent / found[1].replace("\\", "/"))
    return [target] if found[2].lower() == "exe" else [shutil.which("node") or "node", target]


DESKTOP = "claude-desktop"
APPS = {"claude": (claude, lambda room, event, out: out), "codex": (codex, for_codex)}


SITES = {"claude": "https://code.claude.com/docs", "codex": "https://github.com/openai/codex"}


def desktop(args):
    """앱은 선생님이 연다. 우리는 가린 사본과 문을 준비하고, 창을 닫을 때까지 기다린다."""
    room, token = Room(args.folder, args.home, args.app, args.guard), secrets.token_urlsafe(24)
    try:
        if "review" not in room.features:
            sys.exit("이 가리개로는 확인 카드를 띄울 수 없어 데스크톱 앱에서 쓸 수 없습니다.")
        room.passed, room.card = False, DeskCard(room)
        room.past = room.card
        try:
            server = serve(room, token, APPS["claude"][1], None, desktop=True)
        except OSError:
            sys.exit("이 폴더는 이미 열려 있습니다. 먼저 연 창을 닫아 주세요.")
        say = lambda text: print(text, file=sys.stderr, flush=True)
        say("자료를 가리는 중입니다…")
        try:
            if args.roster:
                room.learn(args.roster.resolve())
            with room.lock:
                for name in room.bring()[1]:
                    room.tell("가릴 수 없어 넣지 않은 파일", name)
        except Fault as error:
            sys.exit(f"준비하지 못했습니다: {error}")
        place(room, f"http://127.0.0.1:{server.server_port}/", token, near())
        try:
            say(
                f"{room.report()}\n가린 사본을 준비했습니다. Claude 앱의 Code 탭에서 이 폴더를 열고, 믿는다고 고른 뒤 말을 거세요.\n\n"
                f"  {room.work}\n\n"
                "AI에 보내기 전에 가린 이름이 카드로 뜹니다. '이대로 보내기'를 골라야 나갑니다.\n"
                "앱을 쓰는 동안 이 창을 열어 두세요. 다 쓰면 Ctrl+C로 닫습니다. 닫은 뒤에는 앱에서 아무것도 나가지 않습니다."
            )
            while True:
                time.sleep(3600)
        except KeyboardInterrupt:
            pass
        with room.lock:
            room.collect()
            say(room.report())
        server.shutdown()
    finally:
        room.close_view()
        room.guard.close()


def edition():
    try:
        return metadata.version("ai-privacy-mask")
    except metadata.PackageNotFoundError:
        return "(설치하지 않은 소스)"


def main():
    argv = sys.argv[1:]
    if argv[:1] and argv[0] in hand.COMMANDS and argv[1:] and argv[1] != "--":  # 이름이 copy인 폴더는 그대로 연다
        return hand.main(argv)
    at = argv.index("--") if "--" in argv else len(argv)
    rest = argv[at + 1 :]
    parser = argparse.ArgumentParser(
        prog="ai-privacy-mask",
        usage="%(prog)s <폴더> [--app claude|codex|claude-desktop] [--roster 명단.csv] [-- 앱에 넘길 것]",
        description="폴더의 이름과 번호를 가린 사본으로 Claude Code나 Codex를 엽니다. 원본은 바뀌지 않고, 결과는 진짜 이름으로 되돌려 그 폴더의 'AI 결과'에 둡니다.",
        epilog="""예:
  ai-privacy-mask 상담자료 --roster 명단.csv     명단의 이름까지 가리고 Claude Code를 엽니다
  ai-privacy-mask 상담자료 --app codex           Codex를 엽니다
  ai-privacy-mask 상담자료 --app claude-desktop  Claude 데스크톱 앱의 Code 탭에서 쓸 폴더를 준비합니다
  ai-privacy-mask 상담자료 -- --continue         지난 대화를 이어 엽니다
  ai-privacy-mask copy 상담자료                  AI 앱 없이 가린 사본만 만듭니다

놓치는 이름이 있을 수 있습니다: https://github.com/airmang/ai-privacy-mask#readme""",
        formatter_class=argparse.RawDescriptionHelpFormatter,
    )
    parser.add_argument("folder", type=Path, metavar="폴더", help="AI에게 맡길 자료가 있는 폴더")
    parser.add_argument("--app", choices=[*APPS, DESKTOP], default="claude", help="열 앱 (기본: claude)")
    parser.add_argument("--version", action="version", version=f"%(prog)s {edition()}")
    parser.add_argument(
        "--roster", type=Path, metavar="명단", help="학생 명단(csv, xlsx, xls, cell). 넣으면 놓치는 이름이 줄어듭니다"
    )
    parser.add_argument(
        "--home",
        type=Path,
        default=Path.home() / ".aegis",
        metavar="폴더",
        help="이름표와 가린 사본을 두는 곳 (기본: ~/.aegis)",
    )
    parser.add_argument(
        "--guard",
        type=shlex.split,
        default=GUARD,
        metavar="명령",
        help="다른 RPP 가리개를 쓸 때 그 명령. --home은 붙여 줍니다",
    )
    args = parser.parse_args(argv[:at])
    if not args.folder.is_dir():
        parser.error(f"폴더가 없습니다: {args.folder}")
    folder, home = args.folder.resolve(), args.home.resolve()
    # 점으로 시작하는 폴더 안은 자료로 읽지 않으므로 기본 자리(~/.aegis)는 홈 폴더를 열어도 된다
    if folder.is_relative_to(home) or (
        home.is_relative_to(folder) and not any(part.startswith(".") for part in home.relative_to(folder).parts)
    ):
        parser.error("이름표를 두는 곳(--home)과 자료 폴더가 겹칩니다. 자료 폴더 밖의 자리를 주세요.")
    if args.roster and not args.roster.is_file():
        parser.error(f"명단 파일이 없습니다: {args.roster}")
    if args.app == DESKTOP:
        if rest:
            parser.error("데스크톱 앱에는 넘길 것을 적을 수 없습니다.")
        return desktop(args)
    program = shutil.which(args.app)
    if not program:
        parser.error(f"{args.app} 명령을 찾지 못했습니다. 설치한 뒤 새 터미널에서 다시 열어 주세요: {SITES[args.app]}")

    program = straight(program)

    def old(oldest, name, how):
        told = subprocess.run(
            [*program, "--version"], capture_output=True, text=True, encoding="utf-8", errors="replace"
        ).stdout
        if not (found := re.search(r"(\d+)\.(\d+)\.(\d+)", told)) or tuple(map(int, found.groups())) < oldest:
            sys.exit(
                f"{name}가 오래되어 가리기를 믿을 수 없습니다. {how}로 {'.'.join(map(str, oldest))} 이상으로 올려 주세요."
            )

    if args.app == "claude":
        if barred := OPENERS & {word.partition("=")[0] for word in rest}:
            parser.error(f"{', '.join(sorted(barred))}은(는) 가리지 않고 보낼 수 있어 함께 쓸 수 없습니다.")
        old(OLDEST, "Claude Code", "claude update")
        way = way_out()
    else:
        options = rest[: rest.index("--")] if "--" in rest else rest  # 그 뒤는 할 말이다
        words = [word.partition("=")[0] for word in options]
        barred = OPENERS_CODEX & set(words) | COMMANDS_CODEX & set(options)
        for word, value in zip(options, [*options[1:], ""]):
            if re.match(r"-p", word):
                barred.add("--profile")
            elif word in ("-c", "--config") and OURS_CODEX.match(value):
                barred.add(f"-c {value.partition('=')[0]}")
            elif re.match(r"-c.|--config=", word) and OURS_CODEX.match(re.sub(r"^(?:-c=?|--config=)", "", word)):
                barred.add(word.partition("=")[0])
        if barred:
            parser.error(f"{', '.join(sorted(barred))}은(는) 가리지 않고 보낼 수 있어 함께 쓸 수 없습니다.")
        old(OLDEST_CODEX, "Codex", "codex update")
        way = way_out_codex(options)

    open_with, shape = APPS[args.app]
    room, token = Room(args.folder, args.home, args.app, args.guard), secrets.token_urlsafe(24)
    try:
        server = serve(room, token, shape, way)
    except OSError as error:
        room.guard.close()
        if error.errno == errno.EADDRINUSE:
            sys.exit("이 폴더는 이미 열려 있습니다. 먼저 연 창을 닫아 주세요.")
        sys.exit(f"이 PC 안의 연결을 열지 못했습니다: {error}")
    if args.roster:
        try:
            room.learn(args.roster.resolve())
        except Fault as error:
            room.guard.close()
            sys.exit(f"명단을 넣지 못했습니다: {error}")

    def bring(started=None):
        with room.lock:  # 자료를 다 가릴 때까지 훅과 AI로 가는 요청은 여기서 기다린다
            if started:
                started.set()
            try:
                count, skipped = room.bring()
            except Exception:
                room.broken = True
                if not started:
                    raise
                return
        for name in skipped if started else ():
            room.tell("가릴 수 없어 넣지 않은 파일", name)
        return count, skipped

    # 창은 바로 열고 자료는 그동안 가린다. 여는 명령에 할 말이 적혀 있으면 자료 속 이름을 알아야 그 말을 가리므로 먼저
    # 한다.
    behind = None
    if args.app == "claude" and set(rest) <= {"-c", "--continue"}:
        behind = threading.Thread(target=bring, args=(started := threading.Event(),), daemon=True)
        behind.start()
        started.wait()
        print("자료를 가리면서 창을 엽니다. 첫 말은 다 가린 뒤에 나갑니다.", file=sys.stderr)
    else:
        print("자료를 가리는 중입니다…", file=sys.stderr)
        count, skipped = bring()
        print(
            f"새로 가린 파일 {count}개" + (f". 가릴 수 없어 넣지 않은 파일: {', '.join(skipped)}" if skipped else ""),
            file=sys.stderr,
        )
    if not args.roster:
        print(
            "지난번에 넣은 명단을 그대로 씁니다. 학생이 바뀌었으면 --roster로 새 명단을 넣어 주세요."
            if "roster" in room.state
            else "명단(--roster)을 넣지 않아, 가리개가 스스로 찾지 못하는 이름은 그대로 나갈 수 있습니다.",
            file=sys.stderr,
        )

    # 여는 명령에 적은 첫 말도 가려서 넘긴다.
    def cover(word):
        name, sign, value = word.partition("=") if word.startswith("-") and "=" in word else ("", "", word)
        return name + sign + (room.mask({"text": value})["text"] if value else "")

    rest = rest if behind else [cover(word) for word in rest]
    if args.app == "claude" and not {"-p", "--print"} & set(rest):
        print(
            f"이 폴더를 믿느냐고 물으면 Yes를 고르세요. 가린 사본이 있는 곳입니다: {room.work}\n"
            "AI에 보내기 전에 가린 이름을 카드로 보여 드립니다. '이대로 보내기'를 골라야 나갑니다.",
            file=sys.stderr,
        )
    url = f"http://127.0.0.1:{server.server_port}/"
    # AI가 짠 코드가 한글과 엑셀 파일을 다룰 수 있게 가리개의 파이썬을 먼저 찾게 한다.
    env = {
        **(own_env() | {"ANTHROPIC_BASE_URL": url.rstrip("/")} if args.app == "claude" else os.environ),
        "AEGIS_TOKEN": token,
        "AEGIS_URL": url,
        "PATH": os.pathsep.join([str(Path(sys.executable).parent), os.environ.get("PATH", "")]),
        **near(),
    }
    if "CLAUDE_CODE_OAUTH_TOKEN" in os.environ.keys() - env.keys():
        print(
            "Claude 앱 안에서 열어, 앱의 로그인 대신 이 PC에 저장된 로그인을 씁니다. 로그인하라고 나오면 터미널에서 claude를 열어 한 번 로그인하세요.",
            file=sys.stderr,
        )
    command = [*program, *open_with(room, url, rest)]
    if room.quiet and (news := room.report()):  # 창이 없으면 보내기 전에 알릴 길이 여기뿐이다
        print(news, file=sys.stderr)
    lost = False
    try:
        if args.app == "codex" and rest[:1] == ["exec"]:  # 창 없이 도는 답은 우리가 되돌려 보인다
            process = subprocess.Popen(
                command,
                cwd=room.work,
                env=env,
                stdin=subprocess.DEVNULL,
                stdout=subprocess.PIPE,
                text=True,
                encoding="utf-8",
            )
            for line in process.stdout:
                with room.lock:
                    print(room.restore(line), end="", flush=True)
            code = process.wait()
        else:
            with Aside(room):
                code = subprocess.run(command, cwd=room.work, env=env).returncode
    finally:
        if hasty := bool(
            behind and behind.is_alive()
        ):  # 다 가리기 전에 창을 닫았다. AI가 한 일이 없으니 기다리지 않는다
            room.guard.process.kill()
            behind.join()
        with room.lock:
            try:
                if room.guard.process.poll() is None:
                    room.collect()
            except Gone:
                print(
                    "가리개가 멈춰 결과를 다 옮기지 못했습니다. 같은 폴더를 다시 열면 마저 옮깁니다.", file=sys.stderr
                )
                lost = True
            lost = lost or room.broken and not hasty or bool(room.news.get(STUCK))
            print(room.report(), file=sys.stderr)
            if not room.quiet:
                again, bare = (
                    ("--continue", "claude --resume")
                    if args.app == "claude"
                    else ("resume --last", "앱이 알려 주는 codex resume")
                )
                print(
                    f"이어서 할 때도 꼭 이 도구로 여세요(폴더 뒤에 -- {again}). {bare}으로 바로 열면 가려지지 않습니다.",
                    file=sys.stderr,
                )
        server.shutdown()
        room.close_view()
        room.guard.close()
    sys.exit(code or int(lost))  # 앱이 잘 끝났어도 가리지 못했거나 옮기지 못한 결과가 있으면 실패로 알린다


if __name__ == "__main__":
    main()
