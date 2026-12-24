"""폴더의 이름과 번호를 가린 채 Claude Code나 Codex를 연다. 결과는 진짜 이름으로 되돌려 그 폴더의 'AI 결과'에 둔다.

    uv run --project app/engine python aegis/attach/run.py <폴더> [--app claude|codex] [--roster 명단.csv] [-- 앱에 넘길 것]

가리는 일은 모두 room.py가 한다. 여기에는 앱마다 다른 것만 둔다.
"""
import argparse
from http.client import HTTPException
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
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
from urllib.error import HTTPError
from urllib.request import HTTPSHandler, Request, build_opener

from room import GUARD, Fault, Gone, Room

EVENTS = {"UserPromptSubmit": 120, "PreToolUse": 30, "PostToolUse": 300, "Stop": 300}  # 기다리는 초
OLDEST = (2, 1, 348)  # 이보다 앞선 Claude Code는 붙여 넣은 그림을 훅에 알리지 않고, 더 앞선 것은 훅이 실패해도 그냥 보낸다
# @로 부른 파일과 편집기에서 연 파일은 앱이 훅을 거치지 않고 끼워 넣으므로 끈다.
SHUT = {"disableAllHooks": False, "env": {"CLAUDE_CODE_DISABLE_FILE_MENTIONS": "1", "CLAUDE_CODE_AUTO_CONNECT_IDE": "false"}}
OPENERS = {"--settings", "--bare", "--safe-mode", "--ide", "--bg", "--background", "--file", "--cloud", "--teleport", "--remote-control", "--rc"}  # 훅을 끄거나, 훅을 거치지 않고 자료를 넣는 것


def way_out():
    """Claude Code가 가던 길 그대로 AI에 닿는다. (주소, 여는 것). 연결 설정은 그 앱의 설정 파일에 적혀 있을 수도 있고, 앱은 그것을 먼저 쓴다."""
    own = Path(os.environ.get("CLAUDE_CONFIG_DIR", Path.home() / ".claude")) / "settings.json"
    try:
        os.environ.update({k: str(v) for k, v in (json.loads(own.read_text(encoding="utf-8-sig") or "{}").get("env") or {}).items()} if own.is_file() else {})
    except (ValueError, AttributeError):
        sys.exit(f"Claude Code 설정 파일을 읽지 못했습니다. 내용을 고쳐 주세요: {own}")
    if other := [name for name in ("BEDROCK", "VERTEX", "FOUNDRY", "ANTHROPIC_AWS", "MANTLE", "ANTHROPIC_GOOGLE_CLOUD", "GATEWAY") if os.environ.get("CLAUDE_CODE_USE_" + name, "0").lower() not in ("", "0", "false", "no", "off")]:
        sys.exit(f"{other[0]}로 연결한 Claude Code는 보내는 글을 살필 수 없어 열지 않습니다.")
    trust = ssl.create_default_context()
    trust.verify_flags &= ~ssl.VERIFY_X509_STRICT  # 파이썬 3.13부터 까다로워져, 앱은 받는 학교 망의 인증서를 거절한다. 누가 서명했는지와 주소는 그대로 본다
    if os.environ.get("NODE_EXTRA_CA_CERTS"):  # 학교 망의 인증서를 Claude Code에 따로 알려 둔 PC
        try:
            trust.load_verify_locations(os.environ["NODE_EXTRA_CA_CERTS"])
        except OSError:  # 앱도 이 파일이 없으면 알리고 지나간다
            print(f"NODE_EXTRA_CA_CERTS의 인증서를 읽지 못했습니다: {os.environ['NODE_EXTRA_CA_CERTS']}", file=sys.stderr)
    return (os.environ.get("ANTHROPIC_BASE_URL") or "https://api.anthropic.com").rstrip("/"), build_opener(HTTPSHandler(context=trust))


def near():
    """우리 문은 이 PC 안에 있다. 프록시를 쓰는 망에서 앱이 가리기 전의 글을 프록시로 보내지 않게 한다."""
    kept = [os.environ[name] for name in ("NO_PROXY", "no_proxy") if os.environ.get(name)]
    return dict.fromkeys(("NO_PROXY", "no_proxy"), ",".join(dict.fromkeys([*kept, "127.0.0.1"])))


def own_env():
    """Claude 앱이나 Claude Code 안에서 이 도구를 열면, 앱이 제 것으로 넘긴 값(CLAUDE_CODE_ENTRYPOINT 따위) 때문에 Claude Code가 우리 문을 쓰라는 설정을 버리고 AI로 바로 간다.
    그 값들을 지워 터미널에서 연 것과 같게 한다."""
    inside = {"CLAUDECODE", "CLAUDE_CODE_ENTRYPOINT", "CLAUDE_CODE_PROVIDER_MANAGED_BY_HOST"} & os.environ.keys()
    return {k: v for k, v in os.environ.items() if k != "ANTHROPIC_UNIX_SOCKET" and not (inside and k.startswith("CLAUDE") and k not in ("CLAUDE_CONFIG_DIR", "CLAUDE_CODE_GIT_BASH_PATH"))}


def claude(room, url, rest):
    """HTTP 훅을 바로 부른다. 실패하면 하던 일을 막는다(onFailure). 화면의 글도 훅(MessageDisplay)이 되돌린다."""
    hooks = {event: [{"hooks": [{"type": "http", "url": url, "timeout": wait, "onFailure": "block", "headers": {"Authorization": "Bearer $AEGIS_TOKEN"}, "allowedEnvVars": ["AEGIS_TOKEN"]}]}]
             for event, wait in {**EVENTS, "UserPromptSubmit": 900, "MessageDisplay": 10}.items()}  # 첫 말은 자료를 다 가릴 때까지 기다린다
    hooks["UserPromptSubmit"][0]["hooks"][0]["statusMessage"] = "이름을 가리는 중"
    room.passed = False
    room.quiet = bool({"-p", "--print"} & set(rest))
    if not room.quiet:  # 창에서는 막힌 말이 입력칸에 되돌아와 ㅇ만 치기 어렵다. 가린 말을 훅이 따로 보낸다
        room.direct = True
        hooks["UserPromptSubmit"][0]["hooks"].append({"type": "command", "command": sys.executable, "args": [str(Path(__file__).with_name("post.py")), "900", "wake"], "asyncRewake": True, "timeout": 900})
    config = room.base / "settings.json"
    config.write_text(json.dumps({"hooks": hooks, **SHUT, "env": {**SHUT["env"], **near(), "ANTHROPIC_BASE_URL": url.rstrip("/")}}), encoding="utf-8")
    return ["--settings", str(config), "--append-system-prompt", room.guide, *rest]


def codex(room, url, rest):
    """명령 훅만 있어 post.py를 거친다. 화면의 글을 바꾸는 훅이 없어, 답이 끝나면 되돌린 답을 한 번 더 보인다."""
    def command(wait):  # Codex는 시간이 넘은 훅을 막지 않고 지나치므로, 그보다 먼저 실패했다고 알린다
        return json.dumps(subprocess.list2cmdline([sys.executable, str(Path(__file__).with_name("post.py")), str(wait - 5)]))
    config = [f"hooks.{event}=[{{hooks=[{{type=\"command\",command={command(wait)},timeout={wait}}}]}}]" for event, wait in EVENTS.items()]
    config += [f"developer_instructions={json.dumps(room.guide, ensure_ascii=False)}", f"projects.{json.dumps(str(room.work))}.trust_level=\"trusted\""]
    # 훅은 이 창에서만 쓰는 것이라 저장된 승인이 없다. 승인을 건너뛰지 않으면 Codex가 훅을 부르지 않고, 친 말이 가려지지 않은 채 나간다.
    options = ["--dangerously-bypass-hook-trust", *(part for item in config for part in ("-c", item))]
    return ["exec", "--skip-git-repo-check", *options, *rest[1:]] if rest[:1] == ["exec"] else [*options, *rest]


def for_codex(room, event, out):
    own = out.get("hookSpecificOutput", {})
    if "updatedToolOutput" in own:  # 결과를 바꾸는 자리가 없는 대신, 막으면 그 까닭이 결과를 갈음한다
        made = own["updatedToolOutput"]
        return {"decision": "block", "reason": made if isinstance(made, str) else json.dumps(made, ensure_ascii=False)}
    own.pop("suppressOriginalPrompt", None)
    if own.keys() == {"hookEventName"}:
        del out["hookSpecificOutput"]
    if event["hook_event_name"] == "Stop" and (said := event.get("last_assistant_message")) and (real := room.restore(said)) != said:
        out["systemMessage"] = "\n\n".join(filter(None, ["진짜 이름으로 되돌린 답:\n" + real, out.get("systemMessage")]))
    return out


def serve(room, token, shape, way=("", None)):
    upstream, out = way

    class Hook(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def do_GET(self):
            self.forward(None)

        def forward(self, body):
            """Claude Code가 AI에 보내는 요청(ANTHROPIC_BASE_URL). 훅을 거치지 않은 글까지 여기서 마지막으로 가려 넘기고, 답은 그대로 흘린다."""
            try:
                if body and self.path.startswith("/v1/messages"):
                    with room.lock:
                        room.passed = True
                        body = json.dumps(room.gate(json.loads(body)), ensure_ascii=False).encode()
            except Exception as error:
                print(f"가리개 오류: {type(error).__name__}", file=sys.stderr)
                return self.reply(400, {"type": "error", "error": {"type": "invalid_request_error", "message": "가리개가 답하지 않아 보내지 않았습니다."}})
            headers = {k: v for k, v in self.headers.items() if k.lower() not in ("host", "content-length", "connection", "transfer-encoding")}
            try:
                answer = out.open(Request(upstream + self.path, body, headers, method=self.command), timeout=900)
            except HTTPError as error:
                answer = error
            except (OSError, HTTPException) as error:
                return self.reply(502, {"type": "error", "error": {"type": "api_error", "message": f"AI 서버에 닿지 못했습니다: {error}"}})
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
            if self.path != "/":
                return self.forward(body)
            if not secrets.compare_digest(self.headers.get("authorization", ""), f"Bearer {token}"):
                return self.reply(403, {})
            try:
                event = json.loads(body)
                self.reply(200, shape(room, event, room.answer(event, self.left)))
            except Exception as error:  # 실패를 알려야 앱이 막는다. 내용은 적지 않는다
                print(f"가리개 오류: {type(error).__name__}", file=sys.stderr)
                self.reply(500, {})

        def left(self):
            """물어본 쪽이 답을 기다리지 않고 끊었는지. 앞의 일을 기다리는 동안 선생님이 Esc로 멈춘 것이다."""
            try:
                return bool(select.select([self.connection], [], [], 0)[0]) and not self.connection.recv(1, socket.MSG_PEEK)
            except OSError:
                return True

        def reply(self, code, data):
            raw = json.dumps(data, ensure_ascii=False).encode()
            self.send_response(code)
            self.send_header("content-type", "application/json")
            self.send_header("content-length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)

    class Server(ThreadingHTTPServer):
        allow_reuse_address = os.name != "nt"  # 윈도에서는 이 값이 같은 문을 둘이 여는 것을 허락한다

        def handle_error(self, request, client_address):
            pass  # 끊긴 연결의 긴 오류 글이 앱의 화면을 덮지 않게 한다

    # 폴더마다 정해진 문 하나. 같은 폴더를 두 번 열면 이름표를 서로 덮어쓰므로 둘째는 열리지 않게 한다.
    server = Server(("127.0.0.1", 20000 + int(room.scope, 16) % 20000), Hook)
    threading.Thread(target=server.serve_forever, daemon=True).start()
    return server


def straight(program):
    """npm이 윈도에 만든 .cmd를 거치면 줄이 바뀐 안내문 뒤가 모두 버려진다. 그 파일이 부르는 것을 바로 부른다."""
    if Path(program).suffix.lower() not in (".cmd", ".bat"):
        return [program]
    found = re.search(r'"%(?:~dp0|dp0%)\\?([^"]+\.(exe|[cm]?js))"\s+%\*', Path(program).read_text(encoding="utf-8", errors="replace"), re.I)
    if not found:
        sys.exit(f"{program}을 바로 열 수 없습니다. 앱을 공식 설치 파일로 깔아 주세요.")
    target = str(Path(program).parent / found[1].replace("\\", "/"))
    return [target] if found[2].lower() == "exe" else [shutil.which("node") or "node", target]


APPS = {"claude": (claude, lambda room, event, out: out), "codex": (codex, for_codex)}


def main():
    argv = sys.argv[1:]
    at = argv.index("--") if "--" in argv else len(argv)
    rest = argv[at + 1:]
    parser = argparse.ArgumentParser(description="이름을 가린 채 Claude Code나 Codex로 일합니다.")
    parser.add_argument("folder", type=Path)
    parser.add_argument("--app", choices=APPS, default="claude")
    parser.add_argument("--roster", type=Path, help="학생 명단(csv, xlsx). 넣으면 놓치는 이름이 줄어듭니다")
    parser.add_argument("--home", type=Path, default=Path.home() / ".aegis", help="이름표와 가린 사본을 두는 곳")
    parser.add_argument("--guard", type=shlex.split, default=GUARD, help="다른 RPP 가리개를 쓸 때 그 명령(--home은 붙여 준다)")
    args = parser.parse_args(argv[:at])
    if not args.folder.is_dir():
        parser.error("폴더가 없습니다.")
    if args.roster and not args.roster.is_file():
        parser.error(f"명단 파일이 없습니다: {args.roster}")
    program = shutil.which(args.app)
    if not program:
        parser.error(f"{args.app}가 깔려 있지 않습니다.")

    program = straight(program)
    if args.app == "claude":
        if barred := OPENERS & {word.partition("=")[0] for word in rest}:
            parser.error(f"{', '.join(sorted(barred))}은(는) 가리지 않고 보낼 수 있어 함께 쓸 수 없습니다.")
        told = subprocess.run([*program, "--version"], capture_output=True, text=True, encoding="utf-8", errors="replace").stdout
        if not (found := re.match(r"(\d+)\.(\d+)\.(\d+)", told)) or tuple(map(int, found.groups())) < OLDEST:
            sys.exit(f"Claude Code가 오래되어 가리기를 믿을 수 없습니다. claude update로 {'.'.join(map(str, OLDEST))} 이상으로 올려 주세요.")

        way = way_out()
    else:
        way = ("", None)

    open_with, shape = APPS[args.app]
    room, token = Room(args.folder, args.home, args.app, args.guard), secrets.token_urlsafe(24)
    try:
        server = serve(room, token, shape, way)
    except OSError:
        sys.exit("이 폴더는 이미 열려 있습니다. 먼저 연 창을 닫아 주세요.")
    if args.roster:
        try:
            room.learn(args.roster.resolve())
        except Fault as error:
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
    # 창은 바로 열고 자료는 그동안 가린다. 여는 명령에 할 말이 적혀 있으면 자료 속 이름을 알아야 그 말을 가리므로 먼저 한다.
    behind = None
    if args.app == "claude" and set(rest) <= {"-c", "--continue"}:
        behind = threading.Thread(target=bring, args=(started := threading.Event(),), daemon=True)
        behind.start()
        started.wait()
        print("자료를 가리면서 창을 엽니다. 첫 말은 다 가린 뒤에 나갑니다.", file=sys.stderr)
    else:
        print("자료를 가리는 중입니다…", file=sys.stderr)
        count, skipped = bring()
        print(f"새로 가린 파일 {count}개" + (f". 가릴 수 없어 넣지 않은 파일: {', '.join(skipped)}" if skipped else ""), file=sys.stderr)
    if not args.roster:
        print("명단(--roster)을 넣지 않아, 가리개가 스스로 찾지 못하는 이름은 그대로 나갈 수 있습니다.", file=sys.stderr)
    # 여는 명령에 적은 첫 말도 가려서 넘긴다.
    def cover(word):
        name, sign, value = word.partition("=") if word.startswith("-") and "=" in word else ("", "", word)
        return name + sign + (room.mask({"text": value})["text"] if value else "")
    rest = rest if behind else [cover(word) for word in rest]
    if args.app == "claude" and not {"-p", "--print"} & set(rest):
        print(f"이 폴더를 믿느냐고 물으면 Yes를 고르세요. 가린 사본이 있는 곳입니다: {room.work}\n"
              "이름이 든 말을 치면 blocked라고 나옵니다. 오류가 아니라 가린 글로 바꿔 보냈다는 뜻입니다.", file=sys.stderr)
    url = f"http://127.0.0.1:{server.server_port}/"
    # AI가 짠 코드가 한글과 엑셀 파일을 다룰 수 있게 가리개의 파이썬을 먼저 찾게 한다.
    env = {**(own_env() | {"ANTHROPIC_BASE_URL": url.rstrip("/")} if args.app == "claude" else os.environ), "AEGIS_TOKEN": token, "AEGIS_URL": url, "PATH": os.pathsep.join([str(Path(sys.executable).parent), os.environ.get("PATH", "")]), **near()}
    if "CLAUDE_CODE_OAUTH_TOKEN" in os.environ.keys() - env.keys():
        print("Claude 앱 안에서 열어, 앱의 로그인 대신 이 PC에 저장된 로그인을 씁니다. 로그인하라고 나오면 터미널에서 claude를 열어 한 번 로그인하세요.", file=sys.stderr)
    command = [*program, *open_with(room, url, rest)]
    try:
        if args.app == "codex" and rest[:1] == ["exec"]:  # 창 없이 도는 답은 우리가 되돌려 보인다
            process = subprocess.Popen(command, cwd=room.work, env=env, stdin=subprocess.DEVNULL, stdout=subprocess.PIPE, text=True, encoding="utf-8")
            for line in process.stdout:
                with room.lock:
                    print(room.restore(line), end="", flush=True)
            code = process.wait()
        else:
            code = subprocess.run(command, cwd=room.work, env=env).returncode
    finally:
        if behind and behind.is_alive():  # 다 가리기 전에 창을 닫았다. AI가 한 일이 없으니 기다리지 않는다
            room.guard.process.kill()
            behind.join()
        with room.lock:
            try:
                if room.guard.process.poll() is None:
                    room.collect()
            except Gone:
                print("가리개가 멈춰 결과를 다 옮기지 못했습니다. 같은 폴더를 다시 열면 마저 옮깁니다.", file=sys.stderr)
            print(room.report(), file=sys.stderr)
            if args.app == "claude" and not room.quiet:
                print("이어서 할 때도 꼭 이 도구로 여세요(폴더 뒤에 -- --continue). claude --resume으로 바로 열면 가려지지 않습니다.", file=sys.stderr)
        server.shutdown()
        room.guard.close()
    sys.exit(code)


if __name__ == "__main__":
    main()
