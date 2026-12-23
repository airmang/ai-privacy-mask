"""폴더의 이름과 번호를 가린 채 Claude Code나 Codex를 연다. 결과는 진짜 이름으로 되돌려 그 폴더의 'AI 결과'에 둔다.

    uv run --project app/engine python aegis/attach/run.py <폴더> [--app claude|codex] [--roster 명단.csv] [-- 앱에 넘길 것]

가리는 일은 모두 room.py가 한다. 여기에는 앱마다 다른 것만 둔다.
"""
import argparse
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import json
import os
from pathlib import Path
import re
import secrets
import shlex
import shutil
import subprocess
import sys
import threading

from room import GUARD, Fault, Room

EVENTS = {"UserPromptSubmit": 120, "PreToolUse": 30, "PostToolUse": 300, "Stop": 300}  # 기다리는 초


def claude(room, url, rest):
    """HTTP 훅을 바로 부른다. 실패하면 하던 일을 막는다(onFailure). 화면의 글도 훅(MessageDisplay)이 되돌린다."""
    hooks = {event: [{"hooks": [{"type": "http", "url": url, "timeout": wait, "onFailure": "block", "headers": {"Authorization": "Bearer $AEGIS_TOKEN"}, "allowedEnvVars": ["AEGIS_TOKEN"]}]}]
             for event, wait in {**EVENTS, "MessageDisplay": 10}.items()}
    if not {"-p", "--print"} & set(rest):  # 창에서는 막힌 말이 입력칸에 되돌아와 ㅇ만 치기 어렵다. 가린 말을 훅이 따로 보낸다
        room.direct = True
        command = subprocess.list2cmdline if os.name == "nt" else shlex.join
        hooks["UserPromptSubmit"][0]["hooks"].append({"type": "command", "command": command([sys.executable, str(Path(__file__).with_name("post.py")), "120", "wake"]), "asyncRewake": True, "timeout": 120})
    config = room.base / "settings.json"
    config.write_text(json.dumps({"hooks": hooks}), encoding="utf-8")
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


def serve(room, token, shape):
    class Hook(BaseHTTPRequestHandler):
        def log_message(self, *args):
            pass

        def do_POST(self):
            body = self.rfile.read(int(self.headers.get("content-length", 0)))
            if not secrets.compare_digest(self.headers.get("authorization", ""), f"Bearer {token}"):
                return self.reply(403, {})
            try:
                event = json.loads(body)
                self.reply(200, shape(room, event, room.answer(event)))
            except Exception as error:  # 실패를 알려야 앱이 막는다. 내용은 적지 않는다
                print(f"가리개 오류: {type(error).__name__}", file=sys.stderr)
                self.reply(500, {})

        def reply(self, code, data):
            raw = json.dumps(data, ensure_ascii=False).encode()
            self.send_response(code)
            self.send_header("content-type", "application/json")
            self.send_header("content-length", str(len(raw)))
            self.end_headers()
            self.wfile.write(raw)

    class Server(ThreadingHTTPServer):
        allow_reuse_address = os.name != "nt"  # 윈도에서는 이 값이 같은 문을 둘이 여는 것을 허락한다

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
    program = shutil.which(args.app)
    if not program:
        parser.error(f"{args.app}가 깔려 있지 않습니다.")

    program = straight(program)

    open_with, shape = APPS[args.app]
    room, token = Room(args.folder, args.home, args.app, args.guard), secrets.token_urlsafe(24)
    try:
        server = serve(room, token, shape)
    except OSError:
        sys.exit("이 폴더는 이미 열려 있습니다. 먼저 연 창을 닫아 주세요.")
    if args.roster:
        try:
            room.learn(args.roster.resolve())
        except Fault as error:
            sys.exit(f"명단을 넣지 못했습니다: {error}")
    print("자료를 가리는 중입니다…", file=sys.stderr)
    count, skipped = room.bring()
    if not args.roster:
        print("명단(--roster)을 넣지 않아, 가리개가 스스로 찾지 못하는 이름은 그대로 나갈 수 있습니다.", file=sys.stderr)
    print(f"새로 가린 파일 {count}개" + (f". 가릴 수 없어 넣지 않은 파일: {', '.join(skipped)}" if skipped else ""), file=sys.stderr)
    # 여는 명령에 적은 첫 말도 가려서 넘긴다.
    def cover(word):
        name, sign, value = word.partition("=") if word.startswith("-") and "=" in word else ("", "", word)
        return name + sign + (room.mask({"text": value})["text"] if value else "")
    rest = [cover(word) for word in rest]
    url = f"http://127.0.0.1:{server.server_port}/"
    # AI가 짠 코드가 한글과 엑셀 파일을 다룰 수 있게 가리개의 파이썬을 먼저 찾게 한다.
    env = {**os.environ, "AEGIS_TOKEN": token, "AEGIS_URL": url, "PATH": os.pathsep.join([str(Path(sys.executable).parent), os.environ.get("PATH", "")]),
           "NO_PROXY": ",".join(filter(None, [os.environ.get("NO_PROXY"), "127.0.0.1"]))}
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
        with room.lock:
            room.collect()
            print(room.report(), file=sys.stderr)
        server.shutdown()
        room.guard.close()
    sys.exit(code)


if __name__ == "__main__":
    main()
