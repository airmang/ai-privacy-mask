"""깔린 ai-privacy-mask 명령을 가짜 claude와 함께 끝까지 돌린다. 이름과 번호는 모두 지어낸 것이다."""

import hashlib
import importlib.util
import json
import os
import shutil
import subprocess
import sys
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Thread

import ai_privacy_mask  # noqa: F401
from openpyxl import Workbook, load_workbook
from PIL import Image, ImageDraw, ImageFont

APP = """
import json, os, sys
from pathlib import Path
from urllib.request import ProxyHandler, Request, build_opener

args = sys.argv[1:]
if args == ["--version"]:
    sys.exit(print("2.1.357 (Claude Code)"))
hook = json.loads(Path(args[args.index("--settings") + 1]).read_text(encoding="utf-8"))["hooks"]["UserPromptSubmit"][0]["hooks"][0]


def ask(event):
    request = Request(hook["url"], json.dumps(event).encode(), {"Authorization": "Bearer " + os.environ["AEGIS_TOKEN"]})
    return json.loads(build_opener(ProxyHandler({})).open(request).read())


from openpyxl import load_workbook
import hashlib
pictures = {str(p): hashlib.sha256(p.read_bytes()).hexdigest() for p in Path().rglob("*.png")}
seen = {str(p): [[c.value for c in row] for row in load_workbook(p).active] if p.suffix == ".xlsx" else p.read_text(encoding="utf-8")
        for p in Path().rglob("*") if p.is_file() and p.suffix != ".png"}
said = ask({"hook_event_name": "UserPromptSubmit", "prompt": "김민준 학생 어머니께 보낼 글을 써 줘. 전화는 010-1234-5678이야.", "session_id": "s"})
name = next(row[1] for rows in seen.values() if isinstance(rows, list) for row in rows if row[0] != "학번")
# 앱이 AI에 보내는 요청. 훅을 거치지 않은 글이 들었다고 친다
asked = {"model": "m", "messages": [{"role": "user", "content": "이서연 학생 30202 전화 010-1234-5678"}]}
build_opener(ProxyHandler({})).open(Request(os.environ["ANTHROPIC_BASE_URL"] + "/v1/messages", json.dumps(asked).encode(), {"Content-Type": "application/json"})).read()
Path("안내문.txt").write_text(name + " 학생 안내문", encoding="utf-8")
Path(os.environ["SEEN"]).write_text(json.dumps([args, seen, said, pictures], ensure_ascii=False), encoding="utf-8")
"""


class AI(BaseHTTPRequestHandler):
    """가짜 AI 서버. 이 PC를 떠나는 글은 여기에 닿는 것이 전부다."""

    got = []

    def do_POST(self):
        self.got.append(json.loads(self.rfile.read(int(self.headers["Content-Length"]))))
        self.send_response(200)
        self.send_header("Content-Length", "2")
        self.end_headers()
        self.wfile.write(b"{}")

    def log_message(self, *_):
        pass


def test_nothing_real_goes_out_and_results_come_back(tmp_path):
    folder, tools, log = tmp_path / "자료", tmp_path / "bin", tmp_path / "본 것.json"
    folder.mkdir()
    tools.mkdir()
    book = Workbook()
    for row in [["학번", "이름"], ["30201", "김민준"], ["30202", "이서연"]]:
        book.active.append(row)
    book.save(folder / "성적.xlsx")
    (folder / "상담.txt").write_text("이서연 학생 상담. 김민준 학생과 다툼.\n", encoding="utf-8")
    photo = Image.new("RGB", (700, 120), "white")
    font = ImageFont.truetype(str(next(Path(sys.modules["ai_privacy_mask"].__file__).parent.glob("label.woff2"))), 34)
    ImageDraw.Draw(photo).text((40, 35), "학생 이서연 결석 010-1234-5678", "black", font)
    photo.save(folder / "이서연 쪽지.png")
    before = {p.name: p.read_bytes() for p in folder.iterdir()}
    (tools / "app.py").write_text(APP, encoding="utf-8")
    if os.name == "nt":
        # npm이 만드는 것과 같은 꼴이다. cmd를 거치면 줄이 바뀐 안내문 뒤의 인자가 사라진다.
        (tools / "claude.cmd").write_text('@ECHO off\n"node"  "%~dp0\\app.js" %*\n')
        (tools / "app.js").write_text(
            f"""const {{ spawnSync }} = require("child_process");
process.exit(spawnSync({json.dumps(sys.executable)}, [{json.dumps(str(tools / "app.py"))}, ...process.argv.slice(2)], {{ stdio: "inherit" }}).status);
""",
            encoding="utf-8",
        )
    else:
        (tools / "claude").write_text(f'#!/bin/sh\nexec "{sys.executable}" "{tools / "app.py"}" "$@"\n')
        (tools / "claude").chmod(0o755)

    command = shutil.which("ai-privacy-mask")
    assert command, "ai-privacy-mask가 깔려 있지 않습니다."
    server = ThreadingHTTPServer(("127.0.0.1", 0), AI)
    Thread(target=server.serve_forever, daemon=True).start()
    env = {
        **os.environ,
        "ANTHROPIC_BASE_URL": f"http://127.0.0.1:{server.server_port}",
        "PATH": str(tools) + os.pathsep + os.environ["PATH"],
        "SEEN": str(log),
        "CLAUDE_CONFIG_DIR": str(tmp_path / "설정"),
        "PYTHONUTF8": "1",
    }
    done = subprocess.run(
        [command, str(folder), "--home", str(tmp_path / "home"), "--", "-p", "이서연 학생 기록을 요약해 줘"],
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
        timeout=300,
    )
    assert done.returncode == 0, done.stderr
    assert "결과를 옮겨 두었습니다" in done.stderr
    args, seen, said, pictures = json.loads(log.read_text(encoding="utf-8"))
    server.shutdown()
    [out] = AI.got
    assert "[학생" in out["messages"][0]["content"]
    sent = json.dumps([args[-1], seen, said, out], ensure_ascii=False)
    assert args[-2] == "-p" and args[-1].endswith("학생 기록을 요약해 줘")
    assert "python-pptx" in args[args.index("--append-system-prompt") + 1]  # 안내문의 마지막 줄
    if importlib.util.find_spec("rapidocr"):
        [(name, stamp)] = pictures.items()  # 원본이 아닌 가린 사본이 놓인다
        assert "서연" not in name and stamp != hashlib.sha256(before["이서연 쪽지.png"]).hexdigest()
    else:  # [photo] 없이 깔았다
        assert not pictures and "이서연 쪽지.png (사진용으로" in done.stderr
    assert len(seen) == 2 and said["decision"] == "block"
    assert not [word for word in ("김민준", "민준", "이서연", "서연", "30201", "30202", "1234-5678") if word in sent]
    assert (folder / "AI 결과/안내문.txt").read_text(encoding="utf-8") == "김민준 학생 안내문"
    assert {p.name: p.read_bytes() for p in folder.iterdir() if p.is_file()} == before
    assert load_workbook(folder / "성적.xlsx").active["B2"].value == "김민준"
    wrong = subprocess.run(
        [command, str(folder), "--roster", str(tmp_path / "없음.csv")],
        env=env,
        capture_output=True,
        text=True,
        encoding="utf-8",
    )
    assert wrong.returncode and "명단 파일이 없습니다" in wrong.stderr
