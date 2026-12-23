"""호스트와 가리개 양쪽에서 본 바이트와 감시 결과를 확인한다."""
import json
from pathlib import Path
import subprocess
import sys

WATCH = Path(__file__).resolve().parents[1] / "conformance/watch.py"
SECRET = "합성비밀"
INIT = {"protocol": "0.3", "host": {"name": SECRET, "version": "1"}}
# 가짜 가리개는 hold 요청의 답만 늦춰 다른 범위의 답을 먼저 보낸다.
GUARD = """
import json, sys
pending = []
for line in sys.stdin.buffer:
    if line.startswith(b'!'):
        sys.stdout.buffer.write(line)
        sys.stdout.buffer.flush()
        continue
    req = json.loads(line)
    result = {"features": ["hints"], "extensions": ["toy/do@1"]} if req.get("method") == "initialize" else {}
    data = {"id": req.get("id"), "result": result, "jsonrpc": "2.0"}
    reply = (json.dumps(data) + "\\r\\n").encode()
    if str(req.get("id")).startswith("hold"):
        pending.append(reply)
    else:
        sys.stdout.buffer.write(reply)
        sys.stdout.buffer.flush()
for line in reversed(pending):
    sys.stdout.buffer.write(line)
sys.stdout.buffer.flush()
"""


def test_감시_꼴과_차례와_기능과_비기록(tmp_path):
    report = tmp_path / "report"
    with subprocess.Popen([sys.executable, "-B", "-S", str(WATCH), "--report", str(report), "--",
                           sys.executable, "-B", "-S", "-c", GUARD],
                          stdin=subprocess.PIPE, stdout=subprocess.PIPE) as child:
        def call(method, params, rid=1, version="2.0"):
            req = {"id": rid, "method": method, "params": params, "jsonrpc": version}
            child.stdin.write((json.dumps(req, ensure_ascii=False) + "\n").encode())
            child.stdin.flush()
            if not str(rid).startswith("hold"):
                reply = child.stdout.readline()
                assert reply.endswith(b"\r\n") and json.loads(reply)["id"] == rid

        scope = {"scope": SECRET}
        texts = {**scope, "texts": {"t": SECRET}}
        call("scope/open", scope)
        call("initialize", INIT)
        call("toy/do", scope)
        call("mask", {**texts, "hints": {"t": "typed"}})
        call("mask", {**texts, "hints": {"z": "typed"}})
        call("mask", {**texts, "marked": 1})
        call("check", {**scope, "texts": {}})
        call("scan", {"texts": [SECRET]})
        call("mask", {**texts, "draft": False})
        call("check", {**texts, "files": [{"id": "t", "path": "/fake"}]})
        call(SECRET, scope)
        call("restore", texts, version="1.0")
        call("mask", texts, "hold1")
        call("check", {**texts, "scope": "another"}, 2)
        call("check", {**texts, "scope": "another"}, 3)
        call("restore", texts, "hold2")
        # UTF-8이 아닌 줄도 바꾸거나 삼키지 않는다.
        raw = b"!\xff\r\n"
        output, _ = child.communicate(raw, timeout=10)
        assert child.returncode == 0 and output.startswith(raw)
        assert [json.loads(row)["id"] for row in output.splitlines()[1:]] == ["hold2", "hold1"]
    data = report.read_text(encoding="utf-8")
    assert SECRET not in data
    assert [json.loads(line) for line in data.splitlines()] == [
        {"method": method, "issue": issue} for method, issue in [
            ("scope/open", "not_initialized"), ("mask", "invalid_params"), ("mask", "invalid_params"),
            ("check", "invalid_params"), ("scan", "unsupported_feature"), ("mask", "unsupported_feature"),
            ("check", "invalid_params"), ("check", "unsupported_feature"), ("?", "unknown_method"),
            ("restore", "invalid_request"), ("restore", "overlap"), ("?", "invalid_request"),
        ]
    ]


def test_초기화_답의_꼴이_틀려도_중계(tmp_path):
    # 감시 대상은 호스트다. 잘못된 가리개 응답도 가공하지 않는다.
    raw = b'{"jsonrpc":"2.0","id":1,"result":{"features":null}}\n'
    request = {"jsonrpc": "2.0", "id": 1, "method": "initialize", "params": INIT}
    run = subprocess.run([sys.executable, "-B", "-S", str(WATCH), "--report", str(tmp_path / "report"),
                          "--", sys.executable, "-c", f"import sys; sys.stdin.readline(); sys.stdout.buffer.write({raw!r})"],
                         input=(json.dumps(request) + "\n").encode(), stdout=subprocess.PIPE, timeout=10)
    assert run.stdout == raw and run.returncode == 0


def test_재시작해도_앞서_기록한_위반이_남는다(tmp_path):
    report = tmp_path / "report"
    for method in ("scope/open", "scope/delete"):
        request = {"jsonrpc": "2.0", "id": 1, "method": method, "params": {"scope": SECRET}}
        subprocess.run([sys.executable, "-B", "-S", str(WATCH), "--report", str(report), "--",
                        sys.executable, "-B", "-S", "-c", GUARD], check=True, timeout=10,
                       input=(json.dumps(request) + "\n").encode(), stdout=subprocess.PIPE)
    assert [json.loads(line)["method"] for line in report.read_text().splitlines()] == ["scope/open", "scope/delete"]
