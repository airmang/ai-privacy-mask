"""python watch.py --report <결과 파일> -- <가리개 명령...>

위반마다 method와 issue만 JSON 한 줄로 덧쓴다. 새 시험에는 새 결과 파일을 쓴다.
"""
import argparse
import json
import os
import subprocess
import sys
from threading import Lock, Thread

from rpp import METHODS, features_for, params_ok, valid


class Twice(dict):
    """같은 키가 두 번 적힌 객체. 요청에서는 앞의 글이 조용히 사라진다."""


def unique(items):
    made = dict(items)
    if len(made) == len(items) and not any(isinstance(v, Twice) for v in made.values()):
        return made
    return Twice(made)


def decode(line):
    try:
        obj = json.loads(line.decode("utf-8"), object_pairs_hook=unique)
        return obj if isinstance(obj, dict) else {}
    except (ValueError, RecursionError):
        return {}


class Monitor:
    def __init__(self, report):
        self.report = report
        self.pending = {}
        self.features = None
        self.extensions = set()

    def request(self, req):
        method = req.get("method")
        params = req.get("params", {})
        rid = req.get("id")
        known = isinstance(method, str) and method in METHODS

        def issue(kind):
            # 미등록 메서드 이름에도 원문이 들어갈 수 있다.
            print(json.dumps({"method": method if known else "?", "issue": kind}), file=self.report, flush=True)

        # RPP.md 한눈에 보기, 오류. 배치·알림은 요청과 답을 id로 짝지을 수 없다.
        if (req.get("jsonrpc") != "2.0" or not isinstance(method, str) or "id" not in req
                or type(rid) not in (str, int, float, type(None)) or not isinstance(params, (dict, list))):
            issue("invalid_request")
            return
        if method != "initialize" and self.features is None:
            issue("not_initialized")
        if known:
            if isinstance(req, Twice) or not params_ok(method, params):
                issue("invalid_params")
            if isinstance(params, dict) and self.features is not None and features_for(method, params) - self.features:
                issue("unsupported_feature")
        elif method not in self.extensions:
            issue("unknown_method")

        # RPP.md 호스트가 지킬 것. 다른 범위의 답은 순서를 바꿔 와도 된다.
        scope = params.get("scope") if isinstance(params, dict) else None
        if scope is not None and any(scope == other for _, other in self.pending.values()):
            issue("overlap")
        if rid in self.pending:
            issue("duplicate_id")
        else:
            self.pending[rid] = (method, scope)

    def reply(self, reply):
        if "id" not in reply or isinstance(reply["id"], (dict, list)):
            return
        method, _ = self.pending.pop(reply["id"], (None, None))
        result = reply.get("result")
        if method == "initialize" and isinstance(result, dict):
            fields = METHODS[method]["result"]["properties"]
            if not all(valid(fields[k], result.get(k, [])) for k in ("features", "extensions")):
                return
            self.features = set(result.get("features", []))
            self.extensions = {name.split("@")[0] for name in result.get("extensions", [])}


def main():
    parser = argparse.ArgumentParser(usage="%(prog)s --report <결과 파일> -- <가리개 명령...>")
    parser.add_argument("--report", required=True)
    parser.add_argument("command", nargs=argparse.REMAINDER)
    args = parser.parse_args()
    if len(args.command) < 2 or args.command[0] != "--":
        parser.error("가리개 명령이 필요합니다")
    with open(args.report, "a", encoding="utf-8") as report, subprocess.Popen(
        args.command[1:], stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL
    ) as guard:
        monitor = Monitor(report)
        lock = Lock()

        def forward():
            # 답을 기다리지 않고 다음 요청도 그대로 넘겨 겹침을 볼 수 있게 한다.
            with os.fdopen(sys.stdin.fileno(), "rb", closefd=False) as source, guard.stdin:
                for line in source:
                    with lock:
                        monitor.request(decode(line))
                    guard.stdin.write(line)
                    guard.stdin.flush()

        Thread(target=forward, daemon=True).start()
        for line in guard.stdout:
            with lock:
                monitor.reply(decode(line))
            sys.stdout.buffer.write(line)
            sys.stdout.buffer.flush()
        return guard.wait()


if __name__ == "__main__":
    sys.exit(main())
