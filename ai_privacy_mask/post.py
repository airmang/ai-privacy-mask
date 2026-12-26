"""Codex의 훅은 명령만 부를 수 있어, 받은 것을 가리개에 건네고 답을 돌려준다. 닿지 못하면 2로 끝나 막는다.

뒤에 wake를 붙이면 Claude Code가 막은 말의 가린 글을 받아 온다. 글이 있으면 2로 끝나 Claude Code가 그 글로 새 차례를 연다(asyncRewake).
"""

import json
import os
import sys
import time
from urllib.request import ProxyHandler, Request, build_opener

wake = sys.argv[2:] == ["wake"]
try:
    body = sys.stdin.buffer.read()
    if wake:
        body = json.dumps({**json.loads(body), "hook_event_name": "Wake"}).encode()
    ask = Request(
        os.environ["AEGIS_URL"],
        body,
        {"Authorization": "Bearer " + os.environ["AEGIS_TOKEN"], "Content-Type": "application/json"},
    )
    answer = build_opener(ProxyHandler({})).open(ask, timeout=float(sys.argv[1])).read()
    if not wake:
        sys.stdout.buffer.write(answer)
    elif text := json.loads(answer)["text"]:
        time.sleep(0.3)  # 막은 것이 먼저 자리 잡게 한다
        sys.stderr.buffer.write(text.encode())
        sys.exit(2)
except Exception:
    if wake:
        sys.exit("가린 말을 받지 못했습니다.")
    print("가리개가 답하지 않아 멈췄습니다.", file=sys.stderr)
    sys.exit(2)
