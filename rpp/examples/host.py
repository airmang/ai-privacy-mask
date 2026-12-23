"""가리개를 붙인 가장 작은 호스트. python3 examples/host.py

AI 대신 받은 글을 그대로 읽어 답하는 함수를 쓴다. 진짜 모델에 붙일 때는 글 하나가 아니라
지난 대화, 안내문, 도구 결과까지 모델에 나가는 요청 전체를 가리고 check해야 한다(RPP.md 나가는 길).
"""

import json
import subprocess
import sys
import tempfile
from pathlib import Path
from threading import Timer

WAIT = 30  # 가리개의 답을 기다리는 초


def ask_model(text):
    """여기까지 온 글이 AI가 보는 글이다."""
    print("AI가 받은 글:", text)
    return "안내문 초안입니다. " + text


class Guard:
    def __init__(self, command):
        self.child = subprocess.Popen(command, stdin=subprocess.PIPE, stdout=subprocess.PIPE, encoding="utf-8")
        self.number = 0

    def call(self, method, **params):
        self.number += 1
        request = {"jsonrpc": "2.0", "id": self.number, "method": method, "params": params}
        self.child.stdin.write(json.dumps(request) + "\n")
        self.child.stdin.flush()
        # 시간이 지나면 가리개를 끝내고, 그러면 아래에서 빈 줄을 읽는다.
        timer = Timer(WAIT, self.child.kill)
        timer.start()
        line = self.child.stdout.readline()
        timer.cancel()
        reply = json.loads(line) if line else {}
        # 답이 없거나, 오류거나, 다른 요청의 답이면 여기서 멈춘다. 그래서 가리지 못한 글은 AI로 가지 않는다.
        if "result" not in reply or reply.get("id") != self.number:
            raise SystemExit(f"{method}: 가리개가 처리하지 못해 보내지 않았습니다.")
        return reply["result"]


def main():
    # 지어낸 이름과 번호. text_guard는 이름을 스스로 찾지 못해 hide로 알려 준다.
    said = "김하늘 어머니(010-0000-0000)께 보낼 안내문을 써 줘."
    hide = ["김하늘"]
    with tempfile.TemporaryDirectory() as home:
        guard = Guard([sys.executable, str(Path(__file__).with_name("text_guard.py")), "--home", home])
        guard.call("initialize", protocol="0.3", host={"name": "example-host", "version": "1.0"})
        guard.call("scope/open", scope="chat-1")
        sending = guard.call("mask", scope="chat-1", texts={"m1": said}, hide=hide)["texts"]
        if guard.call("check", scope="chat-1", texts=sending)["clean"] is not True:
            raise SystemExit("가린 값이 남아 보내지 않았습니다.")
        answer = ask_model(sending["m1"])
        print("사람이 보는 답:", guard.call("restore", scope="chat-1", texts={"a1": answer})["texts"]["a1"])
        guard.child.stdin.close()
        guard.child.wait()


if __name__ == "__main__":
    main()
