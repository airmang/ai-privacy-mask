"""ai-privacy-mask 명령. 이 폴더의 파일들은 서로를 이름만으로 부르므로 폴더를 찾는 길의 맨 앞에 둔다."""

from pathlib import Path
import sys


def main():
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import run

    run.main()


def serve():
    """다른 프로그램이 붙이는 가리개. 표준 입출력으로 RPP 메시지를 주고받는다."""
    sys.path.insert(0, str(Path(__file__).resolve().parent))
    import guard

    guard.main()


def _hand(name):
    def call(*args, **more):
        sys.path.insert(0, str(Path(__file__).resolve().parent))
        import hand

        return getattr(hand, name)(*args, **more)

    return call


# 다른 파이썬 프로그램에서 부르는 함수. 하는 일은 hand.py에 적혀 있다
copy, restore, forget = map(_hand, ("copy", "restore", "forget"))
