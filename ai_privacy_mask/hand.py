"""AI 앱 없이 가린 사본을 만들고, 고친 사본과 받은 글을 진짜 이름으로 되돌린다. 가리는 일은 room.py가 한다.

사본을 손으로 건네면 AI로 가는 요청을 살피는 문(Room.gate)이 없다. 그래서 내놓기 전에 압축을 직접 풀어 한 번 더 보고,
그림이 든 사본은 따로 둔다."""

import argparse
from contextlib import contextmanager, suppress
import io
import os
from pathlib import Path
import re
import shutil
import socket
import sys
import tempfile
import time
from html import unescape
from unicodedata import normalize
import zipfile

from card import STOPPED, Card
from room import RESULTS, SEALED, Fault, Gone, Room, door_of, engine, is_text, scope_of, vacant

HOME = (
    Path.home() / ".aegis" / "copies"
)  # AI 앱으로 연 방과 이름표를 나눈다. 한쪽이 다른 쪽의 결과나 명단을 건드리지 않는다
LEFT = "이름이나 번호가 남아 사본에서 뺀 파일"
HARMLESS = re.compile(r"(?:^|/)mimetype$|/$|printerSettings|\.(?:ttf|otf|odttf|fntdata)$", re.I)
INSIDE = "안에 든 개체를 살필 수 없어 사본에서 뺀 파일"
LOOK = "놓친 이름이 있을 수 있습니다. 보내기 전에 사본을 열어 확인하세요."


def place_of(source):
    """원본에서 (방의 폴더, 그 파일 하나만 다룰 때 그 파일)."""
    source = Path(source).resolve()
    if not source.exists():
        raise Fault(f"없는 폴더나 파일입니다: {source}")
    return (source, None) if source.is_dir() else (source.parent, source)


def home_of(source, home):
    """파일 하나는 그 파일만의 이름표를 쓴다. 같은 폴더에서 만든 다른 사본의 이름표를 지우거나 바꾸지 않는다."""
    _, only = place_of(source)
    home = Path(home or HOME)
    return home / "파일" / scope_of(only) if only else home


@contextmanager
def opened(source, home, pick=None):
    """pick을 주면 사본을 만들 방, 안 주면 이미 사본을 만든 방."""
    folder, home, door = place_of(source)[0], home_of(source, home), socket.socket()
    server = os.environ.pop("SCHOOL_LLM_URL", None)  # 학교 AI 서버에도 묻지 않고 이 PC 안에서만 한다
    try:
        try:  # 같은 이름표를 둘이 한꺼번에 고치지 않게 한다
            if os.name != "nt":  # 다른 폴더가 방금 쓰고 닫은 자리도 연다. 쓰고 있는 자리는 열리지 않는다
                door.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
            door.bind(("127.0.0.1", door_of(scope_of(f"{home}\n{folder}\n사본"))))
            door.listen()
        except OSError:
            raise Fault("이 폴더의 사본을 다른 창에서 다루고 있습니다. 끝난 뒤에 다시 하세요.") from None
        book = engine("guard").Guard(home / "guard").book(scope_of(folder))
        if not pick and not (home / "rooms" / scope_of(folder)).is_dir() and not book.exists():
            raise Fault("이 폴더로 만든 가린 사본이 없습니다. 사본을 만들 때 적은 폴더를 적어 주세요.")
        room = Room(folder, home, "copy", **({"pick": pick} if pick else {}))
        try:
            yield room
        finally:
            room.close_view()
            room.guard.close()
    finally:
        door.close()
        if server is not None:
            os.environ["SCHOOL_LLM_URL"] = server


def copy(source, to=None, roster=None, home=None, ask=None):
    """source(폴더나 파일 하나)의 가린 사본을 새 폴더에 놓는다. to를 주지 않으면 원본 옆의 '… 가린 사본'이다.
    {"folder": 사본을 놓은 폴더, "pictures": 그림이 든 사본을 따로 놓은 폴더, "copied": 사본의 이름들, "skipped": 넣지 못한 원본들, "notes": {알릴 말: 파일들}}을 돌려준다. 놓은 것이 없는 폴더는 None이다.
    ask를 주면 내놓기 전에 가린 이름을 보이고 고르게 한다. (물음, [(보기, 설명)])을 받아 고른 말을 돌려주고, 그만두면 None이다."""
    folder, only = place_of(source)
    if to and not only and Path(to).resolve().is_relative_to(folder):
        raise Fault("원본 폴더 안에는 사본을 놓지 않습니다. 다른 자리를 적어 주세요.")
    roster = roster and Path(roster).resolve()
    rosters = {str(roster)}
    pick = lambda path: (
        path == only if only else str(path) not in rosters and RESULTS not in path.relative_to(folder).parts
    )
    with opened(source, home, pick) as room:
        rosters |= {*room.state.get("rosters", [])}  # 명단을 한 번 넣었으면 다음에 적지 않아도 내놓지 않는다
        if roster:
            room.state["rosters"] = sorted(rosters)
            room.learn(roster)
        clear(room)  # 지난번에 끊겨 남은 것이 있으면 이번에 넣지 않은 자료까지 나간다
        skipped = room.bring()[1]
        if (
            only
        ):  # 폴더에서 꼭 가리라고 한 말은 그 안의 파일 하나를 만들 때도 가린다. 먼저 가려 봐야 누구의 이름인지 안다
            book = engine("guard").Guard(Path(home or HOME) / "guard").book(scope_of(folder))
            old, text = engine("privacy").Book(str(book)), "\n".join(f"{p.name}\n{seen(p)[0]}" for p in room.files())
            told = {p["real"] for p in old.pairs if p.get("explicit")} - {*old.keep}
            if words := sorted(word for word in told if word in text):
                room.hide(words)
                room.reapply()
        room.news.pop(SEALED, None)
        if ask and not confirm(room, ask):
            clear(room)
            raise Fault("사본을 내놓지 않았습니다.")
        name = room.look({"0": only.stem if only else folder.name}, marked=False)["texts"]["0"]
        values = known(room)
        piles, copied = {"folder": [], "pictures": []}, []
        for path in room.files():
            rel = path.relative_to(room.work)
            origin = next((old for old, item in room.state["in"].items() if item["room"] == str(rel)), str(rel))
            text, pictures, sealed = seen(path)
            if sealed:
                room.tell(INSIDE, origin)
            elif remains(f"{name}\n{rel}\n{text}", values):
                room.tell(LEFT, origin)
            else:
                piles["pictures" if pictures else "folder"].append(rel)
                copied.append(str(rel))
        beside = Path(to).resolve() if to else (only.parent if only else folder.parent) / f"{name} 가린 사본"
        out = {"copied": copied, "skipped": skipped, "notes": {head: [*names] for head, names in room.news.items()}}
        for key, base in (("folder", beside), ("pictures", beside.with_name(beside.name + " 그림 확인"))):
            out[key] = hand_over(room.work, piles[key], base) if piles[key] else None
        clear(room)
        return out


class Ask(Card):
    send, stop = ("이대로 내놓기", "가린 사본을 폴더에 놓습니다"), ("그만두기", "사본을 내놓지 않습니다")
    end, more = "이 사본을 내놓을까요?", "빠진 이름이나 잘못 가린 말이 있으면 그대로 적어 주세요."


def confirm(room, ask):
    """AI 앱에서 띄우는 확인 카드와 같은 것을 묻는다."""
    card = Ask(room)
    room.state |= {"confirmed": [], "approved": {}}  # 전에 본 것도 내놓을 때마다 다시 보인다
    while room.state.get("unchecked"):
        name, questions = card.make()
        [one] = questions
        said = "\n\n".join(filter(None, [card.aside.replace("**", ""), one["question"]]))
        answer = ask(said, [(o["label"], o["description"]) for o in one["options"]])
        card.settle(name, {"": card.stop[0] if answer is None else answer})
        if card.typed == STOPPED:
            return False
    return True


def choose(question, options):
    """터미널에서 번호로 고르거나 말을 적는다."""
    print(f"\n{question}\n", file=sys.stderr)
    for n, (label, note) in enumerate(options, 1):
        print(f"  {n}. {label}  {note}", file=sys.stderr)
    print("번호나 이름을 적고 Enter를 누르세요. 여럿이면 쉼표로 잇습니다: ", end="", file=sys.stderr, flush=True)
    try:
        said = [part.strip() for part in input().split(",")]
    except (EOFError, KeyboardInterrupt):
        return None
    return ", ".join(options[int(p) - 1][0] if p.isdecimal() and 0 < int(p) <= len(options) else p for p in said)


def hand_over(work, files, base):
    """다 옮긴 뒤에 이름을 바꾼다. 도중에 끊겨도 덜 된 폴더를 완성된 것으로 보지 않는다."""
    base.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=base.parent, prefix=".") as half:
        for rel in files:
            (target := Path(half) / "0" / rel).parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(work / rel, target)
        target = vacant(base)
        (Path(half) / "0").rename(target)
    return target


def clear(room):
    shutil.rmtree(room.work)
    room.work.mkdir()
    room.state |= {"in": {}, "base": {}, "photos": {}}
    room.save()


def known(room):
    """이 폴더에서 가린 값 가운데 어디에 있든 그 값인 것: 석 자부터인 이름과, 숫자가 여덟 자리부터인 번호."""
    pairs = engine("privacy").Book(str(engine("guard").Guard(room.home / "guard").book(room.scope)))._real.values()
    names = {p["real"] for p in pairs if len(p["real"]) > 2 and re.fullmatch("[가-힣]+", p["real"])}
    numbers = {re.sub(r"\D", "", p["real"]) for p in pairs if not re.search("[가-힣]", p["real"])}
    return names, {number for number in numbers if len(number) > 7}


def seen(path):
    """가리개의 읽기 길을 거치지 않고 파일을 그대로 풀어 본 (글, 그림이 있는지, 살필 수 없는 개체가 있는지). 문단 안에서 갈린 글은 잇는다."""
    if not zipfile.is_zipfile(path):
        for code in ("utf-8-sig", "cp949"):
            with suppress(UnicodeDecodeError):
                text = path.read_text(encoding=code)
                return text, "data:image/" in text, False
        return "", True, False
    texts, pictures, sealed = [], False, False
    piles = [path]
    while piles:
        with zipfile.ZipFile(piles.pop()) as file:
            for item in file.infolist():
                part = file.read(item)
                texts.append(item.filename)
                if part.startswith(b"PK\x03\x04"):
                    piles.append(io.BytesIO(part))
                elif re.search(r"\.(?:xml|rels|vml|hpf|rdf)$", item.filename, re.I):
                    text = part.decode("utf-8", "replace")
                    texts += re.findall(r'="([^"<>]+)"', text)
                    text = re.sub(r"</(?:\w+:)?(?:p|si|is|c|tc|v)>", "\n", text)
                    texts.append(re.sub(r"<[^<>]*>", "", text))
                elif re.search(r"\.(?:png|jpe?g|gif|bmp|tiff?|webp|emf|wmf|svg|heic|pcx)$", item.filename, re.I):
                    pictures = True
                elif re.search(r"(?:^|/)Scripts/|\.txt$", item.filename):  # 한글이 매크로 자리에 적는 글
                    texts += [part.decode(code, "ignore") for code in ("utf-8", "utf-16-le")]
                elif part and not HARMLESS.search(item.filename):  # 옛 한글과 엑셀, 소리, 영상 같은 개체
                    sealed = True
    return unescape("\n".join(texts)), pictures, sealed


def remains(text, values):
    """아는 이름이나 번호가 글에 남았는지."""
    names, numbers = values
    text = normalize("NFC", text)
    digits = re.sub(r"(?<=\d)[-. ·/()\xa0]+(?=\d)", "", text)
    return any(name in text for name in names) or any(
        re.search(rf"(?<!\d){number}(?!\d)", digits) for number in numbers if number in digits
    )


def restore(source, files=(), text=None, home=None):
    """source는 사본을 만들 때 적은 원본. files는 원본 폴더의 'AI 결과'에 진짜 이름으로 놓고, text는 되돌린 글로 준다.
    {"files": [놓은 자리], "text": 되돌린 글, "unknown": [되돌리지 못한 표시], "marks": {표시: 진짜 값}}을 돌려준다. 원본도 받은 파일도 바꾸지 않는다.
    다른 폴더의 사본에도 [학생1]은 있으므로, 부르는 쪽은 marks를 보여 맞는 사람인지 보게 한다."""
    out = {"files": [], "text": None, "unknown": [], "marks": {}}
    with opened(source, home) as room:

        def back(text):
            answer = room.guard.call("restore", {"scope": room.scope, "texts": {"0": text}})
            out["unknown"] += [mark for mark in answer["unknown"] if mark not in out["unknown"]]
            return answer["texts"]["0"]

        def note(text):
            marks = [mark for mark in dict.fromkeys(re.findall(r"\[[가-힣]+\d+\]", text)) if mark not in out["marks"]]
            out["marks"] |= {mark: real for mark in marks if (real := back(mark)) != mark}

        for path in map(Path, files):
            if not path.is_file():
                raise Fault(f"파일이 없습니다: {path}")
            if path.suffix.lower() not in room.formats and not is_text(path):
                raise Fault(f"이 형식은 안쪽의 표시를 되돌리지 못합니다: {path.name}")
            note(f"{path.name}\n{seen(path)[0]}")
            with tempfile.TemporaryDirectory(dir=room.base) as half:
                made, name, _ = room.back(path.resolve(), Path(half))
                target = vacant(room.folder / RESULTS / Path(name).name)
                target.parent.mkdir(exist_ok=True)
                shutil.move(made, target)
            out["files"].append(target)
        if text is not None:
            note(text)
            out["text"] = back(text)
    return out


def forget(source, home=None):
    """사본을 만들며 이 PC에 남긴 이름표를 지운다. 그 뒤로는 그 사본을 되돌릴 수 없다. 내놓은 사본은 그대로 둔다."""
    with opened(source, home) as room:
        shutil.rmtree(room.base)  # 열려 있어 지우지 못하면 이름표도 그대로 둔다
        room.guard.call("scope/delete", {"scope": room.scope})
        for left in (room.home / "guard").glob("draft-*"):  # 가리개가 강제로 꺼지면 이름표의 사본이 남는다
            if time.time() - left.stat().st_mtime > 3600:  # 다른 창이 쓰는 중일 수 있다
                shutil.rmtree(left, ignore_errors=True)


COMMANDS = ("copy", "restore", "forget")


def main(argv):
    parser = argparse.ArgumentParser(prog="ai-privacy-mask", description="AI 앱 없이 가린 사본을 만들고 되돌립니다.")
    kinds = parser.add_subparsers(dest="kind", required=True)
    one = kinds.add_parser("copy", help="가린 사본을 새 폴더에 만듭니다")
    one.add_argument("source", type=Path, help="폴더나 파일 하나")
    one.add_argument("--roster", type=Path, help="학생 명단(csv, xlsx, xls, cell). 넣으면 놓치는 이름이 줄어듭니다")
    one.add_argument("--to", type=Path, help="사본을 놓을 새 폴더")
    one.add_argument("--yes", action="store_true", help="가린 이름을 묻지 않고 바로 내놓습니다")
    one = kinds.add_parser("restore", help="고친 사본이나 받은 글을 진짜 이름으로 되돌립니다")
    one.add_argument("source", type=Path, help="사본을 만들 때 적은 폴더나 파일")
    one.add_argument("files", type=Path, nargs="*", help="되돌릴 파일. 적지 않으면 붙여 넣은 글을 되돌립니다")
    one = kinds.add_parser("forget", help="사본을 만들며 이 PC에 남긴 이름표를 지웁니다")
    one.add_argument("source", type=Path, help="사본을 만들 때 적은 폴더나 파일")
    for one in kinds.choices.values():
        one.add_argument("--home", type=Path, help="이름표를 두는 곳")
    args = parser.parse_args(argv)
    say = lambda text: print(text, file=sys.stderr)
    listed = lambda head, names: say(f"{head}:\n" + "\n".join(f"  {name}" for name in names)) if names else None
    try:
        if args.kind == "forget":
            forget(args.source, args.home)
            return say("이름표를 지웠습니다. 전에 내놓은 사본은 그대로 있지만, 이제 진짜 이름으로 되돌릴 수 없습니다.")
        if args.kind == "restore":
            if not args.files:
                say("되돌릴 글을 붙여 넣고, 새 줄에서 Ctrl+D(윈도는 Ctrl+Z를 누르고 Enter)를 누르세요.")
            out = restore(args.source, args.files, None if args.files else sys.stdin.read(), args.home)
            if out["text"] is not None:
                print(out["text"])
            listed("되돌린 파일", out["files"])
            listed("되돌린 표시. 다른 사람으로 바뀌지 않았는지 보세요", [f"{a} {b}" for a, b in out["marks"].items()])
            return listed("모르는 표시라 그대로 두었습니다", out["unknown"])
        say("자료를 가리는 중입니다…")
        ask = choose if sys.stdin.isatty() and sys.stderr.isatty() and not args.yes else None
        out = copy(args.source, args.to, args.roster, args.home, ask)
    except (Fault, Gone, OSError) as error:
        sys.exit(str(error))
    listed("가릴 수 없어 넣지 않은 파일", out["skipped"])
    for head, names in out["notes"].items():
        listed(head, names)
    if not out["copied"]:
        sys.exit("가린 사본을 만들지 못했습니다.")
    if out["folder"]:
        say(f"가린 사본: {out['folder']}")
    if out["pictures"]:
        say(f"그림이 든 사본: {out['pictures']}\n  그림은 가리지 못했습니다. 이름이나 얼굴이 없는지 직접 보고 쓰세요.")
    say(LOOK)
