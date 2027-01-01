"""가린 자료 방. 폴더의 자료를 가린 사본으로 놓고, AI 앱의 훅에 답하고, 결과를 진짜 값으로 되돌려 원래 폴더에 둔다.

어느 앱에 붙이든 이 파일이 가리는 일을 모두 한다. 앱마다 다른 것(여는 법, 훅 답의 꼴)은 run.py에 있다.

왜 사본인가: 훅만으로 진짜 파일을 가리면 Claude Code의 고치기 도구는 훅보다 먼저 파일과 맞대 보아 가명을 찾지 못하고,
실패한 명령의 출력은 바꿀 길이 없어 이름이 그대로 나간다(2.1.357에서 확인). 디스크에 진짜 이름이 없으면 둘 다 생기지 않는다.
"""

import base64
from contextlib import suppress
import csv
import hashlib
import importlib
import importlib.util
from importlib.metadata import PackageNotFoundError, version
import json
import os
from pathlib import Path
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from unicodedata import normalize
import zipfile

import pdf

HERE = Path(__file__).resolve().parent
BESIDE = HERE / "guard.py"  # 따로 까는 묶음(aegis/package)에서는 바로 옆에 있다
GUARD = [sys.executable, str(BESIDE if BESIDE.exists() else HERE.parents[1] / "app/engine/guard.py")]
try:
    MADE = version("ai-privacy-mask")
except PackageNotFoundError:  # 따로 깔지 않고 저장소에서 바로 돌릴 때
    MADE = ""
RESULTS = "AI 결과"
COPIES = re.compile(r" 가린 사본(?: 그림 확인)?(?: \(\d+\))?$")  # hand.py가 내놓은 폴더. 다시 가려 넣지 않는다
PICTURES = {".png", ".jpg", ".jpeg", ".gif", ".webp", ".bmp", ".tif", ".tiff", ".heic", ".pdf"}
# 글자를 읽어 이름을 표시로 바꾼 사본을 놓을 수 있는 사진
PHOTOS = {".png", ".jpg", ".jpeg", ".webp", ".bmp", ".tif", ".tiff"}
# Claude Code는 50만 바이트가 넘거나 한쪽이 2000점을 넘는 그림을 다시 적어 보낸다(2.1.358에서 확인). 바이트가 달라지면 문이 막으므로 그보다 작게 놓는다
HEAVY = 480_000
CODE = {".py", ".js", ".mjs", ".ts", ".sh", ".ps1", ".bat", ".pyc"}  # AI가 일하며 짠 것은 결과가 아니다
SHOWABLE = PHOTOS | {
    ".txt",
    ".md",
    ".csv",
    ".hwpx",
    ".docx",
    ".xlsx",
    ".pptx",
}  # 열면 도는 파일(.bat 따위)은 폴더만 연다
OLD = {".xls", ".cell"}  # 가린 .xlsx 사본으로 놓는 것
YES = {"ㅇ", "응", "네", "예", "ㅇㅇ", "보내", "보내기", "y", "yes"}
# 파일을 못 다루는 가리개에도 글로 넘길 수 있는 것. json은 숫자로 적힌 학번을 표시로 바꾸면 깨져서 뺀다
TEXT = {".txt", ".md", ".csv"}
STUCK = "진짜 이름으로 되돌리지 못했거나 파일이 다른 프로그램에 열려 있어 아직 옮기지 못했습니다"
STRAYED = "이 대화가 가리개를 거치지 않고 나가 여기서 멈췄습니다. 이 창을 닫고, 회사나 학교가 정한 Claude Code 연결 설정이 있는지 보세요"
WITH_PHOTOS = 'uv tool install --reinstall "ai-privacy-mask[photo]"'
UNSEEN = "(여기서는 보여 주지 않는 그림입니다)"
SEALED = "글만 가렸고, 살필 수 없는 그림 따위는 AI에게 보여 주지 않습니다"
WIPED = "(가리지 못해 지운 내용)"
# 요청에서 앱이 정한 값이 적히는 칸. 도구 설명에서는 선생님이 정한 칸의 이름일 수도 있어, 안에 다른 칸이 들었으면 그 안도 본다(kept)
KEPT = {
    "type",
    "id",
    "tool_use_id",
    "model",
    "role",
    "name",
    "tool_name",
    "signature",
    "media_type",
    "metadata",
    "cache_control",
    "required",
    "text_provenance",
    "call_id",
    "encrypted_content",
    "status",
    "phase",
    "prompt_cache_key",
}
WHOLE = {"metadata", "cache_control", "required", "text_provenance"}


def kept(key, value):
    """살피지 않고 그대로 두는 칸인지."""
    if key in WHOLE:  # 도구의 칸 이름이 metadata일 수도 있다. 그때는 설명이 든 꼴이다
        return not (isinstance(value, dict) and value.keys() & {"description", "properties", "items"})
    return key in KEPT and not isinstance(value, (dict, list))


# 글자로 바꿔 적은 파일(base64). 앱이 긴 출력의 가운데를 잘라 첫머리가 없을 수도 있으므로, 무엇인지 묻지 않고 긴 덩어리면 지운다.
# 한 줄로 길거나, 긴 줄이 여럿 이어진 것. json에 담기면 줄바꿈이 \\n으로 적힌다
BLOB = re.compile(
    r"(?<![A-Za-z0-9+/])(?:[A-Za-z0-9+/]{200,}={0,2}|(?:[A-Za-z0-9+/]{60,}={0,2}[ \t]*(?:\r?\n|(?:\\r)?\\n)[ \t]*){4,})"
)
UNREAD = "(글자로 바꿔 적은 그림이나 파일은 가릴 수 없어 보여 주지 않습니다)\n"
CALLS = {"input", "arguments", "action"}  # AI가 도구에 넘긴 것. 안의 칸 이름은 도구가 정한다
FORMS = {"text", "create", "update", "content", "files_with_matches", "count"}  # 도구 결과의 꼴을 적는 말
GIVEN = "선생님이 친 말에서 개인정보만 표시로 바꾼 것이다."
GUIDE = """이 폴더의 자료는 개인정보를 가린 사본이다. {marks} 같은 대괄호 표시는 실제 이름과 번호를 대신한다.
표시는 글자 그대로 쓴다. 풀어 쓰거나, 번호를 바꾸거나, 표시와 조사 사이에 다른 글자를 넣지 않는다.
같은 표시는 같은 값이다. 그 밖에는 번호가 같아도 이어진 값이 아니다. 어느 학생의 전화인지는 번호가 아니라 같은 줄에 적힌 것으로 안다.{note}
화면에 보이는 글과 이 폴더에 만들거나 고친 파일의 표시는 선생님 PC에서 진짜 값으로 되돌아가므로, 진짜 이름을 묻거나 찾지 않는다.
명령에서는 이 폴더의 파일을 상대 경로로 부른다. 결과 파일은 이 폴더에 저장한다. 차례가 끝나면 저절로 선생님 폴더로 옮겨진다. 폴더 밖의 파일은 읽지 않는다.
선생님이 원래 폴더나 그 안의 파일을 말하면 이 폴더의 같은 이름 사본을 뜻한다. 직접 열라고 해도 사본을 열어 답한다. 자료는 같고 이름만 가려져 있다.
'AI 결과' 폴더에는 지난번까지 만든 결과가 있다. 지난 결과를 이어서 고칠 때는 그 폴더의 파일을 고친다.
사진은 읽은 이름과 번호 자리에 표시를 적은 그림으로 있고, 그대로 열어 볼 수 있다. 자르거나 고친 그림과 새로 만든 그림은 열리지 않는다. 그림으로 줄 수 없는 사진은 읽은 글만 '이름.png.md'처럼 있다.
PDF는 글과 표만 옮긴 '이름.pdf.md'로 있다. 그림과 원래 모양은 없다. "## 3쪽"은 원본의 쪽이다.
선생님의 옛 엑셀(.xls)과 한셀(.cell)은 이름이 같은 .xlsx로 바꿔 두었다. 결과도 .xlsx로 만든다.
.hwpx, .xlsx, .pptx, .docx는 파이썬(python-hwpx, openpyxl, python-pptx, python-docx)으로 읽고 쓸 수 있다."""


class Fault(Exception):
    pass


class Gone(Exception):
    """가리개가 끝나 버렸다. 파일 하나를 거절한 것(Fault)과 달리, 하던 일을 이어 가면 안 된다."""


class Guard:
    """RPP 가리개를 자식 프로세스로 띄우고 한 줄에 한 메시지씩 주고받는다. 규격대로 답하는 가리개면 무엇이든 된다."""

    def __init__(self, command):
        self.process = subprocess.Popen(
            command,
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            text=True,
            encoding="utf-8",
            # 창에서 친 Ctrl+C에 가리개가 먼저 꺼지면 남은 결과를 옮기지 못한다. 우리가 끝나면 함께 끝난다
            start_new_session=os.name != "nt",
            creationflags=subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0,
        )
        self.count = 0

    def call(self, method, params):
        self.count += 1
        # 멈춘 가리개를 끝없이 기다리지 않는다. 끝내면 아래에서 빈 줄을 읽는다. 자료가 많은 폴더는 처음 가리는 데 몇 분이 든다
        timer = threading.Timer(3600 if "files" in params else 600, self.process.kill)
        timer.daemon = True
        timer.start()
        try:
            print(
                json.dumps(
                    {"jsonrpc": "2.0", "id": self.count, "method": method, "params": params}, ensure_ascii=False
                ),
                file=self.process.stdin,
                flush=True,
            )
            if not (line := self.process.stdout.readline()):
                raise Gone("가리개가 멈췄습니다.")
            answer = json.loads(line)
        except OSError as error:
            raise Gone("가리개가 멈췄습니다.") from error
        except ValueError as error:
            raise Fault("가리개가 답하지 않습니다.") from error
        finally:
            timer.cancel()
        if answer["id"] != self.count:
            raise Fault("가리개가 다른 물음에 답했습니다.")
        if "result" not in answer:
            raise Fault(answer["error"]["message"])
        return answer["result"]

    def close(self):
        try:
            self.process.stdin.close()
        except OSError:
            pass  # 이미 끝났다
        self.process.wait(10)


def scope_of(folder):
    return hashlib.sha256(str(folder).encode()).hexdigest()[:12]


def door_of(scope):
    """폴더마다 정해진 포트. 나가는 연결에 운영체제가 쓰는 32768번부터는 피한다. 겹치면 폴더가 이미 열려 있다고 잘못 안다."""
    return 20000 + int(scope, 16) % 12000


def digest(path):
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def is_picture(text):
    """그림을 글자로 적은 것(base64)인지. 첫머리의 표식으로만 안다."""
    text = re.sub(r"^\s*data:image/[^,]*,", "", text)
    return text.startswith(("iVBORw0KGgo", "/9j/", "R0lGOD", "UklGR")) and re.fullmatch(r"[A-Za-z0-9+/=\s]+", text)


def picture(block):
    """요청에 실린 그림의 바이트. Claude는 source에, Codex는 image_url에 싣는다. 주소만 적은 것 따위는 빈 것이다."""
    source = block.get("source")
    code = (
        source.get("data")
        if isinstance(source, dict)
        else re.sub(r"^data:image/[a-z]+;base64,", "", str(block.get("image_url")))
    )
    try:
        return base64.b64decode(code, validate=True)
    except (ValueError, TypeError):
        return b""


def shows_picture(path):
    """열면 AI에게 그림으로 보일 파일인지. 이름을 바꾼 것도 첫머리로 안다."""
    if path.suffix.lower() in PICTURES:
        return True
    if not path.is_file():
        return False
    with path.open("rb") as file:
        return file.read(12).startswith((b"\x89PNG", b"\xff\xd8\xff", b"GIF8", b"RIFF", b"BM", b"%PDF"))


def engine(name):
    """가리개 곁의 부품. 켜는 데 1~2초가 들어 쓸 일이 있을 때만 부른다."""
    if (at := str(Path(GUARD[1]).parent)) not in sys.path:
        sys.path.append(at)
    return importlib.import_module(name)


def photo_parts():
    """사진에서 글자를 읽는 부품이 깔려 있는지. 무거워서 따로 까는 묶음에서는 [photo]를 붙였을 때만 깔린다."""
    return importlib.util.find_spec("rapidocr") is not None


def as_xlsx(path, room):
    """옛 엑셀과 한셀이면 임시 자리에 .xlsx로 바꿔 놓는다. 한셀이 저장한 .xlsx도 서식이 달라 고쳐 놓는다. 그 밖에는 받은 자리를 그대로 돌려준다."""
    if (kind := path.suffix.lower()) not in OLD | {".xlsx"}:
        return path
    if kind == ".xlsx":
        try:
            with zipfile.ZipFile(path) as file:
                if (
                    file.getinfo("xl/styles.xml").file_size > 50 << 20  # 터무니없이 크게 풀리는 것은 가리개가 거절한다
                    or b"AlternateContent" not in file.read("xl/styles.xml")
                ):
                    return path
        except (KeyError, zipfile.BadZipFile):
            return path  # 읽을 수 있는지는 가리개가 본다
    made = Path(room) / hashlib.sha256(str(path).encode()).hexdigest()[:16] / (path.stem + ".xlsx")
    made.parent.mkdir()
    try:
        made.write_bytes(engine("unpack").modern(path, ".xlsx"))
    except Exception as error:  # noqa: BLE001 - 망가진 파일이 어떤 오류를 낼지 모른다. 하나 때문에 폴더를 못 열지 않게 한다
        raise Fault("읽지 못했습니다.") from error
    return made


def plain(text):
    """json이 \\uac00처럼 적은 글자를 풀어 적는다. 뜻은 같고, 글로만 보는 가리개도 이름과 표시를 알아본다."""
    return re.sub(
        r"(?<!\\)((?:\\\\)*)\\u([0-9a-fA-F]{4})",
        lambda m: m[1] + char if "\u00a0" < (char := chr(int(m[2], 16))) < "\ud800" else m[0],
        text,
    )


def whole_json(path):
    """AI가 새로 쓴 json이 쓰다 만 것이면 옮기지 않는다. 한 줄에 하나씩 적은 것은 된다. 교사가 넣은 것은 원래 틀려 있을 수 있어 묻지 않는다."""
    text = path.read_text(encoding="utf-8-sig")
    try:
        json.loads(text)
    except ValueError as error:
        try:
            [json.loads(line) for line in text.splitlines() if line.strip()]
        except ValueError:
            raise Fault("쓰다 만 파일입니다.") from error


def is_text(path):
    try:
        path.read_text(encoding="utf-8-sig")
        return True
    except UnicodeDecodeError:
        return False


def one_name(text):
    """되돌린 이름을 폴더나 파일 하나의 이름으로 쓸 꼴. 진짜 이름에 든 빗금이 다른 폴더를 가리키지 않게 한다."""
    return re.sub(r"[/\\\0]", "_", text) if text.strip(". ") else "_"


def launch(path):
    if sys.platform == "win32":
        os.startfile(path)
    elif sys.platform == "darwin":
        subprocess.run(["open", path], check=True, capture_output=True)
    else:
        subprocess.Popen(["xdg-open", path], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)


def vacant(path):
    """이미 있는 파일을 덮지 않는 자리."""
    target, n = path, 1
    while target.exists():
        n += 1
        target = path.with_name(f"{path.stem} ({n}){path.suffix}")
    return target


def flat(text):
    return re.sub(r"[\\/]+", "/", normalize("NFC", text)).lower()


def named(path, command):
    """명령이 이 자리를 부르는지. 이름이 그것으로 시작할 뿐인 다른 자리는 아니다."""
    return any(
        re.search(rf"(?<![\w./~-]){re.escape(form.rstrip('/'))}(?![\w.-])", flat(command)) for form in spellings(path)
    )


def spellings(path):
    """명령에 적힐 수 있는 꼴들. C:/a, /c/a(윈도의 Git Bash), ~/a"""
    whole, home = flat(str(path)), flat(str(Path.home()))
    return [
        whole,
        *(["/" + whole[0] + whole[2:]] if whole[1:2] == ":" else []),
        *(sign + whole[len(home) :] for sign in ("~", "$home", "${home}") if whole.startswith(home + "/")),
    ]


class Room:
    def __init__(self, folder, home, app, guard=GUARD, pick=lambda path: True):
        """pick은 폴더의 파일 가운데 넣을 것인지 답한다."""
        self.folder, home, self.pick = Path(folder).resolve(), Path(home).resolve(), pick
        self.scope = scope_of(self.folder)
        # 가리개마다 이름표가 달라 사본도 따로 둔다
        other = "" if guard == GUARD else "-" + hashlib.sha256(json.dumps(guard).encode()).hexdigest()[:8]
        self.base = home / "rooms" / (self.scope + other)
        self.work = self.base / "work"
        self.work.mkdir(parents=True, exist_ok=True)
        with suppress(OSError):  # 되돌린 결과와 명단이 잠시 놓이는 곳이라 이 PC의 다른 사용자가 읽지 못하게 한다
            self.base.chmod(0o700)
        self.home = home
        self.state_file = self.base / "state.json"
        self.state = (
            json.loads(self.state_file.read_text(encoding="utf-8"))
            if self.state_file.exists()
            else {"in": {}, "base": {}}
        )
        # 사본을 가린 판과 명단. 바뀌었으면 놓친 이름이 남아 있을 수 있어 bring이 모두 다시 가린다
        self.by = {"made": MADE}
        self.news = {}  # 선생님께 아직 알리지 않은 것. 말머리마다 파일
        self.placed = {}  # 이 창에서 놓은 결과. 이것만 새 판으로 바꾸고, 다른 파일은 덮지 않는다
        self.lock = threading.RLock()  # 훅은 한꺼번에 여럿 온다. 이름표는 한 번에 하나만 고친다
        self.pending, self.doubt, self.wanted = None, False, []
        self.smooth = False  # 친 말을 막지 않고, 문이 가려 보낸 것을 보여 주기만 하는 앱인지
        self.quiet = False  # 창이 없어 앱이 훅의 알림을 보이지 않는다. 알릴 것은 끝날 때 한꺼번에 적는다
        self.passed, self.strayed = None, False  # passed: 요청이 문을 지난 적이 있는지. 문이 없는 앱은 None
        self.seen, self.grown = {}, False  # 문 앞에서 이미 살핀 글과 가린 글. grown: 그 뒤로 아는 이름이 늘었다
        self.clean = set()  # 이미 살펴 가린 자료의 줄. AI가 그 자료를 읽을 때마다 처음부터 다시 살피지 않는다
        self.broken = False  # 자료를 다 가리지 못한 채 창이 열렸다. 아무것도 내보내지 않는다
        self.direct, self.left, self.outbox = False, "", {}  # direct: 가린 말을 묻지 않고 앱에 따로 건넬 수 있는 창
        self.guard = Guard([*guard, "--home", str(home / ("guard" + other))])
        about = self.guard.call("initialize", {"protocol": "0.3", "host": {"name": app, "version": "0.1"}})
        self.features = set(about["features"])
        self.formats = set(about["formats"]) if "files" in self.features else TEXT
        self.literal = about["literal_kind"]
        self.viewed = None  # 선생님이 보려고 연 사본의 복사본이 든 폴더
        self.past = None  # 지난 카드의 문답을 대화에서 빼는 것. card와 같은 것이고, 카드를 띄우지 않을 때도 있다
        self.card = None  # 보내기 전에 묻는 카드(card.py). 창에서 여는 Claude Code에만 있다
        self.guide = GUIDE.format(
            marks=", ".join(f"[{kind}1]" for kind in about["kinds"] if kind != about["literal_kind"]),
            note=" [학생1]과 [학생이름1]은 같은 사람이다." if about["profile"] == "ko-school" else "",
        )
        self.guard.call("scope/open", {"scope": self.scope})

    def save(self):
        temp = self.state_file.with_suffix(".tmp")
        temp.write_text(json.dumps(self.state, ensure_ascii=False, indent=1), encoding="utf-8")
        temp.replace(self.state_file)

    def files(self):
        return [
            p
            for p in sorted(self.work.rglob("*"))
            if p.is_file()
            and not p.is_symlink()  # 폴더 밖의 파일을 결과라며 옮기지 않는다
            and not any(part.startswith(".") or part == "__pycache__" for part in p.relative_to(self.work).parts)
        ]

    # ── 글 ──────────────────────────────────────────────────────────────

    def look(self, texts, marked=True, hide=(), noted=()):
        """noted는 이미 살핀 글이라 아는 값만 바꾸면 되는 것. marked는 이미 준 표시가 섞여 있을 수 있는 글인지. 도구의 출력과 선생님이 화면을 보고 친 말이 그렇다."""
        out = self.guard.call(
            "mask",
            {
                "scope": self.scope,
                "marked": marked,
                "texts": texts,
                "hide": list(hide),
                **({"hints": dict.fromkeys(noted, "seen")} if noted and "hints" in self.features else {}),
            },
        )
        self.grown |= bool(out["added"] or hide)
        for key in self.guard.call("check", {"scope": self.scope, "texts": out["texts"]})["left"]:
            out["texts"][key] = WIPED
        return out

    def mask(self, texts, noted=()):
        out = self.look(texts, noted=noted)
        if out["added"]:
            self.reapply()
        return out["texts"]

    def note(self, texts):
        self.clean.update(line.strip() for text in texts for line in text.split("\n"))

    def noted(self, text):
        """모든 줄이 이미 가린 자료의 것인지. 그런 글은 이름을 새로 찾지 않고, 아는 값이 남았는지만 본다.
        앞에 붙은 것은 줄 번호로 보일 때만 지나친다. 네 자리부터는 학번이나 전화번호일 수 있어, 앞줄에서 하나씩 이어 온 것만 줄 번호다."""
        last = None
        for line in text.split("\n"):
            if line.strip() and line.strip() not in self.clean:
                number = re.match(r"\s*([1-9]\d*)(?:\t|→|[:-](?!\d))", line)
                if not number or len(number[1]) > 3 and int(number[1]) - 1 != last:
                    return False
                last = int(number[1])
                if (rest := line[number.end() :].strip()) and rest not in self.clean:
                    return False
        return True

    def hide(self, words):
        """꼭 가릴 말. 어느 가리개든 한 번 넘기면 이 폴더에서는 늘 가린다."""
        self.wanted += words  # 답을 받지 못하면 다음에 다시 넘긴다
        self.look({"0": "-"}, hide=self.wanted)
        self.state["opened"] = [mark for mark in self.state.get("opened", []) if self.restore(mark) not in self.wanted]
        self.wanted = []

    def free(self, marks):
        """AI가 아직 보지 않은 표시를 푼다. 규격에 없는 물음이라 우리 가리개에만 있다. 놓은 사본은 원본에서 다시 만든다."""
        try:
            self.guard.call("aegis/free", {"scope": self.scope, "marks": marks})
        except Fault:
            return  # 다음 카드에 그대로 보인다
        self.state.setdefault("opened", []).extend(marks)
        self.state["in"], self.seen = {}, {}
        self.bring()

    def doubts(self, items):
        """사본들에 가리지 않고 남은, 이름일 수 있는 말과 거기 든 표시. 규격에 없는 물음이라 우리 가리개에만 있다."""
        files, texts = [], {}
        for rel, item in items.items():
            path = self.work / item["room"]
            if (text := self.state.get("photos", {}).get(item["stamp"])) is not None:
                texts[rel] = f"{Path(item['room']).with_suffix('')}\n{text}".replace(os.sep, " ")
            elif path.suffix.lower() in self.formats and path.is_file():
                files.append({"id": rel, "path": str(path), "name": item["room"]})
        ask = lambda files, texts: self.guard.call(
            "aegis/doubts", {"scope": self.scope, "files": files, "texts": texts}
        )
        try:
            return ask(files, texts) | {"unread": []}
        except Fault:  # 하나를 못 읽는다고 다른 사본의 것까지 잃지 않는다
            out = {"words": [], "marks": [], "unread": []}
            for some in [*([[file], {}] for file in files), [[], texts]]:
                try:
                    one = ask(*some)
                    out["words"] += one["words"]
                    out["marks"] += one["marks"]
                except Fault:
                    out["unread"] += [file["id"] for file in some[0]] or [*texts]
            words = {w["word"]: w for w in sorted(out["words"], key=lambda w: w["chance"])}
            return out | {"words": sorted(words.values(), key=lambda w: -w["chance"])}

    def view(self, items):
        """가린 사본의 복사본을 원래 프로그램으로 연다. 사본을 바로 열면 윈도에서는 잠겨 AI가 고치지 못한다. 열지 못하면 거짓."""
        self.close_view()
        self.viewed = Path(tempfile.mkdtemp(dir=self.base))  # 치우지 못한 것은 다음에 bring이 치운다
        for item in items.values():
            target = self.viewed / item["room"]
            target.parent.mkdir(parents=True, exist_ok=True)
            shutil.copyfile(self.work / item["room"], target)
        try:
            launch(target if len(items) == 1 and target.suffix.lower() in SHOWABLE else self.viewed)
        except (OSError, subprocess.SubprocessError):
            return False
        return True

    def close_view(self):
        if self.viewed:
            shutil.rmtree(self.viewed, ignore_errors=True)
        self.viewed = None

    def learn(self, path):
        """학생 명단(머리글에 '이름'이 있는 표). 명단을 배우지 못하는 가리개에는 거기 적힌 이름과 번호를 꼭 가릴 말로 넘긴다."""
        self.by["roster"] = digest(path)
        if "teach" in self.features:
            self.guard.call("teach", {"scope": self.scope, "roster": str(path)})
            return
        if path.suffix.lower() != ".csv":
            raise Fault("이 가리개에는 csv 명단만 넣을 수 있습니다.")
        try:
            with path.open(encoding="utf-8-sig", newline="") as file:
                head, *rows = [[cell.strip() for cell in row] for row in csv.reader(file) if row]
            names = [row[head.index("이름")] for row in rows]
        except (ValueError, IndexError) as error:  # UTF-8이 아닌 것도 ValueError다
            raise Fault("'이름' 칸이 있는 UTF-8 csv가 아닙니다.") from error
        self.hide(
            dict.fromkeys(
                word
                for word in [
                    *names,
                    *(name[1:] for name in names if len(name) == 3),
                    *(cell for row in rows for cell in row),
                ]
                if len(word) > 1
            )
        )

    def restore(self, text):
        return self.guard.call("restore", {"scope": self.scope, "texts": {"text": text}})["texts"]["text"]

    # ── 파일 ────────────────────────────────────────────────────────────

    def copies(self, files, room, **more):
        """[(자리, 원본)]을 가려 임시 자리에 만든다. {자리: 만든 것}을 돌려주고, 못 만든 것은 거기 없다."""

        def put_texts(some):
            texts = {}
            for n, (_, path) in enumerate(some):
                try:
                    texts[str(n)], texts[f"n{n}"] = path.read_text(encoding="utf-8-sig"), path.stem
                except UnicodeDecodeError as error:
                    raise Fault("읽지 못했습니다.") from error
            out, done = self.look(texts, marked="reapply" in more)["texts"], {}
            for n, (key, path) in enumerate(some):
                if WIPED in (out[str(n)], out[f"n{n}"]):
                    raise Fault("다 가리지 못했습니다.")
                target = Path(room) / hashlib.sha256(str(key).encode()).hexdigest()[:16]
                target.write_text(out[str(n)], encoding="utf-8")
                done[key] = {"path": str(target), "name": out[f"n{n}"] + path.suffix}
            return done

        def put(some):
            if "files" not in self.features or "reapply" in more and "reapply" not in self.features:
                return put_texts(some)
            made = self.guard.call(
                "mask",
                {
                    "scope": self.scope,
                    **more,
                    "files": [
                        {
                            "id": str(n),
                            "path": str(path),
                            "out": str(Path(room) / hashlib.sha256(str(key).encode()).hexdigest()[:16]),
                        }
                        for n, (key, path) in enumerate(some)
                    ],
                },
            )["files"]
            return {key: item for (key, _), item in zip(some, made)}

        if not files:
            return {}
        try:
            return put(files)
        except Fault:  # 하나가 깨졌다고 모두 못 여는 일이 없게 하나씩 다시 한다
            done = {}
            for one in files:
                try:
                    done |= put([one])
                except Fault:
                    pass  # 놓이지 않은 것은 부르는 쪽이 안다
            return done

    def folders(self, paths, marked=True):
        """폴더 이름마다 가린 이름."""
        names = sorted({part for path in paths for part in path.parent.parts} - {RESULTS})
        return {RESULTS: RESULTS} | (
            dict(zip(names, self.look({str(n): name for n, name in enumerate(names)}, marked)["texts"].values()))
            if names
            else {}
        )

    def reapply(self):
        """새로 안 이름이 먼저 놓은 사본에 남아 있으면 마저 가리고, 살펴서 깨끗하지 않은 파일은 뺀다. 바뀐 것이 있었는지 돌려준다."""
        # 모두 다시 가리면 자료가 많을 때 십몇 초가 든다. 살피는 것은 1초가 안 된다
        left, changed = self.unclean(), False
        if not left:
            return False
        again = {
            Path(rel): item["source"]
            for rel, item in self.state["in"].items()
            if (path := self.work / item["room"]) in left
            and path.suffix.lower() in PHOTOS
            and self.untouched(path)
            and (source := self.folder / rel).is_file()
            and digest(source) == item["source"]
        }
        if again:  # 사진은 새 이름까지 원본에서 다시 가린다
            changed = True
            for rel in list(again):
                item = self.state["in"][str(rel)]
                path = self.work / item["room"]
                aside = self.base / "빼는 사진"
                os.replace(path, aside)  # 치우고 나서 견준다. 그사이 AI가 고쳐 썼으면 되돌려 놓고 결과로 다룬다
                if digest(aside) != item["stamp"]:
                    os.replace(aside, vacant(path))
                    del again[rel]
                    continue
                aside.unlink()
                self.forget(item["room"])  # 파일은 이미 치웠다. 그 자리에 새로 생긴 것은 AI의 결과다
            self.place(list(again), {str(rel): source for rel, source in again.items()})
            self.save()
        files = [p for p in left if p.suffix.lower() in self.formats]
        with tempfile.TemporaryDirectory(dir=self.base) as room:
            stamps = {p: digest(p) for p in files}
            made = self.copies([(p.relative_to(self.work), p) for p in files], room, reapply=True)
            masked = self.folders(made)
            for rel, item in made.items():
                old = self.work / rel
                target = self.work.joinpath(*(masked[part] for part in rel.parent.parts), item["name"])
                stamp = stamps[old]
                if target != old or digest(Path(item["path"])) != stamp:
                    if digest(old) != stamp:
                        continue  # 가리는 사이에 AI가 더 썼다. 덮지 않고, 아래에서 결과로 옮긴 뒤 뺀다
                    changed = True
                    target.parent.mkdir(parents=True, exist_ok=True)
                    if target != old:
                        target = vacant(target)
                    os.replace(item["path"], target)  # 먼저 놓고 지운다. 도중에 끊겨도 하나는 남는다
                    if target != old:
                        old.unlink()
                    self.moved(str(rel), str(target.relative_to(self.work)), stamp)
        if changed:
            self.save()  # 아래에서 끊겨도, 옮긴 사본을 다음에 AI의 결과로 보지 않게 한다
        out = self.unclean()
        if out:
            changed = True
            self.collect()  # AI가 고친 것이면 결과부터 옮긴다
            for path in out:
                self.take_out(path)
        self.prune()
        if changed:
            self.save()
        return changed

    def unclean(self):
        """AI 자리의 파일 가운데 아는 값이 남았거나 살피지 못한 것."""

        def left(kind, items):
            """items는 {파일: 살필 것}. 한꺼번에 살피지 못하면 하나씩 본다."""
            keys = list(items)
            try:
                return (
                    [
                        keys[int(n)]
                        for n in self.guard.call(
                            "check",
                            {
                                "scope": self.scope,
                                kind: (
                                    [{"id": str(n), "path": str(p)} for n, p in enumerate(keys)]
                                    if kind == "files"
                                    else {str(n): t for n, t in enumerate(items.values())}
                                ),
                            },
                        )["left"]
                    ]
                    if keys
                    else []
                )
            except Fault:
                if len(keys) > 1:
                    return [p for key in keys for p in left(kind, {key: items[key]})]
                return [] if kind == "files" and is_text(keys[0]) else keys  # 쓰다 만 json은 글로만 본다

        def text(path):
            """이름과 글. 놓은 사진은 가린 글로 본다. AI가 만든 그림이나 PDF는 안을 볼 길이 없어 이름만 본다."""
            name = str(path.relative_to(self.work)).replace("_", " ")
            if path.suffix.lower() in PHOTOS:
                return name + "\n" + (self.photo(path.read_bytes()) or "")
            try:
                return name + "\n" + plain(path.read_text(encoding="utf-8-sig"))
            except UnicodeDecodeError:
                return name

        files = self.files()
        return list(
            dict.fromkeys(
                left("files", {p: p for p in files if "files" in self.features and p.suffix.lower() in self.formats})
                + left("texts", {p: text(p) for p in files})
            )
        )

    def photo(self, raw):
        """이름을 표시로 바꿔 놓은 바로 그 사진이면 거기서 읽어 가린 글. 한 바이트라도 다르면 None이다."""
        return self.state.get("photos", {}).get(hashlib.sha256(raw).hexdigest())

    def take_out(self, path):
        """AI 자리에서 뺀다. 원본의 사본이거나 이미 옮긴 결과면 지우고, 아니면 따로 둔다."""
        rel = str(path.relative_to(self.work))
        if digest(path) != self.state["base"].get(rel):
            aside = self.base / "따로 둔 것"
            aside.mkdir(exist_ok=True)
            aside = vacant(aside / path.name)
            shutil.copyfile(path, aside)
            self.tell("이름이 남아 있어 따로 두었습니다", str(aside))
        self.drop(rel)

    def tell(self, head, name):
        self.news.setdefault(head, {})[name] = None

    def report(self):
        """알릴 것을 한 번만 돌려준다."""
        news, self.news = self.news, {}
        return "\n".join(f"{head}: {', '.join(names)}" for head, names in news.items() if names)

    def moved(self, old, new, stamp):
        """가리개가 고친 것은 AI의 결과가 아니다. AI가 손대지 않은 사본이면 고친 것을 새 기준으로 삼는다."""
        fresh = digest(self.work / new)
        base = self.state["base"].pop(old, None)
        if base:
            self.state["base"][new] = fresh if base == stamp else base
        if old in self.placed:
            self.placed[new] = self.placed.pop(old)
        for entry in self.state["in"].values():
            if entry["room"] == old:
                entry.update({"room": new, "stamp": fresh if entry["stamp"] == stamp else entry["stamp"]})

    def drop(self, rel):
        (self.work / rel).unlink(missing_ok=True)
        self.forget(rel)

    def forget(self, rel):
        self.state["base"].pop(rel, None)
        self.state["in"] = {source: item for source, item in self.state["in"].items() if item["room"] != rel}

    def prune(self):
        """빈 폴더를 치운다. 폴더 이름도 이름일 수 있다."""
        for path in sorted((p for p in self.work.rglob("*") if p.is_dir() and not p.is_symlink()), reverse=True):
            if not any(path.iterdir()):
                path.rmdir()

    def bring(self):
        """폴더의 자료를 가린 사본으로 놓는다. 지난 'AI 결과'도 보통 자료처럼 놓는다. (새로 놓은 수, 못 놓은 파일)을 돌려준다."""
        self.collect()
        for left in self.base.glob("tmp*"):  # 강제로 꺼지면 바꾸다 만 원본의 사본이 남는다
            shutil.rmtree(left, ignore_errors=True)
        if any(self.state.get(key, "") != value for key, value in self.by.items()):
            self.state = {**self.state, **self.by, "in": {}, "photos": {}}  # 옛 사진은 옛 명단으로 가린 것이다
        photos = PHOTOS if photo_parts() else set()
        if not photos:
            self.state["photos"] = {}  # 사진 없이 쓰기로 했으면 지난 대화에 남은 사진도 보내지 않는다
        found, skipped = {}, []
        for path in sorted(self.folder.rglob("*")):
            rel = path.relative_to(self.folder)
            if not path.is_file() or path.is_symlink() or any(p.startswith((".", "~$")) for p in rel.parts):
                continue
            if not self.pick(path) or any(map(COPIES.search, rel.parts[:-1])):
                continue
            kind = path.suffix.lower()
            if (
                kind in self.formats
                or kind in OLD
                and ".xlsx" in self.formats
                or kind in photos | {".pdf"}
                and rel.parts[0] != RESULTS
            ):
                found[str(rel)] = digest(path)
            elif rel.parts[0] != RESULTS:
                skipped.append(f"{rel} (사진용으로 깔아야 넣습니다)" if kind in PHOTOS else str(rel))
                if kind in PHOTOS:
                    self.tell(
                        "사진 속 이름까지 가려 맡기려면 이렇게 다시 까세요. 얼굴과 손글씨는 가리지 못합니다",
                        WITH_PHOTOS,
                    )
        # 원본도 사본도 그대로인 것만 남기고 새로 놓는다. 결과로 옮기지 못한 파일은 지우지 않는다.
        self.state["in"] = {
            rel: item
            for rel, item in self.state["in"].items()
            if found.get(rel) == item["source"]
            and (self.work / item["room"]).is_file()
            and digest(self.work / item["room"]) == item["stamp"]
        }
        keep = {item["room"] for item in self.state["in"].values()}
        for path in self.files():
            rel = str(path.relative_to(self.work))
            if rel not in keep and digest(path) == self.state["base"].get(rel):
                self.drop(rel)
        fresh = [Path(rel) for rel in found if rel not in self.state["in"]]
        self.place(fresh, found)
        self.state["unchecked"] = bool(fresh) or self.state.get("unchecked", False)
        self.save()  # 아래에서 끊겨도, 방금 놓은 사본을 다음에 AI의 결과로 보지 않게 한다
        self.note(
            path.read_text(encoding="utf-8-sig")
            for item in self.state["in"].values()
            if (path := self.work / item["room"]).suffix.lower() in TEXT and path.is_file() and is_text(path)
        )
        self.reapply()  # 나중에 읽은 자료에서 안 이름이 먼저 놓은 사본에 남았을 수 있다
        self.save()
        for rel, item in self.state["in"].items():
            if self.placed_photo(item["room"]):
                self.tell("사진은 읽은 글자만 가렸습니다. 얼굴과 손글씨, 읽지 못한 글자는 AI에게 그대로 보입니다", rel)
        return len([rel for rel in fresh if str(rel) in self.state["in"]]), skipped + [
            rel + (" (엑셀이나 한셀에서 xlsx로 저장해 넣어 주세요)" if Path(rel).suffix.lower() in OLD else "")
            for rel in found
            if rel not in self.state["in"]
        ]

    def place(self, fresh, found):
        """원본들을 가려 AI 자리에 놓는다. found는 원본마다 그 지문."""
        with tempfile.TemporaryDirectory(dir=self.base) as room:
            ready, seen = [], {}
            for rel in fresh:
                try:
                    ready.append((rel, self.readable(rel, room, seen)))
                except Fault:
                    pass  # 놓이지 않은 것은 아래에서 알린다
            placed = self.copies(ready, room)
            for rel, (copy, pages) in seen.items():
                if rel in placed:
                    self.draw(rel, copy, pages, placed[rel], room)
            masked = self.folders(placed, marked=False)
            for rel, item in placed.items():
                if item.get("unread"):
                    self.tell(SEALED, str(rel))
                if rel.suffix.lower() == ".xls":
                    self.tell("옛 엑셀이라 칸의 값만 옮겼고, 그림과 차트, 글상자는 빠졌을 수 있습니다", str(rel))
                target = self.work.joinpath(*(masked[part] for part in rel.parent.parts), item["name"])
                target.parent.mkdir(parents=True, exist_ok=True)
                target = vacant(target)
                shutil.move(item["path"], target)
                at, stamp = str(target.relative_to(self.work)), digest(target)
                self.state["in"][str(rel)], self.state["base"][at] = (
                    {"source": found[str(rel)], "room": at, "stamp": stamp},
                    stamp,
                )

    def draw(self, rel, copy, pages, item, room):
        """읽은 글을 가린 것(item)으로, 사진의 이름과 번호 자리에 표시를 적은 그림을 만든다. 만들지 못하면 가린 글을 그대로 놓는다."""
        text = Path(item["path"]).read_text(encoding="utf-8-sig")
        if len(pages) > 1:
            self.tell("여러 쪽을 담은 사진이라 읽은 글만 넣었습니다", str(rel))
            return
        try:
            [made] = engine("scan").show(str(copy), tempfile.mkdtemp(dir=room), pages, [text], HEAVY)["files"]
        except Exception:  # noqa: BLE001 - 무엇이 잘못됐든 원본을 놓지 않는다
            self.tell("표시를 적지 못해 사진 대신 읽은 글만 넣었습니다", str(rel))
            return
        name = Path(item["name"].removesuffix(".md"))
        item |= {"path": made, "name": name.stem + Path(made).suffix}
        self.state.setdefault("photos", {})[digest(Path(made))] = text

    def preview(self, text):
        """가리면 어떻게 되는지만 본다. 이름표에는 적지 않는다."""
        out = self.guard.call("mask", {"scope": self.scope, "texts": {"0": text}, "draft": True})
        self.guard.call("discard", {"scope": self.scope, "draft": out["draft"]})
        return out["texts"]["0"]

    def readable(self, rel, room, seen):
        """가리개에 넘길 파일. 옛 엑셀과 한셀은 xlsx로, PDF와 사진은 글로 옮긴 것을 넘긴다. 사진에서 읽은 글과 자리는 seen에 적는다."""
        path = self.folder / rel
        if path.suffix.lower() in PHOTOS:
            copy = Path(tempfile.mkdtemp(dir=room)) / ("사진" + path.suffix)
            try:
                shutil.copyfile(path, copy)  # 읽은 사진과 그리는 사진이 같아야 한다. 원본은 그사이 바뀔 수 있다
                pages = engine("scan").look(str(copy))
            except Exception as error:  # noqa: BLE001 - 망가진 사진이 어떤 오류를 낼지 모른다
                raise Fault("읽지 못하는 사진입니다.") from error
            seen[rel] = copy, pages
            made = Path(tempfile.mkdtemp(dir=room)) / (path.name + ".md")
            texts = [page["text"] for page in pages]
            made.write_text(
                "\n\n".join(f"## {n}쪽\n\n{text}" for n, text in enumerate(texts, 1)) if len(texts) > 1 else texts[0],
                encoding="utf-8",
                newline="",
            )
            return made
        if path.suffix.lower() != ".pdf":
            return as_xlsx(path, room)
        try:
            text, blank, poor, pages = pdf.read(path, self.preview if "review" in self.features else None)
        except Gone:
            raise
        except Exception as error:  # 암호가 걸렸거나 깨진 것. 읽는 부품이 내는 오류의 꼴이 저마다 다르다
            raise Fault("읽지 못하는 PDF입니다.") from error
        if len(blank) == pages:
            self.tell("글자가 없는(스캔한) PDF라 읽지 못했습니다", str(rel))
            raise Fault("글자가 없는 PDF입니다.")
        for head, numbers in (
            ("PDF에서 그림뿐이거나 글꼴이 깨진 쪽은 읽지 못했습니다", blank),
            ("PDF에서 읽지 못한 글자는 □로 적었습니다", poor),
        ):
            if numbers:
                self.tell(head, f"{rel} ({', '.join(map(str, numbers))}쪽)")
        made = Path(tempfile.mkdtemp(dir=room)) / (path.name + ".md")
        made.write_text(text, encoding="utf-8")
        return made

    def collect(self):
        """AI가 만들거나 고친 파일을 진짜 값으로 되돌려 원래 폴더의 'AI 결과'에 둔다. 원본은 건드리지 않는다."""
        done = []
        try:
            for path in self.files():
                rel, stamp = str(path.relative_to(self.work)), digest(path)
                if path.suffix.lower() in CODE or stamp == self.state["base"].get(rel):
                    continue
                parts = path.relative_to(self.work).parent.parts
                try:
                    if (
                        path.suffix.lower() == ".json"
                        and is_text(path)
                        and rel not in {item["room"] for item in self.state["in"].values()}
                    ):
                        whole_json(path)
                    with tempfile.TemporaryDirectory(dir=self.base) as room:
                        made, name, note = self.back(path, Path(room))
                        target = self.folder.joinpath(
                            RESULTS,
                            *(one_name(self.restore(p)) for p in (parts[1:] if parts[:1] == (RESULTS,) else parts)),
                            one_name(name),
                        )
                        target.parent.mkdir(parents=True, exist_ok=True)
                        last, stamp_there = self.placed.get(rel, (None, None))
                        if last and last.is_file() and digest(last) == stamp_there and last.parent == target.parent:
                            target = last  # 이 창에서 놓은 그대로다
                        else:
                            target = vacant(target)
                        try:
                            shutil.move(made, target)
                        except PermissionError:  # 윈도에서 엑셀이나 한글로 열어 둔 파일은 바꿀 수 없다
                            target = vacant(target)
                            shutil.move(made, target)
                except (Fault, OSError):
                    self.tell(STUCK, self.restore(rel))
                    continue
                self.state["base"][rel], self.placed[rel] = stamp, (target, digest(target))
                done.append(str(target.relative_to(self.folder)) + note)
                self.news.get(STUCK, {}).pop(self.restore(rel), None)
                self.tell("결과를 옮겨 두었습니다", done[-1])
        finally:
            if done:  # 도중에 멈춰도, 옮긴 것을 다음에 또 옮기지 않게 한다
                self.save()
        return done

    def back(self, path, room):
        def note(answer):
            return f" (되돌리지 못한 표시: {', '.join(answer['unknown'])})" if answer["unknown"] else ""

        if "files" in self.features and path.suffix.lower() in self.formats:
            answer = self.guard.call(
                "restore", {"scope": self.scope, "files": [{"id": "0", "path": str(path), "out": str(room)}]}
            )
            return answer["files"][0]["path"], answer["files"][0]["name"], note(answer)
        made, name = room / "made", self.restore(path.name)
        try:
            answer = self.guard.call(
                "restore",
                {
                    "scope": self.scope,
                    "texts": {
                        "text": plain(path.read_text(encoding="utf-8"))
                        if path.suffix.lower() == ".json"
                        else path.read_text(encoding="utf-8")
                    },
                },
            )
            made.write_text(answer["texts"]["text"], encoding="utf-8")
            return made, name, note(answer)
        except UnicodeDecodeError:
            shutil.copyfile(path, made)
            return made, name, " (이 형식은 안쪽의 [학생1] 같은 표시를 되돌리지 못합니다)"

    # ── 문 ──────────────────────────────────────────────────────────────

    def gate(self, body):
        """앱이 AI에 보내려는 요청을 마지막으로 살펴, 훅을 거치지 않은 글도 가린다(/btw, !로 돌린 명령, 실패한 명령의 출력 따위).

        어느 칸에 무엇이 실릴지 앱이 정하므로 모두 보고, 글이 아닌 것(KEPT)만 뺀다.
        앱의 지시문과 도구 설명은 길고 모두 앱이 쓴 것이고, AI가 쓴 글은 가린 것을 보고 쓴 것이라, 아는 이름이 남았는지만 본다.
        지시문에는 앱이 지난 일을 적어 둔 기억도 실리므로, 아직 나온 적 없는 명단의 이름까지 본다.
        AI가 생각한 글은 한 글자만 바뀌어도 거절된다. 뒤늦게 안 이름이 들었으면 그 생각을 통째로 뺀다."""
        self.settled()
        texts = set()  # (글, 이름을 새로 찾아볼 것인지. None은 명단의 이름까지만)

        def walk(value, change, find=True):
            if isinstance(value, str):
                return change(BLOB.sub(UNREAD, value), find)
            if isinstance(value, list):
                return [walk(v, change, find) for v in value]
            if not isinstance(value, dict):
                return value
            kind = str(value.get("type"))
            blind = {"type": "input_text" if kind.startswith("input_") else "text", "text": UNSEEN}
            if value.get("role") == "assistant" and isinstance(value.get("content"), list):
                said = [
                    block if block.get("type") == "thinking" else walk(block, change, False)
                    for block in value["content"]
                    if block.get("type") != "thinking" or change(block["thinking"], False) == block["thinking"]
                ]
                return {**value, "content": said or [{"type": "text", "text": WIPED}]}
            if kind in ("image", "input_image") and (seen := self.photo(picture(value))) is not None:
                return value if change(seen, False) == seen else blind  # 뒤늦게 안 이름이 그 그림에 있을 수 있다
            if kind in ("image", "document") and not (
                isinstance(value.get("source"), dict) and value["source"].get("type") == "text"
            ):
                return blind
            if kind in ("input_image", "input_file", "input_audio"):
                return blind
            # 앱과 AI가 쓴 글에서는 아는 이름만 본다
            if value.get("role") in ("developer", "system") and find:
                find = None
            if value.get("role") == "assistant" or kind.endswith(
                ("reasoning", "_call", "_tools", "tool_search_output")
            ):
                find = False
            return {
                k: v
                if kept(k, v) or k == "data" and kind in ("base64", "redacted_thinking")
                else packed(v, change)
                if k in CALLS and kind.endswith(("_call", "_use"))
                else walk(v, change, find)
                for k, v in value.items()
            }

        def called(value, change, find=False):
            """도구에 넘긴 값과 답의 꼴(스키마). 칸 이름과 숫자로 적힌 학번까지 본다."""
            if isinstance(value, dict):
                return {change(k, find): called(v, change, find) for k, v in value.items()}
            if isinstance(value, list):
                return [called(v, change, find) for v in value]
            if value is None or isinstance(value, bool):
                return value
            made = change(str(value), find)
            return value if made == str(value) else made

        def packed(value, change):
            """Codex는 넘긴 값을 json 글로 싸서 보낸다. 풀어서 봐야 숫자를 표시로 바꿔도 깨지지 않는다."""

            def once(pairs):
                if len(made := dict(pairs)) < len(pairs):  # 같은 칸이 두 번 적히면 앞의 것을 살필 길이 없다
                    raise Fault("같은 칸이 두 번 적혔습니다.")
                return made

            try:
                inner = json.loads(value, object_pairs_hook=once) if isinstance(value, str) else None
            except Fault:
                return json.dumps({"input": WIPED}, ensure_ascii=False)
            except ValueError:
                inner = None
            if not isinstance(inner, (dict, list)):
                return called(value, change)
            made = called(inner, change)
            return value if made == inner else json.dumps(made, ensure_ascii=False)

        def finish(made):
            """가린 요청을 한 번 더 살핀다. 위에서 훑는 법에 빠진 칸이 생겨도 아는 이름이 나가지 않게, 모든 글을 따로 모아 본다."""
            if self.left_in(made, {self.seen[key] for key in texts}):
                raise Fault("가리지 못한 값이 남았습니다.")
            return made

        def both(change):
            return {
                k: v
                if kept(k, v)
                else called(v, change, True)
                if k in ("text", "output_config", "output_format")  # 선생님이 적은 답의 꼴이 들어 있다
                else walk(
                    v,
                    change,
                    None if k in ("system", "instructions") else k not in ("tools", "client_metadata"),
                )
                for k, v in body.items()
            }

        both(lambda text, find: texts.add((text, find)) or text)
        while True:
            if known := self.grown and list(self.seen):
                left = self.guard.call(
                    "check",
                    {"scope": self.scope, "texts": {str(n): plain(self.seen[key]) for n, key in enumerate(known)}},
                )["left"]
                for n in left:
                    del self.seen[known[int(n)]]
            self.grown = False
            fresh = [key for key in texts if key not in self.seen]
            if not fresh:
                return finish(both(lambda text, find: self.seen[text, find]))
            left = set(
                self.guard.call(
                    "check", {"scope": self.scope, "texts": {str(n): plain(text) for n, (text, _) in enumerate(fresh)}}
                )["left"]
            )
            listed = "roster" in {**self.state, **self.by}  # 지난번에 넣은 명단은 state에 있다
            named = {key for n, key in enumerate(fresh) if str(n) in left}
            todo = [
                key
                for key in fresh
                if key in named or (listed if key[1] is None else key[1]) and not self.noted(key[0])
            ]
            made = (
                self.mask(
                    {str(n): plain(text) for n, (text, _) in enumerate(todo)},
                    # 아는 이름이 든 지시문에는 학생 이야기가 적힌 것이라 다른 이름도 찾는다
                    [str(n) for n, key in enumerate(todo) if key[1] is None and key not in named or self.noted(key[0])],
                )
                if todo
                else {}
            )
            self.seen |= {key: key[0] for key in fresh} | {
                key: key[0] if made[str(n)] == plain(key[0]) else made[str(n)] for n, key in enumerate(todo)
            }

    def left_in(self, body, known=frozenset(), every=False):
        """요청에 아는 이름이나 번호가 남았는지. known은 이미 살핀 글이다. 앱이 정한 칸(KEPT)의 값과 도구의 칸 이름은 보지 않는다.

        every는 AI에 묻는 것이 아닌 요청이다. 막아도 일이 멈추지 않으므로 칸의 이름과 숫자까지 모두 본다."""
        found = set()

        def gather(value, keys=True):
            if isinstance(value, str):
                found.add(value)
            elif every and isinstance(value, (int, float)) and not isinstance(value, bool):
                found.add(str(value))
            elif isinstance(value, list):
                for v in value:
                    gather(v, keys)
            elif isinstance(value, dict):
                found.update(
                    k for k in value if every or keys and not re.fullmatch("[a-z_]+", k)
                )  # type 같은 API의 칸 이름은 뺀다
                for k, v in value.items():
                    if (
                        every
                        or not kept(k, v)
                        and not (k == "data" and value.get("type") in ("base64", "redacted_thinking"))
                    ):
                        gather(v, keys and k != "tools")

        gather(body)
        texts = {str(n): plain(text) for n, text in enumerate(sorted(found - known))}
        return bool(texts) and not self.guard.call("check", {"scope": self.scope, "texts": texts})["clean"]

    # ── 훅 ──────────────────────────────────────────────────────────────

    def answer(self, event, left=lambda: False):
        name, turn = event["hook_event_name"], (event.get("session_id"), event.get("prompt"))
        if name == "Wake":  # 친 말을 막은 뒤, 가린 말을 가지러 온다. 막는 훅과 함께 불리므로 그 답이 날 때까지 기다린다
            end = time.time() + 900
            while turn not in self.outbox and time.time() < end and not left():
                time.sleep(0.05)
            return {"text": None if left() else self.outbox.pop(turn, None)}
        if self.card and event.get("tool_use_id") in self.card.cards:  # 우리가 띄운 카드다
            if name == "PostToolUse":
                with self.lock:
                    self.card.settle(event["tool_use_id"], event["tool_response"]["answers"])
            return {}
        if name == "UserPromptSubmit":
            self.outbox.pop(turn, None)  # 같은 말을 앞서 쳤다가 멈춘 것의 답이 남아 있을 수 있다
        with self.lock:
            if name == "UserPromptSubmit" and left():
                return {}  # 기다리는 동안 멈춘 말은 보내지 않는다
            if self.broken and name == "UserPromptSubmit":
                self.outbox[turn] = None
                return {
                    "decision": "block",
                    "reason": "자료를 다 가리지 못해 아무것도 보내지 않습니다. 이 창을 닫고 다시 열어 주세요.",
                }
            self.settled()
            self.send = None
            # 자료를 놓으며 생긴 알림은 첫 말을 보낼 때 보인다
            waiting = dict(self.news) if name == "UserPromptSubmit" and not self.quiet else {}
            news = self.report() if waiting else ""
            try:
                if self.doubt:  # 앞에서 가리개의 답을 받지 못했다. 다시 물어 놓은 자료까지 살핀 뒤에 잇는다
                    self.guard.call("scope/open", {"scope": self.scope})
                    self.hide([])
                    self.reapply()
                    self.doubt = False
                out = getattr(self, "on_" + name)(event) or {}
            except Exception:
                self.doubt = True
                self.news = waiting | self.news
                if name != "PostToolUse":
                    raise  # 앱이 하던 일을 막는다
                out = self.wipe(event)  # 도구는 이미 돌아, 막아도 결과가 AI에 간다. 지운 것으로 바꾼다
            finally:
                if self.direct and name == "UserPromptSubmit":
                    if left():  # 가리는 도중에 멈췄다. 이어 쳐도 앞말을 이미 보낸 것으로 보지 않는다
                        self.send, self.left = None, ""
                    self.outbox[turn] = self.send
        if news and left():  # 멈춘 말의 답은 보이지 않는다. 다음 말에 알린다
            self.news = waiting | self.news
        elif news:
            key = "reason" if "decision" in out else "systemMessage"
            out[key] = "\n\n".join(filter(None, [out.get(key), news]))
        if "own" in out:
            out["hookSpecificOutput"] = {"hookEventName": name, **out.pop("own")}
        return out

    def settled(self):
        if self.broken:
            raise Fault("자료를 다 가리지 못했습니다.")

    def sent(self, event):
        """이 대화에서 AI에 보낸 글을 적어 두는 자리. 이어서 여는 대화도 살필 수 있게 파일에 둔다."""
        return (
            self.base / "보낸 글" / (hashlib.sha256(event.get("session_id", "").encode()).hexdigest()[:16] + ".jsonl")
        )

    def remember(self, event, texts):
        path = self.sent(event)
        path.parent.mkdir(exist_ok=True)
        with path.open("a", encoding="utf-8") as file:
            file.write(json.dumps(texts, ensure_ascii=False) + "\n")

    def leaked(self, event):
        """이 대화에서 이미 보낸 글에, 나중에 알게 된 이름이 있는지."""
        if self.passed is not None:
            return False  # 문이 있으면 지난 글도 다음 요청부터 가려져 나가므로 대화를 멈추지 않아도 된다
        path = self.sent(event)
        texts = (
            {text for line in path.read_text(encoding="utf-8").split("\n") if line for text in json.loads(line)}
            if path.exists()
            else ()
        )
        return bool(
            texts
            and self.guard.call(
                "check", {"scope": self.scope, "texts": {str(n): text for n, text in enumerate(texts)}}
            )["left"]
        )

    def on_UserPromptSubmit(self, event):
        typed = text = event["prompt"].strip()
        if self.card:
            self.card.begin(typed)
        if GIVEN in text and self.mask({"text": text})["text"] == text:
            return  # 가려서 건넨 말이 돌아온 것이다
        rest = self.direct and self.left and text != self.left and text.startswith(self.left)
        if rest:  # 막힌 말이 입력칸에 남아 있던 뒤에 이어 친 것이다
            text = text[len(self.left) :].strip()
        pending, self.pending, self.left = self.pending, None, ""

        def stop(reason):
            self.left = typed
            return {"decision": "block", "reason": reason, "own": {"suppressOriginalPrompt": True}}

        def give(masked):
            self.remember(event, [masked])
            if len(masked) > 9000:  # 훅이 덧붙이는 글은 1만 자에서 잘린다
                note = vacant(self.work / "선생님 말.txt")
                note.write_text(masked, encoding="utf-8")
                self.state["base"][note.name] = digest(note)
                self.save()
                masked = f"말이 길어 '{note.name}' 파일에 적어 두었다. 그 파일을 끝까지 읽고 그대로 한다."
            return masked

        if self.strayed:
            return stop(
                "앞의 대화가 가리개를 거치지 않고 나갔습니다. 더 나가지 않게 보내지 않습니다. 회사나 학교가 정한 Claude Code 연결 설정이 있으면 이 도구를 쓸 수 없습니다."
            )
        if event.get("attachments"):
            return stop(
                "붙여 넣은 그림과 PDF는 가릴 수 없어 보내지 않았습니다. PDF는 맡긴 폴더에 넣고 이 도구로 다시 열어 주세요."
            )

        def closed(masked):
            self.pending = masked
            return stop(
                "새로 가린 이름이 이 대화에서 이미 AI에 나갔습니다. 더 나가지 않게 이 대화는 여기서 멈춥니다. "
                f"입력칸을 비우고(Esc 두 번) 새 대화를 연 뒤(Claude Code는 /clear, Codex는 /new) ㅇ 을 치면 아래 말을 보냅니다.\n\n{masked}"
            )

        if rest and text.startswith("/"):
            return stop("입력칸을 비우고(Esc 두 번) 다시 쳐 주세요.")
        if pending and text.lower() in YES and not rest:
            if self.leaked(event):
                return closed(pending)
            return {
                "own": {
                    "additionalContext": f"{GIVEN} 'ㅇ'은 이 말을 보내라는 확인이다. 이 말에 답한다.\n\n{give(pending)}"
                }
            }
        for word, key in (("가려:", "hide"), ("풀어:", "free")):
            if text.startswith(word):
                words = [w.strip() for w in text[len(word) :].split(",") if w.strip()]
                if key == "hide":
                    self.hide(words)
                    self.reapply()
                    return stop(f"앞으로 가립니다: {', '.join(words)}. 놓은 자료에서도 가렸습니다.")
                if "teach" not in self.features:
                    return stop("이 가리개는 가린 말을 풀 수 없습니다.")
                refused = self.guard.call("teach", {"scope": self.scope, "free": words})["refused"]
                return stop(
                    "이미 가려서 보낸 말은 풀 수 없습니다: " + ", ".join(words[i] for i in refused)
                    if refused
                    else f"앞으로 가리지 않습니다: {', '.join(words)}"
                )
        masked = self.mask({"text": text})["text"]
        if masked != WIPED and self.leaked(event):
            return closed(masked)
        if (
            self.card and self.card.near and masked != WIPED and not rest
        ):  # 문이 가리고, 처음 나온 이름이면 카드로 묻는다
            if masked == text or self.card.needed(self.card.pairs()):
                return
            return {"systemMessage": f"이름을 가려 보냅니다.\n\n{masked}"}
        if masked == text and not rest:
            self.remember(event, [text])
            return
        if masked == WIPED:
            return stop("가린 뒤에도 이름이 남아 보내지 않았습니다. 이름을 다른 말과 띄어 써 보세요.")
        fix = "잘못 가린 말은 '풀어: 말', 빠진 이름은 '가려: 이름'으로 알려 주세요."
        if self.smooth and self.passed:
            return {"systemMessage": f"이름을 가려 보냅니다.\n\n{masked}\n\n{fix}"}
        if self.direct:
            self.send = f"{GIVEN} 오류가 아니다. 이 말에 답한다.\n\n{give(masked)}"
            return stop(
                f"가려서 보냈습니다. 입력칸에 남은 글은 그대로 두고 이어 쳐도 됩니다. 새로 친 말만 보냅니다.\n\n{masked}\n\n{fix}"
            )
        self.pending = masked
        return stop(f"이름을 가렸습니다. 이대로 보내려면 ㅇ 을 치고 Enter를 누르세요.\n\n{masked}\n\n{fix}")

    def on_MessageDisplay(self, event):
        if self.card and event["delta"].strip() in self.card.aside:
            return None  # '[학생1]아가'를 되돌려 보이면 어디까지 가렸는지 알 수 없다
        return {"own": {"displayContent": self.restore(event["delta"])}}

    def inside(self, path):
        path = Path(path)
        path = (path if path.is_absolute() else self.work / path).resolve()
        own = [
            Path(os.environ.get(key, Path.home() / name)).resolve()
            for key, name in (("CLAUDE_CONFIG_DIR", ".claude"), ("CODEX_HOME", ".codex"))
        ]
        mine = [self.work, *own, *(p for p in Path(tempfile.gettempdir()).resolve().glob("claude*"))]
        return any(path.is_relative_to(p) for p in mine)

    def on_PreToolUse(self, event):
        # 도구를 부르라는 답이 왔는데 문을 지난 요청이 없다. 여기서 멈춰 도구의 결과는 나가지 않게 한다
        if self.passed is False:
            self.strayed = True
            self.tell(STRAYED, "이름이 가려지지 않았을 수 있습니다")
            return {"continue": False, "stopReason": STRAYED}
        # 이 PC의 사용자 이름이 가려지면 AI는 작업 폴더의 자리도 가려진 채로 안다. 진짜 자리로 고쳐 준다
        here = re.compile(rf"(?:[A-Za-z]:|~)?[\\/][^\s'\"]*?rooms[\\/]+{re.escape(self.base.name)}[\\/]+work(?![\w.-])")
        given = {
            key: here.sub(lambda m: self.work.as_posix(), value)
            if key in ("file_path", "notebook_path", "path", "command") and isinstance(value, str)
            else value
            for key, value in event["tool_input"].items()
        }
        path = given.get("file_path") or given.get("notebook_path") or given.get("path")
        command = str(given.get("command", ""))
        seeing = event["tool_name"] == "view_image" or event["tool_name"] == "Read" and path
        if (
            seeing
            and (self.work / (path or "")).exists()
            and not self.placed_photo(path)
            and (event["tool_name"] != "Read" or shows_picture(self.work / path))
        ):
            return {
                "own": {
                    "permissionDecision": "deny",
                    "permissionDecisionReason": "이 그림이나 PDF는 가린 것이 아니라 열지 않습니다. 볼 수 있는 그림은 선생님의 사진에 표시를 적어 놓은 것 그대로뿐입니다. 글과 표만 보고 일하세요. 선생님의 PDF는 글로 옮긴 '이름.pdf.md'가 있습니다. 문서 안의 그림은 그대로 두면 됩니다.",
                }
            }
        if (
            path
            and event["tool_name"] in ("Read", "Edit", "Write", "NotebookEdit", "Glob", "Grep")
            and not self.inside(path)
            or any(named(p, command) for p in (self.folder, self.home / "guard", self.state_file))
        ):
            return {
                "own": {
                    "permissionDecision": "deny",
                    "permissionDecisionReason": "작업 폴더 밖의 파일은 가려지지 않아 열지 않습니다. 이 폴더 안의 가린 사본을 쓰세요.",
                }
            }
        if flat(str(given)) != flat(str(event["tool_input"])):
            return {"own": {"updatedInput": given}}

    def placed_photo(self, path):
        path = self.work / (path or "")
        return path.suffix.lower() in PHOTOS and path.is_file() and self.photo(path.read_bytes()) is not None

    def untouched(self, path):
        return path.is_file() and any(
            self.work / item["room"] == path and item["stamp"] == digest(path) for item in self.state["in"].values()
        )

    def walker(self, event):
        """도구 결과의 글마다 바꾸는 일을 한다. 앱에 든 도구는 결과의 꼴이 어긋나면 앱이 바꾼 것을 버리고 원래 것을 쓰므로, 숫자와 type은 그대로 둔다."""
        fixed = not event["tool_name"].startswith("mcp__")

        def walk(value, change, key=lambda k: k):
            if isinstance(value, list):
                return [walk(v, change, key) for v in value]
            if isinstance(value, dict) and value.get("type") == "image":
                return {"type": "text", "text": UNSEEN}
            if isinstance(value, dict):
                return {
                    key(k): v if k in ("type", "mode") and v in FORMS else walk(v, change, key)
                    for k, v in value.items()
                }
            if value is None or isinstance(value, bool) or fixed and isinstance(value, (int, float)):
                return value
            if isinstance(value, str) and is_picture(value):
                return UNSEEN
            made = change(plain(str(value)))  # 숫자로 적힌 학번도 본다
            return value if made == str(value) else made

        return walk

    def wipe(self, event):
        made = self.walker(event)(
            event["tool_response"],
            lambda s: WIPED,
            lambda k: k if re.fullmatch(r"\w+", k, re.A) and not k.isdigit() else WIPED,
        )
        return {"own": {"updatedToolOutput": made}}

    def on_PostToolUse(self, event):
        """AI에게 가는 도구 결과를 가린다. 내가 놓은 그대로인 사본을 읽은 것만 지나친다."""
        path = event["tool_input"].get("file_path") or event["tool_input"].get("notebook_path")
        if event["tool_name"] == "Read" and path and self.placed_photo(path):
            return  # 여기서 바뀌어도 문이 바이트를 다시 견준다
        found, walk = [], self.walker(event)
        walk(event["tool_response"], lambda s: found.append(s) or s, lambda k: found.append(k) or k)
        if event["tool_name"] == "Read" and path and self.untouched(Path(path).resolve()):
            self.note(found)
            return self.remember(event, found)
        texts = {str(n): s for n, s in enumerate(found)}
        known = {n: s for n, s in texts.items() if self.noted(s)}
        made = {**texts, **(self.mask(rest) if (rest := {n: s for n, s in texts.items() if n not in known}) else {})}
        # 자료를 놓은 뒤에 안 이름이 있다
        if left := self.guard.call("check", {"scope": self.scope, "texts": known})["left"] if known else []:
            made |= self.mask({n: texts[n] for n in left}, left)
        masked = [made[n] for n in texts]
        self.note(masked)
        self.remember(event, masked)
        masked = iter(masked)
        made = walk(event["tool_response"], lambda s: next(masked), lambda k: next(masked))
        if made != event["tool_response"]:
            return {"own": {"updatedToolOutput": made}}

    def on_Stop(self, event):
        self.collect()
        self.strayed = self.passed is False
        if self.strayed:
            self.tell(STRAYED, "이름이 가려지지 않았을 수 있습니다")
        if self.quiet:
            return
        news = self.report()
        if news:
            return {"systemMessage": news}
