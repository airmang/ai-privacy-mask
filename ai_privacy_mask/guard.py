"""가리기 규격 0.3. 이름을 찾고 바꾸는 일은 privacy에 맡긴다."""

import argparse
from concurrent.futures import ThreadPoolExecutor
from contextlib import suppress
from dataclasses import dataclass
import hashlib
from importlib.util import find_spec
import json
from pathlib import Path
import shutil
import sys
import tempfile
import threading
import zipfile
from uuid import uuid4

from jsonschema import Draft202012Validator

import called
import privacy
import roster
import schemas  # noqa: F401 - 켜지며 준비를 끝낸다
from edit import EditError

HERE = Path(__file__).resolve().parent
SPEC = HERE / "protocol.json"
if not SPEC.exists():
    SPEC = HERE.parents[1] / "aegis/spec/0.3/protocol.json"
PROTOCOL = json.loads(SPEC.read_text(encoding="utf-8"))
VERSION = PROTOCOL["protocol"]
PARAMS = {
    name: Draft202012Validator({"$defs": PROTOCOL["$defs"], **method["params"]})
    for name, method in PROTOCOL["methods"].items()
}
ERRORS = {e["code"]: e["name"] for e in PROTOCOL["errors"]}


class Fault(Exception):
    def __init__(self, code):
        self.code = code
        super().__init__(ERRORS[code])


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def save(path, data):
    temp = path.with_suffix(".tmp")
    privacy.settle(temp, json.dumps(data, ensure_ascii=False))
    temp.replace(path)


def publish(copies, finish):
    """다 만들고 나서야 바깥에 둔다. 경로를 정한 뒤 생긴 파일도 덮지 않는다."""
    made = []
    try:
        for source, target in copies:
            target.parent.mkdir(parents=True, exist_ok=True)
            with source.open("rb") as src, target.open("xb") as dst:
                made.append(target)
                shutil.copyfileobj(src, dst)
        finish()
    except Exception:
        for file in made:
            file.unlink(missing_ok=True)
        raise


def output(file, name, taken, unique=False):
    target = Path(file["out"]) / (uuid4().hex + privacy.parted(Path(file["path"]).name)[1] if unique else name)
    base, suffix = privacy.parted(target.name)
    n = 1
    while target.exists() or target in taken:
        n += 1
        target = target.with_name(f"{base} ({n}){suffix}")
    taken.add(target)
    return {"id": file["id"], "path": str(target), "name": name if unique else target.name}


def pairs(book):
    return [{key: p[key] for key in ("fake", "real", "kind")} for p in book.pairs]


def shown(pairs):
    """사람에게 보일 짝. 겹친 값에서 남은 글자는 이미 보인 값의 일부라 뺀다."""
    return [p for p in pairs if p["kind"] != "조각"]


def name_left(book, path):
    """사본의 이름에 가릴 것이 남았는지. 사본의 이름을 지을 때와 같은 것(mask_name)으로 보아야 둘이 어긋나 보내기가 막히지 않는다."""
    name = privacy.compose(path.name)
    return privacy.mask_name(book, name) != name


@dataclass
class Draft:
    token: str
    room: Path
    stamps: dict
    copies: list
    fresh: list
    file_ids: list

    def validate(self):
        try:
            if all(digest(path) == stamp for path, stamp in self.stamps.items()):
                return
        except OSError:
            pass
        raise Fault(-32006)


class Guard:
    stuck = False

    def __init__(self, home):
        self.home = Path(home).resolve()
        self.ready = False
        self.opened = set()
        self.drafts = {}
        self.books = {}
        self.titles = {}  # 범위마다 다음 mask에서만 쓰는, 자료 이름에서 이름이 아니라고 한 말

    def accepts(self, path):
        return path.suffix.lower() in privacy.READABLE

    def folder(self, scope):
        return self.home / "scopes" / hashlib.sha256(scope.encode()).hexdigest() if scope else self.home

    def book(self, scope):
        return self.folder(scope) / "book.json"

    def known(self, scope, stamp):
        """다른 범위의 이름표. 찾기만 하고 고치지 않으므로 파일이 그대로면 읽어 둔 것을 다시 쓴다. 일이 쌓이면 수백 개를 물을 때마다 읽게 된다."""
        kept, book = self.books.get(scope, ("", None))
        if kept != stamp:
            book = privacy.Book.other(self.book(scope))
            if digest(self.book(scope)) == stamp:  # 그새 바뀌었으면 담아 두지 않는다. 이 요청은 끝에서 거절된다
                self.books[scope] = stamp, book
        return book

    def settings(self, scope=None):
        path = self.folder(scope) / "teach.json"
        made = json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}
        if "hide" in made:  # 0.1.13까지는 받은 대로 적어 두었다
            made["hide"] = [privacy.compose(word) for word in made["hide"]]
        return made

    def discard(self, scope):
        if draft := self.drafts.pop(scope, None):
            shutil.rmtree(draft.room, ignore_errors=True)

    def call(self, method, p):
        try:
            if method != "initialize" and not self.ready:
                raise Fault(-32001)
            if method == "aegis/free":
                return self.free(p["scope"], p["marks"])
            if method == "aegis/doubts":
                return self.doubts(p["scope"], p["files"], p["texts"])
            if method not in PARAMS:
                raise Fault(-32601)
            if method == "initialize" and isinstance(p, dict) and "protocol" in p and p["protocol"] != VERSION:
                raise Fault(-32002)
            if not PARAMS[method].is_valid(p):
                raise Fault(-32602)
            if method == "mask" and p.get("hints", {}).keys() - p.get("texts", {}).keys():
                raise Fault(-32602)
            return self.dispatch(method, p)
        except OSError as error:
            raise Fault(-32009) from error
        except (EditError, UnicodeError, zipfile.BadZipFile) as error:
            raise Fault(-32005) from error

    def dispatch(self, method, p):
        if method == "initialize":
            self.ready = True
            return {
                "protocol": VERSION,
                "guard": {"name": "aegis", "version": VERSION},
                "features": list(PROTOCOL["features"]),
                "literal_kind": "표기",
                "profile": "ko-school",
                "kinds": privacy.KINDS,
                "formats": sorted(privacy.READABLE),
            }
        self.home.mkdir(parents=True, exist_ok=True)
        with suppress(
            OSError
        ):  # 이름표에 진짜 이름이 있어 이 PC의 다른 사용자가 읽지 못하게 한다. 윈도는 사용자 폴더가 막는다
            self.home.chmod(0o700)
        scope = p.get("scope")
        folder = self.folder(scope)
        if method == "scope/open":
            created = not self.book(scope).exists()
            folder.mkdir(parents=True, exist_ok=True)
            if created:
                privacy.Book(self.book(scope)).save()
            self.opened.add(scope)
            return {"scope": scope, "created": created}
        if method == "scope/delete" and scope in self.opened and folder.is_dir():
            self.discard(scope)
            self.opened.discard(scope)
            self.books.pop(scope, None)
            privacy.patient(lambda: shutil.rmtree(folder))
            return {"deleted": True}
        if scope and scope not in self.opened or any(s not in self.opened for s in p.get("known", [])):
            raise Fault(-32003)
        if method == "scope/close":
            self.discard(scope)
            self.opened.remove(scope)
            self.books.pop(scope, None)
            return {}
        if method in ("mask", "teach"):
            p = {**p, **{key: [privacy.compose(word) for word in p[key]] for key in ("hide", "free") if key in p}}
        if method == "teach":
            return self.teach(scope, p)
        if method == "scan":
            with tempfile.TemporaryDirectory(dir=self.home) as room:
                path = self.roster(None, Path(room))
                bad = privacy.check(p["texts"], p.get("before", []), path)["bad"]
                return {"clean": not bad, "bad": bad}
        if "draft" in p and method != "mask":
            token = p["draft"]
            if method == "commit" and token in (receipts := self.receipts(scope)):
                return receipts[token]
            draft = self.drafts.get(scope)
            if not draft or token != draft.token:
                raise Fault(-32006)
            if method == "discard":
                self.discard(scope)
                return {}
            draft.validate()
            if method == "commit":
                result = self.commit(scope, draft)
                self.discard(scope)
                return result
            result = {"pairs": shown(draft.fresh)}
            if p.get("preview"):
                result["previews"] = {
                    key: privacy._shown(*privacy.extract(source))
                    for key, (source, _) in zip(draft.file_ids, draft.copies)
                }
            return result
        if method == "review":
            book = privacy.Book(self.book(scope))  # 이름인지 애매한 것부터 보인다
            book.pairs.sort(key=lambda p: not p.get("unsure"))
            return {"pairs": shown(pairs(book))}

        ids = set(p.get("texts", {}))
        for file in p.get("files", []):
            path = Path(file["path"])
            if file["id"] in ids or not path.is_absolute() or "out" in file and not Path(file["out"]).is_absolute():
                raise Fault(-32602)
            ids.add(file["id"])
            name = file.get("name", path.name)
            if not name or "/" in name or "\\" in name or Path(name).name != name:
                raise Fault(-32602)
            if not self.accepts(path) or privacy.parted(name)[1].lower() != privacy.parted(path.name)[1].lower():
                raise Fault(-32004)
            if not path.is_file():
                raise Fault(-32009)
        given = p.get("texts", {})
        if given:
            p = {**p, "texts": {key: privacy.compose(text) for key, text in given.items()}}
        if method == "check":
            return self.check(scope, p)
        if method == "mask":
            out = self.mask(scope, p)
        else:
            out = self.restore(scope, p)
        # 바뀐 것이 없는 글은 받은 그대로 돌려준다. 풀어 적힌 한글이 든 주소를 모아 적으면 다른 주소가 된다
        out["texts"] = {key: given[key] if text == p["texts"][key] else text for key, text in out["texts"].items()}
        return out

    def roster(self, scope, room):
        """아테나가 정리한 명단과 교사가 직접 준 명단을 같은 꼴로 읽는다."""
        people, words = [], []
        for name in [None, scope] if scope else [None]:
            path = self.settings(name).get("roster")
            if not path:
                continue
            if not Path(path).is_file():
                raise Fault(-32009)
            if Path(path).suffix.lower() == ".json":
                rows, extra = roster.load(path)
                words.extend(extra)
            else:
                rows = roster.read(path)["people"]
            people.extend(rows)
        if not people and not words:
            return ""
        path = room / "roster.json"
        save(path, {"lists": [{"people": people}], "words": words})
        return str(path)

    def teach(self, scope, p):
        if not scope and "free" in p:
            raise Fault(-32602)
        settings = self.settings(scope)
        if "roster" in p:
            path = p["roster"]
            if path:
                if not Path(path).is_absolute():
                    raise Fault(-32602)
                if not Path(path).is_file():
                    raise Fault(-32009)
                # 모든 범위의 명단이면 닫힌 범위에도 적용한다. 한 범위의 명단은 다른 범위에서 푼 말을 건드리지 않는다.
                # CSV 등 원본 명단은 sweep이 읽는 꼴로만 잠시 변환한다.
                books = [self.book(scope)] if scope else list((self.home / "scopes").glob("*/book.json"))
                if Path(path).suffix.lower() == ".json":
                    roster.sweep(books, path)
                else:
                    with tempfile.TemporaryDirectory(dir=self.home) as room:
                        normalized = Path(room) / "roster.json"
                        save(normalized, {"lists": [roster.read(path)]})
                        roster.sweep(books, str(normalized))
            settings["roster"] = path
        settings["hide"] = list(dict.fromkeys(settings.get("hide", []) + p.get("hide", [])))
        save(self.folder(scope) / "teach.json", settings)
        for name in list(self.drafts):
            self.discard(name)
        refused = []
        if scope:
            # 명단에 있는 이름도 교사가 풀면 이 범위에서는 풀린다. 명단을 다시 넣으면 다시 가린다.
            book = privacy.Book(self.book(scope))
            refused = privacy.choices(
                book, self.settings().get("hide", []) + settings["hide"], p.get("free", []), [], ()
            )
            book.save()
        return {"refused": [i for i, word in enumerate(p.get("free", [])) if word.strip() in refused]}

    def free(self, scope, marks):
        """아직 AI에 보내지 않은 표시를 푼다. 규격의 free는 표시를 준 말을 풀지 않아 따로 둔다. 짝은 남겨 같은 표시를 다른 말에 주지 않는다."""
        if scope not in self.opened:
            raise Fault(-32003)
        self.discard(scope)
        book = privacy.Book(self.book(scope))
        words = {p["real"] for p in book.pairs if p["fake"] in marks}
        path = self.folder(scope) / "teach.json"
        settings = self.settings(scope)
        if set(settings.get("hide", [])) & words:  # 카드에 잘못 적어 가린 말
            save(path, {**settings, "hide": [w for w in settings["hide"] if w not in words]})
        book.keep = list(dict.fromkeys([*book.keep, *sorted(words)]))
        book.save()
        return {}

    def doubts(self, scope, files, texts):
        """보낼 사본에 가리지 않고 남은, 이름일 수 있는 말(이름 같은 것부터)과 사본에 든 표시. 규격의 mask는 가린 것만 알려 따로 둔다.
        files는 [{"id", "path", "name"}], texts는 {번호: 글}(첫 줄이 이름인, 사진에서 읽은 글)."""
        if scope not in self.opened:
            raise Fault(-32003)
        book, words, marks = privacy.Book(self.book(scope)), {}, set()
        flat = lambda name: privacy.parted(name)[0].replace("\\", " ").replace("/", " ")  # 폴더 이름도 나간다
        made = [(f["id"], flat(f["name"]), *privacy.extract(Path(f["path"]))) for f in files]
        for key, text in texts.items():
            title, *lines = text.split("\n")
            made.append((key, title, lines, []))
        for key, name, lines, grids in made:
            found, shown = privacy.doubts(book, name, lines, grids)
            marks |= shown
            for item in found:
                if item["chance"] > words.get(item["word"], {"chance": -1})["chance"]:
                    words[item["word"]] = {"id": key, **item}
        return {"words": sorted(words.values(), key=lambda w: -w["chance"]), "marks": sorted(marks)}

    def receipts(self, scope):
        return json.loads(self.book(scope).read_text(encoding="utf-8")).get("commits", {})

    def commit(self, scope, draft):
        draft.validate()
        result = {"added": [p["fake"] for p in draft.fresh]}
        staged = draft.room / "book.json"
        data = json.loads(staged.read_text(encoding="utf-8"))
        commits = self.receipts(scope)
        if draft.token:
            commits[draft.token] = result
        save(staged, {**data, "commits": commits})
        publish(draft.copies, lambda: privacy.patient(lambda: staged.replace(self.book(scope))))
        return result

    def stage(self, file, n, room):
        return {
            **file,
            "name": privacy.compose(file.get("name", Path(file["path"]).name)),
            "folder": str(room / str(n)),
        }

    def masked(self, scope, out):
        """호스트별 부가 정보가 있으면 따로 보관한다."""

    def reapply(self, book_path, files, hide, path):
        """사본에 이미 있는 표기는 지키고, 새로 가르친 말만 기존 짝에 보탠다."""
        book = privacy.Book(book_path)
        contents = [privacy.extract(Path(file["path"])) for file in files]
        for file, (lines, tables) in zip(files, contents):  # 사본에 원래 적혀 있던 표기는 새 값에 주지 않는다
            book.note("\n".join([file["name"], *lines, *(str(v) for table in tables for row in table for v in row)]))
        privacy.choices(book, hide, [], [], ())
        for word in hide:
            book.add(word, "이름", explicit=True)
        if path:
            for file, (lines, tables) in zip(files, contents):
                said = [privacy.parted(file["name"])[0].replace("_", " "), *lines]
                whole = "\n".join([*said, *(str(v) for table in tables for row in table for v in row)])
                # csv의 글은 표로 한 번만 읽힌다
                csv = Path(file["path"]).suffix.lower() in privacy.CELLS
                names = privacy.lined(said[:1] if csv and tables else said, tables)
                roster.apply(book, names, path, whole, tables)
                called.find(book, names, listed=roster.names(path), new=False)
        names = [privacy.mask_name(book, file["name"]) for file in files]
        book.place_files(names)  # 다른 자료에 적힌 이름도 같게 바꾼다
        names = [privacy.mask_name(book, name) for name in names]  # _send처럼 밑줄만 다른 두 이름의 답을 맞춘다
        book.place_files(names)
        book.save()
        made, copies = [], []
        for file, name in zip(files, names):
            target = Path(file["folder"]) / name
            target.parent.mkdir()
            shutil.copyfile(file["path"], target)
            copies.append(str(target))
            made.append({"name": name})
        privacy.again(str(book_path), copies)
        return {"texts": {}, "files": made, "refused": [], "sensitive": False, "local": ""}

    def mask(self, scope, p):
        files = p.get("files", [])
        known = p.get("known", [])
        paths = [self.book(name) for name in [scope, *known]]
        paths.extend(Path(f["path"]) for f in files)
        paths.extend(Path(path) for name in (None, scope) if (path := self.settings(name).get("roster")))
        stamps = {path: digest(path) for path in paths}
        room = Path(tempfile.mkdtemp(dir=self.home, prefix="draft-"))
        keep = False
        try:
            book = room / "book.json"
            shutil.copyfile(self.book(scope), book)
            staged = [self.stage(f, n, room) for n, f in enumerate(files)]
            hide = [w for name in (None, scope) for w in self.settings(name).get("hide", [])]
            before = len(privacy.Book(book).pairs)
            path = self.roster(scope, room)
            if p.get("reapply"):
                out = self.reapply(book, staged, hide + p.get("hide", []), path)
            else:
                out = privacy._send(
                    str(book),
                    True,
                    p.get("texts", {}),
                    staged,
                    [],
                    [],
                    hide + p.get("hide", []),
                    [self.known(s, stamps[self.book(s)]) for s in known],
                    p.get("free", []),
                    ask_local=not p.get("draft"),
                    roster=path,
                    marked=p.get("marked", False),
                    hints=p.get("hints"),
                    titles=self.titles.pop(scope, []),
                )
            self.masked(scope, out)
            checked = privacy.Book(book)
            fresh = pairs(checked)[before:]
            taken, outputs, copies = set(), [], []
            for file, made in zip(staged, out["files"]):
                item = output(file, made["name"], taken)
                # 사본 내용은 _send와 again에서 검사했다. 중복을 피하며 바뀐 최종 이름도 검사한다.
                if name_left(checked, Path(item["path"])):
                    raise Fault(-32005)
                source = Path(file["folder"]) / made["name"]
                if unread := privacy.unread(source):
                    item["unread"] = unread
                outputs.append(item)
                copies.append((source, Path(item["path"])))
            draft = Draft(uuid4().hex if p.get("draft") else "", room, stamps, copies, fresh, [f["id"] for f in files])
            result = {
                "texts": out["texts"],
                "files": outputs,
                "sensitive": out["sensitive"],
                "added": [pair["fake"] for pair in fresh],
                "refused": [i for i, word in enumerate(p.get("free", [])) if word.strip() in out["refused"]],
            }
            if draft.token:
                self.discard(scope)
                self.drafts[scope] = draft
                keep = True
                result["draft"] = draft.token
            else:
                self.commit(scope, draft)
            return result
        finally:
            if not keep:
                shutil.rmtree(room, ignore_errors=True)

    def check(self, scope, p):
        books = [privacy.Book(self.book(scope)), *(privacy.Book.other(self.book(name)) for name in p.get("known", []))]
        texts = {key: privacy.compose(text) for key, text in p.get("texts", {}).items()}
        left = [key for key, text in texts.items() if any(b.mask(text) != text for b in books)]
        for file in p.get("files", []):
            path = Path(file["path"])
            lines, grids = privacy.extract(path)
            if any(name_left(b, path) or privacy.remains(b, path, lines, grids) for b in books):
                left.append(file["id"])
        return {"clean": not left, "left": left}

    def restore(self, scope, p):
        book = privacy.Book(self.book(scope))
        files, outputs, copies, taken = [], [], [], set()
        texts = p.get("texts", {})
        words = list(texts.values())
        with tempfile.TemporaryDirectory(dir=self.home) as room:
            for n, file in enumerate(p.get("files", [])):
                src = Path(file["path"])
                name = file.get("name", src.name)
                lines = privacy.extract(src)[0]
                words.extend([name, *lines])
                # 실명으로 되돌린 이름에 경로 구분자가 들어 있어도 파일 경로로 쓰지 않는다.
                item = output(file, book.unmask(name), taken, unique=True)
                target = Path(room) / (str(n) + src.suffix)
                files.append({"path": str(src), "target": str(target)})
                outputs.append(item)
                copies.append((target, Path(item["path"])))
            result = privacy.receive(str(self.book(scope)), texts, files)
            # RPP는 원문에서 예약한 표기도 이 범위에서 발급하지 않았다면 모두 알린다.
            unknown = {
                m[0]
                for word in words
                for m in privacy.SHOWN.finditer(word)
                if m[0] not in book._fake and m[0][1:-1].rstrip("0123456789").isalpha()
            } | set(book.unknown("\n".join(words)))
            if self.stuck:
                unknown |= set(result["unknown"])
            publish(copies, lambda: None)
            return {"texts": result["texts"], "files": outputs, "unknown": sorted(unknown)}


def main():
    parser = argparse.ArgumentParser(
        description="표준 입출력으로 RPP 메시지(한 줄에 JSON 하나)를 주고받으며 이름과 번호를 가리고 되돌립니다."
    )
    parser.add_argument("--home", required=True, type=Path, help="이름표를 두는 폴더. 진짜 이름이 들어 있습니다")
    if find_spec("athena_guard"):  # 아테나 앱에 든 가리개만 받는다
        parser.add_argument("--athena-root", type=Path, help=argparse.SUPPRESS)
    parser.set_defaults(athena_root=None)
    args = parser.parse_args()
    if args.athena_root:
        sys.modules["guard"] = sys.modules[__name__]
        from athena_guard import Athena

        guard = Athena(args.home, args.athena_root)
    else:
        guard = Guard(args.home)
    reply, sys.stdout = sys.stdout, sys.stderr
    reply.reconfigure(encoding="utf-8")
    busy, lock = set(), threading.Condition()
    pending = 0  # 스레드 풀의 대기열에 있는 요청도 센다
    alone = {"initialize", "teach", "athena/export"}  # 모든 일의 이름표를 건드리거나 읽는다

    def respond(req, scope=None, error=None, *, counted=True):
        nonlocal pending
        rid = req.get("id")
        message = {"jsonrpc": "2.0", "id": rid}
        try:
            if error:
                raise Fault(error)
            message["result"] = guard.call(req["method"], req.get("params", {}))
        except Exception as exc:
            code = exc.code if isinstance(exc, Fault) else -32008
            message["error"] = {"code": code, "message": ERRORS[code], "data": {"id": rid}}
            if code == -32002:
                message["error"]["data"]["supported"] = [VERSION]
        with lock:
            busy.discard(scope)
            if not error and counted:
                pending -= 1
                if not pending:
                    lock.notify()
            if "id" in req or error in (-32700, -32600):
                print(json.dumps(message, ensure_ascii=False), file=reply, flush=True)

    # 긴 자료를 가리는 동안에도 다른 범위의 짧은 요청에 답한다. 같은 범위에 겹친 요청은 busy로 답하고, 명단 변경은 다른
    # 일이 없을 때 한다.
    with ThreadPoolExecutor(max_workers=4) as worker, ThreadPoolExecutor(max_workers=1) as underline:
        for line in sys.stdin.buffer:
            twice = []

            def unique(items):
                made = dict(items)
                if len(made) != len(items):
                    twice.append(True)
                return made

            try:
                req = json.loads(line.decode("utf-8"), object_pairs_hook=unique)
            except ValueError:
                respond({}, error=-32700)
                continue
            if (
                not isinstance(req, dict)
                or req.get("jsonrpc") != "2.0"
                or not isinstance(req.get("method"), str)
                or type(req.get("id")) not in (str, int, float, type(None))
            ):
                respond({}, error=-32600)
                continue
            # 같은 id를 두 번 적으면 앞의 글이 조용히 사라진다. 초기화 등 앞선 검사를 거쳐 -32602로 답하게 한다
            if twice:
                old = req.get("params")
                req["params"] = {
                    "twice": True,
                    **({"protocol": old["protocol"]} if isinstance(old, dict) and "protocol" in old else {}),
                }
            # 밑줄은 사본만 읽으므로 범위와 일꾼을 차지하거나 명단 변경을 기다리게 하지 않는다.
            if req["method"] == "athena/underline":
                if guard.ready:
                    underline.submit(respond, req, counted=False)
                else:
                    respond(req, error=-32001)
                continue
            params = req.get("params")
            scope = params.get("scope") if isinstance(params, dict) else None
            single = req["method"] in alone
            with lock:
                # 접수 순서대로 앞선 요청을 모두 끝내고, 이 요청에 답할 때까지 뒤의 요청을 받지 않는다.
                if single:
                    lock.wait_for(lambda: not pending)
                taken = isinstance(scope, str) and scope in busy
                if not taken:
                    pending += 1
                    if isinstance(scope, str):
                        busy.add(scope)
            if taken:
                respond(req, error=-32007)
            elif single:
                respond(req, scope if isinstance(scope, str) else None)
            else:
                worker.submit(respond, req, scope if isinstance(scope, str) else None)
    for scope in list(guard.drafts):
        guard.discard(scope)


if __name__ == "__main__":
    main()
