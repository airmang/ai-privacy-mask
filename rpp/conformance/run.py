"""RPP 0.3 적합성 시험. python run.py [--no-extensions] -- <가리개 명령...>

빈 시험 전용 저장소를 지정한다. 같은 명령을 두 번 띄운다.
표준 라이브러리로 동작하며 python-hwpx가 있으면 한글 문서도 시험한다.
"""
import argparse
from contextlib import contextmanager
import json
from pathlib import Path
from queue import Empty, Queue
import re
import subprocess
import sys
import tempfile
from threading import Thread
from uuid import uuid4

from rpp import METHODS, SPEC, params_ok, valid

INIT = {"protocol": SPEC["protocol"], "host": {"name": "conformance", "version": "1"}}
ERRORS = {e["code"]: e["name"] for e in SPEC["errors"]}
NAME, PHONE, NEXT, OTHER, TAUGHT, DRAFT = "김가온", "010-0000-0027", "Zoravi", "Vuneli", "Miruva", "Nuravo"
WORDS = (NAME, PHONE, NEXT, OTHER, TAUGHT, DRAFT)
TEXTS = {"a": NAME, "b": NAME, "c": PHONE}
FAKE = re.compile(r"\[([^0-9]+)([1-9][0-9]{0,5})\]")


class Mismatch(ValueError):
    pass


def require(ok, why):
    if not ok:
        raise Mismatch(why)


def safe(data, paths=()):
    # RPP.md 가리개가 지킬 것. JSON 이스케이프 전의 경로도 검사한다.
    text = json.dumps(data, ensure_ascii=False)
    require(not any(word in text for word in WORDS), "호스트 답이나 오류에 실제 값이 있음")
    for path in paths:
        require(json.dumps(path, ensure_ascii=False)[1:-1] not in text, "입력 경로 노출")


def token(fake, guard):
    # placeholder.pattern의 \p{L}은 str.isalpha로 검사한다.
    match = FAKE.fullmatch(fake)
    require(match and match[1].isalpha() and match[1] in guard["kinds"], "표기 꼴 또는 종류 불일치")
    return match[1], int(match[2])


class Client:
    def __init__(self, child):
        self.child = child
        self.number = 0
        self.lines = Queue()
        Thread(target=self.read, daemon=True).start()

    def read(self):
        for line in self.child.stdout:
            self.lines.put(line)
        self.lines.put(None)

    def call(self, method, params, error=None, *, allow_error=None, allow_params=False):
        spec = METHODS[method]
        if error != -32602 and not allow_params:
            require(params_ok(method, params), f"{method} params 스키마 불일치")
        self.number += 1
        header = {"jsonrpc": "2.0", "id": self.number}
        request = {**header, "method": method, "params": params}
        self.child.stdin.write((json.dumps(request, ensure_ascii=False) + "\n").encode())
        self.child.stdin.flush()
        try:
            line = self.lines.get(timeout=90)
        except Empty:
            self.child.kill()
            raise Mismatch("응답 시간 초과") from None
        require(line, "응답 없이 종료")
        reply = json.loads(line.decode("utf-8"))
        require(isinstance(reply, dict), "JSON-RPC 객체가 아님")
        part = "error" if "error" in reply else "result"
        if part == "error" or spec["side"] == "host":
            safe(reply, [f["path"] for f in params.get("files", [])])
        require(set(reply) == {*header, part} and all(reply[k] == v for k, v in header.items())
                and type(reply["id"]) is not bool, "JSON-RPC 응답 불일치")
        if part == "error":
            # RPP.md 오류. 판은 다른 인자보다 먼저 보고, 받을 수 있는 판도 알린다.
            if error is None:
                error = allow_error
            fault = reply[part]
            require(error is not None and fault.get("code") == error and fault.get("message") == ERRORS[error],
                    f"{method} 오류 코드 또는 이름 불일치 (기대 {error})")
            data = fault.get("data", {})
            if error == -32002:
                supported = data.get("supported")
                require(isinstance(supported, list) and SPEC["protocol"] in supported,
                        "data.supported에 0.3 누락")
                data = {k: v for k, v in data.items() if k != "supported"}
            require(set(fault) <= {"message", "code", "data"} and
                    data == {"id": self.number}, "오류에 허용하지 않은 정보가 있음")
            return
        require(error is None, f"{method}에서 {error} 오류가 나지 않음")
        result = reply[part]
        require(valid(spec["result"], result), f"{method} result 스키마 불일치")
        # mask.result·restore.result 주석. 빈 목록도 요청했으면 답이 있어야 한다.
        if method in ("mask", "restore"):
            require(result["texts"].keys() == params.get("texts", {}).keys(), "글 id 불일치")
            if "files" in params:
                require("files" in result and sorted(f["id"] for f in result["files"]) ==
                        sorted(f["id"] for f in params["files"]), "files 누락 또는 id 불일치")
            require("free" not in params or "refused" in result, "refused 누락")
            require(not params.get("draft") or "draft" in result, "draft 누락")
        if method == "initialize":
            self.guard = result
        for key in ("added", "left", "unknown"):
            require(len(set(result.get(key, []))) == len(result.get(key, [])), key + "에 같은 것이 두 번 있음")
        for fake in result.get("added", []):
            token(fake, self.guard)
        # fileOut.path. 호스트가 이름만 check하고도 사본을 찾을 수 있어야 한다.
        folders = {f["id"]: Path(f["out"]) for f in params.get("files", []) if "out" in f}
        for file in result.get("files", []):
            path = Path(file["path"])
            require(path.parent == folders[file["id"]] and (method != "mask" or path.name == file["name"]),
                    "사본 경로와 name 불일치")
        return result


@contextmanager
def session(command):
    # RPP.md 가리개가 지킬 것. EOF 뒤 끝나야 하며 표준 출력에는 답만 쓴다.
    with subprocess.Popen(command, stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL) as child:
        client = Client(child)
        try:
            yield client.call
        finally:
            child.stdin.close()
            try:
                child.wait(timeout=5)
            except subprocess.TimeoutExpired:
                child.kill()
                child.wait()
        require(child.returncode == 0 and client.lines.get(timeout=5) is None, "가리개 종료 오류 또는 여분의 출력")


def unsupported(call, scope, other, room, features):
    # 선택 기능 표와 -32010. 기능에 따라 메서드와 인자 각각을 거절해야 한다.
    src = room / "probe.txt"
    src.write_text(NAME, encoding="utf-8")
    file = {"id": "f", "path": str(src), "out": str(room)}
    args = {"draft": True, "free": [NAME], "hints": {"a": "typed"}, "known": [other["scope"]],
            "files": [file], "reapply": True}
    for method, spec in METHODS.items():
        if spec.get("feature"):
            if spec["feature"] not in features:
                params = {"texts": [NAME]} if method == "scan" else dict(scope)
                if "draft" in spec["params"]["required"]:
                    params["draft"] = "missing"
                call(method, params, -32010)
            continue
        for key, field in spec["params"]["properties"].items():
            if "feature" not in field or field["feature"] in features:
                continue
            params = {**scope, "texts": TEXTS, key: args[key]}
            if key == "reapply":
                params = {**scope, "files": [file], "reapply": True}
            if key == "files" and method == "check":
                params[key] = [{"id": "f", "path": str(src)}]
            call(method, params, -32010)


def issue(call, scope, guard, **options):
    # 핵심 mask, 표기 표. hide로 넣은 값은 탐지 능력과 무관하게 가린다.
    result = call("mask", {**scope, "texts": TEXTS, "hide": [NAME, PHONE], **options})
    masked = result["texts"]
    require(masked["a"] == masked["b"] != masked["c"], "같은 값 또는 번호 재사용")
    for fake in masked.values():
        require(token(fake, guard)[0] != guard["literal_kind"], "실제 값에 literal_kind 사용")
    require(set(masked.values()) <= set(result["added"]), "새 표기 누락")
    return result


def restored(call, scope, texts, expected, unknown=()):
    # 핵심 restore. 미발급 표기는 그대로 남고 unknown에 든다.
    back = call("restore", {**scope, "texts": texts})
    require(back["texts"] == expected, "복원 또는 미발급 표기 불일치")
    require(set(back["unknown"]) == set(unknown), "미발급 표기의 unknown 불일치")


def originals(call, scope, guard, result):
    # 원문과 이미 가린 글, rules의 literal_kind 복원 순서.
    fake = result["texts"]["a"]
    raw = call("mask", {**scope, "texts": {"x": fake}})["texts"]
    require(token(raw["x"], guard)[0] == guard["literal_kind"], "원래 적힌 표기 충돌")
    restored(call, scope, raw, {"x": fake})
    marked = {"z": fake + "이가"}
    require(call("mask", {**scope, "texts": marked, "marked": True})["texts"] == marked, "marked 표기가 달라짐")


def numbers(call, scope, guard, result):
    # 표기 표·원문 표. 차례는 권고이므로 다음 번호를 정하지 않고 금지한 표기만 본다.
    kind, n = token(result["texts"]["a"], guard)
    candidates = (f"[{kind}{(n + i) % 999999 + 1}]" for i in range(999999))
    unused = next(fake for fake in candidates if fake not in result["added"])
    restored(call, scope, {"u": unused}, {"u": unused}, [unused])
    raw = {"u": unused}
    require(call("mask", {**scope, "texts": raw})["texts"] == raw, "미발급 원문 표기가 달라짐")
    fresh = call("mask", {**scope, "texts": {"d": NEXT}, "hide": [NEXT]})
    new = fresh["texts"]["d"]
    token(new, guard)
    require(new in fresh["added"] and new not in result["added"] and unused not in fresh["added"], "번호 다시 쓰기")
    restored(call, scope, {**result["texts"], "u": unused, "d": new}, {**TEXTS, "u": unused, "d": NEXT}, [unused])


def words(call, scope, kind):
    # 핵심의 자세한 약속. 겹친 말도 가리고 되돌리며, 글에 없는 hide도 확정한다.
    text = {"o": "Quorvexalind"}
    out = call("mask", {**scope, "texts": text, "hide": ["Quorvexa", "vexalind"]})["texts"]
    require(call("check", {**scope, "texts": out})["clean"] and "Quorvexa" not in out["o"] and "vexalind" not in out["o"],
            "겹친 말이 남음")
    restored(call, scope, out, text)
    # 다른 글자에 붙은 말도, 내준 적 없는 표기 속의 값도 hide면 나가지 않는다.
    text = {"o": "Quorvexareport 가Quorvexa나"}
    out = call("mask", {**scope, "texts": text})["texts"]
    require("Quorvexa" not in out["o"], "붙은 말이 남음")
    restored(call, scope, out, text)
    fake = "[" + kind + "82715]"
    out = call("mask", {**scope, "texts": {"o": fake}, "hide": ["82715"]}, allow_error=-32008)
    if out:
        require("82715" not in out["texts"]["o"], "표기 속의 값이 남음")
        restored(call, scope, out["texts"], {"o": fake})
    out = call("mask", {**scope, "texts": {"n": "-"}, "hide": ["Tarquelo"]})
    require(out["texts"] == {"n": "-"} and out["added"], "글에 없는 hide의 확정 누락")
    require(call("check", {**scope, "texts": {"n": "Tarquelo"}})["left"] == ["n"], "글에 없는 hide를 잊음")
    # 내준 표기의 속은 보지 않는다. 종류 이름이 가릴 말이어도 표기를 깨지 않는다.
    fake = out["added"][0]
    call("mask", {**scope, "texts": {"n": "-"}, "hide": [FAKE.fullmatch(fake)[1]]})
    require(call("check", {**scope, "texts": {"n": fake}})["clean"], "표기 속을 남은 값으로 봄")
    restored(call, scope, {"n": fake}, {"n": "Tarquelo"})


def separate(call, scope, other, issued, test):
    # 가리개가 지킬 것. 범위끼리 번호는 같아도 된다. 상대 표기를 원문으로 예약한다.
    masked = {str(i): fake for i, fake in enumerate(issued)}
    test("다른 범위의 미발급 표기", lambda: restored(call, other, masked, masked, masked.values()))
    require(call("mask", {**other, "texts": masked})["texts"] == masked, "다른 범위의 표기를 내준 것으로 봄")
    out = call("mask", {**other, "texts": {"v": OTHER}, "hide": [OTHER]})["texts"]
    test("원문으로 예약한 미발급 표기", lambda: restored(call, other, {**masked, **out},
                                             {**masked, "v": OTHER}, masked.values()))
    test("반대 범위의 미발급 표기", lambda: restored(call, scope, out, out, out.values()))
    return out["v"]


def review(call, scope, guard):
    # 확인하고 고르기. 먼저 새 범위의 초안에서만 짝을 볼 수 있다.
    call("scope/open", scope)
    if "teach" in guard["features"]:
        draft = call("mask", {**scope, "texts": TEXTS, "hide": [NAME, PHONE], "draft": True})
        call("teach", {**scope, "hide": [TAUGHT]})
        call("commit", {**scope, "draft": draft["draft"]}, -32006)
    result = issue(call, scope, guard, draft=True, free=[NAME])
    require(result["refused"] == [0], "hide와 겹친 free의 refused 불일치")
    key = {**scope, "draft": result["draft"]}
    pairs = call("review", key)["pairs"]
    require(all(any(p["real"] == word and p["fake"] == result["texts"][k] for p in pairs)
                for k, word in TEXTS.items()), "검토할 짝 불일치")
    committed = call("review", scope)["pairs"]
    require(not any(p["real"] in TEXTS.values() for p in committed), "확정 전에 초안의 짝이 남음")
    # commit은 재호출해도 첫 답 그대로다. added의 정렬 순서는 규격에 없다.
    first = call("commit", key)
    require(sorted(first["added"]) == sorted(result["added"]) and call("commit", key) == first, "확정 답이 달라짐")
    require(call("mask", {**scope, "texts": TEXTS})["texts"] == result["texts"], "확정 뒤 표기가 달라짐")
    # discard와 scope/close는 초안만 버린다.
    for method in ("discard", "scope/close"):
        item = call("mask", {**scope, "texts": {"d": DRAFT}, "hide": [DRAFT], "draft": True})
        key = {**scope, "draft": item["draft"]}
        call(method, key if method == "discard" else scope)
        if method == "scope/close":
            call("scope/open", scope)
        call("commit", key, -32006)
        restored(call, scope, result["texts"], TEXTS)
    call("scope/delete", scope)


def options(call, scope, other, guard, masked, borrowed, room, test):
    features = guard["features"]
    for name in SPEC["features"]:
        if name not in features:
            print(f"건너뜀  {name} (알리지 않음)")
    if set(features) != set(SPEC["features"]):
        test("알리지 않은 메서드·인자 -32010", lambda: unsupported(call, scope, other, room, features))
    else:
        print("건너뜀  -32010 (모든 기능을 알림)")
    if "review" in features:
        test("초안·검토·확정 재호출·무효·버리기·닫기", lambda: review(call, new_scope(), guard))
    if "teach" in features:
        # teach.result.refused는 풀지 못한 말의 0부터 센 차례다.
        def teach():
            require(call("teach", {**scope, "free": ["Lavori", NAME], "hide": [TAUGHT]})["refused"] == [1],
                    "refused 불일치")
            out = call("mask", {**scope, "texts": {"t": TAUGHT}})["texts"]
            restored(call, scope, out, {"t": TAUGHT})
        test("가르친 값과 풀 수 없는 말의 차례", teach)
    if "scan" in features:
        # 검사 표와 scan.result.bad. 사람 탐지에 기대지 않고 새 표기를 준다.
        test("기억 검사 차례", lambda: require(call("scan", {"texts": ["", masked["a"]]}) ==
                                       {"clean": False, "bad": [1]}, "bad 불일치"))
    if "hints" in features:
        # mask.hints는 texts에 있는 id에만 붙는다.
        def hints():
            result = call("mask", {**scope, "texts": TEXTS, "hide": [NAME, PHONE],
                                   "hints": {"a": "typed", "b": "title", "c": "seen"}})
            require(result["texts"] == masked, "귀띔에 따라 확정 표기가 달라짐")
            call("mask", {**scope, "texts": TEXTS, "hints": {"missing": "typed"}}, -32602)
        test("귀띔과 글 id", hints)
    if "known" in features:
        # mask.known은 값과 종류를 빌리고, check.known도 빌린 값을 본다.
        def known():
            params = {**scope, "texts": {"v": OTHER}, "known": [other["scope"]]}
            require(call("check", params) == {"clean": False, "left": ["v"]}, "빌린 값 검사 실패")
            out = call("mask", params)["texts"]
            require(token(out["v"], guard)[0] == token(borrowed, guard)[0], "빌린 종류 불일치")
            restored(call, scope, out, params["texts"])
        test("다른 범위에서 빌린 값 검사·가리기", known)
    if "files" in features:
        file_tests(call, scope, guard, masked, room, test)


def file_tests(call, scope, guard, masked, room, test):
    # 파일 표, initialize.formats. formats에 없는 꼴은 -32004다.
    formats = guard["formats"]
    review = "review" in guard["features"]
    odd = room / (NAME + "." + uuid4().hex)
    odd.write_text(PHONE, encoding="utf-8")
    unsupported_file = {"id": "f", "path": str(odd), "out": str(room)}
    test("지원하지 않는 파일 거부", lambda: call("mask", {**scope, "files": [unsupported_file]}, -32004))

    # mask·restore.result.files는 받은 목록이 비었을 때도 있어야 한다.
    def empty_files():
        call("mask", {**scope, "texts": TEXTS, "hide": [NAME, PHONE], "files": []})
        call("check", {**scope, "texts": masked, "files": []})
        call("restore", {**scope, "texts": masked, "files": []})
    test("빈 files에 대한 답", empty_files)

    def copy(item, folder):
        # fileOut.unread는 fileIn에 없는 필드다.
        out = room / folder
        out.mkdir(exist_ok=True)
        return {**{k: item[k] for k in ("id", "path", "name") if k in item}, "out": str(out)}

    # fileOut.path와 파일 표. 원본은 보존하고 초안이면 commit 전에는 공개하지 않는다.
    def file_case(ext):
        src = room / (NAME + ext)
        text = NAME + "," + PHONE
        if ext == ".hwpx":
            from hwpx import HwpxDocument
            doc = HwpxDocument.new()
            doc.add_paragraph(text)
            doc.save(str(src))

            def read(path):
                return "\n".join(p.paragraph.text or "" for p in HwpxDocument.open(str(path)).text.iter_paragraphs())
        else:
            src.write_text(json.dumps([text]) if ext == ".json" else text, encoding="utf-8")

            def read(path):
                content = path.read_text(encoding="utf-8-sig")
                return json.loads(content)[0] if ext == ".json" else content

        original = src.read_bytes()
        file = copy({"id": "f", "path": str(src)}, "masked")
        result = call("mask", {**scope, "files": [file], "hide": [NAME, PHONE], **({"draft": True} if review else {})})
        one, = result["files"]
        target = Path(one["path"])
        if review:
            require(not target.exists(), "확정 전에 사본이 공개됨")
            call("commit", {**scope, "draft": result["draft"]})
        require(target.parent == room / "masked" and target.is_file(), "사본 경로 불일치")
        safe(read(target))
        require(call("check", {**scope, "files": [{"id": "f", "path": str(target)}]}) == {"clean": True, "left": []},
                "사본 검사 실패")
        back, = call("restore", {**scope, "files": [copy(one, "restored")]})["files"]
        require(text in read(Path(back["path"])) and src.read_bytes() == original, "파일 복원 또는 원본 보존 실패")

    samples = (".txt", ".md", ".csv", ".json", ".hwpx")
    for ext in sorted(set(formats) - set(samples)):
        print(f"건너뜀  {ext} (합성 사본 표본 없음)")
    for ext in samples:
        if ext not in formats:
            continue
        if ext == ".hwpx":
            try:
                import hwpx  # noqa: F401 - 있는지만 본다
            except ImportError:
                print("건너뜀  .hwpx (python-hwpx 없음)")
                continue
        test(ext + " 사본 격리·검사·복원", lambda: file_case(ext))

    # review.preview는 파일 id마다 가린 글만 낸다.
    def previews(ext):
        files = []
        for key, value in (("note-7", NAME), ("note-2", PHONE)):
            src = room / (key + ext)
            src.write_text(value, encoding="utf-8")
            files.append(copy({"id": key, "path": str(src)}, "preview"))
        draft = call("mask", {**scope, "hide": [NAME, PHONE], "files": files, "draft": True})
        ref = {**scope, "draft": draft["draft"]}
        shown = call("review", {**ref, "preview": True}).get("previews", {})
        safe(shown)
        require(set(shown) == {"note-7", "note-2"}, "미리보기 파일 id 불일치")
        require(masked["a"] in shown["note-7"] and masked["c"] in shown["note-2"],
                "미리보기에서 파일별 표기 누락")
        require(not any(Path(f["path"]).exists() for f in draft["files"]), "미리보기 전에 초안이 공개됨")
        call("discard", ref)

    preview_ext = next((ext for ext in (".txt", ".md", ".csv") if ext in formats), None)
    if review and preview_ext:
        test("초안 미리보기의 파일 id와 가린 글", lambda: previews(preview_ext))

    # mask.reapply는 files만 필요하다. review가 없으면 표기가 있는 합성 사본을 준다.
    if "reapply" not in guard["features"]:
        return

    def reapply(ext, late, number):
        fake = masked["a"]
        initial = NAME if review else fake
        src = room / ("source" + ext)
        if ext == ".json":
            # mask.reapply 주석. 같은 말을 키와 글 값에 넣고 숫자 값도 함께 본다.
            data = {late: 1, "data": [late, number]}
            src.write_text(json.dumps([initial, data]), encoding="utf-8")
        else:
            src.write_text(initial + "," + late, encoding="utf-8")
        one = {"id": "old", "path": str(src), "name": initial + "_" + late + ext}
        words = [late, str(number)]
        if review:
            one, = call("mask", {**scope, "files": [copy(one, "first")], "free": words, "hide": [NAME]})["files"]
        previous = Path(one["path"])
        original = previous.read_bytes()
        require(late in one["name"] and fake in one["name"], "재적용 전 파일 이름 불일치")
        if ext == ".json":
            require(json.loads(original) == [fake, data], "재적용 전 JSON 키 또는 값 불일치")
        else:
            require(fake + "," + late in original.decode("utf-8-sig"), "재적용 전 글 불일치")
        teach = "teach" in guard["features"]
        if teach:
            call("teach", {**scope, "hide": words})
        file = copy(one, "reapplied-" + ext[1:])
        new = Path(file["out"])
        params = {**scope, "reapply": True, "marked": True, "files": [file]}
        if not teach:
            params["hide"] = words
        # RPP.md 파일, fileIn.out. 키까지 바꾸지 못하면 거절하고 실패한 사본을 치운다.
        result = call("mask", params, allow_error=-32005 if ext == ".json" else None)
        require(previous.read_bytes() == original, "재적용이 원본을 덮음")
        if result is None:
            require(not any(p.is_file() for p in new.rglob("*")), "거절한 재적용 사본이 남음")
            return
        item, = result["files"]
        target = Path(item["path"])
        require(item["id"] == one["id"] and target.parent == new and target.is_file(), "새 사본 경로 또는 id 불일치")
        require(not previous.samefile(target), "재적용이 원본을 덮음")
        if review:
            pairs = {p["real"]: p["fake"] for p in call("review", scope)["pairs"]}
        else:
            values = words if ext == ".json" else [late]
            got = call("mask", {**scope, "texts": {str(i): v for i, v in enumerate(values)}})
            pairs = {v: got["texts"][str(i)] for i, v in enumerate(values)}
        require(late in pairs and fake in item["name"] and pairs[late] in item["name"]
                and late not in item["name"] and late not in target.name, "파일 이름의 새 값 또는 기존 표기 불일치")
        text = target.read_text(encoding="utf-8-sig")
        safe(text)
        if ext == ".json":
            # placeholder.pattern. 사본과 mask가 똑같이 원문을 내도 표기로 인정하지 않는다.
            token(pairs[late], guard)
            token(pairs.get(str(number), ""), guard)
            decoded = json.loads(text)
            require(late not in decoded[1], "JSON 키에 실제 값이 남음")
            require(decoded == [fake, {pairs[late]: 1, "data": [pairs[late], pairs[str(number)]]}],
                    "JSON 키·글·숫자 값의 재적용 실패")
        else:
            require(fake + "," + pairs[late] in text and late not in text, "기존 표기 변경 또는 새 값이 남음")
        require(call("check", {**scope, "files": [{"id": item["id"], "path": str(target)}]})["clean"],
                "재적용 사본 검사 실패")

    cases = [(".txt", "Lunora", 627405), (".csv", "Velona", 627406),
             (".json", "운동장", 627407), (".md", "Nemora", 627408)]
    if not any(ext in formats for ext, _, _ in cases):
        print("건너뜀  재적용 사본 확인 (지원하는 표본 없음)")
        test("재적용할 수 없는 파일 거부", lambda: call("mask", {
            **scope, "files": [unsupported_file], "reapply": True}, -32004))
    for ext, late, number in cases:
        if ext in formats:
            test(ext + " 재적용과 기존 표기·원본 보존", lambda: reapply(ext, late, number))


def new_scope():
    return {"scope": "case-" + uuid4().hex}


def exercise(command, room, test, no_extensions):
    scope, other = new_scope(), new_scope()
    with session(command) as call:
        # 오류 표, 판·프로파일. profiles를 생략해 가리개의 기본 프로파일을 쓴다.
        test("초기화 전 호출 거부", lambda: call("scope/open", scope, -32001))
        test("초기화를 기능과 인자보다 먼저 봄", lambda: call("scan", {}, -32001, allow_params=True))
        test("모르는 판과 supported", lambda: call("initialize", {**INIT, "protocol": "9999.0"}, -32002))
        guard = test("0.3 초기화", lambda: call("initialize", INIT))
        if not guard:
            return

        def advertised():
            # initialize.result와 placeholder.notes.
            require(guard["literal_kind"] in guard["kinds"] and all(k.isalpha() for k in guard["kinds"]),
                    "종류 또는 literal_kind 불일치")
            require("files" not in guard["features"] or "formats" in guard, "formats 누락")
            require("reapply" not in guard["features"] or "files" in guard["features"], "reapply에 files 필요")
            require(not no_extensions or not guard.get("extensions"), "기본 모드에서 확장을 알림")
        test("종류·기능·확장 목록", advertised)
        test("없는 범위 거부", lambda: call("check", {**scope, "texts": TEXTS}, -32003))
        test("범위 열기", lambda: require(call("scope/open", scope) == {**scope, "created": True}, "새 범위가 아님"))
        result = test("같은 값·표기 꼴·번호", lambda: issue(call, scope, guard))
        if not result:
            return
        masked = result["texts"]
        # 핵심 check. 가린 값은 통과하고 확정한 값이 남은 글만 알린다.
        test("남은 값의 id", lambda: require(call("check", {**scope, "texts": {"ok": masked["a"], "left": PHONE}})
                                         == {"clean": False, "left": ["left"]}, "left 불일치"))
        test("가린 글 검사", lambda: require(call("check", {**scope, "texts": masked})
                                         == {"clean": True, "left": []}, "clean 불일치"))
        test("원문 복원", lambda: restored(call, scope, masked, TEXTS))
    with session(command) as call:
        # 껐다 켜도 짝과 번호가 남아야 한다. hide를 다시 보내기 전에 복원한다.
        def restart():
            current = call("initialize", {**INIT, "profiles": ["no-such-profile"]})
            require(current["profile"] == guard["profile"], "아는 프로파일이 없을 때 기본 프로파일과 다름")
            call("check", {**scope, "texts": TEXTS}, -32003)
            call("scope/delete", scope, -32003)  # 새 연결에서는 다시 열어야 한다
            require(call("scope/open", scope) == {**scope, "created": False}, "범위를 잊음")
            restored(call, scope, masked, TEXTS)
            require(call("mask", {**scope, "texts": TEXTS})["texts"] == masked, "확정 표기가 달라짐")
        test("재시작 뒤 복원과 표기 유지", restart)
        call("scope/open", other)
        borrowed = separate(call, scope, other, result["added"], test)
        test("원래 적힌 표기와 marked", lambda: originals(call, scope, guard, result))
        test("미발급 표기 예약과 번호 재사용 금지", lambda: numbers(call, scope, guard, result))
        sample = new_scope()
        call("scope/open", sample)
        test("겹친 말, 글에 없는 말, 표기 속의 말", lambda: words(call, sample, guard["kinds"][0]))
        call("scope/delete", sample)
        options(call, scope, other, guard, masked, borrowed, room, test)
        # scope/delete는 짝까지 지운다.
        def delete():
            for current in (scope, other):
                require(call("scope/delete", current)["deleted"], "범위 삭제 실패")
                call("restore", {**current, "texts": masked}, -32003)
            call("scope/open", scope)
            restored(call, scope, masked, masked, masked.values())
            call("scope/delete", scope)
        test("지운 범위의 짝 삭제", delete)


def main(command):
    parser = argparse.ArgumentParser(usage="%(prog)s [--protocol 0.3] [--no-extensions] -- <가리개 명령...>")
    parser.add_argument("--protocol", choices=["0.3"], default="0.3")
    parser.add_argument("--no-extensions", action="store_true", help="확장이 없는 기본 모드인지도 확인")
    split = command.index("--") if "--" in command else len(command)
    args = parser.parse_args(command[:split])
    if split + 1 >= len(command):
        parser.print_usage()
        return 2
    results = []

    def test(name, action):
        try:
            result = action()
        except Exception as exc:
            # 원문, 경로, 가리개가 보낸 예외 문구는 기록하지 않는다.
            reason = str(exc) if isinstance(exc, Mismatch) else type(exc).__name__
            results.append(False)
            print(f"실패    {name} ({reason})", flush=True)
        else:
            results.append(True)
            print(f"통과    {name}", flush=True)
            return result

    print("결과    항목")
    try:
        with tempfile.TemporaryDirectory() as folder:
            exercise(command[split + 1:], Path(folder).resolve(), test, args.no_extensions)
    except Exception as exc:
        reason = str(exc) if isinstance(exc, Mismatch) else type(exc).__name__
        print(f"실패    가리개 실행 ({reason})")
        return 1
    print(f"통과 {sum(results)}개, 실패 {results.count(False)}개")
    return int(not all(results))


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
