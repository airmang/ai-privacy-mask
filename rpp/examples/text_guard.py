"""RPP 0.3 핵심 가리개. python3 text_guard.py --home ./pairs

다른 파일에서 import text_guard 후 text_guard.main(find, ("지정", "이름"))처럼
부른다. 첫 종류는 hide의 기본값이고, 표기 충돌용 종류는 별도로 붙인다.
"""

import argparse
import json
import math
import re
import secrets
import sqlite3
import sys
from pathlib import Path

KINDS = ("지정", "전화", "전자우편")
PHONE = re.compile(r"(?<![0-9])0(?:2|[0-9]{2})[. -]?[0-9]{3,4}[. -]?[0-9]{4}(?![0-9])")
EMAIL = re.compile(r"(?<![a-zA-Z0-9._%+-])[a-zA-Z0-9._%+-]+@(?:[a-zA-Z0-9-]+\.)+[a-zA-Z]{2,}")


def find(text):
    """파이썬 문자열의 (시작, 끝 제외, 종류) 목록."""
    return [(m.start(), m.end(), kind)
            for pattern, kind in ((PHONE, "전화"), (EMAIL, "전자우편"))
            for m in pattern.finditer(text)]


FAKE = re.compile(r"\[([^\W\d_]+)[1-9][0-9]{0,5}\]")
TEXT_ID = re.compile(r"[A-Za-z0-9._-]{1,64}")


def split(text):
    """짝수 칸은 일반 글, 홀수 칸은 표기. isalpha로 Unicode L만 인정한다."""
    parts = []
    pos = 0
    for m in FAKE.finditer(text):
        if m[1].isalpha():
            parts.extend((text[pos:m.start()], m[0]))
            pos = m.end()
    return parts + [text[pos:]]


ERRORS = {
    -32700: "Parse error", -32600: "Invalid Request",
    -32601: "Method not found", -32602: "Invalid params",
    -32001: "not_initialized", -32002: "unsupported_protocol",
    -32003: "unknown_scope", -32007: "busy", -32008: "failed",
    -32010: "unsupported_feature",
}


class Fault(Exception):
    pass


def require(ok, code=-32602):
    if not ok:
        raise Fault(code)


def spans(text, words):
    """겹친 값은 전체를 덮어 양쪽 끝이 노출되지 않게 한다."""
    hits = []
    for word in words:
        start = text.find(word)
        while start != -1:
            hits.append((start, start + len(word)))
            start = text.find(word, start + 1)
    lo = hi = 0
    for start, end in sorted(hits):
        if start >= hi:
            if hi:
                yield lo, hi
            lo = start
        hi = max(hi, end)
    if hi:
        yield lo, hi


class Book:
    def __init__(self, pairs, reserved):
        self.pairs = pairs
        self.issued = {fake: real for real, fake in pairs.items()}
        self.reserved = set(reserved)
        self.added = []

    def issue(self, real, kind):
        if real in self.pairs:
            return self.pairs[real]
        n = secrets.randbelow(999999)
        for _ in range(999999):
            fake = f"[{kind}{n + 1}]"
            if fake not in self.issued and fake not in self.reserved:
                self.pairs[real] = fake
                self.issued[fake] = real
                self.added.append(fake)
                return fake
            n = (n + 1) % 999999
        raise Fault(-32008)

    def left(self, texts):
        # 이미 내준 표기 안의 글자와, 원문 표기 자체를 피한 짝은 검사하지 않는다.
        values = [real for real in self.pairs if real not in self.issued]

        def has_value(text):
            start = 0
            for m in FAKE.finditer(text):
                if m[0] in self.issued:
                    if any(text.find(word, start, m.start()) >= 0 for word in values):
                        return True
                    start = m.end()
            return any(text.find(word, start) >= 0 for word in values)

        return [key for key, text in texts.items() if has_value(text)]

    def mask(self, texts, hide, marked, finder, kinds, literal):
        chunks = {key: split(text) for key, text in texts.items()}
        words = {real: kinds[0] for real in self.pairs if real not in self.issued}
        # 어느 글에서든 원래 있던 표기는 이번 요청의 첫 발급 전부터 피한다.
        for parts in chunks.values():
            self.reserved.update(t for t in parts[1::2] if t not in self.issued)
            for i in range(0, len(parts), 2):
                s = parts[i]
                if not s:
                    continue
                for a, b, kind in finder(s):
                    require(0 <= a < b <= len(s) and kind in kinds, -32008)
                    attached = (i > 0 and a == 0) or (i + 1 < len(parts) and b == len(s))
                    if marked and attached and s[a:b].isalpha():
                        continue
                    words.setdefault(s[a:b], kind)

        for word in hide:
            if len(split(word)) > 1:
                require(word in self.issued and not marked, -32008)
                self.issue(word, literal)
            else:
                self.issue(word, words.setdefault(word, kinds[0]))

        def replace(s):
            out = []
            pos = 0
            for a, b in spans(s, words):
                real = s[a:b]
                out.extend((s[pos:a], self.issue(real, words.get(real, kinds[0]))))
                pos = b
            return "".join(out) + s[pos:]

        result = {}
        for key, parts in chunks.items():
            for i, part in enumerate(parts):
                if i % 2 == 0:
                    parts[i] = replace(part)
                elif not marked and part in self.issued:
                    parts[i] = self.issue(part, literal)
            result[key] = "".join(parts)
        require(not self.left(result), -32008)
        return {"texts": result, "added": self.added}

    def restore(self, texts):
        unknown = {}
        result = {}
        for key, text in texts.items():
            parts = split(text)
            literals = []
            for i in range(1, len(parts), 2):
                fake = parts[i]
                if fake not in self.issued:
                    unknown[fake] = None
                elif self.issued[fake] in self.issued:
                    literals.append(i)
                else:
                    parts[i] = self.issued[fake]
            for i in literals:
                parts[i] = self.issued[parts[i]]
            result[key] = "".join(parts)
        return {"texts": result, "unknown": list(unknown)}


OPTIONAL = {"scope/close", "commit", "discard", "review", "teach", "scan"}
FEATURE_ARGS = {
    "mask": {"files", "draft", "known", "free", "reapply", "hints"},
    "check": {"files", "known"},
    "restore": {"files"},
}


def strings(seq):
    return isinstance(seq, list) and all(isinstance(s, str) for s in seq)


class Object(dict):
    """JSON 객체가 dict로 바뀔 때 사라지는 중복 키를 기억한다."""
    def __init__(self, items):
        super().__init__(items)
        self.duplicate = len(self) != len(items)


def unique_keys(p):
    return not (isinstance(p, Object) and p.duplicate)


class Guard:
    def __init__(self, db, finder, kinds, literal):
        self.db = db
        self.finder = finder
        self.kinds = list(kinds)
        self.literal = literal
        names = self.kinds + [literal]
        if not self.kinds or not all(k.isalpha() for k in names) or len(set(names)) != len(names):
            raise ValueError("종류는 서로 다른 글자 이름이어야 합니다.")
        self.ready = False
        self.opened = set()

    def initialize(self, p):
        require(isinstance(p.get("protocol"), str))
        require(p["protocol"] == "0.3", -32002)
        require(unique_keys(p) and p.keys() <= {"protocol", "host", "profiles"})
        host = p.get("host")
        require(isinstance(host, dict) and unique_keys(host) and
                all(isinstance(host.get(k), str) for k in ("name", "version")))
        require(strings(p.get("profiles", [])))
        self.ready = True
        return {"protocol": "0.3", "guard": {"name": "text_guard", "version": "1.0"},
                "profile": "basic", "kinds": self.kinds + [self.literal],
                "literal_kind": self.literal, "features": []}

    def call(self, method, p):
        if method == "initialize":
            require(isinstance(p, dict))
            return self.initialize(p)
        require(self.ready, -32001)
        require(method not in OPTIONAL, -32010)
        require(method in FEATURE_ARGS or method in ("scope/open", "scope/delete"), -32601)
        require(isinstance(p, dict) and unique_keys(p))
        require(not p.keys() & FEATURE_ARGS.get(method, set()), -32010)
        scope = p.get("scope")
        require(isinstance(scope, str) and 1 <= len(scope) <= 200)
        if method in FEATURE_ARGS:
            keys = {"scope", "texts"}
            if method == "mask":
                keys.update(("hide", "marked"))
            texts = p.get("texts")
            require(isinstance(texts, dict) and texts and unique_keys(texts))
            require(all(TEXT_ID.fullmatch(k) and isinstance(v, str) for k, v in texts.items()))
            hide = p.get("hide", [])
            marked = p.get("marked", False)
            require(strings(hide) and all(hide) and isinstance(marked, bool))
            require(p.keys() <= keys)
        else:
            require(p.keys() == {"scope"})

        db = self.db
        if method == "scope/open":
            with db:
                row = db.execute("INSERT OR IGNORE INTO scopes VALUES (?, '{}', '[]')", (scope,))
            self.opened.add(scope)
            return {"scope": scope, "created": bool(row.rowcount)}

        require(scope in self.opened, -32003)
        if method == "scope/delete":
            with db:
                row = db.execute("DELETE FROM scopes WHERE scope = ?", (scope,))
                require(row.rowcount, -32003)
            self.opened.remove(scope)
            return {"deleted": True}
        with db:
            if method == "mask":
                db.execute("BEGIN IMMEDIATE")
            row = db.execute("SELECT pairs, reserved FROM scopes WHERE scope = ?", (scope,)).fetchone()
            require(row, -32003)
            book = Book(json.loads(row[0]), json.loads(row[1]))
            if method == "check":
                left = book.left(texts)
                return {"clean": not left, "left": left}
            if method == "restore":
                return book.restore(texts)
            result = book.mask(texts, hide, marked, self.finder, self.kinds, self.literal)
            db.execute("UPDATE scopes SET pairs = ?, reserved = ? WHERE scope = ?",
                       (json.dumps(book.pairs), json.dumps(sorted(book.reserved)), scope))
            return result


def invalid_constant(_):
    raise ValueError


def reply(guard, line):
    rid = None
    notify = False
    try:
        try:
            req = json.loads(line.decode("utf-8"), object_pairs_hook=Object,
                             parse_constant=invalid_constant)
        except (ValueError, RecursionError):
            raise Fault(-32700)
        require(isinstance(req, Object) and not req.duplicate, -32600)
        value = req.get("id")
        require(value is None or type(value) in (str, int) or
                (type(value) is float and math.isfinite(value)), -32600)
        rid = value
        method = req.get("method")
        require(req.get("jsonrpc") == "2.0" and isinstance(method, str), -32600)
        notify = "id" not in req
        result = guard.call(method, req.get("params", {}))
        return None if notify else {"jsonrpc": "2.0", "id": rid, "result": result}
    except Fault as e:
        code = e.args[0]
    except sqlite3.OperationalError as e:
        code = -32007 if getattr(e, "sqlite_errorcode", None) == sqlite3.SQLITE_BUSY else -32008
    except Exception:
        code = -32008
    if notify:
        return None
    data = {"id": rid}
    if code == -32002:
        data["supported"] = ["0.3"]
    return {"jsonrpc": "2.0", "id": rid,
            "error": {"code": code, "message": ERRORS[code], "data": data}}


def main(finder=None, kinds=None, literal_kind="표기"):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--home", type=Path, required=True)
    home = parser.parse_args().home
    home.mkdir(mode=0o700, parents=True, exist_ok=True)
    path = home / "pairs.sqlite3"
    path.touch(mode=0o600, exist_ok=True)
    db = sqlite3.connect(path)
    try:
        db.execute("PRAGMA secure_delete = ON")
        db.execute("CREATE TABLE IF NOT EXISTS scopes (scope TEXT PRIMARY KEY, pairs TEXT, reserved TEXT)")
        guard = Guard(db, find if finder is None else finder,
                      KINDS if kinds is None else kinds, literal_kind)
        for line in sys.stdin.buffer:
            response = reply(guard, line)
            if response is not None:
                print(json.dumps(response), flush=True)
    finally:
        db.close()


if __name__ == "__main__":
    main()
