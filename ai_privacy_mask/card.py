"""보내기 전 확인 카드. 가린 이름을 앱의 질문 카드로 보이고, 선생님이 고른 뒤에만 AI로 보낸다.

문(run.py)이 AI 대신 질문 도구를 부르는 답을 하면 Claude Code가 카드를 띄운다. 고른 답은 훅(PostToolUse)으로 온다.
카드의 질문과 답에는 진짜 이름이 있으므로, 앱이 대화에 붙여 다시 보내도 여기서 빼고 AI에 넘긴다(strip).
"""

import json
import re
import secrets
import time

TOOL = "AskUserQuestion"
SEND, WRONG, OPEN, STOP = "이대로 보내기", "잘못 가린 말 풀기", "가린 글 열기", "보내지 않기"
KEEP, NONE = "그대로 가리기", "없음"
ASIDE = "**가리지 않았지만 이름일 수 있는 말 "  # 카드 위에 적는 안내의 첫머리. 이것으로 찾아 다음 요청에서 뺀다
STOPPED = "보내지 않았습니다. 이 말은 AI에 전하지 않습니다."
UNSENT = "(선생님이 보내지 않기로 한 내용)"
CUT = "[Request interrupted by user"
# 이름이 아닌 것. 새로 나와도 다시 묻지 않는다
NUMBERS = {"전화", "학번", "번호", "전자우편", "주소", "생년", "생년월일", "주민번호", "계좌", "카드", "비밀번호"}
MANY = 12  # 이름이 이보다 많으면 개수만 적는다
SOME = 16  # 한 번에 보이는, 이름일 수 있는 말의 수


class Unasked(Exception):
    """아직 확인받지 않은 내용이 든 요청이라 보내지 않는다."""


class Card:
    send, stop = (SEND, "가린 그대로 AI에 보냅니다"), (STOP, "이 말을 AI에 보내지 않습니다")
    end, more = (
        "이대로 보낼까요?",
        "빠진 이름이나 잘못 가린 말이 있으면 {last}번을 골라 그대로 적어 주세요.",
    )  # 적는 칸의 이름은 앱이 영어로 정한다

    def __init__(self, room):
        self.room = room
        self.near = False  # 앱이 우리 문을 쓰는 것을 보았다. 그전에는 친 말을 그대로 지나가게 하지 않는다
        self.typed = None  # 아직 확인받지 않은, 선생님이 친 말
        self.wrong = None  # 다음 카드에서 풀지 물을 말. 비었으면 가린 이름 모두다
        self.shown = {}  # 카드마다 띄울 때 가려 둔 표시
        self.note = ""  # 다음 카드의 첫 줄에 적을 것
        self.found, self.offered, self.aside = None, [], ""  # 이름일 수 있는 말, 그 가운데 보인 것, 그 안내
        self.said = set()  # 안내로 적은 줄. 앱이 대화의 끝을 다른 요청에 옮겨 적으면 거기서도 뺀다
        self.asked = {}  # 이 말에 띄운 카드. {번호: {고를 말: 표시}}
        self.round = self.sent = object()  # 친 말마다 하나. sent는 보내도 된다고 한 마지막 것이다
        # {번호: 그 말을 보냈는지}. 이어서 여는 대화에서도 빼야 해 파일에 둔다
        self.cards = room.state.setdefault("cards", {})
        self.dropped = room.state.setdefault("dropped", [])  # 보내지 않기로 한 말

    # ── 물을 것 ─────────────────────────────────────────────────────────

    def pairs(self):
        room = self.room
        return [
            p
            for p in room.guard.call("review", {"scope": room.scope})["pairs"]
            if p["kind"] != room.literal and p["fake"] not in room.state.get("opened", [])
        ]

    def fresh(self, pairs):
        """아직 보이지 않은 이름."""
        known = set(self.room.state.get("confirmed", []))
        names = [p for p in pairs if p["kind"] not in NUMBERS]
        # '김민준'을 가렸으면 '민준'은 따로 보이지 않는다
        ends = {p["real"][n:] for p in names for n in range(1, len(p["real"]))}
        return [p for p in names if p["fake"] not in known and p["real"] not in ends]

    def copies(self):
        """아직 보내라고 하지 않은 사본."""
        state = self.room.state
        seen = state.get("approved", {}).get("copies", {})
        return (
            {rel: item for rel, item in state["in"].items() if seen.get(item["room"]) != item["stamp"]}
            if state.get("unchecked")
            else {}
        )

    def doubts(self):
        copies = self.copies()
        stamps = {rel: (item["room"], item["stamp"]) for rel, item in copies.items()}
        if not self.found or self.found[0] != stamps:  # 사본을 열어 본 뒤에는 다시 찾지 않는다
            self.found = stamps, self.room.doubts(copies) if copies else {"words": [], "marks": [], "unread": []}
        return self.found[1]

    def needed(self, pairs):
        """띄운 카드에 아직 보내라고 하지 않았으면, 그 이름을 풀어 새 이름이 없어졌어도 다시 묻는다."""
        return bool(self.asked or self.room.state.get("unchecked") or self.fresh(pairs))

    def begin(self, typed):
        """선생님이 새 말을 쳤다. 앞의 카드에 답하지 않았으면 그 말은 보내지 않는 것이다."""
        if self.typed and self.asked:
            self.dropped.append(self.typed)
            self.room.save()
        self.typed, self.asked, self.wrong, self.note, self.round = typed, {}, None, "", object()
        self.shown = {}

    def allow(self, name):
        """그 카드를 띄울 때의 이름까지만 본 것이다. 그 뒤에 찾은 이름은 다시 묻는다."""
        state = self.room.state
        if state.get("unchecked"):  # 무엇을 보고 보내라고 했는지. 이름은 적지 않는다
            state["approved"] = {
                "at": time.strftime("%Y-%m-%d %H:%M:%S"),
                "copies": {item["room"]: item["stamp"] for item in state["in"].values()},
                "doubts": len(self.doubts()["words"]),
                "shown": len(self.offered),
            }
        state["confirmed"], state["unchecked"] = sorted({*state.get("confirmed", []), *self.shown[name]}), False
        self.room.close_view()
        self.cards.update(dict.fromkeys(self.asked, True))
        self.dropped[:] = [text for text in self.dropped if text != self.typed]
        self.typed, self.asked, self.sent = None, {}, self.round
        self.room.save()

    # ── 문 ──────────────────────────────────────────────────────────────

    def turn(self, body, counting=False):
        """counting은 길이만 재는 요청이다. 가린 요청을 보내도 되면 None, 기다려야 하면 "wait", 물어야 하면 AI 대신 할 답."""
        can = any(t.get("name") == TOOL for t in body.get("tools") or [])
        if can and not counting and self.typed == STOPPED:
            self.typed = None
            return [{"type": "text", "text": STOPPED}]
        pairs = self.pairs()
        if not self.needed(pairs):
            if can and not counting:
                self.typed = None
            return None
        if counting:
            raise Unasked
        if not can:
            if self.typed is not None:
                return "wait"  # 대화의 제목 짓기처럼 앱이 함께 보내는 요청. 친 말이 들어 있다
            if self.room.state.get("unchecked"):
                raise Unasked
            return None  # 일하는 중의 곁가지. 가려서 보내고, 새 이름은 다음 요청에서 묻는다
        if self.typed is None and self.room.state.get("unchecked"):
            raise Unasked  # 말을 치지 않았는데 나가는 요청(/compact). 카드를 띄울 자리가 아니다
        name, ask = self.make()
        card = {"type": "tool_use", "id": name, "name": TOOL, "input": {"questions": ask}}
        return [{"type": "text", "text": self.aside}, card] if self.aside else [card]

    def make(self):
        """(카드의 번호, 물음들)"""
        pairs, name, self.aside = self.pairs(), "toolu_" + secrets.token_hex(12), ""
        self.cards[name], self.shown[name] = False, [p["fake"] for p in pairs]
        if self.sent is self.round:  # 보내라고 한 뒤에 또 묻는다. 기다리는 요청은 이 답까지 기다린다
            self.round = object()
        ask, self.asked[name] = self.pick(pairs) if self.wrong is not None else self.show(pairs)
        self.typed = self.typed or ""
        self.room.save()
        return name, ask

    def show(self, pairs):
        doubts, known = self.doubts(), self.room.state.get("confirmed", [])
        fresh = {p["fake"] for p in self.fresh(pairs)} | {*doubts["marks"]}
        names = list(dict.fromkeys(p["real"] for p in pairs if p["fake"] in fresh and p["kind"] not in NUMBERS))
        numbers = sum(p["kind"] in NUMBERS and p["fake"] not in known for p in pairs)
        words = doubts["words"]
        self.offered = [w["word"] for w in words[:SOME]]
        self.aside = self.listed(words)
        self.said.update(filter(None, self.aside.split("\n")))
        some = len(self.offered)
        said = f"{self.note}\n\n" if self.note else ""
        self.note = ""
        said += (
            f"이름 {len(names):,}개를 가렸어요" + (f": {', '.join(names)}" if len(names) <= MANY else ".")
            if names
            else f"{'새로 ' if known else ''}가린 이름이 없어요."
        )
        if numbers:
            said += f"\n번호와 주소도 {numbers:,}개 가렸어요."
        if words:
            said += f"\n위의 {some}개는 가리지 않았지만 이름일 수 있어요."
        if doubts["unread"]:
            said += f"\n살피지 못한 사본이 {len(doubts['unread'])}개 있어요: {', '.join(doubts['unread'][:3])}"
        said += "\n놓친 이름이 더 있을 수 있어요."
        if self.typed and (masked := self.room.mask({"0": self.typed})["0"]) != self.typed:
            said += f"\n보낼 말: {masked[:300]}"
        options = [self.send]
        if words:
            options.append((f"이 {some}개도 가리기", "이름이 아닌 말이 섞여도 결과 파일에서는 원래대로 돌아옵니다"))
        elif self.fresh(pairs):
            options.append((WRONG, "이름이 아닌 말을 골라 풉니다"))
        if self.copies():
            options.append((OPEN, "가린 사본을 엑셀이나 한글 같은 원래 프로그램으로 엽니다"))
        options.append(self.stop)
        more = self.more.format(last=len(options) + 1)
        return [self.question(f"{said}\n\n{more}\n{self.end}", options)], {}

    def listed(self, words):
        """대화창에 적을, 이름일 수 있는 말과 앞뒤 글."""
        if not words:
            return ""
        lines = [f"{ASIDE}{len(words)}개** (이 안내는 AI에 보내지 않습니다)\n"]
        for n, item in enumerate(words[:SOME], 1):
            word, line = item["word"], " ".join(item["line"].split())
            at = max(0, line.find(word))
            before, after = line[:at][-30:], line[at + len(word) :][:30]
            plain = lambda text: re.sub(r"([*_`<\\])", r"\\\1", "".join(c for c in text if c.isprintable()))
            before = "…" * (len(before) < at) + plain(before)
            after = plain(after) + "…" * (len(after) < len(line) - at - len(word))
            lines.append(f"{n}. {before}**{plain(word)}**{after} ({plain(self.where(item))})")
        if len(words) > SOME:
            lines.append(f"\n{len(words) - SOME}개 더 있어요. 위의 것을 가리면 이어서 보여 드려요.")
        return "\n".join(lines)

    def where(self, item):
        if item["at"] == 0:
            return f"{item['id']}의 이름"
        return item["id"] + (f" {item['at']}줄" if item["at"] and item["id"].lower().endswith((".txt", ".md")) else "")

    def pick(self, pairs):
        words = {}
        for p in self.fresh(pairs):
            if not self.wrong or p["real"] in self.wrong:
                words.setdefault(p["real"], p["fake"])
        if self.wrong:
            options = [(word, "이름이 아니니 풉니다") for word in list(words)[:3]] + [(KEEP, "풀지 않습니다")]
            return [self.question("이미 가린 말이에요. 이름이 아니면 골라 주세요.", options, len(words) > 1)], words
        some = list(words)[:4]  # 앱의 보기는 둘부터 넷까지다
        options = [(word, words[word]) for word in some] + [(NONE, "그대로 둡니다")] * (len(some) < 2)
        said = "이름이 아닌 말을 골라 주세요." + (" 여기 없는 말은 그 아래에 적어 주세요." if len(words) > 4 else "")
        return [self.question(said, options, True)], words

    def question(self, text, options, many=False):
        return {
            "header": "가린 이름",
            "question": text,
            "options": [{"label": label, "description": note} for label, note in options],
            "multiSelect": many,
        }

    # ── 답 ──────────────────────────────────────────────────────────────

    def settle(self, name, answers):
        """카드의 답. 보내라고 한 것만 보낸다. 그 밖의 답은 새 이름으로 보고 가린 뒤 다시 묻는다."""
        said = ",".join(answers.values()).strip()
        if (
            name not in self.asked
        ):  # 겹쳐 뜬 다른 카드에 먼저 답했거나 새 말을 친 뒤다. 확인하지 않은 이름은 다시 묻는다
            return
        words, room, self.aside = self.asked[name], self.room, ""
        given = [part.strip() for part in re.split(r"[,\n]", said) if part.strip()]
        if words:
            again, self.wrong = self.wrong, None
            marks = [words[w] for w in given if w in words]
            rest = [w for w in given if w not in words and w not in (KEEP, NONE)]
            if marks:
                room.free(marks)
            if again:  # 가린 말이라도 다른 자리에는 남아 있을 수 있다. 풀라고 하지 않은 것은 모든 자리에서 가린다
                self.hide([w for w in words if w not in given] + rest)
            elif rest:
                self.note = f"가리지 않은 말이에요: {', '.join(rest)}"
        elif given == [self.send[0]]:
            return self.allow(name)
        elif given == [self.stop[0]]:
            self.dropped += [self.typed] if self.typed else []
            self.typed, self.asked, self.round = STOPPED, {}, object()
            room.close_view()
        elif given == [WRONG]:
            self.wrong = []
        elif given == [OPEN]:
            self.note = "가린 글을 열었어요." if room.view(self.copies()) else f"가린 글을 열지 못했어요: {room.viewed}"
        elif self.offered and given == [f"이 {len(self.offered)}개도 가리기"]:
            room.hide(self.offered)
            room.reapply()
        elif given:  # 이미 가린 말을 적은 것이 빠졌다는 뜻인지 잘못 가렸다는 뜻인지 알 수 없어 되묻는다
            pairs = self.pairs()
            real = {p["fake"]: p["real"] for p in pairs}
            given = [real.get(w, w) for w in given]
            fresh = {p["real"] for p in self.fresh(pairs)}
            self.wrong = [w for w in given if w in fresh] or None
            self.hide([w for w in given if w not in fresh])
        room.save()

    def hide(self, words):
        if words:
            self.room.hide(words)
            self.room.reapply()
            self.note = f"모든 자리에서 가렸어요: {', '.join(words)}"

    # ── 지난 카드 빼기 ──────────────────────────────────────────────────

    def strip(self, body):
        """카드의 질문과 답, 보내지 않기로 한 말을 뺀다."""
        if not self.cards:
            return body
        out, cut = [], False  # cut: 답하지 않은 카드 뒤에 앱이 적은 '멈췄다'는 말까지 뺀다
        for message in body.get("messages") or []:
            content = message.get("content")
            blocks = [{"type": "text", "text": content}] if isinstance(content, str) else content or []
            if message.get("role") == "assistant":
                cut = False
                kept = [
                    b
                    for b in blocks
                    if b.get("id") not in self.cards
                    and not (b.get("type") == "text" and (b["text"] == STOPPED or b["text"].startswith(ASIDE)))
                ]
            else:
                kept = []
                for block in blocks:
                    answered = self.cards.get(block.get("tool_use_id"))
                    if answered is False:
                        self.forget(out)
                        kept, cut = self.notes(kept), True
                    if answered is None:
                        kept.append(block)
                kept = [b for b in kept if not (cut and str(b.get("text")).startswith(CUT))]
            if kept == blocks:
                out.append(message)
            elif kept:
                out.append({**message, "content": kept})
        made = {**body, "messages": out}
        if not self.room.card or any(t.get("name") == TOOL for t in body.get("tools") or []):
            return made  # 창이 없을 때(-p)는 질문 도구도 없고, 선생님이 같은 말을 새로 친 것일 수 있다
        return self.without(made)  # 제목 짓기는 지난 말을 한 글에 모아 적는다

    def notes(self, blocks):
        """선생님이 친 말을 뺀 나머지. 앱이 함께 적은 안내와 도구의 결과. 결과는 자리만 두고 내용을 뺀다."""
        return [
            {**b, "content": UNSENT} if b.get("type") == "tool_result" else b
            for b in blocks
            if b.get("type") == "tool_result" or str(b.get("text")).lstrip().startswith("<system-reminder>")
        ]

    def forget(self, out):
        """답하지 않은 카드 앞의 말을 AI의 말이 나올 때까지 거슬러 뺀다."""
        for n in range(len(out) - 1, -1, -1):
            if out[n].get("role") == "assistant":
                break
            if out[n].get("role") != "user":
                continue
            content = out[n]["content"]
            kept = self.notes([{"type": "text", "text": content}] if isinstance(content, str) else content)
            if kept:
                out[n] = {**out[n], "content": kept}
            else:
                del out[n]

    def without(self, value):
        if isinstance(value, str):
            for line in self.said:
                value = value.replace(line, "")
            for text in self.dropped:
                value = re.sub(rf"(?m)^[ \t]*{re.escape(text)}[ \t]*$", "", value) if text else value
                if len(text) > 9:  # 짧은 말은 다른 글의 일부일 수 있다
                    value = value.replace(text, "")
            return value
        if isinstance(value, list):
            return [self.without(v) for v in value]
        return {k: self.without(v) for k, v in value.items()} if isinstance(value, dict) else value

    def waiting(self, left):
        """카드의 답을 기다린다. 답이 나면 참이고, 앱이 끊거나 그 말을 보내지 않기로 하면 거짓이다."""
        turn = self.round
        while self.sent is not turn and self.round is turn and self.typed != STOPPED and not left():
            time.sleep(0.1)
        return self.sent is turn


def message(model, blocks):
    """AI의 답과 같은 꼴."""
    return {
        "id": "msg_" + secrets.token_hex(12),
        "type": "message",
        "role": "assistant",
        "model": model,
        "content": blocks,
        "stop_reason": "tool_use" if blocks[-1]["type"] == "tool_use" else "end_turn",
        "stop_sequence": None,
        "usage": {"input_tokens": 0, "output_tokens": 0},
    }


def stream(made):
    """같은 답을 흘려보내는 꼴(SSE)로."""
    parts = [{"type": "message_start", "message": {**made, "content": [], "stop_reason": None}}]
    for n, block in enumerate(made["content"]):
        if block["type"] == "tool_use":
            empty = {"input": {}}
            delta = {"type": "input_json_delta", "partial_json": json.dumps(block["input"], ensure_ascii=False)}
        else:
            empty, delta = {"text": ""}, {"type": "text_delta", "text": block["text"]}
        parts += [
            {"type": "content_block_start", "index": n, "content_block": {**block, **empty}},
            {"type": "content_block_delta", "index": n, "delta": delta},
            {"type": "content_block_stop", "index": n},
        ]
    parts += [
        {
            "type": "message_delta",
            "delta": {"stop_reason": made["stop_reason"], "stop_sequence": None},
            "usage": {"output_tokens": 0},
        },
        {"type": "message_stop"},
    ]
    return "".join(f"event: {p['type']}\ndata: {json.dumps(p, ensure_ascii=False)}\n\n" for p in parts).encode()
