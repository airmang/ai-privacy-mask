"""글의 자리마다 사람 이름일 확률을 PC 안에서 잰다. 모델은 names/README.md에 적었다."""

from collections import deque
from concurrent.futures import ThreadPoolExecutor
from functools import cached_property, lru_cache
import os
from pathlib import Path
import re
import unicodedata

import numpy

HERE = Path(__file__).parent / "names"
BEGIN, INSIDE = 31, 32  # B-NAME, I-NAME
BLIND = 0.5  # 모델이 읽지 못한 글자는 이름인지 모른다
LATIN = dict(zip("đĐıøØłŁ", "dDioOlL"))  # NFD로 풀리지 않는 로마자
# '결 석 신 고 서'처럼 한 글자씩 띄어 쓴 짧은 말
LOOSE = re.compile("(?<![가-힣])[가-힣](?:[ \u00a0]{1,3}[가-힣]){2,11}(?![ \u00a0]{0,3}[가-힣])")
SIZE, STEP = 256, 192  # 한 번에 보는 토큰 수와 옮겨 가는 폭. 겹친 만큼 두 번 재므로 앞뒤 문맥이 될 만큼만 겹친다


# 255 넷과 127 넷을 곱해 더하는 아주 작은 모델. _model이 정수 곱의 답을 맞춰 보는 데 쓴다
_PROBE = (
    b'\x08\x08:X\n\x18\n\x01x\n\x01w\x12\x01y"\rMatMulInteger\x12\x01g*\x0f\x08\x04\x08\x01\x10\x03B\x01wJ\x04\x7f\x7f\x7f\x7fZ\x13\n\x01x\x12\x0e'
    b"\n\x0c\x08\x02\x12\x08\n\x02\x08\x01\n\x02\x08\x04b\x13\n\x01y\x12\x0e\n\x0c\x08\x06\x12\x08\n\x02\x08\x01\n\x02\x08\x01B\x04\n\x00\x10\r"
)


@lru_cache(1)
def _model():
    os.environ["ORT_DISABLE_TELEMETRY"] = "1"  # 켜지는 순간의 사용 기록까지 막는다. 부르기 전에 적어야 한다
    import onnxruntime
    from tokenizers import Tokenizer

    onnxruntime.disable_telemetry_events()
    tokenizer = Tokenizer.from_file(str(HERE / "tokenizer.json"))
    tokenizer.no_truncation()
    options = onnxruntime.SessionOptions()
    options.intra_op_num_threads = 1  # 작은 모델이라 한 토막을 여럿이 나누기보다 토막마다 하나씩 맡기는 쪽이 빠르다
    # 새 ARM CPU(애플 M4 등)에서만 타는 길. 입력을 다르게 양자화해 답이 달라진다
    options.add_session_config_entry("mlas.disable_kleidiai", "1")
    probe = onnxruntime.InferenceSession(_PROBE, options, providers=["CPUExecutionProvider"])
    if probe.run(None, {"x": numpy.full((1, 4), 255, numpy.uint8)})[0].item() != 4 * 255 * 127:
        # VNNI가 없는 CPU의 빠른 곱은 큰 값에서 답이 잘린다. 조금 느려도 답이 정확한 곱을 쓰게 한다
        options.add_session_config_entry("session.x64quantprecision", "1")
    return tokenizer, onnxruntime.InferenceSession(
        str(HERE / "model.onnx"), options, providers=["CPUExecutionProvider"]
    )


@lru_cache(None)
def _plain(c: str) -> str:
    """모델이 모르는 글자는 받침이나 로마자의 부호를 떼어 읽힌다. '뺍니다'나 'Nguyễn'처럼 모르는 글자가 하나만 있어도 낱말이 통째로 [UNK]가 되어 이름인지 알 수 없다."""
    if c.isascii() or not c.isalpha() or _model()[0].token_to_id("##" + c) is not None:
        return c
    if not "가" <= c <= "힣":
        base = LATIN.get(c, unicodedata.normalize("NFD", c)[0])
        return base if base.isascii() else c
    return chr(ord(c) - (ord(c) - ord("가")) % 28)


@lru_cache(1)
def _hands() -> ThreadPoolExecutor:
    return ThreadPoolExecutor(min(8, os.cpu_count() or 1))


@lru_cache(2048)
def _look(ids: tuple[int, ...]) -> tuple[numpy.ndarray, numpy.ndarray]:
    """글 토막마다 이름의 첫 글자일 확률과 이어지는 글자일 확률. AI는 같은 자료를 여러 번 읽으므로 한 번 본 토막은 다시 재지 않는다."""
    part = numpy.array([ids])
    out = _model()[1].run(None, {"input_ids": part})[0][0][1:-1]
    out = numpy.exp(out - out.max(-1, keepdims=True))
    out /= out.sum(-1, keepdims=True)
    return out[:, BEGIN].copy(), out[:, INSIDE].copy()


def _looks(parts: list[tuple[int, ...]]):
    """토막을 여러 손이 나눠 본다. 긴 자료의 토막을 한꺼번에 맡기면 그 사이 온 짧은 글이 끝까지 기다리므로 조금씩 맡긴다."""
    if len(parts) < 3:
        yield from map(_look, parts)
        return
    ahead = deque()
    for part in parts:
        ahead.append(_hands().submit(_look, part))
        if len(ahead) >= 16:
            yield ahead.popleft().result()
    while ahead:
        yield ahead.popleft().result()


def ahead(read, texts) -> None:
    """짧은 글 여럿을 여러 손이 나눠 미리 읽어 둔다. read는 읽은 것을 기억하는 함수다. 긴 글은 읽으면서 스스로 나눈다."""
    texts = [text for text in texts if len(text) < SIZE]
    if len(texts) > 2:
        for at in range(0, len(texts), 64):  # 그 사이에 온 다른 글이 끝까지 기다리지 않게 조금씩 맡긴다
            list(_hands().map(read, texts[at : at + 64]))


@lru_cache(4096)
def _joined(word: str) -> tuple[float, ...] | None:
    """한 글자씩 띄어 쓴 말을 붙여 읽힌 확률. 어떻게 읽어도 이름이 없는 제목이면 None이다."""
    from privacy import SPACED_SURE, _looks_name

    whole = Names([word]).chances
    if whole.max() > 0.05:
        return tuple(whole)
    # '상장김민준'처럼 제목에 붙은 이름은 묻힐 때가 있어, 성으로 시작하는 석 자마다 떼어 읽혀 본다
    for a in range(len(word) - 2 if len(word) > 3 else 0):
        if (
            _looks_name(word[a : a + 3])
            and Names([" ".join(filter(None, (word[:a], word[a : a + 3], word[a + 3 :])))])
            .chances[a + bool(a) :][:3]
            .min()
            >= SPACED_SURE
        ):
            return tuple(whole)
    return None


class Names:
    def __init__(self, texts: list[str], sources: list | None = None):
        """sources는 글마다 어느 자료에서 왔는지다. 주면 자료마다 따로 읽는다. 함께 넣은 다른 글에 따라 읽는 창과 문맥이 달라지지 않는다."""
        self.text = "\n".join(texts)
        self.chances = numpy.full(len(self.text), -1.0)
        self.seen = {}  # 말마다 한 번 본 chance. 표에는 같은 이름이 줄마다 나온다
        self.pairs = {}  # 이웃한 두 글자마다 나온 자리. only의 사본도 함께 쓴다
        self.people = {}  # 말마다 이 글에서 사람을 부르는 말인지. privacy._person_somewhere가 적는다
        self.cells = []  # 표의 칸마다 (시작 자리, 표, 몇째 열). privacy.find가 적는다
        self.places = []  # 표에서 읽은 지명. privacy.find가 적는다
        self.starts = set()  # 이름이 새로 시작하는 자리. '김민준 김 솔'을 나눈다
        self.groups, self.mine, self.parts, at = {}, None, {}, 0  # parts는 자료마다 only가 본 자리
        self.place = numpy.zeros(len(self.text) + 1, int)  # 자리마다 몇째 자료인지
        for text, source in zip(texts, sources or [None] * len(texts)):
            self.groups.setdefault(source, []).append((at, text))
            self.place[at : at + len(text) + 1] = list(self.groups).index(source)
            at += len(text) + 1
        for group in self.groups.values():
            self._read(group)
        runs = list(LOOSE.finditer(self.text))
        # 글을 통째로 띄어 적은 자료는 제목이 아니고, 토막마다 다시 읽히면 오래 걸린다. 모델은 한 글자씩 띄어 쓴 글을 잘
        # 읽지 못해 제목을 이름으로 보곤 한다. 붙여 읽혀 다시 본다
        for run in runs if len(runs) <= 100 else ():
            spots = [at for at in range(*run.span()) if self.text[at] not in " \u00a0"]
            joined = _joined("".join(self.text[at] for at in spots))
            if joined is None:
                self.chances[spots] = 0
            elif len(spots) == 3:  # 더 길면 어디까지가 이름인지 알 수 없어 띄어 읽은 대로 둔다
                self.chances[spots] = numpy.maximum(self.chances[spots], joined)
        self.chances[self.chances < 0] = BLIND
        self.chances[[c.isspace() for c in self.text]] = 0
        self.read = len(self.text)  # 여기까지 모델이 읽었다. 뒤는 recall로 더한 글이다

    def typed(self) -> list[tuple[int, int]]:
        """교사가 친 말의 자리. 입력창에 친 말과 파일 이름이다. '빈 원안지'가 이름이 되면 양식을 부르지 못한다."""
        return [
            (at, at + len(text))
            for source, group in self.groups.items()
            if isinstance(source, int) or str(source).startswith("말")
            for at, text in (group[:1] if isinstance(source, int) else group)
        ]

    def _read(self, group: list[tuple[int, str]]) -> None:
        """한 자료의 글을 이어 읽고, 확률을 글마다 제자리에 적는다."""
        # 이어 붙인 글의 자리 → 전체 글의 자리
        places = numpy.concatenate([numpy.arange(at, at + len(text) + 1) for at, text in group])
        tokenizer, _ = _model()
        # '◦설탕을'처럼 글머리 기호가 붙으면 낱말을 통째로 읽지 못한다
        text = "".join(
            " " if c > "\x7f" and unicodedata.category(c)[0] == "S" else _plain(c)
            for c in "\n".join(text for _, text in group)
        )
        code = tokenizer.encode(text, add_special_tokens=False)
        ids, offsets = code.ids, code.offsets
        unknown, first, last = (
            tokenizer.token_to_id("[UNK]"),
            tokenizer.token_to_id("[CLS]"),
            tokenizer.token_to_id("[SEP]"),
        )
        starts = range(0, max(1, len(ids) - (SIZE - STEP)), STEP) if ids else ()
        parts = [ids[start : start + SIZE] for start in starts]
        for start, part, (begins, insides) in zip(starts, parts, _looks([(first, *part, last) for part in parts])):
            # 겹쳐 본 자리는 앞뒤 글이 더 보이는 쪽을 쓴다. 잘린 가장자리에서는 아무 말이나 이름으로 보기 쉽다
            edge = (SIZE - STEP) // 2
            for n, (token, (a, b), begin, inside) in enumerate(
                zip(part, offsets[start : start + SIZE], begins, insides)
            ):
                if start and n < edge or start + SIZE < len(ids) and n >= SIZE - edge:
                    continue
                chance = BLIND if token == unknown else begin + inside
                spots = places[a:b]
                if a < b and chance > self.chances[spots[0]]:
                    self.chances[spots] = chance
                    (self.starts.add if begin > inside else self.starts.discard)(int(spots[0]))

    @cached_property
    def word_starts(self) -> dict[str, list[int]]:
        """앞에 한글이 없는 자리들을 첫 두 글자로 묶는다. 겹치는 자리도 남긴다."""
        starts = {}
        for m in re.finditer(r"(?<![가-힣])(?=(..))", self.text, re.S):
            starts.setdefault(m[1], []).append(m.start())
        return starts

    def recall(self, *texts: str, look: bool = False) -> None:
        """글만 더한다. 아는 이름을 부른 꼴이 있는지 볼 때 쓴다. look이면 모델이 글마다 따로 읽고, 아니면 모델에 묻지 않는다."""
        text = "\n".join(texts)
        self.text += "\n" + text
        self.chances = numpy.append(
            self.chances,
            [0, *Names(texts, range(len(texts))).chances[: len(text)]] if look else numpy.zeros(len(text) + 1),
        )
        self.place = numpy.append(self.place, numpy.full(len(text) + 1, -1))  # 어느 자료의 글도 아니다
        self.__dict__.pop("word_starts", None)
        self.pairs = {}
        self.seen, self.people = {}, {}

    def only(self, source) -> "Names":
        """한 자료 안에서만 chance를 보는 사본."""
        import copy

        one = copy.copy(self)
        if source not in self.parts:
            mine = self.parts[source] = []
            for at, text in self.groups[source]:  # 이어진 줄은 한 덩이로 둔다
                start = mine.pop()[0] if mine and mine[-1][1] + 1 == at else at
                mine.append((start, at + len(text)))
        one.mine, one.seen = self.parts[source], {}
        return one

    def chance(self, word: str) -> float:
        """이 말이 나온 자리 가운데 가장 이름 같은 곳의 확률."""
        if word not in self.seen:
            self.seen[word] = max(
                (
                    float(self.chances[at : at + len(word)].max())
                    for at in self._spots(word)
                    if self.mine is None or any(a <= at < b for a, b in self.mine)
                ),
                default=0.0,
            )
        return self.seen[word]

    def _spots(self, word: str):
        if len(word) > 1:  # 말이 많은 명단에서 말마다 글 전체를 훑지 않는다
            if not self.pairs:
                for at, pair in enumerate(map("".join, zip(self.text, self.text[1:]))):
                    self.pairs.setdefault(pair, []).append(at)
            yield from (at for at in self.pairs.get(word[:2], ()) if self.text.startswith(word, at))
            return
        at = self.text.find(word) if word else -1
        while at >= 0:
            yield at
            at = self.text.find(word, at + 1)

    def mostly(self, word: str, at: int, sure: float, after: str, pick=min) -> bool:
        """at에 있는 이 말이 같은 자료에서 온전한 낱말로 나온 자리(뒤에 after가 오는 자리)의 절반 넘게 이름으로 보는지. 그런 자리가 없으면 견줄 것이 없으니 모델이 본 대로 둔다. pick이 max면 한 글자라도 이름으로 본 자리는 이름으로 센다."""
        spots = [
            s
            for s in self._spots(word)
            if self.place[s] == self.place[at]
            and not re.match("[가-힣A-Za-z]", self.text[s - 1 : s])
            and re.compile(after).match(self.text, s + len(word))
        ]
        return sum(pick(self.chances[a : a + len(word)][[c != " " for c in word]]) >= sure for a in spots) * 2 >= len(
            spots
        )

    def found(self, sure: float, known: list[tuple[int, int]]) -> list[tuple[int, int]]:
        """처음부터 끝까지 이름으로 본 말. '제이미 리'처럼 띄어 쓴 이름은 한 덩이로 준다. known은 이미 아는 자리라 뺀다."""
        marks = bytearray(b"0") * len(self.text)
        for i in numpy.flatnonzero(self.chances >= sure).tolist():
            if self.text[i].isalpha():
                marks[i] = b"21"[i not in self.starts]
        for m in re.finditer(" ", self.text):
            marks[m.start()] = 32
        for a, b in known:
            marks[a:b] = b"0" * (b - a)
        return [m.span() for m in re.finditer(rb"[12]1*(?: 1+)*", marks)]
