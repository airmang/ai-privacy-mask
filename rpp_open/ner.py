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
SIZE, STEP = 256, 192  # 한 번에 보는 토큰 수와 옮겨 가는 폭. 겹친 만큼 두 번 재므로 앞뒤 문맥이 될 만큼만 겹친다


@lru_cache(1)
def _model():
    import onnxruntime
    from tokenizers import Tokenizer
    tokenizer = Tokenizer.from_file(str(HERE / "tokenizer.json"))
    tokenizer.no_truncation()
    options = onnxruntime.SessionOptions()
    options.intra_op_num_threads = 1  # 작은 모델이라 한 토막을 여럿이 나누기보다 토막마다 하나씩 맡기는 쪽이 빠르다
    return tokenizer, onnxruntime.InferenceSession(str(HERE / "model.onnx"), options, providers=["CPUExecutionProvider"])


@lru_cache(1)
def _hands() -> ThreadPoolExecutor:
    return ThreadPoolExecutor(min(8, os.cpu_count() or 1))


@lru_cache(2048)
def _look(ids: tuple[int, ...]) -> tuple[numpy.ndarray, numpy.ndarray]:
    """글 토막마다 이름의 첫 글자일 확률과 이어지는 글자일 확률. AI는 같은 자료를 여러 번 읽으므로 한 번 본 토막은 다시 재지 않는다."""
    part = numpy.array([ids])
    out = _model()[1].run(None, {"input_ids": part, "attention_mask": numpy.ones_like(part)})[0][0][1:-1]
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


class Names:
    def __init__(self, texts: list[str], sources: list | None = None):
        """sources는 글마다 어느 자료에서 왔는지다. 주면 자료마다 따로 읽는다. 함께 넣은 다른 글에 따라 읽는 창과 문맥이 달라지지 않는다."""
        self.text = "\n".join(texts)
        self.chances = numpy.full(len(self.text), -1.0)
        self.seen = {}  # 말마다 한 번 본 chance. 표에는 같은 이름이 줄마다 나온다
        self.starts = set()  # 이름이 새로 시작하는 자리. '김민준 김 솔'을 나눈다
        self.groups, self.mine, at = {}, None, 0
        self.place = numpy.zeros(len(self.text) + 1, int)  # 자리마다 몇째 자료인지
        for text, source in zip(texts, sources or [None] * len(texts)):
            self.groups.setdefault(source, []).append((at, text))
            self.place[at:at + len(text) + 1] = list(self.groups).index(source)
            at += len(text) + 1
        for group in self.groups.values():
            self._read(group)
        self.chances[self.chances < 0] = BLIND
        self.chances[[c.isspace() for c in self.text]] = 0

    def _read(self, group: list[tuple[int, str]]) -> None:
        """한 자료의 글을 이어 읽고, 확률을 글마다 제자리에 적는다."""
        places = numpy.concatenate([numpy.arange(at, at + len(text) + 1) for at, text in group])  # 이어 붙인 글의 자리 → 전체 글의 자리
        tokenizer, _ = _model()
        text = "".join(" " if c > "\x7f" and unicodedata.category(c)[0] == "S" else c for c in "\n".join(text for _, text in group))  # '◦설탕을'처럼 글머리 기호가 붙으면 낱말을 통째로 읽지 못한다
        code = tokenizer.encode(text, add_special_tokens=False)
        ids, offsets = code.ids, code.offsets
        unknown, first, last = tokenizer.token_to_id("[UNK]"), tokenizer.token_to_id("[CLS]"), tokenizer.token_to_id("[SEP]")
        starts = range(0, max(1, len(ids) - (SIZE - STEP)), STEP) if ids else ()
        parts = [ids[start:start + SIZE] for start in starts]
        for start, part, (begins, insides) in zip(starts, parts, _looks([(first, *part, last) for part in parts])):
            edge = (SIZE - STEP) // 2  # 겹쳐 본 자리는 앞뒤 글이 더 보이는 쪽을 쓴다. 잘린 가장자리에서는 아무 말이나 이름으로 보기 쉽다
            for n, (token, (a, b), begin, inside) in enumerate(zip(part, offsets[start:start + SIZE], begins, insides)):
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

    def recall(self, text: str) -> None:
        """모델에 묻지 않고 글만 더한다. 아는 이름을 부른 꼴이 있는지 볼 때 쓴다."""
        self.text += "\n" + text
        self.chances = numpy.append(self.chances, numpy.zeros(len(text) + 1))
        self.__dict__.pop("word_starts", None)
        self.seen = {}

    def only(self, source) -> "Names":
        """한 자료 안에서만 chance를 보는 사본."""
        import copy
        one = copy.copy(self)
        one.mine, one.seen = [], {}
        for at, text in self.groups[source]:  # 이어진 줄은 한 덩이로 둔다
            start = one.mine.pop()[0] if one.mine and one.mine[-1][1] + 1 == at else at
            one.mine.append((start, at + len(text)))
        return one

    def chance(self, word: str) -> float:
        """이 말이 나온 자리 가운데 가장 이름 같은 곳의 확률."""
        if word not in self.seen:
            self.seen[word] = max((float(self.chances[at:at + len(word)].max()) for at in self._spots(word)
                                   if self.mine is None or any(a <= at < b for a, b in self.mine)), default=0.0)
        return self.seen[word]

    def _spots(self, word: str):
        at = self.text.find(word) if word else -1
        while at >= 0:
            yield at
            at = self.text.find(word, at + 1)

    def mostly(self, word: str, at: int, sure: float, after: str) -> bool:
        """at에 있는 이 말이 같은 자료에서 온전한 낱말로 나온 자리(뒤에 after가 오는 자리)의 절반 넘게 이름으로 보는지. 그런 자리가 없으면 견줄 것이 없으니 모델이 본 대로 둔다."""
        spots = [s for s in self._spots(word) if self.place[s] == self.place[at] and not re.match("[가-힣A-Za-z]", self.text[s - 1:s]) and re.compile(after).match(self.text, s + len(word))]
        return sum(self.chances[a:a + len(word)][[c != " " for c in word]].min() >= sure for a in spots) * 2 >= len(spots)

    def found(self, sure: float, known: list[tuple[int, int]]) -> list[tuple[int, int]]:
        """처음부터 끝까지 이름으로 본 말. '제이미 리'처럼 띄어 쓴 이름은 한 덩이로 준다. known은 이미 아는 자리라 뺀다."""
        marks = bytearray("".join(" " if c == " " else "0" if p < sure or not c.isalpha() else "2" if i in self.starts else "1" for i, (c, p) in enumerate(zip(self.text, self.chances))), "ascii")
        for a, b in known:
            marks[a:b] = b"0" * (b - a)
        return [m.span() for m in re.finditer(rb"[12]1*(?: 1+)*", marks)]
