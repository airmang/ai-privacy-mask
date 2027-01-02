"""성을 떼고 한 글자로 부른 이름('솔이가', '솔아', '1조: 솔')을 자리마다 가린다.

한 글자는 낱말일 때가 더 많아 글자만 알아서는 가릴 수 없다. 자리마다 모델이 본 확률에 그 자리의 꼴을 더해 정하고,
이름표에는 누구를 부른 말인지를 적는다. 무엇을 가릴지는 줄과 부를 수 있는 사람으로 정해져, 교사가 친 말이든 도구가
돌려준 글이든 같은 줄은 같게 가려진다."""

from functools import lru_cache
from math import log
import re

import ner

# 앞에 한글이 없고, 뒤가 사람을 부르거나 가리키는 말로 끝나는 한 글자. '윤 선생님'과 '윤 학생'의 윤은 성일 때가 많아
# 성을 보는 규칙에 맡긴다. nick은 '솔이가'처럼 받침 있는 이름에 붙여 부르는 '이'다. '산이 높다'의 '이'와 달리 뒤에
# 조사가 또 온다
# '정 문 공 사'처럼 한 글자씩 띄어 적은 말은 붙여 읽는 규칙에 맡긴다
# 조사는 받침에 맞는 것만 본다. '사과'의 과, '문가'의 가까지 조사로 보면 되돌릴 때 받침에 맞추느라 낱말이 바뀐다
OPEN = "".join(map(chr, range(ord("가"), ord("힣") + 1, 28)))
EITHER = "도|의|한테서?|에게서?|께|네|만|하고|까지|부터|처럼|보다|이다|입니다"
CLOSED_TAIL = f"이|은|을|과|이랑|아|이라고|이나|이며|이고|이에요|으로|{EITHER}"
OPEN_TAIL = f"가|는|를|와|랑|야|라고|나|며|고|예요|로|{EITHER}"
CALLING = "입니다|이다|이에요|예요|가|는|를|와|랑|도|의|한테|에게|께|네|만|야|라고|나|부터|까지|처럼|보다|하고"
FAMILY = "엄마|아빠|어머니|아버지|어머님|아버님|보호자|학부모|할머니|할아버지"
TITLES = "쌤|학생|선생|교사|담임|교감|교장|부장|주무관|강사|코치"
SPOT = re.compile(
    r"(?<![가-힣])(?:(?<!(?<![가-힣])[가-힣] [가-힣] )|(?=[가-힣]{2}))(?![가-힣] [가-힣] [가-힣](?![가-힣]))"
    rf"(?![가-힣][ \u00a0]?(?:{TITLES}))"
    rf"(?:[{OPEN}](?=(?:(?:{OPEN_TAIL})[은는도만의]?)?(?![가-힣]))"
    rf"|[가-힣](?=(?P<nick>이(?:(?= ?(?:{FAMILY}))"
    rf"|(?=(?:{CALLING})(?![가-힣]{{2}}))(?=(?:(?:{OPEN_TAIL})[은는도만의]?)?(?![가-힣])))))"
    rf"|(?![{OPEN}])[가-힣](?=(?:(?:{CLOSED_TAIL})[은는도만의]?)?(?![가-힣])))"
)
BEFORE = re.compile(r"([가-힣]+|[A-Za-z0-9]+|[^\s가-힣A-Za-z0-9])( *)$")
# 이름 앞에는 잘 오지 않고 낱말을 꾸미는 말. 문법에서 닫힌 갈래다
MODIFIERS = {"이", "그", "저", "한", "두", "세", "네", "각", "첫", "지난", "다음", "이번", "몇", "어느", "어떤", "새"}
# 목록의 사이. '솔, 별이', '김민준·솔'
BETWEEN = re.compile(r"([,，、·/&→]|\s-\s)")
ITEM = re.compile(r"[^:：|│\t()\[\]“”\"]+")
RULED = re.compile(r"[\s|:\-─┼│+]*")  # 표의 가로줄

# 자리의 꼴마다 더하는 값. aegis/package/benchmark/one_letter_fit.py가 지어낸 시험 글로 맞춘다.
# '글'은 앞뒤 줄까지 함께 읽을 때, '줄'은 그 줄만 볼 때다
WEIGHTS: dict[str, dict[str, float]] = {
    "글": {
        "모음": 1.22,
        "목록": 1.31,
        "목록의 사람": -0.64,
        "부름": 1.43,
        "부름낱말": 1.5,
        "부름비슷": -1.19,
        "아": 0.56,
        "앞:ㄴㄹ": 0.22,
        "앞:꾸밈": 0.03,
        "앞:는": 0.64,
        "앞:말": 0.33,
        "앞:부호": -0.21,
        "앞:수": -0.72,
        "앞:조사": -0.45,
        "앞:처음": 1.25,
        "열": -0.96,
        "열의 사람": 3.83,
        "이": -0.4,
        "조사": -1.24,
        "함께 읽은 확률": 0.41,
        "홀로": -0.78,
        "확률": 0.15,
    },
    "줄": {
        "모음": 0.43,
        "목록": 0.47,
        "목록의 사람": -0.88,
        "부름": 1.77,
        "부름낱말": 1.82,
        "부름비슷": -1.13,
        "아": 0.48,
        "앞:ㄴㄹ": -0.27,
        "앞:꾸밈": -0.25,
        "앞:는": 0.32,
        "앞:말": 0.18,
        "앞:부호": -0.0,
        "앞:수": 0.05,
        "앞:조사": -0.43,
        "앞:처음": 1.34,
        "이": -0.72,
        "조사": -1.5,
        "홀로": -0.22,
        "확률": 0.43,
    },
}
KNOWN, UNKNOWN = -0.6, 1.0  # 부를 수 있는 학생을 알 때와 모를 때, 값이 이보다 크면 이름으로 본다
CALLED_SURE = 0.6  # 교사가 친 말에서는 모델의 확률도 이만큼은 되어야 한다
# 좁은 칸에서 '윤<br>하<br>늘'로 갈린 한 이름
STACKED = re.compile(r"(?<![가-힣])[가-힣](?:<br>[가-힣]){2,}(?![가-힣])")


def _logit(chance: float) -> float:
    chance = min(max(chance, 1e-4), 1 - 1e-4)
    return log(chance / (1 - chance))


@lru_cache(20000)
def _noun(word: str) -> bool:
    from privacy import _nouns

    return f"\n{word}\n" in _nouns()


def _loose(m) -> bool:
    """'주이가'처럼 받침 없는 글자에 '이'를 붙인 꼴. 그렇게 부를 학생을 알 때만 이름으로 본다. '사이가'처럼 낱말이면 보지 않는다."""
    return bool(m["nick"]) and m[0] != "이" and m[0] in OPEN


def _shape(m) -> str:
    closed = (ord(m[0]) - 0xAC00) % 28
    tail = re.match("[가-힣]*", m.string[m.end() : m.end() + 20])[0]
    if m["nick"] and (closed or _loose(m)):
        # '별이랑', '별이라고'는 낱말에도 붙는 말이고, '별이가', '별이는'은 그렇지 않다. '길이가'는 다른 낱말이다
        if re.match("이(?:랑|네|야|라고|나)", tail):
            return "부름비슷"
        return "부름낱말" if _noun(m[0] + "이") else "부름"
    if not tail:
        return "홀로"
    return {"아": "아", "이": "이"}.get(tail, "조사") if closed else "모음"


def _before(text: str) -> str:
    """바로 앞말의 갈래. '떠오른 해', '두 권'처럼 앞말이 꾸미면 낱말이다."""
    if not (m := BEFORE.search(text)):
        return "앞:처음"
    word, space = m.groups()
    if word.isdigit():
        return "앞:수"
    if not re.match("[가-힣]", word) or not space:
        return "앞:부호"
    if word in MODIFIERS:
        return "앞:꾸밈"
    if word[-1] in "는은":
        return "앞:는"
    if (ord(word[-1]) - 0xAC00) % 28 in (4, 8) or word[-1] == "던":  # 받침 ㄴ, ㄹ
        return "앞:ㄴㄹ"
    return "앞:조사" if word[-1] in "을를이가에서와과도로고며면" else "앞:말"


def _person(word: str, at: int, chances, people) -> float | None:
    """목록이나 열의 다른 말이 사람 이름으로 보이는 정도."""
    word, bare = word.strip(" .*※\r"), re.sub(r"\(.*?\)", "", word).strip(" .*※\r")
    if not bare:
        return None
    # 한 글자는 '새'처럼 낱말만 늘어선 열일 수 있어 모델이 본 대로 둔다
    if len(bare.removesuffix("이")) > 1 and (bare in people or bare.removesuffix("이") in people):
        return 1.0
    if not re.fullmatch("[가-힣]{1,4}", bare):
        return 0.0
    return float(sum(chances[at : at + len(bare)])) / len(bare)


def _means(values: list) -> list[float | None]:
    """자리마다, 그 자리를 뺀 나머지의 평균."""
    known = [v for v in values if v is not None]
    total, count = sum(known), len(known)
    out = []
    for value in values:
        own, n = (0.0, count) if value is None else (value, count - 1)
        out.append(min(max((total - own) / n, 0.0), 1.0) if n else None)
    return out


def _listed(line: str, chances, people) -> dict[int, float]:
    """쉼표나 가운뎃점으로 늘어놓은 말마다, 함께 놓인 말이 사람인 정도."""
    out = {}
    if not BETWEEN.search(line):
        return out
    for part in ITEM.finditer(line):
        items, at = [], part.start()
        for n, item in enumerate(BETWEEN.split(part[0])):
            if n % 2 == 0:
                items.append((at + len(item) - len(item.lstrip()), item.strip()))
            at += len(item)
        if len(items) > 1:
            means = _means([_person(item, at, chances, people) for at, item in items])
            for (at, item), mean in zip(items, means):
                if mean is not None and re.fullmatch(r"[가-힣]이?\.?", item):
                    out[at] = mean
    return out


def _columns(lines: list[str], chances: list, people) -> dict[tuple[int, int], float]:
    """이어진 줄이 같은 수의 칸으로 나뉘면, 칸마다 같은 열의 다른 칸이 사람인 정도. {(몇째 줄, 자리): 정도}"""
    columns, last, block = {}, None, 0
    for n, line in enumerate(lines):
        by = next((c for c in "|│\t" if c in line), None)
        if not by and re.fullmatch(r"[^,.!?]{0,20}(?:,[^,.!?]{0,20}){2,}", line):
            by = ","
        if RULED.fullmatch(line) and line.strip():
            continue
        if (key := by and (by, line.count(by))) != last:
            block, last = block + 1, key
        at = 0
        for c, cell in enumerate(line.split(by) if by else ()):
            columns.setdefault((block, c), []).append((n, at + len(cell) - len(cell.lstrip()), cell.strip()))
            at += len(cell) + 1
    out = {}
    for cells in columns.values():
        if len(cells) > 1 and any(len(re.sub("[^가-힣]", "", cell)) <= 8 and SPOT.search(cell) for *_, cell in cells):
            means = _means([_person(cell, at, chances[n], people) for n, at, cell in cells])
            for (n, at, cell), mean in zip(cells, means):
                if mean is not None and len(re.sub("[^가-힣]", "", cell)) <= 8:
                    out |= {(n, at + m.start()): mean for m in SPOT.finditer(cell)}
    return out


def _parts(m, alone: float, listed: float | None, whole=None, column: float | None = None) -> dict[str, float]:
    """저울에 올릴 값들. alone은 줄만 따로 읽은 확률이고 whole은 앞뒤 글과 함께 읽은 확률들이다."""
    out = {
        "확률": _logit(alone),
        _shape(m): 1.0,
        _before(m.string[max(0, m.start() - 40) : m.start()]): 1.0,
    }
    if listed is not None:
        out |= {"목록": 1.0, "목록의 사람": listed}
    if whole is not None:
        out["함께 읽은 확률"] = _logit(whole[m.start()])
        if column is not None:
            out |= {"열": 1.0, "열의 사람": column}
    return out


def _weigh(parts: dict[str, float]) -> float:
    weights = WEIGHTS["글" if "함께 읽은 확률" in parts else "줄"]
    return sum(value * weights.get(name, 0.0) for name, value in parts.items())


@lru_cache(20000)
def _alone(line: str) -> tuple[float, ...]:
    return tuple(ner.Names([line], [0]).chances.tolist())


def _spots(line: str, letters, known):
    """줄에서 letters에 든 글자가 홀로 선 자리. known은 그렇게 부를 사람을 아는 글자다."""
    return [
        m
        for m in SPOT.finditer(line)
        if m[0] in letters and not (_loose(m) and (m[0] not in known or _noun(m[0] + "이")))
    ]


def spots(line: str, letters, people=(), known=(), settled=lambda spot, letter: None):
    """줄만 보고, letters에 든 글자가 홀로 선 자리마다 (자리, 글자, 이름인지). settled가 이미 정했다고 하면 그대로 따르고 다시 재지 않는다."""
    found = [(m, settled(m.start(), m[0])) for m in _spots(line, letters, known)]
    if any(said is None for _, said in found):
        chances = _alone(line)
        listed = _listed(line, chances, people)
    for m, said in found:
        if said is None:
            value = _weigh(_parts(m, chances[m.start()], listed.get(m.start())))
            said = value > (KNOWN if m[0] in known else UNKNOWN)
        yield m.start(), m[0], said


def read(lines: list[str], chances: list, letters, people=(), known=None, used=()):
    """앞뒤 줄과 함께 읽은 글에서 자리마다 (몇째 줄, 자리, 글자, 저울에 올릴 값들).

    known을 주면 이름이 될 수 있는 글자만 본다. 줄만 읽은 확률이 어떻든 답이 같은 자리는 모델에 다시 읽히지 않는다.
    used는 이미 이름표에 있어 자리마다 정해야 하는 글자다."""
    columns, spots, able = _columns(lines, chances, people), [], {*used}
    for n, line in enumerate(lines):
        if not (found := _spots(line, letters, known or ())):
            continue
        listed = _listed(line, chances[n], people)
        for m in found:
            at = m.start()
            column = columns.get((n, at))
            if known is None or m[0] in known or chances[n][at] >= 0.01 or (column or 0) >= 0.3:
                sure = False
                if known is not None:
                    enough = KNOWN if m[0] in known else UNKNOWN
                    best, worst = (_weigh(_parts(m, p, listed.get(at), chances[n], column)) for p in (1.0, 0.0))
                    if best > enough:
                        able.add(m[0])
                    sure = (best > enough) == (worst > enough)  # 줄만 따로 읽어도 달라지지 않는다
                spots.append((n, m, listed.get(at), column, sure))
    spots = [spot for spot in spots if spot[1][0] in able or known is None]
    if len(lines) > 1:
        ner.ahead(_alone, dict.fromkeys(lines[n] for n, *_, sure in spots if not sure))
    for n, m, listed, column, sure in spots:
        # 한 줄뿐인 글은 함께 읽은 것이 줄만 읽은 것이다
        alone = 1.0 if sure else (_alone(lines[n]) if len(lines) > 1 else chances[n])[m.start()]
        yield n, m.start(), m[0], _parts(m, alone, listed, chances[n], column)


def find(book, names, said=(), others=(), listed=(), new: bool = True, titles=()) -> None:
    """이번 글에서 한 글자로 부른 이름을 자리마다 정해 이름표에 적는다. 가리기와 검사는 모두 여기서 정한 것을 읽는다(Book.calls).

    names는 새 글을 읽은 것이고, said는 앞에서 살핀 글이라 아는 글자만 본다. listed는 명단의 학생이다. new가
    아니면 이미 아는 학생만 본다. titles는 자료 이름에서 이름이 아니라고 한 말이라, 그 끝 글자로 부른 학생까지 풀지 않는다."""
    from privacy import PERSON, _cells, _surname, parted, split_names

    called = lambda name: re.fullmatch("[가-힣]{2,3}", name) and len(name) - (_surname(name) or 1) == 1
    known = {}  # 글자마다 그렇게 부를 수 있는 학생. 이 일, 명단, 다른 대화의 순서로 모은다
    for name in [
        *(p["real"] for p in book._people()),
        *listed,
        *(p["real"] for other in others for p in other._people()),
    ]:
        if called(name) and name not in book.keep and name[-1] not in book.keep:
            known.setdefault(name[-1], {})[name] = None
    kept = {*book.keep, *(name[-1] for name in book.keep if called(name) and name not in titles)} - {*known}
    surnames = {p["real"][0] for p in book.pairs if p["kind"] in PERSON and len(p["real"]) > 1}
    people = book.people() | {*known} | {*listed} | {name[_surname(name) or 1 :] for name in listed}
    letters = {m[0] for m in SPOT.finditer(names.text[: names.read])} - kept
    if not new:
        letters &= {*known, *book._spots}
    # 표에서 이은 줄과, 파일에서 따로 바꾸는 칸
    lines, chances, at = names.text[: names.read].split("\n"), [], 0
    for line in lines:
        chances.append(names.chances[at : at + len(line)])
        at += len(line) + 1
    starts, met, rule = {}, set(), book._mask()
    # 성과 이름을 두 칸에 나눠 적은 표의 성은 이름표가 따로 본다
    split, apart = {}, set()
    for at, value, grid, _ in names.cells:
        begin = names.text.rfind("\n", 0, at) + 1
        starts.setdefault(begin, []).append((at, value))
        if id(grid) not in split:
            split[id(grid)] = {last for last, _ in split_names(grid).values()}
        if split[id(grid)] and value in {*split[id(grid)], "성"}:
            end = names.text.find("\n", at)
            key, places = _cells(names.text[begin : end if end >= 0 else None])
            apart.add((key, places[at - begin]))
    marked = lambda line: "[" in line and any(m[0] in book._fake for m in re.finditer(r"\[[^\[\]]+\]", line))

    @lru_cache(1)
    def ruled(line):
        return {n for m in rule.finditer(line) for n in range(*m.span())} if rule else ()

    @lru_cache(1)
    def alone(line):
        """줄에 홀로 적힌 말. 파일 이름('자료/표.csv')이면 폴더와 확장자를 뗀다."""
        stem, ext = parted(line.strip().rsplit("/", 1)[-1])
        return stem if ext else line.strip()

    typed = names.typed()

    def named(line, at, spot, letter, value, called_so):
        """이름으로 볼지와, 볼 수 있는 자리인지."""
        if any(m.start() <= spot < m.end() for m in STACKED.finditer(line)):
            return False
        if letter in known:
            return value > KNOWN
        # 짧은 말이 가명이 되면 일이 끊기므로, 교사가 친 말은 모델의 확률도 본다
        # 앞에서 이미 이름으로 가린 글자는 짧은 말에서도 이름이다
        sure = names.chances[at] >= CALLED_SURE or letter in book._spots or letter in book._real
        if value <= UNKNOWN or not sure and any(a <= at < b for a, b in typed):
            return False
        # 이미 다른 이름으로 가리는 글자와, '출제는 나 도재희'의 '나'처럼 온전한 이름 바로 앞에 띄어 적은 글자, 줄이나
        # 파일 이름('자료/표.csv')에 홀로 적힌 글자. 이 글에 나온 사람의 성이면 '솔이가'처럼 부른 꼴이 아닌 한 누구를 가리키는지 몰라 두고 간다
        return not (
            alone(line) == letter
            or letter in book._real
            and not called_so
            or letter in surnames
            and not called_so
            or spot in ruled(line)
            or line[spot + 1 : spot + 2] == " "
            and spot + 2 in ruled(line)
        )

    begin, at = [], 0
    for line in lines:
        begin.append(at)
        at += len(line) + 1
    heard: dict[tuple[str, str], dict[int, bool | str]] = {}
    for n, spot, letter, parts in read(lines, chances, letters, people, known, book._spots):
        line = lines[n]
        if marked(line):
            continue
        if apart and ((where := _cells(line))[0], where[1][spot]) in apart:
            book.hear(line, {spot: False})
            continue
        is_name = named(
            line, begin[n] + spot, spot, letter, _weigh(parts), any(name.startswith("부름") for name in parts)
        )
        if is_name:
            met.add(letter)
        # 표의 칸은 칸만 따로 바꾸기도 한다
        for piece, at in [
            (line, spot),
            *(
                (value, begin[n] + spot - at)
                for at, value in starts.get(begin[n], ())
                if 0 <= begin[n] + spot - at < len(value) and "\n" not in value
            ),
        ]:
            seen = heard.setdefault((letter, piece), {})
            seen[at] = seen.get(at) is True or is_name
    for text in [*said, *filter(marked, lines)]:
        for line in text.split("\n"):
            for _, letter, is_name in spots(book.shown(line)[0], known, people, known):
                if is_name:
                    met.add(letter)
    for letter in sorted(met):
        for name in known.get(letter, ()):
            book.add(name, "이름")
        book.call(letter, known.get(letter, ()))
    # 이번에 부르지 않았어도, 그렇게 부를 수 있는 사람이 늘었으면 앞의 표시를 그대로 쓰지 않는다
    for letter in sorted({*book._spots} - met):
        if len(known.get(letter, ())) > 1:
            book.call(letter, known[letter])
    for (letter, piece), named_at in heard.items():
        if letter in book._spots:
            book.hear(piece, {at: is_name or book.callers(letter) for at, is_name in named_at.items()})
    # 다시 살피지 않는 글에서 가려 나가는 자리도 적어 둔다. 뒤에 다른 글과 함께 읽고 이름이 아니라고 보아도 풀지 않는다
    for text in said:
        for line in text.split("\n"):
            if hidden := {spot: True for spot in book.calls(line)}:
                book.hear(line, hidden)
