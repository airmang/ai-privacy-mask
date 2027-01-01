"""줄바꿈이나 탭에 걸쳐 적힌 번호를 번호가 시작한 줄에 모은다. 찾고 가리는 일은 모은 글로만 하므로, 다른 곳에서는 갈린 번호를 따로 보지 않는다.

줄이 다른 수는 서로 다른 값일 때가 많아, 이어 붙였을 때 하이픈 같은 사이 표시까지 갖춘 번호가 되는 것만 모은다. '010-9473-'
다음 줄에 '2816'이 오면 번호이고, '010' 다음 줄에 '20260001'이 오면 아니다."""

import re

BREAK = re.compile(r"[ \xa0]*(?:\r?\n|\t)[ \xa0\t]*")
CUT = re.compile(r"(?<=[\d)·./~-])[ \xa0]*(?:\r?\n|\t)[ \xa0\t]*(?=[\d()·./~-])")
MARKS = {"br": "\n", "cr": "\n", "lineBreak": "\n", "tab": "\t", "ptab": "\t"}
STATES = {"ins": "넣음", "moveTo": "넣음", "del": "지움", "moveFrom": "지움"}
SKIP = {"pPr", "rPr", "rPh", "endParaRPr", "linesegarray", "instrText", "delInstrText"}
SOLID = re.compile(r"(?<!\d)(?:01[016-9]\d{7,8}|\d{6}[1-8]\d{6})(?!\d)")  # 붙여 적은 휴대전화와 주민번호
TRACKED = re.compile(r"(insert|delete)(Begin|End)")


def _near(text: str, cut: re.Match) -> tuple[int, int]:
    """갈린 자리의 앞줄이 시작하는 곳과 뒷줄이 끝나는 곳. 번호는 짧으므로 멀리 보지 않는다."""
    start, end = max(0, cut.start() - 40), cut.end() + 40
    before, after = text[start : cut.start()], text[cut.end() : end]
    start += max(before.rfind("\n"), before.rfind("\t")) + 1
    return start, cut.end() + min(at if (at := after.find(mark)) >= 0 else len(after) for mark in "\n\t")


def find(text: str, rules) -> list[int] | None:
    """처음으로 갈린 번호의 글자 자리. 갈린 자리는 빼고 준다. 하이픈 뒤에서 두 번 갈린 것까지 본다."""
    cuts = [*CUT.finditer(text)]
    for n, cut in enumerate(cuts):
        for last in range(n, min(n + 2, len(cuts))):
            if last > n and BREAK.search(text, cuts[last - 1].end(), cuts[last].start()):
                break
            start, end = _near(text, cut)[0], _near(text, cuts[last])[1]
            gone = {at for one in cuts[n : last + 1] for at in range(*one.span())}
            kept = [at for at in range(start, end) if at not in gone]
            joined = "".join(text[at] for at in kept)
            for rule in rules:
                for m in rule.finditer(joined):
                    spots = kept[m.start() : m.end()]
                    if spots[0] < cut.start() and spots[-1] >= cuts[last].end():
                        return spots
    return None


def _short(paragraph) -> bool:
    """번호 하나가 될 만큼 수가 없는 문단. 긴 문서에서 글자마다 볼 문단을 줄인다."""
    return len(re.findall(r"\d", "".join(paragraph.itertext()))) < 9


def _spots(paragraph) -> list[tuple]:
    """문단의 글자마다 (글자, 적힌 자리, 그 자리에서 몇 번째, 변경 추적의 상태). 줄바꿈과 탭의 요소는 자리가 None이다."""
    found, state = [], [""]

    def put(node, name, now):
        found.extend((char, (node, name), n, now) for n, char in enumerate(getattr(node, name) or ""))

    def walk(node, now):
        for child in node:
            if not isinstance(child.tag, str):
                continue
            tag = child.tag.rsplit("}", 1)[-1]
            if tag == "p" or tag in SKIP:
                continue
            if tag in MARKS or tag == "ctrl" and (child.get("id") or "").lower() == "tab":
                found.append((MARKS.get(tag, "\t"), None, 0, now or state[0]))
            elif tag in ("t", "delText"):
                put(child, "text", now or state[0])
                for inner in child:
                    name = inner.tag.rsplit("}", 1)[-1] if isinstance(inner.tag, str) else ""
                    if name in MARKS:
                        found.append((MARKS[name], None, 0, now or state[0]))
                    if edge := TRACKED.fullmatch(name):  # 한글은 고친 글의 앞뒤에 표시를 둔다
                        state[0] = {"insert": "넣음", "delete": "지움"}[edge[1]] if edge[2] == "Begin" else ""
                    put(inner, "tail", now or state[0])
            else:
                walk(child, STATES.get(tag, now))

    walk(paragraph, "")
    return found


def gather(paragraph, rules) -> bool:
    """문단의 갈린 번호를 앞줄로 모은다. 줄바꿈은 제자리에 남는다. 모은 것이 있으면 True.
    변경 추적이 든 문단은 옮기면 고친 자취가 어긋나므로 두고, 가릴 때 tracked로 가려낸다."""
    broken = next(paragraph.iter(*(f"{{*}}{name}" for name in (*MARKS, "ctrl"))), None) is not None
    if _short(paragraph) or not broken and not re.search(r"[\n\t]", "".join(paragraph.itertext())):
        return False
    touched = False
    while True:
        view = _spots(paragraph)
        if any(state for *_, state in view) or not (spots := find("".join(char for char, *_ in view), rules)):
            return touched
        first = next(n for n, (a, b) in enumerate(zip(spots, spots[1:]), 1) if b > a + 1)
        moved = "".join(view[n][0] for n in spots[first:])
        node, name = view[spots[first - 1]][1]
        for n in reversed(spots[first:]):
            _, (place, part), nth, _ = view[n]
            was = getattr(place, part)
            setattr(place, part, was[:nth] + was[nth + 1 :])
        nth, was = view[spots[first - 1]][2] + 1, getattr(node, name)
        setattr(node, name, was[:nth] + moved + was[nth:])
        touched = True


def tracked(paragraph, rules, joined: bool) -> bool:
    """변경 추적이 든 문단에 온전히 가릴 수 없는 번호가 있는지. 줄이 갈렸거나, 일부만 고쳤거나, joined면 고치기 전과 뒤의 글을 한 줄로 읽는
    문서라 둘이 맞붙어 읽히지 않는 번호도 그렇다."""
    if _short(paragraph):
        return False
    spots = _spots(paragraph)
    if not any(state for *_, state in spots):
        return False
    text = lambda view: "".join(char for char, *_ in view)
    found = lambda view: [
        [view[n] for n in range(*m.span())] for rule in (*rules, SOLID) for m in rule.finditer(text(view))
    ]
    whole = {id(number[0]) for number in found(spots)}
    return any(
        find(text(view), rules)
        or any(
            len({state for *_, state in number}) > 1 or joined and id(number[0]) not in whole for number in found(view)
        )
        for view in ([spot for spot in spots if spot[3] != skip] for skip in ("지움", "넣음"))
    )


def plain(text: str, rules) -> str:
    """글로만 된 파일. 줄의 수는 그대로다."""
    while spots := find(text, rules):
        first = next(n for n, (a, b) in enumerate(zip(spots, spots[1:]), 1) if b > a + 1)
        cut, moved = spots[first - 1] + 1, "".join(text[n] for n in spots[first:])
        rest = "".join(char for n, char in enumerate(text[cut : spots[-1] + 1], cut) if n not in {*spots[first:]})
        text = text[:cut] + moved + rest + text[spots[-1] + 1 :]
    return text
