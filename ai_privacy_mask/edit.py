"""짚은 문단의 글만 바꾼 새 파일을 만들고, 다른 곳이 그대로인지 직접 확인한다."""

from __future__ import annotations

import io
import os
import re
import tempfile
from contextlib import contextmanager
from copy import deepcopy
from difflib import SequenceMatcher
from pathlib import Path

from hwpx import HwpxDocument

from spots import _MARKS, _characters, beside, between, own_text, paragraphs


class EditError(ValueError):
    pass


MIXED = "이 자리는 글자 모양이나 표시가 섞여 있어 모양을 지키며 고칠 수 없습니다. 한글에서 고쳐 주세요."


def _local(node) -> str:
    return node.tag.rsplit("}", 1)[-1] if isinstance(node.tag, str) else ""


def _shape(node) -> tuple:
    """글자, 줄바꿈, 줄 배치 기록을 뺀 문단의 뼈대. 글꼴, 형광펜, 표가 바뀌면 달라진다. 줄바꿈은 글로 견준다(own_text)."""
    return (
        _local(node),
        tuple(sorted(node.attrib.items())),
        tuple(_shape(child) for child in node if _local(child) not in {"", "linesegarray", "lineBreak", "p"}),
    )


def _wrappers(document) -> dict:
    """문단마다 고치는 손잡이. 고칠 곳마다 문서를 처음부터 훑지 않도록 한 번에 모은다."""
    return {place.paragraph.element: place.paragraph for place in document.text.iter_paragraphs()}


def _wrapper(document, node, known: dict | None = None):
    found = (_wrappers(document) if known is None else known).get(node)
    if found is None:
        raise EditError("이 자리는 아직 고칠 수 없습니다.")
    return found


def fields(node) -> list[list]:
    """문단에 든 누름틀마다 [여는 표시, 여는 표시의 글자 모양, 든 글, 글 조각들, 문단의 글에서 시작하는 자리]."""
    found, inside, at = [], None, 0
    for run in _children(node, "run"):
        for part in run:
            text = _characters(part) if _local(part) == "t" else beside(part)
            at += len(text)
            if _local(part) == "t" and inside:
                inside[2] += text
                inside[3].append(part)
            for mark in part if _local(part) == "ctrl" else ():
                if _local(mark) == "fieldBegin" and mark.get("type") == "CLICK_HERE":
                    inside = [mark, run.get("charPrIDRef", "0"), "", [], at]
                    found.append(inside)
                elif _local(mark) == "fieldEnd" and inside and mark.get("beginIDRef") == inside[0].get("id"):
                    inside = None
    return found


def prompt(mark) -> str:
    """누름틀의 안내문."""
    return mark.findtext(".//{*}stringParam[@name='Direction']") or ""


def fill(node, before: list[list]) -> bool:
    """글이 바뀐 누름틀을 한글처럼 채운 것으로 적고, 안내문의 빨간 기울임 대신 둘레의 글자 모양을 준다. python-hwpx의 fields.fill과 같다.
    채운 것으로 적지 않으면 한글은 그 글을 화면에만 보이는 안내문으로 보고 인쇄하지 않는다. 바뀐 누름틀이 있었는지 돌려준다."""
    changed = [new for new, old in zip(fields(node), before) if new[2] != old[2]]
    for mark, shape, text, parts, _ in changed:
        for part in parts if mark.get("dirty") != "1" else ():
            part.getparent().set("charPrIDRef", shape)
        mark.set("dirty", "0" if text == prompt(mark) else "1")  # 되돌려 다시 안내문이 되면 채우지 않은 것이다
    return bool(changed)


def _into_fields(paragraph, was: list[list], after: str) -> bool:
    """누름틀 둘레의 글이 그대로면 누름틀에 들 글만 가려 넣는다. "교시교시"(안내문과 둘레 글)를 "3교시"로 고칠 때 글자만 견주면 3이 누름틀 밖에 들어간다."""
    text, rule, at = own_text(paragraph.element), "", 0
    was = [field for field in was if field[3]]
    for *_, inside, _, start in was:
        rule += re.escape(text[at:start]) + r"([^\t\n]*?)"
        at = start + len(inside)
    if not was or not (found := re.fullmatch(rule + re.escape(text[at:]), after)):
        return False
    changed = [(field, new) for field, new in zip(was, found.groups()) if new != field[2]]
    if any(inside != prompt(mark) and (len(parts) > 1 or len(parts[0])) for (mark, _, inside, parts, _), _ in changed):
        return False  # 채운 글에 든 굵은 글씨, 링크, 탭, 변경 추적은 글자만 견주어 지킨다
    for (*_, parts, _), new in changed:
        for n, part in enumerate(parts):
            part[:] = []
            part.text = "" if n else new
    for lines in _children(paragraph.element, "linesegarray"):
        paragraph.element.remove(lines)
    paragraph.section.mark_dirty()
    return True


def _inline(node, before: str, after: str, gone: list = ()) -> bool:
    """줄바꿈이나 탭이 든 글 조각에서 바뀐 글자만 바꾼다. 줄바꿈은 글자처럼 넣고 뺀다. 탭 같은 다른 표시까지 바뀌어야 하면 아무것도 바꾸지 않고 False를 돌려준다.

    python-hwpx의 set_text_preserving_runs는 이런 조각의 가운데 글을 바꿀 때 새 글을 맨 앞에 넣는다(7.3.2에서 확인).
    gone은 변경 추적에서 지운 글의 자리다. 새 글을 넣을 곳이 둘이면 그 밖에 넣는다.
    """
    slots, breaks, at = [], [], 0  # [글이 든 곳, 속성, 글, 시작, 끝], (줄바꿈, 자리)
    for run in node:
        if _local(run) != "run":
            continue
        for text in run:
            if _local(text) != "t":
                at += len(beside(text))
                continue
            for holder, name in [(text, "text"), *((child, "tail") for child in text)]:
                if name == "tail":
                    if _local(holder) == "lineBreak":
                        breaks.append((holder, at))
                    at += len(_MARKS.get(_local(holder), ""))
                value = getattr(holder, name) or ""
                slots.append([holder, name, value, at, at + len(value)])
                at += len(value)
    if at != len(before):
        return False
    dropped = []
    for kind, a, b, c, d in reversed(SequenceMatcher(None, before, after, autojunk=False).get_opcodes()):
        if kind == "equal":
            continue
        new, cut = after[c:d], [mark for mark, place in breaks if a <= place < b]
        touched = [s for s in slots if s[3] < b and s[4] > a] or sorted(
            (s for s in slots if s[3] <= a <= s[4]), key=lambda s: (s[0], s[1]) in gone
        )[:1]
        if "\t" in new or not touched or sum(max(min(s[4], b) - max(s[3], a), 0) for s in touched) + len(cut) != b - a:
            return False
        dropped += cut
        for n, s in enumerate(touched):
            x, y = max(s[3], a) - s[3], max(min(s[4], b), a) - s[3]
            s[2] = s[2][:x] + ("" if n else new) + s[2][y:]
    for holder, name, value, *_ in slots:
        if (getattr(holder, name) or "") == value:
            continue
        first, *lines = value.split("\n")
        setattr(holder, name, first)
        text, place = (holder, 0) if name == "text" else (holder.getparent(), holder.getparent().index(holder) + 1)
        for n, line in enumerate(lines):
            mark = text.makeelement(text.tag[:-1] + "lineBreak", {})
            mark.tail = line
            text.insert(place + n, mark)
    for mark in dropped:  # 빼는 줄바꿈 뒤에 남은 글은 앞의 글에 잇는다
        text, last = mark.getparent(), mark.getprevious()
        if last is None:
            text.text = (text.text or "") + (mark.tail or "")
        else:
            last.tail = (last.tail or "") + (mark.tail or "")
        mark.tail = None
        text.remove(mark)
    for lines in [child for child in node if _local(child) == "linesegarray"]:
        node.remove(lines)
    return True


def _replace(paragraph, after: str, gone: list = ()) -> None:
    """바뀐 글자만 제 글자 모양 안에서 바꾼다. 모양을 지킬 수 없으면 고치지 않는다."""
    before = paragraph.text
    if before == after:
        return
    if not before:
        # 빈칸에는 지킬 글자 모양이 첫 조각 하나뿐이다.
        paragraph.text = after
        return
    if "\n" in after or any(
        _local(text) == "t" and len(text) or beside(text) for run in paragraph.element for text in run
    ):
        if not _inline(paragraph.element, before, after, gone):
            raise EditError(MIXED)
        paragraph.section.mark_dirty()
        return
    try:
        paragraph.set_text_preserving_runs(after)
        return
    except ValueError:
        pass
    spans, at = [], 0
    for run in paragraph.element:
        if _local(run) == "run":
            piece = own_text([run])
            if piece:
                spans.append((at, at + len(piece)))
            at += len(piece)
    if at != len(before):
        raise EditError(MIXED)
    text = before
    try:
        for kind, a, b, c, d in reversed(SequenceMatcher(None, before, after, autojunk=False).get_opcodes()):
            if kind == "equal":
                continue
            new = after[c:d]
            touched = [(max(x, a), min(y, b)) for x, y in spans if x < b and y > a] or [(a, b)]
            for x, y in reversed(touched[1:]):
                text = text[:x] + text[y:]
                paragraph.set_text_preserving_runs(text)
            x, y = touched[0]
            text = text[:x] + new + text[y:]
            paragraph.set_text_preserving_runs(text)
    except ValueError as error:
        raise EditError(MIXED) from error


def _nodes(document) -> dict[str, object]:
    return {
        f"{n}.{i}": node
        for n, section in enumerate(document.sections)
        for i, node in enumerate(paragraphs(section.element))
    }


# 글자 모양과 문단 모양. 교사가 "굵게", "14pt로", "가운데로"라고 하는 것을 python-hwpx의 format_range와
# apply_paragraph_format에 넘긴다.
CHAR = {"size", "bold", "italic", "underline", "strike", "color", "highlight", "font"}
ALIGN = {"왼쪽": "LEFT", "가운데": "CENTER", "오른쪽": "RIGHT", "양쪽": "JUSTIFY", "배분": "DISTRIBUTE"}
FORMAT = CHAR | {"spot", "text", "align", "line_spacing"}


def _tallest(document, paragraph) -> int:
    """문단에서 글이 있는 조각의 가장 큰 글자 크기(1/100pt). 빈칸뿐인 조각은 세지 않는다."""
    sizes = [
        document._root.char_property(run.get("charPrIDRef") or "0")
        for run in paragraph.element
        if _local(run) == "run" and any(_local(t) == "t" and "".join(t.itertext()).strip() for t in run)
    ]
    return max((int(style.attributes.get("height", 1000)) for style in sizes if style is not None), default=1000)


def format_spots(document, nodes: dict, formats: list[dict]) -> list[str]:
    """formats는 {spot, text, 모양...}이다. text가 있으면 그 문단에서 그 글만, 없으면 문단 전체의 모양을 바꾼다. 바꾼 것을 한 줄씩 돌려준다."""
    if len(formats) > 40:
        raise EditError("한 번에 모양을 바꿀 곳이 너무 많습니다. 나눠서 말해 주세요.")
    done = []
    for item in formats:
        spot, part = item.get("spot"), item.get("text") or ""
        wrong = set(item) - FORMAT
        if wrong:
            raise EditError(
                f"모르는 모양입니다: {', '.join(sorted(wrong))}. 쓸 수 있는 것: {', '.join(sorted(CHAR))}, align, line_spacing"
            )
        if spot not in nodes:
            raise EditError(f"{spot} 자리가 문서에 없습니다.")
        changes = {k: item[k] for k in CHAR if item.get(k) is not None}
        align, spacing = item.get("align"), item.get("line_spacing")
        if not changes and align is None and spacing is None:
            raise EditError(f"{spot} 자리에 바꿀 모양이 없습니다.")
        if align is not None and align not in ALIGN:
            raise EditError(f"정렬은 {', '.join(ALIGN)} 가운데 하나입니다.")
        paragraph = _wrapper(document, nodes[spot])
        text = paragraph.text
        if changes:
            places = [(at, at + len(part)) for at in _finds(text, part)] if part else [(0, len(text))]
            if not places or places == [(0, 0)]:
                raise EditError(
                    f"{spot} 자리에 {part!r} 글이 없습니다."
                    if part
                    else f"{spot} 자리는 빈칸이라 글자 모양을 바꿀 글이 없습니다."
                )
            big, fixed = _tallest(document, paragraph), paragraph.line_spacing
            try:
                for start, end in places:
                    paragraph.format_range(start, end, **changes)
            except (ValueError, TypeError) as error:  # 크기나 색이 틀린 값이면 python-hwpx가 바꾸기 전에 거절한다
                raise EditError(f"{spot} 자리의 글자 모양을 바꾸지 못했습니다: {error}") from None
            # 줄 높이가 고정값인 문단은 글자만 키우면 위아래 줄이 겹친다. 가장 큰 글자가 달라진 만큼 줄 높이도
            # 바꾼다(줄일 때도 바꿔야 키웠다 줄여도 불어나지 않는다).
            if (
                spacing is None
                and fixed
                and fixed.type.value == "FIXED"
                and (now := _tallest(document, paragraph)) != big
            ):
                paragraph.line_spacing = type(fixed)("FIXED", round(fixed.value * now / big))
        if align is not None or spacing is not None:
            try:
                document.styles.apply_paragraph_format(
                    paragraph=paragraph, alignment=ALIGN.get(align), line_spacing=spacing
                )
            except (ValueError, TypeError) as error:
                raise EditError(f"{spot} 자리의 문단 모양을 바꾸지 못했습니다: {error}") from None
        for lines in [child for child in paragraph.element if _local(child) == "linesegarray"]:
            paragraph.element.remove(lines)  # 글자 크기가 바뀌면 줄 배치를 한글이 다시 잡게 한다
        paragraph.section.mark_dirty()
        what = ", ".join(
            f"{k}={v}"
            for k, v in {
                **changes,
                **({"align": align} if align else {}),
                **({"line_spacing": spacing} if spacing else {}),
            }.items()
        )
        done.append(f"{spot}{f' {part!r}' if part else ''}: {what}")
    return done


def _finds(text: str, part: str) -> list[int]:
    found, at = [], text.find(part)
    while at >= 0:
        found.append(at)
        at = text.find(part, at + len(part))
    return found


def _new_target(source: Path, target: Path) -> None:
    if source.resolve() == target.resolve() or target.exists():
        raise EditError("원본이나 이미 있는 파일에는 쓰지 않습니다.")


@contextmanager
def _temporary(source: Path, target: Path, data: bytes):
    _new_target(source, target)
    target.parent.mkdir(parents=True, exist_ok=True)
    handle, temporary = tempfile.mkstemp(suffix=source.suffix, dir=target.parent)
    os.close(handle)
    try:
        yield temporary
        if source.read_bytes() != data:
            raise EditError("작업하는 동안 원본이 바뀌었습니다.")
        try:
            # POSIX의 rename은 저장 중에 생긴 파일도 덮어쓴다.
            if os.name == "nt":
                os.rename(temporary, target)
            else:
                os.link(temporary, target)
        except FileExistsError:
            raise EditError("원본이나 이미 있는 파일에는 쓰지 않습니다.") from None
    finally:
        Path(temporary).unlink(missing_ok=True)


def save_copy(source: Path, target: Path, data: bytes, document) -> None:
    """한글 문서의 구조를 고쳤거나, 다른 형식에서 검증한 파일을 새 이름으로 저장한다."""
    with _temporary(source, target, data) as temporary:
        if isinstance(document, bytes):
            Path(temporary).write_bytes(document)
            return
        expected = [(own_text(p), _shape(p)) for p in _nodes(document).values()]
        document.save(temporary, mode="patch", fallback="error")
        saved = HwpxDocument.open(io.BytesIO(Path(temporary).read_bytes()))
        if [(own_text(p), _shape(p)) for p in _nodes(saved).values()] != expected:
            raise EditError("문서의 글이나 모양이 달라져 저장하지 않았습니다.")


def apply(
    source: str | Path,
    target: str | Path,
    edits: list[dict],
    formats: list[dict] | None = None,
    *,
    data: bytes | None = None,
) -> dict:
    source, target = Path(source), Path(target)
    _new_target(source, target)
    if len(edits) > 40:
        raise EditError("한 번에 고칠 곳이 너무 많습니다. 나눠서 말해 주세요.")
    formats = formats or []
    if not edits and not formats or len({e["spot"] for e in edits}) != len(edits):
        raise EditError("고칠 내용이 없거나 같은 자리가 두 번 들어 있습니다.")
    if data is None:
        data = source.read_bytes()
    if source.suffix.lower() != ".hwpx":
        if formats:
            raise EditError("글자 모양 바꾸기는 한글 문서에서만 됩니다.")
        if source.suffix.lower() == ".xlsx":
            import sheets

            restore, changed = None, []
            if any("restore" in e for e in edits):
                if len(edits) != 1 or not isinstance(edits[0]["restore"], str):
                    raise EditError("한 번에 한 칸만 되돌릴 수 있습니다.")
                prior = Path(edits[0]["restore"]).resolve()
                if (
                    prior.parent != source.resolve().parent
                    or prior.suffix.lower() != ".xlsx"
                    or not prior.stem.isdecimal()
                    or prior == source.resolve()
                ):
                    raise EditError("같은 문서의 이전 버전만 선택해 주세요.")
                restore = prior.read_bytes()
            made = sheets.change(data, edits, restore=restore, changed=changed)
        else:
            import slides

            made = slides.change(data, edits, by_hand=True)
            changed = [{k: e[k] for k in ("spot", "before", "after")} for e in edits]
        save_copy(source, target, data, made)
        return {"changed": changed}
    document = HwpxDocument.open(io.BytesIO(data))
    nodes = _nodes(document)
    original = {spot: (own_text(node), _shape(node)) for spot, node in nodes.items()}
    known = _wrappers(document) if edits else {}
    gone = [place for section in document.sections for place in between(section.element, "delete")] if edits else []
    kept = [getattr(*place) for place in gone]
    for edit in edits:
        spot = edit["spot"]
        if spot not in nodes:
            raise EditError(f"{spot} 자리가 문서에 없습니다.")
        before = own_text(nodes[spot])
        if before.strip() != edit["before"].strip():  # 표로 보여 줄 때 칸의 앞뒤 띄어쓰기는 보이지 않는다
            raise EditError(
                f"{spot} 자리의 글이 before와 다르거나 그 사이 달라졌습니다. before에는 그 자리의 글 전체를 줄바꿈까지 그대로 적어 주세요."
            )
        if "\n" in edit["after"] and "\n" not in before and not edit.get("undo"):  # 앞 판에 있던 줄은 되돌릴 수 있다
            raise EditError("한 문단 안에서 줄을 나눌 수 없습니다.")
        was = fields(nodes[spot])
        paragraph = _wrapper(document, nodes[spot], known)
        if not _into_fields(paragraph, was, edit["after"]):
            _replace(paragraph, edit["after"], gone)
        if [getattr(*place) for place in gone] != kept:
            cut = "".join(text or "" for (node, _), text in zip(gone, kept) if nodes[spot] in node.iterancestors())
            raise EditError(
                f"{spot} 자리에는 변경 추적에서 지운 글 {cut!r}이 남아 있습니다. 새 글이 지운 글에 섞이지 않게, 지운 글은 있던 자리에 그대로 두고 나머지만 고쳐 주세요. 지운 글까지 없애려면 한글에서 변경 내용을 적용한 뒤 다시 넣어 주세요."
            )
        if fill(nodes[spot], was):
            original[spot] = original[spot][0], _shape(nodes[spot])
    formatted = format_spots(document, nodes, formats)
    with _temporary(source, target, data) as temporary:
        document.save(temporary, mode="patch", fallback="error")
        check(original, temporary, edits, {f["spot"] for f in formats})
    return {
        "changed": [{"spot": e["spot"], "before": e["before"], "after": e["after"]} for e in edits],
        "formatted": formatted,
        "untouched": len(original) - len(edits),
    }


def check(original: dict, saved: str | Path, edits: list[dict], styled: set = frozenset()) -> None:
    """글은 요청한 자리만, 모양은 글을 채운 빈칸과 모양을 바꾸라고 한 자리만 달라져야 한다."""
    after = {spot: (own_text(node), _shape(node)) for spot, node in _nodes(HwpxDocument.open(str(saved))).items()}
    if after.keys() != original.keys():
        raise EditError("문단 수가 달라져 저장하지 않았습니다.")
    wanted = {e["spot"]: e["after"] for e in edits}
    for spot, (text, shape) in after.items():
        if text != wanted.get(spot, original[spot][0]):
            raise EditError(f"{spot} 자리가 요청과 다르게 바뀌어 저장하지 않았습니다.")
        if shape != original[spot][1] and spot not in styled and not (spot in wanted and not original[spot][0]):
            raise EditError(f"{spot} 자리의 모양이 바뀌어 저장하지 않았습니다.")


def _children(node, tag):
    return [child for child in node if _local(child) == tag]


def renumber_rows(table) -> None:
    rows = _children(table, "tr")
    table.set("rowCnt", str(len(rows)))
    for number, row in enumerate(rows):
        for cell in _children(row, "tc"):
            for address in _children(cell, "cellAddr"):
                address.set("rowAddr", str(number))


def _paragraph(node, text: str):
    """문단과 첫 글자의 모양만 잇고, 표나 구역 설정 등 내용물은 옮기지 않는다."""
    new = node.makeelement(node.tag, dict(node.attrib))
    new.set("pageBreak", "0")
    first = next(iter(_children(node, "run")), None)
    style = first.get("charPrIDRef", "0") if first is not None else "0"
    prefix = node.tag[:-1]  # hp:p와 같은 네임스페이스
    run = node.makeelement(prefix + "run", {"charPrIDRef": style})
    letters = node.makeelement(prefix + "t")
    letters.text = text
    run.append(letters)
    new.append(run)
    return new


def _delete_paragraph(node) -> None:
    if any(_local(up) == "tc" for up in node.iterancestors()):
        raise EditError("표 칸 안의 문단은 바로 지울 수 없습니다.")
    parent = node.getparent()
    if len(_children(parent, "p")) <= 1:
        raise EditError("마지막 문단은 지울 수 없습니다.")
    # 글자와 줄 배치 이외의 내용(표, 그림, 구역 설정 등)을 함께 지우지 않는다.
    plain = {"run", "t", "linesegarray", "lineseg", *_MARKS}
    if any(_local(part) not in plain for part in node.iterdescendants()):
        raise EditError("표나 그림 등 개체 또는 구역 설정이 있는 문단은 한글에서 지워 주세요.")
    parent.remove(node)


def table_row(node, delete: bool = False):
    verb = "지울" if delete else "추가할"
    row = next((up for up in node.iterancestors() if _local(up) == "tr"), None)
    if row is None:
        raise EditError(f"표 안의 칸을 선택해야 줄을 {verb} 수 있습니다.")
    table = row.getparent()
    rows = _children(table, "tr")
    at = rows.index(row)
    if delete:
        header = at == 0 and any(cell.get("header") in ("1", "true") for cell in _children(row, "tc"))
        if len(rows) == 1 or header and not any(own_text(p).strip() for other in rows[1:] for p in paragraphs(other)):
            raise EditError("표의 마지막 줄은 지울 수 없습니다.")
    for top, current in enumerate(rows[: at + 1]):
        for cell in _children(current, "tc"):
            for span in _children(cell, "cellSpan"):
                height = int(span.get("rowSpan", 1))
                if height > 1 and top + height > at:
                    raise EditError(f"세로로 합쳐진 칸이 있는 줄은 바로 {verb} 수 없습니다. 한글에서 고쳐 주세요.")
    return table, row


def _change_row(node, delete: bool) -> None:
    table, row = table_row(node, delete)
    at, step = _children(table, "tr").index(row), -1 if delete else 1
    # 여러 칸에 한꺼번에 건 배경도 따라 옮긴다
    for zone in [zone for zones in _children(table, "cellzoneList") for zone in _children(zones, "cellzone")]:
        first, last = int(zone.get("startRowAddr", 0)), int(zone.get("endRowAddr", 0))
        first, last = first + step * (first > at), last + step * (last >= at)
        zone.set("startRowAddr", str(first))
        zone.set("endRowAddr", str(last))
        if last < first:
            zone.getparent().remove(zone)
    if delete:
        table.remove(row)
    else:
        blank = deepcopy(row)
        for cell in _children(blank, "tc"):
            for body in _children(cell, "subList"):
                for paragraph in _children(body, "p"):
                    body.replace(paragraph, _paragraph(paragraph, ""))
        row.addnext(blank)
    renumber_rows(table)


def quick(source: str | Path, target: str | Path, spot: str, op: str, text: str = "") -> dict:
    """선택한 자리 한 곳을 직접 고친 사본을 만든다. 구조 변경은 자리 번호가 밀리므로 개별 교체 목록을 주지 않는다."""
    source, target = Path(source), Path(target)
    _new_target(source, target)
    kind = source.suffix.lower()
    if op not in ("replace", "add_row", "delete_row", "add_paragraph", "delete_paragraph"):
        raise EditError("지원하지 않는 편집입니다.")
    if op == "add_paragraph" and kind != ".hwpx":
        raise EditError("문단 추가는 한글 문서에서만 됩니다.")
    if op == "delete_paragraph" and kind != ".hwpx":
        raise EditError("문단 삭제는 한글 문서에서만 됩니다.")
    data = source.read_bytes()
    if op == "replace":
        if kind == ".xlsx":
            import sheets

            before = sheets.direct_value(data, spot, text)
        elif kind == ".pptx":
            import slides

            before = slides.read(data).get(spot)
        elif kind == ".hwpx":
            import spots

            before = spots.read(data).get(spot)
        else:
            raise EditError("이 문서는 직접 고칠 수 없습니다.")
        if before is None:
            raise EditError(f"{spot} 자리가 문서에 없습니다.")
        if before == text:
            raise EditError("바뀐 내용이 없습니다.")
        return apply(source, target, [{"spot": spot, "before": before, "after": text}], data=data)
    if kind == ".xlsx":
        import sheets

        made = sheets.change_row(data, spot, delete=op == "delete_row")
    elif kind == ".hwpx":
        made = HwpxDocument.open(io.BytesIO(data))
        node = _nodes(made).get(spot)
        if node is None:
            raise EditError(f"{spot} 자리가 문서에 없습니다.")
        if op == "add_paragraph":
            node.addnext(_paragraph(node, text))
        elif op == "delete_paragraph":
            _delete_paragraph(node)
        else:
            _change_row(node, delete=op == "delete_row")
        made.sections[int(spot.split(".")[0])].mark_dirty()
    else:
        raise EditError("줄 편집은 한글과 엑셀 문서에서만 됩니다.")
    save_copy(source, target, data, made)
    return {"changed": []}
