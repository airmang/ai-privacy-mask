"""짚은 문단의 글만 바꾼 새 파일을 만들고, 다른 곳이 그대로인지 직접 확인한다."""
from __future__ import annotations

import io
import os
import tempfile
from contextlib import contextmanager
from copy import deepcopy
from difflib import SequenceMatcher
from pathlib import Path

from hwpx import HwpxDocument

from spots import _MARKS, beside, own_text, paragraphs


class EditError(ValueError):
    pass


MIXED = "이 자리는 글자 모양이나 표시가 섞여 있어 모양을 지키며 고칠 수 없습니다. 한글에서 고쳐 주세요."


def _local(node) -> str:
    return node.tag.rsplit("}", 1)[-1] if isinstance(node.tag, str) else ""


def _shape(node) -> tuple:
    """글자와 줄 배치 기록을 뺀 문단의 뼈대. 글꼴, 형광펜, 표가 바뀌면 달라진다."""
    return (_local(node), tuple(sorted(node.attrib.items())),
            tuple(_shape(child) for child in node if _local(child) not in {"", "linesegarray", "p"}))


def _wrappers(document) -> dict:
    """문단마다 고치는 손잡이. 고칠 곳마다 문서를 처음부터 훑지 않도록 한 번에 모은다."""
    return {place.paragraph.element: place.paragraph for place in document.text.iter_paragraphs()}


def _wrapper(document, node, known: dict | None = None):
    found = (_wrappers(document) if known is None else known).get(node)
    if found is None:
        raise EditError("이 자리는 아직 고칠 수 없습니다.")
    return found


def _inline(node, before: str, after: str) -> bool:
    """줄바꿈이나 탭이 든 글 조각을 그 표시는 두고 글자만 바꾼다. 표시 자리까지 바뀌어야 하면 아무것도 바꾸지 않고 False를 돌려준다.

    python-hwpx의 set_text_preserving_runs는 이런 조각의 가운데 글을 바꿀 때 새 글을 맨 앞에 넣는다(7.3.2에서 확인).
    """
    slots, at = [], 0  # [글이 든 곳, 속성, 글, 시작, 끝]
    for run in node:
        if _local(run) != "run":
            continue
        for text in run:
            if _local(text) != "t":
                at += len(beside(text))
                continue
            for holder, name in [(text, "text"), *((child, "tail") for child in text)]:
                if name == "tail":
                    at += len(_MARKS.get(_local(holder), ""))
                value = getattr(holder, name) or ""
                slots.append([holder, name, value, at, at + len(value)])
                at += len(value)
    if at != len(before):
        return False
    for kind, a, b, c, d in reversed(SequenceMatcher(None, before, after, autojunk=False).get_opcodes()):
        if kind == "equal":
            continue
        new, touched = after[c:d], [s for s in slots if s[3] < b and s[4] > a] if b > a else [s for s in slots if s[3] <= a <= s[4]][:1]
        if any(ch in "\n\t" for ch in new) or not touched or sum(min(s[4], b) - max(s[3], a) for s in touched) != b - a:
            return False
        for n, s in enumerate(touched):
            x, y = max(s[3], a) - s[3], min(s[4], b) - s[3]
            s[2] = s[2][:x] + ("" if n else new) + s[2][y:]
    for holder, name, value, *_ in slots:
        if (getattr(holder, name) or "") != value:
            setattr(holder, name, value)
    for lines in [child for child in node if _local(child) == "linesegarray"]:
        node.remove(lines)
    return True


def _replace(paragraph, after: str) -> None:
    """바뀐 글자만 제 글자 모양 안에서 바꾼다. 모양을 지킬 수 없으면 고치지 않는다."""
    before = paragraph.text
    if before == after:
        return
    if not before:
        # 빈칸에는 지킬 글자 모양이 첫 조각 하나뿐이다.
        paragraph.text = after
        return
    if any(_local(text) == "t" and len(text) or beside(text) for run in paragraph.element for text in run):
        if not _inline(paragraph.element, before, after):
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
    return {f"{n}.{i}": node for n, section in enumerate(document.sections)
            for i, node in enumerate(paragraphs(section.element))}


# 글자 모양과 문단 모양. 교사가 "굵게", "14pt로", "가운데로"라고 하는 것을 python-hwpx의 format_range와 apply_paragraph_format에 넘긴다.
CHAR = {"size", "bold", "italic", "underline", "strike", "color", "highlight", "font"}
ALIGN = {"왼쪽": "LEFT", "가운데": "CENTER", "오른쪽": "RIGHT", "양쪽": "JUSTIFY", "배분": "DISTRIBUTE"}
FORMAT = CHAR | {"spot", "text", "align", "line_spacing"}


def format_spots(document, nodes: dict, formats: list[dict]) -> list[str]:
    """formats는 {spot, text, 모양...}이다. text가 있으면 그 문단에서 그 글만, 없으면 문단 전체의 모양을 바꾼다. 바꾼 것을 한 줄씩 돌려준다."""
    if len(formats) > 40:
        raise EditError("한 번에 모양을 바꿀 곳이 너무 많습니다. 나눠서 말해 주세요.")
    done = []
    for item in formats:
        spot, part = item.get("spot"), item.get("text") or ""
        wrong = set(item) - FORMAT
        if wrong:
            raise EditError(f"모르는 모양입니다: {', '.join(sorted(wrong))}. 쓸 수 있는 것: {', '.join(sorted(CHAR))}, align, line_spacing")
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
                raise EditError(f"{spot} 자리에 {part!r} 글이 없습니다." if part else f"{spot} 자리는 빈칸이라 글자 모양을 바꿀 글이 없습니다.")
            try:
                for start, end in places:
                    paragraph.format_range(start, end, **changes)
            except (ValueError, TypeError) as error:  # 크기나 색이 틀린 값이면 python-hwpx가 바꾸기 전에 거절한다
                raise EditError(f"{spot} 자리의 글자 모양을 바꾸지 못했습니다: {error}") from None
        if align is not None or spacing is not None:
            try:
                document.styles.apply_paragraph_format(paragraph=paragraph, alignment=ALIGN.get(align), line_spacing=spacing)
            except (ValueError, TypeError) as error:
                raise EditError(f"{spot} 자리의 문단 모양을 바꾸지 못했습니다: {error}") from None
        for lines in [child for child in paragraph.element if _local(child) == "linesegarray"]:
            paragraph.element.remove(lines)  # 글자 크기가 바뀌면 줄 배치를 한글이 다시 잡게 한다
        paragraph.section.mark_dirty()
        what = ", ".join(f"{k}={v}" for k, v in {**changes, **({"align": align} if align else {}), **({"line_spacing": spacing} if spacing else {})}.items())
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


def apply(source: str | Path, target: str | Path, edits: list[dict], formats: list[dict] | None = None,
          *, data: bytes | None = None) -> dict:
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
                if prior.parent != source.resolve().parent or prior.suffix.lower() != ".xlsx" or not prior.stem.isdecimal() or prior == source.resolve():
                    raise EditError("같은 문서의 이전 버전만 선택해 주세요.")
                restore = prior.read_bytes()
            made = sheets.change(data, edits, restore=restore, changed=changed)
        else:
            import slides
            made = slides.change(data, edits)
            changed = [{k: e[k] for k in ("spot", "before", "after")} for e in edits]
        save_copy(source, target, data, made)
        return {"changed": changed}
    document = HwpxDocument.open(io.BytesIO(data))
    nodes = _nodes(document)
    original = {spot: (own_text(node), _shape(node)) for spot, node in nodes.items()}
    known = _wrappers(document) if edits else {}
    for edit in edits:
        spot = edit["spot"]
        if spot not in nodes:
            raise EditError(f"{spot} 자리가 문서에 없습니다.")
        if own_text(nodes[spot]) != edit["before"]:
            raise EditError(f"{spot} 자리의 글이 그 사이 달라졌습니다.")
        if edit["after"].count("\n") > edit["before"].count("\n"):
            raise EditError("한 문단 안에서 줄을 나눌 수 없습니다.")
        _replace(_wrapper(document, nodes[spot], known), edit["after"])
    formatted = format_spots(document, nodes, formats)
    with _temporary(source, target, data) as temporary:
        document.save(temporary, mode="patch", fallback="error")
        check(original, temporary, edits, {f["spot"] for f in formats})
    return {"changed": [{"spot": e["spot"], "before": e["before"], "after": e["after"]} for e in edits], "formatted": formatted,
            "untouched": len(original) - len(edits)}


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
    for top, current in enumerate(rows[:at + 1]):
        for cell in _children(current, "tc"):
            for span in _children(cell, "cellSpan"):
                height = int(span.get("rowSpan", 1))
                if height > 1 and top + height > at:
                    raise EditError(f"세로로 합쳐진 칸이 있는 줄은 바로 {verb} 수 없습니다. 한글에서 고쳐 주세요.")
    return table, row


def _change_row(node, delete: bool) -> None:
    table, row = table_row(node, delete)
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
