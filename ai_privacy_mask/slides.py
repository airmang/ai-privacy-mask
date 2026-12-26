"""파워포인트 파일을 미리보기 HTML로 그리고 글의 자리를 적는다. 글만 바꾼 새 파일도 만든다.

자리(spot)는 "장.문단"이다. 장은 1부터, 문단은 그 장의 글상자, 표, 발표자 노트를 차례로 0부터 센다.
"""

from __future__ import annotations

import base64
import colorsys
import io
from copy import deepcopy
from html import escape

from lxml import etree
from pptx import Presentation
from pptx.oxml.ns import qn

WIDTH = 960  # 미리보기 한 장의 폭(px)


def shapes(tree):
    """묶음 안의 도형까지 차례로."""
    for shape in tree:
        if shape._element.tag == qn("p:grpSp"):
            yield from shapes(shape.shapes)
        else:
            yield shape


def _groups(slide):
    """글이 놓인 곳마다 (도형, 표의 줄과 칸 또는 None, 문단들). 노트는 도형이 None이다."""
    for shape in shapes(slide.shapes):
        if shape.has_text_frame:
            yield shape, None, shape.text_frame.paragraphs
        if getattr(shape, "has_table", False) and shape.has_table:
            for r, row in enumerate(shape.table.rows):
                for c, cell in enumerate(row.cells):
                    yield shape, (r, c), cell.text_frame.paragraphs
    if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
        yield None, None, slide.notes_slide.notes_text_frame.paragraphs


def paragraphs(slide):
    for _, _, found in _groups(slide):
        yield from found


def lines(paragraph) -> list[list]:
    """문단의 글 조각을 줄바꿈(Shift+Enter)에서 나눈 줄마다."""
    found, runs = [[]], iter(paragraph.runs)
    for node in paragraph._p:
        if node.tag == qn("a:br"):
            found.append([])
        elif node.tag == qn("a:r"):
            found[-1].append(next(runs))
    return found


def _text(paragraph) -> str:
    return "\n".join("".join(run.text for run in line) for line in lines(paragraph))


def read(data: bytes) -> dict[str, str]:
    deck = Presentation(io.BytesIO(data))
    return {f"{n}.{i}": _text(p) for n, slide in enumerate(deck.slides, 1) for i, p in enumerate(paragraphs(slide))}


def outline(data: bytes, bare: bool = False) -> dict[str, dict]:
    """장마다 글은 {자리: 글}, 표는 줄과 칸의 "[자리] 글". bare면 칸을 (자리, 글)의 목록으로 준다."""
    found = {}
    for n, slide in enumerate(Presentation(io.BytesIO(data)).slides, 1):
        texts, tables, at = {}, {}, 0
        for shape, cell, group in _groups(slide):
            spots = [(f"{n}.{at + i}", _text(p)) for i, p in enumerate(group)]
            at += len(spots)
            if cell is None:
                thin = shape is not None and (shape.height or 0) < 180000  # 5mm가 안 되는 빈 도형은 꾸밈 선이다
                texts.update((spot, text) for spot, text in spots if text or not thin)
            else:
                grid = tables.setdefault(shape.shape_id, [[""] * len(shape.table.columns) for _ in shape.table.rows])
                tc = shape.table.cell(*cell)
                grid[cell[0]][cell[1]] = (
                    ("↑" if tc._tc.vMerge else "←")
                    if tc.is_spanned
                    else spots
                    if bare
                    else " ".join(f"[{spot}] {text}".strip() for spot, text in spots)
                )
        found[str(n)] = {"글": texts} | ({"표": list(tables.values())} if tables else {})
    return found


def change(data: bytes, edits: list[dict], by_hand: bool = False) -> bytes:
    """by_hand는 교사가 화면에서 고칠 때다. 자리 번호와 줄바꿈의 수는 AI에게만 알린다."""
    from edit import EditError

    deck = Presentation(io.BytesIO(data))
    places = {f"{n}.{i}": p for n, slide in enumerate(deck.slides, 1) for i, p in enumerate(paragraphs(slide))}
    for edit in edits:
        spot, after = edit["spot"], edit["after"]
        if spot not in places:
            raise EditError(f"{spot} 자리가 없습니다.")
        # 표로 보여 줄 때 칸의 앞뒤 띄어쓰기는 보이지 않는다
        if (before := _text(places[spot])).strip() != edit["before"].strip():
            raise EditError(f"{spot} 자리의 글이 다릅니다. 다시 읽어 주세요.")
        if places[spot]._p.find(qn("a:fld")) is not None:
            raise EditError("날짜나 장 번호가 저절로 들어가는 자리라 고치지 않았습니다. 파워포인트에서 고쳐 주세요.")
        if after.count("\n") != before.count("\n"):
            raise EditError(
                "줄은 파워포인트에서 나누거나 합쳐 주세요."
                if by_hand
                else f"한 문단 안에서 줄을 나누거나 합칠 수 없습니다. {spot} 자리의 글에 있는 줄바꿈 {before.count(chr(10))}개를 그대로 두고 고쳐 주세요."
            )
        _put(places[spot], before, after)
    out = io.BytesIO()
    deck.save(out)
    if read(out.getvalue()) != read(data) | {e["spot"]: e["after"] for e in edits}:
        raise EditError("다른 자리까지 바뀌어 저장하지 않았습니다.")
    return out.getvalue()


def _put(paragraph, before: str, after: str) -> None:
    """바뀐 글자만 제 글자 모양 안에서 바꾼다. 줄바꿈은 그대로 두고 줄마다 바꾼다."""
    from edit import EditError

    if not before and not paragraph.runs:
        run, end = paragraph.add_run(), paragraph._p.find(qn("a:endParaRPr"))
        run.text = after
        if end is not None:  # 빈칸에 정해 둔 글자 모양을 잇는다
            props = deepcopy(end)
            props.tag = qn("a:rPr")
            old = run._r.find(qn("a:rPr"))
            if old is not None:
                run._r.remove(old)
            run._r.insert(0, props)
        return
    rest = after.split("\n")
    for runs in lines(paragraph):
        text = "".join(run.text for run in runs)
        count = text.count("\n") + 1  # 글 조각 안에 줄바꿈 글자가 든 문서도 있다
        made, rest = "\n".join(rest[:count]), rest[count:]
        if made and not runs:
            raise EditError("줄바꿈만 있는 빈 줄에는 글을 넣지 못합니다. 파워포인트에서 넣어 주세요.")
        if made != text:
            _swap(runs, text, made)


def _swap(runs, before: str, after: str) -> None:
    head = 0
    while head < min(len(before), len(after)) and before[head] == after[head]:
        head += 1
    tail = 0
    while tail < min(len(before), len(after)) - head and before[-1 - tail] == after[-1 - tail]:
        tail += 1
    new, stop, at = after[head : len(after) - tail], len(before) - tail, 0
    for i, run in enumerate(runs):
        text, start, at = run.text, at, at + len(run.text)
        a, b = (min(max(x - start, 0), len(text)) for x in (head, stop))
        # 지우는 글이 있으면 그 첫 조각에, 끼워 넣기만 하면 바로 앞 조각에 쓴다.
        here = (
            new is not None
            and (start <= head < at if head < stop else head <= at)
            or new is not None
            and i == len(runs) - 1
        )
        made = text[:a] + (new if here else "") + text[b:]
        new = None if here else new
        if made != text:
            run.text = made


# ── 그리기 ───────────────────────────────────────────────────────────────────


def _first(nodes):
    return next((n for n in nodes if n is not None), None)


def _tag(node) -> str:
    return etree.QName(node).localname


class _Paint:
    """한 장을 그릴 때 쓰는 색과 글자 모양. 장, 틀, 바탕 틀의 차례로 물려받는다."""

    def __init__(self, deck, slide, spots: dict):
        self.deck, self.slide, self.layout, self.spots = deck, slide, slide.slide_layout, spots
        self.master = self.layout.slide_master
        theme = next(r.target_part for r in self.master.part.rels.values() if r.reltype.endswith("/theme"))
        self.theme = etree.fromstring(theme.blob, etree.XMLParser(resolve_entities=False, no_network=True))
        self.map = dict(self.master._element.find(qn("p:clrMap")).attrib)
        self.scale = WIDTH / deck.slide_width
        self.missing: set[str] = set()

    def px(self, emu) -> float:
        return round((emu or 0) * self.scale, 2)

    def scheme(self, name: str) -> str | None:
        own = self.theme.find(f".//{qn('a:clrScheme')}/{qn('a:' + self.map.get(name, name))}")
        return (own[0].get("lastClr") or own[0].get("val")) if own is not None and len(own) else None

    def color(self, node, base: str | None = None) -> str | None:
        """solidFill 같은 색 묶음의 색."""
        c = (
            next((n for n in node if _tag(n) in ("srgbClr", "schemeClr", "sysClr", "prstClr")), None)
            if node is not None
            else None
        )
        if c is None:
            return None
        name, kind = c.get("val"), _tag(c)
        if kind == "srgbClr":
            value = name
        elif kind == "sysClr":
            value = c.get("lastClr", "000000")
        elif kind == "prstClr":
            value = {"black": "000000", "white": "FFFFFF"}.get(name)
        else:
            value = (base or "#000000").lstrip("#")[:6] if name == "phClr" else self.scheme(name)
        if not value:
            return None
        rgb, alpha = [int(value[i : i + 2], 16) / 255 for i in (0, 2, 4)], 1.0
        for tweak in c:
            kind, amount = _tag(tweak), int(tweak.get("val", 0)) / 100000
            if kind in ("lumMod", "lumOff", "satMod"):
                h, l, s = colorsys.rgb_to_hls(*rgb)
                l = l * amount if kind == "lumMod" else l + amount if kind == "lumOff" else l
                rgb = list(colorsys.hls_to_rgb(h, min(max(l, 0), 1), min(s * amount, 1) if kind == "satMod" else s))
            elif kind == "shade":
                rgb = [v * amount for v in rgb]
            elif kind == "tint":
                # 파워포인트는 빛의 세기로 섞는다
                light = lambda v: v / 12.92 if v <= 0.04045 else ((v + 0.055) / 1.055) ** 2.4
                rgb = [1.055 * (light(v) * amount + 1 - amount) ** (1 / 2.4) - 0.055 for v in rgb]
            elif kind == "alpha":
                alpha = amount
        made = "#" + "".join(f"{round(min(max(v, 0), 1) * 255):02x}" for v in rgb)
        return made + (f"{round(alpha * 255):02x}" if alpha < 1 else "")

    def fill(self, props, part, base: str | None = None) -> str | None:
        """배경 CSS. 채움을 정하지 않았으면 None, 비우기로 했으면 빈 글."""
        for node in props if props is not None else ():
            kind = _tag(node)
            if kind in ("noFill", "pattFill", "grpFill"):
                return ""
            if kind == "solidFill":
                return f"background:{self.color(node, base) or 'transparent'};"
            if kind == "gradFill":
                stops = sorted(
                    (int(g.get("pos", 0)) / 1000, c) for g in node.iter(qn("a:gs")) if (c := self.color(g, base))
                )
                line = node.find(qn("a:lin"))
                angle = int(line.get("ang", 0)) / 60000 + 90 if line is not None else 180
                if len(stops) < 2:
                    return f"background:{stops[0][1]};" if stops else ""
                return f"background:linear-gradient({angle:g}deg,{','.join(f'{c} {p:g}%' for p, c in stops)});"
            if kind == "blipFill":
                image = self.image(node, part)
                return f"background:url({image}) center/100% 100%;" if image else ""
        return None

    def image(self, fill, part) -> str | None:
        blip = fill.find(qn("a:blip"))
        key = blip.get(qn("r:embed")) if blip is not None else None
        if not key or key not in part.rels or part.rels[key].is_external:
            return None
        image = part.related_part(key)
        if image.content_type not in ("image/png", "image/jpeg", "image/gif", "image/bmp", "image/webp"):
            return None
        return f"data:{image.content_type};base64,{base64.b64encode(image.blob).decode()}"

    def background(self) -> str:
        for level in (self.slide, self.layout, self.master):
            bg = level._element.find(f"{qn('p:cSld')}/{qn('p:bg')}")
            if bg is None:
                continue
            props, ref = bg.find(qn("p:bgPr")), bg.find(qn("p:bgRef"))
            if props is not None:
                return self.fill(props, level.part) or "background:#fff;"
            base, fills = self.color(ref) or "#ffffff", self.theme.find(f".//{qn('a:bgFillStyleLst')}")
            at = int(ref.get("idx", 1001)) - 1001
            if fills is not None and 0 <= at < len(fills):
                return self.fill([fills[at]], level.part, base) or f"background:{base};"
            return f"background:{base};"
        return "background:#fff;"

    def holders(self, shape) -> list:
        """이 자리 표시자가 물려받는 틀과 바탕 틀의 도형."""
        if not shape.is_placeholder:
            return []
        own, found = _mark(shape), []
        kind, index = own.get("type", "obj"), own.get("idx")
        for level in (self.layout, self.master):
            marks = [(s, _mark(s)) for s in level.placeholders]
            alike = {"ctrTitle": ("ctrTitle", "title"), "subTitle": ("subTitle", "body"), "obj": ("obj", "body")}.get(
                kind, (kind,)
            )
            same = [s for s, m in marks if level is self.layout and index and m.get("idx") == index]
            match = next(iter([*same, *(s for k in alike for s, m in marks if m.get("type", "obj") == k)]), None)
            if match is not None:
                found.append(match)
        return found

    def font(self, name: str) -> str:
        """+mn-ea 같은 이름은 테마의 글꼴이다."""
        if name and not name.startswith("+"):
            return name
        fonts = self.theme.find(f".//{qn('a:' + ('majorFont' if name.startswith('+mj') else 'minorFont'))}")
        if fonts is None:
            return ""
        return (
            fonts.find(qn("a:ea")).get("typeface")
            or next((f.get("typeface") for f in fonts if f.get("script") == "Hang"), None)
            or fonts.find(qn("a:latin")).get("typeface")
            or ""
        )


def _mark(shape):
    return shape._element.find(f".//{qn('p:nvPr')}/{qn('p:ph')}")


CLIP = {
    "triangle": "50% 0,100% 100%,0 100%",
    "rtTriangle": "0 0,100% 100%,0 100%",
    "diamond": "50% 0,100% 50%,50% 100%,0 50%",
    "rightArrow": "0 25%,65% 25%,65% 0,100% 50%,65% 100%,65% 75%,0 75%",
    "leftArrow": "100% 25%,35% 25%,35% 0,0 50%,35% 100%,35% 75%,100% 75%",
    "downArrow": "25% 0,75% 0,75% 65%,100% 65%,50% 100%,0 65%,25% 65%",
    "upArrow": "25% 100%,75% 100%,75% 35%,100% 35%,50% 0,0 35%,25% 35%",
    "homePlate": "0 0,80% 0,100% 50%,80% 100%,0 100%",
    "chevron": "0 0,75% 0,100% 50%,75% 100%,0 100%,25% 50%",
    "parallelogram": "20% 0,100% 0,80% 100%,0 100%",
    "trapezoid": "20% 0,80% 0,100% 100%,0 100%",
    "hexagon": "20% 0,80% 0,100% 50%,80% 100%,20% 100%,0 50%",
    "pentagon": "50% 0,100% 38%,82% 100%,18% 100%,0 38%",
}
ROUND = {"ellipse": "50%", "flowChartConnector": "50%", "flowChartTerminator": "999px"}
# 글이 들어가는 안쪽
INSET = {
    "ellipse": "14.6%",
    "chevron": "0 25%",
    "rightArrow": "25% 10% 25% 0",
    "leftArrow": "25% 0 25% 10%",
    "diamond": "25%",
    "triangle": "50% 25% 0",
    "hexagon": "10%",
}
SQUARE = ("rect", "snip1Rect", "round1Rect", "round2SameRect", "flowChartProcess", "textBox")


def _gone(paint, place: str, what: str) -> str:
    paint.missing.add(what)
    return f'<div class="s lost" style="{place}">{what}</div>'


def _draw(paint, tree, part, frame, art=False) -> str:
    """frame은 묶음 안의 자리를 옮기는 (x, y, 가로 배율, 세로 배율). art는 틀에 그려 둔 꾸밈만."""
    out, (left, top, sx, sy) = [], frame
    for shape in tree:
        node = shape._element
        if art and shape.is_placeholder or node.find(f".//{qn('p:cNvPr')}").get("hidden") in ("1", "true"):
            continue
        w, h = (shape.width or 0) * sx, (shape.height or 0) * sy
        props = _first([node.find(qn("p:spPr")), node.find(qn("p:grpSpPr"))])
        xfrm = props.find(qn("a:xfrm")) if props is not None else None
        turn = int(xfrm.get("rot", 0)) / 60000 if xfrm is not None else 0
        place = (
            f"left:{paint.px(left + (shape.left or 0) * sx)}px;top:{paint.px(top + (shape.top or 0) * sy)}px;width:{paint.px(w)}px;height:{paint.px(h)}px;"
            + (f"transform:rotate({turn:g}deg);" if turn else "")
        )
        if node.tag == qn("p:grpSp"):
            off, size = (xfrm.find(qn("a:chOff")), xfrm.find(qn("a:chExt"))) if xfrm is not None else (None, None)
            inner = (0, 0, 1, 1)
            if off is not None and size is not None and int(size.get("cx")) and int(size.get("cy")):
                a, b = w / int(size.get("cx")), h / int(size.get("cy"))
                inner = (-int(off.get("x")) * a, -int(off.get("y")) * b, a, b)
            out.append(f'<div class="s" style="{place}">{_draw(paint, shape.shapes, part, inner, art)}</div>')
        elif getattr(shape, "has_table", False) and shape.has_table:
            out.append(f'<div class="s" style="{place}">{_table(paint, shape, part)}</div>')
        elif node.tag == qn("p:pic"):
            fill = node.find(qn("p:blipFill"))
            image, crop = paint.image(fill, part), fill.find(qn("a:srcRect"))
            if not image:
                out.append(_gone(paint, place, "그림"))
                continue
            l, t, r, b = (int(crop.get(k, 0)) / 100000 if crop is not None else 0 for k in "ltrb")
            wide, high = max(1 - l - r, 0.01), max(1 - t - b, 0.01)
            flip = (
                "scale("
                + ",".join("-1" if xfrm is not None and xfrm.get(k) == "1" else "1" for k in ("flipH", "flipV"))
                + ")"
            )
            out.append(
                f'<div class="s" style="{place}overflow:hidden;"><img alt="" src="{image}" style="position:absolute;left:{-l / wide * 100:.3f}%;top:{-t / high * 100:.3f}%;width:{100 / wide:.3f}%;height:{100 / high:.3f}%;transform:{flip}"></div>'
            )
        elif node.tag in (qn("p:sp"), qn("p:cxnSp")):
            out.append(_shape(paint, shape, part, place, props, xfrm, paint.px(w), paint.px(h)))
        else:
            out.append(_gone(paint, place, "차트나 도표"))
    return "".join(out)


def _shape(paint, shape, part, place, props, xfrm, w, h) -> str:
    style, above = shape._element.find(qn("p:style")), paint.holders(shape)
    ref = lambda kind: style.find(qn(f"a:{kind}")) if style is not None else None
    look = _first(
        paint.fill(p, owner) for p, owner in [(props, part), *((s._element.find(qn("p:spPr")), s.part) for s in above)]
    )
    if look is None and ref("fillRef") is not None and ref("fillRef").get("idx") != "0":
        look = f"background:{paint.color(ref('fillRef')) or 'transparent'};"
    line = _first(p.find(qn("a:ln")) for p in [props, *(s._element.find(qn("p:spPr")) for s in above)] if p is not None)
    color = paint.color(line.find(qn("a:solidFill"))) if line is not None else None
    if (
        not color
        and ref("lnRef") is not None
        and ref("lnRef").get("idx") != "0"
        and (line is None or line.find(qn("a:noFill")) is None)
    ):
        color = paint.color(ref("lnRef"))
    thick = max(paint.px(int(line.get("w", 9525)) if line is not None else 9525), 1)
    geometry = props.find(qn("a:prstGeom")) if props is not None else None
    kind = (
        geometry.get("prst")
        if geometry is not None
        else "custom"
        if props is not None and props.find(qn("a:custGeom")) is not None
        else "rect"
    )
    if shape._element.tag == qn("p:cxnSp") or kind in ("line", "straightConnector1"):
        up = xfrm is not None and (xfrm.get("flipH") == "1") != (xfrm.get("flipV") == "1")
        # 너비나 높이가 0인 svg는 안의 줄까지 그려지지 않는다
        return f'<svg class="s" style="{place}min-width:1px;min-height:1px;overflow:visible"><line x1="0" y1="{h if up else 0}" x2="{w}" y2="{0 if up else h}" stroke="{color or "#888"}" stroke-width="{thick}"/></svg>'
    css = look or ""
    if kind == "roundRect":
        guide = geometry.find(f".//{qn('a:gd')}")
        css += f"border-radius:{min(w, h) * (int(guide.get('fmla').split()[-1]) if guide is not None else 16667) / 100000:.1f}px;"
    elif kind in ROUND:
        css += f"border-radius:{ROUND[kind]};"
    elif kind in CLIP:
        css += f"clip-path:polygon({CLIP[kind]});"
    elif kind not in SQUARE and (look or color):
        paint.missing.add("도형의 모양")
    if color and kind not in CLIP:
        css += f"box-shadow:inset 0 0 0 {thick}px {color};"
    text = ""
    if shape.has_text_frame:
        text = _frame(
            paint,
            shape._element.find(qn("p:txBody")),
            shape.text_frame.paragraphs,
            [s._element.find(qn("p:txBody")) for s in above],
            _role(shape),
            paint.color(ref("fontRef")),
            INSET.get(kind, "0"),
        )
    return f'<div class="s" style="{place}"><div class="s" style="inset:0;{css}"></div>{text}</div>'


def _role(shape) -> str:
    kind = _mark(shape).get("type", "obj") if shape.is_placeholder else "dt"
    return "title" if kind in ("title", "ctrTitle") else "other" if kind in ("dt", "ftr", "sldNum") else "body"


def _frame(paint, body, found, above, role, font, inset) -> str:
    """글상자 하나. 여백, 세로 자리, 줄 간격을 물려받는다."""
    if body is None:
        return ""
    bodies = [b for b in [body, *above] if b is not None]
    boxes = [b.find(qn("a:bodyPr")) for b in bodies if b.find(qn("a:bodyPr")) is not None]
    get = lambda key, default: next((b.get(key) for b in boxes if b.get(key) is not None), default)
    pad = " ".join(
        f"{paint.px(int(get(k, d)))}px" for k, d in (("tIns", 45720), ("rIns", 91440), ("bIns", 45720), ("lIns", 91440))
    )
    fit = boxes[0].find(qn("a:normAutofit")) if boxes else None
    shrink, tight = (
        int(fit.get(k, d)) / 100000 if fit is not None else d / 100000
        for k, d in (("fontScale", 100000), ("lnSpcReduction", 0))
    )
    anchor = {"ctr": "center", "b": "flex-end"}.get(get("anchor", "t"), "flex-start")
    css = "white-space:pre;" if get("wrap", "square") == "none" else ""
    css += {
        "vert": "writing-mode:vertical-rl;",
        "eaVert": "writing-mode:vertical-rl;",
        "vert270": "writing-mode:sideways-lr;",
    }.get(get("vert", "horz"), "")
    styles = paint.master._element.find(qn("p:txStyles"))
    chain = [
        *(b.find(qn("a:lstStyle")) for b in bodies),
        styles.find(qn(f"p:{role}Style")) if styles is not None else None,
        _default(paint),
    ]
    count: dict[int, int] = {}
    lines = "".join(_paragraph(paint, p, chain, shrink, tight, font, count) for p in found)
    return f'<div class="t" style="inset:{inset};padding:{pad};justify-content:{anchor};{css}">{lines}</div>'


def _default(paint):
    return paint.deck.part._element.find(qn("p:defaultTextStyle"))


SIGNS = {"§": "▪", "ü": "✓", "Ø": "➢", "v": "❖", "q": "❑", "n": "■", "l": "●", "u": "◆"}


def _bullet(mark, face, number: int) -> str:
    if _tag(mark) == "buChar":
        odd = face is not None and face.get("typeface", "").startswith(("Wingdings", "Symbol", "Webdings"))
        return SIGNS.get(mark.get("char"), "•") if odd else mark.get("char", "•")
    kind = mark.get("type", "arabicPeriod")
    sign = (
        chr(97 + (number - 1) % 26)
        if kind.startswith("alphaLc")
        else chr(65 + (number - 1) % 26)
        if kind.startswith("alphaUc")
        else chr(0x245F + number)
        if kind.startswith("circle") and number <= 20
        else str(number)
    )
    return (
        f"({sign})"
        if kind.endswith("ParenBoth")
        else sign + ")"
        if kind.endswith("ParenR")
        else sign + "."
        if kind.endswith("Period")
        else sign
    )


def _paragraph(paint, paragraph, chain, shrink, tight, font, count) -> str:
    p, chain = paragraph._p, [c for c in chain if c is not None]
    own = p.find(qn("a:pPr"))
    level = int(own.get("lvl", 0)) if own is not None else 0
    props = [
        n
        for n in [own, *(c.find(qn(f"a:lvl{level + 1}pPr")) for c in chain), *(c.find(qn("a:defPPr")) for c in chain)]
        if n is not None
    ]
    get = lambda key, default: next((n.get(key) for n in props if n.get(key) is not None), default)
    child = lambda *kinds: next((n for q in props for n in q if _tag(n) in kinds), None)
    inner = [n.find(qn("a:defRPr")) for n in props if n.find(qn("a:defRPr")) is not None]

    def letters(run) -> tuple[str, float]:
        look = [n for n in (run, *inner) if n is not None]
        pick = lambda key, default: next((n.get(key) for n in look if n.get(key) is not None), default)
        size = int(pick("sz", 1800)) / 100 * shrink * 12700 * paint.scale
        color = (
            (paint.color(run.find(qn("a:solidFill"))) if run is not None else None)
            or font
            or _first(paint.color(n.find(qn("a:solidFill"))) for n in inner)
            or "#" + (paint.scheme("tx1") or "000000")
        )
        face = _first(n.find(qn(f"a:{k}")) for n in look for k in ("ea", "latin"))
        name = paint.font(face.get("typeface", "") if face is not None else "")
        css = f"font-size:{size:.2f}px;color:{color};font-family:'{escape(name.replace(chr(39), ''))}','맑은 고딕',sans-serif;"
        css += "font-weight:700;" if pick("b", "0") in ("1", "true") else ""
        css += "font-style:italic;" if pick("i", "0") in ("1", "true") else ""
        marks = [
            m
            for k, off, m in (("u", "none", "underline"), ("strike", "noStrike", "line-through"))
            if pick(k, off) != off
        ]
        css += f"text-decoration:{' '.join(marks)};" if marks else ""
        css += (
            f"vertical-align:{int(pick('baseline', 0)) / 1000:g}%;font-size:{size * 0.66:.2f}px;"
            if pick("baseline", "0") != "0"
            else ""
        )
        return css, size

    parts, biggest, text = [], 0.0, ""
    for node in p:
        if _tag(node) == "br":
            parts.append("<br>")
        elif _tag(node) in ("r", "fld"):
            css, size = letters(node.find(qn("a:rPr")))
            word = "".join(t.text or "" for t in node.iter(qn("a:t")))
            text, biggest = text + word, max(biggest, size)
            parts.append(f'<span style="{css}">{escape(word)}</span>')
    if not text:
        css, biggest = letters(p.find(qn("a:endParaRPr")))
        parts.append(f'<span style="{css}">&#8203;</span>')

    def room(kind) -> str:
        node = child(kind)
        if node is None or not len(node):
            return "0"
        value = int(node[0].get("val", 0))
        return (
            f"{value / 100 * 12700 * paint.scale:.2f}px"
            if _tag(node[0]) == "spcPts"
            else f"{value / 100000 * biggest * 1.2:.2f}px"
        )

    tall = child("lnSpc")
    fixed = tall is not None and len(tall) and _tag(tall[0]) == "spcPts"
    height = (
        room("lnSpc")
        if fixed
        else f"{((int(tall[0].get('val')) / 100000 if tall is not None and len(tall) else 1) - tight) * 1.3:.3f}"
    )
    left, hang = paint.px(int(get("marL", 0))), paint.px(int(get("indent", 0)))
    for deeper in [k for k in count if k > level]:
        del count[deeper]
    mark, sign = child("buNone", "buChar", "buAutoNum"), ""
    if mark is not None and _tag(mark) == "buAutoNum" and text:
        count[level] = count.get(level, int(mark.get("startAt", 1)) - 1) + 1
    else:
        count.pop(level, None)
    if mark is not None and _tag(mark) != "buNone" and text:
        tone = paint.color(child("buClr"))
        sign = (
            f'<span style="{letters(None)[0]}font-size:{biggest:.2f}px;display:inline-block;width:{-hang if hang < 0 else biggest * 0.7:.2f}px;text-indent:0;{f"color:{tone};" if tone else ""}">'
            f"{escape(_bullet(mark, child('buFont'), count.get(level, 1)))}</span>"
        )
    align = {"ctr": "center", "r": "right", "just": "justify", "dist": "justify"}.get(get("algn", "l"), "left")
    spot = paint.spots.get(p)
    return (
        f'<p{f" data-spot={chr(34)}{spot}{chr(34)}" if spot else ""} style="margin:{room("spcBef")} 0 {room("spcAft")} {left}px;text-indent:{hang}px;text-align:{align};'
        f'line-height:{height};font-size:{biggest:.2f}px">{sign}{"".join(parts)}</p>'
    )


def _table(paint, shape, part) -> str:
    table, rows = shape.table, []
    tail = shape._element.find(f".//{qn('a:tblPr')}")
    head, band = (tail is not None and tail.get(k) == "1" for k in ("firstRow", "bandRow"))
    accent = "#" + (paint.scheme("accent1") or "4472c4")
    for r, row in enumerate(table.rows):
        line = []
        for cell in row.cells:
            if cell.is_spanned:
                continue
            body, props = cell._tc.find(qn("a:txBody")), cell._tc.find(qn("a:tcPr"))
            look = paint.fill(props, part)
            dark = look is None and head and r == 0
            if look is None:  # 표 모양을 따로 정하지 않으면 파워포인트 기본 표처럼 그린다
                look = (
                    f"background:{accent};"
                    if dark
                    else f"background:color-mix(in srgb,{accent} {20 if (r - head) % 2 == 0 else 8}%,white);"
                    if band
                    else ""
                )
            get = lambda key, default: props.get(key, default) if props is not None else default
            css = (
                look
                + ("border:1px solid #fff;" if band else "")
                + ("font-weight:700;" if dark else "")
                + f"padding:{' '.join(f'{paint.px(int(get(k, d)))}px' for k, d in (('marT', 45720), ('marR', 91440), ('marB', 45720), ('marL', 91440)))};"
            )
            css += f"vertical-align:{ {'ctr': 'middle', 'b': 'bottom'}.get(get('anchor', 't'), 'top') };"
            for side, key in (("left", "lnL"), ("right", "lnR"), ("top", "lnT"), ("bottom", "lnB")):
                edge = props.find(qn(f"a:{key}")) if props is not None else None
                tone = paint.color(edge.find(qn("a:solidFill"))) if edge is not None else None
                css += f"border-{side}:{max(paint.px(int(edge.get('w', 12700))), 1)}px solid {tone};" if tone else ""
            chain, count = [body.find(qn("a:lstStyle")), _default(paint)], {}
            text = "".join(
                _paragraph(paint, p, chain, 1, 0, "#ffffff" if dark else None, count)
                for p in cell.text_frame.paragraphs
            )
            span = f' rowspan="{cell.span_height}" colspan="{cell.span_width}"' if cell.is_merge_origin else ""
            line.append(f'<td{span} style="{css}">{text}</td>')
        rows.append(f'<tr style="height:{paint.px(row.height)}px">{"".join(line)}</tr>')
    cols = "".join(f'<col style="width:{paint.px(c.width)}px">' for c in table.columns)
    return f'<table style="width:{paint.px(sum(c.width for c in table.columns))}px"><colgroup>{cols}</colgroup>{"".join(rows)}</table>'


CSS = """body{margin:0;padding:12px;background:#e9eae7;color:#1f2328;word-break:keep-all;overflow-wrap:anywhere}
.paper{width:960px;margin:0 auto}.slide{position:relative;overflow:hidden;box-shadow:0 1px 4px rgba(0,0,0,.18)}.s{position:absolute;box-sizing:border-box}
.t{position:absolute;inset:0;display:flex;flex-direction:column;box-sizing:border-box;white-space:pre-wrap}.t p{flex:none}
table{border-collapse:collapse;table-layout:fixed}td{white-space:pre-wrap;box-sizing:border-box}
.lost{display:grid;place-items:center;background:#f1f1ef;color:#656c76;border:1px dashed #b9bcb7;font:13px '맑은 고딕',sans-serif}
.n{margin:6px 2px 22px;font:13px/1.6 '맑은 고딕',sans-serif;color:#50565e}.n p{margin:0;white-space:pre-wrap}.n b{color:#1f2328;font-weight:600}.note{font:13px/1.6 '맑은 고딕',sans-serif;color:#50565e;margin:0 0 10px}"""


def render(data: bytes) -> str:
    deck, pages, missing = Presentation(io.BytesIO(data)), [], set()
    for n, slide in enumerate(deck.slides, 1):
        paint = _Paint(deck, slide, {p._p: f"{n}.{i}" for i, p in enumerate(paragraphs(slide))})
        levels = []
        if slide._element.get("showMasterSp") != "0":
            levels = (
                [paint.layout] if paint.layout._element.get("showMasterSp") == "0" else [paint.master, paint.layout]
            )
        art = "".join(_draw(paint, level.shapes, level.part, (0, 0, 1, 1), True) for level in levels)
        body = _draw(paint, slide.shapes, slide.part, (0, 0, 1, 1))
        notes = ""
        if slide.has_notes_slide and slide.notes_slide.notes_text_frame is not None:
            notes = "".join(
                f'<p data-spot="{paint.spots.get(p._p, "")}">{escape(_text(p))}</p>'
                for p in slide.notes_slide.notes_text_frame.paragraphs
            )
        hidden = " (숨긴 장)" if slide._element.get("show") == "0" else ""
        pages.append(
            f'<div class="slide" style="height:{paint.px(deck.slide_height)}px;{escape(paint.background())}">{art}{body}</div><div class="n"><b>{n}장{hidden}</b>{notes}</div>'
        )
        missing |= paint.missing
    note = (
        f'<p class="note">앱에서 그대로 보여 주지 못하는 것이 있습니다({", ".join(sorted(missing))}). 열기를 눌러 확인해 주세요.</p>'
        if missing
        else ""
    )
    return f'<!doctype html><html lang="ko"><meta charset="utf-8"><style>{CSS}</style><body><div class="paper">{note}{"".join(pages)}</div></body></html>'
