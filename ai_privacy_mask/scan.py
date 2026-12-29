"""스캔한 쪽과 사진의 글자를 이 PC에서 읽는다. 글자 찾기와 읽기는 공개 도구 RapidOCR(PP-OCR 모델)이 한다."""

import os
import re
from functools import lru_cache
from pathlib import Path

from edit import EditError

MODELS = Path(__file__).with_name("ocr")
LONG = 4000  # 그림의 긴 쪽을 이 크기까지만 쓴다. 더 커도 읽는 데는 보탬이 없고 메모리만 쓴다.


@lru_cache(maxsize=1)
def _reader():
    os.environ["ORT_DISABLE_TELEMETRY"] = "1"  # ner.py와 같다
    import onnxruntime
    from rapidocr import LangRec, ModelType, OCRVersion, RapidOCR

    onnxruntime.disable_telemetry_events()

    # 모델의 자리를 바로 적어야 파일이 없을 때 인터넷에서 받으려 하지 않는다.
    # 줄마다 위아래가 뒤집혔는지 보는 단계(cls)는 끈다. 바로 선 숫자 줄도 뒤집어 전화번호와 금액이 틀린다.
    return RapidOCR(
        params={
            "Global.use_cls": False,
            "Global.text_score": 0.3,
            "Global.log_level": "error",
            "Det.model_path": str(MODELS / "PP-OCRv6_det_small.onnx"),
            "Rec.model_path": str(MODELS / "korean_PP-OCRv5_rec_mobile.onnx"),
            "Rec.ocr_version": OCRVersion.PPOCRV5,
            "Rec.lang_type": LangRec.KOREAN,
            "Rec.model_type": ModelType.MOBILE,
        }
    )


def _words(reader, image) -> tuple[float, list]:
    """읽은 글줄(높이, 왼쪽, 오른쪽, 키, 글, 번호, 글자의 자리)과 그 믿음의 평균. 글줄이 서 있으면 글자는 읽혀도 줄을 잇지 못하므로 믿지 않는다."""
    import numpy as np

    found = reader(np.asarray(image)[:, :, ::-1], return_word_box=True, return_single_char_box=True)
    if found.boxes is None or not len(found.txts):
        return 0, []
    lean = _lean(found.boxes)
    words = [
        (
            box[:, 1].mean() - lean * box[:, 0].mean(),
            box[:, 0].min(),
            box[:, 0].max(),
            box[:, 1].max() - box[:, 1].min(),
            text,
            n,
        )
        for n, (box, text) in enumerate(zip(found.boxes, found.txts))
    ]
    lying = [right - left > high for _, left, right, high, text, _ in words if len(text) > 2]
    sure = sum(found.scores) / len(found.scores) if sum(lying) * 2 >= len(lying) else 0
    return sure, [
        (*word, _letters(box, word[4], chars)) for word, box, chars in zip(words, found.boxes, found.word_results)
    ]


def _lean(boxes) -> float:
    """사진이 기운 정도. 기울여 찍은 표는 옆 칸이 아래로 내려가 다음 줄과 섞이므로 이만큼 높이를 되돌려 견준다.

    글줄 하나의 기울기는 짧을수록 못 믿는다. 어림한 테두리 안에서 옆 칸끼리 높이가 가장 많이 맞는 기울기를 고르고, 같으면
    덜 기운 쪽을 고른다.
    """
    import numpy as np

    along, down = boxes[:, 1] - boxes[:, 0], boxes[:, 3] - boxes[:, 0]
    lying = along[:, 0] > np.abs(along[:, 1]) * 2
    if lying.sum() < 2:
        return 0.0
    along, middle, high = along[lying], boxes[lying].mean(1), np.linalg.norm(down[lying], axis=1)
    guess, doubt = np.median(along[:, 1] / along[:, 0]), 3 / np.median(along[:, 0])  # 상자의 끝은 두세 점까지 어긋난다
    tries = [0.0] * bool(abs(guess) <= doubt) + sorted(np.linspace(guess - doubt, guess + doubt, 61), key=abs)
    left, right = np.triu_indices(len(middle), 1)
    apart = middle[right] - middle[left]
    side = np.abs(apart[:, 0]) > high.mean()
    apart, near = apart[side], np.minimum(high[left], high[right])[side] * 0.2
    return float(max(tries, key=lambda lean: np.count_nonzero(np.abs(apart[:, 1] - lean * apart[:, 0]) < near)))


def _letters(box, text: str, chars) -> list:
    """글줄 상자를 글자마다 나눈 네 귀퉁이. 읽은 글자의 자리를 모르면 글자 폭(한글 둘, 숫자 하나)으로 어림한다."""
    import numpy as np

    if np.linalg.norm(box[3] - box[0]) >= np.linalg.norm(box[1] - box[0]) * 1.5:
        box = box[[1, 2, 3, 0]]  # 읽는 도구는 이렇게 선 글줄을 위에서 아래로 적은 것으로 보고 눕혀 읽는다
    along = box[1] - box[0]
    at = lambda point: float((point - box[0]) @ along / (along @ along))
    solid = [n for n, letter in enumerate(text) if not letter.isspace()]
    known = [c for c in chars if c[0].strip()]
    if "".join(c[0] for c in known) == "".join(text[n] for n in solid):
        middle = [at(np.mean(c[2], 0)) for c in known]
    else:
        wide = [2 if ord(letter) > 0x1100 else 1 for letter in text]
        middle = [(sum(wide[:n]) + wide[n] / 2) / sum(wide) for n in solid]
    # 글자 사이의 가운데에서 끊는다. 빈칸은 앞 글자에 붙는다
    cuts = [0.0, *((a + b) / 2 for a, b in zip(middle, middle[1:])), 1.0]
    side = lambda t: (box[0] + along * t, box[3] + (box[2] - box[3]) * t)
    out, n = [], -1
    for letter in text:
        n += not letter.isspace()
        (a, d), (b, c) = side(cuts[max(n, 0)]), side(cuts[max(n, 0) + 1])
        out.append([a, b, c, d])
    return out


def _upright(point, turn: int, size) -> list[int]:
    """turn도 돌려 읽은 그림의 자리를 돌리기 전 그림(size)의 자리로."""
    (x, y), (wide, high) = point, size
    x, y = {0: (x, y), 90: (wide - y, x), 180: (wide - x, high - y), 270: (y, high - x)}[turn]
    return [round(float(x)), round(float(y))]


def _look(reader, image) -> tuple[str, list]:
    """읽은 글과, 그 글자마다 [글줄 번호, 그림에서의 네 귀퉁이]. 칸을 가르려고 넣은 글자는 None이다."""
    turn, (sure, words) = 0, _words(reader, image)
    if words and sure < 0.8:  # 옆으로 눕거나 거꾸로 찍은 사진일 수 있다
        turn, (sure, words) = max(
            [
                (turn, (sure, words)),
                *((turn, _words(reader, image.rotate(turn, expand=True))) for turn in (90, 180, 270)),
            ],
            key=lambda w: w[1][0],
        )
    # 같은 높이에 있는 글은 한 줄로 잇는다. 붙어 있으면 띄어쓰기로, 떨어져 있으면 표의 칸으로 본다.
    rows = []
    for word in sorted(words, key=lambda w: w[:6]):
        if rows and word[0] - rows[-1][-1][0] < min(word[3], rows[-1][-1][3]) * 0.5:
            rows[-1].append(word)
        else:
            rows.append([word])
    text, spots = "", []

    def put(piece, places=None):
        nonlocal text
        text += piece
        spots.extend(places or [None] * len(piece))

    for n, row in enumerate(rows):
        row.sort(key=lambda w: w[1])
        gaps = [" " if right[1] - left[2] < right[3] else " | " for left, right in zip(row, row[1:])]
        grid = " | " in gaps or any(" | " in word[4] for word in row)
        put("\n" * bool(n) + "| " * grid)
        for word, gap in zip(row, [*gaps, ""]):
            put(word[4], [[word[5], [_upright(p, turn, image.size) for p in quad]] for quad in word[6]])
            put(gap)
        put(" |" * grid)
    text = re.sub(r"(?<=\d)[Oo]|[Oo](?=\d)", "0", text)  # 숫자 옆의 O는 0이다
    # 칸마다 나눠 적은 전화번호를 이어야 가릴 수 있다
    out, kept, at = "", [], 0
    for m in re.finditer(r"(?<!\d)(0\d{1,2})([ |]+)(\d{3,4})([ |]+)(\d{4})(?!\d)", text):
        out += f"{text[at : m.start()]}{m[1]}-{m[3]}-{m[5]}"
        kept += [*spots[at : m.end(1)], None, *spots[slice(*m.span(3))], None, *spots[slice(*m.span(5))]]
        at = m.end()
    return out + text[at:], kept + spots[at:]


def _photo(path: str, most: int, first: int = 0):
    """사진을 찍은 방향대로 세워 first번째부터 most장까지와 모두 몇 장인지. 찍은 곳과 때 같은 덧붙은 정보는 새 그림에 옮기지 않는다."""
    from PIL import Image, ImageOps

    out = []
    with Image.open(path) as image:
        total = getattr(image, "n_frames", 1) if image.format == "TIFF" else 1  # 움직이는 그림은 첫 장면만 본다
        sharp = image.format != "JPEG" and image.format != "MPO"
        image.draft("RGB", (LONG, LONG))  # 큰 사진은 처음부터 작게 푼다
        for number in range(first, min(total, first + most)):
            if number:
                image.seek(number)
            page = ImageOps.exif_transpose(image)
            page = page.convert("RGBA" if page.has_transparency_data else "RGB")
            page.thumbnail((LONG, LONG))
            clean = Image.new("RGB", page.size, "white")
            clean.paste(page, mask=page if page.mode == "RGBA" else None)
            out.append(clean)
    return out, total, sharp


def look(path: str) -> list[dict]:
    """사진의 쪽마다 읽은 글과 글자의 자리. 글을 가린 뒤 show에 함께 주면 그 자리에 표시를 적는다."""
    out, total = [], 1
    while len(out) < total:  # 쪽이 많아도 메모리에는 한 쪽씩만 편다
        try:
            [image], total, _ = _photo(path, 1, len(out))
        except OSError as error:
            if error.errno is not None:  # 디스크 등 PC의 탓이다
                raise
            if not out:
                raise EditError("망가진 사진이라 읽지 못했습니다.") from error
            out.append({"text": "", "spots": []})  # 뒤쪽만 망가졌으면 읽은 쪽은 쓴다
            continue
        text, spots = _look(_reader(), image)
        out.append({"text": text, "spots": spots if len(out) < FEW else []})  # 뒤쪽은 그림으로 보내지 않는다
    return out


def scan(path: str, pages: list[int] | None = None) -> dict[int, str]:
    """쪽마다 읽은 글. pages는 1부터 센 쪽 번호이고, 없으면 모두 읽는다. 사진은 늘 모두 읽는다."""
    if not path.lower().endswith(".pdf"):
        return {n: page["text"] for n, page in enumerate(look(path), 1)}
    import pypdfium2

    reader, out = _reader(), {}
    try:
        opened = pypdfium2.PdfDocument(path)
    except pypdfium2.PdfiumError as error:
        raise EditError("암호가 걸렸거나 망가진 PDF라 읽지 못했습니다.") from error
    with opened as pdf:
        for number in pages or range(1, len(pdf) + 1):
            page = pdf[number - 1]
            image = page.render(scale=min(200 / 72, LONG / max(page.get_size()))).to_pil()
            out[number] = _look(reader, image.convert("RGB"))[0]
    return out


# AI에게 보내는 그림의 긴 쪽, 한 장의 크기, 여러 쪽을 담은 tiff에서 보내는 앞 쪽의 수
SIDE, HEAVY, FEW = 2000, 4 * 2**20, 3
FAKE = re.compile(r"\[[^\W\d_]+[1-9][0-9]{0,5}\]")  # privacy.py의 가명
FONT = next(
    (
        f
        for f in (MODELS.with_name("label.woff2"), MODELS.parents[1] / "fonts" / "Pretendard-SemiBold.woff2")
        if f.exists()
    ),
    None,
)


def _swaps(text: str, masked: str) -> list[tuple[int, int, str]] | None:
    """가린 글에서 표시로 바뀐 자리를 원래 글에서 찾는다. 앞에서 맞춘 자리와 뒤에서 맞춘 자리가 다르면 넓은 쪽을 쓰고,
    잇달아 겹친 표시끼리는 그 자리를 고르게 나눈다."""
    fakes, plain = FAKE.findall(masked), FAKE.split(masked)
    if not fakes:
        return [] if text == masked else None
    if not text.startswith(plain[0]) or not text.endswith(plain[-1]):
        return None
    begins, at = [len(plain[0])], len(plain[0])
    for part in plain[1:-1]:
        at = text.find(part, at + 1)
        if at < 0:
            return None
        at += len(part)
        begins.append(at)
    ends, at = [len(text) - len(plain[-1])], len(text) - len(plain[-1])
    for part in reversed(plain[1:-1]):
        at = text.rfind(part, 0, max(at - 1, 0))
        if at < 0:
            return None
        ends.insert(0, at)
    if any(a >= b for a, b in zip(begins, ends)):
        return None
    out, first = [], 0
    for n in range(1, len(fakes) + 1):
        if n < len(fakes) and ends[n - 1] > begins[n]:
            continue
        cuts = [round(begins[first] + (ends[n - 1] - begins[first]) * k / (n - first)) for k in range(n - first + 1)]
        out += zip(cuts, cuts[1:], fakes[first:n])
        first = n
    return out


def _cover(image, spots: list, swaps: list[tuple[int, int, str]], scale) -> None:
    """바뀐 자리를 희게 덮고 표시를 적는다. 글줄이 기울었으면 표시도 그만큼 기울인다."""
    import numpy as np
    from PIL import Image, ImageDraw, ImageFont

    draw = ImageDraw.Draw(image)
    lines: dict[int, list] = {}
    for n, spot in enumerate(spots):
        if spot:
            lines.setdefault(spot[0], []).append((n, np.array(spot[1], float) * scale))
    labels = []
    for start, end, fake in swaps:
        for line, letters in lines.items():
            mine = [quad for n, quad in letters if start <= n < end]
            if not mine:
                continue
            (a, _, _, d), (_, b, c, _) = mine[0], mine[-1]
            along, down = b - a, d - a
            wide, high = np.linalg.norm(along), np.linalg.norm(down)
            if not wide or not high:
                raise ValueError("가릴 자리의 크기를 모른다.")
            along, down = along / wide, down / high
            # 글줄의 끝이면 오른쪽 빈자리까지 넓혀 표시를 크게 적는다. 좁은 칸에서는 글줄 상자끼리 겹치기도 하므로 옆 글줄이
            # 시작하는 곳을 넘지 않는다
            space = wide
            if letters[-1][0] < end:
                space = min(
                    [wide + high * 4]
                    # 그림의 끝까지
                    + [
                        (edge - start) / step
                        for start, step, size in zip((a + d) / 2, along, image.size)
                        if abs(step) > 0.01
                        for edge in [size if step > 0 else 0]
                    ]
                    + [
                        (other[0][1][0] - a) @ along - high * 0.1
                        for key, other in lines.items()
                        if key != line
                        and abs((other[0][1].mean(0) - a) @ down - high / 2) < high * 0.5  # 같은 줄. _look과 같은 기준
                        and (other[0][1][0] - a) @ along > wide / 2
                    ]
                )
            pad = high * 0.12
            draw.polygon(
                [
                    tuple(p)
                    for p in (
                        a - (along + down) * pad,
                        b + (along - down) * pad,
                        c + (along + down) * pad,
                        d + (down - along) * pad,
                    )
                ],
                fill="white",
            )
            labels.append((fake, a, along, wide, high, space))
            fake = ""  # 여러 칸에 나눠 적은 값은 첫 칸에만 적는다
    fonts = {}  # 글꼴 파일을 푸는 데 오래 걸려 크기마다 한 번만 연다
    for fake, a, along, wide, high, space in labels:
        if not fake:
            continue
        size = max(round(high * 0.8), 8)
        font = fonts.get(size) or fonts.setdefault(size, ImageFont.truetype(str(FONT), size))
        left, top, right, bottom = font.getbbox(fake)
        full = (right - left + 4, bottom - top + 4)
        label = Image.new("RGB", full, "white")
        ImageDraw.Draw(label).text((2 - left, 2 - top), fake, font=font, fill="black")
        thin = min(space / full[0], 1)  # 좁으면 먼저 글자 폭을 줄이고, 그래도 넘치면 작게 적는다
        short = min(thin / 0.7, high / full[1], 1)
        label = label.resize((max(round(full[0] * thin), 1), max(round(full[1] * short), 1)), Image.LANCZOS)
        turn = -np.degrees(np.arctan2(along[1], along[0]))
        down = np.array([-along[1], along[0]])
        middle = a + along * label.width / 2 + down * high / 2
        chip = label.convert("RGBA").rotate(turn, expand=True, resample=Image.BICUBIC)
        image.paste(chip, tuple(np.round(middle - np.array(chip.size) / 2).astype(int)), chip)


def _marked(image, seen: dict, masked: str, scale) -> None:
    text, spots = seen["text"], seen["spots"]
    if len(text) != len(spots):
        raise ValueError("글과 자리가 어긋났다.")
    before, after = text.split("\n"), masked.split("\n")
    if len(before) != len(after):  # 줄을 걸친 값을 가렸다
        swaps = _swaps(text, masked)
        if swaps is None:
            raise ValueError("가린 글을 그림의 자리와 맞추지 못했다.")
    else:
        swaps, at = [], 0
        for old, new in zip(before, after):
            if old != new:
                found = _swaps(old, new)
                # 맞추지 못한 줄은 통째로 덮는다
                swaps += [(at + a, at + b, fake) for a, b, fake in ([(0, len(old), new)] if found is None else found)]
            at += len(old) + 1
    _cover(image, spots, swaps, scale)


def show(
    path: str, folder: str, seen: list[dict] | None = None, masked: list[str] | None = None, most: int = HEAVY
) -> dict:
    """AI가 눈으로 볼 그림을 folder에 만든다. seen(look)과 그 글을 가린 masked를 주면 가린 값을 그림에서도 표시로 바꾼다.
    most는 한 장의 크기(바이트)."""
    out = []
    pages, total, sharp = _photo(path, FEW)  # sharp: 갈무리와 스캔은 글자가 번지지 않게 PNG로 둔다
    if seen is not None and not total == len(seen) == len(masked or []):
        raise ValueError("읽은 쪽과 그림의 쪽이 다르다.")
    for number, clean in enumerate(pages):
        wide, high = clean.size
        clean.thumbnail((SIDE, SIDE))
        if seen is not None:
            _marked(clean, seen[number], masked[number], (clean.width / wide, clean.height / high))
        file = Path(folder) / f"{number + 1}.png"
        if sharp:
            clean.save(file)
        if not sharp or file.stat().st_size > min(HEAVY // 3, most):
            file.unlink(missing_ok=True)
            file = file.with_suffix(".jpg")
            for quality in (90, 75, 50):
                clean.save(file, quality=quality)
                if file.stat().st_size <= most:
                    break
            while file.stat().st_size > most and min(clean.size) > 1:  # 그래도 크면 줄인다
                clean = clean.resize([max(round(n * 0.85), 1) for n in clean.size])
                clean.save(file, quality=75)
        out.append(str(file))
    return {"files": out, "total": total}
