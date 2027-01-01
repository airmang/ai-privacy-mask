"""시험 글에서 이름을 찾아 score.py가 읽는 꼴로 적는다.

    python predict.py model names-ko.jsonl 예측.jsonl              이름 찾기 모델만
    python predict.py mask names-ko.jsonl 예측.jsonl               모델과 규칙을 합친 가리개
    python predict.py mask names-ko.jsonl 예측.jsonl --roster      학생 명단을 함께 준 가리개

이 저장소에 필요한 것이 깔린 파이썬으로 돌린다. 예: uv run python benchmark/predict.py …
--names로 model.onnx와 tokenizer.json이 든 다른 폴더를 주면 그 모델로 잰다.
"""

import argparse
import json
from multiprocessing import Pool
from pathlib import Path
import random
import sys
import tempfile

SIZE, STEP = 254, 192  # 모델이 한 번에 보는 토큰 수와 옮겨 가는 폭


def by_model(text, sure):
    """규칙 없이 모델의 답만 읽는다. 토큰마다 이름일 확률(B-NAME과 I-NAME의 합)이 sure를 넘으면 이름이고, 이어진 토큰은 한 이름이다."""
    import ner
    import numpy

    tokenizer, model = ner._model()
    code = tokenizer.encode(text, add_special_tokens=False)
    first, last = tokenizer.token_to_id("[CLS]"), tokenizer.token_to_id("[SEP]")
    chance = numpy.zeros((len(code.ids), 2))
    for start in range(0, max(1, len(code.ids) - (SIZE - STEP)), STEP) if code.ids else ():
        ids = numpy.array([[first, *code.ids[start : start + SIZE], last]])
        given = {
            one.name: ids
            if one.name == "input_ids"
            else numpy.zeros_like(ids)
            if one.name == "token_type_ids"
            else numpy.ones_like(ids)
            for one in model.get_inputs()
        }
        out = model.run(None, given)[0][0][1:-1]
        out = numpy.exp(out - out.max(-1, keepdims=True))
        out = (out / out.sum(-1, keepdims=True))[:, [ner.BEGIN, ner.INSIDE]]
        skip = (SIZE - STEP) // 2 if start else 0  # 겹쳐 본 앞쪽은 앞 창의 답을 쓴다
        chance[start + skip : start + len(out)] = out[skip:]
    spans, before = [], False
    for (a, b), (begin, inside) in zip(code.offsets, chance):
        named = begin + inside >= sure
        if named and before and begin <= inside:
            spans[-1][1] = b
        elif named:
            spans.append([a, b])
        before = named
    return spans


def by_mask(row, roster, typed):
    """가리개가 보내기 직전에 하는 찾기를 그대로 부르고, 바꿀 자리를 읽는다. 친말은 글로, 나머지는 넣은 파일로 준다.
    typed면 친말이 입력창에 친 말이라고 알린다. 아테나 앱은 알리고, 이 저장소의 명령은 알리지 않는다."""
    import privacy

    text, book = row["text"], privacy.Book()
    with tempfile.TemporaryDirectory() as room:
        path = Path(room, "글.md")
        path.write_text(text, encoding="utf-8", newline="")
        listed = Path(room, "명단.json")
        if roster:
            listed.write_text(
                json.dumps({"lists": [{"people": [{"name": n} for n in roster]}], "words": []}, ensure_ascii=False),
                encoding="utf-8",
            )
        said = row["group"] == "친말"
        file = {"name": path.name, "path": str(path), "folder": room}
        privacy._discover(
            book,
            [text] if said else [],
            ["typed" if typed else ""] if said else [],
            [] if said else [file],
            [] if said else [privacy.extract(path)],
            [],
            [],
            [],
            str(listed) if roster else "",
        )
    spans = []
    for a, b in book.spans(text):
        word = text[a:b]
        kind = (book._real.get(word) or book._real.get("".join(word.split())) or {"kind": "이름"})["kind"]
        spans.append([a, b] if kind in privacy.PERSON else [a, b, "other"])
    return spans


def answer(job):
    row, ask, roster = job
    return {
        "id": row["id"],
        "spans": by_model(row["text"], ask.sure) if ask.how == "model" else by_mask(row, roster, ask.typed),
    }


def ready(ask):
    sys.path.insert(0, ask.engine)
    if ask.names:
        import ner

        ner.HERE = Path(ask.names)


def main():
    ask = argparse.ArgumentParser()
    ask.add_argument("how", choices=["model", "mask"])
    ask.add_argument("answers")
    ask.add_argument("out")
    ask.add_argument("--sure", type=float, default=0.5, help="모델만 잴 때 이름으로 볼 확률")
    ask.add_argument(
        "--roster",
        action="store_true",
        help="글에 나온 학생에 다른 글의 학생 25명을 더한 명단을 준다. 교사와 보호자는 넣지 않는다",
    )
    ask.add_argument(
        "--typed", action="store_true", help="친말을 입력창에 친 말이라고 알린다. 모델이 더 확신할 때만 가린다"
    )
    ask.add_argument("--names", help="다른 모델이 든 폴더")
    ask.add_argument(
        "--engine", default=str(Path(__file__).resolve().parents[1] / "ai_privacy_mask"), help="privacy.py가 든 폴더"
    )
    ask = ask.parse_args()
    rows = [json.loads(one) for one in Path(ask.answers).read_text(encoding="utf-8").splitlines() if one.strip()]
    students = [sorted({n["full"] for n in r["names"] if n["role"] == "학생"}) for r in rows]
    everyone = sorted({name for some in students for name in some})
    rosters = [
        sorted({*mine, *random.Random(r["id"]).sample(everyone, 25)}) if ask.roster else []
        for r, mine in zip(rows, students)
    ]
    with Pool(None, ready, (ask,)) as pool:
        done = pool.map(answer, [(r, ask, roster) for r, roster in zip(rows, rosters)], chunksize=8)
    Path(ask.out).write_text("".join(json.dumps(one, ensure_ascii=False) + "\n" for one in done), encoding="utf-8")


if __name__ == "__main__":
    main()
