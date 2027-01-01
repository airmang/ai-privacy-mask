"""시험 글의 표시가 글과 맞는지, 채점이 약속대로 세는지 본다."""

import json
from pathlib import Path
import subprocess
import sys

import pytest

BENCH = Path(__file__).resolve().parents[1] / "benchmark"
sys.path.insert(0, str(BENCH))
import score


def test_answers_match_their_text():
    rows = [json.loads(line) for line in (BENCH / "names-ko.jsonl").read_text(encoding="utf-8").splitlines()]
    assert len({r["id"] for r in rows}) == len(rows)
    for r in rows:
        last = 0
        for n in r["names"]:
            assert last <= n["start"] < n["end"], r["id"]
            assert r["text"][n["start"] : n["end"]] == n["text"], r["id"]
            last = n["end"]


def test_partly_hidden_names_are_missed_and_wide_masks_show():
    text = "김하늘이 윤동주 시를 읽음"
    row = {
        "text": text,
        "names": [
            {"start": 0, "end": 3, "text": "김하늘", "role": "학생", "full": "김하늘"},
            {"start": 5, "end": 8, "text": "윤동주", "role": "공인", "full": "윤동주"},
        ],
    }
    half = score.total([score.judge(row, [[0, 2], [5, 8]])])
    assert (half["missed"], half["wrong"], half["famous"]) == (1, 1, 1)
    everything = score.total([score.judge(row, [[0, len(text)]])])
    assert everything["recall"] == everything["precision"] == 1 and everything["letters"] < 0.4
    other = score.total([score.judge(row, [[0, 3, "other"], [5, 8, "other"]])])
    assert (other["missed"], other["wrong"], other["precision"]) == (0, 0, None)


def test_cutting_a_name_does_not_raise_precision():
    row = {"text": "김하늘 청소", "names": [{"start": 0, "end": 3, "text": "김하늘", "role": "학생", "full": "김하늘"}]}
    cut = score.total([score.judge(row, [[0, 1], [1, 2], [2, 3], [4, 6]])])
    assert (cut["missed"], cut["wrong"], cut["precision"]) == (0, 1, 0.5)


@pytest.mark.parametrize("roster, missed, wrong", [([], 125, 77), (["--roster"], 85, 82)])
def test_masker_does_not_get_worse(tmp_path, roster, missed, wrong):
    """공개 시험 글의 성적이 떨어지면 멈춘다. 0.1.14의 값(120곳과 72곳, 80곳과 77곳)에 CPU에 따른 차이 5곳을 더했다.
    이름이 없는 글만 따로도 본다. 놓치는 이름을 줄이려다 이름 아닌 말을 가리기 쉽기 때문이다."""
    answers, made = BENCH / "names-ko.jsonl", tmp_path / "예측.jsonl"
    subprocess.run([sys.executable, BENCH / "predict.py", "mask", answers, made, *roster], check=True)
    read = lambda path: [json.loads(line) for line in path.read_text(encoding="utf-8").splitlines()]
    spans = {row["id"]: row["spans"] for row in read(made)}
    judged = [(row, score.judge(row, spans[row["id"]])) for row in read(answers)]
    everything = score.total([j for _, j in judged])
    nameless = score.total([j for row, j in judged if row["group"] == "함정"])
    assert everything["missed"] <= missed and everything["wrong"] <= wrong and nameless["wrong"] <= 27
