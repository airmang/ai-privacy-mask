"""시험 글의 표시가 글과 맞는지, 채점이 약속대로 세는지 본다."""
import json
from pathlib import Path
import sys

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
            assert r["text"][n["start"]:n["end"]] == n["text"], r["id"]
            last = n["end"]


def test_partly_hidden_names_are_missed_and_wide_masks_show():
    text = "김하늘이 윤동주 시를 읽음"
    row = {"text": text, "names": [{"start": 0, "end": 3, "text": "김하늘", "role": "학생", "full": "김하늘"},
                                   {"start": 5, "end": 8, "text": "윤동주", "role": "공인", "full": "윤동주"}]}
    half = score.total([score.judge(row, [[0, 2], [5, 8]])])
    assert (half["missed"], half["wrong"], half["famous"]) == (1, 1, 1)
    everything = score.total([score.judge(row, [[0, len(text)]])])
    assert everything["recall"] == everything["precision"] == 1 and everything["letters"] < .4
    other = score.total([score.judge(row, [[0, 3, "other"], [5, 8, "other"]])])
    assert (other["missed"], other["wrong"], other["precision"]) == (0, 0, None)


def test_cutting_a_name_does_not_raise_precision():
    row = {"text": "김하늘 청소", "names": [{"start": 0, "end": 3, "text": "김하늘", "role": "학생", "full": "김하늘"}]}
    cut = score.total([score.judge(row, [[0, 1], [1, 2], [2, 3], [4, 6]])])
    assert (cut["missed"], cut["wrong"], cut["precision"]) == (0, 1, .5)
