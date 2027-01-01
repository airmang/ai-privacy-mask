"""예측한 자리를 정답과 견줘 이름 찾기의 성적을 낸다. 표준 라이브러리만 쓴다.

    python score.py names-ko.jsonl 예측.jsonl [--show 20]

예측은 한 줄에 글 하나다: {"id": "긴글-001", "spans": [[시작, 끝], ...]}
자리는 text의 유니코드 글자 수로 센다(파이썬 문자열의 자리, 끝은 포함하지 않는다). 찾은 것이 없는 글도 "spans": []로 적는다.
자리는 서로 겹치면 안 된다. 이름이 아닌 것(전화번호 등)으로 가린 자리는 [시작, 끝, "other"]로 적으면 놓침을 셀 때만 쓰고 잘못 가림으로 세지 않는다.
정밀도는 가린 자리에 걸린 이름의 수를 그 수와 잘못 가린 자리의 수를 더한 것으로 나눈다. 한 이름을 여러 토막으로 나눠 내도 한 번만 센다.
"""

import argparse
from collections import defaultdict
import json
from pathlib import Path
import random


def judge(row, spans):
    """글 하나의 셈. 이름은 글자가 모두 가려져야 찾은 것이고, 가린 자리는 어떤 이름과도 겹치지 않으면 잘못 가린 것이다."""
    text, names = row["text"], [n for n in row["names"] if n["role"] != "공인"]
    famous = [n for n in row["names"] if n["role"] == "공인"]
    covered = {i for a, b, *_ in spans for i in range(a, b)}
    gold = {i for n in names for i in range(n["start"], n["end"])}
    found = [all(i in covered or not text[i].isalnum() for i in range(n["start"], n["end"])) for n in names]
    said = [(a, b) for a, b, *kind in spans if kind != ["other"]]
    right = [any(i in gold for i in range(a, b)) for a, b in said]
    hit = sum(any(n["start"] < b and a < n["end"] for a, b in said) for n in names)
    alone = {i for a, b in said for i in range(a, b)}
    helped = sum(
        ok and any(i not in alone and text[i].isalnum() for i in range(n["start"], n["end"]))
        for n, ok in zip(names, found)
    )
    letters = {i for a, b in said for i in range(a, b) if text[i].isalnum()}
    return {
        "names": names,
        "found": found,
        "said": said,
        "right": right,
        "letters": len(letters),
        "good": len(letters & gold),
        "hit": hit,
        "others": len(spans) - len(said),
        "helped": helped,
        "famous": sum(
            not ok and any(n["start"] < b and a < n["end"] for n in famous) for (a, b), ok in zip(said, right)
        ),
    }


def total(judged):
    names, found = sum(len(j["names"]) for j in judged), sum(sum(j["found"]) for j in judged)
    wrong, hit = sum(len(j["right"]) - sum(j["right"]) for j in judged), sum(j["hit"] for j in judged)
    letters, good = sum(j["letters"] for j in judged), sum(j["good"] for j in judged)
    part = lambda a, b: a / b if b else None
    return {
        "names": names,
        "missed": names - found,
        "wrong": wrong,
        "famous": sum(j["famous"] for j in judged),
        "recall": part(found, names),
        "precision": part(hit, hit + wrong),
        "letters": part(good, letters),
    }


def shown(value):
    return "  -  " if value is None else f"{value:.1%}"


def line(title, judged):
    t = total(judged)
    return f"| {title} | {len(judged)} | {t['names']} | {t['missed']} | {shown(t['recall'])} | {t['wrong']} | {shown(t['precision'])} |"


def main():
    ask = argparse.ArgumentParser()
    ask.add_argument("answers")
    ask.add_argument("predictions")
    ask.add_argument("--show", type=int, default=0, help="놓친 이름과 잘못 가린 말을 이만큼씩 보인다")
    ask = ask.parse_args()
    read = lambda path: [json.loads(one) for one in Path(path).read_text(encoding="utf-8").splitlines() if one.strip()]
    rows, given = read(ask.answers), {}
    for one in read(ask.predictions):
        if one["id"] in given:
            raise SystemExit(f"예측에 같은 글이 두 번 있습니다: {one['id']}")
        given[one["id"]] = one["spans"]
    if set(given) != {r["id"] for r in rows}:
        raise SystemExit("예측과 정답의 글이 다릅니다. 찾은 것이 없는 글도 빈 spans로 적어 주세요.")
    for r in rows:
        if any(not 0 <= s[0] < s[1] <= len(r["text"]) for s in given[r["id"]]):
            raise SystemExit(f"글 밖의 자리가 있습니다: {r['id']}")
        order = sorted(s[:2] for s in given[r["id"]])
        if any(one[1] > two[0] for one, two in zip(order, order[1:])):
            raise SystemExit(f"겹친 자리가 있습니다: {r['id']}")
    judged = [(r, judge(r, given[r["id"]])) for r in rows]
    everything = [j for _, j in judged]
    t = total(everything)
    dice, draws = random.Random(0), []
    for _ in range(1000):  # 글을 다시 뽑아 셈이 얼마나 흔들리는지 본다
        draws.append(total(dice.choices(everything, k=len(everything))))
    between = lambda key: " ~ ".join(shown(sorted(d[key] or 0 for d in draws)[at]) for at in (25, 974))
    print(
        f"재현율 {shown(t['recall'])} (95% 구간 {between('recall')}), 정밀도 {shown(t['precision'])} (95% 구간 {between('precision')})"
    )
    print(f"가린 글자 가운데 이름의 글자 {shown(t['letters'])}. 이보다 많이 낮아졌다면 이름 둘레까지 넓게 가린 것이다")
    print(f"잘못 가린 {t['wrong']}곳 가운데 {t['famous']}곳은 역사 인물이나 작품 속 인물이다")
    print(
        f"이름이 아닌 것으로 가린 자리 {sum(j['others'] for j in everything)}곳, 그 덕분에 찾은 이름 {sum(j['helped'] for j in everything)}곳"
    )
    named = [j for j in everything if j["names"]]
    print(f"이름이 있는 글 {len(named)}편 가운데 하나라도 놓친 글 {sum(not all(j['found']) for j in named)}편\n")
    print("| 글의 갈래 | 글 | 이름 | 놓침 | 재현율 | 잘못 가림 | 정밀도 |\n|---|---:|---:|---:|---:|---:|---:|")
    groups = defaultdict(list)
    for r, j in judged:
        groups[r["group"]].append(j)
    for group, some in groups.items():
        print(line(group, some))
    print(line("모두", everything))
    print("\n| 이름의 갈래 | 이름 | 놓침 | 재현율 |\n|---|---:|---:|---:|")
    kinds = defaultdict(list)
    for j in everything:
        for n, ok in zip(j["names"], j["found"]):
            kinds[
                {"외국": "외국 이름", "한글자": "한 글자 이름", "낱말": "보통 낱말과 같은 이름"}.get(
                    n.get("trait"), "그 밖의 이름"
                )
                + (", 성을 떼고 부름" if n["text"] != n["full"] else "")
            ].append(ok)
    for kind, oks in sorted(kinds.items()):
        print(f"| {kind} | {len(oks)} | {len(oks) - sum(oks)} | {shown(sum(oks) / len(oks))} |")
    if ask.show:
        around = lambda text, a, b: (text[max(0, a - 12) : a] + "【" + text[a:b] + "】" + text[b : b + 12]).replace(
            "\n", "/"
        )
        for title, some in (
            (
                "놓친 이름",
                [(r, n["start"], n["end"]) for r, j in judged for n, ok in zip(j["names"], j["found"]) if not ok],
            ),
            ("잘못 가린 말", [(r, a, b) for r, j in judged for (a, b), ok in zip(j["said"], j["right"]) if not ok]),
        ):
            print(f"\n{title} {len(some)}곳")
            for r, a, b in some[: ask.show]:
                print(f"  {r['id']}  {around(r['text'], a, b)}")


if __name__ == "__main__":
    main()
