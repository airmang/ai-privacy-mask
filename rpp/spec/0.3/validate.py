"""vectors.json의 주고받기가 protocol.json의 꼴에 맞는지 본다. python validate.py"""
import json
import sys
from pathlib import Path

from jsonschema import Draft202012Validator

here = Path(__file__).parent
protocol = json.loads((here / "protocol.json").read_text(encoding="utf-8"))
vectors = json.loads((here / "vectors.json").read_text(encoding="utf-8"))
codes = {e["code"]: e["name"] for e in protocol["errors"]}
bad = 0
drafts = {}
reals = [p["real"] for y in vectors["exchanges"] if y["method"] == "review" for p in y["result"]["pairs"]]
for n, x in enumerate(vectors["exchanges"]):
    method = protocol["methods"][x["method"]]
    checks = [("params", x["params"])] + ([("result", x["result"])] if "result" in x else [])
    for part, value in checks:
        schema = {**method[part], "$defs": protocol["$defs"]}
        for error in Draft202012Validator(schema).iter_errors(value):
            bad += 1
            print(f"{n} {x['method']} {part}: {error.message}")
    if "error" in x and codes.get(x["error"]["code"]) != x["error"]["message"]:
        bad += 1
        print(f"{n} {x['method']} error: 모르는 오류 코드")
    result = x.get("result", {})
    if x["method"] == "mask" and "draft" in result:
        drafts[result["draft"]] = {f["id"] for f in x["params"].get("files", [])}
    if x["method"] == "review" and x["params"].get("preview"):
        if set(result.get("previews", {})) != drafts.get(x["params"]["draft"]):
            bad += 1
            print(f"{n} review: 미리보기 파일 id 불일치")
    # 사람에게만 보이는 review에서도 미리보기에는 가린 글만 들어간다.
    text = json.dumps(result if method["side"] == "host" else result.get("previews", {}), ensure_ascii=False)
    if any(real in text for real in reals):
        bad += 1
        print(f"{n} {x['method']}: 가린 답에 실제 값이 있다")
print(f"{len(vectors['exchanges'])}개 주고받기, 어긋남 {bad}")
sys.exit(1 if bad else 0)
