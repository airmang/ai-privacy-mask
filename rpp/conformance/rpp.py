"""두 시험기가 쓰는 RPP 0.3의 꼴 검사. protocol.json에 쓰인 스키마 어휘만 다룬다."""
import json
from pathlib import Path, PurePosixPath, PureWindowsPath
import re

SPEC = json.loads((Path(__file__).resolve().parents[1] / "spec/0.3/protocol.json").read_text(encoding="utf-8"))
METHODS = SPEC["methods"]
TYPES = {"object": dict, "array": list, "string": str, "boolean": bool, "integer": int, "null": type(None)}


def valid(schema, value):
    if "$ref" in schema and not valid(SPEC["$defs"][schema["$ref"].split("/")[-1]], value):
        return False
    if "type" in schema:
        types = schema["type"]
        if not isinstance(types, list):
            types = [types]
        if not any(type(value) is TYPES[t] or
                   (t == "integer" and isinstance(value, float) and value.is_integer()) for t in types):
            return False
    if "const" in schema and (type(value) is not type(schema["const"]) or value != schema["const"]):
        return False
    if "enum" in schema and value not in schema["enum"]:
        return False
    if "anyOf" in schema and not any(valid(option, value) for option in schema["anyOf"]):
        return False
    if "if" in schema and valid(schema["if"], value) and not valid(schema["then"], value):
        return False
    if isinstance(value, dict):
        if not schema.get("minProperties", 0) <= len(value) <= schema.get("maxProperties", len(value)):
            return False
        if not value.keys() >= set(schema.get("required", [])):
            return False
        for key, others in schema.get("dependentRequired", {}).items():
            if key in value and not value.keys() >= set(others):
                return False
        for key, part in value.items():
            if "propertyNames" in schema and not valid(schema["propertyNames"], key):
                return False
            rule = schema.get("properties", {}).get(key, schema.get("additionalProperties"))
            if rule is False or (rule and not valid(rule, part)):
                return False
    if isinstance(value, list):
        if not schema.get("minItems", 0) <= len(value) <= schema.get("maxItems", len(value)):
            return False
        if "items" in schema and not all(valid(schema["items"], item) for item in value):
            return False
        if schema.get("uniqueItems") and len(value) != len(set(value)):
            return False
    if isinstance(value, str):
        if not schema.get("minLength", 0) <= len(value) <= schema.get("maxLength", len(value)):
            return False
        if "pattern" in schema and not re.fullmatch(schema["pattern"], value):
            return False
    return "minimum" not in schema or value >= schema["minimum"]


def absolute(path):
    return PurePosixPath(path).is_absolute() or PureWindowsPath(path).is_absolute()


def params_ok(method, params):
    if not valid(METHODS[method]["params"], params):
        return False
    # $defs/id·fileIn, mask.hints, teach.roster의 주석도 요청 조건이다.
    texts = params.get("texts", {})
    if "hints" in params and not params["hints"].keys() <= texts.keys():
        return False
    ids = set(texts) if isinstance(texts, dict) else set()
    for file in params.get("files", []):
        if file["id"] in ids or not absolute(file["path"]):
            return False
        if "out" in file and not absolute(file["out"]):
            return False
        ids.add(file["id"])
    return not params.get("roster") or absolute(params["roster"])


def features_for(method, params):
    # 선택 기능은 값이 false거나 비어 있어도 인자를 보냈으면 부른 것이다.
    spec = METHODS[method]
    fields = spec["params"]["properties"]
    return {item["feature"] for item in [spec, *(fields[k] for k in params if k in fields)] if "feature" in item}
