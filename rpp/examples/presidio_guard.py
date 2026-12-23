"""Presidio로 영어 개인정보를 찾는 RPP 0.3 가리개.

uv run --no-project --python 3.12 --with presidio-analyzer --with "https://github.com/explosion/spacy-models/releases/download/en_core_web_sm-3.8.0/en_core_web_sm-3.8.0-py3-none-any.whl" python examples/presidio_guard.py --home <폴더>
"""

import os

import text_guard


def main():
    # 전자우편 검사는 tldextract에 든 도메인 목록만 쓴다.
    os.environ["TLDEXTRACT_PUBLIC_SUFFIX_LIST_URLS"] = ""
    os.environ["TLDEXTRACT_CACHE"] = ""
    from presidio_analyzer import AnalyzerEngine
    from presidio_analyzer.nlp_engine import SpacyNlpEngine
    from spacy.util import is_package

    model = "en_core_web_sm"
    if not is_package(model):  # Presidio가 없는 모델을 내려받기 전에 멈춘다.
        raise SystemExit(f"{model} 모델이 필요합니다.")
    nlp = SpacyNlpEngine(models=[{"lang_code": "en", "model_name": model}])
    analyzer = AnalyzerEngine(nlp_engine=nlp)
    kinds = {name: name.replace("_", "") for name in analyzer.get_supported_entities("en")}

    def find(text):
        return [(r.start, r.end, kinds[r.entity_type])
                for r in analyzer.analyze(text=text, language="en")]

    # 따로 지정한 값(hide)의 기본 종류는 PERSON이다.
    text_guard.main(find, sorted(kinds.values(), key=lambda k: (k != "PERSON", k)))


if __name__ == "__main__":
    main()
