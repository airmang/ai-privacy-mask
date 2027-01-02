# 담은 것의 출처

ai-privacy-mask의 코드는 Apache-2.0([LICENSE](LICENSE))입니다. Copyright 2026 airmang

`ai_privacy_mask/protocol.json`은 RPP 공개 초안 0.3의 메시지 정의이고 Apache-2.0입니다.

## 이름 찾기 모델 (`ai_privacy_mask/names`)

Apache-2.0([LICENSE](ai_privacy_mask/names/LICENSE)). [monologg/koelectra-small-v3-discriminator](https://huggingface.co/monologg/koelectra-small-v3-discriminator)를 학교 글로 가르치고 onnx INT8로 바꾼 것입니다. `tokenizer.json`은 [Timu-code/hahoe-ko-pii-ner](https://huggingface.co/Timu-code/hahoe-ko-pii-ner)의 것을 바꾸지 않고 담았고, 한 낱말만 든 글의 보정은 그 모델을 추가 학습하던 앞 판에서 옮겼습니다. 그 모델의 바탕은 [atonlee/koelectra-ko-pii-ner](https://huggingface.co/atonlee/koelectra-ko-pii-ner)입니다.

| 학습에 쓴 자료 | 만든 곳 | 라이선스 |
|---|---|---|
| [KDPII](https://doi.org/10.5281/zenodo.10968609) | Yonsei University Hansaem Kim's Lab, TSCIENTIFIC Co., Ltd. | [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/) |
| [korean-pii-dataset](https://huggingface.co/datasets/townboy/korean-pii-dataset) | townboy | CC BY 4.0 |
| [privacy-filter-openpii-masking](https://huggingface.co/datasets/BCCard/privacy-filter-openpii-masking) (앞 판의 바탕 모델이 씀) | BCCard. [ai4privacy](https://huggingface.co/ai4privacy)의 pii-masking-openpii-1.5m에서 나옴 | CC BY 4.0 |
| [mecab-ko-dic 2.1.1](https://bitbucket.org/eunjeon/mecab-ko-dic/)의 낱말 통계 | Yongwoon Lee, Yungho Yu | Apache-2.0 |
| 학교 글 4,550편과 한 글자 이름 글 | 지어낸 이름과 글 | 이 저장소 |
| 학교 글 19,146편 | [Qwen](https://huggingface.co/Qwen) 모델(Qwen4-35B-A3B)이 지은 글에 지어낸 이름을 넣음 | 이 저장소 |

학습 때 [klue/roberta-large](https://huggingface.co/klue/roberta-large)와 [kakaobank/kf-deberta-base](https://huggingface.co/kakaobank/kf-deberta-base)(MIT)로 만든 모델 둘의 판정을 따라 배우게 했습니다. klue/roberta-large의 페이지에는 라이선스가 적혀 있지 않고, KLUE 저장소는 CC BY-SA 4.0입니다. koelectra-small-v3의 페이지에도 라이선스가 없고, 만든 이의 [저장소](https://github.com/monologg/KoELECTRA)는 Apache-2.0입니다. 큰 모델의 가중치와 위 자료의 본문은 담지 않았습니다.

`nouns.txt.gz`(보통 명사 목록)는 [은전한닢 mecab-ko-dic 2.1.1](https://bitbucket.org/eunjeon/mecab-ko-dic/downloads/)(Yongwoon Lee, Yungho Yu, Apache-2.0)의 일반 명사와 부사에서 한글 2~4자 낱말만 뽑아 고쳐 담은 것입니다.

`figures.txt.gz`(역사 인물 이름 목록)는 [위키데이터](https://www.wikidata.org/)의 구조화 자료([CC0 1.0](https://creativecommons.org/publicdomain/zero/1.0/deed.ko))에서 이름만 뽑은 것입니다.

## 글자 읽기 모델 (`ai_privacy_mask/ocr`)

Apache-2.0([LICENSE](ai_privacy_mask/ocr/LICENSE)). [PaddleOCR](https://github.com/PaddlePaddle/PaddleOCR)의 PP-OCR 모델을 [RapidOCR](https://github.com/RapidAI/RapidOCR) v3.10이 onnx로 바꾼 것입니다. 하는 셈은 그대로 두고 빨리 도는 꼴로 다시 적었습니다.

## 글꼴 (`ai_privacy_mask/label.woff2`)

사진에 표시를 적는 [Pretendard](https://github.com/orioncactus/pretendard) SemiBold. SIL Open Font License 1.1([label.LICENSE](ai_privacy_mask/label.LICENSE)).

## 이름 찾기 시험 (`benchmark`)

지어낸 학교 글과 채점 도구이고 Apache-2.0([LICENSE](LICENSE))입니다. 글은 AI가 지었습니다.

깔 때 함께 내려받는 파이썬 패키지는 이 저장소에 담지 않았고, 저마다의 라이선스를 따릅니다.
