# 담은 것의 출처

`ai_privacy_mask/protocol.json`은 RPP 공개 초안 0.3의 메시지 정의이고 Apache-2.0입니다.

## 이름 찾기 모델 (`ai_privacy_mask/names`)

Apache-2.0([LICENSE](ai_privacy_mask/names/LICENSE)). [Timu-code/hahoe-ko-pii-ner](https://huggingface.co/Timu-code/hahoe-ko-pii-ner)의 가중치를 학교 글로 추가 학습하고 onnx INT8로 바꾼 것입니다. `tokenizer.json`은 바꾸지 않았습니다. 바탕 모델은 [atonlee/koelectra-ko-pii-ner](https://huggingface.co/atonlee/koelectra-ko-pii-ner)와 [monologg/koelectra-small-v3-discriminator](https://huggingface.co/monologg/koelectra-small-v3-discriminator)입니다.

| 학습에 쓴 자료 | 만든 곳 | 라이선스 |
|---|---|---|
| [KDPII](https://doi.org/10.5281/zenodo.10968609) | Yonsei University Hansaem Kim's Lab, TSCIENTIFIC Co., Ltd. | [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/) |
| [korean-pii-dataset](https://huggingface.co/datasets/townboy/korean-pii-dataset) | townboy | CC BY 4.0 |
| privacy-filter-openpii-masking (바탕 모델이 씀) | BCCard | CC BY 4.0 |
| [mecab-ko-dic 2.1.1](https://bitbucket.org/eunjeon/mecab-ko-dic/)의 낱말 통계 | Yongwoon Lee, Yungho Yu | Apache-2.0 |
| 학교 글 4,550편 | 지어낸 이름과 글 | 이 저장소 |

추가 학습 때 [klue/roberta-large](https://huggingface.co/klue/roberta-large)로 만든 모델의 판정을 따라 배우게 했습니다. 그 가중치와 위 자료의 본문은 담지 않았습니다.

깔 때 함께 내려받는 파이썬 패키지는 이 저장소에 담지 않았고, 저마다의 라이선스를 따릅니다.
