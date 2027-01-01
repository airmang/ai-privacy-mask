# 기여 안내

> **실제 이름, 번호, 상담 내용, 화면 캡처를 올리지 마세요.** 이슈와 PR, 시험 파일 모두 가상의 자료만 씁니다.

## 이슈

이름을 놓치거나 잘못 가린 문장을 한두 줄로 적어 주세요. 실제 이름을 가상의 이름으로 바꾼 뒤에도 같은 문제가 나오는지 확인해 주세요. 개인정보가 유출되는 경로는 이슈 대신 [보안 신고 절차](SECURITY.md)로 알려 주세요.

## 개발 환경

Python 3.12 이상과 [uv](https://docs.astral.sh/uv/getting-started/installation/)가 필요합니다. Windows에서 시험을 돌리려면 Node.js도 있어야 합니다.

```bash
uv venv
uv pip install -e ".[photo]" pytest
uv run --no-sync pytest tests rpp/tests
```

`[photo]` 없이 설치하면 사진을 다루는 시험은 건너뜁니다. `athena`로 표시한 시험은 아테나 앱이 있어야 하므로 이 저장소에서는 항상 건너뜁니다.

## PR

- 버그를 고칠 때는 고치기 전에 실패하는 시험을 함께 넣어 주세요.
- 이름 찾기를 바꾸면 [benchmark](benchmark)로 바꾸기 전과 후를 재서 PR에 적어 주세요. 놓친 이름과 잘못 가린 단어를 모두 봅니다.
- 특정 단어를 예외 목록에 더하는 방식은 받지 않습니다. 같은 종류의 문장에서 모두 나아지는 방법을 찾아 주세요.
- 새 의존성은 Apache-2.0과 함께 배포할 수 있는 라이선스여야 합니다.

`ai_privacy_mask`의 코드는 [아테나](https://github.com/airmang/athena-agent)와 함께 씁니다. 받은 PR은 원본에 옮긴 뒤 다음 버전에 반영하므로, 그대로 합치지 않을 수 있습니다.

English issues and pull requests are welcome.
