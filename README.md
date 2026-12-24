# ai-privacy-mask

[English](README.en.md)

Claude Code나 Codex에 작업 폴더를 넘기기 전에 개인정보를 로컬에서 마스킹해 주는 CLI 래퍼입니다.

지정한 폴더의 문서에서 이름, 전화번호, 이메일, 주소, 생년월일, 학번을 `[학생1]`, `[전화1]` 같은 태그로 치환한 작업 사본을 만들고, 그 폴더에서 에이전트를 실행합니다. 에이전트가 만든 결과 파일만 원본 값으로 복원해 원래 폴더 안의 `AI 결과`에 저장합니다. 원본은 건드리지 않으며, 탐지와 치환은 전부 로컬(ONNX NER + 규칙)에서 돌아갑니다.

```text
원본    김하늘 학생 상담. 어머니 연락처 010-0000-0000.
마스킹  [학생1] 학생 상담. 어머니 연락처 [전화1].
```

초기 실험 버전이라 미탐이 있습니다. 합성 학교 문서 기준 이름 미탐률은 약 7.5%, 명단(`--roster`)을 함께 넘기면 약 2.2% 수준입니다. 실제 자료에 쓰기 전에 [알려진 한계](docs/막지-못하는-것.md)를 먼저 확인하세요.

## 설치

[uv](https://docs.astral.sh/uv/getting-started/installation/)와 Claude Code(또는 Codex) CLI가 필요합니다.

```bash
uv tool install git+https://github.com/airmang/ai-privacy-mask
```

## 사용법

```bash
ai-privacy-mask ./상담자료                      # Claude Code (기본값)
ai-privacy-mask ./상담자료 --app codex          # Codex
ai-privacy-mask ./상담자료 --roster 명단.csv    # 명단(csv, xlsx) 제공 시 탐지율 향상
```

`--` 뒤에 에이전트 옵션을 그대로 넘길 수 있고, 전체 옵션은 `ai-privacy-mask --help`로 확인합니다.

- `.hwpx`, `.xlsx`, `.pptx`, `.txt`, `.md`, `.csv`, `.json`을 지원합니다. 이미지와 PDF는 작업 사본에서 제외됩니다.
- 대화 중 누락된 값은 `가려: 김하늘`, 잘못 마스킹된 단어는 `풀어: 하늘`을 입력해 바로 조정할 수 있습니다.
- Codex 모드에서는 마스킹된 프롬프트를 먼저 확인하고 `ㅇ`을 입력해야 전송됩니다.
- 치환 매핑과 작업 사본은 `~/.aegis`(`--home`으로 변경 가능)에 평문으로 남습니다. 작업 후 필요하면 직접 삭제하세요.
- 테스트용 샘플 파일은 [example/](example)에 있습니다.

## 현재 상태

- 한국어 학교 문서 기준으로 학습·평가했고, 다른 도메인 정확도는 아직 확인하지 않았습니다.
- 패키징된 CLI는 Windows의 Claude Code 환경에서만 실행을 확인했습니다. macOS와 Codex 연동은 패키징 상태에서 미검증입니다.
- 상세 미탐률과 잠재적 유출 경로는 [docs/막지-못하는-것.md](docs/막지-못하는-것.md)를 참고하세요.

## RPP

마스킹 엔진과 에이전트 런처 사이의 통신은 [RPP (Reversible Pseudonymization Protocol)](rpp) 초안 0.3으로 분리되어 있습니다. 규격을 구현한 별도 엔진이 있다면 `--guard` 옵션으로 바꿔 쓸 수 있습니다.

## 이슈 및 PR

버그 리포트, 오탐·미탐 사례, macOS/Codex 실행 검증이나 타 도메인·에이전트 지원은 [Issues](https://github.com/airmang/ai-privacy-mask/issues)와 PR로 받습니다. 이슈 작성 시 실제 개인정보는 올리지 마세요.

## 라이선스

- 본체: [AGPL-3.0](LICENSE)
- `rpp/`: [Apache-2.0](rpp/LICENSE)
- 모델 및 데이터셋 출처: [NOTICE.md](NOTICE.md)
