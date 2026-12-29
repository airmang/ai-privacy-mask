# ai-privacy-mask

[English](README.en.md)

AI 에이전트에 작업 폴더를 넘기기 전에 개인정보를 로컬에서 마스킹·복원해 주는 도구입니다. [RPP](rpp) 규격(JSON-RPC 2.0 over stdio)으로 어떤 에이전트나 앱에도 붙일 수 있으며, CLI에는 Claude Code와 Codex 어댑터가 기본 내장되어 있습니다.

지정한 폴더의 문서에서 이름, 전화번호, 이메일, 주소, 생년월일, 학번, 계좌번호 등을 `[학생1]`, `[전화1]` 같은 태그로 치환한 작업 사본을 만들고, 그 폴더에서 에이전트를 실행합니다. Claude Code 모드에서는 AI로 나가는 API 요청 전체를 로컬에서 가로채 한 번 더 검사·마스킹합니다(Bedrock·Vertex 등 우회 연결은 차단). 에이전트가 만든 결과 파일만 원본 값으로 복원해 원래 폴더 안의 `AI 결과`에 저장하며, 원본은 건드리지 않습니다. 탐지와 치환은 로컬(ONNX NER + 규칙)에서 돌아갑니다. 생년월일은 연도만 가립니다.

```text
원본    김하늘 학생 상담. 어머니 연락처 010-0000-0000.
마스킹  [학생1] 학생 상담. 어머니 연락처 [전화1].
```

초기 실험 버전이라 미탐이 있습니다. 합성 학교 문서 기준 이름 미탐률은 약 7.5%, 명단(`--roster`)을 함께 넘기면 약 2.2% 수준입니다. 어려운 이름을 많이 넣은 다른 글로 재면 약 9%, 명단이 있으면 약 5%를 놓칩니다. 실제 자료에 쓰기 전에 [알려진 한계](docs/막지-못하는-것.md)를 먼저 확인하세요.

이름을 덜 놓치고 덜 잘못 가리게 하는 일을 도와주시면 좋겠습니다. 갈래별 성적과 약점, 도와주실 수 있는 일은 [이름 찾기 모델](docs/이름-찾기-모델.md)에, 같은 자로 재는 시험 글과 채점 도구는 [benchmark](benchmark)에 있습니다.

## 설치

쓰시는 Claude Code나 Codex에 이렇게 말하면 설치하고 지어낸 자료로 확인까지 합니다.

```text
https://github.com/airmang/ai-privacy-mask/blob/main/INSTALL.md 읽고 설치해 줘
```

직접 설치하려면 [uv](https://docs.astral.sh/uv/getting-started/installation/)를 씁니다.

```bash
uv tool install git+https://github.com/airmang/ai-privacy-mask
uv tool upgrade ai-privacy-mask   # 업데이트 시
```

사진 속 이름과 번호까지 가리려면 사진용으로 설치합니다. 받는 부품이 80MB쯤에서 150MB쯤으로 늘어납니다. 얼굴과 손글씨는 가리지 못합니다.

```bash
uv tool install --reinstall "ai-privacy-mask[photo] @ git+https://github.com/airmang/ai-privacy-mask"
```

내장 CLI 런처로 바로 실행할 때는 Claude Code(`2.1.348` 이상) 또는 Codex CLI(`0.177.3` 이상)가 필요하며, 다른 에이전트에 연동하는 방법은 아래 [RPP](#rpp) 섹션과 [rpp/README.md](rpp/README.md)를 참고하세요.

## 사용법

```bash
ai-privacy-mask ./상담자료                      # Claude Code (기본값)
ai-privacy-mask ./상담자료 --app codex          # Codex
ai-privacy-mask ./상담자료 --roster 명단.csv    # 명단(csv, xlsx, xls, cell) 제공 시 탐지율 향상
```

`--` 뒤에 에이전트 옵션을 그대로 넘길 수 있고, 전체 옵션은 `ai-privacy-mask --help`로 확인합니다.

- `.hwpx`, `.xlsx`, `.pptx`, `.docx`, `.txt`, `.md`, `.csv`, `.json`을 지원합니다.
- 한셀 `.cell`과 옛 엑셀 `.xls`는 `.xlsx`로 변환한 사본으로 다루고, 결과도 `.xlsx`로 나옵니다. 한셀 2010 이하에서 저장한 `.cell`은 읽지 못합니다.
- 텍스트가 있는 `.pdf`는 글과 표만 `.md` 사본으로 옮깁니다. PDF 결과물은 복원하지 못하고, 좁은 칸에서 줄이 갈린 이름이나 번호는 일부가 남을 수 있습니다.
- 사진용으로 설치하면 `.png`, `.jpg`, `.webp`, `.bmp`, `.tif`에서 읽은 이름과 번호 자리에 태그를 적은 사본을 넘깁니다. **얼굴, 손글씨, 읽지 못했거나 잘못 읽은 글자는 AI에 그대로 보입니다.** 기본 설치에서는 사진을 넘기지 않습니다.
- 스캔한 PDF, 아이폰 사진(`.heic`), `.hwp`, 암호가 걸린 파일은 작업 사본에서 제외하고 화면에 알립니다.
- 대화 중 누락된 값은 `가려: 김하늘`, 앞으로 가리지 않을 단어는 `풀어: 하늘`을 입력해 조정할 수 있습니다. 이미 가려서 보낸 말은 풀 수 없습니다. (Claude Code에서는 뒤늦게 추가한 이름도 다음 요청부터 이전 대화 맥락까지 소급 마스킹됩니다.)
- 이전 대화를 이어서 열 때도 `claude --resume` 대신 `ai-privacy-mask <폴더> -- --continue`로 실행해야 마스킹이 유지됩니다.
- Codex 모드에서는 마스킹된 프롬프트를 바로 전송하고, 전송한 내용을 화면에 보여 줍니다. API 키 로그인에서는 첫 프롬프트에서 한 번 `ㅇ` 입력을 요구할 수 있습니다.
- 치환 매핑(이름 주변 문장 일부 포함)과 작업 사본은 `~/.aegis`(`--home`으로 변경 가능)에 평문으로 남습니다. 작업 후 필요하면 직접 삭제하세요.
- 테스트용 샘플 파일은 [example/](example)에 있습니다.

## 현재 상태

- 한국어 학교 문서 기준으로 학습·평가했고, 다른 도메인 정확도는 아직 확인하지 않았습니다.
- `0.1.4` 기준 macOS의 실제 Claude Code 환경에서 대화형·비대화형 실행 검증을 마쳤습니다(API 요청 41건 유출 없음, 결과 파일 복원 확인).
- Windows와 macOS에서 `0.1.4` 대화형 실행을 확인했습니다. Claude Code는 `0.1.5`부터 세 운영체제의 자동 시험만 거쳤습니다.
- `0.1.9`는 macOS의 실제 Codex(ChatGPT 로그인)에서 대화형·비대화형 실행을 확인했습니다. Windows의 Codex는 미검증입니다.
- `0.1.11`은 macOS의 실제 Claude Code와 Codex에서 PDF·xls·cell을 비대화형으로 한 번씩 확인했습니다.
- `0.1.12`는 macOS의 실제 Claude Code와 Codex에서 기본 설치와 사진용을 비대화형으로 한 번씩 확인했습니다. 휴대폰으로 찍은 사진과 Windows의 실제 앱은 미검증입니다.
- 상세 미탐률과 잠재적 유출 경로는 [docs/막지-못하는-것.md](docs/막지-못하는-것.md), 버전별 변경 사항은 [CHANGELOG.md](CHANGELOG.md)를 참고하세요.

## RPP

마스킹 엔진과 에이전트 사이의 통신은 [RPP (Reversible Pseudonymization Protocol)](rpp) 초안 0.3으로 분리되어 있습니다.

- JSON-RPC 2.0 표준 입출력으로 마스킹 엔진을 호출하면 어떤 에이전트나 앱에도 연동할 수 있습니다. 연동 방법과 적합성 테스트는 [rpp/README.md](rpp/README.md)에 있습니다.
- 반대로 RPP 호환 마스킹 엔진을 따로 구현했다면 `--guard` 옵션으로 교체해 쓸 수 있습니다.

## 이슈 및 PR

버그 리포트, 오탐·미탐 사례, Windows의 Codex 실행 검증이나 타 도메인·에이전트 지원은 [Issues](https://github.com/airmang/ai-privacy-mask/issues)와 PR로 받습니다. 이슈 작성 시 실제 개인정보는 올리지 마세요. 개인정보가 새는 길을 찾으셨다면 이슈 대신 [SECURITY.md](SECURITY.md)대로 알려 주세요.

## 라이선스

- 본체: [AGPL-3.0](LICENSE)
- `rpp/`, `benchmark/`: [Apache-2.0](rpp/LICENSE)
- 모델 및 데이터셋 출처: [NOTICE.md](NOTICE.md)
