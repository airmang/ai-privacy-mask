# ai-privacy-mask

[English](README.en.md)

[![test](https://github.com/airmang/ai-privacy-mask/actions/workflows/test.yml/badge.svg)](https://github.com/airmang/ai-privacy-mask/actions/workflows/test.yml) [![PyPI](https://img.shields.io/pypi/v/ai-privacy-mask)](https://pypi.org/project/ai-privacy-mask/)

AI에게 파일을 맡기기 전에 이름, 전화번호, 학번 같은 개인정보를 내 PC에서 가려 주는 터미널 도구입니다. 폴더를 지정하면 개인정보를 `[학생1]`, `[전화1]` 같은 태그로 바꾼 사본을 만들고, 그 사본에서 Claude Code나 Codex를 실행합니다. AI가 만든 결과 파일에서는 태그를 원래 값으로 되돌립니다. 한국 학교 문서를 기준으로 만들었습니다. 다른 에이전트에도 연동할 수 있는 공개 규격 초안 [RPP](#다른-에이전트-연동)를 함께 제공합니다.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/before-after-dark.png">
  <img width="680" src="docs/images/before-after-light.png" alt="원본의 김하늘과 010-0000-0000이 AI가 읽는 사본에서는 [학생1]과 [전화1]로 바뀌고, AI가 작성한 글이 내 폴더에 저장될 때는 다시 김하늘과 010-0000-0000으로 돌아온다. 가상의 자료.">
</picture>

개인정보를 찾고 바꾸는 작업은 PC 안에서 이루어지며, 원본 파일은 수정하지 않습니다. 이름을 더 찾도록 학교 서버(`SCHOOL_LLM_URL`)를 따로 연결한 경우에만 글을 그 서버로 보냅니다.

> [!IMPORTANT]
> 아직 초기 버전이며, **찾지 못한 이름은 그대로 AI에 전달됩니다.** 어려운 이름이 많은 가상의 학교 문서로 [측정했을 때](#정확도) 이름의 약 11%를 놓쳤고, 문서에 나오는 학생을 모두 명단으로 제공했을 때는 약 7%를 놓쳤습니다. 실제 자료에서의 비율은 확인하지 못했습니다. 사용하기 전에 [알려진 한계](docs/막지-못하는-것.md)를 꼭 확인해 주세요.

## 설치

PC 터미널에서 Claude Code나 Codex를 열고 아래 문장을 붙여 넣으세요. 설치부터 가상 자료를 이용한 확인까지 진행합니다. 설치 중인 대화에는 마스킹이 적용되지 않으니 실제 자료는 올리지 마세요.

```text
https://github.com/airmang/ai-privacy-mask/blob/main/INSTALL.md 읽고 설치해 줘
```

<details>
<summary>직접 설치</summary>

[uv](https://docs.astral.sh/uv/getting-started/installation/)와 Claude Code(2.1.348 이상) 또는 Codex CLI(0.177.3 이상)가 필요합니다.

```bash
uv tool install ai-privacy-mask
uv tool upgrade ai-privacy-mask   # 업데이트
```

0.1.12까지 GitHub 주소로 설치했다면 처음 한 번은 `uv tool install --reinstall ai-privacy-mask`로 업데이트합니다.

사진 속 이름과 번호도 가리려면 `[photo]` 옵션으로 설치합니다. 내려받는 용량이 약 80MB에서 150MB로 늘어납니다. 얼굴과 손글씨, 인식하지 못했거나 잘못 인식한 글자는 가리지 못합니다.

```bash
uv tool install --reinstall "ai-privacy-mask[photo]"
```

</details>

## 사용법

AI에게 맡길 파일만 별도 폴더에 모은 뒤 터미널에서 실행합니다. 하위 폴더의 파일도 모두 포함되므로 학생 명단은 폴더 밖에 두세요.

```bash
ai-privacy-mask ./상담자료                      # Claude Code
ai-privacy-mask ./상담자료 --app codex          # Codex
ai-privacy-mask ./상담자료 --app claude-desktop # Claude 데스크톱 앱의 Code 탭
ai-privacy-mask ./상담자료 --roster 명단.csv    # 명단을 제공하면 놓치는 이름이 줄어듭니다
```

이후에는 평소처럼 작업을 요청하면 됩니다. 결과는 해당 폴더 안의 `AI 결과`에 저장됩니다. AI가 태그를 잘못 옮기면 이름이 바뀌거나 태그가 남을 수 있으므로, 사용하기 전에 원본과 대조해 주세요. 연습용 가상 자료는 [example](example)에 있습니다.

- **이 명령으로 연 대화에만 마스킹이 적용됩니다.** 이전 대화를 이어갈 때도 `claude --resume`이나 `codex resume` 대신 아래 명령을 사용하세요.
  - Claude Code: `ai-privacy-mask ./상담자료 -- --continue`
  - Codex: `ai-privacy-mask ./상담자료 --app codex -- resume --last`
- **Claude 데스크톱 앱**은 명령이 알려 주는 폴더를 Code 탭에서 직접 엽니다. 쓰는 동안 명령을 실행한 창을 열어 두세요. 다른 폴더의 대화, 채팅 탭과 Cowork, 음성 입력은 마스킹되지 않습니다. Team과 Enterprise 계정에서는 쓸 수 없습니다. Windows에서 확인했고 macOS에서는 아직 확인하지 못했습니다.
- **Claude Code와 Claude 데스크톱 앱에서는 AI로 보내기 전에 확인 카드가 나옵니다.** 가린 이름과, 가리지 않았지만 이름일 수 있는 말을 보여 줍니다. 빠진 이름을 적으면 함께 가리고, `이대로 보내기`를 선택해야 전송됩니다. 처음 보낼 때와 새 파일이나 새 이름이 들어왔을 때만 나옵니다. 도구가 알아채지 못한 이름은 카드에도 나오지 않으므로 사본을 열어 함께 확인해 주세요. Codex와 `-p` 실행에는 아직 없습니다.

  <img width="560" src="docs/images/confirm-card.png" alt="Claude 데스크톱 앱의 확인 카드. 가리지 않았지만 이름일 수 있는 말로 '소리'를 앞뒤 글과 함께 보여 주고, 가린 이름 홍가온, 서다온, 민하람을 적은 뒤 이대로 보내기, 이 1개도 가리기, 가린 글 열기, 보내지 않기 가운데 고르게 한다.">

  <sub>Windows의 Claude 데스크톱 앱 화면. 이름과 자료는 모두 가상입니다.</sub>

- 가려지지 않은 이름을 발견하면 대화창에 `가려: 김하늘`을 입력하세요. 다음 요청부터 적용되며, 이미 전송된 내용은 되돌릴 수 없습니다.
- 가릴 필요가 없는 단어는 `풀어: 하늘`을 입력해 제외할 수 있습니다. 이미 가려서 전송한 단어에는 적용되지 않습니다.
- Codex로 실행하면 Codex에 따로 등록한 다른 훅도 승인 없이 실행됩니다.
- 원래 값과 태그의 대응표, 마스킹된 사본은 `~/.aegis`에 암호화되지 않은 상태로 저장됩니다. 지금까지 작업한 모든 폴더의 자료가 함께 있으므로, 결과를 모두 옮기고 이어갈 대화가 없을 때 삭제하세요.

### AI 앱 없이 사본 만들기

ChatGPT 웹처럼 파일을 직접 올리는 서비스에 쓸 때는 마스킹된 사본만 만들고, 받은 파일을 되돌릴 수 있습니다. 대화창에 직접 입력한 내용은 마스킹되지 않습니다. 자세한 사용법은 [사본 만들기](docs/사본-만들기.md)에 있습니다.

```bash
ai-privacy-mask copy ./상담자료                  # 마스킹된 사본 만들기
ai-privacy-mask restore ./상담자료 받은파일.hwpx  # 원래 값으로 되돌리기
```

## 정확도

가상의 학교 문서 553편(이름 1,136곳)으로 0.2.1을 측정한 값입니다. 찾기 어려운 이름을 일부러 많이 넣었습니다.

| | 학생 명단 없이 | 학생 명단을 넣고 |
|---|---:|---:|
| 글에 나온 이름 중 가린 비율 | 89.4% | 93.1% |
| 이름으로 보고 가린 것 중 실제 이름의 비율 | 93.4% | 93.2% |

평가용 문서와 채점 도구를 [공개](benchmark)하고 있어 같은 값을 직접 확인할 수 있습니다. 성을 떼고 부른 한 글자 이름과 단어로도 쓰이는 이름에 특히 약합니다. 이름의 종류별 값은 [이름 찾기 모델](docs/이름-찾기-모델.md#성적)에 있습니다.

## 지원 범위

이름, 전화번호, 이메일, 주소, 생년월일(연도만), 학번, 계좌번호 등을 찾아 가립니다. 위에 적은 비율은 이름만 측정한 값입니다.

| 파일 형식 | 처리 방식 |
|---|---|
| 한글 `.hwpx`, 엑셀 `.xlsx`, 워드 `.docx`, 파워포인트 `.pptx`, `.txt` `.md` `.csv` `.json` | 같은 형식의 마스킹 사본 생성 |
| 한셀 `.cell`, 이전 엑셀 `.xls` | `.xlsx`로 변환한 사본 생성, 결과도 `.xlsx`로 저장. `.xls`의 수식은 계산된 값으로 바뀌고 그림과 차트는 제외 |
| 텍스트가 포함된 `.pdf` | 글과 표만 추출한 사본 생성. 검은 칸으로 덮은 글자도 추출될 수 있음 |
| 사진 `.png` `.jpg` `.webp` `.bmp` `.tif` | 기본 설치에서는 제외. `[photo]` 설치 시 인식한 이름과 번호를 가린 사본 생성. **얼굴, 손글씨, 인식하지 못했거나 잘못 인식한 글자는 그대로 노출** |
| 이전 한글 `.hwp`, 한셀 2010 이하 `.cell`, 스캔한 PDF, 아이폰 사진 `.heic`, 암호가 걸린 파일 | 작업에서 제외하고 화면에 안내 |

한글과 엑셀 문서에 삽입된 그림은 AI가 열지 못하도록 차단하지만 사본에는 그대로 남습니다. 마스킹된 사본을 다른 사람에게 전달하지 마세요.

## 작동 방식

파일을 가려도 대화창에 입력한 내용이나 명령 실행 결과에 이름이 포함될 수 있습니다. 그래서 Claude Code와 Codex가 AI에 보내는 내용도 이 도구를 거치도록 설정해, 전송 직전에 한 번 더 검사합니다. Bedrock이나 Vertex처럼 중간에서 검사할 수 없는 연결은 실행하지 않습니다. 앱이 제조사로 보내는 사용 기록은 검사 대상이 아닙니다. 운영체제 수준의 격리도 아니므로, AI가 만든 프로그램이 인터넷으로 직접 보내는 내용은 막지 못합니다.

이름은 약 15MB 크기의 한국어 모델과 규칙을 함께 사용해 찾습니다. 학교 문서로 학습하고 평가했으며, 병원이나 회사 문서에서의 정확도는 확인하지 않았습니다. 버전별 검증 환경은 [확인한 것](docs/막지-못하는-것.md#확인한-것)을 참고하세요. Windows의 실제 Codex 환경은 아직 검증하지 않았습니다.

원래 값으로 되돌릴 수 있는 자료는 가린 뒤에도 개인정보에 해당할 수 있습니다. 이 도구를 사용하는 것만으로 개인정보보호법이나 기관 지침을 준수했다고 볼 수 없습니다.

## 기여

이름을 놓치거나 잘못 가린 사례를 [이슈](https://github.com/airmang/ai-privacy-mask/issues)로 알려 주시면 큰 도움이 됩니다. 같은 문제가 재현되는 가상의 문장을 한두 줄 적어 주세요. 코드를 고치는 방법은 [기여 안내](CONTRIBUTING.md)에 있습니다. **실제 이름, 번호, 상담 내용, 화면 캡처는 올리지 마세요.** 이름 찾기 모델 개선에는 [채점 도구와 평가용 문서 553편](benchmark)을 활용할 수 있습니다. 개인정보가 유출되는 경로를 발견했다면 이슈 대신 [보안 신고 절차](SECURITY.md)를 이용해 주세요.

## 다른 에이전트 연동

마스킹 엔진과 에이전트 사이의 통신은 [RPP](rpp/README.md)(Reversible Pseudonymization Protocol) 규격 초안으로 분리되어 있습니다. JSON-RPC 2.0 표준 입출력으로 다른 에이전트나 앱에 연동할 수 있고, `--guard` 옵션으로 직접 만든 마스킹 엔진을 사용할 수도 있습니다.

자신의 프로그램에서 마스킹 엔진만 사용하려면 설치 후 아래 명령을 하위 프로세스로 실행합니다. 연결하는 코드는 [예제](rpp/examples/host.py)를 참고하세요.

```bash
ai-privacy-mask-guard --home ./대응표
```

## 라이선스

- [Apache-2.0](LICENSE) (0.1.12까지는 AGPL-3.0)
- 포함된 모델, 글꼴, 데이터의 출처와 라이선스: [NOTICE.md](NOTICE.md)
- 버전별 변경 사항: [CHANGELOG.md](CHANGELOG.md)
