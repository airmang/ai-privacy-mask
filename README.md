# ai-privacy-mask

[English](README.en.md)

AI에게 파일을 맡기기 전에 이름, 전화번호, 학번 같은 개인정보를 내 PC에서 가려 주는 터미널 도구입니다. 폴더를 지정하면 찾은 개인정보를 `[학생1]`, `[전화1]`로 바꾼 사본을 만들고, 거기서 Claude Code나 Codex를 엽니다. AI가 만든 결과 파일에서는 표시를 진짜 값으로 되돌립니다. 한국 학교 문서에 맞춰 만들었습니다.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/before-after-dark.png">
  <img width="680" src="docs/images/before-after-light.png" alt="원본의 김하늘과 010-0000-0000이 AI가 읽는 사본에서는 [학생1]과 [전화1]로 바뀌고, AI가 쓴 글이 내 폴더에 돌아올 때는 다시 김하늘과 010-0000-0000이 된다. 지어낸 자료.">
</picture>

이름과 번호를 찾고 바꾸는 일은 PC 안에서 합니다. 원본 파일은 건드리지 않습니다.

> [!IMPORTANT]
> 아직 초기 버전이고, **놓친 이름은 그대로 AI에 갑니다.** 지어낸 학교 글 850편으로 [재면](docs/이름-찾기-모델.md#성적) 이름 100곳 가운데 9곳쯤, 글에 나온 학생을 모두 명단에 넣으면 6곳쯤을 놓칩니다. 실제 자료에서 얼마나 놓치는지는 모릅니다. 맡기기 전에 [막지 못하는 것](docs/막지-못하는-것.md)을 꼭 읽어 주세요.

## 설치

PC의 터미널에서 Claude Code나 Codex를 열고 이렇게 말하면 됩니다. 설치한 뒤 지어낸 자료로 가려지는지까지 확인합니다. 이 대화는 아직 가려지지 않으니 실제 자료는 보여 주지 마세요.

```text
https://github.com/airmang/ai-privacy-mask/blob/main/INSTALL.md 읽고 설치해 줘
```

<details>
<summary>직접 설치하기</summary>

[uv](https://docs.astral.sh/uv/getting-started/installation/)와, 터미널에서 열리는 Claude Code(2.1.348 이상)나 Codex(0.177.3 이상)가 필요합니다.

```bash
uv tool install git+https://github.com/airmang/ai-privacy-mask
uv tool upgrade ai-privacy-mask   # 새 버전으로 올릴 때
```

사진 속 이름과 번호까지 가리려면 사진용으로 설치합니다. 받는 부품이 80MB쯤에서 150MB쯤으로 늘어납니다. 얼굴과 손글씨, 읽지 못하거나 잘못 읽은 글자는 가리지 못합니다.

```bash
uv tool install --reinstall "ai-privacy-mask[photo] @ git+https://github.com/airmang/ai-privacy-mask"
```

</details>

## 쓰는 법

맡길 파일만 따로 모은 폴더를 만들고, 터미널에서 엽니다. 하위 폴더까지 모두 읽으니 명단은 그 폴더 밖에 두세요.

```bash
ai-privacy-mask ./상담자료                      # Claude Code
ai-privacy-mask ./상담자료 --app codex          # Codex
ai-privacy-mask ./상담자료 --roster 명단.csv    # 학생 명단을 넣으면 덜 놓칩니다
```

그다음은 평소처럼 일을 시키면 됩니다. 결과는 그 폴더 안의 `AI 결과`에 저장됩니다. AI가 표시를 잘못 옮기면 이름이 틀리거나 표시가 남을 수 있으니, 쓰기 전에 원본과 맞춰 보세요. 먼저 시험해 보시려면 [example](example)에 지어낸 자료가 있습니다.

- **이 명령으로 연 창에서만 가려집니다.** 하던 대화를 이어서 할 때도 `claude --resume`이나 `codex resume` 대신 `ai-privacy-mask ./상담자료 -- --continue`, `ai-privacy-mask ./상담자료 --app codex -- resume --last`로 여세요.
- Codex로 열면, Codex에 따로 넣어 둔 다른 훅도 그 창에서는 승인 없이 돕니다.
- 놓친 이름을 보면 대화창에 `가려: 김하늘`이라고 적으세요. 다음 요청부터 가립니다. 이미 나간 것은 되돌릴 수 없습니다.
- 앞으로 가리지 않아도 될 말은 `풀어: 하늘`이라고 적으세요. 이미 가려서 보낸 말은 풀 수 없습니다.
- 진짜 이름과 표시를 짝지은 표와 가린 사본이 PC의 `~/.aegis`에 암호 없이 남습니다. 맡긴 폴더 모두의 것이 함께 있으니, 결과를 다 옮겼고 이어서 할 대화가 없을 때 지우세요.

## 가리는 것과 읽는 파일

이름, 전화번호, 이메일, 주소, 생년월일(연도만), 학번, 계좌번호 등을 찾아 가립니다. 위의 놓치는 비율은 이름만 잰 것입니다.

| 파일 | 어떻게 하나 |
|---|---|
| 한글 `.hwpx`, 엑셀 `.xlsx`, 워드 `.docx`, 파워포인트 `.pptx`, `.txt` `.md` `.csv` `.json` | 같은 형식의 가린 사본을 만듭니다 |
| 한셀 `.cell`, 옛 엑셀 `.xls` | `.xlsx`로 바꾼 사본을 만들고, 결과도 `.xlsx`로 나옵니다. 옛 엑셀의 수식은 값이 되고 그림과 차트는 빠집니다 |
| 글자가 든 `.pdf` | 글과 표만 옮긴 사본을 만듭니다. 검은 칸으로 덮은 글자도 옮겨질 수 있습니다 |
| 사진 `.png` `.jpg` `.webp` `.bmp` `.tif` | 기본 설치에서는 AI에 보내지 않습니다. 사진용으로 설치하면 읽은 이름과 번호를 가려 보냅니다. **얼굴, 손글씨, 읽지 못하거나 잘못 읽은 글자는 그대로 보입니다** |
| 옛 한글 `.hwp`, 한셀 2010 이하의 `.cell`, 스캔한 PDF, 아이폰 사진 `.heic`, 암호가 걸린 파일 | AI에 보내지 않고, 뺐다고 알립니다 |

한글과 엑셀 문서 안의 그림은 AI가 열지 못하게 막지만 사본에는 그대로 남습니다. 가린 사본을 다른 사람에게 넘기지 마세요.

## 어떻게 막나

파일만 가려서는 부족합니다. 대화창에 친 말이나 명령을 돌린 결과에도 이름이 나올 수 있습니다. 그래서 Claude Code와 Codex가 AI에게 보내는 글도 이 도구를 거치게 열어, 나가기 직전에 한 번 더 찾아 가립니다. Bedrock이나 Vertex처럼 거치게 할 수 없는 연결이면 열지 않습니다. 앱이 만든 회사로 보내는 사용 기록까지 가리지는 못합니다.

이름은 15MB짜리 한국어 모델과 규칙으로 찾습니다. 학교 문서로 가르치고 쟀기 때문에 병원이나 회사 문서에서 얼마나 맞히는지는 모릅니다. 성적과 잘 틀리는 이름은 [이름 찾기 모델](docs/이름-찾기-모델.md)에, 어떤 환경에서 확인했는지는 [막지 못하는 것](docs/막지-못하는-것.md#확인한-것)에 적어 두었습니다. Windows에서 실제 Codex로는 아직 확인하지 못했습니다.

가린 자료도 되돌릴 수 있으면 개인정보일 수 있습니다. 이 도구를 쓴다고 개인정보보호법이나 기관 지침을 지킨 것이 되지는 않습니다.

## 도와주세요

이름을 놓치거나 엉뚱한 말을 가리면, 똑같이 틀리는 문장을 지어내 [이슈](https://github.com/airmang/ai-privacy-mask/issues)에 한두 줄 적어 주세요. 가장 큰 도움이 됩니다. **실제 이름, 번호, 상담 내용, 화면 그림은 올리지 마세요.** 이름 찾기 모델을 고쳐 보고 싶으시면 [채점 도구와 시험 글 553편](benchmark)이 있습니다. 개인정보가 새는 길을 찾으셨다면 이슈 대신 [이 방법](SECURITY.md)으로 알려 주세요.

## 다른 에이전트에 붙이기

가리는 쪽과 에이전트가 주고받는 메시지를 [RPP](rpp/README.md)(Reversible Pseudonymization Protocol)라는 규격 초안으로 따로 정해 두었습니다. JSON-RPC 2.0을 표준 입출력으로 주고받으므로 다른 에이전트나 앱에도 붙일 수 있고, 직접 만든 가리개로 바꿔 끼울 수도 있습니다(`--guard`).

## 라이선스

[AGPL-3.0](LICENSE)입니다. `rpp`와 `benchmark` 폴더는 [Apache-2.0](rpp/LICENSE)입니다. 모델과 자료의 출처는 [NOTICE.md](NOTICE.md), 버전마다 바뀐 점은 [CHANGELOG.md](CHANGELOG.md)에 있습니다.
