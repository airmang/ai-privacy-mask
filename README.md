# ai-privacy-mask

> 시험판 0.1입니다. 의견을 구합니다. ([English summary](#english-summary))

폴더에 있는 개인정보를 가린 채 Claude Code나 Codex를 여는 명령입니다. 이름, 전화번호, 전자우편, 주소, 생년월일, 학번 등을 찾아 `[이름1]`, `[전화1]` 같은 표기로 바꿔 보내고, 결과 파일에는 진짜 값을 되돌립니다. 찾고 바꾸는 일은 모두 PC 안에서 합니다.

지금 들어 있는 가리개는 한국어 학교 문서에 맞춰 만들었습니다. 다른 분야의 글에서 얼마나 찾는지는 재 보지 않았습니다. 다른 분야의 가리개를 [바꿔 끼울](#다른-가리개-끼우기) 수 있습니다.

```
내가 친 말        김하늘 학생 어머니께 보낼 안내문을 써 줘.
AI가 받은 말      [학생1] 학생 어머니께 보낼 안내문을 써 줘.
결과 파일         김하늘 학생 어머니께, 안녕하십니까…
```

**놓치는 이름이 있습니다.** 쓰기 전에 [막지 못하는 것](#막지-못하는-것)을 읽어 주세요.

## 깔기

[uv](https://docs.astral.sh/uv/getting-started/installation/)와, 로그인해 둔 Claude Code나 Codex가 있어야 합니다. 260MB쯤 차지합니다.

```
uv tool install git+https://github.com/airmang/ai-privacy-mask
```

새 판으로 올릴 때는 `uv tool upgrade ai-privacy-mask`, 지울 때는 `uv tool uninstall ai-privacy-mask`입니다.

## 써 보기

이 저장소를 내려받으면 [example](example)에 지어낸 자료가 있습니다. 그 폴더에서 이렇게 엽니다.

```
ai-privacy-mask 자료 --roster 명단.csv
```

Codex로 열려면 `--app codex`를 붙입니다. 앱에 넘길 것은 `--` 뒤에 적습니다. 예: `ai-privacy-mask 자료 -- --model opus`

1. 폴더의 hwpx, xlsx, pptx, txt, md, csv, json 파일을 가린 사본으로 만들고, 그 사본이 있는 자리에서 앱을 엽니다. 그림과 PDF 등은 넣지 않고 알립니다.
2. 이름이 든 말을 치면 가린 글을 보여 줍니다. Claude Code는 그 글을 바로 보내고, Codex는 `ㅇ`을 치면 보냅니다.
3. AI가 만들거나 고친 파일은 진짜 이름으로 되돌려 그 폴더의 `AI 결과`에 둡니다. 원본은 바꾸지 않습니다.

빠진 이름은 `가려: 이름`, 잘못 가린 말은 `풀어: 말`이라고 치면 고쳐집니다. 명단은 `학번`, `이름` 칸이 있는 csv나 xlsx입니다. 넣으면 놓치는 이름이 크게 줄어듭니다.

이름과 표기를 잇는 표와 가린 사본은 홈 폴더의 `.aegis`에 남습니다. **이 표에는 진짜 이름이 암호 없이 들어 있습니다.** 다 쓴 뒤 `.aegis`를 지우면 모두 없어집니다. 그 뒤에는 `[학생1]` 같은 표기를 되돌릴 수 없습니다.

플러그인이나 스킬이 아니라 여는 명령인 까닭이 있습니다. Claude Code에서 훅만 쓰면 파일 고치기가 실패하고, 실패한 명령의 출력에 있는 이름은 가릴 수 없었습니다. 그래서 처음부터 가린 사본을 줍니다.

## 확인한 것

2026년 12월 24일, 이 묶음을 깔아 윈도의 실제 Claude Code에서 `example`의 자료로 한 번 돌렸습니다. AI로 나간 요청 4개에 이름, 학번, 전화번호가 없었고 결과 파일에는 진짜 이름이 돌아왔습니다. 창 없이 한 번 묻는 방식(`-p`)이었습니다.

**이 묶음으로 Codex를 여는 것은 아직 확인하지 않았습니다.** 묶기 전의 같은 연결 코드로는 맥의 실제 Codex에서 되었습니다.

## 두 앱의 차이

| | Claude Code | Codex |
|---|---|---|
| 화면의 답 | 진짜 이름으로 보임 | `[학생1]`로 보이고, 답이 끝나면 되돌린 답을 한 번 더 보임 |
| 훅 승인 | 묻지 않음 | `--dangerously-bypass-hook-trust`로 엽니다. Codex에 따로 넣어 둔 다른 훅도 그 창에서는 승인 없이 돕니다 |
| 가리개가 멈추면 | 보내지 않음 | 보내지 않음 |

## 막지 못하는 것

지어낸 학교 글 369편(이름 2,017곳)으로 잰 값입니다. 글에서 찾는 단계만 쟀고, 실제 자료에서는 다를 수 있습니다.

| 넣은 학생 명단 | 놓친 이름 | 이름이 아닌데 가린 말 |
|---|---|---|
| 없음 | 151곳 (7.5%) | 69곳 |
| 절반 | 82곳 (4.1%) | 77곳 |
| 모두 | 44곳 (2.2%) | 78곳 |

- 이름 옆에 날짜만 적힌 생년월일은 놓칠 때가 많습니다.
- 이름을 가려도 내용으로 누군지 짐작할 수 있습니다.
- 한글·엑셀 파일 안의 그림은 가리지 못합니다. AI가 꺼내 보지 못하게 막고 알립니다.
- Claude Code에서 AI가 다른 폴더의 파일을 여는 명령을 쓰고 그 명령이 실패하면, 출력에 있던 이름이 그대로 나갑니다.
- 뒤늦게 알게 된 이름은 앞서 이미 나갔을 수 있습니다. 그때는 그 대화를 멈추고 새 대화를 열게 합니다.
- 내가 친 말은 막혀도 앱이 이 PC에 남기는 기록에는 진짜 이름으로 남을 수 있습니다. 두 앱이 회사로 보내는 사용 기록은 살피지 못합니다.
- AI가 만든 PDF, docx, 그림 안의 표기는 되돌리지 못합니다.

이 명령을 쓴다고 개인정보보호법이나 학교 지침의 요건을 채우는 것은 아닙니다. 되돌릴 수 있는 가명 정보는 여전히 개인정보일 수 있습니다.

## 다른 가리개 끼우기

가리개와는 RPP(Reversible Pseudonymization Protocol) 0.3으로 말합니다. 규격, 시험기, 예제는 [rpp](rpp) 폴더에 있습니다. 같은 규격을 따르는 가리개라면 `--guard "<명령>"`으로 바꿔 끼울 수 있습니다. 거꾸로 여기 든 가리개만 다른 에이전트에 붙일 때는 `ai_privacy_mask/guard.py --home <폴더>`를 자식 프로세스로 띄웁니다.

## 의견을 구합니다

막힌 곳이나 놓친 이름의 꼴을 이슈로 알려 주세요. **실제 개인정보는 넣지 말고 지어낸 값으로 바꿔 주세요.**

## 라이선스

| 자리 | 라이선스 |
|---|---|
| [rpp](rpp) 폴더(규격, 시험기, 예제)와 `ai_privacy_mask/protocol.json` | [Apache-2.0](rpp/LICENSE) |
| 이름 찾기 모델 `ai_privacy_mask/names` | Apache-2.0. 출처는 [NOTICE.md](NOTICE.md) |
| 그 밖의 모두 | [AGPL-3.0](LICENSE) |

규격만 가져다 자기 에이전트나 가리개를 만들 때는 AGPL이 걸리지 않습니다.

## English summary

`ai-privacy-mask` opens Claude Code or Codex on a masked copy of a folder. Names, phone numbers, email and home addresses, birth dates and student numbers become placeholders such as `[학생1]` before anything is sent, and result files get the real values back. Detection runs locally. The guard that ships with it is built for Korean school documents; guards for other fields can be plugged in.

It misses names: 7.5% of 2,017 names in 369 synthetic documents without a roster, 2.2% with a full one. Real documents may differ. The table that links names to placeholders is stored unencrypted in `~/.aegis`. Any guard that speaks RPP 0.3 can be plugged in with `--guard`. This package has been run end to end with Claude Code on Windows; opening Codex with it has not been tested yet. The specification, conformance tests and examples are in [rpp](rpp/README.en.md) under Apache-2.0, as is the name model. Everything else is AGPL-3.0.
