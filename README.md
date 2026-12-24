# ai-privacy-mask

Claude Code나 Codex에 파일을 맡기기 전에 개인정보를 가려 줍니다.

[English](README.en.md)

폴더를 지정하면 이름, 전화번호, 이메일, 주소, 생년월일, 학번을 `[학생1]`, `[전화1]`처럼 바꾼 사본을 만들고 거기서 AI를 엽니다. AI가 만든 파일은 다시 진짜 이름으로 바꿔서 돌려줍니다. 가리는 작업은 전부 내 PC에서 합니다.

```
원본      김하늘 학생 상담. 어머니 연락처 010-0000-0000.
AI 화면   [학생1] 학생 상담. 어머니 연락처 [전화1].
```

아직 시험판이고, 못 찾는 이름이 있습니다. 가짜로 만든 학교 글로 재 보니 100개 중 7~8개, 명단을 넣으면 2개쯤 놓쳤습니다. 실제 자료를 넣기 전에 [한계](docs/막지-못하는-것.md)를 꼭 읽어 주세요.

## 설치

[uv](https://docs.astral.sh/uv/getting-started/installation/)와 Claude Code(또는 Codex)가 필요합니다.

```
uv tool install git+https://github.com/airmang/ai-privacy-mask
```

## 사용법

```
ai-privacy-mask 상담자료                       # Claude Code로 열기
ai-privacy-mask 상담자료 --app codex           # Codex로 열기
ai-privacy-mask 상담자료 --roster 명단.csv     # 명단에 있는 이름은 더 잘 찾습니다
```

열리면 평소처럼 쓰면 됩니다. 결과는 원래 폴더 안의 `AI 결과`에 생기고 원본은 그대로 둡니다.

- 못 가린 이름이 보이면 `가려: 김하늘`, 엉뚱한 말을 가렸으면 `풀어: 하늘`이라고 치세요.
- 한글(hwpx), 엑셀, 파워포인트, txt, md, csv, json을 읽습니다. 그림과 PDF는 빼고 엽니다.
- Codex에서는 가린 글을 확인하고 `ㅇ`을 쳐야 전송됩니다.
- 어떤 이름이 어떤 표시로 바뀌었는지는 홈 폴더의 `.aegis`에 암호화 없이 저장됩니다. 다 썼으면 지우세요.

연습용 파일은 [example](example)에 있습니다.

## 지금 상태

- 학교 문서 위주로 만들었습니다. 다른 분야 글은 아직 재 보지 않았습니다.
- Claude Code는 윈도에서 돌려 봤습니다. Codex로 여는 건 아직 확인 못 했습니다.

## 같이 만들어요

혼자 만들다 보니 못 본 구멍이 많을 겁니다. 써 보고 [이슈](https://github.com/airmang/ai-privacy-mask/issues)로 알려 주세요. PR도 환영합니다.

- 못 찾은 이름이나 잘못 가린 말
- 설치하다 막힌 곳, 특히 맥과 Codex
- 학교 말고 다른 분야에서 쓸 가리개
- 다른 AI 에이전트에 붙여 본 이야기

이슈에 실제 개인정보는 올리지 마세요.

## RPP

가리개와 AI 앱이 주고받는 메시지는 [RPP](rpp)라는 규격으로 따로 정해 두었습니다. 이 규격만 맞추면 다른 가리개나 다른 에이전트로 바꿔 쓸 수 있습니다. 지금은 초안 0.3입니다.

## 라이선스

[AGPL-3.0](LICENSE). `rpp` 폴더는 [Apache-2.0](rpp/LICENSE). 모델 출처는 [NOTICE.md](NOTICE.md).
