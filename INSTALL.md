# 설치 안내 (AI가 읽는 문서)

사용자가 이 저장소 주소를 주며 설치해 달라고 하면 1번부터 4번까지 따르세요. 직접 까실 분은 [README](README.md)의 설치 절을 보시면 됩니다.

## 지킬 것

- **사용자의 자료를 열지 말고, 폴더 이름과 경로도 묻지 마세요.** 지금 대화는 가려지지 않습니다. 폴더 이름에 학생 이름이 들어 있을 수도 있습니다. 확인은 3번의 지어낸 자료로만 합니다.
- 관리자 권한을 쓰지 말고, 이미 깔린 다른 프로그램과 설정은 건드리지 마세요. 새 프로그램(uv, Claude Code, Codex)을 깔거나 올리기 전과 PATH를 바꾸기 전에는 여쭈세요.
- 3번까지 실제로 확인하기 전에는 설치됐다고 말하지 마세요. 안 된 것은 안 됐다고 말하세요.

이 도구는 사용자의 PC에서 터미널로 엽니다. 웹 채팅이나 클라우드에서 도는 작업이라면 깔아도 사용자의 PC에는 남지 않습니다. 그때는 여기서 멈추고, PC의 Claude Code나 Codex에서 다시 부탁하시라고 알려 주세요.

## 1. 필요한 것

`uv --version`을 해 보고, 없으면 여쭌 뒤 깝니다.

- Windows: `powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"`
- macOS, Linux: `curl -LsSf https://astral.sh/uv/install.sh | sh`

자료를 맡길 앱이 터미널에서 열려야 합니다. Claude Code와 Codex 가운데 어느 쪽을 쓰실지 정하고, 3번도 그 앱으로 확인합니다.

- `claude --version`이 2.1.348 이상. 낮으면 `claude update`
- `codex --version`이 0.177.3 이상. 낮으면 `codex update`

데스크톱 앱만 있고 명령이 없으면, 터미널용 앱을 따로 깔고 한 번 로그인해야 한다고 알려 주세요.

## 2. 설치

사진도 맡기실지 먼저 여쭙니다. 사진용은 사진 속 이름과 번호를 가려 AI에게 보여 주지만, **얼굴과 손글씨, 읽지 못한 글자는 그대로 보입니다.** 받는 부품도 80MB쯤에서 150MB쯤으로 늡니다. 잘 모르겠다고 하시면 기본으로 깝니다. 나중에 바꿀 수 있습니다.

기본 (사진은 AI에게 보내지 않음):

```bash
uv tool install git+https://github.com/airmang/ai-privacy-mask
```

사진용:

```bash
uv tool install "ai-privacy-mask[photo] @ git+https://github.com/airmang/ai-privacy-mask"
```

git이 없으면 이렇게 깝니다. 사진용은 둘째 줄입니다.

```bash
uv tool install https://github.com/airmang/ai-privacy-mask/archive/refs/heads/main.zip
uv tool install "ai-privacy-mask[photo] @ https://github.com/airmang/ai-privacy-mask/archive/refs/heads/main.zip"
```

이미 깔려 있으면 같은 명령에 `--reinstall`을 붙여 새 판으로 올립니다. 기본과 사진용을 서로 바꿀 때도 같습니다. 몇 분 걸릴 수 있습니다.

`ai-privacy-mask --help`가 나오면 됩니다. 명령을 찾지 못하면 여쭌 뒤 `uv tool update-shell`을 하고, 사용자에게 새 터미널을 열게 하세요. 지금 대화에서는 전체 경로로 부르면 됩니다.

- Windows PowerShell: `& (Join-Path (uv tool dir --bin) 'ai-privacy-mask.exe') --help`
- macOS, Linux: `"$(uv tool dir --bin)/ai-privacy-mask" --help`

## 3. 확인

사용자의 자료가 없는 임시 폴더를 새로 만들고, 그 안에 `자료` 폴더와 `자료/상담.txt`를 UTF-8로 만듭니다. 내용은 지어낸 것입니다.

```text
윤하늘 학생 상담. 어머니 연락처 010-0000-0000.
```

임시 폴더에서 실행합니다. Codex를 쓰면 `자료` 뒤에 `--app codex`를 붙입니다.

```bash
ai-privacy-mask 자료 --home 확인 -- --version
```

자료를 가린 뒤 앱의 버전만 보고 닫습니다. Claude Code나 Codex에 말을 보내지는 않습니다. 오류 없이 끝나고(종료 코드 0) `새로 가린 파일 1개`와 앱의 버전이 나와야 합니다. 그다음 `확인` 폴더 아래에 만들어진 `상담.txt`를 찾아 읽으세요. 이렇게 이름과 번호가 바뀌어 있어야 합니다.

```text
[학생1] 학생 상담. 어머니 연락처 [전화1].
```

사진용으로 깔았으면 `uv tool list --show-extras`에서 `ai-privacy-mask` 옆에 `photo`가 보이는지도 봅니다.

바꾸기 전과 뒤를 사용자에게 나란히 보여 주고 임시 폴더를 지웁니다. 확인한 것은 자료를 가리는 데까지이고, 실제 대화와 결과 되돌리기는 해 보지 않았다고 함께 알리세요. 이름이나 번호가 남아 있으면 쓰지 마시라고 알리고, 나온 글을 [이슈](https://github.com/airmang/ai-privacy-mask/issues)에 올릴 수 있다고 말씀드리세요.

## 4. 사용자에게 알릴 것

쓰시는 앱에 맞는 명령 한 줄을 드리세요. 사용자가 새 터미널에서 `자료 폴더`를 진짜 경로로 바꿔 직접 엽니다.

Claude Code:

```bash
ai-privacy-mask "자료 폴더"
```

Codex:

```bash
ai-privacy-mask "자료 폴더" --app codex
```

그리고 이것을 꼭 함께 알려 주세요.

- 이 명령으로 연 창에서만 가려집니다. 지금 이 대화와, `claude`나 `codex`로 바로 연 창은 가려지지 않습니다. 이어서 할 때도 이 명령으로 엽니다.
- 맡길 파일만 따로 모은 폴더를 쓰세요. 하위 폴더까지 모두 넣습니다.
- 놓치는 이름이 있습니다. 명단 파일(csv, xlsx, xls, cell)이 있으면 `--roster 명단.csv`를 붙이면 줄어듭니다. 대화 중에는 `가려: 이름`으로 더할 수 있지만, 이미 나간 것은 되돌릴 수 없습니다.
- 원본은 그대로 두고, 결과는 자료 폴더 안의 `AI 결과`에 진짜 이름으로 돌아옵니다. 되돌리지 못한 표기가 남을 수 있으니 쓰기 전에 이름을 확인하세요.
- 이름표와 가린 사본이 `~/.aegis`에 남습니다. 이름표에는 이름 둘레의 글이 조금 함께 적힐 수 있습니다.
- Codex로 열면, Codex에 따로 넣어 둔 다른 훅도 그 창에서는 승인 없이 돕니다.

기본으로 깔았으면 사진을 넘기지 않고, 넣지 않았다고 알립니다. 사진용으로 깔았으면 사진(png, jpg, webp, bmp, tif)은 읽은 이름과 번호를 표시로 바꾼 사본을 넘깁니다. **얼굴과 손글씨, 읽지 못한 글자는 그대로 AI에게 보이니, 보내면 안 되는 사진은 폴더에서 빼시라고 꼭 알려 주세요.** 아이폰 사진(heic), 문서 안의 그림, 스캔한 PDF, 옛 한글(hwp), 한셀 2010 이하에서 저장한 cell은 넘기지 않습니다. 글자가 든 PDF는 글과 표만 옮겨 넘깁니다. 자세한 한계는 [막지 못하는 것](docs/막지-못하는-것.md)에 있습니다.

설치는 여기까지입니다.

## 지우기

사용자가 지워 달라고 따로 부탁했을 때만 합니다.

```bash
uv tool uninstall ai-privacy-mask
```

`~/.aegis`는 지워도 된다고 하실 때만 따로 지웁니다. 맡긴 모든 폴더의 이름표와 아직 옮기지 못한 결과가 들어 있을 수 있습니다.
