# 설치 안내 (AI가 읽는 문서)

사용자가 이 저장소 주소를 주며 설치해 달라고 하면 아래 차례를 따르세요. 직접 까실 분은 [README](README.md)의 설치 절을 보시면 됩니다.

## 지킬 것

- **사용자의 자료를 열지 마세요.** 지금 대화는 아직 가려지지 않습니다. 확인은 3번의 지어낸 자료로만 합니다. 자료 폴더는 경로만 여쭈세요.
- 관리자 권한을 쓰지 말고, 이미 깔린 다른 프로그램과 설정은 건드리지 마세요. 새 프로그램(uv, Claude Code, Codex)을 깔거나 올리기 전에는 여쭈세요.
- 3번까지 실제로 확인하기 전에는 설치됐다고 말하지 마세요. 안 된 것은 안 됐다고 말하세요.

이 도구는 사용자의 PC에서 터미널로 엽니다. 웹 채팅이나 클라우드에서 도는 작업이라면 깔아도 사용자의 PC에는 남지 않습니다. 그때는 여기서 멈추고, PC의 Claude Code나 Codex에서 다시 부탁하시라고 알려 주세요.

## 1. 필요한 것

`uv --version`을 해 보고, 없으면 여쭌 뒤 깝니다.

- Windows: `powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"`
- macOS, Linux: `curl -LsSf https://astral.sh/uv/install.sh | sh`

자료를 맡길 앱이 터미널에서 열려야 합니다. 둘 가운데 쓰시는 것 하나면 됩니다.

- `claude --version`이 2.1.348 이상. 낮으면 `claude update`
- `codex --version`이 0.177.3 이상. 낮으면 `codex update`

데스크톱 앱만 있고 명령이 없으면, 터미널용 앱을 따로 깔고 한 번 로그인해야 한다고 알려 주세요.

## 2. 설치

```bash
uv tool install git+https://github.com/airmang/ai-privacy-mask
```

git이 없으면 이렇게 깝니다.

```bash
uv tool install https://github.com/airmang/ai-privacy-mask/archive/refs/heads/main.zip
```

이미 깔려 있으면 같은 명령에 `--reinstall`을 붙여 새 판으로 올립니다. 약 260MB를 받으므로 몇 분 걸릴 수 있습니다.

`ai-privacy-mask --help`가 나오면 됩니다. 명령을 찾지 못하면 `uv tool update-shell`을 하고 새 터미널에서 다시 해 보세요. 지금 대화에서는 `uv tool dir --bin`이 알려 주는 폴더의 `ai-privacy-mask`를 전체 경로로 부르면 됩니다.

## 3. 확인

사용자의 자료가 없는 임시 폴더를 새로 만들고, 그 안에 `자료` 폴더와 `자료/상담.txt`를 UTF-8로 만듭니다. 내용은 지어낸 것입니다.

```text
윤하늘 학생 상담. 어머니 연락처 010-0000-0000.
```

임시 폴더에서 실행합니다. Codex만 쓰면 `자료` 뒤에 `--app codex`를 붙입니다.

```bash
ai-privacy-mask 자료 --home 확인 -- --version
```

자료를 가린 뒤 앱의 버전만 보고 닫으므로 AI에는 아무것도 보내지 않습니다. `새로 가린 파일 1개`가 나오면, `확인` 폴더 아래에 만들어진 `상담.txt`를 찾아 읽으세요. 이렇게 이름과 번호가 바뀌어 있어야 합니다.

```text
[학생1] 학생 상담. 어머니 연락처 [전화1].
```

바꾸기 전과 뒤를 사용자에게 나란히 보여 주고 임시 폴더를 지웁니다. 이름이나 번호가 남아 있으면 쓰지 마시라고 알리고, 나온 글을 [이슈](https://github.com/airmang/ai-privacy-mask/issues)에 올릴 수 있다고 말씀드리세요.

## 4. 사용자에게 알릴 것

맡길 자료의 폴더를 여쭙고, 그 경로를 넣은 명령 한 줄을 드리세요. 사용자가 새 터미널에서 직접 엽니다.

```bash
ai-privacy-mask "자료 폴더의 경로"                # Claude Code
ai-privacy-mask "자료 폴더의 경로" --app codex    # Codex
```

그리고 이 넷을 꼭 함께 알려 주세요.

- 이 명령으로 연 창에서만 가려집니다. 지금 이 대화와, `claude`나 `codex`로 바로 연 창은 가려지지 않습니다. 이어서 할 때도 이 명령으로 엽니다.
- 놓치는 이름이 있습니다. 명단 파일(csv, xlsx)이 있으면 `--roster 명단.csv`를 붙이면 줄어듭니다. 대화 중에는 `가려: 이름`으로 더할 수 있습니다.
- 원본은 그대로 두고, 결과는 자료 폴더 안의 `AI 결과`에 진짜 이름으로 돌아옵니다.
- 이름표와 가린 사본이 `~/.aegis`에 남습니다. 필요 없어지면 지우세요.

그림과 PDF, 옛 엑셀(xls)과 옛 한글(hwp)은 넘기지 않습니다. 자세한 한계는 [막지 못하는 것](docs/막지-못하는-것.md)에 있습니다.

## 지우기

```bash
uv tool uninstall ai-privacy-mask
```

`~/.aegis`는 따로 지웁니다. 되돌릴 이름표가 들어 있으니, 아직 되돌리지 않은 결과가 없는지 먼저 여쭈세요.
