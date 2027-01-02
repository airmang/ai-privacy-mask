# ai-privacy-mask

[한국어](README.md)

[![test](https://github.com/airmang/ai-privacy-mask/actions/workflows/test.yml/badge.svg)](https://github.com/airmang/ai-privacy-mask/actions/workflows/test.yml) [![PyPI](https://img.shields.io/pypi/v/ai-privacy-mask)](https://pypi.org/project/ai-privacy-mask/)

A command-line tool that masks personal data on your own computer before you hand files to Claude Code or Codex. Point it at a folder: it makes a copy with the names, phone numbers, student numbers and other personal data it finds replaced by tags like `[학생1]` (student 1) and `[전화1]` (phone 1), and opens the AI there. In the files the AI produces, it turns the tags back into the real values. It also includes [RPP](rpp/README.en.md), an open draft protocol for connecting the masker to other agents.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/before-after-dark.png">
  <img width="680" src="docs/images/before-after-light.png" alt="A Korean counselling note. The name and phone number in the original become [학생1] and [전화1] in the copy the AI reads, and turn back into the real values in the file the AI wrote. Made-up data.">
</picture>

Finding and replacing happens on your computer. Your original files are not changed. Text goes to another server only if you connect a school-run model yourself with `SCHOOL_LLM_URL`.

> [!IMPORTANT]
> This is an early version and **names it misses do reach the AI**: about 4 in 100 in our made-up Korean school texts, which are heavy on hard names, or about 3 in 100 with a roster of every student mentioned. We don't know the rate on real records. It targets Korean school documents only, and its on-screen messages are in Korean. Read the [known limits](docs/막지-못하는-것.md) (in Korean) before using real data.

## Install and run

You need [uv](https://docs.astral.sh/uv/getting-started/installation/) and either Claude Code (2.1.348 or later) or Codex (0.177.3 or later) in your terminal.

```bash
uv tool install ai-privacy-mask

ai-privacy-mask ./records                        # Claude Code
ai-privacy-mask ./records --app codex            # Codex (not yet tested on Windows)
ai-privacy-mask ./records --app claude-desktop   # Code tab of the Claude desktop app
ai-privacy-mask ./records --roster students.csv  # misses fewer names
```

Try it on the made-up files in [example](example) first. Subfolders are included, so keep the roster outside the folder. Results are saved in a folder named `AI 결과` inside yours. If the AI mixes up tags, names can come back wrong, so check results against the originals.

- **Only sessions opened with this command are masked.** To continue one, use `ai-privacy-mask ./records -- --continue` or `ai-privacy-mask ./records --app codex -- resume --last`, not `claude --resume` or `codex resume`.
- **In the Claude desktop app**, open the folder the command prints in the Code tab yourself, and keep the command window open while you work. Other folders, the Chat tab, Cowork and voice input are not masked. It does not work with Team or Enterprise accounts. Tested on Windows, not yet on macOS.
- **In Claude Code and the Claude desktop app, a confirmation card appears before anything is sent to the AI.** It lists the masked names and words that might be names. Type a missed name to mask it too; nothing is sent until you choose `이대로 보내기` (send as is). It returns only when new files or new names come up. Names the tool never noticed are not on the card, so open the copy as well. Codex and `-p` runs do not have it yet.

  <img width="560" src="docs/images/confirm-card.png" alt="The confirmation card in the Claude desktop app. It points out one word that was not masked but might be a name, lists the three masked names, and offers: send as is, mask that word too, open the masked copy, or don't send.">

  <sub>The Claude desktop app on Windows. All names and records are made up.</sub>

- Without an AI app, `ai-privacy-mask copy ./records` makes a masked copy to upload yourself, and `ai-privacy-mask restore ./records returned.hwpx` puts the real values back. Text you type into another service is not masked.
- With Codex, other hooks you have configured also run without approval in that session.
- The tables linking tags to real values are stored unencrypted in `~/.aegis`, with the masked copies, for every folder you have used. Delete it once all results are out and you have no session to continue.

## Accuracy

Measured with 0.2.2 on 553 made-up Korean school texts (1,136 names), weighted towards hard names.

| | Without a roster | With a student roster |
|---|---:|---:|
| Names in the text that were masked | 95.7% | 97.4% |
| Masked names that were really names | 96.1% | 95.9% |

The texts and the scorer are [public](benchmark), so you can reproduce these numbers. We looked at these texts many times while choosing the model. On 300 unpublished texts not used for that, it missed about 5% of names (about 2% with a roster). It is weakest on foreign names and names that are also ordinary words.

## What it covers

It masks names, phone numbers, emails, addresses, birth dates (year only), student numbers, bank account numbers and more. The miss rate above covers names only.

| Files | What happens |
|---|---|
| `.hwpx` `.xlsx` `.docx` `.pptx` `.txt` `.md` `.csv` `.json` | Masked copy in the same format |
| Hancell `.cell`, old Excel `.xls` | Masked copy as `.xlsx`; results are `.xlsx` too. In `.xls`, images and charts are dropped, and formulas that cannot be carried over become values |
| `.pdf` with real text | Masked copy of the text and tables only. Text under black boxes may be included |
| `.png` `.jpg` `.webp` `.bmp` `.tif` | Not sent, unless you install the photo version below. **Faces, handwriting and text it cannot read or misreads stay visible to the AI** |
| `.hwp`, `.cell` from Hancell 2010 or earlier, scanned PDFs, `.heic`, password-protected files | Not sent; you are told they were left out |

Images inside HWPX and Excel files are blocked from the AI but stay in the masked copy, so don't pass the copies on to others.

```bash
uv tool install --reinstall "ai-privacy-mask[photo]"
```

If you installed 0.1.12 or earlier from the GitHub address, update once with `uv tool install --reinstall ai-privacy-mask` (or the photo command above). After that, use `uv tool upgrade ai-privacy-mask`.

What the two apps send to the AI also goes through this tool, so names in your prompts and in command output are checked again before they leave. Connections it cannot route this way, such as Bedrock and Vertex, are refused. It does not mask the apps' own telemetry. It is not an OS-level sandbox either: it cannot stop a program the AI writes from sending data to the internet on its own.

Masked data can still identify people. Using this tool does not by itself make you compliant with privacy law or your institution's rules.

## Contributing

Issues and pull requests are welcome in English or Korean: names it missed, install problems, support for other languages, fields or agents. **Don't post real personal data.** The scorer and 553 of the 850 test texts are in [benchmark](benchmark). To report a way data leaks out, see [SECURITY.md](SECURITY.md). Setup and test commands are in [CONTRIBUTING.md](CONTRIBUTING.md).

The messages between the masker and the AI app are defined separately as [RPP](rpp/README.en.md), a draft protocol, so either side can be swapped. To use only the masker from your own program, run `ai-privacy-mask-guard --home <folder>` as a subprocess; see the [example host](rpp/examples/host.py).

## License

[Apache-2.0](LICENSE) (AGPL-3.0 up to 0.1.12). Credits and licenses for the bundled models and font are in [NOTICE.md](NOTICE.md).
