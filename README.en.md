# ai-privacy-mask

[한국어](README.md)

Masks personal data on your own computer before you hand files to Claude Code or Codex. Pick a folder: it makes a copy with names, phone numbers, student numbers and other personal data replaced by tags like `[학생1]` (student 1) and `[전화1]` (phone 1), and opens the AI there. Files the AI produces come back with the real values.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/images/before-after-dark.png">
  <img width="680" src="docs/images/before-after-light.png" alt="A Korean counselling note. The name and phone number in the original become [학생1] and [전화1] in the copy the AI reads, and turn back into the real values in the file the AI wrote. Made-up data.">
</picture>

Finding and replacing happens entirely on your computer. Your original files are not changed.

> [!IMPORTANT]
> This is an early version and **it misses names**: about 9 in 100 in our 850 made-up Korean school texts, or about 6 in 100 if you give it a student roster. It targets Korean school documents only, and its on-screen messages are in Korean.

## Install and run

You need [uv](https://docs.astral.sh/uv/getting-started/installation/) and either Claude Code (2.1.348 or later) or Codex (0.177.3 or later) in your terminal.

```bash
uv tool install git+https://github.com/airmang/ai-privacy-mask

ai-privacy-mask <folder>                        # Claude Code
ai-privacy-mask <folder> --app codex            # Codex (not yet tested on Windows)
ai-privacy-mask <folder> --roster students.csv  # misses fewer names
```

Results are saved in a folder named `AI 결과` inside yours. Only sessions opened with this command are masked. To continue one, use `ai-privacy-mask <folder> -- --continue`, not `claude --resume`.

The table linking tags to real values is stored unencrypted in `~/.aegis`, along with the masked copies. Delete it when you no longer need it.

## What it covers

It masks names, phone numbers, emails, addresses, birth dates (year only), student numbers, bank account numbers and more.

| Files | What happens |
|---|---|
| `.hwpx` `.xlsx` `.docx` `.pptx` `.txt` `.md` `.csv` `.json` | Masked copy in the same format |
| Hancell `.cell`, old Excel `.xls` | Masked copy as `.xlsx`; results are `.xlsx` too |
| `.pdf` with real text | Masked copy of the text and tables only |
| `.png` `.jpg` `.webp` `.bmp` `.tif` | Not sent, unless you install the photo version below. **Faces, handwriting and text it cannot read stay visible to the AI** |
| `.hwp`, scanned PDFs, `.heic`, password-protected files | Not sent; you are told they were left out |

```bash
uv tool install --reinstall "ai-privacy-mask[photo] @ git+https://github.com/airmang/ai-privacy-mask"
```

Every request the two apps send to the AI also passes through this tool, so names in your prompts and in command output are checked again before they leave.

## Contributing

Issues and pull requests are welcome in English or Korean: names it missed, install problems, support for other languages, fields or agents. **Don't post real personal data.** The test texts and scorer for the name model are in [benchmark](benchmark). To report a way data leaks out, see [SECURITY.md](SECURITY.md).

The messages between the masker and the AI app are defined separately as [RPP](rpp/README.en.md), a draft protocol, so either side can be swapped.

## License

[AGPL-3.0](LICENSE). The `rpp` and `benchmark` folders are [Apache-2.0](rpp/LICENSE). Model credits are in [NOTICE.md](NOTICE.md).
