# ai-privacy-mask

Masks personal data before you hand files to Claude Code or Codex.

[한국어](README.md)

Give it a folder. It makes a copy with names, phone numbers, emails, addresses, birth dates, student numbers and bank account numbers replaced by tags like `[학생1]`, and opens the AI there. Files the AI produces come back with the real values. All masking happens on your computer. For birth dates, only the year is masked.

This is a test release and it misses names: about 7.5% in our synthetic Korean school documents, 2.2% if you give it a roster. On a harder set with many unusual names it misses about 9%, or 5% with a roster. It only targets Korean school documents for now, and the messages on screen are in Korean.

```
uv tool install git+https://github.com/airmang/ai-privacy-mask
ai-privacy-mask <folder>                # Claude Code
ai-privacy-mask <folder> --app codex    # Codex (tested on macOS)
```

It reads `.hwpx`, `.xlsx`, `.pptx`, `.docx`, `.txt`, `.md`, `.csv` and `.json`. Hancell `.cell` and old Excel `.xls` files are converted to `.xlsx`. PDFs with real text become a Markdown copy of their text and tables; a name or number split across lines in a narrow cell can leave a piece behind. Scanned PDFs, `.hwp` and password-protected files are left out. So are images, unless you install with `uv tool install --reinstall "ai-privacy-mask[photo] @ git+https://github.com/airmang/ai-privacy-mask"`: then names and numbers it can read in a photo are replaced with tags, but faces, handwriting and text it misreads stay visible to the AI.

The table linking tags to real values, with some of the text around names, is stored unencrypted in `~/.aegis`. Delete it when you are done.

Issues and pull requests are welcome, in English or Korean: names it missed, install problems, guards for other languages or fields, other agents. Don't post real personal data. Help with the name model is especially welcome: the test texts and scorer are in [benchmark](benchmark). To report a way data leaks out, see [SECURITY.md](SECURITY.md).

The messages between the masker and the AI app are defined separately as [RPP](rpp/README.en.md), a draft protocol, so either side can be swapped.

## License

[AGPL-3.0](LICENSE). The `rpp` and `benchmark` folders are [Apache-2.0](rpp/LICENSE). Model credits are in [NOTICE.md](NOTICE.md).
