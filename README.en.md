# ai-privacy-mask

Masks personal data before you hand files to Claude Code or Codex.

[한국어](README.md)

Give it a folder. It makes a copy with names, phone numbers, emails, addresses, birth dates and student numbers replaced by tags like `[학생1]`, and opens the AI there. Files the AI produces come back with the real values. All masking happens on your computer.

This is a test release and it misses names: about 7.5% in our synthetic Korean school documents, 2.2% if you give it a roster. It only targets Korean school documents for now, and the messages on screen are in Korean.

```
uv tool install git+https://github.com/airmang/ai-privacy-mask
ai-privacy-mask <folder>                # Claude Code
ai-privacy-mask <folder> --app codex    # Codex (not tested yet with this package)
```

The table linking tags to real values is stored unencrypted in `~/.aegis`. Delete it when you are done.

Issues and pull requests are welcome, in English or Korean: names it missed, install problems, guards for other languages or fields, other agents. Don't post real personal data.

The messages between the masker and the AI app are defined separately as [RPP](rpp/README.en.md), a draft protocol, so either side can be swapped.

## License

[AGPL-3.0](LICENSE). The `rpp` folder is [Apache-2.0](rpp/LICENSE). Model credits are in [NOTICE.md](NOTICE.md).
