# ai-privacy-mask

**Use Claude Code and Codex on your files with the personal data masked.**

[한국어](README.md) · [RPP specification](rpp/README.en.md)

Point it at a folder. It makes a copy in which names, phone numbers, email and home addresses, birth dates and student numbers are replaced by placeholders such as `[학생1]`, and opens the AI app there. Result files get the real values back. Detection, masking and restoring all run on your computer.

```
uv tool install git+https://github.com/airmang/ai-privacy-mask
ai-privacy-mask <folder>                # Claude Code
ai-privacy-mask <folder> --app codex    # Codex
```

> [!WARNING]
> **It misses names.** In 369 synthetic Korean school documents it missed 7.5% of 2,017 names without a roster and 2.2% with a full one. Real documents may differ. This is a 0.1 test release, so try it with made-up data first.

- The guard that ships with it is built for Korean school documents. Messages on screen are in Korean.
- It has been run end to end once with Claude Code on Windows. Opening Codex with this package has not been tested yet.
- The table that links placeholders to real values is stored unencrypted in `~/.aegis`.
- People may still be identifiable from context. Using this tool does not by itself meet any legal requirement.

The guard and the app talk over RPP (Reversible Pseudonymization Protocol), so either side can be replaced. Plug in a guard for another language or field with `--guard "<command>"`. The draft specification, conformance tests and examples are in [rpp](rpp/README.en.md).

## Help wanted

This was published early because one person cannot check everything.

- Tell us what it missed or masked by mistake, and where installing or using it got stuck. Reports from Codex and macOS are especially useful.
- Connect RPP to the agent you use. No outside developer has done so yet.
- Build a guard for another language or field. The [conformance tests](rpp/conformance) check it against the specification.
- If a specification for the same job already exists, point us to it.

Open an [issue](https://github.com/airmang/ai-privacy-mask/issues) or a pull request, in English or Korean. **Use made-up values only.**

## License

The program is [AGPL-3.0](LICENSE). The [rpp](rpp) folder is [Apache-2.0](rpp/LICENSE), and so is the name model ([NOTICE.md](NOTICE.md)).
