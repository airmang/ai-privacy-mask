# RPP: Reversible Pseudonymization Protocol

> Public draft 0.3. We are asking for feedback. Messages may change before 1.0. The specification is currently written in Korean; the [JSON Schema](spec/0.3/protocol.json) and the [conformance tests](conformance) can be used with any language.

RPP defines the messages between an AI agent (the host) and a guard, a small program on the user's own computer. The guard replaces names, phone numbers and similar values with placeholders such as `[Name1]` before text goes to a model, and puts the real values back into the answer.

Tools that do reversible pseudonymization already exist. RPP is about the interface, so that a guard for one language or field and an agent can be built separately and swapped.

Run these in this folder.

```
python examples/host.py                                              # smallest host (Python 3.11+, no dependencies)
python conformance/run.py -- <your guard command>                    # test a guard
python conformance/watch.py --report out.txt -- <your guard command> # set this as the guard command in your host
```

`watch.py` sits between your host and the guard, and writes any request that breaks the specification to the report. Run your agent as usual with it in place.

Every guard implements six JSON-RPC 2.0 methods over stdio: `initialize`, `scope/open`, `scope/delete`, `mask`, `check` and `restore`. Files, rosters and human review are optional features the guard announces.

To try it with Claude Code or Codex, install [ai-privacy-mask](../README.md), the package in the root of this repository (AGPL-3.0): `uv tool install git+https://github.com/airmang/ai-privacy-mask`. It contains a guard for Korean school documents and the code that attaches it to both apps. Opening Codex with this package has not been tested yet.

**What it does not do**

- Guards miss names. The Korean school guard we measured, which ships in [ai-privacy-mask](../README.md), missed 7.5% of 2,017 names with no student roster and 2.2% with a full roster, in 369 synthetic documents. Real documents may differ.
- People may still be identifiable from context, and text inside images is not masked.
- Passing the tests says that the messages are right. It says nothing about detection quality or legal compliance.

No outside developer has integrated RPP yet. If you try, please open an issue, in English or Korean, and use made-up values only.

License: everything in this folder is [Apache-2.0](LICENSE).
