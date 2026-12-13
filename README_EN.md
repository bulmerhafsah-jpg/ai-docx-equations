# ai-docx-equations

Turn the math formulas in an AI-generated `.docx` into **double-click editable WPS equation objects**.

AI writers (ChatGPT, Claude, DeepSeek, and most `python-docx` based generators) emit formulas as **OMML** (`<m:oMath>`). WPS Writer can display OMML and print it, but double-clicking does nothing — and it doesn't look like a formula inserted through WPS's own *Insert → Equation*. To be editable, a formula has to be an **Equation 3.0 OLE object** (`ProgID: Equation.KSEE3`) wrapping OLE streams, a VML shape and a PNG preview.

This tool rewrites every OMML formula into that object, in place.

```
python scripts/convert.py paper.docx -o paper_editable.docx
```

The run prints the crop size of each formula, the number of objects written, the remaining OMML count and the zip integrity. A correct run must end with `leftover m:oMath: 0`.

## Requirements

- **Windows** with **WPS Writer installed** — the script drives `KWps.Application` over COM to export a PDF and measure each formula's exact ink box. There is no way around this dependency: object sizing is measured from a WPS render.
- `pip install -r requirements.txt`

A quick check that WPS is reachable from your shell:

```powershell
New-Object -ComObject KWps.Application | Select-Object Version
```

If this prints a version, you're good. If it throws `80040154` (class not registered) or *access denied*, your terminal is in an isolated sandbox that cannot see the WPS installed on the machine — **the conversion will fail**, because it has to launch WPS.

## What converts faithfully

Runs of text, **fractions**, **superscripts**, **subscripts**, and **radicals** (square and nth roots; nesting works).

Everything else — integrals/sums, matrices, equation arrays, delimiter groups, accents, over/under bars, limits, function application (`sin`, `log`) — **degrades to plain text**: the characters survive, the typesetting does not. The tool lists every affected formula *before* it converts, so nothing degrades silently. See [`references/omml-coverage.md`](references/omml-coverage.md) for the full table.

## As an AI agent skill

The repo is also an agent skill: `SKILL.md` carries YAML frontmatter, so an agent can read the description and decide when to call it.

| Environment | Where to put it |
| --- | --- |
| DeepSeek Harness | `~/.dsh/skills/` or the project's `.dsh/skills/` |
| Claude Code | `~/.claude/skills/` |
| Cursor | `~/.cursor/skills/` (or project `.cursor/skills/`) |
| Codex CLI | `~/.codex/skills/` |

Once installed, tell the agent *"make the formulas in this paper double-click editable"* and it will run the conversion itself. If you're not using a skill system, ignore `SKILL.md` and call `scripts/convert.py` directly.

**Note on sandboxed agents:** the skill needs a terminal that can reach the machine's own WPS over COM (see *Requirements*). A cloud or VM-sandboxed agent — including sandboxed builds of Doubao / 豆包 — cannot reach it and will fail at the WPS step. Use a local IDE/agent running on the same Windows machine as WPS.

## Coverage

Body text (including text boxes), headers, footers, footnotes and endnotes. Comments are not processed.

## Tests

```
python -m unittest discover -s tests -v
```

43 cases, no pytest needed. Four of them compare against `Equation Native` byte streams produced by WPS itself — the only way to prove the container layout, tag tree, template selector and font decisions are all correct. Keep those green when touching the encoder.

The end-to-end cases need WPS; when COM is unavailable they are skipped rather than failed. CI runs Python 3.10/3.12 on Ubuntu and 3.9/3.12 on Windows; the 8 end-to-end cases skip on Linux and the remaining 29 must actually run.

## Pitfalls

The full list is in the *Pitfalls* section of [`SKILL.md`](SKILL.md). Three that bite most often:

- **Each part's rels may only be read once.** Re-reading inside a loop overwrites the previous relationship; the symptom is the first N−1 formulas rendering as blank images with only the last one correct.
- **`[Content_Types].xml` must declare `Default` entries for `png` and `bin`.** Documents produced by `python-docx` often declare only `jpeg`; without the defaults a strict reader throws `KeyError: no content type for partname`.
- **The preview PNG must carry DPI metadata.** Without it the image is read as 96 dpi, WPS scales it ~6×, and the bottom half of a fraction is clipped — numerator fine, denominator gone.

## License

MIT — see [LICENSE](LICENSE).
