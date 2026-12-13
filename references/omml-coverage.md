# OMML coverage

What `scripts/omml2mtef.py` can encode, and what happens to everything else.

## Faithful

| Element | Meaning | Encoding |
| --- | --- | --- |
| `m:r` | a run of characters | one char record each, typeface chosen per character |
| `m:f` | fraction | `TMPL 14`, numerator line + denominator line |
| `m:sSup` | superscript | `TMPL 15` variation 0 |
| `m:sSub` | subscript | `TMPL 15` variation 1 |
| `m:rad` | radical | `TMPL 13`, variation 0 = square root (degree line is null), variation 1 = nth root |
| `m:e`, `m:num`, `m:den`, `m:sup`, `m:sub`, `m:deg` | argument containers | unwrapped, contents emitted in order |
| `m:oMath`, `m:oMathPara` | formula root / paragraph | unwrapped |
| `*Pr`, `m:ctrlPr` | style properties | skipped |

Sub/superscript nesting works (`x^2` inside a fraction is fine) because the
walker recurses. There is no `m:sSubSup` support yet, so `x_i^2` written as a
single element degrades; two separate scripts (one `m:sSub`, one `m:sSup`)
encode correctly.

## Degrades to plain text

The characters survive, the typesetting does not.

| Element | Meaning | What breaks |
| --- | --- | --- |
| `m:nary` | integral, sum, product | limits collapse onto the same line as the operand; the `∫`/`∑` sign is whatever character was in the run |
| `m:m` | matrix | all rows concatenate into one line |
| `m:eqArr` | equation array | all rows concatenate |
| `m:d` | delimiter group | the brackets themselves are lost |
| `m:acc` | accent (vector arrow, hat) | the accent is lost |
| `m:bar` | overline / underline | the bar is lost |
| `m:groupChr` | under/over bracket, arrow | decoration lost |
| `m:limLow`, `m:limUpp` | lower / upper limit | becomes an ordinary sub/superscript |
| `m:func` | function application (`sin`, `log`) | becomes plain characters, loses upright spacing |
| `m:box`, `m:borderBox`, `m:phant` | box, border, phantom | decoration lost |

`unsupported_features()` reports these by element name, and
`describe_features()` turns the names into a sentence. `convert.py` calls both
before rendering and prints one line per affected formula.

## Why not just add the missing templates

MTEF v3 does have records for them: `tmNARY = 4`, `tmROOT = 5`,
`tmEQARRAY = 7`, `tmMATRIX = 9`. The byte layout for each is documented in
MathType's MTEF v3 specification (the original hosted page is gone; the
`mathtypejx` parser on GitHub reads them correctly).

The reason they are absent here is verification, not difficulty: each new
template needs a byte-exact reference stream from a WPS-authored document
containing that construct, otherwise the encoding is guesswork that happens to
open. `tests/test_mtef3.py` only pins the structures that have such a reference.

Adding one is a three-step job:

1. Produce the construct in WPS, save the docx, extract the
   `Equation Native` stream from `word/embeddings/oleObjectN.bin` with
   `cfb.cfb_read`.
2. Diff it against what the encoder produces for the same OMML. The delta tells
   you the selector, the variation byte and the child line order.
3. Add the builder to `mtef3.py`, wire it into `walk()`, add the reference bytes
   to `tests/test_mtef3.py`, and remove the element from the degrade list in
   `omml2mtef.py`.

## What is not inspected at all

- `word/comments.xml` — formulas inside comments are not converted. Comments are
  rarely printed, so this has not mattered in practice.
- Alt text, custom XML parts, and anything outside `word/`.
