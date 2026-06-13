# Formula and Symbol Policy

Every piece of mathematical content is a LaTeX-rendered image — display equations
AND every symbol that appears inside explanatory prose (variables, subscripts,
Greek letters). Nothing mathematical is typed into a PowerPoint text run, and
there are no hand-made subscripts. The reference deck sets all its math in
MathType; a typed `Vπ` next to a rendered equation looks wrong immediately.

`scripts/render_math_assets.py` renders Times-style (newtxtext + newtxmath) to
match the deck's MathType look — LaTeX's default Computer Modern would stand out.

## Two ways math appears on a slide

- **Display equation** — a formula on its own line. Rendered (mode `display`)
  and placed as a centred image.
- **Inline symbol** — a symbol inside a Chinese sentence (a 式中 definition, a
  symbol-heavy explanation). Each symbol is rendered as a small image (mode
  `inline`) and floated into a gap in editable PowerPoint text: the Chinese
  stays editable, the symbols are LaTeX. PowerPoint cannot reflow an image
  inside a text run, so each symbol is a separate floating picture over a gap —
  exactly the structure of the MathType formulas in the reference deck.
  `example_build.py`'s `explain()` lays this out.

## Workflow

1. Collect every display equation and every inline symbol into one JSON list
   before building slides.
2. Render at the body text size:
   `python "$SKILL_DIR/scripts/render_math_assets.py" formulas.json --output-dir math --font-size 14`.
   This writes one transparent 600 DPI PNG per entry plus `manifest.json`.
3. Place each PNG **at its natural size** from the manifest (`width_px/dpi`,
   `height_px/dpi`). Rendered at 14 pt, the natural size matches the body text —
   never pick an arbitrary height; that is how formulas become oversized banners.
4. Keep `formulas.json` and `manifest.json` with the deck so math is traceable
   and re-renderable.

## Formula JSON

Stable, role-describing ids. Display equations and inline symbol chunks together:

```json
{"formulas": [
  {"id": "eq-affine", "latex": "\\mathbf{h}_D=\\mathbf{o}_D+A_D\\mathbf{z}(\\boldsymbol{\\varphi})+\\mathbf{n}", "mode": "display"},
  {"id": "s-hd",  "latex": "\\mathbf{h}_D", "mode": "inline"},
  {"id": "s-phi", "latex": "\\boldsymbol{\\varphi}=(\\varphi_I,\\varphi_Q,\\varphi_P)", "mode": "inline"}
]}
```

An inline symbol chunk can be a single variable or a few related symbols.

## Modes

- `inline` — a symbol or short fragment to place inline in text.
- `display` — a standalone equation; rendered with `\displaystyle`.
- `raw` — the entry already includes its own math environment.

## Sizing

Rendered at 14 pt and placed at natural size, the math matches the text by
construction:

- an inline symbol is about 0.15–0.25 in tall;
- a one-line display equation about 0.2–0.3 in;
- a two-line equation (matrix, stacked fraction) about 0.45–0.55 in.

Nothing larger — a formula over ~0.5 in reads as an oversized banner against
14 pt text. The key equation may be at most marginally larger than the rest.

## Inline baseline alignment

A floated inline symbol must align its **baseline** to the text baseline, not its
bounding-box centre. A symbol with ink below the baseline (a subscript, or
`\varphi` / `J` / `\kappa`) has its bounding box stretched downward — centring
the box then leaves the symbol sitting visibly too high. `explain()` corrects
this: it drops such symbols by a small fixed amount so the symbol's baseline
meets the text baseline. Always confirm with `qa_render.py`.

## Inline symbols in bullets: the « » markup

To make *every* math symbol in body prose an image (not typed text), wrap LaTeX in
`« »` inside an otherwise-CJK bullet and `Builder.text()` floats it automatically:

```python
B(r"式中 «\mathbf{h}» 为观测，«M» 为待标定矩阵，«\delta_k=1/(\sqrt{ER_k}-1)» 为泄漏。")
```

Wiring (`scripts/mathmark.py`): both the renderer and the build derive the same id
from the LaTeX (md5), so the markup is the single source of truth.

1. **Bullets with LaTeX must be RAW strings** — `B(r"…«\cos\varphi»…")`. A normal
   string mangles `\t`→TAB, `\v`→VT, so the runtime string differs from the source
   and the rendered id no longer matches. 
2. Before rendering, add every fragment to the formula list:
   `formulas += [{"id": i, "latex": l, "mode": "inline"} for i, l in
   mathmark.collect_file("build.py").items()]`, then run
   `render_math_assets.py`.
3. Keep `« »` **only inside bullet string literals** — never in code/comments, or
   the collector regex swallows a code span as a bogus fragment. Detect markup with
   `mathmark.DELIM.search()`, never a literal `"«"`.

This float approach suits prose lines with a handful of symbols. A long
number/unit-dense line (a parameter spec `Pin=0 dBm、R=0.9 A/W、Vπ=5 V…`) accrues
too much width error — keep such spec lines as plain text, or use a native table.

## Inline placement is measured against the render font

`explain()` places each floated image at the predicted **cumulative width** of the
text before it. Predict with the **same font the deck renders in** or the symbols
drift — worst on acronym-heavy lines (`MZM`/`DPMZM`/`QUAD`), because Microsoft
YaHei's Latin is wide (`M`≈0.98 em, `W`≈1.02). The deck's runs are YaHei, which
LibreOffice/PowerPoint render with — confirm via `pdffonts <qa.pdf>` (look for
`MicrosoftYaHei`). `example_build.py` measures with `~/Library/Fonts/msyh.ttc` via
PIL (`_text_em`); it falls back to other CJK fonts, then a heuristic. A per-char
heuristic or the wrong CJK font visibly misaligns. Always confirm with `qa_render.py`.

## Case-insensitive formula ids

macOS and Windows filesystems are case-insensitive: ids differing only by case
(`s-M` vs `s-m`, `s-FI` vs `s-fI`) write to the **same** `.png` and silently
overwrite each other (wrong equation shown). `render_math_assets.py` now rejects
case-insensitive duplicates; keep every id unique ignoring case. Symptom if it ever
slips through: manifest count N but fewer `.png` files on disk.

## Dense layout

The reference packs many small formulas among compact 14 pt text. A page with a
dozen small formula images is correct for an internal group meeting — far better
than one large equation surrounded by blank space. Group whitespace between
derivation *stages*, not around every formula; split a long derivation across
slides (definition, transformation, simplification, conclusion). Annotating every
formula with a 式中 variable line fills slides fast — if a figure then gets clamped
tiny or text runs off the bottom, split into a text/derivation slide + a figure
slide rather than cramming.

## QA targets

Render and check: `V_\pi`; `H_1, H_2`; `\alpha_x, \phi_t`; fractions; matrices;
Bessel functions `J_1(m)`; angles `45^\circ`; subscripted units. Compare
formula-heavy pages to the reference — if formulas are oversized, float in blank
space, or sit off the text baseline, revise toward the compact reference rhythm.
