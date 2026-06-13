---
name: group-meeting-pptx
description: Create or improve formula-heavy research group meeting PowerPoint decks in the user's established lab-update style. Use when asked for 组会汇报, 课题组汇报, 科研进展 PPT, lab/group meeting slides, weekly research updates, progress-report decks, or technical research presentations with dense formulas, derivations, experiments, circuits, tables, instrument results, or appendix backup slides. This skill governs group-meeting structure, local visual style, LaTeX math asset policy, and QA; use the existing academic-pptx and pptx-generator skills for general academic argument and PPTX implementation details.
---

# Group Meeting PPTX

Build lab group-meeting progress decks (组会汇报) that are visually identical to
the user's established deck: the same institutional template, the same dense
technical layout, the same formula treatment.

## The one rule that makes decks match

A group-meeting deck gets its identity from an institutional PowerPoint template
— several slide masters, dozens of layouts, a theme, and a full-bleed background
image carrying the school logo, the red title bar, and the tick motif. You
cannot reproduce that by *describing* it and rebuilding from scratch. A
from-scratch pptx inherits the default Office theme, has no real masters, and any
redrawn logo or bar is "close" but never identical. That mismatch is the single
reason a generated deck looks wrong.

So never rebuild. **Build the new deck inside a copy of the institutional
template.** Duplicate its slides — each copy points at the same master, so its
chrome is byte-identical, not redrawn — then refill the text, figures, and
formulas, and delete the slides you don't need. `scripts/deckbuilder.py` does the
slide duplication and deletion that python-pptx cannot do natively.

**The template ships with the skill.** `assets/template.pptx` is a clean,
content-free copy of the lab's template — all 9 masters, 38 layouts, theme, and
backgrounds (logo / red bar / ticks), but no private slide content. So the deck
comes out in the same style on any machine, with no reference deck supplied.
`deckbuilder.bundled_template()` returns its path and `BUNDLED_INDICES` gives the
four slide roles (cover 0, toc 1, skeleton 2, closing 3). Only build into a
user-supplied deck instead when they explicitly want to match a specific newer
deck — then re-read its indices with `deckbuilder.py inspect`.

This is the method, not a fallback or an enhancement.

## Cross-agent path rule

This skill is portable across Agent Skills-compatible tools because all
supporting files live beside `SKILL.md`. Resolve every bundled path from the skill
directory, not from the user's current project:

- Claude Code: use `${CLAUDE_SKILL_DIR}` when writing commands.
- Other skill-aware agents: locate the directory containing this `SKILL.md` and
  treat it as `SKILL_DIR`.
- Generic agents: ask the user for the checked-out skill directory if it is not
  discoverable.

Examples:

```bash
python "$SKILL_DIR/scripts/render_math_assets.py" formulas.json --output-dir math --font-size 14
python "$SKILL_DIR/scripts/qa_render.py" deck.pptx
```

Keep generated PPTX files, rendered math assets, and QA output in the user's
working project. Do not write build artifacts into the installed skill directory.

## Workflow

1. **Use the bundled template** — `deckbuilder.bundled_template()`, with slide
   roles in `BUNDLED_INDICES`. No need to find or ask for a reference deck; the
   institutional chrome ships with the skill, so the style is identical on any
   machine. Only build into a user-supplied deck instead when they explicitly
   want to match a specific newer deck — then re-read its indices (step 3).

2. **Read the source material** the user gave you — notes, papers, figures, code
   results, schematics, exported PDFs — and plan the deck with
   `references/workflow.md`. This is a progress update, not a conference talk.
   When the user asks to convert a document "completely" or "one-to-one" into a
   group-meeting deck, preserve the source document's conceptual order as the
   deck order. Do not create a separate "full-text restoration" section after a
   summarized deck. The whole deck should follow the source's section flow, with
   each dense paragraph, equation, figure, and table converted into the local
   group-meeting slide language.

3. **(Only for a user-supplied deck) inspect it:**
   `python "$SKILL_DIR/scripts/deckbuilder.py" inspect <that.pptx>` maps every
   slide so you can pick the cover, the 汇报内容 TOC, a clean skeleton content
   slide, and the closing 谢谢 slide. Skip this for the bundled template — its
   roles are fixed in `BUNDLED_INDICES`.

4. **Render the math.** Collect every display equation and every inline symbol
   into one `formulas.json` and render it Times-style at the body text size:
   `python "$SKILL_DIR/scripts/render_math_assets.py" formulas.json --output-dir math --font-size 14`
   (`references/formulas.md`). Every symbol — in equations and inside
   explanatory prose alike — is a LaTeX image; nothing mathematical is typed into
   a text box. For symbols inside bullets, wrap LaTeX in `« »` in the
   (raw-string) bullet and let `Builder.text()` float it — add
   `mathmark.collect_file("build.py")` to the formula list before rendering so
   the fragments get rendered (`scripts/mathmark.py`,
   `references/formulas.md`). Ids must be unique **ignoring case**
   (case-insensitive filesystems). Inline images are placed against the deck's
   render font (Microsoft YaHei) — `example_build.py` measures with it so symbols
   don't drift on acronym-heavy lines.

5. **Build into a copy.** Write a build script following `scripts/example_build.py`
   and its `Builder` class. Duplicate the cover, the TOC, one skeleton per content
   slide, and the closing. In the TOC, keep only 「汇报内容：」 at 20 pt bold; all
   numbered lines after it are 14 pt regular body text. Build each content slide
   as a vertical stack of blocks (`references/local-style.md`): editable
   PowerPoint text for the heading, sub-headings, and symbol-free prose; centred
   LaTeX images for display formulas; editable Chinese text with inline LaTeX
   symbol images for symbol explanations (式中 lines); **native editable tables**
   (`Builder.table` / `add_table`) for all tabular data, with LaTeX images floated
   into cells only where the cell holds a formula; cropped figures clamped inside
   the slide. In every content text box, the 20 pt heading, 14 pt bold
   sub-headings, and 14 pt body paragraphs must start on the same visual left
   edge. Centre the red-bar banner title both ways. Then `keep_only_new()` to
   drop the template's own slides and `save()`.

6. **Make the saved package PowerPoint-safe.** `TemplateDeck.save()` calls
   `scripts/fix_shape_ids.py` automatically. This is not optional: LibreOffice
   and WPS tolerate OOXML that Microsoft PowerPoint repairs. The cleaner strips
   stale `custDataLst` / `ppt/tags` metadata, deduplicates shape IDs and
   `a16:creationId`, removes stale slide relationships, renumbers slide parts
   into logical `slide1.xml...slideN.xml` order, updates `docProps/app.xml`, and
   clamps negative width/height extents such as `<a:ext cx="-47096" cy="-23570">`
   to zero. To repair a deck produced outside `TemplateDeck.save()`, run:
   `python "$SKILL_DIR/scripts/fix_shape_ids.py" input.pptx output-powerpoint-clean.pptx`.

7. **Match the layout density and left edge** using `references/local-style.md`
   — fill each content slide from the banner down to the bottom margin, and check
   that 14 pt paragraph text aligns with the 20 pt heading at the left. A sparse,
   half-empty slide or a stepped body indent is a failure mode.

8. **QA.** `python "$SKILL_DIR/scripts/qa_render.py" <new-deck.pptx>` renders it
   to PDF and a contact sheet. Run it on the reference deck too and compare page
   by page with `references/qa-checklist.md`. Revise until they match. When
   Microsoft PowerPoint is available, open the final PPTX there once; a clean
   deck must not show the "PowerPoint found a problem with content" repair
   prompt.

## Tables

Use tables whenever the source is already a table or when content is naturally
comparative: model correspondences, parameter lists, component comparisons,
spectral-line summaries, noise budgets, observability cases, acceptance
criteria, or measurement result matrices. Do not flatten these into a stack of
body paragraphs just to make generation easier; the resulting slide is harder to
scan and less faithful to the document.

**Always a native, editable PowerPoint table — never an image of a table or a
cluster of drawn lines.** A table that comes out as a picture (or as positioned
text boxes plus line shapes) cannot be edited and is the failure mode to avoid.
`deckbuilder.add_table` (or `Builder.table` in `example_build.py`) builds a real
table; use it for every data table.

Style (matches the reference deck, baked into `add_table`):

- Thin grid borders, no cell fills, Microsoft YaHei, 12 pt, centred, middle
  vertical anchor, bold header row. Keep the table inside the content band.
- Build all ordinary cell content — Chinese, English, numerals — as native cell
  text. Never rasterize a text table into a picture.
- Prefer more rows on one slide over turning a table into prose. If a table is
  too wide, split it across slides with the same columns.
- **Only mathematical content inside a table is a LaTeX image.** Leave that cell's
  text `""` and float the formula image over it with `place_in_cell` (pass
  `formula_cells={(row, col): formula_id}` to `Builder.table`); the helper centres
  it and shrinks it to fit. If a formula is too big for the cell, put a short
  editable label like "见式(3)" in the cell and place the equation above or below
  the table as a display image.

## References

- `references/workflow.md` — deck sequence and what each slide must say.
- `references/local-style.md` — verified geometry, fonts, colors, slide types.
- `references/formulas.md` — Times-style LaTeX formula policy and sizing.
- `references/qa-checklist.md` — final visual and content checks.

## Assets and scripts

- `assets/template.pptx` — the bundled clean institutional template (4 slides,
  full master/layout/theme/backgrounds, no private content). The default build
  source; `deckbuilder.bundled_template()` resolves it.
- `scripts/deckbuilder.py` — `bundled_template()` / `BUNDLED_INDICES`; the
  `TemplateDeck` class (duplicate / delete / reorder slides); `fill_textframe`;
  `clone_shape`; `text_bottom_estimate`; native-table helpers `add_table` /
  `place_in_cell` / `cell_rect`; and the `inspect` CLI.
- `scripts/fix_shape_ids.py` — final PowerPoint compatibility cleaner. It runs
  automatically from `TemplateDeck.save()` and can also repair existing decks.
- `scripts/render_math_assets.py` — LaTeX formulas → transparent Times-style PNGs.
- `scripts/qa_render.py` — render a deck to PDF + contact sheet for QA.
- `scripts/example_build.py` — the worked build script (Builder class) to adapt.

## Defaults

- Match the template's page size (the reference is 4:3, 10 x 7.5 in). Do not
  switch to 16:9 — it breaks the master and the visual match.
- Content slides are white, dense, and technical. A group-meeting deck states
  what changed, what was measured, what is still uncertain, and what is next —
  not polished marketing.
- Dense derivations and lookup tables not needed for narration go in backup
  slides after the closing slide.
- Keep formulas in JSON/TeX, figures in their source files, results traceable to
  data, so the deck can be re-rendered and audited.

## A different institution's template

The bundled template carries this lab's (西安电子科技大学) chrome. If a user from
a different group wants their own institution's style, build into a copy of one
of their decks with the same duplicate-and-refill method (`deckbuilder.py inspect`
to find the four slide roles), or rebuild `assets/template.pptx` from it with the
same approach used to make the bundled one (keep cover / TOC / a clean content
slide / closing; blank the private text). The method is identical — only the
template file changes.
