# QA Checklist

Run this after building the deck.

## Render

- `python "$SKILL_DIR/scripts/qa_render.py" <new-deck.pptx>` — produces a PDF, per-page
  images, and a contact sheet.
- Render the reference deck the same way once, and keep its contact sheet.
- Inspect every page image, and compare the two contact sheets side by side.

## Chrome — identical by construction, but verify

Because every slide was duplicated from the user's real template, the chrome
should match exactly. Confirm the duplication did not drop anything:

- Logo, red title bar, left tick motif, and header shadow are present on every
  content slide and look identical to the reference.
- The section banner sits on the red bar with white bold text, not clipped.
- The cover and closing slides match the reference cover and closing.
- Page size is still 4:3 (10 x 7.5 in).

If any of this is wrong, the build duplicated the wrong slide or edited the
master — fix the build script, do not patch the output.

## Layout

- Body text starts in the established content box and uses the reference's
  compact 14 pt density and tight line spacing — not loose Office defaults.
- No text overflows its box or collides with the banner, logo, or margins.
- In every content text box, the 20 pt bold heading, 14 pt bold sub-headings,
  and 14 pt regular body paragraphs start on the same visual left edge. If 14 pt
  lines sit indented to the right, clear the text-frame left inset and paragraph
  `marL` / `indent`.
- On the 汇报内容 slide, only the first line 「汇报内容：」 is 20 pt bold; all
  numbered items after it are 14 pt regular body text.
- The section banner title fits on the red bar and is centred on it both
  horizontally and vertically. A title that overflows is too long; one that
  sits off-centre means the banner box was not re-centred — fix the build.
- No figure is drawn over text — a figure's white background hides anything
  behind it. A figure-heavy slide keeps its text short so the figure has room;
  the slide is not half-empty and not overcrowded.
- Figures and tables are sharp and readable at projection size.
- Slide heading is 20 pt bold; sub-headings 14 pt bold; body 14 pt.
- Overall density matches the reference. Sparse, airy slides are the main
  failure mode — the reference is dense and technical.

## Formulas

- Every variable, symbol, and equation is a rendered LaTeX image — in display
  equations and inside explanatory prose alike. No math is typed into a text
  box; no hand-made subscripts.
- Formula images are sharp after PDF export — not blurry or pixelated.
- Formulas are placed at natural 14 pt size: an inline symbol ~0.15–0.25 in, a
  one-line equation ~0.2–0.3 in, a two-line equation ~0.45–0.55 in. None reads
  as an oversized banner.
- Each inline symbol sits on the text baseline — not floating above the line.
- Symbol-explanation prose is editable PowerPoint text; only the symbols in it
  are floated LaTeX images.
- Every formula has an entry in `formulas.json` / `manifest.json`.

## Tables

- Every data table is a native PowerPoint table (clickable, editable cells) —
  not a picture of a table and not text boxes plus drawn lines. Open the .pptx
  and click a cell to confirm, or check that `has_table` shapes exist.
- Cell text (Chinese / English / numerals) is native cell text, not an image.
- Only formulas inside cells are images, centred and fitted in the cell; that
  cell's own text is empty.
- Table style matches the reference: thin grid, no fills, 微软雅黑 12 pt, centred,
  bold header.

## Content

- The 汇报内容 slide accurately lists progress since the last meeting.
- Every experiment slide has settings, method, result, and interpretation.
- Every algorithm slide connects measurement, model, and control action.
- Every component-selection slide states the requirement and the chosen part.
- Backup slides follow the closing slide.
- Borrowed figures, datasheet values, and paper results carry an on-slide source.

## File

- The output file is small (the reference's heavy unused media is dropped on
  save). A bloated file means original slides were not deleted — call
  `keep_only_new()` or `delete()` for every template slide you did not keep.

## PowerPoint compatibility (not just LibreOffice / WPS)

`qa_render.py` renders with LibreOffice, which — like WPS — tolerates malformed
OOXML that **Microsoft PowerPoint rejects** ("PowerPoint found a problem with
content… repair", then blank slides). "It opens fine here" is not enough.

**Always run the package cleaner.** Decks built through `TemplateDeck.save()`
already do this automatically. For any deck made another way, run:

    python "$SKILL_DIR/scripts/fix_shape_ids.py" deck.pptx deck-powerpoint-clean.pptx

The cleaner is metadata-only unless it finds a non-renderable negative extent;
it should not reduce visible shape/image counts.

**Run the OOXML schema validator** when available:

    python <pptx-skill>/scripts/office/validate.py deck.pptx

It prints concrete errors, e.g. `Unreferenced file: ppt/media/image107.png →
will cause the document to appear corrupt`. Treat a non-PASS as a release blocker.
Important: the validator is necessary but not sufficient. It does not catch every
PowerPoint repair trigger, including duplicate creation IDs and negative extents.

Causes seen (all invisible to LibreOffice/WPS and to `qa_render.py`), in order of
how badly they bite — duplicating the template skeleton replicates all of them:

- **Shared / stale `<p:custDataLst><p:tags>` metadata.** The skeleton's
  banner/content box and the template layouts/masters can carry customer-data
  tag relationships. Cloning makes many slides share or inherit tag parts.
  PowerPoint may keep the first slide and STRIP later slides (blank content
  pages). The schema validator does NOT catch it. Symptom: many relationships of
  type `.../relationships/tags`, `ppt/tags/*` parts, or `custDataLst` blocks.
- **Duplicate `<a16:creationId>`** — Microsoft per-shape GUID; deep-copied shapes
  share it; PowerPoint needs it unique across the deck. Validator does NOT catch it.
- **Duplicate `<p:cNvPr id>` within a slide** — deep copies keep the source id.
  Validator does NOT catch it. (`cNvPr` is in the **presentationml** namespace —
  querying drawingml gives a false "all clear".)
- **Stale slide package structure** — python-pptx may leave old presentation
  slide relationships, slide parts named in historical order, and stale
  `docProps/app.xml` values such as `<Slides>40</Slides>` for an 85-slide deck.
  PowerPoint repairs by rewriting `slide1.xml...slideN.xml` and app properties.
- **Negative extents** — auto-fit/figure placement can produce a picture or
  shape with `<a:ext cx="-..." cy="-...">`. LibreOffice opens it; PowerPoint
  repairs it. If this happens near the slide bottom, the cleaner clamps the
  negative width/height to `0`, matching PowerPoint's own repair behavior.
- **Orphan parts** — media/tags parts no relationship references. Validator DOES
  flag these ("Unreferenced file…").

After `fix_shape_ids.py`, confirm the fix is real and lossless:

- Registered slide count equals `ppt/slides/slide*.xml` count.
- Slide parts are logically named `slide1.xml...slideN.xml`.
- `docProps/app.xml` `<Slides>` equals the actual slide count.
- Total visible shape/image/table counts are unchanged, except a negative-size
  object may become zero-size.
- No `ppt/tags/*`, `custDataLst`, tag relationships, missing relationship
  targets, duplicate `creationId`, duplicate per-slide `cNvPr id`, or negative
  `cx/cy/w/h` remain.
- The deck opens in Microsoft PowerPoint without a repair prompt. If PowerPoint
  is not available, say so explicitly; LibreOffice/WPS are not a substitute.

If a deck STILL triggers a repair prompt after all this, get ground truth:
open it in PowerPoint → Repair → Save As a new file → diff its slide XML and
relationships against the original to see exactly what PowerPoint changed.
