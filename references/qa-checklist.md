# QA Checklist

新图采用[论文绘图规范](figures.md)，运行 `scripts/plot_style.py` 可生成样图。单图保持原比例居中。先判断是否需要查表，确需表格才按内容计算列宽。交付前运行 `python scripts/check_layout.py 报告.pptx`，逐页核查过宽图表和图片变形。

Run this after building the deck.

## Render

- `python scripts/qa_render.py <new-deck.pptx>` — produces a PDF, per-page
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
- The section banner box sits flush with the native red ribbon (`left=3.080`,
  `top=0.000`, `width=6.920`, `height=0.768` in), with empty `<a:lstStyle>`,
  zero text-frame insets, `wrap="none"`, `vertical_anchor=MIDDLE`, `spcPct=100000`,
  and white bold text matching the selected horizontal position (`±0.02 in` of the red bar vertical midpoint
  `0.384 in` on rendered pages). A title that overflows is too long; one sitting
  low still carries template `<a:lstStyle>` spacing — fix with `style_banner()`.
- No figure is drawn over text — a figure's white background hides anything
  behind it. A figure-heavy slide keeps its text short so the figure has room;
  the slide is not half-empty and not overcrowded.
- Figures and tables are sharp and readable at projection size.
- Slide heading is 20 pt bold; sub-headings 14 pt bold; body 14 pt.
- Compare plot size and text hierarchy with a similar reference page. Remove filler.

## Formulas

- Every variable, symbol, and equation is a rendered LaTeX image — in display
  equations and inside explanatory prose alike. No math is typed into a text
  box; no hand-made subscripts.
- Formula images are sharp after PDF export — not blurry or pixelated.
- Formulas are placed at natural 14 pt size: an inline symbol ~0.15–0.25 in, a
  one-line equation ~0.2–0.3 in, a two-line equation ~0.45–0.55 in. None reads
  as an oversized banner.
- Each inline symbol sits cleanly on the PowerPoint baseline (`tex_bl = pic_bottom -
  baseline_depth_in` matches `box_top + 0.922 * size_in` within `±0.002 in`; in
  `qa_render.py` LibreOffice PDFs, `LO_bl - tex_bl ≈ +0.015 in` confirms exact
  PowerPoint alignment), and zero text/formula overlaps occur (`ovl=0` in
  `pdfplumber`) with balanced left/right gaps even on acronym- or digit-heavy lines.
- Symbol-explanation prose is editable PowerPoint text (separate `word_wrap=False`
  run boxes before/after each formula); only the symbols in it are floated LaTeX images.
- Every formula has an entry in `formulas.json` / `manifest.json` (and every `inline`
  entry carries `baseline_depth_px` and `baseline_depth_in`).

## Tables

- Every data table is a native PowerPoint table (clickable, editable cells) —
  not a picture of a table and not text boxes plus drawn lines. Open the .pptx
  and click a cell to confirm, or check that `has_table` shapes exist.
- Cell text (Chinese / English / numerals) is native cell text, not an image.
- Only formulas inside cells are images, centred and fitted in the cell; that
  cell's own text is empty.
- Table style matches the reference: thin grid, project header fill or no fills, 微软雅黑 12 pt, centred,
  bold header.

## 连续页面复核

- 查看工作记录中的手工范例日期和页码。逐组检查原图的任务与本次是否相同，保留有利于跨页比较的重复布局。
- 检查屏幕正文是否混入写作提示、虚构后续计划、未经验证的原因，或与图中标注逐字重复的区间。

- 用不同输出目录渲染两稿，避免 qa_render.py 清理上一份页面。先按用途比较，再逐页检查。项目指定的目录、配色和编号优先于默认值。
- 运行 `python scripts/compare_style.py REF.pptx NEW.pptx`。默认从第 3 页到“谢谢”之前，可传 `--reference-pages 3:19 --draft-pages 3:34`。标题按左上区域估计，编号只统计显式数字前缀，自动列表、图中文字和组合内文字不计。连续三页出现相同的表格和编号特征时逐页查看，不能据此判定版式相同或设比例指标。
- 对照大纲逐项查图中标记、并排对象、原始条件和出处。检查每个新增表格的查阅用途，每个小标题能否删除，每个末句是否复述。保留有独立作用的部分。
- 连读同题页面，确认读者能从前页结果看懂下一步为何进行。图内读数与正文逐项复核，避免把推测改成实测结论。

## Content

- The 汇报内容 slide accurately lists progress since the last meeting.
- Across each experiment sequence, conditions, method and results are recoverable.
- Each algorithm section connects measurement, model, and control action.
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

    python scripts/fix_shape_ids.py deck.pptx deck-powerpoint-clean.pptx

The cleaner is metadata-only unless it finds a non-renderable negative extent;
it should not reduce visible shape/image counts.

Use `python scripts/check_bundle.py` to test the installation. For a custom deck,
verify relationship targets, slide counts and notes back-links. These checks do
not replace opening it in Microsoft PowerPoint.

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
- Verify each slide → notesSlide → slide round trip after renumbering and inspect internal links.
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
