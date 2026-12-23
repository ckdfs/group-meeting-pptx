---
name: group-meeting-pptx
description: Create or improve formula-heavy research group meeting PowerPoint decks in the user's established lab-update style. Use when asked for 组会汇报, 课题组汇报, 科研进展 PPT, lab/group meeting slides, weekly research updates, progress-report decks, or technical research presentations with dense formulas, derivations, experiments, circuits, tables, instrument results, or appendix backup slides. Match user-authored reference slides, preserve figure instructions, and verify the resulting PPTX.
---

# Group Meeting PPTX

## 开始制作前

所有资源路径以本文件所在目录为准。无需寻找作者工作区、安装其他技能或下载历史稿。产物写入本次任务的输出目录，勿覆盖内置文件。

1. 先读当前任务、大纲、项目已有的协作规则及 references/workflow.md。用户指定的材料优先。没有指定稿时以内置四份去名手工稿为参照。不要用未经认可的生成稿代替手工范例。
2. 读取 references/examples.md。对每个主要讲述任务用 `python scripts/find_examples.py 关键词` 找到手工范例，查看对应的连续页图，记录取舍。只借鉴表达和布局，不引入旧实验事实。范例检索不能代替阅读用户指定稿。

   分开处理母版与写法。默认用 assets/template.pptx 的副本承载校徽、红条和背景，索引见 BUNDLED_INDICES。逐页看参考稿渲染图，读连续几页正文，记录哪些内容沿用、哪些内容向前推进。区分大组会和周会的封面、目录、编号、强调色要求。指定旧稿也可用作风格参照，无需把私人内容装进模板。
3. 先找原图，再为每页记下大纲要求、原图出处、要读的具体位置和新增事实。保留用户指定的图上标注、并排比较、测量条件和页序。完整转换文档时按原顺序覆盖段落、公式、图表，不另做重复的全文附录。
4. 先做同一问题的连续两三页，渲染后与参考稿相似页面比较，再扩展全稿。无需等待用户确认。已有明确版式要求时遵照执行，通用学术演示建议不得覆盖本项目规则。

## 正文取舍

- 正文直接写操作、观察和判断。不要把“承接上一页”“待验证推断”等编辑提示印在页面上。图上已就近标出的读数无需在多处反复抄写。
- 按研究过程写。接续上一页的观察，交代为何做下一项测量、改动或计算。无来源的动机、因果、第一人称经历不得添加。计划和已做实验要区分。
- 页标题可以连续沿用。只有同页确有不同内容需要区分时才增设小标题。项目要求编号时保留编号，避免把同一意思在标题、小标题、图题和末句反复写出。
- 优先给原图留足空间。图上需要读的位置就近解释。新增表格须说明听众需要查哪一项数值，新增结论须有图表未直接交代的判断或后续动作。禁止为了填满页面增加定义、表格或总结句。
- 对照 references/workflow.md 中的实例做取舍，再执行下方技术步骤。

## 技术步骤

5. **Only when building directly into a supplied template:**
   `python scripts/deckbuilder.py inspect <that.pptx>` maps every slide so you can
   pick the cover, the 汇报内容 TOC, a clean skeleton content slide, and the
   closing 谢谢 slide. Skip this for the bundled template — its roles are fixed
   in `BUNDLED_INDICES`.

6. **Render the math.** Collect every display equation and every inline symbol
   into one `formulas.json` and render it Times-style at the body text size:
   `python scripts/render_math_assets.py formulas.json --output-dir math --font-size 14`
   (`references/formulas.md`). Every symbol — in equations and inside explanatory
   prose alike — is a LaTeX image; nothing mathematical is typed into a text box.
   `render_math_assets.py` records exact pixel-level TeX baseline depths
   (`baseline_depth_px`, `baseline_depth_in`) in `manifest.json` for every `inline`
   entry. For symbols inside bullets, wrap LaTeX in `« »` in the (raw-string)
   bullet and let `Builder.text()` float it — add `mathmark.collect_file("build.py")`
   to the formula list before rendering so the fragments get rendered
   (`scripts/mathmark.py`, `references/formulas.md`). Ids must be unique **ignoring
   case** (case-insensitive filesystems). `example_build.py` splits inline prose
   into separate `word_wrap=False` text boxes measured with Microsoft YaHei plus
   CJK–Western boundary auto-spacing (`0.244 em`), and aligns each PNG's TeX
   baseline to PowerPoint's Microsoft YaHei baseline (`0.922 em`).

7. **Build into a copy.** Write a build script following `scripts/example_build.py`
   and its `Builder` class. Duplicate the cover, the TOC, one skeleton per content
   slide, and the closing. In the TOC, keep only 「汇报内容：」 at 20 pt bold; all
   numbered lines after it are 14 pt regular body text. Choose the layout from the evidence (`references/local-style.md`): editable
   PowerPoint text for the heading, sub-headings, and symbol-free prose; centred
   LaTeX images for display formulas; editable Chinese text with inline LaTeX
   symbol images for symbol explanations (式中 lines); **native editable tables**
   (`Builder.table` / `add_table`) for retained tables, with LaTeX images floated
   into cells only where the cell holds a formula; cropped figures clamped inside
   the slide. In every content text box, the 20 pt heading, 14 pt bold
   sub-headings, and 14 pt body paragraphs must start on the same visual left
   edge. Match the reference banner via `deckbuilder.style_banner()` (`left=3.080, top=0.000,
   width=6.920, height=0.768`, default `profile="handwritten"` uses 32 pt white left-aligned text, use `profile="centered"` only when requested, clearing inherited `<a:lstStyle>` and binding
   Microsoft YaHei). Then `keep_only_new()` to drop the template's own slides and
   `save()`.

8. **Make the saved package PowerPoint-safe.** `TemplateDeck.save()` calls
   `scripts/fix_shape_ids.py` automatically. This is not optional: LibreOffice
   and WPS tolerate OOXML that Microsoft PowerPoint repairs. The cleaner strips
   stale `custDataLst` / `ppt/tags` metadata, deduplicates shape IDs and
   `a16:creationId`, removes stale slide relationships, renumbers slide parts
   into logical `slide1.xml...slideN.xml` order, updates `docProps/app.xml`, and
   clamps negative width/height extents such as `<a:ext cx="-47096" cy="-23570">`
   to zero. To repair a deck produced outside `TemplateDeck.save()`, run:
   `python scripts/fix_shape_ids.py input.pptx output-powerpoint-clean.pptx`.

9. **复核**。执行 references/qa-checklist.md。参考稿与新稿分别使用
   `python scripts/qa_render.py FILE --output-dir 独立目录`，逐页查看并比较连续页面。
   有独立参考 PPTX 时运行 `python scripts/compare_style.py REF.pptx NEW.pptx`，人工复核差异。
   使用内置库时直接打开命中的页面图，无需原始 PPTX。检查大纲要求是否真的体现在对应图文位置，尤其是图中标记。修订后重新渲染。
   用 Microsoft PowerPoint 验证打开、页数与备注，无法验证时如实说明。

## 新图与表格

制图前读 references/figures.md。所有新绘图按论文风格制作。用 scripts/plot_style.py 的 apply_thesis_style() 初始化画布，按 PALETTE 配色，中文宋体、英文和数字 Times New Roman，使用 save_plot 导出。原生图表和示意图同样执行。单图按原比例居中，默认宽 6.2 英寸，禁止按正文全宽反推图形比例。交付前运行 python scripts/check_layout.py 报告.pptx 并复查提示。

默认不新增表格。大纲中的数据列表只提供数据。先考虑图中直接标值、公式下分两行列出特例或用短句交代实验条件。少列短表按内容居中，三列数值表参考 3.7–5.0 英寸。优先调用 Builder.table(data) 自动计算列宽。

保留明确要求展示的表和完整转换任务中的原表。需要跨条件查精确数值时可另制表。曲线已经表达变化趋势时，优先标出关键点。只有需要同时查数值和读趋势时才并用图表。版式细节服从项目和指定参考稿。

**Always a native, editable PowerPoint table — never an image of a table or a
cluster of drawn lines.** A table that comes out as a picture (or as positioned
text boxes plus line shapes) cannot be edited and is the failure mode to avoid.
`deckbuilder.add_table` (or `Builder.table` in `example_build.py`) builds a real
table; use it for every retained table.

Fallback style in `add_table` (apply project-specific header fills when required):

- Thin grid borders, no cell fills, Microsoft YaHei, 12 pt, centred, middle
  vertical anchor, bold header row. Keep the table inside the content band.
- Build all ordinary cell content — Chinese, English, numerals — as native cell
  text. Never rasterize a text table into a picture.
- Split wide tables by column group and repeat the identifying column.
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

- `assets/examples/index.html` — offline gallery. Use `scripts/find_examples.py` to read the same 159 pages by purpose or page range. See `references/examples.md`.
- `scripts/check_bundle.py` — verify the bundle, rebuild the demo in an isolated directory, and check the editable charts, table and notes.
- `scripts/compare_style.py` — compare two PPTX files when a separate reference deck is available.

- `assets/template.pptx` — the bundled clean institutional template (4 slides,
  full master/layout/theme/backgrounds, no private content). The default build
  source; `deckbuilder.bundled_template()` resolves it.
- `scripts/deckbuilder.py` — `bundled_template()` / `BUNDLED_INDICES`; the
  `TemplateDeck` class (duplicate / delete / reorder slides); `fill_textframe`,
  `clear_lst_style`, `bind_yahei`, `style_banner`; `clone_shape`;
  `text_bottom_estimate`; native-table helpers `add_table` / `place_in_cell` /
  `cell_rect`; and the `inspect` CLI.
- `scripts/fix_shape_ids.py` — final PowerPoint compatibility cleaner. It runs
  automatically from `TemplateDeck.save()` and can also repair existing decks.
- `scripts/render_math_assets.py` — LaTeX formulas → transparent Times-style PNGs
  plus `baseline_depth_px` / `baseline_depth_in` in `manifest.json` for inline math.
- `scripts/qa_render.py` — render a deck to PDF + contact sheet for QA.
- `scripts/example_build.py` — the worked build script (Builder class) to adapt,
  with `style_banner`, separate-box inline math, CJK–Western auto-spacing width
  estimation, and PowerPoint baseline locks.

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
