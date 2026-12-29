# QA Checklist

新图采用[论文绘图规范](figures.md)，运行 `scripts/plot_style.py` 可生成样图。单图保持原比例居中。先判断是否需要查表，确需表格才按内容计算列宽。交付前运行 `python scripts/check_layout.py 报告.pptx`，逐页核查过宽图表和图片变形。

Run this after building the deck.

## 逐个问题试读

- [ ] 列出每个问题或课题的实际起止页。遮住备注，先读起始页，能否说出问题来自哪次实验、哪项需求或哪条观察，若不调查会影响哪项判断？“上次提出”本身不能回答这个问题。
- [ ] 只读最后一页或末段，能否直接回答最初的问题，并指出支持选择的读数或推导？故障要有复测，参数要有取舍，调研要有适用条件。进行中的课题要区分已经得到的判断与拟验证的假设。
- [ ] 逐图核对首处引用。总览图能否看出材料来源、坐标含义及读图结论？分项案例能否解释为什么需要该值或范围？有无将示意、计算或计划写成实测？
- [ ] 再连读中间各页。若从一个结果跳到新的实验或算法，补上促成这一步的具体观察。若某项结论只能在口头补充、备注或审核报告里找到，修订时写回相应正文并复查渲染。

- [ ] 对照原始讨论和实验记录逐处检查“我”“我们”、操作主体和推断用语。能否区分研究者的判断、代理协助、程序指令和仪器实测？改写后是否仍能按顺序复述故障与处置？
- [ ] 对每个应用，能否看图说清输入、预期输出、实际搭建方式、测量位置和选参依据？原理与实测、文献条件与自行换算有无混用？
- [ ] 对照最终 PPTX 和渲染页检查改写结果。若原讨论中的关键算例或现场经过仅留在备注或聊天中，恢复正文，必要时增加页数。重排后按实际内容核对目录与跨页引用。

## 标题连读检查

- [ ] 按页码连读主标题和小标题，主标题设问占内容页不超过 10%，相邻页不连续设问，同页至多一处问句标题。检查 scripts/check_layout.py 统计，人工补查无问号的设问、图形内标题及非标准字号。
- [ ] 同一问题只在第一次引入时允许设问。同一问题跨页时是否保留同一短标题和编号？逐页不同的操作、观察、结论或待做实验写在正文或图中。删去标题中过长的限定语，检查小标题有没有重复主标题。正文没有把同一问题换个说法反复发问。

## 研究内容验收

按照[研究过程](research-process.md)独立试讲，不依赖备注补充研究动机。逐项检查适用内容。

- [ ] 首次提出问题时交代原设置、需求或异常与预期的差别。
- [ ] 前一项实验的结果能够解释下一项实验的目的。每张图都有要读的位置和支持的判断。
- [ ] 故障经过、失败尝试、定位证据、修复及复测可以复述。程序片段与真实版本一致。
- [ ] 异常数据能追溯到原始记录、检查方法和复查结果。区分随机波动和固定偏差。
- [ ] 参数选择有收益和代价的比较，注明同时改变的条件及实验范围。
- [ ] 理论来自尚未解决的问题，明确假设、计算步骤、数值来源及适用条件。
- [ ] 区分实测、估算、原因推测与研究计划。未把实验时序当作因果证据。
- [ ] 删除无关页面和重复解释。记录试讲时补充的依据和调整的页序，再复查改动页。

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
  14 pt body with 1.5 line spacing, 0 pt before and 6 pt after. Reduce space after to 3 then 0 pt locally before tightening line spacing. Verify any local 1.4 or 1.3 exceptions against the rendered page and document them.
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

- 连续文字区在一个框里，按逻辑分段，启用自动换行。检查相邻同宽单行框、独立的标点框、夹在两个文字框之间的符号图。
- 抽查含两个以上变量的句子。在副本中增删前半句，确认后半句、标点和下标能一起换行。独立图表不会自动避让，检查下方空间。
- 逐一对照 TeX 源核查希腊字母、上下标、粗斜体、重音和单位。独立公式保持清晰，交代可编辑范围。

## Tables

- Every data table is a native PowerPoint table (clickable, editable cells) —
  not a picture of a table and not text boxes plus drawn lines. Open the .pptx
  and click a cell to confirm, or check that `has_table` shapes exist.
- Cell text (Chinese / English / numerals) is native cell text, not an image.
- Check native equations inside table cell paragraphs. Use native_math.resolved_deck to inspect both compatibility branches.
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
- 备查页置于末页致谢之前。独立运行 check_layout.py 检查首尾页，确认封面日期和姓名起点一致。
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

## 脱离备注试读

把同一问题的连续几页正文连起来读一遍，暂时不看备注，也不靠临场补充。对照原讨论和试讲稿，找出被删掉的关键例子或推理。若需要口头补一句“之所以想到这个方法，是因为……”，把这句话的实质内容补到第一次用到它的地方，再试读。

- 新课题第一次出现算法或公式之前，听众能否用自己的话说清原来的做法、希望改变什么、为什么值得尝试？最后能否说出希望导师一起判断的问题？
- 如果只剩标题、术语和操作清单，在最先读不通的地方恢复具体动作与原因。跨页跳跃时补上引出下一步的观察或疑问。缺少事实依据时明确写成待验证的问题，避免补造因果关系。

- 只读连续页面，能否回答为什么做这一步，什么观察引出了下一步？是否加入用户从未提出的应用条件？
- 从正文和图中任选一个结果，能否复述测量过程并算出该值？每个统计量的对象、范围、参考值是否明确？
- 按论文定义检查每组信号有无和测量位置。遮住解说文字，能否指出激励对应的谱线、放大区域在全图中的位置、选段时间与量纲？
- 结论是否回答原问题，有没有混用参数组合与单因素作用、仿真设定与实测指标？删除重复限定和无关图表。
- 逐页检查字号、强调色、标题实际段后间距、日期和中文标点。将删改同步到目录、交叉引用、图例和备注。检查修订页及其前后页，再复查全稿。
