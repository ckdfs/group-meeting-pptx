---
name: group-meeting-pptx
description: Create or improve formula-heavy research group meeting PowerPoint decks in the user's established lab-update style. Use when asked for 组会汇报, 课题组汇报, 科研进展 PPT, lab/group meeting slides, weekly research updates, progress-report decks, or technical research presentations with dense formulas, derivations, experiments, circuits, tables, instrument results, or appendix backup slides. Match user-authored reference slides, preserve figure instructions, and verify the resulting PPTX.
---

# Group Meeting PPTX

## 先把研究过程讲明白

先判断这次组会希望导师讨论一个新想法、判断一项解释，还是了解已经完成的工作。从讨论中提取具体例子、研究动机和关键追问，改写为适合组会的完整陈述。保留从已知现象到提出问题、选择方法的推理过程。即使结论和数字都保留了，听众读完仍不知道为什么会想到下一步，也要重写。

先按[从讨论到正文](references/workflow.md#从讨论到正文)写出能连起来讲的段落，再分配页数。试讲时不可缺少的解释必须出现在正文或图中，不能只放在制作记录和备注里。精简时先删重复和套话，保留让人理解因果关系的完整句子。排版后对照原讨论[脱离备注试读](references/qa-checklist.md#脱离备注试读)。

**每个问题都要讲清为什么值得听、调查后解决了什么。** 周会、大组会、旧稿审核和新课题讨论均按独立问题验收。起始页从上次结果、实际操作或应用要求讲起，说明还有哪件事无法判断，以及它影响什么选择。结束前用本组证据直接回答起初的问题。研究设想也要交代已有推导或调查能决定什么，尚缺哪项实验、不同结果会怎样改变下一步。逐组执行[首尾试读](references/qa-checklist.md#逐个问题试读)，不要把解释留给备注、口头发挥或全稿末尾。按内容自然分段，不强制加问句、固定栏目或总结页。

**保留研究经过，核实操作归属。** 默认采用客观、自然的科研表述。手动操作、代理协助、脚本执行、仪器反馈和研究判断要分清。未确认执行者时直接描述操作和观察，避免将每一步写成汇报人的亲身经历。参照[操作归属与叙述语气](references/workflow.md#操作归属与叙述语气)。

## 组会固定首尾页（强制）

本组周会和大组会均使用手工范例的固定首尾页。新建、重制及更新整稿时都执行。用户明确指定其他样式或仅修改局部且冻结其余页面时，按当次要求处理。

- 封面只用一行黑色加粗微软雅黑 60 磅“组会汇报”。研究题目放入目录或内容页。右下先写“汇报时间：”，下一行写“汇报人：”，字号均为 18 磅。日期沿用用户指定值或原稿日期，格式为 YYYY.MM.DD。两行分成两列，汇报时间与汇报人标签左对齐，日期与姓名也左对齐。用固定列坐标，不用空格补齐。
- 最后一页保留范例的校徽和空白红条。正文只有黑色常规微软雅黑 60 磅“谢谢！”和右下角 18 磅“汇报人：”及同一姓名。不加日期、副标题或致谢长句。
- 复制模板封面、致谢页后，在正文排版结束时分别调用 scripts/meeting_ends.py 的 meeting_end(cover, presenter, date) 和 meeting_end(end, presenter, date, closing=True)。该函数会替换指定页的全部形状，只用于这两页。模板中的姓名与日期为待填写字段，禁止直接交付。
- 交付前运行 python scripts/check_layout.py 报告.pptx。首尾页格式不符时必须修正并重检。渲染后检查标题、日期、姓名均未折行或越界，两个标签的首字上下对齐，日期与姓名的首字符上下对齐。

## 开始制作前

所有资源路径以本文件所在目录为准。无需寻找作者工作区、安装其他技能或下载历史稿。产物写入本次任务的输出目录，勿覆盖内置文件。

1. 先读当前任务、大纲、项目已有的协作规则及 references/workflow.md。用户指定的材料优先。没有指定稿时以内置四份去名手工稿为参照。不要用未经认可的生成稿代替手工范例。
2. 读取 references/examples.md。对每个主要讲述任务用 `python scripts/find_examples.py 关键词` 找到手工范例，查看对应的连续页图，记录取舍。只借鉴表达和布局，不引入旧实验事实。范例检索不能代替阅读用户指定稿。

   分开处理母版与写法。默认用 assets/template.pptx 的副本承载校徽、红条和背景，索引见 BUNDLED_INDICES。逐页看参考稿渲染图，读连续几页正文，记录哪些内容沿用、哪些内容向前推进。区分大组会和周会的封面、目录、编号、强调色要求。指定旧稿也可用作风格参照，无需把私人内容装进模板。
3. 查找原图前，先执行 [研究问题梳理与试讲](references/research-process.md)。按问题核对上次结果、研究动机、关键判断及其证据，再分配页面。不要照搬材料目录或实验编号。同一研究问题跨页时，默认沿用相同的短标题和已有编号。

   查找原图，逐页记录大纲要求、原图出处、要读的具体位置和新增事实。保留用户指定的图上标注、并排比较、测量条件和页序。完整转换文档时按原顺序覆盖段落、公式、图表，不另做重复的全文附录。
4. 先做同一问题的连续两三页，渲染后与参考稿相似页面比较，再扩展全稿。无需等待用户确认。已有明确版式要求时遵照执行，通用学术演示建议不得覆盖本项目规则。

## 选材料和绘图前的判断

- 写清听众要据此决定什么，以及判断依据来自哪条实际要求。材料里测过的项目不自动成为评价指标。逐项尝试删去，删后不影响问题、判断和解释的材料不放入正文。
- 先从论文、实验程序和记录核对方法定义、实际输入、测量位置、计算步骤。按 [对照与读数](references/research-process.md#对照与读数) 复算一组结果。定义冲突时先纠正对照条件，再画图。
- 讲长期变化先展示全程并标出选段。频谱先标载波和信号位置，再放大局部。按 [图形审查](references/figures.md#全程与局部) 核查两者的坐标关系。先在原图上增补必要标记，缺失的视图单独绘制。
- 渲染后执行 [脱离备注试读](references/qa-checklist.md#脱离备注试读)。图和表须让听众明确看哪里、比较什么、读数如何得出、据此做何选择。

- 逐个应用先解释用途，再结合原文链路图讲输入、处理、检测及参数选择。区分原理图、实际装置和计算示例。讲控制精度或理论下界时，从系统要求反推测量指标，给出一次实际更新的算例。按[应用图源与控制指标](references/research-process.md#应用图源与控制指标)核对。
- 用户反馈公式出现空框时，同时检查原生公式和兼容预览。按[下标和函数](references/formulas.md#下标和函数)修正公式源，重建后重新运行原生公式检查。

## 交付与复现

定稿保留 PPTX、PDF 和必要的制作源文件。保留图表数据来源、公式源与页码说明。构建和验收脚本不得依赖旧版演示文稿或机器上的私人绝对路径。清理旧稿前先从源文件在独立目录重建，核对页数、备注、图表、文字与公式。保留手工修改的定稿。用户要求清理时，只清理本次任务的旧稿和中间产物。发布技能包时仅打包技能仓库中的公开资源。

迭代时在本次汇报目录的临时子目录构建，避免每轮复制整套资料。保留用户要求的另存版本。清理时核对顶层文件、链接实际指向和最后一次修改内容，勿凭文件名或时间戳判断。对比旧版独有资料，补齐定稿的依赖并记录绘图工具版本。独立重建通过后，将确认过的定稿和配套 PDF 放在汇报目录顶层，保留一套制作源文件和原大纲。旧稿移入废纸篓，复查顶层文件能独立打开。

## 正文行距与段距

本组 20 磅页标题默认段后 9 磅。正文和标题沿用手工稿的颜色，默认黑色。图中区分物理量的颜色不得套用到正文。封面和致谢逐项核对汇报人、汇报时间、中文冒号及日期格式，日期沿用用户指定值。指定稿另有格式时按指定稿执行。

正文、编号、14 磅小标题、强调句和含行内公式的段落默认显式使用 1.5 倍行距、段前 0 磅、段后 6 磅。单行正文也要设置，方便日后增删。自写脚本调用 deckbuilder.set_body_spacing(para)。禁止从相邻文本框坐标差反推段距，禁止用段距撑满页面。不要用逐行文本框或固定磅值模拟倍数。

渲染发现冲突时，先清理多余段距、调整图文位置和文本框高度。空间仍不足，仅将受影响段落的段后间距先降到 3 磅，再降到 0 磅。仍有冲突才将该处行距降至 1.4 倍，必要时 1.3 倍，再不足就分页。记录例外页码和原因。横幅、独立大标题、图注、图内标注、表格及独立公式按各自版式处理。交付时对照 scripts/check_layout.py 的提示复核。

## 标题与问句频率

先按研究问题分组，每组拟一个简短、具体的标题。优先用听众熟悉的研究对象或现象名称，如“相位校验偏差”。同一问题的实验、计算、对照和复测连续使用这个标题。只有讨论对象或研究问题改变时才换标题。操作、条件、读数和结论写在正文或图中。不要另加逐页变化的副标题，也不要为缩短标题省略必要术语。

仅在首次引入独立问题且确有讨论需要时设问。跨页问题宜在起始页正文提出一次，各页保留相同的简短主题。避免把问句改成冗长的“关于如何……”或移到正文逐页追问。

问句主标题最多占内容页的 10%，向下取整，不设最低数量。封面、目录和致谢不计。小标题默认用陈述式。同页主标题与小标题不得同时设问，同页至多一个问句标题，相邻两页不得连续使用问句标题（含小标题）。用户明确指定的原题按要求保留，注明例外。

运行 scripts/check_layout.py 查看统计和违规页码。再按目录顺序连读所有标题，人工检查无问号的疑问句、同一问题逐页改题、标题过长和正文连续追问。保留必要的因果解释。

## 正文取舍

- 正文直接写操作、观察和判断。不要把“承接上一页”“待验证推断”等编辑提示印在页面上。图上已就近标出的读数无需在多处反复抄写。
- 按研究过程写。接续上一页的观察，交代为何做下一项测量、改动或计算。无来源的动机、因果、第一人称经历不得添加。计划和已做实验要区分。
- 同一问题默认沿用原题。只有同页确有不同内容需要区分时才增设小标题。项目要求编号时保留编号，避免把同一意思在标题、小标题、图题和末句反复写出。
- 优先给原图留足空间。图上需要读的位置就近解释。新增表格须说明听众需要查哪一项数值，新增结论须有图表未直接交代的判断或后续动作。禁止为了填满页面增加定义、表格或总结句。
- 对照 references/workflow.md 中的实例做取舍，再执行下方技术步骤。

## 技术步骤

5. **Only when building directly into a supplied template:**
   `python scripts/deckbuilder.py inspect <that.pptx>` maps every slide so you can
   pick the cover, the 汇报内容 TOC, a clean skeleton content slide, and the
   closing 谢谢 slide. Skip this for the bundled template — its roles are fixed
   in `BUNDLED_INDICES`.

6. **优先保证可编辑性。** 先读 references/formulas.md。一个连续正文区使用一个可自动换行的文本框，标题、小标题、编号和正文分别用段落，段距控制位置。整段一次传入 Builder.text，禁止按视觉行调用 add_textbox、按公式切框、用空格占位或用组合伪装成整段。图表两侧、独立推导式上下和图内标注可按区域分框。
   普通单位直接用文本。行内数学表达式用 «…» 标记，和正文放在同一个段落。独立推导式和表格中的公式同样优先写入原生 Office Math。保留已有可编辑公式。使用 TemplateDeck.save 完成转换。运行 python scripts/native_math.py 报告.pptx，与源公式逐项核对数量和位置。若降级为图片，列明页码、公式与原因。交付前运行 scripts/check_layout.py，抽查增删文字后自动换行、标点跟随及下方留白。自写脚本也必须通过。

7. **Build into a copy.** Write a build script following `scripts/example_build.py`
   and its `Builder` class. Duplicate the cover, the TOC, one skeleton per content
   slide, and the closing. In the TOC, keep only 「汇报内容：」 at 20 pt bold; all
   numbered lines after it are 14 pt regular body text. Choose the layout from the evidence (`references/local-style.md`): editable
   PowerPoint text for the heading, sub-headings, and prose including inline symbols; centred Office Math for display formulas; **native editable tables**
   (`Builder.table` / `add_table`) for retained tables, with native math inside cell paragraphs; cropped figures clamped inside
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
- Use Builder.table(data, formula_cells={(row, col): formula_id}) with an empty source string for each formula cell. The exporter writes math directly into that cell. Move tall derivations outside the table.

## References

- `references/workflow.md` — deck sequence and what each slide must say.
- `references/local-style.md` — verified geometry, fonts, colors, slide types.
- `references/formulas.md` — native formulas, preview and editing checks.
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
- `scripts/native_math.py` — Office Math export and inspection.
- `scripts/render_math_assets.py` — LaTeX formulas → transparent Times-style PNGs
  plus `baseline_depth_px` / `baseline_depth_in` in `manifest.json` for inline math.
- `scripts/qa_render.py` — render a deck to PDF + contact sheet for QA.
- `scripts/example_build.py` — the worked build script (Builder class) to adapt,
  with `style_banner`, native paragraphs and inline typography.

## Defaults

- Match the template's page size (the reference is 4:3, 10 x 7.5 in). Do not
  switch to 16:9 — it breaks the master and the visual match.
- Content slides are white, dense, and technical. A group-meeting deck states
  what changed, what was measured, what is still uncertain, and what is next —
  not polished marketing.
- Dense derivations and lookup tables not needed for narration go in backup
  slides before the closing slide.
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
