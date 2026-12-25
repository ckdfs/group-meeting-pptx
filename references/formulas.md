# 正文与公式的编辑边界

按阅读顺序划分连续文字区。单栏讲解通常一个正文框就够。图表隔开的上下区域、不同栏和图上标注各自独立。用段前段后距、段落级缩进和行距控制布局。不要把自然换行写进字符串，也不要为每行指定 y 坐标。

## 行内符号

使用原生 PowerPoint 字符格式。把标题、说明和正文一起传给 Builder.text。例子中的 V 和下标 d 与相邻中文属于同一个段落，可以连续选中和修改。

```python
page.text([H("偏压测量"), S("1. 测量条件"),
           B(r"设偏置相位为«\phi»，导频峰值为«V_d»，半波电压为«V_\pi»。")])
```

标记内写不含美元符的 LaTeX，使用 Python 原始字符串。普通文本、单位无须标记。句中表达式保留在同一 a:p 内，以 a14:m 包含 m:oMath。Builder.text 估算行内公式的额外高度。分式、根式过高时移到独立行。不要把多个自然段合并成一个长字符串。

## 独立公式与表格

保留已有 MathType 和 Office 公式。新写的独立推导优先使用原生 Office Math，使用 Cambria Math 字体。准备 formulas.json，例如

```json
[{"id":"gain","mode":"display","latex":"G=\\frac{V_2}{V_1}"}]
```

用 scripts/render_math_assets.py 生成兼容预览和 manifest.json，参考内置示例。Builder 的 math_dir 指向输出目录。调用 page.formula("gain")，最后调用 TemplateDeck.save。独立式通过 m:oMathPara 写到可编辑形状，PNG 只供兼容分支使用。表格将公式编号传入 Builder.table 的 formula_cells，公式写到单元格段落。检查列宽和行高，尤其是多层上下标。

## 自定义排版

在正文段落已有一个样式 run 时调用 editable.rich_paragraph(p, markup)。可用 native_math.display(preview_picture, tex, size=14) 注册独立式，native_math.cell_math(table_shape, row, col, tex, size=11) 写入公式单元格。保存必须用 TemplateDeck.save，避免直接调用 prs.save 跳过编译。未支持的独立式会警告并保留图片。行内和单元格不支持的语法会报错，等价改写或分离为独立式。复杂行内式若无法提供可读兼容文本，应独立成行。保留 TeX 源并说明实际降级项。

## 下标和函数

表示最小值或最大值的文字下标写成 `V_{d,\mathrm{min}}`、`m_{\mathrm{min}}`、`V_{\mathrm{max}}`。求最小值时才使用带操作对象的 `\min(x,y)`。裸写 `\min` 可能生成没有参数的 Office Math 函数，PowerPoint 会显示空框。运行 `scripts/native_math.py` 定位空参数所在页，核对语义后修改源式，保留真正的求极值运算。

## 验收

1. 运行 python scripts/native_math.py 报告.pptx，按 inline、display、cell 核对。兼容分支与原生分支只显示其中一个，不重复计数。
2. python-pptx 默认跳过 mc:AlternateContent。检查时使用 native_math.resolved_deck(path, native=True) 查看原生分支，传 False 查看兼容分支。不要用这个只读视图覆盖正式文件。
3. 渲染全部页面检查上下标、矩阵、标点及间距。LibreOffice 可能显示兼容内容，不能用 PDF 证明原生可编辑性。
4. 在 PowerPoint 副本内改动公式前的文字、分式分母和一个表格下标。保存重开，确认无修复提示、公式仍可编辑。当前环境无法操作时，明确说明未验证的部分。
