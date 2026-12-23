# Local Style

新图采用[论文绘图规范](figures.md)，运行 `scripts/plot_style.py` 可生成样图。单图保持原比例居中。先判断是否需要查表，确需表格才按内容计算列宽。交付前运行 `python scripts/check_layout.py 报告.pptx`，逐页核查过宽图表和图片变形。

These are the verified facts of the user's group-meeting deck, measured from the
real file. Use them to fill content at the right density and to place figures and
formulas. You do **not** set the chrome (logo, red bar, ticks, theme, fonts) —
that comes for free from duplicating a template slide. This document is about
what goes *inside*.

## Canvas

- 4:3, 10.0 x 7.5 in. Never change this — the master is built for it.

## Slide geometry (inherited from the skeleton — do not redraw)

A duplicated content slide already carries two text boxes at these positions:

- **Section banner**: use the native red area (3.080, 0, 6.920, 0.768 in).
  Default hand-built style: `p.banner(title, profile="handwritten")` uses
  left aligned 32 pt white bold with 0.265 in inset. Keep text short and inspect
  the rendered glyphs. Do not copy negative y coordinates. Legacy compatibility
  profile `centered` uses 24 pt centered. Select by actual reference, not date
  alone. Both clear inherited list spacing and vertically center the text.
- **Main content box**: x 0.433, y 1.073, w 9.292. Height varies by slide. Holds
  the slide heading plus body text.

The cover and TOC slides carry their own boxes; duplicate and refill them too.

## Typography

Microsoft YaHei (微软雅黑) for all Chinese text — this is already bound in the
template runs, so `fill_textframe` keeps it automatically. Sizes that matter:

- **Cover title**: 60 pt.
- **Slide heading** (first paragraph of the content box): 20 pt, bold.
- **Sub-heading** (a labelled step inside the slide, e.g. 实验仪器 / 实验步骤):
  14 pt, bold.
- **Body**: 14 pt, regular (not bold). This is the dominant size — the deck is
  uniformly dense 14 pt technical text, not a sparse slideshow.
- **Section banner**: 32 pt left or 24 pt centered, white, bold (`deckbuilder.style_banner()` strips
  inherited `<a:lstStyle>` overrides and binds `Microsoft YaHei` explicitly).

Headings and sub-headings are bold; body text is not. Pass `"bold": True` on
the 20 pt heading and every 14 pt sub-heading, and `"bold": False` on every body
paragraph — set it explicitly so `fill_textframe` does not inherit the wrong
weight from whichever template paragraph it clones.

The 20 pt heading, every 14 pt bold sub-heading, and every 14 pt body paragraph
must share the same optical left edge in the main content box. Do not let the
14 pt styles carry inherited paragraph indents or left text-frame insets; set
the text-frame left margin and paragraph `marL` / `indent` to zero for content
text boxes. A visually correct page has the first Chinese character of each
content paragraph starting at the same x-position.

Pass `size` and `bold` per paragraph to `fill_textframe` so it clones the
matching template paragraph and keeps that style's real line and paragraph
spacing. Body paragraphs run tight (about 150% line spacing, small gaps) — this
is why the reference reads dense; do not loosen it.

## Colors

- Institutional red: `C71F2C` (the title bar). Use this red, sparingly, for a key
  result, a warning, or the final decision equation — `color="C71F2C"` on that
  paragraph. The body stays the template's near-black; `fill_textframe` keeps it.
- Backgrounds stay white. No gradients, no tinted cards.

## Slide types and how to fill them

- **Cover**: report title (组会汇报 or the topic), date, presenter. Duplicate the
  template cover; edit the date/presenter box.
- **Table of contents (汇报内容)**: a short numbered list of the workstreams this
  report covers. Keep only the first line 「汇报内容：」 at 20 pt bold; every
  numbered item after it is 14 pt body text, regular weight, aligned to the same
  left edge. One line each.
- **Content slide**: banner = section title; content box = a 20 pt bold heading,
  then optional 14 pt bold sub-headings and 14 pt body. One main technical point per
  slide. Add figures, tables, and formula images as separate shapes.
  The banner names the *workstream* and stays constant across every slide of that
  section; the content box's first line is *this slide's* own topic — a different,
  more specific phrase. Do not repeat the banner text as the heading. In the
  reference, the banner 「MZM间歇采样切换偏压控制」 sits above headings
  「原理推导」, 「实验准备」, 「实验结果」 on consecutive slides.
- **Closing**: 谢谢！ plus presenter. Duplicate the template closing as-is.
- **Backup slides**: dense derivations, device selection, circuit/noise analysis,
  full tables — placed after the closing slide.

## Evidence and spacing

Use the figure's aspect ratio and its smallest relevant label to allocate space.
A board photo with local labels, a long derivation and an instrument plot need
different layouts. The y-cursor in Builder is one option for sequential content.
Use native shapes beside the evidence for annotations. Leave room around plots
and short calculations. Never fill unused space by adding prose or extra data.
Project conventions for covers, numbering, table fills and highlights override
the defaults above.

## Placing figures, tables, and formulas

- Keep them inside the content band: x roughly 0.4–9.6, y from about 1.8 down to
  7.2. Leave the banner area (y < 1.0) clear.
- Figures and formula images are separate shapes. A figure is opaque and a
  formula overlaps whatever is behind it — place both clear of the content box's
  text, never on top of it.
- **A text box's `.height` does not clip its text.** The text flows to its
  natural length whatever height the box is set to, so you cannot compute where
  text ends from the box geometry. `deckbuilder.text_bottom_estimate(shape)`
  returns an approximate y where the text ends — place figures and formulas at
  roughly that value plus 0.25 in. Then render with `qa_render.py`, look at the
  page, and nudge if a visual still touches the text. Overlap is the most common
  defect; always confirm by rendering.
- When a slide carries a large figure, keep the text to a heading plus 2–4 short
  lines so the figure has room. The reference does exactly this: a heading line,
  then a figure filling most of the slide.
- Size figures by height to preserve aspect ratio
  (`add_picture(path, left, top, height=Inches(h))`). A full-slide figure runs
  about 4.5–6.2 in tall; a side-by-side pair about 3 in.
- Formula images: see `formulas.md` for inline/standalone/derivation heights;
  place them as their own picture shapes, below or beside the text.
- If text must come *after* a figure or formula, give it its own text box below
  that shape — the single content box cannot flow around a shape.
- A dense slide can carry many shapes — the reference routinely has a dozen-plus
  small formula images plus plots. Check legibility at presentation size.

## What not to do

- Do not move or resize the banner or content box to "redesign" the slide — their
  positions are part of the established style.
- Do not redraw the logo, red bar, or tick motif, or paste a background image
  onto a slide. Those live on the master and appear automatically.
- Do not add decorative icons, gradients, hero imagery, or marketing cards. This
  is an internal technical review.
