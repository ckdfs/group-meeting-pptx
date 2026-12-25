"""Review slide geometry. Warnings require visual inspection."""
import sys
from native_math import resolved_deck as Presentation
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE_TYPE as Kind

def question_review(deck):
    """Count template headings once per visible paragraph, excluding cover, TOC and closing."""
    count, main, sub, issues = 0, [], [], []
    previous = None
    for page, slide in enumerate(deck.slides, 1):
        if page in (1, len(deck.slides)):
            continue
        headings = []
        for shape in slide.shapes:
            if not shape.has_text_frame or shape.top < .1 * deck.slide_height:
                continue
            for p in shape.text_frame.paragraphs:
                if not p.runs or not p.text.strip():
                    continue
                font = p.runs[0].font
                size = font.size.pt if font.size else None
                if size == 20 or (size == 14 and font.bold):
                    headings.append((size, p.text.strip()))
        if any(size == 20 and text.rstrip("：:") in ("汇报内容", "目录", "汇报提纲")
               for size, text in headings):
            continue
        count += 1
        questions = [(size, text) for size, text in headings if "？" in text or "?" in text]
        if not questions:
            continue
        for size, text in questions:
            (main if size == 20 else sub).append(page)
        if len(questions) > 1 or sum(t.count("？") + t.count("?") for _, t in questions) > 1:
            issues.append((page, "同页标题多次设问，请改用陈述式标题。"))
        if previous == page - 1:
            issues.append((page, f"第 {previous}、{page} 页标题连续设问。"))
        previous = page
    if len(main) > count // 10:
        issues.append(("全稿", f"问句主标题超过 10%，最多 {count // 10} 个。"))
    summary = f"内容页 {count}，问句主标题 {len(main)} 个 {main}，问句小标题 {len(sub)} 个 {sub}"
    return summary, issues


def review(deck):
    yield from question_review(deck)[1]
    for page, slide in enumerate(deck.slides, 1):
        seen=[]
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text.strip() and shape.top>.13*deck.slide_height:
                text=shape.text.strip()
                for p in shape.text_frame.paragraphs:
                    if not p.text.strip() or not p.runs or not p.runs[0].font.size:
                        continue
                    if p.runs[0].font.size.pt == 20 and p.alignment != PP_ALIGN.CENTER and p.space_after != 9*12700:
                        yield page, f"核对 20 磅标题段后间距，默认 9 磅。{p.text[:16]}"
                    if p.runs[0].font.size.pt != 14 or p.alignment == PP_ALIGN.CENTER:
                        continue
                    before, after = p.space_before, p.space_after
                    if before != 0 or after != 6*12700:
                        def points(v):
                            return "继承或百分比" if v is None else f"{v.pt:g} 磅"
                        yield page, f"正文段前 {points(before)}、段后 {points(after)}，核对默认 0/6 磅或局部例外。{p.text[:16]}"
                    value = p.line_spacing
                    if value != 1.5:
                        label = f"{value:g} 倍" if isinstance(value, float) else "固定值或继承"
                        yield page, f"正文行距为{label}，复核是否确需偏离 1.5 倍。{p.text[:16]}"
                if all(c in "，。；、,.;：！？" for c in text):
                    yield page, "标点独占文本框，合并回正文"
                if len(text)>8 and shape.width>.45*deck.slide_width and shape.text_frame.word_wrap is False:
                    yield page, "宽文本框关闭换行，检查正文是否被拆开"
                if len(shape.text_frame.paragraphs)==1 and shape.width>.55*deck.slide_width and shape.height<.06*deck.slide_height:
                    if any(abs(shape.left-a.left)<.01*deck.slide_width and 0<abs(shape.top-a.top)<.055*deck.slide_height for a in seen):
                        yield page, "连续同列单行框，检查是否应合并为段落"
                    seen.append(shape)
            w = shape.width / deck.slide_width
            if shape.has_table:
                n = len(shape.table.columns)
                if (n <= 3 and w > .55) or (n == 4 and w > .8):
                    yield page, f"{n} 列表占页宽 {w:.0%}，复查按内容收窄的空间"
            elif shape.has_chart and w > .68:
                yield page, f"原生图占页宽 {w:.0%}，复查比例"
            elif shape.shape_type == Kind.PICTURE and shape.height:
                if w > .7 and shape.height > .2*deck.slide_height:
                    yield page, f"图片占页宽 {w:.0%}，确认是否需要宽图"
                try:
                    x,y = shape.image.size
                except (ValueError, OSError):
                    yield page, "请人工检查矢量图片比例"
                    continue
                x *= 1-shape.crop_left-shape.crop_right
                y *= 1-shape.crop_top-shape.crop_bottom
                if x>0 and y>0 and abs(shape.width*y/(shape.height*x)-1)>.025:
                    yield page, f"{shape.name} 与可见源图比例不符，检查裁剪与拉伸"

if __name__ == "__main__":
    for path in sys.argv[1:]:
        from meeting_ends import check_meeting_ends
        deck = Presentation(path)
        check_meeting_ends(deck)
        print(path, question_review(deck)[0])
        for n, msg in review(deck):
            print(path, n, msg)
