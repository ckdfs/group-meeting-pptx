"""Review slide geometry. Warnings require visual inspection."""
import sys
from native_math import resolved_deck as Presentation
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE_TYPE as Kind

def review(deck):
    for page, slide in enumerate(deck.slides, 1):
        seen=[]
        for shape in slide.shapes:
            if shape.has_text_frame and shape.text.strip() and shape.top>.13*deck.slide_height:
                text=shape.text.strip()
                for p in shape.text_frame.paragraphs:
                    if not p.text.strip() or not p.runs or not p.runs[0].font.size:
                        continue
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
        for n, msg in review(Presentation(path)):
            print(path, n, msg)
