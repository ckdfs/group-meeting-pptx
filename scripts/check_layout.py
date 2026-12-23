"""Review slide geometry. Warnings require visual inspection."""
import sys
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE as Kind

def review(deck):
    for page, slide in enumerate(deck.slides, 1):
        for shape in slide.shapes:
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
