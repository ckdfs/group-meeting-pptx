"""Fixed first and last pages for 4:3 lab meetings. Use after body layout."""
from pptx.util import Inches, Pt
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN, MSO_AUTO_SIZE
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from datetime import datetime

def _spec(closing, name, date):
    # Coordinates in inches. The two values share one left edge, irrespective of font metrics.
    mid, right, left = PP_ALIGN.CENTER, PP_ALIGN.RIGHT, PP_ALIGN.LEFT
    yield ('致谢' if closing else '标题', '谢谢！' if closing else '组会汇报',
           .75, 2.645 if closing else 2.333, 8.5, 1.12, 60, not closing, mid)
    if not closing:
        yield ('日期标签','汇报时间：',6.36,5.01,1.35,.41,18,False,left)
        yield ('日期',date,7.71,5.01,2.24,.41,18,False,left)
    y = 5.01 if closing else 5.46
    yield ('姓名标签','汇报人：',5.95 if closing else 6.36,y,1.76 if closing else 1.35,.41,18,False,right if closing else left)
    yield ('姓名',name,7.71,y,2.24,.41,18,False,left)

def meeting_end(slide, presenter, date, *, closing=False):
    """Replace shapes on a dedicated cover/closing slide, preserving its master and notes."""
    if not presenter.strip() or presenter.strip()!=presenter or '\n' in presenter:
        raise ValueError('请提供汇报人姓名')
    if date!='YYYY.MM.DD' and datetime.strptime(date,'%Y.%m.%d').strftime('%Y.%m.%d')!=date:
        raise ValueError('日期应为 YYYY.MM.DD')
    for shape in list(slide.shapes):
        shape._element.getparent().remove(shape._element)
    for key,txt,x,y,w,h,size,bold,align in _spec(closing,presenter,date):
        box=slide.shapes.add_textbox(*map(Inches,(x,y,w,h)))
        box.name='组会'+key
        tf=box.text_frame
        tf.margin_top=tf.margin_bottom=tf.margin_left=tf.margin_right=0
        tf.word_wrap=False
        tf.auto_size=MSO_AUTO_SIZE.NONE
        tf.vertical_anchor=MSO_ANCHOR.MIDDLE
        p=tf.paragraphs[0]
        p.space_before=p.space_after=Pt(0)
        p.line_spacing=1.
        p.alignment=align
        r=p.add_run()
        r.text=txt
        r.font.name='Microsoft YaHei'
        r.font.size=Pt(size)
        r.font.bold=bold
        r.font.color.rgb=RGBColor.from_string('000000')
        ea=OxmlElement('a:ea')
        ea.set('typeface','Microsoft YaHei')
        r._r.get_or_add_rPr().append(ea)

def check_meeting_ends(deck):
    if len(deck.slides)<2:raise ValueError('缺少首尾页')
    values={h.name:h.text for h in deck.slides[0].shapes if h.has_text_frame}
    name,date=values.get('组会姓名',''),values.get('组会日期','')
    if not name.strip() or name!=name.strip() or name=='姓名' or len(date)!=10 or datetime.strptime(date,'%Y.%m.%d').strftime('%Y.%m.%d')!=date:
        raise ValueError('缺少有效汇报人或日期')
    for end in (False,True):
        shapes=deck.slides[-1 if end else 0].shapes
        spec=list(_spec(end,name,date))
        if len(shapes)!=len(spec):raise ValueError('组会封面或致谢页元素不符')
        for key,txt,x,y,w,h,size,bold,align in spec:
            shape=next((s for s in shapes if s.name=='组会'+key),None)
            if shape is None or not shape.has_text_frame or shape.text!=txt:raise ValueError(key+'文字不符')
            tf=shape.text_frame
            p=tf.paragraphs[0]
            if (any(abs(a-Inches(b))>20 for a,b in zip((shape.left,shape.top,shape.width,shape.height),(x,y,w,h)))
                or any((tf.margin_left,tf.margin_right,tf.margin_top,tf.margin_bottom))
                or tf.word_wrap or tf.vertical_anchor!=MSO_ANCHOR.MIDDLE or p.alignment!=align
                or any(r.font.size!=Pt(size) or bool(r.font.bold)!=bold or r.font.name!='Microsoft YaHei'
                       or str(r.font.color.rgb)!='000000' for r in p.runs)):
                raise ValueError(key+'版式不符，请用 meeting_end 重新生成')
