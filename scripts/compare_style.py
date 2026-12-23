"""Report review cues for 4:3 lab slides. No style score or automatic edits."""
import argparse
import re
from itertools import groupby
from statistics import median
from pathlib import Path
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE

def members(shapes):
    for item in shapes:
        if item.shape_type == MSO_SHAPE_TYPE.GROUP:
            yield from members(item.shapes)
        else:
            yield item

def profile(path, span=None):
    deck = Presentation(path)
    lo, hi = (map(int, span.split(':')) if span else (3, len(deck.slides)))
    if not 1 <= lo <= hi <= len(deck.slides):
        raise ValueError(f'无效页码 {lo}:{hi}，文件共 {len(deck.slides)} 页')
    rows = []
    for i in range(lo, hi+1):
        slide = deck.slides[i-1]
        blocks = sorted((s for s in slide.shapes if s.has_text_frame and s.text.strip()),
                        key=lambda s: (s.top, s.left))
        lines = [p.text.strip() for s in blocks for p in s.text_frame.paragraphs if p.text.strip()]
        if not span and any(re.fullmatch('谢谢[！!。]*', x) for x in lines):
            break
        titles = [s.text.strip().splitlines()[0] for s in blocks
                  if .105 <= s.top/deck.slide_height < .22 and s.left/deck.slide_width < .20]
        title = titles[0] if titles else ''
        rows.append((i, title, any(s.has_table for s in members(slide.shapes)),
                     any(re.match(r'^\d{1,2}[.、．](?!\d)', x) for x in lines if x != title)))
    return rows

def describe(path, rows):
    if not rows:
        raise ValueError('未检测到正文，请指定页码范围')
    print(f'{Path(path).name}  第 {rows[0][0]}–{rows[-1][0]} 页，共 {len(rows)} 页')
    titles = [x[1] for x in rows if x[1]]
    if titles:
        print('标题字符数中位数（去空白）', median(len(''.join(t.split())) for t in titles),
              '不同标题数/识别数', f'{len(set(titles))}/{len(titles)}')
    for j, label in [(2,'原生表格'),(3,'含显式数字编号段落')]:
        pages = [r[0] for r in rows if r[j]]
        print(label, len(pages), '页', *pages)
    for key, g in groupby(rows, key=lambda r:r[2:]):
        run = list(g)
        if len(run)>=3 and any(key):
            print(f'复核 {run[0][0]}–{run[-1][0]} 页是否需要相同组织方式（表格 {int(key[0])}，编号 {int(key[1])}）')
    print('页码  表格  编号  标题')
    for i, t, a, b in rows:
        print(f'{i:4}  {int(a):4}  {int(b):4}  {t or "（未识别）"}')

if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('reference')
    parser.add_argument('draft')
    for flag in ('reference','draft'):
        parser.add_argument('--'+flag+'-pages', metavar='START:END', help='含首尾，默认从第3页到谢谢之前')
    args = parser.parse_args()
    for path, span in [(args.reference,args.reference_pages),(args.draft,args.draft_pages)]:
        describe(path, profile(path, span))
