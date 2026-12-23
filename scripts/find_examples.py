"""Search user-curated examples locally. This never calls a model."""
import argparse,json,re
from pathlib import Path

EXAMPLES = Path(__file__).resolve().parents[1] / "assets" / "examples"


def load_library(root=EXAMPLES):
    index = root / "index.js"
    if not index.is_file():
        raise SystemExit(f"缺少 {index}，请解压完整技能目录。")
    raw = index.read_text(encoding="utf-8")
    return json.loads(raw.removeprefix("const LIB=").rstrip().removesuffix(";"))


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('query',nargs='*',help='主题关键词，空格分隔，全部匹配')
    parser.add_argument('--date',help='8位日期')
    parser.add_argument('--pages',help='页码或范围，例如 8-12')
    parser.add_argument('--details',action='store_true',help='显示原页路径、页内文字与对象尺寸，单位英寸')
    parser.add_argument('--limit',type=int,default=6)
    args=parser.parse_args()
    root=EXAMPLES
    data=load_library()
    lo,hi=1,9999
    if args.pages:
        if not re.fullmatch(r'\d+(-\d+)?',args.pages):
            parser.error('页码格式应为 8 或 8-12')
        nums=list(map(int,args.pages.split('-')))
        lo,hi=nums[0],nums[-1]
    groups={}
    for p in data['pages']:
        if (args.date and p['date']!=args.date) or not lo<=p['page']<=hi:
            continue
        head=' '.join(p[k] for k in ('category','title','label')).casefold()
        terms=[q.casefold() for q in args.query]
        if not all(q in head or q in p['note'].casefold() or q in p['text'].casefold() for q in terms):
            continue
        key=(p['date'],p['start'],p['end'])
        rank=sum(4 if q in head else 2 if q in p['note'].casefold() else 1 for q in terms)
        rank-=10*('origin' in p)+5*(p['category']=='首尾')
        groups.setdefault(key,[]).append((rank,p))
    ordered=sorted(groups.items(),key=lambda pair:-max(v[0] for v in pair[1]))
    if not ordered:
        raise SystemExit('未匹配。请缩短关键词或按日期、页码定位。')
    for (d,a,b),hits in ordered[:args.limit]:
        p=hits[0][1]
        print(f"{d} p{a}–{b}  {p['category']} / {p['title']}\n{p['note']}")
        print(root/'index.html')
        for rank,item in hits:
            print(item['page'],item['label'],root/item['image'])
            if args.details:
                print(item['text'])
                print('顶层对象（英寸）',item['boxes'])
        print()
if __name__=='__main__':
    main()
