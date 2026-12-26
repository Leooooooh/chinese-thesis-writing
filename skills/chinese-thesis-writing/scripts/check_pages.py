# -*- coding: utf-8 -*-
"""量排好的 PDF 每一页的页底留白，列出空了两成以上、又不在章末的页。只看，不改。

用法：python check_pages.py 论文.pdf [--limit 0.2]
哪个软件导出的 PDF 都能量，照哪份模板排的都能用。要 PyMuPDF（pip install pymupdf）。
章末按下一页的开头判断：下一页是空白页，或者第一行是居中的大字标题。有列出来的，退出码 1。
"""
import argparse, collections, re, sys

def look(page):
    """这一页除去页眉、页脚和页码以外的行和图：(上, 下, 字号, 文字, 左, 右)。"""
    out = []
    for b in page.get_text('dict')['blocks']:
        if b['type'] == 1: out.append((b['bbox'][1], b['bbox'][3], 0, '', b['bbox'][0], b['bbox'][2])); continue
        for l in b['lines']:
            t = ''.join(s['text'] for s in l['spans']).strip()
            if t: out.append((l['bbox'][1], l['bbox'][3], max(s['size'] for s in l['spans'] if s['text'].strip()), t, l['bbox'][0], l['bbox'][2]))
    h = page.rect.height
    for im in page.get_image_info():
        x = im['bbox']; out.append((x[1], x[3], 0, '', x[0], x[2]))
    edge = lambda x: x[2] and (x[1] < h * .105 or (x[0] > h * .88 and re.match(r'^[-–—·\s]*(第\s*)?([0-9]+|[IVXLCivxlc]+)(\s*页)?(\s*/\s*\d+)?[-–—·\s]*$', x[3])))
    return sorted(x for x in out if x[1] > 0 and x[0] < h and not edge(x))

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('pdf'); ap.add_argument('--limit', type=float, default=.2, help='空出多少才列，默认两成')
    a = ap.parse_args()
    try: sys.stdout.reconfigure(encoding='utf-8')
    except AttributeError: pass
    try: import pymupdf
    except ImportError:
        try: import fitz as pymupdf
        except ImportError: sys.exit('没有 PyMuPDF，量不了。装上再量，或者把 PDF 转成图逐页看。')
    doc = pymupdf.open(a.pdf); pages = [look(p) for p in doc]; full = [p for p in pages if len(p) > 3]
    if not full: sys.exit('PDF 里读不出文字，把它转成图逐页看。')
    size = collections.Counter(round(x[2], 1) for p in full for x in p if x[2] for _ in x[3]).most_common(1)[0][0]
    low = sorted(max(x[1] for x in p) for p in full); bottom = low[int(len(low) * .9)]
    tops = sorted(p[0][0] for p in full); top = tops[len(tops) // 10]; wide = doc[0].rect.width
    def starts(p):
        if not p: return True
        x = next((x for x in p if x[2]), None)
        return x is not None and x is p[0] and x[2] > size * 1.2 and abs((x[4] + x[5]) / 2 - wide / 2) < wide * .04
    bad = []
    for i, p in enumerate(pages[:-1]):
        if not p or starts(pages[i + 1]): continue
        gap = (bottom - max(x[1] for x in p)) / (bottom - top)
        if gap > a.limit:
            n = pages[i + 1][0]; bad.append('PDF 第 %d 页，空 %.0f%%，下一页开头是%s' % (i + 1, gap * 100, '：' + n[3][:24] if n[2] else '图'))
    print('共 %d 页；空白超过 %.0f%%、不在章末的 %d 页' % (len(pages), a.limit * 100, len(bad)))
    for x in bad: print('- ' + x)
    sys.exit(1 if bad else 0)

if __name__ == '__main__': main()
