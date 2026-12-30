# -*- coding: utf-8 -*-
"""查排好的 PDF：页底空了两成以上、又不在章末的页；页眉下面没有线的页；没有嵌入 Times New Roman 的“℃”；拆到两行的“——”、图号表号和单位。只看，不改。

用法：python check_pages.py 论文.pdf [--limit 0.2] [--no-header-line]
模板的页眉本来没有线的，加 --no-header-line。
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

UNIT = r'(?:[kMGmμµnp]?(?:mol|Hz|Pa|eV)|[kMμµm]?[VWAΩJSg]|[μµnckm]?m|m?L|min|[KhsN]|dB|℃)'

def header_line(page, gray):
    """有页眉文字的页，文字下面 12 磅以内有没有一条横线，长过页宽的六成。没有页眉文字的返回 None。"""
    h, w = page.rect.height, page.rect.width
    t = [l['bbox'] for b in page.get_text('dict')['blocks'] if b['type'] == 0 for l in b['lines'] if l['bbox'][3] < h * .105 and ''.join(s['text'] for s in l['spans']).strip()]
    if not t: return None
    y = max(x[3] for x in t); q = page.get_pixmap(dpi=200, colorspace=gray, clip=(0, y - 3, w, y + 12)); d = q.samples
    for i in range(q.height):
        run = best = 0
        for v in d[i * q.stride:i * q.stride + q.width]:
            run = run + 1 if v < 190 else 0
            if run > best: best = run
        if best > q.width * .6: return True
    return False

def splits(page):
    """相邻的两行，“——”、图号表号或者数值和单位被拆开的。只看排满的行，表格和图里的短行不算。"""
    out, rows = [], []
    for x, t in sorted(((l['bbox'], ''.join(q['text'] for q in l['spans'])) for b in page.get_text('dict')['blocks'] if b['type'] == 0 for l in b['lines']), key=lambda v: (v[0][1] + v[0][3], v[0][0])):
        if not t.strip(): continue
        if rows and min(rows[-1][3], x[3]) - max(rows[-1][2], x[1]) > .5 * min(rows[-1][3] - rows[-1][2], x[3] - x[1]):
            q = rows[-1]; q[4].append((x[0], t)); q[1], q[2], q[3] = max(q[1], x[2]), min(q[2], x[1]), max(q[3], x[3])
        else: rows.append([None, x[2], x[1], x[3], [(x[0], t)]])
    for q in rows: q[0] = ''.join(t for _, t in sorted(q[4])).strip()
    edge = max([q[1] for q in rows if len(q[0]) > 20] or [0])
    for (a, right, _, low, _), (c, _, up, down, _) in zip(rows, rows[1:]):
        if right < edge - 15 or up - low > down - up: continue
        if a.endswith('—') and c.startswith('—'): k = '“——”'
        elif re.search('[图表]$', a) and re.match(r'\d+[-‑–]\d', c) or re.search(r'[图表]\s*\d+[-‑–]?$', a) and re.match(r'[-‑–]?\d', c): k = '图号或表号'
        elif re.search(r'\d$', a) and re.match(UNIT + r'(?![A-Za-z])', c): k = '数值和单位'
        else: continue
        out.append('%s：“…%s｜%s…”' % (k, a[-10:], c[:10]))
    return out

def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('pdf'); ap.add_argument('--limit', type=float, default=.2, help='空出多少才列，默认两成'); ap.add_argument('--no-header-line', action='store_true', help='页眉本来没有线')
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
    lost = [] if a.no_header_line else [i + 1 for i, p in enumerate(doc) if header_line(p, pymupdf.csGRAY) is False]
    print('有页眉、下面没有线的 %d 页' % len(lost) + ('：PDF 第 %s 页' % '、'.join(map(str, lost)) if lost else ''))
    font = collections.defaultdict(list)
    for i, p in enumerate(doc):
        for b in p.get_text('dict')['blocks']:
            for s in (s for l in b.get('lines', []) for s in l['spans']):
                if '℃' in s['text'] and not re.search('times *new *roman', re.sub('[-_,]', ' ', s['font']), re.I): font[s['font']] += [i + 1] * s['text'].count('℃')
    print('“℃”不是 Times New Roman 的 %d 处' % sum(map(len, font.values())))
    for k, v in font.items(): print('- 实际嵌入的是 %s，%d 处，PDF 第 %s 页' % (k, len(v), '、'.join(map(str, sorted(set(v))))))
    cut = ['PDF 第 %d 页，%s' % (i + 1, x) for i, p in enumerate(doc) for x in splits(p)]
    print('拆到两行的 %d 处' % len(cut))
    for x in cut: print('- ' + x)
    sys.exit(1 if bad or lost or cut or font else 0)

if __name__ == '__main__': main()
