"""只有图片的图，算排多宽：让图里的字排出来在七号到五号之间。要 Pillow。

一幅：
  python fit_image.py 图.png --small 数字:120,840,160,862 --big 汉字:300,900,420,940
很多幅，写成一张用制表符分开的表，第一行是表头：
  图  裁切  最小字  最大字  最宽  另存
  python fit_image.py --table 图.tsv -o 图的大小.tsv

- 框写成“左,上,右,下”，是原图里的像素。框只套住一行字，四周留一点底色，不得套进线和刻度。
- 框前面写字的种类：数字（0-9 和大写英文）、小写（没有上下伸出的，如 a c e m n o r s u x）、汉字。不写算数字。
- 只有一种大小的字，最大字可以不写。没有字的照片，最小字写“无”，宽度自己定。
- 最宽是它能占的宽，cm，不写算 15.8；两幅并排写 7.7，三幅并排写 5.1。
- 裁切写成“左,上,右,下”，写了就把裁好的图存到“另存”的位置，不动原图。
"""
import argparse, os, sys
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate

LO, HI, BEST = 5.5, 10.5, 9.0                       # 七号、五号、小五，单位磅
FULL = {'数字': .67, '小写': .46, '汉字': .88}        # 字的墨迹高和字号的比


def box(t):
    k, _, b = t.strip().rpartition(':')
    b = [int(float(v)) for v in b.replace('，', ',').split(',')]
    if len(b) != 4 or b[0] >= b[2] or b[1] >= b[3]: raise ValueError(f'框写得不对：{t}')
    k = k.strip() or '数字'
    if k not in FULL: raise ValueError(f'字的种类只有数字、小写、汉字：{t}')
    return k, b


def ink(im, b):
    """框里字的墨迹高，单位像素。底色取框边上最多的颜色。"""
    if b[0] < 0 or b[1] < 0 or b[2] > im.width or b[3] > im.height: raise ValueError(f'框超出了图：{b}，图是 {im.width}×{im.height}')
    c = im.crop(b); w, h = c.size; px = c.load()
    edge = [px[x, y] for x in range(w) for y in (0, h - 1)] + [px[x, y] for y in range(h) for x in (0, w - 1)]
    g = max(set(edge), key=edge.count)
    d = [[max(abs(p - q) for p, q in zip(px[x, y], g)) for x in range(w)] for y in range(h)]
    top = max(map(max, d))
    if top < 40: raise ValueError(f'框里没有看到字：{b}')
    rows = [y for y in range(h) if max(d[y]) > top * .5]
    n = rows[-1] - rows[0] + 1
    if rows[0] == 0 or rows[-1] == h - 1: raise ValueError(f'字碰到了框的上下边，把框放大一点，不要套进线：{b}')
    if any(b2 - a2 > max(2, n * .25) for a2, b2 in zip(rows, rows[1:])): raise ValueError(f'框里不止一行字，或者套进了线：{b}')
    return n


def fit(path, small, big='', crop='', save='', maxw=15.8, maxh=18.0):
    from PIL import Image
    im = Image.open(path)
    if im.mode in ('RGBA', 'LA', 'P'):
        im = im.convert('RGBA'); im = Image.alpha_composite(Image.new('RGBA', im.size, 'white'), im)
    im = im.convert('RGB'); W, H = im.size; note = []
    cut = box(crop)[1] if crop.strip() else [0, 0, W, H]
    if cut[2] > W or cut[3] > H: raise ValueError(f'裁切超出了图：{crop}，图是 {W}×{H}')
    cw, ch = cut[2] - cut[0], cut[3] - cut[1]
    if save.strip():
        if os.path.abspath(save) == os.path.abspath(path): raise ValueError('另存的位置和原图一样')
        os.makedirs(os.path.dirname(os.path.abspath(save)), exist_ok=True)
        im.crop(cut).save(save, dpi=(300, 300))
    elif crop.strip(): note.append('写了裁切，没有写另存，图没有裁')
    cap = min(maxw, maxh * cw / ch)                  # 版心放得下的最大宽度
    if small.strip() in ('', '无'): return dict(w=None, lo=None, hi=cap, pt=None, note=note + ['没有字，宽度自己定，同一组照片一样大'])
    pt = []                                          # 图排成 1 cm 宽时各处字的磅数
    for t in (small, big or small):
        k, b = box(t)
        if not (cut[0] <= b[0] and cut[1] <= b[1] and b[2] <= cut[2] and b[3] <= cut[3]): raise ValueError(f'字不在裁切的范围里：{t}')
        pt.append(ink(im, b) / FULL[k] / cw / 2.54 * 72)
    s, g = min(pt), max(pt)
    lo, hi = LO / s, HI / g
    if lo > hi:
        note.append(f'大字是小字的 {g / s:.1f} 倍，一个宽度顾不过来，先拆开；拆不开的照最小字七号放'); w = lo
    else: w = min(max(BEST / s, lo), hi)
    if w > cap:
        w = cap
        if s * cap < LO: note.append(f'放到最大，最小的字也只有 {s * cap:.1f} 磅，拆开或者换原件')
    w = min(round(w, 1), int(cap * 10) / 10)
    if lo <= hi and w > hi: w = int(hi * 10) / 10
    if lo <= hi and w < lo <= cap: w = lo
    dpi = cw / (w / 2.54)
    if dpi < 200: note.append(f'只有 {dpi:.0f} dpi，换更清楚的原件')
    return dict(w=w, lo=lo, hi=min(hi, cap), pt=(s * w, g * w), note=note)


def show(name, r):
    if r['w'] is None: return [name, '', f"到 {r['hi']:.1f}", '', '；'.join(r['note'])]
    rng = f"{r['lo']:.1f}～{r['hi']:.1f}" if r['lo'] <= r['hi'] else '没有'
    return [name, f"{r['w']:.1f}", rng, f"{r['pt'][0]:.1f}～{r['pt'][1]:.1f}", '；'.join(r['note'])]


if __name__ == '__main__':
    try: sys.stdout.reconfigure(encoding='utf-8')
    except Exception: pass
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('image', nargs='?'); ap.add_argument('--small', default=''); ap.add_argument('--big', default='')
    ap.add_argument('--crop', default=''); ap.add_argument('--save', default=''); ap.add_argument('--table'); ap.add_argument('-o', '--out')
    ap.add_argument('--maxw', type=float, default=15.8, help='版心宽，cm；几幅并排的写各自能占的宽')
    ap.add_argument('--maxh', type=float, default=18.0, help='图最高，cm，要给图题留地方')
    a = ap.parse_args(); rows, bad = [], 0
    gate.need(a.out or a.save or a.table or a.image or '.')
    if a.table:
        L = [l.split('\t') for l in open(a.table, encoding='utf-8-sig').read().splitlines() if l.strip()]
        head = [x.strip() for x in L[0]]; base = os.path.dirname(os.path.abspath(a.table)); at = lambda p: p if not p or os.path.isabs(p) else os.path.join(base, p)
        if not {'图', '最小字'} <= set(head): ap.error('表头至少要有：图、最小字')
        jobs = [dict(zip(head, [x.strip() for x in l])) for l in L[1:]]
        jobs = [(d.get('另存') or d['图'], at(d['图']), d.get('最小字', ''), d.get('最大字', ''), d.get('裁切', ''), at(d.get('另存', '')), float(d.get('最宽') or a.maxw)) for d in jobs]
    elif a.image: jobs = [(a.save or a.image, a.image, a.small, a.big, a.crop, a.save, a.maxw)]
    else: ap.error('写一幅图，或者用 --table')
    for name, path, s, g, c, o, mw in jobs:
        try: rows.append(show(name, fit(path, s, g, c, o, mw, a.maxh)))
        except (ValueError, OSError) as e: rows.append([name, '', '', '', f'没算成：{e}']); bad += 1
    text = '\n'.join('\t'.join(r) for r in [['图', '推荐宽度cm', '能用的宽度cm', '排出来的字号磅', '说明']] + rows)
    print(text)
    if a.out: open(a.out, 'w', encoding='utf-8-sig').write(text + '\n')
    sys.exit(1 if bad else 0)
