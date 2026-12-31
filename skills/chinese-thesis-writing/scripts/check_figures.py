# -*- coding: utf-8 -*-
"""按像素量每幅图：左右的白边合不合适，上下有没有多余的空白；再看 Word 里的矢量图压缩了没有。只看，不改。

用法：python check_figures.py 论文.docx        也可以给一幅或几幅 PNG、JPG
要 Pillow 和 numpy。左边应裁到纵轴名的边缘，右边补到和“纵轴名到坐标框”一样宽，坐标框在正中；组图按整组量，色标不算坐标框，右边的色标更宽的，两边都按它算。
没有坐标框的图（照片、示意图）左右应裁到内容的边缘。白边都是推荐的做法，师兄师姐或学校另有样子的照他们的。示意图、照片里的框可能认错，断开的坐标轴认不出坐标框，先看图再改。只有矢量图没压缩的，退出码 1。
"""
import argparse, io, os, re, sys, zipfile
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
SIDE, EDGE = .15, .2          # 左右空白相差、上下空白，超过多少厘米才报
CAP = re.compile(r'图\s*\d+(?:\s*[-‑–]\s*\d+)?')


def longest(col, gap):
    """一列里最长的一段连续深色，允许断开 gap 个像素：（长，起，止）。"""
    best, start, last = (0, 0, 0), None, None
    for y in col:
        if start is None or y - last > gap + 1: start = y
        last = y
        if last - start + 1 > best[0]: best = (last - start + 1, start, last)
    return best


def measure(im):
    """返回（左空白，右空白，上空白，下空白，有没有坐标框，内容到左边，内容到右边），单位像素。"""
    import numpy as np
    im = im.convert('RGBA'); bg = __import__('PIL.Image').Image.new('RGBA', im.size, 'white'); bg.alpha_composite(im)
    g = np.asarray(bg.convert('L')); h, w = g.shape; ink = g < 245
    if not ink.any(): return None
    ys, xs = np.where(ink.any(1))[0], np.where(ink.any(0))[0]
    dark = g < 150; lines = []
    for x in np.where(dark.sum(0) > h * .1)[0]:
        n, a, b = longest(np.where(dark[:, x])[0], 1)
        if n > h * .1: lines.append([int(x), int(x), a, b])
    v = []                                                     # 竖线：[左缘，右缘，上，下]
    for l in lines:
        near, n = v and l[0] - v[-1][1] <= 2, l[3] - l[2]
        if near and n < .8 * (v[-1][3] - v[-1][2]): continue    # 贴着坐标框的刻度线
        if near and v[-1][3] - v[-1][2] < .8 * n: v[-1] = l
        elif near: v[-1][1] = l[0]; v[-1][2] = min(v[-1][2], l[2]); v[-1][3] = max(v[-1][3], l[3])
        else: v.append(l)
    tol, off, frames = h * .04 + 4, max(4, w // 250), []        # 刻度线会把竖线接长一点
    def clear(x, a, b): return x < 0 or x >= w or dark[a:b + 1, x].mean() < .5
    left = [p for p in v if clear(p[0] - off, p[2], p[3])]; right = [q for q in v if clear(q[1] + off, q[2], q[3])]
    for p in left:
        for q in right:
            if q[0] - p[1] < max(w * .08, (p[3] - p[2]) * .25) or abs(p[2] - q[2]) > tol or abs(p[3] - q[3]) > tol: continue
            def edge(y):                                         # 上下边要连着画到头，中间断开的是旁边的色标
                strip = dark[max(0, int(y - tol)):int(y + tol) + 1, p[0]:q[1] + 1]
                return any(longest(np.where(strip[k])[0], 3)[0] > .97 * strip.shape[1] for k in np.where(strip.mean(1) > .85)[0])
            if edge(p[2]) and edge(p[3]): frames.append((p[0], q[1]))
    if frames and max(f[1] for f in frames) - min(f[0] for f in frames) < .55 * (xs[-1] - xs[0]): frames = []      # 示意图里的小方框
    if frames: L, Rr = min(f[0] for f in frames), w - 1 - max(f[1] for f in frames)
    else: L, Rr = int(xs[0]), int(w - 1 - xs[-1])
    return L, Rr, int(ys[0]), int(h - 1 - ys[-1]), bool(frames), int(xs[0]), int(w - 1 - xs[-1])


def pictures(path):
    """（图名，图片内容，排出来的宽 cm），按出现的次序。"""
    z = zipfile.ZipFile(path); names = set(z.namelist())
    rel = {e.get('Id'): 'word/' + e.get('Target', '').lstrip('/') for e in ET.fromstring(z.read('word/_rels/document.xml.rels'))}
    wait, out = [], []
    for p in ET.fromstring(z.read('word/document.xml')).iter(W + 'p'):
        t = ''.join('-' if x.tag == W + 'noBreakHyphen' else x.text or '' for x in p.iter() if x.tag in (W + 't', W + 'noBreakHyphen')).strip()
        for d in p.iter(W + 'drawing'):
            ext, blip = d.find('.//' + WP + 'extent'), d.find('.//' + A + 'blip')
            f = rel.get(blip.get(R + 'embed')) if blip is not None else None
            if f not in names or not re.search(r'\.(png|jpe?g|tiff?|bmp)$', f, re.I): continue
            crop = d.find('.//' + A + 'srcRect'); box = [int(crop.get(k, 0)) / 1e5 for k in 'ltrb'] if crop is not None else [0] * 4
            wait.append((z.read(f), int(ext.get('cx')) / 360000, box))
        m = CAP.match(t)
        if m and wait and len(t) < 120:
            out += [(re.sub(r'\s', '', m[0]) + (' 第 %d 幅' % (i + 1) if len(wait) > 1 else ''), *x) for i, x in enumerate(wait)]; wait = []
    svg = [i for i in z.infolist() if i.filename.lower().endswith('.svg')]
    return out + [('没有图题的图', *x) for x in wait], svg


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('file', nargs='+'); ap.add_argument('--all', action='store_true', help='每幅的数都列出来')
    a = ap.parse_args()
    try: sys.stdout.reconfigure(encoding='utf-8')
    except AttributeError: pass
    try:
        from PIL import Image; import numpy
    except ImportError: sys.exit('没有 Pillow 或 numpy，量不了，装上再量。')
    Image.MAX_IMAGE_PIXELS = None; bad = n = zipped = 0
    for path in a.file:
        svg = []
        if path.lower().endswith('.docx'): pics, svg = pictures(path)
        else:
            im = Image.open(path); pics = [(os.path.basename(path), open(path, 'rb').read(), im.width / (im.info.get('dpi', (300,))[0] or 300) * 2.54, [0] * 4)]
        for name, data, cm, box in pics:
            im = Image.open(io.BytesIO(data)); w, h = im.size
            if any(box): im = im.crop((int(w * box[0]), int(h * box[1]), int(w * (1 - box[2])), int(h * (1 - box[3])))); w, h = im.size
            m = measure(im); n += 1
            if m is None: continue
            k = cm / w; L, Rr, top, bot = (x * k for x in m[:4]); x0, x1 = m[5] * k, m[6] * k; say = []
            want = max(L - x0, Rr - x1) if m[4] else 0            # 坐标框两边各该留多宽；没有坐标框的裁到边
            for side, now in (('左', L), ('右', Rr)):
                if abs(now - want) > SIDE: say.append('%s边%s %.2f cm' % (side, '多空了' if now > want else '要补', abs(now - want)))
            if top > EDGE: say.append('上边空 %.2f cm，要收紧' % top)
            if bot > EDGE: say.append('下边空 %.2f cm，要收紧' % bot)
            if say: bad += 1; print('- %s：%s' % (name, '；'.join(say)))
            elif a.all: print('  %s：左 %.2f，右 %.2f，上 %.2f，下 %.2f' % (name, L, Rr, top, bot))
        loose = [i for i in svg if i.compress_type == zipfile.ZIP_STORED]
        if loose: zipped = 1; print('- 要改：%d 幅矢量图存进 Word 时没有压缩，共 %.1f MB，用 shrink_docx.py 压缩' % (len(loose), sum(i.file_size for i in loose) / 1e6))
    print('量了 %d 幅图，和推荐的做法不一样的 %d 幅' % (n, bad)); sys.exit(1 if zipped else 0)


if __name__ == '__main__': main()
