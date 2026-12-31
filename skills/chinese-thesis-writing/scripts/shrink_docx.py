# -*- coding: utf-8 -*-
"""给 Word 瘦身，另存一份。

用法：python shrink_docx.py 论文.docx [-o 论文_瘦身.docx] [--dpi 300]
不加 --dpi：里面的内容重新压缩，PNG 图重新编码，每幅都逐像素比过，像素一个不变。主要用在矢量图存进 Word 时没有压缩的稿子。
加 --dpi 300：再把过大的照片按排出来的大小降到 300 dpi，带线条和文字的位图不降，矢量图旁边那幅备用的 PNG 降到 150 dpi，矢量图不动。分辨率不到的不动，裁切过的图按裁切前的大小算。
PNG 和 JPG 要 Pillow，没有的只重新压缩。没有变小的，保留原来的。
Word 再存一次，矢量图可能又变回没有压缩的，所以放在最后一步。
"""
import argparse, io, os, posixpath, re, sys, zipfile


def png(b):
    """重新编码 PNG，像素、尺寸和分辨率不变；做不到的原样返回。"""
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    im = Image.open(io.BytesIO(b)); im.load(); keep = {k: im.info[k] for k in ('dpi', 'icc_profile', 'transparency', 'gamma') if k in im.info}
    if im.format != 'PNG' or getattr(im, 'n_frames', 1) > 1 or 'gamma' in keep: return b
    o = io.BytesIO(); im.save(o, 'PNG', optimize=True, **keep); n = o.getvalue(); new = Image.open(io.BytesIO(n)); new.load()
    same = new.mode == im.mode and new.size == im.size and new.tobytes() == im.tobytes() and new.getpalette() == im.getpalette() and new.info.get('transparency') == im.info.get('transparency') and new.info.get('icc_profile') == im.info.get('icc_profile')
    return n if same and len(n) < len(b) else b


def sizes(z):
    """每幅位图排出来最大有多宽、多高（英寸，按裁切前算），是不是矢量图的备用图。大小说不清的不列。"""
    out, skip = {}, set()
    for part in z.namelist():
        if not re.match(r'word/[^/]+\.xml$', part): continue
        rel = 'word/_rels/' + part[5:] + '.rels'
        if rel not in z.namelist(): continue
        to = {}
        for m in re.findall(r'<Relationship\b[^>]*>', z.read(rel).decode('utf-8')):
            i, t = re.search(r'\bId="([^"]+)"', m), re.search(r'\bTarget="([^"]+)"', m)
            if i and t and 'TargetMode="External"' not in m: to[i[1]] = posixpath.normpath(posixpath.join('word', t[1])) if t[1][0] != '/' else t[1][1:]
        x = z.read(part).decode('utf-8'); seen = set()
        for d in re.findall(r'<w:drawing\b.*?</w:drawing>', x, re.S):
            ext, blips = re.search(r'<wp:extent\b[^>]*>', d), re.findall(r'<a:blip\b[^>]*?/>|<a:blip\b.*?</a:blip>', d, re.S)
            if len(blips) != 1 or not ext: continue            # 一个框里几幅图的，大小说不清，不动
            i = re.search(r'<a:blip\b[^>]*\br:embed="([^"]+)"', blips[0])
            if not i or i[1] not in to: continue
            seen.add(i[1]); cut = dict(re.findall(r'\b([ltrb])="(-?\d+)"', (re.findall(r'<a:srcRect\b[^>]*>', d) or [''])[0]))
            w, h = (int(re.search(r'\b%s="(\d+)"' % k, ext[0])[1]) / 914400 for k in ('cx', 'cy'))
            fx, fy = (max(.01, 1 - (int(cut.get(a, 0)) + int(cut.get(b, 0))) / 1e5) for a, b in ('lr', 'tb'))
            o = out.setdefault(to[i[1]], [0, 0, True]); o[0], o[1], o[2] = max(o[0], w / fx), max(o[1], h / fy), o[2] and 'svgBlip' in blips[0]
        for i in set(re.findall(r'\br:(?:embed|id|pict)="([^"]+)"', x)) - seen:      # 别的地方也用到的图
            if i in to: skip.add(to[i])
    return {k: v for k, v in out.items() if k not in skip}


def drawn(im):
    """是不是画出来的图或带字的图：纯白或某一种颜色占了一成五以上的，算；照片里很少有一大片完全一样的颜色。"""
    n = im.convert('RGB').resize((min(im.width, 800), min(im.height, 800)), 0); c = n.getcolors(n.width * n.height)
    return max(k for k, _ in c) > .15 * n.width * n.height


def lower(b, size, dpi):
    """把位图降到 dpi，格式不变；分辨率本来不高的、没有变小的，原样返回。"""
    from PIL import Image
    Image.MAX_IMAGE_PIXELS = None
    im = Image.open(io.BytesIO(b))
    if im.format not in ('PNG', 'JPEG') or getattr(im, 'n_frames', 1) > 1: return b
    w, h = max(1, round(size[0] * dpi)), max(1, round(size[1] * dpi)); k = max(w / im.width, h / im.height)
    if k > .9: return b
    icc = im.info.get('icc_profile'); im.load()
    if im.mode == 'P' or 'transparency' in im.info: im = im.convert('RGBA')
    elif im.mode == '1': im = im.convert('L')
    elif im.mode not in ('L', 'LA', 'RGB', 'RGBA'): return b
    new = (max(1, round(im.width * k)), max(1, round(im.height * k))); o = io.BytesIO(); fmt = Image.open(io.BytesIO(b)).format
    im = im.resize(new, Image.LANCZOS)
    if im.mode == 'RGBA' and im.getextrema()[3][0] == 255: im = im.convert('RGB')
    kw = dict(dpi=(dpi, dpi), optimize=True); kw.update(dict(icc_profile=icc) if icc else {})
    im.save(o, fmt, **(dict(kw, quality=95, subsampling=0) if fmt == 'JPEG' else kw)); n = o.getvalue()
    return n if len(n) < len(b) else b


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('docx'); ap.add_argument('-o', '--out'); ap.add_argument('--dpi', type=int, help='过大的照片降到多少 dpi，不得低于 300'); a = ap.parse_args()
    try: sys.stdout.reconfigure(encoding='utf-8')
    except AttributeError: pass
    out = a.out or re.sub(r'\.docx$', '', a.docx, flags=re.I) + '_瘦身.docx'
    if os.path.abspath(out) == os.path.abspath(a.docx): sys.exit('不得盖掉原稿，换一个名字。')
    if a.dpi and a.dpi < 300: sys.exit('位图不得低于 300 dpi。')
    try: import PIL
    except ImportError:
        PIL = None
        if a.dpi: sys.exit('降分辨率要 Pillow（pip install pillow）。')
        print('没有 Pillow，PNG 只能原样放回。')
    changed, less = 0, []
    with zipfile.ZipFile(a.docx) as z, zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED, compresslevel=9) as o:
        big = sizes(z) if a.dpi else {}
        for i in z.infolist():
            b = z.read(i); f = i.filename
            if f in big and re.search(r'\.(png|jpe?g)$', f, re.I):
                from PIL import Image; Image.MAX_IMAGE_PIXELS = None
                line = not big[f][2] and drawn(Image.open(io.BytesIO(b)))
                n = b if line else lower(b, big[f], 150 if big[f][2] else a.dpi)
                if n is not b: less.append(f); b = n
            if PIL and f.lower().endswith('.png') and f not in less: n = png(b); changed += n is not b; b = n
            k = zipfile.ZipInfo(f, i.date_time); k.compress_type = zipfile.ZIP_DEFLATED; k.external_attr = i.external_attr
            o.writestr(k, b)
    with zipfile.ZipFile(a.docx) as z, zipfile.ZipFile(out) as o:       # 再从存好的文件里读出来对一遍
        wrong = [n for n in z.namelist() if n not in less and not n.lower().endswith('.png') and z.read(n) != o.read(n)]
        if z.namelist() != o.namelist() or wrong: sys.exit('存好的和原稿对不上，不要用：' + '、'.join(wrong[:5]))
    print('%s：%.1f MB → %.1f MB，重新编码 PNG %d 幅，像素没有变' % (out, os.path.getsize(a.docx) / 1e6, os.path.getsize(out) / 1e6, changed))
    if a.dpi: print('降了分辨率的 %d 幅，其中矢量图的备用图 %d 幅。放大了和原图并排看，没有差别才用：%s' % (len(less), sum(big[f][2] for f in less), '、'.join(posixpath.basename(f) for f in less if not big[f][2]) or '没有正式的位图'))


if __name__ == '__main__': main()
