"""论文数据图的通用样式。用法见 references/figure-style.md。

    import figstyle as fs
    fig, ax = fs.panels()                       # 一幅图；fs.panels(2, 1) 上下两幅
    fs.points(ax, x, y, yerr=sd, label='实验')
    fs.line(ax, xm, ym, label='仿真')
    ax.set(xlabel=r'时间 $t$ / h', ylabel=r'位移 $s$ / mm')
    ax.legend()
    fs.save(fig, '图1')                         # 自动排版、检查，出 PNG 和 SVG
"""
import sys
import warnings
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import gate

import numpy as np
import matplotlib as mpl
import matplotlib.pyplot as plt
from matplotlib import font_manager, ticker

# 色彩库，按色相排。全文的颜色从这里配，见 match 和 use_colors
LIB = {
    '粉红': '#F382B6', '玫红': '#EB6F92', '豆沙': '#B4637A', '红': '#D77570', '浅粉': '#F7B9A5',
    '珊瑚': '#EA8B6B', '橘': '#EB9C64', '橙': '#F0B36C', '黄': '#E6C86E', '橄榄': '#B1A04D',
    '草绿': '#7BCB79', '绿': '#6EAB82', '浅绿': '#B2DFD4', '青绿': '#4DBCAB', '灰青': '#6AA1B2',
    '浅青': '#82CFE2', '灰蓝': '#9AB8C6', '浅蓝': '#A2C1E7', '蓝': '#699FD9',
    '深蓝': '#4D7EAE', '靛': '#7787AC', '浅靛': '#A9B2CB', '蓝紫': '#A09FC8', '紫': '#9886B1',
    '浅紫': '#C4A7E7', '棕': '#A5907F', '米': '#C8BAAA', '深灰': '#697A80', '灰': '#B3B5B6',
}
# 当前全文用的一套。use_colors 会换掉它们；DEEP 是同色系加深，给细线、空心点和压在浅色数据上的线
COLORS = [LIB[k] for k in ('灰青', '绿', '橙', '珊瑚', '紫', '灰')]
DEEP = []
CM = 1 / 2.54

RC = {
    'font.size': 9.5, 'axes.labelsize': 9.5, 'xtick.labelsize': 9, 'ytick.labelsize': 9,
    'legend.fontsize': 9, 'mathtext.fontset': 'custom',
    'axes.linewidth': .85, 'axes.labelpad': 2.4, 'axes.unicode_minus': True,
    'legend.frameon': False, 'legend.handlelength': 1.4, 'legend.handletextpad': .45,
    'legend.labelspacing': .25, 'legend.columnspacing': 1.0, 'legend.borderaxespad': .4,
    'lines.linewidth': 1.3, 'lines.markersize': 4.2,
    'svg.fonttype': 'path', 'pdf.fonttype': 42, 'path.simplify': False,
}
for _a in ('xtick', 'ytick'):
    RC.update({_a + '.direction': 'out', _a + '.major.size': 3.5, _a + '.major.width': .75,
               _a + '.minor.size': 1.8, _a + '.minor.width': .6,
               _a + '.major.pad': 2.2, _a + '.minor.pad': 2.2})


def use(latin='Times New Roman', cjk='SimSun'):
    """套用样式。换字体：fs.use(latin='Arial', cjk='SimHei')。"""
    have = {f.name for f in font_manager.fontManager.ttflist}
    for name in (latin, cjk):
        if name not in have:
            warnings.warn(f'本机没有字体 {name}，图里会换成别的字体，必须告诉用户')
    mpl.rcParams.update(RC)
    mpl.rcParams.update({
        'font.family': [n for n in (latin, cjk) if n in have] or ['serif'],
        'mathtext.rm': latin, 'mathtext.it': latin + ':italic', 'mathtext.bf': latin + ':bold',
        'mathtext.sf': latin, 'mathtext.tt': cjk if cjk in have else latin,
        'axes.prop_cycle': mpl.cycler(color=COLORS)})
    if cjk in have: _patch_mathtext()                  # 没有这个中文字体时改了会死循环


def _patch_mathtext():
    """让带公式的文字里也能出汉字，并修正旧版 matplotlib 上标偏高。"""
    from matplotlib import _mathtext as M
    if getattr(M, '_figstyle', False):
        return
    try:
        old = M.UnicodeFonts._get_glyph

        def glyph(self, fontname, font_class, sym, *a, **k):
            if len(sym) == 1 and ord(sym) >= 0x2E80:
                fontname = 'tt'
            return old(self, fontname, font_class, sym, *a, **k)

        def xheight(self, font, size, dpi):
            return self.get_metrics(font, mpl.rcParams['mathtext.default'], 'x', size, dpi).iceberg

        M.UnicodeFonts._get_glyph = glyph
        M.TruetypeFonts.get_xheight = xheight
        M._figstyle = True
    except AttributeError:
        warnings.warn('这一版 matplotlib 不能自动处理公式里的汉字，看图时留意方框')


def panels(rows=1, cols=1, size=(7.2, 3.8), titles=None, join=False, ratios=None):
    """建图。size 是一个坐标框的宽和高（cm），不含刻度和文字。

    titles：各分图名称，自动排成“(a) 名称”，放在分图下方居中。
    join=True：上下几框共用横轴、贴在一起；ratios 给各框高度比。
    """
    fig, axs = plt.subplots(rows, cols, squeeze=False, sharex='col' if join else False)
    ratios = ratios or [1] * rows
    w, h = size
    fig._fs = dict(w=w * CM, h=[h * CM * r for r in ratios], titles=titles, join=join, axs=axs)
    _place(fig, [.6] * cols, [.5] * rows, (w * CM + 1.2) * cols, sum(fig._fs['h']) + rows)
    return fig, axs[0, 0] if rows * cols == 1 else (axs.ravel() if 1 in (rows, cols) else axs)


MARKERS = 'os^Dvph'                                    # 圆、方、三角、菱形……，和配色的次序对应


def _marker(ax, color):
    """按颜色在全文配色里的次序定形状，同一个对象各幅图一样；配色里没有的，取这幅图还没用过的。"""
    used, key = ax.__dict__.setdefault('_fs_marks', {}), mpl.colors.to_hex(color).upper()
    if key not in used:
        k = next((i for s in (COLORS, DEEP) for i, c in enumerate(s) if mpl.colors.to_hex(c).upper() == key), None)
        m = MARKERS[k % len(MARKERS)] if k is not None else None
        used[key] = m if m and m not in used.values() else next((q for q in MARKERS if q not in used.values()), 'o')
    return used[key]


def points(ax, x, y, yerr=None, color=None, marker=None, connect=False, label=None, **kw):
    """点数少的实验值：空心点，几组点形状不同。connect=True 用细直线连点。"""
    color = color or ax._get_lines.get_next_color()
    marker = marker or _marker(ax, color)
    ax.__dict__.setdefault('_fs_pts', set()).add((marker, mpl.colors.to_hex(color)))
    kw = dict(dict(ms=4.2, mfc='white', mew=1, lw=1 if connect else 0, capsize=1.8,
                   elinewidth=.8, zorder=4), **kw)
    return ax.errorbar(x, y, yerr=yerr, fmt=marker + ('-' if connect else ''),
                       color=color, label=label, **kw)


def raw(ax, x, y, color, **kw):
    """平滑曲线底下的原始采样点：浅色小点。"""
    return ax.plot(x, y, 'o', **dict(dict(ms=2.4, mew=0, color=tint(color, .5), zorder=1), **kw))


def line(ax, x, y, color=None, label=None, **kw):
    """密集采集的实验值、仿真值、拟合值：实线。"""
    color = color or ax._get_lines.get_next_color()
    return ax.plot(x, y, '-', color=color, label=label, **dict(dict(zorder=3), **kw))


def bars(ax, x, y, color=None, width=.55, yerr=None, labels=None, fmt=None):
    """渐变柱：顶端原色，向零线变浅到 35%，无边框。x 是柱的位置；color 可给一个或一组。"""
    x, y = np.asarray(x, float), np.asarray(y, float)
    color = color or COLORS[0]
    cs = [color] * len(x) if isinstance(color, str) else list(color)
    ax.bar(x, y, width, alpha=0)                       # 只用来定坐标范围
    for xi, yi, c in zip(x, y, cs):
        k = np.linspace(.35, 1, 256)[:, None, None]
        img = 1 - k * (1 - np.array(mpl.colors.to_rgb(c)))
        ax.imshow(img, extent=(xi - width / 2, xi + width / 2, 0, yi), origin='lower',
                  aspect='auto', interpolation='bilinear', zorder=2)
    ax.autoscale(True)
    ax.autoscale_view()
    done = getattr(ax, '_fs_bars', []) + [x.min() - width / 2, x.max() + width / 2]
    ax._fs_bars = done                                 # 分组柱多次调用时累计范围
    ax.set_xlim(min(done) - .4, max(done) + .4)        # 两侧留空，柱不贴边框
    e = 0 if yerr is None else np.asarray(yerr)
    tops = getattr(ax, '_fs_tops', [0]) + [np.max(y + e), np.min(y - e)]
    ax._fs_tops = tops                                 # 上下留空，柱和数字不贴边框
    lo, hi = min(tops), max(tops)
    ax.set_ylim(lo - .15 * (hi - lo) if lo < 0 else 0, hi + .15 * (hi - lo) if hi > 0 else 0)
    if yerr is not None:
        ax.errorbar(x, y, yerr=yerr, fmt='none', ecolor='#444444', elinewidth=.8, capsize=2, zorder=4)
    if fmt:
        up = np.zeros(len(x)) if yerr is None else np.broadcast_to(yerr, x.shape)
        for xi, yi, e in zip(x, y, up):
            ax.annotate(format(yi, fmt).replace('-', '−'), (xi, yi + (e if yi >= 0 else -e)),
                        xytext=(0, 2 if yi >= 0 else -2), textcoords='offset points',
                        ha='center', va='bottom' if yi >= 0 else 'top')
    if labels is not None:
        ax.set_xticks(x, labels)
        ax.xaxis.set_minor_locator(ticker.NullLocator())
        ax._fs_cat = True


def heat(ax, x, y, z, cmap, name=None, vmin=None, vmax=None, ticks=None):
    """热力图加色标。x、y 是格心坐标，z 的形状是 (len(y), len(x))，不插值。"""
    m = ax.pcolormesh(x, y, z, cmap=cmap, vmin=vmin, vmax=vmax, shading='nearest', rasterized=True)
    ax.set(xlim=(np.min(x), np.max(x)), ylim=(np.min(y), np.max(y)))
    w = ax.get_position().width * ax.figure.get_figwidth()
    c = ax.inset_axes([1 + .055 / w, 0, .075 / w, 1])
    bar = ax.figure.colorbar(m, cax=c, ticks=ticker.MaxNLocator(4, steps=[1, 2, 2.5, 5, 10]) if ticks is None else ticks)
    bar.outline.set_linewidth(.85)
    if name:
        c.set_title(name, fontsize=9.5, pad=4)
    return m


def tint(color, keep):
    """变浅：keep 是保留原色的比例。"""
    return tuple(1 - keep * (1 - np.array(mpl.colors.to_rgb(color))))


def _oklab(c):
    v = np.array(mpl.colors.to_rgb(c))
    v = np.where(v <= .04045, v / 12.92, ((v + .055) / 1.055) ** 2.4)
    v = np.cbrt(v @ np.array([[.4122, .2119, .0883], [.5363, .6807, .2817], [.0515, .1074, .6300]]))
    return v @ np.array([[.2105, 1.9780, .0259], [.7936, -2.4286, .7828], [-.0041, .4506, -.8087]]) * 100


def _lch(c):
    L, a, b = _oklab(c)
    return L, np.hypot(a, b), np.arctan2(b, a)


def _near(c, d):
    """c 和 d 像不像，越小越像。色相为主，深浅和浓淡为次。"""
    (L1, C1, h1), (L2, C2, h2) = _lch(c), _lch(d)
    if min(C1, C2) < 2.5:                              # 有一个是灰的：灰只和灰配
        return .5 * abs(L1 - L2) + 3 * abs(C1 - C2)
    return np.sqrt((22 * np.sin((h1 - h2) / 2)) ** 2 + (.35 * (L1 - L2)) ** 2 + (.35 * (C1 - C2)) ** 2)


def _apart(c, d):
    """两种颜色分不分得清。"""
    return np.linalg.norm(_oklab(c) - _oklab(d)) >= 7.5


def deep(c):
    """同色系加深。"""
    rgb = np.array(mpl.colors.to_rgb(c))
    for k in np.linspace(1, .5, 51):                   # 往深里调，到白底上看得清为止
        v = np.clip(rgb.mean() + (rgb - rgb.mean()) * 1.35, 0, 1) * k
        if _oklab(v)[0] <= min(66, _oklab(c)[0] - 8):
            break
    return mpl.colors.to_hex(v).upper()


def use_colors(colors):
    """定死全文的一套颜色。colors 写色号或色彩库里的名称，3～7 种。"""
    COLORS[:] = [LIB.get(c, c) for c in colors]
    DEEP[:] = [deep(c) for c in COLORS]
    mpl.rcParams['axes.prop_cycle'] = mpl.cycler(color=COLORS)
    return COLORS


def match(originals):
    """给每种原图颜色在色彩库里找最接近的；和前面选中的分不清，就换次接近的。"""
    got = []
    for c in originals:
        near = sorted(LIB, key=lambda k: _near(c, LIB[k]))
        k = next((k for k in near if all(_apart(LIB[k], LIB[g]) for g in got)), None)
        if k is None:
            raise ValueError('颜色太多，库里配不出互相分得清的一套')
        got.append(k)
        print(f'{c} → {k} {LIB[k]}')
    return [LIB[k] for k in got]


def image_colors(paths, n=7):
    """从原图里取主要颜色，按用得多少排。黑、白、灰不取；照片和热力图不适用。"""
    from PIL import Image
    count = {}
    for p in [paths] if isinstance(paths, (str, Path)) else paths:
        im = Image.open(p).convert('RGBA')
        im = Image.alpha_composite(Image.new('RGBA', im.size, 'white'), im).convert('RGB')
        im.thumbnail((1600, 1600), Image.NEAREST)
        a = np.asarray(im).reshape(-1, 3)
        a = a[np.ptp(a.astype(int), axis=1) > 25]
        v, k = np.unique(a // 6, axis=0, return_counts=True)
        for c, m in zip(v, k / max(len(a), 1)):
            count[tuple(c)] = count.get(tuple(c), 0) + m
    out = []
    for c, m in sorted(count.items(), key=lambda t: -t[1])[:400]:
        h = mpl.colors.to_hex(np.minimum(np.array(c) * 6 + 3, 255) / 255).upper()
        L, C, a = _lch(h)
        for g in out:                                  # 相近的、同色相的深浅变化算同一种
            d = abs((a - g[2] + np.pi) % (2 * np.pi) - np.pi)
            if not _apart(h, g[0]) or d < .2:
                g[1] += m
                break
        else:
            out.append([h, m, a])
    out = sorted((g for g in out if g[1] > .02), key=lambda g: -g[1])[:n]
    return [g[0] for g in out]


def check_colors(table):
    """查“对象和颜色”对照表，如 {'甲': '#6AA1B2'}：太艳的、两个对象颜色分不清的。"""
    out, items = [], list(table.items())
    for i, (k, c) in enumerate(items):
        _, sat, val = mpl.colors.rgb_to_hsv(mpl.colors.to_rgb(c))
        if sat > .9 and val > .9:
            out.append(f'太艳：{k} {c}')
        out += [f'分不清：{k} {c} 和 {q} {d}' for q, d in items[i + 1:] if not _apart(c, d)]
    print('；'.join(out) or '颜色检查通过')
    return out


def ramp(color, light=.15):
    """由一种颜色生成由浅到深的单色色带。"""
    c = np.array(mpl.colors.to_rgb(color))
    return mpl.colors.LinearSegmentedColormap.from_list('ramp', [tint(color, light), tint(color, .55), c], N=1024)


def _num(v, _=None):
    return '0' if abs(v) < 1e-12 else f'{v:.10g}'.replace('-', '−')


def _ticks(ax):
    for a in (ax.xaxis, ax.yaxis):
        if a.get_scale() != 'linear':
            continue
        if type(a.get_major_formatter()) is ticker.ScalarFormatter:
            a.set_major_formatter(ticker.FuncFormatter(_num))
        if type(a.get_major_locator()) is ticker.AutoLocator:
            n = 3 if a is ax.xaxis and _narrow(ax) else 5
            a.set_major_locator(ticker.MaxNLocator(n, steps=[1, 2, 2.5, 5, 10], min_n_ticks=3))
        lo, hi = sorted(a.get_view_interval())
        e = (hi - lo) * 1e-6
        n = sum(lo - e <= t <= hi + e for t in a.get_majorticklocs())
        cat = getattr(ax, '_fs_cat', False) and a is ax.xaxis
        a.set_minor_locator(ticker.NullLocator() if n > 5 or n < 2 or cat else ticker.AutoMinorLocator(2))


def _narrow(ax):
    return ax.get_position().width * ax.figure.get_figwidth() / CM < 4.5


def _tick_problems(ax):
    """刻度不整齐或太密。间隔不相等的当作标在实测取值上，不查。"""
    out = []
    for a in (ax.xaxis, ax.yaxis):
        if a.get_scale() != 'linear' or (getattr(ax, '_fs_cat', False) and a is ax.xaxis):
            continue
        lo, hi = sorted(a.get_view_interval())
        e = (hi - lo) * 1e-6
        t = np.array(sorted(v for v in a.get_majorticklocs() if lo - e <= v <= hi + e))
        if len(t) < 2:
            continue
        name = a.get_label_text() or ('横轴' if a is ax.xaxis else '纵轴或色标')
        step = np.diff(t)
        if len(t) > 2 and np.allclose(step, step[0], rtol=1e-3):
            d = float(step[0])
            m = d / 10 ** np.floor(np.log10(d) + 1e-9)
            ok = [1, 2, 2.5, 5, 10]
            whole = d >= 1 and any(k in name for k in ('时间', '角', '°', '/ h', '/ min', '/ s'))
            if not (np.isclose(m, ok, rtol=1e-3).any()
                    or whole and np.isclose(d, [3, 4, 6, 12, 15, 30, 45, 60, 90, 120, 180]).any()):
                out.append(f'刻度不整齐：{name}，每格 {_num(d)}')
        if len(t) > (5 if a is ax.xaxis and _narrow(ax) else 6):
            out.append(f'刻度太密：{name}，{len(t)} 个数')
    return out


def _place(fig, left, bottom, W, H):
    s = fig._fs
    fig.set_size_inches(W, H)
    for r, row in enumerate(s['axs']):
        for c, ax in enumerate(row):
            ax.set_position([left[c] / W, bottom[r] / H, s['w'] / W, s['h'][r] / H])


def _layout(fig):
    """按文字的实际大小排版：坐标框尺寸不变，左右留白对称，上下裁到刚好。"""
    s, pad, gap = fig._fs, .03, .14
    axs, (R, C) = s['axs'], s['axs'].shape
    if s['join']:
        for ax in axs[:-1].ravel():
            ax.tick_params(axis='x', which='both', bottom=False, labelbottom=False)
            ax.set_xlabel('')
        fig.align_ylabels(list(axs[:, 0]))
    fig.canvas.draw()
    ren, d = fig.canvas.get_renderer(), fig.dpi
    ext = np.zeros((R, C, 4))                          # 左、右、下、上的外伸量
    for r in range(R):
        for c in range(C):
            b, f = axs[r, c].get_tightbbox(ren), axs[r, c].get_window_extent(ren)
            ext[r, c] = [(f.x0 - b.x0) / d, (b.x1 - f.x1) / d, (f.y0 - b.y0) / d, (b.y1 - f.y1) / d]
    L, Rt = ext[:, :, 0].max(0), ext[:, :, 1].max(0)
    side = max(L[0], Rt[-1]) + pad
    left = [side]
    for c in range(1, C):
        left.append(left[-1] + s['w'] + Rt[c - 1] + L[c] + gap)
    W = left[-1] + s['w'] + side
    cap = .125 + .16 if s['titles'] else 0             # 间隔 9 pt，加一行字
    bottom, y = [0] * R, pad
    for r in range(R - 1, -1, -1):
        if s['join'] and r < R - 1:
            bottom[r] = bottom[r + 1] + s['h'][r + 1]
            y = bottom[r] + s['h'][r]
        else:
            bottom[r] = y + cap + ext[r, :, 2].max()
            y = bottom[r] + s['h'][r] + ext[r, :, 3].max() + (gap if r else 0)
    H = bottom[0] + s['h'][0] + ext[0, :, 3].max() + pad
    _place(fig, left, bottom, W, H)
    if s['titles']:
        for i, t in enumerate(s['titles']):
            r, c = divmod(i, C)
            fig.text((left[c] + s['w'] / 2) / W, (bottom[r] - ext[r, :, 2].max() - cap) / H,
                     f'({chr(97 + i)}) {t}', ha='center', va='bottom', fontsize=9.5)
    s['titles'] = None


def _check(fig, name):
    """能自动查的毛病：文字相叠、字太小、图例压数据、图太宽。"""
    fig.canvas.draw()
    ren, out, boxes = fig.canvas.get_renderer(), [], []
    hidden = set()                                     # 坐标范围以外的刻度数字不会画出来
    for ax in fig.findobj(mpl.axes.Axes):
        for a in (ax.xaxis, ax.yaxis):
            lo, hi = sorted(a.get_view_interval())
            e = (hi - lo) * 1e-6
            for k in a.get_major_ticks() + a.get_minor_ticks():
                if not lo - e <= k.get_loc() <= hi + e:
                    hidden |= {k.label1, k.label2}
    for t in fig.findobj(mpl.text.Text):
        if t not in hidden and t.get_visible() and t.get_text().strip():
            b = t.get_window_extent(ren)
            if b.width > 1 and fig.bbox.overlaps(b):
                boxes.append((t, b))
                if t.get_fontsize() < 8.5:
                    out.append(f'字号小于 8.5 pt：{t.get_text()}')
    for i, (t, a) in enumerate(boxes):
        for u, b in boxes[i + 1:]:
            w = min(a.x1, b.x1) - max(a.x0, b.x0)
            h = min(a.y1, b.y1) - max(a.y0, b.y0)
            if w > 1.5 and h > .25 * min(a.height, b.height):
                out.append(f'文字相叠：{t.get_text()} 和 {u.get_text()}')
    for ax in fig.axes:
        pts = getattr(ax, '_fs_pts', set())
        if len({m for m, _ in pts}) < len(pts):
            out.append('推荐：几组散点换用不同的形状')
        lg = ax.get_legend()
        if lg:
            box = lg.get_window_extent(ren)
            for ln in ax.lines:
                p = ln.get_transform().transform(np.column_stack(
                    [np.asarray(ln.get_xdata(), float), np.asarray(ln.get_ydata(), float)]))
                p = p[np.isfinite(p).all(1)]
                if len(p) > 1 and ln.get_linestyle() not in ('None', '', ' '):
                    p = np.concatenate([p[:-1] + (p[1:] - p[:-1]) * k for k in np.linspace(0, 1, 20)])
                if len(p) and box.count_contains(p):
                    out.append('图例压住了数据')
                    break
    for ax in fig._fs['axs'].ravel():
        for a in [ax, *ax.child_axes]:
            out += _tick_problems(a)
    if fig.get_figwidth() / CM > 16:
        out.append(f'图宽 {fig.get_figwidth() / CM:.1f} cm，超过 A4 版心')
    w, h = fig.get_size_inches() / CM
    print(f'{name}：{w:.1f} × {h:.1f} cm', '；'.join(dict.fromkeys(out)) or '自动检查通过')
    return out


def save(fig, name, formats=('png', 'svg'), dpi=600):
    """排版、检查、导出。图按打印的实际大小导出，放进文档时不再缩放。"""
    gate.need(name)
    fig.set_dpi(300)
    for ax in fig._fs['axs'].ravel():
        _ticks(ax)
        for a in ax.child_axes:                        # 色标、插图也用同样的数字写法
            _ticks(a)
            a.minorticks_off()
    _layout(fig)
    problems = _check(fig, name)
    Path(name).parent.mkdir(parents=True, exist_ok=True)
    for f in formats:
        fig.savefig(f'{name}.{f}', dpi=dpi, facecolor='white')
    plt.close(fig)
    return problems


use()
use_colors(COLORS)
