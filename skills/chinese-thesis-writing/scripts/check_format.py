# -*- coding: utf-8 -*-
"""查学位论文或普通报告 Word 稿的格式，只报告，不改稿。

用法：  python check_format.py 论文.docx
        python check_format.py 论文.docx -o 报告.md      指定报告放哪里
        python check_format.py 报告.docx --report       不是学位论文，用的是自带的通用版式
        python check_format.py 论文.docx --all           每一处都列出来（默认每条最多列 8 处）

依据：学位论文通用规范、推荐规范（西安交通大学，硕士）。
照用户自己的模板排的，加 --basic，只查换了模板也成立的几样，版面拿模板逐项对。只用 Python 自带的库，3.8 以上都能跑。
"""
import argparse, collections, difflib, itertools, os, posixpath, re, struct, sys, zipfile
import xml.etree.ElementTree as ET

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
V = '{urn:schemas-microsoft-com:vml}'
O = '{urn:schemas-microsoft-com:office:office}'
HAN = '\u3400-\u9fff'
OBJ, NOTE, MASK = '\ue000', '\ue001', '\ue002'      # 图或公式、脚注序号、占位文字，在文字里各占一个位置
MUST, REC, LOOK = '要改', '推荐', '看一眼'
ABSTRACT = 0  # 中文摘要定好的字数，0 是按学校的规定
REPORT = False                                      # 查的是普通报告
BASIC = False                                       # 版面照用户的模板，只查换了模板也成立的几样
ANY_TEMPLATE = set('''变量用斜体 化学式的数字用下标 带编号的符号用下标 上标和下标 不拆行的空格 汉字与英文、数字之间 中文里的标点 不连着敲空行 不用空格排位置 像标题却没用标题样式
公式的编号 没有图题的图 没有表题的表 图片清晰度 不超出左右页边距 提到的都存在 每个图、表都提到 用交叉引用 数值和单位之间 单位写法统一 英文缩写
文献编号 引用和文献表对得上 文献号用交叉引用 编号按出现先后 目录与标题一致 目录页码 交叉引用没有坏 批注和修订 占位文字和提示框 隐藏文字和底色 文字颜色 混进来的字体'''.split())
ONLY_THESIS = set('''编排顺序 每部分另起一页 从奇数页开始 奇偶页页眉分开 页眉文字 页眉样式 页码位置 页码编号 题名页、答辩委员会页 声明页
不加粗 四级标题尽量不用 两个字的标题 公式编辑工具 文献数量 中文题名 英文题名 题名一致 日期 图表不跨节'''.split())
SONG = {'宋体', 'simsun', '新宋体', 'nsimsun'}


def local(e): return e.tag.rsplit('}', 1)[-1]
def bare_name(k): return k.rsplit('}', 1)[-1]
def at(e, k, d=None): return d if e is None else e.get(W + k, d)
def on(e): return e is not None and at(e, 'val', '1') not in ('0', 'false', 'off')
def nospace(s): return re.sub(r'\s', '', s)
def han(s): return re.findall('[%s]' % HAN, s)
def pt(x): return ('%.2f' % x).rstrip('0').rstrip('.')
def cm(twips): return twips / 567.0
def num(x, d=0):
    try: return int(float(x))
    except (TypeError, ValueError): return d

SIZES = {44: '二号', 36: '小二', 32: '三号', 30: '小三', 28: '四号', 24: '小四', 21: '五号', 18: '小五', 15: '六号', 13: '小六', 11: '七号'}
JC = {'center': '居中', 'left': '左对齐', 'start': '左对齐', 'right': '右对齐', 'end': '右对齐', 'both': '两端对齐', 'distribute': '分散对齐'}
def size_name(half): return '%s（%s 磅）' % (SIZES[half], pt(half / 2)) if half in SIZES else pt(half / 2) + ' 磅'


# ====================================================================== 读 Word
class Para(object):
    pass


class Doc(object):
    """把 docx 读成一段一段的文字，每个字都带上最后生效的格式。"""
    def __init__(self, path):
        self.z = zipfile.ZipFile(path)
        self.names = set(self.z.namelist())
        self.root = self.xml('word/document.xml')
        if self.root is None: raise ValueError('不是 Word 文档')
        self.body = self.root.find(W + 'body')
        self.rels = self.load_rels('word/document.xml')
        self.settings = self.xml('word/settings.xml')
        self.load_theme(); self.load_styles(); self.load_numbering()
        self.counters = collections.defaultdict(dict)
        self.fresh()
        self.walk(self.body, None)
        last = self.body.find(W + 'sectPr')
        if last is not None: self.sections.append(last)
        self.section_refs()

    def fresh(self):
        self.paras, self.tables, self.sections, self.blocks, self.boxes, self._fields = [], [], [], [], [], []
        self.revisions = collections.Counter()

    def xml(self, name):
        return ET.fromstring(self.z.read(name)) if name in self.names else None

    def load_rels(self, part):
        folder, f = posixpath.split(part)
        x = self.xml('%s/_rels/%s.rels' % (folder, f)); out = {}
        for r in (x if x is not None else []):
            t = r.get('Target', '')
            if r.get('TargetMode') != 'External':
                t = t.lstrip('/') if t.startswith('/') else posixpath.normpath(posixpath.join(folder, t))
            out[r.get('Id')] = t
        return out

    def load_theme(self):
        self.theme = {}
        name = next((n for n in sorted(self.names) if re.match(r'word/theme/theme\d*\.xml$', n)), None)
        if not name: return
        x = self.xml(name)
        for kind in ('major', 'minor'):
            f = x.find('.//' + A + kind + 'Font')
            if f is None: continue
            lat, ea = f.find(A + 'latin'), f.find(A + 'ea')
            hans = next((e.get('typeface') for e in f.findall(A + 'font') if e.get('script') == 'Hans'), '')
            self.theme[kind + 'HAnsi'] = self.theme[kind + 'Ascii'] = lat.get('typeface') if lat is not None else ''
            self.theme[kind + 'EastAsia'] = (ea.get('typeface') if ea is not None else '') or hans

    def load_styles(self):
        self.styles, self.default_p, self.def_p, self.def_r = {}, None, {}, {}
        self._pc, self._rc = {}, {}
        x = self.xml('word/styles.xml')
        if x is None: return
        dd = x.find(W + 'docDefaults')
        if dd is not None:
            self.def_r = self.rprops(dd.find(W + 'rPrDefault/' + W + 'rPr'))
            self.def_p = self.pprops(dd.find(W + 'pPrDefault/' + W + 'pPr'))
        for s in x.findall(W + 'style'):
            sid = at(s, 'styleId')
            self.styles[sid] = dict(name=at(s.find(W + 'name'), 'val', ''), based=at(s.find(W + 'basedOn'), 'val'),
                                    p=s.find(W + 'pPr'), r=s.find(W + 'rPr'), el=s)
            if at(s, 'type') == 'paragraph' and at(s, 'default') in ('1', 'true'): self.default_p = sid

    def chain(self, sid):
        out = []
        while sid in self.styles and sid not in out:
            out.append(sid); sid = self.styles[sid]['based']
        return out[::-1]

    def rprops(self, r):
        o = {}
        for e in (r if r is not None else []):
            t = local(e)
            if t == 'rFonts':
                for k, v in e.attrib.items():
                    k = bare_name(k)
                    if k in ('asciiTheme', 'hAnsiTheme', 'eastAsiaTheme'):
                        if self.theme.get(v): o[k[:-5]] = self.theme[v]
                    elif not e.get(W + k + 'Theme'): o[k] = v
            elif t in ('b', 'i', 'vanish'): o[t] = on(e)
            elif t == 'sz': o['sz'] = num(at(e, 'val'), 21)
            elif t == 'color': o['color'] = 'auto' if at(e, 'themeColor') in ('text1', 'dark1') else at(e, 'val', 'auto')
            elif t == 'vertAlign': o['va'] = None if at(e, 'val') == 'baseline' else at(e, 'val')
            elif t == 'highlight': o['hl'] = at(e, 'val')
            elif t == 'shd' and (at(e, 'fill') or 'auto').lower() not in ('auto', 'ffffff'): o['hl'] = at(e, 'fill')
        return o

    def pprops(self, p):
        o = {}
        for e in (p if p is not None else []):
            t = local(e)
            if t == 'spacing':
                for k in ('before', 'after', 'beforeLines', 'afterLines', 'line', 'lineRule'):
                    if at(e, k) is not None: o[k] = at(e, k)
                if at(e, 'line') is not None and at(e, 'lineRule') is None: o['lineRule'] = 'auto'
            elif t == 'ind':
                for k, v in e.attrib.items():
                    k = bare_name(k); o[{'start': 'left', 'end': 'right', 'startChars': 'leftChars'}.get(k, k)] = v
            elif t == 'jc': o['jc'] = at(e, 'val')
            elif t == 'outlineLvl': o['outline'] = num(at(e, 'val'), 9)
            elif t in ('keepNext', 'pageBreakBefore', 'widowControl', 'snapToGrid', 'autoSpaceDE', 'autoSpaceDN'): o[t] = on(e)
            elif t == 'numPr':
                i, n = e.find(W + 'ilvl'), e.find(W + 'numId')
                if i is not None: o['ilvl'] = num(at(i, 'val'))
                if n is not None: o['numId'] = at(n, 'val')
                o['_num'] = True
            elif t == 'tabs': o['tabs'] = [(at(x, 'val'), num(at(x, 'pos'))) for x in e]
            elif t == 'pBdr': o['pBdr'] = {local(x): (at(x, 'val'), num(at(x, 'sz')), num(at(x, 'space'))) for x in e}
            elif t == 'framePr': o['frame'] = at(e, 'xAlign', '')
        return o

    def merge_p(self, base, new):
        """新的一层盖在旧的上面。带编号的一层，先盖上编号自己的缩进。"""
        o = dict(base)
        if new.get('_num'):
            o.update({k: new[k] for k in ('ilvl', 'numId') if k in new})
            for k, v in o.pop('_from_num', {}).items():      # 换了编号或去掉编号，原编号带来的缩进也跟着去掉
                if o.get(k) == v: o.pop(k)
            lv = self.level(o.get('numId'), o.get('ilvl', 0))
            if lv: self.lay(o, lv['p']); o['_from_num'] = {k: v for k, v in lv['p'].items() if k in ('left', 'hanging', 'firstLine')}
        self.lay(o, new)
        return o

    @staticmethod
    def lay(o, new):
        for a, b in (('firstLine', 'hanging'), ('firstLineChars', 'hangingChars'), ('hanging', 'firstLine'), ('hangingChars', 'firstLineChars')):
            if a in new and b not in new: o.pop(b, None)      # 两个写的是同一件事，后写的算数
        if num(new.get('firstLine')) or num(new.get('firstLineChars')): o.pop('hanging', None); o.pop('hangingChars', None)
        if num(new.get('hanging')) or num(new.get('hangingChars')): o.pop('firstLine', None); o.pop('firstLineChars', None)
        gone = {p for v, p in new.get('tabs', []) if v == 'clear'}
        tabs = [t for t in o.get('tabs', []) if t[1] not in gone] + [t for t in new.get('tabs', []) if t[0] != 'clear']
        o.update(new)
        if tabs or 'tabs' in new: o['tabs'] = tabs

    def style_p(self, sid):
        if sid not in self._pc:
            o = dict(self.def_p)
            for s in self.chain(sid): o = self.merge_p(o, self.pprops(self.styles[s]['p']))
            self._pc[sid] = o
        return self._pc[sid]

    def style_r(self, sid, with_default=True):
        k = (sid, with_default)
        if k not in self._rc:
            o = dict(self.def_r) if with_default else {}
            for s in self.chain(sid): o.update(self.rprops(self.styles[s]['r']))
            self._rc[k] = o
        return self._rc[k]

    def load_numbering(self):
        self.abs, self.nums = {}, {}
        x = self.xml('word/numbering.xml')
        if x is None: return
        for a in x.findall(W + 'abstractNum'):
            self.abs[at(a, 'abstractNumId')] = {num(at(l, 'ilvl')): dict(
                fmt=at(l.find(W + 'numFmt'), 'val', 'decimal'), text=at(l.find(W + 'lvlText'), 'val', ''),
                suff=at(l.find(W + 'suff'), 'val', 'tab'), start=num(at(l.find(W + 'start'), 'val'), 1),
                lgl=on(l.find(W + 'isLgl')), p=self.pprops(l.find(W + 'pPr'))) for l in a.findall(W + 'lvl')}
        for n in x.findall(W + 'num'): self.nums[at(n, 'numId')] = at(n.find(W + 'abstractNumId'), 'val')

    def level(self, nid, lvl): return self.abs.get(self.nums.get(nid), {}).get(lvl)

    def label(self, o):
        """自动编号显示出来是什么，后面跟的是空格、制表位还是什么都没有。"""
        nid, i = o.get('numId'), o.get('ilvl', 0); lv = self.level(nid, i)
        if nid in (None, '0') or not lv: return '', ''
        c = self.counters[self.nums[nid]]
        c[i] = c.get(i, lv['start'] - 1) + 1
        for k in [k for k in c if k > i]: del c[k]
        def show(m):
            k = int(m.group(1)) - 1; l2 = self.level(nid, k) or lv; v = c.get(k, l2['start'])
            f = 'decimal' if lv['lgl'] else l2['fmt']
            if f == 'upperLetter': return chr(64 + v)
            if f == 'lowerLetter': return chr(96 + v)
            if f == 'bullet': return ''
            return '一二三四五六七八九十'[v - 1] if f.startswith('chinese') and 0 < v <= 10 else str(v)
        return re.sub(r'%(\d)', show, lv['text']), {'space': ' ', 'nothing': ''}.get(lv['suff'], '\t')

    # ---- 一段一段走
    def walk(self, node, cell):
        for e in node:
            t = local(e)
            if t == 'p': self.add_para(e, cell)
            elif t == 'tbl': self.add_table(e, cell)
            elif t == 'sdt' and e.find(W + 'sdtContent') is not None: self.walk(e.find(W + 'sdtContent'), cell)
            elif t in ('ins', 'moveTo', 'customXml', 'smartTag'): self.walk(e, cell)

    def add_table(self, e, cell):
        T = dict(el=e, paras=[], rows=[], sec=len(self.sections), at=len(self.paras))
        self.tables.append(T)
        if cell is None: self.blocks.append(('t', T))
        trs = [x for c in e for x in ([c] if c.tag == W + 'tr' else c.iter(W + 'tr') if c.tag == W + 'sdt' else [])]
        for ri, tr in enumerate(trs):
            row = []
            for ci, tc in enumerate(tr.findall(W + 'tc')):
                C = dict(el=tc, table=T, r=ri, c=ci, paras=[]); row.append(C); self.walk(tc, C)
            T['rows'].append(dict(el=tr, cells=row))

    def add_para(self, e, cell):
        P = Para(); P.el, P.cell, P.sec, P.i = e, cell, len(self.sections), len(self.paras)
        ppr = e.find(W + 'pPr')
        P.sid = at(ppr.find(W + 'pStyle') if ppr is not None else None, 'val') or self.default_p
        P.style = self.styles.get(P.sid, {}).get('name', '')
        P.p = self.merge_p(self.style_p(P.sid), self.pprops(ppr))
        P.r0 = self.style_r(P.sid)
        P.mark_r = dict(P.r0, **self.rprops(ppr.find(W + 'rPr') if ppr is not None else None))
        P.chars, P.fmt, P.fld, P.objs, P.page_break = [], [], [], [], False
        P.has_sect = ppr is not None and ppr.find(W + 'sectPr') is not None
        self.runs(e, P, {})
        P.text = ''.join(P.chars); P.t = P.text.strip()
        P.masked = re.sub(r'【[^】]*】', lambda m: MASK * len(m.group()), P.text)
        P.label, P.suff = self.label(P.p)
        self.paras.append(P)
        if cell is None: self.blocks.append(('p', P))
        else: cell['paras'].append(P); cell['table']['paras'].append(P)
        if P.has_sect: self.sections.append(ppr.find(W + 'sectPr'))

    def put(self, P, s, f):
        code = next((c for c in reversed(self._fields) if c['stage'] == 'res'), None)
        for ch in s:
            if ch in '\u200b\u200c\u200d\u2060\ufeff': continue      # 防断行的零宽字符，看不见，不参加比对
            P.chars.append(ch); P.fmt.append(f); P.fld.append(code)

    def runs(self, node, P, extra):
        for e in node:
            t = local(e)
            if t == 'r': self.run(e, P, extra)
            elif t in ('del', 'moveFrom'): self.revisions['删除' if t == 'del' else '移动'] += 1
            elif t in ('ins', 'moveTo'): self.revisions['插入'] += t == 'ins'; self.runs(e, P, extra)
            elif t == 'hyperlink': self.runs(e, P, dict(extra, link=at(e, 'anchor')))
            elif t in ('smartTag', 'customXml', 'dir', 'bdo'): self.runs(e, P, extra)
            elif t == 'sdt' and e.find(W + 'sdtContent') is not None: self.runs(e.find(W + 'sdtContent'), P, extra)
            elif t == 'fldSimple':
                self._fields.append(dict(code=at(e, 'instr', ''), stage='res')); self.runs(e, P, extra); self._fields.pop()
            elif t in ('oMath', 'oMathPara'):
                P.objs.append(dict(kind='omml', w=0, h=0)); self.put(P, OBJ, dict(P.r0))

    def run(self, e, P, extra):
        rp = e.find(W + 'rPr'); f = dict(P.r0)
        if rp is not None:
            rs = at(rp.find(W + 'rStyle'), 'val')
            if rs: f.update(self.style_r(rs, False))
            f.update(self.rprops(rp))
        f.update(extra)
        for c in e:
            t = local(c)
            if t == 'AlternateContent':
                ch = c.find(MC + 'Choice')
                if ch is None or not len(ch): continue
                c = ch[0]; t = local(c)
            if t == 't': self.put(P, c.text or '', f)
            elif t == 'tab': self.put(P, '\t', f)
            elif t == 'noBreakHyphen': self.put(P, '-', f)
            elif t in ('br', 'cr'):
                if at(c, 'type') == 'page': P.page_break = True
                else: self.put(P, '\n', f)
            elif t == 'sym': self.put(P, '□', dict(f, sym=True))
            elif t in ('footnoteReference', 'endnoteReference'): self.put(P, NOTE, f)
            elif t == 'fldChar':
                k = at(c, 'fldCharType')
                if k == 'begin': self._fields.append(dict(code='', stage='code'))
                elif self._fields and k == 'separate': self._fields[-1]['stage'] = 'res'
                elif self._fields and k == 'end': self._fields.pop()
            elif t == 'instrText' and self._fields: self._fields[-1]['code'] += c.text or ''
            elif t in ('drawing', 'object', 'pict'): self.obj(c, t, P, f)

    def obj(self, c, t, P, f):
        for b in c.iter(W + 'txbxContent'):
            s = ''.join(x.text or '' for x in b.iter(W + 't'))
            if s: self.boxes.append((P, s))
        ole = next(c.iter(O + 'OLEObject'), None); o = dict(kind=None, w=0, h=0, float=False)
        blip, img = next(c.iter(A + 'blip'), None), next(c.iter(V + 'imagedata'), None)
        if ole is not None:
            o['prog'] = ole.get('ProgID') or ''
            o['kind'] = 'eq' if o['prog'].startswith('Equation') else 'pic'
        elif blip is not None or img is not None:
            o['kind'] = 'pic'; o['file'] = self.rels.get(blip.get(R + 'embed') if blip is not None else img.get(R + 'id'))
        elif any(local(y) in ('chart', 'relIds') for y in c.iter()): o['kind'] = 'pic'
        if o['kind'] is None: return
        if t == 'drawing':
            x = c.find(WP + 'anchor'); o['float'] = x is not None
            ext = (x if x is not None else c.find(WP + 'inline')).find(WP + 'extent')
            if ext is not None: o['w'], o['h'] = num(ext.get('cx')) / 360000.0, num(ext.get('cy')) / 360000.0
        else:
            s = next((y.get('style') for y in c.iter() if y.get('style')), '')
            o['float'] = 'position:absolute' in s
            for k, n in (('w', 'width'), ('h', 'height')):
                m = re.search(r'(?:^|;)\s*%s:([\d.]+)(pt|in|cm)' % n, s)
                if m: o[k] = float(m.group(1)) * {'pt': 2.54 / 72, 'in': 2.54, 'cm': 1}[m.group(2)]
        P.objs.append(o); self.put(P, OBJ, f)

    # ---- 分节、页眉页脚
    def section_refs(self):
        self.sec, prev, self._parts = [], {}, {}
        for s in self.sections:
            d = dict(prev)
            for e in s:
                if local(e) in ('headerReference', 'footerReference'): d[local(e)[:6], at(e, 'type')] = self.rels.get(e.get(R + 'id'))
            sz, mar, ty, pn, gr = (s.find(W + k) for k in ('pgSz', 'pgMar', 'type', 'pgNumType', 'docGrid'))
            self.sec.append(dict(refs=d, w=num(at(sz, 'w')), h=num(at(sz, 'h')), land=at(sz, 'orient') == 'landscape',
                                 mar={k: num(at(mar, k)) for k in ('top', 'bottom', 'left', 'right', 'header', 'footer', 'gutter')},
                                 type=at(ty, 'val', 'nextPage'), fmt=at(pn, 'fmt', 'decimal'), start=at(pn, 'start'),
                                 grid=at(gr, 'type'), fn=s.find(W + 'footnotePr')))
            prev = d

    def hf(self, name):
        """页眉、页脚或脚注文件里的段落。"""
        if name is None or name not in self.names: return []
        if name not in self._parts:
            sub = Doc.__new__(Doc); sub.__dict__.update(self.__dict__); sub.fresh(); sub.rels = self.load_rels(name)
            x = self.xml(name)
            for y in (x if local(x) == 'footnotes' else [x]): sub.walk(y, None)
            self._parts[name] = sub.paras
        return self._parts[name]


# ---- 常用的量
def lead(P, k):
    """段前或段后，单位 1/20 磅。写成“行”的按 1 行 12 磅算。"""
    lines = num(P.p.get(k + 'Lines'))
    return round(lines * 2.4) if lines else num(P.p.get(k))

def body_size(P):
    """这一段大多数字的字号（半磅）。"""
    c = collections.Counter(f.get('sz', 20) for ch, f in zip(P.chars, P.fmt) if not ch.isspace() and ch != OBJ and not f.get('va'))
    return c.most_common(1)[0][0] if c else None

def first_line(P):
    """首行缩进几个字，悬挂缩进是负数。"""
    one = (body_size(P) or P.mark_r.get('sz', 24)) * 10.0
    if num(P.p.get('hangingChars')): return -num(P.p['hangingChars']) / 100.0
    if num(P.p.get('hanging')): return -num(P.p['hanging']) / one
    if num(P.p.get('firstLineChars')): return num(P.p['firstLineChars']) / 100.0
    return num(P.p.get('firstLine')) / one

def left_ind(P):
    one = (body_size(P) or P.mark_r.get('sz', 24)) * 10.0
    return num(P.p['leftChars']) / 100.0 * one if num(P.p.get('leftChars')) else num(P.p.get('left'))

def line_of(P): return P.p.get('lineRule', 'auto'), num(P.p.get('line'), 240)
def line_say(P):
    r, v = line_of(P)
    return '%s 倍行距' % pt(v / 240.0) if r == 'auto' else ('固定值 ' if r == 'exact' else '最小值 ') + pt(v / 20.0) + ' 磅'

def char_font(ch, f):
    """这个字符在 Word 里实际用哪个字体。"""
    o = ord(ch)
    if 0x2e80 <= o <= 0x9fff or 0xf900 <= o <= 0xfaff or 0xfe30 <= o <= 0xffef: return f.get('eastAsia', '')
    if o < 0x80: return f.get('ascii', '')
    if f.get('hint') == 'eastAsia' and (0x2000 <= o <= 0x2bff or ch in '×·°±÷§¨'): return f.get('eastAsia', '')
    return f.get('hAnsi', f.get('ascii', ''))
def is_song(n): return (n or '').lower() in SONG
def is_tnr(n): return (n or '').lower() == 'times new roman'

WIDE = '[\u2e80-\u9fff\uff00-\uffef\u2014\u2018-\u201d\u2026]'
def words(s):
    """字数，算法同 Word 的“字数”：一个汉字或全角标点算一个，一串英文或数字算一个。"""
    s = s.replace(OBJ, '').replace(NOTE, '')
    return len(re.findall(WIDE, s)) + len(re.sub(WIDE, ' ', s).split())


# ====================================================================== 记下问题
class Report(object):
    def __init__(self): self.items, self.done, self.info = collections.OrderedDict(), [], []
    def rule(self, cat, name, spec, level=MUST):
        x = Rule(self, cat, name, spec, level)
        if REPORT and name in ONLY_THESIS or BASIC and name not in ANY_TEMPLATE or not BASIC and name == '混进来的字体': x.off = True
        elif (cat, name) not in self.done: self.done.append((cat, name))
        return x

class Rule(object):
    off = False
    def __init__(self, rep, cat, name, spec, level): self.rep, self.cat, self.name, self.spec, self.level = rep, cat, name, spec, level
    def hit(self, where, now, level=None):
        if self.off: return
        self.rep.items.setdefault((level or self.level, self.cat, self.name), dict(spec=self.spec, hits=[]))['hits'].append((where, now))

def quote(P, a=None, b=None, n=9):
    """引一小段原文，好让人找到地方。"""
    if a is None:
        s = P.t.replace(OBJ, '').replace('\t', ' ').replace('\n', ' ')
        return '“%s”' % (s[:16] + ('…' if len(s) > 16 else ''))
    s = P.text; i, j = max(0, a - n), min(len(s), b + n)
    return '“%s%s%s”' % ('…' if i else '', s[i:j].replace(OBJ, '□').replace(NOTE, '').replace('\t', ' '), '…' if j < len(s) else '')


# ====================================================================== 认出每一段是什么
PART_NAMES = {'摘要': ('abs_cn', '中文摘要'), 'ABSTRACT': ('abs_en', '英文摘要'), '目录': ('toc_cn', '中文目录'), 'CONTENTS': ('toc_en', '英文目录'),
              '主要符号表': ('symbols', '主要符号表'), '致谢': ('ack', '致谢'), '参考文献': ('refs', '参考文献'),
              '攻读学位期间取得的研究成果': ('achieve', '研究成果'), '答辩委员会会议决议': ('decision', '会议决议'),
              '答辩委员会决议': ('decision', '会议决议'), '常规评阅人名单': ('reviewers', '评阅人名单')}
ORDER = ['title_cn', 'title_en', 'committee', 'abs_cn', 'abs_en', 'toc_cn', 'toc_en', 'symbols', 'chapter', 'ack', 'refs', 'appendix', 'achieve', 'decision', 'reviewers', 'declare']
ZH = {'title_cn': '中文题名页', 'title_en': '英文题名页', 'committee': '答辩委员会页', 'chapter': '正文', 'appendix': '附录', 'declare': '声明'}
ZH.update(PART_NAMES.values())
FRONT = ('abs_cn', 'abs_en', 'toc_cn', 'toc_en', 'symbols')
CAP = re.compile(r'^\s*(图|表)(\s*)(\d+)(\s*[-–—‑.．]\s*)(\d+)(?!\s*[节章])')
EQNO = re.compile(r'([（(])\s*(\d+)\s*[-–—‑.]\s*(\d+)\s*([)）])\s*$')
def by_order():
    """普通报告的图、表、公式从头连着编号，也认“图2-5”这种写法。没有章号的，章号记成 0。"""
    global CAP, EQNO
    CAP = re.compile(r'^\s*(图|表)(\s*)(\d*?)(\s*[-–—‑.．]\s*)?(\d+)(?!\s*[节章\d])')
    EQNO = re.compile(r'([（(])\s*(\d*?)\s*(?:[-–—‑.]\s*)?(\d+)\s*([)）])\s*$')
def tag(k, c, n): return '%s%s%d' % (k, '%d-' % c if c else '', n)
HEADNO = re.compile(r'(\d+(?:\.\d+)*[）)]?)(\s*)')

class Thesis(object):
    def __init__(self, doc):
        self.d = doc; self.heads = []
        cur = dict(key='title_cn', name='中文题名页', first=None, paras=[], n=0); self.parts = [cur]
        chap, count, head = 0, 0, None
        for P in doc.paras:
            P.kind, P.level = 'text', None
            if P.cell is None and P.t:
                t, new = nospace(P.t.replace(OBJ, '')), None
                lvl = P.p.get('outline', 9); m = re.match(r'heading (\d)$', P.style)
                if m: lvl = min(lvl, int(m.group(1)) - 1)
                big = (body_size(P) or 0) >= 28
                if t in PART_NAMES and (lvl == 0 or big or P.p.get('jc') == 'center'): new = PART_NAMES[t]
                elif cur['key'] != 'declare' and re.match('学位论文独创性声明', t): new = 'declare', '声明'
                elif re.match('附录[A-Z]?', t) and len(t) < 40 and (lvl == 0 or big): new = 'appendix', '附录'
                elif cur['key'] == 'title_cn' and re.match('Athesissubmittedto', t, re.I): new = 'title_en', '英文题名页'
                elif cur['key'] in ('title_cn', 'title_en') and re.search('学位论文答辩委员会$', t): new = 'committee', '答辩委员会页'
                elif lvl == 0 and cur['key'] != 'declare':
                    m = re.match(r'(\d+)(?![\d.])', P.label.strip() or P.t)
                    if m or P.style == 'heading 1':
                        chap = int(m.group(1)) if m else chap + 1; new = 'chapter', '第%d章' % chap
                if new:
                    cur = dict(key=new[0], name=new[1], first=P, paras=[], n=chap); self.parts.append(cur); count, head = 0, None
                    if new[0] not in ('title_en', 'committee', 'declare'): P.kind, P.level = 'head', 0
                elif lvl < 4 and cur['key'] in ('chapter', 'appendix'): P.kind, P.level = 'head', lvl
                if P.kind == 'head':
                    typed = None if P.label.strip() else HEADNO.match(P.t)
                    P.num = P.label.strip() or (typed.group(1) if typed else '')
                    P.gap = P.label[len(P.label.rstrip()):] + P.suff if P.label.strip() else typed.group(2) if typed else ''
                    P.title = P.t[typed.end():] if typed else P.t
                    self.heads.append(P); head, count = P, 0
                else: count += 1
            P.part, P.head, P.nth = cur, head, count
            cur['paras'].append(P)
        self.parts = [q for q in self.parts if q['paras'] and any(P.t for P in q['paras'])]
        for q in self.parts: q['sec'] = (q['first'] or q['paras'][0]).sec
        self.classify()

    def by(self, key): return [q for q in self.parts if q['key'] == key]

    def classify(self):
        bl = self.d.blocks; prev = None
        for T in self.d.tables:
            for P in T['paras']: P.kind = 'pic' if any(o['kind'] == 'pic' for o in P.objs) else 'cell'
            T['pic'] = any(P.kind == 'pic' for P in T['paras'])
            T['part'] = T['paras'][0].part if T['paras'] else self.parts[0]
            for P in T['paras']:
                if T['pic'] and P.kind == 'cell' and re.match(r'^[(（][a-z][)）]', P.t): P.kind = 'sub'
        for k, P in bl:
            if k == 't': prev = P; continue
            if not P.t and not P.objs: continue
            if P.kind == 'text' and P.part['key'] in ('chapter', 'appendix'):
                kinds = {o['kind'] for o in P.objs}; bare = nospace(P.text.replace(OBJ, ''))
                m, no = CAP.match(P.t), EQNO.search(P.text)
                under = isinstance(prev, Para) and prev.kind in ('pic', 'sub') or isinstance(prev, dict) and prev['pic']
                named = re.search('caption|题注|图题|表题', P.style, re.I)
                if m and len(P.t) < 130 and (named or P.p.get('jc') == 'center' or (under and not P.t.endswith('。'))):
                    P.kind, P.cap = 'cap', (m.group(1), num(m.group(3)), int(m.group(5)))
                elif re.match(r'^附录[A-Z]-[图表]\d', P.t): P.kind, P.cap = 'cap', None
                elif 'pic' in kinds and len(re.sub(r'[(（][a-z][)）]', '', bare)) < 25: P.kind = 'pic'
                elif no and (kinds & {'eq', 'omml'} or '\t' in P.text) and len(bare) < 45: P.kind, P.eq = 'eq', (num(no.group(2)), int(no.group(3)))
                elif kinds & {'eq', 'omml'} and len(bare) < 4: P.kind, P.eq = 'eq', None
                elif under and re.match(r'^[(（][a-z][)）]', P.t) and len(P.t) < 60: P.kind = 'sub'
                elif re.match(r'^式\s*中\s*[：:]', P.t): P.kind = 'where'
                elif re.match(r'^\d+[）)]', P.t): P.kind = 'item'
            prev = P
        self.text = [P for P in self.d.paras if P.kind in ('text', 'item') and P.cell is None and P.t]
        self.main = [P for P in self.text if P.part['key'] in ('chapter', 'appendix')]
        self.caps = [P for P in self.d.paras if P.kind == 'cap' and P.cap]

    def where(self, P):
        """用人看得懂的话说这一段在哪里。"""
        pre = P.part['name']
        if P.kind == 'cap' and P.cap: return '%s 的%s题' % (tag(*P.cap), P.cap[0])
        if P.kind == 'head': return '标题“%s”' % ((P.num + ' ' if P.num else '') + P.title)[:30]
        if P.kind == 'eq' and P.eq: return '公式（%s）' % tag('', *P.eq)
        if P.cell is not None and P.kind == 'cell':
            c = next((q for q in reversed(self.caps) if q.i < P.i and q.cap[0] == '表'), None)
            nm = tag(*c.cap) if c is not None and P.cell['table']['at'] - c.i <= 2 else pre + '的表格'
            return '%s 第 %d 行第 %d 格' % (nm, P.cell['r'] + 1, P.cell['c'] + 1)
        if P.kind == 'pic':
            c = next((q for q in self.caps if q.i > P.i and q.cap[0] == '图'), None)
            if c is not None and c.i - P.i < 12: return tag(*c.cap) + ' 的图片'
        if P.part['key'] in ('refs', 'achieve'):
            m = re.match(r'\[(\d+)\]', P.label or P.t)
            if m: return '%s [%s]' % (pre, m.group(1))
        h = P.head
        if h is not None and h.level and h.num: pre = '%s 节' % h.num if '.' in h.num else '%s“%s%s”' % (pre, h.num, h.title)
        if P.kind == 'where': return pre + '的“式中”段'
        if P.kind == 'pic': return pre + '的图片'
        return '%s第 %d 段' % (pre + (' ' if pre.endswith('节') else ''), max(1, P.nth))


# ====================================================================== 逐项检查
def near(a, b, tol): return abs(a - b) <= tol

UNIT = r'(?:[kMGmμµnp]?(?:mol|Hz|Pa|eV)|[kMμµm]?[VWAΩJSg]|[μµnckm]?m|m?L|min|[KhsN]|dB|℃)'
ELEMENT = 'H He Li Be B C N O F Ne Na Mg Al Si P S Cl Ar K Ca Sc Ti V Cr Mn Fe Co Ni Cu Zn Ga Ge As Se Br Sr Y Zr Nb Mo Ag Cd In Sn Sb Te I Cs Ba La Ce W Pt Au Hg Pb Bi'
ELEMENT = '(?:' + '|'.join(sorted(ELEMENT.split(), key=len, reverse=True)) + ')'
CHEM = re.compile(r'(?<![A-Za-z0-9])(?:%s\d*){2,}(?![A-Za-z0-9])' % ELEMENT)

class Checker(object):
    def __init__(self, d, T, rep, degree):
        self.d, self.T, self.rep, self.degree, self.where = d, T, rep, degree, T.where
        self.zh = [P for P in d.paras if P.part['key'] in ('abs_cn', 'chapter', 'appendix', 'ack') and P.t]
        self.order = {id(b): i for i, (k, b) in enumerate(d.blocks)}
        self.all = ''.join(P.masked + '\n' for P in self.zh)

    def run(self):
        for f in (self.page, self.header, self.heading, self.text, self.abstract, self.toc, self.caption, self.figure, self.table,
                  self.equation, self.mention, self.number, self.reference, self.back, self.final): f()

    def scan(self, rule, ps, rx, now='', cond=None, level=None):
        """在这些段落里找一种写法，找到一处记一处。占位文字不看。"""
        for P in ps:
            for m in re.finditer(rx, P.masked):
                if cond is None or cond(P, m): rule.hit(self.where(P), quote(P, *m.span()) + ('：' + now if now else ''), level)

    def secname(self, i):
        here = [q['name'] for q in self.T.parts if q['sec'] == i]
        if here: return '、'.join(here[:3]) + '这一节'
        before = [q for q in self.T.parts if q['sec'] < i]
        return '%s里的第 %d 个分节' % (before[-1]['name'], i - before[-1]['sec'] + 1) if before else '开头'

    # ------------------------------------------------------------ 一 页面
    def page(self):
        C = '页面'; d, T, rule = self.d, self.T, self.rep.rule
        r = rule(C, '编排顺序', '各部分按学校规定的先后排，符号表和附录可以没有')
        seen = [k for k, g in itertools.groupby(q['key'] for q in T.parts)]
        for k in ORDER:
            if k not in seen and k not in ('symbols', 'appendix'): r.hit('整篇', '没找到%s' % ZH[k])
        seen = list(collections.OrderedDict.fromkeys(seen)); want = [k for k in ORDER if k in seen]
        moved = [k for tag, a1, a2, b1, b2 in difflib.SequenceMatcher(None, want, seen).get_opcodes() if tag in ('insert', 'replace') for k in seen[b1:b2]]
        if moved: r.hit('整篇', '、'.join(ZH[k] for k in moved) + '的位置不对')
        r1 = rule(C, '纸张', 'A4'); r2 = rule(C, '页边距', '上 3.0 cm，下 2.5 cm，左右各 2.6 cm')
        r3 = rule(C, '页眉、页脚位置', '页眉距边界 2.0 cm，页脚距边界 1.75 cm'); r4 = rule(C, '文档网格', '行距不对齐文档网格')
        for i, s in enumerate(d.sec):
            w, h, mar, nm = min(s['w'], s['h']), max(s['w'], s['h']), dict(s['mar']), self.secname(i)
            mar['left'] += mar['gutter']
            if not (near(w, 11906, 30) and near(h, 16838, 30)): r1.hit(nm, '现在是 %.1f × %.1f cm' % (cm(s['w']), cm(s['h'])))
            def off(L): return '、'.join('%s %.2f cm' % (z, cm(mar[k])) for k, v, z in L if not near(mar[k], v, 20))
            bad = off([('top', 1701, '上'), ('bottom', 1417, '下'), ('left', 1474, '左'), ('right', 1474, '右')])
            if bad and not s['land']: r2.hit(nm, '现在' + bad)
            bad = off([('header', 1134, '页眉'), ('footer', 992, '页脚')])
            if bad: r3.hit(nm, '现在' + bad)
            if s['grid'] in ('lines', 'linesAndChars', 'snapToChars'):
                n = sum(1 for P in T.text if P.sec == i and P.p.get('snapToGrid', True))
                if n: r4.hit(nm, '这一节开了文档网格，%d 段文字的行距会被网格撑开' % n)
        r = rule(C, '每部分另起一页', '每章和每一部分都另起一页')
        ro = rule(C, '从奇数页开始', '中文题名页、英文题名页、中文摘要、第一章、声明从奇数页开始', LOOK)
        chapters = T.by('chapter')
        for q in T.parts:
            P = q['first']
            if P is None: continue
            gap = []
            for x in reversed(d.paras[:P.i]):
                gap.append(x)
                if x.t or x.objs: break
            cut = P.p.get('pageBreakBefore') or P.page_break or any(x.page_break for x in gap)
            newsec = bool(gap) and gap[-1].sec != P.sec; ty = d.sec[P.sec]['type']
            if q['key'] in ('title_en', 'committee'): newsec, gap = P.sec > 0, []      # 前面还有题名等几行，不好认边界
            if not cut and (not newsec or ty == 'continuous') and q['key'] not in ('title_en', 'committee'): r.hit(q['name'], '前面没有分页符或分节符，会接在上一部分后面')
            if (q['key'] in ('title_en', 'abs_cn', 'declare') or (chapters and q is chapters[0])) and ty != 'oddPage':
                ro.hit(q['name'], '没有设成“奇数页”分节，页数一变就可能落到偶数页')
        r = rule(C, '不连着敲空行', '用段前段后和分节控制位置，不连着敲空行'); run = []
        for kind, P in d.blocks + [('end', None)]:
            if kind == 'p' and not P.t and not P.objs and not P.has_sect and not P.page_break and P.part['key'] in ('abs_cn', 'abs_en', 'chapter', 'ack', 'refs', 'appendix', 'achieve'): run.append(P)
            else:
                if len(run) > 1: r.hit(self.where(run[0]) + '后面', '连着 %d 个空行' % len(run))
                run = []
        self.scan(rule(C, '不用空格排位置', '规范写明空格的地方才打空格'), [P for P in self.zh if P.kind in ('text', 'item', 'where')], r'(?<=\S)[ \u00a0\u3000]{3,}(?=\S)', '连着打了几个空格')
        r = rule(C, '文字颜色', '正文、标题、图题、表题都用黑色')
        for P in d.paras:
            if P.part['key'] in ('title_cn', 'title_en', 'committee', 'toc_cn', 'toc_en'): continue      # 目录的链接颜色 Word 不显示
            i = next((i for i, (ch, f) in enumerate(zip(P.masked, P.fmt)) if (f.get('color') or 'auto').lower() not in ('auto', '000000') and ch not in (OBJ, MASK) and ch.strip()), None)
            if i is not None: r.hit(self.where(P), quote(P, i, i + 1) + '不是黑色')
        r = rule(C, '不超出左右页边距', '图和公式都在 15.8 cm 宽的版心里')
        for P in d.paras:
            for o in P.objs:
                if o['w'] > 15.95 and not d.sec[min(P.sec, len(d.sec) - 1)]['land']: r.hit(self.where(P), '宽 %.1f cm' % o['w'])

    def header(self):
        C = '页面'; d, T, rule = self.d, self.T, self.rep.rule
        r0 = rule(C, '奇偶页页眉分开', '奇数页和偶数页用不同的页眉')
        r1 = rule(C, '页眉文字', '奇数页写本部分的标题，章带编号、编号后空两格；偶数页写“西安交通大学%s学位论文”' % self.degree)
        r2 = rule(C, '页眉样式', '五号，居中，下方双线，每条 0.5 磅，距文字 1 磅')
        r3 = rule(C, '页码位置', '页脚外侧，小五号；奇数页在右，偶数页在左')
        r4 = rule(C, '页码编号', '中文摘要到正文之前用大写罗马数字，从 I 起；正文到评阅人名单用阿拉伯数字，从 1 起连续编')
        r5 = rule(C, '题名页、答辩委员会页', '没有页眉，没有页码'); r6 = rule(C, '声明页', '页眉写“声明”，没有页码')
        split = d.settings is not None and on(d.settings.find(W + 'evenAndOddHeaders'))
        if not split: r0.hit('整篇', '没有勾选“奇偶页不同”')
        def pager(P): return any('PAGE' in (e.text or '').upper().split() for e in P.el.iter(W + 'instrText')) or any('PAGE' in at(e, 'instr', '').upper().split() for e in P.el.iter(W + 'fldSimple'))
        done, started = set(), False
        for q in T.parts:
            s = d.sec[min(q['sec'], len(d.sec) - 1)]; k = q['key']
            ref = {(a, b): s['refs'].get((a, b if split else 'default')) for a in ('header', 'footer') for b in ('default', 'even')}
            hd = {b: d.hf(ref['header', b]) for b in ('default', 'even')}; ft = {b: d.hf(ref['footer', b]) for b in ('default', 'even')}
            odd, even = (' '.join(P.t for P in hd[b] if P.t) for b in ('default', 'even')); pages = {b: [P for P in ft[b] if pager(P)] for b in ft}
            if k in ('title_cn', 'title_en', 'committee'):
                if odd or even: r5.hit(q['name'], '有页眉“%s”' % (odd or even))
                if pages['default'] or pages['even']: r5.hit(q['name'], '有页码')
                continue
            if k == 'declare':
                if nospace(odd) != '声明': r6.hit(q['name'], '页眉写的是“%s”' % odd)
                if pages['default'] or pages['even']: r6.hit(q['name'], '有页码')
            else:
                P = q['first']; want = P.num + '  ' + P.title if k == 'chapter' else P.t.replace(OBJ, '')
                auto = any(c and 'STYLEREF' in c['code'].upper() for x in hd['default'] for c in x.fld)
                if not auto:
                    if nospace(odd) != nospace(want) and not (k == 'decision' and nospace(odd) == '答辩委员会决议'): r1.hit(q['name'], '奇数页页眉是“%s”，标题是“%s”' % (odd, want))
                    elif k == 'chapter' and not re.match(r'\d+ {2}\S', odd.replace('\u00a0', ' ')): r1.hit(q['name'], '奇数页页眉“%s”的编号后面不是空两格' % odd)
                for b, nm in (('default', '奇数'), ('even', '偶数')):
                    if not pages[b]: r3.hit(q['name'], nm + '页没有页码')
            if split and nospace(even) != '西安交通大学%s学位论文' % self.degree: r1.hit(q['name'], '偶数页页眉是“%s”' % even)
            for b in hd:
                if ref['header', b] in done: continue
                done.add(ref['header', b])
                for P in hd[b]:
                    if not P.t: continue
                    bad = []; ln = P.p.get('pBdr', {}).get('bottom')
                    if body_size(P) != 21: bad.append('字号是' + size_name(body_size(P)))
                    if P.p.get('jc') != 'center': bad.append('没有居中')
                    if not ln or ln[0] in ('nil', 'none'): bad.append('下方没有双线')
                    elif ln != ('double', 4, 1): bad.append('下方是%s、%s 磅、距文字 %d 磅' % ({'double': '双线', 'single': '单线'}.get(ln[0], '别的线'), pt(ln[1] / 8.0), ln[2]))
                    if bad: r2.hit('%s，页眉“%s”' % (q['name'], P.t), '，'.join(bad))
            if k == 'declare': continue
            for b, side, nm in (('default', 'right', '奇数'), ('even', 'left', '偶数')):
                if ref['footer', b] in done: continue
                done.add(ref['footer', b])
                for P in pages[b]:
                    if (body_size(P) or 18) != 18: r3.hit(q['name'], '页码字号是' + size_name(body_size(P)))
                    pos = P.p.get('frame') or {'both': 'left', 'end': 'right', 'start': 'left'}.get(P.p.get('jc', 'left'), P.p.get('jc', 'left'))
                    if '\t' in P.text and not P.p.get('frame'): pos = 'right'
                    if pos not in ('outside', side): r3.hit(q['name'], nm + '页的页码不在外侧')
            if k in FRONT:
                if s['fmt'] != 'upperRoman': r4.hit(q['name'], '没有用大写罗马数字')
                if k == 'abs_cn' and s['start'] != '1': r4.hit(q['name'], '没有设成从 I 起')
                if k != 'abs_cn' and s['start'] is not None: r4.hit(q['name'], '页码重新起头了，应接着前面编')
            else:
                if s['fmt'] != 'decimal': r4.hit(q['name'], '没有用阿拉伯数字')
                if k == 'chapter' and not started:
                    started = True
                    if s['start'] != '1': r4.hit(q['name'], '没有设成从 1 起')
                elif s['start'] is not None: r4.hit(q['name'], '页码重新起头了，应接着前面编')

    # ------------------------------------------------------------ 二 标题和正文
    def heading(self):
        C = '标题和正文'; rule, where = self.rep.rule, self.where
        spec = [('一级标题', 32, 480, 240, 0, 2, '三号，居中，编号后空两格，段前 2 行、段后 1 行'), ('二级标题', 30, 240, 120, 0, 1, '小三号，顶格，编号后空一格，段前 1 行、段后 0.5 行'),
                ('三级标题', 28, 120, 0, 2, 1, '四号，缩进两字，编号后空一格，段前 0.5 行、段后 0 行'), ('四级标题', 24, 0, 0, 2, 0, '小四号，缩进两字，编号“1）”后不空格')]
        if REPORT:
            spec[:3] = [('一级标题', 30, 240, 120, 0, 2, '小三号，靠左，编号后空两格，段前 1 行、段后 0.5 行'), ('二级标题', 28, 120, 60, 0, 1, '四号，靠左，编号后空一格，段前 0.5 行、段后 0.25 行'),
                        ('三级标题', 24, 120, 0, 0, 1, '小四号，靠左，编号后空一格，段前 0.5 行、段后 0 行')]
        rs = [rule(C, s[0], s[6]) for s in spec]
        r1 = rule(C, '标题行距', '1.2 倍'); r2 = rule(C, '标题末尾', '不加标点'); r3 = rule(C, '标题不单独落在页底', '标题要设“与下段同页”')
        r4 = rule(C, '标题编号', '逐级往下编，不跳级，编号连续'); r5 = rule(C, '四级标题尽量不用', '推荐规范：四级标题尽量不用', REC)
        r6 = rule(C, '两个字的标题', '“摘要”“目录”“致谢”两个字中间空一个汉字宽'); prev, count = None, [0, 0, 0, 0]
        for P in self.T.heads:
            if REPORT and P.part['key'] == 'toc_cn': continue
            lv, w, bad = P.level, where(P), []; name, sz, bf, af, ind, gap, _ = spec[lv]
            size = body_size(P)
            if size and size != sz: bad.append('字号是' + size_name(size))
            for k, v, z in (('before', bf, '段前'), ('after', af, '段后')):
                if not near(lead(P, k), v, 12): bad.append('%s是 %s 磅（应是 %d 磅）' % (z, pt(lead(P, k) / 20.0), v // 20))
            if lv == 0 and not REPORT and P.p.get('jc') != 'center': bad.append('没有居中')
            if (lv or REPORT) and P.p.get('jc') == 'center': bad.append('居中了')
            fl = first_line(P) + left_ind(P) / (sz * 10.0)
            if not near(fl, ind, 0.35): bad.append('缩进是 %s 字（应是 %d 字）' % (pt(fl), ind))
            if '\t' in P.gap: bad.append('编号后面是制表位，不是空格')
            elif P.num and len(P.gap) != gap: rs[lv].hit(w, '编号后面空了 %d 格（应是 %d 格）' % (len(P.gap), gap), LOOK)
            if bad: rs[lv].hit(w, '，'.join(bad))
            if line_of(P) != ('auto', 288): r1.hit(w, '现在是' + line_say(P))
            if re.search(r'[。，；：、！？.,;:!?]$', P.title): r2.hit(w, '末尾有“%s”' % P.title[-1])
            if nospace(P.title) in ('致谢', '摘要', '目录') and not re.match(r'\S(\u3000|[ \u00a0]{2}|[ \u00a0]{4})\S$', P.title): r6.hit(w, '中间不是空一个汉字宽')
            if P.part['key'] != 'chapter': continue
            if not P.p.get('keepNext'): r3.hit(w, '没有设“与下段同页”')
            if lv == 3: r5.hit(w, '用了四级标题')
            if prev is not None and lv > prev + 1: r4.hit(w, '从%s直接跳到%s' % (spec[prev][0], name))
            prev = lv; count[lv] += 1; count[lv + 1:] = [0] * (3 - lv)
            want = '%d）' % count[3] if lv == 3 else '.'.join(map(str, count[:lv + 1])); have = P.num.replace(')', '）')
            if not have: r4.hit(w, '没有编号')
            elif have != want:
                r4.hit(w, '编号是 %s，按顺序应是 %s' % (have, want)); got = [int(x) for x in re.findall(r'\d+', have)]
                if lv == 3: count[3] = got[0]
                elif len(got) == lv + 1: count[:lv + 1] = got
        r = rule(C, '像标题却没用标题样式', '标题要用标题样式，目录才收得进去', LOOK)
        for P in self.T.main:
            if re.match(r'^\d+(\.\d+){1,3}\s*[%s]' % HAN, P.t) and len(P.t) < 35 and not re.search('[。，；]', P.t): r.hit(where(P), quote(P))

    def text(self):
        C = '标题和正文'; d, T, rule, where, scan, zh = self.d, self.T, self.rep.rule, self.where, self.scan, self.zh
        r1 = rule(C, '字体', '中文用宋体，英文和数字用 Times New Roman'); r2 = rule(C, '不加粗', '标题和正文不加粗')
        for P in d.paras:
            k = P.part['key']
            if k in ('title_cn', 'title_en', 'committee', 'declare', 'decision', 'reviewers'): continue
            cn = en = bold = None
            for i, (ch, f) in enumerate(zip(P.masked, P.fmt)):
                if ch.isspace() or ch in (OBJ, NOTE, MASK) or f.get('sym'): continue
                if cn is None and '\u3400' <= ch <= '\u9fff' and not is_song(f.get('eastAsia')): cn = i
                if en is None and (ch.isascii() or ch in '–−' and f.get('hint') != 'eastAsia') and not is_tnr(char_font(ch, f)) and not (is_song(char_font(ch, f)) and not ch.isalnum()): en = i
                if bold is None and f.get('b') and k not in ('abs_cn', 'abs_en') and P.kind != 'cell': bold = i
            if cn is not None: r1.hit(where(P), quote(P, cn, cn + 1) + '的中文是' + (P.fmt[cn].get('eastAsia') or '没有指定的字体'))
            if en is not None: r1.hit(where(P), quote(P, en, en + 1) + '的英文或数字是' + (P.fmt[en].get('ascii') or '没有指定的字体'))
            if bold is not None: r2.hit(where(P), quote(P, bold, bold + 1) + '加粗了')
        r = rule(C, '混进来的字体', '正文的字体全文一致')
        for name, key, ok in (('中文', 'eastAsia', lambda c: '\u3400' <= c <= '\u9fff'), ('英文或数字', 'ascii', lambda c: c.isascii() and c.isalnum())):
            per = [(P, collections.Counter(f.get(key) or '没有指定的字体' for c, f in zip(P.masked, P.fmt) if ok(c))) for P in T.main]
            most = sum((n for _, n in per), collections.Counter()).most_common(1)
            for P, n in per:
                for x in n:
                    if x != most[0][0]: r.hit(where(P), quote(P) + '有%s是%s，别处是%s' % (name, x, most[0][0]))
        self.body = body = [P for P in T.text if P.part['key'] in ('chapter', 'appendix', 'ack') or (P.part['key'] == 'abs_cn' and not re.match(r'关\s*键\s*词|论文类型', P.t))]
        r1 = rule(C, '正文字号', '小四号'); r2 = rule(C, '正文行距', '1.2 倍'); r3 = rule(C, '正文首行缩进', '两字')
        r4 = rule(C, '正文对齐', '两端对齐'); r5 = rule(C, '正文段前段后', '0 行（紧跟在表后面的一段除外）')
        for P in body:
            w, q = where(P), quote(P); i = self.order[id(P)]; pk, pv = d.blocks[i - 1] if i else (None, None)
            bad = [i for i, (ch, f) in enumerate(zip(P.chars, P.fmt)) if ch.strip() and ch not in (OBJ, NOTE) and f.get('sz', 20) != 24]
            if bad: r1.hit(w, (q + '整段' if len(bad) > 0.8 * len(nospace(P.text)) else quote(P, bad[0], bad[0] + 1)) + '是' + size_name(P.fmt[bad[0]].get('sz', 20)))
            if line_of(P) != ('auto', 288): r2.hit(w, q + '现在是' + line_say(P))
            fl = first_line(P) + left_ind(P) / 240.0
            if not near(fl, 2, .15) and not (pk == 'p' and pv.kind == 'eq' and near(fl, 0, .05)): r3.hit(w, q + ('没有缩进' if near(fl, 0, .05) else '缩进了 %s 字' % pt(fl)))
            if P.p.get('jc', 'left') != 'both': r4.hit(w, q + '现在是' + JC.get(P.p.get('jc', 'left'), '别的对齐'))
            b, a = lead(P, 'before'), lead(P, 'after')
            if a > 6 or (b > 6 and not (pk == 't' and near(b, 120, 12))): r5.hit(w, q + '段前 %s 磅、段后 %s 磅' % (pt(b / 20.0), pt(a / 20.0)))
        r = rule(C, '分条叙述', '编号写“1）”，后面不空格，条末用句号')
        for P in T.main:
            if P.kind != 'item': continue
            if re.match(r'^\s*\d+[）)]\s', P.text): r.hit(where(P), quote(P) + '：编号后面有空格')
            if re.match(r'^\s*\d+\)', P.text): r.hit(where(P), quote(P) + '：编号要用全角括号')
            if not re.search('[。%s]$' % MASK, P.masked.strip()): r.hit(where(P), quote(P) + '：末尾不是句号')
        r = rule(C, '单行段落', '正文避免只有一行的段落，分条叙述除外', LOOK)
        for P in T.main:
            if P.kind == 'text' and P.part['key'] == 'chapter' and MASK not in P.masked and not P.objs:
                n = sum((0.5 if ch.isascii() else 1) * (0.65 if f.get('va') else 1) for ch, f in zip(P.chars, P.fmt))
                if n < 34: r.hit(where(P), quote(P) + '，按字数估算只有一行')
        r = rule(C, '孤行控制', '关闭'); ps = [P for P in body if P.p.get('widowControl', True)]
        if ps: r.hit('共 %d 段，如%s' % (len(ps), where(ps[0])), '正文段落开着孤行控制')
        r = rule(C, '中文里的标点', '用全角')
        scan(r, zh, r'[%s][,;:!?](?!\d)|(?<![\d%s])[,;:!?]\s*[%s]' % (HAN, HAN, HAN), '用了半角标点')
        scan(r, zh, r'(?<=[%s])\.(?=\s*$|\s*[%s])' % (HAN, HAN), '用了半角句点')
        scan(r, zh, r'\([^()（）]*[%s][^()（）]*\)' % HAN, '用了半角括号', lambda P, m: P.kind != 'sub')
        scan(r, zh, r'"[^"]*"', '用了直引号')
        r = rule(C, '汉字与英文、数字之间', '不手打空格'); rs = rule(C, '“%”“℃”后面的空格', '推荐规范：和后面的汉字之间加一个不间断空格，后面是标点的不加', REC); ps = [P for P in zh if P.kind in ('text', 'item', 'where', 'cap')]
        def typed(P, m): return not (P.kind == 'cap' and P.cap and m.start() <= CAP.match(P.text).end() + 1)
        scan(r, ps, r'(?<![图表式])(?<=[%s])[ \u00a0]+[A-Za-z0-9]|[A-Za-z0-9][ \u00a0]+(?=[%s])' % (HAN, HAN), '', typed)
        scan(rs, ps, r'%%(?!\u00a0[%s])[ \u00a0]*(?=[%s])' % (HAN, HAN), '“%”和后面的汉字之间要有一个不间断空格', typed)
        scan(rs, ps, r'℃(?!\u00a0[%s])[ \u00a0\u3000]*(?=[%s])' % (HAN, HAN), '“℃”和后面的汉字之间要有一个不间断空格', typed)
        scan(rs, ps, r'℃[ \u00a0\u3000]+(?=[，。；：、）])', '“℃”和后面的标点之间不得有空格')
        rs = rule(C, '符号作下标，后面的空格', '推荐规范：下标以“∞”这类符号结尾、后面直接接汉字的，中间加一个不间断空格，空格不设成下标', REC); ps = [P for P in zh if P.kind in ('text', 'item', 'where', 'cap')]
        sub = lambda P, i: P.fmt[i].get('va') == 'subscript'
        scan(rs, ps, r'[∞∗*′″+−±](?=[%s])' % HAN, '下标和后面的汉字之间要有一个不间断空格', lambda P, m: sub(P, m.start()) and not sub(P, m.end()))
        scan(rs, ps, r'(?<=[∞∗*′″+−±])[ \u00a0]+(?=[%s])' % HAN, '空格要用一个不间断空格，而且不设成下标', lambda P, m: sub(P, m.start() - 1) and (m.group(0) != '\u00a0' or sub(P, m.start())))
        ps = [P for P in body if P.p.get('autoSpaceDE') is False or P.p.get('autoSpaceDN') is False]
        if ps: r.hit('共 %d 段，如%s' % (len(ps), where(ps[0])), '关掉了“自动调整中文与西文、数字的间距”')
        scan(rule(C, '连字符', '汉字之间的连字符用宋体'), zh, r'(?<=[%s])-(?=[%s])' % (HAN, HAN), '现在是英文字体', lambda P, m: not is_song(char_font('-', P.fmt[m.start()])))
        r = rule(C, '不拆行的空格', '数值和单位之间用不间断空格')
        ps = [(P, m) for P in zh if P.kind != 'cell' for m in re.finditer(r'\d (?=%s(?![A-Za-z]))' % UNIT, P.masked)]
        if ps: r.hit('共 %d 处，如%s' % (len(ps), where(ps[0][0])), quote(ps[0][0], *ps[0][1].span()) + '用的是普通空格，可能被拆到两行')
        scan(rule(C, '上标和下标', '用 Word 的上标、下标功能，不直接输入上下标字符'), zh + [P for P in d.paras if P.part['key'] in ('abs_en', 'symbols')], '[\u00b2\u00b3\u00b9\u2070-\u209c]+', '是直接输入的上下标字符')
        scan(rule(C, '带编号的符号用下标', '如 R_1、R_2、H_a、H_b', LOOK), zh, r'(?<![A-Za-z])H[a-e](?![A-Za-z])|(?<![A-Za-z])[A-Z]{3,5}-d\d(?!\d)', '编号没有设成下标', lambda P, m: P.fmt[m.end() - 1].get('va') != 'subscript')
        scan(rule(C, '化学式的数字用下标', '化学式正体，数字用下标', LOOK), zh, CHEM, '数字没有设成下标', lambda P, m: any(P.text[i].isdigit() and P.fmt[i].get('va') != 'subscript' for i in range(*m.span())))
        used = [P for P in d.paras if NOTE in P.text]
        if used:
            r = rule(C, '脚注', '小五号；序号用上标①②，放在标点前面，每章从①起')
            for P in d.hf('word/footnotes.xml'):
                if P.t and body_size(P) != 18: r.hit('脚注' + quote(P), '是' + size_name(body_size(P)))
            for P in used:
                for m in re.finditer('[。，；：]' + NOTE, P.text): r.hit(where(P), quote(P, *m.span()) + '：序号放在标点后面了')
                fn = d.sec[min(P.sec, len(d.sec) - 1)]['fn']
                fm, rst = (at(fn.find(W + k) if fn is not None else None, 'val') for k in ('numFmt', 'numRestart'))
                if fm != 'decimalEnclosedCircleChinese' or rst != 'eachSect': r.hit(where(P), '脚注编号没有设成①②、每节重新编')

    # ------------------------------------------------------------ 三 摘要和目录
    TYPES = {'理论研究': 'Theoretical Research', '应用基础': 'Application Fundamentals', '应用研究': 'Application Research', '研究报告': 'Research Report', '设计报告': 'Design Report',
             '案例分析': 'Case Study', '调研报告': 'Investigation Report', '产品研发': 'Product Development', '工程设计': 'Engineering Design',
             '工程/项目管理': 'Engineering/Project Management', '其它': 'Others'}

    def abstract(self):
        C = '摘要和目录'; d, T, rule, where = self.d, self.T, self.rep.rule, self.where; res = {}
        for key, kwrx, tyrx, labels in (('abs_cn', r'关\s*键\s*词', '论文类型', ('关 键 词：', '论文类型：')), ('abs_en', r'KEY\s*WORDS?', 'TYPE OF', ('KEY WORDS: ', 'TYPE OF DISSERTATION: '))):
            q = next(iter(T.by(key)), None)
            if q is None: continue
            cn = key == 'abs_cn'; nm, lang = q['name'], '中文' if cn else '英文'; ps = q['paras'][1:]; tx = [P for P in ps if P.t]
            kw = next((P for P in tx if re.match(kwrx, P.t, re.I)), None); ty = next((P for P in tx if re.match(tyrx, P.t, re.I)), None)
            stop = min([P.i for P in (kw, ty) if P is not None] or [10 ** 9]); bd = [P for P in tx if P.i < stop]
            val = lambda P: re.split('[：:]', P.text, maxsplit=1)[-1].strip() if P is not None else ''
            L = [x.strip() for x in re.split('[；;，,、]', val(kw)) if x.strip()]; res[key] = dict(body=bd, kws=L, ty=val(ty))
            filled = not any(MASK in P.masked for P in bd)
            if cn:
                n = words(''.join(P.t for P in bd)); r = rule(C, '中文摘要篇幅', '定好的 %d 字，上下一成' % ABSTRACT if ABSTRACT else '硕士 600 至 1000 字' if self.degree == '硕士' else '博士 1000 字左右')
                if filled: self.rep.info.append('中文摘要正文 %d 字（按 Word 的“字数”算）' % n)
                if filled and (abs(n - ABSTRACT) > ABSTRACT * 0.1 if ABSTRACT else self.degree == '硕士' and not 600 <= n <= 1000): r.hit(nm, '现在 %d 字' % n)
                r = rule(C, '摘要里不放图表公式', '一般不用图、表和不通用的符号', LOOK)
                if any(P.objs or P.cell for P in ps): r.hit(nm, '有图、公式或表格')
            else:
                r = rule(C, '英文摘要正文', '小四号，开头不空格，两端对齐，1.2 倍行距')
                for P in bd:
                    bad = []
                    if body_size(P) != 24: bad.append('字号是' + size_name(body_size(P)))
                    if not near(first_line(P), 0, .05): bad.append('首行缩进了')
                    if P.p.get('jc', 'left') != 'both': bad.append('没有两端对齐')
                    if line_of(P) != ('auto', 288): bad.append(line_say(P))
                    if bad: r.hit(where(P), quote(P) + '，'.join(bad))
                r = rule(C, '英文里的标点', '用半角，后空一格')
                self.scan(r, tx, '[，。；：！？、（）]', '用了全角标点')
                self.scan(r, bd, r'[A-Za-z)][,;:](?=[A-Za-z])|[a-z)]{2}\.(?=[A-Z][a-z])', '标点后面没有空格')
            r = rule(C, lang + '摘要里的空行', ('正文、关键词、论文类型之间各留一个空行' if cn else '两段之间、正文与关键词、关键词与论文类型之间各留一个空行') + '（段前段后合计 12 磅也算）')
            seq = (bd[-1:] if cn else bd) + [x for x in (kw, ty) if x is not None]
            for a, b in zip(seq, seq[1:]):
                n = sum(1 for P in ps if a.i < P.i < b.i and not P.t); g = lead(a, 'after') + lead(b, 'before')
                if not (n == 1 and g < 60) and not (n == 0 and near(g, 240, 60)): r.hit('%s，%s前面' % (nm, quote(b)), '只空了 %s 磅' % pt(g / 20.0) if not n else '有 %d 个空行，另有 %s 磅间隔' % (n, pt(g / 20.0)))
            r = rule(C, lang + '关键词和论文类型的标签', '顶格、加粗，写成“%s”“%s”，后面的内容不加粗' % labels)
            for P, lab, z in ((kw, labels[0], '关键词'), (ty, labels[1], '论文类型')):
                if P is None: r.hit(nm, '没找到' + z); continue
                if not P.text.startswith(lab): r.hit(nm, '%s的标签写的是“%s”' % (z, re.split('(?<=[：:])', P.text)[0][:25]))
                k = re.search('[：:]', P.text); k = k.end() if k else len(lab)
                if any(ch.strip() and not f.get('b') for ch, f in zip(P.chars[:k], P.fmt)): r.hit(nm, z + '的标签没有加粗')
                if any(ch.strip() and f.get('b') for ch, f in zip(P.chars[k:], P.fmt[k:])): r.hit(nm, z + '后面的内容加粗了')
                if not near(first_line(P), 0, .05): r.hit(nm, z + '没有顶格')
            if kw is None: continue
            r = rule(C, lang + '关键词', '3 至 5 个，用“；”分开，末尾不加标点' if cn else '3 至 5 个，用“; ”分开，末尾不加标点，每个词组只大写第一个字母'); v = val(kw)
            if not 3 <= len(L) <= 5: r.hit(nm, '现在 %d 个' % len(L))
            if re.search('[，,、;]' if cn else r'[，,、；]|;(?! \S)', re.sub('[;；]$', '', v)): r.hit(nm, '分隔的标点不对：“%s”' % v[:40])
            if re.search('[；;。.，,]$', v): r.hit(nm, '末尾有标点')
            for x in ([] if cn else L):
                ws = re.sub('【.*?】', '', x).rstrip('*').split()
                if ws and '【' not in x and (not re.match('[A-Z0-9]', ws[0]) or any(re.match('[A-Z][a-z]+$', y) for y in ws[1:])): r.hit(nm, '“%s”的大小写不对' % x)
        if len(res) == 2:
            a, b = res['abs_cn'], res['abs_en']; r = rule(C, '中英文摘要对应', '段落、关键词、论文类型一一对应')
            if len(a['body']) != len(b['body']): r.hit('摘要', '中文 %d 段，英文 %d 段' % (len(a['body']), len(b['body'])))
            if len(a['kws']) != len(b['kws']): r.hit('摘要', '中文关键词 %d 个，英文 %d 个' % (len(a['kws']), len(b['kws'])))
            star = [[i for i, x in enumerate(y['kws']) if x.endswith('*')] for y in (a, b)]
            if star[0] != star[1]: r.hit('摘要', '中英文关键词的 * 标得不一样')
            if a['ty'] and '【' not in a['ty'] + b['ty']:
                if a['ty'] not in self.TYPES: r.hit('论文类型', '“%s”不在学校给的类型里' % a['ty'])
                elif self.TYPES[a['ty']] != b['ty']: r.hit('论文类型', '中文是“%s”，英文是“%s”，应是“%s”' % (a['ty'], b['ty'], self.TYPES[a['ty']]))
            foot = ' '.join(P.t for k in ('default', 'even', 'first') for P in d.hf(d.sec[T.by('abs_cn')[0]['sec']]['refs'].get(('footer', k))))
            r = rule(C, '自拟关键词的 *', '标了 * 的，在中文摘要页脚注明“*表示非汉语主题词”'); note = '非汉语主题词' in foot
            if star[0] and not note: r.hit('中文摘要', '关键词标了 *，页脚没有注明')
            if note and not star[0]: r.hit('中文摘要', '页脚写了“*表示非汉语主题词”，关键词却没有标 *')
            if re.search('基金|资助', foot): rule(C, '基金标注', '推荐规范：摘要页脚不标基金', REC).hit('中文摘要', '页脚写了基金')

    FIXED = {'摘要': 'ABSTRACT (Chinese)', 'ABSTRACT': 'ABSTRACT (English)', '致谢': 'Acknowledgements', '参考文献': 'References', '攻读学位期间取得的研究成果': 'Achievements',
             '答辩委员会会议决议': 'Decision of Defense Committee', '答辩委员会决议': 'Decision of Defense Committee', '常规评阅人名单': 'General Reviewers List', '声明': 'Declarations'}

    def toc(self):
        C = '摘要和目录'; T, rule = self.T, self.rep.rule
        def entries(key):
            out = []
            for q in T.by(key):
                for P in q['paras'][1:]:
                    if not P.t: continue
                    m = re.match(r'^(.*?)[\s.…·]*\t[\s.…·]*([IVXivx]+|\d+)?$', P.text.strip()) or re.match(r'^(.*?)[.…·]{3,}\s*([IVXivx]+|\d+)$', P.text.strip())
                    out.append((P, m.group(1).strip(), m.group(2)) if m else (P, P.t, None))
            return out
        def value(g):
            if g.isdigit(): return 1000 + int(g)
            v = [dict(I=1, V=5, X=10)[c] for c in g.upper()]
            return sum(-a if b > a else a for a, b in zip(v, v[1:] + [0]))
        def look(rows, r, nm):
            for P, n, g in rows:
                bad = []; m = re.match(r'\d+((?:\.\d+)*)', n); lv = m.group(1).count('.') if m else 0
                if body_size(P) != 24: bad.append('字号是' + size_name(body_size(P)))
                if line_of(P) != ('auto', 288): bad.append(line_say(P))
                ind = left_ind(P) / 240.0 + first_line(P)
                if not near(ind, lv, .3): bad.append('缩进是 %s 字（应是 %d 字）' % (pt(ind), lv))
                if bad: r.hit('%s“%s”' % (nm, n[:20]), '，'.join(bad))
        cn, en = entries('toc_cn'), entries('toc_en')
        if not cn: return
        r = rule(C, '目录与标题一致', '目录里的标题与正文标题一样，列到三级标题；摘要、致谢、参考文献等都要列，目录自己和符号表不列')
        want = [nospace(P.num + P.title) for P in T.heads if P.level < 3 and P.part['key'] not in ('toc_cn', 'toc_en', 'symbols')] + ['声明'] * bool(T.by('declare'))
        have = [nospace(n) for P, n, g in cn]
        for tag, a1, a2, b1, b2 in difflib.SequenceMatcher(None, want, have, autojunk=False).get_opcodes():
            if tag != 'equal':
                for x in want[a1:a2]: r.hit('目录', '没有“%s”，正文里有这个标题' % x)
                for x in have[b1:b2]: r.hit('目录', '“%s”在正文标题里找不到' % x)
        r = rule(C, '目录页码', '页码递增，声明不写页码（与实际页码对不对，要在 Word 里看）'); last = 0
        for P, n, g in cn:
            if nospace(n) == '声明':
                if g: r.hit('目录“声明”', '写了页码 ' + g)
            elif g is None: r.hit('目录“%s”' % n, '没有页码')
            else:
                if value(g) < last: r.hit('目录“%s”' % n, '页码 %s 比前一条小' % g)
                last = max(last, value(g))
        look(cn, rule(C, '中文目录样式', '小四号，1.2 倍行距，二级缩进一字、三级缩进两字'), '目录')
        r = rule(C, '中文目录自动生成', '目录用 Word 的目录功能生成，才能更新', LOOK)
        if not any('TOC' in (e.text or '') + at(e, 'instr', '') for q in T.by('toc_cn') for P in q['paras'] for e in P.el.iter()): r.hit('目录', '像是手工录入的')
        if not en: return
        r = rule(C, '英文目录与中文目录对应', '逐条对应，页码相同'); no = lambda n: (re.match(r'(\d+(?:\.\d+)*)', n) or [''])[0] or '无编号'
        a, b = [no(n) for P, n, g in cn], [no(n) for P, n, g in en]
        if a == b:
            for (P, n, g), (P2, n2, g2) in zip(cn, en):
                if g != g2: r.hit('英文目录“%s”' % n2[:30], '页码是 %s，中文目录是 %s' % (g2 or '空的', g or '空的'))
        else:
            ca, cb = collections.Counter(a), collections.Counter(b)
            for x in ca - cb: r.hit('英文目录', '缺 %s' % x if x != '无编号' else '没有编号的条目，中文 %d 条，英文 %d 条' % (ca[x], cb[x]))
            for x in cb - ca: r.hit('英文目录', '多出 %s' % x if x != '无编号' else '没有编号的条目，中文 %d 条，英文 %d 条' % (ca[x], cb[x]))
            if ca == cb: r.hit('英文目录', '条目的先后与中文目录不同')
        if a == b:
            r = rule(C, '英文目录固定译名', '按学校模板的固定译名写')
            for (P, n, g), (P2, n2, g2) in zip(cn, en):
                x = self.FIXED.get(nospace(n))
                if x and re.sub(r'\s+', ' ', n2) != x: r.hit('英文目录“%s”' % n2, '应写“%s”' % x)
        r = rule(C, '英文目录大小写', '标题里的实词首字母大写'); small = 'a an the of in on at by to for from with and or nor but as into onto over under between among via per using during within through its is are than'.split()
        for P, n, g in en:
            bad = [w for i, w in enumerate(re.findall(r"[A-Za-z][A-Za-z\-']*", re.sub(r'【[^】]*】', '', n))) if w[0].islower() and len(w) > 2 and (i == 0 or w not in small)]
            if bad: r.hit('英文目录“%s”' % n[:40], '%s 要大写' % '、'.join(bad))
        look(en, rule(C, '英文目录样式', '与中文目录相同'), '英文目录')

    # ------------------------------------------------------------ 四 五 图和表
    def caption(self):
        rule, where, bl = self.rep.rule, self.where, self.d.blocks
        self.cap = {'图': collections.OrderedDict(), '表': collections.OrderedDict()}; count = {}
        rn = {k: rule(k, k + '的编号', '从 1 起连续编' if REPORT else '每章从 1 起连续编，如“%s2-5”' % k) for k in '图表'}
        for P in self.T.caps:
            k, c, n = P.cap; w = tag(k, c, n)
            if (c, n) in self.cap[k]: rn[k].hit(w, '重号了'); continue
            self.cap[k][c, n] = P; want = count.get((k, c), 0) + 1; count[k, c] = max(n, want - 1)
            if P.part['key'] == 'chapter' and c and c != P.part['n']: rn[k].hit(w, '放在第 %d 章里，章号却是 %d' % (P.part['n'], c))
            if n != want: rn[k].hit(w, '编号不连续，按顺序应是 ' + tag(k, c, want))
        for k in '图表':
            r1 = rule(k, k + '题格式', '五号，1.2 倍行距，居中，不缩进，末尾不加标点')
            r2 = rule(k, k + '号的写法', '“%s”字和编号之间不空，编号中间用“-”' % k); r5 = rule(k, k + '号后的空格', '推荐规范：后面是汉字，用一个普通空格；后面是英文或数字，用两个不间断空格', REC)
            r3 = rule(k, k + '题的间距', '图和图题之间 0.5 行，图题下方 0.5 行（0.5 行是 6 磅）' if k == '图' else '段前 0.5 行（6 磅），段后不超过 0.25 行（3 磅）')
            r4 = rule(k, '表题段后', '推荐规范：0.25 行（3 磅）', REC) if k == '表' else None
            for P in self.cap[k].values():
                w, bad, m = where(P), [], CAP.match(P.text); b, a = lead(P, 'before'), lead(P, 'after')
                if body_size(P) != 21: bad.append('字号是' + size_name(body_size(P)))
                if line_of(P) != ('auto', 288): bad.append(line_say(P))
                if P.p.get('jc') != 'center': bad.append('没有居中')
                if not near(first_line(P), 0, .05) or left_ind(P): bad.append('有缩进，会偏离正中')
                if re.search('[。，；：、.,;:]$', re.sub(r'(\[[\d, –-]+\])+$', '', P.t)): bad.append('末尾有标点')
                rest = P.text[m.end():]; name = rest.lstrip(); sp = rest[:len(rest) - len(name)]
                if not name: bad.append('只有编号，没有名称')
                if bad: r1.hit(w, '，'.join(bad))
                if m.group(2): r2.hit(w, '“%s”和编号之间有空格' % k)
                if (m.group(4) or '-') not in '-‑': r2.hit(w, '编号中间要用“-”，现在是“%s”' % m.group(4))
                want = 2 if re.match('[A-Za-z0-9α-ωΑ-Ω]', name) else 1
                if name and len(sp) != want: r5.hit(w, '空了 %d 格，应空 %d 格' % (len(sp), want))
                elif want == 1 and sp != ' ': r5.hit(w, '用的不是普通空格')
                elif want == 2 and sp != '\u00a0\u00a0': r5.hit(w, '用的不是不间断空格')
                i = self.order.get(id(P))
                if i is None: continue
                if k == '图':
                    pk, pv = bl[i - 1] if i else (None, None)
                    g = b + lead(pv, 'after') if pk == 'p' and pv.kind in ('pic', 'sub') else b if pk == 't' and pv['pic'] else 120
                    if not near(g, 120, 24): r3.hit(w, '与图之间是 %s 磅' % pt(g / 20.0))
                    if not near(a, 120, 24): r3.hit(w, '下方是 %s 磅' % pt(a / 20.0))
                else:
                    if not near(b, 120, 24): r3.hit(w, '段前是 %s 磅' % pt(b / 20.0))
                    if a > 72: r3.hit(w, '段后是 %s 磅' % pt(a / 20.0))
                    elif not near(a, 60, 12): r4.hit(w, '段后是 %s 磅' % pt(a / 20.0))

    def figure(self):
        C = '图'; d, rule, where, bl = self.d, self.rep.rule, self.where, self.d.blocks
        r1 = rule(C, '图和图题挨着', '图题放在图下方，与图在同一页'); r2 = rule(C, '图所在的段落', '嵌入型，单倍行距，不能用固定值，居中，首行不缩进')
        r3 = rule(C, '图上方的间距', '0.5 行（6 磅）'); r4 = rule(C, '没有图题的图', '每幅图都要有图题', LOOK)
        r5 = rule(C, '分图题', '五号，写成“(a) 名称”，用半角括号，居中，紧跟分图'); r6 = rule(C, '图片清晰度', '放大后文字和线条仍清楚', LOOK); loose = []
        def is_pic(b): return b[0] == 'p' and b[1].kind == 'pic' or b[0] == 't' and b[1]['pic']
        for i, (kind, B) in enumerate(bl):
            if not is_pic(bl[i]) or (B.part if kind == 'p' else B['part'])['key'] not in ('chapter', 'appendix'): continue
            group = [B] if kind == 'p' else [P for P in B['paras'] if P.kind == 'pic']
            j = i + 1
            while j < len(bl) and (is_pic(bl[j]) or bl[j][0] == 'p' and (bl[j][1].kind == 'sub' or not bl[j][1].t)): j += 1
            cap = bl[j][1] if j < len(bl) and bl[j][0] == 'p' and bl[j][1].kind == 'cap' and (bl[j][1].cap or '图')[0] == '图' else None
            up = bl[i - 1][1] if i and bl[i - 1][0] == 'p' else None
            if cap is None:
                if up is not None and up.kind == 'cap' and up.cap and up.cap[0] == '图' and not (i > 1 and (is_pic(bl[i - 2]) or bl[i - 2][0] == 'p' and bl[i - 2][1].kind == 'sub')): r1.hit(where(up)[:-3], '图题放在图上方了')
                else: r4.hit('%s，%s后面的图' % (group[0].part['name'], quote(up) if up is not None else '表格'), '下面没有图题')
            for P in group:
                w, bad = where(P), []
                if any(o.get('float') for o in P.objs): bad.append('不是嵌入型')
                if line_of(P)[0] == 'exact': bad.append('行距是固定值，图会被截掉')
                elif line_of(P) != ('auto', 240): loose.append((w, line_say(P)))
                if P.p.get('jc') != 'center': bad.append('没有居中')
                if not near(first_line(P), 0, .05): bad.append('首行有缩进')
                if bad: r2.hit(w, '，'.join(bad))
                if kind == 'p' and cap is not None and not P.p.get('keepNext'): r1.hit(w, '没有设“与下段同页”，图题可能落到下一页')
                for o in P.objs:
                    n = dpi(d, o)
                    if n and n < 150: r6.hit(w, '按现在的大小，每英寸只有 %d 点，打印可能发虚' % n)
            if kind == 'p' and up is not None and up.kind not in ('pic', 'sub'):
                g = lead(B, 'before') + lead(up, 'after')
                if not near(g, 120, 24) and not (up.kind == 'cap' and near(g, 240, 24)): r3.hit(where(B), '现在是 %s 磅' % pt(g / 20.0))
        for w, s in loose: r2.hit(w, '用的是%s，不是单倍' % s)
        for P in d.paras:
            if P.kind != 'sub': continue
            bad = []
            if body_size(P) != 21: bad.append('字号是' + size_name(body_size(P)))
            if P.p.get('jc') != 'center': bad.append('没有居中')
            if not all(re.match(r'\([a-z]\)[ \u00a0]\S', x) for x in re.split(r'\s*[\t]\s*|\s{4,}', P.t) if x): bad.append('不是“(a) 名称”的写法')
            if bad: r5.hit('分图题' + quote(P), '，'.join(bad))

    def table(self):
        C = '表'; d, rule, where, bl = self.d, self.rep.rule, self.where, self.d.blocks
        r1 = rule(C, '表和表题挨着', '表题放在表上方，与表在同一页'); r2 = rule(C, '三线表', '顶线和底线 1.5 磅，表头下面的线 1 磅，没有竖线，也不画别的线')
        r3 = rule(C, '表的宽度', '与正文同宽，15.8 cm'); r4 = rule(C, '表内文字', '五号，1.2 倍行距，左右和上下都居中，首行不缩进，表头不加粗；排不下可以小些，不小于七号')
        r5 = rule(C, '空格子', '没有内容的格填“—”'); r6 = rule(C, '一行不拆到两页', '表格的行不允许跨页断开；跨页时重复表头')
        r7 = rule(C, '表头里的单位', '用斜线隔开，如“温度 T / ℃”'); r8 = rule(C, '表后正文', '与表间隔 0.5 行（6 磅）；落在下一页开头时不加', LOOK); r9 = rule(C, '没有表题的表', '每张表都要有表题', LOOK)
        r10 = rule(C, '数据第一行的间距', '推荐规范：不贴着表头下面的线，段前不小于表头', REC); r11 = rule(C, '表头里的斜线', '两侧各一个 Times New Roman 的半角空格，和单位之间用不间断空格'); r12 = rule(C, '表头的行数', '一格不超过两行', LOOK)
        for i, (kind, B) in enumerate(bl):
            if kind != 't' or B['pic'] or B['part']['key'] != 'chapter': continue
            if len(B['rows']) == 1 and any(o['kind'] in ('eq', 'omml') for P in B['paras'] for o in P.objs): continue      # 用表格排的公式
            up, nx = (bl[j][1] if 0 <= j < len(bl) and bl[j][0] == 'p' else None for j in (i - 1, i + 1))
            iscap = lambda P: P is not None and P.kind == 'cap' and P.cap and P.cap[0] == '表'
            if iscap(up):
                nm = tag(*up.cap)
                if not up.p.get('keepNext'): r1.hit(nm, '表题没有设“与下段同页”')
            elif iscap(nx): nm = tag(*nx.cap); r1.hit(nm, '表题放在表下方了')
            elif up is not None and '续' in up.t[:6]: nm = up.t[:10]
            else: nm = '%s，%s后面的表' % (B['part']['name'], quote(up) if up is not None else ''); r9.hit(nm, '上面没有表题')
            for s in table_lines(d, B): r2.hit(nm, s)
            tw = B['el'].find(W + 'tblPr/' + W + 'tblW'); v = num(at(tw, 'w'))
            grid = sum(num(at(g, 'w')) for g in B['el'].findall(W + 'tblGrid/' + W + 'gridCol'))
            wd = v if at(tw, 'type') == 'dxa' and v else 8959 * v / 5000.0 if at(tw, 'type') == 'pct' and v else grid
            if wd and not near(wd, 8959, 80) and not d.sec[min(B['sec'], len(d.sec) - 1)]['land']: r3.hit(nm, '现在宽 %.1f cm' % cm(wd))
            heads = [P for c in B['rows'][0]['cells'] for P in c['paras'] if P.t]; datas = [P for row in B['rows'][1:2] for c in row['cells'] for P in c['paras'][:1] if P.t]
            if heads and datas:
                hb, db = (collections.Counter(lead(P, 'before') for P in L).most_common(1)[0][0] for L in (heads, datas))
                if db < hb - 10: r10.hit(nm, '表头段前 %s 磅，数据第一行 %s 磅' % (pt(hb / 20.0), pt(db / 20.0)))
            cw = [num(at(g, 'w')) for g in B['el'].findall(W + 'tblGrid/' + W + 'gridCol')]
            for c in B['rows'][0]['cells']:
                pos = '第 1 行第 %d 格' % (c['c'] + 1); lines = 0; tcw = c['el'].find(W + 'tcPr/' + W + 'tcW')
                wd1 = num(at(tcw, 'w')) if at(tcw, 'type') == 'dxa' else cw[c['c']] if c['c'] < len(cw) else 0
                for P in c['paras']:
                    if not P.t: continue
                    for m in re.finditer(r'[ \u00a0\u3000]*/[ \u00a0\u3000]*', P.text):
                        if not re.match(r'\(?(%s|%%)|[(A-Za-zμΩ°][^\u4e00-\u9fff]*$' % UNIT, P.text[m.end():]) or not (m.group()[0] != '/' or re.match(r'\(?(%s|%%)' % UNIT, P.text[m.end():])): continue
                        g = m.group(); k = g.index('/')
                        if len(g[:k]) != 1 or len(g[k + 1:]) != 1 or '\u3000' in g or any(ch != '/' and not is_tnr(char_font(' ', P.fmt[m.start() + i])) for i, ch in enumerate(g)): r11.hit(nm + ' ' + pos, quote(P) + '：“/”两侧要各一个 Times New Roman 的半角空格')
                        elif g[k + 1:] != '\u00a0': r11.hit(nm + ' ' + pos, quote(P) + '：“/”和单位之间是普通空格，可能被拆到两行')
                    if wd1: lines += guess_lines(P, wd1 - 80)
                if lines > 2: r12.hit(nm + ' ' + pos, '按字宽估算有 %d 行' % lines)
            acc = collections.OrderedDict()
            for ri, row in enumerate(B['rows']):
                for c in row['cells']:
                    pr = c['el'].find(W + 'tcPr'); vm = pr.find(W + 'vMerge') if pr is not None else None; ps = [P for P in c['paras'] if P.t or P.objs]
                    if vm is not None and at(vm, 'val') != 'restart': continue
                    pos = '第 %d 行第 %d 格' % (ri + 1, c['c'] + 1)
                    if not ps:
                        if ri or c['c']: r5.hit(nm + ' ' + pos, '空着')
                        continue
                    bad = []
                    if at(pr.find(W + 'vAlign') if pr is not None else None, 'val') != 'center': bad.append('上下没有居中')
                    for P in ps:
                        s = body_size(P)
                        if s and (s < 11 or s > 21): bad.append('字号是' + size_name(s))
                        if P.p.get('jc') != 'center': bad.append('左右没有居中')
                        if not near(first_line(P), 0, .05): bad.append('首行有缩进')
                        if line_of(P) != ('auto', 288): bad.append('行距是' + line_say(P))
                        if ri == 0 and any(f.get('b') for ch, f in zip(P.chars, P.fmt) if ch.strip()): bad.append('表头加粗了')
                        if ri == 0 and re.search(r'(?<!/)(?<!/[ \u00a0])[（(]\s*(%s|%%)[^（()）]*[)）]\s*$' % UNIT, P.t): r7.hit(nm + ' ' + pos, quote(P) + '的单位写在括号里')
                    for s in dict.fromkeys(bad): acc.setdefault(s, []).append(pos)
            for s, L in acc.items(): r4.hit(nm, s + '：' + '、'.join(L[:3]) + ('等 %d 格' % len(L) if len(L) > 3 else ''))
            if not all(on(row['el'].find(W + 'trPr/' + W + 'cantSplit')) for row in B['rows']): r6.hit(nm, '有的行允许拆到两页')
            if not on(B['rows'][0]['el'].find(W + 'trPr/' + W + 'tblHeader')): r6.hit(nm, '没有设“重复标题行”')
            if nx is not None and nx.t and nx.kind in ('text', 'item') and not near(lead(nx, 'before'), 120, 12): r8.hit(nm, '后面的%s段前是 %s 磅' % (quote(nx), pt(lead(nx, 'before') / 20.0)))

    # ------------------------------------------------------------ 六 公式
    def equation(self):
        C = '公式'; d, rule, where = self.d, self.rep.rule, self.where; self.eq, count = {}, {}
        r1 = rule(C, '公式的编号', '从 1 起连续编，用全角括号，如“（3）”' if REPORT else '每章从 1 起连续编，用全角括号，如“（2-3）”'); r2 = rule(C, '公式排法', '单独一行，公式居中、编号靠右，用一个居中制表位和一个右对齐制表位')
        r3 = rule(C, '公式的间距', '段前段后各 0.5 行（6 磅）'); r4 = rule(C, '公式编辑工具', 'MathType'); r5 = rule(C, '符号解释', '公式下一行顶格写“式中：”，写成“符号 —— 释义”，用“；”隔开，末尾用句号')
        for P in d.paras:
            if P.kind != 'eq': continue
            if P.eq is None: r1.hit('%s，%s后面' % (P.part['name'], quote(d.paras[P.i - 1])), '单独一行的公式没有编号', LOOK); continue
            (c, n), w = P.eq, where(P); want = count.get(c, 0) + 1; m = EQNO.search(P.text); tabs = {t[0] for t in P.p.get('tabs', [])}
            if (c, n) in self.eq: r1.hit(w, '重号了')
            elif n != want: r1.hit(w, '编号不连续，按顺序应是（%s）' % tag('', c, want))
            if P.part['key'] == 'chapter' and c and c != P.part['n']: r1.hit(w, '放在第 %d 章里，章号却是 %d' % (P.part['n'], c))
            count[c] = max(n, want - 1); self.eq[c, n] = P
            if m.group(1) + m.group(4) != '（）': r1.hit(w, '编号用了半角括号')
            if P.text.count('\t') < 2 or 'center' not in tabs or not tabs & {'right', 'end'}: r2.hit(w, '不是用两个制表位定位的' + ('，像是敲空格排的' if re.search(r' {4,}', P.text) else ''))
            b, a = lead(P, 'before'), lead(P, 'after')
            if not near(b, 120, 24) or not near(a, 120, 24): r3.hit(w, '段前 %s 磅、段后 %s 磅' % (pt(b / 20.0), pt(a / 20.0)))
            if line_of(P)[0] == 'exact': r3.hit(w, '行距是固定值，公式可能被截掉')
        ps = [P for P in d.paras if any(o['kind'] == 'omml' or (o['kind'] == 'eq' and 'DSMT' not in o['prog']) for o in P.objs)]
        if ps: r4.hit('共 %d 段，如%s' % (len(ps), where(ps[0])), '公式是用 Word 自带的或旧的公式编辑器做的')
        r = rule(C, '变量用斜体', '变量斜体，全文写法一致'); syms = set()
        for P in d.paras:
            if P.kind != 'where': continue
            w = where(P)
            if not near(first_line(P), 0, .05) or left_ind(P): r5.hit(w, '没有顶格')
            if not P.t.startswith('式中：'): r5.hit(w, '开头不是“式中：”')
            if '——' not in P.t: r5.hit(w, quote(P) + '没有用“——”连接符号和释义')
            elif re.search(r'[^\s—]——|——[^\s—]', P.masked): r5.hit(w, '“——”两边要各空一格')
            if not re.search('[。%s]$' % MASK, P.masked.strip()): r5.hit(w, '末尾不是句号')
            for m in re.finditer(r'(?:^式中：|；)\s*([^；—]{1,12}?)\s*——', P.masked):
                s = [(P.text[i], P.fmt[i]) for i in range(*m.span(1))]
                base, sub = ''.join(c for c, f in s if not f.get('va')), ''.join(c for c, f in s if f.get('va'))
                if re.match('^[A-Za-zα-ωΑ-Ω]$', base):
                    if s[0][1].get('i'): syms.add((base, sub))
                    else: r.hit(w, '“%s”是正体' % m.group(1))
        # 单个字母当变量用的：希腊字母、“式中”解释过的、别处排成斜体的、后面紧跟等号的，都应当是斜体
        ps = self.zh + [P for P in d.paras if P.part['key'] in ('abs_en', 'symbols')]; seen, found = collections.Counter(), []
        for P in ps:
            t = P.text
            for i, (ch, f) in enumerate(zip(P.chars, P.fmt)):
                if f.get('va') or f.get('sym') or not re.match('[A-Za-zα-ω]', ch) or ch == 'π': continue
                near_ = [k for k in (i - 1, i + 1) if 0 <= k < len(t) and re.match('[A-Za-zα-ωΩ]', t[k]) and not P.fmt[k].get('va') and bool(P.fmt[k].get('i')) == bool(f.get('i'))]
                if near_: continue
                sub = ''.join(t[k] for k in itertools.takewhile(lambda k: P.fmt[k].get('va') == 'subscript', range(i + 1, len(t))))
                if f.get('i'): seen[ch, sub] += 1
                else: found.append((P, i, ch, sub))
        for P, i, ch, sub in found:
            t, q = P.text, quote(P, i, i + 1 + len(sub)); before, after = t[:i], t[i + 1 + len(sub):]; greek = 'α' <= ch <= 'ω'
            if re.match('[-‑–′\'’]', after) and not sub or re.search(r'\d[ \u00a0]*$|[/·][ \u00a0]*$', before) or re.search(r'[A-Za-z0-9)）][-‑–.]$', before): continue
            if sub and ((ch, sub) in syms or seen[ch, sub]): r.hit(where(P), q + '里的 %s%s 是正体，别处是斜体' % (ch, sub))
            elif greek: r.hit(where(P), q + '里的 %s 是正体' % (ch + sub))
            elif not sub and re.match(r'[ \u00a0]*[=≈≤≥<>∝]', after): r.hit(where(P), q + '里的 %s 是正体' % ch)
            elif not sub and ((ch, '') in syms or seen[ch, ''] > 2) and re.search(r'(?:^|[%s，。；：、（][ \u00a0]*)$' % HAN, before) and re.match(r'[ \u00a0]*(?:$|[%s，。；：、）])' % HAN, after): r.hit(where(P), q + '里的 %s 是正体，别处是斜体；它在这里不是变量的不用改' % ch, LOOK)

    # ------------------------------------------------------------ 正文里提到图、表、公式
    def mention(self):
        C = '提到图、表、公式'; rule, where = self.rep.rule, self.where; ps = [P for P in self.zh if P.kind in ('text', 'item', 'where', 'cell')]
        r1 = rule(C, '提到的都存在', '正文提到的图、表、公式都要有'); r2 = rule(C, '每个图、表都提到', '正文里都要提到，先提到再出现')
        r3 = rule(C, '图号、表号的写法', '写成“图2-5”“表3-1”，字和编号之间不空格，中间用“-”'); r4 = rule(C, '提到分图', '写成“图3-8 (a)”，编号和半角括号之间加一个不间断空格'); r9 = rule(C, '分图括号后面的空格', '推荐规范：“)”和后面的汉字之间加一个不间断空格', REC)
        r5 = rule(C, '提到公式', '写成“式（2-3）”或“公式（2-3）”，全文只用一种'); r6 = rule(C, '用交叉引用', '图号、表号、公式号用 Word 交叉引用')
        r7 = rule(C, '图表不跨节', '图表紧跟提到它的文字，不跨节', LOOK); r8 = rule(C, '公式写“式”', '推荐规范：写“式（2-3）”，不写“公式（2-3）”', REC)
        said, plain, way = {}, [], collections.Counter()
        def by_hand(P, a, b): return not any(P.fld[i] or P.fmt[i].get('link') for i in range(a, b))
        for P in ps:
            w = where(P)
            for m in re.finditer(r'(?<!附录)(?<![A-Z]-)(?<![代发])(图|表)([ \u00a0]*)(\d*?)([-–—‑.])?(\d+)(?!\d|[\d.]*\s*[节个种类组章张])' if REPORT else r'(?<!附录)(?<![A-Z]-)(图|表)([ \u00a0]*)(\d+)([-–—‑.])(\d+)(?![\d.]*\s*节)', P.masked):
                k, c, n = m.group(1), num(m.group(3)), int(m.group(5)); tail = P.masked[m.end():]
                if m.group(2) or (m.group(4) or '-') not in '-‑': r3.hit(w, quote(P, *m.span()))
                if (c, n) not in self.cap[k]: r1.hit(w, quote(P, *m.span()) + '：没有' + tag(k, c, n))
                said.setdefault((k, c, n), []).append(P)
                if by_hand(P, m.start(5), m.end()): plain.append((P, m))
                s = re.match(r'([ \u00a0]*)([(（])([a-z])([^()（）]*)([)）])', tail)
                if s and (s.group(1) != '\u00a0' or s.group(2) + s.group(5) != '()'): r4.hit(w, quote(P, m.start(), m.end() + s.end()))
                elif re.match(r'[a-z](?![a-zA-Z])', tail): r4.hit(w, quote(P, m.start(), m.end() + 1))
                if s and re.match('[ ]?[%s]' % HAN, tail[s.end():]): r9.hit(w, quote(P, m.start(), m.end() + s.end() + 1) + '：“)”和后面的汉字之间要有一个不间断空格')
                s = re.match(r'(?:[ \u00a0]*\([a-z]\))?\s*([~～、和与及至到])\s*[图表]?(\d*?)-?(\d+)' if REPORT else r'(?:[ \u00a0]*\([a-z]\))?\s*([~～、和与及至到])\s*[图表]?(\d+)-(\d+)', tail)
                if s:      # “图2-1 ~ 图2-3”“图2-1、2-2”
                    c2, n2 = num(s.group(2)), int(s.group(3))
                    for x in (range(n, n2 + 1) if s.group(1) in '~～至到' and c2 == c else [n2]): said.setdefault((k, c2, x), []).append(P)
            for m in re.finditer(r'(公式|式)([ \u00a0]*)([（(])\s*(\d*?)([-–—‑.])?(\d+)\s*([)）])' if REPORT else r'(公式|式)([ \u00a0]*)([（(]?)\s*(\d+)([-–—‑.])(\d+)\s*([)）]?)', P.masked):
                c, n = num(m.group(4)), int(m.group(6)); way[m.group(1)] += 1
                if m.group(3) + m.group(7) != '（）' or m.group(2) or (m.group(5) or '-') not in '-‑': r5.hit(w, quote(P, *m.span()))
                if (c, n) not in self.eq: r1.hit(w, quote(P, *m.span()) + '：没有公式（%s）' % tag('', c, n))
                if by_hand(P, m.start(6), m.end(6)): plain.append((P, m))
                if m.group(1) == '公式': r8.hit(w, quote(P, *m.span()))
        if len(way) > 1: r5.hit('整篇', '“式”用了 %d 次，“公式”用了 %d 次' % (way['式'], way['公式']))
        if plain: r6.hit('共 %d 处，如%s' % (len(plain), where(plain[0][0])), quote(plain[0][0], *plain[0][1].span()) + '是手打的编号')
        for k in '图表':
            for (c, n), P in self.cap[k].items():
                if P.part['key'] != 'chapter': continue
                L = said.get((k, c, n)); w = tag(k, c, n)
                if not L: r2.hit(w, '正文里没有提到')
                elif L[0].i > P.i: r2.hit(w, '先出现，后面才提到（%s）' % where(L[0]))
                elif not any(Q.head is P.head for Q in L if Q.i < P.i): r7.hit(w, '在 %s 里提到，却放在 %s 里' % tuple(H.num + ' 节' if H is not None and '.' in H.num else '章首' if H is None or not H.level else '“%s%s”' % (H.num, H.title) for H in (L[0].head, P.head)))

    # ------------------------------------------------------------ 七 数字和单位
    def number(self):
        C = '数字和单位'; rule, where, scan = self.rep.rule, self.where, self.scan; tx = [P for P in self.zh if P.part['key'] != 'ack']
        pre = r'(?<![A-Za-z0-9.\-–图表式])'; notcell = lambda P, m: P.kind != 'cell'
        r = rule(C, '数值和单位之间', '空一格，如“25 ℃”“20 mm”')
        scan(r, tx, pre + r'\d+(?:\.\d+)?(?:[kMGmμµnp](?:mol|Hz|Pa|eV|V|W|A|Ω|J|S|g)|mol|Hz|Pa|eV|Ω|[μµnckm]m|mL|min|dB|℃)(?![A-Za-z])')
        scan(r, tx, pre + r'\d+(?:\.\d+)?[VWJKhsgLm](?![A-Za-z0-9\-])', '', None, LOOK)
        r = rule(C, '百分号、角度', '用半角，前面不空格'); scan(r, tx, r'\d[ \u00a0]+[%°％](?!·)'); scan(r, tx, r'\d ?%(?=·)', '“%”在复合单位里，和数值之间要有一个不间断空格'); scan(r, tx, '％', '用了全角百分号')
        den = r'(?:[kmμµ]?(?:mol|g|L|K)|[μµnck]?m[23]?|h|min|s|d|℃)(?![A-Za-z])'
        scan(rule(C, '复合单位', '用负指数，不用斜线，如 mol·L⁻¹'), tx, r'(?<![A-Za-z/])(?:[kMmμµ]?(?:mol|g|J|W|S|V|A|N|L|Pa|Ω)|[μµnck]?m[23]?|℃|K)/\(?' + den)
        r = rule(C, '数值范围', '用半角“~”，两侧各空一格，有单位的两端都写，如“5 mm ~ 15 mm”'); u = r'(?:%s|%%)(?![A-Za-z])' % UNIT
        scan(r, tx, r'\S?\s*[～∼]\s*\S?', '用了全角的“～”'); scan(r, tx, r'\S~|~\S', '“~”两侧要各空一格')
        scan(r, tx, r'(?<![\d.\-–])[−-]?\d[\d.]*\s*[~～∼]\s*[−-]?\d[\d.]*\s*' + u, '前一个数没有写单位', lambda P, m: P.kind != 'cell' and not P.fmt[m.start() + (P.text[m.start()] in '−-')].get('va'))
        scan(r, tx, r'(?<![\d.\-–图表式（(\[A-Za-z])\d+(?:\.\d+)?\s*%s?\s*[-–—]\s*\d+(?:\.\d+)?\s*%s' % ('(?:%s)' % u, u), '范围没有用“~”', lambda P, m: not any(f.get('va') for f in P.fmt[m.start():m.end()]))
        scan(rule(C, '小数点前的 0', '要写'), tx, r'(?:(?<=[%s\s（~=<>])|^)\.\d' % HAN)
        r = rule(C, '负号', '用“−”，不用连字符“-”'); scan(r, tx, r'(?:(?<=[%s（(~=<>≤≥\s])|^)(?<![图表式录])-(?=\d)(?!\d+-)' % HAN)
        scan(rule(C, '负号前面的空格', '推荐规范：和前面的汉字之间加一个不间断空格', REC), tx, r'(?<=[%s])[ ]?−(?=\d)' % HAN, '负号和前面的汉字之间没有不间断空格')
        scan(r, tx, r'-(?=\d)', '上标或下标里的负号用了连字符', lambda P, m: P.fmt[m.start()].get('va') and not (m.start() and P.fmt[m.start() - 1].get('va') and P.text[m.start() - 1] in '0123456789]'))
        r = rule(C, '乘号', '用“×”，两侧各空一格'); scan(r, tx, r'\d\s*[xX*＊]\s*\d'); scan(r, tx, r'\S×|×\S', '“×”两侧要各空一格')
        scan(rule(C, '比例', '用半角冒号，如 3:2:1'), tx, r'\d\s*[：∶]\s*\d')
        r = rule(C, '比较符号', '两侧各空一格；< > 用 Times New Roman，≤ ≥ 用宋体'); scan(r, tx, r'[^\s（(“][<>≤≥]|[<>≤≥]\S', '两侧要各空一格')
        scan(r, tx, '[≤≥]', '不是宋体', lambda P, m: not is_song(char_font(m.group(), P.fmt[m.start()]))); scan(r, tx, '[<>]', '不是 Times New Roman', lambda P, m: not is_tnr(char_font(m.group(), P.fmt[m.start()])))
        r = rule(C, '符号的字体', '×、·、−、℃ 用 Times New Roman；—— 用宋体')
        for s, ok, nm in (('×', is_tnr, 'Times New Roman'), ('·', is_tnr, 'Times New Roman'), ('−', is_tnr, 'Times New Roman'), ('——', is_song, '宋体')):
            bad = [(P, m) for P in tx for m in re.finditer(s, P.masked) if not ok(char_font(s[0], P.fmt[m.start()]))]
            if bad: r.hit('共 %d 处“%s”，如%s' % (len(bad), s, where(bad[0][0])), quote(bad[0][0], *bad[0][1].span()) + '，不是' + nm)
        r = rule(C, '摄氏度', '用“℃”，西文字体和中文字体都设成 Times New Roman；PDF 里实际嵌入的字体用 check_pages.py 查')
        bad = [(P, m) for P in tx for m in re.finditer('℃', P.masked) if not (is_tnr(P.fmt[m.start()].get('eastAsia')) and is_tnr(P.fmt[m.start()].get('hAnsi', P.fmt[m.start()].get('ascii'))))]
        if bad: r.hit('共 %d 处“℃”，如%s' % (len(bad), where(bad[0][0])), quote(bad[0][0], *bad[0][1].span()) + '，不是两种字体都设成 Times New Roman')
        two = [(P, m) for P in tx for m in re.finditer(r'[°º˚][ \u00a0]?C(?![A-Za-z])', P.masked)]
        if two and '℃' in self.all: r.hit('共 %d 处，如%s' % (len(two), where(two[0][0])), quote(two[0][0], *two[0][1].span()) + '用了“°”加“C”，别处是“℃”，要统一')
        r = rule(C, '撇号', '用“′”，紧跟字母，不放进上标')
        scan(r, tx, r"(?<=[A-Za-zα-ωΑ-Ω])[′'’]+", '放进了上标', lambda P, m: P.fmt[m.start()].get('va') == 'superscript')
        scan(r, tx, r"(?<![A-Za-zα-ωΑ-Ω])[A-Za-zα-ωΑ-Ω]['’](?![A-Za-z])", '不是“′”', lambda P, m: P.fmt[m.end() - 1].get('va') != 'superscript')
        r = rule(C, '单位写法统一', '全文只用一种，不混用中文单位和符号', LOOK)
        for z, s in (('小时', 'h'), ('分钟', 'min'), ('毫米', 'mm'), ('厘米', 'cm'), ('微米', 'μm'), ('摄氏度', '℃'), ('千克', 'kg'), ('毫升', 'mL')):
            if re.search(r'\d\s*%s(?![A-Za-z])' % s, self.all): scan(r, tx, r'\d\s*%s' % z, '别处用的是符号 ' + s)
        r = rule(C, '英文缩写', '第一次出现写“中文全称（缩写）”', LOOK); first, count = collections.OrderedDict(), collections.Counter()
        for P in self.T.main:
            for m in re.finditer(r'(?<![A-Za-z0-9\-/])[A-Z][A-Za-z]*[A-Z][A-Za-z]*(?![A-Za-z0-9])', P.masked):
                w = m.group()
                if len(w) <= 8 and not re.match(r'^(?:%s\d*)+$|^[IVX]+$|^[kMGT]Hz$|^[MGk]Pa$' % ELEMENT, w) and not any(P.fmt[i].get('va') or P.fmt[i].get('i') for i in range(*m.span())): first.setdefault(w, P); count[w] += 1
        bad = [w for w in first if count[w] > 1 and not re.search(r'（[^（）]*%s[^（）]*）' % re.escape(w), self.all)]
        if bad: r.hit('共 %d 个' % len(bad), '没找到带括号的写法：' + '、'.join('%s（%s）' % (w, where(first[w])) for w in bad[:12]) + ('等' if len(bad) > 12 else ''))

    # ------------------------------------------------------------ 八 参考文献
    def reference(self):
        C = '参考文献'; rule, where = self.rep.rule, self.where; refs = []
        if not self.T.by('refs'): return
        for P in self.T.by('refs')[0]['paras'][1:]:
            m = re.match(r'^\s*\[(\d+)\](\s*)(.*)$', P.text, re.S); a = re.match(r'\[(\d+)\]', P.label)
            if m: refs.append((int(m.group(1)), m.group(2), m.group(3).strip(), P))
            elif a and P.t: refs.append((int(a.group(1)), P.suff, P.t, P))
        r = rule(C, '文献编号', '从 [1] 起连续编')
        if not refs: r.hit('参考文献', '没找到以 [1] 开头的条目，这一类没法查', LOOK); return
        nums = [x[0] for x in refs]; nm = lambda n: '参考文献 [%d]' % n
        for i, n in enumerate(nums):
            if n != (nums[i - 1] + 1 if i else 1): r.hit(nm(n), '前一条是 [%d]' % nums[i - 1] if i else '第一条不是 [1]')
        real = [x for x in refs if '【' not in x[2]]; years = [max([int(y) for y in re.findall(r'(?<!\d)((?:19|20)\d\d)(?!\d)', x[2])] or [0]) for x in real]
        if real:
            top = max(years); new = sum(y > top - 5 for y in years); J = sum(bool(re.search(r'[\[［]J', x[2])) for x in real); F = sum(len(han(x[2])) < 4 for x in real)
            self.rep.info.append('参考文献 %d 篇：期刊 %d 篇，外文 %d 篇，%d 年以来 %d 篇' % (len(real), J, F, top - 4, new))
            r = rule(C, '文献数量', '硕士一般 30 篇以上，期刊不少于 20 篇，外文不少于 10 篇，以近 5 年为主')
            for a, b, c in ((len(real), 30, '一共'), (J, 20, '期刊'), (F, 10, '外文')):
                if a < b: r.hit('参考文献', '%s只有 %d 篇' % (c, a))
            if new * 2 < len(real): r.hit('参考文献', '近 5 年的有 %d 篇，不到一半' % new, LOOK)
        r = rule(C, '文献表格式', '五号，1.2 倍行距，编号顶格，后面用制表位，第二行起缩进两字'); sp = [n for n, gap, s, P in refs if '\t' not in gap]
        for n, gap, s, P in refs:
            bad = []; hang = left_ind(P) / 210.0; one = first_line(P) + hang
            if body_size(P) != 21: bad.append('字号是' + size_name(body_size(P)))
            if line_of(P) != ('auto', 288): bad.append(line_say(P))
            if not near(hang, 2, .35) or not near(one, 0, .35): bad.append('第一行缩进 %s 字，第二行起缩进 %s 字' % (pt(one), pt(hang)))
            if bad: r.hit(nm(n), '，'.join(bad))
        if sp: r.hit('、'.join('[%d]' % n for n in sp[:6]) + ('等 %d 条' % len(sp) if len(sp) > 6 else ''), '编号后面没有用制表位')
        r1 = rule(C, '文献类型标志', '题名后面写 [J]、[D]、[M] 等'); r2 = rule(C, '文献里的标点', '中文文献用全角；英文文献用半角，标点后空一格，卷号和括号之间不空'); r3 = rule(C, '文献末尾', '用句点结束')
        r4 = rule(C, '文献作者', '三人以内全列，超过三人列前三人，加“, et al”或“，等”；名的缩写不加点'); r5 = rule(C, '文献页码', '期刊要有页码，没有页码的写文章编号'); r6 = rule(C, '刊名缩写', '英文刊名用标准缩写，不加缩写点', LOOK)
        for n, gap, s, P in real:
            w, cn = nm(n), len(han(s)) >= 4; mk = re.search(r'[\[［]([A-Z]{1,2}(?:/[A-Z]{2})?)[\]］]', s)
            if not re.search('[．。.]$' if cn else r'\.$', s): r3.hit(w, '末尾没有句点')
            if cn: m = re.search(r'(?<=[%s\]］])\s*[,.:;](?!\d)|[\[\]]' % HAN, s); say = '中文文献里有半角标点'
            else: m = re.search('[，。；：（）．［］]', s); say = '英文文献里有全角标点'
            if m: r2.hit(w, say + '：“%s”' % s[max(0, m.start() - 8):m.end() + 4])
            m = None if cn else re.search(r'[,;](?=[A-Za-z])|\.(?=[A-Z][a-z]{2})|(?<=\d) \(\d|\](?=\w)', re.sub(r'https?://\S+', '', s))
            if m: r2.hit(w, '“%s”的空格不对' % s[max(0, m.start() - 8):m.end() + 6])
            if not mk: r1.hit(w, '没有类型标志'); continue
            au = re.split(r'．|(?<=[a-z]{2})\. |(?<= [A-Z])\. |(?<=[A-Z]{2})\. ', s[:mk.start()])[0]; many = re.search(r'et al|[，,\s]等', s[:mk.start()])
            k = len([x for x in re.split('[，,]', au) if x.strip() and not re.match(r'\s*(et al|等)', x)])
            if many and k != 3: r4.hit(w, '用了“%s”，前面列了 %d 人' % ('等' if cn else 'et al', k), LOOK)
            if not many and k > 3 and mk.group(1) in ('J', 'D', 'C'): r4.hit(w, '列了 %d 个作者，应只列前三人' % k)
            if re.search(r'\b[A-Z]\. ?[A-Z]\.|\b[A-Z]\.,', s[:mk.start()]): r4.hit(w, '名的缩写加了点：“%s”' % s[:28])
            if mk.group(1) != 'J': continue
            tail = re.sub(r'https?://\S+', '', s[mk.end():]); jn = tail.lstrip('.． ').split(',')[0]
            if not re.search(r'[:：]\s*[A-Za-z]*\d', tail): r5.hit(w, '没有页码或文章编号')
            if not cn and len(jn.split()) > 1 and re.search(r'\b(Journal|International|Engineering|Transactions|Science|Control|Materials|Research|Review)\b', jn): r6.hit(w, '“%s”没有缩写' % jn)
            elif not cn and re.search(r'[a-z]\.', jn): r6.hit(w, '“%s”有缩写点' % jn)
        r1 = rule(C, '引用标注的位置', '放在右上角，在标点前面；“文献[3]”这样当作词用时不放右上角'); r2 = rule(C, '同时引用几篇', '两篇写 [5, 6]，连续三篇以上写 [1–4]，其余写 [1, 3–5]')
        r3 = rule(C, '引用和文献表对得上', '引用过的必须列出，没引用的不能列'); r4 = rule(C, '编号按出现先后', '按正文第一次出现的先后编'); r5 = rule(C, '文献号用交叉引用', '用 Word 交叉引用'); seen, intext, hand = [], [], []
        for P in self.zh:
            if P.part['key'] in ('ack', 'abs_cn'): continue
            for m in re.finditer(r'\[(\d[\d\s,，、–—~\-]*)\]', P.text):
                v, sup, w, q, before = m.group(1), P.fmt[m.start()].get('va') == 'superscript', where(P), quote(P, *m.span()), P.text[:m.start()]; L = []
                for x in re.split('[,，、]', v):
                    y = [int(z) for z in re.findall(r'\d+', x)]
                    if y: L += range(y[0], y[-1] + 1) if len(y) > 1 and 0 < y[-1] - y[0] < 80 else y[:1]
                if not sup and (0 in L or not L or max(L) > max(nums) + 20): continue      # 多半是数值区间，不是文献
                word = re.search(r'(?:^|[，。；、（]|如|据|由|与|和|在|见)文献\s*$', before)
                if not sup and not re.search(r'文献\s*$', before): r1.hit(w, q + '：没有放在右上角')
                if sup and word: r1.hit(w, q + '：当作词用，不该放右上角', LOOK)
                if sup and re.search('[。，；：]$', before): r1.hit(w, q + '：标在标点后面了')
                S, g, i = sorted(set(L)), [], 0
                while i < len(S):
                    j = i
                    while j + 1 < len(S) and S[j + 1] == S[j] + 1: j += 1
                    g += ['%d–%d' % (S[i], S[j])] if j - i >= 2 else [str(x) for x in S[i:j + 1]]; i = j + 1
                if v.replace('\u00a0', ' ') != ', '.join(g): r2.hit(w, q + '：应写 [%s]' % ', '.join(g))
                for x in L:
                    if x not in nums: r3.hit(w, q + '：文献表里没有 [%d]' % x)
                    elif x not in seen: seen.append(x)
                    if x in nums and P.kind != 'cap' and x not in intext: intext.append(x)
                if not any(P.fld[i] or P.fmt[i].get('link') for i in range(*m.span())): hand.append((P, m))
        for n in nums:
            if n not in seen: r3.hit(nm(n), '正文里没有引用')
        top = 0
        for x in intext:      # 图题里的不算，图的位置会动
            if x < top: r4.hit(nm(x), '正文里第一次出现在 [%d] 后面，编号却更小' % top)
            top = max(top, x)
        if hand: r5.hit('共 %d 处，如%s' % (len(hand), where(hand[0][0])), quote(hand[0][0], *hand[0][1].span()) + '是手打的编号')

    # ------------------------------------------------------------ 九 封面和后置部分
    def back(self):
        C = '封面和后置部分'; T, rule = self.T, self.rep.rule; pg = {k: [P for q in T.by(k) for P in q['paras'] if P.t] for k in ('title_cn', 'title_en', 'committee')}
        cut = next((i + 1 for i, P in enumerate(pg['title_cn']) if i > 2 and re.search(r'\d{4}\s*年', P.t)), len(pg['title_cn']))
        cnp, enp = pg['title_cn'][:cut], pg['title_cn'][cut:] + pg['title_en']      # 英文题名在“A thesis submitted to”上面
        def title(ps): return next((P for P in ps if any(f.get('b') for f in P.fmt) and (body_size(P) or 0) >= 28 and not re.search('答辩委员会$|学位论文$', nospace(P.t))), None)
        def shape(P): return [] if body_size(P) == 32 and P.p.get('jc') == 'center' else ['字号是%s，%s' % (size_name(body_size(P)), JC.get(P.p.get('jc', 'left')))]
        P = title(cnp); name = P.t if P is not None else ''; r = rule(C, '中文题名', '不超过 35 个汉字，三号，加粗，居中')
        if P is None: r.hit('中文题名页', '没找到加粗的题名')
        else:
            if len(han(P.masked)) > 35: r.hit('中文题名页', '有 %d 个汉字' % len(han(P.masked)))
            for s in shape(P): r.hit('中文题名页', s)
        P = title(enp); r = rule(C, '英文题名', '三号，加粗，居中，实词首字母大写')
        if P is not None:
            for s in shape(P): r.hit('英文题名页', s)
            bad = [w for w in re.findall(r"[A-Za-z][A-Za-z\-']*", re.sub('【.*?】', '', P.t)) if w[0].islower() and len(w) > 3 and w not in ('from', 'with', 'into', 'over', 'under', 'between', 'among', 'using', 'during', 'within', 'through')]
            if bad: r.hit('英文题名页', '%s 要大写' % '、'.join(bad))
        P = title(pg['committee']); r = rule(C, '题名一致', '答辩委员会页的题名与题名页相同')
        if P is not None and name and '【' not in name + P.t and nospace(P.t) != nospace(name): r.hit('答辩委员会页', '写的是“%s”' % P.t)
        r = rule(C, '日期', '中文题名页的月份写两位数，如“2021年01月”')
        for P in cnp:
            if re.search(r'\d{4}\s*年\s*\d\s*月', P.t): r.hit('中文题名页', quote(P))
        for q in T.by('achieve'):
            r = rule(C, '研究成果', '单独从 [1] 起连续编号'); L = [int(m.group(1)) for P in q['paras'][1:] for m in [re.match(r'\s*\[(\d+)\]', P.label or P.text)] if m]
            if not nospace(''.join(P.t for P in q['paras'][1:])).strip('\u200b\ufeff\u2060'): r.hit('研究成果', '这一页是空的，留着模板的提示或者写上成果')
            elif not L or L != list(range(1, len(L) + 1)): r.hit('研究成果', '编号是 ' + '、'.join('[%d]' % x for x in L) if L else '没有 [1] 这样的编号')
        for q in T.by('reviewers'):
            r = rule(C, '评阅人名单', '先写“本学位论文共接受×位专家评阅，其中常规评阅人×名，名单如下：”')
            if not any(re.search('本学位论文共接受.*位专家评阅，其中常规评阅人.*名，名单如下：', nospace(P.t)) for P in q['paras']): r.hit('评阅人名单', '没有这句话，或者文字不一样')
        if T.by('declare'):
            known = declare_text(); r = rule(C, '声明原文', '用学校文件，一字不改') if known else None; full = nospace(''.join(P.t for q in T.by('declare') for P in q['paras']))
            if not known: self.rep.info.append('声明没有和学校的原文核对：没有找到“声明.txt”')
            for s in known:
                if s not in full: r.hit('声明', '找不到原文“%s…”，可能改过或漏了' % s[:18])

    # ------------------------------------------------------------ 十 交稿前
    def final(self):
        C = '交稿前'; d, rule, where = self.d, self.rep.rule, self.where; marks = {at(e, 'name') for e in d.root.iter(W + 'bookmarkStart')}; tested = set()
        r = rule(C, '交叉引用没有坏', '没有“错误！未找到引用源”')
        for P in d.paras:
            m = re.search(r'错误[！!]\s*(未|文档|超链接)|Error[!:]? ?(Reference|Bookmark)', P.text)
            if m: r.hit(where(P), quote(P, *m.span())); continue
            for i, c in enumerate(P.fld):
                if c is None or id(c) in tested: continue
                tested.add(id(c)); m = re.match(r'\s*(?:REF|PAGEREF)\s+"?([^\s"]+)', c['code'])
                if m and m.group(1) not in marks: r.hit(where(P), quote(P, i, i + 1) + '指向的位置已经不在了，一更新就会报错')
        r = rule(C, '批注和修订', '全部清除'); cs = d.xml('word/comments.xml'); n = len(cs.findall(W + 'comment')) if cs is not None else 0
        if n: r.hit('整篇', '还有 %d 条批注' % n)
        if sum(d.revisions.values()): r.hit('整篇', '还有修订痕迹：' + '，'.join('%s %d 处' % x for x in d.revisions.items() if x[1]))
        if d.settings is not None and on(d.settings.find(W + 'trackRevisions')): r.hit('整篇', '修订功能还开着')
        r = rule(C, '占位文字和提示框', '说明文字、提示框和占位文字删干净'); left = collections.OrderedDict()
        for P in d.paras:
            for m in re.finditer(r'【[^】]*】|(?<![A-Za-z])[Xx]{3,}(?![A-Za-z])|×{2,}|阅后删除', P.text): left.setdefault(P.part['name'], []).append(m.group())
        for k, v in left.items(): r.hit(k, '还有 %d 处，如“%s”' % (len(v), v[0][:24]))
        for P, s in d.boxes: r.hit(where(P), '有文本框“%s”' % s[:24])
        r = rule(C, '隐藏文字和底色', '不留隐藏文字和标记底色')
        for P in d.paras:
            for key, say in (('vanish', '是隐藏文字'), ('hl', '有标记底色')):
                i = next((i for i, f in enumerate(P.fmt) if f.get(key) not in (None, False, 'none') and P.text[i].strip()), None)
                if i is not None: r.hit(where(P), quote(P, i, i + 1) + say)


def declare_text():
    """学校的声明原文，用户放在“用户文件夹/.chinese-thesis-writing/声明.txt”，一行一段。没有的不核对。"""
    f = os.path.join(os.path.expanduser('~'), '.chinese-thesis-writing', '声明.txt')
    if not os.path.isfile(f): return []
    with open(f, encoding='utf-8-sig') as h: return [s for s in (nospace(x) for x in h) if s and '（签名）' not in s]


def dpi(d, o):
    """位图按现在的大小，每英寸有多少点。"""
    f = o.get('file')
    if not f or f not in d.names or not o['w']: return None
    b, w = d.z.read(f), 0
    if b[:8] == b'\x89PNG\r\n\x1a\n': w = struct.unpack('>I', b[16:20])[0]
    elif b[:2] == b'\xff\xd8':
        i = 2
        while i + 9 < len(b):
            if b[i] != 0xff: i += 1; continue
            if 0xc0 <= b[i + 1] <= 0xcf and b[i + 1] not in (0xc4, 0xc8, 0xcc): w = struct.unpack('>H', b[i + 7:i + 9])[0]; break
            if b[i + 1] == 0xff: i += 1; continue
            i += 2 + struct.unpack('>H', b[i + 2:i + 4])[0]
    return w / (o['w'] / 2.54) if w else None


def table_lines(d, B):
    """看三线表的线对不对，返回问题。"""
    def bd(e, tag):
        x = e.find(tag) if e is not None else None
        return {{'start': 'left', 'end': 'right'}.get(local(y), local(y)): 0 if at(y, 'val') in ('nil', 'none') else num(at(y, 'sz'), 4) for y in (x if x is not None else [])}
    pr, rows = B['el'].find(W + 'tblPr'), B['rows']; n = len(rows); T, first = {}, {}
    for s in d.chain(at(pr.find(W + 'tblStyle') if pr is not None else None, 'val')):
        el = d.styles[s]['el']; T.update(bd(el.find(W + 'tblPr'), W + 'tblBorders'))
        for c in el.findall(W + 'tblStylePr'):
            if at(c, 'type') == 'firstRow': first.update(bd(c.find(W + 'tcPr'), W + 'tcBorders'))
    T.update(bd(pr, W + 'tblBorders')); ex = [dict(T, **bd(r['el'].find(W + 'tblPrEx'), W + 'tblBorders')) for r in rows]
    own = [[dict(first if i == 0 else {}, **bd(c['el'].find(W + 'tcPr'), W + 'tcBorders')) for c in r['cells']] for i, r in enumerate(rows)]
    def most(v): return collections.Counter(v).most_common(1)[0][0] if v else 0
    def edge(i):
        """第 i 行下面那条线有多粗，0 是顶线。单元格自己的线压过整张表的线。"""
        L = []
        if i < n: L.append(most([c.get('top') for c in own[i]]))
        if i > 0: L.append(most([c.get('bottom') for c in own[i - 1]]))
        L = [x for x in L if x is not None]
        return max(L) if L and max(L) else 0 if L and 0 < i < n else ex[min(i, n - 1)].get('top' if i == 0 else 'bottom' if i == n else 'insideH', 0)
    say = lambda v: '是 %s 磅' % pt(v / 8.0) if v else '没有'; bad = []
    for i, nm in ((0, '顶线'), (n, '底线')):
        if edge(i) != 12: bad.append(nm + say(edge(i)))
    inner = [i for i in range(1, n) if edge(i)]; head = inner[0] if inner and inner[0] <= 3 else None
    if n > 1 and (head is None or edge(head) != 8): bad.append('表头下面的线' + say(edge(head) if head else 0))
    extra = [i for i in inner if i != head]
    if extra: bad.append('第 %s 行下面多了横线' % '、'.join(map(str, extra[:4])) + ('等 %d 条' % len(extra) if len(extra) > 4 else ''))
    if any(e.get(s) for e in ex for s in ('left', 'right', 'insideV')) and not all(c.get('left') == 0 or c.get('right') == 0 for r in own for c in r) or any(c.get(s) for r in own for c in r for s in ('left', 'right')): bad.append('有竖线')
    return bad


def guess_lines(P, room):
    """按字宽估算这一段在宽 room（twip）的格子里排几行。"""
    size = (body_size(P) or 21) * 10; n, x = 1, 0; t = list(zip(P.chars, P.fmt))
    def wide(ch, f): return size * (1 if ord(ch) >= 0x2e80 else .25 if ch in ' \u00a0' else .28 if ch in '/·.,:;()' else .5) * (.65 if f.get('va') else 1)
    atoms = []
    for i, (ch, f) in enumerate(t):
        if ch in ' /' and i and ord(t[i - 1][0]) >= 0x2e80: x0 = size * .25       # 汉字和西文之间 Word 自动加的空
        else: x0 = 0
        if ch == ' ' or ord(ch) >= 0x2e80 or not atoms or atoms[-1][1]: atoms.append([wide(ch, f) + x0, ch == ' ' or ord(ch) >= 0x2e80, ch == ' '])
        else: atoms[-1][0] += wide(ch, f) + x0
    for wd, cut, gap in atoms:
        if x and x + wd > room * (1 if cut else .97) and not gap: n, x = n + 1, 0
        x += wd
    return n


NOT_CHECKED = [
    ('要看真实分页的', '每页页底的留白、图表落在哪一页、标题是否落在页底、表有没有跨页、目录页码与实际页码是否一致、题名和标题转行、是否真的从奇数页开始。页底留白、页眉下面的线和拆到两行的图号、单位、“——”用 check_pages.py 查，其余在 Word 里更新目录后逐页看 PDF'),
    ('图片里面的内容', '图内的字体字号、坐标框、坐标轴标题、单位、图例、比例尺、配色、线宽和刻度，分图对不对齐，坐标框是否居中'),
    ('MathType 公式里面', '公式里的字体字号、正体斜体、分数大小、长公式在哪里换行'),
    ('要懂内容才能判断的', '同一个符号是否只表示一个量、释义对不对、图题是否一看就懂、英文译得对不对'),
    ('学校文件', '题名页类型选得对不对、学科名称在不在学校目录里、会议决议与决议书是否一致、盲审稿该隐去的内容'),
    ('参考文献的真假', '作者、年份、卷期页码是否属实，刊名缩写是否标准，人名的写法'),
    ('主要符号表和附录', '符号的排序，附录里的图表编号'),
    ('PDF', '文字重叠、图被截断、字体有没有全部嵌入')]


def render(rep, path, every):
    lv3 = ((MUST, '要改的'), (REC, '和推荐规范不一样的'), (LOOK, '拿不准，请看一眼的'))
    for v in rep.items.values(): v['hits'] = list(collections.OrderedDict.fromkeys(v['hits']))
    tot = {lv: sum(len(v['hits']) for k, v in rep.items.items() if k[0] == lv) for lv, _ in lv3}
    o = ['# 格式检查报告', '', '文件：' + os.path.basename(path), '']
    o += ['- %s：%d 类，%d 处' % (t, sum(k[0] == lv for k in rep.items), tot[lv]) for lv, t in lv3] + ['- ' + x for x in rep.info]
    o += ['', '只报告，没有改稿。“第几段”从所在小节的标题往下数，图题、表题、公式各算一段，表格里的字不算。', '']
    for i, (lv, t) in enumerate(lv3):
        o += ['## %s、%s' % ('一二三'[i], t), '']; ks = [k for k in rep.items if k[0] == lv]
        if not ks: o += ['没有。', '']
        for cat in collections.OrderedDict.fromkeys(k[1] for k in ks):
            o += ['### ' + cat, '']
            for k in ks:
                if k[1] != cat: continue
                v = rep.items[k]; same = collections.OrderedDict()
                for w, now in v['hits']: same.setdefault(now, []).append(w)      # 说法一样的并成一条
                rows = ['- %s：%s' % ('、'.join(L if every else L[:6]) + ('等 %d 处' % len(L) if len(L) > 6 and not every else ''), now) for now, L in same.items()]
                o += ['**%s**（规定：%s）' % (k[2], v['spec']), ''] + (rows if every else rows[:8])
                if len(rows) > 8 and not every: o.append('- 另有 %d 条，运行时加 --all 可以全部列出' % (len(rows) - 8))
                o.append('')
    bad = {(k[1], k[2]) for k in rep.items}; ok = collections.OrderedDict()
    for c, n in rep.done:
        if (c, n) not in bad: ok.setdefault(c, []).append(n)
    o += ['## 四、查过，没发现问题的', ''] + ['- %s：%s' % (c, '、'.join(v)) for c, v in ok.items()] + ['', '## 五、没有查的', '', '这些脚本看不出来，要人来看：', '']
    return '\n'.join(o + ['- %s：%s' % x for x in NOT_CHECKED] + ['']), tot


def main():
    for s in (sys.stdout, sys.stderr):
        try: s.reconfigure(encoding='utf-8', errors='replace')
        except AttributeError: pass
    ap = argparse.ArgumentParser(description='查学位论文 Word 稿的格式，只报告，不改稿')
    ap.add_argument('docx', help='要查的论文'); ap.add_argument('-o', '--out', help='报告放哪里，默认放在论文旁边')
    ap.add_argument('--all', action='store_true', help='每一处都列出来'); ap.add_argument('--degree', choices=['硕士', '博士'], help='不写就按题名页认')
    ap.add_argument('--report', action='store_true', help='普通报告，用的是自带的通用版式')
    ap.add_argument('--basic', action='store_true', help='版面照用户给的模板排的，只查变量斜体、字体混杂、编号、引用这些换了模板也成立的；普通报告的图、表从头连着编号的，和 --report 一起用')
    ap.add_argument('--abstract', type=int, default=0, metavar='字数', help='中文摘要定好的字数，如 1600；不写就按学校的规定查')
    a = ap.parse_args()
    global REPORT, ABSTRACT, BASIC
    REPORT, ABSTRACT, BASIC = a.report, a.abstract, a.basic
    if REPORT: by_order()
    if a.docx.lower().endswith('.doc'): sys.exit('这是旧版 .doc，请在 Word 里另存为 .docx 再查。')
    try: d = Doc(a.docx)
    except FileNotFoundError: sys.exit('找不到文件：' + a.docx)
    except PermissionError: sys.exit('读不了这个文件，请先在 Word 里把它关掉：' + a.docx)
    except (zipfile.BadZipFile, KeyError, ValueError, ET.ParseError): sys.exit('打不开：%s。它不是正常的 .docx 文件，可能损坏或加了密码。' % a.docx)
    front = nospace(''.join(P.t for P in d.paras[:60]))
    degree = a.degree or ('博士' if '博士学位论文' in front and '硕士学位论文' not in front else '硕士')
    rep = Report(); Checker(d, Thesis(d), rep, degree).run(); text, tot = render(rep, a.docx, a.all)
    out = a.out or os.path.splitext(a.docx)[0] + '_格式检查.md'
    if os.path.abspath(out) == os.path.abspath(a.docx): sys.exit('报告不能和论文同名。')
    with open(out, 'w', encoding='utf-8-sig') as f: f.write(text)
    print('要改的 %d 处，和推荐规范不一样的 %d 处，请看一眼的 %d 处。\n报告：%s' % (tot[MUST], tot[REC], tot[LOOK], os.path.abspath(out)))


if __name__ == '__main__': main()
