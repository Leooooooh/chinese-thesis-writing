# -*- coding: utf-8 -*-
"""公式转 MathType 的前后两步；中间那一步由 mathtype.ps1 调 Word 和 MathType 来做。只用 Python 自带的库。

  python mathtype.py mark 旧稿.docx 新稿.docx    把稿子里 Word 自带的公式换成记号，另存；公式的内容存进“新稿.公式.json”
                                               （build_docx.py 排出来的稿子已经是记号，不用这一步）
  python mathtype.py verify 论文.docx           转完以后核对：个数、字符、分式和根号，和原来的公式逐个比
verify 退出码是 0 才算全部转成。
"""
import io, json, os, re, struct, sys, zipfile
from collections import Counter
import xml.etree.ElementTree as ET
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_docx as B, gate

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'; M = '{%s}' % B.MNS
O = '{urn:schemas-microsoft-com:office:office}'; V = '{urn:schemas-microsoft-com:vml}'; R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
TAG = re.compile(r'@@EQ\d{4}@@')
def side(docx): return os.path.splitext(docx)[0] + '.公式.json'

# ---------------------------------------------------------------- Word 公式写回 LaTeX
BACK = {v: '\\' + k for k, v in B.SIGN.items() if k not in ('ne', 'leq', 'geq', 'dots', 'star', 'rightarrow', 'degree', 'ast', 'mid', 'prime', 'circ')}
BACK.update({v: '\\' + k for k, v in B.GREEK.items() if k not in ('epsilon', 'phi')})
BACK.update({'−': '-', '∣': '|', '∗': '*', '⋅': '\\cdot', '′': "'", '″': "''", '°': '^{\\circ}', '%': '\\%', '#': '\\#', '&': '\\&', '{': '\\{', '}': '\\}', '\u2009': '\\,', '\u2003': '\\quad ', '\u00a0': '\\ ', '\u2061': '', '\u200b': '', 'ϕ': '\\phi', 'ϵ': '\\epsilon'})
ACC = {'\u0302': 'hat', '^': 'hat', '\u0303': 'tilde', '~': 'tilde', '\u0305': 'bar', '¯': 'bar', '\u0307': 'dot', '\u0308': 'ddot', '\u20d7': 'vec', '→': 'vec'}
class Cannot(Exception): pass
def esc(t):
    o = ''
    for c in t:
        x = BACK.get(c, c)
        if re.match(r'\\[A-Za-z]+$', x): x += ' '
        o += x
    return o
def val(e, path, d=None):
    x = e.find('/'.join(M + p for p in path.split('/')))
    return d if x is None else x.get(M + 'val', d)
def kids(e): return '' if e is None else ''.join(tex(x) for x in e)
def g(e, name): return '{' + kids(e.find(M + name)).strip() + '}'
def tex(e):
    t = e.tag.replace(M, '')
    if t.startswith('{') or t.endswith('Pr'):
        if e.tag in (W + 'ins', W + 'smartTag'): return kids(e)
        return ''
    if t == 'r':
        s = ''.join(x.text or '' for x in e if x.tag == M + 't')
        if not s: return ''
        if s.strip() in B.FUNC and s.strip() not in ('erf', 'erfc'): return '\\' + s.strip() + ' '
        up = val(e, 'rPr/sty') == 'p' or e.find(M + 'rPr/' + M + 'nor') is not None
        return '\\mathrm{' + esc(s) + '}' if up and re.search(r'[A-Za-z\u4e00-\u9fff]', s) else esc(s)
    if t in ('oMath', 'oMathPara', 'e', 'num', 'den', 'sub', 'sup', 'deg', 'lim', 'fName', 'box', 'borderBox', 'phant'): return kids(e)
    if t == 'f': return ('\\frac' + g(e, 'num') + g(e, 'den')) if val(e, 'fPr/type') != 'lin' else kids(e.find(M + 'num')) + '/' + kids(e.find(M + 'den'))
    if t in ('sSup', 'sSub', 'sSubSup'):
        x = kids(e.find(M + 'e')).strip(); x = x if re.fullmatch(r'\\[A-Za-z]+|.', x) else '{' + x + '}'; p = kids(e.find(M + 'sup')).strip()
        return x + ('_' + g(e, 'sub') if t != 'sSup' else '') + (p if p and not p.strip("'") else '^{' + p + '}' if t != 'sSub' else '')
    if t == 'sPre': return '{}_' + g(e, 'sub') + '^' + g(e, 'sup') + g(e, 'e')
    if t == 'rad':
        d = kids(e.find(M + 'deg')).strip(); return '\\sqrt' + (f'[{d}]' if d else '') + g(e, 'e')
    if t == 'nary':
        c = val(e, 'naryPr/chr', '∫'); s, p = kids(e.find(M + 'sub')).strip(), kids(e.find(M + 'sup')).strip()
        return esc(c).strip() + (f'_{{{s}}}' if s else '') + (f'^{{{p}}}' if p else '') + ' ' + kids(e.find(M + 'e'))
    if t == 'd':
        a, b = val(e, 'dPr/begChr', '('), val(e, 'dPr/endChr', ')'); m = val(e, 'dPr/sepChr', '|')
        f = lambda c: {'': '.', '{': '\\{', '}': '\\}', '⟨': '\\langle ', '⟩': '\\rangle '}.get(c, c)
        return '\\left' + f(a) + esc(m).join(kids(x) for x in e.findall(M + 'e')) + '\\right' + f(b)
    if t == 'func': return kids(e.find(M + 'fName')) + ' ' + kids(e.find(M + 'e'))
    if t == 'acc':
        c = val(e, 'accPr/chr', '\u0302')
        if c in ACC: return '\\' + ACC[c] + g(e, 'e')
    if t == 'bar': return ('\\overline' if val(e, 'barPr/pos') == 'top' else '\\underline') + g(e, 'e')
    if t == 'limLow': return kids(e.find(M + 'e')) + '_' + g(e, 'lim')
    if t == 'limUpp': return kids(e.find(M + 'e')) + '^' + g(e, 'lim')
    if t in ('m', 'eqArr'):
        rows = [' & '.join(kids(c) for c in x.findall(M + 'e')) for x in e.findall(M + 'mr')] if t == 'm' else [kids(x) for x in e.findall(M + 'e')]
        n = max(x.count(' & ') + 1 for x in rows); return '\\begin{array}{' + 'c' * n + '}' + ' \\\\ '.join(rows) + '\\end{array}'
    raise Cannot(t)

def mark(src, out):
    """只在主文档里换。字符串里动手，别的内容一个字节不变。"""
    z = zipfile.ZipFile(src); xml = z.read('word/document.xml').decode('utf-8'); eqs, lost, n = [], [], [0]
    ns = ' '.join(sorted(set(re.findall(r'xmlns:\w+="[^"]+"', xml))))
    def one(m, display):
        n[0] += 1
        try: t = re.sub(r'\s+', ' ', tex(ET.fromstring(f'<x {ns}>{m}</x>')[0])).strip()
        except Cannot as e: lost.append(f'第 {n[0]} 个：有转不了的结构 {e}'); return m
        if not t: return ''
        k = f'@@EQ{len(eqs) + 1:04d}@@'; eqs.append(dict(tag=k, tex=B.formt(t), display=display)); return f'<w:r><w:t>{k}</w:t></w:r>'
    def para(m):
        inner = re.findall(r'<m:oMath>.*?</m:oMath>|<m:oMath [^>]*>.*?</m:oMath>', m[0], re.S); return ''.join(one(x, True) for x in inner)
    xml = re.sub(r'<m:oMathPara[ >].*?</m:oMathPara>', para, xml, flags=re.S)
    xml = re.sub(r'<m:oMath[ >].*?</m:oMath>', lambda m: one(m[0], False), xml, flags=re.S)
    if lost: print('这几个公式要手工改写，没有出文件：'); [print('- ' + x) for x in lost]; return 1
    # 稿子里本来就有的 MathType 公式也按次序记下来，核对时跳过；第一次出现时单独成段的算独立公式
    order = [x[0] for x in re.finditer(r'@@EQ\d{4}@@|ProgID="Equation\.DSMT\d*"', xml)]; by = {e['tag']: e for e in eqs}
    eqs = [by[x] if x in by else dict(old=True) for x in order]
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as o:
        for i in z.infolist(): o.writestr(i, xml.encode('utf-8') if i.filename == 'word/document.xml' else z.read(i.filename))
    json.dump(eqs, open(side(out), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print(f'换成记号的公式 {len(by)} 个，本来就是 MathType 的 {len(eqs) - len(by)} 个。下一步运行 mathtype.ps1 -Docx'); return 0

# ---------------------------------------------------------------- 读 MathType 对象里面的公式
def cfb(b, want):
    """从 OLE 复合文件里取一个流。"""
    if b[:8] != b'\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1': raise ValueError('不是 OLE 对象')
    ss, ms = 1 << struct.unpack_from('<H', b, 30)[0], 1 << struct.unpack_from('<H', b, 32)[0]
    u = lambda o: struct.unpack_from('<I', b, o)[0]; sec = lambda n: b[(n + 1) * ss:(n + 2) * ss]
    dif = [u(76 + 4 * i) for i in range(109)]; nx, left = u(68), u(72)
    while left and nx < 0xFFFFFFFC:
        s = struct.unpack('<%dI' % (ss // 4), sec(nx)); dif += s[:-1]; nx = s[-1]; left -= 1
    fat = [x for d in dif if d < 0xFFFFFFFC for x in struct.unpack('<%dI' % (ss // 4), sec(d))]
    def chain(n, tab):
        o = []
        while n < 0xFFFFFFFC and len(o) <= len(tab): o.append(n); n = tab[n]
        return o
    big = lambda n: b''.join(sec(x) for x in chain(n, fat))
    d = big(u(48)); mf = big(u(60)); mfat = struct.unpack('<%dI' % (len(mf) // 4), mf); root = None
    for i in range(0, len(d), 128):
        e = d[i:i + 128]; ln = struct.unpack_from('<H', e, 64)[0]
        if not ln: continue
        name = e[:ln - 2].decode('utf-16le'); st, size = struct.unpack_from('<I', e, 116)[0], struct.unpack_from('<I', e, 120)[0]
        if e[66] == 5: root = big(st)
        elif name == want: return (big(st) if size >= u(56) else b''.join(root[x * ms:(x + 1) * ms] for x in chain(st, mfat)))[:size]
    raise ValueError('对象里没有公式')

class Mtef:
    """MTEF 第 5 版，只取字符、分式和根号的个数、基准字号。"""
    def __init__(s, native):
        s.b = native[struct.unpack_from('<H', native, 0)[0]:]; s.i = 5; s.ch, s.tm, s.full, s.prime = [], Counter(), None, [0]      # prime：放进上标的撇号
        if s.b[0] != 5: raise ValueError('MTEF 版本是 %d' % s.b[0])
        s.nts(); s.i += 1; s.objs(top=True)
    def u8(s): s.i += 1; return s.b[s.i - 1]
    def u16(s): s.i += 2; return struct.unpack_from('<H', s.b, s.i - 2)[0]
    def ui(s): x = s.u8(); return s.u16() if x == 255 else x
    def nts(s): j = s.b.index(0, s.i); x = s.b[s.i:j]; s.i = j + 1; return x
    def nudge(s, o):
        if o & 8:
            if s.b[s.i:s.i + 2] == b'\x80\x80': s.i += 6
            else: s.i += 2
    def ruler(s): s.i += 1 + 3 * s.b[s.i]
    def dims(s):
        n = s.u8(); out = []; nib = []; cur = ''; unit = None
        while len(out) < n:
            if not nib: x = s.u8(); nib = [x >> 4, x & 15]
            v = nib.pop(0)
            if unit is None: unit = v
            elif v == 15: out.append((unit, cur)); unit, cur = None, ''
            else: cur += '0123456789.-'[v]
        return out
    def objs(s, top=False):
        while s.i < len(s.b):
            t = s.u8()
            if t == 0: return
            s.rec(t)
        if not top: raise ValueError('公式数据不完整')
    def rec(s, t):
        if t == 1:
            o = s.u8(); s.nudge(o)
            if o & 4: s.i += 2
            if o & 2: s.i += s.b[s.i] == 7; s.ruler()
            if not o & 1: s.objs()
        elif t == 2:
            o = s.u8(); s.nudge(o); s.ui(); c = None
            if not o & 32: c = s.u16()
            if o & 4: x = s.u8(); c = x if c is None else c
            if o & 16: x = s.u16(); c = x if c is None else c
            s.ch.append(chr(c))
            if o & 1: s.objs()
        elif t == 3:
            o = s.u8(); s.nudge(o); k = s.u8(); v = s.u8(); s.i += v >> 7; s.i += 1; s.tm[k] += 1; n = len(s.ch); s.objs()
            if k in (28, 29) and s.ch[n:] and (s.ch[-1] in "'′’" if k == 29 else all(c in "'′’" for c in s.ch[n:])): s.prime[0] += 1
        elif t == 4:
            o = s.u8(); s.nudge(o); s.i += 2
            if o & 2: s.i += s.b[s.i] == 7; s.ruler()
            s.objs()
        elif t == 5:
            o = s.u8(); s.nudge(o); s.i += 3; r_, c = s.u8(), s.u8(); s.i += (r_ + 4) // 4 + (c + 4) // 4; s.objs()
        elif t == 6:
            o = s.u8(); s.nudge(o); x = s.u8(); s.ch += {5: ["'"], 6: ["'"] * 2, 18: ["'"] * 3}.get(x, []); s.tm['e%d' % x] += 1
        elif t == 7: s.ruler()
        elif t == 8: s.ui(); s.i += 1
        elif t == 9:
            x = s.u8(); s.i += 2 if x == 101 else 3 if x == 100 else 1
        elif 10 <= t <= 14: pass
        elif t == 15: s.ui()
        elif t == 16:
            o = s.u8(); s.i += 8 if o & 1 else 6
            if o & 4: s.nts()
        elif t == 17: s.ui(); s.nts()
        elif t == 18:
            s.i += 1; d = s.dims(); s.full = d[0] if d else None; s.dims()
            for _ in range(s.u8()):
                if s.ui(): s.i += 1
        elif t == 19: s.nts()
        elif t >= 100: n = s.ui(); s.i += n
        else: raise ValueError('不认识的记录 %d' % t)

SAME = str.maketrans({'−': '-', '–': '-', '∗': '*', '⋆': '*', '⋅': '·', '′': "'", '’': "'", '∣': '|', '∥': '‖', 'ϕ': 'φ', 'ϵ': 'ε', '⟨': '<', '⟩': '>', '〈': '<', '〉': '>', '∆': 'Δ', '¯': '', '\u0302': '', '\u0303': '', '\u0307': '', '\u0308': '', '\u20d7': '', 'ℓ': 'l', '⋯': '…', '∘': '°'})
def norm(cs):
    t = ''.join(cs).translate(SAME); t = t.replace('″', "''").replace('∬', '∫∫')
    return Counter(c for c in t if not c.isspace() and not 0xE000 <= ord(c) < 0xF900 and ord(c) > 32 and c not in '\u2061\u200b')
def expect(t):
    t = re.sub(r'\\(?:begin|end)\{array\}(?:\{c+\})?|\\\\|(?<!\\)&', ' ', t)
    B.BAD.clear(); x = ET.fromstring(f'<x xmlns:m="{B.MNS}" xmlns:w="{W[1:-1]}">{B.latex(t)}</x>'); chars = []
    for e in x.iter():
        if e.tag == M + 't': chars.append(e.text or '')
        elif e.tag == M + 'dPr': chars += [val(e, 'begChr', '('), val(e, 'sepChr', '|') if len(e) > 9 else '', val(e, 'endChr', ')')]
        elif e.tag == M + 'naryPr': chars.append(val(e, 'chr', '∫'))
    k = Counter(e.tag for e in x.iter()); return norm(chars), k[M + 'f'], k[M + 'rad']

def objects(docx):
    z = zipfile.ZipFile(docx); xml = z.read('word/document.xml'); rel = {e.get('Id'): e.get('Target') for e in ET.fromstring(z.read('word/_rels/document.xml.rels'))}
    root = ET.fromstring(xml); out = []
    get = lambda i: z.read('word/' + rel[i]) if i in rel and 'word/' + rel[i] in z.namelist() else b''
    for ob in root.iter(W + 'object'):
        e = ob.find('.//' + O + 'OLEObject')
        if e is None or not (e.get('ProgID') or '').startswith('Equation'): continue
        im = ob.find('.//' + V + 'imagedata'); out.append((e.get('ProgID'), get(e.get(R + 'id')), len(get(im.get(R + 'id'))) if im is not None else 0))
    text = ''.join(e.text or '' for e in root.iter(W + 't'))
    return out, TAG.findall(text), sum(1 for _ in root.iter(M + 'oMath'))

def verify(docx, js=None):
    obs, tags, word = objects(docx); js = js or side(docx); bad = []
    want = json.load(open(js, encoding='utf-8-sig')) if os.path.isfile(js) else None
    if tags: bad.append(f'还有 {len(tags)} 个公式没有转：' + '、'.join(tags))
    if word: bad.append(f'还有 {word} 个 Word 自带的公式')
    if want is None: bad.append(f'找不到 {js}，没有原来的公式可对')
    elif len(want) != len(obs): bad.append(f'应有 {len(want)} 个公式，稿子里有 {len(obs)} 个，先查缺的那一个')
    sizes = Counter()
    for n, (prog, data, img) in enumerate(obs, 1):
        w = want[n - 1] if want and len(want) == len(obs) else {}
        if w.get('old'): continue
        name = f'第 {n} 个（{w.get("no") or w.get("tag", "")}）'
        if not prog.startswith('Equation.DSMT'): bad.append(name + f'不是 MathType 公式，是 {prog}'); continue
        if not img: bad.append(name + '没有显示用的图，打印出来是空的')
        try: m = Mtef(cfb(data, 'Equation Native'))
        except Exception as e: bad.append(name + f'里面读不出来（{e}），打开 PDF 对着看'); continue
        if m.prime[0]: bad.append(name + '撇号放进了上标，改成紧跟字母的“′”')
        elif any(c in "'′’" for c in m.ch): print(name + '有撇号，在 PDF 里看它的大小和高低是不是和正文里的一样')
        if m.full: sizes[m.full] += 1
        if not w.get('tex'): continue
        a, f, q = expect(w['tex']); b = norm(m.ch); less, more = a - b, b - a
        if less or more or f != m.tm[11] or q != m.tm[10]:
            s = '；'.join(x for x in ('少了 ' + ' '.join(less.elements()) if less else '', '多了 ' + ' '.join(more.elements()) if more else '', f'分式应有 {f} 个，有 {m.tm[11]} 个' if f != m.tm[11] else '', f'根号应有 {q} 个，有 {m.tm[10]} 个' if q != m.tm[10] else '') if x)
            bad.append(f'{name}和原来的不一样：{s}。原来是 {w["tex"]}')
    print(f'MathType 公式 {len(obs)} 个')
    if len(sizes) > 1 or any(k != (2, '12') for k in sizes): print('留意：公式的基准字号是 ' + '、'.join(f'{b}{["英寸", "厘米", "磅", "派卡", "%"][a] if a < 5 else ""}（{n} 个）' for (a, b), n in sizes.items()) + '，正文是 12 磅的应当一样大')
    if bad: print('没有过：'); [print('- ' + x) for x in bad]; return 1
    print('全部转成，和原来的逐个对上了'); return 0

if __name__ == '__main__':
    try: sys.stdout.reconfigure(encoding='utf-8')
    except Exception: pass
    a = sys.argv[1:]
    if len(a) == 3 and a[0] == 'mark': gate.need(a[2]); sys.exit(mark(a[1], a[2]))
    if len(a) in (2, 3) and a[0] == 'verify': sys.exit(verify(*a[1:]))
    print(__doc__); sys.exit(2)
