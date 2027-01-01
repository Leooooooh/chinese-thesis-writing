# -*- coding: utf-8 -*-
"""把写好的 md 排成 Word：标题、图、表、公式、引用和参考文献的编号都是域，样式用自带模板里的。

用法：
  python build_docx.py 稿1.md 稿2.md ... -o 报告.docx              普通报告
  python build_docx.py 稿1.md 稿2.md ... -o 论文.docx --thesis     学位论文，前后置部分照自带模板
  加 --toc 普通报告也要目录；加 --check 只检查 md，不出文件
几个 md 按写的次序接起来。md 怎么写见 references/word.md“md 的写法”。
公式在稿子里先是记号，旁边另存一份“同名.公式.json”，用 mathtype.ps1 转成 MathType。
有错的（图找不到、编号不连续、引用没有对应的文献）列出来，不出文件；出了文件的，“留意”那几条也要看。
"""
import argparse, json, os, re, struct, sys, zipfile
sys.dont_write_bytecode = True
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from wordkit import *
import gate

MNS = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
BAD, NOTE = [], []
def bad(t): t not in BAD and BAD.append(t)
def note(t): t not in NOTE and NOTE.append(t)
B = '<w:b/><w:bCs/>'

# ---------------------------------------------------------------- 公式：常用的 LaTeX 写法转成 Word 公式
GREEK = dict(alpha='α', beta='β', gamma='γ', delta='δ', epsilon='ε', varepsilon='ε', zeta='ζ', eta='η', theta='θ', kappa='κ', lambda_='λ', mu='μ', nu='ν', xi='ξ', pi='π', rho='ρ', sigma='σ', tau='τ',
             upsilon='υ', phi='φ', varphi='φ', chi='χ', psi='ψ', omega='ω', Gamma='Γ', Delta='Δ', Theta='Θ', Lambda='Λ', Xi='Ξ', Pi='Π', Sigma='Σ', Phi='Φ', Psi='Ψ', Omega='Ω', iota='ι', ell='ℓ')
GREEK['lambda'] = GREEK.pop('lambda_')
SIGN = dict(times='×', cdot='·', pm='±', mp='∓', approx='≈', neq='≠', ne='≠', le='≤', leq='≤', ge='≥', geq='≥', ll='≪', gg='≫', propto='∝', infty='∞', partial='∂', nabla='∇', int='∫', iint='∬', oint='∮', sum='∑', prod='∏',
            to='→', rightarrow='→', leftarrow='←', Rightarrow='⇒', sim='~', equiv='≡', cdots='⋯', ldots='…', dots='…', circ='°', prime='′', ast='*', star='*', langle='⟨', rangle='⟩', mid='|', parallel='∥', perp='⊥', degree='°')
FUNC = 'exp ln log lg sin cos tan sinh cosh tanh max min lim arg erf erfc det'.split()
SPACE = {',': '\u2009', ':': '\u2005', ';': '\u2004', ' ': ' ', '!': '', 'quad': '\u2003', 'qquad': '\u2003\u2003', 'displaystyle': '', 'textstyle': '', 'limits': '', 'nolimits': '', 'big': '', 'Big': '', 'bigg': '', 'Bigg': ''}
def mr(t, up):
    return ('<m:r>' + ('<m:rPr><m:sty m:val="p"/></m:rPr>' if up else '') + '<w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/>' + ('' if up else '<w:i/>') + sz(24)
            + f'</w:rPr><m:t xml:space="preserve">{escape(t)}</m:t></m:r>') if t else ''
EQS = []
def eqtag(src, display, no=''):
    """稿子里先放一个记号，由 mathtype.ps1 换成 MathType 公式；这里只查写法。"""
    latex(src); k = f'@@EQ{len(EQS) + 1:04d}@@'; EQS.append(dict(tag=k, tex=formt(src), display=display, no=no))
    if re.search(r'[\u4e00-\u9fff]', src): note(f'公式里有中文，MathType 容易转坏，改用字母或英文缩写：{src}')
    return r(k)
def formt(t):
    """换成 MathType 认得的写法，意思不变。"""
    t = re.sub(r'\\[dt]frac(?![A-Za-z])', r'\\frac', t); t = re.sub(r'\\(?:operatorname|textrm|mathsf)(?=\s*\{)', r'\\mathrm', t)
    t = re.sub(r"\^\s*(?:\{\s*((?:\\prime(?![A-Za-z])|['′’]|\s)+)\}|(\\prime(?![A-Za-z])|['′’]))", lambda m: "'" * len(re.findall(r"\\prime|['′’]", m[1] or m[2])), t); t = re.sub('[′’]', "'", t)      # 撇号不放进上标
    t = re.sub(r'\\(erfc?)(?![A-Za-z])', r'\\mathrm{\1}', t); t = re.sub(r'\\(?:big|Big|bigg|Bigg|displaystyle|textstyle)(?![A-Za-z])', '', t)
    return re.sub(r'\\degree(?![A-Za-z])', r'{}^{\\circ}', t).strip()
def latex(src):
    tok = re.findall(r'\\[A-Za-z]+|\\.|[{}_^&]|\s+|[0-9.]+|.', src); pos = [0]
    def peek(): return tok[pos[0]] if pos[0] < len(tok) else None
    def skip():
        while peek() is not None and peek().isspace(): pos[0] += 1
    def raw():
        """花括号里的原文，给 \\text、\\mathrm 用。"""
        skip()
        if peek() != '{':
            t = peek() or ''; pos[0] += 1; return t
        pos[0] += 1; n, out = 1, ''
        while peek() is not None:
            t = peek(); pos[0] += 1
            n += (t == '{') - (t == '}')
            if not n: return out
            out += t
        bad(f'公式少了右花括号：{src}'); return out
    def arg(up=False):
        skip()
        if peek() == '{':
            pos[0] += 1; x = seq('}', up); pos[0] += 1; return x
        return atom(up)
    def sim(t, up):
        t = re.sub(r'\\([A-Za-z]+)', lambda m: GREEK.get(m[1], SIGN.get(m[1], '')), t); return mr(t.replace('\\', ''), up)
    def atom(up=False):
        skip(); t = peek()
        if t is None: return ''
        pos[0] += 1
        if t == '{':
            x = seq('}', up); pos[0] += 1; return x
        if t[0] == '\\':
            c = t[1:]
            if c in ('frac', 'dfrac', 'tfrac'):
                a = arg(up); return f'<m:f><m:num>{a}</m:num><m:den>{arg(up)}</m:den></m:f>'
            if c == 'sqrt':
                skip(); deg = ''
                if peek() == '[':
                    pos[0] += 1; deg = seq(']', up); pos[0] += 1
                return f'<m:rad><m:radPr>' + ('' if deg else '<m:degHide m:val="1"/>') + f'</m:radPr><m:deg>{deg}</m:deg><m:e>{arg(up)}</m:e></m:rad>'
            if c in ('mathrm', 'text', 'textrm', 'rm', 'operatorname', 'mathbf', 'mathsf'):
                return sim(raw(), True)
            if c in ('bar', 'overline', 'hat', 'tilde', 'dot', 'ddot', 'vec'):
                ch = {'bar': '\u0305', 'overline': '\u0305', 'hat': '\u0302', 'tilde': '\u0303', 'dot': '\u0307', 'ddot': '\u0308', 'vec': '\u20d7'}[c]
                return f'<m:acc><m:accPr><m:chr m:val="{ch}"/></m:accPr><m:e>{arg(up)}</m:e></m:acc>'
            if c == 'left':
                skip(); o = peek(); pos[0] += 1; x = seq('\\right', up); pos[0] += 1; skip(); e = peek(); pos[0] += 1
                f = lambda s: '' if s in ('.', None) else SIGN.get(s[1:], s[1:]) if s[0] == '\\' else s
                return f'<m:d><m:dPr><m:begChr m:val="{escape(f(o))}"/><m:endChr m:val="{escape(f(e))}"/></m:dPr><m:e>{x}</m:e></m:d>'
            if c in GREEK: return mr(GREEK[c], up or c[0].isupper())
            if c in SIGN: return mr(SIGN[c], True)
            if c in FUNC: return mr(c, True)
            if c in SPACE: return mr(SPACE[c], True)
            if c in ('{', '}', '%', '_', '&', '#', '$', '|'): return mr(c, True)
            bad(f'公式里有不认识的写法 {t}：{src}'); return ''
        if t == '*': return mr('*', True)
        if t == '-': return mr('−', True)
        if t == "'": return mr('′', True)
        return mr(t, up or not re.fullmatch(r'[A-Za-zα-ωΑ-Ω]', t))
    def seq(stop, up=False):
        out = ''
        while True:
            skip(); t = peek()
            if t is None:
                if stop: bad(f'公式括号不配对：{src}')
                return out
            if t == stop: return out
            base = atom(up) if t not in ('_', '^') else mr('', True); sub = sup = None
            while True:
                skip()
                if peek() == '_': pos[0] += 1; sub = arg(up)
                elif peek() == '^': pos[0] += 1; sup = arg(up)
                elif peek() == "'": pos[0] += 1; sup = mr('′', True) + (sup or '')
                else: break
            if sub is not None and sup is not None: out += f'<m:sSubSup><m:e>{base}</m:e><m:sub>{sub}</m:sub><m:sup>{sup}</m:sup></m:sSubSup>'
            elif sub is not None: out += f'<m:sSub><m:e>{base}</m:e><m:sub>{sub}</m:sub></m:sSub>'
            elif sup is not None: out += f'<m:sSup><m:e>{base}</m:e><m:sup>{sup}</m:sup></m:sSup>'
            else: out += base
    return '<m:oMath>' + seq(None) + '</m:oMath>'

# ---------------------------------------------------------------- 行内：上下标、斜体、公式、引用
SUPS, SUBS = dict(zip('⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻', '0123456789+−')), dict(zip('₀₁₂₃₄₅₆₇₈₉', '0123456789'))
UNIT = r'mm|cm|μm|nm|km|m|s|ms|μs|ps|ns|fs|min|h|d|g|mg|kg|μg|mol|mmol|L|mL|μL|K|℃|Pa|kPa|MPa|GPa|J|kJ|eV|keV|kcal|N|kN|V|kV|mV|A|mA|μA|W|kW|mW|Ω|S|MS|mS|μS|mN|F|pF|Hz|kHz|MHz|GHz|Å|rad|rpm|wt%|vol%'
TOK = re.compile(r'(\$[^$]+\$|\[@[^\]]+\]|_\{[^}]*\}|\^\{[^}]*\}|<sub>.*?</sub>|<sup>.*?</sup>|\*\*[^*]+\*\*|(?<![\\*A-Za-z])\*[A-Za-zα-ωΑ-Ω][A-Za-z0-9α-ωΑ-Ω]{0,9}\*|[⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻]+|[₀₁₂₃₄₅₆₇₈₉]+|图\s?\d+(?:-\d+)?|表\s?\d+(?:-\d+)?|式\s?（\d+(?:-\d+)?）|——|℃|(?<=[\u4e00-\u9fff])-(?=[\u4e00-\u9fff]))')
MARK, ORDER, LIT, SEEN = {}, [], {}, {}     # 编号→书签；文献先后；代号→著录；编号→第一次提到在第几行
U1 = r'(?:%s)' % UNIT
def tidy(t):
    """只统一写法：范围号、比例号、乘号、负号、复合单位、分图号、不拆行的空格。数和字都不变。"""
    if t.startswith('[@'): return t
    t = re.sub(r'(\d(?:\.\d+)?)\s*[～~]\s*(\d+(?:\.\d+)?)(\s*)(%s|%%|°)(?![A-Za-z])' % U1, lambda m: f'{m[1]}{m[3]}{m[4]} ~ {m[2]}{m[3]}{m[4]}', t)
    t = re.sub(r'\s*～\s*', ' ~ ', t).replace('∶', ':')
    t = re.sub(r'(?<=[\dA-Za-zÅ℃μΩ}）)])\s*×\s*(?=[\d*（(])', ' × ', t)
    t = re.sub(r'(?<![\dA-Za-z.\-–—)）}\]\u4e00-\u9fff])-(?=\d)', '−', t)
    t = re.sub(r'(?<=[\u4e00-\u9fff])[ ]?−(?=\d)', NB + '−', t)
    t = re.sub(r'(图[ \u00a0]*\d+[-‑]\d+[ \u00a0]*\([a-z]\))[ ]?(?=[\u4e00-\u9fff])', r'\1' + NB, t)
    t = re.sub(r'(?<=[\d⁰¹²³⁴⁵⁶⁷⁸⁹}）) ])(%s)([²³]?)/(%s)([²³]?)(?![A-Za-z/])' % (U1, U1), lambda m: f'{m[1]}{m[2]}·{m[3]}⁻{m[4] or "¹"}', t)
    t = re.sub(r'(图\s?\d+(?:-\d+)?)\s*[（(]([a-z])[）)]', lambda m: f'{m[1]}{NB}({m[2]})', t)
    t = re.sub(r'(?<=\([a-z]\))((?:[和、至])[（(][a-z][）)])+', lambda m: m[0].replace('（', '(').replace('）', ')'), t)
    t = re.sub(r"(?<=\*)['’](?![A-Za-z])", '′', t)
    t = re.sub(r'(?<=[\d \u00a0/(])°[ ]?C(?![A-Za-z])', '℃', t)
    t = re.sub(r'(_\{[^}]*[∞∗*′″+−±]\})[ \u00a0]*(?=[\u4e00-\u9fff])', r'\1' + NB, t)
    t = re.sub(r'℃[ \u00a0]*(?=[\u4e00-\u9fff])', '℃' + NB, t); t = re.sub(r'℃[ \u00a0]+(?=[，。；：、）])', '℃', t)
    return re.sub(r'(?<=[0-9⁰¹²³⁴⁵⁶⁷⁸⁹}>]) (?=%s(?![A-Za-z]))' % U1, NB, t)
def inline(t, base='', refs=True, line=0):
    t = ''.join(x if x[:1] == '$' or x[:2] == '[@' else tidy(x) for x in re.split(r'(\$[^$]+\$|\[@[^\]]+\])', t.replace('\\*', '\ue000')))
    out = ''
    for x in TOK.split(t):
        if not x: continue
        k = x.replace(' ', '').replace(NB, '')
        if x[0] == '$' and len(x) > 2: out += eqtag(x[1:-1], False); note(f'第 {line} 行的句子里有公式 {x}，改用普通文字加上下标；有分式、根号的改成单独一行的公式')
        elif x[:2] == '[@':
            ns = []
            for c in re.split(r'[,，;；、\s]+', x[1:-1]):
                c = c.lstrip('@')
                if not c: continue
                if c not in LIT: bad(f'第 {line} 行引用了 [@{c}]，参考文献里没有'); continue
                if c not in ORDER: ORDER.append(c)
                ns.append(ORDER.index(c) + 1)
            ns = sorted(set(ns)); runs = []
            for n in ns:
                if runs and runs[-1][-1] == n - 1: runs[-1].append(n)
                else: runs.append([n])
            f = lambda n: fld(f'REF Lit{n} \\h \\* CHARFORMAT', str(n), SUP)
            bits = [f(a[0]) + (r('–', SUP) + f(a[-1]) if len(a) > 2 else r(', ', SUP) + f(a[1]) if len(a) == 2 else '') for a in runs]
            if bits: out += r('[', SUP) + r(', ', SUP).join(bits) + r(']', SUP)
        elif x[:2] in ('_{', '^{'): out += r(re.sub(r'^-(?=\d)', '−', x[2:-1]), base + (SUB if x[0] == '_' else SUP))
        elif x[:5] in ('<sub>', '<sup>') and x[-1] == '>': out += r(x[5:-6], base + (SUB if x[3] == 'b' else SUP))
        elif x[:2] == '**': out += r(x[2:-2], base + B)
        elif x[0] == '*' and len(x) > 2: out += r(x[1:-1], base + I)
        elif x[0] in SUPS: out += r(''.join(SUPS[c] for c in x), base + SUP)
        elif x[0] in SUBS: out += r(''.join(SUBS[c] for c in x), base + SUB)
        elif refs and re.match(r'[图表]\d|式（', k):
            key = k.replace('式（', '式').rstrip('）')
            if key not in MARK: bad(f'第 {line} 行提到 {k}，稿子里没有'); out += r(k, base); continue
            SEEN.setdefault(key, line)
            out += r('式（', base) + ref(MARK[key], key[1:]) + r('）', base) if key[0] == '式' else ref(MARK[key], key)
        elif x == '-': out += r(x, '<w:rFonts w:ascii="宋体" w:hAnsi="宋体" w:eastAsia="宋体"/>' + base)
        elif x == '——': out += r(x, SONG + base)
        elif x == '℃': out += r(x, TNR + base)
        else: out += r(x.replace('\ue000', '*'), base)
    return out
def plain(t): return re.sub(r'\$|\*\*|[_^]\{([^}]*)\}|</?su[bp]>', lambda m: m[1] or '', t)

# ---------------------------------------------------------------- 图片
def imgsize(path):
    b = open(path, 'rb').read()
    if b[:8] == b'\x89PNG\r\n\x1a\n': return struct.unpack('>II', b[16:24])
    if b[:2] == b'\xff\xd8':
        i = 2
        while i < len(b) - 9:
            if b[i] != 0xFF: i += 1; continue
            m = b[i + 1]
            if m in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB): h_, w = struct.unpack('>HH', b[i + 5:i + 9]); return w, h_
            if m == 0xFF or 0xD0 <= m <= 0xD9 or m == 1: i += 1 if m == 0xFF else 2; continue
            i += 2 + struct.unpack('>H', b[i + 2:i + 4])[0]
    bad(f'只认 PNG 和 JPG 图片：{path}'); return 4, 3
IMG = []            # (关系号, 文件名, 内容)
def image(spec, dirs, maxw, maxh, line, most=15.8):
    m = re.match(r'(.*?)(?:\s+([\d.]+)\s*cm)?$', spec.strip()); name, w = m[1].strip(), m[2]
    f = next((os.path.join(d, name) for d in dirs if os.path.isfile(os.path.join(d, name))), None)
    if not f: bad(f'第 {line} 行的图找不到：{name}'); return p('', 'Fig')
    W, H = imgsize(f)
    if not w: note(f'{name} 没有写宽度，照 figures.md 第二节定')
    elif float(w) > most + .01 or float(w) * H / W > 20: note(f'{name} 写的宽度 {w} cm 放不下，这里最宽 {min(most, 20 * W / H):.1f} cm')
    w = float(w) if w else min(maxw, maxh * W / H, max(W / 300 * 2.54 * 1.6, maxw * 0.6))
    if W / (w / 2.54) < 150: note(f'{name} 不够清楚，只有约 {W / (w / 2.54):.0f} dpi')
    ext = 'png' if open(f, 'rb').read(1) == b'\x89' else 'jpeg'; rid = f'rI{len(IMG) + 1}'
    IMG.append((rid, f'img{len(IMG) + 1}.{ext}', open(f, 'rb').read()))
    return p(pic(rid, w, w * H / W, escape(os.path.basename(name), {'"': ''})), 'Fig')

# ---------------------------------------------------------------- 读 md
def load(files):
    info, lines = {}, []
    for f in files:
        L = open(f, encoding='utf-8-sig').read().replace('\r', '').split('\n'); i = 0
        if L and L[0].strip() == '---':
            for i, l in enumerate(L[1:], 1):
                if l.strip() == '---': break
                if '：' in l or ':' in l: k, v = re.split('[：:]', l, maxsplit=1); info[k.strip()] = v.strip()
            i += 1
        lines += [(n + 1, l.strip(), os.path.dirname(os.path.abspath(f)) or '.') for n, l in enumerate(L) if n >= i]
    return info, lines
FIG = re.compile(r'^\[([^\[\]]+?\.(?:png|jpe?g)[^\[\]]*|待补图[^\[\]]*|示意图[^\[\]]*)\](?!\()\s*(图\s?\d+(?:-\d+)?)\s+(.*)$', re.I)
CAPT = re.compile(r'^(表\s?\d+(?:-\d+)?)\s+(\S.*)$')
EQL = re.compile(r'^\$\$\s*(.+?)\s*\$\$\s*(?:（(\d+(?:-\d+)?)）)?$')
def headtext(l):
    """去掉标题里手写的编号，分出英文。"""
    n = len(l) - len(l.lstrip('#')); t = l[n:].strip(); cn, _, en = t.partition('||')
    m = re.match(r'(第[一二三四五六七八九十\d]+章\s*|\d+(?:\.\d+)*[\s、．.]+)?(.*)', cn.strip()); return n, (m[1] or '').strip(), m[2].strip(), en.strip()
FREE = {'致谢': '致  谢', '参考文献': '参考文献', '攻读学位期间取得的研究成果': '攻读学位期间取得的研究成果'}

def scan(lines, thesis):
    """先走一遍：定图、表、公式的书签，收参考文献。编号和次序对不上的报出来。"""
    chap, cnt, inref = 0, {}, False
    for ln, l, _ in lines:
        if l.startswith('#'):
            n, num, cn, en = headtext(l); key = cn.replace(' ', '')
            inref = key == '参考文献'
            if n == 1 and key not in FREE and not key.startswith('附录') and key not in ('摘要', 'ABSTRACT', '主要符号表'): chap += 1; cnt = {} if thesis else cnt
        elif inref and re.match(r'\[@', l):
            m = re.match(r'\[@([^\]]+)\]\s*(.*)', l); LIT[m[1]] = m[2]
        else:
            for rx, g, kind in ((FIG, 2, '图'), (CAPT, 1, '表'), (EQL, 2, '式')):
                m = rx.match(l)
                if not m or not m[g]: continue
                s = m[g].replace(' ', '').lstrip('图表'); cnt[kind] = cnt.get(kind, 0) + 1
                want = f'{chap}-{cnt[kind]}' if thesis else str(cnt[kind])
                if s != want: bad(f'第 {ln} 行写的是 {kind}{s}，按次序应当是 {kind}{want}')
                MARK[kind + s] = {'图': 'Fig', '表': 'Tab', '式': 'Eq'}[kind] + s.replace('-', '_')

def capnum(kind, key):
    """题注里的编号：论文“图2-1”按章连续，报告“图1”从头连续。"""
    s = key[1:]; label = '公式' if kind == '式' else kind
    if '-' in s: c, n = s.split('-'); return ('' if kind == '式' else r(kind)) + r(c + '-') + fld(f'SEQ {label}{c} \\* ARABIC', n)
    return ('' if kind == '式' else r(kind)) + fld(f'SEQ {label} \\* ARABIC', s)

def caption(kind, key, text, ln, sub=False):
    return p(bm(MARK[key], capnum(kind, key)) + r(NB * 2 if re.match(r'[A-Za-z0-9α-ωΑ-Ω]', text.lstrip('*')) else ' ') + inline(text, '', False, ln), 'CapF' if kind == '图' else 'CapT', *(['<w:spacing w:beforeLines="50" w:before="120" w:afterLines="50" w:after="120" w:line="288" w:lineRule="auto"/>'] if sub else []))

def mdtable(rows, ln):
    cells = [[c.strip().replace('\ue001', '|') for c in x.replace('\\|', '\ue001').strip().strip('|').split('|')] for x in rows]
    cells = [c for c in cells if not all(re.fullmatch(r':?-+:?', x) for x in c)]
    n = max(map(len, cells)); cells = [c + [''] * (n - len(c)) for c in cells]
    cells[0] = [re.sub(r'(?:\s*/\s*(?=\(?(?:%s|%%)(?![A-Za-z]))|\s+/\s*(?=[(A-Za-zμΩ℃°%%][^\u4e00-\u9fff]*$))' % U1, ' /' + NB, c) for c in cells[0]]
    def wid(t): return sum(2 if ord(c) > 0x2E80 else 1 for c in plain(t))
    need = [max(min(max(wid(x) for x in col), 44), 6) for col in zip(*cells)]; tot = 8959
    w = [int(tot * x / sum(need)) for x in need]; w[-1] = tot - sum(w[:-1])
    keep = len(cells) <= 12
    return table(w, [tuple(p(inline(x, '', True, ln), 'Cell', KEEP if (keep and i < len(cells) - 1) or not i else '') for x in c) for i, c in enumerate(cells)])

NOEN = []           # 没有英文标题的
HD = []             # (级别, 书签, 编号, 中文, 英文)
def blocks(lines, thesis):
    """正文各行变成段落。返回 [(一级标题, 带编号没有, [段落])]。"""
    out, cur, num, i, after, order = [], None, [0, 0, 0], 0, False, []
    while i < len(lines):
        ln, l, d = lines[i]; i += 1
        if not l: continue
        if l.startswith('#'):
            n, _, cn, en = headtext(l); key = re.sub(r'\s', '', cn); after = False
            if n > 3: cur[2].append(p(inline(cn, '', False, ln))) if cur else None; note(f'第 {ln} 行是四级以下的标题，按正文排了'); continue
            free = key in FREE or key.startswith('附录') or key in ('摘要', 'ABSTRACT', '主要符号表')
            if n == 1:
                cur = [FREE.get(key, cn) if thesis else cn, not free, []]; out.append(cur)
                if thesis and free: continue
            if cur is None: bad(f'第 {ln} 行：一级标题之前不能有小标题'); continue
            mark = f'Sec{len(HD) + 1}'
            if free: cur[2].append(p(bm(mark, r(cn)), 'H0')); HD.append((n, mark, '', cn, en)); continue
            num[n - 1] += 1; num[n:] = [0] * (3 - n); s = '.'.join(map(str, num[:n])); HD.append((n, mark, s, plain(cn), en))
            if thesis and not en: NOEN.append(s)
            cur[2].append(p(bm(mark, inline(cn, '', False, ln)), str(n))); continue
        if cur is None: cur = ['', False, []]; out.append(cur)
        body = cur[2]; m = FIG.match(l)
        if m:
            key = m[2].replace(' ', ''); order.append((key, ln)); spec = m[1]; bits = [x.strip() for x in m[3].split('|')]; after = sub = False
            if spec[:3] in ('待补图', '示意图'):
                note(f'{key} 还没有图：{spec}'); body.append(p(pic('rGray', 9.0, 5.5, '待补图'), 'Fig'))
            elif ';' in spec or '；' in spec:
                fs = [x for x in re.split('[;；]', spec) if x.strip()]; per = 2 if len(fs) != 3 else 3; subs = bits[1:]
                if len(subs) != len(fs): bad(f'第 {ln} 行有 {len(fs)} 幅分图，分图题写了 {len(subs)} 个')
                cell = [image(f, [d, os.getcwd()], 15.8 / per - .4, 6.5, ln, 15.8 / per) + (p(inline(subs[k], '', False, ln), 'CapS') if k < len(subs) else '') for k, f in enumerate(fs)]
                while len(cell) % per: cell.append(p('', 'CapS'))
                body.append(table([8959 // per] * per, [tuple(cell[k:k + per]) for k in range(0, len(cell), per)], three=False)); bits = bits[:1]; sub = True
            else: body.append(image(spec, [d, os.getcwd()], 14.5, 8.8, ln))
            body.append(caption('图', key, '；'.join(bits), ln, sub)); continue
        m = CAPT.match(l)
        if m and i < len(lines):
            j = i
            while j < len(lines) and not lines[j][1]: j += 1
            if j < len(lines) and lines[j][1].startswith('|'):
                key = m[1].replace(' ', ''); order.append((key, ln)); body.append(caption('表', key, m[2], ln)); rows = []
                while j < len(lines) and lines[j][1].startswith('|'): rows.append(lines[j][1]); j += 1
                body.append(mdtable(rows, ln)); i = j; after = True; continue
        if l.startswith('|'): bad(f'第 {ln} 行的表没有表题，表题要写在表的上一行'); continue
        if l.startswith('$$'):
            while not re.search(r'\$\$\s*(?:（[\d-]+）)?$', l[2:]) and i < len(lines): l += ' ' + lines[i][1]; i += 1
            m = EQL.match(l)
            if not m: bad(f'第 {ln} 行的公式写法不对：{l}'); continue
            body.append(p(r('\t') + eqtag(m[1], True, '式（' + m[2] + '）' if m[2] else '') + (r('\t（') + bm(MARK['式' + m[2]], capnum('式', '式' + m[2])) + r('）') if m[2] and '式' + m[2] in MARK else ''), 'Eq')); after = False
            if not m[2]: note(f'第 {ln} 行的公式没有编号')
            continue
        if cur[0].replace(' ', '') == '参考文献' and re.match(r'\[@', l): continue
        if re.match(r'^[-*+] ', l): note(f'第 {ln} 行是带点的列表，按正文排了'); l = l[2:]
        body.append(p(inline(l, '', True, ln), 'Whr' if re.match(r'式中[：:]?', l) else 'AftT' if after else None)); after = False
    for key, ln in order:
        if key not in SEEN: note(f'{key} 正文没有提到')
    return out

def reflist():
    for k in LIT:
        if k not in ORDER: note(f'文献 {k} 正文没有引用，没有列进参考文献')
    return [p(r('[') + bm(f'Lit{n}', fld('SEQ LitEntry', str(n))) + r(']\t') + inline(LIT[k], '', False), 'Ref') for n, k in enumerate(ORDER, 1)]

def tocentry(text, mark, style, pre='', post=''):
    if not mark: return p(text, style)
    return p(pre + f'<w:hyperlink w:anchor="{mark}" w:history="1">' + r(text + '\t') + fld(f'PAGEREF {mark} \\h', '1') + '</w:hyperlink>' + post, style)
TB = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
TE = '<w:r><w:fldChar w:fldCharType="end"/></w:r>'
def toc_auto(items):
    # Word 更新目录时会删掉旧目录项指着的书签，所以中文目录只用 _Toc 开头的，不碰英文目录要用的
    return [tocentry((n + ' ' if n else '') + cn, tocmark(mark), f'TOC{lv}', TB if i == 0 else '', TE if i == len(items) - 1 else '') for i, (lv, mark, n, cn, _) in enumerate(items)]

# ---------------------------------------------------------------- 拆模板
def split(body):
    """把正文拆成一个个顶层段落和表格。"""
    out, i = [], 0
    while i < len(body):
        m = re.compile(r'<w:(p|tbl|sectPr)[ >/]').match(body, i); tag = m[1]; depth, j = 0, i
        for t in re.compile(r'<(/?)w:%s(?=[ >/])[^>]*?(/?)>' % tag).finditer(body, i):
            if t[1]: depth -= 1
            elif not t[2]: depth += 1
            if depth == 0: j = t.end(); break
        out.append(body[i:j]); i = j
    return out

COVER = [('【中文题目，不超过35个汉字】', '题目'), ('【中文题目】', '题目'), ('学位申请人：【姓名】', '姓名'), ('答辩人：【姓名】', '姓名'), ('指导教师：【姓名】教授', '导师'), ('学科名称：【从学校的学科目录里选】', '学科'),
         ('【英文题目，实词首字母大写】', '英文题目'), ('Supervisor: Prof. 【名在前，姓在后】', '英文导师'), ('【名在前，姓在后】', '英文姓名'), ('【学科英文名称】', '英文学科'), ('【Engineering】', '英文学位'), ('【May 2027】', '英文日期')]
def cover(xml, info):
    hold = escape('Supervisor: Prof. 【名在前，姓在后】')     # 导师没有写的，不能被申请人的名字填上
    if not info.get('英文导师'): xml = xml.replace(hold, '\ue010')
    for a, k in COVER:
        if info.get(k): xml = xml.replace(escape(a), escape(re.match(r'(.*?：|Supervisor: )?', a)[0] + info[k]))
    xml = xml.replace('\ue010', hold)
    if info.get('日期'): xml = xml.replace('【2027】年【05】月</w:t>', escape(info['日期']) + '</w:t>')
    return xml

SCHOOL_DIR = os.path.join(os.path.expanduser('~'), '.chinese-thesis-writing')   # 声明原文放这里，换了学校的校名图也放这里，更新 Skill 不会动它
def school(key, info, names):
    """先用信息里写的文件，再到 SCHOOL_DIR 里找，都没有的返回 None。"""
    if info.get(key):
        if os.path.isfile(info[key]): return info[key]
        bad(f'找不到{key}：{info[key]}'); return None
    return next((f for f in (os.path.join(SCHOOL_DIR, n) for n in names) if os.path.isfile(f)), None)
def logosize(f):
    b = open(f, 'rb').read(44)
    if b[:4] == b'\1\0\0\0' and b[40:44] == b' EMF':
        x = struct.unpack('<4i', b[24:40]); return x[2] - x[0], x[3] - x[1]
    return imgsize(f)[:2]

def build(files, out, thesis, toc, only):
    info, lines = load(files); scan(lines, thesis); got = blocks(lines, thesis)
    tpl = zipfile.ZipFile(os.path.join(HERE, '..', 'assets', 'thesis-template.docx' if thesis else 'report-template.docx'))
    F = {n: tpl.read(n) for n in tpl.namelist()}; doc = F['word/document.xml'].decode('utf-8')
    head, rest = doc.split('<w:body>'); rest = rest[:rest.index('</w:body>')]; parts = split(rest); last = parts.pop()
    extra = []
    if not thesis:
        BODY[:] = [p(inline(info.get('题目') or info.get('标题') or '【题目】', '', False), 'Title0')]
        who = '  '.join(x for x in (info.get('署名') or info.get('姓名'), info.get('日期')) if x)
        if who: add(p(r(who), 'Info0'))
        refs = []
        for t, numbered, ps in got:
            if t.replace(' ', '') == '参考文献': refs = ps
            else: add(*ps)
        if refs:
            mark = next(x[1] for x in HD if x[3].replace(' ', '') == '参考文献'); add(p(bm(mark, r('参考文献')), 'H0'), *[x for x in refs if 'w:val="H0"' not in x], *reflist())
        if toc: BODY[(2 if who else 1):(2 if who else 1)] = [p('目  录', 'AbsT', sp(240, 120))] + toc_auto(HD)
    else:
        secs, cur = [], []
        for x in parts:
            cur.append(x)
            if 'w:val="Sect"' in x: secs.append(cur); cur = []
        tail = cur; end_ = lambda k: secs[k][-1]; get = {t.replace(' ', ''): ps for t, n, ps in got if not n}; chaps = [(t, ps) for t, n, ps in got if n]
        front = ''.join(secs[0] + secs[1] + secs[2]); lg = school('校名图', info, ('校名.emf', '校名.png', '校名.jpg', '校名.jpeg'))
        if lg:
            w_, h_ = logosize(lg); k_ = min(LOGO_BOX[0] / w_, LOGO_BOX[1] / h_); front = front.replace(next(x for x in secs[0] if 'rLogo' in x), logo(round(w_ * k_), round(h_ * k_)))
        BODY[:] = [cover(front, info)]
        def keywords(ps, cn):
            """摘要正文和“关键词”“论文类型”分开。"""
            txt = [re.sub(r'<[^>]+>', '', x) for x in ps]; b = [x for x, t in zip(ps, txt) if not re.match(r'(关\s*键\s*词|论文类型|KEY\s*WORDS|TYPE OF)', t, re.I)]
            f = lambda rx: next((re.sub(rx, '', t, flags=re.I).strip() for t in txt if re.match(rx, t, re.I)), None)
            return b, f(r'(关\s*键\s*词|KEY\s*WORDS)\s*[：:]\s*'), f(r'(论文类型|TYPE OF (DISSERTATION|THESIS))\s*[：:]\s*')
        import html
        for k, (name, title, mark, st, a, b_, da, db) in enumerate((('摘要', '摘  要', 'AbsCN', None, '关 键 词：', '论文类型：', '【关键词】', '【应用基础】'), ('ABSTRACT', 'ABSTRACT', 'AbsEN', 'AbsE', 'KEY WORDS: ', 'TYPE OF DISSERTATION: ', '【Keywords】', '【Application Fundamentals】')), 3):
            if name not in get: note(f'没有写{title}'); add(''.join(secs[k])); continue
            ps, kw, ty = keywords(get[name], k == 3); ks = 'KwC' if k == 3 else 'KwE'
            if st: ps = [x.replace('<w:p>', f'<w:p><w:pPr><w:pStyle w:val="{st}"/></w:pPr>', 1) if x.startswith('<w:p><w:r>') else x for x in ps]
            kw, ty = html.unescape(kw or da), html.unescape(ty or db); star = kw.endswith('*'); kw = kw.rstrip('*')
            add(p(bm(mark, r(title)), 'AbsT'), *ps, p(r(a, B) + r(kw) + (r('*', SUP) if star else ''), ks), p(r(b_, B) + r(ty), ks), end_(k) if star or k != 3 else end_(k).replace('r:id="rF3"', 'r:id="rF2"'))
        at = len(BODY)
        hid = [0]
        def with_header(sectp, title):
            hid[0] += 1; rid, fn = f'rHx{hid[0]}', f'headerx{hid[0]}.xml'; extra.append((rid, fn, HEAD + f'<w:hdr {NS}>{p(r(title), "ad")}</w:hdr>'))
            return re.sub(r'(<w:headerReference w:type="default" r:id=")[^"]+', lambda m: m[1] + rid, sectp)
        for c, (t, ps) in enumerate(chaps, 1): add(*ps, with_header(end_(8 if c == 1 else 9), f'{c}  {plain(t)}'))
        for mark, cn, en, key, k in (('SecAck', '致  谢', 'Acknowledgements', '致谢', 13), ('SecRef', '参考文献', 'References', '参考文献', 14)):
            ps = reflist() if key == '参考文献' else get.get(key)
            if not ps: add(''.join(secs[k])); key == '致谢' or note(f'没有{key}，留着模板的提示')
            else: add(p(bm(mark, r(cn)), 'H1x'), *ps, end_(k))
            HD.append((1, mark, '', cn, en))
        for t, ps in get.items():
            if t.startswith('附录'):
                full = next(x[0] for x in got if x[0].replace(' ', '') == t); mark = f'SecApp{hid[0]}'; add(p(bm(mark, r(full)), 'H1x'), *ps, with_header(end_(15), full)); HD.append((1, mark, '', full, 'Appendix'))
        ach = get.get('攻读学位期间取得的研究成果')
        if ach: add(p(bm('SecAch', r('攻读学位期间取得的研究成果')), 'H1x'), *[x.replace('<w:p>', '<w:p><w:pPr><w:pStyle w:val="Ref"/></w:pPr>', 1) if x.startswith('<w:p><w:r>') else x for x in ach], end_(16))
        else: add(''.join(secs[16]))
        add(''.join(secs[17]), ''.join(secs[18]))
        HD.extend([(1, 'SecAch', '', '攻读学位期间取得的研究成果', 'Achievements'), (1, 'SecDec', '', '答辩委员会会议决议', 'Decision of Defense Committee'), (1, 'SecRev', '', '常规评阅人名单', 'General Reviewers List')])
        cn = [p('目  录', 'AbsT'), tocentry('摘  要', 'AbsCN', 'TOC1'), tocentry('ABSTRACT', 'AbsEN', 'TOC1')] + toc_auto(HD) + [p('声明', 'TOC1'), end_(5)]
        en = [p('CONTENTS', 'AbsT'), tocentry('ABSTRACT (Chinese)', 'AbsCN', 'ET1'), tocentry('ABSTRACT (English)', 'AbsEN', 'ET1')] + [tocentry((n + ' ' if n else '') + (e or '【英文标题】'), m, f'ET{lv}') for lv, m, n, c, e in HD] + [p('Declarations', 'ET1'), end_(6)]
        BODY[at:at] = cn + en; dc = school('声明', info, ('声明.txt',))
        add(*(declare([l.strip() for l in open(dc, encoding='utf-8-sig') if l.strip()]) if dc else tail))
        if not dc: note('学校的声明空着，没有找到声明原文')
        if '主要符号表' in get: note('主要符号表没有自动排，照 thesis-template.docx 里的样子加')
    if NOEN: note(f'{len(NOEN)} 个标题没有写英文，英文目录里空着：' + '、'.join(NOEN))
    if BAD: return False
    if only: return True
    xml = head.replace('<w:document ', f'<w:document xmlns:m="{MNS}" ', 1) + '<w:body>' + ''.join(BODY) + last + '</w:body></w:document>'
    n = [0]
    # 模板里留下来的书签号可能和新的重复，全文重排一遍
    stack, res, k = [], [], 0
    for m in re.finditer(r'<w:bookmarkStart w:id="(\d+)" w:name="([^"]+)"/>|<w:bookmarkEnd w:id="(\d+)"/>', xml):
        res.append(xml[k:m.start()]); k = m.end()
        if m[2]: n[0] += 1; stack.append(n[0]); res.append(f'<w:bookmarkStart w:id="{n[0]}" w:name="{m[2]}"/>')
        else: res.append(f'<w:bookmarkEnd w:id="{stack.pop()}"/>')
    xml = ''.join(res) + xml[k:]; c = [0]
    if EQS:
        by = {e['tag']: e for e in EQS}; EQS[:] = [by[k] for k in re.findall(r'@@EQ\d{4}@@', xml)]
        json.dump(EQS, open(os.path.splitext(out)[0] + '.公式.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    def pid(m): c[0] += 1; return f'{m[1]}{c[0]}"'
    xml = re.sub(r'(<wp:docPr id=")\d+"', pid, xml)
    F['word/document.xml'] = xml.encode('utf-8')
    rel = F['word/_rels/document.xml.rels'].decode(); ct = F['[Content_Types].xml'].decode()
    if thesis and lg:
        e_ = os.path.splitext(lg)[1].lower().replace('.jpg', '.jpeg'); F['word/media/logo' + e_] = open(lg, 'rb').read()
        rel = re.sub(r'(Id="rLogo"[^>]*Target=")[^"]+', lambda m: m[1] + 'media/logo' + e_, rel)
        if e_ != '.emf': F.pop('word/media/logo.emf', None)
    rel = rel.replace('</Relationships>', ''.join(f'<Relationship Id="{a}" Type="{RT}image" Target="media/{b}"/>' for a, b, _ in IMG) + ''.join(f'<Relationship Id="{a}" Type="{RT}header" Target="{b}"/>' for a, b, _ in extra) + '</Relationships>')
    ct = ct.replace('<Default Extension="png"', '<Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="png"', 1).replace('</Types>', ''.join(f'<Override PartName="/word/{b}" ContentType="{WM}header+xml"/>' for _, b, _ in extra) + '</Types>')
    F['word/_rels/document.xml.rels'], F['[Content_Types].xml'] = rel.encode(), ct.encode()
    F['docProps/core.xml'] = F['docProps/core.xml'].decode().replace('<dc:title></dc:title><dc:creator></dc:creator>', f'<dc:title>{escape(info.get("题目", ""))}</dc:title><dc:creator>{escape(info.get("姓名") or info.get("署名") or "")}</dc:creator>').encode('utf-8')
    for _, b, x in extra: F['word/' + b] = x.encode('utf-8')
    for _, b, x in IMG: F['word/media/' + b] = x
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for k, v in F.items(): z.writestr(k, v)
    return True

if __name__ == '__main__':
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument('md', nargs='+'); ap.add_argument('-o', '--out'); ap.add_argument('--thesis', action='store_true'); ap.add_argument('--toc', action='store_true'); ap.add_argument('--check', action='store_true')
    a = ap.parse_args()
    if not a.out and not a.check: ap.error('要用 -o 写明存成哪个文件')
    try: sys.stdout.reconfigure(encoding='utf-8')
    except Exception: pass
    gate.need(a.out or a.md[0], a.md[0])
    ok = build(a.md, a.out, a.thesis, a.toc, a.check)
    if BAD: print('有错，没有出文件：'); [print('- ' + x) for x in BAD]
    if NOTE: print('留意：'); [print('- ' + x) for x in NOTE]
    if ok: print('检查过了' if a.check else f'已生成 {a.out}：图 {len(IMG)} 幅，文献 {len(ORDER)} 篇，公式 {len(EQS)} 个。下一步' + ('用 mathtype.ps1 把公式转成 MathType，再' if EQS else '') + '用 finish_in_word.ps1 更新目录和编号，导出 PDF')
    sys.exit(0 if ok else 1)
