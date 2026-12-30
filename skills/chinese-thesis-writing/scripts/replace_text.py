# -*- coding: utf-8 -*-
"""只换 Word 稿里的文字，不碰格式、图、公式和域；换完把新旧两份逐段比对。

用法：  python replace_text.py replace 原稿.docx 改动.json 新稿.docx
        python replace_text.py compare 旧稿.docx 新稿.docx

改动.json 是一个列表，每处一项：[{"old": "原句", "new": "改后"}, ...]
原句要正好在同一段里出现一次。有一处查不到、不止一处，或者碰到了引用编号、公式，
就全部不改，只报告是哪几处。原稿不会被改动。
只用 Python 自带的库，3.8 以上都能跑。
"""
import collections, difflib, html, json, os, re, sys, zipfile
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate

DOC = 'word/document.xml'
TOK = re.compile(r'<w:p(?=[ >/])[^>]*?(/?)>|</w:p>|<w:r(?=[ >])[^>]*>|</w:r>|<w:rPr>(.*?)</w:rPr>|<w:t(?=[ >])[^>]*>([^<]*)</w:t>'
                 r'|<w:fldChar\b[^>]*w:fldCharType="(\w+)"[^>]*?(?:/>|>)|<w:(?:drawing|object|pict)\b|<m:oMath\b|<w:(tab|br|noBreakHyphen)\b[^>]*/>', re.S)
COUNT = {'图和图形': r'<w:drawing\b', '公式和嵌入对象': r'<w:object\b|<m:oMath\b', '表': r'<w:tbl\b', '域': r'w:fldCharType="begin"|<w:fldSimple\b', '书签': r'<w:bookmarkStart\b',
         '脚注': r'<w:footnoteReference\b', '分节': r'<w:sectPr\b'}


def paragraphs(xml):
    """每段是一串字，每个字记着在哪个 w:t 里、什么格式、是不是在域里。"""
    out, stack, fields, fmt, in_run = [], [], 0, '', False
    for m in TOK.finditer(xml):
        s = m.group()
        if s.startswith('</w:p>'):
            if stack: out.append(stack.pop())
        elif re.match(r'<w:p[ >/]', s):
            if not m.group(1): stack.append([])
        elif re.match(r'<w:r[ >]', s): fmt, in_run = '', True
        elif s == '</w:r>': in_run = False
        elif s.startswith('<w:rPr>'):
            if in_run: fmt = m.group(2)
        elif m.group(4):
            fields += {'begin': 1, 'end': -1}.get(m.group(4), 0)
        elif stack:
            if m.group(3) is not None:
                for k, ch in enumerate(html.unescape(m.group(3))):
                    stack[-1].append(dict(ch=ch, t=m.start(), k=k, fmt=fmt, field=fields > 0))
            else:
                ch = {'tab': '\t', 'br': '\n', 'noBreakHyphen': '-'}.get(m.group(5), '\ue000')
                stack[-1].append(dict(ch=ch, t=None, k=0, fmt=fmt, field=fields > 0))
    return out


def text(p): return ''.join(c['ch'] for c in p)


def look(fmt):
    """两个字的格式一不一样，只看看得出来的：上下标、斜体、粗体、字体、字号、颜色。"""
    return tuple(sorted(re.findall(r'<w:(?:vertAlign|i|b|sz|color|rFonts|u|highlight|strike)\b[^>]*>', re.sub(r' w:hint="\w+"', '', fmt))))


def plan(p, i, old, new):
    """这一处要动哪些字。返回 (改法, 不能改的理由)。"""
    edits = {}
    for tag, a, b, c, d in difflib.SequenceMatcher(None, old, new, autojunk=False).get_opcodes():
        if tag == 'equal': continue
        chars = p[i + a:i + b]
        if any(c_['t'] is None or c_['field'] for c_ in chars): return None, '改到了引用编号、公式或图'
        if len({look(c_['fmt']) for c_ in chars}) > 1: return None, '要改的几个字格式不一样（上下标、斜体等）'
        if chars: host, side = chars[0], 'at'
        else:
            near = [(p[j], s) for j, s in ((i + a - 1, 'after'), (i + a, 'before')) if i <= j < i + len(old) and p[j]['t'] is not None and not p[j]['field']]
            near.sort(key=lambda x: 'vertAlign' in x[0]['fmt'])
            if not near: return None, '新加的字两边都是引用编号或公式'
            if 'vertAlign' in near[0][0]['fmt']: return None, '新加的字两边都是上下标'
            host, side = near[0]
        for c_ in chars: edits.setdefault((c_['t'], c_['k']), ['', None, ''])[1] = ''
        e = edits.setdefault((host['t'], host['k']), ['', None, ''])
        e[0 if side in ('at', 'before') else 2] += new[c:d]
    return edits, None


def replace(src, table, dst):
    if os.path.abspath(src) == os.path.abspath(dst): sys.exit('新稿不能和原稿同名')
    z = zipfile.ZipFile(src); xml = z.read(DOC).decode('utf-8'); paras = paragraphs(xml)
    texts = [text(p) for p in paras]; every, bad = {}, []
    for n, item in enumerate(json.load(open(table, encoding='utf-8-sig')), 1):
        old, new = item['old'], item['new']
        hits = [(j, m.start()) for j, s in enumerate(texts) for m in re.finditer('(?=%s)' % re.escape(old), s)] if old else []
        if len(hits) != 1: bad.append((n, '找到 %d 处，应当正好 1 处' % len(hits), old)); continue
        e, why = plan(paras[hits[0][0]], hits[0][1], old, new)
        if why is None and set(e) & set(every): why = '和前面某一处改到了同样的字'
        if why: bad.append((n, why, old)); continue
        every.update(e)
    if bad:
        print('一处也没有改。对不上的：')
        for n, why, old in bad: print('  第 %d 处：%s。原句：%s' % (n, why, old[:40]))
        return 1

    def sub(m):
        if m.group(3) is None: return m.group()
        chars = list(html.unescape(m.group(3))); touched = False
        for k in range(len(chars)):
            e = every.get((m.start(), k))
            if e: touched = True; chars[k] = e[0] + (chars[k] if e[1] is None else e[1]) + e[2]
        return '<w:t xml:space="preserve">%s</w:t>' % html.escape(''.join(chars), quote=False) if touched else m.group()
    new_xml = TOK.sub(sub, xml)
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as o:
        for i in z.infolist(): o.writestr(i, new_xml.encode('utf-8') if i.filename == DOC else z.read(i.filename))
    return compare(src, dst)


def compare(a, b):
    A, B = zipfile.ZipFile(a), zipfile.ZipFile(b); xa, xb = A.read(DOC).decode('utf-8'), B.read(DOC).decode('utf-8')
    ta, tb = [text(p) for p in paragraphs(xa)], [text(p) for p in paragraphs(xb)]
    n = 0
    for tag, i, j, k, l in difflib.SequenceMatcher(None, ta, tb, autojunk=False).get_opcodes():
        if tag == 'equal': continue
        for x, y in __import__('itertools').zip_longest(ta[i:j], tb[k:l], fillvalue=''):
            if x == y: continue
            n += 1; print('不同 %d\n  旧：%s\n  新：%s' % (n, x or '（没有）', y or '（没有）'))
    print('段落：旧 %d，新 %d；文字不同的 %d 段' % (len(ta), len(tb), n))
    for name, pat in COUNT.items():
        c, d = len(re.findall(pat, xa)), len(re.findall(pat, xb))
        print('%s：旧 %d，新 %d%s' % (name, c, d, '' if c == d else '  ← 不一样'))
    na, nb = set(A.namelist()), set(B.namelist())
    other = sorted((na ^ nb) | {f for f in na & nb if f != DOC and A.read(f) != B.read(f)})
    print('正文以外变了的文件：' + ('、'.join(other) if other else '没有'))
    return 0


if __name__ == '__main__':
    try: sys.stdout.reconfigure(encoding='utf-8')
    except AttributeError: pass
    v = sys.argv[1:]
    if len(v) == 4 and v[0] == 'replace': gate.need(v[3]); sys.exit(replace(*v[1:]))
    if len(v) == 3 and v[0] == 'compare': sys.exit(compare(*v[1:]))
    print(__doc__); sys.exit(2)
