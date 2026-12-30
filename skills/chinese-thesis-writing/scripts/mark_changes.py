# -*- coding: utf-8 -*-
"""比对改前和改后两份稿子，另出一份带高亮的 Word。文字和改后的一字不差，只多了底色。

用法：  python mark_changes.py 改前 改后 高亮版.docx

改前、改后可以是 .docx，也可以是 .md 或 .txt。改后是 .docx 的，在它的副本上加底色，
图、公式、格式都不动；改后是文字稿的，生成一份只有文字的 Word，<sup>、<sub> 变成上下标。
黄色：改写或新加的。绿色：原文整段挪到了这里，文字没有变。灰色：这个字的旁边删掉了内容。
只用 Python 自带的库，3.8 以上都能跑。
"""
import difflib, html, os, re, sys, zipfile
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import gate
from replace_text import DOC, paragraphs, text

YELLOW, GREEN, GREY = 'yellow', 'green', 'lightGray'
AFTER = 'u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange'.split()
RUN = re.compile(r'<w:r(?=[ >])[^>]*>(?:(?!<w:r[ >]).)*?</w:r>', re.S)
ONE = re.compile(r'(<w:r(?=[ >])[^>]*>)\s*(<w:rPr>.*?</w:rPr>|<w:rPr/>)?\s*(?:<w:lastRenderedPageBreak/>)?\s*<w:t(?=[ >])[^>]*>([^<]*)</w:t>\s*(</w:r>)', re.S)


def read(path):
    if path.lower().endswith('.docx'):
        return [text(p) for p in paragraphs(zipfile.ZipFile(path).read(DOC).decode('utf-8'))]
    return open(path, encoding='utf-8-sig').read().split('\n')


def spots(old, new):
    """同一段改前改后，返回每个字的底色。夹在两处改动中间、不到四个字的，一起标。"""
    c = [None] * len(new); ops = difflib.SequenceMatcher(None, old, new, autojunk=False).get_opcodes(); cut = []
    for tag, a, b, i, j in ops:
        if tag in ('insert', 'replace'): c[i:j] = [YELLOW] * (j - i)
        elif tag == 'delete': cut.append(i)
    for tag, a, b, i, j in ops[1:-1]:
        if tag == 'equal' and j - i < 4 and c[i - 1] and c[j]: c[i:j] = [YELLOW] * (j - i)
    for i in cut:
        k = i - 1 if i else 0
        if new and c[k] is None: c[k] = GREY
    return c


def colours(old, new):
    out, used = [None] * len(new), set(); left = []
    for tag, a, b, i, j in difflib.SequenceMatcher(None, old, new, autojunk=False).get_opcodes():
        if tag == 'equal': used.update(range(a, b)); out[i:j] = [[None] * len(s) for s in new[i:j]]
        else: left += range(i, j)
    where = {}
    for k, s in enumerate(old):
        if k not in used and s.strip(): where.setdefault(s, []).append(k)
    rest = []
    for j in left:
        if not new[j].strip(): out[j] = [None] * len(new[j])
        elif where.get(new[j]): used.add(where[new[j]].pop(0)); out[j] = [GREEN] * len(new[j])
        else: rest.append(j)
    bag = lambda s: {s[i:i + 2] for i in range(len(s) - 1)}
    free = {k: bag(old[k]) for k in range(len(old)) if k not in used and old[k].strip()}; pairs = []
    for j in rest:
        g = bag(new[j])
        for k, h in free.items():
            r = 2.0 * len(g & h) / max(1, len(g) + len(h))
            if r >= 0.4: pairs.append((r, j, k))
    for r, j, k in sorted(pairs, reverse=True):
        if out[j] is None and k not in used: used.add(k); out[j] = spots(old[k], new[j])
    for j in rest:
        if out[j] is None: out[j] = [YELLOW] * len(new[j])
    gone = [k for k in range(len(old)) if k not in used and old[k].strip()]
    pos = {s: j for j, s in enumerate(new)}
    for k in gone:                                   # 整段删掉的，标在它前面那段的最后一个字上
        for p in range(k - 1, -1, -1):
            j = pos.get(old[p])
            if j is not None and new[j].strip():
                if out[j][-1] is None: out[j][-1] = GREY
                break
    return out, len(gone)


def shade(rpr, col):
    inner = re.sub(r'^<w:rPr/?>|</w:rPr>$', '', rpr or ''); inner = re.sub(r'<w:highlight\b[^>]*/>', '', inner)
    m = re.search(r'<w:(?:%s)\b' % '|'.join(AFTER), inner); i = m.start() if m else len(inner)
    return '<w:rPr>%s<w:highlight w:val="%s"/>%s</w:rPr>' % (inner[:i], col, inner[i:])


def mark_docx(src, cols, dst):
    z = zipfile.ZipFile(src); xml = z.read(DOC).decode('utf-8'); at = {}
    for p, c in zip(paragraphs(xml), cols):
        for ch, k in zip(p, c):
            if ch['t'] is not None and k: at.setdefault(ch['t'], {})[ch['k']] = k

    def sub(m):
        s = m.group(); hit = [t for t in range_t(m) if t in at]
        if not hit: return s
        one = ONE.fullmatch(s)
        if not one:                                  # 一截里还有别的东西，整截标
            col = next(iter(at[hit[0]].values())); r = re.search(r'<w:rPr>.*?</w:rPr>|<w:rPr/>', s, re.S)
            if r: return s[:r.start()] + shade(r.group(), col) + s[r.end():]
            i = s.index('>') + 1; return s[:i] + shade('', col) + s[i:]
        chars, marks, out, i = html.unescape(one.group(3)), at[hit[0]], '', 0
        while i < len(chars):
            j = i
            while j < len(chars) and marks.get(j) == marks.get(i): j += 1
            rp = shade(one.group(2), marks[i]) if marks.get(i) else one.group(2) or ''
            out += '%s%s<w:t xml:space="preserve">%s</w:t></w:r>' % (one.group(1), rp, html.escape(chars[i:j], quote=False)); i = j
        return out

    def range_t(m): return [m.start() + t.start() for t in re.finditer(r'<w:t(?=[ >])', m.group())]
    new = RUN.sub(sub, xml)
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as o:
        for i in z.infolist(): o.writestr(i, new.encode('utf-8') if i.filename == DOC else z.read(i.filename))


TAG = re.compile(r'</?su[bp]>')


def plain_docx(paras, cols, dst):
    font = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体"/><w:sz w:val="24"/>'; body = ''
    for s, c in zip(paras, cols):
        runs, i, up, tag = '', 0, '', {m.start(): m.group() for m in TAG.finditer(s)}
        while i < len(s):
            if i in tag:                             # 文字稿里的上下标标签，变成真的上下标
                up = {'<sup>': 'superscript', '<sub>': 'subscript'}.get(tag[i], ''); i += len(tag[i]); continue
            j = i + 1
            while j < len(s) and j not in tag and c[j] == c[i]: j += 1
            rp = '<w:rPr>%s%s</w:rPr>' % (font, '<w:vertAlign w:val="%s"/>' % up if up else '')
            runs += '<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r>' % (shade(rp, c[i]) if c[i] else rp, html.escape(s[i:j], quote=False)); i = j
        body += '<w:p>%s</w:p>' % runs
    W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'; H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    T = 'application/vnd.openxmlformats-'
    with zipfile.ZipFile(dst, 'w', zipfile.ZIP_DEFLATED) as o:
        o.writestr('[Content_Types].xml', H + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="%spackage.relationships+xml"/><Override PartName="/word/document.xml" ContentType="%sofficedocument.wordprocessingml.document.main+xml"/></Types>' % (T, T))
        o.writestr('_rels/.rels', H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
        o.writestr(DOC, H + '<w:document xmlns:w="%s"><w:body>%s<w:sectPr/></w:body></w:document>' % (W, body))


def main(a, b, dst):
    if os.path.abspath(dst) in (os.path.abspath(a), os.path.abspath(b)): sys.exit('高亮版不能和原来的文件同名')
    old, new = read(a), read(b); cols, gone = colours(old, new)
    (mark_docx if b.lower().endswith('.docx') else plain_docx)(*((b, cols, dst) if b.lower().endswith('.docx') else (new, cols, dst)))
    if read(dst) != (new if b.lower().endswith('.docx') else [TAG.sub('', s).replace('\r', '') for s in new]): os.remove(dst); sys.exit('高亮版的文字和改后的不一样，没有保留，请检查')
    n = sum(len(s) for s in new) or 1; y = sum(c.count(YELLOW) for c in cols)
    print('高亮版：%s\n黄色占 %d%%，整段挪动 %d 段，整段删掉 %d 段；文字和改后的一致' % (dst, round(100.0 * y / n), sum(1 for c in cols if c and c[0] == GREEN), gone))


if __name__ == '__main__':
    try: sys.stdout.reconfigure(encoding='utf-8')
    except AttributeError: pass
    if len(sys.argv) != 4: print(__doc__); sys.exit(2)
    gate.need(sys.argv[3]); main(*sys.argv[1:])
