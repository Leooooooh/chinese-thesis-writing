# -*- coding: utf-8 -*-
"""生成 Word 模板共用的零件：样式、段落、域、表格、分节、存盘。被 make_template.py 和 make_report_template.py 调用，不单独运行。

只用 Python 自带的库。
"""
import json, re, struct, sys, zipfile, zlib
from xml.sax.saxutils import escape


NS = ('xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"')
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
NB = '\u00a0'

# ---------------------------------------------------------------- 样式
def sty(sid, name, ppr='', rpr='', base='a', nxt=None, ui='', custom=True, typ='paragraph'):
    return (f'<w:style w:type="{typ}"' + (' w:customStyle="1"' if custom else '') +
            f' w:styleId="{sid}"><w:name w:val="{name}"/>' +
            (f'<w:basedOn w:val="{base}"/>' if base else '') +
            (f'<w:next w:val="{nxt}"/>' if nxt else '') + ui + '<w:qFormat/>' +
            (f'<w:pPr>{ppr}</w:pPr>' if ppr else '') + (f'<w:rPr>{rpr}</w:rPr>' if rpr else '') + '</w:style>')

def sz(half):
    return f'<w:sz w:val="{half}"/><w:szCs w:val="{half}"/>'

def sp(before=0, after=0, line=288):
    return (f'<w:spacing w:beforeLines="{before*100//240}" w:before="{before}" w:afterLines="{after*100//240}" '
            f'w:after="{after}" w:line="{line}" w:lineRule="auto"/>')

IND0 = '<w:ind w:firstLineChars="0" w:firstLine="0"/>'
CENTER = '<w:jc w:val="center"/>'
KEEP = '<w:keepNext/>'
TOCTAB = '<w:tabs><w:tab w:val="right" w:leader="dot" w:pos="8949"/></w:tabs>'

def toc(left, hang):
    return (TOCTAB + sp() + f'<w:ind w:left="{left+hang}" w:right="480" w:hanging="{hang}" w:firstLineChars="0"/><w:jc w:val="left"/>')

STYLES = HEAD + f'<w:styles {NS}>' + (
    '<w:docDefaults><w:rPrDefault><w:rPr>'
    '<w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman" w:cs="Times New Roman"/>'
    '<w:lang w:val="en-US" w:eastAsia="zh-CN" w:bidi="ar-SA"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>'
    '<w:style w:type="paragraph" w:default="1" w:styleId="a"><w:name w:val="Normal"/><w:qFormat/><w:pPr>'
    '<w:widowControl w:val="0"/><w:snapToGrid w:val="0"/><w:spacing w:before="0" w:after="0" w:line="288" w:lineRule="auto"/>'
    '<w:ind w:firstLineChars="200" w:firstLine="480"/><w:jc w:val="both"/></w:pPr>'
    '<w:rPr><w:kern w:val="2"/>' + sz(24) + '</w:rPr></w:style>'
    '<w:style w:type="character" w:default="1" w:styleId="a0"><w:name w:val="Default Paragraph Font"/><w:semiHidden/></w:style>'
    '<w:style w:type="table" w:default="1" w:styleId="a1"><w:name w:val="Normal Table"/><w:semiHidden/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/>'
    '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>'
    '<w:style w:type="numbering" w:default="1" w:styleId="a2"><w:name w:val="No List"/><w:semiHidden/></w:style>'
    + sty('1', 'heading 1', KEEP + '<w:keepLines/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' + sp(480, 240) + IND0 + CENTER + '<w:outlineLvl w:val="0"/>', '<w:kern w:val="44"/>' + sz(32), nxt='a', custom=False)
    + sty('2', 'heading 2', KEEP + '<w:keepLines/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr>' + sp(240, 120) + IND0 + '<w:outlineLvl w:val="1"/>', sz(30), nxt='a', custom=False)
    + sty('3', 'heading 3', KEEP + '<w:keepLines/><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr>' + sp(120, 0) + '<w:ind w:firstLineChars="200" w:firstLine="560"/><w:outlineLvl w:val="2"/>', sz(28), nxt='a', custom=False)
    + sty('4', 'heading 4', KEEP + '<w:keepLines/><w:numPr><w:ilvl w:val="3"/><w:numId w:val="1"/></w:numPr>' + sp() + '<w:ind w:firstLineChars="200" w:firstLine="480"/><w:outlineLvl w:val="3"/>', sz(24), nxt='a', custom=False)
    + sty('H1x', '一级标题（无编号）', KEEP + '<w:keepLines/>' + sp(480, 240) + IND0 + CENTER + '<w:outlineLvl w:val="0"/>', '<w:kern w:val="44"/>' + sz(32), nxt='a')
    + sty('AbsT', '摘要和目录标题', KEEP + sp(480, 240) + IND0 + CENTER, sz(32), nxt='a')
    + sty('AbsE', '英文摘要正文', sp(0, 240) + IND0)
    + sty('KwC', '关键词和论文类型', sp(240, 0) + IND0)
    + sty('KwE', '英文关键词和论文类型', sp(0, 240) + IND0)
    + sty('TOC1', 'toc 1', toc(0, 180), nxt='a', ui='<w:uiPriority w:val="39"/>', custom=False)
    + sty('TOC2', 'toc 2', toc(240, 360), nxt='a', ui='<w:uiPriority w:val="39"/>', custom=False)
    + sty('TOC3', 'toc 3', toc(480, 540), nxt='a', ui='<w:uiPriority w:val="39"/>', custom=False)
    + sty('ET1', '英文目录1', toc(0, 180)) + sty('ET2', '英文目录2', toc(240, 360)) + sty('ET3', '英文目录3', toc(480, 540))
    + sty('Fig', '图', KEEP + '<w:spacing w:beforeLines="50" w:before="120" w:afterLines="25" w:after="60" w:line="240" w:lineRule="auto"/>' + IND0 + CENTER, nxt='CapF')
    + sty('CapS', '分图题', KEEP + sp() + IND0 + CENTER, sz(21))
    + sty('CapF', '图题', '<w:spacing w:beforeLines="25" w:before="60" w:afterLines="50" w:after="120" w:line="288" w:lineRule="auto"/>' + IND0 + CENTER, sz(21), nxt='a')
    + sty('CapT', '表题', KEEP + '<w:spacing w:beforeLines="50" w:before="120" w:afterLines="25" w:after="60" w:line="288" w:lineRule="auto"/>' + IND0 + CENTER, sz(21), nxt='a')
    + sty('Cell', '表内文字', sp(60) + IND0 + CENTER, sz(21))
    + sty('AftT', '表后正文', '<w:spacing w:beforeLines="50" w:before="120" w:after="0" w:line="288" w:lineRule="auto"/>', nxt='a')
    + sty('Eq', '公式', KEEP + '<w:tabs><w:tab w:val="center" w:pos="4479"/><w:tab w:val="right" w:pos="8959"/></w:tabs><w:spacing w:beforeLines="50" w:before="120" w:afterLines="50" w:after="120" w:line="260" w:lineRule="auto"/>' + IND0 + '<w:jc w:val="left"/>', nxt='Whr')
    + sty('Whr', '式中', sp() + IND0, nxt='a')
    + sty('Ref', '参考文献', '<w:tabs><w:tab w:val="left" w:pos="420"/></w:tabs>' + sp() + '<w:ind w:left="420" w:hanging="420" w:firstLineChars="0"/>', sz(21))
    + sty('Sym', '符号表文字', sp() + IND0 + '<w:jc w:val="left"/>')
    + sty('Sect', '分节符', '<w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>' + IND0, sz(2))
    + sty('ad', 'header', '<w:pBdr><w:bottom w:val="double" w:sz="4" w:space="1" w:color="auto"/></w:pBdr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>' + IND0 + CENTER, sz(21), custom=False)
    + sty('ac', 'footer', '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>' + IND0 + '<w:jc w:val="left"/>', sz(18), custom=False)
    + sty('af', 'footnote text', '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>' + IND0 + '<w:jc w:val="left"/>', sz(18), custom=False)
    + sty('af7', 'footnote reference', '', '<w:vertAlign w:val="superscript"/>', base='a0', custom=False, typ='character')
) + '</w:styles>'

def lvl(i, text, pstyle, suff):
    return (f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="{pstyle}"/><w:suff w:val="{suff}"/>'
            f'<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="宋体" w:hint="default"/><w:b w:val="0"/><w:i w:val="0"/></w:rPr></w:lvl>')
NUMBERING = HEAD + f'<w:numbering {NS}><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/>' + \
    lvl(0, '%1  ', '1', 'nothing') + lvl(1, '%1.%2', '2', 'space') + lvl(2, '%1.%2.%3', '3', 'space') + lvl(3, '%4）', '4', 'nothing') + \
    '</w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'

SETTINGS = HEAD + f'<w:settings {NS}>' + (
    '<w:zoom w:percent="100"/><w:mirrorMargins/><w:bordersDoNotSurroundHeader/><w:bordersDoNotSurroundFooter/>'
    '<w:defaultTabStop w:val="480"/><w:evenAndOddHeaders/><w:noPunctuationKerning/>'
    '<w:characterSpacingControl w:val="compressPunctuation"/>'
    '<w:footnotePr><w:footnote w:id="-1"/><w:footnote w:id="0"/></w:footnotePr>'
    '<w:compat><w:spaceForUL/><w:balanceSingleByteDoubleByteWidth/><w:doNotLeaveBackslashAlone/><w:ulTrailSpace/>'
    '<w:doNotExpandShiftReturn/><w:adjustLineHeightInTable/><w:useFELayout/>'
    + ''.join(f'<w:compatSetting w:name="{n}" w:uri="http://schemas.microsoft.com/office/word" w:val="{v}"/>' for n, v in
              (('compatibilityMode', 15), ('overrideTableStyleFontSizeAndJustification', 1), ('enableOpenTypeFeatures', 1),
               ('doNotFlipMirrorIndents', 1), ('differentiateMultirowTableHeaders', 1), ('useWord2013TrackBottomHyphenation', 0)))
    + '</w:compat><w:themeFontLang w:val="en-US" w:eastAsia="zh-CN"/><w:decimalSymbol w:val="."/><w:listSeparator w:val=","/></w:settings>')

# ---------------------------------------------------------------- 段落和文字
_bm = [0]
def r(text, rpr=''):
    out = []
    for i, part in enumerate(text.split('\t')):
        if i: out.append('<w:tab/>')
        if part: out.append(f'<w:t xml:space="preserve">{escape(part)}</w:t>')
    return '<w:r>' + (f'<w:rPr>{rpr}</w:rPr>' if rpr else '') + ''.join(out) + '</w:r>'
def fld(code, shown, rpr=''):
    pr = f'<w:rPr>{rpr}</w:rPr>' if rpr else ''
    return (f'<w:r>{pr}<w:fldChar w:fldCharType="begin"/></w:r><w:r>{pr}<w:instrText xml:space="preserve"> {code} </w:instrText></w:r>'
            f'<w:r>{pr}<w:fldChar w:fldCharType="separate"/></w:r>{r(shown, rpr)}<w:r>{pr}<w:fldChar w:fldCharType="end"/></w:r>')
def bm(name, inner):
    if name.startswith('Sec'): inner = bm('_Toc' + name, inner)      # 标题另有一个书签，专给中文目录用
    _bm[0] += 1; i = _bm[0]
    return f'<w:bookmarkStart w:id="{i}" w:name="{name}"/>{inner}<w:bookmarkEnd w:id="{i}"/>'
def tocmark(name): return '_Toc' + name if name and name.startswith('Sec') else name
def p(inner='', style=None, ppr=''):
    if inner and not inner.startswith('<'): inner = r(inner)
    s = f'<w:pStyle w:val="{style}"/>' if style else ''
    return '<w:p>' + (f'<w:pPr>{s}{ppr}</w:pPr>' if s or ppr else '') + inner + '</w:p>'
SUP = '<w:vertAlign w:val="superscript"/>'
SUB = '<w:vertAlign w:val="subscript"/>'
I = '<w:i/>'
SONG = '<w:rFonts w:hint="eastAsia"/>'
TNR = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/>'      # ℃ 只设西文字体不够，中文字体也要设
def cite(n): return r('[', SUP) + fld(f'REF Lit{n} \\h \\* CHARFORMAT', str(n), SUP) + r(']', SUP)
def ref(name, shown): return fld(f'REF {name} \\h', shown)
def no(kind, chap, n): return r(f'{chap}-') + fld(f'SEQ {kind}{chap} \\* ARABIC', str(n))   # 每章一个序列，如“图2”，章内自动编号
def capfig(chap, n, text): return p(bm(f'Fig{chap}_{n}', r('图') + no('图', chap, n)) + r(' ' + text), 'CapF')
def captab(chap, n, text): return p(bm(f'Tab{chap}_{n}', r('表') + no('表', chap, n)) + r(' ' + text), 'CapT')
def eq(chap, n):
    return p(r('\t【在这里插入 MathType 公式，删掉这几个字】\t（') + bm(f'Eq{chap}_{n}', no('公式', chap, n)) + r('）'), 'Eq')

HEADS = []   # (级别, 书签, 编号, 中文, 英文)
def h(level, num, cn, en, mark):
    HEADS.append((level, mark, num, cn, en))
    return p(bm(mark, r(cn)), str(level) if num else 'H1x')

_pic = [0]
def pic(rid, cm_w, cm_h, name):
    _pic[0] += 1; i = _pic[0]; cx, cy = int(cm_w * 360000), int(cm_h * 360000)
    return (f'<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="{cx}" cy="{cy}"/><wp:docPr id="{i}" name="{name}"/>'
            f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">{_picx(rid, cx, cy, i, name)}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>')
def _picx(rid, cx, cy, i, name):
    return (f'<pic:pic><pic:nvPicPr><pic:cNvPr id="{i}" name="{name}"/><pic:cNvPicPr><a:picLocks noChangeAspect="1"/></pic:cNvPicPr></pic:nvPicPr>'
            f'<pic:blipFill><a:blip r:embed="{rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
            f'<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>')

# ---------------------------------------------------------------- 封面的校名图、学校的声明（声明在模板里只留位置）
LOGO_BOX = 3670935, 853440
def logo(cx, cy):
    _pic[0] += 1; i = _pic[0]
    return p('<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="114300" distR="114300" simplePos="0" relativeHeight="251658240" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">'
             '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:align>center</wp:align></wp:positionH><wp:positionV relativeFrom="margin"><wp:posOffset>720090</wp:posOffset></wp:positionV>'
             f'<wp:extent cx="{cx}" cy="{cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapTopAndBottom/><wp:docPr id="{i}" name="校名" descr="校名"/>'
             f'<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">{_picx("rLogo", cx, cy, i, "校名")}</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>',
             None, '<w:spacing w:line="480" w:lineRule="atLeast"/>' + IND0 + '<w:jc w:val="left"/>')
def declare(lines):
    """学校的声明，一行一段。标题、签名和最后的括号照学校的样子排，其余照正文。"""
    out = []
    for t in lines:
        if re.match(r'学位论文.{0,12}声明(（\d）)?$', t): out.append(p(r(t, sz(32)), None, '<w:spacing w:beforeLines="200" w:before="480" w:afterLines="100" w:after="240" w:line="288" w:lineRule="auto"/>' + IND0 + CENTER))
        elif '（签名）' in t: out.append(p(t, None, '<w:spacing w:before="240" w:line="264" w:lineRule="auto"/><w:jc w:val="left"/>'))
        elif t[0] in '(（' and t[-1] in ')）': out.append(p(t, None, '<w:spacing w:before="240"/>' + IND0))
        else: out.append(p(t, None, '<w:spacing w:line="264" w:lineRule="auto"/>'))
    return out
NODECLARE = declare(['学位论文独创性声明', '【学校的声明原文。从学校发的模板里原样放进来，一字不改。】'])

# ---------------------------------------------------------------- 分节、页眉、页脚
PARTS, RELS = {}, []
def part(kind, inner):
    n = len([k for k in PARTS if k.startswith(kind)]) + 1
    fn = f'{kind}{n}.xml'; tag = 'hdr' if kind == 'header' else 'ftr'
    PARTS[fn] = HEAD + f'<w:{tag} {NS}>{inner}</w:{tag}>'
    rid = f'r{kind[0].upper()}{n}'
    RELS.append((rid, kind, fn)); return rid
def header(inner): return part('header', p(inner, 'ad'))
PAGENO = p(fld('PAGE', '1'), 'ac', '<w:framePr w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="outside" w:y="1"/>')
H_EVEN, F_PAGE = [None], [None]      # 默认的双数页页眉和页脚，由用的人填
def sect(kind='nextPage', odd=None, even=None, foot=None, fmt=None, start=None, footnote=False):
    s = '<w:sectPr>'
    if odd:
        for t, x in (('even', even or H_EVEN[0]), ('default', odd)): s += f'<w:headerReference w:type="{t}" r:id="{x}"/>'
        for t in ('even', 'default'): s += f'<w:footerReference w:type="{t}" r:id="{foot or F_PAGE[0]}"/>'
    if footnote: s += '<w:footnotePr><w:numFmt w:val="decimalEnclosedCircleChinese"/><w:numStart w:val="1"/><w:numRestart w:val="eachSect"/></w:footnotePr>'
    s += (f'<w:type w:val="{kind}"/><w:pgSz w:w="11907" w:h="16840"/>'
          '<w:pgMar w:top="1701" w:right="1474" w:bottom="1418" w:left="1474" w:header="1134" w:footer="992" w:gutter="0"/>')
    if fmt or start: s += '<w:pgNumType' + (f' w:fmt="{fmt}"' if fmt else '') + (f' w:start="{start}"' if start else '') + '/>'
    return s + '<w:cols w:space="425"/><w:docGrid w:linePitch="384" w:charSpace="7430"/></w:sectPr>'
BODY = []
def add(*xs): BODY.extend(xs)
def end(**k):
    """分节符单独占一个 1 磅高的段落，填正文、删占位文字时不会碰掉它。"""
    BODY.append(p('', 'Sect', sect(**k)))

# ---------------------------------------------------------------- 表格
def cellp(text, style='Cell'): return p(text, style)
def tcell(w, inner, bottom=''):
    return f'<w:tc><w:tcPr><w:tcW w:w="{w}" w:type="dxa"/>' + (f'<w:tcBorders><w:bottom w:val="single" w:sz="{bottom}" w:space="0" w:color="auto"/></w:tcBorders>' if bottom else '') + f'<w:vAlign w:val="center"/></w:tcPr>{inner}</w:tc>'
def table(widths, rows, three=True, style='Cell', caption=''):
    bd = ('<w:tblBorders><w:top w:val="single" w:sz="12" w:space="0" w:color="auto"/><w:bottom w:val="single" w:sz="12" w:space="0" w:color="auto"/></w:tblBorders>' if three else '')
    x = (f'<w:tbl><w:tblPr><w:tblW w:w="{sum(widths)}" w:type="dxa"/><w:jc w:val="center"/>{bd}<w:tblLayout w:type="fixed"/>'
         '<w:tblCellMar><w:left w:w="40" w:type="dxa"/><w:right w:w="40" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>'
         + ''.join(f'<w:gridCol w:w="{w}"/>' for w in widths) + '</w:tblGrid>')
    for i, row in enumerate(rows):
        x += '<w:tr><w:trPr><w:cantSplit/>' + ('<w:tblHeader/>' if three and i == 0 else '') + '<w:jc w:val="center"/></w:trPr>'
        x += ''.join(tcell(w, c if c.startswith('<w:p>') else cellp(c, style), '8' if three and i == 0 else '') for w, c in zip(widths, row)) + '</w:tr>'
    return x + '</w:tbl>'

# ---------------------------------------------------------------- 脚注、占位图、存盘
FOOTNOTES = HEAD + f'<w:footnotes {NS}><w:footnote w:type="separator" w:id="-1"><w:p><w:pPr>{IND0}</w:pPr><w:r><w:separator/></w:r></w:p></w:footnote>' \
    f'<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:pPr>{IND0}</w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' \
    '<w:footnote w:id="1">' + p('<w:r><w:rPr><w:rStyle w:val="af7"/></w:rPr><w:footnoteRef/></w:r>' + r(' 【脚注内容，小五号。】'), 'af') + '</w:footnote></w:footnotes>'

def png(w, h, dpi=300):
    """浅灰底、深灰边的占位图。"""
    edge, mid = b'\x90' * w, b'\x90' * 4 + b'\xec' * (w - 8) + b'\x90' * 4
    raw = b''.join(b'\0' + (edge if y < 4 or y >= h - 4 else mid) for y in range(h))
    def ch(t, d): return struct.pack('>I', len(d)) + t + d + struct.pack('>I', zlib.crc32(t + d))
    ppm = int(dpi / 0.0254)
    return b'\x89PNG\r\n\x1a\n' + ch(b'IHDR', struct.pack('>IIBBBBB', w, h, 8, 0, 0, 0, 0)) + ch(b'pHYs', struct.pack('>IIB', ppm, ppm, 1)) + ch(b'IDAT', zlib.compress(raw, 9)) + ch(b'IEND', b'')

RT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
PKG = 'http://schemas.openxmlformats.org/package/2006/'
WM = 'application/vnd.openxmlformats-officedocument.wordprocessingml.'
def save(out, doc, emf=None, styles=None, settings=None):
    styles, settings = styles or STYLES, settings or SETTINGS
    files = {
        '[Content_Types].xml': HEAD + f'<Types xmlns="{PKG}content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="emf" ContentType="image/x-emf"/>'
            f'<Override PartName="/word/document.xml" ContentType="{WM}document.main+xml"/>'
            + ''.join(f'<Override PartName="/word/{x}.xml" ContentType="{WM}{x}+xml"/>' for x in ('styles', 'numbering', 'settings', 'footnotes'))
            + ''.join(f'<Override PartName="/word/{fn}" ContentType="{WM}{k}+xml"/>' for _, k, fn in RELS)
            + f'<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>',
        '_rels/.rels': HEAD + f'<Relationships xmlns="{PKG}relationships"><Relationship Id="rId1" Type="{RT}officeDocument" Target="word/document.xml"/>'
            f'<Relationship Id="rId2" Type="{PKG}relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>',
        'docProps/core.xml': HEAD + f'<cp:coreProperties xmlns:cp="{PKG}metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/"><dc:title></dc:title><dc:creator></dc:creator></cp:coreProperties>',
        'word/_rels/document.xml.rels': HEAD + f'<Relationships xmlns="{PKG}relationships">'
            + ''.join(f'<Relationship Id="rS{i}" Type="{RT}{x}" Target="{x}.xml"/>' for i, x in enumerate(('styles', 'numbering', 'settings', 'footnotes')))
            + ''.join(f'<Relationship Id="{i}" Type="{RT}{k}" Target="{fn}"/>' for i, k, fn in RELS)
            + (f'<Relationship Id="rLogo" Type="{RT}image" Target="media/logo.emf"/>' if emf else '') + f'<Relationship Id="rGray" Type="{RT}image" Target="media/gray.png"/></Relationships>',
        'word/document.xml': doc, 'word/styles.xml': styles, 'word/numbering.xml': NUMBERING, 'word/settings.xml': settings, 'word/footnotes.xml': FOOTNOTES,
        'word/media/gray.png': png(1063, 650)}
    if emf: files['word/media/logo.emf'] = open(emf, 'rb').read()
    files.update({f'word/{k}': v for k, v in PARTS.items()})
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, d in files.items():
            zi = zipfile.ZipInfo(n, (2026, 1, 1, 0, 0, 0)); zi.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(zi, d if isinstance(d, bytes) else d.encode('utf-8'))
