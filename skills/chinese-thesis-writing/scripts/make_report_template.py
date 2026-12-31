# -*- coding: utf-8 -*-
"""生成通用报告的空白模板（report-template.docx）。

正文、图表、公式和参考文献用学位论文那套版式，去掉校名、页眉、声明、答辩这些论文才有的东西：
一个分节，单面，页码在页脚居中，标题靠左、比论文小一号，一级标题不另起一页，图、表、公式从头连着编号。

用法：python make_report_template.py 模板.docx
"""
import os, re, sys
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import wordkit
from wordkit import *

IND2 = '<w:outlineLvl w:val="%d"/>'
def restyle(xml, sid, ppr, rpr):
    new = re.sub(r'<w:pPr>.*?</w:rPr>', lambda m: '<w:pPr>%s</w:pPr><w:rPr>%s</w:rPr>' % (ppr, rpr), re.search(r'<w:style [^>]*w:styleId="%s">.*?</w:style>' % sid, xml, re.S).group(), count=1, flags=re.S)
    return re.sub(r'<w:style [^>]*w:styleId="%s">.*?</w:style>' % sid, lambda m: new, xml, count=1, flags=re.S)
NUM = '<w:keepLines/><w:numPr><w:ilvl w:val="%d"/><w:numId w:val="1"/></w:numPr>'
B = '<w:b/><w:bCs/>'
st = STYLES
for sid, i, before, after, size in (('1', 0, 240, 120, 30), ('2', 1, 120, 60, 28), ('3', 2, 120, 0, 24)):
    st = restyle(st, sid, KEEP + NUM % i + sp(before, after) + IND0 + IND2 % i, B + sz(size))
st = st.replace('</w:styles>', sty('Title0', '报告题目', KEEP + sp(240, 120) + IND0 + CENTER, B + sz(36), nxt='Info0')
                + sty('Info0', '作者和日期', sp(0, 240) + IND0 + CENTER, sz(24), nxt='a')
                + sty('H0', '无编号标题', KEEP + '<w:keepLines/>' + sp(240, 120) + IND0 + IND2 % 0, B + sz(30), nxt='a') + '</w:styles>')
# 页面单面，没有页眉
for gone in ('<w:mirrorMargins/>', '<w:evenAndOddHeaders/>'): assert gone in SETTINGS
se = SETTINGS.replace('<w:mirrorMargins/>', '').replace('<w:evenAndOddHeaders/>', '')
st = st.replace('<w:pBdr><w:bottom w:val="double" w:sz="4" w:space="1" w:color="auto"/></w:pBdr>', '')
foot = part('footer', p(fld('PAGE', '1'), 'ac', CENTER))
END = (f'<w:sectPr><w:footerReference w:type="default" r:id="{foot}"/><w:footnotePr><w:numFmt w:val="decimalEnclosedCircleChinese"/></w:footnotePr>'
       '<w:pgSz w:w="11907" w:h="16840"/><w:pgMar w:top="1701" w:right="1474" w:bottom="1418" w:left="1474" w:header="1134" w:footer="992" w:gutter="0"/>'
       '<w:cols w:space="425"/><w:docGrid w:linePitch="384" w:charSpace="7430"/></w:sectPr>')

def n1(kind, n): return fld(f'SEQ {kind} \\* ARABIC', str(n))
def cap(kind, mark, n, text, style, ppr=''): return p(bm(mark, r(kind) + n1(kind, n)) + r(' ' + text), style, ppr)
def head(level, text, mark): return p(bm(mark, r(text)), str(level))

add(p('【报告题目】', 'Title0'), p('【作者】  【日期】', 'Info0'))
add(p('【开头的概要。有“摘要”“概述”一类栏目名的，用一级标题写在前面。】'))
add(p('【不到十页的报告不要目录，从这一行到目录的最后一行删掉。】'), p('目  录', 'AbsT', sp(240, 120)))
toc = [('1', '【一级标题】', 'R1', 1), ('1.1', '【二级标题】', 'R1_1', 2), ('1.1.1', '【三级标题，尽量不用】', 'R1_1_1', 3), ('1.2', '【二级标题】', 'R1_2', 2), ('2', '【一级标题】', 'R2', 1), ('', '参考文献', 'RRef', 1)]
for i, (num, t, mark, lv) in enumerate(toc):
    pre = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' if i == 0 else ''
    post = '<w:r><w:fldChar w:fldCharType="end"/></w:r>' if i == len(toc) - 1 else ''
    add(p(pre + f'<w:hyperlink w:anchor="{mark}" w:history="1">' + r((num + ' ' if num else '') + t + '\t') + fld(f'PAGEREF {mark} \\h', '1') + '</w:hyperlink>' + post, f'TOC{lv}'))
add(head(1, '【一级标题】', 'R1'), p(r('【正文。小四号，1.2倍行距，首行缩进两字。引用文献这样标】') + cite(1) + r('。【另一篇】') + cite(2) + r('。')))
add(head(2, '【二级标题】', 'R1_1'), p(r('【正文先提到图，图再出现】，如') + ref('RFig1', '图1') + r('所示。')))
add(p(pic('rGray', 9.0, 5.5, '占位图'), 'Fig'), cap('图', 'RFig1', 1, '【图题，末尾不加标点】', 'CapF'))
add(p(r('【带分图的图】如') + ref('RFig2', '图2') + r(NB + '(a)和') + ref('RFig2', '图2') + r(NB + '(b)所示。')))
def sub(x): return p(pic('rGray', 6.6, 4.6, '占位图'), 'Fig', '<w:spacing w:beforeLines="50" w:before="120" w:afterLines="0" w:after="0" w:line="240" w:lineRule="auto"/>') + p(f'({x}) 【分图题】', 'CapS')
add(table([4479, 4480], [(sub('a'), sub('b'))], three=False), cap('图', 'RFig2', 2, '【总图题】', 'CapF', '<w:spacing w:beforeLines="50" w:before="120" w:afterLines="50" w:after="120" w:line="288" w:lineRule="auto"/>'))
add(head(3, '【三级标题，尽量不用】', 'R1_1_1'), p('1）【分条叙述是正文，编号后直接写内容，条末用句号。】'), p('2）【分条叙述的下一条。】'))
add(head(2, '【二级标题】', 'R1_2'), p(r('【正文先提到表，表再出现】，见') + ref('RTab1', '表1') + r('。')))
add(cap('表', 'RTab1', 1, '【表题，末尾不加标点】', 'CapT'))
add(table([2986, 2986, 2987], [(p('【名称】', 'Cell', KEEP), p(r('【量】 ') + r('【符号】', I) + r(' / 【单位】'), 'Cell', KEEP), p('【名称】', 'Cell', KEEP)), ('【内容】', '【数值】', '—'), ('【内容】', '【数值】', '【内容】')]))
add(p('【紧跟在表后面的正文用“表后正文”样式，与表隔开半行。】', 'AftT'))
add(head(1, '【一级标题】', 'R2'), p(r('【公式单独占一行，正文里这样引用】：式（') + ref('REq1', '1') + r('）。')))
add(p(r('\t【在这里插入公式，删掉这几个字】\t（') + bm('REq1', n1('公式', 1)) + r('）'), 'Eq'))
add(p(r('式中：') + r('【符号】', I) + r(' ') + r('——', SONG) + r(' 【释义，需要时写单位】。'), 'Whr'))
add(p(bm('RRef', r('参考文献')), 'H0'))
for i, t in enumerate(('【作者．题名［J］．刊名，年，卷(期)：起止页码．】', '【Author A, Author B, Author C, et al. Title[J]. Journal, Year, Volume(Issue): pages.】'), 1):
    add(p(r('[') + bm(f'Lit{i}', fld('SEQ LitEntry', str(i))) + r(']\t' + t), 'Ref'))

wordkit.NUMBERING = NUMBERING.replace('<w:b w:val="0"/>', '')      # 编号跟着标题加粗
save(sys.argv[1], HEAD + f'<w:document {NS}><w:body>' + ''.join(BODY) + END + '</w:body></w:document>', styles=st, settings=se)
