# -*- coding: utf-8 -*-
"""生成西安交通大学硕士学位论文空白模板（thesis-template.docx）。

样式在 wordkit.py，论文的结构和分节在本文件里，不读任何论文，所以模板里不会带进论文内容。封面的校名图是 assets/school-logo.emf，学校的声明只留位置。

用法：python make_template.py 模板.docx [页码.json] [标题清单.json]
页码.json 不给，目录里的页码先都是占位，打开 Word 更新目录就对了
"""
import json, os, sys
sys.dont_write_bytecode = True
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from wordkit import *

OUT = sys.argv[1]
PAGES = json.load(open(sys.argv[2], encoding='utf-8')) if len(sys.argv) > 2 else {}
SCHOOL = '西安交通大学硕士学位论文'
H_NONE = part('header', p('', None, IND0)); F_NONE = part('footer', p('', 'ac'))
H_EVEN[0] = header(SCHOOL); F_PAGE[0] = part('footer', PAGENO)
F_KW = part('footer', p('*表示非汉语主题词', 'ac') + PAGENO)
# ---------------------------------------------------------------- 题名页和答辩委员会页
BIG = sz(32); B = '<w:b/><w:bCs/>'
def tc(text='', rpr='', before=0, after=0, line='<LINE>', extra=''):
    ln = {'<LINE>': 'w:line="288" w:lineRule="auto"', 'x1.5': 'w:line="360" w:lineRule="auto"', 'x2': 'w:line="480" w:lineRule="atLeast"'}[line]
    return p(r(text, rpr) if text else '', None, f'<w:spacing w:before="{before}" w:after="{after}" {ln}/>' + (extra or IND0) + ('' if extra else CENTER) + (f'<w:rPr>{rpr}</w:rPr>' if rpr else ''))
add(logo(*LOGO_BOX))
add(tc('硕士学位论文', sz(44), before=720, line='x2'))
add(tc('【中文题目，不超过35个汉字】', B + BIG, before=1900))
for i, t in enumerate(('学位申请人：【姓名】', '指导教师：【姓名】教授', '学科名称：【从学校的学科目录里选】', '【2027】年【05】月')):
    add(tc(t, BIG, before=3300 if i == 0 else 240, after=240))
end(kind='nextPage', odd=H_NONE, even=H_NONE, foot=F_NONE)
add(tc('【英文题目，实词首字母大写】', B + BIG, before=700))
for i, t in enumerate(('A thesis submitted to', 'Xi’an Jiaotong University', 'in partial fulfillment of the requirements', 'for the degree of', 'Master of 【Engineering】')):
    add(tc(t, BIG, before=2000 if i == 0 else 0, line='x1.5'))
for i, t in enumerate(('By', '【名在前，姓在后】', 'Supervisor: Prof. 【名在前，姓在后】', '【学科英文名称】', '【May 2027】')):
    add(tc(t, BIG, before=900 if i == 0 else 0, line='x1.5'))
end(kind='oddPage')
add(tc('硕士学位论文答辩委员会', B + BIG, before=700))
add(tc('【中文题目】', B + BIG, before=560))
L3 = '<w:ind w:firstLineChars="300" w:firstLine="960"/>'
add(tc('答辩人：【姓名】', BIG, before=1700, line='x1.5', extra=L3), tc('答辩委员会委员：', BIG, line='x1.5', extra=L3))
for i in range(5):
    add(tc('【单位、姓名】：' + '_' * 16 + ('（注：主席）' if i == 0 else ''), BIG, line='x1.5', extra='<w:ind w:left="1600" w:firstLineChars="0" w:firstLine="0"/>'))
add(tc('答辩时间：【2027】年【05】月【XX】日', BIG, line='x1.5', extra=L3), tc('答辩地点：【地点】', BIG, line='x1.5', extra=L3))
end(kind='nextPage')

# ---------------------------------------------------------------- 摘要
add(p(bm('AbsCN', r('摘  要')), 'AbsT'))
add(p('【中文摘要正文。每段首行缩进两字，一般不用图、表和不通用的符号。】'), p('【中文摘要下一段。英文摘要的段落要和中文一一对应。】'))
add(p(r('关 键 词：', B) + r('【关键词一】；【关键词二】；【关键词三】') + r('*', SUP), 'KwC'))
add(p(r('论文类型：', B) + r('【应用基础】'), 'KwC'))
end(kind='oddPage', odd=header('摘  要'), foot=F_KW, fmt='upperRoman', start=1, footnote=True)
add(p(bm('AbsEN', r('ABSTRACT')), 'AbsT'))
add(p('【英文摘要正文。开头不空格，段与段之间的空行已经设在样式里，不用敲空行。】', 'AbsE'), p('【英文摘要下一段。】', 'AbsE'))
add(p(r('KEY WORDS: ', B) + r('【First keyword】; 【Second keyword】; 【Third keyword】') + r('*', SUP), 'KwE'))
add(p(r('TYPE OF DISSERTATION: ', B) + r('【Application Fundamentals】'), 'KwE'))
end(odd=header('ABSTRACT'), fmt='upperRoman')
TOC_AT = len(BODY)      # 目录最后再填

# ---------------------------------------------------------------- 主要符号表
SYM = [(p('主要符号表', 'AbsT')),
       table([2200, 6519], [(p(r('【符号】', I), 'Sym'), p('【名称】 / 【单位】', 'Sym')), (p('【缩略词】', 'Sym'), p('【中文全称】，【英文全称】', 'Sym'))], three=False).replace('<w:jc w:val="center"/><w:tblLayout', '<w:tblInd w:w="240" w:type="dxa"/><w:tblLayout').replace('<w:trPr><w:cantSplit/><w:jc w:val="center"/></w:trPr>', '<w:trPr><w:cantSplit/></w:trPr>')]

# ---------------------------------------------------------------- 正文
MAIN_START = None
def body():
    add(h(1, '1', '绪论', 'Introduction', 'Sec1'))
    add(h(2, '1.1', '【二级标题】', '【Level 2 Heading】', 'Sec1_1'))
    add(p(r('【正文。小四号，1.2倍行距，首行缩进两字。引用文献这样标】') + cite(1) + r('。【同时引用两篇这样标】') + r('[', SUP) + fld('REF Lit1 \\h \\* CHARFORMAT', '1', SUP) + r(', ', SUP) + fld('REF Lit2 \\h \\* CHARFORMAT', '2', SUP) + r(']', SUP) + r('。')))
    add(h(2, '1.2', '【二级标题】', '【Level 2 Heading】', 'Sec1_2'))
    add(h(3, '1.2.1', '【三级标题】', '【Level 3 Heading】', 'Sec1_2_1'))
    add(p('【正文。】'))
    add(p('1）【分条叙述是正文，编号后直接写内容，条末用句号。】'), p('2）【分条叙述的下一条。】'))
    end(kind='oddPage', odd=header('1  绪论'), fmt='decimal', start=1, footnote=True)

    add(h(1, '2', '【第二章标题】', '【Chapter 2 Title】', 'Sec2'))
    add(p('【正文。】'))
    add(h(2, '2.1', '【二级标题】', '【Level 2 Heading】', 'Sec2_1'))
    add(h(3, '2.1.1', '【三级标题】', '【Level 3 Heading】', 'Sec2_1_1'))
    add(p(r('【正文先提到图，图再出现】，如') + ref('Fig2_1', '图2-1') + r('所示。')))
    add(p(pic('rGray', 9.0, 5.5, '占位图'), 'Fig'), capfig(2, 1, '【图题，末尾不加标点】'))
    add(p(r('【带分图的图】如') + ref('Fig2_2', '图2-2') + r(NB + '(a)和') + ref('Fig2_2', '图2-2') + r(NB + '(b)所示。')))
    def sub(letter): return p(pic('rGray', 6.6, 4.6, '占位图'), 'Fig', '<w:spacing w:beforeLines="50" w:before="120" w:afterLines="0" w:after="0" w:line="240" w:lineRule="auto"/>') + p(f'({letter}) 【分图题】', 'CapS')
    add(table([4479, 4480], [(sub('a'), sub('b'))], three=False))
    add(p(bm('Fig2_2', r('图') + no('图', 2, 2)) + r(' ' + '【总图题】'), 'CapF', '<w:spacing w:beforeLines="50" w:before="120" w:afterLines="50" w:after="120" w:line="288" w:lineRule="auto"/>'))
    add(h(3, '2.1.2', '【三级标题】', '【Level 3 Heading】', 'Sec2_1_2'))
    add(p(r('【正文先提到表，表再出现】，见') + ref('Tab2_1', '表2-1') + r('。')))
    add(captab(2, 1, '【表题，末尾不加标点】'))
    add(table([2986, 2986, 2987], [(p('【名称】', 'Cell', KEEP), p(r('【量】 ') + r('【符号】', I) + r(' / 【单位】'), 'Cell', KEEP), p('【名称】', 'Cell', KEEP)),
                                   ('【内容】', '【数值】', '—'), ('【内容】', '【数值】', '【内容】')]))
    add(p('【紧跟在表后面的正文用“表后正文”样式，与表隔开半行。】', 'AftT'))
    add(h(2, '2.2', '【二级标题】', '【Level 2 Heading】', 'Sec2_2'))
    add(p(r('【公式单独占一行，正文里这样引用】：式（') + ref('Eq2_1', '2-1') + r('）。')))
    add(eq(2, 1))
    add(p(r('式中：') + r('【符号】', I) + r(' ') + r('——', SONG) + r(' 【释义】；') + r('【符号】', I) + r(' ') + r('——', SONG) + r(' 【释义，需要时写单位】。'), 'Whr'))
    add(p(r('【需要脚注时用 Word 的“插入脚注”，序号在标点前面】') + '<w:r><w:rPr><w:rStyle w:val="af7"/></w:rPr><w:footnoteReference w:id="1"/></w:r>' + r('。')))
    add(h(2, '2.3', '本章小结', 'Summary', 'Sec2_3'), p('【正文。】'))
    end(kind='nextPage', odd=header('2  【第二章标题】'), footnote=True)
    for c in (3, 4):
        add(h(1, str(c), f'【第{"三四"[c-3]}章标题】', f'【Chapter {c} Title】', f'Sec{c}'), p('【正文。】'))
        add(h(2, f'{c}.1', '【二级标题】', '【Level 2 Heading】', f'Sec{c}_1'), p('【正文。】'))
        add(h(2, f'{c}.2', '本章小结', 'Summary', f'Sec{c}_2'), p('【正文。】'))
        end(kind='nextPage', odd=header(f'{c}  【第{"三四"[c-3]}章标题】'), footnote=True)
    add(h(1, '5', '结论与展望', 'Conclusions and Prospects', 'Sec5'))
    add(h(2, '5.1', '结论', 'Conclusions', 'Sec5_1'), p('【正文。】'))
    add(h(2, '5.2', '展望', 'Prospects', 'Sec5_2'), p('【正文。】'))
    end(kind='nextPage', odd=header('5  结论与展望'), footnote=True)
    # 后置部分
    add(h(1, '', '致  谢', 'Acknowledgements', 'SecAck'), p(''))
    end(odd=header('致  谢'))
    add(h(1, '', '参考文献', 'References', 'SecRef'))
    for i, t in enumerate(('【作者．题名［J］．刊名，年，卷(期)：起止页码．】', '【Author A, Author B, Author C, et al. Title[J]. Journal, Year, Volume(Issue): pages.】'), 1):
        add(p(r('[') + bm(f'Lit{i}', fld('SEQ LitEntry', str(i))) + r(']\t' + t), 'Ref'))
    end(odd=header('参考文献'))
    add(h(1, '', '附录A  【附录标题】', 'Appendix A  【Title】', 'SecApp'), p('【没有附录时，从这个标题到下一个标题之前全部删掉，分节符也删。图、表、公式单独编号，如“附录A-图1”。】'))
    end(odd=header('附录A  【附录标题】'))
    add(h(1, '', '攻读学位期间取得的研究成果', 'Achievements', 'SecAch'))
    add(p('[1]\t【按参考文献的格式写，从[1]起单独编号。】', 'Ref'))
    end(odd=header('攻读学位期间取得的研究成果'))
    add(h(1, '', '答辩委员会会议决议', 'Decision of Defense Committee', 'SecDec'))
    add(p('【按学校模板填写，与答辩决议书一致。】', None, '<w:spacing w:line="400" w:lineRule="exact"/>'))
    end(odd=header('答辩委员会会议决议'))
    add(h(1, '', '常规评阅人名单', 'General Reviewers List', 'SecRev'))
    add(p('本学位论文共接受【X】位专家评阅，其中常规评阅人【X】名，名单如下：', None, '<w:spacing w:before="480" w:after="120" w:line="400" w:lineRule="exact"/>' + IND0 + CENTER))
    row = tuple(p(x, None, '<w:spacing w:line="400" w:lineRule="exact"/>' + IND0 + CENTER) for x in ('【姓名】', '【职称】', '【工作单位】'))
    add(table([2129, 1659, 3949], [row, row], three=False))
    end(odd=header('常规评阅人名单'))
body()

# 声明：版权归学校，模板里只留位置
HEADS.append((1, None, '', '声明', 'Declarations'))
add(*NODECLARE)
LAST = sect(kind='oddPage', odd=header('声明'), foot=F_NONE)

# ---------------------------------------------------------------- 目录（中文用域，英文手工对应）
def pg(mark): return str(PAGES.get(mark.replace('_Toc', '', 1), 1))
def link(mark, inner): return f'<w:hyperlink w:anchor="{mark}" w:history="1">{inner}</w:hyperlink>'
def entry(text, mark, style, pre='', post=''):
    if not mark: return p(text, style)
    return p(pre + link(mark, r(text + '\t') + fld(f'PAGEREF {mark} \\h', pg(mark))) + post, style)
def lab(num, t): return (num + ' ' if num else '') + t
toc_cn = [p('目  录', 'AbsT'), entry('摘  要', 'AbsCN', 'TOC1'), entry('ABSTRACT', 'AbsEN', 'TOC1')]
real = [x for x in HEADS if x[1]]
for i, (lv, mark, num, cn, en) in enumerate(real):
    pre = '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' if i == 0 else ''
    post = '<w:r><w:fldChar w:fldCharType="end"/></w:r>' if i == len(real) - 1 else ''
    toc_cn.append(entry(lab(num, cn), tocmark(mark), f'TOC{lv}', pre, post))
toc_cn.append(p('声明', 'TOC1'))
toc_en = [p('CONTENTS', 'AbsT'), entry('ABSTRACT (Chinese)', 'AbsCN', 'ET1'), entry('ABSTRACT (English)', 'AbsEN', 'ET1')]
toc_en += [entry(lab(num, en), mark, f'ET{lv}') for lv, mark, num, cn, en in HEADS]
keep = BODY[:]; BODY.clear()
add(*toc_cn); end(odd=header('目  录'), fmt='upperRoman')
add(*toc_en); end(odd=header('CONTENTS'), fmt='upperRoman')
add(*SYM); end(odd=header('主要符号表'), fmt='upperRoman')
BODY[:] = keep[:TOC_AT] + BODY + keep[TOC_AT:]
DOC = HEAD + f'<w:document {NS}><w:body>' + ''.join(BODY) + LAST + '</w:body></w:document>'

save(OUT, DOC, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', 'assets', 'school-logo.emf'))
if len(sys.argv) > 3: json.dump([[m, (n + ' ' if n else '') + c] for _, m, n, c, _ in HEADS if m], open(sys.argv[3], 'w', encoding='utf-8'), ensure_ascii=False)
