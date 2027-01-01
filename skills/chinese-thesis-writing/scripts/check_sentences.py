# -*- coding: utf-8 -*-
"""列出没有分句、又不到一行 80% 的论述句（A-P4-1a），再列出要逐处判断的分号和用词（A-P1-12、A-P4-2、A-P4-4、A-P4-6）。
用法：python check_sentences.py 论文.docx [--line 37]    --line 是正文一行的汉字数"""
import argparse, re, unicodedata, zipfile
import xml.etree.ElementTree as ET
W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'

def width(s): return sum(1 if unicodedata.east_asian_width(c) in 'WF' else .5 for c in s)

def paras(path):
    if not path.lower().endswith('.docx'):
        return [x.strip() for x in open(path, encoding='utf-8-sig')]
    root = ET.fromstring(zipfile.ZipFile(path).read('word/document.xml'))
    return [''.join(t.text or '' for t in p.iter(W + 't')).strip() for p in root.iter(W + 'p')]

LOOK = [('“……的是……”强调句', '(?<!目)的是(?!否)'),
        ('戏剧性的词', '反增|反减|反升|反降|却[^，。；]{0,3}[增减升降]|骤|陡|猛|惊人|竟然|飙升|暴跌'),
        ('文言说法', '之比|之差|加以|尚未|与此不同|仅由|因而|亦|即可'),
        ('统称和数个数的回指', '两者|二者|前者|后者|[两二三四五几]([种个类]|个主要|大)(因素|作用|过程|步骤|情况|变化|方面|方向|原因|现象)|该(数值|方法|规律|现象|过程|温度|频段|条件)')]


def main():
    ap = argparse.ArgumentParser(); ap.add_argument('file'); ap.add_argument('--line', type=float, default=37)
    a = ap.parse_args(); n = 0; head = ''; body = 0; semi = []; hits = {k: [] for k, _ in LOOK}
    for t in paras(a.file):
        if re.match(r'#*\s*(致\s*谢|参考文献|声\s*明)\s*$', t) and body > 10: break
        if len(t) > 100 and '。' in t: body += 1
        if t and len(t) < 40 and '。' not in t: head = t
        if not re.search('[\u4e00-\u9fff]{4}', t) or re.match(r'式中|关\s*键\s*词|[图表]\s*\d', t): continue
        for s in re.findall(r'[^。！？]+[。！？]?', t):
            if '；' in s and (s.count('；') < 2 or '，' not in s): semi.append((head[:20], s.strip()))
        for k, w in LOOK:
            hits[k] += [(head[:20], '…' * (m.start() > 10) + t[max(0, m.start() - 10):m.end() + 10] + '…') for m in re.finditer(w, t)]
        for i, s in enumerate(re.findall(r'[^。！？]*[。！？]', t)):
            s = s.strip()
            if re.search('[，；：]', s) or width(s) >= a.line * .8 or re.match(r'(\d+）|（\d+）)', s): continue
            n += 1; print('%d. [%s] %s%s' % (n, head[:20], '段首 ' if i == 0 else '', s))
    print('共 %d 句' % n)
    print('\n分号，不是三项以上、每项里又有逗号的，改成句号或逗号，共 %d 句' % len(semi))
    for h, s in semi: print('- [%s] %s' % (h, s))
    for k, _ in LOOK:
        print('\n%s，逐处判断，共 %d 处' % (k, len(hits[k])))
        for h, s in hits[k]: print('- [%s] %s' % (h, s))

if __name__ == '__main__': main()
