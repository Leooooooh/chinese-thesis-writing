# -*- coding: utf-8 -*-
"""列出没有分句、又不到一行 80% 的论述句（A-P4-1a）。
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

def main():
    ap = argparse.ArgumentParser(); ap.add_argument('file'); ap.add_argument('--line', type=float, default=37)
    a = ap.parse_args(); n = 0; head = ''; body = 0
    for t in paras(a.file):
        if re.match(r'#*\s*(致\s*谢|参考文献|声\s*明)\s*$', t) and body > 10: break
        if len(t) > 100 and '。' in t: body += 1
        if t and len(t) < 40 and '。' not in t: head = t
        if not re.search('[\u4e00-\u9fff]{4}', t) or re.match(r'式中|关键词|[图表]\s*\d', t): continue
        for i, s in enumerate(re.findall(r'[^。！？]*[。！？]', t)):
            s = s.strip()
            if re.search('[，；：]', s) or width(s) >= a.line * .8 or re.match(r'(\d+）|（\d+）)', s): continue
            n += 1; print('%d. [%s] %s%s' % (n, head[:20], '段首 ' if i == 0 else '', s))
    print('共 %d 句' % n)

if __name__ == '__main__': main()
