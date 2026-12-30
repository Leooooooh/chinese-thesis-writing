# -*- coding: utf-8 -*-
"""动笔以前的关：查“过程/开工记录.md”里有没有谈定的方案和用户点头的原话。

用法：  python gate.py 工作文件夹        齐了报“可以动笔”，退出码 0；不齐列出缺的，退出码 3

画图、排版和改 Word 的脚本运行时先查它，从要写的文件那里起，往上找几层文件夹，再从当前文件夹往上找。
没有通过的，回去和用户谈定，记录写法见 references/opening.md“三、开工”。只用 Python 自带的库。
"""
import os, re, sys

NAME, UP = '开工记录.md', 6
KINDS = '从头写', '接着写', '改稿子', '只改几段', '只改格式'


def find(*paths):
    """从每个位置往上找开工记录。"""
    for p in list(paths) + [os.getcwd()]:
        d = os.path.abspath(str(p))
        if not os.path.isdir(d): d = os.path.dirname(d)
        for _ in range(UP):
            for f in (os.path.join(d, '过程', NAME), os.path.join(d, NAME)):
                if os.path.isfile(f): return f
            if os.path.dirname(d) == d: break
            d = os.path.dirname(d)
    return None


def read(f):
    with open(f, encoding='utf-8-sig') as h: return h.read()


def column(t, name):
    m = re.search(r'^##[ \t]*%s[ \t]*\n(.*?)(?=^##[ \t]|\Z)' % name, t, re.S | re.M)
    return re.sub(r'[\s>*\-“”"]', '', m[1]) if m else ''


def table(f):
    """素材去向表里有空格的行。"""
    rows = [[c.strip() for c in re.split(r'(?<!\\)\|', l.strip().strip('|'))] for l in read(f).splitlines() if l.strip().startswith('|')]
    rows = [r for r in rows if not all(re.fullmatch(r':?-+:?', c) for c in r)]
    if len(rows) < 2: return ['一行素材都没有']
    n = len(rows[0])
    return ['“%s”这一行有空格' % (r[0] or '没有名字') for r in rows[1:] if len(r) < n or not all(r)]


def problems(*paths):
    f = find(*paths)
    if not f: return ['找不到“过程/%s”' % NAME]
    t = read(f); out = []
    kind = re.search(r'^情形[:：][ \t]*(.*?)[ \t]*$', t, re.M); kind = kind[1] if kind else ''
    if kind not in KINDS: out.append('“情形”要写成其中一个：' + '、'.join(KINDS))
    for c in ('谈定的方案', '用户点头的原话'):
        if not column(t, c): out.append('“%s”是空的' % c)
    if kind in KINDS[:2]:
        s = os.path.join(os.path.dirname(f), '素材去向.md')
        out += ['素材去向.md：' + x for x in table(s)] if os.path.isfile(s) else ['从头写和接着写的，要有“素材去向.md”，和开工记录放在一起']
    return out


def need(*paths):
    """别的脚本开头调用；没有通过就停。"""
    bad = problems(*paths)
    if not bad: return
    try: sys.stderr.reconfigure(encoding='utf-8')
    except Exception: pass
    print('没有运行：还没有和用户谈定。先停下来谈，用户点头以后再来。\n' + '\n'.join('- ' + b for b in bad), file=sys.stderr)
    sys.exit(3)


if __name__ == '__main__':
    try: sys.stdout.reconfigure(encoding='utf-8')
    except Exception: pass
    if len(sys.argv) != 2: print(__doc__); sys.exit(2)
    if not os.path.isdir(sys.argv[1]): print('没有这个文件夹：' + sys.argv[1]); sys.exit(2)
    need(sys.argv[1]); print('可以动笔')
