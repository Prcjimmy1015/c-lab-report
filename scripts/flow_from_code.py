#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""由 C 源码生成流程图（启发式）。

    python flow_from_code.py --src 4.c --out work/flow/4.png [--title "约瑟夫环"]

支持的结构：顺序语句、if / else、while、for、return、scanf/printf 等 I/O。
不支持的写法（switch、goto、函数指针、超过 2 层的嵌套分支）会在输出里列出，
并按“顺序块”降级处理——图仍可用，只是细节被概括进框里。

已知边界：
  * 只解析函数体第一层 + if/else/while/for 的一层子块；
  * 条件与语句文本取自源码，超长会截断（默认 26 个字符）；
  * 不做数据流分析，不推断变量取值。
"""
import argparse, os, re, sys

sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from flowlib import Flow  # noqa: E402

CLEAN_RE = re.compile(r'//[^\n]*|/\*.*?\*/', re.S)
IF_RE = re.compile(r'^if\s*\((.*)\)\s*\{?\s*$')
ELSE_RE = re.compile(r'^else\s*\{?\s*$')
WHILE_RE = re.compile(r'^while\s*\((.*)\)\s*\{?\s*$')
FOR_RE = re.compile(r'^for\s*\((.*)\)\s*\{?\s*$')


def read_src(path):
    raw = open(path, 'rb').read()
    for enc in ('gbk', 'utf-8'):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode('gbk', 'replace')


def strip_noise(text):
    text = CLEAN_RE.sub(' ', text)
    return text.replace('\r', '')


def find_main(text, name='main'):
    m = re.search(r'\b' + re.escape(name) + r'\s*\([^)]*\)\s*\{', text)
    if not m:
        return None
    i = m.end()
    depth = 1
    while i < len(text) and depth:
        if text[i] == '{':
            depth += 1
        elif text[i] == '}':
            depth -= 1
        i += 1
    return text[m.end():i - 1]


def split_top(body):
    """把函数体按第一层语句切开，返回 (kind, payload) 列表。"""
    out = []
    i, n = 0, len(body)
    while i < n:
        while i < n and body[i] in ' \t\n;':
            i += 1
        if i >= n:
            break
        start = i
        # 读取到分号或左花括号（括号内的分号不算，for 头里有分号）
        pd = 0
        while i < n:
            ch = body[i]
            if ch == '(':
                pd += 1
            elif ch == ')':
                pd -= 1
            elif ch in ';{' and pd == 0:
                break
            i += 1
        head = body[start:i].strip()
        if i < n and body[i] == '{':
            # 找配对右花括号
            j, depth = i + 1, 1
            while j < n and depth:
                if body[j] == '{':
                    depth += 1
                elif body[j] == '}':
                    depth -= 1
                j += 1
            block = body[i + 1:j - 1]
            i = j
            out.append(('block', head, block))
        else:
            i += 1
            out.append(('stmt', head, None))
    return out


def short(t, n=26):
    t = re.sub(r'\s+', ' ', t).strip()
    return t if len(t) <= n else t[:n - 1] + '…'


def parse(items, depth=0, unsupported=None):
    """把 split_top 结果转成渲染项。"""
    res = []
    i = 0
    while i < len(items):
        kind, head, block = items[i]
        if kind == 'stmt':
            st = head.strip()
            if re.match(r'^(int|double|float|char|long|short|unsigned|struct)\b', st) and '=' not in st and '(' not in st:
                i += 1
                continue
            if st.startswith('return'):
                res.append(('proc', short(st, 24)))
            elif re.search(r'\b(scanf|printf|puts|gets|fgets)\b', st):
                res.append(('io', short(st, 30)))
            elif st:
                res.append(('proc', short(st, 26)))
            i += 1
            continue
        if IF_RE.match(head):
            cond = IF_RE.match(head).group(1)
            then_items = parse(split_top(block), depth + 1, unsupported) if depth < 5 else [('proc', '…', None)]
            else_items = []
            if i + 1 < len(items) and items[i + 1][0] == 'block' and ELSE_RE.match(items[i + 1][1]):
                else_items = parse(split_top(items[i + 1][2]), depth + 1, unsupported) if depth < 5 else [('proc', '…', None)]
                i += 1
            res.append(('if', short(cond, 24), then_items, else_items))
            i += 1
            continue
        if WHILE_RE.match(head) or FOR_RE.match(head):
            cond = (WHILE_RE.match(head) or FOR_RE.match(head)).group(1)
            body = parse(split_top(block), depth + 1, unsupported) if depth < 5 else [('proc', '…', None)]
            res.append(('loop', short(cond, 24), body))
            i += 1
            continue
        if ELSE_RE.match(head):
            i += 1
            continue
        if unsupported is not None:
            unsupported.append(short(head, 30))
        res.append(('proc', short(head, 26)))
        i += 1
    return res


def draw(nodes, out_path, title=None):
    W = 760
    def h_of(ns):
        h = 0
        for nd in ns:
            if nd[0] == 'if':
                h += 90 + max(h_of(nd[2]), h_of(nd[3]))
            elif nd[0] == 'loop':
                h += 90 + h_of(nd[2])
            else:
                h += 62
        return h
    H = max(380, h_of(nodes) + 160)
    f = Flow(W, H)
    cx = W / 2.0
    y = 26
    if title:
        f.ax.text(cx, 12, title, ha='center', va='center', fontsize=10.5, color='#111111')
    f.term(cx, y + 14, '开始')
    y += 42

    def emit(ns, x, ytop, depth=0):
        yy = ytop
        for nd in ns:
            f.arr([(x, yy), (x, yy + 16)])
            yy += 16
            if nd[0] in ('proc', 'io'):
                (f.io if nd[0] == 'io' else f.proc)(x, yy + 15, nd[1], 330)
                yy += 30
            elif nd[0] == 'if':
                f.dec(x, yy + 26, nd[1], 230, 52)
                mid = yy + 26
                f.arr([(x, yy + 52), (x, yy + 66)], '是', (x + 12, yy + 56))
                ty = emit(nd[2], x, yy + 66, depth + 1) if nd[2] else yy + 66
                rx = x + 180
                f.arr([(x + 115, mid), (rx, mid), (rx, ty)], '否', (rx - 16, mid - 14))
                if nd[3]:
                    ey = emit(nd[3], rx + 95, yy + 66, depth + 1)
                    f.arr([(rx + 50, yy + 66), (rx, yy + 66)])
                    ty = max(ty, ey)
                yy = ty
            else:
                f.dec(x, yy + 26, nd[1], 230, 52)
                mid = yy + 26
                f.arr([(x, yy + 52), (x, yy + 66)], '是', (x + 12, yy + 56))
                by = emit(nd[2], x, yy + 66, depth + 1) if nd[2] else yy + 66
                lx = x - 160
                f.arr([(x - 45, by), (lx, by), (lx, mid), (x - 115, mid)])
                rx = x + 180
                f.arr([(x + 115, mid), (rx, mid), (rx, by)], '否', (rx - 16, mid - 14))
                yy = by
            yy += 14
        return yy

    end = emit(nodes, cx, y, 0)
    f.arr([(cx, end), (cx, end + 20)])
    f.term(cx, end + 36, '结束')
    f.save(out_path)
    return out_path


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--src', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--title', default='')
    ap.add_argument('--func', default='main', help='要画的函数名（默认 main；可指定核心函数如 lastRemaining）')
    args = ap.parse_args()

    text = strip_noise(read_src(args.src))
    body = find_main(text, args.func)
    if body is None:
        sys.exit('没找到函数 %s：%s' % (args.func, args.src))
    unsupported = []
    nodes = parse(split_top(body), 0, unsupported)
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    draw(nodes, args.out, args.title or os.path.basename(args.src))
    print('已生成 %s（%d 个节点）' % (args.out, len(nodes)))
    if unsupported:
        print('  降级处理（按顺序块概括）：%s' % '；'.join(unsupported[:5]))


if __name__ == '__main__':
    main()
