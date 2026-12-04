#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""内容自洽检查：标签—图对应、跳过槽位、总结完整性。

    python consistency_check.py --doc report.doc [--template T.doc] [--skip 3,4,5] [--min-chars 150]

检查项：
  1 每个标签后 1~3 段内必须有图（跳过清单里的 ord 除外）
  2 跳过清单里的槽位应当没有图（声明跳过却插了图 = 说明没落实）
  3 总结正文段数 >=1 且总字数 >= min-chars
  4 给了 --template 时，标签序列必须逐项一致
"""
import argparse, os, re, sys

sys.stdout.reconfigure(encoding='utf-8')
LABELS = ('流程图：', '源代码：', '运行结果：', '正确的代码：')
SUMMARY_ANCHOR = '实验（训）总结'
GRADE_ANCHOR = '实验（训）成绩评定'


def clean(t):
    return ''.join(c for c in t if ord(c) >= 32).strip()


def word():
    import win32com.client as win32
    try:
        app = win32.gencache.EnsureDispatch('Word.Application')
    except Exception:
        app = win32.Dispatch('Word.Application')
    app.Visible = False
    app.DisplayAlerts = 0
    return app


def scan(path):
    app = word()
    doc = None
    try:
        doc = app.Documents.Open(os.path.abspath(path), True, False)
        n = doc.Paragraphs.Count
        texts, imgs = [], []
        for i in range(1, n + 1):
            p = doc.Paragraphs.Item(i)
            texts.append(clean(p.Range.Text))
            imgs.append(p.Range.InlineShapes.Count)
        labels = [(i + 1, t) for i, t in enumerate(texts) if t in LABELS]
        head = next((i + 1 for i, t in enumerate(texts) if t.startswith(SUMMARY_ANCHOR)), None)
        grade = next((i + 1 for i, t in enumerate(texts) if t.startswith(GRADE_ANCHOR)), None)
        return {'texts': texts, 'imgs': imgs, 'labels': labels, 'summary': head, 'grade': grade}
    finally:
        if doc is not None:
            doc.Close(False)
        app.Quit()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--doc', required=True)
    ap.add_argument('--template')
    ap.add_argument('--skip', default='', help='声明跳过的 ord，逗号分隔')
    ap.add_argument('--min-chars', type=int, default=150)
    ap.add_argument('--strict', action='store_true')
    args = ap.parse_args()

    skip = set(int(x) for x in args.skip.split(',') if x.strip())
    r = scan(args.doc)
    issues = []
    print('文档 %s' % os.path.abspath(args.doc))
    print('  标签 %d 个' % len(r['labels']))

    for ord_, (i, t) in enumerate(r['labels']):
        has = any(r['imgs'][j - 1] for j in range(i + 1, min(i + 4, len(r['imgs']) + 1)))
        if ord_ in skip:
            if has:
                issues.append('ord=%d %s 声明跳过却插了图' % (ord_, t))
            continue
        if not has:
            issues.append('ord=%d %s 后 1~3 段内没有图' % (ord_, t))

    if args.template:
        t = scan(args.template)
        a = [x[1] for x in r['labels']]
        b = [x[1] for x in t['labels']]
        if a != b:
            issues.append('标签序列与模板不一致（本稿 %d / 模板 %d）' % (len(a), len(b)))
        else:
            print('  标签序列与模板一致')

    head, grade = r['summary'], r['grade']
    if head and grade:
        paras = [x for x in r['texts'][head:grade - 1] if x]
        chars = sum(len(x) for x in paras)
        print('  总结正文 %d 段 / %d 字' % (len(paras), chars))
        if not paras:
            issues.append('总结为空')
        elif chars < args.min_chars:
            issues.append('总结偏短：%d 字 < %d' % (chars, args.min_chars))

    if issues:
        print('自洽问题 %d 项：' % len(issues))
        for x in issues:
            print('  - ' + x)
        if args.strict:
            sys.exit(1)
    else:
        print('自洽检查通过')


if __name__ == '__main__':
    main()
