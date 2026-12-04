#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""扫描实验报告模板的槽位结构（只读，不改文件）。

用法:
    python probe_template.py <模板.doc> [-o slots.json]

输出: 页/段/图/表、正文起点、总结段、成绩段，以及每个标签的 ord/段号/其后空段。
"""
import argparse
import json
import os
import sys

sys.stdout.reconfigure(encoding='utf-8')

LABELS = ('流程图：', '源代码：', '运行结果：', '正确的代码：')
BODY_ANCHOR = '实验（训）项目名称'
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
    import win32com.client  # noqa: F401
    app = word()
    doc = None
    try:
        doc = app.Documents.Open(os.path.abspath(path), True, False)
        n = doc.Paragraphs.Count
        texts = []
        for i in range(1, n + 1):
            p = doc.Paragraphs.Item(i)
            texts.append((clean(p.Range.Text), p.Range.InlineShapes.Count, p.Style.NameLocal))

        body = next((i + 1 for i, v in enumerate(texts) if v[0].startswith(BODY_ANCHOR)), 1)
        summ = next((i + 1 for i, v in enumerate(texts) if v[0].startswith(SUMMARY_ANCHOR)), None)
        grade = next((i + 1 for i, v in enumerate(texts) if v[0].startswith(GRADE_ANCHOR)), None)

        idxs = [i + 1 for i, v in enumerate(texts) if v[0] in LABELS]
        labels = []
        for k, i in enumerate(idxs):
            blanks, j = [], i + 1
            while j <= n and texts[j - 1][0] == '' and texts[j - 1][1] == 0:
                blanks.append(j)
                j += 1
            prev = ''
            for j in range(i - 1, 0, -1):
                if texts[j - 1][0]:
                    prev = texts[j - 1][0]
                    break
            labels.append({
                'ord': k,
                'i': i,
                'text': texts[i - 1][0],
                'style': texts[i - 1][2],
                'blanks': blanks,
                'has_ph': bool(blanks),
                'next': idxs[k + 1] if k + 1 < len(idxs) else (summ or n),
                'prev_text': prev[:40],
            })

        summary_blanks = 0
        if summ and grade:
            summary_blanks = sum(1 for j in range(summ + 1, grade) if texts[j - 1][0] == '')

        warnings = []
        for lb in labels:
            if not lb['has_ph']:
                warnings.append('标签 ord=%d (%s) 后没有空段，填充时会新建段落' % (lb['ord'], lb['text']))

        return {
            'doc': os.path.abspath(path),
            'pages': doc.ComputeStatistics(2),
            'paras': n,
            'shapes': doc.InlineShapes.Count,
            'tables': doc.Tables.Count,
            'body_start': body,
            'summary_head': summ,
            'grade_head': grade,
            'summary_blanks': summary_blanks,
            'labels': labels,
            'warnings': warnings,
        }
    finally:
        if doc is not None:
            doc.Close(False)
        app.Quit()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('template')
    ap.add_argument('-o', '--out', help='把结果写成 JSON')
    args = ap.parse_args()

    r = scan(args.template)
    print('文件 %s' % r['doc'])
    print('页 %d  段 %d  图 %d  表 %d' % (r['pages'], r['paras'], r['shapes'], r['tables']))
    print('正文起 %d  总结 %s  成绩 %s  总结空段 %d' % (
        r['body_start'], r['summary_head'], r['grade_head'], r['summary_blanks']))
    print('标签 %d 个:' % len(r['labels']))
    print('  %-4s %-5s %-8s %-5s %s' % ('ord', '段', '标签', '空段', '上文'))
    for lb in r['labels']:
        print('  %-4d %-5d %-8s %-5d %s' % (
            lb['ord'], lb['i'], lb['text'], len(lb['blanks']), lb['prev_text']))
    for w in r['warnings']:
        print('  注意: ' + w)

    if args.out:
        os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
        with open(args.out, 'w', encoding='utf-8') as f:
            json.dump(r, f, ensure_ascii=False, indent=2)
        print('已写入 ' + os.path.abspath(args.out))


if __name__ == '__main__':
    main()
