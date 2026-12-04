#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""验收：统计文档结构、逐槽对账、落单标签（不依赖 PDF）。

    python verify_report.py --doc report.doc [--ref 成品.doc] [--json out.json] [--strict]

落单判定：标签所在页 < 该槽第一张图所在页（图被挤到下一页）。
--ref 给成品时额外做页/段/图/标签/逐槽图片数对照。
"""
import argparse
import json
import os
import sys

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


def doc_stats(path):
    app = word()
    doc = None
    try:
        doc = app.Documents.Open(os.path.abspath(path), True, False)
        n = doc.Paragraphs.Count
        labs, texts, pages = [], [], []
        for i in range(1, n + 1):
            p = doc.Paragraphs.Item(i)
            t = clean(p.Range.Text)
            texts.append(t)
            pages.append(p.Range.Information(3))
            if t in LABELS:
                labs.append(i)
        head = next((i + 1 for i, t in enumerate(texts) if t.startswith(SUMMARY_ANCHOR)), None)
        grade = next((i + 1 for i, t in enumerate(texts) if t.startswith(GRADE_ANCHOR)), None)

        counts, img_pages, label_pages = [], [], []
        for k, i in enumerate(labs):
            end = labs[k + 1] if k + 1 < len(labs) else (head or n + 1)
            cnt = 0
            first = None
            for j in range(i + 1, end):
                c = doc.Paragraphs.Item(j).Range.InlineShapes.Count
                if c:
                    cnt += c
                    if first is None:
                        first = pages[j - 1]
            counts.append(cnt)
            img_pages.append(first)
            label_pages.append(pages[i - 1])
        summ = 0
        if head and grade:
            summ = sum(1 for j in range(head + 1, grade) if clean(doc.Paragraphs.Item(j).Range.Text))
        return {
            'file': os.path.abspath(path),
            'pages': doc.ComputeStatistics(2),
            'paras': n,
            'shapes': doc.InlineShapes.Count,
            'labels': [texts[i - 1] for i in labs],
            'images_per_slot': counts,
            'inserted': sum(counts),
            'summary_paras': summ,
            'label_pages': label_pages,
            'image_pages': img_pages,
        }
    finally:
        if doc is not None:
            doc.Close(False)
        app.Quit()


def compare(rep, ref):
    return [
        ('页数', rep['pages'], ref['pages'], 'OK' if rep['pages'] == ref['pages'] else 'DIFF'),
        ('段数', rep['paras'], ref['paras'], 'OK' if rep['paras'] == ref['paras'] else 'DIFF'),
        ('图片', rep['shapes'], ref['shapes'], 'OK' if rep['shapes'] == ref['shapes'] else 'DIFF'),
        ('标签', len(rep['labels']), len(ref['labels']),
         'OK' if rep['labels'] == ref['labels'] else 'DIFF'),
    ]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--doc', required=True)
    ap.add_argument('--ref')
    ap.add_argument('--json')
    ap.add_argument('--strict', action='store_true', help='有问题时退出码 1')
    args = ap.parse_args()

    rep = doc_stats(args.doc)
    print('文档 %s' % rep['file'])
    print('  页 %d  段 %d  图片 %d（含印章 1）  插入 %d' % (
        rep['pages'], rep['paras'], rep['shapes'], rep['inserted']))
    print('  标签 %d 个：%s' % (len(rep['labels']), ' '.join(rep['labels'])))
    print('  每槽图片数：%s' % rep['images_per_slot'])
    print('  总结正文段：%d' % rep['summary_paras'])

    problems = []
    orphans = []
    for k, (lp, ip) in enumerate(zip(rep['label_pages'], rep['image_pages'])):
        if ip is not None and ip > lp:
            orphans.append((lp, rep['labels'][k]))
    if orphans:
        print('  落单 %d 处：' % len(orphans))
        for pg, lb in orphans:
            print('    p%-3d %s' % (pg, lb))
            problems.append('p%d 落单 %s' % (pg, lb))
    else:
        print('  落单：无')

    out = {'doc': rep, 'orphans': orphans}
    if args.ref:
        ref = doc_stats(args.ref)
        print('对照 %s' % ref['file'])
        for name, a, b, flag in compare(rep, ref):
            print('  %-4s %-6s %-6s %s' % (name, a, b, flag))
            if flag != 'OK' and name != '段数':
                problems.append('%s 与基准不一致：%s/%s' % (name, a, b))
        if abs(rep['paras'] - ref['paras']) > len(rep['labels']):
            problems.append('段数与基准差 %d，超过标签数' % abs(rep['paras'] - ref['paras']))
        if len(rep['images_per_slot']) == len(ref['images_per_slot']):
            diff = [(i, rep['labels'][i], a, b)
                    for i, (a, b) in enumerate(zip(rep['images_per_slot'], ref['images_per_slot'])) if a != b]
            if diff:
                print('  逐槽图片数不一致 %d 处：' % len(diff))
                for i, lb, a, b in diff:
                    print('    ord=%-3d %-6s 本稿 %d / 基准 %d' % (i, lb, a, b))
                    problems.append('ord=%d %s 图片数 %d/%d' % (i, lb, a, b))
            else:
                print('  逐槽图片数：完全一致')
        out['ref'] = ref

    if args.json:
        with open(args.json, 'w', encoding='utf-8') as f:
            json.dump(out, f, ensure_ascii=False, indent=2)
        print('已写入 ' + os.path.abspath(args.json))

    if problems:
        print('待处理 %d 项：' % len(problems))
        for x in problems:
            print('  - ' + x)
        if args.strict:
            sys.exit(1)
    else:
        print('验收通过')


if __name__ == '__main__':
    main()
