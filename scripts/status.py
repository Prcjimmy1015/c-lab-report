#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""一键盘点：模板/成品/槽位/总结/work/残留进程。

    python status.py --dir 实验N [--ref 基准.doc]
"""
import argparse, glob, os, re, sys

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


def doc_info(path):
    app = word()
    d = None
    try:
        d = app.Documents.Open(os.path.abspath(path), True, False)
        texts, imgs = [], []
        for i in range(1, d.Paragraphs.Count + 1):
            p = d.Paragraphs.Item(i)
            texts.append(clean(p.Range.Text))
            imgs.append(p.Range.InlineShapes.Count)
        labels = [i for i, t in enumerate(texts) if t in LABELS]
        head0 = next((i for i, t in enumerate(texts) if t.startswith(SUMMARY_ANCHOR)), len(texts))
        per_slot, empty = [], []
        for k, li in enumerate(labels):
            end = labels[k + 1] if k + 1 < len(labels) else head0
            n = sum(1 for j in range(li + 1, end) for _ in range(imgs[j]))
            per_slot.append(n)
            if n == 0:
                empty.append(k)
        head = next((i for i, t in enumerate(texts) if t.startswith(SUMMARY_ANCHOR)), None)
        grade = next((i for i, t in enumerate(texts) if t.startswith(GRADE_ANCHOR)), None)
        schars = sum(len(x) for x in texts[head + 1:grade]) if head and grade else 0
        return {'pages': d.ComputeStatistics(2), 'paras': d.Paragraphs.Count,
                'shapes': d.InlineShapes.Count, 'labels': len(labels),
                'per_slot': per_slot, 'empty': empty, 'summary_chars': schars}
    finally:
        if d is not None:
            d.Close(False)
        app.Quit()


def dir_size(path):
    total = 0
    for root, _, files in os.walk(path):
        for f in files:
            try:
                total += os.path.getsize(os.path.join(root, f))
            except OSError:
                pass
    return total


def procs():
    import subprocess
    out = {}
    for name in ('WINWORD.EXE', 'devcpp.exe'):
        try:
            r = subprocess.run(['tasklist', '/FI', 'IMAGENAME eq ' + name, '/NH'],
                               capture_output=True, text=True, encoding='gbk', errors='replace')
            out[name] = sum(1 for line in r.stdout.splitlines() if name.lower() in line.lower())
        except Exception:
            out[name] = -1
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dir', required=True)
    ap.add_argument('--ref')
    args = ap.parse_args()

    base = os.path.abspath(args.dir)
    docs = sorted(glob.glob(os.path.join(base, '*.doc')))
    print('目录 %s' % base)
    for f in docs:
        print('  %-60s %8.1f KB' % (os.path.basename(f), os.path.getsize(f) / 1024.0))
    cs = glob.glob(os.path.join(base, '*.c'))
    print('  源码 %d 个' % len(cs))

    report = None
    for f in docs:
        name = os.path.basename(f)
        if '学号-姓名' not in name and re.search(r'\d{9,}', name):
            report = f
    if report:
        info = doc_info(report)
        print('\n成品 %s' % os.path.basename(report))
        print('  页 %d  段 %d  图 %d  标签 %d  总结 %d 字' % (
            info['pages'], info['paras'], info['shapes'], info['labels'], info['summary_chars']))
        print('  每槽图片数：%s' % info['per_slot'])
        if info['empty']:
            print('  !! 空槽 ord：%s' % info['empty'])
        else:
            print('  空槽：无')
        if args.ref and os.path.exists(args.ref):
            ref = doc_info(args.ref)
            print('  基准：页 %d 段 %d 图 %d' % (ref['pages'], ref['paras'], ref['shapes']))
            print('  差值：页 %+d 段 %+d 图 %+d' % (
                info['pages'] - ref['pages'], info['paras'] - ref['paras'],
                info['shapes'] - ref['shapes']))

    work = os.path.join(base, 'work')
    if os.path.isdir(work):
        print('\nwork %.1f MB（验收后可删）' % (dir_size(work) / 1048576.0))
    else:
        print('\nwork 不存在')
    p = procs()
    print('残留进程：WINWORD %d  devcpp %d' % (p.get('WINWORD.EXE', -1), p.get('devcpp.exe', -1)))


if __name__ == '__main__':
    main()
