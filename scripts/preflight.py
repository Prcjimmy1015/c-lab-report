#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""开工前核对：模板槽位、代码文件、疑似新增槽位，判断本次任务有无新增/缺失。

    python preflight.py --template 学号-姓名-实验五.doc --dir 实验5 [--plan work/plan.json]

结论三种：
  可处理  —— 与已知形态一致，按流程直接开工
  有缺失  —— 有任务组没有对应 .c，需要补
  有新增  —— 出现疑似新增的「短标题：」槽位，需要先与用户确认
退出码：0 / 2 / 3。
"""
import argparse
import glob
import os
import re
import sys

sys.stdout.reconfigure(encoding='utf-8')
LABELS = ('流程图：', '源代码：', '运行结果：', '正确的代码：')
SUMMARY_ANCHOR = '实验（训）总结'
IGNORE = ('分数（等级）：', '评阅教师：', '实验（训）总结', '实验（训）成绩评定')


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
        texts = [clean(doc.Paragraphs.Item(i).Range.Text) for i in range(1, doc.Paragraphs.Count + 1)]
        labels = [t for t in texts if t in LABELS]
        head = next((i for i, t in enumerate(texts) if t.startswith(SUMMARY_ANCHOR)), len(texts))
        others = []
        for t in texts[:head]:
            if t in LABELS or t in IGNORE:
                continue
            if (t.endswith('：') or t.endswith(':')) and 4 <= len(t) <= 18:
                others.append(t)
        sections = []
        for t2 in texts[:head]:
            if t2 in LABELS or t2 in IGNORE or not t2:
                continue
            if re.match(r'^\d+[、.．]', t2) or re.match(r'^[（(]\d+[）)]', t2):
                sections.append(t2)
        return {'labels': labels, 'others': sorted(set(others)), 'sections': sections}
    finally:
        if doc is not None:
            doc.Close(False)
        app.Quit()


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--template', required=True)
    ap.add_argument('--dir', required=True)
    ap.add_argument('--plan')
    args = ap.parse_args()

    tpl = scan(args.template)
    labs = tpl['labels']
    print('模板 %s' % os.path.abspath(args.template))
    print('  标签 %d 个：%s' % (len(labs), ' '.join(labs)))
    groups = len(labs) // 3
    print('  按三槽一组推算：%d 组任务' % groups)
    secs = tpl.get('sections', [])
    tasks = [s for s in secs if re.match(r'^\d+[、.．]', s)]
    subs = [s for s in secs if re.match(r'^[（(]\d+[）)]', s)]
    extra_sections = [s for s in secs if ('分析' in s or '比较' in s or '说明' in s) and s not in tpl['others']]
    print('  任务标题 %d 条、子步骤 %d 条' % (len(tasks), len(subs)))
    noslot = [s for s in subs if not any(k in s for k in ('流程图', '源代码', '运行结果'))]
    if len(secs) > len(labs):
        print('  新增栏目（有标题但可能没有槽位，需要人工写内容）：')
    for s in secs:
        if s not in tpl['others'] and ('分析' in s or '比较' in s or '说明' in s):
            print('    - %s' % s[:60])
    if extra_sections:
        print('  以上小节没有对应槽位，需要确认是否补写分析文字。')
    if tpl['others']:
        print('  疑似新增槽位（需确认）：%s' % '、'.join(tpl['others']))

    cs = sorted(glob.glob(os.path.join(os.path.abspath(args.dir), '*.c')))
    names = [os.path.splitext(os.path.basename(c))[0] for c in cs]
    print('  代码文件 %d 个：%s' % (len(cs), ' '.join(names) if names else '（无）'))
    if len(cs) < groups:
        print('  缺失：%d 组任务，只有 %d 个 .c' % (groups, len(cs)))

    if '流程图：' not in labs:
        print('  该模板没有「流程图：」槽位 —— 不画流程图')
    elif labs.count('流程图：') != groups:
        print('  注意：流程图槽 %d 个，任务 %d 组，数量不一致' % (labs.count('流程图：'), groups))

    if args.plan and os.path.exists(args.plan):
        import json
        plan = json.load(open(args.plan, encoding='utf-8'))
        covered = {s['ord'] for s in plan.get('slots', []) if s.get('images')}
        empty = [i for i in range(len(labs)) if i not in covered]
        if empty:
            print('  计划里空着的槽：%s' % ', '.join('ord=%d %s' % (i, labs[i]) for i in empty))

    verdict = 3 if (tpl['others'] or extra_sections) else (2 if len(cs) < groups else 0)
    print('\n结论：%s' % ('有新增，需要先确认' if verdict == 3 else
                        '有缺失，需要补代码或图片' if verdict == 2 else '可处理，按流程开工'))
    if verdict:
        print('请把上面列出的新增/缺失项与用户确认处理方案后再继续。')
    sys.exit(verdict)


if __name__ == '__main__':
    main()
