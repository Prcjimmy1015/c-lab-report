#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""就地改总结（不重排整篇）。

    python edit_summary.py --doc 报告.doc --text-file summary.txt
    python edit_summary.py --doc 报告.doc --text "第一段\n\n第二段"

空行分段；每段套用宋体 12、首行缩进 24pt、两端对齐、单倍行距。
"""
import argparse, os, re, sys

sys.stdout.reconfigure(encoding='utf-8')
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


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--doc', required=True)
    ap.add_argument('--text')
    ap.add_argument('--text-file')
    args = ap.parse_args()

    if args.text_file:
        with open(args.text_file, encoding='utf-8') as f:
            raw = f.read()
    elif args.text:
        raw = args.text
    else:
        sys.exit('需要 --text 或 --text-file')
    paras = [p.strip() for p in re.split(r'\n\s*\n', raw) if p.strip()]
    if not paras:
        sys.exit('总结文本为空')

    doc_path = os.path.abspath(args.doc)
    app = word()
    d = app.Documents.Open(doc_path, False, False)
    try:
        texts = [clean(d.Paragraphs.Item(i).Range.Text) for i in range(1, d.Paragraphs.Count + 1)]
        head = next((i for i, t in enumerate(texts) if t.startswith(SUMMARY_ANCHOR)), None)
        grade = next((i for i, t in enumerate(texts) if t.startswith(GRADE_ANCHOR)), None)
        if head is None or grade is None:
            sys.exit('找不到「实验（训）总结」或「实验（训）成绩评定」')
        # 清空 head+1 .. grade-1 的正文（保留最后 1 个空段作单元格标记）
        for i in range(grade - 1, head + 1, -1):
            try:
                d.Paragraphs.Item(i).Range.Delete()
            except Exception:
                pass
        # 在 head 后逐段写入
        for k, text in enumerate(paras):
            p = d.Paragraphs.Item(head + 1 + k)
            p.Range.InsertBefore(text)
            r = p.Range
            r.Font.Name = r.Font.NameAscii = r.Font.NameFarEast = '宋体'
            r.Font.Size = 12
            p.FirstLineIndent = 24
            p.Alignment = 3
            p.LineSpacingRule = 0
            if k != len(paras) - 1:
                p.Range.InsertParagraphAfter()
        print('总结已更新：%d 段 / %d 字' % (len(paras), sum(len(x) for x in paras)))
        d.Save()
    finally:
        d.Close(False)
        app.Quit()


if __name__ == '__main__':
    main()
