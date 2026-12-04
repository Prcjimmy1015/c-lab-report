#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""在某个段落之后插入一段正文（用于补写模板里没有槽位的提问小节）。

    python add_para.py --doc 报告.doc --after-prefix "（3）分析以上二者的异同" --text-file note.txt
    python add_para.py --doc 报告.doc --after-prefix "（3）分析以上二者的异同" --occurrence 2 --text "……"

规则：按段落文本前缀匹配，--occurrence 指定第几次出现（默认 1）；插入的段落套用宋体小四、
首行缩进 24pt、两端对齐、单倍行距，与正文一致；不动任何槽位与图片。
"""
import argparse, os, sys

sys.stdout.reconfigure(encoding='utf-8')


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
    ap.add_argument('--after-prefix', required=True)
    ap.add_argument('--occurrence', type=int, default=1)
    ap.add_argument('--text')
    ap.add_argument('--text-file')
    ap.add_argument('--size', type=float, default=12)
    args = ap.parse_args()

    if args.text_file:
        text = open(args.text_file, encoding='utf-8').read().strip()
    elif args.text:
        text = args.text.strip()
    else:
        sys.exit('需要 --text 或 --text-file')
    if not text:
        sys.exit('文本为空')

    path = os.path.abspath(args.doc)
    app = word()
    d = app.Documents.Open(path, False, False)
    try:
        hit = None
        seen = 0
        for i in range(1, d.Paragraphs.Count + 1):
            if clean(d.Paragraphs.Item(i).Range.Text).startswith(args.after_prefix):
                seen += 1
                if seen == args.occurrence:
                    hit = i
                    break
        if hit is None:
            sys.exit('没找到第 %d 个以「%s」开头的段落' % (args.occurrence, args.after_prefix))
        p = d.Paragraphs.Item(hit)
        p.Range.InsertParagraphAfter()
        np = p.Next()
        np.Range.InsertBefore(text)
        np.Range.Font.Name = '宋体'
        np.Range.Font.NameFarEast = '宋体'
        np.Range.Font.Size = args.size
        np.FirstLineIndent = 24
        np.Alignment = 3
        np.LineSpacingRule = 0
        d.Save()
        print('已在第 %d 段「%s」后插入 %d 字；文档现在 %d 段' % (
            hit, args.after_prefix, len(text), d.Paragraphs.Count))
    finally:
        d.Close(False)
        app.Quit()


if __name__ == '__main__':
    main()
