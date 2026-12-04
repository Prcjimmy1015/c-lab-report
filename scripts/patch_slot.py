#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""就地补一个槽位的图（不重排整篇）。

    python patch_slot.py --doc 报告.doc --ord 14 --images a.png,b.png [--layout row]
    python patch_slot.py --doc 报告.doc --ord 14 --clear          # 只清空该槽

按 ord（标签在全文中出现的序号，0 起）定位；删掉该槽原有图后按比例重新插入。
"""
import argparse, os, re, sys

sys.stdout.reconfigure(encoding='utf-8')
LABELS = ('流程图：', '源代码：', '运行结果：', '正确的代码：')
SUMMARY_ANCHOR = '实验（训）总结'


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


def caps(label):
    if label == '流程图：':
        return 340.0, 400.0
    if label == '源代码：':
        return 380.0, 520.0
    return 415.0, 260.0


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--doc', required=True)
    ap.add_argument('--ord', type=int, required=True)
    ap.add_argument('--images', default='')
    ap.add_argument('--layout', default='stack', choices=['stack', 'row'])
    ap.add_argument('--clear', action='store_true')
    args = ap.parse_args()

    from PIL import Image
    doc_path = os.path.abspath(args.doc)
    files = [os.path.abspath(x.strip()) for x in args.images.split(',') if x.strip()]
    if not args.clear and not files:
        sys.exit('要么给 --images，要么给 --clear')
    for f in files:
        if not os.path.exists(f):
            sys.exit('图片不存在: ' + f)

    app = word()
    d = app.Documents.Open(doc_path, False, False)
    try:
        texts = [clean(d.Paragraphs.Item(i).Range.Text) for i in range(1, d.Paragraphs.Count + 1)]
        labels = [i for i, t in enumerate(texts) if t in LABELS]
        if args.ord >= len(labels):
            sys.exit('ord %d 超出范围（共 %d 个标签）' % (args.ord, len(labels)))
        li = labels[args.ord]
        label = texts[li]
        nxt = labels[args.ord + 1] if args.ord + 1 < len(labels) else next(
            (i for i, t in enumerate(texts) if t.startswith(SUMMARY_ANCHOR)), len(texts))
        # 清掉该槽已有图
        removed = 0
        for i in range(li + 2, nxt + 1):   # 1-based
            p = d.Paragraphs.Item(i)
            while p.Range.InlineShapes.Count:
                p.Range.InlineShapes.Item(1).Delete()
                removed += 1
        print('槽位 ord=%d %s（段 %d~%d），清除旧图 %d 张' % (args.ord, label, li + 1, nxt, removed))
        if args.clear:
            print('已清空该槽')
        else:
            cw, ch = caps(label)
            row = (args.layout == 'row' and len(files) > 1)
            sizes = []
            for f in files:
                with Image.open(f) as im:
                    pw, ph = im.size
                if row:
                    w = 400.0 / len(files)
                    s = w / pw
                else:
                    s = min(cw / pw, ch / ph)
                    w = pw * s
                sizes.append((w, ph * s))
            # 目标段：标签后第一段；不够就新建
            idx = li + 2
            if idx > d.Paragraphs.Count:
                d.Paragraphs.Item(li + 1).Range.InsertParagraphAfter()
                idx = li + 2
            if clean(d.Paragraphs.Item(idx).Range.Text):
                d.Paragraphs.Item(idx).Range.InsertParagraphBefore()
            # 参考已有图段的格式
            ref = None
            for i in range(li + 2, nxt + 1):
                if d.Paragraphs.Item(i).Range.InlineShapes.Count:
                    ref = d.Paragraphs.Item(i)
                    break
            last = None
            for k, (f, (w, h)) in enumerate(zip(files, sizes)):
                p = d.Paragraphs.Item(idx)
                anchor = (d.Range(p.Range.Start, p.Range.Start) if last is None
                          else d.Range(last.Range.End, last.Range.End))
                s = d.InlineShapes.AddPicture(f, False, True, anchor)
                s.LockAspectRatio = 0
                s.Width, s.Height = w, h
                last = s
                if ref is not None:
                    try:
                        p.Style = ref.Style.NameLocal
                    except Exception:
                        pass
                    p.Format.SpaceBefore = ref.Format.SpaceBefore
                    p.Format.SpaceAfter = ref.Format.SpaceAfter
                    p.Format.LineSpacingRule = ref.Format.LineSpacingRule
                    p.Alignment = ref.Alignment
                else:
                    p.Format.SpaceBefore = 0
                    p.Format.SpaceAfter = 6
                    p.Format.LineSpacingRule = 0
                    p.Alignment = 1 if label == '流程图：' else 3
                p.KeepTogether = True
                print('  插入 %s  %.0fx%.0f pt' % (os.path.basename(f), w, h))
                if not row and k != len(files) - 1:
                    p.Range.InsertParagraphAfter()
                    idx += 1
            d.Paragraphs.Item(li + 1).KeepWithNext = True
        d.Save()
        print('已保存 %s（段 %d，图 %d）' % (doc_path, d.Paragraphs.Count, d.InlineShapes.Count))
    finally:
        d.Close(False)
        app.Quit()


if __name__ == '__main__':
    main()
