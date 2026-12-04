#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""按 plan 把图片/说明填进实验报告模板的标签槽位，写总结。

    python fill_report.py --template 模板.doc --out work/report.doc \
        --plan work/plan.json --summary work/summary.json

只写副本；模板以只读方式从不打开。plan 见 references/insert-and-verify.md。
"""
import argparse
import json
import os
import shutil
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


def is_blank(doc, i):
    p = doc.Paragraphs.Item(i)
    return clean(p.Range.Text) == '' and p.Range.InlineShapes.Count == 0


def labels(doc):
    n = doc.Paragraphs.Count
    return [i for i in range(1, n + 1) if clean(doc.Paragraphs.Item(i).Range.Text) in LABELS]


def anchor(doc, text):
    n = doc.Paragraphs.Count
    for i in range(1, n + 1):
        if clean(doc.Paragraphs.Item(i).Range.Text).startswith(text):
            return i
    return None


def px(path):
    from PIL import Image
    with Image.open(path) as im:
        return im.size


def fit_size(path, label, w=None, h=None):
    pw, ph = px(path)
    # 代码/运行图限高 480：单张图高于一页可用高度会让 Word 在正文表格行里裁掉后续内容
    maxw, maxh = (340.0, 400.0) if label == '流程图：' else (415.0, 480.0)
    if w and h:
        return float(w), float(h)
    if w:
        return float(w), float(w) * ph / pw
    if h:
        return float(h) * pw / ph, float(h)
    s = min(maxw / pw, maxh / ph)
    return pw * s, ph * s


def build_blocks(entry, basedir, label):
    imgs = []
    for it in entry.get('images', []):
        if isinstance(it, str):
            it = {'file': it}
        path = it['file']
        if not os.path.isabs(path):
            path = os.path.join(basedir, path)
        if not os.path.exists(path):
            raise SystemExit('图片不存在: ' + path)
        imgs.append({'file': path, 'w': it.get('width'), 'h': it.get('height'),
                     'caption': it.get('caption')})

    layout = entry.get('layout', 'stack')
    blocks = []
    if layout == 'row':
        if not imgs:
            return blocks
        sizes = [px(i['file']) for i in imgs]
        aspects = [s[0] / float(s[1]) for s in sizes]
        height = min(400.0, 400.0 / sum(aspects))  # 合计留 15pt 余量，415 会折行并跨页
        cap = imgs[0]['caption']
        if cap:
            blocks.append(('caption', cap))
        blocks.append(('row', [{'file': i['file'], 'w': a * height, 'h': height}
                               for i, a in zip(imgs, aspects)]))
        return blocks

    for im in imgs:
        w, h = fit_size(im['file'], label, im['w'], im['h'])
        if im['caption']:
            blocks.append(('caption', im['caption']))
        blocks.append(('img', [{'file': im['file'], 'w': w, 'h': h}]))
    return blocks


def fmt_image(p, entry):
    fmt = entry.get('fmt') or {}
    try:
        p.Style = fmt.get('style', '正文文本')
    except Exception:
        pass
    p.Format.SpaceBefore = fmt.get('sb', 0)
    p.Format.SpaceAfter = fmt.get('sa', 6)
    p.Format.LineSpacingRule = fmt.get('lsr', 0)
    p.Format.FirstLineIndent = 0
    p.Alignment = fmt.get('al', 1 if entry.get('label') == '流程图：' else 3)
    p.KeepTogether = True


def fmt_caption(p, entry):
    fmt = entry.get('capfmt') or {}
    p.Format.SpaceBefore = 0
    p.Format.SpaceAfter = 0
    p.Format.LineSpacingRule = 0
    p.FirstLineIndent = 0
    p.Alignment = 3
    r = p.Range
    name = fmt.get('font', '宋体')
    r.Font.Name = name
    r.Font.NameAscii = name
    r.Font.NameFarEast = name
    r.Font.Size = fmt.get('size', 12)


def usable(doc, i):
    """能否作为插图锚点。单元格结束标记所在的那一段插不进图片（Range.Cells 也会失败）。"""
    try:
        doc.Paragraphs.Item(i).Range.Cells.Item(1)
        return True
    except Exception:
        return False


def pic_anchor(doc, idx, at_end):
    p = doc.Paragraphs.Item(idx)
    if at_end:
        if p.Range.InlineShapes.Count:
            last = p.Range.InlineShapes.Item(p.Range.InlineShapes.Count)
            return doc.Range(last.Range.End, last.Range.End)
        return doc.Range(p.Range.End - 1, p.Range.End - 1)
    return doc.Range(p.Range.Start, p.Range.Start)


def put_block(doc, prev, kind, payload, entry):
    def paint(idx, at_end):
        p = doc.Paragraphs.Item(idx)
        if at_end:
            body = ''.join(c for c in p.Range.Text if ord(c) >= 32)
            if body or p.Range.InlineShapes.Count:
                pic_anchor(doc, idx, True).InsertAfter(chr(11))
        if kind == 'caption':
            pic_anchor(doc, idx, at_end).InsertAfter(payload)
            fmt_caption(p, entry)
        elif kind == 'img':
            im = payload[0]
            add_pic(doc, im['file'], im['w'], im['h'], pic_anchor(doc, idx, at_end))
            fmt_image(p, entry)
        else:
            for im in payload:
                add_pic(doc, im['file'], im['w'], im['h'], pic_anchor(doc, idx, True))
            fmt_image(p, entry)

    nxt = prev + 1
    if nxt <= doc.Paragraphs.Count and is_blank(doc, nxt) and usable(doc, nxt):
        before = doc.InlineShapes.Count
        try:
            paint(nxt, False)
            return nxt
        except Exception as e:
            while doc.InlineShapes.Count > before:
                try:
                    doc.InlineShapes.Item(doc.InlineShapes.Count).Delete()
                except Exception:
                    break
            print('   段 %d 插不进去（%s），改用新建段' % (nxt, e))

    created = False
    try:
        doc.Paragraphs.Item(prev).Range.InsertParagraphAfter()
        created = True
    except Exception:
        pass
    if created:
        paint(prev + 1, False)
        return prev + 1
    print('   段 %d 是单元格末段，图并入同段' % prev)
    paint(prev, True)
    return prev


def add_pic(doc, path, w, h, anchor_range):
    s = doc.InlineShapes.AddPicture(path, False, True, anchor_range)
    s.LockAspectRatio = 0
    s.Width = w
    s.Height = h
    return s


def process_slot(doc, ordn, entry, keep_blank):
    labs = labels(doc)
    if ordn >= len(labs):
        raise SystemExit('槽位 ord=%d 超出范围（模板只有 %d 个标签）' % (ordn, len(labs)))
    lab = labs[ordn]
    txt = clean(doc.Paragraphs.Item(lab).Range.Text)
    if entry.get('label') and txt != entry['label']:
        raise SystemExit('槽位 ord=%d 实际是 %r，计划写的是 %r' % (ordn, txt, entry['label']))

    basedir = entry.get('_base', '.')
    blocks = build_blocks(entry, basedir, txt)
    if not blocks:
        print('  ord=%-2d %-6s 无图，跳过' % (ordn, txt))
        return 0

    prev = lab
    count = 0
    for kind, payload in blocks:
        prev = put_block(doc, prev, kind, payload, entry)
        if kind != 'caption':
            count += len(payload)

    spare = []
    j = prev + 1
    while j <= doc.Paragraphs.Count and is_blank(doc, j):
        spare.append(j)
        j += 1
    victims = [i for i in spare[keep_blank:] if usable(doc, i)]
    for i in reversed(victims):
        try:
            doc.Paragraphs.Item(i).Range.Delete()
        except Exception:
            pass

    doc.Paragraphs.Item(lab).KeepWithNext = True
    print('  ord=%-2d %-6s 插 %d 张，清空段 %d' % (ordn, txt, count, max(0, len(spare) - keep_blank)))
    return count


def write_summary(doc, spec, keep_blank):
    items = spec.get('paragraphs') or []
    head = anchor(doc, SUMMARY_ANCHOR)
    if head is None:
        raise SystemExit('找不到「' + SUMMARY_ANCHOR + '」段')
    grade = anchor(doc, GRADE_ANCHOR)
    end = grade if grade else doc.Paragraphs.Count + 1
    blanks = [i for i in range(head + 1, end) if is_blank(doc, i)]
    if len(items) > len(blanks):
        raise SystemExit('总结有 %d 段，模板只有 %d 个空段' % (len(items), len(blanks)))

    for k, text in enumerate(items):
        p = doc.Paragraphs.Item(blanks[k])
        p.Range.InsertBefore(text)
        r = p.Range
        name = spec.get('font', '宋体')
        r.Font.Name = name
        r.Font.NameAscii = name
        r.Font.NameFarEast = name
        r.Font.Size = spec.get('size', 12)
        p.FirstLineIndent = spec.get('indent', 24)
        p.Alignment = spec.get('align', 3)
        p.LineSpacingRule = spec.get('lsr', 0)

    tail = blanks[len(items):]
    for i in reversed(tail[:-keep_blank] if keep_blank else tail):
        try:
            doc.Paragraphs.Item(i).Range.Delete()
        except Exception:
            pass
    print('  总结 %d 段，剩 %d 空段' % (len(items), keep_blank))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--template', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--plan', required=True)
    ap.add_argument('--summary')
    ap.add_argument('--keep-blank', type=int, default=1)
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()

    template = os.path.abspath(args.template)
    out = os.path.abspath(args.out)
    plan_path = os.path.abspath(args.plan)
    if not os.path.exists(template):
        raise SystemExit('模板不存在: ' + template)
    if os.path.normcase(template) == os.path.normcase(out):
        raise SystemExit('--out 不能和模板同名')

    with open(plan_path, encoding='utf-8') as f:
        plan = json.load(f)
    base = plan.get('base') or os.path.dirname(plan_path)
    slots = plan.get('slots', [])
    for s in slots:
        s['_base'] = base

    summary = None
    if args.summary:
        with open(os.path.abspath(args.summary), encoding='utf-8') as f:
            summary = json.load(f)

    if args.dry_run:
        print('模板 %s' % template)
        for s in slots:
            blocks = build_blocks(s, base, s.get('label', ''))
            print('  ord=%-2d %-6s %d 块' % (int(s['ord']), s.get('label', ''), len(blocks)))
        if summary:
            print('  总结 %d 段' % len(summary.get('paragraphs', [])))
        return

    os.makedirs(os.path.dirname(out) or '.', exist_ok=True)
    shutil.copyfile(template, out)

    app = word()
    doc = None
    try:
        doc = app.Documents.Open(out, False, False)
        total = 0
        for s in sorted(slots, key=lambda x: -int(x['ord'])):
            total += process_slot(doc, int(s['ord']), s, args.keep_blank)
        if summary:
            write_summary(doc, summary, args.keep_blank)
        doc.Save()
        pages = doc.ComputeStatistics(2)
        paras = doc.Paragraphs.Count
        shapes = doc.InlineShapes.Count
        print('插入 %d 张；段 %d，图 %d，页 %d' % (total, paras, shapes, pages))
    finally:
        if doc is not None:
            doc.Close(False)
        app.Quit()


if __name__ == '__main__':
    main()
