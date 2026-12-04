#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""批量截 Dev-C++ 代码编辑区（屏幕抓取，保留 150% 缩放后的观感）。

    python capture_codes.py --dir 实验2 --out work/shots --prefix exp2

规则：
  - .c 行数 > --max-lines（默认 54）跳过，记入 manifest。
  - 不修改 .c；只把 devcpp.ini 的窗口大小改动留在本机。
  - 已有 Dev-C++ 实例时默认拒绝（会误杀正在编辑的窗口），--force 才强杀。
"""
import argparse
import ctypes
import glob
import json
import os
import subprocess
import sys
import time

ctypes.windll.shcore.SetProcessDpiAwareness(2)

import win32con  # noqa: E402
import win32gui  # noqa: E402
import win32process  # noqa: E402
from PIL import ImageGrab  # noqa: E402
import numpy as np  # noqa: E402

sys.stdout.reconfigure(encoding='utf-8')

try:
    from _config import CFG
    DEVCPP = CFG.probe()
except Exception:  # 未放 _config.py 时退回内置默认值
    DEVCPP = r'D:/Dev-Cpp/devcpp.exe'


def visible_mains():
    res = []

    def cb(h, _):
        if win32gui.IsWindowVisible(h) and win32gui.GetClassName(h) == 'TMainForm':
            res.append(h)
        return True

    win32gui.EnumWindows(cb, None)
    return res


def find_main(pid):
    res = []

    def cb(h, _):
        if win32gui.IsWindowVisible(h):
            _, q = win32process.GetWindowThreadProcessId(h)
            if q == pid and win32gui.GetClassName(h) == 'TMainForm':
                res.append(h)
        return True

    win32gui.EnumWindows(cb, None)
    return res[0] if res else None


def child_rects(h):
    out = []

    def cb(hh, _):
        out.append((win32gui.GetClassName(hh), win32gui.GetWindowRect(hh)))
        return True

    win32gui.EnumChildWindows(h, cb, None)
    return out


def crop_code(img):
    a = np.array(img.convert('RGB'))
    dark = a.sum(axis=2) < 420
    rows = np.where(dark.sum(axis=1) > 2)[0]
    cols = np.where(dark.sum(axis=0) > 0)[0]
    if len(rows) == 0 or len(cols) == 0:
        return img
    right = min(img.width, int(cols.max()) + 16)
    bottom = min(img.height, int(rows.max()) + 14)
    return img.crop((0, 0, right, bottom))


def count_lines(path):
    with open(path, 'rb') as f:
        data = f.read()
    return data.count(b'\n') + (0 if data.endswith(b'\n') else 1)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dir', required=True, help='.c 所在目录')
    ap.add_argument('--out', required=True, help='输出目录')
    ap.add_argument('--prefix', default='', help='文件名前缀，默认取目录名')
    ap.add_argument('--devcpp', default=DEVCPP)
    ap.add_argument('--names', default='', help='只截这些，逗号分隔；默认全部 .c')
    ap.add_argument('--max-lines', type=int, default=54)
    ap.add_argument('--wait', type=float, default=7.0, help='启动等待秒')
    ap.add_argument('--force', action='store_true', help='已有 Dev-C++ 实例时也继续')
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()

    srcdir = os.path.abspath(args.dir)
    outdir = os.path.abspath(args.out)
    prefix = args.prefix or os.path.basename(srcdir)
    files = sorted(glob.glob(os.path.join(srcdir, '*.c')))
    if args.names:
        want = [n.strip() for n in args.names.split(',') if n.strip()]
        files = [f for f in files if os.path.splitext(os.path.basename(f))[0] in want]
    if not files:
        sys.exit('没找到 .c：' + srcdir)

    plan = []
    for f in files:
        n = count_lines(f)
        plan.append({'name': os.path.splitext(os.path.basename(f))[0], 'path': f, 'lines': n,
                     'skip': n > args.max_lines})
    if args.dry_run:
        for p in plan:
            print('%-16s %4d 行  %s' % (p['name'], p['lines'], '跳过（超长）' if p['skip'] else '可截'))
        return

    if not args.force and visible_mains():
        sys.exit('检测到已打开的 Dev-C++ 窗口；先手动关闭，或加 --force（会强杀进程）。')

    os.makedirs(outdir, exist_ok=True)
    manifest = []
    for p in plan:
        rec = dict(p)
        if p['skip']:
            rec.update(status='skipped', reason='行数 %d > %d' % (p['lines'], args.max_lines))
            manifest.append(rec)
            print('跳过 %s（%d 行）' % (p['name'], p['lines']))
            continue

        proc = subprocess.Popen([args.devcpp, p['path']])
        try:
            time.sleep(args.wait)
            h = find_main(proc.pid)
            if not h:
                rec.update(status='error', reason='找不到主窗口')
                manifest.append(rec)
                print('失败 %s：找不到主窗口' % p['name'])
                continue
            win32gui.ShowWindow(h, win32con.SW_MAXIMIZE)
            win32gui.SetForegroundWindow(h)
            time.sleep(0.6)

            rs = child_rects(h)
            syn = [r for c, r in rs if c == 'TSynEdit']
            pcs = [r for c, r in rs if c == 'TPageControl' and r[0] >= 200]
            if not syn:
                rec.update(status='error', reason='找不到编辑器控件')
                manifest.append(rec)
                print('失败 %s：找不到 TSynEdit' % p['name'])
                continue
            syn = syn[0]
            x0, y0 = (pcs[0][0], pcs[0][1]) if pcs else (syn[0], syn[1])
            # 连拍 3 帧，取暗像素最少的一帧（闪烁的竖线光标会多出几个暗像素）
            frames = []
            for _ in range(3):
                frames.append(ImageGrab.grab(bbox=(x0, y0, syn[2], syn[3])))
                time.sleep(0.12)
            scores = [int((np.asarray(f.convert('RGB')).sum(axis=2) < 420).sum()) for f in frames]
            keep = frames[scores.index(min(scores))]
            shot = crop_code(keep)
            out = os.path.join(outdir, '%s_%s_code.png' % (prefix, p['name']))
            shot.save(out)
            rec.update(status='ok', file=out, size=list(shot.size))
            manifest.append(rec)
            print('截图 %s  %dx%d' % (p['name'], shot.size[0], shot.size[1]))
        finally:
            try:
                proc.terminate()
            except Exception:
                pass
            time.sleep(0.8)

    os.system('taskkill /F /IM devcpp.exe >nul 2>&1')
    mf = os.path.join(outdir, 'manifest_codes.json')
    with open(mf, 'w', encoding='utf-8') as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
    ok = sum(1 for r in manifest if r.get('status') == 'ok')
    print('完成：%d 张，清单 %s' % (ok, mf))


if __name__ == '__main__':
    main()
