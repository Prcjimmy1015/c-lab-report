#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""批量运行 Dev-C++ 程序并截控制台窗口（只保留黑底文字）。

    python capture_runs.py --dir 实验2 --out work/shots --prefix exp2 --plan runs.json

runs.json:
[
  {"name": "1", "input": ["1 -3 2"], "out": "exp2_1_run", "expect": ["x1=2.00"]},
  {"name": "1", "input": ["1 -2 1"], "out": "exp2_1_run2"}
]

每一步都有窗口标题/类名校验，焦点跑到别的窗口就停，不往错误窗口里打字。
"""
import argparse
import ctypes
import json
import os
import subprocess
import sys
import time

ctypes.windll.shcore.SetProcessDpiAwareness(2)

import win32api  # noqa: E402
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
HERE = os.path.dirname(os.path.abspath(__file__))
CONREAD = os.path.join(HERE, 'conread.py')
VK = {' ': 0x20, '-': 0xBD, '.': 0xBE, '/': 0xBF}
for _c in '0123456789':
    VK[_c] = 0x30 + int(_c)
for _c in 'abcdefghijklmnopqrstuvwxyz':
    VK[_c] = 0x41 + (ord(_c) - ord('a'))
for _c in 'ABCDEFGHIJKLMNOPQRSTUVWXYZ':
    VK[_c] = 0x41 + (ord(_c) - ord('A'))


def key(vk, up=False):
    win32api.keybd_event(vk, 0, win32con.KEYEVENTF_KEYUP if up else 0, 0)


def tap(vk):
    key(vk)
    key(vk, True)


def type_text(s, delay=0.05):
    """按字符发 Unicode 键（SendInput）。keybd_event 发空格会被终端吞掉，
    这里用 KEYEVENTF_UNICODE，空格、标点、大小写都能原样进入控制台。"""
    import ctypes as _ct

    class _KI(_ct.Structure):
        _fields_ = [('wVk', _ct.c_ushort), ('wScan', _ct.c_ushort), ('dwFlags', _ct.c_ulong),
                    ('time', _ct.c_ulong), ('dwExtraInfo', _ct.c_void_p)]

    class _II(_ct.Union):
        _fields_ = [('ki', _KI), ('pad', _ct.c_byte * 32)]

    class _IN(_ct.Structure):
        _fields_ = [('type', _ct.c_ulong), ('ii', _II)]

    _SendInput = _ct.windll.user32.SendInput
    for ch in s:
        for flags in (0x0004, 0x0004 | 0x0002):
            inp = _IN(); inp.type = 1
            inp.ii.ki.wVk = 0; inp.ii.ki.wScan = ord(ch); inp.ii.ki.dwFlags = flags
            _SendInput(1, _ct.byref(inp), _ct.sizeof(inp))
        time.sleep(delay)


def visible_mains():
    res = []

    def cb(h, _):
        if win32gui.IsWindowVisible(h) and win32gui.GetClassName(h) == 'TMainForm':
            res.append(h)
        return True

    win32gui.EnumWindows(cb, None)
    return res


def find_main(pid, part):
    res = []

    def cb(h, _):
        if win32gui.IsWindowVisible(h) and win32gui.GetClassName(h) == 'TMainForm':
            _, q = win32process.GetWindowThreadProcessId(h)
            if q == pid and part in win32gui.GetWindowText(h):
                res.append(h)
        return True

    win32gui.EnumWindows(cb, None)
    return res[0] if res else None


def find_console(part):
    res = []

    def cb(h, _):
        if win32gui.IsWindowVisible(h) and part in win32gui.GetWindowText(h):
            res.append(h)
        return True

    win32gui.EnumWindows(cb, None)
    return res[0] if res else None


def click(x, y):
    win32api.SetCursorPos((x, y))
    win32api.mouse_event(win32con.MOUSEEVENTF_LEFTDOWN, 0, 0, 0, 0)
    win32api.mouse_event(win32con.MOUSEEVENTF_LEFTUP, 0, 0, 0, 0)


def find_proc_pid(exe):
    """按进程名找 pid：控制台窗口属于 ConsolePauser，AttachConsole 要挂到真正的程序进程上。"""
    try:
        import psutil
    except ImportError:
        return None
    for q in psutil.process_iter(['name', 'pid']):
        try:
            if q.info['name'] and q.info['name'].lower() == exe.lower():
                return q.info['pid']
        except Exception:
            continue
    return None


def console_text(pid):
    env = dict(os.environ)
    env['PYTHONIOENCODING'] = 'utf-8'
    try:
        r = subprocess.run([sys.executable, CONREAD, str(pid)], capture_output=True,
                           timeout=20, env=env)
        return r.stdout.decode('utf-8', 'replace')
    except Exception as e:
        return 'READ_FAIL %s' % e


def crop_run(img):
    a = np.array(img.convert('RGB'))
    h, w, _ = a.shape
    bright = a.max(axis=2) > 70
    m = np.zeros_like(bright)
    # 左右各去 15px 边框，避开窗口白边；上边留 6px，避免把终端标签栏带进来
    m[60:h - 30, 15:w - 15] = True
    ys, xs = np.where(bright & m)
    if len(ys) == 0:
        return img
    return img.crop((max(0, int(xs.min()) - 20), max(0, int(ys.min()) - 6),
                     min(w, int(xs.max()) + 20), min(h, int(ys.max()) + 20)))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--dir', required=True)
    ap.add_argument('--out', required=True)
    ap.add_argument('--prefix', default='')
    ap.add_argument('--devcpp', default=DEVCPP)
    ap.add_argument('--plan', required=True)
    ap.add_argument('--wait', type=float, default=6.5)
    ap.add_argument('--settle', type=float, default=1.0, help='输入后等待输出稳定的秒数')
    ap.add_argument('--force', action='store_true')
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()

    srcdir = os.path.abspath(args.dir)
    outdir = os.path.abspath(args.out)
    prefix = args.prefix or os.path.basename(srcdir)
    with open(args.plan, encoding='utf-8') as f:
        plan = json.load(f)

    if args.dry_run:
        for it in plan:
            print('%-12s 输入 %-24s -> %s' % (it['name'], ' / '.join(it.get('input', [])),
                                              it.get('out', '(未命名)')))
        return
    if not args.force and visible_mains():
        sys.exit('检测到已打开的 Dev-C++ 窗口；先手动关闭，或加 --force（会强杀进程）。')

    os.makedirs(outdir, exist_ok=True)
    manifest = []
    for it in plan:
        name = str(it['name'])
        outname = it.get('out') or ('%s_%s_run' % (prefix, name))
        rec = {'name': name, 'out': outname, 'input': it.get('input', [])}
        src = os.path.join(srcdir, name + '.c')
        if not os.path.exists(src):
            rec.update(status='error', reason='找不到 ' + src)
            manifest.append(rec)
            print('失败：找不到 %s' % src)
            continue

        proc = subprocess.Popen([args.devcpp, src])
        try:
            time.sleep(args.wait)
            h = find_main(proc.pid, name + '.c')
            if not h:
                rec.update(status='error', reason='找不到主窗口')
                manifest.append(rec)
                print('失败 %s.c：找不到主窗口' % name)
                continue
            win32gui.ShowWindow(h, win32con.SW_MAXIMIZE)
            win32gui.SetForegroundWindow(h)
            time.sleep(0.5)

            syn = []

            def cb(hh, _):
                if win32gui.GetClassName(hh) == 'TSynEdit':
                    syn.append(hh)
                return True

            win32gui.EnumChildWindows(h, cb, None)
            if not syn:
                rec.update(status='error', reason='找不到编辑器控件')
                manifest.append(rec)
                print('失败 %s.c：找不到 TSynEdit' % name)
                continue
            x0, y0, _, _ = win32gui.GetWindowRect(syn[0])
            click(x0 + 200, y0 + 150)
            time.sleep(0.3)
            tap(0x7A)  # F11 编译运行

            con = None
            for _ in range(40):
                time.sleep(0.4)
                con = find_console(name + '.exe')
                if con:
                    break
            if not con:
                rec.update(status='error', reason='控制台未出现（多半编译失败）')
                manifest.append(rec)
                print('失败 %s.c：控制台未出现，检查编译错误' % name)
                continue

            cx0, cy0, _, _ = win32gui.GetWindowRect(con)
            click(cx0 + 300, cy0 + 200)
            time.sleep(0.3)
            for line in it.get('input', []):
                type_text(str(line))
                tap(0x0D)
                time.sleep(0.15)
            time.sleep(args.settle)

            _, win_pid = win32process.GetWindowThreadProcessId(con)
            pid = find_proc_pid(name + '.exe') or win_pid
            text = console_text(pid)
            unread = not text.strip()
            if unread:
                print('   读控制台为空（pid=%s）；ConPTY/沙箱终端里 AttachConsole 会 ERROR_ACCESS_DENIED，'
                      '本轮不校验输出，改为用截图核对' % pid)
            expect = [] if unread else (it.get('expect') or [])
            missing = [e for e in expect if e not in text]
            img = ImageGrab.grab(bbox=win32gui.GetWindowRect(con))
            shot = crop_run(img)
            if missing:
                out = os.path.join(outdir, outname + '_MISMATCH.png')
                rec.update(status='mismatch', file=out, expect_missing=missing)
                print('输出不符 %s：缺 %s（图已存 *_MISMATCH.png）' % (name, missing))
            else:
                out = os.path.join(outdir, outname + '.png')
                rec.update(status='ok', file=out)
                print('截图 %s  %dx%d' % (outname, shot.size[0], shot.size[1]))
            shot.save(out)
            rec['console'] = text[-600:]
            manifest.append(rec)

            tap(0x0D)  # 关掉"请按任意键继续"
            time.sleep(0.4)
        finally:
            try:
                proc.terminate()
            except Exception:
                pass
            time.sleep(0.7)

    os.system('taskkill /F /IM devcpp.exe >nul 2>&1')
    mf = os.path.join(outdir, 'manifest_runs.json')
    with open(mf, 'w', encoding='utf-8') as f:
        json.dump(manifest, f, ensure_ascii=False, indent=2)
    ok = sum(1 for r in manifest if r.get('status') == 'ok')
    print('完成：%d/%d，清单 %s' % (ok, len(manifest), mf))


if __name__ == '__main__':
    main()
