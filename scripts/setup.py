#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""换机自检 + 生成本地配置（c-lab-report）。

    python scripts/setup.py            # 自检并写 config.json（已存在则保留原值）
    python scripts/setup.py --check    # 只自检，不写文件
    python scripts/setup.py --devcpp "C:/Program Files/Dev-Cpp/devcpp.exe" --gcc "路径"

配置优先级：环境变量（CLAB_DEVCPP / CLAB_GCC）> config.json > 自动探测 > 内置默认值。
"""
import argparse
import json
import os
import shutil
import subprocess
import sys

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
CONFIG = os.path.join(ROOT, 'config.json')

sys.path.insert(0, HERE)
from _config import CFG  # noqa: E402

OK, WARN, BAD = '[OK]  ', '[WARN]', '[FAIL]'


def check_module(name, pkg):
    try:
        __import__(name)
        return True, OK + ' %s 已安装' % pkg
    except Exception as e:
        return False, BAD + ' 缺 %s（pip install %s）：%s' % (pkg, pkg, e)


def check_word():
    """Word 是否注册（不启动 Word 实例）。"""
    try:
        import win32com.client  # noqa: F401
    except Exception as e:
        return False, BAD + ' 缺 pywin32（pip install pywin32）：%s' % e
    try:
        import winreg
        for hive in (winreg.HKEY_CLASSES_ROOT,):
            try:
                winreg.OpenKey(hive, r'Word.Application')
                return True, OK + ' Word COM 已注册'
            except OSError:
                pass
    except Exception:
        pass
    return False, WARN + ' pywin32 可用，但注册表未见 Word.Application（Word 未装时 .doc 读写会失败）'


def scan_pythons():
    """列出本机其他解释器及其依赖情况，供换机时挑一个能跑的解释器。"""
    import glob
    cands = [shutil.which('python'), sys.executable, r'D:/anaconda3/python.exe']
    for pat in (os.path.expandvars(r'%LOCALAPPDATA%/Programs/Python/Python3*/python.exe'),
                r'C:/Python3*/python.exe'):
        cands.extend(glob.glob(pat))
    seen, out = set(), []
    probe = (
        'import sys\n'
        'ms=[]\n'
        'for m in ("win32com","matplotlib","PIL","docx","numpy"):\n'
        '    try:\n'
        '        __import__(m); ms.append(m+"=OK")\n'
        '    except Exception:\n'
        '        ms.append(m+"=-")\n'
        'print(sys.version.split()[0], " ".join(ms))\n')
    for c in cands:
        if not c or not os.path.exists(c):
            continue
        real = os.path.normcase(os.path.abspath(c))
        if real in seen:
            continue
        seen.add(real)
        try:
            r = subprocess.run([c, '-c', probe], capture_output=True, text=True,
                               encoding='utf-8', errors='replace', timeout=40)
            line = (r.stdout or '').strip().splitlines()
            out.append('%s    %s' % (c, line[-1] if line else (r.stderr or '').strip()[:80]))
        except Exception:
            continue
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--check', action='store_true', help='只检查，不写 config.json')
    ap.add_argument('--devcpp')
    ap.add_argument('--gcc')
    ap.add_argument('--scale', type=float)
    a = ap.parse_args()

    print('== c-lab-report 环境自检（%s）' % sys.executable)
    fails = []

    ok, msg = check_module('docx', 'python-docx')
    print('  ' + msg)
    ok, msg = check_word()
    print('  ' + msg)
    if not ok:
        fails.append('Word/pywin32')
    for mod, pkg in (('PIL', 'Pillow'), ('matplotlib', 'matplotlib'), ('numpy', 'numpy')):
        ok, msg = check_module(mod, pkg)
        print('  ' + msg)
        if not ok:
            fails.append(pkg)

    devcpp = a.devcpp or CFG.probe()
    gcc = a.gcc or CFG.probe_gcc()
    if devcpp and os.path.exists(devcpp):
        print('  ' + OK + ' Dev-C++：%s' % devcpp)
    else:
        print('  ' + BAD + ' 找不到 devcpp.exe：用 --devcpp 指定')
        fails.append('Dev-C++')
    if gcc and os.path.exists(gcc):
        try:
            v = subprocess.run([gcc, '--version'], capture_output=True, text=True, timeout=20)
            print('  ' + OK + ' gcc：%s' % (v.stdout.splitlines() or ['?'])[0].strip())
        except Exception as e:
            print('  ' + WARN + ' gcc 存在但跑不起来：%s' % e)
    else:
        print('  ' + WARN + ' 找不到 gcc：流程图与验码不需要它，编译验证需要（可装 MinGW 或用 Dev-C++ 自带）')

    # 屏幕缩放（截图按 150% 校准，其他缩放下字号观感会变）
    sc = a.scale if a.scale else CFG.scale
    print('  ' + OK + ' 截图基准缩放：%.2f（不是这个值时截图观感会与作者机器不同）' % sc)

    if fails:
        print('\n== 当前解释器缺依赖。本机其他解释器：')
        for line in scan_pythons():
            print('   ' + line)
        print('   选一个依赖齐全的：<python> scripts\\setup.py')

    if a.check:
        print('\n== 只检查，未写文件。')
        return 1 if fails else 0

    data = {}
    if os.path.exists(CONFIG):
        try:
            data = json.load(open(CONFIG, encoding='utf-8'))
        except Exception:
            data = {}
    data['devcpp'] = devcpp
    data['gcc'] = gcc
    data['scale'] = sc
    with open(CONFIG, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)
    print('\n== 已写 %s' % CONFIG)
    return 1 if fails else 0


if __name__ == '__main__':
    sys.exit(main())
