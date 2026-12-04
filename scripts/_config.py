#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""本地配置读取（分享/换机用）。

优先级：环境变量 > <skill>/config.json > 自动探测 > 默认值（作者机器路径）。
作者机器上不加 config.json 时行为与旧版完全一致。

生成配置：python scripts/setup.py
"""
import json
import os
import shutil
import sys

SKILL_ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CONFIG_FILE = os.path.join(SKILL_ROOT, 'config.json')

_DEFAULTS = {
    'devcpp': r'D:/Dev-Cpp/devcpp.exe',
    'gcc': r'D:/Dev-Cpp/MinGW64/bin/gcc.exe',
    'scale': 1.5,
}

_ENV = {
    'devcpp': 'CLAB_DEVCPP',
    'gcc': 'CLAB_GCC',
    'scale': 'CLAB_SCALE',
}


def _load_file():
    try:
        with open(CONFIG_FILE, encoding='utf-8') as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


class _Cfg(object):
    def __init__(self):
        self._f = _load_file()

    def get(self, key):
        env = os.environ.get(_ENV.get(key, ''))
        if env:
            return env
        if key in self._f and self._f[key]:
            return self._f[key]
        return _DEFAULTS.get(key)

    # 常用项，属性访问更顺手
    @property
    def devcpp(self):
        return self.get('devcpp')

    @property
    def gcc(self):
        return self.get('gcc')

    @property
    def scale(self):
        try:
            return float(self.get('scale'))
        except Exception:
            return 1.5

    def probe(self):
        """返回可用的 devcpp 路径候选（config/env 优先，其次常见安装位置）。"""
        cands = [self.devcpp,
                 r'D:/Dev-Cpp/devcpp.exe',
                 r'C:/Program Files (x86)/Dev-Cpp/devcpp.exe',
                 r'C:/Program Files/Dev-Cpp/devcpp.exe',
                 r'C:/Dev-Cpp/devcpp.exe']
        for c in cands:
            if c and os.path.exists(c):
                return c
        found = shutil.which('devcpp') or shutil.which('devcpp.exe')
        return found or self.devcpp

    def probe_gcc(self):
        cands = [self.gcc,
                 r'D:/Dev-Cpp/MinGW64/bin/gcc.exe',
                 r'C:/Program Files (x86)/Dev-Cpp/MinGW64/bin/gcc.exe',
                 r'C:/Program Files/Dev-Cpp/MinGW64/bin/gcc.exe']
        for c in cands:
            if c and os.path.exists(c):
                return c
        return shutil.which('gcc') or self.gcc


CFG = _Cfg()


def need(word_cn):
    """找不到外部依赖时给出明确的中文提示并退出（不静默降级）。"""
    sys.stderr.write('[缺少依赖] %s\n' % word_cn)
    sys.exit(9)
