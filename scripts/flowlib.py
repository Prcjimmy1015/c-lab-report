#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""流程图绘制库：配色与线宽和实验一~三一致（1 单位 = 1pt，dpi 220）。

    from flowlib import Flow
    f = Flow(420, 380)
    f.term(210, 30, '开始')
    f.io(210, 80, '输入 a、b')
    f.arr([(210, 44), (210, 64)])
    f.save('out.png')

也可以由 spec 批量渲染: render_spec({'figures': [...]}, outdir)
"""
import os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, Polygon, FancyArrowPatch
from matplotlib.lines import Line2D

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'SimSun']
plt.rcParams['axes.unicode_minus'] = False

FILL = '#E9E4F8'
EDGE = '#3B2E7E'
LINE = '#1F1F1F'
TEXT = '#111111'
DPI = 220

DEFAULTS = {
    'term': dict(w=86, h=28, fs=10.5),
    'proc': dict(w=180, h=30, fs=10.0),
    'io': dict(w=200, h=30, fs=10.0),
    'dec': dict(w=150, h=56, fs=9.5),
}


class Flow(object):
    def __init__(self, W, H, dpi=DPI):
        self.W, self.H, self.dpi = W, H, dpi
        self.fig = plt.figure(figsize=(W / 72.0, H / 72.0), dpi=dpi)
        self.ax = self.fig.add_axes([0, 0, 1, 1])
        self.ax.set_xlim(0, W)
        self.ax.set_ylim(H, 0)
        self.ax.axis('off')

    def _t(self, x, y, t, fs):
        self.ax.text(x, y, t, ha='center', va='center', fontsize=fs,
                     color=TEXT, linespacing=1.35)

    def term(self, x, y, t, w=None, h=None, fs=None):
        d = DEFAULTS['term']
        w = d['w'] if w is None else w
        h = d['h'] if h is None else h
        self.ax.add_patch(FancyBboxPatch((x - w / 2, y - h / 2), w, h,
                                         boxstyle='round,pad=0,rounding_size=14',
                                         lw=1.1, edgecolor=EDGE, facecolor=FILL))
        self._t(x, y, t, d['fs'] if fs is None else fs)

    def proc(self, x, y, t, w=None, h=None, fs=None):
        d = DEFAULTS['proc']
        w = d['w'] if w is None else w
        h = d['h'] if h is None else h
        self.ax.add_patch(FancyBboxPatch((x - w / 2, y - h / 2), w, h,
                                         boxstyle='round,pad=0,rounding_size=7',
                                         lw=1.1, edgecolor=EDGE, facecolor=FILL))
        self._t(x, y, t, d['fs'] if fs is None else fs)

    def io(self, x, y, t, w=None, h=None, fs=None, sk=9):
        d = DEFAULTS['io']
        w = d['w'] if w is None else w
        h = d['h'] if h is None else h
        pts = [(x - w / 2 + sk, y - h / 2), (x + w / 2, y - h / 2),
               (x + w / 2 - sk, y + h / 2), (x - w / 2, y + h / 2)]
        self.ax.add_patch(Polygon(pts, closed=True, lw=1.1, edgecolor=EDGE, facecolor=FILL))
        self._t(x, y, t, d['fs'] if fs is None else fs)

    def dec(self, x, y, t, w=None, h=None, fs=None):
        d = DEFAULTS['dec']
        w = d['w'] if w is None else w
        h = d['h'] if h is None else h
        pts = [(x, y - h / 2), (x + w / 2, y), (x, y + h / 2), (x - w / 2, y)]
        self.ax.add_patch(Polygon(pts, closed=True, lw=1.1, edgecolor=EDGE, facecolor='#FFFFFF'))
        self._t(x, y, t, d['fs'] if fs is None else fs)

    def arr(self, pts, label=None, at=None, fs=9, head=True):
        pts = [tuple(p) for p in pts]
        for a, b in zip(pts[:-1], pts[1:]):
            self.ax.add_line(Line2D([a[0], b[0]], [a[1], b[1]], color=LINE, lw=1.0,
                                    solid_capstyle='round'))
        if head and len(pts) >= 2:
            self.ax.add_patch(FancyArrowPatch(pts[-2], pts[-1], arrowstyle='-|>',
                                              mutation_scale=9, lw=1.0, color=LINE,
                                              shrinkA=0, shrinkB=0))
        if label:
            lx, ly = at if at else ((pts[-2][0] + pts[-1][0]) / 2.0,
                                    (pts[-2][1] + pts[-1][1]) / 2.0)
            self.ax.text(lx, ly, label, ha='center', va='center', fontsize=fs, color=TEXT,
                         bbox=dict(boxstyle='round,pad=0.15', fc='white', ec='none', alpha=0.95))

    def save(self, path):
        d = os.path.dirname(os.path.abspath(path))
        if d:
            os.makedirs(d, exist_ok=True)
        self.fig.savefig(path, dpi=self.dpi, facecolor='white')
        plt.close(self.fig)
        return path


def render_one(spec, outdir):
    f = Flow(spec.get('w', 420), spec.get('h', 400), spec.get('dpi', DPI))
    for it in spec.get('items', []):
        k = it.get('k', 'proc')
        kw = dict(w=it.get('w'), h=it.get('h'), fs=it.get('fs'))
        getattr(f, k)(it['x'], it['y'], it.get('t', ''), **kw)
    for ln in spec.get('links', []):
        if isinstance(ln, dict):
            f.arr(ln.get('pts', []), ln.get('t'), ln.get('at'), ln.get('fs', 9))
        else:
            f.arr(ln)
    return f.save(os.path.join(outdir, spec['name'] + '.png'))


def render_spec(spec, outdir):
    os.makedirs(outdir, exist_ok=True)
    return [render_one(fig, outdir) for fig in spec.get('figures', [])]
