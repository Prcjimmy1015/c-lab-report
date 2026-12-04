#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""按 spec.json 批量生成流程图。

    python make_flow.py --spec flows.json --out flow
    python make_flow.py --demo              # 打印一份可跑示例
"""
import argparse
import json
import os
import sys

sys.stdout.reconfigure(encoding='utf-8')
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from flowlib import render_spec  # noqa: E402

DEMO = {
    "figures": [{
        "name": "demo_printMax",
        "w": 460, "h": 340,
        "items": [
            {"k": "term", "x": 220, "y": 30, "t": "开始"},
            {"k": "proc", "x": 220, "y": 78, "t": "max = a, b 中较大者", "w": 240},
            {"k": "io", "x": 220, "y": 130, "t": "输出 max"},
            {"k": "term", "x": 220, "y": 182, "t": "结束"}
        ],
        "links": [
            {"pts": [[220, 44], [220, 63]]},
            {"pts": [[220, 93], [220, 115]]},
            {"pts": [[220, 145], [220, 168]]}
        ]
    }]
}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--spec')
    ap.add_argument('--out', default='flow')
    ap.add_argument('--demo', action='store_true', help='打印示例 spec')
    args = ap.parse_args()

    if args.demo:
        print(json.dumps(DEMO, ensure_ascii=False, indent=2))
        return
    if not args.spec:
        ap.error('需要 --spec 或 --demo')

    with open(args.spec, encoding='utf-8') as f:
        spec = json.load(f)
    paths = render_spec(spec, args.out)
    for p in paths:
        print('生成 %s  %d bytes' % (p, os.path.getsize(p)))
    print('共 %d 张' % len(paths))


if __name__ == '__main__':
    main()
