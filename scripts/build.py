#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""一键出稿：fill -> 验收 -> 自洽 -> 清理。

    python build.py --template T.doc --plan plan.json --summary summary.json \
        --student 202503120106-孙海晋 [--out 成品.doc] \
        [--ref 基准.doc] [--skip 3,4,5] [--work DIR] [--clean] [--dry-run]

约定：成品默认写到模板所在目录（与模板并列）；--clean 在验收通过后删除 --work 目录。
退出码：0 全部通过；1 有步骤失败。
"""
import argparse, os, shutil, subprocess, sys

sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable


def run(step, cmd, dry):
    print('\n== %s\n   %s' % (step, ' '.join('"%s"' % c if ' ' in c else c for c in cmd)))
    if dry:
        return 0
    pr = subprocess.run(cmd, capture_output=True, text=True, encoding='utf-8', errors='replace')
    if pr.stdout:
        print(pr.stdout.rstrip())
    if pr.stderr:
        print(pr.stderr.rstrip())
    if pr.returncode != 0:
        print('   [失败] %s 返回 %d' % (step, pr.returncode))
    return pr.returncode


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--template', required=True)
    ap.add_argument('--plan', required=True)
    ap.add_argument('--summary', required=True)
    ap.add_argument('--student', default='', help='学号-姓名，用来自动生成成品名')
    ap.add_argument('--out')
    ap.add_argument('--ref')
    ap.add_argument('--skip', default='')
    ap.add_argument('--min-chars', type=int, default=150, help='总结最少字数（自洽检查用）')
    ap.add_argument('--ack-diff', action='store_true', help='已与用户确认过新增/缺失项，允许继续')
    ap.add_argument('--work')
    ap.add_argument('--clean', action='store_true', help='验收通过后删除 work 目录')
    ap.add_argument('--dry-run', action='store_true')
    args = ap.parse_args()

    tpl = os.path.abspath(args.template)
    tdir = os.path.dirname(tpl)
    out = os.path.abspath(args.out) if args.out else os.path.join(
        tdir, os.path.basename(tpl).replace('学号-姓名-', (args.student + '-') if args.student else ''))
    if os.path.normcase(out) == os.path.normcase(tpl):
        sys.exit('成品路径等于模板路径，拒绝覆盖模板：请用 --out 或 --student 指定成品名')
    work = os.path.abspath(args.work) if args.work else os.path.join(tdir, 'work')
    os.makedirs(work, exist_ok=True)

    print('模板 %s' % tpl)
    print('成品 %s' % out)
    print('中间 %s' % work)

    # 0 开工核对：有新增/缺失时停下来等用户确认
    print('\n== 0 开工核对')
    pre = [PY, os.path.join(HERE, 'preflight.py'), '--template', tpl, '--dir', tdir]
    if args.dry_run:
        rc = 0
    else:
        pr = subprocess.run(pre, capture_output=True, text=True, encoding='utf-8', errors='replace')
        rc = pr.returncode
        if pr.stdout:
            print(pr.stdout.rstrip())
        if pr.stderr:
            print(pr.stderr.rstrip())
    if rc in (2, 3) and not args.ack_diff:
        print('\n停止：开工核对发现新增/缺失项，先与用户确认处理方案；确认后加 --ack-diff 继续。')
        sys.exit(4)

    steps = []
    steps.append(('1 插图与总结', [PY, os.path.join(HERE, 'fill_report.py'),
                                   '--template', tpl, '--out', out, '--plan', os.path.abspath(args.plan),
                                   '--summary', os.path.abspath(args.summary)]))
    v = [PY, os.path.join(HERE, 'verify_report.py'), '--doc', out]
    if args.ref:
        v += ['--ref', os.path.abspath(args.ref)]
    steps.append(('2 验收', v))
    c = [PY, os.path.join(HERE, 'consistency_check.py'), '--doc', out, '--template', tpl,
         '--strict', '--min-chars', str(args.min_chars)]
    if args.skip:
        c += ['--skip', args.skip]
    steps.append(('3 自洽检查', c))

    bad = 0
    for name, cmd in steps:
        if run(name, cmd, args.dry_run):
            bad += 1
            break

    if bad:
        print('\n停止：上一步失败，未清理 work')
        sys.exit(1)

    if args.clean:
        # 安全护栏：work 里出现文档/源码，或指向模板目录/盘根，说明路径指错，拒绝删除
        risky = []
        for root, _, files in os.walk(work):
            risky += [f for f in files if f.lower().endswith(('.doc', '.docx', '.c'))]
        if os.path.normcase(work) == os.path.normcase(tdir) or os.path.dirname(work) == work:
            print('\n== 4 清理\n   拒绝删除 %s：它等于模板目录或盘根' % work)
            sys.exit(0)
        if risky:
            print('\n== 4 清理\n   拒绝删除 %s：目录里有 %d 个非中间产物（%s）' % (work, len(risky), risky[:3]))
        else:
            if not args.dry_run:
                shutil.rmtree(work, ignore_errors=True)
            print('\n== 4 清理\n   已删除 %s' % work)
    else:
        print('\n== 4 清理\n   跳过（未加 --clean），中间产物保留在 %s' % work)
    print('\n完成：%s' % out)


if __name__ == '__main__':
    main()
