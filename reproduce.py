# -*- coding: utf-8 -*-
"""一键复现：按依赖顺序跑完全部脚本。

用法： python reproduce.py            # 生成数据/图/统计/文档
       python reproduce.py --check    # 只校验数据规模口径
"""
import os, sys, subprocess

ROOT = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable

STEPS = [
    ('生成语料', 'src/gen_contracts.py', ['60']),
    ('EDA 与图表', 'src/eda.py', []),
    ('划分与交叉统计', 'src/split_stats.py', []),
    ('技术路线图', 'src/draw_roadmap.py', []),
    ('第11周文档', 'src/build_w11.py', []),
    ('M1-EDA 文档', 'src/build_m1.py', []),
]

def main():
    if '--check' in sys.argv:
        sys.path.insert(0, os.path.join(ROOT, 'src'))
        import config
        sys.exit(0 if config.check() else 1)

    for name, script, args in STEPS:
        print('\n=== %s (%s) ===' % (name, script))
        r = subprocess.run([PY, os.path.join(ROOT, script)] + args, cwd=ROOT)
        if r.returncode != 0:
            print('!! 失败：%s，退出码 %d' % (script, r.returncode))
            sys.exit(r.returncode)
    sys.path.insert(0, os.path.join(ROOT, 'src'))
    import config
    config.check()
    print('\n全部完成。文档在 docs/，图在 out/figures/')

if __name__ == '__main__':
    main()
