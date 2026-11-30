# -*- coding: utf-8 -*-
"""一键复现：按依赖顺序跑完全部脚本。

用法： python reproduce.py            # 生成数据/图/统计/文档
       python reproduce.py --check    # 只校验数据规模口径
"""
import os, sys, subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
PY = sys.executable

STEPS = [
    ('生成合同语料', 'src/01_数据集/生成合同语料.py', ['60']),
    ('探索性分析 EDA', 'src/02_数据分析/探索性分析EDA.py', []),
    ('划分与口径统计', 'src/01_数据集/划分与口径统计.py', []),
    ('技术路线图', 'src/03_可视化/画技术路线图.py', []),
    ('第11周文档', 'src/04_文档/生成第11周文档.py', []),
    ('M1-EDA 文档', 'src/04_文档/生成M1文档.py', []),
]
OPTIONAL = [('导出 PDF（需 Word）', 'src/04_文档/导出PDF.py', [])]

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
