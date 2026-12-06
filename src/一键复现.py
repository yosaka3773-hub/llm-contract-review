# -*- coding: utf-8 -*-
"""一键复现：按依赖顺序跑完全部脚本。

用法：
    python src/一键复现.py            # 数据 → 清洗 → EDA → 统计 → 图 → 基线 → 文档
    python src/一键复现.py --check    # 只校验数据规模口径

说明：
    生成 docx 的步骤需要 python-docx。如果当前解释器没有装（例如系统 Python），
    这些步骤会被跳过并给出提示，其余步骤照常执行——数据与实验产物不受影响。
    需要出文档时，用装了 python-docx 的解释器单独跑：
        <python-with-docx> src/04_文档/生成M1文档.py
        <python-with-docx> src/04_文档/生成M2文档.py
"""
import os, sys, subprocess

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
PY = sys.executable

# 数据与实验产物（不依赖 python-docx）
STEPS = [
    ('生成合同语料', 'src/01_数据集/生成合同语料.py', ['60']),
    ('探索性分析 EDA', 'src/02_数据分析/探索性分析EDA.py', []),
    ('划分与口径统计', 'src/01_数据集/划分与口径统计.py', []),
    ('M2 清洗与切分校验', 'src/01_数据集/清洗与切分校验.py', []),
    ('技术路线图', 'src/03_可视化/画技术路线图.py', []),
    ('M2 清洗对比图', 'src/03_可视化/画清洗对比图.py', []),
    ('M2 特征工程消融', 'src/05_模型/00_特征工程消融.py', []),
    ('基线 A 规则', 'src/05_模型/01_规则基线.py', []),
    ('基线 B TF-IDF', 'src/05_模型/02_TFIDF线性.py', []),
    ('方法 C1 检索式 kNN', 'src/05_模型/03_检索式kNN.py', []),
    ('M2 基线对比图', 'src/03_可视化/画基线对比图.py', []),
]

# 文档（需要 python-docx；缺失时跳过并提示）
DOC_STEPS = [
    ('第11周文档', 'src/04_文档/生成第11周文档.py', []),
    ('M1-EDA 文档', 'src/04_文档/生成M1文档.py', []),
    ('M2 文档', 'src/04_文档/生成M2文档.py', []),
]

OPTIONAL = [('导出 PDF（需 Word）', 'src/04_文档/导出PDF.py', [])]


def has_docx():
    """检查当前解释器是否安装了 python-docx。"""
    r = subprocess.run([PY, '-c', 'import docx'], capture_output=True)
    return r.returncode == 0


def run_group(steps):
    for name, script, args in steps:
        print('\n=== %s (%s) ===' % (name, script))
        r = subprocess.run([PY, os.path.join(ROOT, script)] + args, cwd=ROOT)
        if r.returncode != 0:
            print('!! 失败：%s，退出码 %d' % (script, r.returncode))
            sys.exit(r.returncode)


def main():
    if '--check' in sys.argv:
        sys.path.insert(0, os.path.join(ROOT, 'src'))
        import config
        sys.exit(0 if config.check() else 1)

    run_group(STEPS)

    if has_docx():
        run_group(DOC_STEPS)
    else:
        print('\n[跳过] 当前解释器没有 python-docx，文档生成步骤未执行：')
        for name, script, _ in DOC_STEPS:
            print('   -', name, '->', script)
        print('   数据与图表已生成；需要 docx 时请用装了 python-docx 的解释器单独运行上面的脚本。')

    sys.path.insert(0, os.path.join(ROOT, 'src'))
    import config
    config.check()
    print('\n全部完成。数据在 data/processed/，图在 outputs/figures/，文档在 deliverables/')


if __name__ == '__main__':
    main()
