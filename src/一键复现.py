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
    # ---- 第 13 周 M3：模型设计与初步训练（预实验 → 三个候选 → 汇总 → 图）----
    ('M3 预实验选型', 'src/05_模型/06_预实验选型.py', []),
    ('M3-1 SGD 线性迭代', 'src/05_模型/07_线性SGD迭代.py', []),
    ('M3-2 MLP 浅层网络', 'src/05_模型/08_MLP浅层网络.py', []),
    ('M3-3 大模型提示词', 'src/05_模型/09_大模型提示词.py', []),   # 需要 DEEPSEEK_API_KEY
    ('M3 结果汇总', 'src/05_模型/10_汇总M3.py', []),
    ('M3 训练曲线图', 'src/03_可视化/画M3训练曲线.py', []),
    # ---- 第 14 周 M4/M5：对比实验（含 LOCO）→ 优化与失败归因 → 图 ----
    ('M4 对比实验', 'src/05_模型/11_M4对比实验.py', []),     # 含大模型 LOCO，需要密钥
    ('M5 优化与失败归因', 'src/05_模型/12_M5优化实验.py', []),  # 提示词 v4/阈值/融合/数值审计，需要密钥
    ('M4/M5 图表', 'src/03_可视化/画M4M5图.py', []),
]

# 生成 PPT 的步骤需要 python-pptx；打包 M7 需要 docx+pptx
NEEDS_PPTX = {'src/04_文档/生成答辩PPT.py', 'src/04_文档/生成M7材料.py'}

# 需要外部服务（大模型 API）的步骤：缺密钥时跳过并提示，不阻塞其他步骤
NEEDS_KEY = {'src/05_模型/09_大模型提示词.py',
             'src/05_模型/11_M4对比实验.py', 'src/05_模型/12_M5优化实验.py'}

# 文档（需要 python-docx；缺失时跳过并提示）
DOC_STEPS = [
    ('第11周文档', 'src/04_文档/生成第11周文档.py', []),
    ('M1-EDA 文档', 'src/04_文档/生成M1文档.py', []),
    ('M2 文档', 'src/04_文档/生成M2文档.py', []),
    ('M3 文档', 'src/04_文档/生成M3文档.py', []),
    ('M4 文档', 'src/04_文档/生成M4文档.py', []),
    ('M5 文档', 'src/04_文档/生成M5文档.py', []),
    ('M6 文档', 'src/04_文档/生成M6文档.py', []),
    ('报告初稿(M6)', 'src/04_文档/生成报告.py', []),
    ('答辩 PPT', 'src/04_文档/生成答辩PPT.py', []),
    ('报告定稿(M7)', 'src/04_文档/生成报告.py',
     ['deliverables/第16周-M7-最终材料与答辩/计算机2641-261103670106-余林波-综合实践项目报告.docx']),
    ('M7 材料打包', 'src/04_文档/生成M7材料.py', []),
]

OPTIONAL = [('导出 PDF（需 Word）', 'src/04_文档/导出PDF.py', [])]


def has_docx():
    """检查当前解释器是否安装了 python-docx。"""
    r = subprocess.run([PY, '-c', 'import docx'], capture_output=True)
    return r.returncode == 0


def has_pptx():
    """检查当前解释器是否安装了 python-pptx。"""
    r = subprocess.run([PY, '-c', 'import pptx'], capture_output=True)
    return r.returncode == 0


def has_key():
    """检查大模型 API 密钥是否就绪（环境变量或 keys.local.json）。"""
    if os.environ.get('DEEPSEEK_API_KEY', '').strip():
        return True
    return os.path.exists(os.path.join(ROOT, 'keys.local.json'))


def run_group(steps):
    for name, script, args in steps:
        if script in NEEDS_KEY and not has_key():
            print('\n[跳过] %s：未找到大模型密钥（DEEPSEEK_API_KEY 或 keys.local.json）' % script)
            continue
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
