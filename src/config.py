# -*- coding: utf-8 -*-
"""项目公共配置：所有脚本统一从这里取路径、种子、类别清单，避免各写一套导致口径漂移。

用法：
    from config import (ROOT, DATA_PROC, OUT, FIG, RANDOM_SEED,
                        CLAUSE_CATEGORIES, RISK_TYPES, FEATURE_FIELD)
"""
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DATA_RAW = os.path.join(ROOT, 'data', 'raw')
DATA_PROC = os.path.join(ROOT, 'data', 'processed')
OUTPUTS = os.path.join(ROOT, 'outputs')          # 实验产物（可重新生成）
FIG = os.path.join(OUTPUTS, 'figures')           # 图
TABLES = os.path.join(OUTPUTS, 'tables')         # 结果表 / 统计 json
PRED = os.path.join(OUTPUTS, 'predictions')      # 各方法测试集预测

DELIVERABLES = os.path.join(ROOT, 'deliverables')        # 要交给课程的材料
ASSETS = os.path.join(ROOT, 'assets')                    # 外部素材（课程模板副本）
TEMPLATES = os.path.join(ASSETS, 'templates')            # 课程模板，构建文档用
DOC_W11 = os.path.join(DELIVERABLES, '第11周-文献与技术路线')
DOC_M1 = os.path.join(DELIVERABLES, '第12周-M1-EDA')
DOC_M2 = os.path.join(DELIVERABLES, '第12周-M2-数据清洗与基线')
DOC_M3 = os.path.join(DELIVERABLES, '第13周-M3-模型设计与初步训练')
DOC_M4 = os.path.join(DELIVERABLES, '第14周-M4-对比实验')
DOC_M5 = os.path.join(DELIVERABLES, '第14周-M5-优化与失败归因')
DOC_M6 = os.path.join(DELIVERABLES, '第15周-M6-可视化与英文写作')
DOC_M7 = os.path.join(DELIVERABLES, '第16周-M7-最终材料与答辩')
DOC_PM = os.path.join(DELIVERABLES, '项目管理')

CLAUSES_CSV = os.path.join(DATA_PROC, 'clauses.csv')
CONTRACTS_JSONL = os.path.join(DATA_PROC, 'contracts.jsonl')

# 数据生成种子：改它等于换数据，必须重跑 gen_contracts → eda → split_stats → 文档
RANDOM_SEED = 20261116
# 划分参数：按合同分层
TEST_SIZE = 0.2
SPLIT_SEED = 42

# 唯一允许作为模型输入的文本字段（禁止 category/heading/doc_id/clause_no，见 PROJECT_SPEC.md §1）
FEATURE_FIELD = 'text'
LABEL_RISK = 'is_risk'

CLAUSE_CATEGORIES = [
    '标的与范围', '价款与支付', '交付与验收', '质量与保证', '违约责任',
    '保密条款', '知识产权', '争议解决', '合同变更与解除', '其他约定',
]

RISK_TYPES = [
    '付款风险', '违约风险', '保密风险', '知识产权风险', '争议解决风险',
    '范围与责任风险', '责任限制风险', '单方解除风险', '交付验收风险', '解释权风险',
]

RISK_LEVEL_NAME = {0: '无', 1: '中', 2: '高'}

# 口径数字（与 out/*.json 对账；文档引用这些，不要手抄）
EXPECTED = {
    'n_docs': 60,
    'n_clauses': 578,
    'n_risk': 193,
    'risk_ratio': 0.334,
    'train_docs': 48,
    'test_docs': 12,
    'train_clauses': 462,
    'test_clauses': 116,
}


def check(expected=None):
    """校验 clauses.csv 的规模是否与口径一致，防止改了数据但没同步文档。"""
    import pandas as pd
    exp = expected or EXPECTED
    df = pd.read_csv(CLAUSES_CSV)
    got = {
        'n_docs': df['doc_id'].nunique(),
        'n_clauses': len(df),
        'n_risk': int(df['is_risk'].sum()),
    }
    ok = all(got[k] == exp[k] for k in got)
    print('数据规模校验:', 'PASS' if ok else 'FAIL', got, '期望', {k: exp[k] for k in got})
    return ok
