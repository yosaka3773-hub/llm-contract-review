# -*- coding: utf-8 -*-
"""模型评测的公共部分：读数据、算指标、保存预测。

三个方法（规则 / TF-IDF 线性 / 检索式 kNN）都调用这里，保证"同一测试集 + 同一指标定义"。
"""
import os, sys, json
import numpy as np
import pandas as pd
from sklearn.metrics import (accuracy_score, precision_score, recall_score,
                             f1_score, roc_auc_score, confusion_matrix)

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

TRAIN = os.path.join(config.DATA_PROC, 'train.csv')
TEST = os.path.join(config.DATA_PROC, 'test.csv')


def load():
    train = pd.read_csv(TRAIN)
    test = pd.read_csv(TEST)
    for d in (train, test):
        d['text'] = d['text'].astype(str)
    return train, test


def dev_split(train, test_size=0.2, seed=42):
    """从训练集中再切一份"训练/验证"（dev）划分，供第 13 周的训练曲线使用。

    输入：train —— 训练集 DataFrame（426 条）；test_size 验证比例；seed 随机种子
    输出：(idx_fit, idx_dev) —— 两个行号数组
    为什么要有它：训练/验证曲线不能拿测试集当验证集（那等于用测试集调参）。
        三个候选模型（07/08/09 脚本）共用这一份划分，保证曲线横向可比；
        最终指标一律用"全训练集重训 + 测试集评一次"的协议（见各脚本主函数）。
    """
    from sklearn.model_selection import train_test_split
    idx = np.arange(len(train))
    a, b = train_test_split(idx, test_size=test_size, stratify=train['is_risk'].values,
                            random_state=seed)
    return np.sort(a), np.sort(b)


def eval_risk(y_true, y_pred, y_score=None):
    """风险识别（正类=1）四项指标。y_score 为空时 AUC 记 None。"""
    out = {
        'accuracy': round(float(accuracy_score(y_true, y_pred)), 4),
        'precision': round(float(precision_score(y_true, y_pred, zero_division=0)), 4),
        'recall': round(float(recall_score(y_true, y_pred, zero_division=0)), 4),
        'f1': round(float(f1_score(y_true, y_pred, zero_division=0)), 4),
        'auc': None,
        'tn_fn_tp_fp': None,
    }
    if y_score is not None:
        try:
            out['auc'] = round(float(roc_auc_score(y_true, y_score)), 4)
        except Exception:
            out['auc'] = None
    cm = confusion_matrix(y_true, y_pred, labels=[0, 1])
    out['tn_fn_tp_fp'] = {'tn': int(cm[0, 0]), 'fp': int(cm[0, 1]),
                          'fn': int(cm[1, 0]), 'tp': int(cm[1, 1])}
    return out


def eval_multi(y_true, y_pred, labels):
    return {
        'macro_f1': round(float(f1_score(y_true, y_pred, average='macro', labels=labels, zero_division=0)), 4),
        'weighted_f1': round(float(f1_score(y_true, y_pred, average='weighted', labels=labels, zero_division=0)), 4),
        'accuracy': round(float(accuracy_score(y_true, y_pred)), 4),
    }


def save_pred(name, test, col_name, values, out_dir=None):
    """保存测试集预测，供汇总脚本统一算指标（避免每个方法各算一套）。"""
    out_dir = out_dir or config.PRED
    df = pd.DataFrame({'clause_id': test['clause_id'].values, col_name: values})
    path = os.path.join(out_dir, 'pred_%s.csv' % name)
    df.to_csv(path, index=False, encoding='utf-8-sig')
    return path


def env_info():
    """运行环境（Python / 依赖版本 / 平台），写进 result json 供报告引用。

    输入：无
    输出：dict —— python、platform、deps（pandas/numpy/scikit-learn/scipy/matplotlib）
    用途：M2 基线表要求记录运行环境；由脚本自动读取，避免手抄过期版本号。
    """
    import platform
    import importlib.metadata as md
    deps = {}
    for p in ('pandas', 'numpy', 'scikit-learn', 'scipy', 'matplotlib'):
        try:
            deps[p] = md.version(p)
        except Exception:
            deps[p] = None
    return {'python': sys.version.split()[0], 'platform': platform.platform(), 'deps': deps}


def dump(name, payload, out_dir=None):
    out_dir = out_dir or config.TABLES
    path = os.path.join(out_dir, 'result_%s.json' % name)
    json.dump(payload, open(path, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    return path
