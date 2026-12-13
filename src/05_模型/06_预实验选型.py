# -*- coding: utf-8 -*-
"""M3 预实验：候选模型的快速选型对照（第 13 周，模型配置表的依据）。

为什么单独有这个脚本：
    M3 要求"模型配置须说明设定依据（教材 / 文献 / 预实验）"。本周候选模型不是凭感觉挑的，
    而是先把 5 个常用文本分类器放在同一划分、同一特征（preprocess.build_vectorizer）、
    同一指标（common_eval）下跑一遍，用实测分数决定"哪些进候选、哪些淘汰"。

5 个对照（全部沿用 M2 的 S1 字符 TF-IDF(2~4) + 5 折 CV，测试集只评一次）：
    LR      逻辑回归（= M2 方法 B，作为参照线）
    SVM     线性 SVM（合页损失）
    DT      决策树（max_depth=8）
    RF      随机森林（100 棵树）
    CNB     朴素贝叶斯（ComplementNB，补集平滑）

输入：
    data/processed/train.csv（426 条）、data/processed/test.csv（116 条）
输出：
    outputs/tables/m3_prescreen.csv   选型对照表（表 2-2 的数据来源）
    outputs/tables/m3_prescreen.json  同上 + 环境 + 耗时明细

用法：
    python src/05_模型/06_预实验选型.py
"""
import os
import sys
import time
import json

import numpy as np

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce
from preprocess import build_vectorizer, make_pipeline   # 统一预处理入口（与 M2 一致）

CATS = config.CLAUSE_CATEGORIES
T2B_LABELS = ['无'] + config.RISK_TYPES
N_FOLDS = 5


def make_clf(name, seed=42):
    """按名称返回分类器实例。

    输入：name —— 'LR' / 'SVM' / 'DT' / 'RF' / 'CNB'
    输出：sklearn 分类器（未 fit）
    说明：参数都取"小样本下的安全默认值"，不针对测试集调参；
          唯一的例外是 LR 沿用 M2 已定的 C=10（M2 里由训练集 5 折 CV 选出的）。
    """
    from sklearn.linear_model import LogisticRegression
    from sklearn.svm import LinearSVC
    from sklearn.tree import DecisionTreeClassifier
    from sklearn.ensemble import RandomForestClassifier
    from sklearn.naive_bayes import ComplementNB

    if name == 'LR':
        return LogisticRegression(max_iter=2000, C=10.0, class_weight='balanced', random_state=seed)
    if name == 'SVM':
        return LinearSVC(C=1.0, class_weight='balanced', random_state=seed)
    if name == 'DT':
        return DecisionTreeClassifier(max_depth=8, class_weight='balanced', random_state=seed)
    if name == 'RF':
        return RandomForestClassifier(n_estimators=100, min_samples_leaf=1,
                                      class_weight='balanced', random_state=seed, n_jobs=-1)
    if name == 'CNB':
        return ComplementNB(alpha=1.0)
    raise ValueError('unknown clf: %s' % name)


def score_of(clf, X):
    """取出可用于 AUC 的连续分数（概率或 decision_function）。

    输入：已 fit 的分类器 + 特征矩阵
    输出：1 维 ndarray（越大越可能是风险）
    """
    if hasattr(clf, 'predict_proba'):
        return clf.predict_proba(X)[:, 1]
    return clf.decision_function(X)


def evaluate(name, train, test, seed=42):
    """单个分类器：训练集 5 折 CV（out-of-fold）+ 测试集一次评测。

    输入：name 分类器名；train/test 为 DataFrame
    输出：dict —— CV 与测试集指标、耗时
    说明：CV 用 sklearn 的 cross_val_predict（折内重新 fit 向量化器，避免词表泄漏，
          与 M2 的 make_pipeline 口径一致）。
    """
    from sklearn.model_selection import StratifiedKFold, cross_val_predict
    from sklearn.metrics import f1_score

    Xtr_txt = train['text'].values
    y_risk = train['is_risk'].values
    y_cat = train['category'].values
    cv = StratifiedKFold(n_splits=N_FOLDS, shuffle=True, random_state=seed)

    t0 = time.perf_counter()
    pipe_r = make_pipeline(clf=make_clf(name, seed))
    oof_r = cross_val_predict(pipe_r, Xtr_txt, y_risk, cv=cv, method='predict')
    t_cv_r = time.perf_counter() - t0

    pipe_c = make_pipeline(clf=make_clf(name, seed))
    oof_c = cross_val_predict(pipe_c, Xtr_txt, y_cat, cv=cv, method='predict')
    cv_f1 = float(f1_score(y_risk, oof_r, zero_division=0))
    cv_macro = float(f1_score(y_cat, oof_c, average='macro', zero_division=0))

    # 测试集：只在训练集 fit 向量化器
    vec = build_vectorizer()
    Xtr = vec.fit_transform(Xtr_txt)
    Xte = vec.transform(test['text'].values)
    t0 = time.perf_counter()
    clf_c = make_clf(name, seed).fit(Xtr, y_cat)
    clf_r = make_clf(name, seed).fit(Xtr, y_risk)
    t_fit = time.perf_counter() - t0
    pred_c = clf_c.predict(Xte)
    pred_r = clf_r.predict(Xte)
    score_r = score_of(clf_r, Xte)

    res = {
        'clf': name,
        'cv_t1_macro_f1': round(cv_macro, 4),
        'cv_t2_f1': round(cv_f1, 4),
        'test_t1_macro_f1': ce.eval_multi(test['category'], pred_c, CATS)['macro_f1'],
        'test_t2': ce.eval_risk(test['is_risk'], pred_r, score_r),
        'cv_sec': round(t_cv_r, 3),
        'fit_sec': round(t_fit, 3),
        'n_features': int(Xtr.shape[1]),
    }
    print('[%s] CV T1 %.4f / T2 %.4f | 测试 T1 %.4f / T2 F1 %.4f AUC %.4f | fit %.3fs'
          % (name, res['cv_t1_macro_f1'], res['cv_t2_f1'], res['test_t1_macro_f1'],
             res['test_t2']['f1'], res['test_t2']['auc'] or 0, res['fit_sec']))
    return res


def main():
    t0 = time.perf_counter()
    train, test = ce.load()
    print('训练 %d 条 / 测试 %d 条；特征：字符 TF-IDF(char_wb 2~4)' % (len(train), len(test)))
    rows = [evaluate(n, train, test) for n in ('LR', 'SVM', 'DT', 'RF', 'CNB')]

    # 列表落盘：csv 供文档表格、json 供程序读取（含环境）
    csv_path = os.path.join(config.TABLES, 'm3_prescreen.csv')
    with open(csv_path, 'w', encoding='utf-8-sig', newline='') as f:
        import csv as _csv
        w = _csv.writer(f)
        w.writerow(['分类器', 'T1 CV macro-F1', 'T2 CV F1', 'T1 测试 macro-F1',
                    'T2 测试 P', 'T2 测试 R', 'T2 测试 F1', 'T2 测试 AUC', 'fit 耗时 s'])
        for r in rows:
            w.writerow([r['clf'], r['cv_t1_macro_f1'], r['cv_t2_f1'], r['test_t1_macro_f1'],
                        r['test_t2']['precision'], r['test_t2']['recall'], r['test_t2']['f1'],
                        r['test_t2']['auc'], r['fit_sec']])

    payload = {'method': 'M3 预实验：5 个分类器选型对照', 'rows': rows,
               'n_train': int(len(train)), 'n_test': int(len(test)),
               'n_folds': N_FOLDS, 'env': ce.env_info(), 'seed': config.SPLIT_SEED,
               'total_sec': round(time.perf_counter() - t0, 3)}
    json_path = os.path.join(config.TABLES, 'm3_prescreen.json')
    json.dump(payload, open(json_path, 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('已写出 %s / %s（总耗时 %.1f s）' % (csv_path, json_path, payload['total_sec']))


if __name__ == '__main__':
    main()
