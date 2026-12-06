# -*- coding: utf-8 -*-
"""方法 C1：检索式审核（TF-IDF 余弦 + k 近邻投票）。

思路：不做参数学习，直接检索训练集中最相似的 k 条条款，用邻居标签投票。
这是 RAG 的"检索环节"最小实现——真实的大模型方案会在此基础上再让模型生成判定理由，
本方法用来回答"只靠检索、不靠生成，能做到什么程度"。
"""
import os, sys, time
import numpy as np
import pandas as pd
from sklearn.metrics.pairwise import cosine_similarity

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce
from preprocess import build_vectorizer   # 统一预处理入口（与 02_TFIDF线性.py 共用）

CATS = config.CLAUSE_CATEGORIES
RISK_TYPES = config.RISK_TYPES
K = 5


def knn_predict(vec, Xtr, ytr, Xte, k=K):
    """返回 (预测标签数组, 正类得分数组)；得分 = 邻居中正类占比。"""
    sim = cosine_similarity(Xte, Xtr)                 # (n_test, n_train)
    idx = np.argsort(-sim, axis=1)[:, :k]
    preds, scores = [], []
    for i in range(sim.shape[0]):
        neigh = idx[i]
        vals = ytr[neigh]
        uniq, cnt = np.unique(vals, return_counts=True)
        preds.append(uniq[np.argmax(cnt)])
        scores.append(float(np.mean(vals == 1)) if (vals == 1).any() or True else 0.0)
    return np.array(preds), np.array(scores)


def main():
    t0 = time.perf_counter()
    train, test = ce.load()
    vec = build_vectorizer()
    Xtr = vec.fit_transform(train['text'].values)
    Xte = vec.transform(test['text'].values)

    result = {'method': 'C1 检索式 kNN', 'k': K, 'n_features': int(Xtr.shape[1])}

    # T1 条款类型
    pred1, _ = knn_predict(vec, Xtr, train['category'].values, Xte)
    result['task1_category'] = ce.eval_multi(test['category'], pred1, CATS)

    # T2 风险识别
    pred2, score2 = knn_predict(vec, Xtr, train['is_risk'].values, Xte)
    result['task2_risk'] = ce.eval_risk(test['is_risk'], pred2, score2)

    # T2b 风险类型
    pred3, _ = knn_predict(vec, Xtr, train['risk_type'].values, Xte)
    result['task2b_risk_type'] = ce.eval_multi(test['risk_type'], pred3, ['无'] + RISK_TYPES)

    ce.dump('knn', result)
    ce.save_pred('knn', test, 'pred_risk', pred2)
    ce.save_pred('knn_prob', test, 'prob_risk', np.round(score2, 6))

    # 运行时间与环境：与 01/02 统一记录方式（M2 基线表）
    result['runtime_sec'] = round(time.perf_counter() - t0, 3)
    result['env'] = ce.env_info()
    result['seed'] = config.SPLIT_SEED
    ce.dump('knn', result)

    r1, r2, r3 = result['task1_category'], result['task2_risk'], result['task2b_risk_type']
    print('=== C1 检索式 kNN (k=%d) ===' % K)
    print('T1 条款类型 macro-F1 %.4f | acc %.4f' % (r1['macro_f1'], r1['accuracy']))
    print('T2 风险识别 P %.4f R %.4f F1 %.4f AUC %.4f | %s'
          % (r2['precision'], r2['recall'], r2['f1'], r2['auc'], r2['tn_fn_tp_fp']))
    print('T2b 风险类型 macro-F1 %.4f' % r3['macro_f1'])
    print('运行时间：%.3f s（含向量化、相似度矩阵与投票）' % result['runtime_sec'])


if __name__ == '__main__':
    main()
