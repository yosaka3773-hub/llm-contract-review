# -*- coding: utf-8 -*-
"""方法 B：TF-IDF + 线性模型（逻辑回归 / 线性 SVM）。

- 条款类型（10 类）：TfidfVectorizer(char_wb 2~4 gram) + LogisticRegression
- 风险识别（二分类）：同向量 + LogisticRegression(class_weight='balanced')；
  另跑一个线性 SVM 作对照（AUC 用 decision_function）
- 风险类型（11 类，含"无"）：同向量 + LogisticRegression

为什么用字符 n-gram 而不是 jieba 分词：样本只有 426 条，字符级 n-gram 不依赖词典、
对法律套话更鲁棒；同时避免分词错误引入的噪声。
"""
import os, sys
import numpy as np
import pandas as pd
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression
from sklearn.svm import LinearSVC

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce

CATS = config.CLAUSE_CATEGORIES
RISK_TYPES = config.RISK_TYPES


def build_vectorizer():
    return TfidfVectorizer(analyzer='char_wb', ngram_range=(2, 4), min_df=1,
                           sublinear_tf=True, max_features=20000)


def main():
    train, test = ce.load()
    Xtr_txt, Xte_txt = train['text'].values, test['text'].values
    vec = build_vectorizer()
    Xtr = vec.fit_transform(Xtr_txt)
    Xte = vec.transform(Xte_txt)
    print('向量维度: %d（训练 %d 条 / 测试 %d 条）' % (Xtr.shape[1], Xtr.shape[0], Xte.shape[0]))

    result = {'method': 'B TF-IDF + 线性模型'}

    # ---------- T1 条款类型 ----------
    clf1 = LogisticRegression(max_iter=2000, C=10.0, random_state=42)
    clf1.fit(Xtr, train['category'])
    pred1 = clf1.predict(Xte)
    result['task1_category'] = ce.eval_multi(test['category'], pred1, CATS)

    # ---------- T2 风险识别（LR） ----------
    clf2 = LogisticRegression(max_iter=2000, C=10.0, class_weight='balanced', random_state=42)
    clf2.fit(Xtr, train['is_risk'])
    pred2 = clf2.predict(Xte)
    prob2 = clf2.predict_proba(Xte)[:, 1]
    result['task2_risk'] = ce.eval_risk(test['is_risk'], pred2, prob2)

    # ---------- T2 对照：线性 SVM ----------
    svm = LinearSVC(C=1.0, class_weight='balanced', random_state=42)
    svm.fit(Xtr, train['is_risk'])
    pred_svm = svm.predict(Xte)
    score_svm = svm.decision_function(Xte)
    result['task2_risk_svm'] = ce.eval_risk(test['is_risk'], pred_svm, score_svm)

    # ---------- T2b 风险类型 ----------
    clf3 = LogisticRegression(max_iter=2000, C=10.0, random_state=42)
    clf3.fit(Xtr, train['risk_type'])
    pred3 = clf3.predict(Xte)
    result['task2b_risk_type'] = ce.eval_multi(test['risk_type'], pred3, ['无'] + RISK_TYPES)

    result['diag'] = {'n_features': int(Xtr.shape[1]),
                      'train_n': int(Xtr.shape[0]), 'test_n': int(Xte.shape[0])}
    ce.dump('tfidf', result)
    ce.save_pred('tfidf', test, 'pred_risk', pred2)
    ce.save_pred('tfidf_svm', test, 'pred_risk', pred_svm)
    ce.save_pred('tfidf_prob', test, 'prob_risk', np.round(prob2, 6))
    ce.save_pred('tfidf_svm_score', test, 'score_risk', np.round(score_svm, 6))

    print('=== B TF-IDF + 线性模型 ===')
    r1 = result['task1_category']
    print('T1 条款类型 macro-F1 %.4f | weighted-F1 %.4f | acc %.4f'
          % (r1['macro_f1'], r1['weighted_f1'], r1['accuracy']))
    r2 = result['task2_risk']
    print('T2 风险识别(LR)  P %.4f R %.4f F1 %.4f AUC %.4f | %s'
          % (r2['precision'], r2['recall'], r2['f1'], r2['auc'] or 0, r2['tn_fn_tp_fp']))
    r2s = result['task2_risk_svm']
    print('T2 风险识别(SVM) P %.4f R %.4f F1 %.4f AUC %.4f | %s'
          % (r2s['precision'], r2s['recall'], r2s['f1'], r2s['auc'] or 0, r2s['tn_fn_tp_fp']))
    r3 = result['task2b_risk_type']
    print('T2b 风险类型 macro-F1 %.4f | weighted-F1 %.4f' % (r3['macro_f1'], r3['weighted_f1']))


if __name__ == '__main__':
    main()
