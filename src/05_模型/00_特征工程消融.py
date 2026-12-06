# -*- coding: utf-8 -*-
"""特征工程对照实验（M2 第 2 节的数据来源）。

回答三个问题，每个问题一组对照，全部在**同一划分**（训练 426 / 测试 116）上做：
  Q1 字符 n-gram 用什么粒度？       char_wb 2~4（现行） vs char 1~3
  Q2 要不要加结构特征？             TF-IDF vs TF-IDF + 8 维结构特征 vs 只用结构特征
  Q3 要不要做特征选择？             TF-IDF(9752 维) vs chi2 保留 top-3000

评估方式：
  - 5 折分层交叉验证（只用训练集，向量化/标准化/选择都在每折内部 fit）→ 用来选方案
  - 固定测试集 116 条 → 只报最终一次，避免"拿测试集挑参数"

输出：
  outputs/tables/feature_ablation.csv   每组方案的 CV 与测试集指标
  outputs/tables/feature_stats.json     结构特征清单、维度、chi2 top 片段
  outputs/figures/fig_feature_ablation.png
"""
import os
import sys
import json

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from sklearn.linear_model import LogisticRegression
from sklearn.model_selection import StratifiedKFold, cross_val_score

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce
import preprocess as pp

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

OUT = config.TABLES
FIG = config.FIG
SEED = 42
CV = StratifiedKFold(n_splits=5, shuffle=True, random_state=SEED)

# 方案名 → (use_struct, select_k, analyzer, ngram_range, struct_only)
CONFIGS = [
    ('S1 字符 TF-IDF(2~4)', dict()),
    ('S2 TF-IDF + 结构特征', dict(use_struct=True)),
    ('S3 TF-IDF + chi2(3000)', dict(select_k=3000)),
    ('S4 只用结构特征(8 维)', dict(struct_only=True)),
    ('S5 字符 TF-IDF(1~3)', dict(analyzer='char', ngram_range=(1, 3))),
]


def cv_score(pipe, texts, y):
    """5 折交叉验证的平均分与标准差。输入：未 fit 的 Pipeline、文本、标签。"""
    s = cross_val_score(pipe, texts, y, cv=CV, scoring='f1_macro', n_jobs=1)
    return float(np.mean(s)), float(np.std(s))


def eval_config(name, kw, train, test):
    """跑一个特征方案：CV（训练集 5 折）+ 测试集一次性评估。返回一行结果。"""
    clf1 = LogisticRegression(max_iter=2000, C=10.0, random_state=SEED)
    clf2 = LogisticRegression(max_iter=2000, C=10.0, class_weight='balanced', random_state=SEED)

    # ---- T1 条款类型（10 类）----
    pipe1 = pp.make_pipeline(clf=clf1, **kw)
    cv1 = cv_score(pipe1, train['text'].values, train['category'].values)
    pipe1.fit(train['text'].values, train['category'].values)
    pred1 = pipe1.predict(test['text'].values)
    t1 = ce.eval_multi(test['category'], pred1, config.CLAUSE_CATEGORIES)

    # ---- T2 风险识别（二分类）----
    pipe2 = pp.make_pipeline(clf=clf2, **kw)
    cv2 = cv_score(pipe2, train['text'].values, train['is_risk'].values)
    pipe2.fit(train['text'].values, train['is_risk'].values)
    pred2 = pipe2.predict(test['text'].values)
    prob2 = pipe2.predict_proba(test['text'].values)[:, 1]
    t2 = ce.eval_risk(test['is_risk'], pred2, prob2)

    # 维度：用同一方案在训练集上 fit 一次，报告最终特征数
    if kw.get('struct_only'):
        dim = len(pp.STRUCT_NAMES)
    else:
        if kw.get('use_struct'):
            Xtr, _, info = pp.build_matrix(train['text'].values, test['text'].values, use_struct=True)
            dim = info['n_features']
        else:
            Xtr, _, info = pp.build_matrix(train['text'].values, test['text'].values,
                                           analyzer=kw.get('analyzer', pp.ANALYZER),
                                           ngram_range=kw.get('ngram_range', pp.NGRAM_RANGE))
            dim = info['n_features']
        if kw.get('select_k'):
            dim = min(kw['select_k'], dim)

    print('  %-24s dim=%-6d T1 CV %.4f±%.4f / test %.4f | T2 CV %.4f±%.4f / test F1 %.4f'
          % (name, dim, cv1[0], cv1[1], t1['macro_f1'], cv2[0], cv2[1], t2['f1']))
    return {
        '方案': name, '维度': dim,
        'T1_CV_macroF1': round(cv1[0], 4), 'T1_CV_std': round(cv1[1], 4),
        'T1_test_macroF1': t1['macro_f1'],
        'T2_CV_F1': round(cv2[0], 4), 'T2_CV_std': round(cv2[1], 4),
        'T2_test_F1': t2['f1'], 'T2_test_AUC': t2['auc'],
    }


def chi2_top_terms(train, k=15):
    """取 chi2 分数最高的字符片段（可解释性检查）：风险 vs 正常。

    用二值词频（是否出现）而不是 tf-idf：chi2 看的是“出现/不出现”与标签的关联，
    tf-idf 的权重缩放会把分数压得很小，不好看出到底哪些片段最像风险信号。
    """
    from sklearn.feature_extraction.text import CountVectorizer
    from sklearn.feature_selection import chi2
    vec = CountVectorizer(analyzer='char_wb', ngram_range=(2, 4), min_df=2, binary=True)
    X = vec.fit_transform(train['text'].values)
    score, _ = chi2(X, train['is_risk'].values)
    names = np.array(vec.get_feature_names_out())
    idx = np.argsort(-score)[:k]
    return [{'片段': str(names[i]), 'chi2': round(float(score[i]), 2)} for i in idx]


def plot(df):
    """画两组指标对比：T1 macro-F1 与 T2 F1，含 CV 误差棒。"""
    x = np.arange(len(df))
    w = 0.36
    fig, ax = plt.subplots(figsize=(8.2, 4.2), dpi=170)
    b1 = ax.bar(x - w / 2, df['T1_test_macroF1'], w, label='T1 条款类型 macro-F1（测试集）',
                color='#4C78A8')
    b2 = ax.bar(x + w / 2, df['T2_test_F1'], w, label='T2 风险识别 F1（测试集）', color='#F58518')
    ax.errorbar(x - w / 2, df['T1_CV_macroF1'], yerr=df['T1_CV_std'], fmt='none',
                ecolor='#22384F', capsize=3, lw=1)
    ax.errorbar(x + w / 2, df['T2_CV_F1'], yerr=df['T2_CV_std'], fmt='none',
                ecolor='#7A4100', capsize=3, lw=1)
    for bars in (b1, b2):
        for b in bars:
            ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.012,
                    '%.3f' % b.get_height(), ha='center', va='bottom', fontsize=7)
    ax.set_xticks(x, [s.replace(' ', '\n', 1) for s in df['方案']], fontsize=8)
    ax.set_ylim(0, 1.32)
    ax.set_ylabel('指标取值')
    ax.set_title('特征方案对照（误差棒 = 训练集 5 折交叉验证标准差）', fontsize=11, pad=16)
    ax.legend(fontsize=8, loc='upper center', ncol=2, framealpha=.95)
    ax.grid(axis='y', alpha=.25)
    fig.text(0.01, 0.01, '注：测试集 116 条只用于最终评估，选择方案依据训练集 5 折 CV。', fontsize=7.5)
    fig.tight_layout(rect=(0, 0.03, 1, 1))
    fig.savefig(os.path.join(FIG, 'fig_feature_ablation.png'))
    plt.close(fig)


def main():
    train, test = pp.load_split()
    print('=== 特征工程对照（训练 %d / 测试 %d）===' % (len(train), len(test)))
    rows = [eval_config(name, kw, train, test) for name, kw in CONFIGS]
    df = pd.DataFrame(rows)
    df.to_csv(os.path.join(OUT, 'feature_ablation.csv'), index=False, encoding='utf-8-sig')

    stats = {
        'n_train': int(len(train)), 'n_test': int(len(test)),
        'vectorizer': {'analyzer': pp.ANALYZER, 'ngram_range': list(pp.NGRAM_RANGE),
                       'min_df': pp.MIN_DF, 'max_features': pp.MAX_FEATURES,
                       'sublinear_tf': pp.SUBLINEAR_TF},
        'struct_names': pp.STRUCT_NAMES,
        'n_tfidf': int(pp.build_vectorizer().fit(train['text'].values).transform(train['text'].values).shape[1]),
        'chi2_top_risk_terms': chi2_top_terms(train),
        'best_by_cv': df.sort_values(['T1_CV_macroF1', 'T2_CV_F1'], ascending=False).iloc[0]['方案'],
    }
    json.dump(stats, open(os.path.join(OUT, 'feature_stats.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)
    plot(df)
    print('\n已输出 feature_ablation.csv、feature_stats.json、fig_feature_ablation.png')
    print(df.to_string(index=False))


if __name__ == '__main__':
    main()
