# -*- coding: utf-8 -*-
"""统一预处理模块（第 12 周 M2 固化，第 13/14 周所有模型共用）。

设计目的：M2 要求"第 13 周模型设计与第 14 周对比实验使用同一数据划分与同一预处理流程"。
本文件是唯一的预处理入口，模型脚本不许自己再写一份 TfidfVectorizer。

包含两部分：
  1) 文本向量化：字符级 n-gram TF-IDF（char_wb 2~4），fit 只在训练集上做
  2) 结构特征：8 个与风险相关的浅层统计量（字数、数字/金额/比例/期限/情态/否定/标点）

函数一览（输入 → 输出）：
    build_vectorizer()                                  → TfidfVectorizer（未 fit）
    struct_features(texts)                              → ndarray (n, 8)
    build_matrix(train_texts, test_texts, use_struct)   → (Xtr, Xte, info)
    select_by_chi2(Xtr, ytr, Xte, k)                    → (Xtr_sel, Xte_sel, mask)
    make_pipeline(use_struct, select_k, ...)            → sklearn Pipeline（供交叉验证用）
    load_split()                                        → (train_df, test_df)
"""
import os
import sys
import re

import numpy as np

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce

# ---------------- 文本向量化参数（与 02_TFIDF线性.py 一致，改动须同步文档） ----------------
ANALYZER = 'char_wb'        # 按字符切、词边界处补空格：不依赖分词词典，对小样本中文更稳
NGRAM_RANGE = (2, 4)        # 2~4 字符片段：既能覆盖"违约金"这类词，也能覆盖"归甲方所有"这类短语
MIN_DF = 1                  # 样本只有 426 条，任何只出现 1 次的片段也可能是判别特征
MAX_FEATURES = 20000        # 上限，防止维度失控；实测 9752 维，未触顶
SUBLINEAR_TF = True         # 1+log(tf)：压制"本合同""双方"这类高频套话的权重


def build_vectorizer(analyzer=ANALYZER, ngram_range=NGRAM_RANGE, min_df=MIN_DF,
                     max_features=MAX_FEATURES, sublinear_tf=SUBLINEAR_TF):
    """返回未训练的 TfidfVectorizer。

    输入：无（参数即配置）
    输出：sklearn.feature_extraction.text.TfidfVectorizer 实例
    注意：fit 只能在训练集上调用，测试集只能 transform（见 build_matrix）。
    """
    from sklearn.feature_extraction.text import TfidfVectorizer
    return TfidfVectorizer(analyzer=analyzer, ngram_range=ngram_range, min_df=min_df,
                           max_features=max_features, sublinear_tf=sublinear_tf)


# ---------------- 结构特征 ----------------
# 名称与正则一一对应；每条都是"合同审查里可解释的风险线索"，不是黑箱特征
STRUCT_RULES = [
    ('log_char_len', None),                                  # 条款字数（对数）：写得含糊往往更短
    ('digit_ratio', r'[0-9０-９]'),                           # 数字占比：金额、比例、期限的载体
    ('money_kw', r'(元|万元|人民币|美元)'),                    # 金额相关词
    ('pct_kw', r'(%|％|百分比|比例|百分之)'),                  # 比例相关词
    ('period_kw', r'(工作日内|日历日|日内|个月|年度|天)'),       # 期限相关词
    ('modal_kw', r'(应当|必须|不得|有权|可以|须)'),            # 情态动词：义务/权利分配
    ('neg_kw', r'(不|未|无|免)'),                             # 否定词：免责、不承担
    ('punct_ratio', r'[，。；：、（）]'),                        # 标点密度：条款结构复杂度
]
STRUCT_NAMES = [n for n, _ in STRUCT_RULES]


def struct_features(texts):
    """把条款文本转成 8 维结构特征矩阵。

    输入：texts —— 可迭代的字符串（条款正文）
    输出：ndarray，shape = (len(texts), 8)，dtype=float64
    说明：纯统计，不含标签信息，可安全地在训练集/测试集上分别计算，无泄漏风险。
    """
    rows = []
    for t in texts:
        t = str(t)
        n = max(len(t), 1)
        chars = len(t)
        row = [np.log1p(chars)]
        for name, pat in STRUCT_RULES[1:]:
            hits = len(re.findall(pat, t))
            if name.endswith('_ratio'):
                row.append(hits / n)
            else:
                row.append(float(hits))
        rows.append(row)
    return np.asarray(rows, dtype=np.float64)


def build_matrix(train_texts, test_texts, use_struct=False, analyzer=ANALYZER,
                 ngram_range=NGRAM_RANGE):
    """在训练集上 fit 向量化器，再把训练/测试集都转成矩阵（可选拼接结构特征）。

    输入：
        train_texts —— 训练集条款正文（list/ndarray）
        test_texts  —— 测试集条款正文
        use_struct  —— True 时拼接 8 维结构特征（用训练集均值/方差做标准化）
    输出：(Xtr, Xte, info)
        Xtr / Xte —— 稀疏矩阵（scipy.sparse.csr_matrix）
        info      —— dict：n_features、结构特征名、标准化参数
    约定：标准化参数只从训练集估计，测试集只做 transform，避免统计量泄漏。
    """
    from scipy import sparse
    from sklearn.preprocessing import StandardScaler

    vec = build_vectorizer(analyzer=analyzer, ngram_range=ngram_range)
    Xtr = vec.fit_transform(train_texts)
    Xte = vec.transform(test_texts)
    info = {'n_tfidf': int(Xtr.shape[1]), 'n_features': int(Xtr.shape[1]),
            'analyzer': analyzer, 'ngram_range': list(ngram_range), 'struct': False}

    if use_struct:
        scaler = StandardScaler()
        Str = scaler.fit_transform(struct_features(train_texts))
        Ste = scaler.transform(struct_features(test_texts))
        Xtr = sparse.hstack([Xtr, sparse.csr_matrix(Str)], format='csr')
        Xte = sparse.hstack([Xte, sparse.csr_matrix(Ste)], format='csr')
        info.update({'n_features': int(Xtr.shape[1]), 'struct': True,
                     'struct_names': STRUCT_NAMES})
    return Xtr, Xte, info


def select_by_chi2(Xtr, ytr, Xte, k=3000):
    """按卡方统计量保留 top-k 特征（特征选择对照实验用）。

    输入：Xtr/ytr 训练矩阵与标签，Xte 测试矩阵，k 保留特征数
    输出：(Xtr_sel, Xte_sel, mask)
    注意：chi2 用到训练标签，因此只能在训练集上 fit，测试集只 apply（mask 复用）。
    """
    from sklearn.feature_selection import chi2, SelectKBest
    k = min(k, Xtr.shape[1])
    sel = SelectKBest(chi2, k=k).fit(Xtr, ytr)
    return sel.transform(Xtr), sel.transform(Xte), sel.get_support()


def make_pipeline(use_struct=False, select_k=0, analyzer=ANALYZER, ngram_range=NGRAM_RANGE,
                  clf=None, struct_only=False):
    """构造"向量化 + (特征选择) + 分类器"的完整 Pipeline，供交叉验证使用。

    输入：use_struct 是否拼结构特征；select_k>0 时做 chi2 选择；clf 为分类器实例
    输出：sklearn.pipeline.Pipeline（未 fit）
    为什么用 Pipeline 做交叉验证：让向量化/标准化/特征选择都只在每折的训练部分 fit，
    否则用全量数据 fit 向量化器再交叉验证，会把验证折的词表泄漏进训练。
    """
    from sklearn.feature_extraction.text import TfidfVectorizer
    from sklearn.pipeline import Pipeline, FeatureUnion
    from sklearn.preprocessing import FunctionTransformer, StandardScaler
    from sklearn.feature_selection import SelectKBest, chi2

    if clf is None:
        from sklearn.linear_model import LogisticRegression
        clf = LogisticRegression(max_iter=2000, C=10.0, random_state=42)

    if struct_only:
        steps = [('struct', FunctionTransformer(struct_features, validate=False)),
                 ('scale', StandardScaler())]
    elif use_struct:
        feats = FeatureUnion([
            ('tfidf', TfidfVectorizer(analyzer=analyzer, ngram_range=ngram_range,
                                      min_df=MIN_DF, max_features=MAX_FEATURES,
                                      sublinear_tf=SUBLINEAR_TF)),
            ('struct', Pipeline([('f', FunctionTransformer(struct_features, validate=False)),
                                 ('s', StandardScaler())])),
        ])
        steps = [('feats', feats)]
    else:
        steps = [('tfidf', TfidfVectorizer(analyzer=analyzer, ngram_range=ngram_range,
                                           min_df=MIN_DF, max_features=MAX_FEATURES,
                                           sublinear_tf=SUBLINEAR_TF))]
    if select_k:
        steps.append(('select', SelectKBest(chi2, k=select_k)))
    steps.append(('clf', clf))
    return Pipeline(steps)


def load_split():
    """读取统一的训练/测试集。

    输入：无（路径来自 config.DATA_PROC）
    输出：(train_df, test_df)，text 列已转 str
    """
    return ce.load()
