# -*- coding: utf-8 -*-
"""跨类别泛化实验：留一类别交叉验证（Leave-One-Category-Out）。

为什么做这个：按合同划分时，同一类条款的句子在各合同间反复出现（同一模板，只是金额、
天数等参数不同），模型能靠"认模板"拿到接近满分，指标不可信。把某一类条款整类留出，
训练集完全见不到这类模板，才是"遇到新类型条款"的真实考验。

对三种方法各跑 10 折，比较"同分布"与"跨类别"两个协议下的差距。
"""
import os, sys, json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression
from sklearn.metrics import f1_score, precision_score, recall_score
from sklearn.metrics.pairwise import cosine_similarity

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

OUT = config.TABLES
FIG = config.FIG
CATS = config.CLAUSE_CATEGORIES
K = 5

# 规则基线的预测函数（与 01_规则基线.py 保持一致）
from importlib import import_module
rules_mod = import_module('01_规则基线') if False else None  # 文件名以数字开头，不能直接 import


def load_all():
    train = pd.read_csv(os.path.join(config.DATA_PROC, 'train.csv'))
    test = pd.read_csv(os.path.join(config.DATA_PROC, 'test.csv'))
    df = pd.concat([train, test], ignore_index=True)
    # 跨类别实验用全量数据（578 条去重后 542 条），不限定原划分
    df = df.drop_duplicates(subset=['text'], keep='first').reset_index(drop=True)
    return df


def rule_predict(text):
    """内联规则：与 01_规则基线.py 的 RISK_RULES 等价（关键词命中即风险）。"""
    kws = ['预付合同总价款', '视甲方资金情况', '以甲方最终审计结论为准', '以业主方付款为前提',
           '上不封顶', '违约金总额以', '放弃就超出部分主张赔偿', '保密期限由双方另行协商',
           '披露的除外', '仅约束乙方一方', '由双方共同所有', '自行实施、许可他人实施',
           '归乙方所有', '提交乙方所在地仲裁', '双方认可的第三方机构', '选择权归甲方单方享有',
           '双方认为必要的事项', '以双方口头沟通为准', '随时扩大本合同的服务范围',
           '不承担任何责任', '不在保证范围内', '仅提供远程技术支持', '随时单方解除',
           '无需说明理由', '不得以任何理由解除', '以甲方通知为准', '无条件等待',
           '解释权归甲方所有', '不得提出异议', '以有利于甲方执行的条款为准', '无条件接受甲方']
    return 1 if any(k in str(text) for k in kws) else 0


def run_loco(df):
    rows = []
    for cat in CATS:
        tr = df[df['category'] != cat]
        te = df[df['category'] == cat]
        if te['is_risk'].nunique() < 2 or len(te) < 20:
            continue
        y_tr, y_te = tr['is_risk'].values, te['is_risk'].values
        rec = {'类别': cat, '测试条数': int(len(te)), '风险占比': round(float(y_te.mean()), 3)}

        # A 规则
        pred_a = np.array([rule_predict(t) for t in te['text']])
        rec['A 规则'] = round(float(f1_score(y_te, pred_a, zero_division=0)), 4)

        # B TF-IDF + LR
        vec = TfidfVectorizer(analyzer='char_wb', ngram_range=(2, 4), min_df=1, sublinear_tf=True)
        Xtr, Xte = vec.fit_transform(tr['text'].values), vec.transform(te['text'].values)
        lr = LogisticRegression(max_iter=2000, C=10.0, class_weight='balanced', random_state=42)
        lr.fit(Xtr, y_tr)
        rec['B TF-IDF+LR'] = round(float(f1_score(y_te, lr.predict(Xte), zero_division=0)), 4)

        # C1 检索式 kNN
        sim = cosine_similarity(Xte, Xtr)
        idx = np.argsort(-sim, axis=1)[:, :K]
        pred_c = []
        for i in range(sim.shape[0]):
            vals = y_tr[idx[i]]
            uniq, cnt = np.unique(vals, return_counts=True)
            pred_c.append(uniq[np.argmax(cnt)])
        rec['C1 检索式 kNN'] = round(float(f1_score(y_te, np.array(pred_c), zero_division=0)), 4)

        rows.append(rec)
        print('  留出 %-12s 测试 %3d 条 | 规则 %.3f | TFIDF %.3f | kNN %.3f'
              % (cat, len(te), rec['A 规则'], rec['B TF-IDF+LR'], rec['C1 检索式 kNN']))
    return pd.DataFrame(rows)


def plot_heat(df):
    cols = ['A 规则', 'B TF-IDF+LR', 'C1 检索式 kNN']
    mat = df[cols].values
    fig, ax = plt.subplots(figsize=(5.6, 5.0), dpi=170)
    im = ax.imshow(mat, cmap='RdYlGn', vmin=0, vmax=1, aspect='auto')
    ax.set_xticks(range(len(cols)), cols, fontsize=9)
    ax.set_yticks(range(len(df)), df['类别'], fontsize=8.5)
    ax.set_title('留一类别交叉验证：各类别上的风险识别 F1', fontsize=11)
    for i in range(mat.shape[0]):
        for j in range(mat.shape[1]):
            ax.text(j, i, '%.3f' % mat[i, j], ha='center', va='center',
                    color='black' if mat[i, j] > 0.5 else 'white', fontsize=8)
    fig.colorbar(im, ax=ax, fraction=0.04, pad=0.03)
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, 'fig5-3_loco_heatmap.png'))
    plt.close(fig)


def main():
    df = load_all()
    print('跨类别实验数据：%d 条（去重后），%d 类条款' % (len(df), df['category'].nunique()))
    res = run_loco(df)
    res.to_csv(os.path.join(OUT, 'generalization.csv'), index=False, encoding='utf-8-sig')
    cols = ['A 规则', 'B TF-IDF+LR', 'C1 检索式 kNN']
    summary = {c: round(float(res[c].mean()), 4) for c in cols}
    summary['macro_min'] = {c: round(float(res[c].min()), 4) for c in cols}
    json.dump(summary, open(os.path.join(OUT, 'generalization_summary.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)
    plot_heat(res)
    print('\n平均 F1：', summary)
    print('已输出 out/generalization.csv、generalization_summary.json、figures/fig5-3_loco_heatmap.png')


if __name__ == '__main__':
    main()
