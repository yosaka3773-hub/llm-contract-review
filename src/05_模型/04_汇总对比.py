# -*- coding: utf-8 -*-
"""汇总三种方法的结果：对比表 + 指标柱状图 + 混淆矩阵。

读取各方法写出的 result_*.json，统一成一张对比表（M4 要的"对比实验表"）。
"""
import os, sys, json
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from sklearn.metrics import confusion_matrix

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce

OUT = config.TABLES
FIG = config.FIG

METHODS = [('rules', 'A 规则基线'), ('tfidf', 'B TF-IDF+LR'), ('knn', 'C1 检索式 kNN')]


def load_results():
    rows, detail = [], {}
    for key, name in METHODS:
        p = os.path.join(OUT, 'result_%s.json' % key)
        if not os.path.exists(p):
            print('缺少', p)
            continue
        r = json.load(open(p, encoding='utf-8'))
        detail[key] = r
        rows.append({
            '方法': name,
            'T1 条款类型 macro-F1': r['task1_category']['macro_f1'],
            'T2 风险 precision': r['task2_risk']['precision'],
            'T2 风险 recall': r['task2_risk']['recall'],
            'T2 风险 F1': r['task2_risk']['f1'],
            'T2 风险 AUC': r['task2_risk']['auc'],
            'T2b 风险类型 macro-F1': r['task2b_risk_type']['macro_f1'],
        })
    return pd.DataFrame(rows), detail


def plot_bars(df):
    metrics = ['T1 条款类型 macro-F1', 'T2 风险 F1', 'T2b 风险类型 macro-F1']
    x = np.arange(len(df))
    w = 0.26
    fig, ax = plt.subplots(figsize=(7.4, 4.0), dpi=170)
    colors = ['#4C78A8', '#F58518', '#54A24B']
    for i, (m, c) in enumerate(zip(metrics, colors)):
        vals = df[m].astype(float).values
        bars = ax.bar(x + (i - 1) * w, vals, w, label=m, color=c)
        for b, v in zip(bars, vals):
            ax.text(b.get_x() + b.get_width() / 2, v + 0.01, '%.3f' % v,
                    ha='center', va='bottom', fontsize=7.5, rotation=90)
    ax.set_xticks(x, df['方法'], fontsize=9.5)
    ax.set_ylim(0, 1.12)
    ax.set_ylabel('指标取值')
    ax.set_title('三种方法在同一测试集（116 条）上的表现', fontsize=11.5)
    ax.legend(fontsize=8.5, ncol=3, loc='upper center')
    ax.grid(axis='y', alpha=.25)
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, 'fig5-1_method_compare.png'))
    plt.close(fig)


def plot_confusions(detail):
    fig, axes = plt.subplots(1, 3, figsize=(9.6, 3.2), dpi=170)
    for ax, (key, name) in zip(axes, METHODS):
        p = os.path.join(config.PRED, 'pred_%s.csv' % key)
        if not os.path.exists(p):
            continue
        pred = pd.read_csv(p)
        _, test = ce.load()
        y_true = test['is_risk'].values
        y_pred = pred['pred_risk'].values
        cm = confusion_matrix(y_true, y_pred, labels=[0, 1])
        ax.imshow(cm, cmap='Blues')
        ax.set_title(name, fontsize=10)
        ax.set_xticks([0, 1], ['正常', '风险'])
        ax.set_yticks([0, 1], ['正常', '风险'])
        ax.set_xlabel('预测', fontsize=9)
        ax.set_ylabel('真实', fontsize=9)
        for i in range(2):
            for j in range(2):
                ax.text(j, i, cm[i, j], ha='center', va='center',
                        color='white' if cm[i, j] > cm.max() / 2 else 'black', fontsize=12)
    fig.suptitle('风险识别混淆矩阵（测试集 116 条）', fontsize=11)
    fig.tight_layout()
    fig.savefig(os.path.join(FIG, 'fig5-2_confusion.png'))
    plt.close(fig)


def main():
    df, detail = load_results()
    df.to_csv(os.path.join(OUT, 'model_comparison.csv'), index=False, encoding='utf-8-sig')
    print(df.to_string(index=False))
    plot_bars(df)
    plot_confusions(detail)
    print('\n已输出 out/model_comparison.csv、out/figures/fig5-1_method_compare.png、fig5-2_confusion.png')


if __name__ == '__main__':
    main()
