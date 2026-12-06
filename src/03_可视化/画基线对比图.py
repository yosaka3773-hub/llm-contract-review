# -*- coding: utf-8 -*-
"""画 M2 第 3~4 节的基线图：指标对比、运行时间、风险识别混淆矩阵。

输入：
  outputs/tables/result_rules.json、result_tfidf.json（01/02 脚本产出）
  outputs/predictions/pred_rules.csv、pred_tfidf.csv
输出：
  outputs/figures/fig_baseline_metrics.png
  outputs/figures/fig_baseline_time.png
  outputs/figures/fig_baseline_confusion.png
说明：只统计 M2 的两个基线（规则 A / TF-IDF+LR B）；检索式 kNN 属第 13 周的对比方法，
      不放进 M2 的基线图，避免"把后续周的结果提前算成本周成果"。
"""
import os
import sys
import json

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from sklearn.metrics import confusion_matrix

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, os.path.join(ROOT, 'src', '05_模型'))
import config
import common_eval as ce

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

TAB = config.TABLES
PRED = config.PRED
FIG = config.FIG

METHODS = [('rules', 'A 规则基线', '#4C78A8'), ('tfidf', 'B TF-IDF+LR', '#F58518')]


def load_results():
    out = {}
    for key, _, _ in METHODS:
        out[key] = json.load(open(os.path.join(TAB, 'result_%s.json' % key), encoding='utf-8'))
    return out


def plot_metrics(res):
    """三个任务的指标并列柱状图（T1 macro-F1 / T2 风险 F1 / T2b 风险类型 macro-F1）。"""
    metrics = ['T1 条款类型\nmacro-F1', 'T2 风险识别\nF1', 'T2b 风险类型\nmacro-F1']
    keys = [('task1_category', 'macro_f1'), ('task2_risk', 'f1'), ('task2b_risk_type', 'macro_f1')]
    x = np.arange(len(metrics))
    w = 0.34
    fig, ax = plt.subplots(figsize=(7.2, 3.8), dpi=170)
    for i, (key, name, color) in enumerate(METHODS):
        vals = [res[key][a][b] or 0 for a, b in keys]
        bars = ax.bar(x + (i - 0.5) * w, vals, w, label=name, color=color)
        for b, v in zip(bars, vals):
            ax.text(b.get_x() + b.get_width() / 2, v + 0.012, '%.4f' % v,
                    ha='center', va='bottom', fontsize=7.8)
    ax.set_xticks(x, metrics, fontsize=9)
    ax.set_ylim(0, 1.26)
    ax.set_ylabel('指标取值')
    ax.set_title('两个基线在测试集（116 条）上的指标', fontsize=11, pad=14)
    ax.legend(fontsize=8.5, loc='upper center', ncol=2, framealpha=.95)
    ax.grid(axis='y', alpha=.25)
    fig.tight_layout()
    p = os.path.join(FIG, 'fig_baseline_metrics.png')
    fig.savefig(p)
    plt.close(fig)
    print('saved', p)


def plot_time(res):
    """运行时间对比（对数坐标也可，但两者都在 1 s 内，直接线性坐标 + 数值标注）。"""
    names = [name for _, name, _ in METHODS]
    vals = [res[k]['runtime_sec'] for k, _, _ in METHODS]
    colors = [c for _, _, c in METHODS]
    fig, ax = plt.subplots(figsize=(5.6, 3.6), dpi=170)
    bars = ax.bar(names, vals, color=colors, width=0.5)
    for b, v in zip(bars, vals):
        ax.text(b.get_x() + b.get_width() / 2, v + 0.012, '%.3f s' % v,
                ha='center', va='bottom', fontsize=9)
    ax.set_ylim(0, max(vals) * 1.3)
    ax.set_ylabel('运行时间（秒）')
    ax.set_title('基线运行时间（同机同次实测）', fontsize=10.5)
    ax.grid(axis='y', alpha=.25)
    fig.tight_layout()
    p = os.path.join(FIG, 'fig_baseline_time.png')
    fig.savefig(p)
    plt.close(fig)
    print('saved', p)


def plot_confusion():
    """风险识别混淆矩阵：规则 vs TF-IDF（测试集 116 条）。"""
    _, test = ce.load()
    fig, axes = plt.subplots(1, 2, figsize=(7.4, 3.2), dpi=170)
    for ax, (key, name, _) in zip(axes, METHODS):
        pred = pd.read_csv(os.path.join(PRED, 'pred_%s.csv' % key))
        y_pred = pred.set_index('clause_id').loc[test['clause_id'], 'pred_risk'].values
        cm = confusion_matrix(test['is_risk'].values, y_pred, labels=[0, 1])
        ax.imshow(cm, cmap='Blues')
        ax.set_title(name, fontsize=10)
        ax.set_xticks([0, 1], ['预测正常', '预测风险'], fontsize=8.5)
        ax.set_yticks([0, 1], ['真实正常', '真实风险'], fontsize=8.5)
        for i in range(2):
            for j in range(2):
                ax.text(j, i, cm[i, j], ha='center', va='center', fontsize=13,
                        color='white' if cm[i, j] > cm.max() / 2 else 'black')
    fig.suptitle('风险识别混淆矩阵（测试集 116 条）', fontsize=11)
    fig.tight_layout()
    p = os.path.join(FIG, 'fig_baseline_confusion.png')
    fig.savefig(p)
    plt.close(fig)
    print('saved', p)


def main():
    res = load_results()
    plot_metrics(res)
    plot_time(res)
    plot_confusion()


if __name__ == '__main__':
    main()
