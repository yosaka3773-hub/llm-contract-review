# -*- coding: utf-8 -*-
"""画 M3 第 4 节的训练曲线与耗时图（4 张）。

输入：
  outputs/tables/result_m3_sgd.json / result_m3_mlp.json / result_m3_llm.json
  outputs/tables/m3_comparison.csv
输出：
  outputs/figures/fig_m3_loss.png          训练/验证损失曲线（两个可迭代训练的候选）
  outputs/figures/fig_m3_metric_epoch.png  验证集 T2 F1 / AUC 随 epoch 变化
  outputs/figures/fig_m3_prompt.png        提示词版本迭代（左）与三候选 vs 基线（右）
  outputs/figures/fig_m3_cost.png          运行时间与单条推理延迟（含"显存 0"说明）

说明：
  1) 大模型（候选三）没有损失曲线——它不做梯度更新，它的"迭代"是提示词版本，画在 fig_m3_prompt 左图。
  2) 损失可能被舍入到 0（MLP 后期概率饱和），画对数轴前统一截到 1e-6，避免 log(0) 报警告。
"""
import os
import sys
import json

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

TAB = config.TABLES
FIG = config.FIG
FLOOR = 1e-6                      # 对数轴下限：损失被舍入成 0 时用它兜底
COL = {'sgd': '#4C78A8', 'mlp': '#F58518', 'llm': '#54A24B'}


def load():
    """读三个候选的 result json（缺文件时直接报错，防止画出空图）。"""
    out = {}
    for k in ('m3_sgd', 'm3_mlp', 'm3_llm'):
        p = os.path.join(TAB, 'result_%s.json' % k)
        out[k] = json.load(open(p, encoding='utf-8'))
    return out


def plot_loss(res):
    """图 4-1：训练/验证损失随 epoch 变化（左 SGD、右 MLP，对数纵轴）。"""
    fig, axes = plt.subplots(1, 2, figsize=(9.6, 3.9), dpi=170)
    for ax, key, title in zip(axes, ('m3_sgd', 'm3_mlp'),
                              ('候选一：SGD 线性（cross-entropy, lr=%.2f）' % res['m3_sgd']['config']['eta0'],
                               '候选二：MLP 128-64（cross-entropy, Adam 1e-3）')):
        h = pd.DataFrame(res[key]['history'])
        y1 = np.maximum(h['train_loss'].values, FLOOR)
        y2 = np.maximum(h['val_loss'].values, FLOOR)
        ax.semilogy(h['epoch'], y1, 'o-', ms=3, lw=1.4, color=COL[key.split('_')[1]], label='训练损失')
        ax.semilogy(h['epoch'], y2, 's--', ms=3, lw=1.4, color='#C44E52', label='验证损失')
        ax.set_title(title, fontsize=9.5)
        ax.set_xlabel('epoch（完整遍历训练集一次）', fontsize=9)
        ax.set_ylabel('对数损失（log 尺度）', fontsize=9)
        ax.grid(alpha=0.3, which='both')
        ax.legend(fontsize=8.5)
    fig.tight_layout()
    p = os.path.join(FIG, 'fig_m3_loss.png')
    fig.savefig(p, bbox_inches='tight')
    plt.close(fig)
    return p


def plot_metric_epoch(res):
    """图 4-2：验证集 T2 F1 / T2 AUC 随 epoch 变化（两个候选叠在同一坐标里比）。"""
    fig, axes = plt.subplots(1, 2, figsize=(9.6, 3.7), dpi=170)
    for ax, ycol, ylab in zip(axes, ('val_f1', 'val_auc'),
                              ('验证集 T2 风险 F1', '验证集 T2 风险 AUC')):
        for key, name in (('m3_sgd', '候选一 SGD 线性'), ('m3_mlp', '候选二 MLP 128-64')):
            h = pd.DataFrame(res[key]['history'])
            ax.plot(h['epoch'], h[ycol], 'o-', ms=3, lw=1.4, color=COL[key.split('_')[1]], label=name)
        ax.set_xlabel('epoch', fontsize=9)
        ax.set_ylabel(ylab, fontsize=9)
        ax.grid(alpha=0.3)
        ax.legend(fontsize=8.5, loc='lower right')
        if ycol == 'val_auc':
            ax.set_ylim(0.95, 1.005)
        else:
            lo = min(float(pd.DataFrame(res[k]['history'])[ycol].min())
                     for k in ('m3_sgd', 'm3_mlp'))
            ax.set_ylim(max(0.0, lo - 0.05), 1.03)
    fig.tight_layout()
    p = os.path.join(FIG, 'fig_m3_metric_epoch.png')
    fig.savefig(p, bbox_inches='tight')
    plt.close(fig)
    return p


def plot_prompt_and_compare(res):
    """图 4-3：左=提示词三版本在验证集上的指标；右=三候选 + 三基线在测试集上的 T2 指标。"""
    fig, axes = plt.subplots(1, 2, figsize=(10.4, 3.9), dpi=170)

    # 左：提示词版本迭代
    ax = axes[0]
    vers = res['m3_llm']['dev_versions']
    x = np.arange(len(vers))
    f1 = [v['task2_risk']['f1'] for v in vers]
    auc = [v['task2_risk']['auc'] or 0 for v in vers]
    t1 = [v['task1_category']['macro_f1'] for v in vers]
    w = 0.26
    ax.bar(x - w, f1, w, label='T2 风险 F1', color='#4C78A8')
    ax.bar(x, auc, w, label='T2 AUC', color='#F58518')
    ax.bar(x + w, t1, w, label='T1 条款类型 macro-F1', color='#54A24B')
    for i in range(len(vers)):
        ax.text(x[i] - w, f1[i] + 0.012, '%.3f' % f1[i], ha='center', fontsize=7.5)
    ax.set_xticks(x)
    ax.set_xticklabels(['v1 零样本', 'v2 少样本\n(检索 top-3)', 'v3 +判定口径\n+置信度'], fontsize=8.5)
    ax.set_ylim(0.5, 1.08)
    ax.set_title('候选三：提示词版本在验证集 86 条上的迭代', fontsize=9.5)
    ax.grid(alpha=0.25, axis='y')
    ax.legend(fontsize=7.8, loc='lower right')

    # 右：三候选 vs 基线（测试集）
    ax = axes[1]
    df = pd.read_csv(os.path.join(TAB, 'm3_comparison.csv'), encoding='utf-8-sig')
    names = ['A 规则基线（M2）', 'B TF-IDF+LR（M2）', 'C1 检索式 kNN（M2）',
             'M3-1 SGD 线性（候选一）', 'M3-2 MLP 浅层网络（候选二）', 'M3-3 大模型提示词（候选三）']
    short = ['规则', 'TF-IDF+LR', 'kNN', '候选一\nSGD', '候选二\nMLP', '候选三\n大模型']
    df = df.set_index('方法').loc[[n for n in names if n in set(df['方法'])]]
    xx = np.arange(len(df))
    cols = [('T2 精确率', '#4C78A8', -0.28), ('T2 召回率', '#72B7B2', 0.0), ('T2 F1', '#E45756', 0.28)]
    for c, color, off in cols:
        vals = df[c].astype(float).values
        ax.bar(xx + off, vals, 0.26, label=c, color=color)
        for i, v in enumerate(vals):
            ax.text(xx[i] + off, v + 0.012, '%.3f' % v, ha='center', fontsize=6.8, rotation=90)
    ax.set_xticks(xx)
    ax.set_xticklabels([short[i] for i in range(len(df))], fontsize=8)
    ax.set_ylim(0.7, 1.14)
    ax.set_title('测试集 116 条：三个候选与 M2 基线', fontsize=9.5)
    ax.grid(alpha=0.25, axis='y')
    ax.legend(fontsize=7.8, loc='lower left')
    fig.tight_layout()
    p = os.path.join(FIG, 'fig_m3_prompt.png')
    fig.savefig(p, bbox_inches='tight')
    plt.close(fig)
    return p


def plot_cost(res):
    """图 4-4：左=训练/推理总耗时（对数纵轴）；右=单条推理延迟（大模型按每条一次调用算）。"""
    fig, axes = plt.subplots(1, 2, figsize=(9.6, 3.6), dpi=170)
    ax = axes[0]
    names = ['候选一\nSGD 线性', '候选二\nMLP 128-64', '候选三\n大模型 v3']
    tot = [res['m3_sgd']['runtime_sec'], res['m3_mlp']['runtime_sec'],
           res['m3_llm']['test']['elapsed_sec']]
    colors = [COL['sgd'], COL['mlp'], COL['llm']]
    bars = ax.bar(names, tot, color=colors, width=0.55)
    for b, v in zip(bars, tot):
        ax.text(b.get_x() + b.get_width() / 2, v * 1.12, '%.1f s' % v, ha='center', fontsize=8.5)
    ax.set_yscale('log')
    ax.set_ylim(2.5, max(tot) * 1.9)
    ax.set_ylabel('耗时 s（log 尺度）', fontsize=9)
    ax.set_title('训练/推理总耗时（同机同次实测；显存占用均为 0）', fontsize=9.2)
    ax.grid(alpha=0.25, axis='y', which='both')

    ax = axes[1]
    # 单条延迟：sklearn 两个候选 = 全量重训耗时 / 测试样本数；大模型 = 平均单次调用延迟
    per = [res['m3_sgd']['runtime_detail']['final_fit_sec'] / 116 * 1000,
           res['m3_mlp']['runtime_detail']['final_fit_sec'] / 116 * 1000,
           res['m3_llm']['test']['latency_mean_sec'] * 1000]
    bars = ax.bar(names, per, color=colors, width=0.55)
    for b, v in zip(bars, per):
        ax.text(b.get_x() + b.get_width() / 2, v * 1.12, '%.1f ms' % v, ha='center', fontsize=8.5)
    ax.set_yscale('log')
    ax.set_ylabel('单条耗时 ms（log 尺度）', fontsize=9)
    ax.set_title('单条条款的推理成本（候选三含网络往返）', fontsize=9.2)
    ax.grid(alpha=0.25, axis='y', which='both')

    fig.tight_layout()
    p = os.path.join(FIG, 'fig_m3_cost.png')
    fig.savefig(p, bbox_inches='tight')
    plt.close(fig)
    return p


def main():
    res = load()
    paths = [plot_loss(res), plot_metric_epoch(res), plot_prompt_and_compare(res), plot_cost(res)]
    for p in paths:
        print('已写出', p)


if __name__ == '__main__':
    main()
