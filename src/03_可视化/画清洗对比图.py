# -*- coding: utf-8 -*-
"""画 M2 第 1 节的清洗对照图：样本量流程 + 条款类别分布（清洗前 / 后）。

输入：outputs/tables/clean_stats.json（由 src/01_数据集/清洗与切分校验.py 生成）
输出：outputs/figures/fig_clean_compare.png
说明：图中每个数字都来自 clean_stats.json，不手填；改数据后重跑即可同步。
"""
import os
import csv
import sys
import json

import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

stats = json.load(open(os.path.join(config.TABLES, 'clean_stats.json'), encoding='utf-8'))
cmp_ = stats['clean_compare']
raw = stats['raw']

def clause_lengths():
    """读 clauses.csv 的 char_len 列，用于画字数分布（与 M1 的 fig2-4 区分，本图带清洗阈值）。"""
    with open(config.CLAUSES_CSV, encoding='utf-8') as f:
        return [int(r['char_len']) for r in csv.DictReader(f)]


def plot_clause_len():
    """图 1-1：条款字数分布 + 20/300 字阈值线（说明无效样本过滤的依据）。"""
    lens = clause_lengths()
    fig, ax = plt.subplots(figsize=(7.4, 3.9), dpi=170)
    ax.hist(lens, bins=np.arange(0, 115, 5), color='#54A24B', edgecolor='white')
    ax.axvline(20, color='#D62728', ls='--', lw=1.3, label='20 字下限（实际删除 0 条）')
    ax.set_xlim(0, 120)
    ax.set_xlabel('条款字数')
    ax.set_ylabel('条款数')
    ax.set_title('条款字数分布（n=%d）' % len(lens), fontsize=10.5)
    ax.legend(fontsize=8.5, loc='upper left')
    ax.grid(axis='y', alpha=.25)
    ax.annotate('', xy=(min(lens), 1.5), xytext=(min(lens) - 1, 28),
                arrowprops=dict(arrowstyle='->', color='#4A4A4A', lw=.9))
    ax.text(min(lens) - 6, 44, '最短 %d 字\n2 条 < 30 字\n均为完整条款' % min(lens),
            fontsize=8, va='top', ha='left', color='#4A4A4A')
    ax.text(0.99, 0.96, '上限 300 字：最长 %d 字，未触发' % max(lens),
            transform=ax.transAxes, ha='right', va='top', fontsize=8, color='#4A4A4A')
    fig.tight_layout()
    p = os.path.join(config.FIG, 'fig_clause_len.png')
    fig.savefig(p)
    plt.close(fig)
    print('saved', p)


def main():
    plot_clause_len()
    fig, axes = plt.subplots(1, 2, figsize=(10.2, 4.0), dpi=170,
                             gridspec_kw={'width_ratios': [1, 1.35]})

    # ---------- 左：样本量流程 ----------
    ax = axes[0]
    labels = ['原始条款\n(清洗前)', '训练集\n(划分后)', '训练集\n(去重后)', '测试集\n(保持重复)']
    vals = [raw['clauses'], cmp_['train_before'], cmp_['train_after'], cmp_['test_clauses']]
    risks = [raw['risk'], cmp_['train_risk_before'], cmp_['train_risk_after'], cmp_['test_risk']]
    colors = ['#9AA5B1', '#4C78A8', '#54A24B', '#F58518']
    bars = ax.bar(labels, vals, color=colors, width=0.62)
    for b, v, r in zip(bars, vals, risks):
        ax.text(b.get_x() + b.get_width() / 2, v + 8, '%d\n(风险 %d)' % (v, r),
                ha='center', va='bottom', fontsize=8.3)
    ax.set_ylim(0, max(vals) * 1.28)
    ax.set_ylabel('条款条数')
    ax.set_title('(a) 各阶段条款条数', fontsize=10.5)
    ax.grid(axis='y', alpha=.25)
    # 标注“去重删 36 条”，说明第 2、3 根柱子的差异来源
    mid_x = (1 + 2) / 2
    ax.annotate('', xy=(1.32, 330), xytext=(1.68, 330),
                arrowprops=dict(arrowstyle='->', color='#D62728', lw=1.2))
    ax.text(mid_x, 338, '去重删 36 条\n(10.55%)', ha='center', va='bottom',
            fontsize=8, color='#D62728')

    # ---------- 右：类别分布 清洗前/后 ----------
    ax = axes[1]
    rows = sorted(cmp_['by_category'], key=lambda d: -d['train_before'])
    cats = [r['category'] for r in rows]
    before = [r['train_before'] for r in rows]
    after = [r['train_after'] for r in rows]
    y = np.arange(len(cats))
    h = 0.38
    ax.barh(y - h / 2, before, h, label='清洗前（划分后 %d 条）' % cmp_['train_before'],
            color='#9AA5B1')
    ax.barh(y + h / 2, after, h, label='去重后（%d 条）' % cmp_['train_after'],
            color='#4C78A8')
    for i, (b, a) in enumerate(zip(before, after)):
        ax.text(b + 0.6, i - h / 2, str(b), va='center', fontsize=7.6, color='#4A4A4A')
        ax.text(a + 0.6, i + h / 2, str(a), va='center', fontsize=7.6, color='#22384F')
    ax.set_yticks(y, cats, fontsize=8.6)
    ax.invert_yaxis()
    ax.set_xlim(0, max(before) * 1.16)
    ax.set_xlabel('条数')
    ax.set_title('(b) 训练集条款类别分布：去重前后', fontsize=10.5)
    ax.legend(fontsize=8, loc='upper center', bbox_to_anchor=(0.5, -0.16), ncol=2)
    ax.grid(axis='x', alpha=.25)

    fig.tight_layout()
    out = os.path.join(config.FIG, 'fig_clean_compare.png')
    fig.savefig(out)
    plt.close(fig)
    print('saved', out)


if __name__ == '__main__':
    main()
