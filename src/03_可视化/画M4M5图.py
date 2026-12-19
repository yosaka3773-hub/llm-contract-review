# -*- coding: utf-8 -*-
"""画 M4/M5 图表：对比实验、调参前后、优化前后、阈值曲线、失败归因。

输入：outputs/tables/m4_comparison.csv、m4_tuning.csv、m4_tuning_before_after.csv、
      loco_m3.csv、m4_summary.json、result_m5_llm_v4.json、m5_summary.json、
      m5_threshold.csv、m5_fusion.csv、m5_failure_stats.json、m5_fusion_grid.csv
输出：outputs/figures/fig_m4_compare.png、fig_m4_loco_heatmap.png、fig_m4_tuning.png、
      fig_m5_opt.png、fig_m5_threshold.png、fig_m5_failure.png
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

comp = pd.read_csv(os.path.join(TAB, 'm4_comparison.csv'))
loco = pd.read_csv(os.path.join(TAB, 'loco_m3.csv'))
m4sum = json.load(open(os.path.join(TAB, 'm4_summary.json'), encoding='utf-8'))
v4 = json.load(open(os.path.join(TAB, 'result_m5_llm_v4.json'), encoding='utf-8'))
m5sum = json.load(open(os.path.join(TAB, 'm5_summary.json'), encoding='utf-8'))
th = pd.read_csv(os.path.join(TAB, 'm5_threshold.csv'))
fus = pd.read_csv(os.path.join(TAB, 'm5_fusion.csv'))
fgrid = pd.read_csv(os.path.join(TAB, 'm5_fusion_grid.csv'))
fstat = json.load(open(os.path.join(TAB, 'm5_failure_stats.json'), encoding='utf-8'))
tune = pd.read_csv(os.path.join(TAB, 'm4_tuning.csv'))

# ---------- 1) 六方法 P1 vs LOCO 对比柱状图 ----------
names = comp['编号'].tolist()
labels = ['A 规则', 'B TF-IDF+LR', 'C1 kNN', 'M3-1 SGD', 'M3-2 MLP', 'M3-3 LLM']
p1 = comp['T2 F1'].astype(float).tolist()
loco_cols = {'A': 'A 规则', 'B': 'B TF-IDF+LR', 'C1': 'C1 检索式 kNN',
             'm3_sgd': 'M3-1 SGD 线性', 'm3_mlp': 'M3-2 MLP', 'm3_llm': 'M3-3 LLM v3'}
lo = [float(loco[loco_cols[k]].mean()) for k in names]
fig, ax = plt.subplots(figsize=(8.2, 4.2), dpi=170)
x = np.arange(len(labels))
w = 0.36
b1 = ax.bar(x - w / 2, p1, w, label='协议 P1：同分布测试集 F1', color='#4c72b0')
b2 = ax.bar(x + w / 2, lo, w, label='协议 P2：LOCO 跨类别平均 F1', color='#dd8452')
for b in list(b1) + list(b2):
    ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.012, '%.3f' % b.get_height(),
            ha='center', fontsize=7.5)
ax.set_xticks(x, labels, fontsize=8.5)
ax.set_ylim(0, 1.12)
ax.set_ylabel('风险识别 F1')
ax.set_title('三种基线与三种候选模型：同分布 vs 跨类别 F1 对比', fontsize=11)
ax.legend(fontsize=8, loc='lower right')
ax.grid(axis='y', alpha=0.3)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig_m4_compare.png'))
plt.close(fig)

# ---------- 2) LOCO 六方法热力图 ----------
cols = ['A 规则', 'B TF-IDF+LR', 'C1 检索式 kNN', 'M3-1 SGD 线性', 'M3-2 MLP', 'M3-3 LLM v3']
mat = loco[cols].astype(float).values
fig, ax = plt.subplots(figsize=(7.4, 5.2), dpi=170)
im = ax.imshow(mat, cmap='RdYlGn', vmin=0, vmax=1, aspect='auto')
ax.set_xticks(range(len(cols)), ['规则', 'TF-IDF+LR', 'kNN', 'SGD', 'MLP', 'LLM v3'], fontsize=8.5)
ax.set_yticks(range(len(loco)), loco['类别'], fontsize=8.5)
ax.set_title('LOCO 留一类别：六种方法在 10 类条款上的风险识别 F1', fontsize=11)
for i in range(mat.shape[0]):
    for j in range(mat.shape[1]):
        ax.text(j, i, '%.2f' % mat[i, j], ha='center', va='center', fontsize=7.5,
                color='black' if mat[i, j] > 0.55 else 'white')
fig.colorbar(im, ax=ax, fraction=0.04, pad=0.03)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig_m4_loco_heatmap.png'))
plt.close(fig)

# ---------- 3) 初步调参过程图（三面板）----------
fig, axes = plt.subplots(1, 3, figsize=(12.4, 3.8), dpi=170)
# SGD：eta0 × alpha 验证 F1
sg = tune[tune['方法'] == 'M3-1 SGD 线性'].copy()
sg['eta0'] = sg['配置'].str.extract(r'eta0=([\d.]+)').astype(float)
sg['alpha'] = sg['配置'].str.extract(r'alpha=([\d.e-]+)').astype(float)
for a, g in sg.groupby('alpha'):
    g = g.sort_values('eta0')
    axes[0].plot(g['eta0'], g['验证集 F1'], marker='o', label='alpha=%g' % a)
axes[0].set_title('(a) M3-1 SGD：学习率×L2 验证集 F1', fontsize=9.5)
axes[0].set_xlabel('eta0（学习率）'); axes[0].set_ylabel('验证集 F1')
axes[0].legend(fontsize=7); axes[0].grid(alpha=0.3); axes[0].set_ylim(0.75, 1.03)
# MLP 网格
ml = tune[tune['方法'] == 'M3-2 MLP'].copy()
axes[1].bar(range(len(ml)), ml['验证集 F1'].astype(float), color='#55a868')
axes[1].set_xticks(range(len(ml)), [c.replace('hidden=', '').replace('alpha=', 'α=').replace(', 轮数=', '\n轮=') for c in ml['配置']], fontsize=6.5)
axes[1].set_ylim(0.85, 1.03); axes[1].set_title('(b) M3-2 MLP：结构与 L2 网格', fontsize=9.5)
axes[1].grid(axis='y', alpha=0.3)
# LLM 版本
ll = tune[tune['方法'] == 'M3-3 大模型提示词']
axes[2].plot(range(1, len(ll) + 1), ll['验证集 F1'].astype(float), marker='s', color='#c44e52')
for i, v in enumerate(ll['验证集 F1'].astype(float)):
    axes[2].text(i + 1, v + 0.015, '%.3f' % v, ha='center', fontsize=8)
axes[2].set_xticks(range(1, len(ll) + 1), ['v1 零样本', 'v2 少样本', 'v3 口径+置信度'], fontsize=8)
axes[2].set_ylim(0.55, 1.06); axes[2].set_title('(c) M3-3 大模型：提示词迭代', fontsize=9.5)
axes[2].grid(alpha=0.3)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig_m4_tuning.png'))
plt.close(fig)

# ---------- 4) 优化前后对比图 ----------
fig, axes = plt.subplots(1, 2, figsize=(11.6, 4.0), dpi=170)
v3t = v4['v3_test']['task2_risk']
v4t = v4['test']['task2_risk']
labels = ['Precision', 'Recall', 'F1']
a3 = [v3t['precision'], v3t['recall'], v3t['f1']]
a4 = [v4t['precision'], v4t['recall'], v4t['f1']]
x = np.arange(3)
axes[0].bar(x - 0.18, a3, 0.36, label='v3（M3）FP=%d' % v3t['tn_fn_tp_fp']['fp'], color='#8ecae6')
axes[0].bar(x + 0.18, a4, 0.36, label='v4（M5）FP=%d' % v4t['tn_fn_tp_fp']['fp'], color='#219ebc')
for i in range(3):
    axes[0].text(x[i] - 0.18, a3[i] + 0.01, '%.3f' % a3[i], ha='center', fontsize=7.5)
    axes[0].text(x[i] + 0.18, a4[i] + 0.01, '%.3f' % a4[i], ha='center', fontsize=7.5)
axes[0].set_xticks(x, labels); axes[0].set_ylim(0.75, 1.06)
axes[0].set_title('(a) 大模型提示词 v3 → v4（测试集 116 条）', fontsize=10)
axes[0].legend(fontsize=7.5, loc='lower right'); axes[0].grid(axis='y', alpha=0.3)
# LOCO 优化前后：规则 / LR / LLM / 最优融合
base = [m5sum['loco_rule_f1'], m5sum['loco_lr_f1'], m5sum['loco_llm_f1'],
        float(fus.iloc[:, -1].astype(float).mean())]
lbl2 = ['A 规则', 'B TF-IDF+LR', 'M3-3 LLM v3', '优化：规则+LLM 融合']
cols2 = ['#4c72b0', '#dd8452', '#c44e52', '#2a9d8f']
b = axes[1].bar(range(4), base, color=cols2)
for i, v in enumerate(base):
    axes[1].text(i, v + 0.012, '%.3f' % v, ha='center', fontsize=8)
axes[1].set_xticks(range(4), lbl2, fontsize=8)
axes[1].set_ylim(0, 1.08); axes[1].set_ylabel('LOCO 平均 F1')
axes[1].set_title('(b) 跨类别（LOCO 10 折）优化前后对比', fontsize=10)
axes[1].grid(axis='y', alpha=0.3)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig_m5_opt.png'))
plt.close(fig)

# ---------- 5) 阈值曲线 ----------
fig, ax = plt.subplots(figsize=(7.0, 4.0), dpi=170)
sub = th[th['协议'] == 'LOCO']
for m, g in sub.groupby('方法'):
    g = g.sort_values('threshold')
    ax.plot(g['threshold'], g['平均F1'], marker='o', ms=3.5, label=m)
ax.axvline(0.5, ls='--', color='gray', lw=0.8)
ax.text(0.51, 0.42, '默认 0.5', fontsize=7.5, color='gray')
ax.set_xlabel('概率阈值 threshold'); ax.set_ylabel('LOCO 平均 F1')
ax.set_title('LOCO 协议下各模型概率阈值扫描', fontsize=10.5)
ax.legend(fontsize=7.5); ax.grid(alpha=0.3)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig_m5_threshold.png'))
plt.close(fig)

# ---------- 6) 失败归因：最差三类逐方法 F1 ----------
cats = ['交付与验收', '争议解决', '质量与保证']
methods = [('rule', '规则'), ('lr', 'TF-IDF+LR'), ('knn', 'kNN'), ('sgd', 'SGD'), ('mlp', 'MLP')]
fig, ax = plt.subplots(figsize=(8.8, 4.2), dpi=170)
x = np.arange(len(cats))
w = 0.15
for i, (mk, ml) in enumerate(methods):
    vals = [fstat[c]['methods'][mk]['f1'] for c in cats]
    bars = ax.bar(x + (i - 2) * w, vals, w, label=ml)
    for b, c in zip(bars, cats):
        ax.text(b.get_x() + b.get_width() / 2, b.get_height() + 0.01, '%.2f' % b.get_height(),
                ha='center', fontsize=6.2)
# 叠加 LLM 与融合（LLM 整类 F1 从 loco_m3.csv 取；融合取 m5_fusion.csv）
llm_f1 = [float(loco.loc[loco['类别'] == c, 'M3-3 LLM v3'].values[0]) for c in cats]
fus_col = [c for c in fus.columns if c.startswith('融合(')][0]
fus_f1 = [float(fus.loc[fus['类别'] == c, fus_col].values[0]) for c in cats]
ax.plot(x - 0.5, llm_f1, 's', ms=7, color='#c44e52', label='LLM v3')
ax.plot(x + 0.5, fus_f1, '^', ms=7, color='#2a9d8f', label='规则+LLM 融合')
ax.set_xticks(x, cats, fontsize=9)
ax.set_ylim(0, 1.12); ax.set_ylabel('风险识别 F1')
ax.set_title('LOCO 最差三类条款在各方法上的 F1 对比', fontsize=10.5)
ax.legend(fontsize=7, ncol=4, loc='upper left'); ax.grid(axis='y', alpha=0.3)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig_m5_failure.png'))
plt.close(fig)

print('已生成 6 张图：fig_m4_compare / fig_m4_loco_heatmap / fig_m4_tuning / fig_m5_opt / fig_m5_threshold / fig_m5_failure')
