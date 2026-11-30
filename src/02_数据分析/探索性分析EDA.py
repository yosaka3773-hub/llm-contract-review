# -*- coding: utf-8 -*-
"""M1 数据探索性分析（EDA）：合同语料的结构、类别、质量与可视化。

产出：
  out/figures/*.png      各类图表
  out/eda_stats.json     统计结果（供报告引用）
  out/eda_summary.md     文本摘要（可直接粘进报告）
"""
import sys, os, json
import pandas as pd
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import seaborn as sns

sys.stdout.reconfigure(encoding='utf-8')
sns.set_style('whitegrid')
# 注意：sns.set_style 会重置 rcParams，所以中文字体必须在它之后设置
plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei', 'DejaVu Sans']
plt.rcParams['axes.unicode_minus'] = False

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))          # 项目根目录
sys.path.insert(0, os.path.join(ROOT, 'src'))          # 以便 import config
PROC = os.path.join(ROOT, 'data', 'processed')
FIG = os.path.join(ROOT, 'out', 'figures')
os.makedirs(FIG, exist_ok=True)

cl = pd.read_csv(os.path.join(PROC, 'clauses.csv'))
docs = [json.loads(l) for l in open(os.path.join(PROC, 'contracts.jsonl'), encoding='utf-8')]
dl = pd.DataFrame([{k: d[k] for k in ('doc_id', 'contract_type', 'title', 'sign_date', 'n_clause', 'n_risk')}
                   for d in docs])

stats = {}
stats['n_docs'] = int(len(dl))
stats['n_clauses'] = int(len(cl))
stats['n_risk_clauses'] = int(cl['is_risk'].sum())
stats['risk_ratio'] = round(float(cl['is_risk'].mean()), 4)
stats['clauses_per_doc'] = {'mean': round(float(dl['n_clause'].mean()), 2),
                            'min': int(dl['n_clause'].min()), 'max': int(dl['n_clause'].max())}
stats['char_len'] = {'mean': round(float(cl['char_len'].mean()), 1),
                     'median': float(cl['char_len'].median()),
                     'min': int(cl['char_len'].min()), 'max': int(cl['char_len'].max())}
stats['contract_types'] = dl['contract_type'].value_counts().to_dict()
stats['categories'] = cl['category'].value_counts().to_dict()
stats['risk_types'] = cl.loc[cl['is_risk'] == 1, 'risk_type'].value_counts().to_dict()
stats['risk_level'] = cl['risk_level'].value_counts().to_dict()

# ---------- 数据质量初查 ----------
qa = {}
qa['missing'] = {c: int(cl[c].isna().sum()) for c in cl.columns if cl[c].isna().sum() > 0}
qa['dup_clause_text'] = int(cl['text'].duplicated().sum())
qa['dup_ratio'] = round(cl['text'].duplicated().mean(), 4)
qa['n_unique_text'] = int(cl['text'].nunique())
qa['len_lt_30'] = int((cl['char_len'] < 30).sum())
qa['len_gt_300'] = int((cl['char_len'] > 300).sum())
# 模板句占比：按文本前 12 字聚合
prefix = cl['text'].str[:12]
qa['top_prefix_share'] = round(float(prefix.value_counts(normalize=True).iloc[0]), 4)
qa['top_prefix'] = prefix.value_counts().index[0]
stats['qa'] = qa

# ---------- 图 1 合同类型 ----------
fig, ax = plt.subplots(figsize=(6.4, 3.8), dpi=170)
vc = dl['contract_type'].value_counts()
bars = ax.bar(vc.index, vc.values, color='#4C78A8', width=0.55)
for b, v in zip(bars, vc.values):
    ax.text(b.get_x() + b.get_width() / 2, v, str(v), ha='center', va='bottom', fontsize=10)
ax.set_ylabel('合同份数')
ax.set_title('图2-1 合同类型分布（n=%d）' % len(dl), fontsize=11)
ax.spines['top'].set_visible(False)
ax.spines['right'].set_visible(False)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig2-1_contract_type.png'))
plt.close(fig)

# ---------- 图 2 条款类别（按是否风险堆叠） ----------
piv = cl.groupby(['category', 'is_risk']).size().unstack(fill_value=0)
piv.columns = ['正常条款', '风险条款']
piv = piv.sort_values(['风险条款', '正常条款'], ascending=False)
fig, ax = plt.subplots(figsize=(7.4, 4.2), dpi=170)
piv.plot(kind='barh', stacked=True, ax=ax, color=['#9DB4C8', '#E45756'], width=0.62)
ax.set_xlabel('条款数')
ax.set_ylabel('')
ax.set_title('图2-2 条款类别分布（正常 / 风险）', fontsize=11)
ax.legend(loc='lower right', fontsize=9)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig2-2_clause_category.png'))
plt.close(fig)

# ---------- 图 3 风险类型分布 ----------
fig, ax = plt.subplots(figsize=(7.4, 4.0), dpi=170)
vt = cl.loc[cl['is_risk'] == 1, 'risk_type'].value_counts()
ax.barh(vt.index[::-1], vt.values[::-1], color='#E45756', height=0.6)
for i, v in enumerate(vt.values[::-1]):
    ax.text(v + 0.2, i, str(v), va='center', fontsize=9)
ax.set_xlabel('风险条款数')
ax.set_title('图2-3 风险类型分布（共 %d 条风险条款）' % int(cl['is_risk'].sum()), fontsize=11)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig2-3_risk_type.png'))
plt.close(fig)

# ---------- 图 4 条款长度分布 ----------
fig, ax = plt.subplots(figsize=(6.4, 3.8), dpi=170)
ax.hist(cl['char_len'], bins=24, color='#54A24B', alpha=.85, edgecolor='white')
ax.axvline(cl['char_len'].mean(), color='#E45756', ls='--', lw=1.2,
           label='均值 %.1f 字' % cl['char_len'].mean())
ax.set_xlabel('条款字数')
ax.set_ylabel('条款数')
ax.set_title('图2-4 条款长度分布（n=%d）' % len(cl), fontsize=11)
ax.legend(fontsize=9)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig2-4_clause_len.png'))
plt.close(fig)

# ---------- 图 5 每份合同的条款数与风险数 ----------
fig, ax = plt.subplots(figsize=(6.4, 3.8), dpi=170)
ax.scatter(dl['n_clause'], dl['n_risk'], s=42, color='#4C78A8', alpha=.8)
ax.set_xlabel('每份合同条款数')
ax.set_ylabel('每份合同风险条款数')
ax.set_title('图2-5 合同条款数与风险条款数（n=%d 份）' % len(dl), fontsize=11)
ax.set_xticks(range(int(dl['n_clause'].min()), int(dl['n_clause'].max()) + 1))
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig2-5_doc_risk.png'))
plt.close(fig)

# ---------- 图 6 合同类型 × 风险率 ----------
rate = cl.groupby('contract_type')['is_risk'].agg(['mean', 'sum', 'count']).sort_values('mean')
fig, ax = plt.subplots(figsize=(6.6, 3.8), dpi=170)
ax.barh(rate.index, rate['mean'] * 100, color='#B279A2', height=0.58)
for i, (m, s, c) in enumerate(zip(rate['mean'], rate['sum'], rate['count'])):
    ax.text(m * 100 + 1, i, '%.1f%% (%d/%d)' % (m * 100, s, c), va='center', fontsize=9)
ax.set_xlabel('风险条款占比（%）')
ax.set_title('图2-6 各合同类型的风险条款占比', fontsize=11)
ax.set_xlim(0, max(rate['mean'] * 100) * 1.45)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig2-6_risk_by_type.png'))
plt.close(fig)

# ---------- 图 7 数据质量：模板句集中度 ----------
fig, ax = plt.subplots(figsize=(7.0, 3.8), dpi=170)
pf = prefix.value_counts().head(12)
ax.bar(range(len(pf)), pf.values, color='#F58518', width=0.62)
ax.set_xticks(range(len(pf)))
ax.set_xticklabels([p + '…' for p in pf.index], rotation=38, ha='right', fontsize=8)
ax.set_ylabel('条款数')
ax.set_title('图2-7 条款文本前 12 字的高频前缀（重复度检查）', fontsize=11)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig2-7_dup_prefix.png'))
plt.close(fig)

# ---------- 图 8 条款类别 × 风险类型热力图 ----------
ct = pd.crosstab(cl['category'], cl['risk_type'].replace('', '无风险'))
fig, ax = plt.subplots(figsize=(8.2, 4.6), dpi=170)
sns.heatmap(ct, annot=True, fmt='d', cmap='YlOrRd', ax=ax, cbar_kws={'label': '条款数'})
ax.set_xlabel('风险类型')
ax.set_ylabel('')
ax.set_title('图2-8 条款类别与风险类型的交叉分布', fontsize=11)
plt.setp(ax.get_xticklabels(), rotation=35, ha='right', fontsize=8.5)
fig.tight_layout()
fig.savefig(os.path.join(FIG, 'fig2-8_heatmap.png'))
plt.close(fig)

json.dump(stats, open(os.path.join(ROOT, 'out', 'eda_stats.json'), 'w', encoding='utf-8'),
          ensure_ascii=False, indent=1)

# ---------- 文本摘要 ----------
lines = []
lines.append('# EDA 关键结果（自动生成）\n')
lines.append('- 合同 %d 份，条款 %d 条，其中风险条款 %d 条（%.1f%%）'
             % (stats['n_docs'], stats['n_clauses'], stats['n_risk_clauses'], stats['risk_ratio'] * 100))
lines.append('- 每份合同条款数：平均 %.2f，范围 %d~%d'
             % (stats['clauses_per_doc']['mean'], stats['clauses_per_doc']['min'], stats['clauses_per_doc']['max']))
lines.append('- 条款字数：平均 %.1f，中位数 %.0f，范围 %d~%d'
             % (stats['char_len']['mean'], stats['char_len']['median'], stats['char_len']['min'], stats['char_len']['max']))
lines.append('- 合同类型：' + '、'.join('%s %d 份' % kv for kv in stats['contract_types'].items()))
lines.append('- 条款类别：' + '、'.join('%s %d' % kv for kv in list(stats['categories'].items())[:10]))
lines.append('- 风险类型：' + '、'.join('%s %d' % kv for kv in stats['risk_types'].items()))
lines.append('- 数据质量：缺失 %s；重复条款文本 %d 条（%.1f%%）；唯一文本 %d 条；短于 30 字 %d 条；长于 300 字 %d 条'
             % ('无' if not qa['missing'] else qa['missing'], qa['dup_clause_text'],
                qa['dup_ratio'] * 100, qa['n_unique_text'], qa['len_lt_30'], qa['len_gt_300']))
lines.append('- 模板集中度：最高频前缀「%s…」占 %.1f%%'
             % (qa['top_prefix'], qa['top_prefix_share'] * 100))
open(os.path.join(ROOT, 'out', 'eda_summary.md'), 'w', encoding='utf-8').write('\n'.join(lines))

print('\n'.join(lines))
print('\n图已输出到', FIG)
for f in sorted(os.listdir(FIG)):
    print('  ', f)
