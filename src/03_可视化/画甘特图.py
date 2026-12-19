# -*- coding: utf-8 -*-
"""画甘特图：第 10—16 周的计划与实际执行（项目材料第四项）。

纵轴为任务，横轴为周次。浅色条 = 计划，深色条 = 实际（进行中的画到底色到当前周）。
"""
import os, sys
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import Patch

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

# (任务, 计划起, 计划止, 实际起, 实际止, 里程碑)
PLAN = [
    ('选题与开题', 10, 10, 10.5, 12.0, ''),
    ('文献阅读与技术路线', 11, 11, 12.0, 12.0, ''),
    ('数据获取与 EDA', 12, 12, 12.0, 12.0, 'M1'),
    ('清洗与基线结果', 12, 12, 12.0, 12.0, 'M2'),
    ('模型配置与初步训练', 13, 13, 12.0, 12.2, 'M3'),
    ('对比实验', 14, 14, 14.0, 14.2, 'M4'),
    ('优化与失败归因', 14, 14, 14.3, 14.6, 'M5'),
    ('图表与英文摘要', 15, 15, 15.0, 15.3, 'M6'),
    ('定稿与答辩', 16, 16, 16.0, 16.2, 'M7'),
]

fig, ax = plt.subplots(figsize=(8.6, 4.6), dpi=170)
H = 0.34

for i, (name, p0, p1, a0, a1, ms) in enumerate(PLAN):
    y = len(PLAN) - i
    # 计划条
    ax.barh(y + H / 2, p1 - p0 + 0.8, left=p0 - 0.4, height=H,
            color='#CFE0F1', edgecolor='#7FA6C9')
    # 实际条
    if a0 is not None:
        ax.barh(y - H / 2, a1 - a0 + 0.5, left=a0 - 0.25, height=H,
                color='#4C78A8', edgecolor='#2F5C82')
    # 里程碑标记
    if ms:
        ax.text(17.05, y, ms, fontsize=8.5, va='center', color='#C0392B', fontweight='bold')

ax.set_yticks(range(1, len(PLAN) + 1), [p[0] for p in PLAN][::-1], fontsize=9.5)
ax.set_xticks(range(10, 18))
ax.set_xticklabels(['W%d' % w for w in range(10, 18)], fontsize=9)
ax.set_xlim(9.4, 17.6)
ax.set_ylim(0.4, len(PLAN) + 0.6)
ax.axvline(16.2, color='#E45756', ls='--', lw=1.2)
ax.text(14.0, len(PLAN) + 0.35, '当前（12-19，第 16 周定稿提交）', color='#E45756', fontsize=8.5)
ax.set_title('图 甘特图：第 10—16 周计划与实际执行', fontsize=11.5)
ax.legend(handles=[Patch(facecolor='#CFE0F1', edgecolor='#7FA6C9', label='计划'),
                   Patch(facecolor='#4C78A8', edgecolor='#2F5C82', label='实际')],
          loc='lower right', fontsize=9)
ax.grid(axis='x', alpha=.25)
fig.tight_layout()

out = os.path.join(config.FIG, 'fig_gantt.png')
fig.savefig(out)
plt.close(fig)
print('saved', out)
