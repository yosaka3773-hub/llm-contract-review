# -*- coding: utf-8 -*-
"""画技术路线图（纵向流程图，标注 M1-M7），输出 fig4-1_roadmap.png

说明：本图由 matplotlib 用代码绘制（可复现），不是手工粘贴的截图。
答辩时需要能自己讲清每个框的含义与箭头的数据流向。
"""
import sys, os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch

sys.stdout.reconfigure(encoding='utf-8')
plt.rcParams['font.sans-serif'] = ['Microsoft YaHei', 'SimHei']
plt.rcParams['axes.unicode_minus'] = False

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))          # 项目根目录
sys.path.insert(0, os.path.join(ROOT, 'src'))          # 以便 import config
OUT = os.path.join(ROOT, 'out', 'figures')
os.makedirs(OUT, exist_ok=True)

# (阶段名, 该阶段的步骤列表, 里程碑标注)
STAGES = [
    ('① 数据准备', ['合同文本获取（60 份，仿真实条款结构）', '条款切分与标注（10 类条款 / 10 类风险）'], 'M1  EDA + 数据字典'),
    ('② 预处理', ['文本清洗（页眉页脚/重复/超短条款）', '条款级切分校验 + 8:2 分层划分', '训练/验证/测试同一划分'], 'M2  清洗脚本 + 基线'),
    ('③ 模型构建', ['A. 规则基线（关键词 + 正则）', 'B. 传统机器学习（TF-IDF + LR / SVM）', 'C. 大模型（提示词 + RAG / 领域知识）'], 'M3 模型配置  M4 对比实验'),
    ('④ 评估与优化', ['指标：条款类别 macro-F1、风险识别 P/R/F1', '优化：提示词迭代 / 阈值 / 类别权重', '失败归因：漏检与误报案例分析'], 'M5 优化 + 归因'),
    ('⑤ 结果与写作', ['可视化：类别分布 / 指标对比 / 混淆矩阵 / 案例', '英文摘要、文献引用、报告与答辩'], 'M6 图表 + 初稿  M7 定稿'),
]

fig, ax = plt.subplots(figsize=(8.6, 11.6), dpi=170)
ax.set_xlim(0, 10)
ax.set_ylim(0, 100)
ax.axis('off')

stage_h = 17.0
gap = 2.2
y_top = 96

colors = ['#E8F1FA', '#E9F5EC', '#FDF0E6', '#F3EAF4', '#EFF2F5']
edge = ['#4C78A8', '#54A24B', '#F58518', '#B279A2', '#7F7F7F']

title_y = []
for i, (name, steps, ms) in enumerate(STAGES):
    y0 = y_top - i * (stage_h + gap)
    # 阶段框
    box = FancyBboxPatch((0.6, y0 - stage_h), 6.9, stage_h,
                         boxstyle='round,pad=0.35,rounding_size=0.8',
                         linewidth=1.6, edgecolor=edge[i], facecolor=colors[i])
    ax.add_patch(box)
    ax.text(1.0, y0 - 1.9, name, fontsize=12.5, fontweight='bold', color=edge[i])
    for j, s in enumerate(steps):
        ax.text(1.15, y0 - 4.6 - j * 3.3, '· ' + s, fontsize=9.6, color='#333333')
    # 里程碑标签
    ax.text(7.9, y0 - stage_h / 2, ms, fontsize=9.6, color='#C0392B',
            fontweight='bold', va='center',
            bbox=dict(boxstyle='round,pad=0.45', facecolor='#FDEDEC', edgecolor='#E45756', lw=1.0))
    title_y.append(y0)
    # 向下箭头
    if i < len(STAGES) - 1:
        arr = FancyArrowPatch((4.05, y0 - stage_h - 0.15), (4.05, y0 - stage_h - gap + 0.9),
                              arrowstyle='-|>', mutation_scale=18, lw=1.8, color='#666666')
        ax.add_patch(arr)

# 左侧纵向"数据流向"标注线
ax.annotate('', xy=(0.25, title_y[-1] - stage_h), xytext=(0.25, title_y[0]),
            arrowprops=dict(arrowstyle='-|>', lw=1.4, color='#999999'))
ax.text(0.12, (title_y[0] + title_y[-1] - stage_h) / 2, '数据与结果逐层传递', rotation=90,
        fontsize=9, color='#888888', va='center', ha='center')

ax.text(5.0, 99.3, '图4-1  本项目技术路线图（合同审核：数据 → 模型 → 评估）',
        fontsize=13, fontweight='bold', ha='center')

fig.tight_layout()
path = os.path.join(OUT, 'fig4-1_roadmap.png')
fig.savefig(path, bbox_inches='tight')
plt.close(fig)
print('saved', path)
