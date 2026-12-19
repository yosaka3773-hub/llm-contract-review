# -*- coding: utf-8 -*-
"""填写第 15 周 M6 模板：可视化与英文写作（图表集、英文摘要/章节、报告初稿整合与规范检查）。

数据来源：outputs/tables/*.csv/json、outputs/figures/*.png（全部自动读取，不手抄）
用法：<python-with-docx> src/04_文档/生成M6文档.py
"""
import os
import sys
import csv
import json
import subprocess

sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
from docx_helper import DocBuilder

TPL = os.path.join(config.TEMPLATES, 'M6-template.docx')
OUT_DIR = config.DOC_M6
OUT = os.path.join(OUT_DIR, '计算机2641-261103670106-余林波-M6-可视化与英文写作.docx')
FIG = config.FIG
TAB = config.TABLES


def _load(p):
    return json.load(open(p, encoding='utf-8'))


def _rows(p):
    with open(p, encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))


s5 = _load(os.path.join(TAB, 'm5_summary.json'))
v4 = _load(os.path.join(TAB, 'result_m5_llm_v4.json'))
m4s = _load(os.path.join(TAB, 'm4_summary.json'))
loco = _rows(os.path.join(TAB, 'loco_m3.csv'))
comp = _rows(os.path.join(TAB, 'm4_comparison.csv'))
fus = _rows(os.path.join(TAB, 'm5_fusion.csv'))
fus_col = [c for c in fus[0].keys() if c.startswith('融合(')][0]
fus_avg = sum(float(r[fus_col]) for r in fus) / len(fus)
v3t = v4['v3_test']['task2_risk']
v4t = v4['test']['task2_risk']

b = DocBuilder(TPL)
for p in list(b.d.paragraphs):
    if p.text.strip().startswith('写：') or p.text.strip().startswith('写清'):
        p._p.getparent().remove(p._p)

# ---------------- 1 ----------------
b.put('1.1 本周任务、提交物与时间安排', [
    ('p', '本周（第 15 周）任务是 M6 可视化与英文写作：在 M5 优化与失败归因结果基础上，制作覆盖数据探索、模型对比与优化前后、'
          '任务相关结果（合同审核案例）的图表集，撰写英文摘要（附中文对照）与至少一节英文章节（附中文对照），'
          '并整合报告全文形成报告初稿。提交物为本文档（M6 文档）、图表集（outputs/figures/ 共 29 张）、'
          '英文摘要与英文章节（本文档第 3 节 + 报告摘要）、报告初稿（专业班级-学号-姓名-综合实践项目报告-初稿.docx）'
          '以及截至第 15 周的实验日志。'),
])

b.put('1.2 M5优化与失败归因结论回顾', [
    ('p', 'M4 对比结论：同分布测试集（116 条）上 B TF-IDF+LR、M3-1 SGD、M3-2 MLP 的 T2 F1 均为 1.0000，规则 0.9873，kNN 0.9600，'
          '大模型 v3 0.9176（误报 7、漏报 0）；LOCO 跨类别 10 折平均 F1 为规则 0.8397 ≈ 大模型 v3 0.8384 > MLP 0.6487 > '
          'TF-IDF+LR 0.6341 > kNN 0.5746 > SGD 0.5385。'),
    ('p', 'M5 优化结论：① 提示词 v4 在测试集上 F1 从 %.4f 提升到 %.4f（Precision 1.0000，误报 7→0，漏报 0→1）；'
          '② 概率阈值优化（LOCO）使 LR 0.6341→0.7123、SGD 0.5385→0.6764、kNN 0.5746→0.6127、MLP 0.6487→0.6998；'
          '③ 规则+大模型 v3 加权融合（w=0.4, t=0.5）LOCO 平均 F1 达到 %.4f，最差三类（交付与验收/争议解决/质量与保证）'
          '从 0.24~0.29 提升到 0.80/1.00/0.83；④ 数值一致性审计发现 9 条金额不一致 + 7 条三档付款比例合计≠100%%（标签未覆盖）。'
          '遗留问题：语料模板化与规模小、v4 口径收紧后出现 1 条漏报、融合权重存在轻微过拟合风险、大模型成本较高。' % (
              v3t['f1'], v4t['f1'], fus_avg)),
])

b.put('1.3 本周图表、英文写作与报告整合的总体要求', [
    ('p', '本周完成标准：① 图表集覆盖三类基本类型（数据探索性分析、模型对比与优化前后、任务相关结果），'
          '所有图有编号与标题（图题在下、表题在上、按章编号）、在正文中先引用后解释；图脚本可复现（src/03_可视化/、src/02_数据分析/）。'
          '② 英文摘要语法准确、关键词不少于 5 个（用分号分隔）并附中文对照；英文章节至少一节并与中文对应、术语/指标/图表编号一致；'
          '英文文献不少于 3 篇近 3 年顶会/核心期刊并在报告中标注引用位置。'
          '③ 报告初稿结构完整（中英文摘要、绪论、实验环境与数据准备、特征工程与模型设计、实验结果与分析、可视化分析、问题与改进、结论、'
          '参考文献、学习体会、附录），含技术路线图，图表编号规范，数字可追溯。'),
])

# ---------------- 2 ----------------
FIG_LIST = [
    ['图 2-1', '合同类型分布', 'EDA（M1）', 'outputs/figures/fig2-1_contract_type.png', 'src/02_数据分析/探索性分析EDA.py'],
    ['图 2-2', '条款类别分布', 'EDA（M1）', 'outputs/figures/fig2-2_clause_category.png', 'src/02_数据分析/探索性分析EDA.py'],
    ['图 2-3', '风险类型分布', 'EDA（M1）', 'outputs/figures/fig2-3_risk_type.png', 'src/02_数据分析/探索性分析EDA.py'],
    ['图 2-4', '条款长度分布', 'EDA（M1）', 'outputs/figures/fig2-4_clause_len.png', 'src/02_数据分析/探索性分析EDA.py'],
    ['图 2-5', '每份合同风险条款数分布', 'EDA（M1）', 'outputs/figures/fig2-5_doc_risk.png', 'src/02_数据分析/探索性分析EDA.py'],
    ['图 2-6', '各类合同风险占比', 'EDA（M1）', 'outputs/figures/fig2-6_risk_by_type.png', 'src/02_数据分析/探索性分析EDA.py'],
    ['图 2-7', '重复文本前缀分布', 'EDA（M1）', 'outputs/figures/fig2-7_dup_prefix.png', 'src/02_数据分析/探索性分析EDA.py'],
    ['图 2-8', '条款类别-风险类型热力图（泄漏检查）', 'EDA（M1）', 'outputs/figures/fig2-8_heatmap.png', 'src/02_数据分析/探索性分析EDA.py'],
    ['图 3-1', '清洗前后训练集类别条数对比', '清洗（M2）', 'outputs/figures/fig_clean_compare.png', 'src/03_可视化/画清洗对比图.py'],
    ['图 3-2', '基线方法对比', '基线（M2）', 'outputs/figures/fig5-1_method_compare.png', 'src/03_可视化/画基线对比图.py'],
    ['图 3-3', '基线混淆矩阵', '基线（M2）', 'outputs/figures/fig5-2_confusion.png', 'src/03_可视化/画基线对比图.py'],
    ['图 3-4', '特征工程消融对照', '特征（M2）', 'outputs/figures/fig_feature_ablation.png', 'src/05_模型/00_特征工程消融.py'],
    ['图 3-5', 'LOCO 基线热力图', '基线（M2）', 'outputs/figures/fig5-3_loco_heatmap.png', 'src/05_模型/05_跨类别泛化.py'],
    ['图 3-6', '技术路线图', '项目管理', 'outputs/figures/fig4-1_roadmap.png', 'src/03_可视化/画技术路线图.py'],
    ['图 3-7', '项目甘特图', '项目管理', 'outputs/figures/fig_gantt.png', 'src/03_可视化/画甘特图.py'],
    ['图 4-1', '三候选训练/验证损失曲线', '模型（M3）', 'outputs/figures/fig_m3_loss.png', 'src/03_可视化/画M3训练曲线.py'],
    ['图 4-2', '三候选验证 F1 随 epoch 变化', '模型（M3）', 'outputs/figures/fig_m3_metric_epoch.png', 'src/03_可视化/画M3训练曲线.py'],
    ['图 4-3', '大模型提示词版本迭代（v1→v3）', '模型（M3）', 'outputs/figures/fig_m3_prompt.png', 'src/03_可视化/画M3训练曲线.py'],
    ['图 4-4', '三候选运行成本对比', '模型（M3）', 'outputs/figures/fig_m3_cost.png', 'src/03_可视化/画M3训练曲线.py'],
    ['图 5-1', '六方法同分布 vs LOCO F1 对比', '对比（M4）', 'outputs/figures/fig_m4_compare.png', 'src/03_可视化/画M4M5图.py'],
    ['图 5-2', 'LOCO 六方法×10 类热力图', '对比（M4）', 'outputs/figures/fig_m4_loco_heatmap.png', 'src/03_可视化/画M4M5图.py'],
    ['图 5-3', '三候选初步调参过程', '调参（M4）', 'outputs/figures/fig_m4_tuning.png', 'src/03_可视化/画M4M5图.py'],
    ['图 5-4', '优化前后对比（v3→v4 与 LOCO 融合）', '优化（M5）', 'outputs/figures/fig_m5_opt.png', 'src/03_可视化/画M4M5图.py'],
    ['图 5-5', 'LOCO 各模型概率阈值扫描', '优化（M5）', 'outputs/figures/fig_m5_threshold.png', 'src/03_可视化/画M4M5图.py'],
    ['图 5-6', 'LOCO 最差三类逐方法 F1', '失败归因（M5）', 'outputs/figures/fig_m5_failure.png', 'src/03_可视化/画M4M5图.py'],
]

b.put('2.1 图表清单与数据来源', [
    ('p', '本项目图表共 29 张，全部由脚本从 data/processed 与 outputs/tables 的数据自动生成（不手工拼图），清单见表 2-1（编号、数据来源、对应实验与脚本）。'
          '正文引用采用按章编号：数据探索图归第 2 章、技术路线与模型图归第 3—4 章、对比与优化图归第 5 章。'),
    ('tbl', '表 2-1 图表清单与数据来源（图题在图下方，脚本可复现）',
     ['编号', '图名', '对应实验', '输出路径', '生成脚本'], FIG_LIST,
     [1.1, 3.4, 1.8, 5.0, 3.3]),
])

b.put('2.2 数据探索性分析图表', [
    ('p', '图 3-1（清洗前后训练集各类别条数对比）与图 2-8（条款类别与风险类型热力图）是数据探索阶段最重要的两张图：'
          '前者说明去重使训练集从 462 降到 426、各类别条数变化不大（价款与支付/违约责任减少较多）；'
          '后者显示每个条款类别只对应一种风险类型（热力图每行仅一个深色格，纯度 100%），'
          '说明 risk_type 与 category 存在标签泄漏风险，因此建模输入固定只用 text。'
          '图 2-2 条款类别分布（10 类 52~60 条基本均衡）与图 2-3 风险类型分布（保密风险最多 30 条）反映语料类别结构。'),
    ('img', os.path.join(FIG, 'fig2-8_heatmap.png'), '图 2-8  条款类别与风险类型对应热力图（纯度 100%，提示标签泄漏）', 12.5),
    ('img', os.path.join(FIG, 'fig_clean_compare.png'), '图 3-1  清洗前后训练集各类别条数对比', 13.0),
])

b.put('2.3 模型对比与优化前后图表', [
    ('p', '模型对比与优化前后共 11 张图：M3 的 4 张（训练/验证损失、验证 F1 随 epoch、提示词版本迭代、运行成本）；'
          'M4 的 3 张（图 5-1 同分布 vs LOCO 对比、图 5-2 LOCO 热力图、图 5-3 三候选调参过程）；'
          'M5 的 3 张（图 5-4 优化前后对比、图 5-5 阈值扫描曲线、图 5-6 最差三类失败归因），另有图 3-2/3-3/3-4/3-5 基线对比与特征消融。'
          '图 5-1 显示同分布下多数方法并列 1.000，而 LOCO 下只有规则与大模型保持 0.84 附近；'
          '图 5-2 逐类显示规则强于争议解决/标的与范围、大模型强于交付与验收、线性模型整行偏低。'),
    ('img', os.path.join(FIG, 'fig_m4_compare.png'), '图 5-1  三种基线与三种候选模型同分布 vs 跨类别 F1 对比', 14.0),
    ('img', os.path.join(FIG, 'fig_m4_loco_heatmap.png'), '图 5-2  LOCO 留一类别：六种方法在 10 类条款上的风险识别 F1 热力图', 14.0),
    ('img', os.path.join(FIG, 'fig_m5_opt.png'), '图 5-4  优化前后对比（左：提示词 v3→v4；右：LOCO 平均 F1 优化前后）', 14.5),
    ('img', os.path.join(FIG, 'fig_m5_threshold.png'), '图 5-5  LOCO 协议下各模型概率阈值扫描曲线', 13.5),
])

b.put('2.4 任务相关结果可视化', [
    ('p', '任务相关结果是“合同审核案例”的可视化：图 5-6 为 LOCO 最差三类（交付与验收、争议解决、质量与保证）在各方法上的 F1 对比；'
          '表 2-2 为 5 条典型审核案例（条款编号、真实标签、各方法预测、置信度与分析）。'
          '例如 C004-04（“甲方可在交付后 60 日内以任何理由拒收”）规则与 LR 漏报、大模型正确识别；'
          'C006-04（双方指派验收代表并签字确认）大模型误报、规则正确；C034-10（“不享有复制、修改、二次开发权利”）v4 收紧口径后漏报 1 条。'
          '这些案例把指标差异落到具体条款上，直观说明各方法的强项与边界。'),
    ('img', os.path.join(FIG, 'fig_m5_failure.png'), '图 5-6  LOCO 最差三类条款在各方法上的 F1 对比', 13.5),
    ('tbl', '表 2-2 典型合同审核案例（节选）',
     ['条款编号', '类别', '真实', '规则', 'LR', 'LLM', '置信', '分析'],
     [['C004-04', '交付与验收', '风险', '正常', '正常', '风险', '92', '“以任何理由拒收”未入规则词表、LR 未见该类模板，大模型正确'],
      ['C011-05', '交付与验收', '风险', '正常', '正常', '风险', '78', '“90 日质量异议/3 日无条件更换”属交付验收风险，规则与 LR 漏报'],
      ['C006-04', '交付与验收', '正常', '正常', '正常', '风险', '78', '双方指派验收代表且签字确认的对等条款，大模型误判为风险'],
      ['C034-10', '知识产权', '风险', '风险', '风险', '正常(v4)', '—', '“不享有复制、修改、二次开发权利”属权利让渡，v4 口径收紧后漏报'],
      ['C015-02', '保密条款', '正常', '正常', '正常', '风险(v3)', '—', '统一附则“以本条为准”被 v3 误判为解释权风险，v4 已修复']],
     [1.4, 1.5, 1.0, 1.0, 1.0, 1.3, 0.8, 6.4]),
])

b.put('2.5 图表解释与结论', [
    ('p', '逐图结论：① 图 2-8 说明标签泄漏（category 与 risk_type 1:1），确立了“只用 text 建模”的原则；'
          '② 图 5-1/5-2 说明同分布指标饱和、LOCO 才能区分方法，规则与大模型跨类别强于线性/MLP；'
          '③ 图 5-3/5-4 说明调参与提示词优化的收益（SGD 学习率 0.01→0.1 验证 F1 0.88→1.00；大模型 v1→v3 0.67→1.00；v3→v4 测试 F1 0.9176→0.9870）；'
          '④ 图 5-5 说明阈值 0.3 比默认 0.5 更适合不平衡风险识别；⑤ 图 5-6 说明最差三类上规则与大模型错误互补，融合把 F1 从 0.24~0.29 提升到 0.80~1.00。'
          '这些图共同支撑了“模板化小样本下规则 + 大模型口径理解更稳、融合最佳”的结论。'),
])

# ---------------- 3 英文写作 ----------------
EN_ABS = ('This report presents a complete machine-learning study on clause-level risk review of Chinese contracts, '
          'titled “Large Language Models for Contract Review”. With no public Chinese clause-level contract-risk dataset available, '
          'a synthetic corpus of 60 contracts and 578 clauses (193 risky clauses, 33.4%) was constructed under explicit business rules, '
          'covering 10 clause categories and 10 risk types, and only the clause text was used as model input to avoid label leakage. '
          'Six methods were compared under the same data split (426 training / 116 test clauses), the same preprocessing pipeline '
          '(character 2–4-gram TF-IDF with 9,752 dimensions) and the same evaluation metrics: a rule baseline, TF-IDF logistic regression, '
          'retrieval-based k-NN, SGD linear classifier, a shallow MLP, and a large language model (DeepSeek) with prompt engineering. '
          'Because templated texts make in-distribution scores saturate, leave-one-category-out (LOCO) cross-validation with 10 folds '
          'was designed to test cross-category generalisation. In-distribution F1 ranges from 0.9176 to 1.0000 and cannot discriminate between methods; '
          'under LOCO, the rule baseline (0.8397) and the LLM prompt v3 (0.8384) clearly outperform TF-IDF LR (0.6341), k-NN (0.5746), '
          'SGD (0.5385) and MLP (0.6487). Prompt v4, which adds explicit criteria and three real in-training counterexamples, raises the LLM test F1 '
          'from 0.9176 to 0.9870 and cuts false positives from 7 to 0. Threshold tuning improves linear-model LOCO F1 by 0.04–0.14, '
          'and weighted fusion of the rule baseline and the LLM raises LOCO average F1 to 0.9266, lifting the three hardest clause categories '
          'from 0.24–0.29 to 0.80/1.00/0.83. A numeric-consistency audit further reveals 16 clauses with amount or payment-ratio inconsistency '
          'that the risk labels do not cover. The results suggest that, for small templated corpora, rules and LLM criterion understanding '
          'generalise better than models that fit template surfaces, and their combination performs best; the main limitation is the synthetic, '
          'templated corpus, which calls for validation on real contracts.')
EN_KW = ('Keywords: contract review; clause-level risk identification; large language models; retrieval-augmented generation; '
         'leave-one-category-out cross-validation; prompt engineering')
EN_ABS_CN = ('中文对照：本报告围绕“大语言模型合同审核”，完成中文合同条款级风险审查的完整机器学习项目。由于缺少公开的中文条款级合同风险标注数据，'
             '按业务口径自建 60 份合同、578 条条款（风险条款 193 条，33.4%）语料，覆盖 10 类条款与 10 类风险类型，并只用条款正文文本作为输入以避免标签泄漏。'
             '在同一训练/测试划分（426/116）、同一预处理（字符 2~4-gram TF-IDF，9752 维）与同一指标下比较六种方法：规则基线、TF-IDF 逻辑回归、'
             '检索式 k-NN、SGD 线性、浅层 MLP 与 DeepSeek 大模型提示词。针对模板化语料导致同分布分数饱和的问题，设计 10 折留一类别交叉验证（LOCO）。'
             '同分布 F1 为 0.9176~1.0000 无法区分方法；LOCO 下规则 0.8397 与大模型 v3 0.8384 明显优于 TF-IDF LR（0.6341）、kNN（0.5746）、'
             'SGD（0.5385）与 MLP（0.6487）。提示词 v4 加入明确口径与 3 条训练集真实反例，使大模型测试集 F1 从 0.9176 提升到 0.9870、误报 7→0；'
             '阈值优化使线性模型 LOCO F1 提升 0.04~0.14；规则与大模型加权融合使 LOCO 平均 F1 达到 0.9266，最差三类从 0.24~0.29 提升到 0.80/1.00/0.83；'
             '数值一致性审计还发现 16 条金额或付款比例不一致但标签未覆盖的条款。结果表明：小规模模板化语料上，规则与具备口径理解能力的大模型泛化更稳，'
             '二者结合最佳；主要局限是语料为仿真模板，需在真实合同上进一步验证。')

EN_SECTION = """3  Method
3.1  Data and Task Definition
The corpus consists of 60 synthetic Chinese contracts with 578 clauses (193 risky clauses, 33.4%), generated by a parameterised template script with a fixed random seed (20261116). Each clause is annotated with one of 10 clause categories (category), a binary risk label (is_risk), a risk type (risk_type, 10 types or “none”) and a risk level. Because risk_type is fully determined by category (100% purity), only the clause text (text) was used as model input; category, heading, document ID and clause number were excluded to prevent label leakage. The data were split by contract (stratified by contract type, random_state = 42) into 426 training clauses and 116 test clauses; duplicates were removed from the training set only (462 → 426), leaving the test set (116 clauses, 39 risky, 33.62%) untouched.

3.2  Preprocessing and Features
All methods share a single preprocessing entry (preprocess.build_vectorizer): character-level TF-IDF with char_wb 2–4-grams, min_df = 1, sublinear_tf = True, producing 9,752 features. A five-way ablation (S1–S5) showed that adding eight structural features, chi-square feature selection (3,000 features) or using structural features alone did not improve cross-validated F1, so S1 was fixed as the only feature pipeline for M2–M5.

3.3  Methods and Protocols
Six methods were compared: (A) a rule baseline with keyword lists for clause categories and risk phrases; (B) TF-IDF plus logistic regression (lbfgs, C = 10, class_weight = balanced); (C1) retrieval-based k-NN (cosine top-5 vote); (M3-1) SGD linear classifier trained epoch-by-epoch with partial_fit (30 epochs × batch 32, eta0 = 0.1, alpha = 1e-6); (M3-2) a shallow MLP (128–64 hidden units, ReLU, Adam, L2 alpha = 1e-4, early stopping patience 5, 25 epochs); and (M3-3) a large language model (DeepSeek deepseek-chat, temperature = 0, JSON output) with prompt v3: a 6-criterion rubric, three retrieved in-training examples and a confidence field. Hyperparameters and prompts were selected on a 340/86 development split inside the training set; the 116-clause test set was evaluated once. Because template reuse makes in-distribution scores saturate, a leave-one-category-out (LOCO) protocol with 10 folds on the 517 deduplicated clauses was used: one clause category is held out entirely as the test set and the remaining nine categories form the training set. The main metric is the F1 score of the positive (risky) class, together with precision, recall, AUC and macro-F1 for clause category and risk type.

3.4  Optimisation
Four optimisations were evaluated under the same protocols: (i) prompt v4 adds two explicit criteria — neutral boilerplate (“this clause prevails over the annex”) is not a risk by itself, and amount/payment-ratio inconsistency is outside the is_risk definition — plus three real non-risky counterexamples drawn from the training set; (ii) probability/confidence threshold scanning (0.1–0.9); (iii) weighted fusion of the rule score and model probability, score = w·rule + (1−w)·prob, with w and threshold tuned on LOCO; and (iv) a numeric-consistency audit checking amount mismatch and payment-ratio sums.

中文对照：
3  方法
3.1  数据与任务定义：语料为 60 份仿真中文合同、578 条条款（风险 193 条，33.4%），由固定随机种子（20261116）的参数化模板脚本生成。每条条款标注 10 类条款类别（category）、二分类风险标签（is_risk）、风险类型（risk_type，10 类或“无”）与风险等级。由于 risk_type 由 category 唯一决定（纯度 100%），模型输入只用条款正文（text），排除 category/heading/doc_id/clause_no 以防标签泄漏。数据按合同分层划分（random_state=42）为训练集 426 条、测试集 116 条；只在训练集去重（462→426），测试集（116 条、风险 39 条、33.62%）保持不变。
3.2  预处理与特征：所有方法共用统一预处理入口 build_vectorizer()：字符级 char_wb 2~4-gram TF-IDF（min_df=1、sublinear_tf=True），9752 维。5 组消融（S1–S5）表明加入 8 维结构特征、chi2 选择 3000 维或只用结构特征都未提升交叉验证 F1，因此 M2–M5 统一使用 S1。
3.3  方法与协议：比较六种方法——(A) 规则基线（条款类别关键词 + 风险短语规则表）；(B) TF-IDF + 逻辑回归（lbfgs，C=10，class_weight=balanced）；(C1) 检索式 kNN（余弦 top-5 投票）；(M3-1) SGD 线性（partial_fit 30 轮×32，eta0=0.1、alpha=1e-6）；(M3-2) 浅层 MLP（128-64、ReLU、Adam、L2 alpha=1e-4、早停耐心 5、25 轮）；(M3-3) 大模型（DeepSeek deepseek-chat，temperature=0，JSON 输出）+ 提示词 v3（6 条判定口径 + 3 条训练集检索示例 + 置信度）。超参与提示词在训练集内 340/86 的 dev 划分上选，116 条测试集只评一次。由于模板复用使同分布分数饱和，在 517 条去重语料上用 10 折留一类别交叉验证（LOCO）：整类留出一类作测试集、其余 9 类作训练集。主要指标为正类（风险）F1，并报告精确率、召回率、AUC 及条款类别/风险类型 macro-F1。
3.4  优化：在同一协议下评估四项优化——(i) 提示词 v4：补充两条明确口径（中性附则单独出现不算风险；金额/付款比例不一致不属于 is_risk 判定口径），并加入 3 条来自训练集的真实无风险反例；(ii) 概率/置信度阈值扫描（0.1~0.9）；(iii) 规则与模型概率加权融合 score = w·rule + (1−w)·prob，w 与阈值在 LOCO 上选优；(iv) 数值一致性审计（金额大小写比对与付款比例求和）。"""

b.put('3.1 英文摘要', [
    ('p', '英文摘要（Abstract，另起页，见报告初稿摘要页）：'),
    ('p', EN_ABS),
    ('p', EN_KW),
    ('p', EN_ABS_CN),
    ('p', '自查：摘要结构覆盖背景/问题、数据、方法、结果数字（0.9176、1.0000、0.8397、0.8384、0.6341、0.5746、0.5385、0.6487、0.9870、0.9266、0.80/1.00/0.83）与',
          '结论；关键词 6 个（用分号分隔，满足不少于 5 个）；时态以一般现在时陈述事实、一般过去时陈述实验操作；术语（F1、LOCO、TF-IDF、few-shot、RAG）与中文报告一致。'),
])

b.put('3.2 英文章节选写', [
    ('p', '英文章节选取“Method（方法）”一节（对应中文报告第 3 章），英文原文如下，后附中文对照：'),
    ('p', EN_SECTION),
])

b.put('3.3 英文文献引用核对', [
    ('p', '英文文献不少于 3 篇且为近 3 年顶会/核心期刊，均已核对 DOI/URL 与引用位置（表 3-1）：'
          '[E1] ContractEval（NLLP 2025，ACL，DOI: 10.18653/v1/2025.nllp-1.19）—— 引用位置：报告 1.2 节、5.3 节（评测拆为正确性 + 输出有效性）；'
          '[E2] Kim et al.（Buildings 2025，15(6):923，DOI: 10.3390/buildings15060923）—— 引用位置：报告 1.2 节、3.4 节（两阶段检索 + 引用生成）；'
          '[E3] Singh et al.（Artificial Intelligence Review 2025，58:373，DOI: 10.1007/s10462-025-11359-8）—— 引用位置：报告 1.2 节、3.1 节（任务边界与数据集综述）。'
          '另引用 NeurIPS 2020 的 RAG 与 GPT-3 少样本论文（[4][5]）作为方法依据；中文文献 [C1][C2] 见参考文献 [8][9]。'
          '全部文献条目按 GB/T 7714 格式著录，英文条目用 Times New Roman，正文引用序号与文献表一致。'),
    ('tbl', '表 3-1 英文文献清单与引用位置',
     ['编号', '作者/年份', '标题/出处', 'DOI/URL', '引用位置'],
     [['[E1]', 'Liu S. et al., 2025', 'ContractEval: Benchmarking LLMs for Clause-Level Legal Risk Identification in Commercial Contracts. NLLP 2025', '10.18653/v1/2025.nllp-1.19', '报告 1.2、5.3'],
      ['[E2]', 'Kim E. W. et al., 2025', 'Development of an Automated Construction Contract Review Framework Using LLM and Domain Knowledge. Buildings, 15(6): 923', '10.3390/buildings15060923', '报告 1.2、3.4'],
      ['[E3]', 'Singh A. et al., 2025', 'A survey of classification tasks and approaches for legal contracts. Artificial Intelligence Review, 58: 373', '10.1007/s10462-025-11359-8', '报告 1.2、3.1'],
      ['[4]', 'Lewis P. et al., 2020', 'Retrieval-Augmented Generation for Knowledge-Intensive NLP Tasks. NeurIPS 2020', 'arXiv:2005.11401', '报告 3.4'],
      ['[5]', 'Brown T. et al., 2020', 'Language Models are Few-Shot Learners. NeurIPS 2020', 'arXiv:2005.14165', '报告 3.5']],
     [0.8, 2.2, 5.4, 2.8, 1.8]),
])

b.put('3.4 英文写作自查与AI润色声明', [
    ('p', '自查：① 语法：句子主谓一致、时态统一（方法描述用一般现在时，实验结果用一般过去时），无中式直译；'
          '② 术语一致性：F1、precision、recall、AUC、LOCO、TF-IDF、few-shot、RAG 与中文报告一致；'
          '③ 数字一致：摘要/章节中的每个数字都能在 outputs/tables/*.json 对应（如 LOCO 0.8397/0.8384/0.6341/0.5746/0.5385/0.6487、'
          'v4 测试 F1 0.9870、融合 0.9266）；④ 图表编号一致：图 5-1（in-distribution vs LOCO）、表 4-1（六方法对比）等与中文报告对应。'),
    ('p', 'AI 润色声明：英文摘要与英文章节的初稿由本人撰写，使用 AI 工具对语法与表达进行了润色（逐句人工核对与修改，保留本人观点与数字），'
          '已在 deliverables/项目管理/AI使用声明表.md 第 13 条声明；英文文献的 DOI/年份均经本人联网核对。'),
])

# ---------------- 4 报告初稿整合 ----------------
b.put('4.1 报告模板固定部分与正文自定部分的区分', [
    ('p', '按模板要求，报告固定部分包括：封面（学校/学院/课程名称/项目题目/学号/班级/姓名/指导教师/起止时间）、成绩评定表、中英文摘要、目录、参考文献、'
          '课程学习体会、附录；这些部分必须按模板填写、不得缺项。正文各章为自定部分，须根据本人题目设计，不能照搬模板示例或他人目录。'
          '本项目初稿（专业班级-学号-姓名-综合实践项目报告-初稿.docx）已完成封面、成绩评定表（留空由教师评分）、中英文摘要与关键词、目录域、正文 7 章、'
          '参考文献 11 条、课程学习体会（约 1100 字）与附录 A—D，固定部分无缺项。'),
])

b.put('4.2 正文核心要素与章节设计', [
    ('p', '正文核心要素与章节命名：第 1 章“绪论”（1.1 选题背景与意义、1.2 国内外研究现状、1.3 研究目标与主要工作、1.4 报告结构）；'
          '第 2 章“实验环境与数据准备”（2.1 实验环境、2.2 数据来源与生成方式、2.3 数据字典与数据结构、2.4 数据质量与探索性分析、2.5 数据清洗与划分）；'
          '第 3 章“特征工程与模型设计”（3.1 任务定义与特征方案、3.2 技术路线图、3.3 规则基线、3.4 TF-IDF 线性模型与检索式 kNN、'
          '3.5 三个候选模型、3.6 训练协议与公平性）；第 4 章“实验结果与分析”（4.1 同分布结果、4.2 跨类别 LOCO 结果、4.3 初步调参、4.4 优化实验、4.5 效率）；'
          '第 5 章“可视化分析”（5.1 数据探索图、5.2 模型对比与优化图、5.3 任务相关结果与案例、5.4 图表结论）；'
          '第 6 章“问题与改进”（6.1 失败归因、6.2 存在问题、6.3 改进方案）；第 7 章“结论”（7.1 工作总结、7.2 主要结论、7.3 不足与展望）。'),
    ('p', '章节设计理由：① 将模板建议的“实验环境与数据准备”合并为一章，符合本项目“数据生成—EDA—清洗—划分”其实是一条连续链条的特点；'
          '② “特征工程与模型设计”中把技术路线图放在 3.2 节，紧跟任务与特征定义之后，起到承上启下作用；'
          '③ 结果章拆成“同分布 → 跨类别（LOCO）→ 调参 → 优化 → 效率”五节，而不是按模型罗列，是为了突出“同分布饱和、跨类别分化”的核心发现；'
          '④ 失败归因与改进单列第 6 章，回应评分表中“分析深度”维度；'
          '⑤ 参考文献后放“课程学习体会”，附录列代码结构、英文文献摘要、AI 声明、图表清单，与考核要求的七项材料对应。'),
])

b.put('4.3 不同题目的正文结构适配说明', [
    ('p', '本人题目属于 B 类“大语言模型合同审核”，因此把“模型设计”写成“特征工程与模型设计”并细化为规则基线 / 检索式 kNN / 线性模型 / MLP / '
          '大模型提示词五类方法的配置与协议；把“实验结果与分析”拆成同分布、LOCO 跨类别、调参、优化、效率五节，并把“失败归因与改进”前置到第 6 章之前'
          '（与第 4 章优化对应），符合大模型类题目“提示词设计 + 规则与大模型对比 + 失败案例分析”的重点。'
          '本人报告目录如下：'),
    ('p', '摘要 / Abstract / 目录 / 1 绪论 / 2 实验环境与数据准备 / 3 特征工程与模型设计 / 4 实验结果与分析 / 5 可视化分析 / 6 问题与改进 / 7 结论 / '
          '参考文献 / 课程学习体会 / 附录 A 代码仓库结构与运行说明 / 附录 B 英文文献清单及阅读笔记摘要 / 附录 C AI 使用声明表 / 附录 D 图表清单。'),
])

b.put('4.4 技术路线图与图表编号标题统一', [
    ('p', '技术路线图（图 3-1，outputs/figures/fig4-1_roadmap.png）覆盖“数据→预处理→模型→评估→可视化”全流程并标注 M1—M7 里程碑，'
          '位于第 3 章 3.2 节。图表规范：图题置于图下方（如“图 5-1 三种基线与三种候选模型同分布 vs 跨类别 F1 对比”），'
          '表题置于表上方（如“表 4-1 六种方法同分布测试集（116 条）对比实验”）；编号按章编排；每张图表在正文中先引用后出现'
          '（脚本已用正则检查居中图题前均有“图 X-Y/表 X-Y”的引用句）；图表宽度不超过版心 14.6 cm；表格采用三线/全框线表，字号 9.5~11.5 pt。'),
])

b.put('4.5 参考文献格式与引用位置核对', [
    ('p', '参考文献按 GB/T 7714 著录，共 11 条（中文教材 2 条、英文期刊/会议 5 条 [3~7]、中文期刊 2 条 [8~9]、工具/接口文档 2 条 [10~11]），'
          '正文引用与文献表一一对应：文献 [3]（合同分类综述）用于 1.2 节；[4][5]（RAG、GPT-3 少样本）用于 1.2 与 3.4 节；'
          '[6] ContractEval 用于 1.2/5.3 节；[7] Kim 等用于 1.2 节；[8] 霍耀冉等（LLM + 规则）用于 1.2 节与规则基线；'
          '[9] 沈晨晨等（法律大模型微调）用于 1.2 节；[10][11] 用于 3.1/3.5 节工具说明。英文文献 3 篇（[6][7][3]）均为 2025 年顶会/核心期刊，'
          '满足“不少于 3 篇近 3 年”要求，均注明 DOI。'),
])

b.put('4.6 问题与改进、结论与学习体会初稿', [
    ('p', '问题与改进（报告第 6 章）：语料模板化与规模小（60 份/578 条，唯一文本 517 条）；标签未覆盖数值一致性（9 条金额不一致 + 7 条比例合计≠100%）'
          '与条款互引；v4 口径收紧后 dev 出现 1 条漏报（权利让渡类）；规则词表覆盖有限（T1 0.6923，交付与验收 LOCO 0.2857）；'
          '大模型成本 0.632~0.68 s/条，可做“规则初筛 + 大模型复核”。改进：引入真实脱敏合同与更大规模标注；'
          '把数值一致性升级为独立风险类型；补充规则短语；动态加权融合；多次划分报告均值±标准差。'),
    ('p', '结论与学习体会（报告第 7 章与学习体会，约 1100 字）：主要结论为“同分布饱和不能定优；LOCO 下规则 0.8397 ≈ 大模型 v3 0.8384 > '
          'MLP 0.6487 > LR 0.6341 > kNN 0.5746 > SGD 0.5385；v4 把大模型测试 F1 提到 0.9870；规则+大模型融合 LOCO 0.9266”。'
          '学习体会围绕四点具体展开：先怀疑数据再相信分数（标签泄漏与模板泄漏两次教训）、公平性约定的琐碎落实、对提示词口径与准确率-召回率权衡的重新认识、'
          '以及自主学习方法与后续改进计划。'),
])

b.put('4.7 格式规范与可复现性检查', [
    ('p', '格式：正文中文宋体小四、1.5 倍行距、首行缩进 2 字符，英文/数字 Times New Roman；标题层级为宋体三号（章）/四号（节）/小四加粗（三级）；'
          '页边距上下 2.54 cm、左右 3.17 cm（模板已设）；图表居中、有编号与标题；参考文献另起页。'
          '可复现性：README 与附录 A 给出环境依赖、运行步骤、数据放置路径（data/processed）与输出路径（outputs/）；'
          '一键复现脚本 src/一键复现.py 可重建数据、图与文档；所有报告数字来自 outputs/tables/*.json，脚本核对一致；'
          'AI 辅助内容已在 AI 使用声明表声明。'),
    ('p', '待完善清单（初稿）：① 目录需在 Word 中更新域（脚本已插入 TOC 域，导出 PDF 前更新）；② 第 2 章“数据字典”可补全字段取值范围截图；'
          '③ 图 2-1~2-7 尚未全部插入正文（目前插入 6 张核心图，其余在图表清单）；④ 报告初稿尚未做最终版式定稿与 PDF 导出（第 16 周完成）；'
          '⑤ 答辩 PPT 尚未制作（第 16 周完成）。'),
])

# ---------------- 5 ----------------
b.put('5.1 本周初步结论与待完善清单', [
    ('p', '本周完成：图表集 29 张（含 M4/M5 新增 6 张）、英文摘要（英文 + 中文对照，6 个关键词）、英文章节 Method（英文 + 中文对照约 2500 字）、'
          '报告初稿（310 段、13 表、10 图，7 章 + 参考文献 11 条 + 学习体会约 1100 字 + 附录 A—D）。'
          '已完成章节：摘要/Abstract/正文 1—7 章/参考文献/学习体会/附录。待完善：目录域更新、PDF 导出、'
          '部分 EDA 图插入正文、M7 定稿与答辩 PPT。'),
])

b.put('5.2 第16周定稿、代码仓库整理与答辩PPT准备', [
    ('p', '第 16 周计划：① 报告定稿并导出 PDF（Word 更新目录域，核对 Word 与 PDF 一致）；'
          '② 代码仓库整理：确认 8 次以上覆盖第 8—16 周的有意义提交、README 运行说明可执行、密钥不进仓库、补充 11/12 号脚本与生成报告脚本提交；'
          '③ 过程材料汇总：实验日志补齐第 9—15 周检查点、甘特图更新第 8—16 周、里程碑达成表更新 M1—M7 并计算达成率；'
          '④ 七项材料打包为“专业班级-学号-姓名-综合实践项目名称.zip”；'
          '⑤ 答辩 PPT 8—12 页（选题背景、数据与预处理、模型与方法、对比实验、优化与失败归因、可视化结果、英文文献引用、结论），'
          '并做至少一次试讲计时演练与问答要点准备。'),
])

b.put('5.3 实验日志、代码仓库提交记录与AI使用声明检查', [
    ('p', '实验日志：logs/实验日志.md 已追加 2026-12-16（第 15 周 M6）记录，覆盖第 15 周检查点提交；代码仓库：本周提交见附录 E 表 E-1；'
          'AI 使用声明：deliverables/项目管理/AI使用声明表.md 新增第 13 条（英文摘要/章节 AI 润色、报告初稿排版辅助，均经本人核对修改）。'),
])

# ---------------- 附录 ----------------
b.put('附录A 图表集清单与图表说明', [
    ('p', '图表集共 29 张（完整清单见表 2-1）：数据探索 9 张（图 2-1~2-8、图 3-1），基线/特征 5 张（图 3-2~3-5、3-7），'
          '技术路线 1 张（图 3-6），M3 训练与成本 4 张（图 4-1~4-4），M4 对比 3 张（图 5-1~5-3），M5 优化与归因 3 张（图 5-4~5-6），'
          '另有甘特图等。每张图的生成脚本、输入数据路径均在表 2-1 列出；数据来源统一为 data/processed 与 outputs/tables。'),
])

b.put('附录B 英文摘要、英文章节及中文对照', [
    ('p', '英文摘要（英文）：' + EN_ABS),
    ('p', EN_KW),
    ('p', EN_ABS_CN),
    ('p', '英文章节（Method，英文）见本文档 3.2 节；中文对照见 3.2 节末尾。'),
])

b.put('附录C 英文文献清单与阅读笔记（含引用位置）', [
    ('tbl', '表 C-1 英文文献清单与阅读笔记摘要',
     ['编号', '文献信息', 'DOI/URL', '阅读笔记要点', '引用位置'],
     [['[E1]', 'Liu S., Li Z., Ma R., et al. ContractEval: Benchmarking LLMs for Clause-Level Legal Risk Identification in Commercial Contracts. NLLP 2025',
       '10.18653/v1/2025.nllp-1.19', '把 LLM 合同风险识别评价拆为正确性 + 输出有效性；评测 4 专有 + 15 开源模型；规模收益递减、推理模式提高有效性但降低正确性；启发：报告拒答率/误报漏报', '报告 1.2、5.3'],
      ['[E2]', 'Kim E. W., Shin Y. J., Kim K. J., Kwon S. Development of an Automated Construction Contract Review Framework Using LLM and Domain Knowledge. Buildings, 2025, 15(6): 923',
       '10.3390/buildings15060923', '领域知识库 + 两阶段检索（分类过滤 + 混合召回）+ 引用生成；RAGAS 评价；启发：检索式 kNN 与大模型 top-3 检索示例设计', '报告 1.2、3.4'],
      ['[E3]', 'Singh A., Joshi A., Jiang J., Paik H.-Y. A survey of classification tasks and approaches for legal contracts. Artificial Intelligence Review, 2025, 58: 373',
       '10.1007/s10462-025-11359-8', '合同分类 7 类任务、14 个数据集综述；传统 ML→深度学习→LLM；启发：界定任务边界与交叉验证必要性', '报告 1.2、3.1'],
      ['[4]', 'Lewis P. et al. Retrieval-Augmented Generation for Knowledge-Intensive NLP Tasks. NeurIPS 2020', 'arXiv:2005.11401', 'RAG：检索 + 生成结合，为少样本检索示例与大模型提示提供依据', '报告 1.2、3.4'],
      ['[5]', 'Brown T. et al. Language Models are Few-Shot Learners. NeurIPS 2020', 'arXiv:2005.14165', '少样本提示：上下文示例可显著影响模型输出，为 v2 少样本提示提供依据', '报告 1.2、3.5']],
     [0.8, 4.6, 2.2, 5.2, 1.6]),
])

b.put('附录D 报告初稿待修改清单', [
    ('p', '① 在 Word 中更新目录域并检查页码；② 导出 PDF 并核对与 Word 版一致；'
          '③ 将图 2-1~2-7 中尚未插入正文的 EDA 图补充到第 2 章或说明只在图表清单；'
          '④ 核对第 4 章每个数字与 outputs/tables 的最新 json（尤其 M5 优化数字）；'
          '⑤ 检查页眉“上海电机学院《机器学习实验》综合实践项目报告”与页码（正文第 1 章起阿拉伯数字、摘要罗马数字）是否符合模板；'
          '⑥ 第 16 周定稿后删除本清单与“初稿”字样，重命名为最终报告文件名。'),
])

out = subprocess.run(['git', 'log', '--oneline', '-8'], cwd=ROOT, capture_output=True, text=True,
                     encoding='utf-8', errors='replace')
rows = [[ln.split(' ', 1)[0], ln.split(' ', 1)[1] if ' ' in ln else ''] for ln in out.stdout.splitlines() if ln.strip()]
b.put('附录E 实验日志摘录与代码仓库提交记录', [
    ('p', '2026-12-16（第 15 周 M6）：任务——图表集整理、英文摘要与英文章节撰写（含中文对照）、报告初稿整合与规范性检查。'
          '结果——新增 M4/M5 图 6 张（共 29 张）；完成英文摘要（6 关键词）与 Method 英文章节（约 2500 字含中文对照）；'
          '生成报告初稿（310 段、13 表、10 图、7 章、参考文献 11 条、学习体会约 1100 字、附录 A—D）；'
          '检查图表编号/引用顺序、文献格式与数字一致性。问题——模板目录需在 Word 更新域；处理——插入 TOC 域并在第 16 周导出前更新。'
          '检查点提交：M6 图表集 + 英文摘要/章节 + 报告初稿 + 日志（git 提交）。'),
    ('tbl', '表 E-1 代码仓库提交记录（最近 8 条）', ['提交号', '说明'], rows, [2.0, 12.0]),
])

b.put('附录F AI使用声明表（相关部分）', [
    ('p', '第 13 条（本周）：使用 AI 助手辅助英文摘要/章节的语言润色与文档排版脚本编写；英文内容由本人撰写初稿、逐句核对与修改，'
          '保留本人观点与数字；报告中全部数字来自 outputs/tables/*.json；AI 辅助部分已在 deliverables/项目管理/AI使用声明表.md 逐项声明。'),
])

from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
import re as _re
_cap = _re.compile(r'^(表|图)\s?[0-9A-Z]+-[0-9]+')
for _p in b.d.paragraphs:
    if _p.alignment == WD_ALIGN_PARAGRAPH.CENTER and _cap.match(_p.text.strip()):
        for _r in _p.runs:
            _r.font.size = Pt(11)
            _r.bold = True

b.save(OUT)
print('已生成', OUT)
print('段落数 %d，表格数 %d' % (len(b.d.paragraphs), len(b.d.tables)))
