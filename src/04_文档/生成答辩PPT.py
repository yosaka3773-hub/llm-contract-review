# -*- coding: utf-8 -*-
"""生成答辩 PPT（8—12 页）：从 outputs/tables 与 figures 自动取数/取图。

输出：deliverables/第16周-M7-最终材料与答辩/计算机2641-261103670106-余林波-答辩PPT.pptx（10 页）
用法：<python-with-pptx> src/04_文档/生成答辩PPT.py
"""
import os
import sys
import json

from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

FIG = config.FIG
TAB = config.TABLES
OUT_DIR = config.DOC_M7
os.makedirs(OUT_DIR, exist_ok=True)
OUT = os.path.join(OUT_DIR, '计算机2641-261103670106-余林波-答辩PPT.pptx')

NAVY = RGBColor(0x1F, 0x38, 0x64)
BLUE = RGBColor(0x2E, 0x75, 0xB6)
GREY = RGBColor(0x59, 0x59, 0x59)
LIGHT = RGBColor(0xEE, 0xF3, 0xFA)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
RED = RGBColor(0xC0, 0x39, 0x2B)
GREEN = RGBColor(0x2A, 0x9D, 0x8F)

prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]
SW, SH = prs.slide_width, prs.slide_height


def add_rect(slide, x, y, w, h, fill=NAVY, line=None):
    shp = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, x, y, w, h)
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    if line:
        shp.line.color.rgb = line
    else:
        shp.line.fill.background()
    return shp


def add_text(slide, x, y, w, h, text, size=18, bold=False, color=GREY, align=PP_ALIGN.LEFT,
             font='微软雅黑', anchor=MSO_ANCHOR.TOP, line_spacing=1.15):
    tb = slide.shapes.add_textbox(x, y, w, h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.05); tf.margin_right = Inches(0.05)
    tf.margin_top = Inches(0.03); tf.margin_bottom = Inches(0.03)
    lines = text.split('\n')
    for i, ln in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        # 支持 **加粗** 行内标记
        parts = ln.split('**')
        for j, seg in enumerate(parts):
            if not seg:
                continue
            r = p.add_run()
            r.text = seg
            r.font.size = Pt(size)
            r.font.bold = bold or (j % 2 == 1)
            r.font.name = font
            r.font.color.rgb = color
    return tb


def slide_header(slide, title, subtitle='', page_no=None):
    add_rect(slide, 0, 0, SW, Inches(0.86), NAVY)
    add_text(slide, Inches(0.45), Inches(0.12), Inches(9.6), Inches(0.62), title, size=26, bold=True,
             color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    if subtitle:
        add_text(slide, Inches(9.2), Inches(0.22), Inches(3.7), Inches(0.5), subtitle, size=12,
                 color=RGBColor(0xBF, 0xD7, 0xEE), align=PP_ALIGN.RIGHT)
    if page_no is not None:
        add_text(slide, Inches(12.6), Inches(7.05), Inches(0.6), Inches(0.3), str(page_no), size=11,
                 color=GREY, align=PP_ALIGN.RIGHT)


def add_pic_fit(slide, path, x, y, max_w, max_h):
    """按比例缩放图片放入框内（居中）。"""
    from PIL import Image
    if not os.path.exists(path):
        print('missing', path)
        return
    iw, ih = Image.open(path).size
    ratio = min(max_w / iw, max_h / ih)
    w = int(iw * ratio); h = int(ih * ratio)
    left = int(x + (max_w - w) / 2); top = int(y + (max_h - h) / 2)
    slide.shapes.add_picture(path, Emu(left), Emu(top), width=Emu(w), height=Emu(h))


def add_table(slide, x, y, w, h, header, rows, font_size=11, col_widths=None, header_fill=NAVY):
    nrows, ncols = 1 + len(rows), len(header)
    gt = slide.shapes.add_table(nrows, ncols, x, y, w, h).table
    if col_widths:
        total = sum(col_widths)
        for j, cw in enumerate(col_widths):
            gt.columns[j].width = int(w * cw / total)
    for i in range(nrows):
        for j in range(ncols):
            cell = gt.cell(i, j)
            cell.margin_left = Inches(0.04); cell.margin_right = Inches(0.04)
            cell.margin_top = Inches(0.02); cell.margin_bottom = Inches(0.02)
            txt = header[j] if i == 0 else str(rows[i - 1][j])
            tf = cell.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.alignment = PP_ALIGN.CENTER if (i == 0 or j > 0) else PP_ALIGN.LEFT
            r = p.add_run(); r.text = txt
            r.font.size = Pt(font_size)
            r.font.name = '微软雅黑'
            r.font.bold = (i == 0)
            r.font.color.rgb = WHITE if i == 0 else GREY
            cell.fill.solid()
            cell.fill.fore_color.rgb = header_fill if i == 0 else (LIGHT if i % 2 == 0 else WHITE)
    return gt


# 读取数据
s4 = json.load(open(os.path.join(TAB, 'm4_summary.json'), encoding='utf-8'))
s5 = json.load(open(os.path.join(TAB, 'm5_summary.json'), encoding='utf-8'))
v4 = json.load(open(os.path.join(TAB, 'result_m5_llm_v4.json'), encoding='utf-8'))
eda = json.load(open(os.path.join(TAB, 'eda_stats.json'), encoding='utf-8'))

# ============================================================ 1 封面
s = prs.slides.add_slide(BLANK)
add_rect(s, 0, 0, SW, SH, NAVY)
add_rect(s, Inches(0.9), Inches(2.25), Inches(0.12), Inches(2.3), BLUE)
add_text(s, Inches(1.25), Inches(1.35), Inches(11.0), Inches(0.5), '上海电机学院 · 机器学习实验 · 期末综合实践', size=16,
         color=RGBColor(0xBF, 0xD7, 0xEE))
add_text(s, Inches(1.25), Inches(2.15), Inches(11.0), Inches(1.2), '大语言模型合同审核', size=46, bold=True, color=WHITE)
add_text(s, Inches(1.25), Inches(3.45), Inches(11.0), Inches(0.6), '—— 基于规则、机器学习与大模型提示词的条款级风险识别与融合优化', size=19,
         color=RGBColor(0xBF, 0xD7, 0xEE))
add_text(s, Inches(1.25), Inches(5.0), Inches(7.5), Inches(1.4),
         '答辩人：余林波    学号：261103670106    班级：计算机2641\n指导教师：张鹏鹏（讲师）\n2026 年 12 月', size=16, color=WHITE, line_spacing=1.5)

# ============================================================ 2 选题背景与目标
s = prs.slides.add_slide(BLANK)
slide_header(s, '1  选题背景与目标', 'Background & Objectives', 2)
add_text(s, Inches(0.55), Inches(1.1), Inches(6.1), Inches(5.6),
         '**业务痛点**\n· 合同审查依赖法务逐条阅读：成本高、口径不一致\n· 风险表述隐蔽（上不封顶、随时单方解除、解释权归甲方）\n· 缺少中文条款级风险标注数据\n\n'
         '**研究问题**\n· 大语言模型（LLM）在中文合同条款级风险识别上到底表现如何？\n· 同分布测试集分数饱和时，如何公平比较规则 / 传统 ML / LLM？\n· 如何用提示词与融合进一步优化？', size=15, line_spacing=1.35)
add_text(s, Inches(6.95), Inches(1.1), Inches(5.85), Inches(5.6),
         '**核心工作（8 周 / M1—M7）**\n· 自建 60 份合同、578 条条款、193 条风险条款语料 + 数据字典\n· 特征 5 组消融 → 统一 char_wb 2~4gram TF-IDF（9752 维）\n· 六种方法对比：规则 / TF-IDF+LR / 检索 kNN / SGD / MLP / LLM 提示词\n· 设计 LOCO 留一类别交叉验证识别模板泄漏\n· 优化：提示词 v4、阈值扫描、规则+LLM 融合、数值一致性审计\n· 交付：代码 / 图表 29 张 / 英文摘要与章节 / 报告 / 答辩材料', size=15, line_spacing=1.35)
add_rect(s, Inches(6.95), Inches(5.9), Inches(5.85), Inches(0.75), LIGHT)
add_text(s, Inches(7.1), Inches(6.0), Inches(5.6), Inches(0.6), '一句话结论：模板化小样本下，规则与大模型口径理解更稳，融合最佳', size=14, bold=True, color=NAVY)

# ============================================================ 3 数据与预处理
s = prs.slides.add_slide(BLANK)
slide_header(s, '2  数据与预处理', 'Data & Preprocessing', 3)
add_text(s, Inches(0.55), Inches(1.05), Inches(5.9), Inches(2.2),
         '**语料规模与结构**\n· 60 份合同（服务16 / 工程14 / 保密11 / 采购10 / 租赁9）\n· 578 条条款，风险条款 193 条（33.4%）\n· 10 类条款 × 10 类风险；平均 73.1 字/条\n· 风险等级：无 385 / 中 141 / 高 52', size=14.5, line_spacing=1.3)
add_text(s, Inches(0.55), Inches(3.35), Inches(5.9), Inches(3.4),
         '**关键数据治理决策**\n· 发现 risk_type 由 category 唯一决定（纯度 100%）→ 标签泄漏\n· 建模输入固定只用 text，禁止 category/heading 等入模\n· 清洗：按“第X条”切分校验 60/60 一致；空值标签规范为“无”\n· 按合同分层 8:2，仅训练集去重 462→426；测试 116 条不变\n· 唯一文本 517 条（重复率 10.6%）；数值一致性缺陷：9+7 条', size=14.5, line_spacing=1.3)
add_pic_fit(s, os.path.join(FIG, 'fig2-8_heatmap.png'), Inches(6.7), Inches(1.05), Inches(6.1), Inches(3.6))
add_text(s, Inches(6.7), Inches(4.7), Inches(6.1), Inches(0.4), '图：条款类别-风险类型热力图（纯度 100%，提示标签泄漏）', size=11.5, color=GREY, align=PP_ALIGN.CENTER)
add_pic_fit(s, os.path.join(FIG, 'fig_clean_compare.png'), Inches(6.7), Inches(5.05), Inches(6.1), Inches(2.0))
add_text(s, Inches(6.7), Inches(7.02), Inches(6.1), Inches(0.35), '图：清洗前后训练集各类别条数对比', size=11.5, color=GREY, align=PP_ALIGN.CENTER)

# ============================================================ 4 方法设计
s = prs.slides.add_slide(BLANK)
slide_header(s, '3  方法与技术路线', 'Methods & Roadmap', 4)
add_pic_fit(s, os.path.join(FIG, 'fig4-1_roadmap.png'), Inches(0.5), Inches(1.05), Inches(6.0), Inches(4.2))
add_text(s, Inches(0.5), Inches(5.3), Inches(6.0), Inches(0.4), '图：技术路线图（数据→预处理→模型→评估→可视化，M1—M7）', size=11.5, color=GREY, align=PP_ALIGN.CENTER)
add_table(s, Inches(6.7), Inches(1.05), Inches(6.25), Inches(3.9),
          ['方法', '模型族', '关键配置'],
          [['A 规则基线', '规则', '关键词 + 风险短语规则表，无学习'],
           ['B TF-IDF+LR', '线性', 'char_wb 2~4gram 9752 维 + LR(C=10, balanced)'],
           ['C1 检索 kNN', '检索', '同特征余弦 top-5 投票（RAG 检索环节）'],
           ['M3-1 SGD', '线性', 'SGD log_loss，30 轮×32，eta0=0.1，α=1e-6'],
           ['M3-2 MLP', '神经网络', '128-64 ReLU Adam，早停，25 轮，126 万参数'],
           ['M3-3 LLM v3', '大模型', 'DeepSeek，temperature=0，3 示例+6 条判定口径+JSON']],
          font_size=10.5, col_widths=[1.5, 1.1, 4.2])
add_text(s, Inches(6.7), Inches(5.15), Inches(6.25), Inches(1.9),
         '**统一协议（公平性）**\n· 同一划分 426/116、同一预处理入口、同一指标、同一随机种子 42\n· 曲线与调参只用训练集内 340/86 dev；测试集只评一次\n· 跨类别：LOCO 留一类别 10 折（517 条去重语料），每折整类留出', size=13, line_spacing=1.3)

# ============================================================ 5 对比实验结果（同分布 vs LOCO）
s = prs.slides.add_slide(BLANK)
slide_header(s, '4  对比实验结果：同分布饱和 vs 跨类别分化', 'M4 Results', 5)
add_pic_fit(s, os.path.join(FIG, 'fig_m4_compare.png'), Inches(0.45), Inches(1.05), Inches(7.3), Inches(4.4))
add_text(s, Inches(0.45), Inches(5.55), Inches(7.3), Inches(0.4), '图：六种方法 同分布测试集 F1 vs LOCO 跨类别平均 F1', size=11.5, color=GREY, align=PP_ALIGN.CENTER)
add_text(s, Inches(7.95), Inches(1.05), Inches(5.0), Inches(5.8),
         '**同分布测试集（116 条）**\n· B / SGD / MLP：F1 = 1.0000（饱和）\n· 规则 0.9873 · kNN 0.9600 · LLM v3 0.9176（7 误报）\n\n'
         '**LOCO 跨类别（10 折）**\n· 规则 0.8397 ≈ LLM v3 0.8384\n· MLP 0.6487 > LR 0.6341 > kNN 0.5746 > SGD 0.5385\n· 最差类别：规则/MLP 交付与验收 0.29；\n  LLM v3 质量与保证 0.42（最好最差 0.42）\n\n'
         '**解读**：同分布满分是模板复用导致；\n规则靠通用风险表述、LLM 靠口径理解，\n跨类别更稳；线性/MLP 认模板跨类失效。', size=13.5, line_spacing=1.3)
add_rect(s, Inches(7.95), Inches(6.2), Inches(5.0), Inches(0.7), LIGHT)
add_text(s, Inches(8.1), Inches(6.3), Inches(4.8), Inches(0.5), '结论：不能拿同分布满分当结论', size=15, bold=True, color=RED)

# ============================================================ 6 LOCO 热力图 + 调参
s = prs.slides.add_slide(BLANK)
slide_header(s, '5  LOCO 热力图与初步调参', 'M4 Analysis', 6)
add_pic_fit(s, os.path.join(FIG, 'fig_m4_loco_heatmap.png'), Inches(0.45), Inches(1.0), Inches(6.4), Inches(5.0))
add_text(s, Inches(0.45), Inches(6.05), Inches(6.4), Inches(0.4), '图：LOCO 六方法 × 10 类条款风险识别 F1', size=11.5, color=GREY, align=PP_ALIGN.CENTER)
add_pic_fit(s, os.path.join(FIG, 'fig_m4_tuning.png'), Inches(7.0), Inches(1.1), Inches(6.0), Inches(2.7))
add_text(s, Inches(7.0), Inches(3.85), Inches(6.0), Inches(0.35), '图：三候选调参过程（SGD 网格 / MLP 网格 / LLM v1→v3）', size=11, color=GREY, align=PP_ALIGN.CENTER)
add_text(s, Inches(7.0), Inches(4.35), Inches(6.0), Inches(2.7),
         '**初步调参结果（dev 86 条）**\n· SGD：eta0 0.01→0.1、α 1e-4→1e-6，F1 0.8846→1.0000\n· MLP：6 组结构网格全 1.0000（饱和，按损失选 128-64）\n· LLM 提示词：v1 0.6747 → v2 0.9206 → v3 1.0000\n· 关键观察：同分布下 MLP 结构无法区分，\n  提示词迭代收益最大（v1→v3 +0.3253）', size=13, line_spacing=1.3)

# ============================================================ 7 优化
s = prs.slides.add_slide(BLANK)
slide_header(s, '6  优化：提示词 v4 + 阈值 + 规则融合', 'M5 Optimization', 7)
add_pic_fit(s, os.path.join(FIG, 'fig_m5_opt.png'), Inches(0.45), Inches(1.05), Inches(7.5), Inches(4.0))
add_text(s, Inches(0.45), Inches(5.1), Inches(7.5), Inches(0.4), '图：优化前后对比（提示词 v3→v4；LOCO 平均 F1 优化前后）', size=11.5, color=GREY, align=PP_ALIGN.CENTER)
add_table(s, Inches(8.1), Inches(1.05), Inches(4.85), Inches(3.2),
          ['优化项', '优化前', '优化后'],
          [['LLM 提示词 v3→v4', 'P .848 / R 1.00 / F1 .918', 'P 1.00 / R .974 / F1 .987'],
           ['v3 置信度阈值→80', 'F1 0.9176', 'F1 0.9630'],
           ['LR 阈值 0.5→0.3 (LOCO)', '0.6341', '0.7123'],
           ['SGD 阈值 0.5→0.3 (LOCO)', '0.5385', '0.6764'],
           ['规则+LLM 融合 (LOCO)', '0.8397 / 0.8384', '0.9266'],
           ['数值一致性审计', '未检测', '9+7 条问题（标签外）']],
          font_size=10.5, col_widths=[2.0, 1.5, 1.6])
add_text(s, Inches(8.1), Inches(4.45), Inches(4.85), Inches(2.6),
         '**优化要点**\n· v4：补两条口径（附则单独不算风险；数值不一致不入 is_risk）+ 3 条训练集真实反例（不用测试集）→ 误报 7→0\n'
         '· 阈值：不平衡下 0.5 偏保守，LOCO 最优 0.1~0.3\n· 融合：score = 0.4·rule + 0.6·LLM_prob ≥ 0.5\n· 最难三类 F1：0.29/0.27/0.24 → 0.80/1.00/0.83', size=12.5, line_spacing=1.3)

# ============================================================ 8 失败归因与案例
s = prs.slides.add_slide(BLANK)
slide_header(s, '7  失败归因与合同审核案例', 'Failure Attribution', 8)
add_pic_fit(s, os.path.join(FIG, 'fig_m5_failure.png'), Inches(0.45), Inches(1.05), Inches(6.6), Inches(4.0))
add_text(s, Inches(0.45), Inches(5.1), Inches(6.6), Inches(0.4), '图：LOCO 最差三类条款在各方法上的 F1 对比', size=11.5, color=GREY, align=PP_ALIGN.CENTER)
add_table(s, Inches(7.2), Inches(1.05), Inches(5.7), Inches(3.2),
          ['条款', '真实', '规则', 'LR', 'LLM', '说明'],
          [['C004-04', '风险', '漏报', '漏报', '命中 92', '“以任何理由拒收”规则未收录'],
           ['C011-05', '风险', '漏报', '漏报', '命中 78', '“90 日质量异议”未入规则'],
           ['C006-04', '正常', '正确', '正确', '误报 78', '双方验收代表对等条款'],
           ['C034-10', '风险', '命中', '命中', 'v4 漏报', '权利让渡口径收紧代价'],
           ['C015-02', '正常', '正确', '正确', 'v3 误报', '附则“以本条为准”']],
          font_size=10, col_widths=[0.9, 0.6, 0.6, 0.5, 0.9, 2.6])
add_text(s, Inches(7.2), Inches(4.45), Inches(5.7), Inches(2.6),
         '**归因结论**\n· 数据：模板化 + 重复 10.6%；风险与正常条款共用高频词；数值一致性（9+7 条）标签未覆盖\n'
         '· 模型：线性/MLP 认模板跨类失效；规则词表覆盖不足；LLM 误报来自口径边界\n'
         '· 评估：同分布饱和，必须用 LOCO + 失败案例分析；默认阈值 0.5 偏保守', size=12.5, line_spacing=1.3)

# ============================================================ 9 英文文献与可视化
s = prs.slides.add_slide(BLANK)
slide_header(s, '8  英文文献引用与可视化', 'References & Visualisation', 9)
add_text(s, Inches(0.55), Inches(1.05), Inches(6.1), Inches(5.8),
         '**近 3 年英文文献（DOI 已核对）**\n[E1] Liu S. et al. ContractEval: Benchmarking LLMs for Clause-Level Legal Risk Identification in Commercial Contracts. NLLP 2025. DOI: 10.18653/v1/2025.nllp-1.19\n'
         '  → 评测拆为正确性+输出有效性；启发：报告误报/漏报与成本\n'
         '[E2] Kim E. W. et al. Development of an Automated Construction Contract Review Framework Using LLM and Domain Knowledge. Buildings, 2025, 15(6): 923. DOI: 10.3390/buildings15060923\n'
         '  → 领域知识 + 两阶段检索 + 引用生成；启发：kNN 与检索示例\n'
         '[E3] Singh A. et al. A survey of classification tasks and approaches for legal contracts. Artificial Intelligence Review, 2025, 58: 373. DOI: 10.1007/s10462-025-11359-8\n'
         '  → 7 类任务 / 14 个数据集综述；启发：界定任务边界与交叉验证\n'
         '另引：RAG (NeurIPS 2020)、GPT-3 few-shot (NeurIPS 2020)、中文 [C1][C2]', size=12.3, line_spacing=1.25)
add_pic_fit(s, os.path.join(FIG, 'fig_m5_opt.png'), Inches(6.9), Inches(1.05), Inches(6.0), Inches(2.5))
add_text(s, Inches(6.9), Inches(3.6), Inches(6.0), Inches(0.35), '图：优化前后（提示词 v4 / 融合）', size=11, color=GREY, align=PP_ALIGN.CENTER)
add_pic_fit(s, os.path.join(FIG, 'fig_m2_tuning.png') if os.path.exists(os.path.join(FIG, 'fig_m2_tuning.png')) else os.path.join(FIG, 'fig_m5_threshold.png'),
            Inches(6.9), Inches(4.05), Inches(6.0), Inches(2.6))
add_text(s, Inches(6.9), Inches(6.7), Inches(6.0), Inches(0.35), '图：阈值扫描（LOCO 最优阈值 0.1~0.3）', size=11, color=GREY, align=PP_ALIGN.CENTER)

# ============================================================ 10 结论与展望
s = prs.slides.add_slide(BLANK)
slide_header(s, '9  结论与展望', 'Conclusions & Future Work', 10)
add_text(s, Inches(0.55), Inches(1.1), Inches(6.2), Inches(5.7),
         '**主要结论**\n1. 同分布 F1 0.9176~1.0000 饱和，不能据此定优\n2. LOCO 跨类别：规则 0.8397 ≈ LLM v3 0.8384\n   > MLP 0.6487 > LR 0.6341 > kNN 0.5746 > SGD 0.5385\n3. 提示词 v4：测试 F1 0.9176→0.9870，误报 7→0\n4. 阈值优化：LR +0.078 / SGD +0.138（LOCO）\n5. 规则+LLM 融合：LOCO 0.9266，最难三类 → 0.80/1.00/0.83\n6. 数值一致性：9+7 条标签外隐患（独立审计）', size=14.5, line_spacing=1.35)
add_text(s, Inches(7.0), Inches(1.1), Inches(5.8), Inches(5.7),
         '**局限**\n· 语料为仿真模板（60 份 / 578 条 / 唯一 517 条），外推需谨慎\n· 风险类型与条款类别 1:1 耦合；数值一致性未入标签\n· v4 口径收紧带来 1 条漏报（精确率-召回率权衡）\n· 融合权重在 LOCO 上选优，可能轻微过拟合\n\n'
         '**展望**\n· 引入真实脱敏合同与更大规模标注\n· 数值一致性 / 条款互引升级为风险类型\n· 规则初筛 + 大模型复核，降本 50%+\n· 本地法律微调模型替代远端 API', size=14, line_spacing=1.35)
add_rect(s, Inches(0.55), Inches(6.55), Inches(12.2), Inches(0.55), LIGHT)
add_text(s, Inches(0.7), Inches(6.6), Inches(12.0), Inches(0.45), '谢谢各位老师！请批评指正。', size=15, bold=True, color=NAVY)

prs.save(OUT)
print('已生成', OUT, '页数', len(prs.slides.__iter__.__self__._sldIdLst))
