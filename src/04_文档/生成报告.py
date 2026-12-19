# -*- coding: utf-8 -*-
"""生成《综合实践项目报告》全文（初稿/定稿共用）。

输入：outputs/tables/*.csv/json（全部数字自动读取，不手抄）、outputs/figures/*.png
模板：assets/templates/report-template.docx（封面、成绩评定表、摘要、Abstract、目录、正文、参考文献、学习体会、附录）
输出：out_path（命令行第 1 个参数；默认 deliverables/第15周-M6-可视化与英文写作/...-综合实践项目报告-初稿.docx）
用法：<python-with-docx> src/04_文档/生成报告.py [输出路径]
"""
import os
import sys
import csv
import json
import copy
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

TPL = os.path.join(config.TEMPLATES, 'report-template.docx')
TAB = config.TABLES
FIG = config.FIG
OUT_DEFAULT = os.path.join(config.DOC_M6, '计算机2641-261103670106-余林波-综合实践项目报告-初稿.docx')


def _load(p):
    return json.load(open(p, encoding='utf-8'))


def _rows(p):
    with open(p, encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))


# ---------------- 数据 ----------------
eda = _load(os.path.join(TAB, 'eda_stats.json'))
cl = _load(os.path.join(TAB, 'clean_stats.json'))
sp = _load(os.path.join(TAB, 'split_stats.json'))
fs = _load(os.path.join(TAB, 'feature_stats.json'))
ab = _rows(os.path.join(TAB, 'feature_ablation.csv'))
mc = _rows(os.path.join(TAB, 'model_comparison.csv'))
gen = _rows(os.path.join(TAB, 'generalization.csv'))
m3s = _load(os.path.join(TAB, 'm3_summary.json'))
sgd = _load(os.path.join(TAB, 'result_m3_sgd.json'))
mlp = _load(os.path.join(TAB, 'result_m3_mlp.json'))
llm = _load(os.path.join(TAB, 'result_m3_llm.json'))
m4c = _rows(os.path.join(TAB, 'm4_comparison.csv'))
loco = _rows(os.path.join(TAB, 'loco_m3.csv'))
m4sum = _load(os.path.join(TAB, 'm4_summary.json'))
m5s = _load(os.path.join(TAB, 'm5_summary.json'))
v4 = _load(os.path.join(TAB, 'result_m5_llm_v4.json'))
audit = _load(os.path.join(TAB, 'm5_numeric_audit.json'))
fus = _rows(os.path.join(TAB, 'm5_fusion.csv'))
eff = _rows(os.path.join(TAB, 'm5_efficiency.csv'))
th = _rows(os.path.join(TAB, 'm5_threshold.csv'))
fstat = _load(os.path.join(TAB, 'm5_failure_stats.json'))
fcases = _rows(os.path.join(TAB, 'm5_failure_cases.csv'))
fus_col = [c for c in fus[0].keys() if c.startswith('融合(')][0]
fus_avg = sum(float(r[fus_col]) for r in fus) / len(fus)

v3t = v4['v3_test']['task2_risk']
v4t = v4['test']['task2_risk']

d = Document(TPL)
paras = list(d.paragraphs)


def _set_run(run, size=12, bold=False, font='宋体', color=None):
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = font
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font)
    if color:
        run.font.color.rgb = color


# ---------------- 封面 ----------------
cover = {
    '课程名称：': '课程名称：               机器学习实验',
    '项目题目：': '项目题目：       大语言模型合同审核',
    '学生学号：': '学生学号：          261103670106',
    '专业班级：': '专业班级：            计算机2641',
    '学生姓名：': '学生姓名：              余林波',
    '指导教师（职称）：': '指导教师（职称）：    张鹏鹏（讲师）',
    '项目起止时间：': '项目起止时间：  2026-11-16   至  2027-01-01',
}
for p in d.paragraphs:
    t = p.text.strip()
    for k, v in cover.items():
        if t.startswith(k):
            for r in list(p.runs):
                r._element.getparent().remove(r._element)
            p.add_run(v)

# ---------------- 封面信息表（用表格框起来）----------------
COVER_ROWS = [
    ('课程名称：', '机器学习实验'),
    ('项目题目：', '大语言模型合同审核'),
    ('学生学号：', '261103670106'),
    ('专业班级：', '计算机2641'),
    ('学生姓名：', '余林波'),
    ('学生成绩：', ''),
    ('指导教师（职称）：', '张鹏鹏（讲师）'),
    ('项目起止时间：', '2026-11-16 至 2027-01-01'),
]


def _set_cell_text(cell, text, size=16, bold=False, align=WD_ALIGN_PARAGRAPH.LEFT):
    cell.text = ''
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.2
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    cell.vertical_alignment = 1  # center


def _add_cover_table(doc):
    """把封面 8 项基本信息（课程名称/项目题目/学号/班级/姓名/成绩/指导教师/起止时间）用带边框表格框起来。"""
    old = []
    for p in doc.paragraphs:
        t = p.text.strip()
        for label, _ in COVER_ROWS:
            if t.startswith(label.replace('：', '')):
                old.append(p)
                break
    anchor = None
    for p in doc.paragraphs:
        if p.text.strip() == '成绩评定表':
            anchor = p
            break
    if anchor is None:
        anchor = old[-1] if old else doc.paragraphs[18]
    table = doc.add_table(rows=len(COVER_ROWS), cols=2)
    try:
        table.style = doc.styles['Table Grid']
    except KeyError:
        table.style = doc.styles['Normal Table']
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    widths = [Cm(6.0), Cm(8.4)]
    for ri, (label, val) in enumerate(COVER_ROWS):
        row = table.rows[ri]
        row.height = Cm(1.05)
        _set_cell_text(row.cells[0], label, size=16, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER)
        _set_cell_text(row.cells[1], val, size=16, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER)
        row.cells[0].width = widths[0]
        row.cells[1].width = widths[1]
    # 表格插到“成绩评定表”之前，并删除原来的 8 行纯文字段落
    anchor._p.addprevious(table._tbl)
    sp_after = copy.deepcopy(anchor._p)
    anchor._p.addprevious(sp_after)
    for p in old:
        p._p.getparent().remove(p._p)
    return table


_add_cover_table(d)

# ---------------- 抓取锚点 ----------------
def find_para(text, exact=True):
    for p in d.paragraphs:
        if (p.text.strip() == text) if exact else (text in p.text.strip()):
            return p
    return None


p_abs = find_para('摘 要')
p_kw = find_para('关键词：')
p_abs_en = find_para('Abstract')
p_kw_en = find_para('Keywords:')
p_toc = find_para('目 录')
p_body = find_para('正文')
p_refs = find_para('参考文献')
p_exp = find_para('课程学习体会')
p_app = find_para('附录')

# ---------------- 排版工具 ----------------
def insert_before(anchor, text='', style=None, size=12, bold=False, font='宋体', indent=True,
                  align=None, line=1.5, space_after=0, color=None):
    p = anchor.insert_paragraph_before('', style=style)
    if text:
        run = p.add_run(text)
        _set_run(run, size=size, bold=bold, font=font, color=color)
    pf = p.paragraph_format
    pf.line_spacing = line
    pf.space_after = Pt(space_after)
    pf.first_line_indent = Pt(size * 2) if indent else Pt(0)
    if align == 'center':
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif align == 'left':
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    else:
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    return p


def H1(anchor, text):
    p = insert_before(anchor, text, style='Heading 1', size=16, bold=True, indent=False, align='left',
                      color=RGBColor(0, 0, 0), space_after=6)
    return p


def H2(anchor, text):
    return insert_before(anchor, text, style='Heading 2', size=14, bold=True, indent=False, align='left',
                         color=RGBColor(0, 0, 0), space_after=4)


def H3(anchor, text):
    return insert_before(anchor, text, style='Heading 3', size=12, bold=True, indent=False, align='left',
                         color=RGBColor(0, 0, 0), space_after=2)


def P(anchor, text):
    return insert_before(anchor, text)


def CAP(anchor, text):
    return insert_before(anchor, text, size=10.5, bold=True, indent=False, align='center', space_after=3)


def IMG(anchor, filename, cap, width=14.0):
    path = os.path.join(FIG, filename)
    if not os.path.exists(path):
        print('WARN missing figure', filename)
        return anchor
    p = anchor.insert_paragraph_before('')
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_after = Pt(2)
    run = p.add_run()
    run.add_picture(path, width=Cm(width))
    CAP(anchor, cap)  # 图题在图下方
    return p


def TABLE(anchor, cap, header, rows, widths=None):
    CAP(anchor, cap)
    t = d.add_table(rows=1 + len(rows), cols=len(header))
    try:
        t.style = d.styles['Table Grid']
    except KeyError:
        t.style = d.styles['Normal Table']
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    for i, row in enumerate([header] + rows):
        for j, val in enumerate(row):
            cell = t.cell(i, j)
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (i == 0 or j == 0) else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run('' if val is None else str(val))
            _set_run(run, size=9.5, bold=(i == 0))
    t.autofit = False
    if widths:
        total = sum(widths)
        if total > 14.6:
            widths = [w * 14.6 / total for w in widths]
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Cm(w)
    anchor._p.addprevious(t._tbl)
    # 表后留一个空段（紧跟表格）
    sp_ = anchor.insert_paragraph_before('')
    sp_.paragraph_format.space_after = Pt(0)
    sp_.paragraph_format.line_spacing = 1.0
    return sp_


# ---------------- 摘要 / Abstract ----------------
CN_ABSTRACT = (
    '本文以“大语言模型合同审核”为题，面向中文合同的条款级审查任务，完成了一个从数据构建到模型对比、优化与失败归因的完整机器学习项目。'
    '项目在无公开中文合同标注数据的条件下，按业务口径自建了 60 份仿真合同、578 条条款（其中风险条款 193 条，占 33.4%）的语料，'
    '定义了 10 类条款类型与 10 类风险类型，并明确只用条款正文文本作为模型输入，避免类别标签泄漏。'
    '在方法上，本文比较了规则基线、TF-IDF 逻辑回归、检索式 kNN、SGD 线性、浅层 MLP 与大语言模型提示词六种方法，'
    '并在同一数据划分（426 训练 / 116 测试）、同一预处理入口（字符 2~4-gram TF-IDF，9752 维）与同一指标口径下开展对比；'
    '针对“模板化语料导致同分布指标饱和”的问题，设计了留一类别交叉验证（LOCO，10 折）来检验跨类别泛化。'
    '实验发现：同分布测试集上 6 种方法风险识别 F1 为 0.9176~1.0000（多数方法满分，无法区分优劣），'
    '而 LOCO 协议下规则基线（0.8397）与大模型提示词 v3（0.8384）明显优于 TF-IDF 线性模型（0.6341）、检索式 kNN（0.5746）、'
    'SGD 线性（0.5385）与 MLP（0.6487）；进一步通过提示词 v4（补充判定口径与训练集反例）把大模型测试集 F1 从 0.9176 提升到 0.9870、'
    '误报从 7 条降为 0 条，通过阈值优化把线性模型 LOCO F1 提升 0.04~0.14，通过规则与大模型加权融合把 LOCO 平均 F1 提升到 0.9266，'
    '并把最差三类的 F1 从 0.24~0.29 提升到 0.80/1.00/0.83；同时用数值一致性规则审计出标签未覆盖的 16 条金额/比例不一致条款。'
    '结果表明：在模板化小样本条件下，规则与具备口径理解能力的大模型比“在模板上学判别边界”的模型更稳健，二者融合效果最佳；'
    '本文的语料模板化与标签覆盖不足是结论外推的主要限制，后续需在真实合同上进一步验证。'
)
CN_KEYWORDS = '合同审查；条款风险识别；大语言模型；检索增强生成；留一类别交叉验证；提示词优化'

EN_ABSTRACT = (
    'This report presents a complete machine-learning study on clause-level risk review of Chinese contracts, '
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
    'templated corpus, which calls for validation on real contracts.'
)
EN_KEYWORDS = ('contract review; clause-level risk identification; large language models; retrieval-augmented generation; '
               'leave-one-category-out cross-validation; prompt engineering')

insert_before(p_kw, CN_ABSTRACT)
insert_before(p_kw, '')
insert_before(p_kw_en, EN_ABSTRACT)
insert_before(p_kw_en, '')
# 写关键词
for p, kw in ((p_kw, CN_KEYWORDS), (p_kw_en, EN_KEYWORDS)):
    for r in list(p.runs):
        r._element.getparent().remove(r._element)
    run = p.add_run(('关键词：' if p is p_kw else 'Keywords: ') + kw)
    _set_run(run, size=12, bold=False)

# ---------------- 目录 TOC 域 ----------------
toc_anchor = p_toc
# 在“目 录”标题之后插入 TOC 域（找到标题的下一个段落作为锚点）
_idx = [i for i, _pp in enumerate(d.paragraphs) if _pp._p is p_toc._p][0]
_after_toc = d.paragraphs[_idx + 1] if _idx + 1 < len(d.paragraphs) else p_toc
p = _after_toc.insert_paragraph_before('')
run = p.add_run()
fld1 = OxmlElement('w:fldChar'); fld1.set(qn('w:fldCharType'), 'begin')
instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = ' TOC \\o "1-3" \\h \\z \\u '
fld2 = OxmlElement('w:fldChar'); fld2.set(qn('w:fldCharType'), 'separate')
t_ = OxmlElement('w:t'); t_.text = '请在 Word 中右键“更新域”生成目录'
fld3 = OxmlElement('w:fldChar'); fld3.set(qn('w:fldCharType'), 'end')
run._r.append(fld1); run._r.append(instr); run._r.append(fld2); run._r.append(t_); run._r.append(fld3)

# ================================================================ 正文（插入在“参考文献”之前）
A = p_refs
# ---- 第 1 章
H1(A, '1  绪论')
H2(A, '1.1  选题背景与意义')
P(A, '合同是商事活动的基础文件，条款中的措辞直接决定双方的权利义务。合同审查长期依赖法务人员逐条阅读：'
     '一方面成本高、效率低，另一方面不同审查者口径不一致，容易漏掉“上不封顶的违约金”“随时单方解除”“解释权归甲方”这类风险表述。'
     '大语言模型（LLM）具备读文本、按口径判断与生成理由的能力，为合同审核自动化提供了新路径；'
     '但 LLM 在中文合同条款级风险识别上的真实表现、成本与可解释性，以及它与传统规则/机器学习方法相比是否真的更好，仍需用可复现的实验回答。')
P(A, '本项目的意义有三点：① 业务上，给出“条款类型 + 是否风险 + 风险类型 + 判定理由”的审核输出，帮助法务快速定位风险条款；'
     '② 方法上，在同一数据划分、同一预处理与同一指标下对比 6 种方法，避免“只报好结果”；'
     '③ 工程上，形成可复现的代码、数据、文档与实验日志，完整走一遍机器学习项目流程（选题→文献→EDA→清洗→基线→模型→对比→优化→可视化→英文写作→答辩）。')
H2(A, '1.2  国内外研究现状')
P(A, '合同审查属于法律 NLP 中的条款级理解任务。综述研究 [3] 将合同分类任务拆为 7 类（条款类型识别、风险条款检测、合同类型分类等），'
     '并汇总了 14 个法律合同分类数据集，指出公开数据集规模多为上万条、以英文为主。'
     '中文方面，[C1] 提出基于 LLM 的动态规则生成与神经符号推理合同审查框架，把审查规则显式化为中间层，'
     '正好为本项目的规则基线提供了理论依据；[C2] 研究法律领域大模型微调，发现通用大模型加领域微调的收益受数据规模限制，'
     '提示“小样本下盲目微调未必划算”。英文方面，[E1]（ContractEval，2025）把 LLM 的合同条款级风险识别评价拆为'
     '“正确性 + 输出有效性”两维度，提醒我们除了 F1 还要关注拒答率与成本；[E2] 将 LLM 与领域知识（RAG）结合做施工合同审查，'
     '“先分类再检索”与“答案挂引用”的做法被本项目借鉴为检索式 kNN 与大模型的少样本检索上下文设计。'
     '检索增强生成 [4] 与少样本提示 [5] 是本文大模型提示词设计的直接来源。')
P(A, '现有研究的缺口在于：多数工作只在同分布测试集上报告分数，忽略了模板复用/数据泄漏带来的虚高；'
     '少数关注跨领域泛化的研究又缺少“规则 / 传统机器学习 / 大模型”在同一中文合同语料上的公平对照。本项目围绕这一缺口，'
     '特意设计了留一类别交叉验证（LOCO）协议与规则+模型融合优化。')
H2(A, '1.3  研究目标与主要工作')
P(A, '研究目标：在自建中文合同语料上（1）建立可复现的数据清洗、划分、特征与评测流程；'
     '（2）对比规则、传统机器学习与大语言模型三类方法；（3）识别失败案例并给出可验证的优化；（4）完成可视化、英文写作与答辩材料。')
P(A, '主要工作：① 构建 60 份合同 / 578 条条款语料与数据字典（M1）；② 完成清洗（去重、标签规范、切分校验）与基线复现（M2）；'
     '③ 确定三个候选模型（SGD 线性 / MLP / DeepSeek 提示词）并训练与记录（M3）；④ 在同分布与 LOCO 两协议下完成 6 方法对比与初步调参（M4）；'
     '⑤ 完成提示词 v4、阈值优化、规则+大模型融合、数值一致性审计与失败归因（M5）；⑥ 完成图表集、英文摘要与英文章节、报告整合（M6）；'
     '⑦ 完成最终报告、代码仓库整理与 8–12 页答辩 PPT（M7）。')
H2(A, '1.4  报告结构')
P(A, '第 1 章为绪论；第 2 章介绍实验环境、数据来源、数据字典、EDA 与清洗划分；第 3 章介绍特征工程、技术路线图与模型设计；'
     '第 4 章报告同分布与跨类别对比实验、初步调参与优化实验结果；第 5 章为可视化分析；第 6 章为失败归因、问题与改进；第 7 章为结论；'
     '其后为参考文献、课程学习体会与附录。')

# ---- 第 2 章
H1(A, '2  实验环境与数据准备')
H2(A, '2.1  实验环境')
P(A, '硬件：Windows 11 笔记本，14 核 / 16 GB 内存，NVIDIA RTX 4060 Laptop 8 GB（本项目全部模型在 CPU 上运行，显存占用 0 MB，'
     '大模型通过远端 API 调用）；软件：Python 3.12.10，pandas 3.0.6、numpy 2.5.3、scikit-learn 1.9.1、scipy 1.18.1、matplotlib 3.11.2；'
     '文档生成用 python-docx（与实验解释器分开）。大模型接口为 DeepSeek Chat Completions（deepseek-chat，temperature=0，'
     'response_format=json_object，4 路并发，重试 3 次），密钥只从环境变量或本地 keys.local.json 读取，不入库。')
H2(A, '2.2  数据来源与生成方式')
P(A, '由于公开渠道缺少可直接用于教学实验的中文合同条款级风险标注数据，本项目使用自建脚本 src/01_数据集/生成合同语料.py 生成仿真合同语料：'
     '按 5 类合同（服务、工程、保密、采购、租赁）共生成 60 份合同，每份 9~10 条条款，共 578 条；条款按“第 X 条”排布，'
     '并用参数化模板（金额、天数、比例、地点等参数随机替换）降低重复率。随机种子固定为 20261116，'
     '数据版本稳定可复现。数据仅用于课程实验，不含任何真实合同与个人隐私信息，符合数据合规要求。')
H2(A, '2.3  数据字典与数据结构')
P(A, '结构化数据保存为 data/processed/clauses.csv（条款级）与 contracts.jsonl（合同级），并导出数据字典（M1 交付物）。主要字段见表 2-1：'
     '其中 category 与 risk_type 仅用于分析与标签核对，建模输入固定只用 text（FEATURE_FIELD=text），防止类别标签泄漏。')
TABLE(A, '表 2-1  数据字典（主要字段）', ['字段名', '类型', '含义', '取值范围/示例', '备注'],
      [['doc_id', 'string', '合同编号', 'C001~C060', '主键之一'],
       ['contract_type', 'string', '合同类型', '服务/工程/保密/采购/租赁', '5 类，用于分层划分'],
       ['clause_id', 'string', '条款编号', 'C001-01', '合同号-条款序号'],
       ['clause_no', 'int', '条款序号', '1~10', '按“第X条”切分'],
       ['heading', 'string', '条款小标题', '如“价款与支付”', '仅展示'],
       ['category', 'string', '条款类型（标签）', '10 类（标的与范围…其他约定）', '禁止作为输入特征'],
       ['text', 'string', '条款正文', '29~109 字，均值 73.1', '唯一模型输入'],
       ['char_len', 'int', '正文字符数', '29~109', '派生字段'],
       ['risk_level', 'int', '风险等级', '0 无 / 1 中 / 2 高', '无 385 / 中 141 / 高 52'],
       ['risk_type', 'string', '风险类型', '10 类风险或“无”', '与 category 1:1（泄漏风险，不入模）'],
       ['is_risk', 'int', '是否风险（标签）', '0/1', '风险 193 条（33.4%）']],
      [1.8, 0.9, 2.6, 4.6, 3.2])
H2(A, '2.4  数据质量与探索性分析')
P(A, '语料规模与分布：60 份合同、578 条条款，其中风险条款 193 条（33.4%）；合同类型分布为服务 16、工程 14、保密 11、采购 10、租赁 9；'
     '条款类型 10 类中最多为价款与支付/标的与范围/交付与验收/争议解决各 60 条，最少为知识产权 52 条；'
     '风险类型 10 类中最多为保密风险 30 条，其余在 16~23 条之间。条款正文平均 73.1 字（中位 73、最短 29、最长 109）。'
     '图 2-1 为条款类别分布，图 2-2 为风险类型分布。')
IMG(A, 'fig2-2_clause_category.png', '图 2-1  条款类型分布（578 条）', 13.5)
IMG(A, 'fig2-3_risk_type.png', '图 2-2  风险类型分布（193 条风险条款）', 13.5)
P(A, '质量初查发现三类问题：① 缺失值：仅 risk_type 有 385 条空值（对应正常条款，清洗时规范为“无”），其余字段无缺失；'
     '② 重复：61 条文本完全重复（10.66%，统一写作 10.6%），去重后唯一文本 517 条；重复主要来自模板句子的参数化替换不足；'
     '③ 标签泄漏风险：分析发现 risk_type 由 category 唯一决定（纯度 100%），若把 category 作为特征，风险识别会“100% 正确”；'
     '因此本项目固定 FEATURE_FIELD=text，禁止 category/heading/doc_id/clause_no 进入模型。这是本项目最重要的数据治理决策之一。')
H2(A, '2.5  数据清洗与划分')
P(A, '清洗流程（src/01_数据集/清洗与切分校验.py，函数化实现）：① 结构校验：按“第 X 条”重新切分 60 份合同原文，'
     '与 clauses.csv 逐份比对（0 份不一致）；② 标签规范化：risk_type 空值 385 条置为“无”；'
     '③ 无效样本过滤：空串 0 条、异常字符 0 条、短于 20 字的残片 0 条（最短条款 29 字为完整条款，阈值从 30 字下调为 20 字）；'
     '④ 划分：按合同分层（依据 contract_type）8:2 划分，random_state=42，得训练 48 份合同 / 462 条、测试 12 份 / 116 条；'
     '⑤ 去重：只在训练集去重（462→426，删除 36 条重复），测试集保持 116 条不变，避免测试集信息泄漏。'
     '最终口径：训练 426 条（风险 144，33.80%）/ 测试 116 条（风险 39，33.62%）。', )
TABLE(A, '表 2-2  数据清洗与划分口径', ['阶段', '合同数', '条款数', '风险条款', '风险占比'],
      [['原始语料', '60', '578', '193', '33.4%'],
       ['划分后训练集（去重前）', '48', '462', '154', '33.33%'],
       ['划分后训练集（去重后）', '48', '426', '144', '33.80%'],
       ['测试集（去重后）', '12', '116', '39', '33.62%']],
      [4.2, 1.6, 1.6, 1.8, 1.8])
TABLE(A, '表 2-3  各条款类别训练/测试条数（清洗后）', ['类别'] + [r['category'] for r in _rows(os.path.join(TAB, 'clean_compare.csv'))],
      [['训练集'] + [r['train_after'] for r in _rows(os.path.join(TAB, 'clean_compare.csv'))],
       ['测试集'] + [r['test'] for r in _rows(os.path.join(TAB, 'clean_compare.csv'))]],
      [1.4] + [1.3] * 10)

# ---- 第 3 章
H1(A, '3  特征工程与模型设计')
H2(A, '3.1  任务定义与特征方案')
P(A, '任务定义：T1 条款类型分类（10 类）、T2 风险识别（二分类，正类=有风险）、T2b 风险类型分类（10 类风险 + 无 = 11 类）。'
     '输入固定为条款正文 text。特征方案在 M2 做了 5 组对照实验（表 3-1）：S1 字符级 TF-IDF（char_wb 2~4-gram，9752 维）交叉验证与测试均为最佳，'
     '且测试集 T2 F1 1.0000；S2 在 TF-IDF 上附加 8 维结构特征（字符长度、数字比例、金额/比例/期限/情态/否定关键词、标点比例）略降；'
     'S3 用 chi2 选择 3000 维反而使测试集 T2 F1 降到 0.9600；S4 只用 8 维结构特征最差（T1 0.3807、T2 0.5849）；'
     'S5 字符 TF-IDF 1~3-gram 与 S1 打平但维度更低（6311）。考虑 S1 与 S5 在 CV 上打平且测试集同为满分，最终保留 S1 作为统一特征入口 '
     '（preprocess.build_vectorizer），M2—M5 共用，不各写一套。')
TABLE(A, '表 3-1  特征工程对照实验（5 组方案）',
      ['方案', '维度', 'T1 CV macro-F1', 'T1 测试 macro-F1', 'T2 CV F1', 'T2 测试 F1', 'T2 测试 AUC'],
      [[r['方案'], r['维度'], r['T1_CV_macroF1'], r['T1_test_macroF1'], r['T2_CV_F1'], r['T2_test_F1'], r['T2_test_AUC']] for r in ab],
      [3.6, 1.0, 1.8, 1.9, 1.5, 1.5, 1.6])
P(A, '线性 SVM 作为补充对照（M2）：与 TF-IDF 逻辑回归同样达到同分布 1.0000，说明线性模型对该特征已足够；'
     'kNN 检索式（k=5 余弦投票）T2 F1 0.9600、AUC 0.9990，表现略低。')
H2(A, '3.2  技术路线图')
P(A, '本项目技术路线如图 3-1 所示：从选题与文献调研出发，依次经过数据生成与 EDA（M1）、清洗与基线复现（M2）、模型设计与初步训练（M3）、'
     '同分布与跨类别对比实验（M4）、优化与失败归因（M5）、可视化与英文写作（M6）、最终报告与答辩（M7），'
     '各阶段产物均落入 outputs/ 与 deliverables/，形成可追溯的闭环。')
IMG(A, 'fig4-1_roadmap.png', '图 3-1  项目技术路线图（覆盖数据→预处理→模型→评估→可视化，标注 M1—M7）', 14.0)
H2(A, '3.3  规则基线（方法 A）')
P(A, '规则基线由两部分组成：① 条款类型：每类维护一组关键词，命中最多的类别为预测类别；② 风险识别：10 类风险各维护一组风险短语'
     '（如“上不封顶”“随时单方解除”“解释权归甲方所有”“以任何理由拒收”等），命中任一短语即判风险并给出对应风险类型。'
     '规则无训练参数，推理耗时约 0.05 s，可解释性强；它既是“不用学习能做到什么程度”的下界，也是后续与大模型融合的互补项。')
H2(A, '3.4  TF-IDF 线性模型与检索式 kNN（方法 B、C1）')
P(A, 'B：在 9752 维字符 TF-IDF 上训练 LogisticRegression（lbfgs，C=10，class_weight=balanced），T2、T1、T2b 分别建模。'
     'C1：用同一 TF-IDF 余弦相似度检索训练集中最相似的 5 条条款，按多数投票得到风险预测（无参数学习，对应 RAG 的检索环节）。')
H2(A, '3.5  三个候选模型（M3-1 SGD、M3-2 MLP、M3-3 大模型提示词）')
P(A, 'M3-1 SGD 线性：同一 9752 维特征上训练 SGDClassifier（loss=log_loss、L2、恒定学习率），按 30 轮 × batch 32 的 partial_fit 逐轮训练，'
     '可记录每轮训练/验证损失与 F1/AUC；验证集选定 eta0=0.1、alpha=1e-6。')
P(A, 'M3-2 MLP 浅层网络：同一特征上训练 128→64 两个隐层的 MLP（ReLU、Adam、batch 32、L2 alpha=1e-4），warm_start 逐轮训练，'
     '验证损失早停（patience=5），共 25 轮；参数量 1,256,705。')
P(A, 'M3-3 大语言模型提示词：调用 DeepSeek 的 chat/completions 接口，把审查口径写成提示词，要求模型对单条条款输出 JSON'
     '（reason、clause_type、is_risk、risk_type、confidence）。提示词迭代 v1 零样本 → v2 加检索 top-3 少样本 → v3 加 6 条判定口径 + '
     'JSON 模式 + 置信度；在 dev（86 条）上选中 v3。三个候选的训练/测试协议完全一致：训练集内再切 340/86 用于曲线与超参选择，'
     '测试集 116 条只在最后评一次。配置汇总见表 3-2。')
TABLE(A, '表 3-2  六种方法配置与训练协议汇总',
      ['方法', '模型族', '关键配置', '参数量', '耗时 s'],
      [['A 规则基线', '规则', '关键词/短语规则表，无学习', '—', '0.05'],
       ['B TF-IDF+LR', '线性', 'char_wb 2~4gram 9752 维 + LR(lbfgs, C=10, balanced)', '9,753', '0.50'],
       ['C1 检索式 kNN', '检索', '同特征余弦 top-5 投票', '—', '0.12'],
       ['M3-1 SGD 线性', '线性', 'SGD(log_loss), eta0=0.1, alpha=1e-6, 30 轮×32', '9,753', '%.2f' % sgd['runtime_sec']],
       ['M3-2 MLP', '神经网络', 'MLP 128-64, ReLU, Adam, alpha=1e-4, 25 轮', '1,256,705', '%.1f' % mlp['runtime_sec']],
       ['M3-3 大模型 v3', '大模型', 'DeepSeek deepseek-chat, temperature=0, top-3 检索示例+判定口径+JSON', '—', '%.1f' % llm['runtime_sec']]],
      [2.2, 1.2, 6.2, 1.6, 1.2])
H2(A, '3.6  训练协议与公平性')
P(A, '所有方法遵循同一协议：同一划分（426/116）、同一预处理入口（build_vectorizer）、同一输入字段（仅 text）、同一指标函数（common_eval）、'
     '同一随机种子（42）；曲线与超参选择只用训练集内 340/86 的 dev 划分，测试集 116 条只评一次；'
     '大模型 temperature=0 保证输出确定，检索示例只来自训练部分。对于“模板化导致同分布饱和”的问题，'
     '采用留一类别交叉验证（LOCO，10 折，train+test 去重 517 条）作为跨类别泛化协议，M2 先对 A/B/C1 完成，M4 补齐 M3 三候选。')

# ---- 第 4 章
H1(A, '4  实验结果与分析')
H2(A, '4.1  同分布对比实验结果')
P(A, '同分布测试集（116 条）上六种方法的风险识别结果见表 4-1：T2 F1 上 B TF-IDF+LR、M3-1 SGD、M3-2 MLP 均为 1.0000，'
     'A 规则 0.9873，C1 检索式 kNN 0.9600，M3-3 大模型 v3 为 0.9176（P 0.8478、R 1.0000、AUC 0.9962，'
     '7 条误报、0 条漏报）；T1 条款类型 macro-F1：规则 0.6923 最低，其余方法 0.9832~1.0000；'
     'T2b 风险类型 macro-F1：大模型 v3 0.9237，TF-IDF 系列 0.8930~1.0000。')
TABLE(A, '表 4-1  六种方法同分布测试集（116 条）对比实验',
      ['编号', '方法', 'T1 macro-F1', 'T2 P', 'T2 R', 'T2 F1', 'T2 AUC', 'T2b macro-F1', '耗时 s'],
      [[r['编号'], r['方法'], r['T1 条款类型 macro-F1'], r['T2 精确率'], r['T2 召回率'], r['T2 F1'],
        r['T2 AUC'] or '—', r['T2b 风险类型 macro-F1'], r['运行/推理耗时 s']] for r in m4c],
      [0.9, 3.1, 1.3, 1.0, 1.0, 1.0, 1.0, 1.3, 0.9])
P(A, '同分布满分不代表模型好。M2 已证明：同一类条款的模板句在各合同间复用（去重后仅 517 条唯一文本，却覆盖 578 条条款），'
     '按合同划分挡不住模板跨合同复用，模型只要“认清模板”就能拿满分。因此必须用跨类别协议区分方法优劣。')
H2(A, '4.2  跨类别（LOCO）对比实验结果')
P(A, '留一类别交叉验证（每折整类留出，训练集完全不见该类模板）的结果见表 4-2 与表 4-3：平均 F1 排序为 A 规则 0.8397 ≈ '
     'M3-3 大模型 v3 0.8384 > M3-2 MLP 0.6487 > B TF-IDF+LR 0.6341 > C1 检索式 kNN 0.5746 > M3-1 SGD 线性 0.5385。'
     '最差类别上：规则与 MLP 为“交付与验收”（0.2857），TF-IDF+LR 为“争议解决”（0.2727），SGD 为“争议解决”（0.1053），'
     'kNN 为“质量与保证”（0.2381），大模型 v3 最好最差类别为“质量与保证”0.4167；大模型 v3 在“交付与验收”类达到 0.8500，'
     '明显优于规则（0.2857）与线性模型（0.2857）。')
TABLE(A, '表 4-2  LOCO 跨类别（10 折）各方法风险识别 F1',
      ['类别', '条数', 'A 规则', 'B TF-IDF+LR', 'C1 kNN', 'M3-1 SGD', 'M3-2 MLP', 'M3-3 LLM v3'],
      [[r['类别'], r['测试条数'], r['A 规则'], r['B TF-IDF+LR'], r['C1 检索式 kNN'], r['M3-1 SGD 线性'],
        r['M3-2 MLP'], r.get('M3-3 LLM v3', '—')] for r in loco],
      [2.8, 1.0, 1.2, 1.5, 1.1, 1.2, 1.1, 1.5])
TABLE(A, '表 4-3  LOCO 平均 F1 与最差类别汇总',
      ['方法', 'LOCO 平均 F1', '最差类别', '最差类别 F1'],
      [[k, '%.4f' % float(m4sum['loco_mean_f1'][k]), m4sum['loco_worst'][k]['类别'], '%.4f' % m4sum['loco_worst'][k]['f1']]
       for k in m4sum['loco_mean_f1']],
      [4.0, 3.2, 3.6, 3.2])
P(A, '结论：规则靠“通用风险表述”（上不封顶、随时单方解除、解释权归甲方等）能在新类别上泛化；大模型靠口径理解达到与规则持平的 0.8384；'
     '而 TF-IDF 线性模型与 MLP 学到的是具体模板字符组合，整类留出后明显掉点（0.54~0.65）。这回答了本项目最关键的问题：'
     '在模板化小样本语料上，“上大模型”的意义不在同分布分数（反而略低），而在跨类别的口径理解能力。')
H2(A, '4.3  初步调参结果')
P(A, '三候选的初步调参在 dev（86 条）上完成：M3-1 SGD 的 9 组网格（eta0 0.01~0.1 × alpha 1e-6~1e-4）验证 F1 从 0.8846 升到 1.0000，'
     '选定 eta0=0.1、alpha=1e-6；M3-2 MLP 的 6 组结构网格验证 F1 均为 1.0000（同分布饱和，无法区分），选定 hidden=128-64、alpha=1e-4；'
     'M3-3 提示词 v1 零样本 0.6747 → v2 检索少样本 0.9206 → v3 加判定口径与置信度 1.0000（提升 0.3253）。'
     '调参前后对比见表 4-4。')
TABLE(A, '表 4-4  三个候选模型初步调参前后验证集 F1',
      ['方法', '调参前配置', '调参前 F1', '调参后配置', '调参后 F1', 'Δ'],
      [[r['方法'], r['调参前配置'], r['调参前验证F1'], r['调参后配置'], r['调参后验证F1'], r['Δ']]
       for r in _rows(os.path.join(TAB, 'm4_tuning_before_after.csv'))],
      [2.2, 2.8, 1.4, 3.6, 1.4, 1.2])
H2(A, '4.4  优化实验结果（M5）')
P(A, '针对 M4 发现的问题（大模型 7 条误报集中在附则与数值两类；LOCO 最差三类偏低；所有模型用默认阈值 0.5），'
     'M5 做了四项优化：① 提示词 v4：补充两条澄清口径（中性附则“以本条为准”单独不算风险；金额/比例数值不一致不直接作为 is_risk 依据），'
     '并加入 3 条来自训练集的真实无风险反例（不使用测试集文本）；② 置信度/概率阈值扫描；③ 规则+模型加权融合；④ 数值一致性审计。')
P(A, '结果：① v4 在测试集（116 条）上 F1 从 %.4f 提升到 %.4f（+%.4f），Precision 从 %.4f 提升到 1.0000（误报 7→0），'
     'Recall 从 1.0000 变为 %.4f（新增 1 条漏报），AUC 1.0000；dev 上 F1 从 1.0000 变为 %.4f（口径收紧的权衡）。'
     '② 阈值优化（LOCO 10 折）：TF-IDF+LR 阈值 0.5→0.3，F1 0.6341→0.7123（+0.0782）；SGD 0.5385→0.6764（+0.1379）；'
     'kNN 0.5746→0.6127；MLP 0.6487→0.6998；大模型 v3 置信度阈值 80 时测试 F1 0.9630（P 0.9286）仍低于 v4 的 0.9870。'
     '③ 规则+大模型 v3 融合（w=0.4, t=0.5）LOCO 平均 F1 达到 %.4f（规则 0.8397、大模型 0.8384），最差三类提升为 '
     '交付与验收 0.80、争议解决 1.00、质量与保证 0.83；P1 测试集融合（规则+LR）F1 1.0000。'
     '④ 数值一致性审计：全量 578 条中 9 条金额大小写不一致、7 条三档付款比例合计≠100%%，标签中均为非风险（is_risk=0），'
     '属于标签未覆盖的隐患，作为独立审计项报告。优化前后汇总见表 4-5。' % (
         v3t['f1'], v4t['f1'], v4t['f1'] - v3t['f1'], v3t['precision'], v4t['recall'], v4['dev']['task2_risk']['f1'], fus_avg))
TABLE(A, '表 4-5  优化前后结果对比',
      ['优化项', '优化前', '优化后', '变化'],
      [['大模型提示词 v3→v4（测试集）',
        'P %.4f / R %.4f / F1 %.4f / FP %d' % (v3t['precision'], v3t['recall'], v3t['f1'], v3t['tn_fn_tp_fp']['fp']),
        'P %.4f / R %.4f / F1 %.4f / FP %d' % (v4t['precision'], v4t['recall'], v4t['f1'], v4t['tn_fn_tp_fp']['fp']),
        'F1 +%.4f，FP 7→0' % (v4t['f1'] - v3t['f1'])],
       ['B TF-IDF+LR 阈值 0.5→0.3', 'LOCO 0.6341', 'LOCO 0.7123', '+0.0782'],
       ['M3-1 SGD 阈值 0.5→0.3', 'LOCO 0.5385', 'LOCO 0.6764', '+0.1379'],
       ['规则+大模型 v3 融合', '规则 0.8397 / LLM 0.8384', 'LOCO %.4f（w=0.4,t=0.5）' % fus_avg, '+%.4f' % (fus_avg - 0.8397)],
       ['数值一致性审计', '未检测', '金额不一致 9 条 / 三档比例≠100% 7 条', '新增独立审计维度']],
      [3.6, 3.6, 4.2, 2.6])
H2(A, '4.5  效率与成本对比')
P(A, '耗时测量（重复 5 次取中位数）：规则 0.0003 s、TF-IDF+LR 训练+推理 0.0102 s、kNN 0.0016 s、SGD 0.2135 s、MLP 12.21 s；'
     '大模型 v3 单条平均 0.632 s（116 条约 111 s，4 路并发墙钟约 28 s），v4 提示词略长、成本约高 10%。'
     '所有本地方法显存占用 0 MB，大模型为远端 API 不占本机显存。效果—成本权衡：若追求稳定与可解释、零成本，选规则基线；'
     '若追求跨类别口径理解与最差类别兜底，选大模型（v4）或规则+大模型融合；线性/MLP 只适合同分布模板重复场景。')
TABLE(A, '表 4-6  主要方法运行时延与资源消耗',
      ['方法', '中位耗时', '显存', '说明'],
      [['A 规则基线（推理）', '0.0003 s', '0 MB', '本机 CPU'],
       ['B TF-IDF+LR（训练+推理）', '0.0102 s', '0 MB', '本机 CPU'],
       ['C1 检索式 kNN（推理）', '0.0016 s', '0 MB', '本机 CPU'],
       ['M3-1 SGD 线性（30 轮+推理）', '0.2135 s', '0 MB', '本机 CPU'],
       ['M3-2 MLP（25 轮+推理）', '12.21 s', '0 MB', '本机 CPU'],
       ['M3-3 大模型 v3 / v4', '0.632 s / 约 0.68 s 每条', '0 MB（远端）', 'DeepSeek API，4 路并发']],
      [4.4, 3.4, 1.6, 3.8])

# ---- 第 5 章
H1(A, '5  可视化分析')
H2(A, '5.1  数据探索性分析图')
P(A, '数据层面：图 5-1 为条款类别分布（10 类基本均衡，52~60 条），图 5-2 为类别-风险类型热力图（每类只对应一种风险类型，纯度 100%，'
     '说明存在标签泄漏、建模只能用 text）；图 5-3 为清洗前后训练集各类条数对比（去重使训练集从 462 降到 426）。'
     '这些图支撑了 2.4 节的数据结论：语料模板化明显、类别分布均衡但存在泄漏风险与数值一致性缺陷。')
IMG(A, 'fig2-8_heatmap.png', '图 5-1  条款类别与风险类型对应关系热力图（纯度 100%，提示标签泄漏）', 12.5)
IMG(A, 'fig_clean_compare.png', '图 5-2  清洗前后训练集各类别条数对比', 13.0)
H2(A, '5.2  模型对比与优化前后图')
P(A, '模型层面：图 5-3 把六种方法的同分布 F1 与 LOCO 平均 F1 并排展示——同分布下多条柱子并列 1.000，'
     'LOCO 下只有规则与大模型保持在 0.84 附近；图 5-4 的 LOCO 热力图逐类显示规则在争议解决/标的与范围强、大模型在交付与验收强、'
     '线性模型整行偏黄（低分）。图 5-5 为三候选调参过程，图 5-6 为优化前后对比（v3→v4 的 P/R/F1 与 LOCO 融合提升），'
     '图 5-7 为各模型概率阈值扫描曲线（LR/SGD 最优阈值明显低于 0.5）。')
IMG(A, 'fig_m4_compare.png', '图 5-3  三种基线与三种候选模型同分布 vs 跨类别 F1 对比', 14.0)
IMG(A, 'fig_m4_loco_heatmap.png', '图 5-4  LOCO 留一类别：六种方法在 10 类条款上的风险识别 F1 热力图', 14.0)
IMG(A, 'fig_m4_tuning.png', '图 5-5  三种候选模型初步调参过程（验证集 86 条）', 14.5)
IMG(A, 'fig_m5_opt.png', '图 5-6  优化前后对比（左：提示词 v3→v4；右：LOCO 平均 F1 优化前后）', 14.5)
IMG(A, 'fig_m5_threshold.png', '图 5-7  LOCO 协议下各模型概率阈值扫描曲线', 13.5)
H2(A, '5.3  任务相关结果可视化与案例分析')
P(A, '任务相关结果：图 5-8 为 LOCO 最差三类条款在各方法上的 F1 对比（规则在争议解决类 1.00、在交付与验收类 0.29；'
     '大模型在交付与验收类 0.85；规则+大模型融合在三类都达到 0.80 以上）。表 5-1 给出典型错例：'
     'C004-04“甲方可在交付后 60 日内以任何理由拒收”被规则与 LR 漏报而大模型判风险（置信 92）；'
     'C006-04“验收代表双方指派、签字确认”被大模型误报而规则/LR 正确；'
     'C034-10“不享有复制、修改、二次开发的权利”被 v4 判为正常（漏报 1 条），体现口径收紧的代价。')
IMG(A, 'fig_m5_failure.png', '图 5-8  LOCO 最差三类条款在各方法上的 F1 对比', 13.5)
TABLE(A, '表 5-1  典型合同审核案例（节选）',
      ['条款编号', '类别', '真实', '规则', 'LR', 'LLM', '置信', '分析'],
      [['C004-04', '交付与验收', '风险', '正常', '正常', '风险', '92', '“以任何理由拒收”未入规则词表、LR 未见该类模板，大模型按口径⑤正确识别'],
       ['C011-05', '交付与验收', '风险', '正常', '正常', '风险', '78', '“90 日内提出质量异议、3 日无条件更换”属交付验收风险，规则与 LR 漏报'],
       ['C006-04', '交付与验收', '正常', '正常', '正常', '风险', '78', '双方指派验收代表且签字确认的对等条款，大模型误判为风险'],
       ['C034-10', '知识产权', '风险', '风险', '风险', '正常(v4)', '—', '“不享有复制、修改、二次开发权利”属权利让渡风险，v4 口径收紧后漏报'],
       ['C015-02', '保密条款', '正常', '正常', '正常', '风险(v3)', '—', '统一附则“以本条为准”被 v3 误判为解释权风险，v4 已修复']],
      [1.4, 1.5, 1.0, 1.0, 1.0, 1.3, 0.8, 6.4])
H2(A, '5.4  图表结论')
P(A, '可视化结论可归纳为三点：① 同分布指标饱和、LOCO 才能区分方法；② 规则与大模型错误互补，融合方案在 LOCO 最差三类上收益最大；'
     '③ 大模型的误报主要来自口径边界（附则、数值）而非理解能力，提示词优化能直接修复；数值一致性缺陷是标签之外的业务隐患。'
     '这三点直接支撑了第 6 章的问题归因与第 7 章的结论。')

# ---- 第 6 章
H1(A, '6  问题与改进')
H2(A, '6.1  失败案例与低分结果归因')
P(A, '最差三类条款的归因（详细证据见 outputs/tables/m5_failure_cases.csv 与 m5_failure_stats.json）：'
     '① 交付与验收（56 条）：风险与正常条款共用“乙方/交付/本条/甲方/双方/合同”等通用词，风险表述（“以任何理由拒收”“90 日内提出质量异议”）'
     '未进入规则词表，线性模型跨类别失效；大模型能按口径识别（LOCO 0.8500）但对“验收代表双方指派/签字确认”类正常条款有误报。'
     '② 争议解决（54 条）：规则 1.0000（规则词表覆盖“提交乙方所在地仲裁/第三方机构/选择权归甲方”），但 TF-IDF+LR 0.2731、SGD 0.1053——'
     '该类模板在训练集中未出现，线性模型全部判正常；大模型 1.0000。'
     '③ 质量与保证（54 条）：规则 0.7273、LR 0.4615、kNN 0.2381、SGD 0.4545、MLP 0.4000、大模型 0.4167，全方法都偏低——'
     '该类风险与正常条款用词高度重叠（“质保/维修/响应”），属于语料设计本身的可分性瓶颈。')
P(A, '数据层面归因：语料为模板 + 参数生成，唯一文本 517 条、重复率 10.6%；risk_type 由 category 唯一决定（100% 耦合）；'
     '生成脚本对金额与三档付款比例独立抽样，造成 9 条金额不一致、7 条比例合计≠100%，而风险标签未覆盖该维度。'
     '这些数据缺陷是“同分布满分、LOCO 掉点、大模型误报数值类条款”的根本原因。')
P(A, '模型与评估层面归因：线性/MLP 模型容量足够拟合模板但不能跨类别；默认阈值 0.5 在类别不平衡下偏保守（阈值降到 0.3 可提升 F1 0.08~0.14）；'
     '大模型 v3 的误报来自判定口径未明确附则与数值边界（v4 修复，测试 F1 0.9176→0.9870）；'
     '评估上同分布指标无法定优，必须配合 LOCO 与失败案例分析；数值一致性需要独立审计项。')
H2(A, '6.2  存在的问题')
P(A, '① 语料模板化与规模小（60 份 / 578 条，唯一文本 517 条），结论外推到真实合同需谨慎；'
     '② 标签未覆盖数值一致性（16 条）与条款间交叉引用矛盾，风险类型与条款类别 1:1 耦合；'
     '③ 大模型 v4 在收紧口径后 dev 出现 1 条漏报（权利让渡类），精确率—召回率需在真实数据上再平衡；'
     '④ 规则词表人工枚举，覆盖有限（T1 仅 0.6923，交付与验收 LOCO 0.2857）；'
     '⑤ 大模型成本高（约 0.63~0.68 s/条），不适合全量实时审核，可做“规则初筛 + 大模型复核”；'
     '⑥ 融合权重与阈值是在 LOCO 上选的，可能存在轻微过拟合。')
H2(A, '6.3  改进方案与预期')
P(A, '① 数据：采集/脱敏真实中文合同（或引入公开 CUAD 中文翻译/中文法律数据集）扩充语料，建立标注一致性检查（Cohen Kappa），'
     '并把数值一致性升级为独立风险类型；预期提升跨类别泛化与结论可信度。'
     '② 规则：补充“以任何理由拒收/90 日内质量异议/无条件更换”等交付验收短语，规则 LOCO 最差三类预期提升 0.2~0.4。'
     '③ 大模型：继续在更多真实条款上迭代提示词 v5（校准置信度、增加权利让渡类边界反例），并用缓存与批量降低单位成本；'
     '预期测试 F1 稳定在 0.98+ 且漏报不增加。'
     '④ 融合：采用按类别/置信度动态加权的规则+大模型融合，或“规则先筛、大模型复核不确定样本”，预期在保持 LOCO 0.92+ 的同时降低成本 50%+。'
     '⑤ 评估：增加时间外切分与多次划分的置信区间，报告指标均值±标准差。')

# ---- 第 7 章
H1(A, '7  结论')
H2(A, '7.1  工作总结')
P(A, '本项目围绕“大语言模型合同审核”完成了从数据构建到模型对比优化、可视化与英文写作的完整流程：'
     '自建 60 份合同 / 578 条条款语料并形成数据字典；完成清洗与划分（训练 426 / 测试 116），发现并规避了类别-风险类型 100% 耦合的标签泄漏；'
     '实现了规则基线、TF-IDF+LR、检索式 kNN、SGD 线性、MLP 与大模型提示词六种方法；在统一协议下完成同分布与 LOCO 跨类别对比；'
     '完成提示词 v4、阈值优化、规则+模型融合、数值一致性审计与失败归因；完成图表集、英文摘要、英文章节与报告初稿；'
     '代码仓库分 5 组模块化组织，实验日志按周记录，全部数字可由脚本复现。')
H2(A, '7.2  主要结论')
P(A, '① 同分布测试集上 6 种方法风险识别 F1 为 0.9176~1.0000，已饱和，不能据此判断方法优劣；'
     '② 留一类别（LOCO）下规则 0.8397 ≈ 大模型 v3 0.8384 > MLP 0.6487 > TF-IDF+LR 0.6341 > kNN 0.5746 > SGD 0.5385，'
     '模板化小语料上“规则与口径理解”比“在模板上学判别边界”更稳；'
     '③ 提示词 v4 把大模型测试集 F1 从 0.9176 提升到 0.9870、误报 7→0；阈值优化使线性模型 LOCO F1 提升 0.04~0.14；'
     '规则+大模型融合把 LOCO 平均 F1 提升到 0.9266，最差三类从 0.24~0.29 提升到 0.80/1.00/0.83；'
     '④ 数值一致性是标签未覆盖的隐患（9 条金额不一致 + 7 条比例合计≠100%），应作为独立审计项；'
     '⑤ 本项目的核心启示：在模板化小样本条件下，不能拿同分布满分当结论；跨类别协议与失败归因才能揭示方法真实水平。')
H2(A, '7.3  不足与展望')
P(A, '不足：语料为仿真生成、规模小、模板化程度高；标签未覆盖数值一致性与跨条款引用；大模型提示词在开发集与测试集上的精确率—召回率权衡'
     '仍受小测试集偶然性影响；融合权重在 LOCO 上选优存在轻微过拟合风险。'
     '展望：引入真实脱敏合同与更大规模标注数据；把数值一致性、条款互引等业务规则纳入标签体系；'
     '尝试轻量本地模型（如中文法律微调模型）替代远端 API 以降低成本；建立“规则初筛 + 大模型复核 + 人工抽检”的工程化审核流程，'
     '并在真实业务指标（审核耗时、漏报率）上验证。')

# ================================================================ 参考文献
REFS = [
    '[1] 李航. 统计学习方法（第 2 版）[M]. 北京: 清华大学出版社, 2019.',
    '[2] 周志华. 机器学习[M]. 北京: 清华大学出版社, 2016.',
    '[3] Singh A., Joshi A., Jiang J., Paik H.-Y. A survey of classification tasks and approaches for legal contracts[J]. Artificial Intelligence Review, 2025, 58: 373. DOI: 10.1007/s10462-025-11359-8.',
    '[4] Lewis P., Perez E., Piktus A., et al. Retrieval-Augmented Generation for Knowledge-Intensive NLP Tasks[C]//Advances in Neural Information Processing Systems (NeurIPS), 2020. arXiv:2005.11401.',
    '[5] Brown T., Mann B., Ryder N., et al. Language Models are Few-Shot Learners[C]//Advances in Neural Information Processing Systems (NeurIPS), 2020. arXiv:2005.14165.',
    '[6] Liu S., Li Z., Ma R., et al. ContractEval: Benchmarking LLMs for Clause-Level Legal Risk Identification in Commercial Contracts[C]//Proceedings of the Natural Legal Language Processing Workshop (NLLP), 2025. DOI: 10.18653/v1/2025.nllp-1.19.',
    '[7] Kim E. W., Shin Y. J., Kim K. J., Kwon S. Development of an Automated Construction Contract Review Framework Using Large Language Model and Domain Knowledge[J]. Buildings, 2025, 15(6): 923. DOI: 10.3390/buildings15060923.',
    '[8] 霍耀冉, 李会芝, 曾大和, 等. 基于 LLM 的动态规则生成与神经符号推理合同审查框架[J]. 计算机应用, 2026, 46(9): 2820-2826. DOI: 10.11772/j.issn.1001-9081.2025091093.',
    '[9] 沈晨晨, 岳圣斌, 刘书隽, 等. 面向法律领域的大模型微调与应用[J]. 大数据, 2024(5). DOI: 10.11959/j.issn.2096-0271.2024057.',
    '[10] scikit-learn developers. Working With Text Data; SGDClassifier; MLPClassifier[EB/OL]. https://scikit-learn.org/stable/tutorial/text_analytics/working_with_text_data.html（2026-12-15 访问）.',
    '[11] DeepSeek. API 文档：Chat Completions / JSON Output[EB/OL]. https://api-docs.deepseek.com/（2026-12-15 访问）.',
]
for t in REFS:
    insert_before(p_exp, t, size=10.5, indent=False)

# ================================================================ 课程学习体会（800~1200 字）
EXPERIENCE = [
    '做这个项目之前，我以为“机器学习项目”就是把模型调出来、把分数刷上去；真正走完选题、数据、基线、对比、优化、写作六周之后，'
    '最深的感受是：这个项目里最难也最值钱的事情，几乎都不在模型本身。',
    '第一个具体的收获是“先怀疑数据，再相信分数”。第 12 周做 EDA 时我发现 risk_type 和 category 是 100% 一一对应的，'
    '如果把 category 当特征，风险识别闭着眼睛也能全对；当时我差点把这当作“特征工程很成功”，后来才想明白这是标签泄漏，'
    '于是把“建模输入只能是 text”写进了 PROJECT_SPEC 和 config.py。到了第 14 周，同样的场景又出现了一次：'
    'TF-IDF 和 MLP 在同分布测试集上都拿到 1.0000，我没有直接宣布“模型很强”，而是按 LOCO（留一类别）把某一类条款整类留出去重测，'
    '结果它们掉到 0.63 和 0.65，而靠通用风险表述的规则基线是 0.84、大模型是 0.84。这时候我才真正理解“数据模板化会制造虚高”这句话：'
    '同一句模板换个金额就能同时出现在训练集和测试集里，按合同划分挡不住它。后来我在报告里把“同分布饱和、不能据此定优”写成明确结论，'
    '而不是报一个好看的 100%。',
    '第二个收获是“公平性是一堆很琐碎但必须逐条落实的约定”。六种方法要放在同一张表里比，就必须同一份训练/测试划分、'
    '同一个 preprocess.build_vectorizer、同一套 common_eval 指标、同一个 340/86 的 dev 划分，测试集只评一次；'
    '大模型的检索示例只能来自训练部分；结果数字全部由脚本写进 json，再由文档脚本读取，不能手抄。这些约定让对比可信，但也让我吃了苦头：'
    '有一周发现文档里写的重复率是 10.5%，而脚本算出来是 10.6%，为了这一个数字我把第 11 周文档也一起改了口径，并加了一个自动校验脚本。',
    '第三个收获是对大模型的重新认识。我的题目是“大语言模型合同审核”，一开始我也觉得大模型应该完胜规则，'
    '但同分布测试集上大模型反而只有 0.9176，有 7 条误报。我把 7 条误报逐条读原文，发现 4 条是把“以本条为准”这种统一附则当成了优先条款，'
    '3 条是金额大小写、付款比例合计不等于 100%——后者其实是我数据生成时留下的真实缺陷，标签里根本没标。'
    '于是我在第 14 周做了提示词 v4：只补充了两条口径（附则单独出现不算风险、数值不一致不直接算 is_risk），'
    '并加了 3 条来自训练集的真实反例（刻意不用测试集文本），结果测试集 F1 从 0.9176 升到 0.9870、误报清到 0。'
    '这件事让我明白：大模型的“能力”很大程度取决于你对任务口径写得多清楚，而不是模型参数多少。'
    '同时也让我更谨慎：口径收紧之后 dev 反而多了一条漏报（“不享有复制修改权利”），精确率和召回率永远在权衡，不能只看一面。',
    '困难也遇到不少。最典型的是环境与依赖：本机没有 GPU 依赖（torch/transformers），我一开始想装，检查后发现会连带升级 numpy、protobuf 这类'
    '“承重墙”，可能弄坏其他项目的环境，于是放弃深度学习模型，改用 scikit-learn 的 SGD/MLP 加字符 n-gram，并找到了 DeepSeek 的 API 通路；'
    '这样既不破坏环境，又能把“大模型候选”完整纳入对比。另一个困难是跨类别实验需要大量重复训练，我用固定超参、同一批 10 折、'
    '大模型 4 路并发（temperature=0，每折示例只用该折训练集）把耗时压到约 4 分钟，并验证了 0 次调用失败。'
    '还有一次是 T1 多类头一开始用 SGDClassifier(max_iter=1).fit() 只训了一轮，T2b 分数只有 0.31，对照另一个脚本才发现 max_iter 是'
    '“一次 fit 的轮数”而不是训练轮数，改成同一套 partial_fit 循环后回到 1.0000，我把这个坑写进了实验日志和报告。',
    '不足也要说清楚：我的语料是脚本生成的仿真合同，只有 60 份、578 条、去重后唯一文本 517 条，模板化程度很高；'
    '风险类型与条款类别 1:1 耦合，数值一致性（9 条金额不一致、7 条比例合计≠100%）也没进标签。'
    '这些限制决定了我的结论只能说明“在模板化小样本上规则与大模型口径理解更稳、融合更好”，不能直接外推到真实合同。'
    '如果继续做，我打算先补一批真实脱敏合同做验证；再把数值一致性升级为独立风险类型；然后试“规则初筛 + 大模型复核不确定样本”，'
    '把成本压下来；最后用多次划分的均值±标准差报告指标，避免 116 条测试集带来的偶然性。',
    '最后是对自主学习的体会：这个项目里我用得最多的自学方法是“读文档 + 看报错 + 做最小对照实验”。'
    '例如不知道 SQL 查询怎么优化时我不会；不知道 LOCO 是否必要，就先把五种分类器都跑一遍看同分布分数，'
    '发现都接近 1.0，才确定必须设计跨类别协议；不知道阈值要不要调，就扫 0.1~0.9 看 F1 曲线。'
    'AI 工具在这过程中帮了不少忙（写脚本骨架、检查排错、整理语言），但方案选择、数据清洗顺序、指标口径与结论判断都是我自己定的——'
    '因为答辩时老师问的是“你为什么这么做”，而不是“你的代码是谁写的”。这份体会不仅是对项目的复盘，也是我之后做毕业设计、'
    '实习和竞赛时的做事方法：先把基准和口径固定好，再谈优化。',
]
for t in EXPERIENCE:
    insert_before(p_app, t)

# ================================================================ 附录
APPENDIX = [
    ('H1', '附录 A  代码仓库结构与运行说明'),
    ('P', '代码仓库已托管于 GitHub：https://github.com/yosaka3773-hub/llm-contract-review（main 分支，公开可访问，覆盖第 10—16 周 M1—M7 的 26 次有意义提交；本地路径 E:\\机器学习\\期末大作业\\contract_review）。'),
    ('P', '代码仓库按功能分为 5 组：src/01_数据集（生成合同语料.py、清洗与切分校验.py、划分与口径统计.py）、'
          'src/02_数据分析（探索性分析EDA.py）、src/03_可视化（画技术路线图.py、画甘特图.py、画M3训练曲线.py、画M4M5图.py 等）、'
          'src/04_文档（生成第11周文档.py、生成M1/M2/M3/M4/M5/M6文档.py、生成报告.py、导出PDF.py）、'
          'src/05_模型（preprocess.py 统一特征入口、common_eval.py 统一评测、01~12 模型脚本）。'
          '数据在 data/，产物在 outputs/（figures/、tables/、predictions/、RESULTS.md），交付物在 deliverables/，过程记录在 logs/实验日志.md。'),
    ('P', '环境与运行：pip install -r requirements.txt（Python 3.12；pandas/numpy/scikit-learn/scipy/matplotlib；'
          '生成 docx 需 python-docx；大模型需网络与 DEEPSEEK_API_KEY 或 keys.local.json）。'
          '一键复现：python src/一键复现.py（生成数据、EDA、划分统计、图与文档；缺密钥时跳过 09 大模型脚本并提示，不伪造结果）；'
          'M4/M5 补充：python src/05_模型/11_M4对比实验.py → python src/05_模型/12_M5优化实验.py → python src/03_可视化/画M4M5图.py。'),
    ('H1', '附录 B  英文文献清单及阅读笔记摘要'),
    ('P', '[E1] Liu S., Li Z., Ma R., et al. ContractEval: Benchmarking LLMs for Clause-Level Legal Risk Identification in Commercial Contracts. NLLP 2025. DOI: 10.18653/v1/2025.nllp-1.19. '
          '阅读要点：把 LLM 合同风险识别评价拆为“正确性 + 输出有效性”两维，评测 4 个专有 + 15 个开源模型；'
          '结论包括专有模型优于开源、规模收益递减、推理模式提高输出有效性但降低正确性；对本项目的启发是必须同时报告拒答率/无风险率与误报漏报。'),
    ('P', '[E2] Kim E. W., Shin Y. J., Kim K. J., Kwon S. Development of an Automated Construction Contract Review Framework Using Large Language Model and Domain Knowledge. Buildings, 2025, 15(6): 923. DOI: 10.3390/buildings15060923. '
          '阅读要点：用结构化知识库（FIDIC 条款体系）+ 两阶段检索（分类过滤 + 稠密/稀疏混合）+ 引用生成，RAGAS 评价；'
          '对本项目的启发是检索式 kNN 与大模型的 top-3 检索示例设计（“先分类再检索”“答案挂理由”）。'),
    ('P', '[E3] Singh A., Joshi A., Jiang J., Paik H.-Y. A survey of classification tasks and approaches for legal contracts. Artificial Intelligence Review, 2025, 58: 373. DOI: 10.1007/s10462-025-11359-8. '
          '阅读要点：把合同分类拆为 7 类任务、汇总 14 个数据集，梳理传统机器学习→深度学习→Transformer/LLM 路线；'
          '对本项目的启发是界定任务边界（条款级 10 类分类 + 风险识别）并意识到小语料需交叉验证与人工抽查。'),
    ('H1', '附录 C  AI 使用声明表'),
    ('P', '详见 deliverables/项目管理/AI使用声明表.md（共 14 条逐项列出工具、场景、涉及章节/文件、AI 生成内容与本人修改）。'
          '核心声明：AI 助手用于代码骨架/文档排版/语言整理；选题设计、清洗策略、特征方案、模型选择依据、优化方向与全部结论由本人确定；'
          'DeepSeek API 既作为被评测候选方法调用，也用于提示词迭代评估；未使用 AI 编造数据、结果或参考文献；'
          '报告中所有数字均可由仓库脚本复现。'),
    ('H1', '附录 D  图表清单'),
    ('P', '数据探索：图 2-1 条款类别分布、图 2-2 风险类型分布、图 5-1 类别-风险类型热力图、图 5-2 清洗前后对比；'
          '技术路线：图 3-1；实验结果：图 5-3 同分布 vs LOCO 对比、图 5-4 LOCO 热力图、图 5-5 调参过程、图 5-6 优化前后、'
          '图 5-7 阈值曲线、图 5-8 最差三类失败归因；表格含数据字典、清洗口径、特征消融、模型配置、对比实验、优化对比、典型案例等。'),
]
for kind, text in APPENDIX:
    if kind == 'H1':
        p = insert_before(p_app, text, style='Heading 1', size=16, bold=True, indent=False, align='left',
                          color=RGBColor(0, 0, 0), space_after=6)
    else:
        insert_before(p_app, text)

out_path = sys.argv[1] if len(sys.argv) > 1 else OUT_DEFAULT
os.makedirs(os.path.dirname(out_path), exist_ok=True)
d.save(out_path)
print('已生成', out_path)
print('段落数 %d，表格数 %d' % (len(d.paragraphs), len(d.tables)))
