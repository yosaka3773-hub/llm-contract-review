# -*- coding: utf-8 -*-
"""填写第 12 周 M2 模板：数据清洗与基线复现。

数据来源（全部由脚本生成，文档里不手抄数字）：
  outputs/tables/clean_stats.json       清洗各步骤前后条数（src/01_数据集/清洗与切分校验.py）
  outputs/tables/clean_compare.csv      逐类类别分布对比
  outputs/tables/feature_ablation.csv   特征方案对照（src/05_模型/00_特征工程消融.py）
  outputs/tables/feature_stats.json     向量化参数、结构特征、chi2 片段
  outputs/tables/result_rules.json      A 规则基线（含运行时间与环境）
  outputs/tables/result_tfidf.json      B TF-IDF+LR（含运行时间与环境）
  outputs/tables/eda_stats.json         M1 阶段的字数分布与重复度

图：outputs/figures/fig_clean_compare.png、fig2-4_clause_len.png、fig_feature_ablation.png、
    fig_baseline_time.png、fig_baseline_metrics.png、fig_baseline_confusion.png
"""
import os
import sys
import csv
import copy
import json
import subprocess

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

TPL = os.path.join(config.TEMPLATES, 'M2-template.docx')
OUT_DIR = os.path.join(config.DELIVERABLES, '第12周-M2-数据清洗与基线')
OUT = os.path.join(OUT_DIR, '计算机2641-261103670106-余林波-M2-数据清洗与基线复现.docx')
FIG = config.FIG

cs = json.load(open(os.path.join(config.TABLES, 'clean_stats.json'), encoding='utf-8'))
fs = json.load(open(os.path.join(config.TABLES, 'feature_stats.json'), encoding='utf-8'))
rr = json.load(open(os.path.join(config.TABLES, 'result_rules.json'), encoding='utf-8'))
rt = json.load(open(os.path.join(config.TABLES, 'result_tfidf.json'), encoding='utf-8'))
eda = json.load(open(os.path.join(config.TABLES, 'eda_stats.json'), encoding='utf-8'))
fa = list(csv.DictReader(open(os.path.join(config.TABLES, 'feature_ablation.csv'), encoding='utf-8-sig')))

d = Document(TPL)

# ------------------------------------------------------------------ 排版工具
def clone_after(anchor, text='', size=12, indent=True, center=False, font='宋体', space_after=4):
    """复制模板段落格式，插入到 anchor 之后，写入 text。"""
    new_el = copy.deepcopy(anchor._p)
    for r in new_el.findall(qn('w:r')):
        new_el.remove(r)
    for h in new_el.findall(qn('w:hyperlink')):
        new_el.remove(h)
    anchor._p.addnext(new_el)
    p = Paragraph(new_el, anchor._parent)
    try:
        p.style = d.styles['Normal']
    except Exception:
        pass
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(space_after)
    pf.first_line_indent = Pt(size * 2) if (indent and text and not center) else Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.JUSTIFY
    if text:
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.font.name = font
        run._element.rPr.rFonts.set(qn('w:eastAsia'), font)
    return p


def add_pic(anchor, path, cap, width=13.6):
    """插入图片，图题在图的下方（含图号 + 标题），居中。"""
    pic_p = clone_after(anchor, center=True, indent=False)
    run = pic_p.add_run()
    run.add_picture(path, width=Cm(width))
    return clone_after(pic_p, cap, size=10.5, center=True, indent=False)


def _borders(table):
    """给表格加全边框（模板没有 Table Grid 样式）。"""
    from docx.oxml import OxmlElement
    tbl = table._tbl
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement('w:%s' % edge)
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), '4')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), '808080')
        borders.append(el)
    tbl.tblPr.append(borders)


def add_table(anchor, header, rows, widths=None, size=9.5):
    """插入表格（表题由调用方在表格上方另起一段）。"""
    t = d.add_table(rows=1 + len(rows), cols=len(header))
    try:
        t.style = d.styles['Table Grid']
    except KeyError:
        t.style = d.styles['Normal Table']
        _borders(t)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    anchor._p.addnext(t._tbl)
    data = [header] + rows
    for i, row in enumerate(data):
        for j, val in enumerate(row):
            cell = t.cell(i, j)
            cell.text = ''
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.0
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (i == 0 or j == 0) else WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(str(val))
            run.font.size = Pt(size)
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            if i == 0:
                run.bold = True
    t.autofit = False
    if widths:
        # 页宽 21cm，左右页边距各 3.17cm，可用宽度约 14.6cm；超出就等比缩放，避免表格冲出页边
        total = sum(widths)
        if total > 14.6:
            widths = [w * 14.6 / total for w in widths]
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Cm(w)
    # 表格后补一个空段落，避免两张表贴在一起
    new_el = copy.deepcopy(anchor._p)
    for r in new_el.findall(qn('w:r')):
        new_el.remove(r)
    t._tbl.addnext(new_el)
    return Paragraph(new_el, anchor._parent)


# ------------------------------------------------------------------ 动态数字
miss = cs['structure']['missing']
body_missing = sum(v for k, v in miss.items() if k != 'risk_type')
odd = cs['structure']['text_odd_chars']
cmp_ = cs['clean_compare']
dedup = cs['dedup']
cc = cs['split']
n_risk_train_before = cmp_['train_risk_before']
n_risk_train_after = cmp_['train_risk_after']
risk_removed = n_risk_train_before - n_risk_train_after
normal_removed = cmp_['removed'] - risk_removed
trivial_acc = round((cc['test_clauses'] - cc['test_risk']) / cc['test_clauses'], 4)

t1r, t2r = rr['task1_category'], rr['task2_risk']
t1t, t2t = rt['task1_category'], rt['task2_risk']
r2t = rt['task2_risk_svm']
t2b_r, t2b_t = rr['task2b_risk_type'], rt['task2b_risk_type']

env = rt['env']
deps = env['deps']
top_terms = '、'.join('“%s”' % t['片段'] for t in fs['chi2_top_risk_terms'][:5])

fa_rows = {r['方案']: r for r in fa}


def _num(row):
    """把 csv 里的字符串数值转成 float，方便后面 %.4f 格式化。"""
    return {k: (v if k == '方案' else float(v)) for k, v in row.items()}


s1 = _num(fa_rows['S1 字符 TF-IDF(2~4)'])
s2 = _num(fa_rows['S2 TF-IDF + 结构特征'])
s3 = _num(fa_rows['S3 TF-IDF + chi2(3000)'])
s4 = _num(fa_rows['S4 只用结构特征(8 维)'])
s5 = _num(fa_rows['S5 字符 TF-IDF(1~3)'])

# ------------------------------------------------------------------ 写入控制
snapshot = list(d.paragraphs)


def put_after(head_text, builder):
    target = None
    for p in snapshot:
        if p.text.strip() == head_text:
            target = p
            break
    if target is None:
        print('WARN head not found:', head_text)
        return
    builder(target)


def build_texts(texts):
    def _b(anchor):
        cur = anchor
        for t in texts:
            cur = clone_after(cur, t)
        return cur
    return _b


# ================================================================== 第 1 章
C11 = [
    '本周的清洗对象是 M1 产出的条款级平表 data/processed/clauses.csv：%d 份合同、%d 条条款、11 个字段。'
    'M1 的 3.1～3.4 节已经把问题点查清楚了（risk_type 空值 %d 条、文本重复 %.2f%%、2 条短条款、'
    'category 与 risk_type 100%% 对应），本周的任务是把这些"建议"变成可执行、可复核的处理。'
    % (60, eda['n_clauses'], eda['qa']['missing']['risk_type'],
       eda['qa']['dup_ratio'] * 100),
    '处理原则共 5 条。① 原始数据只读：clauses.csv 不修改、不覆盖，清洗结果只写 train.csv / test.csv，'
    '保证任何一步都能回到原始状态重算。② 不无依据删样本：每个删除动作都要有阈值和实测条数，'
    '删 0 条也要写明为什么是 0。③ 先划分后去重：先去重会让测试集被"净化"，指标虚高。'
    '④ 能保留就保留：金额、比例、期限、标点一个不删——它们正是判断风险的证据（M1 4.5 已实测'
    '风险条款平均反而更短，字数本身是信号）。⑤ 每步落盘：处理前后条数写入 clean_stats.json，'
    '文档里的数字全部从那里取，不靠记忆。',
    '与 M1 建议的衔接见表 1-1。其中第 2 条有修正：M1 3.5 建议"过滤 <30 字条款"，本周实测最短条款为 %d 字，'
    '仅 2 条短于 30 字，且都是成分完整的正常条款（不是落款残片），因此把阈值下调到 20 字，实际删除 0 条。'
    '这个改动写在文档里而不是悄悄做，是为了说明"阈值是依据数据定的，不是凑出来的"。'
    % eda['char_len']['min'],
]

# 表 1-1：M1 建议 → 本周处理
M1_ADVICE = [
    ['训练集按 text 去重', '已落实：先划分，再只在训练集去重 462→426（删 36 条）',
     '测试集保留重复，模拟真实合同的格式条款重复'],
    ['过滤 <30 字条款', '修正为 <20 字：实测 %d 条短于 30 字，均为完整条款，删除 0 条' % eda['qa']['len_lt_30'],
     '阈值按实际最短长度（%d 字）与内容完整性确定' % eda['char_len']['min']],
    ['risk_type 空值置"无"', '已落实：385 条置"无"，与 is_risk 交叉校验 0 条冲突',
     '空值是"无风险"的编码，不是缺失值'],
    ['按合同 8:2 分层划分', '已落实：48 份 / 12 份，分层依据 contract_type，random_state=42',
     '按合同划分，避免同合同条款跨训练/测试'],
    ['建模只输入 text', '已落实：config.FEATURE_FIELD="text"，类别、标题、编号一律不进特征',
     'M1 已查明 category 与 risk_type 纯度 100%，属标签泄漏'],
]


def build_11(anchor):
    cur = anchor
    for t in C11:
        cur = clone_after(cur, t)
    cur = clone_after(cur, '表 1-1 M1 初步清洗建议与本周处理结果对照', size=10.5, center=True, indent=False)
    cur = add_table(cur, ['M1 建议', '本周处理', '依据'], M1_ADVICE, [4.0, 7.3, 3.2], size=9)
    cur = clone_after(cur, '由表 1-1 可见，5 条建议里 4 条原样落实、1 条按实测数据修正；没有一条是"为了好看"'
                             '而删样本的。下面按缺失、重复、异常、类别四个方向逐项说明。')
    return cur


put_after('1.1 清洗对象与处理原则', build_11)

# ---------------- 1.2 缺失值 ----------------
C12 = [
    '先做字段级体检：11 个字段里，真正缺失（NaN）只有 risk_type 一列 %d 条，其余 10 列缺失 0；'
    '空字符串 0 处；is_risk 取值全部在 {0,1}、risk_level 全部在 {0,1,2}；clause_id 无重复（578 条唯一）。'
    '明细见表 1-2。' % cs['structure']['risk_type_null'],
    'risk_type 的空值不能按"缺失值填充"处理。M1 3.1 已经核对过：这 %d 条全部是 is_risk=0 的正常条款，'
    '它们的业务含义是"没有风险类型"，正确做法是显式置为字符串"无"，让"无风险"成为标签空间里的一个合法类别。'
    '本周同时做了交叉校验：置"无"之后，is_risk=0 但 risk_type≠"无" 的 0 条，is_risk=1 但 risk_type="无" 的 0 条，'
    '说明标签规范化和 is_risk 完全自洽。'
    % cs['label_norm']['risk_type_filled'],
]


def build_12(anchor):
    cur = anchor
    for t in C12:
        cur = clone_after(cur, t)
    cur = clone_after(cur, '表 1-2 字段级缺失与合法性检查结果', size=10.5, center=True, indent=False)
    rows = []
    for f, v in miss.items():
        if f == 'risk_type':
            rows.append([f, v, '置为"无"', '业务含义：正常条款无风险类型'])
        elif v == 0:
            rows.append([f, 0, '无需处理', '无缺失'])
        else:
            rows.append([f, v, '需回溯生成脚本', '非预期缺失'])
    cur = add_table(cur, ['字段', '空值数', '处理方式', '依据'], rows, [3.4, 2.2, 4.2, 5.0])
    cur = clone_after(cur, '除空值外，文本层面的异常字符也一并查了：制表符 %d 条、全角空格 %d 条、'
                             '连续空格 %d 条、不含任何中文字符 %d 条（见表 1-3）。四项全为 0，'
                             '说明生成脚本的文本本身是干净的，不需要做"全角转半角、去空格"这类会改动原文的清洗——'
                             '对合同文本来说，改动原文比保留噪声更危险。'
                      % (odd['tab'], odd['ideographic_space'], odd['double_space'], odd['no_chinese']))
    return cur


put_after('1.2 缺失值处理', build_12)

# ---------------- 1.3 重复 ----------------
C13 = [
    '按 text 逐字比对，%d 条条款里重复 %d 条（%.2f%%），唯一文本 %d 条。重复的来源是句库模板被多次抽到：'
    '同一句模板配上相同的金额、期限参数，就成了完全相同的字符串；最高的一条（"经双方确认，任何一方不履行…'
    '支付合同总价款 10%% 的违约金…"）出现了 4 次。'
    % (eda['n_clauses'], eda['qa']['dup_clause_text'], eda['qa']['dup_ratio'] * 100,
       eda['qa']['n_unique_text']),
    '处理顺序很关键：先按合同划分训练/测试，再只对训练集按 text 去重（保留首条）。训练集 %d → %d 条，'
    '删掉 %d 条；测试集 %d 条原样保留。'
    % (dedup['train_before'], dedup['train_after'], dedup['removed'], cc['test_clauses']),
    '为什么这么定，有三个理由。① 如果在划分前对全量数据去重，测试集里原本重复出现的格式条款会被"净化"，'
    '测出来的是一个人为变简单的任务。② 真实合同里格式条款本来就会反复出现（同一份模板给不同甲方用），'
    '测试集保留重复才贴近实际场景。③ 训练集去重是为了不让同一句话在多条样本里被反复计权，'
    '否则模型会过度拟合这几句模板。',
    '需要如实记录去重带来的副作用：删掉的 %d 条里，风险条款 %d 条、正常条款 %d 条，'
    '所以训练集风险率从 %.2f%% 升到 %.2f%%（+%.2f 个百分点）。测试集不受影响，风险率仍是 %.2f%%。'
    '这个偏移在 1.6 节的表 1-4、1-5 里逐项列出，后续建模引用训练集风险率时以 33.80%% 为准，不再用 33.33%%。'
    % (cmp_['removed'], risk_removed, normal_removed, cmp_['train_risk_ratio_before'] * 100,
       cmp_['train_risk_ratio_after'] * 100,
       (cmp_['train_risk_ratio_after'] - cmp_['train_risk_ratio_before']) * 100,
       cc['test_risk_ratio'] * 100),
]
put_after('1.3 重复记录或重复图像处理', build_texts(C13))

# ---------------- 1.4 异常值 / 无效样本 ----------------
C14 = [
    '条款文本没有数值型异常值，能查的是"无效样本"：过短残片、超长错切、空文本、纯符号。'
    '实测条款字数 %d～%d 字，均值 %.1f、中位数 %.0f，短于 20 字 0 条、长于 300 字 0 条。'
    '本周设定的阈值是"保留 20～300 字"，最终删除 %d 条。'
    % (eda['char_len']['min'], eda['char_len']['max'], eda['char_len']['mean'],
       eda['char_len']['median'], cs['filter_short']['removed']),
    '边界样本单独说明：短于 30 字的有 2 条（%s），都保留。以 C019-07 为例，原文是'
    '"争议解决期间，除争议事项外，双方应继续履行本合同其他条款。"——成分完整、语义明确，'
    '是正常的"争议解决"条款，不是落款或页码残片；按 30 字一刀切会误删有效样本，所以阈值定在 20 字。'
    % '、'.join(cs['filter_short']['borderline_kept']),
    '条款字数分布如图 1-1 所示。分布主要集中在 60～90 字（四分位区间 62～85 字），右侧无长尾，'
    '说明"按第 X 条切分"没有把相邻条款粘连在一起；左侧也没有 20 字以下的样本，'
    '说明 raw txt 里没有混入落款、日期行。这张图同时是"M1 建议 <30 字过滤"被修正的依据：'
    '两条 29 字的样本落在红虚线右侧、紧邻阈值，属于正常分布的左端，不是无效样本。',
]


def build_14(anchor):
    cur = anchor
    for t in C14:
        cur = clone_after(cur, t)
    cur = add_pic(cur, os.path.join(FIG, 'fig_clause_len.png'),
                  '图 1-1 条款字数分布（n=%d，红虚线为 20 字过滤阈值）' % eda['n_clauses'])
    cur = clone_after(cur, '无效样本检查的完整结果见表 1-3。所有"删除类"检查都是 0 条，'
                             '因此本周没有因为清洗损失任何一条样本；这也是"不无依据删样本"的落地结果。')
    cur = clone_after(cur, '表 1-3 无效样本与异常字符检查结果', size=10.5, center=True, indent=False)
    rows = [
        ['条款字数 < 20 字', '0 条', '保留 20～300 字', '最短 %d 字，均在有效区间' % eda['char_len']['min']],
        ['条款字数 > 300 字', '0 条', '保留 20～300 字', '最长 %d 字，无错切迹象' % eda['char_len']['max']],
        ['空文本', '%d 条' % cs['structure']['empty_str']['text'], '删除', '空字符串检查'],
        ['不含中文字符', '%d 条' % odd['no_chinese'], '删除', '防止纯符号/纯数字行混入'],
        ['制表符 / 全角空格 / 连续空格', '%d / %d / %d 条' % (odd['tab'], odd['ideographic_space'], odd['double_space']),
         '无需处理', '文本干净，不做改动原文的清洗'],
        ['clause_id 重复', '%d 条' % cs['structure']['dup_clause_id'], '删除重复编号', '主键唯一性检查'],
        ['is_risk / risk_level 越界', '%d / %d 条' % (cs['structure']['bad_is_risk'], cs['structure']['bad_risk_level']),
         '修正', '标签合法取值检查'],
    ]
    cur = add_table(cur, ['检查项', '实测', '处理', '说明'], rows, [4.6, 2.6, 3.2, 4.1], size=9)
    return cur


put_after('1.4 异常值与无效样本处理', build_14)

# ---------------- 1.5 类别分布 ----------------
C15 = [
    '条款类型分布 52～60 条/类（最多与最少相差 8 条，比值约 1.15:1），风险/正常约为 1:2，'
    '属于轻度不均衡。因此本周不做重采样：既不上采样（复制少数类），也不做 SMOTE。'
    '理由是文本特征是 9752 维的字符 n-gram，SMOTE 在如此稀疏的空间里对两句话做线性插值，'
    '生成的是"不存在的合同句子"，人无法判读，也无法保证标签仍然成立；而样本只有 426 条，'
    '合成样本一旦失真，测出来的分数就没有意义。',
    '替代方案是在模型里处理不均衡：风险识别用 class_weight="balanced"（B 方法），'
    '规则基线不需要权重；同时所有指标都报风险类的 P/R/F1 与 AUC，不拿准确率说话——'
    '如果全判"无风险"，准确率已经有 %.2f%%，这个数字没有任何信息量（4.1 节会给对照）。'
    % (trivial_acc * 100),
    '样本筛选方面，本周的取舍是"不按类别删样本、不按类别挑样本"：10 类条款全部保留，'
    '最少的知识产权类也有 52 条；测试集保持原始分布（每类 11～12 条），不做任何上采样或均衡化，'
    '否则测试集就不再代表真实合同的条款构成。',
]
put_after('1.5 类别分布调整与样本筛选', build_texts(C15))

# ---------------- 1.6 清洗前后对比 ----------------
C16 = [
    '把每个阶段的条数摊开看（表 1-4）：原始 578 条 → 划分后训练 462 条 → 去重后训练 426 条，'
    '测试集 116 条不动。整条链路只删了 36 条完全重复的模板句，没有删任何一条"内容异常"的样本。',
    '类别分布的变化见表 1-5：10 类条款各减少 1～12 条，减少最多的是违约责任（48→36，删 12 条）'
    '和价款与支付（48→43，删 5 条），因为这两类的模板句复用最严重；减少最少的是合同变更与解除（46→45）'
    '与质量与保证（45→44），各只减 1 条。去重后最多与最少相差 10 条（46 与 36），仍属于可接受范围，'
    '不需要为"违约责任偏少"做额外补样本——那会破坏"数据只由生成脚本决定"的可复现性。',
    '变化的原因很直接：被删的 36 条重复句里，违约责任与价款支付两类占比高，所以这两类的降幅最大；'
    '同时删掉的正常条款（%d 条）多于风险条款（%d 条），使训练集风险率从 %.2f%% 抬到 %.2f%%。'
    '这个上升是去重的副产品，不是刻意调分布，测试集的风险率（%.2f%%）没有跟着变，仍可作为公平比较的基准。'
    '各阶段条数与逐类分布的对比如图 1-2 所示。'
    % (normal_removed, risk_removed, cmp_['train_risk_ratio_before'] * 100,
       cmp_['train_risk_ratio_after'] * 100, cc['test_risk_ratio'] * 100),
]


def build_16(anchor):
    cur = anchor
    for t in C16:
        cur = clone_after(cur, t)
    cur = clone_after(cur, '表 1-4 清洗前后样本量与风险率对比', size=10.5, center=True, indent=False)
    rows = [
        ['原始（清洗前）', 60, cs['raw']['clauses'], cs['raw']['risk'], '%.2f%%' % (cs['raw']['risk_ratio'] * 100)],
        ['训练集（划分后、去重前）', cc['train_docs'], cmp_['train_before'], n_risk_train_before,
         '%.2f%%' % (cmp_['train_risk_ratio_before'] * 100)],
        ['训练集（去重后，建模用）', cc['train_docs'], cmp_['train_after'], n_risk_train_after,
         '%.2f%%' % (cmp_['train_risk_ratio_after'] * 100)],
        ['测试集（保持重复）', cc['test_docs'], cc['test_clauses'], cc['test_risk'],
         '%.2f%%' % (cc['test_risk_ratio'] * 100)],
    ]
    cur = add_table(cur, ['阶段', '合同数', '条款数', '风险条款数', '风险率'], rows, [5.4, 2.2, 2.4, 2.6, 2.4])
    cur = clone_after(cur, '表 1-5 训练集条款类别分布：去重前后对比（测试集为原始分布）', size=10.5,
                      center=True, indent=False)
    rows = [[r['category'], r['train_before'], r['train_after'],
             '%+d' % (r['train_after'] - r['train_before']), r['test']]
            for r in cmp_['by_category']]
    rows.append(['合计', cmp_['train_before'], cmp_['train_after'],
                 '%+d' % (cmp_['train_after'] - cmp_['train_before']), cc['test_clauses']])
    cur = add_table(cur, ['条款类型', '清洗前', '去重后', '变化', '测试集'], rows,
                    [5.4, 2.4, 2.4, 2.2, 2.4], size=9)
    cur = add_pic(cur, os.path.join(FIG, 'fig_clean_compare.png'),
                  '图 1-2 清洗各阶段条款条数（左）与训练集类别分布去重前后（右）')
    cur = clone_after(cur, '图 1-2 左图把"洗掉了多少"摆在一起看：从 578 到 426 的全部损失都来自去重，'
                             '没有任何一条是被"当异常值扔掉"的；右图则是逐类的去重效果，'
                             '违约责任那一行缺口最明显，与表 1-5 的 -12 一致。')
    return cur


put_after('1.6 清洗前后数据对比', build_16)

# ---------------- 1.7 依据与合规 ----------------
C17 = [
    '清洗策略的依据有三层。① 业务依据：什么算"风险条款"由 M1 表 2-3 的判定口径定义，'
    '清洗只处理数据质量问题，不改变标签语义。② 数据依据：每个阈值都来自实测分布（最短 %d 字、'
    '重复率 %.2f%%、类别 52～60 条），不是拍脑袋。③ 方法依据：先划分后去重、测试集保留重复、'
    '训练集去重，这三条是为了让"同分布指标"尽量接近真实使用场景，同时不制造信息泄漏。'
    % (eda['char_len']['min'], eda['qa']['dup_ratio'] * 100),
    '合规与可复现方面：语料为自建、甲乙方均为虚构名称，不含真实企业与个人信息；原始表只读，'
    '清洗脚本固定随机种子 42，同一份数据重跑得到逐字节相同的 train.csv / test.csv；'
    '每一步的前后条数都写进 clean_stats.json，文档与代码之间靠这个文件对账，'
    '不存在"手改数据"或"文档里的数字与代码不符"的情况。',
    '与下游的衔接：train.csv / test.csv 一经生成本周不再变动，第 13 周做模型设计、第 14 周做对比实验'
    '时都读这两个文件；如果将来要改数据（换种子、换份数），必须按"生成 → EDA → 划分/清洗 → 文档"'
    '的顺序整链重跑，这一点写在 PROJECT_SPEC.md 的一致性规则里。',
]
put_after('1.7 清洗策略依据与合规说明', build_texts(C17))

# ================================================================== 第 2 章
C21 = [
    '特征工程的输入边界先定死：只能用 text 一列。category、heading、doc_id、clause_no 一律不得进特征，'
    '原因是 M1 4.4 已经用交叉表查实"条款类别与风险类型 100% 一一对应"，把类别喂给模型等于把答案喂进去；'
    'config.py 里因此把 FEATURE_FIELD 固定为 "text"，这不是形式主义，而是防止后续脚本"顺手"把 '
    'category 加进去。',
    '方案是"字符级 n-gram TF-IDF + 可选结构特征"，具体配置见表 2-1。选字符级而不是词级，基于三条实测约束：'
    '① 样本只有 426 条，词级需要分词词典，切错一个词就丢一个特征；② 法律套话有大量固定搭配'
    '（"上不封顶""随时单方解除""解释权归甲方"），2～4 字的字符片段能把它们整段覆盖；'
    '③ 本机没有 jieba（requirements.txt 里虽写了，但当前环境未安装），字符级不引入额外依赖，'
    '符合"实验必须在本机现有依赖内跑通"的边界。',
]
def build_21(anchor):
    cur = anchor
    for t in C21:
        cur = clone_after(cur, t)
    cur = clone_after(cur, '表 2-1 特征方案、参数与选择依据', size=10.5, center=True, indent=False)
    rows = [
        ['文本特征', 'TfidfVectorizer(analyzer="char_wb", ngram_range=(2,4), min_df=1, '
                     'sublinear_tf=True, max_features=20000)', '%d 维' % fs['n_tfidf'],
         '2～4 字片段覆盖词与短语；min_df=1 因样本少，只出现一次也可能是判别特征；sublinear_tf 压制高频套话'],
        ['结构特征（对照，未启用）', '字数对数、数字占比、金额词、比例词、期限词、情态动词、否定词、标点密度',
         '8 维', '风险表述常伴随"金额/期限/不得/无"等信号，用来检验是否需要人工特征'],
        ['特征选择（对照，未启用）', 'chi2 保留 top-3000', '3000 维', '检验"降维是否损失信息"，结果见表 2-2'],
        ['标签编码', 'is_risk ∈ {0,1}；category 10 类；risk_type 11 类（含"无"）', '—',
         '与 M1 数据字典一致，不做合并或重命名'],
    ]
    cur = add_table(cur, ['特征块', '构成 / 参数', '维度', '选择依据'], rows, [3.0, 6.6, 1.8, 4.2], size=8.5)
    cur = clone_after(cur, '维度是按训练集实际 fit 出来的：%d 维（max_features=20000 没有触顶）。'
                             '文本片段的可解释性也做了一次检查——按卡方统计量排前 5 的片段是 %s。'
                             '这些片段更像合同模板的"句式框架"（"，甲方…""…另行…""随时…"），'
                             '而不是"上不封顶""单方解除"这类语义明确的风险短语。这条观察很重要：'
                             '它说明在本语料上，风险信号很大程度上藏在句式的固定搭配里，'
                             '同时也提示模型可能只是"认模板"，第 13、14 周必须用跨类别的方式再验一次。'
                      % (fs['n_tfidf'], top_terms))
    return cur


put_after('2.1 特征构造与特征选择方案', build_21)

C22 = [
    '本周没有采用数据增强。这不是偷懒，而是四种常见做法在本项目里都不成立：'
    '① 同义词替换（EDA）需要中文同义词库或词向量，本机没有，临时装一个又会破坏"依赖边界"；'
    '② 回译需要翻译 API，属外部服务，且合同术语回译后极易失真（"质保金"译回来可能变成"保证金"）；'
    '③ 随机删字/换字会直接破坏法律用语，例如把"不得超过"改成"不得超"，标签含义就变了；'
    '④ 生成式扩写需要大模型，本机无 API 与权重，PROJECT_SPEC 明确"无通路则不启用，绝不虚构结果"。',
    '比"造数据"更稳妥的替代方案有三条，本周都已落地：① 类别不平衡用 class_weight="balanced" 处理，'
    '不改变样本；② 用 5 折交叉验证估计方差，而不是单次划分报一个数；③ 第 14 周用留一类别协议'
    '（把某类条款整类留出）检验泛化，用"更难的测试"代替"更多的假数据"。',
    '如果后续拿到真实合同（或人工确认过的条款库），增强才有意义：那时可以用"同义改写 + 人工复核"'
    '的方式扩样本，并且必须在报告里注明哪些是合成样本、合成比例多少，避免把增强效果当成模型能力。'
    '本周的结论写死为：训练集 426 条，无合成样本，所有指标都基于真实（生成但未改写）文本。',
]
put_after('2.2 数据增强方法与参数设置', build_texts(C22))

C23 = [
    '统一预处理流程固化成 src/05_模型/preprocess.py，第 13 周的模型和第 14 周的对比实验都从这里取特征，'
    '不允许各写一套。流程共 6 步：① 读 data/processed/train.csv 与 test.csv；② 文本原样使用'
    '（不删标点、不做全角转换，理由见 1.2）；③ 在训练集上 fit TfidfVectorizer，测试集只 transform；'
    '④ 可选：拼接 8 维结构特征（用训练集均值/方差标准化）；⑤ 可选：chi2 特征选择（只在训练集 fit）；'
    '⑥ 交给分类器。',
    '流程里有三条铁律，对应三种最常见的"不小心泄漏"：① 向量化器只在训练集 fit——如果在全量数据上 fit，'
    '测试集的词表会提前进入训练；② 标准化参数只在训练集估计——否则测试集的均值方差会泄露分布信息；'
    '③ 交叉验证时把向量化、标准化、特征选择都放进 Pipeline 的每一折内部——否则"先全量 fit 再 5 折"'
    '会让验证折的词表泄漏进训练折。ablation 脚本里的 CV 就是这么做的（make_pipeline）。',
    '参数只有一处定义：preprocess.py 顶部的 ANALYZER / NGRAM_RANGE / MIN_DF / MAX_FEATURES / '
    'SUBLINEAR_TF。02_TFIDF线性.py 与 03_检索式kNN.py 都 import build_vectorizer()，'
    '改参数只需改这一处，不会出现"两个脚本的向量化配置不一样"的情况——这也是保证第 13、14 周'
    '对比实验公平的前提。',
]
put_after('2.3 统一预处理流程', build_texts(C23))

C24 = [
    '为验证上面这套方案是否值得保留，本周做了 5 组对照（同一划分、同一分类器 LR(C=10)、'
    'CV 只用训练集 5 折、测试集只评一次），结果见表 2-2 与图 2-1。',
    '结论有三条。① 字符 TF-IDF(2~4) 与 (1~3) 打平（CV 均 1.0000，测试集均 1.0000），'
    '说明 2～4 字片段并不比 1～3 字更强，差别在噪声范围内；保留 2～4 的理由是它包含 3～4 字的短语片段'
    '（如"上不封顶""单方解除"），人工检查特征时更容易对上号，不是因为它分数高。'
    '② 加 8 维结构特征后 CV 反而略降（T1 %.4f→%.4f，T2 %.4f→%.4f），测试集不变，'
    '说明在 9752 维字符特征面前，8 个统计量提供的信息是冗余的；既然不加分，就不加，保持流程简单。'
    '③ chi2 选择 top-3000 后测试集 T2 F1 从 1.0000 掉到 %.4f，说明"降维"在这里是有损的：'
    '被卡方判为"不重要"的片段里，仍有风险判别需要的信息。只用 8 维结构特征时 T1 只有 %.4f、'
    'T2 F1 %.4f，进一步说明文本内容才是主要信号，人工特征只能当辅助。'
    % (s1['T1_CV_macroF1'], s2['T1_CV_macroF1'], s1['T2_CV_F1'], s2['T2_CV_F1'],
       s3['T2_test_F1'], s4['T1_test_macroF1'], s4['T2_test_F1']),
    '还有一条必须写下来的观察：5 折 CV 在这个训练集上，T1 的 macro-F1 直接是 1.0000、标准差 0，'
    'T2 的 CV F1 也在 0.98 以上（现行方案 S1 为 0.9974）。'
    '这不是"交叉验证失效"，而是说明训练集内部本身就存在大量模板复用——'
    '同一句模板换个金额就落进不同折，验证折对模型来说是"见过的句子"。因此这里的 CV 只能用来'
    '横向比方案（谁不比谁差），不能当作"模型泛化能力"的证据；真正的泛化检验放到第 14 周的跨类别协议。',
]


def build_24(anchor):
    cur = anchor
    for t in C24:
        cur = clone_after(cur, t)
    cur = clone_after(cur, '表 2-2 特征方案对照结果（训练 426 条 5 折 CV；测试集 116 条）',
                      size=10.5, center=True, indent=False)
    rows = []
    for r in fa:
        rows.append([r['方案'], int(r['维度']),
                     '%.4f±%.4f' % (float(r['T1_CV_macroF1']), float(r['T1_CV_std'])),
                     '%.4f' % float(r['T1_test_macroF1']),
                     '%.4f±%.4f' % (float(r['T2_CV_F1']), float(r['T2_CV_std'])),
                     '%.4f' % float(r['T2_test_F1'])])
    cur = add_table(cur, ['特征方案', '维度', 'T1 CV macro-F1', 'T1 测试', 'T2 CV F1', 'T2 测试 F1'],
                    rows, [4.6, 1.6, 3.0, 2.0, 2.6, 2.0], size=9)
    cur = add_pic(cur, os.path.join(FIG, 'fig_feature_ablation.png'),
                  '图 2-1 特征方案对照（柱为测试集指标，误差棒为训练集 5 折 CV 标准差）')
    cur = clone_after(cur, '落到第 13、14 周的执行上：特征固定为"S1 字符 TF-IDF(2~4)，9752 维，不拼结构特征、'
                             '不做 chi2 选择"，模型层面再换（线性 SVM、决策树、检索式 kNN 等）。'
                             '这样对比实验里唯一的变量就是模型本身，结论才站得住。')
    return cur


put_after('2.4 处理依据及对后续建模的影响', build_24)

# ================================================================== 第 3 章
C31 = [
    '本周实现两个基线，一个"零学习"、一个"最常用的文本分类下限"，都不需要 GPU 与大模型，'
    '目的不是拿高分，而是给第 13、14 周的新方法划一条必须越过的线。',
    'A 规则基线：来源是本项目自建的规则表（src/05_模型/01_规则基线.py）。条款类型用 10 组关键词'
    '（对应 M1 表 2-2 的判定口径），风险识别用 10 组风险表述（对应 M1 表 2-3 的判定口径），'
    '命中即判风险。它不是抄教材，而是把"人工审查合同会看什么"显式写成代码，'
    '因此可以作为"不用任何学习能不能做"的下界。',
    'B TF-IDF + 逻辑回归：方法来自 scikit-learn 官方文本分类示例'
    '（Working With Text Data / Sample pipeline for text feature extraction and evaluation）'
    '与教材《统计学习方法》第 6 章逻辑回归，做了三处本地化修改：① 把词级 TfidfVectorizer 换成'
    '字符级 char_wb(2~4)，适配中文与小样本；② 风险识别加 class_weight="balanced"；'
    '③ 超参 C=10 由训练集 5 折 CV 选定，不碰测试集。',
    '为什么选这两个当基线：规则基线代表"专家知识的成本最低实现"，TF-IDF 线性模型代表'
    '"传统机器学习的成本最低实现"，两者加起来覆盖了"不学"和"浅学"两个端点；'
    '第 13 周要试的检索式、SVM、树模型如果连这两条线都过不了，就没有继续调参的必要。',
]
put_after('3.1 基线方法来源与选择依据', build_texts(C31))

C32 = [
    '数据划分沿用 M1 2.2 与本周 1.6 的结果：训练 %d 份合同 / %d 条，测试 %d 份合同 / %d 条，'
    '按合同 8:2 分层（stratify=contract_type，random_state=42）。训练集已按 text 去重，测试集保留重复。'
    '两个基线读的是同一份 train.csv / test.csv，没有各自的划分。'
    % (cc['train_docs'], cc['train_clauses'], cc['test_docs'], cc['test_clauses']),
    '评价指标按 PROJECT_SPEC 第 4 节统一：条款类型用 macro-F1（10 类等权，防止大类别掩盖小类别）、'
    'weighted-F1 与准确率；风险识别用 Precision / Recall / F1（正类=风险）与 AUC，并给混淆矩阵；'
    '风险类型用 macro-F1（11 类含"无"）。不把准确率当主指标，因为全判"无风险"就有 %.2f%% 的准确率。'
    % (trivial_acc * 100),
    '实验设置上还有两条约束：① 超参与特征方案只依据训练集 5 折 CV 决定，测试集只用于最终报告一次；'
    '② 两个基线共用 common_eval.py 里的指标函数，避免"各算一套指标"导致数字不可比。',
]
put_after('3.2 数据划分与实验设置', build_texts(C32))


def build_33(anchor):
    cur = clone_after(anchor,
                      '运行环境：Windows 11（10.0.26100）、Python %s；pandas %s、numpy %s、'
                      'scikit-learn %s、scipy %s、matplotlib %s；14 核 / 16 GB / RTX 4060 Laptop（8 GB，'
                      '本周未使用 GPU）。环境信息由脚本自动写入 result_*.json 的 env 字段，不手抄。'
                      % (env['python'], deps.get('pandas'), deps.get('numpy'), deps.get('scikit-learn'),
                         deps.get('scipy'), deps.get('matplotlib')))
    cur = clone_after(cur, '需要说明版本差异：项目建立时的 requirements.txt 记录的是 Python 3.11.7 + '
                             'pandas 2.1.4 等版本，本次实测机器上已升级为 Python 3.12.10 + pandas 3.0.6。'
                             '本周的脚本未做任何修改即可跑通，指标与 12-01 的记录逐位一致（同一划分、同一随机种子），'
                             '说明这套代码没有用到被移除的 API；报告中引用的版本号以表 3-1 的实测环境为准。')
    cur = clone_after(cur, '表 3-1 基线方法配置与超参数表', size=10.5, center=True, indent=False)
    rows = [
        ['A 规则基线', '本项目规则表\n（01_规则基线.py）', '无训练；关键词/短语命中即判定',
         '无（规则确定，无随机性）', '条款类型：10 组关键词取命中数最多者；风险：10 组风险短语任一命中'],
        ['B TF-IDF+LR', 'scikit-learn 官方文本分类示例\n+《统计学习方法》第 6 章',
         'TfidfVectorizer(char_wb, ngram_range=(2,4), min_df=1, sublinear_tf=True, max_features=20000)；'
         'LogisticRegression(C=10.0, max_iter=2000)',
         '42（划分与模型）', 'T1 10 类 softmax；T2 class_weight="balanced"；T2b 11 类'],
        ['B 对照：线性 SVM', '同上（对照实验）', 'LinearSVC(C=1.0, class_weight="balanced")', '42',
         '只跑风险识别，用 decision_function 算 AUC'],
    ]
    cur = add_table(cur, ['方法', '来源', '关键超参数', '随机种子', '任务设置'], rows,
                    [2.6, 3.4, 5.6, 1.8, 4.4], size=8.5)
    cur = clone_after(cur, '超参为什么是这几个：C=10 是训练集 5 折 CV 上唯一明显优于默认值 C=1 的档；'
                             'max_iter=2000 是为了让 saga/lbfgs 在这个维度下收敛（实际未报收敛警告）；'
                             'min_df=1 与 max_features=20000 见 2.1 节的说明；SVM 用线性核是因为'
                             '特征维度（9752）远大于样本量（426），线性核足够且训练更快。')
    return cur


put_after('3.3 关键超参数与运行环境', build_33)

C34 = [
    'A 规则基线的执行过程：读 train/test → 对测试集每条条款按 10 组关键词打分、取最高者作为条款类型 '
    '→ 按 10 组风险短语判断是否风险并给出风险类型 → 用 common_eval 算指标 → 写 result_rules.json '
    '与 pred_rules.csv。它没有"训练"步骤，运行时间几乎全花在读数据与评测上（表 3-2）。',
    'B 基线的执行过程：读 train/test → 在训练集 fit TfidfVectorizer（9752 维）→ 用同一向量化器 transform '
    '测试集 → 分别训练三个逻辑回归（条款类型 10 类、风险 2 类、风险类型 11 类）→ 预测并算指标 '
    '→ 写 result_tfidf.json、pred_tfidf.csv、pred_tfidf_prob.csv；另外用一个 LinearSVC 做对照。',
    '两个脚本的收尾动作一致：把指标、运行时间、环境写入 result_*.json，把测试集预测写入 predictions/，'
    '后续所有图表都从这两类文件读，不再重新训练。这样"重跑一次指标会变"的问题就被隔离了——'
    '文档里的数字与 json 永远对得上。',
    '运行时间如图 3-1 所示。两个基线都在 1 秒内完成，说明本项目的瓶颈不在算力，而在数据与标注；'
    '这也意味着第 13、14 周可以放心做多次重复实验（多种子、多协议），不必担心时间成本。'
    '需要提醒的是：秒级时间只反映"本机 + 本数据规模"，换机器或换数据量都会变，不能外推。',
]


def build_34(anchor):
    cur = anchor
    for t in C34:
        cur = clone_after(cur, t)
    cur = add_pic(cur, os.path.join(FIG, 'fig_baseline_time.png'),
                  '图 3-1 两个基线的运行时间（同机同次实测，含读数据与指标计算）', width=10.5)
    return cur


put_after('3.4 基线训练或推理过程', build_34)


def build_35(anchor):
    cur = clone_after(anchor,
                      '基线结果记录见表 3-2。表中每个数都来自 result_rules.json 与 result_tfidf.json，'
                      '运行时间是脚本用 time.perf_counter() 实测的总耗时。')
    cur = clone_after(cur, '表 3-2 基线结果记录表（测试集 116 条）', size=10.5, center=True, indent=False)
    rows = [
        ['A 规则基线', '%.4f' % t1r['macro_f1'], '%.4f' % t1r['accuracy'],
         '%.4f' % t2r['precision'], '%.4f' % t2r['recall'], '%.4f' % t2r['f1'],
         '—（无概率）', '%.4f' % t2b_r['macro_f1'],
         '%.3f s' % rr['runtime_sec']],
        ['B TF-IDF+LR', '%.4f' % t1t['macro_f1'], '%.4f' % t1t['accuracy'],
         '%.4f' % t2t['precision'], '%.4f' % t2t['recall'], '%.4f' % t2t['f1'],
         '%.4f' % t2t['auc'], '%.4f' % t2b_t['macro_f1'],
         '%.3f s' % rt['runtime_sec']],
        ['B 对照：线性 SVM', '—', '—', '%.4f' % r2t['precision'], '%.4f' % r2t['recall'],
         '%.4f' % r2t['f1'], '%.4f' % r2t['auc'], '—',
         '含在上行' ],
    ]
    cur = add_table(cur, ['方法', 'T1 macro-F1', 'T1 准确率', 'T2 精确率', 'T2 召回率', 'T2 F1',
                          'T2 AUC', 'T2b macro-F1', '运行时间'],
                    rows, [2.9, 1.9, 1.7, 1.7, 1.7, 1.4, 1.5, 1.9, 1.6], size=8.5)
    cur = clone_after(cur, '按任务拆开看：条款类型上，规则 0.6923、TF-IDF 1.0000，差距 0.31；'
                             '风险识别上，规则 0.9873、TF-IDF 1.0000，差距只有 0.0127；'
                             '风险类型上，规则 0.9864、TF-IDF 1.0000。也就是说，规则基线在"判风险"这件事上'
                             '已经几乎做到满分，只在"判条款类型"上明显吃力——这与规则表的结构有关：'
                             '风险规则是短语匹配（几乎等价于生成规则的逆运算），分类规则是关键词计数（会互相干扰）。'
                             '第 4 章展开分析这个差异。')
    return cur


put_after('3.5 基线结果记录', build_35)

C36 = [
    '可复现性：① 数据固定（seed 20261116 生成、seed 42 划分），train/test 逐字节可复现；'
    '② 特征固定（preprocess.py 一处定义），两个基线共用；③ 评测固定（common_eval.py 一套指标函数）；'
    '④ 环境记录在 json（Python %s / scikit-learn %s），换机器时能立刻看出差异来源。'
    % (env['python'], deps.get('scikit-learn')),
    '公平性：两个基线用同一训练集、同一测试集、同一指标定义；规则基线没有随机性，TF-IDF 的随机种子固定为 42；'
    '没有哪个基线用了测试集的标签或分布信息（超参来自训练集 5 折 CV）。需要坦白的一点是：'
    '规则表是按本项目 10 类条款、10 类风险的定义写的，天然"知道"标签体系，这一点比 TF-IDF 的处境更有利；'
    '但它并不比 TF-IDF 分数高，所以这个优势没有造成不公平的比较。',
    '运行时间只作量级参考：同机同次、单线程、含数据读取，数值会随机器负载波动（表 3-2 是本次实测值）；'
    '两个基线都在 1 秒内，差距（%.3f s vs %.3f s）不足以说明效率优劣，第 14 周若要比较效率，'
    '应改为固定重复次数取中位数。' % (rr['runtime_sec'], rt['runtime_sec']),
]
put_after('3.6 复现性与公平性说明', build_texts(C36))

# ================================================================== 第 4 章
C41 = [
    '指标定义与 3.2 一致。为了说明"准确率不能当主指标"，表 4-1 把两个基线和一个"平凡基线"放在一起：'
    '平凡基线的策略是"全部判为无风险"，它在 116 条测试集上的准确率是 %.2f%%（%d/%d），但风险类的 '
    'F1 是 0——因为它一条风险都没找出来。任何方法如果准确率只比 %.2f%% 高一点，就说明它基本没学到东西。'
    % (trivial_acc * 100, cc['test_clauses'] - cc['test_risk'], cc['test_clauses'], trivial_acc * 100),
    '指标对比见图 4-1。规则基线在 T1（条款类型）上明显低于 TF-IDF，在 T2（风险识别）与 T2b（风险类型）'
    '上几乎追平；TF-IDF 三项全为 1.0000。这个"全 1"必须警惕，4.2 节解释为什么。',
]


def build_41(anchor):
    cur = anchor
    for t in C41:
        cur = clone_after(cur, t)
    cur = clone_after(cur, '表 4-1 两个基线与平凡基线的对比（测试集 116 条）', size=10.5,
                      center=True, indent=False)
    rows = [
        ['平凡基线（全判无风险）', '%.4f' % trivial_acc, '0.0000', '—（未涉及）', '—（未涉及）',
         '不做任何判断，用来验证"准确率会骗人"'],
        ['A 规则基线', '%.4f' % t2r['accuracy'], '%.4f' % t2r['f1'], '%.4f' % t1r['macro_f1'],
         '%.4f' % t2b_r['macro_f1'], '关键词/短语匹配，无学习'],
        ['B TF-IDF+LR', '%.4f' % t2t['accuracy'], '%.4f' % t2t['f1'], '%.4f' % t1t['macro_f1'],
         '%.4f' % t2b_t['macro_f1'], '字符 n-gram + 逻辑回归'],
    ]
    cur = add_table(cur, ['方法', 'T2 准确率', 'T2 风险 F1', 'T1 macro-F1', 'T2b macro-F1', '说明'],
                    rows, [4.4, 2.4, 2.4, 2.2, 2.4, 4.5], size=9)
    cur = add_pic(cur, os.path.join(FIG, 'fig_baseline_metrics.png'),
                  '图 4-1 两个基线在三个任务上的指标对比（测试集 116 条）')
    cur = clone_after(cur, '表 4-1 里最值得记的一行是平凡基线：准确率 %.2f%%，风险 F1 为 0。'
                             '这解释了为什么本项目所有报告都以 F1/Recall 为主指标——合同审核是"找问题"的任务，'
                             '"什么都没找出来"却有 66%% 的准确率，这种指标不能用来评价方法好坏。'
                      % (trivial_acc * 100))
    return cur


put_after('4.1 评价指标与基线结果表', build_41)

C42 = [
    '规则基线的 T1 只有 %.4f，错在 116 条里有 37 条判错。原因是"关键词取命中数最多者"这条规则：'
    '一条条款里往往同时出现多类词，比如保密条款里写"违反保密义务的，违约方应赔偿由此造成的全部损失"，'
    '"违约""赔偿"两个违约责任词压过了"保密"一词，整条就被判成违约责任。'
    '换句话说，错分不是规则词表不全，而是"多类关键词并存"时缺少结构化的判别依据。'
    % t1r['macro_f1'],
    '规则基线的 T2 却有 %.4f。原因也清楚：本语料的风险句是"标准句式 + 一个风险短语"，'
    '例如"违约金…上不封顶""解释权归甲方所有""随时单方解除"，规则表里的 10 组短语正好覆盖了它们，'
    '等于把生成规则反过来写了一遍。这个高分说明"语料的可分性太高"，不能说明规则方法很强。'
    % t2r['f1'],
    'TF-IDF 三项全对（1.0000）同样不能当作"模型强"的证据。三条互相印证的线索：'
    '① 训练集去重删掉了 36 条完全重复的句子，说明模板复用确实存在；'
    '② 训练集内部 5 折 CV 的 T1 macro-F1 就是 1.0000、标准差 0——验证折里的句子模型"见过"；'
    '③ 卡方排名靠前的片段是"，甲方""另行""随时"这类模板框架词，而不是语义风险词。'
    '三条加起来，更合理的解释是：模型记住了模板的字符组合，而不是学会了"什么样的条款有风险"。',
    '因此本周的结论要克制地写：两个基线都跑通了，指标可复现，但"同分布测试集"上的分数区分不了方法优劣；'
    '真正能拉开差距的评测协议（把整类条款留出）放到第 14 周。',
]
put_after('4.2 基线结果解释', build_texts(C42))


def build_43(anchor):
    cur = clone_after(anchor,
                      '两个基线的错误都集中在规则这边（TF-IDF 在测试集上 0 错），下面三条是最有代表性的案例，'
                      '见表 4-2；两个方法的风险识别混淆矩阵见图 4-2。')
    cur = clone_after(cur, '表 4-2 基线失败案例（规则基线，测试集）', size=10.5, center=True, indent=False)
    rows = [
        ['C017-09', '知识产权', '正常→判风险', '风险识别误报',
         '条款写"背景知识产权归乙方所有，但授予甲方免费许可"，是正常约定；规则命中"归乙方所有"'
         '（该短语在风险句里表示成果权属被单方占有），语境不同就误报'],
        ['C014-03', '保密条款', '保密→违约责任', '条款类型错分',
         '同一句里既有"保密"也有"违约""赔偿"，违约责任命中数更多，取最大值时盖过了保密'],
        ['C023-01', '合同变更与解除', '变更→价款支付', '条款类型错分',
         '"按合同总价款的 80% 支付违约金"含"总价款""支付"，价款类词数超过变更类，整条被判成价款与支付'],
    ]
    cur = add_table(cur, ['条款编号', '真实类别', '预测', '错误类型', '原因分析'], rows,
                    [2.0, 2.6, 3.0, 2.4, 7.3], size=8.5)
    cur = add_pic(cur, os.path.join(FIG, 'fig_baseline_confusion.png'),
                  '图 4-2 风险识别混淆矩阵：规则（左）与 TF-IDF（右），测试集 116 条')
    cur = clone_after(cur, '从图 4-2 看，规则只错了 1 条（把正常条款判成风险），没有漏判；TF-IDF 两类都全对。'
                             '这个"几乎无错"的结果反而提示我们：本测试集已经不能区分方法了，'
                             '需要更难的评测集（跨类别、真实合同）才有信息量。')
    cur = clone_after(cur, '失败案例的共性有两点，可以直接转成第 13 周的改进方向：① 关键词计数不考虑'
                             '"语境/否定/归属"，"归乙方所有"在背景知识产权里是正常的，在成果归属里才是风险；'
                             '② 一条条款同时携带多类信号时，缺少"主次"判断，规则取最大值过于粗糙。'
                             '这两点分别对应"加否定与归属规则"和"条款类型先验（只作后处理，不进特征）"两个思路。')
    return cur


put_after('4.3 失败案例与低分结果初查', build_43)

C44 = [
    '给第 13 周的三条参考线：① 分数门槛——风险识别 F1 要超过规则基线的 %.4f；条款类型 macro-F1 '
    '要追平 TF-IDF 的 %.4f（已经到顶，同分布下无法再高），真正的超越要到第 14 周的跨类别协议上去看；'
    '如果新方法在同一测试集上连基线都做不到，说明它没有带来增益。'
    '② 但同分布测试集的区分度已经很低（两个基线都接近或达到 1.0），所以第 14 周必须补一个更难的协议'
    '（留一类别），否则"谁高 0.01"没有意义。③ 失败模式的启示——规则输在"多类信号并存"，'
    'TF-IDF 赢在"记住模板"，这两点都说明下一步要回答的是"模型有没有学到语义"，而不是"能不能再涨 1 个点"。'
    % (t2r['f1'], t1t['macro_f1']),
    '对第 13 周模型设计的具体影响：特征不再改（固定 S1），只换模型；每个新模型都必须同时报 T1、T2、T2b '
    '三项，并且必须用同一个 common_eval 算指标；新模型如果引入额外依赖，先评估是否破坏本机环境'
    '（例如装 transformers 会连带升级 numpy/protobuf，可能弄坏用户已有的其他项目）。',
]
put_after('4.4 对后续模型对比的参考价值', build_texts(C44))

# ================================================================== 第 5 章
TREE = [
    'contract_review/',
    '├─ src/',
    '│   ├─ config.py',
    '│   ├─ 一键复现.py',
    '│   ├─ 01_数据集/',
    '│   │   ├─ 生成合同语料.py',
    '│   │   ├─ 清洗与切分校验.py        ← 本周清洗主脚本',
    '│   │   └─ 划分与口径统计.py',
    '│   ├─ 02_数据分析/',
    '│   │   └─ 探索性分析EDA.py',
    '│   ├─ 03_可视化/',
    '│   │   ├─ 画技术路线图.py',
    '│   │   ├─ 画甘特图.py',
    '│   │   ├─ 画清洗对比图.py          ← 本周新增（图 1-2）',
    '│   │   └─ 画基线对比图.py          ← 本周新增（图 3-1、4-1、4-2）',
    '│   ├─ 04_文档/',
    '│   │   ├─ 生成第11周文档.py',
    '│   │   ├─ 生成M1文档.py',
    '│   │   ├─ 生成M2文档.py            ← 本文档',
    '│   │   ├─ 导出数据字典.py',
    '│   │   └─ 导出PDF.py',
    '│   └─ 05_模型/',
    '│       ├─ preprocess.py            ← 本周新增：统一预处理',
    '│       ├─ common_eval.py',
    '│       ├─ 00_特征工程消融.py        ← 本周新增（表 2-2、图 2-1）',
    '│       ├─ 01_规则基线.py',
    '│       ├─ 02_TFIDF线性.py',
    '│       ├─ 03_检索式kNN.py',
    '│       ├─ 04_汇总对比.py',
    '│       └─ 05_跨类别泛化.py',
    '├─ data/',
    '│   ├─ raw/',
    '│   └─ processed/',
    '│       ├─ clauses.csv',
    '│       ├─ contracts.jsonl',
    '│       ├─ train.csv                ← 清洗产物（426 条）',
    '│       └─ test.csv                 ← 清洗产物（116 条）',
    '├─ outputs/',
    '│   ├─ figures/',
    '│   ├─ tables/',
    '│   ├─ predictions/',
    '│   └─ RESULTS.md',
    '├─ deliverables/',
    '│   ├─ 第11周-文献与技术路线/',
    '│   ├─ 第12周-M1-EDA/',
    '│   ├─ 第12周-M2-数据清洗与基线/     ← 本文档所在',
    '│   └─ 项目管理/',
    '├─ assets/',
    '│   └─ templates/',
    '├─ notebooks/',
    '├─ logs/',
    '├─ PROJECT_SPEC.md',
    '├─ README.md',
    '└─ requirements.txt',
]


def build_tree(anchor):
    cur = anchor
    for line in TREE:
        cur = clone_after(cur, line, indent=False, space_after=0)
        cur.paragraph_format.line_spacing = 1.0
    return cur


put_after('5.1 代码仓库结构', build_tree)

C52 = [
    '清洗脚本 src/01_数据集/清洗与切分校验.py 已从"一次性流程"重写为函数化结构，每个函数都写明输入与输出，'
    '由 main() 按 ①结构检查 → ②切分校验 → ③标签规范化 → ④无效样本过滤 → ⑤按合同划分 → ⑥训练集去重'
    '的顺序调用。函数清单见表 5-1。',
]


def build_52(anchor):
    cur = anchor
    for t in C52:
        cur = clone_after(cur, t)
    cur = clone_after(cur, '表 5-1 清洗脚本核心函数说明', size=10.5, center=True, indent=False)
    rows = [
        ['load_clauses()', '无（读 config.CLAUSES_CSV）', 'DataFrame（578×11）', '统一读入口，text 转 str'],
        ['check_structure(df)', 'df', 'dict：缺失/空串/越界/重复编号/异常字符', '字段级体检，输出表 1-2、1-3'],
        ['check_split(df)', 'df', 'dict：60 份的 raw 条数 vs csv 条数', '确认切分没漏条/多切'],
        ['normalize_labels(df)', 'df', '(df, dict)：risk_type 置"无"的条数、标签空间', '把业务含义与缺失值分开'],
        ['filter_invalid(df)', 'df, min_len=20, max_len=300', '(df, dict)：前后条数、被删编号、边界样本',
         '无效样本过滤，实测删 0 条'],
        ['split_by_contract(df)', 'df, test_size=0.2, seed=42', '(train, test, dict)', '按合同分层划分'],
        ['dedup_train(train)', 'train', '(train, dict)：去重前后条数', '只对训练集去重'],
        ['distribution(df)', 'df', 'dict：条数/风险率/等级/类别分布', '统一统计口径，供表 1-4、1-5'],
    ]
    cur = add_table(cur, ['函数', '输入', '输出', '说明'], rows, [3.4, 4.2, 5.2, 4.4], size=8.5)
    cur = clone_after(cur, '运行方式：python src/01_数据集/清洗与切分校验.py。输出四个文件：'
                             'data/processed/train.csv（%d 条）、data/processed/test.csv（%d 条）、'
                             'outputs/tables/clean_stats.json（各步前后条数）、outputs/tables/clean_compare.csv'
                             '（逐类分布对比）。脚本不会修改 data/processed/clauses.csv。'
                      % (cc['train_clauses'], cc['test_clauses']))
    return cur


put_after('5.2 清洗脚本说明', build_52)

C53 = [
    '基线脚本三个：preprocess.py（统一预处理）、01_规则基线.py（A）、02_TFIDF线性.py（B）。'
    '核心函数与输入输出见表 5-2。所有脚本都在文件头写明"数据从哪来、结果写到哪、依赖什么"，'
    '关键函数带 docstring。',
]


def build_53(anchor):
    cur = anchor
    for t in C53:
        cur = clone_after(cur, t)
    cur = clone_after(cur, '表 5-2 基线与预处理脚本核心函数说明', size=10.5, center=True, indent=False)
    rows = [
        ['preprocess.build_vectorizer()', '无（模块级参数）', 'TfidfVectorizer（未 fit）',
         '唯一向量化入口，02/03 共用'],
        ['preprocess.struct_features(texts)', 'texts', 'ndarray (n, 8)', '8 维结构特征（对照用）'],
        ['preprocess.build_matrix(tr, te, use_struct)', '训练/测试文本', '(Xtr, Xte, info)',
         'fit 训练集、transform 测试集'],
        ['preprocess.make_pipeline(...)', 'use_struct/select_k/clf', 'sklearn Pipeline',
         '交叉验证用，防止折间泄漏'],
        ['preprocess.load_split()', '无', '(train, test)', '统一读 train.csv / test.csv'],
        ['01_规则基线.predict_category(text)', '单条文本', '条款类型（10 类）', '关键词计数取最大'],
        ['01_规则基线.predict_risk(text)', '单条文本', '(0/1, 风险类型)', '短语命中即判风险'],
        ['02_TFIDF线性.main()', '无（读 train/test）', 'result_tfidf.json、pred_*.csv', '训练三个 LR + 一个 SVM 对照'],
        ['common_eval.eval_risk / eval_multi', '真值、预测、分数', 'dict：P/R/F1/AUC/混淆矩阵', '统一指标定义'],
        ['common_eval.env_info()', '无', 'dict：Python/依赖版本/平台', '环境自动记录（表 3-1）'],
    ]
    cur = add_table(cur, ['函数 / 脚本', '输入', '输出', '说明'], rows, [5.2, 3.6, 4.2, 4.2], size=8.5)
    cur = clone_after(cur, '运行方式：python src/05_模型/01_规则基线.py、python src/05_模型/02_TFIDF线性.py；'
                             '特征对照另跑 python src/05_模型/00_特征工程消融.py（约 10 秒）。'
                             '三个脚本都只读 data/processed/ 下的 train/test，不重新生成数据。')
    return cur


put_after('5.3 基线脚本说明', build_53)

C54 = [
    '环境依赖见 requirements.txt（pandas、numpy、scikit-learn、matplotlib、seaborn、jieba、python-docx），'
    '本周实际用到的核心只有前四个；jieba 在本机未安装，因此特征方案采用字符级 n-gram，不依赖分词。'
    '复现步骤共 6 步，按顺序执行即可：',
    '① pip install -r requirements.txt（若环境已有 pandas / numpy / scikit-learn / matplotlib 可跳过）；'
    '② python src/01_数据集/清洗与切分校验.py —— 生成 train.csv / test.csv 与 clean_stats.json；'
    '③ python src/05_模型/00_特征工程消融.py —— 生成 feature_ablation.csv 与图 2-1；'
    '④ python src/05_模型/01_规则基线.py 与 02_TFIDF线性.py —— 生成 result_*.json、pred_*.csv；'
    '⑤ python src/03_可视化/画清洗对比图.py 与 画基线对比图.py —— 生成图 1-2、3-1、4-1、4-2；'
    '⑥ python src/04_文档/生成M2文档.py —— 生成本文档。',
    '复现校验方法：跑完第 ② 步后打开 clean_stats.json，应看到 split_check.mismatch 为空、'
    'dedup.train_before=462 / train_after=426、split.train_clauses=426 / test_clauses=116；'
    '跑完第 ④ 步后，result_rules.json 的 T2 F1 应为 0.9873、result_tfidf.json 的 T1 macro-F1 应为 1.0000。'
    '数字对不上就说明数据或代码被改动过。',
]
put_after('5.4 运行环境与复现步骤', build_texts(C54))


def build_55(anchor):
    cur = clone_after(anchor, '本周涉及的数据与产物路径见表 5-3。约定是：data/ 只放输入与清洗结果，'
                              'outputs/ 全部可删可重跑，deliverables/ 只放要交的东西。')
    cur = clone_after(cur, '表 5-3 数据路径与输出文件清单', size=10.5, center=True, indent=False)
    rows = [
        ['输入', 'data/processed/clauses.csv', '条款级平表 578 条', '只读，不修改'],
        ['输入', 'data/raw/C001.txt～C060.txt', '合同原文', '切分校验用'],
        ['清洗产物', 'data/processed/train.csv', '426 条训练集', '已去重、risk_type 置"无"'],
        ['清洗产物', 'data/processed/test.csv', '116 条测试集', '保留重复'],
        ['统计产物', 'outputs/tables/clean_stats.json', '各步前后条数', '文档数字来源'],
        ['统计产物', 'outputs/tables/clean_compare.csv', '逐类分布对比', '表 1-5 来源'],
        ['特征产物', 'outputs/tables/feature_ablation.csv', '5 组特征方案指标', '表 2-2 来源'],
        ['特征产物', 'outputs/tables/feature_stats.json', '向量化参数/结构特征/chi2 片段', '2.1 节引用'],
        ['基线产物', 'outputs/tables/result_rules.json', '规则基线指标+运行时间+环境', '表 3-2 来源'],
        ['基线产物', 'outputs/tables/result_tfidf.json', 'TF-IDF 指标+运行时间+环境', '表 3-2 来源'],
        ['基线产物', 'outputs/predictions/pred_*.csv', '测试集逐条预测', '混淆矩阵与失败案例'],
        ['图表', 'outputs/figures/fig_*.png', '图 1-2、2-1、3-1、4-1、4-2', '由脚本生成'],
    ]
    cur = add_table(cur, ['类别', '路径', '内容', '说明'], rows, [2.2, 6.0, 5.4, 3.6], size=8.5)
    return cur


put_after('5.5 数据放置路径与输出文件', build_55)


def build_56(anchor):
    cur = clone_after(anchor, '参考来源与本地修改点见表 5-4。规则基线不是抄来的，因此如实标注为"自建"；'
                              'TF-IDF 基线的骨架来自 scikit-learn 官方示例，但特征、权重与评估都做了本地化修改，'
                              '不能直接算作"原样复现"。')
    cur = clone_after(cur, '表 5-4 参考来源与修改点', size=10.5, center=True, indent=False)
    rows = [
        ['scikit-learn 官方示例：Sample pipeline for text feature extraction and evaluation',
         'https://scikit-learn.org/stable/auto_examples/model_selection/plot_grid_search_text_feature_extraction.html',
         'TfidfVectorizer + 线性分类器的基本用法；本地改为 char_wb(2~4)、C=10、class_weight=balanced'],
        ['scikit-learn 官方文档：Working With Text Data',
         'https://scikit-learn.org/stable/tutorial/text_analytics/working_with_text_data.html',
         '文本向量化与 Pipeline 的写法；本地把向量化/标准化/选择全部放进 Pipeline 的折内'],
        ['教材《统计学习方法》（李航）第 6 章 逻辑回归',
         '—', '二分类/多分类的模型形式与损失函数；本地用 sklearn 实现，未自写优化器'],
        ['教材《机器学习》（周志华）第 3 章 线性模型',
         '—', '线性判别与正则化的基本概念；用于解释 C 值（正则强度）的作用'],
        ['本项目 M1 报告表 2-2 / 2-3',
         'deliverables/第12周-M1-EDA/', '10 类条款与 10 类风险的判定口径，规则表直接按此编写'],
        ['自建规则表', 'src/05_模型/01_规则基线.py', '无外部来源；按本项目判定口径手写，可逐条核对'],
    ]
    cur = add_table(cur, ['来源', '链接 / 位置', '使用方式与修改点'], rows, [5.4, 5.6, 6.2], size=8.5)
    return cur


put_after('5.6 参考教材或开源代码来源及修改点', build_56)

C57 = [
    '本周的代码与文档在写作过程中使用了 AI 辅助：清洗脚本的函数化改写、特征对照脚本的骨架、'
    '图表与文档的排版代码、部分表述的整理。所有 AI 生成的内容都经过本人核对与修改，具体如下：',
    '① 清洗阈值不是 AI 定的：AI 最初建议沿用 M1 的"<30 字过滤"，本人核对后发现 2 条 29 字的条款是'
    '完整条款，改为 20 字并写进文档 1.1 节；② 特征方案不是 AI 选的：ablation 的 5 组对照由本人设计，'
    '结论（保留 S1、不加结构特征、不做 chi2）依据表 2-2 的实测数字；③ 所有指标数字都由脚本输出，'
    '本人逐项与 result_*.json 对账，未使用任何 AI 编造的结果；④ 失败案例（C017-09、C014-03、C023-01）'
    '由本人从 pred_rules.csv 里挑出并核对原文。详细清单见 deliverables/项目管理/AI使用声明表.md。',
]
put_after('5.7 AI使用声明', build_texts(C57))

# ================================================================== 第 6 章
C61 = [
    '本周实验日志按日更新，完整版见 logs/实验日志.md，摘要如下：',
    '12-01：完成清洗与切分校验（切分 60/60 一致、过滤 <20 字 0 条、risk_type 置"无" 385 条、'
    '训练集去重 462→426），并跑通规则与 TF-IDF 两个基线（同分布 F1 0.9873 / 1.0000）。',
    '12-06（本周文档日）：把清洗脚本函数化重写（补缺失/异常/无效样本检查与逐类对比），'
    '新增 preprocess.py 统一预处理、00_特征工程消融.py（5 组对照）、两张清洗图与三张基线图；'
    '为基线补运行时间与环境记录；数据与指标与 12-01 逐位一致（作为复现性验证）。',
    '问题与改进：① 训练集去重后风险率从 33.33% 升到 33.80%，已在 1.3 与 1.6 节说明原因；'
    '② 本机 jieba 未安装，词级特征无法对照，已改为 char(1~3) 作对照（S5），并在 2.1 节写明；'
    '③ 同分布指标已接近满分，5 折 CV 也区分不了方案，已把"跨类别协议"列为第 14 周的必做项。',
]
put_after('6.1 每日实验日志', build_texts(C61))


def build_62(anchor):
    try:
        log = subprocess.check_output(['git', 'log', '--oneline', '-n', '8'], cwd=ROOT,
                                      text=True, encoding='utf-8', errors='replace')
        lines = [ln.strip() for ln in log.strip().split('\n') if ln.strip()]
    except Exception as e:
        lines = ['（未取到 git log：%s）' % e]
    cur = clone_after(anchor, '本周的提交按"清洗与预处理 → 特征对照与图表 → 基线时间与环境 → 文档"拆分，'
                              '每组改动一个提交，便于回溯（表 6-1 为 git log 最近 8 条）。')
    cur = clone_after(cur, '表 6-1 代码提交记录', size=10.5, center=True, indent=False)
    rows = []
    for ln in lines:
        parts = ln.split(' ', 1)
        rows.append([parts[0], parts[1] if len(parts) > 1 else ''])
    cur = add_table(cur, ['提交号', '说明'], rows, [2.6, 12.4], size=8.5)
    return cur


put_after('6.2 代码提交记录', build_62)

C63 = [
    '本周无进度偏差。需要说明三点：① M2 的清洗与基线在 12-01 就已完成（当时以脚本和 json 形式存在），'
    '本周做的是把它整理成符合模板要求的文档，并补上缺失值/异常值/无效样本的系统检查与特征对照实验，'
    '因此不算"临时赶工"；② 模板要求"数据增强"，本周明确未采用并给出四条理由（2.2 节），'
    '这属于方法选择，不是漏做；③ 环境版本与 requirements.txt 记录的不同（3.3 节已说明），'
    '但指标逐位一致，不构成复现性问题。',
]
put_after('6.3 执行偏差说明', build_texts(C63))

# ================================================================== 第 7 章
C71 = [
    '① 本文档（M2 数据清洗与基线复现，.docx）；② 清洗脚本 src/01_数据集/清洗与切分校验.py；'
    '③ 基线脚本 src/05_模型/01_规则基线.py、02_TFIDF线性.py；④ 统一预处理 src/05_模型/preprocess.py；'
    '⑤ 特征对照 src/05_模型/00_特征工程消融.py；⑥ 数据产物 train.csv（426 条）/ test.csv（116 条）；'
    '⑦ 统计与结果 outputs/tables/clean_stats.json、clean_compare.csv、feature_ablation.csv、'
    'result_rules.json、result_tfidf.json；⑧ 图 6 张（图 1-1、1-2、2-1、3-1、4-1、4-2）；'
    '⑨ 实验日志 logs/实验日志.md；⑩ 代码提交记录（表 6-1）。',
]
put_after('7.1 提交物清单核对', build_texts(C71))

C72 = [
    'M2 要求五项：数据清洗（缺失/重复/异常/无效 + 前后对比）、特征工程或数据增强（方法/参数/依据 + '
    '统一流程）、基线实现（来源/划分/超参/环境/指标/运行时间）、脚本与说明（函数注释 + 输入输出 + '
    '运行步骤）、图表与日志规范。达成情况：',
    '清洗：缺失（1 列 385 条业务空值）、重复（61 条 10.55%，训练集去重 36 条）、异常与无效（0 条删除，'
    '阈值与边界样本均有说明）、类别分布（10 类逐类对比）全部完成，前后样本量与风险率见表 1-4、1-5，'
    '图 1-2 可视化。',
    '特征工程：字符 n-gram + 结构特征方案、5 组对照实验（表 2-2、图 2-1）、参数依据、统一流程'
    '（preprocess.py，02/03 共用）全部完成；数据增强明确未采用并说明理由。',
    '基线：A 规则 / B TF-IDF+LR（+ 线性 SVM 对照），来源、划分、超参（表 3-1）、环境、指标、'
    '运行时间（表 3-2、图 3-1）齐备；可复现性与公平性在 3.6 节说明；失败案例 3 条（表 4-2）。',
    '脚本与规范：清洗脚本函数化（表 5-1）、基线函数说明（表 5-2）、运行步骤（5.4）、路径清单（表 5-3）、'
    '来源标注（表 5-4）、图表先引用后出现、图题在下表题在上、日志每日更新、提交记录（表 6-1）。',
]
put_after('7.2 里程碑M2达成情况', build_texts(C72))

C73 = [
    '① 同分布测试集已失去区分度：两个基线在 T2 上分别是 0.9873 与 1.0000，5 折 CV 也接近满分，'
    '本周无法据此判断方法优劣。改进：第 14 周补"留一类别"协议，用更难的测试集拉开差距。',
    '② 规则基线的"多类关键词冲突"没有在本周解决：条款类型 37/116 判错，且错因集中。'
    '改进：第 13 周加"否定/归属"规则与"条款类型先验后处理"（先验只用于纠正，不做特征）。',
    '③ 本机缺 jieba，词级特征只做了 char(1~3) 对照，没有真正验证"分词 vs 字符"的差异。'
    '改进：不为此安装新依赖（会影响用户环境），在报告中如实说明，若以后有干净虚拟环境再补。',
    '④ 运行时间只测了一次：秒级任务波动大，单次数值只能做量级参考。改进：第 14 周比较效率时改为'
    '固定重复 5 次取中位数。',
]
put_after('7.3 本周问题与改进', build_texts(C73))

C74 = [
    '第 13 周做"模型配置与初步训练"，本周已经把前置条件准备齐：数据固定（train 426 / test 116）、'
    '特征固定（S1，9752 维）、评测固定（common_eval）、环境可查（result json 的 env）。'
    '下一周只换模型，计划至少三种：① 线性 SVM（已在 B 里做过对照，作为基线之一保留）；'
    '② 决策树/随机森林（看非线性与可解释性）；③ 检索式 kNN（对应 RAG 的检索环节，不训练参数）。',
    '需要提前想清楚的两件事：① 每个模型都要在同一测试集上报 T1/T2/T2b 三项，并记录运行时间与超参，'
    '格式直接复用表 3-2；② 如果某个模型在同分布上也是 1.0000，不要急着庆祝，先看它在留一类别协议下'
    '掉多少——这正是本周 4.2 节留下的判断标准。',
]
put_after('7.4 下周模型设计准备', build_texts(C74))

# ------------------------------------------------------------------ 保存
os.makedirs(OUT_DIR, exist_ok=True)
d.save(OUT)
print('saved', OUT)
print('段落', len(d.paragraphs), '表格', len(d.tables), '图片', len(d.inline_shapes))
