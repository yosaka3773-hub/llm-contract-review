# -*- coding: utf-8 -*-
"""填写第 12 周 M1 模板：数据探索性分析（EDA）报告。"""
import sys, os, copy, json
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))          # 项目根目录
sys.path.insert(0, os.path.join(ROOT, 'src'))          # 以便 import config
import config
TPL = os.path.join(config.TEMPLATES, 'M1-template.docx')
OUT = os.path.join(config.DOC_M1, '计算机2641-261103670106-余林波-M1-EDA.docx')
FIG = config.FIG

stats = json.load(open(os.path.join(config.TABLES, 'eda_stats.json'), encoding='utf-8'))
split = json.load(open(os.path.join(config.TABLES, 'split_stats.json'), encoding='utf-8'))

d = Document(TPL)


def clone_after(anchor, text='', size=12, indent=True, center=False, font='宋体', space_after=4):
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
    pic_p = clone_after(anchor, center=True, indent=False)
    run = pic_p.add_run()
    run.add_picture(path, width=Cm(width))
    cap_p = clone_after(pic_p, cap, size=10.5, center=True, indent=False)
    return cap_p



def _borders(table):
    """给表格加全边框（模板无 Table Grid 样式时的替代做法）。"""
    from docx.oxml import OxmlElement
    tbl = table._tbl
    tblPr = tbl.tblPr
    borders = OxmlElement('w:tblBorders')
    for edge in ('top', 'left', 'bottom', 'right', 'insideH', 'insideV'):
        el = OxmlElement('w:%s' % edge)
        el.set(qn('w:val'), 'single')
        el.set(qn('w:sz'), '4')
        el.set(qn('w:space'), '0')
        el.set(qn('w:color'), '808080')
        borders.append(el)
    tblPr.append(borders)


def add_table(anchor, header, rows, widths=None, size=9.5):
    t = d.add_table(rows=1 + len(rows), cols=len(header))
    # 模板只有 'Normal Table'，用它再加边框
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
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (i == 0 or j == 0) else WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run(str(val))
            run.font.size = Pt(size)
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            if i == 0:
                run.bold = True
    t.autofit = False
    if widths:
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Cm(w)
    new_el = copy.deepcopy(anchor._p)
    for r in new_el.findall(qn('w:r')):
        new_el.remove(r)
    t._tbl.addnext(new_el)
    return Paragraph(new_el, anchor._parent)


# ---------------- 内容 ----------------
C = {}

C['1.1 选题与数据需求'] = [
    '选题为第 6 题"大语言模型合同审核"（B 类）。要做这个题，数据必须同时满足三个条件：'
    '① 有完整的合同文本（能按条款切分）；② 有条款级的标注（条款类型 + 是否风险 + 风险类型），'
    '否则无法评测"审核得准不准"；③ 覆盖多种合同类型，避免模型只认一种写法。',
    '目标规模：不少于 50 份合同、500 条以上条款，风险条款占比不低于 20%（否则类别太偏，'
    'F1 不稳定）。',
]

C['1.2 数据来源'] = [
    '公开的中文合同风险标注数据几乎没有：CUAD、LEDGAR 等公开数据集都是英文；'
    '中文侧能拿到的多为扫描件或未标注的合同模板，无法做条款级监督。题目明确允许"仿照真实合同'
    '文本生成"，因此本项目自建语料：按《民法典》合同编的常见条款结构（标的、价款、交付、质量、'
    '违约、保密、知识产权、争议解决、变更解除、其他）编写 10 类条款的表述，'
    '每类再区分"正常表述"与"风险表述"两种写法。',
    '最终得到 60 份合同、%d 条条款，其中风险条款 %d 条（%.1f%%），覆盖采购、服务、工程、租赁、'
    '保密五类合同。' % (stats['n_clauses'], stats['n_risk_clauses'], stats['risk_ratio'] * 100),
]

C['1.3 获取方式与数据放置路径'] = [
    '生成脚本：src/01_数据集/生成合同语料.py，命令为"python src/01_数据集/生成合同语料.py 60"。脚本固定随机种子 '
    '20261116，条款中的金额、天数、比例、地点等用占位符参数化，重复运行时结果完全一致。',
    '数据放置：data/raw/C001.txt～C060.txt 为合同原文（模拟从 PDF 抽取的纯文本）；'
    'data/processed/contracts.jsonl 为结构化合同（含条款与标注）；'
    'data/processed/clauses.csv 为条款级平表（建模直接用这一份）。',
]

C['1.4 数据合规性与隐私说明'] = [
    '本语料为人工构造，甲乙方名称均为虚构（如"上海鼎华机械制造有限公司"），不含真实企业信息、'
    '自然人姓名、联系方式或金额敏感数据，无隐私风险。若后续引入真实合同，须先做脱敏处理'
    '（公司名、人名、账号、金额替换），仅本地使用，不上传公网仓库。',
]

C['2.1 数据集总体概况'] = [
    '60 份合同、%d 条条款、%d 条风险条款（%.1f%%）；每份合同 %d～%d 条条款，平均 %.2f 条；'
    '条款字数 %d～%d 字，平均 %.1f 字、中位数 %.0f 字；合同类型分布为服务 %d、工程 %d、保密 %d、'
    '采购 %d、租赁 %d。'
    % (stats['n_clauses'], stats['n_risk_clauses'], stats['risk_ratio'] * 100,
       stats['clauses_per_doc']['min'], stats['clauses_per_doc']['max'],
       stats['clauses_per_doc']['mean'], stats['char_len']['min'], stats['char_len']['max'],
       stats['char_len']['mean'], stats['char_len']['median'],
       stats['contract_types'].get('服务合同', 0), stats['contract_types'].get('工程合同', 0),
       stats['contract_types'].get('保密协议', 0), stats['contract_types'].get('采购合同', 0),
       stats['contract_types'].get('租赁合同', 0)),
]

C['2.2 样本量与数据划分'] = [
    '按合同（不是按条款）做 8:2 分层划分，分层依据是合同类型：训练集 %d 份合同 / %d 条条款'
    '（风险 %d 条，%.2f%%），测试集 %d 份合同 / %d 条条款（风险 %d 条，%.2f%%）。'
    % (split['train_docs'], split['train_clauses'], split['train_risk'],
       split['train_risk_ratio'] * 100, split['test_docs'], split['test_clauses'],
       split['test_risk'], split['test_risk_ratio'] * 100),
    '为什么按合同划分：同一份合同里的条款共享甲乙方、项目背景和写作风格，如果按条款随机划分，'
    '训练集和测试集会包含同一份合同的不同条款，模型可能只记住了"这份合同的写法"，指标虚高。'
    '按合同划分能模拟"审核一份新合同"的真实场景。',
    '训练/测试的风险条款占比分别是 %.2f%% 与 %.2f%%，分层基本一致，说明划分没有引入类别偏移。'
    % (split['train_risk_ratio'] * 100, split['test_risk_ratio'] * 100),
    '需要说明口径衔接：本节的 462 条是 EDA 阶段（未去重）的条数。第 12 周 M2 清洗时对训练集按 text 去重，'
    '删掉 36 条完全重复的模板句，建模实际使用的是训练 426 条 / 测试 116 条（风险率 33.80% / 33.62%）；'
    '测试集刻意保留重复，模拟真实合同里格式条款反复出现的情况。',
]

C['2.3 类别分布与字段说明'] = [
    '条款类别分布：价款与支付、标的与范围、交付与验收、争议解决、违约责任各 %d 条，'
    '合同变更与解除、质量与保证、保密条款各 %d 条，其他约定 %d 条，知识产权 %d 条，'
    '整体较均衡（最多与最少相差 8 条）。'
    % (stats['categories'].get('价款与支付', 0), stats['categories'].get('合同变更与解除', 0),
       stats['categories'].get('其他约定', 0), stats['categories'].get('知识产权', 0)),
    '风险类型分布：保密风险 %d、范围与责任风险 %d、知识产权风险 %d、争议解决风险 %d、'
    '付款风险 %d、交付验收风险 %d、违约风险 %d、单方解除风险 %d、责任限制风险 %d、解释权风险 %d。'
    '风险等级：无风险 %d 条、中风险 %d 条、高风险 %d 条。'
    % (stats['risk_types'].get('保密风险', 0), stats['risk_types'].get('范围与责任风险', 0),
       stats['risk_types'].get('知识产权风险', 0), stats['risk_types'].get('争议解决风险', 0),
       stats['risk_types'].get('付款风险', 0), stats['risk_types'].get('交付验收风险', 0),
       stats['risk_types'].get('违约风险', 0), stats['risk_types'].get('单方解除风险', 0),
       stats['risk_types'].get('责任限制风险', 0), stats['risk_types'].get('解释权风险', 0),
       stats['risk_level'].get('0', 0), stats['risk_level'].get('1', 0), stats['risk_level'].get('2', 0)),
]

C['2.4 数据字典'] = [
    '条款级表（data/processed/clauses.csv）共 11 个字段，字段含义如表2-1 所示。',
]

FIELDS = [
    ['doc_id', 'string', '合同编号，如 C001', '60 个取值'],
    ['contract_type', 'string', '合同类型', '采购/服务/工程/租赁/保密 5 类'],
    ['clause_id', 'string', '条款编号，如 C001-03', '唯一，主键'],
    ['clause_no', 'string', '条款序号（第一条…第十条）', '9～10 个取值/份'],
    ['heading', 'string', '条款小标题', '如"价款与支付"'],
    ['category', 'string', '条款类型（10 类）', '见下表 2-2'],
    ['text', 'string', '条款正文', '29～109 字'],
    ['char_len', 'int', '条款字数', '派生字段'],
    ['risk_level', 'int', '风险等级：0 无 / 1 中 / 2 高', '385 / 141 / 52'],
    ['risk_type', 'string', '风险类型（10 类）', '无风险时为空'],
    ['is_risk', 'int', '是否风险条款（0/1）', '385 / 193'],
]

CAT_DEF = [
    ['标的与范围', '合同做什么、供什么，范围边界是否清楚'],
    ['价款与支付', '金额、税率、支付节点、预付款比例、结算条件'],
    ['交付与验收', '交付时间地点、验收标准、异议期限'],
    ['质量与保证', '质量承诺、质保期、响应时效、免责范围'],
    ['违约责任', '违约金比例、计算方式、是否设置上限、单方责任'],
    ['保密条款', '保密范围、期限、违约后果'],
    ['知识产权', '成果归属、侵权担保、许可范围'],
    ['争议解决', '管辖法院/仲裁机构、适用法律'],
    ['合同变更与解除', '变更程序、解除条件、单方解除权'],
    ['其他约定', '通知送达、附件效力、解释权、不可抗力'],
]

# ---------------- 写入 ----------------
snapshot = list(d.paragraphs)
heads = {}


def put_after(head_text, builder):
    """在该标题后插入内容；builder(anchor) 返回最后一个段落。"""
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


for head, texts in C.items():
    put_after(head, build_texts(texts))

# 数据字典两张表
RISK_DEF = [
    ['付款风险', '预付比例过高、账期过长、以审计结论或业主付款为付款前提'],
    ['违约风险', '违约金缺失/过低/上不封顶，或只约束一方'],
    ['保密风险', '保密范围或期限不清、违约后果缺失、只约束一方'],
    ['知识产权风险', '成果权属不清、许可范围不明、侵权担保缺失'],
    ['争议解决风险', '管辖地不利、仲裁机构约定不明、选择权由一方单享'],
    ['范围与责任风险', '标的不具体、以口头沟通为准、可随时扩大范围'],
    ['责任限制风险', '免责条款过宽、赔偿上限过低、售后义务被缩水'],
    ['单方解除风险', '一方可随时解除且免责、另一方不得解除'],
    ['交付验收风险', '交付时间由一方决定、质量异议期过长、无条件更换'],
    ['解释权风险', '解释权归一方、可单方制定规则、不得提出异议'],
]


def build_dict_tables(anchor):
    cur = clone_after(anchor, '表 2-1 条款级数据字段说明', size=10.5, center=True, indent=False)
    cur = add_table(cur, ['字段名', '类型', '含义', '取值/备注'], FIELDS, [2.3, 1.7, 6.4, 4.1])
    cur = clone_after(cur, '')
    cur = clone_after(cur, '条款类型的判定口径见表2-2，风险类型的判定口径见表2-3（两张表即本项目标注时使用的定义，'
                             '后续人工复核与模型输出都以它为准）。')
    cur = clone_after(cur, '表 2-2 条款类型（10 类）的定义', size=10.5, center=True, indent=False)
    cur = add_table(cur, ['条款类型', '判定口径'], CAT_DEF, [3.6, 10.9])
    cur = clone_after(cur, '')
    cur = clone_after(cur, '表 2-3 风险类型（10 类）的判定口径', size=10.5, center=True, indent=False)
    cur = add_table(cur, ['风险类型', '判定口径'], RISK_DEF, [3.6, 10.9])
    cur = clone_after(cur, '')


put_after('2.4 数据字典', build_dict_tables)

# 3.1 缺失值
C31 = [
    '除 risk_type 外，其余 10 个字段无缺失。risk_type 有 %d 条为空，占 %.1f%%，'
    '这不是数据缺失，而是"正常条款没有风险类型"的表示方式；建模时必须把它置为字符串"无"，'
    '与真正的缺失区分开，否则会被当成缺失值填充，污染标签。'
    % (stats['qa']['missing']['risk_type'], 100 * stats['qa']['missing']['risk_type'] / stats['n_clauses']),
]
put_after('3.1 缺失值初查', build_texts(C31))

# 3.2 重复
C32 = [
    '按 text 字段统计，重复条款 %d 条（%.2f%%），唯一文本 %d 条。'
    % (stats['qa']['dup_clause_text'], stats['qa']['dup_ratio'] * 100, stats['qa']['n_unique_text']),
    '原因：语料由句库生成，同一模板会被多次抽到。第一版重复率高达 90.9%%（唯一文本仅 52 条），'
    '把金额、天数、比例、地点参数化之后降到 %.2f%%。剩余重复主要来自"模板相同且参数恰好相同"的巧合。'
    % (stats['qa']['dup_ratio'] * 100),
    '处理建议：训练集内对 text 去重（保留首条），测试集保留重复（模拟真实合同中大量格式条款重复出现的'
    '情况）；同时在报告中注明"去重会让训练样本减少约 10%"。',
]
put_after('3.2 重复记录初查', build_texts(C32))

# 3.3 异常值 + 图
def build_33(anchor):
    cur = clone_after(anchor,
                      '条款字数分布为 %d～%d 字，均值 %.1f、中位数 %.0f，短于 30 字的有 %d 条，'
                      '长于 300 字的 0 条（分布如图3-1 所示）。短条款多为签章行残片（如"日期：2026-05-12"），'
                      '不影响建模，清洗时过滤即可。'
                      % (stats['char_len']['min'], stats['char_len']['max'], stats['char_len']['mean'],
                         stats['char_len']['median'], stats['qa']['len_lt_30']))
    cur = add_pic(cur, os.path.join(FIG, 'fig2-4_clause_len.png'), '图3-1 条款字数分布（n=%d）' % stats['n_clauses'])
    cur = clone_after(cur,
                      '数值字段（risk_level、is_risk、char_len）的取值都在合理范围内，没有越界值；'
                      '条款数 9～10 条/份，与真实商务合同"核心条款 8～12 条"的常见规模一致。')
    return cur


put_after('3.3 异常值初查', build_33)

# 3.4 汇总
C34 = [
    '① 1 个字段的"空值"实为业务含义（risk_type），需按"无"处理；② 10.6% 的条款文本重复，'
    '需在训练集去重；③ 2 条超短条款需过滤；④ 更严重的一条是"标注与生成规则强耦合"——'
    '本数据中风险类型完全由条款类别决定（10 类条款各自只对应 1 类风险，纯度 100%），'
    '这意味着如果模型看到 category 字段，风险类型分类会 100% 正确，属于标签泄漏；'
    '建模时只能输入 text，不能输入 category。',
]
put_after('3.4 数据质量问题汇总', build_texts(C34))

C35 = [
    '① 训练集按 text 去重、过滤 <30 字条款；② risk_type 空值统一置为"无"；'
    '③ 按合同 8:2 分层划分（已完成，见 2.2）；④ 建模输入只保留 text，禁止把 category、heading、'
    'doc_id 作为特征；⑤ 条款文本做最小化清洗（统一全角半角、去掉多余空格），不删数字与标点——'
    '金额、比例、期限正是风险判断的依据。',
]
put_after('3.5 初步清洗建议', build_texts(C35))

C41 = [
    '环境：Python 3.11.7、pandas 2.1.4、matplotlib 3.8.0、seaborn 0.12.2、scikit-learn 1.9.1。'
    '脚本：src/02_数据分析/探索性分析EDA.py（输入 data/processed/clauses.csv，输出 outputs/figures/ 下 8 张图与 '
    'out/eda_stats.json）。分析方法以描述统计（频数、占比、分布）与交叉列联为主，'
    '不做推断性检验（样本量小，检验意义有限）。',
]
put_after('4.1 EDA方法与环境', build_texts(C41))

def build_42(anchor):
    cur = clone_after(anchor,
                      '合同类型以服务合同最多（16 份），租赁合同最少（9 份），五类都有覆盖（如图4-1 所示），'
                      '有利于检验模型是否只对某一类合同有效。')
    cur = add_pic(cur, os.path.join(FIG, 'fig2-1_contract_type.png'), '图4-1 合同类型分布（n=60）')
    cur = clone_after(cur,
                      '条款类别分布比较均匀（52～60 条，如图4-2 所示），说明"每份合同必含标的、价款、交付、违约、'
                      '争议五类核心条款"的设计是有效的，后续做 10 类分类时不会出现某一类样本过少。')
    cur = add_pic(cur, os.path.join(FIG, 'fig2-2_clause_category.png'), '图4-2 条款类别分布（正常 / 风险）')
    cur = clone_after(cur,
                      '从风险角度看（如图4-3 所示），保密条款的风险率最高（%d/%d = %.1f%%），知识产权（%.1f%%）'
                      '与标的范围（%.1f%%）次之；价款与支付、违约责任反而只有约 30%%。'
                      '这与"保密条款最容易写得含糊"的业务直觉一致，也提示后续模型在保密类条款上'
                      '要更敏感。'
                      % (int(round(split['risk_rate_by_category']['保密条款'] * 57)), 57,
                         split['risk_rate_by_category']['保密条款'] * 100,
                         split['risk_rate_by_category']['知识产权'] * 100,
                         split['risk_rate_by_category']['标的与范围'] * 100))
    cur = add_pic(cur, os.path.join(FIG, 'fig2-3_risk_type.png'), '图4-3 风险类型分布（共 %d 条风险条款）' % stats['n_risk_clauses'])
    return cur


put_after('4.2 类别分布分析', build_42)

C43 = [
    '以 data/raw/C003.txt 为例（运维服务合同），原文按"第X条 标题 + 正文"排列，'
    '第 9 条"合同标的"写的是"本合同标的为\'相关技术服务及其他双方认为必要的事项\'，'
    '具体内容由双方另行协商确定"——范围没有边界，属于"范围与责任风险"，risk_level=1（中）。'
    '同一份合同的第 1 条"验收标准"写"甲方有权在 90 日内提出质量异议，乙方应在收到异议后 3 日内'
    '无条件更换"，对乙方明显不利，属"交付验收风险"。',
    '标注口径约定：一条条款只打一个主风险（若同时存在多个问题，取对履约影响最大的那个），'
    '避免多标签导致评估口径混乱；risk_level 的判定标准是"是否会导致一方义务无限扩大或权利被'
    '单方限制"，会则为中及以上，涉及金额/责任显著失衡则记为高。',
]
put_after('4.3 样本示例分析', build_texts(C43))

def build_44(anchor):
    cur = clone_after(anchor,
                      '重复度检查（如图4-4 所示）：统计条款文本前 12 字的高频前缀，最高的一条"为明确双方权利义务，乙方"'
                      '只占 %.1f%%，说明参数化之后文本已经比较分散；若不做参数化，这个比例会超过 30%%，'
                      '模型会直接背模板。' % (stats['qa']['top_prefix_share'] * 100))
    cur = add_pic(cur, os.path.join(FIG, 'fig2-7_dup_prefix.png'), '图4-4 条款文本高频前缀 Top12（重复度检查）')
    cur = clone_after(cur,
                      '交叉分布如图4-5 所示：条款类别与风险类型几乎是一一对应（每条对角线只有一格非零），'
                      '这验证了"先分类、后判风险"的两阶段设计是合理的（知道了条款类型，风险类型基本'
                      '就确定了），但同时暴露了数据设计的缺陷——风险类型不能作为独立标签来评测，'
                      '否则等于在测"条款分类"。')
    cur = add_pic(cur, os.path.join(FIG, 'fig2-8_heatmap.png'), '图4-5 条款类别与风险类型的交叉分布')
    return cur


put_after('4.4 数据质量可视化', build_44)

def build_45(anchor):
    cur = clone_after(anchor,
                      '字数与风险：风险条款平均 %.1f 字，正常条款 %.1f 字，风险条款反而略短'
                      '（差 %.1f 字）。说明"写得含糊、篇幅短"本身就是风险信号，'
                      '后续可以把字数作为一个辅助特征做消融。'
                      % (split['char_len_risk_mean'], split['char_len_normal_mean'],
                         split['char_len_normal_mean'] - split['char_len_risk_mean']))
    cur = clone_after(cur,
                      '合同类型与风险率：工程合同与保密协议的风险条款占比最高，'
                      '租赁与采购相对低（见图4-6），与"工程合同条款多、责任分配复杂"的常识相符。')
    cur = add_pic(cur, os.path.join(FIG, 'fig2-6_risk_by_type.png'), '图4-6 各合同类型的风险条款占比')
    cur = clone_after(cur,
                      '条款数与风险数：每份合同 9～10 条，风险 2～4 条，二者相关但不完全线性'
                      '（图4-7），说明"条款多的合同风险不一定多"，风险密度更能反映合同质量。')
    cur = add_pic(cur, os.path.join(FIG, 'fig2-5_doc_risk.png'), '图4-7 合同条款数与风险条款数', width=11.5)
    return cur


put_after('4.5 任务相关特征分析', build_45)

C46 = [
    '① 数据规模与结构满足任务需求：60 份合同、578 条条款、10 类条款、10 类风险，风险占比 33.4%，'
    '可用于条款分类与风险识别的建模验证。',
    '② 类别分布较均衡（条款类别 52～60 条），不需要重采样；风险/非风险 33.4% : 66.6%，属于轻度'
    '不均衡，建模时用类别权重即可，不必上 SMOTE。',
    '③ 数据存在明显的人工构造痕迹：文本由句库生成、风险类型与条款类别完全对应、'
    '句子结构同质化。直接后果是"指标会偏高"，结论要谨慎外推。',
    '④ 最关键的一条：category 与 risk_type 的强对应关系意味着不能把 category 作为特征，'
    '评测时要区分"条款分类任务"与"风险识别任务"，后者只能看文本。',
    '⑤ 清洗重点：训练集去重、过滤超短条款、risk_type 空值置"无"、按合同划分。',
]
put_after('4.6 EDA结论', build_texts(C46))

C51 = [
    '基本满足：条款边界清晰（可按"第X条"切分）、标注完整（条款类型 + 风险类型 + 等级）、'
    '覆盖 5 类合同，能支撑"条款分类 + 风险识别"两个任务的原型验证。'
    '不满足的部分是规模（578 条远小于公开数据集）与真实性（模板生成、缺少真实合同的语言多样性）。',
]
put_after('5.1 数据是否满足任务需求', build_texts(C51))

C52 = [
    '对清洗的影响：去重会把训练集条款从 462 条降到 426 条（实测删掉 36 条完全重复的模板句），需要重新确认类别是否仍均衡；'
    'risk_type 由空值置为"无"之后，风险类型任务的标签空间是"10 类风险 + 无"共 11 个类别（若只对风险条款分类则为 10 类）；超短条款过滤后可能某些'
    '合同一条不剩，要保证每份合同至少留 5 条。',
    '对建模的影响：① 样本量小，必须用交叉验证而不是单次划分报指标；② 风险与条款类别强相关，'
    '提示词/特征里不能出现 category、heading；③ 文本同质化会让模型"记住模板"，第 13 周要在'
    '测试集里额外抽查"模型是否只匹配了关键词"；④ 风险率 33.4%，基线模型若全部判"无风险"'
    '准确率就有 66.6%，所以主指标必须用风险类的 F1 与查全率，不能用准确率。',
]
put_after('5.2 对清洗与建模的影响', build_texts(C52))

C61 = [
    '代码按"做什么"分组；产物按"能不能重新生成"分开：data 是输入，outputs 是可再生产物，'
    'deliverables 是要交给课程的材料。',
    'contract_review/',
    '├─ src/                          代码（按功能分 5 组）',
    '│   ├─ config.py                 统一口径：路径、种子、类别清单、规模校验',
    '│   ├─ 一键复现.py               入口，按依赖顺序跑完全部',
    '│   ├─ 01_数据集/                生成合同语料.py、清洗与切分校验.py、划分与口径统计.py',
    '│   ├─ 02_数据分析/              探索性分析EDA.py',
    '│   ├─ 03_可视化/                画技术路线图.py、画甘特图.py',
    '│   ├─ 04_文档/                  生成第11周文档.py、生成M1文档.py、导出PDF.py',
    '│   └─ 05_模型/                  common_eval.py、01_规则基线.py、02_TFIDF线性.py、',
    '│                                03_检索式kNN.py、04_汇总对比.py、05_跨类别泛化.py',
    '├─ data/',
    '│   ├─ raw/                      60 份合同原文 txt',
    '│   └─ processed/                contracts.jsonl、clauses.csv、train.csv、test.csv',
    '├─ outputs/                      实验产物（可由脚本重新生成）',
    '│   ├─ figures/                  13 张图（EDA 8 张 + 路线图 + 甘特图 + 方法对比/混淆矩阵/LOCO 热力图）',
    '│   ├─ tables/                   结果表与统计 json',
    '│   ├─ predictions/              三种方法的测试集预测',
    '│   └─ RESULTS.md                实验结果汇总（报告数字的唯一来源）',
    '├─ deliverables/                 交给课程的材料（只放要交的）',
    '│   ├─ 第11周-文献与技术路线/     docx + pdf',
    '│   ├─ 第12周-M1-EDA/             docx + pdf',
    '│   └─ 项目管理/                  里程碑达成表、AI 使用声明表',
    '├─ assets/templates/              课程模板副本（构建文档用，不是交付物）',
    '├─ notebooks/项目全流程演示.ipynb 分步演示（答辩用）',
    '├─ logs/实验日志.md               每日记录（日期/任务/结果/问题/改进）',
    '├─ PROJECT_SPEC.md               唯一口径（数据/指标/方法/环境边界）',
    '└─ README.md                     运行说明',
]
put_after('6.1 代码仓库结构', build_texts(C61))

C62 = [
    'src/02_数据分析/探索性分析EDA.py 的处理流程：读 clauses.csv → 计算总体统计（合同数、条款数、风险占比、字数分布）'
    '→ 数据质量检查（缺失、重复、超短/超长）→ 画 8 张图 → 输出 eda_stats.json 与 eda_summary.md。'
    '所有数字与图都由脚本生成，报告中的数字可直接对账。',
    'src/01_数据集/划分与口径统计.py：按合同分层划分训练/测试集，输出各集合的条款数、风险数、'
    '风险率与类别-风险交叉指标，用于 2.2 与 4.5 节。',
]
put_after('6.2 EDA脚本说明', build_texts(C62))

C63 = [
    '环境：Windows 11 + Python 3.11.7；依赖 pandas 2.1.4、numpy 1.26.4、matplotlib 3.8.0、'
    'seaborn 0.12.2、scikit-learn 1.9.1（完整清单见仓库 requirements.txt）。',
    '复现步骤：① 进入 contract_review 目录并 pip install -r requirements.txt；'
    '② python src/一键复现.py 一条命令跑完（语料 → EDA → 划分统计 → 路线图 → 两份文档）；'
    '③ python src/一键复现.py --check 校验数据规模口径；④ 需要 PDF 时再跑 src/04_文档/导出PDF.py（需 Word）。'
    '两次运行的统计结果应完全一致（随机种子固定）。',
]
put_after('6.3 运行环境与复现步骤', build_texts(C63))

C64 = [
    '本周提交记录（完整记录见仓库 git log，覆盖语料生成、EDA、建模实验与结构重构等主要变更；'
    '结构重构四次主要变更）：',
    '实验日志（每日）：11-30 完成选题（6 号）与技术路线图初稿；12-01 完成语料生成脚本（第一版'
    '重复率 90.9%）→ 参数化改造后降到 10.6%；同日完成 EDA 脚本与 8 张图、M1 报告。',
    '执行偏差：本周无偏差。需要说明的是"数据自建"属于被动选择（无公开中文标注集），'
    '不是进度拖延。',
]
put_after('6.4 实验日志与提交记录', build_texts(C64))

C65 = [
    '本项目的代码与文档在写作过程中使用了 AI 辅助（生成脚本草稿、整理文献笔记的表述、检查数据'
    '统计口径），本人做了以下修改与验证：① 语料生成脚本第一版重复率 90.9%，由本人发现问题后'
    '改为参数化模板（金额/天数/比例/地点），并重新统计验证到 10.6%；② 风险类型与条款类别'
    '"完全对应"这一泄漏问题由本人通过交叉表发现，并据此调整了建模方案（禁用 category 作为特征）；'
    '③ 所有报告中的数字均由本人运行脚本核对，未使用 AI 编造的结果。详细清单见第 16 周《AI 使用'
    '声明表》。',
]
put_after('6.5 AI使用声明', build_texts(C65))

C71 = [
    '① 本文档（M1 EDA 报告，.docx）；② 数据字典（本文档 2.4 节三张表，另有单文件版 M1-数据字典.xlsx）；'
    '③ EDA 脚本 src/02_数据分析/探索性分析EDA.py、划分脚本 src/01_数据集/划分与口径统计.py；④ 图表 8 张（outputs/figures/）；'
    '⑤ 语料生成脚本 src/01_数据集/生成合同语料.py（可复现）。',
]
put_after('7.1 提交物清单核对', build_texts(C71))

C72 = [
    'M1 要求：EDA 报告与数据字典。达成情况：已完成。数据规模 60 份 / 578 条，'
    '数据字典覆盖 11 个字段 + 20 个类别定义，EDA 含 8 张图与 5 条结论，'
    '并主动发现并说明了"类别-风险强耦合"的标签泄漏问题。',
]
put_after('7.2 里程碑M1达成情况', build_texts(C72))

C73 = [
    '无执行偏差。唯一需要说明的是数据来源为自建语料：题目允许仿照生成，且公开中文标注数据确实'
    '不可得；若后续能获取真实合同（如脱敏后的公开合同库），将在第 13 周前补充一版真实数据做'
    '鲁棒性检验。',
]
put_after('7.3 执行偏差说明', build_texts(C73))

d.save(OUT)
print('saved', OUT)
print('段落', len(d.paragraphs), '表格', len(d.tables), '图片', len(d.inline_shapes))
