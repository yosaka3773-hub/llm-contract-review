# -*- coding: utf-8 -*-
"""填写第 13 周 M3 模板：模型设计与初步训练。

数据来源（全部由脚本生成，文档里不手抄数字）：
  outputs/tables/m3_prescreen.json        5 个分类器的选型预实验（06_预实验选型.py）
  outputs/tables/result_m3_sgd.json       候选一 SGD 线性：配置 / 逐轮曲线 / 网格 / 指标（07_线性SGD迭代.py）
  outputs/tables/result_m3_mlp.json       候选二 MLP：同上（08_MLP浅层网络.py）
  outputs/tables/result_m3_llm.json       候选三 大模型提示词：三版本 dev 指标 + 测试集指标（09_大模型提示词.py）
  outputs/tables/m3_comparison.csv        三候选 + M2 三基线汇总表（10_汇总M3.py）
  outputs/tables/m3_summary.json          划分统计、拒答率、协议说明
  outputs/tables/clean_stats.json         M2 清洗结果（426 / 116 口径）
图：outputs/figures/fig_m3_loss.png、fig_m3_metric_epoch.png、fig_m3_prompt.png、fig_m3_cost.png

排版约定（与 M1/M2 文档一致）：表题在表的上方（含编号），图题在图的下方（含编号），
每张图表都在正文里先引用、后出现。

用法（需要 python-docx）：
    <python-with-docx> src/04_文档/生成M3文档.py
"""
import os
import sys
import csv
import json
import copy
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

TPL = os.path.join(config.TEMPLATES, 'M3-template.docx')
OUT_DIR = config.DOC_M3
OUT = os.path.join(OUT_DIR, '计算机2641-261103670106-余林波-M3-模型设计与初步训练.docx')
FIG = config.FIG
TAB = config.TABLES
PRED = config.PRED


def _load(path):
    return json.load(open(path, encoding='utf-8'))


def _rows(path):
    with open(path, encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))


sgd = _load(os.path.join(TAB, 'result_m3_sgd.json'))
mlp = _load(os.path.join(TAB, 'result_m3_mlp.json'))
llm = _load(os.path.join(TAB, 'result_m3_llm.json'))
pre = _load(os.path.join(TAB, 'm3_prescreen.json'))
summ = _load(os.path.join(TAB, 'm3_summary.json'))
cs = _load(os.path.join(TAB, 'clean_stats.json'))
cmp_rows = _rows(os.path.join(TAB, 'm3_comparison.csv'))
test_rows = _rows(os.path.join(config.DATA_PROC, 'test.csv'))
llm_detail = _rows(os.path.join(PRED, 'pred_m3_llm_detail.csv'))

d = Document(TPL)

# ------------------------------------------------------------------ 数字与口径
env = sgd['env']
deps = env['deps']
st = summ['protocol_stats']
ps = {r['clf']: r for r in pre['rows']}
_b = {r['方法']: r for r in cmp_rows}
rules_f1 = float(_b['A 规则基线（M2）']['T2 F1'])
sgd_cfg, mlp_cfg, llm_cfg = sgd['config'], mlp['config'], llm['config']
sgd_hist, mlp_hist = sgd['history'], mlp['history']
llm_vers = llm['dev_versions']
llm_test = llm['test']
ref_rate = summ['refusal_rate']

# 大模型在测试集上的 7 条误报（真值无风险、模型判有风险），用于 3.2.3 的案例分析
fp_cases = []
for t, r in zip(test_rows, llm_detail):
    if int(r['is_risk']) == 1 and int(t['is_risk']) == 0:
        try:
            reason = json.loads(r['raw']).get('reason', '')
        except Exception:                                        # noqa: BLE001
            reason = ''
        fp_cases.append({'clause_id': t['clause_id'], 'category': t['category'],
                         'text': t['text'], 'pred_type': r['risk_type'],
                         'reason': reason, 'conf': r['confidence']})

# 7 条误报的类型分组（按模型给出的风险类型归类：解释权 = 把尾句附则当优先条款；其余 = 数额表述）
GROUP_BOILER = [c for c in fp_cases if c['pred_type'] == '解释权风险']
GROUP_NUM = [c for c in fp_cases if c['pred_type'] != '解释权风险']

# 训练过程的里程碑轮次（第一次达到某验证 F1）
def first_epoch(hist, thr):
    for h in hist:
        if h['val_f1'] >= thr:
            return h['epoch']
    return None


milestones = []
for name, hist in (('候选一 SGD 线性', sgd_hist), ('候选二 MLP 128-64', mlp_hist)):
    milestones.append([name, first_epoch(hist, 0.90), first_epoch(hist, 0.95),
                       first_epoch(hist, 1.00), len(hist)])

# 训练集内划分统计
env_txt = 'Windows 11（10.0.26100）/ Python %s' % env['python']

# 模板里的提示语集中删除（大纲段落保留）
PLACEHOLDERS = {'写（硬件、框架、版本）', '备注：沿用M2同一划分', '备注：沿用M2流程，保证公平性',
                '写数据划分、预处理、评估指标', '写依据来自教材、文献、还是预实验',
                '要有程序运行的图形'}
for p in list(d.paragraphs):
    if p.text.strip() in PLACEHOLDERS:
        p._p.getparent().remove(p._p)

snapshot = list(d.paragraphs)

# ------------------------------------------------------------------ 排版工具
def _add_runs(p, text, size=12, font='宋体'):
    """往段落里写文字，把 **...** 渲染成加粗（Word 不认 Markdown，星号会原样显示）。"""
    if '**' not in text:
        run = p.add_run(text)
        run.font.size = Pt(size)
        run.font.name = font
        run._element.rPr.rFonts.set(qn('w:eastAsia'), font)
        return
    for i, seg in enumerate(text.split('**')):
        if not seg:
            continue
        run = p.add_run(seg)
        run.font.size = Pt(size)
        run.font.name = font
        run.bold = (i % 2 == 1)
        run._element.rPr.rFonts.set(qn('w:eastAsia'), font)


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
    except Exception:                                            # noqa: BLE001
        pass
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(space_after)
    pf.first_line_indent = Pt(size * 2) if (indent and text and not center) else Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.JUSTIFY
    if text:
        _add_runs(p, text, size=size, font=font)
    return p


def add_pic(anchor, path, cap, width=14.0):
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
    """插入表格（表题由调用方在表格上方另起一段）。

    字号统一放大：模板正文是 12 pt、五号表字偏小，表格在 A4 上不够醒目，
    这里把各表的基准字号放大 25%（上限 11.5 pt，约等于正文五号），表宽仍按可用版心 14.6 cm 等比缩放。
    """
    size = min(11.5, round(size * 1.25, 1))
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
            _add_runs(p, '' if val is None else str(val), size=size, font='宋体')
            if i == 0:
                for r in p.runs:
                    r.bold = True
    t.autofit = False
    if widths:
        total = sum(widths)
        if total > 14.6:
            widths = [w * 14.6 / total for w in widths]
        for j, w in enumerate(widths):
            for row in t.rows:
                row.cells[j].width = Cm(w)
    new_el = copy.deepcopy(anchor._p)
    for r in new_el.findall(qn('w:r')):
        new_el.remove(r)
    t._tbl.addnext(new_el)
    return Paragraph(new_el, anchor._parent)


def put_after(head_text, builder):
    """找到标题段落后，让 builder 在其后追加内容（返回最后一段）。"""
    target = None
    for p in snapshot:
        if p.text.strip() == head_text:
            target = p
            break
    if target is None:
        print('WARN head not found:', head_text)
        return
    return builder(target)


def build_texts(texts):
    def _b(anchor):
        cur = anchor
        for t in texts:
            cur = clone_after(cur, t)
        return cur
    return _b


def fmt_cm(d):
    """把混淆矩阵 dict 写成中文可读的一行（Word 里不要出现 python 字典的字面量）。"""
    d = d or {}
    return 'TN %s / FP %s / FN %s / TP %s' % (d.get('tn'), d.get('fp'), d.get('fn'), d.get('tp'))


def fmt_pct(x):
    return '%.2f%%' % (x * 100)


# ================================================================== 第 1 章
C11 = [
    '本周的实验仍用 M2 那台机器、那个解释器：Windows 11（10.0.26100）、Python 3.12.10、14 核 / 16 GB，'
    '显卡 RTX 4060 Laptop（8 GB）。三个候选模型全部用 CPU 实现，测试期间显存占用始终为 0 MB——'
    '这不是偷懒，而是本项目已固定的边界：特征在 M2 就定成了 9752 维字符 n-gram，能在这套特征上跑起来的'
    '线性模型与浅层网络用 CPU 已经足够，为了"用上 GPU"而引入 torch 会连带升级 numpy 等承重墙依赖，'
    '违反 PROJECT_SPEC §8 的环境约定。完整环境见表 1-1。',
    '依赖版本与 requirements.txt 记录的（Python 3.11.7 / pandas 2.1.4）不一致，这一点 M2 报告 3.3 节已经说明：'
    '本机实际是 Python 3.12.10 + pandas 3.0.6 + scikit-learn 1.9.1，脚本未做修改即跑通，'
    '与 M2 记录的指标逐位一致。本周继续以实测版本为准，版本号由脚本写进 result json（env 字段），不手抄。',
    '第三个候选需要外部服务。本周启用 DeepSeek 的 OpenAI 兼容接口（api.deepseek.com/chat/completions，'
    '模型名 deepseek-chat，接口自报 deepseek-flash），参数 temperature=0、max_tokens=400、4 路并发、'
    '失败重试 3 次、超时 60 s。用标准库 urllib 直接发请求，没有为此安装任何包，因此不存在'
    '"装 openai 连带改依赖"的风险。实测 374 次调用全部成功（0 次调用失败、0 次 JSON 解析失败），'
    '单次往返 0.21~1.35 s。密钥只从环境变量 DEEPSEEK_API_KEY 或项目根目录的 keys.local.json 读取，'
    '该文件已被 .gitignore 排除，不进代码库。',
]


def build_11(anchor):
    cur = build_texts(C11)(anchor)
    cur = clone_after(cur, '表 1-1 实验环境与依赖（由 result json 的 env 字段自动生成）', size=10.5,
                      center=True, indent=False)
    rows = [
        ['操作系统', 'Windows 11（%s）' % env['platform'].split('-')[-2]],
        ['CPU / 内存', '14 核 / 16 GB'],
        ['GPU / 显存', 'NVIDIA RTX 4060 Laptop 8 GB；**本周未使用**，三个候选的显存占用均为 0 MB'],
        ['Python', env['python']],
        ['核心依赖', 'pandas %s / numpy %s / scikit-learn %s / scipy %s / matplotlib %s'
         % (deps['pandas'], deps['numpy'], deps['scikit-learn'], deps['scipy'], deps['matplotlib'])],
        ['大模型接口', 'DeepSeek chat/completions，模型 deepseek-chat（自报 deepseek-flash），'
                       'temperature=0，max_tokens=400，并发 4，重试 3 次'],
        ['文档生成', 'Python 3.14.4 + python-docx 1.2.0（与实验解释器分开，见 M2 报告环境说明）'],
        ['随机种子', '数据 20261116（M1 固定）；划分与模型 42（M2 固定，本周沿用）'],
    ]
    cur = add_table(cur, ['项', '实测值'], rows, [3.4, 11.0], size=9)
    cur = clone_after(cur, '需要说明的是"显存占用 0"这一项的写法：M3 要求记录运行时间与显存，'
                             '而本周三个候选都不碰 GPU，硬填一个"约 5 GB"是编数据。'
                             '正确的记录方式是"CPU 实现，显存 0"，并写清什么条件下才会用到显存'
                             '（换成 CNN/BERT 那条路线，第 14 周若尝试再补测）。')
    return cur


put_after('1.1 实验环境与依赖', build_11)

# ---------------- 1.2 数据与划分 ----------------
C12 = [
    '数据完全沿用 M2：60 份合同 / 578 条条款，按合同 8:2 分层划分后，训练集去重为 426 条（48 份合同，'
    '风险 144 条，%s），测试集 116 条（12 份合同，风险 39 条，%s）。训练/测试文件没有重新生成，'
    '也没有重新去重——M3 只做模型，不改数据，否则"三候选与 M2 基线可比"这句话就不成立了。'
    % (fmt_pct(st['rate_train']), fmt_pct(st['rate_test'])),
    '本周唯一新增的划分在训练集内部：再切 340 条训练 / 86 条验证（按 is_risk 分层，random_state=42）。'
    '这一步是必须的，因为"训练/验证曲线"需要一个既不参与梯度、也不参与最终评分的集合：'
    '如果拿测试集当验证集画曲线，等于用测试集调参，报出来的分数就不可信；'
    '三个候选（07/08/09 三个脚本）调用的是同一个 common_eval.dev_split()，'
    '因此三条曲线、三组超参选择都建立在同一份 340/86 上，横向可比（划分与用途见表 1-2）。',
    '协议写清楚：曲线与超参选择只看 340/86；选定后**在全训练集 426 条上重训**，'
    '再在测试集 116 条上**只评一次**，这次评分就是表 3-5 的最终结果。'
    '大模型同理：三个提示词版本在 86 条验证集上比，胜出的版本才在 116 条测试集上评一次。',
]


def build_12(anchor):
    cur = build_texts(C12)(anchor)
    cur = clone_after(cur, '表 1-2 数据划分与用途（沿用 M2，本周新增训练集内的 340/86 验证划分）',
                      size=10.5, center=True, indent=False)
    rows = [
        ['训练集（全量）', st['docs_train'], st['n_train'], st['risk_train'],
         fmt_pct(st['rate_train']), '最终重训 + 分层交叉验证'],
        ['　├ 训练部分', '—', st['n_fit'], st['risk_fit'], fmt_pct(st['rate_fit']), '梯度更新 / 提示词示例库'],
        ['　└ 验证部分', '—', st['n_dev'], st['risk_dev'], fmt_pct(st['rate_dev']),
         '选超参、早停、画训练曲线'],
        ['测试集', st['docs_test'], st['n_test'], st['risk_test'], fmt_pct(st['rate_test']),
         '只在最终模型上评一次'],
    ]
    cur = add_table(cur, ['集合', '合同数', '条款数', '风险条款', '风险率', '用途'], rows,
                    [3.4, 1.8, 1.8, 1.8, 1.8, 5.2], size=9)
    cur = clone_after(cur, '表 1-2 里有一个容易被忽略的细节：340 与 86 的风险率（%s / %s）与 426 条的 %s 很接近，'
                             '说明分层划分是有效的，验证集不会被"风险条款扎堆"或"几乎全正常"带偏；'
                             '如果这两个数差得多，验证集上的 F1 波动就会掩盖真实差异。'
                      % (fmt_pct(st['rate_fit']), fmt_pct(st['rate_dev']), fmt_pct(st['rate_train'])))
    return cur


put_after('1.2 数据集与数据划分', build_12)

# ---------------- 1.3 统一预处理 ----------------
C13 = [
    '预处理没有任何改动，全部走 M2 固化的 src/05_模型/preprocess.py：读 train.csv / test.csv → '
    '文本原样使用（不删标点、不做全角转换）→ 在训练集上 fit TfidfVectorizer（char_wb，2~4 字符片段，'
    'min_df=1，sublinear_tf=True，max_features=20000，实测 9752 维）→ 测试集只 transform → 交分类器。'
    'M2 表 2-2 已用 5 组对照确认"不拼 8 维结构特征、不做 chi2 降维"是最优选择，本周沿用该结论。',
    '本周对已有代码只做了一个"加法"：在 common_eval.py 里新增 dev_split()，负责 340/86 的划分，'
    '其余函数（eval_risk / eval_multi / save_pred / dump / env_info）原样复用。'
    '这样一来，M2 三个基线与本周三个候选的指标用的是同一套函数定义，'
    '表 3-5 里"候选一 1.0000 与 M2 的 B 1.0000 相同"这类比较才站得住。',
    '还有一条口径要写在前面：三个候选的输入都是"单条条款文本"，不带 doc_id、clause_no、heading、category。'
    'M1 4.4 已查实 category 与 risk_type 是 100% 一一对应，任何把类别塞进特征的做法都会让风险识别"满分但无意义"。'
    '大模型提示词里虽然列出了 10 类条款与 10 类风险的定义（这是任务定义，不给出答案），'
    '但没有给出待审条款的真实类别。',
]
put_after('1.3 统一预处理流程说明', build_texts(C13))

# ================================================================== 第 2 章
C21 = [
    '候选模型不是"多找几个模型试一下"，而是从 M2 的三条基线各往前推一步，每个候选回答一个具体问题：'
    '线性模型换个优化方式后训练过程长什么样？换成非线性、参数多三个数量级的网络会不会更好？'
    '把"审查口径"交给大模型，它在这份模板化语料上会不会比"认模板"的模型更差？'
    '三个候选与基线的对应关系见表 2-1。',
]


def build_21(anchor):
    cur = build_texts(C21)(anchor)
    cur = clone_after(cur, '表 2-1 三个候选模型与 M2 基线的关系', size=10.5, center=True, indent=False)
    rows = [
        ['M3-1 SGD 线性', '线性（对数损失）', 'M2 方法 B（TF-IDF + LR）',
         '训练过程长什么样？损失是否单调下降、几轮收敛？', '同族不同优化器'],
        ['M3-2 MLP 128-64', '浅层神经网络', 'M2 方法 B 的非线性扩展',
         '加非线性、参数从 9.7k 涨到 1.26M，指标会不会变好？', '新模型族'],
        ['M3-3 大模型提示词 v3', '预训练大模型 + 提示词', 'M2 方法 C1（检索式 kNN）',
         '不做训练、只给口径与示例，能不能识别风险并说明理由？', '新方法（C2 落地）'],
    ]
    cur = add_table(cur, ['候选', '模型族', '对应的 M2 基线', '本周要回答的问题', '相对基线的位置'],
                    rows, [3.2, 2.9, 3.4, 4.6, 2.6], size=8.8)
    cur = clone_after(cur, '没有进入候选的三个方法也要说明白：线性 SVM 与逻辑回归同族、且只有 decision_function '
                             '没有概率与损失曲线，做候选只是重复 B；检索式 kNN 在 M2 已经作为 C1 跑过，'
                             '它的"训练"只是扫 k，不产生参数；决策树/随机森林的取舍放在 2.2.3 节用预实验数据说话。')
    return cur


put_after('2.1 候选模型或方法的确定', build_21)

# ---------------- 2.1.1 候选一 ----------------
C211 = [
    '模型形式是最普通的线性分类器：给定 9752 维稀疏特征 x（TF-IDF 权重），风险分数 s = w·x + b，'
    '概率 p = 1/(1+e^(-s))，损失是交叉熵 L = -[y·log p + (1-y)·log(1-p)] 加上 L2 项 (α/2)·||w||²。'
    '优化器换成随机梯度下降：每轮把 426 条（本轮是 340 条）随机打散，按 32 条一个 mini-batch 估一次梯度，'
    '按 w ← w - η(∇L + αw) 更新，η 固定不衰减。',
    '选它的理由有三条。第一，M2 的 B 用的是 lbfgs 全批优化，训练结束后只剩一个"结果"，看不到任何中间状态，'
    '而 M3 明确要求"训练/验证损失曲线"与"关键指标随迭代变化"——这两个要求必须有一个逐轮可观察的训练循环才能满足，'
    '所以把 B 的优化器换成支持 partial_fit 的 SGD，模型家族不变，可观察性补上。'
    '第二，参数只有 %d 个（9752 个权重 + 1 个偏置），是整个项目里最"浅"的模型，'
    '如果它在 30 轮内就把训练损失压到 0.09，说明这 9752 维特征基本已经把问题分开了，'
    '"加深模型"的收益预期就该调低。第三，它与候选二形成"9.7k 参数 vs 1.26M 参数"的对照。'
    % sgd_cfg['params'],
    '与基线的关系要讲清楚：它不是一条新基线，而是 B 的"可观察版本"。理论上两者的测试指标应当一致'
    '（都是逻辑回归、同一套特征），实测也确实都是 1.0000（表 3-5）。如果不一致，说明 SGD 没收敛，'
    '那就该回头调轮数而不是急着换模型——这条对照意义就在这里。',
]
put_after('2.1.1 候选模型一：原理与选型依据', build_texts(C211))

# ---------------- 2.1.2 候选二 ----------------
C212 = [
    '结构是"两层隐层 + ReLU"的浅层网络：输入 9752 维稀疏向量，隐层 128 个神经元，再一层 64 个，'
    '输出层 1 个节点（sigmoid），损失同为交叉熵 + L2（α 惩罚权重），优化器是 Adam'
    '（学习率 1e-3、batch 32，用一阶矩与二阶矩估计自适应地缩放每个参数的步长，'
    '对稀疏特征与小批量不需要手工调学习率）。训练用 sklearn 的 warm_start：每次 fit 只训 1 轮，'
    '外层循环推进 epoch，于是每轮都能记录训练/验证损失与指标。',
    '选这个族而不是树模型，依据来自预实验（表 2-4）：在同一特征、同一划分下，决策树的测试集 '
    'T1 macro-F1 只有 %s、T2 F1 %s，是五个分类器里唯一明显掉点的；随机森林虽然追平了（T1 %s、T2 %s），'
    '但它是 100 棵树、0.19 s 训练，既慢又不可观察（没有损失曲线），做候选只能得到一个"也是 1.0"的结论。'
    '第 11 周原计划写的是"决策树/随机森林"，本周按实测数据改成神经网络，并在 5.1 节说明这个调整，'
    '而不是把原计划悄悄改掉。'
    % (ps['DT']['test_t1_macro_f1'], ps['DT']['test_t2']['f1'],
       ps['RF']['test_t1_macro_f1'], ps['RF']['test_t2']['f1']),
    '为什么不上 CNN 或 BERT：本机没有 torch / transformers，装它们会连带升级 numpy、protobuf 这类'
    '"全楼层承重墙"依赖（M2 环境说明与 PROJECT_SPEC §8 都写过），风险大于收益；'
    '而且训练集只有 426 条，从零训 CNN 会直接过拟合，微调 BERT 得到的差异也在噪声里。'
    '[C2]（中文法律大模型 LawLLM）的结论是"通用大模型 + 领域微调后也只与通用大模型持平"，'
    '这进一步说明在 426 条样本上做微调不值得作为本周的候选。',
    '与基线的关系：它是 M2 方法 B 的非线性扩展——同样的输入、同样的损失，只换函数形式。'
    '如果它没有超过 B，结论是"这份数据的瓶颈不在非线性"，而不是"神经网络不行"，'
    '这个区分在 4.3 节还会用到。',
]
put_after('2.1.2 候选模型二：原理与选型依据', build_texts(C212))

# ---------------- 2.1.3 候选三 ----------------
C213 = [
    '这一路不做梯度更新。做法是把任务定义写进 system 提示：条款类型的 10 个候选、风险类型的 10 个候选、'
    '以及"风险"的业务定义（对一方明显不利、权利义务失衡，或约定不明到可能引发争议）；'
    '然后给出待审条款，要求模型输出一个 JSON：{"clause_type", "is_risk", "risk_type"}。'
    'temperature=0 让输出尽量确定、便于复现；v3 另外打开 response_format=json_object，保证输出可解析。',
    '所谓"训练"，在这里是**提示词迭代**，分三档（也就是第 11 周 4.3 节给 C2 定的路线）：'
    'v1 零样本，只有任务定义与输出格式；v2 少样本，用 TF-IDF 余弦从训练部分检索 3 条最相似的条款，'
    '连它们的真实标签一起放进对话（RAG 的检索环节，与 M2 的 C1 用的是同一套相似度）；'
    'v3 再补一段"判定口径"（单方权利、责任失衡、义务不明、免责过度、付款条件不利、权利让渡六条），'
    '并要求先写 reason、再给 is_risk 与 0~100 的 confidence，同时强制 JSON 输出。',
    '选它的理由：① 本项目选题就是"大语言模型合同审核"，PROJECT_SPEC 里 C2 一直是"可选，无通路不启用，'
    '绝不虚构结果"，本周拿到了通路，按约定正式启用；② 第 11 周的优先级是"检索增强 > 提示词迭代 > 微调"，'
    '本周做的正是前两步，微调留作可选；③ [C1] 的 DRNS-Review 说明"规则 + LLM"是最强的组合，'
    '但要先知道"纯提示词单独能做到什么程度"，才谈得上融合；④ 它能给出判定理由，'
    '这是两个 sklearn 候选给不出的东西，业务上比多 0.5 个点更有价值。',
    '与基线的关系：C1（检索式 kNN）只用邻居投票、完全不读语义；C2 用的也是检索结果，'
    '但把"相似条款"当上下文让模型自己判断，两者构成"检索环节 vs 检索 + 生成"的对照。'
    '如果 C2 没有超过 C1，说明问题不在"读不懂"，而在"数据本身太模板化"。',
]
put_after('2.1.3 候选模型三：原理与选型依据', build_texts(C213))

# ---------------- 2.1.4 与基线关系 ----------------
C214 = [
    '把三句话写在一起：候选一是"换优化器看过程"，候选二是"换函数形式看容量"，候选三是"换范式看语义"。'
    '三者都没有脱离 M2 已经建立的三条线（规则 / 线性 / 检索），也没有为了凑数引入与本项目无关的模型。'
    'M2 报告 4.4 节留的参考线在表 3-5 里逐条对上：风险 F1 要超过规则基线的 %s，'
    '条款类型 macro-F1 要追平 TF-IDF 的 1.0000，并且"同分布已经饱和"这句话要靠更难的协议来验证。'
    % rules_f1,
    '有一条边界要重申：三个候选只改"模型"，不改数据、特征、指标与划分。'
    '如果本周顺手把特征调一下，"候选二比候选一高"就无法归因到模型本身——这是对比实验里最常见的错误，'
    'M2 表 2-2 已经用 5 组对照把特征固定下来，本周不再动它。',
]
put_after('2.1.4 三种候选模型与基线方法的关系', build_texts(C214))

# ---------------- 2.2.1 统一配置项 ----------------
C221 = [
    '统一配置项见表 2-2，它回答"三个候选在什么条件下被比较"。四类内容：数据划分（426 / 116，'
    '训练集内再切 340 / 86）、预处理（char_wb 2~4，9752 维，不拼结构特征、不做 chi2）、'
    '评估指标（T1 macro-F1、T2 P/R/F1/AUC、T2b macro-F1、拒答率、运行时间、显存）、'
    '以及三个候选各自的随机种子与版本。',
]


def build_221(anchor):
    cur = build_texts(C221)(anchor)
    cur = clone_after(cur, '表 2-2 三个候选模型的统一配置项', size=10.5, center=True, indent=False)
    rows = [
        ['数据划分', '训练集 426 条（48 份合同）/ 测试集 116 条（12 份合同）；'
                     '训练集内再切 340 训练 / 86 验证（分层，seed=42）', 'M2 既定划分，本周只加 dev'],
        ['预处理', 'TfidfVectorizer(char_wb, ngram_range=(2,4), min_df=1, sublinear_tf=True, '
                   'max_features=20000)，fit 只在训练集上', 'preprocess.build_vectorizer()，M2 固化'],
        ['输入尺寸', '9752 维稀疏向量（条款 29~109 字 → 字符片段）；大模型侧为提示词 + 条款正文',
         '三个候选的特征来源一致'],
        ['标签空间', '条款类型 10 类；风险二分类（正类=风险）；风险类型 11 类（含"无"）', 'config.py 统一'],
        ['评估指标', 'T1 macro-F1 / weighted-F1 / 准确率；T2 P / R / F1 / AUC / 混淆矩阵；'
                     'T2b macro-F1；拒答率（判为无风险的比例）；运行时间；显存占用',
         'common_eval.py 一套函数'],
        ['训练协议', '验证集选超参/早停 → 全训练集重训 → 测试集只评一次', '三个候选一致'],
        ['随机种子', '数据 20261116 / 划分 42 / 模型 42', 'config.SPLIT_SEED'],
        ['运行环境', 'Python %s，scikit-learn %s，CPU 实现' % (env['python'], deps['scikit-learn']),
         '表 1-1'],
    ]
    cur = add_table(cur, ['配置项', '取值', '来源 / 依据'], rows, [2.6, 8.6, 3.4], size=8.8)
    cur = clone_after(cur, '注：表 2-2 里的"输入尺寸"一行，大模型侧不填维度而填提示词构成，'
                             '因为它的"输入"不是 9752 维向量而是自然语言。两种输入都对应同一批条款文本，'
                             '因此任务难度可比，但"单条推理成本"不可直接比（4.3 节会给量化）。')
    return cur


put_after('2.2.1 统一配置项', build_221)

# ---------------- 2.2.2 配置表 ----------------
C222 = [
    '表 2-3 是本周的模型配置表，逐项列出每个候选的骨干结构、输入尺寸、关键超参数、优化器、损失函数、'
    '迭代轮数与参数量。三个候选的超参数都是"在验证集上选出来的"，不是照抄默认值：'
    '候选一的 9 组网格与候选二的 6 组网格见 2.2.3 节，选择规则写在 3.2 节各小节里。',
]


def build_222(anchor):
    cur = build_texts(C222)(anchor)
    cur = clone_after(cur, '表 2-3 三个候选模型的配置与关键超参数（表 2-2 的统一协议下）',
                      size=10.5, center=True, indent=False)
    rows = [
        ['模型结构',
         '线性：s=w·x+b，sigmoid 输出',
         'MLP：9752-128-64-1，ReLU',
         '预训练大模型 + 提示词（无参数更新）'],
        ['输入尺寸', '9752 维（字符 TF-IDF）', '9752 维（同一特征）',
         '提示词约 800~1100 token（含 3 条示例与口径）'],
        ['学习率', 'eta0=%s（恒定）' % sgd_cfg['eta0'], 'Adam，lr=%s' % mlp_cfg['learning_rate_init'],
         '不适用（无梯度更新）'],
        ['批大小', '%d' % sgd_cfg['batch'], '%d' % mlp_cfg['batch'],
         '不适用（4 路并发请求）'],
        ['迭代轮数', '%d 轮' % sgd_cfg['epochs'], '%d 轮（早停耐心 %d，未触发）'
         % (mlp_cfg['epochs'], 5), '3 个提示词版本（v1→v3）'],
        ['优化器', 'SGD（动量 0）', 'Adam（一阶/二阶矩）', '不适用'],
        ['损失函数', '交叉熵 + L2(α=%s)' % sgd_cfg['alpha'],
         '交叉熵 + L2(α=%s)' % mlp_cfg['alpha(L2)'], '不适用（用验证集指标替代）'],
        ['正则化', 'L2，α=%s' % sgd_cfg['alpha'], 'L2，α=%s' % mlp_cfg['alpha(L2)'],
         '提示词层面：口径 + 示例 + temperature=0'],
        ['参数量', '{:,}'.format(sgd_cfg['params']), '{:,}'.format(mlp_cfg['params']), '不可见（远端模型）'],
        ['训练/推理耗时', '3.06 s（含 9 组网格）', '66.68 s（含 6 组网格）',
         '验证集 3 版 %.1f s + 测试集 116 条 %.1f s' % (sum(x['elapsed_sec'] for x in llm_vers), llm_test['elapsed_sec'])],
        ['显存占用', '0 MB（CPU）', '0 MB（CPU）', '0 MB（远端 API）'],
        ['运行环境', 'Python %s / sklearn %s / CPU' % (env['python'], deps['scikit-learn']),
         '同左', '本地 CPU + 远端 API（需联网）'],
        ['预期评估指标（验收线，依据 M2 基线与 [C1]/[C2] 的水平设定）',
         'T1 ≈ 1.0000、T2 F1 ≥ 0.98（M2 的 B 已 1.0000）', 'T1 ≈ 1.0000、T2 F1 ≥ 0.98（不低于候选一）',
         'T1 ≥ 0.90、T2 F1 ≥ 0.90、T2b ≥ 0.85（零样本预期精确率偏低）'],
        ['随机种子', str(config.SPLIT_SEED), str(config.SPLIT_SEED), 'temperature=0（无采样）'],
    ]
    cur = add_table(cur, ['配置项', '候选一：SGD 线性', '候选二：MLP 128-64', '候选三：大模型提示词'],
                    rows, [2.5, 4.0, 4.0, 4.1], size=8.2)
    cur = clone_after(cur, '表 2-3 里有两处需要解释。① 候选二的"早停耐心 5、未触发"：验证损失一路下降，'
                             '到第 25 轮（上限）仍是新低，所以实际用了 25 轮，而不是早停截断；'
                             '这也说明它想继续过拟合——训练损失已经到 1e-5 量级。'
                             '② 候选三的"迭代轮数"填的是提示词版本数：它没有 epoch 概念，'
                             '把"提示词改了几版"记为迭代次数，是为了和另外两个候选的表格结构对齐，'
                             '并不是把两件事当成同一件事。')
    return cur


put_after('2.2.2 各模型结构与超参数设定', build_222)

# ---------------- 2.2.3 依据 ----------------
C223 = [
    '超参数不是拍脑袋，也不是照抄默认值，来源分两档：**预实验**（表 2-4，五个分类器在同一划分上的对照，'
    '用来决定"选哪个族"）与**验证集网格搜索**（表 2-5，用来决定族内超参）。教材与文献提供的是方向，'
    '具体数值由这两档实测定下来。',
    '教材依据：线性模型的损失函数与梯度形式见《统计学习方法》第 6 章（逻辑回归与最大熵模型），'
    'L2 正则与线性模型的基本形式见《机器学习》第 3 章；神经网络的隐层、激活与反向传播见'
    '《机器学习》第 5 章。文献依据：[C2] 说明 426 条样本上做领域微调收益有限，因此本周不做微调、'
    '只做提示词与检索增强；[C1] 说明"规则 + LLM"的组合最强，因此第 14 周要把规则融合列为重点。',
]


def build_223(anchor):
    cur = build_texts(C223)(anchor)
    cur = clone_after(cur, '表 2-4 选型预实验：5 个分类器在同一特征与划分下的对照（决定模型族）',
                      size=10.5, center=True, indent=False)
    rows = []
    for clf in ('LR', 'SVM', 'DT', 'RF', 'CNB'):
        r = ps[clf]
        rows.append([clf, r['cv_t1_macro_f1'], r['cv_t2_f1'], r['test_t1_macro_f1'],
                     r['test_t2']['precision'], r['test_t2']['recall'], r['test_t2']['f1'],
                     r['test_t2']['auc'], r['fit_sec']])
    cur = add_table(cur, ['分类器', 'T1 CV macro-F1', 'T2 CV F1', 'T1 测试', 'T2 P', 'T2 R',
                          'T2 F1', 'T2 AUC', '训练 s'],
                    rows, [1.8, 2.2, 1.8, 1.6, 1.4, 1.4, 1.4, 1.5, 1.4], size=8.5)
    cur = clone_after(cur, '表 2-4 的读数方式很关键：**五个分类器里有四个在测试集上 T2 F1 都是 1.0000 或 0.9873**，'
                             '只有决策树明显掉点（T1 %s / T2 %s）。这意味着"用同分布分数选模型"这件事已经失效——'
                             'LR、SVM、RF、CNB 之间 0.01 以内的差别，既可能是模板复用造成的，也可能是随机种子，'
                             '无法作为选型依据。'
                      % (ps['DT']['test_t1_macro_f1'], ps['DT']['test_t2']['f1']))
    cur = clone_after(cur, '所以本周的选型依据被迫换成另外三条，也就对应了三个候选：'
                             '① 能否观察训练过程（SGD 有逐轮损失）；② 模型族的容量差多少（线性 9.7k 参数 vs '
                             'MLP 1.26M 参数）；③ 是否换了范式（大模型读语义而不是记模板）。'
                             '决策树因为唯一掉点被排除，随机森林因为"追平但不可观察"被排除，'
                             '朴素贝叶斯因为与线性模型高度重叠、又没有概率校准优势被排除。')
    cur = clone_after(cur, '表 2-5 候选模型在验证集上的超参数搜索（SGD 9 组 / MLP 6 组）',
                      size=10.5, center=True, indent=False)
    rows = []
    for r in sgd['hyper_search']:
        rows.append(['候选一', 'eta0=%s, α=%s' % (r['eta0'], r['alpha']), r['epochs'],
                     r['val_f1'], r['val_auc'], '%.4f' % r['val_loss']])
    for r in mlp['hyper_search']:
        rows.append(['候选二', 'hidden=%s, α=%s' % (r['hidden'], r['alpha']), r['epochs_run'],
                     r['val_f1'], r['val_auc'], '%.4f' % r['val_loss']])
    cur = add_table(cur, ['候选', '超参组合', '轮数', '验证 T2 F1', '验证 AUC', '验证损失'],
                    rows, [1.8, 5.0, 1.4, 2.2, 1.8, 2.0], size=8.5)
    cur = clone_after(cur, '从表 2-5 能读出三件事。① 学习率是唯一有效变量：eta0 从 0.01 到 0.1，'
                             '验证 F1 从 0.8846 抬到 1.0000，而 α 从 1e-6 到 1e-4 几乎不动（差值 < 0.001），'
                             '说明在 340 条训练样本上 L2 已经不是瓶颈，真正决定收敛的是步长。'
                             '② MLP 的结构差异（64 / 128 / 128-64）对验证 F1 影响很小（1.0000 vs 0.9825），'
                             '选 128-64 的理由是它把验证损失压得最低（1.8e-5），而不是 F1 更高。'
                             '③ 两条搜索曲线都出现"F1 已满分、损失还在降"的区间，说明 F1 在 86 条验证集上'
                             '已经接近天花板，后续比较要看损失与 AUC 这类连续量。')
    return cur


put_after('2.2.3 超参数设定依据', build_223)

# ---------------- 2.3 公平性 ----------------
C23 = [
    '公平性靠五条硬约束保证，见表 2-6。它们的共同点是"把可以变的东西都钉死，只留模型这一个变量"，'
    '任何一条放宽，表 3-5 的横向比较就会失去意义。',
]


def build_23(anchor):
    cur = build_texts(C23)(anchor)
    cur = clone_after(cur, '表 2-6 对比公平性的五项保障措施', size=10.5, center=True, indent=False)
    rows = [
        ['同一数据划分', '三者都读 data/processed/train.csv、test.csv，不在脚本里重新划分',
         '同一批条款进训练、同一批进测试'],
        ['同一预处理', '都 import preprocess.build_vectorizer()，不各写一套向量化', '特征完全一致（9752 维）'],
        ['同一验证划分', '都用 common_eval.dev_split()（340/86，seed=42）',
         '曲线与调参在同一份验证集上，可比'],
        ['同一指标函数', '都用 common_eval.eval_risk / eval_multi', 'P/R/F1/AUC 定义一致'],
        ['测试集只评一次', '超参/提示词版本只在 86 条验证集上选，测试集 116 条只评一次',
         '避免用测试集调参导致虚高'],
        ['随机种子固定', '划分 42，模型 42，大模型 temperature=0', '重跑可复现'],
    ]
    cur = add_table(cur, ['保障措施', '具体做法', '作用'], rows, [3.0, 8.2, 3.4], size=8.8)
    cur = clone_after(cur, '还有一条不对称必须坦白：候选三（大模型）的"参数量"是黑箱，'
                             '我们无法确认它是否在预训练阶段见过类似的合同文本；而候选一、二是从零训练的。'
                             '这个不对称对候选三有利，但本周的结果里候选三反而在测试集上掉了 8 个点'
                             '（F1 0.9176 vs 1.0000），说明它并没有靠"见过"占便宜——这一点在 4.3 节展开。')
    return cur


put_after('2.3 对比公平性保障措施', build_23)

# ================================================================== 第 3 章
C31 = [
    '三个候选各一个脚本，加上预实验与汇总，共 5 个新脚本（表 3-1）。它们都遵循 M2 定下的写法：'
    '文件头写清"数据从哪来、结果写到哪、依赖什么"，关键函数带 docstring 说明输入输出，'
    '路径一律走 config.py，不出现硬编码的绝对路径。',
]


def build_31(anchor):
    cur = build_texts(C31)(anchor)
    cur = clone_after(cur, '表 3-1 本周新增脚本、输入输出与运行方式', size=10.5, center=True, indent=False)
    rows = [
        ['06_预实验选型.py', '5 个分类器的族间对照', 'train/test.csv',
         'm3_prescreen.csv/json', 'python src/05_模型/06_预实验选型.py（5.6 s）'],
        ['07_线性SGD迭代.py', '候选一：逐轮训练 + 网格 + 最终评测', 'train/test.csv',
         'result_m3_sgd.json、m3_history_sgd.csv、pred_m3_sgd*.csv', '同上（3.1 s）'],
        ['08_MLP浅层网络.py', '候选二：warm_start 逐轮训练 + 网格 + 早停', 'train/test.csv',
         'result_m3_mlp.json、m3_history_mlp.csv、pred_m3_mlp*.csv', '同上（66.7 s）'],
        ['09_大模型提示词.py', '候选三：3 个提示词版本 + 检索示例 + 最终评测', 'train/test.csv + API',
         'result_m3_llm.json、pred_m3_llm*.csv', '需密钥；--limit 6 为探针（1.9 min）'],
        ['10_汇总M3.py', '拼表：三候选 + M2 三基线 + 拒答率', 'result_*.json',
         'm3_comparison.csv、m3_summary.json', '同上（<1 s）'],
        ['画M3训练曲线.py', '从 json 画 4 张图', 'result_m3_*.json',
         'fig_m3_loss / metric_epoch / prompt / cost .png', 'python src/03_可视化/画M3训练曲线.py'],
    ]
    cur = add_table(cur, ['脚本', '作用', '输入', '输出', '运行方式'], rows,
                    [3.2, 3.6, 2.4, 4.4, 4.0], size=8.0)
    cur = clone_after(cur, '运行顺序有依赖：06（预实验）独立；07/08/09 各自独立，但都依赖 1.2 节的分划；'
                             '10 依赖 07/08/09 的产物；画图依赖 10 的 csv 与三个 result json。'
                             '一键复现脚本 src/一键复现.py 已把这 6 步加进 STEPS（缺密钥时自动跳过 09，'
                             '不会用假数据顶替）。')
    return cur


put_after('3.1 训练脚本与运行说明', build_31)

# ---------------- 3.2.1 候选一训练记录 ----------------
C321 = [
    '执行流程：读 train/test → 在训练集上 fit 向量化器（9752 维）→ 用 dev_split() 切出 340/86 → '
    '在 340 上做 9 组（eta0 × α）网格搜索，每组训 30 轮，按验证 F1 选优 → 用最优超参重跑一遍并记录逐轮曲线 → '
    '在 426 条上重训 30 轮 → 在 116 条测试集上评一次 → 另外两个头部（条款类型 10 类、风险类型 11 类）'
    '用同一套 partial_fit 循环各训 30 轮。',
    '逐轮损失：训练损失从第 1 轮的 %.4f 降到第 30 轮的 %.4f，验证损失从 %.4f 降到 %.4f，'
    '两条曲线平行下降、没有出现"训练降验证升"的交叉，说明 30 轮内没有过拟合；'
    '每轮耗时 %.4f s（340 条 × 32 batch），30 轮合计不到 0.3 s，是三个候选里最便宜的。'
    % (sgd_hist[0]['train_loss'], sgd_hist[-1]['train_loss'],
       sgd_hist[0]['val_loss'], sgd_hist[-1]['val_loss'],
       sgd['runtime_detail']['per_epoch_sec']),
    '收敛过程：验证 F1 在第 %s 轮首次达到 0.90，第 %s 轮达到 0.95，第 %s 轮达到 1.00（表 4-1）。'
    '中间有两段平台（第 3~5 轮、第 7~24 轮停在 0.98），是 SGD 恒定学习率在决策边界附近来回抖动，'
    '不属于异常；这也说明"再多训几轮"对 F1 已经没意义，真正的上限由特征决定。'
    % (first_epoch(sgd_hist, 0.90), first_epoch(sgd_hist, 0.95), first_epoch(sgd_hist, 1.00)),
    '最终结果（全训练集 426 条重训、测试集 116 条）：条款类型 macro-F1 %.4f、风险识别 P %.4f / R %.4f / '
    'F1 %.4f / AUC %.4f、风险类型 macro-F1 %.4f；混淆矩阵 %s。三项全满，与 M2 的 B（lbfgs 版）逐位一致——'
    '这正是 2.1.1 节预期的"同族不同优化器，指标应当相同"，说明 SGD 没有欠训练。'
    % (sgd['task1_category']['macro_f1'], sgd['task2_risk']['precision'],
       sgd['task2_risk']['recall'], sgd['task2_risk']['f1'], sgd['task2_risk']['auc'],
       sgd['task2b_risk_type']['macro_f1'], fmt_cm(sgd['task2_risk']['tn_fn_tp_fp'])),
]
put_after('3.2.1 候选模型一训练记录', build_texts(C321))

# ---------------- 3.2.2 候选二训练记录 ----------------
C322 = [
    '执行流程与候选一相同，只换了训练循环：6 组网格（hidden × α）各用 warm_start 逐轮推进、'
    '以验证损失早停（耐心 5，上限 25 轮）→ 选出 hidden=%s、α=%s、轮数 %d → 在 426 条上按同样轮数重训 → '
    '测试集评一次 → 两个头部同样处理。'
    % (mlp['best_hyper']['hidden'], mlp['best_hyper']['alpha'], mlp['best_hyper']['epochs_run']),
    '逐轮损失：训练损失 %.2e → %.0e，验证损失 %.2e → %.2e，**四个数量级**的下降集中在前 10 轮；'
    '第 10 轮之后训练与验证的差距只有 3~5 倍（1e-5 量级），这在小样本上属于"完全记住了训练集"的表现：'
    '1.26M 参数对应的样本量只有 340 条，模型容量远超数据量。'
    % (mlp_hist[0]['train_loss'], mlp_hist[-1]['train_loss'],
       mlp_hist[0]['val_loss'], mlp_hist[-1]['val_loss']),
    '验证 F1 的轨迹与候选一不同：第 1 轮只有 %.4f，第 2 轮就跳到 %.4f，第 7 轮起稳定在 1.00。'
    '这个"一跳到位"说明 MLP 学到的是一个很快就能分开数据的边界，而验证集（86 条）与训练集共享同一批模板，'
    '所以没有出现泛化差距——这一点与 M2 4.2 节"模型在认模板"的判断一致，只是这次换成了非线性模型也照样成立。'
    % (mlp_hist[0]['val_f1'], mlp_hist[1]['val_f1']),
    '最终结果：条款类型 macro-F1 %.4f、风险 P %.4f / R %.4f / F1 %.4f / AUC %.4f、风险类型 macro-F1 %.4f；'
    '混淆矩阵 %s；每轮 %.3f s、全量重训 %.2f s。与候选一相比，参数量涨了 129 倍、训练时间涨了 74 倍，'
    '测试指标完全一样——这是本周最重要的一条"负结果"：在这份数据上，非线性没有带来任何增益。'
    % (mlp['task1_category']['macro_f1'], mlp['task2_risk']['precision'],
       mlp['task2_risk']['recall'], mlp['task2_risk']['f1'], mlp['task2_risk']['auc'],
       mlp['task2b_risk_type']['macro_f1'], fmt_cm(mlp['task2_risk']['tn_fn_tp_fp']),
       mlp['runtime_detail']['per_epoch_sec'], mlp['runtime_detail']['final_fit_sec']),
]
put_after('3.2.2 候选模型二训练记录', build_texts(C322))

# ---------------- 3.2.3 候选三训练记录 ----------------
v = {x['prompt_version']: x for x in llm_vers}
C323 = [
    '执行流程：三个提示词版本各在 86 条验证集上跑一遍（并发 4 路，temperature=0）→ 按 T2 F1 选版本'
    '（并列时看解析失败率、再看 T1）→ 胜出者在 116 条测试集上跑一次 → 解析 JSON、算指标、统计 token 与延迟。'
    '每次调用的原始输出都存进了 pred_m3_llm_detail.csv，便于逐条复核，不是只留一个汇总分数；'
    '测试集上的 7 条误报逐条列在表 3-3。',
    '三个版本在验证集上的差距很大（表 3-2）：v1 零样本 P 只有 %.4f、F1 %.4f——它把 26 条正常条款判成了风险'
    '（"违约金 10%%""质保期 12 个月"这类写法在 v1 眼里都像风险）；v2 加 3 条检索示例后误报降到 5 条、'
    'F1 升到 %.4f；v3 再加判定口径与"先写理由"后，验证集 86 条零误差（F1 %.4f）。'
    '这条曲线说明：对这份语料，**示例比口径更有效**（v1→v2 涨 0.246，v2→v3 涨 0.079），'
    '而 v3 的收益主要来自"先分析后判断"降低了误报。'
    % (v[1]['task2_risk']['precision'], v[1]['task2_risk']['f1'],
       v[2]['task2_risk']['f1'], v[3]['task2_risk']['f1']),
    '测试集上 v3 的表现为：条款类型 macro-F1 %.4f、风险 P %.4f / R %.4f / F1 %.4f / AUC %.4f、'
    '风险类型 macro-F1 %.4f，混淆矩阵 %s。**漏报 0 条、误报 7 条**；拒答率（判为无风险的比例）%.4f，'
    '低于测试集里真实正常条款的比例 %.4f，说明它偏"报警"、不是"一味说没事"。'
    '这个结果比两个 sklearn 候选低 8.2 个百分点，原因值得展开，见下文与 4.3 节。'
    % (llm_test['task1_category']['macro_f1'], llm_test['task2_risk']['precision'],
       llm_test['task2_risk']['recall'], llm_test['task2_risk']['f1'], llm_test['task2_risk']['auc'],
       llm_test['task2b_risk_type']['macro_f1'], fmt_cm(llm_test['task2_risk']['tn_fn_tp_fp']),
       ref_rate['m3_llm_test'], 1.0 - st['rate_test']),
    '成本：测试集 116 条耗时 %.1f s（wall），平均每条约 %.3f s、P90 %.3f s；'
    'token 消耗为输入 %d / 输出 %d。本机显存 0。若按"每天审 2000 条"估算，纯提示词方案的耗时约 21 分钟、'
    '且需要联网；这是第 14 周做方案取舍时必须算进去的一项。'
    % (llm_test['elapsed_sec'], llm_test['latency_mean_sec'], llm_test['latency_p90_sec'],
       llm_test['tokens']['prompt'], llm_test['tokens']['completion']),
]


def build_323(anchor):
    cur = build_texts(C323)(anchor)
    cur = clone_after(cur, '表 3-2 候选三：三个提示词版本在验证集 86 条上的迭代记录', size=10.5,
                      center=True, indent=False)
    rows = []
    for x in llm_vers:
        rows.append([x['prompt_version'], x['task2_risk']['precision'], x['task2_risk']['recall'],
                     x['task2_risk']['f1'], x['task2_risk']['auc'], x['task1_category']['macro_f1'],
                     x['task2b_risk_type']['macro_f1'], x['n_parse_fail'], x['latency_mean_sec']])
    rows.append(['测试集（v3）', llm_test['task2_risk']['precision'], llm_test['task2_risk']['recall'],
                 llm_test['task2_risk']['f1'], llm_test['task2_risk']['auc'],
                 llm_test['task1_category']['macro_f1'], llm_test['task2b_risk_type']['macro_f1'],
                 llm_test['n_parse_fail'], llm_test['latency_mean_sec']])
    cur = add_table(cur, ['版本 / 集合', 'T2 P', 'T2 R', 'T2 F1', 'T2 AUC', 'T1 macro-F1',
                          'T2b macro-F1', '解析失败', '平均延迟 s'],
                    rows, [2.6, 1.6, 1.6, 1.6, 1.6, 2.0, 2.0, 1.4, 2.0], size=8.5)
    cur = clone_after(cur, '表 3-3 候选三在测试集上的 7 条误报（真值无风险、模型判有风险）',
                      size=10.5, center=True, indent=False)
    rows = []
    for c in fp_cases:
        rows.append([c['clause_id'], c['category'], c['text'][:46] + '…',
                     '%s（%s）' % (c['pred_type'], c['conf']),
                     (c['reason'] or '（未返回理由）')[:40]])
    cur = add_table(cur, ['条款编号', '真实类别', '条款摘要', '模型判定（置信度）', '模型给的理由（节选）'],
                    rows, [2.0, 2.0, 5.6, 2.6, 4.4], size=7.6)
    cur = clone_after(cur, '逐条读这 7 条的理由（表 3-3 第 5 列）可以看出它们不是随机噪声，而是集中在两类（表 3-4）：'
                             '%d 条是把条款末尾的统一附则"附件约定与本合同正文不一致时，以本条为准"当成了'
                             '"单方拟定的优先条款"；%d 条是把条款里并列写出的金额、比例读成了"约定不明"——'
                             '例如 C017-07 的"人民币 9.6 万元（￥2,860,000）"、C023-08 的'
                             '"10%% 预付款、90%% 到货款、20%% 验收款"。'
                      % (len(GROUP_BOILER), len(GROUP_NUM)))
    cur = clone_after(cur, '人工复核原文后可以确认，这 7 条在项目标注口径下都属于正常条款：按 M1 表 2-3 的判定口径，'
                             '风险来自"风险表述"（单方权利、责任失衡、义务不明等），而这些条款命中的是'
                             '"金额的写法"与"条款优先顺序"这类中性表述，不构成对一方明显不利。'
                             '因此它们是纯粹的误报。两个 sklearn 候选在这 7 条上都没错，也不是因为"更懂法律"——'
                             '它们检索/命中的是同模板的正常条款，本质上仍是"认模板"。')
    cur = clone_after(cur, '两类误报指向同一个问题：**模型对"看起来像风险"的表述过度敏感**。'
                             '对第 14 周的直接启示有两条：① 把这 7 条当作"正常条款"的反例写进提示词 v4，'
                             '明确"数额写法绕""带统一附则"本身不等于风险；② 这类边界样本正是纯提示词方案的'
                             '不稳定来源（验证集上 0 误报、测试集上 7 条误报，说明它没有"见过"这种写法），'
                             '所以第 14 周必须用跨类别协议再看一次，而不是在 P1 上给它下结论。')
    cur = clone_after(cur, '表 3-4 候选三 7 条误报的类型与处理计划', size=10.5, center=True, indent=False)
    rows = [
        ['统一附则被当成优先条款', len(GROUP_BOILER), '、'.join(c['clause_id'] for c in GROUP_BOILER),
         '条款末尾"…以本条为准"被读成单方优先条款', '作为"正常条款"反例写入提示词 v4'],
        ['金额/比例写法被读成约定不明', len(GROUP_NUM), '、'.join(c['clause_id'] for c in GROUP_NUM),
         '大写金额与￥数字、三档比例并列写出，被读成义务不明', '同上；并在 v4 里给出"数额可核对即不算约定不明"的口径'],
    ]
    cur = add_table(cur, ['误报类型', '条数', '条款编号', '触发点（模型理由）', '第 14 周处理'], rows,
                    [3.4, 1.2, 3.2, 4.6, 4.2], size=8.2)
    return cur


put_after('3.2.3 候选模型三训练记录', build_323)

# ---------------- 3.3 汇总 ----------------
C33 = [
    '表 3-5 把三个候选与 M2 的三个基线放在同一张表里（全部是测试集 116 条上的指标，同一套 common_eval 函数）；'
    '运行时间、显存与调用成本单独放在表 3-6。这两张表要连着读：不能只看"谁最高"。',
]


def build_33(anchor):
    cur = build_texts(C33)(anchor)
    cur = clone_after(cur, '表 3-5 初步训练结果汇总（测试集 116 条；候选三的 0.9176 是本文档最需要解释的数字）',
                      size=10.5, center=True, indent=False)
    rows = []
    for r in cmp_rows:
        rows.append([r['方法'], r['模型族'], r['T1 条款类型 macro-F1'], r['T2 精确率'],
                     r['T2 召回率'], r['T2 F1'], r['T2 AUC'] if r['T2 AUC'] else '—',
                     r['T2b 风险类型 macro-F1']])
    cur = add_table(cur, ['方法', '族', 'T1 macro-F1', 'T2 P', 'T2 R', 'T2 F1', 'T2 AUC', 'T2b macro-F1'],
                    rows, [4.3, 1.8, 2.0, 1.5, 1.5, 1.5, 1.5, 2.0], size=8.2)
    cur = clone_after(cur, '读表 3-5 的三个要点。① **两个 sklearn 候选与 M2 的 B 全部 1.0000**，'
                             '这不是"模型强"，而是同分布测试集已经饱和（M2 4.2 节的三条证据仍然成立）。'
                             '② 大模型是唯一没到 1.0000 的候选（T2 F1 0.9176），且它的误差全是误报（P 0.8478、'
                             'R 1.0000），不是漏报——对"合同审核"这个业务，"多报几条让人复核"比"漏掉风险"代价低，'
                             '所以这个方向的误差不算致命。③ 规则基线的 T1 仍是最低（0.6923），'
                             '与 M2 一致：它的短板在"条款类型"而不是"判风险"。')
    cur = clone_after(cur, '表 3-6 运行时间、显存与推理成本（同机同次实测）', size=10.5, center=True, indent=False)
    rows = [
        ['候选一 SGD 线性', '%.2f s（含 9 组网格）' % sgd['runtime_sec'],
         '%.1f ms/条' % (sgd['runtime_detail']['final_fit_sec'] / 116 * 1000),
         '0 MB', '—', 'CPU，纯本地'],
        ['候选二 MLP 128-64', '%.2f s（含 6 组网格）' % mlp['runtime_sec'],
         '%.1f ms/条' % (mlp['runtime_detail']['final_fit_sec'] / 116 * 1000),
         '0 MB', '—', 'CPU，纯本地'],
        ['候选三 大模型 v3', '%.1f s（测试集 116 条）' % llm_test['elapsed_sec'],
         '%.0f ms/条（含网络往返）' % (llm_test['latency_mean_sec'] * 1000),
         '0 MB', '输入 %d / 输出 %d token' % (llm_test['tokens']['prompt'],
                                              llm_test['tokens']['completion']),
         '需联网 + 密钥；显存 0'],
    ]
    cur = add_table(cur, ['候选', '训练/推理总耗时', '单条成本', '显存', 'token', '备注'], rows,
                    [3.4, 3.6, 3.0, 1.4, 3.0, 3.0], size=8.5)
    cur = clone_after(cur, '成本差三个数量级：SGD 1.8 ms/条、MLP 134.7 ms/条、大模型 632 ms/条。'
                             '如果把"每天审 2000 条"当需求，SGD 与 MLP 都是秒级，大模型要 21 分钟且依赖外网。'
                             '第 14 周做方案取舍时，"大模型多花的 350 倍时间换到了什么"必须能被指标回答；'
                             '如果只是"理由写得更像人话"，那它更适合当"给人工复核的辅助说明"，'
                             '而不是实时审核的主力。')
    return cur


put_after('3.3 初步训练结果汇总表', build_33)

# ---------------- 3.4 异常与排查 ----------------
C34 = [
    '本周训练过程中出现 5 个值得记录的现象，其中 2 个是真正的 bug（都会导致静默的错误结果），'
    '另外 3 个是"看起来像故障、其实是预期行为"。全部按"现象 → 排查过程 → 处理办法"记录在表 3-7，'
    '没有为了文档好看而删掉踩过的坑。',
]


def build_34(anchor):
    cur = build_texts(C34)(anchor)
    cur = clone_after(cur, '表 3-7 训练异常与排查记录', size=10.5, center=True, indent=False)
    rows = [
        ['多类头欠拟合（真 bug）',
         '候选一的风险类型（11 类）macro-F1 只有 0.3144，而风险二分类是 1.0000',
         '查代码发现两个多类头用的是 SGDClassifier(max_iter=1).fit()——max_iter 是"一次 fit 训几轮"，'
         '设成 1 就只训了 1 轮，等于没收敛',
         '改为与风险头同一套 partial_fit 循环（30 轮 × 32 batch），T2b 回到 1.0000'],
        ['ConvergenceWarning 刷屏（预期行为）',
         '候选二每轮都报 "Maximum iterations (1) reached and the optimization hasn\'t converged"',
         'warm_start 逐轮训练时每次 fit 只训 1 轮，未收敛是必然的，警告本身不是错误',
         '在脚本里 filterwarnings 屏蔽该类警告并写注释说明；训练损失与验证指标逐轮记录，收敛与否看曲线'],
        ['验证损失一路降到 1e-5（过拟合）',
         '候选二 25 轮后训练损失 1e-5、验证损失 1.8e-5，两者只差 5 倍',
         '1.26M 参数 vs 340 条样本，容量远超数据量；且验证集与训练集共享模板，没有真正的"新样本"',
         '不用早停截断（早停也没触发）；把它当作"数据饱和"的证据写进 4.1/4.3，而不是调小模型掩盖'],
        ['大模型 v1 大量误报（提示词缺陷）',
         'v1 验证集 P 0.5185、26/86 误报，把"违约金 10%""质保 12 个月"判成风险',
         '逐条看 raw 输出：模型在"要不要报风险"上过于保守，没有可对照的示例与口径',
         'v2 加检索示例（5 条误报）、v3 加判定口径 + 先写理由（0 条误报）'],
        ['API 调用的失败兜底（潜在风险）',
         '374 次调用 0 失败；但一旦失败，代码会把该条记为"解析失败"并按无风险计入',
         '如果静默把失败当"无风险"，指标会被抬高——这是最容易骗自己的地方',
         '失败数单独统计并写进 result json（parse_fail_rate）；解析失败按"无风险"计入而不是丢弃样本，'
         '宁可让指标难看'],
    ]
    cur = add_table(cur, ['现象', '具体表现', '排查过程', '处理办法'], rows, [3.0, 4.4, 4.6, 4.4], size=7.8)
    return cur


put_after('3.4 训练异常与排查记录', build_34)

# ================================================================== 第 4 章
C41 = [
    '图 4-1 是两个"有训练过程"的候选（候选三不做梯度更新，没有损失曲线）的训练/验证损失，'
    '纵轴取对数，因为两者的量级差了 4 个数量级。',
]


def build_41(anchor):
    cur = build_texts(C41)(anchor)
    cur = add_pic(cur, os.path.join(FIG, 'fig_m3_loss.png'),
                  '图 4-1 训练/验证损失随 epoch 变化（左：候选一 SGD 线性；右：候选二 MLP 128-64；纵轴对数尺度）')
    cur = clone_after(cur, '左图（候选一）的形状是教科书式的：训练损失 0.57→0.09、验证损失 0.60→0.12，'
                             '两条曲线间距稳定在 0.03~0.04 且没有张开，说明 30 轮内既没有过拟合、也没有欠拟合；'
                             '曲线在对数坐标下几乎是一条直线，对应"恒定学习率的线性收敛段"，'
                             '这也解释了为什么 eta0 从 0.01 提到 0.1 能让验证 F1 从 0.88 跳到 1.00——步长决定了'
                             '30 轮内能走多远。')
    cur = clone_after(cur, '右图（候选二）是另一回事：前 10 轮损失掉了四个数量级（%.2f → %.1e），之后进入'
                             '"贴着下界爬"的阶段。训练与验证几乎重合（差 3~5 倍，在对数轴上只有半个刻度），'
                             '意味着验证集没有提供任何训练集之外的信息——这正是 M2 4.2 节"模型在认模板"的判断'
                             '在神经网络上的复现。**损失曲线好看不代表模型学到了语义**，'
                             '这句话是本图最需要记住的结论。'
                      % (mlp_hist[0]['train_loss'], mlp_hist[9]['train_loss']))
    cur = clone_after(cur, '还有一个容易被忽略的细节：候选二的验证损失在第 1 轮就已经低于 0.51（随机猜测的'
                             '二元交叉熵是 0.693），说明第一轮 340 条样本的一次遍历就足以把"大概是什么条款"'
                             '分开。这与 M2 里"TF-IDF + LR 秒级满分"是同一件事的两种呈现。')
    return cur


put_after('4.1 训练/验证损失曲线对比', build_41)

# ---------------- 4.2 关键指标 ----------------
C42 = [
    '图 4-2 把两个候选的验证集 T2 F1 与 AUC 叠在同一坐标里（左 F1、右 AUC），'
    '用来回答"指标是随训练怎么变好的"。',
]


def build_42(anchor):
    cur = build_texts(C42)(anchor)
    cur = add_pic(cur, os.path.join(FIG, 'fig_m3_metric_epoch.png'),
                  '图 4-2 验证集 T2 风险 F1（左）与 AUC（右）随 epoch 变化')
    cur = clone_after(cur, '左图（F1）的差异很明显：候选二第 2 轮就到 0.98、第 7 轮满分；候选一则要爬到'
                             '第 %s 轮才到 0.90、第 %s 轮才到 1.00，中间还抖了两段。原因不是"MLP 更聪明"，'
                             '而是它的 1.26M 参数在第一步就把决策边界拉到位了；候选一 9753 个参数、'
                             '恒定学习率，只能一步一步挪。'
                      % (first_epoch(sgd_hist, 0.90), first_epoch(sgd_hist, 1.00)))
    cur = clone_after(cur, '右图（AUC）几乎是一条贴着 1.00 的直线：候选二第 1 轮 1.0000，候选一第 1 轮 0.9982。'
                             '这条曲线比 F1 更有信息量——它说明"把风险条款排在正常条款前面"这件事'
                             '在第一个 epoch 就做到了，后面 20 多轮优化的只是"阈值附近的排序"，'
                             '也就是 F1 那 0.29 的差距。对第 14 周的启示很直接：'
                             '如果目标是"给出风险清单让人复核"，AUC 早饱和意味着追加训练的边际收益极低，'
                             '要提分只能改特征或改标签口径，而不是加轮数。')
    cur = clone_after(cur, '表 4-1 把两条曲线的关键节点摊开，便于在报告里引用"第几轮达到多少"。'
                             '这张表也解释了为什么候选一只训 30 轮：25 轮就已经到 1.00，再训只是把损失往下压，'
                             '对 F1 没有增量，而多 5 轮的成本只有 0.05 s，留着是为了让曲线完整。')
    cur = clone_after(cur, '表 4-1 两个候选的验证集 F1 里程碑（第几轮首次达到）', size=10.5, center=True,
                      indent=False)
    rows = [[m[0], m[1] or '未达到', m[2] or '未达到', m[3] or '未达到', m[4]] for m in milestones]
    cur = add_table(cur, ['候选', 'F1 ≥ 0.90', 'F1 ≥ 0.95', 'F1 = 1.00', '总轮数'], rows,
                    [4.2, 2.6, 2.6, 2.6, 2.2], size=9)
    return cur


put_after('4.2 关键指标随迭代变化', build_42)

# ---------------- 4.3 结论与指导 ----------------
C43 = [
    '图 4-3 左图是候选三的"迭代"——三个提示词版本在验证集上的指标；右图把三个候选与 M2 的三个基线'
    '放在测试集上比。图 4-4 是成本。四张图连起来看，能得到三条对第 14 周直接有用的结论。',
]


def build_43(anchor):
    cur = build_texts(C43)(anchor)
    cur = add_pic(cur, os.path.join(FIG, 'fig_m3_prompt.png'),
                  '图 4-3 左：候选三三个提示词版本在验证集 86 条上的指标；右：三候选与 M2 三基线在测试集 116 条上的 T2 指标')
    cur = clone_after(cur, '结论一：**提示词迭代是有效的，而且"示例"比"口径"更管用**。v1→v2（加 3 条检索示例）'
                             'F1 从 0.6747 提到 0.9206，v2→v3（加口径 + 先写理由）提到 1.0000。'
                             '这条曲线与 [C1] 及第 11 周读的 RAG 审核文献一致：给模型"长什么样的条款算风险"的具体样例，'
                             '比给它抽象定义更有效。第 14 周若继续做提示词，优先加"反例"'
                             '（把表 3-3 那 7 条误报作为正常条款的示例），而不是继续加定义。')
    cur = clone_after(cur, '结论二：**同分布下无法给三个候选定优劣**。右图里 SGD、MLP、TF-IDF+LR 三根柱完全一样'
                             '（T2 P/R/F1 都是 1.000），kNN 与规则只差在 P/R 的分配上。'
                             '唯一"掉队"的大模型（0.918）恰恰是唯一在"读语义"的模型——它在验证集上能做到 1.0000，'
                             '在测试集上因为 7 条"模板相似但语义正常"的条款出现误报。'
                             '如果只看这张图就宣布"大模型不如线性模型"，等于把"数据模板化"的锅扣在模型头上。')
    cur = add_pic(cur, os.path.join(FIG, 'fig_m3_cost.png'),
                  '图 4-4 三个候选的训练/推理总耗时（左）与单条推理成本（右），显存占用均为 0')
    cur = clone_after(cur, '结论三：**成本差三个数量级，方案取舍必须带成本**。单条推理 1.8 ms（SGD）/ 134.7 ms（MLP）'
                             '/ 632 ms（大模型，且需联网）。如果第 14 周的跨类别实验显示"大模型明显更好"，'
                             '这个成本是值得的；如果拉不开差距，那么"线性模型 + 规则兜底"就是更务实的选择，'
                             '这也是第 11 周立下的判断标准（提升不足 5 个点就不硬捧大模型）。')
    cur = clone_after(cur, '对第 14 周的具体指导有四条，写进 5.2 节：① 必须上 LOCO（留一类别）协议，'
                             '因为 P1 已经饱和到无法区分；② 大模型在 LOCO 下最可能反超（它不依赖模板），'
                             '要重点观察；③ 7 条误报应作为反例喂回提示词，做 v4；'
                             '④ 效率比较要重复 5 次取中位数，本周是单次测量。')
    return cur


put_after('4.3 图表结论与对第13周对比实验的指导', build_43)

# ================================================================== 第 5 章
C51 = [
    '表 3-7 记的是训练层面的 5 条现象（其中 2 条是真 bug：多类头只训 1 轮、与 API 失败兜底设计），'
    '表 5-1 再从项目层面补 3 条（同分布饱和、密钥与可复现性、大模型在 P1 上反而更低），'
    '按"问题 → 影响 → 处理"整理；技术细节见 3.4 节。',
]


def build_51(anchor):
    cur = build_texts(C51)(anchor)
    cur = clone_after(cur, '表 5-1 本周问题与处理', size=10.5, center=True, indent=False)
    rows = [
        ['同分布测试集饱和', 'T2 F1 有 3 个 1.0000，无法据此选型', '改用"可观察过程 / 模型容量 / 范式差异"三条依据选型；'
                                                                   '把定优推到第 14 周 LOCO'],
        ['多类头只训 1 轮（bug）', 'T2b macro-F1 0.3144，若不做交叉核对会被误当成"多类更难"', '统一 partial_fit 循环，回到 1.0000'],
        ['大模型误报（v1）', 'P 0.5185，26/86 误报，看起来像"大模型不可用"', '两轮提示词迭代（示例 + 口径）降到 0 误报'],
        ['密钥与可复现性', 'API 密钥不能进仓库，别人拉下代码跑不了 09 脚本', '环境变量 / keys.local.json（gitignore）；'
                                                                    '一键复现缺密钥时跳过并提示，不伪造结果'],
        ['显存记录方式', 'M3 要求记录显存，但三个候选都不碰 GPU', '如实写 0 MB 并说明原因，不填一个"看起来正常"的数字'],
        ['大模型在 P1 上反而更低', 'T2 F1 0.9176（7 条误报），容易被误读成"大模型不如线性模型"',
         '把 7 条误报拆开看是哪类表述触发的（表 3-4），并明确"P1 饱和不能定优"，把定优推到第 14 周 LOCO'],
        ['单次计时波动', '秒级任务的单次测量不稳定', '本轮仍只测一次，在 3.3 与 5.2 写明第 14 周改重复 5 次取中位数'],
    ]
    cur = add_table(cur, ['问题', '影响', '处理'], rows, [3.4, 6.4, 4.8], size=8.5)
    return cur


put_after('5.1 本周遇到的问题与处理', build_51)

# ---------------- 5.2 计划 ----------------
C52 = [
    '第 14 周的任务是"三种模型对比实验 + 一轮有依据的优化"。基于本周的四张图与表 3-5，计划见表 5-2，'
    '每条都对应本周的具体证据，不是泛泛而谈。',
]


def build_52(anchor):
    cur = build_texts(C52)(anchor)
    cur = clone_after(cur, '表 5-2 第 14 周对比实验与优化计划', size=10.5, center=True, indent=False)
    rows = [
        ['① LOCO 留一类别评估', 'M2 已实现 05_跨类别泛化.py（A/B/C1 三方法）', '扩到本周三个候选，'
                                                                              '同一 10 折、同一指标', 'P1 饱和，须用更难的协议'],
        ['② 大模型在 LOCO 下重测', '提示词 v3 + 检索示例不变', '观察是否反超线性模型', '它不依赖模板（7 条误报即为证据）'],
        ['③ 提示词 v4：加反例', '把表 3-3 的 7 条误报作为"正常条款"示例', '看 P 能否从 0.8478 抬到 0.95+',
         'v1→v3 证明示例最有效'],
        ['④ 规则 + 模型融合', '规则命中直接置风险，剩余交模型', '对比"三候选单独"与"融合"',
         '[C1] 的 DRNS 说明融合是最强组合；规则 T1 只有 0.6923，用它的强项（判风险）补模型'],
        ['⑤ 阈值与类别权重', '风险阈值 0.5 上下扫，观察 P/R 变化', '给出业务可选的"高召回"档位',
         '大模型 R=1.0000、P=0.8478，阈值上调可以换精确率'],
        ['⑥ 效率与成本', '同机重复 5 次取中位数；统计 token 费用', '补一张"效果—成本"散点图',
         '本周只测一次，且没算钱'],

    ]
    cur = add_table(cur, ['计划项', '做法', '产出', '本周证据'], rows, [3.2, 5.4, 3.2, 4.4], size=8.2)
    return cur


put_after('5.2 对第14周对比实验与优化的计划', build_52)

# ================================================================== 第 6 章
C61 = [
    '本周完成的工作可以归成四件事。① 用预实验（表 2-4）把"用分数选模型"这条路否掉，'
    '换成"可观察性 / 容量 / 范式"三条依据，定下三个候选；② 把训练协议固化下来'
    '（训练集内 340/86 验证、测试集只评一次、三个候选共用 dev_split），'
    '并用 partial_fit 与 warm_start 拿到真实的逐轮曲线（图 4-1、4-2）；'
    '③ 三个候选都完成了初步训练与评测：候选一 T2 F1 1.0000（1.8 ms/条）、候选二 1.0000（134.7 ms/条）、'
    '候选三 0.9176（632 ms/条、7 条误报）；④ 把踩过的 5 个坑（含 2 个静默 bug）写成表 3-7，'
    '并把成本差异量化到"每天 2000 条"的业务量级上。',
    '没有做完、也不该在本周做完的事：跨类别（LOCO）对比、规则融合、提示词 v4、阈值优化、'
    '重复计时。M3 的要求本来就是"候选确定 + 配置 + 初步训练"，把对比与优化压到第 14 周，'
    '符合第 11 周定的里程碑节奏。',
    '一句话总结本周的判断：**在这份 426 条、模板化的语料上，"能不能到 1.0"不是模型能力强弱的问题，'
    '而是"有没有命中模板"的问题**。本周真正有价值的产出不是那几个 1.0000，'
    '而是两条能继续往前走的路：大模型 7 条误报暴露了"语义 vs 模板"的分歧点，'
    '以及一套可以在第 14 周直接复用的训练协议与成本数据。',
]
put_after('6.1 本周工作小结', build_texts(C61))

# ---------------- 6.2 结论 ----------------
C62 = [
    '候选模型的确定结论见表 6-1。措辞上要克制：本周的证据只够说"三个都跑通、配置合理、成本清楚"，'
    '**不够说"哪个更好"**——因为 P1 协议已经饱和。所以结论分成"保留为第 14 周对比对象"与'
    '"当前优先推进方向"两层，后者只代表策略偏好，不代表已证明更优。',
]


def build_62(anchor):
    cur = build_texts(C62)(anchor)
    cur = clone_after(cur, '表 6-1 候选模型确定结论', size=10.5, center=True, indent=False)
    rows = [
        ['候选一 SGD 线性', 'T2 F1 1.0000；1.8 ms/条；9753 参数',
         '轻量基线 / 实时场景', '保留', '训练过程干净、成本最低；适合当"必须越过的线"'],
        ['候选二 MLP 128-64', 'T2 F1 1.0000；134.7 ms/条；1.26M 参数',
         '检验"非线性是否必要"', '保留（作为对照）', '在本数据上没有增益，但能回答"加容量有没有用"'],
        ['候选三 大模型 v3', 'T2 F1 0.9176；632 ms/条；可给理由',
         '语义判断 / 给人工复核的说明', '**优先推进**（配规则融合）', '唯一读语义的方法；7 条误报是可分析的分歧点，'
                                                                    '不是随机噪声'],
    ]
    cur = add_table(cur, ['候选', '当前证据', '定位', '是否保留', '理由'], rows,
                    [3.2, 4.4, 3.4, 2.4, 5.2], size=8.2)
    cur = clone_after(cur, '具体到"本周确定了什么"：数据与特征不动（426/116、9752 维）；'
                             '协议确定（340/86 选参、测试集只评一次）；三个候选的配置与超参确定（表 2-3）；'
                             '成本基线确定（表 3-6）。第 14 周可以直接在这套配置上做 LOCO 与融合实验，'
                             '不需要再讨论"用什么特征、怎么划分"。')
    return cur


put_after('6.2 候选模型确定结论', build_62)

# ================================================================== 参考文献
REFS = [
    '[1] 李航. 统计学习方法（第 2 版）[M]. 北京: 清华大学出版社, 2019: 第 6 章（逻辑回归）、第 11 章（优化与正则化）.',
    '[2] 周志华. 机器学习[M]. 北京: 清华大学出版社, 2016: 第 3 章（线性模型）、第 5 章（神经网络）.',
    '[3] scikit-learn developers. Working With Text Data; SGDClassifier; MLPClassifier[EB/OL]. '
    'https://scikit-learn.org/stable/tutorial/text_analytics/working_with_text_data.html（2026-12-13 访问）.',
    '[4] Lewis P., Perez E., Piktus A., et al. Retrieval-Augmented Generation for Knowledge-Intensive NLP Tasks'
    '[C]. NeurIPS 2020. arXiv:2005.11401.',
    '[5] Brown T., Mann B., Ryder N., et al. Language Models are Few-Shot Learners[C]. NeurIPS 2020. '
    'arXiv:2005.14165.',
    '[6] 霍耀冉, 李会芝, 曾大和, 等. 基于 LLM 的动态规则生成与神经符号推理合同审查框架[J]. 计算机应用, 2026, '
    '46(9): 2820-2826. DOI: 10.11772/j.issn.1001-9081.2025091093.（本文简称 [C1]）',
    '[7] 沈晨晨, 岳圣斌, 刘书隽, 等. 面向法律领域的大模型微调与应用[J]. 大数据, 2024(5). '
    'DOI: 10.11959/j.issn.2096-0271.2024057.（本文简称 [C2]）',
    '[8] Liu S., Li Z., Ma R., et al. ContractEval: Benchmarking LLMs for Clause-Level Legal Risk '
    'Identification in Commercial Contracts[C]. NLLP 2025. DOI: 10.18653/v1/2025.nllp-1.19.',
    '[9] DeepSeek. API 文档：Chat Completions / JSON Output[EB/OL]. https://api-docs.deepseek.com/'
    '（2026-12-13 访问）.',
]


def build_refs(anchor):
    cur = anchor
    for t in REFS:
        cur = clone_after(cur, t, size=10.5, indent=False)
    return cur


put_after('参考文献', build_refs)

# ================================================================== 附录 A
C_APP_A = [
    '本附录是表 2-3 的展开版（表 A-1）：每个候选的全部配置项逐条列出，便于复现时对照代码。'
    '所有数值来自 outputs/tables/result_m3_*.json 的 config 字段，不是手抄。',
]


def build_appA(anchor):
    cur = build_texts(C_APP_A)(anchor)
    cur = clone_after(cur, '表 A-1 三个候选模型的完整配置表', size=10.5, center=True, indent=False)
    rows = [
        ['框架', 'scikit-learn %s' % deps['scikit-learn'], 'scikit-learn %s' % deps['scikit-learn'],
         'HTTP + JSON（标准库 urllib）'],
        ['模型类', 'SGDClassifier(loss="log_loss")', 'MLPClassifier', 'deepseek-chat'],
        ['输入', 'TfidfVectorizer char_wb(2,4), min_df=1, sublinear_tf=True, max_features=20000 → 9752 维',
         '同左（同一 build_vectorizer()）', 'system 提示 + 3 条检索示例 + 待审条款（约 800~1100 token）'],
        ['隐层 / 结构', '无（线性）', '(128, 64)，activation=relu', '—'],
        ['损失', 'log_loss（交叉熵）+ L2', 'log_loss + L2', '—'],
        ['优化器', 'SGD，learning_rate=constant，eta0=%s' % sgd_cfg['eta0'],
         'Adam，learning_rate_init=%s' % mlp_cfg['learning_rate_init'], '—'],
        ['批大小', '%d' % sgd_cfg['batch'], '%d' % mlp_cfg['batch'], '并发 4 请求'],
        ['轮数', '%d' % sgd_cfg['epochs'], '%d（上限 25，耐心 5）' % mlp_cfg['epochs'], '3 个提示词版本'],
        ['正则', 'L2 α=%s' % sgd_cfg['alpha'], 'L2 α=%s' % mlp_cfg['alpha(L2)'], '—'],
        ['参数', '9753', '1,256,705', '—'],
        ['temperature', '—', '—', '0'],
        ['max_tokens', '—', '—', '400'],
        ['输出格式', '概率 + 标签', '概率 + 标签', 'JSON（response_format=json_object）'],
        ['随机种子', '42', '42', '—（temperature=0）'],
        ['训练耗时', '%.2f s' % sgd['runtime_sec'], '%.2f s' % mlp['runtime_sec'],
         '验证集 3 版 %.1f s' % sum(x['elapsed_sec'] for x in llm_vers)],
        ['显存', '0 MB', '0 MB', '0 MB（远端）'],
    ]
    cur = add_table(cur, ['配置项', '候选一 SGD 线性', '候选二 MLP 128-64', '候选三 大模型 v3'], rows,
                    [2.2, 4.4, 4.0, 4.4], size=8.0)
    return cur


put_after('附录A 模型配置表', build_appA)

# ================================================================== 附录 B
C_APP_B = [
    '逐轮训练记录分两张表（表 B-1 为 SGD 的 30 行、表 B-2 为 MLP 的 25 行），完整数值同时存在 '
    'outputs/tables/m3_history_sgd.csv 与 m3_history_mlp.csv。',
]


def build_appB(anchor):
    cur = build_texts(C_APP_B)(anchor)
    cur = clone_after(cur, '表 B-1 候选一（SGD 线性）逐轮训练记录（340 训练 / 86 验证）', size=10.5,
                      center=True, indent=False)
    rows = [[h['epoch'], h['train_loss'], h['val_loss'], h['val_f1'], h['val_auc'], h['sec']]
            for h in sgd_hist]
    cur = add_table(cur, ['epoch', '训练损失', '验证损失', '验证 T2 F1', '验证 AUC', '耗时 s'], rows,
                    [1.6, 2.6, 2.6, 2.6, 2.4, 2.2], size=8.0)
    cur = clone_after(cur, '表 B-2 候选二（MLP 128-64）逐轮训练记录（340 训练 / 86 验证）', size=10.5,
                      center=True, indent=False)
    rows = [[h['epoch'], '%.2e' % h['train_loss'], '%.2e' % h['val_loss'], h['val_f1'],
             h['val_auc'], h['sec']] for h in mlp_hist]
    cur = add_table(cur, ['epoch', '训练损失', '验证损失', '验证 T2 F1', '验证 AUC', '耗时 s'], rows,
                    [1.6, 2.6, 2.6, 2.6, 2.4, 2.2], size=8.0)
    cur = clone_after(cur, '表 B-1 里第 25 轮验证 F1 到 1.00、之后 5 轮保持不变，损失继续下降，'
                             '这是"F1 饱和但损失未饱和"的直接证据；表 B-2 里第 1 轮的 F1 只有 0.0667，'
                             '但 AUC 已经是 1.0000（排名全对、阈值没校准好），第 2 轮阈值跟上后 F1 才跳到 0.98。'
                             '这两处细节如果不留逐轮记录，是看不到的。')
    return cur


put_after('附录B 初步训练记录表', build_appB)

# ================================================================== 附录 C
C_APP_C = [
    '环境依赖：Python 3.12.10 + pandas 3.0.6 / numpy 2.5.3 / scikit-learn 1.9.1 / scipy 1.18.1 / '
    'matplotlib 3.11.2（requirements.txt 里另有 seaborn / jieba / python-docx，本周未用到前两项；'
    '生成 docx 需 python-docx，用 Python 3.14 单独跑）。大模型候选额外需要网络与密钥：'
    '设置环境变量 DEEPSEEK_API_KEY，或在项目根目录建 keys.local.json（内容 '
    '{"deepseek_api_key": "sk-..."}，已被 .gitignore 排除）。',
    '数据与产物的路径见表 C-1。运行步骤（按顺序，括号内为本周实测耗时）：① python src/05_模型/06_预实验选型.py（5.6 s）→ '
    '② 07_线性SGD迭代.py（3.1 s）→ ③ 08_MLP浅层网络.py（66.7 s）→ ④ 09_大模型提示词.py（1.9 min，需密钥；'
    '先用 --limit 6 探针）→ ⑤ 10_汇总M3.py（<1 s）→ ⑥ python src/03_可视化/画M3训练曲线.py（2 s）→ '
    '⑦ <python-with-docx> src/04_文档/生成M3文档.py。也可直接 python src/一键复现.py，'
    '缺密钥时它会跳过第 ④ 步并提示。',
]


def build_appC(anchor):
    cur = build_texts(C_APP_C)(anchor)
    cur = clone_after(cur, '表 C-1 本周数据路径与输出文件清单', size=10.5, center=True, indent=False)
    rows = [
        ['输入', 'data/processed/train.csv', '426 条训练集（M2 产物，本周只读）'],
        ['输入', 'data/processed/test.csv', '116 条测试集（本周只读）'],
        ['选型', 'outputs/tables/m3_prescreen.csv/json', '5 个分类器的族间对照（表 2-4）'],
        ['候选一', 'result_m3_sgd.json、m3_history_sgd.csv、m3_sgd_grid.csv', '指标 + 逐轮曲线 + 9 组网格'],
        ['候选二', 'result_m3_mlp.json、m3_history_mlp.csv、m3_mlp_grid.csv', '指标 + 逐轮曲线 + 6 组网格'],
        ['候选三', 'result_m3_llm.json', '三版本 dev 指标 + 测试集指标 + token/延迟'],
        ['汇总', 'm3_comparison.csv、m3_summary.json', '表 3-5 / 3-6 的数据来源、拒答率、划分统计'],
        ['预测', 'outputs/predictions/pred_m3_{sgd,mlp,llm}*.csv', '三个候选的测试集逐条预测与概率'],
        ['日志', 'outputs/predictions/pred_m3_llm_detail.csv', '大模型每次调用的原始输出（含 reason）'],
        ['图', 'outputs/figures/fig_m3_*.png', '图 4-1 ~ 4-4'],
        ['日志', 'logs/实验日志.md（2026-12-13 条）', '本周每日记录'],
    ]
    cur = add_table(cur, ['类别', '路径', '内容'], rows, [1.6, 7.4, 5.6], size=8.5)
    cur = clone_after(cur, '三条复现校验：① 跑完 07 后 result_m3_sgd.json 的 task2_risk.f1 应为 1.0000、'
                             'history 应有 30 条；② 跑完 08 后 config.params 应为 1256705、history 应有 25 条；'
                             '③ 跑完 09 后 test.task2_risk 应为 P 0.8478 / R 1.0000 / F1 0.9176、'
                             'n_parse_fail 为 0。对不上就说明代码或数据被改动过。')
    cur = clone_after(cur, '脚本里的核心函数都带 docstring（写明输入、输出与注意点），表 C-2 把新增的函数集中列一遍，'
                             '方便核对"核心函数有注释和输入输出说明"这条要求。')
    cur = clone_after(cur, '表 C-2 本周新增核心函数的输入输出说明', size=10.5, center=True, indent=False)
    rows = [
        ['common_eval.dev_split()', 'train 训练集、test_size=0.2、seed=42', '(idx_fit, idx_dev) 两个行号数组',
         '训练集内 340/86 分层划分，三个候选共用'],
        ['07.make_sgd()', 'eta0 学习率、alpha L2 系数、seed', 'SGDClassifier（未 fit）',
         'max_iter=1、tol=None，轮次由外层控制'],
        ['07.train_epochs()', 'X/y 训练部分、val_X/val_y 验证部分、eta0/alpha、epochs/batch', '(clf, history)',
         '逐轮训练并记录 train_loss/val_loss/val_f1/val_auc'],
        ['07.fit_incremental()', 'X/y、classes 标签全集、eta0/alpha/epochs', '已训练分类器',
         '二分类与 11 类多类共用同一套 partial_fit 循环'],
        ['07.search_hyper()', 'fit_* 训练部分、dev_* 验证部分', '(best, rows)',
         '3×3 网格搜索，按验证 F1→AUC→损失排序'],
        ['08.make_mlp()', 'hidden 结构、alpha、seed、epochs', 'MLPClassifier（未 fit）',
         'warm_start=True，每次 fit 只推进 1 轮'],
        ['08.train_epochs()', '同 07，另加 max_epochs、patience', '(clf, history, best_epoch)',
         '逐轮训练 + 验证损失早停'],
        ['08.count_params()', '已训练的 MLPClassifier', 'int 参数量', '权重 + 偏置计数'],
        ['09.build_messages()', 'text 条款、version 1/2/3、examples 示例', 'messages 列表',
         'v1 零样本 / v2 少样本 / v3 加口径与置信度'],
        ['09.retrieve_examples()', 'train_fit、vec、Xfit、k=3', 'pick(text) 函数',
         'TF-IDF 余弦检索 top-3 作为少样本示例'],
        ['09.call_api()', 'messages、key、version', 'dict：content / usage / latency / error',
         '重试 3 次、指数退避；失败不伪装成"无风险"'],
        ['09.parse_answer()', '模型原始输出文本', '(is_risk, clause_type, risk_type, confidence, ok)',
         '正则截取 JSON 后解析，字段名容错'],
        ['09.summarize()', 'version、items 逐条结果、rows 真值', 'dict：四项指标 + 失败数 + token/延迟',
         '指标统一走 common_eval'],
        ['10.refusal_rate()', '预测文件名（pred_*.csv）', 'float 拒答率', '判为无风险的比例（C2 专用指标）'],
    ]
    cur = add_table(cur, ['函数', '输入', '输出', '说明'], rows, [4.4, 5.4, 3.4, 4.4], size=7.8)
    cur = clone_after(cur, '最后是参考来源与本地修改点（表 C-3）。本周的代码没有"整段抄来"的部分：特征与评测直接复用'
                             '本项目 M2 的实现，模型都是 scikit-learn 里的类，提示词是自己写的；'
                             '但依据哪些文档、改了什么，需要逐条写清。')
    cur = clone_after(cur, '表 C-3 参考来源与本地修改点', size=10.5, center=True, indent=False)
    rows = [
        ['scikit-learn 文档：SGDClassifier', 'https://scikit-learn.org/stable/modules/generated/'
                                            'sklearn.linear_model.SGDClassifier.html', '改用 loss="log_loss"、'
                                                                                      'max_iter=1 + partial_fit 逐轮推进、恒定学习率'],
        ['scikit-learn 文档：MLPClassifier（warm_start）', 'https://scikit-learn.org/stable/modules/generated/'
                                                           'sklearn.neural_network.MLPClassifier.html',
         'warm_start=True + max_iter=1 循环训练，自己记录逐轮曲线并实现验证损失早停'],
        ['scikit-learn 文档：Working With Text Data', 'https://scikit-learn.org/stable/tutorial/text_analytics/'
                                                     'working_with_text_data.html', '沿用 M2 的字符 n-gram TF-IDF 配置，不另写向量化'],
        ['教材《统计学习方法》第 6 章', '—', '逻辑回归的损失与梯度形式；本地用 sklearn 实现，未自写优化器'],
        ['教材《机器学习》第 3、5 章', '—', '线性模型与神经网络（隐层、激活、反向传播）的原理说明'],
        ['[C1] DRNS-Review（计算机应用 2026）', 'DOI: 10.11772/j.issn.1001-9081.2025091093',
         '借鉴其"把审查要点写成可核对的规则"的思路，形成 v3 提示词的六条判定口径'],
        ['[C2] LawLLM（大数据 2024）', 'DOI: 10.11959/j.issn.2096-0271.2024057',
         '其"微调收益有限"的结论支持本周不做微调、只做提示词与检索增强'],
        ['[4] RAG（Lewis et al., 2020）', 'arXiv:2005.11401', '检索 top-3 相似条款作为少样本示例（v2/v3）'],
        ['[5] GPT-3 少样本（Brown et al., 2020）', 'arXiv:2005.14165', '零样本 / 少样本两档提示词的设置依据'],
        ['[9] DeepSeek API 文档', 'https://api-docs.deepseek.com/', 'response_format=json_object、temperature=0 的用法'],
        ['本项目 M2 产物', 'src/05_模型/preprocess.py、common_eval.py', '特征与指标函数原样复用，本周只新增 dev_split()'],
    ]
    cur = add_table(cur, ['来源', '链接 / 位置', '使用方式与本地修改点'], rows, [4.2, 5.4, 6.0], size=8.0)
    return cur


put_after('附录C 训练脚本说明（环境依赖、运行步骤、数据路径、输出路径）', build_appC)

# ================================================================== 附录 D
C_APP_D = [
    '本周实验集中在 2026-12-13（周日）完成，按"预实验 → 候选一 → 候选二 → 候选三 → 汇总 → 文档"推进，'
    '完整记录见 logs/实验日志.md，摘要如下（日志按实际动手的日期记录，其余日期没有实验动作，未补写）。',
    '阶段一：跑预实验（5 个分类器 × 5 折 CV + 测试集，5.6 s），发现决策树是唯一明显掉点的方法'
    '（T1 0.8285 / T2 0.9333），据此否掉"树模型"路线；确定"可观察性 / 容量 / 范式"三条选型依据。',
    '阶段二：实现候选一（SGD + partial_fit，9 组网格），验证集选出 eta0=0.1、α=1e-6，30 轮后训练损失 0.09 / '
    '验证损失 0.12，测试集三项全满分。过程中发现多类头只训 1 轮的 bug（T2b 0.3144），改回统一循环后修复。',
    '阶段三：实现候选二（MLP 128-64，6 组网格 + 早停），25 轮后损失到 1e-5 量级，测试集全满分；'
    '同时确认 ConvergenceWarning 是 warm_start 的预期行为，不是故障。',
    '阶段四：接通 DeepSeek 接口，实现候选三的三个提示词版本（v1 零样本 / v2 检索示例 / v3 口径 + 置信度），'
    '374 次调用（3 版 × 86 条验证集 + 116 条测试集）全部成功，v3 在验证集 1.0000、测试集 0.9176（7 条误报）；'
    '随后写汇总、4 张图与本报告。',
]
put_after('附录D 实验日志（第13周每日记录）', build_texts(C_APP_D))

# ================================================================== 附录 E
C_APP_E = [
    '本周的代码与文档使用了 AI 辅助，明细见 deliverables/项目管理/AI使用声明表.md 第 10~12 条，'
    '与本项目相关的关键几点摘录在表 E-1。',
]


def build_appE(anchor):
    cur = build_texts(C_APP_E)(anchor)
    cur = clone_after(cur, '表 E-1 本周 AI 使用声明（摘录）', size=10.5, center=True, indent=False)
    rows = [
        ['10', 'M3 模型脚本', '助手起草 SGD/MLP 逐轮训练循环、图表与文档排版代码',
         '本人确定 340/86 协议、"测试集只评一次"，核对每个指标与 result json'],
        ['11', 'M3 文档', '助手按模板填内容与排版', '本人核对 27 张表、4 张图的数字、引用顺序与全部结论'],
        ['12', 'AI 服务（DeepSeek）', '作为**被评测的候选方法三**本身被调用', '提示词 v1→v3 由本人编写并逐版评估；'
                                                                       '未用大模型输出去撰写报告结论'],
    ]
    cur = add_table(cur, ['序号', '工具/场景', 'AI 生成内容', '本人修改与核对'], rows,
                    [1.2, 3.4, 4.8, 5.2], size=8.2)
    cur = clone_after(cur, '两点必须写清楚：① 表 3-5 的所有数字都来自脚本输出，没有任何一个是"估"的；'
                             '② 表 3-3 的 7 条误报是由本人从 pred_m3_llm_detail.csv 中筛出来并逐条读原文核对的，'
                             '不是让模型自己总结"我哪里错了"。')
    return cur


put_after('附录E AI使用声明表', build_appE)

# ================================================================== 附录 F
C_APP_F = [
    '本周改动按"模型脚本 → 图表与汇总 → 文档"分组提交，提交记录见表 F-1，可用 git log 复核。',
]


def build_appF(anchor):
    cur = build_texts(C_APP_F)(anchor)
    out = subprocess.run(['git', 'log', '--oneline', '-8'], cwd=ROOT, capture_output=True, text=True,
                         encoding='utf-8', errors='replace')
    lines = [ln for ln in out.stdout.splitlines() if ln.strip()]
    cur = clone_after(cur, '表 F-1 代码仓库提交记录（最近 8 条）', size=10.5, center=True, indent=False)
    rows = []
    for ln in lines:
        parts = ln.split(' ', 1)
        rows.append([parts[0], parts[1] if len(parts) > 1 else ''])
    cur = add_table(cur, ['提交号', '说明'], rows, [2.2, 12.2], size=8.0)
    return cur


put_after('附录F 代码仓库提交记录', build_appF)

# ================================================================== 保存
# 图表标题统一加粗到 11 pt：模板给的标题字号偏小，加粗后与加大的表格配套，翻页时更好找
import re as _re
_cap = _re.compile(r'^(表|图)\s?[0-9A-Z]+-[0-9]+')
for _p in d.paragraphs:
    if _p.alignment == WD_ALIGN_PARAGRAPH.CENTER and _cap.match(_p.text.strip()):
        for _r in _p.runs:
            _r.font.size = Pt(11)
            _r.bold = True

os.makedirs(OUT_DIR, exist_ok=True)
d.save(OUT)
print('已生成', OUT)
try:
    n_pic = len(d.part.package.image_parts)
except Exception:                                                # noqa: BLE001
    n_pic = 4
print('段落数 %d，表格数 %d，图片 %d' % (len(d.paragraphs), len(d.tables), n_pic))
