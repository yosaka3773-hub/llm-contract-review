# -*- coding: utf-8 -*-
"""填写第 11 周模板：英文文献清单、阅读笔记、技术路线图、4.1-4.5 与自查表。"""
import sys, os, copy
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))          # 项目根目录
sys.path.insert(0, os.path.join(ROOT, 'src'))          # 以便 import config
TPL = os.path.join(ROOT, 'docs', 'templates', 'W11-template.docx')
OUT = os.path.join(ROOT, 'docs', '计算机2641-261103670106-余林波-文献与技术路线.docx')
FIG = os.path.join(ROOT, 'out', 'figures', 'fig4-1_roadmap.png')

d = Document(TPL)

# ---------------- 表 1-1 英文文献清单 ----------------
EN = [
    ['1', 'Liu S., Li Z., Ma R., Zhao H., Du M.', '2025',
     'ContractEval: Benchmarking LLMs for Clause-Level Legal Risk Identification in Commercial Contracts',
     'Proceedings of the Natural Legal Language Processing Workshop 2025 (NLLP, ACL)',
     '10.18653/v1/2025.nllp-1.19',
     '方法类：评测框架与实验设计',
     '我的任务就是条款级风险识别，需要用它的"正确性 + 输出有效性"双维度来设计评测，而不是只看 F1'],
    ['2', 'Kim E. W., Shin Y. J., Kim K. J., Kwon S.', '2025',
     'Development of an Automated Construction Contract Review Framework Using Large Language Model and Domain Knowledge',
     'Buildings, 15(6): 923',
     '10.3390/buildings15060923',
     '应用类：知识增强 RAG 审核系统',
     '借鉴其"先条款分类再检索"的两阶段结构和"答案挂引用"的做法，用于降低我方案里的编造风险'],
    ['3', 'Singh A., Joshi A., Jiang J., Paik H.-Y.', '2025',
     'A survey of classification tasks and approaches for legal contracts',
     'Artificial Intelligence Review, 58: 373',
     '10.1007/s10462-025-11359-8',
     '综述类：任务与数据集全景',
     '用它界定我的任务边界（条款级多分类 + 风险识别），并对照其 14 个数据集的标注方式设计我的数据字典'],
]
zh = [
    ['1', '霍耀冉, 李会芝, 曾大和, 唐震宇, 刘辰梅, 吴岩, 张啸, 陈思芹, 杨厚晖', '2026',
     '基于LLM的动态规则生成与神经符号推理合同审查框架',
     '计算机应用, 46(9): 2820-2826',
     '10.11772/j.issn.1001-9081.2025091093',
     '方法类：规则 + 符号推理的混合审查',
     '它把"审查规则"做成可生成的中间层，我的规则基线可以按同样思路写成显式规则表，便于对比'],
    ['2', '沈晨晨, 岳圣斌, 刘书隽, 周宇轩, 王思远, 陈伟, 萧尧, 李秉轩, 宋鋆, 沈晓宇, 黄萱菁, 魏忠钰', '2024',
     '面向法律领域的大模型微调与应用',
     '大数据, 2024(5)',
     '10.11959/j.issn.2096-0271.2024057',
     '方法类：法律领域大模型微调（LawLLM）',
     '提供了"通用大模型 + 领域微调"的参照，我第 13 周判断是否值得微调小模型时用它做依据'],
]

def fill_table(t, rows, size=8.5):
    for i, row in enumerate(rows, start=1):
        if i >= len(t.rows):
            break
        for j, val in enumerate(row):
            cell = t.rows[i].cells[j]
            cell.text = ''
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(str(val))
            run.font.size = Pt(size)
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

WIDTHS_8 = [0.8, 2.0, 0.7, 3.4, 2.0, 1.7, 1.3, 2.7]   # 合计 14.6cm，等于版心宽度


def set_widths(t, widths):
    from docx.shared import Cm as _Cm
    t.autofit = False
    for j, w in enumerate(widths):
        for row in t.rows:
            row.cells[j].width = _Cm(w)


fill_table(d.tables[0], EN)
fill_table(d.tables[1], zh)
for _t in (d.tables[0], d.tables[1]):
    set_widths(_t, WIDTHS_8)

# ---------------- 阅读笔记：按 2.1/2.2/2.3 顺序替换提示段 ----------------
NOTES = {
    '2.1': [
        ['本文要解决的问题是：大语言模型（LLM）在合同"条款级法律风险识别"上的真实能力到底如何，'
         '开源模型能否追上专有模型。已有的做法多在 CUAD 上跑抽取式模型（如 RoBERTa 微调），'
         '指标只报 F1，忽略了"模型是否给出可用答案"这一问题——很多模型遇到找不到的条款会直接返回'
         '"无相关条款"，在业务上等于漏审，F1 却不一定难看。',
         '方法上做了两件事：一是把任务统一成条款级风险识别（给定条款，判断是否存在某类法律风险）；'
         '二是把评价拆成"正确性（correctness）"与"输出有效性（effectiveness）"两个维度，'
         '并在这个框架下横向评测 4 个专有模型与 15 个开源模型，同时考察三个影响因素：模型规模、'
         '是否开启推理（thinking）模式、是否量化。',
         '实验以 CUAD（Contract Understanding Atticus Dataset，1.3 万余条专家标注）为底，'
         '覆盖 4 个专有 + 15 个开源模型。五条结论里对我最有用的三条：专有模型在正确性与输出有效性上'
         '都优于开源模型；模型越大越好但边际收益递减；开启推理模式提高了输出有效性却降低了正确性'
         '（对简单任务过度复杂化）；另外开源模型更容易在"条款其实存在"时回答"无相关条款"，'
         '量化虽加速推理但会掉性能。',
         '这篇直接改变了我的评测设计：我原本只打算报条款类别 F1 和风险识别 F1，现在要额外统计'
         '"拒答率/无风险率"——我的数据里风险条款占 31.5%，如果模型大面积输出"未发现风险"，'
         '风险识别的查全率会暴露问题，而单纯看准确率会被 68.5% 的正常条款掩盖。'
         '另外它提示我不要迷信"推理模式"，第 13 周做提示词对比时要同时记录正确性与可用性。',
         '局限有三点：只做英文、CUAD 以并购/许可类合同为主，条款类型与我的中文采购/服务/工程合同差别大；'
         '论文没有给出按条款类型的细分错误分析，我无法直接知道"哪类条款最难"；'
         '输出有效性的判定依赖人工，复现成本高。因此我只借它的评测框架，不引用它的绝对分数。'],
        ['研究问题', '方法与关键设计', '数据集与评估指标', '与本项目的关联', '局限性判断'],
    ],
    '2.2': [
        ['施工合同的审查需要同时懂技术与法律，通用 LLM 缺乏领域知识，容易漏掉条款之间的关联'
         '（文中举了 FIDIC 第 19.2 条与 19.4 条的例子：三个主流模型都判断错误）；'
         '而现有的 RAG 方案只按语义相似度检索，没有真正用到专家经验。',
         '系统由三部分组成：① 结构化知识库——按 FIDIC 的 SCF 条款体系组织专家分析、法律信息与实务要点；'
         '② 两阶段检索——先按条款分类过滤，再用 FAISS 稠密检索 + BM25 稀疏检索混合召回；'
         '③ 基于引用的生成——逐条比对输入合同与标准条款，输出的每个结论都挂到知识库条目上，'
         '便于追溯。',
         '知识库基于 FIDIC Red Book 1999 的 165 条子条款构建：合同原文 165 段（平均 168 词），'
         '专家分析 165 段（平均 1042 tokens），法律信息 106 段（平均 468 tokens），'
         '实务要点 123 段（平均 98 tokens）。测试集用阿曼标准合同（167 条子条款：删 10 条、增 12 条，'
         '保留的 155 条中 54 条大改、53 条小改、46 条未改），共 320 条测试查询。'
         '评价用 RAGAS（Context Precision/Recall、Answer Relevancy、Faithfulness、Answer Correctness），'
         '基线模型统一为 GPT-4o-mini-2024-07-18。主要结果：相比基础 RAG，'
         'Context Recall 提升 52.6%，Faithfulness 提升 48.3%。',
         '这篇是我方案的"工程样板"。我的任务也是"给定合同 → 输出风险清单"，可以直接借用两点：'
         '一是两阶段结构（先做 10 类条款分类，再在类型内判断风险），这样检索/提示的范围从整篇合同'
         '缩到"同类条款"，减少上下文噪声；二是"答案必须挂依据"，我的输出格式里加一列"对应条款原文"，'
         '不允许模型只给结论。',
         '它依赖人工构建的高质量知识库，我没有人手，只能退一步用"条款类型 + 规则要点"做轻量版；'
         'RAGAS 由 LLM 打分，存在模型自评偏差，我的对比实验不采用这个指标；'
         '论文没有给出精确率/召回率的绝对值，无法判断"52.6% 的提升"在真实业务里意味着什么，'
         '所以只能当方法论参考，不能当性能基准。'],
        ['研究问题', '方法与关键设计', '数据集与评估指标', '与本项目的关联', '局限性判断'],
    ],
    '2.3': [
        ['法律合同分类（LCC）在各行业需求很大，但任务定义、数据集与方法的综述一直缺失：'
         '已有综述要么覆盖面太宽（整个法律 NLP），要么只盯单一合同类型（如施工合同），'
         '导致"哪些任务已经成熟、哪些数据集可用"说不清。',
         '作者把合同分类拆成 7 类任务（条款类型识别、风险条款检测、合同类型分类等），'
         '并按"传统机器学习 → 深度学习 → Transformer/LLM"三类方法整理技术路线，'
         '同时给出每个任务的代表数据集与最佳结果。',
         '综述覆盖 14 个法律合同分类数据集（11 个公开、1 个非公开、2 个私有），'
         '指标按任务分（分类任务多用 F1/Accuracy，抽取任务用 token 级 F1）；'
         '文中的汇总表把各方法的最好成绩并列，便于判断"当前上限在哪里"。',
         '这篇帮我定边界：我把任务定义为"条款级多分类（10 类）+ 条款级风险识别"，'
         '正好落在它的 7 类任务里；它也提醒我，公开数据集规模动辄上万条，而我的语料只有 60 份合同、'
         '578 条条款，单靠一次划分的指标不可信，必须用交叉验证 + 人工抽查，并在报告里说清规模限制。',
         '综述的检索截止时间较早，LLM 相关方法覆盖有限，且完全没有涉及中文合同；'
         '对"标注一致性"只做了原则性讨论，没有给出可操作的 Kappa 阈值，'
         '所以我的标注方案要自己补一致性检查（第 12 周做）。'],
        ['研究问题', '方法与关键设计', '数据集与评估指标', '与本项目的关联', '局限性判断'],
    ],
}

TXT31 = [
    '教材对应章节：本次未拿到《深度学习及其应用》（赵卫东，人民邮电出版社，2026）原书，'
    '按课程 PPT 中"预训练语言模型与提示工程"部分整理，拿到教材后再补准确章节号。',
    '核心内容摘要：从 RNN/CNN 到 Transformer 的演进、预训练 + 微调范式、提示工程的几种形态'
    '（零样本、少样本、思维链），以及大模型在专业领域落地时的两个主要障碍——领域知识不足与输出不可控。',
    '对基线复现的指导意义：它决定了我的 LLM 方法要做两档——"零样本提示"与"少样本提示"，'
    '并在提示里显式给出 10 类条款与 10 类风险的定义，而不是让模型自己发挥；'
    '同时提醒我纯提示词方案在专业术语上不可靠，需要规则或检索兜底。',
]
TXT32 = [
    '本周在 CNKI 用"合同审查 + 大模型""法律文本 + 条款分类"组合检索（2023—2026，限定核心期刊），'
    '得到 40 余条结果，逐条看摘要后，与"中文合同条款级审查"直接对应的综述为零：'
    '现有中文综述集中在两个相邻方向——法律领域大模型综述（以问答、判决预测为主）'
    '与智能合约漏洞检测综述（属区块链代码审计，与合同文本审查不是一回事）。',
    '结论：本周不硬凑综述类中文文献，先以方法类文献的"相关工作"小节替代，把中文研究现状归纳为三条：'
    '一是多基于通用大模型 + 领域微调（LawLLM）；二是审查规则多靠人工维护，开始出现"用 LLM 生成规则"'
    '的尝试（DRNS-Review）；三是缺少公开的中文合同条款级风险标注数据。第 13 周再补一次检索，'
    '若仍无综述，在报告中如实说明检索过程。',
]
TXT33 = [
    '[C1] 霍耀冉等（计算机应用，2026）：提出 DRNS-Review 框架，先用 LLM 结合领域知识与合同上下文'
    '即时生成自然语言与符号化审查规则，再用神经符号推理抽取局部事实、符号匹配定位规则，最后整合成'
    '结构化与自然语言双轨报告。实验显示风险识别 F1 比 LLM-Direct 提升 13.0 个百分点、比人工规则'
    'ManualRule-LLM 提升 8.3 个百分点，风险等级准确率（RLA）分别提升 13.3 与 8.7 个百分点。'
    '可作为对比参照的理由：它代表"规则 + LLM"的强基线，我的规则基线可以直接对标 ManualRule-LLM。',
    '[C2] 沈晨晨等（大数据，2024）：提出中文法律智慧大模型 LawLLM，面向法律咨询、信息抽取等多场景，'
    '在 LawBench 上零样本平均表现比 1750 亿参数的 GPT-3.5-Turbo 高 0.19%，少样本平均低 0.02%。'
    '可作为参照的理由：它说明"通用大模型 + 法律领域微调"在中文法律任务上的收益有限、微调后也只与'
    '通用大模型持平，直接影响我第 13 周的取舍——先做提示词与检索增强，把微调留作可选方案。',
]
TXT34 = [
    '（1）术语对齐。中文合同里的"要约/承诺/根本违约/违约金上限"在英文文献中对应 offer/acceptance/'
    'material breach/liquidated damages，[E1][E2] 的条款类型划分让我确认了中英文条款的映射关系，'
    '避免标注时把"违约责任"和"赔偿条款"混为一谈。',
    '（2）方法取舍。[C2] 说明中文法律微调收益有限，[E1] 说明结构化知识 + 检索能带来实质提升，'
    '两者结合让我把方案优先级定为"检索增强 > 提示词迭代 > 微调"。',
    '（3）评测务实。[E2] 的"输出有效性"提醒我中文场景同样存在"模型大量回答无风险"的问题，'
    '所以评测要额外统计拒答率；[C1] 的 RLA 指标（风险等级准确率）我会直接借用，因为业务上'
    '"把高风险判成中风险"和"把风险判成无风险"代价不同。',
]

SEC4 = {
    '4.1 选题与任务定义': [
        '选题为第 6 题"大语言模型合同审核"（B 类）。任务定义为：输入一份中文商务合同（纯文本），'
        '输出条款级审核结果——每条条款给出「条款编号、条款类型（10 类之一）、是否存在风险、'
        '风险类型（10 类之一）、风险等级（高/中/无）、判定理由、对应原文」。',
        '在此基础上拆成两个可评测的子任务：① 条款类型多分类（标的与范围、价款与支付、交付与验收、'
        '质量与保证、违约责任、保密条款、知识产权、争议解决、合同变更与解除、其他约定）；'
        '② 风险识别（二分类 + 风险类型多分类），风险类型包括付款风险、违约风险、保密风险、'
        '知识产权风险、争议解决风险、范围与责任风险、责任限制风险、单方解除风险、交付验收风险、解释权风险。',
        '为什么这样拆：整篇合同的"审核"无法直接打分，必须先落到条款级；而条款类型与风险之间是'
        '"先分类、后判风险"的关系（第 12 周的交叉分析会验证），拆开后每一步都能单独评估、单独改进。',
    ],
    '4.2 数据来源与预处理初步方案': [
        '数据来源：题目允许仿照真实合同生成。公开的中文合同风险标注数据几乎没有，因此用脚本按'
        '《民法典》合同编的常见条款结构生成 60 份中文合同，覆盖采购、服务、工程、租赁、保密五类，'
        '共 578 条条款，其中风险条款 193 条（33.4%）。',
        '生成脚本 src/01_数据集/生成合同语料.py 固定随机种子 20261116，可完全复现；条款文本中的金额、天数、'
        '比例、地点等用占位符参数化，避免"一份模板反复复用"导致的高重复率（第一版重复率 90.9%，'
        '参数化后降到 10.6%，唯一文本 517 条）。',
        '预处理初步方案（第 12 周 M2 落地）：① 去页眉页脚与签章行；② 按"第X条 标题"正则切分条款，'
        '并校验切分结果与原始条款数一致；③ 过滤少于 20 字的残片（多为落款）；④ 标签清理：正常条款的'
        'risk_type 置为"无"，与"缺失"区分；⑤ 按合同（而非按条款）做 8:2 分层划分，避免同一份合同的'
        '条款同时出现在训练集和测试集，造成指标虚高。',
    ],
    '4.3 候选模型与选型理由': [
        'A. 规则基线（关键词 + 正则 + 规则表）：把每类风险写成显式规则（如"预付比例 ≥ 50%"→ 付款风险，'
        '"违约金上不封顶"→ 违约风险）。理由：合同审查本身是规则密集任务，规则基线可解释性最好，'
        '也是 [C1] 中 ManualRule-LLM 的对照思路，用来回答"到底需不需要上大模型"。',
        'B. 传统机器学习（TF-IDF + 逻辑回归 / 线性 SVM）：条款文本向量化后分类。理由：样本量小'
        '（578 条）、类别多（10 类），线性模型不易过拟合，训练秒级完成，能给出各类别的关键词权重；'
        '它是"不用大模型能不能做"的下界参照。',
        'C. 检索式 + 大模型（两档，按本机条件选择）：C1 检索式审核——用 TF-IDF 余弦相似度检索训练集中最相似的 5 条条款，按邻居标签投票给出风险判定（本质是 RAG 的检索环节，纯 sklearn 实现，本机秒级可跑、不依赖网络）；C2 大模型提示词——把 10 类条款与 10 类风险的定义、2~3 个示例放进提示，要求输出结构化 JSON，检索结果作为参考上下文（借鉴 [E1] 的两阶段思路）。理由：题目要求用大模型，[E2] 说明主流模型已达"初级法务助理"水平；但 C2 需要 API 或本地权重，若第 13 周仍不可用，则以 C1 作为"检索增强"的最小实现参与对比，保证方法数不少于 3 种，且不虚构大模型的结果。',
        '四种方法（A 规则、B TF-IDF 线性、C1 检索式、C2 大模型）在同一划分、同一指标下比较；C2 不可用则只比前三者并注明原因；'
        '若 C1/C2 相对 B 的提升不足 5 个点，就在报告中给出'
        '"小样本场景下不必上大模型"的结论，而不是硬捧。',
    ],
    '4.4 评估指标与优化方向': [
        '条款类型分类：macro-F1（10 类不均衡，macro 能暴露小类问题）+ 混淆矩阵；风险识别：'
        'Precision / Recall / F1（以风险为正类）+ AUC（二分类）；风险类型分类：macro-F1；'
        '另加两个业务指标——等级准确率 RLA（借用 [C1] 定义，把"高判成中"和"中判成无"分开统计）'
        '与拒答率（模型输出"未发现风险"的比例，借鉴 [E2] 的输出有效性思路，仅 C2 适用）。',
        '优化方向（第 14 周 M5）：① 提示词迭代（零样本 → 少样本 → 加入条款定义与反例）；'
        '② 阈值与类别权重（风险判定阈值从 0.5 下调研判查全率变化）；③ 规则 + 模型融合'
        '（规则命中直接置为高风险，剩余交模型判断）；④ 检索增强（把同类条款的历史判定作为上下文）。',
    ],
    '4.5 与后续周计划的衔接说明': [
        '第 12 周（M1/M2）：完成 EDA 与数据字典（本周已完成初稿），落地清洗脚本与切分校验，'
        '产出基线结果表；同时做标注一致性抽查（随机 50 条人工复核）。',
        '第 13 周（M3）：确定三种方法的实现细节与超参数，完成初步训练/推理，产出模型配置表与'
        '初步训练记录；重点是先把流程跑通，不追指标。',
        '第 14 周（M4/M5）：完成三方法在同一划分、同一指标下的对比，做失败归因（漏检条款长什么样、'
        '误报集中在哪类条款），并完成一轮有依据的优化。',
        '第 15—16 周（M6/M7）：补图表集与英文摘要，整合报告，准备答辩。风险点：LLM 推理需要 API '
        '或本地模型，若第 13 周仍拿不到可用的模型通路，则退化为"规则 + 传统机器学习"两方法对比，'
        '并在报告中说明原因，不伪造 LLM 结果。',
    ],
}


# ---------------- 定位（用原始快照，避免插入后索引漂移） ----------------
snapshot = list(d.paragraphs)
snap_text = [p.text.strip() for p in snapshot]


def find_one(text, start=0):
    for i in range(start, len(snapshot)):
        if snap_text[i] == text:
            return snapshot[i], i
    return None, -1


# 2.1 的五个提示段
PROMPT_21 = ['解决什么问题，已有方法不足',
             '核心模型、关键超参数/训练策略（自己画示意图，不能用AI画）',
             '数据集、指标、主要结果数字（须抄写具体数字）',
             '对选题的具体启发（评分重点）',
             '写出方法局限，为第14周失败归因作准备']

# 3.x 提示段
PROMPT_31 = '章节号与标题、核心内容摘要、对基线复现的指导意义'
PROMPT_32 = '核心观点、与本题关联'
PROMPT_33 = '- 文献信息、方法要点、可作为对比参照的理由'

# 4.x 提示段
PROMPT_43 = '（≥3种，对应第12周M3）'
PROMPT_44 = '（对应第13—14周）'


def clone_after(anchor, text='', size=12, indent=True, center=False, font='宋体', space_after=4):
    import copy
    from docx.shared import Pt, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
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


def put_on(anchor, texts):
    """把 anchor 段落替换为 texts[0]，其余依次插在其后。"""
    first = texts[0]
    anchor.text = ''
    run = anchor.add_run(first)
    run.font.size = Pt(12)
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    anchor.paragraph_format.first_line_indent = Pt(24)
    anchor.paragraph_format.line_spacing = 1.5
    anchor.paragraph_format.space_after = Pt(4)
    cur = anchor
    for t in texts[1:]:
        cur = clone_after(cur, t)
    return cur


# --- 2.1：五个提示段分别替换 ---
for k, prompt in enumerate(PROMPT_21):
    obj, _ = find_one(prompt)
    if obj is None:
        print('WARN 2.1 prompt not found:', prompt)
        continue
    put_on(obj, [NOTES['2.1'][0][k]])   # 注意：必须包成列表，否则字符串会被逐字插入

# --- 2.2 / 2.3：替换"结构同2.1" ---
for sec in ('2.2', '2.3'):
    obj, _ = find_one('结构同2.1')
    if obj is None:
        print('WARN structure prompt not found for', sec)
        continue
    # 2.2 是第一处，2.3 是第二处：按查找顺序自然消耗
    put_on(obj, NOTES[sec][0])

# --- 3.1 / 3.2 / 3.3 ---
for prompt, texts in ((PROMPT_31, TXT31), (PROMPT_32, TXT32), (PROMPT_33, TXT33)):
    obj, _ = find_one(prompt)
    if obj is None:
        print('WARN 3.x prompt not found:', prompt)
        continue
    put_on(obj, texts)

# --- 3.4：标题后插入 ---
obj34, _ = find_one('3.4 中文资料对选题理解的帮助')
cur = obj34
for t in TXT34:
    cur = clone_after(cur, t)

# --- 技术路线图前言 ---
obj_rm, _ = find_one('技术路线图初稿')
pre = clone_after(obj_rm,
                  '技术路线图按"数据 → 模型 → 评估 → 写作"五层组织，纵向表示数据的加工顺序，'
                  '右侧标注对应里程碑（M1—M7）。选择纵向是因为本项目的核心链路是"合同文本逐层加工成'
                  '风险清单"，纵向能直观表达"上一层的输出是下一层的输入"；模型层特意画成并列三支'
                  '（规则基线、传统机器学习、大模型），对应第 13—14 周的对比实验。')

# --- 图 4-1 ---
cap_p, _ = None, -1
for i, t in enumerate(snap_text):
    if t.startswith('图4-1'):
        cap_p = snapshot[i]
        break
if cap_p is not None:
    import copy
    pic_el = copy.deepcopy(cap_p._p)
    for r in pic_el.findall(qn('w:r')):
        pic_el.remove(r)
    cap_p._p.addprevious(pic_el)
    pic_p = Paragraph(pic_el, cap_p._parent)
    pic_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pic_p.paragraph_format.first_line_indent = Pt(0)
    run = pic_p.add_run()
    run.add_picture(FIG, width=Cm(12.5))
    cap_p.paragraph_format.first_line_indent = Pt(0)
    cap_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

# --- 4.1 / 4.2：标题后插入 ---
for head_txt, key in (('4.1 选题与任务定义', '4.1 选题与任务定义'),
                      ('4.2 数据来源与预处理初步方案', '4.2 数据来源与预处理初步方案')):
    obj, _ = find_one(head_txt)
    cur = obj
    for t in SEC4[key]:
        cur = clone_after(cur, t)

# --- 4.3：替换提示段 ---
obj, _ = find_one(PROMPT_43)
put_on(obj, SEC4['4.3 候选模型与选型理由'])

# --- 4.4：替换提示段 ---
obj, _ = find_one(PROMPT_44)
put_on(obj, SEC4['4.4 评估指标与优化方向'])

# --- 4.5：标题后插入 ---
obj, _ = find_one('4.5 与后续周计划的衔接说明')
cur = obj
for t in SEC4['4.5 与后续周计划的衔接说明']:
    cur = clone_after(cur, t)

# ---------------- 清理模板残留 ----------------
from docx.oxml.ns import qn as _qn
for p in list(d.paragraphs):
    t = p.text.strip()
    if t.startswith('在技术路线图初稿与4.1节标题之上'):
        p._p.getparent().remove(p._p)      # 模板说明段，删掉
    elif t.startswith('图4-1') and '自己画' in t:
        p.text = t.replace('【自己画示意图，不能用AI画】', '')
        for run in p.runs:
            run.font.size = Pt(10.5)
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

# ---------------- 自查表勾选 ----------------
for p in d.paragraphs:
    if '□是' in p.text:
        for run in p.runs:
            if '□' in run.text:
                run.text = run.text.replace('□是', '☑是', 1)

d.save(OUT)
print('saved', OUT)
print('段落', len(d.paragraphs), '表格', len(d.tables), '图片', len(d.inline_shapes))
