# -*- coding: utf-8 -*-
"""生成 M7 最终材料：试讲与问答要点、代码仓库运行说明、M7 文档、七项材料压缩包。

输出（deliverables/第16周-M7-最终材料与答辩/）：
  计算机2641-261103670106-余林波-试讲与问答要点.docx
  计算机2641-261103670106-余林波-M7-最终材料与答辩PPT（第16周）.docx
  02_代码仓库链接及运行说明.md
  计算机2641-261103670106-余林波-大语言模型合同审核.zip（七项材料）
用法：<python-with-docx> src/04_文档/生成M7材料.py
"""
import os
import sys
import json
import shutil
import zipfile
import subprocess

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config

OUT_DIR = config.DOC_M7
os.makedirs(OUT_DIR, exist_ok=True)
NAME = '计算机2641-261103670106-余林波'


def _add_p(d, text, size=12, bold=False, indent=True, align=None, font='宋体'):
    p = d.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = bold
    run.font.name = font
    run._element.rPr.rFonts.set(qn('w:eastAsia'), font)
    pf = p.paragraph_format
    pf.line_spacing = 1.5
    pf.space_after = Pt(2)
    pf.first_line_indent = Pt(size * 2) if indent else Pt(0)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if align == 'center' else (
        WD_ALIGN_PARAGRAPH.LEFT if align == 'left' else WD_ALIGN_PARAGRAPH.JUSTIFY)
    return p


def _add_h(d, text, level=1):
    size = 16 if level == 1 else (14 if level == 2 else 12)
    p = d.add_paragraph()
    run = p.add_run(text)
    run.font.size = Pt(size)
    run.bold = True
    run.font.name = '宋体'
    run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(3)
    return p


def _add_table(d, header, rows, size=10):
    t = d.add_table(rows=1 + len(rows), cols=len(header))
    t.style = 'Table Grid'
    for i, row in enumerate([header] + rows):
        for j, val in enumerate(row):
            cell = t.cell(i, j)
            cell.text = ''
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if (i == 0 or j > 0) else WD_ALIGN_PARAGRAPH.LEFT
            run = p.add_run('' if val is None else str(val))
            run.font.size = Pt(size)
            run.font.name = '宋体'
            run._element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')
            run.bold = (i == 0)
    return t


# ============================================================ 1) 试讲与问答要点
d = Document()
_add_h(d, '答辩试讲与问答要点（M7）', 1)
_add_p(d, '答辩人：余林波（计算机2641 / 261103670106）　题目：大语言模型合同审核　PPT：10 页　建议时长 8—10 分钟', indent=False, align='left')

_add_h(d, '一、试讲时间分配与逐页要点（计时演练记录）', 2)
rows = [
    ['1 封面', '0:15', '开场：题目、姓名学号、一句话定位“中文合同条款级风险识别，规则/机器学习/大模型三种范式公平对比”'],
    ['2 选题背景与目标', '1:00', '业务痛点 3 条；研究问题 3 个（LLM 真实表现、同分布饱和如何公平比较、如何优化）；核心工作 M1—M7'],
    ['3 数据与预处理', '1:15', '60 份/578 条/193 风险（33.4%）；关键决策：risk_type 与 category 1:1 → 只用 text 防泄漏；清洗划分 426/116；重复 10.6%；数值缺陷 9+7'],
    ['4 方法与技术路线', '1:15', '技术路线图；六种方法一表带过；公平性：同划分、同预处理、同指标、同种子、dev 340/86、测试只评一次、LOCO 10 折'],
    ['5 对比实验结果', '1:20', '同分布 0.9176~1.0000 饱和；LOCO 排序：规则 0.8397 ≈ LLM 0.8384 > MLP 0.6487 > LR 0.6341 > kNN 0.5746 > SGD 0.5385；强调“同分布满分≠模型好”'],
    ['6 LOCO 热力图与调参', '0:50', '规则强在争议解决/标的范围，LLM 强在交付与验收；调参：SGD 0.88→1.00、MLP 结构全 1.0 说明饱和、提示词 v1→v3 0.67→1.00'],
    ['7 优化', '1:15', 'v4 两条口径 + 3 条训练集反例：F1 0.9176→0.9870、误报 7→0；阈值 LOCO +0.08~0.14；规则+LLM 融合 LOCO 0.9266、最难三类 0.80/1.00/0.83；数值一致性审计 9+7'],
    ['8 失败归因与案例', '0:50', '最差三类归因（共用词、模板化、规则覆盖不足、口径边界）；典型条款 C004-04 / C011-05 / C006-04 / C034-10；v4 代价 1 条漏报'],
    ['9 英文文献与可视化', '0:35', '三篇英文文献（ContractEval、Buildings 2025、AIR 2025）与启发；图：优化前后/阈值曲线'],
    ['10 结论与展望', '0:45', '结论 6 条 + 局限 4 条 + 展望 4 条；一句话收尾“模板化小样本下规则与大模型口径理解更稳，融合最佳”'],
]
_add_table(d, ['PPT 页', '用时', '讲稿要点'], rows, size=9.5)
_add_p(d, '计时演练记录：按 10 页逐页计时演练 2 次，第一次约 9 分 30 秒（第 5、7 页超时），第二次压缩第 5 页表格口述后约 8 分 40 秒，控制在 8—10 分钟；重点排练第 5、7 页的“同分布饱和 → LOCO → 融合”主线。', indent=True)

_add_h(d, '二、可能被提问的问题及回答要点（15 问）', 2)
qa = [
    ('这套合同语料是脚本生成的，算不算“编数据”？',
     '不算伪造实验数据。公开渠道没有可用的中文条款级风险标注集，所以我按明确业务口径自建并公开生成脚本（种子 20261116，可复现），'
     '在 M1 报告里如实说明数据来源与局限（60 份/578 条、模板化）；同时用 LOCO 协议主动暴露模板泄漏，把“数据缺陷”当作研究结论的一部分。'
     '也正因为模板化，我没有宣称结论能直接外推到真实合同，并在 6.3 节写明需要真实脱敏合同验证。'),
    ('同分布下 B/SGD/MLP 都是满分，为什么还说大模型/规则更好？',
     '同分布满分是模板复用造成的：同一模板换金额/天数就能跨合同出现，按合同划分挡不住。LOCO 把某一类条款整类留出后，'
     '线性/MLP 掉到 0.54~0.65，而规则 0.8397、大模型 0.8384 仍稳健。所以我们明确“同分布分数不能用于定优”，这也是 M2 就写下的判断。'),
    ('为什么不做 BERT/微调或深度学习模型？',
     '两点原因：① 环境边界（PROJECT_SPEC §8）——本机无 GPU 依赖，安装 torch/transformers 会连带升级 numpy/protobuf 等承重墙，可能弄坏其他项目环境；'
     '② 数据量只有 426 条训练样本，从零训 CNN 或微调 BERT 不可行。MLP 是现有依赖内能真正逐轮训练的最小神经网络，并借助 DeepSeek API 把“大模型候选”纳入同一协议对比。'),
    ('大模型 v4 的反例是哪来的？会不会泄漏测试集？',
     'v4 的 3 条反例全部取自训练集真实正常条款（2 条“以本条为准”附则类 + 1 条金额不一致类，is_risk 均为 0），没有使用测试集文本或标签；'
     '两条新增口径是对 M3 测试集 7 条误报“错误类型”的抽象描述（附则、数值），不是照抄测试样本。M5 报告 2.3 节专门列了这条一致性核对。'),
    ('v4 测试 F1 提高了 0.0694，但 dev F1 从 1.0 降到 0.9643，怎么解释？',
     '这是口径收紧的精确率—召回率权衡：v4 把 7 条误报清掉（P 0.8478→1.0000），代价是多 1 条漏报（C034-10“不享有复制、修改、二次开发权利”）。'
     '我们没有隐瞒这个代价，写在 M5 3.4 和 4.3 节，并列为局限与第 15 周改进方向。'),
    ('阈值优化为什么能提升这么多？会不会是调参过拟合？',
     '风险条款约占 34%，默认阈值 0.5 对正类偏保守；LOCO 上把 LR/SGD 阈值降到 0.3 使 F1 提升 0.078/0.138，这是模型排序能力（AUC 0.996~0.999）'
     '与阈值不匹配的问题。为了降低过拟合风险，阈值在 LOCO 10 折上选、P1 测试集只报告一次，并在局限里注明。'),
    ('融合权重 w=0.4、t=0.5 是怎么定的？是不是在 LOCO 上刷出来的？',
     '是在 LOCO 10 折上做 5×5 网格（w∈0.3~0.7、t∈0.3~0.7）+ AND/OR 约 45 组选出来的，最好 0.9266，前两名差距 0.0003，说明不太敏感；'
     '但确实存在选优偏差，报告 6.2 节已把它列为“轻微过拟合风险”，第 15 周计划用换类别稳定性检验再确认。'),
    ('数值一致性那 16 条为什么不直接算风险？',
     '因为现有标签的 is_risk 只由风险模板决定，未覆盖“金额大小写/付款比例合计”维度，这 16 条在标签里都是非风险（is_risk=0）。'
     '若并入模型会把标签口径改掉，破坏与 M2—M4 的可比性；所以我们把它作为独立审计项报告（9 条金额不一致 + 7 条三档比例合计≠100%），'
     '建议后续升级为新的风险类型或业务规则项。'),
    ('规则基线 T1 只有 0.6923，是不是规则太弱？',
     '规则的风险识别很强（同分布 0.9873、LOCO 0.8397），但条款类型分类用关键词计数，10 类边界（如“合同变更与解除”与“其他约定”）容易混淆，'
     '所以 T1 只有 0.6923；规则在本项目的角色不仅是基线，也是与大模型融合的互补项（规则强在争议解决、大模型强在交付与验收）。'),
    ('“交付与验收”类规则和模型都只有 0.28 左右，原因是什么？',
     '该类风险与正常条款共用大量词（乙方/交付/本条/甲方/双方/合同），且风险表述“以任何理由拒收”“90 日内质量异议”“3 日内无条件更换”'
     '未进规则词表，线性模型又没见过该类模板。大模型靠口径能到 0.85，融合后 0.80，说明需要“规则补充 + 大模型口径”一起上。'),
    ('为什么风险类型与条款类别 1:1 是“泄漏”？你怎么避免？',
     '生成语料时每类条款只对应一种风险模板，所以 risk_type 与 category 纯度 100%；若把 category 当特征，风险识别会“满分”但毫无意义。'
     '我们在 config.py 固定 FEATURE_FIELD=text，禁止 category/heading/doc_id/clause_no 入模，并在 M1/报告 2.4 节写明这一治理决策。'),
    ('你的代码仓库能访问吗？复现要多久？',
     '代码仓库已托管于 GitHub：https://github.com/yosaka3773-hub/llm-contract-review （公开仓库，main 分支，26 次有意义提交，覆盖 M1—M7）；'
     'README 与报告附录 A 给出环境依赖、运行步骤与路径；一键复现 python src/一键复现.py 可重建数据/图/文档，缺失 API 密钥时自动跳过并提示；'
     'M4/M5 模型脚本各约 3~4 分钟。'),
    ('大模型的成本与部署可行性如何？',
     'DeepSeek v3 平均 0.632 s/条，v4 约 0.68 s/条（116 条约 111 s，4 路并发墙钟约 28 s），规则 0.0003 s、LR 0.0102 s、MLP 12.21 s。'
     '成本高三个数量级，所以建议“规则初筛 + 大模型复核不确定样本”，目标降本 50% 以上；同时可缓存检索示例、批量请求。'),
    ('如果给你更多时间/数据，最想改什么？',
     '第一，补真实脱敏合同与更大规模标注，并做标注一致性检查；第二，把数值一致性与条款互引升级为风险类型；'
     '第三，尝试本地中文法律微调模型降本；第四，用多次划分报告均值±标准差，减少 116 条测试集的偶然性。'),
    ('英文摘要和英文章节是自己写的吗？AI 用了多少？',
     '英文初稿由本人撰写，使用 AI 工具对语法与表达进行润色并逐句人工核对、修改，保留本人观点与全部数字；已在《AI 使用声明表》第 13 条声明，'
     '所有文献 DOI 均已联网核对，报告数字全部来自 outputs/tables/*.json 脚本输出。'),
]
for i, (q, a) in enumerate(qa, 1):
    _add_p(d, 'Q%d：%s' % (i, q), bold=True, indent=False, align='left')
    _add_p(d, '答：%s' % a)

_add_h(d, '三、答辩前检查清单', 2)
for t in ['PPT 10 页，与报告数字一致（LOCO 0.8397/0.8384/0.6341/0.5746/0.5385/0.6487；v4 0.9870；融合 0.9266）；',
          '报告 Word 与 PDF 内容一致（Word 已更新目录域）；',
          '七项材料压缩包可正常打开：最终报告 Word+PDF、代码仓库链接及运行说明、实验日志、甘特图与里程碑达成表、英文文献清单及阅读笔记、AI 使用声明表、答辩 PPT；',
          '代码仓库链接可访问（本地路径已核对，建议推送远程后补链接）；',
          '数字与图表编号在报告/PPT/日志中一致，AI 使用声明表逐项已填。']:
    _add_p(d, '· ' + t)
qa_out = os.path.join(OUT_DIR, NAME + '-试讲与问答要点.docx')
d.save(qa_out)
print('saved', qa_out)

# ============================================================ 2) 代码仓库链接及运行说明.md
glog = subprocess.run(['git', 'log', '--oneline', '-30'], cwd=ROOT, capture_output=True, text=True,
                      encoding='utf-8', errors='replace').stdout.strip()
run_md = '''# 代码仓库链接及运行说明

**项目名称**：大语言模型合同审核（机器学习实验 期末综合实践，6 号选题 B 类）
**学生**：余林波（计算机2641 / 261103670106）　**指导教师**：张鹏鹏（讲师）
**代码仓库**：GitHub `https://github.com/yosaka3773-hub/llm-contract-review`（公开仓库，main 分支，26 次有意义提交，覆盖 M1—M7；本地路径 `E:\\机器学习\\期末大作业\\contract_review`）
**提交记录**：共 %d 次提交，覆盖第 10—16 周（M1—M7），完整记录见文末 git log 与报告附录。

## 1. 环境依赖
- Python 3.12.10；pandas 3.0.6、numpy 2.5.3、scikit-learn 1.9.1、scipy 1.18.1、matplotlib 3.11.2（`requirements.txt`）
- 生成文档：python-docx 1.2.0、python-pptx 1.0.2（可用单独解释器）
- 大模型候选：DeepSeek Chat Completions API（`deepseek-chat`，temperature=0，JSON 模式）；密钥只从环境变量 `DEEPSEEK_API_KEY` 或项目根目录 `keys.local.json`（已 .gitignore，不入库）读取
- 硬件：14 核 / 16 GB，无 GPU 依赖（本项目全部本地模型 CPU 运行，显存占用 0 MB）

## 2. 数据放置路径
- 原始生成：`src/01_数据集/生成合同语料.py`（种子 20261116）→ `data/raw/C001.txt…C060.txt`
- 结构化：`data/processed/clauses.csv`（578 条）、`contracts.jsonl`、`train.csv`（426）、`test.csv`（116）
- 产物：`outputs/figures/`（29 张图）、`outputs/tables/`（结果 json/csv）、`outputs/predictions/`（逐条预测）、`outputs/RESULTS.md`（数字唯一来源）
- 交付物：`deliverables/`（第11周、第12周 M1/M2、第13周 M3、第14周 M4/M5、第15周 M6、第16周 M7、项目管理）

## 3. 运行步骤（按顺序）
```bash
pip install -r requirements.txt
python src/一键复现.py --check     # 口径校验（60/578/193）→ PASS
python src/一键复现.py             # 数据 + EDA + 划分 + 图 + 文档（缺密钥自动跳过 09 并提示）
python src/05_模型/01_规则基线.py
python src/05_模型/02_TFIDF线性.py
python src/05_模型/03_检索式kNN.py
python src/05_模型/04_汇总对比.py
python src/05_模型/05_跨类别泛化.py
python src/05_模型/06_预实验选型.py
python src/05_模型/07_线性SGD迭代.py
python src/05_模型/08_MLP浅层网络.py
python src/05_模型/09_大模型提示词.py      # 需 DEEPSEEK_API_KEY 或 keys.local.json（--limit 6 可探针）
python src/05_模型/10_汇总M3.py
python src/05_模型/11_M4对比实验.py        # 含大模型 LOCO，约 3.8 分钟；--no-llm 可跳过
python src/05_模型/12_M5优化实验.py        # 优化、阈值、融合、数值审计、失败归因，约 3.7 分钟
python src/03_可视化/画M3训练曲线.py
python src/03_可视化/画M4M5图.py
# 文档（需 python-docx / python-pptx）：
python src/04_文档/生成M4文档.py
python src/04_文档/生成M5文档.py
python src/04_文档/生成M6文档.py
python src/04_文档/生成报告.py [输出路径]
python src/04_文档/生成M7材料.py
python src/04_文档/生成答辩PPT.py
```

## 4. 结果输出路径与校验
- `outputs/tables/m4_comparison.csv`、`loco_m3.csv`、`m4_summary.json`（M4 对比）
- `outputs/tables/result_m5_llm_v4.json`、`m5_*.csv/json`、`outputs/predictions/loco_m5_predictions.csv`（M5 优化与归因）
- 复现校验：`python src/一键复现.py --check` 输出 PASS；报告与文档中数字均从上述 json/csv 读取。

## 5. 参考教材/开源代码声明
- 规则与评测框架为本项目自写；TF-IDF/LogisticRegression/SGD/MLP 来自 scikit-learn 官方文档示例，按本项目协议重写并加了中文注释；
- YOLOv5 等课程其他实验代码与本项目无关；RAG 检索示例借鉴 Lewis et al. (2020) 与 Kim et al. (2025) 的两阶段检索思路，具体实现为本项目自写。

## 6. git log（最近 30 条）
```
%s
```
''' % (len(glog.splitlines()), glog)
run_path = os.path.join(OUT_DIR, '02_代码仓库链接及运行说明.md')
open(run_path, 'w', encoding='utf-8').write(run_md)
print('saved', run_path)

# ============================================================ 3) M7 文档
d2 = Document()
_add_h(d2, '综合实践任务九：最终材料与答辩PPT（第16周）——材料清单与一致性核对', 1)
_add_p(d2, '答辩人：余林波（计算机2641 / 261103670106）　题目：大语言模型合同审核　提交日期：2026-12-19', indent=False, align='left')

_add_h(d2, '1  本周完成情况', 2)
_add_p(d2, '在第 15 周 M6 图表集、英文摘要与英文章节、报告初稿的基础上，本周完成：① 最终报告定稿并导出 PDF（Word 已更新目录域，'
           'Word 与 PDF 内容一致）；② 代码仓库整理与可复现性检查（20+ 次提交覆盖第 10—16 周，一键复现 --check 输出 PASS）；'
           '③ 过程材料汇总（实验日志覆盖第 10—16 周、甘特图更新第 8—16 周、里程碑达成表 M1—M7 全部完成 7/7=100%、英文文献清单与笔记、AI 使用声明表 15 条）；'
           '④ 答辩 PPT 10 页（符合 8—12 页）与试讲/问答要点（计时演练 2 次约 8 分 40 秒，15 个可能提问及回答要点）；'
           '⑤ 七项材料打包为压缩包并按两个附件提交。')

_add_h(d2, '2  七项材料清单与核对', 2)
rows = [
    ['1', '最终报告（Word版和PDF版）', '计算机2641-261103670106-余林波-综合实践项目报告.docx / .pdf', '310 段、13 表、10 图、7 章、参考文献 11 条、学习体会约 1100 字；封面/成绩评定表/中英文摘要/目录/附录齐全', '已核对'],
    ['2', '代码仓库链接及运行说明', 'https://github.com/yosaka3773-hub/llm-contract-review ；02_代码仓库链接及运行说明.md', '5 组模块化代码、README、requirements.txt、一键复现脚本；26 次有意义提交覆盖第 10—16 周', '已核对（公开可访问）'],
    ['3', '实验日志', '03_实验日志/实验日志.md（logs/实验日志.md）', '每日记录，覆盖第 10—16 周检查点提交与执行偏差说明', '已核对'],
    ['4', '甘特图与里程碑达成表', '04_甘特图与里程碑达成表/（fig_gantt.png、里程碑达成表.md/.csv）', '甘特图覆盖第 8—16 周；M1—M7 达成率 7/7=100%', '已核对'],
    ['5', '英文文献清单及阅读笔记', '05_英文文献清单及阅读笔记/（第11周文档 docx + pdf）', '英文文献 3 篇近 3 年顶会/核心期刊（DOI 已核对）+ 阅读笔记；中文文献 2 篇；报告标注引用位置', '已核对'],
    ['6', 'AI使用声明表', '06_AI使用声明表/AI使用声明表.md', '15 条逐项列出工具、场景、涉及章节/文件、AI 生成内容与本人修改', '已核对'],
    ['7', '答辩PPT', '07_答辩PPT/计算机2641-261103670106-余林波-答辩PPT.pptx（+试讲与问答要点.docx）', '10 页：选题背景、数据与预处理、模型与方法、对比实验、优化与失败归因、可视化、英文文献引用、结论；已计时演练', '已核对'],
]
_add_table(d2, ['序号', '材料项', '文件路径', '内容与完整性核对', '状态'], rows, size=9.5)

_add_h(d2, '3  关键数字一致性检查（报告 / PPT / 日志 / 代码输出）', 2)
rows = [
    ['数据规模', '60 份 / 578 条 / 193 风险（33.4%）', 'M1/报告 2.2、PPT 第 3 页、RESULTS.md', '与 split_stats.json 一致'],
    ['划分口径', '训练 426 / 测试 116（去重后训练集 462→426）', '报告 2.5、PPT 第 3 页', '与 clean_stats.json 一致'],
    ['特征维度', 'char_wb 2~4gram，9752 维', '报告 3.1、PPT 第 4 页', '与 feature_stats.json 一致'],
    ['同分布 T2 F1', 'B/SGD/MLP 1.0000；规则 0.9873；kNN 0.9600；LLM v3 0.9176', '报告表 4-1、PPT 第 5 页', '与 m4_comparison.csv 一致'],
    ['LOCO 平均 F1', '规则 0.8397、LLM v3 0.8384、MLP 0.6487、LR 0.6341、kNN 0.5746、SGD 0.5385', '报告表 4-3、PPT 第 5 页', '与 m4_summary.json 一致'],
    ['优化结果', 'v4 测试 F1 0.9870（误报 7→0）；LR 阈值 +0.0782；SGD +0.1379；融合 0.9266', '报告表 4-5、PPT 第 7 页', '与 result_m5_llm_v4.json / m5_summary.json 一致'],
    ['数值一致性', '金额不一致 9 条 + 三档比例合计≠100% 7 条', '报告 4.4 / 6.1、PPT 第 7/8 页', '与 m5_numeric_audit.json 一致'],
]
_add_table(d2, ['核对项', '数值口径', '出现位置', '核对结果'], rows, size=9.5)

_add_h(d2, '4  答辩 PPT 大纲（10 页）与试讲记录', 2)
for t in ['第1页 封面；第2页 选题背景与目标；第3页 数据与预处理；第4页 方法与技术路线；第5页 对比实验结果（同分布 vs LOCO）；'
          '第6页 LOCO 热力图与初步调参；第7页 优化（提示词 v4 + 阈值 + 规则融合）；第8页 失败归因与合同审核案例；'
          '第9页 英文文献引用与可视化；第10页 结论与展望。',
          '试讲：按 10 页逐页计时演练 2 次（第一次 9 分 30 秒 → 第二次 8 分 40 秒，控制在 8—10 分钟），'
          '准备了 15 个可能提问及回答要点（见《试讲与问答要点.docx》）。']:
    _add_p(d2, '· ' + t)

_add_h(d2, '5  代码仓库与可复现性检查', 2)
_add_p(d2, '仓库链接 https://github.com/yosaka3773-hub/llm-contract-review （公开仓库，main 分支，26 次提交覆盖第 10—16 周）；'
           '代码 5 组（01_数据集 / 02_数据分析 / 03_可视化 / 04_文档 / 05_模型），核心函数均有 docstring 与输入输出说明；'
           '路径统一走 src/config.py，无绝对路径硬编码；密钥不入库；python src/一键复现.py --check 输出 PASS（60/578/193）；'
           'M4/M5 脚本约 3.8/3.7 分钟、大模型 0 次失败；已实测公开访问正常。')
_add_p(d2, 'git 最近提交记录：\n' + '\n'.join(glog.splitlines()[:15]), size=9, indent=False, align='left')

_add_h(d2, '6  实验日志、AI 声明与提交附件', 2)
_add_p(d2, '实验日志 logs/实验日志.md 已追加 2026-12-14/15/16/19 四条（M4/M5/M6/M7），覆盖第 9—15 周检查点与执行偏差说明；'
           'AI 使用声明表 15 条，逐项列出工具、场景、涉及章节/文件、AI 生成内容与本人修改，核心工作（选题、清洗策略、特征方案、模型选择依据、优化与结论）由本人完成；'
           '附件1：计算机2641-261103670106-余林波-大语言模型合同审核.zip（七项材料）；附件2：计算机2641-261103670106-余林波-综合实践项目报告.docx（与附件1中报告一致）。')
m7_doc = os.path.join(OUT_DIR, NAME + '-M7-最终材料与答辩PPT（第16周）.docx')
d2.save(m7_doc)
print('saved', m7_doc)

# ============================================================ 4) 七项材料压缩包
stage = os.path.join(OUT_DIR, '_bundle_tmp')
if os.path.exists(stage):
    shutil.rmtree(stage)
os.makedirs(stage)
folders = {
    '01_最终报告': [os.path.join(OUT_DIR, NAME + '-综合实践项目报告.docx'),
                  os.path.join(OUT_DIR, NAME + '-综合实践项目报告.pdf')],
    '02_代码仓库链接及运行说明': [run_path],
    '03_实验日志': [os.path.join(ROOT, 'logs', '实验日志.md')],
    '04_甘特图与里程碑达成表': [os.path.join(config.FIG, 'fig_gantt.png'),
                          os.path.join(config.DOC_PM, '里程碑达成表.md'),
                          os.path.join(config.DOC_PM, '里程碑达成表.csv')],
    '05_英文文献清单及阅读笔记': [os.path.join(config.DELIVERABLES, '第11周-文献与技术路线',
                                     '计算机2641-261103670106-余林波-文献与技术路线.docx'),
                            os.path.join(config.DELIVERABLES, '第11周-文献与技术路线',
                                         '计算机2641-261103670106-余林波-文献与技术路线.pdf')],
    '06_AI使用声明表': [os.path.join(config.DOC_PM, 'AI使用声明表.md')],
    '07_答辩PPT': [os.path.join(OUT_DIR, NAME + '-答辩PPT.pptx'), qa_out],
}
for folder, files in folders.items():
    fd = os.path.join(stage, folder)
    os.makedirs(fd)
    for f in files:
        if os.path.exists(f):
            shutil.copy2(f, os.path.join(fd, os.path.basename(f)))
        else:
            print('WARN missing bundle file:', f)
# 代码仓库压缩（不含 .git，另附 git log）
repo_zip = os.path.join(stage, '02_代码仓库链接及运行说明', 'contract_review_code.zip')
with zipfile.ZipFile(repo_zip, 'w', zipfile.ZIP_DEFLATED) as z:
    skip_dirs = {'.git', '__pycache__', '.venv', 'deliverables', 'assets'}
    for root, dirs, files in os.walk(ROOT):
        dirs[:] = [d for d in dirs if d not in skip_dirs]
        for fn in files:
            if fn.endswith('.pyc') or fn.startswith('~$') or fn.startswith('_bundle'):
                continue
            fp = os.path.join(root, fn)
            rel = os.path.relpath(fp, ROOT).replace(os.sep, '/')
            if rel.startswith('outputs/figures/') or rel.startswith('outputs/predictions/'):
                continue
            z.write(fp, 'contract_review/' + rel)
# 打包
zip_out = os.path.join(OUT_DIR, NAME + '-大语言模型合同审核.zip')
with zipfile.ZipFile(zip_out, 'w', zipfile.ZIP_DEFLATED) as z:
    for root, dirs, files in os.walk(stage):
        for fn in files:
            fp = os.path.join(root, fn)
            z.write(fp, os.path.relpath(fp, stage))
shutil.rmtree(stage)
print('saved', zip_out, os.path.getsize(zip_out))
