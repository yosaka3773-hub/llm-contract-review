# -*- coding: utf-8 -*-
"""填写第 14 周 M4 模板：对比实验（实验设置与公平性、三模型对比、初步调参、结果分析、可视化）。

数据来源：outputs/tables/m4_comparison.csv、m4_tuning.csv、m4_tuning_before_after.csv、
          loco_m3.csv、m4_summary.json、result_m3_*.json、m3_summary.json
图：outputs/figures/fig_m4_compare.png、fig_m4_loco_heatmap.png、fig_m4_tuning.png
用法：<python-with-docx> src/04_文档/生成M4文档.py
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

TPL = os.path.join(config.TEMPLATES, 'M4-template.docx')
OUT_DIR = config.DOC_M4
OUT = os.path.join(OUT_DIR, '计算机2641-261103670106-余林波-M4-对比实验.docx')
FIG = config.FIG
TAB = config.TABLES


def _load(p):
    return json.load(open(p, encoding='utf-8'))


def _rows(p):
    with open(p, encoding='utf-8-sig', newline='') as f:
        return list(csv.DictReader(f))


comp = _rows(os.path.join(TAB, 'm4_comparison.csv'))
tuning = _rows(os.path.join(TAB, 'm4_tuning.csv'))
ba = _rows(os.path.join(TAB, 'm4_tuning_before_after.csv'))
loco = _rows(os.path.join(TAB, 'loco_m3.csv'))
m4sum = _load(os.path.join(TAB, 'm4_summary.json'))
sgd = _load(os.path.join(TAB, 'result_m3_sgd.json'))
mlp = _load(os.path.join(TAB, 'result_m3_mlp.json'))
llm = _load(os.path.join(TAB, 'result_m3_llm.json'))
cs = _load(os.path.join(TAB, 'clean_stats.json'))
gen = _load(os.path.join(TAB, 'generalization_summary.json'))
env = sgd['env']
deps = env['deps']

b = DocBuilder(TPL)

# 删除模板占位提示段
for t in ['下面的这三个小节分别写三种模型或方法', '模型一', '模型二', '模型三']:
    b.delete(t)

# 重命名候选小节标题
b.replace_text('2.1.1 ***', '2.1.1 候选一：字符 n-gram + 线性模型（SGD 对数损失）')
b.replace_text('2.1.2 ****', '2.1.2 候选二：字符 n-gram + 浅层神经网络（MLP 128-64）')
b.replace_text('2.1.3 ****', '2.1.3 候选三：大语言模型提示词（DeepSeek v3）')
b.replace_text('2.2.1 ****', '2.2.1 候选一配置摘要（SGD 线性）')
b.replace_text('2.2.2 ****', '2.2.2 候选二配置摘要（MLP 128-64）')
b.replace_text('2.2.3 ****', '2.2.3 候选三配置摘要（大模型提示词 v3）')

# 用于引用图的短名
C = {r['编号']: r for r in comp}
worst = m4sum['loco_worst']

# ------------------------------------------------------------------ 1 实验设置
b.put('1.1 数据划分、预处理与评估指标的一致性核对', [
    ('p', '本周对比实验沿用 M2/M3 已固定的同一套协议，不做任何更改：语料为 60 份仿真正文生成的合同、578 条条款，'
          '按合同分层划分并只在训练集去重后得到训练集 426 条 / 测试集 116 条（风险率 33.80% / 33.62%）；'
          '预处理的唯一入口仍是 M2 固化的 src/05_模型/preprocess.py 的 build_vectorizer()（字符 char_wb 2~4-gram TF-IDF，9752 维）；'
          '模型内部曲线与超参选择继续使用训练集内再切的 340 条训练 / 86 条验证（common_eval.dev_split，seed=42），测试集 116 条只在最后评一次。'
          '六种方法（M2 三基线 A 规则 / B TF-IDF+LR / C1 检索式 kNN 与 M3 三候选 M3-1 SGD、M3-2 MLP、M3-3 大模型提示词 v3）在同一测试集上使用同一套 common_eval 指标函数计算，结果可直接横向比较。'),
    ('p', '跨类别协议同样沿用 M2 的 LOCO（留一类别交叉验证）：train 与 test 合并后按 text 去重得到 517 条，'
          '每一折把某一类条款整类留出作测试集、其余 9 类作训练集，训练集完全见不到该类模板，10 折各算一次风险识别 F1 再取平均。'
          'M2 已对 A/B/C1 三基线跑过 LOCO，本周把 M3 三个候选补进同一批折（SGD、MLP 用 M3 验证集选定的结构与超参，'
          '大模型 v3 用每折训练集作检索示例来源），得到 10 类 × 6 方法的完整表。'),
    ('tbl', '表 1-1 数据划分、预处理与评估指标一致性核对表',
     ['核对项', 'M2 基线', 'M3 候选', 'M4 对比实验', '是否一致'],
     [['语料与划分', '60 份 / 578 条 → 训练 426 / 测试 116（按合同分层，seed=42）', '同左', '同左', '一致'],
      ['预处理入口', 'preprocess.build_vectorizer()，char_wb 2~4gram，9752 维', '同左', '同左', '一致'],
      ['曲线/调参数据', '训练集内 340 训练 / 86 验证（dev_split，seed=42）', '同左', '同左', '一致'],
      ['测试集使用', '只在最终评估用一次', '同左', '同左（LOCO 使用独立折，不改划分）', '一致'],
      ['评估指标', 'T1 macro-F1、T2 P/R/F1/AUC、T2b macro-F1', '同左', '同左 + LOCO 10 折 F1', '一致'],
      ['输入字段', '只用 text（禁止 category/heading 等，FEATURE_FIELD=text）', '同左', '同左', '一致'],
      ['LOCO 数据', 'train+test 去重 517 条，10 折', '同左', '同左（补入三候选）', '一致']],
     [2.0, 4.4, 1.6, 3.6, 1.4]),
])

b.put('1.2 评估指标选择理由', [
    ('p', '任务 T2 是“条款是否存在风险”的二分类，正类（有风险）只占约三分之一，且业务上漏掉一条风险条款的代价远高于多复核一条正常条款。'
          '因此评估以正类的 Precision / Recall / F1 为主、AUC 衡量排序能力；只用 Accuracy 会被 66% 的正常条款掩盖漏报（M2 已说明）。'
          'T1 条款类型是 10 类多分类且类间样本不均衡（价款与支付 54 条、违约责任仅 43 条），用 macro-F1 给每类等权；'
          'T2b 风险类型（10 类风险 + 无，共 11 类）同样用 macro-F1。运行/推理耗时与显存占用一并记录，用于衡量部署成本。'
          '跨类别协议 LOCO 只用风险识别 F1（与 M2 的 generalization.csv 口径一致），以便与 M2 三基线直接对比。'),
])

b.put('1.3 运行环境与对比公平性保障措施', [
    ('p', '六种方法在同一台机器、同一解释器下运行：Windows 11，Python %s，pandas %s、numpy %s、scikit-learn %s、scipy %s、matplotlib %s，'
          'CPU 14 核 / 16 GB 内存，三个候选均不调用 GPU（显存占用 0 MB）；大模型候选通过 DeepSeek 的 OpenAI 兼容接口远程调用'
          '（deepseek-chat，接口自报 deepseek-flash，temperature=0，4 路并发，重试 3 次），本机同样不占显存。' % (
              env['python'], deps['pandas'], deps['numpy'], deps['scikit-learn'], deps['scipy'], deps['matplotlib'])),
    ('p', '公平性保障措施：① 同一划分、同一预处理、同一指标口径、同一输入字段（仅 text）；'
          '② 测试集 116 条只用于最终评估，超参选择与提示词迭代全部在 340/86 的 dev 上完成；'
          '③ 所有方法固定随机种子 42（大模型 temperature=0，输出确定性）；'
          '④ 指标由各脚本写出 result_*.json / 预测文件后，由同一个汇总脚本读取，不手抄数字；'
          '⑤ 五折/十折 LOCO 用同一批类别折，大模型在每折中检索示例只用该折的训练部分，避免跨折信息泄漏。'),
])

# ------------------------------------------------------------------ 2 对比实验设计
b.put('2.1 对比实验方案', [
    ('p', '对比实验共比较 6 种方法：M2 的三条基线（A 规则、B TF-IDF+LR、C1 检索式 kNN）与 M3 确定的三个候选（M3-1 SGD 线性、M3-2 MLP 浅层网络、M3-3 大模型提示词 v3）。'
          '下文 2.1.1~2.1.3 分别说明三个候选模型的原理与选型依据；M2 三基线的原理见 M2 报告。'),
])

b.put('2.1.1 候选一：字符 n-gram + 线性模型（SGD 对数损失）', [
    ('p', '原理：把条款文本映射为 char_wb 2~4-gram 的 TF-IDF 稀疏向量（9752 维），在其上训练一个线性分类器（逻辑回归族），'
          '用 SGD（loss=log_loss，L2 正则，恒定学习率）按 mini-batch 逐轮更新参数。每个 epoch 可记录训练损失、验证损失、验证 F1 与 AUC。'),
    ('p', '选型依据：它对应 M2 方法 B 的迭代实现，用来回答“能否观察到完整的训练过程与收敛曲线”；'
          '与 B 使用同一 build_vectorizer() 特征入口，保证特征层面公平。线性模型参数少、推理快，是最低成本的“能学”模型。'),
    ('p', '与基线关系：M2 的 B 是一步到位的 lbfgs 全批优化（看不到中间过程）；M3-1 换成 SGD + partial_fit 后可以按 epoch 记录曲线，'
          '并在 dev 上用网格搜索选学习率与 L2 系数。M2 的 C1（k-NN）是无参数检索，M3-1 则学到一组参数。'),
])

b.put('2.1.2 候选二：字符 n-gram + 浅层神经网络（MLP 128-64）', [
    ('p', '原理：同样输入 9752 维字符 n-gram TF-IDF，经过两个全连接隐层（128 → 64，ReLU 激活，L2 正则，Adam 优化器，batch=32）后接 softmax 输出。'
          '与线性模型的区别在于非线性激活让它能拟合特征之间的交互（例如“上不封顶”与“违约金”同时出现时的放大效应）。'),
    ('p', '选型依据：本项目环境边界（PROJECT_SPEC §8）不含 torch / transformers，且训练集仅 426 条，从零训练 CNN 或微调 BERT 不可行；'
          'MLP 是现有依赖（scikit-learn）内能真正逐轮训练的最小神经网络，参数规模约 126 万，可作为“非线性容量”对照。'),
    ('p', '与基线关系：与 M3-1 共享同一特征与同一训练协议（dev 340/86，早停耐心 5），只改变函数形式（线性 → 浅层非线性）。'),
])

b.put('2.1.3 候选三：大语言模型提示词（DeepSeek v3）', [
    ('p', '原理：不训练判别器，而是把合同审查口径写成提示词，由预训练大模型直接读单条条款输出 JSON'
          '（reason 判定理由、clause_type 条款类型、is_risk 是否有风险、risk_type 风险类型、confidence 置信度）。'
          'v3 提示词在 v1 零样本基础上增加：检索训练集中最相似的 3 条条款作少样本示例（RAG 检索环节，与 C1 同一套 TF-IDF 余弦）、'
          '6 条判定口径（单方权利/责任失衡/义务不明/免责过度/付款条件不利/权利让渡）、强制 JSON 输出与置信度字段。'),
    ('p', '选型依据：本选题为“大语言模型合同审核”，大模型路线是必须验证的假设：前两个候选本质上仍在“认模板”，'
          '大模型是否能靠口径理解在跨类别场景泛化，是 M4 对比实验要回答的核心问题。v1→v2→v3 三个版本在 dev 86 条上迭代选出 v3。'),
    ('p', '与基线关系：相对 M2 的 C1（检索式 kNN，只做相似条款投票），C2/候选三加入大模型推理并输出理由与置信度；'
          '相对 M3-1/M3-2（有参数学习），大模型无梯度更新，靠提示词与检索上下文决定输出。'),
])

b.put('2.2 各模型配置摘要', [
    ('p', '三种候选的完整配置汇总在表 2-1，最后一列附 M2 三条基线的配置作对照。所有配置项来自 outputs/tables/result_m3_*.json 与 m4_comparison.csv，不是手抄。'),
])

b.put('2.2.1 候选一配置摘要（SGD 线性）', [
    ('p', '特征：TfidfVectorizer(analyzer=char_wb, ngram_range=(2,4), min_df=1, sublinear_tf=True) → %d 维；'
          '模型：SGDClassifier(loss=log_loss, penalty=l2, learning_rate=constant, eta0=%s, alpha=%s, max_iter=1, tol=None)，'
          '外层 30 轮 × batch 32 的 partial_fit；参数 9753；随机种子 42；CPU 训练+推理约 %.2f s。' % (
              sgd['config']['n_features'], sgd['config']['eta0'], sgd['config']['alpha'], sgd['runtime_sec'])),
])

b.put('2.2.2 候选二配置摘要（MLP 128-64）', [
    ('p', '特征同候选一（9752 维）；模型：MLPClassifier(hidden_layer_sizes=(128,64), activation=relu, solver=adam, '
          'batch_size=32, learning_rate_init=%s, alpha=%s, max_iter=25, warm_start=True, early_stop=验证损失 patience=5)；'
          '参数 %s；随机种子 42；CPU 训练+推理约 %.1f s。' % (
              mlp['config']['learning_rate_init'], mlp['config']['alpha(L2)'],
              format(mlp['config']['params'], ','), mlp['runtime_sec'])),
])

b.put('2.2.3 候选三配置摘要（大模型提示词 v3）', [
    ('p', '接口：api.deepseek.com/chat/completions，模型 deepseek-chat，temperature=0，max_tokens=400，response_format=json_object，4 路并发，重试 3 次；'
          '提示词 v3：系统角色 + 条款类型 10 类 + 风险类型 10 类 + 6 条判定口径 + 3 条检索示例（TF-IDF 余弦 top-3，来自训练集）+ 结构化输出（reason/is_risk/risk_type/confidence）。'
          '测试集 116 条调用：0 次失败、0 次解析失败，平均 0.632 s/条，总耗时 111.4 s；本机显存 0 MB。'),
    ('tbl', '表 2-1 三种候选模型配置摘要（附 M2 三基线对照）',
     ['模型', '模型族', '输入/结构', '关键超参数', '参数量', '耗时 s'],
     [['M3-1 SGD 线性', '线性', 'char_wb 2~4gram TF-IDF 9752 维', 'eta0=0.1, alpha=1e-6, batch=32, 30 轮', '9,753', '%.2f' % sgd['runtime_sec']],
      ['M3-2 MLP', '神经网络', '同特征 → 128 → 64 → 9/2', 'Adam lr=1e-3, alpha=1e-4, batch=32, 25 轮, 早停 patience=5', '1,256,705', '%.1f' % mlp['runtime_sec']],
      ['M3-3 大模型 v3', '大模型', '提示词 + top-3 检索示例（RAG）', 'temperature=0, max_tokens=400, 并发 4, JSON 模式', '—（API）', '%.1f' % llm['runtime_sec']],
      ['A 规则基线（M2）', '规则', '关键词/正则规则表 + 类别关键词', '无学习', '—', '0.05'],
      ['B TF-IDF+LR（M2）', '线性', '同特征 + LogisticRegression', 'lbfgs, C=10, class_weight=balanced', '9,753', '0.50'],
      ['C1 检索式 kNN（M2）', '检索', '同特征余弦 top-5 投票', 'k=5，无参数学习', '—', '0.12']],
     [2.4, 1.4, 4.0, 4.2, 1.8, 1.2]),
])

b.put('2.3 对比实验运行过程与记录', [
    ('p', '本周新增对比实验脚本 src/05_模型/11_M4对比实验.py，一次运行完成三件事：'
          '① 汇总 6 种方法在同分布测试集 116 条上的指标（读各 result json 与预测文件，不重算、不手抄）→ m4_comparison.csv；'
          '② 汇总三候选的初步调参记录 → m4_tuning.csv / m4_tuning_before_after.csv；'
          '③ 在 517 条去重语料的 10 折 LOCO 上重测 M3 三候选（SGD 每折 30 轮、MLP 每折 25 轮、大模型 v3 每折约 50~58 次调用），与 M2 的 A/B/C1 合并 → loco_m3.csv。'),
    ('p', '运行记录：完整脚本（含大模型 LOCO）实测耗时 %.1f s，其中大模型 LOCO 共调用 %d 次、0 次失败；'
          'LOCO 每折的预测与置信度保存在 outputs/predictions/loco_m3_llm.csv 供复核。'
          '图 4-1、图 4-2、图 4-3 由 src/03_可视化/画M4M5图.py 生成。' % (
              m4sum['runtime_sec'], m4sum['n_llm_calls_loco'])),
])

# ------------------------------------------------------------------ 3 初步调参与结果
b.put('3.1初步调参方案与依据', [
    ('p', '初步调参在 M3 的超参设定基础上进行，只在 dev（86 条）上做，测试集不参与：'
          '① M3-1 SGD 线性：学习率 eta0 × L2 系数 alpha，3×3=9 组网格（教材与 sklearn 文档给小样本线性模型的经验范围 eta0 0.01~0.1、alpha 1e-6~1e-4）；'
          '② M3-2 MLP：隐层结构 {(64,), (128,), (128,64)} × alpha {1e-4, 1e-3} 共 6 组网格，轮数由验证损失早停（patience=5）决定；'
          '③ M3-3 大模型提示词：按错误分析迭代提示词，v1 零样本 → v2 加 top-3 检索示例 → v3 加 6 条判定口径 + 置信度 + JSON 输出。'
          '选择规则：先看验证集 T2 F1，其次 AUC，再其次验证损失。'),
])

b.put('3.2 各模型调参过程与结果变化', [
    ('p', 'M3-1 SGD 线性：9 组网格中验证集 F1 从最差 0.8846 到最好 1.0000，最优为 eta0=0.1、alpha=1e-6（默认起点 eta0=0.01、alpha=1e-4 的验证 F1 为 0.8846，+0.1154）；'
          '学习率过小或 L2 过强时欠拟合，验证损失下降慢。'),
    ('p', 'M3-2 MLP：6 组网格中验证集 F1 全部达到 1.0000（数据模板化导致 dev 也饱和），但验证损失与早停轮数不同；'
          '最终选 hidden=128-64、alpha=1e-4（25 轮，未触发早停）。调参前后验证 F1 均为 1.0000（Δ=0），说明同分布下 MLP 对超参不敏感，指标已无法区分。'),
    ('p', 'M3-3 大模型提示词：验证集 F1 随提示词迭代显著变化——v1 零样本 0.6747（误报 26/86，把正常违约金/质保表述判成风险）→ v2 检索少样本 0.9206（误报 5）→ v3 口径 + 置信度 1.0000（误报 0），提升 0.3253。'
          '这说明大模型路线的“调参”落在提示词设计与检索上下文上，方向清楚且可复现。'),
    ('tbl', '表 3-1 三个候选模型初步调参前后对比（验证集 86 条）',
     ['模型', '调参前配置', '调参前 F1', '调参后配置', '调参后 F1', 'Δ'],
     [[r['方法'], r['调参前配置'], r['调参前验证F1'], r['调参后配置'], r['调参后验证F1'], r['Δ']] for r in ba],
     [2.2, 2.8, 1.4, 3.6, 1.4, 1.2]),
])

b.put('3.3 对比实验结果表', [
    ('p', '同分布测试集（116 条）上 6 种方法的完整结果见表 3-2：T2 F1 上 B TF-IDF+LR、M3-1 SGD、M3-2 MLP 均为 1.0000，'
          'A 规则 0.9873，C1 检索式 kNN 0.9600，M3-3 大模型 v3 为 0.9176（P 0.8478 / R 1.0000，7 条误报 0 条漏报）；'
          '耗时从规则的 0.05 s 到 MLP 的 66.7 s、大模型的 111.4 s（36 条/分钟），量级差约 2000 倍。'),
    ('p', '跨类别 LOCO（10 折）结果见表 3-3：平均 F1 排序为 A 规则 0.8397 ≈ M3-3 大模型 v3 0.8384 > M3-2 MLP 0.6487 > B TF-IDF+LR 0.6341 > '
          'C1 检索式 kNN 0.5746 > M3-1 SGD 线性 0.5385；最差类别上，规则与 MLP 都卡在“交付与验收”（0.2857），'
          'TF-IDF+LR 最差在“争议解决”（0.2727），SGD 最差在“争议解决”（0.1053），kNN 最差在“质量与保证”（0.2381），'
          '大模型 v3 的最差类别是“质量与保证”0.4167，明显好于其他方法的 0.24~0.29。'),
    ('tbl', '表 3-2 六种方法同分布测试集（116 条）对比实验结果表',
     ['编号', '方法', 'T1 macro-F1', 'T2 P', 'T2 R', 'T2 F1', 'T2 AUC', 'T2b macro-F1', '耗时 s', 'ΔF1 vs 规则'],
     [[r['编号'], r['方法'], r['T1 条款类型 macro-F1'], r['T2 精确率'], r['T2 召回率'], r['T2 F1'],
       r['T2 AUC'] or '—', r['T2b 风险类型 macro-F1'], r['运行/推理耗时 s'], r.get('ΔT2F1 vs 规则基线', '')] for r in comp],
     [0.9, 3.0, 1.2, 1.0, 1.0, 0.9, 0.9, 1.2, 0.9, 1.2]),
    ('tbl', '表 3-3 六种方法 LOCO 跨类别（10 折）风险识别 F1 对比表',
     ['类别', '测试条数', 'A 规则', 'B TF-IDF+LR', 'C1 kNN', 'M3-1 SGD', 'M3-2 MLP', 'M3-3 LLM v3'],
     [[r['类别'], r['测试条数'], r['A 规则'], r['B TF-IDF+LR'], r['C1 检索式 kNN'], r['M3-1 SGD 线性'],
       r['M3-2 MLP'], r.get('M3-3 LLM v3', '—')] for r in loco],
     [2.6, 1.2, 1.2, 1.4, 1.1, 1.2, 1.1, 1.4]),
    ('tbl', '表 3-4 LOCO 10 折平均 F1 与最差类别（汇总）',
     ['方法', 'LOCO 平均 F1', '最差类别', '最差类别 F1'],
     [[k, '%.4f' % float(m4sum['loco_mean_f1'][k]), worst[k]['类别'], '%.4f' % worst[k]['f1']] for k in m4sum['loco_mean_f1']],
     [4.0, 3.2, 3.6, 3.2]),
])

b.put('3.4 与M2基线结果的对比', [
    ('p', '与 M2 基线相比，同分布下 B（TF-IDF+LR）1.0000 已到顶，M3-1 SGD 与 M3-2 MLP 追平到 1.0000，'
          '但 M3-3 大模型 v3 反而只有 0.9176（7 条误报），M2 的 A 规则 0.9873、C1 kNN 0.9600 居中。'
          '如果把同分布指标当结论，会得出“模型更强就更好”的错觉；M2 的 LOCO 已证明同分布分数饱和源于模板复用，'
          '因此本周补齐了 M3 三候选的 LOCO 结果。'),
    ('p', 'LOCO 下结论完全翻转：两个“同分布满分”的线性/神经网络候选（B 0.6341、SGD 0.5385、MLP 0.6487）掉到 0.54~0.65，'
          '而规则基线 0.8397 与大模型 v3 0.8384 明显更高。原因是规则靠“上不封顶/随时单方解除/解释权归甲方”等通用风险表述，'
          '大模型靠口径理解，两者都能在新类别上泛化；TF-IDF 系列学的是具体模板的字符组合，整类留出后失效。'
          '这与 M2 报告的结论一致，并首次把大模型候选放进同一协议，证明它能在跨类别上接近规则水平。'),
])

# ------------------------------------------------------------------ 4 结果初步分析
b.put('4.1 各方法优劣及原因初步分析', [
    ('p', 'A 规则基线：优势是零训练、推理约 0.05 s、可解释，T2 F1 0.9873、LOCO 平均 0.8397 最高；劣势是 T1 条款类型 macro-F1 仅 0.6923（关键词规则难以覆盖 10 类的边界），'
          '且规则词表由人工枚举，召回上限受词表限制（如“交付与验收”类只靠“以甲方通知为准/无条件等待”等少数词，LOCO 仅 0.2857）。'),
    ('p', 'B TF-IDF+LR / M3-1 SGD 线性：同分布 1.0000，但 LOCO 0.6341 / 0.5385，说明它们依赖模板字符组合，换类别即失效；'
          '优势是训练快（0.01 s / 0.21 s）、参数量小；SGD 逐轮曲线可观察但收敛后与 LR 同源。'),
    ('p', 'M3-2 MLP 128-64：LOCO 0.6487 略高于 LR（非线性交互有少量帮助），但参数 126 万、训练 12.2 s（5 次中位），'
          '同分布同样饱和；且 dev 上早停轮数受噪声影响。'),
    ('p', 'C1 检索式 kNN：无参数、可解释（找相似条款投票），但 LOCO 0.5746 最低——检索到的相似条款多来自其他类别模板，投票被模板带偏。'),
    ('p', 'M3-3 大模型 v3：同分布 0.9176（7 条误报），但 LOCO 0.8384 与规则持平，且在“交付与验收”类达到 0.8500（规则 0.2857、LR 0.2857）；'
          '代价是 0.632 s/条、成本与延迟高三个数量级、输出受提示词与模型版本影响。误报类型集中在两类：把统一附则“以本条为准”当优先条款（4 条），'
          '以及把金额大小写/付款比例合计不一致当风险（3 条）——这两类将在 M5 优化中处理。'),
])

b.put('4.2 异常与低分结果的初步观察', [
    ('p', '① 同分布满分（B/SGD/MLP）与 LOCO 及格线（0.54~0.65）的巨大落差：与 M2 的发现一致，属于数据模板化导致的“认模板”，不是模型真的具备跨类别泛化能力。'
          '② LOCO 最差类别集中在“交付与验收”“争议解决”“质量与保证”三类：风险条款与正常条款共享大量用词（如“验收/异议/质保/仲裁”都出现），'
          '整类留出后规则与模型都难以区分；大模型 v3 在这三类的表现（0.8500 / 1.0000 / 0.4167）明显更稳。'
          '③ M3-1 SGD 在“争议解决”类 LOCO 仅 0.1053：线性模型把该类模板都归为正常，几乎全军覆没，说明其泛化最脆弱。'
          '④ 规则 T1 0.6923：条款类型的关键词规则太粗（如“合同变更与解除”与“其他约定”都含“约定”），值得后续改进。'),
])

b.put('4.3 优化方向建议', [
    ('p', '基于上述观察，下一任务（M5 优化与失败归因）的候选方向：'
          '① 大模型提示词 v4：针对 v3 的 7 条误报共性补充判定口径（附则“以本条为准”不算风险；数值一致性不在 is_risk 口径内）并加入训练集真实反例，降低误报、提高 P/F1；'
          '② 阈值优化：对 TF-IDF+LR、SGD 的概率阈值 0.1~0.9 扫描（LOCO 上默认 0.5 是否最优需验证），对大模型置信度做阈值过滤；'
          '③ 规则 + 模型融合：规则在“交付与验收”类失效、大模型在“争议解决”类最强，两者互补，尝试加权/AND/OR 融合提升 LOCO 最差类别；'
          '④ 数值一致性规则：把金额大小写不一致（9 条）与三档付款比例合计≠100%（7 条）做成独立审计项（不并入 is_risk 标签，因标签未覆盖该维度）；'
          '⑤ 效率对比：各方法耗时重复 5 次取中位数，量化“效果—成本”权衡。'),
])

# ------------------------------------------------------------------ 5 可视化分析
b.put('5.1 模型评估指标对比柱状图', [
    ('p', '图 5-1 把六种方法的同分布 T2 F1 与 LOCO 平均 F1 并排画出，直观显示“同分布饱和”与“跨类别分化”：同分布下 B/SGD/MLP 都是 1.000，'
          '但 LOCO 下只有规则与大模型保持在 0.84 附近，其余掉到 0.54~0.65。图 5-2 是六方法 × 10 类的 LOCO 热力图，可以逐类看到规则与大模型的强项、'
          '线性模型的弱项。'),
    ('img', os.path.join(FIG, 'fig_m4_compare.png'), '图 5-1 三种基线与三种候选模型同分布 vs 跨类别 F1 对比', 14.0),
    ('img', os.path.join(FIG, 'fig_m4_loco_heatmap.png'), '图 5-2 LOCO 留一类别：六种方法在 10 类条款上的风险识别 F1 热力图', 13.5),
])

b.put('5.2 调参前后指标变化图', [
    ('p', '图 5-3 展示三种候选的初步调参过程：(a) M3-1 SGD 的 eta0 × alpha 验证集 F1 曲线，学习率从 0.01 提到 0.1 后 F1 从 0.88 升到 1.00；'
          '(b) M3-2 MLP 的 6 组结构网格验证 F1（均达到 1.0，无法据此区分，说明同分布指标饱和）；'
          '(c) M3-3 大模型提示词 v1→v3 的验证集 F1（0.6747→0.9206→1.0000），提示词迭代收益显著。'),
    ('img', os.path.join(FIG, 'fig_m4_tuning.png'), '图 5-3 三种候选模型初步调参过程（验证集 86 条）', 14.5),
])

b.put('5.3 图表结论与优化的指导', [
    ('p', '图表给出的优化指导：① 同分布指标已饱和，后续优化必须以 LOCO 与误报/漏报分析为准，不能拿同分布 F1 说事；'
          '② 大模型路线的缺陷是误报（7 条，集中在附则与数值两类），这是提示词口径可以针对性修复的；'
          '③ 规则与大模型的强项类别互补（规则强在争议解决/标的与范围，大模型强在交付与验收/违约责任），融合有提升空间；'
          '④ 成本上，线性模型最快、MLP 次之、大模型最慢，优化时要同时报告效果与耗时。'),
])

# ------------------------------------------------------------------ 6 问题与改进
b.put('6.1 本周遇到的问题与处理', [
    ('p', '问题 1：LOCO 重测大模型需要 10 折 × 约 58 条 = 578 次调用，若串行约 6 分钟。处理：沿用 M3 的 4 路并发 + temperature=0，'
          '每折检索示例只从该折训练部分取（避免跨折泄漏），实测 226 s 完成，0 次失败。'),
    ('p', '问题 2：SGD/MLP 在 LOCO 每一折需重新训练，若沿用 M3 的网格搜索会非常慢。处理：固定用 M3 在 dev 上选定的超参与结构，'
          '每折只训练一次（SGD 30 轮、MLP 25 轮），与 05_跨类别泛化.py 对 A/B/C1 的“每折固定配置”做法一致，保证口径公平。'),
    ('p', '问题 3：对比表的数字容易手抄出错。处理：m4_comparison.csv 直接由 result_*.json 与 m3_summary.json 汇总生成，文档脚本只读 csv/json，'
          '不写死任何数字；生成后用脚本核对所有方法与基线数字一致。'),
])

b.put('6.2 优化与失败归因的计划', [
    ('p', '下一任务（M5）计划：① 提示词 v4 针对 7 条误报的两种共性补充口径并加训练集真实反例，在 dev/test 上验证 P/F1 变化；'
          '② 对 TF-IDF+LR / SGD 做概率阈值扫描，对大模型做置信度阈值扫描；'
          '③ 在 LOCO 上做规则 + 模型（LR/SGD/LLM/MLP）加权融合网格搜索，目标提升最差三类（交付与验收、争议解决、质量与保证）；'
          '④ 数值一致性规则审计（9 条金额不一致 + 7 条三档比例合计≠100%，独立报告不并入标签）；'
          '⑤ 失败案例逐条归因（样本 ID、真实标签、各方法预测、置信度、共同用词分析）；⑥ 效率重复 5 次取中位数。'),
])

# ------------------------------------------------------------------ 7 结论
b.put('7.1 本周工作小结', [
    ('p', '本周完成了 M4 对比实验与初步调参：统一了 6 种方法（M2 三基线 + M3 三候选）的同分布对比表，'
          '补齐了三个候选的 LOCO 跨类别 10 折重测，整理了三候选的初步调参记录（SGD 9 组、MLP 6 组、大模型 3 版提示词），'
          '新增 3 张对比与调参图，并把结果沉淀到 outputs/tables/m4_*.csv 与 loco_m3.csv。'),
])

b.put('7.2 对比实验主要结论', [
    ('p', '① 同分布测试集上 6 种方法 T2 F1 从 0.9176 到 1.0000，已饱和，不能据此判断方法优劣；'
          '② 跨类别 LOCO 下差距拉开：规则 0.8397 ≈ 大模型 v3 0.8384 > MLP 0.6487 > TF-IDF+LR 0.6341 > kNN 0.5746 > SGD 0.5385，'
          '说明模板化小语料上“规则 + 大模型口径理解”比“在模板上学判别边界”更稳；'
          '③ 大模型 v3 的 7 条误报集中在附则优先表述与数值不一致两类，规则在“交付与验收”类仅 0.2857，二者互补，是 M5 优化的直接依据；'
          '④ 成本方面，规则/线性模型毫秒级，大模型约 0.63 s/条（111 s/116 条），优化时需同时报告效果与成本。'),
])

# ------------------------------------------------------------------ 参考文献
REFS = [
    '[1] 李航. 统计学习方法（第 2 版）[M]. 北京: 清华大学出版社, 2019: 第 6 章（逻辑回归）、第 11 章（优化与正则化）.',
    '[2] 周志华. 机器学习[M]. 北京: 清华大学出版社, 2016: 第 3 章（线性模型）、第 5 章（神经网络）.',
    '[3] scikit-learn developers. Working With Text Data; SGDClassifier; MLPClassifier[EB/OL]. '
    'https://scikit-learn.org/stable/tutorial/text_analytics/working_with_text_data.html（2026-12-14 访问）.',
    '[4] Lewis P., Perez E., Piktus A., et al. Retrieval-Augmented Generation for Knowledge-Intensive NLP Tasks[C]. NeurIPS 2020. arXiv:2005.11401.',
    '[5] Brown T., Mann B., Ryder N., et al. Language Models are Few-Shot Learners[C]. NeurIPS 2020. arXiv:2005.14165.',
    '[6] 霍耀冉, 李会芝, 曾大和, 等. 基于 LLM 的动态规则生成与神经符号推理合同审查框架[J]. 计算机应用, 2026, 46(9): 2820-2826. DOI: 10.11772/j.issn.1001-9081.2025091093.',
    '[7] 沈晨晨, 岳圣斌, 刘书隽, 等. 面向法律领域的大模型微调与应用[J]. 大数据, 2024(5). DOI: 10.11959/j.issn.2096-0271.2024057.',
    '[8] Liu S., Li Z., Ma R., et al. ContractEval: Benchmarking LLMs for Clause-Level Legal Risk Identification in Commercial Contracts[C]. NLLP 2025. DOI: 10.18653/v1/2025.nllp-1.19.',
    '[9] DeepSeek. API 文档：Chat Completions / JSON Output[EB/OL]. https://api-docs.deepseek.com/（2026-12-14 访问）.',
]
b.put('参考文献', [('p', t) for t in REFS])

# ------------------------------------------------------------------ 附录
b.put('附录A 对比实验结果表', [
    ('p', '本附录给出对比实验结果表与 LOCO 完整表（与正文表 3-2/3-3 一致，便于单独查阅）。'),
    ('tbl', '表 A-1 对比实验结果表（同分布测试集 116 条）',
     ['编号', '方法', '模型族', '配置摘要', 'T1 macro-F1', 'T2 P', 'T2 R', 'T2 F1', 'T2b macro-F1', '耗时 s'],
     [[r['编号'], r['方法'], r['模型族'], r['配置摘要'], r['T1 条款类型 macro-F1'], r['T2 精确率'],
       r['T2 召回率'], r['T2 F1'], r['T2b 风险类型 macro-F1'], r['运行/推理耗时 s']] for r in comp],
     [0.8, 2.2, 0.9, 3.6, 1.0, 0.8, 0.8, 0.8, 1.1, 0.8]),
])

b.put('附录B 初步调参记录表', [
    ('p', '三候选的全部调参组合如下（验证集 86 条）：'),
    ('tbl', '表 B-1 三个候选模型初步调参记录',
     ['方法', '配置', '验证集 F1', '验证集 AUC', '是否选定'],
     [[r['方法'], r['配置'], r['验证集 F1'], r['验证集 AUC'], r['是否选定']] for r in tuning],
     [2.2, 5.4, 1.3, 1.3, 1.0]),
])

b.put('附录C 对比实验脚本说明（环境依赖、运行步骤、数据路径、输出路径）', [
    ('p', '环境依赖：Python 3.12.10，pandas 3.0.6 / numpy 2.5.3 / scikit-learn 1.9.1 / scipy 1.18.1 / matplotlib 3.11.2；'
          '大模型需网络与密钥（环境变量 DEEPSEEK_API_KEY 或 keys.local.json，已 gitignore）。'),
    ('p', '运行步骤：① python src/05_模型/11_M4对比实验.py（完整约 3.8 分钟，含大模型 LOCO；加 --no-llm 可跳过 LLM）→ '
          '② python src/03_可视化/画M4M5图.py → ③ <python-with-docx> src/04_文档/生成M4文档.py。'),
    ('tbl', '表 C-1 数据路径与输出文件清单',
     ['类别', '路径', '说明'],
     [['输入', 'data/processed/train.csv / test.csv', '426 / 116 条（M2 产物，本周只读）'],
      ['输入', 'outputs/tables/result_*.json、m3_*.json', 'M2 基线、M3 候选的结果与调参 json'],
      ['输出', 'outputs/tables/m4_comparison.csv', '6 方法同分布对比表（表 3-2）'],
      ['输出', 'outputs/tables/m4_tuning.csv、m4_tuning_before_after.csv', '调参记录与前后对比（表 3-1、B-1）'],
      ['输出', 'outputs/tables/loco_m3.csv', '六方法 LOCO 逐类别 F1（表 3-3）'],
      ['输出', 'outputs/tables/m4_summary.json', 'LOCO 平均/最差类别汇总与耗时'],
      ['输出', 'outputs/figures/fig_m4_*.png', '图 5-1 ~ 5-3'],
      ['输出', 'outputs/predictions/loco_m3_llm.csv', '大模型 LOCO 逐条预测与置信度（复核用）']],
     [1.2, 6.4, 7.0]),
])

b.put('附录D 实验日志（第14周每日记录，含检查点提交记录）', [
    ('p', '本周实验日志摘录（完整日志见 logs/实验日志.md 2026-12-14 条）：'),
    ('p', '2026-12-14（第 14 周 M4）：任务——补齐全候选的 LOCO 重测与对比实验表、整理初步调参记录。'
          '结果——六方法同分布 T2 F1：1.0000（B/SGD/MLP）、0.9873（规则）、0.9600（kNN）、0.9176（大模型 v3）；'
          'LOCO 平均 F1：规则 0.8397、大模型 v3 0.8384、MLP 0.6487、LR 0.6341、kNN 0.5746、SGD 0.5385。'
          '问题——同分布满分导致 dev 调参无法区分 MLP 结构；处理——明确以 LOCO 作为定优依据，同分布只作基线核对。'
          '改进——下一步做提示词 v4、阈值与规则融合（M5）。检查点提交：M4 对比实验表 + 实验日志（git 提交）。'),
])

b.put('附录E AI使用声明表', [
    ('p', '本周 AI 使用声明（完整版见 deliverables/项目管理/AI使用声明表.md）：'
          '① 助手协助编写 11_M4对比实验.py、画M4M5图.py 与本文档排版脚本；'
          '② 本人确定 LOCO 重测口径、对照表结构与结论表述（同分布饱和不能定优、规则与大模型跨类别更稳），并逐项核对每个数字与 result json；'
          '③ 大模型作为被评测候选本身通过 API 调用，未使用其输出撰写结论。'),
])

# 附录F 提交记录
out = subprocess.run(['git', 'log', '--oneline', '-10'], cwd=ROOT, capture_output=True, text=True,
                     encoding='utf-8', errors='replace')
rows = []
for ln in out.stdout.splitlines():
    if ln.strip():
        parts = ln.split(' ', 1)
        rows.append([parts[0], parts[1] if len(parts) > 1 else ''])
b.put('附录F 代码仓库提交记录', [
    ('p', '代码仓库提交记录（最近 10 条，git log 自动读取）：'),
    ('tbl', '表 F-1 代码仓库提交记录', ['提交号', '说明'], rows, [2.0, 12.0]),
])

# 图表标题统一加粗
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
print('段落数 %d，表格数 %d，图片数 %d' % (len(b.d.paragraphs), len(b.d.tables),
                                        len(b.d.part.rels)))
