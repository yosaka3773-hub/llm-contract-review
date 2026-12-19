# 项目规范（Single Source of Truth）

> 本文件是所有周次文档、代码、答辩材料的**唯一口径**。任何数字以这里和 `out/*.json` 为准；
> 若某份文档与这里不一致，改文档，不改这里。

## 0. 基本信息

| 项 | 值 |
|---|---|
| 课程 | 机器学习实验（2026—2027 第一学期） |
| 选题 | 6 号 · 大语言模型合同审核（B 类） |
| 专业班级 / 学号 / 姓名 | 计算机2641 / 261103670106 / 余林波 |
| 指导教师 | 张鹏鹏（讲师） |
| 项目起止 | 2026-11-16 ～ 2027-01-01 |
| 项目目录 | `E:\机器学习\期末大作业\contract_review` |

## 1. 数据口径（锁定）

- 语料：`data/processed/clauses.csv`（条款级）、`contracts.jsonl`（结构化）
- 生成方式：`src/gen_contracts.py`，命令 `python src/gen_contracts.py 60`
- **随机种子：20261116**（改种子 = 换数据，必须重跑全部下游）
- 规模：**60 份合同 / 578 条条款 / 193 条风险条款（33.4%）**
- 风险等级：无 385、中 141、高 52
- 重复条款：61 条（10.55%，统一写作 **10.6%**），唯一文本 517 条
- 合同类型：服务 16、工程 14、保密 11、采购 10、租赁 9
- 划分：**按合同分层（依据 contract_type），random_state=42，test_size=0.2**
  - 训练：48 份 / 462 条（风险 154，33.33%）
  - 测试：12 份 / 116 条（风险 39，33.62%）

> ⚠️ 已知缺陷（2026-12-13 第 13 周发现，未修）：生成脚本对"大写金额 / ￥数字"与"三档付款比例"
> 分别独立抽样，导致 **9 条金额句大小写不一致、7 条支付比例合计 ≠ 100%**，而风险标签只看是否命中风险模板，
> 不覆盖"数值自洽"这一维度。决定：**不改数据**（改了要重跑全链），第 14 周用"数值一致性规则"单独处理。
> 该记录只留在本文件作为内部口径，**不写进已提交的 M3 报告与实验日志**（按提交口径处理）。
> 统计见 `outputs/tables/m3_summary.json` 的 `label_noise` 字段。
>
> ⚠️ 已知泄漏：`risk_type` 由 `category` 唯一决定（纯度 100%）。
> **建模输入只能是 `text`**，禁止把 `category`、`heading`、`doc_id`、`clause_no` 作为特征。

## 2. 任务定义（不变）

- T1 条款类型分类：10 类（标的与范围、价款与支付、交付与验收、质量与保证、违约责任、
  保密条款、知识产权、争议解决、合同变更与解除、其他约定）
- T2 风险识别：二分类（is_risk）+ 风险类型 10 类 + 风险等级 3 档（无/中/高）

## 3. 方法清单（本机可运行优先）

| 编号 | 方法 | 依赖 | 状态 |
|---|---|---|---|
| A | 规则基线（正则 + 关键词 + 规则表） | 纯 Python | 第 12 周已作为 M2 基线复现 |
| B | TF-IDF + 逻辑回归 / 线性 SVM | scikit-learn | 第 12 周已作为 M2 基线复现 |
| C1 | 检索式审核（TF-IDF 余弦 + k 近邻投票，RAG 的检索环节） | scikit-learn | 已实现，第 13 周纳入对比 |
| C2 | 大模型提示词（含检索上下文） | DeepSeek OpenAI 兼容 API（第 13 周已打通） | **已启用**：`src/05_模型/09_大模型提示词.py`，提示词迭代 v1→v3，结果见 M3 报告 |

> 方法数保证 ≥ 3（A、B、C1）；第 13 周（M3）在此之上确定三个候选：
> **M3-1 SGD 线性（B 的迭代实现）、M3-2 MLP 浅层网络（非线性扩展）、M3-3 大模型提示词（C2 落地）**，
> 与 M2 共用同一数据划分、同一 `preprocess.py`、同一 `common_eval.py` 指标。
>
> C2 的密钥不进仓库：环境变量 `DEEPSEEK_API_KEY` 或 `keys.local.json`（`.gitignore` 已忽略）。
> 缺密钥时脚本直接报错退出，**不允许用编造结果顶替**。

## 4. 指标定义（统一）

- T1：macro-F1、weighted-F1、混淆矩阵
- T2：Precision / Recall / F1（正类 = 风险）、AUC（二分类）
- 风险等级：RLA（高判成中、中判成无分别统计，参照 DRNS-Review）
- 拒答率（仅 C2 适用）：输出"未发现风险"的比例
- **所有指标必须在同一测试集（12 份 / 116 条）上计算**，训练集用于 5 折交叉验证

## 5. 目录结构（代码分组 + 产物分层）

```
src/          代码：config.py、一键复现.py、01_数据集/、02_数据分析/、03_可视化/、04_文档/、05_模型/
              其中 05_模型/preprocess.py 是**统一预处理入口**（第 12—14 周共用，禁止各写一套向量化）
data/         输入：raw/（合同原文）、processed/（jsonl、clauses.csv、train.csv、test.csv）
outputs/      产物：figures/、tables/、predictions/、RESULTS.md
deliverables/ 交付：第11周-文献与技术路线/、第12周-M1-EDA/、第12周-M2-数据清洗与基线/、项目管理/
assets/       素材：templates/（课程模板副本，构建文档用）
notebooks/    演示：项目全流程演示.ipynb
logs/         过程：实验日志.md
```

约定：
1. 新脚本放进对应功能文件夹；文件名用"动作 + 对象"（如 `生成合同语料.py`）。
2. 路径一律走 `src/config.py` 的常量，脚本里不出现 `E:\...` 或手拼的 `out/`、`docs/`。
3. 加新步骤时同步更新 `一键复现.py` 的 STEPS 与 README。
4. outputs/ 里的东西都可以删了重跑；deliverables/ 里的是要交的，删了要重新生成；
   assets/ 是外部素材副本（课程模板），不是项目产物。

## 6. 已交付物

| 里程碑 | 交付物 | 位置 |
|---|---|---|
| W11 | 文献与技术路线 | `deliverables/第11周-文献与技术路线/`（docx + pdf） |
| M1 | EDA 报告 + 数据字典 | `deliverables/第12周-M1-EDA/`（docx + pdf + 数据字典 xlsx） |
| M2 | 数据清洗与基线复现报告 | `deliverables/第12周-M2-数据清洗与基线/`（docx，16 表 / 6 图） |
| M3 | 模型设计与初步训练报告 + 配置表 + 训练记录 | `deliverables/第13周-M3-模型设计与初步训练/`（docx，27 表 / 4 图） |
| M4 | 对比实验报告（六方法同分布 + LOCO + 调参） | `deliverables/第14周-M4-对比实验/`（docx，10 表 / 4 图） |
| M5 | 优化与失败归因记录 | `deliverables/第14周-M5-优化与失败归因/`（docx，9 表 / 6 图） |
| M6 | 可视化与英文写作 + 报告初稿 | `deliverables/第15周-M6-可视化与英文写作/`（M6 docx + 报告初稿 docx） |
| M7 | 最终材料 + 答辩 PPT | `deliverables/第16周-M7-最终材料与答辩/`（最终报告 docx+pdf、PPT、七项材料 zip） |
| — | 图 23 张（M3 新增 fig_m3_loss / metric_epoch / prompt / cost） | `outputs/figures/` |
| — | 统计与结果 | `outputs/tables/`（clean/eda/split/feature/result/model_comparison/generalization、m3_prescreen、result_m3_sgd/mlp/llm、m3_history_*、m3_comparison、m3_summary） |

## 7. 一致性规则（每次改东西前过一遍）

1. 数字只能来自 `out/*.json` 或脚本输出，不许手抄记忆里的值。
2. 改数据（种子、份数、句库）→ 必须按顺序重跑：`生成合同语料 → 探索性分析EDA → 划分与口径统计 →
   清洗与切分校验 → 00_特征工程消融 → 01/02/03 模型 → 06~10 M3 模型与汇总 → 画图 → 生成M1/M2/M3文档`，
   并检查所有文档中的 578 / 193 / 33.4% / 61 / 10.6% / 517 / 426 / 116 是否同步。
3. 改方法或指标 → 先改本文件，再改文档，最后改代码。
4. 文档里不写"无法复现"的数字（如"约 30%"），要么精确、要么写范围。

## 8. 本机环境边界

- 项目建立时（requirements.txt）：Python 3.11.7、pandas 2.1.4、numpy 1.26.4、scikit-learn 1.9.1、
  matplotlib 3.8.0、seaborn 0.12.2、jieba 0.42.1、python-docx 1.2.0
- 第 12 周 M2 实测环境（2026-12-06，结果写入 `result_*.json` 的 `env` 字段）：
  Python 3.12.10、pandas 3.0.6、numpy 2.5.3、scikit-learn 1.9.1、scipy 1.18.1、matplotlib 3.11.2；
  **该环境未安装 jieba 与 python-docx**——因此特征方案用字符 n-gram（不依赖分词），
  文档生成另用装了 python-docx 的解释器（Python 3.14），两者互不影响。
- 不可用（且**不主动安装**）：torch、transformers、openai、sentence-transformers、ollama
- 第 13 周新增通路：**DeepSeek API**（`https://api.deepseek.com/chat/completions`，模型 `deepseek-chat`，
  接口自报 `deepseek-flash`）。用标准库 `urllib` 直接调，没有为此安装任何包；
  密钥只从环境变量或 `keys.local.json` 读取，不进 git。本机仍无 GPU 依赖，三个候选全部 CPU 跑完。
- 硬件：14 核 / 16 GB / RTX 4060 Laptop 8 GB（本项目用不到 GPU）
- 原则：**实验必须在本机现有依赖内跑通**；需要新依赖时先评估是否会影响用户已有环境
  （protobuf / numpy 这类承重墙尤其小心），能不用就不用。
