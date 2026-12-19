# 大语言模型合同审核（机器学习实验 期末综合实践 · 第 6 题 B 类）

**代码仓库（GitHub，公开）**：https://github.com/yosaka3773-hub/llm-contract-review （main 分支，26 次有意义提交，覆盖 M1—M7）

用大语言模型识别中文商务合同的**条款级风险**：输入合同文本，输出「条款编号 / 条款类型 / 是否风险 /
风险类型 / 风险等级 / 判定理由」。

- 数据：60 份仿真中文合同、578 条条款、193 条风险条款（33.4%）；去重后训练 426 条 / 测试 116 条
- 口径以 [`PROJECT_SPEC.md`](PROJECT_SPEC.md) 为准，代码里由 `src/config.py` 自动校验（`python src/一键复现.py --check` 输出 PASS）
- 结果汇总见 [`outputs/RESULTS.md`](outputs/RESULTS.md)（报告 / PPT / 文档数字的唯一来源）

## 目录结构

原则：**data 是输入，outputs 是可再生产物，deliverables 是要交的材料**，三者不混放。

```
contract_review/
├─ src/                          代码（按功能分 5 组，每个脚本可独立运行，核心函数有 docstring）
│   ├─ config.py                 统一口径：路径、种子、类别清单、规模校验
│   ├─ 一键复现.py               入口，按依赖顺序跑完全部
│   ├─ 01_数据集/                生成合同语料.py、清洗与切分校验.py、划分与口径统计.py
│   ├─ 02_数据分析/              探索性分析EDA.py
│   ├─ 03_可视化/                画技术路线图.py、画甘特图.py、画清洗对比图.py、画基线对比图.py、
│   │                            画M3训练曲线.py（第13周）、画M4M5图.py（第14周：对比/热力图/调参/优化/阈值/归因 6 张）
│   ├─ 04_文档/                  生成第11周文档.py、生成M1~M6文档.py、生成报告.py、生成M7材料.py、
│   │                            生成答辩PPT.py、导出PDF.py、导出数据字典.py、docx_helper.py
│   └─ 05_模型/                  preprocess.py（统一预处理入口）、common_eval.py（统一评测）、
│                                00_特征工程消融.py、01_规则基线.py、02_TFIDF线性.py、03_检索式kNN.py、
│                                04_汇总对比.py、05_跨类别泛化.py（LOCO 基线）、06_预实验选型.py、
│                                07_线性SGD迭代.py、08_MLP浅层网络.py、09_大模型提示词.py、
│                                10_汇总M3.py、11_M4对比实验.py（六方法 + LOCO 重测 + 调参）、
│                                12_M5优化实验.py（提示词 v4/阈值/融合/数值审计/效率/失败归因）
├─ data/
│   ├─ raw/                      60 份合同原文 C001.txt ~ C060.txt
│   └─ processed/                contracts.jsonl、clauses.csv（578 条）、train.csv（426）、test.csv（116）
├─ outputs/                      实验产物（可由脚本重新生成）
│   ├─ figures/                  29 张（EDA 8 + 路线图/甘特图 + 清洗/基线/特征 6 + M3 训练与成本 4 + M4 3 + M5 3）
│   ├─ tables/                   结果表与统计（clean/eda/split/feature、model_comparison、generalization、
│   │                            result_m3_*、m3_*、m4_*、loco_m3、result_m5_llm_v4、m5_*）
│   ├─ predictions/              各方法测试集预测与逐条明细（含 LOCO 与大模型 v4）
│   └─ RESULTS.md                实验结果汇总（报告数字的唯一来源，含 M4/M5 章节）
├─ deliverables/                 交给课程的材料
│   ├─ 第11周-文献与技术路线/     docx + pdf
│   ├─ 第12周-M1-EDA/             docx + pdf + 数据字典 xlsx
│   ├─ 第12周-M2-数据清洗与基线/  docx + pdf（16 表 / 6 图）
│   ├─ 第13周-M3-模型设计与初步训练/ docx + pdf（27 表 / 4 图）
│   ├─ 第14周-M4-对比实验/        docx + pdf（10 表 / 4 图）
│   ├─ 第14周-M5-优化与失败归因/  docx + pdf（9 表 / 6 图）
│   ├─ 第15周-M6-可视化与英文写作/ M6 文档 + 报告初稿（docx + pdf）
│   ├─ 第16周-M7-最终材料与答辩/  最终报告 Word+PDF、答辩 PPT 10 页、试讲与问答要点、
│   │                            七项材料压缩包（计算机2641-261103670106-余林波-大语言模型合同审核.zip）
│   └─ 项目管理/                  里程碑达成表（M1—M7 100%）、AI 使用声明表（15 条）
├─ assets/templates/             课程模板副本（W11 / M1~M6 / 报告模板，构建文档用，不是交付物）
├─ notebooks/                    项目全流程演示.ipynb（答辩用，已带输出）
├─ logs/实验日志.md               每日记录（2026-11-30 ~ 12-19，覆盖第 10—16 周检查点）
├─ PROJECT_SPEC.md               唯一口径（数据 / 指标 / 方法 / 环境边界）
├─ requirements.txt
└─ .gitignore                    忽略 __pycache__、*.pyc、.venv、~$*、keys.local.json
```

## 环境

- Windows 11；实测环境：Python 3.12.10（pandas 3.0.6 / numpy 2.5.3 / scikit-learn 1.9.1 /
  scipy 1.18.1 / matplotlib 3.11.2），指标与 12-01 的 Python 3.11.7 记录逐位一致；特征用字符 n-gram（不依赖分词）
- 生成 docx 需要 python-docx 1.2.0，生成 PPT 需要 python-pptx 1.0.2，导出 PDF 需要本机 Microsoft Word（pywin32）；
  若当前解释器没装 python-docx，`一键复现.py` 会跳过文档步骤并提示，可用装了 python-docx 的解释器单独跑
- 绘图中文依赖 Microsoft YaHei（Windows 自带；其他平台会回退 SimHei）
- 本项目**无 GPU 依赖**，全部本地模型 CPU 运行（显存 0 MB）；大模型候选通过 DeepSeek API 调用

## 复现

```bash
pip install -r requirements.txt
python src/一键复现.py --check    # 口径校验：应输出 PASS（60/578/193）
python src/一键复现.py            # 语料 → EDA → 划分 → 清洗 → 特征消融 → 基线 → M3 → M4 → M5 → 图 → 文档
python src/04_文档/导出PDF.py     # 可选：需本机装 Word（同时用于最终报告更新目录域后的 PDF）
```

单独跑某一步（按顺序）：

```bash
python src/01_数据集/生成合同语料.py 60
python src/02_数据分析/探索性分析EDA.py
python src/01_数据集/划分与口径统计.py
python src/01_数据集/清洗与切分校验.py
python src/05_模型/00_特征工程消融.py
python src/05_模型/01_规则基线.py && python src/05_模型/02_TFIDF线性.py && python src/05_模型/03_检索式kNN.py
python src/05_模型/04_汇总对比.py && python src/05_模型/05_跨类别泛化.py
python src/05_模型/06_预实验选型.py
python src/05_模型/07_线性SGD迭代.py && python src/05_模型/08_MLP浅层网络.py
python src/05_模型/09_大模型提示词.py          # 需密钥（见下）
python src/05_模型/10_汇总M3.py
python src/05_模型/11_M4对比实验.py            # 含大模型 LOCO，约 3.8 分钟；--no-llm 可跳过 LLM
python src/05_模型/12_M5优化实验.py            # 提示词 v4、阈值、融合、数值审计、失败归因，约 3.7 分钟
python src/03_可视化/画M3训练曲线.py && python src/03_可视化/画M4M5图.py
# 文档（需 python-docx / python-pptx）
python src/04_文档/生成M4文档.py
python src/04_文档/生成M5文档.py
python src/04_文档/生成M6文档.py
python src/04_文档/生成报告.py                  # 生成 M6 报告初稿
python src/04_文档/生成答辩PPT.py
```

## 复现性说明

- 随机种子固定（数据 20261116 / 划分与模型 42）；大模型 temperature=0，4 路并发，temperature 0 保证输出确定
- 数据/图表实测：删净全部产物后重跑，`data/`、`outputs/tables/*.json`、`outputs/figures/` 与仓库内版本**逐字节一致**；
  只有 docx 的元数据（生成时间）会变，正文不变
- 文档模板随仓库提供（`assets/templates/`），不依赖仓库外的文件
- **大模型方法需要 API 密钥**，二选一：设环境变量 `DEEPSEEK_API_KEY`，或在项目根目录建 `keys.local.json`
  （内容 `{"deepseek_api_key": "sk-..."}`，已被 `.gitignore` 忽略，**不入库**）。缺密钥时 `一键复现.py` 会跳过相关步骤并提示，
  不会用假数据顶替。`09_大模型提示词.py --limit 6` 是探针模式，只跑 6 条检查接口与解析

## 数据说明与已知限制

- 条款级字段：`doc_id、contract_type、clause_id、clause_no、heading、category、text、char_len、risk_level、risk_type、is_risk`
- 语料 60 份 / 578 条 / 风险 193 条（33.4%）；重复 61 条（10.6%，唯一文本 517 条）；
  按合同分层 8:2，只在训练集去重：训练 48 份 / **426 条**（风险 144，33.80%）、测试 12 份 / **116 条**（风险 39，33.62%）
- **已知泄漏**：风险类型由条款类别唯一决定（纯度 100%）。建模输入只能是 `text`，禁止把 `category / heading / doc_id / clause_no`
  当特征；见 M1 报告 3.4 / 4.4 节与 `config.FEATURE_FIELD = 'text'`
- **已知缺陷**：数值一致性（9 条金额大小写不一致 + 7 条三档付款比例合计≠100%，标签均未覆盖）作为独立审计项报告（M5），
  不并入 is_risk 口径；见 `outputs/tables/m5_numeric_audit.json`
- **结论边界**：同分布测试集 F1 饱和（0.9176~1.0000），不能据此定优；LOCO 跨类别为规则 0.8397 ≈ 大模型 v3 0.8384 >
  MLP 0.6487 > LR 0.6341 > kNN 0.5746 > SGD 0.5385；规则+大模型融合 LOCO 0.9266；详见 M4/M5 报告与 RESULTS.md

## 文档

| 周次 | 里程碑 | 文件 |
|---|---|---|
| 第 11 周 | — | `deliverables/第11周-文献与技术路线/计算机2641-261103670106-余林波-文献与技术路线.docx` / `.pdf` |
| 第 12 周 | M1 | `deliverables/第12周-M1-EDA/…-M1-EDA.docx` / `.pdf` + `…-M1-数据字典.xlsx` |
| 第 12 周 | M2 | `deliverables/第12周-M2-数据清洗与基线/…-M2-数据清洗与基线复现.docx` / `.pdf` |
| 第 13 周 | M3 | `deliverables/第13周-M3-模型设计与初步训练/…-M3-模型设计与初步训练.docx` / `.pdf` |
| 第 14 周 | M4 | `deliverables/第14周-M4-对比实验/…-M4-对比实验.docx` / `.pdf` |
| 第 14 周 | M5 | `deliverables/第14周-M5-优化与失败归因/…-M5-优化与失败归因.docx` / `.pdf` |
| 第 15 周 | M6 | `deliverables/第15周-M6-可视化与英文写作/…-M6-可视化与英文写作.docx` + `…-综合实践项目报告-初稿.docx` / `.pdf` |
| 第 16 周 | M7 | `deliverables/第16周-M7-最终材料与答辩/…-综合实践项目报告.docx` / `.pdf`、`…-答辩PPT.pptx`、`…-试讲与问答要点.docx`、七项材料 zip |

## 仓库提交要求自查

- 代码按功能分 5 组、核心函数有 docstring 与输入输出说明、路径统一走 `src/config.py`、无绝对路径硬编码
- 提交记录覆盖第 10—16 周（M1—M7），25+ 次有意义提交（`git log --oneline` 可核对）
- 参考教材/开源代码已在报告与提交说明中标注来源与修改点（scikit-learn 官方文档示例、RAG 与少样本提示论文）
- 密钥不入库；`git grep` 不含 `sk-` 明文
