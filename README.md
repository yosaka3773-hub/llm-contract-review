# 大语言模型合同审核（机器学习实验 期末综合实践 · 第 6 题）

用大语言模型识别中文商务合同的**条款级风险**：输入合同文本，输出「条款编号 / 条款类型 / 是否风险 /
风险类型 / 风险等级 / 判定理由」。

- 数据：60 份仿真实中文合同、578 条条款、193 条风险条款（33.4%）
- 口径以 [`PROJECT_SPEC.md`](PROJECT_SPEC.md) 为准，代码里由 `src/config.py` 自动校验

## 目录结构

原则：**data 是输入，outputs 是可再生产物，deliverables 是要交的材料**，三者不混放。

```
contract_review/
├─ src/                          代码（按功能分 5 组，每个脚本可独立运行）
│   ├─ config.py                 统一口径：路径、种子、类别清单、规模校验
│   ├─ 一键复现.py               入口，按依赖顺序跑完全部
│   ├─ 01_数据集/                生成合同语料.py、清洗与切分校验.py、划分与口径统计.py
│   ├─ 02_数据分析/              探索性分析EDA.py
│   ├─ 03_可视化/                画技术路线图.py、画甘特图.py、画清洗对比图.py、画基线对比图.py、
│   │                            画M3训练曲线.py（第13周：损失/指标/提示词版本/成本 4 张图）
│   ├─ 04_文档/                  生成第11周文档.py、生成M1文档.py、生成M2文档.py、生成M3文档.py、导出PDF.py
│   └─ 05_模型/                  preprocess.py（统一预处理）、common_eval.py、00_特征工程消融.py、
│                                01_规则基线.py、02_TFIDF线性.py、03_检索式kNN.py、04_汇总对比.py、
│                                05_跨类别泛化.py、06_预实验选型.py、07_线性SGD迭代.py、
│                                08_MLP浅层网络.py、09_大模型提示词.py、10_汇总M3.py
├─ data/
│   ├─ raw/                      60 份合同原文 C001.txt ~ C060.txt
│   └─ processed/                contracts.jsonl、clauses.csv、train.csv、test.csv
├─ outputs/                      实验产物（可由脚本重新生成）
│   ├─ figures/                  23 张（EDA 8 + 路线图 + 甘特图 + 清洗 2 + 特征/基线 4 + 方法对比/混淆/LOCO + M3 训练曲线 4）
│   ├─ tables/                   结果表与统计（clean/eda/split/feature_stats、model_comparison、generalization）
│   ├─ predictions/              各方法的测试集预测
│   └─ RESULTS.md                实验结果汇总（报告数字的唯一来源）
├─ deliverables/                 交给课程的材料
│   ├─ 第11周-文献与技术路线/     docx + pdf
│   ├─ 第12周-M1-EDA/             docx + pdf + 数据字典 xlsx
│   ├─ 第12周-M2-数据清洗与基线/  docx（16 表 / 6 图）
│   ├─ 第13周-M3-模型设计与初步训练/ docx（25 表 / 4 图）
│   └─ 项目管理/                  里程碑达成表、AI 使用声明表
├─ assets/templates/             课程模板副本（W11 / M1 / M2 / M3，构建文档用，不是交付物）
├─ notebooks/                    项目全流程演示.ipynb（答辩用，已带输出）
├─ logs/实验日志.md               每日记录（日期/任务/结果/问题/改进）
├─ PROJECT_SPEC.md               唯一口径（数据 / 指标 / 方法 / 环境边界）
└─ requirements.txt
```

## 环境

- Windows 11；项目建立时环境为 Python 3.11.7（pandas 2.1.4 / numpy 1.26.4 / scikit-learn 1.9.1 /
  matplotlib 3.8.0 / seaborn 0.12.2 / jieba 0.42.1 / python-docx 1.2.0）
- 第 12 周 M2 实测环境：Python 3.12.10（pandas 3.0.6 / numpy 2.5.3 / scikit-learn 1.9.1 /
  scipy 1.18.1 / matplotlib 3.11.2），指标与 12-01 的记录逐位一致；该环境没有 jieba，
  所以特征用字符 n-gram（不依赖分词）
- 生成 docx 需要 python-docx；若当前解释器没装，`一键复现.py` 会跳过文档步骤并提示，
  可用装了 python-docx 的解释器单独跑 `src/04_文档/生成M1文档.py`、`生成M2文档.py`
- 绘图中文依赖 Microsoft YaHei（Windows 自带；其他平台会回退 SimHei）

## 复现

```bash
pip install -r requirements.txt
python src/一键复现.py          # 语料 → EDA → 划分统计 → M2 清洗 → 图 → 特征消融 → 基线 → 文档
# 模型实验（按顺序）
python src/05_模型/00_特征工程消融.py
python src/05_模型/01_规则基线.py && python src/05_模型/02_TFIDF线性.py && python src/05_模型/03_检索式kNN.py
python src/03_可视化/画清洗对比图.py && python src/03_可视化/画基线对比图.py
python src/05_模型/04_汇总对比.py && python src/05_模型/05_跨类别泛化.py
# 第 13 周（M3）：预实验选型 → 三个候选的初步训练 → 汇总 → 图
python src/05_模型/06_预实验选型.py
python src/05_模型/07_线性SGD迭代.py && python src/05_模型/08_MLP浅层网络.py
python src/05_模型/09_大模型提示词.py          # 需密钥，见下
python src/05_模型/10_汇总M3.py && python src/03_可视化/画M3训练曲线.py
python src/一键复现.py --check  # 只做口径校验，应输出 PASS
python src/04_文档/导出PDF.py   # 可选：需要本机装 Word
```

单独跑某一步：

```bash
python src/01_数据集/生成合同语料.py 60
python src/02_数据分析/探索性分析EDA.py
python src/01_数据集/划分与口径统计.py
python src/01_数据集/清洗与切分校验.py
python src/03_可视化/画技术路线图.py
```

## 复现性说明

- 随机种子固定（数据 20261116 / 划分 42）。实测：删净全部产物后重跑，`data/`、`out/*.json`、
  `out/figures/` 与仓库内版本**逐字节一致**；只有 docx 的元数据（生成时间）会变，正文不变。
- 文档模板随仓库提供（`assets/templates/`），不依赖仓库外的文件。
- PDF 导出是可选步骤，没装 Office 时跳过，不影响 Word 交付。
- **大模型方法（第 13 周起）需要 API 密钥**，二选一：设环境变量 `DEEPSEEK_API_KEY`，
  或在项目根目录建 `keys.local.json`（内容 `{"deepseek_api_key": "sk-..."}`，已被 `.gitignore` 忽略）。
  缺密钥时 `一键复现.py` 会跳过该步骤并提示，其余步骤照常；不会用假数据顶替。
  `09_大模型提示词.py --limit 6` 是探针模式，只跑 6 条检查接口与解析。

## 数据说明与已知限制

- 条款级字段：`doc_id、contract_type、clause_id、clause_no、heading、category、text、
  char_len、risk_level、risk_type、is_risk`
- 划分：训练 48 份 / 462 条（风险 154，33.33%），测试 12 份 / 116 条（风险 39，33.62%）
- **已知泄漏**：风险类型由条款类别唯一决定（生成规则所致）。建模输入只能是 `text`，
  禁止把 `category / heading / doc_id` 当特征，否则风险识别会"100% 正确"但毫无意义。
  详见 M1 报告 3.4 / 4.4 节。

## 文档

| 周次 | 文件 |
|---|---|
| 第 11 周 | `docs/计算机2641-261103670106-余林波-文献与技术路线.docx` / `.pdf` |
| 第 12 周（M1） | `deliverables/第12周-M1-EDA/计算机2641-261103670106-余林波-M1-EDA.docx` / `.pdf` |
| 第 12 周（M2） | `deliverables/第12周-M2-数据清洗与基线/计算机2641-261103670106-余林波-M2-数据清洗与基线复现.docx` |
| 第 13 周（M3） | `deliverables/第13周-M3-模型设计与初步训练/计算机2641-261103670106-余林波-M3-模型设计与初步训练.docx` |
