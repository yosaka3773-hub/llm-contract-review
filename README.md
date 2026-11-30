# 大语言模型合同审核（机器学习实验 期末综合实践 · 第 6 题）

用大语言模型识别中文商务合同的**条款级风险**：输入合同文本，输出「条款编号 / 条款类型 / 是否风险 /
风险类型 / 风险等级 / 判定理由」。

- 数据：60 份仿真实中文合同、578 条条款、193 条风险条款（33.4%）
- 口径以 [`PROJECT_SPEC.md`](PROJECT_SPEC.md) 为准，代码里由 `src/config.py` 自动校验

## 目录结构

代码按"做什么"分组，每个脚本都能单独运行：

```
contract_review/
├─ src/
│   ├─ config.py                 统一口径：路径、种子、类别清单、规模校验
│   ├─ 一键复现.py                按依赖顺序跑完全部脚本
│   ├─ 01_数据集/
│   │   ├─ 生成合同语料.py         生成 60 份合同与条款级标注（种子 20261116）
│   │   └─ 划分与口径统计.py       按合同 8:2 分层划分 + 交叉指标
│   ├─ 02_数据分析/
│   │   ├─ 探索性分析EDA.py        EDA 统计与 8 张图 → out/eda_stats.json
│   │   └─ 项目全流程演示.ipynb    Notebook 分步演示（答辩用，已带输出）
│   ├─ 03_可视化/
│   │   ├─ 画技术路线图.py         生成图4-1（含 M1—M7 里程碑）
│   │   └─ 画甘特图.py             甘特图（计划 vs 实际）
│   ├─ 04_文档/
│   │   ├─ 生成第11周文档.py       填模板 → 文献与技术路线.docx
│   │   ├─ 生成M1文档.py           填模板 → M1-EDA.docx
│   │   └─ 导出PDF.py              可选：调 Word 导出 PDF
│   └─ 05_模型/
│       ├─ common_eval.py         评测公共函数（同一测试集、同一指标）
│       ├─ 01_规则基线.py          A：正则 + 关键词 + 规则表
│       ├─ 02_TFIDF线性.py         B：TF-IDF(char n-gram) + 逻辑回归 / 线性 SVM
│       ├─ 03_检索式kNN.py         C1：TF-IDF 余弦 + k 近邻投票
│       ├─ 04_汇总对比.py          对比表 + 指标柱状图 + 混淆矩阵
│       └─ 05_跨类别泛化.py        留一类别交叉验证（LOCO）
├─ data/raw/                     60 份合同原文 C001.txt ~ C060.txt
├─ data/processed/               contracts.jsonl、clauses.csv
├─ out/figures/                  EDA 图 8 张 + 技术路线图
├─ out/*.json                    eda_stats.json、split_stats.json
├─ docs/                         交付文档（docx + pdf）与 templates/ 模板
├─ docs/项目管理/                 甘特图、里程碑达成表、AI 使用声明表
├─ logs/实验日志.md               每日记录（日期/任务/结果/问题/改进）
├─ out/RESULTS.md                实验结果汇总（所有报告数字的来源）
├─ PROJECT_SPEC.md               唯一口径（数据 / 指标 / 方法 / 环境边界）
└─ requirements.txt
```

## 环境

- Windows 11，Python 3.11.7（Anaconda）
- pandas 2.1.4、numpy 1.26.4、scikit-learn 1.9.1、matplotlib 3.8.0、seaborn 0.12.2、
  jieba 0.42.1、python-docx 1.2.0、jupyter/nbformat（跑 notebook 用）
- 绘图中文依赖 Microsoft YaHei（Windows 自带；其他平台会回退 SimHei）

## 复现

```bash
pip install -r requirements.txt
python src/一键复现.py          # 语料 → EDA 图 → 划分统计 → 路线图 → 两份文档
# 模型实验（按顺序）
python src/05_模型/01_规则基线.py && python src/05_模型/02_TFIDF线性.py && python src/05_模型/03_检索式kNN.py
python src/05_模型/04_汇总对比.py && python src/05_模型/05_跨类别泛化.py
python src/一键复现.py --check  # 只做口径校验，应输出 PASS
python src/04_文档/导出PDF.py   # 可选：需要本机装 Word
```

单独跑某一步：

```bash
python src/01_数据集/生成合同语料.py 60
python src/02_数据分析/探索性分析EDA.py
python src/01_数据集/划分与口径统计.py
python src/03_可视化/画技术路线图.py
python src/04_文档/生成第11周文档.py
python src/04_文档/生成M1文档.py
```

## 复现性说明

- 随机种子固定（数据 20261116 / 划分 42）。实测：删净全部产物后重跑，`data/`、`out/*.json`、
  `out/figures/` 与仓库内版本**逐字节一致**；只有 docx 的元数据（生成时间）会变，正文不变。
- 文档模板随仓库提供（`docs/templates/`），不依赖仓库外的文件。
- PDF 导出是可选步骤，没装 Office 时跳过，不影响 Word 交付。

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
| 第 12 周（M1） | `docs/计算机2641-261103670106-余林波-M1-EDA.docx` / `.pdf` |
