# 大语言模型合同审核（机器学习实验 期末综合实践 · 第 6 题）

## 目录结构
```
contract_review/
├─ src/
│   ├─ gen_contracts.py   生成 60 份仿真实中文合同（固定随机种子，可复现）
│   ├─ eda.py             数据探索性分析，输出 8 张图与统计 json
│   ├─ split_stats.py     按合同分层划分训练/测试集，输出划分与交叉统计
│   ├─ draw_roadmap.py    绘制技术路线图（M1—M7）
│   ├─ build_w11.py       生成第 11 周文献与技术路线文档
│   └─ build_m1.py        生成第 12 周 M1-EDA 文档
├─ data/raw/              合同原文 C001.txt ~ C060.txt
├─ data/processed/        contracts.jsonl（结构化）、clauses.csv（条款级平表）
├─ out/figures/           EDA 图表 + 技术路线图
├─ out/*.json             eda_stats.json、split_stats.json
└─ docs/                  Word/PDF 交付文档
```

## 环境
- Windows 11，Python 3.11.7
- pandas 2.1.4、numpy 1.26.4、matplotlib 3.8.0、seaborn 0.12.2、scikit-learn 1.9.1
- 中文绘图字体：Microsoft YaHei（Windows 自带）

## 复现步骤

一条命令跑完全部（推荐）：

```bash
pip install -r requirements.txt
python reproduce.py        # 生成语料 → EDA 图 → 划分统计 → 路线图 → 两份文档
python src/export_pdf.py   # 可选：导出 PDF（需要本机装 Word）
python reproduce.py --check   # 校验数据规模是否符合口径（应输出 PASS）
```

分步等价于：
```bash
python src/gen_contracts.py 60   # 1. 生成语料（约 1 秒）
python src/eda.py                # 2. EDA 与 8 张图
python src/split_stats.py        # 3. 划分与交叉统计
python src/draw_roadmap.py       # 4. 技术路线图
python src/build_w11.py          # 5. 第 11 周文档（模板在 docs/templates/）
python src/build_m1.py           # 6. M1-EDA 文档
```

**复现性说明**
- 随机种子固定（20261116 / 划分 42），重跑后 `data/`、`out/*.json`、`out/figures/` 与仓库内版本逐字节一致；
  只有 docx 的元数据（生成时间）会变，正文内容不变。
- 文档模板已随仓库提供（`docs/templates/`），不需要额外的本地文件。
- Word 导出 PDF 是可选步骤，缺 Office 时跳过，不影响交付物。
- 口径以 `PROJECT_SPEC.md` 为准，`src/config.py` 可自动校验。

## 数据说明
- 60 份合同、578 条条款，其中风险条款 193 条（33.4%）
- 条款级字段：doc_id、contract_type、clause_id、clause_no、heading、category、text、
  char_len、risk_level、risk_type、is_risk
- **已知限制**：风险类型由条款类别唯一决定（生成规则所致），建模时不得把 category 作为特征，
  否则等于标签泄漏；详见 docs 中 M1 报告 3.4 / 4.4 节
