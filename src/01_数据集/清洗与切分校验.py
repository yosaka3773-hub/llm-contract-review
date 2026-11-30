# -*- coding: utf-8 -*-
"""M2 数据清洗与切分校验：把 clauses.csv 加工成可直接训练的 train/test。

对应第 11 周 4.2 节承诺的五步：
  ① 切分校验：从 data/raw/*.txt 重新按"第X条"切分，与 clauses.csv 的条数逐份比对
  ② 过滤残片：条款字数 < 20 的删除（多为落款/日期）
  ③ 标签规范化：正常条款的 risk_type 由空值置为"无"
  ④ 去重：训练集内按 text 去重（测试集保留重复，模拟真实合同的格式条款重复）
  ⑤ 划分：按合同 8:2 分层（stratify=contract_type, random_state=42）

产出：
  data/processed/train.csv、test.csv
  out/clean_stats.json（各步骤前后条数，供报告引用）
"""
import os, re, sys, json
import pandas as pd
from sklearn.model_selection import train_test_split

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

OUT = config.TABLES
RAW = config.DATA_RAW
PROC = config.DATA_PROC

stats = {}

# ---------- ① 切分校验 ----------
print('[1] 切分校验（raw txt vs clauses.csv）')
CLAUSE_HEAD = re.compile(r'^第[一二三四五六七八九十]+条\s')
mismatch = []
for f in sorted(os.listdir(RAW)):
    if not f.endswith('.txt'):
        continue
    doc_id = f[:-4]
    lines = open(os.path.join(RAW, f), encoding='utf-8').read().split('\n')
    n_raw = sum(1 for ln in lines if CLAUSE_HEAD.match(ln.strip()))
    n_csv = int((pd.read_csv(config.CLAUSES_CSV)['doc_id'] == doc_id).sum()) if False else None
    mismatch.append((doc_id, n_raw, n_csv))

df = pd.read_csv(config.CLAUSES_CSV)
cnt = df['doc_id'].value_counts().to_dict()
bad = []
for doc_id, n_raw, _ in mismatch:
    if n_raw != cnt.get(doc_id, 0):
        bad.append((doc_id, n_raw, cnt.get(doc_id, 0)))
stats['split_check'] = {'documents': len(mismatch), 'mismatch': bad,
                        'note': '按"第X条"正则切分的条数与 clauses.csv 逐份一致' if not bad else '存在不一致'}
print('    文档数 %d，切分不一致 %d 份' % (len(mismatch), len(bad)))
if bad:
    print('    明细:', bad[:5])

# ---------- ② 过滤残片 ----------
n0 = len(df)
df = df[df['char_len'] >= 20].copy()
stats['filter_short'] = {'before': n0, 'after': len(df), 'removed': n0 - len(df)}
print('[2] 过滤 <20 字残片：%d → %d（删 %d）' % (n0, len(df), n0 - len(df)))

# ---------- ③ 标签规范化 ----------
df['risk_type'] = df['risk_type'].fillna('无')
df['risk_type'] = df['risk_type'].replace('', '无')
stats['label_norm'] = {
    'risk_type_none': int((df['risk_type'] == '无').sum()),
    'risk_type_classes': sorted(df['risk_type'].unique().tolist()),
}
print('[3] risk_type 规范化为"无"：%d 条' % stats['label_norm']['risk_type_none'])

# ---------- ⑤ 先划分（去重只在训练集做） ----------
print('[4] 按合同 8:2 分层划分')
docs = df.groupby('doc_id').agg(contract_type=('contract_type', 'first')).reset_index()
train_docs, test_docs = train_test_split(
    docs, test_size=config.TEST_SIZE, random_state=config.SPLIT_SEED,
    stratify=docs['contract_type'])
train = df[df['doc_id'].isin(train_docs['doc_id'])].copy()
test = df[df['doc_id'].isin(test_docs['doc_id'])].copy()

# ---------- ④ 训练集去重 ----------
n_before = len(train)
train = train.drop_duplicates(subset=['text'], keep='first').copy()
stats['dedup'] = {'train_before': n_before, 'train_after': len(train),
                  'removed': n_before - len(train)}
print('[5] 训练集去重：%d → %d（删 %d）' % (n_before, len(train), n_before - len(train)))

# ---------- 汇总 ----------
stats['split'] = {
    'train_docs': int(train['doc_id'].nunique()), 'test_docs': int(test['doc_id'].nunique()),
    'train_clauses': int(len(train)), 'test_clauses': int(len(test)),
    'train_risk': int(train['is_risk'].sum()), 'test_risk': int(test['is_risk'].sum()),
    'train_risk_ratio': round(float(train['is_risk'].mean()), 4),
    'test_risk_ratio': round(float(test['is_risk'].mean()), 4),
    'train_category_dist': train['category'].value_counts().to_dict(),
    'test_category_dist': test['category'].value_counts().to_dict(),
}
train.to_csv(os.path.join(PROC, 'train.csv'), index=False, encoding='utf-8-sig')
test.to_csv(os.path.join(PROC, 'test.csv'), index=False, encoding='utf-8-sig')
json.dump(stats, open(os.path.join(OUT, 'clean_stats.json'), 'w', encoding='utf-8'),
          ensure_ascii=False, indent=1)

print('\n--- 汇总 ---')
print('训练：%d 份合同 / %d 条（风险 %d，%.2f%%）'
      % (stats['split']['train_docs'], len(train), stats['split']['train_risk'],
         stats['split']['train_risk_ratio'] * 100))
print('测试：%d 份合同 / %d 条（风险 %d，%.2f%%）'
      % (stats['split']['test_docs'], len(test), stats['split']['test_risk'],
         stats['split']['test_risk_ratio'] * 100))
print('已保存 data/processed/train.csv、test.csv 与 outputs/tables/clean_stats.json')
