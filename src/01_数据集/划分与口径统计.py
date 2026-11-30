# -*- coding: utf-8 -*-
"""划分统计与若干交叉指标，供 M1 报告引用真实数字。

产出 out/split_stats.json
"""
import sys, os, json
import pandas as pd
from sklearn.model_selection import train_test_split

sys.stdout.reconfigure(encoding='utf-8')
HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))          # 项目根目录
sys.path.insert(0, os.path.join(ROOT, 'src'))          # 以便 import config
import config
PROC = os.path.join(ROOT, 'data', 'processed')
cl = pd.read_csv(os.path.join(PROC, 'clauses.csv'))
doc_ids = sorted(cl['doc_id'].unique())

# 按合同分层划分（分层依据：合同类型）
docs = cl.groupby('doc_id').agg(contract_type=('contract_type', 'first')).reset_index()
train_docs, test_docs = train_test_split(docs, test_size=0.2, random_state=42,
                                         stratify=docs['contract_type'])
tr = cl[cl['doc_id'].isin(train_docs['doc_id'])]
te = cl[cl['doc_id'].isin(test_docs['doc_id'])]

out = {
    'n_docs': int(len(docs)),
    'train_docs': int(len(train_docs)),
    'test_docs': int(len(test_docs)),
    'train_docs_by_type': train_docs['contract_type'].value_counts().to_dict(),
    'test_docs_by_type': test_docs['contract_type'].value_counts().to_dict(),
    'train_clauses': int(len(tr)),
    'test_clauses': int(len(te)),
    'train_risk': int(tr['is_risk'].sum()),
    'test_risk': int(te['is_risk'].sum()),
    'train_risk_ratio': round(float(tr['is_risk'].mean()), 4),
    'test_risk_ratio': round(float(te['is_risk'].mean()), 4),
    'char_len_risk_mean': round(float(cl.loc[cl['is_risk'] == 1, 'char_len'].mean()), 1),
    'char_len_normal_mean': round(float(cl.loc[cl['is_risk'] == 0, 'char_len'].mean()), 1),
    'risk_rate_by_category': (cl.groupby('category')['is_risk'].mean().round(3)).to_dict(),
    'risk_type_by_category_purity': None,
    'note': '本数据中风险类型由条款类别唯一决定（生成规则所致），建模时不得把真实类别作为输入',
}
# 类别 -> 风险类型的对应纯度
sub = cl[cl['is_risk'] == 1]
pairs = sub.groupby('category')['risk_type'].nunique()
out['risk_type_by_category_purity'] = int((pairs == 1).sum()) / len(pairs)

json.dump(out, open(os.path.join(config.TABLES, 'split_stats.json'), 'w', encoding='utf-8'),
          ensure_ascii=False, indent=1)
print(json.dumps(out, ensure_ascii=False, indent=1))
