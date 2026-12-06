# -*- coding: utf-8 -*-
"""M2 数据清洗与切分校验：把 clauses.csv 加工成可直接训练的 train.csv / test.csv。

清洗流程（与 M1 报告 3.5 节的"初步清洗建议"逐条对应）：
  ① 结构校验：缺失值、空字符串、code 型字段合法性
  ② 切分校验：从 data/raw/*.txt 重新按"第X条"切分，与 clauses.csv 逐份比对条数
  ③ 无效样本：过滤条款字数 < 20 的残片（落款、日期行），并检查空文本/无中文字符
  ④ 标签规范化：正常条款的 risk_type 由空值置为"无"（业务含义，不是缺失）
  ⑤ 先划分：按合同 8:2 分层（stratify=contract_type, random_state=42）
  ⑥ 再去重：只对训练集按 text 去重（测试集保留重复，模拟真实合同的格式条款重复）

设计原则：
  - 不修改 data/processed/clauses.csv（原始数据只读），清洗结果只作用于 train/test；
  - 每步记录"处理前 → 处理后"的条数，写入 outputs/tables/clean_stats.json，文档里的数字全部来自这里；
  - 删除样本必须有依据（阈值 + 实测条数），能保留就保留。

函数一览（输入 → 输出）：
    load_clauses()                 → DataFrame
    check_structure(df)            → dict（缺失/空值/字段合法性）
    check_split(df)                → dict（raw txt 与 clauses.csv 逐份条数比对）
    normalize_labels(df)           → (DataFrame, dict)
    filter_invalid(df, min_len)    → (DataFrame, dict)
    split_by_contract(df)          → (train, test, dict)
    dedup_train(train)             → (DataFrame, dict)
    distribution(df)               → dict（条数 / 风险率 / 类别分布）
    main()                         → 写 train.csv、test.csv、clean_stats.json、clean_compare.csv
"""
import os
import re
import sys
import json

import pandas as pd
from sklearn.model_selection import train_test_split

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

OUT = config.TABLES
RAW = config.DATA_RAW
PROC = config.DATA_PROC

MIN_CHAR_LEN = 20          # 无效样本阈值：低于 20 字的条款多为落款/日期残片
MAX_CHAR_LEN = 300         # 超长阈值：本项目最长 109 字，超过 300 字应人工核查是否切分错误
CLAUSE_HEAD = re.compile(r'^第[一二三四五六七八九十]+条\s')


def load_clauses():
    """读取条款级平表（唯一输入）。

    输入：无（路径 config.CLAUSES_CSV）
    输出：DataFrame，578 行 × 11 列，text 统一转 str
    """
    df = pd.read_csv(config.CLAUSES_CSV)
    df['text'] = df['text'].astype(str)
    return df


def distribution(df):
    """统计一份数据的规模、风险率、风险等级与类别分布。

    输入：DataFrame（需含 is_risk / risk_level / category 列）
    输出：dict —— 条数、风险条数与风险率、风险等级分布、类别分布
    """
    return {
        'clauses': int(len(df)),
        'risk': int(df['is_risk'].sum()),
        'risk_ratio': round(float(df['is_risk'].mean()), 4) if len(df) else 0.0,
        'risk_level': {str(k): int(v) for k, v in df['risk_level'].value_counts().sort_index().items()},
        'category': {str(k): int(v) for k, v in df['category'].value_counts().items()},
    }


def check_structure(df):
    """① 结构与缺失检查：字段缺失、空字符串、取值合法性、文本异常字符。

    输入：DataFrame
    输出：dict —— missing（每列空值数）、empty_str、risk_type_null、非法取值、异常字符统计
    说明：risk_type 的空值是"正常条款没有风险类型"的业务表示，不是数据缺失；
          真正的缺失（其余 10 个字段）必须为 0，否则要回到生成脚本修。
    """
    missing = {c: int(df[c].isna().sum()) for c in df.columns}
    empty = {c: int((df[c].astype(str).str.strip() == '').sum()) for c in df.columns}
    bad_risk = int((~df['is_risk'].isin([0, 1])).sum())
    bad_level = int((~df['risk_level'].isin([0, 1, 2])).sum())
    dup_id = int(df['clause_id'].duplicated().sum())
    # 文本异常字符：制表符、全角空格、连续空格、控制字符（若有则需规范化）
    odd = {
        'tab': int(df['text'].str.contains('\t').sum()),
        'ideographic_space': int(df['text'].str.contains('\u3000').sum()),
        'double_space': int(df['text'].str.contains('  ').sum()),
        'no_chinese': int((~df['text'].str.contains('[\u4e00-\u9fa5]')).sum()),
    }
    return {
        'missing': missing,
        'empty_str': empty,
        'risk_type_null': int(df['risk_type'].isna().sum()),
        'bad_is_risk': bad_risk,
        'bad_risk_level': bad_level,
        'dup_clause_id': dup_id,
        'text_odd_chars': odd,
        'n_docs': int(df['doc_id'].nunique()),
    }


def check_split(df):
    """② 切分校验：用同一正则从 raw txt 重新数条款，与结构化数据逐份比对。

    输入：DataFrame（clauses.csv）
    输出：dict —— documents（校验份数）、mismatch（不一致明细）、note
    目的：确认"文本 → 条款"这一步没有漏条/多切，否则后面所有指标都建立在错的数据上。
    """
    cnt = df['doc_id'].value_counts().to_dict()
    rows, bad = [], []
    for f in sorted(os.listdir(RAW)):
        if not f.endswith('.txt'):
            continue
        doc_id = f[:-4]
        text = open(os.path.join(RAW, f), encoding='utf-8').read()
        n_raw = sum(1 for ln in text.split('\n') if CLAUSE_HEAD.match(ln.strip()))
        n_csv = int(cnt.get(doc_id, 0))
        rows.append({'doc_id': doc_id, 'raw_clauses': n_raw, 'csv_clauses': n_csv})
        if n_raw != n_csv:
            bad.append({'doc_id': doc_id, 'raw': n_raw, 'csv': n_csv})
    return {
        'documents': len(rows),
        'mismatch': bad,
        'note': '按"第X条"正则切分的条数与 clauses.csv 逐份一致' if not bad else '存在不一致，需回溯切分逻辑',
    }


def normalize_labels(df):
    """④ 标签规范化：risk_type 的空值置为"无"，并与 is_risk 交叉校验。

    输入：DataFrame
    输出：(DataFrame, dict) —— 规范化条数、标签空间、is_risk 与 risk_type 的不一致条数
    依据：M1 3.1 已查明 risk_type 空值 385 条全部对应 is_risk=0，
          属于"无风险"这一类的编码方式，直接置"无"即可，不能当缺失值填充。
    """
    df = df.copy()
    n_fill = int(df['risk_type'].isna().sum())
    df['risk_type'] = df['risk_type'].fillna('无').replace('', '无')
    mismatch = int(((df['is_risk'] == 0) & (df['risk_type'] != '无')).sum()
                   + ((df['is_risk'] == 1) & (df['risk_type'] == '无')).sum())
    return df, {
        'risk_type_filled': n_fill,
        'risk_type_classes': sorted(df['risk_type'].unique().tolist()),
        'is_risk_vs_risk_type_mismatch': mismatch,
    }


def filter_invalid(df, min_len=MIN_CHAR_LEN, max_len=MAX_CHAR_LEN):
    """③ 无效样本过滤：删除超短残片与超长异常条款，并记录被删明细。

    输入：df、最短阈值、最长阈值
    输出：(DataFrame, dict) —— before/after/removed、removed_ids、短于阈值但保留的边界样本
    依据：本项目最短条款 29 字（C019-07、C044-04，均为完整条款），实测删除 0 条；
          阈值写在代码里而不是"凭感觉删"，是为了以后换数据时行为可复核。
    """
    n0 = len(df)
    keep = df['char_len'].between(min_len, max_len)
    removed = df[~keep]
    out = df[keep].copy()
    return out, {
        'min_len': min_len, 'max_len': max_len,
        'before': n0, 'after': len(out), 'removed': n0 - len(out),
        'removed_ids': removed['clause_id'].tolist(),
        'borderline_kept': df[df['char_len'] < min_len + 10]['clause_id'].tolist(),
    }


def split_by_contract(df, test_size=config.TEST_SIZE, seed=config.SPLIT_SEED):
    """⑤ 按合同 8:2 分层划分（分层依据 contract_type）。

    输入：df、测试集比例、随机种子
    输出：(train, test, split_info)
    为什么按合同而不是按条款：同一份合同的条款共享甲乙方与写作风格，按条款随机划分会让
    同一份合同同时出现在训练集和测试集，指标虚高（M1 2.2 已论证）。
    """
    docs = df.groupby('doc_id').agg(contract_type=('contract_type', 'first')).reset_index()
    train_docs, test_docs = train_test_split(docs, test_size=test_size, random_state=seed,
                                             stratify=docs['contract_type'])
    train = df[df['doc_id'].isin(train_docs['doc_id'])].copy()
    test = df[df['doc_id'].isin(test_docs['doc_id'])].copy()
    return train, test, {'test_size': test_size, 'seed': seed,
                         'train_docs': int(train['doc_id'].nunique()),
                         'test_docs': int(test['doc_id'].nunique())}


def dedup_train(train):
    """⑥ 训练集去重（按 text，保留首条）；测试集刻意不去重。

    输入：训练集 DataFrame
    输出：(DataFrame, dict) —— 去重前后条数、删除条数
    依据：重复来自句库模板被多次抽到；训练集重复会让同一句话被反复计权，
          测试集重复则是真实合同的常态（格式条款反复出现），保留才能反映真实难度。
    """
    n0 = len(train)
    out = train.drop_duplicates(subset=['text'], keep='first').copy()
    return out, {'train_before': n0, 'train_after': len(out), 'removed': n0 - len(out)}


def main():
    stats = {}

    # ---------- 读入 + 结构与缺失检查 ----------
    df = load_clauses()
    raw_dist = distribution(df)
    stats['raw'] = raw_dist
    stats['structure'] = check_structure(df)
    print('[1] 原始数据：%d 份合同 / %d 条；缺失（除 risk_type）%d 处；risk_type 空值 %d 条'
          % (stats['structure']['n_docs'], raw_dist['clauses'],
             sum(v for k, v in stats['structure']['missing'].items() if k != 'risk_type'),
             stats['structure']['risk_type_null']))

    # ---------- 切分校验 ----------
    stats['split_check'] = check_split(df)
    print('[2] 切分校验：%d 份，不一致 %d 份'
          % (stats['split_check']['documents'], len(stats['split_check']['mismatch'])))

    # ---------- 标签规范化 ----------
    df, stats['label_norm'] = normalize_labels(df)
    print('[3] risk_type 置"无"：%d 条；is_risk 与 risk_type 不一致 %d 条'
          % (stats['label_norm']['risk_type_filled'],
             stats['label_norm']['is_risk_vs_risk_type_mismatch']))

    # ---------- 无效样本过滤 ----------
    df, stats['filter_short'] = filter_invalid(df)
    print('[4] 无效样本过滤（%d~%d 字）：%d → %d（删 %d）'
          % (MIN_CHAR_LEN, MAX_CHAR_LEN, stats['filter_short']['before'],
             stats['filter_short']['after'], stats['filter_short']['removed']))

    # ---------- 划分 ----------
    train, test, split_info = split_by_contract(df)
    print('[5] 按合同 8:2 分层划分：训练 %d 份 / 测试 %d 份'
          % (split_info['train_docs'], split_info['test_docs']))

    # ---------- 训练集去重 ----------
    train, stats['dedup'] = dedup_train(train)
    print('[6] 训练集去重：%d → %d（删 %d）'
          % (stats['dedup']['train_before'], stats['dedup']['train_after'],
             stats['dedup']['removed']))

    # ---------- 汇总：清洗前后对比（1.6 节的表 1-2 数据来源） ----------
    post_train = distribution(train)
    post_test = distribution(test)
    stats['split'] = {
        'train_docs': split_info['train_docs'], 'test_docs': split_info['test_docs'],
        'train_clauses': int(len(train)), 'test_clauses': int(len(test)),
        'train_risk': post_train['risk'], 'test_risk': post_test['risk'],
        'train_risk_ratio': post_train['risk_ratio'], 'test_risk_ratio': post_test['risk_ratio'],
        'train_category_dist': post_train['category'],
        'test_category_dist': post_test['category'],
        'train_risk_level': post_train['risk_level'],
    }
    stats['split_params'] = split_info
    # 逐类"清洗前（划分后未去重）→ 清洗后（去重后）"对比，供文档直接引用
    pre_train = df[~df['doc_id'].isin(test['doc_id'])]  # 划分后、去重前的训练集
    cmp_rows = []
    for cat in config.CLAUSE_CATEGORIES:
        cmp_rows.append({'category': cat,
                         'train_before': int((pre_train['category'] == cat).sum()),
                         'train_after': int((train['category'] == cat).sum()),
                         'test': int((test['category'] == cat).sum())})
    stats['clean_compare'] = {
        'train_before': int(len(pre_train)), 'train_after': int(len(train)),
        'removed': int(len(pre_train) - len(train)),
        'train_risk_before': int(pre_train['is_risk'].sum()),
        'train_risk_after': int(train['is_risk'].sum()),
        'train_risk_ratio_before': round(float(pre_train['is_risk'].mean()), 4),
        'train_risk_ratio_after': round(float(train['is_risk'].mean()), 4),
        'by_category': cmp_rows,
        'test_clauses': int(len(test)), 'test_risk': int(test['is_risk'].sum()),
    }

    train.to_csv(os.path.join(PROC, 'train.csv'), index=False, encoding='utf-8-sig')
    test.to_csv(os.path.join(PROC, 'test.csv'), index=False, encoding='utf-8-sig')
    pd.DataFrame(cmp_rows).to_csv(os.path.join(OUT, 'clean_compare.csv'),
                                  index=False, encoding='utf-8-sig')
    json.dump(stats, open(os.path.join(OUT, 'clean_stats.json'), 'w', encoding='utf-8'),
              ensure_ascii=False, indent=1)

    print('\n--- 汇总 ---')
    print('训练：%d 份合同 / %d 条（风险 %d，%.2f%%）'
          % (post_train and stats['split']['train_docs'], len(train), stats['split']['train_risk'],
             stats['split']['train_risk_ratio'] * 100))
    print('测试：%d 份合同 / %d 条（风险 %d，%.2f%%）'
          % (stats['split']['test_docs'], len(test), stats['split']['test_risk'],
             stats['split']['test_risk_ratio'] * 100))
    print('已保存 data/processed/train.csv、test.csv 与 outputs/tables/clean_stats.json、clean_compare.csv')


if __name__ == '__main__':
    main()
