# -*- coding: utf-8 -*-
"""M3 汇总：把三个候选模型的初步训练结果与 M2 的三个基线放进同一张表。

为什么单独有汇总脚本（与 M2 的 04_汇总对比.py 一致的做法）：
    指标只算一次、只存一次。三个候选脚本各写自己的 result_m3_*.json，本脚本只做"读取 + 拼表"，
    不重新训练、不重新预测，所以文档里的每个数都能追到某个 json 字段。

输入：
    outputs/tables/result_m3_sgd.json / result_m3_mlp.json / result_m3_llm.json
    outputs/tables/result_rules.json / result_tfidf.json / result_knn.json（M2 基线，作参照）
    outputs/tables/m3_prescreen.json（选型预实验）
输出：
    outputs/tables/m3_comparison.csv   表 3-2 / 3-3 的数据来源
    outputs/tables/m3_summary.json     同上 + 与规则基线的差值 + 训练协议

用法：
    python src/05_模型/10_汇总M3.py
"""
import os
import sys
import json

import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config


def read(name):
    """读一个 result_*.json；不存在时返回 None（方便只跑了部分脚本的情况）。"""
    p = os.path.join(config.TABLES, 'result_%s.json' % name)
    if not os.path.exists(p):
        print('  [缺失] %s' % p)
        return None
    return json.load(open(p, encoding='utf-8'))


def row_of(key, name, family, r, note=''):
    """把一个 result json 压成一行表格数据。

    输入：key 短名；name 表格里显示的方法名；family 模型族；r result dict；note 备注
    输出：dict（字段顺序即表头顺序）
    """
    t1 = r.get('task1_category') or {}
    t2 = r.get('task2_risk') or {}
    t2b = r.get('task2b_risk_type') or {}
    cfg = r.get('config') or {}
    params = cfg.get('params', '—')
    return {
        'key': key,
        '方法': name,
        '模型族': family,
        '参数或模型规模': params if params not in (None, '') else '—',
        'T1 条款类型 macro-F1': t1.get('macro_f1'),
        'T2 精确率': t2.get('precision'),
        'T2 召回率': t2.get('recall'),
        'T2 F1': t2.get('f1'),
        'T2 AUC': t2.get('auc'),
        'T2b 风险类型 macro-F1': t2b.get('macro_f1'),
        '运行/推理耗时 s': r.get('runtime_sec'),
        '显存 MB': (r.get('gpu') or {}).get('memory_mb', 0),
        '备注': note,
    }


def refusal_rate(name, pred_col='pred_risk'):
    """统计某个方法“拒答率”（判为无风险的比例），M1/W11 约定的 C2 专用指标。

    输入：name 预测文件名（pred_<name>.csv）；pred_col 预测列名
    输出：float 或 None（文件不存在时）
    说明：拒答率 = 判为“无风险”的条数 / 总条数；对大模型方法它衡量“是不是一味说没事”。
    """
    p = os.path.join(config.PRED, 'pred_%s.csv' % name)
    if not os.path.exists(p):
        return None
    df = pd.read_csv(p)
    cols = ['pred_risk', 'is_risk']
    col = next((c for c in cols if c in df.columns), None)
    if col is None:
        return None
    return round(float((df[col].astype(int) == 0).mean()), 4)


def main():
    sgd, mlp, llm = read('m3_sgd'), read('m3_mlp'), read('m3_llm')
    base_rules, base_tfidf, base_knn = read('rules'), read('tfidf'), read('knn')
    p_pre = os.path.join(config.TABLES, 'm3_prescreen.json')
    pre = json.load(open(p_pre, encoding='utf-8')) if os.path.exists(p_pre) else None

    rows = []
    if base_rules:
        rows.append(row_of('rules', 'A 规则基线（M2）', '规则', base_rules, '无学习，短语匹配'))
    if base_tfidf:
        rows.append(row_of('tfidf', 'B TF-IDF+LR（M2）', '线性', base_tfidf, 'lbfgs 全批优化'))
    if base_knn:
        rows.append(row_of('knn', 'C1 检索式 kNN（M2）', '检索', base_knn, 'k=5 余弦投票，无参数学习'))
    if sgd:
        rows.append(row_of('m3_sgd', 'M3-1 SGD 线性（候选一）', '线性', sgd,
                           'eta0=%s alpha=%s，%d 轮' % (sgd['config']['eta0'],
                                                       sgd['config']['alpha'],
                                                       sgd['config']['epochs'])))
    if mlp:
        rows.append(row_of('m3_mlp', 'M3-2 MLP 浅层网络（候选二）', '神经网络', mlp,
                           'hidden=%s，%d 轮' % ('-'.join(str(h) for h in
                                                         mlp['config']['hidden_layer_sizes']),
                                                mlp['config']['epochs'])))
    if llm:
        rows.append(row_of('m3_llm', 'M3-3 大模型提示词（候选三）', '大模型', llm,
                           'DeepSeek v%d，少样本 3 条检索上下文' % llm['best_version']))

    # 与规则基线（本项目"必须越过的线"）的差值
    ref = next((r for r in rows if r['key'] == 'rules'), None)
    if ref and ref['T2 F1']:
        for r in rows:
            if r['T2 F1'] is not None:
                r['ΔT2F1 vs 规则'] = round(r['T2 F1'] - ref['T2 F1'], 4)
            else:
                r['ΔT2F1 vs 规则'] = None

    csv_path = os.path.join(config.TABLES, 'm3_comparison.csv')
    cols = ['方法', '模型族', '参数或模型规模', 'T1 条款类型 macro-F1', 'T2 精确率', 'T2 召回率',
            'T2 F1', 'T2 AUC', 'T2b 风险类型 macro-F1', '运行/推理耗时 s', '显存 MB', '备注']
    with open(csv_path, 'w', encoding='utf-8-sig', newline='') as f:
        import csv as _csv
        w = _csv.writer(f)
        w.writerow(cols)
        for r in rows:
            w.writerow([r.get(c) for c in cols])

    refusals = {'m3_llm_test': refusal_rate('m3_llm'), 'rules': refusal_rate('rules'),
                'tfidf': refusal_rate('tfidf'), 'knn': refusal_rate('knn'),
                'm3_sgd': refusal_rate('m3_sgd'), 'm3_mlp': refusal_rate('m3_mlp')}
    for v in (1, 2, 3):
        refusals['m3_llm_dev_v%d' % v] = refusal_rate('m3_llm_dev_v%d' % v)

    # 划分口径（文档表 1-2 用）：直接从 train.csv + dev_split 现算，不手抄
    src = os.path.join(ROOT, 'src', '05_模型')
    if src not in sys.path:
        sys.path.append(src)
    import common_eval as _ce
    _train, _test = _ce.load()
    _fit, _dev = _ce.dev_split(_train, seed=config.SPLIT_SEED)
    _y = _train['is_risk'].values
    stats = {
        'n_train': int(len(_train)), 'n_test': int(len(_test)),
        'n_fit': int(len(_fit)), 'n_dev': int(len(_dev)),
        'risk_train': int(_y.sum()), 'risk_test': int(_test['is_risk'].sum()),
        'risk_fit': int(_y[_fit].sum()), 'risk_dev': int(_y[_dev].sum()),
        'rate_train': round(float(_y.mean()), 4),
        'rate_test': round(float(_test['is_risk'].mean()), 4),
        'rate_fit': round(float(_y[_fit].mean()), 4),
        'rate_dev': round(float(_y[_dev].mean()), 4),
        'docs_train': int(_train['doc_id'].nunique()), 'docs_test': int(_test['doc_id'].nunique()),
    }

    # 数据质量抽检（M3 3.2.3 发现的"标签噪声"）：金额大写 vs 数字、支付比例合计
    import re
    raw = pd.read_csv(config.CLAUSES_CSV)
    txt = raw['text'].astype(str)
    pat_amt = re.compile(r'（大写）人民币([^（]+)（￥([0-9,\.]+)）')
    pat_pay = re.compile(r'采用 ([0-9]+)% 预付款、([0-9]+)% 到货款、([0-9]+)% 验收款')
    n_amt = n_amt_bad = n_pay = n_pay_bad = 0
    for t in txt:
        m = pat_amt.search(t)
        if m:
            n_amt += 1
            a = re.search(r'[0-9]+(?:\.[0-9]+)?', m.group(1))
            if a and abs(float(a.group(0)) * 10000 - float(m.group(2).replace(',', ''))) > 1:
                n_amt_bad += 1
        m2 = pat_pay.search(t)
        if m2:
            n_pay += 1
            if sum(int(x) for x in m2.groups()) != 100:
                n_pay_bad += 1
    label_noise = {'n_amount_clauses': n_amt, 'n_amount_mismatch': n_amt_bad,
                   'n_payratio_clauses': n_pay, 'n_payratio_not100': n_pay_bad,
                   'n_boiler_priority': int(txt.str.contains('以本条为准').sum()),
                   'note': '生成脚本对"大写金额/￥数字"与"三档付款比例"分别独立抽样，导致同一句内数值不自洽；'
                           '风险标签只看是否命中风险模板，未覆盖该维度'}

    payload = {'rows': rows, 'n_candidates': 3, 'protocol_stats': stats,
               'label_noise': label_noise,
               'candidates': [k for k in ('m3_sgd', 'm3_mlp', 'm3_llm') if
                              {'m3_sgd': sgd, 'm3_mlp': mlp, 'm3_llm': llm}[k]],
               'prescreen': pre['rows'] if pre else [],
               'prescreen_sec': pre['total_sec'] if pre else None,
               'refusal_rate': refusals,
               'protocol': '训练集 426 -> 340 训练 / 86 验证（曲线与选超参）；全训练集重训后在测试集 116 条上评一次',
               'env': (sgd or mlp or llm).get('env') if (sgd or mlp or llm) else None}
    json.dump(payload, open(os.path.join(config.TABLES, 'm3_summary.json'), 'w',
                            encoding='utf-8'), ensure_ascii=False, indent=1)

    print('=== M3 初步训练结果汇总（测试集 116 条）===')
    print('%-28s %8s %8s %8s %8s %8s' % ('方法', 'T1', 'T2 P', 'T2 R', 'T2 F1', 'T2 AUC'))
    for r in rows:
        print('%-28s %8s %8s %8s %8s %8s' % (r['方法'], r['T1 条款类型 macro-F1'],
                                             r['T2 精确率'], r['T2 召回率'], r['T2 F1'], r['T2 AUC']))
    print('已写出 %s 与 m3_summary.json' % csv_path)


if __name__ == '__main__':
    main()
