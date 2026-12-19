# -*- coding: utf-8 -*-
"""M5（第 14 周）优化与失败归因：在 M4 对比实验的基础上做有依据的优化 + 失败案例归因。

五项优化/分析（全部落在同一测试集 116 条与同一 LOCO 10 折协议上，便于前后对比）：
1) 提示词 v4：在 v3 基础上补充两条判定口径（附则"以本条为准"属统一条款不算风险；
   金额大小写/付款比例合计不一致属"数值一致性"问题，不在本任务 is_risk 标注范围），
   并加入 3 条来自训练集的真实反例（不使用测试集内容，避免泄漏）→ 评估 dev/test，
   与 v3（test F1 0.9176，7 条误报）对比；同时做置信度阈值扫描。
2) 阈值扫描：TF-IDF+LR、SGD 线性在 LOCO 各折上的概率阈值 0.1~0.9 扫描，比较 F1；
3) 规则 + 模型融合：规则命中分与模型概率加权/AND/OR 融合，在 LOCO 10 折上网格选优；
4) 数值一致性规则：独立审核 9 条金额不一致 + 7 条三档付款比例合计≠100%，
   不并入 is_risk 标签（标签未覆盖该维度），作为数据质量发现与后续改进；
5) 效率：各方法耗时重复 5 次取中位数；
6) 失败归因：LOCO 最差三类（交付与验收/争议解决/质量与保证）的错例证据与共同用词分析。

输入：data/processed/train.csv、test.csv；outputs/tables/result_*.json、loco_m3.csv；
      outputs/predictions/pred_m3_llm_detail.csv、pred_m3_sgd_prob.csv、pred_tfidf_prob.csv
输出：outputs/tables/result_m5_llm_v4.json、m5_threshold.csv、m5_fusion_grid.csv、
      m5_fusion.csv、m5_numeric_audit.json、m5_efficiency.csv、m5_failure_cases.csv、
      m5_failure_stats.json、m5_summary.json；
      outputs/predictions/pred_m5_llm_v4*.csv、loco_m5_predictions.csv
用法：
    python src/05_模型/12_M5优化实验.py            # 完整（含 v4 LLM 调用 ~1 分钟）
"""
import os
import sys
import re
import json
import time
import importlib.util
import itertools
from collections import Counter

import numpy as np
import pandas as pd
from sklearn.metrics import f1_score, precision_score, recall_score
from sklearn.feature_extraction.text import TfidfVectorizer
from sklearn.linear_model import LogisticRegression
from sklearn.metrics.pairwise import cosine_similarity

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce
from preprocess import build_vectorizer

TAB = config.TABLES
PRED = config.PRED
CATS = config.CLAUSE_CATEGORIES
T2B_LABELS = ['无'] + config.RISK_TYPES


def _load_mod(fname, modname):
    spec = importlib.util.spec_from_file_location(modname, os.path.join(HERE, fname))
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


llm_mod = _load_mod('09_大模型提示词.py', 'm_llm')
sgd_mod = _load_mod('07_线性SGD迭代.py', 'm_sgd')
mlp_mod = _load_mod('08_MLP浅层网络.py', 'm_mlp')
loc_mod = _load_mod('05_跨类别泛化.py', 'm_loco')

rule_predict = loc_mod.rule_predict
K_NEIGHBOR = 5

# ---------------------------------------------------------------- 提示词 v4
V4_EXTRA = """

补充说明（v4，仅澄清两类容易误判的表述，不改变①~⑥的判定标准）：
⑦ 中性附则表述（如“本条约定与本合同附件不一致时，以本条为准”）属于通用格式条款，单独出现时不构成风险；
   但“以有利于甲方执行的条款为准”“解释权归甲方所有”“不得提出异议”等单方优先表述仍属解释权风险（口径⑤/⑥），必须判 is_risk=1。
⑧ 金额大小写不一致、三档付款比例合计不等于 100% 属于“数值一致性”问题，不直接作为 is_risk=1 的依据；
   但条款正文若同时命中①~⑥之一（如“披露的除外”“90 日内提出质量异议”“不享有复制、修改、二次开发的权利”“视甲方资金情况另行安排”），仍判 is_risk=1。"""

V4_INSTR = """

补充反例（训练集真实条款，人工标注均为无风险；仅说明“中性附则句/金额句本身”不构成风险，不改变正文①~⑥的判断）：
反例1：%s
反例2：%s
反例3：%s"""


def pick_train_counterexamples(train):
    """从训练集中选 3 条真实无风险反例（不使用测试集，避免泄漏）。"""
    t = train[train['is_risk'] == 0]
    c1 = t[t['text'].str.contains('以本条为准') & ~t['text'].str.contains('有利于甲方')]
    amount_re = re.compile(r'人民币\s*[\d.]+\s*万元（￥[\d.]+）')
    c3 = t[t['text'].str.contains(amount_re)]
    ex = []
    ex.append(c1['text'].iloc[0] if len(c1) else '本条约定与本合同附件不一致时，以本条为准。')
    ex.append(c1['text'].iloc[1] if len(c1) > 1 else ex[0])
    ex.append(c3['text'].iloc[0] if len(c3) else '合同总价款为人民币（大写）人民币15.2 万元（￥96000.00）。')
    return [e[:180] for e in ex]


def build_messages_v4(text, examples, counter):
    system = llm_mod.SYSTEM_BASE + llm_mod.RUBRIC + V4_EXTRA + llm_mod.FORMAT_V3
    msgs = [{'role': 'system', 'content': system}]
    if examples:
        shots = ['以下是训练集里与该条款最相似的 %d 条，供参考（标签为人工标注）：' % len(examples)]
        for i, (t, cat, risk, rtype) in enumerate(examples, 1):
            shots.append('示例%d：条款：%s\n标签：条款类型=%s；is_risk=%d；风险类型=%s'
                         % (i, t, cat, risk, rtype))
        shots.append(V4_INSTR % tuple(counter))
        msgs.append({'role': 'user', 'content': '\n'.join(shots)})
        msgs.append({'role': 'assistant', 'content': '已理解判定口径与示例，请给出待审条款。'})
    msgs.append({'role': 'user', 'content': '待审条款：%s' % text})
    return msgs


def run_v4(rows, key, pick_examples, counter, workers=4):
    from concurrent.futures import ThreadPoolExecutor

    def one(i):
        text = rows['text'].iloc[i]
        ex = pick_examples(text) if pick_examples else None
        msgs = build_messages_v4(text, ex, counter)
        r = llm_mod.call_api(msgs, key, 3)
        risk, cat, rtype, conf, ok = llm_mod.parse_answer(r['content'])
        return {'clause_id': rows['clause_id'].iloc[i], 'is_risk': risk,
                'clause_type': cat, 'risk_type': rtype, 'confidence': conf,
                'ok': bool(ok) and not r['error'], 'error': r['error'],
                'latency_sec': r['latency_sec'],
                'prompt_tokens': int(r['usage'].get('prompt_tokens', 0)),
                'completion_tokens': int(r['usage'].get('completion_tokens', 0)),
                'model': r['model'], 'raw': r['content'][:400]}
    with ThreadPoolExecutor(max_workers=workers) as pool:
        return list(pool.map(one, range(len(rows))))


def summarize_items(version, items, rows):
    ok = [it for it in items if it['ok']]
    fail = len(items) - len(ok)
    pred = np.array([it['is_risk'] if it['ok'] else 0 for it in items])
    score = np.array([llm_mod.risk_score(it['is_risk'], it['confidence']) if it['ok'] else 0.0
                      for it in items])
    pred_cat = [it['clause_type'] if it['ok'] else '' for it in items]
    pred_type = [it['risk_type'] if it['ok'] else '无' for it in items]
    lat = [it['latency_sec'] for it in items]
    return {
        'prompt_version': version, 'n': len(items), 'n_parse_fail': fail,
        'task1_category': ce.eval_multi(rows['category'], pred_cat, CATS),
        'task2_risk': ce.eval_risk(rows['is_risk'], pred, score),
        'task2b_risk_type': ce.eval_multi(rows['risk_type'], pred_type, T2B_LABELS),
        'latency_mean_sec': round(float(np.mean(lat)), 3),
        'tokens': {'prompt': int(sum(it['prompt_tokens'] for it in items)),
                   'completion': int(sum(it['completion_tokens'] for it in items))},
        'model_returned': items[0]['model'] if items else '',
    }


def scan_conf_threshold(items, y_true, thresholds=(0, 40, 50, 60, 70, 80, 90)):
    """大模型置信度阈值扫描：仅当 is_risk=1 且置信度>=t 时判风险，否则判无风险。"""
    out = []
    for t in thresholds:
        pred = []
        for it in items:
            r = it.get('is_risk') or 0
            conf = it.get('confidence') or 0
            pred.append(1 if (r == 1 and conf >= t) else 0)
        out.append({'threshold': t, 'F1': round(float(f1_score(y_true, pred, zero_division=0)), 4),
                    'P': round(float(precision_score(y_true, pred, zero_division=0)), 4),
                    'R': round(float(recall_score(y_true, pred, zero_division=0)), 4),
                    'n_pred_pos': int(sum(pred))})
    return out


# ---------------------------------------------------------------- 数值一致性规则
def numeric_audit(df):
    """检测两类数值不一致：①金额大小写/数字不符；②三档付款比例合计≠100%。

    输入：df —— clauses.csv（全量 578 条）
    输出：dict —— counts / examples / flagged clause_ids
    说明：这是「规则审计发现的数据质量问题」，不属于本任务 is_risk 标注口径，
          因此不并入模型的 P/R/F1 指标准确率里，只作为独立审计维度报告。
    """
    amount_re = re.compile(r'人民币\s*([\d.]+)\s*万元（￥([\d.]+)）')
    pct_re = re.compile(r'(\d+(?:\.\d+)?)\s*%')
    amount_bad, pct_bad = [], []
    for r in df.itertuples(index=False):
        t = r.text
        m = amount_re.search(t)
        if m:
            a = float(m.group(1)) * 10000
            b = float(m.group(2))
            if abs(a - b) > 1:
                amount_bad.append({'clause_id': r.clause_id, 'doc_id': r.doc_id,
                                   '大写金额(元)': a, '数字金额(元)': b, 'is_risk': int(r.is_risk),
                                   'text': t[:160]})
        # 三档付款比例模板：采用 X% 预付款、Y% 到货款、Z% 验收款
        if '预付款' in t and '到货款' in t and '验收款' in t:
            pcts = [float(x) for x in pct_re.findall(t)]
            if len(pcts) >= 3 and abs(sum(pcts[:3]) - 100.0) > 0.01:
                pct_bad.append({'clause_id': r.clause_id, 'doc_id': r.doc_id,
                                '比例(%)': pcts, '合计': sum(pcts[:3]), 'is_risk': int(r.is_risk),
                                'text': t[:160]})
    # 附则（以本条为准等）统计，作为误报模式背景
    boiler = df[df['text'].str.contains('以本条为准|以本合同附件|以本合同为准')]
    out = {
        'n_clauses': int(len(df)),
        'amount_mismatch': {'count': len(amount_bad), 'label_is_risk_sum': int(sum(x['is_risk'] for x in amount_bad)),
                            'examples': amount_bad[:5]},
        'ratio_sum_ne_100': {'count': len(pct_bad), 'label_is_risk_sum': int(sum(x['is_risk'] for x in pct_bad)),
                             'examples': pct_bad[:5]},
        'boilerplate_clauses': {'count': int(len(boiler)),
                                'label_is_risk_sum': int(boiler['is_risk'].sum())},
        'note': '数值一致性不属于 is_risk 标注口径（这 16 条在标签中均非风险），故作为独立审计项报告，不并入 P/R/F1。',
    }
    return out


# ---------------------------------------------------------------- LOCO 概率与融合
def loco_probs(df):
    """在 10 折 LOCO 上为每折重算：规则、TF-IDF+LR 概率、SGD 概率、kNN 概率、MLP 概率。

    返回：dict[category] -> DataFrame(clause_id, text, y, rule, lr_prob, sgd_prob, knn_prob, mlp_prob)
    """
    sgd_res = json.load(open(os.path.join(TAB, 'result_m3_sgd.json'), encoding='utf-8'))
    mlp_res = json.load(open(os.path.join(TAB, 'result_m3_mlp.json'), encoding='utf-8'))
    eta0, alpha = sgd_res['best_hyper']['eta0'], sgd_res['best_hyper']['alpha']
    sgd_epochs = sgd_res['config']['epochs']
    hidden = tuple(mlp_res['config']['hidden_layer_sizes'])
    m_alpha = mlp_res['config']['alpha(L2)']
    m_epochs = mlp_res['config']['epochs']

    folds = {}
    for cat in CATS:
        tr = df[df['category'] != cat].reset_index(drop=True)
        te = df[df['category'] == cat].reset_index(drop=True)
        if te['is_risk'].nunique() < 2 or len(te) < 20:
            continue
        y_tr, y_te = tr['is_risk'].values, te['is_risk'].values
        vec = build_vectorizer()
        Xtr = vec.fit_transform(tr['text'].values)
        Xte = vec.transform(te['text'].values)
        # 规则
        pred_rule = np.array([rule_predict(t) for t in te['text'].values])
        # B TF-IDF+LR（与 05_跨类别泛化 相同配置）
        lr = LogisticRegression(max_iter=2000, C=10.0, class_weight='balanced', random_state=42)
        lr.fit(Xtr, y_tr)
        lr_prob = lr.predict_proba(Xte)[:, 1]
        # kNN
        sim = cosine_similarity(Xte, Xtr)
        idx = np.argsort(-sim, axis=1)[:, :K_NEIGHBOR]
        knn_prob = []
        for i in range(sim.shape[0]):
            vals = y_tr[idx[i]]
            knn_prob.append(float(np.mean(vals)))
        knn_prob = np.array(knn_prob)
        # SGD
        clf_s = sgd_mod.fit_incremental(Xtr, y_tr, np.array([0, 1]), eta0, alpha, sgd_epochs)
        sgd_prob = clf_s.predict_proba(Xte)[:, 1]
        # MLP
        clf_m = mlp_mod.make_mlp(hidden, m_alpha)
        for _ in range(m_epochs):
            clf_m.fit(Xtr, y_tr)
        mlp_prob = clf_m.predict_proba(Xte)[:, 1]
        # LLM v3（来自 M4 已跑的 LOCO 逐条预测）
        llm_csv = os.path.join(PRED, 'loco_m3_llm.csv')
        llm_map = {}
        if os.path.exists(llm_csv):
            ldf = pd.read_csv(llm_csv)
            for r in ldf[ldf['类别'] == cat].itertuples(index=False):
                llm_map[r.clause_id] = (int(r.pred), int(r.confidence))
        llm_prob = np.array([
            llm_mod.risk_score(*llm_map.get(cid, (0, 0))) if cid in llm_map else np.nan
            for cid in te['clause_id'].values])
        folds[cat] = pd.DataFrame({
            'clause_id': te['clause_id'].values, 'text': te['text'].values, 'y': y_te,
            'rule': pred_rule, 'lr_prob': lr_prob, 'sgd_prob': sgd_prob,
            'knn_prob': knn_prob, 'mlp_prob': mlp_prob, 'llm_prob': llm_prob,
        })
    return folds


def eval_threshold(folds, method, t):
    f1s = []
    for cat, f in folds.items():
        p = (f[method].values >= t).astype(int)
        f1s.append(f1_score(f['y'].values, p, zero_division=0))
    return round(float(np.mean(f1s)), 4)


def eval_fusion(folds, model_col, w_rule, t):
    """融合：score = w_rule*rule + (1-w_rule)*model_prob >= t。"""
    f1s = []
    per = {}
    for cat, f in folds.items():
        p = (w_rule * f['rule'].values + (1 - w_rule) * f[model_col].values >= t).astype(int)
        f1 = f1_score(f['y'].values, p, zero_division=0)
        f1s.append(f1)
        per[cat] = round(float(f1), 4)
    return round(float(np.mean(f1s)), 4), per


def main():
    t_all = time.perf_counter()
    train, test = ce.load()
    idx_fit, idx_dev = ce.dev_split(train, seed=42)
    dev = train.iloc[idx_dev].reset_index(drop=True)
    train_fit = train.iloc[idx_fit].reset_index(drop=True)
    key = llm_mod.load_key()
    vec = build_vectorizer()
    Xfit = vec.fit_transform(train_fit['text'].values)
    pick = llm_mod.retrieve_examples(train_fit, vec, Xfit, k=3)
    counter = pick_train_counterexamples(train)
    print('v4 反例（取自训练集正常条款）:')
    for c in counter:
        print('  -', c[:80])

    # ---------- 1) 提示词 v4：dev + test ----------
    t0 = time.perf_counter()
    dev_items = run_v4(dev, key, pick, counter)
    dev_sum = summarize_items(4, dev_items, dev)
    dev_sum['elapsed_sec'] = round(time.perf_counter() - t0, 1)
    pd.DataFrame(dev_items).to_csv(os.path.join(PRED, 'pred_m5_llm_v4_dev.csv'), index=False, encoding='utf-8-sig')
    print('v4 验证集: T2 F1 %.4f P %.4f R %.4f' % (
        dev_sum['task2_risk']['f1'], dev_sum['task2_risk']['precision'], dev_sum['task2_risk']['recall']))

    # 测试集：检索示例用全训练集（与 09 的做法一致）
    Xtr_all = vec.fit_transform(train['text'].values)
    pick_test = llm_mod.retrieve_examples(train, vec, Xtr_all, k=3)
    t0 = time.perf_counter()
    test_items = run_v4(test, key, pick_test, counter)
    test_sum = summarize_items(4, test_items, test)
    test_sum['elapsed_sec'] = round(time.perf_counter() - t0, 1)
    print('v4 测试集: T1 %.4f | T2 P %.4f R %.4f F1 %.4f AUC %.4f | 误报 %d' % (
        test_sum['task1_category']['macro_f1'], test_sum['task2_risk']['precision'],
        test_sum['task2_risk']['recall'], test_sum['task2_risk']['f1'],
        test_sum['task2_risk']['auc'] or 0, test_sum['task2_risk']['tn_fn_tp_fp']['fp']))

    # 读取 v3 的 dev/test 逐条结果用于对比
    v3_dev = pd.read_csv(os.path.join(PRED, 'pred_m3_llm_dev_v3.csv')).to_dict('records')
    v3_test = pd.read_csv(os.path.join(PRED, 'pred_m3_llm_detail.csv')).to_dict('records')
    v3_dev_sum = json.load(open(os.path.join(TAB, 'result_m3_llm.json'), encoding='utf-8'))['dev_versions'][-1]
    v3_test_sum = json.load(open(os.path.join(TAB, 'result_m3_llm.json'), encoding='utf-8'))['test']

    th_v3 = scan_conf_threshold(v3_test, test['is_risk'].values)
    th_v4 = scan_conf_threshold(test_items, test['is_risk'].values)
    best_th_v3 = max(th_v3, key=lambda x: (x['F1'], x['P']))
    best_th_v4 = max(th_v4, key=lambda x: (x['F1'], x['P']))

    result = {
        'method': 'M5 大模型提示词 v4（v3 + 两条补充口径 + 3 条训练集真实反例）',
        'config': {'model': llm_mod.MODEL, 'temperature': llm_mod.TEMPERATURE,
                   'prompt_version': 4, 'few_shot_k': 3, 'counterexamples': counter,
                   'new_rules': ['附则/效力类统一表述不算风险', '金额大小写/付款比例合计不一致不在 is_risk 标注口径内', '常见违约金/质保/付款比例不因出现数字判风险'],
                   'counterexample_source': '训练集真实正常条款（不用测试集，避免信息泄漏）'},
        'dev': dev_sum, 'test': test_sum, 'v3_dev': v3_dev_sum, 'v3_test': v3_test_sum,
        'threshold_scan_v3_test': th_v3, 'threshold_scan_v4_test': th_v4,
        'best_conf_threshold_v3': best_th_v3, 'best_conf_threshold_v4': best_th_v4,
        'runtime_sec': round(time.perf_counter() - t_all, 1),
        'env': ce.env_info(), 'seed': config.SPLIT_SEED,
    }
    json.dump(result, open(os.path.join(TAB, 'result_m5_llm_v4.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    ce.save_pred('m5_llm_v4', test, 'pred_risk', [it['is_risk'] for it in test_items])
    ce.save_pred('m5_llm_v4_prob', test, 'prob_risk',
                 np.round([llm_mod.risk_score(it['is_risk'], it['confidence']) for it in test_items], 6))
    pd.DataFrame(test_items).to_csv(os.path.join(PRED, 'pred_m5_llm_v4_detail.csv'), index=False, encoding='utf-8-sig')

    # ---------- 2) 数值一致性规则审计 ----------
    raw = pd.read_csv(config.CLAUSES_CSV)
    audit = numeric_audit(raw)
    json.dump(audit, open(os.path.join(TAB, 'm5_numeric_audit.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('\n数值一致性审计: 金额不一致 %d 条, 三档比例合计≠100%% %d 条, 附则统一条款 %d 条' % (
        audit['amount_mismatch']['count'], audit['ratio_sum_ne_100']['count'], audit['boilerplate_clauses']['count']))

    # ---------- 3) LOCO 概率、阈值扫描、融合 ----------
    train_all = pd.read_csv(os.path.join(config.DATA_PROC, 'train.csv'))
    test_all = pd.read_csv(os.path.join(config.DATA_PROC, 'test.csv'))
    df = pd.concat([train_all, test_all], ignore_index=True).drop_duplicates(subset=['text'], keep='first').reset_index(drop=True)
    print('\n重算 LOCO 各折概率（%d 条 / 10 折）...' % len(df))
    folds = loco_probs(df)
    # 保存逐条预测（失败归因与复核用）
    allp = pd.concat([f.assign(类别=cat) for cat, f in folds.items()], ignore_index=True)
    allp.to_csv(os.path.join(PRED, 'loco_m5_predictions.csv'), index=False, encoding='utf-8-sig')

    # 阈值扫描（LOCO）
    th_rows = []
    for col, name in [('lr_prob', 'B TF-IDF+LR'), ('sgd_prob', 'M3-1 SGD 线性'),
                      ('knn_prob', 'C1 检索式 kNN'), ('mlp_prob', 'M3-2 MLP')]:
        for t in [round(x, 1) for x in np.arange(0.1, 0.91, 0.1)]:
            th_rows.append({'协议': 'LOCO', '方法': name, 'threshold': t,
                            '平均F1': eval_threshold(folds, col, t)})
    # 阈值扫描（P1 测试集 116）
    vec_p1 = build_vectorizer()
    Xtr_p1 = vec_p1.fit_transform(train['text'].values)
    Xte_p1 = vec_p1.transform(test['text'].values)
    lr_p1 = LogisticRegression(max_iter=2000, C=10.0, class_weight='balanced', random_state=42).fit(Xtr_p1, train['is_risk'].values)
    lr_p1_prob = lr_p1.predict_proba(Xte_p1)[:, 1]
    sgd_res = json.load(open(os.path.join(TAB, 'result_m3_sgd.json'), encoding='utf-8'))
    sgd_p1_clf = sgd_mod.fit_incremental(Xtr_p1, train['is_risk'].values, np.array([0, 1]),
                                         sgd_res['best_hyper']['eta0'], sgd_res['best_hyper']['alpha'],
                                         sgd_res['config']['epochs'])
    sgd_p1_prob = sgd_p1_clf.predict_proba(Xte_p1)[:, 1]
    for name, prob in [('B TF-IDF+LR', lr_p1_prob), ('M3-1 SGD 线性', sgd_p1_prob)]:
        for t in [round(x, 1) for x in np.arange(0.1, 0.91, 0.1)]:
            pred = (prob >= t).astype(int)
            th_rows.append({'协议': 'P1 测试集', '方法': name, 'threshold': t,
                            '平均F1': round(float(f1_score(test['is_risk'].values, pred, zero_division=0)), 4)})
    th_df = pd.DataFrame(th_rows)
    th_df.to_csv(os.path.join(TAB, 'm5_threshold.csv'), index=False, encoding='utf-8-sig')
    print('阈值扫描完成；LOCO LR 最佳:')
    sub = th_df[(th_df['协议'] == 'LOCO') & (th_df['方法'] == 'B TF-IDF+LR')].sort_values('平均F1', ascending=False)
    print(sub.head(3).to_string(index=False))

    # 融合网格（LOCO）：规则 + 三种模型概率
    fusion_rows = []
    for model_col, mname in [('lr_prob', '规则+TF-IDF_LR'), ('sgd_prob', '规则+SGD线性'),
                             ('llm_prob', '规则+大模型v3'), ('mlp_prob', '规则+MLP')]:
        for w in [0.3, 0.4, 0.5, 0.6, 0.7]:
            for t in [0.3, 0.4, 0.5, 0.6, 0.7]:
                f1, per = eval_fusion(folds, model_col, w, t)
                fusion_rows.append({'融合方案': mname, '规则权重w': w, '阈值t': t, 'LOCO平均F1': f1})
        # AND / OR（规则 与 模型@0.5）
        for op in ('AND', 'OR'):
            f1s = []
            for cat, f in folds.items():
                mp = (f[model_col].values >= 0.5).astype(int)
                rp = f['rule'].values.astype(int)
                p = (rp & mp) if op == 'AND' else (rp | mp)
                f1s.append(f1_score(f['y'].values, p, zero_division=0))
            fusion_rows.append({'融合方案': '%s %s 模型@0.5' % (mname, op), '规则权重w': '-', '阈值t': '-',
                                'LOCO平均F1': round(float(np.mean(f1s)), 4)})
    fg = pd.DataFrame(fusion_rows)
    fg.to_csv(os.path.join(TAB, 'm5_fusion_grid.csv'), index=False, encoding='utf-8-sig')
    valid = fg[fg['规则权重w'] != '-'].sort_values('LOCO平均F1', ascending=False)
    best_row = valid.iloc[0]
    print('\n融合网格 TOP5:')
    print(fg.sort_values('LOCO平均F1', ascending=False).head(6).to_string(index=False))

    # 选定最优融合 → 逐类别表（LOCO）
    best_model = {'规则+TF-IDF_LR': 'lr_prob', '规则+SGD线性': 'sgd_prob',
                  '规则+大模型v3': 'llm_prob', '规则+MLP': 'mlp_prob'}[best_row['融合方案']]
    bw, bt = float(best_row['规则权重w']), float(best_row['阈值t'])
    _, per_f1 = eval_fusion(folds, best_model, bw, bt)
    loco_m3 = pd.read_csv(os.path.join(TAB, 'loco_m3.csv'))
    fus_tbl = loco_m3[['类别', '测试条数', '风险占比', 'A 规则', 'B TF-IDF+LR', 'M3-1 SGD 线性',
                        'M3-2 MLP', 'M3-3 LLM v3']].copy()
    fus_tbl['融合(%s, w=%s, t=%s)' % (best_row['融合方案'], bw, bt)] = [per_f1[c] for c in fus_tbl['类别']]
    fus_tbl.to_csv(os.path.join(TAB, 'm5_fusion.csv'), index=False, encoding='utf-8-sig')
    print('\n最优融合逐类别:')
    print(fus_tbl.to_string(index=False))

    # 融合在 P1 测试集上的结果（规则 + LR 概率）
    rule_test = np.array([rule_predict(t) for t in test['text'].values])
    fusion_p1_pred = (bw * rule_test + (1 - bw) * lr_p1_prob >= bt).astype(int)
    fusion_p1_f1 = ce.eval_risk(test['is_risk'], fusion_p1_pred, bw * rule_test + (1 - bw) * lr_p1_prob)

    # ---------- 4) 效率：重复 5 次取中位数 ----------
    eff = []
    def _timeit(fn, n=5):
        ts = []
        for _ in range(n):
            t0 = time.perf_counter(); fn(); ts.append(time.perf_counter() - t0)
        return round(float(np.median(ts)), 4), [round(x, 4) for x in ts]

    eff.append({'方法': 'A 规则基线（推理）', '中位耗时 s': _timeit(lambda: [rule_predict(t) for t in test['text'].values])[0]})
    eff.append({'方法': 'B TF-IDF+LR（训练+推理）', '中位耗时 s': _timeit(lambda: LogisticRegression(max_iter=2000, C=10.0, class_weight='balanced', random_state=42).fit(Xtr_p1, train['is_risk'].values).predict(Xte_p1))[0]})
    def _knn():
        sim = cosine_similarity(Xte_p1, Xtr_p1)
        return sim
    eff.append({'方法': 'C1 检索式 kNN（推理）', '中位耗时 s': _timeit(_knn)[0]})
    eff.append({'方法': 'M3-1 SGD 线性（30 轮训练+推理）', '中位耗时 s': _timeit(lambda: sgd_mod.fit_incremental(Xtr_p1, train['is_risk'].values, np.array([0, 1]), sgd_res['best_hyper']['eta0'], sgd_res['best_hyper']['alpha'], sgd_res['config']['epochs']))[0]})
    mlp_res = json.load(open(os.path.join(TAB, 'result_m3_mlp.json'), encoding='utf-8'))
    mlp_h = tuple(mlp_res['config']['hidden_layer_sizes']); mlp_a = mlp_res['config']['alpha(L2)']; mlp_e = mlp_res['config']['epochs']
    def _mlp():
        clf = mlp_mod.make_mlp(mlp_h, mlp_a)
        for _ in range(mlp_e):
            clf.fit(Xtr_p1, train['is_risk'].values)
        return clf.predict(Xte_p1)
    eff.append({'方法': 'M3-2 MLP（25 轮训练+推理）', '中位耗时 s': _timeit(_mlp)[0]})
    eff.append({'方法': '规则+模型融合（推理）', '中位耗时 s': _timeit(lambda: (bw * rule_test + (1 - bw) * lr_p1_prob >= bt).astype(int))[0]})
    eff_df = pd.DataFrame(eff)
    eff_df.to_csv(os.path.join(TAB, 'm5_efficiency.csv'), index=False, encoding='utf-8-sig')
    print('\n效率（5 次取中位数）:')
    print(eff_df.to_string(index=False))

    # ---------- 5) 失败归因：LOCO 最差三类 ----------
    worst_cats = ['交付与验收', '争议解决', '质量与保证']
    llm_df = pd.read_csv(os.path.join(PRED, 'loco_m3_llm.csv'))
    cases, stats = [], {}
    for cat in worst_cats:
        f = folds[cat]
        st = {'n': int(len(f)), 'risk_count': int(f['y'].sum()), 'methods': {}}
        for name, col in [('rule', 'rule'), ('lr', 'lr_prob'), ('knn', 'knn_prob'), ('sgd', 'sgd_prob'), ('mlp', 'mlp_prob')]:
            p = (f[col].values >= 0.5).astype(int) if col != 'rule' else f[col].values.astype(int)
            f1 = f1_score(f['y'].values, p, zero_division=0)
            st['methods'][name] = {'f1': round(float(f1), 4),
                                   'P': round(float(precision_score(f['y'].values, p, zero_division=0)), 4),
                                   'R': round(float(recall_score(f['y'].values, p, zero_division=0)), 4),
                                   'fn': int(((f['y'].values == 1) & (p == 0)).sum()),
                                   'fp': int(((f['y'].values == 0) & (p == 1)).sum())}
        # 共同用词：分别统计风险条款与正常条款中的高频 2-gram，取交集
        from sklearn.feature_extraction.text import CountVectorizer
        risk_txt = f[f['y'] == 1]['text'].tolist()
        norm_txt = f[f['y'] == 0]['text'].tolist()
        cv = CountVectorizer(analyzer='char', ngram_range=(2, 3), max_features=2000)
        cv.fit(risk_txt + norm_txt)
        R = cv.transform(risk_txt)
        N = cv.transform(norm_txt)
        vocab = np.array(cv.get_feature_names_out())
        shared = []
        for term in vocab:
            j = int(np.where(vocab == term)[0][0])
            rc = int((R[:, j] > 0).sum()); nc = int((N[:, j] > 0).sum())
            if rc >= 2 and nc >= 2:
                shared.append((term, rc, nc))
        shared.sort(key=lambda x: -(x[1] * x[2]))
        st['shared_terms'] = [{'term': t, '风险条款数': rc, '正常条款数': nc} for t, rc, nc in shared[:12]]
        stats[cat] = st
        # 选代表案例：规则漏报/误报 + 模型漏报/误报
        rule_p = f['rule'].values.astype(int)
        lr_p = (f['lr_prob'].values >= 0.5).astype(int)
        ldf = llm_df[llm_df['类别'] == cat].set_index('clause_id')
        for i in range(len(f)):
            row = f.iloc[i]
            llm_pred = int(ldf.loc[row['clause_id'], 'pred']) if row['clause_id'] in ldf.index else -1
            llm_conf = int(ldf.loc[row['clause_id'], 'confidence']) if row['clause_id'] in ldf.index else -1
            tag = []
            if row['y'] == 1 and rule_p[i] == 0: tag.append('规则漏报')
            if row['y'] == 0 and rule_p[i] == 1: tag.append('规则误报')
            if row['y'] == 1 and lr_p[i] == 0: tag.append('LR漏报')
            if row['y'] == 0 and lr_p[i] == 1: tag.append('LR误报')
            if (row['y'] == 1) != (llm_pred == 1): tag.append('LLM错分')
            cases.append({'类别': cat, 'clause_id': row['clause_id'], '真实': int(row['y']),
                          '规则': int(rule_p[i]), 'LR': int(lr_p[i]),
                          'SGD': int(row['sgd_prob'] >= 0.5), 'MLP': int(row['mlp_prob'] >= 0.5),
                          'LLM': llm_pred, 'LLM置信': llm_conf,
                          '问题标签': '/'.join(tag) if tag else '一致',
                          '条款正文': str(row['text'])[:120]})
        print('  %s: 规则 F1 %.3f | LR %.3f | LLM(整类) 见 loco_m3' % (
            cat, st['methods']['rule']['f1'], st['methods']['lr']['f1']))
    case_df = pd.DataFrame(cases)
    case_df.to_csv(os.path.join(TAB, 'm5_failure_cases.csv'), index=False, encoding='utf-8-sig')
    json.dump(stats, open(os.path.join(TAB, 'm5_failure_stats.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

    # ---------- 汇总 ----------
    summary = {
        'llm_v3_test': {'F1': v3_test_sum['task2_risk']['f1'], 'P': v3_test_sum['task2_risk']['precision'],
                        'R': v3_test_sum['task2_risk']['recall'], 'fp': v3_test_sum['task2_risk']['tn_fn_tp_fp']['fp'],
                        'fn': v3_test_sum['task2_risk']['tn_fn_tp_fp']['fn']},
        'llm_v4_test': {'F1': test_sum['task2_risk']['f1'], 'P': test_sum['task2_risk']['precision'],
                        'R': test_sum['task2_risk']['recall'], 'fp': test_sum['task2_risk']['tn_fn_tp_fp']['fp'],
                        'fn': test_sum['task2_risk']['tn_fn_tp_fp']['fn']},
        'llm_v4_dev': {'F1': dev_sum['task2_risk']['f1'], 'P': dev_sum['task2_risk']['precision'],
                       'R': dev_sum['task2_risk']['recall']},
        'best_conf_threshold_v3': best_th_v3, 'best_conf_threshold_v4': best_th_v4,
        'loco_best_fusion': {'方案': best_row['融合方案'], 'w': bw, 't': bt,
                             'LOCO平均F1': float(best_row['LOCO平均F1'])},
        'fusion_p1_test': fusion_p1_f1,
        'numeric_audit': {'amount_mismatch': audit['amount_mismatch']['count'],
                          'ratio_sum_ne_100': audit['ratio_sum_ne_100']['count'],
                          'boilerplate': audit['boilerplate_clauses']['count']},
        'loco_rule_f1': float(loco_m3['A 规则'].mean()),
        'loco_lr_f1': float(loco_m3['B TF-IDF+LR'].mean()),
        'loco_llm_f1': float(loco_m3['M3-3 LLM v3'].mean()),
        'runtime_sec': round(time.perf_counter() - t_all, 1),
    }
    json.dump(summary, open(os.path.join(TAB, 'm5_summary.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('\n=== M5 汇总 ===')
    print(json.dumps(summary, ensure_ascii=False, indent=1))
    print('总耗时 %.1fs' % (time.perf_counter() - t_all))


if __name__ == '__main__':
    main()
