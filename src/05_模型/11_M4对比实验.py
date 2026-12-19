# -*- coding: utf-8 -*-
"""M4（第 14 周）对比实验：三候选模型 + 三基线在同一协议下的横向对比与跨类别重测。

做三件事（全部输出到 outputs/tables 与 outputs/predictions）：
1) 汇总 M2 三基线（A 规则 / B TF-IDF+LR / C1 kNN）与 M3 三候选（M3-1 SGD 线性 /
   M3-2 MLP / M3-3 大模型提示词 v3）在同分布测试集 116 条上的结果（数据取自各脚本 json，
   不手抄数字）→ m4_comparison.csv。
2) 汇总三种候选的初步调参记录（SGD/MLP 的网格搜索、大模型提示词 v1→v3 的验证集指标）
   → m4_tuning.csv，并给出「调参前 vs 调参后」的验证集变化。
3) 跨类别协议 LOCO（留一类别）重测：把 M3-1 SGD、M3-2 MLP、M3-3 大模型 v3 也放进
   与 M2 相同的 10 折 LOCO 协议里（同一批折、同一 F1 口径），与 A/B/C1 合并 → loco_m3.csv，
   回答「同分布下满分是模型强还是模板泄漏」以及「跨类别时谁更稳」。

输入：data/processed/train.csv、test.csv；outputs/tables/result_*.json、m3_*.json
输出：outputs/tables/m4_comparison.csv、m4_tuning.csv、loco_m3.csv、m4_summary.json
      outputs/predictions/loco_m3_llm.csv（大模型 LOCO 逐条预测）
用法：
    python src/05_模型/11_M4对比实验.py              # 完整（含大模型 LOCO，约 3~4 分钟）
    python src/05_模型/11_M4对比实验.py --no-llm     # 跳过 LLM LOCO（仅规则/线性/MLP）
"""
import os
import sys
import json
import time
import importlib.util

import numpy as np
import pandas as pd
from sklearn.metrics import f1_score

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce
from preprocess import build_vectorizer


def _load_mod(fname, modname):
    spec = importlib.util.spec_from_file_location(modname, os.path.join(HERE, fname))
    m = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(m)
    return m


sgd_mod = _load_mod('07_线性SGD迭代.py', 'm_sgd')
mlp_mod = _load_mod('08_MLP浅层网络.py', 'm_mlp')
llm_mod = _load_mod('09_大模型提示词.py', 'm_llm')
r = _load_mod('01_规则基线.py', 'm_rules')

CATS = config.CLAUSE_CATEGORIES
TAB = config.TABLES
PRED = config.PRED


def load_all():
    """与 05_跨类别泛化.py 相同的 LOCO 数据：train+test 合并按 text 去重（542 条）。"""
    train = pd.read_csv(os.path.join(config.DATA_PROC, 'train.csv'))
    test = pd.read_csv(os.path.join(config.DATA_PROC, 'test.csv'))
    df = pd.concat([train, test], ignore_index=True)
    df = df.drop_duplicates(subset=['text'], keep='first').reset_index(drop=True)
    return df


def run_loco_candidates(df, use_llm=True, limit=0):
    """对 M3-1 SGD / M3-2 MLP / M3-3 LLM v3 做与 05_跨类别泛化.py 完全相同的 10 折 LOCO。"""
    sgd_res = json.load(open(os.path.join(TAB, 'result_m3_sgd.json'), encoding='utf-8'))
    mlp_res = json.load(open(os.path.join(TAB, 'result_m3_mlp.json'), encoding='utf-8'))
    sgd_eta, sgd_alpha = sgd_res['best_hyper']['eta0'], sgd_res['best_hyper']['alpha']
    sgd_epochs = sgd_res['config']['epochs']
    mlp_hidden = tuple(mlp_res['config']['hidden_layer_sizes'])
    mlp_alpha = mlp_res['config']['alpha(L2)']
    mlp_epochs = mlp_res['config']['epochs']

    key = None
    if use_llm:
        key = llm_mod.load_key()

    rows, llm_detail = [], []
    for cat in CATS:
        tr = df[df['category'] != cat].reset_index(drop=True)
        te = df[df['category'] == cat].reset_index(drop=True)
        if te['is_risk'].nunique() < 2 or len(te) < 20:
            continue
        y_tr, y_te = tr['is_risk'].values, te['is_risk'].values
        vec = build_vectorizer()
        Xtr, Xte = vec.fit_transform(tr['text'].values), vec.transform(te['text'].values)

        # M3-1 SGD 线性
        pred_s, _ = sgd_mod.fit_predict(Xtr, y_tr, Xte, sgd_eta, sgd_alpha, sgd_epochs)
        f1_s = float(f1_score(y_te, pred_s, zero_division=0))

        # M3-2 MLP（结构与轮数取 M3 验证集选定值，全训练折重训）
        clf = mlp_mod.make_mlp(mlp_hidden, mlp_alpha)
        for _ in range(mlp_epochs):
            clf.fit(Xtr, y_tr)
        pred_m = clf.predict(Xte)
        f1_m = float(f1_score(y_te, pred_m, zero_division=0))

        rec = {'类别': cat, '测试条数': int(len(te)), '风险占比': round(float(y_te.mean()), 3),
               'M3-1 SGD 线性': round(f1_s, 4), 'M3-2 MLP': round(f1_m, 4)}

        # M3-3 大模型提示词 v3（检索示例只用该折的训练集）
        if use_llm:
            rows_te = te.copy()
            if limit:
                rows_te = rows_te.iloc[:limit]
            pick = llm_mod.retrieve_examples(tr, vec, Xtr, k=3)
            items = llm_mod.run_version(3, rows_te, key, pick_examples=pick)
            pred_l = [it['is_risk'] if it['ok'] else 0 for it in items]
            f1_l = float(f1_score(y_te[:len(rows_te)], pred_l, zero_division=0))
            rec['M3-3 LLM v3'] = round(f1_l, 4)
            for it, yt in zip(items, y_te[:len(rows_te)]):
                llm_detail.append({'类别': cat, 'clause_id': it['clause_id'], 'true': int(yt),
                                   'pred': int(it['is_risk'] if it['ok'] else 0),
                                   'confidence': it['confidence'], 'ok': it['ok'],
                                   'latency_sec': it['latency_sec']})
        rows.append(rec)
        print('  LOCO 留出 %-10s (%d 条) | 规则 %.3f | TFIDF %.3f | kNN %.3f | SGD %.3f | MLP %.3f%s'
              % (cat, len(te),
                 float(pd.read_csv(os.path.join(TAB, 'generalization.csv')).set_index('类别').loc[cat, 'A 规则']),
                 float(pd.read_csv(os.path.join(TAB, 'generalization.csv')).set_index('类别').loc[cat, 'B TF-IDF+LR']),
                 float(pd.read_csv(os.path.join(TAB, 'generalization.csv')).set_index('类别').loc[cat, 'C1 检索式 kNN']),
                 f1_s, f1_m, (' | LLM %.3f' % rec['M3-3 LLM v3']) if use_llm else ''), flush=True)
    return pd.DataFrame(rows), llm_detail


def main():
    no_llm = '--no-llm' in sys.argv
    limit = int(sys.argv[sys.argv.index('--limit') + 1]) if '--limit' in sys.argv else 0
    t_all = time.perf_counter()
    tab = TAB

    # ---------- 1) 同分布对比表（全部从 result_*.json 与 m3_summary.json 取数）----------
    rule_res = json.load(open(os.path.join(tab, 'result_rules.json'), encoding='utf-8'))
    tfidf_res = json.load(open(os.path.join(tab, 'result_tfidf.json'), encoding='utf-8'))
    knn_res = json.load(open(os.path.join(tab, 'result_knn.json'), encoding='utf-8'))
    m3sum = json.load(open(os.path.join(tab, 'm3_summary.json'), encoding='utf-8'))
    m3rows = {r['key']: r for r in m3sum['rows']}

    def _row(key, name, family, cfg, src):
        return {
            '编号': key, '方法': name, '模型族': family, '配置摘要': cfg,
            'T1 条款类型 macro-F1': src['task1_category']['macro_f1'],
            'T2 精确率': src['task2_risk']['precision'],
            'T2 召回率': src['task2_risk']['recall'],
            'T2 F1': src['task2_risk']['f1'],
            'T2 AUC': src['task2_risk']['auc'],
            'T2b 风险类型 macro-F1': src['task2b_risk_type']['macro_f1'],
        }

    comp = []
    comp.append({**_row('A', 'A 规则基线（M2）', '规则', '关键词/正则规则表，无学习；推理 0.05s',
                        rule_res), '运行/推理耗时 s': 0.050})
    comp.append({**_row('B', 'B TF-IDF+LR（M2）', '线性', 'char_wb 2~4gram + LogisticRegression(lbfgs, C=10)；0.495s',
                        tfidf_res), '运行/推理耗时 s': 0.495})
    comp.append({**_row('C1', 'C1 检索式 kNN（M2）', '检索', 'char_wb 2~4gram 余弦 top-5 投票；0.120s',
                        knn_res), '运行/推理耗时 s': 0.120})
    for key, name, fam, cfg in [
        ('m3_sgd', 'M3-1 SGD 线性（候选一）', '线性', 'char_wb 2~4gram + SGD(log_loss, eta0=0.1, alpha=1e-6, 30 轮×32)'),
        ('m3_mlp', 'M3-2 MLP 浅层网络（候选二）', '神经网络', 'char_wb 2~4gram + MLP(128-64, ReLU, Adam, 25 轮)'),
        ('m3_llm', 'M3-3 大模型提示词 v3（候选三）', '大模型', 'DeepSeek deepseek-chat，v3 少样本(检索top-3)+判定口径+置信度，temperature=0'),
    ]:
        r0 = dict(m3rows[key])
        comp.append({'编号': key, '方法': name, '模型族': fam, '配置摘要': cfg,
                     'T1 条款类型 macro-F1': r0['T1 条款类型 macro-F1'],
                     'T2 精确率': r0['T2 精确率'], 'T2 召回率': r0['T2 召回率'],
                     'T2 F1': r0['T2 F1'], 'T2 AUC': r0['T2 AUC'],
                     'T2b 风险类型 macro-F1': r0['T2b 风险类型 macro-F1'],
                     '运行/推理耗时 s': r0['运行/推理耗时 s']})
    comp_df = pd.DataFrame(comp)
    base_f1 = float(comp_df.loc[comp_df['编号'] == 'A', 'T2 F1'].values[0])
    comp_df['ΔT2F1 vs 规则基线'] = (comp_df['T2 F1'] - base_f1).round(4)
    comp_df.to_csv(os.path.join(tab, 'm4_comparison.csv'), index=False, encoding='utf-8-sig')
    print('\n同分布对比表（测试 116 条）:')
    print(comp_df[['编号', '方法', 'T1 条款类型 macro-F1', 'T2 精确率', 'T2 召回率', 'T2 F1',
                   'T2 AUC', 'T2b 风险类型 macro-F1', '运行/推理耗时 s']].to_string(index=False))

    # ---------- 2) 初步调参记录表 ----------
    tune_rows = []
    # SGD：9 组网格，按验证集 F1 排序（来自 result_m3_sgd.json）
    sgd_res = json.load(open(os.path.join(tab, 'result_m3_sgd.json'), encoding='utf-8'))
    mlp_res = json.load(open(os.path.join(tab, 'result_m3_mlp.json'), encoding='utf-8'))
    llm_res = json.load(open(os.path.join(tab, 'result_m3_llm.json'), encoding='utf-8'))
    sgd_best = sgd_res['best_hyper']
    mlp_best = mlp_res['best_hyper']
    for g in sgd_res['hyper_search']:
        tune_rows.append({'方法': 'M3-1 SGD 线性', '配置': 'eta0=%s, alpha=%s, 30轮×32' % (g['eta0'], g['alpha']),
                          '验证集 F1': g['val_f1'], '验证集 AUC': g['val_auc'],
                          '是否选定': '是' if (g['eta0'] == sgd_best['eta0'] and g['alpha'] == sgd_best['alpha']) else '',
                          '来源': 'result_m3_sgd.json'})
    for g in mlp_res['hyper_search']:
        tune_rows.append({'方法': 'M3-2 MLP', '配置': 'hidden=%s, alpha=%s, 轮数=%d' % (
            g['hidden'], g['alpha'], g['best_epoch']),
            '验证集 F1': g['val_f1'], '验证集 AUC': g['val_auc'],
            '是否选定': '是' if (g['hidden'] == mlp_best['hidden'] and g['alpha'] == mlp_best['alpha']) else '',
            '来源': 'result_m3_mlp.json'})
    for v in llm_res['dev_versions']:
        tune_rows.append({'方法': 'M3-3 大模型提示词',
                          '配置': 'v%d（%s）' % (v['prompt_version'], {1: '零样本', 2: '少样本检索top-3', 3: '少样本+判定口径+置信度+JSON'}.get(v['prompt_version'], '')),
                          '验证集 F1': v['task2_risk']['f1'], '验证集 AUC': v['task2_risk']['auc'],
                          '是否选定': '是' if v['prompt_version'] == llm_res['best_version'] else '',
                          '来源': 'result_m3_llm.json'})
    tune_df = pd.DataFrame(tune_rows)
    tune_df.to_csv(os.path.join(tab, 'm4_tuning.csv'), index=False, encoding='utf-8-sig')
    # 调参前 vs 调参后（验证集 F1）
    before_after = []
    sgd_def = next((g for g in sgd_res['hyper_search'] if g['eta0'] == 0.01 and g['alpha'] == 1e-4), sgd_res['hyper_search'][0])
    before_after.append({'方法': 'M3-1 SGD 线性', '调参前配置': 'eta0=0.01, alpha=1e-4',
                         '调参前验证F1': sgd_def['val_f1'], '调参后配置': 'eta0=%s, alpha=%s' % (sgd_best['eta0'], sgd_best['alpha']),
                         '调参后验证F1': sgd_best['val_f1'], 'Δ': round(sgd_best['val_f1'] - sgd_def['val_f1'], 4)})
    mlp_def = next((g for g in mlp_res['hyper_search'] if g['hidden'] == '64' and g['alpha'] == 0.0001), mlp_res['hyper_search'][0])
    before_after.append({'方法': 'M3-2 MLP', '调参前配置': 'hidden=64, alpha=1e-4',
                         '调参前验证F1': mlp_def['val_f1'], '调参后配置': 'hidden=%s, alpha=%s' % (mlp_best['hidden'], mlp_best['alpha']),
                         '调参后验证F1': mlp_best['val_f1'], 'Δ': round(mlp_best['val_f1'] - mlp_def['val_f1'], 4)})
    v1 = llm_res['dev_versions'][0]['task2_risk']['f1']
    v3 = llm_res['dev_versions'][-1]['task2_risk']['f1']
    before_after.append({'方法': 'M3-3 大模型提示词', '调参前配置': 'v1 零样本',
                         '调参前验证F1': v1, '调参后配置': 'v3 少样本+口径+置信度',
                         '调参后验证F1': v3, 'Δ': round(v3 - v1, 4)})
    ba_df = pd.DataFrame(before_after)
    ba_df.to_csv(os.path.join(tab, 'm4_tuning_before_after.csv'), index=False, encoding='utf-8-sig')
    print('\n初步调参前后（验证集 86 条 F1）:')
    print(ba_df.to_string(index=False))

    # ---------- 3) LOCO 跨类别重测（M3 三候选）----------
    df = load_all()
    print('\nLOCO 跨类别重测（10 折，去重后 %d 条）...' % len(df))
    loco_new, llm_detail = run_loco_candidates(df, use_llm=not no_llm, limit=limit)
    gen = pd.read_csv(os.path.join(tab, 'generalization.csv'))
    loco_all = gen.merge(loco_new, on=['类别', '测试条数', '风险占比'], how='inner')
    loco_all.to_csv(os.path.join(tab, 'loco_m3.csv'), index=False, encoding='utf-8-sig')
    if llm_detail:
        pd.DataFrame(llm_detail).to_csv(os.path.join(PRED, 'loco_m3_llm.csv'), index=False, encoding='utf-8-sig')

    summary = {}
    for c in ['A 规则', 'B TF-IDF+LR', 'C1 检索式 kNN', 'M3-1 SGD 线性', 'M3-2 MLP'] + (['M3-3 LLM v3'] if not no_llm else []):
        summary[c] = round(float(loco_all[c].mean()), 4)
    summary_min = {}
    for c in list(summary.keys()):
        idx = loco_all[c].idxmin()
        summary_min[c] = {'f1': round(float(loco_all[c].min()), 4), '类别': str(loco_all.loc[idx, '类别'])}
    out = {
        'n_folds': int(len(loco_all)),
        'n_clauses_dedup': int(len(df)),
        'n_llm_calls_loco': int(len(llm_detail)),
        'loco_mean_f1': summary,
        'loco_worst': summary_min,
        'p1_best': 'B TF-IDF+LR 与 M3-1/M3-2 并列 1.0000（同分布饱和）',
        'protocol_note': 'LOCO 与 M2 相同的 10 折：整类留出，训练集完全未见该类模板；指标为风险识别(正类=风险) F1',
        'runtime_sec': round(time.perf_counter() - t_all, 1),
    }
    json.dump(out, open(os.path.join(tab, 'm4_summary.json'), 'w', encoding='utf-8'), ensure_ascii=False, indent=1)
    print('\nLOCO 平均 F1:', summary)
    print('LOCO 最差类别:', summary_min)
    print('已输出 m4_comparison.csv / m4_tuning.csv / m4_tuning_before_after.csv / loco_m3.csv / m4_summary.json')
    print('总耗时 %.1fs' % (time.perf_counter() - t_all))


if __name__ == '__main__':
    main()
