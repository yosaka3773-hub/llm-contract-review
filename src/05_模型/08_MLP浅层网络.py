# -*- coding: utf-8 -*-
"""M3 候选模型二：字符 n-gram + 浅层神经网络（MLP，1 个隐层 + ReLU + Adam）。

与候选一的关系：
    输入完全相同（同一 preprocess.build_vectorizer 产出的 9752 维字符 n-gram TF-IDF），
    区别只在"函数形式"：候选一是线性决策边界，这里是 隐层 128 → ReLU → 输出 的浅层网络，
    能拟合特征之间的交互（例如"上不封顶" + "违约金" 同时出现时的放大效应）。

为什么不用 CNN / BERT：
    本机环境边界（PROJECT_SPEC §8）不含 torch / transformers，装它们会连带升级
    numpy / protobuf 等承重墙依赖，可能弄坏用户已有的其它项目；而训练集只有 426 条，
    从零训 CNN 或微调 BERT 都不可行。MLP 是"在本机现有依赖内能真正训练起来的最小神经网络"，
    且 sklearn 的 warm_start 支持按 epoch 逐轮训练，可以拿到真实的训练/验证曲线。

训练协议：与 07_线性SGD迭代.py 完全相同（340/86 划分、验证集选超参、全训练集重训、
    测试集只评一次），保证两个候选模型的曲线可以直接叠在一张图上比。

输入/输出：
    data/processed/train.csv、test.csv →
    outputs/tables/result_m3_mlp.json、m3_history_mlp.csv、m3_mlp_grid.csv、
    outputs/predictions/pred_m3_mlp*.csv

用法：
    python src/05_模型/08_MLP浅层网络.py
"""
import os
import sys
import time
import itertools
import warnings

import numpy as np
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce
from preprocess import build_vectorizer

CATS = config.CLAUSE_CATEGORIES
T2B_LABELS = ['无'] + config.RISK_TYPES

BATCH = 32
MAX_EPOCHS = 25        # 上限；实际由验证损失早停决定（patience=5）
PATIENCE = 5
SEED = 42
GRID_HIDDEN = [(64,), (128,), (128, 64)]
GRID_ALPHA = [1e-4, 1e-3]

# warm_start 逐轮训练时 sklearn 每轮都会警告"未收敛"，这是预期行为，屏蔽掉
from sklearn.exceptions import ConvergenceWarning            # noqa: E402
warnings.filterwarnings('ignore', category=ConvergenceWarning)


def make_mlp(hidden, alpha, seed=SEED, epochs=1):
    """构造 MLP 分类器（单次 fit 只训 epochs 轮，配合 warm_start 逐轮推进）。

    输入：hidden 隐层结构元组；alpha L2 惩罚；seed 随机种子；epochs 本次 fit 的轮数
    输出：sklearn.neural_network.MLPClassifier（未 fit）
    说明：learning_rate_init=1e-3 与 batch_size=32 是 sklearn 官方文档里对小样本的常用起点；
          solver='adam' 对小批量、稀疏输入不需要手工调学习率；shuffle=True 每轮重排。
    """
    from sklearn.neural_network import MLPClassifier
    return MLPClassifier(hidden_layer_sizes=hidden, activation='relu', solver='adam',
                         alpha=alpha, batch_size=BATCH, learning_rate_init=1e-3,
                         max_iter=epochs, warm_start=True, shuffle=True,
                         random_state=seed, tol=0.0, n_iter_no_change=MAX_EPOCHS)


def train_epochs(X, y, val_X, val_y, hidden, alpha, max_epochs=MAX_EPOCHS,
                 patience=PATIENCE, seed=SEED):
    """逐轮训练（warm_start），记录训练/验证曲线，并在验证损失上早停。

    输入：X/y 训练部分；val_X/val_y 验证部分；hidden/alpha 超参；patience 早停耐心
    输出：(clf, history, best_epoch)
        history —— 每轮 dict：epoch / train_loss / val_loss / val_f1 / val_auc / sec
        best_epoch —— 验证损失最低的那一轮（全量重训时用这个轮数）
    说明：早停只影响"选多少轮"，不改变模型结构；验证集不参与梯度计算。
    """
    from sklearn.metrics import log_loss, f1_score, roc_auc_score

    clf = make_mlp(hidden, alpha, seed)
    history, best_loss, best_epoch, bad = [], float('inf'), 1, 0
    for ep in range(1, max_epochs + 1):
        t0 = time.perf_counter()
        clf.fit(X, y)                                   # warm_start=True：接着上一轮继续
        p_tr = clf.predict_proba(X)[:, 1]
        p_va = clf.predict_proba(val_X)[:, 1]
        tr_loss = float(log_loss(y, p_tr, labels=[0, 1]))
        va_loss = float(log_loss(val_y, p_va, labels=[0, 1]))
        history.append({'epoch': ep,
                        'train_loss': round(tr_loss, 6),
                        'val_loss': round(va_loss, 6),
                        'val_f1': round(float(f1_score(val_y, (p_va >= 0.5).astype(int),
                                                       zero_division=0)), 4),
                        'val_auc': round(float(roc_auc_score(val_y, p_va)), 4),
                        'sec': round(time.perf_counter() - t0, 4)})
        if va_loss < best_loss - 1e-6:
            best_loss, best_epoch, bad = va_loss, ep, 0
        else:
            bad += 1
            if bad >= patience:
                break
    return clf, history, best_epoch


def count_params(mlp):
    """统计 MLP 的可训练参数个数（权重 + 偏置）。"""
    return int(sum(w.size for w in mlp.coefs_) + sum(b.size for b in mlp.intercepts_))


def main():
    t_all = time.perf_counter()
    train, test = ce.load()
    idx_fit, idx_dev = ce.dev_split(train, seed=SEED)
    print('训练集 %d 条 -> 训练部分 %d / 验证部分 %d；测试集 %d 条（只在最后评一次）'
          % (len(train), len(idx_fit), len(idx_dev), len(test)))

    vec = build_vectorizer()
    Xall = vec.fit_transform(train['text'].values)
    Xte = vec.transform(test['text'].values)
    y = train['is_risk'].values

    # ---------- 1) 验证集上选结构（网格搜索，早停决定轮数）----------
    t0 = time.perf_counter()
    grid_rows, best, best_hist = [], None, None
    for hidden, alpha in itertools.product(GRID_HIDDEN, GRID_ALPHA):
        _, hist, best_ep = train_epochs(Xall[idx_fit], y[idx_fit], Xall[idx_dev], y[idx_dev],
                                        hidden, alpha)
        row = {'hidden': '-'.join(str(h) for h in hidden), 'alpha': alpha,
               'epochs_run': len(hist), 'best_epoch': best_ep,
               'val_f1': hist[best_ep - 1]['val_f1'], 'val_auc': hist[best_ep - 1]['val_auc'],
               'val_loss': hist[best_ep - 1]['val_loss'],
               'sec': round(sum(h['sec'] for h in hist), 2)}
        grid_rows.append(row)
        print('  搜索 hidden=%-8s alpha=%-7s -> 轮数 %2d 验证 F1 %.4f AUC %.4f loss %.4f（%.1fs）'
              % (row['hidden'], alpha, len(hist), row['val_f1'], row['val_auc'],
                 row['val_loss'], row['sec']))
        if best is None or (row['val_f1'], row['val_auc'], -row['val_loss']) > \
                (best['val_f1'], best['val_auc'], -best['val_loss']):
            best, best_hist = row, hist
    t_search = time.perf_counter() - t0
    hidden = tuple(int(x) for x in best['hidden'].split('-'))
    print('最优结构：hidden=%s alpha=%s 早停轮数 %d（验证 F1 %.4f）'
          % (best['hidden'], best['alpha'], best['best_epoch'], best['val_f1']))

    # ---------- 2) 全训练集重训（轮数 = 验证集早停轮数），测试集评一次 ----------
    t0 = time.perf_counter()
    clf = make_mlp(hidden, best['alpha'])
    for ep in range(best['best_epoch']):
        clf.fit(Xall, y)
    pred = clf.predict(Xte)
    prob = clf.predict_proba(Xte)[:, 1]
    t_final = time.perf_counter() - t0

    result = {'method': 'M3-2 字符 n-gram + 浅层神经网络（MLP 128+ReLU, Adam）'}
    result['config'] = {'analyzer': 'char_wb', 'ngram_range': [2, 4],
                        'n_features': int(Xall.shape[1]),
                        'hidden_layer_sizes': list(hidden), 'activation': 'relu',
                        'optimizer': 'adam', 'learning_rate_init': 1e-3,
                        'alpha(L2)': best['alpha'], 'batch': BATCH,
                        'epochs': int(best['best_epoch']), 'loss': 'log_loss(交叉熵)',
                        'early_stop': '验证损失 patience=%d' % PATIENCE,
                        'params': count_params(clf)}
    result['protocol'] = {'fit_part': int(len(idx_fit)), 'dev_part': int(len(idx_dev)),
                          'final_train': int(len(train)), 'test': int(len(test)),
                          'dev_seed': SEED, 'note': '曲线用 340/86；最终指标用 426 重训 + 116 测试'}
    result['task2_risk'] = ce.eval_risk(test['is_risk'], pred, prob)
    result['history'] = best_hist
    result['hyper_search'] = grid_rows
    result['best_hyper'] = best
    result['runtime_sec'] = round(time.perf_counter() - t_all, 3)
    result['runtime_detail'] = {'search_sec': round(t_search, 3),
                                'final_fit_sec': round(t_final, 3),
                                'per_epoch_sec': round(float(np.mean([h['sec'] for h in best_hist])), 4)}
    result['gpu'] = {'used': False, 'memory_mb': 0,
                     'note': 'sklearn CPU 实现，未调用 GPU；显存占用 0（若要上 CNN/BERT 才需要 GPU）'}
    result['env'] = ce.env_info()
    result['seed'] = config.SPLIT_SEED

    # ---------- 3) T1 / T2b 两个头部（同结构、同轮数）----------
    t0 = time.perf_counter()
    clf_c = make_mlp(hidden, best['alpha'])
    for ep in range(best['best_epoch']):
        clf_c.fit(Xall, train['category'].values)
    pred_c = clf_c.predict(Xte)
    result['task1_category'] = ce.eval_multi(test['category'], pred_c, CATS)
    clf_b = make_mlp(hidden, best['alpha'])
    for ep in range(best['best_epoch']):
        clf_b.fit(Xall, train['risk_type'].values)
    pred_b = clf_b.predict(Xte)
    result['task2b_risk_type'] = ce.eval_multi(test['risk_type'], pred_b, T2B_LABELS)
    result['runtime_detail']['extra_tasks_sec'] = round(time.perf_counter() - t0, 3)

    # ---------- 4) 落盘 ----------
    ce.dump('m3_mlp', result)
    ce.save_pred('m3_mlp', test, 'pred_risk', pred)
    ce.save_pred('m3_mlp_prob', test, 'prob_risk', np.round(prob, 6))
    ce.save_pred('m3_mlp_category', test, 'pred_category', pred_c)
    pd.DataFrame(best_hist).to_csv(os.path.join(config.TABLES, 'm3_history_mlp.csv'),
                                   index=False, encoding='utf-8-sig')
    pd.DataFrame(grid_rows).to_csv(os.path.join(config.TABLES, 'm3_mlp_grid.csv'),
                                   index=False, encoding='utf-8-sig')

    r1, r2, r3 = result['task1_category'], result['task2_risk'], result['task2b_risk_type']
    print('=== 候选二：MLP 浅层网络 ===')
    print('结构 %s | L2 %.0e | %d 轮 | 参数 %d 个'
          % (best['hidden'], best['alpha'], best['best_epoch'], result['config']['params']))
    print('T1 条款类型 macro-F1 %.4f | acc %.4f' % (r1['macro_f1'], r1['accuracy']))
    print('T2 风险识别 P %.4f R %.4f F1 %.4f AUC %.4f | %s'
          % (r2['precision'], r2['recall'], r2['f1'], r2['auc'] or 0, r2['tn_fn_tp_fp']))
    print('T2b 风险类型 macro-F1 %.4f' % r3['macro_f1'])
    print('训练曲线：%d 轮，训练损失 %.4f -> %.4f，验证损失 %.4f -> %.4f（最低 %.4f @ 第 %d 轮）'
          % (len(best_hist), best_hist[0]['train_loss'], best_hist[-1]['train_loss'],
             best_hist[0]['val_loss'], best_hist[-1]['val_loss'],
             best['val_loss'], best['best_epoch']))
    print('总耗时 %.2f s（网格 %.2f s / 全量重训 %.2f s / 另两个任务 %.2f s）'
          % (result['runtime_sec'], t_search, t_final,
             result['runtime_detail']['extra_tasks_sec']))


if __name__ == '__main__':
    main()
