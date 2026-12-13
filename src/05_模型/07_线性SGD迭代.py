# -*- coding: utf-8 -*-
"""M3 候选模型一：字符 n-gram + 线性模型（SGD 对数损失，按 epoch 增量训练）。

与 M2 方法 B 的关系：
    同一个特征入口（preprocess.build_vectorizer）、同一个"逻辑回归"家族；
    区别在于**优化方式**——M2 的 LogisticRegression 是一次性全批优化（lbfgs），
    训练过程中看不到任何中间状态；这里换成 SGD + partial_fit 逐 mini-batch 更新，
    于是可以记录"每个 epoch 的训练损失 / 验证损失 / 验证 F1 / 验证 AUC"，
    满足 M3"训练与验证曲线、关键指标随迭代变化"的要求，而不是画一张编出来的曲线。

训练协议（三个候选模型共用）：
    1) 训练集 426 条 → common_eval.dev_split() 再切 340 训练 / 86 验证（分层，seed=42）；
       曲线与超参选择只用这 340 / 86，测试集一次都不碰。
    2) 用验证集选超参（eta0、alpha 网格），选出后**在全训练集 426 条上重训**，
       再在测试集 116 条上评一次，得到表 3-1 / 3-3 最终指标。

输入：
    data/processed/train.csv、test.csv
输出：
    outputs/tables/result_m3_sgd.json   指标 + 超参 + 网格搜索结果 + 环境 + 耗时
    outputs/tables/m3_history_sgd.csv   逐 epoch 曲线数据（画图与附录 B 用）
    outputs/predictions/pred_m3_sgd.csv / pred_m3_sgd_prob.csv

用法：
    python src/05_模型/07_线性SGD迭代.py
"""
import os
import sys
import time
import itertools

import numpy as np
import pandas as pd

sys.stdout.reconfigure(encoding='utf-8')

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce
from preprocess import build_vectorizer   # 统一预处理入口（M2 固化，本周不改特征）

CATS = config.CLAUSE_CATEGORIES
T2B_LABELS = ['无'] + config.RISK_TYPES

EPOCHS = 30          # 迭代轮数：验证损失在 20 轮后基本走平，30 轮留出观察余量
BATCH = 32           # 批大小：426 条 / 32 ≈ 每轮 11 个 mini-batch
SEED = 42
# 网格：学习率 × L2 正则强度（小样本线性模型的常用搜索范围）
GRID_ETA0 = [0.01, 0.03, 0.1]
GRID_ALPHA = [1e-6, 1e-5, 1e-4]


def make_sgd(eta0, alpha, seed=SEED):
    """构造 SGD 分类器（对数损失 + L2 正则，学习率恒定）。

    输入：eta0 初始学习率；alpha L2 惩罚系数；seed 随机种子
    输出：sklearn.linear_model.SGDClassifier（未 fit）
    说明：max_iter=1、tol=None —— 每次 partial_fit 只做一轮，轮次由外层循环控制，
          这样"epoch"才是我们自己定义的、可记录的一段完整数据遍历。
    """
    from sklearn.linear_model import SGDClassifier
    return SGDClassifier(loss='log_loss', penalty='l2', alpha=alpha,
                         learning_rate='constant', eta0=eta0,
                         max_iter=1, tol=None, random_state=seed)


def train_epochs(X, y, val_X, val_y, eta0, alpha, epochs=EPOCHS, batch=BATCH, seed=SEED):
    """按 epoch 训练一个二分类 SGD，并逐轮记录训练/验证曲线。

    输入：
        X, y        —— 训练部分的特征（稀疏矩阵）与标签（0/1）
        val_X,val_y —— 验证部分
        eta0, alpha —— 学习率与 L2 系数
        epochs      —— 总轮数；batch —— mini-batch 大小
    输出：(clf, history)
        history —— list[dict]，每轮一行：epoch / train_loss / val_loss / val_f1 / val_auc / sec
    说明：train_loss 与 val_loss 都是对数损失（与 M2 的"风险识别"口径一致）；
          学习率恒定不衰减——样本只有 340 条，衰减曲线没有意义，反而让曲线难以比较。
    """
    from sklearn.metrics import log_loss, f1_score, roc_auc_score

    clf = make_sgd(eta0, alpha, seed)
    classes = np.array([0, 1])
    rng = np.random.default_rng(seed)
    history = []
    for ep in range(1, epochs + 1):
        t0 = time.perf_counter()
        order = rng.permutation(len(y))
        for s in range(0, len(order), batch):
            idx = order[s:s + batch]
            clf.partial_fit(X[idx], y[idx], classes=classes)
        p_tr = clf.predict_proba(X)[:, 1]
        p_va = clf.predict_proba(val_X)[:, 1]
        row = {
            'epoch': ep,
            'train_loss': round(float(log_loss(y, p_tr, labels=[0, 1])), 6),
            'val_loss': round(float(log_loss(val_y, p_va, labels=[0, 1])), 6),
            'val_f1': round(float(f1_score(val_y, (p_va >= 0.5).astype(int), zero_division=0)), 4),
            'val_auc': round(float(roc_auc_score(val_y, p_va)), 4),
            'sec': round(time.perf_counter() - t0, 4),
        }
        history.append(row)
    return clf, history


def search_hyper(fit_X, fit_y, dev_X, dev_y):
    """在验证集上搜 (eta0, alpha)，返回最优组合与完整搜索结果。

    输入：fit_* 训练部分；dev_* 验证部分
    输出：(best, rows)
        best —— dict(eta0, alpha, val_f1, val_auc, val_loss)
        rows —— list[dict]，每个组合一行（写进 json，作为 2.2.3 节的"预实验依据"）
    选择规则：先看验证集 T2 F1，再比 AUC，最后看验证损失（越小越好）。
    """
    rows = []
    for eta0, alpha in itertools.product(GRID_ETA0, GRID_ALPHA):
        _, hist = train_epochs(fit_X, fit_y, dev_X, dev_y, eta0, alpha)
        last = hist[-1]
        rows.append({'eta0': eta0, 'alpha': alpha, 'val_f1': last['val_f1'],
                     'val_auc': last['val_auc'], 'val_loss': last['val_loss'],
                     'epochs': EPOCHS})
        print('  搜索 eta0=%-5s alpha=%-7s -> val F1 %.4f AUC %.4f loss %.4f'
              % (eta0, alpha, last['val_f1'], last['val_auc'], last['val_loss']))
    best = sorted(rows, key=lambda r: (-r['val_f1'], -r['val_auc'], r['val_loss']))[0]
    return best, rows


def fit_incremental(X, y, classes, eta0, alpha, epochs=EPOCHS, batch=BATCH, seed=SEED):
    """用 partial_fit 逐轮训练（支持二分类与多分类），返回训练好的分类器。

    输入：
        X, y    —— 训练特征与标签（y 可以是 0/1，也可以是 11 类字符串）
        classes —— 标签全集（partial_fit 必需；多分类时否则会报“新类别”）
        eta0/alpha/epochs/batch —— 与 train_epochs 完全一致
    输出：已训练的分类器
    说明：T1/T2b 两个头部与风险头部**用同一套训练协议**（同一超参、同一轮数与批大小），
          不用 sklearn 的 fit(max_iter=...) 另开一套，免得多类头“轮数不同”造成不公平。
    """
    clf = make_sgd(eta0, alpha, seed)
    rng = np.random.default_rng(seed)
    for ep in range(epochs):
        order = rng.permutation(len(y))
        for s in range(0, len(order), batch):
            idx = order[s:s + batch]
            clf.partial_fit(X[idx], y[idx], classes=classes)
    return clf


def fit_predict(Xtr, ytr, Xte, eta0, alpha, epochs, seed=SEED):
    """在给定训练集上训练指定轮数，返回测试集预预测与正类概率。

    输入：Xtr/ytr 训练矩阵与标签；Xte 测试矩阵；eta0/alpha 超参；epochs 轮数
    输出：(pred, prob) —— 0/1 预测与正类概率
    """
    clf = fit_incremental(Xtr, ytr, np.array([0, 1]), eta0, alpha, epochs, seed=seed)
    return clf.predict(Xte), clf.predict_proba(Xte)[:, 1]


def main():
    t_all = time.perf_counter()
    train, test = ce.load()
    idx_fit, idx_dev = ce.dev_split(train, seed=SEED)
    print('训练集 %d 条 -> 训练部分 %d / 验证部分 %d；测试集 %d 条（只在最后评一次）'
          % (len(train), len(idx_fit), len(idx_dev), len(test)))

    vec = build_vectorizer()
    Xall = vec.fit_transform(train['text'].values)      # 向量化只 fit 训练集
    Xte = vec.transform(test['text'].values)
    y = train['is_risk'].values

    # ---------- 1) 验证集上选超参 + 记录曲线 ----------
    t0 = time.perf_counter()
    best, grid_rows = search_hyper(Xall[idx_fit], y[idx_fit], Xall[idx_dev], y[idx_dev])
    print('最优超参：eta0=%s alpha=%s（验证 F1 %.4f）' % (best['eta0'], best['alpha'], best['val_f1']))

    # 用最优超参重跑一遍，留下可画图的曲线（最后一轮 = 选型时的那条）
    _, history = train_epochs(Xall[idx_fit], y[idx_fit], Xall[idx_dev], y[idx_dev],
                              best['eta0'], best['alpha'])
    t_curve = time.perf_counter() - t0

    # ---------- 2) 全训练集重训，测试集评一次 ----------
    t0 = time.perf_counter()
    pred, prob = fit_predict(Xall, y, Xte, best['eta0'], best['alpha'], EPOCHS)
    t_final = time.perf_counter() - t0

    result = {'method': 'M3-1 字符 n-gram + 线性模型（SGD, log_loss）'}
    result['config'] = {'analyzer': 'char_wb', 'ngram_range': [2, 4],
                        'n_features': int(Xall.shape[1]),
                        'eta0': best['eta0'], 'alpha': best['alpha'],
                        'batch': BATCH, 'epochs': EPOCHS,
                        'learning_rate': 'constant', 'optimizer': 'SGD',
                        'loss': 'log_loss(交叉熵)', 'l2': best['alpha'],
                        'params': int(Xall.shape[1]) + 1}
    result['protocol'] = {'fit_part': int(len(idx_fit)), 'dev_part': int(len(idx_dev)),
                          'final_train': int(len(train)), 'test': int(len(test)),
                          'dev_seed': SEED, 'note': '曲线用 340/86；最终指标用 426 重训 + 116 测试'}
    result['task2_risk'] = ce.eval_risk(test['is_risk'], pred, prob)
    result['history'] = history
    result['hyper_search'] = grid_rows
    result['best_hyper'] = best
    result['runtime_sec'] = round(time.perf_counter() - t_all, 3)
    result['runtime_detail'] = {'vectorize_sec': round(t_curve, 3), 'search_and_curve_sec': round(t_curve, 3),
                                'final_fit_sec': round(t_final, 3),
                                'per_epoch_sec': round(float(np.mean([h['sec'] for h in history])), 4)}
    result['gpu'] = {'used': False, 'memory_mb': 0,
                     'note': 'sklearn CPU 实现，未调用 GPU；显存占用 0'}
    result['env'] = ce.env_info()
    result['seed'] = config.SPLIT_SEED

    # ---------- 3) 另外两个任务（T1 条款类型 / T2b 风险类型）----------
    # 用同一个特征与同一套 SGD 配置，只在全训练集上训一次；不作为曲线记录
    t0 = time.perf_counter()
    clf_c = fit_incremental(Xall, train['category'].values, np.array(CATS),
                            best['eta0'], best['alpha'])
    pred_c = clf_c.predict(Xte)
    result['task1_category'] = ce.eval_multi(test['category'], pred_c, CATS)
    clf_b = fit_incremental(Xall, train['risk_type'].values, np.array(T2B_LABELS),
                            best['eta0'], best['alpha'])
    pred_b = clf_b.predict(Xte)
    result['task2b_risk_type'] = ce.eval_multi(test['risk_type'], pred_b, T2B_LABELS)
    result['runtime_detail']['extra_tasks_sec'] = round(time.perf_counter() - t0, 3)

    # ---------- 4) 落盘 ----------
    ce.dump('m3_sgd', result)
    ce.save_pred('m3_sgd', test, 'pred_risk', pred)
    ce.save_pred('m3_sgd_prob', test, 'prob_risk', np.round(prob, 6))
    ce.save_pred('m3_sgd_category', test, 'pred_category', pred_c)
    pd.DataFrame(history).to_csv(os.path.join(config.TABLES, 'm3_history_sgd.csv'),
                                 index=False, encoding='utf-8-sig')
    pd.DataFrame(grid_rows).to_csv(os.path.join(config.TABLES, 'm3_sgd_grid.csv'),
                                   index=False, encoding='utf-8-sig')

    r1, r2, r3 = result['task1_category'], result['task2_risk'], result['task2b_risk_type']
    print('=== 候选一：SGD 线性模型 ===')
    print('超参 eta0=%s alpha=%s | 特征 %d 维 | 参数 %d 个'
          % (best['eta0'], best['alpha'], Xall.shape[1], result['config']['params']))
    print('T1 条款类型 macro-F1 %.4f | acc %.4f' % (r1['macro_f1'], r1['accuracy']))
    print('T2 风险识别 P %.4f R %.4f F1 %.4f AUC %.4f | %s'
          % (r2['precision'], r2['recall'], r2['f1'], r2['auc'] or 0, r2['tn_fn_tp_fp']))
    print('T2b 风险类型 macro-F1 %.4f' % r3['macro_f1'])
    print('训练曲线：%d 轮，训练损失 %.4f -> %.4f，验证损失 %.4f -> %.4f'
          % (len(history), history[0]['train_loss'], history[-1]['train_loss'],
             history[0]['val_loss'], history[-1]['val_loss']))
    print('总耗时 %.2f s（选超参 %.2f s / 全量重训 %.2f s / 另两个任务 %.2f s）'
          % (result['runtime_sec'], t_curve, t_final, result['runtime_detail']['extra_tasks_sec']))


if __name__ == '__main__':
    main()
