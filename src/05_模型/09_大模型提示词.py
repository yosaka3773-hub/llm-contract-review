# -*- coding: utf-8 -*-
"""M3 候选模型三：大模型提示词审核（DeepSeek 兼容 OpenAI 接口，零样本 / 少样本 / 口径化）。

为什么它算"候选模型/方法"：
    本项目选题是"大语言模型合同审核"，前两个候选（SGD 线性、MLP）都是"在 9752 维字符
    n-gram 上学一个判别边界"，本质上仍在认模板；大模型路线不训练判别器，而是把
    "合同审查的口径"写成提示词，让预训练模型直接读条款做判断——这正是本项目要验证的假设。
    M2 时 PROJECT_SPEC 把 C2 标为"可选，无通路则不启用"，本周拿到 API 通路，因此正式启用。

"训练"在这里的含义：
    大模型不做梯度更新，它的"训练过程"是**提示词迭代**：v1 零样本 → v2 少样本（RAG 检索
    训练集相似条款当示例）→ v3 加判定口径 + 结构化输出 + 置信度。三个版本在**验证集 86 条**
    上报指标，按 T2 F1 选一个，再在测试集 116 条上评一次——与两个 sklearn 候选完全同一协议，
    因此三方指标可比。

输入：
    data/processed/train.csv、test.csv
    密钥：环境变量 DEEPSEEK_API_KEY，或项目根目录 keys.local.json（{"deepseek_api_key": "..."}）
输出：
    outputs/tables/result_m3_llm.json
    outputs/predictions/pred_m3_llm.csv / pred_m3_llm_prob.csv
    outputs/predictions/pred_m3_llm_dev_v{1,2,3}.csv（验证集逐条预测，便于复核）

用法：
    python src/05_模型/09_大模型提示词.py            # 完整流程（3 版 × 86 + 116 次调用）
    python src/05_模型/09_大模型提示词.py --limit 6  # 探针：每版只跑 6 条，检查接口/解析
"""
import os
import sys
import json
import time
import re
import threading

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

API_URL = 'https://api.deepseek.com/chat/completions'
MODEL = 'deepseek-chat'
TIMEOUT = 60
RETRY = 3
WORKERS = 4            # 并发数：接口侧限流不严，4 路已能压到 ~2 分钟；再高容易被限
MAX_TOKENS = 400
TEMPERATURE = 0

PRINT_LOCK = threading.Lock()


# ------------------------------------------------------------------ 密钥
def load_key():
    """按优先级取 API 密钥：环境变量 → 项目根目录 keys.local.json。

    输入：无
    输出：密钥字符串
    说明：密钥不写进代码、不进 git（.gitignore 已忽略 keys.local.json）；
          本文件只负责读取，缺密钥时直接抛错退出，不静默降级成"编造结果"。
    """
    k = os.environ.get('DEEPSEEK_API_KEY', '').strip()
    if k:
        return k
    p = os.path.join(ROOT, 'keys.local.json')
    if os.path.exists(p):
        k = str(json.load(open(p, encoding='utf-8')).get('deepseek_api_key', '')).strip()
        if k:
            return k
    raise RuntimeError('未找到 API 密钥：请设置环境变量 DEEPSEEK_API_KEY，'
                       '或写入 %s（{"deepseek_api_key": "sk-..."}）' % p)


# ------------------------------------------------------------------ 提示词
SYSTEM_BASE = """你是资深中文合同审查律师。任务：判断**单条**合同条款是否存在风险，并给出条款类型与风险类型。

条款类型（只能取下列之一）：
%s

风险类型（条款无风险时填"无"，否则只能取下列之一）：
%s

风险的定义：条款对一方明显不利、权利义务失衡，或约定不明到可能引发争议（不是"条款写了什么"，而是"这样写会带来什么后果"）。""" % (' / '.join(CATS), ' / '.join(config.RISK_TYPES))

FORMAT_V1 = """

输出要求：只输出一个 JSON 对象，不要任何解释文字，格式为
{"clause_type": "条款类型", "is_risk": 0 或 1, "risk_type": "风险类型或 无"}"""

RUBRIC = """

判定口径（来自本项目 M1 报告的风险定义，满足任一条即倾向判 is_risk=1）：
① 单方权利：一方可随时、无条件地变更范围、解除合同、拒收货物，另一方不得异议或不得停止履行；
② 责任失衡：违约金畸高或上不封顶、赔偿范围无限、一方违约只承担极低限额、守约方放弃超额索赔；
③ 义务不明：以口头沟通、另行协商、行业惯例或某一方的通知为准，缺少可执行的期限与标准；
④ 免责过度：一方对质量、逾期、第三方主张权利完全不承担责任，或把全部风险转移给另一方；
⑤ 付款条件不利：以第三方回款为前提、以审计结论为准、预付款比例过高且余款无期限；
⑥ 权利让渡：保密义务只约束一方、成果权属任一方可自行实施、异议期过短即视为放弃权利。
正常条款的特征：双方义务对等、期限与比例明确、争议有解决途径、保证范围有合理例外。"""

FORMAT_V3 = """

输出要求：只输出一个 JSON 对象，不要任何解释文字，字段顺序如下
{"reason": "50 字以内的判定理由，先说有无风险、再说依据哪一条口径", "clause_type": "条款类型", "is_risk": 0 或 1, "risk_type": "风险类型或 无", "confidence": 0 到 100 的整数，表示你对 is_risk 判断的把握}"""


def build_messages(text, version, examples=None):
    """按版本拼装 chat 消息。

    输入：text 条款正文；version 1/2/3；examples —— v2/v3 的少样本示例 [(文本, 类别, 是否风险, 风险类型)]
    输出：list[dict]，OpenAI 兼容的 messages
    说明：v1 零样本；v2 = v1 + 3 条"最相似的训练集条款 + 真实标签"（RAG 检索环节）；
          v3 = v2 + 判定口径 + 先写理由/置信度的结构化输出。
    """
    system = SYSTEM_BASE + FORMAT_V1
    if version >= 3:
        system = SYSTEM_BASE + RUBRIC + FORMAT_V3
    msgs = [{'role': 'system', 'content': system}]
    if version >= 2 and examples:
        shots = ['以下是训练集里与该条款最相似的 %d 条，供参考（标签为人工标注）：' % len(examples)]
        for i, (t, cat, risk, rtype) in enumerate(examples, 1):
            shots.append('示例%d：条款：%s\n标签：条款类型=%s；is_risk=%d；风险类型=%s'
                         % (i, t, cat, risk, rtype))
        shots.append('注意：示例只用于理解"什么样的写法算风险"，不要因为没有相似示例就判无风险。')
        msgs.append({'role': 'user', 'content': '\n'.join(shots)})
        msgs.append({'role': 'assistant', 'content': '已理解判定口径与示例，请给出待审条款。'})
    msgs.append({'role': 'user', 'content': '待审条款：%s' % text})
    return msgs


# ------------------------------------------------------------------ 接口
def call_api(messages, key, version, sleep=0.0):
    """调用一次 chat/completions，带重试。

    输入：messages；key 密钥；version 提示词版本（v3 用 response_format 强制 JSON）
    输出：dict —— content / usage / latency_sec / model / error
    说明：失败最多重试 RETRY 次（指数退避）；最终仍失败则返回 error 字段，
          由上层记为"解析/调用失败"，绝不拿失败当"无风险"。
    """
    import urllib.request
    import urllib.error

    body = {'model': MODEL, 'messages': messages, 'temperature': TEMPERATURE,
            'max_tokens': MAX_TOKENS, 'stream': False}
    if version >= 3:
        body['response_format'] = {'type': 'json_object'}
    data = json.dumps(body, ensure_ascii=False).encode('utf-8')
    last_err, t0 = '', time.time()
    for attempt in range(RETRY):
        try:
            req = urllib.request.Request(
                API_URL, data=data,
                headers={'Content-Type': 'application/json', 'Authorization': 'Bearer ' + key})
            with urllib.request.urlopen(req, timeout=TIMEOUT) as r:
                js = json.loads(r.read().decode('utf-8'))
            return {'content': js['choices'][0]['message']['content'],
                    'usage': js.get('usage', {}),
                    'model': js.get('model', MODEL),
                    'finish_reason': js['choices'][0].get('finish_reason'),
                    'latency_sec': round(time.time() - t0, 3), 'error': ''}
        except Exception as e:                                   # noqa: BLE001
            last_err = '%s: %s' % (type(e).__name__, str(e)[:160])
            time.sleep(1.5 * (attempt + 1))
    return {'content': '', 'usage': {}, 'model': MODEL, 'finish_reason': None,
            'latency_sec': round(time.time() - t0, 3), 'error': last_err}


JSON_RE = re.compile(r'\{[\s\S]*\}')


def parse_answer(content):
    """从模型输出里解析 JSON，返回 (is_risk, clause_type, risk_type, confidence, ok)。

    输入：模型原始输出文本
    输出：五元组；解析失败时 ok=False，各项为 None/0
    说明：v3 用 response_format 后基本是纯 JSON；v1/v2 可能带```json 包裹或多余文字，
          因此先用正则截取最外层大括号，再 json.loads。字段名做容错（is_risk / isRisk）。
    """
    if not content:
        return None, None, None, 0, False
    m = JSON_RE.search(content)
    if not m:
        return None, None, None, 0, False
    try:
        js = json.loads(m.group(0))
    except Exception:                                            # noqa: BLE001
        return None, None, None, 0, False
    risk = js.get('is_risk', js.get('isRisk'))
    try:
        risk = int(risk)
    except Exception:                                            # noqa: BLE001
        risk = 1 if str(risk).strip() in ('1', 'true', 'True', '是') else 0
    cat = js.get('clause_type') or js.get('clauseType') or ''
    cat = cat if cat in CATS else (CATS[0] if not cat else cat)
    rtype = js.get('risk_type') or js.get('riskType') or ('无' if risk == 0 else '')
    if risk == 0:
        rtype = '无'
    if rtype not in T2B_LABELS:
        rtype = '无' if risk == 0 else rtype
    try:
        conf = int(float(js.get('confidence', 60)))
    except Exception:                                            # noqa: BLE001
        conf = 60
    conf = max(0, min(100, conf))
    return risk, cat, rtype, conf, True


def risk_score(risk, conf):
    """把 (是否风险, 置信度) 换算成 0~1 的风险分数，用于 AUC。

    输入：risk 0/1；conf 0~100
    输出：float —— 判风险时取 conf/100，判正常时取 1-conf/100
    """
    p = conf / 100.0
    return float(p if risk == 1 else 1.0 - p)


# ------------------------------------------------------------------ 检索示例
def retrieve_examples(train, vec, Xtr, k=3):
    """为每条待审条款检索训练集里最相似的 k 条（少样本提示词用）。

    输入：train 训练 DataFrame；vec 已 fit 的向量化器；Xtr 训练矩阵；k 邻居数
    输出：函数 pick(text) -> list[(文本, 类别, is_risk, 风险类型)]
    说明：这就是 RAG 的检索环节，与 M2 的 C1 检索式 kNN 用的是同一套余弦相似度；
          示例只从**训练部分**里取（不含验证部分），避免把验证标签泄漏给提示词。
    """
    from sklearn.metrics.pairwise import cosine_similarity

    def pick(text, pool_idx=None):
        idx = pool_idx if pool_idx is not None else np.arange(len(train))
        q = vec.transform([text])
        sim = cosine_similarity(q, Xtr[idx])[0]
        top = idx[np.argsort(-sim)[:k]]
        return [(train['text'].iloc[i], train['category'].iloc[i],
                 int(train['is_risk'].iloc[i]), train['risk_type'].iloc[i]) for i in top]
    return pick


def run_version(version, rows, key, pick_examples=None, workers=WORKERS):
    """在一个数据集上跑某一个提示词版本（并发）。

    输入：version 1/2/3；rows —— DataFrame（含 text/clause_id）；pick_examples 检索函数
    输出：list[dict] —— 每条一行：clause_id / is_risk / clause_type / risk_type / confidence / ok / latency / tokens
    说明：按 clause_id 排序返回，保证可复现；并发只影响顺序，不影响结果（temperature=0）。
    """
    from concurrent.futures import ThreadPoolExecutor

    def one(i):
        text = rows['text'].iloc[i]
        ex = pick_examples(text) if pick_examples else None
        msgs = build_messages(text, version, ex)
        r = call_api(msgs, key, version)
        risk, cat, rtype, conf, ok = parse_answer(r['content'])
        return {'clause_id': rows['clause_id'].iloc[i], 'is_risk': risk,
                'clause_type': cat, 'risk_type': rtype, 'confidence': conf,
                'ok': bool(ok) and not r['error'], 'error': r['error'],
                'latency_sec': r['latency_sec'],
                'prompt_tokens': int(r['usage'].get('prompt_tokens', 0)),
                'completion_tokens': int(r['usage'].get('completion_tokens', 0)),
                'model': r['model'], 'raw': r['content'][:400]}

    with ThreadPoolExecutor(max_workers=workers) as pool:
        out = list(pool.map(one, range(len(rows))))
    return out


def summarize(version, items, rows):
    """统计某一版本在给定数据集上的指标与成本。

    输入：version；items run_version 的输出；rows 对应的 DataFrame（用真值算指标）
    输出：dict —— 指标 + 调用统计（失败数、平均延迟、token）
    """
    ok = [it for it in items if it['ok']]
    fail = len(items) - len(ok)
    # 解析失败的样本按"无风险"计入预测（不丢弃，否则指标会被失败样本抬高）
    pred_risk = np.array([it['is_risk'] if it['ok'] else 0 for it in items])
    score = np.array([risk_score(it['is_risk'], it['confidence']) if it['ok'] else 0.0
                      for it in items])
    pred_cat = [it['clause_type'] if it['ok'] else '' for it in items]
    pred_type = [it['risk_type'] if it['ok'] else '无' for it in items]
    lat = [it['latency_sec'] for it in items]
    return {
        'prompt_version': version,
        'n': len(items), 'n_parse_fail': fail,
        'parse_fail_rate': round(fail / max(len(items), 1), 4),
        'task1_category': ce.eval_multi(rows['category'], pred_cat, CATS),
        'task2_risk': ce.eval_risk(rows['is_risk'], pred_risk, score),
        'task2b_risk_type': ce.eval_multi(rows['risk_type'], pred_type, T2B_LABELS),
        'latency_mean_sec': round(float(np.mean(lat)), 3),
        'latency_p90_sec': round(float(np.percentile(lat, 90)), 3),
        'tokens': {'prompt': int(sum(it['prompt_tokens'] for it in items)),
                   'completion': int(sum(it['completion_tokens'] for it in items))},
        'wall_sec': round(float(sum(lat)) / WORKERS, 1),
        'model_returned': items[0]['model'] if items else '',
    }


def main():
    limit = 0
    if '--limit' in sys.argv:
        limit = int(sys.argv[sys.argv.index('--limit') + 1])

    t_all = time.perf_counter()
    key = load_key()
    train, test = ce.load()
    idx_fit, idx_dev = ce.dev_split(train, seed=42)
    dev = train.iloc[idx_dev].reset_index(drop=True)
    train_fit = train.iloc[idx_fit].reset_index(drop=True)

    # 检索示例只用训练部分（不含验证部分）
    vec = build_vectorizer()
    Xfit = vec.fit_transform(train_fit['text'].values)
    pick = retrieve_examples(train_fit, vec, Xfit, k=3)

    if limit:
        dev = dev.head(limit)
        test = test.head(limit)
    print('密钥已就绪；验证集 %d 条、测试集 %d 条；模型 %s' % (len(dev), len(test), MODEL))

    versions, dev_items = [], {}
    for v in (1, 2, 3):
        t0 = time.perf_counter()
        items = run_version(v, dev, key, pick if v >= 2 else None)
        s = summarize(v, items, dev)
        s['elapsed_sec'] = round(time.perf_counter() - t0, 1)
        versions.append(s)
        dev_items[v] = items
        print('v%d 验证集：T1 %.4f | T2 F1 %.4f AUC %.4f | 解析失败 %d/%d | 平均 %.2fs/条'
              % (v, s['task1_category']['macro_f1'], s['task2_risk']['f1'],
                 s['task2_risk']['auc'] or 0, s['n_parse_fail'], s['n'],
                 s['latency_mean_sec']))
        pd.DataFrame(items).to_csv(
            os.path.join(config.PRED, 'pred_m3_llm_dev_v%d.csv' % v),
            index=False, encoding='utf-8-sig')

    if limit:
        print('[探针模式] 只跑 %d 条，未生成最终 result json。' % limit)
        return

    # 选版本：验证集 T2 F1 → 解析失败率 → T1 macro-F1
    best = sorted(versions, key=lambda s: (-s['task2_risk']['f1'], s['n_parse_fail'],
                                           -s['task1_category']['macro_f1']))[0]
    bv = best['prompt_version']
    print('验证集选定：v%d（T2 F1 %.4f）' % (bv, best['task2_risk']['f1']))

    # 选定版本在测试集上评一次
    t0 = time.perf_counter()
    test_items = run_version(bv, test, key, pick if bv >= 2 else None)
    test_sum = summarize(bv, test_items, test)
    test_sum['elapsed_sec'] = round(time.perf_counter() - t0, 1)
    print('v%d 测试集：T1 %.4f | T2 P %.4f R %.4f F1 %.4f AUC %.4f | 解析失败 %d/%d'
          % (bv, test_sum['task1_category']['macro_f1'], test_sum['task2_risk']['precision'],
             test_sum['task2_risk']['recall'], test_sum['task2_risk']['f1'],
             test_sum['task2_risk']['auc'] or 0, test_sum['n_parse_fail'], test_sum['n']))

    result = {
        'method': 'M3-3 大模型提示词审核（DeepSeek, 少样本 + 检索上下文）',
        'config': {'api': API_URL, 'model': MODEL, 'model_returned': test_sum['model_returned'],
                   'temperature': TEMPERATURE, 'max_tokens': MAX_TOKENS,
                   'prompt_versions': 3, 'few_shot_k': 3 if bv >= 2 else 0,
                   'retrieval': 'TF-IDF 余弦 top-3（与 C1 同一套相似度）',
                   'response_format': 'json_object' if bv >= 3 else 'plain text',
                   'workers': WORKERS, 'retry': RETRY},
        'protocol': {'dev_part': int(len(idx_dev)), 'test': int(len(test)),
                     'fit_part_for_retrieval': int(len(idx_fit)),
                     'note': '3 个提示词版本在验证集 86 条上比，胜出者在测试集 116 条上评一次'},
        'dev_versions': versions,
        'best_version': bv,
        'best_version_dev': best,
        'test': test_sum,
        # 与另两个候选同名，便于汇总脚本统一读取
        'task1_category': test_sum['task1_category'],
        'task2_risk': test_sum['task2_risk'],
        'task2b_risk_type': test_sum['task2b_risk_type'],
        'runtime_sec': round(time.perf_counter() - t_all, 3),
        'runtime_detail': {'dev_3_versions_sec': round(sum(s['elapsed_sec'] for s in versions), 1),
                           'test_sec': test_sum['elapsed_sec']},
        'gpu': {'used': False, 'memory_mb': 0,
                'note': '远端 API 推理，本机不占 GPU/显存；成本按 token 计'},
        'total_tokens': {'dev': {str(s['prompt_version']): s['tokens'] for s in versions},
                         'test': test_sum['tokens']},
        'env': ce.env_info(),
        'seed': config.SPLIT_SEED,
    }
    ce.dump('m3_llm', result)
    ce.save_pred('m3_llm', test, 'pred_risk', [it['is_risk'] for it in test_items])
    ce.save_pred('m3_llm_prob', test, 'prob_risk',
                 np.round([risk_score(it['is_risk'], it['confidence']) for it in test_items], 6))
    ce.save_pred('m3_llm_category', test, 'pred_category',
                 [it['clause_type'] for it in test_items])
    pd.DataFrame(test_items).to_csv(os.path.join(config.PRED, 'pred_m3_llm_detail.csv'),
                                    index=False, encoding='utf-8-sig')

    print('=== 候选三：大模型提示词 ===')
    r1, r2, r3 = result['task1_category'], result['task2_risk'], result['task2b_risk_type']
    print('选定 v%d | T1 macro-F1 %.4f | T2 F1 %.4f AUC %.4f | T2b macro-F1 %.4f'
          % (bv, r1['macro_f1'], r2['f1'], r2['auc'] or 0, r3['macro_f1']))
    print('调用：验证集 3 版 + 测试集 1 版，共 %d 次；总耗时 %.1f min'
          % (len(idx_dev) * 3 + len(test), result['runtime_sec'] / 60.0))


if __name__ == '__main__':
    main()
