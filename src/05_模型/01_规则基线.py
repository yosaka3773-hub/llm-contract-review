# -*- coding: utf-8 -*-
"""方法 A：规则基线（正则 + 关键词 + 规则表）。

思路：合同审查本身是规则密集任务。把"条款类型"和"风险"都写成显式规则，
它的分数就是"不用任何学习能不能做"的下界，也是任务书里 ManualRule-LLM 的对照。

规则来源：本项目 10 类条款的判定口径 + 6 类常见风险表述（预付过高、违约金上不封顶、
单方解除权、解释权归一方、无范围边界、责任上限过低）。
"""
import os, re, sys, time
import pandas as pd

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
sys.path.insert(0, HERE)
import config
import common_eval as ce

# ---------- 条款类型关键词（命中数最多者胜） ----------
CATEGORY_RULES = {
    '价款与支付': ['价款', '支付', '金额', '预付', '结算', '发票', '付款', '总价', '款项', '审计'],
    '交付与验收': ['交付', '验收', '提货', '运至', '装箱单', '合格证', '到货'],
    '质量与保证': ['质量', '质保', '保证', '售后', '维修', '更换', '故障', '响应'],
    '违约责任': ['违约', '赔偿', '逾期', '损失', '责任', '纠正'],
    '保密条款': ['保密', '商业秘密', '披露', '销毁', '返还'],
    '知识产权': ['知识产权', '著作权', '专利', '商标', '侵权', '成果', '许可'],
    '争议解决': ['争议', '仲裁', '管辖', '诉讼', '法律适用', '协商解决'],
    '合同变更与解除': ['变更', '解除', '终止', '补充协议', '不可抗力'],
    '标的与范围': ['标的', '范围', '供货', '货物', '规格', '服务内容', '配置'],
    '其他约定': ['通知', '送达', '附件', '效力', '份', '解释', '盖章'],
}

# ---------- 风险规则：命中即判风险，并按组给出风险类型 ----------
RISK_RULES = [
    # (风险类型, [关键词/正则])
    ('付款风险', ['预付合同总价款', '视甲方资金情况', '以甲方最终审计结论为准', '以业主方付款为前提',
                  '不受本合同履行期限限制']),
    ('违约风险', ['上不封顶', '违约金总额以', '放弃就超出部分主张赔偿', '仅在其收到书面催告后',
                  '按合同总价款的5%']),
    ('保密风险', ['保密期限由双方另行协商', '披露的除外', '仅约束乙方一方', '不承担保密责任']),
    ('知识产权风险', ['由双方共同所有', '自行实施、许可他人实施', '归乙方所有', '不享有复制、修改'],
     ),
    ('争议解决风险', ['提交乙方所在地仲裁', '双方认可的第三方机构', '选择权归甲方单方享有',
                      '按行业惯例处理']),
    ('范围与责任风险', ['双方认为必要的事项', '以双方口头沟通为准', '随时扩大本合同的服务范围',
                        '按行业惯例执行']),
    ('责任限制风险', ['不承担任何责任', '不在保证范围内', '仅提供远程技术支持',
                      '差旅费及人工费按乙方标准', '质量责任']),
    ('单方解除风险', ['随时单方解除', '无需说明理由', '不得以任何理由解除',
                      '不承担其他赔偿责任', '不得主张预期利益损失']),
    ('交付验收风险', ['以甲方通知为准', '无条件等待', '90 日内提出质量异议', '以任何理由拒收',
                      '3 日内无条件更换']),
    ('解释权风险', ['解释权归甲方所有', '不得提出异议', '以有利于甲方执行的条款为准',
                    '由甲方另行制定规则', '无条件接受甲方']),
]

RISK_KEYWORDS = [kw for _, kws in RISK_RULES for kw in kws]


def predict_category(text):
    scores = {c: sum(1 for kw in kws if kw in text) for c, kws in CATEGORY_RULES.items()}
    best = max(scores, key=scores.get)
    return best if scores[best] > 0 else '其他约定'


def predict_risk(text):
    hit_types = [t for t, kws in RISK_RULES if any(kw in text for kw in kws)]
    if hit_types:
        return 1, hit_types[0]
    return 0, '无'


def main():
    t0 = time.perf_counter()
    train, test = ce.load()
    cats = config.CLAUSE_CATEGORIES
    risk_types = config.RISK_TYPES

    test = test.copy()
    test['pred_category'] = test['text'].map(predict_category)
    preds = test['text'].map(predict_risk)
    test['pred_risk'] = [p[0] for p in preds]
    test['pred_risk_type'] = [p[1] for p in preds]

    t1 = ce.eval_multi(test['category'], test['pred_category'], cats)
    t2 = ce.eval_risk(test['is_risk'], test['pred_risk'])   # 规则没有概率，AUC 为 None
    t2b = ce.eval_multi(test['risk_type'], test['pred_risk_type'], ['无'] + risk_types)

    # 命中率诊断：规则覆盖了多少条款
    covered = int((test['pred_category'] != '其他约定').sum())
    payload = {'method': 'A 规则基线', 'task1_category': t1, 'task2_risk': t2,
               'task2b_risk_type': t2b,
               'diag': {'test_n': int(len(test)), 'category_covered': covered,
                        'risk_keyword_hit': int(test['pred_risk'].sum())}}
    # 运行时间与环境：M2 基线结果表要求记录，脚本自动写入，不手抄
    payload['runtime_sec'] = round(time.perf_counter() - t0, 3)
    payload['env'] = ce.env_info()
    payload['seed'] = config.SPLIT_SEED
    ce.dump('rules', payload)
    ce.save_pred('rules', test, 'pred_risk', test['pred_risk'])
    print('=== A 规则基线 ===')
    print('T1 条款类型 macro-F1 %.4f | weighted-F1 %.4f | acc %.4f'
          % (t1['macro_f1'], t1['weighted_f1'], t1['accuracy']))
    print('T2 风险识别 P %.4f R %.4f F1 %.4f | 混淆 %s'
          % (t2['precision'], t2['recall'], t2['f1'], t2['tn_fn_tp_fp']))
    print('T2b 风险类型 macro-F1 %.4f' % t2b['macro_f1'])
    print('诊断：规则判定为风险的 %d 条 / 测试集 %d 条' % (payload['diag']['risk_keyword_hit'], len(test)))
    print('运行时间：%.3f s（规则无训练过程，主要耗时在读数据与评测）' % payload['runtime_sec'])


if __name__ == '__main__':
    main()
