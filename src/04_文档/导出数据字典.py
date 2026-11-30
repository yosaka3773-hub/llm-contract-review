# -*- coding: utf-8 -*-
"""导出数据字典 xlsx（M1 交付物之一：数据字典单文件版）。

三个工作表：字段说明、条款类型定义、风险类型定义；另附数据概况。
内容与 M1 报告 2.4 节的三张表完全一致（同一份定义，避免两处不一致）。
"""
import os, sys
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(os.path.dirname(HERE))
sys.path.insert(0, os.path.join(ROOT, 'src'))
import config

sys.stdout.reconfigure(encoding='utf-8')

FIELDS = [
    ['doc_id', 'string', '合同编号，如 C001', '60 个取值'],
    ['contract_type', 'string', '合同类型', '采购/服务/工程/租赁/保密 5 类'],
    ['clause_id', 'string', '条款编号，如 C001-03', '唯一，主键'],
    ['clause_no', 'string', '条款序号（第一条…第十条）', '9～10 个取值/份'],
    ['heading', 'string', '条款小标题', '如"价款与支付"'],
    ['category', 'string', '条款类型（10 类）', '见"条款类型定义"表'],
    ['text', 'string', '条款正文', '29～109 字'],
    ['char_len', 'int', '条款字数', '派生字段'],
    ['risk_level', 'int', '风险等级：0 无 / 1 中 / 2 高', '385 / 141 / 52'],
    ['risk_type', 'string', '风险类型（10 类）', '无风险时为"无"'],
    ['is_risk', 'int', '是否风险条款（0/1）', '385 / 193'],
]

CAT_DEF = [
    ['标的与范围', '合同做什么、供什么，范围边界是否清楚'],
    ['价款与支付', '金额、税率、支付节点、预付款比例、结算条件'],
    ['交付与验收', '交付时间地点、验收标准、异议期限'],
    ['质量与保证', '质量承诺、质保期、响应时效、免责范围'],
    ['违约责任', '违约金比例、计算方式、是否设置上限、单方责任'],
    ['保密条款', '保密范围、期限、违约后果'],
    ['知识产权', '成果归属、侵权担保、许可范围'],
    ['争议解决', '管辖法院/仲裁机构、适用法律'],
    ['合同变更与解除', '变更程序、解除条件、单方解除权'],
    ['其他约定', '通知送达、附件效力、解释权、不可抗力'],
]

RISK_DEF = [
    ['付款风险', '预付比例过高、账期过长、以审计结论或业主付款为付款前提'],
    ['违约风险', '违约金缺失/过低/上不封顶，或只约束一方'],
    ['保密风险', '保密范围或期限不清、违约后果缺失、只约束一方'],
    ['知识产权风险', '成果权属不清、许可范围不明、侵权担保缺失'],
    ['争议解决风险', '管辖地不利、仲裁机构约定不明、选择权由一方单享'],
    ['范围与责任风险', '标的不具体、以口头沟通为准、可随时扩大范围'],
    ['责任限制风险', '免责条款过宽、赔偿上限过低、售后义务被缩水'],
    ['单方解除风险', '一方可随时解除且免责、另一方不得解除'],
    ['交付验收风险', '交付时间由一方决定、质量异议期过长、无条件更换'],
    ['解释权风险', '解释权归一方、可单方制定规则、不得提出异议'],
]

df = pd.read_csv(config.CLAUSES_CSV)
OVERVIEW = [
    ['合同数', int(df['doc_id'].nunique())],
    ['条款数', int(len(df))],
    ['风险条款数', int(df['is_risk'].sum())],
    ['风险条款占比', round(float(df['is_risk'].mean()), 4)],
    ['风险等级 无/中/高', '%d / %d / %d' % tuple(int((df['risk_level'] == i).sum()) for i in (0, 1, 2))],
    ['条款字数 均值/中位/范围', '%.1f / %.0f / %d~%d' % (df['char_len'].mean(), df['char_len'].median(),
                                                    df['char_len'].min(), df['char_len'].max())],
    ['重复条款数（按 text）', int(df['text'].duplicated().sum())],
    ['唯一文本数', int(df['text'].nunique())],
    ['训练 / 测试条款（按合同 8:2 后、训练去重）', '426 / 116'],
    ['建模输入字段', 'text（禁止 category/heading/doc_id，见 PROJECT_SPEC §1）'],
]


def write_sheet(ws, header, rows, widths):
    ws.append(header)
    for r in rows:
        ws.append(r)
    thin = Side(style='thin', color='B0B0B0')
    for c in ws[1]:
        c.font = Font(bold=True, size=11)
        c.fill = PatternFill('solid', fgColor='DCE6F1')
        c.alignment = Alignment(horizontal='center', vertical='center')
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(header)):
        for c in row:
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            c.alignment = Alignment(vertical='center', wrap_text=(c.column == len(header)))
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w
    ws.freeze_panes = 'A2'


wb = Workbook()
ws = wb.active
ws.title = '数据概况'
write_sheet(ws, ['项目', '数值'], OVERVIEW, [34, 52])

ws2 = wb.create_sheet('字段说明')
write_sheet(ws2, ['字段名', '类型', '含义', '取值/备注'], FIELDS, [18, 10, 40, 34])

ws3 = wb.create_sheet('条款类型定义')
write_sheet(ws3, ['条款类型', '判定口径'], CAT_DEF, [20, 76])

ws4 = wb.create_sheet('风险类型定义')
write_sheet(ws4, ['风险类型', '判定口径'], RISK_DEF, [20, 76])

out = os.path.join(config.DOC_M1, '计算机2641-261103670106-余林波-M1-数据字典.xlsx')
wb.save(out)
print('saved', out, os.path.getsize(out), 'bytes')
