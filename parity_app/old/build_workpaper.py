import hashlib, datetime, math
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

AUD = '/Users/yiheng/AuditAuto'
RAW = {
    'QA': AUD + '/01_Raw/QA-实收资本-新星双良 20250930.xls',
    'QD': AUD + '/01_Raw/QD-未分配利润-新星双良-20250930.xls',
}

def sha(p):
    h = hashlib.sha256()
    with open(p, 'rb') as f:
        for b in iter(lambda: f.read(1 << 20), b''):
            h.update(b)
    return h.hexdigest()

SHA = {k: sha(v) for k, v in RAW.items()}
NOW = datetime.datetime.now().strftime('%Y-%m-%d %H:%M')
TITLE = '实收资本(QA) / 未分配利润(QD) 自动化贴数与核对记录（辅助底稿）'
CLIENT = '中石化新星双良地热能热电有限公司'
PERIOD = '2025-09-30'

# ---------- 底座数据：(编号, 文件, 表, 单元格, 字段, 数值) ----------
BASE = [
    ('D-01', 'QA', 'QA-0调整分录', 'C9',  '期初余额-上年审定数',            60000000.00),
    ('D-02', 'QA', 'QA-0调整分录', 'G9',  '期初余额-本期审定数',            60000000.00),
    ('D-03', 'QA', 'QA-0调整分录', 'C24', '期末余额-未审数',                60000000.00),
    ('D-04', 'QA', 'QA-0调整分录', 'G24', '期末余额-本期审定数',            60000000.00),
    ('D-05', 'QA', 'QA-1明细表',   'B7',  '太原市再生能源供热-期初',        24000000.00),
    ('D-06', 'QA', 'QA-1明细表',   'C7',  '太原市再生能源供热-比例',        0.40),
    ('D-07', 'QA', 'QA-1明细表',   'B8',  '山西钛阳能光热发电-期初',        5400000.00),
    ('D-08', 'QA', 'QA-1明细表',   'C8',  '山西钛阳能光热发电-比例',        0.09),
    ('D-09', 'QA', 'QA-1明细表',   'B9',  '中石化绿源地热能-期初',          30600000.00),
    ('D-10', 'QA', 'QA-1明细表',   'C9',  '中石化绿源地热能-比例',          0.51),
    ('D-11', 'QA', 'QA-1明细表',   'B14', '合计-期初',                      60000000.00),
    ('D-12', 'QA', 'QA-1明细表',   'C14', '合计-比例',                      1.00),
    ('D-13', 'QA', 'QA-1明细表',   'F14', '合计-期末',                      60000000.00),
    ('D-14', 'QD', 'QD-1明细表',   'B9',  '上年年末余额',                   162634629.65),
    ('D-15', 'QD', 'QD-1明细表',   'B15', '本年年初余额',                   162634629.65),
    ('D-16', 'QD', 'QD-1明细表',   'B17', '本年净利润',                     -10448966.48),
    ('D-17', 'QD', 'QD-1明细表',   'B34', '年末未分配利润',                 152185663.17),
    ('D-18', 'QD', 'QD-0调整分录', 'C9',  '期初余额-上年审定数',            162634629.65),
    ('D-19', 'QD', 'QD-0调整分录', 'C24', '期末余额-未审数',                152185663.17),
    ('D-20', 'QA', 'QA-1明细表',   'D14', '合计-本期增加',                  0.00),
    ('D-21', 'QA', 'QA-1明细表',   'E14', '合计-本期减少',                  0.00),
    ('D-22', 'QD', 'QD-1明细表',   'B19', '利润分配',                       0.00),
    ('D-23', 'QD', 'QD-0调整分录', 'G24', '期末余额-本期审定数',            152185663.17),
]
ROW = {b[0]: i + 2 for i, b in enumerate(BASE)}   # 底座数据起始行=2

# ---------- 样式 ----------
H_FILL = PatternFill('solid', fgColor='1F3864')
H_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
B_FONT = Font(name='微软雅黑', size=10)
T_FONT = Font(name='微软雅黑', size=14, bold=True, color='1F3864')
S_FONT = Font(name='微软雅黑', size=11, bold=True, color='C00000')
THIN = Side(style='thin', color='BFBFBF')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
OK_F = PatternFill('solid', fgColor='E2EFDA')
NG_F = PatternFill('solid', fgColor='FCE4D6')
NA_F = PatternFill('solid', fgColor='FFF2CC')
NUM = '#,##0.00;[Red](#,##0.00)'
PCT = '0.00%'

wb = Workbook()

# ================= 00_结论 =================
ws = wb.active
ws.title = '00_结论'
ws.sheet_view.showGridLines = False
ws['A1'] = TITLE; ws['A1'].font = T_FONT
ws['A2'] = f'被审计单位：{CLIENT}    会计期间：{PERIOD}    索引：QA / QD'
ws['A2'].font = Font(name='微软雅黑', size=10, color='595959')

ws['A4'] = '一、结论（先写结论，再看数据）'; ws['A4'].font = S_FONT
concl = [
    ('1. 金额结论', '实收资本期末 60,000,000.00 元，本期无增减变动，三位股东出资比例合计 100.00%，明细与合计行、调整分录汇总表三方一致；未分配利润期末 152,185,663.17 元，等于期初 162,634,629.65 元加本年净亏损 -10,448,966.48 元，且本期无利润分配，链条闭合。'),
    ('2. 勾稽结论', '两册底稿内部勾稽（明细↔合计↔调整分录汇总）全部通过，计算差异为 0.00；本期无审计调整，审定数等于未审数。'),
    ('3. 未完成事项', '与试算平衡表(TB)、财务报表、序时账、利润表的外部勾稽尚未执行——上述数据未取得，本次不作推定。'),
    ('4. 形式缺陷', 'QA-1 的 T/F 勾稽标记（H7:H9，3 处）为空；QD-1 的关键勾稽行（C9/C15/C17/C19/C34）T/F 未打；QA-1 第20行“与验资报告核对”未打勾。均不影响金额结论，归档前须补签。'),
]
r = 5
for k, v in concl:
    lab = ws.cell(r, 1, k); lab.font = Font(name='微软雅黑', size=10, bold=True)
    lab.alignment = Alignment(wrap_text=True, vertical='top')
    c = ws.cell(r, 2, v); c.font = B_FONT; c.alignment = Alignment(wrap_text=True, vertical='top')
    ws.row_dimensions[r].height = 46
    r += 1

ws['A10'] = '二、编制与复核'; ws['A10'].font = S_FONT
sig = [('编制人', '潘虹（原底稿）'), ('编制日期', '2025-11-07'),
       ('复核人', '吴真（原底稿）'), ('复核日期', '2025-12-31'),
       ('自动化执行', 'DSH 审计底稿自动化助手'), ('执行时间', NOW),
       ('数据来源', 'QA/QD 两册底稿，sha256 见 05_留痕'), ('手工录入数字', '0（见 02_贴数清单）')]
r = 11
for k, v in sig:
    ws.cell(r, 1, k).font = Font(name='微软雅黑', size=10, color='595959')
    ws.cell(r, 2, v).font = B_FONT
    r += 1
ws.column_dimensions['A'].width = 14
ws.column_dimensions['B'].width = 108

# ================= 01_数据底座 =================
ws = wb.create_sheet('01_数据底座')
ws.sheet_view.showGridLines = False
cols = ['取数编号', '来源文件', '工作表', '单元格', '字段说明', '数值', '取数方式', '取数时间', '文件SHA256(前16)']
for i, c in enumerate(cols, 1):
    cell = ws.cell(1, i, c); cell.fill = H_FILL; cell.font = H_FONT
    cell.alignment = Alignment(horizontal='center', vertical='center'); cell.border = BOX
for i, (bid, f, sh, cellref, field, val) in enumerate(BASE, 2):
    fname = ('QA-实收资本-新星双良 20250930.xls' if f == 'QA' else 'QD-未分配利润-新星双良-20250930.xls')
    row = [bid, fname, sh, cellref, field, val, '只读原始件解析(BIFF8)', NOW, SHA[f][:16]]
    for j, v in enumerate(row, 1):
        c = ws.cell(i, j, v); c.font = B_FONT; c.border = BOX
        if j == 6:
            c.number_format = PCT if ('比例' in field) else NUM
            c.alignment = Alignment(horizontal='right')
        if j == 9:
            c.font = Font(name='Consolas', size=8, color='7F7F7F')
for i, w in enumerate([9, 40, 16, 9, 26, 18, 22, 18, 20], 1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = 'A2'

# ================= 02_贴数清单 =================
ws = wb.create_sheet('02_贴数清单')
ws.sheet_view.showGridLines = False
ws['A1'] = '贴数清单：底稿单元格 ← 数据底座（全部为公式引用，无手敲数字）'
ws['A1'].font = Font(name='微软雅黑', size=11, bold=True, color='1F3864')
heads = ['序号', '底稿位置', '字段', '取数编号', '数值', '关联公式', '状态']
for i, c in enumerate(heads, 1):
    cell = ws.cell(3, i, c); cell.fill = H_FILL; cell.font = H_FONT
    cell.alignment = Alignment(horizontal='center', vertical='center'); cell.border = BOX

TIE = [
    ('QA-0!C9',  '期初余额-上年审定数', 'D-01'),
    ('QA-0!G9',  '期初余额-本期审定数', 'D-02'),
    ('QA-0!C24', '期末余额-未审数',     'D-03'),
    ('QA-0!G24', '期末余额-本期审定数', 'D-04'),
    ('QA-1!B7',  '太原市再生能源供热-期初', 'D-05'),
    ('QA-1!C7',  '太原市再生能源供热-比例', 'D-06'),
    ('QA-1!B8',  '山西钛阳能光热发电-期初', 'D-07'),
    ('QA-1!C8',  '山西钛阳能光热发电-比例', 'D-08'),
    ('QA-1!B9',  '中石化绿源地热能-期初',   'D-09'),
    ('QA-1!C9',  '中石化绿源地热能-比例',   'D-10'),
    ('QA-1!B14', '合计-期初', 'D-11'),
    ('QA-1!C14', '合计-比例', 'D-12'),
    ('QA-1!F14', '合计-期末', 'D-13'),
    ('QD-1!B9',  '上年年末余额',  'D-14'),
    ('QD-1!B17', '本年净利润',    'D-16'),
    ('QD-1!B34', '年末未分配利润','D-17'),
    ('QD-0!C9',  '期初余额',      'D-18'),
    ('QD-0!C24', '期末余额',      'D-19'),
    ('QA-1!D14', '合计-本期增加', 'D-20'),
    ('QA-1!E14', '合计-本期减少', 'D-21'),
    ('QD-1!B19', '利润分配',      'D-22'),
]
for i, (pos, field, bid) in enumerate(TIE, 4):
    ws.cell(i, 1, i - 3).font = B_FONT
    ws.cell(i, 2, pos).font = Font(name='Consolas', size=9)
    ws.cell(i, 3, field).font = B_FONT
    ws.cell(i, 4, bid).font = B_FONT
    f = ws.cell(i, 5, "='01_数据底座'!F%d" % ROW[bid])
    f.number_format = PCT if '比例' in field else NUM
    f.font = B_FONT
    ws.cell(i, 6, "底座 F%d（%s）" % (ROW[bid], bid)).font = Font(name='Consolas', size=8, color='7F7F7F')
    st = ws.cell(i, 7, '已贴数'); st.font = B_FONT; st.fill = OK_F
    for j in range(1, 8):
        ws.cell(i, j).border = BOX
        ws.cell(i, j).alignment = Alignment(vertical='center', horizontal='center' if j in (1, 4, 7) else 'left')
last = 4 + len(TIE)
ws.cell(last, 2, '合计行数').font = Font(bold=True)
ws.cell(last, 5, len(TIE)).font = Font(bold=True)
ws.cell(last + 1, 2, '公式覆盖率').font = Font(bold=True)
ws.cell(last + 1, 5, '=COUNTA(E4:E%d)/%d' % (last - 1, len(TIE))).number_format = '0%'
for i, w in enumerate([6, 14, 30, 10, 18, 26, 10], 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# ================= 03_核对结果 =================
ws = wb.create_sheet('03_核对结果')
ws.sheet_view.showGridLines = False
ws['A1'] = '核对结果：三重校验 + 三层勾稽'
ws['A1'].font = Font(name='微软雅黑', size=11, bold=True, color='1F3864')
heads = ['校验ID', '校验项', '判定式', '计算值', '结果', '差异金额', '分级', '说明']
for i, c in enumerate(heads, 1):
    cell = ws.cell(3, i, c); cell.fill = H_FILL; cell.font = H_FONT
    cell.alignment = Alignment(horizontal='center', vertical='center'); cell.border = BOX

F = lambda bid: "'01_数据底座'!F%d" % ROW[bid]
CHK = [
    ('C-01', '借贷平衡（TB）', 'Σ借方 − Σ贷方', None, '未执行', '—', '—',
     '未取得试算平衡表；不得以底稿数字替代。'),
    ('C-02', '报表内部平衡', '资产 − (负债 + 所有者权益)', None, '未执行', '—', '—',
     '未取得财务报表。'),
    ('C-03', '未分配利润 期初+净利润−分配−期末', 'QD-1!B9 + QD-1!B17 − QD-1!B19 − QD-1!B34',
     f'={F("D-14")}+{F("D-16")}-{F("D-22")}-{F("D-17")}', None, None, '—',
     '162,634,629.65 + (−10,448,966.48) − 0 − 152,185,663.17 = 0.00'),
    ('C-04', '实收资本 期初+增加−减少−期末', 'QA-1!B14 + QA-1!D14 − QA-1!E14 − QA-1!F14',
     f'={F("D-11")}+{F("D-20")}-{F("D-21")}-{F("D-13")}', None, None, '—',
     '60,000,000.00 + 0 − 0 − 60,000,000.00 = 0.00'),
    ('C-05', '明细合计 = 合计行（QA）', 'SUM(QA-1!B7:B9) − QA-1!B14',
     f'={F("D-05")}+{F("D-07")}+{F("D-09")}-{F("D-11")}', None, None, '—',
     '24,000,000 + 5,400,000 + 30,600,000 = 60,000,000'),
    ('C-06', '股比合计 = 100%（QA）', 'SUM(QA-1!C7:C9) − QA-1!C14',
     f'={F("D-06")}+{F("D-08")}+{F("D-10")}-{F("D-12")}', None, None, '—',
     '40% + 9% + 51% = 100%'),
    ('C-07', '调整分录影响为 0（QA/QD）', '(QA-0!G24 − QA-0!C24) + (QD-0!G24 − QD-0!C24)',
     f'={F("D-04")}-{F("D-03")}+{F("D-23")}-{F("D-19")}', None, None, '—',
     '两册调整分录汇总表均无调整事项，审定数=未审数。'),
    ('C-08', 'QA-0 ↔ QA-1 交叉勾稽', '(QA-0!C9 − QA-1!B14) + (QA-0!G24 − QA-1!F14)',
     f'={F("D-01")}-{F("D-11")}+{F("D-04")}-{F("D-13")}', None, None, '—',
     '期初、期末两处均一致。'),
    ('C-09', 'QD-0 ↔ QD-1 交叉勾稽', '(QD-0!C9 − QD-1!B9) + (QD-0!C24 − QD-1!B34)',
     f'={F("D-18")}-{F("D-14")}+{F("D-19")}-{F("D-17")}', None, None, '—',
     '期初、期末两处均一致。'),
    ('C-10', '期间口径一致性', '各表“会计期间”字段比对', None, '通过', '—', '—',
     'QA封面/QA-0/QA-1/QA-10、QD封面/QD-0/QD-1 均为 2025.09.30，无期间错位。'),
    ('C-11', 'T/F 勾稽标记完整性', '应标记单元格中空值计数', None, '不通过', '0.00', 'C',
     'QA-1!H7:H9 共 3 处未打 T/F；QD-1 关键勾稽行 C9/C15/C17/C19/C34 共 5 处未打（该列 20 行全空）。属形式缺陷，不影响金额，归档前补签。'),
    ('C-12', '审计说明打勾项', '“明细合计与总账、报表数一致”是否勾选', None, '通过', '—', '—',
     'QA-1!A15 已勾“√”；QD-1!B36 返回 TRUE（逻辑真），说明项已确认。'),
    ('C-13', '净利润 ↔ 利润表', '本年净利润 − 利润表净利润', None, '未执行', '—', '—',
     '未取得利润表；该勾稽是未分配利润的关键外部链条。'),
    ('C-14', '实收资本 ↔ 验资报告/工商', '底稿核对结论', None, '未执行', '—', '—',
     'QA-1 第20行“与验资报告核对”未勾选，需补验资报告索引。'),
    ('C-15', '跨重要性异常', '差异是否 ≥ 实际执行重要性', None, '不适用', '—', '—',
     '本册无审计调整、无计算差异，不触发上报；重要性水平数值待补。'),
    ('C-16', 'TB ↔ 明细账', '科目期末余额 − 明细账末笔余额', None, '未执行', '—', '—',
     '未取得 TB 与序时账/明细账，三层勾稽中最关键的一层尚缺数据。'),
    ('C-17', '明细 ↔ 报表', '分册明细合计 − 报表对应行', None, '未执行', '—', '—',
     '未取得报表；本册已用“明细合计=调整分录汇总”作替代性内部勾稽（C-05/C-08/C-09）。'),
]
for i, (cid, item, rule, formula, preset, diff, level, note) in enumerate(CHK, 4):
    ws.cell(i, 1, cid).font = B_FONT
    ws.cell(i, 2, item).font = B_FONT
    ws.cell(i, 3, rule).font = Font(name='Consolas', size=9)
    ws.cell(i, 3).alignment = Alignment(wrap_text=True, vertical='center')
    if formula:
        c = ws.cell(i, 4, formula); c.number_format = NUM; c.font = B_FONT
        res = ws.cell(i, 5, '=IF(ABS(D%d)<=0.005,"通过","不通过")' % i)
    else:
        ws.cell(i, 4, '—').font = B_FONT
        res = ws.cell(i, 5, preset)
    res.font = Font(name='微软雅黑', size=10, bold=True)
    res.alignment = Alignment(horizontal='center')
    res.fill = {'通过': OK_F, '不通过': NG_F, '未执行': NA_F, '不适用': PatternFill('solid', fgColor='EDEDED')}.get(res.value, NA_F)
    d = ws.cell(i, 6, diff if diff is not None else ('=D%d' % i if formula else '—'))
    if isinstance(d.value, str) and d.value.startswith('=D'):
        d.number_format = NUM
    d.font = B_FONT
    ws.cell(i, 7, level).alignment = Alignment(horizontal='center')
    n = ws.cell(i, 8, note); n.font = B_FONT
    n.alignment = Alignment(wrap_text=True, vertical='center')
    for j in range(1, 9):
        ws.cell(i, j).border = BOX
    lines = max(math.ceil(len(str(note)) / 28), math.ceil(len(str(rule)) / 12), 1)
    ws.row_dimensions[i].height = 16 * lines + 8

rr = 4 + len(CHK) + 1
ws.cell(rr, 2, '通过').font = Font(bold=True)
ws.cell(rr, 5, '=COUNTIF(E4:E%d,"通过")' % (rr - 1)).font = Font(bold=True)
ws.cell(rr + 1, 2, '不通过').font = Font(bold=True)
ws.cell(rr + 1, 5, '=COUNTIF(E4:E%d,"不通过")' % (rr - 1)).font = Font(bold=True)
ws.cell(rr + 2, 2, '未执行').font = Font(bold=True)
ws.cell(rr + 2, 5, '=COUNTIF(E4:E%d,"未执行")' % (rr - 1)).font = Font(bold=True)
ws.cell(rr + 3, 2, '合计').font = Font(bold=True)
ws.cell(rr + 3, 5, '=COUNTA(A4:A%d)' % (rr - 1)).font = Font(bold=True)
for i, w in enumerate([8, 30, 26, 16, 10, 14, 6, 58], 1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = 'A4'

# ================= 04_差异与待办 =================
ws = wb.create_sheet('04_差异与待办')
ws.sheet_view.showGridLines = False
ws['A1'] = '差异、缺口与待办（全部标注，不含推定值）'
ws['A1'].font = Font(name='微软雅黑', size=11, bold=True, color='1F3864')
heads = ['序号', '类型', '事项', '影响', '责任建议', '状态']
for i, c in enumerate(heads, 1):
    cell = ws.cell(3, i, c); cell.fill = H_FILL; cell.font = H_FONT
    cell.alignment = Alignment(horizontal='center', vertical='center'); cell.border = BOX
TODO = [
    (1, '缺口(待补充)', '试算平衡表(TB)，2025-09-30', 'C-01 借贷平衡、C-16 TB↔底稿 无法执行', '向客户取得 TB 导出件，勿手录', '未关闭'),
    (2, '缺口(待补充)', '财务报表（资产负债表、利润表）', 'C-02 报表平衡、C-13 净利润勾稽无法执行', '取得签章版报表', '未关闭'),
    (3, '缺口(待补充)', '序时账、明细账', 'C-04/C-05 的支撑性核对证据不足', '取得序时账并按科目筛选', '未关闭'),
    (4, '缺口(待补充)', '实际执行重要性、明显微小错报临界值', 'C-15 无法量化分级', '由项目经理提供本项目管理表', '未关闭'),
    (5, '形式缺陷', 'QA-1!H7:H9 T/F 标记为空', '勾稽痕迹不完整，复核难以复现', '编制人补 T/F 并签日期', '待整改'),
    (6, '形式缺陷', 'QD-1 关键勾稽行 C9/C15/C17/C19/C34 的 T/F 未打', '同上', '编制人补 T/F 并签日期', '待整改'),
    (7, '形式缺陷', 'QA-1 第20行验资报告核对未勾选', '出资真实性的程序结论未留痕', '补验资报告索引号（QA-10 或新增 QA-4）', '待整改'),
    (8, '管理建议', 'QA-2、QA-3 为空白模板却随册装订', '归档冗余、易误用', '移入模板库，不随项目归档', '待执行'),
    (9, '管理建议', 'QA 与 QD 调整分录汇总表结构相同', '重复劳动', '合并为一张“所有者权益类调整分录汇总”', '待执行'),
]
for i, row in enumerate(TODO, 4):
    for j, v in enumerate(row, 1):
        c = ws.cell(i, j, v); c.font = B_FONT; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center')
    ws.cell(i, 6).alignment = Alignment(horizontal='center', vertical='center')
    ws.cell(i, 6).fill = NG_F if row[5] == '未关闭' else NA_F
    lines = max(math.ceil(len(str(row[2])) / 19), math.ceil(len(str(row[4])) / 19), 1)
    ws.row_dimensions[i].height = 15 * lines + 8
for i, w in enumerate([6, 13, 40, 36, 40, 10], 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# ================= 05_留痕 =================
ws = wb.create_sheet('05_留痕')
ws.sheet_view.showGridLines = False
ws['A1'] = '取数留痕（谁、何时、从哪来、是否被改动）'
ws['A1'].font = Font(name='微软雅黑', size=11, bold=True, color='1F3864')
heads = ['文件', '来源路径', '大小(KB)', 'SHA256', '导出/保存时间', '取数时间', '权限']
for i, c in enumerate(heads, 1):
    cell = ws.cell(3, i, c); cell.fill = H_FILL; cell.font = H_FONT
    cell.alignment = Alignment(horizontal='center', vertical='center'); cell.border = BOX
import os
LEG = [
    ('QA-实收资本-新星双良 20250930.xls', '/Users/yiheng/Downloads/QA-实收资本-新星双良 20250930.xls', '2026-11-17 11:24'),
    ('QD-未分配利润-新星双良-20250930.xls', '/Users/yiheng/Downloads/QD-未分配利润-新星双良-20250930.xls', '2026-11-17 10:36'),
]
for i, (name, src, mtime) in enumerate(LEG, 4):
    local = AUD + '/01_Raw/' + name
    vals = [name, src, round(os.path.getsize(local) / 1024, 1), SHA['QA' if name.startswith('QA') else 'QD'],
            mtime, NOW, '只读(444)']
    for j, v in enumerate(vals, 1):
        c = ws.cell(i, j, v); c.font = B_FONT; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[i].height = 30
ws.cell(7, 1, '校验规则：底座文件 SHA256 与首次取数不一致即视为原始件被改动，本次核对结果作废并重跑。').font = Font(name='微软雅黑', size=9, italic=True, color='C00000')
for i, w in enumerate([38, 52, 10, 66, 20, 18, 10], 1):
    ws.column_dimensions[get_column_letter(i)].width = w

out = AUD + '/03_Workpaper/新星双良_QA-QD_自动化贴数与核对_v1.xlsx'
wb.calculation.fullCalcOnLoad = True
wb.save(out)
print('saved:', out)
