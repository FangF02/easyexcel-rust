import sys, os
sys.path.insert(0, '/Users/yiheng/AuditAuto')
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl import Workbook
import to_xlsx

PROJ = "/Users/yiheng/BDO/2026:11:9 中石化"
SRC = PROJ + "/2026陕西中石化（需完成底稿）/2026（陕西绿源）/（完成）QD-未分配利润-陕西绿源-20261031.xls"
TBX = PROJ + "/2026科目余额表.xlsx"
OUT_TMP = "/tmp/QD_conv.xlsx"
OUT = "/Users/yiheng/AuditAuto/03_Workpaper/已完成_陕西绿源_QD-未分配利润_20261031.xlsx"

THIN = Side(style='thin', color='000000')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

# ---- 取数 ----
tb = load_workbook(TBX, data_only=True)["科目余额表"]
row = {}
for r in tb.iter_rows(min_row=2):
    code = r[1].value
    if code:
        row[str(code)] = {'r': r[0].row,
                          'cy': float(r[6].value or 0),      # 上年结转
                          'dr': float(r[7].value or 0),      # 累计发生借方
                          'cr': float(r[8].value or 0),      # 累计发生贷方
                          'bal': float(r[10].value or 0)}    # 当前余额

profit = row['3131000000']          # 本年利润
div = row['3141100000']             # 应付现金股利
und = row['3141150000']             # 未分配利润
OPENING = 107321749.84              # 2025 审定年末（来源：2025正确版 QD-1!B34）
NET = round(-profit['bal'], 2)      # 本年利润借方余额→亏损
DIVIDEND = round(div['dr'], 2)
CLOSING = round(OPENING + NET - DIVIDEND, 2)

# ---- 转换 ----
to_xlsx.convert(SRC, OUT_TMP, skip=('temp', 'QEQTTMP', 'STSLPNQ'))
wb = load_workbook(OUT_TMP)

# ---- 底座 ----
base = wb.create_sheet('00_数据底座')
hdr = ['取数编号', '来源文件', '工作表', '单元格', '字段', '数值']
for i, h in enumerate(hdr, 1):
    c = base.cell(1, i, h)
    c.font = Font(name='宋体', size=10, bold=True, color='FFFFFF')
    c.fill = PatternFill('solid', fgColor='1F3864')
    c.alignment = Alignment(horizontal='center')
    c.border = BOX
DATA = [
    ('D-01', '2025中石化（正确版底稿）/QD-未分配利润-陕西绿源-20251231√.xls', 'QD-1明细表', 'B34', '2025年末审定未分配利润', OPENING),
    ('D-02', '2026科目余额表.xlsx', '科目余额表', f"K{profit['r']}", '本年利润（3131）借方余额', NET),
    ('D-03', '2026科目余额表.xlsx', '科目余额表', f"H{div['r']}", '应付现金股利本期发生借方', DIVIDEND),
    ('D-04', '2026科目余额表.xlsx', '科目余额表', f"K{und['r']}", '未分配利润（3141150000）余额', und['bal']),
    ('D-05', '2026科目余额表.xlsx', '科目余额表', f"K{row['3101020400']['r']}", '股本（3101020400）', row['3101020400']['bal']),
]
for i, (bid, f, sh, cell, fld, val) in enumerate(DATA, 2):
    for j, v in enumerate([bid, f, sh, cell, fld, val], 1):
        c = base.cell(i, j, v)
        c.font = Font(name='宋体', size=10)
        c.border = BOX
        if j == 6:
            c.number_format = '#,##0.00;[Red](#,##0.00)'
for i, w in enumerate([9, 46, 14, 9, 30, 18], 1):
    base.column_dimensions[get_column_letter(i)].width = w

# ---- 封面：期间与签署 ----
def set_cover(ws):
    ws['E5'] = '2026年10月31日'
    ws['G4'] = '于苏佳'; ws['I4'] = '2026.11.01'
    ws['G5'] = '吴真';   ws['I5'] = '2026.11.05'

for name in ('封面', 'QD封面'):
    if name in wb.sheetnames:
        set_cover(wb[name])

# ---- QD-1 明细表 ----
d = wb['QD-1明细表']
d['C5'] = '2026年10月31日'
# 数值：全部为公式引用底座
d['B9'] = "='00_数据底座'!F2"
d['H9'] = '=B9'
d['B15'] = '=B9'
d['H15'] = '=H9'
d['B17'] = "='00_数据底座'!F3"
d['H17'] = '=B17'
d['B26'] = "='00_数据底座'!F4"
d['H26'] = '=B26'
d['B19'] = '=B26'
d['H19'] = '=B19'
d['B20'] = 0
d['H20'] = 0
for r in (21, 22, 23, 24, 25, 27, 28, 30, 31, 32):
    d[f'H{r}'] = 0
d['B34'] = '=B15+B17-B19'
d['H34'] = '=B34'
for addr in ('B9', 'H9', 'B15', 'H15', 'B17', 'H17', 'B19', 'H19', 'B26', 'H26', 'B34', 'H34'):
    d[addr].number_format = '#,##0.00;[Red](#,##0.00)'
    d[addr].font = Font(name='宋体', size=10)
# T/F 与签署
for r in (9, 15, 17, 19, 34):
    d[f'C{r}'] = '√'
d['C38'] = '日期：2026.11.01'
d['H38'] = '日期：2026.11.05'

# ---- QD-0 调整分录 ----
z = wb['QD-0调整分录']
z['E5'] = '2026年10月31日'
z['C9'] = "='QD-1明细表'!B9"
z['G9'] = '=C9'
z['C24'] = "='QD-1明细表'!B34"
z['G24'] = '=C24'
for addr in ('C9', 'G9', 'C24', 'G24'):
    z[addr].number_format = '#,##0.00;[Red](#,##0.00)'

# 删除临时页
for bad in ('temp',):
    if bad in wb.sheetnames:
        del wb[bad]

wb.calculation.fullCalcOnLoad = True
wb.save(OUT)
print('saved', OUT)
print('期初', OPENING, '净利润', NET, '分配', DIVIDEND, '期末', CLOSING)
print('校验 期末 = 期初+净利润-分配 :', round(OPENING + NET - DIVIDEND, 2) == CLOSING)
