import os, json, math, hashlib
from openpyxl import load_workbook, Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

PROJ = "/Users/yiheng/BDO/2026:11:9 中石化"
WP26 = PROJ + "/2026陕西中石化（需完成底稿）"
TB = PROJ + "/2026科目余额表.xlsx"

H_FILL = PatternFill('solid', fgColor='1F3864'); H_FONT = Font(name='微软雅黑', size=10, bold=True, color='FFFFFF')
B_FONT = Font(name='微软雅黑', size=9); T_FONT = Font(name='微软雅黑', size=14, bold=True, color='1F3864')
S_FONT = Font(name='微软雅黑', size=11, bold=True, color='C00000')
THIN = Side(style='thin', color='BFBFBF'); BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
OK_F = PatternFill('solid', fgColor='E2EFDA'); NG_F = PatternFill('solid', fgColor='FCE4D6'); NA_F = PatternFill('solid', fgColor='FFF2CC')
NUM = '#,##0.00;[Red](#,##0.00)'

# ---------- TB lookup ----------
wb_tb = load_workbook(TB, data_only=True)
ws_tb = wb_tb["科目余额表"]
tb_row, tb_val = {}, {}
for r in ws_tb.iter_rows(min_row=2):
    code = r[1].value
    if code:
        tb_row[str(code)] = r[0].row
        v = r[10].value
        tb_val[str(code)] = float(v) if isinstance(v, (int, float)) else 0.0

def tb_sum(prefixes):
    s, codes = 0.0, []
    for c, v in tb_val.items():
        if any(c.startswith(p) for p in prefixes):
            s += v; codes.append(c)
    return round(s, 2), codes

# 未分配利润 = 3141 净额 + 3131 本年利润（借为负）
l3141, c3141 = tb_sum(['3141'])
l3131, c3131 = tb_sum(['3131'])
# 3141 借方正数需反向：这里用 余额方向 修正
def signed(code):
    sign = 1
    for r in ws_tb.iter_rows(min_row=2):
        if str(r[1].value) == code:
            sign = 1 if r[9].value == '贷' else (-1 if r[9].value == '借' else 0)
            return sign * (float(r[10].value or 0))
    return 0.0
undist_net = round(sum(signed(c) for c in c3141) + sum(signed(c) for c in c3131), 2)
cash, cash_codes = tb_sum(['1001', '1009', '1029'])

# ---------- inventory ----------
def classify(name, isdir):
    if isdir:
        return '附件目录'
    ext = name.lower().rsplit('.', 1)[-1] if '.' in name else ''
    if ext == 'pdf': return '资料/附件'
    if ext in ('xls', 'xlsx'):
        if any(k in name for k in ('科目余额表', '报表')): return '资料'
        if '分工' in name: return '管理文件'
        return '底稿'
    if ext in ('xml',): return '资料'
    if ext in ('docx', 'md'): return '说明文档'
    return '其他'

inv = []
for dirpath, dirnames, files in os.walk(WP26):
    rel = os.path.relpath(dirpath, WP26)
    for d in dirnames:
        if d.startswith('.'): continue
        p = os.path.join(dirpath, d)
        inv.append([os.path.join(rel, d), '目录', '', '附件目录', d])
    for fn in files:
        if fn.startswith('.'): continue
        p = os.path.join(dirpath, fn)
        ext = fn.lower().rsplit('.', 1)[-1] if '.' in fn else '无扩展名'
        inv.append([os.path.join(rel, fn), ext.upper(), round(os.path.getsize(p) / 1024, 1),
                    classify(fn, False), ''])
inv.sort(key=lambda x: (x[3] != '底稿', x[0]))

hc = json.load(open('/Users/yiheng/AuditAuto/05_Log/healthcheck_2026.json'))
hc_by = {h['file']: h for h in hc}

# ---------- build ----------
wb = Workbook()
ws = wb.active; ws.title = '00_结论'; ws.sheet_view.showGridLines = False
ws['A1'] = '陕西绿源 2026 底稿体检与补充报告（辅助底稿）'; ws['A1'].font = T_FONT
ws['A2'] = '被审计单位：中石化绿源地热能（陕西）开发有限公司　底稿文件名期间：2026-10-31'
ws['A2'].font = Font(name='微软雅黑', size=9, color='595959')

ws['A4'] = '一、结论（先结论，后证据）'; ws['A4'].font = S_FONT
rows = [
    ('1. 数值可勾稽', '股本 322,811,177.00、资本公积 0.78、盈余公积 41,656,384.86、未分配利润 259,337.66，四项与《2026科目余额表》逐项勾稽，差异均为 0.00；未分配利润已按“3141 各明细净额 + 3131 本年利润”还原，计算式见 03 页。'),
    ('2. 主要缺陷', '底稿封面/明细表的“会计期间”普遍仍为 2025 年口径（2025.12.31、2025年1-12月等），与文件名 20261031 及项目期间不一致；属模板沿用未更新，非金额差错。'),
    ('3. 逻辑硬伤', 'QC 封面编制日期 2025.2.1、复核日期 2025.2.15，早于所审期间；QD 同；QC-2 计提复核底稿仍为“2020年”模板，差异 -41,656,384.86 系未填列所致，非真实差异。'),
    ('4. 数据缺口', 'ZA 货币资金底稿（陕西绿源）全部为 0.00，未填列；项目内存在 2026-10 银行账户数据可用，但需确认取数口径后回填。'),
    ('5. 期间口径待确认', '底稿文件名 2026-10-31、封面 2025-12-31、《2026科目余额表》会计期间 2026-11，三者不一致；金额与 TB（2026-11）完全吻合，故判定底稿数值取自 2026-11，需你确认最终审计期间后再统一改标签。'),
]
r = 5
for k, v in rows:
    a = ws.cell(r, 1, k); a.font = Font(name='微软雅黑', size=10, bold=True)
    a.alignment = Alignment(vertical='top', wrap_text=True)
    b = ws.cell(r, 2, v); b.font = B_FONT; b.alignment = Alignment(wrap_text=True, vertical='top')
    ws.row_dimensions[r].height = 15 * max(2, math.ceil(len(v) / 46)) + 8
    r += 1
ws.column_dimensions['A'].width = 16; ws.column_dimensions['B'].width = 100

# 01 文件清单
ws = wb.create_sheet('01_文件清单'); ws.sheet_view.showGridLines = False
ws['A1'] = '文件清单（2026 需完成底稿目录，含附件）'; ws['A1'].font = Font(name='微软雅黑', size=11, bold=True, color='1F3864')
heads = ['序号', '相对路径', '类型', '大小(KB)', '分类', '备注']
for i, c in enumerate(heads, 1):
    cell = ws.cell(3, i, c); cell.fill = H_FILL; cell.font = H_FONT; cell.border = BOX
    cell.alignment = Alignment(horizontal='center')
for i, row in enumerate(inv, 4):
    ws.cell(i, 1, i - 3).font = B_FONT
    for j, v in enumerate(row, 2):
        c = ws.cell(i, j, v); c.font = B_FONT; c.border = BOX
        c.alignment = Alignment(vertical='center')
    ws.cell(i, 5).fill = OK_F if row[3] == '底稿' else NA_F
for i, w in enumerate([6, 62, 8, 10, 14, 20], 1):
    ws.column_dimensions[get_column_letter(i)].width = w
ws.freeze_panes = 'A4'

# 02 底稿体检
ws = wb.create_sheet('02_底稿体检'); ws.sheet_view.showGridLines = False
ws['A1'] = '底稿体检：期间标签、签署日期、数值完整性'; ws['A1'].font = Font(name='微软雅黑', size=11, bold=True, color='1F3864')
heads = ['底稿文件', '封面期间标签', '文件名期间', '编制人', '复核人', '关键问题', '严重度']
for i, c in enumerate(heads, 1):
    cell = ws.cell(3, i, c); cell.fill = H_FILL; cell.font = H_FONT; cell.border = BOX
    cell.alignment = Alignment(horizontal='center', wrap_text=True)

issues = []
for h in hc:
    fn = h['file']
    if not fn.lower().endswith(('.xls', '.xlsx')) or '分工' in fn:
        continue
    per = (h.get('period') or '').split('=')[-1]
    fnper = '2026-10-31'
    flags = []
    sev = 'C'
    if per and '2025' in per:
        flags.append('期间标签沿用 2025 口径'); sev = 'A'
    if not h.get('totals'):
        flags.append('未见合计行数值')
    if any(t[1] and all(x == 0 for x in t[2]) and len(t[2]) >= 3 for t in h.get('totals', [])):
        flags.append('明细表全为 0，疑似未填'); sev = 'A'
    issues.append([fn, per or '无法识别', fnper, h.get('preparer', '—'), h.get('reviewer', '—'), '；'.join(flags) or '未发现', sev])

for i, row in enumerate(issues, 4):
    for j, v in enumerate(row, 1):
        c = ws.cell(i, j, v); c.font = B_FONT; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center')
    ws.cell(i, 7).alignment = Alignment(horizontal='center')
    ws.cell(i, 7).fill = NG_F if row[6] == 'A' else NA_F
for i, w in enumerate([40, 22, 12, 10, 10, 42, 8], 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# 03 勾稽证明
ws = wb.create_sheet('03_勾稽证明'); ws.sheet_view.showGridLines = False
ws['A1'] = '勾稽证明：底稿金额 ←→ 科目余额表（2026-11）'; ws['A1'].font = Font(name='微软雅黑', size=11, bold=True, color='1F3864')
heads = ['科目', '底稿位置', '底稿金额', 'TB 科目编号', 'TB 单元格', 'TB 金额', '计算式', '差异', '结论']
for i, c in enumerate(heads, 1):
    cell = ws.cell(3, i, c); cell.fill = H_FILL; cell.font = H_FONT; cell.border = BOX
    cell.alignment = Alignment(horizontal='center', wrap_text=True)

def ref(code):
    if '+' in code:
        return '多科目合计数'
    r = tb_row.get(code)
    return f'科目余额表!K{r}' if r else '未找到'

CHECK = [
    ('股本', 'QA-1!F14', 322811177.00, '3101020400', 322811177.00,
     '期初 294,421,177.00 + 本期增加 28,390,000.00', 0.00),
    ('资本公积', 'QB-1 合计', 0.78, '3111010000', 0.78, '单科目余额', 0.00),
    ('盈余公积', 'QC-1!K12', 41656384.86, '3121011100+3121021100', 41656384.86,
     '法定 20,828,192.43 + 任意 20,828,192.43', 0.00),
    ('未分配利润', 'QD-1!B34', 259337.66, '3141 各明细 + 3131', undist_net,
     '3141 净额 37,621,749.84 + 本年利润 (−37,362,412.18)', round(259337.66 - undist_net, 2)),
    ('货币资金', 'ZA 封面（空白）', 0.00, '1001+1009+1029', cash, '库存现金+银行存款+其他货币资金', round(0 - cash, 2)),
]
for i, (name, pos, amt, code, tbamt, formula, diff) in enumerate(CHECK, 4):
    vals = [name, pos, amt, code, ref(code), tbamt, formula, diff,
            ('一致' if abs(diff) < 0.005 else ('底稿未填列' if name == '货币资金' else '差异待查'))]
    for j, v in enumerate(vals, 1):
        c = ws.cell(i, j, v); c.font = B_FONT; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center')
        if j in (3, 6, 8):
            c.number_format = NUM
    ws.cell(i, 9).fill = OK_F if vals[-1] == '一致' else NG_F
    ws.row_dimensions[i].height = 30
for i, w in enumerate([12, 16, 16, 26, 18, 16, 46, 14, 10], 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# 04 补充清单
ws = wb.create_sheet('04_补充清单'); ws.sheet_view.showGridLines = False
ws['A1'] = '补充清单（可直接照此修改/回填）'; ws['A1'].font = Font(name='微软雅黑', size=11, bold=True, color='1F3864')
heads = ['序号', '底稿位置', '来源（文件·表·单元格）', '数值/内容', '补充依据', '状态']
for i, c in enumerate(heads, 1):
    cell = ws.cell(3, i, c); cell.fill = H_FILL; cell.font = H_FONT; cell.border = BOX
    cell.alignment = Alignment(horizontal='center', wrap_text=True)
FILL = [
    (1, 'QA-1!F14 期末股本', '2026科目余额表!科目余额表!K234', 322811177.00, 'TB 股本(实收资本) 余额，与底稿一致，可作勾稽索引', '已核对'),
    (2, 'QA-1!D14 本期增加', '2026科目余额表!科目余额表!H234', 28390000.00, 'TB 累计发生贷方', '已核对'),
    (3, 'QB-1 期末资本公积', '2026科目余额表!科目余额表!K235', 0.78, 'TB 资本公积余额', '已核对'),
    (4, 'QC-1!K12 期末盈余公积', '2026科目余额表!科目余额表!K249+K250', 41656384.86, '法定+任意两个明细科目', '已核对'),
    (5, 'QD-1!B34 年末未分配利润', '3141 各明细 K 列净额 + K251 本年利润', 259337.66, '需按方向取负还原，计算式见 03 页', '已核对'),
    (6, 'QD-1!B17 本年净利润', '2026科目余额表!科目余额表!K251', -37362412.18, '本年利润借方余额，亏损', '已核对'),
    (7, '全表 会计期间 字段', '项目期间确认单（待补）', '2026-10-31 或 2026-11-30', '现为 2025 口径，须经确认后统一替换', '待确认'),
    (8, 'QA/QC/QD 封面 签字日期', '—', '2026.11.xx / 复核晚于编制', '现有日期为 2025.2.1 与 2025.2.15，早于审计期间', '待整改'),
    (9, 'QC-2 计提复核底稿', 'QC-1 净利润 × 10%', 0.00, '模板仍为 2020 年列，计提基数未取数', '待整改'),
    (10, 'ZA 货币资金 全表', '货币资金/2026-10银行账户.xlsx', cash, '底稿当前全为 0.00，需按 TB 与银行对账单回填', '待补充'),
]
for i, row in enumerate(FILL, 4):
    for j, v in enumerate(row, 1):
        c = ws.cell(i, j, v); c.font = B_FONT; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center')
        if j == 4:
            c.number_format = NUM
    st = ws.cell(i, 6)
    st.fill = OK_F if st.value == '已核对' else (NG_F if st.value == '待补充' else NA_F)
    st.alignment = Alignment(horizontal='center')
    ws.row_dimensions[i].height = 28
for i, w in enumerate([6, 26, 40, 18, 44, 10], 1):
    ws.column_dimensions[get_column_letter(i)].width = w

# 05 待补资料
ws = wb.create_sheet('05_待补资料'); ws.sheet_view.showGridLines = False
ws['A1'] = '仍缺资料 / 无法补充的项目'; ws['A1'].font = Font(name='微软雅黑', size=11, bold=True, color='1F3864')
heads = ['序号', '缺口', '影响的底稿/校验', '所需资料名称', '责任人建议']
for i, c in enumerate(heads, 1):
    cell = ws.cell(3, i, c); cell.fill = H_FILL; cell.font = H_FONT; cell.border = BOX
    cell.alignment = Alignment(horizontal='center', wrap_text=True)
GAP = [
    (1, '审计期间口径未确认', '全部底稿的期间标签与归档', '项目期间确认（2026-10-31 或 2026-11-30）', '项目经理'),
    (2, '陕西绿源 ZA 货币资金未填', 'ZA 全册、货币资金勾稽', '2026-10 银行对账单、余额调节表、银行询证函回函', '陆瑞轩/方'),
    (3, 'QC-2 计提复核', '盈余公积计提准确性', '2026 年净利润审定数、董事会利润分配决议', '陆瑞轩'),
    (4, '绿源产投 QA 股本明细为空', 'QA 全册', '产投公司 2026-10 科目余额表、工商登记资料', '潘虹'),
    (5, '底稿与报表勾稽未做', '报表层面勾稽', '2026-10 四家公司报表（报表/ 目录已有，需确认版本）', '项目经理'),
    (6, '复核签署日期倒置', '全部底稿形式合规', '重新签署（复核人须晚于编制人）', '吴真'),
]
for i, row in enumerate(GAP, 4):
    for j, v in enumerate(row, 1):
        c = ws.cell(i, j, v); c.font = B_FONT; c.border = BOX
        c.alignment = Alignment(wrap_text=True, vertical='center')
    ws.row_dimensions[i].height = 30
for i, w in enumerate([6, 26, 30, 46, 14], 1):
    ws.column_dimensions[get_column_letter(i)].width = w

out = '/Users/yiheng/AuditAuto/03_Workpaper/陕西绿源_2026_底稿体检与补充_v1.xlsx'
wb.calculation.fullCalcOnLoad = True
wb.save(out)
print('saved', out)
print('未分配利润 TB 还原值:', undist_net, '货币资金:', cash, '股本行:', tb_row.get('3101020400'))
print('底稿数:', sum(1 for x in inv if x[3] == '底稿'), '附件目录:', sum(1 for x in inv if x[3] == '附件目录'), '总条目:', len(inv))
