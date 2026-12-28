"""把 .xls 底稿模板转成 .xlsx（保留文字/合并/列宽/行高），供填列。"""
import sys
sys.path.insert(0, '/Users/yiheng/AuditAuto')
import xlsrd
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

THIN = Side(style='thin', color='000000')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def convert(src, dst, skip=('temp', 'QEQTTMP', 'STSLPNQ')):
    wb_in = xlsrd.parse(src)
    wb = Workbook()
    wb.remove(wb.active)
    for name, sh in wb_in.items():
        if name in skip:
            continue
        ws = wb.create_sheet(name[:31])
        ws.sheet_view.showGridLines = False
        for (r, c), v in sh['cells'].items():
            cell = ws.cell(r + 1, c + 1, v)
            cell.font = Font(name='宋体', size=10)
            cell.alignment = Alignment(vertical='center', wrap_text=False)
            if isinstance(v, float):
                cell.number_format = '#,##0.00;[Red](#,##0.00)'
        for c, w in sh.get('colw', {}).items():
            if c <= 40:
                ws.column_dimensions[get_column_letter(c + 1)].width = max(6, min(w, 40))
        for r, h in sh.get('rowh', {}).items():
            if r <= 80:
                ws.row_dimensions[r + 1].height = max(12, min(h, 60))
        for (r1, c1, r2, c2) in sh.get('merges', []):
            try:
                ws.merge_cells(start_row=r1 + 1, start_column=c1 + 1,
                               end_row=r2 + 1, end_column=c2 + 1)
            except Exception:
                pass
        for row in ws.iter_rows(min_row=1, max_row=min(sh['maxrow'] + 1, 80),
                                min_col=1, max_col=min(sh['maxcol'] + 1, 20)):
            for cell in row:
                if cell.value is not None:
                    cell.border = BOX
    wb.save(dst)
    return dst
