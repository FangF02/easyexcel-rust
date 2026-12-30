# xlsx 差距 P0 补齐用法（2026-12-30）

`easyexcel-cli xlsx-patch <in.xlsx> <out.xlsx> <spec.json>` 的 spec 新增可选字段
（原来的 `ops` 仍是单元格写值）：

```json
{
  "ops": [{"sheet":"S","cell":"B2","value":"='[附注.xlsx]Sheet1'!B5","kind":"formula"}],
  "insertRows": [{"sheet":"QC-1明细表","atRow":9,"count":1}],
  "merges": {
    "add": [{"sheet":"S","firstRow":14,"lastRow":14,"firstColumn":0,"lastColumn":1}],
    "remove": [{"sheet":"S","ref":"A15:B15"}]
  },
  "styleCopies": [{"sheet":"S","from":"A3","to":["B2","C2"]}],
  "rowHeights": [{"sheet":"S","row":14,"height":22.5}],
  "columnWidths": [{"sheet":"S","column":0,"width":20}],
  "externalLinks": [{"target":"附注模版.xlsx","sheetNames":["Sheet1","Sheet2"]}],
  "fullCalcOnLoad": true
}
```

处理顺序：`insertRows` → `ops` → `externalLinks` → `fullCalcOnLoad` → `merges` →
`styleCopies` → `rowHeights` → `columnWidths`。

## 对应 Rust API（OoxmlTemplatePackage）

| spec 字段 | API |
|---|---|
| insertRows | `insert_rows(sheet, at_row, count)` |
| ops | `set_cell(sheet, row, col, &TemplateCellValue)` / `set_cell_number_format_general` |
| externalLinks | `add_external_link(target, &sheet_names) -> rId` |
| fullCalcOnLoad | `set_full_calc_on_load(bool)` |
| merges.add | `add_merge_ranges(sheet, &[TemplateMergeRange])` |
| merges.remove | `remove_merge_ranges(sheet, &["A15:B15"])` |
| styleCopies | `copy_cell_styles(sheet, "A3", &["B2"])` |
| rowHeights | `set_row_heights(sheet, &[(row, height)])` |
| columnWidths | `apply_sheet_layout(sheet, &[(col, width)], &[])` |

## insert_rows（xlsx）做了什么

- `at_row`（0 基）及以下的行下移 `count` 行（row / cell 的 r 引用）。
- 公式文本里的 A1 引用：`>= at_row+1` 的行 +count；跨插入点的区间会扩大
  （`SUM(A1:A3)` 插在第 2 行 → `SUM(A1:A4)`）。
- 跨表限定引用（`'QC-1明细表'!E12`）也会跟着移（别的 sheet 的公式里）。
- 合并区、条件格式 sqref、数据验证 sqref、超链接 ref、自动筛选 ref、
  CF/DV 公式、workbook definedNames 里的行引用一起调整。
- 新行为空，复制上一行的单元格样式（s）和行属性（ht/customHeight…）。
- 重算 dimension。

实测（`QC-盈余公积-山东绿源`，`QC-1明细表` atRow=9 插 1 行）：
行 10 变空行、样式与行 9 完全一致；原行 10.. 下移；`SUM(R8:R11)` → `SUM(R8:R12)`；
`QC-0调整分录!C9` 的 `='QC-1明细表'!E12` → `E13`。

## 已验证

用 openpyxl 读回 `xlsx-patch` 输出：
- externalLinks：`wb._external_links` 从 1 条变 2 条，新 target/sheetNames 正确；
- fullCalcOnLoad：true；
- merges 增删、row height 22.5、column width 20、style_id 一致；
- insert_rows：值/公式/合并/样式/行高如上面所述。

单元测试：easyexcel-xlsx 540 passed。
