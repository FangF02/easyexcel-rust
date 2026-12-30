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

## 2026-12-30 第二批：写侧其余差距

xlsx-patch spec 又加了这些字段（同一个 spec 可混用）：

| spec 字段 | 说明 |
|---|---|
| `insertCols`: `[{"sheet","atCol","count"}]` | 插列：列右移、公式列引用/合并区/sqref 跟着动、新列复制左邻列样式和列宽 |
| `deleteRows`: `[{"sheet","atRow","count"}]` | 删行：下面行上移、公式/合并区/sqref 调整（指向删除块内的引用**钳到删除首行**，不是 #REF!，近似） |
| `freezePanes`: `[{"sheet","rows","cols"}]` | 冻结窗格（0,0 取消冻结） |
| `pageSetup`: `[{...}]` | orientation/paperSize/scale/fitToWidth/fitToHeight/margins/oddHeader/oddFooter/printArea/printTitlesRows/printTitlesCols |
| `comments`: `[{"sheet","row","col","text","author","visible"}]` | 批注（行列为 0 基） |
| `hyperlinks`: `[{"sheet","row","col","address","type":"url"\|"document"\|"email"\|"file"}]` | 超链接 |
| `images`: `[{"sheet","row","col","file":"/path/pic.png"}]` | 图片 |
| `stylePatches`: `[{"sheet","cell":"A1","bold":true,"italic":true,"fontSize":14,"fontName":"Arial","fontColor":"FFFF0000","fillColor":"FFFFFF00","horizontal":"center","vertical":"center","wrapText":true,"numberFormat":"0.00"}]` | 在格现有样式上改字体/填充/对齐/数字格式（新 cellXfs 条目） |

新 CLI 子命令：

```
easyexcel-cli xlsx-encrypt <in.xlsx> <out.xlsx> <password>
easyexcel-cli xlsx-decrypt <in.xlsx> <out.xlsx> <password>
```

还修了一个老 bug：worksheet 根节点没有 `xmlns:r` 时（WPS 生成的表），写超链接/
批注/图片会写出未绑定前缀 → Excel 打不开；现在会自动补 `xmlns:r`。

仍未做：条件格式/数据验证写入、图表 CLI、ArrayFormula 语义。

## 2026-12-30 第三批：剩下的写入差距

| spec 字段 | 说明 |
|---|---|
| `dataValidations`: `[{"sheet","sqref","type":"list","items":["是","否"]}]` | 数据验证。也支持 operator/formula1/formula2/allowBlank/showErrorMessage/errorTitle/error/showInputMessage/promptTitle/prompt |
| `conditionalFormats`: `[{"sheet","sqref":"B8:B12","type":"cellIs","operator":"greaterThan","formula":"0","fillColor":"FFFFC7CE","fontColor":"FF9C0006","bold":true}]` | 条件格式（cellIs/expression），自动建 dxf 并分配 priority |
| `charts`: `[{"sheet","type":"bar","title":"…","anchor":{"firstRow":17,"firstColumn":0,"lastRow":31,"lastColumn":8},"series":[{"name":"期末","categories":"S!A8:A12","values":"S!E8:E12"}]}]` | 图表（bar/line/pie）：内部用 generation 生成一个含图表的 compiled xlsx，再 `import_chart` 合入模板 |
| `arrayFormulas`: `[{"sheet","sqref":"A16:B17","formula":"A8:B9*2"}]` | 数组公式：左上格 `<f t="array" ref="…">` |

新子命令：

```
easyexcel-cli xlsx-array-formulas <file.xlsx>
# -> {"sheets":[{"name":"QC-1明细表","arrayFormulas":[{"ref":"A16:B17","formula":"A8:B9*2"}]}]}
```

至此截图里 9 项写侧差距全部有实现。
