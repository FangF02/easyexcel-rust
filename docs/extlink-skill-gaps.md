# 外链 skill（review-template-extlink-fill）× easyexcel-rust 对照

日期：2026-12-28
来源：`~/.dsh/skills/review-template-extlink-fill/SKILL.md` + `scripts/*.py`
（eng.py / fill2.py / ev7.py / rowops.py / match4.py / matcher3.py / selfcheck.py）。

## 1. 外链 skill 用到的 openpyxl 功能

### 读

| 用法 | 出现处 |
|---|---|
| `load_workbook(path, data_only=False)` + `data_only=True` 双视图 | eng.load / ev7.init |
| `wb.sheetnames` / `wb[name]` / `wb.worksheets` | match4 / fill2 |
| `ws.iter_rows()` / `ws.cell(r,c).value` / `cell.row` / `cell.column` | eng.effmap / matcher / match4 |
| `ws.max_row` / `ws.max_column` | match4 |
| `ws.merged_cells.ranges`（min_row/min_col/max_row/max_col） | eng.effmap |
| `get_column_letter` / `column_index_from_string` | fill2 / ev7 |
| `number_format`、fill（黄底/绿底）、`cell._style` | SKILL §7 / §8 |
| `ArrayFormula`（别碰） | SKILL §7 |

### 写 / 改

| 用法 | 出现处 |
|---|---|
| `cell.value = '=' + "'[附注.xlsx]表'!B59"` 写外链公式 | fill2 |
| `ExternalLink` / `ExternalBook` / `ExternalSheetNames` / `Relationship(TargetMode=External)` → `wbs._external_links.append(...)` | fill2（SKILL §5 明确：没有它会报错/丢链） |
| `wb.calculation.fullCalcOnLoad = True` | fill2 |
| `wb.save(OUT)` | fill2 |
| `ws.insert_rows(idx, n)` | rowops.shift_sheet（SKILL §6） |
| `ws.unmerge_cells(...)` / `ws.merge_cells(...)` | SKILL §6.1（insert_rows 不搬合并区） |
| `copy.copy(cell._style)` 新行样式 | SKILL §6.1 |
| `ws.column_dimensions[...].width` / `ws.row_dimensions[...].height` | SKILL §7 |
| `openpyxl.Workbook()` + `create_sheet` + `append` → 差异清单.xlsx | fill2 |
| 公式文本 diff（4326 个原公式未变） | SKILL §9 |

## 2. easyexcel-rust 现状对照

| 外链 skill 用法 | easyexcel-rust | 缺口 |
|---|---|---|
| 双视图（公式 + 缓存值） | ✅ `xlsx-dump` 每格给 `formula` + `value` | — |
| sheetnames / iter rows / cell value | ✅ dump JSON | — |
| max_row / max_column | ✅ `xlsx_rs.sheet_extents` / dump | — |
| merged_cells.ranges | ✅ dump `merges` | — |
| get_column_letter / column_index_from_string | ✅ xlsx_rs / xlsx_build 本地函数 | — |
| number_format / fill / 样式 | ✅ dump `styles.table` | — |
| ArrayFormula | ⚠️ 只有公式文本 + `xlsx_rs.array_formula_cells` 坐标 | 部分 |
| 写外链公式（string formula） | ✅ `xlsx-patch` `kind: formula` | — |
| **externalLink 部件** | ❌ 无 | **必须补** |
| **fullCalcOnLoad=True（改现有簿）** | ⚠️ xlsx-build 可设；xlsx-patch 不能改 calcPr | **必须补** |
| **xlsx insert_rows** | ❌ 无（.xls 已有） | **必须补** |
| **merge / unmerge 修改** | ⚠️ crate 有 `apply_sheet_layout(merge_ranges)`，CLI 没暴露 | **必须补** |
| **新行样式复制 `_style`** | ❌ xlsx-patch 只能改 value + numberFormat General | **必须补** |
| **列宽 / 行高写入** | ⚠️ 读有；`apply_sheet_layout` 只有列宽；行高没有 | 必须补 |
| 新建差异清单 workbook（多 sheet、append） | ✅ `xlsx-build` / `wf.xlsx_build` | — |
| 公式文本 diff | ✅ dump `formula` | — |

## 3. 需要补齐（按优先级）

### P0 —— 不补就没法完整重做外链 skill

1. **externalLink 部件写入**：`xl/externalLinks/externalLink1.xml` + `_rels/externalLink1.xml.rels`
   （Target=附注文件名，TargetMode=External）+ `workbook.xml.rels` 关系 + `workbook.xml` 的
   `<externalReferences>` + sheet 公式里的 `'[附注.xlsx]表'!B59`。
   现在 `xlsx-patch` 只能写公式文本，建不出这个部件 → Excel 打开会报错/丢链。
2. **xlsx insert_rows**：插行、移行、公式/合并区/跨表引用调整、复制上一行格式（xls 已有实现可参考）。
3. **merge / unmerge 修改**（配合 insert_rows 后重排合并区）。
4. **样式复制**：新行/新列从相邻格复制 font/fill/border/alignment/number_format（`_style`）。
5. **fullCalcOnLoad 写入**（改现有簿的 calcPr）。
6. **列宽 / 行高写入**（新增列复制同含义列宽）。

### P1

7. ArrayFormula 语义（读 + 原样保留）。
8. 现有簿里新增 sheet / 新增列。
9. 外部链接的读取（dump 目前没有 externalLinks 字段）。

## 4. 结论

外链 skill 的**读**部分（双视图、合并区、样式、列字母）基本已覆盖；
真正卡住的是**写**：**externalLink 部件、xlsx insert_rows、merge/unmerge、样式复制、fullCalcOnLoad**。
