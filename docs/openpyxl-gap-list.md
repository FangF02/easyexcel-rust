# openpyxl → easyexcel-rust 差异清单

日期：2026-12-28

**口径**：先看 AuditAuto 实际用到的 openpyxl 能力，再补充 openpyxl 的常用功能。
依据：`docs/openpyxl-parity.md`、`wf/wpdiff.py` 的 CAPABILITIES 表、`easyexcel-cli xlsx-dump`
的实际 JSON 字段、`easyexcel-model` 的 `Workbook`/`Sheet` 字段。

**一句话**：AuditAuto 生产路径用到的 openpyxl 能力已经覆盖（rust-anything 回放 42/42）；
若把 easyexcel-rust 当 openpyxl 的通用替代品，还有下面的缺口。

## 1. 已覆盖（AuditAuto 用到的）

| 能力 | 现状 |
|---|---|
| 单元格值 / 公式文本 / 缓存值（shared formula 展开） | `xlsx-dump` cell `kind` + `formula` + `value` |
| 样式：font（name/size/bold/italic/underline/strike/color）、fill（pattern/fg/bg）、border（四边 style/color）、alignment（h/v/wrap）、number_format | `styles.table` + cell `style` 索引 |
| 合并、冻结、行高/隐藏、列宽/隐藏、sheet 可见性、definedNames、showGridLines、默认行高列宽、dateSystem、fullCalcOnLoad、metadata（title/author/company） | `sheets[]` 字段 |
| 新表写入（样式/合并/列宽行高/冻结/网格线/全量重算） | `xlsx-build` → `wf/xlsx_build.py` |
| 改旧表：改值（text/number/bool/formula/error/empty）+ number_format→General，无损 | `xlsx-patch` → `wf/xlsx_rs.patch_file` |
| 读取 15 个 API × 16 张 ledger xlsx | rust-anything 记录回放 42/42 |

## 2. 缺口 — 读取 / 解析

`xlsx-dump` 的 sheet 字段只有：`name / visibility / cells / merges / frozen / showGridLines /
defaultColWidth / defaultRowHeight / rows / columns / tableCount / opaquePartCount`；
`easyexcel-model` 的 `Sheet` 里也没有以下字段（不是 dump 没打印，是模型没有）。

| # | 能力 | openpyxl | easyexcel-rust | 影响 |
|---|---|---|---|---|
| R1 | 条件格式 conditional_formatting（sqref、规则、dxf） | 读 | **无** | 高 |
| R2 | 数据验证 data_validations | 读 | **无** | 高 |
| R3 | 批注 comments（文本；富文本 runs 被拍平） | 读 | **无读取**（模板包有 set/remove comment 写接口） | 中 |
| R4 | 图片 images（锚点、字节） | 读 | **无**（只有 opaquePartCount） | 中 |
| R5 | 图表 charts | 部分读 | **无** | 中 |
| R6 | 透视表 pivots | 只能数个 | **无** | 中 |
| R7 | 超链接 hyperlinks | 读 | **无读取**（模板包有 set_template_hyperlink 写接口） | 中 |
| R8 | 自动筛选 auto_filter | 读 | **无** | 中 |
| R9 | 工作表保护 protection | 读 | **无**（模板包有 protect_sheet 写接口） | 中 |
| R10 | 页眉页脚 oddHeader/Footer 等 | 读 | **无** | 低 |
| R11 | 页面设置 page_setup / page_margins | 读 | **无** | 低 |
| R12 | 打印区域 / 打印标题 print_area / print_title_rows | 读 | **无**（`definedNames` 里或可见 `_xlnm.Print_Area`，但没有 ws.print_area 等字段） | 中 |
| R13 | 分页符 row_breaks / col_breaks | 读 | **无** | 低 |
| R14 | sheet view 属性（zoom、tabColor 等） | 读 | **无** | 低 |
| R15 | 行/列 outline level、collapsed | 读 | **无** | 低 |
| R16 | 富文本 runs | 部分读 | **无** | 低 |
| R17 | 外部链接 externalLinks | 读 | **无** | 低 |
| R18 | 主题 theme（loaded_theme / 主题色） | 读 | **无**（主题色只有 theme 编号，无主题色表） | 低 |
| R19 | 形状 / 控件 / VML | 不读 | **无** | 低 |
| R20 | Table 对象 | 读（ref/列/样式） | 只有 `tableCount`，无 ref/列名/样式 | 中 |
| R21 | 高级对齐：textRotation / indent / shrinkToFit | 读 | **无** | 低 |
| R22 | 边框 diagonal | 读 | **无**（只有 left/right/top/bottom） | 低 |
| R23 | 数组公式 / 数据表公式的对象语义 | `ArrayFormula` / `DataTableFormula` | dump 只给公式文本；`xlsx_rs.array_formula_cells` 另给坐标 | 低 |
| R24 | calcChain | 判存在 | **无** | 低 |
| R25 | 加密 xlsx 读取 | 看 openpyxl 版本，不在本次验证范围 | crate 支持 Agile 加密，CLI 未暴露 | 低 |

## 3. 缺口 — 写入 / 编辑

| # | 能力 | 现状 |
|---|---|---|
| W1 | 改字体 / 填充 / 边框 / 对齐等样式 | **无**：`xlsx-patch` 只有 set_cell + numberFormat→General |
| W2 | 改列宽 / 行高 / 冻结 / 合并区 | **无**（`apply_sheet_layout` 存在但 CLI 未暴露） |
| W3 | 插入 / 删除行（.xlsx） | **无**（.xls 的 `insert_rows` 已实现） |
| W4 | 增删 / 重命名 sheet | **无** via CLI（`create_sheet`/`ensure_sheet` 存在） |
| W5 | 条件格式 / 数据验证写入 | **无** |
| W6 | 批注 / 超链接 / 图片写入 | crate 模板包有接口，**CLI 未暴露** |
| W7 | 图表写入 | `import_chart` 存在，**CLI 未暴露** |
| W8 | 页面设置 / 打印设置 / 页眉页脚写入 | **无** |
| W9 | 公式写入 | 支持（`kind: formula`），但不写缓存值（需 Excel 重算） |
| W10 | 外链静态化（SETTINGS_FREEZE=1） | **未实现**，`_apply_xlsx_direct` 直接返回 False |
| W11 | `xlsx-rewrite` 整本重写 | 会掉样式，**只能诊断用**，不能改真实底稿 |

## 4. 其它差异

- openpyxl 是 Python 对象模型；easyexcel-rust 是 Rust crate + JSON CLI，没有 API 兼容层。
- 公式计算：两边都不算（openpyxl 也不重算），都读文件里的缓存值。
- openpyxl 有 `read_only`/`write_only` 流式模式；easyexcel 有事件读取（crate 内），CLI dump 是全量。
- `wf/wpdiff.py`（差异诊断基准）仍用 openpyxl；`rust-anything analyze` 把它判为 blocked。

## 5. 按场景的优先级

- **只在 AuditAuto 当前读写流程里用**：缺口不影响（已 42/42 验证）。
- **要把底稿诊断（wpdiff）也迁完**：先补 R1–R2（条件格式/数据验证），再补 R3/R4/R7/R9/R12/R20。
- **要当通用 openpyxl 编辑替代**：先补 W1–W4（样式、行列操作、sheet 操作），再补 R 类读取。

## 6. 更新 2026-12-30 — 外链 skill 的 P0 已补齐

| P0 项 | 状态 | 实现 |
|---|---|---|
| externalLink 部件 | ✅ | `OoxmlTemplatePackage::add_external_link` + CLI `externalLinks` |
| xlsx insert_rows | ✅ | `OoxmlTemplatePackage::insert_rows` + CLI `insertRows` |
| merge / unmerge | ✅ | `add_merge_ranges` / `remove_merge_ranges` + CLI `merges` |
| 样式复制 | ✅ | `copy_cell_styles`（复制 s 索引） + CLI `styleCopies` |
| fullCalcOnLoad 写入 | ✅ | `set_full_calc_on_load` + CLI `fullCalcOnLoad` |
| 列宽 / 行高写入 | ✅ | `apply_sheet_layout`（列宽，已暴露 CLI `columnWidths`） / `set_row_heights` + CLI `rowHeights` |

用法见 `docs/xlsx-gap-p0-usage.md`。仍未补（P1）：ArrayFormula 语义、
现有簿加 sheet/加列、externalLinks 读取（dump 还没有该字段）、冻结/页面设置写入等。
