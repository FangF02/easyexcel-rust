# .xls 改写路径预览（2026-12-28）

样例：`QC-盈余公积-雄安国联-20261031.xls`（BIFF8，86,528 字节）
读取结果：9 张表 / 412 个 cell / 60 条公式 / 2711 条样式 / 70 个合并区。

## 两条 .xls 写入路径

### 1. 模型全量重写 `read_path → Workbook → write_path`

**在真实底稿上被拒绝（fail-closed）**：

```
write_path refused: unsupported feature: generated BIFF8 model write cannot preserve
opaque/VBA CFB parts; use Biff8TemplatePackage with an explicit macro policy
```

`write_path` 的校验还会拒绝：defined_names、metadata、sheet opaque、tables、spills。
→ 这条路径**不能用于改真实底稿**（它从模型重建整个 BIFF8，会丢东西，所以直接报错不写）。

### 2. 模板记录级改写 `Biff8TemplatePackage`（推荐、生产用）

`from_bytes → set_cell / insert_rows → to_bytes`：只动目标记录，其他记录保留。

预览：对 `QC-1明细表!C5` 做一次 `set_cell(123.45)` 后的实测：

| 检查 | 结果 |
|---|---|
| 语义差异 | 只有目标格 `(4,2)` 变了：None → 123.45 |
| merges / rowh / colw / maxrow / maxcol | 完全一致 |
| CFB 流（5 个） | 只有 `Workbook` 变了；`\x01CompObj` / SummaryInformation / DocumentSummaryInformation / `ETExtData` 字节不变 |
| 记录总数 | 2225 → 2218（-7） |

记录级变化（其余记录逐字节相同）：

| 记录 | 前 → 后 | 说明 |
|---|---:|---|
| INDEX (0x20b) | 9 → 0 | 加速索引，结构改动后作废，删除；Excel 打开会重建 |
| DBCELL (0xd7) | 10 → 0 | 同上 |
| MULBLANK (0xbe) | 266 → 265 | 目标格所在的压缩 run 被拆开 |
| BLANK (0x201) | 73 → 85 | 拆分后的单格 |
| RK (0x27e) | 6 → 7 | 拆分出来的数值格 |
| BOUNDSHEET (0x85) | 偏移更新 | 记录变短后重算各表流偏移 |

## 结论

- 改真实 `.xls` 用 **Biff8TemplatePackage**：除了目标格、压缩 run 拆分、INDEX/DBCELL 重排，
  其他记录/流都保留。
- `write_path` 模型重写在真实底稿上会直接拒绝——不是 bug，是防止悄悄丢格式。
- `insert_rows` 已按 Excel 插入行语义验证（见 `docs/xls-insert-rows.md`）。
