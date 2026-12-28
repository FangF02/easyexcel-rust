# XLS insert rows (Excel-compatible)

`Biff8TemplatePackage::insert_rows(sheet, at_row, count)` (0-based `at_row`)
adds `count` blank rows at `at_row`, matching Excel's *Insert Sheet Rows*
(whole-row insert):

- cells at/below `at_row` shift down (values and formulas);
- formula references adjust like Excel: references to moved rows shift, and a
  range that spans the insertion point grows (e.g. `SUM(A1:A3)` with an insert
  at row 2 becomes `SUM(A1:A4)`); this includes 3-D references from *other*
  sheets (`='QC-1明细表'!C12` -> `C13`);
- merged ranges, conditional formatting, data validations, names, hyperlinks,
  notes and drawing anchors shift with the rows;
- the new rows are blank and copy the per-column cell formats (XF) of the row
  directly above (`at_row - 1`); no values or formulas are copied;
- ROW records shift with their rows and the new rows copy the ROW record
  (row height / hidden / default XF flags) of the row above.

On error (unknown sheet, >65536 rows) the package is left unchanged.

## CLI

```
easyexcel-cli xls-insert-rows <in.xls> <out.xls> <sheet> <at_row_0based> <count>
```

## Excel reference check (2026-12-28)

Reference produced with Microsoft Excel 16.118.1 via AppleScript
(`insert into range (entire row of range "A10") shift shift down` on
`QC-盈余公积-雄安国联-20261031.xls`, sheet `QC-1明细表`), then the same insert with
`easyexcel-cli xls-insert-rows` on the original file. After converting both to
xlsx with LibreOffice and comparing with openpyxl:

| check | Excel vs Rust |
|---|---:|
| cell values and formula text (all 9 sheets) | 0 differences |
| fonts / fills / borders / alignment / number_format | 0 differences |
| merged ranges (as sets) | equal |
| row heights, column widths, max row/col | equal |

The same comparison was repeated with an insert at Excel row 8 (inside the
merged header area): 0 value/style differences as well.

Note: Excel rewrites the workbook (renumbers XF records etc.), so the files are
not byte-identical; the comparison is semantic. Individual `BLANK` records for
the new row compare equal in meaning to Excel's `MULBLANK` runs.

## Tests

`cargo test -p easyexcel-xls --lib insert_rows`:

- values shift, new row copies anchor XF, shifted row keeps its XF;
- merges shift and a spanning formula range expands;
- ROW records: new rows get the anchor height, old heights shift;
- overflow / missing sheet / count=0.
