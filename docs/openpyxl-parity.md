# AuditAuto: openpyxl → easyexcel-rust parity

This fork is the Rust engine for replacing the openpyxl call sites in AuditAuto's
workpaper workflow. Scope means **every openpyxl capability AuditAuto actually
uses** (read values/formulas, style/formula metadata for guards, new-workbook
writing with styles, lossless edits of existing `.xlsx`, diagnostics), not an
API-identical clone of the whole openpyxl library.

## Inventory (2026-12-24)

- 20 production Python modules import openpyxl (`wf/*.py` + top-level build
  scripts); 9 test modules use it only to build fixtures.
- Imported API surface: `Workbook`, `load_workbook`, `Font`, `PatternFill`,
  `Alignment`, `Border`, `Side`, `get_column_letter`, `column_index_from_string`,
  `ArrayFormula`, `DataTableFormula`.
- Read-side properties in use: cell values / formula strings, `font`, `fill`,
  `alignment`, `border`, `number_format`, `data_type`, `row_dimensions`,
  `column_dimensions`, `merged_cells`, `freeze_panes`, `page_setup`,
  `page_margins`, `print_area`, `print_title_rows/cols`, `auto_filter`,
  `defined_names`, `protection`, `conditional_formatting`, `data_validations`,
  `sheet_state`, `sheet_view`, `sheet_properties`, `_images`, `_charts`,
  `_pivots`, `_hyperlinks`.
- Write-side modules: `build_report.py`, `build_workpaper.py`, `fill_qd.py`,
  `to_xlsx.py` create a new `Workbook()` and apply styles; `wf/settings.py`'s
  `_apply_xlsx_direct` is an existing-xlsx edit and is disabled by F3 (openpyxl
  re-save is lossy), to be replaced by a zip/XML surgical patch.

## Phase 1 — read parity (`easyexcel-cli xlsx-dump`)

New crate `crates/easyexcel-cli` exposes a JSON dump of
`easyexcel_xlsx::read_path(...)`:

```
cargo run -p easyexcel-cli -- xlsx-dump --pretty file.xlsx
```

It emits sheets, cells (value + formula + cached value + style index), merged
ranges, frozen panes, row/column metadata, defined names and metadata.

### Fixed while checking parity

OOXML shared formulas: only the group master carries `<f t="shared" si="0">SUM(E6:E8)</f>`;
siblings are `<f t="shared" si="0"/>` and need the master text translated by
their offset (e.g. `F9 → SUM(F6:F8)`). `reader.rs` previously stored an empty
formula text for every sibling. Added `xlsx/shared_formula.rs` (openpyxl
Translator-compatible range/reference translation) and wired it into
`parse_worksheet`. Tests: `cargo test -p easyexcel-xlsx --lib shared_formula`.

### Result on the 16 ledger .xlsx workpapers

- After the shared-formula fix: **16/16 have zero value/formula mismatches**
  against `openpyxl.load_workbook(..., data_only=False)` after normalizing
  openpyxl's date → serial conversion and `ArrayFormula` wrapper.
- Strict cell-membership differences remain in 3 files (57 cells) and are
  openpyxl masking conventions, not missing data:
  - 52 inline-string cells whose text is empty (`openpyxl` reports `None`);
  - 5 merged non-anchor cells (openpyxl returns `MergedCell` with `None`,
    our model keeps the stored value the XML carries).
- Full suite: `cargo test -p easyexcel-xlsx --lib` → 532 passed.

## Next

1. Normalize the two openpyxl masking conventions in the Python-facing dump.
2. Compare style rows/columns/freeze/merges and `xlsx_cache`'s
   formula / yellow-fill / non-black-font detection (xlsx_cache.py) against
   openpyxl on the same 16 files.
3. Extend the CLI with the write-side operations (new workbook with styles).
4. Existing-xlsx edits: zip/XML surgical patch, not a model rewrite.

## Phase 1b — xlsx_cache gate metadata

`xlsx_cache.scan_structure` needs the same three maps as openpyxl: formula
coords, yellow-fill coords, non-black-font coords. The CLI dump now also emits
the whole style table (`font`, `fill`, number format, alignment, borders).

- `Color` in easyexcel-model now keeps the original source: `argb` or
  `indexed` or `theme` (previously indexed/theme colours were silently dropped
  to AUTO by `parse_color`). xlsx `styles.rs` reads `indexed=` / `theme=`.
- Parity vs `xlsx_cache.scan_structure` on the same 16 .xlsx (after applying
  openpyxl's own masking: merged non-anchor cells have no openpyxl style and
  no value):
  - formula maps: 16/16; one array-formula cell (`ZA-货币资金-天津绿源` 封面!G40)
    is skipped by Python `isinstance(val, str)` because openpyxl returns an
    `ArrayFormula` object — not a semantic value mismatch.
  - yellow fills: 16/16 exact after applying the merged-cell masking above.
  - non-black fonts: 16/16 exact after using formula-string (not cached value)
    for the `val not in (None, "")` condition, matching xlsx_cache.
- `cargo test -p easyexcel-model --lib`: 285 passed;
  `cargo test -p easyexcel-xlsx --lib`: 532 passed.
