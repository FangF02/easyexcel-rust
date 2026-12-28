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

## Phase 2 — Python read bridge (wf/xlsx_rs.py)

`wf/xlsx_rs.py` calls `easyexcel-cli xlsx-dump`, with masking normalizations for
openpyxl semantics. It is now the **default** engine for the wired read paths
(`AUDIT_XLSX_ENGINE` unset → rust; `AUDIT_XLSX_ENGINE=openpyxl` still works).

| AuditAuto read API | parity vs openpyxl (16 ledger .xlsx) |
|---|---|
| `xlsx_cache.scan_structure` | 16/16 (formulas, yellow fills, non-black fonts, sheet rows/cols/counts) |
| `wpd._parse` (data_only view) | 16/16 |
| `scan.load_cover` / `scan.parse_assign_file` | 16/16 |
| `dossier._sheet_cells` | 16/16 |
| `detail_data._parse_statement_file` | 16/16 |
| `verify._parse_workbook_values` | 16/16 |
| `fj_helper._load_grid` | 16/16 |
| `copy_static.read_balance_sheet` / `read_income_statement` | 16/16 |
| `probe.load` | 16/16 values/styles; merges equal as a set (openpyxl's `MultiCellRange.ranges` is unordered) |
| `tb_import._load_rows` | 16/16 values/styles; merges equal as a set |
| `settings._sheet_cells` / `_sheet_cached` / `detect_sheets` | 16/16 |
| `healthcheck.load_book` | 16/16 |

Notable parity fixes in `wf/xlsx_rs.py`:
- shared formula siblings: fixed in Rust `reader.rs` + `shared_formula.rs`;
- array formulas: excluded from the formula map to match xlsx_cache's
  `isinstance(val, str)` filter; raw `<f t="array">` is detected separately;
- merged non-anchor cells: openpyxl turns them into `MergedCell` in normal
  mode; read-only `cell_values` does NOT mask them (matches `data_only=True,
  read_only=True`);
- dates: serial → `datetime` following `dateSystem` + number format;
- empty shared-string `''` vs inline-string `None`; `<dimension>` max row for
  the read_only view; typed row/col extents from cells+merges+row metadata;
- `settings` write changes: `number_format="General"` reproduces openpyxl
  (`Style` clone with `numFmtId=0`, new XF if needed; shared old style untouched).

## Phase 3 — new workbooks (xlsx-build + wf/xlsx_build.py)

- `easyexcel-cli xlsx-build <spec.json> <out.xlsx>`: JSON → Workbook/Sheet/Cell/Style → `write_path`.
  Supports styles (font/fill/numberFormat/alignment/borders), merges, row heights,
  column widths, frozen panes, visibility, activeSheet, showGridLines, fullCalcOnLoad.
- `wf/xlsx_build.py`: openpyxl-compatible write facade (`Workbook`, `Worksheet`, `Cell`,
  `Font`, `PatternFill`, `Alignment`, `Border`, `Side`, `load_workbook(data_only=...)`,
  column/row dimensions, merges, freeze, flags). Four writer scripts now import it
  and have **zero openpyxl imports**: `build_report.py`, `build_workpaper.py`,
  `fill_qd.py`, `to_xlsx.py`.
- Rust model/XML: `Color` source kinds (argb/indexed/theme), builtin number-format
  table aligned with Excel/openpyxl (`builtin_format_code` ids 5–8, 37–44),
  `Sheet.show_grid_lines`, `Workbook.full_calc_on_load`, `xlsx-build` numeric
  `valueText` parsing (fixes `serde_json::Value` f64 1-ULP; facade passes `%.16g`
  text to match openpyxl).
- Differential results (same input, old openpyxl vs xlsx_build; temp outputs):
  - `build_report.py`: 558 used cells, value diff 0, style diff 0, merges/freeze/colw/rowh/flags/dims all equal.
  - `build_workpaper.py`: 640 used cells, value diff 0; all style semantic equal after normalizing openpyxl default-font `name/size=None + theme1` vs Rust Calibri 11/no color (40 default-font representations).
  - `fill_qd.py`: 482 used cells, value diff 0; same default-font color representation only (116 cells).
  - `to_xlsx.py`: 5 ledger .xls (incl. 11.4 MB), 553/629/487/1175/9785 used cells; value diff 0; sheet/merges/freeze/dims equal.

## Phase 4 — existing .xlsx lossless edit

- `xlsx-rewrite` (read model → write_path) is NOT used for existing workbooks:
  it loses styles (2696 used cells diff; fonts 38→19 etc). Kept only as a
  write-fidelity diagnostic.
- `easyexcel-cli xlsx-patch <in> <out> <spec.json>` uses `OoxmlTemplatePackage.set_cell`:
  changes only the target worksheet XML; other ZIP entries byte-identical in smoke.
  Supports text/number/bool/formula/error/empty, plus `numberFormat:"General"`
  via `TemplatePackage.set_cell_number_format_general` / `template_styles.rs`
  `general_number_format_style` / `template_xml::set_cell_style_index`.
- `wf/settings._apply_xlsx_direct` with default rust:
  - maps change entries → xlsx-patch ops (`ws[cell]=new` + number_format General);
  - smoke: `QC-盈余公积-山东绿源` 1-cell change → 18/19 ZIP entries byte-identical,
    only `xl/worksheets/sheet6.xml` changed, style index preserved; a
    number-format smoke changes only the intended shared style.
  - `SETTINGS_FREEZE=1` currently returns False (external-link staticization not implemented).
- `xlsx-patch` is idempotent for empty ops; only `.xlsx/.xlsm` pass through the rust branch.

## Phase 5 — regression

- Rust: `cargo test -p easyexcel-model --lib` 285 passed; `cargo test -p easyexcel-xlsx --lib` 532 passed.
- AuditAuto full pytest under default rust (2026-12-25): **700 passed, 6 skipped, 5 failed**.
  5 failures are data/ledger drift unrelated to migration (`test_onboard` expects 152 workpapers,
  now 157; `test_regress` live/fast/full gate; `test_learn` gate cascades).
- Header test after fixing bare import: 175 passed.
- The temporary differential harnesses live under `/tmp/xlsprobe/` (rebuildable; key files
  include `build_report_{old,new}.xlsx`, `build_workpaper_{old,new}.xlsx`, `final_fill_qd.xlsx`,
  `tx_{old,new}_{0..4}.xlsx`).

### Remaining

- `wf/wpdiff.py` still imports openpyxl for its diagnostic inventory/diff (large capability
  matrix; not yet ported).
- Already-wired modules still retain openpyxl fallback branches/imports under
  `AUDIT_XLSX_ENGINE=openpyxl`.
- `xlsx-rewrite` residual style fidelity is not needed for production and remains a
  diagnostic (xlsx-patch handles existing edits).

## Phase 6 — removing eager openpyxl dependency

- `wf/xlsx_cache.py`, `wf/fj_helper.py`: removed top-level openpyxl imports;
  the openpyxl branches import lazily only when `AUDIT_XLSX_ENGINE=openpyxl`.
  fj_helper has local `get_column_letter` / `column_index_from_string`.
- `wf/xlsx_rs.py`: `openpyxl.styles.numbers.is_date_format` and
  `openpyxl.utils.datetime.from_excel` were replaced with pure-Python copies
  (`_is_date_format`, `_from_excel`). Full date-predicate parity over 4908
  distinct style number formats = 0 mismatches; `wpd._parse` on all 16 xlsx is
  identical with openpyxl blocked from import.
- `wf/fill_qd.py` (wf/) `read_distribution` `.xlsx` branch now uses
  `xlsx_rs.normal_view` + `sheet_extents` (synthetic distribution sheet returns
  the same dict as old openpyxl).
- Default import smoke test with `sys.modules['openpyxl']=None` passed for the
  main read modules.

Remaining: wpdiff's diagnostic inventory/diff still uses openpyxl (it was the
openpyxl capability measurement harness), and fallback openpyxl branches remain
in already-migrated modules.

## Migration status (2026-12-25)

Done and default:

- Read paths: all AuditAuto production readers that openpyxl was used for are
  backed by `easyexcel-cli xlsx-dump` / `wf/xlsx_rs.py` (default engine `rust`).
  `AUDIT_XLSX_ENGINE=openpyxl` remains an explicit fallback only.
- Style/formula metadata: `xlsx_cache.scan_structure` and the other gate
  readers match their openpyxl results on the 16 ledger .xlsx files.
- New-workbook writing: `build_report.py`, `build_workpaper.py`, `fill_qd.py`,
  `to_xlsx.py` use `wf/xlsx_build.py` + `xlsx-build` (no openpyxl imports).
  Their generated workbooks match the old openpyxl output in differential runs.
- Existing xlsx editing: `wf/settings._apply_xlsx_direct` uses
  `xlsx-patch` (OoxmlTemplatePackage) and is lossless; number_format=General
  parity included.
- Diagnostics: `verify.py` read path and `healthcheck.py` are on xlsx_rs.
- Rust tests: easyexcel-model 285 passed; easyexcel-xlsx 532 passed.
- AuditAuto pytest under default rust: 700 passed / 6 skipped / 5 failed;
  all five failures are ledger/data drift (new workpapers, moved file status),
  not migration regressions.

Known remaining (explicit, not silent):

- `wf/wpdiff.py` (the A-stage openpyxl capability/diff reference harness) still
  imports openpyxl in its `inventory`/`diff`/`noise` code paths. It is kept as
  the old-engine comparison baseline, not on any production read/write path.
- Fallback branches in migrated modules still reference openpyxl lazily
  (`AUDIT_XLSX_ENGINE=openpyxl`); the default path does not import or execute them.
- `xlsx-rewrite` remains a diagnostic (whole-model read→write) and is not used
  for existing xlsx edits.

## Phase 7 — rust-anything verification (2026-12-28)

`rust-anything` v6.4.1 (built from `~/dev/rust-anything`, commit `65e1d1d4`)
was used as an independent record/replay check of the migration.

- `rust-anything analyze ~/AuditAuto`: 113 source files, 21 units; the top
  priority units it proposes are the remaining AppleScript fill scripts
  (`fill_sc.py`, `fill_sf.py`, `fill_fj1.py`, ...) — the `.xls` path that has
  not been migrated to Rust yet. `analyze --include wf/wpdiff.py` marks that
  unit blocked (dynamic code), so wpdiff stays the openpyxl comparison baseline.
- Harness: `parity_app/` (see its README). `cli.py old` runs the pre-migration
  openpyxl writers / openpyxl read engine; `cli.py new` runs the current
  xlsx_build + easyexcel-cli writers / xlsx_rs read engine. Both print the
  same canonical workbook dump (`canon.py`).
- Recording (`rust/app-cases/`):
  `rust-anything app record . --inputs parity_app/inputs.jsonl --no-traps --timeout 300 -- python3 parity_app/cli.py old`
  → **42 cases**:
  - 3 writers: `build_report`, `build_workpaper`, `fill_qd`;
  - `to_xlsx` ×5 inputs;
  - `xlsx_cache.scan_structure` ×16 ledger `.xlsx`;
  - 15 read-API cases over all 16 ledger `.xlsx`: `wpd._parse`,
    `verify._parse_workbook_values`, `settings._sheet_cells` /
    `_sheet_cached` / `detect_sheets`, `probe.load`,
    `detail_data._parse_statement_file`, `fj_helper._load_grid`,
    `copy_static.read_balance_sheet` / `read_income_statement`,
    `dossier._sheet_cells`, `healthcheck.load_book`,
    `scan.parse_assign_file` / `load_cover`, `tb_import._load_rows`;
  - 3 `xlsx-patch` oracle cases for `settings._apply_xlsx_direct`: a text
    change, a 4-cell number-format-to-General mix, and an empty-value change.
    The oracle is the original canonical dump with exactly the requested cells
    changed (value + number_format General); `new` runs the real patch path.
- `rust-anything app replay .` → **42/42 cases passed** (old against recording).
- `rust-anything app replay . --build 'python3 parity_app/cli.py new'` →
  **42/42 cases passed**.

Harness adjustments, same on both sides: the moved `PROJ` path is patched;
`build_workpaper.py`'s minute-resolution `NOW` is frozen; outputs go to a temp
dir. `canon.py` folds only the known equivalent representations (default font
colour theme=1 vs none, default font name/size None vs Calibri/11, diagonal
border None vs [None, None]); values, number formats, fonts, fills, alignment,
merges, widths, heights, freeze, gridlines and sheet state are compared exactly.
Read-API results additionally fold int vs integral float, openpyxl's
`ArrayFormula` object vs its `.text`, and unordered merge lists (sorted); sets
are sorted; the `detect_sheets` cache is isolated per engine. The check is
semantic, not byte-identical xlsx.

Not covered by the recording: `wpdiff` (the openpyxl comparison baseline) and
the `.xls` AppScript path (`wf/fill_cells.py` etc.).
