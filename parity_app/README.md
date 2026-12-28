# rust-anything parity verification

Recorded, replayable evidence that the AuditAuto Excel-writer migration
(openpyxl -> easyexcel-rust / `xlsx_build`) still behaves the same.

The harness is driven by [rust-anything](https://github.com/erkamyaman/rust-anything)
(v6.4.1): `app record` records the **old** Python implementation, and
`app replay --build` checks the **new** Rust-backed implementation against that
recording.

## Layout

- `cli.py` — parity CLI.
  - `cli.py old|new build_report|build_workpaper|fill_qd|to_xlsx <0..4>`
    runs the writer and prints a canonical JSON dump of the workbook it produced.
    `old` = snapshot of the pre-migration openpyxl writer; `new` = the current
    writer backed by `wf.xlsx_build` + `easyexcel-cli xlsx-build`.
  - `cli.py old|new scan <0..15>` runs `xlsx_cache.scan_structure` with
    `AUDIT_XLSX_ENGINE=openpyxl` (old) or `rust` (new) on the 16 ledger `.xlsx`.
- `canon.py` — the shared canonical workbook dump (openpyxl reads both files).
- `old/` — the pre-migration writer sources, from AuditAuto git HEAD
  (`build_report.py`, `build_workpaper.py`, `fill_qd.py`, `to_xlsx.py`, `xlsrd.py`).
- `inputs.jsonl` — the 24 recorded cases: 3 writers (`build_report`, `build_workpaper`, `fill_qd`) + 5 `to_xlsx` inputs + 16 `scan` inputs.
- `../rust/app-cases/` — the recording written by `rust-anything app record`.

## Reproduce

```sh
cd ~/dev/easyexcel-rust
RA=~/dev/rust-anything/target/release/rust-anything

# record the old (openpyxl) behaviour
$RA app record . --inputs parity_app/inputs.jsonl --no-traps --timeout 300 -- \
    python3 parity_app/cli.py old

# replay the old recording against the old command (sanity: 24/24)
$RA app replay .

# replay the same recording against the new Rust-backed command (24/24)
$RA app replay . --build 'python3 parity_app/cli.py new'
```

## Harness adjustments (same on both sides)

- `PROJ` is pointed at the moved 中石化 folder
  (`~/BDO/2026中石化预审/2026:11:9 中石化`) in both old and new sources.
- `build_workpaper.py`'s `NOW` clock is frozen to `2026-12-28 12:00` (otherwise
  the recorded output changes every minute).
- Output files go to a temporary directory; the real AuditAuto deliverables are
  never touched.
- `canon.py` folds two equivalent openpyxl representations: the default font
  colour (`theme=1` vs no colour), default font name/size (None vs `Calibri`/11)
  and the default diagonal border (`None` vs `[None, None]`). Everything else —
  values, number formats, fonts, fills, alignment, borders, merges, column
  widths, row heights, freeze panes, gridlines, sheet state — is compared
  exactly. The comparison is semantic, not byte-identical `.xlsx`.

## Not covered

- `xlsx-patch` / `wf/settings._apply_xlsx_direct` (existing-workbook edit path)
- `wpdiff` (still the openpyxl comparison baseline)
- the `.xls` AppScript path (`wf/fill_cells.py` etc.) — not migrated yet
