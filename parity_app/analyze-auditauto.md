# Rust migration plan: AuditAuto (Python)

1 package, 113 source files (32245 lines), 36 test files, 0 UI files, grouped into 21 units.

| Ready | Caution | Blocked | Keep in source language |
| ---: | ---: | ---: | ---: |
| 17 | 2 | 2 | 0 |

## Start here

Check runtime dependencies and side effects before porting. Priority combines readiness, loops, tests and size. Test counts show direct runtime imports.

| # | Unit | Status | Next step | Lines | Priority | Readiness | Tests | Bridge | Main risks |
| ---: | --- | --- | --- | ---: | ---: | ---: | ---: | --- | --- |
| 1 | `fill_sc.py` | ready | review | 63 | 81 | 82 | 0 | PyO3 | String offsets and slicing (2); State outside the arguments (globals, environment) (17); Dynamic typing (5) |
| 2 | `fill_sf.py` | ready | review | 80 | 81 | 77 | 0 | PyO3 | String offsets and slicing (4); State outside the arguments (globals, environment) (17); Dynamic typing (7) |
| 3 | `fill_fj1.py` | ready | review | 59 | 78 | 85 | 0 | PyO3 | String offsets and slicing (2); State outside the arguments (globals, environment) (20); Dynamic typing (1) |
| 4 | `fill_sf2.py` | ready | review | 41 | 74 | 83 | 0 | PyO3 | String offsets and slicing (2); State outside the arguments (globals, environment) (16); Dynamic typing (4) |
| 5 | `fill_excel_qd.py` | ready | review | 76 | 70 | 90 | 0 | PyO3 | String offsets and slicing (1); State outside the arguments (globals, environment) (7); Dynamic typing (1) |
| 6 | `xlsrd.py` | caution | review | 298 | 69 | 48 | 2 | PyO3 | String offsets and slicing (19); Dynamic typing (13); Division and modulo (4) |
| 7 | `fill_sj.py` | ready | review | 41 | 66 | 88 | 0 | PyO3 | String offsets and slicing (2); State outside the arguments (globals, environment) (7); Dynamic typing (1) |
| 8 | `fill_fj.py` | ready | review | 102 | 66 | 77 | 0 | PyO3 | String offsets and slicing (4); State outside the arguments (globals, environment) (29); Dynamic typing (3) |
| 9 | `fill_values_only.py` | ready | review | 49 | 61 | 94 | 0 | PyO3 | String offsets and slicing (1); Dynamic typing (1); State outside the arguments (globals, environment) (1) |
| 10 | `vba_dump.py` | ready | review | 73 | 84 | 85 | 0 | PyO3 | String offsets and slicing (3); Dynamic typing (3); State outside the arguments (globals, environment) (1) |

### `fill_sc.py`

63 lines in 1 file, full import wave 0, priority 81, readiness 82, bridge **PyO3**.

- Leaf: imports no other unit.
- String offsets and slicing x2: `fill_sc.py:28`, `fill_sc.py:71`
- State outside the arguments (globals, environment) x17: `fill_sc.py:31`, `fill_sc.py:32`, `fill_sc.py:52`
- Dynamic typing x5: `fill_sc.py:23`, `fill_sc.py:34`, `fill_sc.py:35`

### `fill_sf.py`

80 lines in 1 file, full import wave 0, priority 81, readiness 77, bridge **PyO3**.

- Leaf: imports no other unit.
- String offsets and slicing x4: `fill_sf.py:11`, `fill_sf.py:16`, `fill_sf.py:99`
- State outside the arguments (globals, environment) x17: `fill_sf.py:66`, `fill_sf.py:67`, `fill_sf.py:68`
- Dynamic typing x7: `fill_sf.py:10`, `fill_sf.py:31`, `fill_sf.py:45`
- Exceptions x1: `fill_sf.py:23`

### `fill_fj1.py`

59 lines in 1 file, full import wave 0, priority 78, readiness 85, bridge **PyO3**.

- Leaf: imports no other unit.
- String offsets and slicing x2: `fill_fj1.py:73`
- State outside the arguments (globals, environment) x20: `fill_fj1.py:25`, `fill_fj1.py:26`, `fill_fj1.py:27`
- Dynamic typing x1: `fill_fj1.py:19`

### `fill_sf2.py`

41 lines in 1 file, full import wave 0, priority 74, readiness 83, bridge **PyO3**.

- Leaf: imports no other unit.
- String offsets and slicing x2: `fill_sf2.py:49`
- State outside the arguments (globals, environment) x16: `fill_sf2.py:22`, `fill_sf2.py:24`, `fill_sf2.py:27`
- Dynamic typing x4: `fill_sf2.py:11`, `fill_sf2.py:12`, `fill_sf2.py:13`

### `fill_excel_qd.py`

76 lines in 1 file, full import wave 0, priority 70, readiness 90, bridge **PyO3**.

- Leaf: imports no other unit.
- String offsets and slicing x1: `fill_excel_qd.py:85`
- State outside the arguments (globals, environment) x7: `fill_excel_qd.py:25`, `fill_excel_qd.py:38`, `fill_excel_qd.py:53`
- Dynamic typing x1: `fill_excel_qd.py:15`

## Why these picks, and what is left to decide

- `fill_sc.py`: Pick 1 of 10: priority 81, readiness 82, 63 lines, status ready. Runtime wave 0. Review the flagged boundaries before recording.
  - Ties with `fill_sf.py` on priority; it comes first by its higher readiness. If the user needs `fill_sf.py` sooner, take that one first.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Look at `fill_sc.py:31`, `fill_sc.py:28`, `fill_sc.py:71`.
- `fill_sf.py`: Pick 2 of 10: priority 81, readiness 77, 80 lines, status ready. Runtime wave 0. Review the flagged boundaries before recording.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Look at `fill_sf.py:66`, `fill_sf.py:11`, `fill_sf.py:16`, `fill_sf.py:99`.
- `fill_fj1.py`: Pick 3 of 10: priority 78, readiness 85, 59 lines, status ready. Runtime wave 0. Review the flagged boundaries before recording.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Look at `fill_fj1.py:25`, `fill_fj1.py:73`.
- `fill_sf2.py`: Pick 4 of 10: priority 74, readiness 83, 41 lines, status ready. Runtime wave 0. Review the flagged boundaries before recording.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Look at `fill_sf2.py:22`, `fill_sf2.py:49`.
- `fill_excel_qd.py`: Pick 5 of 10: priority 70, readiness 90, 76 lines, status ready. Runtime wave 0. Review the flagged boundaries before recording.
  - Within 1 priority points of `xlsrd.py`: the scores do not tell them apart. Ask which the user needs first.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Look at `fill_excel_qd.py:25`, `fill_excel_qd.py:85`.
- `xlsrd.py`: Pick 6 of 10: priority 69, readiness 48, 298 lines, status caution. Runtime wave 0. Review the flagged boundaries before recording.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - 3 of 8 exports cannot cross the bridge as declared: `bridge` keeps them in the original and says why.
  - Look at `xlsrd.py:308`, `xlsrd.py:17`, `xlsrd.py:34`, `xlsrd.py:69`.
- `fill_sj.py`: Pick 7 of 10: priority 66, readiness 88, 41 lines, status ready. Runtime wave 0. Review the flagged boundaries before recording.
  - Ties with `fill_fj.py` on priority; it comes first by its higher readiness. If the user needs `fill_fj.py` sooner, take that one first.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Look at `fill_sj.py:14`, `fill_sj.py:50`.
- `fill_fj.py`: Pick 8 of 10: priority 66, readiness 77, 102 lines, status ready. Runtime wave 0. Review the flagged boundaries before recording.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Look at `fill_fj.py:44`, `fill_fj.py:30`, `fill_fj.py:31`, `fill_fj.py:119`.
- `fill_values_only.py`: Pick 9 of 10: priority 61, readiness 94, 49 lines, status ready. Runtime wave 0. Review the flagged boundaries before recording.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Look at `fill_values_only.py:22`, `fill_values_only.py:53`.
- `vba_dump.py`: Pick 10 of 10: priority 84, readiness 85, 73 lines, status ready. Runtime wave 1. Check `xlsrd.py` first. Review the flagged boundaries before recording.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - 1 of 3 exports cannot cross the bridge as declared: `bridge` keeps it in the original and says why.
  - Look at `vba_dump.py:72`, `vba_dump.py:18`, `vba_dump.py:81`.
- `build_report.py`: Defer this unit until the checks below are resolved. Runtime wave 2. Check `wf/` first.
  - Runtime dependency `wf/`. `a1` is defined twice. Rename one export. If they are in separate files, you can bridge a file alone.
  - Runtime dependency `wf/`. Resolve the blocker or isolate this dependency behind a data-only interface.
  - Runtime dependency `wf/`. Resolve the missing imports and check the dependency order again.
  - Runtime dependency `wf/`. Verify the external package boundary before choosing a Rust replacement.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Runtime dependency `wf/`. Check for time or randomness on this path. Pin those inputs before recording.
  - Runtime dependency `wf/`. Compare arguments after each call as well as the return value.
  - Runtime dependency `wf/`. Capture and compare stdout. Check constructor output separately from class replay.
  - Look at `wf/header.py:117`, `wf/probe.py:30`, `wf/copy_static.py`, `build_report.py:22`, `wf/backup.py:41`.
- `build_workpaper.py`: Defer this unit until the checks below are resolved. Runtime wave 2. Check `wf/` first.
  - Runtime dependency `wf/`. `a1` is defined twice. Rename one export. If they are in separate files, you can bridge a file alone.
  - Runtime dependency `wf/`. Resolve the blocker or isolate this dependency behind a data-only interface.
  - Runtime dependency `wf/`. Resolve the missing imports and check the dependency order again.
  - Runtime dependency `wf/`. Verify the external package boundary before choosing a Rust replacement.
  - Runtime dependency `wf/`. Check for shared state on this path. Compare repeated calls and a fresh run.
  - Check for time or randomness on this path. Pin those inputs before recording.
  - Runtime dependency `wf/`. Compare arguments after each call as well as the return value.
  - Runtime dependency `wf/`. Capture and compare stdout. Check constructor output separately from class replay.
  - Look at `wf/header.py:117`, `wf/probe.py:30`, `wf/copy_static.py`, `wf/attach.py:14`, `build_workpaper.py:18`.
- `fill_qd.py`: Defer this unit until the checks below are resolved. Runtime wave 3. Check `to_xlsx.py`, `wf/` first.
  - Runtime dependency `wf/`. `a1` is defined twice. Rename one export. If they are in separate files, you can bridge a file alone.
  - Runtime dependency `wf/`. Resolve the blocker or isolate this dependency behind a data-only interface.
  - Runtime dependency `wf/`. Resolve the missing imports and check the dependency order again.
  - Runtime dependency `wf/`. Verify the external package boundary before choosing a Rust replacement.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Runtime dependency `wf/`. Check for time or randomness on this path. Pin those inputs before recording.
  - Compare arguments after each call as well as the return value.
  - Runtime dependency `wf/`. Capture and compare stdout. Check constructor output separately from class replay.
  - Look at `wf/header.py:117`, `wf/probe.py:30`, `wf/copy_static.py`, `fill_qd.py:21`, `wf/backup.py:41`.
- `scripts/`: Defer this unit until the checks below are resolved. Runtime wave 4. Check `fill_qd.py`, `wf/` first.
  - `main` is defined twice. Rename one export. If they are in separate files, you can bridge a file alone.
  - Runtime dependency `wf/`. Resolve the blocker or isolate this dependency behind a data-only interface.
  - Runtime dependency `wf/`. Resolve the missing imports and check the dependency order again.
  - Check for shared state on this path. Compare repeated calls and a fresh run.
  - Check for time or randomness on this path. Pin those inputs before recording.
  - Runtime dependency `fill_qd.py`. Compare arguments after each call as well as the return value.
  - Runtime dependency `wf/`. Capture and compare stdout. Check constructor output separately from class replay.
  - No Rust crate is known for `openpyxl`: find one, or port it first.
  - 6 of 7 exports cannot cross the bridge as declared: `bridge` keeps them in the original and says why.
  - Look at `scripts/v125_b501_n15c.py:26`, `scripts/v125_b502_n11b.py:83`, `wf/copy_static.py`, `scripts/v125_b501_n15c.py:27`, `scripts/v125_b503_n1b.py:47`.
- `to_xlsx.py`: Defer this unit until the checks below are resolved. Runtime wave 2. Check `wf/`, `xlsrd.py` first.
  - Runtime dependency `wf/`. `a1` is defined twice. Rename one export. If they are in separate files, you can bridge a file alone.
  - Runtime dependency `wf/`. Resolve the blocker or isolate this dependency behind a data-only interface.
  - Runtime dependency `wf/`. Resolve the missing imports and check the dependency order again.
  - Runtime dependency `wf/`. Verify the external package boundary before choosing a Rust replacement.
  - Runtime dependency `wf/`. Check for shared state on this path. Compare repeated calls and a fresh run.
  - Runtime dependency `wf/`. Check for time or randomness on this path. Pin those inputs before recording.
  - Runtime dependency `wf/`. Compare arguments after each call as well as the return value.
  - Runtime dependency `wf/`. Capture and compare stdout. Check constructor output separately from class replay.
  - Look at `wf/header.py:117`, `wf/probe.py:30`, `wf/copy_static.py`, `wf/attach.py:14`, `wf/backup.py:41`.
- `deferred`: 1 more unit deferred due to parse errors, export name collisions or dependencies marked keep or blocked.

## Order by package

The full import wave includes type-only dependencies. Use the runtime plan under Start here for port order.

### 1. AuditAuto (`.`, portable, 36 test files)

| Full import wave | Unit | Status | Lines | Readiness | Bridge | Main risks |
| ---: | --- | --- | ---: | ---: | --- | --- |
| 0 | `fill_values_only.py` | ready | 49 | 94 | PyO3 | String offsets and slicing (1); Dynamic typing (1) |
| 0 | `fill_excel_qd.py` | ready | 76 | 90 | PyO3 | String offsets and slicing (1); State outside the arguments (globals, environment) (7) |
| 0 | `fill_sj.py` | ready | 41 | 88 | PyO3 | String offsets and slicing (2); State outside the arguments (globals, environment) (7) |
| 0 | `fill_fj1.py` | ready | 59 | 85 | PyO3 | String offsets and slicing (2); State outside the arguments (globals, environment) (20) |
| 0 | `fill_sf2.py` | ready | 41 | 83 | PyO3 | String offsets and slicing (2); State outside the arguments (globals, environment) (16) |
| 0 | `fill_sc.py` | ready | 63 | 82 | PyO3 | String offsets and slicing (2); State outside the arguments (globals, environment) (17) |
| 0 | `fill_fj.py` | ready | 102 | 77 | PyO3 | String offsets and slicing (4); State outside the arguments (globals, environment) (29) |
| 0 | `fill_sf.py` | ready | 80 | 77 | PyO3 | String offsets and slicing (4); State outside the arguments (globals, environment) (17) |
| 0 | `xlsrd.py` | caution | 298 | 48 | PyO3 | String offsets and slicing (19); Dynamic typing (13) |
| 1 | `fill_fj_age.py` | ready | 51 | 88 | PyO3 | String offsets and slicing (2); State outside the arguments (globals, environment) (7) |
| 1 | `fill_fj_age2.py` | ready | 46 | 88 | PyO3 | String offsets and slicing (2); State outside the arguments (globals, environment) (6) |
| 1 | `vba_dump.py` | ready | 73 | 85 | PyO3 | String offsets and slicing (3); Dynamic typing (3) |
| 1 | `workbench/_rv/` | caution | 387 | 29 | PyO3 | String offsets and slicing (19); Hash iteration order (4) |
| 1 | `wf/` | blocked | 28533 | 0 | PyO3 | String offsets and slicing (455); Hash iteration order (252) |
| 2 | `to_xlsx.py` | ready | 41 | 93 | PyO3 | String offsets and slicing (1); Dynamic typing (2) |
| 2 | `build_report.py` | ready | 221 | 86 | PyO3 | State outside the arguments (globals, environment) (9); Dynamic typing (5) |
| 2 | `build_workpaper.py` | ready | 305 | 86 | PyO3 | String offsets and slicing (1); Dynamic typing (2) |
| 2 | `healthcheck.py` | ready | 63 | 79 | PyO3 | String offsets and slicing (4); Dynamic typing (8) |
| 2 | `workbench/` | blocked | 1364 | 0 | PyO3 | String offsets and slicing (15); Regex features the `regex` crate lacks (7) |
| 3 | `fill_qd.py` | ready | 102 | 100 | PyO3 | Dynamic typing (1); State outside the arguments (globals, environment) (1) |
| 4 | `scripts/` | ready | 250 | 66 | PyO3 | String offsets and slicing (2); Hash iteration order (1) |

## PyPI dependencies

| Package | Units | Rust | Fit | Note |
| --- | ---: | --- | --- | --- |
| `openpyxl` | 4 | ? | unknown |  |
| `quartz` | 2 | ? | unknown |  |
| `corefoundation` | 1 | ? | unknown |  |
| `foundation` | 1 | ? | unknown |  |
| `olefile` | 1 | ? | unknown |  |
| `vision` | 1 | ? | unknown |  |
| `xlrd` | 1 | ? | unknown |  |
| `pil` | 3 | image | partial |  |
| `yaml` | 1 | serde_yaml_ng, saphyr | partial | Round-tripping comments is not covered. |

Fit is a judgement; no row here was tested. An input in a note shows one known difference, not every one.

## Blocked

- `wf/`: Uses dynamic code (eval, code built at runtime or computed imports).
- `workbench/`: Uses dynamic code (eval, code built at runtime or computed imports).

## Risk guide

- **String offsets and slicing** (High): Rust slices strings at UTF-8 byte offsets that fall on character boundaries. Convert offsets from the source's indexing units as needed and test with non-ASCII text.
- **Regex features the `regex` crate lacks** (High): Lookaround, backreferences and the `y` flag are not in the `regex` crate. Use `fancy-regex` for those patterns, or rewrite them, and test them on non-ASCII text: `\w`, `\b` and case-insensitive matching differ between engines even where a pattern compiles. JS `/i` without `u` never matches a non-ASCII letter to an ASCII one, Rust `(?i)` does (`ſ` matches `s`, the Kelvin sign `K` matches `k`): write `(?i-u)` or compare with `eq_ignore_ascii_case`.
- **Regexes built at runtime** (High): Patterns come from data or config, in the original language's regex syntax. Rust regex syntax differs, so user-visible behavior can change. Pin it with tests on real patterns.
- **Dynamic code (eval, code built at runtime, computed import)** (High): eval, code built and run at runtime, and computed imports have no Rust equivalent. Keep this part in the original language or replace it with an explicit registry.
- **Dynamic typing** (Medium): Values whose shape is checked at runtime need an explicit Rust enum or `serde_json::Value`.
- **Exceptions** (Low): Represent source exceptions with `Result`. Preserve the original exception type and message when errors cross the bridge.
- **Generators** (Medium): Lazy generators become iterators, or return a collected Vec across the bridge.
- **Class inheritance** (Medium): Class hierarchies become traits plus composition; `instanceof` checks become enums.
- **Number semantics** (Low): Python ints have no width: `&`, `|`, `^` and `>>` work on any size and read a negative number as two's complement with endless sign bits (`(1 << 70) | 1` is exact). A Rust integer has a fixed width: pick `i64`, `i128` or a bignum crate deliberately, and test negative values and values past 64 bits.
- **Integer width and overflow** (Medium): Python ints never overflow; C, Go and Java ints wrap or are undefined on overflow. Pick i64, i128 or a bignum crate deliberately, and use wrapping_* where the source wraps.
- **Division and modulo** (Medium): Python integer `//` and `%` floor toward negative infinity and the remainder takes the sign of the divisor. Rust `/` and `%` truncate. `div_euclid` and `rem_euclid` equal the floor forms only for a positive divisor (`7.div_euclid(-2)` is -3, Python's `7 // -2` is -4): write `q = a / b; if a % b != 0 && (a < 0) != (b < 0) { q - 1 }` and `r = a % b; if r != 0 && (r < 0) != (b < 0) { r + b }`, and record negative divisors. Floats floor too, but the formulas are for ints: `1.0 // 0.1` is 9.0 where `(1.0 / 0.1).floor()` is 10. A zero divisor raises ZeroDivisionError for ints and floats, where Rust panics for ints and gives an infinity or NaN for floats. Ints never overflow in Python, but `i64::MIN / -1` and `i64::MIN % -1` panic in Rust: use `checked_div` for the first and `wrapping_rem` for the second, whose answer is 0.
- **Hash iteration order** (High): Set and map iteration order comes from the source language's hash function. A port cannot reproduce it: sort before output, or make the order part of the contract.
- **Runtime changes to code** (High): Code that rewrites classes or modules at runtime has no Rust equivalent: keep it in the source language and port the stable parts.
- **Clock and random numbers** (Low): Results that depend on the time or on random numbers differ on every run, so a plain recording cannot pin them down. Record with `record --pin-clock` (TS/JS with the napi bridge, Python): `Date.now()`, `new Date()` and `Math.random` (`time.time`, `datetime.now`, `random` and `uuid.uuid4`) then return fixed values during record, diff and gate, and the port reads the same ones from `src/port/pinned.rs` (`now_ms()`, `random()`, `uuid4(real)`, a documented mulberry32). Or pass the time and the seed in as parameters.
- **State outside the arguments (globals, environment)** (Medium): A function that reads or changes a module, package or global variable, or reads the environment, does not depend on its arguments alone: a port owns a second copy of the variable (other code of the source module no longer sees its changes) and a recording holds this machine's value. `bridge` keeps such an export in the source language; port it together with the state, or pass the state in as a parameter.
