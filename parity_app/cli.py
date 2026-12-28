#!/usr/bin/env python3
"""rust-anything parity CLI for the AuditAuto Excel-writer migration.

Usage:
  python3 parity_app/cli.py old build_report
  python3 parity_app/cli.py new build_report
  ... build_workpaper | fill_qd | to_xlsx <0..4>

`old` runs the pre-migration openpyxl writer (snapshot in parity_app/old, taken
from AuditAuto git HEAD); `new` runs the current writer backed by xlsx_build /
easyexcel-cli.  Both are pointed at the same real inputs and redirected to a
temporary output file, then a canonical JSON dump of the produced workbook is
printed to stdout.  rust-anything records the `old` output and replays `new`
against it.
"""
from __future__ import annotations

import contextlib
import datetime
import io
import json
import os
import re
import sys
import tempfile
import types
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import canon  # noqa: E402

AUD = Path("/Users/yiheng/AuditAuto")
OLD = HERE / "old"
# The 中石化 project folder was moved after the writers were written; both the
# old and the new run get the same (current) path.
PROJ_OLD = '"/Users/yiheng/BDO/2026:11:9 中石化"'
PROJ_NEW = '"/Users/yiheng/BDO/2026中石化预审/2026:11:9 中石化"'
FROZEN_NOW = "2026-12-28 12:00"

# The same five .xls ledger workpapers the original parity run picked
# (smallest x3, median, largest of the 140 ledger .xls files).
TO_XLSX = [
    "/Users/yiheng/BDO/2026中石化预审/2026:11:23中石化/雄安国联/（完成）QC-盈余公积-雄安国联-20261031.xls",
    "/Users/yiheng/BDO/2026中石化预审/2026:11:16中石化/青岛新能源/（完成）SK-营业外支出-青岛新能源-20261031.xls",
    "/Users/yiheng/BDO/2026中石化预审/2026:11:30中石化/天津智能热力/（完成）QC-盈余公积-天津智能热力-20261031.xls",
    "/Users/yiheng/BDO/2026中石化预审/2026:11:23中石化/北京绿源/（完成）SF-财务费用-北京绿源-20261031.xls",
    "/Users/yiheng/BDO/2026中石化预审/2026:11:16中石化/聊城财金/（未完成）ZA-货币资金--聊城财金-20261031.xls",
]


def _source(impl: str, name: str) -> tuple[str, Path]:
    p = (OLD if impl == "old" else AUD) / (name + ".py")
    src = p.read_text(encoding="utf-8")
    src = src.replace(PROJ_OLD, PROJ_NEW)
    return src, p


def _exec_module(name: str, src: str, filename: str):
    mod = types.ModuleType(name)
    mod.__file__ = filename
    sys.modules[name] = mod
    exec(compile(src, filename, "exec"), mod.__dict__)
    return mod


def _load_to_xlsx(impl: str):
    if impl == "old":
        src, p = _source("old", "to_xlsx")
        return _exec_module("to_xlsx", src, str(p))
    sys.path.insert(0, str(AUD))
    import importlib

    return importlib.import_module("to_xlsx")


def _run_writer(impl: str, name: str, out: Path):
    if impl == "new":
        sys.path.insert(0, str(AUD))
    src, path = _source(impl, name)
    if name == "build_report":
        src = re.sub(r"^out = .*$", f"out = {str(out)!r}", src, count=1, flags=re.M)
    elif name == "build_workpaper":
        src = re.sub(r"^out = .*$", f"out = {str(out)!r}", src, count=1, flags=re.M)
        src = re.sub(
            r"^NOW = datetime\.datetime\.now\(\).*$",
            f"NOW = {FROZEN_NOW!r}",
            src,
            count=1,
            flags=re.M,
        )
    elif name == "fill_qd":
        src = re.sub(r"^OUT = .*$", f"OUT = {str(out)!r}", src, count=1, flags=re.M)
        tmp = out.with_name(out.name + ".tmp.xlsx")
        src = re.sub(r"^OUT_TMP = .*$", f"OUT_TMP = {str(tmp)!r}", src, count=1, flags=re.M)
        # make `import to_xlsx` pick the matching generation
        _load_to_xlsx(impl)
    else:
        raise SystemExit(f"unknown writer {name}")

    g = {"__name__": "__main__", "__file__": str(path)}
    buf = io.StringIO()
    with contextlib.redirect_stdout(buf):
        exec(compile(src, str(path), "exec"), g)


def _run_to_xlsx(impl: str, idx: int, out: Path):
    mod = _load_to_xlsx(impl)
    with contextlib.redirect_stdout(io.StringIO()):
        mod.convert(TO_XLSX[idx], str(out))


READ_APIS = {
    "wpd._parse": ("wf.wpd", "_parse", "path"),
    "verify._parse_workbook_values": ("wf.verify", "_parse_workbook_values", "path"),
    "settings._sheet_cells": ("wf.settings", "_sheet_cells", "path"),
    "settings._sheet_cached": ("wf.settings", "_sheet_cached", "path"),
    "settings.detect_sheets": ("wf.settings", "detect_sheets", "path"),
    "probe.load": ("wf.probe", "load", "path"),
    "detail_data._parse_statement_file": ("wf.detail_data", "_parse_statement_file", "path"),
    "fj_helper._load_grid": ("wf.fj_helper", "_load_grid", "path"),
    "copy_static.read_balance_sheet": ("wf.copy_static", "read_balance_sheet", "path"),
    "copy_static.read_income_statement": ("wf.copy_static", "read_income_statement", "path"),
    "dossier._sheet_cells": ("wf.dossier", "_sheet_cells", "path"),
    "healthcheck.load_book": ("healthcheck", "load_book", "path"),
    "scan.parse_assign_file": ("wf.scan", "parse_assign_file", "path"),
    "scan.load_cover": ("wf.scan", "load_cover", "path"),
    "tb_import._load_rows": ("wf.tb_import", "_load_rows", "path"),
}


def _jsonable(o):
    """Canonical JSON-able form for read-API results.

    Folds the two known representation differences vs openpyxl: numeric cells
    may be int (openpyxl) or float (xlsx_rs) - both become int when integral;
    openpyxl's ArrayFormula object is replaced by its text.  Sets become
    sorted lists; `merges` lists are sorted by the callers below.
    """
    if isinstance(o, dict):
        return {str(k): _jsonable(v) for k, v in o.items()}
    if isinstance(o, (list, tuple)):
        return [_jsonable(v) for v in o]
    if isinstance(o, (set, frozenset)):
        return sorted(_jsonable(v) for v in o)
    if isinstance(o, (datetime.datetime, datetime.date)):
        return o.isoformat()
    if isinstance(o, float):
        if o != o or o in (float("inf"), float("-inf")):
            return str(o)
        return int(o) if o.is_integer() else o
    if isinstance(o, (str, int, bool)) or o is None:
        return o
    if type(o).__name__ == "ArrayFormula":
        return o.text
    return str(o)


def _normalise_read(api, value):
    """Sort the unordered merge lists (openpyxl returns them unordered)."""
    if api == "probe.load":
        for sh in value.values():
            if isinstance(sh, dict) and "merges" in sh:
                sh["merges"] = sorted(sh["merges"])
    elif api == "tb_import._load_rows":
        value = list(value)
        if len(value) > 4:
            value[4] = sorted(value[4])
    return value


def _run_api(impl: str, api: str):
    import importlib

    modname, fn, _ = READ_APIS[api]
    os.environ["AUDIT_XLSX_ENGINE"] = "openpyxl" if impl == "old" else "rust"
    sys.path.insert(0, str(AUD))
    ledger = json.load(open(os.path.join(str(AUD), "workbench", "ledger.json"), encoding="utf-8"))
    xs = [w["path"] for s in ledger["subjects"] for w in s.get("workpapers", [])
          if w["name"].lower().endswith(".xlsx") and os.path.exists(w["path"])]
    m = importlib.import_module(modname)
    f = getattr(m, fn)
    if api == "settings.detect_sheets":
        # the detect cache is not keyed by engine: isolate it per implementation
        m.CACHE_FILE = os.path.join(tempfile.gettempdir(), f"ra-api-{impl}-settings-detect.json")
        m._DETECT_CACHE = None
    out = []
    for i, path in enumerate(xs):
        try:
            if api == "scan.load_cover":
                val = f(path, {}, True)
            else:
                val = f(path)
            out.append({"i": i, "value": _normalise_read(api, _jsonable(val))})
        except Exception as e:  # noqa: BLE001
            out.append({"i": i, "error": type(e).__name__, "message": str(e)[:500]})
    print(json.dumps(out, sort_keys=True, ensure_ascii=False, separators=(",", ":")))
    return 0



PATCH_SRC = "/Users/yiheng/BDO/2026中石化预审/2026:11:16中石化/山东绿源/（完成）QC-盈余公积-山东绿源-20261031.xlsx"

# changes: (sheet, cell, new value)
PATCH_CASES = [
    [("QC-1明细表", "A2", "RA-PATCH-1")],
    [("QC-1明细表", "C8", 12345.67), ("QC-10凭证测试", "B9", 777.25),
     ("封面", "A1", "RA-PATCH-TITLE"), ("QC-0调整分录", "C9", 0.0)],
    [("QC-10凭证测试", "B9", None)],
]


def _run_patch(impl: str, idx: int):
    """Existing-xlsx edit (settings._apply_xlsx_direct -> xlsx-patch).

    `old` is the oracle: the original workbook's canonical dump with exactly
    the requested cells changed (value + number_format General).  `new` runs
    the real xlsx-patch path on a temp copy and dumps the result.
    """
    import shutil

    changes = PATCH_CASES[idx]
    if impl == "old":
        d = canon.dump(PATCH_SRC)
        byname = {s["name"]: s for s in d["sheets"]}
        for sheet, cell, val in changes:
            c = byname[sheet]["cells"][cell]
            c["v"] = val
            c["nf"] = "General"
        print(json.dumps(d, sort_keys=True, ensure_ascii=False, separators=(",", ":")))
        return 0

    sys.path.insert(0, str(AUD))
    from wf import settings

    with tempfile.TemporaryDirectory(prefix="ra-patch-") as td:
        out = Path(td) / "out.xlsx"
        shutil.copy2(PATCH_SRC, out)
        grouped = {}
        for sheet, cell, val in changes:
            grouped.setdefault(sheet, []).append({"cell": cell, "new": val})
        entry = {"path": str(out), "sheets": [
            {"sheet": sh, "changes": chs} for sh, chs in grouped.items()]}
        ok, msg = settings._apply_xlsx_direct(entry)
        if not ok:
            raise SystemExit("xlsx patch failed: %s" % msg)
        d = canon.dump(str(out))
    print(json.dumps(d, sort_keys=True, ensure_ascii=False, separators=(",", ":")))
    return 0



def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if len(argv) < 2 or argv[0] not in ("old", "new"):
        raise SystemExit(__doc__)
    impl, case = argv[0], argv[1]
    rest = argv[2:]
    if case == "scan":
        return _run_scan(impl, int(rest[0]))
    if case == "api":
        return _run_api(impl, rest[0])
    if case == "patch":
        return _run_patch(impl, int(rest[0]))
    with tempfile.TemporaryDirectory(prefix="ra-parity-") as td:
        out = Path(td) / "out.xlsx"
        if case == "to_xlsx":
            _run_to_xlsx(impl, int(rest[0]), out)
        else:
            _run_writer(impl, case, out)
        doc = canon.dump(str(out))
    print(json.dumps(doc, sort_keys=True, ensure_ascii=False, separators=(",", ":")))
    return 0


def _run_scan(impl: str, idx: int):
    """Read-path parity: `old` = openpyxl engine, `new` = rust xlsx_rs engine."""
    engine = "openpyxl" if impl == "old" else "rust"
    os.environ["AUDIT_XLSX_ENGINE"] = engine
    sys.path.insert(0, str(AUD))
    from wf import xlsx_cache

    ledger = json.load(open(os.path.join(str(AUD), "workbench", "ledger.json"), encoding="utf-8"))
    xs = [w["path"] for s in ledger["subjects"] for w in s.get("workpapers", [])
          if w["name"].lower().endswith(".xlsx") and os.path.exists(w["path"])]
    out = xlsx_cache.scan_structure(xs[idx])
    print(json.dumps(out, sort_keys=True, ensure_ascii=False, separators=(",", ":")))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
