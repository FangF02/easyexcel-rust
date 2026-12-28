"""Canonical, JSON-serialisable dump of an xlsx workbook via openpyxl.

Used as the shared yardstick for the old (openpyxl) and new (xlsx_build)
writer outputs.  openpyxl normalises the default font colour differently
(theme=1 vs no colour), so that single representation difference is folded
to None; every other attribute is compared exactly.
"""
from __future__ import annotations

import datetime as _dt


def _color(c):
    if c is None:
        return None
    typ = getattr(c, "type", None)
    if typ in (None, ""):
        return None
    if typ == "theme":
        theme = getattr(c, "theme", None)
        tint = round(float(getattr(c, "tint", 0) or 0), 4)
        if theme in (1, None) and tint == 0:
            return None
        return ["theme", theme, tint]
    if typ == "rgb":
        rgb = getattr(c, "rgb", None)
        if rgb in (None, "00000000"):
            return None
        return ["rgb", rgb]
    if typ == "indexed":
        return ["indexed", getattr(c, "indexed", None)]
    return [typ]


def _val(v):
    if v is None or isinstance(v, (str, int, bool)):
        return v
    if isinstance(v, float):
        return v if v == v and v not in (float("inf"), float("-inf")) else str(v)
    if isinstance(v, (_dt.datetime, _dt.date, _dt.time)):
        return ["datetime", v.isoformat()]
    if isinstance(v, (_dt.timedelta,)):
        return ["timedelta", v.total_seconds()]
    return [type(v).__name__, str(v)]


def _cell(c):
    f, fl, a, b = c.font, c.fill, c.alignment, c.border
    sides = {}
    for name in ("left", "right", "top", "bottom", "diagonal"):
        s = getattr(b, name)
        sides[name] = [s.style, _color(s.color)] if s is not None else None
        if sides[name] == [None, None]:
            sides[name] = None
    # openpyxl omits the default font's name/size; the Rust writer spells them
    # out (Calibri 11).  Treat both as the default.
    return {
        "v": _val(c.value),
        "nf": c.number_format,
        "font": [f.name or "Calibri", f.sz if f.sz is not None else 11.0,
                 bool(f.bold), bool(f.italic), bool(f.underline), bool(f.strike), _color(f.color)],
        "fill": [fl.fill_type, _color(fl.fgColor), _color(fl.bgColor)],
        "align": [a.horizontal, a.vertical, bool(a.wrap_text)],
        "border": sides,
    }


def dump(path):
    import openpyxl

    wb = openpyxl.load_workbook(path, data_only=False)
    out = {
        "calc": bool(wb.calculation.fullCalcOnLoad) if wb.calculation else None,
        "active": wb.active.title if wb.active else None,
        "sheets": [],
    }
    for ws in wb.worksheets:
        cells = {}
        for row in ws.iter_rows():
            for c in row:
                if c.value is not None or c.has_style:
                    cells[c.coordinate] = _cell(c)
        cols = {}
        for k, d in ws.column_dimensions.items():
            if d.width is not None or d.hidden:
                cols[k] = [d.width, bool(d.hidden)]
        rows = {}
        for k, d in ws.row_dimensions.items():
            if d.height is not None or d.hidden:
                rows[str(k)] = [d.height, bool(d.hidden)]
        out["sheets"].append({
            "name": ws.title,
            "state": ws.sheet_state,
            "max": [ws.max_row, ws.max_column],
            "freeze": ws.freeze_panes,
            "grid": ws.sheet_view.showGridLines,
            "merges": sorted(str(x) for x in ws.merged_cells.ranges),
            "cols": cols,
            "rows": rows,
            "cells": cells,
        })
    return out
