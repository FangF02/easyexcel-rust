//! `easyexcel-cli` — a small JSON bridge used while migrating AuditAuto's
//! openpyxl call sites to easyexcel-rust.
//!
//! Subcommands:
//!   xlsx-dump [--pretty] <file.xlsx>
//!       Read an .xlsx through easyexcel-xlsx's full Workbook model and emit
//!       one JSON document: sheets, cells (value + formula + cached value +
//!       style index), merged ranges, frozen panes, row/column metadata,
//!       defined names and workbook metadata.

use std::path::Path;
use std::process::ExitCode;

use easyexcel_model::model::{Cell, CellValue, Visibility, Workbook};
use serde_json::{json, Map, Value};

fn main() -> ExitCode {
    let args: Vec<String> = std::env::args().skip(1).collect();
    if args.is_empty() {
        eprintln!("usage: easyexcel-cli xlsx-dump [--pretty] <file.xlsx>");
        return ExitCode::from(2);
    }
    match args[0].as_str() {
        "xlsx-dump" => {
            let pretty = args.iter().any(|a| a == "--pretty");
            let Some(path) = args.iter().skip(1).find(|a| !a.starts_with("--")) else {
                eprintln!("usage: easyexcel-cli xlsx-dump [--pretty] <file.xlsx>");
                return ExitCode::from(2);
            };
            match dump_xlsx(Path::new(path), pretty) {
                Ok(()) => ExitCode::SUCCESS,
                Err(e) => {
                    eprintln!("easyexcel-cli: {e}");
                    ExitCode::from(1)
                }
            }
        }
        other => {
            eprintln!("unknown subcommand: {other}");
            ExitCode::from(2)
        }
    }
}

fn value_json(v: &CellValue) -> Value {
    match v {
        CellValue::Empty => Value::Null,
        CellValue::Number(n) if n.is_finite() => json!(n),
        CellValue::Number(n) => Value::String(n.to_string()),
        CellValue::Text(s) => Value::String(s.clone()),
        CellValue::Bool(b) => Value::Bool(*b),
        CellValue::Error(e) => Value::String(e.as_str().to_owned()),
    }
}

fn kind_of(v: &CellValue) -> &'static str {
    match v {
        CellValue::Empty => "empty",
        CellValue::Number(_) => "number",
        CellValue::Text(_) => "text",
        CellValue::Bool(_) => "bool",
        CellValue::Error(_) => "error",
    }
}

fn cell_json(row: u32, col: u32, cell: &Cell, style: Option<u32>) -> Value {
    let cached = cell.value();
    let mut obj = Map::new();
    obj.insert("row".into(), json!(row));
    obj.insert("col".into(), json!(col));
    obj.insert("style".into(), style.map_or(Value::Null, |s| json!(s)));
    match cell {
        Cell::Empty => {
            obj.insert("kind".into(), json!("empty"));
        }
        Cell::Number(_) | Cell::Text(_) | Cell::Bool(_) | Cell::Error(_) => {
            obj.insert("kind".into(), json!(kind_of(&cached)));
            obj.insert("value".into(), value_json(&cached));
        }
        Cell::Formula { expr, cached } => {
            obj.insert("kind".into(), json!("formula"));
            obj.insert(
                "formula".into(),
                json!(if expr.starts_with('=') {
                    expr.clone()
                } else {
                    format!("={expr}")
                }),
            );
            obj.insert("cached_kind".into(), json!(kind_of(cached)));
            obj.insert("value".into(), value_json(cached));
        }
    }
    Value::Object(obj)
}

fn visibility_str(v: Visibility) -> &'static str {
    match v {
        Visibility::Visible => "visible",
        Visibility::Hidden => "hidden",
        Visibility::VeryHidden => "veryHidden",
    }
}

fn dump_workbook(workbook: &Workbook, path: &str) -> Value {
    let mut sheets = Vec::new();
    for sheet in &workbook.sheets {
        let mut cells = Vec::new();
        for (&(row, col), cell) in &sheet.cells {
            let style = sheet.style_at(row, col);
            cells.push(cell_json(row, col, cell, style));
        }
        // Styled-but-empty cells live only in `styles`; expose them too so a
        // reader parity check can see the same addresses openpyxl reports.
        for (&(row, col), &style) in &sheet.styles {
            if !sheet.cells.contains_key(&(row, col)) {
                cells.push(cell_json(row, col, &Cell::Empty, Some(style)));
            }
        }
        cells.sort_by_key(|c| {
            (
                c.get("row").and_then(Value::as_u64).unwrap_or(0),
                c.get("col").and_then(Value::as_u64).unwrap_or(0),
            )
        });

        let merges: Vec<Value> = sheet
            .merged
            .iter()
            .map(|r| json!([r.start.row, r.start.col, r.end.row, r.end.col]))
            .collect();
        let rows: Map<String, Value> = sheet
            .rows
            .iter()
            .map(|(row, info)| {
                (
                    row.to_string(),
                    json!({
                        "height": info.height,
                        "hidden": info.hidden,
                        "style": info.style,
                    }),
                )
            })
            .collect();
        let columns: Map<String, Value> = sheet
            .columns
            .iter()
            .map(|(col, info)| {
                (
                    col.to_string(),
                    json!({
                        "width": info.width,
                        "hidden": info.hidden,
                        "style": info.style,
                    }),
                )
            })
            .collect();
        sheets.push(json!({
            "name": sheet.name,
            "visibility": visibility_str(sheet.visibility),
            "cells": cells,
            "merges": merges,
            "frozen": {"rows": sheet.frozen.rows, "cols": sheet.frozen.cols},
            "defaultColWidth": sheet.default_col_width,
            "defaultRowHeight": sheet.default_row_height,
            "rows": rows,
            "columns": columns,
            "tableCount": sheet.tables.len(),
            "opaquePartCount": sheet.opaque.len(),
        }));
    }

    let defined_names: Vec<Value> = workbook
        .defined_names
        .iter()
        .map(|d| {
            json!({
                "name": d.name,
                "refersTo": d.refers_to,
                "scope": d.scope,
                "hidden": d.hidden,
            })
        })
        .collect();

    json!({
        "engine": "easyexcel-rust",
        "path": path,
        "sheetCount": workbook.sheets.len(),
        "styles": {"count": workbook.styles.len()},
        "definedNames": defined_names,
        "metadata": {
            "title": workbook.metadata.title,
            "author": workbook.metadata.author,
            "company": workbook.metadata.company,
        },
        "sheets": sheets,
    })
}

fn dump_xlsx(path: &Path, pretty: bool) -> Result<(), String> {
    let workbook: Workbook = easyexcel_xlsx::read_path(path)
        .map_err(|e| format!("read_path {}: {e}", path.display()))?;
    let value = dump_workbook(&workbook, &path.display().to_string());
    let text = if pretty {
        serde_json::to_string_pretty(&value).map_err(|e| e.to_string())?
    } else {
        serde_json::to_string(&value).map_err(|e| e.to_string())?
    };
    println!("{text}");
    Ok(())
}
