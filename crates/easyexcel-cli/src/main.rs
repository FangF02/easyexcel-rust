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

use easyexcel_model::model::addr::CellAddress;
use easyexcel_model::model::styles::{CellStyle, Color, FillPattern};
use easyexcel_model::model::styles::{BorderStyle, Borders, HAlign, VAlign};
use easyexcel_model::model::{
    Cell, CellError, CellRange, CellValue, MergeRange, ColInfo, FrozenPanes, RowInfo, Sheet, Visibility, Workbook,
    ChartMutation, ChartRange, ChartSeries, ChartType,
};
use easyexcel_xlsx::xlsx::template_xml::TemplateCellValue;
use easyexcel_xlsx::OoxmlTemplatePackage;
use easyexcel_xlsx::{TemplateComment, TemplateHyperlink, TemplateHyperlinkType, TemplateImage};
use easyexcel_xlsx::xlsx::template_styles::StylePatch;
use easyexcel_xlsx::xlsx::template_xml::{ConditionalFormatSpec, DataValidationSpec};
use serde_json::{json, Map, Value};

fn main() -> ExitCode {
    let args: Vec<String> = std::env::args().skip(1).collect();
    if args.is_empty() {
        eprintln!("usage: easyexcel-cli xlsx-dump [--pretty] <file.xlsx> | xlsx-rewrite <in.xlsx> <out.xlsx> | xlsx-patch <in.xlsx> <out.xlsx> <spec.json> | xlsx-build <spec.json> <out.xlsx>");
        return ExitCode::from(2);
    }
    match args[0].as_str() {
        "xlsx-build" => {
            let (Some(spec), Some(dst)) = (args.get(1), args.get(2)) else {
                eprintln!("usage: easyexcel-cli xlsx-build <spec.json> <out.xlsx>");
                return ExitCode::from(2);
            };
            match build_xlsx(Path::new(spec), Path::new(dst)) {
                Ok(()) => ExitCode::SUCCESS,
                Err(e) => {
                    eprintln!("easyexcel-cli: {e}");
                    ExitCode::from(1)
                }
            }
        }
        "xlsx-patch" => {
            let (Some(src), Some(dst), Some(spec)) = (args.get(1), args.get(2), args.get(3)) else {
                eprintln!("usage: easyexcel-cli xlsx-patch <in.xlsx> <out.xlsx> <spec.json>");
                return ExitCode::from(2);
            };
            match patch_xlsx(Path::new(src), Path::new(dst), Path::new(spec)) {
                Ok(()) => ExitCode::SUCCESS,
                Err(e) => {
                    eprintln!("easyexcel-cli: {e}");
                    ExitCode::from(1)
                }
            }
        }
        "xlsx-rewrite" => {
            let (Some(src), Some(dst)) = (args.get(1), args.get(2)) else {
                eprintln!("usage: easyexcel-cli xlsx-rewrite <in.xlsx> <out.xlsx>");
                return ExitCode::from(2);
            };
            match rewrite_xlsx(Path::new(src), Path::new(dst)) {
                Ok(()) => ExitCode::SUCCESS,
                Err(e) => {
                    eprintln!("easyexcel-cli: {e}");
                    ExitCode::from(1)
                }
            }
        }
        "xls-insert-rows" => {
            let (Some(src), Some(dst), Some(sheet), Some(row), Some(count)) = (
                args.get(1),
                args.get(2),
                args.get(3),
                args.get(4),
                args.get(5),
            ) else {
                eprintln!("usage: easyexcel-cli xls-insert-rows <in.xls> <out.xls> <sheet> <at_row_0based> <count>");
                return ExitCode::from(2);
            };
            match insert_xls_rows(src, dst, sheet, row, count) {
                Ok(()) => ExitCode::SUCCESS,
                Err(e) => {
                    eprintln!("easyexcel-cli: {e}");
                    ExitCode::from(1)
                }
            }
        }
        "xlsx-encrypt" => {
            let (Some(src), Some(dst), Some(password)) = (args.get(1), args.get(2), args.get(3)) else {
                eprintln!("usage: easyexcel-cli xlsx-encrypt <in.xlsx> <out.xlsx> <password>");
                return ExitCode::from(2);
            };
            match encrypt_xlsx(Path::new(src), Path::new(dst), password) {
                Ok(()) => ExitCode::SUCCESS,
                Err(e) => {
                    eprintln!("easyexcel-cli: {e}");
                    ExitCode::from(1)
                }
            }
        }
        "xlsx-decrypt" => {
            let (Some(src), Some(dst), Some(password)) = (args.get(1), args.get(2), args.get(3)) else {
                eprintln!("usage: easyexcel-cli xlsx-decrypt <in.xlsx> <out.xlsx> <password>");
                return ExitCode::from(2);
            };
            match decrypt_xlsx(Path::new(src), Path::new(dst), password) {
                Ok(()) => ExitCode::SUCCESS,
                Err(e) => {
                    eprintln!("easyexcel-cli: {e}");
                    ExitCode::from(1)
                }
            }
        }
        "xlsx-array-formulas" => {
            let Some(path) = args.get(1) else {
                eprintln!("usage: easyexcel-cli xlsx-array-formulas <file.xlsx>");
                return ExitCode::from(2);
            };
            match dump_array_formulas(Path::new(path)) {
                Ok(()) => ExitCode::SUCCESS,
                Err(e) => {
                    eprintln!("easyexcel-cli: {e}");
                    ExitCode::from(1)
                }
            }
        }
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


fn color_json(c: &Color) -> Value {
    if let Some(argb) = c.argb {
        return json!({"type": "rgb", "argb": format!("{argb:08X}")});
    }
    if let Some(indexed) = c.indexed {
        return json!({"type": "indexed", "indexed": indexed});
    }
    if let Some(theme) = c.theme {
        return json!({"type": "theme", "theme": theme});
    }
    Value::Null
}

fn fill_pattern_str(p: FillPattern) -> String {
    match p {
        FillPattern::None => "none".into(),
        FillPattern::Solid => "solid".into(),
        FillPattern::Gray125 => "gray125".into(),
        FillPattern::Other(v) => format!("other:{v}"),
    }
}

/// Full style definition matching the lookup openpyxl does via `cell.font` /
/// `cell.fill` / `cell.number_format` / `cell.alignment` / `cell.border`.
fn style_json(st: &CellStyle) -> Value {
    let edge = |e: &easyexcel_model::model::styles::BorderEdge| {
        json!({"style": format!("{:?}", e.style), "color": color_json(&e.color)})
    };
    json!({
        "font": {
            "name": st.font.name,
            "size": st.font.size,
            "bold": st.font.bold,
            "italic": st.font.italic,
            "underline": st.font.underline,
            "strike": st.font.strike,
            "color": color_json(&st.font.color),
        },
        "fill": {
            "pattern": fill_pattern_str(st.fill.pattern),
            "fg": color_json(&st.fill.fg),
            "bg": color_json(&st.fill.bg),
        },
        "numberFormat": st.number_format,
        "numberFormatId": st.number_format_id,
        "halign": format!("{:?}", st.halign),
        "valign": format!("{:?}", st.valign),
        "wrapText": st.wrap_text,
        "borders": {
            "left": edge(&st.borders.left),
            "right": edge(&st.borders.right),
            "top": edge(&st.borders.top),
            "bottom": edge(&st.borders.bottom),
        },
    })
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
            "showGridLines": sheet.show_grid_lines,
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

    let style_table: Vec<Value> = workbook.styles.iter().map(style_json).collect();
    json!({
        "engine": "easyexcel-rust",
        "path": path,
        "sheetCount": workbook.sheets.len(),
        "dateSystem": format!("{:?}", workbook.date_system),
        "fullCalcOnLoad": workbook.full_calc_on_load,
        "styles": {"count": workbook.styles.len(), "table": style_table},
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

fn rewrite_xlsx(src: &Path, dst: &Path) -> Result<(), String> {
    let wb = easyexcel_xlsx::read_path(src)
        .map_err(|e| format!("read_path {}: {e}", src.display()))?;
    easyexcel_xlsx::write_path(&wb, dst)
        .map_err(|e| format!("write_path {}: {e}", dst.display()))?;
    println!("wrote {}", dst.display());
    Ok(())
}


fn patch_cell_value(op: &Value) -> Result<TemplateCellValue, String> {
    let kind = op.get("kind").and_then(Value::as_str);
    let value = op.get("value").unwrap_or(&Value::Null);
    let as_text = || match value {
        Value::String(s) => s.clone(),
        Value::Number(n) => n.to_string(),
        Value::Bool(b) => b.to_string(),
        other => other.to_string(),
    };
    let v = match kind {
        Some("formula") => TemplateCellValue::Formula(as_text().trim_start_matches('=').to_owned()),
        Some("text") => TemplateCellValue::Text(as_text()),
        Some("number") => TemplateCellValue::Number(as_text()),
        Some("bool") => TemplateCellValue::Bool(as_text().eq_ignore_ascii_case("true")),
        Some("error") => TemplateCellValue::Error(as_text()),
        Some("empty") | None if value.is_null() => TemplateCellValue::Empty,
        Some("empty") => TemplateCellValue::Empty,
        None => match value {
            Value::Bool(b) => TemplateCellValue::Bool(*b),
            Value::Number(n) => TemplateCellValue::Number(n.to_string()),
            Value::String(s) if s.starts_with('=') => {
                TemplateCellValue::Formula(s.trim_start_matches('=').to_owned())
            }
            Value::String(s) => TemplateCellValue::Text(s.clone()),
            Value::Null => TemplateCellValue::Empty,
            other => TemplateCellValue::Text(other.to_string()),
        },
        Some(other) => return Err(format!("unknown cell kind {other:?}")),
    };
    Ok(v)
}

fn parse_chart_range(text: &str, default_sheet: &str) -> Result<ChartRange, String> {
    let (sheet, reference) = if let Some(index) = text.rfind('!') {
        let mut name = text[..index].trim().to_owned();
        if name.starts_with('\'') && name.ends_with('\'') && name.len() >= 2 {
            name = name[1..name.len() - 1].replace("''", "'");
        }
        (name, text[index + 1..].to_owned())
    } else {
        (default_sheet.to_owned(), text.to_owned())
    };
    let reference = reference.replace('$', "");
    let mut parts = reference.split(':');
    let first = parts.next().unwrap_or("").trim();
    let last = parts.next().unwrap_or(first).trim();
    let first_addr = CellAddress::parse_a1(first).ok_or_else(|| format!("bad chart range {text:?}"))?;
    let last_addr = CellAddress::parse_a1(last).ok_or_else(|| format!("bad chart range {text:?}"))?;
    Ok(ChartRange::new(sheet, first_addr.row, first_addr.col as u16, last_addr.row, last_addr.col as u16))
}

fn dump_array_formulas(path: &Path) -> Result<(), String> {
    let bytes = std::fs::read(path).map_err(|e| format!("read {}: {e}", path.display()))?;
    let pkg = OoxmlTemplatePackage::from_bytes(&bytes).map_err(|e| format!("open {}: {e}", path.display()))?;
    let names = pkg.sheet_names().map_err(|e| e.to_string())?;
    let mut sheets: Vec<Value> = Vec::new();
    for name in names {
        let groups = pkg.array_formulas(&name).map_err(|e| e.to_string())?;
        if groups.is_empty() {
            continue;
        }
        let formulas: Vec<Value> = groups
            .iter()
            .map(|(reference, formula)| json!({"ref": reference, "formula": formula}))
            .collect();
        sheets.push(json!({"name": name, "arrayFormulas": formulas}));
    }
    let value = json!({"sheets": sheets});
    println!("{}", serde_json::to_string(&value).map_err(|e| e.to_string())?);
    Ok(())
}

fn encrypt_xlsx(src: &Path, dst: &Path, password: &str) -> Result<(), String> {
    let plaintext = std::fs::read(src).map_err(|e| format!("read {}: {e}", src.display()))?;
    if !plaintext.starts_with(b"PK") {
        return Err(format!("{} is not a plaintext xlsx (zip) file", src.display()));
    }
    let mut writer = std::io::Cursor::new(Vec::new());
    easyexcel_xlsx::xlsx::encrypt_package_to(&plaintext, password, &mut writer)
        .map_err(|e| format!("encrypt {}: {e}", dst.display()))?;
    std::fs::write(dst, writer.into_inner())
        .map_err(|e| format!("write {}: {e}", dst.display()))?;
    Ok(())
}

fn decrypt_xlsx(src: &Path, dst: &Path, password: &str) -> Result<(), String> {
    let bytes = easyexcel_xlsx::xlsx::decrypt_file(src, password)
        .map_err(|e| format!("decrypt {}: {e}", src.display()))?;
    std::fs::write(dst, bytes).map_err(|e| format!("write {}: {e}", dst.display()))?;
    Ok(())
}

fn patch_xlsx(src: &Path, dst: &Path, spec: &Path) -> Result<(), String> {
    let bytes = std::fs::read(src).map_err(|e| format!("read {}: {e}", src.display()))?;
    let mut pkg = OoxmlTemplatePackage::from_bytes(&bytes)
        .map_err(|e| format!("open template package: {e}"))?;
    let text = std::fs::read_to_string(spec).map_err(|e| format!("read spec {}: {e}", spec.display()))?;
    let doc: Value = serde_json::from_str(&text).map_err(|e| format!("parse spec: {e}"))?;
    if let Some(cols) = doc.get("insertCols").and_then(Value::as_array) {
        for (i, r) in cols.iter().enumerate() {
            let sheet = r.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("insertCols[{i}]: missing sheet"))?;
            let at_col = r.get("atCol").and_then(Value::as_u64).ok_or_else(|| format!("insertCols[{i}]: missing atCol"))? as u32;
            let count = r.get("count").and_then(Value::as_u64).unwrap_or(1) as u32;
            pkg.insert_cols(sheet, at_col, count)
                .map_err(|e| format!("insertCols[{i}] ({sheet} @{at_col}): {e}"))?;
        }
    }
    if let Some(deletes) = doc.get("deleteRows").and_then(Value::as_array) {
        for (i, r) in deletes.iter().enumerate() {
            let sheet = r.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("deleteRows[{i}]: missing sheet"))?;
            let at_row = r.get("atRow").and_then(Value::as_u64).ok_or_else(|| format!("deleteRows[{i}]: missing atRow"))? as u32;
            let count = r.get("count").and_then(Value::as_u64).unwrap_or(1) as u32;
            pkg.delete_rows(sheet, at_row, count)
                .map_err(|e| format!("deleteRows[{i}] ({sheet} @{at_row}): {e}"))?;
        }
    }
    if let Some(inserts) = doc.get("insertRows").and_then(Value::as_array) {
        for (i, r) in inserts.iter().enumerate() {
            let sheet = r.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("insertRows[{i}]: missing sheet"))?;
            let at_row = r.get("atRow").and_then(Value::as_u64).ok_or_else(|| format!("insertRows[{i}]: missing atRow"))? as u32;
            let count = r.get("count").and_then(Value::as_u64).unwrap_or(1) as u32;
            pkg.insert_rows(sheet, at_row, count)
                .map_err(|e| format!("insertRows[{i}] ({sheet} @{at_row}): {e}"))?;
        }
    }
    let ops = doc.get("ops").and_then(Value::as_array);
    let mut op_count = 0usize;
    if let Some(ops) = ops {
        for (i, op) in ops.iter().enumerate() {
            let sheet = op.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("op {i}: missing sheet"))?;
            let cell = op.get("cell").and_then(Value::as_str).ok_or_else(|| format!("op {i}: missing cell"))?;
            let addr = CellAddress::parse_a1(cell).ok_or_else(|| format!("op {i}: bad cell {cell:?}"))?;
            let value = patch_cell_value(op).map_err(|e| format!("op {i}: {e}"))?;
            pkg.set_cell(sheet, addr.row, addr.col as u16, &value)
                .map_err(|e| format!("op {i} ({sheet}!{cell}): {e}"))?;
            if op.get("numberFormat").and_then(Value::as_str) == Some("General") {
                pkg.set_cell_number_format_general(sheet, addr.row, addr.col as u16)
                    .map_err(|e| format!("op {i} ({sheet}!{cell}) numberFormat: {e}"))?;
            }
            op_count += 1;
        }
    }
    // external workbook links (xl/externalLinks/externalLinkN.xml + rels + externalReferences)
    if let Some(links) = doc.get("externalLinks").and_then(Value::as_array) {
        for (i, link) in links.iter().enumerate() {
            let target = link
                .get("target")
                .and_then(Value::as_str)
                .ok_or_else(|| format!("externalLinks[{i}]: missing target"))?;
            let names: Vec<String> = link
                .get("sheetNames")
                .and_then(Value::as_array)
                .map(|a| a.iter().filter_map(Value::as_str).map(str::to_owned).collect())
                .unwrap_or_default();
            pkg.add_external_link(target, &names)
                .map_err(|e| format!("externalLinks[{i}] {target}: {e}"))?;
        }
    }
    if let Some(flag) = doc.get("fullCalcOnLoad").and_then(Value::as_bool) {
        pkg.set_full_calc_on_load(flag)
            .map_err(|e| format!("fullCalcOnLoad: {e}"))?;
    }
    if let Some(merges) = doc.get("merges") {
        if let Some(add) = merges.get("add").and_then(Value::as_array) {
            for (i, m) in add.iter().enumerate() {
                let sheet = m.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("merges.add[{i}]: missing sheet"))?;
                let first_row = m.get("firstRow").and_then(Value::as_u64).ok_or_else(|| format!("merges.add[{i}]: missing firstRow"))? as u32;
                let last_row = m.get("lastRow").and_then(Value::as_u64).ok_or_else(|| format!("merges.add[{i}]: missing lastRow"))? as u32;
                let first_column = m.get("firstColumn").and_then(Value::as_u64).ok_or_else(|| format!("merges.add[{i}]: missing firstColumn"))? as u16;
                let last_column = m.get("lastColumn").and_then(Value::as_u64).ok_or_else(|| format!("merges.add[{i}]: missing lastColumn"))? as u16;
                pkg.add_merge_ranges(sheet, &[MergeRange { first_row, last_row, first_column, last_column }])
                    .map_err(|e| format!("merges.add[{i}] ({sheet}): {e}"))?;
            }
        }
        if let Some(remove) = merges.get("remove").and_then(Value::as_array) {
            for (i, m) in remove.iter().enumerate() {
                let sheet = m.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("merges.remove[{i}]: missing sheet"))?;
                let reference = m.get("ref").and_then(Value::as_str).ok_or_else(|| format!("merges.remove[{i}]: missing ref"))?;
                pkg.remove_merge_ranges(sheet, &[reference.to_owned()])
                    .map_err(|e| format!("merges.remove[{i}] ({sheet} {reference}): {e}"))?;
            }
        }
    }
    if let Some(copies) = doc.get("styleCopies").and_then(Value::as_array) {
        for (i, c) in copies.iter().enumerate() {
            let sheet = c.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("styleCopies[{i}]: missing sheet"))?;
            let from = c.get("from").and_then(Value::as_str).ok_or_else(|| format!("styleCopies[{i}]: missing from"))?;
            let to: Vec<String> = c.get("to").and_then(Value::as_array)
                .map(|a| a.iter().filter_map(Value::as_str).map(str::to_owned).collect())
                .ok_or_else(|| format!("styleCopies[{i}]: missing to"))?;
            pkg.copy_cell_styles(sheet, from, &to)
                .map_err(|e| format!("styleCopies[{i}] ({sheet} {from}): {e}"))?;
        }
    }
    if let Some(afs) = doc.get("arrayFormulas").and_then(Value::as_array) {
        for (i, a) in afs.iter().enumerate() {
            let sheet = a.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("arrayFormulas[{i}]: missing sheet"))?;
            let sqref = a.get("sqref").and_then(Value::as_str).ok_or_else(|| format!("arrayFormulas[{i}]: missing sqref"))?;
            let formula = a.get("formula").and_then(Value::as_str).ok_or_else(|| format!("arrayFormulas[{i}]: missing formula"))?;
            pkg.set_array_formula(sheet, sqref, formula)
                .map_err(|e| format!("arrayFormulas[{i}] ({sheet} {sqref}): {e}"))?;
        }
    }
    if let Some(charts) = doc.get("charts").and_then(Value::as_array) {
        for (i, c) in charts.iter().enumerate() {
            let sheet = c.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("charts[{i}]: missing sheet"))?;
            let chart_type = match c.get("type").and_then(Value::as_str).unwrap_or("bar") {
                "bar" => ChartType::Bar,
                "line" => ChartType::Line,
                "pie" => ChartType::Pie,
                other => return Err(format!("charts[{i}]: unknown type {other:?}")),
            };
            let anchor = c.get("anchor").and_then(Value::as_object);
            let num = |key: &str, default: u64| -> u64 {
                anchor.and_then(|a| a.get(key)).and_then(Value::as_u64).unwrap_or(default)
            };
            let first_row = num("firstRow", 0) as u32;
            let first_column = num("firstColumn", 0) as u16;
            let last_row = num("lastRow", 20) as u32;
            let last_column = num("lastColumn", 8) as u16;
            let mut mutation = ChartMutation::new(sheet, chart_type, first_row, first_column, last_row, last_column);
            if let Some(title) = c.get("title").and_then(Value::as_str) {
                mutation = mutation.with_title(title);
            }
            let series = c.get("series").and_then(Value::as_array).ok_or_else(|| format!("charts[{i}]: missing series"))?;
            for (j, s) in series.iter().enumerate() {
                let values = s.get("values").and_then(Value::as_str).ok_or_else(|| format!("charts[{i}].series[{j}]: missing values"))?;
                let mut cs = ChartSeries::new(parse_chart_range(values, sheet).map_err(|e| format!("charts[{i}].series[{j}]: {e}"))?);
                if let Some(name) = s.get("name").and_then(Value::as_str) {
                    cs = cs.with_name(name);
                }
                if let Some(categories) = s.get("categories").and_then(Value::as_str) {
                    cs = cs.with_categories(parse_chart_range(categories, sheet).map_err(|e| format!("charts[{i}].series[{j}]: {e}"))?);
                }
                mutation = mutation.with_series(cs);
            }
            let mut compiled = easyexcel_xlsx::xlsx::generation::new_workbook();
            easyexcel_xlsx::xlsx::generation::create_worksheet(&mut compiled, sheet, false)
                .map_err(|e| format!("charts[{i}]: create worksheet: {e}"))?;
            easyexcel_xlsx::xlsx::generation::add_chart(&mut compiled, &mutation)
                .map_err(|e| format!("charts[{i}]: add chart: {e}"))?;
            let bytes = easyexcel_xlsx::xlsx::generation::serialize_workbook(&mut compiled)
                .map_err(|e| format!("charts[{i}]: serialize: {e}"))?;
            pkg.import_chart(&bytes, sheet)
                .map_err(|e| format!("charts[{i}] ({sheet}): import chart: {e}"))?;
        }
    }
    if let Some(dvs) = doc.get("dataValidations").and_then(Value::as_array) {
        for (i, d) in dvs.iter().enumerate() {
            let sheet = d.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("dataValidations[{i}]: missing sheet"))?;
            let sqref = d.get("sqref").and_then(Value::as_str).ok_or_else(|| format!("dataValidations[{i}]: missing sqref"))?;
            let formula1 = if let Some(items) = d.get("items").and_then(Value::as_array) {
                let joined = items.iter().filter_map(Value::as_str).collect::<Vec<_>>().join(",");
                Some(format!("\"{joined}\""))
            } else {
                d.get("formula1").and_then(Value::as_str).map(str::to_owned)
            };
            let spec = DataValidationSpec {
                kind: d.get("type").and_then(Value::as_str).unwrap_or("list").to_owned(),
                operator: d.get("operator").and_then(Value::as_str).map(str::to_owned),
                formula1,
                formula2: d.get("formula2").and_then(Value::as_str).map(str::to_owned),
                allow_blank: d.get("allowBlank").and_then(Value::as_bool).unwrap_or(true),
                show_error_message: d.get("showErrorMessage").and_then(Value::as_bool).unwrap_or(true),
                error_title: d.get("errorTitle").and_then(Value::as_str).map(str::to_owned),
                error: d.get("error").and_then(Value::as_str).map(str::to_owned),
                show_input_message: d.get("showInputMessage").and_then(Value::as_bool).unwrap_or(false),
                prompt_title: d.get("promptTitle").and_then(Value::as_str).map(str::to_owned),
                prompt: d.get("prompt").and_then(Value::as_str).map(str::to_owned),
            };
            pkg.add_data_validation(sheet, sqref, &spec)
                .map_err(|e| format!("dataValidations[{i}] ({sheet} {sqref}): {e}"))?;
        }
    }
    if let Some(cfs) = doc.get("conditionalFormats").and_then(Value::as_array) {
        for (i, c) in cfs.iter().enumerate() {
            let sheet = c.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("conditionalFormats[{i}]: missing sheet"))?;
            let sqref = c.get("sqref").and_then(Value::as_str).ok_or_else(|| format!("conditionalFormats[{i}]: missing sqref"))?;
            let formulas: Vec<String> = if let Some(arr) = c.get("formulas").and_then(Value::as_array) {
                arr.iter().filter_map(Value::as_str).map(str::to_owned).collect()
            } else if let Some(s) = c.get("formula").and_then(Value::as_str) {
                vec![s.to_owned()]
            } else {
                Vec::new()
            };
            let spec = ConditionalFormatSpec {
                kind: c.get("type").and_then(Value::as_str).unwrap_or("cellIs").to_owned(),
                operator: c.get("operator").and_then(Value::as_str).map(str::to_owned),
                formulas,
                fill_color: c.get("fillColor").and_then(Value::as_str).map(str::to_owned),
                font_color: c.get("fontColor").and_then(Value::as_str).map(str::to_owned),
                bold: c.get("bold").and_then(Value::as_bool).unwrap_or(false),
            };
            pkg.add_conditional_format(sheet, sqref, &spec)
                .map_err(|e| format!("conditionalFormats[{i}] ({sheet} {sqref}): {e}"))?;
        }
    }
    if let Some(patches) = doc.get("stylePatches").and_then(Value::as_array) {
        for (i, p) in patches.iter().enumerate() {
            let sheet = p.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("stylePatches[{i}]: missing sheet"))?;
            let cell = p.get("cell").and_then(Value::as_str).ok_or_else(|| format!("stylePatches[{i}]: missing cell"))?;
            let patch = StylePatch {
                bold: p.get("bold").and_then(Value::as_bool),
                italic: p.get("italic").and_then(Value::as_bool),
                font_size: p.get("fontSize").and_then(Value::as_f64),
                font_name: p.get("fontName").and_then(Value::as_str).map(str::to_owned),
                font_color: p.get("fontColor").and_then(Value::as_str).map(str::to_owned),
                fill_color: p.get("fillColor").and_then(Value::as_str).map(str::to_owned),
                horizontal: p.get("horizontal").and_then(Value::as_str).map(str::to_owned),
                vertical: p.get("vertical").and_then(Value::as_str).map(str::to_owned),
                wrap_text: p.get("wrapText").and_then(Value::as_bool),
                number_format: p.get("numberFormat").and_then(Value::as_str).map(str::to_owned),
            };
            pkg.patch_cell_style(sheet, cell, &patch)
                .map_err(|e| format!("stylePatches[{i}] ({sheet}!{cell}): {e}"))?;
        }
    }
    if let Some(setups) = doc.get("pageSetup").and_then(Value::as_array) {
        for (i, ps) in setups.iter().enumerate() {
            let sheet = ps.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("pageSetup[{i}]: missing sheet"))?;
            let mut attrs: Vec<(String, String)> = Vec::new();
            for key in ["orientation"] {
                if let Some(v) = ps.get(key).and_then(Value::as_str) {
                    attrs.push((key.to_owned(), v.to_owned()));
                }
            }
            for key in ["paperSize", "scale", "fitToWidth", "fitToHeight", "firstPageNumber", "useFirstPageNumber", "horizontalDpi", "verticalDpi"] {
                if let Some(v) = ps.get(key).and_then(Value::as_u64) {
                    attrs.push((key.to_owned(), v.to_string()));
                }
            }
            if !attrs.is_empty() {
                let pairs: Vec<(&str, &str)> = attrs.iter().map(|(k, v)| (k.as_str(), v.as_str())).collect();
                pkg.set_page_setup_attributes(sheet, &pairs)
                    .map_err(|e| format!("pageSetup[{i}] ({sheet}): {e}"))?;
            }
            if let Some(margins) = ps.get("margins").and_then(Value::as_object) {
                let mut m: Vec<(String, String)> = Vec::new();
                for (k, v) in margins {
                    if let Some(num) = v.as_f64() {
                        m.push((k.clone(), num.to_string()));
                    }
                }
                let pairs: Vec<(&str, &str)> = m.iter().map(|(k, v)| (k.as_str(), v.as_str())).collect();
                pkg.set_page_margins(sheet, &pairs)
                    .map_err(|e| format!("pageSetup[{i}] margins ({sheet}): {e}"))?;
            }
            let mut hf: Vec<(String, String)> = Vec::new();
            for key in ["oddHeader", "oddFooter", "evenHeader", "evenFooter", "firstHeader", "firstFooter"] {
                if let Some(v) = ps.get(key).and_then(Value::as_str) {
                    hf.push((key.to_owned(), v.to_owned()));
                }
            }
            if !hf.is_empty() {
                let pairs: Vec<(&str, &str)> = hf.iter().map(|(k, v)| (k.as_str(), v.as_str())).collect();
                pkg.set_header_footer(sheet, &pairs)
                    .map_err(|e| format!("pageSetup[{i}] headerFooter ({sheet}): {e}"))?;
            }
            if let Some(area) = ps.get("printArea").and_then(Value::as_str) {
                pkg.set_print_area(sheet, area)
                    .map_err(|e| format!("pageSetup[{i}] printArea ({sheet}): {e}"))?;
            }
            let rows = ps.get("printTitlesRows").and_then(Value::as_str);
            let cols = ps.get("printTitlesCols").and_then(Value::as_str);
            if rows.is_some() || cols.is_some() {
                pkg.set_print_titles(sheet, rows, cols)
                    .map_err(|e| format!("pageSetup[{i}] printTitles ({sheet}): {e}"))?;
            }
        }
    }
    if let Some(panes) = doc.get("freezePanes").and_then(Value::as_array) {
        for (i, p) in panes.iter().enumerate() {
            let sheet = p.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("freezePanes[{i}]: missing sheet"))?;
            let rows = p.get("rows").and_then(Value::as_u64).unwrap_or(0) as u32;
            let cols = p.get("cols").and_then(Value::as_u64).unwrap_or(0) as u32;
            pkg.set_freeze_panes(sheet, rows, cols)
                .map_err(|e| format!("freezePanes[{i}] ({sheet}): {e}"))?;
        }
    }
    if let Some(comments) = doc.get("comments").and_then(Value::as_array) {
        for (i, c) in comments.iter().enumerate() {
            let sheet = c.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("comments[{i}]: missing sheet"))?;
            let row = c.get("row").and_then(Value::as_u64).ok_or_else(|| format!("comments[{i}]: missing row"))? as u32;
            let col = c.get("col").and_then(Value::as_u64).ok_or_else(|| format!("comments[{i}]: missing col"))? as u16;
            let text = c.get("text").and_then(Value::as_str).ok_or_else(|| format!("comments[{i}]: missing text"))?.to_owned();
            let comment = TemplateComment {
                text,
                author: c.get("author").and_then(Value::as_str).map(str::to_owned),
                movement: None,
                visible: c.get("visible").and_then(Value::as_bool),
            };
            pkg.set_template_comment(sheet, row, col, &comment)
                .map_err(|e| format!("comments[{i}] ({sheet} {row},{col}): {e}"))?;
        }
    }
    if let Some(links) = doc.get("hyperlinks").and_then(Value::as_array) {
        for (i, h) in links.iter().enumerate() {
            let sheet = h.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("hyperlinks[{i}]: missing sheet"))?;
            let row = h.get("row").and_then(Value::as_u64).ok_or_else(|| format!("hyperlinks[{i}]: missing row"))? as u32;
            let col = h.get("col").and_then(Value::as_u64).ok_or_else(|| format!("hyperlinks[{i}]: missing col"))? as u16;
            let address = h.get("address").and_then(Value::as_str).ok_or_else(|| format!("hyperlinks[{i}]: missing address"))?;
            let kind = match h.get("type").and_then(Value::as_str).unwrap_or("url") {
                "url" => TemplateHyperlinkType::Url,
                "document" => TemplateHyperlinkType::Document,
                "email" => TemplateHyperlinkType::Email,
                "file" => TemplateHyperlinkType::File,
                other => return Err(format!("hyperlinks[{i}]: unknown type {other:?}")),
            };
            let hyperlink = TemplateHyperlink::new(address, kind);
            pkg.set_template_hyperlink(sheet, row, col, &hyperlink)
                .map_err(|e| format!("hyperlinks[{i}] ({sheet} {row},{col}): {e}"))?;
        }
    }
    if let Some(images) = doc.get("images").and_then(Value::as_array) {
        for (i, im) in images.iter().enumerate() {
            let sheet = im.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("images[{i}]: missing sheet"))?;
            let row = im.get("row").and_then(Value::as_u64).ok_or_else(|| format!("images[{i}]: missing row"))? as u32;
            let col = im.get("col").and_then(Value::as_u64).ok_or_else(|| format!("images[{i}]: missing col"))? as u16;
            let file = im.get("file").and_then(Value::as_str).ok_or_else(|| format!("images[{i}]: missing file"))?;
            let bytes = std::fs::read(file).map_err(|e| format!("images[{i}]: read {file}: {e}"))?;
            let image = TemplateImage::new(bytes);
            pkg.set_template_image(sheet, row, col, &image)
                .map_err(|e| format!("images[{i}] ({sheet} {row},{col}): {e}"))?;
        }
    }
    if let Some(rows) = doc.get("rowHeights").and_then(Value::as_array) {
        let mut by_sheet: std::collections::BTreeMap<String, Vec<(u32, f64)>> = std::collections::BTreeMap::new();
        for (i, r) in rows.iter().enumerate() {
            let sheet = r.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("rowHeights[{i}]: missing sheet"))?.to_owned();
            let row = r.get("row").and_then(Value::as_u64).ok_or_else(|| format!("rowHeights[{i}]: missing row"))? as u32;
            let height = r.get("height").and_then(Value::as_f64).ok_or_else(|| format!("rowHeights[{i}]: missing height"))?;
            by_sheet.entry(sheet).or_default().push((row, height));
        }
        for (sheet, heights) in by_sheet {
            pkg.set_row_heights(&sheet, &heights)
                .map_err(|e| format!("rowHeights ({sheet}): {e}"))?;
        }
    }
    if let Some(cols) = doc.get("columnWidths").and_then(Value::as_array) {
        let mut by_sheet: std::collections::BTreeMap<String, Vec<(u16, u16)>> = std::collections::BTreeMap::new();
        for (i, c) in cols.iter().enumerate() {
            let sheet = c.get("sheet").and_then(Value::as_str).ok_or_else(|| format!("columnWidths[{i}]: missing sheet"))?.to_owned();
            let column = c.get("column").and_then(Value::as_u64).ok_or_else(|| format!("columnWidths[{i}]: missing column"))? as u16;
            let width = c.get("width").and_then(Value::as_f64).ok_or_else(|| format!("columnWidths[{i}]: missing width"))?.round() as u16;
            by_sheet.entry(sheet).or_default().push((column, width));
        }
        for (sheet, widths) in by_sheet {
            pkg.apply_sheet_layout(&sheet, &widths, &[])
                .map_err(|e| format!("columnWidths ({sheet}): {e}"))?;
        }
    }
    pkg.save_to_path(dst).map_err(|e| format!("save {}: {e}", dst.display()))?;
    println!("patched {op_count} ops -> {}", dst.display());
    Ok(())
}

fn color_from_json(v: &Value) -> Color {
    let Some(obj) = v.as_object() else { return Color::AUTO };
    match obj.get("type").and_then(Value::as_str) {
        Some("rgb") => obj
            .get("argb")
            .and_then(Value::as_str)
            .and_then(|s| u32::from_str_radix(s, 16).ok())
            .map_or(Color::AUTO, Color::rgb),
        Some("indexed") => obj
            .get("indexed")
            .and_then(Value::as_u64)
            .map_or(Color::AUTO, |n| Color::indexed(n as u8)),
        Some("theme") => obj
            .get("theme")
            .and_then(Value::as_u64)
            .map_or(Color::AUTO, |n| Color::theme(n as u8)),
        _ => Color::AUTO,
    }
}

fn json_bool(v: &Value, key: &str) -> Option<bool> {
    v.get(key).and_then(Value::as_bool)
}

fn json_f64(v: &Value, key: &str) -> Option<f64> {
    v.get(key).and_then(Value::as_f64)
}

fn halign_from_str(s: &str) -> HAlign {
    match s {
        "Left" => HAlign::Left,
        "Center" => HAlign::Center,
        "Right" => HAlign::Right,
        "Fill" => HAlign::Fill,
        "Justify" => HAlign::Justify,
        "CenterContinuous" => HAlign::CenterContinuous,
        "Distributed" => HAlign::Distributed,
        _ => HAlign::General,
    }
}

fn valign_from_str(s: &str) -> VAlign {
    match s {
        "Top" => VAlign::Top,
        "Center" => VAlign::Center,
        "Justify" => VAlign::Justify,
        "Distributed" => VAlign::Distributed,
        _ => VAlign::Bottom,
    }
}

fn border_style_from_str(s: &str) -> BorderStyle {
    match s {
        "Thin" => BorderStyle::Thin,
        "Medium" => BorderStyle::Medium,
        "Thick" => BorderStyle::Thick,
        "Dashed" => BorderStyle::Dashed,
        "Dotted" => BorderStyle::Dotted,
        "Double" => BorderStyle::Double,
        "Hair" => BorderStyle::Hair,
        _ => BorderStyle::None,
    }
}

fn fill_pattern_from_str(s: &str) -> FillPattern {
    match s {
        "solid" => FillPattern::Solid,
        "gray125" => FillPattern::Gray125,
        _ if s.starts_with("other:") => {
            s[6..].parse::<u8>().map_or(FillPattern::None, FillPattern::Other)
        }
        _ => FillPattern::None,
    }
}

fn style_from_json(v: &Value) -> CellStyle {
    let mut st = CellStyle::default();
    if let Some(font) = v.get("font") {
        if let Some(x) = font.get("name").and_then(Value::as_str) { st.font.name = x.to_owned(); }
        if let Some(x) = json_f64(font, "size") { st.font.size = x; }
        if let Some(x) = json_bool(font, "bold") { st.font.bold = x; }
        if let Some(x) = json_bool(font, "italic") { st.font.italic = x; }
        if let Some(x) = json_bool(font, "underline") { st.font.underline = x; }
        if let Some(x) = json_bool(font, "strike") { st.font.strike = x; }
        if let Some(c) = font.get("color") { st.font.color = color_from_json(c); }
    }
    if let Some(fill) = v.get("fill") {
        if let Some(x) = fill.get("pattern").and_then(Value::as_str) { st.fill.pattern = fill_pattern_from_str(x); }
        if let Some(c) = fill.get("fg") { st.fill.fg = color_from_json(c); }
        if let Some(c) = fill.get("bg") { st.fill.bg = color_from_json(c); }
    }
    if let Some(x) = v.get("numberFormat").and_then(Value::as_str) { st.number_format = x.to_owned(); }
    if let Some(x) = v.get("numberFormatId").and_then(Value::as_u64) { st.number_format_id = Some(x as u16); }
    if let Some(x) = v.get("halign").and_then(Value::as_str) { st.halign = halign_from_str(x); }
    if let Some(x) = v.get("valign").and_then(Value::as_str) { st.valign = valign_from_str(x); }
    if let Some(x) = json_bool(v, "wrapText") { st.wrap_text = x; }
    if let Some(borders) = v.get("borders") {
        let mut edges: [(&str, &mut easyexcel_model::model::styles::BorderEdge); 4] = [
            ("left", &mut st.borders.left), ("right", &mut st.borders.right),
            ("top", &mut st.borders.top), ("bottom", &mut st.borders.bottom),
        ];
        for (name, edge) in &mut edges {
            if let Some(e) = borders.get(*name) {
                if let Some(x) = e.get("style").and_then(Value::as_str) { edge.style = border_style_from_str(x); }
                if let Some(c) = e.get("color") { edge.color = color_from_json(c); }
            }
        }
    }
    st
}

fn cell_from_json(v: &Value) -> Result<Cell, String> {
    let kind = v.get("kind").and_then(Value::as_str).unwrap_or("empty");
    Ok(match kind {
        "empty" => Cell::Empty,
        "number" => {
            let n = if let Some(text) = v.get("valueText").and_then(Value::as_str) {
                text.parse::<f64>().map_err(|e| format!("bad valueText {text:?}: {e}"))?
            } else {
                v.get("value").and_then(Value::as_f64).ok_or("number cell lacks value")?
            };
            Cell::Number(n)
        }
        "text" => Cell::Text(v.get("value").and_then(Value::as_str).unwrap_or("").to_owned()),
        "bool" => Cell::Bool(v.get("value").and_then(Value::as_bool).unwrap_or(false)),
        "error" => {
            let s = v.get("value").and_then(Value::as_str).unwrap_or("#VALUE!");
            Cell::Error(CellError::parse(s).ok_or_else(|| format!("unknown error value {s:?}"))?)
        }
        "formula" => {
            let f = v.get("formula").or_else(|| v.get("value")).and_then(Value::as_str)
                .ok_or("formula cell lacks formula")?;
            Cell::Formula { expr: f.trim_start_matches('=').to_owned(), cached: CellValue::Empty }
        }
        other => return Err(format!("unknown cell kind {other:?}")),
    })
}

fn build_xlsx(spec: &Path, dst: &Path) -> Result<(), String> {
    let text = std::fs::read_to_string(spec).map_err(|e| format!("read {}: {e}", spec.display()))?;
    let doc: Value = serde_json::from_str(&text).map_err(|e| format!("parse spec: {e}"))?;
    let mut wb = Workbook::empty();
    let mut style_ids: Vec<u32> = Vec::new();
    for sv in doc.get("styles").and_then(Value::as_array).into_iter().flatten() {
        style_ids.push(wb.styles.intern(style_from_json(sv)));
    }
    for shv in doc.get("sheets").and_then(Value::as_array).ok_or("spec needs sheets array")? {
        let name = shv.get("name").and_then(Value::as_str).ok_or("sheet needs name")?;
        let mut sh = Sheet::new(name);
        if let Some(vis) = shv.get("visibility").and_then(Value::as_str) {
            sh.visibility = match vis { "hidden" => Visibility::Hidden, "veryHidden" => Visibility::VeryHidden, _ => Visibility::Visible };
        }
        if let Some(x) = json_f64(shv, "defaultColWidth") { sh.default_col_width = x; }
        if let Some(x) = json_f64(shv, "defaultRowHeight") { sh.default_row_height = x; }
        if let Some(x) = json_bool(shv, "showGridLines") { sh.show_grid_lines = x; }
        for cv in shv.get("cells").and_then(Value::as_array).into_iter().flatten() {
            let row = cv.get("row").and_then(Value::as_u64).ok_or("cell needs row")? as u32;
            let col = cv.get("col").and_then(Value::as_u64).ok_or("cell needs col")? as u32;
            let cell = cell_from_json(cv).map_err(|e| format!("{name}!R{}C{}: {e}", row + 1, col + 1))?;
            sh.set(row, col, cell);
            if let Some(si) = cv.get("style").and_then(Value::as_u64) {
                let idx = *style_ids.get(si as usize).ok_or_else(|| format!("style index {si} out of range"))?;
                sh.set_style(row, col, idx);
            }
        }
        for mv in shv.get("merges").and_then(Value::as_array).into_iter().flatten() {
            let a = mv.as_array().ok_or("merge must be [r1,c1,r2,c2]")?;
            let n = |i: usize| -> Result<u64, String> { a.get(i).and_then(Value::as_u64).ok_or_else(|| "bad merge bound".to_owned()) };
            sh.merged.push(CellRange::new(
                CellAddress::new(n(0)? as u32, n(1)? as u32),
                CellAddress::new(n(2)? as u32, n(3)? as u32),
            ));
        }
        if let Some(rows) = shv.get("rows").and_then(Value::as_object) {
            for (k, rv) in rows {
                let i: u32 = k.parse().map_err(|_| format!("bad row key {k}"))?;
                sh.rows.insert(i, RowInfo {
                    height: json_f64(rv, "height"),
                    hidden: json_bool(rv, "hidden").unwrap_or(false),
                    style: rv.get("style").and_then(Value::as_u64).map(|x| x as u32),
                });
            }
        }
        if let Some(cols) = shv.get("columns").and_then(Value::as_object) {
            for (k, cv) in cols {
                let i: u32 = k.parse().map_err(|_| format!("bad column key {k}"))?;
                sh.columns.insert(i, ColInfo {
                    width: json_f64(cv, "width"),
                    hidden: json_bool(cv, "hidden").unwrap_or(false),
                    style: cv.get("style").and_then(Value::as_u64).map(|x| x as u32),
                });
            }
        }
        if let Some(fr) = shv.get("frozen") {
            sh.frozen = FrozenPanes {
                rows: fr.get("rows").and_then(Value::as_u64).unwrap_or(0) as u32,
                cols: fr.get("cols").and_then(Value::as_u64).unwrap_or(0) as u32,
            };
        }
        wb.sheets.push(sh);
    }
    if let Some(a) = doc.get("activeSheet").and_then(Value::as_u64) { wb.active_sheet = a as usize; }
    if let Some(x) = json_bool(&doc, "fullCalcOnLoad") { wb.full_calc_on_load = x; }
    easyexcel_xlsx::write_path(&wb, dst).map_err(|e| format!("write_path {}: {e}", dst.display()))?;
    println!("built {}", dst.display());
    Ok(())
}

fn insert_xls_rows(src: &str, dst: &str, sheet: &str, at_row: &str, count: &str) -> Result<(), String> {
    let at: u16 = at_row
        .parse()
        .map_err(|_| format!("invalid at_row: {at_row}"))?;
    let n: u16 = count
        .parse()
        .map_err(|_| format!("invalid count: {count}"))?;
    let bytes = std::fs::read(src).map_err(|e| format!("read {src}: {e}"))?;
    let mut package = easyexcel_xls::biff8::Biff8TemplatePackage::from_bytes(&bytes)
        .map_err(|e| format!("open {src}: {e}"))?;
    package
        .insert_rows(sheet, at, n)
        .map_err(|e| format!("insert_rows {sheet} at {at} x {n}: {e}"))?;
    let out = package
        .to_bytes()
        .map_err(|e| format!("serialize {dst}: {e}"))?;
    std::fs::write(dst, out).map_err(|e| format!("write {dst}: {e}"))?;
    Ok(())
}
