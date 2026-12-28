//! Temporary preview: compare the two .xls rewrite paths on a real file.
//!   xls_preview <src.xls> <outdir>

use std::path::Path;

use easyexcel_model::model::{Cell, Workbook};
use easyexcel_xls::biff8::{Biff8Cell, Biff8TemplatePackage, Biff8Value};

fn stats(wb: &Workbook) -> (usize, usize, usize, usize, usize) {
    let mut cells = 0usize;
    let mut formulas = 0usize;
    let mut styled = 0usize;
    let mut merges = 0usize;
    for s in &wb.sheets {
        cells += s.cells.len();
        formulas += s.cells.values().filter(|c| matches!(c, Cell::Formula { .. })).count();
        styled += s.styles.len();
        merges += s.merged.len();
    }
    (wb.sheets.len(), cells, formulas, styled, merges)
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let args: Vec<String> = std::env::args().collect();
    let src = &args[1];
    let outdir = Path::new(&args[2]);
    std::fs::create_dir_all(outdir)?;

    let wb = easyexcel_xls::xls::read_path(Path::new(src))?;
    let st = stats(&wb);
    println!("read: sheets={} cells={} formulas={} styled={} merges={}", st.0, st.1, st.2, st.3, st.4);
    let rt = outdir.join("roundtrip.xls");
    match easyexcel_xls::xls::write_path(&wb, &rt) {
        Ok(()) => println!("write_path -> {}", rt.display()),
        Err(e) => println!("write_path refused: {e}"),
    }

    // Template-level edit: set one cell in sheet 0 (preserve everything else).
    let bytes = std::fs::read(src)?;
    let mut pkg = Biff8TemplatePackage::from_bytes(&bytes)?;
    let names = pkg.sheet_names();
    println!("sheets: {:?}", names);
    let sheet = names.iter().find(|n| n.contains("明细")).cloned().unwrap_or_else(|| names[0].clone());
    pkg.set_cell(&sheet, 4, 2, &Biff8Cell::general(Biff8Value::Number(123.45)))?;
    let out = outdir.join("template_edit.xls");
    std::fs::write(&out, pkg.to_bytes()?)?;
    println!("template set_cell {sheet}!C5 -> {}", out.display());
    Ok(())
}
