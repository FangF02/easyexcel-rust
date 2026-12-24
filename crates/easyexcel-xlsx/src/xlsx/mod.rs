//! XLSX (OOXML `SpreadsheetML`) reader and writer.
//!
//! NOTE: full implementation in progress. The public entry points below are the
//! frozen API the rest of the crate depends on.

mod cell_reference;
mod crypto;
mod encrypt;
mod event_reader;
pub mod generation;
mod image_anchor;
mod legacy_template;
pub mod ooxml_constants;
mod ooxml_package;
pub mod package;
mod package_reader;
mod path_io;
mod reader;
mod rich_text_segment;
mod shared_formula;
mod shared_strings;
mod source;
mod stream;
mod styles;
mod tables;
pub mod template_fill;
mod template_package;
mod template_source;
pub mod template_styles;
pub mod template_xml;
mod writer;
mod xmlutil;

pub use cell_reference::{
    MAX_XLSX_COLUMN_NUMBER, MAX_XLSX_ROW_NUMBER, dimension_last_row, parse_a1_cell_range,
    parse_a1_cell_reference, parse_xlsx_index, parse_xlsx_row_number,
};
pub use crypto::{decrypt as decrypt_package, decrypt_file, is_encrypted_ooxml};
pub use encrypt::{ReadWriteSeek, encrypt_package_to};
pub use event_reader::{
    ReadSeek, XlsxCellEvent, XlsxCellEventReader, XlsxCellValue, XlsxDisplayOptions,
    XlsxEventMetadata, XlsxExtra, XlsxExtraKind, XlsxNumberFormat,
};
pub use image_anchor::{
    AnchorCoordinate, ImageAnchorSpec, ResolvedImageAnchor, resolve_image_anchor,
};
pub use legacy_template::{
    LegacyTemplateSheet, load_legacy_template_sheets, seed_legacy_template_workbook,
};
pub use ooxml_package::{OoxmlPackage, OoxmlZipEntry};
pub use package_reader::XlsxPackageReader;
pub use path_io::{looks_like_zip, read_path, read_path_with_password, write_path};
pub use reader::{read, read_with_limits, read_with_password, read_with_password_and_limits};
pub use rich_text_segment::{RichTextSegment, segment_utf16_text};
pub use source::{
    XlsxInput, XlsxSource, excel_input_suffix, is_compound_document, materialize_excel_input,
};
pub use stream::{stream, stream_sheet_entries, stream_sheet_names};
pub use template_fill::{
    TemplateCollectionFill, TemplateComment, TemplateCommentPlacement, TemplateDecoration,
    TemplateDecorationPlacement, TemplateFillData, TemplateFillDirection, TemplateHyperlink,
    TemplateHyperlinkCoordinate, TemplateHyperlinkType, TemplateImage, TemplateImageMovement,
    append_rows_to_sheet, append_rows_to_sheet_with_comments,
    append_rows_to_sheet_with_decorations, append_rows_to_xml, collection_column_style_indexes,
    render_typed_cell, replace_collection_fills_in_sheet,
    replace_collection_fills_in_sheet_with_comments,
    replace_collection_fills_in_sheet_with_decorations, replace_scalar_cells,
    replace_scalar_cells_in_sheet, replace_scalar_cells_in_sheet_with_comments,
    replace_scalar_cells_in_sheet_with_decorations, replace_scalar_cells_in_xml,
    template_value_decorations,
};
pub use template_package::OoxmlTemplatePackage;
pub use template_source::{
    TemplateSheetSelector, has_template, load_template_bytes, normalize_workbook_target,
    resolve_sheet_target, validate_xlsx_template_source, workbook_sheets, worksheet_path,
    xml_elements,
};
pub use template_xml::TemplateRichText;
pub use writer::write;
pub use xmlutil::{decode_ooxml_escape, local_tag_name, parse_attribute_pairs};

#[cfg(test)]
mod tests {
    use super::*;
    use easyexcel_formula::Engine;
    use easyexcel_model::CellValue;
    use easyexcel_model::model::{Cell, Workbook};
    use std::io::Write;

    #[test]
    fn spill_results_are_persisted_into_written_xlsx() {
        // 动态数组公式 =SEQUENCE(2,2) 求值后产生 2x2 spill 区域。
        // 写出的 XLSX 必须把 anchor 之外的派生单元格以缓存值写出，
        // 读回时无需重算即可见全部结果（此前 spills 从不持久化）。
        let mut wb = Workbook::new();
        {
            let s = wb.sheet_mut(0).unwrap();
            s.set_a1(
                "A1",
                Cell::Formula {
                    expr: "=SEQUENCE(2,2)".to_owned(),
                    cached: CellValue::Empty,
                },
            );
        }
        Engine::new().recalc(&mut wb);
        let sheet = &wb.sheets[0];
        assert!(
            !sheet.spills.is_empty(),
            "recalc 必须为动态数组公式生成 spill"
        );

        let dir = std::env::temp_dir().join(format!("xls-spill-test-{}", std::process::id()));
        std::fs::create_dir_all(&dir).unwrap();
        let path = dir.join("spill.xlsx");
        write_path(&wb, &path).expect("write xlsx");

        let back = read_path(&path).expect("read xlsx");
        let s = &back.sheets[0];
        // anchor A1 是公式；B1/A2/B2 是持久化的 spill 缓存值。
        assert!(matches!(s.get(0, 1), Some(Cell::Number(2.0))), "B1 = 2");
        assert!(matches!(s.get(1, 0), Some(Cell::Number(3.0))), "A2 = 3");
        assert!(matches!(s.get(1, 1), Some(Cell::Number(4.0))), "B2 = 4");
        assert!(
            matches!(s.get(0, 0), Some(Cell::Formula { .. })),
            "anchor 仍是公式单元格"
        );

        let _ = std::fs::remove_dir_all(&dir);
        let _ = std::io::stdout().flush();
    }
}
