    // ===========================================================================
    // MULRK / MULBLANK cell-record coverage (template package writes)
    // ===========================================================================

    fn mulrk_record(row: u16, first_col: u8, xfs: &[u16], values: &[f64]) -> RawRecord {
        assert_eq!(xfs.len(), values.len());
        let mut data = Vec::new();
        data.extend_from_slice(&row.to_le_bytes());
        data.extend_from_slice(&u16::from(first_col).to_le_bytes());
        for (xf, value) in xfs.iter().zip(values) {
            data.extend_from_slice(&xf.to_le_bytes());
            data.extend_from_slice(&encode_rk(*value).expect("fixture RK value").to_le_bytes());
        }
        let last_col = first_col + u8::try_from(values.len() - 1).expect("fixture width");
        data.extend_from_slice(&u16::from(last_col).to_le_bytes());
        RawRecord { typ: MULRK, data }
    }

    fn mulblank_record(row: u16, first_col: u8, xfs: &[u16]) -> RawRecord {
        let mut data = Vec::new();
        data.extend_from_slice(&row.to_le_bytes());
        data.extend_from_slice(&u16::from(first_col).to_le_bytes());
        for xf in xfs {
            data.extend_from_slice(&xf.to_le_bytes());
        }
        let last_col = first_col + u8::try_from(xfs.len() - 1).expect("fixture width");
        data.extend_from_slice(&u16::from(last_col).to_le_bytes());
        RawRecord { typ: MULBLANK, data }
    }

    #[test]
    fn cell_record_span_and_xf_cover_mulrk_and_mulblank() {
        let rk = mulrk_record(5, 2, &[10, 20, 30], &[1.0, 2.5, 3.0]);
        assert_eq!(cell_record_span(&rk), Some((5, 2, 4)));
        assert_eq!(cell_xf_at(&rk, 2), Some(10));
        assert_eq!(cell_xf_at(&rk, 3), Some(20));
        assert_eq!(cell_xf_at(&rk, 4), Some(30));
        assert_eq!(cell_xf_at(&rk, 5), None);

        let blank = mulblank_record(6, 1, &[7, 8, 9]);
        assert_eq!(cell_record_span(&blank), Some((6, 1, 3)));
        assert_eq!(cell_xf_at(&blank, 1), Some(7));
        assert_eq!(cell_xf_at(&blank, 2), Some(8));
        assert_eq!(cell_xf_at(&blank, 3), Some(9));

        // A payload whose length does not match its column span is not trusted.
        let mut malformed = mulrk_record(5, 2, &[10, 20], &[1.0, 2.0]);
        malformed.data.pop();
        assert_eq!(cell_record_span(&malformed), None);
    }

    #[test]
    fn sheet_dimensions_counts_mul_span_to_last_column() {
        let records = vec![
            RawRecord {
                typ: BOF,
                data: vec![0; 16],
            },
            mulrk_record(9, 2, &[1, 2, 3], &[1.0, 2.0, 3.0]),
            // Ends at the BIFF8 last column (index 255): colMac must be 256.
            mulblank_record(12, 250, &[1, 2, 3, 4, 5, 6]),
            RawRecord {
                typ: EOF,
                data: Vec::new(),
            },
        ];
        let sheet = SheetSpan {
            name: "S".to_owned(),
            bound_sheet_index: 0,
            bof_index: 0,
            eof_index: 3,
            dimension_index: None,
        };
        assert_eq!(sheet_dimensions(&records, &sheet), (13, 256));
    }

    #[test]
    fn find_cell_record_finds_middle_of_mul_run() {
        let records = vec![
            mulrk_record(5, 2, &[10, 20, 30], &[1.0, 2.0, 3.0]),
            mulblank_record(6, 1, &[11, 12, 13]),
            RawRecord {
                typ: EOF,
                data: Vec::new(),
            },
        ];
        let sheet = SheetSpan {
            name: "S".to_owned(),
            bound_sheet_index: 0,
            bof_index: 0,
            eof_index: 2,
            dimension_index: None,
        };
        assert_eq!(find_cell_record(&records, &sheet, 5, 3), Some(0));
        assert_eq!(find_cell_record(&records, &sheet, 6, 2), Some(1));
        assert_eq!(find_cell_record(&records, &sheet, 5, 5), None);
    }

    #[test]
    fn expand_multi_cell_record_preserves_siblings_and_xf() -> Result<()> {
        let rk = mulrk_record(5, 2, &[10, 20, 30], &[1.0, 2.5, 3.0]);
        let replacement = encode_cell_record(
            5,
            3,
            20,
            &Biff8Value::Text("new".to_owned()),
        )?;
        let expanded = expand_multi_cell_record(&rk, 5, 3, &replacement).expect("MULRK expansion");
        assert_eq!(expanded.len(), 3);
        assert_eq!(cell_coords(&expanded[0]), Some((5, 2)));
        assert_eq!(expanded[0].typ, RK);
        assert_eq!(cell_xf_at(&expanded[0], 2), Some(10));
        assert_eq!(expanded[1].typ, LABEL);
        assert_eq!(cell_coords(&expanded[1]), Some((5, 3)));
        assert_eq!(cell_xf_at(&expanded[1], 3), Some(20));
        assert_eq!(expanded[2].typ, RK);
        assert_eq!(cell_coords(&expanded[2]), Some((5, 4)));
        assert_eq!(cell_xf_at(&expanded[2], 4), Some(30));

        let blank = mulblank_record(6, 1, &[7, 8, 9]);
        let replacement = encode_cell_record(6, 2, 8, &Biff8Value::Number(123.5))?;
        let expanded = expand_multi_cell_record(&blank, 6, 2, &replacement)
            .expect("MULBLANK expansion");
        assert_eq!(expanded.len(), 3);
        assert_eq!((expanded[0].typ, expanded[2].typ), (BLANK, BLANK));
        assert!(matches!(expanded[1].typ, RK | NUMBER));
        assert_eq!(cell_xf_at(&expanded[0], 1), Some(7));
        assert_eq!(cell_xf_at(&expanded[1], 2), Some(8));
        assert_eq!(cell_xf_at(&expanded[2], 3), Some(9));
        Ok(())
    }

    #[test]
    fn template_package_set_cell_splits_mul_run_without_duplicate_records() -> Result<()> {
        let bytes = template_with_values()?;
        let mut package = Biff8TemplatePackage::from_bytes(&bytes)?;
        let sheet_index = package.sheet_index("Data")?;
        let eof = package.sheets[sheet_index].eof_index;
        package.records.insert(
            eof,
            mulrk_record(5, 2, &[10, 20, 30], &[1.0, 2.0, 3.0]),
        );
        package.records.insert(
            eof + 1,
            mulblank_record(6, 1, &[11, 12, 13]),
        );
        package.sheets = discover_sheets(&package.records)?;

        package.set_cell(
            "Data",
            5,
            3,
            &Biff8Cell::general(Biff8Value::Text("new".to_owned())),
        )?;
        package.set_cell(
            "Data",
            6,
            2,
            &Biff8Cell::general(Biff8Value::Number(123.5)),
        )?;

        let sheet = package.sheets[package.sheet_index("Data")?].clone();
        let mut hits = std::collections::BTreeMap::new();
        for record in &package.records[sheet.bof_index..=sheet.eof_index] {
            if let Some((row, first, last)) = cell_record_span(record) {
                for col in first..=last {
                    *hits.entry((row, col)).or_insert(0usize) += 1;
                }
            }
        }
        for col in 2..=4 {
            assert_eq!(hits.get(&(5, col)), Some(&1), "MULRK sibling {col} exactly once");
        }
        for col in 1..=3 {
            assert_eq!(hits.get(&(6, col)), Some(&1), "MULBLANK sibling {col} exactly once");
        }
        assert_eq!(
            find_cell_record(&package.records, &sheet, 5, 3)
                .and_then(|index| cell_xf_at(&package.records[index], 3)),
            Some(20)
        );
        assert_eq!(
            find_cell_record(&package.records, &sheet, 6, 2)
                .and_then(|index| cell_xf_at(&package.records[index], 2)),
            Some(12)
        );

        // DIMENSION is refreshed from the MUL spans (not from single records only).
        let dimension = package.sheets[package.sheet_index("Data")?]
            .dimension_index
            .expect("DIMENSION");
        let data = &package.records[dimension].data;
        assert_eq!(u32::from_le_bytes([data[4], data[5], data[6], data[7]]), 7);
        assert_eq!(u16::from_le_bytes([data[10], data[11]]), 5);

        // Output still parses and no coordinate appears twice.
        let output = package.to_bytes()?;
        let reloaded = Biff8TemplatePackage::from_bytes(&output)?;
        let mut seen = std::collections::BTreeSet::new();
        for record in &reloaded.records {
            if let Some((row, first, last)) = cell_record_span(record) {
                for col in first..=last {
                    assert!(seen.insert((row, col)), "duplicate cell record at ({row}, {col})");
                }
            }
        }
        Ok(())
    }

    // =========================================================================
    // insert_rows — Excel-compatible Insert Sheet Rows
    // =========================================================================

    #[test]
    fn insert_rows_shifts_values_and_copies_anchor_xf() -> Result<()> {
        let bytes = template_with_values()?;
        let mut package = Biff8TemplatePackage::from_bytes(&bytes)?;
        let sheet_index = package.sheet_index("Data")?;
        let eof = package.sheets[sheet_index].eof_index;
        // Anchor row 0 col 2 gets a custom XF; row 1 col 2 another XF + value.
        package.records.insert(
            eof,
            encode_cell_record(0, 2, 20, &Biff8Value::Text("anchor".to_owned()))?,
        );
        package.records.insert(
            eof + 1,
            encode_cell_record(1, 2, 30, &Biff8Value::Number(7.0))?,
        );
        package.sheets = discover_sheets(&package.records)?;

        package.insert_rows("Data", 1, 1)?;

        let sheet = package.sheets[package.sheet_index("Data")?].clone();
        let xf = |row: u16, col: u8| {
            find_cell_record(&package.records, &sheet, row, col)
                .and_then(|index| cell_xf_at(&package.records[index], col))
        };
        assert_eq!(xf(0, 0), Some(XF_GENERAL));
        assert_eq!(xf(0, 2), Some(20));
        // New row 1: blank cells copy the anchor row's per-column XF.
        assert_eq!(xf(1, 0), Some(XF_GENERAL));
        assert_eq!(xf(1, 1), Some(XF_GENERAL));
        assert_eq!(xf(1, 2), Some(20));
        // The shifted row keeps its own XF.
        assert_eq!(xf(2, 2), Some(30));
        assert_eq!(xf(2, 0), Some(XF_GENERAL));

        let wb = crate::xls::read(std::io::Cursor::new(package.to_bytes()?))?;
        let ws = wb.sheets.iter().find(|s| s.name == "Data").expect("Data");
        assert_eq!(ws.cells.get(&(0, 0)), Some(&easyexcel_model::model::Cell::Number(42.0)));
        assert_eq!(ws.cells.get(&(2, 2)), Some(&easyexcel_model::model::Cell::Number(7.0)));
        assert!(ws.cells.get(&(1, 2)).map_or(true, easyexcel_model::model::Cell::is_empty));
        Ok(())
    }

    #[test]
    fn insert_rows_shifts_merges_and_expands_formula_range() -> Result<()> {
        let mut book = crate::biff8::Biff8Book::default();
        {
            let sheet = book.sheet_mut("Data");
            sheet.cells.insert((0, 0), Biff8Cell::general(Biff8Value::Number(1.0)));
            sheet.cells.insert((1, 0), Biff8Cell::general(Biff8Value::Number(2.0)));
            sheet.cells.insert((2, 0), Biff8Cell::general(Biff8Value::Number(3.0)));
            sheet.cells.insert(
                (3, 0),
                Biff8Cell::general(Biff8Value::Formula("SUM(A1:A3)".to_owned())),
            );
            sheet.merges.push(Biff8Merge {
                first_row: 1,
                last_row: 3,
                first_col: 0,
                last_col: 1,
            });
        }
        let bytes = book.to_cfb_bytes()?;
        let mut package = Biff8TemplatePackage::from_bytes(&bytes)?;
        package.insert_rows("Data", 2, 1)?;

        let wb = crate::xls::read(std::io::Cursor::new(package.to_bytes()?))?;
        let ws = wb.sheets.iter().find(|s| s.name == "Data").expect("Data");
        // The formula moved down and the range grew to include the new row.
        match ws.cells.get(&(4, 0)) {
            Some(easyexcel_model::model::Cell::Formula { expr, .. }) => {
                let got = expr.to_uppercase().replace('$', "");
                assert_eq!(got.trim_start_matches('='), "SUM(A1:A4)");
            }
            other => panic!("expected shifted formula, got {other:?}"),
        }
        let merge = ws.merged.iter().find(|m| m.start.col == 0 && m.end.col == 1)
            .expect("merge shifted");
        assert_eq!((merge.start.row, merge.end.row), (1, 4));
        Ok(())
    }

    #[test]
    fn insert_rows_rejects_overflow_and_missing_sheet() -> Result<()> {
        let bytes = template_with_values()?;
        let mut package = Biff8TemplatePackage::from_bytes(&bytes)?;
        assert!(package.insert_rows("Data", 65535, 2).is_err());
        assert!(package.insert_rows("NoSuch", 0, 1).is_err());
        assert!(package.insert_rows("Data", 0, 0).is_ok());
        Ok(())
    }

    #[test]
    fn insert_rows_copies_anchor_row_height_and_shifts_old_heights() -> Result<()> {
        let mut book = crate::biff8::Biff8Book::default();
        {
            let sheet = book.sheet_mut("Data");
            sheet.cells.insert((0, 0), Biff8Cell::general(Biff8Value::Text("a".to_owned())));
            sheet.cells.insert((1, 0), Biff8Cell::general(Biff8Value::Text("b".to_owned())));
            sheet.cells.insert((2, 0), Biff8Cell::general(Biff8Value::Text("c".to_owned())));
            sheet.row_heights.insert(0, 30);
            sheet.row_heights.insert(1, 25);
            sheet.row_heights.insert(2, 20);
        }
        let bytes = book.to_cfb_bytes()?;
        let mut package = Biff8TemplatePackage::from_bytes(&bytes)?;
        package.insert_rows("Data", 1, 2)?;

        let sheet = package.sheets[package.sheet_index("Data")?].clone();
        let height = |row: u16| -> Option<u16> {
            package.records[sheet.bof_index..sheet.eof_index]
                .iter()
                .find(|record| {
                    record.typ == ROW_SID
                        && record.data.len() >= 8
                        && u16::from_le_bytes([record.data[0], record.data[1]]) == row
                })
                .map(|record| u16::from_le_bytes([record.data[6], record.data[7]]))
        };
        assert_eq!(height(0), Some(600)); // 30 pt
        assert_eq!(height(1), Some(600)); // copied from anchor
        assert_eq!(height(2), Some(600)); // copied from anchor
        assert_eq!(height(3), Some(500)); // shifted old row 1 (25 pt)
        assert_eq!(height(4), Some(400)); // shifted old row 2 (20 pt)
        Ok(())
    }
