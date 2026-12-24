//! Expand OOXML shared formulas (`<f t="shared" si="…"/>`) into the
//! per-cell expression Excel / openpyxl expose.
//!
//! In an `.xlsx` worksheet only the master cell of a shared-formula group
//! carries the text (`ref="E9:H9"`); sibling cells contain just `si="0"`.
//! The expression for a sibling is the master expression with every
//! *relative* cell reference translated by the sibling's offset from the
//! master. This mirrors openpyxl's `Translator.translate_range`.

use easyexcel_model::model::addr::{col_index_to_letters, col_letters_to_index};

/// Translate one shared-formula master expression to a sibling cell.
///
/// `row_delta` / `col_delta` are `sibling - master` (may be negative).
/// Returns `None` only when a translated reference would fall outside the
/// XLSX grid; callers should then leave the cell as a formula with no text
/// (the pre-existing behaviour) rather than guessing.
#[must_use]
pub(crate) fn translate_shared_formula(
    formula: &str,
    row_delta: i64,
    col_delta: i64,
) -> Option<String> {
    let bytes = formula.as_bytes();
    let len = bytes.len();
    let mut out = String::with_capacity(len + 16);
    let mut i = 0usize;

    while i < len {
        match bytes[i] {
            b'"' => {
                // String constant: copy verbatim, "" escapes a quote.
                i = copy_quoted(bytes, i, b'"', &mut out).unwrap_or(len);
                continue;
            }
            b'\'' => {
                // Quoted sheet name: copy verbatim (`''` escapes a quote).
                i = copy_quoted(bytes, i, b'\'', &mut out).unwrap_or(len);
                continue;
            }
            b'[' => {
                // Structured reference / external workbook index: copy verbatim.
                i = copy_bracketed(bytes, i, &mut out).unwrap_or(len);
                continue;
            }
            _ => {}
        }

        match try_translate_cell_ref(bytes, i, row_delta, col_delta) {
            Ok(Some((end, replacement))) => {
                out.push_str(&replacement);
                i = end;
                continue;
            }
            Ok(None) => {}
            Err(()) => return None,
        }

        // Fall back to copying one UTF-8 scalar.
        let ch = formula[i..].chars().next().expect("i is on a char boundary");
        out.push(ch);
        i += ch.len_utf8();
    }
    Some(out)
}

fn copy_quoted(bytes: &[u8], start: usize, quote: u8, out: &mut String) -> Option<usize> {
    let mut i = start;
    out.push(quote as char);
    i += 1;
    while i < bytes.len() {
        let ch = bytes[i];
        out.push(ch as char);
        i += 1;
        if ch == quote {
            if i < bytes.len() && bytes[i] == quote {
                out.push(quote as char);
                i += 1; // doubled quote stays inside the literal
            } else {
                return Some(i);
            }
        }
    }
    // Unterminated literal: copy what is left, as the tokenizer would.
    Some(i)
}

fn copy_bracketed(bytes: &[u8], start: usize, out: &mut String) -> Option<usize> {
    let mut depth = 0usize;
    let mut i = start;
    while i < bytes.len() {
        let ch = bytes[i] as char;
        out.push(ch);
        i += 1;
        match bytes[i - 1] {
            b'[' => depth += 1,
            b']' => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    return Some(i);
                }
            }
            _ => {}
        }
    }
    Some(i)
}

/// Try to parse an A1-style cell reference at byte offset `start`.
/// `Ok(Some((end_offset, translated_reference)))` = translated reference,
/// `Ok(None)` = not a reference, `Err(())` = a reference that leaves the grid.
fn try_translate_cell_ref(
    bytes: &[u8],
    start: usize,
    row_delta: i64,
    col_delta: i64,
) -> std::result::Result<Option<(usize, String)>, ()> {
    let len = bytes.len();
    let before = if start == 0 { 0 } else { bytes[start - 1] };
    // Do not start inside an identifier / number / suffix.
    if before.is_ascii_alphanumeric() || before == b'_' || before == b'.' || before == b'$' {
        return Ok(None);
    }

    let mut i = start;
    let col_abs = bytes[i] == b'$';
    if col_abs {
        i += 1;
    }
    let col_start = i;
    while i < len && i - col_start < 4 && bytes[i].is_ascii_alphabetic() {
        i += 1;
    }
    let col_len = i - col_start;
    if col_len == 0 || col_len > 3 {
        return Ok(None);
    }
    let row_abs = i < len && bytes[i] == b'$';
    if row_abs {
        i += 1;
    }
    let row_start = i;
    while i < len && bytes[i].is_ascii_digit() {
        i += 1;
    }
    if i == row_start {
        return Ok(None);
    }

    let after = if i < len { bytes[i] } else { 0 };
    // Not a stand-alone reference: part of a longer name, a function name,
    // another sheet prefix, or a structured-reference column.
    if after.is_ascii_alphanumeric()
        || matches!(after, b'_' | b'.' | b'(' | b'!' | b'[')
    {
        return Ok(None);
    }

    let Ok(col_text) = std::str::from_utf8(&bytes[col_start..col_start + col_len]) else { return Ok(None); };
    let Some(col0) = col_letters_to_index(col_text) else { return Ok(None); };
    let Ok(row_text) = std::str::from_utf8(&bytes[row_start..i]) else { return Ok(None); };
    let Ok(row) = row_text.parse::<i64>() else { return Ok(None); };
    if row <= 0 {
        return Ok(None);
    }

    let new_col = if col_abs {
        i64::from(col0)
    } else {
        i64::from(col0) + col_delta
    };
    let new_row = if row_abs { row } else { row + row_delta };
    // XLSX grid is 1,048,576 rows × 16,384 columns (0-based col 0..=16383).
    if !(0..=16_383).contains(&new_col) || !(1..=1_048_576).contains(&new_row) {
        return Err(());
    }

    let mut result = String::new();
    if col_abs {
        result.push('$');
    }
    result.push_str(&col_index_to_letters(new_col as u32));
    if row_abs {
        result.push('$');
    }
    result.push_str(&new_row.to_string());
    Ok(Some((i, result)))
}

#[cfg(test)]
mod tests {
    use super::translate_shared_formula;

    #[test]
    fn translate_ranges_and_absolute_refs_like_openpyxl() -> Result<(), Box<dyn std::error::Error>> {
        // Master E9 = SUM(E6:E8) → F9 = SUM(F6:F8), G9 = SUM(G6:G8)
        assert_eq!(
            translate_shared_formula("SUM(E6:E8)", 0, 1).as_deref(),
            Some("SUM(F6:F8)")
        );
        assert_eq!(
            translate_shared_formula("IF($C$16=0,0,C10/$C$16)", 3, 0).as_deref(),
            Some("IF($C$16=0,0,C13/$C$16)")
        );
        assert_eq!(
            translate_shared_formula("(C10+E10+G10)/3", 1, 0).as_deref(),
            Some("(C11+E11+G11)/3")
        );
        Ok(())
    }

    #[test]
    fn translate_skips_strings_and_function_names() {
        assert_eq!(
            translate_shared_formula("IF(G8=L8,\"OK\",G8-L8)", 2, 0).as_deref(),
            Some("IF(G10=L10,\"OK\",G10-L10)")
        );
        assert_eq!(
            translate_shared_formula("LOG10(A1)", 1, 0).as_deref(),
            Some("LOG10(A2)")
        );
        assert_eq!(
            translate_shared_formula("SUM('My Sheet'!A1:B2)", 0, 1).as_deref(),
            Some("SUM('My Sheet'!B1:C2)")
        );
    }

    #[test]
    fn translate_returns_none_when_reference_leaves_grid() {
        assert_eq!(translate_shared_formula("A1", -1, 0), None);
        assert_eq!(translate_shared_formula("A1", 0, -1), None);
    }
}
